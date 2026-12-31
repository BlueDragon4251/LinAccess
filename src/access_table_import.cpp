#include "access_table_import.hpp"
#include "access_catalog.hpp"
#include "access_index_metadata.hpp"
#include "access_floating_metadata.hpp"
#include "access_autonumber.hpp"
#include "vba_decimal.hpp"
#include "jet_sql_functions.hpp"
#include <QMap>
#include <QFile>
#include <QFileInfo>
#include <filesystem>
#include <QTemporaryDir>
#include <QCryptographicHash>
#include <QJsonArray>
#include <QJsonObject>
#include <QJsonDocument>
#include <algorithm>
#include <cmath>
#include <optional>
#include <limits>

#include <QRegularExpression>
#include <QUuid>
#include <QSqlError>
#include <QSqlQuery>

#include <set>
#include <stdexcept>

namespace linaccess {
namespace {
QString sqlQuote(QString name) {
    name.replace('"', "\"\"");
    return '"' + name + '"';
}
std::optional<QString> nativeDefaultLiteral(const QString& token) {
    if(token.compare("NULL",Qt::CaseInsensitive)==0) return QString("NULL");
    if(token.compare("TRUE",Qt::CaseInsensitive)==0) return QString("-1");
    if(token.compare("FALSE",Qt::CaseInsensitive)==0) return QString("0");
    if(QRegularExpression(R"(^[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?$)").match(token).hasMatch()) {
        // A fixed-scale literal can be verified before the source type is known.
        if(accessCurrencyLiteralTicks(token)) return token;
        bool valid=false; const auto number=token.toDouble(&valid);
        if(valid && std::isfinite(number)) return token;
        return {};
    }
    if(token.size()<2 || (token.front()!=QChar(39) && token.front()!=QChar(34)) || token.back()!=token.front()) return {};
    QString text; const auto quote=token.front();
    for(qsizetype i=1;i<token.size()-1;++i) {
        if(token[i]==quote) {
            if(i+1>=token.size()-1 || token[i+1]!=quote) return {};
            ++i;
        }
        text+=token[i];
    }
    text.replace(QChar(39),QString("''")); return QChar(39)+text+QChar(39);
}
std::runtime_error fail(const QString& error) {
    return std::runtime_error(error.toUtf8().toStdString());
}
}

std::optional<QString> accessLiteralDefaultSql(const QString& token) {auto literal=token.trimmed();if(literal.startsWith('=')) literal=literal.mid(1).trimmed();return nativeDefaultLiteral(literal); }

AccessTableSchema parseMdbSchema(const QString& schema) {
    const QRegularExpression column(R"(^\s*`((?:``|[^`])+)`\s+([A-Za-z][A-Za-z0-9_]*)(.*)$)");
    const QRegularExpression identifier(R"(`((?:``|[^`])+)`)");
    const QRegularExpression primary(R"(^,?\s*PRIMARY KEY\s*\((.*)\)\s*$)", QRegularExpression::CaseInsensitiveOption);
    const QRegularExpression index(R"(^CREATE\s+(UNIQUE\s+)?INDEX\s+`((?:``|[^`])+)`\s+ON\s+`((?:``|[^`])+)`\s*\((.*)\);$)", QRegularExpression::CaseInsensitiveOption);
    const QRegularExpression alterKey(R"(^ALTER TABLE `(?:``|[^`])+` ADD PRIMARY KEY \((.*)\);$)", QRegularExpression::CaseInsensitiveOption);
    const QRegularExpression alterIndex(R"(^ALTER TABLE `(?:``|[^`])+` ADD (UNIQUE )?INDEX `((?:``|[^`])+)` \((.*)\);$)", QRegularExpression::CaseInsensitiveOption);
    const auto names = [&](const QString& text) {
        QStringList result;
        auto matches = identifier.globalMatch(text);
        while (matches.hasNext()) result << matches.next().captured(1).replace("``", "`");
        return result;
    };
    const auto orderedIndex=[&](QString name,const QString& fields,bool unique)->std::optional<AccessIndex> {
        static const QRegularExpression part(R"(^\s*`((?:``|[^`])+)`(?:\s+(ASC|DESC))?\s*(,|$))",QRegularExpression::CaseInsensitiveOption);
        AccessIndex result; result.name=std::move(name); result.unique=unique;
        qsizetype offset=0;
        while(offset<fields.size()) {
            const auto match=part.match(fields.mid(offset));
            if(!match.hasMatch() || match.capturedLength()==0 || result.columns.size()>=32767) return {};
            result.columns.append(match.captured(1).replace("``","`"));
            result.descending.append(match.captured(2).compare("DESC",Qt::CaseInsensitive)==0);
            offset+=match.capturedLength();
            if(match.captured(3).isEmpty()) break;
            if(offset>=fields.size()) return {};
        }
        if(result.columns.isEmpty() || offset!=fields.size()) return {};
        return result;
    };
    AccessTableSchema result;
    QStringList keys;
    QMap<QString,QString> sourceTypes,sourceOrigins;
    QMap<QString,int> sourceSizes;
    QMap<QString,bool> counters;
    bool inTable = false;
    for (const auto& raw : schema.split('\n')) {
        const auto text = raw.trimmed();
        if(text.startsWith("-- LINACCESS_INDEX_METADATA ")) {
            if(!result.sourceIndexMetadata.isEmpty()) return {};
            const auto encoded=text.mid(QString("-- LINACCESS_INDEX_METADATA ").size()).toLatin1();
            if(encoded.isEmpty() || encoded.size()>2*1024*1024 || encoded.size()%2) return {};
            for(const auto ch:encoded) if(!((ch>='0' && ch<='9') || (ch>='a' && ch<='f') || (ch>='A' && ch<='F'))) return {};
            result.sourceIndexMetadata=QByteArray::fromHex(encoded); continue;
        }
        static const QRegularExpression sourceType(R"(^-- LINACCESS_SOURCE_TYPE ([0-9a-fA-F]+) ([A-Z][A-Z0-9_]*)$)");
        const auto source = sourceType.match(text);
        const auto origin=QRegularExpression(R"(^-- LINACCESS_SOURCE_ORIGIN ([0-9a-fA-F]+) (MDBTOOLS_MYSQL|MDBTOOLS_ACCESS)$)").match(text);
        if(origin.hasMatch()) {
            sourceOrigins.insert(QString::fromUtf8(QByteArray::fromHex(origin.captured(1).toLatin1())),origin.captured(2)); continue;
        }
        if(text.startsWith("-- LINACCESS_SOURCE_SIZE ")) {
            const auto length=QRegularExpression(R"(^-- LINACCESS_SOURCE_SIZE ([0-9a-fA-F]+) ([0-9]+)$)").match(text);
            bool valid=false; const auto size=length.captured(2).toInt(&valid);
            if(!length.hasMatch() || !valid || size<1 || size>255) return {};
            const auto name=QString::fromUtf8(QByteArray::fromHex(length.captured(1).toLatin1()));
            if(sourceSizes.contains(name) && sourceSizes.value(name)!=size) return {};
            sourceSizes.insert(name,size); continue;
        }
        static const QRegularExpression autoNumber(R"(^-- LINACCESS_AUTO_NUMBER ([0-9a-fA-F]+)$)");
        const auto counter=autoNumber.match(text);
        if (counter.hasMatch()) {
            counters.insert(QString::fromUtf8(QByteArray::fromHex(counter.captured(1).toLatin1())),true);
            continue;
        }
        if (source.hasMatch()) {
            sourceTypes.insert(QString::fromUtf8(QByteArray::fromHex(source.captured(1).toLatin1())),source.captured(2));
            continue;
        }
        if (text.startsWith("CREATE TABLE ", Qt::CaseInsensitive)) {
            if (!result.columns.empty()) return {}; // exactly one table
            inTable = true;
            continue;
        }
        if (inTable && text.startsWith(')')) { inTable = false; continue; }
        if (!inTable) {
            const auto pk = alterKey.match(text);
            if (pk.hasMatch()) keys = names(pk.captured(1));
            const auto idx = alterIndex.match(text);
            if (idx.hasMatch()) {
                const auto parsed=orderedIndex(idx.captured(2).replace("``","`"),idx.captured(3),!idx.captured(1).isEmpty());
                if(!parsed) return {}; result.indexes.append(*parsed);
            }
            const auto match = index.match(text);
            if (match.hasMatch()) {
                const auto parsed=orderedIndex(match.captured(2).replace("``","`"),match.captured(4),!match.captured(1).isEmpty());
                if(!parsed) return {}; result.indexes.append(*parsed);
            }
            continue;
        }
        if (text == "(" || text.isEmpty()) continue;
        const auto key = primary.match(text);
        if (key.hasMatch()) { keys = names(key.captured(1)); continue; }
        const auto match = column.match(raw);
        if (!match.hasMatch()) return {};
        const auto native = match.captured(2).toUpper();
        QString type;
        if (native == "INTEGER" || native == "INT" || native == "SMALLINT"
            || native == "TINYINT" || native == "BIT") type = "INTEGER";
        else if (native == "REAL" || native == "FLOAT" || native == "DOUBLE") type = "REAL";
        else if(native=="NUMERIC" || native=="DECIMAL") type="DECIMAL_EXACT";
        else if (native == "VARCHAR" || native == "TEXT" || native == "CHAR"
                 || native == "DATETIME" || native == "DATE" || native == "TIME"
                 || native == "MEMO") type = "TEXT";
        else if (native == "BLOB") type = "BLOB";
        else return {};
        const auto rawModifiers=match.captured(3);
        auto modifiers=rawModifiers;
        auto literals=QRegularExpression(R"sql('(?:''|[^'])*'|"(?:""|[^"])*")sql").globalMatch(rawModifiers);
        while(literals.hasNext()) {
            const auto literal=literals.next();
            modifiers.replace(literal.capturedStart(),literal.capturedLength(),QString(literal.capturedLength(),' '));
        }
        const bool generated=QRegularExpression("\\bauto_increment\\b",QRegularExpression::CaseInsensitiveOption).match(modifiers).hasMatch();
        if (generated && type!="INTEGER") return {};
        result.columns.append({match.captured(1).replace("``", "`"), type, native,
            QRegularExpression("\\bNOT\\s+NULL\\b",QRegularExpression::CaseInsensitiveOption).match(modifiers).hasMatch(), 0,generated});
        if(type=="DECIMAL_EXACT") {
            const auto shape=QRegularExpression(R"(^\s*\(\s*([0-9]+)\s*(?:,\s*([0-9]+)\s*)?\))").match(rawModifiers);
            if(shape.hasMatch()) {bool p=false,q=true;const auto precision=shape.captured(1).toInt(&p),scale=shape.captured(2).isEmpty() ? 0 : shape.captured(2).toInt(&q);if(!p || !q || precision<1 || precision>28 || scale<0 || scale>precision) return {};result.columns.last().sourcePrecision=precision;result.columns.last().sourceScale=scale;}
        }
        const auto defaultTag=QRegularExpression("\\bDEFAULT\\b",QRegularExpression::CaseInsensitiveOption).match(modifiers);
        if(defaultTag.hasMatch()) {
            auto token=rawModifiers.mid(defaultTag.capturedEnd()).trimmed();
            if(token.endsWith(',')) { token.chop(1); token=token.trimmed(); }
            const auto translated=nativeDefaultLiteral(token);
            if(!translated) return {};
            result.columns.last().hasDefault=true; result.columns.last().sourceDefault=token; result.columns.last().sqlDefault=*translated;
        }
    }
    for (int i = 0; i < keys.size(); ++i) {
        bool found = false;
        for (auto& col : result.columns) {
            if (col.name == keys[i]) { col.primaryKeyOrder = i + 1; found = true; }
        }
        if (!found) return {};
    }
    QStringList nativeNames;for(const auto& column:result.columns) nativeNames.append(column.name);
    QMap<QString,QPair<int,int>> decimals;
    try {if(!result.sourceIndexMetadata.isEmpty()) decimals=checkedAccessDecimalColumnTypes(result.sourceIndexMetadata,nativeNames);}catch(const std::exception&) {return {};}
    for (auto& column : result.columns) {
        if (sourceTypes.contains(column.name)) column.sourceType = sourceTypes.value(column.name);
        column.sourceOrigin=sourceOrigins.take(column.name);
        if(column.sourceType=="DECIMAL" || column.sourceType=="NUMERIC") column.sqliteType="DECIMAL_EXACT";
        if(decimals.contains(column.name.toCaseFolded())) {
            const auto shape=decimals.take(column.name.toCaseFolded());
            if(column.sourcePrecision && (column.sourcePrecision!=shape.first || column.sourceScale!=shape.second)) return {};
            column.sourcePrecision=shape.first;column.sourceScale=shape.second;column.sourceType="DECIMAL";column.sqliteType="DECIMAL_EXACT";
        }
        if(!column.sourceOrigin.isEmpty() && !sourceTypes.contains(column.name)) return {};
        if(sourceSizes.contains(column.name)) {
            if(column.sourceType!="VARCHAR" || column.sourceOrigin!="MDBTOOLS_MYSQL") return {};
            column.sourceSize=sourceSizes.take(column.name);
        }
        if (counters.remove(column.name)) {
            if (column.sqliteType!="INTEGER") return {};
            column.autoNumber=true;
        }
        if (column.autoNumber) column.required=true;
    }
    if (!counters.isEmpty()) return {};
    if(!sourceOrigins.isEmpty() || !sourceSizes.isEmpty() || !decimals.isEmpty()) return {};
    if(!result.sourceIndexMetadata.isEmpty()) {
        try {
            QStringList columnNames,primary; for(const auto& column:result.columns) columnNames.append(column.name);
            for(int order=1;order<=result.columns.size();++order) for(const auto& column:result.columns) if(column.primaryKeyOrder==order) primary.append(column.name);
            const auto indexes=checkedAccessSourceIndexes(result.sourceIndexMetadata,columnNames);
            int primaryCount=0; result.indexes.clear();
            for(const auto& index:indexes) {
                if(index.kind==1) { ++primaryCount; if(index.columns!=primary) return {}; }
                if(index.kind==0) result.indexes.append({index.name,index.columns,(index.flags&1)!=0,index.descending});
            }
            if(primaryCount!=(primary.isEmpty() ? 0 : 1)) return {};
        } catch(...) { return {}; }
    }
    return result;
}

AceAttachmentPreview readAceAttachmentPreview(const QString& sourceFile,const QString& table) {
    // All reads use one verified disposable snapshot, never a mixture of two
    // versions if the original database is being edited by another process.
    QTemporaryDir snapshot;
    if(!snapshot.isValid()) throw fail("Temporäre ACE-Kopie kann nicht angelegt werden");
    const auto sourceHash=accessSourceDigest(sourceFile);
    const auto copy=snapshot.filePath("source.accdb");
    if(!QFile::copy(sourceFile,copy) || accessSourceDigest(copy)!=sourceHash)
        throw fail("ACE-Quelle wurde während der Kopie verändert");
    auto evidence=AccessCatalog(copy).attachments(table);
    if(evidence.sourceSha256.toLatin1()!=sourceHash || evidence.columns.isEmpty())
        throw fail("Keine nachgewiesenen ACE2010-Anhangsfelder");
    QSet<QString> complex;
    for(const auto& column:evidence.columns) complex.insert(column.name);
    for(const auto& name:evidence.unsupportedColumns) complex.insert(name);
    auto remaining=complex;
    // MDBTools calls complex data Unknown_0012. Permit this token only here,
    // with an exact name match against the independent physical catalogue.
    auto lines=QString::fromUtf8(AccessCatalog::tool("mdb-schema",{"-T",table,copy,"sqlite"})).split('\n');
    static const QRegularExpression field(R"(^\s*`((?:``|[^`])+)`\s+(Unknown_0012)\b)",QRegularExpression::CaseInsensitiveOption);
    for(auto& line:lines) {
        const auto m=field.match(line);if(!m.hasMatch()) continue;
        const auto name=m.captured(1).replace("``","`");
        if(!remaining.remove(name)) throw fail("Nicht nachgewiesenes ACE-Komplexfeld");
        line.replace(m.capturedStart(2),m.capturedLength(2),"INTEGER");
    }
    if(!remaining.isEmpty()) throw fail("ACE-Schema und physischen Komplexfelder stimmen nicht überein");
    auto schema=parseMdbSchema(lines.join('\n'));
    const auto csv=AccessCatalog::exportTable(copy,table,true);
    auto rows=parseCsvDetailed(std::string_view(csv.constData(),csv.size()));
    if(schema.columns.isEmpty() || rows.empty() || rows.size()>10001 ||
       rows.front().size()!=static_cast<std::size_t>(schema.columns.size()) ||
       rows.front().size()*rows.size()>1000000)
        throw fail("ACE-Tabellenvorschau ist nicht eindeutig oder überschreitet das Limit");
    QSet<QString> names;
    for(int col=0;col<schema.columns.size();++col) {
        auto& column=schema.columns[col];
        if(rows.front()[col].value!=column.name.toUtf8().toStdString() || names.contains(column.name.toCaseFolded()))
            throw fail("ACE-Exportspalten widersprechen dem Schema");
        names.insert(column.name.toCaseFolded());
        if(complex.contains(column.name)) {
            if(column.sqliteType!="INTEGER") throw fail("ACE-Komplexschlüssel hat einen widersprüchlichen Typ");
            column.sourceType=evidence.unsupportedColumns.contains(column.name) ? "ACE_UNSUPPORTED_COMPLEX" : "ACE_ATTACHMENT_KEY";
        }
    }
    for(const auto& row:rows) if(row.size()!=rows.front().size()) throw fail("ACE-Exportzeile ist unvollständig");
    for(const auto& column:evidence.columns) {
        int position=-1;
        for(int i=0;i<schema.columns.size();++i) if(schema.columns[i].name==column.name) position=i;
        if(position<0 || static_cast<std::size_t>(column.parents.size())!=rows.size()-1)
            throw fail("ACE-Anhangszuordnung widerspricht der Zeilenzahl");
        for(const auto& parent:column.parents) {
            const auto& cell=rows[parent.row][position];
            // Exact canonical integer text, not an inferred key or row number.
            if(cell.value!=QString::number(parent.key).toStdString())
                throw fail("ACE-Anhangszuordnung widerspricht dem exportierten Komplexschlüssel");
        }
    }
    if(accessSourceDigest(copy)!=sourceHash || accessSourceDigest(sourceFile)!=sourceHash)
        throw fail("ACE-Quelle wurde während des Lesens verändert");
    return {std::move(evidence),std::move(schema.columns),std::move(rows)};
}

QVector<AccessColumn> parseMdbColumns(const QString& schema) {
    return parseMdbSchema(schema).columns;
}

QByteArray decodeMdbBinaryHex(std::string_view encoded) {
    if(encoded.size()%2 || encoded.size()>32*1024*1024) throw fail("Ungültige oder zu große Binär-Hexlänge");
    for(const unsigned char ch:encoded) if(!((ch>='0' && ch<='9') || (ch>='a' && ch<='f') || (ch>='A' && ch<='F')))
        throw fail("Ungültiger Binär-Hexexport");
    if(encoded.empty()) return QByteArray("",0);
    return QByteArray::fromHex(QByteArray(encoded.data(),static_cast<qsizetype>(encoded.size())));
}

enum class ImportPhase { Complete, CreateSchema, InsertRows };

static void importAccessTablePhase(QSqlDatabase db, const QString& sourceFile,
                       const QString& tableName, const AccessTableSchema& schema,
                       const std::vector<std::vector<CsvField>>& rows, ImportPhase phase,
                       AccessBinaryEncoding binaryEncoding=AccessBinaryEncoding::Unsupported,
                       AccessFloatingSource floatingSource=AccessFloatingSource::Csv,const QString& sourceReadPath={},const AccessAttachmentCatalog* verifiedAttachments=nullptr,
                       const QByteArray& internalSnapshotDigest={}) {
    auto columns = schema.columns;
    const bool insertOnly=phase==ImportPhase::InsertRows;
    if (!db.isOpen() || columns.isEmpty() || rows.empty())
        throw fail("Datenbank, Schema oder CSV-Daten fehlen");
    if (tableName.startsWith("_la_", Qt::CaseInsensitive)
        || tableName.startsWith("sqlite_", Qt::CaseInsensitive))
        throw fail("Reservierter Tabellenname");
    if (static_cast<std::size_t>(columns.size()) != rows.front().size())
        throw fail("Schema und CSV-Spaltenanzahl stimmen nicht überein");
    std::set<QString> seen;
    QStringList definitions;
    int primaryCount=0;
    QStringList actualNames,declaredPrimary;
    for (const auto& column:columns) { actualNames.append(column.name); if (column.primaryKeyOrder) ++primaryCount; }
    for(int order=1;order<=columns.size();++order) for(const auto& column:columns) if(column.primaryKeyOrder==order) declaredPrimary.append(column.name);
    const auto sourceDisplay=checkedAccessSourceFieldDisplayProperties(schema.sourceIndexMetadata,actualNames);
    const auto sourceIndexes=schema.sourceIndexMetadata.isEmpty() ? QVector<AccessSourceIndex>{} : checkedAccessSourceIndexes(schema.sourceIndexMetadata,actualNames);
    std::optional<AccessSingleValues> exactSingles;
    std::optional<AccessDoubleValues> exactDoubles;
    std::optional<AccessDecimalValues> exactDecimals;
    std::optional<AccessCurrencyValues> exactCurrency;
    QByteArray currencyDigest;
    const auto& floatingReadPath=sourceReadPath.isEmpty() ? sourceFile : sourceReadPath;
    QSet<QString> verifiedAttachmentNames;
    if(verifiedAttachments) {
        const auto metadata=QJsonDocument::fromJson(schema.sourceIndexMetadata).object();
        if(phase!=ImportPhase::Complete || !verifiedAttachments->unsupportedColumns.isEmpty() ||
           verifiedAttachments->sourceTable!=tableName || accessSourceDigest(floatingReadPath)!=verifiedAttachments->sourceSha256.toLatin1() ||
           metadata.value("source_sha256").toString()!=verifiedAttachments->sourceSha256 ||
           metadata.value("source_table").toString()!=tableName || metadata.value("source_format").toString()!="ACE2010" ||
           !metadata.value("attachment_columns").isArray() || !metadata.value("unsupported_complex_columns").isArray() ||
           !metadata.value("unsupported_complex_columns").toArray().isEmpty())
            throw fail("ACE-Anhangstabellen benötigen einen vollständigen verifizierten Snapshot");
        QJsonArray names;
        for(const auto& group:verifiedAttachments->columns) {
            names.append(group.name);verifiedAttachmentNames.insert(group.name);
            const auto position=actualNames.indexOf(group.name);
            if(position<0 || static_cast<std::size_t>(group.parents.size())!=rows.size()-1)
                throw fail("ACE-Anhangsfelder widersprechen den Datenzeilen");
            for(const auto& parent:group.parents) if(rows[parent.row].size()!=rows.front().size() ||
                rows[parent.row][position].value!=QString::number(parent.key).toStdString())
                throw fail("ACE-Anhangsschlüssel widerspricht der Quelldatenzeile");
        }
        if(names.isEmpty() || names!=metadata.value("attachment_columns").toArray())
            throw fail("ACE-Anhangsfelder widersprechen den Originalmetadaten");
        for(const auto& column:columns) {
            if(verifiedAttachmentNames.contains(column.name)!=(column.sourceType=="ACE_ATTACHMENT_KEY") ||
               (verifiedAttachmentNames.contains(column.name) && (column.sqliteType!="INTEGER" || !column.required || column.hasDefault)))
                throw fail("ACE-Anhangsfeld hat unzulässige native Metadaten");
        }
    }
    // Only the actual verified Jet4 source can prove absent properties.
    // Older/synthetic schemas retain their unknown state.
    bool verifiedAbsentProperties=false;
    QByteArray directPropertyDigest;
    if(!insertOnly && floatingSource==AccessFloatingSource::NativeMdbBits && sourceDisplay &&
       std::any_of(sourceDisplay->cbegin(),sourceDisplay->cend(),[](const auto& property){return property.defaultAbsent || property.requiredAbsent || property.allowZeroLengthAbsent || property.presentation.has_value();})) {
        const auto catalog=QJsonDocument::fromJson(schema.sourceIndexMetadata).object();
        const auto table=catalog.value("source_table").toString();
        const auto hash=catalog.value("source_sha256").toString().toLatin1();
        if(catalog.value("source_format").toString()!="JET4" || table.isEmpty() || hash.size()!=64)
            throw fail("Jet4-Standardwert-Quellnachweis fehlt");
        if(!internalSnapshotDigest.isEmpty()) {
            // Only importAccessDatabase's private snapshot lane may use
            // this proof. It just obtained the schema from the native
            // catalog of that snapshot; the helper hashes before/after
            // each source read, so repeating it would prove the same read.
            // The complete snapshot is checked again before commit.
            if(phase!=ImportPhase::CreateSchema || sourceReadPath.isEmpty() ||
               table!=tableName || hash!=internalSnapshotDigest)
                throw fail("Jet4-Standardwert-Snapshotnachweis widerspricht der Originaldatei");
        } else {
            if(accessSourceDigest(floatingReadPath)!=hash)throw fail("Jet4-Standardwert-Quellnachweis fehlt");
            const auto fresh=AccessCatalog::tool("linaccess-mdb-metadata",{floatingReadPath,table});
            const auto original=QJsonDocument::fromJson(fresh).object();
            const auto freshDisplay=checkedAccessSourceFieldDisplayProperties(fresh,actualNames);
            if(original.value("source_format")!="JET4" || original.value("source_table").toString()!=table ||
               original.value("source_sha256").toString().toLatin1()!=hash || !freshDisplay)
                throw fail("Jet4-Standardwert-Quellnachweis widerspricht der Originaldatei");
            for(auto property=sourceDisplay->cbegin();property!=sourceDisplay->cend();++property) {
                const auto actual=freshDisplay->value(property.key());
                if(property->defaultAbsent && !actual.defaultAbsent)
                    throw fail("Jet4-Standardwert-Quellnachweis widerspricht der Originaldatei");
                if((property->requiredAbsent && !actual.requiredAbsent) ||
                   (property->allowZeroLengthAbsent && !actual.allowZeroLengthAbsent))
                    throw fail("Jet4-Feldeigenschaft-Quellnachweis widerspricht der Originaldatei");
                if(property->inputMaskProven && !actual.inputMaskProven)
                    throw fail("Jet4-Eingabemasken-Quellnachweis widerspricht der Originaldatei");
                auto comparable=actual.presentation;
                // Earlier catalogs did not observe InputMask at all.
                if(comparable && !property->inputMaskProven)comparable->remove("inputmask");
                if(property->presentation && property->presentation!=comparable)
                    throw fail("Jet4-Feldanzeige-Quellnachweis widerspricht der Originaldatei");
            }
            directPropertyDigest=hash;
        }
        verifiedAbsentProperties=true;
    }
    QByteArray aceDisplayDigest;
    if(sourceDisplay && !sourceDisplay->isEmpty()) {
        const auto metadata=QJsonDocument::fromJson(schema.sourceIndexMetadata).object();
        if(metadata.value("field_properties_format").toString()=="ACE2010") {
            const auto table=metadata.value("source_table").toString();
            aceDisplayDigest=metadata.value("source_sha256").toString().toLatin1();
            const auto original=AccessCatalog::tool("linaccess-mdb-metadata",verifiedAttachments ? QStringList{"--complex-schema",floatingReadPath,table} : QStringList{floatingReadPath,table});
            const auto catalog=QJsonDocument::fromJson(original).object();
            const auto declaredTypes=checkedAccessDecimalColumnTypes(schema.sourceIndexMetadata,actualNames);
            const auto originalTypes=checkedAccessDecimalColumnTypes(original,actualNames);
            if(catalog.value("field_properties_format").toString()!="ACE2010"
                || catalog.value("source_sha256").toString().toLatin1()!=aceDisplayDigest
                || originalTypes!=declaredTypes || checkedAccessSourceFieldDisplayProperties(original,actualNames)!=sourceDisplay)
                throw fail("ACE 2010 Numeric-Spaltenbeschriftungen widersprechen der Originaldatei");
            for(const auto& column:columns) {
                const auto name=column.name.toCaseFolded();
                if(!sourceDisplay->contains(name)) continue;
                if(column.sqliteType!="DECIMAL_EXACT" || originalTypes.value(name)!=qMakePair(column.sourcePrecision,column.sourceScale))
                    throw fail("ACE 2010 Numeric-Spaltenbeschriftungen widersprechen dem Schema");
            }
        }
    }
    if(floatingSource==AccessFloatingSource::NativeMdbBits) {
        QStringList names;
        for(auto& column:columns) {
            if(column.sourceType!="CURRENCY") continue;
            if(column.sqliteType!="REAL" || column.sourceOrigin!="MDBTOOLS_ACCESS")
                throw fail("Currency-Quelltyp und exportiertes Schema widersprechen sich");
            names.append(column.name);
            column.sqliteType="CURRENCY_TICKS";
        }
        const auto catalog=QJsonDocument::fromJson(schema.sourceIndexMetadata).object();
        if(!names.isEmpty() || catalog.contains("currency_columns")) {
            const auto fields=catalog.value("currency_columns");
            if(!fields.isArray() || fields.toArray()!=QJsonArray::fromStringList(names))
                throw fail("Currency-Quellspalten sind unvollständig oder widersprüchlich");
        }
        if(!names.isEmpty()) {
            const auto format=catalog.value("source_format").toString();
            currencyDigest=catalog.value("source_sha256").toString().toLatin1();
            if((format!="JET4" && format!="ACE2010") || currencyDigest.size()!=64 || accessSourceDigest(floatingReadPath)!=currencyDigest)
                throw fail("Currency-Quellformat oder Schemahash ist nicht nachgewiesen");
            if(phase!=ImportPhase::CreateSchema) {
                const auto table=catalog.value("source_table").toString();
                exactCurrency=checkedAccessCurrencyValues(AccessCatalog(floatingReadPath).currencyValues(table),names,table,format);
                if(exactCurrency->sourceDigest!=currencyDigest || exactCurrency->rowCount!=static_cast<qsizetype>(rows.size()-1))
                    throw fail("Currency-Rohdaten, Schemahash oder CSV-Zeilenanzahl widersprechen sich");
            }
        }
    }
    if(floatingSource==AccessFloatingSource::NativeMdbBits && schema.sourceIndexMetadata.isEmpty())
        for(const auto& column:columns) if(column.sourceType=="SINGLE" || column.sourceType=="DOUBLE") throw fail("Originale Gleitkomma-Quellmetadaten fehlen");
    if(floatingSource==AccessFloatingSource::NativeMdbBits && !schema.sourceIndexMetadata.isEmpty()) {
        const auto sourceRoot=QJsonDocument::fromJson(schema.sourceIndexMetadata).object();
        const auto singleNames=sourceRoot.value("single_columns"); QStringList names;
        for(const auto& column:columns) if(column.sourceType=="SINGLE") {
            if(column.sqliteType!="REAL") throw fail("Single-Quelltyp benötigt nachgewiesenen REAL-Speicher");
            names.append(column.name);
        }
        if(!names.isEmpty()) {
            if(!singleNames.isArray() || singleNames.toArray().size()!=names.size()) throw fail("Single-Quelltyp und Bibliothek widersprechen sich");
            for(int i=0;i<names.size();++i) if(singleNames.toArray()[i].toString()!=names[i]) throw fail("Single-Quellspalten widersprechen sich");
            if(insertOnly || rows.size()>1) {
                const auto sourceTable=sourceRoot.value("source_table").toString();
                exactSingles=checkedAccessSingleValues(AccessCatalog(floatingReadPath).singleValues(sourceTable),names,sourceTable);
                if(exactSingles->rowCount!=static_cast<qsizetype>(rows.size()-1)) throw fail("Single-Quelle und CSV-Zeilenzahl widersprechen sich");
                if(accessSourceDigest(floatingReadPath)!=exactSingles->sourceDigest) throw fail("Single-Quelle wurde während des Lesens verändert");
            }
        } else if(singleNames.isArray() && !singleNames.toArray().isEmpty()) throw fail("Single-Quelltypen sind nicht nachgewiesen");
        const auto doubleNames=sourceRoot.value("double_columns"); QStringList doubles;
        for(const auto& column:columns) if(column.sourceType=="DOUBLE") {
            if(column.sqliteType!="REAL") throw fail("Double-Quelltyp benötigt nachgewiesenen REAL-Speicher"); doubles.append(column.name);
        }
        if(!doubles.isEmpty()) {
            if(!doubleNames.isArray() || doubleNames.toArray().size()!=doubles.size()) throw fail("Double-Quelltyp und Bibliothek widersprechen sich");
            for(int i=0;i<doubles.size();++i) if(doubleNames.toArray()[i].toString()!=doubles[i]) throw fail("Double-Quellspalten widersprechen sich");
            if(insertOnly || rows.size()>1) {
                const auto sourceTable=sourceRoot.value("source_table").toString();
                exactDoubles=checkedAccessDoubleValues(AccessCatalog(floatingReadPath).doubleValues(sourceTable),doubles,sourceTable);
                if(exactDoubles->rowCount!=static_cast<qsizetype>(rows.size()-1)) throw fail("Double-Quelle und CSV-Zeilenzahl widersprechen sich");
                if(accessSourceDigest(floatingReadPath)!=exactDoubles->sourceDigest) throw fail("Double-Quelle wurde während des Lesens verändert");
            }
        } else if(doubleNames.isArray() && !doubleNames.toArray().isEmpty()) throw fail("Double-Quelltypen sind nicht nachgewiesen");
    }
    if(floatingSource==AccessFloatingSource::NativeMdbBits) {
        QStringList decimalNames;QMap<QString,QPair<int,int>> declared;
        for(const auto& column:columns) if(column.sqliteType=="DECIMAL_EXACT") {decimalNames.append(column.name);declared.insert(column.name.toCaseFolded(),{column.sourcePrecision,column.sourceScale});}
        if(!decimalNames.isEmpty()) {
            if(schema.sourceIndexMetadata.isEmpty() || checkedAccessDecimalColumnTypes(schema.sourceIndexMetadata,actualNames)!=declared) throw fail("Decimal-Quellpräzision/-skala fehlt oder widerspricht dem Schema");
            if(insertOnly || rows.size()>1) {const auto table=QJsonDocument::fromJson(schema.sourceIndexMetadata).object().value("source_table").toString();exactDecimals=checkedAccessDecimalValues(AccessCatalog(floatingReadPath).decimalValues(table),decimalNames,table,declared);if(exactDecimals->rowCount!=static_cast<qsizetype>(rows.size()-1) || accessSourceDigest(floatingReadPath)!=exactDecimals->sourceDigest) throw fail("Decimal-Quelle/CSV-Zeilen oder Quellhash widersprechen sich");}
        }
    }
    QMap<QString,qint32> sourceCounterStates;
    QByteArray counterDigest;
    if(floatingSource==AccessFloatingSource::NativeMdbBits) {
        QStringList counterNames;
        for(const auto& column:columns) if(column.autoNumber) counterNames.append(column.name);
        const auto root=QJsonDocument::fromJson(schema.sourceIndexMetadata).object();
        const auto states=root.value("counter_columns");
        if(!counterNames.isEmpty() || (states.isArray() && !states.toArray().isEmpty())) {
            counterDigest=root.value("source_sha256").toString().toLatin1();
            const auto sourceTable=root.value("source_table").toString();
            if(!states.isArray() || states.toArray().size()!=counterNames.size() || counterDigest.size()!=64
                || sourceTable.isEmpty() || accessSourceDigest(floatingReadPath)!=counterDigest)
                throw fail("Gespeicherter AutoWert-Quellstand fehlt oder wurde verändert");
            // A hash identifies the database, not the caller's claimed
            // counter value. Re-read the stored allocator (including deleted
            // high-water IDs) from the exact source before installing it.
            const auto original=QJsonDocument::fromJson(AccessCatalog::tool("linaccess-mdb-metadata",verifiedAttachments ? QStringList{"--complex-schema",floatingReadPath,sourceTable} : QStringList{floatingReadPath,sourceTable})).object();
            if(original.value("source_sha256").toString().toLatin1()!=counterDigest ||
               original.value("source_table").toString()!=sourceTable ||
               original.value("source_format")!=root.value("source_format") ||
               original.value("counter_columns")!=states)
                throw fail("AutoWert-Quellstand widerspricht der Originaldatei");
            for(const auto& state:states.toArray()) {
                if(!state.isObject()) throw fail("Ungültiger AutoWert-Quellstand");
                const auto object=state.toObject(); const auto name=object.value("name").toString();
                const auto value=object.value("last_value"); const auto number=value.toDouble(-1);
                if(!counterNames.contains(name) || sourceCounterStates.contains(name) || !value.isDouble()
                    || number<0 || number>std::numeric_limits<qint32>::max() || std::floor(number)!=number)
                    throw fail("Widersprüchlicher AutoWert-Quellstand");
                sourceCounterStates.insert(name,static_cast<qint32>(number));
            }
        }
    }
    QMap<QString,bool> primaryDirections; int storedPrimary=0,storedOrdinary=0;
    for(const auto& index:sourceIndexes) {
        if(index.kind==1) {
            ++storedPrimary; if(index.columns!=declaredPrimary) throw fail("Primärindex und Tabellenschlüssel widersprechen sich");
            for(int i=0;i<index.columns.size();++i) primaryDirections.insert(index.columns[i],index.descending[i]);
        }
        if(index.kind==0) {
            ++storedOrdinary; int matches=0;
            for(const auto& native:schema.indexes) if(native.name==index.name && native.columns==index.columns && native.unique==((index.flags&1)!=0) && native.descending==index.descending) ++matches;
            if(matches!=1 || (index.flags&2)) throw fail("Indexdefinition oder IgnoreNulls ist nicht nachgewiesen");
            if(index.flags&8) for(const auto& name:index.columns) {
                bool required=false; for(const auto& column:columns) if(column.name==name) required=column.required || column.primaryKeyOrder>0;
                if(!required) throw fail("Index.Required kann nativ nicht nachgewiesen werden");
            }
        }
    }
    if(!schema.sourceIndexMetadata.isEmpty() && (storedPrimary!=(declaredPrimary.isEmpty() ? 0 : 1) || storedOrdinary!=schema.indexes.size()))
        throw fail("Originaler Indexkatalog ist unvollständig");
    const bool descendingSinglePrimary=primaryCount==1 && !declaredPrimary.isEmpty() && primaryDirections.value(declaredPrimary.front());
    const auto nativeCounter=[&](const AccessColumn& column) { return !verifiedAttachments && !sourceCounterStates.contains(column.name) && column.autoNumber && column.sqliteType=="INTEGER" && column.primaryKeyOrder==1 && primaryCount==1; };
    for (int i = 0; i < columns.size(); ++i) {
        const auto& column = columns[i];
        if (column.name.isEmpty() || seen.contains(column.name.toCaseFolded())
            || rows[0][i].value != column.name.toUtf8().toStdString()
            || (column.sqliteType != "TEXT" && column.sqliteType != "INTEGER"
                && column.sqliteType != "REAL" && column.sqliteType != "BLOB" && column.sqliteType!="DECIMAL_EXACT"
                && !(column.sqliteType=="CURRENCY_TICKS" && column.sourceType=="CURRENCY" && !currencyDigest.isEmpty()))
            || (column.sourceType.startsWith("ACE_",Qt::CaseInsensitive) && !verifiedAttachmentNames.contains(column.name))
            || (column.autoNumber && column.sqliteType!="INTEGER")
            || column.sourceSize<0 || column.sourceSize>255
            || (column.sourceSize>0 && (column.sourceType!="VARCHAR" || column.sourceOrigin!="MDBTOOLS_MYSQL")))
            throw fail("Spaltenname/-typ stimmt nicht mit MDBTools überein");
        if(column.sqliteType=="DECIMAL_EXACT") {
            if(column.sourcePrecision<1 || column.sourcePrecision>28 || column.sourceScale<0 || column.sourceScale>column.sourcePrecision || (column.sourceType!="DECIMAL" && column.sourceType!="NUMERIC")) throw fail("Decimal benötigt belegte Präzision/Skala und Quelltyp");
            if(column.hasDefault && column.sqlDefault.compare("NULL",Qt::CaseInsensitive)!=0) {
                if(!QRegularExpression(R"(^[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)$)").match(column.sqlDefault).hasMatch()) throw fail("Decimal-Standardwert benötigt ein genaues Zahlenliteral");
                if(!decimalFitsField(decimalLiteral(column.sqlDefault.toStdString()),column.sourcePrecision,column.sourceScale)) throw fail("Decimal-Standardwert überschreitet Präzision/Skala");
            }
        } else if(column.sourcePrecision || column.sourceScale) throw fail("Decimal-Präzision/Skala auf anderem Spaltentyp");
        if(column.hasDefault) {
            const auto literal=nativeDefaultLiteral(column.sourceDefault);
            if(!literal || *literal!=column.sqlDefault) throw fail("Nicht unterstützter oder widersprüchlicher Standardwert");
        } else if(!column.sourceDefault.isEmpty() || !column.sqlDefault.isEmpty()) throw fail("Standardwert-Metadaten widersprüchlich");
        if(verifiedAttachments && column.autoNumber && (!sourceCounterStates.contains(column.name) || column.hasDefault || verifiedAttachmentNames.contains(column.name)))
            throw fail("Skalarer ACE-AutoWert ist nicht vollständig nachgewiesen");
        if(nativeCounter(column) && primaryDirections.value(column.name)) throw fail("Absteigender AutoNumber-Primärindex ist nicht nachgewiesen");
        seen.insert(column.name.toCaseFolded());
        const auto properties=sourceDisplay ? sourceDisplay->value(column.name.toCaseFolded()) : AccessSourceFieldDisplay{};
        if((properties.allowZeroLength || (verifiedAbsentProperties && properties.allowZeroLengthAbsent)) && (column.sqliteType!="TEXT" || (column.sourceType!="VARCHAR" && column.sourceType!="TEXT" && column.sourceType!="MEMO"))) throw fail("AllowZeroLength benötigt einen nachgewiesenen Text-/Memo-Quelltyp");
        const bool jetManaged=sourceCounterStates.contains(column.name);
        auto storedDefault=column.sqlDefault;
        if(column.sqliteType=="DECIMAL_EXACT" && column.hasDefault && storedDefault!="NULL") {
            const auto encoded=decimalSqlKey(decimalLiteral(storedDefault.toStdString()));
            storedDefault="X'"+QString::fromLatin1(QByteArray(reinterpret_cast<const char*>(encoded.data()),encoded.size()).toHex())+"'";
        }
        if(column.sqliteType=="CURRENCY_TICKS" && column.hasDefault && storedDefault!="NULL") {
            const auto ticks=accessCurrencyLiteralTicks(storedDefault);
            if(!ticks) throw fail("Currency-Standardwert benötigt ein exaktes Zahlenliteral mit bis zu vier Nachkommastellen");
            storedDefault=QString::number(*ticks);
        }
        definitions << sqlQuote(column.name) + ' ' + (jetManaged ? QString("INT") : column.sqliteType)
            + (nativeCounter(column) ? " PRIMARY KEY AUTOINCREMENT" : descendingSinglePrimary && column.primaryKeyOrder ? " PRIMARY KEY DESC" : QString{})
            + (!verifiedAttachments && !nativeCounter(column) && column.autoNumber ? " DEFAULT ("+accessCounterDefault(tableName,column.name)+")" : QString{})
            + (!column.autoNumber && column.hasDefault ? " DEFAULT "+storedDefault : QString{})
            + (column.sqliteType=="DECIMAL_EXACT" ? " CHECK (linaccess_jet_decimal_field_valid("+sqlQuote(column.name)+","+QString::number(column.sourcePrecision)+","+QString::number(column.sourceScale)+"))" : QString{})
            + (column.sqliteType=="CURRENCY_TICKS" ? " CHECK (typeof("+sqlQuote(column.name)+") IN ('integer','null'))" : QString{})
            + (column.required || properties.required.value_or(false) || column.primaryKeyOrder || column.autoNumber ? " NOT NULL" : "")
            + ((properties.allowZeroLength && !*properties.allowZeroLength) || (verifiedAbsentProperties && properties.allowZeroLengthAbsent) ? " CHECK (linaccess_jet_nonempty_text("+sqlQuote(column.name)+"))" : QString{})
            + (column.sourceSize>0 ? " CHECK (linaccess_jet_text_capacity("+sqlQuote(column.name)+","+QString::number(column.sourceSize)+"))" : QString{});
    }

    QStringList primary;
    for (int order = 1; order <= columns.size(); ++order)
        for (const auto& col : columns)
            if (col.primaryKeyOrder == order) primary << sqlQuote(col.name)+(primaryDirections.value(col.name) ? " DESC" : " ASC");
    const bool inlineKey=descendingSinglePrimary || std::any_of(columns.cbegin(),columns.cend(),nativeCounter);
    if (!primary.empty() && !inlineKey) definitions << "PRIMARY KEY (" + primary.join(',') + ")";
    for (const auto& key : schema.foreignKeys) {
        QStringList child, parent;
        for (const auto& name : key.columns) child << sqlQuote(name);
        for (const auto& name : key.parentColumns) parent << sqlQuote(name);
        definitions << "FOREIGN KEY (" + child.join(',') + ") REFERENCES " + sqlQuote(key.parentTable)
            + " (" + parent.join(',') + ") ON UPDATE " + (key.cascadeUpdate ? "CASCADE" : "NO ACTION")
            + " ON DELETE " + (key.cascadeDelete ? "CASCADE" : "NO ACTION")
            + " DEFERRABLE INITIALLY DEFERRED";
    }
    installJetSqlFunctions(db);
    QSqlQuery scope(db);
    if (!scope.exec("SAVEPOINT la_table_import")) throw fail(scope.lastError().text());
    try {
        QSqlQuery query(db);
        if (!insertOnly && !query.exec("CREATE TABLE " + sqlQuote(tableName) + " (" + definitions.join(",") + ")"))
            throw fail("CREATE TABLE: " + query.lastError().text());
        if (!verifiedAttachments && !insertOnly) for (const auto& column:columns) if (column.autoNumber && !nativeCounter(column)) createAccessCounter(db,tableName,column.name);
        if(!verifiedAttachments && !insertOnly) for(const auto& column:columns) if(sourceCounterStates.contains(column.name)) {
            createJetLongCounter(db,tableName,column.name);
            protectAccessCounterUpdates(db,tableName,column.name);
        }
        QStringList placeholders;
        for (int i = 0; i < columns.size(); ++i) placeholders << "?";
        if (rows.size() > 1 && !query.prepare("INSERT INTO " + sqlQuote(tableName) + " VALUES ("
                           + placeholders.join(',') + ")"))
            throw fail("INSERT: " + query.lastError().text());
        for (std::size_t r = 1; r < rows.size(); ++r) {
            if (rows[r].size() != static_cast<std::size_t>(columns.size()))
                throw fail("CSV-Zeile mit abweichender Feldanzahl: " + QString::number(r));
            for (int c = 0; c < columns.size(); ++c) {
                const auto& cell = rows[r][c];
                const QString value = QString::fromUtf8(cell.value.data(), cell.value.size());
                QVariant converted;
                const auto proof=exactSingles ? exactSingles->columns.constFind(columns[c].name.toCaseFolded()) : QMap<QString,QVector<std::optional<float>>>::const_iterator{};
                const bool hasSingleProof=exactSingles && proof!=exactSingles->columns.cend();
                const auto doubleProof=exactDoubles ? exactDoubles->columns.constFind(columns[c].name.toCaseFolded()) : QMap<QString,QVector<std::optional<double>>>::const_iterator{};
                const bool hasDoubleProof=exactDoubles && doubleProof!=exactDoubles->columns.cend();
                const bool csvNull=!cell.quoted && cell.value=="\x1e";
                std::optional<qint64> currencyTicks;
                if(columns[c].sqliteType=="CURRENCY_TICKS") {
                    if(!exactCurrency) throw fail("Currency-Rohdaten fehlen");
                    const auto found=exactCurrency->columns.constFind(columns[c].name.toCaseFolded());
                    if(found==exactCurrency->columns.cend()) throw fail("Currency-Quellspalte fehlt");
                    currencyTicks=found.value()[static_cast<qsizetype>(r-1)];
                    if(currencyTicks.has_value()==csvNull) throw fail("Currency-NULL-Wert und CSV widersprechen sich");
                }
                if(hasSingleProof && ((*proof)[static_cast<qsizetype>(r-1)].has_value()==csvNull)) throw fail("Single-NULL-Quelle und CSV widersprechen sich");
                if(hasDoubleProof && ((*doubleProof)[static_cast<qsizetype>(r-1)].has_value()==csvNull)) throw fail("Double-NULL-Quelle und CSV widersprechen sich");
                std::optional<QString> decimalSource;
                if(exactDecimals && columns[c].sqliteType=="DECIMAL_EXACT") {const auto found=exactDecimals->columns.constFind(columns[c].name.toCaseFolded());if(found==exactDecimals->columns.cend()) throw fail("Decimal-Quellspalte fehlt");decimalSource=found.value()[static_cast<qsizetype>(r-1)];if(decimalSource.has_value()==csvNull) throw fail("Decimal-NULL-Quelle und CSV widersprechen sich");}
                // ASCII 0x1E is supplied by `mdb-export -0`: only unquoted
                // single-character markers mean NULL, not quoted literal text.
                if (!cell.quoted && cell.value == "\x1e") {
                    converted = QVariant();
                } else if(currencyTicks) {
                    if(!mdbCurrencyExportMatches(value,*currencyTicks)) throw fail("Currency-Rohwert und CSV widersprechen sich");
                    converted=QVariant::fromValue(*currencyTicks);
                } else if(columns[c].sqliteType=="DECIMAL_EXACT") {
                    const auto decimal=decimalLiteral(value.toStdString());if(!decimalFitsField(decimal,columns[c].sourcePrecision,columns[c].sourceScale)) throw fail("Decimal-Wert überschreitet Präzision/Skala");
                    const auto bytes=decimalSqlKey(decimal);if(decimalSource && bytes!=decimalSqlKey(decimalLiteral(decimalSource->toStdString()))) throw fail("Decimal-Rohwert und CSV-Snapshot widersprechen sich");
                    converted=QByteArray(reinterpret_cast<const char*>(bytes.data()),bytes.size());
                } else if (columns[c].sourceType == "BOOLEAN" || columns[c].sourceType == "BIT") {
                    if (value == "1" || value == "-1" || value.compare("TRUE",Qt::CaseInsensitive) == 0) converted = qlonglong(-1);
                    else if (value == "0" || value.compare("FALSE",Qt::CaseInsensitive) == 0) converted = qlonglong(0);
                    else throw fail("Ungültiger Boolean-Exportwert");
                } else if (columns[c].sqliteType == "BLOB") {
                    if(binaryEncoding!=AccessBinaryEncoding::MdbToolsHex)
                        throw fail("Nicht-NULL-Binärdaten benötigen einen ausdrücklich gewählten Hexexport");
                    converted=decodeMdbBinaryHex(cell.value);
                } else if (columns[c].sqliteType == "INTEGER") {
                    bool ok = false;
                    const auto number = value.toLongLong(&ok);
                    if (!ok) throw fail("Ungültiger INTEGER-Wert in Zeile " + QString::number(r));
                    // A read-only ACE snapshot retains the proven scalar counter
                    // as source evidence, never as an active allocator. Even a
                    // rejected SQLite insert must not reserve a source ID.
                    if(verifiedAttachments && sourceCounterStates.contains(columns[c].name) &&
                       (number<std::numeric_limits<qint32>::min() || number>sourceCounterStates.value(columns[c].name)))
                        throw fail("ACE-AutoWert widerspricht dem gespeicherten Quellstand");
                    converted = number;
                } else if(hasDoubleProof) {
                    const auto exact=(*doubleProof)[static_cast<qsizetype>(r-1)].value();
                    if(!mdbFloatingExportMatches(value,exact,16)) throw fail("Double-Rohwert und CSV-Snapshot widersprechen sich");
                    converted=exact;
                } else if(hasSingleProof) {
                    const auto exact=(*proof)[static_cast<qsizetype>(r-1)].value();
                    if(!mdbFloatingExportMatches(value,static_cast<double>(exact),8)) throw fail("Single-Rohwert und CSV-Snapshot widersprechen sich");
                    converted=static_cast<double>(exact);
                } else if (columns[c].sqliteType == "REAL") {
                    bool ok = false;
                    const auto number = value.toDouble(&ok);
                    if (!ok) throw fail("Ungültiger REAL-Wert in Zeile " + QString::number(r));
                    converted = number;
                } else converted = value;
                query.bindValue(c, converted);
            }
            if (!query.exec()) throw fail("INSERT: " + query.lastError().text());
        }
        for(const auto& column:columns) if(!verifiedAttachments && sourceCounterStates.contains(column.name))
            restoreAccessCounter(db,tableName,column.name,sourceCounterStates.value(column.name),nativeCounter(column));
        if (!insertOnly) {
            for (const auto& index : schema.indexes) {
                QStringList fields;
                if(!index.descending.isEmpty() && index.descending.size()!=index.columns.size()) throw fail("Indexrichtungen unvollständig");
                for (qsizetype ordinal=0;ordinal<index.columns.size();++ordinal) {
                    const auto& name=index.columns[ordinal];
                    if (!seen.contains(name.toCaseFolded())) throw fail("Indexspalte fehlt");
                    fields << sqlQuote(name)+(index.descending.isEmpty() || !index.descending[ordinal] ? " ASC" : " DESC");
                }
                if (fields.empty()) throw fail("Leerer Index");
                // Access index names are table-scoped; SQLite names are database-scoped.
                const auto indexName = tableName + "_" + index.name;
                if (!query.exec("CREATE " + QString(index.unique ? "UNIQUE " : "") + "INDEX "
                                + sqlQuote(indexName) + " ON " + sqlQuote(tableName)
                                + " (" + fields.join(',') + ")"))
                    throw fail("CREATE INDEX: " + query.lastError().text());
            }
            if (!query.exec("CREATE TABLE IF NOT EXISTS _la_table_schema "
                            "(table_name TEXT PRIMARY KEY, definition TEXT NOT NULL)"))
                throw fail(query.lastError().text());
            QJsonArray metadata;
            for (const auto& col : columns) {QJsonObject entry{
                {"name", col.name}, {"source_type", col.sourceType}, {"sqlite_type", col.sqliteType},
                {"required", col.required}, {"primary_key_order", col.primaryKeyOrder},
                {"auto_number", col.autoNumber}, {"auto_number_native", col.autoNumber && !verifiedAttachments},
                {"source_origin", col.sourceOrigin}, {"source_size", col.sourceSize},
                {"source_precision",col.sourcePrecision},{"source_scale",col.sourceScale},
                {"has_default", col.hasDefault}, {"source_default", col.sourceDefault}, {"default_sql", col.sqlDefault},
                {"default_native", col.hasDefault && !col.autoNumber}};
                if(verifiedAttachments && sourceCounterStates.contains(col.name)) entry.insert("source_counter_last_value",sourceCounterStates.value(col.name));
                if(sourceDisplay && sourceDisplay->contains(col.name.toCaseFolded())) {entry.insert("source_display_properties_proven",true);const auto properties=sourceDisplay->value(col.name.toCaseFolded());if(properties.formatProven) entry.insert("source_format_properties_proven",true);if(properties.format) {entry.insert("source_format",*properties.format);entry.insert("source_format_id",QUuid::createUuid().toString(QUuid::WithoutBraces));}if(verifiedAbsentProperties && properties.defaultAbsent &&
                    (!col.hasDefault || ((col.sourceType=="BOOLEAN" || col.sourceType=="BIT") && col.sqlDefault=="0")))
                    entry.insert("source_default_absent",true);
                if(verifiedAbsentProperties && properties.presentation) entry.insert("source_presentation",*properties.presentation);
                if(verifiedAbsentProperties && properties.inputMaskProven) entry.insert("source_input_mask_proven",true);
                if(properties.required) entry.insert("source_required",*properties.required);else if(verifiedAbsentProperties && properties.requiredAbsent) entry.insert("source_required",false);if(properties.allowZeroLength) entry.insert("source_allow_zero_length",*properties.allowZeroLength);else if(verifiedAbsentProperties && properties.allowZeroLengthAbsent) entry.insert("source_allow_zero_length",false);if(properties.caption) {entry.insert("source_caption",*properties.caption);entry.insert("source_caption_id",QUuid::createUuid().toString(QUuid::WithoutBraces));}if(properties.description) {entry.insert("source_description",*properties.description);entry.insert("source_description_id",QUuid::createUuid().toString(QUuid::WithoutBraces));}}metadata.append(entry);}

            query.prepare("INSERT INTO _la_table_schema VALUES (?,?)");
            query.addBindValue(tableName);
            query.addBindValue(QString::fromUtf8(QJsonDocument(metadata).toJson(QJsonDocument::Compact)));
            if (!query.exec()) throw fail(query.lastError().text());
            if(!schema.sourceIndexMetadata.isEmpty()) {
                if(!query.exec("CREATE TABLE IF NOT EXISTS main._la_access_indexes(table_name TEXT PRIMARY KEY,definition TEXT NOT NULL)")) throw fail(query.lastError().text());
                query.prepare("INSERT INTO main._la_access_indexes VALUES(?,?)"); query.addBindValue(tableName); query.addBindValue(QString::fromUtf8(schema.sourceIndexMetadata));
                if(!query.exec()) throw fail(query.lastError().text());
            }
            QSqlQuery log(db);
            if (!log.prepare("INSERT INTO _la_import_log(source_file,kind,name,status,details) "
                             "VALUES (?,?,?,?,?)"))
                throw fail(log.lastError().text());
            log.addBindValue(sourceFile);
            log.addBindValue("table");
            log.addBindValue(tableName);
            log.addBindValue(verifiedAttachments ? "read_only_ace_attachments" : "partial_typed_nulls");
            if(verifiedAttachments) log.addBindValue("Verified ACE2010 parent rows and physical attachment keys copied with source-backed scalar types and linked read-only attachment evidence; no original-format writing or complex-field editing");
            else log.addBindValue("MDBTools schema+CSV; SQLite types and NULLs retained; "
                             "PK, exported indices, literal defaults and proven text capacities retained; explicit hex preserves raw binary bytes; FK retained by full-database import only; OLE rendering and general Access semantics NOT retained");
            if (!log.exec()) throw fail(log.lastError().text());
        }
        if(!directPropertyDigest.isEmpty() && accessSourceDigest(floatingReadPath)!=directPropertyDigest)
            throw fail("Jet4-Feldeigenschaft-Quelle wurde während des Imports verändert");
        if(verifiedAttachments && accessSourceDigest(floatingReadPath)!=verifiedAttachments->sourceSha256.toLatin1()) throw fail("ACE-Quelle wurde während des Imports verändert");
        if(!counterDigest.isEmpty() && accessSourceDigest(floatingReadPath)!=counterDigest) throw fail("AutoWert-Quelle wurde während des Imports verändert");
        if(exactSingles && accessSourceDigest(floatingReadPath)!=exactSingles->sourceDigest) throw fail("Single-Quelle wurde während des Imports verändert");
        if(exactDoubles && accessSourceDigest(floatingReadPath)!=exactDoubles->sourceDigest) throw fail("Double-Quelle wurde während des Imports verändert");
        if(!aceDisplayDigest.isEmpty() && accessSourceDigest(floatingReadPath)!=aceDisplayDigest) throw fail("ACE 2010 Numeric-Quelle wurde während des Imports verändert");
        if(!currencyDigest.isEmpty() && accessSourceDigest(floatingReadPath)!=currencyDigest) throw fail("Currency-Quelle wurde während des Imports verändert");
        if (!scope.exec("RELEASE la_table_import")) throw fail(scope.lastError().text());
    } catch (...) {
        scope.exec("ROLLBACK TO la_table_import");
        scope.exec("RELEASE la_table_import");
        throw;
    }
}

void importAccessTable(QSqlDatabase db, const QString& sourceFile,
                       const QString& tableName, const AccessTableSchema& schema,
                       const std::vector<std::vector<CsvField>>& rows,AccessBinaryEncoding binaryEncoding,AccessFloatingSource floatingSource) {
    importAccessTablePhase(db, sourceFile, tableName, schema, rows,ImportPhase::Complete,binaryEncoding,floatingSource);
}

void importAccessTable(QSqlDatabase db, const QString& sourceFile,
                       const QString& tableName, const QVector<AccessColumn>& columns,
                       const std::vector<std::vector<CsvField>>& rows,AccessBinaryEncoding binaryEncoding,AccessFloatingSource floatingSource) {
    importAccessTable(db, sourceFile, tableName, AccessTableSchema{columns, {}, {}}, rows,binaryEncoding,floatingSource);
}
namespace {
QString aceReadOnlyTrigger(const QString& table,const QString& event) {
    return "_la_ace_ro_"+QString::fromLatin1(QCryptographicHash::hash(table.toUtf8(),QCryptographicHash::Sha256).toHex())+"_"+event.toLower();
}
QString aceReadOnlyTriggerBody(const QString& table,const QString& event) {
    return "CREATE TRIGGER "+sqlQuote(aceReadOnlyTrigger(table,event))+" BEFORE "+event+" ON "+sqlQuote(table)+
        " BEGIN SELECT RAISE(ABORT,'LinAccess ACE snapshot read-only'); END";
}
QString aceArchiveGuardName(qint64 archive,const QString& event) {
    return "_la_ace_archive_ro_"+QString::number(archive)+"_"+event.toLower();
}
QString aceArchiveGuardBody(qint64 archive,const QString& event,const QString& hash,QString table) {
    // Match INSERT replacements by either row identity or the archive's
    // unique source identity, not only an automatically assigned row ID.
    table.replace("'","''");const auto id=QString::number(archive);
    const auto condition=event=="INSERT" ? ("NEW.id="+id+" OR (NEW.source_sha256='"+hash+"' AND NEW.kind='ace_attachments' AND NEW.name='"+table+"' AND NEW.format='linaccess-ace-attachments-v1')") : ("OLD.id="+id);
    return "CREATE TRIGGER "+sqlQuote(aceArchiveGuardName(archive,event))+" BEFORE "+event+" ON _la_access_artifacts WHEN "+condition+
        " BEGIN SELECT RAISE(ABORT,'LinAccess ACE snapshot read-only'); END";
}
bool aceSnapshotCatalogExists(QSqlDatabase db) {
    QSqlQuery q(db);if(!q.exec("SELECT 1 FROM main.sqlite_schema WHERE name='_la_ace_attachment_tables' COLLATE NOCASE AND type='table'")) throw fail(q.lastError().text());
    return q.next();
}
}

std::optional<qint64> aceAttachmentTableArchive(QSqlDatabase db,const QString& table) {
    QSqlQuery q(db);
    const auto hasGuard=[&] {
        QSqlQuery guard(db);guard.prepare("SELECT 1 FROM main.sqlite_schema WHERE type='trigger' AND tbl_name=? COLLATE NOCASE AND name GLOB '_la_ace_ro_*'");guard.addBindValue(table);
        if(!guard.exec()) throw fail(guard.lastError().text());return guard.next();
    };
    if(!aceSnapshotCatalogExists(db)) {if(hasGuard()) throw fail("ACE-Tabellenarchiv-Katalog fehlt");return {};}
    if(!q.prepare("SELECT table_name,archive_id,source_sha256 FROM main._la_ace_attachment_tables WHERE table_name=? COLLATE NOCASE")) throw fail(q.lastError().text());
    q.addBindValue(table);if(!q.exec()) throw fail(q.lastError().text());if(!q.next()) {if(hasGuard()) throw fail("ACE-Tabellenarchiv-Zuordnung fehlt");return {};}
    const auto canonical=q.value(0).toString();const auto id=q.value(1).toLongLong();const auto hash=q.value(2).toString();
    static const QRegularExpression hashShape("^[0-9a-f]{64}$");
    if(id<=0 || !hashShape.match(hash).hasMatch() || q.next() || q.lastError().isValid()) throw fail("ACE-Tabellenarchiv ist mehrdeutig oder ungültig");
    q.finish();
    if(!q.prepare("SELECT 1 FROM main._la_access_artifacts WHERE id=? AND source_sha256=? AND name=? AND kind='ace_attachments' AND status='read_only_archive' AND format='linaccess-ace-attachments-v1'")) throw fail(q.lastError().text());
    q.addBindValue(id);q.addBindValue(hash);q.addBindValue(canonical);
    if(!q.exec() || !q.next()) throw fail("ACE-Tabellenarchiv ist nicht verfügbar");q.finish();
    for(const auto& event:{QString("INSERT"),QString("UPDATE"),QString("DELETE")}) {
        if(!q.prepare("SELECT sql FROM main.sqlite_schema WHERE type='trigger' AND name=? AND tbl_name=?")) throw fail(q.lastError().text());
        q.addBindValue(aceReadOnlyTrigger(canonical,event));q.addBindValue(canonical);
        if(!q.exec() || !q.next() || q.value(0).toString()!=aceReadOnlyTriggerBody(canonical,event))
            throw fail("ACE-Tabellenschutz fehlt oder wurde verändert");
        q.finish();
        if(!q.prepare("SELECT sql FROM main.sqlite_schema WHERE type='trigger' AND name=? AND tbl_name='_la_access_artifacts'")) throw fail(q.lastError().text());
        q.addBindValue(aceArchiveGuardName(id,event));
        if(!q.exec() || !q.next() || q.value(0).toString()!=aceArchiveGuardBody(id,event,hash,canonical))
            throw fail("ACE-Anhangsarchivschutz fehlt oder wurde verändert");
        q.finish();
    }
    return id;
}

QByteArray aceAttachmentProtectedSchema(QSqlDatabase db) {
    if(!aceSnapshotCatalogExists(db)) return {};
    QSqlQuery q(db);
    if(!q.exec("SELECT table_name,archive_id,source_sha256 FROM main._la_ace_attachment_tables ORDER BY table_name")) throw fail(q.lastError().text());
    QJsonArray result;QStringList tables;
    while(q.next()) {tables.append(q.value(0).toString());result.append(QJsonArray{q.value(0).toString(),q.value(1).toString(),q.value(2).toString()});}
    if(q.lastError().isValid()) throw fail(q.lastError().text());q.finish();
    for(const auto& table:tables) {
        if(!aceAttachmentTableArchive(db,table)) throw fail("ACE-Tabellenarchiv fehlt");
        q.prepare("SELECT type,name,sql FROM main.sqlite_schema WHERE tbl_name=? ORDER BY type,name");q.addBindValue(table);if(!q.exec()) throw fail(q.lastError().text());
        bool actualTable=false;while(q.next()) {actualTable|=q.value(0).toString()=="table";result.append(QJsonArray{q.value(0).toString(),q.value(1).toString(),q.value(2).toString()});}
        if(!actualTable || q.lastError().isValid()) throw fail("ACE-Tabellendefinition fehlt");q.finish();
        for(const auto& catalog:{QString("_la_table_schema"),QString("_la_access_indexes")}) {
            if(!q.prepare("SELECT definition FROM main."+sqlQuote(catalog)+" WHERE table_name=? COLLATE NOCASE")) throw fail(q.lastError().text());
            q.addBindValue(table);if(!q.exec() || !q.next()) throw fail("ACE-Tabellenschema-Metadaten fehlen");
            result.append(QJsonArray{catalog,table,q.value(0).toString()});
            if(q.next() || q.lastError().isValid()) throw fail("ACE-Tabellenschema-Metadaten sind mehrdeutig");q.finish();
        }
    }
    return QJsonDocument(result).toJson(QJsonDocument::Compact);
}

int aceAttachmentSourceRow(const AccessAttachmentCatalog& evidence,const QMap<QString,QVariant>& keys) {
    int row=0;
    for(const auto& group:evidence.columns) {
        const auto key=keys.constFind(group.name);if(key==keys.cend() || key->isNull()) throw fail("Anhangsschlüssel fehlt");
        const int type=key->metaType().id();
        if(type!=QMetaType::Int && type!=QMetaType::LongLong && type!=QMetaType::UInt && type!=QMetaType::ULongLong)
            throw fail("Anhangsschlüssel ist kein gespeicherter Ganzzahlwert");
        bool valid=false;const auto value=key->toLongLong(&valid);
        if(!valid || value<=0 || value>std::numeric_limits<int>::max()) throw fail("Ungültiger Anhangsschlüssel");
        int found=0;for(const auto& parent:group.parents) if(parent.key==value) {if(found) throw fail("Mehrdeutige Anhangszuordnung");found=parent.row;}
        if(!found || (row && row!=found)) throw fail("Anhangszuordnungen widersprechen dem Datensatz");row=found;
    }
    if(!row) throw fail("Keine nachgewiesene Anhangszuordnung");return row;
}

qint64 importAceAttachmentTable(QSqlDatabase db,const QString& sourceFile,const QString& table,const QString& expectedHash) {
    if(!db.isOpen() || db.tables(QSql::AllTables).contains(table,Qt::CaseInsensitive)) throw fail("Zieltabelle existiert bereits oder Projekt ist nicht geöffnet");
    QTemporaryDir snapshot;
    if(!snapshot.isValid()) throw fail("Temporäre ACE-Kopie kann nicht angelegt werden");
    const auto hash=accessSourceDigest(sourceFile);
    const auto copy=snapshot.filePath("source.accdb");
    if(hash!=expectedHash.toLatin1() || !QFile::copy(sourceFile,copy) || accessSourceDigest(copy)!=hash) throw fail("ACE-Quelle wurde seit der Vorschau verändert");
    auto preview=readAceAttachmentPreview(copy,table);
    if(preview.evidence.sourceSha256.toLatin1()!=hash || !preview.evidence.unsupportedColumns.isEmpty())
        throw fail("ACE-Tabellen mit weiteren Komplexfeldtypen können nicht vollständig übernommen werden");
    auto lines=AccessCatalog(copy).tableSchema(table,true).split('\n');
    QSet<QString> remaining;
    for(const auto& group:preview.evidence.columns) remaining.insert(group.name);
    static const QRegularExpression field(R"(^\s*`((?:``|[^`])+)`\s+(Unknown_0012)\b)",QRegularExpression::CaseInsensitiveOption);
    for(auto& line:lines) {
        const auto match=field.match(line);if(!match.hasMatch()) continue;
        const auto name=match.captured(1).replace("``","`");
        if(!remaining.remove(name)) throw fail("ACE-Komplexfeld nicht verifiziert");
        line.replace(match.capturedStart(2),match.capturedLength(2),"INTEGER");
    }
    if(!remaining.isEmpty()) throw fail("ACE-Komplexschema ist unvollständig");
    auto schema=parseMdbSchema(lines.join('\n'));
    if(schema.columns.size()!=preview.columns.size()) throw fail("ACE-Tabellenschema widerspricht der Vorschau");
    for(int col=0;col<schema.columns.size();++col) {
        auto& column=schema.columns[col];
        if(column.name!=preview.columns[col].name) throw fail("ACE-Tabellenspalten widersprechen der Vorschau");
        if(preview.columns[col].sourceType=="ACE_ATTACHMENT_KEY") {
            if(column.sourceType!="UNKNOWN_0012" || column.sqliteType!="INTEGER" || column.autoNumber || column.hasDefault)
                throw fail("ACE-Komplexschlüssel hat unerwartete Typmetadaten");
            column.sourceType="ACE_ATTACHMENT_KEY";column.required=true;
        }
    }
    QSqlQuery q(db);const auto require=[&](bool ok){if(!ok) throw fail(q.lastError().text());};
    require(q.exec("SAVEPOINT linaccess_ace_table"));
    try {
        importAccessTablePhase(db,sourceFile,table,schema,preview.rows,ImportPhase::Complete,AccessBinaryEncoding::MdbToolsHex,AccessFloatingSource::NativeMdbBits,copy,&preview.evidence);
        const auto id=storeAceAttachmentArchive(db,sourceFile,table,expectedHash);
        require(q.exec("CREATE TABLE IF NOT EXISTS main._la_ace_attachment_tables(table_name TEXT PRIMARY KEY COLLATE NOCASE,archive_id INTEGER NOT NULL UNIQUE,source_sha256 TEXT NOT NULL)"));
        require(q.prepare("INSERT INTO main._la_ace_attachment_tables VALUES(?,?,?)"));q.addBindValue(table);q.addBindValue(id);q.addBindValue(expectedHash);require(q.exec());q.finish();
        for(const auto& event:{QString("INSERT"),QString("UPDATE"),QString("DELETE")}) {
            require(q.exec(aceReadOnlyTriggerBody(table,event)));require(q.exec(aceArchiveGuardBody(id,event,expectedHash,table)));
        }
        if(aceAttachmentTableArchive(db,table)!=id || accessSourceDigest(sourceFile)!=hash)
            throw fail("ACE-Tabellenarchiv oder Originalquelle konnte nicht abschließend verifiziert werden");
        require(q.exec("RELEASE linaccess_ace_table"));return id;
    } catch(...) {q.finish();q.exec("ROLLBACK TO linaccess_ace_table");q.exec("RELEASE linaccess_ace_table");throw;}
}

qint64 importJet4Table(QSqlDatabase db,const QString& sourceFile,const QString& sourceTable,
                       const QString& destination,bool structureOnly,const QByteArray& expectedHash) {
    const auto validName=[](const QString& name){
        return !name.isEmpty() && name==name.trimmed() && name.size()<=64 && name.isValidUtf16() &&
            !name.contains(QRegularExpression(R"([\x00-\x1f\x7f.![\]`])")) &&
            !name.startsWith("_la_",Qt::CaseInsensitive) && !name.startsWith("sqlite_",Qt::CaseInsensitive) &&
            !name.startsWith("MSys",Qt::CaseInsensitive) && !name.startsWith('~');
    };
    if(!db.isOpen() || !validName(sourceTable) || !validName(destination))throw fail("TransferDatabase benötigt gültige Tabellennamen");
    const QFileInfo file(sourceFile),project(db.databaseName());
    if(!file.isAbsolute() || file.isSymLink() || !file.isFile() || file.suffix().compare("mdb",Qt::CaseInsensitive)!=0 ||
        file.size()<1 || file.size()>2147483648LL)throw fail("TransferDatabase benötigt eine lokale gewöhnliche Jet-4-MDB-Datei");
    if(project.exists()) {
        std::error_code error;
        if(std::filesystem::equivalent(QFile::encodeName(file.absoluteFilePath()).constData(),QFile::encodeName(project.absoluteFilePath()).constData(),error) || error)
            throw fail("TransferDatabase darf nicht dieselbe Datenbank als Quelle verwenden");
    }
    const auto checkDestination=[&] {
        QSqlQuery check(db);bool log=false,objects=false,artifacts=false;
        for(const auto& schema:{QString("main"),QString("temp")}) {
            if(!check.exec("SELECT type,name FROM "+schema+".sqlite_schema"))throw fail(check.lastError().text());
            while(check.next()) {
                const auto type=check.value(0).toString(),name=check.value(1).toString();
                if(name.compare(destination,Qt::CaseInsensitive)==0 ||
                   (schema=="temp" && name.startsWith("_la_",Qt::CaseInsensitive)))
                    throw fail("Zielname existiert bereits oder der Projektkatalog ist überschattet");
                if(schema=="main" && type=="table"){
                    log|=name=="_la_import_log";objects|=name=="_la_objects";artifacts|=name=="_la_access_artifacts";
                }
            }
            if(check.lastError().isValid())throw fail(check.lastError().text());
            check.finish();
        }
        if(!log)throw fail("TransferDatabase benötigt ein geöffnetes LinAccess-Projekt");
        for(const auto& catalog:{QString("_la_objects"),QString("_la_access_artifacts")}){
            if((catalog=="_la_objects"&&!objects)||(catalog=="_la_access_artifacts"&&!artifacts))continue;
            if(!check.exec("SELECT name FROM main."+catalog+" WHERE kind='query'"))throw fail(check.lastError().text());
            while(check.next())if(check.value(0).toString().compare(destination,Qt::CaseInsensitive)==0)throw fail("Zielname wird bereits von einer Abfrage verwendet");
            if(check.lastError().isValid())throw fail(check.lastError().text());
            check.finish();
        }
    };
    checkDestination();
    const auto hash=accessSourceDigest(file.absoluteFilePath());
    if(!expectedHash.isEmpty() && expectedHash!=hash)throw fail("Die MDB-Quelle wurde seit der Vorschau verändert");
    QTemporaryDir snapshot;if(!snapshot.isValid())throw fail("Temporäre MDB-Kopie kann nicht angelegt werden");
    const auto readPath=snapshot.filePath("source.mdb");
    if(!QFile::copy(file.absoluteFilePath(),readPath) || accessSourceDigest(readPath)!=hash ||
        accessSourceDigest(file.absoluteFilePath())!=hash)throw fail("Die MDB-Quelle wurde während der Kopie verändert");
    AccessCatalog catalog(readPath);
    if(catalog.formatVersion()!="JET4")throw fail("TransferDatabase unterstützt nur Jet 4 (Access 2000–2003)");
    QString canonical;
    for(const auto& object:catalog.objects())if(object.kind=="table"&&!object.internal && object.name.compare(sourceTable,Qt::CaseInsensitive)==0) {
        if(!canonical.isEmpty())throw fail("Mehrdeutige MDB-Quelltabelle");canonical=object.name;
    }
    if(canonical.isEmpty())throw fail("Lokale MDB-Quelltabelle nicht gefunden (verknüpfte Tabellen werden nicht importiert)");
    const auto schema=parseMdbSchema(catalog.tableSchema(canonical));
    const auto evidence=QJsonDocument::fromJson(schema.sourceIndexMetadata).object();
    if(schema.columns.isEmpty() || evidence.value("source_sha256").toString().toLatin1()!=hash ||
        evidence.value("source_format").toString()!="JET4" || evidence.value("source_table").toString()!=canonical)
        throw fail("Die Quelltabellenstruktur konnte nicht eindeutig verifiziert werden");
    std::vector<std::vector<CsvField>> rows;
    if(structureOnly) {
        // A new empty Access table's AutoNumber allocation is not the same
        // question as preserving the allocator in a full data+schema copy.
        if(std::any_of(schema.columns.cbegin(),schema.columns.cend(),[](const auto& c){return c.autoNumber;}))
            throw fail("Strukturimport mit AutoWert benötigt eine bestätigte Access-2003-Zählerregel");
        std::vector<CsvField> header;for(const auto& column:schema.columns)header.push_back({column.name.toUtf8().toStdString(),true});
        rows.push_back(std::move(header));
    } else {
        const auto csv=AccessCatalog::exportTable(readPath,canonical,true);
        rows=parseCsvDetailed(std::string_view(csv.constData(),csv.size()));
    }
    checkDestination();
    QSqlQuery scope(db);if(!scope.exec("SAVEPOINT la_jet4_single_transfer"))throw fail(scope.lastError().text());
    try {
        importAccessTablePhase(db,file.absoluteFilePath(),destination,schema,rows,ImportPhase::Complete,
            AccessBinaryEncoding::MdbToolsHex,AccessFloatingSource::NativeMdbBits,readPath);
        if(accessSourceDigest(readPath)!=hash || accessSourceDigest(file.absoluteFilePath())!=hash)
            throw fail("Die MDB-Quelle wurde während des Imports verändert");
        if(!scope.exec("RELEASE la_jet4_single_transfer"))throw fail(scope.lastError().text());
    } catch(...) {scope.exec("ROLLBACK TO la_jet4_single_transfer");scope.exec("RELEASE la_jet4_single_transfer");throw;}
    return static_cast<qint64>(rows.size()-1);
}

int importAccessDatabase(QSqlDatabase db, const QString& sourceFile) {
    // Read every schema and row from one immutable working copy. In particular,
    // restoring/replacing a source while importing must never mix two versions.
    QTemporaryDir snapshot;
    if (!snapshot.isValid()) throw fail("Temporäre MDB-Kopie kann nicht angelegt werden");
    QFile source(sourceFile);
    if (!source.open(QIODevice::ReadOnly)) throw fail("MDB-Quelle kann nicht gelesen werden");
    QCryptographicHash hash(QCryptographicHash::Sha256);
    if (!hash.addData(&source)) throw fail("MDB-Quelle kann nicht vollständig gelesen werden");
    const auto before = hash.result();
    source.close();
    const auto readPath = snapshot.filePath("source.mdb");
    if (!QFile::copy(sourceFile, readPath)) throw fail("MDB-Kopie fehlgeschlagen");
    QFile copy(readPath);
    if (!copy.open(QIODevice::ReadOnly)) throw fail("MDB-Kopie kann nicht gelesen werden");
    hash.reset();
    if (!hash.addData(&copy) || hash.result() != before) throw fail("MDB-Quelle wurde während der Kopie verändert");
    copy.close();
    AccessCatalog catalog(readPath);
    const auto tables = QString::fromUtf8(AccessCatalog::tool("mdb-tables", {"-1", readPath}))
        .split('\n', Qt::SkipEmptyParts);
    QMap<QString, AccessTableSchema> schemas;
    for (const auto& table : tables) {
        if (table.startsWith("MSys", Qt::CaseInsensitive)) continue;
        if (db.tables().contains(table, Qt::CaseInsensitive))
            throw fail("Zieltabelle existiert bereits; vollständiger Import wurde nicht begonnen");
        auto schema = parseMdbSchema(catalog.tableSchema(table));
        if (schema.columns.empty()) throw fail("Nicht unterstütztes Tabellenschema");
        schemas.insert(table, schema);
    }
    QMap<QString, QVector<AccessRelation>> groups;
    for (const auto& relation : catalog.relationships()) groups[relation.name].append(relation);
    for (auto relations : groups) {
        std::sort(relations.begin(), relations.end(), [](const auto& a, const auto& b) { return a.ordinal < b.ordinal; });
        const auto& first = relations.first();
        if ((first.flags & 2) || !schemas.contains(first.childTable) || !schemas.contains(first.parentTable)) continue;
        AccessForeignKey key;
        key.parentTable = first.parentTable;
        key.cascadeUpdate = first.flags & 0x100;
        key.cascadeDelete = first.flags & 0x1000;
        for (const auto& relation : relations) {
            key.columns << relation.childColumn;
            key.parentColumns << relation.parentColumn;
        }
        schemas[first.childTable].foreignKeys.append(key);
    }
    QSqlQuery query(db);
    if (!query.exec("PRAGMA foreign_keys=ON")) throw fail(query.lastError().text());
    if (!query.exec("PRAGMA foreign_keys") || !query.next() || !query.value(0).toBool())
        throw fail("Fremdschlüsselprüfung muss vor der Importtransaktion aktiviert sein");
    query.finish();
    if (!db.transaction()) throw fail(db.lastError().text());
    try {
        if (!query.exec("CREATE TABLE IF NOT EXISTS _la_access_relations "
                        "(source_file TEXT, name TEXT, flags INTEGER, ordinal INTEGER, "
                        "child_table TEXT, child_column TEXT, parent_table TEXT, parent_column TEXT)"))
            throw fail(query.lastError().text());
        for (const auto& relations : groups) for (const auto& r : relations) {
            query.prepare("INSERT INTO _la_access_relations VALUES (?,?,?,?,?,?,?,?)");
            for (const auto& value : QVariantList{sourceFile, r.name, r.flags, r.ordinal,
                  r.childTable, r.childColumn, r.parentTable, r.parentColumn}) query.addBindValue(value);
            if (!query.exec()) throw fail(query.lastError().text());
        }
        // Create all referenced tables before preparing any INSERT. Deferred
        // constraints alone do not allow SQLite to reference a missing table.
        for (auto it = schemas.cbegin(); it != schemas.cend(); ++it) {
            std::vector<CsvField> header;
            for (const auto& col : it.value().columns) header.push_back({col.name.toUtf8().toStdString(), true});
            importAccessTablePhase(db, sourceFile, it.key(), it.value(), {header},ImportPhase::CreateSchema,AccessBinaryEncoding::MdbToolsHex,AccessFloatingSource::NativeMdbBits,readPath,nullptr,before.toHex());
        }
        for (auto it = schemas.cbegin(); it != schemas.cend(); ++it) {
            const auto csv = AccessCatalog::exportTable(readPath,it.key(),true);
            importAccessTablePhase(db, sourceFile, it.key(), it.value(),
                parseCsvDetailed(std::string_view(csv.constData(), csv.size())), ImportPhase::InsertRows,AccessBinaryEncoding::MdbToolsHex,AccessFloatingSource::NativeMdbBits,readPath);
        }
        if(accessSourceDigest(readPath)!=before.toHex())throw fail("MDB-Snapshot wurde während des Imports verändert");
        if (!db.commit()) throw fail(db.lastError().text());
    } catch (...) { db.rollback(); throw; }
    return schemas.size();
}

}
