#include "access_catalog.hpp"
#include "csv.hpp"

#include <QProcess>
#include <QCoreApplication>
#include <QDir>
#include <QFileInfo>
#include <QJsonDocument>
#include <QJsonObject>
#include <QJsonArray>
#include <QElapsedTimer>
#include <QProcessEnvironment>
#include <QRegularExpression>
#include <QStandardPaths>
#include <QSet>
#include <QFile>
#include <QCryptographicHash>
#include <QSqlQuery>
#include <QSqlError>
#include <limits>

#include <stdexcept>

namespace linaccess {
AccessCatalog::AccessCatalog(QString file) : file_(std::move(file)) {}

QByteArray AccessCatalog::tool(const QString& name, const QStringList& args,
                                const QByteArray& input) {
    auto path = QStandardPaths::findExecutable(name);
    if(name=="linaccess-mdb-metadata") {
        path.clear(); const auto root=QCoreApplication::applicationDirPath();
        for(const auto& candidate:{root+"/linaccess-mdb-metadata",QDir(root).absoluteFilePath("../lib/linaccess/linaccess-mdb-metadata")})
            if(QFileInfo(candidate).isFile() && QFileInfo(candidate).isExecutable()) { path=candidate; break; }
    }
    if (path.isEmpty())
        throw std::runtime_error((name + " fehlt. Installiere mdbtools.").toStdString());
    QProcess process;
    auto environment=QProcessEnvironment::systemEnvironment();
    // GLib parses string options using the child process locale. Keep UTF-8
    // database/table/query arguments valid even when the desktop starts in C.
    environment.insert("LC_ALL","C.UTF-8");
    environment.insert("LANG","C.UTF-8");
    process.setProcessEnvironment(environment);
    process.setProgram(path);
    process.setArguments(args);
    process.start(); // argv only, no shell or command interpolation.
    if (!process.waitForStarted(5000)) throw std::runtime_error("MDBTools konnte nicht starten");
    if (!input.isEmpty()) {
        if (process.write(input) != input.size() || !process.waitForBytesWritten(5000)) {
            process.kill();
            process.waitForFinished(2000);
            throw std::runtime_error("MDBTools: Abfrage konnte nicht übertragen werden");
        }
    }
    process.closeWriteChannel();
    QByteArray result,diagnostics;
    const auto collect=[&] {
        const auto output=process.readAllStandardOutput(),errors=process.readAllStandardError();
        if(output.size()>20*1024*1024-result.size() || errors.size()>64*1024-diagnostics.size()) {
            process.kill(); process.waitForFinished(2000);
            throw std::runtime_error("MDBTools-Ausgabe überschreitet die begrenzte Puffergröße");
        }
        result+=output; diagnostics+=errors;
    };
    QElapsedTimer elapsed; elapsed.start();
    while(process.state()!=QProcess::NotRunning) {
        process.waitForReadyRead(static_cast<int>(qBound<qint64>(qint64{1},30000-elapsed.elapsed(),qint64{100}))); collect();
        if(elapsed.elapsed()>=30000 && process.state()!=QProcess::NotRunning) {
            process.kill(); process.waitForFinished(2000);
            throw std::runtime_error("MDBTools: 30-Sekunden-Zeitlimit");
        }
    }
    collect();
    if (process.exitStatus() != QProcess::NormalExit || process.exitCode() != 0)
        throw std::runtime_error("MDBTools: " + diagnostics.toStdString());
    // MDBTools can report damaged pages while returning exit code zero.
    // Never accept a silently truncated schema or row set in that case.
    const QRegularExpression fatalDiagnostic("beyond EOF|error|failed|unable|could not",
        QRegularExpression::CaseInsensitiveOption);
    if (fatalDiagnostic.match(QString::fromUtf8(diagnostics)).hasMatch())
        throw std::runtime_error("MDBTools meldet einen Lesefehler; Import wurde abgebrochen");
    return result;
}

QByteArray AccessCatalog::exportTable(const QString& source, const QString& table,bool binaryHex) {
    QStringList args{"-D","%Y-%m-%d %H:%M:%S","-T","%Y-%m-%d %H:%M:%S","-0",QString(QChar(0x1e))};
    if(binaryHex) args<<"-b"<<"hex";
    args<<source<<table; return tool("mdb-export",args);
}

QString AccessCatalog::formatVersion() const {
    return QString::fromUtf8(tool("mdb-ver", {file_})).trimmed();
}

QVector<AccessCatalogEntry> AccessCatalog::objects() const {
    // Query only small scalar system columns. MSysObjects contains binary large
    // object properties which MUST NOT be exported as TSV or interpreted as VBA.
    const auto output = tool("mdb-sql", {"-P", "-H", "-F", file_},
                             "SELECT Name, Type, Flags FROM MSysObjects;\n");
    QVector<AccessCatalogEntry> entries;
    for (const auto& row : QString::fromUtf8(output).split('\n', Qt::SkipEmptyParts)) {
        const auto columns = row.split('\t');
        if (columns.size() != 3) continue;
        bool validType = false;
        const int type = columns[1].toInt(&validType);
        if (!validType) continue;
        QString kind;
        switch (type) {
        case 1: kind = "table"; break;
        case 5: kind = "query"; break;
        case 8: kind = "relationship"; break;
        case -32768: kind = "form"; break;
        case -32764: kind = "report"; break;
        case -32761: kind = "module"; break;
        case -32766: kind = "macro"; break;
        default: continue;
        }
        const auto name = columns[0].trimmed();
        if (name.isEmpty()) continue;
        const bool internal = name.startsWith("MSys", Qt::CaseInsensitive)
                            || name.startsWith('~')
                            || columns[2].toInt() != 0;
        entries.append({kind, name, internal});
    }
    return entries;
}

QVector<AccessRelation> AccessCatalog::relationships() const {
    const auto csv = tool("mdb-export", {file_, "MSysRelationships"});
    const auto rows = parseCsv(std::string_view(csv.constData(), csv.size()));
    QVector<AccessRelation> result;
    if (rows.empty()) return result;
    // MDBTools exports: name, flags, columns, order, child, child col, parent, parent col.
    for (std::size_t i = 1; i < rows.size(); ++i) {
        if (rows[i].size() < 8) continue;
        const auto toString = [](const std::string& s) { return QString::fromUtf8(s); };
        result.append({toString(rows[i][4]), toString(rows[i][5]),
                       toString(rows[i][6]), toString(rows[i][7]), toString(rows[i][0]),
                       toString(rows[i][1]).toUInt(), toString(rows[i][3]).toInt()});
    }
    return result;
}

QString AccessCatalog::querySql(const QString& name) const {
    return QString::fromUtf8(tool("mdb-queries", {file_, name})).trimmed();
}

QStringList AccessCatalog::missingQuerySources(const QString& sql) const {
    QSet<QString> existing;
    for (const auto& object : objects()) {
        if (object.kind == "query" || object.kind == "table")
            existing.insert(object.name.toCaseFolded());
    }
    QSet<QString> missing;
    // Bracket-qualified identifiers in Jet SQL: [Object].[Field]. This is a
    // diagnostic heuristic, not a full Jet SQL parser (aliases may be ambiguous).
    const QRegularExpression sourceRef(R"(\[([^\]]+)\]\s*\.)");
    auto match = sourceRef.globalMatch(sql);
    while (match.hasNext()) {
        const auto name = match.next().captured(1);
        if ((name.contains("_tbl_", Qt::CaseInsensitive)
             || name.contains("_qry_", Qt::CaseInsensitive))
            && !existing.contains(name.toCaseFolded())) missing.insert(name);
    }
    auto result = missing.values();
    result.sort(Qt::CaseInsensitive);
    return result;
}

QMap<QString,QString> AccessCatalog::floatingSourceTypes(const QString& accessSchema) {
    QMap<QString,QString> result;
    // MDBTools' Access backend wraps raw names in brackets without escaping ']'.
    // Match the final bracket before the exact type, retaining the name verbatim.
    const QRegularExpression field(R"(^\s*\[(.+)\]\s+(Currency|Single|Double)(?:\s|,|$))",QRegularExpression::CaseInsensitiveOption);
    for(const auto& line:accessSchema.split('\n')) {
        const auto match=field.match(line);
        if(!match.hasMatch()) continue;
        const auto key=match.captured(1),type=match.captured(2).toUpper();
        if(result.contains(key) && result.value(key)!=type) throw std::runtime_error("Conflicting Access floating-type metadata");
        result.insert(key,type);
    }
    return result;
}

QByteArray AccessCatalog::singleValues(const QString& name) const {
    const auto values=tool("linaccess-mdb-metadata",{"--single-values",file_,name});
    if(values.isEmpty() || values.size()>16*1024*1024 || !QJsonDocument::fromJson(values).isObject())
        throw std::runtime_error("Exakte Single-Quelldaten sind nicht verfügbar");
    return values;
}

QByteArray AccessCatalog::doubleValues(const QString& name) const {
    const auto values=tool("linaccess-mdb-metadata",{"--double-values",file_,name});
    if(values.isEmpty() || values.size()>16*1024*1024 || !QJsonDocument::fromJson(values).isObject())
        throw std::runtime_error("Exakte Double-Quelldaten sind nicht verfügbar");
    return values;
}

QByteArray AccessCatalog::decimalValues(const QString& name) const {
    const auto values=tool("linaccess-mdb-metadata",{"--decimal-values",file_,name});
    if(values.isEmpty() || values.size()>16*1024*1024 || !QJsonDocument::fromJson(values).isObject()) throw std::runtime_error("Exakte Decimal-Quelldaten sind nicht verfügbar");
    return values;
}

QByteArray AccessCatalog::currencyValues(const QString& name) const {
    const auto values=tool("linaccess-mdb-metadata",{"--currency-values",file_,name});
    if(values.isEmpty() || values.size()>16*1024*1024 || !QJsonDocument::fromJson(values).isObject())
        throw std::runtime_error("Exakte Currency-Quelldaten sind nicht verfügbar");
    return values;
}

QString AccessCatalog::tableSchema(const QString& name,bool complexSchema) const {
    auto schema = QString::fromUtf8(tool("mdb-schema", {"--default-values", "-T", name, file_, "sqlite"}));
    // MDBTools 1.0.0's SQLite backend omits all keys and indexes. Its MySQL
    // backend exposes them. Read only structural ALTER lines; never execute them.
    {
        const auto metadata = QString::fromUtf8(tool("mdb-schema", {"-T", name, file_, "mysql"}));
        QSet<QString> knownColumns,floatingColumns;
        const bool needKeys = !schema.contains("PRIMARY KEY", Qt::CaseInsensitive);
        const bool needIndexes = !schema.contains("CREATE INDEX", Qt::CaseInsensitive)
            && !schema.contains("CREATE UNIQUE INDEX", Qt::CaseInsensitive);
        const QRegularExpression column(R"(^\s*`((?:``|[^`])+)`\s+([A-Za-z][A-Za-z0-9_]*)(.*)$)");
        for (const auto& line : metadata.split('\n')) {
            const auto field = column.match(line);
            if (field.hasMatch()) {
                const auto columnName=field.captured(1).replace("``","`");
                knownColumns.insert(columnName);
                if(field.captured(2).compare("FLOAT",Qt::CaseInsensitive)==0) floatingColumns.insert(columnName);
                const auto nameBytes = columnName.toUtf8().toHex();
                schema += "\n-- LINACCESS_SOURCE_TYPE " + QString::fromLatin1(nameBytes) + ' ' + field.captured(2).toUpper();
                schema += "\n-- LINACCESS_SOURCE_ORIGIN " + QString::fromLatin1(nameBytes) + " MDBTOOLS_MYSQL";
                if(field.captured(2).compare("VARCHAR",Qt::CaseInsensitive)==0) {
                    const auto length=QRegularExpression(R"(^\s*\(\s*([0-9]+)\s*\))").match(field.captured(3));
                    bool valid=false; const auto size=length.captured(1).toInt(&valid);
                    if(length.hasMatch() && valid && size>=1 && size<=255)
                        schema += "\n-- LINACCESS_SOURCE_SIZE " + QString::fromLatin1(nameBytes) + ' ' + QString::number(size);
                }
                auto modifiers=field.captured(3);
                modifiers.remove(QRegularExpression(R"sql('(?:''|[^'])*'|"(?:""|[^"])*")sql"));
                if (QRegularExpression("\\bauto_increment\\b",QRegularExpression::CaseInsensitiveOption).match(modifiers).hasMatch())
                    schema += "\n-- LINACCESS_AUTO_NUMBER " + QString::fromLatin1(nameBytes);
            }
            if (!line.startsWith("ALTER TABLE ", Qt::CaseInsensitive)) continue;
            if ((needKeys && line.contains(" ADD PRIMARY KEY ", Qt::CaseInsensitive))
                || (needIndexes && (line.contains(" ADD INDEX ", Qt::CaseInsensitive)
                                    || line.contains(" ADD UNIQUE INDEX ", Qt::CaseInsensitive))))
                schema += '\n' + line;
        }
        const auto exactTypes=floatingSourceTypes(QString::fromUtf8(tool("mdb-schema",{"-T",name,file_,"access"})));
        for(auto it=exactTypes.cbegin();it!=exactTypes.cend();++it) {
            if(!knownColumns.contains(it.key())) throw std::runtime_error("Access floating-type column metadata mismatch");
            schema += "\n-- LINACCESS_SOURCE_TYPE " + QString::fromLatin1(it.key().toUtf8().toHex()) + ' ' + it.value();
            schema += "\n-- LINACCESS_SOURCE_ORIGIN " + QString::fromLatin1(it.key().toUtf8().toHex()) + " MDBTOOLS_ACCESS";
            floatingColumns.remove(it.key());
        }
        if(!floatingColumns.isEmpty()) throw std::runtime_error("Access floating source metadata is unavailable");
    }
    const auto indexes=tool("linaccess-mdb-metadata",complexSchema ? QStringList{"--complex-schema",file_,name} : QStringList{file_,name});
    if(indexes.isEmpty() || indexes.size()>1024*1024 || !QJsonDocument::fromJson(indexes).isObject())
        throw std::runtime_error("Originale Indexmetadaten konnten nicht gelesen werden");
    schema+="\n-- LINACCESS_INDEX_METADATA "+QString::fromLatin1(indexes.toHex())+"\n";
    const auto catalog=QJsonDocument::fromJson(indexes).object();
    const auto singleColumns=catalog.value("single_columns");
    if(!singleColumns.isArray()) throw std::runtime_error("Single-Quellmetadaten sind nicht verfügbar");
    if(!catalog.value("double_columns").isArray()) throw std::runtime_error("Double-Quellmetadaten sind nicht verfügbar");
    if(!catalog.value("currency_columns").isArray()) throw std::runtime_error("Currency-Quellmetadaten sind nicht verfügbar");
    return schema;
}
AccessAttachmentCatalog AccessCatalog::attachments(const QString& name) const {
    const auto fail=[] {return std::runtime_error("ACE-Anhangsdaten konnten nicht eindeutig verifiziert werden.");};
    const auto hash=[&] {
        QFile file(file_);if(!file.open(QIODevice::ReadOnly)) throw fail();
        QCryptographicHash digest(QCryptographicHash::Sha256);if(!digest.addData(&file)) throw fail();return QString::fromLatin1(digest.result().toHex());
    };
    const auto before=hash();const auto bytes=tool("linaccess-mdb-metadata",{"--attachment-data",file_,name});
    if(hash()!=before) throw fail();
    return decodeStoredAceAttachmentCatalog(bytes,before,name);
}
AccessAttachmentCatalog decodeStoredAceAttachmentCatalog(const QByteArray& bytes,const QString& before,const QString& name) {
    const auto fail=[] {return std::runtime_error("ACE-Anhangsdaten konnten nicht eindeutig verifiziert werden.");};
    static const QRegularExpression sourceHash("^[0-9a-f]{64}$");
    if(!sourceHash.match(before).hasMatch() || name.trimmed().isEmpty() || name.contains(QChar(0)) || bytes.size()>16*1024*1024) throw fail();
    QJsonParseError error;const auto json=QJsonDocument::fromJson(bytes,&error);const auto root=json.object();
    if(error.error!=QJsonParseError::NoError || !json.isObject() || root.value("format").toString()!="linaccess-ace-attachments-v1" ||
       root.value("source_table").toString()!=name || root.value("source_sha256").toString()!=before ||
       !root.value("columns").isArray() || !root.value("unsupported_columns").isArray()) throw fail();
    const auto groups=root.value("columns").toArray(),unsupported=root.value("unsupported_columns").toArray();
    if(groups.size()+unsupported.size()>8) throw fail();
    const auto integer=[&](const QJsonValue& value,int min,int max) {
        const auto n=value.toInt(min);if(!value.isDouble() || value.toDouble()!=n || n<min || n>max) throw fail();return n;
    };
    const auto text=[&](const QJsonValue& value,bool allowEmpty=false) {
        if(!value.isString()) throw fail();const auto s=value.toString();if((!allowEmpty && s.isEmpty()) || s.size()>32767 || !s.isValidUtf16() || s.contains(QChar(0))) throw fail();
        for(auto ch:s) if(ch.category()==QChar::Other_Control) throw fail();return s;
    };
    AccessAttachmentCatalog result;result.sourceSha256=before;result.sourceTable=name;result.sourceEvidence=bytes;QSet<QString> fields;qsizetype encodedTotal=0,payloadTotal=0;
    for(const auto& item:unsupported) {const auto field=text(item);if(fields.contains(field.toCaseFolded())) throw fail();fields.insert(field.toCaseFolded());result.unsupportedColumns.append(field);}
    for(const auto& item:groups) {
        if(!item.isObject()) throw fail();const auto object=item.toObject();AccessAttachmentColumn column;column.name=text(object.value("column"));
        if(fields.contains(column.name.toCaseFolded()) || !object.value("parents").isArray() || !object.value("attachments").isArray()) throw fail();
        fields.insert(column.name.toCaseFolded());const auto parents=object.value("parents").toArray(),attachments=object.value("attachments").toArray();
        if(parents.size()>10000 || attachments.size()>10000) throw fail();QSet<int> keys,ids;
        for(const auto& parent:parents) {
            if(!parent.isObject()) throw fail();const auto row=parent.toObject();const int ordinal=integer(row.value("row"),1,10000),key=integer(row.value("key"),1,std::numeric_limits<int>::max());
            if(ordinal!=column.parents.size()+1 || keys.contains(key)) throw fail();keys.insert(key);column.parents.append({ordinal,key});
        }
        for(const auto& entry:attachments) {
            if(!entry.isObject()) throw fail();const auto item=entry.toObject();AccessAttachmentRecord record;
            record.id=integer(item.value("id"),1,std::numeric_limits<int>::max());record.parentKey=integer(item.value("key"),1,std::numeric_limits<int>::max());
            if(ids.contains(record.id) || !keys.contains(record.parentKey)) throw fail();ids.insert(record.id);
            record.name=text(item.value("name"));record.fileType=text(item.value("type"),true);
            const auto v=item.value("encoded");if(!v.isString() || v.toString().size()>12*1024*1024) throw fail();
            const auto encoded=v.toString().toLatin1();const auto decoded=QByteArray::fromBase64Encoding(encoded,QByteArray::AbortOnBase64DecodingErrors);
            if(!decoded || decoded.decoded.toBase64()!=encoded || decoded.decoded.size()>8*1024*1024 || decoded.decoded.size()>10*1024*1024-encodedTotal) throw fail();
            record.encoded=decoded.decoded;encodedTotal+=record.encoded.size();const auto data=decodeAccessAttachment(record.encoded);
            if(!data || data->payload.size()>16*1024*1024-payloadTotal) throw fail();record.data=*data;payloadTotal+=record.data.payload.size();
            if(!item.value("flags").isNull()) record.flags=integer(item.value("flags"),std::numeric_limits<int>::min(),std::numeric_limits<int>::max());
            if(!item.value("timestamp_bits").isNull()) {
                const auto stamp=text(item.value("timestamp_bits")).toLatin1();record.timestampBits=QByteArray::fromHex(stamp);
                if(stamp.size()!=16 || record.timestampBits.size()!=8 || record.timestampBits.toHex()!=stamp) throw fail();
            }
            if(!item.value("external_url_present").isBool()) throw fail();record.externalUrlPresent=item.value("external_url_present").toBool();
            column.attachments.append(std::move(record));
        }
        result.columns.append(std::move(column));
    }
    return result;
}

qint64 storeAceAttachmentArchive(QSqlDatabase project,const QString& sourceFile,const QString& table,const QString& expectedHash) {
    if(!project.isOpen()) throw std::runtime_error("Kein geöffnetes LinAccess-Projekt.");
    const auto evidence=AccessCatalog(sourceFile).attachments(table);
    if(evidence.sourceSha256!=expectedHash || evidence.columns.isEmpty()) throw std::runtime_error("Quelle oder Anhangsfelder haben sich geändert bzw. fehlen.");
    const auto evidenceDigest=QStringLiteral("sha256:")+QString::fromLatin1(QCryptographicHash::hash(evidence.sourceEvidence,QCryptographicHash::Sha256).toHex());
    QSqlQuery query(project);const auto require=[&](bool ok) {if(!ok) throw std::runtime_error(query.lastError().text().toStdString());};
    require(query.exec("SAVEPOINT linaccess_ace_archive"));
    try {
        require(query.prepare("SELECT id,status,source_bytes,detail FROM main._la_access_artifacts WHERE source_sha256=? COLLATE NOCASE AND kind='ace_attachments' AND name=? AND format='linaccess-ace-attachments-v1' LIMIT 2"));
        query.addBindValue(expectedHash);query.addBindValue(table);require(query.exec());qint64 id=0;
        if(query.next()) {
            id=query.value(0).toLongLong();const auto same=query.value(1).toString()=="read_only_archive" && query.value(2).toByteArray()==evidence.sourceEvidence && query.value(3).toString()==evidenceDigest;
            if(!same || query.next()) throw std::runtime_error("Ein abweichendes oder mehrdeutiges Anhangsarchiv existiert bereits.");
            require(!query.lastError().isValid());query.finish();
        } else {
            require(!query.lastError().isValid());query.finish();
            require(query.prepare("INSERT INTO main._la_access_artifacts(source_sha256,source_filename,kind,name,status,format,detail,source_bytes) VALUES(?,?,'ace_attachments',?,'read_only_archive','linaccess-ace-attachments-v1',?,?)"));
            query.addBindValue(expectedHash);query.addBindValue(QFileInfo(sourceFile).fileName());query.addBindValue(table);query.addBindValue(evidenceDigest);query.addBindValue(evidence.sourceEvidence);require(query.exec());id=query.lastInsertId().toLongLong();query.finish();
        }
        if(id<=0) throw std::runtime_error("Archiv-ID konnte nicht verifiziert werden.");
        require(query.exec("RELEASE linaccess_ace_archive"));return id;
    } catch(...) {
        query.finish();query.exec("ROLLBACK TO linaccess_ace_archive");query.exec("RELEASE linaccess_ace_archive");throw;
    }
}
AccessAttachmentCatalog loadAceAttachmentArchive(QSqlDatabase project,qint64 artifactId) {
    QSqlQuery query(project);
    if(!query.prepare("SELECT source_sha256,name,source_bytes,detail FROM main._la_access_artifacts WHERE id=? AND kind='ace_attachments' AND status='read_only_archive' AND format='linaccess-ace-attachments-v1' AND length(source_bytes)<=16777216"))
        throw std::runtime_error("Anhangsarchiv nicht lesbar.");
    query.addBindValue(artifactId);
    if(!query.exec() || !query.next()) throw std::runtime_error("Anhangsarchiv nicht gefunden.");
    const auto source=query.value(0).toString(),table=query.value(1).toString();const auto evidence=query.value(2).toByteArray(),digest=query.value(3).toString().toLatin1();query.finish();
    if(digest!=QByteArray("sha256:")+QCryptographicHash::hash(evidence,QCryptographicHash::Sha256).toHex()) throw std::runtime_error("Anhangsarchiv-Prüfsumme stimmt nicht überein.");
    return decodeStoredAceAttachmentCatalog(evidence,source,table);
}

}
