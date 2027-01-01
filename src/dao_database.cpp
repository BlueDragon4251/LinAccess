#include "dao_database.hpp"
#include "access_floating_metadata.hpp"
#include "native_dependency_repair.hpp"
#include "native_project_startup.hpp"
#include "native_observed_record.hpp"
#include "dao_attachment_recordset.hpp"
#include "vba_currency.hpp"
#include "vba_calendar.hpp"
#include "vba_decimal.hpp"
#include "dao_schema_change.hpp"
#include "native_schema_editor.hpp"
#include "native_field_defaults.hpp"
#include "native_field_validation.hpp"
#include "vba_array.hpp"
#include "access_autonumber.hpp"
#include "access_index_metadata.hpp"
#include "access_field_presentation.hpp"
#include "native_table_lookup.hpp"
#include "access_table_import.hpp"
#include "vba_qt_value.hpp"
#include "access_query.hpp"
#include "native_joined_query.hpp"
#include "jet_sql_functions.hpp"
#include "sqlite_execution.hpp"
#include "csv.hpp"
#include <QFile>
#include <QFileInfo>
#include <QSaveFile>
#include "native_output_to.hpp"
#include "vba_default_bindings.hpp"
#include <QXmlStreamReader>
#include <filesystem>
#include <iterator>
#include <cmath>
#include <QSqlError>
#include <QJsonDocument>
#include <QJsonArray>
#include <QJsonObject>
#include <QSqlQuery>
#include <QSqlRecord>
#include <QSqlDriver>
#include <sqlite3.h>
#include <QSet>
#include <QVariant>
#include <QUuid>
#include <QElapsedTimer>
#include <QCryptographicHash>
#include <bit>
#include <QScopeGuard>
#include <QPointer>
#include <QThread>
#include <algorithm>
#include <limits>

namespace linaccess {
namespace {
QString text(std::string_view value) { return QString::fromUtf8(value.data(), value.size()); }
QString quote(QString name) { return '"' + name.replace('"', "\"\"") + '"'; }
std::string lower(std::string_view value) { return text(value).toCaseFolded().toStdString(); }
std::optional<AccessAttachmentCatalog> daoAttachmentEvidence(QSqlDatabase db,const QString& table) {
    try {
        const auto id=aceAttachmentTableArchive(db,table);
        if(!id) return {};
        return loadAceAttachmentArchive(db,*id);
    } catch(const std::exception&) {throw VbaRuntimeError(3251,"DAO: Attachment snapshot evidence could not be verified");}
}
bool aceSnapshotReadOnly(QSqlDatabase db,const QString& table) {
    try {return aceAttachmentTableArchive(db,table).has_value();}
    catch(const std::exception&) {throw VbaRuntimeError(3251,"ACE attachment snapshot protection could not be verified");}
}
void refuseAceSnapshotMutation(QSqlDatabase db,const QString& table) {
    if(aceSnapshotReadOnly(db,table)) throw VbaRuntimeError(3027,"ACE attachment snapshot is read-only");
}
QByteArray protectedAceSchema(QSqlDatabase db) {
    try {return aceAttachmentProtectedSchema(db);}
    catch(const std::exception&) {throw VbaRuntimeError(3251,"ACE attachment snapshot protection could not be verified");}
}

VbaValue longCount(qlonglong value) {
    if(value<std::numeric_limits<std::int32_t>::min() || value>std::numeric_limits<std::int32_t>::max()) throw VbaRuntimeError(6,"DAO count exceeds Long range");
    return VbaValue::longInteger(static_cast<std::int32_t>(value));
}
VbaValue integerCount(qlonglong value) {
    if(value<std::numeric_limits<std::int16_t>::min() || value>std::numeric_limits<std::int16_t>::max()) throw VbaRuntimeError(6,"DAO count exceeds Integer range");
    return VbaValue::integer(static_cast<std::int16_t>(value));
}
int provenDaoFieldType(const QString& declaration) {
    const auto type=declaration.toUpper();
    return type=="DECIMAL_EXACT" ? 20 : (type=="BOOL" || type=="BOOLEAN") ? 1 : type=="DOUBLE" ? 7 : type=="SINGLE_REAL" ? 6 : type=="INTEGER1" ? 2 : type=="INTEGER2" ? 3 : type=="INTEGER4" ? 4 : (type=="CURRENCY_REAL" || type=="CURRENCY_TICKS") ? 5 : (type=="DATE" || type=="DATETIME") ? 8 : type=="BLOB" ? 11 : 0;
}
VbaValue fixedDaoFieldSize(int type) {
    const int size=(type==1 || type==2) ? 1 : type==3 ? 2 : (type==4 || type==6) ? 4
        : (type==5 || type==7 || type==8) ? 8 : (type==11 || type==12) ? 0 : type==15 ? 16 : -1;
    if(size<0) throw VbaRuntimeError(3251,"DAO field size is not proven for this type");
    return VbaValue::longInteger(size);
}
int nativeRecordsetMode(const std::vector<VbaValue>& args,std::size_t index,int fallback=2) {
    if(index>=args.size() || args[index].kind==VbaValue::Kind::Missing) return fallback;
    const auto mode=static_cast<int>(coerceVbaModuleValue(scalarVbaValue(args[index]),"long").number);
    if(mode!=1 && mode!=2 && mode!=4 && mode!=8) throw VbaRuntimeError(3251,"DAO: Native Recordset mode is not supported");
    return mode;
}
bool nativeRecordsetReadOnly(const std::vector<VbaValue>& args,std::size_t optionsIndex,int mode) {
    const auto supplied=[&](std::size_t i){return i<args.size()&&args[i].kind!=VbaValue::Kind::Missing;};
    bool readOnly=false;
    if(supplied(optionsIndex)){
        const auto option=coerceVbaModuleValue(scalarVbaValue(args[optionsIndex]),"long").number;
        if(option!=0&&option!=4)throw VbaRuntimeError(3251,"DAO: Unsupported native OpenRecordset Options");
        readOnly=option==4;
    }
    if(supplied(optionsIndex+1)){
        const auto lock=coerceVbaModuleValue(scalarVbaValue(args[optionsIndex+1]),"long").number;
        if(readOnly || (lock!=4 && !(lock==3 && (mode==1 || mode==2))))throw VbaRuntimeError(3251,"DAO: Unsupported or duplicate native OpenRecordset LockEdit");
        readOnly=lock==4;
    }
    return readOnly;
}
void require(bool valid, const char* message) { if (!valid) throw std::runtime_error(message); }
void exec(QSqlQuery& query, const QString& sql) {
    if (!query.exec(sql)) throw std::runtime_error("DAO: SQL operation failed");
}
[[noreturn]] void queryFailure(const QSqlQuery& query) {
    const auto message = query.lastError().text().toCaseFolded();
    if (const auto code=jetSqlFunctionErrorNumber(message.toUtf8().toStdString()))
        throw VbaRuntimeError(*code,jetSqlFunctionErrorExplanation(query.lastError().databaseText().toUtf8().toStdString()));
    if (message.contains("unique constraint") || message.contains("primary key")) throw VbaRuntimeError(3022,"DAO: Duplicate key");
    bool nativeOk=false;const int nativeCode=query.lastError().nativeErrorCode().toInt(&nativeOk);if((nativeOk && (nativeCode&255)==SQLITE_READONLY) || message.contains("attempt to write a readonly database")) throw VbaRuntimeError(3027,"DAO: Database or object is read-only");
    if (message.contains("not null")) throw VbaRuntimeError(3314,"DAO: Required value missing");
    if (message.contains("already exists")) throw VbaRuntimeError(3010,"DAO: destination table already exists");
    if (message.contains("no such function")) throw VbaRuntimeError(3085,"DAO: SQL function unsupported");
    if (message.contains("no such table")) throw VbaRuntimeError(3078,"DAO: SQL dependency unavailable");
    if ((message.contains("syntax error") || message.contains("incomplete input")) || message.contains("circularly defined")) throw VbaRuntimeError(3075,"DAO: SQL grammar unsupported");
    if(message.contains("rowid alias")) throw VbaRuntimeError(3251,"DAO: Altering rowid-named fields requires supported table reconstruction");
    if (message.contains("interrupted")) throw VbaRuntimeError(3035,"DAO: query execution budget exceeded");
    throw VbaRuntimeError(3146,"DAO: SQL operation failed");
}
bool connectionUpdatable(QSqlDatabase db);
QString physicalRowIdentity(QSqlDatabase db,const QString& table) {
    QSqlQuery query(db);if(!query.exec("PRAGMA table_xinfo("+quote(table)+")")) queryFailure(query);QSet<QString> names;while(query.next()) names.insert(query.value(1).toString().toCaseFolded());if(query.lastError().isValid()) queryFailure(query);query.finish();
    for(const auto& alias:{QString("rowid"),QString("_rowid_"),QString("oid")}) if(!names.contains(alias)) {
        // Keep the fixed alias unquoted: SQLite must resolve an actual hidden
        // identity, never a double-quoted fallback string on WITHOUT ROWID.
        if(!query.exec("SELECT "+alias+" FROM "+quote(table)+" LIMIT 0")) throw VbaRuntimeError(3251,"DAO: Physical row identity unavailable");return alias;
    }
    throw VbaRuntimeError(3251,"DAO: All physical row identity aliases are shadowed");
}
QStringList nativeTableNames(QSqlDatabase db);
void observeNativeTableCatalog(QSqlDatabase db,const QStringList& before);
void checkReservedCounterSchemaAction(QSqlDatabase db);
std::optional<QString> executeManagedIndexDdl(QSqlDatabase db,const AccessQueryPlan& plan,const QMap<QString,QVariant>& bindings);
void executeManagedTableDdl(QSqlDatabase db,const AccessQueryPlan& plan,const QMap<QString,QVariant>& bindings);
void executeManagedColumnDdl(QSqlDatabase db,const AccessQueryPlan& plan,const QMap<QString,QVariant>& bindings);
void executeManagedConstraintDdl(QSqlDatabase db,const AccessQueryPlan& plan,const QMap<QString,QVariant>& bindings);
bool checkedDatasheetPageCatalog(QSqlDatabase db);
void removeDatasheetPageCatalog(QSqlDatabase db,const QString& kind,const QString& name);
void removeDroppedTableMetadata(QSqlDatabase db,const QStringList& before) {
    const auto after=nativeTableNames(db); const auto catalog=db.tables();
    QStringList removed,added;
    for(const auto& name:before) if(!after.contains(name,Qt::CaseInsensitive)) removed.append(name);
    for(const auto& name:after) if(!before.contains(name,Qt::CaseInsensitive)) added.append(name);
    // A rename needs rebinding of defaults, index identities and source metadata.
    // Refuse it atomically for managed/imported tables until that is implemented.
    for(const auto& name:removed) {
        if(added.isEmpty()) removeDatasheetPageCatalog(db,"table",name);
        else if(checkedDatasheetPageCatalog(db)) {QSqlQuery pages(db);pages.prepare("SELECT 1 FROM main._la_datasheet_page_setup WHERE kind='table' AND name=?");pages.addBindValue(name.toCaseFolded());if(!pages.exec()) queryFailure(pages);if(pages.next()) throw VbaRuntimeError(3251,"DAO: Rename requires datasheet page rebinding");}
        if(catalog.contains("_la_access_relations",Qt::CaseInsensitive)) {
            QSqlQuery relations(db);relations.prepare("SELECT 1 FROM main._la_access_relations WHERE child_table=? COLLATE NOCASE OR parent_table=? COLLATE NOCASE");relations.addBindValue(name);relations.addBindValue(name);
            if(!relations.exec()) queryFailure(relations);if(relations.next()) throw VbaRuntimeError(3251,"DAO: Remove dependent relations before dropping/renaming a table");
        }
        for(const auto& metadata:{QString("_la_counter_sequences"),QString("_la_counter32_sequences"),QString("_la_counter32_steps"),QString("_la_table_schema"),QString("_la_access_indexes"),QString("_la_table_validation")}) {
            if(!catalog.contains(metadata,Qt::CaseInsensitive)) continue;
            QSqlQuery query(db);
            if(!added.isEmpty()) {
                query.prepare("SELECT 1 FROM main."+quote(metadata)+" WHERE table_name=?");query.addBindValue(name);
                if(!query.exec()) queryFailure(query);
                if(query.next()) throw VbaRuntimeError(3251,"DAO: Rename requires counter/source metadata rebinding");
                continue;
            }
            query.prepare("DELETE FROM main."+quote(metadata)+" WHERE table_name=?");query.addBindValue(name);
            if(!query.exec()) queryFailure(query);
        }
    }
}
VbaValue exactTransferDecimal(const QString& value);
QString canonicalDecimalDefault(QString token,QPair<int,int> shape) {
    token=token.trimmed();if(token.isEmpty())return {};
    if(token.startsWith('='))token=token.mid(1).trimmed();
    if(token.isEmpty())throw VbaRuntimeError(13,"Decimal default literal is missing");
    if(token.compare("NULL",Qt::CaseInsensitive)==0)return "NULL";
    const auto value=exactTransferDecimal(token);
    (void)sqlDecimalFieldValue(value,shape.first,shape.second);
    return QString::fromStdString(value.asText());
}
QString decimalFieldCheck(const QString& name,QPair<int,int> shape) {
    return "linaccess_jet_decimal_field_valid("+quote(name)+','+QString::number(shape.first)+','+QString::number(shape.second)+')';
}
struct MakeTableFieldStorage {
    QString declaration,sourceType,check;
    int size{};
};
MakeTableFieldStorage intrinsicMakeTableField(int code,int size,const QString& name) {
    const auto column=quote(name);
    if(code==10 && size>0 && size<=255)
        return {"VARCHAR("+QString::number(size)+")","VARCHAR","linaccess_jet_text_capacity("+column+','+QString::number(size)+')',size};
    if(code==11 || code==12)
        return {code==11?"BLOB":"TEXT",code==11?"BLOB":"MEMO",column+" IS NULL OR typeof("+column+")='"+QString(code==11?"blob":"text")+"'"};
    const QMap<int,QPair<QString,QString>> integer{{1,{"BOOLEAN","BOOLEAN"}},{2,{"INTEGER1","TINYINT"}},{3,{"INTEGER2","SMALLINT"}},{4,{"INTEGER4","INT"}}};
    if(integer.contains(code)) {
        const auto mapping=integer.value(code);
        return {mapping.first,mapping.second,column+" IS NULL OR (typeof("+column+")='integer' AND "+column+"=linaccess_jet_field_store('"+mapping.first+"',"+column+"))"};
    }
    if(code==5)return {"REAL","CURRENCY",column+" IS NULL OR (typeof("+column+") IN ('integer','real') AND "+column+"=linaccess_jet_currency_store("+column+"))"};
    if(code==8)return {"DATETIME","DATETIME",column+" IS NULL OR (typeof("+column+")='text' AND "+column+"=linaccess_jet_field_store('DATETIME',"+column+"))"};
    if(code==6)return {"SINGLE_REAL","SINGLE",column+" IS NULL OR (typeof("+column+") IN ('integer','real') AND "+column+"=linaccess_jet_field_store('SINGLE_REAL',"+column+"))"};
    if(code==7)return {"DOUBLE","DOUBLE",column+" IS NULL OR (typeof("+column+") IN ('integer','real') AND abs("+column+")<=1.7976931348623157e308)"};
    return {};
}
QVector<MakeTableFieldStorage> applyImportedMakeTableOutputTypes(QSqlDatabase db,AccessMakeTableSource& select,bool& applied);
QVector<MakeTableFieldStorage> makeTableDirectStorage(QSqlDatabase db,const AccessMakeTableSource& select);
void verifyMakeTableFieldStorage(QSqlDatabase db,const QString& table,const AccessMakeTableSource& select,const QVector<MakeTableFieldStorage>& fields);
void verifyMadeNativeOwnership(QSqlDatabase db,const QString& table,const QJsonArray& metadata);
QString createTypedMakeTable(QSqlDatabase db,const QString& table,const AccessMakeTableSource& select,const QVector<MakeTableFieldStorage>& storageFields) {
    const bool decimal=!select.decimalShapes.isEmpty();
    const bool intrinsic=std::any_of(storageFields.cbegin(),storageFields.cend(),[](const auto& field){return !field.declaration.isEmpty();});
    const bool managed=decimal || intrinsic;
    const QSet<QString> allowed{"CURRENCY_REAL","DATETIME","DATE","TEXT","BOOLEAN","INTEGER1","INTEGER2",
                                "INTEGER4","INTEGER","INT","REAL","DOUBLE","FLOAT"};
    QSet<QString> names;
    QStringList definitions;
    QJsonArray metadata;
    QMap<QString,QPair<int,int>> expectedShapes;
    for(qsizetype at=0;at<select.columns.size();++at) {
        const auto& name=select.columns[at];
        const auto key=name.toCaseFolded();
        if(name.isEmpty() || names.contains(key)) throw VbaRuntimeError(3251,"Make-table output names must be unique");
        names.insert(key);
        const auto& type=select.types[at];
        auto definition=quote(name);
        if(type=="DECIMAL_EXACT") {
            const auto shape=select.decimalShapes.value(at);
            definition+=" DECIMAL_EXACT CHECK ("+decimalFieldCheck(name,shape)+')';
            metadata.append(QJsonObject{{"name",name},{"sqlite_type",type},{"source_type","DECIMAL"},
                                        {"source_origin","DAO_SELECT_INTO"},{"source_precision",shape.first},{"source_scale",shape.second}});
            expectedShapes.insert(key,shape);
        } else if(!storageFields.value(at).declaration.isEmpty()) {
            const auto field=storageFields[at];
            definition+=" "+field.declaration+" CHECK ("+field.check+')';
            metadata.append(QJsonObject{{"name",name},{"sqlite_type",field.declaration},{"source_type",field.sourceType},
                                        {"source_origin","DAO_SELECT_INTO"},{"source_size",field.size}});
        } else if(type=="CURRENCY_TICKS") {
            definition+=" CURRENCY_TICKS CHECK ("+quote(name)+" IS NULL OR typeof("+quote(name)+")='integer')";
        } else if(allowed.contains(type) || ((decimal || intrinsic) && type=="SINGLE_REAL")) definition+=" "+type;
        else if(intrinsic) {
            // Use only bounded affinities for unproved projections, rather
            // than copying other source declarations or field properties.
            if(type.contains("CHAR") || type.contains("CLOB") || type.contains("TEXT")) definition+=" TEXT";
            else if(type.contains("INT")) definition+=" INTEGER";
            else if(type.contains("REAL") || type.contains("FLOA") || type.contains("DOUB")) definition+=" REAL";
            else if(!type.isEmpty() && !type.contains("BLOB")) definition+=" NUMERIC";
        }
        definitions.append(definition);
    }
    if(definitions.isEmpty()) throw VbaRuntimeError(3251,"Make-table columns unavailable");
    QSqlQuery query(db);
    const auto target=(managed ? QString("main.") : QString{})+quote(table);
    if(managed) {
        if(table.startsWith("_la_",Qt::CaseInsensitive) || table.startsWith("sqlite_",Qt::CaseInsensitive))
            throw VbaRuntimeError(3251,"Typed make-table destination name is reserved");
        query.prepare("SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE OR name COLLATE NOCASE IN ('_la_table_schema','_la_access_indexes')");
        query.addBindValue(table);
        if(!query.exec()) queryFailure(query);
        if(query.next()) throw VbaRuntimeError(3251,"Typed make-table destination or catalog has a TEMP shadow");
        query.finish();
        if(!query.exec("PRAGMA ignore_check_constraints") || !query.next()) queryFailure(query);
        if(query.value(0).toInt()!=0) throw VbaRuntimeError(3251,"Typed make-table requires enforced constraints");
        query.finish();
    }
    if(!query.exec("CREATE TABLE "+target+" ("+definitions.join(',')+")")) queryFailure(query);
    query.finish();
    if(managed) {
        if(!query.exec("CREATE TABLE IF NOT EXISTS main._la_table_schema(table_name TEXT PRIMARY KEY,definition TEXT NOT NULL)"))
            queryFailure(query);
        query.prepare("INSERT INTO main._la_table_schema(table_name,definition) SELECT ?,? WHERE NOT EXISTS "
                      "(SELECT 1 FROM main._la_table_schema WHERE table_name=? COLLATE NOCASE)");
        query.addBindValue(table);
        query.addBindValue(QJsonDocument(metadata).toJson(QJsonDocument::Compact));
        query.addBindValue(table);
        if(!query.exec()) queryFailure(query);
        if(query.numRowsAffected()!=1) throw VbaRuntimeError(3251,"Typed make-table destination metadata already exists");
        query.finish();
        if(decimal && nativeTableDecimalTypes(db,table)!=expectedShapes)
            throw VbaRuntimeError(3251,"Decimal make-table destination storage is not proven");
        {
            // A newly created table has a proven empty index collection.
            // Never inherit source index identities or unique constraints.
            QJsonArray columns;for(const auto& name:select.columns)columns.append(name);
            const auto indexes=QString::fromUtf8(QJsonDocument(QJsonObject{{"version",1},{"source_table",table},{"columns",columns},{"indexes",QJsonArray{}}}).toJson(QJsonDocument::Compact));
            if(!query.exec("CREATE TABLE IF NOT EXISTS main._la_access_indexes(table_name TEXT PRIMARY KEY,definition TEXT NOT NULL)"))queryFailure(query);
            query.prepare("INSERT INTO main._la_access_indexes(table_name,definition) SELECT ?,? WHERE NOT EXISTS (SELECT 1 FROM main._la_access_indexes WHERE table_name=? COLLATE NOCASE)");
            query.addBindValue(table);query.addBindValue(indexes);query.addBindValue(table);
            if(!query.exec())queryFailure(query);
            if(query.numRowsAffected()!=1)throw VbaRuntimeError(3251,"Typed make-table index metadata already exists");
            query.finish();
            if(intrinsic)verifyMakeTableFieldStorage(db,table,select,storageFields);
        }
        // Every fully witnessed result field has an independently enforced
        // physical type/size. It is a newly authored table, not a read-only
        // representation of its source schema. Promote only complete native
        // schemas; unknown expression/Counter/Currency/Date fallback fields
        // must not acquire invented editable field properties.
        const auto validName=[](const QString& name){return !name.isEmpty()&&name.trimmed()==name&&name.size()<=64&&name.isValidUtf16()&&!name.contains(QChar(0));};
        if(metadata.size()==select.columns.size()&&validName(table)&&std::all_of(select.columns.cbegin(),select.columns.cend(),validName)) {
            QJsonArray owned;
            for(const auto& item:metadata) {
                auto field=item.toObject();const auto source=field.value("source_type").toString();
                const bool textual=source=="VARCHAR"||source=="MEMO";
                field.insert("source_origin","DAO_NATIVE");
                field.remove("sqlite_type"); // The canonical native metadata reads the current physical declaration.
                field.insert("native_attributes",textual||source=="BLOB"?2:1);
                field.insert("native_required",false);
                if(textual)field.insert("native_allow_zero_length",true);
                if(source=="DATETIME")field.insert("native_date_canonical",true);
                owned.append(field);
            }
            const auto original=QJsonDocument(metadata).toJson(QJsonDocument::Compact);
            query.prepare("UPDATE main._la_table_schema SET definition=? WHERE table_name=? COLLATE NOCASE AND definition=?");
            query.addBindValue(QJsonDocument(owned).toJson(QJsonDocument::Compact));query.addBindValue(table);query.addBindValue(original);
            if(!query.exec())queryFailure(query);
            if(query.numRowsAffected()!=1)throw VbaRuntimeError(3251,"Typed make-table field ownership changed");
            query.finish();
            verifyMadeNativeOwnership(db,table,owned);
            if(intrinsic)verifyMakeTableFieldStorage(db,table,select,storageFields);
            if(decimal&&nativeTableDecimalTypes(db,table)!=expectedShapes)throw VbaRuntimeError(3251,"Decimal make-table ownership changed storage proof");
        }
    }
    return "INSERT INTO "+target+' '+select.sql;
}
qlonglong executeAction(QSqlDatabase db,const AccessQueryPlan& plan,const QMap<QString,QVariant>& bindings,bool checkedEmptyRequiredFieldAdd=false) {
    if (plan.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive)) throw VbaRuntimeError(3065,"DAO: Execute cannot run a SELECT query");
    if(!connectionUpdatable(db)) throw VbaRuntimeError(3027,"DAO: Database or object is read-only");
    if(plan.managedTable){executeManagedTableDdl(db,plan,bindings);return 0;}
    if(plan.managedColumn){executeManagedColumnDdl(db,plan,bindings);return 0;}
    if(plan.managedConstraint){executeManagedConstraintDdl(db,plan,bindings);return 0;}
    if(plan.managedIndex) {
        if(const auto legacy=executeManagedIndexDdl(db,plan,bindings)) {
            auto fallback=plan;fallback.managedIndex.reset();fallback.sql=fallback.compiledSql=*legacy;
            return executeAction(db,fallback,bindings);
        }
        return 0;
    }
    const bool makeTable=!plan.makeTable.isEmpty();
    const bool schemaAction=plan.daoQueryType==96; // Checked compiler dbQDDL classification, including whitespace/comments.
    if(schemaAction || makeTable) checkReservedCounterSchemaAction(db);
    const auto before=(schemaAction || makeTable) ? nativeTableNames(db) : QStringList{};
    for(const auto& counter:plan.counters) if(counter.reseed) {
        if(!before.contains(counter.table,Qt::CaseInsensitive)) throw VbaRuntimeError(3078,"Counter table unavailable");
        QString canonical;for(const auto& name:before) if(name.compare(counter.table,Qt::CaseInsensitive)==0) {canonical=name;break;}
        if(!jetLongAccessColumns(db,canonical).contains(counter.column.toCaseFolded())) throw VbaRuntimeError(3251,"ALTER COUNTER requires an existing managed generator");
    }
    AccessCounterSqlScope counterScope(db);
    QSqlQuery guard(db);
    const bool schemaScope=makeTable || schemaAction;
    const auto aceBefore=protectedAceSchema(db);
    const bool guardScope=schemaScope || !aceBefore.isEmpty();
    const auto schemaSavepoint="la_schema_"+QUuid::createUuid().toString(QUuid::Id128);
    if(guardScope && !guard.exec("SAVEPOINT "+schemaSavepoint)) queryFailure(guard);
    try {
        qlonglong affected{};
        {
            SqliteExecutionBudget budget(db);
            QSqlQuery query(db);
            QString action;
            if(makeTable) {
                auto select=accessMakeTableSource(db,plan);
                bool savedNumeric=false;
                const auto computedFields=applyImportedMakeTableOutputTypes(db,select,savedNumeric);
                auto storageFields=makeTableDirectStorage(db,select);
                for(qsizetype i=0;i<computedFields.size();++i)if(!computedFields[i].declaration.isEmpty()) {
                    if(!storageFields[i].declaration.isEmpty())throw VbaRuntimeError(3251,"Make-table computed and physical proofs overlap");
                    storageFields[i]=computedFields[i];
                }
                const bool intrinsic=std::any_of(storageFields.cbegin(),storageFields.cend(),[](const auto& field){return !field.declaration.isEmpty();});
                if(savedNumeric || intrinsic || !select.decimalShapes.isEmpty() || select.types.contains("CURRENCY_REAL") || select.types.contains("CURRENCY_TICKS")
                    || select.types.contains("DATETIME") || select.types.contains("DATE"))
                    action=createTypedMakeTable(db,plan.makeTable,select,storageFields);
            }
            if(action.isEmpty()) action=accessActionSql(db,plan);
            if (!query.prepare(action)) queryFailure(query);
            for (auto it=bindings.cbegin();it!=bindings.cend();++it) query.bindValue(it.key(),it.value());
            if (!query.exec()) queryFailure(query);
            if (query.isSelect()) {
                // SQLite 3.54 reports a result-column descriptor for ALTER
                // ADD NOT NULL even though successful DDL emits no rows.
                // Only the native builder's checked empty-table ADD can use
                // this path; the public SELECT/RETURNING refusal is unchanged.
                if(!checkedEmptyRequiredFieldAdd||!schemaAction||query.next())throw VbaRuntimeError(3065,"DAO: Execute cannot run a SELECT query");
                if(query.lastError().isValid())queryFailure(query);
            }
            affected=schemaAction ? 0 : std::max<qlonglong>(0,query.numRowsAffected()); query.finish();
            if (makeTable) {
                if (!query.exec("SELECT COUNT(*) FROM "+quote(plan.makeTable)) || !query.next()) queryFailure(query);
                affected=query.value(0).toLongLong(); query.finish();
            }
        }
        if(!aceBefore.isEmpty() && protectedAceSchema(db)!=aceBefore)
            throw VbaRuntimeError(3027,"ACE attachment snapshot schema is read-only");
        if(schemaScope) {
            removeDroppedTableMetadata(db,before);
            const auto after=nativeTableNames(db);
            const bool removed=std::any_of(before.cbegin(),before.cend(),[&](const QString& name){return !after.contains(name,Qt::CaseInsensitive);});
            if(schemaAction && !removed) for(const auto& table:after) if(!before.contains(table,Qt::CaseInsensitive)) configureNewAccessCounters(db,table);
            for(const auto& counter:plan.counters) {
                if(!after.contains(counter.table,Qt::CaseInsensitive) || (before.contains(counter.table,Qt::CaseInsensitive)!=counter.reseed)) throw VbaRuntimeError(3251,"Counter DDL table state is unsupported");
                QString canonical;
                for(const auto& name:after) if(name.compare(counter.table,Qt::CaseInsensitive)==0) {canonical=name;break;}
                QString column;
                QSqlQuery fields(db);if(!fields.exec("PRAGMA main.table_info("+quote(canonical)+")")) queryFailure(fields);
                while(fields.next()) if(fields.value(1).toString().compare(counter.column,Qt::CaseInsensitive)==0) {column=fields.value(1).toString();break;}fields.finish();
                if(column.isEmpty()) throw VbaRuntimeError(3265,"Counter DDL field unavailable");
                configureNewAccessCounterStep(db,canonical,column,counter.seed,counter.increment,counter.reseed);
            }
            observeNativeTableCatalog(db,before);
        }
        if(guardScope && !guard.exec("RELEASE "+schemaSavepoint)) queryFailure(guard);
        counterScope.complete(true);
        return affected;
    } catch (...) {
        if(guardScope) { guard.exec("ROLLBACK TO "+schemaSavepoint); guard.exec("RELEASE "+schemaSavepoint); }
        counterScope.complete(false);
        throw;
    }
}
VbaValue fromSql(const QVariant& value) {
    if (value.isNull()) return {};
    switch (value.metaType().id()) {
    case QMetaType::Int: case QMetaType::UInt: case QMetaType::LongLong:
    case QMetaType::ULongLong: case QMetaType::Double:
        return VbaValue::numeric(value.toDouble());
    case QMetaType::QByteArray: throw std::runtime_error("DAO: BLOB Variant not implemented");
    default: return VbaValue::string(value.toString().toUtf8().toStdString());
    }
}
QVariant toSql(const VbaValue& value) {
    switch (value.kind) {
    case VbaValue::Kind::Null: return {};
    case VbaValue::Kind::Empty: return QString{};
    case VbaValue::Kind::Number: return value.number;
    case VbaValue::Kind::Date: return sqlFieldValue(value,"DATETIME");
    case VbaValue::Kind::Currency: return text(value.asText());
    case VbaValue::Kind::Boolean: return value.boolean ? -1 : 0;
    case VbaValue::Kind::Text: return text(value.text);
    default: throw std::runtime_error("DAO: Object cannot be stored in a field");
    }
}
class Recordset;
struct WorkspaceState {
    QPointer<QSqlDriver> driver;
    sqlite3* connection{};
    bool alive{true};
    quint64 rollbackRevision{};
    QMap<QString,quint64> queryGenerations,tableGenerations,tableFieldRevisions,relationGenerations;
    QVariantMap queryViewSnapshot;
    static constexpr const char* queryViewProperties[]{"la_query_database","la_query_views","la_query_internal_views","la_query_rank_pending","la_query_revision"};
    int clones{};
    QStringList savepoints;
    QString connectionName;
    QMap<QString,AccessCounterReservation> counterReservations;
    QString prefix=QString("la_dao_")+QUuid::createUuid().toString(QUuid::Id128);
    std::weak_ptr<VbaObject> engine,workspace,database;
    std::vector<std::weak_ptr<Recordset>> nativeRecordsets;
    void check() const {
        if (!alive || !driver || !driver->isOpen() || !connection) throw VbaRuntimeError(3420,"DAO: Workspace connection unavailable");
        if(driver->property("la_schema_restore_failed").toBool()) throw VbaRuntimeError(3251,"DAO: Schema connection settings failed; reopen the project");
        if (driver->thread()!=QThread::currentThread()) throw VbaRuntimeError(3251,"DAO: Cross-thread workspace unsupported");
        const auto handle=driver->handle();
        if (!handle.isValid() || QByteArray(handle.typeName())!="sqlite3*" || *static_cast<sqlite3* const*>(handle.constData())!=connection)
            throw VbaRuntimeError(3420,"DAO: Workspace connection was replaced");
        if (!savepoints.isEmpty() && sqlite3_get_autocommit(connection)) throw VbaRuntimeError(3420,"DAO: Workspace transaction was ended externally");
    }
    void sql(const QString& command) {
        check(); const auto bytes=command.toUtf8();
        const int result=sqlite3_exec(connection,bytes.constData(),nullptr,nullptr,nullptr);
        if (result!=SQLITE_OK) throw VbaRuntimeError(result==SQLITE_BUSY || result==SQLITE_LOCKED ? 3260 : 3146,"DAO: Transaction operation failed");
    }
    void begin() {
        check();
        if (clones) throw VbaRuntimeError(3251,"DAO: Transactions with recordset clones unsupported");
        if (savepoints.size()>=5) throw VbaRuntimeError(3003,"DAO: Too many nested transactions");
        const auto name=prefix+"_"+QString::number(savepoints.size());
        sql("SAVEPOINT "+name);
        if(savepoints.isEmpty()) for(const auto property:queryViewProperties)
            queryViewSnapshot.insert(QString::fromLatin1(property),driver->property(property));
        savepoints.append(name);
    }
    void commit() {
        check(); if (savepoints.isEmpty()) throw VbaRuntimeError(3034,"DAO: BeginTrans required");
        sql("RELEASE "+savepoints.last()); savepoints.removeLast();
        if(savepoints.isEmpty()) { queryViewSnapshot.clear(); counterReservations.clear(); }
    }
    void rollback() {
        check(); if (savepoints.isEmpty()) throw VbaRuntimeError(3034,"DAO: BeginTrans required");
        if (savepoints.size()!=1) throw VbaRuntimeError(3251,"DAO: Nested rollback unsupported");
        const auto db=QSqlDatabase::database(connectionName,false);
        for(auto& reservation:counterReservations) reservation=currentAccessCounterReservation(db,reservation);
        sql("ROLLBACK TO "+savepoints.first()); ++rollbackRevision;
        for(const auto& reservation:counterReservations) retainAccessCounterReservation(db,reservation);
        sql("RELEASE "+savepoints.first()); savepoints.clear();counterReservations.clear();
        for(const auto property:queryViewProperties) driver->setProperty(property,queryViewSnapshot.value(QString::fromLatin1(property)));
        queryViewSnapshot.clear();
    }
};
std::shared_ptr<WorkspaceState> workspaceState(QSqlDatabase db) {
    if (!db.isOpen() || !db.driver()) throw VbaRuntimeError(3420,"DAO: Database is closed");
    const auto handle=db.driver()->handle();
    if (!handle.isValid() || QByteArray(handle.typeName())!="sqlite3*") throw VbaRuntimeError(3251,"DAO: SQLite workspace required");
    auto* native=*static_cast<sqlite3* const*>(handle.constData());
    auto state=db.driver()->property("la_dao_workspace_state").value<std::shared_ptr<WorkspaceState>>();
    if (state && state->alive && state->connection==native) { state->check(); return state; }
    state=std::make_shared<WorkspaceState>(); state->driver=db.driver(); state->connection=native; state->connectionName=db.connectionName();
    // The SQLite destructor invalidates wrappers even if the Qt driver is reopened.
    auto* token=new std::shared_ptr<WorkspaceState>(state);
    if (sqlite3_create_function_v2(native,"linaccess_dao_connection_generation",0,SQLITE_UTF8|SQLITE_DIRECTONLY,token,
        [](sqlite3_context* context,int,sqlite3_value**) { sqlite3_result_int(context,1); },nullptr,nullptr,
        [](void* data) { auto* holder=static_cast<std::shared_ptr<WorkspaceState>*>(data); if((*holder)->driver) {(*holder)->driver->setProperty("la_counter_sql_sync_failed",QVariant{});(*holder)->driver->setProperty("la_schema_restore_failed",QVariant{});} (*holder)->alive=false; (*holder)->connection=nullptr; delete holder; })!=SQLITE_OK)
        throw VbaRuntimeError(3146,"DAO: Workspace lifetime tracking unavailable");
    db.driver()->setProperty("la_dao_workspace_state",QVariant::fromValue(state)); return state;
}
bool connectionUpdatable(QSqlDatabase db) {
    const auto workspace=workspaceState(db);workspace->check();const int readonly=sqlite3_db_readonly(workspace->connection,"main");if(readonly<0) throw VbaRuntimeError(3251,"DAO: Database write capability unavailable");
    QSqlQuery query(db);if(!query.exec("PRAGMA query_only") || !query.next()) queryFailure(query);const auto queryOnly=query.value(0).toInt();if(queryOnly!=0 && queryOnly!=1) throw VbaRuntimeError(3251,"DAO: Connection write mode unknown");return readonly==0 && queryOnly==0;
}
void checkReservedCounterSchemaAction(QSqlDatabase db) {
    if(!connectionUpdatable(db)) throw VbaRuntimeError(3027,"DAO: Database or object is read-only");
    const auto state=workspaceState(db);
    if(!state->savepoints.isEmpty() && !state->counterReservations.isEmpty())
        throw VbaRuntimeError(3251,"DAO: Schema changes after counter allocation require transaction completion");
}
void observeNativeTableCatalog(QSqlDatabase db,const QStringList& before) {
    const auto after=nativeTableNames(db); const auto state=workspaceState(db);
    QSet<QString> previous,current;
    for(const auto& name:before) previous.insert(name.toCaseFolded());
    for(const auto& name:after) current.insert(name.toCaseFolded());
    auto names=previous; names.unite(current);
    for(const auto& name:names) if(previous.contains(name)!=current.contains(name)) {
        auto& generation=state->tableGenerations[name];
        if(generation==std::numeric_limits<quint64>::max()) throw VbaRuntimeError(6,"DAO: Table generation overflow");
        ++generation;
    }
}
QString sqliteLiteralDefaultSql(const QVariant& declaration,const QString& type={}) {
    if(declaration.isNull()) return {};
    auto token=declaration.toString().trimmed();
    // The SQL compiler separates a unary sign from its numeric token.
    if(token.startsWith('+') || token.startsWith('-')) token=token.left(1)+token.mid(1).trimmed();
    if(type=="DECIMAL_EXACT" && QRegularExpression("^[xX]'[0-9a-fA-F]{48}'$").match(token).hasMatch()) {
        const auto bytes=QByteArray::fromHex(token.mid(2,48).toLatin1());
        (void)decimalFromSqlKey(std::vector<unsigned char>(bytes.cbegin(),bytes.cend()));
        return "X'"+QString::fromLatin1(bytes.toHex())+"'";
    }
    const auto literal=accessLiteralDefaultSql(token);
    // Raw SQLite TRUE is1; imported Access TRUE is already normalized to-1.
    return token.compare("TRUE",Qt::CaseInsensitive)==0 ? QString("1") : literal.value_or(QString{});
}
QString nativeCurrencyDefaultSql(QString token);
QString closedNativeTableDefault(const QString& source,int fieldType) {
    const QMap<int,QString> types{{1,"BOOLEAN"},{2,"INTEGER1"},{3,"INTEGER2"},{4,"INTEGER4"},{5,"CURRENCY_REAL"},{6,"SINGLE_REAL"},{7,"DOUBLE"},{10,"TEXT"},{12,"TEXT"}};
    if(!types.contains(fieldType)||source.isEmpty()||source.size()>255||!source.isValidUtf16()||source.contains(QChar::Null)||source.contains('\r')||source.contains('\n'))
        throw VbaRuntimeError(3251,"Native table scalar default requires a supported field and bounded expression");
    auto expression=source.trimmed();if(expression.startsWith('='))expression=expression.mid(1).trimmed();
    const auto value=evaluateVbaTableDefaultExpression(expression.toUtf8().toStdString());
    if(value.kind==VbaValue::Kind::Null)return "NULL";
    if(value.kind!=VbaValue::Kind::Number&&value.kind!=VbaValue::Kind::Boolean&&value.kind!=VbaValue::Kind::Text&&value.kind!=VbaValue::Kind::Currency&&value.kind!=VbaValue::Kind::Decimal)
        throw VbaRuntimeError(3251,"Native table default expression must produce a scalar non-Date value");
    if(fieldType==5){
        const auto currency=convertCurrency(value);(void)currencyToRealStorage(currency);
        return QString::fromStdString(currency.asText());
    }
    const auto stored=sqlFieldValue(value,types.value(fieldType));
    if(stored.isNull())return "NULL";
    if(stored.metaType().id()==QMetaType::QString){
        auto text=stored.toString();if(text.size()>255||!text.isValidUtf16()||text.contains(QChar::Null)||text.contains('\r')||text.contains('\n'))
            throw VbaRuntimeError(3251,"Native table default text result exceeds its bounded length");
        return "'"+text.replace("'","''")+"'";
    }
    if(stored.metaType().id()==QMetaType::Double||stored.metaType().id()==QMetaType::Float)return QString::number(stored.toDouble(),'g',17);
    return QString::number(stored.toLongLong());
}
struct TableSchemaColumn { QString name,type; int sourceType{},sourceSize{}; QString literalDefault; bool hasDefault{}; QString foreignName; int indexAttributes{-1},generatorAttributes{-1}; std::optional<bool> required;std::optional<int> nativeAttributes;std::optional<bool> allowZeroLength;QString storedDefault;std::optional<bool> canonicalDate;std::optional<QString> dateDefaultSource;QString validationRule,validationText;bool validationStrictNull{};std::optional<QString> caption,description,format;QString captionIdentity,descriptionIdentity,formatIdentity;bool sourceDisplayProven{},sourceFormatProven{},sourceInputMaskProven{},sourceDefaultAbsent{},sourceDefaultAbsentCounter{};QPair<QString,QString> fieldOrigin;int decimalPrecision{},decimalScale{};std::optional<QString> scalarDefaultSource;QString physicalType;std::optional<int> provenQuerySize;bool provenQueryOrigin{};std::optional<QJsonObject> sourcePresentation;QString presentationIdentity;std::optional<int> nativeDecimalPlaces;std::optional<QString> nativeInputMask;QString nativeInputMaskIdentity; };
bool nativeNumericPresentationAllowed(int type,int attributes) {return !(attributes&16)&&((type>=2&&type<=7)||type==20);}
int checkedNativeDecimalPlaces(const VbaValue& raw) {
    const auto value=scalarVbaValue(raw);
    if(value.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"DAO: Null DecimalPlaces");
    if(value.kind!=VbaValue::Kind::Number)throw VbaRuntimeError(13,"DAO: DecimalPlaces requires a numeric integer");
    const auto n=value.asNumber();if(!std::isfinite(n)||std::floor(n)!=n||n<0||(n>15&&n!=255))throw VbaRuntimeError(5,"DAO: DecimalPlaces must be 0–15 or Auto (255)");
    return static_cast<int>(n);
}

using TableSchemaReader=std::function<QVector<TableSchemaColumn>()>;
using NativeFieldSetter=std::function<TableSchemaReader(const QString&,std::string_view,const VbaValue&)>;
std::shared_ptr<VbaObject> makeNativeFieldProperties(TableSchemaReader reader,QString field,NativeFieldSetter setter={},std::function<VbaValue(std::string_view)> intrinsic={});
std::optional<QString> nativeFieldDefaultExpression(const TableSchemaColumn& field) {
    // Explicit Access Field.DefaultValue is different from the physical
    // implicit Boolean default synthesized by the import backend.
    if(field.sourceDefaultAbsent)return QString{};
    if(field.dateDefaultSource)return field.dateDefaultSource;
    if(field.scalarDefaultSource)return field.scalarDefaultSource;
    if(provenDaoFieldType(field.type)==11 || field.sourceType==11) return {};
    if(!field.hasDefault || (field.generatorAttributes==17 && field.nativeAttributes && (*field.nativeAttributes&16))) return QString{};
    if(field.type=="CURRENCY_TICKS") {
        if(field.sourceType && field.sourceType!=5) return {};
        const auto stored=field.storedDefault.trimmed();
        if(stored.compare("NULL",Qt::CaseInsensitive)==0) return QString("Null");
        // The physical default stores signed ticks. Use that literal directly so
        // neither imported metadata nor binary floating-point can change its value.
        static const QRegularExpression integerLiteral(R"(\A([+-]?)\s*([0-9]+)\z)");
        const auto match=integerLiteral.match(stored);
        if(!match.hasMatch()) return {};
        bool valid=false;
        const auto ticks=(match.captured(1)+match.captured(2)).toLongLong(&valid);
        if(!valid) return {};
        return QString::fromStdString(VbaValue::currency(ticks).asText());
    }
    if(field.sourceType==8 && field.nativeAttributes) if(const auto clock=nativeDateDefaultExpression(field.storedDefault)) return *clock;
    auto expression=field.literalDefault;
    if(field.type=="DECIMAL_EXACT" && expression.startsWith("X'")) {
        const auto bytes=QByteArray::fromHex(expression.mid(2,48).toLatin1());
        const auto value=decimalFromSqlKey(std::vector<unsigned char>(bytes.cbegin(),bytes.cend()));
        if(!decimalFitsField(value,field.decimalPrecision,field.decimalScale)) throw VbaRuntimeError(6,"Decimal default exceeds field precision/scale");
        return QString::fromStdString(value.asText());
    }
    if(field.sourceType==5 && field.nativeAttributes && field.type=="CURRENCY_REAL" && !expression.isEmpty() && expression!="NULL")
        return QString::fromStdString(convertCurrency(VbaValue::string(expression.toStdString())).asText());
    if(expression.isEmpty() || expression.size()>512) return {};
    if(expression=="NULL") expression="Null";
    else if(expression.startsWith(QChar(39))) {
        auto text=expression.mid(1,expression.size()-2); text.replace("''","'");
        if(text.contains(QChar(0)) || text.contains('\r') || text.contains('\n')) return {};
        text.replace(QChar(34),QString("\"\"")); expression=QChar(34)+text+QChar(34);
    } else if(expression.startsWith('.')) expression.prepend('0');
    else if(expression.startsWith("-.") || expression.startsWith("+.")) expression.insert(1,'0');
    if(expression.size()>255) return {};
    return expression;
}
QString nativeStoredFieldDefault(const TableSchemaColumn& column) {
    if(!column.hasDefault) return {};
    if(column.sourceType==8) if(const auto clock=nativeDateDefaultExpression(column.storedDefault)) return *clock;
    if(column.literalDefault.isEmpty()) throw VbaRuntimeError(3251,"DAO: Nonliteral default reconstruction unsupported");
    if(column.sourceType==20){
        if(column.literalDefault=="NULL")return "NULL";
        if(!column.literalDefault.startsWith("X'"))throw VbaRuntimeError(3251,"Decimal default storage is not an exact encoded literal");
        const auto value=nativeFieldDefaultExpression(column);
        if(!value)throw VbaRuntimeError(3251,"Decimal default is not proven");
        return *value;
    }
    if(column.sourceType==5 && column.nativeAttributes && column.type=="CURRENCY_REAL") {
        return column.literalDefault=="NULL"?QString("Null"):QString::fromStdString(convertCurrency(VbaValue::string(column.literalDefault.toStdString())).asText());
    }
    return column.literalDefault;
}
QMap<QString,QPair<int,int>> checkedDecimalStorage(QSqlDatabase db,const QString& table,const QVector<TableSchemaColumn>& columns);
bool hasExactNativeCheck(const QString& sql,const QString& expected,bool tokenEquivalent=false);
QVector<TableSchemaColumn> readTableSchemaColumns(QSqlDatabase db,const QString& tableName) {
    QSqlQuery shadow(db);
    shadow.prepare("SELECT 1 FROM temp.sqlite_schema WHERE type IN ('table','view') AND (name=? COLLATE NOCASE OR name='_la_table_schema' COLLATE NOCASE)");
    shadow.addBindValue(tableName);
    if(!shadow.exec()) queryFailure(shadow);
    if(shadow.next()) throw VbaRuntimeError(3251,"DAO schema metadata has a TEMP shadow");
    shadow.finish();
    const auto types=sqliteColumnTypes(db,tableName);
    QSqlQuery query(db);
    if(!query.exec("PRAGMA main.table_info("+quote(tableName)+")")) queryFailure(query);
    QVector<TableSchemaColumn> columns;QMap<QString,bool> notNull;QMap<QString,QString> declarations;
    std::optional<QString> makeTableSql;
    while(query.next()) {
        const auto name=query.value(1).toString();
        columns.push_back({name,types.value(name.toCaseFolded()),0,0,sqliteLiteralDefaultSql(query.value(4),types.value(name.toCaseFolded())),!query.value(4).isNull()});
        columns.last().storedDefault=query.value(4).toString();
        notNull.insert(name.toCaseFolded(),query.value(3).toBool());
        columns.last().physicalType=query.value(2).toString().trimmed().toUpper();
        declarations.insert(name.toCaseFolded(),columns.last().physicalType);
    }
    if(query.lastError().isValid()) queryFailure(query);
    if(columns.isEmpty()) throw VbaRuntimeError(3420,"DAO main-schema table unavailable");
    query.finish();
    if(!query.exec("SELECT 1 FROM main.sqlite_schema WHERE type='table' AND name='_la_table_schema' COLLATE NOCASE")) queryFailure(query);
    const bool metadata=query.next(); query.finish();
    if(metadata) {
        query.prepare("SELECT definition FROM main._la_table_schema WHERE table_name=? COLLATE NOCASE"); query.addBindValue(tableName);
        if(!query.exec()) queryFailure(query);
        if(query.next()) {
            const auto document=QJsonDocument::fromJson(query.value(0).toByteArray());
            if(!document.isArray()) throw VbaRuntimeError(3251,"DAO source schema metadata invalid");
            if(query.next()) throw VbaRuntimeError(5,"DAO source schema metadata ambiguous");
            QSet<QString> seen;std::optional<AccessAttachmentCatalog> attachmentEvidence;
            for(const auto& entry:document.array()) {
                const auto object=entry.toObject();
                if(!object.value("name").isString() || (object.contains("source_type") && !object.value("source_type").isString())) throw VbaRuntimeError(3251,"DAO source field metadata invalid");
                const auto name=object.value("name").toString().toCaseFolded();
                if(seen.contains(name)) throw VbaRuntimeError(5,"DAO source field metadata ambiguous"); seen.insert(name);
                const auto source=object.value("source_type").toString().toUpper();
                const auto origin=object.value("source_origin").toString();
                const auto size=object.value("source_size").toDouble();
                if(object.contains("source_size") && (!object.value("source_size").isDouble() || size<0 || size>255 || std::floor(size)!=size))
                    throw VbaRuntimeError(3251,"DAO source field capacity invalid");
                const int code=!object.contains("source_type") ? 0 : (source=="BOOLEAN" || source=="BIT") ? 1 : source=="TINYINT" ? 2 : source=="SMALLINT" ? 3 : source=="INT" ? 4
                    : source=="CURRENCY" ? 5 : source=="SINGLE" ? 6 : source=="DOUBLE" ? 7 : (source=="DATE" || source=="DATETIME") ? 8
                    : (source=="DECIMAL" || source=="NUMERIC") ? 20 : source=="VARCHAR" ? 10 : source=="BLOB" ? 11 : (source=="MEMO" || (source=="TEXT" && origin=="MDBTOOLS_MYSQL")) ? 12 : source=="GUID" ? 15 : source=="ACE_ATTACHMENT_KEY" ? 101 : -1;
                bool found=false;
                if(size>0 && (code!=10 || (origin!="MDBTOOLS_MYSQL" && origin!="DAO_NATIVE" && origin!="DAO_SELECT_INTO"))) throw VbaRuntimeError(3251,"DAO source field capacity provenance unavailable");
                for(auto& column:columns) if(column.name.toCaseFolded()==name) {
                    column.sourceType=code;column.sourceSize=static_cast<int>(size);
                    if(origin=="DAO_SELECT_INTO" && code!=20) {
                        const auto field=intrinsicMakeTableField(code,column.sourceSize,column.name);
                        if(field.declaration.isEmpty() || declarations.value(name)!=field.declaration || source!=field.sourceType)
                            throw VbaRuntimeError(3251,"DAO make-table source field storage is not proven");
                        if(!makeTableSql) {
                            QSqlQuery proof(db);proof.prepare("SELECT sql FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE");
                            proof.addBindValue(tableName);if(!proof.exec()||!proof.next())queryFailure(proof);
                            makeTableSql=proof.value(0).toString();
                        }
                        if(!hasExactNativeCheck(*makeTableSql,field.check))
                            throw VbaRuntimeError(3251,"DAO make-table field constraint is not proven");
                    }
                    if(code==101) {
                        if(!attachmentEvidence) attachmentEvidence=daoAttachmentEvidence(db,tableName);
                        bool exact=false;
                        if(attachmentEvidence) for(const auto& group:attachmentEvidence->columns) exact|=group.name==column.name;
                        if(!exact || column.type!="INTEGER" || column.hasDefault || origin!="MDBTOOLS_MYSQL" || size!=0)
                            throw VbaRuntimeError(3251,"DAO: Attachment field has no proven source identity");
                    }
                    if(code==20) {const auto precision=object.value("source_precision"),scale=object.value("source_scale");const auto p=precision.toDouble(-1),s=scale.toDouble(-1);if(column.type!="DECIMAL_EXACT" || !precision.isDouble() || !scale.isDouble() || p<1 || p>28 || std::floor(p)!=p || s<0 || s>p || std::floor(s)!=s) throw VbaRuntimeError(3251,"DAO: Decimal source precision/scale is not proven");column.decimalPrecision=static_cast<int>(p);column.decimalScale=static_cast<int>(s);}
                    if(origin=="DAO_NATIVE" && object.contains("native_required")) {
                        const auto required=object.value("native_required");
                        if(!required.isBool() || (required.toBool() && !notNull.value(name))) throw VbaRuntimeError(3251,"DAO native Required definition is not enforced");
                        column.required=required.toBool();
                    }
                    if(origin=="DAO_NATIVE" && object.contains("native_attributes")) {
                        const auto attribute=object.value("native_attributes");const auto expected=(code==10 || code==11 || code==12) ? 2 : 1;
                        if(!attribute.isDouble() || (attribute.toDouble()!=expected && !(code==4 && attribute.toDouble()==17))) throw VbaRuntimeError(3251,"DAO native field attributes invalid");
                        column.nativeAttributes=static_cast<int>(attribute.toDouble());
                    }
                    if(object.contains("source_display_properties_proven")) {const auto proven=object.value("source_display_properties_proven");if(!proven.isBool() || (origin!="MDBTOOLS_MYSQL" && origin!="MDBTOOLS_ACCESS")) throw VbaRuntimeError(3251,"DAO: Source field property provenance invalid");column.sourceDisplayProven=proven.toBool();if(column.sourceDisplayProven) for(const auto& property:{QString("caption"),QString("description")}) if(object.contains("source_"+property)) {const auto value=object.value("source_"+property),identity=object.value("source_"+property+"_id");const auto text=value.toString();if(!value.isString() || text.size()>4096 || text.contains(QChar(0)) || !text.isValidUtf16() || !identity.isString() || QUuid::fromString(identity.toString()).isNull()) throw VbaRuntimeError(3251,"DAO: Source field display property invalid");if(property=="caption") {column.caption=text;column.captionIdentity=identity.toString();}else {column.description=text;column.descriptionIdentity=identity.toString();}}}
                    if(column.sourceDisplayProven) {
                        if(object.contains("source_required")) {const auto value=object.value("source_required");if(!value.isBool() || (value.toBool() && !notNull.value(name))) throw VbaRuntimeError(3251,"DAO: Source Required definition is not enforced");column.required=value.toBool();}
                        if(object.contains("source_allow_zero_length")) {const auto value=object.value("source_allow_zero_length");if(!value.isBool() || (code!=10 && code!=12) || column.type!="TEXT") throw VbaRuntimeError(3251,"DAO: Source AllowZeroLength definition invalid");column.allowZeroLength=value.toBool();}
                    }
                    if(object.contains("native_decimal_places")) {
                        const auto places=object.value("native_decimal_places");const auto n=places.toInt(-1);
                        if(origin!="DAO_NATIVE"||!column.nativeAttributes||!nativeNumericPresentationAllowed(code,*column.nativeAttributes)||!places.isDouble()||places.toDouble()!=n||n<0||n>15)
                            throw VbaRuntimeError(3251,"DAO: Native DecimalPlaces metadata invalid");
                        column.nativeDecimalPlaces=n;
                    }
                    if(object.contains("source_presentation")) {
                        if(!column.sourceDisplayProven || (origin!="MDBTOOLS_MYSQL" && origin!="MDBTOOLS_ACCESS"))
                            throw VbaRuntimeError(3251,"DAO: Source presentation property provenance invalid");
                        try {column.sourcePresentation=checkedAccessFieldPresentation(object.value("source_presentation"));}
                        catch(const std::exception&) {throw VbaRuntimeError(3251,"DAO: Source presentation property definition invalid");}
                    }
                    if(object.contains("source_input_mask_proven")) {
                        const auto proof=object.value("source_input_mask_proven");
                        if(!proof.isBool() || !proof.toBool() || !column.sourcePresentation ||
                           !column.sourceDisplayProven || (origin!="MDBTOOLS_MYSQL" && origin!="MDBTOOLS_ACCESS"))
                            throw VbaRuntimeError(3251,"DAO: Original field InputMask provenance invalid");
                        column.sourceInputMaskProven=true;
                    }
                    if(column.sourcePresentation && column.sourcePresentation->contains("inputmask") && !column.sourceInputMaskProven)
                        throw VbaRuntimeError(3251,"DAO: Original field InputMask provenance unavailable");
                    if(object.contains("native_lookup") || object.contains("native_lookup_id")) {
                        const auto identity=object.value("native_lookup_id");
                        if(origin!="DAO_NATIVE" || column.sourcePresentation || !column.nativeAttributes ||
                           (*column.nativeAttributes&16) || (code!=2&&code!=3&&code!=4&&code!=10) ||
                           !identity.isString()||QUuid::fromString(identity.toString()).isNull())
                            throw VbaRuntimeError(3251,"DAO: Native lookup property provenance invalid");
                        try {column.sourcePresentation=checkedNativeLookupPresentation(object.value("native_lookup"));}
                        catch(const std::exception&) {throw VbaRuntimeError(3251,"DAO: Native lookup definition invalid");}
                        if(column.sourcePresentation->value("rowsourcetype")=="Value List"&&code!=10)
                            throw VbaRuntimeError(3251,"DAO: Native Value List requires a Text field");
                        column.presentationIdentity=identity.toString();
                    }
                    if(object.contains("source_default_absent")) {
                        const auto value=object.value("source_default_absent");
                        const bool counter=object.value("auto_number").toBool();
                        if(!value.isBool() || !value.toBool() || !column.sourceDisplayProven ||
                           (origin!="MDBTOOLS_MYSQL" && origin!="MDBTOOLS_ACCESS") ||
                           (counter && (!object.value("auto_number_native").toBool() || code!=4)) ||
                           (!counter && column.hasDefault && (code!=1 || column.literalDefault!="0")) || code==101)
                            throw VbaRuntimeError(3251,"DAO: Original empty DefaultValue provenance invalid");
                        column.sourceDefaultAbsent=true;column.sourceDefaultAbsentCounter=counter;
                    }
                    if(object.contains("source_format_properties_proven")) {
                        const auto proof=object.value("source_format_properties_proven");
                        if(!proof.isBool() || !column.sourceDisplayProven || (origin!="MDBTOOLS_MYSQL" && origin!="MDBTOOLS_ACCESS")) throw VbaRuntimeError(3251,"DAO: Original field Format provenance invalid");
                        column.sourceFormatProven=proof.toBool();
                    }
                    if(object.contains("source_format") || object.contains("source_format_id")) {
                        const auto value=object.value("source_format"),identity=object.value("source_format_id");const auto text=value.toString();
                        if(!column.sourceFormatProven || !value.isString() || text.size()>4096 || text.contains(QChar(0)) || !text.isValidUtf16() || !identity.isString() || QUuid::fromString(identity.toString()).isNull()) throw VbaRuntimeError(3251,"DAO: Original field Format property invalid");
                        column.format=text;column.formatIdentity=identity.toString();
                    }
                    if(object.contains("native_inputmask")||object.contains("native_inputmask_id")) {
                        const auto mask=object.value("native_inputmask"),identity=object.value("native_inputmask_id");
                        if(origin!="DAO_NATIVE"||code!=8||!column.nativeAttributes||*column.nativeAttributes!=1||
                           !column.required||column.physicalType!="DATETIME"||
                           !object.value("native_date_canonical").isBool()||!object.value("native_date_canonical").toBool()||
                           !mask.isString()||(!mask.toString().isEmpty()&&mask.toString()!="99/99/00;0")||
                           !identity.isString()||QUuid::fromString(identity.toString()).isNull())
                            throw VbaRuntimeError(3251,"DAO: Native DateTime InputMask definition invalid");
                        column.nativeInputMask=mask.toString();column.nativeInputMaskIdentity=identity.toString();
                    }
                    if(origin=="DAO_NATIVE") for(const auto& property:{QString("caption"),QString("description"),QString("format")}) if(object.contains("native_"+property)) {const auto value=object.value("native_"+property);const auto text=value.toString();if(!value.isString() || text.size()>255 || text.contains(QChar(0)) || !text.isValidUtf16() || (property=="caption" && (text.contains('\n') || text.contains('\r')))) throw VbaRuntimeError(3251,"DAO: Native field display property invalid");const auto identity=object.value("native_"+property+"_id");if(!identity.isString() || QUuid::fromString(identity.toString()).isNull()) throw VbaRuntimeError(3251,"DAO: Native field property identity invalid");if(property=="caption") {column.caption=text;column.captionIdentity=identity.toString();}else if(property=="description") {column.description=text;column.descriptionIdentity=identity.toString();}else {column.format=text;column.formatIdentity=identity.toString();}}
                    if(origin=="DAO_NATIVE" && object.contains("native_validation_text")) {const auto message=object.value("native_validation_text");if(!message.isString() || message.toString().size()>255 || message.toString().contains(QChar(0)) || !message.toString().isValidUtf16() || !nativeFieldValidationAllowed(code,object.value("native_date_canonical").toBool())) throw VbaRuntimeError(3251,"DAO: Native ValidationText declaration invalid");column.validationText=message.toString();}
                    if(origin=="DAO_NATIVE" && object.contains("native_validation_strict_null")) {
                        const auto strict=object.value("native_validation_strict_null");
                        if(!strict.isBool()||!object.contains("native_validation_rule")||((code<1||code>8)&&code!=20))
                            throw VbaRuntimeError(3251,"DAO: Native validation Null policy declaration invalid");
                        column.validationStrictNull=strict.toBool();
                    }
                    if(origin=="DAO_NATIVE" && object.contains("native_validation_rule")) {const auto rule=object.value("native_validation_rule");if(!rule.isString() || !nativeFieldValidationAllowed(code,object.value("native_date_canonical").toBool())) throw VbaRuntimeError(3251,"DAO: Native ValidationRule declaration invalid");column.validationRule=rule.toString();if(code==20&&!column.validationStrictNull)throw VbaRuntimeError(3251,"Decimal validation requires the exact Null policy");(void)nativeFieldValidationPredicate(code,column.validationRule,quote(column.name),column.validationStrictNull);}
                    if(origin=="DAO_NATIVE" && object.contains("native_date_canonical")) {const auto canonical=object.value("native_date_canonical");if(!canonical.isBool() || code!=8) throw VbaRuntimeError(3251,"DAO: Native Date storage declaration invalid");column.canonicalDate=canonical.toBool();}
                    if(object.contains("native_scalar_default_source")) {
                        const auto authored=object.value("native_scalar_default_source");
                        if(origin!="DAO_NATIVE"||!authored.isString()||!column.nativeAttributes||!column.hasDefault||column.literalDefault.isEmpty())
                            throw VbaRuntimeError(3251,"DAO: Native scalar default source lacks owned literal storage");
                        const auto expression=authored.toString();
                        const auto literal=closedNativeTableDefault(expression,code);
                        const auto expected=code==5?nativeCurrencyDefaultSql(literal):accessLiteralDefaultSql(literal).value_or(QString{});
                        if(expected.isEmpty())throw VbaRuntimeError(3251,"DAO: Native scalar default literal unavailable");
                        // Both operands are restricted literal SQL, not the
                        // authored expression or other arbitrary schema SQL.
                        QSqlQuery proof(db);if(!proof.exec("SELECT "+expected+","+column.literalDefault)||!proof.next())queryFailure(proof);
                        const auto first=proof.value(0),second=proof.value(1);proof.finish();
                        const bool equal=first.isNull()?second.isNull():!second.isNull()&&
                            ((code==10||code==12)?first.metaType().id()==QMetaType::QString&&second.metaType().id()==QMetaType::QString&&first.toString()==second.toString():
                            first.metaType().id()!=QMetaType::QString&&second.metaType().id()!=QMetaType::QString&&first.toDouble()==second.toDouble());
                        if(!equal)throw VbaRuntimeError(3251,"DAO: Authored scalar default disagrees with physical literal");
                        column.scalarDefaultSource=expression;
                    }
                    if(origin=="DAO_NATIVE"&&object.contains("native_date_default_source")) {
                        const auto source=object.value("native_date_default_source");const auto expression=source.toString();
                        if(!source.isString()||expression.isEmpty()||expression.size()>255||expression.contains(QChar(0))||!expression.isValidUtf16()||code!=8||!column.canonicalDate.value_or(false)||!column.hasDefault)
                            throw VbaRuntimeError(3251,"DAO: Native Date default source declaration invalid");
                        const auto expectedClock=nativeDateDefaultSql(expression);
                        const auto actualClock=nativeDateDefaultExpression(column.storedDefault);
                        if(expectedClock) {
                            if(!actualClock||nativeDateDefaultSql(*actualClock)!=expectedClock)
                                throw VbaRuntimeError(3251,"DAO: Authored Date clock disagrees with physical default");
                        } else {
                            const auto expected=nativeDateLiteralSql(expression);
                            if(!expected||actualClock||column.literalDefault!=*expected)
                                throw VbaRuntimeError(3251,"DAO: Authored Date literal disagrees with physical default");
                        }
                        column.dateDefaultSource=expression;
                    }
                    if(origin=="DAO_NATIVE" && object.contains("native_allow_zero_length")) {
                        const auto allowed=object.value("native_allow_zero_length");if(!allowed.isBool() || (code!=10 && code!=12)) throw VbaRuntimeError(3251,"DAO: Native AllowZeroLength declaration invalid");column.allowZeroLength=allowed.toBool();
                    }
                    found=true;break;
                }
                if(!found) throw VbaRuntimeError(3251,"DAO source schema field unavailable");
            }
        }
        if(query.lastError().isValid()) queryFailure(query);
    }
    const auto counter32=jetLongAccessColumns(db,tableName);
    for(auto& column:columns) {
        if(column.nativeAttributes && (*column.nativeAttributes&16) && !counter32.contains(column.name.toCaseFolded())) throw VbaRuntimeError(3251,"DAO native AutoNumber attribute lacks a generator");
        if(counter32.contains(column.name.toCaseFolded())) {column.type="INTEGER4";column.sourceType=4;column.generatorAttributes=17;}
        if(column.sourceDefaultAbsentCounter && column.generatorAttributes!=17)
            throw VbaRuntimeError(3251,"DAO: Original empty AutoNumber DefaultValue lacks a proven generator");
    }
    bool encodedDefault=false;for(const auto& column:columns) encodedDefault|=column.type=="DECIMAL_EXACT" && column.literalDefault.startsWith("X'");
    if(encodedDefault) {
        const auto proven=checkedDecimalStorage(db,tableName,columns);
        for(const auto& column:columns) if(column.type=="DECIMAL_EXACT" && column.literalDefault.startsWith("X'")) {
            if(!proven.contains(column.name.toCaseFolded())) throw VbaRuntimeError(3251,"Decimal default requires proven field precision/scale and constraint");
            (void)nativeFieldDefaultExpression(column);
        }
    }
    return columns;
}
QVector<MakeTableFieldStorage> makeTableDirectStorage(QSqlDatabase db,const AccessMakeTableSource& select) {
    QVector<MakeTableFieldStorage> result(select.columns.size());
    QMap<QString,QVector<TableSchemaColumn>> schemas;
    for(qsizetype at=0;at<select.directOrigins.size();++at) {
        const auto origin=select.directOrigins[at];
        if(origin.first.isEmpty() || origin.first.startsWith("_la_",Qt::CaseInsensitive) || origin.first.startsWith("sqlite_",Qt::CaseInsensitive))continue;
        if(!schemas.contains(origin.first))schemas.insert(origin.first,readTableSchemaColumns(db,origin.first));
        const auto& schema=schemas.constFind(origin.first).value();
        for(const auto& column:schema) if(column.name==origin.second) {
            // Use only an independently typed field, never the first value.
            // Generated Counter behavior and arbitrary expressions keep
            // their existing paths. Imported text has physical TEXT backing.
            if(column.generatorAttributes>=0 || column.sourceType<=0)break;
            const auto field=intrinsicMakeTableField(column.sourceType,column.sourceSize,select.columns[at]);
            if(field.declaration.isEmpty())break;
            auto physical=column.physicalType;physical.remove(QRegularExpression("\\s+"));
            const auto code=column.sourceType;
            // Do not convert imported signed Currency ticks to REAL, nor
            // claim canonical Date metadata for an unproved legacy field.
            if(code==5&&(!column.nativeAttributes||*column.nativeAttributes!=1||!column.required.has_value()||column.type!="CURRENCY_REAL"))break;
            if(code==8&&(!column.nativeAttributes||*column.nativeAttributes!=1||!column.required.has_value()||!column.canonicalDate.value_or(false)))break;
            bool backing=physical==field.declaration;
            if(code==10)backing|=physical=="TEXT";
            else if(code>=1 && code<=4)backing|=physical=="INTEGER" || physical=="INT" || (code==1 && physical=="BOOL");
            else if(code==6 || code==7)backing|=physical=="REAL";
            if(!backing)break;
            result[at]=field;break;
        }
    }
    return result;
}
void verifyMakeTableFieldStorage(QSqlDatabase db,const QString& table,const AccessMakeTableSource& select,const QVector<MakeTableFieldStorage>& fields) {
    const auto actual=readTableSchemaColumns(db,table);
    if(actual.size()!=select.columns.size())throw VbaRuntimeError(3251,"Typed make-table output count changed");
    for(qsizetype at=0;at<fields.size();++at) if(!fields[at].declaration.isEmpty()) {
        const auto& field=actual[at];
        const auto expected=intrinsicMakeTableField(field.sourceType,field.sourceSize,field.name);
        if(field.name!=select.columns[at] || expected.declaration!=fields[at].declaration || expected.sourceType!=fields[at].sourceType || expected.size!=fields[at].size)
            throw VbaRuntimeError(3251,"Typed make-table field metadata changed");
    }
}
void verifyMadeNativeOwnership(QSqlDatabase db,const QString& table,const QJsonArray& metadata) {
    const auto columns=readTableSchemaColumns(db,table);
    if(columns.size()!=metadata.size())throw VbaRuntimeError(3251,"Native make-table ownership requires every field");
    for(qsizetype at=0;at<columns.size();++at) {
        const auto& column=columns[at];const auto field=metadata[at].toObject();
        if(column.name!=field.value("name").toString()||!column.nativeAttributes||*column.nativeAttributes!=field.value("native_attributes").toInt()
            ||!column.required.has_value()||*column.required||column.hasDefault||!column.validationRule.isEmpty()
            ||!column.validationText.isEmpty()
            ||column.sourceType<=0||column.generatorAttributes>=0
            ||(column.sourceType==5&&column.type!="CURRENCY_REAL")
            ||(column.sourceType==8&&!column.canonicalDate.value_or(false))
            ||((column.sourceType==10||column.sourceType==12)&&!column.allowZeroLength.value_or(false)))
            throw VbaRuntimeError(3251,"Native make-table fresh field properties are not proven");
    }
}
bool hasExactNativeCheck(const QString& sql,const QString& expected,bool tokenEquivalent) {
    const auto opaque=[&](qsizetype& at) {
        if(at>=sql.size()) return false;const auto ch=sql[at];
        if(ch=='\'' || ch=='"' || ch=='`' || ch=='[') {const auto close=ch=='[' ? QChar(']') : ch;++at;while(at<sql.size()) {if(sql[at++]==close) {if(at<sql.size() && sql[at]==close) {++at;continue;}break;}}return true;}
        if(sql.mid(at,2)=="--") {const auto end=sql.indexOf('\n',at+2);at=end<0 ? sql.size() : end+1;return true;}
        if(sql.mid(at,2)=="/*") {const auto end=sql.indexOf("*/",at+2);at=end<0 ? sql.size() : end+2;return true;}return false;
    };
    for(qsizetype at=0;at<sql.size();) {
        if(opaque(at)) continue;
        if(!sql[at].isLetter() && sql[at]!='_') {++at;continue;}
        const auto first=at++;while(at<sql.size() && (sql[at].isLetterOrNumber() || sql[at]=='_')) ++at;
        if(sql.mid(first,at-first).compare("CHECK",Qt::CaseInsensitive)!=0) continue;
        while(at<sql.size() && sql[at].isSpace()) ++at;if(at>=sql.size() || sql[at]!='(') continue;
        const auto begin=++at;int depth=1;
        while(at<sql.size()) {if(opaque(at)) continue;if(sql[at]=='(') ++depth;else if(sql[at]==')' && --depth==0) break;++at;}
        if(depth==0) {const auto actual=sql.mid(begin,at-begin).trimmed();if(actual==expected || (tokenEquivalent && equivalentNativeSchemaSql(actual,expected))) return true;}if(at<sql.size()) ++at;
    }
    return false;
}
QMap<QString,QPair<int,int>> checkedDecimalStorage(QSqlDatabase db,const QString& table,const QVector<TableSchemaColumn>& columns) {
    QMap<QString,QPair<int,int>> result;bool any=false;for(const auto& column:columns) any=any || column.type=="DECIMAL_EXACT";
    if(!any) return result;QSqlQuery query(db);query.prepare("SELECT sql FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE");query.addBindValue(table);if(!query.exec()) queryFailure(query);if(!query.next()) return result;const auto sql=query.value(0).toString();query.finish();
    for(const auto& column:columns) if(column.type=="DECIMAL_EXACT" && column.sourceType==20 && column.decimalPrecision>0) {
        const auto check=decimalFieldCheck(column.name,{column.decimalPrecision,column.decimalScale});
        if(hasExactNativeCheck(sql,check)) result.insert(column.name.toCaseFolded(),{column.decimalPrecision,column.decimalScale});
    }
    return result;
}
// Imported or partially proven make-table Decimal fields can have exact
// precision/scale and CHECK storage without DAO_NATIVE field attributes.
// Accept that independent proof only for Decimal.
QMap<QString,QPair<int,int>> checkedDecimalOperationShapes(QSqlDatabase db,const QString& table,const QVector<TableSchemaColumn>& schema) {
    bool any=false;for(const auto& field:schema)any|=field.sourceType==20||field.type=="DECIMAL_EXACT";
    if(!any)return {};
    QSqlQuery proof(db);if(!proof.prepare("SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE OR name='_la_table_schema' COLLATE NOCASE"))
        throw VbaRuntimeError(3146,"Decimal storage proof unavailable");
    proof.addBindValue(table);if(!proof.exec())queryFailure(proof);
    if(proof.next())throw VbaRuntimeError(3251,"Decimal operation requires an unshadowed physical table and catalog");proof.finish();
    if(!proof.exec("PRAGMA ignore_check_constraints")||!proof.next())queryFailure(proof);
    if(proof.value(0).toInt()!=0)throw VbaRuntimeError(3251,"Decimal operation requires enforced constraints");proof.finish();
    return checkedDecimalStorage(db,table,schema);
}
// Decimal relationship equality uses the canonical signed scale-28 binary
// key, never a Double conversion. Require matching owned shapes and CHECKs.
std::optional<QPair<int,int>> nativeDecimalRelationShape(QSqlDatabase db,const QString& table,const TableSchemaColumn& column) {
    if(column.sourceType!=20 || column.type!="DECIMAL_EXACT" || column.physicalType.trimmed().compare("DECIMAL_EXACT",Qt::CaseInsensitive)!=0 ||
       !column.nativeAttributes || *column.nativeAttributes!=1 || !column.required.has_value()) return {};
    const auto shapes=checkedDecimalOperationShapes(db,table,{column});
    const auto found=shapes.constFind(column.name.toCaseFolded());
    if(found==shapes.cend()) return {};
    return *found;
}
void verifyNativeDecimalRelationRows(QSqlDatabase db,const QString& table,const TableSchemaColumn& column,QPair<int,int> shape) {
    SqliteExecutionBudget budget(db,100000000,30000);
    QSqlQuery query(db);
    if(!query.exec("SELECT "+quote(column.name)+" FROM main."+quote(table))) queryFailure(query);
    qint64 count=0;
    while(query.next()) {
        if(++count>1000000) throw VbaRuntimeError(3251,"DAO: Decimal relation key row bound exceeded");
        const auto value=query.value(0);if(value.isNull()) continue;
        if(value.metaType().id()!=QMetaType::QByteArray) throw VbaRuntimeError(3251,"DAO: Decimal relation key is not canonical binary storage");
        const auto bytes=value.toByteArray();
        try {
            if(!decimalFitsField(decimalFromSqlKey(std::vector<unsigned char>(bytes.cbegin(),bytes.cend())),shape.first,shape.second))
                throw VbaRuntimeError(3251,"Decimal value outside declared shape");
        } catch(const VbaRuntimeError&) {throw VbaRuntimeError(3251,"DAO: Decimal relation key lacks canonical precision/scale proof");}
    }
    if(query.lastError().isValid())queryFailure(query);
}
bool exactNativeCurrencyColumn(QSqlDatabase db,const QString& table,const TableSchemaColumn& column) {
    if(column.sourceType!=5 || !column.nativeAttributes || *column.nativeAttributes!=1 || !column.required || column.type!="CURRENCY_REAL") return false;
    QSqlQuery declared(db);if(!declared.exec("PRAGMA main.table_info("+quote(table)+")")) queryFailure(declared);
    while(declared.next()) if(declared.value(1).toString()==column.name) return declared.value(2).toString().trimmed().compare("REAL",Qt::CaseInsensitive)==0;
    return false;
}
bool canonicalNativeDateColumn(QSqlDatabase db,const QString& table,const TableSchemaColumn& column) {
    if(column.sourceType!=8 || !column.nativeAttributes || *column.nativeAttributes!=1 || !column.required || !column.canonicalDate.value_or(false)) return false;
    QSqlQuery declared(db);if(!declared.exec("PRAGMA main.table_info("+quote(table)+")")) queryFailure(declared);
    while(declared.next()) if(declared.value(1).toString()==column.name) return declared.value(2).toString().trimmed().compare("DATETIME",Qt::CaseInsensitive)==0;
    return false;
}
QMap<QString,QVariant> literalDefaultValues(QSqlDatabase db,const QVector<TableSchemaColumn>& columns,bool clocks=false) {
    QStringList keys,expressions;
    for(const auto& field:columns) {auto expression=field.literalDefault;if(expression.isEmpty() && clocks && field.sourceType==8 && field.nativeAttributes) if(const auto clock=nativeDateDefaultExpression(field.storedDefault)) expression=*nativeDateDefaultSql(*clock);if(!expression.isEmpty()) {keys.append(field.name.toCaseFolded());expressions.append(expression);}}
    QMap<QString,QVariant> result;
    if(expressions.isEmpty()) return result;
    if(clocks) installJetSqlFunctions(db);
    QSqlQuery values(db);
    if(!values.exec("SELECT "+expressions.join(',')) || !values.next()) queryFailure(values);
    for(int i=0;i<keys.size();++i) {auto value=values.value(i);for(const auto& field:columns) if(field.name.toCaseFolded()==keys[i] && (field.type=="SINGLE_REAL" || field.type.contains("DATE",Qt::CaseInsensitive))) {value=sqlFieldValue(fromSql(value),field.type);break;}result.insert(keys[i],value);}
    return result;
}
struct NativeRecordsetIndex {QString name;QStringList fields,types;QVector<bool> descending,nullable;QVector<int> textSizes;QVector<QPair<int,int>> decimalShapes;bool ignoreNulls{};bool operator==(const NativeRecordsetIndex&) const=default;};
void verifyRecordsetIndexCell(const NativeRecordsetIndex& index,int field,const QVariant& value) {
    if(value.isNull()){if(!index.nullable.value(field))throw VbaRuntimeError(3251,"DAO: Unexpected Null in a required Seek index field");return;}
    const auto type=index.types[field];const int textSize=index.textSizes.value(field);
    if(type=="DECIMAL_EXACT") {
        const auto shape=index.decimalShapes.value(field);
        if(value.metaType().id()!=QMetaType::QByteArray||shape.first<=0)
            throw VbaRuntimeError(3251,"DAO: Decimal index requires proven exact binary storage");
        const auto bytes=value.toByteArray();
        try {
            const auto decoded=decimalFromSqlKey(std::vector<unsigned char>(bytes.cbegin(),bytes.cend()));
            if(!decimalFitsField(decoded,shape.first,shape.second))
                throw VbaRuntimeError(3251,"DAO: Decimal index key outside its physical field precision/scale");
        } catch(const VbaRuntimeError&) {
            throw VbaRuntimeError(3251,"DAO: Decimal index key lacks canonical precision/scale proof");
        }
    } else if(textSize>0) {
        if(value.metaType().id()!=QMetaType::QString)throw VbaRuntimeError(13,"DAO: Text index requires text storage");const auto text=value.toString();
        if(!text.isValidUtf16() || text.contains(QChar::Null) || text.size()>textSize)throw VbaRuntimeError(3251,"DAO: Text index storage is not proven");
    } else if(index.nullable.value(field) && QSet<QString>{"CURRENCY_REAL","SINGLE_REAL","DOUBLE","DATETIME"}.contains(type)) {
        // Nullable scalar indexes are read only through an exact native
        // storage contract. Verify every non-null cached key before comparing.
        try {
            if(type=="DATETIME") {
                if(value.metaType().id()!=QMetaType::QString || sqlFieldValue(qtFieldValue(value,type),type).toString()!=value.toString())
                    throw VbaRuntimeError(3251,"Date key is not canonical");
            } else {
                const auto kind=value.metaType().id();const auto numeric=value.toDouble();
                if((kind!=QMetaType::Double && kind!=QMetaType::Int && kind!=QMetaType::LongLong) || !std::isfinite(numeric))
                    throw VbaRuntimeError(3251,"Numeric key storage is not proven");
                if(kind==QMetaType::LongLong && (value.toLongLong() < -9007199254740992LL || value.toLongLong() > 9007199254740992LL))
                    throw VbaRuntimeError(3251,"Numeric key comparison would lose integer precision");
                if(sqlFieldValue(qtFieldValue(value,type),type).toDouble()!=numeric)
                    throw VbaRuntimeError(3251,"Numeric key is not canonical");
            }
        } catch(const VbaRuntimeError&) {throw VbaRuntimeError(3251,"DAO: Nullable scalar index key lacks canonical storage proof");}
    } else if(type=="INTEGER1" || type=="INTEGER2" || type=="INTEGER4") {
        const auto kind=value.metaType().id();const auto n=value.toLongLong();
        const qint64 low=type=="INTEGER1"?0:type=="INTEGER2"?-32768:std::numeric_limits<qint32>::min(),high=type=="INTEGER1"?255:type=="INTEGER2"?32767:std::numeric_limits<qint32>::max();
        if((kind!=QMetaType::Int && kind!=QMetaType::LongLong) || n<low || n>high)throw VbaRuntimeError(3251,"DAO: Integral index storage is not proven");
    }
}

NativeRecordsetIndex checkedRecordsetIndex(QSqlDatabase db,const QString& table,const QString& requested);
class Recordset;
VbaValue copyRecordsetQueryDefinition(QSqlDatabase db,const QString& source);
struct RecordsetData {
    std::shared_ptr<WorkspaceState> workspace;
    quint64 rollbackRevision{},fieldRevision{};
    QStringList columns;
    QVector<QPair<QString,QString>> fieldOrigins;
    QVector<TableSchemaColumn> frozenPropertyColumns;
    QString rowIdentity{"rowid"};
    std::optional<NativeRecordsetIndex> selectedIndex;
    QMap<QString,QString> types;
    QMap<QString,int> daoTypes,definitionSizes;
    QMap<QString,QPair<QString,QString>> attachmentOrigins;
    QMap<QString,QPair<int,int>> decimalTypes;
    QMap<QString,QVariant> literalDefaults;
    QMap<QString,QString> defaultExpressions,validationRules,validationTexts;
    QMap<QString,bool> requiredFields,allowZeroLengthFields;
    QVector<QVariantList> rows;
    QVector<QVariant> ids;
    QVector<quint64> bookmarks;QMap<qlonglong,quint64> ignoredBookmarks;
    // Native dynaset/snapshot population is separate from backing rows.
    // Shared bookmark tokens retain the observed count across cursor clones,
    // successful edits and reordering after a mutation.
    QSet<quint64> populatedBookmarks;
    qsizetype populatedPrefix{};
    quint64 nextBookmark{1};
    quint64 revision{};
    QByteArray family{QUuid::createUuid().toRfc4122()};
    QSet<Recordset*> cursors;
};
VbaValue fieldCollection(std::shared_ptr<Recordset> owner);
bool binaryFieldType(const QString& type) {
    const auto normalized=type.toUpper();
    return normalized=="BLOB" || normalized=="BINARY" || normalized=="VARBINARY" || normalized=="LONGBINARY";
}
class Field final : public VbaObject {
public:
    std::string_view className() const override { return "Field"; }
    bool isNativeType(std::string_view type) const override { return type=="dao.field" || type=="dao.field2"; }
    Field(std::shared_ptr<Recordset> owner, QString name) : owner_(std::move(owner)), name_(std::move(name)) {}
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        if(lower(name)=="properties") return VbaArgumentSignature{{"Index"},0};
        if(lower(name)=="getchunk") return VbaArgumentSignature{{"Offset","Bytes"},2};
        if(lower(name)=="appendchunk") return VbaArgumentSignature{{"Val"},1}; return {};
    }
    bool hasScalarDefault() const override { return true; }
    VbaValue scalarValue() override { return member("Value",{}); }
    void assignDefaultMember(const std::vector<VbaValue>& args,const VbaValue& value) override {
        if(!args.empty()) throw VbaRuntimeError(450,"DAO scalar default assignment takes no indices");
        assign("Value",value);
    }
    VbaValue member(std::string_view name, const std::vector<VbaValue>& args) override;
    void assignIndexedMember(std::string_view name,const std::vector<VbaValue>& args,const VbaValue& value) override {if(lower(name)!="properties" || args.size()!=1) throw VbaRuntimeError(438,"DAO: Indexed field property assignment unsupported");member("Properties",args).object->assign("Value",value);}

    void assign(std::string_view name, const VbaValue& value) override;
private:
    std::shared_ptr<Recordset> owner_;
    QString name_;
};
VbaValue nativeRecordValidationProperty(QSqlDatabase db,const QString& table,bool message);
qlonglong boundParameterSchemaVersion(QSqlDatabase db) {
    QSqlQuery version(db);
    if(!version.exec("PRAGMA main.schema_version")||!version.next())throw VbaRuntimeError(3146,"DAO: Bound parameter schema version unavailable");
    return version.value(0).toLongLong();
}
// A bound native read projection uses exactly the same typed physical
// predicate as the editable cursor. In particular, a Currency parameter
// outside the ordinary REAL binding range never passes through Double.
AccessQueryPlan checkedBoundParameterReadPlan(QSqlDatabase db,const AccessQueryPlan& original,const QMap<QString,QVariant>& values) {
    if(original.source.isEmpty()||original.parameters.isEmpty())throw VbaRuntimeError(3251,"DAO: Bound native query source unavailable");
    QString predicate;QVector<QPair<int,Qt::SortOrder>> ordering;QVector<AccessQueryColumn> projection;
    QString table;
    try{table=editableAccessQueryTable(db,original.source,&predicate,&ordering,&projection,&values);}
    catch(const VbaRuntimeError& error){
        if(error.number!=3251)throw;
        table=editableAccessJoinedQueryTable(db,original.source,&predicate,&ordering,&projection,&values);
    }
    if(predicate.isEmpty()||projection.isEmpty())throw VbaRuntimeError(3251,"DAO: Bound native query predicate unavailable");
    (void)physicalRowIdentity(db,table);(void)readTableSchemaColumns(db,table);
    const auto schema=db.record(table);const auto types=sqliteColumnTypes(db,table);
    AccessQueryPlan plan;QStringList columns,expected,sort;QVector<QPair<QString,QString>> expectedOrigins;
    for(const auto& item:projection) {
        const auto physical=schema.fieldName(item.column),visible=item.alias.isEmpty()?physical:item.alias;
        const auto type=types.value(physical.toCaseFolded());
        if(physical.isEmpty()||visible.isEmpty()||type.isEmpty())throw VbaRuntimeError(3251,"DAO: Bound native field proof unavailable");
        columns.append(quote(table)+"."+quote(physical)+" AS "+quote(visible));expected.append(visible);
        plan.resultTypes.append(type);expectedOrigins.append({table,physical});
    }
    for(const auto& item:ordering)sort.append(quote(table)+"."+quote(schema.fieldName(item.first))+(item.second==Qt::DescendingOrder?" DESC":" ASC"));
    plan.sql="SELECT "+columns.join(',')+" FROM main."+quote(table)+" WHERE ("+predicate+")";
    if(!sort.isEmpty())plan.sql+=" ORDER BY "+sort.join(',');
    QVector<QString> preparedTypes;QVector<QPair<QString,QString>> origins;
    if(accessQueryColumns(db,plan,&preparedTypes,&origins)!=expected||preparedTypes!=plan.resultTypes||origins!=expectedOrigins)
        throw VbaRuntimeError(3251,"DAO: Bound query projection proof changed");
    return plan;
}
class Recordset final : public VbaObject, public std::enable_shared_from_this<Recordset> {
public:
    std::string_view className() const override { return "Recordset"; }
    bool isNativeType(std::string_view type) const override { return type=="dao.recordset" || type=="dao.recordset2"; }
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        const auto key=lower(name);
        if (key=="findfirst" || key=="findlast" || key=="findnext" || key=="findprevious")
            return VbaArgumentSignature{{"Criteria"},1};
        if (key=="move") return VbaArgumentSignature{{"Rows","StartBookmark"},1};
        if (key=="seek") return VbaArgumentSignature{{"Comparison","Key1","Key2","Key3","Key4","Key5","Key6","Key7","Key8","Key9","Key10"},2};
        if (key=="getrows") return VbaArgumentSignature{{"NumRows"},0};
        if (key=="openrecordset") return VbaArgumentSignature{{"Type"},0};
        if (key=="requery") return VbaArgumentSignature{{"NewQueryDef"},0};
        if (key=="fields") return VbaArgumentSignature{{"Index"},0};
        return {};
    }
    Recordset(QSqlDatabase db, QString source, bool snapshot, QMap<QString,QVariant> bindings = {},AccessQueryPlan plan={},int cursorKind=0,bool requestedReadOnly=false,std::optional<qlonglong> formRow={},bool formAdd=false,const QMap<QString,QVariant>* authorParameters=nullptr,const QMap<QString,QVariant>* exactReadParameters=nullptr,bool allowJoinedProjection=false)
        : db_(std::move(db)), source_(std::move(source)), bindings_(std::move(bindings)), readOnly_(snapshot || cursorKind==8 || requestedReadOnly),strictReadOnly_(cursorKind==8 || requestedReadOnly), recordsetType_(cursorKind ? cursorKind : snapshot ? 4 : 2),queryPlan_(std::move(plan)) {
        if(exactReadParameters)exactReadParameters_=*exactReadParameters;
        data_->workspace=workspaceState(db_); data_->rollbackRevision=data_->workspace->rollbackRevision;
        openingName_=queryPlan_.source.isEmpty() ? source_ : queryPlan_.source.left(256);
        table_ = db_.tables().contains(source_, Qt::CaseInsensitive);
        const bool boundAuthorQuery=!queryPlan_.parameters.isEmpty()&&authorParameters&&!readOnly_;
        if(!table_ && !snapshot && recordsetType_==2 && !queryPlan_.source.isEmpty() && (queryPlan_.parameters.isEmpty()||boundAuthorQuery)) {
            try {
                QString predicate;QVector<QPair<int,Qt::SortOrder>> ordering;QVector<AccessQueryColumn> projection;
                // The existing typed single-table predicate proof converts the
                // opening parameter values into checked physical SQL literals.
                // Keep that original predicate for Edit, Delete and Requery;
                // changing the originating QueryDef must not retarget a cursor.
                QString target;bool joined=false;
                try{target=editableAccessQueryTable(db_,queryPlan_.source,&predicate,&ordering,&projection,boundAuthorQuery?authorParameters:nullptr);}
                catch(const VbaRuntimeError& error){
                    if(error.number!=3251||!allowJoinedProjection||(!queryPlan_.parameters.isEmpty()&&!boundAuthorQuery)||readOnly_)throw;
                    target=editableAccessJoinedQueryTable(db_,queryPlan_.source,&predicate,&ordering,&projection,boundAuthorQuery?authorParameters:nullptr);joined=true;
                }
                if((boundAuthorQuery||joined)&&predicate.isEmpty())throw VbaRuntimeError(3251,"DAO: Editable query predicate unavailable");
                (void)physicalRowIdentity(db_,target);(void)readTableSchemaColumns(db_,target);
                const auto schema=db_.record(target);QStringList terms,fields,names;
                for(const auto& field:projection) {const auto physical=schema.fieldName(field.column);fields.append(physical);names.append(field.alias.isEmpty() ? physical : field.alias);}
                for(const auto& item:ordering) terms.append(quote(schema.fieldName(item.first))+(item.second==Qt::DescendingOrder ? " DESC" : " ASC"));
                if(boundAuthorQuery||joined)authorSchemaVersion_=boundParameterSchemaVersion(db_);
                source_=target;table_=true;queryBased_=true;joinedProjection_=joined;queryWhere_=predicate;queryOrdering_=terms;queryProjection_=fields;queryOutputNames_=names;
            } catch(const VbaRuntimeError& failure) {
                // A successfully bound query can have a type conversion or
                // expression outside the narrower physical-write proof. Keep
                // its existing read-only execution instead of extrapolating.
                if(failure.number!=3251&&!(boundAuthorQuery&&(failure.number==13||failure.number==6||failure.number==3061)))throw;
            }
        }
        if(table_ && nativeTableNames(db_).contains(source_,Qt::CaseInsensitive)) tableGeneration_=data_->workspace->tableGenerations.value(source_.toCaseFolded());
        readOnly_ |= !table_ || !connectionUpdatable(db_) || aceSnapshotReadOnly(db_,source_);
        if(formRow || formAdd) {
            if((formRow&&formAdd)||readOnly_ || !table_ || queryBased_ || recordsetType_!=2 || !tableGeneration_)throw VbaRuntimeError(3251,"DAO: Direct native form edit source unavailable");
            if(!sqlite3_get_autocommit(data_->workspace->connection))throw VbaRuntimeError(3251,"DAO: Direct form row edit requires no enclosing transaction");
            formRow_=formRow;formAdding_=formAdd;
            queryWhere_=formAdd ? QString("0") : physicalRowIdentity(db_,source_)+"="+QString::number(*formRow);
        }
        reload();
        data_->cursors.insert(this);
    }
    Recordset(QSqlDatabase db,QStringList columns,QMap<QString,QString> types,QVector<QVariantList> rows,QVector<QVariant> ids,const QString& physicalMetadataSource={},const QStringList& physicalMetadataFields={},std::optional<int> provenFormRecordsetType={})
        : db_(std::move(db)),readOnly_(true),frozen_(true),frozenReportedType_(provenFormRecordsetType) {
        if(frozenReportedType_&&*frozenReportedType_!=2&&*frozenReportedType_!=4)throw VbaRuntimeError(3251,"DAO: Unsupported proven form recordset type");
        data_->workspace=workspaceState(db_); data_->rollbackRevision=data_->workspace->rollbackRevision;
        data_->columns=std::move(columns); data_->types=std::move(types); data_->rows=std::move(rows); data_->ids=std::move(ids);
        // A proven physical form source can supply declaration metadata.
        // An explicitly checked query projection maps visible aliases to
        // physical columns; a generic snapshot still supplies no origin.
        if(!physicalMetadataSource.isEmpty()) {
            const auto schema=readTableSchemaColumns(db_,physicalMetadataSource);
            const auto physical=physicalMetadataFields.isEmpty()?data_->columns:physicalMetadataFields;
            bool exact=physical.size()==data_->columns.size()&&( !physicalMetadataFields.isEmpty()||schema.size()==data_->columns.size());
            QVector<int> mapping;QSet<int> seen;
            for(int i=0;exact&&i<physical.size();++i) {
                int at=-1;
                if(physicalMetadataFields.isEmpty()) {
                    if(schema[i].name==physical[i])at=i;
                } else for(int candidate=0;candidate<schema.size();++candidate)
                    if(schema[candidate].name==physical[i]){at=candidate;break;}
                if(at<0||seen.contains(at)||data_->types.value(data_->columns[i].toCaseFolded())!=schema[at].type)exact=false;
                else {seen.insert(at);mapping.append(at);}
            }
            if(exact) {
                data_->fieldOrigins.resize(data_->columns.size());
                for(int i=0;i<mapping.size();++i) {
                    const auto& field=schema[mapping[i]];
                    // A matching original Jet declaration can supply the
                    // same individually proven metadata as its TableDef.
                    // Do not infer native validation/attributes or unknown
                    // source types from the physical SQLite affinity.
                    if((!field.nativeAttributes&&!field.sourceDisplayProven)||field.sourceType<=0||field.sourceType==101)continue;
                    if(!field.nativeAttributes&&!QSet<int>{1,2,3,4,5,6,7,8,10,11,12,15,20}.contains(field.sourceType))continue;
                    const auto key=data_->columns[i].toCaseFolded();
                    data_->fieldOrigins[i]={physicalMetadataSource,field.name};
                    auto properties=field;properties.name=data_->columns[i];properties.fieldOrigin=data_->fieldOrigins[i];
                    data_->frozenPropertyColumns.append(std::move(properties));
                    data_->daoTypes.insert(key,field.sourceType);
                    const auto size=field.sourceType==20?-1:field.sourceType==10?(field.sourceSize>0?field.sourceSize:-1):static_cast<int>(fixedDaoFieldSize(field.sourceType).number);
                    data_->definitionSizes.insert(key,size);
                    if(const auto expression=nativeFieldDefaultExpression(field))data_->defaultExpressions.insert(key,*expression);
                    if(field.required)data_->requiredFields.insert(key,*field.required);
                    if(field.allowZeroLength)data_->allowZeroLengthFields.insert(key,*field.allowZeroLength);
                    if(field.nativeAttributes){data_->validationRules.insert(key,field.validationRule);data_->validationTexts.insert(key,field.validationText);}
                }
            }
        }
        for (qsizetype i=0;i<data_->rows.size();++i) data_->bookmarks.append(data_->nextBookmark++);
        data_->cursors.insert(this);
    }
    void beginFormRowEdit(const QStringList& columns,const QVariantList& observed,bool allowProjection=false,const QString& membershipPredicate={},const QStringList& stableSortFields={},const QStringList& protectedFields={}) {
        if(!formRow_ || data_->rows.size()!=1 || data_->ids.size()!=1 || data_->ids.first().toLongLong()!=*formRow_ ||
           (!allowProjection&&columns!=data_->columns) || columns.isEmpty() || observed.size()!=columns.size() || !data_->attachmentOrigins.isEmpty())
            throw VbaRuntimeError(3197,"DAO: Form row observation is unavailable or changed");
        // The form observed only its projected fields. Capture the hidden
        // physical values at Edit, then prove this entire mixed baseline
        // against the same row. Only projected fields are writable.
        auto baseline=data_->rows.first();QSet<int> visible;
        for(int i=0;i<columns.size();++i) {
            const int at=column(columns[i]);
            if(visible.contains(at))throw VbaRuntimeError(3251,"DAO: Form projection repeats a physical field");
            visible.insert(at);baseline[at]=observed[i];
        }
        const auto primary=db_.primaryIndex(source_);if(primary.isEmpty())throw VbaRuntimeError(3251,"DAO: Form row edit requires a proven primary key");
        const auto generated=generatedAccessColumns(db_,source_);QSet<QString> protectedKeys;
        for(int i=0;i<primary.count();++i) {
            const auto field=primary.fieldName(i);const auto at=column(field);
            if(!visible.contains(at)||baseline[at].isNull())throw VbaRuntimeError(3251,"DAO: Form row primary key value unavailable");
            protectedKeys.insert(field.toCaseFolded());formKeyNames_.append(field);formKeyFields_.append(quote(field));formKeyValues_.append(baseline[at]);
        }
        for(const auto& name:protectedFields){
            const int at=column(name);if(!visible.contains(at)||baseline[at].isNull())throw VbaRuntimeError(3251,"DAO: Protected form field observation unavailable");
            protectedKeys.insert(name.toCaseFolded());
            const auto field=quote(data_->columns[at]);if(!formStableSortFields_.contains(field)){formStableSortFields_.append(field);formStableSortValues_.append(baseline[at]);}
        }
        for(const auto& name:columns) {
            const auto key=name.toCaseFolded();
            if(!protectedKeys.contains(key)&&!generated.contains(key)&&(!binaryFieldType(data_->types.value(key))||formOwnBinaryField(name)))formWritableFields_.insert(key);
        }
        if(!allowProjection&&(!membershipPredicate.isEmpty()||!stableSortFields.isEmpty()))
            throw VbaRuntimeError(3251,"DAO: Query guards require a proven form projection");
        formMembershipPredicate_=membershipPredicate;
        for(const auto& name:stableSortFields) {
            const int at=column(name);const auto field=quote(data_->columns[at]);if(!formStableSortFields_.contains(field)){formStableSortFields_.append(field);formStableSortValues_.append(baseline[at]);}
        }
        QStringList fields;for(const auto& field:data_->columns)fields.append(quote(field));
        QVariantList bindings;const auto exact=observedRecordPredicate(fields,baseline,bindings);
        SqliteExecutionBudget budget(db_);
        const auto membership=formMembershipPredicate_.isEmpty()?QString{}:" AND ("+formMembershipPredicate_+")";
        QSqlQuery proof(db_);if(!proof.prepare("SELECT 1 FROM main."+quote(source_)+" WHERE "+data_->rowIdentity+"=?"+exact+membership))queryFailure(proof);
        proof.addBindValue(*formRow_);for(const auto& binding:bindings)proof.addBindValue(binding);
        if(!proof.exec())queryFailure(proof);if(!proof.next())throw VbaRuntimeError(3197,"DAO: Form row changed before Edit; refresh first");
        proof.finish();member("Edit",{});pending_=baseline;editObservation_->values=baseline;data_->rows[0]=baseline;
    }
    void beginFormRowAdd(const QStringList& columns,const QMap<QString,QVariant>& fixedFields={},const QString& membershipPredicate={}) {
        if(!formAdding_||!data_->rows.isEmpty()||columns!=data_->columns||!data_->attachmentOrigins.isEmpty())
            throw VbaRuntimeError(3251,"DAO: Form row addition source unavailable");
        const auto primary=db_.primaryIndex(source_);if(primary.isEmpty())throw VbaRuntimeError(3251,"DAO: Form row addition requires a proven primary key");
        const auto generated=generatedAccessColumns(db_,source_);
        for(int i=0;i<primary.count();++i){const auto name=primary.fieldName(i);(void)column(name);formKeyNames_.append(name);formKeyFields_.append(quote(name));}
        QSet<QString> fixedKeys;QMap<int,QVariant> fixed;
        for(auto it=fixedFields.cbegin();it!=fixedFields.cend();++it) {
            const auto key=it.key().toCaseFolded();const int at=column(it.key());
            if(fixedKeys.contains(key)||generated.contains(key)||it.value().isNull())throw VbaRuntimeError(3251,"DAO: Linked new-row key is unavailable");
            fixedKeys.insert(key);fixed.insert(at,it.value());
        }
        for(const auto& name:columns){const auto key=name.toCaseFolded();if(!fixedKeys.contains(key)&&!generated.contains(key)&&(!binaryFieldType(data_->types.value(key))||(!formKeyNames_.contains(name,Qt::CaseInsensitive)&&formOwnBinaryField(name))))formWritableFields_.insert(key);}
        formMembershipPredicate_=membershipPredicate;
        member("AddNew",{});
        for(auto it=fixed.cbegin();it!=fixed.cend();++it){pending_[it.key()]=it.value();changed_.insert(it.key());}
    }
    // Only own native LongBinary fields may be written through this form
    // buffer. Imported OLE/attachment storage is not inferred from BLOB.
    bool formOwnBinaryField(const QString& name) const {
        for(const auto& field:readTableSchemaColumns(db_,source_))
            if(field.name.compare(name,Qt::CaseInsensitive)==0)
                return field.nativeAttributes.has_value()&&field.sourceType==11&&field.type=="BLOB";
        return false;
    }
    bool formFieldWritable(const QString& name) const {
        return !closed_&&((formRow_&&mode_==Mode::Edit)||(formAdding_&&mode_==Mode::Add))&&formWritableFields_.contains(name.toCaseFolded());
    }
    DaoFormAddedRow updateScopedFormRow(const QVector<QVariant>& previousIds={},const std::function<void(bool)>& verifyLinkedRows={}) {
        checkTransaction();const bool adding=formAdding_&&mode_==Mode::Add;
        if((!adding&&(!formRow_||mode_!=Mode::Edit)) || data_->cursors.size()!=1)throw VbaRuntimeError(3251,"DAO: No direct form row edit");
        QVariantList expectedKey=formKeyValues_;
        if(adding)for(const auto& key:formKeyNames_){const auto value=pending_.value(column(key));if(value.isNull())throw VbaRuntimeError(3314,"DAO: New form row requires its complete primary key");expectedKey.append(value);}
        // Do not publish a form snapshot from an inner savepoint that a
        // caller can roll back later. Outer transaction reconciliation is
        // a separate scope; refuse before changing either data or draft.
        if(!sqlite3_get_autocommit(data_->workspace->connection))throw VbaRuntimeError(3251,"DAO: Direct form row Update requires no enclosing transaction");
        const auto original=*data_;const auto pending=pending_;const auto observation=editObservation_;
        const auto changed=changed_,chunks=chunkFields_;const auto position=position_;const auto last=lastModified_;
        const auto deleted=deleted_;const auto empty=emptyBoundary_;const auto noMatch=noMatch_;const auto previousWhere=queryWhere_;const auto previousMode=mode_;
        QSqlQuery control(db_);const auto point="la_form_dao_edit_"+QUuid::createUuid().toString(QUuid::Id128);
        if(!control.exec("SAVEPOINT "+point))queryFailure(control);bool committed=false;
        const auto rollback=qScopeGuard([&]{
            if(!committed){control.exec("ROLLBACK TO "+point);control.exec("RELEASE "+point);
                *data_=original;pending_=pending;editObservation_=observation;changed_=changed;chunkFields_=chunks;position_=position;
                lastModified_=last;deleted_=deleted;emptyBoundary_=empty;noMatch_=noMatch;mode_=previousMode;queryWhere_=previousWhere;}
        });
        if(verifyLinkedRows)verifyLinkedRows(false);
        update();
        if(data_->rows.size()!=1 || data_->ids.size()!=1 || (!adding&&data_->ids.first().toLongLong()!=*formRow_) || data_->columns!=original.columns)
            throw VbaRuntimeError(3197,"DAO: Form row identity or projection changed during Update");
        const auto id=data_->ids.first().toLongLong();
        if(adding&&std::any_of(previousIds.cbegin(),previousIds.cend(),[&](const QVariant& old){return old.toLongLong()==id;}))
            throw VbaRuntimeError(3197,"DAO: New form row reused a cached record identity; Requery required");
        QVariantList keyBindings;const auto keyPredicate=observedRecordPredicate(formKeyFields_,expectedKey,keyBindings);
        QSqlQuery proof(db_);if(!proof.prepare("SELECT 1 FROM main."+quote(source_)+" WHERE "+data_->rowIdentity+"=?"+keyPredicate))queryFailure(proof);
        proof.addBindValue(id);for(const auto& value:keyBindings)proof.addBindValue(value);if(!proof.exec())queryFailure(proof);
        if(!proof.next())throw VbaRuntimeError(3197,"DAO: Form row key changed during Update");proof.finish();
        if(!formMembershipPredicate_.isEmpty()||!formStableSortFields_.isEmpty()) {
            SqliteExecutionBudget budget(db_);QVariantList orderBindings;
            const auto stable=formStableSortFields_.isEmpty()?QString{}:observedRecordPredicate(formStableSortFields_,formStableSortValues_,orderBindings);
            const auto membership=formMembershipPredicate_.isEmpty()?QString{}:" AND ("+formMembershipPredicate_+")";
            if(!proof.prepare("SELECT 1 FROM main."+quote(source_)+" WHERE "+data_->rowIdentity+"=?"+stable+membership))queryFailure(proof);
            proof.addBindValue(id);for(const auto& binding:orderBindings)proof.addBindValue(binding);
            if(!proof.exec())queryFailure(proof);
            if(!proof.next())throw VbaRuntimeError(3251,"DAO: Form query membership or sort key changed; Update rolled back");
            proof.finish();
        }
        // The parent form may have independently observed linked rowsets.
        // Perform that bounded SQL-only proof inside the same savepoint,
        // before publishing the master update or allowing a trigger's
        // changes to invalidate those children.
        if(verifyLinkedRows)verifyLinkedRows(true);
        DaoFormAddedRow result{id,data_->rows.first()};if(!control.exec("RELEASE "+point))queryFailure(control);committed=true;return result;
    }
    void deleteScopedFormRow(const QVector<QVariant>& loadedIds,const QVector<QVariantList>& loadedRows,const QString& masterPredicate={},const std::function<void(bool)>& verifyLinkedRows={}) {
        checkTransaction();if(!formRow_||mode_!=Mode::Browse||data_->cursors.size()!=1)throw VbaRuntimeError(3251,"DAO: No direct form row deletion source");
        if(loadedIds.size()!=loadedRows.size()||loadedIds.isEmpty()||loadedIds.size()>10000)throw VbaRuntimeError(3251,"DAO: Form deletion membership unavailable");
        QSet<qlonglong> seen;for(const auto& item:loadedIds){bool valid=false;const auto id=item.toLongLong(&valid);if(!valid||seen.contains(id))throw VbaRuntimeError(3251,"DAO: Form deletion requires unique loaded identities");seen.insert(id);}
        if(!seen.contains(*formRow_))throw VbaRuntimeError(3251,"DAO: Form deletion row was not loaded");
        if(!sqlite3_get_autocommit(data_->workspace->connection))throw VbaRuntimeError(3251,"DAO: Direct form row Delete requires no enclosing transaction");
        QSqlQuery control(db_);const auto point="la_form_dao_delete_"+QUuid::createUuid().toString(QUuid::Id128);
        if(!control.exec("SAVEPOINT "+point))queryFailure(control);bool committed=false;
        const auto rollback=qScopeGuard([&]{if(!committed){control.exec("ROLLBACK TO "+point);control.exec("RELEASE "+point);}});
        if(verifyLinkedRows)verifyLinkedRows(false);
        member("Delete",{});
        if(!data_->rows.isEmpty()||!data_->ids.isEmpty())throw VbaRuntimeError(3197,"DAO: Form rowid replaced during Delete");
        QVariantList keyBindings;const auto keyPredicate=observedRecordPredicate(formKeyFields_,formKeyValues_,keyBindings);
        QSqlQuery proof(db_);if(!proof.prepare("SELECT 1 FROM main."+quote(source_)+" WHERE 1"+keyPredicate))queryFailure(proof);
        for(const auto& value:keyBindings)proof.addBindValue(value);if(!proof.exec())queryFailure(proof);
        if(proof.next())throw VbaRuntimeError(3197,"DAO: Form row primary key replaced during Delete");
        if(proof.lastError().isValid())queryFailure(proof);proof.finish();
        // Direct change counts do not include cascades or trigger effects.
        // This form adapter removes one member only: prove that every
        // other loaded row still has its original exact physical/key tuple
        // before publishing, otherwise roll back the whole deletion.
        {
        SqliteExecutionBudget budget(db_);
        if(!masterPredicate.isEmpty()) {
            if(!proof.exec("SELECT 1 WHERE "+masterPredicate))queryFailure(proof);
            if(!proof.next())throw VbaRuntimeError(3251,"DAO: Linked master unavailable after Delete; rolled back");
            proof.finish();
        }
        const auto membership=formMembershipPredicate_.isEmpty()?QString{}:" AND ("+formMembershipPredicate_+")";
        for(qsizetype i=0;i<loadedIds.size();++i) {
            const auto id=loadedIds[i].toLongLong();if(id==*formRow_)continue;
            const auto& row=loadedRows[i];if(row.size()!=data_->columns.size())throw VbaRuntimeError(3251,"DAO: Form loaded projection unavailable");
            QVariantList keys,bindings;for(const auto& name:formKeyNames_){const auto value=row.value(column(name));if(value.isNull())throw VbaRuntimeError(3251,"DAO: Form loaded primary key unavailable");keys.append(value);}
            const auto predicate=observedRecordPredicate(formKeyFields_,keys,bindings);
            if(!proof.prepare("SELECT 1 FROM main."+quote(source_)+" WHERE "+data_->rowIdentity+"=?"+predicate+membership))queryFailure(proof);
            proof.addBindValue(id);for(const auto& value:bindings)proof.addBindValue(value);if(!proof.exec())queryFailure(proof);
            if(!proof.next()){if(proof.lastError().isValid())queryFailure(proof);throw VbaRuntimeError(3197,"DAO: Another loaded form row was deleted or rekeyed; Delete rolled back");}
            proof.finish();
        }
        }
        if(verifyLinkedRows)verifyLinkedRows(true);
        if(!control.exec("RELEASE "+point))queryFailure(control);committed=true;
    }
    bool catalogOpen() const {return catalogued_&&!closed_;}
    bool catalogUsesTable(const QString& name) const {return catalogOpen()&&table_&&source_.compare(name,Qt::CaseInsensitive)==0;}
    const std::optional<QString>& catalogName() const {return openingName_;}
    VbaValue registerNativeCursor() {
        data_->workspace->check();
        if(!catalogued_) {
            auto& registry=data_->workspace->nativeRecordsets;
            std::erase_if(registry,[](const auto& weak){const auto row=weak.lock();return !row||!row->catalogOpen();});
            catalogued_=true;registry.emplace_back(shared_from_this());
        }
        return VbaValue::reference(shared_from_this());
    }
    void retainOpeningName(std::optional<QString> name) {openingName_=std::move(name);}
    void retainQueryDefinition(const QString& source) { queryDefinitionSource_=source; }
    ~Recordset() override { if (cloneCounted_) --data_->workspace->clones; data_->cursors.remove(this); }
    void checkPhysicalSource() const {
        if(!table_) return;
        if(authorSchemaVersion_&&*authorSchemaVersion_!=boundParameterSchemaVersion(db_))
            throw VbaRuntimeError(3420,"DAO: Checked query source schema changed; reopen the Recordset");
        QSqlQuery query(db_);query.prepare("SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE AND type IN ('table','view')");query.addBindValue(source_);
        if(!query.exec()) queryFailure(query);
        if(query.next()) throw VbaRuntimeError(3251,"DAO: Physical main table source is shadowed by TEMP");query.finish();
        query.prepare("SELECT 1 FROM main.sqlite_schema WHERE name=? COLLATE NOCASE AND type='table'");query.addBindValue(source_);
        if(!query.exec()) queryFailure(query);
        if(!query.next()) throw VbaRuntimeError(3420,"DAO: Physical main table source is unavailable");
    }
    void checkTableGeneration() const {
        data_->workspace->check();
        if(tableGeneration_ && *tableGeneration_!=data_->workspace->tableGenerations.value(source_.toCaseFolded()))
            throw VbaRuntimeError(3420,"DAO: Physical table identity was replaced");
    }
    void checkTransaction() const {
        checkTableGeneration();
        if (data_->rollbackRevision!=data_->workspace->rollbackRevision) throw VbaRuntimeError(3420,"DAO: Recordset requires Requery after Rollback");
        if(table_ && data_->fieldRevision!=data_->workspace->tableFieldRevisions.value(source_.toCaseFolded())) throw VbaRuntimeError(3420,"DAO: Recordset requires Requery after field schema changes");
    }
    void refreshSnapshot(const QStringList& columns,const QMap<QString,QString>& types,
                         const QVector<QVariantList>& rows,const QVector<QVariant>& ids,
                         const QMap<qlonglong,qlonglong>& identityChanges) {
        data_->workspace->check();
        if (!frozen_ || columns!=data_->columns || ids.size()!=rows.size() || data_->ids.size()!=data_->rows.size())
            throw VbaRuntimeError(3251,"DAO: Incompatible form snapshot refresh");
        QSet<qlonglong> changedTargets;
        for(auto it=identityChanges.cbegin();it!=identityChanges.cend();++it) {
            if(!data_->ids.contains(QVariant::fromValue(it.key())) || changedTargets.contains(it.value())
                || (it.key()!=it.value() && data_->ids.contains(QVariant::fromValue(it.value())) && !identityChanges.contains(it.value())))
                throw VbaRuntimeError(3251,"DAO: Ambiguous form snapshot identity change");
            changedTargets.insert(it.value());
        }
        const auto refreshedId=[&](const QVariant& id) {
            const auto found=identityChanges.constFind(id.toLongLong());
            return found==identityChanges.cend() ? id : QVariant::fromValue(found.value());
        };
        if (data_->rollbackRevision!=data_->workspace->rollbackRevision) { data_->family=QUuid::createUuid().toRfc4122(); data_->rollbackRevision=data_->workspace->rollbackRevision; }
        QMap<qlonglong,quint64> tokens;
        QMap<Recordset*,QVariant> positions;
        for (qsizetype i=0;i<data_->ids.size();++i) tokens.insert(refreshedId(data_->ids[i]).toLongLong(),data_->bookmarks[i]);
        for (auto* cursor:data_->cursors)
            if (cursor->position_>=0 && cursor->position_<data_->ids.size()) positions.insert(cursor,refreshedId(data_->ids[cursor->position_]));
        QVector<quint64> bookmarks;
        for (const auto& id:ids) {
            const auto previous=tokens.value(id.toLongLong());
            bookmarks.append(previous ? previous : data_->nextBookmark++);
        }
        data_->types=types; data_->rows=rows; data_->ids=ids; data_->bookmarks=std::move(bookmarks);
        ++data_->revision;
        for (auto* cursor:data_->cursors) {
            if (positions.contains(cursor)) cursor->position_=data_->ids.indexOf(positions.value(cursor));
            else if (cursor->position_>=0) cursor->position_=data_->rows.size();
        }
    }
    VbaValue bookmarkAt(qsizetype position) const {
        checkTransaction();
        if(recordsetType_==8)throw VbaRuntimeError(3251,"DAO: Forward-only Recordset does not support bookmarks");
        if (closed_ || position<0 || position>=data_->rows.size()) throw VbaRuntimeError(3021,"DAO: No current record");
        std::vector<unsigned char> bytes(data_->family.begin(),data_->family.end());
        const auto id=data_->bookmarks[position];
        for (int shift=56;shift>=0;shift-=8) bytes.push_back(static_cast<unsigned char>(id>>shift));
        return VbaValue::byteArray(std::move(bytes));
    }
    qsizetype bookmarkPosition(const VbaValue& value) const {
        checkTransaction();
        if(recordsetType_==8)throw VbaRuntimeError(3251,"DAO: Forward-only Recordset does not support bookmarks");
        if (value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Invalid Null bookmark");
        if (value.kind!=VbaValue::Kind::ByteArray) throw VbaRuntimeError(13,"DAO: Bookmark requires a byte array");
        if (value.bytes.size()!=24 || !std::equal(data_->family.begin(),data_->family.end(),value.bytes.begin(),
                [](char a,unsigned char b) { return static_cast<unsigned char>(a)==b; }))
            throw VbaRuntimeError(3159,"DAO: Invalid bookmark");
        quint64 id=0; for (std::size_t i=16;i<24;++i) id=(id<<8)|value.bytes[i];
        const auto position=data_->bookmarks.indexOf(id);
        if (position<0) throw VbaRuntimeError(3159,"DAO: Invalid bookmark");
        return position;
    }
    VbaValue defaultMember(const std::vector<VbaValue>& args,bool reference) override {
        if (args.size()!=1) throw VbaRuntimeError(450,"DAO: Recordset default field requires one index");
        const auto field=member("Fields",args); return reference ? field : field.object->member("Value",{});
    }
    void assignDefaultMember(const std::vector<VbaValue>& args,const VbaValue& value) override { assignIndexedMember("Fields",args,value); }
    void assignIndexedMember(std::string_view name,const std::vector<VbaValue>& args,const VbaValue& value) override {
        if(lower(name)!="fields") throw VbaRuntimeError(438,"DAO: Indexed Recordset property unsupported");
        if(args.size()!=1) throw VbaRuntimeError(450,"DAO: Recordset field assignment requires one index");
        member("Fields",args).object->assign("Value",value);
    }
    VbaValue item(std::string_view name) override { return value(text(name)); }
    VbaValue objectItem(std::string_view name) override { return member("Fields",{VbaValue::string(std::string(name))}); }
    void assignItem(std::string_view name,const VbaValue& value) override { set(text(name),value); }
    QStringList fieldNames() const { checkTransaction(); if (closed_) throw VbaRuntimeError(3420,"DAO: Recordset is closed"); return data_->columns; }
    VbaValue member(std::string_view name, const std::vector<VbaValue>& args) override {
        if (closed_) throw VbaRuntimeError(3420,"DAO: Recordset is closed");
        const auto key = lower(name);
        if(key=="restartable") {
            if(!args.empty()) throw VbaRuntimeError(450,"DAO: Restartable takes no arguments");
            checkTableGeneration();
            return VbaValue::logical(!frozen_ && recordsetType_ && (*recordsetType_==2 || *recordsetType_==4));
        }
        if (key!="close" && key!="requery") checkTransaction();
        if(recordsetType_==8) {
            // Access forward-only mode is a single pass, not an editable or
            // scrollable snapshot. Never expose the backing vector as one.
            if(key=="movefirst"||key=="movelast"||key=="moveprevious"||key=="bookmark"||
               key=="absoluteposition"||key=="findfirst"||key=="findlast"||key=="findnext"||
               key=="findprevious"||key=="clone"||key=="requery"||key=="copyquerydef")
                throw VbaRuntimeError(3251,"DAO: Operation unavailable for native forward-only Recordset");
            if(key=="movenext" && (data_->rows.isEmpty()||position_>=data_->rows.size()))
                throw VbaRuntimeError(3021,"DAO: No current record");
        }
        if((key=="edit" || key=="addnew" || key=="update" || key=="delete") && !connectionUpdatable(db_)) throw VbaRuntimeError(3027,"DAO: Database or object is read-only");
        if(key=="name") {if(!args.empty()) throw VbaRuntimeError(450,"DAO: Name takes no arguments");if(!openingName_) throw VbaRuntimeError(3251,"DAO: Recordset opening name is not proven");return VbaValue::string(openingName_->toStdString());}
        if (key=="transactions" && args.empty()) return VbaValue::logical(true);
        if(key=="index") {if(!args.empty()) throw VbaRuntimeError(450,"DAO: Index property takes no arguments");if(!table_ || recordsetType_!=1) throw VbaRuntimeError(3251,"DAO: Index requires a table-type Recordset");if(!indexName_.isEmpty() && (!data_->selectedIndex || checkedRecordsetIndex(db_,source_,indexName_)!=*data_->selectedIndex)) throw VbaRuntimeError(3251,"DAO: Index changed; Requery is required");return VbaValue::string(indexName_.toStdString());}
        if(strictReadOnly_ && (key=="edit"||key=="addnew"||key=="update"||key=="delete"||key=="cancelupdate"))
            throw VbaRuntimeError(3027,"DAO: Recordset explicitly opened read-only");
        if(key=="seek") {seek(args);return {};}
        if(key=="getrows") {
            if(!data_->attachmentOrigins.isEmpty()) throw VbaRuntimeError(3251,"DAO: GetRows cannot expose attachment storage keys as scalar cells");
            if(args.size()>1) throw VbaRuntimeError(450,"DAO: GetRows accepts one row count");
            if(args.empty() || args[0].kind==VbaValue::Kind::Missing) throw VbaRuntimeError(3251,"DAO: GetRows currently requires explicit positive NumRows");
            const auto requested=static_cast<qsizetype>(coerceVbaModuleValue(scalarVbaValue(args[0]),"long").number);
            if(requested<=0) throw VbaRuntimeError(3251,"DAO: GetRows currently requires positive NumRows");
            if(mode_!=Mode::Browse) throw VbaRuntimeError(3219,"DAO: Pending edit");
            current();
            const auto count=std::min(requested,data_->rows.size()-position_); const auto fields=data_->columns.size();
            if(fields<=0 || count>1000000/fields) throw VbaRuntimeError(3251,"DAO: GetRows exceeds the supported cell limit");
            std::vector<VbaValue> cells; cells.reserve(static_cast<std::size_t>(count*fields));
            for(qsizetype row=position_;row<position_+count;++row) for(qsizetype field=0;field<fields;++field) {
                const auto raw=data_->rows[row][field];
                if(!raw.isNull() && raw.metaType().id()==QMetaType::QByteArray && data_->types.value(data_->columns[field].toCaseFolded())!="DECIMAL_EXACT") {
                    const auto bytes=raw.toByteArray(); cells.push_back(VbaValue::byteArray(std::vector<unsigned char>(bytes.begin(),bytes.end())));
                } else cells.push_back(qtFieldValue(raw,data_->types.value(data_->columns[field].toCaseFolded())));
            }
            auto result=makeVbaArrayWithBounds(std::move(cells),{{0,static_cast<int>(fields-1)},{0,static_cast<int>(count-1)}});
            position_+=count;populateThrough(position_); noMatch_=false; return result;
        }
        if (key=="findfirst" || key=="findlast" || key=="findnext" || key=="findprevious") {
            if (args.size()!=1) throw VbaRuntimeError(450,"DAO: Find requires one criterion");
            if (args[0].kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Invalid Null criterion");
            find(key,text(args[0].asText())); return {};
        }
        if (key=="move") {
            if (args.empty() || args.size()>2 || args[0].kind==VbaValue::Kind::Missing) throw VbaRuntimeError(450,"DAO: Move requires Rows and optional StartBookmark");
            const bool hasStart=args.size()==2 && args[1].kind!=VbaValue::Kind::Missing;
            const auto pendingMode=mode_;const auto revision=data_->revision;
            if (args[0].kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Invalid Null movement");
            const auto distance=sqlFieldValue(args[0],"INTEGER4").toLongLong();
            if(recordsetType_==8 && (distance<=0 || hasStart))
                throw VbaRuntimeError(3251,"DAO: Forward-only Move requires positive Rows without Start");
            const auto origin=hasStart ? bookmarkPosition(args[1]) : position_;
            checkTransaction();if(closed_) throw VbaRuntimeError(3420,"DAO: Recordset closed during movement evaluation");
            if(mode_!=pendingMode || data_->revision!=revision) throw VbaRuntimeError(3219,"DAO: Recordset changed during movement evaluation");
            const bool fromDeleted=deleted_.has_value() && !hasStart;
            if(!fromDeleted && (data_->rows.empty() || (origin<0 && distance<=0) || (origin>=data_->rows.size() && distance>=0)))
                throw VbaRuntimeError(3021,"DAO: No current record");
            if(fromDeleted && distance==0) throw VbaRuntimeError(3021,"DAO: Deleted position has no current record");
            const auto destination=static_cast<qlonglong>(origin)+distance-(fromDeleted && distance>0 ? 1 : 0);
            // Jet's bare Move 0 during dynaset AddNew exposes a canceled row with Null fields.
            const bool bareDynasetAddMove=recordsetType_==2 && mode_==Mode::Add && !hasStart && distance==0;
            const auto target=static_cast<qsizetype>(std::clamp<qlonglong>(destination,-1,data_->rows.size()));
            if(distance==0 && !bareDynasetAddMove) refreshMoveZero(target);
            navigate(target,
                     bareDynasetAddMove ? SamePosition::Reject : SamePosition::Discard,
                     distance>0 ? 1 : distance<0 ? -1 : 0);
            noMatch_=false;
            return {};
        }
        if(key=="filter" || key=="sort") {
            if(!args.empty()) throw VbaRuntimeError(450,"DAO: Filter/Sort properties take no arguments");
            checkDerivedSource();
            return VbaValue::string((key=="filter" ? filter_ : sort_).toStdString());
        }
        if(key=="openrecordset") {
            if(args.size()>1) throw VbaRuntimeError(450,"DAO: Derived OpenRecordset accepts only Type");
            checkDerivedSource();
            if(args.empty() || args[0].kind==VbaValue::Kind::Missing) throw VbaRuntimeError(3251,"DAO: Derived OpenRecordset requires explicit dbOpenSnapshot");
            if(nativeRecordsetMode(args,0)!=4) throw VbaRuntimeError(3251,"DAO: Derived editable cursor identity is not implemented");
            if(mode_!=Mode::Browse) throw VbaRuntimeError(3219,"DAO: Pending edit");
            const auto base=exactReadParameters_?checkedBoundParameterReadPlan(db_,queryPlan_,*exactReadParameters_):queryPlan_;
            const auto filtered=filterAccessQueryPlan(db_,base,filter_);
            const auto sorted=sortAccessQueryPlan(db_,filtered,sort_);
            auto derived=std::make_shared<Recordset>(db_,sorted.sql,true,exactReadParameters_?QMap<QString,QVariant>{}:bindings_,sorted,4);
            derived->retainOpeningName(std::nullopt);return derived->registerNativeCursor();
        }
        if (key=="copyquerydef") {
            if(!args.empty()) throw VbaRuntimeError(450,"DAO: CopyQueryDef takes no arguments");
            if(queryDefinitionSource_.isNull()) throw VbaRuntimeError(3251,"DAO: CopyQueryDef requires a cursor opened by a QueryDef");
            if(!queryPlan_.parameters.isEmpty()) throw VbaRuntimeError(3251,"DAO: CopyQueryDef parameter copying is not yet validated");
            return copyRecordsetQueryDefinition(db_,queryDefinitionSource_);
        }
        if (key=="clone") {
            if (!data_->workspace->savepoints.isEmpty()) throw VbaRuntimeError(3251,"DAO: Clone inside transaction unsupported");
            if (!args.empty()) throw VbaRuntimeError(450,"DAO: Clone takes no arguments");
            if (mode_!=Mode::Browse) throw VbaRuntimeError(3219,"DAO: Pending edit");
            auto clone=std::shared_ptr<Recordset>(new Recordset(*this,CloneTag{}));
            return catalogued_ ? clone->registerNativeCursor() : VbaValue::reference(clone);
        }
        if (key == "fields") {
            if (args.empty() || (args.size()==1 && args[0].kind==VbaValue::Kind::Missing)) {
                auto collection=fields_.lock();
                if(!collection) { collection=fieldCollection(shared_from_this()).object; fields_=collection; }
                return VbaValue::reference(collection);
            }
            if(args.size()!=1) throw VbaRuntimeError(450,"DAO: Fields requires one field name/index");
            const auto value=scalarVbaValue(args[0]);
            if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Invalid Null field index");
            int position=-1;
            if(value.kind==VbaValue::Kind::Text) {
                const auto requested=text(value.asText());
                for(int i=0;i<data_->columns.size();++i) if(data_->columns[i].compare(requested,Qt::CaseInsensitive)==0) {
                    if(position>=0) throw VbaRuntimeError(3251,"DAO: Ambiguous field name"); position=i;
                }
            } else {
                const auto index=coerceVbaModuleValue(value,"long").number;
                if(index>=0 && index<data_->columns.size()) position=static_cast<int>(index);
            }
            if(position<0) throw VbaRuntimeError(3265,"DAO: Field index/name not found");
            const auto canonical=data_->columns[position];
            int matches=0; for(const auto& name:data_->columns) if(name.compare(canonical,Qt::CaseInsensitive)==0) ++matches;
            if(matches!=1) throw VbaRuntimeError(3251,"DAO: Duplicate result fields require unambiguous labels");
            auto& cached=fieldObjects_[canonical.toCaseFolded()];
            auto field=cached.lock();
            if(!field) { field=std::make_shared<Field>(shared_from_this(),canonical); cached=field; }
            return VbaValue::reference(field);
        }
        if(key=="type") {
            if(!args.empty()) throw VbaRuntimeError(450,"DAO: Recordset.Type takes no arguments");
            const auto reported=recordsetType_?recordsetType_:frozenReportedType_;
            if(!reported) throw VbaRuntimeError(3251,"DAO: Frozen form cursor has no proven Recordset.Type");
            return VbaValue::integer(static_cast<std::int16_t>(*reported));
        }
        if(key=="requery"&&!args.empty()) {
            if(args.size()!=1)throw VbaRuntimeError(450,"DAO: Requery accepts one optional QueryDef");
            if(args[0].kind!=VbaValue::Kind::Missing){requeryWithDefinition(args[0]);return {};}
        }
        require(args.empty()||(key=="requery"&&args.size()==1&&args[0].kind==VbaValue::Kind::Missing), "DAO: Unexpected Recordset arguments");
        if(key=="validationrule" || key=="validationtext") {
            if(frozen_ || queryBased_ || !table_ || recordsetType_!=1)throw VbaRuntimeError(3251,"DAO: Record validation metadata requires a physical table-type Recordset");
            checkPhysicalSource();return nativeRecordValidationProperty(db_,source_,key=="validationtext");
        }
        if (key=="bookmark") {current();return bookmarkAt(position_);}
        if (key=="lastmodified") {
            if(readOnly_) throw VbaRuntimeError(3251,"DAO: LastModified requires an editable recordset");
            if(!lastModified_) throw VbaRuntimeError(3021,"DAO: No record modified by this cursor");
            (void)bookmarkPosition(*lastModified_); return *lastModified_;
        }
        if (key=="bookmarkable") return VbaValue::logical(recordsetType_!=8);
        if (key=="updatable") return VbaValue::logical(!readOnly_ && connectionUpdatable(db_));
        if (key=="lockedits") {
            if(frozen_ || (recordsetType_!=1 && recordsetType_!=2))throw VbaRuntimeError(3251,"DAO: LockEdits requires a native table or dynaset");
            return VbaValue::logical(false); // Native mutation checks are optimistic, not Jet page locks.
        }
        if (key=="editmode") return VbaValue::integer(mode_==Mode::Browse ? 0 : mode_==Mode::Edit ? 1 : 2);
        if (key=="nomatch") return VbaValue::logical(noMatch_);
        if (key == "eof") return VbaValue::logical(!deleted_ && (data_->rows.empty() ? emptyBoundary_>=0 : position_>=data_->rows.size()));
        if (key == "bof") return VbaValue::logical(!deleted_ && (data_->rows.empty() ? emptyBoundary_<=0 : position_<0));
        if (key == "recordcount") return longCount(recordsetType_==8
            ? std::clamp<qsizetype>(position_+1,0,data_->rows.size())
            : tracksPopulation() ? data_->populatedBookmarks.size() : data_->rows.size());
        if (key=="absoluteposition") return longCount(deleted_ || position_<0 || position_>=data_->rows.size() ? -1 : position_);
        if(key=="percentposition") {
            if(!recordsetType_ || (*recordsetType_!=1 && *recordsetType_!=2 && *recordsetType_!=4))throw VbaRuntimeError(3251,"DAO: PercentPosition requires a populated native table, dynaset or snapshot");
            current();return VbaValue::single(static_cast<float>(100.0*position_/data_->rows.size()));
        }
        if (key == "movefirst" || key == "movelast" || key == "movenext" || key == "moveprevious") {
            auto target=position_;
            if (key == "movefirst") target=0;
            if (key == "movelast") target=data_->rows.empty() ? 0 : data_->rows.size()-1;
            if (key == "movenext") {if(!deleted_) {require(position_<data_->rows.size(),"DAO: Already at EOF");++target;}}
            if (key == "moveprevious") {if(!deleted_) require(position_>=0 && !data_->rows.empty(),"DAO: Already at BOF");--target;}
            navigate(target,SamePosition::Discard,key=="movenext" ? 1 : key=="moveprevious" ? -1 : 0);
            noMatch_=false;
            return {};
        }
        if (key == "edit" || key == "addnew") {
            checkPhysicalSource();
            if(key=="addnew" && queryBased_ && !queryWhere_.isEmpty()) throw VbaRuntimeError(3251,"DAO: Filtered query AddNew membership is not yet validated");
            if(key=="addnew" && queryBased_) for(const auto& generated:generatedAccessColumns(db_,source_))
                if(!queryProjection_.contains(generated,Qt::CaseInsensitive)) throw VbaRuntimeError(3251,"DAO: AddNew requires projected generator fields for checked reservation");
            require(!readOnly_, "DAO: Recordset is read-only");
            require(mode_ == Mode::Browse, "DAO: Edit already in progress");
            changed_.clear();chunkFields_.clear();editObservation_.reset();
            if (key == "edit") {
                current();pending_=data_->rows[position_];
                editObservation_=EditObservation{data_->ids[position_],data_->bookmarks[position_],pending_};
                mode_=Mode::Edit;
            }
            else {
                pending_=QVariantList(data_->columns.size());
                for(int i=0;i<data_->columns.size();++i) {
                    const auto key=data_->columns[i].toCaseFolded();
                    if(data_->literalDefaults.contains(key)) pending_[i]=data_->literalDefaults.value(key);
                }
                QStringList expressions,names;for(auto it=data_->defaultExpressions.cbegin();it!=data_->defaultExpressions.cend();++it) if(data_->daoTypes.value(it.key())==8) if(const auto expression=nativeDateDefaultSql(it.value())) {names.append(it.key());expressions.append(*expression);}
                if(!expressions.isEmpty()) {installJetSqlFunctions(db_);QSqlQuery defaults(db_);if(!defaults.exec("SELECT "+expressions.join(',')) || !defaults.next()) queryFailure(defaults);for(int i=0;i<names.size();++i) {const auto index=column(names[i]);pending_[index]=defaults.value(i);changed_.insert(index);}}
                const auto generators=generatedAccessColumns(db_,source_);
                for(int i=0;i<data_->columns.size();++i) if(generators.contains(physicalField(data_->columns[i]).toCaseFolded())) {
                    const auto reservation=reserveAccessCounter(db_,source_,physicalField(data_->columns[i]));
                    pending_[i]=reservation.value;changed_.insert(i);
                    if(!data_->workspace->savepoints.isEmpty()) {
                        const auto key=reservation.table+QChar(0)+reservation.column;
                        auto& retained=data_->workspace->counterReservations[key];
                        if(reservation.jetLong || retained.table.isEmpty() || reservation.value>retained.value) retained=reservation;
                    }
                }
                mode_=Mode::Add;
            }
            return {};
        }
        if (key == "cancelupdate") { pending_.clear(); editObservation_.reset(); changed_.clear(); chunkFields_.clear(); mode_ = Mode::Browse; return {}; }
        if (key == "update") { update(); return {}; }
        if (key == "delete") {
            if(joinedProjection_)throw VbaRuntimeError(3251,"DAO: Joined record deletion target is not yet validated");
            checkPhysicalSource();
            require(!readOnly_ && mode_ == Mode::Browse, "DAO: Cannot delete this Recordset");
            current();
            const auto deletedId=data_->ids[position_];
            const QPair<QVariant,QVariant> neighbors{position_>0 ? data_->ids[position_-1] : QVariant{},position_+1<data_->ids.size() ? data_->ids[position_+1] : QVariant{}};
            std::vector<std::shared_ptr<Recordset>> affected;
            for(auto* cursor:data_->cursors) if(!cursor->closed_ && !cursor->deleted_ && cursor->position_>=0 && cursor->position_<data_->ids.size() && data_->ids[cursor->position_]==deletedId)
                if(auto lease=cursor->weak_from_this().lock()) affected.push_back(std::move(lease));
            QSqlQuery query(db_);
            QVariantList originalValues;const auto observed=optimisticPredicate(data_->rows[position_],originalValues);
            require(query.prepare("DELETE FROM main." + quote(source_) + " WHERE "+data_->rowIdentity+"=?"+queryPredicate()+observed), "DAO: Delete prepare failed");
            query.addBindValue(deletedId);for(const auto& value:originalValues)query.addBindValue(value);
            if(!query.exec()) {
                if(query.lastError().text().contains("foreign key constraint",Qt::CaseInsensitive))
                    throw VbaRuntimeError(3200,"DAO: Related records prevent deletion");
                queryFailure(query);
            }
            if(query.numRowsAffected()!=1)throw VbaRuntimeError(3197,"DAO: Record changed before Delete; Requery required");
            for(const auto& cursor:affected) {cursor->deleted_=neighbors;cursor->emptyBoundary_=0;}
            reload(false);
            return {};
        }
        if (key == "requery") {
            checkTableGeneration();
            if (data_->rollbackRevision!=data_->workspace->rollbackRevision || (table_ && data_->fieldRevision!=data_->workspace->tableFieldRevisions.value(source_.toCaseFolded()))) { mode_=Mode::Browse; pending_.clear(); editObservation_.reset(); changed_.clear(); chunkFields_.clear(); }
            require(mode_ == Mode::Browse, "DAO: Pending edit");
            reload(); return {};
        }
        if (key == "close") { if (cloneCounted_) { --data_->workspace->clones; cloneCounted_=false; } closed_ = true; data_->cursors.remove(this); pending_.clear(); editObservation_.reset(); changed_.clear(); chunkFields_.clear(); return {}; }
        return value(text(name)); // implicit default Fields(name).Value
    }
    void assign(std::string_view name, const VbaValue& value) override {
        if(lower(name)=="filter" || lower(name)=="sort") {
            if(closed_) throw VbaRuntimeError(3420,"DAO: Recordset is closed");
            checkTransaction(); checkDerivedSource();
            const auto scalar=scalarVbaValue(value);
            if(closed_) throw VbaRuntimeError(3420,"DAO: Recordset closed during property evaluation");
            checkTransaction();
            if(scalar.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null Filter/Sort");
            const auto next=text(coerceVbaModuleValue(scalar,"string").asText());
            (lower(name)=="filter" ? filter_ : sort_)=next;return;
        }

        if(lower(name)=="index") {
            if(closed_) throw VbaRuntimeError(3420,"DAO: Recordset is closed");checkTransaction();if(!table_ || recordsetType_!=1) throw VbaRuntimeError(3251,"DAO: Index requires a table-type Recordset");if(mode_!=Mode::Browse) throw VbaRuntimeError(3219,"DAO: Pending edit");const auto revision=data_->revision;const auto scalar=scalarVbaValue(value);checkTransaction();if(closed_) throw VbaRuntimeError(3420,"DAO: Recordset closed during index evaluation");if(mode_!=Mode::Browse || revision!=data_->revision) throw VbaRuntimeError(3219,"DAO: Recordset changed during index evaluation");if(scalar.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null index name");
            const auto requested=text(scalar.asText());std::optional<NativeRecordsetIndex> next;if(!requested.isEmpty()) next=checkedRecordsetIndex(db_,source_,requested);const auto name=next ? next->name : QString{};if(name==indexName_ && next==data_->selectedIndex) return;if(data_->cursors.size()!=1) throw VbaRuntimeError(3251,"DAO: Change Index before creating clones or after closing them");const auto old=indexName_;const auto id=position_>=0 && position_<data_->ids.size() ? data_->ids[position_] : QVariant{};indexName_=name;try {reload(false);if(!id.isNull()) position_=data_->ids.indexOf(id);}catch(...) {indexName_=old;throw;}return;
        }
        if(lower(name)=="validationrule" || lower(name)=="validationtext") {
            (void)member(name,{});throw VbaRuntimeError(383,"DAO: Recordset validation properties are read-only");
        }
        if(lower(name)=="name") {if(closed_) throw VbaRuntimeError(3420,"DAO: Recordset is closed");checkTransaction();throw VbaRuntimeError(383,"DAO: Recordset.Name is read-only");}
        if(lower(name)=="restartable") {
            if(closed_) throw VbaRuntimeError(3420,"DAO: Recordset is closed");
            checkTableGeneration();throw VbaRuntimeError(383,"DAO: Restartable is read-only");
        }
        if(lower(name)=="type") {
            if(closed_) throw VbaRuntimeError(3420,"DAO: Recordset is closed");
            checkTransaction();
            throw VbaRuntimeError(383,"DAO: Recordset.Type is read-only");
        }
        if(lower(name)=="lockedits") {
            if(closed_)throw VbaRuntimeError(3420,"DAO: Recordset is closed");checkTransaction();
            if(frozen_ || (recordsetType_!=1 && recordsetType_!=2))throw VbaRuntimeError(3251,"DAO: LockEdits requires a native table or dynaset");
            const auto scalar=scalarVbaValue(value);checkTransaction();if(closed_)throw VbaRuntimeError(3420,"DAO: Recordset closed during LockEdits evaluation");
            if(mode_!=Mode::Browse)throw VbaRuntimeError(3219,"DAO: Pending edit");
            if(coerceVbaModuleValue(scalar,"boolean").truthy())throw VbaRuntimeError(3251,"DAO: Jet pessimistic locking is not implemented");
            return;
        }
        if(lower(name)=="recordcount") {
            if(closed_) throw VbaRuntimeError(3420,"DAO: Recordset is closed");
            checkTransaction();throw VbaRuntimeError(383,"DAO: Recordset.RecordCount is read-only");
        }
        if(lower(name)=="percentposition") {
            checkTransaction();if(closed_)throw VbaRuntimeError(3420,"DAO: Recordset is closed");
            if(!recordsetType_ || (*recordsetType_!=1 && *recordsetType_!=2 && *recordsetType_!=4))throw VbaRuntimeError(3251,"DAO: PercentPosition requires a populated native table, dynaset or snapshot");
            const auto pendingMode=mode_;const auto revision=data_->revision;const auto scalar=scalarVbaValue(value);
            checkTransaction();if(closed_)throw VbaRuntimeError(3420,"DAO: Recordset closed during position evaluation");if(mode_!=pendingMode || revision!=data_->revision)throw VbaRuntimeError(3219,"DAO: Recordset changed during position evaluation");
            if(scalar.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"DAO: Invalid Null position");
            const auto percent=scalar.asNumber();if(!std::isfinite(percent) || percent<0 || percent>100)throw VbaRuntimeError(5,"DAO: PercentPosition outside 0-100");if(data_->rows.isEmpty())throw VbaRuntimeError(3021,"DAO: No current record");
            const auto target=qMin(static_cast<qsizetype>(std::llround(percent*data_->rows.size()/100.0)),data_->rows.size()-1);
            navigate(target,recordsetType_==2?SamePosition::Discard:SamePosition::Reject);return;
        }
        if(lower(name)=="absoluteposition") {
            checkTransaction();
            if(recordsetType_==8)throw VbaRuntimeError(3251,"DAO: Forward-only Recordset has no AbsolutePosition");
            if(closed_) throw VbaRuntimeError(3420,"DAO: Recordset is closed");
            const auto pendingMode=mode_;const auto revision=data_->revision;
            const auto scalar=scalarVbaValue(value);
            checkTransaction();if(closed_) throw VbaRuntimeError(3420,"DAO: Recordset closed during position evaluation");
            if(mode_!=pendingMode || revision!=data_->revision) throw VbaRuntimeError(3219,"DAO: Recordset changed during position evaluation");
            if(scalar.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Invalid Null position");
            const auto position=sqlFieldValue(scalar,"INTEGER4").toLongLong();
            if(position<0 || position>=data_->rows.size()) throw VbaRuntimeError(3021,"DAO: Position outside populated recordset");
            navigate(static_cast<qsizetype>(position),recordsetType_==2 ? SamePosition::Discard : SamePosition::Reject);
            noMatch_=false;return;
        }
        if (lower(name)=="editmode" || lower(name)=="updatable" || lower(name)=="lastmodified")
            throw VbaRuntimeError(438,"DAO: Recordset metadata is read-only");
        if (lower(name)=="bookmark") {
            if (closed_) throw VbaRuntimeError(3420,"DAO: Recordset is closed");
            const auto target=bookmarkPosition(value);navigate(target,SamePosition::Discard);noMatch_=false;return;
        }
        set(text(name), value);
    }
    QString fieldType(const QString& name) const {
        checkTransaction();
        if(closed_) throw VbaRuntimeError(3420,"DAO: Recordset is closed");
        (void)column(name); return data_->types.value(name.toCaseFolded());
    }
    VbaValue fieldOrigin(const QString& name,bool table) const {
        (void)fieldType(name);
        if(table && recordsetType_ && *recordsetType_==1 && !frozen_) throw VbaRuntimeError(3251,"DAO: Field source metadata is not proven for this cursor kind");
        const auto origin=data_->fieldOrigins.value(column(name));
        if(origin.first.isEmpty() || origin.second.isEmpty()) throw VbaRuntimeError(3251,"DAO: Physical field origin is unavailable or ambiguous");
        return VbaValue::string((table ? origin.first : origin.second).toStdString());
    }
    VbaValue declaredFieldType(const QString& name) const {
        const auto declaration=fieldType(name),key=name.toCaseFolded();
        const int code=data_->daoTypes.contains(key) ? data_->daoTypes.value(key) : provenDaoFieldType(declaration);
        if(code<=0) throw VbaRuntimeError(3251,"Field.Type is not proven for this source");
        return VbaValue::integer(static_cast<std::int16_t>(code));
    }
    VbaValue fieldDataUpdatable(const QString& name) const {
        const auto declaration=fieldType(name);
        return VbaValue::logical((declaration!="DECIMAL_EXACT" || data_->decimalTypes.contains(name.toCaseFolded())) && !readOnly_ && !frozen_ && connectionUpdatable(db_));
    }
    VbaValue fieldAttributes(const QString& name) const {
        (void)fieldType(name);
        if(table_) for(const auto& field:readTableSchemaColumns(db_,source_)) if(field.name.compare(physicalField(name),Qt::CaseInsensitive)==0 && field.nativeAttributes)
            return VbaValue::longInteger(*field.nativeAttributes | ((!readOnly_ && connectionUpdatable(db_)) ? 32 : 0));
        if(!table_ || declaredFieldType(name).asNumber()!=4
            || !generatedAccessColumns(db_,source_).contains(physicalField(name).toCaseFolded()))
            throw VbaRuntimeError(3251,"DAO: Field generator property is not proven in this context");
        // Access2003/DAO3.6 writable Long counter observation: Fixed|AutoIncr|Updatable.
        const bool writable=!readOnly_ && connectionUpdatable(db_);return VbaValue::longInteger(writable ? 49 : 17);
    }
    VbaValue schemaFieldBoolean(const QString& name,bool allowZeroLength) const {
        (void)fieldType(name);const auto& properties=allowZeroLength ? data_->allowZeroLengthFields : data_->requiredFields;const auto key=name.toCaseFolded();
        if(!properties.contains(key)) throw VbaRuntimeError(3251,"DAO: Recordset field property has no proven native declaration");return VbaValue::logical(properties.value(key));
    }
    bool frozenProperties() const {return frozen_;}
    QVector<TableSchemaColumn> propertySchema() const {checkTransaction();if(closed_) throw VbaRuntimeError(3420,"DAO: Recordset is closed");
        if(frozen_) {
            if(data_->frozenPropertyColumns.isEmpty())throw VbaRuntimeError(3251,"DAO: Form snapshot field properties are not proven");
            for(const auto& field:data_->frozenPropertyColumns)if(data_->types.value(field.name.toCaseFolded())!=field.type)throw VbaRuntimeError(3420,"DAO: Form snapshot field type changed");
            return data_->frozenPropertyColumns;
        }
        if(!table_) throw VbaRuntimeError(3251,"DAO: Query field properties are not proven");auto schema=readTableSchemaColumns(db_,source_);if(!queryBased_) return schema;QVector<TableSchemaColumn> selected;
        for(int i=0;i<queryProjection_.size();++i) for(auto field:schema) if(field.name.compare(queryProjection_[i],Qt::CaseInsensitive)==0) {field.fieldOrigin={source_,field.name};field.name=queryOutputNames_[i];selected.append(std::move(field));break;}return selected;}
    VbaValue schemaFieldValidation(const QString& name,bool message) const {
        (void)fieldType(name);const auto& properties=message ? data_->validationTexts : data_->validationRules;const auto key=name.toCaseFolded();if(!properties.contains(key)) throw VbaRuntimeError(3251,"DAO: Recordset validation metadata has no proven native declaration");return VbaValue::string(properties.value(key).toStdString());
    }
    VbaValue definitionFieldSize(const QString& name) const {
        const auto declaration=fieldType(name),key=name.toCaseFolded();
        if(data_->definitionSizes.contains(key)) {
            const auto size=data_->definitionSizes.value(key);
            if(size<0) throw VbaRuntimeError(3251,"Field.Size is not proven for this source");
            return VbaValue::longInteger(size);
        }
        return fixedDaoFieldSize(provenDaoFieldType(declaration));
    }
    VbaValue defaultExpression(const QString& name) const {
        (void)fieldType(name); const auto key=name.toCaseFolded();
        if(!data_->defaultExpressions.contains(key)) throw VbaRuntimeError(3251,"Field.DefaultValue is not proven for this source");
        return VbaValue::string(data_->defaultExpressions.value(key).toStdString());
    }
    VbaValue fieldOrdinal(const QString& name) const {
        (void)fieldType(name); return integerCount(column(name));
    }
    VbaValue fieldSize(const QString& name) const {
        const auto type=fieldType(name);
        if(!binaryFieldType(type) || mode_!=Mode::Browse)
            throw VbaRuntimeError(3251,"FieldSize supports stored binary observations only");
        current(); const auto& raw=data_->rows[position_][column(name)];
        if(raw.isNull()) throw VbaRuntimeError(3251,"Null FieldSize requires reference validation");
        if(raw.metaType().id()!=QMetaType::QByteArray) throw VbaRuntimeError(13,"Binary field requires BLOB storage");
        const auto size=raw.toByteArray().size();
        if(size>std::numeric_limits<std::int32_t>::max()) throw VbaRuntimeError(6,"FieldSize Long overflow");
        return VbaValue::longInteger(static_cast<std::int32_t>(size));
    }
    VbaValue binaryChunk(const QString& name,const VbaValue& offsetValue,const VbaValue& bytesValue) const {
        const auto type=fieldType(name);
        if(!binaryFieldType(type) || mode_!=Mode::Browse)
            throw VbaRuntimeError(3251,"GetChunk supports stored binary observations only");
        current();
        const auto offset=static_cast<qint64>(coerceVbaModuleValue(scalarVbaValue(offsetValue),"long").number);
        const auto requested=static_cast<qint64>(coerceVbaModuleValue(scalarVbaValue(bytesValue),"long").number);
        const auto& raw=data_->rows[position_][column(name)];
        if(raw.isNull()) throw VbaRuntimeError(3251,"Null GetChunk requires reference validation");
        if(raw.metaType().id()!=QMetaType::QByteArray) throw VbaRuntimeError(13,"Binary field requires BLOB storage");
        const auto bytes=raw.toByteArray();
        if(offset<0 || offset>=bytes.size() || requested<=0)
            throw VbaRuntimeError(3251,"GetChunk boundary case requires reference validation");
        const auto count=std::min(requested,static_cast<qint64>(bytes.size())-offset);
        if(count>16*1024*1024) throw VbaRuntimeError(3251,"GetChunk exceeds native output bound");
        const auto* begin=reinterpret_cast<const unsigned char*>(bytes.constData())+offset;
        return VbaValue::byteArray(std::vector<unsigned char>(begin,begin+count));
    }
    VbaValue value(const QString& name) const {
        checkTransaction();
        if (closed_) throw VbaRuntimeError(3420,"DAO: Recordset is closed");
        const int index = column(name);
        if(mode_==Mode::Browse) current();
        const auto& raw=mode_!=Mode::Browse ? pending_[index] : data_->rows[position_][index];
        const auto type=data_->types.value(name.toCaseFolded());
        if(const auto origin=data_->attachmentOrigins.constFind(name.toCaseFolded());origin!=data_->attachmentOrigins.cend()) {
            if(mode_!=Mode::Browse || raw.isNull() ||
               (raw.metaType().id()!=QMetaType::Int && raw.metaType().id()!=QMetaType::LongLong))
                throw VbaRuntimeError(3251,"DAO: Attachment parent key is not available");
            bool valid=false;const auto key=raw.toLongLong(&valid);
            if(!valid || key<=0 || key>std::numeric_limits<int>::max()) throw VbaRuntimeError(3251,"DAO: Attachment key invalid");
            const auto evidence=daoAttachmentEvidence(db_,origin->first);
            if(!evidence) throw VbaRuntimeError(3251,"DAO: Attachment archive unavailable");
            for(const auto& field:evidence->columns) if(field.name==origin->second) {
                // Capture the exact row/field key. Parent navigation must
                // never silently retarget an already opened child; requery,
                // closure, generation replacement or rollback invalidate it.
                const auto self=shared_from_this();const auto revision=data_->revision;
                return openReadOnlyAttachmentRecordset(field,static_cast<int>(key),[self,revision] {
                    self->checkTransaction();
                    if(self->closed_ || self->data_->revision!=revision)
                        throw VbaRuntimeError(3420,"DAO: Attachment parent cursor was closed or requeried");
                    self->checkPhysicalSource();
                });
            }
            throw VbaRuntimeError(3251,"DAO: Attachment field association unavailable");
        }
        if(!raw.isNull() && raw.metaType().id()==QMetaType::QByteArray && type!="DECIMAL_EXACT") {
            if(!type.isEmpty() && !binaryFieldType(type)) throw VbaRuntimeError(13,"Binary storage does not match declared field type");
            const auto bytes=raw.toByteArray();
            return VbaValue::byteArray(std::vector<unsigned char>(bytes.begin(),bytes.end()));
        }
        if(!raw.isNull() && binaryFieldType(type)) throw VbaRuntimeError(13,"Binary field requires BLOB storage");
        const auto value=qtFieldValue(raw,type);
        return data_->daoTypes.value(name.toCaseFolded())==6 && value.kind!=VbaValue::Kind::Null
            ? coerceVbaModuleValue(value,"single") : value;
    }
    void appendBinaryChunk(const QString& name,const VbaValue& argument) {
        checkTransaction();
        if((formRow_||formAdding_)&&!formFieldWritable(name))throw VbaRuntimeError(3164,"DAO: Direct form field is not editable");
        if(!connectionUpdatable(db_)) throw VbaRuntimeError(3027,"DAO: Database or object is read-only");
        const auto type=fieldType(name);
        if(!binaryFieldType(type) || mode_==Mode::Browse)
            throw VbaRuntimeError(3251,"AppendChunk requires a native binary Edit/AddNew buffer");
        const auto value=scalarVbaValue(argument);
        if(value.kind!=VbaValue::Kind::ByteArray) throw VbaRuntimeError(3251,"AppendChunk currently requires Byte()");
        const int index=column(name);
        if(changed_.contains(index) && !chunkFields_.contains(index))
            throw VbaRuntimeError(3251,"Mixed binary Value assignment and AppendChunk is unsupported");
        auto bytes=chunkFields_.contains(index) ? pending_[index].toByteArray() : QByteArray("",0);
        constexpr std::size_t limit=16*1024*1024;
        if(value.bytes.size()>limit || static_cast<std::size_t>(bytes.size())>limit-value.bytes.size())
            throw VbaRuntimeError(3251,"AppendChunk exceeds native binary buffer bound");
        if(!value.bytes.empty()) bytes.append(reinterpret_cast<const char*>(value.bytes.data()),static_cast<qsizetype>(value.bytes.size()));
        pending_[index]=bytes; changed_.insert(index); chunkFields_.insert(index);
    }
    void set(const QString& name, const VbaValue& value) {
        checkTransaction();
        if(strictReadOnly_)throw VbaRuntimeError(3027,"DAO: Recordset explicitly opened read-only");
        if(!connectionUpdatable(db_)) throw VbaRuntimeError(3027,"DAO: Database or object is read-only");
        if (closed_) throw VbaRuntimeError(3420,"DAO: Recordset is closed");
        require(mode_ != Mode::Browse, "DAO: Edit or AddNew required");
        if((formRow_||formAdding_)&&!formFieldWritable(name))throw VbaRuntimeError(3164,"DAO: Direct form field is not editable");
        const auto index = column(name);
        if(mode_==Mode::Add && value.kind==VbaValue::Kind::Null && !pending_[index].isNull()
            && generatedAccessColumns(db_,source_).contains(physicalField(name).toCaseFolded())) return;
        if(mode_==Mode::Edit && table_ && generatedAccessColumns(db_,source_).contains(physicalField(name).toCaseFolded()))
            throw VbaRuntimeError(3164,"DAO: AutoNumber field cannot be updated");
        const auto type=data_->types.value(name.toCaseFolded());
        if(chunkFields_.contains(index)) throw VbaRuntimeError(3251,"Mixed AppendChunk and binary Value assignment is unsupported");
        if(value.kind==VbaValue::Kind::ByteArray) {
            if(!binaryFieldType(type)) throw VbaRuntimeError(13,"Byte array requires a binary field");
            if((formRow_||formAdding_)&&value.bytes.size()>16*1024*1024)throw VbaRuntimeError(3251,"Direct form binary value exceeds native buffer bound");
            if(value.bytes.size()>static_cast<std::size_t>(std::numeric_limits<qsizetype>::max()))
                throw VbaRuntimeError(6,"Binary field length overflow");
            pending_[index]=value.bytes.empty() ? QByteArray("",0)
                : QByteArray(reinterpret_cast<const char*>(value.bytes.data()),static_cast<qsizetype>(value.bytes.size()));
        } else {
            if(binaryFieldType(type) && value.kind!=VbaValue::Kind::Null)
                throw VbaRuntimeError(3251,"Binary field assignment requires Byte() or Null");
            const auto scalar=data_->daoTypes.value(name.toCaseFolded())==6 ? scalarVbaValue(value) : value;
            const auto converted=data_->daoTypes.value(name.toCaseFolded())==6 && scalar.kind!=VbaValue::Kind::Null
                ? coerceVbaModuleValue(scalar,"single") : scalar;
            if(type=="DECIMAL_EXACT") {
                const auto shape=data_->decimalTypes.constFind(name.toCaseFolded());if(shape==data_->decimalTypes.cend()) throw VbaRuntimeError(3251,"DAO: Decimal field write context is not proven");
                const auto mode=mode_;const auto revision=data_->revision;const auto encoded=sqlDecimalFieldValue(converted,shape->first,shape->second);
                checkTransaction();if(closed_) throw VbaRuntimeError(3420,"DAO: Recordset closed during Decimal conversion");if(mode_!=mode || data_->revision!=revision) throw VbaRuntimeError(3219,"DAO: Recordset changed during Decimal conversion");pending_[index]=encoded;
            } else pending_[index]=sqlFieldValue(converted,type);
        }
        changed_.insert(index);
    }
private:
    void requeryWithDefinition(const VbaValue& definition);
    void checkDerivedSource() const {
        // A derived snapshot recompiles and prepares the original read
        // query. It does not reuse the physical write predicate or row IDs;
        // unrelated DDL must not disable this existing read-only operation.
        if(frozen_ || (table_ && !queryBased_) || queryPlan_.sql.isEmpty() || !recordsetType_ || (*recordsetType_!=2 && *recordsetType_!=4))
            throw VbaRuntimeError(3251,"DAO: Derived snapshots require a query-backed dynaset or snapshot");
    }
    struct CloneTag {};
    Recordset(const Recordset& source,CloneTag)
        : data_(source.data_),db_(source.db_),source_(source.source_),openingName_(source.openingName_),bindings_(source.bindings_),
          table_(source.table_),readOnly_(source.readOnly_),strictReadOnly_(source.strictReadOnly_),frozen_(source.frozen_),queryBased_(source.queryBased_),joinedProjection_(source.joinedProjection_),recordsetType_(source.recordsetType_),frozenReportedType_(source.frozenReportedType_),tableGeneration_(source.tableGeneration_),authorSchemaVersion_(source.authorSchemaVersion_),indexName_(source.indexName_),position_(-1),queryPlan_(source.queryPlan_),exactReadParameters_(source.exactReadParameters_),queryDefinitionSource_(source.queryDefinitionSource_),filter_(source.filter_),sort_(source.sort_),queryWhere_(source.queryWhere_),queryOrdering_(source.queryOrdering_),queryProjection_(source.queryProjection_),queryOutputNames_(source.queryOutputNames_) {
        cloneCounted_=true; ++data_->workspace->clones;
        data_->cursors.insert(this);
    }
    enum class Mode { Browse, Edit, Add };
    enum class SamePosition { Reject, Discard };
    int column(const QString& name) const {
        for (int i = 0; i < data_->columns.size(); ++i)
            if (data_->columns[i].compare(name, Qt::CaseInsensitive) == 0) return i;
        throw std::runtime_error("DAO: Unknown field");
    }
    QString physicalField(const QString& name) const {return queryBased_ ? queryProjection_.value(column(name)) : name;}
    QString queryPredicate() const {return queryWhere_.isEmpty() ? QString{} : " AND ("+queryWhere_+")";}
    void current() const { if (deleted_ || position_<0 || position_>=data_->rows.size()) throw VbaRuntimeError(3021,"DAO: No current record"); }
    bool tracksPopulation() const {return !frozen_ && (recordsetType_==2 || recordsetType_==4);}
    void populateThrough(qsizetype target) {
        if(!tracksPopulation() || target<0) return;
        const auto limit=qMin(target+1,data_->bookmarks.size());
        for(;data_->populatedPrefix<limit;++data_->populatedPrefix)
            data_->populatedBookmarks.insert(data_->bookmarks[data_->populatedPrefix]);
    }
    void reconcilePopulation(bool reset) {
        if(!tracksPopulation()) return;
        if(reset) data_->populatedBookmarks.clear();
        else {
            QSet<quint64> retained;
            for(const auto token:data_->bookmarks)
                if(data_->populatedBookmarks.contains(token)) retained.insert(token);
            data_->populatedBookmarks=std::move(retained);
        }
        data_->populatedPrefix=0;
        while(data_->populatedPrefix<data_->bookmarks.size() && data_->populatedBookmarks.contains(data_->bookmarks[data_->populatedPrefix]))
            ++data_->populatedPrefix;
    }
    void refreshMoveZero(qsizetype target) {
        // A live, direct physical table/dynaset can reread one keyed record.
        // Do not turn a snapshot into a live cursor, refresh other rows or
        // change membership/order (a query projection requires its own proof).
        if(!table_ || queryBased_ || frozen_ || (recordsetType_!=1 && recordsetType_!=2)
            || !data_->attachmentOrigins.isEmpty() || target<0 || target>=data_->rows.size()) return;
        checkPhysicalSource();
        const auto primary=db_.primaryIndex(source_);
        if(primary.count()==0) return; // No proven logical key in this scope.
        if(physicalRowIdentity(db_,source_)!=data_->rowIdentity)
            throw VbaRuntimeError(3420,"DAO: Physical row identity changed; Requery required");
        QStringList keys;
        for(int i=0;i<primary.count();++i)keys.append(primary.fieldName(i));
        if(!indexName_.isEmpty()) {
            const auto index=checkedRecordsetIndex(db_,source_,indexName_);
            if(!data_->selectedIndex || index!=*data_->selectedIndex)
                throw VbaRuntimeError(3251,"DAO: Index changed; Requery is required");
            for(const auto& field:index.fields)if(!keys.contains(field,Qt::CaseInsensitive))keys.append(field);
        }
        // Keep the observed primary and selected index keys in the SELECT
        // itself. A changed key or missing row cannot attach the old token
        // to an ambiguous record or leave an indexed snapshot misordered.
        QStringList fields;QVariantList observed,bindings;
        for(const auto& key:keys) {
            if(!data_->columns.contains(key,Qt::CaseInsensitive))
                throw VbaRuntimeError(3420,"DAO: Recordset key changed; Requery required");
            fields.append(quote(key));observed.append(data_->rows[target][column(key)]);
        }
        const auto predicate=observedRecordPredicate(fields,observed,bindings);
        SqliteExecutionBudget budget(db_);QSqlQuery query(db_);
        if(!query.prepare("SELECT * FROM main."+quote(source_)+" WHERE "+data_->rowIdentity+"=?"+predicate))queryFailure(query);
        query.addBindValue(data_->ids[target]);for(const auto& value:bindings)query.addBindValue(value);
        if(!query.exec())queryFailure(query);
        if(!query.next()) {if(query.lastError().isValid())queryFailure(query);throw VbaRuntimeError(3197,"DAO: Current record or index key changed; Requery required");}
        if(query.record().count()!=data_->columns.size())throw VbaRuntimeError(3420,"DAO: Recordset field schema changed; Requery required");
        QVariantList row;
        for(int i=0;i<query.record().count();++i) {
            if(query.record().fieldName(i)!=data_->columns[i])throw VbaRuntimeError(3420,"DAO: Recordset field schema changed; Requery required");
            row.append(query.value(i));
        }
        if(query.next())throw VbaRuntimeError(3251,"DAO: Row refresh identity is ambiguous");
        if(query.lastError().isValid())queryFailure(query);
        query.finish();
        // Publish only the validated raw row. Other clones see the new
        // stored value, but their independent Edit observations are not
        // rewritten. Their eventual UPDATE still detects stale values.
        data_->rows[target]=std::move(row);++data_->revision;
    }
    void navigate(qsizetype target,SamePosition samePosition=SamePosition::Reject,int emptyDirection=0) {
        checkTransaction();if(closed_) throw VbaRuntimeError(3420,"DAO: Recordset is closed");
        if(mode_!=Mode::Browse) {
            if(target==position_ && !deleted_ && (samePosition==SamePosition::Reject || target<0 || target>=data_->rows.size()))
                throw VbaRuntimeError(3219,"DAO: Pending edit prevents this same-position movement");
            pending_.clear();editObservation_.reset();changed_.clear();chunkFields_.clear();mode_=Mode::Browse;
        }
        deleted_.reset();emptyBoundary_=data_->rows.empty() ? emptyDirection : 0;position_=target;
        populateThrough(position_);
    }
    void restoreDeletedPosition() {
        if(!deleted_) return;
        qsizetype target=deleted_->second.isNull() ? -1 : data_->ids.indexOf(deleted_->second);
        if(target<0 && !deleted_->first.isNull()) {const auto previous=data_->ids.indexOf(deleted_->first);if(previous>=0) target=previous+1;}
        if(target<0) target=std::clamp<qsizetype>(position_,0,data_->rows.size());
        position_=target;emptyBoundary_=0;
        deleted_=QPair<QVariant,QVariant>{target>0 ? data_->ids[target-1] : QVariant{},target<data_->ids.size() ? data_->ids[target] : QVariant{}};
    }

    void seek(const std::vector<VbaValue>& arguments) {
        if(!table_ || recordsetType_!=1) throw VbaRuntimeError(3251,"DAO: Seek requires a table-type Recordset");const auto pendingMode=mode_;if(arguments.size()<2 || arguments.size()>11) throw VbaRuntimeError(450,"DAO: Seek requires comparison and complete keys");if(indexName_.isEmpty()) throw VbaRuntimeError(3251,"DAO: Set Index before Seek");
        const auto index=checkedRecordsetIndex(db_,source_,indexName_);if(!data_->selectedIndex || index!=*data_->selectedIndex) throw VbaRuntimeError(3251,"DAO: Index changed; Requery is required");if(arguments.size()>static_cast<std::size_t>(index.fields.size()+1)) throw VbaRuntimeError(3251,"DAO: Too many Seek keys for selected index");const auto revision=data_->revision;const auto comparison=text(scalarVbaValue(arguments[0]).asText());if(comparison!="=" && comparison!="<" && comparison!="<=" && comparison!=">" && comparison!=">=") throw VbaRuntimeError(3251,"DAO: Seek comparison unsupported");if(comparison!="=" && index.descending.contains(true)) throw VbaRuntimeError(3251,"DAO: Descending range Seek requires Access reference validation");
        QVector<QVariant> keys;
        QVector<int> positions;
        bool suffix=false;
        for(int field=0;field<index.fields.size();++field) {
            const auto value=field+1<arguments.size() ? scalarVbaValue(arguments[field+1]) : VbaValue::missing();
            if(value.kind==VbaValue::Kind::Missing) {
                if(field==0) throw VbaRuntimeError(3251,"DAO: Seek requires the first index key");
                suffix=true;
                keys.append(QVariant{});
            } else {
                if(suffix) throw VbaRuntimeError(3251,"DAO: Only trailing Seek keys may be omitted");
                if(value.kind==VbaValue::Kind::Null) {
                    if(!index.nullable.value(field))throw VbaRuntimeError(3251,"DAO: Explicit Null requires a proven nullable Seek field");
                    keys.append(QVariant{});positions.append(column(index.fields[field]));continue;
                }
                const auto& type=index.types[field];
                const bool date=type.contains("DATE",Qt::CaseInsensitive);
                const bool currency=type=="CURRENCY_REAL" || type=="CURRENCY_TICKS";
                if(type=="DECIMAL_EXACT") {
                    if(value.kind!=VbaValue::Kind::Decimal)throw VbaRuntimeError(13,"DAO: Decimal Seek requires an exact Decimal Variant");
                    // Search bounds are not values being assigned to the
                    // field. Keep their complete Decimal value, including
                    // a bound between stored scale steps, without rounding.
                    const auto encoded=decimalSqlKey(value);
                    keys.append(QByteArray(reinterpret_cast<const char*>(encoded.data()),encoded.size()));
                } else if(index.textSizes.value(field)>0) {
                    if(value.kind!=VbaValue::Kind::Text)throw VbaRuntimeError(13,"DAO: Text Seek requires a String");
                    const auto keyText=QString::fromUtf8(value.text);if(!keyText.isValidUtf16() || keyText.contains(QChar::Null) || keyText.size()>255 || keyText.toUtf8().toStdString()!=value.text)throw VbaRuntimeError(3251,"DAO: Text Seek key is outside the native bounded scope");keys.append(keyText);
                } else {
                    if(date ? value.kind!=VbaValue::Kind::Date : (value.kind!=VbaValue::Kind::Number && value.kind!=VbaValue::Kind::Boolean && !(currency && value.kind==VbaValue::Kind::Currency)))
                        throw VbaRuntimeError(13,"DAO: Seek requires a matching numeric, Currency or Date key");
                    keys.append(sqlFieldValue(value,type));
                }
            }
            positions.append(column(index.fields[field]));
        }
        checkTransaction();
        if(closed_) throw VbaRuntimeError(3420,"DAO: Recordset closed during Seek evaluation");
        if(mode_!=pendingMode || revision!=data_->revision) throw VbaRuntimeError(3219,"DAO: Recordset changed during Seek evaluation");
        const bool backwards=comparison=="<" || comparison=="<=";
        QElapsedTimer clock;
        clock.start();
        for(qsizetype row=backwards ? data_->rows.size()-1 : 0;row>=0 && row<data_->rows.size();row+=backwards ? -1 : 1) {
            if(clock.hasExpired(5000)) throw VbaRuntimeError(3035,"DAO: Seek execution budget exceeded");
            int order=0;
            for(int field=0;field<positions.size();++field) {
                const auto& value=data_->rows[row][positions[field]];
                verifyRecordsetIndexCell(index,field,value);
                // An omitted trailing key is a Null index key, not
                // a wildcard. Null sorts before every non-null value
                // in the supported ascending indexes. Two Nulls match
                // and comparison must continue through later keys.
                if(value.isNull()||keys[field].isNull()) {
                    if(value.isNull()&&keys[field].isNull())continue;
                    order=value.isNull()?-1:1;break;
                }
                if(index.textSizes.value(field)>0) {order=value.toString().toUtf8().compare(keys[field].toString().toUtf8());}
                else if(index.types[field]=="DECIMAL_EXACT") {
                    // The 24-byte biased signed scale-28 key has canonical
                    // lexicographic numeric order, matching the BLOB index.
                    order=value.toByteArray().compare(keys[field].toByteArray());
                } else if(index.types[field]=="CURRENCY_TICKS") {
                    // Adjacent ticks can have the same Double value. Subtraction can overflow, too.
                    const auto kind=value.metaType().id();
                    if(kind!=QMetaType::Int && kind!=QMetaType::LongLong) throw VbaRuntimeError(13,"DAO: Currency Seek requires integer ticks");
                    const auto number=value.toLongLong(),key=keys[field].toLongLong();
                    order=number<key ? -1 : number>key ? 1 : 0;
                } else if(index.types[field].contains("DATE",Qt::CaseInsensitive)) {
                    order=QString::compare(value.toString(),keys[field].toString(),Qt::CaseSensitive);
                } else {
                    const auto number=value.toDouble(),key=keys[field].toDouble();
                    order=number<key ? -1 : number>key ? 1 : 0;
                }
                if(order) break;
            }
            const bool matches=comparison=="=" ? order==0 : comparison=="<" ? order<0 : comparison=="<=" ? order<=0 : comparison==">" ? order>0 : order>=0;
            if(matches) {navigate(row);noMatch_=false;return;}
        }
        navigate(data_->rows.size());noMatch_=true;
    }
    void find(const std::string& kind,const QString& criteria) {
        const auto pendingMode=mode_;
        if (criteria.trimmed().isEmpty()) throw VbaRuntimeError(3075,"DAO: Empty find criterion");
        auto plan=compileAccessFindCriteria(criteria,data_->types);
        if (!plan.parameters.empty()) throw VbaRuntimeError(3061,"DAO: Unbound find parameter");
        QStringList projections;
        for (const auto& column:data_->columns) projections.append("? AS "+quote(column));
        const auto from=plan.sql.lastIndexOf(" FROM ",Qt::CaseInsensitive);
        if (from<0) throw VbaRuntimeError(3075,"DAO: Find criterion grammar unsupported");
        SqliteExecutionBudget budget(db_); QElapsedTimer clock; clock.start();
        const auto handle=db_.driver()->handle();
        auto* connection=*static_cast<sqlite3* const*>(handle.constData());
        int previousDqs=0;
        if (sqlite3_db_config(connection,SQLITE_DBCONFIG_DQS_DML,-1,&previousDqs)!=SQLITE_OK
            || sqlite3_db_config(connection,SQLITE_DBCONFIG_DQS_DML,0,nullptr)!=SQLITE_OK)
            throw VbaRuntimeError(3251,"DAO: Strict find preparation unavailable");
        const auto restoreDqs=qScopeGuard([&] { sqlite3_db_config(connection,SQLITE_DBCONFIG_DQS_DML,previousDqs,nullptr); });
        QSqlQuery query(db_);
        const auto fail=[&] {
            if (query.lastError().text().contains("no such column",Qt::CaseInsensitive)) throw VbaRuntimeError(3070,"DAO: Find field unavailable");
            queryFailure(query);
        };
        if (!query.prepare(plan.sql.left(from)+" FROM (SELECT "+projections.join(',')+")")) fail();
        const bool backwards=kind=="findlast" || kind=="findprevious";
        const auto revision=data_->revision;
        const qsizetype step=backwards ? -1 : 1;
        qsizetype candidate=kind=="findfirst" ? 0 : kind=="findlast" ? data_->rows.size()-1 : position_+(deleted_ && kind=="findnext" ? 0 : step);
        for (;candidate>=0 && candidate<data_->rows.size();candidate+=step) {
            if (clock.hasExpired(5000)) throw VbaRuntimeError(3035,"DAO: Find execution budget exceeded");
            const auto& row=data_->rows[candidate];
            for (qsizetype column=0;column<row.size();++column) query.bindValue(static_cast<int>(column),row[column]);
            const bool fetched=query.exec() && query.next();
            if (mode_!=pendingMode || data_->revision!=revision) throw VbaRuntimeError(3219,"DAO: Recordset changed during find");
            if (!fetched) fail();
            const bool match=query.value(0).toInt()!=0; query.finish();
            if (match) {
                navigate(candidate,recordsetType_==2 ? SamePosition::Discard : SamePosition::Reject);
                if(kind=="findlast")populateThrough(data_->rows.size());
                noMatch_=false;return;
            }
        }
        navigate(backwards ? -1 : data_->rows.size());
        if(kind=="findlast")populateThrough(data_->rows.size());
        noMatch_=true;
    }
    void reload(bool invalidate=true) {
        if (frozen_) throw VbaRuntimeError(3251,"DAO: Form snapshot requires form Requery");
        checkPhysicalSource();
        const auto original=*data_;
        const auto fieldRevision=table_ ? data_->workspace->tableFieldRevisions.value(source_.toCaseFolded()) : 0;
        const bool schemaChanged=table_ && data_->fieldRevision!=fieldRevision;
        std::vector<std::shared_ptr<Recordset>> leases;
        for (auto* cursor:data_->cursors)
            if (auto lease=cursor->weak_from_this().lock()) leases.push_back(std::move(lease));
        struct CursorPosition {qsizetype position;bool noMatch;std::optional<QPair<QVariant,QVariant>> deleted;int emptyBoundary;};
        QMap<Recordset*,CursorPosition> originalPositions;
        for(auto* cursor:data_->cursors) originalPositions.insert(cursor,{cursor->position_,cursor->noMatch_,cursor->deleted_,cursor->emptyBoundary_});
        bool completed=false;
        const auto restore=qScopeGuard([&] {
            if (completed) return;
            const auto live=data_->cursors; *data_=original; data_->cursors=live;
            for (auto it=originalPositions.cbegin();it!=originalPositions.cend();++it) {
                if (live.contains(it.key())) { it.key()->position_=it.value().position;it.key()->noMatch_=it.value().noMatch;it.key()->deleted_=it.value().deleted;it.key()->emptyBoundary_=it.value().emptyBoundary; }
            }
        });
        QMap<qlonglong,quint64> previousTokens;
        QMap<Recordset*,QVariant> previousRows;
        if (!invalidate && table_) {
            previousTokens=data_->ignoredBookmarks;
            for (qsizetype i=0;i<data_->ids.size();++i) previousTokens.insert(data_->ids[i].toLongLong(),data_->bookmarks[i]);
            for (auto* cursor:data_->cursors)
                if (!cursor->deleted_ && cursor->position_>=0 && cursor->position_<data_->ids.size()) previousRows.insert(cursor,data_->ids[cursor->position_]);
        }
        const auto finalize=[&] {
            if (schemaChanged || data_->rollbackRevision!=data_->workspace->rollbackRevision) data_->family=QUuid::createUuid().toRfc4122();
            data_->rollbackRevision=data_->workspace->rollbackRevision;data_->fieldRevision=fieldRevision;
            data_->bookmarks.clear();
            for (qsizetype i=0;i<data_->rows.size();++i) {
                const auto old=table_ ? previousTokens.value(data_->ids[i].toLongLong()) : 0;
                data_->bookmarks.append(old ? old : data_->nextBookmark++);
            }
            reconcilePopulation(invalidate || schemaChanged || original.rollbackRevision!=data_->rollbackRevision);
            for (auto* cursor:data_->cursors) {
                if(schemaChanged) {cursor->mode_=Mode::Browse;cursor->pending_.clear();cursor->editObservation_.reset();cursor->changed_.clear();cursor->chunkFields_.clear();cursor->lastModified_.reset();}
                if(invalidate || schemaChanged) {cursor->deleted_.reset();cursor->emptyBoundary_=0;cursor->position_=-1;}
                else if(cursor->deleted_) cursor->restoreDeletedPosition();
                else if (previousRows.contains(cursor)) cursor->position_=data_->ids.indexOf(previousRows.value(cursor));
                else if (cursor->position_>=0) cursor->position_=data_->rows.size();
                cursor->noMatch_=false;
            }
            if(!deleted_) position_=0; noMatch_=false;
            if(!deleted_)populateThrough(position_);
            ++data_->revision;
            completed=true;
        };
        QString tableOrigin;data_->fieldOrigins.clear();
        data_->types.clear();data_->decimalTypes.clear(); data_->daoTypes.clear();data_->attachmentOrigins.clear(); data_->definitionSizes.clear(); data_->literalDefaults.clear(); data_->defaultExpressions.clear();data_->requiredFields.clear();data_->allowZeroLengthFields.clear();data_->validationRules.clear();data_->validationTexts.clear();
        if(table_) {
            QSqlQuery origin(db_); origin.prepare("SELECT name FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE"); origin.addBindValue(source_);
            if(!origin.exec()) queryFailure(origin);
            const auto mainName=origin.next() ? origin.value(0).toString() : QString{}; origin.finish(); tableOrigin=mainName;
            if(mainName.isEmpty()) data_->types=sqliteColumnTypes(db_,source_);
            else {
                const auto schema=readTableSchemaColumns(db_,mainName);
                const auto decimalTypes=checkedDecimalStorage(db_,mainName,schema);
                const auto defaults=literalDefaultValues(db_,schema);
                for(const auto& field:schema) {
                int projected=-1;if(queryBased_) {for(int i=0;i<queryProjection_.size();++i) if(queryProjection_[i].compare(field.name,Qt::CaseInsensitive)==0) projected=i;if(projected<0) continue;}
                const auto key=(queryBased_ ? queryOutputNames_[projected] : field.name).toCaseFolded();
                if(defaults.contains(field.name.toCaseFolded())) data_->literalDefaults.insert(key,defaults.value(field.name.toCaseFolded())); data_->types.insert(key,field.type);
                if(field.nativeAttributes) {data_->validationRules.insert(key,field.validationRule);data_->validationTexts.insert(key,field.validationText);}
                if(field.required) data_->requiredFields.insert(key,*field.required);if(field.allowZeroLength) data_->allowZeroLengthFields.insert(key,*field.allowZeroLength);
                if(decimalTypes.contains(field.name.toCaseFolded())) data_->decimalTypes.insert(key,decimalTypes.value(field.name.toCaseFolded()));
                const auto code=field.sourceType ? field.sourceType : provenDaoFieldType(field.type);
                data_->daoTypes.insert(key,code);
                if(code==101) data_->attachmentOrigins.insert(key,{mainName,field.name});
                const auto size=(code<=0 || code==20 || code==101) ? -1 : code==10 ? (field.sourceSize>0 ? field.sourceSize : -1)
                    : static_cast<int>(fixedDaoFieldSize(code).number);
                data_->definitionSizes.insert(key,size);
                if(const auto expression=nativeFieldDefaultExpression(field)) data_->defaultExpressions.insert(key,*expression);
                }
            }
        }
        if (!table_) {
            if(installAccessQueryViews(db_)<0) throw VbaRuntimeError(3251,"DAO: Query views are busy");
            auto plan=exactReadParameters_?checkedBoundParameterReadPlan(db_,queryPlan_,*exactReadParameters_):queryPlan_;
            if (plan.sql.isEmpty()) plan.sql=source_;
            const auto result = executeAccessQueryPlan(db_,plan,exactReadParameters_?QMap<QString,QVariant>{}:bindings_);
            data_->columns = result.columns; data_->fieldOrigins=result.fieldOrigins; data_->types=result.types; data_->rows = result.rows; data_->ids.clear();
            if(db_.tables().contains("_la_ace_attachment_tables",Qt::CaseInsensitive)) {
                QMap<QString,std::optional<AccessAttachmentCatalog>> proven;
                for(int at=0;at<data_->columns.size();++at) {
                    const auto origin=data_->fieldOrigins.value(at);
                    if(origin.first.isEmpty() || origin.second.isEmpty()) continue;
                    if(!proven.contains(origin.first)) proven.insert(origin.first,daoAttachmentEvidence(db_,origin.first));
                    const auto& evidence=proven[origin.first];if(!evidence) continue;
                    for(const auto& field:evidence->columns) if(field.name==origin.second) {
                        const auto label=data_->columns[at].toCaseFolded();
                        int matches=0;for(const auto& other:data_->columns) matches+=other.toCaseFolded()==label;
                        if(matches!=1) throw VbaRuntimeError(3251,"DAO: Ambiguous projected attachment field");
                        data_->attachmentOrigins.insert(label,origin);
                        data_->daoTypes.insert(label,101);
                    }
                }
            }
            finalize();return;
        }
        SqliteExecutionBudget budget(db_);
        QSqlQuery query(db_);
        data_->rowIdentity=physicalRowIdentity(db_,source_);std::optional<NativeRecordsetIndex> selected;QString order;if(!indexName_.isEmpty()) {selected=checkedRecordsetIndex(db_,source_,indexName_);QStringList terms;for(int field=0;field<selected->fields.size();++field) terms.append(quote(selected->fields[field])+(selected->textSizes.value(field)>0?" COLLATE BINARY":"")+(selected->descending[field] ? " DESC" : " ASC"));terms.append(data_->rowIdentity+" ASC");order=" ORDER BY "+terms.join(',');}
        if(indexName_.isEmpty() && !queryOrdering_.isEmpty()) {auto terms=queryOrdering_;terms.append(data_->rowIdentity+" ASC");order=" ORDER BY "+terms.join(',');}
        QStringList selection;for(int i=0;i<queryProjection_.size();++i) selection.append(quote(queryProjection_[i])+" AS "+quote(queryOutputNames_[i]));
        QStringList predicates;if(!queryWhere_.isEmpty())predicates.append("("+queryWhere_+")");
        if(selected&&selected->ignoreNulls)predicates.append(quote(selected->fields.front())+" IS NOT NULL");
        exec(query,"SELECT "+data_->rowIdentity+","+(queryBased_ ? selection.join(',') : QString("*"))+" FROM main."+quote(source_)+(predicates.isEmpty()?QString{}:" WHERE "+predicates.join(" AND "))+order);data_->selectedIndex=std::move(selected);
        const int offset = table_ ? 1 : 0;
        data_->columns.clear(); data_->rows.clear(); data_->ids.clear(); position_ = 0;
        const int end = query.record().count();
        for (int i = offset; i < end; ++i) data_->columns << query.record().fieldName(i);
        QVector<int> indexColumns;if(data_->selectedIndex)for(const auto& field:data_->selectedIndex->fields) {const int at=column(field);indexColumns.append(at);}
        data_->fieldOrigins.resize(data_->columns.size());
        if(!tableOrigin.isEmpty()) for(int i=0;i<data_->columns.size();++i) data_->fieldOrigins[i]={tableOrigin,queryBased_ ? queryProjection_[i] : data_->columns[i]};
        while (query.next()) {
            require(data_->rows.size() < 100000, "DAO: Recordset row limit exceeded");
            QVariantList row;
            if (table_) data_->ids.append(query.value(0));
            for (int i = offset; i < end; ++i) row << query.value(i);
            if(data_->selectedIndex)for(int field=0;field<indexColumns.size();++field)verifyRecordsetIndexCell(*data_->selectedIndex,field,row.value(indexColumns[field]));
            data_->rows.append(row);
        }
        if (query.lastError().isValid()) queryFailure(query);query.finish();
        data_->ignoredBookmarks.clear();
        if(!invalidate && data_->selectedIndex && data_->selectedIndex->ignoreNulls && !previousTokens.isEmpty()) {
            // Preserve bookmarks only for previous physical rows that still
            // exist but were excluded by the current index predicate.
            if(!query.exec("SELECT "+data_->rowIdentity+" FROM main."+quote(source_)+" WHERE "+quote(data_->selectedIndex->fields.front())+" IS NULL"))queryFailure(query);
            qint64 count=0;while(query.next()) {if(++count>100000)throw VbaRuntimeError(3251,"DAO: Excluded index row bound exceeded");const auto id=query.value(0).toLongLong();if(previousTokens.contains(id))data_->ignoredBookmarks.insert(id,previousTokens.value(id));}
            if(query.lastError().isValid())queryFailure(query);query.finish();
        }
        if(!invalidate && recordsetType_==2 && !original.ids.isEmpty()) {
            QHash<qlonglong,qsizetype> positions;
            for(qsizetype i=0;i<data_->ids.size();++i) positions.insert(data_->ids[i].toLongLong(),i);
            QVector<QVariantList> orderedRows;QVector<QVariant> orderedIds;QVector<bool> used(data_->ids.size(),false);
            orderedRows.reserve(data_->rows.size());orderedIds.reserve(data_->ids.size());
            const auto append=[&](qsizetype i) {orderedRows.append(std::move(data_->rows[i]));orderedIds.append(data_->ids[i]);used[i]=true;};
            for(const auto& id:original.ids) if(const auto found=positions.constFind(id.toLongLong());found!=positions.cend()) append(found.value());
            for(qsizetype i=0;i<data_->ids.size();++i) if(!used[i]) append(i);
            data_->rows=std::move(orderedRows);data_->ids=std::move(orderedIds);
        }
        finalize();
    }
    QString optimisticPredicate(const QVariantList& original,QVariantList& bindings) const {
        QStringList fields;for(const auto& field:data_->columns)fields.append(quote(physicalField(field)));
        return observedRecordPredicate(fields,original,bindings);
    }
    void update() {
        require(!closed_ && !readOnly_ && mode_ != Mode::Browse, "DAO: No editable record buffer");
        checkPhysicalSource();
        const bool adding = mode_ == Mode::Add;
        if(data_->selectedIndex && data_->selectedIndex->ignoreNulls && pending_.value(column(data_->selectedIndex->fields.front())).isNull())
            throw VbaRuntimeError(3251,"DAO: Clear IgnoreNulls Index before saving a Null index key");
        if(!adding) {
            current();
            if(!editObservation_ || editObservation_->token!=data_->bookmarks[position_] || editObservation_->id!=data_->ids[position_])
                throw VbaRuntimeError(3197,"DAO: Record identity changed during Edit; CancelUpdate and Requery required");
        }
        const auto previousCurrent=adding && !deleted_ && position_>=0 && position_<data_->ids.size() ? data_->ids[position_] : QVariant{};
        SqliteExecutionBudget budget(db_);
        const auto generated=adding ? generatedAccessColumns(db_,source_) : QSet<QString>{};
        QVariant id = adding ? QVariant{} : data_->ids[position_];
        QStringList columns, values, assignments;
        QList<int> indices = changed_.values();
        if (adding) indices.removeIf([&](int index) { return pending_[index].isNull() && generated.contains(physicalField(data_->columns[index]).toCaseFolded()); });
        std::sort(indices.begin(), indices.end());
        for (const int i : indices) {
            columns << quote(physicalField(data_->columns[i])); values << "?"; assignments << quote(physicalField(data_->columns[i])) + "=?";
        }
        QSqlQuery query(db_);QVariantList originalValues;
        const auto observed=adding ? QString{} : optimisticPredicate(editObservation_->values,originalValues);
        if (adding && columns.empty()) { if (!query.exec("INSERT INTO main." + quote(source_) + " DEFAULT VALUES")) queryFailure(query); }
        else if (!columns.empty()) {
            require(query.prepare(adding ? "INSERT INTO main." + quote(source_) + " (" + columns.join(',')
                        + ") VALUES (" + values.join(',') + ")"
                    : "UPDATE main." + quote(source_) + " SET " + assignments.join(',') + " WHERE "+data_->rowIdentity+"=?"+queryPredicate()+observed+" RETURNING "+data_->rowIdentity),
                    "DAO: Update prepare failed");
            for (const int i : indices) query.addBindValue(pending_[i]);
            if (!adding){query.addBindValue(id);for(const auto& value:originalValues)query.addBindValue(value);}
            if (!query.exec()) queryFailure(query);
            if(adding) require(query.numRowsAffected() == 1, "DAO: Insert failed or record changed");
            else {
                if(!query.next()){if(query.lastError().isValid())queryFailure(query);throw VbaRuntimeError(3197,"DAO: Record changed during Edit; CancelUpdate and Requery required");}
                id=query.value(0);
                require(!query.next(),"DAO: Update returned multiple identities");
                if(query.lastError().isValid()) queryFailure(query);
            }
        } else {
            // Even a no-change Update cannot falsely mark a stale edit as saved.
            if(!query.prepare("SELECT 1 FROM main."+quote(source_)+" WHERE "+data_->rowIdentity+"=?"+queryPredicate()+observed))queryFailure(query);
            query.addBindValue(id);for(const auto& value:originalValues)query.addBindValue(value);
            if(!query.exec())queryFailure(query);
            if(!query.next()){if(query.lastError().isValid())queryFailure(query);throw VbaRuntimeError(3197,"DAO: Record changed during Edit; CancelUpdate and Requery required");}
            query.finish();
        }
        // QSQLITE's QVariant lastInsertId can be null for the valid rowid zero.
        // Read the actual connection value without treating zero as absence.
        if (adding) id=QVariant::fromValue<qlonglong>(sqlite3_last_insert_rowid(data_->workspace->connection));
        if(adding&&formAdding_)queryWhere_=data_->rowIdentity+"="+QString::number(id.toLongLong());
        if(!adding && position_>=0 && position_<data_->ids.size()) data_->ids[position_]=id;
        mode_ = Mode::Browse; pending_.clear(); editObservation_.reset(); changed_.clear(); chunkFields_.clear();
        reload(false);
        const auto modifiedPosition=data_->ids.indexOf(id);
        if(modifiedPosition>=0) lastModified_=bookmarkAt(modifiedPosition); else lastModified_.reset();
        const auto previousPosition=previousCurrent.isNull() ? -1 : data_->ids.indexOf(previousCurrent);
        deleted_.reset();emptyBoundary_=0;position_=adding && previousPosition>=0 ? previousPosition : modifiedPosition;
        if(tracksPopulation() && modifiedPosition>=0)
            data_->populatedBookmarks.insert(data_->bookmarks[modifiedPosition]);
        if(position_>=0)populateThrough(position_);
    }
    std::shared_ptr<RecordsetData> data_{std::make_shared<RecordsetData>()};
    QSqlDatabase db_;
    QString source_,indexName_;
    std::optional<QString> openingName_;
    QMap<QString,QVariant> bindings_;
    bool table_{}, readOnly_{}, strictReadOnly_{}, closed_{}, frozen_{},noMatch_{},cloneCounted_{},queryBased_{},joinedProjection_{},catalogued_{};
    std::optional<int> recordsetType_; // Opening kind, independent of write capability; unknown for host-only frozen adapters.
    std::optional<int> frozenReportedType_; // Form metadata only; does not change frozen cursor operations.
    std::optional<quint64> tableGeneration_;
    std::optional<qlonglong> authorSchemaVersion_;
    std::optional<qlonglong> formRow_;bool formAdding_{};
    QSet<QString> formWritableFields_;QStringList formKeyFields_,formKeyNames_,formStableSortFields_;QVariantList formKeyValues_,formStableSortValues_;QString formMembershipPredicate_;
    std::optional<VbaValue> lastModified_;
    std::optional<QPair<QVariant,QVariant>> deleted_;
    int emptyBoundary_{};
    struct EditObservation {QVariant id;quint64 token;QVariantList values;};
    std::optional<EditObservation> editObservation_;
    QVariantList pending_;
    QSet<int> changed_,chunkFields_;
    qsizetype position_{};
    Mode mode_{Mode::Browse};
    AccessQueryPlan queryPlan_;
    std::optional<QMap<QString,QVariant>> exactReadParameters_;
    QString queryDefinitionSource_;
    QString filter_,sort_,queryWhere_;
    QStringList queryOrdering_,queryProjection_,queryOutputNames_;
    std::weak_ptr<VbaObject> fields_;
    QMap<QString,std::weak_ptr<Field>> fieldObjects_;
};
class Fields final : public VbaObject {
public:
    std::string_view className() const override { return "Fields"; }
    bool isNativeType(std::string_view type) const override { return type.starts_with("dao.") && type.substr(4)==lower(className()); }
    explicit Fields(std::shared_ptr<Recordset> owner) : owner_(std::move(owner)) {}
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        if(lower(name)=="item") return VbaArgumentSignature{{"Index"},1}; return {};
    }
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        const auto key = lower(name);
        if(key=="count") {
            if(!args.empty()) throw VbaRuntimeError(450,"DAO: Fields.Count takes no arguments");
            return integerCount(owner_->fieldNames().size());
        }
        if(key=="item") {
            if(args.size()!=1 || args[0].kind==VbaValue::Kind::Missing) throw VbaRuntimeError(450,"DAO: Fields.Item requires one index");
            return owner_->member("Fields",args);
        }
        throw VbaRuntimeError(438,"DAO: Fields member unsupported");
    }
    VbaValue item(std::string_view name) override { return owner_->member("Fields",{VbaValue::string(std::string(name))}); }
    void assignIndexedMember(std::string_view name,const std::vector<VbaValue>& args,const VbaValue& value) override {
        if(lower(name)!="item") throw VbaRuntimeError(438,"DAO: Indexed Fields property unsupported");
        if(args.size()!=1) throw VbaRuntimeError(450,"DAO: Fields assignment requires one index");
        owner_->member("Fields",args).object->assign("Value",value);
    }
    std::vector<VbaValue> enumerate() override {
        std::vector<VbaValue> values;
        for (const auto& name : owner_->fieldNames())
            values.push_back(owner_->member("Fields",{VbaValue::string(name.toStdString())}));
        return values;
    }
private:
    std::shared_ptr<Recordset> owner_;
};
VbaValue fieldCollection(std::shared_ptr<Recordset> owner) {
    return VbaValue::reference(std::make_shared<Fields>(std::move(owner)));
}

VbaValue Field::member(std::string_view name, const std::vector<VbaValue>& args) {
    if(lower(name)=="properties") {const auto field=std::make_shared<Field>(owner_,name_);auto properties=makeNativeFieldProperties([owner=owner_] {return owner->propertySchema();},name_,{},[field,owner=owner_](std::string_view key) {
        // The snapshot may also back a live editable form facade. It
        // does not describe the current transient editor's writable state.
        if(owner->frozenProperties()&&lower(key)=="dataupdatable")throw VbaRuntimeError(3251,"DAO: Live editor state is not captured field metadata");
        return field->member(key,{});});if(args.empty() || (args.size()==1 && args[0].kind==VbaValue::Kind::Missing)) return VbaValue::reference(properties);return properties->member("Item",args);}
    if(lower(name)=="appendchunk") {
        if(args.size()!=1) throw VbaRuntimeError(450,"Field.AppendChunk requires Val");
        owner_->appendBinaryChunk(name_,args[0]); return {};
    }
    if(lower(name)=="getchunk") {
        if(args.size()!=2) throw VbaRuntimeError(450,"Field.GetChunk requires Offset and Bytes");
        return owner_->binaryChunk(name_,args[0],args[1]);
    }
    if(lower(name)=="iscomplex") {
        if(!args.empty()) throw VbaRuntimeError(450,"Field.IsComplex takes no arguments");
        return VbaValue::logical(owner_->declaredFieldType(name_).asNumber()==101);
    }
    if(lower(name)=="dataupdatable") {
        if(!args.empty()) throw VbaRuntimeError(450,"Field.DataUpdatable takes no arguments");
        return owner_->fieldDataUpdatable(name_);
    }
    if(lower(name)=="attributes") {
        if(!args.empty()) throw VbaRuntimeError(450,"Field.Attributes takes no arguments");
        return owner_->fieldAttributes(name_);
    }
    if(lower(name)=="fieldsize") {
        if(!args.empty()) throw VbaRuntimeError(450,"Field.FieldSize requires no arguments");
        return owner_->fieldSize(name_);
    }
    if(lower(name)=="sourcefield" || lower(name)=="sourcetable") {
        if(!args.empty()) throw VbaRuntimeError(450,"Field source property takes no arguments");
        return owner_->fieldOrigin(name_,lower(name)=="sourcetable");
    }
    if(lower(name)=="ordinalposition") {
        if(!args.empty()) throw VbaRuntimeError(450,"Field.OrdinalPosition requires no arguments");
        return owner_->fieldOrdinal(name_);
    }
    if(lower(name)=="required" || lower(name)=="allowzerolength") {
        if(!args.empty()) throw VbaRuntimeError(450,"Field schema property requires no arguments");return owner_->schemaFieldBoolean(name_,lower(name)=="allowzerolength");
    }
    if(lower(name)=="validationrule" || lower(name)=="validationtext") {if(!args.empty()) throw VbaRuntimeError(450,"Field validation property requires no arguments");return owner_->schemaFieldValidation(name_,lower(name)=="validationtext");}
    if(lower(name)=="defaultvalue") {
        if(!args.empty()) throw VbaRuntimeError(450,"Field.DefaultValue requires no arguments");
        return owner_->defaultExpression(name_);
    }
    if(lower(name)=="size") {
        if(!args.empty()) throw VbaRuntimeError(450,"Field.Size requires no arguments");
        return owner_->definitionFieldSize(name_);
    }
    if(lower(name)=="type") {
        if(!args.empty()) throw VbaRuntimeError(450,"Field.Type requires no arguments");
        return owner_->declaredFieldType(name_);
    }
    require(args.empty(), "DAO: Unexpected field arguments");
    if (lower(name) == "value") return owner_->value(name_);
    if (lower(name) == "name") {
        (void)owner_->fieldType(name_);
        return VbaValue::string(name_.toUtf8().toStdString());
    }
    throw std::runtime_error("DAO: Unknown Field member");
}
void Field::assign(std::string_view name, const VbaValue& value) {
    if(lower(name)=="validationrule" || lower(name)=="validationtext") {(void)owner_->schemaFieldValidation(name_,lower(name)=="validationtext");throw VbaRuntimeError(383,"Recordset field validation properties are read-only");}
    if(lower(name)=="required" || lower(name)=="allowzerolength") {(void)owner_->schemaFieldBoolean(name_,lower(name)=="allowzerolength");throw VbaRuntimeError(383,"Recordset schema field property is read-only");}
    if(lower(name)=="defaultvalue") { (void)owner_->fieldType(name_); throw VbaRuntimeError(383,"Recordset Field.DefaultValue is read-only"); }
    if(lower(name)=="size") { (void)owner_->fieldType(name_); throw VbaRuntimeError(383,"Field.Size is read-only"); }
    if(lower(name)=="dataupdatable") {(void)owner_->fieldDataUpdatable(name_);throw VbaRuntimeError(383,"Field.DataUpdatable is read-only");}
    if(lower(name)=="attributes") {
        (void)owner_->fieldAttributes(name_);
        throw VbaRuntimeError(383,"Recordset Field.Attributes is read-only");
    }
    if(lower(name)=="fieldsize") { (void)owner_->fieldSize(name_); throw VbaRuntimeError(383,"FieldSize is read-only"); }
    if(lower(name)=="ordinalposition") { (void)owner_->fieldOrdinal(name_); throw VbaRuntimeError(383,"Recordset Field.OrdinalPosition is read-only"); }
    if(lower(name)=="sourcefield" || lower(name)=="sourcetable") { (void)owner_->fieldType(name_); throw VbaRuntimeError(383,"Field source metadata is read-only"); }
    if(lower(name)=="type") { (void)owner_->fieldType(name_); throw VbaRuntimeError(383,"Field.Type is read-only"); }
    require(lower(name) == "value", "DAO: Field property is read-only");
    owner_->set(name_, value);
}
// Callers own a surrounding mutation savepoint; no QtGui dependency.
bool checkedDatasheetPageCatalog(QSqlDatabase db) {
    QSqlQuery query(db);if(!query.exec("SELECT type FROM main.sqlite_schema WHERE name='_la_datasheet_page_setup'")) queryFailure(query);if(!query.next()) return false;if(query.value(0).toString()!="table" || query.next()) throw VbaRuntimeError(3251,"DAO: Datasheet page catalog invalid");query.finish();
    if(!query.exec("PRAGMA main.table_info('_la_datasheet_page_setup')")) queryFailure(query);const QStringList shape{"kind","name","layout"};int count=0;while(query.next()) {if(count>=3 || query.value(1).toString()!=shape[count] || query.value(2).toString().toUpper()!="TEXT" || query.value(3).toInt()!=1 || query.value(5).toInt()!=(count<2 ? count+1 : 0)) throw VbaRuntimeError(3251,"DAO: Datasheet page catalog shape invalid");++count;}if(count!=3) throw VbaRuntimeError(3251,"DAO: Datasheet page catalog shape invalid");return true;
}
void removeDatasheetPageCatalog(QSqlDatabase db,const QString& kind,const QString& name) {
    if(!checkedDatasheetPageCatalog(db)) return;QSqlQuery query(db);query.prepare("DELETE FROM main._la_datasheet_page_setup WHERE kind=? AND name=?");query.addBindValue(kind);query.addBindValue(name.toCaseFolded());if(!query.exec()) queryFailure(query);
}
void renameDatasheetPageCatalog(QSqlDatabase db,const QString& kind,const QString& oldName,const QString& newName) {
    if(!checkedDatasheetPageCatalog(db)) return;QSqlQuery query(db);
    const auto oldKey=oldName.toCaseFolded(),newKey=newName.toCaseFolded();if(oldKey==newKey) return;
    query.prepare("SELECT 1 FROM main._la_datasheet_page_setup WHERE kind=? AND name=?");query.addBindValue(kind);query.addBindValue(newKey);if(!query.exec()) queryFailure(query);if(query.next()) throw VbaRuntimeError(3251,"DAO: Target datasheet page settings already exist");query.finish();
    query.prepare("UPDATE main._la_datasheet_page_setup SET name=? WHERE kind=? AND name=?");query.addBindValue(newKey);query.addBindValue(kind);query.addBindValue(oldKey);if(!query.exec()) queryFailure(query);
}
void copyDatasheetPageCatalog(QSqlDatabase db,const QString& kind,const QString& oldName,const QString& newName) {
    if(!checkedDatasheetPageCatalog(db)) return;QSqlQuery query(db);
    const auto oldKey=oldName.toCaseFolded(),newKey=newName.toCaseFolded();
    query.prepare("SELECT 1 FROM main._la_datasheet_page_setup WHERE kind=? AND name=?");query.addBindValue(kind);query.addBindValue(newKey);
    if(!query.exec()) queryFailure(query);if(query.next()) throw VbaRuntimeError(3251,"DAO: Target datasheet page settings already exist");query.finish();
    query.prepare("SELECT layout FROM main._la_datasheet_page_setup WHERE kind=? AND name=?");query.addBindValue(kind);query.addBindValue(oldKey);
    if(!query.exec()) queryFailure(query);if(!query.next()) return;
    const auto raw=query.value(0).toString();if(raw.size()>8192 || !QJsonDocument::fromJson(raw.toUtf8()).isObject() || query.next()) throw VbaRuntimeError(3251,"DAO: Source datasheet page settings invalid");query.finish();
    // The headless DAO layer copies the checked stored document verbatim;
    // the actual Qt page-layout reader still validates printable geometry.
    query.prepare("INSERT INTO main._la_datasheet_page_setup(kind,name,layout) VALUES(?,?,?)");query.addBindValue(kind);query.addBindValue(newKey);query.addBindValue(raw);
    if(!query.exec() || query.numRowsAffected()!=1) queryFailure(query);
}
// The Access 11 bridge hashes the exact UTF-8 QueryDef.SQL bytes while
// reading its DAO Type, without executing the query. A named imported
// query may use that evidence only for the same source database and SQL.
struct ImportedQueryIdentity {QString sourceHash;QByteArray sqlHash;};
std::optional<ImportedQueryIdentity> importedQueryIdentity(QSqlDatabase db,const QString& name,const QString& source) {
    QSqlQuery query(db);
    if(!query.prepare("SELECT name,status,format,source_sha256,source_bytes FROM main._la_access_artifacts WHERE kind='query' AND name=? COLLATE NOCASE LIMIT 2"))return {};
    query.addBindValue(name);if(!query.exec()||!query.next())return {};
    const auto actualName=query.value(0).toString(),status=query.value(1).toString(),format=query.value(2).toString(),hash=query.value(3).toString().toLower();
    const auto bytes=query.value(4).toByteArray();
    if(query.next()||query.lastError().isValid()||actualName!=name||status!="source_only"||format!="access-query-sql"||
        !QRegularExpression("^[0-9a-f]{64}$").match(hash).hasMatch()||bytes.isEmpty()||bytes!=source.toUtf8()||
        QString::fromUtf8(bytes).toUtf8()!=bytes)return {};
    return ImportedQueryIdentity{hash,QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()};
}
// Only the immutable SQL copy created from a proven imported source
// may borrow that source's exact QueryDef metadata. The archive is checked
// again, not trusted from the native JSON provenance alone.
struct OriginalQueryMetadataWitness {QString name;ImportedQueryIdentity identity;};
std::optional<OriginalQueryMetadataWitness> copiedQueryMetadataWitness(QSqlDatabase db,const QString& name,const QString& source) {
    QSqlQuery query(db);
    if(!query.prepare("SELECT name,definition FROM main._la_objects WHERE kind='query' AND name=? COLLATE NOCASE LIMIT 2"))return {};
    query.addBindValue(name);if(!query.exec()||!query.next())return {};
    const auto canonical=query.value(0).toString();const auto encoded=query.value(1).toByteArray();
    if(query.next()||query.lastError().isValid()||canonical!=name||encoded.size()>17*1024*1024)return {};
    query.finish();
    QJsonParseError error;const auto document=QJsonDocument::fromJson(encoded,&error);
    if(error.error!=QJsonParseError::NoError||!document.isObject())return {};
    const auto definition=document.object();
    const auto sql=definition.value("sql"),origin=definition.value("imported_query_origin");
    if(!sql.isString()||sql.toString()!=source||!origin.isObject())return {};
    const auto provenance=origin.toObject();
    const auto originalName=provenance.value("name").toString();
    const auto sourceHash=provenance.value("source_sha256").toString();
    const auto sqlHash=provenance.value("sql_sha256").toString().toLatin1();
    const bool overlay=definition.contains("imported_query_overlay");
    if(originalName.isEmpty()||(!overlay&&originalName.compare(name,Qt::CaseInsensitive)==0)||
        (overlay&&(originalName!=name||!matchesImportedQueryOverlay(db,name,definition)))||
        !QRegularExpression("^[0-9a-f]{64}$").match(sourceHash).hasMatch()||
        sqlHash!=QCryptographicHash::hash(source.toUtf8(),QCryptographicHash::Sha256).toHex())return {};
    // SQLite NOCASE is narrower than the navigator's Unicode comparison.
    // Refuse to borrow from an ambiguous original, even if an extra case
    // variant does not appear in the indexed SQLite identity lookup.
    if(!query.exec("SELECT name FROM main._la_access_artifacts WHERE kind='query'"))return {};
    int rows=0,matches=0;
    while(query.next()) {
        if(++rows>1000000)return {};
        if(query.value(0).toString().compare(originalName,Qt::CaseInsensitive)==0)++matches;
    }
    if(query.lastError().isValid()||matches!=1)return {};
    query.finish();
    const auto actual=importedQueryIdentity(db,originalName,source);
    if(!actual||actual->sourceHash!=sourceHash||actual->sqlHash!=sqlHash)return {};
    if(!overlay)try {
        QString canonicalSource;bool ownedSource=false;
        if(accessQuerySource(db,originalName,&canonicalSource,&ownedSource)!=source || ownedSource || canonicalSource!=originalName)return {};
    } catch(const std::exception&) {return {};}
    return OriginalQueryMetadataWitness{originalName,*actual};
}
std::optional<QJsonObject> provenImportedQueryMetadata(QSqlDatabase db,const QString& name,const QString& source,const ImportedQueryIdentity& expected) {
    const auto current=importedQueryIdentity(db,name,source);
    if(!current||current->sourceHash!=expected.sourceHash||current->sqlHash!=expected.sqlHash)return {};
    QSqlQuery query(db);
    if(!query.prepare("SELECT status,format,source_bytes FROM main._la_access_artifacts WHERE kind='query_metadata' AND name='(DAO query fields)' AND source_sha256=? COLLATE NOCASE LIMIT 2"))return {};
    query.addBindValue(expected.sourceHash);if(!query.exec()||!query.next())return {};
    const auto status=query.value(0).toString(),format=query.value(1).toString();const auto bytes=query.value(2).toByteArray();
    if(query.next()||query.lastError().isValid()||status!="metadata_only"||format!="access-dao-field-metadata"||bytes.isEmpty()||bytes.size()>10000000)return {};
    QJsonParseError error;const auto document=QJsonDocument::fromJson(bytes,&error);
    if(error.error!=QJsonParseError::NoError||!document.isObject())return {};
    const auto object=document.object();const auto executed=object.value("records_executed");
    const auto rows=object.value("queries");
    if(object.value("format").toString()!="linaccess-access-query-fields-v1"||!executed.isBool()||executed.toBool()||!rows.isArray()||rows.toArray().size()>10000)return {};
    std::optional<QJsonObject> result;bool matched=false;
    for(const auto& item:rows.toArray()) {
        if(!item.isObject())return {};
        const auto row=item.toObject();const auto queryName=row.value("name");
        if(!queryName.isString()||queryName.toString().isEmpty())return {};
        if(queryName.toString().compare(name,Qt::CaseInsensitive)!=0)continue;
        if(matched||queryName.toString()!=name)return {};
        matched=true;const auto scope=row.value("status").toString();
        if(scope!="metadata_only"&&scope!="partial_metadata"&&scope!="not_inspected_nonlocal_or_action")return {};
        if(row.value("sql_sha256").toString().toLatin1().toLower()!=expected.sqlHash)return {};
        const auto value=row.value("query_type");if(!value.isDouble())return {};
        const auto code=value.toInt(-1);
        static const QSet<int> daoTypes{0,16,32,48,64,80,96,112,128,144,160,224,240};
        if(!daoTypes.contains(code)||value.toDouble()!=code)return {};
        result=row;
    }
    return result;
}
std::optional<int> provenImportedQueryType(QSqlDatabase db,const QString& name,const QString& source,const ImportedQueryIdentity& expected) {
    const auto metadata=provenImportedQueryMetadata(db,name,source,expected);
    if(!metadata)return {};
    return metadata->value("query_type").toInt();
}
// Only a complete, nonempty Access 11 Fields snapshot is authoritative.
// Empty or partial snapshots never suppress a working native inference.
std::optional<QVector<TableSchemaColumn>> provenImportedQueryFields(QSqlDatabase db,const QString& name,const QString& source,const ImportedQueryIdentity& expected) {
    const auto metadata=provenImportedQueryMetadata(db,name,source,expected);
    if(!metadata||metadata->value("status").toString()!="metadata_only")return {};
    const int queryType=metadata->value("query_type").toInt(-1);
    if(queryType!=0&&queryType!=16&&queryType!=128)return {};
    const auto fields=metadata->value("fields");
    if(!fields.isArray()||fields.toArray().isEmpty()||fields.toArray().size()>32767)return {};
    QVector<TableSchemaColumn> columns;QSet<QString> seen;
    static const QSet<int> daoTypes{1,2,3,4,5,6,7,8,9,10,11,12,15,16,17,18,19,20,21,22,23};
    for(const auto& item:fields.toArray()) {
        if(!item.isObject())return {};
        const auto row=item.toObject();
        const auto name=row.value("name"),type=row.value("dao_type"),size=row.value("size"),table=row.value("source_table"),field=row.value("source_field");
        const auto label=name.toString();const int code=type.toInt(-1),length=size.toInt(-1);
        if(!name.isString()||label.isEmpty()||label.contains(QChar(0))||seen.contains(label.toCaseFolded())||
            !type.isDouble()||type.toDouble()!=code||!daoTypes.contains(code)||
            !size.isDouble()||size.toDouble()!=length||length<0||
            !table.isString()||!field.isString()||table.toString().contains(QChar(0))||field.toString().contains(QChar(0)))return {};
        seen.insert(label.toCaseFolded());
        TableSchemaColumn column;column.name=label;column.sourceType=code;column.provenQuerySize=length;
        column.fieldOrigin={table.toString(),field.toString()};column.provenQueryOrigin=true;
        columns.append(std::move(column));
    }
    return columns;
}

// A complete, matching original DAO Fields snapshot identifies the intended
// computed output storage. Apply it only to direct projections with proven
// native ordinary numeric types. Matching integral/floating/Boolean outputs
// receive the same checked new field storage as other witnessed make-tables;
// a proven ordinary DOUBLE may additionally be converted to Currency ticks.
QVector<MakeTableFieldStorage> applyImportedMakeTableOutputTypes(QSqlDatabase db,AccessMakeTableSource& select,bool& applied) {
    applied=false;
    if(!select.savedNumeric)return {};
    const auto& witness=*select.savedNumeric;
    const auto identity=importedQueryIdentity(db,witness.name,witness.sql);
    if(!identity)return {};
    const auto fields=provenImportedQueryFields(db,witness.name,witness.sql,*identity);
    if(!fields||fields->size()!=witness.sourceColumns.size()||witness.fields.size()!=select.columns.size()||
       witness.storageTypes.size()!=select.columns.size()||witness.physicalOrigins.size()!=select.columns.size())return {};
    for(qsizetype i=0;i<fields->size();++i)if(fields->at(i).name!=witness.sourceColumns[i])return {};
    const QMap<QString,QPair<int,int>> expected{{"BOOLEAN",{1,1}},{"INTEGER1",{2,1}},{"INTEGER2",{3,2}},
        {"INTEGER4",{4,4}},{"SINGLE_REAL",{6,4}},{"DOUBLE",{7,8}}};
    QStringList values;QSet<QString> labels;bool foundAny=false,addedOrigin=false;
    auto types=select.types;
    auto origins=select.directOrigins;if(origins.isEmpty())origins.resize(select.columns.size());
    if(origins.size()!=select.columns.size())return {};
    QMap<QString,QVector<TableSchemaColumn>> schemas;
    const QMap<int,int> fixedSizes{{1,1},{2,1},{3,2},{4,4},{6,4},{7,8}};
    QVector<MakeTableFieldStorage> storage(select.columns.size());
    for(qsizetype i=0;i<select.columns.size();++i) {
        const auto name=select.columns[i],key=name.toCaseFolded();
        if(name.isEmpty()||labels.contains(key))return {};
        labels.insert(key);
        auto expression=quote(name);
        const auto found=std::find_if(fields->cbegin(),fields->cend(),[&](const auto& field){return field.name==witness.fields[i];});
        const auto origin=witness.physicalOrigins[i];
        // Complete Access 11 receipt must identify the same underlying
        // field, type and size. The normal direct storage builder will
        // separately check physical backing and never inherit a Counter.
        if(found!=fields->cend()&&!origin.first.isEmpty()&&origins[i].first.isEmpty()&&found->fieldOrigin==origin&&
           (found->sourceType==10||fixedSizes.contains(found->sourceType))&&
           !origin.first.startsWith("_la_",Qt::CaseInsensitive)&&!origin.first.startsWith("sqlite_",Qt::CaseInsensitive)) {
            if(!schemas.contains(origin.first))try {schemas.insert(origin.first,readTableSchemaColumns(db,origin.first));}
                catch(const VbaRuntimeError& error) {if(error.number==3146||error.number==3035)throw;schemas.insert(origin.first,{});}
            for(const auto& column:schemas.value(origin.first))if(column.name==origin.second&&column.sourceType==found->sourceType&&column.generatorAttributes<0) {
                const auto size=column.sourceType==10?column.sourceSize:fixedSizes.value(column.sourceType,-1);
                if(size>0&&found->provenQuerySize==size){origins[i]=origin;addedOrigin=true;}
            }
        }
        const auto input=witness.storageTypes[i];
        const auto outerType=types.value(i)=="BOOL"?QString("BOOLEAN"):types.value(i);
        if(expected.contains(input)&&(outerType.isEmpty()||outerType==input)) {
            if(found!=fields->cend()&&found->fieldOrigin.first.isEmpty()&&found->fieldOrigin.second.isEmpty()) {
                const auto matching=expected.value(input);
                if(input=="DOUBLE"&&found->sourceType==5&&found->provenQuerySize==8) {
                    expression="linaccess_jet_currency_field_store('CURRENCY_TICKS','DOUBLE',"+expression+")";
                    types[i]="CURRENCY_TICKS";foundAny=true;
                }else if(found->sourceType==matching.first&&found->provenQuerySize==matching.second) {
                    const auto field=intrinsicMakeTableField(matching.first,matching.second,name);
                    if(field.declaration!=input)return {};
                    expression="linaccess_jet_field_store('"+input+"',"+expression+")";
                    types[i]=input;storage[i]=field;foundAny=true;
                }
            }
        }
        values.append(expression+" AS "+quote(name));
    }
    if(addedOrigin)select.directOrigins=std::move(origins);
    if(!foundAny)return {};
    auto sql=select.sql.trimmed();if(sql.endsWith(';'))sql.chop(1);
    select.sql="SELECT "+values.join(',')+" FROM ("+sql+") AS "+quote("__la_made_numeric");
    select.types=std::move(types);applied=true;
    return storage;
}
struct QueryParameterInfo {
    QString name;
    int type{-1};
    bool bindable{};
    bool original{};
    bool originalOverride{};
    QString bindingIdentity;
    bool operator==(const QueryParameterInfo&) const=default;
};
int compiledParameterType(const QString& type) {
    static const QMap<QString,int> types{{"boolean",1},{"yesno",1},{"byte",2},
        {"short",3},{"integer",4},{"long",4},{"currency",5},{"single",6},{"double",7},
        {"date",8},{"datetime",8},{"text",10},{"varchar",10},{"char",10}};
    return types.value(type,-1);
}
std::optional<QVector<QueryParameterInfo>> provenImportedQueryParameters(QSqlDatabase db,const QString& name,const QString& source,const ImportedQueryIdentity& expected) {
    const auto metadata=provenImportedQueryMetadata(db,name,source,expected);
    if(!metadata||metadata->value("status").toString()!="metadata_only")return {};
    const int queryType=metadata->value("query_type").toInt(-1);
    if(queryType!=0&&queryType!=16&&queryType!=128)return {};
    const auto parameters=metadata->value("parameters");
    if(!parameters.isArray()||parameters.toArray().isEmpty()||parameters.toArray().size()>32767)return {};
    QVector<QueryParameterInfo> result;QSet<QString> seen;
    static const QSet<int> daoTypes{1,2,3,4,5,6,7,8,9,10,11,12,15,16,17,18,19,20,21,22,23};
    for(const auto& item:parameters.toArray()) {
        if(!item.isObject())return {};
        const auto row=item.toObject();const auto name=row.value("name"),type=row.value("dao_type");
        const auto label=name.toString();const int code=type.toInt(-1);
        if(!name.isString()||label.isEmpty()||label.contains(QChar(0))||seen.contains(label.toCaseFolded())||
            !type.isDouble()||type.toDouble()!=code||!daoTypes.contains(code))return {};
        seen.insert(label.toCaseFolded());result.append({label,code,false,true});
    }
    return result;
}

struct OriginalParameterBindingPlan {
    AccessQueryPlan inner;
    std::optional<AccessSavedProjection> projection;
    QString identity;
    bool readOnlyProjection{};
};

class QueryDefinition;
VbaValue nativeQueryCatalogProperties(std::shared_ptr<VbaObject> owner,std::weak_ptr<VbaObject>& cache,
                                      bool parameter,const std::vector<VbaValue>& args);
class QueryParameter final : public VbaObject,public std::enable_shared_from_this<QueryParameter> {
public:
    std::string_view className() const override { return "Parameter"; }
    bool isNativeType(std::string_view type) const override { return type.starts_with("dao.") && type.substr(4)==lower(className()); }
    QueryParameter(std::shared_ptr<QueryDefinition> query, QueryParameterInfo info,quint64 generation) : query_(std::move(query)), info_(std::move(info)),generation_(generation) {}
    bool matches(const QueryParameterInfo& info) const {return info_==info;}
    bool hasScalarDefault() const override { return true; }
    VbaValue scalarValue() override { return member("Value",{}); }
    void assignDefaultMember(const std::vector<VbaValue>& args,const VbaValue& value) override {
        if(!args.empty()) throw VbaRuntimeError(450,"DAO scalar default assignment takes no indices");
        assign("Value",value);
    }
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        if(lower(name)=="properties")return VbaArgumentSignature{{"Index"},0};
        return {};
    }
    VbaValue member(std::string_view name, const std::vector<VbaValue>& args) override;
    void assign(std::string_view name, const VbaValue& value) override;
    void assignIndexedMember(std::string_view name,const std::vector<VbaValue>& args,const VbaValue& value) override {
        if(lower(name)!="properties")throw VbaRuntimeError(438,"DAO: Indexed Parameter assignment unsupported");
        if(args.size()!=1||args[0].kind==VbaValue::Kind::Missing)throw VbaRuntimeError(450,"DAO: Parameter property assignment requires one name");
        member("Properties",args).object->assign("Value",value);
    }
private:
    std::weak_ptr<VbaObject> properties_;
    std::shared_ptr<QueryDefinition> query_;
    QueryParameterInfo info_;
    quint64 generation_{};
};
class QueryParameters;
class QueryDefinition final : public VbaObject, public std::enable_shared_from_this<QueryDefinition> {
public:
    std::string_view className() const override { return "QueryDef"; }
    bool isNativeType(std::string_view type) const override { return type.starts_with("dao.") && type.substr(4)==lower(className()); }
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        const auto key=lower(name);
        if (key=="fields" || key=="parameters" || key=="properties") return VbaArgumentSignature{{"Index"},0};
        if (key=="openrecordset") return VbaArgumentSignature{{"Type","Options","LockEdit"},0};
        if (key=="execute") return VbaArgumentSignature{{"Options"},0};
        return {};
    }
    QueryDefinition(QSqlDatabase db, QString source,QString name={},bool owned=false)
        : db_(std::move(db)), source_(std::move(source)),name_(std::move(name)),owned_(owned),workspace_(workspaceState(db_)) {
        if(!name_.isEmpty()) namedGeneration_=workspace_->queryGenerations.value(name_.toCaseFolded());
        if(!owned_&&!name_.isEmpty()) importedIdentity_=importedQueryIdentity(db_,name_,source_);
        try {plan_=source_.trimmed().isEmpty()?AccessQueryPlan{}:compileAccessQuery(source_);}
        catch(const std::exception&) {
            // Metadata inspection of a proven original query does not
            // require backend support for its SQL. Preserve the exact
            // compiler refusal for every execution/plan-dependent member.
            const auto witness=metadataWitness();
            if(!witness||!provenImportedQueryType(db_,witness->name,source_,witness->identity))throw;
            planFailure_=std::current_exception();
        }
    }
    VbaValue member(std::string_view name, const std::vector<VbaValue>& args) override {
        refresh();
        const auto key = lower(name);
        if(planFailure_&&key!="type"&&key!="name"&&key!="sql"&&key!="close"&&key!="fields"&&key!="parameters"&&key!="properties")std::rethrow_exception(planFailure_);
        if(key=="properties")return nativeQueryCatalogProperties(shared_from_this(),properties_,false,args);
        if(key=="fields") {
            auto collection=fields();
            return args.empty() || (args.size()==1 && args[0].kind==VbaValue::Kind::Missing)
                ? VbaValue::reference(collection) : collection->member("Item",args);
        }
        if (key == "parameters") {
            auto collection=parameters();
            return args.empty() || (args.size()==1 && args[0].kind==VbaValue::Kind::Missing)
                ? VbaValue::reference(collection) : collection->member("Item",args);
        }
        if (key == "openrecordset") {
            if(plan_.sql.isEmpty()) throw VbaRuntimeError(3251,"DAO: QueryDef SQL is not set");
            if(args.size()>3) throw VbaRuntimeError(450,"DAO: Too many QueryDef OpenRecordset arguments");
            const int mode=nativeRecordsetMode(args,0);bool readOnly=nativeRecordsetReadOnly(args,1,mode);
            require(plan_.sql.trimmed().startsWith("SELECT ",Qt::CaseInsensitive),"DAO: SELECT QueryDef required");
            if(mode==1) throw VbaRuntimeError(3251,"DAO: QueryDef cannot open a table-type Recordset");
            auto executionPlan=plan_;auto executionValues=values_;
            if(!originalOverrideValues_.isEmpty()) {
                const auto infos=parameterInfo();
                QVector<QueryParameterInfo> overrides;
                for(const auto& info:infos)if(info.originalOverride)overrides.append(info);
                if(overrides.size()!=1||originalOverrideValues_.size()!=1||
                   !originalOverrideValues_.contains(overrides.front().name.toCaseFolded())||
                   overrides.front().bindingIdentity!=originalOverrideIdentity_)
                    throw VbaRuntimeError(3251,"DAO: Explicit original parameter evidence changed");
                const auto& original=overrides.front();
                const auto overridePlan=infos.size()==1?originalParameterBindingPlan(original.name):originalCompoundBindingPlan(original.name);
                if(!overridePlan||overridePlan->identity!=originalOverrideIdentity_)throw VbaRuntimeError(3251,"DAO: Original parameter binding unavailable");
                executionPlan=overridePlan->projection?bindSavedProjection(db_,*overridePlan->projection,overridePlan->inner):overridePlan->inner;
                readOnly |= overridePlan->readOnlyProjection;
                if(executionPlan.parameters.isEmpty()||executionPlan.parameters.size()!=infos.size())
                    throw VbaRuntimeError(3251,"DAO: Explicit original parameter plan changed");
                if(infos.size()==1)executionValues.clear();
                executionValues.insert(executionPlan.parameters.front().name.toCaseFolded(),originalOverrideValues_.value(original.name.toCaseFolded()));
            }
            // Imported override/recovery plans are intentionally not promoted
            // to writes. Only native owned and temporary query definitions
            // may request the independent typed parameter write proof.
            const bool authored=originalOverrideValues_.isEmpty()&&(owned_||name_.isEmpty());
            const auto* editableValues=authored&&!readOnly&&mode==2&&!executionPlan.parameters.isEmpty()?&executionValues:nullptr;
            QMap<QString,QVariant> bindings;const QMap<QString,QVariant>* exactValues=nullptr;
            try{bindings=bindAccessQueryParameters(executionPlan,executionValues);}
            catch(const VbaRuntimeError& error){
                // Only the specifically unsupported REAL Currency range in an
                // authored direct physical query may use this independent
                // exact binding proof. Other query/compiler refusals stand.
                if(!authored||(mode!=2&&mode!=4)||error.number!=3251)throw;
                bool fullRangeCurrency=false;
                for(const auto& parameter:executionPlan.parameters)if(parameter.type=="currency"&&!parameter.currencyTicks&&parameter.direct&&!parameter.likePattern){
                    const auto value=executionValues.constFind(parameter.name.toCaseFolded());
                    if(value==executionValues.cend()||value->isNull())continue;
                    const auto currency=convertCurrency(qtFieldValue(*value,{}));
                    try{(void)currencyToRealStorage(currency);}catch(const VbaRuntimeError& failure){if(failure.number!=3251)throw;fullRangeCurrency=true;}
                }
                if(!fullRangeCurrency)throw;
                (void)checkedBoundParameterReadPlan(db_,executionPlan,executionValues);
                exactValues=&executionValues;
            }
            auto cursor=std::make_shared<Recordset>(db_,executionPlan.sql,mode==4,bindings,executionPlan,mode,readOnly,std::nullopt,false,editableValues,exactValues,authored&&!readOnly&&mode==2);
            cursor->retainQueryDefinition(source_);
            cursor->retainOpeningName(name_.isEmpty() ? source_.left(256) : name_);
            return cursor->registerNativeCursor();
        }
        if (key == "execute") {
            if(!originalOverrideValues_.isEmpty())throw VbaRuntimeError(3251,"DAO: Explicit original parameter supports SELECT recordsets only");
            if(plan_.sql.isEmpty()) throw VbaRuntimeError(3251,"DAO: QueryDef SQL is not set");
            if(owned_ && installAccessQueryViews(db_)<0) throw VbaRuntimeError(3251,"DAO: Query views are busy");
            require(args.empty() || (args.size() == 1 && args[0].asNumber() == 128),"DAO: Execute options unsupported");
            if(!owned_)refreshAccessMakeTableViews(db_,plan_);
            affected_=executeAction(db_,plan_,bindAccessQueryParameters(plan_,values_)); return {};
        }
        require(args.empty(),"DAO: Unexpected QueryDef arguments");
        if (key == "sql") return VbaValue::string(source_.toUtf8().toStdString());
        if (key == "name") return VbaValue::string(name_.toStdString());
        if(key=="type") {
            if(const auto witness=metadataWitness())
                if(const auto type=provenImportedQueryType(db_,witness->name,source_,witness->identity))
                    return VbaValue::integer(static_cast<std::int16_t>(*type));
            if(!name_.isEmpty()&&!owned_) throw VbaRuntimeError(3251,"DAO: Imported QueryDef type metadata is unavailable or unproven");
            if(plan_.daoQueryType<0) throw VbaRuntimeError(3251,"DAO: QueryDef type is not proven for this source");
            return VbaValue::integer(static_cast<std::int16_t>(plan_.daoQueryType));
        }
        if (key == "recordsaffected") return longCount(affected_);
        if (key == "close") { closed_ = true; return {}; }
        throw VbaRuntimeError(438,"DAO: QueryDef member unsupported");
    }
    void assignIndexedMember(std::string_view name,const std::vector<VbaValue>& args,const VbaValue& value) override {
        if(lower(name)=="properties") {
            if(args.size()!=1||args[0].kind==VbaValue::Kind::Missing)throw VbaRuntimeError(450,"DAO: Property assignment requires one name");
            member("Properties",args).object->assign("Value",value);return;
        }
        if(lower(name)!="parameters")throw VbaRuntimeError(438,"DAO: Indexed QueryDef assignment unsupported");
        if(args.size()!=1||args[0].kind==VbaValue::Kind::Missing)throw VbaRuntimeError(450,"DAO: Parameter assignment requires one index");
        member("Parameters",args).object->assign("Value",value);
    }
    void assign(std::string_view name, const VbaValue& value) override {
        refresh();
        if(lower(name)=="name") {renameOwned(value);return;}
        if(lower(name)=="type"||lower(name)=="recordsaffected") throw VbaRuntimeError(383,"DAO: QueryDef metadata is read-only");
        require(lower(name) == "sql","DAO: QueryDef property is not writable");
        const auto scalar=scalarVbaValue(value);
        if(scalar.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Invalid Null SQL");
        const auto source=text(scalar.asText());
        const auto compiled=source.trimmed().isEmpty() ? AccessQueryPlan{} : compileAccessQuery(source);
        if(owned_) {
            QSqlQuery query(db_); query.prepare("SELECT definition FROM main._la_objects WHERE kind='query' AND name=?"); query.addBindValue(name_);
            if(!query.exec() || !query.next()) throw VbaRuntimeError(3420,"DAO: Owned query was removed");
            const auto previous=query.value(0); const auto document=QJsonDocument::fromJson(previous.toByteArray());
            if(!document.isObject() || document.object().value("sql").toString()!=source_)
                throw VbaRuntimeError(3197,"DAO: Owned query changed concurrently");
            auto definition=document.object();query.finish();
            if(definition.contains("imported_query_overlay")) {
                const auto original=importedQuerySourceRevision(db_,name_);
                if(!original)throw VbaRuntimeError(3420,"Imported query overlay source is missing");
                (void)storeImportedQueryOverlay(db_,*original,source,previous.toString());
                installSource(source,compiled);return;
            }
            definition.insert("sql",source);
            query.prepare("UPDATE main._la_objects SET definition=? WHERE kind='query' AND name=? AND definition=?");
            query.addBindValue(QString::fromUtf8(QJsonDocument(definition).toJson(QJsonDocument::Compact)));
            query.addBindValue(name_); query.addBindValue(previous);
            if(!query.exec()) queryFailure(query);
            if(query.numRowsAffected()!=1) throw VbaRuntimeError(3197,"DAO: Owned query changed concurrently");
        }
        installSource(source,compiled);
    }
    void renameOwned(const VbaValue& value,QStringList* repaired=nullptr) {
        const auto scalar=scalarVbaValue(value);refresh();
        if(!owned_ || name_.isEmpty()) throw VbaRuntimeError(3251,"DAO: QueryDef rename requires an owned persistent query");
        if(scalar.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Invalid Null QueryDef name");
        const auto next=text(scalar.asText());
        if(next.trimmed().isEmpty() || next.size()>64 || !next.isValidUtf16() || next.contains(QChar(0)) || next.contains('\n') || next.contains('\r')) throw VbaRuntimeError(5,"DAO: Unsupported QueryDef name");
        if(next==name_) return;
        if(!connectionUpdatable(db_)) throw VbaRuntimeError(3027,"DAO: Database or object is read-only");
        if(!sqlite3_get_autocommit(workspace_->connection)) throw VbaRuntimeError(3251,"DAO: Complete the current transaction before renaming a QueryDef");
        const auto oldKey=name_.toCaseFolded(),newKey=next.toCaseFolded();
        QSqlQuery query(db_);const auto savepoint="la_rename_query_"+QUuid::createUuid().toString(QUuid::Id128);
        QVariantMap registry;for(const auto* key:WorkspaceState::queryViewProperties) registry.insert(key,db_.driver()->property(key));
        if(!query.exec("SAVEPOINT "+savepoint)) queryFailure(query);bool completed=false;
        const auto rollback=qScopeGuard([&] {if(!completed) {query.exec("ROLLBACK TO "+savepoint);query.exec("RELEASE "+savepoint);for(auto it=registry.cbegin();it!=registry.cend();++it) db_.driver()->setProperty(it.key().toUtf8().constData(),it.value());}});
        if(newKey!=oldKey) {
            bool exists=false;try {(void)accessQuerySource(db_,next,nullptr,nullptr,true);exists=true;}catch(const VbaRuntimeError& failure) {if(failure.number!=3265) throw;}
            if(exists || db_.tables(QSql::AllTables).contains(next,Qt::CaseInsensitive)) throw VbaRuntimeError(3012,"DAO: QueryDef name already exists");
        }
        const auto sourceChanges=repaired ? nativeDirectSourceChanges(db_,name_,next) : QVector<NativeDirectSourceChange>{};
        query.prepare("SELECT definition FROM main._la_objects WHERE kind='query' AND name=?");query.addBindValue(name_);
        if(!query.exec()) queryFailure(query);if(!query.next()) throw VbaRuntimeError(3420,"DAO: Owned query was removed");const auto previous=query.value(0);const auto document=QJsonDocument::fromJson(previous.toByteArray());
        if(!document.isObject() || document.object().value("sql").toString()!=source_) throw VbaRuntimeError(3197,"DAO: Owned query changed concurrently");query.finish();
        if(document.object().contains("imported_query_overlay"))throw VbaRuntimeError(3251,"DAO: Restore an imported query overlay before renaming");
        query.prepare("UPDATE main._la_objects SET name=? WHERE kind='query' AND name=? AND definition=?");query.addBindValue(next);query.addBindValue(name_);query.addBindValue(previous);
        if(!query.exec()) queryFailure(query);if(query.numRowsAffected()!=1) throw VbaRuntimeError(3197,"DAO: Owned query changed concurrently");query.finish();
        renameDatasheetPageCatalog(db_,"query",name_,next);
        const auto corrected=applyNativeDirectSourceChanges(db_,sourceChanges);
        if(installAccessQueryViews(db_)<0) throw VbaRuntimeError(3251,"DAO: Query views are busy");
        if(!query.exec("RELEASE "+savepoint)) queryFailure(query);completed=true;
        ++workspace_->queryGenerations[oldKey];if(newKey!=oldKey) ++workspace_->queryGenerations[newKey];name_=next;namedGeneration_=workspace_->queryGenerations.value(newKey);
        if(repaired) *repaired=corrected;
    }
    VbaValue parameter(const QString& name) const {
        checkParameter(name);
        const auto stored=values_.value(name.toCaseFolded());
        for(const auto& parameter:plan_.parameters) if(parameter.name.compare(name,Qt::CaseInsensitive)==0) {
            if(parameter.type=="currency") return stored.isNull() ? VbaValue{} : convertCurrency(fromSql(stored));
            if(parameter.type=="date" || parameter.type=="datetime") return qtFieldValue(stored,"DATETIME");
        }
        return fromSql(stored);
    }
    void setParameter(const QString& name, const VbaValue& value) {
        checkParameter(name);
        for(const auto& parameter:plan_.parameters)
            if(parameter.type=="currency" && parameter.name.compare(name,Qt::CaseInsensitive)==0) {
                const auto converted=value.kind==VbaValue::Kind::Null ? QVariant{} : QVariant(QString::fromStdString(convertCurrency(value).asText()));
                values_.insert(name.toCaseFolded(),converted); return;
            }
        values_.insert(name.toCaseFolded(),toSql(value));
    }
private:
    friend class QueryParameter;
    friend class Recordset;
    friend class QueryParameters;
    friend class QueryDefinitions;
    friend class Database;
    std::shared_ptr<VbaObject> fields();
    quint64 fieldSchemaVersion() const {
        workspace_->check(); QSqlQuery query(db_);
        if(!query.exec("PRAGMA main.schema_version") || !query.next()) queryFailure(query);
        return query.value(0).toULongLong();
    }
    std::optional<OriginalQueryMetadataWitness> metadataWitness() const {
        if(owned_)return copiedQueryMetadataWitness(db_,name_,source_);
        if(importedIdentity_)return OriginalQueryMetadataWitness{name_,*importedIdentity_};
        return {};
    }
    QVector<TableSchemaColumn> queryFieldColumns() const {
        if(const auto witness=metadataWitness()) {
            if(const auto columns=provenImportedQueryFields(db_,witness->name,source_,witness->identity))return *columns;
        }
        if(planFailure_)std::rethrow_exception(planFailure_);
        const auto fresh=source_.trimmed().isEmpty() ? AccessQueryPlan{} : compileAccessQuery(source_);
        if(!fresh.makeTable.isEmpty() || !fresh.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive))
            throw VbaRuntimeError(3251,"DAO: QueryDef.Fields requires a supported SELECT definition");
        QVector<QString> types;QVector<QPair<QString,QString>> origins; const auto names=accessQueryColumns(db_,fresh,&types,&origins);
        QVector<TableSchemaColumn> columns; QSet<QString> seen;
        for(int i=0;i<names.size();++i) {
            if(names[i].isEmpty() || seen.contains(names[i].toCaseFolded()))
                throw VbaRuntimeError(3251,"DAO: QueryDef field names are empty or ambiguous");
            seen.insert(names[i].toCaseFolded());
            TableSchemaColumn column; column.name=names[i]; column.type=types.value(i);column.fieldOrigin=origins.value(i); columns.append(std::move(column));
        }
        return columns;
    }
    std::shared_ptr<VbaObject> parameters();
    void installSource(const QString& source,const AccessQueryPlan& plan) {
        source_=source; plan_=plan;planFailure_={}; values_.clear(); originalOverrideValues_.clear(); originalOverrideIdentity_.clear(); parameterObjects_.clear(); ++generation_;
    }
    void alive() const {
        workspace_->check(); if(closed_) throw VbaRuntimeError(3420,"DAO: QueryDef is closed");
        if(!name_.isEmpty()&&namedGeneration_!=workspace_->queryGenerations.value(name_.toCaseFolded()))
            throw VbaRuntimeError(3420,"DAO: QueryDef namespace was replaced");
    }
    QString ownedSource() const {
        alive(); bool owned=false;
        try {
            const auto source=accessQuerySource(db_,name_,nullptr,&owned,true);
            if(!owned) throw VbaRuntimeError(3420,"DAO: Owned query identity unavailable");
            return source;
        } catch(const VbaRuntimeError& failure) {
            if(failure.number==3265) throw VbaRuntimeError(3420,"DAO: Owned query was removed"); throw;
        }
    }
    void refresh() {
        alive();
        if(owned_) { const auto source=ownedSource(); if(source!=source_) { const auto plan=source.trimmed().isEmpty() ? AccessQueryPlan{} : compileAccessQuery(source); installSource(source,plan); } }
    }
    std::optional<OriginalParameterBindingPlan> originalFormBindingPlan(const QString& parameterName) const {
        if(!importedIdentity_||planFailure_||plan_.daoQueryType!=0||!plan_.parameters.isEmpty())return {};
        const auto outerIdentity=importedQueryIdentity(db_,name_,source_);
        if(!outerIdentity||outerIdentity->sourceHash!=importedIdentity_->sourceHash||outerIdentity->sqlHash!=importedIdentity_->sqlHash)return {};
        const auto originalParameters=provenImportedQueryParameters(db_,name_,source_,*importedIdentity_);
        if(!originalParameters||originalParameters->size()!=1||originalParameters->front().type!=10||
           originalParameters->front().name!=parameterName)return {};
        if(const auto direct=compileDirectFormParameter(source_,parameterName))
            return OriginalParameterBindingPlan{*direct,{},QString::fromLatin1(outerIdentity->sqlHash)};
        const auto projection=directSavedProjection(source_);
        if(!projection||projection->relation.compare(name_,Qt::CaseInsensitive)==0||
           db_.tables(QSql::Tables).contains(projection->relation,Qt::CaseInsensitive))return {};
        try {
            QString canonical;bool owned=false;
            const auto innerSource=accessQuerySource(db_,projection->relation,&canonical,&owned);
            if(owned||canonical.compare(projection->relation,Qt::CaseInsensitive)!=0)return {};
            const auto innerIdentity=importedQueryIdentity(db_,canonical,innerSource);
            if(!innerIdentity||innerIdentity->sourceHash!=outerIdentity->sourceHash)return {};
            const auto innerParameters=provenImportedQueryParameters(db_,canonical,innerSource,*innerIdentity);
            if(!innerParameters||innerParameters->size()!=1||innerParameters->front().type!=10||
               innerParameters->front().name.compare(parameterName,Qt::CaseInsensitive)!=0)return {};
            const auto outerFields=provenImportedQueryFields(db_,name_,source_,*outerIdentity);
            const auto innerFields=provenImportedQueryFields(db_,canonical,innerSource,*innerIdentity);
            if(!outerFields||!innerFields||outerFields->size()!=projection->columns.size())return {};
            // Both the outer saved field order and the actual inner source
            // field labels must be independently present in the same export.
            for(int i=0;i<projection->columns.size();++i) {
                const auto& requested=projection->columns[i];
                if(outerFields->at(i).name.compare(requested,Qt::CaseInsensitive)!=0)return {};
                const auto match=std::find_if(innerFields->cbegin(),innerFields->cend(),[&](const auto& field){
                    return field.name.compare(requested,Qt::CaseInsensitive)==0;
                });
                if(match==innerFields->cend()||match->sourceType!=outerFields->at(i).sourceType)return {};
            }
            const auto inner=compileDirectFormParameter(innerSource,innerParameters->front().name);
            if(!inner)return {};
            return OriginalParameterBindingPlan{*inner,*projection,QString::fromLatin1(outerIdentity->sqlHash)+":"+QString::fromLatin1(innerIdentity->sqlHash)};
        }catch(const std::exception&){return {};}
    }
    std::optional<OriginalParameterBindingPlan> originalSavedMissingProjectionPlan(const AccessSavedProjection& projection,
        const QVector<TableSchemaColumn>& outerFields,const ImportedQueryIdentity& outerIdentity,const QString& parameterName) const {
        if(projection.groupAll||projection.relation.compare(name_,Qt::CaseInsensitive)==0||projection.relation.contains(']'))return {};
        // A physical same-name source is never substituted for the saved query.
        QSqlQuery shadow(db_);shadow.prepare("SELECT 1 FROM main.sqlite_schema WHERE name=? COLLATE NOCASE AND type IN ('table','view') "
            "UNION ALL SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE AND type='table'");
        shadow.addBindValue(projection.relation);shadow.addBindValue(projection.relation);
        if(!shadow.exec()||shadow.next())return {};shadow.finish();
        QString canonical;bool owned=false;
        const auto innerSource=accessQuerySource(db_,projection.relation,&canonical,&owned);
        if(owned||canonical!=projection.relation)return {};
        const auto innerIdentity=importedQueryIdentity(db_,canonical,innerSource);
        if(!innerIdentity||innerIdentity->sourceHash!=outerIdentity.sourceHash)return {};
        const auto metadata=provenImportedQueryMetadata(db_,canonical,innerSource,*innerIdentity);
        if(!metadata||metadata->value("query_type").toInt(-1)!=0||
           !metadata->value("parameters").isArray()||!metadata->value("parameters").toArray().isEmpty())return {};
        const auto innerFields=provenImportedQueryFields(db_,canonical,innerSource,*innerIdentity);
        if(!innerFields||outerFields.size()!=innerFields->size()+1)return {};
        const auto inner=compileAccessQuery(innerSource);
        if(inner.daoQueryType!=0||!inner.parameters.isEmpty())return {};
        // Reuse the existing checked single physical table/predicate parser
        // solely to prove the source shape. This cursor stays read-only.
        QString predicate;QVector<AccessQueryColumn> direct;
        const auto table=editableAccessQueryTable(db_,innerSource,&predicate,nullptr,&direct);
        if(table.isEmpty()||direct.size()!=innerFields->size())return {};
        const auto physical=readTableSchemaColumns(db_,table);
        QVector<QString> types;QVector<QPair<QString,QString>> origins;
        const auto names=accessQueryColumns(db_,inner,&types,&origins);
        if(names.size()!=innerFields->size()||types.size()!=names.size()||origins.size()!=names.size())return {};
        for(int i=0;i<names.size();++i) {
            const auto& original=innerFields->at(i);const auto at=direct[i].column;
            if(at<0||at>=physical.size()||names[i]!=original.name||origins[i]!=original.fieldOrigin||
               origins[i]!=qMakePair(table,physical[at].name)||physical[at].sourceType!=original.sourceType||
               original.name!=physical[at].name)return {};
            // This branch witnesses ordinary Long, DateTime and bounded Text
            // only. Prepared origin/type and the independently read physical
            // declaration must agree with the recorded DAO field.
            const auto& column=physical[at];int size=-1;
            if(column.sourceType==4&&types[i]=="INTEGER4"&&(column.physicalType=="INT"||column.physicalType=="INTEGER"))size=4;
            if(column.sourceType==8&&types[i]=="DATETIME"&&column.physicalType=="TEXT")size=8;
            if(column.sourceType==10&&types[i]=="TEXT"&&column.physicalType=="TEXT")size=column.sourceSize;
            if(size<=0||original.provenQuerySize!=size)return {};
        }
        QString missing;QSet<QString> seen;
        for(int i=0;i<outerFields.size();++i) {
            const auto& field=outerFields[i];const auto& label=projection.columns[i];
            if(field.name!=label||label.contains('.')||label.contains(']')||seen.contains(label.toCaseFolded()))return {};
            seen.insert(label.toCaseFolded());
            const auto match=std::find_if(innerFields->cbegin(),innerFields->cend(),[&](const auto& candidate){return candidate.name.compare(label,Qt::CaseInsensitive)==0;});
            if(match==innerFields->cend()) {
                if(!missing.isEmpty()||parameterName.compare("["+canonical+"].["+label+"]",Qt::CaseInsensitive)!=0||
                   !field.fieldOrigin.first.isEmpty()||!field.fieldOrigin.second.isEmpty())return {};
                missing=label;continue;
            }
            if(match->name!=label||match->sourceType!=field.sourceType||match->provenQuerySize!=field.provenQuerySize||
               match->fieldOrigin!=field.fieldOrigin)return {};
        }
        if(missing.isEmpty())return {};
        const auto execution=bindMissingSavedProjection(db_,projection,inner,missing);
        const auto bindingIdentity=QString::fromLatin1(outerIdentity.sqlHash)+":"+QString::fromLatin1(innerIdentity->sqlHash)+
            ":missing-saved-projection:"+QString::number(fieldSchemaVersion())+":"+
            QString::number(workspace_->tableGenerations.value(table.toCaseFolded()))+":"+
            QString::number(workspace_->queryGenerations.value(canonical.toCaseFolded()));
        return OriginalParameterBindingPlan{execution,{},bindingIdentity,true};
    }
    // The exported DAO snapshot can identify an unresolved qualified field as
    // a Text parameter. Do not repair the original SQL or equate it with a
    // similarly named physical column. Bind only an explicitly assigned value,
    // for a simple original SELECT whose other columns agree with the source.
    std::optional<OriginalParameterBindingPlan> originalParameterBindingPlan(const QString& parameterName) const {
        if(auto form=originalFormBindingPlan(parameterName))return form;
        if(!importedIdentity_||owned_||planFailure_||plan_.daoQueryType!=0||!plan_.parameters.isEmpty())return {};
        const auto identity=importedQueryIdentity(db_,name_,source_);
        if(!identity||identity->sourceHash!=importedIdentity_->sourceHash||identity->sqlHash!=importedIdentity_->sqlHash)return {};
        const auto parameters=provenImportedQueryParameters(db_,name_,source_,*identity);
        const auto fields=provenImportedQueryFields(db_,name_,source_,*identity);
        const auto projection=directSavedProjection(source_);
        if(!parameters||parameters->size()!=1||parameters->front().type!=10||parameters->front().name!=parameterName||
           !fields||!projection||projection->groupAll||fields->size()!=projection->columns.size()||
           projection->relation.contains('.')||projection->relation.startsWith("_la_",Qt::CaseInsensitive)||
           projection->relation.startsWith("sqlite_",Qt::CaseInsensitive))return {};
        try {
            // Only a main-schema physical imported table, not a view or shadow.
            QSqlQuery proof(db_);
            proof.prepare("SELECT name FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE");
            proof.addBindValue(projection->relation);
            if(!proof.exec())return {};
            if(!proof.next()){proof.finish();return originalSavedMissingProjectionPlan(*projection,*fields,*identity,parameterName);}
            const auto relation=proof.value(0).toString();if(proof.next()||relation!=projection->relation)return {};
            proof.finish();
            const auto physical=readTableSchemaColumns(db_,relation);
            proof.prepare("SELECT definition FROM main._la_table_schema WHERE table_name=? COLLATE NOCASE");
            proof.addBindValue(relation);if(!proof.exec()||!proof.next())return {};
            const auto metadata=QJsonDocument::fromJson(proof.value(0).toByteArray());
            if(!metadata.isArray()||proof.next())return {};
            const auto sourceFields=metadata.array();proof.finish();
            const auto bracket=[](QString label){return "["+label.replace("]","]]")+"]";};
            // The witnessed source uses ordinary integer, Boolean, Double
            // and bounded Text storage only. Do not extend this proof to
            // Currency/Date/other specialized physical representations.
            const QMap<int,QPair<QString,int>> types{{1,{"INTEGER",1}},{4,{"INTEGER",4}},{7,{"REAL",8}},{10,{"TEXT",0}}};
            if(std::any_of(physical.cbegin(),physical.cend(),[](const auto& item){
                return item.name.compare("__la_missing_projection_0",Qt::CaseInsensitive)==0;
            }))return {};
            QStringList output;bool missing=false;
            for(int i=0;i<fields->size();++i) {
                const auto& original=fields->at(i);const auto& label=projection->columns[i];
                if(original.name!=label||label.contains('.')||label.contains(']'))return {};
                const auto column=std::find_if(physical.cbegin(),physical.cend(),[&](const auto& item){return item.name.compare(label,Qt::CaseInsensitive)==0;});
                if(column==physical.cend()) {
                    if(missing||parameterName.compare(relation+"."+label,Qt::CaseInsensitive)!=0||
                       !original.fieldOrigin.first.isEmpty()||!original.fieldOrigin.second.isEmpty())return {};
                    missing=true;output.append("[__la_missing_projection_0] AS "+bracket(label));continue;
                }
                if(column->name!=label||original.fieldOrigin!=qMakePair(relation,label)||column->sourceType!=original.sourceType)return {};
                if(!types.contains(column->sourceType)||column->physicalType!=types.value(column->sourceType).first)return {};
                const auto size=column->sourceType==10?column->sourceSize:types.value(column->sourceType).second;
                if(size<=0||original.provenQuerySize!=size)return {};
                int matching=0;
                for(const auto& item:sourceFields) {
                    const auto entry=item.toObject();
                    if(entry.value("name").toString()!=label)continue;
                    const auto origin=entry.value("source_origin").toString();
                    if(origin=="MDBTOOLS_MYSQL"||origin=="MDBTOOLS_ACCESS")++matching;
                }
                if(matching!=1)return {};
                output.append(bracket(relation)+"."+bracket(label));
            }
            if(!missing||output.size()<2||relation.contains(']'))return {};
            auto execution=compileAccessQuery("PARAMETERS [__la_missing_projection_0] Text; SELECT "+output.join(", ")+
                                              " FROM "+bracket(relation)+";");
            if(execution.daoQueryType!=0||execution.parameters.size()!=1||execution.parameters.front().type!="text")return {};
            const auto bindingIdentity=QString::fromLatin1(identity->sqlHash)+":missing-projection:"+
                QString::number(fieldSchemaVersion())+":"+QString::number(workspace_->tableGenerations.value(relation.toCaseFolded()));
            return OriginalParameterBindingPlan{execution,{},bindingIdentity,true};
        }catch(const std::exception&){return {};}
    }
    std::optional<OriginalParameterBindingPlan> originalCompoundBindingPlan(const QString& parameterName) const {
        if(!importedIdentity_||owned_||planFailure_||plan_.daoQueryType!=0||plan_.parameters.size()!=1)return {};
        const auto identity=importedQueryIdentity(db_,name_,source_);
        if(!identity||identity->sourceHash!=importedIdentity_->sourceHash||identity->sqlHash!=importedIdentity_->sqlHash)return {};
        const auto parameters=provenImportedQueryParameters(db_,name_,source_,*identity);
        const auto fields=provenImportedQueryFields(db_,name_,source_,*identity);
        const auto filter=directMissingProjectionFilter(source_);
        if(!parameters||parameters->size()!=2||parameters->at(0).type!=10||parameters->at(1).type!=10||
           parameters->at(0).name!=plan_.parameters.front().name||parameters->at(1).name!=parameterName||
           !fields||!filter||filter->parameter!=parameters->at(0).name||fields->size()!=filter->projection.columns.size()||
           filter->projection.relation.contains('.')||filter->projection.relation.startsWith("_la_",Qt::CaseInsensitive)||
           filter->projection.relation.startsWith("sqlite_",Qt::CaseInsensitive)||
           parameterName.compare("["+filter->projection.relation+"].["+filter->missing+"]",Qt::CaseInsensitive)!=0)return {};
        try {
            auto binding=originalSavedMissingProjectionPlan(filter->projection,*fields,*identity,parameterName);
            if(!binding||binding->projection||!binding->readOnlyProjection)return {};
            binding->inner=bindMissingProjectionFilter(*filter,binding->inner,plan_);
            binding->identity+=":compound";
            return binding;
        }catch(const std::exception&){return {};}
    }
    QVector<QueryParameterInfo> parameterInfo() const {
        QVector<QueryParameterInfo> compiled;
        for(const auto& parameter:plan_.parameters)compiled.append({parameter.name,compiledParameterType(parameter.type),true,false});
        if(const auto witness=metadataWitness()) {
            if(auto original=provenImportedQueryParameters(db_,witness->name,source_,witness->identity)) {
                if(compiled.isEmpty()) {
                    // Explicit original Text bindings require independently
                    // matched source evidence. Other implicit parameters stay
                    // unbound; this never invents a default value.
                    if(!owned_&&original->size()==1&&original->front().type==10) {
                        if(const auto binding=originalParameterBindingPlan(original->front().name)) {
                            original->front().bindable=true;
                            original->front().originalOverride=true;
                            original->front().bindingIdentity=binding->identity;
                        }
                    }
                    return *original;
                }
                bool reconciled=true;
                for(const auto& binding:plan_.parameters) {
                    const auto match=std::find_if(original->begin(),original->end(),[&](const auto& candidate) {
                        // Explicit Jet VALUE has a generic existing scalar
                        // binding, not a proven DAO Type. The exact original
                        // snapshot supplies Type without changing conversion.
                        return candidate.name.compare(binding.name,Qt::CaseInsensitive)==0&&
                            (candidate.type==compiledParameterType(binding.type)||binding.type=="value");
                    });
                    if(match==original->end()||match->bindable){reconciled=false;break;}
                    match->bindable=true;
                }
                if(reconciled) {
                    if(!owned_&&compiled.size()==1&&original->size()==2) {
                        auto& candidate=original->back();
                        if(!candidate.bindable&&candidate.type==10) {
                            if(const auto binding=originalCompoundBindingPlan(candidate.name)) {
                                candidate.bindable=true;candidate.originalOverride=true;candidate.bindingIdentity=binding->identity;
                            }
                        }
                    }
                    return *original;
                }
                // Unsupported/mismatching evidence must not displace a usable
                // compiler binding or change its conversion contract.
            }
        }
        if(planFailure_)std::rethrow_exception(planFailure_);
        return compiled;
    }
    void checkParameterInfo(const QueryParameterInfo& expected,quint64 generation) const {
        parameterGeneration(generation);
        const auto fresh=parameterInfo();
        if(std::find(fresh.cbegin(),fresh.cend(),expected)==fresh.cend())
            throw VbaRuntimeError(3420,"DAO: Parameter metadata changed");
    }
    void parameterGeneration(quint64 generation) const {
        alive();
        if(owned_ && ownedSource()!=source_) throw VbaRuntimeError(3420,"DAO: Parameter source changed");
        if (closed_ || generation!=generation_) throw VbaRuntimeError(3420,"DAO: Parameter is no longer valid");
    }
    void checkParameter(const QString& name) const {
        alive();
        if(owned_ && ownedSource()!=source_) throw VbaRuntimeError(3420,"DAO: Parameter source changed");
        if (closed_) throw VbaRuntimeError(3420,"DAO: QueryDef is closed");
        for (const auto& parameter : plan_.parameters)
            if (parameter.name.compare(name,Qt::CaseInsensitive) == 0) return;
        throw VbaRuntimeError(3265,"DAO: Parameter not found");
    }
    QSqlDatabase db_;
    QString source_;
    AccessQueryPlan plan_;
    std::optional<ImportedQueryIdentity> importedIdentity_;
    std::exception_ptr planFailure_;
    QMap<QString,QVariant> values_,originalOverrideValues_;
    QString originalOverrideIdentity_;
    std::weak_ptr<VbaObject> parameters_;
    std::weak_ptr<VbaObject> fields_;
    std::weak_ptr<VbaObject> properties_;
    QVector<TableSchemaColumn> fieldColumns_;
    quint64 fieldGeneration_{},fieldSchema_{},fieldRollback_{};

    QMap<QString,std::weak_ptr<QueryParameter>> parameterObjects_;
    quint64 generation_{};
    qlonglong affected_{};
    bool closed_{};
    QString name_; bool owned_{};
    quint64 namedGeneration_{};
    std::shared_ptr<WorkspaceState> workspace_;
};
void Recordset::requeryWithDefinition(const VbaValue& definition) {
    if(definition.kind!=VbaValue::Kind::Object||!definition.object)throw VbaRuntimeError(13,"DAO: Requery requires a QueryDef object");
    const auto query=std::dynamic_pointer_cast<QueryDefinition>(definition.object);
    if(!query)throw VbaRuntimeError(13,"DAO: Requery requires a native QueryDef");
    if(frozen_||!recordsetType_||(*recordsetType_!=2&&*recordsetType_!=4)||queryDefinitionSource_.isNull()||queryPlan_.parameters.isEmpty())
        throw VbaRuntimeError(3251,"DAO: Replacement parameters require a query-backed dynaset or snapshot");
    checkTransaction();if(table_)checkPhysicalSource();
    if(mode_!=Mode::Browse)throw VbaRuntimeError(3219,"DAO: Pending edit");
    if(data_->cursors.size()!=1)throw VbaRuntimeError(3251,"DAO: Requery with new parameters requires an unshared native cursor");
    if(query->workspace_.get()!=data_->workspace.get()||query->db_.connectionName()!=db_.connectionName())
        throw VbaRuntimeError(3420,"DAO: Requery source belongs to a different project");
    query->refresh();
    const auto name=query->name_.isEmpty()?query->source_.left(256):query->name_;
    if(!query->originalOverrideValues_.isEmpty()||(!query->owned_&&!query->name_.isEmpty())||query->source_!=queryDefinitionSource_||!openingName_||*openingName_!=name)
        throw VbaRuntimeError(3251,"DAO: Requery replacement must be the same authored query definition");
    // Independently open the new parameter set using the unchanged checked
    // QueryDef path. Do not alter the original cursor if binding, schema,
    // result type or source proof is unavailable.
    std::vector<VbaValue> options{VbaValue::integer(static_cast<std::int16_t>(*recordsetType_))};
    if(strictReadOnly_)options.push_back(VbaValue::integer(4));
    auto replacement=std::dynamic_pointer_cast<Recordset>(query->member("OpenRecordset",options).object);
    if(!replacement)throw VbaRuntimeError(3251,"DAO: Requery replacement cursor unavailable");
    const auto closeReplacement=qScopeGuard([&]{try{(void)replacement->member("Close",{});}catch(const std::exception&) {}});
    const auto sameReadTypes=[&]{
        if(replacement->data_->types==data_->types)return true;
        if(table_||replacement->table_||(!exactReadParameters_&&!replacement->exactReadParameters_))return false;
        // The general query result stores a sparse explicit-type map, but
        // the exact physical bound read records every projected declaration.
        // Independently prepare both read plans and compare their actual
        // field names, types and origins before accepting that representation
        // difference. Do not equate unrelated or unproven column types.
        const auto oldPlan=exactReadParameters_?checkedBoundParameterReadPlan(db_,queryPlan_,*exactReadParameters_):queryPlan_;
        const auto newPlan=replacement->exactReadParameters_?checkedBoundParameterReadPlan(db_,replacement->queryPlan_,*replacement->exactReadParameters_):replacement->queryPlan_;
        QVector<QString> oldTypes,newTypes;QVector<QPair<QString,QString>> oldOrigins,newOrigins;
        const auto oldColumns=accessQueryColumns(db_,oldPlan,&oldTypes,&oldOrigins),newColumns=accessQueryColumns(db_,newPlan,&newTypes,&newOrigins);
        if(oldColumns!=data_->columns||newColumns!=oldColumns||oldTypes!=newTypes||oldOrigins!=newOrigins||oldOrigins!=data_->fieldOrigins||newOrigins!=replacement->data_->fieldOrigins||oldTypes.size()!=oldColumns.size())return false;
        QSet<QString> seen;
        for(int i=0;i<oldColumns.size();++i){
            const auto key=oldColumns[i].toCaseFolded(),type=oldTypes[i];
            if(seen.contains(key)||type.isEmpty()||oldOrigins.value(i).first.isEmpty()||oldOrigins.value(i).second.isEmpty())return false;seen.insert(key);
            for(const auto& actual:{data_->types.value(key),replacement->data_->types.value(key)})if(!actual.isEmpty()&&actual!=type)return false;
        }
        for(auto it=data_->types.cbegin();it!=data_->types.cend();++it)if(!seen.contains(it.key()))return false;
        for(auto it=replacement->data_->types.cbegin();it!=replacement->data_->types.cend();++it)if(!seen.contains(it.key()))return false;
        return true;
    };
    if(replacement->source_!=source_||replacement->table_!=table_||replacement->queryBased_!=queryBased_||replacement->joinedProjection_!=joinedProjection_||replacement->readOnly_!=readOnly_||replacement->strictReadOnly_!=strictReadOnly_||
       replacement->recordsetType_!=recordsetType_||replacement->tableGeneration_!=tableGeneration_||replacement->authorSchemaVersion_!=authorSchemaVersion_||
       replacement->queryProjection_!=queryProjection_||replacement->queryOutputNames_!=queryOutputNames_||replacement->queryOrdering_!=queryOrdering_||
       replacement->data_->columns!=data_->columns||!sameReadTypes()||replacement->data_->fieldOrigins!=data_->fieldOrigins||
       replacement->queryPlan_.source!=queryPlan_.source||replacement->queryPlan_.sql!=queryPlan_.sql)
        throw VbaRuntimeError(3251,"DAO: Requery replacement would change the proven cursor source");
    const auto oldBindings=bindings_;const auto oldPredicate=queryWhere_;const auto oldExact=exactReadParameters_;bool complete=false;
    // reload() already rolls back the cursor's data/bookmarks on failure;
    // restore the opening parameter state as well.
    const auto restore=qScopeGuard([&]{if(!complete){bindings_=oldBindings;queryWhere_=oldPredicate;exactReadParameters_=oldExact;}});
    bindings_=replacement->bindings_;queryWhere_=replacement->queryWhere_;exactReadParameters_=replacement->exactReadParameters_;
    reload();complete=true;
}
VbaValue copyRecordsetQueryDefinition(QSqlDatabase db,const QString& source) {
    return VbaValue::reference(std::make_shared<QueryDefinition>(std::move(db),source));
}
class QueryParameters final : public VbaObject {
public:
    std::string_view className() const override { return "Parameters"; }
    bool isNativeType(std::string_view type) const override { return type.starts_with("dao.") && type.substr(4)==lower(className()); }
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        if(lower(name)=="item") return VbaArgumentSignature{{"Index"},1}; return {};
    }
    explicit QueryParameters(std::shared_ptr<QueryDefinition> query) : query_(std::move(query)) {}
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        query_->refresh();
        const auto key=lower(name);
        const auto infos=query_->parameterInfo();
        if (key=="count") {
            if (!args.empty()) throw VbaRuntimeError(450,"DAO: Count takes no arguments");
            return integerCount(infos.size());
        }
        if(key=="refresh") {
            if(!args.empty()) throw VbaRuntimeError(450,"DAO: Refresh takes no arguments");
            return {};
        }
        if (key!="item") throw VbaRuntimeError(438,"DAO: Parameters collection member unsupported");
        if (args.size()!=1) throw VbaRuntimeError(450,"DAO: Parameter name/index required");
        const auto& value=args.front();
        if (value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Invalid Null Parameter index");
        int position=-1;
        if (value.kind==VbaValue::Kind::Number || value.kind==VbaValue::Kind::Currency || value.kind==VbaValue::Kind::Boolean || value.kind==VbaValue::Kind::Empty) {
            const auto index=sqlFieldValue(value,"INTEGER").toLongLong();
            if (index<0 || index>=infos.size()) throw VbaRuntimeError(3265,"DAO: Parameter index not found");
            position=static_cast<int>(index);
        } else {
            const auto requested=text(value.asText());
            for(int i=0;i<infos.size();++i) if(infos[i].name.compare(requested,Qt::CaseInsensitive)==0){position=i;break;}
            if(position<0) throw VbaRuntimeError(3265,"DAO: Parameter not found");
        }
        const auto info=infos[position];auto& cached=query_->parameterObjects_[info.name.toCaseFolded()];
        auto parameter=cached.lock();
        if (!parameter||!parameter->matches(info)) { parameter=std::make_shared<QueryParameter>(query_,info,query_->generation_); cached=parameter; }
        return VbaValue::reference(parameter);
    }
    VbaValue item(std::string_view name) override { return member("Item",{VbaValue::string(std::string(name))}); }
    void assignDefaultMember(const std::vector<VbaValue>& args,const VbaValue& value) override {
        assignIndexedMember("Item",args,value);
    }
    void assignIndexedMember(std::string_view name,const std::vector<VbaValue>& args,const VbaValue& value) override {
        if(lower(name)!="item")throw VbaRuntimeError(438,"DAO: Indexed Parameters assignment unsupported");
        if(args.size()!=1||args[0].kind==VbaValue::Kind::Missing)throw VbaRuntimeError(450,"DAO: Parameter assignment requires one index");
        member("Item",args).object->assign("Value",value);
    }
    void assignItem(std::string_view name,const VbaValue& value) override {
        assignIndexedMember("Item",{VbaValue::string(std::string(name))},value);
    }
    std::vector<VbaValue> enumerate() override {
        query_->refresh();
        const auto infos=query_->parameterInfo();
        std::vector<VbaValue> result;
        for (int i=0;i<infos.size();++i) result.push_back(member("Item",{VbaValue::numeric(i)}));
        return result;
    }
private:
    std::shared_ptr<QueryDefinition> query_;
};
std::shared_ptr<VbaObject> QueryDefinition::parameters() {
    (void)parameterInfo();
    auto collection=parameters_.lock();
    if (!collection) { collection=std::make_shared<QueryParameters>(shared_from_this()); parameters_=collection; }
    return collection;
}
VbaValue QueryParameter::member(std::string_view name, const std::vector<VbaValue>& args) {
    query_->checkParameterInfo(info_,generation_);
    const auto key=lower(name);
    if(key=="properties")return nativeQueryCatalogProperties(shared_from_this(),properties_,true,args);
    if (!args.empty()) throw VbaRuntimeError(450,"DAO: Unexpected Parameter arguments");
    if(key=="value") {
        if(!info_.bindable)throw VbaRuntimeError(3251,"DAO: Original parameter has no proven native binding");
        if(info_.originalOverride)return fromSql(query_->originalOverrideValues_.value(info_.name.toCaseFolded()));
        return query_->parameter(info_.name);
    }
    if(key=="name")return VbaValue::string(info_.name.toUtf8().toStdString());
    if(key=="type") {
        if(info_.type<0)throw VbaRuntimeError(3251,"DAO: inferred parameter type is not validated");
        return VbaValue::integer(static_cast<std::int16_t>(info_.type));
    }
    throw VbaRuntimeError(438,"DAO: Parameter member unsupported");
}
void QueryParameter::assign(std::string_view name, const VbaValue& value) {
    query_->checkParameterInfo(info_,generation_);
    if (lower(name)=="type"||lower(name)=="name") throw VbaRuntimeError(383,"DAO: Parameter metadata is read-only in an Access workspace");
    require(lower(name) == "value","DAO: Parameter property is not writable");
    if(!info_.bindable)throw VbaRuntimeError(3251,"DAO: Original parameter has no proven native binding");
    const auto scalar=scalarVbaValue(value);query_->checkParameterInfo(info_,generation_);
    if(info_.originalOverride) {
        query_->originalOverrideValues_.insert(info_.name.toCaseFolded(),toSql(scalar));
        query_->originalOverrideIdentity_=info_.bindingIdentity;
        return;
    }
    query_->setParameter(info_.name,scalar);
}
QStringList nativeTableNames(QSqlDatabase db) {
    if (!db.isOpen()) throw VbaRuntimeError(3420,"DAO: Database is closed");
    QStringList result;
    QSqlQuery query(db);
    if (!query.exec("SELECT name FROM main.sqlite_schema WHERE type='table' ORDER BY rowid")) queryFailure(query);
    while (query.next()) {
        const auto name=query.value(0).toString();
        if (!name.startsWith("sqlite_",Qt::CaseInsensitive) && !name.startsWith("_la_",Qt::CaseInsensitive)) result.append(name);
    }
    if (query.lastError().isValid()) queryFailure(query);
    return result;
}
class QueryDefinitions final : public VbaObject {
public:
    explicit QueryDefinitions(QSqlDatabase db) : db_(std::move(db)),workspace_(workspaceState(db_)) {}
    std::string_view className() const override { return "QueryDefs"; }
    bool isNativeType(std::string_view type) const override { return type=="dao.querydefs"; }
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        if(lower(name)=="item") return VbaArgumentSignature{{"Index"},1};
        if(lower(name)=="delete") return VbaArgumentSignature{{"Name"},1}; return {};
    }
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        workspace_->check(); const auto key=lower(name);
        if(key=="delete") {
            if(args.size()!=1 || args[0].kind==VbaValue::Kind::Missing) throw VbaRuntimeError(450,"DAO: QueryDefs.Delete requires a name");
            const auto value=scalarVbaValue(args[0]);
            if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Invalid Null QueryDef name");
            if(!connectionUpdatable(db_)) throw VbaRuntimeError(3027,"DAO: Database or object is read-only");
            QVariantMap registry;for(const auto* key:WorkspaceState::queryViewProperties) registry.insert(key,db_.driver()->property(key));
            QSqlQuery query(db_); const auto savepoint="la_delete_query_"+QUuid::createUuid().toString(QUuid::Id128);
            if(!query.exec("SAVEPOINT "+savepoint)) queryFailure(query);
            bool completed=false;
            const auto rollback=qScopeGuard([&] { if(!completed) { query.exec("ROLLBACK TO "+savepoint); query.exec("RELEASE "+savepoint);for(auto it=registry.cbegin();it!=registry.cend();++it) db_.driver()->setProperty(it.key().toUtf8().constData(),it.value()); } });
            QString canonical; bool owned=false; (void)accessQuerySource(db_,text(value.asText()),&canonical,&owned,true);
            if(!owned) throw VbaRuntimeError(3251,"DAO: Imported query deletion requires an archive-preserving overlay");
            query.prepare("SELECT definition FROM main._la_objects WHERE kind='query' AND name=?");query.addBindValue(canonical);
            if(!query.exec()||!query.next())throw VbaRuntimeError(3420,"DAO: Owned query disappeared");
            const auto body=QJsonDocument::fromJson(query.value(0).toByteArray()).object();query.finish();
            if(body.contains("imported_query_overlay"))throw VbaRuntimeError(3251,"DAO: Use explicit restore of the original query instead of deletion");
            auto& generation=workspace_->queryGenerations[canonical.toCaseFolded()];
            query.prepare("DELETE FROM main._la_objects WHERE kind='query' AND name=?"); query.addBindValue(canonical);
            if(!query.exec()) queryFailure(query);
            if(query.numRowsAffected()!=1) throw VbaRuntimeError(3265,"DAO: QueryDef no longer exists"); query.finish();
            removeDatasheetPageCatalog(db_,"query",canonical);
            if(installAccessQueryViews(db_)<0) throw VbaRuntimeError(3251,"DAO: Query views are busy");
            if(!query.exec("RELEASE "+savepoint)) queryFailure(query);
            ++generation; objects_.remove(canonical.toCaseFolded()); completed=true; return {};
        }
        if(key=="count" && args.empty()) return integerCount(names().size());
        if(key=="refresh" && args.empty()) { (void)names(); return {}; }
        if(key!="item") throw VbaRuntimeError(438,"DAO: QueryDefs member unsupported");
        if(args.size()!=1 || args[0].kind==VbaValue::Kind::Missing) throw VbaRuntimeError(450,"DAO: QueryDef name/index required");
        const auto value=scalarVbaValue(args[0]); QString requested;
        if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Invalid Null QueryDef index");
        if(value.kind==VbaValue::Kind::Number || value.kind==VbaValue::Kind::Currency || value.kind==VbaValue::Kind::Boolean || value.kind==VbaValue::Kind::Empty) {
            const auto index=sqlFieldValue(value,"INTEGER4").toLongLong(); const auto entries=names();
            if(index<0 || index>=entries.size()) throw VbaRuntimeError(3265,"DAO: QueryDef index not found");
            requested=entries[index];
        } else requested=text(value.asText());
        QString canonical; bool owned=false; const auto source=accessQuerySource(db_,requested,&canonical,&owned,true);
        auto& weak=objects_[canonical.toCaseFolded()]; auto object=weak.lock();
        if(!object) for(const auto& candidate:objects_) if(auto held=candidate.lock();held && !held->closed_ && held->name_==canonical && held->owned_==owned && held->namedGeneration_==workspace_->queryGenerations.value(canonical.toCaseFolded())) {object=held;weak=held;break;}
        if(!object||object->name_!=canonical||object->closed_||object->owned_!=owned||object->namedGeneration_!=workspace_->queryGenerations.value(canonical.toCaseFolded())) { object=std::make_shared<QueryDefinition>(db_,source,canonical,owned); weak=object; }
        return VbaValue::reference(object);
    }
    VbaValue item(std::string_view name) override { return member("Item",{VbaValue::string(std::string(name))}); }
    std::vector<VbaValue> enumerate() override {
        std::vector<VbaValue> values;
        for(const auto& name:names()) values.push_back(member("Item",{VbaValue::string(name.toStdString())}));
        return values;
    }
private:
    QStringList names() const {
        workspace_->check(); QSqlQuery query(db_); QMap<QString,QString> entries;
        if(query.exec("SELECT name FROM main._la_access_artifacts WHERE kind='query' ORDER BY id"))
            while(query.next()) { const auto name=query.value(0).toString(); entries.insert(name.toCaseFolded(),name); }
        query.finish();
        if(query.exec("SELECT name,definition FROM main._la_objects WHERE kind='query'")) {
            int rows=0;QSet<QString> ownedNames;
            while(query.next()) {
                if(++rows>1000000) throw VbaRuntimeError(3251,"DAO: QueryDefs catalog limit exceeded");
                const auto name=query.value(0).toString(),folded=name.toCaseFolded();
                const auto definition=QJsonDocument::fromJson(query.value(1).toByteArray()).object();
                const bool marked=definition.contains("imported_query_overlay");
                if(marked&&!matchesImportedQueryOverlay(db_,name,definition))throw VbaRuntimeError(3420,"DAO: Imported query overlay source is stale");
                if(ownedNames.contains(folded)||(entries.contains(folded)&&!marked))throw VbaRuntimeError(5,"DAO: QueryDef name ambiguous");
                ownedNames.insert(folded);entries.insert(folded,name);
            }
            if(query.lastError().isValid()) throw VbaRuntimeError(3146,"DAO: QueryDefs catalog read failed");
        }
        return entries.values();
    }
    QSqlDatabase db_; std::shared_ptr<WorkspaceState> workspace_;
    QMap<QString,std::weak_ptr<QueryDefinition>> objects_;
};


TableSchemaReader updateNativeFieldPropertiesImpl(QSqlDatabase db,const QString& table,const QString& field,const QMap<QString,VbaValue>& properties);
QString nativeTextPropertyKey(const QString& name) {const auto key=name.toCaseFolded();if(key!="caption" && key!="description" && key!="format" && key!="inputmask") throw VbaRuntimeError(3251,"DAO: Only native Caption, Description, Format and DateTime InputMask properties are implemented");return key;}
const char* nativeTextPropertyLabel(const QString& key) {return key=="caption"?"Caption":key=="description"?"Description":key=="inputmask"?"InputMask":"Format";}
QString nativeTextPropertyValue(const QString& key,const VbaValue& input) {const auto value=scalarVbaValue(input);if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null text property value");if(value.kind!=VbaValue::Kind::Text) throw VbaRuntimeError(13,"DAO: Text property requires a String");const auto text=QString::fromStdString(value.text);if(key=="inputmask"&&!text.isEmpty()&&text!="99/99/00;0")throw VbaRuntimeError(3251,"DAO: Unsupported native DateTime input mask");if(text.size()>255 || text.contains(QChar(0)) || !text.isValidUtf16() || (key=="caption" && (text.contains('\n') || text.contains('\r')))) throw VbaRuntimeError(3251,"DAO: Text property exceeds supported text limits");return text;}
struct NativeFieldPropertyState {
    TableSchemaReader reader;QString field;NativeFieldSetter setter;std::function<VbaValue(std::string_view)> intrinsic;
    TableSchemaColumn column() const {std::optional<TableSchemaColumn> selected;for(const auto& column:reader()) if(column.name.compare(field,Qt::CaseInsensitive)==0) {if(selected) throw VbaRuntimeError(3251,"DAO: Ambiguous property field");selected=column;}if(!selected) throw VbaRuntimeError(3420,"DAO: Property field unavailable");if(!selected->nativeAttributes && !selected->sourceDisplayProven) throw VbaRuntimeError(3251,"DAO: Original/unproven field properties are not inferred");return *selected;}
    std::optional<QString> value(const QString& key) const {const auto field=column();if(key=="format" && !field.nativeAttributes && !field.sourceFormatProven) throw VbaRuntimeError(3251,"DAO: Original field Format provenance is unavailable");if(key=="inputmask"){if(!field.nativeAttributes||field.sourceType!=8||!field.canonicalDate.value_or(false))throw VbaRuntimeError(3270,"DAO: Native DateTime mask property unavailable");return field.nativeInputMask;}return key=="caption" ? field.caption : key=="description" ? field.description : field.format;}
    QString identity(const QString& key) const {const auto field=column();return key=="caption" ? field.captionIdentity : key=="description" ? field.descriptionIdentity : key=="inputmask"?field.nativeInputMaskIdentity:field.formatIdentity;}
    void store(const QString& key,const VbaValue& value) {const auto scalar=scalarVbaValue(value);const auto field=column();if(!setter) throw VbaRuntimeError(383,"DAO: Recordset field properties are readonly");auto next=setter(field.name,key.toStdString(),scalar);reader=std::move(next);if(key=="name") this->field=QString::fromStdString(scalar.asText());}
};
class NativeFieldProperty final : public VbaObject {
public:
    NativeFieldProperty(std::shared_ptr<NativeFieldPropertyState> state,QString key):state_(std::move(state)),key_(std::move(key)) {}
    std::string_view className() const override {return "Property";}bool isNativeType(std::string_view type) const override {return type=="dao.property";}
    void bindIdentity() {identity_=state_->identity(key_);if(identity_.isEmpty()) throw VbaRuntimeError(3420,"DAO: Stored property identity unavailable");}
    bool hasScalarDefault() const override {return true;}VbaValue scalarValue() override {return member("Value",{});}
    void assignDefaultMember(const std::vector<VbaValue>& args,const VbaValue& value) override {if(!args.empty()) throw VbaRuntimeError(450,"DAO: Scalar property takes no indices");assign("Value",value);}
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {if(!args.empty()) throw VbaRuntimeError(450,"DAO: Property takes no arguments");if(identity_.isEmpty()) bindIdentity();if(identity_!=state_->identity(key_)) throw VbaRuntimeError(3420,"DAO: Property identity replaced");const auto value=state_->value(key_);if(!value) throw VbaRuntimeError(3270,"DAO: Property not found");const auto key=lower(name);if(key=="name") return VbaValue::string(nativeTextPropertyLabel(key_));if(key=="type") return VbaValue::integer(10);if(key=="value") return VbaValue::string(value->toStdString());if(key=="inherited") {if(!state_->column().nativeAttributes) throw VbaRuntimeError(3251,"DAO: Source property inheritance flag is not proven");return VbaValue::logical(false);}throw VbaRuntimeError(3251,"DAO: Property member unsupported");}
    void assign(std::string_view name,const VbaValue& value) override {if(identity_.isEmpty()) bindIdentity();if(identity_!=state_->identity(key_)) throw VbaRuntimeError(3420,"DAO: Property identity replaced");if(!state_->value(key_)) throw VbaRuntimeError(3270,"DAO: Property not found");if(lower(name)!="value") throw VbaRuntimeError(383,"DAO: Property metadata is readonly");const auto text=nativeTextPropertyValue(key_,value);state_->store(key_,VbaValue::string(text.toStdString()));}
private:std::shared_ptr<NativeFieldPropertyState> state_;QString key_,identity_;
};
const QMap<QString,QPair<QString,int>>& nativeIntrinsicFieldProperties() {static const QMap<QString,QPair<QString,int>> properties{{"sourcefield",{"SourceField",10}},{"sourcetable",{"SourceTable",10}},{"name",{"Name",10}},{"type",{"Type",3}},{"size",{"Size",4}},{"attributes",{"Attributes",4}},{"dataupdatable",{"DataUpdatable",1}},{"ordinalposition",{"OrdinalPosition",3}},{"required",{"Required",1}},{"allowzerolength",{"AllowZeroLength",1}},{"defaultvalue",{"DefaultValue",10}},{"validationrule",{"ValidationRule",10}},{"validationtext",{"ValidationText",10}}};return properties;}
class NativeIntrinsicFieldProperty final : public VbaObject {
public:
    NativeIntrinsicFieldProperty(std::shared_ptr<NativeFieldPropertyState> state,QString key):state_(std::move(state)),key_(std::move(key)) {}
    std::string_view className() const override {return "Property";}bool isNativeType(std::string_view type) const override {return type=="dao.property";}
    bool hasScalarDefault() const override {return true;}VbaValue scalarValue() override {return member("Value",{});}
    void assignDefaultMember(const std::vector<VbaValue>& args,const VbaValue& value) override {if(!args.empty()) throw VbaRuntimeError(450,"DAO: Scalar property takes no indices");assign("Value",value);}
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {if(!args.empty()) throw VbaRuntimeError(450,"DAO: Property takes no arguments");(void)state_->column();if(!state_->intrinsic) throw VbaRuntimeError(3251,"DAO: Intrinsic field property context unavailable");const auto value=state_->intrinsic(key_.toStdString());const auto key=lower(name);if(key=="name") return VbaValue::string(nativeIntrinsicFieldProperties().value(key_).first.toStdString());if(key=="type") return VbaValue::integer(nativeIntrinsicFieldProperties().value(key_).second);if(key=="value") return value;if(key=="inherited") {if(!state_->column().nativeAttributes) throw VbaRuntimeError(3251,"DAO: Source property inheritance flag is not proven");return VbaValue::logical(false);}throw VbaRuntimeError(3251,"DAO: Property member unsupported");}
    void assign(std::string_view name,const VbaValue& value) override {if(lower(name)!="value") throw VbaRuntimeError(383,"DAO: Property metadata is readonly");(void)state_->column();if(!state_->intrinsic) throw VbaRuntimeError(3251,"DAO: Intrinsic field property context unavailable");(void)state_->intrinsic(key_.toStdString());state_->store(key_,value);}
private:std::shared_ptr<NativeFieldPropertyState> state_;QString key_;
};
class DetachedTextProperty final : public VbaObject {
public:
    DetachedTextProperty(QString key,QString value):key_(std::move(key)),value_(std::move(value)) {}
    std::string_view className() const override {return "Property";}bool isNativeType(std::string_view type) const override {return type=="dao.property";}
    bool hasScalarDefault() const override {return true;}VbaValue scalarValue() override {return member("Value",{});}
    void assignDefaultMember(const std::vector<VbaValue>& args,const VbaValue& value) override {if(!args.empty()) throw VbaRuntimeError(450,"DAO: Scalar property takes no indices");assign("Value",value);}
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {if(attached_) return attached_->member(name,args);if(!args.empty()) throw VbaRuntimeError(450,"DAO: Property takes no arguments");const auto key=lower(name);if(key=="name") return VbaValue::string(nativeTextPropertyLabel(key_));if(key=="type") return VbaValue::integer(10);if(key=="value") return VbaValue::string(value_.toStdString());if(key=="inherited") return VbaValue::logical(false);throw VbaRuntimeError(3251,"DAO: Property member unsupported");}
    void assign(std::string_view name,const VbaValue& value) override {if(attached_) {attached_->assign(name,value);return;}if(lower(name)!="value") throw VbaRuntimeError(383,"DAO: Property metadata is readonly");value_=nativeTextPropertyValue(key_,value);}
    QString key_,value_;std::shared_ptr<VbaObject> attached_;
};
class OriginalPresentationProperty final : public VbaObject {
public:
    OriginalPresentationProperty(std::shared_ptr<NativeFieldPropertyState> state,QString key,QJsonValue observed,QString identity):
        state_(std::move(state)),key_(std::move(key)),observed_(std::move(observed)),identity_(std::move(identity)) {}
    std::string_view className() const override {return "Property";}
    bool isNativeType(std::string_view type) const override {return type=="dao.property";}
    bool hasScalarDefault() const override {return true;}
    VbaValue scalarValue() override {return member("Value",{});}
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        if(!args.empty())throw VbaRuntimeError(450,"DAO: Property takes no arguments");
        const auto field=state_->column();
        if(!field.sourcePresentation || field.sourcePresentation->value(key_)!=observed_ || field.presentationIdentity!=identity_)
            throw VbaRuntimeError(3420,"DAO: Source presentation property no longer matches");
        const auto key=lower(name);
        if(key=="name")return VbaValue::string(accessFieldPresentationNames().value(key_).toStdString());
        if(key=="value") {
            if(observed_.isString())return VbaValue::string(observed_.toString().toStdString());
            if(observed_.isBool())return VbaValue::logical(observed_.toBool());
            return VbaValue::integer(static_cast<std::int16_t>(observed_.toInt()));
        }
        // MDBTools supplies values, not the original DAO Property.Type or
        // Inherited flag. Neither is inferred from the scalar shape.
        throw VbaRuntimeError(3251,"DAO: Original presentation property metadata not proven");
    }
    void assign(std::string_view,const VbaValue&) override {throw VbaRuntimeError(383,"DAO: Original presentation property is readonly");}
    void assignDefaultMember(const std::vector<VbaValue>& args,const VbaValue&) override {
        if(!args.empty())throw VbaRuntimeError(450,"DAO: Scalar property takes no indices");
        throw VbaRuntimeError(383,"DAO: Original presentation property is readonly");
    }
private:
    std::shared_ptr<NativeFieldPropertyState> state_;QString key_;QJsonValue observed_;QString identity_;
};
// Numeric native fields have a built-in precision setting, with Auto as
// the default. Unlike an observed imported property this is authored state.
class NativeDecimalPlacesProperty final : public VbaObject {
public:
    explicit NativeDecimalPlacesProperty(std::shared_ptr<NativeFieldPropertyState> state):state_(std::move(state)) {}
    std::string_view className() const override {return "Property";}
    bool isNativeType(std::string_view type) const override {return type=="dao.property";}
    bool hasScalarDefault() const override {return true;}
    VbaValue scalarValue() override {return member("Value",{});}
    void assignDefaultMember(const std::vector<VbaValue>& args,const VbaValue& value) override {if(!args.empty())throw VbaRuntimeError(450,"DAO: Scalar property takes no indices");assign("Value",value);}
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        if(!args.empty())throw VbaRuntimeError(450,"DAO: Property takes no arguments");
        const auto field=checkedField();const auto key=lower(name);
        if(key=="name")return VbaValue::string("DecimalPlaces");
        if(key=="type")return VbaValue::integer(2);
        if(key=="value")return VbaValue::byte(static_cast<unsigned char>(field.nativeDecimalPlaces.value_or(255)));
        if(key=="inherited")return VbaValue::logical(false);
        throw VbaRuntimeError(3251,"DAO: Native DecimalPlaces member unsupported");
    }
    void assign(std::string_view name,const VbaValue& value) override {
        (void)checkedField();if(lower(name)!="value")throw VbaRuntimeError(383,"DAO: Property metadata is readonly");
        state_->store("decimalplaces",VbaValue::byte(static_cast<unsigned char>(checkedNativeDecimalPlaces(value))));
    }
private:
    TableSchemaColumn checkedField() const {const auto field=state_->column();if(!field.nativeAttributes||!nativeNumericPresentationAllowed(field.sourceType,*field.nativeAttributes))throw VbaRuntimeError(3420,"DAO: Numeric field property context unavailable");return field;}
    std::shared_ptr<NativeFieldPropertyState> state_;
};
class NativeFieldProperties final : public VbaObject {
public:
    explicit NativeFieldProperties(std::shared_ptr<NativeFieldPropertyState> state):state_(std::move(state)) {}
    std::string_view className() const override {return "Properties";}bool isNativeType(std::string_view type) const override {return type=="dao.properties";}
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {const auto key=lower(name);if(key=="item") return VbaArgumentSignature{{"Index"},1};if(key=="append") return VbaArgumentSignature{{"Object"},1};if(key=="delete") return VbaArgumentSignature{{"Name"},1};return {};}
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        (void)state_->column();const auto key=lower(name);if(key=="refresh" && args.empty()) return {};if(key=="count") throw VbaRuntimeError(3251,"DAO: Complete Field.Properties catalog is not implemented");
        if(key=="item" || key=="delete") {if(args.size()!=1) throw VbaRuntimeError(450,"DAO: Properties lookup/delete takes one name");const auto scalar=scalarVbaValue(args[0]);if(scalar.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null property name");if(scalar.kind!=VbaValue::Kind::Text) throw VbaRuntimeError(3251,"DAO: Property ordinal catalog is not implemented");const auto requested=QString::fromStdString(scalar.text).toCaseFolded();if(accessFieldPresentationNames().contains(requested)&&!(requested=="inputmask"&&state_->column().nativeAttributes)) {
            const auto field=state_->column();
            if(requested=="decimalplaces"&&field.nativeAttributes) {
                if(!nativeNumericPresentationAllowed(field.sourceType,*field.nativeAttributes))throw VbaRuntimeError(3270,"DAO: Numeric property not available on this field");
                if(key=="delete")throw VbaRuntimeError(383,"DAO: Built-in field property cannot be deleted");
                return VbaValue::reference(std::make_shared<NativeDecimalPlacesProperty>(state_));
            }
            if(requested=="inputmask" && !field.sourceInputMaskProven)
                throw VbaRuntimeError(field.nativeAttributes?3270:3251,"DAO: InputMask provenance unavailable");
            if(!field.sourcePresentation)throw VbaRuntimeError(field.nativeAttributes?3270:3251,"DAO: Presentation property unavailable");
            if(!field.sourcePresentation->contains(requested))throw VbaRuntimeError(3270,"DAO: Property not found");
            if(key=="delete")throw VbaRuntimeError(383,"DAO: Original presentation property is readonly");
            return VbaValue::reference(std::make_shared<OriginalPresentationProperty>(state_,requested,field.sourcePresentation->value(requested),field.presentationIdentity));
        }if(nativeIntrinsicFieldProperties().contains(requested)) {if(!state_->intrinsic) throw VbaRuntimeError(3251,"DAO: Intrinsic field property context unavailable");(void)state_->intrinsic(requested.toStdString());if(key=="delete") throw VbaRuntimeError(383,"DAO: Built-in field properties cannot be deleted");return VbaValue::reference(std::make_shared<NativeIntrinsicFieldProperty>(state_,requested));}const auto property=nativeTextPropertyKey(requested);if(!state_->value(property)) throw VbaRuntimeError(3270,"DAO: Property not found");if(key=="delete") {state_->store(property,VbaValue{});return {};}auto value=std::make_shared<NativeFieldProperty>(state_,property);value->bindIdentity();return VbaValue::reference(value);}
        if(key=="append") {if(args.size()!=1 || args[0].kind!=VbaValue::Kind::Object) throw VbaRuntimeError(450,"DAO: Properties.Append requires a created Property");const auto property=std::dynamic_pointer_cast<DetachedTextProperty>(args[0].object);if(!property || property->attached_) throw VbaRuntimeError(3219,"DAO: Created unattached text Property required");if(state_->value(property->key_)) throw VbaRuntimeError(3367,"DAO: Property already exists");auto attached=std::make_shared<NativeFieldProperty>(state_,property->key_);state_->store(property->key_,VbaValue::string(property->value_.toStdString()));property->attached_=attached;try {attached->bindIdentity();}catch(...) {throw DaoStoredSchemaChange("DAO: Property stored; metadata reload failed, reopen the project");}return {};}
        throw VbaRuntimeError(3251,"DAO: Field.Properties operation is not implemented");
    }
    std::vector<VbaValue> enumerate() override {throw VbaRuntimeError(3251,"DAO: Complete Field.Properties enumeration is not implemented");}
private:std::shared_ptr<NativeFieldPropertyState> state_;
};
std::shared_ptr<VbaObject> makeNativeFieldProperties(TableSchemaReader reader,QString field,NativeFieldSetter setter,std::function<VbaValue(std::string_view)> intrinsic) {auto state=std::make_shared<NativeFieldPropertyState>(NativeFieldPropertyState{std::move(reader),std::move(field),std::move(setter),std::move(intrinsic)});(void)state->column();return std::make_shared<NativeFieldProperties>(std::move(state));}

enum class SchemaFieldCatalogKind { None,Query,Index,Relation };
VbaValue nativeSchemaFieldCatalogProperties(std::shared_ptr<VbaObject> owner,std::weak_ptr<VbaObject>& cache,
                                            SchemaFieldCatalogKind kind,const std::vector<VbaValue>& args);
class TableSchemaField final : public VbaObject,public std::enable_shared_from_this<TableSchemaField> {
public:
    TableSchemaField(TableSchemaReader reader,QString name,bool defaults=true,NativeFieldSetter setter={},QString sourceTable={},SchemaFieldCatalogKind catalogKind=SchemaFieldCatalogKind::None) : reader_(std::move(reader)),name_(std::move(name)),defaults_(defaults),setter_(std::move(setter)),sourceTable_(std::move(sourceTable)),catalogKind_(catalogKind) {}
    TableSchemaReader displayPropertyReader() const {return reader_;}
    TableSchemaReader storeDisplayProperty(const QString& key,const VbaValue& value) {if(!setter_) throw VbaRuntimeError(383,"DAO: Field properties are readonly");auto next=setter_(name_,key.toStdString(),value);reader_=std::move(next);return reader_;}
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {if(lower(name)=="properties") return VbaArgumentSignature{{"Index"},0};return {};}
    std::string_view className() const override { return "Field"; }
    bool isNativeType(std::string_view type) const override { return type=="dao.field" || type=="dao.field2"; }
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        if(lower(name)=="properties") {
            if(catalogKind_!=SchemaFieldCatalogKind::None) {
                (void)member("Name",{});
                return nativeSchemaFieldCatalogProperties(shared_from_this(),properties_,catalogKind_,args);
            }
            if(!defaults_) throw VbaRuntimeError(3251,"DAO: Schema field properties are not proven");const auto self=shared_from_this();bool native=false;for(const auto& column:reader_()) if(column.name.compare(name_,Qt::CaseInsensitive)==0) native=column.nativeAttributes.has_value();NativeFieldSetter setter;if(setter_ && native) setter=[self](const QString&,std::string_view key,const VbaValue& value) {if(key=="caption" || key=="description" || key=="format" || key=="decimalplaces" || key=="inputmask") return self->storeDisplayProperty(QString::fromUtf8(key.data(),key.size()),value);self->assign(key,value);return self->displayPropertyReader();};auto properties=makeNativeFieldProperties(reader_,name_,setter,[self](std::string_view key) {return self->member(key,{});});if(args.empty() || (args.size()==1 && args[0].kind==VbaValue::Kind::Missing)) return VbaValue::reference(properties);return properties->member("Item",args);}
        if(!args.empty()) throw VbaRuntimeError(450,"DAO schema field properties take no arguments");
        const auto columns=reader_();
        int position=-1;
        for(int i=0;i<columns.size();++i) if(columns[i].name.compare(name_,Qt::CaseInsensitive)==0) {
            if(position>=0) throw VbaRuntimeError(5,"DAO schema field name ambiguous"); position=i;
        }
        if(position<0) throw VbaRuntimeError(3420,"DAO schema field unavailable");
        const auto key=lower(name);
        if(key=="name") return VbaValue::string(columns[position].name.toStdString());
        if(key=="sourcefield" || key=="sourcetable") {
            const auto origin=sourceTable_.isEmpty() ? columns[position].fieldOrigin : QPair<QString,QString>{sourceTable_,columns[position].name};
            if(!columns[position].provenQueryOrigin && (origin.first.isEmpty() || origin.second.isEmpty())) throw VbaRuntimeError(3251,"DAO: Schema field physical origin is not proven");
            return VbaValue::string((key=="sourcetable" ? origin.first : origin.second).toStdString());
        }

        if(defaults_ && key=="validationtext" && columns[position].nativeAttributes) return VbaValue::string(columns[position].validationText.toStdString());
        if(defaults_ && key=="validationrule" && columns[position].nativeAttributes) return VbaValue::string(columns[position].validationRule.toStdString());
        if(defaults_ && key=="required" && columns[position].required) return VbaValue::logical(*columns[position].required);
        if(defaults_ && key=="allowzerolength" && columns[position].allowZeroLength) return VbaValue::logical(*columns[position].allowZeroLength);
        if(defaults_ && columns[position].nativeAttributes) {
            if(key=="attributes") return VbaValue::longInteger(*columns[position].nativeAttributes);
            if(key=="dataupdatable") return VbaValue::logical(false);
        }
        if(key=="attributes" && columns[position].indexAttributes>=0) return VbaValue::longInteger(columns[position].indexAttributes);
        if(defaults_ && columns[position].generatorAttributes>=0) {
            if(key=="attributes") return VbaValue::longInteger(columns[position].generatorAttributes);
            if(key=="dataupdatable") return VbaValue::logical(false); // TableDef field has no data buffer.
        }
        if(key=="foreignname") {
            if(columns[position].foreignName.isNull()) throw VbaRuntimeError(3251,"ForeignName is proven only for Relation fields");
            return VbaValue::string(columns[position].foreignName.toStdString());
        }
        if(key=="ordinalposition") {
            if(catalogKind_==SchemaFieldCatalogKind::Index||catalogKind_==SchemaFieldCatalogKind::Relation)
                throw VbaRuntimeError(3251,"DAO: OrdinalPosition is not supported on index/relation fields");
            return integerCount(position);
        }
        if(key=="defaultvalue") {
            if(!defaults_) throw VbaRuntimeError(3251,"QueryDef field default is not proven");
            const auto expression=nativeFieldDefaultExpression(columns[position]);
            if(!expression) throw VbaRuntimeError(3251,"Schema Field.DefaultValue is not proven");
            return VbaValue::string(expression->toStdString());
        }
        if(key=="type" || key=="size" || key=="iscomplex") {
            const auto& column=columns[position];
            const int code=column.sourceType ? column.sourceType : provenDaoFieldType(column.type);
            if(code<=0) throw VbaRuntimeError(3251,"DAO schema field type is not proven");
            if(key=="iscomplex") return VbaValue::logical(code==101);
            if(key=="size" && column.provenQuerySize)return VbaValue::longInteger(*column.provenQuerySize);
            if(key=="size" && code==10 && column.sourceSize>0) return VbaValue::longInteger(column.sourceSize);
            return key=="size" ? fixedDaoFieldSize(code) : VbaValue::integer(static_cast<std::int16_t>(code));
        }
        throw VbaRuntimeError(3251,"DAO schema field property is unsupported");
    }
    void assignIndexedMember(std::string_view name,const std::vector<VbaValue>& args,const VbaValue& value) override {if(lower(name)!="properties" || args.size()!=1) throw VbaRuntimeError(438,"DAO: Indexed field property assignment unsupported");member("Properties",args).object->assign("Value",value);}
    void assign(std::string_view name,const VbaValue& value) override {
        (void)reader_();const auto key=lower(name);
        if(!setter_ || (key!="required" && key!="defaultvalue" && key!="size" && key!="name" && key!="allowzerolength" && key!="validationrule" && key!="validationtext" && key!="ordinalposition")) throw VbaRuntimeError(383,"DAO schema field property is read-only");
        bool native=false,provenImported=false;for(const auto& column:reader_()) if(column.name.compare(name_,Qt::CaseInsensitive)==0) {
            native=column.nativeAttributes.has_value()&&column.required.has_value();
            provenImported=!column.nativeAttributes&&column.sourceDisplayProven&&column.sourceType>0;
        }
        if(!native&&!(key=="name"&&provenImported))throw VbaRuntimeError(383,"DAO: Original/unproven schema fields remain read-only");
        const auto scalar=scalarVbaValue(value);(void)reader_();auto next=setter_(name_,key,scalar);reader_=std::move(next);if(key=="name") name_=text(scalar.asText());
    }
private: TableSchemaReader reader_; QString name_; bool defaults_{};NativeFieldSetter setter_;QString sourceTable_;
    SchemaFieldCatalogKind catalogKind_{SchemaFieldCatalogKind::None};std::weak_ptr<VbaObject> properties_;
};
std::shared_ptr<VbaObject> createExistingTableField(QSqlDatabase db,const QString& table,const std::vector<VbaValue>& args);
void mutateExistingTableField(QSqlDatabase db,const QString& table,const VbaValue& value,bool erase);
class TableSchemaFields final : public VbaObject {
public:
    explicit TableSchemaFields(TableSchemaReader reader,bool defaults=true,std::function<void(const VbaValue&,bool)> mutation={},std::function<TableSchemaReader()> refresher={},NativeFieldSetter setter={},QString sourceTable={}) : reader_(std::move(reader)),defaults_(defaults),mutation_(std::move(mutation)),refresher_(std::move(refresher)),setter_(std::move(setter)),sourceTable_(std::move(sourceTable)) {}
    TableSchemaFields(TableSchemaReader reader,bool defaults,SchemaFieldCatalogKind kind):TableSchemaFields(std::move(reader),defaults) {catalogKind_=kind;}
    std::string_view className() const override { return "Fields"; }
    bool isNativeType(std::string_view type) const override { return type=="dao.fields"; }
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        const auto key=lower(name);if(key=="item") return VbaArgumentSignature{{"Index"},1};if(mutation_ && key=="append") return VbaArgumentSignature{{"Object"},1};if(mutation_ && key=="delete") return VbaArgumentSignature{{"Name"},1};return {};
    }
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        const auto key=lower(name);
        if(key=="refresh" && refresher_) {
            if(!args.empty()) throw VbaRuntimeError(450,"DAO: Fields.Refresh takes no arguments");
            if(*epoch_==std::numeric_limits<quint64>::max()) throw VbaRuntimeError(6,"DAO: Field collection generation overflow");
            auto candidate=refresher_();(void)candidate();reader_=std::move(candidate);++*epoch_;fields_.clear();return {};
        }
        const auto columns=reader_();
        if(mutation_ && (key=="append" || key=="delete")) {if(args.size()!=1) throw VbaRuntimeError(450,"DAO: Field/name required");mutation_(args[0],key=="delete");return {};}
        if(key=="count" && args.empty()) return integerCount(columns.size());
        if(key=="refresh" && args.empty()) return {};
        if(key!="item") throw VbaRuntimeError(438,"DAO schema Fields member unsupported");
        if(args.size()!=1) throw VbaRuntimeError(450,"DAO schema Fields requires one index");
        const auto value=scalarVbaValue(args[0]);
        if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"Invalid Null schema field index");
        int position=-1;
        if(value.kind==VbaValue::Kind::Text) {
            const auto requested=text(value.asText());
            for(int i=0;i<columns.size();++i) if(columns[i].name.compare(requested,Qt::CaseInsensitive)==0) {
                if(position>=0) throw VbaRuntimeError(5,"DAO schema field name ambiguous"); position=i;
            }
        } else {
            const auto index=coerceVbaModuleValue(value,"long").number;
            if(index>=0 && index<columns.size()) position=static_cast<int>(index);
        }
        if(position<0) throw VbaRuntimeError(3265,"DAO schema field index not found");
        const auto column=columns[position].name;
        auto& cached=fields_[column.toCaseFolded()]; auto field=cached.lock();
        if(!field) {const auto reader=reader_;const auto epoch=epoch_;const auto generation=*epoch;
            field=std::make_shared<TableSchemaField>([reader,epoch,generation] {if(*epoch!=generation) throw VbaRuntimeError(3420,"DAO: Field object predates collection refresh");return reader();},column,defaults_,setter_,sourceTable_,catalogKind_);cached=field;}
        return VbaValue::reference(field);
    }
    VbaValue item(std::string_view name) override { return member("Item",{VbaValue::string(std::string(name))}); }
    std::vector<VbaValue> enumerate() override {
        const auto columns=reader_(); std::vector<VbaValue> result;
        for(const auto& column:columns) result.push_back(member("Item",{VbaValue::string(column.name.toStdString())}));
        return result;
    }
private: TableSchemaReader reader_; QMap<QString,std::weak_ptr<TableSchemaField>> fields_; bool defaults_{};std::function<void(const VbaValue&,bool)> mutation_;std::function<TableSchemaReader()> refresher_;std::shared_ptr<quint64> epoch_{std::make_shared<quint64>(0)};NativeFieldSetter setter_;QString sourceTable_;SchemaFieldCatalogKind catalogKind_{SchemaFieldCatalogKind::None};
};
bool sameQueryFieldColumns(const QVector<TableSchemaColumn>& left,const QVector<TableSchemaColumn>& right) {
    if(left.size()!=right.size()) return false;
    for(int i=0;i<left.size();++i) if(left[i].name!=right[i].name || left[i].type!=right[i].type || left[i].fieldOrigin!=right[i].fieldOrigin || left[i].sourceType!=right[i].sourceType || left[i].provenQuerySize!=right[i].provenQuerySize || left[i].provenQueryOrigin!=right[i].provenQueryOrigin) return false;
    return true;
}
std::shared_ptr<VbaObject> QueryDefinition::fields() {
    const auto version=fieldSchemaVersion(),rollback=workspace_->rollbackRevision;
    const auto columns=queryFieldColumns(); auto collection=fields_.lock();
    if(!collection || fieldGeneration_!=generation_ || fieldSchema_!=version || fieldRollback_!=rollback
        || !sameQueryFieldColumns(fieldColumns_,columns)) {
        const auto self=shared_from_this(); const auto generation=generation_;
        collection=std::make_shared<TableSchemaFields>([self,generation,version,rollback,columns] {
            self->alive();
            if(self->generation_!=generation || self->workspace_->rollbackRevision!=rollback || self->fieldSchemaVersion()!=version
                || (self->owned_ && self->ownedSource()!=self->source_))
                throw VbaRuntimeError(3420,"DAO: QueryDef.Fields metadata was invalidated");
            const auto fresh=self->queryFieldColumns();
            if(!sameQueryFieldColumns(columns,fresh)) throw VbaRuntimeError(3420,"DAO: QueryDef field metadata changed");
            return fresh;
        },false,SchemaFieldCatalogKind::Query);
        fields_=collection; fieldColumns_=columns; fieldGeneration_=generation_; fieldSchema_=version; fieldRollback_=rollback;
    }
    return collection;
}
// Only ordinary, single ascending fields have an unambiguous bounded
// IgnoreNulls contract. Never reinterpret an imported logical index or a
// multi-column/unique/required combination as a partial native index.
void validateIgnoreNullsShape(const AccessSourceIndex& index) {
    if((index.flags&2) && (index.kind!=0 || index.flags!=2 || index.columns.size()!=1 || index.descending.size()!=1 || index.descending.front()))
        throw VbaRuntimeError(3251,"DAO: IgnoreNulls requires one ascending ordinary nonunique index field");
}
QString nativeSecondaryIndexSql(const QString& table,const AccessSourceIndex& index,bool qualified=true) {
    validateIgnoreNullsShape(index);
    QStringList fields;for(int i=0;i<index.columns.size();++i)fields.append(quote(index.columns[i])+(index.descending[i]?" DESC":" ASC"));
    return QString("CREATE ")+((index.flags&1)?"UNIQUE ":"")+"INDEX "+(qualified?"main.":"")+quote(table+"_"+index.name)+" ON "+quote(table)+" ("+fields.join(',')+")"+((index.flags&2)?" WHERE "+quote(index.columns.front())+" IS NOT NULL":QString{});
}
struct NativeIndexData {
    AccessSourceIndex source;
    QByteArray definition;
    bool operator==(const NativeIndexData&) const = default;
};
QVector<NativeIndexData> readNativeIndexCatalog(QSqlDatabase db,const QString& table) {
    workspaceState(db)->check(); QSqlQuery query(db);
    if(!query.exec("SELECT type FROM main.sqlite_schema WHERE name='_la_access_indexes'")) queryFailure(query);
    if(!query.next() || query.value(0).toString()!="table" || query.next()) throw VbaRuntimeError(3251,"DAO: Original index identities are unavailable"); query.finish();
    if(!query.exec("PRAGMA main.table_info('_la_access_indexes')")) queryFailure(query); int shape=0;
    const QStringList expected{"table_name","definition"};
    while(query.next()) if(shape>=expected.size() || query.value(1).toString()!=expected[shape++]) throw VbaRuntimeError(3251,"DAO: Index catalog shape invalid");
    if(shape!=2) throw VbaRuntimeError(3251,"DAO: Index catalog shape invalid"); query.finish();
    query.prepare("SELECT definition FROM main._la_access_indexes WHERE table_name=? COLLATE NOCASE"); query.addBindValue(table);
    if(!query.exec()) queryFailure(query);
    if(!query.next() || query.value(0).isNull()) throw VbaRuntimeError(3251,"DAO: Original index identities are unavailable");
    const auto definition=query.value(0).toString().toUtf8();
    if(query.next()) throw VbaRuntimeError(3251,"DAO: Original index definitions are ambiguous"); query.finish();
    QStringList columns,primary; QMap<QString,bool> required; QMap<QString,QString> types; QMap<int,QString> keyOrder;
    if(!query.exec("PRAGMA main.table_info("+quote(table)+")")) queryFailure(query);
    while(query.next()) {
        const auto name=query.value(1).toString(); columns.append(name); types.insert(name,query.value(2).toString()); required.insert(name,query.value(3).toBool());
        if(query.value(5).toInt()>0) keyOrder.insert(query.value(5).toInt(),name);
    }
    for(auto it=keyOrder.cbegin();it!=keyOrder.cend();++it) { if(it.key()!=primary.size()+1) throw VbaRuntimeError(3251,"DAO: Primary key order invalid"); primary.append(it.value()); }
    QVector<AccessSourceIndex> source;
    try { source=checkedAccessSourceIndexes(definition,columns); }
    catch(const std::exception&) { throw VbaRuntimeError(3251,"DAO: Original index definitions cannot be verified"); }
    struct Actual { QString name,origin; bool unique{},partial{}; QStringList columns; QVector<bool> descending; };
    QVector<Actual> actual;
    if(!query.exec("PRAGMA main.index_list("+quote(table)+")")) queryFailure(query);
    while(query.next()) {
        if(actual.size()>=4096) throw VbaRuntimeError(3251,"DAO: Index catalog bound exceeded");
        Actual index; index.name=query.value(1).toString(); index.unique=query.value(2).toBool(); index.origin=query.value(3).toString();index.partial=query.value(4).toBool();
        QSqlQuery fields(db); if(!fields.exec("PRAGMA main.index_xinfo("+quote(index.name)+")")) queryFailure(fields);
        while(fields.next()) if(fields.value(5).toBool()) {
            if(fields.value(1).toInt()<0 || fields.value(4).toString()!="BINARY") throw VbaRuntimeError(3251,"DAO: Expression/collated index metadata unsupported");
            index.columns.append(fields.value(2).toString()); index.descending.append(fields.value(3).toBool());
        }
        actual.append(index);
    }
    QVector<NativeIndexData> result; int primaryCount=0;
    for(const auto& index:source) {
        if(index.kind==2 || (index.flags&~(128|8|2|1))) throw VbaRuntimeError(3251,"DAO: Logical/unknown index semantics unsupported");
        validateIgnoreNullsShape(index);
        if(index.flags&2) {
            const auto schema=readTableSchemaColumns(db,table);bool owned=false;
            for(const auto& field:schema)if(field.name==index.columns.front())owned=field.nativeAttributes.has_value()&&field.required.has_value()&&!*field.required&&!required.value(field.name)&&((field.sourceType>=2&&field.sourceType<=4)||field.sourceType==10);
            if(!owned)throw VbaRuntimeError(3251,"DAO: IgnoreNulls requires an owned nullable integral or Short Text field");
        }
        if(index.flags&8) for(const auto& field:index.columns) if(!required.value(field)) throw VbaRuntimeError(3251,"DAO: Required index constraint is unproven");
        int found=-1;
        if(index.kind==1) { ++primaryCount; if(index.columns!=primary) throw VbaRuntimeError(3251,"DAO: Original primary key does not match table"); }
        for(int i=0;i<actual.size();++i) {
            const auto& native=actual[i];
            const bool identity=index.kind==1 ? native.origin=="pk" : native.origin=="c" && native.name==table+"_"+index.name;
            if(identity && native.unique==((index.flags&1)!=0) && native.partial==((index.flags&2)!=0) && native.columns==index.columns && native.descending==index.descending) {
                if(found>=0) throw VbaRuntimeError(3251,"DAO: Native index identity ambiguous"); found=i;
            }
        }
        if(found>=0) {
            if(index.flags&2) {
                QSqlQuery ddl(db);ddl.prepare("SELECT sql FROM main.sqlite_schema WHERE type='index' AND name=? AND tbl_name=?");ddl.addBindValue(actual[found].name);ddl.addBindValue(table);
                if(!ddl.exec()||!ddl.next())queryFailure(ddl);
                const auto sql=ddl.value(0).toString();if(ddl.next()||!equivalentNativeSchemaSql(sql,nativeSecondaryIndexSql(table,index,false)))throw VbaRuntimeError(3251,"DAO: IgnoreNulls physical predicate is not proven");
            }
            actual.removeAt(found);
        }
        else if(!(index.kind==1 && index.columns.size()==1 && !index.descending[0] && types.value(index.columns[0]).compare("INTEGER",Qt::CaseInsensitive)==0))
            throw VbaRuntimeError(3251,"DAO: Original index does not match native constraint");
        result.append({index,definition});
    }
    if(!actual.isEmpty() || primaryCount!=(primary.isEmpty() ? 0 : 1)) throw VbaRuntimeError(3251,"DAO: Native index catalog is incomplete");
    return result;
}
NativeRecordsetIndex checkedRecordsetIndex(QSqlDatabase db,const QString& source,const QString& requested) {
    QString table;for(const auto& name:nativeTableNames(db)) if(name.compare(source,Qt::CaseInsensitive)==0) {table=name;break;}if(table.isEmpty()) throw VbaRuntimeError(3251,"DAO: Index requires a physical main table");std::optional<AccessSourceIndex> selected;for(const auto& index:readNativeIndexCatalog(db,table)) if(index.source.name.compare(requested,Qt::CaseInsensitive)==0) selected=index.source;if(!selected) throw VbaRuntimeError(3265,"DAO: Index not found");const auto schema=readTableSchemaColumns(db,table);QSet<QString> required;QMap<QString,QString> declarations;QSqlQuery columns(db);if(!columns.exec("PRAGMA main.table_info("+quote(table)+")")) queryFailure(columns);while(columns.next()) {const auto name=columns.value(1).toString();if(columns.value(3).toBool()) required.insert(name.toCaseFolded());declarations.insert(name.toCaseFolded(),columns.value(2).toString().trimmed().toUpper());}
    NativeRecordsetIndex result{selected->name,selected->columns,{},selected->descending,{},{},{},static_cast<bool>(selected->flags&2)};
    std::optional<QMap<QString,QPair<int,int>>> decimalShapes;
    QString tableSql;const auto ensureTableSql=[&]{if(!tableSql.isEmpty())return;QSqlQuery ddl(db);ddl.prepare("SELECT sql FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE");ddl.addBindValue(table);if(!ddl.exec())queryFailure(ddl);if(ddl.next())tableSql=ddl.value(0).toString();};
    for(const auto& name:selected->columns) {
        const auto key=name.toCaseFolded();
        std::optional<TableSchemaColumn> field;
        for(const auto& column:schema) if(column.name==name) field=column;
        if(!field)throw VbaRuntimeError(3251,"DAO: Index field metadata unavailable");
        const bool nullable=!required.contains(key);
        const bool decimal=field->sourceType==20&&field->type=="DECIMAL_EXACT"&&declarations.value(key)=="DECIMAL_EXACT";
        if(nullable) {
            // Only own native nonunique ascending indexes with included
            // NULL entries. Unique nullable keys and imported/descending
            // cases require separate Jet semantics and proof.
            const bool integral=field->sourceType>=2&&field->sourceType<=4&&
                declarations.value(key)==QString("INTEGER")+QString::number(field->sourceType==2?1:field->sourceType==3?2:4);
            const bool text=field->sourceType==10&&field->sourceSize>0;
            // New scalar types must use the same intrinsic checked storage
            // as explicitly authored fields and fully promoted make-tables.
            const bool scalar=field->sourceType>=5&&field->sourceType<=8;
            if(selected->kind!=0||(selected->flags&(1|8))||selected->descending.contains(true)||
               !field->nativeAttributes||!field->required.has_value()||*field->required||(!integral&&!text&&!decimal&&!scalar))
                throw VbaRuntimeError(3251,"DAO: Nullable Index requires an owned ascending nonunique checked scalar, Short Text or exact Decimal field");
            if(scalar) {
                const auto intrinsic=intrinsicMakeTableField(field->sourceType,field->sourceSize,name);
                const QMap<int,QString> expected{{5,"CURRENCY_REAL"},{6,"SINGLE_REAL"},{7,"DOUBLE"},{8,"DATETIME"}};
                ensureTableSql();QSqlQuery proof(db);
                if(!proof.prepare("SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE OR name COLLATE NOCASE IN ('_la_table_schema','_la_access_indexes')"))queryFailure(proof);
                proof.addBindValue(table);if(!proof.exec())queryFailure(proof);
                if(proof.next())throw VbaRuntimeError(3251,"DAO: Nullable scalar index requires an unshadowed table and metadata");proof.finish();
                if(!proof.exec("PRAGMA ignore_check_constraints")||!proof.next())queryFailure(proof);
                if(proof.value(0).toInt()!=0)throw VbaRuntimeError(3251,"DAO: Nullable scalar index requires enabled CHECK constraints");proof.finish();
                if(declarations.value(key)!=intrinsic.declaration || field->type!=expected.value(field->sourceType) ||
                   (field->sourceType==8&&!field->canonicalDate.value_or(false)) ||
                   !hasExactNativeCheck(tableSql,intrinsic.check,true))
                    throw VbaRuntimeError(3251,"DAO: Nullable scalar index requires canonical native physical storage");
            }
        }
        result.nullable.append(nullable);
        result.decimalShapes.append(QPair<int,int>{});
        if(decimal) {
            if(!field->nativeAttributes||!field->required.has_value())
                throw VbaRuntimeError(3251,"DAO: Decimal index requires an owned native field");
            if(!decimalShapes)decimalShapes=checkedDecimalOperationShapes(db,table,schema);
            const auto shape=decimalShapes->constFind(key);
            if(shape==decimalShapes->cend())throw VbaRuntimeError(3251,"DAO: Decimal index requires verified physical precision/scale");
            result.types.append("DECIMAL_EXACT");result.textSizes.append(0);result.decimalShapes.last()=*shape;continue;
        }
        auto declaration=declarations.value(key);declaration.remove(QRegularExpression("\\s+"));const auto shortText=QString("VARCHAR(")+QString::number(field->sourceSize)+")";
        if(field->sourceType==10 && field->nativeAttributes && field->sourceSize>0 && (declaration=="TEXT" || declaration==shortText)) {
            // Native BINARY comparison is deliberately not a Jet locale claim.
            ensureTableSql();const auto bracket='['+QString(name).replace("]","]]")+']';const auto size=QString::number(field->sourceSize);const auto check=[&](const QString& id){return hasExactNativeCheck(tableSql,"linaccess_jet_text_capacity("+id+","+size+")") || hasExactNativeCheck(tableSql,"linaccess_jet_text_capacity ( "+id+" , "+size+" )");};
            QSqlQuery encoding(db);if(!encoding.exec("PRAGMA main.encoding") || !encoding.next() || encoding.value(0).toString().compare("UTF-8",Qt::CaseInsensitive)!=0 || (!check(quote(name)) && !check(bracket)))throw VbaRuntimeError(3251,"DAO: Text index requires checked UTF-8 native storage");
            result.types.append("TEXT");result.textSizes.append(field->sourceSize);continue;
        } else if(!field->nativeAttributes && field->sourceType>=2 && field->sourceType<=4 && QSet<QString>{"INTEGER","INT","INTEGER1","INTEGER2","INTEGER4"}.contains(declarations.value(key))) {
            // Original imported Jet integral keys have their source subtype
            // and actual physical index metadata. Validate every loaded cell.
            result.types.append(field->sourceType==2?"INTEGER1":field->sourceType==3?"INTEGER2":"INTEGER4");result.textSizes.append(0);continue;
        } else if(field->sourceType==5 && field->type=="CURRENCY_TICKS" && declarations.value(key)=="CURRENCY_TICKS") {
            // Imported Currency fields lack DAO native attributes. Verify the actual integer constraint.
            ensureTableSql();
            const auto quoted=quote(name);
            if(!hasExactNativeCheck(tableSql,"typeof("+quoted+") IN ('integer','null')")
                && !hasExactNativeCheck(tableSql,quoted+" IS NULL OR typeof("+quoted+")='integer'"))
                throw VbaRuntimeError(3251,"DAO: Currency index requires checked integer tick storage");
        } else if(!field->nativeAttributes
            || (!(field->sourceType>=1 && field->sourceType<=7)
                && !(field->sourceType==8 && field->canonicalDate.value_or(false) && declarations.value(key)=="DATETIME"))
            || (field->sourceType==5 && !exactNativeCurrencyColumn(db,table,*field))
            || (field->sourceType==6 && declarations.value(key)!="SINGLE_REAL")) {
            throw VbaRuntimeError(3251,"DAO: Index navigation requires proven non-null native numeric, Date or Text keys, or imported integral keys");
        }
        result.types.append(field->type);result.textSizes.append(0);
    }
    return result;
}
using NativeIndexReader=std::function<QVector<NativeIndexData>()>;
bool nativeIndexNameWritable(const AccessSourceIndex& index) {
    return (index.flags&~(1|8|2))==0&&(index.kind==0||(index.kind==1&&(index.flags&1)));
}
std::pair<NativeIndexReader,NativeIndexData> renameNativeIndex(QSqlDatabase db,const QString& table,const NativeIndexData& expected,const QString& renamed);
// A named Property is a live view of its owner. Reuse the owner's generation,
// rollback and provenance checks on every access, including metadata reads.
// A partial list of proven names cannot provide Access ordinals or Count.
class CatalogProperties final : public VbaObject,public std::enable_shared_from_this<CatalogProperties> {
    class Property final : public VbaObject {
    public:
        Property(std::shared_ptr<CatalogProperties> parent,QString name,int type)
            :parent_(std::move(parent)),name_(name.toStdString()),type_(type) {}
        std::string_view className() const override { return "Property"; }
        bool isNativeType(std::string_view type) const override { return type=="dao.property"; }
        bool hasScalarDefault() const override { return true; }
        VbaValue scalarValue() override { return parent_->owner_->member(name_,{}); }
        VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
            if(!args.empty()) throw VbaRuntimeError(450,"DAO: Property takes no arguments");
            const auto key=lower(name);
            if(key=="value") return scalarValue();
            (void)parent_->owner_->member("Name",{});
            if(key=="name") return VbaValue::string(name_);
            if(key=="type") {
                if(type_<=0)throw VbaRuntimeError(3251,"DAO: Catalog Property.Type is not proven");
                return integerCount(type_);
            }
            throw VbaRuntimeError(3251,"DAO: Catalog property metadata unavailable");
        }
        void assign(std::string_view name,const VbaValue& value) override {
            (void)parent_->owner_->member("Name",{});
            if(lower(name)!="value") throw VbaRuntimeError(383,"DAO: Property metadata is read-only");
            parent_->owner_->assign(name_,value);
        }
        void assignDefaultMember(const std::vector<VbaValue>& args,const VbaValue& value) override {
            if(!args.empty()) throw VbaRuntimeError(450,"DAO: Property takes no indices");
            assign("Value",value);
        }
    private:
        std::shared_ptr<CatalogProperties> parent_;
        std::string name_;
        int type_;
    };
public:
    using Names=QMap<QString,int>;
    CatalogProperties(std::shared_ptr<VbaObject> owner,const Names& names)
        :owner_(std::move(owner)),names_(names) {}
    std::string_view className() const override { return "Properties"; }
    bool isNativeType(std::string_view type) const override { return type=="dao.properties"; }
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        if(lower(name)=="item") return VbaArgumentSignature{{"Index"},1};
        if(lower(name)=="delete") return VbaArgumentSignature{{"Name"},1};
        return {};
    }
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        (void)owner_->member("Name",{});
        const auto key=lower(name);
        if(key=="refresh") {
            if(!args.empty()) throw VbaRuntimeError(450,"DAO: Properties.Refresh takes no arguments");
            return {};
        }
        if(key!="item" && key!="delete") throw VbaRuntimeError(3251,"DAO: Only named catalog properties are supported");
        if(args.size()!=1 || args[0].kind==VbaValue::Kind::Missing) throw VbaRuntimeError(450,"DAO: One property name is required");
        const auto requested=scalarVbaValue(args[0]);
        if(requested.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null property name");
        if(requested.kind!=VbaValue::Kind::Text) throw VbaRuntimeError(3251,"DAO: Catalog property ordinals are not proven");
        const auto property=text(requested.text);
        for(auto it=names_.cbegin();it!=names_.cend();++it) {
            if(it.key().compare(property,Qt::CaseInsensitive)!=0) continue;
            (void)owner_->member(it.key().toStdString(),{});
            if(key=="delete") throw VbaRuntimeError(383,"DAO: Built-in catalog properties cannot be deleted");
            auto item=items_.value(it.key()).lock();
            if(!item) {
                item=std::make_shared<Property>(shared_from_this(),it.key(),it.value());
                items_.insert(it.key(),item);
            }
            return VbaValue::reference(item);
        }
        throw VbaRuntimeError(3251,"DAO: Catalog property is not proven");
    }
    std::vector<VbaValue> enumerate() override {
        (void)owner_->member("Name",{});
        throw VbaRuntimeError(3251,"DAO: Catalog property enumeration is incomplete");
    }
    void assignIndexedMember(std::string_view name,const std::vector<VbaValue>& args,const VbaValue& value) override {
        if(lower(name)!="item") throw VbaRuntimeError(438,"DAO: Unsupported indexed property assignment");
        member("Item",args).object->assign("Value",value);
    }
    static VbaValue get(std::shared_ptr<VbaObject> owner,std::weak_ptr<VbaObject>& cache,
                        const Names& names,const std::vector<VbaValue>& args) {
        if(args.size()>1) throw VbaRuntimeError(450,"DAO: Properties takes at most one name");
        auto collection=cache.lock();
        if(!collection) {
            collection=std::make_shared<CatalogProperties>(std::move(owner),names);
            cache=collection;
        }
        if(args.empty() || args[0].kind==VbaValue::Kind::Missing) return VbaValue::reference(collection);
        return collection->member("Item",args);
    }
private:
    std::shared_ptr<VbaObject> owner_;
    Names names_;
    QMap<QString,std::weak_ptr<VbaObject>> items_;
};

VbaValue nativeQueryCatalogProperties(std::shared_ptr<VbaObject> owner,std::weak_ptr<VbaObject>& cache,
                                      bool parameter,const std::vector<VbaValue>& args) {
    // Named built-ins only. A Parameter.Value Variant and QueryDef.SQL string
    // have no separately proven DAO Property.Type in the current receipt.
    const CatalogProperties::Names names=parameter
        ? CatalogProperties::Names{{"Name",10},{"Type",3},{"Value",-1}}
        : CatalogProperties::Names{{"Name",10},{"Type",3},{"SQL",-1},{"RecordsAffected",4}};
    return CatalogProperties::get(std::move(owner),cache,names,args);
}

VbaValue nativeSchemaFieldCatalogProperties(std::shared_ptr<VbaObject> owner,std::weak_ptr<VbaObject>& cache,
                                            SchemaFieldCatalogKind kind,const std::vector<VbaValue>& args) {
    // Use the existing owner-specific getter and provenance/identity
    // checks. Index and relation fields are not table/query result fields.
    static const CatalogProperties::Names query{{"Name",10},{"Type",3},{"Size",4},
        {"SourceField",10},{"SourceTable",10},{"OrdinalPosition",3}};
    static const CatalogProperties::Names index{{"Name",10},{"Attributes",4}};
    static const CatalogProperties::Names relation{{"Name",10},{"ForeignName",10}};
    if(kind==SchemaFieldCatalogKind::None)throw VbaRuntimeError(3251,"DAO: Field catalog is not proven");
    const auto& names=kind==SchemaFieldCatalogKind::Query?query:kind==SchemaFieldCatalogKind::Index?index:relation;
    return CatalogProperties::get(std::move(owner),cache,names,args);
}

class NativeIndex final : public VbaObject,public std::enable_shared_from_this<NativeIndex> {
public:
    NativeIndex(NativeIndexReader reader,NativeIndexData data,QSqlDatabase database,QString table) : reader_(std::move(reader)),data_(std::move(data)),db_(std::move(database)),table_(std::move(table)) {}
    std::string_view className() const override { return "Index"; }
    bool isNativeType(std::string_view type) const override { return type=="dao.index"; }
    bool matches(const NativeIndexData& data) const { return data_==data; }
    void check() const {
        for(const auto& row:reader_()) if(row.source.name.compare(data_.source.name,Qt::CaseInsensitive)==0 && row==data_) return;
        throw VbaRuntimeError(3420,"DAO: Index definition changed");
    }
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        if(lower(name)=="properties") return VbaArgumentSignature{{"Index"},0};
        if(lower(name)=="fields") return VbaArgumentSignature{{"Index"},0}; return {};
    }
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        check(); const auto key=lower(name);
        if(key=="properties") {
            static const CatalogProperties::Names names{{"Name",10},{"Primary",1},{"Unique",1},{"Required",1},{"IgnoreNulls",1},{"DistinctCount",4}};
            return CatalogProperties::get(shared_from_this(),properties_,names,args);
        }
        if(key=="fields") {
            if(args.size()>1) throw VbaRuntimeError(450,"DAO: Index.Fields takes at most one index");
            auto fields=fields_.lock();
            if(!fields) {
                const auto self=shared_from_this(); fields=std::make_shared<TableSchemaFields>([self] {
                    self->check(); QVector<TableSchemaColumn> result;
                    for(int i=0;i<self->data_.source.columns.size();++i) {
                        TableSchemaColumn field; field.name=self->data_.source.columns[i]; field.indexAttributes=self->data_.source.descending[i] ? 1 : 0; result.append(field);
                    }
                    return result;
                },false,SchemaFieldCatalogKind::Index); fields_=fields;
            }
            return args.empty() || args[0].kind==VbaValue::Kind::Missing ? VbaValue::reference(fields) : fields->member("Item",args);
        }
        if(!args.empty()) throw VbaRuntimeError(450,"DAO: Index property takes no arguments");
        if(key=="name") return VbaValue::string(data_.source.name.toStdString());
        if(key=="primary") return VbaValue::logical(data_.source.kind==1);
        if(key=="unique") return VbaValue::logical(data_.source.flags&1);
        if(key=="required") return VbaValue::logical(data_.source.flags&8);
        if(key=="ignorenulls") return VbaValue::logical(data_.source.flags&2);
        if(key=="distinctcount") {
            // Live native cardinality of the verified physical key tuple, not
            // a guessed/stale original Jet index-statistics value.
            if(!db_.isOpen() || data_.source.columns.isEmpty())throw VbaRuntimeError(3251,"DAO: Index cardinality unavailable");
            QStringList columns;for(const auto& field:data_.source.columns)columns.append(quote(field)+" COLLATE BINARY");
            SqliteExecutionBudget budget(db_);QSqlQuery count(db_);if(!count.exec("SELECT COUNT(*) FROM (SELECT DISTINCT "+columns.join(',')+" FROM main."+quote(table_)+((data_.source.flags&2)?" WHERE "+quote(data_.source.columns.front())+" IS NOT NULL":QString{})+")") || !count.next())queryFailure(count);
            const auto result=longCount(count.value(0).toLongLong());count.finish();check();return result;
        }
        throw VbaRuntimeError(3251,"DAO: Index property unsupported");
    }
    void assignIndexedMember(std::string_view name,const std::vector<VbaValue>& args,const VbaValue& value) override {
        if(lower(name)!="properties" || args.size()!=1) throw VbaRuntimeError(438,"DAO: Unsupported indexed catalog assignment");
        member("Properties",args).object->assign("Value",value);
    }
    void assign(std::string_view name,const VbaValue& value) override {
        check();
        if(lower(name)!="name" || !nativeIndexNameWritable(data_.source))
            throw VbaRuntimeError(383,"DAO: Original or unsupported index metadata is read-only");
        const auto evaluated=scalarVbaValue(value);check();
        if(evaluated.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"DAO: Null index name");
        if(evaluated.kind!=VbaValue::Kind::Text)throw VbaRuntimeError(13,"DAO: Index name requires text");
        auto replacement=renameNativeIndex(db_,table_,data_,text(evaluated.asText()));
        reader_=std::move(replacement.first);data_=std::move(replacement.second);
    }
private:
    NativeIndexReader reader_; NativeIndexData data_; QSqlDatabase db_;QString table_;std::weak_ptr<VbaObject> fields_;
    std::weak_ptr<VbaObject> properties_;
};
std::shared_ptr<VbaObject> createExistingTableIndex(QSqlDatabase db,const QString& table,const QString& name);
void mutateExistingTableIndex(QSqlDatabase db,const QString& table,const VbaValue& value,bool erase);
class NativeIndexes final : public VbaObject {
public:
    NativeIndexes(NativeIndexReader reader,QSqlDatabase db,QString table,std::function<NativeIndexReader()> refresher={}) : reader_(std::move(reader)),db_(std::move(db)),table_(std::move(table)),refresher_(std::move(refresher)) {}
    std::string_view className() const override { return "Indexes"; }
    bool isNativeType(std::string_view type) const override { return type=="dao.indexes"; }
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        const auto key=lower(name);if(key=="item") return VbaArgumentSignature{{"Index"},1};if(key=="append") return VbaArgumentSignature{{"Object"},1};if(key=="delete") return VbaArgumentSignature{{"Name"},1};return {};
    }
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        const auto key=lower(name);
        if(key=="refresh" && refresher_) {if(!args.empty()) throw VbaRuntimeError(450,"DAO: Indexes.Refresh takes no arguments");auto candidate=refresher_();(void)candidate();reader_=std::move(candidate);objects_.clear();return {};}
        const auto rows=reader_();
        if(key=="count" || key=="refresh") {
            if(!args.empty()) throw VbaRuntimeError(450,"DAO: Index collection property takes no arguments");
            return key=="count" ? integerCount(rows.size()) : VbaValue{};
        }
        if(key=="append" || key=="delete") {if(args.size()!=1) throw VbaRuntimeError(450,"DAO: Index/name required");mutateExistingTableIndex(db_,table_,args[0],key=="delete");return {};}
        if(key!="item") throw VbaRuntimeError(3251,"DAO: Index catalog member unsupported");
        if(args.size()!=1 || args[0].kind==VbaValue::Kind::Missing) throw VbaRuntimeError(450,"DAO: Index required");
        const auto value=scalarVbaValue(args[0]); if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Invalid Null index");
        int position=-1;
        if(value.kind==VbaValue::Kind::Text) {
            const auto requested=text(value.asText()); for(int i=0;i<rows.size();++i) if(rows[i].source.name.compare(requested,Qt::CaseInsensitive)==0) position=i;
        } else { const auto index=coerceVbaModuleValue(value,"long").number; if(index>=0 && index<rows.size()) position=static_cast<int>(index); }
        if(position<0) throw VbaRuntimeError(3265,"DAO: Index not found");
        const auto& row=rows[position]; auto& cached=objects_[row.source.name.toCaseFolded()]; auto object=cached.lock();
        if(!object || !object->matches(row)) { object=std::make_shared<NativeIndex>(reader_,row,db_,table_); cached=object; }
        return VbaValue::reference(object);
    }
    VbaValue item(std::string_view name) override { return member("Item",{VbaValue::string(std::string(name))}); }
    std::vector<VbaValue> enumerate() override {
        const auto rows=reader_(); std::vector<VbaValue> result;
        for(const auto& row:rows) result.push_back(member("Item",{VbaValue::string(row.source.name.toStdString())})); return result;
    }
private:
    NativeIndexReader reader_; QSqlDatabase db_;QString table_;std::function<NativeIndexReader()> refresher_;QMap<QString,std::weak_ptr<NativeIndex>> objects_;
};

struct NativeRecordRule {
    QString rule,message;int version{3};
    bool operator==(const NativeRecordRule& other) const {return rule==other.rule&&message==other.message&&(rule.isEmpty()||version==other.version);}
};
struct NativeRecordRuleColumn {QString name;int type{};bool canonicalDate{};};
QString schemaJetName(QString name);
void checkRecordRuleText(const NativeRecordRule& rule) {
    if(rule.rule.size()>2048 || rule.message.size()>255 || rule.rule.contains(QChar(0)) || rule.message.contains(QChar(0)) ||
        !rule.rule.isValidUtf16() || !rule.message.isValidUtf16()) throw VbaRuntimeError(3251,"DAO: Record validation property exceeds its supported bound");
}
QVector<NativeRecordRuleColumn> recordRuleColumns(const QVector<TableSchemaColumn>& columns) {
    QVector<NativeRecordRuleColumn> result;
    for(const auto& column:columns) {
        if(!column.nativeAttributes || !column.required) throw VbaRuntimeError(3251,"DAO: Record validation requires complete native field declarations");
        result.append({column.name,column.sourceType,column.canonicalDate.value_or(false)});
    }
    return result;
}
// Bounded local field comparisons, typed literals, parentheses and explicit
// Null checks. Preserve the earlier ungrouped field comparison SQL exactly
// so rules stored by the original native implementation can still rebuild.
QString recordValidationClause(const NativeRecordRule& rule,const QVector<NativeRecordRuleColumn>& columns,QString* renamedRule=nullptr,const QString& renameFrom={},const QString& renameTo={}) {
    checkRecordRuleText(rule);if(rule.rule.isEmpty())return {};
    const QString identifier=QStringLiteral(R"ID((?:\[(?:[^\]]|\]\])+\]|[A-Za-z_][A-Za-z0-9_]*))ID");
    const QString quoted=QStringLiteral(R"LIT((?:"(?:[^"]|"")*"|'(?:[^']|'')*'))LIT");
    const QString number=QStringLiteral(R"NUM([+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?)NUM");
    // Explicit, closed calendar grammar. Never send authored expressions
    // directly to SQLite; the bounded offset call contains resolved names.
    const QString interval=QStringLiteral(R"lit("(?:yyyy|q|m|y|d|ww|w|h|n|s)")lit");
    const QString integer=QStringLiteral(R"([+-]?[0-9]{1,5})");
    const QString clock=QStringLiteral(R"((?:Date|Now|Time)\s*\(\s*\))");
    const QString clockArithmetic=QStringLiteral(R"((?:Date|Now)\s*\(\s*\)\s*[+-]\s*[0-9]{1,5})");
    const QString constructor=QStringLiteral(R"((?:DateSerial|TimeSerial)\s*\(\s*[+-]?[0-9]{1,5}\s*,\s*[+-]?[0-9]{1,5}\s*,\s*[+-]?[0-9]{1,5}\s*\))");
    const QString dateAddPrefix="DateAdd\\s*\\(\\s*"+interval+"\\s*,\\s*"+integer+"\\s*,\\s*";
    const QString dateExpression="(?:"+clockArithmetic+"|"+clock+"|"+constructor+"|"+dateAddPrefix+clock+"\\s*\\))";
    const QString fieldArithmetic=identifier+"\\s*[+-]\\s*[0-9]{1,5}";
    const QString fieldAdd=dateAddPrefix+identifier+"\\s*\\)";
    const QRegularExpression dateToken("^"+dateExpression+"$",QRegularExpression::CaseInsensitiveOption);
    const QRegularExpression daysToken("^("+identifier+")\\s*([+-])\\s*([0-9]{1,5})$",QRegularExpression::CaseInsensitiveOption);
    const QRegularExpression addToken("^DateAdd\\s*\\(\\s*\"(yyyy|q|m|y|d|ww|w|h|n|s)\"\\s*,\\s*("+integer+")\\s*,\\s*("+identifier+")\\s*\\)$",QRegularExpression::CaseInsensitiveOption);
    const QString valueAtom="(?:"+dateExpression+"|"+quoted+"|#[^#]+#|"+number+(rule.version>=3?"|True|False":"")+")";
    const QString ranges="(?:(?:Not\\s+)?Between\\s+"+valueAtom+"\\s+And\\s+"+valueAtom+"|(?:Not\\s+)?In\\s*\\(\\s*"+valueAtom+"(?:\\s*,\\s*"+valueAtom+")*\\s*\\))";
    const QRegularExpression term("\\G\\s*("+identifier+")\\s*(?:(<=|>=|<>|=|<|>|Not\\s+Like|Like)\\s*("+dateExpression+"|"+fieldAdd+"|"+fieldArithmetic+"|"+quoted+"|#[^#]+#|"+number+"|"+identifier+")|(Is\\s+Not\\s+Null|Is\\s+Null)|("+ranges+"))(?=\\s*(?:And\\b|Or\\b|\\)|$))",QRegularExpression::CaseInsensitiveOption);
    const QRegularExpression negate(R"(\GNot\s*(?=\())",QRegularExpression::CaseInsensitiveOption);
    const QRegularExpression logical("\\G(And|Or)(?=\\s|\\(|\\[)",QRegularExpression::CaseInsensitiveOption);
    const auto resolve=[&](QString token) {
        if(token.startsWith('['))token=token.mid(1,token.size()-2).replace("]]","]");
        for(const auto& column:columns) if(column.name.compare(token,Qt::CaseInsensitive)==0)return column;
        throw VbaRuntimeError(3265,"DAO: Record ValidationRule field not found");
    };
    QStringList parts,rewritten;qsizetype offset=0;bool operand=true;int count=0,depth=0;
    const auto ref=[&](const NativeRecordRuleColumn& c){return schemaJetName(c.name.compare(renameFrom,Qt::CaseInsensitive)==0 ? renameTo : c.name);};
    const auto syntax=[](){throw VbaRuntimeError(3251,"DAO: Record ValidationRule requires bounded local field expressions, Is Null and balanced logical groups");};
    const auto typedPredicate=[&](const NativeRecordRuleColumn& c,const QString& ruleText,const QString& fieldSql) {
        if(!nativeFieldValidationAllowed(c.type,c.canonicalDate))throw VbaRuntimeError(3251,"DAO: Record ValidationRule literal comparison type unsupported");
        const auto predicate=nativeFieldValidationPredicate(c.type,ruleText,fieldSql);
        // Version 1 text predicates treated NULL as false inside a logical
        // group. Preserve those existing physical checks until an explicit
        // rule edit; new rules retain unknown through NOT and final COALESCE.
        if(rule.version>=2&&(c.type==10||c.type==12))return "(CASE WHEN "+fieldSql+" IS NULL THEN NULL ELSE "+predicate+" END)";
        return predicate;
    };
    while(offset<rule.rule.size()) {
        while(offset<rule.rule.size() && rule.rule[offset].isSpace())++offset;
        if(offset==rule.rule.size())break;
        const auto ch=rule.rule[offset];
        if(operand && ch=='(') {if(++depth>8)syntax();parts.append("(");rewritten.append("(");++offset;continue;}
        if(operand) {
            const auto negated=negate.match(rule.rule,offset);
            if(negated.hasMatch()&&negated.capturedStart()==offset){parts.append("NOT");rewritten.append("NOT");offset=negated.capturedEnd();continue;}
        }
        if(!operand) {
            if(ch==')') {if(depth<=0)syntax();--depth;parts.append(")");rewritten.append(")");++offset;continue;}
            const auto connector=logical.match(rule.rule,offset);if(!connector.hasMatch() || connector.capturedStart()!=offset)syntax();
            parts.append(connector.captured(1).toUpper());rewritten.append(connector.captured(1).toUpper());operand=true;offset=connector.capturedEnd();continue;
        }
        const auto match=term.match(rule.rule,offset);
        if(!match.hasMatch() || match.capturedStart()!=offset || ++count>32)syntax();
        const auto lhs=resolve(match.captured(1));const auto left=schemaJetName(lhs.name);
        if(!match.captured(2).isEmpty()) {
            const auto operation=match.captured(2).simplified().toUpper();const auto atom=match.captured(3);const auto first=atom.front();
            const auto days=daysToken.match(atom),added=addToken.match(atom);
            if(days.hasMatch()||added.hasMatch()) {
                const auto rhs=resolve(days.hasMatch()?days.captured(1):added.captured(3));
                if(lhs.type!=8||rhs.type!=8||!lhs.canonicalDate||!rhs.canonicalDate||operation=="LIKE"||operation=="NOT LIKE")
                    throw VbaRuntimeError(3251,"DAO: Record validation calendar offsets require canonical Date fields");
                const auto intervalName=days.hasMatch()?QString("d"):added.captured(1).toLower();
                const int amount=days.hasMatch()?days.captured(3).toInt()*(days.captured(2)=="-"?-1:1):added.captured(2).toInt();
                parts.append("("+left+operation+"linaccess_jet_default_dateadd('"+intervalName+"',"+QString::number(amount)+","+schemaJetName(rhs.name)+"))");
                const auto right=days.hasMatch()?ref(rhs)+" "+days.captured(2)+" "+days.captured(3):
                    "DateAdd(\""+added.captured(1)+"\","+added.captured(2)+","+ref(rhs)+")";
                rewritten.append(ref(lhs)+operation+right);
            } else if(dateToken.match(atom).hasMatch()) {
                if(lhs.type!=8||!lhs.canonicalDate||operation=="LIKE"||operation=="NOT LIKE")
                    throw VbaRuntimeError(3251,"DAO: Record validation calendar expressions require a canonical Date field");
                parts.append(typedPredicate(lhs,operation+" "+atom,left));rewritten.append(ref(lhs)+" "+operation+" "+atom);
            } else if(rule.version>=3 && nativeBooleanValidationLiteral(atom)) {
                if(lhs.type!=1)throw VbaRuntimeError(3251,"DAO: Record validation Boolean literal requires a Boolean field");
                parts.append(typedPredicate(lhs,operation+" "+atom,left));rewritten.append(ref(lhs)+" "+operation+" "+atom);
            } else if(first=='"' || first=='\'' || first=='#' || first.isDigit() || first=='+' || first=='-' || first=='.') {
                parts.append(typedPredicate(lhs,operation+" "+atom,left));rewritten.append(ref(lhs)+" "+operation+" "+atom);
            } else {
                const auto rhs=resolve(atom);const auto right=schemaJetName(rhs.name);
                const auto ordinary=[](int type){return type==2 || type==3 || type==4 || type==6 || type==7;};
                const auto string=[](int type){return type==10 || type==12;};
                if(string(lhs.type) && string(rhs.type) && (operation=="=" || operation=="<>")) {
                    const auto call="linaccess_jet_text_rule_equal("+left+","+right+")";
                    parts.append(operation=="<>" ? "(NOT "+call+")" : call);
                } else if(operation!="LIKE" && operation!="NOT LIKE" && ((ordinary(lhs.type)&&ordinary(rhs.type)) || (lhs.type==5&&rhs.type==5) ||
                    (lhs.type==1&&rhs.type==1) || (lhs.type==20&&rhs.type==20) || (lhs.type==8&&rhs.type==8&&lhs.canonicalDate&&rhs.canonicalDate))) {
                    parts.append("("+left+operation+right+")");
                } else throw VbaRuntimeError(3251,"DAO: Record ValidationRule field comparison types unsupported");
                rewritten.append(ref(lhs)+operation+ref(rhs));
            }
        } else if(!match.captured(5).isEmpty()) {
            if(rule.version<2)syntax();
            const auto expression=match.captured(5);
            parts.append(typedPredicate(lhs,expression,left));rewritten.append(ref(lhs)+" "+expression);
        } else {
            const auto operation=match.captured(4).simplified().toUpper();
            parts.append("("+left+" "+operation+")");rewritten.append(ref(lhs)+" "+operation);
        }
        operand=false;offset=match.capturedEnd();
    }
    if(parts.isEmpty() || operand || depth!=0)syntax();
    if(renamedRule)*renamedRule=rewritten.join(' ');
    const auto predicate="COALESCE(("+parts.join(' ')+"),0)";
    auto message=rule.message;message.replace("'","''");
    return "CHECK (linaccess_jet_validation("+predicate+(message.isEmpty()?QString{}:",'"+message+"'")+"))";
}
NativeRecordRule readNativeRecordRule(QSqlDatabase db,const QString& table) {
    QSqlQuery query(db);if(!query.exec("SELECT 1 FROM main.sqlite_schema WHERE type='table' AND name='_la_table_validation'"))queryFailure(query);
    if(!query.next())return {};query.finish();
    query.prepare("SELECT definition FROM main._la_table_validation WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);
    if(!query.exec())queryFailure(query);if(!query.next())return {};
    const auto stored=query.value(0).toByteArray();if(stored.size()>16000 || query.next())throw VbaRuntimeError(3251,"DAO: Invalid record validation metadata");
    const auto o=QJsonDocument::fromJson(stored).object();const auto version=o.value("version").toInt();
    if((version!=1&&version!=2&&version!=3)||!o.value("rule").isString()||!o.value("text").isString())throw VbaRuntimeError(3251,"DAO: Invalid record validation declaration");
    NativeRecordRule result{o.value("rule").toString(),o.value("text").toString(),version};checkRecordRuleText(result);
    (void)recordValidationClause(result,recordRuleColumns(readTableSchemaColumns(db,table)));return result;
}
VbaValue nativeRecordValidationProperty(QSqlDatabase db,const QString& table,bool message) {
    (void)recordRuleColumns(readTableSchemaColumns(db,table));
    const auto value=readNativeRecordRule(db,table);return VbaValue::string((message?value.message:value.rule).toStdString());
}
void writeNativeRecordRule(QSqlDatabase db,const QString& table,const NativeRecordRule& rule) {
    checkRecordRuleText(rule);
    QSqlQuery query(db);
    if(rule.rule.isEmpty() && rule.message.isEmpty()) {
        if(db.tables().contains("_la_table_validation")) {query.prepare("DELETE FROM main._la_table_validation WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);if(!query.exec())queryFailure(query);}
        return;
    }
    if(!query.exec("CREATE TABLE IF NOT EXISTS main._la_table_validation(table_name TEXT PRIMARY KEY COLLATE NOCASE,definition TEXT NOT NULL)"))queryFailure(query);
    query.prepare("INSERT INTO main._la_table_validation(table_name,definition) VALUES(?,?) ON CONFLICT(table_name) DO UPDATE SET definition=excluded.definition");query.addBindValue(table);
    query.addBindValue(QJsonDocument(QJsonObject{{"version",rule.version},{"rule",rule.rule},{"text",rule.message}}).toJson(QJsonDocument::Compact));if(!query.exec())queryFailure(query);
}
void setNativeRecordRule(QSqlDatabase db,const QString& table,const NativeRecordRule& rule);
quint64 renameExistingNativeTable(QSqlDatabase db,const QString& table,const QString& renamed);
class TableDefinition final : public VbaObject, public std::enable_shared_from_this<TableDefinition> {
public:
    std::string_view className() const override { return "TableDef"; }
    bool isNativeType(std::string_view type) const override { return type.starts_with("dao.") && type.substr(4)==lower(className()); }
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        if(lower(name)=="properties") return VbaArgumentSignature{{"Index"},0};
        const auto key=lower(name);
        if(key=="createfield") return VbaArgumentSignature{{"Name","Type","Size"},0};
        if(key=="createindex") return VbaArgumentSignature{{"Name"},0};
        if (key=="fields" || key=="indexes") return VbaArgumentSignature{{"Index"},0};
        if (key=="openrecordset") return VbaArgumentSignature{{"Type","Options","LockEdit"},0};
        return {};
    }
    TableDefinition(QSqlDatabase db,QString name) : db_(std::move(db)),name_(std::move(name)),workspace_(workspaceState(db_)),generation_(workspace_->tableGenerations.value(name_.toCaseFolded())) {}
    bool valid() {
        workspace_->check();
        if (invalidated_ || generation_!=workspace_->tableGenerations.value(name_.toCaseFolded()) || !db_.isOpen() || !nativeTableNames(db_).contains(name_,Qt::CaseInsensitive)) invalidated_=true;
        return !invalidated_;
    }
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        if (!valid()) throw VbaRuntimeError(3420,"DAO: TableDef is unavailable");
        const auto key=lower(name);
        if(key=="properties") {
            static const CatalogProperties::Names names{{"Name",10},{"Attributes",4},{"Connect",10},{"SourceTableName",10},{"Updatable",1},{"RecordCount",4},{"ValidationRule",10},{"ValidationText",10}};
            return CatalogProperties::get(shared_from_this(),properties_,names,args);
        }
        if (key=="name") {
            if (!args.empty()) throw VbaRuntimeError(450,"DAO: Name takes no arguments");
            return VbaValue::string(name_.toStdString());
        }
        if(key=="updatable") {if(!args.empty()) throw VbaRuntimeError(450,"DAO: Updatable takes no arguments");return VbaValue::logical(connectionUpdatable(db_) && !aceSnapshotReadOnly(db_,name_));}
        if(key=="attributes" || key=="connect" || key=="sourcetablename") {
            if(!args.empty()) throw VbaRuntimeError(450,"DAO: Local TableDef property takes no arguments");for(const auto& column:readTableSchemaColumns(db_,name_)) if(!column.nativeAttributes || !column.required) throw VbaRuntimeError(3251,"DAO: Local TableDef declaration not proven");return key=="attributes" ? VbaValue::longInteger(0) : VbaValue::string("");
        }
        if(key=="validationrule" || key=="validationtext") {
            if(!args.empty()) throw VbaRuntimeError(450,"DAO: Record validation property takes no arguments");
            return nativeRecordValidationProperty(db_,name_,key=="validationtext");
        }
        if(key=="recordcount") {
            if(!args.empty()) throw VbaRuntimeError(450,"DAO: RecordCount takes no arguments");
            SqliteExecutionBudget budget(db_); QSqlQuery count(db_);
            if(!count.exec("SELECT COUNT(*) FROM main."+quote(name_)) || !count.next()) queryFailure(count);
            return longCount(count.value(0).toLongLong());
        }
        if(key=="createfield") return VbaValue::reference(createExistingTableField(db_,name_,args));
        if(key=="createindex") {
            if(args.size()>1) throw VbaRuntimeError(450,"DAO: CreateIndex takes Name only");
            if(!args.empty() && args[0].kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null index name");
            return VbaValue::reference(createExistingTableIndex(db_,name_,args.empty() ? QString{} : text(args[0].asText())));
        }
        if(key=="indexes") {
            if(args.size()>1) throw VbaRuntimeError(450,"DAO: TableDef.Indexes takes at most one index");
            const auto version=schemaVersion(),rollback=workspace_->rollbackRevision; auto indexes=indexes_.lock();
            if(!indexes || version!=indexesVersion_ || rollback!=indexesRollback_) {
                const auto self=shared_from_this();
                indexes=std::make_shared<NativeIndexes>([self,version,rollback] {
                    if(!self->valid() || self->schemaVersion()!=version || self->workspace_->rollbackRevision!=rollback)
                        throw VbaRuntimeError(3420,"DAO: Index metadata invalidated; reacquire TableDef.Indexes");
                    return readNativeIndexCatalog(self->db_,self->name_);
                },db_,name_,[self]() -> NativeIndexReader {
                    if(!self->valid()) throw VbaRuntimeError(3420,"DAO: Index table unavailable");
                    const auto version=self->schemaVersion(),rollback=self->workspace_->rollbackRevision;self->indexes_.reset();
                    return [self,version,rollback] {if(!self->valid() || self->schemaVersion()!=version || self->workspace_->rollbackRevision!=rollback) throw VbaRuntimeError(3420,"DAO: Refreshed index metadata invalidated");return readNativeIndexCatalog(self->db_,self->name_);};
                }); indexes_=indexes; indexesVersion_=version; indexesRollback_=rollback;
            }
            return args.empty() || args[0].kind==VbaValue::Kind::Missing ? VbaValue::reference(indexes) : indexes->member("Item",args);
        }
        if(key=="fields") {
            if(args.size()>1) throw VbaRuntimeError(450,"DAO TableDef.Fields takes at most one index");
            const auto version=schemaVersion(),rollback=workspace_->rollbackRevision;
            auto fields=fields_.lock();
            if(!fields || version!=fieldsVersion_ || rollback!=fieldsRollback_) {
                const auto self=shared_from_this();
                fields=std::make_shared<TableSchemaFields>([self,version,rollback] {
                    if(!self->valid() || self->schemaVersion()!=version || self->workspace_->rollbackRevision!=rollback)
                        throw VbaRuntimeError(3420,"DAO schema metadata invalidated; reacquire TableDef.Fields");
                    return readTableSchemaColumns(self->db_,self->name_);
                },true,[self](const VbaValue& value,bool erase) {
                    if(!self->valid()) throw VbaRuntimeError(3420,"DAO: Field table unavailable");
                    mutateExistingTableField(self->db_,self->name_,value,erase);
                },[self]() -> TableSchemaReader {
                    if(!self->valid()) throw VbaRuntimeError(3420,"DAO: Field table unavailable");
                    const auto version=self->schemaVersion(),rollback=self->workspace_->rollbackRevision;self->fields_.reset();
                    return [self,version,rollback] {if(!self->valid() || self->schemaVersion()!=version || self->workspace_->rollbackRevision!=rollback) throw VbaRuntimeError(3420,"DAO: Refreshed field metadata invalidated");return readTableSchemaColumns(self->db_,self->name_);};
                },[self](const QString& field,std::string_view property,const VbaValue& value) -> TableSchemaReader {
                    if(!self->valid()) throw VbaRuntimeError(3420,"DAO: Field table unavailable");
                    return updateNativeFieldPropertiesImpl(self->db_,self->name_,field,{{text(property),value}});
                },self->name_);
                fields_=fields; fieldsVersion_=version; fieldsRollback_=rollback;
            }
            return args.empty() || args[0].kind==VbaValue::Kind::Missing ? VbaValue::reference(fields) : fields->member("Item",args);
        }
        if (key=="openrecordset") {
            if (args.size()>3) throw VbaRuntimeError(450,"DAO: Too many TableDef OpenRecordset arguments");
            const int mode=nativeRecordsetMode(args,0,1);const bool readOnly=nativeRecordsetReadOnly(args,1,mode);
            return std::make_shared<Recordset>(db_,name_,mode==4,QMap<QString,QVariant>{},AccessQueryPlan{},mode,readOnly)->registerNativeCursor();
        }
        throw VbaRuntimeError(438,"DAO: TableDef member unsupported");
    }
    void assignIndexedMember(std::string_view name,const std::vector<VbaValue>& args,const VbaValue& value) override {
        if(lower(name)!="properties" || args.size()!=1) throw VbaRuntimeError(438,"DAO: Unsupported indexed catalog assignment");
        member("Properties",args).object->assign("Value",value);
    }
    void assign(std::string_view name,const VbaValue& value) override {
        if(!valid()) throw VbaRuntimeError(3420,"DAO: TableDef is unavailable");
        if(lower(name)=="updatable") throw VbaRuntimeError(383,"DAO: TableDef.Updatable is read-only");
        if(lower(name)=="attributes" || lower(name)=="connect" || lower(name)=="sourcetablename") {
            (void)member(name,{});const auto scalar=scalarVbaValue(value);if(!valid()) throw VbaRuntimeError(3420,"DAO: Table identity changed during property evaluation");(void)member(name,{});if(scalar.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null local TableDef property");
            if(lower(name)=="attributes" ? coerceVbaModuleValue(scalar,"long").number!=0 : !scalar.asText().empty()) throw VbaRuntimeError(3251,"DAO: Linked/system TableDef changes are not implemented");return;
        }
        if(lower(name)=="name") {
            const auto scalar=scalarVbaValue(value);if(!valid()) throw VbaRuntimeError(3420,"DAO: Table identity changed while evaluating its new name");if(scalar.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null table name");auto renamed=text(scalar.asText());const auto generation=renameExistingNativeTable(db_,name_,renamed);name_=std::move(renamed);generation_=generation;fields_.reset();indexes_.reset();return;
        }
        if(lower(name)=="validationrule" || lower(name)=="validationtext") {
            const auto scalar=scalarVbaValue(value);if(!valid())throw VbaRuntimeError(3420,"DAO: Table changed during validation assignment");if(scalar.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"DAO: Null record validation property");
            auto rule=readNativeRecordRule(db_,name_);if(lower(name)=="validationrule"){rule.rule=text(scalar.asText()).trimmed();rule.version=3;}else rule.message=text(scalar.asText());
            setNativeRecordRule(db_,name_,rule);return;
        }
        if(lower(name)=="recordcount") throw VbaRuntimeError(383,"DAO: TableDef.RecordCount is read-only");
        VbaObject::assign(name,value);
    }
private:
    quint64 schemaVersion() const {
        workspace_->check(); QSqlQuery query(db_);
        if(!query.exec("PRAGMA main.schema_version") || !query.next()) queryFailure(query);
        return query.value(0).toULongLong();
    }
    QSqlDatabase db_;
    QString name_;
    std::shared_ptr<WorkspaceState> workspace_;
    std::weak_ptr<TableSchemaFields> fields_;
    quint64 fieldsVersion_{},fieldsRollback_{};
    std::weak_ptr<VbaObject> indexes_;
    quint64 indexesVersion_{},indexesRollback_{};
    bool invalidated_{};
    quint64 generation_{};
    std::weak_ptr<VbaObject> properties_;
};
// Detached DAO schema objects; mutations become physical only at TableDefs.Append.
QString schemaJetName(QString name) {return '['+name.replace("]","]]")+']';}
QString nativeDecimalDdlPlaceholder(const QString& name,const QString& physical,QMap<QString,QString>& replacements) {
    // The ordinary Access SQL compiler does not implement DECIMAL_EXACT
    // DDL. Compile a unique internal placeholder, then replace exactly
    // that full generated field with the validated native definition.
    const auto marker="la_decimal_"+QUuid::createUuid().toString(QUuid::Id128);
    replacements.insert(quote(name)+" TEXT DEFAULT '"+marker+"'",physical);
    return schemaJetName(name)+" TEXT DEFAULT '"+marker+"'";
}
AccessQueryPlan compileNativeDecimalDdl(const QString& source,const QMap<QString,QString>& replacements,bool tableDefinition=false) {
    auto plan=tableDefinition?compileNativePhysicalTableDefinition(source):compileAccessQuery(source);
    for(auto it=replacements.cbegin();it!=replacements.cend();++it) {
        if(plan.sql.count(it.key())!=1)throw VbaRuntimeError(3251,"Decimal compiled field identity unavailable");
        plan.sql.replace(it.key(),it.value());
    }
    return plan;
}
AccessQueryPlan compileNativeTableDdl(const QString& table,const QStringList& definitions,const QMap<QString,QString>& replacements) {
    return compileNativeDecimalDdl("CREATE TABLE "+schemaJetName(table)+" ("+definitions.join(',')+")",replacements,true);
}
QString nativeCurrencyDefaultSql(QString token) {
    token=token.trimmed();if(token.startsWith('=')) token=token.mid(1).trimmed();
    if(token.compare("Null",Qt::CaseInsensitive)==0) return "NULL";
    static const QRegularExpression literal(R"(^[+-]?(?:[0-9]+(?:\.[0-9]{0,4})?|\.[0-9]{1,4})$)");
    if(!literal.match(token).hasMatch()) throw VbaRuntimeError(3251,"Native Currency default requires a decimal literal with at most four places");
    const auto value=convertCurrency(VbaValue::string(token.toStdString()));
    return QString::number(currencyToRealStorage(value),'g',17);
}

struct DetachedTableState {
    QSqlDatabase db;std::shared_ptr<WorkspaceState> workspace;QString name;
    std::shared_ptr<TableDefinition> attached,existing;NativeRecordRule recordRule;
};
class DetachedField final : public VbaObject,public std::enable_shared_from_this<DetachedField> {
public:
    DetachedField(std::shared_ptr<DetachedTableState> owner,QString name,int type,int size):owner_(std::move(owner)),name_(std::move(name)),type_(type),size_(size) {
        attributes_=(type==10 || type==11 || type==12) ? 2 : 1;
        if(type!=10) {switch(type) {case 1:case 2:size_=1;break;case 3:size_=2;break;case 4:case 6:size_=4;break;case 5:case 7:case 8:size_=8;break;case 15:size_=16;break;case 11:case 12:size_=0;break;default:break;}}
    }
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {if(lower(name)=="properties") return VbaArgumentSignature{{"Index"},0};return {};}
    TableSchemaReader displayPropertyReader() {const auto self=shared_from_this();return [self] {self->owner_->workspace->check();if(self->attachedField_) {const auto field=std::dynamic_pointer_cast<TableSchemaField>(self->attachedField_);if(!field) throw VbaRuntimeError(3251,"DAO: Attached field property metadata unavailable");return field->displayPropertyReader()();}if(self->owner_->attached || (self->owner_->existing && !self->owner_->existing->valid())) throw VbaRuntimeError(3420,"DAO: Detached property field unavailable");TableSchemaColumn field;field.name=self->name_;field.sourceType=self->type_;field.nativeAttributes=self->attributes_;field.required=self->required_;field.caption=self->caption_;field.description=self->description_;field.format=self->format_;field.captionIdentity=self->captionIdentity_;field.descriptionIdentity=self->descriptionIdentity_;field.formatIdentity=self->formatIdentity_;field.nativeDecimalPlaces=self->nativeDecimalPlaces_;field.nativeInputMask=self->inputMask_;field.nativeInputMaskIdentity=self->inputMaskIdentity_;field.canonicalDate=self->canonicalDate_;return QVector<TableSchemaColumn>{field};};}
    std::string_view className() const override {return "Field";}
    bool isNativeType(std::string_view type) const override {return type=="dao.field";}
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        owner_->workspace->check();if(owner_->existing && !owner_->existing->valid()) throw VbaRuntimeError(3420,"DAO: Field builder table invalidated");if(!args.empty() && lower(name)!="properties") throw VbaRuntimeError(450,"DAO: Detached field properties take no arguments");
        const auto key=lower(name);
        if(attachedField_) return attachedField_->member(name,args);
        if(owner_->attached) throw VbaRuntimeError(3420,"DAO: Detached field was not attached");
        if(key=="properties") {const auto self=shared_from_this();auto properties=makeNativeFieldProperties(displayPropertyReader(),name_,[self](const QString&,std::string_view name,const VbaValue& value) {const auto key=QString::fromUtf8(name.data(),name.size());(void)self->displayPropertyReader()();if(key=="decimalplaces") {
                if(self->attachedField_) {const auto field=std::dynamic_pointer_cast<TableSchemaField>(self->attachedField_);return field->storeDisplayProperty(key,value);}
                if(!nativeNumericPresentationAllowed(self->type_,self->attributes_))throw VbaRuntimeError(383,"DAO: Numeric field required for DecimalPlaces");
                const auto places=checkedNativeDecimalPlaces(value);self->nativeDecimalPlaces_=places==255?std::optional<int>{}:std::optional<int>{places};return self->displayPropertyReader();
            }if(key!="caption" && key!="description" && key!="format" && key!="inputmask") {self->assign(name,value);return self->displayPropertyReader();}if(self->attachedField_) {const auto field=std::dynamic_pointer_cast<TableSchemaField>(self->attachedField_);return field->storeDisplayProperty(key,value);}if(key=="inputmask"&&(self->type_!=8||!self->canonicalDate_))throw VbaRuntimeError(3251,"DAO: Native DateTime mask requires a canonical DateTime field");auto& slot=key=="caption" ? self->caption_ : key=="description" ? self->description_ : key=="inputmask"?self->inputMask_:self->format_;auto& identity=key=="caption" ? self->captionIdentity_ : key=="description" ? self->descriptionIdentity_ : key=="inputmask"?self->inputMaskIdentity_:self->formatIdentity_;if(value.kind==VbaValue::Kind::Null) {slot.reset();identity.clear();}else {const auto text=nativeTextPropertyValue(key,value);if(!slot) identity=QUuid::createUuid().toString(QUuid::WithoutBraces);slot=text;}return self->displayPropertyReader();},[self](std::string_view key) {return self->member(key,{});});if(args.empty() || (args.size()==1 && args[0].kind==VbaValue::Kind::Missing)) return VbaValue::reference(properties);return properties->member("Item",args);}
        if(key=="name") return VbaValue::string(name_.toStdString());
        if(key=="type") return VbaValue::integer(static_cast<std::int16_t>(type_));
        if(key=="size") return VbaValue::longInteger(size_);
        if(key=="attributes") return VbaValue::longInteger(attributes_);
        if(key=="required") return VbaValue::logical(required_);
        if(key=="allowzerolength" && (type_==10 || type_==12)) return VbaValue::logical(allowZeroLength_);
        if(key=="defaultvalue") return VbaValue::string(scalarDefaultSource_.value_or(default_).toStdString());
        if(key=="validationtext") return VbaValue::string(validationText_.toStdString());
        if(key=="validationrule") return VbaValue::string(validationRule_.toStdString());
        throw VbaRuntimeError(3251,"DAO: Detached field property unsupported");
    }
    void assignIndexedMember(std::string_view name,const std::vector<VbaValue>& args,const VbaValue& value) override {if(lower(name)!="properties" || args.size()!=1) throw VbaRuntimeError(438,"DAO: Indexed field property assignment unsupported");member("Properties",args).object->assign("Value",value);}
    void assign(std::string_view name,const VbaValue& raw) override {
        owner_->workspace->check();if(owner_->existing && !owner_->existing->valid()) throw VbaRuntimeError(3420,"DAO: Field builder table invalidated");if(attachedField_) {attachedField_->assign(name,raw);return;}if(owner_->attached) throw VbaRuntimeError(383,"DAO: Attached schema field is read-only");
        const auto value=scalarVbaValue(raw);if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null schema field property");
        const auto key=lower(name);
        if(key=="name") {name_=text(value.asText());return;}
        if(key=="type") {const auto next=static_cast<int>(coerceVbaModuleValue(value,"integer").number);if(scalarDefaultSource_&&next!=type_)throw VbaRuntimeError(3251,"DAO: Clear the calculated default before changing the field type");if(nativeDecimalPlaces_&&!nativeNumericPresentationAllowed(next,1))throw VbaRuntimeError(3251,"DAO: Reset DecimalPlaces to Auto before changing to a non-numeric field");if(inputMask_&&next!=8)throw VbaRuntimeError(3251,"DAO: Remove InputMask before changing the DateTime field type");if(next!=type_)designerDecimalShape_.reset();type_=next;
            if(type_!=10) {const DetachedField intrinsic(owner_,name_,type_,0);size_=intrinsic.size_;}
            attributes_=(type_==10 || type_==11 || type_==12) ? 2 : 1;return;}
        if(key=="size") {const auto size=static_cast<int>(coerceVbaModuleValue(value,"long").number);if(type_==10) size_=size;return;}
        if(key=="attributes") {const auto attributes=coerceVbaModuleValue(value,"long").number;if(attributes!=0 && attributes!=1 && attributes!=2 && attributes!=16 && attributes!=17) throw VbaRuntimeError(3251,"DAO: Unsupported field attributes");const int intrinsic=(type_==10 || type_==11 || type_==12) ? 2 : 1;
            if(((static_cast<int>(attributes)&3) && (static_cast<int>(attributes)&3)!=intrinsic) || ((static_cast<int>(attributes)&16) && type_!=4)) throw VbaRuntimeError(3251,"DAO: Attributes conflict with the field type");
            if(nativeDecimalPlaces_&&(static_cast<int>(attributes)&16))throw VbaRuntimeError(3251,"DAO: Reset DecimalPlaces to Auto before making an AutoNumber");attributes_=(static_cast<int>(attributes)&16)|intrinsic;return;}
        if(key=="required") {required_=coerceVbaModuleValue(value,"boolean").truthy();return;}
        if(key=="allowzerolength") {if(type_!=10 && type_!=12) throw VbaRuntimeError(3251,"DAO: AllowZeroLength requires Text or Memo");allowZeroLength_=coerceVbaModuleValue(value,"boolean").truthy();return;}
        if(key=="validationtext") {const auto message=text(value.asText());if(message.size()>255 || message.contains(QChar(0)) || !message.isValidUtf16() || (!message.isEmpty() && ((attributes_&16) || !nativeFieldValidationAllowed(type_,canonicalDate_)))) throw VbaRuntimeError(3251,"DAO: ValidationText requires a native numeric, canonical Date, Text or Memo non-counter field and at most255 valid characters");validationText_=message;return;}
        if(key=="validationrule") {const auto rule=text(value.asText()).trimmed();if(!rule.isEmpty() && ((attributes_&16) || !nativeFieldValidationAllowed(type_,canonicalDate_))) throw VbaRuntimeError(3251,"DAO: ValidationRule requires native numeric, canonical Date, Text or Memo non-counter fields");const bool strict=!rule.isEmpty()&&((type_>=1&&type_<=8)||type_==20)&&(validationStrictNull_||rule!=validationRule_);(void)nativeFieldValidationPredicate(type_,rule,schemaJetName(name_),strict);validationRule_=rule;validationStrictNull_=strict;return;}
        if(key=="defaultvalue") {
            const auto token=text(value.asText());
            if(type_==20&&designerDecimalShape_){
                default_=canonicalDecimalDefault(token,*designerDecimalShape_);return;
            }
            const bool dateSource=type_==8&&!token.isEmpty()&&(nativeDateDefaultSql(token)||nativeDateLiteralSql(token));
            if(dateSource&&canonicalDate_&&(token.size()>255||token.contains(QChar(0))||!token.isValidUtf16()))throw VbaRuntimeError(3251,"DAO: Native Date default source exceeds its bounded length");
            QString literal=token;std::optional<QString> scalarSource;
            if(!token.isEmpty()&&!accessLiteralDefaultSql(token)&&!dateSource) {
                if(attributes_&16)throw VbaRuntimeError(3251,"DAO: AutoNumber cannot have a calculated default");
                literal=closedNativeTableDefault(token,type_);scalarSource=token;
            }
            if(type_==5&&!literal.isEmpty())(void)nativeCurrencyDefaultSql(literal);
            dateDefaultSource_=dateSource&&canonicalDate_?std::optional<QString>{token}:std::nullopt;
            scalarDefaultSource_=scalarSource;default_=literal;return;
        }
        throw VbaRuntimeError(3251,"DAO: Detached field assignment unsupported");
    }
    QJsonObject metadata() const {
        const auto source=type_==1 ? "BOOLEAN" : type_==2 ? "TINYINT" : type_==3 ? "SMALLINT" : type_==4 ? "INT" : type_==5 ? "CURRENCY" : type_==6 ? "SINGLE" : type_==7 ? "DOUBLE" : type_==8 ? "DATETIME" : type_==10 ? "VARCHAR" : type_==11 ? "BLOB" : type_==20 ? "DECIMAL" : "MEMO";
        auto object=QJsonObject{{"name",name_},{"source_type",source},{"source_origin","DAO_NATIVE"},{"source_size",type_==10 ? size_ : 0},{"native_attributes",attributes_},{"native_required",required_}};if(scalarDefaultSource_)object.insert("native_scalar_default_source",*scalarDefaultSource_);if(type_==10 || type_==12) object.insert("native_allow_zero_length",allowZeroLength_);if(type_==8) {object.insert("native_date_canonical",canonicalDate_);if(dateDefaultSource_)object.insert("native_date_default_source",*dateDefaultSource_);}if(!validationRule_.isEmpty()) {object.insert("native_validation_rule",validationRule_);if(validationStrictNull_)object.insert("native_validation_strict_null",true);}if(!validationText_.isEmpty()) object.insert("native_validation_text",validationText_);if(caption_) {object.insert("native_caption",*caption_);object.insert("native_caption_id",captionIdentity_);}if(description_) {object.insert("native_description",*description_);object.insert("native_description_id",descriptionIdentity_);}if(format_) {object.insert("native_format",*format_);object.insert("native_format_id",formatIdentity_);}if(inputMask_) {object.insert("native_inputmask",*inputMask_);object.insert("native_inputmask_id",inputMaskIdentity_);}if(nativeDecimalPlaces_)object.insert("native_decimal_places",*nativeDecimalPlaces_);if(type_==20&&designerDecimalShape_){object.insert("source_precision",designerDecimalShape_->first);object.insert("source_scale",designerDecimalShape_->second);}return object;
    }
    QString definition(bool storedDateLiteral=false) const {
        if(name_.isEmpty() || name_.trimmed()!=name_ || name_.size()>64 || name_.contains(QChar(0)) || !name_.isValidUtf16()) throw VbaRuntimeError(5,"DAO: Invalid field name");
        if(attributes_&16) {
            if(type_!=4 || !default_.isEmpty() || !validationRule_.isEmpty() || !validationText_.isEmpty()) throw VbaRuntimeError(3251,"DAO: AutoNumber requires a Long field without a scalar default or numeric ValidationRule");
            return schemaJetName(name_)+" COUNTER";
        }
        if(type_==20) {
            if(!designerDecimalShape_||designerDecimalShape_->first<1||designerDecimalShape_->first>28||
               designerDecimalShape_->second<0||designerDecimalShape_->second>designerDecimalShape_->first||
               scalarDefaultSource_||(!validationRule_.isEmpty()&&!validationStrictNull_))
                throw VbaRuntimeError(3251,"Decimal creation requires a native designer precision/scale");
            const auto shape=*designerDecimalShape_;
            const auto column=quote(name_);
            auto result=column+" DECIMAL_EXACT"+(required_?" NOT NULL":"");
            if(!default_.isEmpty()){
                const auto token=canonicalDecimalDefault(default_,shape);
                if(token.compare("NULL",Qt::CaseInsensitive)==0){
                    if(required_)throw VbaRuntimeError(3314,"Required Decimal default cannot be Null");
                    result+=" DEFAULT NULL";
                }else {
                    const auto encoded=sqlDecimalFieldValue(exactTransferDecimal(token),shape.first,shape.second).toByteArray();
                    result+=" DEFAULT X'"+QString::fromLatin1(encoded.toHex())+"'";
                }
            }
            result+=" CHECK ("+decimalFieldCheck(name_,shape)+")";
            if(!validationRule_.isEmpty())result+=" CHECK (linaccess_jet_validation("+nativeFieldValidationPredicate(20,validationRule_,column,true)+(validationText_.isEmpty()?QString{}:",'"+QString(validationText_).replace("'","''")+"'")+"))";
            return result;
        }
        QString type;
        switch(type_) {
        case 1:type="BOOLEAN";break;case 2:type="INTEGER1";break;case 3:type="INTEGER2";break;case 4:type="INTEGER4";break;
        case 5:type="REAL";break;case 6:type="SINGLE_REAL";break;
        case 7:type="DOUBLE";break;case 8:type="DATETIME";break;case 10:
            if(size_<1 || size_>255) throw VbaRuntimeError(3251,"DAO: Text field requires an explicit supported size");
            type="VARCHAR("+QString::number(size_)+")";break;
        case 11:type="BLOB";break;case 12:type="TEXT";break;
        default:throw VbaRuntimeError(3251,"DAO: Field type is not supported for native creation");
        }
        if(scalarDefaultSource_&&type_==10&&default_.startsWith("'")&&default_.mid(1,default_.size()-2).replace("''","'").size()>size_)
            throw VbaRuntimeError(3163,"DAO: Calculated default exceeds Text capacity");
        auto result=schemaJetName(name_)+" "+type+(required_ ? " NOT NULL" : "");
        if(type_==5 && !default_.isEmpty()) result+=" DEFAULT "+nativeCurrencyDefaultSql(default_);
        else if(type_==8 && nativeDateDefaultSql(default_)) result+=" DEFAULT ("+*nativeDateDefaultSql(default_)+")";
        else if(type_==8 && nativeDateLiteralSql(default_)) result+=" DEFAULT "+*nativeDateLiteralSql(default_);
        else if(!default_.isEmpty()) {auto literal=*accessLiteralDefaultSql(default_);if(type_==8 && !storedDateLiteral) {QSqlQuery query(owner_->db);if(!query.exec("SELECT "+literal) || !query.next()) queryFailure(query);const auto stored=sqlFieldValue(fromSql(query.value(0)),"DATETIME");if(stored.isNull()) literal="NULL";else {auto value=stored.toString();literal="'"+value.replace("'","''")+"'";}}if(type_==6) {QSqlQuery query(owner_->db);if(!query.exec("SELECT "+literal) || !query.next()) queryFailure(query);const auto stored=sqlFieldValue(fromSql(query.value(0)),"SINGLE_REAL");literal=stored.isNull() ? "NULL" : QString::number(stored.toDouble(),'g',17);}result+=" DEFAULT "+literal;}
        if(type_==5) result+=" CHECK ("+schemaJetName(name_)+" IS NULL OR (typeof("+schemaJetName(name_)+") IN ('integer','real') AND "+schemaJetName(name_)+"=linaccess_jet_currency_store("+schemaJetName(name_)+")))";
        if(type_==6) result+=" CHECK ("+schemaJetName(name_)+" IS NULL OR (typeof("+schemaJetName(name_)+") IN ('integer','real') AND "+schemaJetName(name_)+"=linaccess_jet_field_store('SINGLE_REAL',"+schemaJetName(name_)+")))";
        if(type_==10) result+=" CHECK (linaccess_jet_text_capacity("+schemaJetName(name_)+","+QString::number(size_)+"))";
        const auto column=schemaJetName(name_);
        if((type_==10 || type_==12) && !allowZeroLength_) result+=" CHECK (linaccess_jet_nonempty_text("+column+"))";
        if(type_==2 || type_==3 || type_==4 || type_==1) result+=" CHECK ("+column+" IS NULL OR (typeof("+column+")='integer' AND "+column+"=linaccess_jet_field_store('"+type+"',"+column+")))";
        if(type_==7) result+=" CHECK ("+column+" IS NULL OR (typeof("+column+") IN ('integer','real') AND abs("+column+")<=1.7976931348623157e308))";
        if(type_==8) result+=" CHECK ("+column+" IS NULL OR (typeof("+column+")='text' AND "+(canonicalDate_ ? column+"=linaccess_jet_field_store('DATETIME',"+column+")" : "linaccess_jet_field_store('DATETIME',"+column+") IS NOT NULL")+"))";
        if(type_==11 || type_==12) result+=" CHECK ("+column+" IS NULL OR typeof("+column+")='"+QString(type_==11 ? "blob" : "text")+"')";
        if(!validationRule_.isEmpty()) result+=" CHECK (linaccess_jet_validation("+nativeFieldValidationPredicate(type_,validationRule_,column,validationStrictNull_)+(validationText_.isEmpty() ? QString{} : ",'"+QString(validationText_).replace("'","''")+"'")+"))";
        return result;
    }
    std::shared_ptr<VbaObject> attachedField_;std::shared_ptr<DetachedTableState> owner_;QString name_;int type_{},size_{},attributes_{};bool required_{},appended_{},allowZeroLength_{true},canonicalDate_{true},validationStrictNull_{};QString default_,validationRule_,validationText_;std::optional<QString> dateDefaultSource_,scalarDefaultSource_,caption_,description_,format_,inputMask_;QString captionIdentity_,descriptionIdentity_,formatIdentity_,inputMaskIdentity_;std::optional<int> nativeDecimalPlaces_;std::optional<QPair<int,int>> designerDecimalShape_;
};
class DetachedFields final : public VbaObject {
public:
    explicit DetachedFields(std::shared_ptr<DetachedTableState> owner):owner_(std::move(owner)) {}
    std::string_view className() const override {return "Fields";}
    bool isNativeType(std::string_view type) const override {return type=="dao.fields";}
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        const auto key=lower(name);if(key=="item") return VbaArgumentSignature{{"Index"},1};if(key=="append") return VbaArgumentSignature{{"Object"},1};if(key=="delete") return VbaArgumentSignature{{"Name"},1};return {};
    }
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        owner_->workspace->check();const auto key=lower(name);
        if(owner_->attached) return owner_->attached->member("Fields",{}).object->member(name,args);
        if(key=="count" && args.empty()) return integerCount(fields_.size());
        if(key=="append") {
            if(args.size()!=1 || args[0].kind!=VbaValue::Kind::Object) throw VbaRuntimeError(450,"DAO: Fields.Append requires a field");
            auto field=std::dynamic_pointer_cast<DetachedField>(args[0].object);
            if(!field || field->owner_!=owner_ || field->appended_) throw VbaRuntimeError(3219,"DAO: Field belongs to a different or attached schema");
            if(fields_.size()>=255) throw VbaRuntimeError(3190,"DAO: Too many fields defined");
            (void)field->definition();for(const auto& existing:fields_) if(existing->name_.compare(field->name_,Qt::CaseInsensitive)==0) throw VbaRuntimeError(3191,"DAO: Duplicate field name");
            field->appended_=true;fields_.append(field);return {};
        }
        if(key=="refresh" && args.empty()) return {};
        if((key!="item" && key!="delete") || args.size()!=1) throw VbaRuntimeError(450,"DAO: Field name/index required");
        const auto value=scalarVbaValue(args[0]);if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null field index");
        int position=-1;
        if(value.kind==VbaValue::Kind::Text) {for(int i=0;i<fields_.size();++i) if(fields_[i]->name_.compare(text(value.asText()),Qt::CaseInsensitive)==0) position=i;}
        else {const auto index=coerceVbaModuleValue(value,"long").number;if(index>=0 && index<fields_.size()) position=static_cast<int>(index);}
        if(position<0) throw VbaRuntimeError(3265,"DAO: Field not found");
        if(key=="delete") {fields_.removeAt(position);return {};}
        return VbaValue::reference(fields_[position]);
    }
    VbaValue item(std::string_view name) override {return member("Item",{VbaValue::string(std::string(name))});}
    std::vector<VbaValue> enumerate() override {owner_->workspace->check();if(owner_->attached) return owner_->attached->member("Fields",{}).object->enumerate();std::vector<VbaValue> result;for(const auto& field:fields_) result.push_back(VbaValue::reference(field));return result;}
    std::shared_ptr<DetachedTableState> owner_;QVector<std::shared_ptr<DetachedField>> fields_;
};
struct DetachedIndexState {
    std::shared_ptr<DetachedTableState> table;AccessSourceIndex data;bool appended{};std::shared_ptr<VbaObject> attachedIndex;
    void check() const {table->workspace->check();if(table->attached && !attachedIndex) throw VbaRuntimeError(3420,"DAO: Detached index was not attached");if(attachedIndex) (void)attachedIndex->member("Name",{});if(table->existing && !table->existing->valid()) throw VbaRuntimeError(3420,"DAO: Index builder table invalidated");if(table->attached && !table->attached->valid()) throw VbaRuntimeError(3420,"DAO: Index table unavailable");}
    void mutableCheck() const {check();if(table->attached) throw VbaRuntimeError(383,"DAO: Attached index is read-only");}
};
class DetachedIndexField final : public VbaObject,public std::enable_shared_from_this<DetachedIndexField> {
public:
    DetachedIndexField(std::shared_ptr<DetachedIndexState> owner,QString name):owner_(std::move(owner)),name_(std::move(name)) {}
    std::string_view className() const override {return "Field";}
    bool isNativeType(std::string_view type) const override {return type=="dao.field";}
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {if(lower(name)=="properties")return VbaArgumentSignature{{"Index"},0};return {};}
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        owner_->check();
        if(lower(name)=="properties")return nativeSchemaFieldCatalogProperties(shared_from_this(),properties_,SchemaFieldCatalogKind::Index,args);
        if(!args.empty()) throw VbaRuntimeError(450,"DAO: Index field property takes no arguments");
        if(owner_->table->attached) return owner_->attachedIndex->member("Fields",{VbaValue::string(name_.toStdString())}).object->member(name,args);
        const auto key=lower(name);if(key=="name") return VbaValue::string(name_.toStdString());if(key=="attributes") return VbaValue::longInteger(descending_ ? 1 : 0);
        throw VbaRuntimeError(3251,"DAO: Index field property unsupported");
    }
    void assign(std::string_view name,const VbaValue& raw) override {
        owner_->mutableCheck();const auto value=scalarVbaValue(raw);if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null index field property");
        if(lower(name)=="name") {name_=text(value.asText());return;}
        if(lower(name)=="attributes") {const auto flag=coerceVbaModuleValue(value,"long").number;if(flag!=0 && flag!=1) throw VbaRuntimeError(3251,"DAO: Only dbDescending index field attribute supported");descending_=flag==1;return;}
        throw VbaRuntimeError(3251,"DAO: Index field assignment unsupported");
    }
    void assignIndexedMember(std::string_view name,const std::vector<VbaValue>& args,const VbaValue& value) override {
        if(lower(name)!="properties"||args.size()!=1)throw VbaRuntimeError(438,"DAO: Unsupported indexed Index field property");
        member("Properties",args).object->assign("Value",value);
    }
    std::shared_ptr<DetachedIndexState> owner_;QString name_;bool descending_{},appended_{};
private:std::weak_ptr<VbaObject> properties_;
};
class DetachedIndexFields final : public VbaObject {
public:
    explicit DetachedIndexFields(std::shared_ptr<DetachedIndexState> owner):owner_(std::move(owner)) {}
    std::string_view className() const override {return "Fields";}
    bool isNativeType(std::string_view type) const override {return type=="dao.fields";}
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {const auto key=lower(name);if(key=="append") return VbaArgumentSignature{{"Object"},1};if(key=="item") return VbaArgumentSignature{{"Index"},1};return {};}
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        owner_->check();const auto key=lower(name);
        if(owner_->table->attached) return owner_->attachedIndex->member("Fields",{}).object->member(name,args);
        if(key=="count" && args.empty()) return integerCount(fields_.size());
        if(key=="refresh" && args.empty()) return {};
        if(key=="append") {
            owner_->mutableCheck();if(args.size()!=1 || args[0].kind!=VbaValue::Kind::Object) throw VbaRuntimeError(450,"DAO: Index field required");
            auto field=std::dynamic_pointer_cast<DetachedIndexField>(args[0].object);
            if(!field || field->owner_!=owner_ || field->appended_) throw VbaRuntimeError(3219,"DAO: Foreign index field");
            if(fields_.size()>=10) throw VbaRuntimeError(3251,"DAO: Index field bound exceeded");
            for(const auto& existing:fields_) if(existing->name_.compare(field->name_,Qt::CaseInsensitive)==0) throw VbaRuntimeError(3191,"DAO: Duplicate index field");
            field->appended_=true;fields_.append(field);return {};
        }
        if(key!="item" || args.size()!=1) throw VbaRuntimeError(450,"DAO: Index field name/index required");
        const auto value=scalarVbaValue(args[0]);if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null index field index");
        if(value.kind==VbaValue::Kind::Text) {for(const auto& field:fields_) if(field->name_.compare(text(value.asText()),Qt::CaseInsensitive)==0) return VbaValue::reference(field);}
        else {const auto index=coerceVbaModuleValue(value,"long").number;if(index>=0 && index<fields_.size()) return VbaValue::reference(fields_[static_cast<int>(index)]);}
        throw VbaRuntimeError(3265,"DAO: Index field not found");
    }
    VbaValue item(std::string_view name) override {return member("Item",{VbaValue::string(std::string(name))});}
    std::vector<VbaValue> enumerate() override {owner_->check();if(owner_->table->attached) return owner_->attachedIndex->member("Fields",{}).object->enumerate();std::vector<VbaValue> result;for(const auto& field:fields_) result.push_back(VbaValue::reference(field));return result;}
    std::shared_ptr<DetachedIndexState> owner_;QVector<std::shared_ptr<DetachedIndexField>> fields_;
};
class DetachedIndex final : public VbaObject,public std::enable_shared_from_this<DetachedIndex> {
public:
    DetachedIndex(std::shared_ptr<DetachedTableState> owner,QString name):state_(std::make_shared<DetachedIndexState>()) {state_->table=std::move(owner);state_->data.name=std::move(name);fields_=std::make_shared<DetachedIndexFields>(state_);}
    std::string_view className() const override {return "Index";}
    bool isNativeType(std::string_view type) const override {return type=="dao.index";}
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {const auto key=lower(name);if(state_->table->attached&&state_->attachedIndex)return state_->attachedIndex->argumentSignature(name);if(key=="properties") return VbaArgumentSignature{{"Index"},0};if(key=="createfield") return VbaArgumentSignature{{"Name"},0};if(key=="fields") return VbaArgumentSignature{{"Index"},0};return {};}
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        state_->check();const auto key=lower(name);
        if(key=="properties") {
            static const CatalogProperties::Names names{{"Name",10},{"Primary",1},{"Unique",1},{"Required",1},{"IgnoreNulls",1},{"DistinctCount",4}};
            return CatalogProperties::get(shared_from_this(),properties_,names,args);
        }
        if(state_->table->attached) return state_->attachedIndex->member(name,args);
        if(key=="fields") return args.empty() ? VbaValue::reference(fields_) : fields_->member("Item",args);
        if(key=="createfield") {if(args.size()>1) throw VbaRuntimeError(450,"DAO: Index.CreateField takes Name only");return VbaValue::reference(std::make_shared<DetachedIndexField>(state_,args.empty() ? QString{} : text(args[0].asText())));}
        if(!args.empty()) throw VbaRuntimeError(450,"DAO: Index property takes no arguments");
        if(key=="name") return VbaValue::string(state_->data.name.toStdString());
        if(key=="primary") return VbaValue::logical(state_->data.kind==1);
        if(key=="unique") return VbaValue::logical(state_->data.flags&1);
        if(key=="required") return VbaValue::logical(state_->data.flags&8);
        if(key=="ignorenulls") return VbaValue::logical(state_->data.flags&2);
        throw VbaRuntimeError(3251,"DAO: Index member unsupported");
    }
    void assignIndexedMember(std::string_view name,const std::vector<VbaValue>& args,const VbaValue& value) override {
        state_->check();
        if(lower(name)=="properties"&&args.size()==1) {member("Properties",args).object->assign("Value",value);return;}
        throw VbaRuntimeError(438,"DAO: Unsupported indexed Index property");
    }
    void assign(std::string_view name,const VbaValue& raw) override {
        state_->check();
        if(state_->table->attached&&lower(name)=="name") {state_->attachedIndex->assign(name,raw);return;}
        state_->mutableCheck();const auto key=lower(name);const auto value=scalarVbaValue(raw);if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null index property");
        if(key=="name") {state_->data.name=text(value.asText());return;}
        const auto enabled=coerceVbaModuleValue(value,"boolean").truthy();
        if(key=="primary") {state_->data.kind=enabled ? 1 : 0;if(enabled) state_->data.flags|=1;return;}
        if(key=="unique") {if(!enabled && state_->data.kind==1) throw VbaRuntimeError(3251,"DAO: Primary index must be unique");state_->data.flags=enabled ? state_->data.flags|1 : state_->data.flags&~1;return;}
        if(key=="required") {state_->data.flags=enabled ? state_->data.flags|8 : state_->data.flags&~8;return;}
        if(key=="ignorenulls") {state_->data.flags=enabled?state_->data.flags|2:state_->data.flags&~2;return;}
        throw VbaRuntimeError(3251,"DAO: Index option unsupported");
    }
    std::shared_ptr<DetachedIndexState> state_;std::shared_ptr<DetachedIndexFields> fields_;
private:std::weak_ptr<VbaObject> properties_;
};
class DetachedIndexes final : public VbaObject {
public:
    explicit DetachedIndexes(std::shared_ptr<DetachedTableState> owner):owner_(std::move(owner)) {}
    std::string_view className() const override {return "Indexes";}
    bool isNativeType(std::string_view type) const override {return type=="dao.indexes";}
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {const auto key=lower(name);if(key=="append") return VbaArgumentSignature{{"Object"},1};if(key=="item") return VbaArgumentSignature{{"Index"},1};return {};}
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        owner_->workspace->check();const auto key=lower(name);
        if(owner_->attached) return owner_->attached->member("Indexes",{}).object->member(name,args);
        if(key=="count" && args.empty()) return integerCount(indexes_.size());
        if(key=="refresh" && args.empty()) return {};
        if(key=="append") {
            if(args.size()!=1 || args[0].kind!=VbaValue::Kind::Object) throw VbaRuntimeError(450,"DAO: Index required");
            auto index=std::dynamic_pointer_cast<DetachedIndex>(args[0].object);
            if(!index || index->state_->table!=owner_ || index->state_->appended) throw VbaRuntimeError(3219,"DAO: Foreign/attached index");
            for(const auto& existing:indexes_) if(existing->state_->data.name.compare(index->state_->data.name,Qt::CaseInsensitive)==0) throw VbaRuntimeError(3191,"DAO: Duplicate index name");
            index->state_->appended=true;indexes_.append(index);return {};
        }
        if(key!="item" || args.size()!=1) throw VbaRuntimeError(450,"DAO: Index name/index required");
        const auto value=scalarVbaValue(args[0]);if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null index");
        if(value.kind==VbaValue::Kind::Text) {for(const auto& index:indexes_) if(index->state_->data.name.compare(text(value.asText()),Qt::CaseInsensitive)==0) return VbaValue::reference(index);}
        else {const auto index=coerceVbaModuleValue(value,"long").number;if(index>=0 && index<indexes_.size()) return VbaValue::reference(indexes_[static_cast<int>(index)]);}
        throw VbaRuntimeError(3265,"DAO: Index not found");
    }
    VbaValue item(std::string_view name) override {return member("Item",{VbaValue::string(std::string(name))});}
    std::vector<VbaValue> enumerate() override {owner_->workspace->check();if(owner_->attached) return owner_->attached->member("Indexes",{}).object->enumerate();std::vector<VbaValue> result;for(const auto& index:indexes_) result.push_back(VbaValue::reference(index));return result;}
    std::shared_ptr<DetachedTableState> owner_;QVector<std::shared_ptr<DetachedIndex>> indexes_;
};
class DetachedTableDefinition final : public VbaObject,public std::enable_shared_from_this<DetachedTableDefinition> {
public:
    DetachedTableDefinition(QSqlDatabase db,QString name):state_(std::make_shared<DetachedTableState>()) {state_->db=db;state_->workspace=workspaceState(db);state_->name=std::move(name);fields_=std::make_shared<DetachedFields>(state_);indexes_=std::make_shared<DetachedIndexes>(state_);}
    std::string_view className() const override {return "TableDef";}
    bool isNativeType(std::string_view type) const override {return type=="dao.tabledef";}
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {const auto key=lower(name);if(key=="createfield") return VbaArgumentSignature{{"Name","Type","Size"},0};if(key=="createindex") return VbaArgumentSignature{{"Name"},0};if(key=="fields" || key=="indexes" || key=="properties") return VbaArgumentSignature{{"Index"},0};return {};}
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        state_->workspace->check();const auto key=lower(name);
        if(key=="properties") {
            if(state_->attached && !state_->attached->valid())throw VbaRuntimeError(3420,"DAO: TableDef is unavailable");
            // Keep the same named Property handles across TableDefs.Append.
            // Attached-only properties still use the owner getter, never a
            // fabricated detached RecordCount or Updatable value.
            static const CatalogProperties::Names names{{"Name",10},{"Attributes",4},{"Connect",10},{"SourceTableName",10},{"Updatable",1},{"RecordCount",4},{"ValidationRule",10},{"ValidationText",10}};
            return CatalogProperties::get(shared_from_this(),properties_,names,args);
        }
        if(state_->attached) return state_->attached->member(name,args);
        if(args.empty() && (key=="attributes" || key=="connect" || key=="sourcetablename")) return key=="attributes" ? VbaValue::longInteger(0) : VbaValue::string("");
        if(key=="name" && args.empty()) return VbaValue::string(state_->name.toStdString());
        if(args.empty() && (key=="validationrule" || key=="validationtext"))return VbaValue::string((key=="validationrule"?state_->recordRule.rule:state_->recordRule.message).toStdString());
        if(key=="fields") return args.empty() ? VbaValue::reference(fields_) : fields_->member("Item",args);
        if(key=="indexes") return args.empty() ? VbaValue::reference(indexes_) : indexes_->member("Item",args);
        if(key=="createindex") {
            if(args.size()>1) throw VbaRuntimeError(450,"DAO: CreateIndex takes Name only");
            if(!args.empty() && args[0].kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null index name");
            return VbaValue::reference(std::make_shared<DetachedIndex>(state_,args.empty() ? QString{} : text(args[0].asText())));
        }
        if(key=="createfield") {
            if(args.size()>3) throw VbaRuntimeError(450,"DAO: CreateField accepts Name, Type and Size");
            QString fieldName;int type=0,size=0;
            if(!args.empty() && args[0].kind!=VbaValue::Kind::Missing) {if(args[0].kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null field name");fieldName=text(args[0].asText());}
            if(args.size()>1 && args[1].kind!=VbaValue::Kind::Missing) type=static_cast<int>(coerceVbaModuleValue(scalarVbaValue(args[1]),"integer").number);
            if(args.size()>2 && args[2].kind!=VbaValue::Kind::Missing) size=static_cast<int>(coerceVbaModuleValue(scalarVbaValue(args[2]),"long").number);
            return VbaValue::reference(std::make_shared<DetachedField>(state_,fieldName,type,size));
        }
        throw VbaRuntimeError(3251,"DAO: Detached TableDef member unsupported");
    }
    void assignIndexedMember(std::string_view name,const std::vector<VbaValue>& args,const VbaValue& value) override {
        if(lower(name)!="properties"||args.size()!=1)throw VbaRuntimeError(438,"DAO: Unsupported indexed TableDef property");
        member("Properties",args).object->assign("Value",value);
    }
    void assign(std::string_view name,const VbaValue& raw) override {
        state_->workspace->check();if(state_->attached) {state_->attached->assign(name,raw);return;}const auto key=lower(name);if(key!="name" && key!="attributes" && key!="connect" && key!="sourcetablename" && key!="validationrule" && key!="validationtext") throw VbaRuntimeError(383,"DAO: TableDef property is read-only");
        const auto value=scalarVbaValue(raw);state_->workspace->check();if(state_->attached) {state_->attached->assign(name,value);return;}if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null TableDef property");if(key=="name") {state_->name=text(value.asText());return;}
        if(key=="validationrule" || key=="validationtext") {auto rule=state_->recordRule;if(key=="validationrule")rule.rule=text(value.asText()).trimmed();else rule.message=text(value.asText());checkRecordRuleText(rule);state_->recordRule=std::move(rule);return;}
        if(key=="attributes" ? coerceVbaModuleValue(value,"long").number!=0 : !value.asText().empty()) throw VbaRuntimeError(3251,"DAO: Linked/system TableDef creation is not implemented");
    }
    void appendDesignerDecimal(const QString& name,int precision,int scale,bool required,const QString& defaultSource) {
        state_->workspace->check();if(state_->attached)throw VbaRuntimeError(3219,"Designer requires a detached table");
        auto field=std::make_shared<DetachedField>(state_,name,20,0);
        field->designerDecimalShape_=QPair<int,int>{precision,scale};field->required_=required;field->default_=canonicalDecimalDefault(defaultSource,*field->designerDecimalShape_);
        fields_->member("Append",{VbaValue::reference(field)});
    }
    void append(QSqlDatabase db) {
        state_->workspace->check();if(state_->attached || workspaceState(db)!=state_->workspace) throw VbaRuntimeError(3219,"DAO: TableDef belongs to a different or attached database");
        const auto name=state_->name;
        if(name.isEmpty() || name.trimmed()!=name || name.size()>64 || name.contains(QChar(0)) || !name.isValidUtf16() || name.startsWith("_la_",Qt::CaseInsensitive) || name.startsWith("sqlite_",Qt::CaseInsensitive)) throw VbaRuntimeError(5,"DAO: Invalid/reserved table name");
        if(fields_->fields_.isEmpty()) throw VbaRuntimeError(3264,"DAO: Cannot append a table without fields");
        QVector<AccessSourceIndex> indexes;QSet<QString> indexNames,requiredColumns;int primaryCount=0;
        for(const auto& index:indexes_->indexes_) {
            auto data=index->state_->data;
            if(data.name.isEmpty() || data.name.trimmed()!=data.name || data.name.size()>64 || data.name.contains(QChar(0)) || !data.name.isValidUtf16()) throw VbaRuntimeError(5,"DAO: Invalid index name");
            if(indexNames.contains(data.name.toCaseFolded())) throw VbaRuntimeError(3191,"DAO: Duplicate index name");indexNames.insert(data.name.toCaseFolded());
            if(index->fields_->fields_.isEmpty()) throw VbaRuntimeError(3264,"DAO: Index requires fields");
            if(data.kind==1 && ++primaryCount>1) throw VbaRuntimeError(3283,"DAO: Multiple primary indexes");
            QSet<QString> seen;
            for(const auto& indexField:index->fields_->fields_) {
                QString canonical;int type=0;
                for(const auto& field:fields_->fields_) if(field->name_.compare(indexField->name_,Qt::CaseInsensitive)==0) {canonical=field->name_;type=field->type_;break;}
                if(canonical.isEmpty()) throw VbaRuntimeError(3265,"DAO: Index field absent from table");
                if(type==11 || type==12) throw VbaRuntimeError(3251,"DAO: Binary/Memo indexes unsupported");
                if(seen.contains(canonical.toCaseFolded())) throw VbaRuntimeError(3191,"DAO: Duplicate index field");seen.insert(canonical.toCaseFolded());
                data.columns.append(canonical);data.descending.append(indexField->descending_);
                if(data.kind==1 || (data.flags&8)) requiredColumns.insert(canonical.toCaseFolded());
            }
            validateIgnoreNullsShape(data);indexes.append(data);
        }
        QStringList definitions;QSet<QString> names;QMap<QString,QString> decimalPhysicalDefinitions;
        for(const auto& field:fields_->fields_) {
            if(names.contains(field->name_.toCaseFolded())) throw VbaRuntimeError(3191,"DAO: Duplicate field name");
            names.insert(field->name_.toCaseFolded());auto definition=field->definition();
            if(field->type_==20&&field->designerDecimalShape_)definition=nativeDecimalDdlPlaceholder(field->name_,definition,decimalPhysicalDefinitions);
            if(requiredColumns.contains(field->name_.toCaseFolded()) && !field->required_ && !(field->attributes_&16)) definition+=" NOT NULL";
            definitions.append(definition);
        }
        for(const auto& index:indexes) if(index.kind==1) {
            QStringList columns;for(int i=0;i<index.columns.size();++i) columns.append(schemaJetName(index.columns[i])+(index.descending[i] ? " DESC" : " ASC"));
            definitions.append("PRIMARY KEY ("+columns.join(',')+")");
        }
        QVector<NativeRecordRuleColumn> ruleColumns;for(const auto& field:fields_->fields_)ruleColumns.append({field->name_,field->type_,field->canonicalDate_});
        const auto validation=recordValidationClause(state_->recordRule,ruleColumns);if(!validation.isEmpty())definitions.append(validation);
        QMap<QString,QPair<int,int>> decimalShapes;for(const auto& field:fields_->fields_)if(field->type_==20&&field->designerDecimalShape_)decimalShapes.insert(field->name_.toCaseFolded(),*field->designerDecimalShape_);
        QSqlQuery query(db);
        if(!decimalShapes.isEmpty()){
            if(!query.prepare("SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE OR name='_la_table_schema' COLLATE NOCASE OR name='_la_access_indexes' COLLATE NOCASE"))queryFailure(query);
            query.addBindValue(name);if(!query.exec())queryFailure(query);
            if(query.next())throw VbaRuntimeError(3251,"Decimal designer requires unshadowed table and catalogs");query.finish();
            if(!query.exec("PRAGMA ignore_check_constraints")||!query.next())queryFailure(query);
            if(query.value(0).toInt()!=0)throw VbaRuntimeError(3251,"Decimal designer requires enforced constraints");query.finish();
        }
        const auto savepoint="la_schema_builder_"+QUuid::createUuid().toString(QUuid::Id128);
        if(!query.exec("SAVEPOINT "+savepoint)) queryFailure(query);
        bool completed=false;const auto rollback=qScopeGuard([&] {if(!completed) {query.exec("ROLLBACK TO "+savepoint);query.exec("RELEASE "+savepoint);}});
        executeAction(db,compileNativeTableDdl(name,definitions,decimalPhysicalDefinitions),{});
        QJsonArray indexMetadata,indexColumns;for(const auto& field:fields_->fields_) indexColumns.append(field->name_);
        for(int position=0;position<indexes.size();++position) {
            const auto& index=indexes[position];QStringList columns;QJsonArray entries;
            for(int i=0;i<index.columns.size();++i) {columns.append(quote(index.columns[i])+(index.descending[i] ? " DESC" : " ASC"));entries.append(QJsonObject{{"name",index.columns[i]},{"descending",index.descending[i]}});}
            if(index.kind!=1 && !query.exec(nativeSecondaryIndexSql(name,index))) queryFailure(query);
            indexMetadata.append(QJsonObject{{"name",index.name},{"kind",index.kind},{"flags",index.flags},{"fields",entries}});
        }
        const auto indexDefinition=QJsonDocument(QJsonObject{{"version",1},{"source_table",name},{"columns",indexColumns},{"indexes",indexMetadata}}).toJson(QJsonDocument::Compact);
        if(!query.exec("CREATE TABLE IF NOT EXISTS main._la_access_indexes(table_name TEXT PRIMARY KEY,definition TEXT NOT NULL)")) queryFailure(query);
        query.prepare("INSERT INTO main._la_access_indexes(table_name,definition) VALUES(?,?)");query.addBindValue(name);query.addBindValue(QString::fromUtf8(indexDefinition));if(!query.exec()) queryFailure(query);
        QJsonArray metadata;
        for(const auto& field:fields_->fields_) metadata.append(field->metadata());
        if(!query.exec("CREATE TABLE IF NOT EXISTS main._la_table_schema(table_name TEXT PRIMARY KEY,definition TEXT NOT NULL)")) queryFailure(query);
        query.prepare("INSERT INTO main._la_table_schema(table_name,definition) VALUES(?,?)");query.addBindValue(name);query.addBindValue(QJsonDocument(metadata).toJson(QJsonDocument::Compact));
        if(!query.exec()) queryFailure(query);
        writeNativeRecordRule(db,name,state_->recordRule);
        if(!decimalShapes.isEmpty()&&nativeTableDecimalTypes(db,name)!=decimalShapes)
            throw VbaRuntimeError(3251,"Decimal designer storage proof changed; table creation rolled back");
        (void)readNativeIndexCatalog(db,name);
        const auto attached=std::make_shared<TableDefinition>(db,name);
        QVector<std::shared_ptr<VbaObject>> fieldBindings,indexBindings;
        for(const auto& field:fields_->fields_) fieldBindings.append(attached->member("Fields",{VbaValue::string(field->name_.toStdString())}).object);
        for(const auto& index:indexes) indexBindings.append(attached->member("Indexes",{VbaValue::string(index.name.toStdString())}).object);
        if(!query.exec("RELEASE "+savepoint)) queryFailure(query);completed=true;
        state_->attached=attached;
        for(int i=0;i<fields_->fields_.size();++i) fields_->fields_[i]->attachedField_=fieldBindings[i];
        for(int i=0;i<indexes.size();++i) {indexes_->indexes_[i]->state_->data=indexes[i];indexes_->indexes_[i]->state_->attachedIndex=indexBindings[i];}
    }
private:std::shared_ptr<DetachedTableState> state_;std::shared_ptr<DetachedFields> fields_;std::shared_ptr<DetachedIndexes> indexes_;std::weak_ptr<VbaObject> properties_;
};
std::shared_ptr<VbaObject> createExistingTableField(QSqlDatabase db,const QString& table,const std::vector<VbaValue>& args) {
    if(args.size()>3) throw VbaRuntimeError(450,"DAO: CreateField accepts Name, Type and Size");
    auto owner=std::make_shared<DetachedTableState>();owner->db=db;owner->workspace=workspaceState(db);owner->name=table;owner->existing=std::make_shared<TableDefinition>(db,table);
    QString name;int type=0,size=0;
    if(!args.empty() && args[0].kind!=VbaValue::Kind::Missing) {const auto value=scalarVbaValue(args[0]);if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null field name");name=text(value.asText());}
    if(args.size()>1 && args[1].kind!=VbaValue::Kind::Missing) type=static_cast<int>(coerceVbaModuleValue(scalarVbaValue(args[1]),"integer").number);
    if(args.size()>2 && args[2].kind!=VbaValue::Kind::Missing) size=static_cast<int>(coerceVbaModuleValue(scalarVbaValue(args[2]),"long").number);
    return std::make_shared<DetachedField>(owner,name,type,size);
}
class NativeSchemaSettings {
public:
    explicit NativeSchemaSettings(QSqlDatabase db):db_(std::move(db)),query_(db_) {}
    ~NativeSchemaSettings() {if(changed_) (void)restore();}
    void begin(bool requireForeignKeys) {
        const auto workspace=workspaceState(db_);workspace->check();
        if(!sqlite3_get_autocommit(workspace->connection)) throw VbaRuntimeError(3251,"DAO: Native schema reconstruction requires no active transaction");
        foreignKeys_=pragma("foreign_keys");legacy_=pragma("legacy_alter_table");
        if(requireForeignKeys && foreignKeys_!=1) throw VbaRuntimeError(3251,"DAO: Enforced relation migration requires foreign_keys enabled");
        changed_=true;
        if(!query_.exec("PRAGMA foreign_keys=OFF") || !query_.exec("PRAGMA legacy_alter_table=ON") || pragma("foreign_keys")!=0 || pragma("legacy_alter_table")!=1) throw VbaRuntimeError(3251,"DAO: Native schema migration settings unavailable");
    }
    bool restore() noexcept {
        if(!changed_) return true;
        query_.finish();const bool first=query_.exec("PRAGMA legacy_alter_table="+QString::number(legacy_));const bool second=query_.exec("PRAGMA foreign_keys="+QString::number(foreignKeys_));
        bool checked=false;if(first && second && query_.exec("PRAGMA foreign_keys") && query_.next()) checked=query_.value(0).toInt()==foreignKeys_;query_.finish();
        if(checked && query_.exec("PRAGMA legacy_alter_table") && query_.next()) checked=query_.value(0).toInt()==legacy_;else checked=false;query_.finish();
        changed_=false;if(!checked && db_.driver()) db_.driver()->setProperty("la_schema_restore_failed",true);return checked;
    }
private:
    int pragma(const QString& name) {if(!query_.exec("PRAGMA "+name) || !query_.next()) queryFailure(query_);const int result=query_.value(0).toInt();query_.finish();return result;}
    QSqlDatabase db_;QSqlQuery query_;int foreignKeys_{},legacy_{};bool changed_{};
};
void appendNativeCounter(QSqlDatabase db,const QString& table,const QString& column);
QPair<qint64,QByteArray> nativeTableValueDigest(QSqlDatabase db,const QString& table,const QStringList& columns,const QSet<QString>& numericColumns);


void mutateExistingTableField(QSqlDatabase db,const QString& table,const VbaValue& value,bool erase) {
    refuseAceSnapshotMutation(db,table);
    checkReservedCounterSchemaAction(db);
    const auto workspace=workspaceState(db);
    std::shared_ptr<DetachedField> builder;
    if(!erase) {
        if(value.kind!=VbaValue::Kind::Object) throw VbaRuntimeError(450,"DAO: Detached field required");
        builder=std::dynamic_pointer_cast<DetachedField>(value.object);
        if(!builder || builder->owner_->workspace!=workspace || !builder->owner_->existing || builder->owner_->name.compare(table,Qt::CaseInsensitive)!=0 || builder->appended_ || builder->owner_->attached)
            throw VbaRuntimeError(3219,"DAO: Field belongs to a different or attached table");
        if(!builder->owner_->existing->valid()) throw VbaRuntimeError(3420,"DAO: Field builder table invalidated");
    }
    const bool addCounter=builder && (builder->attributes_&16);
    const bool addDecimal=builder&&builder->type_==20&&builder->designerDecimalShape_.has_value();

    NativeSchemaSettings settings(db);
    if(addCounter) settings.begin(false);
    auto& fieldRevision=workspace->tableFieldRevisions[table.toCaseFolded()];
    if(fieldRevision==std::numeric_limits<quint64>::max()) throw VbaRuntimeError(6,"DAO: Field schema revision overflow");
    QSqlQuery query(db);const auto savepoint="la_field_mutation_"+QUuid::createUuid().toString(QUuid::Id128);
    if(!query.exec("SAVEPOINT "+savepoint)) queryFailure(query);
    bool completed=false;const auto rollback=qScopeGuard([&] {if(!completed) {query.exec("ROLLBACK TO "+savepoint);query.exec("RELEASE "+savepoint);}});
    const auto columns=readTableSchemaColumns(db,table);
    QStringList names;for(const auto& column:columns) names.append(column.name);
    QJsonArray metadata;
    if(db.tables().contains("_la_table_schema")) {
        query.prepare("SELECT definition FROM main._la_table_schema WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);
        if(!query.exec()) queryFailure(query);
        if(query.next()) {const auto document=QJsonDocument::fromJson(query.value(0).toByteArray());if(!document.isArray() || query.next()) throw VbaRuntimeError(3251,"DAO: Field metadata unavailable or ambiguous");metadata=document.array();}query.finish();
    }
    std::optional<QJsonObject> indexMetadata;
    QVector<NativeIndexData> provedIndexes;
    if(db.tables().contains("_la_access_indexes")) {
        query.prepare("SELECT definition FROM main._la_access_indexes WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);
        if(!query.exec()) queryFailure(query);
        if(query.next()) {const auto encoded=query.value(0).toString().toUtf8();if(query.next()) throw VbaRuntimeError(3251,"DAO: Index metadata ambiguous");indexMetadata=QJsonDocument::fromJson(encoded).object();}query.finish();
        if(indexMetadata) provedIndexes=readNativeIndexCatalog(db,table);
    }
    QMap<QString,QPair<int,int>> expectedDecimalShapes;QStringList previousNames;QPair<qint64,QByteArray> previousValues;
    if(addDecimal){
        if(!indexMetadata||metadata.size()!=columns.size())throw VbaRuntimeError(3251,"Decimal addition requires complete native table and index declarations");
        for(const auto& item:metadata)if(item.toObject().value("source_origin").toString()!="DAO_NATIVE")throw VbaRuntimeError(3251,"Decimal addition requires an owned native table");
        for(const auto& column:columns){
            if(!column.nativeAttributes||!column.required||QSet<QString>{"rowid","_rowid_","oid"}.contains(column.name.toCaseFolded()))
                throw VbaRuntimeError(3251,"Decimal addition requires proven native fields and row identity");
        }
        if(!query.prepare("SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE OR name='_la_table_schema' COLLATE NOCASE OR name='_la_access_indexes' COLLATE NOCASE"))queryFailure(query);
        query.addBindValue(table);if(!query.exec())queryFailure(query);
        if(query.next())throw VbaRuntimeError(3251,"Decimal addition requires unshadowed source and catalogs");query.finish();
        if(!query.exec("PRAGMA ignore_check_constraints")||!query.next())queryFailure(query);
        if(query.value(0).toInt()!=0)throw VbaRuntimeError(3251,"Decimal addition requires enforced constraints");query.finish();
        expectedDecimalShapes=checkedDecimalOperationShapes(db,table,columns);
        for(const auto& column:columns)if((column.type=="DECIMAL_EXACT"||column.sourceType==20)&&!expectedDecimalShapes.contains(column.name.toCaseFolded()))
            throw VbaRuntimeError(3251,"Existing Decimal storage shape is not proven");
        previousNames=names;previousValues=nativeTableValueDigest(db,table,previousNames,{});
    }
    QString fieldName;
    if(erase) {
        const auto scalar=scalarVbaValue(value);if(scalar.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null field name");
        const auto requested=text(scalar.asText());for(const auto& name:names) if(name.compare(requested,Qt::CaseInsensitive)==0) {fieldName=name;break;}
        if(fieldName.isEmpty()) throw VbaRuntimeError(3265,"DAO: Field not found");
        if(names.size()<=1) throw VbaRuntimeError(3251,"DAO: Cannot remove the last field");
        if(generatedAccessColumns(db,table).contains(fieldName.toCaseFolded())) throw VbaRuntimeError(3251,"DAO: Counter deletion requires dedicated schema migration");
        if(!query.exec("PRAGMA main.table_info("+quote(table)+")")) queryFailure(query);
        while(query.next()) if(query.value(1).toString().compare(fieldName,Qt::CaseInsensitive)==0 && query.value(5).toInt()>0) throw VbaRuntimeError(3251,"DAO: Primary field deletion requires table reconstruction");query.finish();
        if(!query.exec("PRAGMA main.index_list("+quote(table)+")")) queryFailure(query);
        while(query.next()) {
            if(query.value(4).toBool()) {
                // The catalog reader has checked the exact single-field
                // IgnoreNulls predicate and physical key shape. No other
                // partial predicate can prove it is unrelated to the drop.
                bool unrelated=false;const auto physical=query.value(1).toString();
                for(const auto& item:provedIndexes)if((item.source.flags&2)&&item.source.columns.size()==1&&physical==table+"_"+item.source.name&&item.source.columns.front().compare(fieldName,Qt::CaseInsensitive)!=0)unrelated=true;
                if(!unrelated)throw VbaRuntimeError(3251,"DAO: Partial index dependencies are not proven or include the field");
            }
            QSqlQuery fields(db);if(!fields.exec("PRAGMA main.index_xinfo("+quote(query.value(1).toString())+")")) queryFailure(fields);
            while(fields.next()) if(fields.value(5).toBool() && (fields.value(1).toInt()<0 || fields.value(2).toString().compare(fieldName,Qt::CaseInsensitive)==0)) throw VbaRuntimeError(3251,"DAO: Remove dependent indexes before deleting this field");
        }query.finish();
        for(const auto& child:nativeTableNames(db)) {
            QSqlQuery keys(db);if(!keys.exec("PRAGMA main.foreign_key_list("+quote(child)+")")) queryFailure(keys);
            while(keys.next()) if((child.compare(table,Qt::CaseInsensitive)==0 && keys.value(3).toString().compare(fieldName,Qt::CaseInsensitive)==0)
                || (keys.value(2).toString().compare(table,Qt::CaseInsensitive)==0 && keys.value(4).toString().compare(fieldName,Qt::CaseInsensitive)==0)) throw VbaRuntimeError(3251,"DAO: Field participates in a relation");
        }
        if(db.tables().contains("_la_access_relations")) {
            QSqlQuery relations(db);relations.prepare("SELECT 1 FROM main._la_access_relations WHERE (child_table=? COLLATE NOCASE AND child_column=? COLLATE NOCASE) OR (parent_table=? COLLATE NOCASE AND parent_column=? COLLATE NOCASE)");relations.addBindValue(table);relations.addBindValue(fieldName);relations.addBindValue(table);relations.addBindValue(fieldName);
            if(!relations.exec()) queryFailure(relations);if(relations.next()) throw VbaRuntimeError(3251,"DAO: Field participates in a declared relation");
        }
        // A trusted internal physical drop is deliberately not reparsed as
        // public managed DDL. Identifiers were resolved against main above.
        AccessQueryPlan physical;physical.daoQueryType=96;
        physical.source=physical.sql=physical.compiledSql="ALTER TABLE main."+quote(table)+" DROP COLUMN "+quote(fieldName);
        executeAction(db,physical,{});
        names.removeAll(fieldName);QJsonArray retained;for(const auto& entry:metadata) if(entry.toObject().value("name").toString().compare(fieldName,Qt::CaseInsensitive)!=0) retained.append(entry);metadata=retained;
    } else {
        if(names.size()>=255) throw VbaRuntimeError(3190,"DAO: Too many fields defined");
        fieldName=builder->name_;if(names.contains(fieldName,Qt::CaseInsensitive)) throw VbaRuntimeError(3191,"DAO: Duplicate field name");
        const auto definition=builder->definition();bool emptyRequiredAdd=false;
        if(builder->required_&&!addCounter){if(!query.exec("SELECT 1 FROM main."+quote(table)+" LIMIT 1"))queryFailure(query);emptyRequiredAdd=!query.next();if(query.lastError().isValid())queryFailure(query);query.finish();}
        if(addCounter) appendNativeCounter(db,table,fieldName);
        else if(addDecimal){
            if(fieldName.startsWith("_la_",Qt::CaseInsensitive)||QSet<QString>{"rowid","_rowid_","oid"}.contains(fieldName.toCaseFolded()))
                throw VbaRuntimeError(3251,"Decimal field name is reserved");
            QMap<QString,QString> replacements;const auto placeholder=nativeDecimalDdlPlaceholder(fieldName,definition,replacements);
            executeAction(db,compileNativeDecimalDdl("ALTER TABLE "+schemaJetName(table)+" ADD COLUMN "+placeholder,replacements),{},emptyRequiredAdd);
            expectedDecimalShapes.insert(fieldName.toCaseFolded(),*builder->designerDecimalShape_);
        }else executeAction(db,compileAccessQuery("ALTER TABLE "+schemaJetName(table)+" ADD COLUMN "+definition),{},emptyRequiredAdd);
        names.append(fieldName);metadata.append(builder->metadata());
    }
    if(!query.exec("CREATE TABLE IF NOT EXISTS main._la_table_schema(table_name TEXT PRIMARY KEY,definition TEXT NOT NULL)")) queryFailure(query);
    query.prepare("INSERT INTO main._la_table_schema(table_name,definition) VALUES(?,?) ON CONFLICT(table_name) DO UPDATE SET definition=excluded.definition");query.addBindValue(table);query.addBindValue(QJsonDocument(metadata).toJson(QJsonDocument::Compact));if(!query.exec()) queryFailure(query);
    if(indexMetadata) {
        QJsonArray declared;for(const auto& name:names) declared.append(name);indexMetadata->insert("columns",declared);
        query.prepare("UPDATE main._la_access_indexes SET definition=? WHERE table_name=? COLLATE NOCASE");query.addBindValue(QString::fromUtf8(QJsonDocument(*indexMetadata).toJson(QJsonDocument::Compact)));query.addBindValue(table);
        if(!query.exec() || query.numRowsAffected()!=1) throw VbaRuntimeError(3251,"DAO: Index metadata changed during field mutation");
        (void)readNativeIndexCatalog(db,table);
    }
    const auto storedColumns=readTableSchemaColumns(db,table);
    if(addDecimal){
        if(checkedDecimalStorage(db,table,storedColumns)!=expectedDecimalShapes||nativeTableValueDigest(db,table,previousNames,{})!=previousValues)
            throw VbaRuntimeError(3251,"Decimal addition changed existing values or physical storage shape");
        const auto token=canonicalDecimalDefault(builder->default_,*builder->designerDecimalShape_);
        const auto expected=token.isEmpty()||token=="NULL"?QVariant{}:sqlDecimalFieldValue(exactTransferDecimal(token),builder->designerDecimalShape_->first,builder->designerDecimalShape_->second);
        QSqlQuery check(db);if(!check.prepare("SELECT count(*) FROM main."+quote(table)+" WHERE "+quote(fieldName)+" IS NOT ?"))queryFailure(check);
        check.addBindValue(expected);if(!check.exec()||!check.next())queryFailure(check);
        if(check.value(0).toLongLong()!=0)throw VbaRuntimeError(3251,"Decimal addition produced an unexpected existing-row value");
    }
    std::shared_ptr<TableDefinition> attached;std::shared_ptr<VbaObject> fieldBinding;
    if(builder) {attached=std::make_shared<TableDefinition>(db,table);fieldBinding=attached->member("Fields",{VbaValue::string(fieldName.toStdString())}).object;}
    if(!query.exec("RELEASE "+savepoint)) queryFailure(query);completed=true;++fieldRevision;
    if(builder) {builder->appended_=true;builder->owner_->attached=std::move(attached);builder->attachedField_=std::move(fieldBinding);}
    if(!settings.restore()) throw DaoStoredSchemaChange("DAO: Counter field stored; connection settings failed to restore, reopen the project");
}

std::shared_ptr<VbaObject> createExistingTableIndex(QSqlDatabase db,const QString& table,const QString& name) {
    (void)readNativeIndexCatalog(db,table);
    auto owner=std::make_shared<DetachedTableState>();owner->db=db;owner->workspace=workspaceState(db);owner->name=table;owner->existing=std::make_shared<TableDefinition>(db,table);
    return std::make_shared<DetachedIndex>(owner,name);
}
bool mutateNativeSchemaIndex(QSqlDatabase db,const QString& table,const VbaValue& value,bool erase);
void mutateExistingTableIndex(QSqlDatabase db,const QString& table,const VbaValue& raw,bool erase) {
    refuseAceSnapshotMutation(db,table);
    const auto value=erase ? scalarVbaValue(raw) : raw;
    if(mutateNativeSchemaIndex(db,table,value,erase)) return;
    checkReservedCounterSchemaAction(db);
    QSqlQuery query(db);const auto savepoint="la_index_mutation_"+QUuid::createUuid().toString(QUuid::Id128);
    if(!query.exec("SAVEPOINT "+savepoint)) queryFailure(query);
    bool completed=false;const auto rollback=qScopeGuard([&] {if(!completed) {query.exec("ROLLBACK TO "+savepoint);query.exec("RELEASE "+savepoint);}});
    const auto current=readNativeIndexCatalog(db,table);
    QVector<AccessSourceIndex> definitions;for(const auto& row:current) definitions.append(row.source);
    const auto columns=readTableSchemaColumns(db,table);QStringList columnNames;for(const auto& column:columns) columnNames.append(column.name);
    std::shared_ptr<DetachedIndex> builder;
    if(erase) {
        const auto scalar=scalarVbaValue(value);if(scalar.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null index name");
        const auto requested=text(scalar.asText());int position=-1;
        for(int i=0;i<definitions.size();++i) if(definitions[i].name.compare(requested,Qt::CaseInsensitive)==0) {position=i;break;}
        if(position<0) throw VbaRuntimeError(3265,"DAO: Index not found");
        if(definitions[position].kind==1) throw VbaRuntimeError(3251,"DAO: Primary index deletion requires table reconstruction");
        if((definitions[position].flags&1) && db.tables().contains("_la_access_relations")) {
            QSqlQuery relations(db);relations.prepare("SELECT 1 FROM main._la_access_relations WHERE (flags & 1)!=0 AND (child_table=? COLLATE NOCASE OR parent_table=? COLLATE NOCASE)");relations.addBindValue(table);relations.addBindValue(table);
            if(!relations.exec()) queryFailure(relations);if(relations.next()) throw VbaRuntimeError(3251,"DAO: Remove one-to-one relations before deleting unique indexes");
        }
        if(definitions[position].flags&1) for(const auto& child:nativeTableNames(db)) {
            QSqlQuery references(db);if(!references.exec("PRAGMA main.foreign_key_list("+quote(child)+")")) queryFailure(references);
            while(references.next()) if(references.value(2).toString().compare(table,Qt::CaseInsensitive)==0)
                throw VbaRuntimeError(3251,"DAO: Unique index deletion on a referenced table requires dependency analysis");
        }
        if(!query.exec("DROP INDEX main."+quote(table+"_"+definitions[position].name))) queryFailure(query);
        definitions.removeAt(position);
    } else {
        if(value.kind!=VbaValue::Kind::Object) throw VbaRuntimeError(450,"DAO: Index builder required");
        builder=std::dynamic_pointer_cast<DetachedIndex>(value.object);
        if(!builder || builder->state_->table->workspace!=workspaceState(db) || !builder->state_->table->existing
            || builder->state_->table->name.compare(table,Qt::CaseInsensitive)!=0 || builder->state_->appended)
            throw VbaRuntimeError(3219,"DAO: Index builder belongs to a different or attached table");
        builder->state_->mutableCheck();auto definition=builder->state_->data;
        if(definition.name.isEmpty() || definition.name.trimmed()!=definition.name || definition.name.size()>64 || definition.name.contains(QChar(0)) || !definition.name.isValidUtf16()) throw VbaRuntimeError(5,"DAO: Invalid index name");
        for(const auto& existing:definitions) if(existing.name.compare(definition.name,Qt::CaseInsensitive)==0) throw VbaRuntimeError(3191,"DAO: Duplicate index name");
        if(definition.kind==1) throw VbaRuntimeError(3251,"DAO: Adding primary index requires table reconstruction");
        if(builder->fields_->fields_.isEmpty()) throw VbaRuntimeError(3264,"DAO: Index requires fields");
        QMap<QString,bool> required;
        if(!query.exec("PRAGMA main.table_info("+quote(table)+")")) queryFailure(query);
        while(query.next()) required.insert(query.value(1).toString().toCaseFolded(),query.value(3).toBool());query.finish();
        QSet<QString> seen;QStringList expressions;
        for(const auto& field:builder->fields_->fields_) {
            QString canonical;int type=0;
            for(const auto& column:columns) if(column.name.compare(field->name_,Qt::CaseInsensitive)==0) {canonical=column.name;type=column.sourceType ? column.sourceType : provenDaoFieldType(column.type);break;}
            if(canonical.isEmpty()) throw VbaRuntimeError(3265,"DAO: Index field absent from table");
            if(type<=0 || type==11 || type==12 || type==15) throw VbaRuntimeError(3251,"DAO: Index field type unsupported");
            if(seen.contains(canonical.toCaseFolded())) throw VbaRuntimeError(3191,"DAO: Duplicate index field");seen.insert(canonical.toCaseFolded());
            if((definition.flags&8) && !required.value(canonical.toCaseFolded())) throw VbaRuntimeError(3251,"DAO: Required index needs existing NOT NULL columns");
            definition.columns.append(canonical);definition.descending.append(field->descending_);
            expressions.append(quote(canonical)+(field->descending_ ? " DESC" : " ASC"));
        }
        if(!query.exec(nativeSecondaryIndexSql(table,definition))) queryFailure(query);
        definitions.append(definition);
    }
    QJsonArray entries,names;for(const auto& column:columnNames) names.append(column);
    for(const auto& definition:definitions) {
        QJsonArray fields;for(int i=0;i<definition.columns.size();++i) fields.append(QJsonObject{{"name",definition.columns[i]},{"descending",definition.descending[i]}});
        entries.append(QJsonObject{{"name",definition.name},{"kind",definition.kind},{"flags",definition.flags},{"fields",fields}});
    }
    const auto encoded=QJsonDocument(QJsonObject{{"version",1},{"source_table",table},{"columns",names},{"indexes",entries}}).toJson(QJsonDocument::Compact);
    (void)checkedAccessSourceIndexes(encoded,columnNames);
    query.prepare("UPDATE main._la_access_indexes SET definition=? WHERE table_name=? COLLATE NOCASE");query.addBindValue(QString::fromUtf8(encoded));query.addBindValue(table);
    if(!query.exec() || query.numRowsAffected()!=1) throw VbaRuntimeError(3251,"DAO: Index catalog changed during mutation");
    (void)readNativeIndexCatalog(db,table);
    std::shared_ptr<TableDefinition> attached;std::shared_ptr<VbaObject> indexBinding;
    if(builder) {attached=std::make_shared<TableDefinition>(db,table);indexBinding=attached->member("Indexes",{VbaValue::string(definitions.last().name.toStdString())}).object;}
    if(!query.exec("RELEASE "+savepoint)) queryFailure(query);completed=true;
    if(builder) {builder->state_->data=definitions.last();builder->state_->appended=true;builder->state_->table->attached=std::move(attached);builder->state_->attachedIndex=std::move(indexBinding);}
}

void executeManagedTableDdl(QSqlDatabase db,const AccessQueryPlan& plan,const QMap<QString,QVariant>& bindings) {
    const auto fresh=compileAccessQuery(plan.source);
    if(!fresh.managedTable||fresh.managedTable!=plan.managedTable||plan.sql!=fresh.sql||plan.compiledSql!=fresh.compiledSql||plan.daoQueryType!=96||!plan.parameters.isEmpty()||!bindings.isEmpty())
        throw VbaRuntimeError(3251,"DAO: Managed table DDL plan changed; recompile it");
    const auto declaration=*fresh.managedTable;
    checkReservedCounterSchemaAction(db);QSqlQuery proof(db);
    proof.prepare("SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE OR name COLLATE NOCASE IN ('_la_table_schema','_la_access_indexes','_la_table_validation')");proof.addBindValue(declaration.table);
    if(!proof.exec())queryFailure(proof);if(proof.next())throw VbaRuntimeError(3251,"DAO: Managed SQL table requires unshadowed table and metadata");proof.finish();
    if(!proof.exec("PRAGMA ignore_check_constraints")||!proof.next())queryFailure(proof);
    if(proof.value(0).toInt()!=0)throw VbaRuntimeError(3251,"DAO: Managed SQL table requires enforced constraints");proof.finish();
    const auto str=[](const QString& name){return VbaValue::string(name.toStdString());};
    const auto table=std::make_shared<DetachedTableDefinition>(db,declaration.table);
    QSet<QString> required,impliedRequired;
    for(const auto& column:declaration.fields)if(column.required||column.counter)required.insert(column.name.toCaseFolded());
    for(const auto& index:declaration.indexes)if(index.primary||index.requiredOnly)for(const auto& name:index.columns)impliedRequired.insert(name.toCaseFolded());
    for(const auto& column:declaration.fields){
        auto field=table->member("CreateField",{str(column.name),VbaValue::integer(column.type),VbaValue::integer(column.size)}).object;
        field->assign("Required",VbaValue::logical(column.required));
        if(column.counter)field->assign("Attributes",VbaValue::longInteger(16));
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    }
    for(const auto& definition:declaration.indexes){
        // Unlike SQLite, Jet's nullable unique-key behavior is not yet a
        // checked contract. Primary keys and explicitly required keys only.
        if(!definition.primary&&!definition.requiredOnly)for(const auto& name:definition.columns)if(!required.contains(name.toCaseFolded())&&!impliedRequired.contains(name.toCaseFolded()))throw VbaRuntimeError(3251,"DAO: SQL unique constraint requires checked non-null keys");
        auto index=table->member("CreateIndex",{str(definition.name)}).object;
        index->assign("Primary",VbaValue::logical(definition.primary));index->assign("Unique",VbaValue::logical(!definition.requiredOnly));index->assign("Required",VbaValue::logical(definition.requiredOnly));
        for(const auto& name:definition.columns){auto field=index->member("CreateField",{str(name)}).object;index->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});}
        table->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});
    }
    table->append(db);
}

void executeManagedColumnDdl(QSqlDatabase db,const AccessQueryPlan& plan,const QMap<QString,QVariant>& bindings) {
    using Mode=AccessManagedColumnDeclaration::Mode;
    const auto fresh=compileAccessQuery(plan.source);
    if(!fresh.managedColumn||fresh.managedColumn!=plan.managedColumn||plan.sql!=fresh.sql||plan.compiledSql!=fresh.compiledSql||plan.daoQueryType!=96||!plan.parameters.isEmpty()||!bindings.isEmpty())throw VbaRuntimeError(3251,"DAO: Managed column DDL plan changed; recompile it");
    const auto declaration=*fresh.managedColumn;const auto field=declaration.field;
    checkReservedCounterSchemaAction(db);const auto workspace=workspaceState(db);QString table;
    for(const auto& name:nativeTableNames(db))if(name.compare(declaration.table,Qt::CaseInsensitive)==0){if(!table.isEmpty())throw VbaRuntimeError(3251,"DAO: Managed column table identity ambiguous");table=name;}
    if(table.isEmpty())throw VbaRuntimeError(3078,"DAO: Managed column target unavailable");
    refuseAceSnapshotMutation(db,table);QSqlQuery proof(db);
    proof.prepare("SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE OR name COLLATE NOCASE IN ('_la_table_schema','_la_access_indexes','_la_table_validation')");proof.addBindValue(table);
    if(!proof.exec())queryFailure(proof);if(proof.next())throw VbaRuntimeError(3251,"DAO: Managed column DDL requires unshadowed table and metadata");proof.finish();
    const auto columns=readTableSchemaColumns(db,table);QJsonArray metadata;bool schemaDeclaration=false,indexDeclaration=false;
    for(const auto& catalog:{QString("_la_table_schema"),QString("_la_access_indexes")}){
        proof.prepare("SELECT type FROM main.sqlite_schema WHERE name=? COLLATE NOCASE");proof.addBindValue(catalog);if(!proof.exec())queryFailure(proof);
        const bool present=proof.next();if(present&&(proof.value(0).toString()!="table"||proof.next()))throw VbaRuntimeError(3251,"DAO: Schema catalog identity unproven");proof.finish();if(!present)continue;
        proof.prepare("SELECT definition FROM main."+quote(catalog)+" WHERE table_name=? COLLATE NOCASE");proof.addBindValue(table);if(!proof.exec())queryFailure(proof);
        if(proof.next()){if(catalog=="_la_table_schema"){schemaDeclaration=true;const auto document=QJsonDocument::fromJson(proof.value(0).toByteArray());if(!document.isArray())throw VbaRuntimeError(3251,"DAO: Invalid field declaration");metadata=document.array();}else indexDeclaration=true;if(proof.next())throw VbaRuntimeError(3251,"DAO: Ambiguous column catalog");}proof.finish();
    }
    bool owned=schemaDeclaration&&indexDeclaration&&metadata.size()==columns.size()&&!columns.isEmpty();
    if(owned)for(int at=0;at<columns.size();++at){const auto& column=columns[at];const auto entry=metadata[at].toObject();owned&=entry.value("source_origin").toString()=="DAO_NATIVE"&&entry.value("name").toString()==column.name&&column.nativeAttributes.has_value()&&column.required.has_value();}
    if(!owned){
        if(schemaDeclaration||indexDeclaration||declaration.explicitJet||declaration.mode==Mode::Alter)throw VbaRuntimeError(3251,"DAO: Managed column DDL requires complete owned native schema/index declarations");
        AccessQueryPlan physical;physical.daoQueryType=96;physical.sql="ALTER TABLE main."+quote(table)+(declaration.mode==Mode::Drop?" DROP COLUMN ":" ADD COLUMN ")+quote(field.name);
        if(declaration.mode==Mode::Add)physical.sql+=' '+declaration.sqlType+(field.type==10?"("+QString::number(field.size)+")":QString{})+(field.required?" NOT NULL":"");
        physical.source=physical.compiledSql=physical.sql;executeAction(db,physical,{});return;
    }
    for(const auto& cursor:workspace->nativeRecordsets)if(const auto active=cursor.lock();active&&active->catalogUsesTable(table))throw VbaRuntimeError(3211,"DAO: Close the table Recordset before changing columns");
    if(!proof.exec("PRAGMA ignore_check_constraints")||!proof.next())queryFailure(proof);if(proof.value(0).toInt()!=0)throw VbaRuntimeError(3251,"DAO: Managed column DDL requires enforced constraints");proof.finish();
    const auto indexes=readNativeIndexCatalog(db,table);QStringList preserved;std::optional<TableSchemaColumn> selected;
    for(const auto& column:columns){if(QSet<QString>{"rowid","_rowid_","oid"}.contains(column.name.toCaseFolded()))throw VbaRuntimeError(3251,"DAO: Managed column DDL requires unshadowed row identity");if(column.name.compare(field.name,Qt::CaseInsensitive)==0)selected=column;if(declaration.mode!=Mode::Drop||column.name.compare(field.name,Qt::CaseInsensitive)!=0)preserved.append(column.name);}
    if(declaration.mode==Mode::Add&&selected)throw VbaRuntimeError(3191,"DAO: Duplicate field name");
    if(declaration.mode!=Mode::Add&&!selected)throw VbaRuntimeError(3265,"DAO: Field not found");
    if(declaration.mode==Mode::Alter){
        if((*selected->nativeAttributes&16)||field.counter)throw VbaRuntimeError(3251,"DAO: Counter type alteration requires the existing generator route");
        QMap<QString,VbaValue> changes;
        if(selected->sourceType!=field.type){if(field.required&&!*selected->required)throw VbaRuntimeError(3251,"DAO: Type and Required changes must be separate");changes.insert("datatype",VbaValue::integer(field.type));}
        else {if(field.type==10&&field.size!=selected->sourceSize)changes.insert("size",VbaValue::integer(field.size));if(field.required&&!*selected->required)changes.insert("required",VbaValue::logical(true));}
        // Missing NOT NULL doesn't authorize dropping an existing constraint.
        if(!changes.isEmpty())(void)updateNativeFieldPropertiesImpl(db,table,selected->name,changes);
        return;
    }
    if(QSet<QString>{"rowid","_rowid_","oid"}.contains(field.name.toCaseFolded())||field.name.startsWith("_la_",Qt::CaseInsensitive))throw VbaRuntimeError(3251,"DAO: Managed column name is reserved");
    const auto savepoint="la_sql_column_"+QUuid::createUuid().toString(QUuid::Id128);if(!proof.exec("SAVEPOINT "+savepoint))queryFailure(proof);bool completed=false;
    const auto rollback=qScopeGuard([&]{if(!completed){proof.exec("ROLLBACK TO "+savepoint);proof.exec("RELEASE "+savepoint);}});
    const auto digest=nativeTableValueDigest(db,table,preserved,{});
    if(declaration.mode==Mode::Drop)mutateExistingTableField(db,table,VbaValue::string(selected->name.toStdString()),true);
    else {
        if(field.required&&digest.first!=0)throw VbaRuntimeError(3251,"DAO: Populated ADD NOT NULL requires a verified backfill");
        auto builder=createExistingTableField(db,table,{VbaValue::string(field.name.toStdString()),VbaValue::integer(field.type),VbaValue::integer(field.size)});
        builder->assign("Required",VbaValue::logical(field.required));mutateExistingTableField(db,table,VbaValue::reference(builder),false);
        if(!proof.exec("SELECT count(*) FROM main."+quote(table)+" WHERE "+quote(field.name)+" IS NOT NULL")||!proof.next())queryFailure(proof);if(proof.value(0).toLongLong()!=0)throw VbaRuntimeError(3251,"DAO: SQL column append filled existing values unexpectedly");proof.finish();
    }
    if(nativeTableValueDigest(db,table,preserved,{})!=digest)throw VbaRuntimeError(3251,"DAO: SQL column mutation changed retained values or row identities");
    const auto after=readNativeIndexCatalog(db,table);if(after.size()!=indexes.size())throw VbaRuntimeError(3251,"DAO: SQL column mutation changed the index catalog");
    for(int at=0;at<after.size();++at)if(after[at].source!=indexes[at].source)throw VbaRuntimeError(3251,"DAO: SQL column mutation changed an index");
    if(!proof.exec("RELEASE "+savepoint))queryFailure(proof);completed=true;
}

std::optional<QString> executeManagedIndexDdl(QSqlDatabase db,const AccessQueryPlan& plan,const QMap<QString,QVariant>& bindings) {
    using Mode=AccessManagedIndexDeclaration::Mode;
    // Reparse the complete original SQL. A modified plan cannot redirect the
    // checked name or use the non-executable marker as raw SQL.
    const auto fresh=compileAccessQuery(plan.source);
    if(!fresh.managedIndex||fresh.managedIndex!=plan.managedIndex||plan.sql!=fresh.sql||plan.compiledSql!=fresh.compiledSql||plan.daoQueryType!=96||!plan.parameters.isEmpty()||!bindings.isEmpty())
        throw VbaRuntimeError(3251,"DAO: Managed index DDL plan changed; recompile it");
    const auto declaration=*fresh.managedIndex;
    checkReservedCounterSchemaAction(db);const auto workspace=workspaceState(db);
    QString table;for(const auto& name:nativeTableNames(db))if(name.compare(declaration.table,Qt::CaseInsensitive)==0){if(!table.isEmpty())throw VbaRuntimeError(3251,"DAO: Managed index table identity ambiguous");table=name;}
    if(table.isEmpty())throw VbaRuntimeError(3078,"DAO: Managed index target table unavailable");
    QSqlQuery proof(db);proof.prepare("SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE OR name COLLATE NOCASE IN ('_la_table_schema','_la_access_indexes')");proof.addBindValue(table);
    if(!proof.exec())queryFailure(proof);if(proof.next())throw VbaRuntimeError(3251,"DAO: Managed index DDL requires unshadowed table and metadata");proof.finish();
    const auto columns=readTableSchemaColumns(db,table);bool owned=!columns.isEmpty();for(const auto& column:columns)owned&=column.nativeAttributes.has_value()&&column.required.has_value();
    bool existingCatalog=false;
    if(!proof.exec("SELECT 1 FROM main.sqlite_schema WHERE type='table' AND name='_la_access_indexes' COLLATE NOCASE"))queryFailure(proof);
    const bool hasCatalog=proof.next();proof.finish();if(hasCatalog){proof.prepare("SELECT 1 FROM main._la_access_indexes WHERE table_name=? COLLATE NOCASE");proof.addBindValue(table);if(!proof.exec())queryFailure(proof);existingCatalog=proof.next();proof.finish();}
    if(!owned) {
        // Preserve the established ordinary direct-index behavior only when
        // this table has no owned/imported Access index catalog to damage.
        if(declaration.mode!=Mode::Ordinary||existingCatalog)throw VbaRuntimeError(3251,"DAO: Managed index DDL requires an owned native table");
        QStringList fields;for(int at=0;at<declaration.columns.size();++at)fields.append(quote(declaration.columns[at])+(declaration.descending[at]?" DESC":" ASC"));
        return QString("CREATE ")+(declaration.unique?"UNIQUE ":"")+"INDEX "+quote(declaration.index)+" ON "+quote(table)+" ("+fields.join(',')+")";
    }
    for(const auto& weak:workspace->nativeRecordsets)if(const auto cursor=weak.lock();cursor&&cursor->catalogUsesTable(table))
        throw VbaRuntimeError(3211,"DAO: Close the table Recordset before changing its indexes");
    const auto indexes=readNativeIndexCatalog(db,table);
    if(declaration.mode==Mode::Drop) {
        std::optional<AccessSourceIndex> selected;for(const auto& index:indexes)if(index.source.name.compare(declaration.index,Qt::CaseInsensitive)==0)selected=index.source;
        if(!selected)throw VbaRuntimeError(3265,"DAO: Index not found");
        if(selected->kind>1||(selected->flags&~(1|2|8)))throw VbaRuntimeError(3251,"DAO: SQL DROP INDEX requires a checked native index");
        mutateExistingTableIndex(db,table,VbaValue::string(selected->name.toStdString()),true);return {};
    }
    // Jet nullable unique-index duplicate semantics remain unverified. Only
    // claim the ordinary unique SQL route for structurally non-null fields;
    // DISALLOW NULL and PRIMARY install their constraints through DAO.
    if(declaration.unique&&declaration.mode==Mode::Ordinary) {
        QSet<QString> required;if(!proof.exec("PRAGMA main.table_info("+quote(table)+")"))queryFailure(proof);while(proof.next())if(proof.value(3).toBool())required.insert(proof.value(1).toString().toCaseFolded());proof.finish();
        for(const auto& column:declaration.columns)if(!required.contains(column.toCaseFolded()))throw VbaRuntimeError(3251,"DAO: SQL Unique index requires checked non-null keys or DISALLOW NULL");
    }
    auto index=createExistingTableIndex(db,table,declaration.index);
    index->assign("Unique",VbaValue::logical(declaration.unique||declaration.mode==Mode::Primary));
    index->assign("Primary",VbaValue::logical(declaration.mode==Mode::Primary));
    index->assign("Required",VbaValue::logical(declaration.mode==Mode::DisallowNull||declaration.mode==Mode::Primary));
    index->assign("IgnoreNulls",VbaValue::logical(declaration.mode==Mode::IgnoreNulls));
    for(int at=0;at<declaration.columns.size();++at){auto field=index->member("CreateField",{VbaValue::string(declaration.columns[at].toStdString())}).object;field->assign("Attributes",VbaValue::longInteger(declaration.descending[at]?1:0));index->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});}
    mutateExistingTableIndex(db,table,VbaValue::reference(index),false);return {};
}

class TableDefinitions final : public VbaObject {
public:
    std::string_view className() const override { return "TableDefs"; }
    bool isNativeType(std::string_view type) const override { return type.starts_with("dao.") && type.substr(4)==lower(className()); }
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        const auto key=lower(name);if(key=="item") return VbaArgumentSignature{{"Index"},1};if(key=="append") return VbaArgumentSignature{{"Object"},1};if(key=="delete") return VbaArgumentSignature{{"Name"},1};return {};
    }
    explicit TableDefinitions(QSqlDatabase db) : db_(std::move(db)),workspace_(workspaceState(db_)) {}
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        workspace_->check(); const auto names=nativeTableNames(db_); const auto key=lower(name);
        if (key=="count") {
            if (!args.empty()) throw VbaRuntimeError(450,"DAO: Count takes no arguments");
            return integerCount(names.size());
        }
        if (key=="refresh") {
            if(!args.empty()) throw VbaRuntimeError(450,"DAO: Refresh takes no arguments");
            for(auto it=definitions_.begin();it!=definitions_.end();) {
                const auto object=it.value().lock();
                if(!object || !object->valid()) it=definitions_.erase(it); else ++it;
            }
            return {};
        }
        if(key=="append") {
            if(args.size()!=1 || args[0].kind!=VbaValue::Kind::Object) throw VbaRuntimeError(450,"DAO: TableDefs.Append requires a detached TableDef");
            const auto table=std::dynamic_pointer_cast<DetachedTableDefinition>(args[0].object);if(!table) throw VbaRuntimeError(3219,"DAO: Detached TableDef required");table->append(db_);return {};
        }
        if(key=="delete") {
            if(args.size()!=1 || args[0].kind==VbaValue::Kind::Null) throw VbaRuntimeError(450,"DAO: TableDefs.Delete requires a table name");
            const auto requested=text(args[0].asText());QString canonical;for(const auto& candidate:names) if(candidate.compare(requested,Qt::CaseInsensitive)==0) {canonical=candidate;break;}
            if(canonical.isEmpty()) throw VbaRuntimeError(3265,"DAO: TableDef not found");executeAction(db_,compileAccessQuery("DROP TABLE "+schemaJetName(canonical)),{});return {};
        }
        if (key!="item") throw VbaRuntimeError(438,"DAO: TableDefs member unsupported");
        if (args.size()!=1) throw VbaRuntimeError(450,"DAO: TableDef name/index required");
        const auto& value=args[0]; QString target;
        if (value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Invalid Null TableDef index");
        if (value.kind==VbaValue::Kind::Number || value.kind==VbaValue::Kind::Currency || value.kind==VbaValue::Kind::Boolean || value.kind==VbaValue::Kind::Empty) {
            const auto index=sqlFieldValue(value,"INTEGER").toLongLong();
            if (index<0 || index>=names.size()) throw VbaRuntimeError(3265,"DAO: TableDef index not found");
            target=names[index];
        } else {
            const auto requested=text(value.asText());
            for (const auto& candidate:names) if (candidate.compare(requested,Qt::CaseInsensitive)==0) { target=candidate; break; }
            if (target.isEmpty()) throw VbaRuntimeError(3265,"DAO: TableDef not found");
        }
        auto& cached=definitions_[target.toCaseFolded()]; auto definition=cached.lock();
        if (!definition || !definition->valid()) { definition=std::make_shared<TableDefinition>(db_,target); cached=definition; }
        return VbaValue::reference(definition);
    }
    VbaValue item(std::string_view name) override { return member("Item",{VbaValue::string(std::string(name))}); }
    std::vector<VbaValue> enumerate() override {
        workspace_->check(); const auto names=nativeTableNames(db_); std::vector<VbaValue> result;
        for (const auto& name:names) result.push_back(member("Item",{VbaValue::string(name.toStdString())}));
        return result;
    }
private:
    QSqlDatabase db_; std::shared_ptr<WorkspaceState> workspace_;
    QMap<QString,std::weak_ptr<TableDefinition>> definitions_;
};
struct NativeRelationData {
    QString name,source,parent,child;
    quint32 attributes{};
    QVector<QPair<QString,QString>> columns; // primary Name, foreign ForeignName
    bool operator==(const NativeRelationData&) const = default;
};
bool checkedRelationKey(QSqlDatabase db,const QString& table,const QStringList& fields) {
    for(const auto& index:readNativeIndexCatalog(db,table)) if((index.source.flags&1) && index.source.columns==fields) return true;
    return false;
}
struct NativeRelationCatalog {
    QSqlDatabase db; std::shared_ptr<WorkspaceState> workspace;
    explicit NativeRelationCatalog(QSqlDatabase database) : db(std::move(database)),workspace(workspaceState(db)) {}
    quint64 version() const {
        workspace->check(); QSqlQuery query(db);
        if(!query.exec("PRAGMA main.schema_version") || !query.next()) queryFailure(query);
        return query.value(0).toULongLong();
    }
    QVector<NativeRelationData> read(const QString& independentlyEditedTable={}) const {
        workspace->check();
        QMap<QString,QString> tables;
        for(const auto& name:nativeTableNames(db)) {
            const auto key=name.toCaseFolded(); if(tables.contains(key)) throw VbaRuntimeError(3251,"DAO: Relation table names ambiguous"); tables.insert(key,name);
        }
        const auto table=[&](const QString& name) {
            if(name.isEmpty() || name.contains(QChar(0)) || !name.isValidUtf16() || !tables.contains(name.toCaseFolded())) throw VbaRuntimeError(3251,"DAO: Relation table is unavailable");
            return tables.value(name.toCaseFolded());
        };
        const auto field=[&](const QString& owner,const QString& name) {
            if(name.isEmpty() || name.contains(QChar(0)) || !name.isValidUtf16()) throw VbaRuntimeError(3251,"DAO: Relation field invalid");
            QSqlQuery query(db); if(!query.exec("PRAGMA main.table_info("+quote(owner)+")")) queryFailure(query);
            QString result; int matches=0;
            while(query.next()) if(query.value(1).toString().compare(name,Qt::CaseInsensitive)==0) { result=query.value(1).toString(); ++matches; }
            if(matches!=1) throw VbaRuntimeError(3251,"DAO: Relation field is unavailable or ambiguous");
            return result;
        };
        struct Key { QString parent,child,update,erase; QMap<int,QPair<QString,QString>> columns; };
        QVector<Key> actual;
        for(const auto& child:tables) {
            QSqlQuery query(db); if(!query.exec("PRAGMA main.foreign_key_list("+quote(child)+")")) queryFailure(query);
            QMap<int,Key> groups; int count=0;
            while(query.next()) {
                if(++count>1000000) throw VbaRuntimeError(3251,"DAO: Relation catalog bound exceeded");
                const int id=query.value(0).toInt(),ordinal=query.value(1).toInt(); auto& key=groups[id];
                const auto parent=table(query.value(2).toString()),update=query.value(5).toString(),erase=query.value(6).toString();
                if(!key.parent.isEmpty() && (key.parent!=parent || key.update!=update || key.erase!=erase)) throw VbaRuntimeError(3251,"DAO: Foreign key metadata inconsistent");
                if(ordinal<0 || key.columns.contains(ordinal)) throw VbaRuntimeError(3251,"DAO: Foreign key ordinal invalid");
                key.parent=parent; key.child=child; key.update=update; key.erase=erase;
                key.columns.insert(ordinal,{field(parent,query.value(4).toString()),field(child,query.value(3).toString())});
            }
            for(const auto& key:groups) actual.append(key);
        }
        QMap<QString,NativeRelationData> definitions;
        QSqlQuery query(db);
        if(!query.exec("SELECT type FROM main.sqlite_schema WHERE name='_la_access_relations'")) queryFailure(query);
        const bool stored=query.next();
        if(stored && (query.value(0).toString()!="table" || query.next())) throw VbaRuntimeError(3251,"DAO: Relation catalog shape invalid"); query.finish();
        if(stored) {
            const QStringList expected{"source_file","name","flags","ordinal","child_table","child_column","parent_table","parent_column"};
            if(!query.exec("PRAGMA main.table_info('_la_access_relations')")) queryFailure(query); int position=0;
            while(query.next()) { if(position>=expected.size() || query.value(1).toString()!=expected[position++]) throw VbaRuntimeError(3251,"DAO: Relation catalog shape invalid"); }
            if(position!=expected.size()) throw VbaRuntimeError(3251,"DAO: Relation catalog shape invalid"); query.finish();
            if(!query.exec("SELECT source_file,name,flags,ordinal,child_table,child_column,parent_table,parent_column FROM main._la_access_relations ORDER BY name,ordinal")) queryFailure(query);
            int rows=0; constexpr quint32 allowed=1u|2u|4u|256u|4096u|16777216u|33554432u;
            while(query.next()) {
                if(++rows>1000000) throw VbaRuntimeError(3251,"DAO: Relation catalog bound exceeded");
                const auto name=query.value(1).toString();
                if(name.isEmpty() || name.contains(QChar(0)) || !name.isValidUtf16()) throw VbaRuntimeError(3251,"DAO: Relation name invalid");
                bool flagOk=false,ordinalOk=false; const auto flags=query.value(2).toLongLong(&flagOk),ordinal=query.value(3).toLongLong(&ordinalOk);
                if(!flagOk || !ordinalOk || flags<0 || flags>std::numeric_limits<std::uint32_t>::max() || (static_cast<quint32>(flags)&~allowed)
                    || query.value(2).toDouble()!=static_cast<double>(flags) || query.value(3).toDouble()!=static_cast<double>(ordinal) || ordinal<0 || ordinal>=32767)
                    throw VbaRuntimeError(3251,"DAO: Relation flags/ordinal unsupported");
                const auto parent=table(query.value(6).toString()),child=table(query.value(4).toString()),source=query.value(0).toString();
                auto& item=definitions[name.toCaseFolded()];
                if(item.name.isEmpty()) { item.name=name; item.parent=parent; item.child=child; item.source=source; item.attributes=static_cast<quint32>(flags); }
                if(item.name!=name || item.parent!=parent || item.child!=child || item.source!=source || item.attributes!=static_cast<quint32>(flags) || ordinal!=item.columns.size())
                    throw VbaRuntimeError(3251,"DAO: Relation definitions are ambiguous or incomplete");
                const auto pair=qMakePair(field(parent,query.value(7).toString()),field(child,query.value(5).toString()));
                for(const auto& previous:item.columns) if(previous.first.compare(pair.first,Qt::CaseInsensitive)==0 || previous.second.compare(pair.second,Qt::CaseInsensitive)==0)
                    throw VbaRuntimeError(3251,"DAO: Relation fields duplicated");
                item.columns.append(pair);
            }
            if(query.lastError().isValid()) queryFailure(query);
        }
        QVector<NativeRelationData> result;
        for(const auto& item:definitions) {
            if(item.source=="DAO_NATIVE") {
                // Only revalidate Decimal mappings here. Existing non-Decimal
                // catalog reads retain their previous physical-key contract.
                const auto decimalColumns=[&](const QString& name){QSet<QString> result;QSqlQuery fields(db);if(!fields.exec("PRAGMA main.table_info("+quote(name)+")"))queryFailure(fields);while(fields.next())if(fields.value(2).toString().trimmed().compare("DECIMAL_EXACT",Qt::CaseInsensitive)==0)result.insert(fields.value(1).toString());if(fields.lastError().isValid())queryFailure(fields);return result;};
                const auto pd=decimalColumns(item.parent),cd=decimalColumns(item.child);
                for(const auto& pair:item.columns) if(pd.contains(pair.first)||cd.contains(pair.second)) {
                    const auto p=readTableSchemaColumns(db,item.parent),c=readTableSchemaColumns(db,item.child);
                    const auto parent=std::find_if(p.cbegin(),p.cend(),[&](const auto& f){return f.name==pair.first;});
                    const auto child=std::find_if(c.cbegin(),c.cend(),[&](const auto& f){return f.name==pair.second;});
                    if(parent==p.cend()||child==c.cend()) throw VbaRuntimeError(3251,"DAO: Native relation field metadata unavailable");
                    const auto a=nativeDecimalRelationShape(db,item.parent,*parent),b=nativeDecimalRelationShape(db,item.child,*child);
                    if(!a||!b||*a!=*b)throw VbaRuntimeError(3251,"DAO: Decimal relation requires matching owned exact precision/scale");
                }
            }
            if(item.source=="DAO_NATIVE" && (item.attributes&1)) {
                QStringList parentFields,childFields;for(const auto& pair:item.columns) {parentFields.append(pair.first);childFields.append(pair.second);}
                if(!checkedRelationKey(db,item.parent,parentFields) || !checkedRelationKey(db,item.child,childFields)) throw VbaRuntimeError(3251,"DAO: Native one-to-one relation lacks checked unique keys");
            }
            if(!(item.attributes&2)) {
                int found=-1;
                for(int i=0;i<actual.size();++i) {
                    const auto& key=actual[i]; QVector<QPair<QString,QString>> columns; int ordinal=0;
                    for(auto it=key.columns.cbegin();it!=key.columns.cend();++it) { if(it.key()!=ordinal++) throw VbaRuntimeError(3251,"DAO: Foreign key ordinal gap"); columns.append(it.value()); }
                    if(key.parent==item.parent && key.child==item.child && columns==item.columns
                        && key.update==((item.attributes&256) ? "CASCADE" : "NO ACTION") && key.erase==((item.attributes&4096) ? "CASCADE" : "NO ACTION")) { found=i; break; }
                }
                if(found<0) throw VbaRuntimeError(3251,"DAO: Declared relation does not match an enforced native key"); actual.removeAt(found);
            }
            result.append(item);
        }
        for(const auto& key:actual) if(independentlyEditedTable.isEmpty() || key.child.compare(independentlyEditedTable,Qt::CaseInsensitive)==0 || key.parent.compare(independentlyEditedTable,Qt::CaseInsensitive)==0) throw VbaRuntimeError(3251,"DAO: Native foreign keys without proven relation names are unsupported");
        return result;
    }
};
class NativeRelation final : public VbaObject, public std::enable_shared_from_this<NativeRelation> {
public:
    NativeRelation(std::shared_ptr<NativeRelationCatalog> catalog,NativeRelationData data,quint64 version,quint64 rollback)
        : catalog_(std::move(catalog)),data_(std::move(data)),version_(version),rollback_(rollback),generation_(catalog_->workspace->relationGenerations.value(data_.name.toCaseFolded())) {}
    std::string_view className() const override { return "Relation"; }
    bool isNativeType(std::string_view type) const override { return type=="dao.relation"; }
    bool matches(const NativeRelationData& data,quint64 version,quint64 rollback) const { return data_==data && version_==version && rollback_==rollback && generation_==catalog_->workspace->relationGenerations.value(data_.name.toCaseFolded()); }
    void check() const {
        if(catalog_->version()!=version_ || catalog_->workspace->rollbackRevision!=rollback_ || generation_!=catalog_->workspace->relationGenerations.value(data_.name.toCaseFolded())) throw VbaRuntimeError(3420,"DAO: Relation metadata invalidated");
        for(const auto& current:catalog_->read()) if(current.name.compare(data_.name,Qt::CaseInsensitive)==0) {
            if(current==data_) return; break;
        }
        throw VbaRuntimeError(3420,"DAO: Relation definition changed");
    }
    void publishGeneration(quint64 value) {generation_=value;}
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        if(lower(name)=="properties") return VbaArgumentSignature{{"Index"},0};
        if(lower(name)=="fields") return VbaArgumentSignature{{"Index"},0}; return {};
    }
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        check(); const auto key=lower(name);
        if(key=="properties") {
            static const CatalogProperties::Names names{{"Name",10},{"Attributes",4},{"Table",10},{"ForeignTable",10}};
            return CatalogProperties::get(shared_from_this(),properties_,names,args);
        }
        if(key=="fields") {
            if(args.size()>1) throw VbaRuntimeError(450,"DAO: Relation.Fields takes one index");
            auto fields=fields_.lock();
            if(!fields) {
                const auto self=shared_from_this();
                fields=std::make_shared<TableSchemaFields>([self] {
                    self->check(); QVector<TableSchemaColumn> columns;
                    for(const auto& pair:self->data_.columns) { TableSchemaColumn field; field.name=pair.first; field.foreignName=pair.second; columns.append(field); }
                    return columns;
                },false,SchemaFieldCatalogKind::Relation); fields_=fields;
            }
            return args.empty() || args[0].kind==VbaValue::Kind::Missing ? VbaValue::reference(fields) : fields->member("Item",args);
        }
        if(!args.empty()) throw VbaRuntimeError(450,"DAO: Relation property takes no arguments");
        if(key=="name") return VbaValue::string(data_.name.toStdString());
        if(key=="table") return VbaValue::string(data_.parent.toStdString());
        if(key=="foreigntable") return VbaValue::string(data_.child.toStdString());
        if(key=="attributes") return VbaValue::longInteger(static_cast<std::int32_t>(data_.attributes));
        throw VbaRuntimeError(3251,"DAO: Relation property unsupported");
    }
    void assignIndexedMember(std::string_view name,const std::vector<VbaValue>& args,const VbaValue& value) override {
        if(lower(name)!="properties" || args.size()!=1) throw VbaRuntimeError(438,"DAO: Unsupported indexed catalog assignment");
        member("Properties",args).object->assign("Value",value);
    }
    void assign(std::string_view,const VbaValue&) override { check(); throw VbaRuntimeError(383,"DAO: Imported relation metadata is read-only"); }
private:
    std::shared_ptr<NativeRelationCatalog> catalog_; NativeRelationData data_; quint64 version_{},rollback_{},generation_{};
    std::weak_ptr<VbaObject> fields_;
    std::weak_ptr<VbaObject> properties_;
};
struct DetachedRelationState {
    QSqlDatabase db;std::shared_ptr<WorkspaceState> workspace;QString name,parent,child;quint32 attributes{};std::shared_ptr<NativeRelation> attached;
    void check() const {workspace->check();if(attached) (void)attached->member("Name",{});}
    void mutableCheck() const {check();if(attached) throw VbaRuntimeError(383,"DAO: Attached relation is read-only");}
};
class DetachedRelationField final : public VbaObject,public std::enable_shared_from_this<DetachedRelationField> {
public:
    DetachedRelationField(std::shared_ptr<DetachedRelationState> owner,QString name):owner_(std::move(owner)),name_(std::move(name)) {}
    std::string_view className() const override {return "Field";}
    bool isNativeType(std::string_view type) const override {return type=="dao.field";}
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {if(lower(name)=="properties")return VbaArgumentSignature{{"Index"},0};return {};}
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        owner_->check();
        if(lower(name)=="properties")return nativeSchemaFieldCatalogProperties(shared_from_this(),properties_,SchemaFieldCatalogKind::Relation,args);
        if(owner_->attached) return owner_->attached->member("Fields",{VbaValue::string(name_.toStdString())}).object->member(name,args);
        if(!args.empty()) throw VbaRuntimeError(450,"DAO: Relation field property takes no arguments");
        const auto key=lower(name);if(key=="name") return VbaValue::string(name_.toStdString());if(key=="foreignname") return VbaValue::string(foreign_.toStdString());
        throw VbaRuntimeError(3251,"DAO: Relation field property unsupported");
    }
    void assign(std::string_view name,const VbaValue& raw) override {
        owner_->mutableCheck();const auto value=scalarVbaValue(raw);if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null relation field property");
        if(lower(name)=="name") {name_=text(value.asText());return;}if(lower(name)=="foreignname") {foreign_=text(value.asText());return;}
        throw VbaRuntimeError(3251,"DAO: Relation field assignment unsupported");
    }
    void assignIndexedMember(std::string_view name,const std::vector<VbaValue>& args,const VbaValue& value) override {
        if(lower(name)!="properties"||args.size()!=1)throw VbaRuntimeError(438,"DAO: Unsupported indexed Relation field property");
        member("Properties",args).object->assign("Value",value);
    }
    std::shared_ptr<DetachedRelationState> owner_;QString name_,foreign_;bool appended_{};
private:std::weak_ptr<VbaObject> properties_;
};
class DetachedRelationFields final : public VbaObject {
public:
    explicit DetachedRelationFields(std::shared_ptr<DetachedRelationState> owner):owner_(std::move(owner)) {}
    std::string_view className() const override {return "Fields";}
    bool isNativeType(std::string_view type) const override {return type=="dao.fields";}
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {const auto key=lower(name);if(key=="append") return VbaArgumentSignature{{"Object"},1};if(key=="item") return VbaArgumentSignature{{"Index"},1};return {};}
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        owner_->check();if(owner_->attached) return owner_->attached->member("Fields",{}).object->member(name,args);
        const auto key=lower(name);if(key=="count" && args.empty()) return integerCount(fields_.size());if(key=="refresh" && args.empty()) return {};
        if(key=="append") {
            if(args.size()!=1 || args[0].kind!=VbaValue::Kind::Object) throw VbaRuntimeError(450,"DAO: Relation field required");
            auto field=std::dynamic_pointer_cast<DetachedRelationField>(args[0].object);
            if(!field || field->owner_!=owner_ || field->appended_) throw VbaRuntimeError(3219,"DAO: Foreign/attached relation field");
            if(fields_.size()>=10) throw VbaRuntimeError(3251,"DAO: Relation field bound exceeded");
            for(const auto& existing:fields_) if(existing->name_.compare(field->name_,Qt::CaseInsensitive)==0 || existing->foreign_.compare(field->foreign_,Qt::CaseInsensitive)==0) throw VbaRuntimeError(3191,"DAO: Duplicate relation field");
            field->appended_=true;fields_.append(field);return {};
        }
        if(key!="item" || args.size()!=1) throw VbaRuntimeError(450,"DAO: Relation field name/index required");
        const auto value=scalarVbaValue(args[0]);if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null relation field index");
        if(value.kind==VbaValue::Kind::Text) {for(const auto& field:fields_) if(field->name_.compare(text(value.asText()),Qt::CaseInsensitive)==0) return VbaValue::reference(field);}
        else {const auto index=coerceVbaModuleValue(value,"long").number;if(index>=0 && index<fields_.size()) return VbaValue::reference(fields_[static_cast<int>(index)]);}
        throw VbaRuntimeError(3265,"DAO: Relation field not found");
    }
    VbaValue item(std::string_view name) override {return member("Item",{VbaValue::string(std::string(name))});}
    std::vector<VbaValue> enumerate() override {owner_->check();if(owner_->attached) return owner_->attached->member("Fields",{}).object->enumerate();std::vector<VbaValue> result;for(const auto& field:fields_) result.push_back(VbaValue::reference(field));return result;}
    std::shared_ptr<DetachedRelationState> owner_;QVector<std::shared_ptr<DetachedRelationField>> fields_;
};
class DetachedRelation final : public VbaObject,public std::enable_shared_from_this<DetachedRelation> {
public:
    DetachedRelation(QSqlDatabase db,QString name,QString parent,QString child,quint32 attributes):state_(std::make_shared<DetachedRelationState>()) {state_->db=db;state_->workspace=workspaceState(db);state_->name=std::move(name);state_->parent=std::move(parent);state_->child=std::move(child);state_->attributes=attributes;fields_=std::make_shared<DetachedRelationFields>(state_);}
    std::string_view className() const override {return "Relation";}
    bool isNativeType(std::string_view type) const override {return type=="dao.relation";}
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {const auto key=lower(name);if(key=="properties") return VbaArgumentSignature{{"Index"},0};if(key=="createfield") return VbaArgumentSignature{{"Name"},0};if(key=="fields") return VbaArgumentSignature{{"Index"},0};return {};}
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        state_->check();const auto key=lower(name);
        if(key=="properties") {
            static const CatalogProperties::Names names{{"Name",10},{"Attributes",4},{"Table",10},{"ForeignTable",10}};
            return CatalogProperties::get(shared_from_this(),properties_,names,args);
        }
        if(state_->attached) return state_->attached->member(name,args);
        if(key=="fields") return args.empty() ? VbaValue::reference(fields_) : fields_->member("Item",args);
        if(key=="createfield") {if(args.size()>1) throw VbaRuntimeError(450,"DAO: Relation.CreateField takes Name only");if(!args.empty() && args[0].kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null relation field name");return VbaValue::reference(std::make_shared<DetachedRelationField>(state_,args.empty() ? QString{} : text(args[0].asText())));}
        if(!args.empty()) throw VbaRuntimeError(450,"DAO: Relation property takes no arguments");
        if(key=="name") return VbaValue::string(state_->name.toStdString());if(key=="table") return VbaValue::string(state_->parent.toStdString());if(key=="foreigntable") return VbaValue::string(state_->child.toStdString());if(key=="attributes") return VbaValue::longInteger(static_cast<std::int32_t>(state_->attributes));
        throw VbaRuntimeError(3251,"DAO: Relation member unsupported");
    }
    void assign(std::string_view name,const VbaValue& raw) override {
        state_->mutableCheck();const auto value=scalarVbaValue(raw);if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null relation property");
        const auto key=lower(name);if(key=="name") {state_->name=text(value.asText());return;}if(key=="table") {state_->parent=text(value.asText());return;}if(key=="foreigntable") {state_->child=text(value.asText());return;}if(key=="attributes") {state_->attributes=static_cast<quint32>(static_cast<qint32>(coerceVbaModuleValue(value,"long").number));return;}
        throw VbaRuntimeError(3251,"DAO: Relation property assignment unsupported");
    }
    void assignIndexedMember(std::string_view name,const std::vector<VbaValue>& args,const VbaValue& value) override {
        if(lower(name)!="properties"||args.size()!=1)throw VbaRuntimeError(438,"DAO: Unsupported indexed Relation property");
        member("Properties",args).object->assign("Value",value);
    }
    std::shared_ptr<DetachedRelationState> state_;std::shared_ptr<DetachedRelationFields> fields_;
private:std::weak_ptr<VbaObject> properties_;
};
struct NativeFieldChange {std::optional<bool> required,allowZeroLength,validationStrictNull;std::optional<int> size,type;std::optional<QString> defaultValue,validationRule,validationText;std::optional<QPair<int,int>> decimalShape;};

QPair<qint64,QByteArray> nativeTableValueDigest(QSqlDatabase db,const QString& table,const QStringList& columns,const QSet<QString>& numericColumns={}) {
    QCryptographicHash hash(QCryptographicHash::Sha256);QSqlQuery query(db);QStringList projection{"rowid"};for(const auto& column:columns) projection.append(quote(column));
    if(!query.exec("SELECT "+projection.join(',')+" FROM main."+quote(table)+" ORDER BY rowid")) queryFailure(query);
    qint64 count=0;
    const auto add=[&](char kind,const QByteArray& bytes) {hash.addData(QByteArray(1,kind));hash.addData(QByteArray::number(bytes.size()));hash.addData(":");hash.addData(bytes);};
    while(query.next()) {
        if(++count>1000000) throw VbaRuntimeError(3251,"DAO: Relation migration row bound exceeded");
        for(int column=0;column<projection.size();++column) {
            const auto value=query.value(column);const auto type=value.metaType().id();
            if(value.isNull()) add('N',{});
            else if(column>0 && numericColumns.contains(columns[column-1].toCaseFolded())) {if(type!=QMetaType::Double && type!=QMetaType::Float && type!=QMetaType::Int && type!=QMetaType::LongLong && type!=QMetaType::Bool) throw VbaRuntimeError(3251,"DAO: Non-numeric storage in numeric type migration");add('Q',QByteArray::number(std::bit_cast<quint64>(value.toDouble()),16));}
            else if(type==QMetaType::Double || type==QMetaType::Float) add('R',QByteArray::number(std::bit_cast<quint64>(value.toDouble()),16));
            else if(type==QMetaType::QByteArray) add('B',value.toByteArray());
            else if(type==QMetaType::QString) add('T',value.toString().toUtf8());
            else if(type==QMetaType::Int || type==QMetaType::LongLong || type==QMetaType::Bool) add('I',QByteArray::number(value.toLongLong()));
            else throw VbaRuntimeError(3251,"DAO: Relation migration value encoding unproven");
        }
    }
    if(query.lastError().isValid()) queryFailure(query);return {count,hash.result()};
}
void checkNativeForeignKeys(QSqlDatabase db) {
    QSqlQuery query(db);if(!query.exec("PRAGMA main.foreign_key_check")) queryFailure(query);
    if(query.next()) throw VbaRuntimeError(3251,"DAO: Existing rows violate a foreign-key constraint");if(query.lastError().isValid()) queryFailure(query);
}
void rebuildNativeRelationTable(QSqlDatabase db,const QString& table,const QVector<NativeRelationData>& before,const QVector<NativeRelationData>& after,const QMap<QString,NativeFieldChange>& changes={},const std::optional<QVector<AccessSourceIndex>>& replacementIndexes={},const QString& counterDestination={},const QStringList& reorderedColumns={},const QString& appendedCounter={},const QString& copyDestination={},const std::optional<NativeRecordRule>& replacementRule={}) {
    refuseAceSnapshotMutation(db,table);
    if(!copyDestination.isEmpty() && (!before.isEmpty() || !after.isEmpty() || !changes.isEmpty() || replacementIndexes || !reorderedColumns.isEmpty() || !appendedCounter.isEmpty() || counterDestination!=copyDestination || replacementRule))
        throw VbaRuntimeError(3251,"DAO: Standalone table copy requires unchanged native schema");
    SqliteExecutionBudget budget(db,100000000,30000);
    checkNativeForeignKeys(db);
    const auto columns=readTableSchemaColumns(db,table);const auto indexes=readNativeIndexCatalog(db,table);
    const auto decimalShapes=checkedDecimalOperationShapes(db,table,columns);
    auto nextDecimalShapes=decimalShapes;auto nextDecimalColumns=columns;
    for(auto& column:nextDecimalColumns){
        const auto change=changes.value(column.name.toCaseFolded());
        if(column.sourceType==20||column.type=="DECIMAL_EXACT"){
            if(!decimalShapes.contains(column.name.toCaseFolded()))throw VbaRuntimeError(3251,"Decimal reconstruction requires exact source shape");
            if(change.type||change.size)throw VbaRuntimeError(3251,"Decimal datatype changes require a dedicated migration");
            if(change.decimalShape){
                const auto shape=*change.decimalShape;
                if(shape.first<1||shape.first>28||shape.second<0||shape.second>shape.first)
                    throw VbaRuntimeError(3251,"Invalid Decimal target precision/scale");
                column.decimalPrecision=shape.first;column.decimalScale=shape.second;nextDecimalShapes.insert(column.name.toCaseFolded(),shape);
            }
        }else if(change.decimalShape)throw VbaRuntimeError(3251,"Decimal shape change requires a Decimal source");
    }
    QSqlQuery query(db);query.prepare("SELECT sql FROM main.sqlite_schema WHERE type='table' AND name=?");query.addBindValue(table);
    if(!query.exec() || !query.next()) throw VbaRuntimeError(3251,"DAO: Relation table definition unavailable");const auto originalSql=query.value(0).toString();query.finish();
    if(originalSql.size()>1024*1024) throw VbaRuntimeError(3251,"DAO: Relation table definition bound exceeded");
    QJsonArray metadata;query.prepare("SELECT definition FROM main._la_table_schema WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);
    if(!query.exec() || !query.next()) throw VbaRuntimeError(3251,"DAO: Relation migration requires native declared field metadata");
    const auto document=QJsonDocument::fromJson(query.value(0).toByteArray());if(!document.isArray() || query.next()) throw VbaRuntimeError(3251,"DAO: Relation field metadata ambiguous");metadata=document.array();query.finish();
    if(metadata.size()!=columns.size()) throw VbaRuntimeError(3251,"DAO: Relation migration requires complete native metadata");
    QMap<QString,QJsonObject> declarations;for(const auto& value:metadata) {const auto object=value.toObject();if(object.value("source_origin").toString()!="DAO_NATIVE") throw VbaRuntimeError(3251,"DAO: Original/unknown field migration is not yet supported");declarations.insert(object.value("name").toString().toCaseFolded(),object);}
    QVector<AccessSourceIndex> following;for(const auto& index:indexes) following.append(index.source);if(replacementIndexes) following=*replacementIndexes;
    QSet<QString> required,nextRequired;
    for(const auto& index:indexes) if(index.source.kind==1 || (index.source.flags&8)) for(const auto& field:index.source.columns) required.insert(field.toCaseFolded());
    for(const auto& index:following) if(index.kind==1 || (index.flags&8)) for(const auto& field:index.columns) nextRequired.insert(field.toCaseFolded());
    QStringList definitions,modifiedDefinitions,names;QMap<QString,QString> originalDecimalDefinitions,modifiedDecimalDefinitions;QSet<QString> numericColumns;for(auto it=changes.cbegin();it!=changes.cend();++it) if(it.value().type) numericColumns.insert(it.key());
    auto owner=std::make_shared<DetachedTableState>();owner->db=db;owner->workspace=workspaceState(db);owner->name=table;
    for(const auto& column:columns) {
        if(column.name.compare("rowid",Qt::CaseInsensitive)==0 || column.name.compare("_rowid_",Qt::CaseInsensitive)==0 || column.name.compare("oid",Qt::CaseInsensitive)==0) throw VbaRuntimeError(3251,"DAO: Shadowed row identity migration unsupported");
        if(!declarations.contains(column.name.toCaseFolded()) || !column.nativeAttributes || !column.required) throw VbaRuntimeError(3251,"DAO: Native field properties incomplete for migration");
        DetachedField field(owner,column.name,column.sourceType,column.sourceSize);field.attributes_=*column.nativeAttributes;field.required_=*column.required;field.allowZeroLength_=column.allowZeroLength.value_or(true);field.canonicalDate_=column.canonicalDate.value_or(false);field.validationRule_=column.validationRule;field.validationText_=column.validationText;field.validationStrictNull_=column.validationStrictNull;field.dateDefaultSource_=column.dateDefaultSource;
        if(column.sourceType==20)field.designerDecimalShape_=decimalShapes.value(column.name.toCaseFolded());
        if(!(field.attributes_&16) && column.hasDefault) field.default_=nativeStoredFieldDefault(column);
        const auto definition=[&](const DetachedField& value,const QSet<QString>& mandatory,QMap<QString,QString>& replacements) {
            auto result=value.attributes_&16 ? schemaJetName(column.name)+" INT NOT NULL DEFAULT ("+accessCounterDefault(table,column.name)+")" : value.definition(true);
            if(value.type_==20&&value.designerDecimalShape_)result=nativeDecimalDdlPlaceholder(column.name,result,replacements);
            if(mandatory.contains(column.name.toCaseFolded()) && !value.required_ && !(value.attributes_&16)) result+=" NOT NULL";return result;
        };
        definitions.append(definition(field,required,originalDecimalDefinitions));
        if(changes.contains(column.name.toCaseFolded())) {const auto change=changes.value(column.name.toCaseFolded());if(change.type) field.type_=*change.type;if(change.required) field.required_=*change.required;if(change.allowZeroLength) field.allowZeroLength_=*change.allowZeroLength;if(change.size) field.size_=*change.size;if(change.defaultValue) field.default_=*change.defaultValue;if(change.validationRule) field.validationRule_=*change.validationRule;if(change.validationStrictNull)field.validationStrictNull_=*change.validationStrictNull;if(change.validationText) field.validationText_=*change.validationText;if(change.decimalShape)field.designerDecimalShape_=*change.decimalShape;}
        auto modified=definition(field,nextRequired,modifiedDecimalDefinitions);if((field.attributes_&16) && !counterDestination.isEmpty()) modified=schemaJetName(column.name)+" INT NOT NULL DEFAULT ("+accessCounterDefault(counterDestination,column.name)+")";modifiedDefinitions.append(modified);names.append(column.name);
    }
    if(!reorderedColumns.isEmpty()) {if(reorderedColumns.size()!=names.size()) throw VbaRuntimeError(3251,"DAO: Incomplete field reorder");QStringList ordered;QSet<QString> seen;for(const auto& name:reorderedColumns) {const int index=names.indexOf(name);if(index<0 || seen.contains(name.toCaseFolded())) throw VbaRuntimeError(3251,"DAO: Invalid field reorder");seen.insert(name.toCaseFolded());ordered.append(modifiedDefinitions[index]);}modifiedDefinitions=ordered;}
    if(!appendedCounter.isEmpty())
        modifiedDefinitions.append(schemaJetName(appendedCounter)+" INT NOT NULL DEFAULT ("+accessCounterDefault(table,appendedCounter)+")");
    const auto primaryClause=[](const AccessSourceIndex& index) {QStringList fields;for(int i=0;i<index.columns.size();++i) fields.append(schemaJetName(index.columns[i])+(index.descending[i] ? " DESC" : " ASC"));return "PRIMARY KEY ("+fields.join(',')+")";};
    for(const auto& index:indexes) if(index.source.kind==1) definitions.append(primaryClause(index.source));
    for(const auto& index:following) if(index.kind==1) modifiedDefinitions.append(primaryClause(index));
    const auto currentRule=readNativeRecordRule(db,table);const auto desiredRule=replacementRule.value_or(currentRule);
    auto beforeRuleColumns=recordRuleColumns(columns),afterRuleColumns=beforeRuleColumns;
    for(auto& column:afterRuleColumns)if(changes.contains(column.name.toCaseFolded()) && changes.value(column.name.toCaseFolded()).type)column.type=*changes.value(column.name.toCaseFolded()).type;
    const auto oldCheck=recordValidationClause(currentRule,beforeRuleColumns),newCheck=recordValidationClause(desiredRule,afterRuleColumns);
    if(!oldCheck.isEmpty())definitions.append(oldCheck);if(!newCheck.isEmpty())modifiedDefinitions.append(newCheck);
    const auto makeSql=[&](const QString& target,const QVector<NativeRelationData>& relations,const QStringList& columns,const QMap<QString,QString>& replacements) {
        auto parts=columns;
        for(const auto& relation:relations) if(relation.child.compare(table,Qt::CaseInsensitive)==0 && !(relation.attributes&2)) {
            if(relation.attributes&~(1u|256u|4096u)) throw VbaRuntimeError(3251,"DAO: Relation attributes require unsupported migration");
            QStringList parentFields,childFields;for(const auto& pair:relation.columns) {parentFields.append(schemaJetName(pair.first));childFields.append(schemaJetName(pair.second));}
            parts.append("FOREIGN KEY ("+childFields.join(',')+") REFERENCES "+schemaJetName(relation.parent)+" ("+parentFields.join(',')+") ON UPDATE "+((relation.attributes&256) ? "CASCADE" : "NO ACTION")+" ON DELETE "+((relation.attributes&4096) ? "CASCADE" : "NO ACTION"));
        }
        return compileNativeTableDdl(target,parts,replacements).sql;
    };
    if(!equivalentNativeSchemaSql(originalSql,makeSql(table,before,definitions,originalDecimalDefinitions))) throw VbaRuntimeError(3251,"DAO: Unknown/custom table constraints prevent safe reconstruction");
    QSet<QString> retainedIndexes;for(const auto& index:following) if(index.kind!=1) retainedIndexes.insert(table+"_"+index.name);
    QVector<QString> objects;query.prepare("SELECT name,type,sql FROM main.sqlite_schema WHERE tbl_name=? AND type IN ('index','trigger') AND sql IS NOT NULL ORDER BY type,name");query.addBindValue(table);
    if(!query.exec()) queryFailure(query);qint64 objectBytes=0;
    while(query.next()) {if(replacementIndexes && query.value(1).toString()=="index" && !retainedIndexes.contains(query.value(0).toString())) continue;const auto sql=query.value(2).toString();objectBytes+=sql.size();if(objects.size()>=4096 || objectBytes>4*1024*1024) throw VbaRuntimeError(3251,"DAO: Relation schema object bound exceeded");objects.append(sql);}query.finish();
    const auto original=nativeTableValueDigest(db,table,names,numericColumns);
    const auto temporary=copyDestination.isEmpty() ? "_la_relation_rebuild_"+QUuid::createUuid().toString(QUuid::Id128) : copyDestination;
    if(!query.exec(makeSql(temporary,after,modifiedDefinitions,modifiedDecimalDefinitions))) queryFailure(query);
    if(!nextDecimalShapes.isEmpty()&&checkedDecimalStorage(db,temporary,nextDecimalColumns)!=nextDecimalShapes)
        throw VbaRuntimeError(3251,"Decimal reconstructed storage shape changed");

    QStringList quoted{"rowid"};for(const auto& name:names) quoted.append(quote(name));
    const auto oldProjection=quoted.join(',');
    auto newProjection=oldProjection,copyProjection=oldProjection;
    if(!appendedCounter.isEmpty()) {
        newProjection+=","+quote(appendedCounter);
        // Backfill the new field in physical row order without consuming any
        // reservations or running the table's user insert triggers.
        copyProjection+=",row_number() OVER (ORDER BY rowid)";
    }
    if(!query.exec("INSERT INTO main."+quote(temporary)+" ("+newProjection+") SELECT "+copyProjection+" FROM main."+quote(table))) queryFailure(query);
    if(nativeTableValueDigest(db,temporary,names,numericColumns)!=original) throw VbaRuntimeError(3251,"DAO: Relation migration changed row identities or values");
    // The copy caller installs independently verified index and counter
    // metadata in its own savepoint. Never enter destructive rebuild code.
    if(!copyDestination.isEmpty()) return;
    if(!query.exec("DROP TABLE main."+quote(table)) || !query.exec("ALTER TABLE main."+quote(temporary)+" RENAME TO "+quote(table))) queryFailure(query);
    for(const auto& sql:objects) if(!query.exec(sql)) queryFailure(query);
    if(nativeTableValueDigest(db,table,names,numericColumns)!=original) throw VbaRuntimeError(3251,"DAO: Relation migration final value verification failed");
    if(!nextDecimalShapes.isEmpty()&&checkedDecimalStorage(db,table,nextDecimalColumns)!=nextDecimalShapes)
        throw VbaRuntimeError(3251,"Decimal final storage shape changed");

    if(!appendedCounter.isEmpty()) {
        createJetLongCounter(db,table,appendedCounter,static_cast<qint32>(original.first));
        protectAccessCounterUpdates(db,table,appendedCounter);
    } else if(counterDestination.isEmpty() && reorderedColumns.isEmpty()) {
        if(!replacementIndexes) (void)readNativeIndexCatalog(db,table);
        if(changes.isEmpty()) (void)readTableSchemaColumns(db,table);
    }
    checkNativeForeignKeys(db);
}

void setNativeRecordRule(QSqlDatabase db,const QString& table,const NativeRecordRule& rule) {
    const auto workspace=workspaceState(db);const auto columns=recordRuleColumns(readTableSchemaColumns(db,table));
    (void)recordValidationClause(rule,columns);const auto previous=readNativeRecordRule(db,table);if(previous==rule)return;
    checkReservedCounterSchemaAction(db);NativeSchemaSettings settings(db);settings.begin(false);
    QSqlQuery query(db);const auto savepoint="la_record_validation_"+QUuid::createUuid().toString(QUuid::Id128);
    if(!query.exec("SAVEPOINT "+savepoint))queryFailure(query);bool completed=false;
    const auto rollback=qScopeGuard([&]{if(!completed){query.exec("ROLLBACK TO "+savepoint);query.exec("RELEASE "+savepoint);}});
    if(!(readNativeRecordRule(db,table)==previous))throw VbaRuntimeError(3251,"DAO: Record validation changed before edit");
    auto catalog=std::make_shared<NativeRelationCatalog>(db);const auto relations=catalog->read(table);
    rebuildNativeRelationTable(db,table,relations,relations,{},{},{},{},{},{},rule);
    writeNativeRecordRule(db,table,rule);if(!(readNativeRecordRule(db,table)==rule))throw VbaRuntimeError(3251,"DAO: Record validation metadata verification failed");
    if(!query.exec("RELEASE "+savepoint))queryFailure(query);completed=true;
    if(!settings.restore())throw DaoStoredSchemaChange("DAO: Record validation stored; connection settings failed to restore, reopen the project");
}
void appendNativeCounter(QSqlDatabase db,const QString& table,const QString& column) {
    if(!generatedAccessColumns(db,table).isEmpty()) throw VbaRuntimeError(3090,"DAO: Table already has an AutoNumber field");
    const auto normalized=column.toCaseFolded();
    if(normalized=="rowid" || normalized=="_rowid_" || normalized=="oid")
        throw VbaRuntimeError(3251,"DAO: AutoNumber cannot shadow row identity");
    QSqlQuery query(db);
    query.prepare("SELECT 1 FROM temp.sqlite_schema WHERE type='trigger' AND tbl_name=? COLLATE NOCASE");
    query.addBindValue(table);
    if(!query.exec()) queryFailure(query);
    if(query.next()) throw VbaRuntimeError(3251,"DAO: Temporary triggers prevent safe AutoNumber reconstruction");
    query.finish();
    if(db.tables().contains("_la_counter32_steps",Qt::CaseInsensitive)) {
        query.prepare("SELECT 1 FROM main._la_counter32_steps WHERE table_name=? COLLATE NOCASE AND column_name=? COLLATE NOCASE");
        query.addBindValue(table);query.addBindValue(column);
        if(!query.exec()) queryFailure(query);
        if(query.next()) throw VbaRuntimeError(3251,"DAO: AutoNumber step catalog already contains this field");
    }
    const auto relations=NativeRelationCatalog(db).read(table);
    rebuildNativeRelationTable(db,table,relations,relations,{},{},{},{},column);
}

quint64 nativeSchemaVersion(QSqlDatabase db) {
    QSqlQuery query(db);if(!query.exec("PRAGMA main.schema_version") || !query.next()) queryFailure(query);return query.value(0).toULongLong();
}
TableSchemaReader currentNativeFieldReader(QSqlDatabase db,const QString& table) {
    const auto workspace=workspaceState(db);const auto version=nativeSchemaVersion(db),rollback=workspace->rollbackRevision,generation=workspace->tableGenerations.value(table.toCaseFolded());
    return [db,table,workspace,version,rollback,generation] {workspace->check();if(workspace->rollbackRevision!=rollback || workspace->tableGenerations.value(table.toCaseFolded())!=generation || nativeSchemaVersion(db)!=version) throw VbaRuntimeError(3420,"DAO: Edited field metadata invalidated");return readTableSchemaColumns(db,table);};
}
bool mutateNativeSchemaIndex(QSqlDatabase db,const QString& table,const VbaValue& value,bool erase) {
    const auto current=readNativeIndexCatalog(db,table);std::shared_ptr<DetachedIndex> builder;int removed=-1;
    if(erase) {
        if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null index name");const auto name=text(value.asText());
        for(int i=0;i<current.size();++i) if(current[i].source.name.compare(name,Qt::CaseInsensitive)==0 && (current[i].source.kind==1 || (current[i].source.flags&8))) removed=i;
        if(removed<0) return false;
    } else {
        if(value.kind!=VbaValue::Kind::Object || !(builder=std::dynamic_pointer_cast<DetachedIndex>(value.object)) || (builder->state_->data.kind!=1 && !(builder->state_->data.flags&8))) return false;
        if(builder->state_->table->workspace!=workspaceState(db) || !builder->state_->table->existing || builder->state_->table->name.compare(table,Qt::CaseInsensitive)!=0 || builder->state_->appended) throw VbaRuntimeError(3219,"DAO: Schema index builder belongs to a different or attached table");builder->state_->mutableCheck();
    }
    const auto workspace=workspaceState(db);checkReservedCounterSchemaAction(db);NativeSchemaSettings settings(db);settings.begin(false);
    QSqlQuery query(db);const auto savepoint="la_primary_mutation_"+QUuid::createUuid().toString(QUuid::Id128);
    if(!query.exec("SAVEPOINT "+savepoint)) queryFailure(query);bool completed=false;const auto rollback=qScopeGuard([&] {if(!completed) {query.exec("ROLLBACK TO "+savepoint);query.exec("RELEASE "+savepoint);}});
    const auto checked=readNativeIndexCatalog(db,table);if(checked!=current) throw VbaRuntimeError(3420,"DAO: Index catalog changed before schema index mutation");
    auto catalog=std::make_shared<NativeRelationCatalog>(db);const auto relations=catalog->read(table);
    if(erase) for(const auto& relation:relations) if(relation.parent==table || relation.child==table) throw VbaRuntimeError(3251,"DAO: Remove dependent relations before removing a constraint-bearing index");
    const auto columns=readTableSchemaColumns(db,table);QStringList names;for(const auto& column:columns) names.append(column.name);
    QVector<AccessSourceIndex> definitions;for(int i=0;i<current.size();++i) if(i!=removed) definitions.append(current[i].source);
    AccessSourceIndex added;
    if(builder) {
        added=builder->state_->data;
        if(added.name.isEmpty() || added.name.trimmed()!=added.name || added.name.size()>64 || added.name.contains(QChar(0)) || !added.name.isValidUtf16()) throw VbaRuntimeError(5,"DAO: Invalid schema index name");
        for(const auto& existing:definitions) {if(existing.name.compare(added.name,Qt::CaseInsensitive)==0) throw VbaRuntimeError(3191,"DAO: Duplicate index name");if(added.kind==1 && existing.kind==1) throw VbaRuntimeError(3283,"DAO: Table already has a primary key");}
        if(builder->fields_->fields_.isEmpty()) throw VbaRuntimeError(3264,"DAO: Schema index requires fields");
        if(builder->fields_->fields_.size()>10) throw VbaRuntimeError(3251,"DAO: Schema index field bound exceeded");QSet<QString> seen;added.columns.clear();added.descending.clear();
        for(const auto& field:builder->fields_->fields_) {
            QString canonical;int type=0;for(const auto& column:columns) if(column.name.compare(field->name_,Qt::CaseInsensitive)==0) {canonical=column.name;type=column.sourceType;break;}
            if(canonical.isEmpty()) throw VbaRuntimeError(3265,"DAO: Schema index field missing");if(type<=0 || type==11 || type==12 || type==15) throw VbaRuntimeError(3251,"DAO: Schema index field type unsupported");
            if(seen.contains(canonical.toCaseFolded())) throw VbaRuntimeError(3191,"DAO: Duplicate schema index field");seen.insert(canonical.toCaseFolded());added.columns.append(canonical);added.descending.append(field->descending_);
        }
        if(added.kind==1) added.flags|=1;validateIgnoreNullsShape(added);definitions.append(added);
    }
    query.prepare("SELECT definition FROM main._la_access_indexes WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);if(!query.exec() || !query.next()) throw VbaRuntimeError(3251,"DAO: Schema index metadata unavailable");const auto previous=query.value(0);if(query.next()) throw VbaRuntimeError(3251,"DAO: Schema index metadata ambiguous");query.finish();
    QJsonArray entries,columnNames;for(const auto& name:names) columnNames.append(name);
    for(const auto& index:definitions) {QJsonArray fields;for(int i=0;i<index.columns.size();++i) fields.append(QJsonObject{{"name",index.columns[i]},{"descending",index.descending[i]}});entries.append(QJsonObject{{"name",index.name},{"kind",index.kind},{"flags",index.flags},{"fields",fields}});}
    const auto encoded=QJsonDocument(QJsonObject{{"version",1},{"source_table",table},{"columns",columnNames},{"indexes",entries}}).toJson(QJsonDocument::Compact);(void)checkedAccessSourceIndexes(encoded,names);
    if(workspace->tableFieldRevisions.value(table.toCaseFolded())==std::numeric_limits<quint64>::max()) throw VbaRuntimeError(6,"DAO: Field schema revision overflow");
    rebuildNativeRelationTable(db,table,relations,relations,{},definitions);
    if(builder && added.kind!=1) {QStringList fields;for(int i=0;i<added.columns.size();++i) fields.append(quote(added.columns[i])+(added.descending[i] ? " DESC" : " ASC"));if(!query.exec(nativeSecondaryIndexSql(table,added))) queryFailure(query);}
    query.prepare("UPDATE main._la_access_indexes SET definition=? WHERE table_name=? COLLATE NOCASE AND definition=?");query.addBindValue(QString::fromUtf8(encoded));query.addBindValue(table);query.addBindValue(previous);if(!query.exec() || query.numRowsAffected()!=1) throw VbaRuntimeError(3251,"DAO: Schema index metadata changed during write");
    (void)readNativeIndexCatalog(db,table);(void)readTableSchemaColumns(db,table);(void)catalog->read(table);
    std::shared_ptr<TableDefinition> attached;std::shared_ptr<VbaObject> binding;if(builder) {attached=std::make_shared<TableDefinition>(db,table);binding=attached->member("Indexes",{VbaValue::string(added.name.toStdString())}).object;}
    if(!query.exec("RELEASE "+savepoint)) queryFailure(query);completed=true;++workspace->tableFieldRevisions[table.toCaseFolded()];
    if(builder) {builder->state_->data=added;builder->state_->appended=true;builder->state_->table->attached=std::move(attached);builder->state_->attachedIndex=std::move(binding);}
    if(!settings.restore()) throw DaoStoredSchemaChange("DAO: Schema index change stored; connection settings failed to restore, reopen the project");return true;
}

// Native secondary names identify physical indexes; a primary name is only
// a logical name for an unchanged verified SQLite primary constraint.
std::pair<NativeIndexReader,NativeIndexData> renameNativeIndex(QSqlDatabase db,const QString& table,const NativeIndexData& expected,const QString& renamed) {
    refuseAceSnapshotMutation(db,table);checkReservedCounterSchemaAction(db);
    const auto workspace=workspaceState(db);
    if(renamed.isEmpty()||renamed.trimmed()!=renamed||renamed.size()>64||renamed.contains(QChar(0))||!renamed.isValidUtf16())
        throw VbaRuntimeError(5,"DAO: Invalid index name");
    if(!nativeIndexNameWritable(expected.source))throw VbaRuntimeError(383,"DAO: Index name is read-only");
    const bool primary=expected.source.kind==1;
    if(!workspace->savepoints.isEmpty()||sqlite3_get_autocommit(workspace->connection)==0)
        throw VbaRuntimeError(3251,"DAO: Index rename requires transaction completion");
    const auto makeReader=[&]() -> NativeIndexReader {
        const auto version=nativeSchemaVersion(db),rollback=workspace->rollbackRevision,generation=workspace->tableGenerations.value(table.toCaseFolded());
        return [db,table,workspace,version,rollback,generation] {
            workspace->check();
            if(workspace->rollbackRevision!=rollback||workspace->tableGenerations.value(table.toCaseFolded())!=generation||nativeSchemaVersion(db)!=version)
                throw VbaRuntimeError(3420,"DAO: Renamed index metadata invalidated");
            return readNativeIndexCatalog(db,table);
        };
    };
    SqliteExecutionBudget budget(db,100000000,30000);
    QSqlQuery query(db);const auto savepoint="la_index_rename_"+QUuid::createUuid().toString(QUuid::Id128);
    if(!query.exec("SAVEPOINT "+savepoint))queryFailure(query);
    bool completed=false;const auto rollback=qScopeGuard([&] {if(!completed){query.exec("ROLLBACK TO "+savepoint);query.exec("RELEASE "+savepoint);}});
    query.prepare("SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE OR name='_la_table_schema' COLLATE NOCASE OR name='_la_access_indexes' COLLATE NOCASE");
    query.addBindValue(table);if(!query.exec())queryFailure(query);
    if(query.next())throw VbaRuntimeError(3251,"DAO: Index rename cannot use shadowed metadata");query.finish();
    const auto columns=readTableSchemaColumns(db,table);QStringList names;
    for(const auto& column:columns){
        if(!column.nativeAttributes||!column.required.has_value())throw VbaRuntimeError(383,"DAO: Original index names are read-only");
        if(column.name.compare("rowid",Qt::CaseInsensitive)==0)throw VbaRuntimeError(3251,"DAO: Index rename requires unshadowed row identity");
        names.append(column.name);
    }
    const auto current=readNativeIndexCatalog(db,table);int position=-1;
    for(int i=0;i<current.size();++i){
        if(current[i]==expected)position=i;
        else if(current[i].source.name.compare(renamed,Qt::CaseInsensitive)==0)throw VbaRuntimeError(3191,"DAO: Duplicate index name");
    }
    if(position<0)throw VbaRuntimeError(3420,"DAO: Index changed before rename");
    if(renamed==expected.source.name){auto reader=makeReader();if(!query.exec("RELEASE "+savepoint))queryFailure(query);completed=true;return {std::move(reader),expected};}
    if(renamed.compare(expected.source.name,Qt::CaseInsensitive)==0)throw VbaRuntimeError(3251,"DAO: Case-only index rename is unsupported");
    if(!primary){
        query.prepare("SELECT 1 FROM main.sqlite_schema WHERE name=? COLLATE NOCASE");query.addBindValue(table+"_"+renamed);
        if(!query.exec())queryFailure(query);if(query.next())throw VbaRuntimeError(3191,"DAO: Physical index name already exists");query.finish();
    }
    for(const auto* schema:{"main.sqlite_schema","temp.sqlite_schema"}){
        if(!query.exec(QString("SELECT type,tbl_name,sql FROM ")+schema+" WHERE type IN ('view','trigger') AND sql IS NOT NULL"))queryFailure(query);
        while(query.next()){
            if(nativeSchemaUsesIndexHints(query.value(2).toString()))throw VbaRuntimeError(3251,"DAO: Named-index SQL dependencies require explicit reconstruction");
            if(query.value(0).toString()=="trigger"&&query.value(1).toString().compare("_la_access_indexes",Qt::CaseInsensitive)==0)
                throw VbaRuntimeError(3251,"DAO: Index catalog mutation triggers are unsupported");
        }
        query.finish();
    }
    checkNativeForeignKeys(db);const auto digest=nativeTableValueDigest(db,table,names);
    auto root=QJsonDocument::fromJson(expected.definition).object();auto entries=root.value("indexes").toArray();
    if(entries.size()!=current.size()||entries[position].toObject().value("name").toString()!=expected.source.name)
        throw VbaRuntimeError(3420,"DAO: Index metadata changed before rename");
    auto entry=entries[position].toObject();entry.insert("name",renamed);entries[position]=entry;root.insert("indexes",entries);
    const auto encoded=QJsonDocument(root).toJson(QJsonDocument::Compact);auto definitions=checkedAccessSourceIndexes(encoded,names);
    auto wanted=current;for(int i=0;i<wanted.size();++i){wanted[i].definition=encoded;if(i==position)wanted[i].source.name=renamed;if(definitions[i]!=wanted[i].source)throw VbaRuntimeError(3251,"DAO: Index rename changed definition");}
    if(!primary){
        QStringList fields;for(int i=0;i<expected.source.columns.size();++i)fields.append(quote(expected.source.columns[i])+(expected.source.descending[i]?" DESC":" ASC"));
        if(!query.exec("DROP INDEX main."+quote(table+"_"+expected.source.name))||
           !query.exec(nativeSecondaryIndexSql(table,wanted[position].source)))queryFailure(query);
    }
    query.prepare("UPDATE main._la_access_indexes SET definition=? WHERE table_name=? COLLATE NOCASE AND CAST(definition AS TEXT)=?");
    query.addBindValue(QString::fromUtf8(encoded));query.addBindValue(table);query.addBindValue(QString::fromUtf8(expected.definition));
    if(!query.exec()||query.numRowsAffected()!=1)throw VbaRuntimeError(3251,"DAO: Index catalog changed during rename");query.finish();
    auto reader=makeReader();const auto after=reader();
    if(after!=wanted||nativeTableValueDigest(db,table,names)!=digest)throw VbaRuntimeError(3251,"DAO: Index rename verification failed");
    checkNativeForeignKeys(db);
    auto updated=after[position];if(!query.exec("RELEASE "+savepoint))queryFailure(query);completed=true;
    return {std::move(reader),std::move(updated)};
}

struct ImportedPhysicalTableCopy { QString targetSql,metadata; };
ImportedPhysicalTableCopy importedPhysicalTableCopy(QSqlDatabase db,const QString& table,const QString& destination,
        const QVector<TableSchemaColumn>& columns,const QVector<NativeIndexData>& indexes,const QString& metadata,
        const QString& renameFrom={},const QString& renameTo={});

bool suspendManagedQueryViewsForSchemaRename(QSqlDatabase db,QSqlQuery& query) {
    if(db.driver()->property("la_query_database").toString()==db.databaseName()) {
        // Generated Access query views are derived from saved SQL, not
        // physical authored SQLite views. An unrelated unresolved original
        // expression must not prevent renaming this independent table.
        // Refresh the existing ownership registry, remove only its TEMP
        // views inside the schema savepoint, then reconstruct them from the
        // unchanged saved SQL. Unknown/main views remain SQLite's concern.
        if(installAccessQueryViews(db)<0)throw VbaRuntimeError(3251,"DAO: Query views are busy");
        const auto managed=db.driver()->property("la_query_views").toStringList()+db.driver()->property("la_query_internal_views").toStringList();
        for(const auto& name:managed) {
            query.prepare("SELECT type FROM temp.sqlite_schema WHERE name=?");query.addBindValue(name);
            if(!query.exec()||!query.next()||query.value(0).toString()!="view"||query.next())throw VbaRuntimeError(3251,"DAO: Managed query view identity changed");
            query.finish();
            if(!query.exec("DROP VIEW temp."+quote(name)))queryFailure(query);
        }
        return true;
    }
    return false;
}

quint64 renameExistingNativeTable(QSqlDatabase db,const QString& table,const QString& renamed) {
    refuseAceSnapshotMutation(db,table);
    const auto workspace=workspaceState(db);workspace->check();
    if(renamed.isEmpty() || renamed.trimmed()!=renamed || renamed.size()>64 || renamed.contains(QChar(0)) || !renamed.isValidUtf16() || renamed.startsWith("_la_",Qt::CaseInsensitive) || renamed.startsWith("sqlite_",Qt::CaseInsensitive)) throw VbaRuntimeError(5,"DAO: Invalid table name");
    if(renamed==table) return workspace->tableGenerations.value(table.toCaseFolded());if(renamed.compare(table,Qt::CaseInsensitive)==0) throw VbaRuntimeError(3251,"DAO: Case-only table renaming requires separate reconstruction");
    checkReservedCounterSchemaAction(db);NativeSchemaSettings settings(db);settings.begin(false);
    QSqlQuery query(db);const auto savepoint="la_table_rename_"+QUuid::createUuid().toString(QUuid::Id128);if(!query.exec("SAVEPOINT "+savepoint)) queryFailure(query);bool completed=false;
    QVariantMap queryRegistry;for(const auto* property:WorkspaceState::queryViewProperties)queryRegistry.insert(property,db.driver()->property(property));
    const auto rollback=qScopeGuard([&] {if(!completed) {query.finish();query.exec("ROLLBACK TO "+savepoint);query.exec("RELEASE "+savepoint);for(const auto* property:WorkspaceState::queryViewProperties)db.driver()->setProperty(property,queryRegistry.value(property));}});
    query.prepare("SELECT 1 FROM main.sqlite_schema WHERE name=? COLLATE NOCASE");query.addBindValue(renamed);if(!query.exec()) queryFailure(query);if(query.next()) throw VbaRuntimeError(3010,"DAO: Table name already exists");query.finish();
    const auto columns=readTableSchemaColumns(db,table);
    const bool native=std::all_of(columns.cbegin(),columns.cend(),[](const auto& column){return column.nativeAttributes.has_value()&&column.required.has_value();});
    QStringList names;for(const auto& column:columns) {
        if(!native&&column.nativeAttributes)throw VbaRuntimeError(3251,"DAO: Mixed imported and native fields cannot be renamed as a table");
        names.append(column.name);
    }
    const auto indexes=readNativeIndexCatalog(db,table);auto catalog=std::make_shared<NativeRelationCatalog>(db);const auto relations=catalog->read(table);
    for(const auto& relation:relations) if((relation.parent==table || relation.child==table) && (!native||relation.source!="DAO_NATIVE")) throw VbaRuntimeError(3251,"DAO: Relationship-bearing imported table rename is not yet supported");
    QString importMetadata;QStringList importedCounters;QMap<QString,qint32> importedFrontiers,importedSteps;QMap<QString,qlonglong> importedLegacy;
    std::optional<ImportedPhysicalTableCopy> importProof;
    if(!native) {
        QSet<QString> declared;for(const auto& column:columns)if(column.generatorAttributes==17){importedCounters.append(column.name);declared.insert(column.name.toCaseFolded());}
        if(generatedAccessColumns(db,table)!=declared||jetLongAccessColumns(db,table)!=declared)throw VbaRuntimeError(3251,"DAO: Imported table rename requires proven managed Long generators");
        verifyNativeCopyCounterTriggers(db,table,importedCounters);
        for(const auto& column:importedCounters) {
            const auto state=currentAccessCounterReservation(db,{table,column,0,false,true});
            if(state.value<std::numeric_limits<qint32>::min()||state.value>std::numeric_limits<qint32>::max())throw VbaRuntimeError(3251,"DAO: Imported counter frontier invalid");
            importedFrontiers.insert(column,static_cast<qint32>(state.value));
        }
        if(db.tables().contains("_la_counter_sequences")) {
            query.prepare("SELECT column_name,value,typeof(value) FROM main._la_counter_sequences WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);
            if(!query.exec())queryFailure(query);
            while(query.next()) {
                const auto column=query.value(0).toString();const auto value=query.value(1).toLongLong();
                if(!importedCounters.contains(column)||importedLegacy.contains(column)||query.value(2).toString()!="integer"||value<0)throw VbaRuntimeError(3251,"DAO: Imported legacy counter witness invalid");
                importedLegacy.insert(column,value);
            }
            if(query.lastError().isValid())queryFailure(query);query.finish();
        }
        if(db.tables().contains("_la_counter32_steps")) {
            query.prepare("SELECT column_name,increment,typeof(increment) FROM main._la_counter32_steps WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);
            if(!query.exec())queryFailure(query);
            while(query.next()) {
                const auto column=query.value(0).toString();const auto value=query.value(1).toLongLong();
                if(!importedCounters.contains(column)||importedSteps.contains(column)||query.value(2).toString()!="integer"||value<1||value>std::numeric_limits<qint32>::max())throw VbaRuntimeError(3251,"DAO: Imported counter increment invalid");
                importedSteps.insert(column,static_cast<qint32>(value));
            }
            if(query.lastError().isValid())queryFailure(query);query.finish();
        }
        // Reject stale destination metadata even when its physical table is
        // absent; never inherit a prior logical table's field/index state.
        for(const auto* storage:{"_la_table_schema","_la_access_indexes","_la_counter32_sequences","_la_counter32_steps","_la_counter_sequences","_la_table_validation"})if(db.tables().contains(storage,Qt::CaseInsensitive)) {
            query.prepare("SELECT 1 FROM main."+quote(storage)+" WHERE table_name=? COLLATE NOCASE");query.addBindValue(renamed);
            if(!query.exec())queryFailure(query);if(query.next())throw VbaRuntimeError(3251,"DAO: Destination has orphaned table metadata");query.finish();
        }
        query.prepare("SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE");query.addBindValue(renamed);
        if(!query.exec())queryFailure(query);if(query.next())throw VbaRuntimeError(3010,"DAO: Destination is shadowed");query.finish();
        query.prepare("SELECT definition FROM main._la_table_schema WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);
        if(!query.exec()||!query.next())throw VbaRuntimeError(3251,"DAO: Imported table declarations unavailable");
        importMetadata=query.value(0).toString();if(query.next())throw VbaRuntimeError(3251,"DAO: Imported table declarations ambiguous");query.finish();
        importProof=importedPhysicalTableCopy(db,table,renamed,columns,indexes,importMetadata);
    }
    if(!query.exec("SELECT sql FROM main.sqlite_schema WHERE type IN ('view','trigger') AND sql IS NOT NULL")) queryFailure(query);
    while(query.next()) if(nativeSchemaUsesIndexHints(query.value(0).toString())) throw VbaRuntimeError(3251,"DAO: Named-index SQL dependencies require explicit reconstruction");query.finish();
    const auto oldKey=table.toCaseFolded(),newKey=renamed.toCaseFolded();auto& oldGeneration=workspace->tableGenerations[oldKey];auto& newGeneration=workspace->tableGenerations[newKey];if(oldGeneration==std::numeric_limits<quint64>::max() || newGeneration==std::numeric_limits<quint64>::max()) throw VbaRuntimeError(6,"DAO: Table generation overflow");
    const auto digest=nativeTableValueDigest(db,table,names);
    query.prepare("SELECT definition FROM main._la_access_indexes WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);if(!query.exec() || !query.next()) throw VbaRuntimeError(3251,"DAO: Rename index catalog unavailable");const auto previousIndexes=query.value(0);if(query.next()) throw VbaRuntimeError(3251,"DAO: Rename index catalog ambiguous");query.finish();
    auto indexMetadata=QJsonDocument::fromJson(previousIndexes.toByteArray()).object();indexMetadata.insert("source_table",renamed);const auto nextIndexes=QJsonDocument(indexMetadata).toJson(QJsonDocument::Compact);(void)checkedAccessSourceIndexes(nextIndexes,names);
    // Explicit column copying consumes no counters; only new defaults use the
    // destination name. Metadata are rebound before any generator is exposed.
    if(native)rebuildNativeRelationTable(db,table,relations,relations,{},{},renamed);
    const bool rebuildQueryViews=!native&&suspendManagedQueryViewsForSchemaRename(db,query);
    if(!importedCounters.isEmpty()) {
        // The proven destination DDL has new bound counter default literals.
        // Recreate only the physical table in a uniquely named scratch
        // table, explicitly inserting every row identity and field value.
        // No generator runs until the final table and catalog are rebound.
        const auto scratch="_la_import_rename_"+QUuid::createUuid().toString(QUuid::Id128);
        const auto prefix="CREATE TABLE "+quote(renamed);
        if(!importProof||!importProof->targetSql.startsWith(prefix+" ("))throw VbaRuntimeError(3251,"DAO: Imported counter rename DDL witness unavailable");
        if(!query.exec("CREATE TABLE "+quote(scratch)+importProof->targetSql.mid(prefix.size())))queryFailure(query);
        QStringList projection{"rowid"};for(const auto& name:names)projection.append(quote(name));const auto list=projection.join(',');
        {SqliteExecutionBudget budget(db,100000000,30000);
         if(!query.exec("INSERT INTO main."+quote(scratch)+" ("+list+") SELECT "+list+" FROM main."+quote(table)+" ORDER BY rowid"))queryFailure(query);}
        query.finish();
        if(nativeTableValueDigest(db,scratch,names)!=digest)throw VbaRuntimeError(3251,"DAO: Imported counter rename changed row identity");
        if(!query.exec("DROP TABLE main."+quote(table))||!query.exec("ALTER TABLE main."+quote(scratch)+" RENAME TO "+quote(table)))queryFailure(query);
        for(const auto& storage:QList<QPair<QString,qsizetype>>{{"_la_counter32_sequences",importedFrontiers.size()},{"_la_counter_sequences",importedLegacy.size()}})if(db.tables().contains(storage.first)) {
            query.prepare("DELETE FROM main."+quote(storage.first)+" WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);
            if(!query.exec()||query.numRowsAffected()!=storage.second)throw VbaRuntimeError(3251,"DAO: Counter frontier catalog changed during rename");query.finish();
        }
    }
    if(!query.exec("PRAGMA legacy_alter_table=OFF") || !query.exec("PRAGMA legacy_alter_table") || !query.next() || query.value(0).toInt()!=0) throw VbaRuntimeError(3251,"DAO: Table reference propagation unavailable");query.finish();
    if(!query.exec("ALTER TABLE main."+quote(table)+" RENAME TO "+quote(renamed))) queryFailure(query);
    for(const auto& item:indexes) if(item.source.kind!=1) {
        const auto& index=item.source;QStringList fields;for(int i=0;i<index.columns.size();++i) fields.append(quote(index.columns[i])+(index.descending[i] ? " DESC" : " ASC"));
        if((importedCounters.isEmpty()&&!query.exec("DROP INDEX main."+quote(table+"_"+index.name)))||!query.exec(nativeSecondaryIndexSql(renamed,index)))queryFailure(query);
    }
    for(const auto& storage:{QString("_la_table_schema"),QString("_la_counter32_sequences"),QString("_la_counter32_steps"),QString("_la_counter_sequences"),QString("_la_table_validation")}) if(db.tables().contains(storage)) {
        query.prepare("UPDATE main."+quote(storage)+" SET table_name=? WHERE table_name=? COLLATE NOCASE");query.addBindValue(renamed);query.addBindValue(table);if(!query.exec()) queryFailure(query);if(storage=="_la_table_schema" && query.numRowsAffected()!=1) throw VbaRuntimeError(3251,"DAO: Native table declaration changed during rename");
    }
    query.prepare("UPDATE main._la_access_indexes SET table_name=?,definition=? WHERE table_name=? COLLATE NOCASE AND definition=?");query.addBindValue(renamed);query.addBindValue(QString::fromUtf8(nextIndexes));query.addBindValue(table);query.addBindValue(previousIndexes);if(!query.exec() || query.numRowsAffected()!=1) throw VbaRuntimeError(3251,"DAO: Index metadata changed during rename");
    if(db.tables().contains("_la_access_relations")) for(const auto& side:{QString("parent"),QString("child")}) {query.prepare("UPDATE main._la_access_relations SET "+side+"_table=? WHERE "+side+"_table=? COLLATE NOCASE");query.addBindValue(renamed);query.addBindValue(table);if(!query.exec()) queryFailure(query);}
    for(auto it=importedLegacy.cbegin();it!=importedLegacy.cend();++it) {
        createAccessCounter(db,renamed,it.key());
        query.prepare("UPDATE main._la_counter_sequences SET value=? WHERE table_name=? AND column_name=?");query.addBindValue(it.value());query.addBindValue(renamed);query.addBindValue(it.key());
        if(!query.exec()||query.numRowsAffected()!=1)queryFailure(query);query.finish();
    }
    for(const auto& column:importedCounters){createJetLongCounter(db,renamed,column,importedFrontiers.value(column));protectAccessCounterUpdates(db,renamed,column);}
    renameDatasheetPageCatalog(db,"table",table,renamed);
    if(nativeTableValueDigest(db,renamed,names)!=digest) throw VbaRuntimeError(3251,"DAO: Rename changed stored values/row identities");
    const auto renamedColumns=readTableSchemaColumns(db,renamed);const auto renamedIndexes=readNativeIndexCatalog(db,renamed);
    if(!native) {
        (void)importedPhysicalTableCopy(db,renamed,table,renamedColumns,renamedIndexes,importMetadata);
        verifyNativeCopyCounterTriggers(db,renamed,importedCounters);
        for(const auto& column:importedCounters)if(currentAccessCounterReservation(db,{renamed,column,0,false,true}).value!=importedFrontiers.value(column))throw VbaRuntimeError(3251,"DAO: Counter frontier changed during rename");
        for(auto it=importedLegacy.cbegin();it!=importedLegacy.cend();++it)if(currentAccessCounterReservation(db,{renamed,it.key(),0,false,false}).value!=it.value())throw VbaRuntimeError(3251,"DAO: Legacy counter witness changed during rename");
        QMap<QString,qint32> renamedSteps;
        if(db.tables().contains("_la_counter32_steps")) {
            query.prepare("SELECT column_name,increment FROM main._la_counter32_steps WHERE table_name=?");query.addBindValue(renamed);
            if(!query.exec())queryFailure(query);while(query.next())renamedSteps.insert(query.value(0).toString(),query.value(1).toInt());if(query.lastError().isValid())queryFailure(query);query.finish();
        }
        if(renamedSteps!=importedSteps)throw VbaRuntimeError(3251,"DAO: Counter increments changed during rename");
        query.prepare("SELECT definition FROM main._la_table_schema WHERE table_name=?");query.addBindValue(renamed);
        if(!query.exec()||!query.next()||query.value(0).toString()!=importMetadata||query.next())throw VbaRuntimeError(3251,"DAO: Rename changed imported field declarations");query.finish();
    }
    (void)catalog->read(renamed);checkNativeForeignKeys(db);
    if(rebuildQueryViews&&installAccessQueryViews(db)<0)throw VbaRuntimeError(3251,"DAO: Query views could not be restored after table rename");
    if(!query.exec("RELEASE "+savepoint)) queryFailure(query);completed=true;++oldGeneration;++newGeneration;
    if(!settings.restore()) throw DaoStoredSchemaChange("DAO: Table rename stored; connection settings failed to restore, reopen the project");return newGeneration;
}

TableSchemaReader renameNativeField(QSqlDatabase db,const QString& table,const TableSchemaColumn& column,const QString& renamed) {
    refuseAceSnapshotMutation(db,table);
    const auto workspace=workspaceState(db);const auto columns=readTableSchemaColumns(db,table);
    const bool native=std::all_of(columns.cbegin(),columns.cend(),[](const auto& item){return item.nativeAttributes.has_value()&&item.required.has_value();});
    if(renamed.isEmpty() || renamed.trimmed()!=renamed || renamed.size()>64 || renamed.contains(QChar(0)) || !renamed.isValidUtf16()) throw VbaRuntimeError(5,"DAO: Invalid field name");
    for(const auto& item:columns) {
        if(!native&&item.nativeAttributes)throw VbaRuntimeError(3251,"DAO: Mixed imported and native field rename unsupported");
        if(item.name!=column.name && item.name.compare(renamed,Qt::CaseInsensitive)==0) throw VbaRuntimeError(3191,"DAO: Field name already exists");
        if(item.name.compare("rowid",Qt::CaseInsensitive)==0 || item.name.compare("_rowid_",Qt::CaseInsensitive)==0 || item.name.compare("oid",Qt::CaseInsensitive)==0) throw VbaRuntimeError(3251,"DAO: Shadowed row identity rename unsupported");
    }
    if(renamed.compare("rowid",Qt::CaseInsensitive)==0 || renamed.compare("_rowid_",Qt::CaseInsensitive)==0 || renamed.compare("oid",Qt::CaseInsensitive)==0) throw VbaRuntimeError(3251,"DAO: Rename cannot shadow row identity");
    if(renamed==column.name) return currentNativeFieldReader(db,table);
    auto recordRule=readNativeRecordRule(db,table);
    if(!recordRule.rule.isEmpty()) {QString renamedRule;(void)recordValidationClause(recordRule,recordRuleColumns(columns),&renamedRule,column.name,renamed);recordRule.rule=renamedRule;}
    checkReservedCounterSchemaAction(db);NativeSchemaSettings settings(db);settings.begin(false);
    QSqlQuery query(db);const auto savepoint="la_field_rename_"+QUuid::createUuid().toString(QUuid::Id128);
    if(!query.exec("SAVEPOINT "+savepoint)) queryFailure(query);bool completed=false;
    QVariantMap queryRegistry;for(const auto* property:WorkspaceState::queryViewProperties)queryRegistry.insert(property,db.driver()->property(property));
    const auto rollback=qScopeGuard([&] {if(!completed) {query.finish();query.exec("ROLLBACK TO "+savepoint);query.exec("RELEASE "+savepoint);for(const auto* property:WorkspaceState::queryViewProperties)db.driver()->setProperty(property,queryRegistry.value(property));}});
    auto catalog=std::make_shared<NativeRelationCatalog>(db);const auto relations=catalog->read(table);const auto indexesBefore=readNativeIndexCatalog(db,table);checkNativeForeignKeys(db);
    for(const auto& relation:relations) {
        if(!native&&(relation.parent==table||relation.child==table))throw VbaRuntimeError(3251,"DAO: Relationship-bearing imported field rename is not yet supported");
        for(const auto& pair:relation.columns)if(((relation.parent==table&&pair.first==column.name)||(relation.child==table&&pair.second==column.name))&&relation.source!="DAO_NATIVE")throw VbaRuntimeError(3251,"DAO: Original relation field names remain protected");
    }
    QStringList importedCounters;QMap<QString,qlonglong> counterFrontiers,legacyFrontiers;QMap<QString,qint32> counterSteps;
    const bool rebindCounter=!native&&column.generatorAttributes==17;
    std::optional<ImportedPhysicalTableCopy> counterRenameProof;
    const auto newCounterName=[&](const QString& name){return rebindCounter&&name==column.name?renamed:name;};
    if(!native) {
        if(!column.sourceDisplayProven)throw VbaRuntimeError(3251,"DAO: Imported field name is not proven");
        if(rebindCounter&&renamed.compare(column.name,Qt::CaseInsensitive)==0)throw VbaRuntimeError(3251,"DAO: Case-only imported counter name change is not yet supported");
        QSet<QString> declared;for(const auto& item:columns)if(item.generatorAttributes==17){importedCounters.append(item.name);declared.insert(item.name.toCaseFolded());}
        if(generatedAccessColumns(db,table)!=declared||jetLongAccessColumns(db,table)!=declared)throw VbaRuntimeError(3251,"DAO: Imported field rename requires proven Long generators");
        verifyNativeCopyCounterTriggers(db,table,importedCounters);
        for(const auto& name:importedCounters) {
            const auto value=currentAccessCounterReservation(db,{table,name,0,false,true}).value;
            if(value<std::numeric_limits<qint32>::min()||value>std::numeric_limits<qint32>::max())throw VbaRuntimeError(3251,"DAO: Imported counter frontier invalid");
            counterFrontiers.insert(name,value);
        }
        for(const auto& storage:QList<QPair<QString,QString>>{{"_la_counter_sequences","value"},{"_la_counter32_steps","increment"}})if(db.tables().contains(storage.first)) {
            query.prepare("SELECT column_name,"+storage.second+",typeof("+storage.second+") FROM main."+quote(storage.first)+" WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);
            if(!query.exec())queryFailure(query);
            QSet<QString> seen;
            while(query.next()) {
                const auto name=query.value(0).toString();const auto value=query.value(1).toLongLong();
                const bool legacy=storage.second=="value";
                if(!importedCounters.contains(name)||seen.contains(name)||query.value(2).toString()!="integer"||value<(legacy?0:1)||(!legacy&&value>std::numeric_limits<qint32>::max()))throw VbaRuntimeError(3251,"DAO: Imported counter witness invalid");
                seen.insert(name);if(legacy)legacyFrontiers.insert(name,value);else counterSteps.insert(name,static_cast<qint32>(value));
            }
            if(query.lastError().isValid())queryFailure(query);query.finish();
        }
    }
    QStringList previousNames,nextNames;for(const auto& item:columns) {previousNames.append(item.name);nextNames.append(item.name==column.name ? renamed : item.name);}
    const auto digest=nativeTableValueDigest(db,table,previousNames);
    struct Metadata {QString table;QVariant previous;QByteArray replacement;};QVector<Metadata> metadata;
    for(const auto& name:{QString("_la_table_schema"),QString("_la_access_indexes")}) {
        query.prepare("SELECT definition FROM main."+quote(name)+" WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);if(!query.exec() || !query.next()) throw VbaRuntimeError(3251,"DAO: Rename metadata unavailable");
        const auto previous=query.value(0);auto document=QJsonDocument::fromJson(previous.toByteArray());if(query.next()) throw VbaRuntimeError(3251,"DAO: Rename metadata ambiguous");query.finish();
        if(name=="_la_table_schema") {
            if(!document.isArray()) throw VbaRuntimeError(3251,"DAO: Rename field metadata invalid");
            if(!native){const auto proof=importedPhysicalTableCopy(db,table,table,columns,indexesBefore,previous.toString(),rebindCounter?column.name:QString{},rebindCounter?renamed:QString{});if(rebindCounter)counterRenameProof=proof;}
            auto fields=document.array();bool found=false;
            for(int i=0;i<fields.size();++i) {auto field=fields[i].toObject();if(native&&field.value("source_origin").toString()!="DAO_NATIVE")throw VbaRuntimeError(3251,"DAO: Original field names remain protected");if(field.value("name").toString()==column.name) {field.insert("name",renamed);fields[i]=field;found=true;}}
            if(!found) throw VbaRuntimeError(3251,"DAO: Rename field declaration missing");document=QJsonDocument(fields);
        } else {
            auto root=document.object();auto names=root.value("columns").toArray();for(int i=0;i<names.size();++i) if(names[i].toString()==column.name) names[i]=renamed;root.insert("columns",names);
            auto indexes=root.value("indexes").toArray();for(int i=0;i<indexes.size();++i) {auto index=indexes[i].toObject();auto fields=index.value("fields").toArray();for(int j=0;j<fields.size();++j) {auto field=fields[j].toObject();if(field.value("name").toString()==column.name) {field.insert("name",renamed);fields[j]=field;}}index.insert("fields",fields);indexes[i]=index;}root.insert("indexes",indexes);document=QJsonDocument(root);
            (void)checkedAccessSourceIndexes(document.toJson(QJsonDocument::Compact),nextNames);
        }
        metadata.append({name,previous,document.toJson(QJsonDocument::Compact)});
    }
    if(workspace->tableFieldRevisions.value(table.toCaseFolded())==std::numeric_limits<quint64>::max()) throw VbaRuntimeError(6,"DAO: Field schema revision overflow");
    const bool rebuildQueryViews=!native&&suspendManagedQueryViewsForSchemaRename(db,query);
    if(!query.exec("ALTER TABLE main."+quote(table)+" RENAME COLUMN "+quote(column.name)+" TO "+quote(renamed))) queryFailure(query);
    if(rebindCounter) {
        // SQLite propagates column identifiers but cannot rewrite the bound
        // string literal in the managed generator default. Reconstruct the
        // exact renamed physical schema under a scratch identity and copy
        // explicit rowids and values before rebinding allocator metadata.
        const auto scratch="_la_counter_field_rename_"+QUuid::createUuid().toString(QUuid::Id128);
        const auto prefix="CREATE TABLE "+quote(table);
        if(!counterRenameProof||!counterRenameProof->targetSql.startsWith(prefix+" ("))throw VbaRuntimeError(3251,"DAO: Imported counter field DDL witness unavailable");
        if(!query.exec("CREATE TABLE "+quote(scratch)+counterRenameProof->targetSql.mid(prefix.size())))queryFailure(query);
        QStringList projection{"rowid"};for(const auto& name:nextNames)projection.append(quote(name));const auto list=projection.join(',');
        {SqliteExecutionBudget budget(db,100000000,30000);
         if(!query.exec("INSERT INTO main."+quote(scratch)+" ("+list+") SELECT "+list+" FROM main."+quote(table)+" ORDER BY rowid"))queryFailure(query);}
        query.finish();
        if(nativeTableValueDigest(db,scratch,nextNames)!=digest)throw VbaRuntimeError(3251,"DAO: Counter field reconstruction changed stored values");
        if(!query.exec("DROP TABLE main."+quote(table))||!query.exec("ALTER TABLE main."+quote(scratch)+" RENAME TO "+quote(table)))queryFailure(query);
        for(const auto& item:indexesBefore)if(item.source.kind!=1) {
            auto index=item.source;for(auto& name:index.columns)if(name==column.name)name=renamed;
            if(!query.exec(nativeSecondaryIndexSql(table,index)))queryFailure(query);
        }
        for(const auto& storage:QList<QPair<QString,qsizetype>>{{"_la_counter32_sequences",counterFrontiers.size()},{"_la_counter_sequences",legacyFrontiers.size()}})if(db.tables().contains(storage.first)) {
            query.prepare("DELETE FROM main."+quote(storage.first)+" WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);
            if(!query.exec()||query.numRowsAffected()!=storage.second)throw VbaRuntimeError(3251,"DAO: Counter frontier catalog changed during field rename");query.finish();
        }
        if(db.tables().contains("_la_counter32_steps")) {
            query.prepare("UPDATE main._la_counter32_steps SET column_name=? WHERE table_name=? AND column_name=?");query.addBindValue(renamed);query.addBindValue(table);query.addBindValue(column.name);
            if(!query.exec()||query.numRowsAffected()!=(counterSteps.contains(column.name)?1:0))throw VbaRuntimeError(3251,"DAO: Counter increment catalog changed during field rename");query.finish();
        }
        for(auto it=legacyFrontiers.cbegin();it!=legacyFrontiers.cend();++it) {
            const auto name=newCounterName(it.key());createAccessCounter(db,table,name);
            query.prepare("UPDATE main._la_counter_sequences SET value=? WHERE table_name=? AND column_name=?");query.addBindValue(it.value());query.addBindValue(table);query.addBindValue(name);
            if(!query.exec()||query.numRowsAffected()!=1)queryFailure(query);query.finish();
        }
        for(auto it=counterFrontiers.cbegin();it!=counterFrontiers.cend();++it){const auto name=newCounterName(it.key());createJetLongCounter(db,table,name,static_cast<qint32>(it.value()));protectAccessCounterUpdates(db,table,name);}
    }
    writeNativeRecordRule(db,table,recordRule);
    for(const auto& item:metadata) {query.prepare("UPDATE main."+quote(item.table)+" SET definition=? WHERE table_name=? COLLATE NOCASE AND definition=?");query.addBindValue(item.replacement);query.addBindValue(table);query.addBindValue(item.previous);if(!query.exec() || query.numRowsAffected()!=1) throw VbaRuntimeError(3251,"DAO: Rename metadata changed during write");}
    if(db.tables().contains("_la_access_relations")) for(const auto& side:{QString("parent"),QString("child")}) {
        query.prepare("UPDATE main._la_access_relations SET "+side+"_column=? WHERE "+side+"_table=? COLLATE NOCASE AND "+side+"_column=? COLLATE NOCASE");query.addBindValue(renamed);query.addBindValue(table);query.addBindValue(column.name);if(!query.exec()) queryFailure(query);
    }
    if(nativeTableValueDigest(db,table,nextNames)!=digest) throw VbaRuntimeError(3251,"DAO: Rename changed stored values/row identity");
    if(!(readNativeRecordRule(db,table)==recordRule))throw VbaRuntimeError(3251,"DAO: Record rule rename verification failed");
    const auto newColumns=readTableSchemaColumns(db,table);const auto newIndexes=readNativeIndexCatalog(db,table);
    if(!native) {
        for(const auto& item:metadata)if(item.table=="_la_table_schema")(void)importedPhysicalTableCopy(db,table,table,newColumns,newIndexes,QString::fromUtf8(item.replacement));
        QStringList afterCounters;for(const auto& name:importedCounters)afterCounters.append(newCounterName(name));
        verifyNativeCopyCounterTriggers(db,table,afterCounters);
        for(auto it=counterFrontiers.cbegin();it!=counterFrontiers.cend();++it)if(currentAccessCounterReservation(db,{table,newCounterName(it.key()),0,false,true}).value!=it.value())throw VbaRuntimeError(3251,"DAO: Imported field rename changed counter frontier");
        for(auto it=legacyFrontiers.cbegin();it!=legacyFrontiers.cend();++it)if(currentAccessCounterReservation(db,{table,newCounterName(it.key()),0,false,false}).value!=it.value())throw VbaRuntimeError(3251,"DAO: Imported field rename changed legacy frontier");
        QMap<QString,qint32> afterSteps;
        if(db.tables().contains("_la_counter32_steps")) {
            query.prepare("SELECT column_name,increment FROM main._la_counter32_steps WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);
            if(!query.exec())queryFailure(query);while(query.next())afterSteps.insert(query.value(0).toString(),query.value(1).toInt());if(query.lastError().isValid())queryFailure(query);query.finish();
        }
        QMap<QString,qint32> expectedSteps;for(auto it=counterSteps.cbegin();it!=counterSteps.cend();++it)expectedSteps.insert(newCounterName(it.key()),it.value());
        if(afterSteps!=expectedSteps)throw VbaRuntimeError(3251,"DAO: Imported field rename changed counter increments");
    }
    (void)catalog->read(table);checkNativeForeignKeys(db);
    if(rebuildQueryViews&&installAccessQueryViews(db)<0)throw VbaRuntimeError(3251,"DAO: Query views could not be restored after field rename");
    auto reader=currentNativeFieldReader(db,table);(void)reader();
    if(!query.exec("RELEASE "+savepoint)) queryFailure(query);completed=true;++workspace->tableFieldRevisions[table.toCaseFolded()];
    if(!settings.restore()) throw DaoStoredSchemaChange("DAO: Field rename stored; connection settings failed to restore, reopen the project");return reader;
}

TableSchemaReader reorderNativeField(QSqlDatabase db,const QString& table,const QString& field,int destination) {
    const auto workspace=workspaceState(db);const auto columns=readTableSchemaColumns(db,table);QStringList names;int source=-1;
    for(const auto& column:columns) {if(column.name.compare(field,Qt::CaseInsensitive)==0) source=names.size();names.append(column.name);}
    if(source<0) throw VbaRuntimeError(3265,"DAO: Field unavailable");
    if(destination<0 || destination>=names.size()) throw VbaRuntimeError(3251,"DAO: Native OrdinalPosition requires an existing zero-based field position");
    if(source==destination) return currentNativeFieldReader(db,table);
    const auto version=nativeSchemaVersion(db),generation=workspace->tableGenerations.value(table.toCaseFolded());
    auto& revision=workspace->tableFieldRevisions[table.toCaseFolded()];if(revision==std::numeric_limits<quint64>::max()) throw VbaRuntimeError(6,"DAO: Field revision overflow");
    const auto moved=names.takeAt(source);names.insert(destination,moved);
    checkReservedCounterSchemaAction(db);NativeSchemaSettings settings(db);settings.begin(false);
    QSqlQuery query(db);const auto savepoint="la_field_order_"+QUuid::createUuid().toString(QUuid::Id128);
    if(!query.exec("SAVEPOINT "+savepoint)) queryFailure(query);bool completed=false;const auto rollback=qScopeGuard([&] {if(!completed) {query.exec("ROLLBACK TO "+savepoint);query.exec("RELEASE "+savepoint);}});
    if(version!=nativeSchemaVersion(db) || generation!=workspace->tableGenerations.value(table.toCaseFolded())) throw VbaRuntimeError(3420,"DAO: Field schema changed before reorder");
    auto catalog=std::make_shared<NativeRelationCatalog>(db);const auto relations=catalog->read(table);(void)readNativeIndexCatalog(db,table);
    query.prepare("SELECT definition FROM main._la_table_schema WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);if(!query.exec() || !query.next()) throw VbaRuntimeError(3251,"DAO: Native field metadata unavailable");const auto previousFields=query.value(0);if(query.next()) throw VbaRuntimeError(3251,"DAO: Native field metadata ambiguous");query.finish();
    const auto metadata=QJsonDocument::fromJson(previousFields.toByteArray()).array();QJsonArray ordered,columnNames;for(const auto& name:names) {bool found=false;for(const auto& item:metadata) if(item.toObject().value("name").toString()==name) {if(found) throw VbaRuntimeError(3251,"DAO: Duplicate field declaration");ordered.append(item);found=true;}if(!found) throw VbaRuntimeError(3251,"DAO: Missing field declaration");columnNames.append(name);}
    query.prepare("SELECT definition FROM main._la_access_indexes WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);if(!query.exec() || !query.next()) throw VbaRuntimeError(3251,"DAO: Native index metadata unavailable");const auto previousIndexes=query.value(0);if(query.next()) throw VbaRuntimeError(3251,"DAO: Native index metadata ambiguous");query.finish();
    auto indexMetadata=QJsonDocument::fromJson(previousIndexes.toByteArray()).object();indexMetadata.insert("columns",columnNames);const auto encodedIndexes=QJsonDocument(indexMetadata).toJson(QJsonDocument::Compact);(void)checkedAccessSourceIndexes(encodedIndexes,names);
    rebuildNativeRelationTable(db,table,relations,relations,{}, {}, {},names);
    query.prepare("UPDATE main._la_table_schema SET definition=? WHERE table_name=? COLLATE NOCASE AND definition=?");query.addBindValue(QJsonDocument(ordered).toJson(QJsonDocument::Compact));query.addBindValue(table);query.addBindValue(previousFields);if(!query.exec() || query.numRowsAffected()!=1) throw VbaRuntimeError(3251,"DAO: Field metadata changed during reorder");
    query.prepare("UPDATE main._la_access_indexes SET definition=? WHERE table_name=? COLLATE NOCASE AND definition=?");query.addBindValue(QString::fromUtf8(encodedIndexes));query.addBindValue(table);query.addBindValue(previousIndexes);if(!query.exec() || query.numRowsAffected()!=1) throw VbaRuntimeError(3251,"DAO: Index metadata changed during reorder");
    (void)readTableSchemaColumns(db,table);(void)readNativeIndexCatalog(db,table);(void)catalog->read(table);checkNativeForeignKeys(db);auto reader=currentNativeFieldReader(db,table);(void)reader();
    if(!query.exec("RELEASE "+savepoint)) queryFailure(query);completed=true;++revision;
    if(!settings.restore()) throw DaoStoredSchemaChange("DAO: Field order stored; connection settings failed to restore, reopen the project");return reader;
}

TableSchemaReader updateNativeFieldDisplayProperties(QSqlDatabase db,const QString& table,const QString& field,const QMap<QString,VbaValue>& properties) {
    const auto workspace=workspaceState(db);workspace->check();if(!connectionUpdatable(db)) throw VbaRuntimeError(3027,"DAO: Database is read-only");const auto version=nativeSchemaVersion(db),generation=workspace->tableGenerations.value(table.toCaseFolded());QMap<QString,std::optional<QString>> values;std::optional<int> decimalPlaces;
    for(auto it=properties.cbegin();it!=properties.cend();++it) {if(it.key()=="decimalplaces") {decimalPlaces=checkedNativeDecimalPlaces(it.value());continue;}if(it.key()!="caption" && it.key()!="description" && it.key()!="format" && it.key()!="inputmask") throw VbaRuntimeError(3251,"DAO: Display property change must be separate");if(it.value().kind==VbaValue::Kind::Null) values.insert(it.key(),{});else if(it.key()=="inputmask")values.insert(it.key(),nativeTextPropertyValue(it.key(),it.value()));else {if(it.value().kind!=VbaValue::Kind::Text) throw VbaRuntimeError(13,"DAO: Field display property requires text");const auto text=QString::fromStdString(it.value().text);if(text.size()>255 || text.contains(QChar(0)) || !text.isValidUtf16() || (it.key()=="caption" && (text.contains('\n') || text.contains('\r')))) throw VbaRuntimeError(3251,"DAO: Field caption/description exceeds supported text limits");values.insert(it.key(),text);}}
    QSqlQuery query(db);const auto savepoint="la_field_display_"+QUuid::createUuid().toString(QUuid::Id128);if(!query.exec("SAVEPOINT "+savepoint)) queryFailure(query);bool complete=false;const auto rollback=qScopeGuard([&] {if(!complete) {query.exec("ROLLBACK TO "+savepoint);query.exec("RELEASE "+savepoint);}});
    if(version!=nativeSchemaVersion(db) || generation!=workspace->tableGenerations.value(table.toCaseFolded())) throw VbaRuntimeError(3420,"DAO: Field changed before display property update");query.prepare("SELECT definition FROM main._la_table_schema WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);if(!query.exec() || !query.next()) throw VbaRuntimeError(3251,"DAO: Native field metadata unavailable");const auto previous=query.value(0);if(query.next()) throw VbaRuntimeError(3251,"DAO: Ambiguous native metadata");query.finish();auto metadata=QJsonDocument::fromJson(previous.toByteArray()).array();bool found=false;
    for(int index=0;index<metadata.size();++index) {auto object=metadata[index].toObject();if(object.value("name").toString()==field) {if(found || object.value("source_origin").toString()!="DAO_NATIVE") throw VbaRuntimeError(3251,"DAO: Display property requires an own native field");if(decimalPlaces) {if(*decimalPlaces==255)object.remove("native_decimal_places");else object.insert("native_decimal_places",*decimalPlaces);}for(auto it=values.cbegin();it!=values.cend();++it) {if(it.value()) {if(!object.contains("native_"+it.key())) object.insert("native_"+it.key()+"_id",QUuid::createUuid().toString(QUuid::WithoutBraces));object.insert("native_"+it.key(),*it.value());}else {object.remove("native_"+it.key());object.remove("native_"+it.key()+"_id");}}metadata[index]=object;found=true;}}
    if(!found) throw VbaRuntimeError(3420,"DAO: Field display metadata missing");query.prepare("UPDATE main._la_table_schema SET definition=? WHERE table_name=? COLLATE NOCASE AND definition=?");query.addBindValue(QJsonDocument(metadata).toJson(QJsonDocument::Compact));query.addBindValue(table);query.addBindValue(previous);if(!query.exec() || query.numRowsAffected()!=1) throw VbaRuntimeError(3251,"DAO: Field metadata changed during display update");auto reader=currentNativeFieldReader(db,table);(void)reader();if(!query.exec("RELEASE "+savepoint)) queryFailure(query);complete=true;return reader;
}

TableSchemaReader updateNativeFieldPropertiesImpl(QSqlDatabase db,const QString& requestedTable,const QString& requestedField,const QMap<QString,VbaValue>& properties) {
    const auto workspace=workspaceState(db);QString table;
    for(const auto& name:nativeTableNames(db)) if(name.compare(requestedTable,Qt::CaseInsensitive)==0) {table=name;break;}
    if(table.isEmpty()) throw VbaRuntimeError(3265,"DAO: Field table unavailable");
    const auto version=nativeSchemaVersion(db),generation=workspace->tableGenerations.value(table.toCaseFolded());
    QMap<QString,VbaValue> evaluated;
    for(auto it=properties.cbegin();it!=properties.cend();++it) {const auto key=it.key().toCaseFolded();if(key!="required" && key!="defaultvalue" && key!="size" && key!="name" && key!="allowzerolength" && key!="validationrule" && key!="validationtext" && key!="ordinalposition" && key!="datatype" && key!="caption" && key!="description" && key!="format" && key!="decimalplaces" && key!="inputmask") throw VbaRuntimeError(383,"DAO: Field property is read-only");if(evaluated.contains(key)) throw VbaRuntimeError(450,"DAO: Duplicate field property");evaluated.insert(key,scalarVbaValue(it.value()));}
    workspace->check();if(version!=nativeSchemaVersion(db) || generation!=workspace->tableGenerations.value(table.toCaseFolded())) throw VbaRuntimeError(3420,"DAO: Field identity changed while evaluating properties");
    const auto columns=readTableSchemaColumns(db,table);std::optional<TableSchemaColumn> selected;
    for(const auto& column:columns) if(column.name.compare(requestedField,Qt::CaseInsensitive)==0) {selected=column;break;}
    if(!selected) throw VbaRuntimeError(3265,"DAO: Field not found");
    const auto& column=*selected;
    if(!column.nativeAttributes&&column.sourceDisplayProven&&column.sourceType>0&&evaluated.contains("name")) {
        if(evaluated.size()!=1)throw VbaRuntimeError(3251,"DAO: Rename must be a separate field operation");
        if(evaluated.value("name").kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"DAO: Null field name");
        return renameNativeField(db,table,column,text(evaluated.value("name").asText()));
    }
    if(!column.nativeAttributes || !column.required || column.sourceType<=0) throw VbaRuntimeError(3251,"DAO: Only explicitly declared native field properties can be changed");
    if(evaluated.contains("decimalplaces")&&!nativeNumericPresentationAllowed(column.sourceType,*column.nativeAttributes))throw VbaRuntimeError(383,"DAO: Numeric native field required for DecimalPlaces");
    if(evaluated.contains("inputmask")&&!canonicalNativeDateColumn(db,table,column))throw VbaRuntimeError(3251,"DAO: Native InputMask requires a canonical DateTime field");
    if(evaluated.contains("datatype")&&column.nativeInputMask&&coerceVbaModuleValue(evaluated.value("datatype"),"integer").asNumber()!=8)
        throw VbaRuntimeError(3251,"DAO: Remove InputMask before changing the DateTime field type");
    if(evaluated.contains("caption") || evaluated.contains("description") || evaluated.contains("format") || evaluated.contains("decimalplaces") || evaluated.contains("inputmask")) return updateNativeFieldDisplayProperties(db,table,column.name,evaluated);
    if(evaluated.contains("ordinalposition")) {if(evaluated.size()!=1) throw VbaRuntimeError(3251,"DAO: OrdinalPosition must be a separate field operation");const auto value=coerceVbaModuleValue(evaluated.value("ordinalposition"),"long");return reorderNativeField(db,table,column.name,static_cast<int>(value.asNumber()));}
    if(*column.nativeAttributes&16) throw VbaRuntimeError(3251,"DAO: Counter property alteration requires dedicated migration");
    if(evaluated.contains("name")) {if(evaluated.size()!=1) throw VbaRuntimeError(3251,"DAO: Rename must be a separate field operation");if(evaluated.value("name").kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null field name");return renameNativeField(db,table,column,text(evaluated.value("name").asText()));}
    auto owner=std::make_shared<DetachedTableState>();owner->db=db;owner->workspace=workspace;owner->name=table;
    DetachedField field(owner,column.name,column.sourceType,column.sourceSize);field.attributes_=*column.nativeAttributes;field.required_=*column.required;field.allowZeroLength_=column.allowZeroLength.value_or(true);field.canonicalDate_=column.canonicalDate.value_or(false);field.validationRule_=column.validationRule;field.validationText_=column.validationText;field.validationStrictNull_=column.validationStrictNull;field.dateDefaultSource_=column.dateDefaultSource;field.scalarDefaultSource_=column.scalarDefaultSource;
    if(column.sourceType==20){
        const auto shapes=checkedDecimalOperationShapes(db,table,columns);
        if(!shapes.contains(column.name.toCaseFolded()))throw VbaRuntimeError(3251,"Decimal field property requires proven shape");
        for(auto it=evaluated.cbegin();it!=evaluated.cend();++it)if(it.key()!="required"&&it.key()!="defaultvalue"&&it.key()!="validationrule"&&it.key()!="validationtext")
            throw VbaRuntimeError(3251,"Decimal supports exact default, Required and validation changes only");
        field.designerDecimalShape_=shapes.value(column.name.toCaseFolded());
    }
    const QMap<int,QString> numericTypes{{1,"BOOLEAN"},{2,"INTEGER1"},{3,"INTEGER2"},{4,"INTEGER4"},{5,"CURRENCY_REAL"},{6,"SINGLE_REAL"},{7,"REAL"}};
    if(evaluated.contains("datatype")) {if(column.sourcePresentation)throw VbaRuntimeError(3251,"DAO: Remove the native lookup before changing the field type");if(column.scalarDefaultSource)throw VbaRuntimeError(3251,"DAO: Clear the calculated default before changing the field type");if(evaluated.size()!=1 || !numericTypes.contains(column.sourceType)) throw VbaRuntimeError(3251,"DAO: Numeric type conversion must be a separate native numeric field operation");const int type=static_cast<int>(coerceVbaModuleValue(evaluated.value("datatype"),"long").asNumber());if(column.nativeDecimalPlaces&&!nativeNumericPresentationAllowed(type,*column.nativeAttributes))throw VbaRuntimeError(3251,"DAO: Reset DecimalPlaces to Auto before changing to a non-numeric field");if(!numericTypes.contains(type)) throw VbaRuntimeError(3251,"DAO: Numeric target type unsupported");field.type_=type;}
    const auto lossless=[&](const QVariant& value) {if(value.isNull()) return;const auto type=value.metaType().id();if(type!=QMetaType::Int && type!=QMetaType::LongLong && type!=QMetaType::Double && type!=QMetaType::Float && type!=QMetaType::Bool) throw VbaRuntimeError(3251,"DAO: Non-numeric value/default prevents numeric type conversion");const auto converted=sqlFieldValue(fromSql(value),numericTypes.value(field.type_));if(std::bit_cast<quint64>(value.toDouble())!=std::bit_cast<quint64>(converted.toDouble())) throw VbaRuntimeError(3251,"DAO: Numeric type conversion would change a value or default");};
    if(column.hasDefault) field.default_=nativeStoredFieldDefault(column);
    for(auto it=evaluated.cbegin();it!=evaluated.cend();++it) {
        if(it.key()=="size" && field.type_!=10) throw VbaRuntimeError(3251,"DAO: Only Text capacities can be changed");
        if(it.key()!="datatype") field.assign(it.key().toStdString(),it.value());
    }
    if(evaluated.contains("datatype") && !field.default_.isEmpty()) {QSqlQuery value(db);if(!value.exec("SELECT "+*accessLiteralDefaultSql(field.default_)) || !value.next()) queryFailure(value);lossless(value.value(0));if(field.type_==5 && !value.value(0).isNull()) field.default_=QString::fromStdString(qtFieldValue(value.value(0),"CURRENCY_REAL").asText());}
    (void)field.definition();
    if(field.type_!=20 && evaluated.contains("defaultvalue") && !field.scalarDefaultSource_ && !field.default_.isEmpty() && !(field.type_==8 && nativeDateDefaultSql(field.default_))) {
        QSqlQuery literal(db);if(!literal.exec("SELECT "+*(field.type_==8 && nativeDateLiteralSql(field.default_) ? nativeDateLiteralSql(field.default_) : accessLiteralDefaultSql(field.default_))) || !literal.next()) queryFailure(literal);const auto scalar=literal.value(0);literal.finish();
        if(field.type_==11 && !scalar.isNull()) throw VbaRuntimeError(3251,"DAO: Binary fields support only Null defaults");
        const auto stored=sqlFieldValue(fromSql(scalar),column.type);
        if(stored.isNull()) field.default_="NULL";
        else if(stored.metaType().id()==QMetaType::QString) {auto value=stored.toString();if(field.type_==10 && value.size()>field.size_) throw VbaRuntimeError(3163,"DAO: Default exceeds Text capacity");field.default_="'"+value.replace("'","''")+"'";}
        else if(field.type_==5) field.default_=QString::fromStdString(qtFieldValue(stored,"CURRENCY_REAL").asText());
        else if(stored.metaType().id()==QMetaType::Double) field.default_=QString::number(stored.toDouble(),'g',17);
        else field.default_=QString::number(stored.toLongLong());
    }
    if(field.type_==10 && !field.default_.isEmpty()) {QSqlQuery literal(db);if(!literal.exec("SELECT "+*accessLiteralDefaultSql(field.default_)) || !literal.next()) queryFailure(literal);if(!literal.value(0).isNull() && literal.value(0).toString().size()>field.size_) throw VbaRuntimeError(3163,"DAO: Existing default exceeds new Text capacity");}
    const auto oldDefault=nativeStoredFieldDefault(column);
    if(field.type_==column.sourceType && field.required_==*column.required && (field.type_==20 || field.size_==(field.type_==10 ? column.sourceSize : static_cast<int>(fixedDaoFieldSize(field.type_).number))) && field.default_==oldDefault && field.dateDefaultSource_==column.dateDefaultSource && field.scalarDefaultSource_==column.scalarDefaultSource && field.validationRule_==column.validationRule && field.validationStrictNull_==column.validationStrictNull && field.validationText_==column.validationText && field.allowZeroLength_==column.allowZeroLength.value_or(true) && (!evaluated.contains("allowzerolength") || column.allowZeroLength.has_value())) return currentNativeFieldReader(db,table);
    checkReservedCounterSchemaAction(db);
    NativeSchemaSettings settings(db);settings.begin(false);
    QSqlQuery query(db);const auto savepoint="la_field_properties_"+QUuid::createUuid().toString(QUuid::Id128);
    if(!query.exec("SAVEPOINT "+savepoint)) queryFailure(query);bool completed=false;
    const auto rollback=qScopeGuard([&] {if(!completed) {query.exec("ROLLBACK TO "+savepoint);query.exec("RELEASE "+savepoint);}});
    if(version!=nativeSchemaVersion(db) || generation!=workspace->tableGenerations.value(table.toCaseFolded())) throw VbaRuntimeError(3420,"DAO: Field schema changed before edit");
    auto catalog=std::make_shared<NativeRelationCatalog>(db);const auto relations=catalog->read(table);
    if(field.type_!=column.sourceType || (field.type_==10 && field.size_!=column.sourceSize) || (*column.required && !field.required_)) for(const auto& relation:relations) for(const auto& pair:relation.columns)
        if((relation.parent==table && pair.first==column.name) || (relation.child==table && pair.second==column.name)) throw VbaRuntimeError(3251,"DAO: Remove dependent relations before changing key capacity/relaxing Required");
    if(field.type_!=column.sourceType) {QSqlQuery values(db);if(!values.exec("SELECT "+quote(column.name)+" FROM main."+quote(table))) queryFailure(values);qint64 count=0;while(values.next()) {if(++count>1000000) throw VbaRuntimeError(3251,"DAO: Numeric type conversion row bound exceeded");lossless(values.value(0));}if(values.lastError().isValid()) queryFailure(values);values.finish();}
    query.prepare("SELECT definition FROM main._la_table_schema WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);if(!query.exec() || !query.next()) throw VbaRuntimeError(3251,"DAO: Native field metadata unavailable");
    const auto originalMetadataValue=query.value(0);const auto originalMetadata=originalMetadataValue.toByteArray();if(query.next()) throw VbaRuntimeError(3251,"DAO: Native field metadata ambiguous");query.finish();
    auto metadata=QJsonDocument::fromJson(originalMetadata).array();bool found=false;
    for(int i=0;i<metadata.size();++i) {auto object=metadata[i].toObject();if(object.value("name").toString().compare(column.name,Qt::CaseInsensitive)==0) {if(object.value("source_origin").toString()!="DAO_NATIVE") throw VbaRuntimeError(3251,"DAO: Original field alteration unsupported");object.insert("native_required",field.required_);if(field.type_!=column.sourceType) {object.insert("source_type",field.metadata().value("source_type"));object.insert("source_size",0);}if(field.dateDefaultSource_)object.insert("native_date_default_source",*field.dateDefaultSource_);else object.remove("native_date_default_source");if(field.scalarDefaultSource_)object.insert("native_scalar_default_source",*field.scalarDefaultSource_);else object.remove("native_scalar_default_source");if(!field.validationRule_.isEmpty()) object.insert("native_validation_rule",field.validationRule_);else object.remove("native_validation_rule");if(field.validationStrictNull_)object.insert("native_validation_strict_null",true);else object.remove("native_validation_strict_null");if(!field.validationText_.isEmpty()) object.insert("native_validation_text",field.validationText_);else object.remove("native_validation_text");if(field.type_==10 || field.type_==12) object.insert("native_allow_zero_length",field.allowZeroLength_);if(field.type_==10) object.insert("source_size",field.size_);metadata[i]=object;found=true;break;}}
    if(!found) throw VbaRuntimeError(3251,"DAO: Native field declaration missing");
    NativeFieldChange change;if(field.type_!=column.sourceType) change.type=field.type_;change.required=field.required_;change.allowZeroLength=field.allowZeroLength_;if(field.type_==10) change.size=field.size_;change.defaultValue=field.default_;change.validationRule=field.validationRule_;change.validationStrictNull=field.validationStrictNull_;change.validationText=field.validationText_;
    if(workspace->tableFieldRevisions.value(table.toCaseFolded())==std::numeric_limits<quint64>::max()) throw VbaRuntimeError(6,"DAO: Field schema revision overflow");
    rebuildNativeRelationTable(db,table,relations,relations,{{column.name.toCaseFolded(),change}});
    query.prepare("UPDATE main._la_table_schema SET definition=? WHERE table_name=? COLLATE NOCASE AND definition=?");query.addBindValue(QJsonDocument(metadata).toJson(QJsonDocument::Compact));query.addBindValue(table);query.addBindValue(originalMetadataValue);if(!query.exec() || query.numRowsAffected()!=1) throw VbaRuntimeError(3251,"DAO: Field metadata changed during edit");
    (void)readTableSchemaColumns(db,table);(void)readNativeIndexCatalog(db,table);(void)catalog->read(table);auto reader=currentNativeFieldReader(db,table);(void)reader();
    if(!query.exec("RELEASE "+savepoint)) queryFailure(query);completed=true;++workspace->tableFieldRevisions[table.toCaseFolded()];
    if(!settings.restore()) throw DaoStoredSchemaChange("DAO: Field changes stored; connection settings failed to restore, reopen the project");
    return reader;
}

void mutateNativeRelation(std::shared_ptr<NativeRelationCatalog> catalog,const VbaValue& value,bool erase) {
    const auto db=catalog->db;checkReservedCounterSchemaAction(db);
    const auto preliminary=catalog->read();std::shared_ptr<DetachedRelation> candidate;bool rebuild=false;
    if(erase) {
        const auto scalar=scalarVbaValue(value);if(scalar.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null relation name");
        const auto requested=text(scalar.asText());bool found=false;for(const auto& relation:preliminary) if(relation.name.compare(requested,Qt::CaseInsensitive)==0) {rebuild=!(relation.attributes&2);found=true;break;}if(!found) throw VbaRuntimeError(3265,"DAO: Relation not found");
    } else {
        if(value.kind!=VbaValue::Kind::Object) throw VbaRuntimeError(450,"DAO: Detached relation required");candidate=std::dynamic_pointer_cast<DetachedRelation>(value.object);
        if(!candidate || candidate->state_->workspace!=catalog->workspace || candidate->state_->attached) throw VbaRuntimeError(3219,"DAO: Relation belongs to a different or attached database");
        const auto attributes=candidate->state_->attributes;
        if((attributes&2) ? (attributes!=2 && attributes!=3) : (attributes&~(1u|256u|4096u))) throw VbaRuntimeError(3251,"DAO: Relation attributes unsupported");
        rebuild=!(attributes&2);
    }
    NativeSchemaSettings settings(db);if(rebuild) settings.begin(true);
    QSqlQuery query(db);
    const auto savepoint="la_relation_mutation_"+QUuid::createUuid().toString(QUuid::Id128);
    if(!query.exec("SAVEPOINT "+savepoint)) queryFailure(query);
    bool completed=false;const auto rollback=qScopeGuard([&] {if(!completed) {query.exec("ROLLBACK TO "+savepoint);query.exec("RELEASE "+savepoint);}});
    const auto existing=catalog->read();QString name,rebuiltTable;std::shared_ptr<DetachedRelation> builder;
    if(erase) {
        const auto requested=text(scalarVbaValue(value).asText());std::optional<NativeRelationData> selected;for(const auto& relation:existing) if(relation.name.compare(requested,Qt::CaseInsensitive)==0) {selected=relation;break;}
        if(!selected || rebuild==static_cast<bool>(selected->attributes&2)) throw VbaRuntimeError(3251,"DAO: Relation changed before deletion");
        name=selected->name;
        if(rebuild) {auto desired=existing;for(int i=0;i<desired.size();++i) if(desired[i].name==name) {desired.removeAt(i);break;}rebuiltTable=selected->child;rebuildNativeRelationTable(db,rebuiltTable,existing,desired);}
        query.prepare("DELETE FROM main._la_access_relations WHERE name=? COLLATE NOCASE");query.addBindValue(name);if(!query.exec() || query.numRowsAffected()!=selected->columns.size()) throw VbaRuntimeError(3251,"DAO: Relation changed during deletion");
    } else {
        builder=candidate;builder->state_->mutableCheck();name=builder->state_->name;
        if(name.isEmpty() || name.trimmed()!=name || name.size()>64 || name.contains(QChar(0)) || !name.isValidUtf16()) throw VbaRuntimeError(5,"DAO: Invalid relation name");
        for(const auto& relation:existing) if(relation.name.compare(name,Qt::CaseInsensitive)==0) throw VbaRuntimeError(3251,"DAO: Relation name already exists");
        const auto canonicalTable=[&](const QString& requested) {for(const auto& table:nativeTableNames(db)) if(table.compare(requested,Qt::CaseInsensitive)==0) return table;throw VbaRuntimeError(3265,"DAO: Relation table not found");};
        const auto parent=canonicalTable(builder->state_->parent),child=canonicalTable(builder->state_->child);
        const auto parentFields=readTableSchemaColumns(db,parent),childFields=readTableSchemaColumns(db,child);
        const auto findField=[](const QVector<TableSchemaColumn>& columns,const QString& requested) {for(const auto& column:columns) if(column.name.compare(requested,Qt::CaseInsensitive)==0) return column;throw VbaRuntimeError(3265,"DAO: Relation field not found");};
        if(builder->fields_->fields_.isEmpty()) throw VbaRuntimeError(3264,"DAO: Relation requires fields");
        QVector<QPair<QString,QString>> pairs;QSet<QString> primaryNames,foreignNames;QStringList parentNames;
        for(const auto& field:builder->fields_->fields_) {
            const auto p=findField(parentFields,field->name_),c=findField(childFields,field->foreign_);
            const auto pType=p.sourceType ? p.sourceType : provenDaoFieldType(p.type),cType=c.sourceType ? c.sourceType : provenDaoFieldType(c.type);
            if(pType<=0 || pType!=cType || pType==11 || pType==12 || pType==15 || (pType==10 && (p.sourceSize<=0 || p.sourceSize!=c.sourceSize))) throw VbaRuntimeError(3251,"DAO: Relation field types/capacities are not compatible and proven");
            if((rebuild || (builder->state_->attributes&1)) && pType!=1 && pType!=2 && pType!=3 && pType!=4 && pType!=5 && pType!=6 && pType!=7 && pType!=8 && pType!=20) throw VbaRuntimeError(3251,"DAO: Enforced relation requires matching numeric or canonical native Date fields");
            if(pType==20) {
                const auto a=nativeDecimalRelationShape(db,parent,p),b=nativeDecimalRelationShape(db,child,c);
                if(!a||!b||*a!=*b)throw VbaRuntimeError(3251,"DAO: Decimal relation requires matching owned exact precision/scale");
                verifyNativeDecimalRelationRows(db,parent,p,*a);verifyNativeDecimalRelationRows(db,child,c,*b);
            }
            if(pType==6 && (rebuild || (builder->state_->attributes&1))) {
                const auto nativeSingle=[&](const QString& table,const TableSchemaColumn& column) {if(!column.nativeAttributes || *column.nativeAttributes!=1 || !column.required) return false;QSqlQuery declared(db);if(!declared.exec("PRAGMA main.table_info("+quote(table)+")")) queryFailure(declared);while(declared.next()) if(declared.value(1).toString()==column.name) return declared.value(2).toString().trimmed().toUpper()=="SINGLE_REAL";return false;};
                if(!nativeSingle(parent,p) || !nativeSingle(child,c)) throw VbaRuntimeError(3251,"DAO: Single relationship keys require native quantized Single fields on both sides");
            }
            if(pType==5 && (rebuild || (builder->state_->attributes&1))) {
                if(!exactNativeCurrencyColumn(db,parent,p) || !exactNativeCurrencyColumn(db,child,c)) throw VbaRuntimeError(3251,"DAO: Currency relationship keys require matching native exact Currency storage on both sides");
            }
            if(pType==8 && (rebuild || (builder->state_->attributes&1)) && (!canonicalNativeDateColumn(db,parent,p) || !canonicalNativeDateColumn(db,child,c))) throw VbaRuntimeError(3251,"DAO: Date relationship keys require canonical native Date fields on both sides");
            if(primaryNames.contains(p.name.toCaseFolded()) || foreignNames.contains(c.name.toCaseFolded())) throw VbaRuntimeError(3191,"DAO: Duplicate relation field");primaryNames.insert(p.name.toCaseFolded());foreignNames.insert(c.name.toCaseFolded());pairs.append({p.name,c.name});parentNames.append(p.name);
        }
        for(const auto& relation:existing) if(relation.parent==parent && relation.child==child && relation.columns==pairs) throw VbaRuntimeError(3251,"DAO: Relation field mapping already exists");
        if(builder->state_->attributes&1) {QStringList childNames;for(const auto& pair:pairs) childNames.append(pair.second);if(!checkedRelationKey(db,parent,parentNames) || !checkedRelationKey(db,child,childNames)) throw VbaRuntimeError(3251,"DAO: One-to-one relation requires checked unique parent and child keys");}
        if(rebuild) {
            bool unique=false;for(const auto& index:readNativeIndexCatalog(db,parent)) if((index.source.flags&1) && index.source.columns==parentNames) unique=true;
            if(!unique) throw VbaRuntimeError(3251,"DAO: Enforced relation requires a checked unique parent key");
            if(!query.exec("PRAGMA main.table_info("+quote(parent)+")")) queryFailure(query);QSet<QString> required;while(query.next()) if(query.value(3).toBool()) required.insert(query.value(1).toString().toCaseFolded());query.finish();
            for(const auto& field:parentNames) if(!required.contains(field.toCaseFolded())) throw VbaRuntimeError(3251,"DAO: Enforced parent key must be structurally non-null");
            auto desired=existing;desired.append({name,"DAO_NATIVE",parent,child,builder->state_->attributes,pairs});
            std::sort(desired.begin(),desired.end(),[](const auto& a,const auto& b) {return a.name.toCaseFolded()<b.name.toCaseFolded();});
            rebuiltTable=child;rebuildNativeRelationTable(db,child,existing,desired);
        }
        if(!query.exec("CREATE TABLE IF NOT EXISTS main._la_access_relations(source_file TEXT NOT NULL,name TEXT NOT NULL,flags INTEGER NOT NULL,ordinal INTEGER NOT NULL,child_table TEXT NOT NULL,child_column TEXT NOT NULL,parent_table TEXT NOT NULL,parent_column TEXT NOT NULL,PRIMARY KEY(name,ordinal))")) queryFailure(query);
        query.prepare("INSERT INTO main._la_access_relations(source_file,name,flags,ordinal,child_table,child_column,parent_table,parent_column) VALUES(?,?,?,?,?,?,?,?)");
        for(int i=0;i<pairs.size();++i) {query.bindValue(0,QStringLiteral("DAO_NATIVE"));query.bindValue(1,name);query.bindValue(2,static_cast<qlonglong>(builder->state_->attributes));query.bindValue(3,i);query.bindValue(4,child);query.bindValue(5,pairs[i].second);query.bindValue(6,parent);query.bindValue(7,pairs[i].first);if(!query.exec()) queryFailure(query);}
    }
    auto& generation=catalog->workspace->relationGenerations[name.toCaseFolded()];if(generation==std::numeric_limits<quint64>::max()) throw VbaRuntimeError(6,"DAO: Relation generation overflow");
    if(!rebuiltTable.isEmpty() && catalog->workspace->tableGenerations.value(rebuiltTable.toCaseFolded())==std::numeric_limits<quint64>::max()) throw VbaRuntimeError(6,"DAO: Table generation overflow");
    const auto rows=catalog->read();std::shared_ptr<NativeRelation> attached;
    if(builder) {for(const auto& relation:rows) if(relation.name==name) {attached=std::make_shared<NativeRelation>(catalog,relation,catalog->version(),catalog->workspace->rollbackRevision);break;}if(!attached) throw VbaRuntimeError(3251,"DAO: Appended relation missing");(void)attached->member("Name",{});}
    if(!query.exec("RELEASE "+savepoint)) queryFailure(query);completed=true;++generation;
    if(!rebuiltTable.isEmpty()) ++catalog->workspace->tableGenerations[rebuiltTable.toCaseFolded()];
    if(builder) {attached->publishGeneration(generation);builder->state_->attached=std::move(attached);}
    if(!settings.restore()) throw DaoStoredSchemaChange("DAO: Relation change stored; connection settings failed to restore, reopen the project");
}

void executeManagedConstraintDdl(QSqlDatabase db,const AccessQueryPlan& plan,const QMap<QString,QVariant>& bindings) {
    using Mode=AccessManagedConstraintDeclaration::Mode;
    const auto fresh=compileAccessQuery(plan.source);
    if(!fresh.managedConstraint||fresh.managedConstraint!=plan.managedConstraint||plan.sql!=fresh.sql||plan.compiledSql!=fresh.compiledSql||plan.daoQueryType!=96||!plan.parameters.isEmpty()||!bindings.isEmpty())throw VbaRuntimeError(3251,"DAO: Named constraint DDL plan changed; recompile it");
    const auto declaration=*fresh.managedConstraint;checkReservedCounterSchemaAction(db);const auto workspace=workspaceState(db);QSqlQuery proof(db);
    if(!proof.exec("PRAGMA ignore_check_constraints")||!proof.next())queryFailure(proof);if(proof.value(0).toInt()!=0)throw VbaRuntimeError(3251,"DAO: Named constraints require enforced checks");proof.finish();
    const auto owner=[&](const QString& requested){
        QString table;for(const auto& candidate:nativeTableNames(db))if(candidate.compare(requested,Qt::CaseInsensitive)==0){if(!table.isEmpty())throw VbaRuntimeError(3251,"DAO: Constraint table identity ambiguous");table=candidate;}
        if(table.isEmpty())throw VbaRuntimeError(3078,"DAO: Constraint table missing");refuseAceSnapshotMutation(db,table);
        proof.prepare("SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE OR name COLLATE NOCASE IN ('_la_table_schema','_la_access_indexes','_la_access_relations','_la_table_validation')");proof.addBindValue(table);if(!proof.exec())queryFailure(proof);if(proof.next())throw VbaRuntimeError(3251,"DAO: Named constraints require unshadowed tables and catalogs");proof.finish();
        const auto columns=readTableSchemaColumns(db,table);proof.prepare("SELECT definition FROM main._la_table_schema WHERE table_name=? COLLATE NOCASE");proof.addBindValue(table);
        if(!proof.exec()||!proof.next())throw VbaRuntimeError(3251,"DAO: Named constraints require owned table declarations");const auto document=QJsonDocument::fromJson(proof.value(0).toByteArray());if(proof.next()||!document.isArray()||document.array().size()!=columns.size()||columns.isEmpty())throw VbaRuntimeError(3251,"DAO: Incomplete or ambiguous constraint table declarations");proof.finish();
        const auto metadata=document.array();for(int at=0;at<columns.size();++at){const auto& column=columns[at];const auto entry=metadata[at].toObject();if(entry.value("source_origin").toString()!="DAO_NATIVE"||entry.value("name").toString()!=column.name||!column.nativeAttributes||!column.required)throw VbaRuntimeError(3251,"DAO: Named constraints require owned native fields");}
        for(const auto& cursor:workspace->nativeRecordsets)if(const auto active=cursor.lock();active&&active->catalogUsesTable(table))throw VbaRuntimeError(3211,"DAO: Close the table Recordset before changing constraints");
        (void)readNativeIndexCatalog(db,table);return table;
    };
    const auto canonicalFields=[&](const QString& table,const QStringList& requested){const auto columns=readTableSchemaColumns(db,table);QStringList result;for(const auto& name:requested){QString actual;for(const auto& column:columns)if(column.name.compare(name,Qt::CaseInsensitive)==0)actual=column.name;if(actual.isEmpty())throw VbaRuntimeError(3265,"DAO: Constraint field not found");result.append(actual);}return result;};
    const auto nonnull=[&](const QString& table,const QStringList& fields){QSet<QString> required;if(!proof.exec("PRAGMA main.table_info("+quote(table)+")"))queryFailure(proof);while(proof.next())if(proof.value(3).toBool())required.insert(proof.value(1).toString());proof.finish();for(const auto& field:fields)if(!required.contains(field))return false;return true;};
    const auto str=[](const QString& value){return VbaValue::string(value.toStdString());};
    const auto table=owner(declaration.table);const auto indexes=readNativeIndexCatalog(db,table);auto catalog=std::make_shared<NativeRelationCatalog>(db);const auto relations=catalog->read(table);
    std::optional<AccessSourceIndex> currentIndex;std::optional<NativeRelationData> currentRelation;
    for(const auto& index:indexes)if(index.source.name.compare(declaration.name,Qt::CaseInsensitive)==0)currentIndex=index.source;
    for(const auto& relation:relations)if(relation.child==table&&relation.name.compare(declaration.name,Qt::CaseInsensitive)==0)currentRelation=relation;
    if(declaration.mode==Mode::Drop){
        if(currentIndex&&currentRelation)throw VbaRuntimeError(3251,"DAO: Named constraint identity ambiguous");
        if(currentRelation){if(currentRelation->source!="DAO_NATIVE"||(currentRelation->attributes&2))throw VbaRuntimeError(3251,"DAO: Named drop requires an owned enforced relation");(void)owner(currentRelation->parent);mutateNativeRelation(catalog,str(currentRelation->name),true);return;}
        if(!currentIndex)throw VbaRuntimeError(3265,"DAO: Named constraint not found on target table");
        if(currentIndex->kind>1||(currentIndex->flags&~(1|8))||!(currentIndex->flags&(1|8)))throw VbaRuntimeError(3251,"DAO: Named drop requires a primary, unique or required index constraint");
        mutateExistingTableIndex(db,table,str(currentIndex->name),true);return;
    }
    if(currentIndex||currentRelation)throw VbaRuntimeError(3191,"DAO: Named constraint already exists");
    const auto fields=canonicalFields(table,declaration.columns);
    if(declaration.mode==Mode::Foreign){
        const auto parent=owner(declaration.parent);if(parent==table)throw VbaRuntimeError(3251,"DAO: Self-referencing SQL constraint is not yet verified");
        QStringList parentFields;
        if(declaration.parentColumns.isEmpty()){for(const auto& index:readNativeIndexCatalog(db,parent))if(index.source.kind==1)parentFields=index.source.columns;if(parentFields.isEmpty()||parentFields.size()!=fields.size())throw VbaRuntimeError(3251,"DAO: Foreign constraint needs a matching explicit or primary parent key");}
        else parentFields=canonicalFields(parent,declaration.parentColumns);
        quint32 attributes=(declaration.updateCascade?256u:0u)|(declaration.deleteCascade?4096u:0u);
        if(checkedRelationKey(db,table,fields)){if(!nonnull(table,fields))throw VbaRuntimeError(3251,"DAO: Nullable unique child relation cardinality is unverified");attributes|=1u;}
        const auto builder=std::make_shared<DetachedRelation>(db,declaration.name,parent,table,attributes);
        for(int i=0;i<fields.size();++i){auto field=builder->member("CreateField",{str(parentFields[i])}).object;field->assign("ForeignName",str(fields[i]));builder->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});}
        mutateNativeRelation(catalog,VbaValue::reference(builder),false);return;
    }
    if(declaration.mode==Mode::Unique&&!nonnull(table,fields))throw VbaRuntimeError(3251,"DAO: Unique constraint requires checked non-null keys");
    const auto index=createExistingTableIndex(db,table,declaration.name);index->assign("Primary",VbaValue::logical(declaration.mode==Mode::Primary));index->assign("Unique",VbaValue::logical(declaration.mode!=Mode::Required));index->assign("Required",VbaValue::logical(declaration.mode!=Mode::Unique));
    for(const auto& name:fields){auto field=index->member("CreateField",{str(name)}).object;index->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});}
    mutateExistingTableIndex(db,table,VbaValue::reference(index),false);
}

class NativeRelations final : public VbaObject {
public:
    explicit NativeRelations(QSqlDatabase db) : catalog_(std::make_shared<NativeRelationCatalog>(std::move(db))) {}
    std::string_view className() const override { return "Relations"; }
    bool isNativeType(std::string_view type) const override { return type=="dao.relations"; }
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        const auto key=lower(name);if(key=="item") return VbaArgumentSignature{{"Index"},1};if(key=="append") return VbaArgumentSignature{{"Object"},1};if(key=="delete") return VbaArgumentSignature{{"Name"},1};return {};
    }
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        const auto rows=catalog_->read(); const auto key=lower(name);
        if(key=="count" || key=="refresh") {
            if(!args.empty()) throw VbaRuntimeError(450,"DAO: Relation collection property takes no arguments");
            return key=="count" ? integerCount(rows.size()) : VbaValue{};
        }
        if(key=="append" || key=="delete") {if(args.size()!=1) throw VbaRuntimeError(450,"DAO: Relation/name required");mutateNativeRelation(catalog_,args[0],key=="delete");return {};}
        if(key!="item") throw VbaRuntimeError(3251,"DAO: Relation catalog member unsupported");
        if(args.size()!=1 || args[0].kind==VbaValue::Kind::Missing) throw VbaRuntimeError(450,"DAO: Relation index required");
        const auto value=scalarVbaValue(args[0]); if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Invalid Null relation index");
        int position=-1;
        if(value.kind==VbaValue::Kind::Text) {
            const auto requested=text(value.asText()); for(int i=0;i<rows.size();++i) if(rows[i].name.compare(requested,Qt::CaseInsensitive)==0) position=i;
        } else { const auto index=coerceVbaModuleValue(value,"long").number; if(index>=0 && index<rows.size()) position=static_cast<int>(index); }
        if(position<0) throw VbaRuntimeError(3265,"DAO: Relation not found");
        const auto& row=rows[position]; const auto version=catalog_->version(),rollback=catalog_->workspace->rollbackRevision;
        auto& cached=objects_[row.name.toCaseFolded()]; auto object=cached.lock();
        if(!object || !object->matches(row,version,rollback)) { object=std::make_shared<NativeRelation>(catalog_,row,version,rollback); cached=object; }
        return VbaValue::reference(object);
    }
    VbaValue item(std::string_view name) override { return member("Item",{VbaValue::string(std::string(name))}); }
    std::vector<VbaValue> enumerate() override {
        const auto rows=catalog_->read(); std::vector<VbaValue> result;
        for(const auto& row:rows) result.push_back(member("Item",{VbaValue::string(row.name.toStdString())})); return result;
    }
private:
    std::shared_ptr<NativeRelationCatalog> catalog_; QMap<QString,std::weak_ptr<NativeRelation>> objects_;
};

// Live open-cursor catalogue for the native physical project connection.
class NativeRecordsets final:public VbaObject {
public:
    explicit NativeRecordsets(std::shared_ptr<WorkspaceState> workspace):workspace_(std::move(workspace)){}
    std::string_view className() const override{return "Recordsets";}
    bool isNativeType(std::string_view type) const override{return type=="dao.recordsets";}
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        if(lower(name)=="item")return VbaArgumentSignature{{"Index"},1};return {};
    }
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        const auto key=lower(name);
        if(key=="count"||key=="refresh"){
            if(!args.empty())throw VbaRuntimeError(450,"DAO: Recordsets property takes no arguments");
            const auto open=read();return key=="count"?integerCount(open.size()):VbaValue{};
        }
        if(key=="item"){
            if(args.size()!=1||args[0].kind==VbaValue::Kind::Missing)throw VbaRuntimeError(450,"DAO: Recordsets.Item requires an index");
            const auto value=scalarVbaValue(args[0]);const auto open=read();
            if(value.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"DAO: Invalid Null Recordset index");
            if(value.kind==VbaValue::Kind::Text){
                const auto requested=text(value.asText());std::shared_ptr<Recordset> match;
                for(const auto& row:open)if(row->catalogName()&&row->catalogName()->compare(requested,Qt::CaseInsensitive)==0){
                    if(match)throw VbaRuntimeError(3251,"DAO: Duplicate open Recordset names; use an ordinal or object reference");
                    match=row;
                }
                if(match)return VbaValue::reference(match);
            } else {
                const auto index=coerceVbaModuleValue(value,"long").number;
                if(index>=0&&index<static_cast<double>(open.size()))return VbaValue::reference(open[static_cast<std::size_t>(index)]);
            }
            throw VbaRuntimeError(3265,"DAO: Recordset not found");
        }
        throw VbaRuntimeError(438,"DAO: Recordsets member unsupported");
    }
    VbaValue defaultMember(const std::vector<VbaValue>& args,bool) override{return member("Item",args);}
    VbaValue item(std::string_view name) override{return member("Item",{VbaValue::string(std::string(name))});}
    std::vector<VbaValue> enumerate() override {
        std::vector<VbaValue> result;for(const auto& row:read())result.push_back(VbaValue::reference(row));return result;
    }
private:
    std::vector<std::shared_ptr<Recordset>> read() {
        workspace_->check();std::vector<std::shared_ptr<Recordset>> open;
        auto& registry=workspace_->nativeRecordsets;
        std::erase_if(registry,[&](const auto& weak){auto row=weak.lock();if(!row||!row->catalogOpen())return true;open.emplace_back(std::move(row));return false;});
        return open;
    }
    std::shared_ptr<WorkspaceState> workspace_;
};

QString nativeStartupValue(const VbaValue& value) {
    const auto scalar=scalarVbaValue(value);
    if(scalar.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"DAO: Null StartupForm");
    const auto name=text(coerceVbaModuleValue(scalar,"string").asText());
    if(name.size()>255 || name.contains(QChar::Null))throw VbaRuntimeError(5,"DAO: Invalid StartupForm name");
    return name;
}
class NativeStartupProperty final : public VbaObject {
public:
    NativeStartupProperty(QSqlDatabase db,std::shared_ptr<WorkspaceState> workspace,QString pending)
        :db_(std::move(db)),workspace_(std::move(workspace)),rollback_(workspace_->rollbackRevision),pending_(std::move(pending)){}
    NativeStartupProperty(QSqlDatabase db,std::shared_ptr<WorkspaceState> workspace,NativeStartupFormSetting saved)
        :db_(std::move(db)),workspace_(std::move(workspace)),rollback_(workspace_->rollbackRevision),saved_(std::move(saved)){}
    std::string_view className() const override {return "Property";}
    bool isNativeType(std::string_view type) const override {return type=="dao.property";}
    bool hasScalarDefault() const override {return true;}
    VbaValue scalarValue() override {return member("Value",{});}
    void assignDefaultMember(const std::vector<VbaValue>& args,const VbaValue& value) override {
        if(!args.empty())throw VbaRuntimeError(450,"DAO: Scalar property takes no indices");assign("Value",value);
    }
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        if(!args.empty())throw VbaRuntimeError(450,"DAO: Property takes no arguments");check();
        const auto current=saved_ ? std::optional<NativeStartupFormSetting>(readChecked()) : std::nullopt;
        const auto key=lower(name);
        if(key=="name")return VbaValue::string("StartupForm");
        if(key=="type")return VbaValue::integer(10);
        if(key=="value")return VbaValue::string((current ? current->form : pending_).toStdString());
        if(key=="inherited")return VbaValue::logical(false);
        throw VbaRuntimeError(3251,"DAO: StartupForm property member unsupported");
    }
    void assign(std::string_view name,const VbaValue& value) override {
        check();if(lower(name)!="value")throw VbaRuntimeError(383,"DAO: Property metadata is read-only");
        // Resolve an arbitrary scalar default before rechecking the live
        // property and connection, since evaluating it can run VBA.
        const auto draft=nativeStartupValue(value);check();
        if(!saved_){pending_=draft;return;}
        const auto current=readChecked();if(!connectionUpdatable(db_))throw VbaRuntimeError(3027,"DAO: Database is read-only");
        saveNativeStartupForm(db_,current,draft,true);saved_=readNativeStartupForm(db_);
    }
    bool matches(const NativeStartupFormSetting& current) const {
        return saved_ && current.revision && rollback_==workspace_->rollbackRevision &&
            (saved_->identity.isEmpty() ? current.identity.isEmpty() && saved_->revision==current.revision : saved_->identity==current.identity);
    }
    void attach(const std::shared_ptr<WorkspaceState>& target) {
        check();
        if(target!=workspace_ || saved_)throw VbaRuntimeError(3219,"DAO: Unattached property from this database required");
        if(!connectionUpdatable(db_))throw VbaRuntimeError(3027,"DAO: Database is read-only");
        const auto existing=readNativeStartupForm(db_);
        if(existing.revision)throw VbaRuntimeError(3367,"DAO: StartupForm property already exists");
        saveNativeStartupForm(db_,existing,pending_,true);saved_=readNativeStartupForm(db_);
    }
private:
    void check() const {
        workspace_->check();if(rollback_!=workspace_->rollbackRevision)throw VbaRuntimeError(3420,"DAO: StartupForm property requires lookup after Rollback");
    }
    NativeStartupFormSetting readChecked() const {
        const auto current=readNativeStartupForm(db_);
        if(!matches(current))throw VbaRuntimeError(3420,"DAO: StartupForm property identity replaced");
        return current;
    }
    QSqlDatabase db_;std::shared_ptr<WorkspaceState> workspace_;quint64 rollback_{};
    QString pending_;std::optional<NativeStartupFormSetting> saved_;
};
class NativeDatabaseProperties final : public VbaObject {
public:
    NativeDatabaseProperties(QSqlDatabase db,std::shared_ptr<WorkspaceState> workspace,std::shared_ptr<VbaObject> owner)
        :db_(std::move(db)),workspace_(std::move(workspace)),owner_(std::move(owner)),
         intrinsic_(std::make_shared<CatalogProperties>(owner_,CatalogProperties::Names{{"Name",10},{"Connect",10},{"Transactions",1},{"Updatable",1},{"RecordsAffected",4}})){}
    std::string_view className() const override {return "Properties";}
    bool isNativeType(std::string_view type) const override {return type=="dao.properties";}
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        const auto key=lower(name);
        if(key=="item")return VbaArgumentSignature{{"Index"},1};
        if(key=="append")return VbaArgumentSignature{{"Object"},1};
        if(key=="delete")return VbaArgumentSignature{{"Name"},1};
        return {};
    }
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        workspace_->check();const auto key=lower(name);
        if(key=="append"){
            if(args.size()!=1 || args[0].kind!=VbaValue::Kind::Object)throw VbaRuntimeError(450,"DAO: Properties.Append requires a created Property");
            const auto startup=std::dynamic_pointer_cast<NativeStartupProperty>(args[0].object);
            if(!startup)throw VbaRuntimeError(3251,"DAO: Only StartupForm database property creation is implemented");
            startup->attach(workspace_);startup_=startup;return {};
        }
        if(key!="item" && key!="delete")return intrinsic_->member(name,args);
        if(args.size()!=1 || args[0].kind==VbaValue::Kind::Missing)throw VbaRuntimeError(450,"DAO: One property name is required");
        const auto requested=scalarVbaValue(args[0]);workspace_->check();
        if(requested.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"DAO: Null property name");
        if(requested.kind!=VbaValue::Kind::Text || lower(requested.text)!="startupform")return intrinsic_->member(name,{requested});
        const auto current=readNativeStartupForm(db_);if(!current.revision)throw VbaRuntimeError(3270,"DAO: StartupForm property not found");
        if(key=="delete"){
            if(!connectionUpdatable(db_))throw VbaRuntimeError(3027,"DAO: Database is read-only");
            saveNativeStartupForm(db_,current,{});startup_.reset();return {};
        }
        auto property=startup_.lock();if(!property || !property->matches(current)){
            property=std::make_shared<NativeStartupProperty>(db_,workspace_,current);startup_=property;
        }
        return VbaValue::reference(property);
    }
    void assignIndexedMember(std::string_view name,const std::vector<VbaValue>& args,const VbaValue& value) override {
        if(lower(name)!="item")throw VbaRuntimeError(438,"DAO: Unsupported indexed property assignment");member("Item",args).object->assign("Value",value);
    }
    std::vector<VbaValue> enumerate() override {return intrinsic_->enumerate();}
private:
    QSqlDatabase db_;std::shared_ptr<WorkspaceState> workspace_;std::shared_ptr<VbaObject> owner_,intrinsic_;
    std::weak_ptr<NativeStartupProperty> startup_;
};

class Database final : public VbaObject,public std::enable_shared_from_this<Database> {
public:
    std::string_view className() const override { return "Database"; }
    bool isNativeType(std::string_view type) const override { return type.starts_with("dao.") && type.substr(4)==lower(className()); }
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        const auto key=lower(name);
        if (key=="createproperty") return VbaArgumentSignature{{"Name","Type","Value","DDL"},3};
        if (key=="openrecordset") return VbaArgumentSignature{{"Name","Type","Options","LockEdit"},1};
        if (key=="execute") return VbaArgumentSignature{{"Query","Options"},1};
        if (key=="createquerydef") return VbaArgumentSignature{{"Name","SQLText"},1};
        if(key=="createrelation") return VbaArgumentSignature{{"Name","Table","ForeignTable","Attributes"},0};
        if(key=="createtabledef") return VbaArgumentSignature{{"Name","Attributes","SourceTableName","Connect"},0};
        if (key=="tabledefs" || key=="relations" || key=="recordsets" || key=="properties") return VbaArgumentSignature{{"Index"},0};
        if (key=="querydefs") return VbaArgumentSignature{{"Index"},0};
        return {};
    }
    explicit Database(QSqlDatabase db) : db_(std::move(db)),workspace_(workspaceState(db_)) {}
    VbaValue member(std::string_view name, const std::vector<VbaValue>& args) override {
        workspace_->check(); require(db_.isOpen(), "DAO: Database is closed");
        const auto key = lower(name);
        if(key=="updatable") {if(!args.empty()) throw VbaRuntimeError(450,"DAO: Database.Updatable takes no arguments");return VbaValue::logical(connectionUpdatable(db_));}
        if (key=="transactions" && args.empty()) return VbaValue::logical(true);
        if (key=="name" && args.empty()) return VbaValue::string(db_.databaseName().toUtf8().toStdString());
        if(key=="connect" && args.empty())return VbaValue::string("");
        if(key=="properties"){
            if(args.size()>1)throw VbaRuntimeError(450,"DAO: Properties takes at most one name");
            auto collection=properties_.lock();if(!collection){collection=std::make_shared<NativeDatabaseProperties>(db_,workspace_,shared_from_this());properties_=collection;}
            return args.empty() || args[0].kind==VbaValue::Kind::Missing ? VbaValue::reference(collection) : collection->member("Item",args);
        }
        if(key=="recordsets") {
            auto collection=recordsets_.lock();if(!collection){collection=std::make_shared<NativeRecordsets>(workspace_);recordsets_=collection;}
            return args.empty()||(args.size()==1&&args[0].kind==VbaValue::Kind::Missing)?VbaValue::reference(collection):collection->member("Item",args);
        }
        if(key=="relations") {
            auto collection=relations_.lock(); if(!collection) { collection=std::make_shared<NativeRelations>(db_); relations_=collection; }
            return args.empty() || (args.size()==1 && args[0].kind==VbaValue::Kind::Missing) ? VbaValue::reference(collection) : collection->member("Item",args);
        }
        if (key=="tabledefs") {
            auto definitions=tableDefinitions_.lock();
            if (!definitions) { definitions=std::make_shared<TableDefinitions>(db_); tableDefinitions_=definitions; }
            if (args.empty() || (args.size()==1 && args[0].kind==VbaValue::Kind::Missing)) return VbaValue::reference(definitions);
            return definitions->member("Item",args);
        }
        if (key == "querydefs") {
            if(!queryDefinitions_) queryDefinitions_=std::make_shared<QueryDefinitions>(db_);
            return args.empty() || (args.size()==1 && args[0].kind==VbaValue::Kind::Missing)
                ? VbaValue::reference(queryDefinitions_) : queryDefinitions_->member("Item",args);
        }
        if(key=="createrelation") {
            if(args.size()>4) throw VbaRuntimeError(450,"DAO: CreateRelation argument count");
            QString values[3];quint32 attributes=0;
            for(std::size_t i=0;i<args.size();++i) if(args[i].kind!=VbaValue::Kind::Missing) {const auto value=scalarVbaValue(args[i]);if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null relation argument");if(i<3) values[i]=text(value.asText());else attributes=static_cast<quint32>(static_cast<qint32>(coerceVbaModuleValue(value,"long").number));}
            return VbaValue::reference(std::make_shared<DetachedRelation>(db_,values[0],values[1],values[2],attributes));
        }
        if(key=="createproperty") {
            if(args.size()<3 || args.size()>4)throw VbaRuntimeError(450,"DAO: CreateProperty requires Name,Type,Value");
            const auto requested=scalarVbaValue(args[0]);if(requested.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"DAO: Null property name");
            const auto rawName=text(requested.asText());
            if(coerceVbaModuleValue(scalarVbaValue(args[1]),"long").asNumber()!=10 || (args.size()==4 && args[3].kind!=VbaValue::Kind::Missing && coerceVbaModuleValue(scalarVbaValue(args[3]),"boolean").truthy()))
                throw VbaRuntimeError(3251,"DAO: Only non-DDL native StartupForm/Caption/Description/Format/InputMask Text properties are implemented");
            if(rawName.compare("StartupForm",Qt::CaseInsensitive)==0){
                const auto pending=nativeStartupValue(args[2]);workspace_->check();
                return VbaValue::reference(std::make_shared<NativeStartupProperty>(db_,workspace_,pending));
            }
            const auto property=nativeTextPropertyKey(rawName);
            return VbaValue::reference(std::make_shared<DetachedTextProperty>(property,nativeTextPropertyValue(property,args[2])));
        }
        if(key=="createtabledef") {
            if(args.size()>4) throw VbaRuntimeError(450,"DAO: CreateTableDef argument count");
            QString tableName;
            if(!args.empty() && args[0].kind!=VbaValue::Kind::Missing) {if(args[0].kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null table name");tableName=text(args[0].asText());}
            for(std::size_t i=1;i<args.size();++i) if(args[i].kind!=VbaValue::Kind::Missing) {
                const auto value=scalarVbaValue(args[i]);if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null table definition option");
                if(i==1 ? coerceVbaModuleValue(value,"long").number!=0 : !value.asText().empty()) throw VbaRuntimeError(3251,"DAO: Linked/attribute TableDef creation unsupported");
            }
            return VbaValue::reference(std::make_shared<DetachedTableDefinition>(db_,tableName));
        }
        if (key == "createquerydef") {
            if(args.empty() || args.size()>2) throw VbaRuntimeError(450,"DAO: CreateQueryDef requires Name and optional SQLText");
            const auto nameValue=scalarVbaValue(args[0]);
            const auto sqlValue=args.size()==2 && args[1].kind!=VbaValue::Kind::Missing ? scalarVbaValue(args[1]) : VbaValue::string("");
            if(nameValue.kind==VbaValue::Kind::Null || sqlValue.kind==VbaValue::Kind::Null)
                throw VbaRuntimeError(94,"DAO: Invalid Null CreateQueryDef argument");
            const auto name=text(nameValue.asText()),source=text(sqlValue.asText());
            if(name.isEmpty()) return VbaValue::reference(std::make_shared<QueryDefinition>(db_,source));
            if(name.trimmed().isEmpty() || name.size()>64 || name.contains(QChar(0)) || name.contains('\n') || name.contains('\r'))
                throw VbaRuntimeError(5,"DAO: Unsupported QueryDef name");
            auto& generation=workspace_->queryGenerations[name.toCaseFolded()];
            auto object=std::make_shared<QueryDefinition>(db_,source,name,true);
            QSqlQuery query(db_); const auto savepoint="la_create_query_"+QUuid::createUuid().toString(QUuid::Id128);
            if(!query.exec("SAVEPOINT "+savepoint)) queryFailure(query);
            bool completed=false;
            const auto rollback=qScopeGuard([&] { if(!completed) { query.exec("ROLLBACK TO "+savepoint); query.exec("RELEASE "+savepoint); } });
            if(!query.exec("CREATE TABLE IF NOT EXISTS main._la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))")) queryFailure(query);
            bool exists=false;
            try { (void)accessQuerySource(db_,name,nullptr,nullptr,true); exists=true; }
            catch(const VbaRuntimeError& failure) { if(failure.number!=3265) throw; }
            bool mainView=false;
            { QSqlQuery schema(db_);
                if(!schema.exec("SELECT name FROM main.sqlite_schema WHERE type='view'")) queryFailure(schema);
                while(schema.next()) if(schema.value(0).toString().compare(name,Qt::CaseInsensitive)==0) mainView=true;
                if(schema.lastError().isValid()) queryFailure(schema);
            }
            const bool managedView=!mainView && !db_.tables(QSql::Tables).contains(name,Qt::CaseInsensitive)
                && db_.tables(QSql::Views).contains(name,Qt::CaseInsensitive)
                && db_.driver()->property("la_query_database").toString()==db_.databaseName()
                && db_.driver()->property("la_query_views").toStringList().contains(name,Qt::CaseInsensitive);
            if(exists || (db_.tables(QSql::AllTables).contains(name,Qt::CaseInsensitive) && !managedView))
                throw VbaRuntimeError(3012,"DAO: QueryDef name already exists");
            query.prepare("INSERT INTO main._la_objects(kind,name,definition) VALUES('query',?,?)");
            query.addBindValue(name); query.addBindValue(QString::fromUtf8(QJsonDocument(QJsonObject{{"sql",source}}).toJson(QJsonDocument::Compact)));
            if(!query.exec()) queryFailure(query); query.finish();
            if(!query.exec("RELEASE "+savepoint)) queryFailure(query);
            ++generation; object->namedGeneration_=generation;
            completed=true; return VbaValue::reference(std::move(object));
        }
        if (key == "openrecordset") {
            if(args.empty() || args.size()>4) throw VbaRuntimeError(450,"DAO: Database OpenRecordset requires Name and at most three optional arguments");
            const auto source = text(args[0].asText());
            const bool physical=nativeTableNames(db_).contains(source,Qt::CaseInsensitive);const int mode=nativeRecordsetMode(args,1,physical ? 1 : 2);
            const bool readOnly=nativeRecordsetReadOnly(args,2,mode);
            if (db_.tables().contains(source,Qt::CaseInsensitive)) {if(mode==1 && !physical) throw VbaRuntimeError(3251,"DAO: Table-type Recordset requires a physical main user table");return std::make_shared<Recordset>(db_,source,mode==4,QMap<QString,QVariant>{},AccessQueryPlan{},mode,readOnly)->registerNativeCursor();}
            if(mode==1) throw VbaRuntimeError(3251,"DAO: Table-type Recordset requires a physical table");
            const bool inlineQuery=source.trimmed().startsWith("SELECT ",Qt::CaseInsensitive)||source.trimmed().startsWith("TRANSFORM ",Qt::CaseInsensitive);bool ownedQuery=false;
            const auto sql=inlineQuery?source:accessQuerySource(db_,source,nullptr,&ownedQuery);
            const auto plan = compileAccessQuery(sql);
            require(plan.sql.trimmed().startsWith("SELECT ",Qt::CaseInsensitive),"DAO: SELECT required");
            auto cursor=std::make_shared<Recordset>(db_,plan.sql,mode==4,bindAccessQueryParameters(plan,{}),plan,mode,readOnly,std::nullopt,false,nullptr,nullptr,(inlineQuery||ownedQuery)&&!readOnly&&mode==2&&plan.parameters.isEmpty());
            cursor->retainOpeningName(source==sql ? source.left(256) : source);
            return cursor->registerNativeCursor();
        }
        if (key == "execute") {
            require(args.size() == 1 || (args.size() == 2 && args[1].asNumber() == 128), "DAO: Execute arguments unsupported");
            const auto plan = compileAccessQuery(text(args[0].asText()));
            refreshAccessMakeTableViews(db_,plan);
            affected_=executeAction(db_,plan,bindAccessQueryParameters(plan,{}));
            return {};
        }
        if (key=="recordsaffected" && args.empty()) return longCount(affected_);
        throw std::runtime_error("DAO: Database member unsupported");
    }
    void assignIndexedMember(std::string_view name,const std::vector<VbaValue>& args,const VbaValue& value) override {
        if(lower(name)!="properties" || args.size()!=1)throw VbaRuntimeError(438,"DAO: Indexed database property assignment unsupported");
        member("Properties",args).object->assign("Value",value);
    }
    void assign(std::string_view name,const VbaValue& value) override {
        workspace_->check();const auto key=lower(name);
        if(key=="updatable" || key=="name" || key=="connect" || key=="transactions" || key=="recordsaffected")
            throw VbaRuntimeError(383,"DAO: Native Database metadata is read-only");
        VbaObject::assign(name,value);
    }
private:
    QSqlDatabase db_;
    std::weak_ptr<TableDefinitions> tableDefinitions_;
    std::weak_ptr<VbaObject> relations_,recordsets_,properties_;
    std::shared_ptr<VbaObject> queryDefinitions_;
    std::shared_ptr<WorkspaceState> workspace_;
    qlonglong affected_{};
};
class SingletonDaoCollection final : public VbaObject {
public:
    SingletonDaoCollection(std::shared_ptr<VbaObject> object,QString name,std::string_view type):object_(std::move(object)),name_(std::move(name)),type_(type) {}
    std::string_view className() const override { return type_; }
    bool isNativeType(std::string_view type) const override { return type.starts_with("dao.") && type.substr(4)==lower(className()); }
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        const auto key=lower(name);
        if (key=="count" && args.empty()) { (void)object_->member("Name",{}); return VbaValue::integer(1); }
        if (key=="item") return defaultMember(args,true);
        throw VbaRuntimeError(3251,"DAO: Collection member unsupported");
    }
    VbaValue defaultMember(const std::vector<VbaValue>& args,bool) override {
        if (args.size()!=1) throw VbaRuntimeError(450,"DAO: Collection requires one index");
        const auto value=scalarVbaValue(args[0]);
        if (value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Invalid Null index");
        if (value.kind==VbaValue::Kind::Text) {
            if (text(value.asText()).compare(name_,Qt::CaseInsensitive)!=0) throw VbaRuntimeError(3265,"DAO: Collection item unavailable");
        } else if (sqlFieldValue(value,"INTEGER").toLongLong()!=0) throw VbaRuntimeError(3265,"DAO: Collection item unavailable");
        // Validate the underlying connection before returning an item.
        (void)object_->member("Name",{}); return VbaValue::reference(object_);
    }
    VbaValue item(std::string_view name) override { return defaultMember({VbaValue::string(std::string(name))},true); }
    std::vector<VbaValue> enumerate() override { (void)object_->member("Name",{}); return {VbaValue::reference(object_)}; }
private:
    std::shared_ptr<VbaObject> object_;
    QString name_;
    std::string_view type_;
};
class Workspace final : public VbaObject {
public:
    std::string_view className() const override { return "Workspace"; }
    bool isNativeType(std::string_view type) const override { return type.starts_with("dao.") && type.substr(4)==lower(className()); }
    explicit Workspace(QSqlDatabase db):db_(std::move(db)),state_(workspaceState(db_)) {}
    VbaValue defaultMember(const std::vector<VbaValue>& args,bool) override { return databases()->defaultMember(args,true); }
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        state_->check(); const auto key=lower(name);
        if (key=="name" && args.empty()) return VbaValue::string("#Default Workspace#");
        if (key=="databases") { auto collection=databases(); return args.empty() ? VbaValue::reference(collection) : collection->defaultMember(args,true); }
        if (key=="begintrans" || key=="rollback") {
            if (!args.empty()) throw VbaRuntimeError(450,"DAO: Transaction method takes no arguments");
            if (key=="begintrans") state_->begin(); else state_->rollback(); return {};
        }
        if (key=="committrans") {
            if (args.size()>1) throw VbaRuntimeError(450,"DAO: CommitTrans arguments unsupported");
            if (!args.empty()) {
                const auto flags=sqlFieldValue(scalarVbaValue(args[0]),"INTEGER");
                if (args[0].kind==VbaValue::Kind::Null || flags.isNull()) throw VbaRuntimeError(94,"DAO: Invalid Null commit flags");
                if (flags.toLongLong()==1) throw VbaRuntimeError(3251,"DAO: Forced OS flush unsupported");
                if (flags.toLongLong()!=0) throw VbaRuntimeError(5,"DAO: Invalid commit flags");
            }
            state_->commit(); return {};
        }
        throw VbaRuntimeError(3251,"DAO: Workspace member unsupported");
    }
private:
    std::shared_ptr<VbaObject> databases() {
        state_->check(); auto value=databases_.lock();
        if (!value) {
            auto database=state_->database.lock();
            if (!database) { database=makeDaoDatabase(db_); state_->database=database; }
            value=std::make_shared<SingletonDaoCollection>(database,db_.databaseName(),"Databases"); databases_=value;
        }
        return value;
    }
    QSqlDatabase db_;
    std::shared_ptr<WorkspaceState> state_;
    std::weak_ptr<VbaObject> databases_;
};
class Engine final : public VbaObject {
public:
    std::string_view className() const override { return "DBEngine"; }
    bool isNativeType(std::string_view type) const override { return type.starts_with("dao.") && type.substr(4)==lower(className()); }
    explicit Engine(QSqlDatabase db):db_(std::move(db)),state_(workspaceState(db_)) {}
    VbaValue defaultMember(const std::vector<VbaValue>& args,bool) override { return workspaces()->defaultMember(args,true); }
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        state_->check(); const auto key=lower(name);
        if (key=="workspaces") { auto value=workspaces(); return args.empty() ? VbaValue::reference(value) : value->defaultMember(args,true); }
        if (key=="begintrans" || key=="committrans" || key=="rollback") return workspace()->member(name,args);
        throw VbaRuntimeError(3251,"DAO: DBEngine member unsupported");
    }
private:
    std::shared_ptr<VbaObject> workspace() {
        auto value=state_->workspace.lock();
        if (!value) { value=std::make_shared<Workspace>(db_); state_->workspace=value; }
        return value;
    }
    std::shared_ptr<VbaObject> workspaces() {
        state_->check(); auto value=workspaces_.lock();
        if (!value) { value=std::make_shared<SingletonDaoCollection>(workspace(),"#Default Workspace#","Workspaces"); workspaces_=value; }
        return value;
    }
    QSqlDatabase db_;
    std::shared_ptr<WorkspaceState> state_;
    std::weak_ptr<VbaObject> workspaces_;
};
}
namespace {

// Reconstruct exactly the bounded MDBTools import DDL, rather than replaying
// a free-form SQLite schema string or reclassifying imported Currency/Decimal
// as native REAL fields. The original source catalogue stays untouched.
ImportedPhysicalTableCopy importedPhysicalTableCopy(QSqlDatabase db,const QString& table,const QString& destination,
        const QVector<TableSchemaColumn>& columns,const QVector<NativeIndexData>& indexes,const QString& metadata,const QString& renameFrom,const QString& renameTo) {
    const auto parsed=QJsonDocument::fromJson(metadata.toUtf8());
    if(!parsed.isArray()||parsed.array().size()!=columns.size())throw VbaRuntimeError(3251,"DAO: Imported copy requires complete field metadata");
    QStringList definitions,targetDefinitions,primary,targetPrimary;int renamedCounterFields=0;QJsonArray copiedMetadata;std::optional<AccessSourceIndex> pk;
    for(const auto& item:indexes)if(item.source.kind==1) {
        if(pk)throw VbaRuntimeError(3251,"DAO: Imported primary index ambiguous");
        pk=item.source;
    }
    const bool descendingSingle=pk&&pk->columns.size()==1&&pk->descending.front();
    const auto fields=parsed.array();
    const auto decimalShapes=checkedDecimalOperationShapes(db,table,columns);
    int ordinal=0;
    for(const auto& column:columns) {
        auto field=fields[ordinal++].toObject();
        const auto origin=field.value("source_origin").toString(),storage=field.value("sqlite_type").toString();
        const auto type=field.value("source_type").toString();const bool counter=column.generatorAttributes==17;
        const auto targetName=column.name==renameFrom?renameTo:column.name;
        if(targetName!=column.name){if(!counter||targetName.isEmpty())throw VbaRuntimeError(3251,"DAO: Physical rename proof accepts only a managed Long counter");++renamedCounterFields;}
        if(field.value("name").toString()!=column.name||column.nativeAttributes||
           (origin!="MDBTOOLS_ACCESS"&&origin!="MDBTOOLS_MYSQL")||
           !QSet<int>{1,2,3,4,5,6,7,8,10,11,12,15,20}.contains(column.sourceType)||
           !QSet<QString>{"TEXT","INTEGER","REAL","BLOB","CURRENCY_TICKS","DECIMAL_EXACT"}.contains(storage)||
           (!counter&&storage!=column.physicalType)||(counter&&(storage!="INTEGER"||column.physicalType!="INT"||type!="INT"||column.sourceType!=4))||
           !field.value("auto_number").isBool()||field.value("auto_number").toBool()!=counter||
           !field.value("auto_number_native").isBool()||field.value("auto_number_native").toBool()!=counter||
           !field.value("required").isBool()||!field.value("has_default").isBool()||
           column.name.compare("rowid",Qt::CaseInsensitive)==0||column.name.compare("_rowid_",Qt::CaseInsensitive)==0||column.name.compare("oid",Qt::CaseInsensitive)==0)
            throw VbaRuntimeError(3251,"DAO: Imported table copy requires proven standalone fields and managed Long generators");
        const auto capacity=field.value("source_size").toInt(-1),precision=field.value("source_precision").toInt(-1),scale=field.value("source_scale").toInt(-1);
        if(capacity!=column.sourceSize||precision<0||scale<0||capacity<0||capacity>255||
            (capacity>0&&(type!="VARCHAR"||origin!="MDBTOOLS_MYSQL"||storage!="TEXT")))
            throw VbaRuntimeError(3251,"DAO: Imported text or numeric shape unproven");
        if(storage=="DECIMAL_EXACT") {
            if(!decimalShapes.contains(column.name.toCaseFolded())||decimalShapes.value(column.name.toCaseFolded())!=qMakePair(precision,scale))
                throw VbaRuntimeError(3251,"DAO: Imported Decimal shape changed");
        }else if(precision||scale)throw VbaRuntimeError(3251,"DAO: Unexpected imported Decimal shape");
        const auto keyOrder=field.value("primary_key_order").toInt(-1);
        const auto expectedOrder=pk?pk->columns.indexOf(column.name)+1:0;
        if(keyOrder!=expectedOrder||keyOrder<0)throw VbaRuntimeError(3251,"DAO: Imported primary key order changed");
        for(const auto* prop:{"source_required","source_allow_zero_length"})
            if(field.contains(prop)&&!field.value(prop).isBool())throw VbaRuntimeError(3251,"DAO: Imported field constraint metadata invalid");
        auto def=quote(column.name)+" "+(counter?QString("INT"):storage);
        if(descendingSingle&&keyOrder)def+=" PRIMARY KEY DESC";
        const bool hasDefault=field.value("has_default").toBool();
        const auto sourceDefault=field.value("source_default"),defaultSql=field.value("default_sql");
        if(!sourceDefault.isString()||!defaultSql.isString()||(!counter&&hasDefault!=column.hasDefault))
            throw VbaRuntimeError(3251,"DAO: Imported default metadata differs from storage");
        QString targetDef;
        if(counter) {
            if(hasDefault||!column.hasDefault||!sourceDefault.toString().isEmpty()||!defaultSql.toString().isEmpty()||(descendingSingle&&keyOrder))
                throw VbaRuntimeError(3251,"DAO: Imported managed Long default metadata unproven");
            targetDef=quote(targetName)+" INT DEFAULT ("+accessCounterDefault(destination,targetName)+")";
            def+=" DEFAULT ("+accessCounterDefault(table,column.name)+")";
        }else if(hasDefault) {
            const auto checked=accessLiteralDefaultSql(sourceDefault.toString());
            if(!checked||*checked!=defaultSql.toString())throw VbaRuntimeError(3251,"DAO: Imported default literal unproven");
            auto stored=*checked;
            if(storage=="CURRENCY_TICKS"&&stored!="NULL") {
                const auto ticks=accessCurrencyLiteralTicks(stored);
                if(!ticks)throw VbaRuntimeError(3251,"DAO: Imported Currency default unproven");
                stored=QString::number(*ticks);
            }
            if(storage=="DECIMAL_EXACT"&&stored!="NULL") {
                const auto decimal=decimalLiteral(stored.toStdString());
                if(!decimalFitsField(decimal,precision,scale))throw VbaRuntimeError(3251,"DAO: Imported Decimal default unproven");
                const auto encoded=decimalSqlKey(decimal);
                stored="X'"+QString::fromLatin1(QByteArray(reinterpret_cast<const char*>(encoded.data()),encoded.size()).toHex())+"'";
            }
            def+=" DEFAULT "+stored;
        }else if(!sourceDefault.toString().isEmpty()||!defaultSql.toString().isEmpty())
            throw VbaRuntimeError(3251,"DAO: Imported default metadata is inconsistent");
        if(!counter)targetDef=def;
        QString constraints;
        if(storage=="DECIMAL_EXACT")constraints+=" CHECK (linaccess_jet_decimal_field_valid("+quote(column.name)+","+QString::number(precision)+","+QString::number(scale)+"))";
        if(storage=="CURRENCY_TICKS")constraints+=" CHECK (typeof("+quote(column.name)+") IN ('integer','null'))";
        if(field.value("required").toBool()||field.value("source_required").toBool()||keyOrder||counter)constraints+=" NOT NULL";
        if(field.contains("source_allow_zero_length")&&!field.value("source_allow_zero_length").toBool())constraints+=" CHECK (linaccess_jet_nonempty_text("+quote(column.name)+"))";
        if(capacity>0)constraints+=" CHECK (linaccess_jet_text_capacity("+quote(column.name)+","+QString::number(capacity)+"))";
        definitions.append(def+constraints);targetDefinitions.append(targetDef+constraints);
        for(const auto* property:{"source_format_id","source_caption_id","source_description_id"})
            if(field.contains(property))field.insert(property,QUuid::createUuid().toString(QUuid::WithoutBraces));
        if(targetName!=column.name)field.insert("name",targetName);copiedMetadata.append(field);
    }
    if(pk&&!descendingSingle) {
        for(int i=0;i<pk->columns.size();++i) {
            const auto direction=pk->descending[i]?" DESC":" ASC";
            primary.append(quote(pk->columns[i])+direction);targetPrimary.append(quote(pk->columns[i]==renameFrom?renameTo:pk->columns[i])+direction);
        }
        definitions.append("PRIMARY KEY ("+primary.join(',')+")");targetDefinitions.append("PRIMARY KEY ("+targetPrimary.join(',')+")");
    }
    if((!renameFrom.isEmpty()||!renameTo.isEmpty())&&renamedCounterFields!=1)throw VbaRuntimeError(3251,"DAO: Counter field rename identity incomplete");
    const auto expectedSql="CREATE TABLE "+quote(table)+" ("+definitions.join(',')+")";
    QSqlQuery proof(db);proof.prepare("SELECT sql FROM main.sqlite_schema WHERE type='table' AND name=?");proof.addBindValue(table);
    if(!proof.exec()||!proof.next())queryFailure(proof);const auto actual=proof.value(0).toString();
    if(proof.next()||(actual!=expectedSql&&!equivalentNativeSchemaSql(actual,expectedSql)))throw VbaRuntimeError(3251,"DAO: Imported physical table schema does not match its declarations");proof.finish();
    return {"CREATE TABLE "+quote(destination)+" ("+targetDefinitions.join(',')+")",QString::fromUtf8(QJsonDocument(copiedMetadata).toJson(QJsonDocument::Compact))};
}
}
QString copyNativeTable(QSqlDatabase db,const QString& requested,const QString& destination) {
    auto workspace=workspaceState(db);workspace->check();checkReservedCounterSchemaAction(db);
    if(destination.isEmpty() || destination.trimmed()!=destination || destination.size()>64 || !destination.isValidUtf16() || destination.contains(QChar(0)) ||
       destination.startsWith("_la_",Qt::CaseInsensitive) || destination.startsWith("sqlite_",Qt::CaseInsensitive))
        throw VbaRuntimeError(5,"DAO: Invalid destination table name");
    QString table;for(const auto& name:nativeTableNames(db)) if(name.compare(requested,Qt::CaseInsensitive)==0) {if(!table.isEmpty()) throw VbaRuntimeError(5,"DAO: Source table name ambiguous");table=name;}
    if(table.isEmpty()) throw VbaRuntimeError(3078,"DAO: Source table not found");
    refuseAceSnapshotMutation(db,table);
    QSqlQuery query(db);const auto savepoint="la_table_copy_"+QUuid::createUuid().toString(QUuid::Id128);
    if(!query.exec("SAVEPOINT "+savepoint)) queryFailure(query);bool completed=false;
    const auto rollback=qScopeGuard([&] {if(!completed) {query.finish();query.exec("ROLLBACK TO "+savepoint);query.exec("RELEASE "+savepoint);}});
    for(const auto* schema:{"main.sqlite_schema","temp.sqlite_schema"}) {
        query.prepare(QString("SELECT 1 FROM ")+schema+" WHERE name=? COLLATE NOCASE");query.addBindValue(destination);
        if(!query.exec()) queryFailure(query);if(query.next()) throw VbaRuntimeError(3010,"DAO: Destination table or view already exists");query.finish();
    }
    // A deleted/recreated or externally edited name must not inherit stale
    // field/index/counter metadata, including a step on an otherwise empty
    // destination. All catalog writes below are exclusive.
    for(const auto* storage:{"_la_table_schema","_la_access_indexes","_la_counter32_sequences","_la_counter32_steps","_la_counter_sequences","_la_table_validation"}) if(db.tables().contains(storage,Qt::CaseInsensitive)) {
        query.prepare("SELECT 1 FROM main."+quote(storage)+" WHERE table_name=? COLLATE NOCASE");query.addBindValue(destination);
        if(!query.exec()) queryFailure(query);if(query.next()) throw VbaRuntimeError(3251,"DAO: Destination has orphaned table metadata");query.finish();
    }
    for(const auto* catalog:{"_la_objects","_la_access_artifacts"}) if(db.tables().contains(catalog,Qt::CaseInsensitive)) {
        if(!query.exec(QString("SELECT name FROM main.")+quote(catalog)+" WHERE kind='query'")) queryFailure(query);
        while(query.next()) if(query.value(0).toString().compare(destination,Qt::CaseInsensitive)==0) throw VbaRuntimeError(3010,"DAO: Destination conflicts with a saved query");
        if(query.lastError().isValid()) queryFailure(query);query.finish();
    }
    const auto columns=readTableSchemaColumns(db,table);const auto indexes=readNativeIndexCatalog(db,table);
    const bool native=std::all_of(columns.cbegin(),columns.cend(),[](const auto& column){return column.nativeAttributes.has_value()&&column.required.has_value();});
    QStringList names,counters;for(const auto& column:columns) {
        if(!native&&column.nativeAttributes)throw VbaRuntimeError(3251,"DAO: Mixed imported and native field copy is not yet supported");
        names.append(column.name);if((column.nativeAttributes&&(*column.nativeAttributes&16))||(!native&&column.generatorAttributes==17))counters.append(column.name);
    }
    QSet<QString> declared;for(const auto& name:counters) declared.insert(name.toCaseFolded());
    if(jetLongAccessColumns(db,table)!=declared || generatedAccessColumns(db,table)!=declared)
        throw VbaRuntimeError(3251,"DAO: Native copy requires proven managed Long AutoNumber columns");
    verifyNativeCopyCounterTriggers(db,table,counters);
    auto relationships=std::make_shared<NativeRelationCatalog>(db);
    for(const auto& relation:relationships->read(table))
        if(relation.parent.compare(table,Qt::CaseInsensitive)==0 || relation.child.compare(table,Qt::CaseInsensitive)==0)
            throw VbaRuntimeError(3251,"DAO: Copy of a relationship-bearing table is not yet supported; no relationship is silently omitted");
    const auto metadata=[&](const QString& storage) {
        query.prepare("SELECT definition FROM main."+quote(storage)+" WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);
        if(!query.exec() || !query.next()) throw VbaRuntimeError(3251,"DAO: Native metadata unavailable");
        const auto value=query.value(0).toString();if(query.next()) throw VbaRuntimeError(3251,"DAO: Native metadata ambiguous");query.finish();return value;
    };
    const auto fields=metadata("_la_table_schema");
    const auto imported=native ? std::optional<ImportedPhysicalTableCopy>{} : std::optional<ImportedPhysicalTableCopy>{importedPhysicalTableCopy(db,table,destination,columns,indexes,fields)};
    auto indexMetadata=QJsonDocument::fromJson(metadata("_la_access_indexes").toUtf8()).object();indexMetadata.insert("source_table",destination);
    const auto indexDefinition=QString::fromUtf8(QJsonDocument(indexMetadata).toJson(QJsonDocument::Compact));
    (void)checkedAccessSourceIndexes(indexDefinition.toUtf8(),names);
    QMap<QString,qint32> frontiers,steps;QMap<QString,qlonglong> legacyFrontiers;
    if(db.tables().contains("_la_counter_sequences")) {
        query.prepare("SELECT column_name,value,typeof(value) FROM main._la_counter_sequences WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);
        if(!query.exec())queryFailure(query);
        while(query.next()) {
            const auto column=query.value(0).toString();const auto value=query.value(1).toLongLong();
            if(native||!counters.contains(column)||legacyFrontiers.contains(column)||query.value(2).toString()!="integer"||value<0)
                throw VbaRuntimeError(3251,"DAO: Imported legacy counter witness invalid");
            legacyFrontiers.insert(column,value);
        }
        if(query.lastError().isValid())queryFailure(query);query.finish();
    }
    for(const auto& column:counters) {
        const auto state=currentAccessCounterReservation(db,{table,column,0,false,true});
        if(state.value<std::numeric_limits<qint32>::min() || state.value>std::numeric_limits<qint32>::max()) throw VbaRuntimeError(3251,"DAO: Invalid stored AutoNumber frontier");
        frontiers.insert(column,static_cast<qint32>(state.value));
    }
    if(db.tables().contains("_la_counter32_steps")) {
        query.prepare("SELECT column_name,increment,typeof(increment) FROM main._la_counter32_steps WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);
        if(!query.exec()) queryFailure(query);
        while(query.next()) {
            const auto column=query.value(0).toString(),type=query.value(2).toString();const auto step=query.value(1).toLongLong();
            if(!frontiers.contains(column) || steps.contains(column) || type!="integer" || step<1 || step>std::numeric_limits<qint32>::max())
                throw VbaRuntimeError(3251,"DAO: Invalid stored AutoNumber step");
            steps.insert(column,static_cast<qint32>(step));
        }
        if(query.lastError().isValid()) queryFailure(query);query.finish();
    }
    // A native physical copy preserves row identity and exact storage,
    // including the stored allocator frontier even if high IDs were deleted.
    const auto digest=nativeTableValueDigest(db,table,names);
    const auto generation=workspace->tableGenerations.value(destination.toCaseFolded());
    if(generation==std::numeric_limits<quint64>::max()) throw VbaRuntimeError(6,"DAO: Table generation overflow");
    if(imported) {
        installJetSqlFunctions(db);
        if(!query.exec(imported->targetSql))queryFailure(query);
        QStringList projection{"rowid"};for(const auto& name:names)projection.append(quote(name));
        const auto list=projection.join(',');
        {SqliteExecutionBudget budget(db,100000000,30000);
         if(!query.exec("INSERT INTO main."+quote(destination)+" ("+list+") SELECT "+list+" FROM main."+quote(table)+" ORDER BY rowid"))queryFailure(query);}
        query.finish();
    }else rebuildNativeRelationTable(db,table,{},{},{},{},destination,{},{},destination);
    for(const auto& item:indexes) if(item.source.kind!=1) {
        const auto& index=item.source;QStringList keys;for(int i=0;i<index.columns.size();++i) keys.append(quote(index.columns[i])+(index.descending[i] ? " DESC" : " ASC"));
        if(!query.exec(nativeSecondaryIndexSql(destination,index))) queryFailure(query);
    }
    for(const auto& pair:QList<QPair<QString,QString>>{{"_la_table_schema",imported?imported->metadata:fields},{"_la_access_indexes",indexDefinition}}) {
        query.prepare("INSERT INTO main."+quote(pair.first)+"(table_name,definition) VALUES(?,?)");query.addBindValue(destination);query.addBindValue(pair.second);if(!query.exec()) queryFailure(query);
    }
    for(auto it=legacyFrontiers.cbegin();it!=legacyFrontiers.cend();++it) {
        createAccessCounter(db,destination,it.key());
        query.prepare("UPDATE main._la_counter_sequences SET value=? WHERE table_name=? AND column_name=?");query.addBindValue(it.value());query.addBindValue(destination);query.addBindValue(it.key());
        if(!query.exec()||query.numRowsAffected()!=1)queryFailure(query);
    }
    for(const auto& column:counters) {createJetLongCounter(db,destination,column,frontiers.value(column));protectAccessCounterUpdates(db,destination,column);}
    for(auto step=steps.cbegin();step!=steps.cend();++step) {
        query.prepare("INSERT INTO main._la_counter32_steps VALUES(?,?,?)");query.addBindValue(destination);query.addBindValue(step.key());query.addBindValue(step.value());if(!query.exec()) queryFailure(query);
    }
    writeNativeRecordRule(db,destination,readNativeRecordRule(db,table));
    copyDatasheetPageCatalog(db,"table",table,destination);
    if(nativeTableValueDigest(db,destination,names)!=digest || nativeTableValueDigest(db,table,names)!=digest) throw VbaRuntimeError(3251,"DAO: Native table copy changed row values or identities");
    const auto targetColumns=readTableSchemaColumns(db,destination);const auto targetIndexes=readNativeIndexCatalog(db,destination);
    if(imported) {
        (void)importedPhysicalTableCopy(db,destination,table,targetColumns,targetIndexes,imported->metadata);
    }
    verifyNativeCopyCounterTriggers(db,destination,counters);checkNativeForeignKeys(db);
    for(const auto& column:counters) if(currentAccessCounterReservation(db,{destination,column,0,false,true}).value!=frontiers.value(column) ||
        currentAccessCounterReservation(db,{table,column,0,false,true}).value!=frontiers.value(column)) throw VbaRuntimeError(3251,"DAO: Native table copy changed counter frontier");
    for(auto it=legacyFrontiers.cbegin();it!=legacyFrontiers.cend();++it)
        if(currentAccessCounterReservation(db,{table,it.key(),0,false,false}).value!=it.value()||currentAccessCounterReservation(db,{destination,it.key(),0,false,false}).value!=it.value())
            throw VbaRuntimeError(3251,"DAO: Imported legacy counter witness changed");
    query.finish();if(!query.exec("RELEASE "+savepoint)) queryFailure(query);completed=true;workspace->tableGenerations[destination.toCaseFolded()]=generation+1;
    return destination;
}

bool nativeFieldHasExactCurrencyStorage(QSqlDatabase db,const QString& table,const QString& field) {
    workspaceState(db)->check();for(const auto& column:readTableSchemaColumns(db,table)) if(column.name.compare(field,Qt::CaseInsensitive)==0) return exactNativeCurrencyColumn(db,table,column);return false;
}
bool nativeFieldHasExactDecimalRelationStorage(QSqlDatabase db,const QString& table,const QString& field) {
    workspaceState(db)->check();for(const auto& column:readTableSchemaColumns(db,table)) if(column.name.compare(field,Qt::CaseInsensitive)==0) return nativeDecimalRelationShape(db,table,column).has_value();return false;
}
bool nativeFieldHasCanonicalDateStorage(QSqlDatabase db,const QString& table,const QString& field) {
    workspaceState(db)->check();for(const auto& column:readTableSchemaColumns(db,table)) if(column.name.compare(field,Qt::CaseInsensitive)==0) return canonicalNativeDateColumn(db,table,column);return false;
}
void appendDesignerDecimalField(const std::shared_ptr<VbaObject>& detachedTable,const QString& name,int precision,int scale,bool required,const QString& defaultSource) {
    const auto table=std::dynamic_pointer_cast<DetachedTableDefinition>(detachedTable);
    if(!table||defaultSource.size()>255)throw VbaRuntimeError(3251,"Native Decimal designer requires a valid detached table/default");
    table->appendDesignerDecimal(name,precision,scale,required,defaultSource);
}
void appendDesignerDecimalFieldToExisting(QSqlDatabase db,const QString& requested,const QString& name,int precision,int scale,bool required,const QString& defaultSource,const QString& validationRule,const QString& validationText) {
    auto workspace=workspaceState(db);workspace->check();
    if(defaultSource.size()>255)throw VbaRuntimeError(3251,"Native Decimal default exceeds the designer limit");
    QString table;for(const auto& candidate:nativeTableNames(db))if(candidate.compare(requested,Qt::CaseInsensitive)==0){if(!table.isEmpty())throw VbaRuntimeError(3251,"Decimal table name ambiguous");table=candidate;}
    if(table.isEmpty())throw VbaRuntimeError(3265,"Decimal destination table unavailable");
    auto owner=std::make_shared<DetachedTableState>();owner->db=db;owner->workspace=workspace;owner->name=table;owner->existing=std::make_shared<TableDefinition>(db,table);
    auto field=std::make_shared<DetachedField>(owner,name,20,0);
    field->designerDecimalShape_=QPair<int,int>{precision,scale};field->required_=required;field->default_=canonicalDecimalDefault(defaultSource,*field->designerDecimalShape_);
    if(!validationText.isEmpty())field->assign("ValidationText",VbaValue::string(validationText.toStdString()));
    if(!validationRule.isEmpty())field->assign("ValidationRule",VbaValue::string(validationRule.toStdString()));
    (void)field->definition();
    mutateExistingTableField(db,table,VbaValue::reference(field),false);
}
QMap<QString,QPair<int,int>> nativeTableDecimalTypes(QSqlDatabase db,const QString& requested) {
    workspaceState(db)->check();QString table;for(const auto& name:nativeTableNames(db)) if(name.compare(requested,Qt::CaseInsensitive)==0) {table=name;break;}if(table.isEmpty()) return {};
    return checkedDecimalStorage(db,table,readTableSchemaColumns(db,table));
}
QSet<QString> nativeFieldValidationStrictNulls(QSqlDatabase db,const QString& table) {
    QSet<QString> strict;for(const auto& column:readTableSchemaColumns(db,table))if(column.validationStrictNull)strict.insert(column.name.toCaseFolded());return strict;
}
void updateNativeFieldLookup(QSqlDatabase db,const QString& requestedTable,const QString& requestedField,const std::optional<QJsonObject>& configuration) {
    const auto workspace=workspaceState(db);workspace->check();
    if(!connectionUpdatable(db))throw VbaRuntimeError(3027,"DAO: Database is read-only");
    QString table;for(const auto& name:nativeTableNames(db))if(name.compare(requestedTable,Qt::CaseInsensitive)==0){if(!table.isEmpty())throw VbaRuntimeError(3251,"DAO: Lookup table ambiguous");table=name;}
    if(table.isEmpty())throw VbaRuntimeError(3265,"DAO: Lookup table unavailable");
    const auto version=nativeSchemaVersion(db),generation=workspace->tableGenerations.value(table.toCaseFolded());
    std::optional<TableSchemaColumn> selected;
    for(const auto& column:readTableSchemaColumns(db,table))if(column.name.compare(requestedField,Qt::CaseInsensitive)==0){if(selected)throw VbaRuntimeError(3251,"DAO: Lookup field ambiguous");selected=column;}
    if(!selected)throw VbaRuntimeError(3265,"DAO: Lookup field unavailable");
    if(!selected->nativeAttributes || (*selected->nativeAttributes&16) || (selected->sourceType!=2&&selected->sourceType!=3&&selected->sourceType!=4&&selected->sourceType!=10))
        throw VbaRuntimeError(383,"DAO: Lookup authoring requires an owned non-generated Text or Integer field");
    if(configuration){
        try{(void)checkedNativeLookupPresentation(*configuration);}catch(const std::exception&){throw VbaRuntimeError(3251,"DAO: Lookup configuration is unsupported");}
        if(!nativeTableLookup(db,*configuration,selected->type))throw VbaRuntimeError(3251,"DAO: Lookup source or configuration is unsupported");
    }
    if(selected->sourcePresentation==configuration)return;
    const auto identity=configuration?QUuid::createUuid().toString(QUuid::WithoutBraces):QString{};
    QSqlQuery query(db);const auto savepoint="la_lookup_"+QUuid::createUuid().toString(QUuid::Id128);
    if(!query.exec("SAVEPOINT "+savepoint))queryFailure(query);
    bool complete=false;const auto rollback=qScopeGuard([&]{if(!complete){query.exec("ROLLBACK TO "+savepoint);query.exec("RELEASE "+savepoint);}});
    if(version!=nativeSchemaVersion(db)||generation!=workspace->tableGenerations.value(table.toCaseFolded()))throw VbaRuntimeError(3420,"DAO: Lookup field changed before update");
    query.prepare("SELECT definition FROM main._la_table_schema WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);
    if(!query.exec()||!query.next())throw VbaRuntimeError(3251,"DAO: Native lookup metadata unavailable");
    const auto previous=query.value(0);if(query.next())throw VbaRuntimeError(3251,"DAO: Native lookup metadata ambiguous");query.finish();
    auto fields=QJsonDocument::fromJson(previous.toByteArray()).array();bool found=false;
    for(int i=0;i<fields.size();++i){auto object=fields[i].toObject();if(object.value("name").toString()!=selected->name)continue;
        if(found||object.value("source_origin")!="DAO_NATIVE")throw VbaRuntimeError(3251,"DAO: Lookup metadata is not an owned field");
        if(configuration){object.insert("native_lookup",*configuration);object.insert("native_lookup_id",identity);}
        else {object.remove("native_lookup");object.remove("native_lookup_id");}
        fields[i]=object;found=true;
    }
    if(!found)throw VbaRuntimeError(3420,"DAO: Lookup field metadata missing");
    query.prepare("UPDATE main._la_table_schema SET definition=? WHERE table_name=? COLLATE NOCASE AND definition=?");
    query.addBindValue(QJsonDocument(fields).toJson(QJsonDocument::Compact));query.addBindValue(table);query.addBindValue(previous);
    if(!query.exec()||query.numRowsAffected()!=1)throw VbaRuntimeError(3197,"DAO: Lookup metadata changed during update");
    bool checked=false;for(const auto& column:readTableSchemaColumns(db,table))if(column.name==selected->name){
        if(checked||column.sourcePresentation!=configuration||column.presentationIdentity!=identity)throw VbaRuntimeError(3251,"DAO: Lookup readback mismatch");checked=true;
    }
    if(!checked)throw VbaRuntimeError(3420,"DAO: Lookup field unavailable after update");
    if(!query.exec("RELEASE "+savepoint))queryFailure(query);complete=true;
}
QMap<QString,NativeFieldDisplayProperties> nativeTableFieldDisplayProperties(QSqlDatabase db,const QString& requested) {
    workspaceState(db)->check();QString table;for(const auto& name:nativeTableNames(db)) if(name.compare(requested,Qt::CaseInsensitive)==0) {table=name;break;}if(table.isEmpty()) return {};QMap<QString,NativeFieldDisplayProperties> result;for(const auto& field:readTableSchemaColumns(db,table)) if(field.nativeAttributes || field.sourceDisplayProven) result.insert(field.name.toCaseFolded(),{field.caption,field.description,field.nativeAttributes.has_value(),field.format,field.sourcePresentation,
            field.nativeAttributes&&nativeNumericPresentationAllowed(field.sourceType,*field.nativeAttributes)?std::optional<int>{field.nativeDecimalPlaces.value_or(255)}:
            (field.sourcePresentation&&field.sourcePresentation->value("decimalplaces").isDouble()?std::optional<int>{field.sourcePresentation->value("decimalplaces").toInt(-1)}:std::optional<int>{}),field.nativeInputMask});return result;
}
std::optional<QString> nativeDateLiteralSql(const QString& expression) {
    auto token=expression.trimmed();if(token.startsWith('=')) token=token.mid(1).trimmed();
    static const QRegularExpression constructor(R"(^(DateSerial|TimeSerial)\s*\(\s*([+-]?[0-9]{1,5})\s*,\s*([+-]?[0-9]{1,5})\s*,\s*([+-]?[0-9]{1,5})\s*\)$)",QRegularExpression::CaseInsensitiveOption);
    if(const auto match=constructor.match(token);match.hasMatch()) {
        // Only a closed deterministic constructor with explicit integer
        // arguments. DateSerial's four-digit year requirement and rollover
        // semantics come from the same existing VBA calendar implementation.
        try {
            std::vector<VbaValue> args;for(int i=2;i<=4;++i)args.emplace_back(VbaValue::longInteger(match.captured(i).toInt()));
            const auto value=vbaCalendarFunction(match.captured(1).toCaseFolded().toStdString(),args);
            return "'"+sqlFieldValue(value,"DATETIME").toString()+"'";
        } catch(const VbaRuntimeError&) {throw VbaRuntimeError(3251,"Native DateSerial/TimeSerial requires valid explicit integer arguments");}
    }
    // Keep existing ISO output unchanged; accept explicitly US numeric
    // date literals and whole-second time literals without a locale guess.
    static const QRegularExpression iso(R"(^#[0-9]{4}-[0-9]{2}-[0-9]{2}(?:[ T][0-9]{2}:[0-9]{2}(?::[0-9]{2})?)?#$)");
    static const QRegularExpression us(R"(^#([0-9]{1,2})/([0-9]{1,2})/([0-9]{4})(?:[ \t]+([0-9]{1,2}):([0-9]{2})(?::([0-9]{2}))?(?:[ \t]+(AM|PM))?)?#$)",QRegularExpression::CaseInsensitiveOption);
    static const QRegularExpression timeOnly(R"(^#([0-9]{1,2}):([0-9]{2})(?::([0-9]{2}))?(?:[ \t]+(AM|PM))?#$)",QRegularExpression::CaseInsensitiveOption);
    const auto clock=[](const QString& hour,const QString& minute,const QString& second,const QString& meridiem) {
        int h=hour.toInt();const int m=minute.toInt(),s=second.isEmpty()?0:second.toInt();
        if(!meridiem.isEmpty()) {
            if(h<1||h>12)throw VbaRuntimeError(3251,"Native Date literal requires a valid 12-hour clock");
            h=h%12+(meridiem.compare("PM",Qt::CaseInsensitive)==0?12:0);
        }
        if(h>23||m>59||s>59)throw VbaRuntimeError(3251,"Native Date literal requires a valid whole-second clock");
        return QString("%1:%2:%3").arg(h,2,10,QChar('0')).arg(m,2,10,QChar('0')).arg(s,2,10,QChar('0'));
    };
    QString normalized;
    if(iso.match(token).hasMatch())normalized=token.mid(1,token.size()-2);
    else if(const auto match=us.match(token);match.hasMatch()) {
        normalized=match.captured(3)+"-"+match.captured(1).rightJustified(2,QChar('0'))+"-"+match.captured(2).rightJustified(2,QChar('0'));
        if(!match.captured(4).isEmpty())normalized+=" "+clock(match.captured(4),match.captured(5),match.captured(6),match.captured(7));
    } else if(const auto match=timeOnly.match(token);match.hasMatch()) {
        normalized="1899-12-30 "+clock(match.captured(1),match.captured(2),match.captured(3),match.captured(4));
    } else return {};
    try {const auto stored=sqlFieldValue(qtFieldValue(normalized,"DATETIME"),"DATETIME").toString();return "'"+stored+"'";}catch(const VbaRuntimeError&) {throw VbaRuntimeError(3251,"Native Date literal requires a valid four-digit-year date or whole-second time");}
}
void changeNativeDecimalFieldShape(QSqlDatabase db,const QString& requested,const QString& requestedField,int precision,int scale) {
    auto workspace=workspaceState(db);workspace->check();
    const QPair<int,int> target{precision,scale};
    if(precision<1||precision>28||scale<0||scale>precision)throw VbaRuntimeError(5,"Invalid Decimal precision/scale");
    QString table;for(const auto& candidate:nativeTableNames(db))if(candidate.compare(requested,Qt::CaseInsensitive)==0){
        if(!table.isEmpty())throw VbaRuntimeError(3251,"Decimal table name ambiguous");table=candidate;
    }
    if(table.isEmpty())throw VbaRuntimeError(3265,"Decimal table unavailable");
    refuseAceSnapshotMutation(db,table);checkReservedCounterSchemaAction(db);
    const auto version=nativeSchemaVersion(db),generation=workspace->tableGenerations.value(table.toCaseFolded());
    NativeSchemaSettings settings(db);settings.begin(false);
    QSqlQuery query(db);const auto savepoint="la_decimal_shape_"+QUuid::createUuid().toString(QUuid::Id128);
    if(!query.exec("SAVEPOINT "+savepoint))queryFailure(query);bool completed=false;
    const auto rollback=qScopeGuard([&]{if(!completed){query.finish();query.exec("ROLLBACK TO "+savepoint);query.exec("RELEASE "+savepoint);}});
    if(version!=nativeSchemaVersion(db)||generation!=workspace->tableGenerations.value(table.toCaseFolded()))
        throw VbaRuntimeError(3420,"Decimal schema changed before edit");
    const auto columns=readTableSchemaColumns(db,table);const auto shapes=checkedDecimalOperationShapes(db,table,columns);
    std::optional<TableSchemaColumn> selected;
    for(const auto& column:columns)if(column.name.compare(requestedField,Qt::CaseInsensitive)==0){selected=column;break;}
    if(!selected||!selected->nativeAttributes||!selected->required||selected->sourceType!=20||
       selected->type!="DECIMAL_EXACT"||!shapes.contains(selected->name.toCaseFolded()))
        throw VbaRuntimeError(3251,"Decimal shape requires an owned exact physical field");
    const auto field=selected->name,key=field.toCaseFolded();
    if(shapes.value(key)==target){
        if(!query.exec("RELEASE "+savepoint))queryFailure(query);completed=true;
        if(!settings.restore())throw VbaRuntimeError(3146,"Decimal schema connection settings could not be restored; reopen project");return;
    }
    const auto relations=NativeRelationCatalog(db).read(table);
    for(const auto& relation:relations)for(const auto& pair:relation.columns)
        if((relation.parent.compare(table,Qt::CaseInsensitive)==0&&pair.first.compare(field,Qt::CaseInsensitive)==0)||
           (relation.child.compare(table,Qt::CaseInsensitive)==0&&pair.second.compare(field,Qt::CaseInsensitive)==0))
            throw VbaRuntimeError(3251,"Remove dependent relations before changing Decimal field capacity");
    // All values and the actual stored default must fit the new shape
    // without rounding. The native ordered key is independent of shape.
    if(selected->hasDefault)(void)canonicalDecimalDefault(nativeStoredFieldDefault(*selected),target);
    QSqlQuery values(db);if(!values.exec("SELECT "+quote(field)+" FROM main."+quote(table)))queryFailure(values);
    qint64 count=0;while(values.next()){
        if(++count>1000000)throw VbaRuntimeError(3251,"Decimal shape migration row bound exceeded");
        const auto raw=values.value(0);if(raw.isNull())continue;
        if(raw.metaType().id()!=QMetaType::QByteArray)throw VbaRuntimeError(3251,"Decimal source key is not exact binary storage");
        (void)sqlDecimalFieldValue(qtFieldValue(raw,"DECIMAL_EXACT"),precision,scale);
    }
    if(values.lastError().isValid())queryFailure(values);values.finish();
    query.prepare("SELECT definition FROM main._la_table_schema WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);
    if(!query.exec()||!query.next())throw VbaRuntimeError(3251,"Decimal metadata unavailable");
    const auto previous=query.value(0);if(query.next())throw VbaRuntimeError(3251,"Decimal metadata ambiguous");query.finish();
    auto metadata=QJsonDocument::fromJson(previous.toByteArray()).array();bool found=false;
    for(int i=0;i<metadata.size();++i){auto object=metadata[i].toObject();
        if(object.value("name").toString().compare(field,Qt::CaseInsensitive)!=0)continue;
        if(found||object.value("source_origin").toString()!="DAO_NATIVE")throw VbaRuntimeError(3251,"Decimal metadata is not owned");
        object.insert("source_precision",precision);object.insert("source_scale",scale);metadata[i]=object;found=true;
    }
    if(!found)throw VbaRuntimeError(3251,"Decimal field metadata missing");
    auto& revision=workspace->tableFieldRevisions[table.toCaseFolded()];if(revision==std::numeric_limits<quint64>::max())throw VbaRuntimeError(6,"DAO: Field schema revision overflow");
    NativeFieldChange change;change.decimalShape=target;
    rebuildNativeRelationTable(db,table,relations,relations,{{key,change}});
    query.prepare("UPDATE main._la_table_schema SET definition=? WHERE table_name=? COLLATE NOCASE AND definition=?");
    query.addBindValue(QJsonDocument(metadata).toJson(QJsonDocument::Compact));query.addBindValue(table);query.addBindValue(previous);
    if(!query.exec()||query.numRowsAffected()!=1)throw VbaRuntimeError(3251,"Decimal metadata changed during migration");
    auto expected=shapes;expected.insert(key,target);
    if(nativeTableDecimalTypes(db,table)!=expected)throw VbaRuntimeError(3251,"Decimal target shape readback failed");
    (void)readNativeIndexCatalog(db,table);(void)NativeRelationCatalog(db).read(table);
    if(!query.exec("RELEASE "+savepoint))queryFailure(query);completed=true;++revision;
    if(!settings.restore())throw DaoStoredSchemaChange("Decimal shape stored; connection settings failed to restore, reopen project");
}
void changeNativeNumericFieldType(QSqlDatabase db,const QString& table,const QString& field,int type) {
    (void)updateNativeFieldPropertiesImpl(db,table,field,{{"datatype",VbaValue::longInteger(type)}});
}
void updateNativeTableValidation(QSqlDatabase db,const QString& table,const QString& rule,const QString& message) {
    // The native designer submits both properties together. A message-only
    // edit must not implicitly reinterpret a historical validation expression.
    const auto previous=readNativeRecordRule(db,table);
    const auto normalized=rule.trimmed();
    setNativeRecordRule(db,table,{normalized,message,normalized==previous.rule?previous.version:3});
}
void updateNativeFieldProperties(QSqlDatabase db,const QString& table,const QString& field,const QMap<QString,VbaValue>& properties) {
    (void)updateNativeFieldPropertiesImpl(db,table,field,properties);
}
void trackAccessCounterReservations(QSqlDatabase db,const QVector<AccessCounterReservation>& reservations) {
    const auto state=workspaceState(db);
    if(state->savepoints.isEmpty()) return;
    for(const auto& reservation:reservations) {
        const auto key=reservation.table+QChar(0)+reservation.column;
        auto& retained=state->counterReservations[key];
        if(reservation.jetLong || retained.table.isEmpty() || reservation.value>retained.value) retained=reservation;
    }
}
QMap<QString,QVariant> nativeTableLiteralDefaults(QSqlDatabase database,const QString& table) {
    workspaceState(database)->check();
    QSqlQuery origin(database); origin.prepare("SELECT name FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE"); origin.addBindValue(table);
    if(!origin.exec()) queryFailure(origin);
    if(!origin.next()) return {};
    const auto canonical=origin.value(0).toString(); origin.finish();
    QSqlQuery shadow(database);
    shadow.prepare("SELECT 1 FROM temp.sqlite_schema WHERE type IN ('table','view') AND (name=? COLLATE NOCASE OR name='_la_table_schema' COLLATE NOCASE)"); shadow.addBindValue(canonical);
    if(!shadow.exec()) queryFailure(shadow);
    if(shadow.next()) throw VbaRuntimeError(3251,"Native defaults have a TEMP shadow"); shadow.finish();
    return literalDefaultValues(database,readTableSchemaColumns(database,canonical));
}
std::optional<QVariant> nativeTableExplicitFieldDefault(QSqlDatabase database,const QString& table,const QString& field) {
    workspaceState(database)->check();
    if(table.isEmpty()||field.isEmpty()||!nativeTableNames(database).contains(table,Qt::CaseInsensitive))return {};
    QSqlQuery shadow(database);shadow.prepare("SELECT 1 FROM temp.sqlite_schema WHERE type IN ('table','view') AND (name=? COLLATE NOCASE OR name='_la_table_schema' COLLATE NOCASE)");shadow.addBindValue(table);
    if(!shadow.exec())queryFailure(shadow);if(shadow.next())throw VbaRuntimeError(3251,"Native defaults have a TEMP shadow");shadow.finish();
    const auto columns=readTableSchemaColumns(database,table);QVector<TableSchemaColumn> selected;
    for(const auto& column:columns)if(column.name.compare(field,Qt::CaseInsensitive)==0)selected.append(column);
    if(selected.size()!=1)return {};
    const auto expression=nativeFieldDefaultExpression(selected.first());
    if(!expression||expression->isEmpty())return {};
    const auto values=literalDefaultValues(database,selected,true);const auto key=field.toCaseFolded();
    if(!values.contains(key))throw VbaRuntimeError(3251,"Explicit field default does not have proven scalar storage");
    return values.value(key);
}
static QMap<QString,QVariant> nativeTableBufferedDefaults(QSqlDatabase database,const QString& table,bool calculated) {
    workspaceState(database)->check();if(!nativeTableNames(database).contains(table,Qt::CaseInsensitive)) return {};
    QSqlQuery shadow(database);shadow.prepare("SELECT 1 FROM temp.sqlite_schema WHERE type IN ('table','view') AND (name=? COLLATE NOCASE OR name='_la_table_schema' COLLATE NOCASE)");shadow.addBindValue(table);if(!shadow.exec()) queryFailure(shadow);if(shadow.next()) throw VbaRuntimeError(3251,"Native Date defaults have a TEMP shadow");shadow.finish();
    // A table without SQL defaults needs no default evaluation or DAO field
    // reconstruction. Generic SQLite BIGINT/BLOB columns must not prevent a
    // checked native datasheet from creating rows whose values are supplied.
    QSqlQuery defaults(database);if(!defaults.exec("PRAGMA main.table_info("+quote(table)+")")) queryFailure(defaults);
    bool hasDefaults=false;while(defaults.next()) hasDefaults|=!defaults.value(4).isNull();defaults.finish();if(!hasDefaults) return {};
    const auto columns=readTableSchemaColumns(database,table);QVector<TableSchemaColumn> selected;
    for(const auto& column:columns)if(column.sourceType==8||column.type.contains("DATE",Qt::CaseInsensitive)||(calculated&&column.scalarDefaultSource))selected.append(column);
    return literalDefaultValues(database,selected,true);
}
QMap<QString,QVariant> nativeTableDateDefaults(QSqlDatabase database,const QString& table) {
    return nativeTableBufferedDefaults(database,table,false);
}
QMap<QString,QVariant> nativeTableCalculatedAndDateDefaults(QSqlDatabase database,const QString& table) {
    return nativeTableBufferedDefaults(database,table,true);
}
std::shared_ptr<VbaObject> makeDaoEngine(QSqlDatabase database) {
    const auto state=workspaceState(database); auto value=state->engine.lock();
    if (!value) { value=std::make_shared<Engine>(std::move(database)); state->engine=value; }
    return value;
}
namespace {
constexpr qsizetype transferByteLimit=16*1024*1024;
constexpr qsizetype transferCellLimit=1000000;
constexpr ushort cp1252High[32]={0x20ac,0,0x201a,0x0192,0x201e,0x2026,0x2020,0x2021,0x02c6,0x2030,0x0160,0x2039,0x0152,0,0x017d,0,0,0x2018,0x2019,0x201c,0x201d,0x2022,0x2013,0x2014,0x02dc,0x2122,0x0161,0x203a,0x0153,0,0x017e,0x0178};
QString transferDecode(QByteArray bytes,int codePage) {
    if(codePage==65001){if(bytes.startsWith(QByteArray::fromHex("efbbbf")))bytes.remove(0,3);const auto value=QString::fromUtf8(bytes);if(value.toUtf8()!=bytes || value.contains(QChar::Null))throw VbaRuntimeError(3251,"TransferText: invalid UTF-8 input");return value;}
    QString decoded;decoded.reserve(bytes.size());for(unsigned char byte:bytes){ushort ch=byte;if(byte>=0x80 && byte<=0x9f)ch=cp1252High[byte-0x80];if(!ch)throw VbaRuntimeError(3251,"TransferText: invalid Windows-1252 input");decoded+=QChar(ch);}return decoded;
}
QByteArray transferEncode(const QString& value,int codePage) {
    if(!value.isValidUtf16() || value.contains(QChar::Null))throw VbaRuntimeError(3251,"TransferText: invalid text value");
    if(codePage==65001)return value.toUtf8();QByteArray bytes;bytes.reserve(value.size());for(QChar ch:value){const ushort u=ch.unicode();if(u>0 && (u<0x80 || (u>=0xa0 && u<=0xff)))bytes.append(static_cast<char>(u));else {const auto it=std::find(std::begin(cp1252High),std::end(cp1252High),u);if(u==0 || it==std::end(cp1252High))throw VbaRuntimeError(3251,"TransferText: value is not representable in Windows-1252");bytes.append(static_cast<char>(0x80+(it-std::begin(cp1252High))));}}return bytes;
}
QString transferCsvQuote(QString value) {value.replace('"',"\"\"");return '"'+value+'"';}
struct TransferScalar {QString value;bool csvQuote{};};
TransferScalar transferExportScalar(const QVariant& raw,const QString& type) {
    if(type.contains("BLOB",Qt::CaseInsensitive))throw VbaRuntimeError(3251,"TransferText: binary export is not implemented");
    if(raw.isNull())return {};
    // Only the proven Decimal result type may decode the exact 24-byte
    // storage key or canonical query text; generic blobs stay unsupported.
    if(type=="DECIMAL_EXACT")return {QString::fromStdString(qtFieldValue(raw,type).asText()),false};
    if(raw.metaType().id()==QMetaType::QByteArray)throw VbaRuntimeError(3251,"TransferText: binary export is not implemented");
    if(type=="CURRENCY_TICKS" || type=="CURRENCY_REAL")return {QString::fromStdString(qtFieldValue(raw,type).asText()),false};
    if(type.contains("DATE",Qt::CaseInsensitive))return {sqlFieldValue(qtFieldValue(raw,type),"DATETIME").toString(),true};
    if(type.contains("BOOL",Qt::CaseInsensitive))return {qtFieldValue(raw,type).truthy()?"True":"False",false};
    if(raw.metaType().id()==QMetaType::QString)return {raw.toString(),true};
    if(raw.metaType().id()==QMetaType::Double || raw.metaType().id()==QMetaType::Float){const auto number=raw.toDouble();if(!std::isfinite(number))throw VbaRuntimeError(6,"TransferText: invalid numeric result");return {QString::number(number,'g',17),false};}
    if(raw.metaType().id()==QMetaType::Int || raw.metaType().id()==QMetaType::LongLong)return {QString::number(raw.toLongLong()),false};
    throw VbaRuntimeError(3251,"TransferText: result type is not supported");
}
QString transferExportCell(const QVariant& raw,const QString& type) {
    const auto scalar=transferExportScalar(raw,type);return scalar.csvQuote?transferCsvQuote(scalar.value):scalar.value;
}
QByteArray transferHtml(const AccessQueryResult& result,const QString& title,bool header,int codePage) {
    if(result.columns.isEmpty()||result.rows.size()*result.columns.size()>transferCellLimit)
        throw VbaRuntimeError(3035,"HTML export exceeds the cell limit");
    for(int i=0;i<result.columns.size();++i){
        const auto type=result.columnTypes.value(i,result.types.value(result.columns[i].toCaseFolded()));
        if(type.contains("BLOB",Qt::CaseInsensitive))
            throw VbaRuntimeError(3251,"HTML export does not support binary fields");
    }
    QByteArray output;
    const auto append=[&](const QString& text){
        const auto bytes=transferEncode(text,codePage);
        if(output.size()+bytes.size()>transferByteLimit)throw VbaRuntimeError(3035,"HTML export exceeds output size limit");
        output+=bytes;
    };
    append(QString("<!doctype html>\n<html><head><meta charset=\"%1\"><title>%2</title>"
                   "<style>table{border-collapse:collapse}th,td{border:1px solid #999;padding:4px 8px;white-space:pre-wrap;text-align:left}th{background:#eee}</style>"
                   "</head><body><h1>%2</h1><table>\n").arg(codePage==65001?"utf-8":"windows-1252",title.toHtmlEscaped()));
    if(header){
        append("<thead><tr>");
        for(const auto& column:result.columns)append("<th>"+column.toHtmlEscaped()+"</th>");
        append("</tr></thead>\n");
    }
    append("<tbody>\n");
    for(const auto& row:result.rows){
        if(row.size()!=result.columns.size())throw VbaRuntimeError(3251,"HTML export result shape changed");
        append("<tr>");
        for(int i=0;i<row.size();++i){
            const auto scalar=transferExportScalar(row[i],result.columnTypes.value(i,result.types.value(result.columns[i].toCaseFolded())));
            append(row[i].isNull()?"<td data-null=\"true\"></td>":"<td>"+scalar.value.toHtmlEscaped()+"</td>");
        }
        append("</tr>\n");
    }
    append("</tbody></table></body></html>\n");
    return output;
}
QByteArray transferRtfEscape(const QString& value) {
    if(!value.isValidUtf16()||value.contains(QChar::Null))throw VbaRuntimeError(3251,"RTF export requires valid scalar text");
    QByteArray result;
    for(int i=0;i<value.size();++i){
        const auto u=value.at(i).unicode();
        if(u=='\\'||u=='{'||u=='}'){result.append('\\');result.append(char(u));}
        else if(u=='\r'||u=='\n'){
            if(u=='\r'&&i+1<value.size()&&value.at(i+1)=='\n')++i;
            result+="\\line ";
        } else if(u=='\t')result+="\\tab ";
        else if(u<32||(u>=0x7f&&u<=0x9f))throw VbaRuntimeError(3251,"RTF export cannot represent a control character");
        else if(u<127)result.append(char(u));
        else result+="\\u"+QByteArray::number(u>=0x8000?int(u)-65536:int(u))+"?";
        if(result.size()>transferByteLimit)throw VbaRuntimeError(3035,"RTF export text exceeds output size limit");
    }
    return result;
}
QByteArray transferRtf(const AccessQueryResult& result,const QString& title) {
    if(result.columns.isEmpty()||result.columns.size()>32||result.rows.size()*result.columns.size()>transferCellLimit)
        throw VbaRuntimeError(3035,"RTF export exceeds the native column or cell limit");
    for(int i=0;i<result.columns.size();++i){
        const auto type=result.columnTypes.value(i,result.types.value(result.columns[i].toCaseFolded()));
        if(type.contains("BLOB",Qt::CaseInsensitive))
            throw VbaRuntimeError(3251,"RTF export does not support binary fields");
    }
    QByteArray output;
    const auto append=[&](const QByteArray& bytes){
        if(output.size()+bytes.size()>transferByteLimit)throw VbaRuntimeError(3035,"RTF export exceeds output size limit");
        output+=bytes;
    };
    append("{\\rtf1\\ansi\\ansicpg1252\\uc1\\deff0{\\fonttbl{\\f0 Arial;}}\\paperw12240\\paperh15840\\margl1080\\margr1080\\fs20\n");
    append("\\pard\\b "+transferRtfEscape(title)+"\\b0\\par\n");
    const auto beginRow=[&](bool heading){
        append(heading?"\\trowd\\trhdr\\trgaph72\\trleft0":"\\trowd\\trgaph72\\trleft0");
        for(int i=0;i<result.columns.size();++i){
            const auto boundary=(10080*(i+1))/result.columns.size();
            append("\\clbrdrt\\brdrs\\brdrw10\\clbrdrl\\brdrs\\brdrw10\\clbrdrb\\brdrs\\brdrw10\\clbrdrr\\brdrs\\brdrw10\\cellx"+QByteArray::number(boundary));
        }
        append("\n");
    };
    const auto cell=[&](const QString& text,bool heading){
        append(heading?"\\pard\\intbl\\b ":"\\pard\\intbl ");
        append(transferRtfEscape(text));
        append(heading?"\\b0\\cell ":"\\cell ");
    };
    beginRow(true);for(const auto& column:result.columns)cell(column,true);append("\\row\\pard\n");
    for(const auto& row:result.rows){
        if(row.size()!=result.columns.size())throw VbaRuntimeError(3251,"RTF export result shape changed");
        beginRow(false);
        for(int i=0;i<row.size();++i){
            const auto scalar=transferExportScalar(row[i],result.columnTypes.value(i,result.types.value(result.columns[i].toCaseFolded())));
            cell(scalar.value,false);
        }
        append("\\row\\pard\n");
    }
    append("}\n");return output;
}
// XML 1.0 names from a conservative ASCII subset; encode other UTF-16
// code units using Microsoft's reversible _xHHHH_ name convention.
// Escape literal escape-like prefixes too, so different fields never merge.
QString xmlExportName(const QString& name) {
    if(name.isEmpty()||!name.isValidUtf16()||name.contains(QChar::Null))
        throw VbaRuntimeError(3251,"XML export requires a valid nonempty object/field name");
    QString result;
    for(qsizetype i=0;i<name.size();++i) {
        const auto u=name[i].unicode();
        const bool start=(u>='A'&&u<='Z')||(u>='a'&&u<='z')||u=='_';
        const bool later=i>0&&((u>='0'&&u<='9')||u=='-'||u=='.');
        const bool escapePrefix=u=='_'&&i+1<name.size()&&(name[i+1]=='x'||name[i+1]=='X');
        if((start||later)&&!escapePrefix)result+=name[i];
        else result+="_x"+QString::number(u,16).rightJustified(4,'0')+"_";
    }
    return result;
}
QString xmlExportText(const QString& value) {
    if(!value.isValidUtf16())throw VbaRuntimeError(3251,"XML export requires valid scalar text");
    for(const auto ch:value) {
        const auto u=ch.unicode();
        if((u<32&&u!=9&&u!=10&&u!=13)||u==0xfffe||u==0xffff)
            throw VbaRuntimeError(3251,"XML 1.0 cannot represent a character in the exported text");
    }
    // XML parsers normalize literal CR, including CRLF. Preserve it as a
    // character reference instead. Escape all markup before adding references.
    auto escaped=value.toHtmlEscaped();
    return escaped.replace('\r',"&#13;");
}
QByteArray transferXml(const AccessQueryResult& result,const QString& title,int encoding) {
    if(result.columns.isEmpty()||result.rows.size()*result.columns.size()>transferCellLimit)
        throw VbaRuntimeError(3035,"XML export exceeds the cell limit");
    const auto rowName=xmlExportName(title);
    QStringList names,types;QSet<QString> seen;
    for(int i=0;i<result.columns.size();++i) {
        const auto type=result.columnTypes.value(i,result.types.value(result.columns[i].toCaseFolded()));
        if(type.contains("BLOB",Qt::CaseInsensitive))
            throw VbaRuntimeError(3251,"XML export does not support binary fields");
        const auto name=xmlExportName(result.columns[i]);
        if(seen.contains(name))throw VbaRuntimeError(3251,"XML export requires distinct output field names");
        seen.insert(name);names.append(name);types.append(type);
    }
    QByteArray output=encoding==1?QByteArray::fromHex("fffe"):QByteArray{};
    const auto append=[&](const QString& text) {
        if(encoding==1) {
            if(text.size()>(transferByteLimit-output.size())/2)throw VbaRuntimeError(3035,"XML export exceeds output size limit");
            for(const auto ch:text){const auto u=ch.unicode();output.append(char(u&255));output.append(char(u>>8));}
        } else {
            const auto bytes=text.toUtf8();
            if(bytes.size()>transferByteLimit-output.size())throw VbaRuntimeError(3035,"XML export exceeds output size limit");
            output+=bytes;
        }
    };
    append(encoding==1?"<?xml version=\"1.0\" encoding=\"UTF-16\"?>\n":"<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n");
    append("<dataroot>\n");
    for(const auto& row:result.rows) {
        if(row.size()!=result.columns.size())throw VbaRuntimeError(3251,"XML export result shape changed");
        append("  <"+rowName+">\n");
        for(int i=0;i<row.size();++i) {
            if(row[i].isNull())continue;
            auto scalar=transferExportScalar(row[i],types[i]).value;
            if(types[i].contains("DATE",Qt::CaseInsensitive))scalar.replace(' ','T');
            if(types[i].contains("BOOL",Qt::CaseInsensitive))scalar=scalar=="True"?"1":"0";
            append("    <"+names[i]+">"+xmlExportText(scalar)+"</"+names[i]+">\n");
        }
        append("  </"+rowName+">\n");
    }
    append("</dataroot>\n");return output;
}
void writeAtomicExport(const QFileInfo& file,const QByteArray& output) {
    QSaveFile target(file.absoluteFilePath());target.setDirectWriteFallback(false);
    if(!target.open(QIODevice::WriteOnly)||target.write(output)!=output.size()||!target.commit())
        throw VbaRuntimeError(75,"Output could not atomically write destination");
}
bool transferProvenDecimal(const TableSchemaColumn& field,const QMap<QString,QPair<int,int>>& shapes) {
    return field.sourceType==20&&field.type=="DECIMAL_EXACT"&&shapes.contains(field.name.toCaseFolded());
}
bool transferSupportedScalar(const TableSchemaColumn& field) {
    return field.sourceType>=1&&field.sourceType<=12&&field.sourceType!=9&&field.sourceType!=11;
}
VbaValue exactTransferDecimal(const QString& value) {return exactNativeDecimalFixedPoint(value);}
VbaValue transferImportValue(const CsvField& cell,const TableSchemaColumn& field) {
    if(!cell.quoted && cell.value.empty())return {};
    const auto value=QString::fromUtf8(cell.value);if(value.toUtf8().toStdString()!=cell.value || value.contains(QChar::Null))throw VbaRuntimeError(3251,"TransferText: invalid field text");
    if(field.sourceType==10 || field.sourceType==12)return VbaValue::string(cell.value);
    if(field.sourceType==1){const auto key=value.toCaseFolded();if(key=="true" || key=="1" || key=="-1")return VbaValue::logical(true);if(key=="false" || key=="0")return VbaValue::logical(false);throw VbaRuntimeError(13,"TransferText: invalid Boolean");}
    if(field.sourceType>=2 && field.sourceType<=4){static const QRegularExpression integer("^[+-]?[0-9]+$");bool valid=false;const auto n=value.toLongLong(&valid);if(!integer.match(value).hasMatch() || !valid || n<std::numeric_limits<qint32>::min() || n>std::numeric_limits<qint32>::max())throw VbaRuntimeError(13,"TransferText: invalid integral value");return VbaValue::longInteger(static_cast<qint32>(n));}
    if(field.sourceType==5)return convertCurrency(VbaValue::string(cell.value));
    if(field.sourceType==20)return exactTransferDecimal(value);
    if(field.sourceType==6 || field.sourceType==7){bool valid=false;const auto number=value.toDouble(&valid);if(!valid || !std::isfinite(number))throw VbaRuntimeError(13,"TransferText: invalid floating value");return VbaValue::numeric(number);}
    if(field.sourceType==8){static const QRegularExpression iso("^[0-9]{4}-[0-9]{2}-[0-9]{2}( [0-9]{2}:[0-9]{2}:[0-9]{2})?$");if(!iso.match(value).hasMatch())throw VbaRuntimeError(13,"TransferText: Date must use ISO date/time text");return vbaDateValue(VbaValue::string(cell.value));}
    throw VbaRuntimeError(3251,"TransferText: target field type unsupported");
}
QVariant transferImportStorage(const CsvField& cell,const TableSchemaColumn& field) {
    const auto value=transferImportValue(cell,field);
    return field.sourceType==20?sqlDecimalFieldValue(value,field.decimalPrecision,field.decimalScale):sqlFieldValue(value,field.type);
}
}
qlonglong nativeTransferDatabase(QSqlDatabase db,const std::vector<VbaValue>& arguments) {
    if(arguments.size()<6 || arguments.size()>8)throw VbaRuntimeError(450,"TransferDatabase requires database, source and destination names");
    const auto arg=[&](size_t i){return i<arguments.size()?scalarVbaValue(arguments[i]):VbaValue::missing();};
    const auto str=[&](size_t i){const auto value=arg(i);if(value.kind==VbaValue::Kind::Missing||value.kind==VbaValue::Kind::Empty)return QString{};if(value.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"Invalid Null TransferDatabase argument");if(value.kind!=VbaValue::Kind::Text)throw VbaRuntimeError(13,"TransferDatabase requires text arguments");const auto valueText=QString::fromUtf8(value.text);if(valueText.toUtf8().toStdString()!=value.text||valueText.contains(QChar(0)))throw VbaRuntimeError(13,"Invalid TransferDatabase text");return valueText;};
    const auto number=[&](size_t i,int fallback){const auto value=arg(i);if(value.kind==VbaValue::Kind::Missing)return fallback;if(value.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"Invalid Null TransferDatabase argument");return sqlFieldValue(value,"INTEGER4").toInt();};
    const auto boolean=[&](size_t i){const auto value=arg(i);if(value.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"Invalid Null TransferDatabase argument");return value.kind!=VbaValue::Kind::Missing&&coerceVbaModuleValue(value,"boolean").boolean;};
    const auto type=str(1),path=str(2),source=str(4),destination=str(5);
    const int mode=number(0,0),object=number(3,0);
    const bool structureOnly=boolean(6),storeLogin=boolean(7);
    if(mode!=0 || object!=0 || storeLogin || (!type.isEmpty()&&type.compare("Microsoft Access",Qt::CaseInsensitive)!=0))
        throw VbaRuntimeError(3251,"TransferDatabase supports importing a local Jet 4 table only");
    if(path.isEmpty()||source.isEmpty()||destination.isEmpty())throw VbaRuntimeError(5,"TransferDatabase requires explicit source and destination names");
    if(!QFileInfo::exists(path))throw VbaRuntimeError(53,"TransferDatabase source file not found");
    workspaceState(db)->check();if(!connectionUpdatable(db))throw VbaRuntimeError(3027,"Database is read-only");
    try{return importJet4Table(db,path,source,destination,structureOnly);}
    catch(const VbaRuntimeError&){throw;}
    catch(const std::exception& error){throw VbaRuntimeError(3251,error.what());}
}

qlonglong nativeTransferText(QSqlDatabase db,const std::vector<VbaValue>& arguments) {
    if(arguments.size()<4 || arguments.size()>7)throw VbaRuntimeError(450,"TransferText requires table/query and file name");
    const auto arg=[&](size_t i){return i<arguments.size()?scalarVbaValue(arguments[i]):VbaValue::missing();};
    const auto str=[&](size_t i){const auto value=arg(i);if(value.kind==VbaValue::Kind::Missing || value.kind==VbaValue::Kind::Empty)return QString{};if(value.kind!=VbaValue::Kind::Text)throw VbaRuntimeError(13,"TransferText requires text arguments");const auto decoded=QString::fromUtf8(value.text);if(decoded.toUtf8().toStdString()!=value.text || decoded.contains(QChar::Null))throw VbaRuntimeError(13,"TransferText invalid text argument");return decoded;};
    const auto operation=arg(0);if(operation.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"TransferText invalid Null type");const int mode=operation.kind==VbaValue::Kind::Missing?0:sqlFieldValue(operation,"INTEGER4").toInt();
    if(mode!=0 && mode!=2 && mode!=8)throw VbaRuntimeError(3251,"TransferText supports delimited import/export or HTML export only");if(!str(1).isEmpty() || !str(5).isEmpty())throw VbaRuntimeError(3251,"TransferText saved specifications or named HTML table arguments are unsupported");
    const auto requested=str(2),path=str(3);if(requested.isEmpty() || path.isEmpty() || path.contains(QChar::Null) || requested.contains(QChar::Null) || requested.size()>255)throw VbaRuntimeError(5,"TransferText requires valid object and file names");
    const auto headerArg=arg(4);if(headerArg.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"TransferText invalid Null header");const bool header=headerArg.kind!=VbaValue::Kind::Missing && coerceVbaModuleValue(headerArg,"boolean").boolean;
    const auto pageArg=arg(6);if(pageArg.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"TransferText invalid Null code page");const int codePage=pageArg.kind==VbaValue::Kind::Missing?65001:sqlFieldValue(pageArg,"INTEGER4").toInt();if(codePage!=65001 && codePage!=1252)throw VbaRuntimeError(3251,"TransferText supports UTF-8 or Windows-1252 code pages");
    QFileInfo file(path);const auto suffix=file.suffix().toCaseFolded();const bool validSuffix=mode==8?(suffix=="htm"||suffix=="html"):(suffix=="csv"||suffix=="txt");
    if(!validSuffix || file.isSymLink() || (file.exists() && !file.isFile()))throw VbaRuntimeError(75,"TransferText requires an ordinary file with the requested format extension");
    const QFileInfo project(db.databaseName());if(file.exists() && project.exists()){std::error_code ec;const bool same=std::filesystem::equivalent(QFile::encodeName(file.absoluteFilePath()).constData(),QFile::encodeName(project.absoluteFilePath()).constData(),ec);if(same || ec)throw VbaRuntimeError(75,"TransferText must not overwrite or read the database file");}
    workspaceState(db)->check();QString table;for(const auto& item:nativeTableNames(db))if(item.compare(requested,Qt::CaseInsensitive)==0){table=item;break;}
    if(mode==2||mode==8) {
        QString source;if(!table.isEmpty()){(void)readTableSchemaColumns(db,table);auto escaped=table;source="SELECT * FROM ["+escaped.replace("]","]]")+"]";}else source=accessQuerySource(db,requested);
        const auto plan=compileAccessQuery(source);if(!plan.parameters.isEmpty() || !plan.makeTable.isEmpty() || !plan.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive))throw VbaRuntimeError(3251,"TransferText export requires a named parameter-free SELECT or table");
        const auto result=executeAccessQueryPlan(db,plan,{});if(result.columns.isEmpty() || result.rows.size()*result.columns.size()>transferCellLimit)throw VbaRuntimeError(3035,"TransferText export exceeds the cell limit");
        if(mode==8){writeAtomicExport(file,transferHtml(result,table.isEmpty()?requested:table,header,codePage));return result.rows.size();}
        for(const auto& type:result.columnTypes)if(type.contains("BLOB",Qt::CaseInsensitive))throw VbaRuntimeError(3251,"TransferText: binary export is not implemented");
        QByteArray output;const auto line=[&](const QStringList& values){const auto bytes=transferEncode(values.join(',')+"\r\n",codePage);if(output.size()+bytes.size()>transferByteLimit)throw VbaRuntimeError(3035,"TransferText output exceeds size limit");output+=bytes;};
        if(header){QStringList fields;for(const auto& column:result.columns)fields.append(transferCsvQuote(column));line(fields);}for(const auto& row:result.rows){QStringList values;for(int i=0;i<row.size();++i)values.append(transferExportCell(row[i],result.columnTypes.value(i,result.types.value(result.columns[i].toCaseFolded()))));line(values);}
        QSaveFile target(file.absoluteFilePath());target.setDirectWriteFallback(false);if(!target.open(QIODevice::WriteOnly) || target.write(output)!=output.size() || !target.commit())throw VbaRuntimeError(75,"TransferText could not atomically write destination");return result.rows.size();
    }
    if(table.isEmpty() || !connectionUpdatable(db) || aceSnapshotReadOnly(db,table))throw VbaRuntimeError(3251,"TransferText import requires an existing writable native table");
    const auto schema=readTableSchemaColumns(db,table);const auto decimalShapes=checkedDecimalOperationShapes(db,table,schema);for(const auto& field:schema)if(!field.nativeAttributes&&!transferProvenDecimal(field,decimalShapes))throw VbaRuntimeError(3251,"TransferText import requires owned native scalar or proven exact Decimal fields");
    QFile input(file.absoluteFilePath());if(!input.open(QIODevice::ReadOnly))throw VbaRuntimeError(53,"TransferText input not found");if(input.size()>transferByteLimit)throw VbaRuntimeError(3035,"TransferText input exceeds size limit");const auto bytes=input.read(transferByteLimit+1);if(bytes.size()>transferByteLimit || input.error()!=QFileDevice::NoError)throw VbaRuntimeError(3035,"TransferText input exceeds size limit or read failed");input.close();
    const auto decoded=transferDecode(bytes,codePage).toUtf8();std::vector<std::vector<CsvField>> records;try{records=parseTransferCsv(std::string_view(decoded.constData(),decoded.size()));}catch(const std::exception&){throw VbaRuntimeError(13,"TransferText malformed delimited input");}
    const auto generated=generatedAccessColumns(db,table);QVector<TableSchemaColumn> selected;QStringList columns,placeholders;QSet<QString> seen;
    const auto add=[&](const QString& name){int index=-1;for(int i=0;i<schema.size();++i)if(schema[i].name.compare(name,Qt::CaseInsensitive)==0){index=i;break;}if(index<0 || seen.contains(name.toCaseFolded()) || generated.contains(name.toCaseFolded()))throw VbaRuntimeError(3265,"TransferText header contains an unknown, duplicate or generated field");const auto& field=schema[index];if(!transferSupportedScalar(field)&&!transferProvenDecimal(field,decimalShapes))throw VbaRuntimeError(3251,"TransferText target type is not supported");seen.insert(field.name.toCaseFolded());selected.append(field);columns.append(quote(field.name));placeholders.append("?");};
    if(header){if(records.empty())throw VbaRuntimeError(13,"TransferText header is missing");for(const auto& field:records.front())add(QString::fromUtf8(field.value));}else for(const auto& field:schema)if(!generated.contains(field.name.toCaseFolded()))add(field.name);
    if(columns.isEmpty())throw VbaRuntimeError(3251,"TransferText has no writable fields");
    installJetSqlFunctions(db);AccessCounterSqlScope counters(db);static quint64 sequence=0;const auto savepoint="la_transfer_text_"+QString::number(++sequence);QSqlQuery control(db);if(!control.exec("SAVEPOINT "+savepoint))queryFailure(control);bool active=true;
    const auto rollback=qScopeGuard([&]{if(active){(void)control.exec("ROLLBACK TO "+savepoint);(void)control.exec("RELEASE "+savepoint);}});
    QSqlQuery insert(db);if(!insert.prepare("INSERT INTO main."+quote(table)+" ("+columns.join(',')+") VALUES ("+placeholders.join(',')+")"))queryFailure(insert);
    qlonglong rows=0;try{
        {SqliteExecutionBudget budget(db);for(size_t row=header?1:0;row<records.size();++row){if(records[row].size()!=static_cast<size_t>(selected.size()))throw VbaRuntimeError(13,"TransferText row has wrong column count");for(int i=0;i<selected.size();++i)insert.bindValue(i,transferImportStorage(records[row][i],selected[i]));if(!insert.exec())queryFailure(insert);insert.finish();++rows;}}
        if(!control.exec("RELEASE "+savepoint))queryFailure(control);active=false;counters.complete(true);return rows;
    }catch(...){if(active){const bool reverted=control.exec("ROLLBACK TO "+savepoint),released=control.exec("RELEASE "+savepoint);active=false;if(!reverted || !released)throw VbaRuntimeError(3146,"TransferText rollback failed; reopen project");counters.complete(false);}throw;}
}
qlonglong nativeOutputTo(QSqlDatabase db,const std::vector<VbaValue>& arguments) {
    if(arguments.size()<4||arguments.size()>7)throw VbaRuntimeError(450,"OutputTo requires an explicit object, format and file");
    const auto arg=[&](size_t i){return i<arguments.size()?scalarVbaValue(arguments[i]):VbaValue::missing();};
    const auto string=[&](size_t i){const auto value=arg(i);if(value.kind==VbaValue::Kind::Missing||value.kind==VbaValue::Kind::Empty)return QString{};if(value.kind!=VbaValue::Kind::Text)throw VbaRuntimeError(13,"OutputTo requires text arguments");const auto text=QString::fromUtf8(value.text);if(text.toUtf8().toStdString()!=value.text||text.contains(QChar::Null))throw VbaRuntimeError(13,"OutputTo invalid text argument");return text;};
    const auto kind=arg(0);if(kind.kind==VbaValue::Kind::Missing||kind.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"OutputTo object type is unavailable");
    const int type=sqlFieldValue(kind,"INTEGER4").toInt();
    if(type!=0&&type!=1)throw VbaRuntimeError(3251,"OutputTo supports named tables and queries only");
    const auto requested=string(1),format=string(2),path=string(3);
    if(requested.isEmpty()||requested.size()>255||path.isEmpty())throw VbaRuntimeError(5,"OutputTo requires an explicit object and destination");
    const bool html=format.compare("HTML (*.html)",Qt::CaseInsensitive)==0||format.compare("HTML (*.htm; *.html)",Qt::CaseInsensitive)==0;
    const bool rtf=format.compare("Rich Text Format (*.rtf)",Qt::CaseInsensitive)==0;
    if(!html&&!rtf)throw VbaRuntimeError(3251,"OutputTo supports native HTML or Rich Text format");
    const auto autoStart=arg(4);if(autoStart.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"OutputTo invalid Null AutoStart");
    if(autoStart.kind!=VbaValue::Kind::Missing&&autoStart.kind!=VbaValue::Kind::Empty&&coerceVbaModuleValue(autoStart,"boolean").truthy())
        throw VbaRuntimeError(3251,"OutputTo AutoStart is unsupported");
    if(!string(5).isEmpty())throw VbaRuntimeError(3251,"OutputTo templates are unsupported");
    const auto encoding=arg(6);if(encoding.kind!=VbaValue::Kind::Missing&&encoding.kind!=VbaValue::Kind::Empty)
        throw VbaRuntimeError(3251,"OutputTo supports the native default UTF-8 encoding only");
    const QFileInfo file(path);const auto suffix=file.suffix().toCaseFolded();
    const bool validSuffix=html?(suffix=="htm"||suffix=="html"):suffix=="rtf";
    if(!file.isAbsolute()||!validSuffix||file.isSymLink()||(file.exists()&&!file.isFile()))
        throw VbaRuntimeError(75,"OutputTo requires an explicit ordinary path matching the output format");
    const QFileInfo project(db.databaseName());if(file.exists()&&project.exists()){
        std::error_code ec;const bool same=std::filesystem::equivalent(QFile::encodeName(file.absoluteFilePath()).constData(),QFile::encodeName(project.absoluteFilePath()).constData(),ec);
        if(same||ec)throw VbaRuntimeError(75,"OutputTo must not overwrite the database file");
    }
    workspaceState(db)->check();QString source,title=requested;
    if(type==0){
        QString table;for(const auto& item:nativeTableNames(db))if(item.compare(requested,Qt::CaseInsensitive)==0){table=item;break;}
        if(table.isEmpty())throw VbaRuntimeError(3265,"OutputTo table not found");
        (void)readTableSchemaColumns(db,table);title=table;source="SELECT * FROM ["+table.replace("]","]]")+"]";
    } else source=accessQuerySource(db,requested);
    const auto plan=compileAccessQuery(source);
    if(!plan.parameters.isEmpty()||!plan.makeTable.isEmpty()||!plan.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive))
        throw VbaRuntimeError(3251,"OutputTo requires a named parameter-free SELECT or table");
    const auto result=executeAccessQueryPlan(db,plan,{});
    writeAtomicExport(file,html?transferHtml(result,title,true,65001):transferRtf(result,title));return result.rows.size();
}
qlonglong nativeExportXml(QSqlDatabase db,const std::vector<VbaValue>& arguments) {
    if(arguments.size()<3||arguments.size()>10)throw VbaRuntimeError(450,"ExportXML requires an explicit named object and data destination");
    const auto arg=[&](size_t i){return i<arguments.size()?scalarVbaValue(arguments[i]):VbaValue::missing();};
    const auto string=[&](size_t i){const auto value=arg(i);if(value.kind==VbaValue::Kind::Missing||value.kind==VbaValue::Kind::Empty)return QString{};if(value.kind!=VbaValue::Kind::Text)throw VbaRuntimeError(13,"ExportXML requires text arguments");const auto text=QString::fromUtf8(value.text);if(text.toUtf8().toStdString()!=value.text||text.contains(QChar::Null))throw VbaRuntimeError(13,"ExportXML invalid text argument");return text;};
    const auto number=[&](size_t i,int fallback){const auto value=arg(i);if(value.kind==VbaValue::Kind::Missing||value.kind==VbaValue::Kind::Empty)return fallback;if(value.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"ExportXML invalid Null numeric argument");return sqlFieldValue(value,"INTEGER4").toInt();};
    const int type=number(0,-1),encoding=number(6,0),flags=number(7,0);
    if((type!=0&&type!=1)||(encoding!=0&&encoding!=1))throw VbaRuntimeError(3251,"ExportXML supports named tables/queries in UTF-8 or UTF-16 only");
    const auto requested=string(1),path=string(2);
    if(requested.isEmpty()||requested.size()>255||path.isEmpty())throw VbaRuntimeError(5,"ExportXML requires an explicit object and destination");
    // AdditionalData is an object, not a scalar default member.
    const bool additional=arguments.size()>9&&arguments[9].kind!=VbaValue::Kind::Missing&&arguments[9].kind!=VbaValue::Kind::Empty;
    if(!string(3).isEmpty()||!string(4).isEmpty()||!string(5).isEmpty()||flags!=0||!string(8).isEmpty()||additional)
        throw VbaRuntimeError(3251,"ExportXML currently supports data only, without schema, presentation, filtering, flags or related objects");
    const QFileInfo file(path);
    if(!file.isAbsolute()||file.suffix().compare("xml",Qt::CaseInsensitive)!=0||file.isSymLink()||(file.exists()&&!file.isFile()))
        throw VbaRuntimeError(75,"ExportXML requires an explicit ordinary .xml file");
    const QFileInfo project(db.databaseName());if(file.exists()&&project.exists()){
        std::error_code ec;const bool same=std::filesystem::equivalent(QFile::encodeName(file.absoluteFilePath()).constData(),QFile::encodeName(project.absoluteFilePath()).constData(),ec);
        if(same||ec)throw VbaRuntimeError(75,"ExportXML must not overwrite the database file");
    }
    workspaceState(db)->check();QString source,title;
    if(type==0) {
        QString table;for(const auto& item:nativeTableNames(db))if(item.compare(requested,Qt::CaseInsensitive)==0){table=item;break;}
        if(table.isEmpty())throw VbaRuntimeError(3265,"ExportXML table not found");
        (void)readTableSchemaColumns(db,table);title=table;source="SELECT * FROM ["+table.replace("]","]]")+"]";
    } else source=accessQuerySource(db,requested,&title);
    const auto plan=compileAccessQuery(source);
    if(!plan.parameters.isEmpty()||!plan.makeTable.isEmpty()||!plan.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive))
        throw VbaRuntimeError(3251,"ExportXML requires a named parameter-free SELECT or table");
    const auto result=executeAccessQueryPlan(db,plan,{});
    writeAtomicExport(file,transferXml(result,title,encoding));return result.rows.size();
}
qlonglong nativeImportXml(QSqlDatabase db,const std::vector<VbaValue>& arguments,const QString& expectedTable) {
    if(arguments.empty()||arguments.size()>2)throw VbaRuntimeError(450,"ImportXML requires a data source and append option");
    const auto source=scalarVbaValue(arguments[0]);
    if(source.kind!=VbaValue::Kind::Text)throw VbaRuntimeError(13,"ImportXML requires a local file name");
    const auto path=QString::fromUtf8(source.text);
    if(path.toUtf8().toStdString()!=source.text||path.contains(QChar::Null)||path.isEmpty())throw VbaRuntimeError(13,"ImportXML invalid file name");
    // Access 2003 defaults to structure-and-data, not append. Never turn
    // an omitted or different option into an implicit mutation.
    if(arguments.size()!=2)throw VbaRuntimeError(3251,"ImportXML requires explicit acAppendData");
    const auto mode=scalarVbaValue(arguments[1]);
    if(mode.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"ImportXML invalid Null option");
    if(mode.kind==VbaValue::Kind::Missing||mode.kind==VbaValue::Kind::Empty||mode.asNumber()!=2)
        throw VbaRuntimeError(3251,"ImportXML supports explicit acAppendData only");
    const QFileInfo file(path);
    if(!file.isAbsolute()||file.suffix().compare("xml",Qt::CaseInsensitive)!=0||file.isSymLink()||(file.exists()&&!file.isFile()))
        throw VbaRuntimeError(75,"ImportXML requires an explicit ordinary local .xml file");
    if(!file.exists())throw VbaRuntimeError(53,"ImportXML source file not found");
    const QFileInfo project(db.databaseName());if(project.exists()){
        std::error_code ec;const bool same=std::filesystem::equivalent(QFile::encodeName(file.absoluteFilePath()).constData(),QFile::encodeName(project.absoluteFilePath()).constData(),ec);
        if(same||ec)throw VbaRuntimeError(75,"ImportXML must not read the database file");
    }
    QFile input(file.absoluteFilePath());
    if(!input.open(QIODevice::ReadOnly))throw VbaRuntimeError(53,"ImportXML source file could not be opened");
    if(input.size()>transferByteLimit)throw VbaRuntimeError(3035,"ImportXML input exceeds size limit");
    const auto bytes=input.read(transferByteLimit+1);
    if(bytes.size()>transferByteLimit||input.error()!=QFileDevice::NoError)throw VbaRuntimeError(3035,"ImportXML input exceeds size limit or read failed");
    input.close();
    workspaceState(db)->check();if(!connectionUpdatable(db))throw VbaRuntimeError(3027,"Database is read-only");
    QXmlStreamReader xml(bytes);xml.setEntityExpansionLimit(0);
    const auto malformed=[](){throw VbaRuntimeError(13,"ImportXML requires flat data-only XML without entities, DTD, namespaces or attributes");};
    const auto nextStructure=[&](){
        while(!xml.atEnd()){
            const auto token=xml.readNext();
            if(token==QXmlStreamReader::StartDocument){
                const auto encoding=xml.documentEncoding().toString().toUpper();
                if(!encoding.isEmpty()&&encoding!="UTF-8"&&encoding!="UTF-16"&&encoding!="UTF-16LE"&&encoding!="UTF-16BE")malformed();
                continue;
            }
            if(token==QXmlStreamReader::StartElement){
                if(!xml.namespaceUri().isEmpty()||!xml.prefix().isEmpty()||!xml.namespaceDeclarations().isEmpty()||!xml.attributes().isEmpty())malformed();
                return token;
            }
            if(token==QXmlStreamReader::EndElement||token==QXmlStreamReader::EndDocument)return token;
            if(token==QXmlStreamReader::Characters&&xml.isWhitespace())continue;
            // Do not skip DTDs or resolve declared entities; no external
            // resources, schema references or processing instructions.
            malformed();
        }
        if(xml.hasError())malformed();return QXmlStreamReader::EndDocument;
    };
    if(nextStructure()!=QXmlStreamReader::StartElement||xml.name()!=u"dataroot")malformed();
    QString table,rowName;QVector<TableSchemaColumn> schema;QMap<QString,int> names;
    QSet<QString> mandatory;QStringList columns,placeholders;QList<QVariantList> rows;
    auto token=nextStructure();
    while(token==QXmlStreamReader::StartElement){
        if(table.isEmpty()){
            rowName=xml.name().toString();
            for(const auto& candidate:nativeTableNames(db))if(xmlExportName(candidate)==rowName){
                if(!table.isEmpty())throw VbaRuntimeError(3251,"ImportXML table name is ambiguous");table=candidate;
            }
            if(table.isEmpty()||aceSnapshotReadOnly(db,table))throw VbaRuntimeError(3265,"ImportXML requires an existing writable table with the exact encoded name");
            if(!expectedTable.isEmpty()&&table.compare(expectedTable,Qt::CaseInsensitive)!=0)throw VbaRuntimeError(3265,"ImportXML data does not belong to the selected table");
            schema=readTableSchemaColumns(db,table);const auto decimalShapes=checkedDecimalOperationShapes(db,table,schema);
            if(!generatedAccessColumns(db,table).isEmpty())throw VbaRuntimeError(3251,"ImportXML generated key preservation is unsupported");
            QSqlQuery physical(db);if(!physical.exec("PRAGMA main.table_info("+quote(table)+")"))queryFailure(physical);
            QSet<QString> exactTicks;
            while(physical.next()){
                const auto fieldName=physical.value(1).toString().toCaseFolded();
                if(physical.value(3).toBool()||physical.value(5).toInt()>0)mandatory.insert(fieldName);
                if(physical.value(2).toString().trimmed().compare("CURRENCY_TICKS",Qt::CaseInsensitive)==0)exactTicks.insert(fieldName);
            }
            if(physical.lastError().isValid())queryFailure(physical);physical.finish();
            for(int i=0;i<schema.size();++i){
                auto& field=schema[i];const auto key=field.name.toCaseFolded();
                // Native explicit integer-tick storage is exactly representable;
                // do not reinterpret a generic REAL or untyped column.
                const bool ticks=exactTicks.contains(key)&&field.type=="CURRENCY_TICKS"&&(field.sourceType==0||field.sourceType==5);
                if(ticks)field.sourceType=5;
                if(!transferProvenDecimal(field,decimalShapes)&&((!field.nativeAttributes&&!ticks)||!transferSupportedScalar(field)))
                    throw VbaRuntimeError(3251,"ImportXML requires supported owned native scalar fields, explicit Currency ticks or proven exact Decimal");
                const auto encoded=xmlExportName(field.name);
                if(names.contains(encoded))throw VbaRuntimeError(3251,"ImportXML encoded field names are ambiguous");
                names.insert(encoded,i);columns.append(quote(field.name));placeholders.append("?");
            }
            if(schema.isEmpty())throw VbaRuntimeError(3251,"ImportXML target has no supported fields");
        }else if(xml.name()!=rowName)throw VbaRuntimeError(3251,"ImportXML supports one existing table per file");
        if((rows.size()+1)*schema.size()>transferCellLimit)throw VbaRuntimeError(3035,"ImportXML exceeds the cell limit");
        QVariantList row;row.resize(schema.size());QSet<int> seen;
        while((token=nextStructure())==QXmlStreamReader::StartElement){
            const auto encoded=xml.name().toString();
            if(!names.contains(encoded)||seen.contains(names.value(encoded)))throw VbaRuntimeError(3265,"ImportXML unknown or duplicate field");
            const int index=names.value(encoded);seen.insert(index);const auto& field=schema[index];
            QString value;
            while(!xml.atEnd()){
                const auto inner=xml.readNext();
                if(inner==QXmlStreamReader::Characters){value+=xml.text();continue;}
                if(inner==QXmlStreamReader::EndElement&&xml.name()==encoded)break;
                malformed();
            }
            if(xml.hasError()||!xml.isEndElement())malformed();
            if(field.sourceType==5){
                static const QRegularExpression exact(R"(\A[+-]?[0-9]+(?:\.[0-9]{1,4})?\z)");
                if(!exact.match(value).hasMatch())throw VbaRuntimeError(13,"ImportXML Currency requires an exact fixed-point decimal");
            }
            if(field.sourceType==8)value.replace('T',' ');
            row[index]=transferImportStorage({value.toStdString(),true},field);
        }
        if(token!=QXmlStreamReader::EndElement||xml.name()!=rowName)malformed();
        for(int i=0;i<schema.size();++i)if(!seen.contains(i)&&mandatory.contains(schema[i].name.toCaseFolded()))
            throw VbaRuntimeError(3314,"ImportXML missing required or key field");
        // Absent elements remain explicit SQL NULLs. A default must never
        // replace a Null emitted by our native exporter.
        rows.append(row);token=nextStructure();
    }
    if(token!=QXmlStreamReader::EndElement||xml.name()!=u"dataroot"||nextStructure()!=QXmlStreamReader::EndDocument||xml.hasError())malformed();
    if(rows.isEmpty())return 0;
    installJetSqlFunctions(db);AccessCounterSqlScope counters(db);
    const auto savepoint="la_import_xml_"+QUuid::createUuid().toString(QUuid::Id128);
    QSqlQuery control(db);if(!control.exec("SAVEPOINT "+savepoint))queryFailure(control);bool active=true;
    const auto rollback=qScopeGuard([&]{if(active){(void)control.exec("ROLLBACK TO "+savepoint);(void)control.exec("RELEASE "+savepoint);}});
    try{
        QSqlQuery insert(db);if(!insert.prepare("INSERT INTO main."+quote(table)+" ("+columns.join(',')+") VALUES ("+placeholders.join(',')+")"))queryFailure(insert);
        {SqliteExecutionBudget budget(db);for(const auto& row:rows){for(int i=0;i<row.size();++i)insert.bindValue(i,row[i]);if(!insert.exec())queryFailure(insert);insert.finish();}}
        if(!control.exec("RELEASE "+savepoint))queryFailure(control);active=false;counters.complete(true);return rows.size();
    }catch(...){if(active){const bool reverted=control.exec("ROLLBACK TO "+savepoint),released=control.exec("RELEASE "+savepoint);active=false;if(!reverted||!released)throw VbaRuntimeError(3146,"ImportXML rollback failed; reopen project");counters.complete(false);}throw;}
}
namespace {
// The explicit edit/restore path owns a savepoint and the query-view registry
// together. It never writes the archived QueryDef.
std::optional<QPair<QString,QString>> ownedOverlayCatalogRow(QSqlDatabase db,const QString& name) {
    QSqlQuery query(db);if(!query.exec("SELECT name,definition FROM main._la_objects WHERE kind='query'"))queryFailure(query);
    std::optional<QPair<QString,QString>> result;int rows=0;
    while(query.next()) {
        if(++rows>1000000)throw VbaRuntimeError(3251,"DAO: Query catalog limit exceeded");
        if(query.value(0).toString().compare(name,Qt::CaseInsensitive)!=0)continue;
        if(result)throw VbaRuntimeError(5,"DAO: Owned query name ambiguous");
        result=qMakePair(query.value(0).toString(),query.value(1).toString());
    }
    if(query.lastError().isValid())queryFailure(query);
    return result;
}
QVariantMap overlayViewRegistry(QSqlDatabase db) {
    QVariantMap registry;for(const auto* key:WorkspaceState::queryViewProperties)registry.insert(key,db.driver()->property(key));return registry;
}
void rollbackOverlayMutation(QSqlDatabase db,QSqlQuery& query,const QString& savepoint,const QVariantMap& registry) {
    query.finish();query.exec("ROLLBACK TO "+savepoint);query.exec("RELEASE "+savepoint);
    for(auto it=registry.cbegin();it!=registry.cend();++it)db.driver()->setProperty(it.key().toUtf8().constData(),it.value());
}
}
QString storeImportedQueryOverlay(QSqlDatabase db,const ImportedQuerySourceRevision& expected,
                                  const QString& sql,const std::optional<QString>& previous) {
    const auto plan=compileAccessQuery(sql);
    if(sql.trimmed().isEmpty()||sql.size()>16*1024*1024||sql.contains(QChar::Null)||plan.daoQueryType!=0||
       !plan.parameters.isEmpty()||!plan.makeTable.isEmpty()||!plan.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive))
        throw VbaRuntimeError(3251,"DAO: Imported query overlay requires supported nonparameterized SELECT SQL");
    auto workspace=workspaceState(db);workspace->check();
    if(!connectionUpdatable(db))throw VbaRuntimeError(3027,"DAO: Database or object is read-only");
    if(!sqlite3_get_autocommit(workspace->connection))throw VbaRuntimeError(3251,"DAO: Complete the current transaction before editing an original query");
    const auto savepoint="la_query_overlay_"+QUuid::createUuid().toString(QUuid::Id128);
    const auto registry=overlayViewRegistry(db);QSqlQuery query(db);
    if(!query.exec("SAVEPOINT "+savepoint))queryFailure(query);
    bool complete=false;const auto rollback=qScopeGuard([&]{if(!complete)rollbackOverlayMutation(db,query,savepoint,registry);});
    const auto current=importedQuerySourceRevision(db,expected.name);
    if(!current||*current!=expected)throw VbaRuntimeError(3420,"DAO: Original query changed before overlay save");
    if(!query.exec("CREATE TABLE IF NOT EXISTS main._la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"))queryFailure(query);
    const auto owned=ownedOverlayCatalogRow(db,expected.name);
    QJsonObject definition;
    if(previous) {
        if(!owned||owned->first!=expected.name||owned->second!=*previous)
            throw VbaRuntimeError(3420,"DAO: Query overlay changed before save");
        definition=QJsonDocument::fromJson(owned->second.toUtf8()).object();
        if(!matchesImportedQueryOverlay(db,expected.name,definition))throw VbaRuntimeError(3420,"DAO: Query overlay provenance is stale");
    }else if(owned)throw VbaRuntimeError(3012,"DAO: Logical query already has an owned definition");
    else {
        QString canonical;bool activeOwned=false;
        if(accessQuerySource(db,expected.name,&canonical,&activeOwned)!=expected.sql||activeOwned||canonical!=expected.name)
            throw VbaRuntimeError(3420,"DAO: Original query identity is not current");
    }
    const QJsonObject provenance{{"name",expected.name},{"source_sha256",expected.sourceSha},{"sql_sha256",QString::fromLatin1(expected.bytesHash)}};
    if(definition.value("sql").toString()!=sql)definition.remove("visual_query");
    definition.insert("sql",sql);definition.insert("imported_query_origin",provenance);definition.insert("imported_query_overlay",provenance);
    const auto encoded=QString::fromUtf8(QJsonDocument(definition).toJson(QJsonDocument::Compact));
    if(previous) {
        query.prepare("UPDATE main._la_objects SET definition=? WHERE kind='query' AND name=? AND CAST(definition AS TEXT)=?");
        query.addBindValue(encoded);query.addBindValue(expected.name);query.addBindValue(*previous);
    }else {
        query.prepare("INSERT INTO main._la_objects(kind,name,definition) VALUES('query',?,?)");
        query.addBindValue(expected.name);query.addBindValue(encoded);
    }
    if(!query.exec())queryFailure(query);if(query.numRowsAffected()!=1)throw VbaRuntimeError(3420,"DAO: Query overlay save conflict");
    query.finish();
    if(installAccessQueryViews(db)<0||!db.driver()->property("la_query_views").toStringList().contains(expected.name))
        throw VbaRuntimeError(3251,"DAO: Query overlay has no independently installed view");
    // Schema-only read: reject a cyclic, missing or shadowed replacement
    // without fetching or evaluating data from the edited query.
    if(!query.exec("SELECT * FROM temp."+quote(expected.name)+" LIMIT 0")||query.record().count()==0)
        throw VbaRuntimeError(3251,"DAO: Query overlay view schema unavailable");
    query.finish();if(!query.exec("RELEASE "+savepoint))queryFailure(query);
    if(!previous)++workspace->queryGenerations[expected.name.toCaseFolded()];
    complete=true;return encoded;
}
void restoreImportedQueryOverlay(QSqlDatabase db,const QString& name,const QString& expectedDefinition) {
    auto workspace=workspaceState(db);workspace->check();
    if(!connectionUpdatable(db))throw VbaRuntimeError(3027,"DAO: Database or object is read-only");
    if(!sqlite3_get_autocommit(workspace->connection))throw VbaRuntimeError(3251,"DAO: Complete the current transaction before restoring a query");
    const auto savepoint="la_query_restore_"+QUuid::createUuid().toString(QUuid::Id128);
    const QVariantMap registry=overlayViewRegistry(db);QSqlQuery query(db);
    if(!query.exec("SAVEPOINT "+savepoint))queryFailure(query);
    bool complete=false;const auto rollback=qScopeGuard([&]{if(!complete)rollbackOverlayMutation(db,query,savepoint,registry);});
    const auto owned=ownedOverlayCatalogRow(db,name);
    if(!owned||owned->first!=name||owned->second!=expectedDefinition)
        throw VbaRuntimeError(3420,"DAO: Query overlay changed before restore");
    if(!matchesImportedQueryOverlay(db,name,QJsonDocument::fromJson(owned->second.toUtf8()).object()))
        throw VbaRuntimeError(3420,"DAO: Original query cannot be proven for restore");
    query.prepare("DELETE FROM main._la_objects WHERE kind='query' AND name=? AND CAST(definition AS TEXT)=?");
    query.addBindValue(name);query.addBindValue(expectedDefinition);
    if(!query.exec())queryFailure(query);if(query.numRowsAffected()!=1)throw VbaRuntimeError(3420,"DAO: Query overlay restore conflict");
    query.finish();if(installAccessQueryViews(db)<0)throw VbaRuntimeError(3251,"DAO: Original query views are busy");
    if(!query.exec("RELEASE "+savepoint))queryFailure(query);
    ++workspace->queryGenerations[name.toCaseFolded()];complete=true;
}
std::shared_ptr<VbaObject> makeDaoDatabase(QSqlDatabase database) {
    return std::make_shared<Database>(std::move(database));
}
QStringList renameNativeQueryAndDirectSources(QSqlDatabase db,const QString& oldName,const QString& newName) {
    const auto item=makeDaoDatabase(db)->member("QueryDefs",{VbaValue::string(oldName.toStdString())}).object;
    const auto native=std::dynamic_pointer_cast<QueryDefinition>(item);if(!native) throw VbaRuntimeError(3251,"Eigenes gespeichertes Abfrageobjekt erforderlich.");
    QStringList repaired;native->renameOwned(VbaValue::string(newName.toStdString()),&repaired);return repaired;
}
std::shared_ptr<VbaObject> makeDaoFormRowEditor(QSqlDatabase database,const QString& table,qlonglong rowid,
    const QStringList& columns,const QVariantList& observed,bool allowProjection,const QString& membershipPredicate,const QStringList& stableSortFields,const QStringList& protectedFields) {
    auto recordset=std::make_shared<Recordset>(std::move(database),table,false,QMap<QString,QVariant>{},AccessQueryPlan{},2,false,rowid);
    recordset->beginFormRowEdit(columns,observed,allowProjection,membershipPredicate,stableSortFields,protectedFields);return recordset;
}
bool daoFormRowEditorFieldWritable(const std::shared_ptr<VbaObject>& editor,const QString& field) {
    const auto native=std::dynamic_pointer_cast<Recordset>(editor);return native&&native->formFieldWritable(field);
}
QVariantList updateDaoFormRowEditor(const std::shared_ptr<VbaObject>& editor,const std::function<void(bool)>& verifyLinkedRows) {
    const auto native=std::dynamic_pointer_cast<Recordset>(editor);if(!native)throw VbaRuntimeError(13,"DAO: Native form editor required");return native->updateScopedFormRow({},verifyLinkedRows).values;
}
std::shared_ptr<VbaObject> makeDaoFormRowAdder(QSqlDatabase database,const QString& table,const QStringList& columns,const QMap<QString,QVariant>& fixedFields,const QString& membershipPredicate) {
    auto recordset=std::make_shared<Recordset>(std::move(database),table,false,QMap<QString,QVariant>{},AccessQueryPlan{},2,false,std::nullopt,true);
    recordset->beginFormRowAdd(columns,fixedFields,membershipPredicate);return recordset;
}
DaoFormAddedRow updateDaoFormRowAdder(const std::shared_ptr<VbaObject>& editor,const QVector<QVariant>& previousIds,const std::function<void(bool)>& verifyLinkedRows) {
    const auto native=std::dynamic_pointer_cast<Recordset>(editor);if(!native)throw VbaRuntimeError(13,"DAO: Native form add buffer required");return native->updateScopedFormRow(previousIds,verifyLinkedRows);
}
void deleteDaoFormRow(QSqlDatabase database,const QString& table,qlonglong rowid,const QStringList& columns,const QVariantList& observed,
    const QVector<QVariant>& loadedIds,const QVector<QVariantList>& loadedRows,const QString& membershipPredicate,const QString& masterPredicate,const std::function<void(bool)>& verifyLinkedRows) {
    auto recordset=std::make_shared<Recordset>(std::move(database),table,false,QMap<QString,QVariant>{},AccessQueryPlan{},2,false,rowid);
    recordset->beginFormRowEdit(columns,observed,!membershipPredicate.isEmpty(),membershipPredicate);
    recordset->member("CancelUpdate",{});recordset->deleteScopedFormRow(loadedIds,loadedRows,masterPredicate,verifyLinkedRows);
}
std::shared_ptr<VbaObject> makeDaoSnapshot(QSqlDatabase database,const QStringList& columns,
                                        const QMap<QString,QString>& types,const QVector<QVariantList>& rows,const QVector<QVariant>& ids,const QString& physicalMetadataSource,const QStringList& physicalMetadataFields,std::optional<int> provenFormRecordsetType) {
    return std::make_shared<Recordset>(std::move(database),columns,types,rows,ids,physicalMetadataSource,physicalMetadataFields,provenFormRecordsetType);
}
void refreshDaoSnapshot(const std::shared_ptr<VbaObject>& recordset,const QStringList& columns,
                        const QMap<QString,QString>& types,const QVector<QVariantList>& rows,const QVector<QVariant>& ids,
                        const QMap<qlonglong,qlonglong>& identityChanges) {
    const auto native=std::dynamic_pointer_cast<Recordset>(recordset);
    if (!native) throw VbaRuntimeError(13,"DAO: Native recordset required");
    native->refreshSnapshot(columns,types,rows,ids,identityChanges);
}
VbaValue daoBookmarkAt(const std::shared_ptr<VbaObject>& recordset,qsizetype position) {
    const auto native=std::dynamic_pointer_cast<Recordset>(recordset);
    if (!native) throw VbaRuntimeError(13,"DAO: Native recordset required");
    return native->bookmarkAt(position);
}
qsizetype daoBookmarkPosition(const std::shared_ptr<VbaObject>& recordset,const VbaValue& bookmark) {
    const auto native=std::dynamic_pointer_cast<Recordset>(recordset);
    if (!native) throw VbaRuntimeError(13,"DAO: Native recordset required");
    return native->bookmarkPosition(bookmark);
}
}
