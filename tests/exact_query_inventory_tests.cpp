#include "access_query.hpp"
#include "access_catalog.hpp"
#include "access_table_import.hpp"
#include "access_index_metadata.hpp"
#include "dao_database.hpp"
#include "vba_qt_value.hpp"
#include "vba_source_codec.hpp"
#include <QCoreApplication>
#include <QCryptographicHash>
#include <QDataStream>
#include <QDir>
#include <QFile>
#include <QJsonArray>
#include <QJsonDocument>
#include <QJsonObject>
#include <QRegularExpression>
#include <QSet>
#include <QSqlQuery>
#include <QSqlRecord>
#include <QSqlError>
#include <QTemporaryDir>
#include <iostream>
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>

using namespace linaccess;
namespace {
QByteArray readFile(const QString& name) { QFile f(name);assert(f.open(QIODevice::ReadOnly));return f.readAll(); }
QByteArray digest(const QByteArray& bytes) { return QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex(); }
QByteArray fileHash(const QString& path) { QFile f(path);assert(f.open(QIODevice::ReadOnly));QCryptographicHash h(QCryptographicHash::Sha256);assert(h.addData(&f));return h.result().toHex(); }
QString quote(QString name) { return '"'+name.replace('"',"\"\"")+'"'; }
QByteArray snapshot(QSqlDatabase db,const QString& table) {
    QSqlQuery q(db);assert(q.exec("SELECT * FROM main."+quote(table)+" ORDER BY rowid"));
    QCryptographicHash hash(QCryptographicHash::Sha256);
    while(q.next()) { QByteArray bytes;QDataStream stream(&bytes,QIODevice::WriteOnly);for(int j=0;j<q.record().count();++j)stream<<q.value(j);assert(stream.status()==QDataStream::Ok);hash.addData(bytes); }
    assert(!q.lastError().isValid()); return hash.result();
}
// The original DAO metadata labels both sets of repeated qualified fields.
// Compare the native ranked result and DAO values with the physical journal,
// not with a second invocation of the same saved query.
void verifyOriginalLoginProjection(QSqlDatabase db,const AccessQueryPlan& plan,const std::shared_ptr<VbaObject>& rows) {
    QSqlQuery q(db);
    assert(q.exec("SELECT COUNT(*) FROM (SELECT rank() OVER(ORDER BY a.Zeitpunkt DESC,b.Zeitpunkt DESC) AS r FROM tblAnmeldeJournal a JOIN tblAnmeldeJournal b ON a.PersonalNr=b.PersonalNr WHERE a.Status='angemeldet' AND b.Status='abgemeldet') WHERE r=1")&&q.next()&&q.value(0).toInt()==1);q.finish();
    const QStringList names{"JournalID","PersonalNr","Bediener","Zeitpunkt","Zeit","Status"};QStringList projections,expected;
    for(const auto* owner:{"a","b"})for(const auto& name:names){projections.append(QString(owner)+"."+name);expected.append(QString(QString(owner)=="a"?"qry_tblAnmeldeJournal.":"qry_tblAbmeldeJournal.")+name);}
    assert(q.exec("SELECT "+projections.join(',')+" FROM tblAnmeldeJournal a JOIN tblAnmeldeJournal b ON a.PersonalNr=b.PersonalNr WHERE a.Status='angemeldet' AND b.Status='abgemeldet' ORDER BY a.Zeitpunkt DESC,b.Zeitpunkt DESC LIMIT 1")&&q.next());
    QVariantList witness;for(int i=0;i<12;++i)witness.append(q.value(i));assert(!q.next());q.finish();
    const auto result=executeAccessQueryPlan(db,plan,{});
    assert(result.columns==expected&&result.rows.size()==1&&result.rows[0]==witness);
    rows->member("MoveFirst",{});const auto fields=rows->member("Fields",{}).object->enumerate();assert(fields.size()==12);
    const QStringList types{"INTEGER4","INTEGER4","TEXT","DATETIME","TEXT","TEXT"};
    for(int i=0;i<12;++i) {
        const auto field=fields[i].object;assert(field->member("Name",{}).asText()==expected[i].toStdString());
        const auto actual=field->member("Value",{}),wanted=qtFieldValue(witness[i],types[i%6]);assert(actual.kind==wanted.kind);
        if(actual.kind==VbaValue::Kind::Number||actual.kind==VbaValue::Kind::Date)assert(actual.asNumber()==wanted.asNumber());
        else if(actual.kind==VbaValue::Kind::Text)assert(actual.asText()==wanted.asText());
    }
    std::cout<<"Exact original TOP 1 login: one actual ranked row, twelve qualified labels and independent values verified\n";
}
// Exact-source regression baseline, allowing independent new successes.
const QSet<QString> standaloneBaseline{
    "qry_tbl_dzt_angemeldet",
    "~sq_cfrmDebitoren~sq_ccmboKundenSucheOP",
    "~sq_cfrmqryRechnungenSearchPrint~sq_cKunden_Search",
    "~sq_cfrmqryRechnungenSearchPrint~sq_cReNr_Search",
    "~sq_cMünzliste~sq_cufrmMünzlisteJournal",
    "~sq_cMünzliste~sq_cufrmqryltzteBonID",
    "~sq_cTagesende oder Ende~sq_cufrm_tblAnmeldejournal_angemeldet",
    "~sq_ctblRechnungenDetails~sq_cReNr",
    "~sq_ctblRechnungenDetails1~sq_cReNr",
    "~sq_ctblRechnungenDetailsdoit~sq_cReNr",
    "~sq_fDrin",
    "~sq_ffrm_Arbeitszeiterfassung",
    "~sq_ffrmBon",
    "~sq_ffrmBonParkplatz",
    "~sq_fMünzliste",
    "~sq_fPSW",
    "~sq_ftblBonKorr",
    "~sq_ftblRechnungenDetails",
    "~sq_ftblRechnungenDetailsdoit",
    "~sq_fufrm_qry_tbl_dzt_angemeldet",
    "~sq_fufrm_qryRechnungen_Bar",
    "~sq_fufrm_qryRechnungen_nurGeldfluss",
    "~sq_fufrm_qryRechnungen_U_EK",
    "~sq_fufrm_qryRechnungen_U_oGeldfl",
    "~sq_fufrm_tblAnmeldejournal_angemeldet",
    "~sq_fufrmÄnderungenArtikelstamm",
    "~sq_fufrmAnmeldeJournal",
    "~sq_fufrmAnmeldeJournalfürAbmeldung",
    "~sq_fufrmJournal",
    "~sq_fufrmMaxArtNr",
    "~sq_fufrmMünzliste",
    "~sq_fufrmMünzlisteJournal",
    "~sq_fufrmqryArtikelNrOP",
    "~sq_fufrmqryltzteBonID",
    "~sq_fufrmqryMaxReNr",
    "~sq_fufrmqryRechnungen_Bar",
    "~sq_fufrmqryRechnungenUmsatzohneGflTAbschl",
    "~sq_rMünzliste",
    "qry_tblAbmeldeJournal",
    "qry_tblAnmeldeJournal",
    "qryAdressen",
    "qryAnmeldung",
    "qryArtikelMaxArtNr",
    "qryArtikelNrOP",
    "qryArtNrOPfrei",
    "qryBon",
    "qryBon2",
    "qryBonParken",
    "qryBuchungstyp",
    "qryGeldeinlageGrund",
    "qryGeldentnahmeGrund",
    "qryJournal",
    "qryLotto",
    "qryltzteBonID",
    "qryltzteRe",
    "qryMaxReNr",
    "qryPersonal",
    "qryRechnungen",
    "qryRechnungen_Bar",
    "qryRechnungen_nurGeldfluss",
    "qryRechnungen_nurGeldflussOKassaIntBuch",
    "qryRechnungen_nurGeldflussOKassaIntBuch2",
    "qryRechnungen_U_EK_Wert",
    "qryRechnungen_U_ohneGeldfluss",
    "qryRechnungenSearchPrint",
    "qryRechnungenUmsatzohneGflTAbschl",
    "qrySchaltflaecheArtikel",
    "qryTagesbericht",
    "qryTagesBerichte_alleTagegruppiert",
    "qryTagesberichtKassa",
    "qrytblMünzliste",
    "qrytblMünzlisteJournalABuEB",
    "qryVignettenUmsatz"};
const QSet<QByteArray> dateFilterHashes{
    "dd53bc871702a225285fd9c1c7bf66b4e95414f457aae401e3e6a442de5e1caf",
    "0c05875192b34a6ae31d0929227e8e86eab3bc0bb0d1785e7bf79c4ccbbe3044",
    "8c50591d9badb66b4842c5df4a84384fb7d9f7cb9fa724ab788ad61021100255",
    "223132c09574d3477409de4a557540e3f2b85dddf7d9f7fcf7c419b1fe39632f",
    "2c2c6d97a6bd3168396880060c905c2548364de2408dfa82aa23428585f631e5"};
// Compare the five exact saved date filters against their unfiltered original
// SELECT and an actually present input, never a guessed date or row value.
std::optional<int> bindDateWitness(QSqlDatabase db,const QString& source,const AccessQueryPlan& plan,const std::shared_ptr<VbaObject>& definition) {
    const auto where=plan.sql.lastIndexOf("WHERE",-1,Qt::CaseInsensitive);assert(where>=0&&plan.parameters.size()==1);
    auto predicate=plan.sql.mid(where);predicate.remove('(');predicate.remove(')');
    const auto left=QRegularExpression(R"filter(:la_parameter_\d+\s*=\s*(?:"((?:[^"]|"")+)"|([\p{L}_][\p{L}\p{N}_]*)))filter").match(predicate);
    const auto right=QRegularExpression(R"filter((?:"((?:[^"]|"")+)"|([\p{L}_][\p{L}\p{N}_]*))\s*=\s*:la_parameter_\d+)filter").match(predicate);
    assert(left.hasMatch()||right.hasMatch());const auto filter=left.hasMatch()?left:right;
    auto field=filter.captured(1).isEmpty()?filter.captured(2):filter.captured(1);field.replace("\"\"","\"");
    auto whereSource=QRegularExpression(R"(\bWHERE\b)",QRegularExpression::CaseInsensitiveOption).globalMatch(source);
    const auto header=source.indexOf(';');assert(header>=0&&whereSource.hasNext());const auto start=whereSource.next().capturedStart();assert(start>header&&!whereSource.hasNext());
    const auto unfiltered=compileAccessQuery(source.mid(header+1,start-header-1).trimmed());assert(unfiltered.parameters.isEmpty()&&unfiltered.daoQueryType==0);
    const auto data=executeAccessQueryPlan(db,unfiltered,{});int column=-1;
    for(int i=0;i<data.columns.size();++i)if(data.columns[i].compare(field,Qt::CaseInsensitive)==0){assert(column<0);column=i;}
    assert(column>=0);QVariant input;for(const auto& row:data.rows)if(!row[column].isNull()){input=row[column];break;}
    if(input.isNull())return std::nullopt;
    int count=0;for(const auto& row:data.rows)if(row[column]==input)++count;assert(count>0);
    definition->member("Parameters",{VbaValue::string(plan.parameters.front().name.toStdString())}).object->assign("Value",qtFieldValue(input,data.columnTypes.value(column)));
    return count;
}
}
int main(int argc,char** argv) {
    QCoreApplication app(argc,argv);assert(argc==4);
    const QDir root(QString::fromLocal8Bit(argv[1]));const auto sourceFile=QString::fromLocal8Bit(argv[2]);
    const QByteArray expected="d9ff0f9d002b3ab59b3336a34e6c09d9c058d5b9b944b754259a78e277e77102";
    assert(fileHash(sourceFile)==expected);
    const auto manifest=QJsonDocument::fromJson(readFile(root.filePath("manifest.json"))).object();
    assert(manifest["access"].toObject()["version"].toString()=="11.0"&&manifest["source"].toObject()["sha256"].toString().toLatin1()==expected);
    const auto inventory=QJsonDocument::fromJson(readFile(QString::fromLocal8Bit(argv[3]))).object();
    QMap<QString,int> originalTypes;for(const auto& item:inventory["queries"].toArray()) {
        const auto q=item.toObject();const auto name=q["name"].toString();assert(!name.isEmpty()&&!originalTypes.contains(name)&&!q["external_connection"].toBool());
        const int type=q["type"].toInt(-1);assert(type==0||type==48);originalTypes.insert(name,type);
    }
    assert(originalTypes.size()==100);
    QTemporaryDir tmp;assert(tmp.isValid());auto db=QSqlDatabase::addDatabase("QSQLITE");db.setDatabaseName(tmp.filePath("exact-query.linaccess"));assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE _la_import_log(source_file,kind,name,status,details)"));assert(importAccessDatabase(db,sourceFile)==29);
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,status TEXT,format TEXT,source_bytes BLOB,source_sha256 TEXT)"));
    QMap<QString,QByteArray> hashes;QJsonArray metadata;
    for(const auto& item:manifest["objects"].toArray()) {
        const auto a=item.toObject();const auto kind=a["kind"].toString(),name=a["name"].toString();if(kind!="query"&&kind!="query_metadata")continue;
        const auto bytes=readFile(root.filePath(a["file"].toString()));assert(digest(bytes)==a["sha256"].toString().toLatin1());
        if(kind=="query") {assert(a["status"].toString()=="source_only"&&!hashes.contains(name)&&originalTypes.contains(name));hashes.insert(name,digest(bytes));}
        else {assert(metadata.isEmpty());const auto payload=QJsonDocument::fromJson(bytes).object();assert(payload["format"].toString()=="linaccess-access-query-fields-v1"&&!payload["records_executed"].toBool(true));metadata=payload["queries"].toArray();}
        assert(q.prepare("INSERT INTO _la_access_artifacts(kind,name,status,format,source_bytes,source_sha256) VALUES(?,?,?,?,?,?)"));q.addBindValue(kind);q.addBindValue(name);q.addBindValue(a["status"].toString());q.addBindValue(a["format"].toString());q.addBindValue(bytes);q.addBindValue(QString::fromLatin1(expected));assert(q.exec());q.finish();
    }
    assert(hashes.size()==98&&metadata.size()==98);
    QSet<QString> missing;for(auto it=originalTypes.cbegin();it!=originalTypes.cend();++it)if(!hashes.contains(it.key()))missing.insert(it.key());
    assert((missing==QSet<QString>{"~sq_dDruck ltzte Re Bon~sq_dArtikelNr","~sq_dDruckBonReSearch~sq_dArtikelNr"}));
    // These two hidden QueryDefs were not exported by the Bridge, but the
    // exact MDB still stores their query definitions. MDBTools reconstructs
    // both as the same original lookup; this independently confirms the
    // missing table, without pretending these are byte-identical COM SQL.
    AccessCatalog catalog(sourceFile);QSet<QString> mdbQueries;
    for(const auto& item:catalog.objects())if(item.kind=="query")mdbQueries.insert(item.name);
    assert(mdbQueries.size()==100);for(auto it=originalTypes.cbegin();it!=originalTypes.cend();++it)assert(mdbQueries.contains(it.key()));
    assert(!db.tables(QSql::Tables).contains("tblReKopf",Qt::CaseInsensitive)&&!originalTypes.contains("tblReKopf"));
    for(const auto& name:missing) {
        const auto sql=catalog.querySql(name);assert(sql=="SELECT [tblReKopf].[ReNr] FROM [tblReKopf]");
        const auto plan=compileAccessQuery(sql);assert(plan.daoQueryType==0&&plan.parameters.isEmpty());
        bool unresolved=false;try{(void)executeAccessQueryPlan(db,plan,{});}catch(const VbaRuntimeError& error){unresolved=error.number==3078||error.number==3061;}
        assert(unresolved);
    }
    assert(installAccessQueryViews(db)>0);auto database=makeDaoDatabase(db);
    // Independently read the original MDB schema and relationships rather
    // than comparing the imported native catalog with its own sidecar.
    int indexFields=0,relationFields=0;
    for(const auto& item:catalog.objects()) {
        if(item.kind!="table"||item.internal)continue;
        const auto schema=parseMdbSchema(catalog.tableSchema(item.name));
        QStringList columns;for(const auto& column:schema.columns)columns.append(column.name);
        const auto expected=checkedAccessSourceIndexes(schema.sourceIndexMetadata,columns);
        auto table=database->member("TableDefs",{VbaValue::string(item.name.toStdString())}).object;
        auto indexes=table->member("Indexes",{}).object;
        int expectedIndexes=0;
        for(const auto& index:expected) {
            if(index.kind!=0&&index.kind!=1)continue;
            ++expectedIndexes;
            auto actual=indexes->member("Item",{VbaValue::string(index.name.toStdString())}).object;
            auto fields=actual->member("Fields",{}).object;
            assert(fields->member("Count",{}).asNumber()==index.columns.size());
            for(int i=0;i<index.columns.size();++i) {
                auto field=fields->member("Item",{VbaValue::integer(i)}).object;
                assert(field->member("Properties",{VbaValue::string("Name")}).object->scalarValue().asText()==index.columns[i].toStdString());
                assert(field->member("Properties",{VbaValue::string("Attributes")}).object->scalarValue().asNumber()==(index.descending[i]?1:0));
                ++indexFields;
            }
        }
        assert(indexes->member("Count",{}).asNumber()==expectedIndexes);
    }
    const auto sourceRelations=catalog.relationships();auto relations=database->member("Relations",{}).object;
    for(const auto& mapping:sourceRelations) {
        auto relation=relations->member("Item",{VbaValue::string(mapping.name.toStdString())}).object;
        auto field=relation->member("Fields",{VbaValue::integer(mapping.ordinal)}).object;
        assert(field->member("Properties",{VbaValue::string("Name")}).object->scalarValue().asText()==mapping.parentColumn.toStdString());
        assert(field->member("Properties",{VbaValue::string("ForeignName")}).object->scalarValue().asText()==mapping.childColumn.toStdString());
        ++relationFields;
    }
    assert(indexFields==68&&relationFields==8);

    // Compare named QueryDef Field properties with the actual Access 11
    // metadata, including a qualified duplicate projection and the exact
    // empty origins of calculated fields in both basket queries.
    int catalogFieldCount=0;
    for(const auto& item:metadata) {
        const auto m=item.toObject();const auto name=m["name"].toString();
        if(name!="qryBon"&&name!="qryBon2"&&name!="qry_tbl_dzt_angemeldet")continue;
        auto definition=database->member("QueryDefs",{VbaValue::string(name.toStdString())}).object;
        auto collection=definition->member("Fields",{}).object;const auto expectedFields=m["fields"].toArray();
        assert(collection->member("Count",{}).asNumber()==expectedFields.size());
        for(int i=0;i<expectedFields.size();++i) {
            const auto expectedField=expectedFields[i].toObject();
            auto field=collection->member("Item",{VbaValue::integer(i)}).object;
            const auto value=[&](const char* property){return field->member("Properties",{VbaValue::string(property)}).object->scalarValue();};
            assert(value("Name").asText()==expectedField["name"].toString().toStdString());
            assert(value("Type").asNumber()==expectedField["dao_type"].toInt());
            assert(value("Size").asNumber()==expectedField["size"].toInt());
            assert(value("SourceTable").asText()==expectedField["source_table"].toString().toStdString());
            assert(value("SourceField").asText()==expectedField["source_field"].toString().toStdString());
            assert(value("OrdinalPosition").asNumber()==i);
            ++catalogFieldCount;
        }
        definition->member("Close",{});
    }
    assert(catalogFieldCount==46);
    // Propagate known open-form prerequisites through parsed saved-query
    // dependencies, rather than counting a closed form as a valid empty result.
    QSet<QString> formRequired;QMap<QString,QStringList> dependencies;
    for(const auto& item:metadata) {
        const auto m=item.toObject();const auto name=m["name"].toString();const auto source=accessQuerySource(db,name);
        bool direct=false;
        for(const auto& p:m["parameters"].toArray()) {
            const auto param=p.toObject()["name"].toString();direct|=param.contains("formulare]",Qt::CaseInsensitive)||param.contains("forms]",Qt::CaseInsensitive);
        }
        try{direct|=compileAccessQuery(source).sql.contains("linaccess_jet_object_value");}catch(const VbaRuntimeError&){}
        if(direct)formRequired.insert(name.toCaseFolded());
        if(const auto refs=nativeSelectSourceReferences(source))dependencies.insert(name.toCaseFolded(),*refs);
    }
    for(bool changed=true;changed;) {
        changed=false;for(auto it=dependencies.cbegin();it!=dependencies.cend();++it)if(!formRequired.contains(it.key()))
            for(const auto& dep:it.value())if(formRequired.contains(dep.toCaseFolded())){formRequired.insert(it.key());changed=true;break;}
    }
    QMap<QString,int> counts;QSet<QString> seen;int selects=0,updates=0;
    for(const auto& item:metadata) {
        const auto m=item.toObject();const auto name=m["name"].toString();assert(!seen.contains(name)&&hashes.contains(name)&&hashes[name]==m["sql_sha256"].toString().toLatin1());seen.insert(name);
        const int type=m["query_type"].toInt(-1);assert(originalTypes[name]==type);type==0?++selects:++updates;
        QString category,target;int error=0;QByteArray before;
        assert(db.transaction());
        try {
            auto definition=database->member("QueryDefs",{VbaValue::string(name.toStdString())}).object;assert(definition->member("Type",{}).asNumber()==type);
            const auto source=accessQuerySource(db,name);const auto plan=compileAccessQuery(source);std::optional<int> dateCount;
            if(type==48) {
                // Only local, independently recognized UPDATEs on this disposable
                // copy. Never turn a missing table into an invented target.
                if(plan.daoQueryType!=48||plan.updateTarget.isEmpty()||!db.tables(QSql::Tables).contains(plan.updateTarget,Qt::CaseInsensitive))category="action_target_unavailable";
                else {target=plan.updateTarget;before=snapshot(db,target);definition->member("Execute",{VbaValue::numeric(128)});assert(definition->member("RecordsAffected",{}).asNumber()>=0);category="action_rolled_back";}
            } else {
                assert(type==0);bool formContext=formRequired.contains(name.toCaseFolded())||plan.sql.contains("linaccess_jet_object_value");
                for(const auto& p:m["parameters"].toArray()){const auto parameter=p.toObject()["name"].toString();formContext|=parameter.contains("formulare]",Qt::CaseInsensitive)||parameter.contains("forms]",Qt::CaseInsensitive);}
                if(dateFilterHashes.contains(hashes[name])) {
                    dateCount=bindDateWitness(db,source,plan,definition);if(!dateCount)category="date_witness_missing";
                } else if(formContext) category="live_form_required";
                else if(!plan.parameters.isEmpty()||!m["parameters"].toArray().isEmpty())category="unbound_parameter";
                if(category.isEmpty()) {
                    auto rows=definition->member("OpenRecordset",{VbaValue::numeric(4)}).object;
                    if(!rows->member("EOF",{}).truthy())rows->member("MoveLast",{});
                    const auto count=rows->member("RecordCount",{}).asNumber();assert(count>=0&&(!dateCount||count==*dateCount));
                    const auto fields=rows->member("Fields",{}).object->enumerate();const auto observed=m["fields"].toArray();bool matching=observed.isEmpty()||static_cast<int>(fields.size())==observed.size();
                    if(matching&&!observed.isEmpty())for(int i=0;i<observed.size();++i)matching&=fields[i].object->member("Name",{}).asText()==observed[i].toObject()["name"].toString().toStdString();
                    if(name=="qry_tbl_dzt_angemeldet")verifyOriginalLoginProjection(db,plan,rows);
                    rows->member("Close",{});
                    category=!matching?"projection_mismatch":dateCount?"date_witness_verified":"standalone_executed";
                }
            }
            definition->member("Close",{});
        } catch(const VbaRuntimeError& e) {error=e.number;category="native_error_"+QString::number(error);}
          catch(const std::runtime_error&) {category="native_exception";}
        assert(db.rollback());if(!target.isEmpty())assert(snapshot(db,target)==before);
        assert(!category.isEmpty());
        if(standaloneBaseline.contains(name))assert(category=="standalone_executed");
        if(dateFilterHashes.contains(hashes[name]))assert(category=="date_witness_verified");
        ++counts[category];
        // Private local diagnostic (the CI wrapper only prints aggregate counts).
        std::cout<<"Query diagnostic: "<<name.toStdString()<<" => "<<category.toStdString()<<'\n';
    }
    assert(selects==96&&updates==2&&seen.size()==98&&fileHash(sourceFile)==expected);
    assert(counts.value("standalone_executed")>=73&&counts.value("date_witness_verified")==5);
    // This second original query is genuinely ambiguous: date alone matches
    // several invoice numbers. Count the conflicting date/target groups
    // independently instead of silently assigning an arbitrary invoice.
    assert(q.exec("SELECT COUNT(*) FROM (SELECT Datum FROM tblRechnungskopf GROUP BY Datum HAVING COUNT(DISTINCT ReNr)>1)")&&q.next()&&q.value(0).toInt()==40);q.finish();
    assert(q.exec("WITH conflicts AS (SELECT Datum FROM tblRechnungskopf GROUP BY Datum HAVING COUNT(DISTINCT ReNr)>1) SELECT COUNT(*) FROM tblRechnungenDetails d JOIN conflicts c ON d.Datum=c.Datum")&&q.next()&&q.value(0).toInt()==76);q.finish();
    std::cout<<"Exact original joined invoice update: 40 ambiguous source dates, 76 affected candidate target rows; independent conflict check\n";
    int categorized=0;for(auto it=counts.cbegin();it!=counts.cend();++it){categorized+=it.value();std::cout<<"Exact Kassa query class: "<<it.key().toStdString()<<"="<<it.value()<<'\n';}
    assert(categorized==98);std::cout<<"Exact Kassa query inventory: 100 catalog entries, 98 hash-matched Bridge SQL sources, 2 MDBTools lookup sources; original unchanged.\n";
}
