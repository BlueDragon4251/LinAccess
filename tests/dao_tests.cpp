#include <QLocale>
#include "native_field_defaults.hpp"
#include "access_table_import.hpp"
#include "access_table_model.hpp"
#include <QDateTime>
#include <QFile>
#include <QCryptographicHash>
#include "dao_database.hpp"
#include "native_output_to.hpp"
#include "native_schema_editor.hpp"
#include "vba_array.hpp"
#include "vba_decimal.hpp"
#include "vba_currency.hpp"
#include <QFileInfo>
#include <bit>
#include <array>
#include "vba_qt_value.hpp"
#include "access_query.hpp"
#include "sqlite_execution.hpp"
#include "jet_sql_functions.hpp"
#include "vba_module_context.hpp"
#include "vba_runtime.hpp"
#include <QCoreApplication>
#include <QSqlQuery>
#include <QSqlRecord>
#include <QSqlDriver>
#include <QSqlError>
#include <QJsonDocument>
#include <QJsonArray>
#include <QJsonObject>
#include <QDir>
#include <QTemporaryDir>
#include <QTemporaryFile>
#include <QXmlStreamReader>
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>
#include <iostream>
#include <map>
#include <tuple>
#include <limits>
#include <cmath>
#include <thread>

class Host final : public linaccess::VbaHost {
public:
    explicit Host(QSqlDatabase db) : db_(db) {}
    std::shared_ptr<linaccess::VbaObject> databaseEngine() override { return linaccess::makeDaoEngine(db_); }
    std::shared_ptr<linaccess::VbaObject> currentDatabase() override { return linaccess::makeDaoDatabase(db_); }
    std::map<std::string,std::optional<std::string>> fields;
    std::optional<std::string> field(std::string_view name) override { return fields[std::string(name)]; }
    void setField(std::string_view name, std::optional<std::string> value) override { fields[std::string(name)] = std::move(value); }
    void message(std::string_view) override { assert(false); }
    void saveRecord() override { assert(false); }
private:
    QSqlDatabase db_;
};
void testDaoCursors();
void testDaoTransactions();
void testDaoIndexes() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-indexes"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE keyed(primary_a INTEGER NOT NULL,primary_b INTEGER NOT NULL,other_key INTEGER,PRIMARY KEY(primary_a DESC,primary_b ASC))"));
    assert(sql.exec("CREATE INDEX keyed_ActualSecondary ON keyed(other_key ASC,primary_b DESC)"));
    assert(sql.exec("CREATE TABLE _la_access_indexes(table_name TEXT PRIMARY KEY,definition TEXT NOT NULL)"));
    QJsonObject definition{{"version",1},{"source_table","keyed"},{"columns",QJsonArray{"primary_a","primary_b","other_key"}},
        {"indexes",QJsonArray{
            QJsonObject{{"name","NamedPrimary"},{"kind",1},{"flags",137},{"fields",QJsonArray{QJsonObject{{"name","primary_a"},{"descending",true}},QJsonObject{{"name","primary_b"},{"descending",false}}}}},
            QJsonObject{{"name","ActualSecondary"},{"kind",0},{"flags",128},{"fields",QJsonArray{QJsonObject{{"name","other_key"},{"descending",false}},QJsonObject{{"name","primary_b"},{"descending",true}}}}}}}};
    const auto store=[&] { sql.prepare("INSERT OR REPLACE INTO main._la_access_indexes VALUES('keyed',?)"); sql.addBindValue(QJsonDocument(definition).toJson(QJsonDocument::Compact)); assert(sql.exec()); sql.finish(); }; store();
    auto database=linaccess::makeDaoDatabase(db); auto table=database->member("TableDefs",{VbaValue::string("keyed")}).object;
    auto indexes=table->member("Indexes",{}).object; auto primary=indexes->member("Item",{VbaValue::string("namedprimary")}).object;
    auto field=primary->member("Fields",{VbaValue::string("PRIMARY_A")}).object;
    assert(indexes->member("Count",{}).asNumber()==2 && indexes->member("Count",{}).numericType==VbaValue::NumericType::Integer);
    assert(primary==table->member("Indexes",{VbaValue::numeric(0)}).object && primary==indexes->enumerate()[0].object);
    assert(field->member("Attributes",{}).asNumber()==1 && field->member("Attributes",{}).numericType==VbaValue::NumericType::Long);
    const auto error=[](const std::function<void()>& operation,int expected) { int number=0; try { operation(); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; } assert(number==expected); };
    error([&] { indexes->member("Item",{VbaValue{}}); },94);
    error([&] { indexes->member("Item",{VbaValue::numeric(2)}); },3265);
    error([&] { indexes->member("Refresh",{VbaValue::numeric(1)}); },450);
    error([&] { primary->assign("Name",VbaValue::string("renamed")); },383);
    error([&] { field->assign("Attributes",VbaValue::numeric(0)); },383);
    error([&] { primary->member("Foreign",{}); },3251);
    error([&] { field->member("Type",{}); },3251);
    auto fieldProperties=field->member("Properties",{}).object;
    auto fieldName=field->member("Properties",{VbaValue::string("Name")}).object;
    auto fieldAttributes=fieldProperties->member("Item",{VbaValue::string("aTTRIBUTES")}).object;
    assert(fieldName->scalarValue().asText()=="primary_a"&&fieldName->member("Type",{}).asNumber()==10);
    assert(fieldAttributes->scalarValue().asNumber()==1&&fieldAttributes->scalarValue().numericType==VbaValue::NumericType::Long&&fieldAttributes->member("Type",{}).asNumber()==4);
    assert(fieldAttributes==field->member("Properties",{VbaValue::string("Attributes")}).object);
    auto ascending=primary->member("Fields",{VbaValue::integer(1)}).object;
    assert(ascending->member("Properties",{VbaValue::string("Attributes")}).object->scalarValue().asNumber()==0);
    error([&]{fieldAttributes->assign("Value",VbaValue::longInteger(0));},383);
    error([&]{field->member("OrdinalPosition",{});},3251);
    for(const auto* name:{"OrdinalPosition","Type","ForeignName","Size"})error([&]{field->member("Properties",{VbaValue::string(name)});},3251);
    error([&]{fieldProperties->member("Count",{});},3251);error([&]{fieldProperties->member("Item",{VbaValue::integer(0)});},3251);
    auto properties=primary->member("Properties",{}).object;
    auto unique=properties->member("Item",{VbaValue::string("UNIQUE")}).object;
    assert(unique==primary->member("Properties",{VbaValue::string("Unique")}).object);
    assert(unique->member("Name",{}).asText()=="Unique" && unique->scalarValue().truthy());
    assert(unique->member("Type",{}).numericType==VbaValue::NumericType::Integer && unique->member("Type",{}).asNumber()==1);
    properties->member("Refresh",{});
    error([&] { properties->member("Refresh",{VbaValue::integer(1)}); },450);
    error([&] { properties->member("Item",{VbaValue{}}); },94);
    error([&] { properties->member("Item",{VbaValue::integer(1)}); },3251);
    error([&] { properties->member("Count",{}); },3251);
    error([&] { properties->enumerate(); },3251);
    error([&] { properties->member("Delete",{VbaValue::string("Unique")}); },383);
    error([&] { unique->assign("Value",VbaValue::logical(false)); },383);
    error([&] { primary->assignIndexedMember("Properties",{VbaValue::string("Unique")},VbaValue::logical(false)); },383);
    error([&] { primary->member("Properties",{VbaValue::string("Foreign")}); },3251);
    assert(unique->scalarValue().truthy());
    auto countProperty=table->member("Properties",{VbaValue::string("RecordCount")}).object;
    assert(countProperty->member("Type",{}).asNumber()==4 && countProperty->scalarValue().asNumber()==0);
    assert(sql.exec("INSERT INTO main.keyed VALUES(1,2,3)"));
    assert(countProperty->scalarValue().asNumber()==1);
    error([&] { countProperty->assign("Value",VbaValue::integer(0)); },383);
    assert(sql.exec("DELETE FROM main.keyed"));
    assert(countProperty->scalarValue().asNumber()==0);
    Host host(db); const auto result=linaccess::executeVbaProcedure(R"VBA(Sub InspectIndexes()
Dim table As DAO.TableDef, indexes As DAO.Indexes, index As DAO.Index, fields As DAO.Fields, field As DAO.Field
Dim count As Long
Dim props As DAO.Properties, prop As DAO.Property
Set table=CurrentDb.TableDefs("keyed")
Set prop=table.Properties(Index:="Name")
If prop.Type<>dbText Or CStr(prop)<>"keyed" Then Err.Raise 5
Set indexes=table.Indexes
If Not TypeOf indexes Is DAO.Indexes Then Err.Raise 5
If indexes.Count<>2 Or VarType(indexes.Count)<>vbInteger Then Err.Raise 5
Set index=table.Indexes(Index:="NamedPrimary")
If Not TypeOf index Is DAO.Index Then Err.Raise 5
If Not (index Is indexes.Item(Index:=0)) Then Err.Raise 5
If Not index.Primary Or Not index.Unique Or Not index.Required Or index.IgnoreNulls Then Err.Raise 5
If VarType(index.Primary)<>vbBoolean Then Err.Raise 5
Set props=index.Properties
If Not TypeOf props Is DAO.Properties Then Err.Raise 5
Set prop=props.Item(Index:="PRIMARY")
If Not TypeOf prop Is DAO.Property Then Err.Raise 5
If prop.Type<>dbBoolean Or prop.Name<>"Primary" Or Not prop.Value Then Err.Raise 5
If Not (prop Is index.Properties("Primary")) Then Err.Raise 5
props.Refresh
Set fields=index.Fields
Set field=index.Fields(Index:="primary_a")
If field.Name<>"primary_a" Or field.Attributes<>dbDescending Or VarType(field.Attributes)<>vbLong Then Err.Raise 5
If index.Fields(1).Attributes<>0 Then Err.Raise 5
Set prop=field.Properties("Attributes")
If prop.Type<>dbLong Or CLng(prop)<>dbDescending Then Err.Raise 5
If CStr(field.Properties("Name"))<>"primary_a" Then Err.Raise 5
For Each index In indexes
For Each field In index.Fields
count=count+1
Next
Next
If count<>4 Then Err.Raise 5
indexes.Refresh
fields.Refresh
Me!IndexesChecked="yes"
End Sub)VBA","InspectIndexes",host);
    if(result.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Index VBA error="<<result.errorNumber<<", line="<<result.line<<'\n';
    assert(result.status==linaccess::VbaExecutionStatus::Completed && host.fields["IndexesChecked"]=="yes");
    assert(sql.exec("CREATE TEMP TABLE _la_access_indexes(bad)")); assert(sql.exec("CREATE TEMP TABLE keyed(bad)"));
    assert(indexes->member("Count",{}).asNumber()==2 && field->member("Name",{}).asText()=="primary_a");
    auto entries=definition["indexes"].toArray(); auto entry=entries[1].toObject(); entry["flags"]=0; entries[1]=entry; definition["indexes"]=entries; store();
    error([&] { unique->scalarValue(); },3420);
    error([&]{fieldAttributes->scalarValue();},3420);error([&]{fieldName->member("Name",{});},3420);
    error([&]{fieldProperties->member("Refresh",{});},3420);
    error([&] { unique->member("Name",{}); },3420);
    error([&] { properties->member("Refresh",{}); },3420);
    error([&] { field->member("Name",{}); },3420); primary=indexes->member("Item",{VbaValue::numeric(0)}).object;
    auto engine=linaccess::makeDaoEngine(db); engine->member("BeginTrans",{}); engine->member("Rollback",{});
    error([&] { primary->member("Name",{}); },3420); indexes=table->member("Indexes",{}).object;
    assert(sql.exec("CREATE INDEX main.unexpected_native ON keyed(other_key)")); error([&] { indexes->member("Count",{}); },3420);
    indexes=table->member("Indexes",{}).object; error([&] { indexes->member("Count",{}); },3251);
    assert(sql.exec("DROP INDEX main.unexpected_native")); indexes=table->member("Indexes",{}).object; assert(indexes->member("Count",{}).asNumber()==2);
    assert(sql.exec("CREATE TABLE missing_index_identity(id INTEGER)"));
    auto missing=database->member("TableDefs",{VbaValue::string("missing_index_identity")}).object->member("Indexes",{}).object;
    error([&] { missing->member("Count",{}); },3251);
    db.close(); error([&] { indexes->member("Count",{}); },3420);
    error([&] { countProperty->scalarValue(); },3420);
}

void testDaoSingleFields() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-single-fields"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE samples(id INTEGER4,sample REAL DEFAULT 0.1)"));
    assert(sql.exec("INSERT INTO samples VALUES(1,1.5),(2,NULL)"));
    assert(sql.exec("CREATE TABLE _la_table_schema(table_name TEXT PRIMARY KEY,definition TEXT NOT NULL)"));
    const QJsonArray metadata{QJsonObject{{"name","id"},{"source_type","INT"}},QJsonObject{{"name","sample"},{"source_type","SINGLE"}}};
    sql.prepare("INSERT INTO _la_table_schema VALUES('samples',?)"); sql.addBindValue(QJsonDocument(metadata).toJson(QJsonDocument::Compact)); assert(sql.exec()); sql.finish();
    auto rows=linaccess::makeDaoDatabase(db)->member("OpenRecordset",{VbaValue::string("samples")}).object;
    const auto field=rows->member("Fields",{VbaValue::string("sample")}).object;
    assert(field->member("Type",{}).asNumber()==6 && field->member("Value",{}).numericType==VbaValue::NumericType::Single);
    const auto error=[](const std::function<void()>& operation,int expected) { int number=0; try { operation(); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; } assert(number==expected); };
    rows->member("Edit",{}); rows->assignItem("sample",VbaValue::numeric(16777217.0));
    assert(rows->item("sample").asNumber()==16777216.0 && rows->item("sample").numericType==VbaValue::NumericType::Single);
    error([&] { rows->assignItem("sample",VbaValue::numeric(1e40)); },6);
    error([&] { rows->assignItem("sample",VbaValue::string("invalid")); },13);
    error([&] { rows->assignItem("sample",VbaValue::numeric(1e-50)); },3251);
    assert(rows->item("sample").asNumber()==16777216.0);
    rows->member("Update",{});
    assert(sql.exec("SELECT sample FROM samples WHERE id=1") && sql.next() && sql.value(0).toDouble()==16777216.0); sql.finish();
    auto clone=rows->member("Clone",{}).object; clone->member("MoveFirst",{}); assert(clone->item("sample").numericType==VbaValue::NumericType::Single); clone->member("Close",{});
    rows->member("MoveNext",{}); assert(rows->item("sample").kind==VbaValue::Kind::Null);
    rows->member("Edit",{}); rows->assignItem("sample",VbaValue::empty()); assert(rows->item("sample").asNumber()==0 && rows->item("sample").numericType==VbaValue::NumericType::Single);
    rows->assignItem("sample",VbaValue{}); assert(rows->item("sample").kind==VbaValue::Kind::Null); rows->member("CancelUpdate",{});
    rows->member("AddNew",{}); assert(rows->item("sample").numericType==VbaValue::NumericType::Single && rows->item("sample").asNumber()==static_cast<double>(0.1f)); rows->member("CancelUpdate",{});
    rows->member("Close",{});
    Host host(db); const auto result=linaccess::executeVbaProcedure(R"VBA(Sub InspectSingles()
Dim rows As DAO.Recordset
Set rows=CurrentDb.OpenRecordset("samples")
If VarType(rows!sample)<>vbSingle Then Err.Raise 5
rows.Edit
rows!sample=0.1
If VarType(rows!sample)<>vbSingle Or rows!sample<>CSng(0.1) Then Err.Raise 5
rows.Update
rows.Requery
If VarType(rows!sample)<>vbSingle Or rows!sample<>CSng(0.1) Then Err.Raise 5
rows.MoveNext
If Not IsNull(rows!sample) Then Err.Raise 5
rows.Close
Me!SingleChecked="yes"
End Sub)VBA","InspectSingles",host);
    if(result.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Single VBA error="<<result.errorNumber<<", line="<<result.line<<'\n';
    assert(result.status==linaccess::VbaExecutionStatus::Completed && host.fields["SingleChecked"]=="yes");
    assert(sql.exec("CREATE TABLE ordinary_double(value REAL)")); assert(sql.exec("INSERT INTO ordinary_double VALUES(0.1)"));
    auto ordinary=linaccess::makeDaoDatabase(db)->member("OpenRecordset",{VbaValue::string("ordinary_double")}).object;
    assert(ordinary->item("value").numericType==VbaValue::NumericType::Double); ordinary->member("Close",{});
    assert(sql.exec("UPDATE samples SET sample=1e40 WHERE id=1"));
    auto invalid=linaccess::makeDaoDatabase(db)->member("OpenRecordset",{VbaValue::string("samples")}).object;
    error([&] { invalid->item("sample"); },6); invalid->member("Close",{}); db.close();
}

void testDaoRelations() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-relations"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE primary_rows(primary_a INTEGER,primary_b INTEGER,PRIMARY KEY(primary_a,primary_b))"));
    assert(sql.exec("CREATE TABLE foreign_rows(foreign_a INTEGER,foreign_b INTEGER,FOREIGN KEY(foreign_a,foreign_b) REFERENCES primary_rows(primary_a,primary_b) ON UPDATE CASCADE)"));
    assert(sql.exec("CREATE TABLE _la_access_relations(source_file TEXT,name TEXT,flags INTEGER,ordinal INTEGER,child_table TEXT,child_column TEXT,parent_table TEXT,parent_column TEXT)"));
    assert(sql.exec("INSERT INTO _la_access_relations VALUES('technical','CompositeReference',256,0,'foreign_rows','foreign_a','primary_rows','primary_a'),('technical','CompositeReference',256,1,'foreign_rows','foreign_b','primary_rows','primary_b')"));
    const auto error=[](const std::function<void()>& operation,int expected) { int number=0; try { operation(); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; } assert(number==expected); };
    auto database=linaccess::makeDaoDatabase(db);
    auto relations=database->member("Relations",{}).object;
    auto relation=relations->member("Item",{VbaValue::string("compositereference")}).object;
    auto fields=relation->member("Fields",{}).object;
    auto field=fields->member("Item",{VbaValue::string("PRIMARY_A")}).object;
    assert(relation==database->member("Relations",{VbaValue::numeric(0)}).object);
    assert(relations->member("Count",{}).asNumber()==1 && relations->member("Count",{}).numericType==VbaValue::NumericType::Integer);
    assert(fields->member("Count",{}).asNumber()==2 && field->member("Name",{}).asText()=="primary_a" && field->member("ForeignName",{}).asText()=="foreign_a");
    assert(field==fields->enumerate().front().object && relation==relations->enumerate().front().object);
    error([&] { relations->member("Item",{VbaValue{}}); },94);
    error([&] { relations->member("Item",{VbaValue::numeric(1)}); },3265);
    error([&] { relations->member("Refresh",{VbaValue::numeric(1)}); },450);
    error([&] { relation->assign("Name",VbaValue::string("renamed")); },383);
    error([&] { field->assign("ForeignName",VbaValue::string("other")); },383);
    error([&] { field->member("Type",{}); },3251);
    auto fieldProperties=field->member("Properties",{}).object;
    auto fieldName=field->member("Properties",{VbaValue::string("Name")}).object;
    auto foreignName=fieldProperties->member("Item",{VbaValue::string("FOReignNAME")}).object;
    assert(fieldName->scalarValue().asText()=="primary_a"&&fieldName->member("Type",{}).asNumber()==10);
    assert(foreignName->scalarValue().asText()=="foreign_a"&&foreignName->member("Type",{}).asNumber()==10);
    assert(foreignName==field->member("Properties",{VbaValue::string("ForeignName")}).object);
    error([&]{foreignName->assign("Value",VbaValue::string("other"));},383);
    error([&]{field->member("OrdinalPosition",{});},3251);
    for(const auto* name:{"OrdinalPosition","Attributes","Type","Size","SourceTable"})error([&]{field->member("Properties",{VbaValue::string(name)});},3251);
    error([&]{fieldProperties->member("Count",{});},3251);
    auto foreign=relation->member("Properties",{VbaValue::string("foreigntable")}).object;
    assert(foreign->member("Type",{}).asNumber()==10 && foreign->scalarValue().asText()=="foreign_rows");
    error([&] { foreign->assignDefaultMember({},VbaValue::string("changed")); },383);
    Host host(db);
    const auto result=linaccess::executeVbaProcedure(R"VBA(Sub InspectRelations()
Dim relations As DAO.Relations, relation As DAO.Relation, fields As DAO.Fields, field As DAO.Field
Dim database As DAO.Database, total As Long
Set database=CurrentDb
Set relations=database.Relations
If Not TypeOf relations Is DAO.Relations Then Err.Raise 5
If VarType(relations.Count)<>vbInteger Or relations.Count<>1 Then Err.Raise 5
Set relation=database.Relations(Index:="CompositeReference")
If Not TypeOf relation Is DAO.Relation Then Err.Raise 5
If Not (relation Is relations.Item(Index:=0)) Then Err.Raise 5
If relation.Table<>"primary_rows" Or relation.ForeignTable<>"foreign_rows" Then Err.Raise 5
If VarType(relation.Attributes)<>vbLong Or relation.Attributes<>dbRelationUpdateCascade Then Err.Raise 5
If relation.Properties("Attributes").Type<>dbLong Then Err.Raise 5
If relation.Properties("Attributes").Value<>dbRelationUpdateCascade Then Err.Raise 5
If relation.Properties("Table").Value<>"primary_rows" Then Err.Raise 5
Set fields=relation.Fields
Set field=relation.Fields(Index:="primary_b")
If field.Name<>"primary_b" Or field.ForeignName<>"foreign_b" Then Err.Raise 5
If CStr(field.Properties("ForeignName"))<>"foreign_b" Or field.Properties("ForeignName").Type<>dbText Then Err.Raise 5
For Each relation In relations
For Each field In relation.Fields
total=total+1
Next
Next
If total<>2 Then Err.Raise 5
relations.Refresh
fields.Refresh
Me!RelationsChecked="yes"
End Sub)VBA","InspectRelations",host);
    if(result.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Relation VBA error="<<result.errorNumber<<", line="<<result.line<<'\n';
    assert(result.status==linaccess::VbaExecutionStatus::Completed && host.fields["RelationsChecked"]=="yes");
    assert(sql.exec("CREATE TEMP TABLE _la_access_relations(bad)"));
    assert(relations->member("Count",{}).asNumber()==1 && field->member("Name",{}).asText()=="primary_a");
    assert(sql.exec("UPDATE main._la_access_relations SET source_file='changed'"));
    error([&] { foreign->member("Type",{}); },3420);
    error([&]{foreignName->scalarValue();},3420);error([&]{fieldName->member("Name",{});},3420);
    error([&]{fieldProperties->member("Refresh",{});},3420);
    error([&] { field->member("Name",{}); },3420);
    relation=relations->member("Item",{VbaValue::numeric(0)}).object;
    auto engine=linaccess::makeDaoEngine(db); engine->member("BeginTrans",{});
    assert(sql.exec("UPDATE main._la_access_relations SET source_file='transient'"));
    auto transient=relations->member("Item",{VbaValue::numeric(0)}).object;
    engine->member("Rollback",{});
    error([&] { transient->member("Name",{}); },3420);
    error([&] { relation->member("Name",{}); },3420);
    relation=relations->member("Item",{VbaValue::numeric(0)}).object;
    assert(sql.exec("CREATE TABLE unknown_foreign(x INTEGER,y INTEGER,FOREIGN KEY(x,y) REFERENCES primary_rows(primary_a,primary_b))"));
    error([&] { relation->member("Name",{}); },3420);
    error([&] { relations->member("Count",{}); },3251);
    assert(sql.exec("DROP TABLE unknown_foreign"));
    assert(relations->member("Count",{}).asNumber()==1);
    assert(sql.exec("UPDATE main._la_access_relations SET flags=2"));
    error([&] { relations->member("Count",{}); },3251); // Enforced native key cannot silently become unenforced.
    assert(sql.exec("DROP TABLE foreign_rows"));
    assert(sql.exec("CREATE TABLE foreign_rows(foreign_a INTEGER,foreign_b INTEGER)"));
    assert(relations->member("Count",{}).asNumber()==1); // Genuine imported don't-enforce metadata remains visible.
    assert(sql.exec("UPDATE main._la_access_relations SET ordinal=3 WHERE ordinal=1"));
    error([&] { relations->member("Count",{}); },3251);
    db.close(); error([&] { relations->member("Count",{}); },3420);
}

void testTableDefSchemaFields() {
    auto db=QSqlDatabase::addDatabase("QSQLITE","tabledef-schema-fields"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE schema_rows(id INTEGER4,amount CURRENCY_REAL,payload BLOB)"));
    assert(sql.exec("CREATE TABLE source_rows(label TEXT,amount REAL,memo TEXT,enabled INTEGER)"));
    assert(sql.exec("CREATE TABLE _la_table_schema(table_name TEXT PRIMARY KEY,definition TEXT NOT NULL)"));
    const QJsonArray sourceFields{
        QJsonObject{{"name","label"},{"source_type","VARCHAR"}},QJsonObject{{"name","amount"},{"source_type","DOUBLE"}},
        QJsonObject{{"name","memo"},{"source_type","MEMO"}},QJsonObject{{"name","enabled"},{"source_type","BOOLEAN"}}};
    sql.prepare("INSERT INTO _la_table_schema VALUES('source_rows',?)"); sql.addBindValue(QJsonDocument(sourceFields).toJson(QJsonDocument::Compact)); assert(sql.exec()); sql.finish();
    Host host(db);
    const auto result=linaccess::executeVbaProcedure(R"VBA(Sub InspectSchema()
Dim table As DAO.TableDef, fields As DAO.Fields, field As DAO.Field, count As Long, positions As Long
Set table=CurrentDb.TableDefs("schema_rows")
Set fields=table.Fields
If Not TypeOf fields Is DAO.Fields Then Err.Raise 5
If fields.Count<>3 Then Err.Raise 5
Set field=fields.Item(Index:="amount")
If Not TypeOf field Is DAO.Field Then Err.Raise 5
If field.Type<>5 Or field.OrdinalPosition<>1 Then Err.Raise 5
If field.Size<>8 Or VarType(field.Size)<>vbLong Then Err.Raise 5
If table.Fields("payload").Size<>0 Then Err.Raise 5
If table.Fields("id").Size<>4 Then Err.Raise 5
If table.Fields(0).Name<>"id" Then Err.Raise 5
For Each field In fields
count=count+1
positions=positions+field.OrdinalPosition
Next
If count<>3 Or positions<>3 Then Err.Raise 5
Dim database As DAO.Database, definitions As DAO.TableDefs, query As DAO.QueryDef
Set database=CurrentDb
Set definitions=database.TableDefs
Set table=database.TableDefs(Index:="schema_rows")
If Not (table Is definitions.Item(Index:="schema_rows")) Then Err.Raise 5
If table.RecordCount<>0 Or VarType(table.RecordCount)<>vbLong Then Err.Raise 5
definitions.Refresh
If Not (table Is definitions.Item(Index:="schema_rows")) Then Err.Raise 5
Set query=database.CreateQueryDef("","SELECT id,amount,payload FROM schema_rows")
Set fields=query.Fields
If Not TypeOf fields Is DAO.Fields Then Err.Raise 5
Set field=query.Fields(Index:="amount")
If Not TypeOf field Is DAO.Field Then Err.Raise 5
If field.Type<>dbCurrency Or field.Size<>8 Then Err.Raise 5
If fields.Item(Index:=0).Name<>"id" Then Err.Raise 5
count=0
For Each field In fields
count=count+1
Next
If count<>3 Then Err.Raise 5
fields.Refresh
query.Close
Set fields=table.Fields
fields.Refresh
Me!SchemaFields="checked"
End Sub
)VBA","InspectSchema",host);
    assert(result.status==linaccess::VbaExecutionStatus::Completed && host.fields["SchemaFields"]=="checked");
    const auto origins=host.currentDatabase()->member("TableDefs",{linaccess::VbaValue::string("source_rows")}).object->member("Fields",{}).object;
    const int expectedTypes[]{10,7,12,1};
    for(int i=0;i<4;++i) assert(origins->member("Item",{linaccess::VbaValue::longInteger(i)}).object->member("Type",{}).number==expectedTypes[i]);
    assert(origins->member("Item",{linaccess::VbaValue::longInteger(1)}).object->member("Size",{}).number==8);
    assert(origins->member("Item",{linaccess::VbaValue::longInteger(2)}).object->member("Size",{}).number==0);
    bool unknownSize=false; try { origins->member("Item",{linaccess::VbaValue::longInteger(0)}).object->member("Size",{}); } catch(const linaccess::VbaRuntimeError& error) { unknownSize=error.number==3251; } assert(unknownSize);
    const auto emptyRows=host.currentDatabase()->member("OpenRecordset",{linaccess::VbaValue::string("schema_rows")}).object;
    assert(emptyRows->member("Fields",{linaccess::VbaValue::string("payload")}).object->member("Size",{}).number==0);
    assert(emptyRows->member("Fields",{linaccess::VbaValue::string("id")}).object->member("Size",{}).number==4); emptyRows->member("Close",{});
    auto table=host.currentDatabase()->member("TableDefs",{linaccess::VbaValue::string("schema_rows")}).object;
    auto fields=table->member("Fields",{}).object;
    auto field=fields->member("Item",{linaccess::VbaValue::string("id")}).object;
    assert(field->member("Type",{}).number==4);
    assert(sql.exec("ALTER TABLE schema_rows ADD COLUMN note TEXT"));
    bool stale=false;
    try { fields->member("Count",{}); } catch(const linaccess::VbaRuntimeError& error) { stale=error.number==3420; }
    assert(stale);
    stale=false; try { field->member("Name",{}); } catch(const linaccess::VbaRuntimeError& error) { stale=error.number==3420; } assert(stale);
    auto fresh=table->member("Fields",{}).object; assert(fresh->member("Count",{}).number==4);
    assert(sql.exec("CREATE TEMP VIEW _la_table_schema AS SELECT 'schema_rows' AS table_name,'[]' AS definition"));
    bool shadowed=false; try { fresh->member("Count",{}); } catch(const linaccess::VbaRuntimeError& error) { shadowed=error.number==3251; } assert(shadowed);
    assert(sql.exec("DROP VIEW temp._la_table_schema")); assert(fresh->member("Count",{}).number==4);

    db.close(); stale=false; try { fresh->member("Count",{}); } catch(const linaccess::VbaRuntimeError& error) { stale=error.number==3420; } assert(stale);
}
void testDaoTableGenerations() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-table-generations"); db.setDatabaseName(":memory:"); assert(db.open());
    const auto database=linaccess::makeDaoDatabase(db);
    const auto execute=[&](const char* source) { database->member("Execute",{VbaValue::string(source)}); };
    const auto error=[&](const std::function<void()>& operation,int expected) { int number=0; try { operation(); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; } assert(number==expected); };
    execute("CREATE TABLE epoch_rows(id INTEGER PRIMARY KEY,payload INTEGER4)"); execute("INSERT INTO epoch_rows VALUES(1,11)");
    const auto definitions=database->member("TableDefs",{}).object;
    const auto previous=definitions->item("epoch_rows").object;
    const auto schema=previous->member("Fields",{}).object;
    const auto rows=previous->member("OpenRecordset",{}).object;
    const auto field=rows->member("Fields",{VbaValue::string("payload")}).object;
    const auto clone=rows->member("Clone",{}).object;
    rows->member("Edit",{}); field->assign("Value",VbaValue::integer(777));
    QSqlQuery sql(db); assert(sql.exec("SELECT sql,rootpage FROM main.sqlite_schema WHERE name='epoch_rows'") && sql.next());
    const auto definition=sql.value(0).toString(); const auto root=sql.value(1).toLongLong(); sql.finish();
    execute("CREATE TABLE IF NOT EXISTS epoch_rows(id INTEGER PRIMARY KEY,payload INTEGER4)");
    error([&] { execute("CREATE TABLE epoch_rows(id INTEGER PRIMARY KEY,payload INTEGER4)"); },3010);
    assert(previous==definitions->item("epoch_rows").object && previous->member("Name",{}).asText()=="epoch_rows");
    execute("DROP\nTABLE [epoch_rows]"); execute("CREATE TABLE epoch_rows(id INTEGER PRIMARY KEY,payload INTEGER4)");
    execute("INSERT INTO epoch_rows VALUES(1,99)");
    assert(sql.exec("SELECT sql,rootpage FROM main.sqlite_schema WHERE name='epoch_rows'") && sql.next());
    assert(sql.value(0).toString()==definition && sql.value(1).toLongLong()==root); sql.finish();
    error([&] { (void)previous->member("Name",{}); },3420);
    error([&] { (void)schema->member("Count",{}); },3420);
    error([&] { rows->member("Update",{}); },3420);
    error([&] { rows->member("Requery",{}); },3420);
    error([&] { clone->member("Edit",{}); },3420);
    error([&] { (void)field->member("Name",{}); },3420);
    clone->member("Close",{}); rows->member("Close",{});
    assert(sql.exec("SELECT payload FROM epoch_rows") && sql.next() && sql.value(0).toInt()==99); sql.finish();
    const auto current=definitions->item("epoch_rows").object; assert(current!=previous);
    const auto fresh=current->member("OpenRecordset",{}).object;
    execute("ALTER TABLE epoch_rows ADD COLUMN extra INTEGER");
    assert(current==definitions->item("epoch_rows").object); fresh->member("Requery",{});
    assert(fresh->member("Fields",{}).object->member("Count",{}).asNumber()==3);
    const auto workspace=linaccess::makeDaoEngine(db)->defaultMember({VbaValue::integer(0)},true).object;
    const auto drop=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("DROP TABLE epoch_rows")}).object;
    workspace->member("BeginTrans",{}); drop->member("Execute",{}); workspace->member("Rollback",{});
    error([&] { (void)current->member("Name",{}); },3420); error([&] { fresh->member("Requery",{}); },3420); fresh->member("Close",{});
    const auto restored=definitions->item("epoch_rows").object;
    assert(restored!=current && restored->member("RecordCount",{}).asNumber()==1);
    assert(sql.exec("SELECT payload FROM epoch_rows") && sql.next() && sql.value(0).toInt()==99); sql.finish(); db.close();
}
void testSqlRgbDao() {
    auto db=QSqlDatabase::addDatabase("QSQLITE","sql-rgb-dao"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE color_rows(id INTEGER PRIMARY KEY,r REAL,g REAL,b REAL,packed INTEGER)"));
    assert(sql.exec("INSERT INTO color_rows VALUES(1,255,0,0,0),(2,0,255,0,0)"));
    assert(sql.exec("CREATE TABLE color_values(value INTEGER)"));
    Host host(db);
    {
        assert(sql.exec("CREATE TABLE depreciation_rows(period INTEGER,cost REAL,salvage REAL,life REAL)"));
        assert(sql.exec("INSERT INTO depreciation_rows VALUES(1,10000,1000,5),(2,10000,1000,5),(3,10000,1000,5),(4,10000,1000,5),(5,10000,1000,5)"));
        const auto definition=host.currentDatabase()->member("CreateQueryDef",{
            linaccess::VbaValue::string(""),linaccess::VbaValue::string("SELECT SLN(cost,salvage,life) AS straight,SYD(cost,salvage,life,period) AS accelerated,DDB(cost,salvage,life,period) AS declining FROM depreciation_rows ORDER BY period")}).object;
        const auto rows=definition->member("OpenRecordset",{}).object;
        const auto fields=rows->member("Fields",{}).object;
        double total=0,decliningBalance=10000;
        for(int i=0;i<5;++i) {
            assert(fields->member("Item",{linaccess::VbaValue::string("straight")}).object->member("Value",{}).asNumber()==1800);
            const auto depreciation=fields->member("Item",{linaccess::VbaValue::string("accelerated")}).object->member("Value",{}).asNumber();
            assert(depreciation==3000-i*600); total+=depreciation;
            const auto expectedDecline=std::min(decliningBalance*0.4,decliningBalance-1000);
            const auto decline=fields->member("Item",{linaccess::VbaValue::string("declining")}).object->member("Value",{}).asNumber();
            assert(std::abs(decline-expectedDecline)<1e-9); decliningBalance-=expectedDecline;
            rows->member("MoveNext",{});
        }
        assert(total==9000 && decliningBalance==1000 && rows->member("EOF",{}).truthy()); rows->member("Close",{});
    }
    {
        assert(sql.exec("CREATE TABLE financial_rows(id INTEGER PRIMARY KEY,rate REAL,periods INTEGER,payment REAL,principal REAL)"));
        assert(sql.exec("INSERT INTO financial_rows VALUES(1,0.01,12,-100,1000),(2,0,12,-100,1200)"));
        const auto definition=host.currentDatabase()->member("CreateQueryDef",{
            linaccess::VbaValue::string(""),linaccess::VbaValue::string("SELECT FV(rate,periods,payment) AS future,Pmt(rate,periods,principal) AS due,PV(rate,periods,payment) AS present,NPer(rate,Pmt(rate,periods,principal),principal) AS duration,Rate(periods,Pmt(rate,periods,principal),principal) AS effective_rate,IPmt(rate,1,periods,principal) AS interest,PPmt(rate,1,periods,principal) AS principal_paid FROM financial_rows ORDER BY id")}).object;
        const auto rows=definition->member("OpenRecordset",{}).object;
        const auto fields=rows->member("Fields",{}).object;
        const auto value=[&](const char* name) { return fields->member("Item",{linaccess::VbaValue::string(name)}).object->member("Value",{}).asNumber(); };
        double expected=0; for(int i=0;i<12;++i) expected=expected*1.01+100;
        assert(std::abs(value("future")-expected)<1e-9);
        double discounted=0,discountFactor=1; for(int i=0;i<12;++i) { discountFactor*=1.01; discounted+=100/discountFactor; }
        assert(std::abs(value("present")-discounted)<1e-9);
        double loan=1000; const auto due=value("due"); for(int i=0;i<12;++i) loan=loan*1.01+due;
        assert(std::abs(loan)<1e-9 && std::abs(value("duration")-12)<1e-9 && std::abs(value("effective_rate")-0.01)<1e-11);
        assert(value("interest")==-10 && std::abs(value("interest")+value("principal_paid")-due)<1e-9);
        rows->member("MoveNext",{});
        assert(value("future")==1200 && value("due")==-100);
        assert(value("present")==1200 && value("duration")==12 && std::abs(value("effective_rate"))<1e-11);
        assert(value("interest")==0 && value("principal_paid")==-100);
        rows->member("Close",{});
    }
    {
        assert(sql.exec("CREATE TABLE partition_rows(value INTEGER)"));
        assert(sql.exec("INSERT INTO partition_rows VALUES(-1),(0),(4),(5),(99),(100),(NULL)"));
        const auto definition=host.currentDatabase()->member("CreateQueryDef",{
            linaccess::VbaValue::string(""),linaccess::VbaValue::string("SELECT Partition(value,0,99,5) AS bucket,Count(*) AS n FROM partition_rows GROUP BY Partition(value,0,99,5) ORDER BY bucket")}).object;
        const auto rows=definition->member("OpenRecordset",{}).object;
        const std::vector<std::string> expected{"","   : -1","  0:  4","  5:  9"," 95: 99","100:   "};
        for (std::size_t i=0;i<expected.size();++i) {
            assert(!rows->member("EOF",{}).truthy());
            const auto fields=rows->member("Fields",{}).object;
            const auto bucket=fields->member("Item",{linaccess::VbaValue::string("bucket")}).object->member("Value",{});
            assert(i==0 ? bucket.kind==linaccess::VbaValue::Kind::Null : bucket.asText()==expected[i]);
            assert(fields->member("Item",{linaccess::VbaValue::string("n")}).object->member("Value",{}).asNumber()==(i==2 ? 2 : 1));
            rows->member("MoveNext",{});
        }
        assert(rows->member("EOF",{}).truthy());
        rows->member("Close",{});
    }
    const std::string retainedDao=R"VBA(Private database As DAO.Database
Public rows As DAO.Recordset
Sub ReadFieldArgument(ByVal value As DAO.Field)
Me!DaoObjectArgument=CStr(value.Value)
End Sub
Function ReadFieldFunction(ByVal value As DAO.Field) As Long
ReadFieldFunction=value.Value
End Function
Sub InitializeDao()
Set database=CurrentDb
Set rows=database.OpenRecordset("SELECT id FROM color_rows ORDER BY id")
If Not TypeOf database Is DAO.Database Then Err.Raise 5
If Not TypeOf rows Is DAO.Recordset Then Err.Raise 5
If Not TypeOf rows.Fields Is DAO.Fields Then Err.Raise 5
If Not TypeOf rows!id Is DAO.Field Then Err.Raise 5
ReadFieldArgument rows!id
Me!DaoObjectFunction=ReadFieldFunction(rows!id)
If TypeOf rows!id Is DAO.Recordset Then Err.Raise 5
If Not TypeOf rows.Clone Is DAO.Recordset Then Err.Raise 5
DBEngine.BeginTrans
DBEngine.CommitTrans
Me!DaoTypes=TypeName(database) & ":" & TypeName(rows) & ":" & TypeName(rows.Fields)
End Sub
Sub AdvanceDao()
rows.MoveNext
Me!DaoRetained=CStr(rows!id)
End Sub
Function ReturnDatabase() As DAO.Database
Set ReturnDatabase=database
End Function
Function OptionalDatabase(Optional ByVal value As DAO.Database=Nothing) As Boolean
OptionalDatabase=value Is Nothing
End Function
Sub CheckDao()
Dim returned As DAO.Database
Set returned=ReturnDatabase()
Me!DaoReturned=CStr(returned Is database)
Me!DaoOptional=CStr(OptionalDatabase()) & ":" & CStr(OptionalDatabase(database))
On Error Resume Next
Set rows=database
Me!DaoWrongType=CStr(Err.Number)
Me!DaoUnchanged=TypeName(rows) & ":" & CStr(rows!id)
End Sub
Sub ReleaseDao()
rows.Close
Set rows=Nothing
Set database=Nothing
End Sub
)VBA";
    const auto initializedDao=linaccess::executeVbaProcedure(retainedDao,"InitializeDao",host);
    if(initializedDao.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"TypeOf DAO error="<<initializedDao.errorNumber<<" line="<<initializedDao.line<<" explanation="<<initializedDao.explanation<<"\n";
    assert(initializedDao.status==linaccess::VbaExecutionStatus::Completed);
    assert(host.fields["DaoObjectArgument"]=="1" && host.fields["DaoObjectFunction"]=="1");
    assert(host.fields["DaoTypes"]=="Database:Recordset:Fields");
    assert(linaccess::executeVbaProcedure(retainedDao,"AdvanceDao",host).status==linaccess::VbaExecutionStatus::Completed && host.fields["DaoRetained"]=="2");
    const auto checkedDao=linaccess::executeVbaProcedure(retainedDao,"CheckDao",host);
    if(checkedDao.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Typed DAO error="<<checkedDao.errorNumber<<" line="<<checkedDao.line<<"\n";
    assert(checkedDao.status==linaccess::VbaExecutionStatus::Completed);
    assert(host.fields["DaoReturned"]=="True" && host.fields["DaoOptional"]=="True:False");
    assert(host.fields["DaoWrongType"]=="13" && host.fields["DaoUnchanged"]=="Recordset:2");
    assert(linaccess::executeVbaProcedure(retainedDao,"ReleaseDao",host).status==linaccess::VbaExecutionStatus::Completed);

    assert(sql.exec("CREATE TABLE native_indexed_fields(id INTEGER PRIMARY KEY,value TEXT)"));
    assert(sql.exec("INSERT INTO native_indexed_fields VALUES(1,'before')"));
    const auto indexedFields=linaccess::executeVbaProcedure(R"VBA(Sub IndexedFields()
Dim rows As DAO.Recordset, check As DAO.Recordset
Dim fields As Object, genericField As Object
Dim field As DAO.Field
Set rows=CurrentDb.OpenRecordset("native_indexed_fields")
rows.Edit
rows("value")="indexed"
Set fields=rows.Fields
If Not (fields Is rows.Fields) Then Err.Raise 5
Set genericField=fields.Item(Index:="VALUE")
If genericField.Name<>"value" Then Err.Raise 5
If Not (genericField Is rows.Fields(Index:="value")) Then Err.Raise 5
fields("value")="fields"
rows.Fields("value")="indexed-member"
Set field=rows.Fields("value")
Let field="typed-default"
Set genericField=field
genericField="final"
Me!DefaultFieldIdentity=CStr(field Is genericField)
Me!IndexedPending=rows("value")
Set check=CurrentDb.OpenRecordset("SELECT value FROM native_indexed_fields")
Me!IndexedBeforeUpdate=check!value
check.Close
rows.Update
Me!IndexedCommitted=rows("value")
rows.Close
End Sub
)VBA","IndexedFields",host);
    if(indexedFields.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Indexed DAO error="<<indexedFields.errorNumber<<" line="<<indexedFields.line<<"\n";
    assert(host.fields["DefaultFieldIdentity"]=="True");
    assert(indexedFields.status==linaccess::VbaExecutionStatus::Completed && host.fields["IndexedPending"]=="final" && host.fields["IndexedBeforeUpdate"]=="before" && host.fields["IndexedCommitted"]=="final");
    assert(sql.exec("SELECT value FROM native_indexed_fields WHERE id=1") && sql.next() && sql.value(0).toString()=="final"); sql.finish();

    assert(sql.exec("CREATE TABLE native_dictionary_values(value TEXT)"));
    const auto dictionarySql=linaccess::executeVbaProcedure(R"VBA(Sub DictionarySql()
Dim d As Object
Dim database As DAO.Database
Dim rows As DAO.Recordset
Dim batch As Variant
Set d=CreateObject("Scripting.Dictionary")
Set d("database")=CurrentDb
Set database=d("database")
database.Execute "INSERT INTO native_dictionary_values VALUES('native')"
Set rows=database.OpenRecordset("SELECT value FROM native_dictionary_values")
d("matrix")=rows.GetRows(1)
batch=d("matrix")
Me!DictionarySqlValue=batch(0,0)
rows.Close
End Sub
)VBA","DictionarySql",host);
    if(dictionarySql.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Dictionary SQL error="<<dictionarySql.errorNumber<<" line="<<dictionarySql.line<<"\n";
    assert(dictionarySql.status==linaccess::VbaExecutionStatus::Completed && host.fields["DictionarySqlValue"]=="native");
    const auto resumedWith=linaccess::executeVbaProcedure(R"VBA(Sub ResumedWith()
Dim source As DAO.Recordset,columnName As String,handled As Long
Set source=CurrentDb.OpenRecordset("native_indexed_fields")
columnName="missing"
On Error GoTo caught
With source.Clone
.MoveFirst
Me!ResumedCloneValue=.Fields(columnName).Value
On Error Resume Next
DBEngine.BeginTrans
Me!ResumedCloneLive=CStr(Err.Number)
On Error GoTo caught
On 1 GoTo releasedClone
End With
releasedClone:
DBEngine.BeginTrans
DBEngine.Rollback
Me!ResumedCloneReleased="yes"
Me!ResumedCloneHandled=CStr(handled)
source.Close
Exit Sub
caught:
handled=handled+1
If handled>1 Then Err.Raise Err.Number
columnName="value"
Resume
End Sub
)VBA","ResumedWith",host);
    if(resumedWith.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Resumed clone error="<<resumedWith.errorNumber<<" line="<<resumedWith.line<<"\n";
    assert(resumedWith.status==linaccess::VbaExecutionStatus::Completed && host.fields["ResumedCloneValue"]=="final" && host.fields["ResumedCloneHandled"]=="1");
    assert(host.fields["ResumedCloneLive"]=="3251" && host.fields["ResumedCloneReleased"]=="yes");

    const auto arrayReferenceLifetime=linaccess::executeVbaProcedure(R"VBA(Private holder As Variant
Sub ArrayReferenceLifetime()
Dim rows As DAO.Recordset,copyRows As DAO.Recordset
Set rows=CurrentDb.OpenRecordset("native_indexed_fields")
Set copyRows=rows.Clone
holder=Array(copyRows)
Set copyRows=Nothing
ForwardArrayClone holder(0)
rows.Close
End Sub
Sub ForwardArrayClone(ByRef value As Object)
ReleaseArrayClone value,value
End Sub
Sub ReleaseArrayClone(ByVal copied As Object,ByRef value As Object)
Set copied=Nothing
Set value=Nothing
DBEngine.BeginTrans
DBEngine.Rollback
Me!ArrayCloneReleased="yes"
End Sub
)VBA","ArrayReferenceLifetime",host);
    if(arrayReferenceLifetime.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Array clone error="<<arrayReferenceLifetime.errorNumber<<" line="<<arrayReferenceLifetime.line<<"\n";
    assert(arrayReferenceLifetime.status==linaccess::VbaExecutionStatus::Completed && host.fields["ArrayCloneReleased"]=="yes");
    const auto dictionaryLifetime=linaccess::executeVbaProcedure(R"VBA(Sub DictionaryLifetime()
Dim d As Object, key As Variant
Dim rows As DAO.Recordset, copyRows As DAO.Recordset
Set rows=CurrentDb.OpenRecordset("native_indexed_fields")
Set copyRows=rows.Clone
Set d=CreateObject("Scripting.Dictionary")
Set d("clone")=copyRows
Set copyRows=Nothing
For Each key In d
Set d=Nothing
On Error Resume Next
DBEngine.BeginTrans
Me!DictionaryHeldClone=CStr(Err.Number)
On Error GoTo 0
Exit For
Next
DBEngine.BeginTrans
DBEngine.Rollback
rows.Close
End Sub
)VBA","DictionaryLifetime",host);
    if(dictionaryLifetime.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Dictionary lifetime error="<<dictionaryLifetime.errorNumber<<" line="<<dictionaryLifetime.line<<"\n";
    assert(dictionaryLifetime.status==linaccess::VbaExecutionStatus::Completed && host.fields["DictionaryHeldClone"]=="3251");


    {
        QTemporaryFile file; assert(file.open() && file.write("abc",3)==3 && file.flush());
        auto path=file.fileName(); path.replace(QChar(39),"''");
        const auto source="SELECT FileLen('"+path+"') AS bytes,FileDateTime('"+path+"') AS stamp";
        const auto rows=host.currentDatabase()->member("OpenRecordset",{linaccess::VbaValue::string(source.toStdString())}).object;
        const auto bytes=rows->member("Fields",{linaccess::VbaValue::string("bytes")}).object;
        const auto stamp=rows->member("Fields",{linaccess::VbaValue::string("stamp")}).object;
        assert(bytes->member("Type",{}).number==4 && bytes->member("Value",{}).number==3 && bytes->member("Value",{}).numericType==linaccess::VbaValue::NumericType::Long);
        assert(stamp->member("Type",{}).number==8 && stamp->member("Value",{}).kind==linaccess::VbaValue::Kind::Date);
        rows->member("Close",{});
    }

    {
        const auto savedDirectory=QDir::currentPath();
        QTemporaryDir directory; assert(directory.isValid());
        const auto plan=linaccess::compileAccessQuery("SELECT CurDir() AS cwd,CurDir('') AS optional_drive");
        QSqlQuery current(db); assert(current.prepare(plan.sql));
        assert(current.exec() && current.next() && current.value(0).toString()==savedDirectory);
        current.finish();
        assert(QDir::setCurrent(directory.path()));
        assert(current.exec() && current.next());
        assert(current.value(0).toString()==QDir::currentPath() && current.value(1).toString()==QDir::currentPath());
        current.finish();
        const auto rows=host.currentDatabase()->member("OpenRecordset",{linaccess::VbaValue::string("SELECT CurDir() AS cwd")}).object;
        assert(rows->member("Fields",{linaccess::VbaValue::string("cwd")}).object->member("Value",{}).asText()==QDir::currentPath().toStdString());
        rows->member("Close",{});
        assert(QDir::setCurrent(savedDirectory));
    }

    {
        using linaccess::VbaValue;
        const auto definition=host.currentDatabase()->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("SELECT 1 AS value")}).object;
        const std::vector<std::pair<std::string,int>> kinds{
            {"PARAMETERS p Long; SELECT p AS value",0},
            {"SELECT 'UNION UPDATE' AS marker",0},
            {"SELECT 1 AS value UNION ALL SELECT 2 AS value",128},
            {"SELECT * FROM (SELECT 1 AS value UNION ALL SELECT 2 AS value) AS nested",0},
            {"SELECT TOP 1 id FROM items ORDER BY id",0},
            {"UPDATE items AS a INNER JOIN items AS b ON a.id=b.id SET a.qty=b.qty",48}
        };
        for(const auto& [source,expected]:kinds) {
            definition->assign("SQL",VbaValue::string(source));
            const auto type=definition->member("Type",{});
            assert(type.asNumber()==expected && type.numericType==VbaValue::NumericType::Integer);
        }
        const auto action=[&](const std::string& source,int expected) {
            definition->assign("SQL",VbaValue::string(source)); assert(definition->member("Type",{}).asNumber()==expected);
            definition->member("Execute",{});
        };
        action("CREATE TABLE native_query_type_rows(id INTEGER4,value INTEGER4)",96);
        action("INSERT INTO native_query_type_rows VALUES(1,4)",64);
        action("UPDATE native_query_type_rows SET value=9 WHERE id=1",48);
        definition->assign("SQL",VbaValue::string("SELECT value FROM native_query_type_rows"));
        assert(definition->member("Type",{}).asNumber()==0);
        const auto rows=definition->member("OpenRecordset",{}).object;
        assert(rows->member("Fields",{VbaValue::string("value")}).object->member("Value",{}).asNumber()==9); rows->member("Close",{});
        action("SELECT id,value INTO native_query_type_copy FROM native_query_type_rows",80);
        action("DELETE FROM native_query_type_rows",32);
        action("ALTER TABLE native_query_type_copy ADD COLUMN extra INTEGER4",96);
        action("DROP TABLE native_query_type_copy",96); action("DROP TABLE native_query_type_rows",96);
        int error=0; try { definition->assign("Type",VbaValue::integer(0)); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
        assert(error==383); definition->member("Close",{});
    }

    const auto painted=linaccess::executeVbaProcedure(R"VBA(Sub PaintRows()
Dim database As DAO.Database
Dim rows As DAO.Recordset
Set database=CurrentDb
Set rows=database.OpenRecordset(Type:=4, Name:="SELECT id,RGB(r,g,b) AS shade FROM color_rows ORDER BY id")
Let rows.AbsolutePosition=0: Me!ShadeOrdinal=rows.Fields("shade").OrdinalPosition
Me!FirstShade=rows!shade
rows.FindFirst Criteria:="id=2"
Me!SecondShade=rows!shade
Me!Ordinal=rows.AbsolutePosition
rows.Close
database.Execute Options:=128, Query:="UPDATE color_rows SET packed=RGB(r,g,b)"
Me!ColorAffected=database.RecordsAffected
End Sub
)VBA","PaintRows",host);
    assert(painted.status==linaccess::VbaExecutionStatus::Completed);
    assert(host.fields["FirstShade"]=="255" && host.fields["SecondShade"]=="65280" && host.fields["ColorAffected"]=="2" && host.fields["Ordinal"]=="1" && host.fields["ShadeOrdinal"]=="1");
    assert(sql.exec("SELECT packed FROM color_rows ORDER BY id") && sql.next() && sql.value(0).toInt()==255 && sql.next() && sql.value(0).toInt()==65280); sql.finish();
    const auto collected=linaccess::executeVbaProcedure(R"VBA(Sub CollectColors()
Dim values As Collection
Dim references As Collection
Dim database As DAO.Database
Dim rows As DAO.Recordset
Dim value As Variant
Set values=New Collection
On Error Resume Next
Set values=CurrentDb
Me!CollectionClassError=Err.Number
On Error GoTo 0
Set references=New Collection
references.Add CurrentDb,"db"
Set database=references("DB")
Set rows=CurrentDb.OpenRecordset("SELECT packed FROM color_rows ORDER BY id",4)
Do While Not rows.EOF
values.Add rows!packed
rows.MoveNext
Loop
rows.Close
For Each value In values
database.Execute "INSERT INTO color_values(value) VALUES(" & CStr(value) & ")"
Next
End Sub
)VBA","CollectColors",host);
    assert(collected.status==linaccess::VbaExecutionStatus::Completed && host.fields["CollectionClassError"]=="13");
    assert(sql.exec("SELECT COUNT(*),SUM(value) FROM color_values") && sql.next() && sql.value(0).toInt()==2 && sql.value(1).toInt()==65535); sql.finish();
    assert(sql.exec("UPDATE color_rows SET packed=99")); assert(sql.exec("INSERT INTO color_rows VALUES(3,NULL,0,0,99)"));
    const auto rejected=linaccess::executeVbaProcedure(R"VBA(Sub InvalidColor()
Dim database As DAO.Database
Set database=CurrentDb
On Error Resume Next
database.Execute "UPDATE color_rows SET packed=RGB(r,g,b)"
Me!ColorError=CStr(Err.Number)
End Sub
)VBA","InvalidColor",host);
    assert(rejected.status==linaccess::VbaExecutionStatus::Completed && host.fields["ColorError"]=="94");
    assert(sql.exec("SELECT COUNT(*),MIN(packed),MAX(packed) FROM color_rows") && sql.next());
    assert(sql.value(0).toInt()==3 && sql.value(1).toInt()==99 && sql.value(2).toInt()==99); sql.finish();
}
void testBooleanQueryParameters() {
    auto db=QSqlDatabase::addDatabase("QSQLITE","boolean-parameters");
    db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE flags(flag INTEGER)"));
    assert(sql.exec("INSERT INTO flags VALUES(7)"));
    Host host(db);
    const auto converted=linaccess::executeVbaProcedure(R"VBA(Sub ConvertBoolean()
Dim definition As DAO.QueryDef
Set definition=CurrentDb.CreateQueryDef(SQLText:="PARAMETERS p BIT; UPDATE flags SET flag=[p]", Name:="")
definition.Parameters("p").Value=CBool("False")
definition.Execute
Me!FalseType=TypeName(CBool(0))
Me!TrueNumber=CStr(CLng(CBool(-2.5)))
On Error Resume Next
definition.Parameters("p").Value=CBool(Null)
Me!NullError=CStr(Err.Number)
definition.Parameters("p").Value=CBool("invalid")
Me!TypeError=CStr(Err.Number)
End Sub
)VBA","ConvertBoolean",host);
    assert(converted.status==linaccess::VbaExecutionStatus::Completed);
    assert(host.fields["FalseType"]=="Boolean" && host.fields["TrueNumber"]=="-1");
    assert(host.fields["NullError"]=="94" && host.fields["TypeError"]=="13");
    assert(sql.exec("SELECT flag FROM flags") && sql.next() && sql.value(0).toInt()==0); sql.finish();
    auto database=linaccess::makeDaoDatabase(db);
    using linaccess::VbaValue;
    for (const auto& alias : {"BIT","BOOLEAN","LOGICAL","LOGICAL1","YESNO"}) {
        const auto source=QString("PARAMETERS p %1; UPDATE flags SET flag=[p]").arg(alias);
        auto definition=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string(source.toStdString())}).object;
        auto parameter=definition->member("Parameters",{VbaValue::string("p")}).object;
        assert(parameter->member("Type",{}).asNumber()==1);
        for (const auto& item : {std::pair{VbaValue::string("False"),0},
                std::pair{VbaValue::string("TRUE"),-1},
                std::pair{VbaValue::string("  False  "),0},
                std::pair{VbaValue::numeric(0),0},
                std::pair{VbaValue::numeric(-2.5),-1}}) {
            parameter->assign("Value",item.first);
            definition->member("Execute",{});
            assert(sql.exec("SELECT flag FROM flags") && sql.next() && sql.value(0).toInt()==item.second); sql.finish();
        }
        parameter->assign("Value",VbaValue::string("not a Boolean"));
        bool rejected=false;
        try { definition->member("Execute",{}); }
        catch (const linaccess::VbaRuntimeError& error) { rejected=error.number==13; }
        assert(rejected);
        assert(sql.exec("SELECT flag FROM flags") && sql.next() && sql.value(0).toInt()==-1); sql.finish();
        const auto plan=linaccess::compileAccessQuery(source);
        for (const auto& invalid : {QVariant(QString("")),QVariant(std::numeric_limits<double>::infinity()),
                QVariant(std::numeric_limits<double>::quiet_NaN())}) {
            bool invalidRejected=false;
            try { linaccess::bindAccessQueryParameters(plan,{{"p",invalid}}); }
            catch (const linaccess::VbaRuntimeError& error) { invalidRejected=error.number==13; }
            assert(invalidRejected);
        }
        parameter->assign("Value",VbaValue{});
        definition->member("Execute",{});
        assert(sql.exec("SELECT flag FROM flags") && sql.next() && sql.value(0).isNull()); sql.finish();
    }
}
void testIntegerConversionDao() {
    auto db=QSqlDatabase::addDatabase("QSQLITE","integer-conversion"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE integer_values(narrow INTEGER,wide INTEGER)"));
    Host host(db);
    const auto result=linaccess::executeVbaProcedure(R"VBA(Sub SaveIntegers()
Dim definition As DAO.QueryDef
Dim narrow As Integer
Dim wide As Long
Dim copy As Variant
narrow=CInt(2.5)
wide=CLng(40000.5)
copy=narrow
Me!StoredTypes=TypeName(narrow)&":"&TypeName(wide)&":"&CStr(VarType(copy))
Set definition=CurrentDb.CreateQueryDef("", "PARAMETERS a SHORT,b LONG; INSERT INTO integer_values VALUES([a],[b])")
definition.Parameters("a").Value=narrow
definition.Parameters("b").Value=wide
definition.Execute
On Error Resume Next
narrow=CInt(32767.5)
Me!IntegerOverflow=CStr(Err.Number)&":"&CStr(narrow)&":"&TypeName(narrow)
End Sub
)VBA","SaveIntegers",host);
    assert(result.status==linaccess::VbaExecutionStatus::Completed);
    assert(host.fields["StoredTypes"]=="Integer:Long:2" && host.fields["IntegerOverflow"]=="6:2:Integer");
    assert(sql.exec("SELECT narrow,wide FROM integer_values") && sql.next());
    assert(sql.value(0).toInt()==2 && sql.value(1).toInt()==40000 && !sql.next()); sql.finish();
}
void testDeclaredParameterTypes() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","declared-parameter-types"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE parameter_values(value)")); assert(sql.exec("INSERT INTO parameter_values VALUES(7)"));
    auto database=linaccess::makeDaoDatabase(db);
    const auto definition=[&](const QString& spelling) {
        return database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string(QString("PARAMETERS p %1; UPDATE parameter_values SET value=[p]").arg(spelling).toStdString())}).object;
    };
    for(const auto* alias:{"INTEGER","LONG","INT","INTEGER4"}) {
        auto query=definition(alias); auto parameter=query->member("Parameters",{VbaValue::string("p")}).object;
        const auto type=parameter->member("Type",{}); assert(type.number==4 && type.numericType==VbaValue::NumericType::Integer);
        for(const auto value:{-2147483648.0,2147483647.0}) {
            parameter->assign("Value",VbaValue::numeric(value)); query->member("Execute",{});
            assert(sql.exec("SELECT value FROM parameter_values") && sql.next() && sql.value(0).toDouble()==value); sql.finish();
        }
        parameter->assign("Value",VbaValue::numeric(2147483648.0));
        int rejected=0; try { query->member("Execute",{}); } catch(const linaccess::VbaRuntimeError& error) { rejected=error.number; } assert(rejected==13);
        assert(sql.exec("SELECT value FROM parameter_values") && sql.next() && sql.value(0).toLongLong()==2147483647); sql.finish();
    }
    for(const auto* alias:{"SHORT","SMALLINT","INTEGER2","BYTE","TINYINT","INTEGER1"}) {
        auto query=definition(alias); auto parameter=query->member("Parameters",{VbaValue::string("p")}).object;
        const bool byte=QString(alias)=="BYTE" || QString(alias)=="TINYINT" || QString(alias)=="INTEGER1";
        assert(parameter->member("Type",{}).number==(byte ? 2 : 3));
        parameter->assign("Value",VbaValue::numeric(byte ? 255 : 32767)); query->member("Execute",{});
        parameter->assign("Value",VbaValue::numeric(byte ? 256 : 32768));
        int rejected=0; try { query->member("Execute",{}); } catch(const linaccess::VbaRuntimeError& error) { rejected=error.number; } assert(rejected==13);
        assert(sql.exec("SELECT value FROM parameter_values") && sql.next() && sql.value(0).toInt()==(byte ? 255 : 32767)); sql.finish();
    }
    for(const auto* alias:{"SINGLE","REAL","FLOAT4","IEEESINGLE","DOUBLE","FLOAT","FLOAT8","IEEEDOUBLE","NUMBER"}) {
        auto query=definition(alias); auto parameter=query->member("Parameters",{VbaValue::string("p")}).object;
        const auto name=QString(alias); const bool single=name=="SINGLE" || name=="REAL" || name=="FLOAT4" || name=="IEEESINGLE";
        assert(parameter->member("Type",{}).number==(single ? 6 : 7));
        parameter->assign("Value",VbaValue::numeric(0.1)); query->member("Execute",{});
        assert(sql.exec("SELECT value FROM parameter_values") && sql.next() && sql.value(0).toDouble()==(single ? static_cast<double>(0.1f) : 0.1)); sql.finish();
        std::vector<double> invalid{std::numeric_limits<double>::infinity(),std::numeric_limits<double>::quiet_NaN()};
        if(single) invalid.push_back(3.5e38);
        for(const auto value:invalid) {
            parameter->assign("Value",VbaValue::numeric(value));
            int rejected=0; try { query->member("Execute",{}); } catch(const linaccess::VbaRuntimeError& error) { rejected=error.number; } assert(rejected==13);
            assert(sql.exec("SELECT value FROM parameter_values") && sql.next() && sql.value(0).toDouble()==(single ? static_cast<double>(0.1f) : 0.1)); sql.finish();
        }
        if(single) {
            parameter->assign("Value",VbaValue::numeric(1e-50));
            int rejected=0; try { query->member("Execute",{}); } catch(const linaccess::VbaRuntimeError& error) { rejected=error.number; } assert(rejected==3251);
        }
        parameter->assign("Value",VbaValue{}); query->member("Execute",{});
        assert(sql.exec("SELECT value FROM parameter_values") && sql.next() && sql.value(0).isNull()); sql.finish();
    }
    for(const auto& item:std::vector<std::pair<const char*,int>>{{"TEXT",10},{"VARCHAR",10},{"CHAR",10},{"DATE",8},{"DATETIME",8}}) {
        auto query=definition(item.first); auto parameter=query->member("Parameters",{VbaValue::string("p")}).object;
        assert(parameter->member("Type",{}).number==item.second);
        int rejected=0; try { parameter->member("Type",{VbaValue::numeric(1)}); } catch(const linaccess::VbaRuntimeError& error) { rejected=error.number; } assert(rejected==450);
    }
    auto unknown=definition("VALUE")->member("Parameters",{VbaValue::string("p")}).object;
    int unknownType=0; try { unknown->member("Type",{}); } catch(const linaccess::VbaRuntimeError& error) { unknownType=error.number; } assert(unknownType==3251);
    auto query=definition("LONG"); auto parameter=query->member("Parameters",{VbaValue::string("p")}).object;
    parameter->assign("Value",VbaValue::numeric(123)); const auto source=query->member("SQL",{}).asText();
    int rejected=0; try { parameter->assign("Type",VbaValue::numeric(3)); } catch(const linaccess::VbaRuntimeError& error) { rejected=error.number; }
    assert(rejected==383 && parameter->member("Type",{}).number==4 && parameter->member("Value",{}).number==123 && query->member("SQL",{}).asText()==source);
    query->assign("SQL",VbaValue::string("PARAMETERS p SHORT; UPDATE parameter_values SET value=[p]"));
    rejected=0; try { parameter->member("Type",{}); } catch(const linaccess::VbaRuntimeError& error) { rejected=error.number; } assert(rejected==3420);
    parameter=query->member("Parameters",{VbaValue::string("p")}).object; assert(parameter->member("Type",{}).number==3);
    query->member("Close",{}); rejected=0; try { parameter->member("Type",{}); } catch(const linaccess::VbaRuntimeError& error) { rejected=error.number; } assert(rejected==3420);
    Host host(db);
    const auto result=linaccess::executeVbaProcedure(R"VBA(Sub InspectType()
Dim definition As DAO.QueryDef
Set definition=CurrentDb.CreateQueryDef("", "PARAMETERS p INTEGER; UPDATE parameter_values SET value=[p]")
On Error Resume Next
definition.Parameters("p").Type=dbInteger
Me!TypeWriteError=CStr(Err.Number)
If definition.Parameters("p").Type=dbLong Then
definition.Parameters("p").Value=40000
definition.Execute
End If
Me!TypeStorage=TypeName(definition.Parameters("p").Type)
End Sub
)VBA","InspectType",host);
    assert(result.status==linaccess::VbaExecutionStatus::Completed && host.fields["TypeStorage"]=="Integer" && host.fields["TypeWriteError"]=="383");
    assert(sql.exec("SELECT value FROM parameter_values") && sql.next() && sql.value(0).toInt()==40000); sql.finish();
}
void testDdlRecordsAffected() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-ddl-counts"); db.setDatabaseName(":memory:"); assert(db.open()); QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE seed(value INTEGER)")); assert(sql.exec("INSERT INTO seed VALUES(1),(2)")); sql.finish();
    const auto database=makeDaoDatabase(db);
    const auto execute=[&](const char* source) { database->member("Execute",{VbaValue::string(source)}); const auto count=database->member("RecordsAffected",{}); assert(count.asNumber()==0 && count.numericType==VbaValue::NumericType::Long); };
    execute("CREATE TABLE ddl_probe(value INTEGER)");
    const auto definition=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("INSERT INTO ddl_probe SELECT value FROM seed")}).object;
    definition->member("Execute",{}); auto count=definition->member("RecordsAffected",{}); assert(count.asNumber()==2 && count.numericType==VbaValue::NumericType::Long);
    execute("ALTER TABLE ddl_probe ADD COLUMN label TEXT");
    definition->assign("SQL",VbaValue::string("UPDATE ddl_probe SET label='changed'")); definition->member("Execute",{}); count=definition->member("RecordsAffected",{}); assert(count.asNumber()==2 && count.numericType==VbaValue::NumericType::Long);
    const auto rows=database->member("OpenRecordset",{VbaValue::string("ddl_probe")}).object; count=rows->member("RecordCount",{}); assert(count.asNumber()==2 && count.numericType==VbaValue::NumericType::Long);
    count=rows->member("Fields",{}).object->member("Count",{}); assert(count.asNumber()==2 && count.numericType==VbaValue::NumericType::Integer); rows->member("Close",{});
    execute("DROP TABLE ddl_probe");
    database->member("Execute",{VbaValue::string("SELECT value INTO copied_rows FROM seed")}); count=database->member("RecordsAffected",{}); assert(count.asNumber()==2 && count.numericType==VbaValue::NumericType::Long); execute("DROP TABLE copied_rows");
}

void testTypedSqlTargets() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","typed-sql-targets"); db.setDatabaseName(":memory:"); assert(db.open()); QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE typed(id INTEGER PRIMARY KEY,b INTEGER,s INTEGER,l INTEGER,flag INTEGER,stamp TEXT,money REAL)"));
    assert(sql.exec("CREATE TABLE _la_table_schema(table_name TEXT PRIMARY KEY,definition TEXT)"));
    sql.prepare("INSERT INTO _la_table_schema VALUES('typed',?)"); sql.addBindValue(QStringLiteral(R"JSON([{"name":"b","source_type":"TINYINT"},{"name":"s","source_type":"SMALLINT"},{"name":"l","source_type":"INT"},{"name":"flag","source_type":"BOOLEAN"},{"name":"stamp","source_type":"DATETIME"},{"name":"money","source_type":"CURRENCY"}])JSON")); assert(sql.exec());
    assert(sql.exec("INSERT INTO typed VALUES(1,10,20,30,0,'2024-02-29 12:00:00',0.1),(2,11,21,31,-1,NULL,0.2)")); sql.finish();
    const auto database=makeDaoDatabase(db);
    const auto execute=[&](const char* source) { database->member("Execute",{VbaValue::string(source)}); };
    const auto row=[&](int id) { assert(sql.exec("SELECT b,s,l,flag,stamp,money FROM typed WHERE id="+QString::number(id)) && sql.next()); QVariantList values; for(int i=0;i<6;++i) values.append(sql.value(i)); sql.finish(); return values; };
    const auto fail=[&](const char* source,int wanted) { int code=0; try { execute(source); } catch(const VbaRuntimeError& error) { code=error.number; } assert(code==wanted); };
    execute("UPDATE typed SET b=2.5,s=-3.5,l=40000,flag=1,stamp='2024-03-01' WHERE id=1");
    auto values=row(1); assert(values[0].toDouble()==2 && values[1].toDouble()==-4 && values[2].toInt()==40000 && values[3].toInt()==-1 && values[4].toString()=="2024-03-01 00:00:00");
    const auto before=row(1),second=row(2);
    fail("UPDATE typed SET s=IIf(id=1,12,40000)",6); assert(row(1)==before && row(2)==second);
    fail("UPDATE typed SET b=-1 WHERE id=1",6); fail("UPDATE typed SET l=2147483648 WHERE id=1",6);
    fail("UPDATE typed SET stamp='invalid' WHERE id=1",13); fail("UPDATE typed SET stamp='0001-01-01' WHERE id=1",13); assert(row(1)==before);
    execute("UPDATE typed SET flag='false',b=NULL WHERE id=1"); assert(row(1)[0].isNull() && row(1)[3].toInt()==0);
    execute("INSERT INTO typed(id,b,s,l,flag,stamp,money) VALUES(3,2.5,-3.5,40000,1,'2024-03-01','1.23455')"); values=row(3);
    assert(values[0].toInt()==2 && values[1].toInt()==-4 && values[3].toInt()==-1 && values[4].toString()=="2024-03-01 00:00:00" && values[5].toDouble()==1.2346);
    fail("INSERT INTO typed(id,s) SELECT id+10,IIf(id=1,2.5,40000) FROM typed WHERE id IN(1,2)",6);
    assert(sql.exec("SELECT COUNT(*) FROM typed") && sql.next() && sql.value(0).toInt()==3); sql.finish();
    execute("INSERT INTO typed(id,s) SELECT id+10,2.5 FROM typed WHERE id IN(1,2)"); assert(row(11)[1].toInt()==2 && row(12)[1].toInt()==2);
    const auto parameterized=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("PARAMETERS p Double; UPDATE typed SET s=p WHERE id=2")}).object;
    parameterized->member("Parameters",{VbaValue::string("p")}).object->assign("Value",VbaValue::numeric(2.5)); parameterized->member("Execute",{}); assert(row(2)[1].toInt()==2);
    assert(sql.exec("CREATE TABLE ordinary(value INTEGER)")); assert(sql.exec("INSERT INTO ordinary VALUES(1)")); execute("UPDATE ordinary SET value=0.5");
    assert(sql.exec("SELECT value FROM ordinary") && sql.next() && sql.value(0).toDouble()==0.5); sql.finish();
}

void testVariantArraysDao() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","variant-array-dao");
    db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE array_rows(id INTEGER PRIMARY KEY,amount INTEGER)"));
    Host host(db);
    const auto result=executeVbaProcedure(R"VBA(Option Base 1
Sub SaveArray()
Dim values As Variant, original As Variant
Dim i As Long
values=Array(12,24,36)
original=values
values(2)=42
For i=LBound(values) To UBound(values)
CurrentDb.Execute "INSERT INTO array_rows VALUES(" & CStr(i) & "," & CStr(values(i)) & ")"
Next
Me!Original=original(2)
End Sub
)VBA","SaveArray",host);
    assert(result.status==VbaExecutionStatus::Completed && host.fields["Original"]=="24");
    assert(sql.exec("SELECT COUNT(*),SUM(amount) FROM array_rows") && sql.next());
    assert(sql.value(0).toInt()==3 && sql.value(1).toInt()==90);
    sql.finish();
    assert(sql.exec("CREATE TABLE text_lists(value TEXT)"));
    const auto textLists=executeVbaProcedure(R"VBA(Function Parts(ParamArray values() As Variant) As String
Parts=Join(Delimiter:="",SourceArray:=values)
End Function
Function StoredLabel(ByVal text As String, Optional ByVal suffix As String="!") As String
StoredLabel=text & suffix
End Function
Sub SaveTextList()
Dim words As Variant, selected As Variant, item As Variant
Dim result As String
words=Split("alpha,beta,alps",",")
words(1)="alt"
selected=Filter(words,"al")
For Each item In selected
If Len(result)>0 Then
result=result & "|"
End If
If item Like "al*" Then
result=result & item
End If
Next
CurrentDb.Execute "INSERT INTO text_lists VALUES('" & StoredLabel(suffix:="!",text:=Parts(result)) & "')"
End Sub
)VBA","SaveTextList",host);
    assert(textLists.status==VbaExecutionStatus::Completed);
    assert(sql.exec("SELECT value FROM text_lists") && sql.next() && sql.value(0).toString()=="alpha|alt|alps!");
    sql.finish(); db.close();
}
void testEditableStarQueryDynasets() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-editable-star");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE query_edit_rows(id INTEGER PRIMARY KEY,score INTEGER,label TEXT)"));
    assert(sql.exec("INSERT INTO query_edit_rows VALUES(1,10,'one'),(2,20,'two'),(3,30,'three')"));sql.finish();
    auto database=makeDaoDatabase(db);const auto open=[&](const char* source,int mode=2) {return database->member("OpenRecordset",{VbaValue::string(source),VbaValue::integer(static_cast<std::int16_t>(mode))}).object;};
    const auto error=[](auto operation,int expected) {int number=0;try {operation();}catch(const VbaRuntimeError& failure) {number=failure.number;}assert(number==expected);};
    auto namedTable=open("query_edit_rows",1);assert(namedTable->member("Name",{}).asText()=="query_edit_rows");
    error([&] {namedTable->member("Name",{VbaValue::integer(1)});},450);error([&] {namedTable->assign("Name",VbaValue::string("other"));},383);
    const std::string longSql="SELECT * FROM query_edit_rows WHERE id=1 "+std::string(280,' ');
    auto longCursor=open(longSql.c_str());assert(longCursor->member("Name",{}).asText()==longSql.substr(0,256));
    auto namedQuery=database->member("CreateQueryDef",{VbaValue::string("NamedRows"),VbaValue::string("SELECT * FROM query_edit_rows")}).object;
    auto fromDefinition=namedQuery->member("OpenRecordset",{}).object;assert(fromDefinition->member("Name",{}).asText()=="NamedRows");
    auto byQueryName=open("NamedRows");assert(byQueryName->member("Name",{}).asText()=="NamedRows");
    auto nameClone=byQueryName->member("Clone",{}).object;assert(nameClone->member("Name",{}).asText()=="NamedRows");
    byQueryName->member("Close",{});error([&] {byQueryName->member("Name",{});},3420);
    auto rows=open("SELECT t.* FROM query_edit_rows AS t WHERE t.score>=20 ORDER BY t.score DESC");
    assert(rows->member("Name",{}).asText()=="SELECT t.* FROM query_edit_rows AS t WHERE t.score>=20 ORDER BY t.score DESC");
    assert(rows->member("Updatable",{}).truthy() && rows->member("Type",{}).asNumber()==2 && rows->member("RecordCount",{}).asNumber()==1 && rows->item("id").asNumber()==3);
    rows->member("MoveLast",{});assert(rows->member("RecordCount",{}).asNumber()==2);rows->member("MoveFirst",{});
    assert(rows->member("Fields",{VbaValue::string("score")}).object->member("SourceTable",{}).asText()=="query_edit_rows");
    rows->member("Edit",{});rows->assignItem("score",VbaValue::longInteger(31));rows->member("Update",{});assert(rows->item("id").asNumber()==3);
    auto peer=rows->member("Clone",{}).object;peer->member("MoveFirst",{});peer->member("Edit",{});peer->assignItem("label",VbaValue::string("edited"));peer->member("Update",{});assert(rows->item("label").asText()=="edited");
    auto snapshot=rows->member("OpenRecordset",{VbaValue::integer(4)}).object;assert(snapshot->member("RecordCount",{}).asNumber()==1);snapshot->member("MoveLast",{});assert(!snapshot->member("Updatable",{}).truthy() && snapshot->member("RecordCount",{}).asNumber()==2);snapshot->member("Close",{});
    error([&] {rows->member("AddNew",{});},3251);assert(rows->member("EditMode",{}).asNumber()==0);
    rows->member("MoveNext",{});assert(rows->item("id").asNumber()==2);rows->member("Edit",{});rows->assignItem("score",VbaValue::longInteger(5));rows->member("Update",{});
    assert(rows->member("RecordCount",{}).asNumber()==1);error([&] {rows->item("id");},3021);
    rows->member("MoveFirst",{});assert(rows->item("id").asNumber()==3);
    assert(sql.exec("UPDATE query_edit_rows SET score=0 WHERE id=3"));sql.finish();
    rows->member("Edit",{});rows->assignItem("label",VbaValue::string("retry"));int rejected=0;try {rows->member("Update",{});}catch(const std::exception&) {rejected=1;}assert(rejected && rows->member("EditMode",{}).asNumber()==1);
    assert(sql.exec("SELECT label FROM query_edit_rows WHERE id=3") && sql.next() && sql.value(0).toString()=="edited");sql.finish();
    assert(sql.exec("UPDATE query_edit_rows SET score=31 WHERE id=3"));sql.finish();rows->member("Update",{});
    rows->member("Delete",{});rows->member("MoveNext",{});assert(rows->member("EOF",{}).truthy());peer->member("Close",{});rows->member("Close",{});
    auto ordered=open("SELECT * FROM query_edit_rows ORDER BY id ASC");assert(ordered->member("Updatable",{}).truthy());
    ordered->member("AddNew",{});ordered->assignItem("id",VbaValue::longInteger(0));ordered->assignItem("score",VbaValue::longInteger(40));ordered->member("Update",{});
    assert(ordered->item("id").asNumber()==1);ordered->member("MoveLast",{});assert(ordered->item("id").asNumber()==0);ordered->member("Close",{});
    auto definition=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("SELECT * FROM query_edit_rows WHERE id=1")}).object;
    auto defined=definition->member("OpenRecordset",{}).object;assert(defined->member("Updatable",{}).truthy());defined->member("Edit",{});defined->assignItem("label",VbaValue::string("defined"));defined->member("Update",{});defined->member("Close",{});
    auto projected=open("SELECT score,label FROM query_edit_rows ORDER BY id");assert(projected->member("Updatable",{}).truthy());
    auto projectedFields=projected->member("Fields",{}).object;assert(projectedFields->member("Count",{}).asNumber()==2);
    assert(projectedFields->member("Item",{VbaValue::integer(0)}).object->member("Name",{}).asText()=="score");
    projected->member("Edit",{});projected->assignItem("score",VbaValue::longInteger(41));projected->member("Update",{});
    assert(sql.exec("SELECT score FROM query_edit_rows WHERE id=0") && sql.next() && sql.value(0).toInt()==41);sql.finish();
    auto aliased=open("SELECT score AS renamed FROM query_edit_rows ORDER BY id");assert(aliased->member("Updatable",{}).truthy());
    auto aliasField=aliased->member("Fields",{VbaValue::string("renamed")}).object;
    assert(aliasField->member("SourceField",{}).asText()=="score");
    assert(aliasField->member("DataUpdatable",{}).kind==VbaValue::Kind::Boolean && aliasField->member("DataUpdatable",{}).truthy());
    error([&] {aliasField->member("DataUpdatable",{VbaValue::integer(1)});},450);error([&] {aliasField->assign("DataUpdatable",VbaValue::logical(false));},383);
    assert(sql.exec("PRAGMA query_only=ON"));sql.finish();assert(!aliasField->member("DataUpdatable",{}).truthy());assert(sql.exec("PRAGMA query_only=OFF"));sql.finish();assert(aliasField->member("DataUpdatable",{}).truthy());
    auto readonlyField=open("SELECT score AS observed FROM query_edit_rows",4)->member("Fields",{VbaValue::string("observed")}).object;assert(!readonlyField->member("DataUpdatable",{}).truthy());
    auto calculated=open("SELECT score+1 AS calculated FROM query_edit_rows");assert(!calculated->member("Fields",{VbaValue::integer(0)}).object->member("DataUpdatable",{}).truthy());
    auto closing=open("query_edit_rows",1);auto closedField=closing->member("Fields",{VbaValue::string("score")}).object;assert(closedField->member("DataUpdatable",{}).truthy());closing->member("Close",{});error([&] {closedField->member("DataUpdatable",{});},3420);
error([&] {aliasField->member("Properties",{VbaValue::string("SourceField")});},3251);
    aliased->member("Edit",{});aliased->assignItem("renamed",VbaValue::longInteger(42));aliased->member("Update",{});
    assert(sql.exec("SELECT score FROM query_edit_rows WHERE id=0") && sql.next() && sql.value(0).toInt()==42);sql.finish();
    assert(!open("SELECT score AS renamed FROM query_edit_rows WHERE [renamed]>20")->member("Updatable",{}).truthy());
    assert(!open("SELECT score AS [ä],label AS [Ä] FROM query_edit_rows")->member("Updatable",{}).truthy());
    auto projectedPeer=projected->member("Clone",{}).object;projectedPeer->member("MoveFirst",{});assert(projectedPeer->item("score").asNumber()==41);
    assert(projectedFields->member("Item",{VbaValue::integer(0)}).object->member("SourceField",{}).asText()=="score");
    assert(sql.exec("CREATE TABLE projected_defaults(id INTEGER PRIMARY KEY,shown INTEGER,omitted TEXT DEFAULT 'native-default',stamp DATE DEFAULT CURRENT_TIMESTAMP)"));sql.finish();
    auto subset=open("SELECT shown FROM projected_defaults");assert(subset->member("Updatable",{}).truthy());subset->member("AddNew",{});subset->assignItem("shown",VbaValue::longInteger(17));subset->member("Update",{});
    assert(subset->member("Fields",{}).object->member("Count",{}).asNumber()==1 && subset->item("shown").asNumber()==17);
    assert(sql.exec("SELECT shown,omitted,stamp FROM projected_defaults") && sql.next() && sql.value(0).toInt()==17 && sql.value(1).toString()=="native-default" && !sql.value(2).isNull());sql.finish();
    assert(sql.exec("CREATE TABLE projected_counter(id INTEGER PRIMARY KEY AUTOINCREMENT,shown INTEGER)"));sql.finish();
    auto hiddenGenerator=open("SELECT shown FROM projected_counter");error([&] {hiddenGenerator->member("AddNew",{});},3251);assert(hiddenGenerator->member("EditMode",{}).asNumber()==0);
    assert(sql.exec("SELECT COUNT(*) FROM projected_counter") && sql.next() && sql.value(0).toInt()==0);sql.finish();
    auto reordered=open("SELECT label,score FROM query_edit_rows ORDER BY id");assert(reordered->member("Fields",{VbaValue::integer(0)}).object->member("Name",{}).asText()=="label");
    reordered->member("Edit",{});reordered->assignItem("label",VbaValue::string("reordered"));reordered->member("Update",{});
    assert(sql.exec("SELECT label FROM query_edit_rows WHERE id=0") && sql.next() && sql.value(0).toString()=="reordered");sql.finish();
    assert(!open("SELECT score,score FROM query_edit_rows")->member("Updatable",{}).truthy());

    assert(!open("SELECT * FROM query_edit_rows",4)->member("Updatable",{}).truthy());
    assert(sql.exec("CREATE TABLE no_query_key(value INTEGER)"));assert(sql.exec("INSERT INTO no_query_key VALUES(7)"));sql.finish();assert(!open("SELECT * FROM no_query_key")->member("Updatable",{}).truthy());
    Host host(db);const auto result=executeVbaProcedure(R"VBA(Function EditStarQuery As Long
Dim rows As DAO.Recordset
Set rows=CurrentDb.OpenRecordset("SELECT score AS EditedScore FROM query_edit_rows WHERE id=1",dbOpenDynaset)
If Not rows.Updatable Then Err.Raise 5
If Not rows.Fields("EditedScore").DataUpdatable Then Err.Raise 5
rows.Edit
rows!EditedScore=12
rows.Update
EditStarQuery=rows!EditedScore
rows.Close
End Function)VBA","EditStarQuery",host);
    if(result.status!=VbaExecutionStatus::Completed) std::cerr<<"Editable star: "<<result.explanation<<" line "<<result.line<<" error "<<result.errorNumber<<'\n';
    assert(result.status==VbaExecutionStatus::Completed && result.typedReturnValue->number==12);
    assert(sql.exec("SELECT score,label FROM query_edit_rows WHERE id=1") && sql.next() && sql.value(0).toInt()==12 && sql.value(1).toString()=="defined");sql.finish();
}

void testJoinedProjectionDynasets() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-joined-projection");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE write_join_rows(id INTEGER PRIMARY KEY,lookup_id INTEGER,label TEXT,amount CURRENCY_TICKS)"));
    assert(sql.exec("CREATE TABLE join_lookup(id INTEGER PRIMARY KEY,name TEXT,other_key INTEGER)"));
    assert(sql.exec("INSERT INTO write_join_rows VALUES(1,7,'one',9007199254740993),(2,7,'two',10000),(3,8,'three',30000),(4,NULL,'four',40000)"));
    assert(sql.exec("INSERT INTO join_lookup VALUES(7,'seven',7),(9,'nine',7)"));sql.finish();
    auto database=makeDaoDatabase(db);
    const auto error=[](auto operation,int expected){int number=0;try{operation();}catch(const VbaRuntimeError& failure){number=failure.number;}assert(number==expected);};
    const auto open=[&](const std::string& source,int mode=2){return database->member("OpenRecordset",{VbaValue::string(source),VbaValue::integer(static_cast<std::int16_t>(mode))}).object;};
    const std::string source="SELECT t.label AS caption,t.amount AS total FROM write_join_rows AS t INNER JOIN join_lookup AS u ON t.lookup_id=u.id ORDER BY t.id DESC";
    const auto setParam=[](const std::shared_ptr<VbaObject>& q,const char* name,const VbaValue& value){q->member("Parameters",{VbaValue::string(name)}).object->assign("Value",value);};
    for(const std::string caseSource:{"SELECT t.label AS [Label],t.id AS [ID] FROM write_join_rows AS t","SELECT t.label AS [Label],t.id AS [ID] FROM write_join_rows AS t INNER JOIN join_lookup AS u ON t.lookup_id=u.id"}) {
        auto typed=open(caseSource);assert(typed->member("Updatable",{}).truthy());
        auto metadata=typed->member("Fields",{VbaValue::integer(0)}).object;
        assert(metadata->member("Name",{}).asText()=="Label"&&metadata->member("SourceField",{}).asText()=="label"&&metadata->member("SourceTable",{}).asText()=="write_join_rows");
        assert(typed->member("Fields",{VbaValue::integer(1)}).object->member("Name",{}).asText()=="ID");typed->member("Close",{});
    }
    auto money=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("PARAMETERS price CURRENCY; SELECT t.id,t.amount FROM write_join_rows AS t INNER JOIN join_lookup AS u ON t.lookup_id=u.id WHERE t.amount=price")}).object;
    setParam(money,"price",VbaValue::currency(10000));auto moneyRows=money->member("OpenRecordset",{}).object;assert(moneyRows->member("Updatable",{}).truthy()&&moneyRows->item("id").asNumber()==2&&moneyRows->item("amount").currencyUnits==10000);moneyRows->member("Close",{});
    auto moneyRead=money->member("OpenRecordset",{VbaValue::integer(4)}).object;assert(!moneyRead->member("Updatable",{}).truthy()&&moneyRead->item("id").asNumber()==2&&moneyRead->item("amount").currencyUnits==10000);moneyRead->member("Close",{});
    auto rows=open(source);assert(rows->member("Updatable",{}).truthy()&&rows->item("caption").asText()=="two");
    auto field=rows->member("Fields",{VbaValue::string("total")}).object;assert(field->member("SourceTable",{}).asText()=="write_join_rows"&&field->member("SourceField",{}).asText()=="amount"&&field->member("DataUpdatable",{}).truthy());
    assert(rows->member("Fields",{}).object->member("Count",{}).asNumber()==2);
    rows->member("Edit",{});rows->assignItem("total",VbaValue::currency(9007199254740995LL));rows->member("Update",{});
    assert(sql.exec("SELECT id,amount FROM write_join_rows ORDER BY id")&&sql.next()&&sql.value(0).toInt()==1&&sql.value(1).toLongLong()==9007199254740993LL&&sql.next()&&sql.value(0).toInt()==2&&sql.value(1).toLongLong()==9007199254740995LL);sql.finish();
    setParam(money,"price",VbaValue::currency(9007199254740995LL));auto highMoney=money->member("OpenRecordset",{}).object;assert(highMoney->member("Updatable",{}).truthy()&&highMoney->item("id").asNumber()==2&&highMoney->item("amount").currencyUnits==9007199254740995LL);highMoney->member("Close",{});
    auto peer=rows->member("Clone",{}).object;peer->member("MoveFirst",{});peer->member("Edit",{});peer->assignItem("caption",VbaValue::string("two edited"));peer->member("Update",{});assert(rows->item("caption").asText()=="two edited");peer->member("Close",{});
    auto snapshot=open(source,4);assert(!snapshot->member("Updatable",{}).truthy()&&snapshot->item("caption").asText()=="two edited"&&snapshot->item("total").currencyUnits==9007199254740995LL);snapshot->member("MoveNext",{});assert(snapshot->item("caption").asText()=="one");snapshot->member("MoveNext",{});assert(snapshot->member("EOF",{}).truthy());snapshot->member("Close",{});
    error([&]{rows->member("Delete",{});},3251);error([&]{rows->member("AddNew",{});},3251);
    rows->member("MoveNext",{});assert(rows->item("caption").asText()=="one");rows->member("Edit",{});rows->assignItem("caption",VbaValue::string("must not save"));
    assert(sql.exec("DELETE FROM join_lookup WHERE id=7"));sql.finish();error([&]{rows->member("Update",{});},3197);rows->member("CancelUpdate",{});rows->member("Requery",{});assert(rows->member("EOF",{}).truthy()&&rows->member("BOF",{}).truthy());
    assert(sql.exec("SELECT label FROM write_join_rows WHERE id=1")&&sql.next()&&sql.value(0).toString()=="one");sql.finish();
    assert(sql.exec("INSERT INTO join_lookup VALUES(7,'seven',7)"));sql.finish();rows->member("Requery",{});assert(rows->item("caption").asText()=="two edited");rows->member("Close",{});
    const std::string reversed="SELECT t.* FROM join_lookup AS u INNER JOIN write_join_rows AS t ON u.id=t.lookup_id ORDER BY t.id ASC";
    auto definition=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string(reversed)}).object;auto right=definition->member("OpenRecordset",{}).object;
    assert(right->member("Updatable",{}).truthy()&&right->item("id").asNumber()==1);right->member("Edit",{});right->assignItem("label",VbaValue::string("one edited"));right->member("Update",{});right->member("Close",{});
    auto literal=open("SELECT t.id,t.label FROM write_join_rows AS t INNER JOIN join_lookup AS u ON t.lookup_id=u.id WHERE t.id=1 AND t.lookup_id=7 ORDER BY t.id DESC");assert(literal->member("Updatable",{}).truthy()&&literal->item("id").asNumber()==1);literal->member("MoveNext",{});assert(literal->member("EOF",{}).truthy());literal->member("Close",{});
    auto joinedParameters=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("PARAMETERS wanted LONG, wantedLabel TEXT; SELECT t.id,t.label,t.amount FROM write_join_rows AS t INNER JOIN join_lookup AS u ON t.lookup_id=u.id WHERE t.id>=wanted AND t.label=wantedLabel ORDER BY t.id ASC")}).object;
    setParam(joinedParameters,"wanted",VbaValue::longInteger(1));setParam(joinedParameters,"wantedLabel",VbaValue::string("one edited"));auto paramRows=joinedParameters->member("OpenRecordset",{}).object;
    assert(paramRows->member("Updatable",{}).truthy()&&paramRows->item("id").asNumber()==1);auto paramRead=joinedParameters->member("OpenRecordset",{VbaValue::integer(4)}).object;assert(!paramRead->member("Updatable",{}).truthy()&&paramRead->item("id").asNumber()==1);paramRead->member("Close",{});
    setParam(joinedParameters,"wanted",VbaValue::longInteger(2));setParam(joinedParameters,"wantedLabel",VbaValue::string("two edited"));paramRows->member("Requery",{});assert(paramRows->item("id").asNumber()==1);
    paramRows->member("Requery",{VbaValue::reference(joinedParameters)});assert(paramRows->item("id").asNumber()==2&&paramRows->item("amount").currencyUnits==9007199254740995LL);
    paramRows->member("Edit",{});paramRows->assignItem("amount",VbaValue::currency(9007199254740997LL));paramRows->member("Update",{});paramRows->member("Close",{});
    auto mixedLiteral=open("SELECT t.id,t.label FROM write_join_rows AS t INNER JOIN join_lookup AS u ON t.lookup_id=u.id WHERE t.id>=1 AND u.name='seven' ORDER BY t.id ASC");assert(mixedLiteral->member("Updatable",{}).truthy()&&mixedLiteral->item("id").asNumber()==1);mixedLiteral->member("MoveNext",{});assert(mixedLiteral->item("id").asNumber()==2);mixedLiteral->member("MoveNext",{});assert(mixedLiteral->member("EOF",{}).truthy());mixedLiteral->member("Close",{});
    auto targetText=open("SELECT t.id FROM write_join_rows AS t INNER JOIN join_lookup AS u ON t.lookup_id=u.id WHERE t.label='one edited'");assert(targetText->member("Updatable",{}).truthy()&&targetText->item("id").asNumber()==1);targetText->member("Close",{});
    auto lookupParameter=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("PARAMETERS needle TEXT; SELECT t.id,t.label FROM write_join_rows AS t INNER JOIN join_lookup AS u ON t.lookup_id=u.id WHERE u.name=needle ORDER BY t.id ASC")}).object;
    setParam(lookupParameter,"needle",VbaValue::string("seven"));auto lookupRows=lookupParameter->member("OpenRecordset",{}).object;assert(lookupRows->member("Updatable",{}).truthy()&&lookupRows->item("id").asNumber()==1);
    auto lookupRead=lookupParameter->member("OpenRecordset",{VbaValue::integer(4)}).object;assert(!lookupRead->member("Updatable",{}).truthy()&&lookupRead->item("id").asNumber()==1);lookupRead->member("MoveNext",{});assert(lookupRead->item("id").asNumber()==2);lookupRead->member("MoveNext",{});assert(lookupRead->member("EOF",{}).truthy());lookupRead->member("Close",{});
    lookupRows->member("Edit",{});lookupRows->assignItem("label",VbaValue::string("must not save lookup stale"));assert(sql.exec("UPDATE join_lookup SET name='changed' WHERE id=7"));sql.finish();error([&]{lookupRows->member("Update",{});},3197);lookupRows->member("CancelUpdate",{});lookupRows->member("Requery",{});assert(lookupRows->member("EOF",{}).truthy());
    assert(sql.exec("SELECT label FROM write_join_rows WHERE id=1")&&sql.next()&&sql.value(0).toString()=="one edited");sql.finish();assert(sql.exec("UPDATE join_lookup SET name='seven' WHERE id=7"));sql.finish();lookupRows->member("Requery",{});assert(lookupRows->item("id").asNumber()==1);
    setParam(lookupParameter,"needle",VbaValue::string("nine"));lookupRows->member("Requery",{VbaValue::reference(lookupParameter)});assert(lookupRows->member("EOF",{}).truthy()&&lookupRows->member("Updatable",{}).truthy());setParam(lookupParameter,"needle",VbaValue::string("seven"));lookupRows->member("Requery",{VbaValue::reference(lookupParameter)});assert(lookupRows->item("id").asNumber()==1);lookupRows->member("Close",{});
    auto mixedParameter=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("PARAMETERS wanted LONG, needle TEXT; SELECT t.id FROM write_join_rows AS t INNER JOIN join_lookup AS u ON t.lookup_id=u.id WHERE t.id>=wanted AND u.name=needle")}).object;
    setParam(mixedParameter,"wanted",VbaValue::longInteger(1));setParam(mixedParameter,"needle",VbaValue::string("seven"));auto mixedRead=mixedParameter->member("OpenRecordset",{}).object;assert(mixedRead->member("Updatable",{}).truthy()&&!mixedRead->member("EOF",{}).truthy());mixedRead->member("Close",{});
    for(const std::string source2:{"SELECT t.id,u.name FROM write_join_rows AS t INNER JOIN join_lookup AS u ON t.lookup_id=u.id","SELECT t.id FROM write_join_rows AS t INNER JOIN join_lookup AS u ON t.lookup_id=u.other_key","SELECT t.id FROM write_join_rows AS t INNER JOIN join_lookup AS u ON t.lookup_id=u.id WHERE u.name Like 'sev*'","SELECT t.id FROM write_join_rows AS t INNER JOIN join_lookup AS u ON t.lookup_id=u.id WHERE t.id=1 OR u.id=7","SELECT id FROM write_join_rows WHERE id=3"}) {
        auto check=open(source2);const bool direct=source2=="SELECT id FROM write_join_rows WHERE id=3";assert(check->member("Updatable",{}).truthy()==direct);check->member("Close",{});
    }
    Host host(db);const auto result=executeVbaProcedure(R"VBA(Sub EditJoined()
Dim r As DAO.Recordset
Set r=CurrentDb.OpenRecordset("SELECT t.id,t.label FROM write_join_rows AS t INNER JOIN join_lookup AS u ON t.lookup_id=u.id ORDER BY t.id")
If Not r.Updatable Then Err.Raise 5
r.Edit
r!label="VBA joined"
r.Update
r.Close
End Sub
)VBA","EditJoined",host);assert(result.status==VbaExecutionStatus::Completed);
    assert(sql.exec("SELECT id,label,amount FROM write_join_rows ORDER BY id")&&sql.next()&&sql.value(0).toInt()==1&&sql.value(1).toString()=="VBA joined"&&sql.value(2).toLongLong()==9007199254740993LL&&sql.next()&&sql.value(0).toInt()==2&&sql.value(1).toString()=="two edited"&&sql.value(2).toLongLong()==9007199254740997LL&&sql.next()&&sql.value(0).toInt()==3&&sql.value(1).toString()=="three"&&sql.next()&&sql.value(0).toInt()==4&&!sql.next());sql.finish();
    assert(sql.exec("SELECT id,name FROM join_lookup ORDER BY id")&&sql.next()&&sql.value(0).toInt()==7&&sql.value(1).toString()=="seven"&&sql.next()&&sql.value(0).toInt()==9&&sql.value(1).toString()=="nine"&&!sql.next());sql.finish();
    auto guard=open(source);guard->member("Edit",{});guard->assignItem("caption",VbaValue::string("stale joined write"));assert(sql.exec("ALTER TABLE join_lookup RENAME COLUMN id TO code"));sql.finish();error([&]{guard->member("Update",{});},3420);guard->member("CancelUpdate",{});guard->member("Close",{});
    assert(sql.exec("SELECT label FROM write_join_rows WHERE id=2")&&sql.next()&&sql.value(0).toString()=="two edited");sql.finish();
}

void testJoinedProjectionExactParameters() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-joined-exact-parameters");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE exact_join_target(id INTEGER PRIMARY KEY,lookup_id INTEGER,caption TEXT,amount CURRENCY_TICKS)"));
    assert(sql.exec("CREATE TABLE exact_join_lookup(id INTEGER PRIMARY KEY,fee CURRENCY_TICKS)"));
    assert(sql.exec("INSERT INTO exact_join_lookup VALUES(7,-9223372036854775808),(8,10000),(9,9007199254740993)"));
    assert(sql.exec("INSERT INTO exact_join_target VALUES(1,7,'one',9007199254740993),(2,7,'two',9007199254740994),(3,8,'three',10000),(4,9,'four',9007199254740993),(5,6,'missing',9007199254740993)"));sql.finish();
    auto database=makeDaoDatabase(db);
    const auto setParam=[](const std::shared_ptr<VbaObject>& q,const char* name,const VbaValue& value){q->member("Parameters",{VbaValue::string(name)}).object->assign("Value",value);};
    const auto query=[&](const std::string& source){return database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string(source)}).object;};
    const auto error=[](auto operation,int expected){int number=0;try{operation();}catch(const VbaRuntimeError& failure){number=failure.number;}assert(number==expected);};
    const auto currency=[](qint64 value){return VbaValue::currency(value);};
    const auto params=query("PARAMETERS price CURRENCY, wantedFee CURRENCY; SELECT t.id,t.caption,t.amount FROM exact_join_target AS t INNER JOIN exact_join_lookup AS u ON t.lookup_id=u.id WHERE t.amount=price AND u.fee=wantedFee ORDER BY t.id");
    constexpr qint64 high=9007199254740993LL,minimum=std::numeric_limits<qint64>::min();
    setParam(params,"price",currency(high));setParam(params,"wantedFee",currency(minimum));
    auto rows=params->member("OpenRecordset",{}).object;auto snapshot=params->member("OpenRecordset",{VbaValue::integer(4)}).object;
    assert(rows->member("Updatable",{}).truthy()&&!snapshot->member("Updatable",{}).truthy());
    const auto check=[&](const auto& cursor,int id,qint64 amount){assert(!cursor->member("EOF",{}).truthy()&&cursor->item("id").asNumber()==id&&cursor->item("amount").currencyUnits==amount);};
    check(rows,1,high);check(snapshot,1,high);rows->member("MoveNext",{});snapshot->member("MoveNext",{});assert(rows->member("EOF",{}).truthy()&&snapshot->member("EOF",{}).truthy());
    rows->member("MoveFirst",{});rows->member("Edit",{});rows->assignItem("caption",VbaValue::string("exact joined edit"));rows->member("Update",{});check(rows,1,high);
    assert(sql.exec("SELECT caption FROM exact_join_target WHERE id=1")&&sql.next()&&sql.value(0).toString()=="exact joined edit");sql.finish();
    rows->member("Edit",{});rows->assignItem("caption",VbaValue::string("stale lookup"));
    assert(sql.exec("UPDATE exact_join_lookup SET fee=-9223372036854775807 WHERE id=7"));sql.finish();error([&]{rows->member("Update",{});},3197);rows->member("CancelUpdate",{});rows->member("Requery",{});assert(rows->member("EOF",{}).truthy());
    assert(sql.exec("SELECT caption FROM exact_join_target WHERE id=1")&&sql.next()&&sql.value(0).toString()=="exact joined edit");sql.finish();
    assert(sql.exec("UPDATE exact_join_lookup SET fee=-9223372036854775808 WHERE id=7"));sql.finish();rows->member("Requery",{});check(rows,1,high);
    setParam(params,"price",currency(10000));setParam(params,"wantedFee",currency(10000));
    rows->member("Requery",{});check(rows,1,high);
    rows->member("Requery",{VbaValue::reference(params)});snapshot->member("Requery",{VbaValue::reference(params)});check(rows,3,10000);check(snapshot,3,10000);
    setParam(params,"price",currency(high+1));setParam(params,"wantedFee",currency(minimum));
    rows->member("Requery",{VbaValue::reference(params)});snapshot->member("Requery",{VbaValue::reference(params)});check(rows,2,high+1);check(snapshot,2,high+1);
    setParam(params,"wantedFee",VbaValue{});rows->member("Requery",{VbaValue::reference(params)});assert(rows->member("EOF",{}).truthy());snapshot->member("Requery",{VbaValue::reference(params)});assert(snapshot->member("EOF",{}).truthy());
    rows->member("Close",{});snapshot->member("Close",{});
    const auto shared=query("PARAMETERS sameValue CURRENCY; SELECT t.id,t.amount FROM exact_join_target AS t INNER JOIN exact_join_lookup AS u ON t.lookup_id=u.id WHERE t.amount=sameValue AND u.fee=sameValue");
    setParam(shared,"sameValue",currency(high));auto cursor=shared->member("OpenRecordset",{}).object;assert(cursor->member("Updatable",{}).truthy());check(cursor,4,high);cursor->member("MoveNext",{});assert(cursor->member("EOF",{}).truthy());cursor->member("Close",{});
    const auto crossOr=query("PARAMETERS price CURRENCY, wantedFee CURRENCY; SELECT t.id,t.amount FROM exact_join_target AS t INNER JOIN exact_join_lookup AS u ON t.lookup_id=u.id WHERE t.amount=price OR u.fee=wantedFee");
    setParam(crossOr,"price",currency(10000));setParam(crossOr,"wantedFee",currency(10000));auto readonly=crossOr->member("OpenRecordset",{}).object;assert(!readonly->member("Updatable",{}).truthy());readonly->member("Close",{});
    setParam(crossOr,"price",currency(high));error([&]{(void)crossOr->member("OpenRecordset",{});},3251);
    assert(sql.exec("SELECT COUNT(*) FROM exact_join_target")&&sql.next()&&sql.value(0).toInt()==5);sql.finish();
    database.reset();db.close();
}

void testEditableParameterizedQueryDef() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-editable-parameters");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE write_params(id INTEGER PRIMARY KEY,group_code INTEGER,label TEXT,amount CURRENCY_TICKS,stamped DATETIME,flag BOOLEAN)"));
    assert(sql.exec("CREATE TABLE _la_objects(kind TEXT,name TEXT,definition TEXT,PRIMARY KEY(kind,name))"));
    assert(sql.exec("INSERT INTO write_params VALUES(1,7,'O''Brien',9007199254740993,'2026-01-03 00:00:00',-1),(2,7,'O''Brien',10000,'2026-01-04 00:00:00',-1),(3,8,'O''Brien',30000,'2026-01-04 00:00:00',0),(4,7,'other',-9223372036854775808,'2026-01-04 00:00:00',0),(5,7,'O''Brien',50000,'2025-12-31 00:00:00',-1)"));sql.finish();
    auto database=makeDaoDatabase(db);
    const auto error=[](auto operation,int expected){int number=0;try{operation();}catch(const VbaRuntimeError& failure){number=failure.number;}assert(number==expected);};
    const auto parameter=[&](const std::shared_ptr<VbaObject>& q,const char* name,const VbaValue& value){q->member("Parameters",{VbaValue::string(name)}).object->assign("Value",value);};
    const std::string source="PARAMETERS p LONG, needle TEXT, since DATETIME; SELECT id,label AS caption,amount FROM write_params WHERE group_code=p AND label=needle AND stamped>=since ORDER BY id DESC";
    auto q=database->member("CreateQueryDef",{VbaValue::string("By parameters"),VbaValue::string(source)}).object;
    parameter(q,"p",VbaValue::longInteger(7));parameter(q,"needle",VbaValue::string("O'Brien"));parameter(q,"since",VbaValue::dateSerial(QDate(1899,12,30).daysTo(QDate(2026,1,1))));
    auto cursor=q->member("OpenRecordset",{}).object;assert(cursor->member("Updatable",{}).truthy()&&cursor->item("id").asNumber()==2);
    assert(cursor->member("Fields",{VbaValue::string("caption")}).object->member("SourceField",{}).asText()=="label");
    auto snapshot=q->member("OpenRecordset",{VbaValue::integer(4)}).object;assert(!snapshot->member("Updatable",{}).truthy()&&snapshot->item("id").asNumber()==2);
    snapshot->member("MoveNext",{});assert(snapshot->item("id").asNumber()==1&&snapshot->item("amount").currencyUnits==9007199254740993LL);snapshot->member("MoveNext",{});assert(snapshot->member("EOF",{}).truthy());snapshot->member("Close",{});
    auto locked=q->member("OpenRecordset",{VbaValue::integer(2),VbaValue::integer(4)}).object;assert(!locked->member("Updatable",{}).truthy());locked->member("Close",{});
    auto namedRebind=q->member("OpenRecordset",{}).object;assert(namedRebind->item("id").asNumber()==2);
    parameter(q,"p",VbaValue::longInteger(8));auto other=q->member("OpenRecordset",{}).object;assert(other->member("Updatable",{}).truthy()&&other->item("id").asNumber()==3);
    namedRebind->member("Requery",{VbaValue::reference(q)});assert(namedRebind->item("id").asNumber()==3&&namedRebind->member("Updatable",{}).truthy());namedRebind->member("Close",{});
    cursor->member("Requery",{});assert(cursor->item("id").asNumber()==2); // Original opening parameters.
    auto clone=cursor->member("Clone",{}).object;clone->member("MoveFirst",{});clone->member("Edit",{});clone->assignItem("amount",VbaValue::currency(9007199254740995LL));clone->member("Update",{});
    assert(cursor->item("amount").currencyUnits==9007199254740995LL);
    assert(sql.exec("SELECT amount FROM write_params WHERE id=2")&&sql.next()&&sql.value(0).toLongLong()==9007199254740995LL);sql.finish();clone->member("Close",{});
    auto money=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("PARAMETERS moneyValue CURRENCY; SELECT id,amount FROM write_params WHERE amount=moneyValue")}).object;
    // The full-range binding is independently proved against a physical
    // Currency field; adjacent values beyond Double precision stay distinct.
    parameter(money,"moneyValue",VbaValue::currency(9007199254740995LL));
    auto high=money->member("OpenRecordset",{}).object;assert(high->member("Updatable",{}).truthy()&&high->item("id").asNumber()==2&&high->item("amount").currencyUnits==9007199254740995LL);
    auto highSnapshot=money->member("OpenRecordset",{VbaValue::integer(4)}).object;
    assert(!highSnapshot->member("Updatable",{}).truthy()&&highSnapshot->item("id").asNumber()==2&&highSnapshot->item("amount").currencyUnits==9007199254740995LL);
    const auto exactOrigin=highSnapshot->member("Fields",{VbaValue::string("amount")}).object;
    assert(exactOrigin->member("SourceTable",{}).asText()=="write_params"&&exactOrigin->member("SourceField",{}).asText()=="amount");
    auto highReadonly=money->member("OpenRecordset",{VbaValue::integer(2),VbaValue::integer(4)}).object;assert(!highReadonly->member("Updatable",{}).truthy()&&highReadonly->item("amount").currencyUnits==9007199254740995LL);highReadonly->member("Close",{});
    parameter(money,"moneyValue",VbaValue::currency(9007199254740993LL));auto adjacent=money->member("OpenRecordset",{}).object;assert(adjacent->item("id").asNumber()==1&&adjacent->item("amount").currencyUnits==9007199254740993LL);adjacent->member("Close",{});
    high->member("Requery",{});assert(high->item("id").asNumber()==2);
    // Explicit QueryDef replacement changes the parameter values of this
    // same cursor, including transitions between ordinary and exact binding.
    const auto priorBookmark=high->member("Bookmark",{});
    high->member("Requery",{VbaValue::reference(money)});assert(high->item("id").asNumber()==1&&high->item("amount").currencyUnits==9007199254740993LL);
    bool obsoleteBookmarkRefused=false;try{high->assign("Bookmark",priorBookmark);}catch(const VbaRuntimeError&){obsoleteBookmarkRefused=true;}assert(obsoleteBookmarkRefused&&high->item("id").asNumber()==1);
    auto refreshedSnapshot=money->member("OpenRecordset",{VbaValue::integer(4)}).object;
    parameter(money,"moneyValue",VbaValue::currency(30000LL));high->member("Requery",{VbaValue::reference(money)});assert(high->member("Updatable",{}).truthy()&&high->item("id").asNumber()==3);
    refreshedSnapshot->member("Requery",{VbaValue::reference(money)});assert(!refreshedSnapshot->member("Updatable",{}).truthy()&&refreshedSnapshot->item("id").asNumber()==3);
    parameter(money,"moneyValue",VbaValue::currency(9007199254740995LL));refreshedSnapshot->member("Requery",{VbaValue::reference(money)});assert(!refreshedSnapshot->member("Updatable",{}).truthy()&&refreshedSnapshot->item("id").asNumber()==2&&refreshedSnapshot->item("amount").currencyUnits==9007199254740995LL);refreshedSnapshot->member("Close",{});
    high->member("Requery",{VbaValue::reference(money)});assert(high->item("id").asNumber()==2&&high->item("amount").currencyUnits==9007199254740995LL);
    high->member("Requery",{VbaValue::missing()});assert(high->item("id").asNumber()==2);
    auto unset=database->member("CreateQueryDef",{VbaValue::string(""),money->member("SQL",{})}).object;
    error([&]{high->member("Requery",{VbaValue::reference(unset)});},3061);assert(high->item("id").asNumber()==2);
    auto different=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("PARAMETERS p LONG; SELECT id FROM write_params WHERE id=p")}).object;parameter(different,"p",VbaValue::longInteger(1));
    error([&]{high->member("Requery",{VbaValue::reference(different)});},3251);assert(high->item("id").asNumber()==2);
    {
        auto foreign=QSqlDatabase::addDatabase("QSQLITE","dao-parameter-requery-foreign");foreign.setDatabaseName(":memory:");assert(foreign.open());QSqlQuery otherSql(foreign);
        assert(otherSql.exec("CREATE TABLE write_params(id INTEGER PRIMARY KEY,amount CURRENCY_TICKS)"));otherSql.finish();
        auto otherDatabase=makeDaoDatabase(foreign);auto foreignQuery=otherDatabase->member("CreateQueryDef",{VbaValue::string(""),money->member("SQL",{})}).object;
        parameter(foreignQuery,"moneyValue",VbaValue::currency(9007199254740995LL));error([&]{high->member("Requery",{VbaValue::reference(foreignQuery)});},3420);assert(high->item("id").asNumber()==2);foreignQuery->member("Close",{});
    }
    QSqlDatabase::removeDatabase("dao-parameter-requery-foreign");
    error([&]{high->member("Requery",{VbaValue::longInteger(1)});},13);error([&]{high->member("Requery",{VbaValue::reference(money),VbaValue::reference(money)});},450);
    high->member("Edit",{});high->assignItem("amount",VbaValue::currency(1234));error([&]{high->member("Requery",{VbaValue::reference(money)});},3219);assert(high->item("amount").currencyUnits==1234);high->member("CancelUpdate",{});
    high->assign("Filter",VbaValue::string("id=2"));high->assign("Sort",VbaValue::string("id DESC"));
    auto highClone=high->member("Clone",{}).object;error([&]{high->member("Requery",{VbaValue::reference(money)});},3251);assert(high->item("id").asNumber()==2);
    auto highDerived=highClone->member("OpenRecordset",{VbaValue::integer(4)}).object;
    assert(highDerived->item("id").asNumber()==2&&highDerived->item("amount").currencyUnits==9007199254740995LL);highDerived->member("Close",{});highClone->member("Close",{});
    error([&]{high->member("CopyQueryDef",{});},3251);
    high->member("Edit",{});high->assignItem("amount",VbaValue::currency(9007199254740997LL));high->member("Update",{});
    assert(sql.exec("SELECT amount FROM write_params WHERE id=2")&&sql.next()&&sql.value(0).toLongLong()==9007199254740997LL);sql.finish();
    high->member("Requery",{});assert(high->member("EOF",{}).truthy()&&high->member("BOF",{}).truthy());high->member("Close",{});
    assert(highSnapshot->item("amount").currencyUnits==9007199254740995LL);highSnapshot->member("Close",{});
    parameter(money,"moneyValue",VbaValue::currency(std::numeric_limits<std::int64_t>::min()));auto minimum=money->member("OpenRecordset",{}).object;
    assert(minimum->item("id").asNumber()==4&&minimum->item("amount").currencyUnits==std::numeric_limits<std::int64_t>::min());minimum->member("Close",{});
    auto unproved=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("PARAMETERS moneyValue CURRENCY; SELECT id,amount+1 AS computed FROM write_params WHERE amount=moneyValue")}).object;
    parameter(unproved,"moneyValue",VbaValue::currency(9007199254740997LL));error([&]{(void)unproved->member("OpenRecordset",{});},3251);error([&]{(void)unproved->member("OpenRecordset",{VbaValue::integer(4)});},3251);
    parameter(money,"moneyValue",VbaValue::currency(30000LL));auto exact=money->member("OpenRecordset",{}).object;
    assert(exact->member("Updatable",{}).truthy()&&exact->item("id").asNumber()==3&&exact->item("amount").currencyUnits==30000LL);exact->member("MoveNext",{});assert(exact->member("EOF",{}).truthy());exact->member("Close",{});
    auto moneySnapshot=money->member("OpenRecordset",{VbaValue::integer(4)}).object;assert(!moneySnapshot->member("Updatable",{}).truthy()&&moneySnapshot->item("id").asNumber()==3&&moneySnapshot->item("amount").currencyUnits==30000LL);moneySnapshot->member("MoveNext",{});assert(moneySnapshot->member("EOF",{}).truthy());moneySnapshot->member("Close",{});
    auto yes=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("PARAMETERS chosen BOOLEAN; SELECT id,flag FROM write_params WHERE flag=chosen ORDER BY id")}).object;
    parameter(yes,"chosen",VbaValue::logical(true));auto logical=yes->member("OpenRecordset",{}).object;
    assert(logical->member("Updatable",{}).truthy()&&logical->item("id").asNumber()==1);logical->member("MoveNext",{});assert(logical->item("id").asNumber()==2);logical->member("MoveNext",{});assert(logical->item("id").asNumber()==5);logical->member("MoveNext",{});assert(logical->member("EOF",{}).truthy());logical->member("Close",{});
    error([&]{cursor->member("AddNew",{});},3251);assert(cursor->member("EditMode",{}).asNumber()==0);
    cursor->member("MoveNext",{});assert(cursor->item("id").asNumber()==1);cursor->member("Edit",{});cursor->assignItem("amount",VbaValue::currency(1));
    assert(sql.exec("UPDATE write_params SET group_code=8 WHERE id=1"));sql.finish();error([&]{cursor->member("Update",{});},3197);
    cursor->member("CancelUpdate",{});cursor->member("Requery",{});assert(cursor->item("id").asNumber()==2);
    cursor->member("Delete",{});cursor->member("MoveNext",{});assert(cursor->member("EOF",{}).truthy());cursor->member("Close",{});
    other->member("Requery",{});assert(other->item("id").asNumber()==3);other->member("MoveNext",{});assert(other->item("id").asNumber()==1&&other->item("amount").currencyUnits==9007199254740993LL);other->member("Close",{});
    parameter(q,"p",VbaValue{});auto empty=q->member("OpenRecordset",{}).object;assert(empty->member("EOF",{}).truthy()&&empty->member("BOF",{}).truthy());empty->member("Close",{});
    auto unsupported=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("PARAMETERS p DOUBLE; SELECT id FROM write_params WHERE group_code>p")}).object;
    parameter(unsupported,"p",VbaValue::numeric(7.5));auto read=unsupported->member("OpenRecordset",{}).object;assert(!read->member("Updatable",{}).truthy()&&!read->member("EOF",{}).truthy());read->member("Close",{});
    Host host(db);const auto result=executeVbaProcedure(R"VBA(Sub EditParameterQuery()
Dim q As DAO.QueryDef, r As DAO.Recordset
Set q=CurrentDb.CreateQueryDef("","PARAMETERS p LONG; SELECT id,label FROM write_params WHERE id=p")
q.Parameters("p").Value=1
Set r=q.OpenRecordset(dbOpenDynaset)
If Not r.Updatable Then Err.Raise 5
q.Parameters("p").Value=3
r.Requery NewQueryDef:=q
If r!id<>3 Then Err.Raise 5
r.Edit
r!label="updated"
r.Update
r.Close
q.Close
End Sub
)VBA","EditParameterQuery",host);assert(result.status==VbaExecutionStatus::Completed);
    assert(sql.exec("SELECT id,group_code,label,amount FROM write_params ORDER BY id"));
    assert(sql.next()&&sql.value(0).toInt()==1&&sql.value(1).toInt()==8&&sql.value(3).toLongLong()==9007199254740993LL);
    assert(sql.next()&&sql.value(0).toInt()==3&&sql.value(2).toString()=="updated"&&sql.value(3).toLongLong()==30000);
    assert(sql.next()&&sql.value(0).toInt()==4&&sql.value(2).toString()=="other"&&sql.value(3).toLongLong()==std::numeric_limits<qlonglong>::min());
    assert(sql.next()&&sql.value(0).toInt()==5&&sql.value(3).toLongLong()==50000&&!sql.next());sql.finish();
    // A non-projected predicate field can be renamed by external raw DDL.
    // The stale frozen expression must never select a different row or be
    // reinterpreted as a double-quoted SQL string literal.
    assert(sql.exec("CREATE TABLE param_guard(id INTEGER PRIMARY KEY,selector TEXT,label TEXT)"));
    assert(sql.exec("INSERT INTO param_guard VALUES(1,'selector','before'),(2,'other','untouched')"));sql.finish();
    auto guard=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("PARAMETERS keyText TEXT; SELECT id,label FROM param_guard WHERE selector=keyText")}).object;
    parameter(guard,"keyText",VbaValue::string("selector"));auto guarded=guard->member("OpenRecordset",{}).object;assert(guarded->member("Updatable",{}).truthy()&&guarded->item("id").asNumber()==1);
    guarded->member("Edit",{});guarded->assignItem("label",VbaValue::string("must not save"));
    assert(sql.exec("ALTER TABLE param_guard RENAME COLUMN selector TO changed"));sql.finish();
    error([&]{guarded->member("Update",{});},3420);guarded->member("CancelUpdate",{});error([&]{guarded->member("Requery",{});},3420);
    bool staleReadRefused=false;try{guarded->assign("Filter",VbaValue::string("id>0"));(void)guarded->member("OpenRecordset",{VbaValue::integer(4)});}catch(const VbaRuntimeError&){staleReadRefused=true;}assert(staleReadRefused);guarded->member("Close",{});
    assert(sql.exec("SELECT label FROM param_guard ORDER BY id")&&sql.next()&&sql.value(0).toString()=="before"&&sql.next()&&sql.value(0).toString()=="untouched"&&!sql.next());sql.finish();
}

void testRecordsetCopyQueryDef() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-copy-querydef"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE copy_rows(id INTEGER PRIMARY KEY,value INTEGER)"));
    assert(sql.exec("INSERT INTO copy_rows VALUES(1,10),(2,20)"));
    auto database=makeDaoDatabase(db);
    const std::string source="SELECT id,value FROM copy_rows ORDER BY id";
    auto query=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string(source)}).object;
    auto cursor=query->member("OpenRecordset",{}).object;
    query->assign("SQL",VbaValue::string("SELECT 99 AS value"));
    query->member("Close",{});
    auto copy=cursor->member("CopyQueryDef",{}).object;
    assert(copy->member("SQL",{}).asText()==source && copy->member("Name",{}).asText().empty());
    auto independent=cursor->member("CopyQueryDef",{}).object;
    copy->assign("SQL",VbaValue::string(source+" DESC"));
    auto reverse=copy->member("OpenRecordset",{}).object;
    assert(reverse->item("id").asNumber()==2 && cursor->item("id").asNumber()==1);
    assert(independent->member("SQL",{}).asText()==source);
    auto clone=cursor->member("Clone",{}).object;
    assert(clone->member("CopyQueryDef",{}).object->member("SQL",{}).asText()==source);
    const auto error=[](auto operation,int expected) { int number=0;try {operation();}catch(const VbaRuntimeError& failure) {number=failure.number;}assert(number==expected); };
    error([&] {cursor->member("CopyQueryDef",{VbaValue::integer(1)});},450);
    auto table=database->member("OpenRecordset",{VbaValue::string("copy_rows")}).object;
    error([&] {table->member("CopyQueryDef",{});},3251);
    auto parameterized=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("PARAMETERS p LONG; SELECT id FROM copy_rows WHERE id=p")}).object;
    parameterized->member("Parameters",{VbaValue::string("p")}).object->assign("Value",VbaValue::longInteger(1));
    auto bound=parameterized->member("OpenRecordset",{}).object;
    error([&] {bound->member("CopyQueryDef",{});},3251);
    cursor->member("Close",{}); error([&] {cursor->member("CopyQueryDef",{});},3420);
    assert(independent->member("OpenRecordset",{}).object->item("value").asNumber()==10);
    assert(sql.exec("CREATE VIEW copy_origin_view AS SELECT id,value AS aliased FROM copy_rows"));
    auto originQuery=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("PARAMETERS p LONG; SELECT aliased AS renamed FROM copy_origin_view WHERE id=p")}).object;
    auto queryOrigin=originQuery->member("Fields",{VbaValue::string("renamed")}).object;
    assert(queryOrigin->member("SourceField",{}).asText()=="value" && queryOrigin->member("SourceTable",{}).asText()=="copy_rows");
    error([&] {queryOrigin->assign("SourceTable",VbaValue::string("other"));},383);
    originQuery->assign("SQL",VbaValue::string("SELECT value FROM copy_other"));
    error([&] {queryOrigin->member("SourceField",{});},3420);
    auto catalogOrigin=database->member("TableDefs",{VbaValue::string("copy_rows")}).object->member("Fields",{VbaValue::string("value")}).object;
    assert(catalogOrigin->member("SourceField",{}).asText()=="value" && catalogOrigin->member("SourceTable",{}).asText()=="copy_rows");
    auto lineage=database->member("OpenRecordset",{VbaValue::string("SELECT aliased AS renamed FROM copy_origin_view")}).object;
    auto originField=lineage->member("Fields",{VbaValue::string("renamed")}).object;
    assert(originField->member("SourceField",{}).asText()=="value" && originField->member("SourceTable",{}).asText()=="copy_rows");
    lineage->member("MoveLast",{});lineage->member("MoveNext",{});
    assert(originField->member("SourceField",{}).asText()=="value");
    error([&] {originField->assign("SourceField",VbaValue::string("other"));},383);
    error([&] {originField->member("SourceTable",{VbaValue::integer(1)});},450);
    assert(sql.exec("CREATE TABLE copy_other(id INTEGER,value INTEGER)"));assert(sql.exec("INSERT INTO copy_other VALUES(1,40),(2,50)"));
    auto joined=database->member("OpenRecordset",{VbaValue::string("SELECT a.value AS left_value,b.value AS right_value FROM copy_rows AS a INNER JOIN copy_other AS b ON a.id=b.id")}).object;
    assert(joined->member("Fields",{VbaValue::string("left_value")}).object->member("SourceTable",{}).asText()=="copy_rows");
    assert(joined->member("Fields",{VbaValue::string("right_value")}).object->member("SourceTable",{}).asText()=="copy_other");
    for(const auto* queryText:{"SELECT value+1 AS calculated FROM copy_rows","SELECT value AS calculated FROM copy_rows UNION ALL SELECT value FROM copy_other"}) {
        auto unproven=database->member("OpenRecordset",{VbaValue::string(queryText)}).object;
        error([&] {unproven->member("Fields",{VbaValue::string("calculated")}).object->member("SourceField",{});},3251);
    }
    assert(sql.exec("CREATE TEMP TABLE copy_rows(id INTEGER,value INTEGER)"));assert(sql.exec("INSERT INTO temp.copy_rows VALUES(9,90)"));
    auto shadowOrigin=database->member("OpenRecordset",{VbaValue::string("SELECT value FROM copy_rows")}).object;
    error([&] {shadowOrigin->member("Fields",{VbaValue::string("value")}).object->member("SourceTable",{});},3251);
    shadowOrigin->member("Close",{});assert(sql.exec("DROP TABLE temp.copy_rows"));
    assert(table->member("Fields",{VbaValue::string("value")}).object->member("SourceField",{}).asText()=="value");
    error([&] {table->member("Fields",{VbaValue::string("value")}).object->member("SourceTable",{});},3251);
    lineage->member("Close",{});error([&] {originField->member("SourceField",{});},3420);
    auto ordered=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("SELECT id,value FROM copy_rows ORDER BY id DESC")}).object->member("OpenRecordset",{}).object;
    assert(ordered->member("Filter",{}).asText().empty() && ordered->member("Sort",{}).asText().empty());
    ordered->assign("Filter",VbaValue::string("value>=10")); ordered->assign("Sort",VbaValue::string("id ASC"));
    assert(ordered->item("id").asNumber()==2);
    auto orderedClone=ordered->member("Clone",{}).object;
    assert(orderedClone->member("Filter",{}).asText()=="value>=10" && orderedClone->member("Sort",{}).asText()=="id ASC");
    orderedClone->assign("Filter",VbaValue::string("id=2"));
    assert(ordered->member("Filter",{}).asText()=="value>=10");
    orderedClone->member("Close",{});
    auto ascending=ordered->member("OpenRecordset",{VbaValue::integer(4)}).object;
    assert(ascending->member("Type",{}).asNumber()==4 && !ascending->member("Updatable",{}).truthy());
    assert(ascending->item("id").asNumber()==1 && ordered->item("id").asNumber()==2);
    assert(ascending->member("Fields",{VbaValue::string("id")}).object->member("SourceTable",{}).asText()=="copy_rows");
    ascending->member("MoveNext",{}); assert(ascending->item("id").asNumber()==2);
    ordered->assign("Filter",VbaValue::string("value>10"));
    auto clipped=ordered->member("OpenRecordset",{VbaValue::integer(4)}).object;
    assert(clipped->member("RecordCount",{}).asNumber()==1 && clipped->item("id").asNumber()==2);
    clipped->assign("Filter",VbaValue::string("id=1"));
    assert(clipped->member("OpenRecordset",{VbaValue::integer(4)}).object->member("EOF",{}).truthy());
    ordered->assign("Filter",VbaValue::string("value>"));
    error([&] {ordered->member("OpenRecordset",{VbaValue::integer(4)});},3075);
    assert(ordered->item("id").asNumber()==2 && clipped->item("id").asNumber()==2);
    ordered->assign("Filter",VbaValue::string("")); ordered->assign("Sort",VbaValue::string("missing DESC"));
    error([&] {ordered->member("OpenRecordset",{VbaValue::integer(4)});},3251);
    error([&] {ordered->member("OpenRecordset",{});},3251);
    error([&] {ordered->member("OpenRecordset",{VbaValue::integer(2)});},3251);
    error([&] {ordered->assign("Filter",VbaValue{});},94);
    error([&] {table->assign("Filter",VbaValue::string("id=1"));},3251);
    bound->assign("Filter",VbaValue::string("id=1")); bound->assign("Sort",VbaValue::string("id DESC"));
    auto boundDerived=bound->member("OpenRecordset",{VbaValue::integer(4)}).object;
    assert(boundDerived->item("id").asNumber()==1);
    auto typed=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("SELECT CCur(value) AS amount FROM copy_rows")}).object->member("OpenRecordset",{}).object;
    typed->assign("Filter",VbaValue::string("amount>10")); typed->assign("Sort",VbaValue::string("amount DESC"));
    auto typedDerived=typed->member("OpenRecordset",{VbaValue::integer(4)}).object;
    assert(typedDerived->item("amount").kind==VbaValue::Kind::Currency && typedDerived->item("amount").currencyUnits==200000);
    assert(typedDerived->member("Fields",{VbaValue::string("amount")}).object->member("Type",{}).asNumber()==5);
    ordered->member("Close",{});
    assert(clipped->item("value").asNumber()==20);
    error([&] {ordered->member("OpenRecordset",{VbaValue::integer(4)});},3420);
    Host host(db); const auto result=executeVbaProcedure(R"VBA(Sub CopyDefinition()
Dim q As DAO.QueryDef, r As DAO.Recordset, copied As DAO.QueryDef
Set q=CurrentDb.CreateQueryDef("","SELECT value FROM copy_rows ORDER BY id")
Set r=q.OpenRecordset
Set copied=r.CopyQueryDef
q.Close
r.Close
If Not TypeOf copied Is DAO.QueryDef Then Err.Raise 5
Set r=copied.OpenRecordset
If r!value<>10 Then Err.Raise 5
r.Filter="value>10"
r.Sort="value DESC"
Set r=r.OpenRecordset(Type:=dbOpenSnapshot)
If r!value<>20 Or r.RecordCount<>1 Then Err.Raise 5
If r.Fields("value").SourceField<>"value" Or r.Fields("value").SourceTable<>"copy_rows" Then Err.Raise 5
End Sub)VBA","CopyDefinition",host);
    if(result.status!=VbaExecutionStatus::Completed) std::cerr<<"CopyQueryDef VBA: "<<result.errorNumber<<" line "<<result.line<<" "<<result.explanation<<'\n';
    assert(result.status==VbaExecutionStatus::Completed);
    const auto current=executeVbaProcedure(R"VBA(Function KeepCurrentDuringAdd As Long
Dim rows As DAO.Recordset
Set rows=CurrentDb.OpenRecordset("copy_rows")
rows.MoveLast
rows.AddNew
rows!id=3
rows!value=30
rows.Update
If rows!id<>2 Then Err.Raise 5
rows.Bookmark=rows.LastModified
If rows!id<>3 Or rows!value<>30 Then Err.Raise 5
KeepCurrentDuringAdd=rows!id
rows.Close
End Function)VBA","KeepCurrentDuringAdd",host);
    assert(current.status==VbaExecutionStatus::Completed && current.typedReturnValue->number==3);
    const auto deleted=executeVbaProcedure(R"VBA(Function DeleteCursorRows As Long
Dim rows As DAO.Recordset, count As Long
Set rows=CurrentDb.OpenRecordset("copy_rows",dbOpenDynaset)
Do While Not rows.EOF
rows.Delete
rows.MoveNext
count=count+1
Loop
DeleteCursorRows=count
rows.Close
End Function)VBA","DeleteCursorRows",host);
    if(deleted.status!=VbaExecutionStatus::Completed) std::cerr<<"Delete loop: "<<deleted.explanation<<" line "<<deleted.line<<" error "<<deleted.errorNumber<<'\n';
    assert(deleted.status==VbaExecutionStatus::Completed && deleted.typedReturnValue->number==3);
    assert(sql.exec("SELECT COUNT(*) FROM copy_rows") && sql.next() && sql.value(0).toInt()==0);sql.finish();

}

void testEditableTypedAliases() {
    using namespace linaccess;auto db=QSqlDatabase::addDatabase("QSQLITE","dao-typed-alias");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);auto database=makeDaoDatabase(db);
    auto table=database->member("CreateTableDef",{VbaValue::string("AliasTyped")}).object;
    auto id=table->member("CreateField",{VbaValue::string("ID"),VbaValue::integer(4)}).object;id->assign("Attributes",VbaValue::longInteger(16));table->member("Fields",{}).object->member("Append",{VbaValue::reference(id)});
    for(const auto& item:std::vector<std::tuple<const char*,int,const char*>>{{"Measured",6,"0.1"},{"Stamp",8,"Now()"},{"Label",10,"\"initial\""},{"Payload",11,""}}) {
        auto field=table->member("CreateField",{VbaValue::string(std::get<0>(item)),VbaValue::integer(std::get<1>(item)),VbaValue::longInteger(std::get<1>(item)==10 ? 12 : 0)}).object;
        if(*std::get<2>(item)) field->assign("DefaultValue",VbaValue::string(std::get<2>(item)));table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    }
    auto primary=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;primary->assign("Primary",VbaValue::logical(true));primary->member("Fields",{}).object->member("Append",{primary->member("CreateField",{VbaValue::string("ID")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(primary)});database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    auto rows=database->member("OpenRecordset",{VbaValue::string("SELECT Label AS Caption,ID AS KeyValue,Measured AS Ratio,Stamp AS Moment,Payload AS Bytes FROM AliasTyped ORDER BY KeyValue"),VbaValue::integer(2)}).object;
    assert(rows->member("Updatable",{}).truthy());rows->member("AddNew",{});assert(rows->item("KeyValue").asNumber()==1 && rows->item("Ratio").numericType==VbaValue::NumericType::Single && rows->item("Moment").kind==VbaValue::Kind::Date);
    rows->assignItem("Caption",VbaValue::string("created"));rows->member("Fields",{VbaValue::string("Bytes")}).object->member("AppendChunk",{VbaValue::byteArray({0,1,255})});rows->member("Update",{});
    assert(rows->item("Caption").asText()=="created");
    auto key=rows->member("Fields",{VbaValue::string("KeyValue")}).object;assert(key->member("Attributes",{}).asNumber()==49 && key->member("SourceField",{}).asText()=="ID");assert(key->member("Properties",{VbaValue::string("SourceField")}).object->member("Value",{}).asText()=="ID");
    auto caption=rows->member("Fields",{VbaValue::string("Caption")}).object;
    assert(caption->member("Attributes",{}).asNumber()==34);
    assert(caption->member("Properties",{VbaValue::string("Attributes")}).object->member("Value",{}).asNumber()==34);
    assert(rows->member("Fields",{VbaValue::string("Ratio")}).object->member("Attributes",{}).asNumber()==33);
    assert(rows->member("Fields",{VbaValue::string("Bytes")}).object->member("Attributes",{}).asNumber()==34);
    auto physicalSnapshot=database->member("OpenRecordset",{VbaValue::string("AliasTyped"),VbaValue::integer(4)}).object;
    assert(physicalSnapshot->member("Fields",{VbaValue::string("Label")}).object->member("Attributes",{}).asNumber()==2 && !physicalSnapshot->member("Fields",{VbaValue::string("Label")}).object->member("DataUpdatable",{}).truthy());
    assert(sql.exec("PRAGMA query_only=ON"));sql.finish();assert(caption->member("Attributes",{}).asNumber()==2 && !caption->member("DataUpdatable",{}).truthy());assert(sql.exec("PRAGMA query_only=OFF"));sql.finish();assert(caption->member("Attributes",{}).asNumber()==34);
assert(caption->member("DataUpdatable",{}).truthy() && caption->member("Properties",{VbaValue::string("DataUpdatable")}).object->member("Value",{}).truthy());assert(caption->member("Size",{}).asNumber()==12 && caption->member("Properties",{VbaValue::string("DefaultValue")}).object->member("Value",{}).asText()=="\"initial\"");
    auto peer=rows->member("Clone",{}).object;peer->member("MoveFirst",{});peer->member("Edit",{});peer->assignItem("Caption",VbaValue::string("peer"));int number=0;try {peer->assignItem("KeyValue",VbaValue::longInteger(99));}catch(const VbaRuntimeError& failure) {number=failure.number;}assert(number==3164);peer->member("Update",{});
    assert(rows->item("Caption").asText()=="peer");assert(sql.exec("SELECT Label,hex(Payload),Stamp FROM main.AliasTyped WHERE ID=1") && sql.next() && sql.value(0).toString()=="peer" && sql.value(1).toString()=="0001FF" && !sql.value(2).isNull());sql.finish();
    assert(sql.exec("CREATE TABLE AliasMoney(id INTEGER PRIMARY KEY,amount CURRENCY_TICKS DEFAULT 12500)"));sql.finish();
    auto money=database->member("OpenRecordset",{VbaValue::string("SELECT amount AS Total,id AS KeyValue FROM AliasMoney"),VbaValue::integer(2)}).object;
    assert(money->member("Updatable",{}).truthy());money->member("AddNew",{});money->assignItem("KeyValue",VbaValue::longInteger(1));assert(money->item("Total").currencyUnits==12500);money->assignItem("Total",VbaValue::currency(1234567890123456LL));money->member("Update",{});
    assert(money->item("Total").currencyUnits==1234567890123456LL && money->member("Fields",{VbaValue::string("Total")}).object->member("Type",{}).asNumber()==5);
    assert(sql.exec("SELECT amount FROM main.AliasMoney WHERE id=1") && sql.next() && sql.value(0).toLongLong()==1234567890123456LL);sql.finish();
}

void testNativeCurrencyCreation() {
    using namespace linaccess;auto db=QSqlDatabase::addDatabase("QSQLITE","dao-currency-create");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);auto database=makeDaoDatabase(db);
    auto table=database->member("CreateTableDef",{VbaValue::string("NativeMoney")}).object;
    auto id=table->member("CreateField",{VbaValue::string("ID"),VbaValue::integer(4)}).object;table->member("Fields",{}).object->member("Append",{VbaValue::reference(id)});
    auto amount=table->member("CreateField",{VbaValue::string("Amount"),VbaValue::integer(5)}).object;amount->assign("Required",VbaValue::logical(true));amount->assign("DefaultValue",VbaValue::string("12.3456"));table->member("Fields",{}).object->member("Append",{VbaValue::reference(amount)});
    auto primary=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;primary->assign("Primary",VbaValue::logical(true));primary->member("Fields",{}).object->member("Append",{primary->member("CreateField",{VbaValue::string("ID")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(primary)});database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    assert(amount->member("Type",{}).asNumber()==5 && amount->member("Size",{}).asNumber()==8 && amount->member("DefaultValue",{}).asText()=="12.3456" && amount->member("Required",{}).truthy());
    amount->assign("ValidationText",VbaValue::string("Currency bound"));amount->assign("ValidationRule",VbaValue::string("Between -0.0001 And 12.3456"));
    assert(amount->member("ValidationRule",{}).asText()=="Between -0.0001 And 12.3456");
    for(const auto* rule:{">0.00001",">1e2",">549755813888",">0 Or SQL()"}) {int number=0;try {amount->assign("ValidationRule",VbaValue::string(rule));}catch(const VbaRuntimeError& failure) {number=failure.number;}assert(number==3251 && amount->member("ValidationRule",{}).asText()=="Between -0.0001 And 12.3456");}
    assert(!sql.exec("INSERT INTO NativeMoney VALUES(99,12.3457)"));sql.finish();
    auto rows=database->member("OpenRecordset",{VbaValue::string("NativeMoney")}).object;rows->member("AddNew",{});rows->assignItem("ID",VbaValue::longInteger(1));assert(rows->item("Amount").currencyUnits==123456);rows->member("Update",{});
    assert(sql.exec("SELECT Amount,typeof(Amount) FROM main.NativeMoney WHERE ID=1") && sql.next() && currencyFromRealStorage(sql.value(0).toDouble()).currencyUnits==123456 && sql.value(1).toString()=="real");sql.finish();
    database->member("Execute",{VbaValue::string("INSERT INTO NativeMoney(ID,Amount) VALUES(2,'1.23455')")});assert(sql.exec("SELECT Amount FROM NativeMoney WHERE ID=2") && sql.next() && currencyFromRealStorage(sql.value(0).toDouble()).currencyUnits==12346);sql.finish();
    assert(!sql.exec("INSERT INTO main.NativeMoney VALUES(3,1.23456)"));sql.finish();
    auto extra=table->member("CreateField",{VbaValue::string("Extra"),VbaValue::integer(5)}).object;extra->assign("DefaultValue",VbaValue::string("-0.0001"));table->member("Fields",{}).object->member("Append",{VbaValue::reference(extra)});
    assert(sql.exec("SELECT Extra FROM NativeMoney ORDER BY ID") && sql.next() && currencyFromRealStorage(sql.value(0).toDouble()).currencyUnits==-1 && sql.next() && currencyFromRealStorage(sql.value(0).toDouble()).currencyUnits==-1);sql.finish();
    const auto snapshotMoney=[&] {std::vector<std::pair<quint64,quint64>> values;assert(sql.exec("SELECT Amount,Extra FROM main.NativeMoney ORDER BY ID"));while(sql.next()) values.emplace_back(std::bit_cast<quint64>(sql.value(0).toDouble()),std::bit_cast<quint64>(sql.value(1).toDouble()));sql.finish();return values;};
    const auto originalMoney=snapshotMoney();

    const auto moneyTable=[&] {return database->member("TableDefs",{VbaValue::string("NativeMoney")}).object;};
    const auto moneyField=[&] {return moneyTable()->member("Fields",{VbaValue::string("Amount")}).object;};
    int ruleMigrationError=0;try {moneyField()->assign("ValidationRule",VbaValue::string("<=1"));}catch(const VbaRuntimeError& failure) {ruleMigrationError=failure.number;}assert(ruleMigrationError!=0 && snapshotMoney()==originalMoney && moneyField()->member("ValidationRule",{}).asText()=="Between -0.0001 And 12.3456");
    moneyField()->assign("DefaultValue",VbaValue::string("2.0001"));assert(moneyField()->member("DefaultValue",{}).asText()=="2.0001" && snapshotMoney()==originalMoney);
    moneyField()->assign("Required",VbaValue::logical(false));assert(!moneyField()->member("Required",{}).truthy() && snapshotMoney()==originalMoney);
    moneyField()->assign("OrdinalPosition",VbaValue::longInteger(2));assert(moneyField()->member("OrdinalPosition",{}).asNumber()==2 && snapshotMoney()==originalMoney);
    auto moneyIndex=moneyTable()->member("CreateIndex",{VbaValue::string("MoneyOrder")}).object;moneyIndex->member("Fields",{}).object->member("Append",{moneyIndex->member("CreateField",{VbaValue::string("Amount")})});moneyTable()->member("Indexes",{}).object->member("Append",{VbaValue::reference(moneyIndex)});assert(snapshotMoney()==originalMoney);
    moneyTable()->member("Indexes",{}).object->member("Delete",{VbaValue::string("MoneyOrder")});assert(snapshotMoney()==originalMoney);
    moneyField()->assign("ValidationRule",VbaValue::string("Between -0.0001 And 12.3456 Or Is Null"));database->member("Execute",{VbaValue::string("INSERT INTO NativeMoney(ID,Amount) VALUES(3,NULL)")});int requiredError=0;try {moneyField()->assign("Required",VbaValue::logical(true));}catch(const VbaRuntimeError& failure) {requiredError=failure.number;}assert(requiredError!=0 && !moneyField()->member("Required",{}).truthy());
    assert(sql.exec("SELECT COUNT(*) FROM NativeMoney WHERE ID=3 AND Amount IS NULL") && sql.next() && sql.value(0).toInt()==1);sql.finish();database->member("Execute",{VbaValue::string("DELETE FROM NativeMoney WHERE ID=3")});assert(snapshotMoney()==originalMoney);
    int conversionError=0;try {moneyField()->assign("Type",VbaValue::integer(7));}catch(const VbaRuntimeError& failure) {conversionError=failure.number;}assert(conversionError==383 && moneyField()->member("Type",{}).asNumber()==5 && snapshotMoney()==originalMoney);
    changeNativeNumericFieldType(db,"NativeMoney","Amount",7);assert(moneyField()->member("Type",{}).asNumber()==7 && snapshotMoney()==originalMoney);changeNativeNumericFieldType(db,"NativeMoney","Amount",5);assert(moneyField()->member("Type",{}).asNumber()==5 && snapshotMoney()==originalMoney);
    moneyField()->assign("Name",VbaValue::string("RenamedAmount"));assert(sql.exec("SELECT RenamedAmount,Extra FROM main.NativeMoney WHERE ID=1") && sql.next() && currencyFromRealStorage(sql.value(0).toDouble()).currencyUnits==123456 && currencyFromRealStorage(sql.value(1).toDouble()).currencyUnits==-1);sql.finish();
    moneyTable()->assign("Name",VbaValue::string("RenamedMoney"));database->member("Execute",{VbaValue::string("INSERT INTO RenamedMoney(ID) VALUES(3)")});assert(sql.exec("SELECT RenamedAmount,Extra FROM RenamedMoney WHERE ID=3") && sql.next() && currencyFromRealStorage(sql.value(0).toDouble()).currencyUnits==20001 && currencyFromRealStorage(sql.value(1).toDouble()).currencyUnits==-1);sql.finish();
    auto rejected=database->member("CreateTableDef",{VbaValue::string("RejectedMoney")}).object->member("CreateField",{VbaValue::string("Amount"),VbaValue::integer(5)}).object;
    for(const auto* literal:{"1.23455","549755813888","1e2","SomeFunction()"}) {int number=0;try {rejected->assign("DefaultValue",VbaValue::string(literal));}catch(const VbaRuntimeError& failure) {number=failure.number;}assert(number==3251 && rejected->member("DefaultValue",{}).asText().empty());}
    Host host(db);const auto result=executeVbaProcedure(R"VBA(Function MakeMoney As Currency
Dim t As DAO.TableDef,f As DAO.Field,r As DAO.Recordset
Set t=CurrentDb.CreateTableDef("VbaMoney")
Set f=t.CreateField("Amount",dbCurrency)
f.DefaultValue="1.2500"
f.ValidationRule="Between 1.2500 And 1.2501"
f.ValidationText="Exact money"
t.Fields.Append f
CurrentDb.TableDefs.Append t
Set r=CurrentDb.OpenRecordset("VbaMoney")
r.AddNew
r.Update
MakeMoney=r!Amount
r.Close
End Function)VBA","MakeMoney",host);
    if(result.status!=VbaExecutionStatus::Completed) std::cerr<<"Currency create error="<<result.errorNumber<<" line="<<result.line<<'\n';assert(result.status==VbaExecutionStatus::Completed && result.typedReturnValue->currencyUnits==12500);
}

void testLosslessCurrencyTypeChanges() {
    using namespace linaccess;auto db=QSqlDatabase::addDatabase("QSQLITE","currency-type-changes");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);auto database=makeDaoDatabase(db);
    const auto make=[&](const char* name,int code,const char* initial) {
        auto table=database->member("CreateTableDef",{VbaValue::string(name)}).object;auto field=table->member("CreateField",{VbaValue::string("Value"),VbaValue::integer(code)}).object;field->assign("DefaultValue",VbaValue::string(initial));table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});return table;
    };
    const auto kind=[&](const char* name) {return database->member("TableDefs",{VbaValue::string(name)}).object->member("Fields",{VbaValue::string("Value")}).object->member("Type",{}).asNumber();};
    make("IntegralMoney",4,"3");database->member("Execute",{VbaValue::string("INSERT INTO IntegralMoney VALUES(3),(NULL)")});changeNativeNumericFieldType(db,"IntegralMoney","Value",5);assert(kind("IntegralMoney")==5);changeNativeNumericFieldType(db,"IntegralMoney","Value",4);assert(kind("IntegralMoney")==4);assert(sql.exec("SELECT Value FROM IntegralMoney ORDER BY rowid") && sql.next() && sql.value(0).toInt()==3 && sql.next() && sql.value(0).isNull());sql.finish();
    auto good=make("ExactMoney",7,"1.25");database->member("Execute",{VbaValue::string("INSERT INTO ExactMoney VALUES(1.25),(0.0001)")});good->member("Fields",{VbaValue::string("Value")}).object->assign("DefaultValue",VbaValue::string("2.0001"));changeNativeNumericFieldType(db,"ExactMoney","Value",5);assert(kind("ExactMoney")==5);
    assert(sql.exec("SELECT Value FROM ExactMoney ORDER BY rowid") && sql.next() && currencyFromRealStorage(sql.value(0).toDouble()).currencyUnits==12500 && sql.next() && currencyFromRealStorage(sql.value(0).toDouble()).currencyUnits==1);sql.finish();
    database->member("Execute",{VbaValue::string("INSERT INTO ExactMoney DEFAULT VALUES")});assert(sql.exec("SELECT Value FROM ExactMoney ORDER BY rowid DESC LIMIT 1") && sql.next() && currencyFromRealStorage(sql.value(0).toDouble()).currencyUnits==20001);sql.finish();
    const auto refused=[&](const char* name,const char* value) {make(name,7,"1.25");database->member("Execute",{VbaValue::string(std::string("INSERT INTO ")+name+" VALUES("+value+")")});assert(sql.exec(QString("SELECT Value FROM ")+name) && sql.next());const auto bits=std::bit_cast<quint64>(sql.value(0).toDouble());sql.finish();int error=0;try {changeNativeNumericFieldType(db,name,"Value",5);}catch(const VbaRuntimeError& failure) {error=failure.number;}assert(error!=0 && kind(name)==7);assert(sql.exec(QString("SELECT Value FROM ")+name) && sql.next() && std::bit_cast<quint64>(sql.value(0).toDouble())==bits);sql.finish();};
    refused("RoundedMoney","1.23456");refused("LargeMoney","549755813888");
    auto ruled=make("RuledMoney",7,"1.25");ruled->member("Fields",{VbaValue::string("Value")}).object->assign("ValidationRule",VbaValue::string(">0"));changeNativeNumericFieldType(db,"RuledMoney","Value",5);assert(kind("RuledMoney")==5);
    auto precise=make("PreciseRuleMoney",7,"1.25");precise->member("Fields",{VbaValue::string("Value")}).object->assign("ValidationRule",VbaValue::string(">0.00001"));int ruleError=0;try {changeNativeNumericFieldType(db,"PreciseRuleMoney","Value",5);}catch(const VbaRuntimeError& failure) {ruleError=failure.number;}assert(ruleError==3251 && kind("PreciseRuleMoney")==7);
}

void testOwnedQueryDefs() {
    testEditableStarQueryDynasets();
    testEditableTypedAliases();
    testNativeCurrencyCreation();
    testLosslessCurrencyTypeChanges();
    testRecordsetCopyQueryDef();
    testEditableParameterizedQueryDef();
    testJoinedProjectionDynasets();
    testJoinedProjectionExactParameters();
    auto db=QSqlDatabase::addDatabase("QSQLITE","owned-querydef-sql"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE records(value INTEGER)"));
    assert(sql.exec("INSERT INTO records VALUES(1),(2),(3)"));
    assert(sql.exec("CREATE TABLE _la_objects(kind TEXT,name TEXT,definition TEXT,PRIMARY KEY(kind,name))"));
    const auto save=[&](const QString& name,const QString& source) {
        sql.prepare("INSERT INTO _la_objects VALUES('query',?,?)"); sql.addBindValue(name);
        sql.addBindValue(QString::fromUtf8(QJsonDocument(QJsonObject{{"sql",source},{"archive","preserve"}}).toJson(QJsonDocument::Compact)));
        assert(sql.exec()); sql.finish();
    };
    save("Owned Base","SELECT value FROM records");
    save("Owned Caller","PARAMETERS p Long; SELECT value FROM [Owned Base] WHERE value>=p");
    Host host(db);
    const auto result=linaccess::executeVbaProcedure(R"VBA(Sub OwnedDefinitions()
Dim query As DAO.QueryDef, other As DAO.QueryDef, base As DAO.QueryDef, parameter As DAO.Parameter
Dim rows As DAO.Recordset, workspace As DAO.Workspace
Set query=CurrentDb.QueryDefs("owned caller")
If query.Type<>dbQSelect Or VarType(query.Type)<>vbInteger Then Err.Raise 5
If query.Name<>"Owned Caller" Then Err.Raise 5
Set parameter=query.Parameters("p")
parameter.Value=2
Set rows=query.OpenRecordset(dbOpenSnapshot)
If rows.RecordCount<>1 Then Err.Raise 5
rows.MoveLast
If rows.RecordCount<>2 Then Err.Raise 5
rows.Close
query.SQL="PARAMETERS p Long; SELECT value*10 AS value FROM [Owned Base] WHERE value>=p"
On Error Resume Next
parameter.Value=1
Me!OwnedParameterError=CStr(Err.Number)
Err.Clear
On Error GoTo 0
Set other=CurrentDb.QueryDefs("Owned Caller")
If other.SQL<>query.SQL Then Err.Raise 5
other.Parameters("p").Value=3
Set rows=other.OpenRecordset(dbOpenSnapshot)
If rows!value<>30 Then Err.Raise 5
rows.Close
other.SQL="PARAMETERS q Long; SELECT value FROM [Owned Base] WHERE value>=q"
If query.SQL<>other.SQL Then Err.Raise 5
If query.Parameters.Count<>1 Then Err.Raise 5
Set base=CurrentDb.QueryDefs("Owned Base")
base.SQL="SELECT value FROM records WHERE value=3"
query.Parameters("q").Value=2
Set rows=query.OpenRecordset(dbOpenSnapshot)
If rows.RecordCount<>1 Or rows!value<>3 Then Err.Raise 5
rows.Close
Set workspace=DBEngine.Workspaces(0)
workspace.BeginTrans
query.SQL="SELECT 99 AS value"
workspace.Rollback
If InStr(query.SQL,"PARAMETERS q")<>1 Then Err.Raise 5
query.Close
On Error Resume Next
Me!OwnedClosedSQL=query.SQL
Me!OwnedClosedError=CStr(Err.Number)
End Sub
)VBA","OwnedDefinitions",host);
    if(result.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Synthetic owned QueryDef: "<<result.errorNumber<<" line "<<result.line<<" "<<result.explanation<<'\n';
    assert(result.status==linaccess::VbaExecutionStatus::Completed);
    assert(host.fields["OwnedParameterError"]=="3420" && host.fields["OwnedClosedError"]=="3420");
    const auto catalog=linaccess::executeVbaProcedure(R"VBA(Sub QueryCatalog()
Dim database As DAO.Database, definitions As DAO.QueryDefs, query As DAO.QueryDef, held As DAO.QueryDef
Dim temporary As DAO.QueryDef, rows As DAO.Recordset, workspace As DAO.Workspace
Dim item As Variant, count As Long
Set database=CurrentDb
Set definitions=database.QueryDefs
If Not TypeOf definitions Is DAO.QueryDefs Then Err.Raise 5
If definitions.Count<>2 Or VarType(definitions.Count)<>vbInteger Then Err.Raise 5
Set query=database.CreateQueryDef(Name:="Created From VBA",SQLText:="SELECT value FROM records")
If query.Name<>"Created From VBA" Then Err.Raise 5
If definitions.Count<>3 Then Err.Raise 5
Set held=definitions.Item("Created From VBA")
If Not (held Is definitions.Item("created from vba")) Then Err.Raise 5
Set rows=held.OpenRecordset(dbOpenSnapshot)
If rows.RecordCount<>1 Then Err.Raise 5
rows.MoveLast
If rows.RecordCount<>3 Then Err.Raise 5
rows.Close
Set temporary=database.CreateQueryDef("","SELECT 1 AS value")
If temporary.Name<>"" Or definitions.Count<>3 Then Err.Raise 5
temporary.Close
For Each item In definitions
If Len(item.Name)=0 Then Err.Raise 5
count=count+1
Next
If count<>3 Then Err.Raise 5
definitions.Refresh
If definitions.Item(0).Name<>"Created From VBA" Then Err.Raise 5
On Error Resume Next
Set query=database.CreateQueryDef("created from vba","SELECT 2 AS value")
Me!CreatedDuplicateError=CStr(Err.Number)
Err.Clear
On Error GoTo 0
If definitions.Count<>3 Then Err.Raise 5
Set workspace=DBEngine.Workspaces(0)
workspace.BeginTrans
Set query=database.CreateQueryDef("Rolled Back Query","SELECT 99 AS value")
If definitions.Count<>4 Then Err.Raise 5
workspace.Rollback
If definitions.Count<>3 Then Err.Raise 5
On Error Resume Next
Me!RolledQueryName=query.Name
Me!RolledQueryError=CStr(Err.Number)
Err.Clear
On Error GoTo 0
Set query=database.CreateQueryDef("Empty Created")
If query.SQL<>"" Then Err.Raise 5
query.SQL="SELECT 42 AS value"
Set rows=query.OpenRecordset(dbOpenSnapshot)
If rows!value<>42 Then Err.Raise 5
rows.Close
definitions.Delete "Empty Created"
Set temporary=database.CreateQueryDef("Empty Created","SELECT 7 AS value")
On Error Resume Next
Me!DeletedOldQuery=query.Name
Me!DeletedOldError=CStr(Err.Number)
Err.Clear
On Error GoTo 0
definitions.Delete "Empty Created"
If definitions.Count<>3 Then Err.Raise 5
workspace.BeginTrans
definitions.Delete "Created From VBA"
If definitions.Count<>2 Then Err.Raise 5
Set rows=definitions.Item("Owned Base").OpenRecordset(dbOpenSnapshot)
rows.Close
workspace.Rollback
If definitions.Count<>3 Then Err.Raise 5
On Error Resume Next
Me!DeletedHeldName=held.Name
Me!DeletedHeldError=CStr(Err.Number)
Err.Clear
On Error GoTo 0
Set held=definitions.Item("Created From VBA")
If held.Name<>"Created From VBA" Then Err.Raise 5
held.SQL="SELECT value+10 AS value FROM records ORDER BY value"
Set temporary=database.CreateQueryDef("","SELECT value FROM [Created From VBA] ORDER BY value")
Set rows=temporary.OpenRecordset(dbOpenSnapshot)
If rows!value<>11 Then Err.Raise 5
rows.Close
End Sub
)VBA","QueryCatalog",host);
    if(catalog.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Synthetic QueryDefs catalog: "<<catalog.errorNumber<<" line "<<catalog.line<<" "<<catalog.explanation<<'\n';
    assert(catalog.status==linaccess::VbaExecutionStatus::Completed);
    assert(host.fields["CreatedDuplicateError"]=="3012" && host.fields["RolledQueryError"]=="3420");
    assert(host.fields["DeletedOldError"]=="3420" && host.fields["DeletedHeldError"]=="3420");
    assert(sql.exec("SELECT COUNT(*) FROM _la_objects WHERE kind='query'") && sql.next() && sql.value(0).toInt()==3); sql.finish();

    assert(sql.exec("SELECT definition FROM _la_objects WHERE name='Owned Caller'") && sql.next());
    const auto definition=QJsonDocument::fromJson(sql.value(0).toByteArray()).object(); sql.finish();
    assert(definition.value("archive").toString()=="preserve" && definition.value("sql").toString().startsWith("PARAMETERS q"));
    assert(sql.exec("SELECT COUNT(*) FROM records") && sql.next() && sql.value(0).toInt()==3); sql.finish();
}

void testAccessEvalNumericOracle() {
    using namespace linaccess;QFile file(QFileInfo(QString::fromUtf8(__FILE__)).absoluteDir().filePath("access2003_reference/expression-observations.json"));assert(file.open(QIODevice::ReadOnly));const auto root=QJsonDocument::fromJson(file.readAll()).object();assert(root.value("schema_version").toInt()==1 && root.value("provenance").toObject().value("access_version").toString()=="11.0");
    auto db=QSqlDatabase::addDatabase("QSQLITE","access-eval-numeric-oracle");db.setDatabaseName(":memory:");assert(db.open());Host host(db);int checked=0;
    for(const auto& entry:root.value("observations").toArray()) {
        const auto row=entry.toObject();if(row.value("verification_group").toString()!="numeric") continue;const auto expression=row.value("expression").toString();VbaValue actual;
        try {actual=host.eval(expression.toStdString());}catch(const VbaRuntimeError& failure) {std::cerr<<"Access Eval numeric oracle "<<row.value("case").toString().toStdString()<<": error="<<failure.number<<"\n";assert(false);}
        const auto expectedType=row.value("vartype").toInt();const auto actualType=evaluateVbaExpression("VarType(value)",host,{{"value",actual}}).asNumber();if(actualType!=expectedType) std::cerr<<"Access Eval oracle "<<row.value("case").toString().toStdString()<<": type "<<actualType<<" expected "<<expectedType<<"\n";assert(actualType==expectedType);
        const auto expected=row.value("result").toObject();
        if(expectedType==0 || expectedType==1) {assert(actual.kind==(expectedType==0 ? VbaValue::Kind::Empty : VbaValue::Kind::Null));}
        else if(expectedType==6 || expectedType==14) {assert(actual.asText()==expected.value("invariant").toString().toStdString());}
        else if(expectedType==8) {assert(actual.asText()==expected.value("value").toString().toStdString());}
        else if(expectedType==5) {const auto bytes=QByteArray::fromHex(expected.value("bits").toString().toLatin1());assert(bytes.size()==8);std::uint64_t bits=0;for(int i=0;i<8;++i) bits|=static_cast<std::uint64_t>(static_cast<unsigned char>(bytes[i]))<<(8*i);const auto value=std::bit_cast<double>(bits);assert(std::abs(actual.asNumber()-value)<=2e-12*std::max(1.0,std::abs(value)));}
        else {assert(actual.asNumber()==expected.value("value").toDouble());}
        ++checked;
    }
    assert(checked==56);
    int checkedErrors=0;for(const auto& entry:root.value("errors").toArray()) {const auto row=entry.toObject();int error=0;try {(void)host.eval(row.value("expression").toString().toStdString());}catch(const VbaRuntimeError& failure) {error=failure.number;}if(error!=row.value("error_number").toInt()) std::cerr<<"Access Eval error oracle "<<row.value("case").toString().toStdString()<<": "<<error<<" expected "<<row.value("error_number").toInt()<<"\n";assert(error==row.value("error_number").toInt());++checkedErrors;}assert(checkedErrors==8);
}

void testNativeQueryCatalogProperties() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-query-catalog-properties");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE props_rows(id INTEGER4 PRIMARY KEY,value INTEGER4)"));assert(sql.exec("INSERT INTO props_rows VALUES(1,11),(2,22)"));sql.finish();
    Host host(db);auto database=host.currentDatabase();
    const QString statement="PARAMETERS p LONG; UPDATE props_rows SET value=p WHERE id=2";
    auto query=database->member("CreateQueryDef",{VbaValue::string("Property action"),VbaValue::string(statement.toStdString())}).object;
    const auto get=[](const std::shared_ptr<VbaObject>& object,const char* name){return object->member("Properties",{VbaValue::string(name)}).object;};
    const auto error=[](const auto& operation,int expected){int code=0;try{operation();}catch(const VbaRuntimeError& failure){code=failure.number;}assert(code==expected);};
    auto queryProps=query->member("Properties",{}).object;
    assert(queryProps&&query->member("Properties",{}).object==queryProps);
    auto queryName=get(query,"nAmE"),queryType=get(query,"Type"),sqlProperty=get(query,"SQL"),affected=get(query,"RecordsAffected");
    assert(queryName->scalarValue().asText()=="Property action"&&queryName->member("Type",{}).asNumber()==10);
    assert(queryType->scalarValue().asNumber()==48&&queryType->member("Type",{}).asNumber()==3);
    assert(sqlProperty->scalarValue().asText()==statement.toStdString()&&affected->scalarValue().asNumber()==0&&affected->member("Type",{}).asNumber()==4);
    error([&]{sqlProperty->member("Type",{});},3251);
    error([&]{queryType->assign("Value",VbaValue::integer(0));},383);
    error([&]{affected->assign("Value",VbaValue::longInteger(9));},383);
    error([&]{queryProps->member("Count",{});},3251);
    error([&]{queryProps->member("Item",{VbaValue::integer(0)});},3251);
    auto parameter=query->member("Parameters",{VbaValue::string("p")}).object;
    auto parameterProps=parameter->member("Properties",{}).object;
    assert(parameterProps&&parameter->member("Properties",{}).object==parameterProps);
    auto pName=get(parameter,"Name"),pType=get(parameter,"Type"),pValue=get(parameter,"Value");
    assert(pName->scalarValue().asText()=="p"&&pName->member("Type",{}).asNumber()==10);
    assert(pType->scalarValue().asNumber()==4&&pType->member("Type",{}).asNumber()==3);
    assert(pValue->scalarValue().kind==VbaValue::Kind::Null);
    error([&]{pValue->member("Type",{});},3251);
    error([&]{pName->assign("Value",VbaValue::string("other"));},383);
    error([&]{pType->assign("Value",VbaValue::integer(3));},383);
    pValue->assign("Value",VbaValue::longInteger(33));assert(parameter->member("Value",{}).asNumber()==33);
    parameter->assignIndexedMember("Properties",{VbaValue::string("Value")},VbaValue::longInteger(44));
    query->member("Execute",{});assert(affected->scalarValue().asNumber()==1);
    assert(sql.exec("SELECT value FROM props_rows WHERE id=2")&&sql.next()&&sql.value(0).toInt()==44);sql.finish();
    const auto vba=executeVbaProcedure(R"VBA(Function ViaProperties() As Long
Dim q As DAO.QueryDef
Dim p As DAO.Parameter
Set q=CurrentDb.QueryDefs("Property action")
Set p=q.Parameters("p")
p.Properties("Value")=55
q.Execute
ViaProperties=q.Properties("RecordsAffected")
End Function)VBA","ViaProperties",host);
    if(vba.status!=VbaExecutionStatus::Completed)std::cerr<<"DAO property VBA error "<<vba.errorNumber<<" line "<<vba.line<<": "<<vba.explanation<<'\n';
    assert(vba.status==VbaExecutionStatus::Completed&&vba.typedReturnValue->asNumber()==1);
    assert(sql.exec("SELECT value FROM props_rows WHERE id=2")&&sql.next()&&sql.value(0).toInt()==55);sql.finish();
    const auto captured=executeVbaProcedure(R"VBA(Function CaptureProperty() As Long
Dim q As DAO.QueryDef
Dim p As DAO.Parameter
Dim old As Variant
Dim capturedValues(0 To 0) As Variant
Set q=CurrentDb.QueryDefs("Property action")
Set p=q.Parameters("p")
p.Value=55
old=p.Properties("Value")
capturedValues(0)=p.Properties("Value")
p.Value=75
q.Parameters("p")=p.Properties("Value")
CaptureProperty=old+capturedValues(0)+p.Value
End Function)VBA","CaptureProperty",host);
    if(captured.status!=VbaExecutionStatus::Completed)std::cerr<<"DAO captured property error "<<captured.errorNumber<<" line "<<captured.line<<": "<<captured.explanation<<'\n';
    assert(captured.status==VbaExecutionStatus::Completed&&captured.typedReturnValue->asNumber()==185);
    query->assignIndexedMember("Properties",{VbaValue::string("SQL")},VbaValue::string("SELECT value FROM props_rows WHERE id=2"));
    assert(queryType->scalarValue().asNumber()==0&&sqlProperty->scalarValue().asText()=="SELECT value FROM props_rows WHERE id=2");
    error([&]{pValue->scalarValue();},3420);error([&]{pName->member("Name",{});},3420);
    auto cursor=query->member("OpenRecordset",{}).object;assert(cursor->item("value").asNumber()==55);cursor->member("Close",{});
    auto field=query->member("Fields",{VbaValue::string("value")}).object;
    auto fieldProps=field->member("Properties",{}).object;
    auto fieldName=get(field,"Name"),fieldTable=get(field,"SourceTable"),fieldSource=get(field,"SourceField");
    auto fieldType=get(field,"Type"),fieldSize=get(field,"Size"),fieldPosition=get(field,"OrdinalPosition");
    assert(fieldName->scalarValue().asText()=="value"&&fieldName->member("Type",{}).asNumber()==10);
    assert(fieldTable->scalarValue().asText()=="props_rows"&&fieldSource->scalarValue().asText()=="value");
    assert(fieldType->scalarValue().asNumber()==4&&fieldSize->scalarValue().asNumber()==4);
    assert(fieldPosition->scalarValue().asNumber()==0&&fieldPosition->member("Type",{}).asNumber()==3);
    assert(fieldSize->member("Type",{}).asNumber()==4&&field->member("Properties",{}).object==fieldProps);
    error([&]{fieldSize->assign("Value",VbaValue::longInteger(8));},383);
    error([&]{fieldProps->member("Count",{});},3251);
    error([&]{fieldProps->member("Item",{VbaValue::integer(0)});},3251);
    error([&]{get(field,"DefaultValue");},3251);
    auto derived=database->member("CreateQueryDef",{VbaValue::string("Property calculated"),VbaValue::string("SELECT id,CLng(value) AS converted,StrConv('abc',1) AS text_value FROM props_rows")}).object;
    auto converted=derived->member("Fields",{VbaValue::string("converted")}).object;
    assert(get(converted,"Type")->scalarValue().asNumber()==4&&get(converted,"Size")->scalarValue().asNumber()==4);
    error([&]{get(converted,"SourceField");},3251);
    auto textField=derived->member("Fields",{VbaValue::string("text_value")}).object;
    error([&]{get(textField,"Type");},3251);error([&]{get(textField,"Size");},3251);
    auto convertedType=get(converted,"Type");
    derived->assign("SQL",VbaValue::string("SELECT id FROM props_rows"));
    error([&]{convertedType->scalarValue();},3420);
    derived->member("Close",{});
    const auto fieldVba=executeVbaProcedure(R"VBA(Function FieldProperty() As Long
Dim q As DAO.QueryDef
Dim f As DAO.Field
Set q=CurrentDb.QueryDefs("Property action")
Set f=q.Fields("value")
FieldProperty=f.Properties("Size")
End Function)VBA","FieldProperty",host);
    assert(fieldVba.status==VbaExecutionStatus::Completed&&fieldVba.typedReturnValue->asNumber()==4);
    query->member("Close",{});error([&]{queryName->scalarValue();},3420);error([&]{queryProps->member("Refresh",{});},3420);
    error([&]{fieldSize->scalarValue();},3420);error([&]{fieldProps->member("Refresh",{});},3420);
    assert(sql.exec("SELECT COUNT(*),SUM(value) FROM props_rows")&&sql.next()&&sql.value(0).toInt()==2&&sql.value(1).toInt()==66);sql.finish();
}

void testOwnedQueryRename() {
    using namespace linaccess;auto db=QSqlDatabase::addDatabase("QSQLITE","owned-query-rename");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);assert(sql.exec("CREATE TABLE values_table(value INTEGER)"));assert(sql.exec("INSERT INTO values_table VALUES(7),(9)"));
    auto database=makeDaoDatabase(db);auto query=database->member("CreateQueryDef",{VbaValue::string("Original Name"),VbaValue::string("PARAMETERS p LONG; SELECT value FROM values_table WHERE value>=p")}).object;
    assert(sql.exec("SELECT definition FROM _la_objects WHERE kind='query' AND name='Original Name'") && sql.next());const auto originalDefinition=sql.value(0).toByteArray();sql.finish();
    auto catalog=database->member("QueryDefs",{}).object;auto other=catalog->member("Item",{VbaValue::string("Original Name")}).object;auto parameter=query->member("Parameters",{VbaValue::string("p")}).object;parameter->assign("Value",VbaValue::longInteger(8));
    const auto error=[](const std::function<void()>& operation,int expected) {int number=0;try {operation();}catch(const VbaRuntimeError& failure) {number=failure.number;}assert(number==expected);};
    error([&] {query->assign("Name",VbaValue{});},94);error([&] {query->assign("Name",VbaValue::string(" "));},5);error([&] {query->assign("Name",VbaValue::string("values_table"));},3012);
    auto engine=makeDaoEngine(db);engine->member("BeginTrans",{});error([&] {query->assign("Name",VbaValue::string("Blocked"));},3251);engine->member("Rollback",{});assert(query->member("Name",{}).asText()=="Original Name");
    assert(sql.exec("PRAGMA query_only=ON"));error([&] {query->assign("Name",VbaValue::string("Blocked"));},3027);assert(sql.exec("PRAGMA query_only=OFF"));sql.finish();
    assert(sql.exec("CREATE TABLE _la_datasheet_page_setup(kind TEXT NOT NULL,name TEXT NOT NULL,layout TEXT NOT NULL,PRIMARY KEY(kind,name))"));assert(sql.exec("INSERT INTO _la_datasheet_page_setup VALUES('query','original name','unchanged page bytes'),('query','page conflict','orphan')"));sql.finish();error([&] {query->assign("Name",VbaValue::string("Page Conflict"));},3251);assert(query->member("Name",{}).asText()=="Original Name" && other->member("Name",{}).asText()=="Original Name");assert(sql.exec("SELECT COUNT(*) FROM _la_objects WHERE name='Original Name'") && sql.next() && sql.value(0).toInt()==1);sql.finish();
    query->assign("Name",VbaValue::string("Renamed Ä"));assert(query->member("Name",{}).asText()=="Renamed Ä");assert(sql.exec("SELECT definition FROM _la_objects WHERE kind='query' AND name='Renamed Ä'") && sql.next() && sql.value(0).toByteArray()==originalDefinition);sql.finish();error([&] {(void)other->member("Name",{});},3420);error([&] {(void)catalog->member("Item",{VbaValue::string("Original Name")});},3265);
    assert(parameter->member("Value",{}).asNumber()==8);auto rows=query->member("OpenRecordset",{}).object;assert(rows->member("RecordCount",{}).asNumber()==1 && rows->item("value").asNumber()==9);rows->member("Close",{});
    auto current=catalog->member("Item",{VbaValue::string("Renamed Ä")}).object;current->assign("Name",VbaValue::string("RENAMED Ä"));assert(catalog->member("Item",{VbaValue::string("RENAMED Ä")}).object==current);error([&] {(void)query->member("Name",{});},3420);
    auto restored=database->member("CreateQueryDef",{VbaValue::string("Original Name"),VbaValue::string("SELECT 17 AS value")}).object;assert(catalog->member("Item",{VbaValue::string("Original Name")}).object->member("Name",{}).asText()=="Original Name");
    current->assign("SQL",VbaValue::string("SELECT 9 AS value"));auto all=database->member("OpenRecordset",{VbaValue::string("SELECT value FROM [RENAMED Ä]")}).object;assert(all->item("value").asNumber()==9);all->member("Close",{});
    current->assign("Name",VbaValue::string("Final Name"));assert(sql.exec("SELECT layout FROM _la_datasheet_page_setup WHERE kind='query' AND name='final name'") && sql.next() && sql.value(0).toString()=="unchanged page bytes");sql.finish();assert(!db.tables(QSql::Views).contains("RENAMED Ä",Qt::CaseInsensitive));assert(db.tables(QSql::Views).contains("Final Name",Qt::CaseInsensitive));
    assert(sql.exec("SELECT definition FROM _la_objects WHERE kind='query' AND name='Final Name'") && sql.next());assert(QJsonDocument::fromJson(sql.value(0).toByteArray()).object().value("sql").toString()=="SELECT 9 AS value");sql.finish();assert(sql.exec("SELECT COUNT(*) FROM values_table") && sql.next() && sql.value(0).toInt()==2);sql.finish();
    assert(sql.exec("ALTER TABLE _la_datasheet_page_setup ADD COLUMN unexpected TEXT"));error([&] {catalog->member("Delete",{VbaValue::string("Final Name")});},3251);assert(current->member("Name",{}).asText()=="Final Name");assert(sql.exec("ALTER TABLE _la_datasheet_page_setup DROP COLUMN unexpected"));sql.finish();
    catalog->member("Delete",{VbaValue::string("Final Name")});error([&] {(void)current->member("Name",{});},3420);assert(!db.tables(QSql::Views).contains("Final Name",Qt::CaseInsensitive));assert(sql.exec("SELECT COUNT(*) FROM _la_datasheet_page_setup WHERE kind='query' AND name='final name'") && sql.next() && sql.value(0).toInt()==0);sql.finish();
    auto replacement=database->member("CreateQueryDef",{VbaValue::string("Final Name"),VbaValue::string("SELECT 33 AS value")}).object;auto fresh=replacement->member("OpenRecordset",{}).object;assert(fresh->item("value").asNumber()==33);fresh->member("Close",{});
    assert(sql.exec("SELECT COUNT(*) FROM values_table") && sql.next() && sql.value(0).toInt()==2);sql.finish();
    assert(sql.exec("INSERT INTO _la_datasheet_page_setup VALUES('table','values_table','old table page')"));sql.finish();database->member("TableDefs",{}).object->member("Delete",{VbaValue::string("values_table")});assert(!db.tables().contains("values_table"));assert(sql.exec("SELECT COUNT(*) FROM _la_datasheet_page_setup WHERE kind='table' AND name='values_table'") && sql.next() && sql.value(0).toInt()==0);sql.finish();
}

void testNativeOptimisticRecordset() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("optimistic.linaccess");
    {
        auto db=QSqlDatabase::addDatabase("QSQLITE","dao-optimistic-primary");db.setDatabaseName(path);assert(db.open());
        auto other=QSqlDatabase::addDatabase("QSQLITE","dao-optimistic-secondary");other.setDatabaseName(path);assert(other.open());
        QSqlQuery sql(db),external(other);
        assert(sql.exec("CREATE TABLE conflict_rows(id INTEGER PRIMARY KEY,label TEXT COLLATE NOCASE,qty INTEGER,real_value REAL,nullable TEXT,payload BLOB,amount CURRENCY_TICKS)"));
        assert(sql.exec("INSERT INTO conflict_rows VALUES(1,'Alpha',1,0.5,NULL,X'',12345),(2,'Second',2,1.25,'',X'00FF',67890)"));sql.finish();
        auto database=makeDaoDatabase(db);
        const auto open=[&](const char* source){return database->member("OpenRecordset",{VbaValue::string(source),VbaValue::integer(2),VbaValue::integer(0),VbaValue::longInteger(3)}).object;};
        const auto error=[](const std::function<void()>& operation,int expected){int actual=0;try{operation();}catch(const VbaRuntimeError& e){actual=e.number;}assert(actual==expected);};
        auto rows=open("conflict_rows");assert(!rows->member("LockEdits",{}).truthy());
        rows->assign("LockEdits",VbaValue::logical(false));error([&]{rows->assign("LockEdits",VbaValue::logical(true));},3251);
        rows->member("Edit",{});rows->assignItem("qty",VbaValue::longInteger(9));
        assert(external.exec("UPDATE conflict_rows SET label='ALPHA' WHERE id=1"));external.finish();
        error([&]{rows->member("Update",{});},3197);
        assert(rows->member("EditMode",{}).asNumber()==1&&rows->item("qty").asNumber()==9&&rows->item("label").asText()=="Alpha");
        assert(sql.exec("SELECT label,qty FROM conflict_rows WHERE id=1")&&sql.next()&&sql.value(0).toString()=="ALPHA"&&sql.value(1).toInt()==1);sql.finish();
        rows->member("CancelUpdate",{});rows->member("Requery",{});
        rows->member("Edit",{});rows->assignItem("qty",VbaValue::longInteger(9));rows->member("Update",{});
        assert(rows->item("qty").asNumber()==9&&rows->item("label").asText()=="ALPHA");
        // NULL versus an empty String is a real change, even if the draft
        // modifies a different field.
        rows->member("Edit",{});rows->assignItem("qty",VbaValue::longInteger(10));
        assert(external.exec("UPDATE conflict_rows SET nullable='' WHERE id=1"));external.finish();
        error([&]{rows->member("Update",{});},3197);assert(rows->item("qty").asNumber()==10);
        rows->member("CancelUpdate",{});rows->member("Requery",{});
        auto peer=rows->member("Clone",{}).object;peer->member("MoveFirst",{});
        rows->member("Edit",{});rows->assignItem("qty",VbaValue::longInteger(11));
        peer->member("Edit",{});peer->assignItem("qty",VbaValue::longInteger(12));peer->member("Update",{});
        error([&]{rows->member("Update",{});},3197);assert(rows->item("qty").asNumber()==11&&rows->member("EditMode",{}).asNumber()==1);
        rows->member("CancelUpdate",{});assert(rows->item("qty").asNumber()==12);
        peer->member("Close",{});
        rows->member("Edit",{});assert(external.exec("UPDATE conflict_rows SET payload=X'AB00' WHERE id=1"));external.finish();
        error([&]{rows->member("Update",{});},3197);assert(rows->member("EditMode",{}).asNumber()==1);
        rows->member("CancelUpdate",{});
        error([&]{rows->member("Delete",{});},3197);
        assert(sql.exec("SELECT count(*),sum(qty) FROM conflict_rows")&&sql.next()&&sql.value(0).toInt()==2&&sql.value(1).toInt()==14);sql.finish();
        rows->member("Requery",{});rows->member("Delete",{});rows->member("Close",{});
        auto projected=open("SELECT label AS caption,qty FROM conflict_rows ORDER BY id");
        projected->member("Edit",{});projected->assignItem("caption",VbaValue::string("edited"));
        assert(external.exec("UPDATE conflict_rows SET qty=3 WHERE id=2"));external.finish();
        error([&]{projected->member("Update",{});},3197);
        projected->member("CancelUpdate",{});projected->member("Requery",{});
        projected->member("Edit",{});projected->assignItem("caption",VbaValue::string("edited"));
        // Unseen columns in a proven editable projection are not invented;
        // the native UPDATE only changes the explicit projected field.
        assert(external.exec("UPDATE conflict_rows SET payload=X'0102' WHERE id=2"));external.finish();
        projected->member("Update",{});projected->member("Close",{});
        assert(sql.exec("SELECT id,label,qty,payload FROM conflict_rows")&&sql.next()&&sql.value(0).toInt()==2&&sql.value(1).toString()=="edited"&&sql.value(2).toInt()==3&&sql.value(3).toByteArray()==QByteArray::fromHex("0102")&&!sql.next());sql.finish();
        Host host(db);const auto actual=executeVbaProcedure(R"VBA(Sub OptimisticUpdate()
Dim rows As DAO.Recordset
Set rows=CurrentDb.OpenRecordset("conflict_rows",dbOpenDynaset,LockEdit:=dbOptimistic)
If rows.LockEdits Then Err.Raise 5
rows.LockEdits=False
rows.Edit
rows!qty=4
rows.Update
If rows!qty<>4 Then Err.Raise 5
Dim lockingError As Long
On Error Resume Next
rows.LockEdits=True
lockingError=Err.Number
Err.Clear
On Error GoTo 0
If lockingError<>3251 Then Err.Raise 5
rows.Close
End Sub
)VBA","OptimisticUpdate",host);
        if(actual.status!=VbaExecutionStatus::Completed)std::cerr<<"Optimistic DAO VBA "<<actual.errorNumber<<" line "<<actual.line<<" "<<actual.explanation<<"\n";
        assert(actual.status==VbaExecutionStatus::Completed);
        assert(sql.exec("SELECT qty FROM conflict_rows")&&sql.next()&&sql.value(0).toInt()==4);sql.finish();
    }
    QSqlDatabase::removeDatabase("dao-optimistic-secondary");QSqlDatabase::removeDatabase("dao-optimistic-primary");
}
void testNativeMoveZeroRefresh() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("move-zero.linaccess");
    {
        auto db=QSqlDatabase::addDatabase("QSQLITE","dao-refresh-primary");db.setDatabaseName(path);assert(db.open());
        auto other=QSqlDatabase::addDatabase("QSQLITE","dao-refresh-secondary");other.setDatabaseName(path);assert(other.open());
        QSqlQuery sql(db),external(other);
        assert(sql.exec("CREATE TABLE refresh_rows(id INTEGER PRIMARY KEY,label TEXT COLLATE NOCASE,qty INTEGER4 NOT NULL,amount CURRENCY_TICKS,payload BLOB,note TEXT)"));
        assert(sql.exec("INSERT INTO refresh_rows VALUES(1,'Alpha',10,12345,X'',NULL),(2,'Bravo',20,67890,X'01','text')"));
        sql.finish();
        auto database=makeDaoDatabase(db);
        const auto open=[&](int type){return database->member("OpenRecordset",{VbaValue::string("refresh_rows"),VbaValue::integer(type)}).object;};
        const auto error=[](const std::function<void()>& operation,int expected){int actual=0;try{operation();}catch(const VbaRuntimeError& e){actual=e.number;}assert(actual==expected);};
        const auto zero=VbaValue::longInteger(0);
        auto rows=open(2),snapshot=open(4);const auto bookmark=rows->member("Bookmark",{});
        auto clone=rows->member("Clone",{}).object;clone->member("MoveFirst",{});clone->member("Edit",{});clone->assignItem("qty",VbaValue::longInteger(999));
        assert(external.exec("UPDATE refresh_rows SET label='ALPHA',qty=11,amount=9223372036854775807,payload=X'00FF',note='' WHERE id=1"));
        assert(external.exec("UPDATE refresh_rows SET qty=22 WHERE id=2"));assert(external.exec("INSERT INTO refresh_rows VALUES(3,'Charlie',30,3,X'',NULL)"));external.finish();
        rows->member("Move",{zero});
        assert(rows->item("id").asNumber()==1&&rows->item("label").asText()=="ALPHA"&&rows->item("qty").asNumber()==11);
        assert(rows->item("amount").currencyUnits==std::numeric_limits<qint64>::max()&&rows->item("payload").bytes==std::vector<unsigned char>({0,255}));
        assert(rows->item("note").kind==VbaValue::Kind::Text&&rows->item("note").asText().empty());
        assert(rows->member("Bookmark",{}).bytes==bookmark.bytes&&rows->member("RecordCount",{}).asNumber()==1);
        assert(clone->item("qty").asNumber()==999&&clone->member("EditMode",{}).asNumber()==1);
        error([&]{clone->member("Update",{});},3197);clone->member("CancelUpdate",{});assert(clone->item("qty").asNumber()==11);
        rows->member("Edit",{});rows->assignItem("qty",VbaValue::longInteger(77));
        assert(external.exec("UPDATE refresh_rows SET qty=12 WHERE id=1"));external.finish();rows->member("Move",{zero});
        assert(rows->member("EditMode",{}).asNumber()==0&&rows->item("qty").asNumber()==12&&clone->item("qty").asNumber()==12);
        snapshot->member("Move",{zero});assert(snapshot->item("qty").asNumber()==10);snapshot->member("Close",{});
        rows->member("MoveLast",{});assert(rows->member("RecordCount",{}).asNumber()==2&&rows->item("id").asNumber()==2&&rows->item("qty").asNumber()==20);
        rows->member("Move",{zero,VbaValue::missing()});assert(rows->item("qty").asNumber()==22);
        rows->member("Edit",{});rows->assignItem("qty",VbaValue::longInteger(88));
        assert(external.exec("UPDATE refresh_rows SET qty=13 WHERE id=1"));external.finish();
        rows->member("Move",{zero,bookmark});
        assert(rows->item("qty").asNumber()==13&&rows->member("EditMode",{}).asNumber()==0&&rows->member("Bookmark",{}).bytes==bookmark.bytes);
        assert(clone->item("qty").asNumber()==13);clone->member("Close",{});rows->member("Close",{});
        // A selected index uses actual DAO-owned metadata rather than
        // inventing an Access index identity from an arbitrary SQLite index.
        auto definition=database->member("CreateTableDef",{VbaValue::string("refresh_indexed")}).object;
        for(const auto* name:{"id","qty","label"}) {
            const bool label=QString(name)=="label";
            auto field=definition->member("CreateField",{VbaValue::string(name),VbaValue::integer(label?10:4),VbaValue::longInteger(label?32:0)}).object;
            field->assign("Required",VbaValue::logical(true));definition->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
        }
        const auto addIndex=[&](const char* name,const char* key,bool primary){
            auto index=definition->member("CreateIndex",{VbaValue::string(name)}).object;
            if(primary)index->assign("Primary",VbaValue::logical(true));
            auto field=index->member("CreateField",{VbaValue::string(key)}).object;
            index->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
            definition->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});
        };
        addIndex("PrimaryKey","id",true);addIndex("ByQty","qty",false);
        database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(definition)});
        database->member("Execute",{VbaValue::string("INSERT INTO refresh_indexed VALUES(1,13,'Alpha'),(2,22,'Bravo')")});
        auto table=database->member("OpenRecordset",{VbaValue::string("refresh_indexed"),VbaValue::integer(1)}).object;
        table->assign("Index",VbaValue::string("ByQty"));table->member("MoveFirst",{});
        assert(table->item("id").asNumber()==1);
        installJetSqlFunctions(other);
        assert(external.exec("UPDATE refresh_indexed SET label='Alpha updated' WHERE id=1"));external.finish();table->member("Move",{zero});assert(table->item("label").asText()=="Alpha updated");
        table->member("Edit",{});table->assignItem("qty",VbaValue::longInteger(15));
        assert(external.exec("UPDATE refresh_indexed SET qty=14 WHERE id=1"));external.finish();
        error([&]{table->member("Move",{zero});},3197);assert(table->member("EditMode",{}).asNumber()==1&&table->item("qty").asNumber()==15);
        table->member("CancelUpdate",{});table->member("Close",{});
        auto deleted=open(2);deleted->member("MoveNext",{});assert(deleted->item("id").asNumber()==2);
        deleted->member("Edit",{});deleted->assignItem("qty",VbaValue::longInteger(99));
        assert(external.exec("DELETE FROM refresh_rows WHERE id=2"));external.finish();
        error([&]{deleted->member("Move",{zero});},3197);assert(deleted->member("EditMode",{}).asNumber()==1&&deleted->item("qty").asNumber()==99);
        deleted->member("CancelUpdate",{});deleted->member("Requery",{});deleted->member("MoveLast",{});assert(deleted->member("RecordCount",{}).asNumber()==2);deleted->member("Close",{});
        Host host(db);const auto actual=executeVbaProcedure(R"VBA(Sub RefreshCurrent()
Dim r As DAO.Recordset
Set r=CurrentDb.OpenRecordset("refresh_rows",dbOpenDynaset)
If r!qty<>13 Then Err.Raise 5
CurrentDb.Execute "UPDATE refresh_rows SET qty=16 WHERE id=1"
Dim bm As Variant
bm=r.Bookmark
r.MoveNext
r.Move Rows:=0, StartBookmark:=bm
If r!qty<>16 Then Err.Raise 5
r.Move Rows:=0
If r!qty<>16 Then Err.Raise 5
r.Close
End Sub
)VBA","RefreshCurrent",host);
        if(actual.status!=VbaExecutionStatus::Completed)std::cerr<<"Move 0 VBA error="<<actual.errorNumber<<" line="<<actual.line<<"\n";
        assert(actual.status==VbaExecutionStatus::Completed);
        assert(sql.exec("SELECT count(*),sum(qty) FROM refresh_rows")&&sql.next()&&sql.value(0).toInt()==2&&sql.value(1).toInt()==46);sql.finish();
    }
    QSqlDatabase::removeDatabase("dao-refresh-secondary");QSqlDatabase::removeDatabase("dao-refresh-primary");
}
void testNativeRecordsetPopulation() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-population");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE population_rows(id INTEGER PRIMARY KEY,label TEXT)"));
    assert(sql.exec("INSERT INTO population_rows VALUES(1,'one'),(2,'two'),(3,'three'),(4,'four'),(5,'five')"));sql.finish();
    auto database=makeDaoDatabase(db);
    const auto open=[&](const char* source,int mode){return database->member("OpenRecordset",{VbaValue::string(source),VbaValue::integer(static_cast<std::int16_t>(mode))}).object;};
    const auto count=[](const auto& rows){const auto v=rows->member("RecordCount",{});assert(v.numericType==VbaValue::NumericType::Long);return v.asNumber();};
    auto table=open("population_rows",1);assert(count(table)==5);
    auto empty=open("SELECT id FROM population_rows WHERE id<0",4);assert(count(empty)==0&&empty->member("BOF",{}).truthy()&&empty->member("EOF",{}).truthy());
    auto snapshot=open("SELECT id,label FROM population_rows ORDER BY id",4);
    auto independent=open("SELECT id,label FROM population_rows ORDER BY id",4);
    assert(count(snapshot)==1&&snapshot->item("id").asNumber()==1&&count(independent)==1);
    auto peer=snapshot->member("Clone",{}).object;peer->member("MoveFirst",{});
    const auto first=peer->member("Bookmark",{});
    snapshot->member("MoveNext",{});assert(count(snapshot)==2&&count(peer)==2&&peer->item("id").asNumber()==1&&count(independent)==1);
    auto result=snapshot->member("GetRows",{VbaValue::integer(2)});assert(result.kind==VbaValue::Kind::Array&&snapshot->item("id").asNumber()==4&&count(snapshot)==4);
    snapshot->member("MovePrevious",{});assert(count(snapshot)==4&&snapshot->item("id").asNumber()==3);
    peer->member("MoveLast",{});assert(count(snapshot)==5&&count(peer)==5&&snapshot->item("id").asNumber()==3);
    peer->assign("Bookmark",first);assert(peer->item("id").asNumber()==1&&count(peer)==5);
    assert(sql.exec("INSERT INTO population_rows VALUES(6,'six')"));sql.finish();
    assert(count(snapshot)==5&&count(independent)==1);snapshot->member("Requery",{});
    assert(count(snapshot)==1&&count(peer)==1&&snapshot->item("id").asNumber()==1);
    snapshot->member("FindLast",{VbaValue::string("id=1")});assert(count(snapshot)==6&&snapshot->item("id").asNumber()==1);
    snapshot->member("Requery",{});snapshot->member("FindFirst",{VbaValue::string("id=99")});
    assert(snapshot->member("NoMatch",{}).truthy()&&snapshot->member("EOF",{}).truthy()&&count(snapshot)==6);
    auto dynaset=open("population_rows",2);assert(count(dynaset)==1);
    dynaset->member("MoveNext",{});auto dynPeer=dynaset->member("Clone",{}).object;dynPeer->assign("Bookmark",dynaset->member("Bookmark",{}));
    assert(count(dynaset)==2&&count(dynPeer)==2);
    dynaset->member("AddNew",{});dynaset->assignItem("id",VbaValue::longInteger(7));dynaset->assignItem("label",VbaValue::string("seven"));
    assert(count(dynaset)==2);dynaset->member("Update",{});
    assert(count(dynaset)==3&&count(dynPeer)==3&&dynaset->item("id").asNumber()==2);
    dynPeer->member("Delete",{});assert(count(dynaset)==2&&count(dynPeer)==2);
    dynaset->member("MoveLast",{});assert(count(dynaset)==6&&dynaset->item("id").asNumber()==7);
    dynaset->member("Requery",{});assert(count(dynaset)==1&&count(dynPeer)==1);
    int number=0;try{dynaset->assign("RecordCount",VbaValue::longInteger(7));}catch(const VbaRuntimeError& error){number=error.number;}assert(number==383&&count(dynaset)==1);
    assert(sql.exec("SELECT count(*) FROM population_rows")&&sql.next()&&sql.value(0).toInt()==6);sql.finish();
    Host host(db);
    const auto actual=executeVbaProcedure(R"VBA(Sub ReadPopulation()
Dim rows As DAO.Recordset
Set rows=CurrentDb.OpenRecordset("SELECT id FROM population_rows ORDER BY id", dbOpenSnapshot)
If rows.RecordCount<>1 Or VarType(rows.RecordCount)<>vbLong Then Err.Raise 5
rows.MoveNext
If rows.RecordCount<>2 Then Err.Raise 5
rows.MoveLast
If rows.RecordCount<>6 Then Err.Raise 5
rows.MoveFirst
If rows.RecordCount<>6 Or rows!id<>1 Then Err.Raise 5
rows.Requery
If rows.RecordCount<>1 Then Err.Raise 5
rows.Close
End Sub
)VBA","ReadPopulation",host);
    if(actual.status!=VbaExecutionStatus::Completed)std::cerr<<"DAO population VBA error "<<actual.errorNumber<<" line "<<actual.line<<"\n";
    assert(actual.status==VbaExecutionStatus::Completed);
}
void testForwardOnlyDao() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-forward-only");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE forward_values(id INTEGER PRIMARY KEY, label TEXT, amount CURRENCY_TICKS)"));
    assert(sql.exec("INSERT INTO forward_values VALUES(1,'first',9223372036854775806),(2,NULL,-1),(3,'third',25000),(4,'fourth',0)"));sql.finish();
    Host host(db);
    const auto result=executeVbaProcedure(R"VBA(Sub ReadForward()
Dim rows As DAO.Recordset
Dim def As DAO.QueryDef
Dim params As DAO.Parameters
Dim batch As Variant
Set rows=CurrentDb.OpenRecordset("SELECT id,label,amount FROM forward_values ORDER BY id",dbOpenForwardOnly)
Me!ForwardInitial=CStr(rows.Type) & ":" & CStr(rows.RecordCount) & ":" & CStr(rows.BOF) & ":" & CStr(rows.EOF)
Me!ForwardCapabilities=CStr(rows.Updatable) & ":" & CStr(rows.Bookmarkable) & ":" & CStr(rows.Restartable)
Me!ForwardMoney=CStr(rows!amount)
rows.MoveNext
Me!ForwardSecond=CStr(rows!id) & ":" & CStr(rows.RecordCount) & ":" & CStr(IsNull(rows!label))
batch=rows.GetRows(1)
Me!ForwardBatch=CStr(batch(0,0)) & ":" & CStr(batch(2,0)) & ":" & CStr(rows!id) & ":" & CStr(rows.RecordCount)
rows.Move 2
Me!ForwardEnd=CStr(rows.EOF) & ":" & CStr(rows.RecordCount)
rows.Close
Set def=CurrentDb.CreateQueryDef("", "PARAMETERS p LONG; SELECT id FROM forward_values WHERE id>=p ORDER BY id")
def.Parameters("p")=1
Set params=def.Parameters
params.Item("p")=2
params(0)=3
Me!ForwardParamDefault=CStr(def.Parameters("p").Value)
Set rows=def.OpenRecordset(dbOpenForwardOnly)
Me!ForwardParameter=CStr(rows!id) & ":" & CStr(rows.RecordCount)
rows.MoveNext
Me!ForwardLast=CStr(rows!id) & ":" & CStr(rows.RecordCount)
rows.Close
End Sub
)VBA","ReadForward",host);
    if(result.status!=VbaExecutionStatus::Completed)std::cerr<<"Forward-only runtime error="<<result.errorNumber<<" line="<<result.line<<"\n";
    assert(result.status==VbaExecutionStatus::Completed);
    assert(host.fields["ForwardInitial"]=="8:1:False:False");
    assert(host.fields["ForwardCapabilities"]=="False:False:False");
    assert(host.fields["ForwardMoney"]=="922337203685477.5806");
    assert(host.fields["ForwardSecond"]=="2:2:True");
    assert(host.fields["ForwardBatch"]=="2:-0.0001:3:3");
    assert(host.fields["ForwardEnd"]=="True:4");
    assert(host.fields["ForwardParamDefault"]=="3"&&host.fields["ForwardParameter"]=="3:1"&&host.fields["ForwardLast"]=="4:2");

    const auto expect=[](int code,const std::function<void()>& action){int actual=0;try{action();}catch(const VbaRuntimeError& error){actual=error.number;}assert(actual==code);};
    auto database=makeDaoDatabase(db);
    auto table=database->member("TableDefs",{VbaValue::string("forward_values")}).object;
    auto rows=table->member("OpenRecordset",{VbaValue::longInteger(8)}).object;
    assert(rows->member("Type",{}).asNumber()==8&&rows->member("RecordCount",{}).asNumber()==1);
    const auto first=rows->item("id").asNumber();
    for(const auto* method:{"MoveFirst","MoveLast","MovePrevious","Bookmark","AbsolutePosition","PercentPosition","Clone","Requery","CopyQueryDef"})
        expect(3251,[&]{rows->member(method,{});});
    expect(3251,[&]{rows->member("FindNext",{VbaValue::string("id=3")});});
    expect(3251,[&]{rows->member("Move",{VbaValue::longInteger(0)});});
    expect(3251,[&]{rows->member("Move",{VbaValue::longInteger(-1)});});
    expect(3251,[&]{rows->assign("AbsolutePosition",VbaValue::longInteger(2));});
    expect(3251,[&]{rows->assign("Bookmark",VbaValue::byteArray({1,2}));});
    for(const auto* method:{"Edit","AddNew","Update","Delete","CancelUpdate"})expect(3027,[&]{rows->member(method,{});});
    expect(3027,[&]{rows->assignItem("id",VbaValue::longInteger(77));});
    assert(rows->item("id").asNumber()==first&&rows->member("RecordCount",{}).asNumber()==1);
    // Materialized native cursor remains independent of subsequent INSERTs.
    assert(sql.exec("INSERT INTO forward_values VALUES(5,'later',1)"));sql.finish();
    rows->member("Move",{VbaValue::longInteger(99)});
    assert(rows->member("EOF",{}).truthy() && rows->member("RecordCount",{}).asNumber()==4);
    expect(3021,[&]{rows->member("MoveNext",{});});rows->member("Close",{});
    auto empty=database->member("OpenRecordset",{VbaValue::string("SELECT id FROM forward_values WHERE id=99"),VbaValue::longInteger(8)}).object;
    assert(empty->member("BOF",{}).truthy()&&empty->member("EOF",{}).truthy()&&empty->member("RecordCount",{}).asNumber()==0);
    expect(3021,[&]{empty->member("MoveNext",{});});empty->member("Close",{});
    const auto readOnlyResult=executeVbaProcedure(R"VBA(Sub ReadOptions()
Dim rows As DAO.Recordset
Dim copy As DAO.Recordset
Dim def As DAO.QueryDef
Dim tbl As DAO.TableDef
Set rows=CurrentDb.OpenRecordset(Name:="forward_values",Options:=dbReadOnly)
Me!ReadOnlyTable=CStr(rows.Type) & ":" & CStr(rows.Updatable) & ":" & CStr(rows.Fields("id").DataUpdatable)
Set copy=rows.Clone
copy.MoveFirst
Me!ReadOnlyClone=CStr(copy.Updatable) & ":" & CStr(copy!id)
On Error Resume Next
copy.Edit
Me!ReadOnlyEditError=CStr(Err.Number)
Err.Clear
rows.Delete
Me!ReadOnlyDeleteError=CStr(Err.Number)
On Error GoTo 0
copy.Close
rows.Close
Set tbl=CurrentDb.TableDefs("forward_values")
Set rows=tbl.OpenRecordset(Type:=dbOpenTable,LockEdit:=dbReadOnly)
Me!ReadOnlyLock=CStr(rows.Type) & ":" & CStr(rows.Updatable)
rows.Close
Set def=CurrentDb.CreateQueryDef("", "SELECT id,label FROM forward_values ORDER BY id")
Set rows=def.OpenRecordset(Type:=dbOpenDynaset,Options:=dbReadOnly)
rows.MoveLast
Me!ReadOnlyQuery=CStr(rows.Type) & ":" & CStr(rows.Updatable) & ":" & CStr(rows!id)
rows.Close
End Sub
)VBA","ReadOptions",host);
    if(readOnlyResult.status!=VbaExecutionStatus::Completed)std::cerr<<"Read-only options runtime error="<<readOnlyResult.errorNumber<<" line="<<readOnlyResult.line<<" "<<readOnlyResult.explanation<<"\n";
    assert(readOnlyResult.status==VbaExecutionStatus::Completed);
    assert(host.fields["ReadOnlyTable"]=="1:False:False"&&host.fields["ReadOnlyClone"]=="False:1");
    assert(host.fields["ReadOnlyEditError"]=="3027"&&host.fields["ReadOnlyDeleteError"]=="3027");
    assert(host.fields["ReadOnlyLock"]=="1:False"&&host.fields["ReadOnlyQuery"]=="2:False:5");
    expect(3251,[&]{database->member("OpenRecordset",{VbaValue::string("forward_values"),VbaValue::integer(2),VbaValue::integer(1)});});
    expect(3251,[&]{database->member("OpenRecordset",{VbaValue::string("forward_values"),VbaValue::integer(2),VbaValue::integer(4),VbaValue::integer(4)});});
    expect(3251,[&]{table->member("OpenRecordset",{VbaValue::integer(1),VbaValue::integer(0),VbaValue::integer(2)});});
    auto ordinary=database->member("OpenRecordset",{VbaValue::string("forward_values"),VbaValue::integer(2),VbaValue::integer(0)}).object;
    assert(ordinary->member("Updatable",{}).truthy());ordinary->member("Close",{});
    assert(sql.exec("SELECT count(*),sum(id) FROM forward_values")&&sql.next()&&sql.value(0).toInt()==5&&sql.value(1).toInt()==15);sql.finish();
}

void testNativeRecordsetsCollection() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-recordset-catalog");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE catalogue_rows(id INTEGER PRIMARY KEY, label TEXT)"));
    assert(sql.exec("INSERT INTO catalogue_rows VALUES(1,'first'),(2,'second')"));sql.finish();
    Host host(db);
    const auto result=executeVbaProcedure(R"VBA(Sub ReadCatalogue()
Dim database As DAO.Database
Dim items As DAO.Recordsets
Dim rows As DAO.Recordset
Dim copy As DAO.Recordset
Dim same As DAO.Recordset
Dim query As DAO.QueryDef
Dim found As DAO.Recordset
Dim names As String
Set database=CurrentDb
Set items=database.Recordsets
Me!CatalogueInitial=CStr(items.Count)
Set rows=database.OpenRecordset("catalogue_rows")
Set same=database.Recordsets(0)
Me!CatalogueIdentity=CStr(same Is rows)
Set same=items.Item("CATALOGUE_ROWS")
Me!CatalogueNamed=CStr(same Is rows)
Set copy=rows.Clone
copy.MoveLast
Me!CatalogueClone=CStr(items.Count) & ":" & CStr(copy!id) & ":" & CStr(rows!id)
On Error Resume Next
Set same=items.Item("catalogue_rows")
Me!CatalogueDuplicate=CStr(Err.Number)
On Error GoTo 0
Set query=database.CreateQueryDef("", "SELECT id FROM catalogue_rows ORDER BY id")
Set found=query.OpenRecordset(dbOpenForwardOnly)
For Each same In items
    names=names & CStr(same.Type) & ","
Next
Me!CatalogueEnumerated=names
rows.Close
Me!CatalogueAfterClose=CStr(items.Count)
Set same=items(0)
Me!CatalogueSurvivor=CStr(same Is copy)
copy.Close
found.Close
Me!CatalogueEmpty=CStr(items.Count)
End Sub
)VBA","ReadCatalogue",host);
    if(result.status!=VbaExecutionStatus::Completed)std::cerr<<"Recordsets collection runtime error="<<result.errorNumber<<" line="<<result.line<<" "<<result.explanation<<"\n";
    assert(result.status==VbaExecutionStatus::Completed);
    assert(host.fields["CatalogueInitial"]=="0"&&host.fields["CatalogueIdentity"]=="True"&&host.fields["CatalogueNamed"]=="True");
    assert(host.fields["CatalogueClone"]=="2:2:1"&&host.fields["CatalogueDuplicate"]=="3251");
    assert(host.fields["CatalogueEnumerated"]=="1,1,8,"&&host.fields["CatalogueAfterClose"]=="2"&&host.fields["CatalogueSurvivor"]=="True"&&host.fields["CatalogueEmpty"]=="0");

    auto database=makeDaoDatabase(db),catalog=database->member("Recordsets",{}).object;
    assert(catalog->member("Count",{}).asNumber()==0);
    auto table=database->member("TableDefs",{VbaValue::string("catalogue_rows")}).object;
    auto rows=table->member("OpenRecordset",{}).object;
    assert(catalog->member("Count",{}).asNumber()==1&&catalog->member("Item",{VbaValue::integer(0)}).object==rows);
    // The existing native project connection shares one live catalogue;
    // a separate physical connection, and internal frozen form rows, do not.
    auto otherDatabase=makeDaoDatabase(db);
    assert(otherDatabase->member("Recordsets",{VbaValue::string("catalogue_rows")}).object==rows);
    auto frozen=makeDaoSnapshot(db,{"x"},{{"x","INTEGER4"}},{QVariantList{1}},{QVariant(1)});
    assert(catalog->member("Count",{}).asNumber()==1);
    auto other=QSqlDatabase::addDatabase("QSQLITE","dao-catalogue-independent");other.setDatabaseName(":memory:");assert(other.open());
    auto independent=makeDaoDatabase(other)->member("Recordsets",{}).object;
    assert(independent->member("Count",{}).asNumber()==0);
    rows.reset();
    assert(catalog->member("Count",{}).asNumber()==0);
    int number=0;try{catalog->member("Item",{VbaValue::integer(0)});}catch(const VbaRuntimeError& error){number=error.number;}assert(number==3265);
    other.close();number=0;try{independent->member("Count",{});}catch(const VbaRuntimeError& error){number=error.number;}assert(number==3420);
    assert(sql.exec("SELECT count(*) FROM catalogue_rows")&&sql.next()&&sql.value(0).toInt()==2);sql.finish();
}

void testDaoGetRows() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-getrows"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE batch_records(id INTEGER PRIMARY KEY,label TEXT,price CURRENCY_REAL,stamp DATETIME,enabled BOOLEAN,raw BLOB)"));
    assert(sql.exec("INSERT INTO batch_records VALUES(1,'first',0.1001,'2024-02-29 12:34:56',-1,X'00FF42'),(2,NULL,-0.0001,NULL,0,X''),(3,'last',NULL,NULL,NULL,NULL)"));
    Host host(db);
    const auto result=linaccess::executeVbaProcedure(R"VBA(Option Base 1
Sub ReadBatches()
Dim rows As DAO.Recordset
Dim batch As Variant
Set rows=CurrentDb.OpenRecordset("batch_records",4)
batch=rows.GetRows(NumRows:=2)
Me!BatchBounds=CStr(LBound(batch,1)) & ":" & CStr(UBound(batch,1)) & ":" & CStr(LBound(batch,2)) & ":" & CStr(UBound(batch,2))
Me!BatchTypes=CStr(VarType(batch(2,0))) & ":" & CStr(VarType(batch(3,0))) & ":" & CStr(VarType(batch(4,0))) & ":" & CStr(VarType(batch(5,0)))
Me!BatchMoney=CStr(batch(2,0)) & ":" & CStr(batch(2,1))
Me!BatchNull=CStr(IsNull(batch(1,1)))
Me!BatchBinary=CStr(batch(5,0)(0)) & ":" & CStr(batch(5,0)(1)) & ":" & CStr(batch(5,0)(2))
Me!BatchEmptyBinary=CStr(UBound(batch(5,1)))
Me!BatchPosition=CStr(rows.AbsolutePosition) & ":" & CStr(rows.EOF)
batch(0,0)=77
batch=rows.GetRows(99)
Me!BatchTail=CStr(UBound(batch,2)) & ":" & CStr(batch(0,0)) & ":" & CStr(rows.EOF)
On Error Resume Next
batch=rows.GetRows(1)
Me!BatchEofError=CStr(Err.Number)
Err.Clear
rows.MoveFirst
batch=rows.GetRows(0)
Me!BatchZeroError=CStr(Err.Number)
Err.Clear
batch=rows.GetRows(Null)
Me!BatchNullError=CStr(Err.Number)
Err.Clear
batch=rows.GetRows()
Me!BatchOmittedError=CStr(Err.Number)
Me!BatchErrorPosition=CStr(rows.AbsolutePosition)
rows.Close
Err.Clear
batch=rows.GetRows(1)
Me!BatchClosedError=CStr(Err.Number)
End Sub
)VBA","ReadBatches",host);
    if(result.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Synthetic GetRows runtime error="<<result.errorNumber<<" line="<<result.line<<"\n";
    assert(result.status==linaccess::VbaExecutionStatus::Completed);
    assert(host.fields["BatchBounds"]=="0:5:0:1" && host.fields["BatchTypes"]=="6:7:11:8209");
    assert(host.fields["BatchMoney"]=="0.1001:-0.0001" && host.fields["BatchNull"]=="True");
    assert(host.fields["BatchBinary"]=="0:255:66" && host.fields["BatchEmptyBinary"]=="-1");
    assert(host.fields["BatchPosition"]=="2:False" && host.fields["BatchTail"]=="0:3:True");
    assert(host.fields["BatchEofError"]=="3021" && host.fields["BatchZeroError"]=="3251" && host.fields["BatchNullError"]=="94" && host.fields["BatchOmittedError"]=="3251" && host.fields["BatchClosedError"]=="3420" && host.fields["BatchErrorPosition"]=="0");
    assert(sql.exec("SELECT count(*),sum(id) FROM batch_records") && sql.next() && sql.value(0).toInt()==3 && sql.value(1).toInt()==6); sql.finish();
    const auto references=linaccess::executeVbaProcedure(R"VBA(Sub ObjectArrays()
Dim refs As Variant
Dim saved As Variant
Dim database As DAO.Database
Dim rows As DAO.Recordset
ReDim refs(0 To 1,0 To 1)
Set refs(0,0)=CurrentDb
Set refs(1,0)=Nothing
saved=refs
Set refs(0,0)=Nothing
Set database=saved(0,0)
database.Execute "CREATE TABLE object_array_values(value INTEGER)"
database.Execute "INSERT INTO object_array_values VALUES(7)"
Set refs(0,1)=database
Me!ObjectArrayIdentity=CStr(refs(0,1) Is saved(0,0))
Set rows=database.OpenRecordset("object_array_values",4)
Set refs(1,1)=rows
refs(1,1).MoveNext
Me!ObjectArrayEof=CStr(refs(1,1).EOF)
refs(1,1).Close
On Error Resume Next
Set refs(0,1)=42
Me!ObjectArrayScalarError=CStr(Err.Number)
Err.Clear
Set refs(2,0)=database
Me!ObjectArrayIndexError=CStr(Err.Number)
On Error GoTo 0
Me!ObjectArrayNothing=CStr(refs(0,0) Is Nothing) & ":" & CStr(refs(1,0) Is Nothing)
Erase refs
Me!ObjectArrayErased=TypeName(refs)
ReDim refs(0 To 1) As Object
Me!ObjectTyped=TypeName(refs) & ":" & CStr(VarType(refs)) & ":" & CStr(refs(0) Is Nothing)
Set refs(0)=database
ReDim Preserve refs(0 To 2) As Object
Me!ObjectTypedPreserved=CStr(refs(0) Is saved(0,0)) & ":" & CStr(refs(2) Is Nothing)
On Error Resume Next
refs(0)=7
Me!ObjectTypedValueError=CStr(Err.Number)
On Error GoTo 0
Erase refs
Set database=saved(0,0)
database.Execute "UPDATE object_array_values SET value=9"
End Sub
)VBA","ObjectArrays",host);
    if(references.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Synthetic object array error="<<references.errorNumber<<" line="<<references.line<<"\n";
    assert(references.status==linaccess::VbaExecutionStatus::Completed);
    assert(host.fields["ObjectArrayIdentity"]=="True" && host.fields["ObjectArrayEof"]=="True" && host.fields["ObjectArrayNothing"]=="True:True");
    assert(host.fields["ObjectArrayScalarError"]=="13" && host.fields["ObjectArrayIndexError"]=="9" && host.fields["ObjectArrayErased"]=="Empty");
    assert(host.fields["ObjectTyped"]=="Object():8201:True" && host.fields["ObjectTypedPreserved"]=="True:True" && host.fields["ObjectTypedValueError"]=="3251");
    assert(sql.exec("SELECT value FROM object_array_values") && sql.next() && sql.value(0).toInt()==9); sql.finish();
    const auto binaryFields=linaccess::executeVbaProcedure(R"VBA(Sub BinaryFields()
Dim rows As DAO.Recordset, held As DAO.Field, payload() As Byte, emptyBytes() As Byte
Dim prefix() As Byte, middle() As Byte, suffix() As Byte
Set rows=CurrentDb.OpenRecordset("batch_records")
Set held=rows.Fields("raw")
If held.Type<>11 Then Err.Raise 5
If held.FieldSize<>3 Or VarType(held.FieldSize)<>3 Then Err.Raise 5
payload=held.GetChunk(Bytes:=1,Offset:=1)
If VarType(payload)<>8209 Or UBound(payload)<>0 Or payload(0)<>255 Then Err.Raise 5
payload(0)=8
payload=held.GetChunk(0,99)
If UBound(payload)<>2 Or payload(0)<>0 Or payload(1)<>255 Or payload(2)<>66 Then Err.Raise 5
payload=held.GetChunk(2,99)
If UBound(payload)<>0 Or payload(0)<>66 Then Err.Raise 5
On Error Resume Next
held.FieldSize=1
Me!BinarySizeWriteError=CStr(Err.Number)
Err.Clear
payload=held.GetChunk(3,1)
Me!BinaryChunkBoundary=CStr(Err.Number)
Err.Clear
payload=held.GetChunk(Null,1)
Me!BinaryChunkNullOffset=CStr(Err.Number)
Err.Clear
payload=held.GetChunk(0)
Me!BinaryChunkArity=CStr(Err.Number)
On Error GoTo 0
payload=held.Value
If VarType(payload)<>8209 Or UBound(payload)<>2 Then Err.Raise 5
If payload(0)<>0 Or payload(1)<>255 Or payload(2)<>66 Then Err.Raise 5
prefix=held.GetChunk(0,1)
middle=held.GetChunk(1,1)
suffix=held.GetChunk(2,1)
middle(0)=7
rows.Edit
held.AppendChunk Val:=prefix
payload=held.Value
If UBound(payload)<>0 Or payload(0)<>0 Then Err.Raise 5
held.AppendChunk middle
held.AppendChunk suffix
payload=held.Value
If UBound(payload)<>2 Or payload(1)<>7 Then Err.Raise 5
On Error Resume Next
held.Value=payload
Me!BinaryMixedChunkError=CStr(Err.Number)
On Error GoTo 0
rows.Update
rows.Edit
held.Value=payload
On Error Resume Next
held.AppendChunk prefix
Me!BinaryMixedValueError=CStr(Err.Number)
On Error GoTo 0
rows.Update
rows.Edit
held.AppendChunk suffix
payload=held.Value
If UBound(payload)<>0 Or payload(0)<>66 Then Err.Raise 5
rows.CancelUpdate
payload=held.Value
If UBound(payload)<>2 Or payload(1)<>7 Then Err.Raise 5
rows.MoveNext
emptyBytes=held.Value
If held.FieldSize<>0 Then Err.Raise 5
If UBound(emptyBytes)<>-1 Then Err.Raise 5
rows.Edit
held.AppendChunk emptyBytes
rows.Update
rows.MoveNext
If Not IsNull(held.Value) Then Err.Raise 5
rows.Edit
held.AppendChunk payload
rows.CancelUpdate
If Not IsNull(held.Value) Then Err.Raise 5
rows.AddNew
held.AppendChunk payload
If UBound(held.Value)<>2 Then Err.Raise 5
rows.CancelUpdate
If rows.RecordCount<>3 Then Err.Raise 5
rows.MoveLast
rows.MoveNext
If Not rows.EOF Or held.Name<>"raw" Then Err.Raise 5
rows.Close
On Error Resume Next
payload=held.Value
Me!BinaryClosedError=CStr(Err.Number)
Err.Clear
payload=held.GetChunk(0,1)
Me!BinaryChunkClosedError=CStr(Err.Number)
Err.Clear
Me!ClosedBinaryFieldName=held.Name
Me!BinaryNameClosedError=CStr(Err.Number)
End Sub
)VBA","BinaryFields",host);
    if(binaryFields.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Synthetic binary fields: "<<binaryFields.errorNumber<<" line "<<binaryFields.line<<" "<<binaryFields.explanation<<'\n';
    assert(binaryFields.status==linaccess::VbaExecutionStatus::Completed && host.fields["BinaryClosedError"]=="3420" && host.fields["BinarySizeWriteError"]=="383" && host.fields["BinaryChunkClosedError"]=="3420" && host.fields["BinaryNameClosedError"]=="3420");
    assert(host.fields["BinaryChunkBoundary"]=="3251" && host.fields["BinaryChunkNullOffset"]=="94" && host.fields["BinaryChunkArity"]=="450" && host.fields["BinaryMixedChunkError"]=="3251" && host.fields["BinaryMixedValueError"]=="3251");
    assert(sql.exec("SELECT hex(raw),typeof(raw),length(raw) FROM batch_records ORDER BY id") && sql.next());
    assert(sql.value(0).toString()=="000742" && sql.value(1).toString()=="blob" && sql.value(2).toInt()==3);
    assert(sql.next() && sql.value(1).toString()=="blob" && sql.value(2).toInt()==0);
    assert(sql.next() && sql.value(1).toString()=="null"); sql.finish();
    assert(sql.exec("CREATE TABLE batch_large(value INTEGER)")); assert(sql.exec("INSERT INTO batch_large VALUES(1),(9007199254740993)"));
    auto rows=linaccess::makeDaoDatabase(db)->member("OpenRecordset",{VbaValue::string("batch_large"),VbaValue::numeric(4)}).object;
    int error=0; try { rows->member("GetRows",{VbaValue::numeric(2)}); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
    assert(error==6 && rows->member("AbsolutePosition",{}).number==0 && rows->item("value").number==1); rows->member("Close",{});
    db.close();
}
void testSqlVbaFunctions() {
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-vba-sql-functions"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB)"));
    assert(sql.exec("CREATE TABLE inputs(value INTEGER4)")); assert(sql.exec("INSERT INTO inputs VALUES(1),(2),(3)"));
    QByteArray module=R"VBA(Public calls As Long
Public held As Object
Public Function NativeScale(ByVal value As Long) As Long
calls=calls+1
NativeScale=SQLDoubleHelper(value)
End Function
Private Function SQLDoubleHelper(ByVal value As Long) As Long
SQLDoubleHelper=value*2
End Function
Public Function NativeCalls() As Long
NativeCalls=calls
End Function
Public Function NativeSequence() As Long
Static counter As Long
counter=counter+1
NativeSequence=counter
End Function
Public Function NativeMaybe(ByVal value As Variant) As Variant
If IsNull(value) Then
NativeMaybe=Null
Else
NativeMaybe=CStr(value)
End If
End Function
Public Function NativeFlag(ByVal value As Long) As Boolean
NativeFlag=value>1
End Function
Public Function NativeBytePromotion() As Integer
Dim value As Variant
value=CByte(255)
If VarType(value+CByte(1))<>vbInteger Then Err.Raise 5
NativeBytePromotion=value+CByte(1)
End Function
Public Function NativeByteBits() As Byte
NativeByteBits=CByte(1) Eqv CByte(2)
End Function
Public Function NativeByteQuotient() As Byte
If VarType(CByte(255) \ CByte(2))<>vbByte Then Err.Raise 5
NativeByteQuotient=CByte(255) Mod CByte(2)
End Function
Public Function NativeNeedsUI() As String
MsgBox "must not display"
NativeNeedsUI="unreachable"
End Function
Public Function NativeMoney() As Currency
calls=calls+1
NativeMoney=CCur("0.1")
End Function
Public Function NativeTypedLiterals(Optional ByVal count As Long=2&) As Currency
If VarType(1!)<>vbSingle Then Err.Raise 5
If VarType(1#)<>vbDouble Then Err.Raise 5
If VarType(1%)<>vbInteger Then Err.Raise 5
If VarType(1&)<>vbLong Then Err.Raise 5
NativeTypedLiterals=0.0001@*count+2@
End Function
Public Function NativeMixedMoney(ByVal count As Long) As Currency
Dim result As Variant
result=CCur("0.0001")*count
If VarType(result)<>vbCurrency Then Err.Raise 5
NativeMixedMoney=result+CLng(2)
End Function
Public Function NativeDate() As Date
NativeDate=DateSerial(2024,2,29)+TimeSerial(12,34,56)
End Function
Public Function NativeVariantMoney() As Variant
NativeVariantMoney=CCur(1)
End Function
Public Function Abs() As Long
Abs=999
End Function
Public Function FV(ByVal rate As Double, ByVal periods As Double, ByVal payment As Double) As Currency
FV=CCur(999)
End Function
)VBA";
    const auto store=[&](const QString& name,const QByteArray& source) {
        sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('vba',?,?)"); sql.addBindValue(name); sql.addBindValue(source);
        assert(sql.exec()); sql.finish();
    };
    store("NativeMath",module);
    store("NativeTypedCallee",R"VBA(Public Function NativeTypedBump%(ByRef value%)
value%=value%+1
NativeTypedBump%=value%
End Function
)VBA");
    store("NativeOther",R"VBA(Public Function NativeNested(ByVal value As Long) As Long
NativeNested=NativeScale&(value)+1
End Function
Public Function NativeTypedCaller%(ByVal value%)
Dim scratch%
scratch%=value%
Call NativeTypedBump%(scratch%)
NativeTypedCaller%=NativeTypedBump%(value%)+value%+scratch%
End Function
Public Function NativeTypedWrong%(ByVal value%)
NativeTypedWrong%=NativeScale%(value%)
End Function
)VBA");
    store("Form_PrivateContext","VERSION 1.0 CLASS\nPublic Function ClassOnly() As Long\nClassOnly=42\nEnd Function\n");
    store("ConditionalMath",R"VBA(#If Not VBA7 Then
Public Function ConditionalScale(ByVal value As Long) As Long
ConditionalScale=value+5
End Function
#Else
Public Function ConditionalScale(ByVal value As Long) As Currency
Err.Raise 7091
End Function
#End If
#If Win32 Then
Public Function WindowsOnlySQL() As Long
Err.Raise 7092
End Function
#End If
)VBA");
    linaccess::installJetSqlFunctions(db);
    const auto conditionalTypes=linaccess::nativeVbaSqlFunctionResultTypes(db);
    assert(conditionalTypes.value("conditionalscale")=="long" && !conditionalTypes.contains("windowsonlysql"));
    const auto conditionalResult=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT ConditionalScale(2) AS result"),{});
    assert(conditionalResult.rows.size()==1 && conditionalResult.rows[0][0].toInt()==7 && conditionalResult.columnTypes.value(0)=="INTEGER4");
    assert(!linaccess::nativeVbaSqlFunctionResultTypes(db).contains("fv"));
    const auto builtinFuture=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT FV(0,2,-10) AS future"),{});
    assert(builtinFuture.rows.size()==1 && builtinFuture.rows[0][0].toDouble()==20 && builtinFuture.columnTypes.value(0)!="CURRENCY_REAL");
    QSqlQuery rows(db); assert(rows.exec("SELECT NativeScale(value) FROM inputs ORDER BY value"));
    for(int expected:{2,4,6}) assert(rows.next() && rows.value(0).toInt()==expected); assert(!rows.next()); rows.finish();
    assert(rows.exec("SELECT NativeCalls(),NativeNested(3),NativeFlag(2),abs(-2)")); assert(rows.next());
    assert(rows.value(0).toInt()==3 && rows.value(1).toInt()==7 && rows.value(2).toInt()==-1 && rows.value(3).toInt()==2); rows.finish();
    const auto typedCrossModule=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT NativeTypedCaller(3) AS result"),{});
    assert(typedCrossModule.rows.size()==1 && typedCrossModule.rows[0][0].toInt()==12 && typedCrossModule.columnTypes.value(0)=="INTEGER2");
    assert(linaccess::nativeVbaSqlFunctionResultTypes(db).value("nativetypedcaller")=="integer");
    assert(!rows.exec("SELECT NativeTypedWrong(3)"));
    assert(linaccess::jetSqlFunctionErrorNumber(rows.lastError().text().toCaseFolded().toStdString())==13);rows.finish();
    assert(rows.exec("SELECT NativeCalls()") && rows.next() && rows.value(0).toInt()==4);rows.finish();
    assert(rows.exec("SELECT NativeSequence() FROM inputs ORDER BY value"));
    for(int expected:{1,2,3}) assert(rows.next() && rows.value(0).toInt()==expected); assert(!rows.next()); rows.finish();
    assert(rows.exec("SELECT NativeSequence()") && rows.next() && rows.value(0).toInt()==4); rows.finish();
    assert(sql.exec("UPDATE inputs SET value=NativeScale(value)")); sql.finish();
    assert(rows.exec("SELECT value FROM inputs ORDER BY value"));
    for(int expected:{2,4,6}) assert(rows.next() && rows.value(0).toInt()==expected); assert(!rows.next()); rows.finish();
    assert(rows.exec("SELECT NativeMaybe(NULL),NativeMaybe('A'||char(0)||'B')") && rows.next());
    assert(rows.value(0).isNull() && rows.value(1).toString().toUtf8()==QByteArray("A\0B",3)); rows.finish();
    assert(!rows.exec("SELECT SQLDoubleHelper(2)")); rows.finish(); assert(!rows.exec("SELECT ClassOnly()")); rows.finish();
    assert(!rows.exec("SELECT NativeNeedsUI()"));
    assert(linaccess::jetSqlFunctionErrorNumber(rows.lastError().text().toCaseFolded().toStdString())==3251); rows.finish();
    assert(!rows.exec("SELECT NativeVariantMoney()"));
    assert(linaccess::jetSqlFunctionErrorNumber(rows.lastError().text().toCaseFolded().toStdString())==3251); rows.finish();
    const auto typedSource=QStringLiteral("SELECT NativeMoney() AS amount,NativeDate() AS stamp,NativeScale(2) AS integer_value,NativeFlag(2) AS enabled");
    const auto metadataFrame=linaccess::standardVbaModuleState(db,module.toStdString());
    const auto beforeMetadata=metadataFrame->values.at("calls").asNumber();
    QVector<QString> columnTypes;
    const auto columns=linaccess::accessQueryColumns(db,linaccess::compileAccessQuery(typedSource),&columnTypes);
    assert(columns.size()==4 && columnTypes.value(0)=="CURRENCY_TICKS" && columnTypes.value(1)=="DATETIME");
    const auto unnamed=linaccess::accessQueryColumns(db,linaccess::compileAccessQuery("SELECT NativeMoney()"));
    assert(unnamed.size()==1 && unnamed.front().contains("NativeMoney",Qt::CaseInsensitive) && !unnamed.front().contains("linaccess_"));
    assert(metadataFrame->values.at("calls").asNumber()==beforeMetadata);
    const auto database=linaccess::makeDaoDatabase(db);
    {
        using linaccess::VbaValue;
        const auto definition=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string(typedSource.toStdString())}).object;
        const auto fields=definition->member("Fields",{}).object;
        assert(fields->member("Count",{}).asNumber()==4 && fields->isNativeType("dao.fields"));
        const auto amountField=fields->member("Item",{VbaValue::string("amount")}).object;
        assert(amountField->member("Name",{}).asText()=="amount" && amountField->member("Type",{}).asNumber()==5 && amountField->member("Size",{}).asNumber()==8);
        assert(fields->member("Item",{VbaValue::integer(1)}).object->member("Type",{}).asNumber()==8);
        assert(fields->member("Item",{VbaValue::string("integer_value")}).object->member("Type",{}).asNumber()==4);
        const auto flagField=fields->member("Item",{VbaValue::string("enabled")}).object;
        assert(flagField->member("Type",{}).asNumber()==1 && flagField->member("Size",{}).asNumber()==1);
        const auto enumerated=fields->enumerate(); assert(enumerated.size()==4);
        assert(enumerated.back().object->member("Name",{}).asText()=="enabled" && enumerated.back().object->member("OrdinalPosition",{}).asNumber()==3);
        assert(definition->member("Fields",{}).object==fields && fields->member("Item",{VbaValue::integer(0)}).object==amountField);
        int failure=0; try { (void)amountField->member("DefaultValue",{}); } catch(const linaccess::VbaRuntimeError& error) { failure=error.number; } assert(failure==3251);
        assert(metadataFrame->values.at("calls").asNumber()==beforeMetadata);
        definition->assign("SQL",VbaValue::string("SELECT NativeDate() AS changed"));
        failure=0; try { (void)fields->member("Count",{}); } catch(const linaccess::VbaRuntimeError& error) { failure=error.number; } assert(failure==3420);
        failure=0; try { (void)amountField->member("Name",{}); } catch(const linaccess::VbaRuntimeError& error) { failure=error.number; } assert(failure==3420);
        const auto current=definition->member("Fields",{}).object; assert(current->member("Count",{}).asNumber()==1);
        assert(sql.exec("CREATE TABLE query_fields_schema_probe(id INTEGER)")); sql.finish();
        failure=0; try { (void)current->member("Count",{}); } catch(const linaccess::VbaRuntimeError& error) { failure=error.number; } assert(failure==3420);
        const auto refreshed=definition->member("Fields",{}).object; assert(refreshed->member("Count",{}).asNumber()==1);
        const auto workspace=linaccess::makeDaoEngine(db)->defaultMember({VbaValue::integer(0)},true).object;
        workspace->member("BeginTrans",{});
        workspace->member("Rollback",{});
        failure=0; try { (void)refreshed->member("Count",{}); } catch(const linaccess::VbaRuntimeError& error) { failure=error.number; } assert(failure==3420);
        const auto afterRollback=definition->member("Fields",{}).object; assert(afterRollback->member("Count",{}).asNumber()==1);
        definition->member("Close",{});
        failure=0; try { (void)afterRollback->member("Count",{}); } catch(const linaccess::VbaRuntimeError& error) { failure=error.number; } assert(failure==3420);
        assert(sql.exec("DROP TABLE query_fields_schema_probe")); sql.finish();
        auto duplicate=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("SELECT 1 AS same,2 AS same")}).object;
        failure=0; try { (void)duplicate->member("Fields",{}); } catch(const linaccess::VbaRuntimeError& error) { failure=error.number; } assert(failure==3251);
        auto action=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("UPDATE inputs SET value=0")}).object;
        failure=0; try { (void)action->member("Fields",{}); } catch(const linaccess::VbaRuntimeError& error) { failure=error.number; } assert(failure==3251);
        assert(sql.exec("SELECT SUM(value) FROM inputs") && sql.next() && sql.value(0).toInt()==12); sql.finish();
        assert(metadataFrame->values.at("calls").asNumber()==beforeMetadata);
    }
    const auto arithmeticRows=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT CDbl(6)*CDbl(2)/CDbl(4)+1 AS result,2/4 AS half,(NULL^2)/CDbl(0) AS empty")}).object;
    assert(arithmeticRows->member("Fields",{linaccess::VbaValue::string("result")}).object->member("Type",{}).asNumber()==7 && arithmeticRows->item("result").numericType==linaccess::VbaValue::NumericType::Double && arithmeticRows->item("result").asNumber()==4);
    assert(arithmeticRows->item("half").asNumber()==0.5 && arithmeticRows->item("empty").kind==linaccess::VbaValue::Kind::Null);arithmeticRows->member("Close",{});
    for(const auto& failure:std::vector<std::pair<std::string,int>>{{"SELECT 0/0",6},{"SELECT CDbl(1)/CDbl(0)",11},{"SELECT CDbl(1e308)*CDbl(1e308)",6}}) {int error=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(failure.first)});}catch(const linaccess::VbaRuntimeError& actual){error=actual.number;}assert(error==failure.second);}
    const auto powerRows=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT CLng(3.5)^2 AS square,NULL^2 AS empty")}).object;
    assert(powerRows->member("Fields",{linaccess::VbaValue::string("square")}).object->member("Type",{}).asNumber()==7);
    assert(powerRows->item("square").numericType==linaccess::VbaValue::NumericType::Double && powerRows->item("square").asNumber()==16 && powerRows->item("empty").kind==linaccess::VbaValue::Kind::Null);powerRows->member("Close",{});
    struct NumericProjection {const char* declaration;int type,size;linaccess::VbaValue value;linaccess::VbaValue::NumericType subtype;};
    for(const auto& projected:std::vector<NumericProjection>{{"TINYINT",2,1,linaccess::VbaValue::numeric(255),linaccess::VbaValue::NumericType::Byte},{"SMALLINT",3,2,linaccess::VbaValue::numeric(-32768),linaccess::VbaValue::NumericType::Integer},{"INTEGER",4,4,linaccess::VbaValue::numeric(2147483647),linaccess::VbaValue::NumericType::Long},{"REAL",6,4,linaccess::VbaValue::numeric(0.1),linaccess::VbaValue::NumericType::Single},{"FLOAT8",7,8,linaccess::VbaValue::numeric(0.1),linaccess::VbaValue::NumericType::Double},{"BIT",1,1,linaccess::VbaValue::logical(true),linaccess::VbaValue::NumericType::Double}}) {
        const auto query=database->member("CreateQueryDef",{linaccess::VbaValue::string(""),linaccess::VbaValue::string(std::string("PARAMETERS p ")+projected.declaration+"; SELECT [p] AS projected")}).object;
        query->member("Parameters",{linaccess::VbaValue::string("p")}).object->assign("Value",projected.value);
        const auto field=query->member("Fields",{linaccess::VbaValue::string("projected")}).object;
        assert(field->member("Type",{}).asNumber()==projected.type && field->member("Size",{}).asNumber()==projected.size);
        const auto cursor=query->member("OpenRecordset",{}).object;const auto actual=cursor->item("projected");
        assert(projected.type==1 ? actual.kind==linaccess::VbaValue::Kind::Boolean && actual.boolean : actual.kind==linaccess::VbaValue::Kind::Number && actual.numericType==projected.subtype);
        cursor->member("Close",{});
    }
    const auto countDefinition=database->member("CreateQueryDef",{linaccess::VbaValue::string(""),linaccess::VbaValue::string("SELECT Count(*) AS n FROM inputs")}).object;
    const auto countField=countDefinition->member("Fields",{linaccess::VbaValue::string("n")}).object;
    assert(countField->member("Type",{}).asNumber()==4 && countField->member("Size",{}).asNumber()==4 && metadataFrame->values.at("calls").asNumber()==beforeMetadata);
    const auto countRows=countDefinition->member("OpenRecordset",{}).object;
    assert(countRows->member("Fields",{linaccess::VbaValue::string("n")}).object->member("Type",{}).asNumber()==4);
    assert(countRows->item("n").numericType==linaccess::VbaValue::NumericType::Long && countRows->item("n").asNumber()==3);countRows->member("Close",{});
    const auto emptyCount=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT Count(*) AS n FROM inputs WHERE 1=0")}).object;
    assert(emptyCount->item("n").numericType==linaccess::VbaValue::NumericType::Long && emptyCount->item("n").asNumber()==0);emptyCount->member("Close",{});
    const auto converted=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT CByte(2.5) AS b,CInt(-2.5) AS i,CLng(3.5) AS l,CSng(16777217) AS s,CDbl('1.25') AS d,CBool(2) AS flag")}).object;
    const std::vector<int> conversionCodes{2,3,4,6,7,1},conversionSizes{1,2,4,4,8,1};
    for(int column=0;column<6;++column) {const auto field=converted->member("Fields",{linaccess::VbaValue::integer(column)}).object;assert(field->member("Type",{}).asNumber()==conversionCodes[column] && field->member("Size",{}).asNumber()==conversionSizes[column]);}
    assert(converted->item("b").numericType==linaccess::VbaValue::NumericType::Byte && converted->item("i").numericType==linaccess::VbaValue::NumericType::Integer && converted->item("l").numericType==linaccess::VbaValue::NumericType::Long);
    assert(converted->item("s").numericType==linaccess::VbaValue::NumericType::Single && converted->item("d").numericType==linaccess::VbaValue::NumericType::Double && converted->item("flag").kind==linaccess::VbaValue::Kind::Boolean);
    converted->member("Close",{});
    assert(sql.exec("CREATE TABLE cstr_inputs(flag BOOLEAN,sample SINGLE_REAL,stamp DATETIME,amount CURRENCY_REAL,payload BLOB)"));
    assert(sql.exec("INSERT INTO cstr_inputs VALUES(-1,0.5,'2003-04-05 06:07:08',0.1001,X'00')"));sql.finish();
    const auto stringParameter=database->member("CreateQueryDef",{linaccess::VbaValue::string(""),linaccess::VbaValue::string("PARAMETERS flag BIT; SELECT CStr(flag) AS label")}).object;
    stringParameter->member("Parameters",{linaccess::VbaValue::string("flag")}).object->assign("Value",linaccess::VbaValue::logical(false));
    const auto parameterStrings=stringParameter->member("OpenRecordset",{}).object;assert(parameterStrings->item("label").text=="False");parameterStrings->member("Close",{});stringParameter->member("Close",{});
    const auto fieldStrings=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT CStr(c.flag) AS flag,CStr(c.sample) AS sample,CStr(c.stamp) AS stamp,CStr(c.amount) AS amount FROM cstr_inputs AS c")}).object;
    assert(fieldStrings->item("flag").text=="True" && fieldStrings->item("sample").text==linaccess::VbaValue::single(0.5f).asText() && fieldStrings->item("amount").text=="0.1001");
    assert(fieldStrings->item("stamp").text==linaccess::qtFieldValue(QString("2003-04-05 06:07:08"),"DATETIME").asText());fieldStrings->member("Close",{});
    const auto strings=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT CStr(value) AS source,CStr(CBool(value)) AS flag,CStr(CCur('0.1001')) AS money,CStr(CSng(16777217)) AS singleValue,CStr(True) AS literal,CStr('a' & Chr(0) & 'b') AS embedded FROM inputs ORDER BY value")}).object;
    assert(strings->item("source").text=="2" && strings->item("flag").text=="True" && strings->item("money").text=="0.1001");
    assert(strings->item("singleValue").text==linaccess::VbaValue::single(16777216).asText() && strings->item("literal").text=="True");
    assert(strings->item("embedded").text==std::string("a\0b",3));strings->member("Close",{});
    for(const auto& failure:std::vector<std::pair<std::string,int>>{{"SELECT CStr(NULL)",94},{"SELECT CStr(payload) FROM cstr_inputs",13},{"SELECT CStr(9007199254740993)",6},{"SELECT CStr()",450},{"SELECT CStr(1,2,3)",450},{"SELECT CStr('BOOLEAN',1)",450}}) {
        int error=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(failure.first)});}catch(const linaccess::VbaRuntimeError& actual){error=actual.number;}assert(error==failure.second);
    }

    const auto pieces=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT Left('A😀B',3) AS prefix,Right('A😀B',3) AS suffix,Mid('A😀BC',2,2) AS middle,Mid('abcd',3) AS tail,Left$(CBool(1),4) AS flag,Replace(CBool(1),'True','ok') AS replaced,Replace('x','x',CBool(1)) AS replacement,Replace('AaAa','a','x',2,1,1) AS limited,Str(CCur('0.1001')) AS positive,Str$(CBool(1)) AS negative,Left(NULL,1) AS empty,Mid('abc',9) AS beyond,Mid('abcdef',CDate(2),2) AS dateStart")}).object;
    assert(pieces->item("prefix").text=="A😀" && pieces->item("suffix").text=="😀B" && pieces->item("middle").text=="😀" && pieces->item("tail").text=="cd");
    assert(pieces->item("flag").text=="True" && pieces->item("replaced").text=="ok" && pieces->item("replacement").text=="True" && pieces->item("limited").text=="xAa");
    assert(pieces->item("positive").text==" .1001" && pieces->item("negative").text=="-1" && pieces->item("empty").kind==linaccess::VbaValue::Kind::Null && pieces->item("beyond").kind==linaccess::VbaValue::Kind::Text && pieces->item("beyond").text.empty() && pieces->item("dateStart").text=="bc");pieces->member("Close",{});
    for(const auto& failure:std::vector<std::pair<std::string,int>>{{"SELECT Left('x',-1)",5},{"SELECT Mid('x',0)",5},{"SELECT Right('x',NULL)",94},{"SELECT Left$(NULL,1)",94},{"SELECT Mid$(NULL,1)",94},{"SELECT Right$(NULL,1)",94},{"SELECT Str(NULL)",94},{"SELECT Replace(NULL,'a','b')",94},{"SELECT Replace('x','x','y',0)",5},{"SELECT Replace('x','x','y',1,1,9)",5},{"SELECT Replace('Ä','ä','x',1,-1,2)",3251}}) {
        int error=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(failure.first)});}catch(const linaccess::VbaRuntimeError& actual){error=actual.number;}
        if(error!=failure.second) std::cerr<<"Native string adapter error: "<<failure.first<<" actual="<<error<<" expected="<<failure.second<<'\n';assert(error==failure.second);
    }
    assert(sql.exec("CREATE TABLE string_keys(id INTEGER4,flag BOOLEAN,money CURRENCY_REAL,stamp DATETIME)"));
    assert(sql.exec("INSERT INTO string_keys VALUES(1,-1,0.1001,'2003-04-05 00:00:00'),(2,0,0.1001,'2003-04-05 00:00:00'),(3,1,549755813887.9999,'2003-04-05 00:00:00')"));sql.finish();
    const auto stringOrder=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT id FROM string_keys ORDER BY CStr(flag),id ASC")}).object;
    for(int expected:{2,1,3}) {assert(!stringOrder->member("EOF",{}).boolean && stringOrder->item("id").asNumber()==expected);stringOrder->member("MoveNext",{});}assert(stringOrder->member("EOF",{}).boolean);stringOrder->member("Close",{});
    const auto stringGroups=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT Replace(flag,'True','ok') AS label,Count(*) AS n FROM string_keys GROUP BY Replace(flag,'True','ok') ORDER BY label")}).object;
    assert(stringGroups->item("label").text=="False" && stringGroups->item("n").asNumber()==1);stringGroups->member("MoveNext",{});assert(stringGroups->item("label").text=="ok" && stringGroups->item("n").asNumber()==2);stringGroups->member("MoveNext",{});assert(stringGroups->member("EOF",{}).boolean);stringGroups->member("Close",{});
    const auto currencyText=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT id FROM string_keys WHERE CStr(money)='549755813887.9999'")}).object;assert(currencyText->item("id").asNumber()==3);currencyText->member("Close",{});
    const auto dateText=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT id FROM string_keys WHERE CStr(stamp)='2003-04-05' ORDER BY CStr(flag) DESC,id DESC")}).object;
    for(int expected:{3,1,2}) {assert(!dateText->member("EOF",{}).boolean && dateText->item("id").asNumber()==expected);dateText->member("MoveNext",{});}assert(dateText->member("EOF",{}).boolean);dateText->member("Close",{});
    const auto searched=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT InStr('😀ab','b') AS position,InStr(3,'AaAa','a',1) AS resumed,StrComp('A','a',0) AS binary,StrComp('A','a',1) AS folded,StrComp(CBool(1),'True') AS typed,Trim$(CBool(1)) AS flag,Trim('  x  ') AS trimmed,LTrim$('  x  ') AS leading,RTrim$('  x  ') AS trailing,InStr(NULL,'x') AS nullSearch,StrComp(NULL,'x') AS nullCompare,Trim(NULL) AS nullTrim")}).object;
    assert(searched->item("position").asNumber()==4 && searched->item("position").numericType==linaccess::VbaValue::NumericType::Long && searched->item("resumed").asNumber()==3);
    assert(searched->item("binary").asNumber()==-1 && searched->item("binary").numericType==linaccess::VbaValue::NumericType::Integer && searched->item("folded").asNumber()==0 && searched->item("typed").asNumber()==0);
    assert(searched->item("flag").text=="True" && searched->item("trimmed").text=="x" && searched->item("leading").text=="x  " && searched->item("trailing").text=="  x");
    assert(searched->item("nullSearch").kind==linaccess::VbaValue::Kind::Null && searched->item("nullCompare").kind==linaccess::VbaValue::Kind::Null && searched->item("nullTrim").kind==linaccess::VbaValue::Kind::Null);searched->member("Close",{});
    for(const auto& failure:std::vector<std::pair<std::string,int>>{{"SELECT Trim$(NULL)",94},{"SELECT LTrim$(NULL)",94},{"SELECT RTrim$(NULL)",94},{"SELECT InStr(0,'x','x')",5},{"SELECT InStr(1,'x','x',1031)",3251},{"SELECT StrComp('Ä','ä',2)",3251},{"SELECT Trim('x','x')",450}}) {
        int error=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(failure.first)});}catch(const linaccess::VbaRuntimeError& actual){error=actual.number;}
        if(error!=failure.second) std::cerr<<"Native search/trim adapter error: "<<failure.first<<" actual="<<error<<" expected="<<failure.second<<'\n';assert(error==failure.second);
    }
    // Genuine Access 11 Eval reference records Ä/ä UTF-16 search
    // positions and the ordering of ä versus unaccented a. The SQL
    // adapter uses the existing Qt host's explicit Text compare subset.
    const auto unicode=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT StrComp('Ä','ä',1) AS folded,StrComp('ä','a',1) AS accented,StrComp('Ä','ä',0) AS binary,InStr(1,'Äbcä','ä',0) AS binarypos,InStr(1,'Äbcä','ä',1) AS textpos,InStr(1,'😀Äbcä','ä',1) AS surrogatepos,InStrRev('Äbcä','Ä',-1,1) AS reversepos,Replace('Äbcä','ä','x',1,-1,1) AS replaced,Replace('Äbcä','ä','x',1,-1,0) AS binaryreplace")}).object;
    assert(unicode->item("folded").asNumber()==0&&unicode->item("accented").asNumber()==1&&unicode->item("binary").asNumber()==-1);
    assert(unicode->item("binarypos").asNumber()==4&&unicode->item("textpos").asNumber()==1&&unicode->item("surrogatepos").asNumber()==3&&unicode->item("reversepos").asNumber()==4);
    assert(unicode->item("replaced").asText()=="xbcx"&&unicode->item("binaryreplace").asText()=="Äbcx");
    assert(unicode->item("folded").numericType==linaccess::VbaValue::NumericType::Integer&&unicode->item("textpos").numericType==linaccess::VbaValue::NumericType::Long);unicode->member("Close",{});
    assert(sql.exec("CREATE TABLE unicode_search(id INTEGER4,label TEXT)"));
    assert(sql.exec("INSERT INTO unicode_search VALUES(1,'Äbcä'),(2,'xyz'),(3,'a'),(4,'ä'),(5,NULL)"));sql.finish();
    const auto matched=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT id FROM unicode_search WHERE InStr(1,label,'ä',1)>0 ORDER BY id")}).object;
    for(int id:{1,4}){assert(!matched->member("EOF",{}).boolean&&matched->item("id").asNumber()==id);matched->member("MoveNext",{});}assert(matched->member("EOF",{}).boolean);matched->member("Close",{});
    const auto equal=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT id FROM unicode_search WHERE StrComp(label,'Ä',1)=0")}).object;
    assert(equal->item("id").asNumber()==4);equal->member("MoveNext",{});assert(equal->member("EOF",{}).boolean);equal->member("Close",{});
    const auto cases=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT UCase$(CBool(1)) AS upper,LCase$(CBool(1)) AS lower,StrReverse(CBool(1)) AS reversed,InStrRev('😀ab😀b','b') AS position,InStrRev(CBool(1),'r') AS typedPosition,InStrRev('AaAa','a',-1,1) AS folded,LCase(NULL) AS noLower,UCase(NULL) AS noUpper,InStrRev(NULL,'x') AS noPosition")}).object;
    assert(cases->item("upper").text=="TRUE" && cases->item("lower").text=="true" && cases->item("reversed").text=="eurT");
    assert(cases->item("position").asNumber()==7 && cases->item("position").numericType==linaccess::VbaValue::NumericType::Long && cases->item("typedPosition").asNumber()==2 && cases->item("folded").asNumber()==4);
    for(const auto* name:{"noLower","noUpper","noPosition"}) assert(cases->item(name).kind==linaccess::VbaValue::Kind::Null);cases->member("Close",{});
    const auto unicodeCases=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT UCase$('äöü éñ 😀') AS upper,LCase('ÄÖÜ ÉÑ ПРИВЕТ') AS lower,UCase('ä' & Chr(0) & 'ö') AS embedded,LCase('ß') AS unchanged,UCase(NULL) AS nullCase")}).object;
    assert(unicodeCases->item("upper").asText()=="ÄÖÜ ÉÑ 😀"&&unicodeCases->item("lower").asText()=="äöü éñ привет"&&unicodeCases->item("embedded").asText()==std::string("Ä\0Ö",5)&&unicodeCases->item("unchanged").asText()=="ß"&&unicodeCases->item("nullCase").kind==linaccess::VbaValue::Kind::Null);unicodeCases->member("Close",{});
    const auto foldedRow=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT id,label,LCase(UCase(label)) AS normalized FROM unicode_search WHERE UCase(label)='ÄBCÄ'")}).object;
    assert(foldedRow->item("id").asNumber()==1&&foldedRow->item("label").asText()=="Äbcä"&&foldedRow->item("normalized").asText()=="äbcä");foldedRow->member("MoveNext",{});assert(foldedRow->member("EOF",{}).boolean);foldedRow->member("Close",{});
    // Stored native VBA module functions use their own checked SQL host.
    store("UnicodeCaseScope","Public Function NativeUnicodeCase(ByVal sourceText As String) As String\nNativeUnicodeCase=UCase$(sourceText) & LCase$(sourceText)\nEnd Function\n");
    linaccess::installJetSqlFunctions(db);
    const auto moduleCase=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT NativeUnicodeCase(label) AS changed FROM unicode_search WHERE id=1")}).object;
    assert(moduleCase->item("changed").asText()=="ÄBCÄäbcä");moduleCase->member("Close",{});
    assert(sql.exec("DELETE FROM main._la_access_artifacts WHERE kind='vba' AND name='UnicodeCaseScope'"));sql.finish();
    const auto exactCase=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT LCase(money) AS exact FROM string_keys WHERE id=3")}).object;assert(exactCase->item("exact").text=="549755813887.9999");exactCase->member("Close",{});
    for(const auto& failure:std::vector<std::pair<std::string,int>>{{"SELECT StrReverse(NULL)",94},{"SELECT UCase$(NULL)",94},{"SELECT LCase$(NULL)",94},{"SELECT UCase('ß')",3251},{"SELECT LCase('İ')",3251},{"SELECT UCase('ς')",3251},{"SELECT InStrRev('x','x',0)",5}}) {
        int error=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(failure.first)});}catch(const linaccess::VbaRuntimeError& actual){error=actual.number;}
        if(error!=failure.second) std::cerr<<"Native case/reverse adapter error: "<<failure.first<<" actual="<<error<<" expected="<<failure.second<<'\n';assert(error==failure.second);
    }
    {
        struct RestoreCalendarLocale {QLocale previous;~RestoreCalendarLocale(){QLocale::setDefault(previous);}} restore;
        QLocale::setDefault(QLocale(QLocale::English,QLocale::UnitedStates));
        const char* calendarPhase="projection";
        try {
        assert(sql.exec("CREATE TABLE calendar_inputs(marker INTEGER2,stamp DATETIME,offset_date DATETIME,offset_text TEXT,enabled BOOLEAN,elapsed SINGLE_REAL,amount CURRENCY_REAL)"));
        assert(sql.exec("INSERT INTO calendar_inputs VALUES(1,'2024-02-28 12:34:56','1900-01-01','1900-01-01',1,16777217,1.5),(2,NULL,'1900-01-01','1900-01-01',NULL,NULL,NULL)"));sql.finish();
        const auto calendarSource=QStringLiteral(R"SQL(SELECT DateAdd('d',offset_date,stamp) AS shifted,
TimeSerial(offset_date,Minute(stamp),Second(stamp)) AS clock,
DatePart('y',stamp,offset_date) AS ordinal,
DateDiff('d',stamp,DateAdd('d',offset_date,stamp),offset_date) AS distance,
Year(stamp) AS year_part,Weekday(stamp,offset_date) AS week_part,
DateValue(stamp) AS civil,TimeValue(stamp) AS time_only,CDate(offset_date) AS converted,
DateSerial(2024,Month(stamp),Day(stamp)) AS reconstructed,Hour(stamp) AS hour_part,
MonthName(offset_date,True) AS month_label,WeekdayName(offset_date,False,2) AS weekday_label,
DateAdd('d',enabled,stamp) AS bool_shift,DateAdd('s',elapsed,stamp) AS single_shift,
DateAdd('h',amount,stamp) AS money_shift,DateAdd('d',offset_date,stamp)+1 AS rollover
FROM calendar_inputs WHERE marker=1)SQL");
        const auto calendar=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(calendarSource),{});
        assert(calendar.rows.size()==1 && calendar.columnTypes==QVector<QString>({"DATETIME","DATETIME","INTEGER2","INTEGER4","INTEGER2","INTEGER2","DATETIME","DATETIME","DATETIME","DATETIME","INTEGER2","TEXT","TEXT","DATETIME","DATETIME","DATETIME","DATETIME"}));
        const auto& values=calendar.rows[0];
        assert(values[0].toString()=="2024-03-01 12:34:56" && values[1].toString()=="1899-12-30 02:34:56");
        assert(values[2].toInt()==59 && values[3].toInt()==2 && values[4].toInt()==2024 && values[5].toInt()==3);
        assert(values[6].toString()=="2024-02-28 00:00:00" && values[7].toString()=="1899-12-30 12:34:56" && values[8].toString()=="1900-01-01 00:00:00");
        assert(values[9].toString()=="2024-02-28 00:00:00" && values[10].toInt()==12 && values[11].toString()=="Feb" && values[12].toString()=="Tuesday");
        assert(values[13].toString()=="2024-02-27 12:34:56" && values[14].toString()=="2024-09-09 16:55:12" && values[15].toString()=="2024-02-28 14:34:56" && values[16].toString()=="2024-03-02 12:34:56");
        calendarPhase="typed math family";
        const auto mathSource=QStringLiteral("SELECT Sqr(offset_date) AS root,Exp(offset_date) AS exponential,Log(offset_date) AS logarithm,Sin(offset_date) AS sine,Cos(offset_date) AS cosine,Tan(offset_date) AS tangent,Atn(offset_date) AS arctangent,Exp(enabled) AS logical_exp,Sin(elapsed) AS single_sine,Sqr(amount) AS money_root FROM calendar_inputs WHERE marker=1");
        const auto mathValues=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(mathSource),{});
        assert(mathValues.rows.size()==1 && mathValues.columnTypes==QVector<QString>(10,"DOUBLE"));
        const double mathExpected[]{std::sqrt(2.0),std::exp(2.0),std::log(2.0),std::sin(2.0),std::cos(2.0),std::tan(2.0),std::atan(2.0),std::exp(-1.0),std::sin(16777216.0),std::sqrt(1.5)};
        for(int index=0;index<10;++index) assert(std::abs(mathValues.rows[0][index].toDouble()-mathExpected[index])<1e-12);
        const auto mathFields=database->member("OpenRecordset",{linaccess::VbaValue::string(mathSource.toStdString())}).object;
        assert(mathFields->member("Fields",{linaccess::VbaValue::string("root")}).object->member("Type",{}).asNumber()==7);
        assert(mathFields->item("root").numericType==linaccess::VbaValue::NumericType::Double);mathFields->member("Close",{});
        const auto mathFilter=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT marker FROM calendar_inputs WHERE marker=1 AND Exp(enabled)<1 AND Sqr(offset_date)>1"),{});
        assert(mathFilter.rows.size()==1 && mathFilter.rows[0][0].toInt()==1);
        const auto mathGroups=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT Sqr(offset_date) AS root,Count(*) AS tally FROM calendar_inputs GROUP BY Sqr(offset_date) ORDER BY Sqr(offset_date)"),{});
        assert(mathGroups.rows.size()==1 && mathGroups.rows[0][1].toInt()==2 && mathGroups.columnTypes[0]=="DOUBLE");
        for(const auto& failure:std::vector<std::pair<std::string,int>>{
            {"SELECT Sqr(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT Exp(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT Log(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT Sin(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT Cos(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT Tan(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT Atn(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT Sqr(enabled) FROM calendar_inputs WHERE marker=1",5},
            {"SELECT Log(enabled) FROM calendar_inputs WHERE marker=1",5},
            {"SELECT Exp(elapsed) FROM calendar_inputs WHERE marker=1",6},
            {"SELECT Sqr(offset_text) FROM calendar_inputs WHERE marker=1",13}}) {
            int actual=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(failure.first)});}catch(const linaccess::VbaRuntimeError& error){actual=error.number;}
            if(actual!=failure.second) std::cerr<<"Typed numeric scalar error actual="<<actual<<" expected="<<failure.second<<"\n";assert(actual==failure.second);
        }
        calendarPhase="typed numeric conversions";
        const auto conversionSource=QStringLiteral("SELECT CBool(offset_date) AS truth,CByte(offset_date) AS octet,CInt(offset_date) AS short_value,CLng(offset_date) AS long_value,CSng(offset_date) AS single_value,CDbl(offset_date) AS double_value,CInt(enabled) AS logical_integer,CLng(elapsed) AS single_integer,CInt(amount) AS rounded_money,CDbl(CBool(offset_date)) AS nested_truth,CByte(enabled) AS logical_byte FROM calendar_inputs WHERE marker=1");
        const auto conversionValues=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(conversionSource),{});
        assert(conversionValues.rows.size()==1 && conversionValues.columnTypes==QVector<QString>({"BOOLEAN","INTEGER1","INTEGER2","INTEGER4","SINGLE_REAL","DOUBLE","INTEGER2","INTEGER4","INTEGER2","DOUBLE","INTEGER1"}));
        const double conversionExpected[]{-1,2,2,2,2,2,-1,16777216,2,-1,255};
        for(int index=0;index<11;++index) assert(conversionValues.rows[0][index].toDouble()==conversionExpected[index]);
        const auto conversionFields=database->member("OpenRecordset",{linaccess::VbaValue::string(conversionSource.toStdString())}).object;
        const int conversionTypes[]{1,2,3,4,6,7,3,4,3,7,2};
        for(int index=0;index<11;++index) assert(conversionFields->member("Fields",{linaccess::VbaValue::numeric(index)}).object->member("Type",{}).asNumber()==conversionTypes[index]);
        assert(conversionFields->item("truth").kind==linaccess::VbaValue::Kind::Boolean && conversionFields->item("single_value").numericType==linaccess::VbaValue::NumericType::Single);conversionFields->member("Close",{});
        const auto conversionFilter=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT marker FROM calendar_inputs WHERE marker=1 AND CInt(enabled)=-1 AND CDbl(offset_date)=2"),{});
        assert(conversionFilter.rows.size()==1 && conversionFilter.rows[0][0].toInt()==1);
        const auto conversionGroups=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT CLng(offset_date) AS serial,Count(*) AS tally FROM calendar_inputs GROUP BY CLng(offset_date) ORDER BY CLng(offset_date) DESC"),{});
        assert(conversionGroups.rows.size()==1 && conversionGroups.rows[0][0].toInt()==2 && conversionGroups.rows[0][1].toInt()==2 && conversionGroups.columnTypes[0]=="INTEGER4");
        for(const auto& failure:std::vector<std::pair<std::string,int>>{
            {"SELECT CBool(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT CByte(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT CInt(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT CLng(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT CSng(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT CDbl(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT CByte(elapsed) FROM calendar_inputs WHERE marker=1",6},
            {"SELECT CInt(elapsed) FROM calendar_inputs WHERE marker=1",6},
            {"SELECT CDbl(offset_text) FROM calendar_inputs WHERE marker=1",13}}) {
            int actual=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(failure.first)});}catch(const linaccess::VbaRuntimeError& error){actual=error.number;}
            if(actual!=failure.second) std::cerr<<"Typed numeric scalar error actual="<<actual<<" expected="<<failure.second<<"\n";assert(actual==failure.second);
        }
        calendarPhase="typed formatting family";
        const auto formatSource=QStringLiteral("SELECT Format(offset_date,'0.00') AS date_number,Format$(enabled,'0') AS logical_number,FormatNumber(amount,2,-1,0,0) AS money_number,FormatCurrency(amount,2,-1,0,0) AS money_label,FormatPercent(amount,0,-1,0,0) AS ratio,FormatDateTime(stamp,4) AS time_label,FormatNumber(9007199254740993,offset_date,-1,0,0) AS exact_integer,Format$(elapsed,'0') AS single_number FROM calendar_inputs WHERE marker=1");
        const auto formatValues=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(formatSource),{});
        assert(formatValues.rows.size()==1 && formatValues.columnTypes==QVector<QString>(8,"TEXT"));
        // Existing native Single-to-Decimal formatting uses seven significant digits.
        const QStringList formatExpected{"2.00","-1","1.50","$1.50","150%","12:34","9007199254740993.00","16777220"};
        for(int index=0;index<8;++index) {if(formatValues.rows[0][index].toString()!=formatExpected[index]) std::cerr<<"Technical format fixture column="<<index<<" actual="<<formatValues.rows[0][index].toString().toStdString()<<"\n";assert(formatValues.rows[0][index].toString()==formatExpected[index]);}
        const auto formatFields=database->member("OpenRecordset",{linaccess::VbaValue::string(formatSource.toStdString())}).object;
        assert(formatFields->item("money_number").kind==linaccess::VbaValue::Kind::Text && formatFields->item("logical_number").text=="-1");
        int formatFieldTypeError=0;try{(void)formatFields->member("Fields",{linaccess::VbaValue::string("money_number")}).object->member("Type",{});}catch(const linaccess::VbaRuntimeError& error){formatFieldTypeError=error.number;}
        assert(formatFieldTypeError==3251);formatFields->member("Close",{});
        const auto formatFilter=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT marker FROM calendar_inputs WHERE marker=1 AND Format$(enabled,'0')='-1'"),{});
        assert(formatFilter.rows.size()==1 && formatFilter.rows[0][0].toInt()==1);
        const auto formatGroups=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT Format(offset_date,'0') AS serial,Count(*) AS tally FROM calendar_inputs GROUP BY Format(offset_date,'0') ORDER BY Format(offset_date,'0') DESC"),{});
        assert(formatGroups.rows.size()==1 && formatGroups.rows[0][0].toString()=="2" && formatGroups.rows[0][1].toInt()==2);
        const auto formatNull=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT Format(enabled,'0') FROM calendar_inputs WHERE marker=2"),{});
        assert(formatNull.rows.size()==1 && formatNull.rows[0][0].isNull());
        for(const auto& failure:std::vector<std::pair<std::string,int>>{
            {"SELECT Format$(enabled,'0') FROM calendar_inputs WHERE marker=2",94},
            {"SELECT FormatNumber(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT FormatCurrency(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT FormatPercent(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT FormatDateTime(stamp) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT Format(offset_date,0) FROM calendar_inputs WHERE marker=1",13},
            {"SELECT Format(offset_date,NULL) FROM calendar_inputs WHERE marker=1",94},
            {"SELECT FormatDateTime(stamp,5) FROM calendar_inputs WHERE marker=1",5},
            {"SELECT FormatNumber(amount,29) FROM calendar_inputs WHERE marker=1",5}}) {
            int actual=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(failure.first)});}catch(const linaccess::VbaRuntimeError& error){actual=error.number;}
            if(actual!=failure.second) std::cerr<<"Typed format error actual="<<actual<<" expected="<<failure.second<<"\n";assert(actual==failure.second);
        }
        calendarPhase="typed characters and base conversions";
        const auto characterSource=QStringLiteral("SELECT Hex(CInt(-1)),Oct(CInt(-1)),Hex(CLng(-1)),Oct(CLng(-1)),Hex(offset_date),Oct(offset_date),Space(offset_date),String(offset_date,65),Asc(enabled),AscW(enabled),Chr(offset_date),ChrW(offset_date),Hex$(CInt(-1)),Oct$(CInt(-1)),Space$(offset_date),String$(offset_date,65),Chr$(offset_date),ChrW$(offset_date),Hex$(1),String$(2,'x'),Len(offset_date),Len(enabled) FROM calendar_inputs WHERE marker=1");
        const auto characterValues=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(characterSource),{});
        assert(characterValues.rows.size()==1 && characterValues.columnTypes.size()==22);
        const QStringList characterExpected{"FFFF","177777","FFFFFFFF","37777777777","2","2","  ","AA","84","84",QString(QChar(2)),QString(QChar(2)),"FFFF","177777","  ","AA",QString(QChar(2)),QString(QChar(2)),"1","xx","8","4"};
        for(int index=0;index<22;++index) {
            assert(characterValues.rows[0][index].toString()==characterExpected[index]);
            assert(characterValues.columnTypes[index]==(index==8 || index==9 ? "INTEGER2" : index>=20 ? "INTEGER4" : "TEXT"));
        }
        const auto characterFields=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT Asc(enabled) AS code,Hex(CInt(-1)) AS word FROM calendar_inputs WHERE marker=1")}).object;
        assert(characterFields->member("Fields",{linaccess::VbaValue::string("code")}).object->member("Type",{}).asNumber()==3 && characterFields->item("word").text=="FFFF");characterFields->member("Close",{});
        const auto characterFilter=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT marker FROM calendar_inputs WHERE marker=1 AND Asc(enabled)=84 AND String$(offset_date,65)='AA'"),{});
        assert(characterFilter.rows.size()==1 && characterFilter.rows[0][0].toInt()==1);
        const auto characterGroups=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT Hex(offset_date) AS serial,Count(*) AS tally FROM calendar_inputs GROUP BY Hex(offset_date) ORDER BY Hex(offset_date) DESC"),{});
        assert(characterGroups.rows.size()==1 && characterGroups.rows[0][0].toString()=="2" && characterGroups.rows[0][1].toInt()==2);
        const auto characterNulls=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT Hex(enabled),Oct(enabled),String(offset_date,enabled),Len(stamp),LenB(stamp) FROM calendar_inputs WHERE marker=2"),{});
        assert(characterNulls.rows.size()==1);for(const auto& value:characterNulls.rows[0]) assert(value.isNull());
        for(const auto& failure:std::vector<std::pair<std::string,int>>{
            {"SELECT LenB(offset_date) FROM calendar_inputs WHERE marker=1",3251},
            {"SELECT LenB(enabled) FROM calendar_inputs WHERE marker=1",3251},
            {"SELECT Chr(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT Asc(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT Space(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT Hex$(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT Oct$(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT Space$(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT String$(offset_date,enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT Chr$(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT ChrW$(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT Space(enabled) FROM calendar_inputs WHERE marker=1",5},
            {"SELECT String(offset_date,enabled) FROM calendar_inputs WHERE marker=1",5}}) {
            int actual=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(failure.first)});}catch(const linaccess::VbaRuntimeError& error){actual=error.number;}
            if(actual!=failure.second) std::cerr<<"Typed character error actual="<<actual<<" expected="<<failure.second<<"\n";assert(actual==failure.second);
        }
        calendarPhase="typed scalar financial family";
        const auto financialSource=QStringLiteral("SELECT FV(0,offset_date,enabled) AS future,PV(0,offset_date,enabled) AS present,Pmt(0,offset_date,amount) AS payment,NPer(0,enabled,offset_date) AS periods,Rate(offset_date,enabled,offset_date,0,0,0) AS rate,SLN(offset_date,0,offset_date) AS linear,SYD(offset_date,0,offset_date,1) AS sum_years,DDB(offset_date,0,offset_date,1) AS declining,IPmt(0,1,offset_date,amount) AS interest,PPmt(0,1,offset_date,amount) AS principal,FV(0,offset_date,elapsed) AS single_future,CDbl(FV(0,offset_date,enabled)) AS nested_future FROM calendar_inputs WHERE marker=1");
        const auto financialValues=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(financialSource),{});
        assert(financialValues.rows.size()==1 && financialValues.columnTypes==QVector<QString>(12,"DOUBLE"));
        // Zero-rate annuities and two-period depreciation have independent closed forms.
        const double financialExpected[]{2,2,-0.75,2,0,1,4.0/3.0,2,0,-0.75,-33554432,2};
        for(int index=0;index<12;++index) assert(std::abs(financialValues.rows[0][index].toDouble()-financialExpected[index])<1e-10);
        const auto financialFields=database->member("OpenRecordset",{linaccess::VbaValue::string(financialSource.toStdString())}).object;
        assert(financialFields->member("Fields",{linaccess::VbaValue::string("future")}).object->member("Type",{}).asNumber()==7 && financialFields->item("payment").numericType==linaccess::VbaValue::NumericType::Double);financialFields->member("Close",{});
        const auto financialFilter=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT marker FROM calendar_inputs WHERE marker=1 AND PV(0,offset_date,enabled)=2"),{});
        assert(financialFilter.rows.size()==1 && financialFilter.rows[0][0].toInt()==1);
        const auto financialGroups=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT PV(0,offset_date,1) AS value,Count(*) AS tally FROM calendar_inputs GROUP BY PV(0,offset_date,1) ORDER BY PV(0,offset_date,1) DESC"),{});
        assert(financialGroups.rows.size()==1 && financialGroups.rows[0][0].toDouble()==-2 && financialGroups.rows[0][1].toInt()==2 && financialGroups.columnTypes[0]=="DOUBLE");
        for(const auto& failure:std::vector<std::pair<std::string,int>>{
            {"SELECT FV(0,offset_date,enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT NPer(0,enabled,offset_date) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT FV(0,offset_text,enabled) FROM calendar_inputs WHERE marker=1",13},
            {"SELECT SLN(enabled,0,offset_date) FROM calendar_inputs WHERE marker=1",3251},
            {"SELECT PV(0,offset_date,amount,0,enabled) FROM calendar_inputs WHERE marker=1",3251}}) {
            int actual=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(failure.first)});}catch(const linaccess::VbaRuntimeError& error){actual=error.number;}
            if(actual!=failure.second) std::cerr<<"Typed financial error actual="<<actual<<" expected="<<failure.second<<"\n";assert(actual==failure.second);
        }
        calendarPhase="typed color and Partition family";
        const auto colorPartition=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT RGB(offset_date,amount,marker) AS color,QBColor(offset_date) AS palette,Partition(offset_date,0,99,offset_date) AS bucket,Partition(enabled,0,99,amount) AS below FROM calendar_inputs WHERE marker=1"),{});
        assert(colorPartition.rows.size()==1 && colorPartition.columnTypes==QVector<QString>({"INTEGER4","INTEGER4","TEXT","TEXT"}));
        assert(colorPartition.rows[0][0].toInt()==66050 && colorPartition.rows[0][1].toInt()==32768 && colorPartition.rows[0][2].toString()=="  2:  3" && colorPartition.rows[0][3].toString()=="   : -1");
        const auto colorFields=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT RGB(offset_date,0,0) AS color,QBColor(offset_date) AS palette FROM calendar_inputs WHERE marker=1")}).object;
        assert(colorFields->member("Fields",{linaccess::VbaValue::string("color")}).object->member("Type",{}).asNumber()==4 && colorFields->item("palette").numericType==linaccess::VbaValue::NumericType::Long);colorFields->member("Close",{});
        const auto colorFilter=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT marker FROM calendar_inputs WHERE marker=1 AND RGB(offset_date,0,0)=2"),{});
        assert(colorFilter.rows.size()==1 && colorFilter.rows[0][0].toInt()==1);
        const auto partitionGroups=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT Partition(offset_date,0,99,offset_date) AS bucket,Count(*) AS tally FROM calendar_inputs GROUP BY Partition(offset_date,0,99,offset_date) ORDER BY Partition(offset_date,0,99,offset_date)"),{});
        assert(partitionGroups.rows.size()==1 && partitionGroups.rows[0][0].toString()=="  2:  3" && partitionGroups.rows[0][1].toInt()==2);
        const auto partitionNull=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT Partition(enabled,0,99,offset_date) FROM calendar_inputs WHERE marker=2"),{});
        assert(partitionNull.rows.size()==1 && partitionNull.rows[0][0].isNull());
        for(const auto& failure:std::vector<std::pair<std::string,int>>{
            {"SELECT RGB(enabled,0,0) FROM calendar_inputs WHERE marker=1",5},
            {"SELECT QBColor(enabled) FROM calendar_inputs WHERE marker=1",5},
            {"SELECT RGB(enabled,0,0) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT QBColor(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT RGB(offset_text,0,0) FROM calendar_inputs WHERE marker=1",13},
            {"SELECT Partition(offset_date,0,99,enabled) FROM calendar_inputs WHERE marker=1",5}}) {
            int actual=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(failure.first)});}catch(const linaccess::VbaRuntimeError& error){actual=error.number;}
            if(actual!=failure.second) std::cerr<<"Typed color/Partition error actual="<<actual<<" expected="<<failure.second<<"\n";assert(actual==failure.second);
        }
        calendarPhase="typed numeric normalization";
        const auto normalizationSource=QStringLiteral("SELECT CCur(enabled) AS logical_money,CCur(offset_date) AS date_money,CCur(elapsed) AS single_money,Round(amount,0) AS money_round,Round(marker) AS integer_round,Round(enabled) AS logical_round,Round(offset_date) AS date_round,Abs(enabled) AS positive,Int(enabled) AS logical_floor,Fix(enabled) AS logical_fix,Sgn(enabled) AS sign,Abs(amount) AS positive_money,Int(amount) AS money_floor,Fix(amount) AS money_fix,Abs(elapsed) AS single_abs,Int(offset_date) AS date_floor,Fix(offset_date) AS date_fix,Round(amount,offset_date) AS decimal_round FROM calendar_inputs WHERE marker=1");
        const auto normalizationValues=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(normalizationSource),{});
        assert(normalizationValues.rows.size()==1 && normalizationValues.columnTypes==QVector<QString>({"CURRENCY_REAL","CURRENCY_REAL","CURRENCY_REAL","CURRENCY_REAL","INTEGER2","INTEGER2","DOUBLE","INTEGER2","INTEGER2","INTEGER2","INTEGER2","CURRENCY_REAL","CURRENCY_REAL","CURRENCY_REAL","SINGLE_REAL","DOUBLE","DOUBLE","CURRENCY_REAL"}));
        const double normalizationExpected[]{-1,2,16777216,2,1,-1,2,1,-1,-1,-1,1.5,1,1,16777216,2,2,1.5};
        for(int index=0;index<18;++index) assert(normalizationValues.rows[0][index].toDouble()==normalizationExpected[index]);
        const auto normalizationFields=database->member("OpenRecordset",{linaccess::VbaValue::string(normalizationSource.toStdString())}).object;
        assert(normalizationFields->member("Fields",{linaccess::VbaValue::string("money_round")}).object->member("Type",{}).asNumber()==5 && normalizationFields->item("money_round").kind==linaccess::VbaValue::Kind::Currency);
        assert(normalizationFields->member("Fields",{linaccess::VbaValue::string("single_abs")}).object->member("Type",{}).asNumber()==6 && normalizationFields->item("single_abs").numericType==linaccess::VbaValue::NumericType::Single);normalizationFields->member("Close",{});
        const auto normalizationFilter=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT marker FROM calendar_inputs WHERE marker=1 AND Int(enabled)=-1 AND Abs(enabled)=1"),{});
        assert(normalizationFilter.rows.size()==1 && normalizationFilter.rows[0][0].toInt()==1);
        const auto normalizationGroups=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT Fix(offset_date) AS value,Count(*) AS tally FROM calendar_inputs GROUP BY Fix(offset_date) ORDER BY Fix(offset_date) DESC"),{});
        assert(normalizationGroups.rows.size()==1 && normalizationGroups.rows[0][0].toDouble()==2 && normalizationGroups.rows[0][1].toInt()==2);
        const auto normalizationNulls=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT Abs(enabled),Int(enabled),Fix(enabled),Round(amount) FROM calendar_inputs WHERE marker=2"),{});
        assert(normalizationNulls.rows.size()==1);for(const auto& value:normalizationNulls.rows[0]) assert(value.isNull());
        const auto rawAbs=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT Abs(-9007199254740993) AS exact"),{});
        assert(rawAbs.rows.size()==1 && rawAbs.rows[0][0].toLongLong()==9007199254740993LL);
        for(const auto& failure:std::vector<std::pair<std::string,int>>{
            {"SELECT Abs(CInt(-32768))",6},
            {"SELECT Abs(CLng(-2147483648))",6},
            {"SELECT Round(elapsed) FROM calendar_inputs WHERE marker=1",3251},
            {"SELECT Round(amount,enabled) FROM calendar_inputs WHERE marker=1",5},
            {"SELECT CCur(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT Sgn(enabled) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT CCur(offset_text) FROM calendar_inputs WHERE marker=1",13}}) {
            int actual=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(failure.first)});}catch(const linaccess::VbaRuntimeError& error){actual=error.number;}
            if(actual!=failure.second) std::cerr<<"Typed normalization error actual="<<actual<<" expected="<<failure.second<<"\n";assert(actual==failure.second);
        }
        calendarPhase="native SQL scalar type inspection";
        const auto inspectionSource=QStringLiteral("SELECT IsNumeric(offset_date) AS date_numeric,VarType(offset_date) AS date_type,TypeName(offset_date) AS date_name,IsNumeric(enabled) AS logical_numeric,VarType(enabled) AS logical_type,TypeName(enabled) AS logical_name,VarType(elapsed) AS single_type,TypeName(elapsed) AS single_name,VarType(amount) AS money_type,TypeName(amount) AS money_name,VarType(marker) AS integer_type,TypeName(offset_text) AS text_name,IsNumeric(offset_text) AS text_numeric,VarType(Round(amount)) AS rounded_type,VarType(CByte(1)) AS byte_type,VarType(CLng(1)) AS long_type,VarType(CDbl(1)) AS double_type,TypeName((True)) AS literal_name,VarType((False)) AS literal_type FROM calendar_inputs WHERE marker=1");
        const auto inspection=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(inspectionSource),{});
        assert(inspection.rows.size()==1 && inspection.columnTypes==QVector<QString>({"BOOLEAN","INTEGER2","TEXT","BOOLEAN","INTEGER2","TEXT","INTEGER2","TEXT","INTEGER2","TEXT","INTEGER2","TEXT","BOOLEAN","INTEGER2","INTEGER2","INTEGER2","INTEGER2","TEXT","INTEGER2"}));
        const QStringList inspectionExpected{"0","7","Date","-1","11","Boolean","4","Single","6","Currency","2","String","0","6","17","3","5","Boolean","11"};
        for(int index=0;index<19;++index) assert(inspection.rows[0][index].toString()==inspectionExpected[index]);
        const auto inspectionFields=database->member("OpenRecordset",{linaccess::VbaValue::string(inspectionSource.toStdString())}).object;
        assert(inspectionFields->member("Fields",{linaccess::VbaValue::string("date_numeric")}).object->member("Type",{}).asNumber()==1 && inspectionFields->item("date_numeric").kind==linaccess::VbaValue::Kind::Boolean);
        assert(inspectionFields->member("Fields",{linaccess::VbaValue::string("date_type")}).object->member("Type",{}).asNumber()==3 && inspectionFields->item("money_name").text=="Currency");inspectionFields->member("Close",{});
        const auto inspectionFilter=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT marker FROM calendar_inputs WHERE VarType(enabled)=11 AND IsNumeric(enabled)"),{});
        assert(inspectionFilter.rows.size()==1 && inspectionFilter.rows[0][0].toInt()==1);
        const auto inspectionGroups=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT TypeName(offset_date) AS kind,Count(*) AS tally FROM calendar_inputs GROUP BY TypeName(offset_date) ORDER BY TypeName(offset_date)"),{});
        assert(inspectionGroups.rows.size()==1 && inspectionGroups.rows[0][0].toString()=="Date" && inspectionGroups.rows[0][1].toInt()==2);
        const auto inspectionNulls=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT IsNumeric(enabled),VarType(enabled),TypeName(enabled),IsNumeric('1.5'),TypeName('x') FROM calendar_inputs WHERE marker=2"),{});
        assert(inspectionNulls.rows.size()==1 && inspectionNulls.rows[0][0].toInt()==0 && inspectionNulls.rows[0][1].toInt()==1 && inspectionNulls.rows[0][2].toString()=="Null" && inspectionNulls.rows[0][3].toInt()==-1 && inspectionNulls.rows[0][4].toString()=="String");
        for(const auto& failure:std::vector<std::pair<std::string,int>>{{"SELECT VarType(1,2)",450},{"SELECT TypeName()",450},{"SELECT IsNumeric()",450}}) {
            int actual=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(failure.first)});}catch(const linaccess::VbaRuntimeError& error){actual=error.number;}
            if(actual!=failure.second) std::cerr<<"SQL inspection error actual="<<actual<<" expected="<<failure.second<<"\n";assert(actual==failure.second);
        }
        calendarPhase="native SQL Boolean expressions";
        const auto booleanSource=QStringLiteral("SELECT enabled And True AS conjunction,enabled Or False AS disjunction,enabled Xor True AS exclusive,enabled Eqv True AS equivalent,enabled Imp False AS implication,Not enabled AS inverted,Not(enabled=False) AS inverted_comparison,1=1 AS same,1<>1 AS different,(2<3) And (3>2) AS comparisons,True Or False And False AS and_priority,False Imp True Eqv False AS imp_priority,True Xor True Or True AS xor_priority,Not True=False AS not_priority,enabled=True AS logical_same,enabled<>False AS logical_different,enabled<False AS logical_less,enabled>=True AS logical_ge FROM calendar_inputs WHERE marker=1");
        const auto booleanValues=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(booleanSource),{});
        assert(booleanValues.rows.size()==1 && booleanValues.columnTypes==QVector<QString>(18,"BOOLEAN"));
        const int booleanExpected[]{-1,-1,0,-1,0,0,-1,-1,0,-1,-1,-1,0,-1,-1,-1,-1,-1};
        for(int index=0;index<18;++index) assert(booleanValues.rows[0][index].toInt()==booleanExpected[index]);
        const auto booleanFields=database->member("OpenRecordset",{linaccess::VbaValue::string(booleanSource.toStdString())}).object;
        assert(booleanFields->member("Fields",{linaccess::VbaValue::string("conjunction")}).object->member("Type",{}).asNumber()==1 && booleanFields->item("same").kind==linaccess::VbaValue::Kind::Boolean && booleanFields->item("same").boolean);booleanFields->member("Close",{});
        const auto booleanNulls=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT Null And False,Null And True,Null Or False,Null Or True,Not Null,Null Xor True FROM calendar_inputs WHERE marker=1"),{});
        assert(booleanNulls.rows.size()==1 && booleanNulls.columnTypes==QVector<QString>(6,"BOOLEAN"));
        assert(booleanNulls.rows[0][0].toInt()==0 && booleanNulls.rows[0][1].isNull() && booleanNulls.rows[0][2].isNull() && booleanNulls.rows[0][3].toInt()==-1 && booleanNulls.rows[0][4].isNull() && booleanNulls.rows[0][5].isNull());
        const auto booleanFilter=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT marker FROM calendar_inputs WHERE enabled=True And Not(enabled=False) And marker=1"),{});
        assert(booleanFilter.rows.size()==1 && booleanFilter.rows[0][0].toInt()==1);
        const auto booleanXorFilter=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT marker FROM calendar_inputs WHERE enabled Xor False"),{});
        assert(booleanXorFilter.rows.size()==1 && booleanXorFilter.rows[0][0].toInt()==1);
        const auto booleanOrder=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT marker FROM calendar_inputs ORDER BY marker=1"),{});
        assert(booleanOrder.rows.size()==2 && booleanOrder.rows[0][0].toInt()==1 && booleanOrder.rows[1][0].toInt()==2);
        const auto booleanGroups=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT offset_date=#1900-01-01# And True AS matching,Count(*) AS tally FROM calendar_inputs GROUP BY offset_date=#1900-01-01# And True ORDER BY offset_date=#1900-01-01# And True"),{});
        assert(booleanGroups.rows.size()==1 && booleanGroups.columnTypes[0]=="BOOLEAN" && booleanGroups.rows[0][0].toInt()==-1 && booleanGroups.rows[0][1].toInt()==2);
        const auto unknownComparison=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT 1=Null,Not(1=Null),(1=Null) Or True"),{});
        assert(unknownComparison.rows.size()==1 && unknownComparison.columnTypes==QVector<QString>(3,"BOOLEAN") && unknownComparison.rows[0][0].isNull() && unknownComparison.rows[0][1].isNull() && unknownComparison.rows[0][2].toInt()==-1);
        const auto booleanInspection=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT VarType(1=1),TypeName(Not(True=False))"),{});
        assert(booleanInspection.rows.size()==1 && booleanInspection.rows[0][0].toInt()==11 && booleanInspection.rows[0][1].toString()=="Boolean");
        calendarPhase="complete primitive Boolean result family";
        const auto primitiveSource=QStringLiteral("SELECT offset_text Like '1900*',offset_text Not Like 'x*',marker In(1,2),marker Not In(2,3),marker Between 0 And 1,marker Not Between 2 And 3,stamp Is Null,stamp Is Not Null,Not(stamp Is Null),Not stamp Is Null,marker Between 0 And 2 And marker=1,marker Not Between 2 And 3 Or marker=2,TypeName(enabled) Not Like 'D*',marker In(CInt(offset_date),Abs(enabled)),marker Between Abs(enabled) And CInt(offset_date),VarType(stamp Is Not Null) FROM calendar_inputs WHERE marker=1");
        const auto primitives=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(primitiveSource),{});
        auto primitiveTypes=QVector<QString>(16,"BOOLEAN");primitiveTypes[15]="INTEGER2";
        assert(primitives.rows.size()==1 && primitives.columnTypes==primitiveTypes);
        const int primitiveExpected[]{-1,-1,-1,-1,-1,-1,0,-1,-1,-1,-1,-1,-1,-1,-1,11};
        for(int index=0;index<16;++index) assert(primitives.rows[0][index].toInt()==primitiveExpected[index]);
        const auto primitiveNulls=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT stamp Like 'x*',stamp Not Like 'x*',marker In(Null,3),marker Not In(Null,3),marker Between Null And 3,marker Not Between Null And 3,stamp Is Null,stamp Is Not Null,Not stamp Is Not Null FROM calendar_inputs WHERE marker=2"),{});
        assert(primitiveNulls.rows.size()==1 && primitiveNulls.columnTypes==QVector<QString>(9,"BOOLEAN"));
        for(int index=0;index<6;++index) assert(primitiveNulls.rows[0][index].isNull());
        assert(primitiveNulls.rows[0][6].toInt()==-1 && primitiveNulls.rows[0][7].toInt()==0 && primitiveNulls.rows[0][8].toInt()==-1);
        const auto primitiveFilter=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT marker FROM calendar_inputs WHERE marker Between 1 And 2 And stamp Is Not Null And TypeName(enabled) Not Like 'D*' And marker In(CInt(offset_date),Abs(enabled))"),{});
        assert(primitiveFilter.rows.size()==1 && primitiveFilter.rows[0][0].toInt()==1);
        const auto primitiveOrder=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT marker FROM calendar_inputs ORDER BY stamp Is Null"),{});
        assert(primitiveOrder.rows.size()==2 && primitiveOrder.rows[0][0].toInt()==2 && primitiveOrder.rows[1][0].toInt()==1);
        const auto primitiveGroups=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT marker In(1,2) AS member,Count(*) AS tally FROM calendar_inputs GROUP BY marker In(1,2) ORDER BY marker In(1,2)"),{});
        assert(primitiveGroups.rows.size()==1 && primitiveGroups.rows[0][0].toInt()==-1 && primitiveGroups.rows[0][1].toInt()==2 && primitiveGroups.columnTypes[0]=="BOOLEAN");
        const auto primitiveFields=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT stamp Is Not Null AS present,marker Between 1 And 2 AS bounded FROM calendar_inputs WHERE marker=1")}).object;
        assert(primitiveFields->member("Fields",{linaccess::VbaValue::string("present")}).object->member("Type",{}).asNumber()==1 && primitiveFields->item("bounded").kind==linaccess::VbaValue::Kind::Boolean && primitiveFields->item("bounded").boolean);primitiveFields->member("Close",{});
        calendarPhase="Jet SQL literal LIKE digit and character classes";
        const auto masks=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT 'A9' Like '[a-z]#','A9' Not Like '[A-Z]#','b7' Like '[!a]#','a7' Like '[!a]#','[' Like '[[]',']' Like ']', 'a%1' Like '[a] %#','a%1' Like '[a]%#', 'a_1' Like '[a]_#', '4' Like '#', 'x' Like '#',Null Like '#',Null Not Like '#',Not('m' Like '[a-l]')"),{});
        assert(masks.rows.size()==1 && masks.columnTypes==QVector<QString>(14,"BOOLEAN"));
        const int maskExpected[]{-1,0,-1,0,-1,-1,0,-1,-1,-1,0,0,0,-1};
        for(int i=0;i<14;++i) if(i==11 || i==12) assert(masks.rows[0][i].isNull());else assert(masks.rows[0][i].toInt()==maskExpected[i]);
        assert(sql.exec("CREATE TABLE like_class_fixture(id INTEGER PRIMARY KEY, label TEXT, marker INTEGER)"));
        assert(sql.exec("INSERT INTO like_class_fixture VALUES(1,'A9',0),(2,'a0',0),(3,'b3',0),(4,'aX',0),(5,'b%',0),(6,NULL,0)"));sql.finish();
        const auto classWhere=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT id FROM like_class_fixture WHERE label Like '[a-b]#' ORDER BY id"),{});
        assert(classWhere.rows.size()==3 && classWhere.rows[0][0].toInt()==1 && classWhere.rows[1][0].toInt()==2 && classWhere.rows[2][0].toInt()==3);
        const auto classNot=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT id FROM like_class_fixture WHERE label Not Like '[a-b]#' ORDER BY id"),{});
        assert(classNot.rows.size()==2 && classNot.rows[0][0].toInt()==4 && classNot.rows[1][0].toInt()==5);
        database->member("Execute",{linaccess::VbaValue::string("UPDATE like_class_fixture SET marker=1 WHERE label Like '[a-b]#'")});
        assert(database->member("RecordsAffected",{}).asNumber()==3);
        assert(sql.exec("SELECT SUM(marker) FROM like_class_fixture") && sql.next() && sql.value(0).toInt()==3);sql.finish();
        int invalidMask=0;try {(void)linaccess::compileAccessQuery("SELECT id FROM like_class_fixture WHERE label Like '[z-a]' AND id=999");}catch(const linaccess::VbaRuntimeError& error){invalidMask=error.number;}assert(invalidMask==93);
        const auto boundMaskPlan=linaccess::compileAccessQuery("PARAMETERS mask Text; SELECT label Like mask AS matched,label Not Like mask AS refused FROM like_class_fixture WHERE id=1");
        const auto boundMask=linaccess::executeAccessQueryPlan(db,boundMaskPlan,linaccess::bindAccessQueryParameters(boundMaskPlan,{{"mask","[a-b]#"}}));
        assert(boundMask.rows.size()==1 && boundMask.columnTypes==QVector<QString>(2,"BOOLEAN") && boundMask.rows[0][0].toInt()==-1 && boundMask.rows[0][1].toInt()==0);
        const auto nullMask=linaccess::executeAccessQueryPlan(db,boundMaskPlan,linaccess::bindAccessQueryParameters(boundMaskPlan,{{"mask",QVariant{}}}));
        assert(nullMask.rows.size()==1 && nullMask.rows[0][0].isNull() && nullMask.rows[0][1].isNull());
        assert(sql.exec("DROP TABLE like_class_fixture"));sql.finish();
        calendarPhase="native SQL value state predicates";
        const auto stateSource=QStringLiteral("SELECT IsNull(stamp) AS missing,IsNull(enabled) AS logical_missing,IsEmpty(stamp) AS date_empty,IsEmpty(enabled) AS logical_empty,IsError(stamp) AS date_error,IsError(enabled) AS logical_error,IsNull(Null) AS literal_missing,IsEmpty(Null) AS null_empty,IsError(Null) AS null_error,IsEmpty('') AS text_empty,VarType(IsNull(stamp)) AS state_type,TypeName(IsError(amount)) AS state_name FROM calendar_inputs WHERE marker=1");
        const auto states=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(stateSource),{});
        auto stateTypes=QVector<QString>(12,"BOOLEAN");stateTypes[10]="INTEGER2";stateTypes[11]="TEXT";
        assert(states.rows.size()==1 && states.columnTypes==stateTypes);
        for(int index=0;index<10;++index) assert(states.rows[0][index].toInt()==(index==6 ? -1 : 0));
        assert(states.rows[0][10].toInt()==11 && states.rows[0][11].toString()=="Boolean");
        const auto stateNull=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT IsNull(stamp),IsNull(enabled),IsEmpty(stamp),IsError(stamp) FROM calendar_inputs WHERE marker=2"),{});
        assert(stateNull.rows.size()==1 && stateNull.rows[0][0].toInt()==-1 && stateNull.rows[0][1].toInt()==-1 && stateNull.rows[0][2].toInt()==0 && stateNull.rows[0][3].toInt()==0);
        const auto stateFilter=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT marker FROM calendar_inputs WHERE IsNull(stamp) And Not IsEmpty(stamp)"),{});
        assert(stateFilter.rows.size()==1 && stateFilter.rows[0][0].toInt()==2);
        const auto stateGroups=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT IsNull(stamp) AS missing,Count(*) AS tally FROM calendar_inputs GROUP BY IsNull(stamp) ORDER BY IsNull(stamp)"),{});
        assert(stateGroups.rows.size()==2 && stateGroups.rows[0][0].toInt()==-1 && stateGroups.rows[1][0].toInt()==0 && stateGroups.rows[0][1].toInt()==1 && stateGroups.rows[1][1].toInt()==1);
        const auto stateFields=database->member("OpenRecordset",{linaccess::VbaValue::string(stateSource.toStdString())}).object;
        assert(stateFields->member("Fields",{linaccess::VbaValue::string("missing")}).object->member("Type",{}).asNumber()==1 && stateFields->item("date_error").kind==linaccess::VbaValue::Kind::Boolean && !stateFields->item("date_error").boolean);stateFields->member("Close",{});
        for(const auto& failure:std::vector<std::pair<std::string,int>>{{"SELECT IsNull()",450},{"SELECT IsEmpty(1,2)",450},{"SELECT IsError()",450},{"SELECT IsError(1/0)",11}}) {
            int actual=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(failure.first)});}catch(const linaccess::VbaRuntimeError& error){actual=error.number;}
            if(actual!=failure.second) std::cerr<<"SQL value-state error actual="<<actual<<" expected="<<failure.second<<"\n";assert(actual==failure.second);
        }
        calendarPhase="native SQL Nz fallback block";
        const auto nzSource=QStringLiteral("SELECT Nz(stamp,#2000-01-01#) AS stamp_value,Nz(enabled,False) AS logical_value,Nz(amount,CCur(0)) AS money_value,Nz(elapsed,CSng(0)) AS single_value,Nz(marker,CInt(0)) AS integer_value,Nz(stamp,Null) AS nullable_stamp,Nz(Null,enabled) AS nullable_flag,Nz(Null,TypeName(stamp)) AS state_name,Nz(Null) AS default_text,Nz('') AS blank,Nz('x') AS retained,VarType(Nz(enabled,False)) AS logical_type,TypeName(Nz(stamp,Null)) AS nullable_name,Nz(Null,CCur('0.0001')) AS tiny FROM calendar_inputs ORDER BY marker");
        const auto nzValues=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(nzSource),{});
        assert(nzValues.rows.size()==2 && nzValues.columnTypes==QVector<QString>({"DATETIME","BOOLEAN","CURRENCY_REAL","SINGLE_REAL","INTEGER2","DATETIME","BOOLEAN","TEXT","TEXT","TEXT","TEXT","INTEGER2","TEXT","CURRENCY_REAL"}));
        assert(nzValues.rows[0][0].toString()=="2024-02-28 12:34:56" && nzValues.rows[1][0].toString()=="2000-01-01 00:00:00");
        assert(nzValues.rows[0][1].toInt()==-1 && nzValues.rows[1][1].toInt()==0 && nzValues.rows[0][2].toDouble()==1.5 && nzValues.rows[1][2].toDouble()==0);
        assert(nzValues.rows[0][3].toDouble()==16777216 && nzValues.rows[1][3].toDouble()==0 && nzValues.rows[0][4].toInt()==1 && nzValues.rows[1][4].toInt()==2);
        assert(nzValues.rows[0][5].toString()=="2024-02-28 12:34:56" && nzValues.rows[1][5].isNull() && nzValues.rows[0][6].toInt()==-1 && nzValues.rows[1][6].isNull());
        for(int row=0;row<2;++row) {
            assert(nzValues.rows[row][7].toString()==(row==0 ? "Date" : "Null"));
            assert(!nzValues.rows[row][8].isNull() && nzValues.rows[row][8].toString().isEmpty() && !nzValues.rows[row][9].isNull() && nzValues.rows[row][9].toString().isEmpty() && nzValues.rows[row][10].toString()=="x");
            assert(nzValues.rows[row][11].toInt()==11 && nzValues.rows[row][12].toString()==(row==0 ? "Date" : "Null") && linaccess::qtFieldValue(nzValues.rows[row][13],"CURRENCY_REAL").currencyUnits==1);
        }
        const auto nzFields=database->member("OpenRecordset",{linaccess::VbaValue::string(nzSource.toStdString())}).object;
        assert(nzFields->member("Fields",{linaccess::VbaValue::string("stamp_value")}).object->member("Type",{}).asNumber()==8 && nzFields->item("stamp_value").kind==linaccess::VbaValue::Kind::Date);
        assert(nzFields->member("Fields",{linaccess::VbaValue::string("money_value")}).object->member("Type",{}).asNumber()==5 && nzFields->item("single_value").numericType==linaccess::VbaValue::NumericType::Single);nzFields->member("Close",{});
        const auto nzFilter=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT marker FROM calendar_inputs WHERE Nz(enabled,False)=True"),{});
        assert(nzFilter.rows.size()==1 && nzFilter.rows[0][0].toInt()==1);
        const auto nzGroups=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT Nz(stamp,#2000-01-01#) AS stamp_value,Count(*) AS tally FROM calendar_inputs GROUP BY Nz(stamp,#2000-01-01#) ORDER BY Nz(stamp,#2000-01-01#) DESC"),{});
        assert(nzGroups.rows.size()==2 && nzGroups.columnTypes[0]=="DATETIME" && nzGroups.rows[0][0].toString()=="2024-02-28 12:34:56" && nzGroups.rows[1][0].toString()=="2000-01-01 00:00:00");
        const auto nzMixed=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT Nz(stamp) AS mixed FROM calendar_inputs ORDER BY marker"),{});
        assert(nzMixed.rows.size()==2 && nzMixed.columnTypes[0].isEmpty() && nzMixed.rows[0][0].toString()=="2024-02-28 12:34:56" && !nzMixed.rows[1][0].isNull() && nzMixed.rows[1][0].toString().isEmpty());
        for(const auto& failure:std::vector<std::pair<std::string,int>>{{"SELECT Nz()",450},{"SELECT Nz(1,2,3)",450},{"SELECT Nz(1,1/0)",11}}) {
            int actual=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(failure.first)});}catch(const linaccess::VbaRuntimeError& error){actual=error.number;}
            if(actual!=failure.second) std::cerr<<"SQL Nz error actual="<<actual<<" expected="<<failure.second<<"\n";assert(actual==failure.second);
        }
        const auto normalizedAgain=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT linaccess_jet_boolean_result(linaccess_jet_boolean_result(1)),linaccess_jet_boolean_result(-1),linaccess_jet_boolean_result(Null)"),{});
        assert(normalizedAgain.rows.size()==1 && normalizedAgain.rows[0][0].toInt()==-1 && normalizedAgain.rows[0][1].toInt()==-1 && normalizedAgain.rows[0][2].isNull());
        calendarPhase="native SQL conditional branch family";
        const auto conditionalSource=QStringLiteral("SELECT IIf(enabled,stamp,#2000-01-01#) AS stamp_value,IIf(offset_date,amount,CCur(0)) AS money_value,Choose(offset_date,stamp,#2000-01-01#) AS chosen_stamp,Choose(offset_date,True,False) AS chosen_flag,Switch(IsNull(stamp),#2000-01-01#,True,stamp) AS switched_stamp,Switch(True,enabled,False,False) AS nullable_flag,IIf(True,elapsed,CSng(0)) AS single_value,Choose(offset_date,CInt(10),CInt(20)) AS integer_value,Switch(False,CCur(1),True,amount) AS switched_money,VarType(IIf(enabled,True,False)) AS logical_type,TypeName(Choose(offset_date,stamp,#2000-01-01#)) AS chosen_name,IIf(offset_date,'yes','no') AS date_condition FROM calendar_inputs ORDER BY marker");
        const auto conditionals=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(conditionalSource),{});
        assert(conditionals.rows.size()==2 && conditionals.columnTypes==QVector<QString>({"DATETIME","CURRENCY_REAL","DATETIME","BOOLEAN","DATETIME","BOOLEAN","SINGLE_REAL","INTEGER2","CURRENCY_REAL","INTEGER2","TEXT","TEXT"}));
        for(int row=0;row<2;++row) {
            assert(conditionals.rows[row][0].toString()==(row==0 ? "2024-02-28 12:34:56" : "2000-01-01 00:00:00"));
            assert(conditionals.rows[row][2].toString()=="2000-01-01 00:00:00" && conditionals.rows[row][3].toInt()==0 && conditionals.rows[row][4].toString()==(row==0 ? "2024-02-28 12:34:56" : "2000-01-01 00:00:00"));
            assert(conditionals.rows[row][7].toInt()==20 && conditionals.rows[row][9].toInt()==11 && conditionals.rows[row][10].toString()=="Date" && conditionals.rows[row][11].toString()=="yes");
        }
        assert(conditionals.rows[0][1].toDouble()==1.5 && conditionals.rows[1][1].isNull() && conditionals.rows[0][5].toInt()==-1 && conditionals.rows[1][5].isNull());
        assert(conditionals.rows[0][6].toDouble()==16777216 && conditionals.rows[1][6].isNull() && conditionals.rows[0][8].toDouble()==1.5 && conditionals.rows[1][8].isNull());
        const auto conditionalFields=database->member("OpenRecordset",{linaccess::VbaValue::string(conditionalSource.toStdString())}).object;
        assert(conditionalFields->member("Fields",{linaccess::VbaValue::string("stamp_value")}).object->member("Type",{}).asNumber()==8 && conditionalFields->item("stamp_value").kind==linaccess::VbaValue::Kind::Date);
        assert(conditionalFields->member("Fields",{linaccess::VbaValue::string("money_value")}).object->member("Type",{}).asNumber()==5 && conditionalFields->item("single_value").numericType==linaccess::VbaValue::NumericType::Single);conditionalFields->member("Close",{});
        const auto conditionalFilter=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT marker FROM calendar_inputs WHERE IIf(enabled,True,False)=True"),{});
        assert(conditionalFilter.rows.size()==1 && conditionalFilter.rows[0][0].toInt()==1);
        const auto conditionalGroups=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT IIf(IsNull(stamp),#2000-01-01#,stamp) AS stamp_value,Count(*) AS tally FROM calendar_inputs GROUP BY IIf(IsNull(stamp),#2000-01-01#,stamp) ORDER BY IIf(IsNull(stamp),#2000-01-01#,stamp) DESC"),{});
        assert(conditionalGroups.rows.size()==2 && conditionalGroups.columnTypes[0]=="DATETIME" && conditionalGroups.rows[0][0].toString()=="2024-02-28 12:34:56" && conditionalGroups.rows[1][0].toString()=="2000-01-01 00:00:00");
        const auto conditionalNulls=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT IIf(Null,CInt(1),CInt(2)),Choose(0,CInt(1),CInt(2)),Switch(False,CInt(1),False,CInt(2)),Choose(True,CInt(1),CInt(2)),IIf(True,9007199254740993,0),Switch(Null,CInt(1),True,CInt(2))"),{});
        assert(conditionalNulls.rows.size()==1 && conditionalNulls.rows[0][0].toInt()==2 && conditionalNulls.rows[0][1].isNull() && conditionalNulls.rows[0][2].isNull() && conditionalNulls.rows[0][3].isNull() && conditionalNulls.rows[0][4].toLongLong()==9007199254740993LL && conditionalNulls.rows[0][5].toInt()==2);
        for(const auto& failure:std::vector<std::pair<std::string,int>>{{"SELECT IIf(True,1)",450},{"SELECT Choose(1)",450},{"SELECT Switch(True,1,False)",450},{"SELECT IIf(True,1,1/0)",11},{"SELECT Choose(1,1,1/0)",11},{"SELECT Switch(True,1,False,1/0)",11}}) {
            int actual=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(failure.first)});}catch(const linaccess::VbaRuntimeError& error){actual=error.number;}
            if(actual!=failure.second) std::cerr<<"SQL conditional error actual="<<actual<<" expected="<<failure.second<<"\n";assert(actual==failure.second);
        }
        calendarPhase="native CVDate compatibility alias";
        const auto cvSource=QStringLiteral("SELECT CVDate(stamp) AS stored_date,CVDate(offset_date) AS offset_date,CVDate(enabled) AS logical_date,CVDate(amount) AS money_date,CVDate(-0.25) AS negative_date,VarType(CVDate(stamp)) AS subtype FROM calendar_inputs WHERE marker=1");
        const auto cvValues=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(cvSource),{});
        assert(cvValues.rows.size()==1 && cvValues.columnTypes==QVector<QString>({"DATETIME","DATETIME","DATETIME","DATETIME","DATETIME","INTEGER2"}));
        assert(cvValues.rows[0][0].toString()=="2024-02-28 12:34:56" && cvValues.rows[0][1].toString()=="1900-01-01 00:00:00" && cvValues.rows[0][2].toString()=="1899-12-29 00:00:00" && cvValues.rows[0][3].toString()=="1899-12-31 12:00:00" && cvValues.rows[0][4].toString()=="1899-12-30 06:00:00" && cvValues.rows[0][5].toInt()==7);
        const auto cvFields=database->member("OpenRecordset",{linaccess::VbaValue::string(cvSource.toStdString())}).object;assert(cvFields->member("Fields",{linaccess::VbaValue::string("stored_date")}).object->member("Type",{}).asNumber()==8 && cvFields->item("stored_date").kind==linaccess::VbaValue::Kind::Date);cvFields->member("Close",{});
        int cvNull=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT CVDate(stamp) FROM calendar_inputs WHERE marker=2")});}catch(const linaccess::VbaRuntimeError& failure){cvNull=failure.number;}assert(cvNull==94);
        calendarPhase="native typed IN and BETWEEN predicates";
        const auto typedPredicateSource=QStringLiteral("SELECT enabled IN(True) AS flag_match,enabled BETWEEN True AND False AS flag_range,elapsed IN(CSng(16777216)) AS single_match,stamp IN(#2024-02-28 12:34:56#,Null) AS date_match,amount IN(CCur(1.5)) AS currency_match,stamp BETWEEN #2030-01-01# AND Null AS unknown_range FROM calendar_inputs ORDER BY marker");
        const auto typedPredicates=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(typedPredicateSource),{});assert(typedPredicates.rows.size()==2 && typedPredicates.columnTypes==QVector<QString>({"BOOLEAN","BOOLEAN","BOOLEAN","BOOLEAN","BOOLEAN","BOOLEAN"}));
        for(int column=0;column<5;++column) assert(typedPredicates.rows[0][column].toInt()==-1);assert(typedPredicates.rows[0][5].isNull());for(int column=0;column<6;++column) assert(typedPredicates.rows[1][column].isNull());
        const auto typedPredicateFilter=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT marker FROM calendar_inputs WHERE enabled IN(True) AND elapsed BETWEEN CSng(16777216) AND CSng(16777216)"),{});assert(typedPredicateFilter.rows.size()==1 && typedPredicateFilter.rows[0][0].toInt()==1);
        const auto negativeDateRange=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT CVDate(-1.5) BETWEEN CVDate(-1.75) AND CVDate(-1.25) AS native_date_order"),{});assert(negativeDateRange.rows[0][0].toInt()==-1);
        const auto typedPredicateFields=database->member("OpenRecordset",{linaccess::VbaValue::string(typedPredicateSource.toStdString())}).object;assert(typedPredicateFields->item("flag_match").kind==linaccess::VbaValue::Kind::Boolean && typedPredicateFields->member("Fields",{linaccess::VbaValue::string("flag_match")}).object->member("Type",{}).asNumber()==1);typedPredicateFields->member("Close",{});
        for(const auto& refused:std::vector<std::string>{"SELECT CVDate(1) IN(CInt(1))","SELECT CBool(True) BETWEEN CInt(1) AND CInt(0)"}) {int code=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(refused)});}catch(const linaccess::VbaRuntimeError& failure){code=failure.number;}assert(code==3251);}
        calendarPhase="proven native computed aliases";
        const auto nativeAliasSource=QStringLiteral("SELECT CVar(stamp) AS converted_date,Year(converted_date) AS date_year,CVar(enabled) AS converted_flag,VarType(converted_flag) AS flag_type,CVar(elapsed) AS converted_single,VarType(converted_single) AS single_type,CVar(amount) AS converted_money,VarType(converted_money) AS money_type FROM calendar_inputs WHERE converted_flag IN(True) AND converted_date BETWEEN #2024-01-01# AND #2024-12-31# ORDER BY converted_date");
        const auto nativeAliases=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(nativeAliasSource),{});assert(nativeAliases.rows.size()==1 && nativeAliases.columnTypes==QVector<QString>({"DATETIME","INTEGER2","BOOLEAN","INTEGER2","SINGLE_REAL","INTEGER2","CURRENCY_REAL","INTEGER2"}));assert(nativeAliases.rows[0][1].toInt()==2024 && nativeAliases.rows[0][2].toInt()==-1 && nativeAliases.rows[0][3].toInt()==11 && nativeAliases.rows[0][4].toDouble()==16777216 && nativeAliases.rows[0][5].toInt()==4 && nativeAliases.rows[0][6].toDouble()==1.5 && nativeAliases.rows[0][7].toInt()==6);
        const auto nativeAliasFields=database->member("OpenRecordset",{linaccess::VbaValue::string(nativeAliasSource.toStdString())}).object;assert(nativeAliasFields->item("converted_date").kind==linaccess::VbaValue::Kind::Date && nativeAliasFields->item("converted_flag").kind==linaccess::VbaValue::Kind::Boolean && nativeAliasFields->item("converted_single").numericType==linaccess::VbaValue::NumericType::Single && nativeAliasFields->item("converted_money").kind==linaccess::VbaValue::Kind::Currency);nativeAliasFields->member("Close",{});
        const auto sourceShadowAlias=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT CVar(marker) AS marker FROM calendar_inputs WHERE marker=1"),{});assert(sourceShadowAlias.rows.size()==1 && sourceShadowAlias.rows[0][0].toInt()==1);
        calendarPhase="typed physical action expressions";
        assert(sql.exec("CREATE TABLE native_action_probe(id INTEGER4,stamp DATETIME,enabled BOOLEAN,sample SINGLE_REAL,amount CURRENCY_REAL,label TEXT)"));
        assert(sql.exec("INSERT INTO native_action_probe VALUES(1,'2024-02-28 12:34:56',-1,1.5,1.5,'before'),(2,NULL,0,NULL,NULL,'unchanged')"));sql.finish();
        database->member("Execute",{linaccess::VbaValue::string("UPDATE native_action_probe AS p SET label=CStr(VarType(p.enabled)),stamp=DateAdd('d',1,p.stamp),sample=p.sample+CSng(0.25),amount=p.amount+CCur('0.0001') WHERE p.enabled=True AND Year(p.stamp)=2024")});
        assert(sql.exec("SELECT label,stamp,sample,amount FROM native_action_probe WHERE id=1") && sql.next() && sql.value(0).toString()=="11" && sql.value(1).toString()=="2024-02-29 12:34:56" && sql.value(2).toDouble()==1.75 && linaccess::qtFieldValue(sql.value(3),"CURRENCY_REAL").asText()=="1.5001");sql.finish();
        int actionDateMix=0;try {database->member("Execute",{linaccess::VbaValue::string("DELETE FROM native_action_probe WHERE stamp>1")});}catch(const linaccess::VbaRuntimeError& failure) {actionDateMix=failure.number;}assert(actionDateMix==3251);
        database->member("Execute",{linaccess::VbaValue::string("DELETE * FROM native_action_probe AS p WHERE VarType(p.stamp)=7 AND p.enabled=True AND p.sample BETWEEN CSng(1) AND CSng(2)")});
        assert(sql.exec("SELECT id,label FROM native_action_probe") && sql.next() && sql.value(0).toInt()==2 && sql.value(1).toString()=="unchanged" && !sql.next());sql.finish();
        assert(sql.exec("CREATE TABLE delete_star_text(value TEXT)"));assert(sql.exec("INSERT INTO delete_star_text VALUES('keep'),('remove')"));sql.finish();
        database->member("Execute",{linaccess::VbaValue::string("DELETE * FROM delete_star_text WHERE value='remove'")});assert(sql.exec("SELECT value FROM delete_star_text") && sql.next() && sql.value(0).toString()=="keep" && !sql.next());sql.finish();
        calendarPhase="typed native DAO Find criteria";
        const auto typedFind=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT marker,stamp,enabled,elapsed,amount FROM calendar_inputs ORDER BY marker")}).object;
        const auto typedFindCriteria=linaccess::VbaValue::string("enabled=True AND elapsed IN(CSng(16777216)) AND amount=CCur(1.5) AND stamp BETWEEN #2024-01-01# AND #2024-12-31#");
        typedFind->member("FindLast",{typedFindCriteria});assert(!typedFind->member("NoMatch",{}).truthy() && typedFind->item("marker").asNumber()==1);
        typedFind->member("FindNext",{typedFindCriteria});assert(typedFind->member("NoMatch",{}).truthy() && typedFind->member("EOF",{}).truthy());
        typedFind->member("FindPrevious",{typedFindCriteria});assert(!typedFind->member("NoMatch",{}).truthy() && typedFind->item("marker").asNumber()==1);typedFind->member("Close",{});
        const auto typedSnapshotSource=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT marker,stamp,enabled,elapsed,amount FROM calendar_inputs ORDER BY marker")}).object;typedSnapshotSource->assign("Filter",linaccess::VbaValue::string("enabled IN(True) AND elapsed IN(CSng(16777216))"));const auto typedSnapshot=typedSnapshotSource->member("OpenRecordset",{linaccess::VbaValue::numeric(4)}).object;assert(typedSnapshot->member("RecordCount",{}).asNumber()==1 && typedSnapshot->item("marker").asNumber()==1 && typedSnapshot->item("enabled").kind==linaccess::VbaValue::Kind::Boolean && typedSnapshot->item("elapsed").numericType==linaccess::VbaValue::NumericType::Single);typedSnapshot->member("Close",{});typedSnapshotSource->member("Close",{});
        calendarPhase="exact SQL Decimal expressions";
        const auto decimalSource=QStringLiteral("SELECT CDec('79228162514264337593543950335') AS maximum,CDec('9007199254740993')+CDec('0.0001') AS precise,CDec('0.1')+CDec('0.2') AS fraction,CDec('10')/CDec('4') AS ratio,-CDec('0.25') AS negative,VarType(CDec('1')) AS subtype,TypeName(CDec('1')) AS type_name,CStr(CDec('9007199254740993')) AS digits");
        const auto decimals=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(decimalSource),{});
        assert(decimals.rows.size()==1 && decimals.columnTypes==QVector<QString>({"DECIMAL_EXACT","DECIMAL_EXACT","DECIMAL_EXACT","DECIMAL_EXACT","DECIMAL_EXACT","INTEGER2","TEXT","TEXT"}));
        assert(decimals.rows[0][0].toString()=="79228162514264337593543950335" && decimals.rows[0][1].toString()=="9007199254740993.0001" && decimals.rows[0][2].toString()=="0.3" && decimals.rows[0][3].toString()=="2.5" && decimals.rows[0][4].toString()=="-0.25" && decimals.rows[0][5].toInt()==14 && decimals.rows[0][6].toString()=="Decimal" && decimals.rows[0][7].toString()=="9007199254740993");
        const auto roundedDecimal=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT CInt(CDec('0.5000000000000000000000000001')) AS rounded,CStr(CDec('9007199254740993'))+CStr(CDec('1')) AS joined"),{});assert(roundedDecimal.rows[0][0].toInt()==1 && roundedDecimal.rows[0][1].toString()=="90071992547409931");
        const auto decimalFields=database->member("OpenRecordset",{linaccess::VbaValue::string(decimalSource.toStdString())}).object;assert(decimalFields->member("Fields",{linaccess::VbaValue::string("precise")}).object->member("Type",{}).asNumber()==20 && decimalFields->item("precise").kind==linaccess::VbaValue::Kind::Decimal && decimalFields->item("precise").text=="9007199254740993.0001");decimalFields->member("Close",{});
        assert(sql.exec("CREATE TABLE decimal_input_probe(id INTEGER2,value TEXT)"));assert(sql.exec("INSERT INTO decimal_input_probe VALUES(1,'10'),(2,'2'),(3,'-1'),(4,'1.20'),(5,'1.2')"));sql.finish();
        const auto sortedDecimal=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT id,CDec(value) AS exact_value FROM decimal_input_probe ORDER BY exact_value,id"),{});
        assert(sortedDecimal.rows.size()==5 && sortedDecimal.rows[0][0].toInt()==3 && sortedDecimal.rows[1][0].toInt()==4 && sortedDecimal.rows[2][0].toInt()==5 && sortedDecimal.rows[3][0].toInt()==2 && sortedDecimal.rows[4][0].toInt()==1);
        const auto groupedDecimal=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT CDec(value) AS exact_value,Count(*) AS tally FROM decimal_input_probe GROUP BY CDec(value) ORDER BY exact_value"),{});assert(groupedDecimal.rows.size()==4 && groupedDecimal.rows[1][0].toString()=="1.2" && groupedDecimal.rows[1][1].toInt()==2);
        const auto selectedDecimal=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT Min(CDec(value)) AS low,Max(CDec(value)) AS high FROM decimal_input_probe"),{});assert(selectedDecimal.rows.size()==1 && selectedDecimal.columnTypes==QVector<QString>({"DECIMAL_EXACT","DECIMAL_EXACT"}) && selectedDecimal.rows[0][0].toString()=="-1" && selectedDecimal.rows[0][1].toString()=="10");
        const auto sumDecimal=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT Sum(CDec(value)) AS total FROM decimal_input_probe"),{});assert(sumDecimal.columnTypes==QVector<QString>({"DECIMAL_EXACT"}) && sumDecimal.rows[0][0].toString()=="13.4");
        const auto sumEmptyDecimal=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT Sum(CDec(value)) AS total FROM decimal_input_probe WHERE id<0"),{});assert(sumEmptyDecimal.rows.size()==1 && sumEmptyDecimal.rows[0][0].isNull());
        const auto groupedSumDecimal=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT id>3 AS grouped,Sum(CDec(value)) AS total FROM decimal_input_probe GROUP BY id>3 ORDER BY grouped"),{});assert(groupedSumDecimal.rows.size()==2 && groupedSumDecimal.rows[0][0].toInt()==-1 && groupedSumDecimal.rows[0][1].toString()=="2.4" && groupedSumDecimal.rows[1][0].toInt()==0 && groupedSumDecimal.rows[1][1].toString()=="11");
        assert(sql.exec("CREATE TABLE decimal_sum_probe(value TEXT)"));assert(sql.exec("INSERT INTO decimal_sum_probe VALUES('9007199254740993'),('0.0001'),(NULL)"));sql.finish();
        const auto preciseSumDecimal=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT Sum(IIf(IsNull(value),Null,CDec(Nz(value,'0')))) AS total FROM decimal_sum_probe"),{});assert(preciseSumDecimal.rows[0][0].toString()=="9007199254740993.0001");
        assert(sql.exec("DELETE FROM decimal_sum_probe"));assert(sql.exec("INSERT INTO decimal_sum_probe VALUES('79228162514264337593543950335'),('1')"));sql.finish();int sumOverflow=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT Sum(CDec(value)) AS total FROM decimal_sum_probe")});}catch(const linaccess::VbaRuntimeError& failure){sumOverflow=failure.number;}assert(sumOverflow==6);
        const auto predicateDecimals=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT CDec('9007199254740993') IN(CDec('9007199254740992'),CDec('9007199254740993'),Null) AS matched,CDec('1') NOT IN(CDec('2'),Null) AS unknown_value,CDec('1.2') BETWEEN CDec('1.2') AND CDec('2') AS lower_bound,CDec('2') NOT BETWEEN CDec('1') AND CDec('1.9') AS outside_value,CDec('0') BETWEEN Null AND CDec('1') AS unknown_range"),{});
        assert(predicateDecimals.columnTypes==QVector<QString>({"BOOLEAN","BOOLEAN","BOOLEAN","BOOLEAN","BOOLEAN"}) && predicateDecimals.rows[0][0].toInt()==-1 && predicateDecimals.rows[0][1].isNull() && predicateDecimals.rows[0][2].toInt()==-1 && predicateDecimals.rows[0][3].toInt()==-1 && predicateDecimals.rows[0][4].isNull());
        const auto filteredDecimals=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT CDec(value) AS exact_value FROM decimal_input_probe WHERE CDec(value) IN(CDec('1.2'),CDec('2')) AND CDec(value) BETWEEN CDec('1') AND CDec('2') ORDER BY exact_value"),{});assert(filteredDecimals.rows.size()==3 && filteredDecimals.rows[0][0].toString()=="1.2" && filteredDecimals.rows[2][0].toString()=="2");
        const auto aliasPredicateDecimal=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT CDec(value) AS exact_value FROM decimal_input_probe WHERE exact_value BETWEEN CDec('2') AND CDec('10') ORDER BY exact_value"),{});assert(aliasPredicateDecimal.rows.size()==2 && aliasPredicateDecimal.rows[0][0].toString()=="2" && aliasPredicateDecimal.rows[1][0].toString()=="10");
        for(const auto& refused:std::vector<std::string>{"SELECT CDec(value) AS exact_value FROM decimal_input_probe WHERE exact_value LIKE '1%'","SELECT CDec(value) AS exact_value FROM decimal_input_probe WHERE exact_value LIKE '#'","SELECT CDec('1') IN('1','2')","SELECT CDec('1') BETWEEN CDec('2') AND CDec('0')"}) {int code=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(refused)});}catch(const linaccess::VbaRuntimeError& failure){code=failure.number;}assert(code==3251);}
        const auto comparedDecimal=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT id,CVar(CDec(value)) AS exact_value FROM decimal_input_probe WHERE CDec(value)>CDec('2')"),{});assert(comparedDecimal.rows.size()==1 && comparedDecimal.rows[0][0].toInt()==1 && comparedDecimal.rows[0][1].toString()=="10");
        const auto aliasDecimal=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT CDec(value) AS exact_value,exact_value+CDec('0.1') AS incremented FROM decimal_input_probe WHERE exact_value>CDec('2') ORDER BY exact_value"),{});assert(aliasDecimal.rows.size()==1 && aliasDecimal.rows[0][0].toString()=="10" && aliasDecimal.rows[0][1].toString()=="10.1");
        int decimalWrite=0;try{(void)database->member("Execute",{linaccess::VbaValue::string("UPDATE decimal_input_probe SET value=CDec('2')")});}catch(const linaccess::VbaRuntimeError& failure){decimalWrite=failure.number;}assert(decimalWrite==3251);
        assert(sql.exec("SELECT value FROM decimal_input_probe WHERE id=1") && sql.next() && sql.value(0).toString()=="10");sql.finish();
        const auto decimalFind=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT id,CDec(value) AS exact_value FROM decimal_input_probe ORDER BY id")}).object;
        decimalFind->member("FindFirst",{linaccess::VbaValue::string("exact_value>2")});assert(!decimalFind->member("NoMatch",{}).truthy() && decimalFind->item("id").asNumber()==1);
        decimalFind->member("FindLast",{linaccess::VbaValue::string("exact_value BETWEEN CDec('1') AND CDec('2')")});assert(decimalFind->item("id").asNumber()==5);
        decimalFind->member("FindPrevious",{linaccess::VbaValue::string("exact_value=CDec('1.2')")});assert(decimalFind->item("id").asNumber()==4);
        decimalFind->member("FindFirst",{linaccess::VbaValue::string("exact_value=2")});assert(decimalFind->item("id").asNumber()==2);
        int decimalFindCast=0;try{decimalFind->member("FindFirst",{linaccess::VbaValue::string("CAST(exact_value AS REAL)>2")});}catch(const linaccess::VbaRuntimeError& failure){decimalFindCast=failure.number;}assert(decimalFindCast==3251 && decimalFind->item("id").asNumber()==2);decimalFind->member("Close",{});
        const auto decimalSnapshotSource=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT id,CDec(value) AS exact_value FROM decimal_input_probe ORDER BY id")}).object;
        decimalSnapshotSource->assign("Filter",linaccess::VbaValue::string("exact_value>=CDec('1')"));decimalSnapshotSource->assign("Sort",linaccess::VbaValue::string("exact_value DESC,id ASC"));
        const auto decimalSnapshot=decimalSnapshotSource->member("OpenRecordset",{linaccess::VbaValue::numeric(4)}).object;decimalSnapshot->member("MoveLast",{});decimalSnapshot->member("MoveFirst",{});assert(decimalSnapshot->member("Type",{}).asNumber()==4 && !decimalSnapshot->member("Updatable",{}).truthy() && decimalSnapshot->member("RecordCount",{}).asNumber()==4 && decimalSnapshot->item("id").asNumber()==1 && decimalSnapshot->item("exact_value").kind==linaccess::VbaValue::Kind::Decimal && decimalSnapshot->member("Fields",{linaccess::VbaValue::string("exact_value")}).object->member("Type",{}).asNumber()==20);
        decimalSnapshot->member("MoveNext",{});assert(decimalSnapshot->item("id").asNumber()==2);decimalSnapshot->member("MoveLast",{});assert(decimalSnapshot->item("id").asNumber()==5);decimalSnapshot->member("FindPrevious",{linaccess::VbaValue::string("exact_value=CDec('1.2')")});assert(decimalSnapshot->item("id").asNumber()==4);
        decimalSnapshot->assign("Filter",linaccess::VbaValue::string("exact_value<CDec('2')"));decimalSnapshot->assign("Sort",linaccess::VbaValue::string("id DESC"));const auto nestedDecimalSnapshot=decimalSnapshot->member("OpenRecordset",{linaccess::VbaValue::numeric(4)}).object;nestedDecimalSnapshot->member("MoveLast",{});nestedDecimalSnapshot->member("MoveFirst",{});assert(nestedDecimalSnapshot->member("RecordCount",{}).asNumber()==2 && nestedDecimalSnapshot->item("id").asNumber()==5 && nestedDecimalSnapshot->item("exact_value").text=="1.2");nestedDecimalSnapshot->member("Close",{});decimalSnapshot->member("Close",{});decimalSnapshotSource->member("MoveLast",{});decimalSnapshotSource->member("MoveFirst",{});assert(decimalSnapshotSource->member("RecordCount",{}).asNumber()==5 && decimalSnapshotSource->item("id").asNumber()==1);decimalSnapshotSource->member("Close",{});
        const auto preciseFind=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT CDec(value) AS exact_value FROM decimal_sum_probe")}).object;preciseFind->member("FindFirst",{linaccess::VbaValue::string("exact_value=CDec('79228162514264337593543950335')")});assert(!preciseFind->member("NoMatch",{}).truthy() && preciseFind->item("exact_value").kind==linaccess::VbaValue::Kind::Decimal && preciseFind->item("exact_value").text=="79228162514264337593543950335");preciseFind->member("Close",{});
        for(const auto& failure:std::vector<std::pair<std::string,int>>{{"SELECT CDec()",450},{"SELECT CDec(1,2)",450},{"SELECT CDec(Null)",94},{"SELECT CDec('invalid')",13},{"SELECT CDec('79228162514264337593543950335')+CDec(1)",6},{"SELECT CDec(1)/CDec(0)",11},{"SELECT CAST(CDec('1.2') AS REAL)",3251},{"SELECT * FROM (SELECT CDec(value) AS exact_value FROM decimal_input_probe)",3251}}) {
            int actual=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(failure.first)});}catch(const linaccess::VbaRuntimeError& error){actual=error.number;}if(actual!=failure.second) std::cerr<<"Decimal SQL error actual="<<actual<<" expected="<<failure.second<<"\n";assert(actual==failure.second);
        }
        calendarPhase="native SQL CVar value identity";
        const auto cvarSource=QStringLiteral("SELECT CVar(stamp) AS date_value,CVar(enabled) AS flag_value,CVar(amount) AS money_value,CVar(elapsed) AS single_value,CVar(marker) AS integer_value,VarType(CVar(stamp)) AS date_kind,TypeName(CVar(enabled)) AS flag_name FROM calendar_inputs ORDER BY marker");
        const auto cvarValues=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(cvarSource),{});
        assert(cvarValues.rows.size()==2 && cvarValues.columnTypes==QVector<QString>({"DATETIME","BOOLEAN","CURRENCY_REAL","SINGLE_REAL","INTEGER2","INTEGER2","TEXT"}));
        assert(cvarValues.rows[0][0].toString()=="2024-02-28 12:34:56" && cvarValues.rows[0][1].toInt()==-1 && cvarValues.rows[0][2].toDouble()==1.5 && cvarValues.rows[0][3].toDouble()==16777216 && cvarValues.rows[0][4].toInt()==1 && cvarValues.rows[0][5].toInt()==7 && cvarValues.rows[0][6].toString()=="Boolean");
        for(int column=0;column<4;++column) assert(cvarValues.rows[1][column].isNull());assert(cvarValues.rows[1][4].toInt()==2 && cvarValues.rows[1][5].toInt()==1 && cvarValues.rows[1][6].toString()=="Null");
        const auto cvarFields=database->member("OpenRecordset",{linaccess::VbaValue::string(cvarSource.toStdString())}).object;
        for(const auto& field:std::vector<std::pair<std::string,int>>{{"date_value",8},{"flag_value",1},{"money_value",5},{"single_value",6},{"integer_value",3}}) assert(cvarFields->member("Fields",{linaccess::VbaValue::string(field.first)}).object->member("Type",{}).asNumber()==field.second);
        assert(cvarFields->item("date_value").kind==linaccess::VbaValue::Kind::Date && cvarFields->item("flag_value").kind==linaccess::VbaValue::Kind::Boolean && cvarFields->item("money_value").kind==linaccess::VbaValue::Kind::Currency && cvarFields->item("single_value").numericType==linaccess::VbaValue::NumericType::Single);cvarFields->member("Close",{});
        const auto cvarFilter=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT marker,Year(CVar(stamp)) AS year_value FROM calendar_inputs WHERE CVar(stamp)=#2024-02-28 12:34:56#"),{});assert(cvarFilter.rows.size()==1 && cvarFilter.rows[0][0].toInt()==1 && cvarFilter.rows[0][1].toInt()==2024);
        assert(sql.exec("CREATE TABLE cvar_raw_probe(n BIGINT,payload BLOB,blank TEXT)"));sql.prepare("INSERT INTO cvar_raw_probe VALUES(?,?,?)");sql.addBindValue(QVariant::fromValue<qlonglong>(9007199254740993LL));sql.addBindValue(QByteArray::fromHex("00ff0100"));sql.addBindValue(QString(""));assert(sql.exec());sql.finish();
        const auto rawCvar=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT CVar(n),CVar(payload),CVar(Null),CVar(blank) FROM cvar_raw_probe"),{});assert(rawCvar.rows.size()==1 && rawCvar.rows[0][0].toLongLong()==9007199254740993LL && rawCvar.rows[0][1].toByteArray()==QByteArray::fromHex("00ff0100") && rawCvar.rows[0][2].isNull() && !rawCvar.rows[0][3].isNull() && rawCvar.rows[0][3].toString().isEmpty());
        for(const auto& failure:std::vector<std::pair<std::string,int>>{{"SELECT CVar()",450},{"SELECT CVar(1,2)",450},{"SELECT CVar(1/0)",11}}) {
            int actual=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(failure.first)});}catch(const linaccess::VbaRuntimeError& error){actual=error.number;}assert(actual==failure.second);
        }
        calendarPhase="native Val Double contract";
        const auto valSource=QStringLiteral("SELECT Val('&HFFFF') AS signed_hex,Val('&HFFFF&') AS long_hex,Val('50%') AS percentage,Val('16777217!') AS single_literal,Val('1.2345@') AS currency_literal,Val(enabled) AS flag_value,Val(elapsed) AS single_value,Val(amount) AS money_value,VarType(Val('&HFFFF')) AS subtype,TypeName(Val('50%')) AS name FROM calendar_inputs WHERE marker=1");
        const auto valValues=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(valSource),{});
        assert(valValues.rows.size()==1 && valValues.columnTypes==QVector<QString>({"DOUBLE","DOUBLE","DOUBLE","DOUBLE","DOUBLE","DOUBLE","DOUBLE","DOUBLE","INTEGER2","TEXT"}));
        assert(valValues.rows[0][0].toDouble()==-1 && valValues.rows[0][1].toDouble()==65535 && valValues.rows[0][2].toDouble()==50 && valValues.rows[0][3].toDouble()==16777216 && valValues.rows[0][4].toDouble()==1.2345);
        assert(valValues.rows[0][5].toDouble()==0 && valValues.rows[0][6].toDouble()==16777220 && valValues.rows[0][7].toDouble()==1.5 && valValues.rows[0][8].toInt()==5 && valValues.rows[0][9].toString()=="Double");
        const auto valFields=database->member("OpenRecordset",{linaccess::VbaValue::string(valSource.toStdString())}).object;
        assert(valFields->member("Fields",{linaccess::VbaValue::string("signed_hex")}).object->member("Type",{}).asNumber()==7 && valFields->item("signed_hex").numericType==linaccess::VbaValue::NumericType::Double);valFields->member("Close",{});
        const auto emptyVal=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT Val(amount) AS result FROM calendar_inputs WHERE marker<0")}).object;
        assert(emptyVal->member("EOF",{}).boolean && emptyVal->member("Fields",{linaccess::VbaValue::string("result")}).object->member("Type",{}).asNumber()==7);emptyVal->member("Close",{});
        for(const auto& failure:std::vector<std::pair<std::string,int>>{{"SELECT Val(enabled) FROM calendar_inputs WHERE marker=2",94},{"SELECT Val('50.5%')",13},{"SELECT Val('&HFFFF!')",3251}}) {
            int actual=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(failure.first)});}catch(const linaccess::VbaRuntimeError& error){actual=error.number;}assert(actual==failure.second);
        }
        calendarPhase="typed selector aggregate family";
        const auto selectorSource=QStringLiteral("SELECT Min(stamp) AS earliest,Max(stamp) AS latest,First(stamp) AS initial_stamp,Last(stamp) AS final_stamp,Min(amount) AS small_money,Max(amount) AS big_money,Min(elapsed) AS low_single,Max(marker) AS high_integer,Min(enabled) AS low_flag,Max(enabled) AS high_flag,VarType(Min(stamp)) AS date_kind,TypeName(Max(amount)) AS money_kind,Min(DISTINCT marker) AS unique_marker FROM calendar_inputs");
        const auto selectors=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(selectorSource),{});
        assert(selectors.rows.size()==1 && selectors.columnTypes==QVector<QString>({"DATETIME","DATETIME","DATETIME","DATETIME","CURRENCY_REAL","CURRENCY_REAL","SINGLE_REAL","INTEGER2","BOOLEAN","BOOLEAN","INTEGER2","TEXT","INTEGER2"}));
        for(int column:{0,1,2}) assert(selectors.rows[0][column].toString()=="2024-02-28 12:34:56");
        assert(selectors.rows[0][3].isNull() && selectors.rows[0][4].toDouble()==1.5 && selectors.rows[0][5].toDouble()==1.5 && selectors.rows[0][6].toDouble()==16777216 && selectors.rows[0][7].toInt()==2);
        assert(selectors.rows[0][8].toInt()==-1 && selectors.rows[0][9].toInt()==-1 && selectors.rows[0][10].toInt()==7 && selectors.rows[0][11].toString()=="Currency" && selectors.rows[0][12].toInt()==1);
        const auto selectorFields=database->member("OpenRecordset",{linaccess::VbaValue::string(selectorSource.toStdString())}).object;
        for(const auto& field:std::vector<std::pair<std::string,int>>{{"earliest",8},{"latest",8},{"initial_stamp",8},{"final_stamp",8},{"small_money",5},{"big_money",5},{"low_single",6},{"high_integer",3},{"low_flag",1},{"high_flag",1}})
            assert(selectorFields->member("Fields",{linaccess::VbaValue::string(field.first)}).object->member("Type",{}).asNumber()==field.second);
        assert(selectorFields->item("earliest").kind==linaccess::VbaValue::Kind::Date && selectorFields->item("small_money").kind==linaccess::VbaValue::Kind::Currency && selectorFields->item("low_single").numericType==linaccess::VbaValue::NumericType::Single && selectorFields->item("final_stamp").kind==linaccess::VbaValue::Kind::Null);selectorFields->member("Close",{});
        const auto emptySelectors=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT Min(stamp),Max(amount),First(enabled),Last(elapsed) FROM calendar_inputs WHERE marker<0"),{});
        assert(emptySelectors.rows.size()==1 && emptySelectors.columnTypes==QVector<QString>({"DATETIME","CURRENCY_REAL","BOOLEAN","SINGLE_REAL"}));
        for(const auto& value:emptySelectors.rows[0]) assert(value.isNull());
        const auto selectorGroups=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT IsNull(stamp) AS missing,Max(stamp) AS stamp_value,Min(amount) AS amount_value FROM calendar_inputs GROUP BY IsNull(stamp) ORDER BY IsNull(stamp)"),{});
        assert(selectorGroups.rows.size()==2 && selectorGroups.columnTypes==QVector<QString>({"BOOLEAN","DATETIME","CURRENCY_REAL"}) && selectorGroups.rows[0][1].isNull() && selectorGroups.rows[1][1].toString()=="2024-02-28 12:34:56");
        const auto exactUntypedSelector=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT Min(v),Max(v),First(v),Last(v) FROM (SELECT 9007199254740993 AS v UNION ALL SELECT 9007199254740995 AS v)"),{});
        assert(exactUntypedSelector.rows[0][0].toLongLong()==9007199254740993LL && exactUntypedSelector.rows[0][1].toLongLong()==9007199254740995LL && exactUntypedSelector.rows[0][2].toLongLong()==9007199254740993LL && exactUntypedSelector.rows[0][3].toLongLong()==9007199254740995LL);
        assert(sql.exec("CREATE TABLE selector_order_probe(flag BOOLEAN,stamp DATETIME,sample SINGLE_REAL)"));
        assert(sql.exec("INSERT INTO selector_order_probe VALUES(1,'1899-12-29 06:00:00',16777217),(0,'1899-12-29 18:00:00',16777218)"));sql.finish();
        const auto orderedSelectors=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT Min(flag),Max(flag),Min(stamp),Max(stamp),Min(sample),Max(sample) FROM selector_order_probe"),{});
        assert(orderedSelectors.rows.size()==1 && orderedSelectors.rows[0][0].toInt()==-1 && orderedSelectors.rows[0][1].toInt()==0);
        assert(orderedSelectors.rows[0][2].toString()=="1899-12-29 18:00:00" && orderedSelectors.rows[0][3].toString()=="1899-12-29 06:00:00" && orderedSelectors.rows[0][4].toDouble()==16777216 && orderedSelectors.rows[0][5].toDouble()==16777218);
        const auto scalarSelectors=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT Max(CDbl(flag),0),Min(CDbl(flag),0) FROM selector_order_probe WHERE flag=1"),{});
        assert(scalarSelectors.rows.size()==1 && scalarSelectors.rows[0][0].toDouble()==0 && scalarSelectors.rows[0][1].toDouble()==-1);
        calendarPhase="DAO fields";
        const auto calendarFields=database->member("OpenRecordset",{linaccess::VbaValue::string(calendarSource.toStdString())}).object;
        assert(calendarFields->member("Fields",{linaccess::VbaValue::string("shifted")}).object->member("Type",{}).asNumber()==8);
        assert(calendarFields->member("Fields",{linaccess::VbaValue::string("ordinal")}).object->member("Type",{}).asNumber()==3);
        assert(calendarFields->member("Fields",{linaccess::VbaValue::string("distance")}).object->member("Type",{}).asNumber()==4);
        assert(calendarFields->item("shifted").kind==linaccess::VbaValue::Kind::Date && calendarFields->item("shifted").asText()=="2024-03-01 12:34:56");calendarFields->member("Close",{});
        calendarPhase="filter";
        const auto calendarFilter=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT marker FROM calendar_inputs WHERE DateAdd('d',offset_date,stamp)=#2024-03-01 12:34:56#"),{});
        assert(calendarFilter.rows.size()==1 && calendarFilter.rows[0][0].toInt()==1);
        const auto dateComparisons=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT offset_date=#1900-01-01# AS same_epoch,offset_date<>#1900-01-02# AS different,offset_date<#1900-01-02# AS earlier,offset_date<=#1900-01-01# AS not_later,offset_date>#1899-12-31# AS later,offset_date>=#1900-01-01# AS not_earlier FROM calendar_inputs WHERE marker=1"),{});
        assert(dateComparisons.rows.size()==1 && dateComparisons.columnTypes==QVector<QString>(6,"BOOLEAN"));
        for(const auto& value:dateComparisons.rows[0]) assert(value.toInt()==-1);
        const auto nullCalendarFilter=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT marker FROM calendar_inputs WHERE DateAdd('d',offset_date,stamp) IS NULL"),{});
        assert(nullCalendarFilter.rows.size()==1 && nullCalendarFilter.rows[0][0].toInt()==2);
        calendarPhase="group/order";
        const auto calendarGroups=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT DateAdd('d',offset_date,stamp) AS shifted,Count(*) AS tally FROM calendar_inputs GROUP BY DateAdd('d',offset_date,stamp) ORDER BY DateAdd('d',offset_date,stamp) DESC"),{});
        assert(calendarGroups.rows.size()==2 && calendarGroups.columnTypes.value(0)=="DATETIME" && calendarGroups.rows[0][0].toString()=="2024-03-01 12:34:56" && calendarGroups.rows[1][0].isNull() && calendarGroups.rows[0][1].toInt()==1 && calendarGroups.rows[1][1].toInt()==1);
        calendarPhase="Null";
        const auto calendarNulls=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT DateAdd('d',1,stamp),Year(stamp),DatePart('m',stamp) FROM calendar_inputs WHERE marker=2"),{});
        assert(calendarNulls.rows.size()==1 && calendarNulls.rows[0][0].isNull() && calendarNulls.rows[0][1].isNull() && calendarNulls.rows[0][2].isNull());
        assert(sql.exec("INSERT INTO calendar_inputs(marker,stamp,offset_date) VALUES(3,'bad','1900-01-01')"));sql.finish();
        for(const auto& failure:std::vector<std::pair<std::string,int>>{
            {"SELECT DateAdd('d',offset_text,stamp) FROM calendar_inputs WHERE marker=1",13},
            {"SELECT Year(stamp) FROM calendar_inputs WHERE marker=3",13},
            {"SELECT CDate(stamp) FROM calendar_inputs WHERE marker=2",94},
            {"SELECT DatePart('ww',stamp,0) FROM calendar_inputs WHERE marker=1",3251},
            {"SELECT DateDiff('s',#0100-01-01#,#9999-12-31#)",6},
            {"SELECT DateAdd('d',1)",450}}) {
            int error=0;try{(void)database->member("OpenRecordset",{linaccess::VbaValue::string(failure.first)});}catch(const linaccess::VbaRuntimeError& actual){error=actual.number;}
            if(error!=failure.second) std::cerr<<"Typed calendar SQL error: "<<failure.first<<" actual="<<error<<" expected="<<failure.second<<'\n';assert(error==failure.second);
        }
        } catch(const linaccess::VbaRuntimeError& failure) {
            std::cerr<<"Typed calendar SQL phase="<<calendarPhase<<" error="<<failure.number<<"\n";throw;
        }
    }
    const auto typedRows=database->member("OpenRecordset",{linaccess::VbaValue::string(typedSource.toStdString())}).object;
    const auto enabled=typedRows->member("Fields",{linaccess::VbaValue::string("enabled")}).object;
    assert(enabled->member("Type",{}).asNumber()==1 && enabled->member("Size",{}).asNumber()==1);
    assert(enabled->member("Value",{}).kind==linaccess::VbaValue::Kind::Boolean && enabled->member("Value",{}).boolean);
    const auto falseRows=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT NativeFlag(0) AS enabled")}).object;
    const auto falseField=falseRows->member("Fields",{linaccess::VbaValue::string("enabled")}).object;
    assert(falseField->member("Type",{}).asNumber()==1 && falseField->member("Value",{}).kind==linaccess::VbaValue::Kind::Boolean && !falseField->member("Value",{}).boolean);
    falseRows->member("Close",{});
    const auto byteRows=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT NativeByteBits() AS bits")}).object;
    const auto bits=byteRows->member("Fields",{linaccess::VbaValue::string("bits")}).object;
    assert(bits->member("Type",{}).asNumber()==2 && bits->member("Size",{}).asNumber()==1);
    const auto byteValue=bits->member("Value",{});assert(byteValue.numericType==linaccess::VbaValue::NumericType::Byte && byteValue.number==252);
    byteRows->member("Close",{});
    const auto promotedRows=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT NativeBytePromotion() AS widened")}).object;
    const auto widened=promotedRows->member("Fields",{linaccess::VbaValue::string("widened")}).object;
    assert(widened->member("Type",{}).asNumber()==3 && widened->member("Size",{}).asNumber()==2);
    const auto promotedValue=widened->member("Value",{});assert(promotedValue.numericType==linaccess::VbaValue::NumericType::Integer && promotedValue.number==256);
    promotedRows->member("Close",{});

    const auto quotientRows=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT NativeByteQuotient() AS remainder")}).object;
    const auto remainder=quotientRows->member("Fields",{linaccess::VbaValue::string("remainder")}).object;
    assert(remainder->member("Type",{}).asNumber()==2 && remainder->member("Size",{}).asNumber()==1);
    const auto remainderValue=remainder->member("Value",{});assert(remainderValue.numericType==linaccess::VbaValue::NumericType::Byte && remainderValue.number==1);
    quotientRows->member("Close",{});
    const auto mixedMoneyRows=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT NativeMixedMoney(3) AS amount")}).object;
    const auto mixedAmount=mixedMoneyRows->member("Fields",{linaccess::VbaValue::string("amount")}).object;
    assert(mixedAmount->member("Type",{}).asNumber()==5 && mixedAmount->member("Size",{}).asNumber()==8);
    const auto mixedValue=mixedAmount->member("Value",{});assert(mixedValue.kind==linaccess::VbaValue::Kind::Currency && mixedValue.currencyUnits==20003);
    mixedMoneyRows->member("Close",{});
    const auto literalRows=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT NativeTypedLiterals() AS amount")}).object;
    const auto literalAmount=literalRows->member("Fields",{linaccess::VbaValue::string("amount")}).object;
    assert(literalAmount->member("Type",{}).asNumber()==5 && literalAmount->member("Size",{}).asNumber()==8);
    const auto literalValue=literalAmount->member("Value",{});assert(literalValue.kind==linaccess::VbaValue::Kind::Currency && literalValue.currencyUnits==20002);
    literalRows->member("Close",{});





    const auto amount=typedRows->member("Fields",{linaccess::VbaValue::string("amount")}).object;
    const auto stamp=typedRows->member("Fields",{linaccess::VbaValue::string("stamp")}).object;
    const auto integer=typedRows->member("Fields",{linaccess::VbaValue::string("integer_value")}).object;
    assert(amount->member("Type",{}).asNumber()==5 && amount->member("Value",{}).kind==linaccess::VbaValue::Kind::Currency && amount->member("Value",{}).currencyUnits==1000);
    assert(stamp->member("Type",{}).asNumber()==8 && stamp->member("Value",{}).kind==linaccess::VbaValue::Kind::Date && stamp->member("Value",{}).asText()=="2024-02-29 12:34:56");
    assert(integer->member("Type",{}).asNumber()==4 && integer->member("Value",{}).numericType==linaccess::VbaValue::NumericType::Long);
    assert(typedRows->member("Fields",{linaccess::VbaValue::string("enabled")}).object->member("Value",{}).kind==linaccess::VbaValue::Kind::Boolean); typedRows->member("Close",{});
    const auto moneyResult=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT NativeMoney()+CCur('0.2') AS amount"),{});
    assert(moneyResult.types.value("amount")=="CURRENCY_TICKS" && linaccess::qtFieldValue(moneyResult.rows[0][0],"CURRENCY_TICKS").currencyUnits==3000);
    assert(sql.exec("CREATE TABLE udf_money_target(amount CURRENCY_REAL,stamp DATETIME)")); sql.finish();
    database->member("Execute",{linaccess::VbaValue::string("INSERT INTO udf_money_target(amount,stamp) VALUES(NativeMoney()+CCur('0.2'),NativeDate())")});
    assert(rows.exec("SELECT amount,stamp FROM udf_money_target") && rows.next() && std::abs(rows.value(0).toDouble()-0.3)<1e-12 && rows.value(1).toString()=="2024-02-29 12:34:56"); rows.finish();
    const auto guardedPlan=linaccess::filterAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT NativeMoney() AS amount"),{});
    QSqlQuery guarded(db); assert(guarded.prepare(guardedPlan.sql)); assert(guarded.exec() && guarded.next()); guarded.finish();
    auto changedSignature=module; changedSignature.replace("Public Function NativeMoney() As Currency","Public Function NativeMoney() As Double");
    sql.prepare("UPDATE _la_access_artifacts SET source_bytes=? WHERE name='NativeMath'"); sql.addBindValue(changedSignature); assert(sql.exec()); sql.finish();
    assert(!guarded.exec()); assert(linaccess::jetSqlFunctionErrorNumber(guarded.lastError().text().toCaseFolded().toStdString())==3251); guarded.finish();
    sql.prepare("UPDATE _la_access_artifacts SET source_bytes=? WHERE name='NativeMath'"); sql.addBindValue(module); assert(sql.exec()); sql.finish();
    assert(guarded.exec() && guarded.next() && guarded.value(0).toLongLong()==1000); guarded.clear();
    database->member("Execute",{linaccess::VbaValue::string("SELECT NativeMoney() AS amount,NativeDate() AS stamp INTO typed_udf_copy FROM inputs")});
    assert(database->member("RecordsAffected",{}).asNumber()==3);
    assert(rows.exec("PRAGMA table_info(typed_udf_copy)") && rows.next() && rows.value(2).toString()=="CURRENCY_TICKS");
    assert(rows.next() && rows.value(2).toString()=="DATETIME"); rows.finish();
    const auto copied=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT * FROM typed_udf_copy"),{});
    assert(copied.rows.size()==3 && copied.columnTypes[0]=="CURRENCY_TICKS" && copied.columnTypes[1]=="DATETIME");
    assert(linaccess::qtFieldValue(copied.rows[0][0],"CURRENCY_TICKS").currencyUnits==1000);
    assert(!sql.exec("UPDATE typed_udf_copy SET amount=1.5")); sql.finish();
    assert(copied.rows[0][1].toString()=="2024-02-29 12:34:56");
    int makeTableError=0;
    try { database->member("Execute",{linaccess::VbaValue::string("SELECT NativeMoney() AS amount,NativeNeedsUI() AS blocked INTO failed_udf_copy FROM inputs")}); }
    catch(const linaccess::VbaRuntimeError& failure) { makeTableError=failure.number; }
    assert(makeTableError==3251 && !db.tables().contains("failed_udf_copy"));
    assert(sql.exec("CREATE TEMP VIEW _la_access_artifacts AS SELECT * FROM main._la_access_artifacts")); sql.finish();
    assert(!rows.exec("SELECT NativeScale(3)"));
    assert(linaccess::jetSqlFunctionErrorNumber(rows.lastError().text().toCaseFolded().toStdString())==3251); rows.finish();
    assert(sql.exec("DROP VIEW temp._la_access_artifacts")); sql.finish();
    const auto sharedFrame=linaccess::standardVbaModuleState(db,module.toStdString());
    const auto beforeBlockedCall=sharedFrame->values.at("calls").asNumber();
    sharedFrame->values["held"]=linaccess::VbaValue::reference(linaccess::makeDaoDatabase(db));
    assert(!rows.exec("SELECT NativeScale(3)"));
    assert(linaccess::jetSqlFunctionErrorNumber(rows.lastError().text().toCaseFolded().toStdString())==3251);
    assert(sharedFrame->values.at("calls").asNumber()==beforeBlockedCall); rows.finish();
    sharedFrame->values["held"]=linaccess::VbaValue::reference(nullptr);
    QSqlQuery prepared(db); assert(prepared.prepare("SELECT NativeScale(?)")); prepared.addBindValue(3);
    assert(prepared.exec() && prepared.next() && prepared.value(0).toInt()==6); prepared.finish();
    module.replace("SQLDoubleHelper=value*2","SQLDoubleHelper=value*3");
    sql.prepare("UPDATE _la_access_artifacts SET source_bytes=? WHERE name='NativeMath'"); sql.addBindValue(module); assert(sql.exec()); sql.finish();
    assert(prepared.exec() && prepared.next() && prepared.value(0).toInt()==9); prepared.finish();
    assert(sql.exec("SAVEPOINT native_source_edit")); sql.finish();
    auto transientModule=module; transientModule.replace("SQLDoubleHelper=value*3","SQLDoubleHelper=value*4");
    sql.prepare("UPDATE _la_access_artifacts SET source_bytes=? WHERE name='NativeMath'"); sql.addBindValue(transientModule); assert(sql.exec()); sql.finish();
    assert(prepared.exec() && prepared.next() && prepared.value(0).toInt()==12); prepared.finish();
    assert(sql.exec("ROLLBACK TO native_source_edit")); assert(sql.exec("RELEASE native_source_edit")); sql.finish();
    assert(prepared.exec() && prepared.next() && prepared.value(0).toInt()==9); prepared.finish();
    store("AmbiguousMath","Public Function NativeScale(ByVal value As Long) As Long\nNativeScale=999\nEnd Function\n");
    linaccess::installJetSqlFunctions(db);
    assert(!rows.exec("SELECT NativeScale(3)")); assert(linaccess::jetSqlFunctionErrorNumber(rows.lastError().text().toCaseFolded().toStdString())==3251); rows.clear(); prepared.clear(); sql.clear();
    db.close(); assert(db.open()); sql=QSqlQuery(db); rows=QSqlQuery(db);
    assert(sql.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB)"));
    store("NativeMath",module); linaccess::installJetSqlFunctions(db);
    assert(rows.exec("SELECT NativeSequence()") && rows.next() && rows.value(0).toInt()==1); rows.finish();
    assert(sql.exec("DELETE FROM _la_access_artifacts")); sql.finish();
    assert(!rows.exec("SELECT NativeScale(3)")); assert(linaccess::jetSqlFunctionErrorNumber(rows.lastError().text().toCaseFolded().toStdString())==3251);
}

void testDetachedTableCreation() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-detached-schema");db.setDatabaseName(":memory:");assert(db.open());
    Host host(db);
    const auto result=linaccess::executeVbaProcedure(R"VBA(Sub BuildSchema()
Dim database As DAO.Database
Dim table As DAO.TableDef
Dim field As DAO.Field
Dim index As DAO.Index
Dim prop As DAO.Property, indexProp As DAO.Property, tableName As DAO.Property
Dim tableProps As DAO.Properties
Dim heldError As Long
Set database=CurrentDb
Set table=database.CreateTableDef("DraftTable")
Set tableProps=table.Properties
Set tableName=table.Properties(Index:="Name")
If CStr(tableName)<>"DraftTable" Or tableName.Type<>dbText Then Err.Raise 5
tableName.Value="OwnTable"
If CStr(tableProps.Item("Name"))<>"OwnTable" Then Err.Raise 5
table.Properties("Attributes")=0
If CLng(table.Properties("Attributes").Value)<>0 Then Err.Raise 5
table.Properties("Connect")=""
table.Properties("SourceTableName")=""
On Error Resume Next
heldError=table.Properties("RecordCount").Value
heldError=Err.Number
Err.Clear
On Error GoTo 0
If heldError<>3251 Then Err.Raise 5
Set field=table.CreateField("ID",dbLong)
field.Attributes=dbAutoIncrField
table.Fields.Append field
Set field=table.CreateField("Label",dbText,12)
field.Required=True
field.DefaultValue="'new'"
table.Fields.Append field
Set field=table.CreateField("Enabled",dbBoolean)
table.Fields.Append field
Set index=table.CreateIndex("PrimaryKey")
index.Properties("Primary")=True
If Not index.Properties("Unique").Value Then Err.Raise 5
index.Fields.Append index.CreateField("ID")
table.Indexes.Append index
Set index=table.CreateIndex("LabelDescending")
Set indexProp=index.Properties("Unique")
indexProp.Value=True
Set field=index.CreateField("Label")
Set prop=field.Properties("Attributes")
prop.Value=dbDescending
If CLng(prop)<>dbDescending Or prop.Type<>dbLong Then Err.Raise 5
If CStr(field.Properties("Name"))<>"Label" Then Err.Raise 5
index.Fields.Append field
table.Indexes.Append index
database.TableDefs.Append table
If Not (tableProps Is table.Properties) Then Err.Raise 5
If Not (tableName Is table.Properties("Name")) Then Err.Raise 5
If CStr(tableName)<>"OwnTable" Or tableProps.Item("RecordCount").Value<>0 Then Err.Raise 5
If Not table.Properties("Updatable").Value Then Err.Raise 5
If Not indexProp.Value Or CLng(prop)<>dbDescending Then Err.Raise 5
On Error Resume Next
prop.Value=0
heldError=Err.Number
Err.Clear
On Error GoTo 0
If heldError<>383 Then Err.Raise 5
If CLng(prop)<>dbDescending Then Err.Raise 5
database.Execute "INSERT INTO OwnTable (Enabled) VALUES (True)"
If tableProps.Item("RecordCount").Value<>1 Then Err.Raise 5
End Sub)VBA","BuildSchema",host);
    if(result.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Schema builder error="<<result.errorNumber<<", line="<<result.line<<", reason="<<result.explanation<<"\n";
    assert(result.status==linaccess::VbaExecutionStatus::Completed);
    QSqlQuery query(db);assert(query.exec("SELECT ID,Label,Enabled FROM OwnTable") && query.next());
    assert(query.value(0).toInt()==1 && query.value(1).toString()=="new" && query.value(2).toInt()==-1);query.finish();
    auto database=linaccess::makeDaoDatabase(db),tables=database->member("TableDefs",{}).object;
    auto table=tables->member("Item",{VbaValue::string("OwnTable")}).object;
    auto field=table->member("Fields",{VbaValue::string("Label")}).object;
    assert(field->member("Size",{}).asNumber()==12);
    assert(field->member("Required",{}).truthy() && field->member("Attributes",{}).asNumber()==2);
    assert(!field->member("DataUpdatable",{}).truthy());
    assert(table->member("Fields",{VbaValue::string("Enabled")}).object->member("Attributes",{}).asNumber()==1);
    assert(!table->member("Fields",{VbaValue::string("Enabled")}).object->member("Required",{}).truthy());
    assert(!table->member("Fields",{VbaValue::string("ID")}).object->member("Required",{}).truthy());
    auto indexes=table->member("Indexes",{}).object;
    assert(indexes->member("Count",{}).asNumber()==2);
    auto primary=indexes->member("Item",{VbaValue::string("PrimaryKey")}).object;
    assert(primary->member("Primary",{}).truthy() && primary->member("Unique",{}).truthy());
    auto descending=indexes->member("Item",{VbaValue::string("LabelDescending")}).object;
    assert(descending->member("Unique",{}).truthy());
    assert(descending->member("Fields",{VbaValue::string("Label")}).object->member("Attributes",{}).asNumber()==1);
    const auto error=[&](const std::function<void()>& operation,int expected) {int number=0;try {operation();} catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;}assert(number==expected);};
    error([&] {database->member("Execute",{VbaValue::string("INSERT INTO OwnTable (Label) VALUES ('1234567890123')")});},3163);
    error([&] {database->member("Execute",{VbaValue::string("INSERT INTO OwnTable (Label) VALUES ('new')")});},3022);
    // Existing-table index mutation preserves data and uses the same checked catalog.
    auto extra=table->member("CreateIndex",{VbaValue::string("EnabledThenID")}).object;
    auto extraFields=extra->member("Fields",{}).object;
    extraFields->member("Append",{extra->member("CreateField",{VbaValue::string("Enabled")})});
    auto descendingID=extra->member("CreateField",{VbaValue::string("ID")}).object;descendingID->assign("Attributes",VbaValue::longInteger(1));
    extraFields->member("Append",{VbaValue::reference(descendingID)});
    table->member("Indexes",{}).object->member("Append",{VbaValue::reference(extra)});
    assert(extra->member("Name",{}).asText()=="EnabledThenID");
    error([&] {primary->member("Name",{});},3420);
    auto liveIndexes=table->member("Indexes",{}).object;assert(liveIndexes->member("Count",{}).asNumber()==3);
    database->member("Execute",{VbaValue::string("INSERT INTO OwnTable (Label,Enabled) VALUES ('two',True)")});
    auto rejected=table->member("CreateIndex",{VbaValue::string("DuplicateEnabled")}).object;
    rejected->assign("Unique",VbaValue::logical(true));
    rejected->member("Fields",{}).object->member("Append",{rejected->member("CreateField",{VbaValue::string("Enabled")})});
    error([&] {liveIndexes->member("Append",{VbaValue::reference(rejected)});},3022);
    assert(table->member("Indexes",{}).object->member("Count",{}).asNumber()==3);
    table->member("Indexes",{}).object->member("Delete",{VbaValue::string("EnabledThenID")});
    error([&] {extra->member("Name",{});},3420);
    assert(table->member("Indexes",{}).object->member("Count",{}).asNumber()==2);
    table->member("Indexes",{}).object->member("Delete",{VbaValue::string("PrimaryKey")});assert(table->member("Indexes",{}).object->member("Count",{}).asNumber()==1);
    auto restoredPrimary=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;restoredPrimary->assign("Primary",VbaValue::logical(true));restoredPrimary->member("Fields",{}).object->member("Append",{restoredPrimary->member("CreateField",{VbaValue::string("ID")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(restoredPrimary)});assert(restoredPrimary->member("Primary",{}).truthy());
    auto rollbackIndex=table->member("CreateIndex",{VbaValue::string("RolledBack")}).object;
    rollbackIndex->member("Fields",{}).object->member("Append",{rollbackIndex->member("CreateField",{VbaValue::string("ID")})});
    auto workspace=linaccess::makeDaoEngine(db)->defaultMember({VbaValue::integer(0)},true).object;
    workspace->member("BeginTrans",{});
    table->member("Indexes",{}).object->member("Append",{VbaValue::reference(rollbackIndex)});
    workspace->member("Rollback",{});
    error([&] {rollbackIndex->member("Name",{});},3420);
    assert(table->member("Indexes",{}).object->member("Count",{}).asNumber()==2);
    // The earlier field wrapper predates index DDL; reacquire it for later deletion checks.
    field=table->member("Fields",{VbaValue::string("Label")}).object;
    auto pending=database->member("CreateTableDef",{VbaValue::string("Pending")}).object;
    auto fields=pending->member("Fields",{}).object;
    auto first=pending->member("CreateField",{VbaValue::string("A"),VbaValue::integer(4)}).object;
    auto second=pending->member("CreateField",{VbaValue::string("B"),VbaValue::integer(4)}).object;
    fields->member("Append",{VbaValue::reference(first)});fields->member("Append",{VbaValue::reference(second)});
    second->assign("Name",VbaValue::string("a"));
    error([&] {tables->member("Append",{VbaValue::reference(pending)});},3191);
    assert(!db.tables().contains("Pending"));second->assign("Name",VbaValue::string("B"));
    tables->member("Append",{VbaValue::reference(pending)});
    assert(fields->enumerate().size()==2);
    tables->member("Delete",{VbaValue::string("Pending")});
    error([&] {fields->enumerate();},3420);
    tables->member("Delete",{VbaValue::string("OwnTable")});
    error([&] {field->member("Name",{});},3420);
    // Force a physical index namespace collision after counter/table creation.
    // The enclosing schema transaction must remove every partial object.
    assert(query.exec("CREATE TABLE Occupied(value INTEGER)"));
    assert(query.exec("CREATE INDEX Collision_Key ON Occupied(value)"));
    auto collision=database->member("CreateTableDef",{VbaValue::string("Collision")}).object;
    auto identity=collision->member("CreateField",{VbaValue::string("ID"),VbaValue::integer(4),VbaValue::integer(99)}).object;
    assert(identity->member("Size",{}).asNumber()==4);
    identity->assign("Attributes",VbaValue::longInteger(16));
    collision->member("Fields",{}).object->member("Append",{VbaValue::reference(identity)});
    auto index=collision->member("CreateIndex",{VbaValue::string("Key")}).object;
    index->member("Fields",{}).object->member("Append",{index->member("CreateField",{VbaValue::string("ID")})});
    collision->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});
    error([&] {tables->member("Append",{VbaValue::reference(collision)});},3010);
    assert(!db.tables().contains("Collision"));
    assert(query.exec("SELECT COUNT(*) FROM _la_counter32_sequences WHERE table_name='Collision'") && query.next() && query.value(0).toInt()==0);query.finish();
    assert(query.exec("DROP INDEX Collision_Key"));
    tables->member("Append",{VbaValue::reference(collision)});
    assert(collision->member("Indexes",{}).object->member("Count",{}).asNumber()==1);
    database->member("Execute",{VbaValue::string("INSERT INTO Collision DEFAULT VALUES")});
    assert(query.exec("SELECT ID FROM Collision") && query.next() && query.value(0).toInt()==1);query.finish();
    auto ranges=database->member("CreateTableDef",{VbaValue::string("Ranges")}).object;
    auto rangeFields=ranges->member("Fields",{}).object;
    for(const auto& definition:std::vector<std::pair<std::string,int>>{{"SmallByte",2},{"SmallInteger",3},{"LargeInteger",4},{"Magnitude",7},{"Moment",8},{"Notes",12},{"Payload",11}}) rangeFields->member("Append",{ranges->member("CreateField",{VbaValue::string(definition.first),VbaValue::integer(static_cast<std::int16_t>(definition.second))})});
    tables->member("Append",{VbaValue::reference(ranges)});
    // INSERT SELECT bypasses the bounded VALUES-conversion path: real column
    // constraints must still prevent unrepresentable primitive storage.
    error([&] {database->member("Execute",{VbaValue::string("INSERT INTO Ranges(SmallByte) SELECT 256")});},6);
    error([&] {database->member("Execute",{VbaValue::string("INSERT INTO Ranges(SmallInteger) SELECT 32768")});},6);
    error([&] {database->member("Execute",{VbaValue::string("INSERT INTO Ranges(LargeInteger) SELECT 2147483648")});},6);
    database->member("Execute",{VbaValue::string("INSERT INTO Ranges(SmallByte,SmallInteger,LargeInteger) SELECT 255,-32768,2147483647")});
    assert(query.exec("SELECT SmallByte,SmallInteger,LargeInteger FROM Ranges") && query.next());assert(query.value(0).toInt()==255 && query.value(1).toInt()==-32768 && query.value(2).toInt()==2147483647);query.finish();
    query.prepare("INSERT INTO Ranges(Magnitude,Moment,Notes,Payload) VALUES(?,?,?,?)");
    query.addBindValue(std::numeric_limits<double>::max());query.addBindValue(QString("2026-11-08 00:00:00"));query.addBindValue(QString::fromUtf8("Technische Notiz\nÄÖÜ"));query.addBindValue(QByteArray::fromHex("0001ff"));assert(query.exec());
    assert(query.exec("SELECT Magnitude,Moment,Notes,Payload FROM Ranges WHERE Payload IS NOT NULL") && query.next());
    assert(query.value(0).toDouble()==std::numeric_limits<double>::max() && query.value(1).toString()=="2026-11-08 00:00:00" && query.value(2).toString()==QString::fromUtf8("Technische Notiz\nÄÖÜ") && query.value(3).toByteArray()==QByteArray::fromHex("0001ff"));query.finish();
    assert(!query.exec("INSERT INTO Ranges(Magnitude) VALUES('invalid')"));
    assert(!query.exec("INSERT INTO Ranges(Moment) VALUES('invalid')"));
    assert(!query.exec("INSERT INTO Ranges(Payload) VALUES('invalid')"));
    assert(!query.exec("INSERT INTO Ranges(Notes) VALUES(X'ff')"));
    assert(query.exec("SELECT COUNT(*) FROM Ranges") && query.next() && query.value(0).toInt()==2);query.finish();
    const auto altered=linaccess::executeVbaProcedure(R"VBA(Sub AlterSchema()
Dim table As DAO.TableDef
Dim field As DAO.Field
Set table=CurrentDb.CreateTableDef("Alterable")
table.Fields.Append table.CreateField("Original",dbLong)
CurrentDb.TableDefs.Append table
CurrentDb.Execute "INSERT INTO Alterable VALUES (41)"
Set table=CurrentDb.TableDefs("Alterable")
Set field=table.CreateField(Name:="Added",Type:=dbText,Size:=8)
field.DefaultValue="'initial'"
table.Fields.Append field
End Sub)VBA","AlterSchema",host);
    if(altered.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Alter builder error="<<altered.errorNumber<<", line="<<altered.line<<", reason="<<altered.explanation<<"\n";
    assert(altered.status==linaccess::VbaExecutionStatus::Completed);
    assert(query.exec("SELECT Original,Added FROM Alterable") && query.next() && query.value(0).toInt()==41 && query.value(1).toString()=="initial");query.finish();
    auto alterable=tables->member("Item",{VbaValue::string("Alterable")}).object;
    assert(alterable->member("Fields",{VbaValue::string("Added")}).object->member("Size",{}).asNumber()==8);
    assert(alterable->member("Indexes",{}).object->member("Count",{}).asNumber()==0);
    auto oldRows=database->member("OpenRecordset",{VbaValue::string("Alterable")}).object;
    auto oldValue=oldRows->member("Fields",{VbaValue::string("Added")}).object;
    auto oldClone=oldRows->member("Clone",{}).object;oldClone->member("MoveFirst",{});oldClone->member("Edit",{});oldClone->assignItem("Added",VbaValue::string("pending"));
    auto extraField=alterable->member("CreateField",{VbaValue::string("Extra"),VbaValue::integer(4)}).object;
    alterable->member("Fields",{}).object->member("Append",{VbaValue::reference(extraField)});
    error([&] {oldRows->member("EOF",{});},3420);error([&] {oldValue->member("Value",{});},3420);error([&] {oldClone->member("Update",{});},3420);
    oldRows->member("Requery",{});assert(oldRows->member("Fields",{}).object->member("Count",{}).asNumber()==3 && oldClone->member("EditMode",{}).asNumber()==0);
    assert(oldRows->item("Added").asText()=="initial");oldClone->member("Close",{});oldRows->member("Close",{});
    alterable->member("Fields",{}).object->member("Delete",{VbaValue::string("Extra")});
    auto dependency=alterable->member("CreateIndex",{VbaValue::string("AddedIndex")}).object;
    dependency->member("Fields",{}).object->member("Append",{dependency->member("CreateField",{VbaValue::string("Added")})});
    alterable->member("Indexes",{}).object->member("Append",{VbaValue::reference(dependency)});
    error([&] {alterable->member("Fields",{}).object->member("Delete",{VbaValue::string("Added")});},3251);
    alterable->member("Indexes",{}).object->member("Delete",{VbaValue::string("AddedIndex")});
    auto heldAdded=alterable->member("Fields",{VbaValue::string("Added")}).object;
    alterable->member("Fields",{}).object->member("Delete",{VbaValue::string("Added")});
    error([&] {heldAdded->member("Name",{});},3420);
    assert(alterable->member("Fields",{}).object->member("Count",{}).asNumber()==1 && alterable->member("Indexes",{}).object->member("Count",{}).asNumber()==0);
    auto requiredField=alterable->member("CreateField",{VbaValue::string("RequiredNoDefault"),VbaValue::integer(4)}).object;requiredField->assign("Required",VbaValue::logical(true));
    error([&] {alterable->member("Fields",{}).object->member("Append",{VbaValue::reference(requiredField)});},3314);
    auto counterField=alterable->member("CreateField",{VbaValue::string("Counter"),VbaValue::integer(4)}).object;counterField->assign("Attributes",VbaValue::longInteger(16));
    counterField->assign("DefaultValue",VbaValue::string("5"));
    error([&] {alterable->member("Fields",{}).object->member("Append",{VbaValue::reference(counterField)});},3251);
    auto reversible=alterable->member("CreateField",{VbaValue::string("Reverted"),VbaValue::integer(2)}).object;
    workspace->member("BeginTrans",{});alterable->member("Fields",{}).object->member("Append",{VbaValue::reference(reversible)});workspace->member("Rollback",{});
    error([&] {reversible->member("Size",{});},3420);
    assert(alterable->member("Fields",{}).object->member("Count",{}).asNumber()==1);
    error([&] {alterable->member("Fields",{}).object->member("Delete",{VbaValue::string("Original")});},3251);
    assert(query.exec("SELECT Original FROM Alterable") && query.next() && query.value(0).toInt()==41);query.finish();
    auto heldFields=alterable->member("Fields",{}).object;
    auto heldOriginal=heldFields->member("Item",{VbaValue::string("Original")}).object;
    auto heldIndexes=alterable->member("Indexes",{}).object;
    auto refreshField=alterable->member("CreateField",{VbaValue::string("RefreshField"),VbaValue::integer(4)}).object;
    heldFields->member("Append",{VbaValue::reference(refreshField)});
    error([&] {heldFields->member("Count",{});},3420);heldFields->member("Refresh",{});
    assert(heldFields->member("Count",{}).asNumber()==2);error([&] {heldOriginal->member("Name",{});},3420);
    heldIndexes->member("Refresh",{});assert(heldIndexes->member("Count",{}).asNumber()==0);
    auto refreshIndex=alterable->member("CreateIndex",{VbaValue::string("RefreshIndex")}).object;
    refreshIndex->member("Fields",{}).object->member("Append",{refreshIndex->member("CreateField",{VbaValue::string("Original")})});
    heldIndexes->member("Append",{VbaValue::reference(refreshIndex)});
    error([&] {heldIndexes->member("Count",{});},3420);heldIndexes->member("Refresh",{});
    auto oldIndex=heldIndexes->member("Item",{VbaValue::string("RefreshIndex")}).object;
    assert(heldIndexes->member("Count",{}).asNumber()==1);
    heldIndexes->member("Delete",{VbaValue::string("RefreshIndex")});heldIndexes->member("Refresh",{});
    assert(heldIndexes->member("Count",{}).asNumber()==0);error([&] {oldIndex->member("Name",{});},3420);
    heldFields->member("Refresh",{});
    auto temporaryField=alterable->member("CreateField",{VbaValue::string("Temporary"),VbaValue::integer(2)}).object;
    workspace->member("BeginTrans",{});heldFields->member("Append",{VbaValue::reference(temporaryField)});heldFields->member("Refresh",{});
    auto oldTemporary=heldFields->member("Item",{VbaValue::string("Temporary")}).object;assert(heldFields->member("Count",{}).asNumber()==3);
    workspace->member("Rollback",{});heldFields->member("Refresh",{});assert(heldFields->member("Count",{}).asNumber()==2);error([&] {oldTemporary->member("Name",{});},3420);
    tables->member("Delete",{VbaValue::string("Alterable")});
    auto replacement=database->member("CreateTableDef",{VbaValue::string("Alterable")}).object;
    replacement->member("Fields",{}).object->member("Append",{replacement->member("CreateField",{VbaValue::string("Original"),VbaValue::integer(4)})});tables->member("Append",{VbaValue::reference(replacement)});
    error([&] {heldFields->member("Refresh",{});},3420);error([&] {heldIndexes->member("Refresh",{});},3420);
}

void testAppendNativeAutoNumber() {
    using linaccess::VbaValue;
    QTemporaryDir directory;
    assert(directory.isValid());
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-append-counter");
    db.setDatabaseName(directory.filePath("counter.linaccess"));
    assert(db.open());
    Host host(db);
    const auto setup=linaccess::executeVbaProcedure(R"VBA(Sub BuildCounterTable()
Dim table As DAO.TableDef, index As DAO.Index, field As DAO.Field
Set table=CurrentDb.CreateTableDef("CounterAppend")
table.Fields.Append table.CreateField("K",dbLong)
table.Fields.Append table.CreateField("Payload",dbLongBinary)
Set index=table.CreateIndex("PrimaryKey")
index.Primary=True
Set field=index.CreateField("K")
field.Attributes=dbDescending
index.Fields.Append field
table.Indexes.Append index
CurrentDb.TableDefs.Append table
End Sub)VBA","BuildCounterTable",host);
    assert(setup.status==linaccess::VbaExecutionStatus::Completed);
    const auto error=[](const auto& operation,int expected) {
        int number=0;
        try {operation();} catch(const linaccess::VbaRuntimeError& failure) {
            number=failure.number;
            if(number!=expected) std::cerr<<"AutoNumber error "<<number<<": "<<failure.what()<<'\n';
        }
        assert(number==expected);
    };
    QSqlQuery sql(db);
    assert(sql.exec("PRAGMA foreign_keys=ON"));
    assert(sql.exec("INSERT INTO CounterAppend(rowid,K,Payload) VALUES(7,200,X'00FF'),(12,20,NULL),(20,100,X'AB')"));
    assert(sql.exec("CREATE VIEW CounterAppendView AS SELECT K,Payload FROM CounterAppend"));
    assert(sql.exec("CREATE TABLE CounterAudit(K INTEGER)"));
    assert(sql.exec("CREATE TRIGGER CounterAppendAudit AFTER INSERT ON CounterAppend BEGIN INSERT INTO CounterAudit VALUES(new.K); END"));
    auto database=host.currentDatabase();
    auto workspace=host.databaseEngine()->member("Workspaces",{VbaValue::integer(0)}).object;
    auto table=database->member("TableDefs",{VbaValue::string("CounterAppend")}).object;
    auto existingFields=table->member("Fields",{}).object;
    auto cursor=database->member("OpenRecordset",{VbaValue::string("CounterAppend")}).object;
    const auto newCounter=[&](const char* name) {
        auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(4)}).object;
        field->assign("Attributes",VbaValue::longInteger(16));
        return field;
    };
    const auto field=newCounter("Seq");
    const auto append=[&] {existingFields->member("Append",{VbaValue::reference(field)});};

    workspace->member("BeginTrans",{});
    error(append,3251);
    workspace->member("Rollback",{});
    existingFields->member("Refresh",{});
    cursor->member("Requery",{});

    // Fail after reconstruction and trigger/sequence creation. Reuse the same
    // field builder to prove that a failed append leaves it unattached.
    assert(sql.exec("CREATE TRIGGER BlockCounterAppend BEFORE UPDATE ON _la_table_schema "
                    "WHEN old.table_name='CounterAppend' BEGIN SELECT RAISE(ABORT,'blocked'); END"));
    existingFields->member("Refresh",{});
    error(append,3146);
    assert(existingFields->member("Count",{}).asNumber()==2);
    assert(sql.exec("SELECT count(*) FROM main.sqlite_schema WHERE name='_la_counter32_sequences' OR name LIKE '_la_counter32_%'") && sql.next() && sql.value(0).toInt()==0);
    sql.finish();
    assert(sql.exec("DROP TRIGGER BlockCounterAppend"));
    existingFields->member("Refresh",{});
    append();

    error([&] {existingFields->member("Count",{});},3420);
    error([&] {cursor->member("EOF",{});},3420);
    cursor->member("Requery",{});
    assert(cursor->member("Fields",{}).object->member("Count",{}).asNumber()==3);
    assert(field->member("Type",{}).asNumber()==4 && field->member("Size",{}).asNumber()==4);
    assert(field->member("Attributes",{}).asNumber()==17 && field->member("OrdinalPosition",{}).asNumber()==2);
    assert(!field->member("Required",{}).truthy() && field->member("DefaultValue",{}).asText().empty());
    assert(table->member("Indexes",{}).object->member("Count",{}).asNumber()==1);
    assert(sql.exec("SELECT rowid,K,Payload,Seq FROM CounterAppend ORDER BY rowid"));
    assert(sql.next() && sql.value(0).toInt()==7 && sql.value(1).toInt()==200 && sql.value(2).toByteArray()==QByteArray::fromHex("00ff") && sql.value(3).toInt()==1);
    assert(sql.next() && sql.value(0).toInt()==12 && sql.value(1).toInt()==20 && sql.value(2).isNull() && sql.value(3).toInt()==2);
    assert(sql.next() && sql.value(0).toInt()==20 && sql.value(1).toInt()==100 && sql.value(2).toByteArray()==QByteArray::fromHex("ab") && sql.value(3).toInt()==3);
    assert(!sql.next());
    assert(sql.exec("SELECT count(*) FROM CounterAudit") && sql.next() && sql.value(0).toInt()==0);sql.finish();
    assert(sql.exec("SELECT count(*) FROM CounterAppendView") && sql.next() && sql.value(0).toInt()==3);sql.finish();
    assert(sql.exec("PRAGMA foreign_keys") && sql.next() && sql.value(0).toInt()==1);sql.finish();
    assert(sql.exec("PRAGMA legacy_alter_table") && sql.next() && sql.value(0).toInt()==0);sql.finish();
    const auto another=newCounter("Another");
    error([&] {table->member("Fields",{}).object->member("Append",{VbaValue::reference(another)});},3090);
    error([&] {database->member("Execute",{VbaValue::string("UPDATE CounterAppend SET Seq=99 WHERE K=20")});},3113);

    workspace->member("BeginTrans",{});
    cursor->member("AddNew",{});
    assert(cursor->item("Seq").asNumber()==4);
    cursor->assignItem("K",VbaValue::longInteger(400));
    cursor->member("Update",{});
    workspace->member("Rollback",{});
    assert(sql.exec("SELECT count(*) FROM CounterAppend WHERE K=400") && sql.next() && sql.value(0).toInt()==0);sql.finish();
    sql.clear();
    db.close();
    assert(db.open());
    database=host.currentDatabase();
    sql=QSqlQuery(db);
    database->member("Execute",{VbaValue::string("INSERT INTO CounterAppend(K) VALUES(500)")});
    assert(sql.exec("SELECT Seq FROM CounterAppend WHERE K=500") && sql.next() && sql.value(0).toInt()==5);sql.finish();
    assert(sql.exec("SELECT K FROM CounterAudit") && sql.next() && sql.value(0).toInt()==500 && !sql.next());
    sql.finish();

    assert(sql.exec("CREATE TABLE CounterUnproven(K INT)"));
    auto unproven=database->member("TableDefs",{VbaValue::string("CounterUnproven")}).object;
    auto unprovenField=unproven->member("CreateField",{VbaValue::string("Seq"),VbaValue::integer(4)}).object;
    unprovenField->assign("Attributes",VbaValue::longInteger(16));
    error([&] {unproven->member("Fields",{}).object->member("Append",{VbaValue::reference(unprovenField)});},3251);
    assert(unproven->member("Fields",{}).object->member("Count",{}).asNumber()==1);

    auto empty=database->member("CreateTableDef",{VbaValue::string("CounterEmpty")}).object;
    empty->member("Fields",{}).object->member("Append",{empty->member("CreateField",{VbaValue::string("K"),VbaValue::integer(4)})});
    database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(empty)});
    auto emptyField=empty->member("CreateField",{VbaValue::string("Seq"),VbaValue::integer(4)}).object;
    emptyField->assign("Attributes",VbaValue::longInteger(16));
    empty->member("Fields",{}).object->member("Append",{VbaValue::reference(emptyField)});
    database->member("Execute",{VbaValue::string("INSERT INTO CounterEmpty DEFAULT VALUES")});
    assert(sql.exec("SELECT Seq FROM CounterEmpty") && sql.next() && sql.value(0).toInt()==1);
}

void testDetachedRelationCreation() {
    using linaccess::VbaValue;
    QTemporaryDir directory;assert(directory.isValid());
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-created-relations");db.setDatabaseName(directory.filePath("relations.linaccess"));assert(db.open());
    Host host(db);
    const auto result=linaccess::executeVbaProcedure(R"VBA(Sub BuildRelations()
Dim table As DAO.TableDef, relation As DAO.Relation, field As DAO.Field
Dim foreign As DAO.Property, relationProp As DAO.Property
Dim heldError As Long
Set table=CurrentDb.CreateTableDef("RelParent")
table.Fields.Append table.CreateField("ID",dbLong)
CurrentDb.TableDefs.Append table
Set table=CurrentDb.CreateTableDef("RelChild")
table.Fields.Append table.CreateField("ID",dbLong)
table.Fields.Append table.CreateField("ParentID",dbLong)
CurrentDb.TableDefs.Append table
Set relation=CurrentDb.CreateRelation(Name:="ParentChild",Table:="RelParent",ForeignTable:="RelChild",Attributes:=dbRelationDontEnforce)
Set relationProp=relation.Properties("Attributes")
relationProp.Value=dbRelationDontEnforce
If CStr(relation.Properties("Table"))<>"RelParent" Then Err.Raise 5
Set field=relation.CreateField("ID")
Set foreign=field.Properties("ForeignName")
field.Properties("ForeignName")="ParentID"
If CStr(foreign)<>"ParentID" Or foreign.Type<>dbText Then Err.Raise 5
relation.Fields.Append field
CurrentDb.Relations.Append relation
If CLng(relationProp)<>dbRelationDontEnforce Or CStr(foreign)<>"ParentID" Then Err.Raise 5
On Error Resume Next
foreign.Value="other"
heldError=Err.Number
Err.Clear
On Error GoTo 0
If heldError<>383 Then Err.Raise 5
If CStr(foreign)<>"ParentID" Then Err.Raise 5
If relation.Attributes<>dbRelationDontEnforce Or relation.Fields(0).ForeignName<>"ParentID" Then Err.Raise 5
CurrentDb.Execute "INSERT INTO RelParent VALUES (1)"
CurrentDb.Execute "INSERT INTO RelChild VALUES (1,999)"
End Sub)VBA","BuildRelations",host);
    if(result.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Relation builder error="<<result.errorNumber<<", line="<<result.line<<", reason="<<result.explanation<<"\n";
    assert(result.status==linaccess::VbaExecutionStatus::Completed);
    auto database=linaccess::makeDaoDatabase(db),relations=database->member("Relations",{}).object;
    assert(relations->member("Count",{}).asNumber()==1);
    auto original=relations->member("Item",{VbaValue::string("ParentChild")}).object;
    auto oldField=original->member("Fields",{VbaValue::string("ID")}).object;
    assert(oldField->member("ForeignName",{}).asText()=="ParentID");
    QSqlQuery sql(db);assert(sql.exec("PRAGMA foreign_key_list(RelChild)") && !sql.next());sql.finish();
    assert(sql.exec("SELECT ParentID FROM RelChild") && sql.next() && sql.value(0).toInt()==999);sql.finish();
    const auto error=[](const std::function<void()>& operation,int expected) {int number=0;try {operation();}catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;}assert(number==expected);};
    error([&] {database->member("Execute",{VbaValue::string("DROP TABLE RelParent")});},3251);
    auto child=database->member("TableDefs",{VbaValue::string("RelChild")}).object;
    error([&] {child->member("Fields",{}).object->member("Delete",{VbaValue::string("ParentID")});},3251);
    const auto build=[&](const std::string& name,const std::string& foreign,int attributes) {
        auto relation=database->member("CreateRelation",{VbaValue::string(name),VbaValue::string("RelParent"),VbaValue::string("RelChild"),VbaValue::longInteger(attributes)}).object;
        auto field=relation->member("CreateField",{VbaValue::string("ID")}).object;field->assign("ForeignName",VbaValue::string(foreign));relation->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});return relation;
    };
    auto unimplemented=build("Enforced","ParentID",0);error([&] {relations->member("Append",{VbaValue::reference(unimplemented)});},3251);
    auto missing=build("MissingField","Absent",2);error([&] {relations->member("Append",{VbaValue::reference(missing)});},3265);
    assert(relations->member("Count",{}).asNumber()==1);
    relations->member("Delete",{VbaValue::string("ParentChild")});error([&] {original->member("Name",{});},3420);error([&] {oldField->member("Name",{});},3420);
    auto replacement=build("ParentChild","ParentID",2);relations->member("Append",{VbaValue::reference(replacement)});
    auto fresh=relations->member("Item",{VbaValue::string("ParentChild")}).object;assert(fresh!=original);
    error([&] {original->member("Name",{});},3420);error([&] {oldField->member("Name",{});},3420);
    auto workspace=linaccess::makeDaoEngine(db)->defaultMember({VbaValue::integer(0)},true).object;
    workspace->member("BeginTrans",{});relations->member("Delete",{VbaValue::string("ParentChild")});workspace->member("Rollback",{});
    assert(relations->member("Count",{}).asNumber()==1);error([&] {fresh->member("Name",{});},3420);
    auto independent=QSqlDatabase::addDatabase("QSQLITE","dao-created-relations-reader");independent.setDatabaseName(db.databaseName());assert(independent.open());
    QSqlQuery observed(independent);assert(observed.exec("SELECT name,flags,parent_table,child_table,parent_column,child_column FROM _la_access_relations") && observed.next());
    assert(observed.value(0).toString()=="ParentChild" && observed.value(1).toInt()==2 && observed.value(2).toString()=="RelParent" && observed.value(3).toString()=="RelChild" && observed.value(4).toString()=="ID" && observed.value(5).toString()=="ParentID");observed.finish();independent.close();
    relations->member("Delete",{VbaValue::string("ParentChild")});
    child=database->member("TableDefs",{VbaValue::string("RelChild")}).object;child->member("Fields",{}).object->member("Delete",{VbaValue::string("ParentID")});
    database->member("TableDefs",{}).object->member("Delete",{VbaValue::string("RelParent")});
    assert(sql.exec("SELECT ID FROM RelChild") && sql.next() && sql.value(0).toInt()==1);sql.finish();
}

void testEnforcedNativeRelations() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-foreign-key-migration");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);assert(sql.exec("PRAGMA foreign_keys=ON"));
    auto database=linaccess::makeDaoDatabase(db),tables=database->member("TableDefs",{}).object;
    const auto field=[&](const std::shared_ptr<linaccess::VbaObject>& table,const char* name,int type,int size=0) {return table->member("CreateField",{VbaValue::string(name),VbaValue::integer(static_cast<std::int16_t>(type)),VbaValue::longInteger(size)}).object;};
    const auto primary=[&](const std::shared_ptr<linaccess::VbaObject>& table) {auto key=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;key->assign("Primary",VbaValue::logical(true));key->member("Fields",{}).object->member("Append",{key->member("CreateField",{VbaValue::string("ID")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(key)});};
    auto parent=database->member("CreateTableDef",{VbaValue::string("RIParent")}).object;parent->member("Fields",{}).object->member("Append",{VbaValue::reference(field(parent,"ID",4))});primary(parent);tables->member("Append",{VbaValue::reference(parent)});
    auto child=database->member("CreateTableDef",{VbaValue::string("RIChild")}).object;
    auto id=field(child,"ID",4);id->assign("Attributes",VbaValue::longInteger(16));child->member("Fields",{}).object->member("Append",{VbaValue::reference(id)});
    for(const auto& definition:std::vector<std::pair<const char*,int>>{{"ParentID",4},{"Payload",11},{"Note",10},{"Magnitude",7},{"Moment",8}}) {
        auto item=field(child,definition.first,definition.second,definition.second==10 ? 20 : 0);
        if(definition.second==7) item->assign("DefaultValue",VbaValue::string("1.25"));if(definition.second==8) item->assign("DefaultValue",VbaValue::string("'2026-11-08 00:00:00'"));
        child->member("Fields",{}).object->member("Append",{VbaValue::reference(item)});
    }
    primary(child);tables->member("Append",{VbaValue::reference(child)});
    auto lookup=child->member("CreateIndex",{VbaValue::string("ParentLookup")}).object;
    auto parentKey=lookup->member("CreateField",{VbaValue::string("ParentID")}).object;parentKey->assign("Attributes",VbaValue::longInteger(1));lookup->member("Fields",{}).object->member("Append",{VbaValue::reference(parentKey)});lookup->member("Fields",{}).object->member("Append",{lookup->member("CreateField",{VbaValue::string("ID")})});child->member("Indexes",{}).object->member("Append",{VbaValue::reference(lookup)});
    database->member("Execute",{VbaValue::string("ALTER TABLE RIChild ALTER COLUMN ID COUNTER(100,7)")});
    assert(sql.exec("CREATE TABLE migration_audit(value INTEGER)"));assert(sql.exec("CREATE TRIGGER migration_child_audit AFTER INSERT ON RIChild BEGIN INSERT INTO migration_audit VALUES(NEW.ID);END"));
    assert(sql.exec("CREATE VIEW migration_child_view AS SELECT rowid AS source_rowid,ID,ParentID,Payload,Note,Magnitude,Moment FROM RIChild"));
    database->member("Execute",{VbaValue::string("INSERT INTO RIParent VALUES (7)")});
    sql.prepare("INSERT INTO RIChild(ParentID,Payload,Note,Magnitude,Moment) VALUES(?,?,?,?,?)");
    for(int i=0;i<3;++i) {sql.bindValue(0,i==1 ? 999 : 7);sql.bindValue(1,QByteArray::fromHex("0001ff"));sql.bindValue(2,QString::fromUtf8("Prüfwert %1").arg(i));sql.bindValue(3,i==1 ? std::numeric_limits<double>::max() : 3.141592653589793);sql.bindValue(4,QString("2026-11-08 00:00:00"));assert(sql.exec());}sql.finish();
    database->member("Execute",{VbaValue::string("DELETE FROM RIChild WHERE ID=114")});
    auto oldRows=database->member("OpenRecordset",{VbaValue::string("RIChild")}).object;
    auto relations=database->member("Relations",{}).object;Host host(db);
    const auto cascadeFlags=linaccess::evaluateVbaExpression("dbRelationUpdateCascade Or dbRelationDeleteCascade",host,{});assert(cascadeFlags.asNumber()==4352);
    auto relation=database->member("CreateRelation",{VbaValue::string("RealForeignKey"),VbaValue::string("RIParent"),VbaValue::string("RIChild"),cascadeFlags}).object;
    auto link=relation->member("CreateField",{VbaValue::string("ID")}).object;link->assign("ForeignName",VbaValue::string("ParentID"));relation->member("Fields",{}).object->member("Append",{VbaValue::reference(link)});
    const auto error=[](const std::function<void()>& operation,int expected) {int number=0;try {operation();}catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;if(number!=expected) std::cerr<<"Unexpected migration error="<<number<<", reason="<<failure.what()<<"\n";}assert(number==expected);};
    error([&] {relations->member("Append",{VbaValue::reference(relation)});},3251);
    assert(oldRows->member("RecordCount",{}).asNumber()==2 && relations->member("Count",{}).asNumber()==0);
    assert(sql.exec("PRAGMA foreign_keys") && sql.next() && sql.value(0).toInt()==1);sql.finish();
    assert(sql.exec("PRAGMA legacy_alter_table") && sql.next() && sql.value(0).toInt()==0);sql.finish();
    assert(sql.exec("SELECT COUNT(*) FROM migration_audit") && sql.next() && sql.value(0).toInt()==3);sql.finish();
    database->member("Execute",{VbaValue::string("UPDATE RIChild SET ParentID=7 WHERE ID=107")});
    try {relations->member("Append",{VbaValue::reference(relation)});}catch(const linaccess::VbaRuntimeError& failure) {std::cerr<<"Native FK migration failed="<<failure.number<<", reason="<<failure.what()<<"\n";throw;}
    error([&] {oldRows->member("RecordCount",{});},3420);oldRows->member("Close",{});
    assert(sql.exec("PRAGMA foreign_key_list(RIChild)") && sql.next());assert(sql.value(2).toString()=="RIParent" && sql.value(5).toString()=="CASCADE" && sql.value(6).toString()=="CASCADE");sql.finish();
    assert(sql.exec("SELECT source_rowid,ID,Payload,Note,Magnitude FROM migration_child_view ORDER BY ID") && sql.next());
    assert(sql.value(0).toInt()==1 && sql.value(1).toInt()==100 && sql.value(2).toByteArray()==QByteArray::fromHex("0001ff") && sql.value(3).toString()==QString::fromUtf8("Prüfwert 0") && sql.value(4).toDouble()==3.141592653589793);
    assert(sql.next() && sql.value(0).toInt()==2 && sql.value(1).toInt()==107 && sql.value(4).toDouble()==std::numeric_limits<double>::max());sql.finish();
    assert(sql.exec("SELECT value FROM _la_counter32_sequences WHERE table_name='RIChild'") && sql.next() && sql.value(0).toInt()==114);sql.finish();
    assert(sql.exec("SELECT COUNT(*) FROM migration_audit") && sql.next() && sql.value(0).toInt()==3);sql.finish();
    child=tables->member("Item",{VbaValue::string("RIChild")}).object;
    assert(child->member("Indexes",{VbaValue::string("ParentLookup")}).object->member("Fields",{VbaValue::string("ParentID")}).object->member("Attributes",{}).asNumber()==1);
    database->member("Execute",{VbaValue::string("UPDATE RIParent SET ID=8 WHERE ID=7")});assert(sql.exec("SELECT COUNT(*) FROM RIChild WHERE ParentID=8") && sql.next() && sql.value(0).toInt()==2);sql.finish();
    database->member("Execute",{VbaValue::string("DELETE FROM RIParent WHERE ID=8")});assert(sql.exec("SELECT COUNT(*) FROM RIChild") && sql.next() && sql.value(0).toInt()==0);sql.finish();
    database->member("Execute",{VbaValue::string("INSERT INTO RIParent VALUES(9)")});
    error([&] {database->member("Execute",{VbaValue::string("INSERT INTO RIChild(ParentID) VALUES(999)")});},3146);
    database->member("Execute",{VbaValue::string("INSERT INTO RIChild(ParentID) VALUES(9)")});assert(sql.exec("SELECT ID FROM RIChild") && sql.next() && sql.value(0).toInt()==128);sql.finish();
    auto grandchild=database->member("CreateTableDef",{VbaValue::string("RIGrandChild")}).object;
    grandchild->member("Fields",{}).object->member("Append",{VbaValue::reference(field(grandchild,"ID",4))});grandchild->member("Fields",{}).object->member("Append",{VbaValue::reference(field(grandchild,"ChildID",4))});primary(grandchild);tables->member("Append",{VbaValue::reference(grandchild)});
    database->member("Execute",{VbaValue::string("INSERT INTO RIGrandChild VALUES(1,128)")});
    auto descendant=database->member("CreateRelation",{VbaValue::string("ChildGrandChild"),VbaValue::string("RIChild"),VbaValue::string("RIGrandChild"),VbaValue::longInteger(4096)}).object;
    auto descendantField=descendant->member("CreateField",{VbaValue::string("ID")}).object;descendantField->assign("ForeignName",VbaValue::string("ChildID"));descendant->member("Fields",{}).object->member("Append",{VbaValue::reference(descendantField)});relations->member("Append",{VbaValue::reference(descendant)});
    assert(relations->member("Count",{}).asNumber()==2);
    relations->member("Delete",{VbaValue::string("RealForeignKey")});
    assert(sql.exec("SELECT ChildID FROM RIGrandChild") && sql.next() && sql.value(0).toInt()==128);sql.finish();
    assert(sql.exec("PRAGMA foreign_key_list(RIChild)") && !sql.next());sql.finish();
    database->member("Execute",{VbaValue::string("INSERT INTO RIChild(ParentID) VALUES(999)")});assert(sql.exec("SELECT ID FROM RIChild WHERE ParentID=999") && sql.next() && sql.value(0).toInt()==135);sql.finish();
    assert(sql.exec("PRAGMA foreign_keys") && sql.next() && sql.value(0).toInt()==1);sql.finish();
    auto workspace=linaccess::makeDaoEngine(db)->defaultMember({VbaValue::integer(0)},true).object;
    workspace->member("BeginTrans",{});error([&] {relations->member("Delete",{VbaValue::string("ChildGrandChild")});},3251);workspace->member("Rollback",{});
    assert(relations->member("Count",{}).asNumber()==1);
    // Model a native table customized outside the supported schema writer.
    // Its extra validation must survive refusal rather than disappear in rebuild.
    assert(sql.exec("CREATE TABLE CustomChild(ParentID INTEGER4 CHECK(ParentID>0))"));assert(sql.exec("INSERT INTO CustomChild VALUES(9)"));
    const QJsonArray customFields{QJsonObject{{"name","ParentID"},{"source_type","INT"},{"source_origin","DAO_NATIVE"},{"source_size",0},{"native_attributes",1},{"native_required",false}}};
    sql.prepare("INSERT INTO _la_table_schema VALUES('CustomChild',?)");sql.addBindValue(QJsonDocument(customFields).toJson(QJsonDocument::Compact));assert(sql.exec());
    const QJsonObject customIndexes{{"version",1},{"source_table","CustomChild"},{"columns",QJsonArray{"ParentID"}},{"indexes",QJsonArray{}}};
    sql.prepare("INSERT INTO _la_access_indexes VALUES('CustomChild',?)");sql.addBindValue(QString::fromUtf8(QJsonDocument(customIndexes).toJson(QJsonDocument::Compact)));assert(sql.exec());sql.finish();
    auto custom=database->member("CreateRelation",{VbaValue::string("CustomGuard"),VbaValue::string("RIParent"),VbaValue::string("CustomChild")}).object;
    auto customField=custom->member("CreateField",{VbaValue::string("ID")}).object;customField->assign("ForeignName",VbaValue::string("ParentID"));custom->member("Fields",{}).object->member("Append",{VbaValue::reference(customField)});
    error([&] {relations->member("Append",{VbaValue::reference(custom)});},3251);
    assert(!sql.exec("INSERT INTO CustomChild VALUES(-1)"));assert(sql.exec("SELECT ParentID FROM CustomChild") && sql.next() && sql.value(0).toInt()==9);sql.finish();
    assert(sql.exec("PRAGMA foreign_keys") && sql.next() && sql.value(0).toInt()==1);sql.finish();
}

void testOneToOneNativeRelations() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-one-to-one");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);assert(sql.exec("PRAGMA foreign_keys=ON"));
    auto database=linaccess::makeDaoDatabase(db),tables=database->member("TableDefs",{}).object;
    for(const auto& name:{"UniqueParent","UniqueChild"}) {
        auto table=database->member("CreateTableDef",{VbaValue::string(name)}).object;
        table->member("Fields",{}).object->member("Append",{table->member("CreateField",{VbaValue::string("ID"),VbaValue::integer(4)})});
        if(std::string(name)=="UniqueChild") table->member("Fields",{}).object->member("Append",{table->member("CreateField",{VbaValue::string("ParentID"),VbaValue::integer(4)})});
        auto key=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;key->assign("Primary",VbaValue::logical(true));key->member("Fields",{}).object->member("Append",{key->member("CreateField",{VbaValue::string("ID")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(key)});tables->member("Append",{VbaValue::reference(table)});
    }
    auto relations=database->member("Relations",{}).object;
    const auto build=[&](const std::string& name,int flags) {auto relation=database->member("CreateRelation",{VbaValue::string(name),VbaValue::string("UniqueParent"),VbaValue::string("UniqueChild"),VbaValue::longInteger(flags)}).object;auto field=relation->member("CreateField",{VbaValue::string("ID")}).object;field->assign("ForeignName",VbaValue::string("ParentID"));relation->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});return relation;};
    const auto error=[](const std::function<void()>& operation,int expected) {int number=0;try {operation();}catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;}assert(number==expected);};
    auto relation=build("UniqueMapping",1);error([&] {relations->member("Append",{VbaValue::reference(relation)});},3251);
    assert(relations->member("Count",{}).asNumber()==0);
    auto child=tables->member("Item",{VbaValue::string("UniqueChild")}).object;
    auto unique=child->member("CreateIndex",{VbaValue::string("ParentUnique")}).object;unique->assign("Unique",VbaValue::logical(true));unique->member("Fields",{}).object->member("Append",{unique->member("CreateField",{VbaValue::string("ParentID")})});child->member("Indexes",{}).object->member("Append",{VbaValue::reference(unique)});
    relations->member("Append",{VbaValue::reference(relation)});assert(relation->member("Attributes",{}).asNumber()==1);
    error([&] {tables->member("Item",{VbaValue::string("UniqueParent")}).object->member("Indexes",{}).object->member("Delete",{VbaValue::string("PrimaryKey")});},3251);
    database->member("Execute",{VbaValue::string("INSERT INTO UniqueParent VALUES(10)")});database->member("Execute",{VbaValue::string("INSERT INTO UniqueChild VALUES(1,10)")});
    error([&] {database->member("Execute",{VbaValue::string("INSERT INTO UniqueChild VALUES(2,10)")});},3022);
    error([&] {database->member("Execute",{VbaValue::string("INSERT INTO UniqueChild VALUES(2,999)")});},3146);
    child=tables->member("Item",{VbaValue::string("UniqueChild")}).object;error([&] {child->member("Indexes",{}).object->member("Delete",{VbaValue::string("ParentUnique")});},3251);
    auto parentKey=tables->member("Item",{VbaValue::string("UniqueParent")}).object->member("Fields",{VbaValue::string("ID")}).object;
    parentKey->assign("Name",VbaValue::string("Parent Key"));assert(parentKey->member("Name",{}).asText()=="Parent Key");
    child->member("Fields",{VbaValue::string("ParentID")}).object->assign("Name",VbaValue::string("Foreign Key"));
    assert(sql.exec("PRAGMA foreign_key_list(UniqueChild)") && sql.next() && sql.value(3).toString()=="Foreign Key" && sql.value(4).toString()=="Parent Key");sql.finish();
    auto renamedRelation=relations->member("Item",{VbaValue::string("UniqueMapping")}).object;
    auto renamedRelationField=renamedRelation->member("Fields",{VbaValue::string("Parent Key")}).object;assert(renamedRelationField->member("ForeignName",{}).asText()=="Foreign Key");
    error([&] {database->member("Execute",{VbaValue::string("INSERT INTO UniqueChild VALUES(2,999)")});},3146);
    parentKey=tables->member("Item",{VbaValue::string("UniqueParent")}).object->member("Fields",{VbaValue::string("Parent Key")}).object;parentKey->assign("Name",VbaValue::string("ID"));child->member("Fields",{VbaValue::string("Foreign Key")}).object->assign("Name",VbaValue::string("ParentID"));
    relations->member("Delete",{VbaValue::string("UniqueMapping")});database->member("Execute",{VbaValue::string("INSERT INTO UniqueChild VALUES(2,999)")});
    auto logical=build("LogicalUnique",3);relations->member("Append",{VbaValue::reference(logical)});assert(logical->member("Attributes",{}).asNumber()==3);
    child=tables->member("Item",{VbaValue::string("UniqueChild")}).object;error([&] {child->member("Indexes",{}).object->member("Delete",{VbaValue::string("ParentUnique")});},3251);
    relations->member("Delete",{VbaValue::string("LogicalUnique")});child->member("Indexes",{}).object->member("Delete",{VbaValue::string("ParentUnique")});
    assert(sql.exec("SELECT COUNT(*) FROM UniqueChild") && sql.next() && sql.value(0).toInt()==2);sql.finish();
}

void testNativeFieldPropertyChanges() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-field-properties");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    auto database=linaccess::makeDaoDatabase(db),tables=database->member("TableDefs",{}).object;
    auto table=database->member("CreateTableDef",{VbaValue::string("PropertyRows")}).object;
    for(const auto& definition:std::vector<std::pair<const char*,int>>{{"ID",4},{"Label",10},{"Optional",4},{"Payload",11},{"Magnitude",7},{"Moment",8},{"Enabled",1}}) {
        auto field=table->member("CreateField",{VbaValue::string(definition.first),VbaValue::integer(static_cast<std::int16_t>(definition.second)),VbaValue::longInteger(definition.second==10 ? 12 : 0)}).object;
        if(std::string(definition.first)=="ID") field->assign("Attributes",VbaValue::longInteger(16));
        if(definition.second==10) field->assign("DefaultValue",VbaValue::string("'old'"));if(definition.second==7) field->assign("DefaultValue",VbaValue::string("1.25"));if(definition.second==8) field->assign("DefaultValue",VbaValue::string("'2026-11-08 00:00:00'"));
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    }
    auto primary=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;primary->assign("Primary",VbaValue::logical(true));primary->member("Fields",{}).object->member("Append",{primary->member("CreateField",{VbaValue::string("ID")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(primary)});tables->member("Append",{VbaValue::reference(table)});
    sql.prepare("INSERT INTO PropertyRows(Label,Payload,Magnitude) VALUES(?,?,?)");for(const auto& value:{"keep","long value"}) {sql.bindValue(0,QString(value));sql.bindValue(1,QByteArray::fromHex("0001ff"));sql.bindValue(2,std::numeric_limits<double>::max());assert(sql.exec());}sql.finish();
    const auto error=[](const std::function<void()>& operation,int expected) {int number=0;try {operation();}catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;if(number!=expected) std::cerr<<"Field edit error="<<number<<", reason="<<failure.what()<<"\n";}assert(number==expected);};
    auto definition=tables->member("Item",{VbaValue::string("PropertyRows")}).object;
    auto label=definition->member("Fields",{VbaValue::string("Label")}).object;
    error([&] {label->assign("Size",VbaValue::longInteger(4));},3163);assert(label->member("Size",{}).asNumber()==12);
    linaccess::updateNativeFieldProperties(db,"PropertyRows","Optional",{{"Required",VbaValue::logical(false)}});
    error([&] {linaccess::updateNativeFieldProperties(db,"PropertyRows","Optional",{{"Required",VbaValue::logical(true)},{"DefaultValue",VbaValue::string("7")}});},3314);
    auto rows=database->member("OpenRecordset",{VbaValue::string("PropertyRows")}).object;auto clone=rows->member("Clone",{}).object;clone->member("MoveFirst",{});clone->member("Edit",{});clone->assignItem("Label",VbaValue::string("pending"));
    Host host(db);const auto changed=linaccess::executeVbaProcedure(R"VBA(Sub EditProperties()
Dim field As DAO.Field
Set field=CurrentDb.TableDefs("PropertyRows").Fields("Label")
field.Size=20
If field.Size<>20 Then Err.Raise 5
field.DefaultValue="'new'"
field.Required=True
If Not field.Required Then Err.Raise 5
End Sub)VBA","EditProperties",host);
    if(changed.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"VBA field properties="<<changed.errorNumber<<", line="<<changed.line<<", reason="<<changed.explanation<<"\n";
    assert(changed.status==linaccess::VbaExecutionStatus::Completed);
    error([&] {rows->member("RecordCount",{});},3420);error([&] {clone->member("Update",{});},3420);rows->member("Requery",{});assert(clone->member("EditMode",{}).asNumber()==0 && rows->item("Label").asText()=="keep");clone->member("Close",{});rows->member("Close",{});
    assert(definition->member("Fields",{VbaValue::string("Label")}).object->member("Size",{}).asNumber()==20);
    assert(sql.exec("SELECT Label,Payload,Magnitude FROM PropertyRows ORDER BY ID") && sql.next());assert(sql.value(0).toString()=="keep" && sql.value(1).toByteArray()==QByteArray::fromHex("0001ff") && sql.value(2).toDouble()==std::numeric_limits<double>::max());assert(sql.next() && sql.value(0).toString()=="long value");sql.finish();
    database->member("Execute",{VbaValue::string("INSERT INTO PropertyRows DEFAULT VALUES")});assert(sql.exec("SELECT ID,Label FROM PropertyRows WHERE ID=3") && sql.next() && sql.value(1).toString()=="new");sql.finish();
    linaccess::updateNativeFieldProperties(db,"PropertyRows","Label",{{"Size",VbaValue::longInteger(10)},{"DefaultValue",VbaValue::string("'future'")},{"Required",VbaValue::logical(true)}});
    error([&] {linaccess::updateNativeFieldProperties(db,"PropertyRows","Label",{{"Size",VbaValue::longInteger(4)},{"DefaultValue",VbaValue::string("'x'")}});},3163);
    assert(definition->member("Fields",{VbaValue::string("Label")}).object->member("Size",{}).asNumber()==10);
    database->member("Execute",{VbaValue::string("INSERT INTO PropertyRows DEFAULT VALUES")});assert(sql.exec("SELECT Label FROM PropertyRows WHERE ID=4") && sql.next() && sql.value(0).toString()=="future");sql.finish();
    assert(sql.exec("SELECT COUNT(*) FROM PropertyRows WHERE Optional IS NULL") && sql.next() && sql.value(0).toInt()==4);sql.finish();
    auto optional=definition->member("Fields",{VbaValue::string("Optional")}).object;assert(!optional->member("Required",{}).truthy() && optional->member("DefaultValue",{}).asText().empty());error([&] {optional->assign("DefaultValue",VbaValue::string("2147483648"));},6);
    definition->member("Fields",{VbaValue::string("Enabled")}).object->assign("DefaultValue",VbaValue::string("1"));definition->member("Fields",{VbaValue::string("Moment")}).object->assign("DefaultValue",VbaValue::string("'2027-01-02'"));
    database->member("Execute",{VbaValue::string("INSERT INTO PropertyRows DEFAULT VALUES")});assert(sql.exec("SELECT ID,Enabled,Moment FROM PropertyRows WHERE ID=5") && sql.next() && sql.value(1).toInt()==-1 && sql.value(2).toString()=="2027-01-02 00:00:00");sql.finish();
    auto workspace=linaccess::makeDaoEngine(db)->defaultMember({VbaValue::integer(0)},true).object;workspace->member("BeginTrans",{});error([&] {definition->member("Fields",{VbaValue::string("Label")}).object->assign("Size",VbaValue::longInteger(11));},3251);workspace->member("Rollback",{});
    auto keyParent=database->member("CreateTableDef",{VbaValue::string("PropertyParent")}).object;keyParent->member("Fields",{}).object->member("Append",{keyParent->member("CreateField",{VbaValue::string("Label"),VbaValue::integer(10),VbaValue::longInteger(10)})});tables->member("Append",{VbaValue::reference(keyParent)});
    auto relation=database->member("CreateRelation",{VbaValue::string("PropertyMapping"),VbaValue::string("PropertyParent"),VbaValue::string("PropertyRows"),VbaValue::longInteger(2)}).object;auto link=relation->member("CreateField",{VbaValue::string("Label")}).object;link->assign("ForeignName",VbaValue::string("Label"));relation->member("Fields",{}).object->member("Append",{VbaValue::reference(link)});database->member("Relations",{}).object->member("Append",{VbaValue::reference(relation)});
    label=definition->member("Fields",{VbaValue::string("Label")}).object;error([&] {label->assign("Size",VbaValue::longInteger(11));},3251);error([&] {label->assign("Required",VbaValue::logical(false));},3251);
    database->member("Relations",{}).object->member("Delete",{VbaValue::string("PropertyMapping")});label->assign("Required",VbaValue::logical(false));assert(!label->member("Required",{}).truthy());
    assert(sql.exec("PRAGMA foreign_keys") && sql.next() && sql.value(0).toInt()==0);sql.finish();
    assert(sql.exec("SELECT value FROM _la_counter32_sequences WHERE table_name='PropertyRows'") && sql.next() && sql.value(0).toInt()==5);sql.finish();
    auto labelIndex=definition->member("CreateIndex",{VbaValue::string("LabelDescending")}).object;auto labelIndexField=labelIndex->member("CreateField",{VbaValue::string("Label")}).object;labelIndexField->assign("Attributes",VbaValue::longInteger(1));labelIndex->member("Fields",{}).object->member("Append",{VbaValue::reference(labelIndexField)});definition->member("Indexes",{}).object->member("Append",{VbaValue::reference(labelIndex)});
    assert(sql.exec("CREATE VIEW property_label_view AS SELECT Label AS observed_label FROM PropertyRows"));
    assert(sql.exec("CREATE TABLE rename_audit(value TEXT)"));assert(sql.exec("CREATE TRIGGER property_label_audit AFTER UPDATE OF Label ON PropertyRows BEGIN INSERT INTO rename_audit VALUES(new.Label); END"));
    auto renameCursor=database->member("OpenRecordset",{VbaValue::string("PropertyRows")}).object;
    auto heldFields=definition->member("Fields",{}).object;label=heldFields->member("Item",{VbaValue::string("Label")}).object;
    error([&] {label->assign("Name",VbaValue::string("Optional"));},3191);error([&] {label->assign("Name",VbaValue::string("rowid"));},3251);
    label->assign("Name",VbaValue::string("Beschriftung ä"));assert(label->member("Name",{}).asText()=="Beschriftung ä");assert(label->member("Size",{}).asNumber()==10);
    error([&] {renameCursor->member("RecordCount",{});},3420);renameCursor->member("Requery",{});assert(renameCursor->item("Beschriftung ä").asText()=="keep");
    error([&] {heldFields->member("Count",{});},3420);heldFields->member("Refresh",{});assert(heldFields->member("Item",{VbaValue::string("Beschriftung ä")}).object->member("Size",{}).asNumber()==10);
    assert(sql.exec("SELECT observed_label FROM property_label_view ORDER BY observed_label") && sql.next());sql.finish();
    assert(sql.exec("UPDATE PropertyRows SET [Beschriftung ä]='updated' WHERE ID=1"));assert(sql.exec("SELECT value FROM rename_audit") && sql.next() && sql.value(0).toString()=="updated");sql.finish();
    auto renamedIndex=definition->member("Indexes",{VbaValue::string("LabelDescending")}).object;assert(renamedIndex->member("Fields",{VbaValue::integer(0)}).object->member("Name",{}).asText()=="Beschriftung ä");
    assert(sql.exec("SELECT ID,Payload,Magnitude FROM PropertyRows WHERE ID=1") && sql.next() && sql.value(1).toByteArray()==QByteArray::fromHex("0001ff") && sql.value(2).toDouble()==std::numeric_limits<double>::max());sql.finish();
    database->member("Execute",{VbaValue::string("INSERT INTO PropertyRows DEFAULT VALUES")});assert(sql.exec("SELECT ID,[Beschriftung ä] FROM PropertyRows WHERE ID=6") && sql.next() && sql.value(1).toString()=="future");sql.finish();
    definition->member("Fields",{VbaValue::string("Beschriftung ä")}).object->assign("Name",VbaValue::string("beschriftung ä"));assert(definition->member("Fields",{VbaValue::string("beschriftung ä")}).object->member("Name",{}).asText()=="beschriftung ä");
    auto nonempty=definition->member("Fields",{VbaValue::string("beschriftung ä")}).object;assert(nonempty->member("AllowZeroLength",{}).truthy());nonempty->assign("AllowZeroLength",VbaValue::logical(false));assert(!nonempty->member("AllowZeroLength",{}).truthy());
    error([&] {database->member("Execute",{VbaValue::string("INSERT INTO PropertyRows([beschriftung ä]) VALUES('')")});},3315);
    database->member("Execute",{VbaValue::string("INSERT INTO PropertyRows([beschriftung ä]) VALUES(' ')")});database->member("Execute",{VbaValue::string("INSERT INTO PropertyRows([beschriftung ä]) VALUES(NULL)")});
    error([&] {database->member("Execute",{VbaValue::string("UPDATE PropertyRows SET [beschriftung ä]=''")});},3315);
    assert(sql.exec("SELECT COUNT(*) FROM PropertyRows WHERE [beschriftung ä]=''") && sql.next() && sql.value(0).toInt()==0);sql.finish();
    error([&] {definition->member("Fields",{VbaValue::string("Optional")}).object->assign("AllowZeroLength",VbaValue::logical(false));},3251);
    linaccess::updateNativeFieldProperties(db,"PropertyRows","beschriftung ä",{{"AllowZeroLength",VbaValue::logical(true)},{"DefaultValue",VbaValue::string("''")}});database->member("Execute",{VbaValue::string("INSERT INTO PropertyRows DEFAULT VALUES")});
    nonempty=definition->member("Fields",{VbaValue::string("beschriftung ä")}).object;error([&] {nonempty->assign("AllowZeroLength",VbaValue::logical(false));},3315);assert(nonempty->member("AllowZeroLength",{}).truthy());
    auto memo=definition->member("CreateField",{VbaValue::string("Memo"),VbaValue::integer(12)}).object;memo->assign("AllowZeroLength",VbaValue::logical(false));memo->assign("DefaultValue",VbaValue::string("'memo'"));definition->member("Fields",{}).object->member("Append",{VbaValue::reference(memo)});
    error([&] {database->member("Execute",{VbaValue::string("INSERT INTO PropertyRows(Memo) VALUES('')")});},3315);memo->assign("AllowZeroLength",VbaValue::logical(true));database->member("Execute",{VbaValue::string("INSERT INTO PropertyRows(Memo) VALUES('')")});
    auto zeroTable=database->member("CreateTableDef",{VbaValue::string("ZeroCreation")}).object;auto zeroField=zeroTable->member("CreateField",{VbaValue::string("TextValue"),VbaValue::integer(10),VbaValue::longInteger(8)}).object;zeroField->assign("Required",VbaValue::logical(true));zeroField->assign("AllowZeroLength",VbaValue::logical(false));zeroTable->member("Fields",{}).object->member("Append",{VbaValue::reference(zeroField)});tables->member("Append",{VbaValue::reference(zeroTable)});
    error([&] {database->member("Execute",{VbaValue::string("INSERT INTO ZeroCreation VALUES('')")});},3315);error([&] {database->member("Execute",{VbaValue::string("INSERT INTO ZeroCreation VALUES(NULL)")});},3314);
    auto zeroCursor=database->member("OpenRecordset",{VbaValue::string("ZeroCreation")}).object;auto zeroMetadata=zeroCursor->member("Fields",{VbaValue::string("TextValue")}).object;assert(zeroMetadata->member("Required",{}).truthy() && !zeroMetadata->member("AllowZeroLength",{}).truthy());error([&] {zeroMetadata->assign("AllowZeroLength",VbaValue::logical(true));},383);auto zeroClone=zeroCursor->member("Clone",{}).object;assert(!zeroClone->member("Fields",{VbaValue::string("TextValue")}).object->member("AllowZeroLength",{}).truthy());zeroCursor->member("AddNew",{});zeroCursor->assign("TextValue",VbaValue::string(""));error([&] {zeroCursor->member("Update",{});},3315);zeroCursor->assign("TextValue",VbaValue::string("kept"));zeroCursor->member("Update",{});assert(sql.exec("SELECT TextValue FROM ZeroCreation") && sql.next() && sql.value(0).toString()=="kept");sql.finish();
    const auto buildReentry=[&] {auto object=database->member("CreateTableDef",{VbaValue::string("FieldReentry")}).object;object->member("Fields",{}).object->member("Append",{object->member("CreateField",{VbaValue::string("Label"),VbaValue::integer(10),VbaValue::longInteger(8)})});tables->member("Append",{VbaValue::reference(object)});};buildReentry();
    auto held=tables->member("Item",{VbaValue::string("FieldReentry")}).object->member("Fields",{VbaValue::string("Label")}).object;
    class ReplacingValue final:public linaccess::VbaObject {public:std::function<void()> callback;bool hasScalarDefault() const override {return true;}VbaValue scalarValue() override {callback();return VbaValue::longInteger(16);}VbaValue member(std::string_view,const std::vector<VbaValue>&) override {throw linaccess::VbaRuntimeError(438,"No member");}};
    auto replacing=std::make_shared<ReplacingValue>();replacing->callback=[&] {tables->member("Delete",{VbaValue::string("FieldReentry")});buildReentry();};error([&] {held->assign("Size",VbaValue::reference(replacing));},3420);
    assert(tables->member("Item",{VbaValue::string("FieldReentry")}).object->member("Fields",{VbaValue::string("Label")}).object->member("Size",{}).asNumber()==8);
}

void testExistingNativePrimaryIndexes() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-existing-native-primary");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    auto database=linaccess::makeDaoDatabase(db),tables=database->member("TableDefs",{}).object;
    auto table=database->member("CreateTableDef",{VbaValue::string("PrimaryRows")}).object;
    for(const auto& item:std::vector<std::pair<const char*,int>>{{"ID",4},{"Code",10},{"GroupID",4},{"Payload",11}}) {
        auto field=table->member("CreateField",{VbaValue::string(item.first),VbaValue::integer(static_cast<std::int16_t>(item.second)),VbaValue::longInteger(item.second==10 ? 12 : 0)}).object;
        if(std::string(item.first)=="ID") field->assign("Attributes",VbaValue::longInteger(16));if(item.second==10) field->assign("AllowZeroLength",VbaValue::logical(false));table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    }
    tables->member("Append",{VbaValue::reference(table)});
    auto lookup=table->member("CreateIndex",{VbaValue::string("GroupDescending")}).object;auto lookupField=lookup->member("CreateField",{VbaValue::string("GroupID")}).object;lookupField->assign("Attributes",VbaValue::longInteger(1));lookup->member("Fields",{}).object->member("Append",{VbaValue::reference(lookupField)});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(lookup)});
    assert(sql.exec("CREATE TABLE primary_audit(value INTEGER)"));assert(sql.exec("CREATE TRIGGER primary_rows_audit AFTER INSERT ON PrimaryRows BEGIN INSERT INTO primary_audit VALUES(new.ID); END"));assert(sql.exec("CREATE VIEW primary_rows_view AS SELECT Code AS observed FROM PrimaryRows"));
    sql.prepare("INSERT INTO PrimaryRows(Code,GroupID,Payload) VALUES(?,?,?)");for(int row=0;row<2;++row) {sql.bindValue(0,"a");sql.bindValue(1,7+row);sql.bindValue(2,QByteArray::fromHex(row==0 ? "0001ff" : "dead"));assert(sql.exec());}sql.finish();
    const auto error=[](const std::function<void()>& operation,int expected) {int number=0;try {operation();}catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;if(number!=expected) std::cerr<<"Primary edit error="<<number<<", reason="<<failure.what()<<"\n";}assert(number==expected);};
    const auto build=[&](const char* name) {auto index=table->member("CreateIndex",{VbaValue::string(name)}).object;index->assign("Primary",VbaValue::logical(true));auto field=index->member("CreateField",{VbaValue::string("Code")}).object;field->assign("Attributes",VbaValue::longInteger(1));index->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});return index;};
    auto primary=build("CodePrimary");error([&] {table->member("Indexes",{}).object->member("Append",{VbaValue::reference(primary)});},3022);assert(table->member("Indexes",{}).object->member("Count",{}).asNumber()==1);
    database->member("Execute",{VbaValue::string("UPDATE PrimaryRows SET Code=NULL WHERE ID=2")});error([&] {table->member("Indexes",{}).object->member("Append",{VbaValue::reference(primary)});},3314);database->member("Execute",{VbaValue::string("UPDATE PrimaryRows SET Code='b' WHERE ID=2")});
    auto cursor=database->member("OpenRecordset",{VbaValue::string("PrimaryRows")}).object,clone=cursor->member("Clone",{}).object;
    table->member("Indexes",{}).object->member("Append",{VbaValue::reference(primary)});assert(primary->member("Primary",{}).truthy() && primary->member("Unique",{}).truthy());
    error([&] {cursor->member("RecordCount",{});},3420);error([&] {clone->member("RecordCount",{});},3420);cursor->member("Requery",{});assert(clone->member("RecordCount",{}).asNumber()==2);
    assert(sql.exec("PRAGMA table_info(PrimaryRows)"));bool codeKey=false;while(sql.next()) if(sql.value(1).toString()=="Code") codeKey=sql.value(3).toBool() && sql.value(5).toInt()==1;assert(codeKey);sql.finish();
    assert(primary->member("Fields",{VbaValue::integer(0)}).object->member("Attributes",{}).asNumber()==1);
    error([&] {database->member("Execute",{VbaValue::string("UPDATE PrimaryRows SET Code=NULL WHERE ID=2")});},3314);auto second=build("SecondPrimary");error([&] {table->member("Indexes",{}).object->member("Append",{VbaValue::reference(second)});},3283);
    assert(sql.exec("SELECT COUNT(*) FROM primary_audit") && sql.next() && sql.value(0).toInt()==2);sql.finish();assert(sql.exec("SELECT observed FROM primary_rows_view ORDER BY observed") && sql.next() && sql.value(0).toString()=="a");sql.finish();
    assert(sql.exec("SELECT value FROM _la_counter32_sequences WHERE table_name='PrimaryRows'") && sql.next() && sql.value(0).toInt()==2);sql.finish();
    table->member("Indexes",{}).object->member("Delete",{VbaValue::string("CodePrimary")});assert(table->member("Indexes",{}).object->member("Count",{}).asNumber()==1);error([&] {primary->member("Name",{});},3420);
    database->member("Execute",{VbaValue::string("INSERT INTO PrimaryRows(Code,GroupID) VALUES(NULL,9)")});assert(sql.exec("SELECT ID,Code FROM PrimaryRows WHERE GroupID=9") && sql.next() && sql.value(0).toInt()==3 && sql.value(1).isNull());sql.finish();
    error([&] {database->member("Execute",{VbaValue::string("UPDATE PrimaryRows SET Code='' WHERE ID=1")});},3315);
    assert(sql.exec("SELECT hex(Payload) FROM PrimaryRows WHERE ID=1") && sql.next() && sql.value(0).toString()=="0001FF");sql.finish();assert(sql.exec("SELECT COUNT(*) FROM primary_audit") && sql.next() && sql.value(0).toInt()==3);sql.finish();
    auto mandatory=table->member("CreateIndex",{VbaValue::string("CodeRequired")}).object;mandatory->assign("Required",VbaValue::logical(true));mandatory->member("Fields",{}).object->member("Append",{mandatory->member("CreateField",{VbaValue::string("Code")})});
    error([&] {table->member("Indexes",{}).object->member("Append",{VbaValue::reference(mandatory)});},3314);assert(table->member("Indexes",{}).object->member("Count",{}).asNumber()==1);
    database->member("Execute",{VbaValue::string("UPDATE PrimaryRows SET Code='c' WHERE ID=3")});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(mandatory)});assert(mandatory->member("Required",{}).truthy() && !mandatory->member("Unique",{}).truthy());
    assert(!table->member("Fields",{VbaValue::string("Code")}).object->member("Required",{}).truthy());error([&] {database->member("Execute",{VbaValue::string("UPDATE PrimaryRows SET Code=NULL WHERE ID=3")});},3314);
    database->member("Execute",{VbaValue::string("UPDATE PrimaryRows SET Code='a' WHERE ID=2")});table->member("Indexes",{}).object->member("Delete",{VbaValue::string("CodeRequired")});assert(table->member("Indexes",{}).object->member("Count",{}).asNumber()==1);database->member("Execute",{VbaValue::string("UPDATE PrimaryRows SET Code=NULL WHERE ID=3")});
    error([&] {database->member("Execute",{VbaValue::string("UPDATE PrimaryRows SET Code='' WHERE ID=1")});},3315);assert(sql.exec("SELECT value FROM _la_counter32_sequences WHERE table_name='PrimaryRows'") && sql.next() && sql.value(0).toInt()==3);sql.finish();
    clone.reset();cursor.reset();
    auto workspace=linaccess::makeDaoEngine(db)->defaultMember({VbaValue::integer(0)},true).object;workspace->member("BeginTrans",{});error([&] {table->member("Indexes",{}).object->member("Append",{VbaValue::reference(build("InTransaction"))});},3251);workspace->member("Rollback",{});
    assert(sql.exec("PRAGMA foreign_keys") && sql.next() && sql.value(0).toInt()==0);sql.finish();
}

void testShadowedDaoRowIdentity() {
    const char* phase="schema";try {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-shadowed-row-identity");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    auto database=linaccess::makeDaoDatabase(db),tables=database->member("TableDefs",{}).object;
    auto table=database->member("CreateTableDef",{VbaValue::string("Aliases")}).object;
    for(const auto& item:std::vector<std::pair<const char*,int>>{{"ID",4},{"rowid",10},{"_ROWID_",10},{"Value",4}}) {auto field=table->member("CreateField",{VbaValue::string(item.first),VbaValue::integer(static_cast<std::int16_t>(item.second)),VbaValue::longInteger(item.second==10 ? 8 : 0)}).object;if(std::string(item.first)=="ID") field->assign("Attributes",VbaValue::longInteger(16));if(item.second==10) field->assign("DefaultValue",VbaValue::string("'same'"));table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});}tables->member("Append",{VbaValue::reference(table)});
    phase="insert";
    database->member("Execute",{VbaValue::string("INSERT INTO Aliases(Value) VALUES(10)")});database->member("Execute",{VbaValue::string("INSERT INTO Aliases(Value) VALUES(11)")});
    phase="cursor update";
    auto cursor=database->member("OpenRecordset",{VbaValue::string("Aliases")}).object;cursor->member("MoveLast",{});assert(cursor->item("ID").asNumber()==2 && cursor->item("rowid").asText()=="same");cursor->member("Edit",{});cursor->assign("Value",VbaValue::longInteger(20));cursor->member("Update",{});
    assert(sql.exec("SELECT Value FROM Aliases ORDER BY ID") && sql.next() && sql.value(0).toInt()==10 && sql.next() && sql.value(0).toInt()==20);sql.finish();cursor->member("Delete",{});assert(sql.exec("SELECT COUNT(*) FROM Aliases") && sql.next() && sql.value(0).toInt()==1);sql.finish();
    phase="append second alias";
    const auto append=[&](const char* name) {auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(10),VbaValue::longInteger(8)}).object;field->assign("DefaultValue",VbaValue::string("'also'"));table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});};append("Extra");cursor->member("Requery",{});auto clone=cursor->member("Clone",{}).object;
    phase="add new";
    cursor->member("AddNew",{});cursor->assign("Value",VbaValue::longInteger(30));cursor->member("Update",{});cursor->assign("Bookmark",cursor->member("LastModified",{}));assert(cursor->item("ID").asNumber()==3 && cursor->item("rowid").asText()=="same" && cursor->item("_rowid_").asText()=="same");
    phase="edit user alias";
    cursor->member("Edit",{});cursor->assign("rowid",VbaValue::string("renamed"));cursor->member("Update",{});assert(cursor->item("ID").asNumber()==3 && cursor->item("rowid").asText()=="renamed");assert(clone->member("RecordCount",{}).asNumber()==2);cursor->member("Delete",{});
    assert(sql.exec("SELECT ID,Value,rowid FROM Aliases") && sql.next() && sql.value(0).toInt()==1 && sql.value(1).toInt()==10 && sql.value(2).toString()=="same" && !sql.next());sql.finish();
    phase="all shadowed";
    append("More");const auto error=[](const std::function<void()>& operation,int expected) {int number=0;try {operation();}catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;}assert(number==expected);};error([&] {cursor->member("Edit",{});},3420);cursor->member("Requery",{});assert(cursor->member("RecordCount",{}).asNumber()==1);
    auto blocked=database->member("CreateTableDef",{VbaValue::string("AllAliases")}).object;for(const auto* name:{"rowid","_rowid_","oid"}) blocked->member("Fields",{}).object->member("Append",{blocked->member("CreateField",{VbaValue::string(name),VbaValue::integer(10),VbaValue::longInteger(8)})});tables->member("Append",{VbaValue::reference(blocked)});error([&] {database->member("OpenRecordset",{VbaValue::string("AllAliases")});},3251);
    error([&] {append("oid");},3251);
    assert(sql.exec("SELECT COUNT(*) FROM Aliases WHERE ID=1 AND Value=10") && sql.next() && sql.value(0).toInt()==1);sql.finish();
    assert(sql.exec("CREATE TABLE SingleAlias(rowid TEXT,Value INTEGER)"));assert(sql.exec("INSERT INTO SingleAlias VALUES('same',1),('same',2)"));auto single=database->member("OpenRecordset",{VbaValue::string("SingleAlias")}).object;single->member("MoveLast",{});single->member("Edit",{});single->assign("Value",VbaValue::longInteger(7));single->member("Update",{});single->member("Delete",{});assert(sql.exec("SELECT Value FROM SingleAlias") && sql.next() && sql.value(0).toInt()==1 && !sql.next());sql.finish();
    assert(sql.exec("CREATE TABLE NoRowIdentity(ID INTEGER PRIMARY KEY) WITHOUT ROWID"));error([&] {database->member("OpenRecordset",{VbaValue::string("NoRowIdentity")});},3251);
    }catch(const std::exception& failure) {std::cerr<<"Row identity phase: "<<phase<<"; "<<failure.what()<<"\n";throw;}
}

void testExistingNativeTableRename() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-table-rename");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);assert(sql.exec("PRAGMA foreign_keys=ON"));
    auto database=linaccess::makeDaoDatabase(db),tables=database->member("TableDefs",{}).object;
    const auto build=[&](const char* name,bool parent) {auto table=database->member("CreateTableDef",{VbaValue::string(name)}).object;auto id=table->member("CreateField",{VbaValue::string("ID"),VbaValue::integer(4)}).object;id->assign("Attributes",VbaValue::longInteger(16));table->member("Fields",{}).object->member("Append",{VbaValue::reference(id)});
        if(parent) {for(const auto& item:std::vector<std::pair<const char*,int>>{{"Label",10},{"Payload",11},{"Magnitude",7}}) {auto field=table->member("CreateField",{VbaValue::string(item.first),VbaValue::integer(static_cast<std::int16_t>(item.second)),VbaValue::longInteger(item.second==10 ? 12 : 0)}).object;if(item.second==10) {field->assign("DefaultValue",VbaValue::string("'Prüfwert'"));field->assign("AllowZeroLength",VbaValue::logical(false));}table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});}}
        else table->member("Fields",{}).object->member("Append",{table->member("CreateField",{VbaValue::string("ParentID"),VbaValue::integer(4)})});
        auto key=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;key->assign("Primary",VbaValue::logical(true));key->member("Fields",{}).object->member("Append",{key->member("CreateField",{VbaValue::string("ID")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(key)});tables->member("Append",{VbaValue::reference(table)});return table;};
    auto parent=build("RenameParent",true);auto child=build("RenameChild",false);
    auto lookup=parent->member("CreateIndex",{VbaValue::string("LabelDescending")}).object;auto ordered=lookup->member("CreateField",{VbaValue::string("Label")}).object;ordered->assign("Attributes",VbaValue::longInteger(1));lookup->member("Fields",{}).object->member("Append",{VbaValue::reference(ordered)});parent->member("Indexes",{}).object->member("Append",{VbaValue::reference(lookup)});
    database->member("Execute",{VbaValue::string("ALTER TABLE RenameParent ALTER COLUMN ID COUNTER(100,7)")});
    assert(sql.exec("CREATE VIEW rename_parent_view AS SELECT ID,Label,Payload,Magnitude FROM RenameParent"));assert(sql.exec("CREATE VIEW rename_literal_view AS SELECT 'INDEXED BY' AS observed FROM RenameParent"));assert(sql.exec("CREATE TABLE rename_audit(value INTEGER)"));assert(sql.exec("CREATE TRIGGER rename_parent_audit AFTER INSERT ON RenameParent BEGIN INSERT INTO rename_audit VALUES(new.ID);END"));
    sql.prepare("INSERT INTO RenameParent(Payload,Magnitude) VALUES(?,?)");for(int row=0;row<2;++row) {sql.bindValue(0,QByteArray::fromHex("0001ff"));sql.bindValue(1,std::numeric_limits<double>::max());assert(sql.exec());}sql.finish();database->member("Execute",{VbaValue::string("DELETE FROM RenameParent WHERE ID=107")});database->member("Execute",{VbaValue::string("INSERT INTO RenameChild(ParentID) VALUES(100)")});
    auto relation=database->member("CreateRelation",{VbaValue::string("RenameMapping"),VbaValue::string("RenameParent"),VbaValue::string("RenameChild"),VbaValue::longInteger(4096)}).object;auto pair=relation->member("CreateField",{VbaValue::string("ID")}).object;pair->assign("ForeignName",VbaValue::string("ParentID"));relation->member("Fields",{}).object->member("Append",{VbaValue::reference(pair)});database->member("Relations",{}).object->member("Append",{VbaValue::reference(relation)});
    const auto error=[](const std::function<void()>& operation,int expected) {int number=0;try {operation();}catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;if(number!=expected) std::cerr<<"Table rename error="<<number<<", reason="<<failure.what()<<"\n";}assert(number==expected);};
    auto oldCursor=database->member("OpenRecordset",{VbaValue::string("RenameParent")}).object;
    assert(sql.exec("CREATE TABLE RenameOccupied(value INTEGER)"));assert(sql.exec("CREATE INDEX [Renamed parent_LabelDescending] ON RenameOccupied(value)"));error([&] {parent->assign("Name",VbaValue::string("Renamed parent"));},3010);assert(parent->member("Name",{}).asText()=="RenameParent" && oldCursor->member("RecordCount",{}).asNumber()==1);assert(sql.exec("DROP INDEX [Renamed parent_LabelDescending]"));
    assert(sql.exec("CREATE VIEW rename_index_hint AS SELECT Label FROM RenameParent INDEXED /* technical */ BY RenameParent_LabelDescending"));error([&] {parent->assign("Name",VbaValue::string("Renamed parent"));},3251);assert(sql.exec("DROP VIEW rename_index_hint"));
    auto oldFields=parent->member("Fields",{}).object;parent->assign("Name",VbaValue::string("Renamed parent"));assert(parent->member("Name",{}).asText()=="Renamed parent");error([&] {oldCursor->member("Requery",{});},3420);error([&] {oldFields->member("Count",{});},3420);error([&] {tables->member("Item",{VbaValue::string("RenameParent")});},3265);
    auto renamed=tables->member("Item",{VbaValue::string("Renamed parent")}).object;assert(renamed->member("Indexes",{}).object->member("Count",{}).asNumber()==2);assert(renamed->member("Indexes",{VbaValue::string("LabelDescending")}).object->member("Fields",{VbaValue::integer(0)}).object->member("Attributes",{}).asNumber()==1);
    assert(sql.exec("SELECT ID,Label,Payload,Magnitude FROM rename_parent_view") && sql.next() && sql.value(0).toInt()==100 && sql.value(1).toString()=="Prüfwert" && sql.value(2).toByteArray()==QByteArray::fromHex("0001ff") && sql.value(3).toDouble()==std::numeric_limits<double>::max());sql.finish();
    auto renamedRelation=database->member("Relations",{VbaValue::string("RenameMapping")}).object;assert(renamedRelation->member("Table",{}).asText()=="Renamed parent");assert(sql.exec("PRAGMA foreign_key_list(RenameChild)") && sql.next() && sql.value(2).toString()=="Renamed parent");sql.finish();
    database->member("Execute",{VbaValue::string("INSERT INTO [Renamed parent] DEFAULT VALUES")});assert(sql.exec("SELECT MAX(ID) FROM [Renamed parent]") && sql.next() && sql.value(0).toInt()==114);sql.finish();assert(sql.exec("SELECT COUNT(*) FROM rename_audit") && sql.next() && sql.value(0).toInt()==3);sql.finish();
    assert(sql.exec("SELECT COUNT(*) FROM _la_counter32_sequences WHERE table_name='RenameParent'") && sql.next() && sql.value(0).toInt()==0);sql.finish();database->member("Execute",{VbaValue::string("DELETE FROM [Renamed parent] WHERE ID=100")});assert(sql.exec("SELECT COUNT(*) FROM RenameChild") && sql.next() && sql.value(0).toInt()==0);sql.finish();assert(sql.exec("PRAGMA foreign_keys") && sql.next() && sql.value(0).toInt()==1);sql.finish();
}

void testNativeDaoWriteCapability() {
    using linaccess::VbaValue;QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("readonly.linaccess");
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-write-capability");db.setDatabaseName(path);assert(db.open());QSqlQuery sql(db);auto database=linaccess::makeDaoDatabase(db),tables=database->member("TableDefs",{}).object;
    const auto error=[](const std::function<void()>& operation,int expected) {int number=0;try {operation();}catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;if(number!=expected) std::cerr<<"Writability error="<<number<<", reason="<<failure.what()<<"\n";}assert(number==expected);};
    auto table=database->member("CreateTableDef",{VbaValue::string("LocalRows")}).object;assert(table->member("Attributes",{}).asNumber()==0 && table->member("Connect",{}).asText().empty() && table->member("SourceTableName",{}).asText().empty());table->assign("Attributes",VbaValue::longInteger(0));table->assign("Connect",VbaValue::string(""));error([&] {table->assign("Connect",VbaValue::string("unsupported-provider"));},3251);
    auto id=table->member("CreateField",{VbaValue::string("ID"),VbaValue::integer(4)}).object;id->assign("Attributes",VbaValue::longInteger(16));table->member("Fields",{}).object->member("Append",{VbaValue::reference(id)});
    auto label=table->member("CreateField",{VbaValue::string("Label"),VbaValue::integer(10),VbaValue::longInteger(12)}).object;label->assign("DefaultValue",VbaValue::string("'kept'"));table->member("Fields",{}).object->member("Append",{VbaValue::reference(label)});tables->member("Append",{VbaValue::reference(table)});database->member("Execute",{VbaValue::string("INSERT INTO LocalRows DEFAULT VALUES")});
    assert(database->member("Updatable",{}).truthy() && table->member("Updatable",{}).truthy() && table->member("Attributes",{}).asNumber()==0);table->assign("SourceTableName",VbaValue::string(""));error([&] {table->assign("Attributes",VbaValue::longInteger(1));},3251);error([&] {database->assign("Updatable",VbaValue::logical(false));},383);
    assert(sql.exec("CREATE TABLE UnknownLocal(value INTEGER)"));error([&] {tables->member("Item",{VbaValue::string("UnknownLocal")}).object->member("Connect",{});},3251);
    auto cursor=database->member("OpenRecordset",{VbaValue::string("LocalRows")}).object;cursor->member("Edit",{});cursor->assign("Label",VbaValue::string("pending"));assert(sql.exec("PRAGMA query_only=ON"));assert(!database->member("Updatable",{}).truthy() && !table->member("Updatable",{}).truthy() && !cursor->member("Updatable",{}).truthy());
    error([&] {cursor->member("Update",{});},3027);cursor->member("CancelUpdate",{});assert(cursor->item("Label").asText()=="kept");error([&] {database->member("Execute",{VbaValue::string("DELETE FROM LocalRows")});},3027);error([&] {table->assign("Name",VbaValue::string("Changed"));},3027);assert(!db.tables().contains("Changed"));
    assert(cursor->member("Fields",{VbaValue::string("ID")}).object->member("Attributes",{}).asNumber()==17 && !cursor->member("Fields",{VbaValue::string("ID")}).object->member("DataUpdatable",{}).truthy());
    auto readonlyAtOpen=database->member("OpenRecordset",{VbaValue::string("LocalRows")}).object;assert(!readonlyAtOpen->member("Updatable",{}).truthy());assert(sql.exec("PRAGMA query_only=OFF"));assert(database->member("Updatable",{}).truthy() && cursor->member("Updatable",{}).truthy() && !readonlyAtOpen->member("Updatable",{}).truthy());cursor->member("Close",{});readonlyAtOpen->member("Close",{});
    sql.clear();db.close();QFile original(path);assert(original.open(QIODevice::ReadOnly));const auto before=original.readAll();original.close();db.setConnectOptions("QSQLITE_OPEN_READONLY");assert(db.open());database=linaccess::makeDaoDatabase(db);tables=database->member("TableDefs",{}).object;table=tables->member("Item",{VbaValue::string("LocalRows")}).object;cursor=database->member("OpenRecordset",{VbaValue::string("LocalRows")}).object;
    assert(!database->member("Updatable",{}).truthy() && !table->member("Updatable",{}).truthy() && !cursor->member("Updatable",{}).truthy() && cursor->item("ID").asNumber()==1);assert(table->member("Connect",{}).asText().empty());
    error([&] {cursor->member("AddNew",{});},3027);error([&] {cursor->member("Edit",{});},3027);error([&] {cursor->assign("Label",VbaValue::string("lost"));},3027);error([&] {database->member("Execute",{VbaValue::string("INSERT INTO LocalRows DEFAULT VALUES")});},3027);error([&] {table->member("Fields",{VbaValue::string("Label")}).object->assign("Required",VbaValue::logical(true));},3027);error([&] {database->member("CreateQueryDef",{VbaValue::string("ReadonlyQuery"),VbaValue::string("SELECT * FROM LocalRows")});},3027);
    sql=QSqlQuery(db);assert(sql.exec("SELECT COUNT(*),MAX(ID),MIN(Label) FROM LocalRows") && sql.next() && sql.value(0).toInt()==1 && sql.value(1).toInt()==1 && sql.value(2).toString()=="kept");sql.finish();assert(sql.exec("SELECT value FROM _la_counter32_sequences WHERE table_name='LocalRows'") && sql.next() && sql.value(0).toInt()==1);sql.clear();db.close();assert(original.open(QIODevice::ReadOnly) && original.readAll()==before);original.close();
}

void testNativeSingleSchemaAndWrites() {
    assert(linaccess::qtFieldValue(QVariant(true),"SINGLE_REAL").asNumber()==-1);
    using linaccess::VbaValue;auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-single-writes");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);auto database=linaccess::makeDaoDatabase(db);
    auto table=database->member("CreateTableDef",{VbaValue::string("SingleRows")}).object;auto id=table->member("CreateField",{VbaValue::string("ID"),VbaValue::integer(4)}).object;id->assign("Attributes",VbaValue::longInteger(16));table->member("Fields",{}).object->member("Append",{VbaValue::reference(id)});auto sample=table->member("CreateField",{VbaValue::string("Sample"),VbaValue::integer(6)}).object;sample->assign("DefaultValue",VbaValue::string("0.1"));table->member("Fields",{}).object->member("Append",{VbaValue::reference(sample)});database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    assert(sample->member("Type",{}).asNumber()==6 && sample->member("Size",{}).asNumber()==4);database->member("Execute",{VbaValue::string("INSERT INTO SingleRows DEFAULT VALUES")});assert(sql.exec("SELECT Sample FROM SingleRows") && sql.next() && sql.value(0).toDouble()==static_cast<double>(0.1f));sql.finish();
    const auto error=[](const std::function<void()>& operation,int expected) {int number=0;try {operation();}catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;if(number!=expected) std::cerr<<"Single write error="<<number<<", reason="<<failure.what()<<"\n";}assert(number==expected);};
    auto rows=database->member("OpenRecordset",{VbaValue::string("SingleRows")}).object;rows->member("Edit",{});rows->assign("Sample",VbaValue::numeric(16777217));assert(rows->item("Sample").asNumber()==16777216 && rows->item("Sample").numericType==VbaValue::NumericType::Single);error([&] {rows->assign("Sample",VbaValue::numeric(1e40));},6);error([&] {rows->assign("Sample",VbaValue::numeric(1e-50));},3251);error([&] {rows->assign("Sample",VbaValue::numeric(-0.0));},3251);error([&] {rows->assign("Sample",VbaValue::string("invalid"));},13);rows->member("Update",{});
    database->member("Execute",{VbaValue::string("INSERT INTO SingleRows(Sample) VALUES(0.2)")});assert(sql.exec("SELECT Sample FROM SingleRows WHERE ID=2") && sql.next() && sql.value(0).toDouble()==static_cast<double>(0.2f));sql.finish();database->member("Execute",{VbaValue::string("UPDATE SingleRows SET Sample=16777217")});error([&] {database->member("Execute",{VbaValue::string("UPDATE SingleRows SET Sample=1e40")});},6);assert(sql.exec("SELECT COUNT(*) FROM SingleRows WHERE Sample=16777216") && sql.next() && sql.value(0).toInt()==2);sql.finish();
    assert(!sql.exec("INSERT INTO SingleRows(Sample) VALUES(0.1)"));assert(sql.exec("CREATE TABLE FloatInput(value REAL)"));assert(sql.exec("INSERT INTO FloatInput VALUES(0.3),(0.4)"));database->member("Execute",{VbaValue::string("INSERT INTO SingleRows(Sample) SELECT value FROM FloatInput")});assert(sql.exec("SELECT Sample FROM SingleRows WHERE Sample<1 ORDER BY Sample") && sql.next() && sql.value(0).toDouble()==static_cast<double>(0.3f) && sql.next() && sql.value(0).toDouble()==static_cast<double>(0.4f));sql.finish();
    error([&] {database->member("Execute",{VbaValue::string("INSERT INTO SingleRows(Sample) VALUES(-0.0)")});},3251);database->member("Execute",{VbaValue::string("INSERT INTO SingleRows(Sample) VALUES(NULL)")});
    sample=table->member("Fields",{VbaValue::string("Sample")}).object;sample->assign("DefaultValue",VbaValue::string("0.25"));database->member("Execute",{VbaValue::string("INSERT INTO SingleRows DEFAULT VALUES")});assert(sql.exec("SELECT COUNT(*) FROM SingleRows WHERE Sample=0.25") && sql.next() && sql.value(0).toInt()==1);sql.finish();
    rows->member("Requery",{});rows->member("AddNew",{});assert(rows->item("Sample").numericType==VbaValue::NumericType::Single && rows->item("Sample").asNumber()==0.25);rows->member("CancelUpdate",{});rows->member("Close",{});
    auto projected=database->member("OpenRecordset",{VbaValue::string("SELECT Sample FROM SingleRows")}).object;assert(projected->member("Fields",{VbaValue::integer(0)}).object->member("Type",{}).asNumber()==6 && projected->item("Sample").numericType==VbaValue::NumericType::Single);
    assert(sql.exec("CREATE TABLE LegacySingles(ID INTEGER,Sample REAL DEFAULT 0.1)"));const QJsonArray metadata{QJsonObject{{"name","ID"},{"source_type","INT"}},QJsonObject{{"name","Sample"},{"source_type","SINGLE"}}};sql.prepare("INSERT INTO _la_table_schema VALUES('LegacySingles',?)");sql.addBindValue(QJsonDocument(metadata).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();database->member("Execute",{VbaValue::string("INSERT INTO LegacySingles(ID) VALUES(1)")});database->member("Execute",{VbaValue::string("INSERT INTO LegacySingles DEFAULT VALUES")});assert(sql.exec("SELECT Sample FROM LegacySingles") && sql.next() && sql.value(0).toDouble()==static_cast<double>(0.1f) && sql.next() && sql.value(0).toDouble()==static_cast<double>(0.1f));sql.finish();
}

void testNativeSingleRelations() {
    using linaccess::VbaValue;auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-single-relations");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);assert(sql.exec("PRAGMA foreign_keys=ON"));auto database=linaccess::makeDaoDatabase(db);
    const auto build=[&](const char* name,bool primary) {auto table=database->member("CreateTableDef",{VbaValue::string(name)}).object;table->member("Fields",{}).object->member("Append",{table->member("CreateField",{VbaValue::string("KeyValue"),VbaValue::integer(6)})});table->member("Fields",{}).object->member("Append",{table->member("CreateField",{VbaValue::string("Payload"),VbaValue::integer(11)})});if(primary) {auto key=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;key->assign("Primary",VbaValue::logical(true));key->member("Fields",{}).object->member("Append",{key->member("CreateField",{VbaValue::string("KeyValue")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(key)});}database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});};build("SingleParent",true);build("SingleChild",false);
    database->member("Execute",{VbaValue::string("INSERT INTO SingleParent(KeyValue) VALUES(0.1)")});sql.prepare("INSERT INTO SingleChild(KeyValue,Payload) VALUES(?,?)");sql.addBindValue(static_cast<double>(0.1f));sql.addBindValue(QByteArray::fromHex("0001ff"));assert(sql.exec());sql.finish();database->member("Execute",{VbaValue::string("INSERT INTO SingleChild(KeyValue) VALUES(NULL)")});
    const auto relation=[&](const char* name,const char* parent) {auto result=database->member("CreateRelation",{VbaValue::string(name),VbaValue::string(parent),VbaValue::string("SingleChild"),VbaValue::longInteger(256|4096)}).object;auto pair=result->member("CreateField",{VbaValue::string("KeyValue")}).object;pair->assign("ForeignName",VbaValue::string("KeyValue"));result->member("Fields",{}).object->member("Append",{VbaValue::reference(pair)});return result;};
    auto mapping=relation("SingleMapping","SingleParent");database->member("Relations",{}).object->member("Append",{VbaValue::reference(mapping)});database->member("TableDefs",{VbaValue::string("SingleChild")}).object->member("Fields",{VbaValue::string("Payload")}).object->assign("OrdinalPosition",VbaValue::integer(0));assert(sql.exec("PRAGMA foreign_key_list(SingleChild)") && sql.next() && sql.value(2).toString()=="SingleParent");sql.finish();
    const auto error=[](const std::function<void()>& operation,int expected) {int number=0;try {operation();}catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;}assert(number==expected);};error([&] {database->member("Execute",{VbaValue::string("INSERT INTO SingleChild(KeyValue) VALUES(0.3)")});},3146);error([&] {database->member("Execute",{VbaValue::string("INSERT INTO SingleParent(KeyValue) VALUES(0.1000000001)")});},3022);
    database->member("Execute",{VbaValue::string("UPDATE SingleParent SET KeyValue=0.2")});assert(sql.exec("SELECT KeyValue,Payload FROM SingleChild WHERE KeyValue IS NOT NULL") && sql.next() && sql.value(0).toDouble()==static_cast<double>(0.2f) && sql.value(1).toByteArray()==QByteArray::fromHex("0001ff"));sql.finish();database->member("Execute",{VbaValue::string("DELETE FROM SingleParent")});assert(sql.exec("SELECT COUNT(*) FROM SingleChild WHERE KeyValue IS NULL") && sql.next() && sql.value(0).toInt()==1);sql.finish();database->member("Relations",{}).object->member("Delete",{VbaValue::string("SingleMapping")});
    assert(sql.exec("CREATE TABLE LegacySingleParent(KeyValue REAL NOT NULL UNIQUE)"));const QJsonArray metadata{QJsonObject{{"name","KeyValue"},{"source_type","SINGLE"}}};sql.prepare("INSERT INTO _la_table_schema VALUES('LegacySingleParent',?)");sql.addBindValue(QJsonDocument(metadata).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();auto unsupported=relation("LegacySingleMapping","LegacySingleParent");error([&] {database->member("Relations",{}).object->member("Append",{VbaValue::reference(unsupported)});},3251);assert(database->member("Relations",{}).object->member("Count",{}).asNumber()==0);
}

void testNativeCurrencyRelations() {
    using linaccess::VbaValue;auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-currency-relations");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);assert(sql.exec("PRAGMA foreign_keys=ON"));auto database=linaccess::makeDaoDatabase(db);
    const auto build=[&](const char* name,bool primary) {auto table=database->member("CreateTableDef",{VbaValue::string(name)}).object;table->member("Fields",{}).object->member("Append",{table->member("CreateField",{VbaValue::string("KeyValue"),VbaValue::integer(5)})});table->member("Fields",{}).object->member("Append",{table->member("CreateField",{VbaValue::string("Payload"),VbaValue::integer(11)})});if(primary) {auto key=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;key->assign("Primary",VbaValue::logical(true));key->member("Fields",{}).object->member("Append",{key->member("CreateField",{VbaValue::string("KeyValue")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(key)});}database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});};build("CurrencyParent",true);build("CurrencyChild",false);
    database->member("Execute",{VbaValue::string("INSERT INTO CurrencyParent(KeyValue) VALUES(1.2345)")});sql.prepare("INSERT INTO CurrencyChild(KeyValue,Payload) VALUES(?,?)");sql.addBindValue(1.2345);sql.addBindValue(QByteArray::fromHex("0001ff"));assert(sql.exec());sql.finish();database->member("Execute",{VbaValue::string("INSERT INTO CurrencyChild(KeyValue) VALUES(NULL)")});
    const auto relation=[&](const char* name,const char* parent) {auto result=database->member("CreateRelation",{VbaValue::string(name),VbaValue::string(parent),VbaValue::string("CurrencyChild"),VbaValue::longInteger(256|4096)}).object;auto pair=result->member("CreateField",{VbaValue::string("KeyValue")}).object;pair->assign("ForeignName",VbaValue::string("KeyValue"));result->member("Fields",{}).object->member("Append",{VbaValue::reference(pair)});return result;};
    assert(linaccess::nativeFieldHasExactCurrencyStorage(db,"CurrencyParent","KeyValue"));
    database->member("Execute",{VbaValue::string("INSERT INTO CurrencyParent(KeyValue) VALUES(-2.3456),(0.0001)")});
    auto indexed=database->member("OpenRecordset",{VbaValue::string("CurrencyParent"),VbaValue::integer(1)}).object;indexed->assign("Index",VbaValue::string("PrimaryKey"));
    const auto seekMoney=[&](const char* op,const linaccess::VbaValue& key,std::int64_t units) {indexed->member("Seek",{VbaValue::string(op),key});assert(!indexed->member("NoMatch",{}).truthy() && indexed->item("KeyValue").kind==VbaValue::Kind::Currency && indexed->item("KeyValue").currencyUnits==units);};
    seekMoney("=",VbaValue::currency(12345),12345);seekMoney("<",VbaValue::currency(12345),1);seekMoney(">=",VbaValue::currency(0),1);seekMoney("<=",VbaValue::numeric(-2.3456),-23456);
    const auto saved=indexed->member("Bookmark",{});int badKey=0;try {indexed->member("Seek",{VbaValue::string("="),VbaValue::string("1.2345")});}catch(const linaccess::VbaRuntimeError& failure) {badKey=failure.number;}assert(badKey==13 && indexed->item("KeyValue").currencyUnits==-23456);
    indexed->member("Seek",{VbaValue::string("="),VbaValue::currency(98765)});assert(indexed->member("NoMatch",{}).truthy());indexed->assign("Bookmark",saved);assert(indexed->item("KeyValue").currencyUnits==-23456);indexed->member("Close",{});
    database->member("Execute",{VbaValue::string("DELETE FROM CurrencyParent WHERE KeyValue<>1.2345")});
    // An orphan prevents the migration atomically; fixing only that row permits retry.
    database->member("Execute",{VbaValue::string("INSERT INTO CurrencyChild(KeyValue) VALUES(9.8765)")});
    auto mapping=relation("CurrencyMapping","CurrencyParent");
    bool refused=false;try {database->member("Relations",{}).object->member("Append",{VbaValue::reference(mapping)});}catch(const linaccess::VbaRuntimeError& failure) {refused=failure.number==3251;}assert(refused);
    assert(sql.exec("SELECT COUNT(*) FROM CurrencyChild") && sql.next() && sql.value(0).toInt()==3);sql.finish();
    assert(sql.exec("PRAGMA foreign_key_list(CurrencyChild)") && !sql.next());sql.finish();
    database->member("Execute",{VbaValue::string("DELETE FROM CurrencyChild WHERE KeyValue=9.8765")});
database->member("Relations",{}).object->member("Append",{VbaValue::reference(mapping)});database->member("TableDefs",{VbaValue::string("CurrencyChild")}).object->member("Fields",{VbaValue::string("Payload")}).object->assign("OrdinalPosition",VbaValue::integer(0));assert(sql.exec("PRAGMA foreign_key_list(CurrencyChild)") && sql.next() && sql.value(2).toString()=="CurrencyParent");sql.finish();
    const auto error=[](const std::function<void()>& operation,int expected) {int number=0;try {operation();}catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;}assert(number==expected);};error([&] {database->member("Execute",{VbaValue::string("INSERT INTO CurrencyChild(KeyValue) VALUES(9.8765)")});},3146);error([&] {database->member("Execute",{VbaValue::string("INSERT INTO CurrencyParent(KeyValue) VALUES(1.23451)")});},3022);
    assert(!sql.exec("UPDATE CurrencyParent SET KeyValue=1.23451"));sql.finish();
    database->member("Execute",{VbaValue::string("UPDATE CurrencyParent SET KeyValue=-2.3456")});assert(sql.exec("SELECT KeyValue,Payload FROM CurrencyChild WHERE KeyValue IS NOT NULL") && sql.next() && sql.value(0).toDouble()==-2.3456 && sql.value(1).toByteArray()==QByteArray::fromHex("0001ff"));sql.finish();database->member("Execute",{VbaValue::string("DELETE FROM CurrencyParent")});assert(sql.exec("SELECT COUNT(*) FROM CurrencyChild WHERE KeyValue IS NULL") && sql.next() && sql.value(0).toInt()==1);sql.finish();database->member("Relations",{}).object->member("Delete",{VbaValue::string("CurrencyMapping")});
    assert(sql.exec("CREATE TABLE LegacyCurrencyParent(KeyValue REAL NOT NULL UNIQUE)"));const QJsonArray metadata{QJsonObject{{"name","KeyValue"},{"source_type","CURRENCY"}}};sql.prepare("INSERT INTO _la_table_schema VALUES('LegacyCurrencyParent',?)");sql.addBindValue(QJsonDocument(metadata).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();assert(!linaccess::nativeFieldHasExactCurrencyStorage(db,"LegacyCurrencyParent","KeyValue"));auto unsupported=relation("LegacyCurrencyMapping","LegacyCurrencyParent");error([&] {database->member("Relations",{}).object->member("Append",{VbaValue::reference(unsupported)});},3251);assert(database->member("Relations",{}).object->member("Count",{}).asNumber()==0);
}

void testNativeIntrinsicFieldProperties() {
    using linaccess::VbaValue;auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-intrinsic-properties");db.setDatabaseName(":memory:");assert(db.open());auto database=linaccess::makeDaoDatabase(db);auto table=database->member("CreateTableDef",{VbaValue::string("IntrinsicRows")}).object;auto id=table->member("CreateField",{VbaValue::string("ID"),VbaValue::integer(4)}).object;id->assign("Attributes",VbaValue::longInteger(16));table->member("Fields",{}).object->member("Append",{VbaValue::reference(id)});auto field=table->member("CreateField",{VbaValue::string("Label"),VbaValue::integer(10),VbaValue::longInteger(12)}).object;auto properties=field->member("Properties",{}).object;properties->member("Item",{VbaValue::string("DefaultValue")}).object->assign("Value",VbaValue::string("\"x\""));assert(properties->member("Item",{VbaValue::string("Required")}).object->member("Type",{}).asNumber()==1);table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});database->member("Execute",{VbaValue::string("INSERT INTO IntrinsicRows DEFAULT VALUES")});
    field=table->member("Fields",{VbaValue::string("Label")}).object;properties=field->member("Properties",{}).object;auto size=properties->member("Item",{VbaValue::string("Size")}).object;assert(size->member("Type",{}).asNumber()==4 && size->member("Value",{}).numericType==VbaValue::NumericType::Long && size->member("Value",{}).asNumber()==12);size->assign("Value",VbaValue::longInteger(20));assert(size->member("Value",{}).asNumber()==20);auto mandatory=properties->member("Item",{VbaValue::string("Required")}).object;mandatory->assign("Value",VbaValue::logical(true));assert(mandatory->member("Value",{}).truthy());auto name=properties->member("Item",{VbaValue::string("Name")}).object;name->assign("Value",VbaValue::string("RenamedLabel"));assert(name->member("Value",{}).asText()=="RenamedLabel" && size->member("Value",{}).asNumber()==20);
    const auto error=[](const std::function<void()>& operation,int expected) {int number=0;try {operation();}catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;}assert(number==expected);};error([&] {properties->member("Delete",{VbaValue::string("Name")});},383);error([&] {properties->member("Item",{VbaValue::string("Type")}).object->assign("Value",VbaValue::integer(12));},383);auto rows=database->member("OpenRecordset",{VbaValue::string("IntrinsicRows")}).object;auto recordProperties=rows->member("Fields",{VbaValue::string("ID")}).object->member("Properties",{}).object;assert(recordProperties->member("Item",{VbaValue::string("Attributes")}).object->member("Value",{}).asNumber()==49);auto tableProperties=table->member("Fields",{VbaValue::string("ID")}).object->member("Properties",{}).object;assert(tableProperties->member("Item",{VbaValue::string("Attributes")}).object->member("Value",{}).asNumber()==17);auto required=rows->member("Fields",{VbaValue::string("RenamedLabel")}).object->member("Properties",{VbaValue::string("Required")}).object;assert(required->member("Value",{}).truthy());error([&] {required->assign("Value",VbaValue::logical(false));},383);rows->member("Close",{});
    auto originField=field->member("Properties",{VbaValue::string("SourceField")}).object;
    auto originTable=field->member("Properties",{VbaValue::string("SourceTable")}).object;
    assert(originField->member("Name",{}).asText()=="SourceField" && originField->member("Type",{}).asNumber()==10 && originField->member("Value",{}).asText()=="RenamedLabel");
    assert(originTable->member("Value",{}).asText()=="IntrinsicRows");error([&] {originTable->assign("Value",VbaValue::string("other"));},383);
    auto dynaset=database->member("OpenRecordset",{VbaValue::string("IntrinsicRows"),VbaValue::integer(2)}).object;
    assert(dynaset->member("Restartable",{}).truthy());
    assert(dynaset->member("Fields",{VbaValue::string("RenamedLabel")}).object->member("Properties",{VbaValue::string("SourceTable")}).object->member("Value",{}).asText()=="IntrinsicRows");
    dynaset->member("Close",{});
    Host host(db);const auto result=linaccess::executeVbaProcedure("Sub Run()\nDim f As DAO.Field\nDim p As DAO.Property\nSet f=CurrentDb.TableDefs(\"IntrinsicRows\").Fields(\"RenamedLabel\")\nSet p=f.Properties(\"DefaultValue\")\nIf p.Type<>dbText Then Err.Raise 5\np.Value=\"\"\"next\"\"\"\nIf CStr(p)<>\"\"\"next\"\"\" Then Err.Raise 5\nf.Properties(\"AllowZeroLength\").Value=False\nIf f.AllowZeroLength Then Err.Raise 5\nIf CStr(f.Properties(\"SourceField\"))<>\"RenamedLabel\" Or CStr(f.Properties(\"SourceTable\"))<>\"IntrinsicRows\" Then Err.Raise 5\nDim rs As DAO.Recordset\nSet rs=CurrentDb.OpenRecordset(\"SELECT ID FROM IntrinsicRows\",dbOpenSnapshot)\nIf Not rs.Restartable Or VarType(rs.Restartable)<>vbBoolean Then Err.Raise 5\nrs.Close\nEnd Sub","Run",host);if(result.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Intrinsic property: "<<result.explanation<<"\n";assert(result.status==linaccess::VbaExecutionStatus::Completed);
}

void testNativeFieldDisplayProperties() {
    using linaccess::VbaValue;auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-field-display");db.setDatabaseName(":memory:");assert(db.open());auto database=linaccess::makeDaoDatabase(db);auto table=database->member("CreateTableDef",{VbaValue::string("DisplayRows")}).object;auto field=table->member("CreateField",{VbaValue::string("StoredName"),VbaValue::integer(10),VbaValue::longInteger(20)}).object;auto properties=field->member("Properties",{}).object;
    auto format=database->member("CreateProperty",{VbaValue::string("Format"),VbaValue::integer(10),VbaValue::string("0.00")}).object;
    properties->member("Append",{VbaValue::reference(format)});
    assert(format->member("Name",{}).asText()=="Format" && format->member("Type",{}).asNumber()==10);
    auto caption=database->member("CreateProperty",{VbaValue::string("Caption"),VbaValue::integer(10),VbaValue::string("Anzeige <b>Ä</b>")}).object;properties->member("Append",{VbaValue::reference(caption)});assert(caption->member("Type",{}).asNumber()==10 && caption->member("Value",{}).asText()=="Anzeige <b>Ä</b>");table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});caption->assign("Value",VbaValue::string("Gespeicherter Kopf"));assert(field->member("Properties",{VbaValue::string("caption")}).object->member("Value",{}).asText()=="Gespeicherter Kopf");
    const auto error=[](const std::function<void()>& operation,int expected) {int number=0;try {operation();}catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;}assert(number==expected);};database->member("Execute",{VbaValue::string("INSERT INTO DisplayRows VALUES('x')")});auto rows=database->member("OpenRecordset",{VbaValue::string("DisplayRows")}).object;auto readonly=rows->member("Fields",{VbaValue::string("StoredName")}).object->member("Properties",{VbaValue::string("Caption")}).object;assert(readonly->member("Value",{}).asText()=="Gespeicherter Kopf");error([&] {readonly->assign("Value",VbaValue::string("blocked"));},383);field->assignIndexedMember("Properties",{VbaValue::string("Caption")},VbaValue::string("Neuer Kopf"));assert(readonly->member("Value",{}).asText()=="Neuer Kopf" && rows->item("StoredName").asText()=="x");
    properties=field->member("Properties",{}).object;error([&] {(void)properties->member("Count",{});},3251);error([&] {(void)properties->member("Item",{VbaValue::string("Description")});},3270);auto description=database->member("CreateProperty",{VbaValue::string("Description"),VbaValue::integer(10),VbaValue::string("Technischer Hinweis")}).object;properties->member("Append",{VbaValue::reference(description)});auto old=properties->member("Item",{VbaValue::string("Caption")}).object;properties->member("Delete",{VbaValue::string("Caption")});error([&] {(void)old->member("Value",{});},3420);auto replacement=database->member("CreateProperty",{VbaValue::string("Caption"),VbaValue::integer(10),VbaValue::string("Ersetzter Kopf")}).object;properties->member("Append",{VbaValue::reference(replacement)});error([&] {(void)old->member("Value",{});},3420);error([&] {replacement->assign("Value",VbaValue::string(std::string(256,'x')));},3251);assert(linaccess::nativeTableFieldDisplayProperties(db,"DisplayRows").value("storedname").description==QString("Technischer Hinweis"));rows->member("Close",{});error([&] {(void)readonly->member("Value",{});},3420);
    assert(format->member("Value",{}).asText()=="0.00");
    format->assign("Value",VbaValue::string("0.000"));
    assert(linaccess::nativeTableFieldDisplayProperties(db,"DisplayRows").value("storedname").format==QString("0.000"));
    error([&] {format->assign("Value",{});},94);
    auto replacementFormat=database->member("CreateProperty",{VbaValue::string("Format"),VbaValue::integer(10),VbaValue::string("0.0")}).object;
    error([&] {properties->member("Append",{VbaValue::reference(replacementFormat)});},3367);
    properties->member("Delete",{VbaValue::string("Format")});
    error([&] {(void)format->member("Value",{});},3420);
    properties->member("Append",{VbaValue::reference(replacementFormat)});
    error([&] {(void)format->member("Value",{});},3420);
    Host host(db);const auto result=linaccess::executeVbaProcedure("Sub Run()\nDim f As DAO.Field\nDim p As DAO.Property\nDim props As DAO.Properties\nSet f=CurrentDb.TableDefs(\"DisplayRows\").Fields(\"StoredName\")\nSet props=f.Properties\nSet p=props.Item(Index:=\"Caption\")\nIf Not TypeOf p Is DAO.Property Then Err.Raise 5\nf.Properties(\"Caption\")=\"VBA Kopf\"\nIf CStr(p)<>\"VBA Kopf\" Then Err.Raise 5\nprops.Delete Name:=\"Description\"\nSet p=CurrentDb.CreateProperty(Value:=\"VBA Hinweis\",Type:=dbText,Name:=\"Description\")\nprops.Append Object:=p\nEnd Sub","Run",host);if(result.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Native display property: "<<result.explanation<<"\n";assert(result.status==linaccess::VbaExecutionStatus::Completed);
    field=table->member("Fields",{VbaValue::string("StoredName")}).object;field->assign("Size",VbaValue::longInteger(30));field->assign("Name",VbaValue::string("RenamedField"));table->assign("Name",VbaValue::string("RenamedDisplayRows"));const auto display=linaccess::nativeTableFieldDisplayProperties(db,"RenamedDisplayRows");assert(display.value("renamedfield").caption==QString("VBA Kopf") && display.value("renamedfield").description==QString("VBA Hinweis") && display.value("renamedfield").format==QString("0.0"));
}

void testNativeDateInputMaskProperty() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());
    const auto path=directory.filePath("native-mask.linaccess");
    const auto expect=[](const std::function<void()>& operation,int expected){int actual=0;try{operation();}catch(const VbaRuntimeError& error){actual=error.number;}assert(actual==expected);};
    {
        auto db=QSqlDatabase::addDatabase("QSQLITE","native-date-mask-property");db.setDatabaseName(path);assert(db.open());
        auto dao=makeDaoDatabase(db);auto table=dao->member("CreateTableDef",{VbaValue::string("NativeMaskRows")}).object;
        auto stamp=table->member("CreateField",{VbaValue::string("Stamp"),VbaValue::integer(8)}).object;
        auto note=table->member("CreateField",{VbaValue::string("Note"),VbaValue::integer(10),VbaValue::integer(20)}).object;
        auto properties=stamp->member("Properties",{}).object;
        expect([&]{(void)properties->member("Item",{VbaValue::string("InputMask")});},3270);
        const auto make=[&](const QString& mask){return dao->member("CreateProperty",{VbaValue::string("InputMask"),VbaValue::integer(10),VbaValue::string(mask.toStdString())}).object;};
        expect([&]{(void)make("000");},3251);
        auto mask=make("99/99/00;0");
        expect([&]{note->member("Properties",{}).object->member("Append",{VbaValue::reference(mask)});},3270);
        properties->member("Append",{VbaValue::reference(mask)});
        assert(mask->member("Name",{}).asText()=="InputMask"&&mask->member("Type",{}).asNumber()==10&&mask->scalarValue().asText()=="99/99/00;0");
        expect([&]{stamp->assign("Type",VbaValue::integer(4));},3251);
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(stamp)});
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(note)});
        dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
        dao->member("Execute",{VbaValue::string("INSERT INTO NativeMaskRows VALUES(#1901-01-02 12:34:56#,'unchanged')")});
        auto persisted=table->member("Fields",{VbaValue::string("Stamp")}).object;
        auto persistedProperties=persisted->member("Properties",{}).object;
        assert(persistedProperties->member("Item",{VbaValue::string("InputMask")}).object->scalarValue().asText()=="99/99/00;0");
        assert(nativeTableFieldDisplayProperties(db,"NativeMaskRows").value("stamp").nativeInputMask==QString("99/99/00;0"));
        auto rows=dao->member("OpenRecordset",{VbaValue::string("NativeMaskRows"),VbaValue::integer(4)}).object;
        auto field=rows->member("Fields",{VbaValue::string("Stamp")}).object;
        auto readOnly=field->member("Properties",{VbaValue::string("InputMask")}).object;
        assert(readOnly->scalarValue().asText()=="99/99/00;0");
        expect([&]{readOnly->assign("Value",VbaValue::string(""));},383);rows->member("Close",{});
        auto held=persistedProperties->member("Item",{VbaValue::string("InputMask")}).object;
        expect([&]{held->assign("Value",VbaValue::string("00/00/0000"));},3251);
        held->assign("Value",VbaValue::string(""));
        assert(held->scalarValue().asText().empty());
        persistedProperties->member("Delete",{VbaValue::string("InputMask")});
        expect([&]{(void)held->scalarValue();},3420);
        auto replacement=make("99/99/00;0");persistedProperties->member("Append",{VbaValue::reference(replacement)});
        expect([&]{(void)held->scalarValue();},3420);
        updateNativeFieldProperties(db,"NativeMaskRows","Stamp",{{"Format",VbaValue::string("Short Date")}});
        assert(replacement->scalarValue().asText()=="99/99/00;0");
        QSqlQuery check(db);assert(check.exec("SELECT Stamp,Note FROM NativeMaskRows")&&check.next()&&check.value(0).toString()=="1901-01-02 12:34:56"&&check.value(1).toString()=="unchanged"&&!check.next());check.finish();
        db.close();
    }
    QSqlDatabase::removeDatabase("native-date-mask-property");
    {
        auto db=QSqlDatabase::addDatabase("QSQLITE","native-date-mask-property-reopen");db.setDatabaseName(path);assert(db.open());auto dao=makeDaoDatabase(db);
        auto table=dao->member("TableDefs",{VbaValue::string("NativeMaskRows")}).object;
        auto field=table->member("Fields",{VbaValue::string("Stamp")}).object;
        assert(field->member("Properties",{VbaValue::string("InputMask")}).object->scalarValue().asText()=="99/99/00;0");
        assert(nativeTableFieldDisplayProperties(db,"NativeMaskRows").value("stamp").format==QString("Short Date"));
        field->assign("Name",VbaValue::string("RenamedStamp"));
        auto fresh=table->member("Fields",{VbaValue::string("RenamedStamp")}).object;
        assert(fresh->member("Properties",{VbaValue::string("InputMask")}).object->scalarValue().asText()=="99/99/00;0");
        db.close();
    }
    QSqlDatabase::removeDatabase("native-date-mask-property-reopen");
}
void testNativeNullFormatDisplay() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-null-format-display");db.setDatabaseName(":memory:");assert(db.open());
    auto dao=makeDaoDatabase(db);
    const auto execute=[&](const char* statement){dao->member("Execute",{VbaValue::string(statement)});};
    execute("CREATE TABLE NullFormatRows(ID LONG CONSTRAINT NullFormatPK PRIMARY KEY, Amount CURRENCY, Note TEXT(30), Unformatted TEXT(30))");
    execute("INSERT INTO NullFormatRows VALUES(1,Null,Null,Null)");
    execute("INSERT INTO NullFormatRows VALUES(2,1.25,'present',Null)");
    updateNativeFieldProperties(db,"NullFormatRows","Amount",{{"Format",VbaValue::string(R"MASK(0.00;(0.00);"zero";"N/A")MASK")}});
    updateNativeFieldProperties(db,"NullFormatRows","Note",{{"Format",VbaValue::string(R"MASK(@;"not set")MASK")}});
    AccessTableModel model(nullptr,db);model.setTable("NullFormatRows");model.setSort(model.fieldIndex("ID"),Qt::AscendingOrder);assert(model.select());
    const auto amount=model.index(0,model.fieldIndex("Amount")),note=model.index(0,model.fieldIndex("Note")),plain=model.index(0,model.fieldIndex("Unformatted"));
    assert(amount.data().toString()=="N/A"&&note.data().toString()=="not set"&&plain.data().isNull());
    assert(model.formattedText(amount)=="N/A"&&model.formattedText(note)=="not set");
    assert(amount.data(Qt::EditRole).isNull()&&note.data(Qt::EditRole).isNull());
    assert(model.clipboardText(amount).isEmpty()&&model.clipboardText(note).isEmpty());
    auto rows=dao->member("OpenRecordset",{VbaValue::string("SELECT Amount,Note FROM NullFormatRows WHERE ID=1")}).object;
    assert(rows->item("Amount").kind==VbaValue::Kind::Null&&rows->item("Note").kind==VbaValue::Kind::Null);rows->member("Close",{});
    QSqlQuery check(db);assert(check.exec("SELECT Amount IS NULL,Note IS NULL FROM NullFormatRows WHERE ID=1")&&check.next()&&check.value(0).toInt()==1&&check.value(1).toInt()==1);check.finish();
    assert(model.index(1,model.fieldIndex("Note")).data().toString()=="present");
}

void testNativeDecimalPlacesAuthoring() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-decimal-places");db.setDatabaseName(":memory:");assert(db.open());
    const auto oldLocale=QLocale();QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    auto dao=makeDaoDatabase(db);const auto refuse=[](const auto& operation,int expected){int error=0;try{operation();}catch(const VbaRuntimeError& e){error=e.number;}assert(error==expected);};
    auto table=dao->member("CreateTableDef",{VbaValue::string("PrecisionRows")}).object;
    auto field=table->member("CreateField",{VbaValue::string("Amount"),VbaValue::integer(7)}).object;
    auto places=field->member("Properties",{VbaValue::string("DecimalPlaces")}).object;
    assert(places->member("Type",{}).asNumber()==2&&places->scalarValue().numericType==VbaValue::NumericType::Byte&&places->scalarValue().asNumber()==255);
    places->assign("Value",VbaValue::integer(3));assert(places->scalarValue().asNumber()==3);
    refuse([&]{field->assign("Type",VbaValue::integer(10));},3251);
    refuse([&]{places->assign("Value",VbaValue::numeric(1.5));},5);
    refuse([&]{places->assign("Value",VbaValue::integer(16));},5);
    refuse([&]{places->assign("Value",VbaValue{});},94);
    table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    assert(places->scalarValue().asNumber()==3);
    const auto execute=[&](const char* sql){dao->member("Execute",{VbaValue::string(sql)});};
    execute("INSERT INTO PrecisionRows VALUES (12.3456)");
    updateNativeFieldProperties(db,"PrecisionRows","Amount",{{"Format",VbaValue::string("Fixed")},{"Caption",VbaValue::string("Amount label")}});
    assert(nativeTableFieldDisplayProperties(db,"PrecisionRows").value("amount").decimalPlaces==3);
    auto rows=dao->member("OpenRecordset",{VbaValue::string("PrecisionRows")}).object;
    auto readOnly=rows->member("Fields",{VbaValue::string("Amount")}).object->member("Properties",{VbaValue::string("DecimalPlaces")}).object;
    assert(readOnly->scalarValue().asNumber()==3);refuse([&]{readOnly->assign("Value",VbaValue::integer(0));},383);
    {AccessTableModel model(nullptr,db);model.setTable("PrecisionRows");assert(model.select());const auto i=model.index(0,0);assert(i.data().toString()=="12,346"&&i.data(Qt::EditRole).toDouble()==12.3456&&model.clipboardText(i).toDouble()==12.3456);}
    field->assignIndexedMember("Properties",{VbaValue::string("DecimalPlaces")},VbaValue::integer(0));
    assert(readOnly->scalarValue().asNumber()==0&&rows->item("Amount").asNumber()==12.3456);
    refuse([&]{updateNativeFieldProperties(db,"PrecisionRows","Amount",{{"Caption",VbaValue::string("Not stored")},{"DecimalPlaces",VbaValue::integer(16)}});},5);
    assert(nativeTableFieldDisplayProperties(db,"PrecisionRows").value("amount").caption==QString("Amount label"));
    {AccessTableModel model(nullptr,db);model.setTable("PrecisionRows");assert(model.select());assert(model.index(0,0).data().toString()=="12");}
    rows->member("Close",{});refuse([&]{(void)readOnly->scalarValue();},3420);
    places->assign("Value",VbaValue::integer(255));assert(places->scalarValue().asNumber()==255);
    {AccessTableModel model(nullptr,db);model.setTable("PrecisionRows");assert(model.select());assert(model.index(0,0).data().toString()=="12,35");}
    execute("CREATE TABLE OtherPrecision (N LONG, T TEXT(10), C COUNTER CONSTRAINT PrecisionPK PRIMARY KEY)");
    execute("INSERT INTO OtherPrecision (N,T) VALUES (0,'test')");
    updateNativeFieldProperties(db,"OtherPrecision","N",{{"DecimalPlaces",VbaValue::byte(1)}});
    refuse([&]{updateNativeFieldProperties(db,"OtherPrecision","T",{{"DecimalPlaces",VbaValue::byte(1)}});},383);
    refuse([&]{updateNativeFieldProperties(db,"OtherPrecision","C",{{"DecimalPlaces",VbaValue::byte(1)}});},383);
    refuse([&]{changeNativeNumericFieldType(db,"OtherPrecision","N",1);},3251);
    updateNativeFieldProperties(db,"OtherPrecision","N",{{"DecimalPlaces",VbaValue::byte(255)}});
    changeNativeNumericFieldType(db,"OtherPrecision","N",1);
    assert(!nativeTableFieldDisplayProperties(db,"OtherPrecision").value("n").decimalPlaces);
    QLocale::setDefault(oldLocale);
}

void testNativeLookupAuthoring() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-lookup-authoring");db.setDatabaseName(":memory:");assert(db.open());
    auto dao=makeDaoDatabase(db);
    const auto execute=[&](const char* statement){dao->member("Execute",{VbaValue::string(statement)});};
    execute("CREATE TABLE LookupOptions (ID LONG NOT NULL CONSTRAINT OptionPK PRIMARY KEY, Label TEXT(40))");
    execute("CREATE TABLE LookupRows (ID LONG NOT NULL CONSTRAINT RowPK PRIMARY KEY, Choice LONG, Category TEXT(20), Data LONGBINARY)");
    execute("INSERT INTO LookupOptions VALUES (10,'Alpha')");execute("INSERT INTO LookupOptions VALUES (20,'Beta')");
    execute("INSERT INTO LookupRows (ID,Choice,Category) VALUES (1,10,'Red')");
    const auto config=[](const QString& sourceType,const QString& source,int count,const QString& widths,bool limit){
        QJsonObject result{{"displaycontrol",111},{"rowsourcetype",sourceType},{"rowsource",source},{"boundcolumn",1},{"columncount",count},{"columnheads",false},{"limittolist",limit}};
        if(!widths.isEmpty())result.insert("columnwidths",widths);return result;
    };
    const auto lookup=config("Table/Query","SELECT ID,Label FROM LookupOptions ORDER BY ID",2,"0;1440",true);
    const auto valueList=config("Value List","Red;Blue",1,{},false);
    updateNativeFieldLookup(db,"LookupRows","Choice",lookup);updateNativeFieldLookup(db,"LookupRows","Category",valueList);
    const auto metadata=nativeTableFieldDisplayProperties(db,"LookupRows");
    assert(metadata.value("choice").nativeOwned&&metadata.value("choice").sourcePresentation==lookup&&metadata.value("category").sourcePresentation==valueList);
    auto table=dao->member("TableDefs",{VbaValue::string("LookupRows")}).object;
    auto field=table->member("Fields",{VbaValue::string("Choice")}).object;
    auto property=field->member("Properties",{VbaValue::string("RowSource")}).object;
    assert(property->scalarValue().asText()==lookup.value("rowsource").toString().toStdString());
    const auto refuse=[](const auto& operation,int expected){int error=0;try{operation();}catch(const VbaRuntimeError& e){error=e.number;}assert(error==expected);};
    refuse([&]{property->assign("Value",VbaValue::string("SELECT 1"));},383);
    auto bogus=lookup;bogus.insert("rowsource","SELECT ID,Label FROM MissingLookup");
    refuse([&]{updateNativeFieldLookup(db,"LookupRows","Choice",bogus);},3078);
    bogus=lookup;bogus.insert("boundcolumn",2);
    refuse([&]{updateNativeFieldLookup(db,"LookupRows","Choice",bogus);},3251);
    refuse([&]{updateNativeFieldLookup(db,"LookupRows","Data",lookup);},383);
    refuse([&]{changeNativeNumericFieldType(db,"LookupRows","Choice",7);},3251);
    assert(nativeTableFieldDisplayProperties(db,"LookupRows").value("choice").sourcePresentation==lookup);
    AccessTableModel model(nullptr,db);model.setEditStrategy(QSqlTableModel::OnManualSubmit);model.setTable("LookupRows");assert(model.select());
    const auto index=model.index(0,model.fieldIndex("Choice"));const auto choices=model.lookupChoices(index);assert(choices&&choices->choices.size()==2&&index.data().toString()=="Alpha");
    const auto beta=choices->choices[1];assert(model.commitLookupChoice(index,beta.key,beta.witness)&&index.data().toString()=="Beta"&&model.submitTransactionally());
    const auto category=model.index(0,model.fieldIndex("Category"));
    assert(model.lookupChoices(category)->allowFreeText&&model.commitLookupText(category,"Green")&&model.submitTransactionally());
    QSqlQuery physical(db);assert(physical.exec("SELECT Choice,Category FROM LookupRows")&&physical.next()&&physical.value(0).toInt()==20&&physical.value(1).toString()=="Green");physical.finish();
    updateNativeFieldLookup(db,"LookupRows","Choice",{});refuse([&]{property->scalarValue();},3420);
    updateNativeFieldLookup(db,"LookupRows","Choice",lookup);refuse([&]{property->scalarValue();},3420);
    assert(model.select()&&model.index(0,model.fieldIndex("Choice")).data().toString()=="Beta");
    updateNativeFieldLookup(db,"LookupRows","Choice",{});assert(model.select()&&!model.lookupChoices(model.index(0,model.fieldIndex("Choice"))));
    assert(physical.exec("SELECT Choice,Category FROM LookupRows")&&physical.next()&&physical.value(0).toInt()==20&&physical.value(1).toString()=="Green");physical.finish();
}

void testNativeDateIndexSeek() {
    using linaccess::VbaValue;auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-date-index-seek");db.setDatabaseName(":memory:");assert(db.open());auto database=linaccess::makeDaoDatabase(db);auto table=database->member("CreateTableDef",{VbaValue::string("SeekDates")}).object;for(const auto* name:{"Stamp","OrderValue"}) {auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(QString(name)=="Stamp" ? 8 : 4)}).object;field->assign("Required",VbaValue::logical(true));table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});}auto index=table->member("CreateIndex",{VbaValue::string("ByDate")}).object;for(const auto* name:{"Stamp","OrderValue"}) index->member("Fields",{}).object->member("Append",{index->member("CreateField",{VbaValue::string(name)})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    for(const auto* values:{"'2026-11-09 12:00:00',2","'2026-11-08',1","'2026-11-09 12:00:00',1"}) database->member("Execute",{VbaValue::string((QString("INSERT INTO SeekDates VALUES(")+values+")").toStdString())});auto rows=database->member("OpenRecordset",{VbaValue::string("SeekDates")}).object;rows->assign("Index",VbaValue::string("ByDate"));const auto key=linaccess::qtFieldValue("2026-11-09 12:00:00","DATETIME");rows->member("Seek",{VbaValue::string("="),key,VbaValue::integer(2)});assert(rows->item("OrderValue").asNumber()==2 && rows->item("Stamp").kind==VbaValue::Kind::Date);rows->member("Seek",{VbaValue::string("<"),key,VbaValue::integer(2)});assert(rows->item("OrderValue").asNumber()==1 && linaccess::sqlFieldValue(rows->item("Stamp"),"DATETIME").toString()=="2026-11-09 12:00:00");rows->member("Seek",{VbaValue::string(">="),linaccess::qtFieldValue("2026-11-08 23:00:00","DATETIME"),VbaValue::integer(0)});assert(rows->item("OrderValue").asNumber()==1 && linaccess::sqlFieldValue(rows->item("Stamp"),"DATETIME").toString()=="2026-11-09 12:00:00");rows->member("Seek",{VbaValue::string(">="),key});assert(rows->item("OrderValue").asNumber()==1);rows->member("Seek",{VbaValue::string("="),key});assert(rows->member("NoMatch",{}).truthy());int problem=0;try {rows->member("Seek",{VbaValue::string("="),VbaValue::string("2026-11-09"),VbaValue::integer(1)});}catch(const linaccess::VbaRuntimeError& error) {problem=error.number;}assert(problem==13);rows->member("Close",{});
    Host host(db);const auto result=linaccess::executeVbaProcedure("Sub Run()\nDim rows As DAO.Recordset\nSet rows=CurrentDb.OpenRecordset(\"SeekDates\")\nrows.Index=\"ByDate\"\nrows.Seek \"=\",#2026-11-09 12:00:00#,2\nIf rows.NoMatch Or rows!OrderValue<>2 Then Err.Raise 5\nrows.Close\nEnd Sub","Run",host);assert(result.status==linaccess::VbaExecutionStatus::Completed);
}

void testNativeTransferText() {
    using linaccess::VbaValue;QTemporaryDir tmp;assert(tmp.isValid());auto db=QSqlDatabase::addDatabase("QSQLITE","dao-transfer-text");db.setDatabaseName(tmp.filePath("project.linaccess"));assert(db.open());auto database=linaccess::makeDaoDatabase(db);
    for(const char* tableName:{"SourceRows","TargetRows","OtherRows"}) {
        auto table=database->member("CreateTableDef",{VbaValue::string(tableName)}).object;
        for(const auto& [name,type]:std::vector<std::pair<const char*,int>>{{"Label",10},{"Qty",4},{"Active",1},{"Amount",5},{"WhenAt",8}}) {
            auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(type),VbaValue::integer(type==10?100:0)}).object;if(type==10)field->assign("AllowZeroLength",VbaValue::logical(true));table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
        }
        database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    }
    const auto path=tmp.filePath("source.csv"), exported=tmp.filePath("export.csv"), legacy=tmp.filePath("legacy.csv");
    const auto transfer=[&](int mode,const char* name,const QString& file,int codePage=65001){return linaccess::nativeTransferText(db,{VbaValue::integer(mode),VbaValue::string(""),VbaValue::string(name),VbaValue::string(file.toStdString()),VbaValue::logical(true),VbaValue::missing(),VbaValue::longInteger(codePage)});};
    const auto write=[&](const QString& name,const QByteArray& content){QFile file(name);assert(file.open(QIODevice::WriteOnly|QIODevice::Truncate));assert(file.write(content)==content.size());};
    const auto read=[&](const QString& name){QFile file(name);assert(file.open(QIODevice::ReadOnly));return file.readAll();};
    const auto input=QByteArray("Label,Qty,Active,Amount,WhenAt\r\n\"O'Brien, é €\nline\",3,True,12.3400,2026-12-27 21:30:00\r\n\"\",0,False,-1.0001,2026-01-02\r\n,,,0.0000,\r\n");write(path,input);
    assert(transfer(0,"SourceRows",path)==3);assert(transfer(2,"SourceRows",exported)==3);assert(transfer(0,"TargetRows",exported)==3);assert(transfer(2,"TargetRows",legacy,1252)==3);assert(read(legacy).contains(char(0x80)));assert(transfer(0,"OtherRows",legacy,1252)==3);
    QSqlQuery sql(db);for(const char* name:{"TargetRows","OtherRows"}){assert(sql.exec(QString("SELECT Label,Qty,Active,Amount,WhenAt FROM %1 ORDER BY rowid").arg(name)));assert(sql.next() && sql.value(0).toString()==QString("O'Brien, é €\nline") && sql.value(1).toInt()==3 && sql.value(2).toInt()!=0 && linaccess::qtFieldValue(sql.value(3),"CURRENCY_REAL").currencyUnits==123400 && sql.value(4).toString()=="2026-12-27 21:30:00");assert(sql.next() && !sql.value(0).isNull() && sql.value(0).toString().isEmpty() && linaccess::qtFieldValue(sql.value(3),"CURRENCY_REAL").currencyUnits==-10001 && sql.value(4).toString()=="2026-01-02 00:00:00");assert(sql.next() && sql.value(0).isNull() && sql.value(1).isNull() && sql.value(4).isNull() && !sql.next());sql.finish();}
    auto query=database->member("CreateQueryDef",{VbaValue::string("OnlyLabels"),VbaValue::string("SELECT Label FROM SourceRows WHERE Qty=3")});assert(transfer(2,"OnlyLabels",exported)==1);assert(read(exported).contains("O'Brien"));
    const auto refuses=[&](const auto& action){bool failed=false;try{action();}catch(const linaccess::VbaRuntimeError&){failed=true;}assert(failed);};
    write(path,"Label,Qty\nfirst,1\nbad,not-a-number\n");refuses([&]{(void)transfer(0,"TargetRows",path);});assert(sql.exec("SELECT count(*) FROM TargetRows") && sql.next() && sql.value(0).toInt()==3);sql.finish();
    write(path,"Label,Label\nfirst,second\n");refuses([&]{(void)transfer(0,"TargetRows",path);});write(path,"Label\n\"broken\n");refuses([&]{(void)transfer(0,"TargetRows",path);});
    write(path,"Label\n\"😀\"\n");assert(transfer(0,"SourceRows",path)==1);const auto previous=read(legacy);refuses([&]{(void)transfer(2,"SourceRows",legacy,1252);});assert(read(legacy)==previous);
    database.reset();db.close();
}
void testExactDecimalValidationRules() {
    using namespace linaccess;
    QTemporaryDir tmp;assert(tmp.isValid());
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-decimal-validation");db.setDatabaseName(tmp.filePath("rules.linaccess"));assert(db.open());
    auto dao=makeDaoDatabase(db),table=dao->member("CreateTableDef",{VbaValue::string("DecimalRules")}).object;
    auto id=table->member("CreateField",{VbaValue::string("id"),VbaValue::integer(4)}).object;id->assign("Attributes",VbaValue::longInteger(16));table->member("Fields",{}).object->member("Append",{VbaValue::reference(id)});
    appendDesignerDecimalField(table,"Wide",28,4,false);
    appendDesignerDecimalField(table,"Other",28,4,false);
    dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    const auto value=[](const char* text){return sqlDecimalFieldValue(decimalLiteral(text),28,4);};
    const auto low=value("9007199254740993.0001"),high=value("9007199254740993.0002"),outside=value("9007199254740993.0003"),below=value("9007199254740993");
    QSqlQuery q(db);
    const auto insert=[&](const QVariant& wide,const QVariant& other=QVariant{}){
        assert(q.prepare("INSERT INTO DecimalRules(Wide,Other) VALUES(?,?)"));q.addBindValue(wide);q.addBindValue(other);
        const bool ok=q.exec();q.finish();return ok;
    };
    assert(insert(low)&&insert(high)&&insert(QVariant{}));
    const auto count=[&]{assert(q.exec("SELECT count(*) FROM DecimalRules")&&q.next());const auto n=q.value(0).toInt();q.finish();return n;};
    const auto rule="(Between 9007199254740993.0001 And 9007199254740993.0002 Or Is Null)";
    updateNativeFieldProperties(db,"DecimalRules","Wide",{{"ValidationRule",VbaValue::string(rule)},{"ValidationText",VbaValue::string("Exact Decimal range")}});
    const auto field=[&]{return dao->member("TableDefs",{VbaValue::string("DecimalRules")}).object->member("Fields",{VbaValue::string("Wide")}).object;};
    assert(field()->member("ValidationRule",{}).asText()==rule&&field()->member("ValidationText",{}).asText()=="Exact Decimal range");
    assert(nativeFieldValidationStrictNulls(db,"DecimalRules").contains("wide"));
    assert(!insert(outside)&&!insert(below)&&count()==3);assert(insert(high)&&insert(QVariant{})&&count()==5);
    const auto refuse=[&](const auto& operation){bool failed=false;try{operation();}catch(const VbaRuntimeError&){failed=true;}assert(failed);};
    refuse([&]{updateNativeFieldProperties(db,"DecimalRules","Wide",{{"ValidationRule",VbaValue::string(">=9007199254740993.0001")}});}); // existing Null must not silently pass
    refuse([&]{updateNativeFieldProperties(db,"DecimalRules","Wide",{{"ValidationRule",VbaValue::string(">=9007199254740993.0003 Or Is Null")}});});
    refuse([&]{updateNativeFieldProperties(db,"DecimalRules","Wide",{{"ValidationRule",VbaValue::string(">0.00000000000000000000000000001")}});});
    assert(field()->member("ValidationRule",{}).asText()==rule&&count()==5);
    auto records=dao->member("OpenRecordset",{VbaValue::string("DecimalRules")}).object;
    records->member("MoveFirst",{});records->member("Edit",{});records->assignItem("Wide",decimalLiteral("9007199254740993.0003"));
    refuse([&]{records->member("Update",{});});records->member("CancelUpdate",{});assert(records->item("Wide").asText()=="9007199254740993.0001");records->member("Close",{});
    const auto recordRule="Other Is Null Or (Wide Is Not Null And Wide >= Other And Other In (9007199254740993.0001, 9007199254740993.0002))";
    updateNativeTableValidation(db,"DecimalRules",recordRule,"Decimal field comparison");
    assert(!insert(low,high)&&!insert(QVariant{},low)&&!insert(high,below)&&count()==5);
    assert(insert(high,low)&&insert(high,high)&&count()==7);
    auto actual=dao->member("TableDefs",{VbaValue::string("DecimalRules")}).object;
    assert(actual->member("ValidationRule",{}).asText()==recordRule);
    refuse([&]{updateNativeTableValidation(db,"DecimalRules","Wide > Other","wrong");});assert(actual->member("ValidationRule",{}).asText()==recordRule&&count()==7);
    // Exact rule definitions survive Decimal reconstruction and copy.
    assert(copyNativeTable(db,"DecimalRules","DecimalRulesCopy")=="DecimalRulesCopy");
    auto copied=dao->member("TableDefs",{VbaValue::string("DecimalRulesCopy")}).object;assert(copied->member("ValidationRule",{}).asText()==recordRule&&copied->member("Fields",{VbaValue::string("Wide")}).object->member("ValidationRule",{}).asText()==rule);
    assert(q.prepare("INSERT INTO DecimalRulesCopy(Wide,Other) VALUES(?,?)"));q.addBindValue(low);q.addBindValue(high);assert(!q.exec());q.finish();
    db.close();
}
void testNativeDesignerDecimal() {
    using namespace linaccess;
    QTemporaryDir tmp;assert(tmp.isValid());
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-decimal-designer");db.setDatabaseName(tmp.filePath("designer.linaccess"));assert(db.open());
    auto dao=makeDaoDatabase(db);
    const auto newTable=[&](const char* name){return dao->member("CreateTableDef",{VbaValue::string(name)}).object;};
    const auto refuse=[&](const auto& operation){bool failed=false;try{operation();}catch(const VbaRuntimeError&){failed=true;}assert(failed);};
    auto invalid=newTable("InvalidDecimal");
    auto publicField=invalid->member("CreateField",{VbaValue::string("D"),VbaValue::integer(20)}).object;
    refuse([&]{invalid->member("Fields",{}).object->member("Append",{VbaValue::reference(publicField)});});
    refuse([&]{appendDesignerDecimalField(invalid,"D",29,4,false);});
    refuse([&]{appendDesignerDecimalField(invalid,"D",10,11,false);});
    refuse([&]{appendDesignerDecimalField(invalid,"D",28,4,false,"1.00001");});
    refuse([&]{appendDesignerDecimalField(invalid,"D",28,4,true,"Null");});
    assert(invalid->member("Fields",{}).object->member("Count",{}).asNumber()==0&&!db.tables().contains("InvalidDecimal"));
    auto table=newTable("DecimalDesigner");
    auto id=table->member("CreateField",{VbaValue::string("id"),VbaValue::integer(4)}).object;
    id->assign("Attributes",VbaValue::longInteger(16));table->member("Fields",{}).object->member("Append",{VbaValue::reference(id)});
    auto label=table->member("CreateField",{VbaValue::string("label"),VbaValue::integer(10),VbaValue::longInteger(20)}).object;
    table->member("Fields",{}).object->member("Append",{VbaValue::reference(label)});
    const std::string exact="999999999999999999999999.9999";
    appendDesignerDecimalField(table,"Wide",28,4,true,QString::fromStdString(exact));
    appendDesignerDecimalField(table,"Tiny",28,28,false);
    auto index=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;
    index->assign("Primary",VbaValue::logical(true));index->member("Fields",{}).object->member("Append",{index->member("CreateField",{VbaValue::string("id")})});
    table->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});
    dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    const QMap<QString,QPair<int,int>> shapes{{"wide",{28,4}},{"tiny",{28,28}}};
    assert(nativeTableDecimalTypes(db,"DecimalDesigner")==shapes);
    auto field=table->member("Fields",{VbaValue::string("Wide")}).object;
    assert(field->member("Type",{}).asNumber()==20&&field->member("Required",{}).truthy()&&field->member("DefaultValue",{}).asText()==exact);
    refuse([&]{(void)field->member("Size",{});});
    QSqlQuery q(db);assert(q.exec("INSERT INTO DecimalDesigner DEFAULT VALUES"));
    assert(q.exec("SELECT id,Wide,Tiny FROM DecimalDesigner")&&q.next()&&q.value(0).toInt()==1&&qtFieldText(q.value(1),"DECIMAL_EXACT").toStdString()==exact&&q.value(2).isNull());q.finish();
    auto records=dao->member("OpenRecordset",{VbaValue::string("DecimalDesigner")}).object;
    assert(records->member("Updatable",{}).truthy()&&records->item("Wide").asText()==exact);
    records->member("AddNew",{});assert(records->item("Wide").asText()==exact);
    records->assignItem("Tiny",decimalLiteral("0.0000000000000000000000000001"));records->member("Update",{});
    records->assign("Bookmark",records->member("LastModified",{}));assert(records->item("id").asNumber()==2&&records->item("Tiny").asText()=="0.0000000000000000000000000001");
    records->member("Edit",{});refuse([&]{records->assignItem("Wide",decimalLiteral("1.00001"));});
    records->assignItem("Wide",decimalLiteral("-9007199254740993.0001"));records->member("Update",{});
    records->member("Close",{});assert(q.exec("SELECT Wide FROM DecimalDesigner WHERE id=2")&&q.next()&&qtFieldText(q.value(0),"DECIMAL_EXACT")=="-9007199254740993.0001");q.finish();
    // The full typed row bytes and counter frontier must survive schema
    // reconstruction and copy, including the removed highest id.
    assert(q.exec("INSERT INTO DecimalDesigner DEFAULT VALUES"));assert(q.exec("DELETE FROM DecimalDesigner WHERE id=3"));q.finish();
    const auto physical=[&](const QString& name){
        QSqlQuery read(db);assert(read.exec("SELECT id,Wide,Tiny,label FROM "+name+" ORDER BY id"));
        QList<QVariantList> rows;while(read.next())rows.append({read.value(0),read.value(1),read.value(2),read.value(3)});return rows;
    };
    const auto original=physical("DecimalDesigner");
    const auto fieldOf=[&](const char* name){return dao->member("TableDefs",{VbaValue::string("DecimalDesigner")}).object->member("Fields",{VbaValue::string(name)}).object;};
    fieldOf("label")->assign("DefaultValue",VbaValue::string("\"new default\""));
    assert(physical("DecimalDesigner")==original&&nativeTableDecimalTypes(db,"DecimalDesigner")==shapes);
    fieldOf("label")->assign("OrdinalPosition",VbaValue::longInteger(3));
    assert(physical("DecimalDesigner")==original&&nativeTableDecimalTypes(db,"DecimalDesigner")==shapes);
    assert(q.exec("PRAGMA table_info('DecimalDesigner')")&&q.next()&&q.value(1).toString()=="id"&&q.next()&&q.value(1).toString()=="Wide"&&q.next()&&q.value(1).toString()=="Tiny"&&q.next()&&q.value(1).toString()=="label");q.finish();
    refuse([&]{fieldOf("Tiny")->assign("Required",VbaValue::logical(true));});assert(physical("DecimalDesigner")==original);
    assert(!fieldOf("Tiny")->member("Required",{}).truthy());
    refuse([&]{fieldOf("Wide")->assign("DefaultValue",VbaValue::string("1.23456"));});
    refuse([&]{fieldOf("Wide")->assign("DefaultValue",VbaValue::string("="));});
    assert(fieldOf("Wide")->member("DefaultValue",{}).asText()==exact&&physical("DecimalDesigner")==original);
    fieldOf("Wide")->assign("Required",VbaValue::logical(false));assert(!fieldOf("Wide")->member("Required",{}).truthy());
    fieldOf("Wide")->assign("DefaultValue",VbaValue::string("=-999999999999999999999999.9999"));
    assert(fieldOf("Wide")->member("DefaultValue",{}).asText()=="-999999999999999999999999.9999"&&physical("DecimalDesigner")==original);
    assert(copyNativeTable(db,"DecimalDesigner","DecimalDesignerCopy")=="DecimalDesignerCopy");
    assert(nativeTableDecimalTypes(db,"DecimalDesignerCopy")==shapes&&physical("DecimalDesignerCopy")==original&&physical("DecimalDesigner")==original);
    assert(q.exec("INSERT INTO DecimalDesignerCopy DEFAULT VALUES"));assert(q.exec("SELECT id,Wide,label FROM DecimalDesignerCopy ORDER BY id DESC LIMIT 1")&&q.next()&&q.value(0).toInt()==4&&qtFieldText(q.value(1),"DECIMAL_EXACT")=="-999999999999999999999999.9999"&&q.value(2).toString()=="new default");q.finish();
    assert(physical("DecimalDesigner")==original);
    assert(q.exec("PRAGMA ignore_check_constraints=ON"));refuse([&]{(void)copyNativeTable(db,"DecimalDesigner","RefusedCopy");});assert(!db.tables().contains("RefusedCopy"));
    refuse([&]{appendDesignerDecimalFieldToExisting(db,"DecimalDesigner","Rejected",28,4,false,"1");});assert(q.exec("PRAGMA ignore_check_constraints=OFF"));
    const auto columnCount=[&]{return db.record("DecimalDesigner").count();};
    assert(columnCount()==4);
    refuse([&]{appendDesignerDecimalFieldToExisting(db,"DecimalDesigner","Rejected",4,5,false);});
    refuse([&]{appendDesignerDecimalFieldToExisting(db,"DecimalDesigner","Rejected",28,4,true);});
    refuse([&]{appendDesignerDecimalFieldToExisting(db,"DecimalDesigner","Rejected",28,4,false,"1.00001");});
    assert(columnCount()==4&&physical("DecimalDesigner")==original&&nativeTableDecimalTypes(db,"DecimalDesigner")==shapes);
    auto existing=dao->member("TableDefs",{VbaValue::string("DecimalDesigner")}).object;
    auto unsupported=existing->member("CreateField",{VbaValue::string("PublicDecimal"),VbaValue::integer(20)}).object;
    refuse([&]{existing->member("Fields",{}).object->member("Append",{VbaValue::reference(unsupported)});});assert(columnCount()==4);
    appendDesignerDecimalFieldToExisting(db,"DecimalDesigner","AddedExact",28,28,true,"0.0000000000000000000000000001");
    appendDesignerDecimalFieldToExisting(db,"DecimalDesigner","AddedNullable",17,5,false);
    auto afterShapes=shapes;afterShapes.insert("addedexact",{28,28});afterShapes.insert("addednullable",{17,5});
    assert(columnCount()==6&&nativeTableDecimalTypes(db,"DecimalDesigner")==afterShapes&&physical("DecimalDesigner")==original);
    assert(q.exec("SELECT AddedExact,AddedNullable FROM DecimalDesigner ORDER BY id"));
    for(int i=0;i<2;++i)assert(q.next()&&qtFieldText(q.value(0),"DECIMAL_EXACT")=="0.0000000000000000000000000001"&&q.value(1).isNull());assert(!q.next());q.finish();
    assert(q.exec("INSERT INTO DecimalDesigner DEFAULT VALUES"));assert(q.exec("SELECT id,AddedExact,AddedNullable FROM DecimalDesigner ORDER BY id DESC LIMIT 1")&&q.next()&&q.value(0).toInt()==4&&qtFieldText(q.value(1),"DECIMAL_EXACT")=="0.0000000000000000000000000001"&&q.value(2).isNull());q.finish();
    assert(nativeTableDecimalTypes(db,"DecimalDesignerCopy")==shapes);
    // A native shape migration rewrites only the checked definition. Raw
    // Decimal keys remain identical because they encode value, not shape.
    const auto beforeShape=physical("DecimalDesigner");
    refuse([&]{changeNativeDecimalFieldShape(db,"DecimalDesigner","AddedExact",28,27);});
    refuse([&]{changeNativeDecimalFieldShape(db,"DecimalDesigner","Wide",28,5);});
    refuse([&]{changeNativeDecimalFieldShape(db,"DecimalDesigner","AddedNullable",0,0);});
    assert(nativeTableDecimalTypes(db,"DecimalDesigner")==afterShapes&&physical("DecimalDesigner")==beforeShape);
    changeNativeDecimalFieldShape(db,"DecimalDesigner","AddedNullable",20,6);afterShapes["addednullable"]={20,6};
    assert(nativeTableDecimalTypes(db,"DecimalDesigner")==afterShapes&&physical("DecimalDesigner")==beforeShape);
    assert(q.prepare("UPDATE DecimalDesigner SET AddedNullable=? WHERE id=1"));const auto precise=sqlDecimalFieldValue(decimalLiteral("90071992547409.123456"),20,6);q.addBindValue(precise);assert(q.exec());q.finish();
    refuse([&]{changeNativeDecimalFieldShape(db,"DecimalDesigner","AddedNullable",20,5);});
    refuse([&]{changeNativeDecimalFieldShape(db,"DecimalDesigner","AddedNullable",19,6);});
    assert(nativeTableDecimalTypes(db,"DecimalDesigner")==afterShapes);
    changeNativeDecimalFieldShape(db,"DecimalDesigner","AddedNullable",21,6);afterShapes["addednullable"]={21,6};
    changeNativeDecimalFieldShape(db,"DecimalDesigner","AddedNullable",21,6); // no-op
    assert(nativeTableDecimalTypes(db,"DecimalDesigner")==afterShapes&&physical("DecimalDesigner")==beforeShape);
    assert(q.exec("SELECT AddedNullable FROM DecimalDesigner WHERE id=1")&&q.next()&&q.value(0).toByteArray()==precise.toByteArray());q.finish();
    assert(copyNativeTable(db,"DecimalDesigner","ShapeCopy")=="ShapeCopy"&&nativeTableDecimalTypes(db,"ShapeCopy")==afterShapes&&physical("ShapeCopy")==beforeShape);
    assert(q.exec("SELECT AddedNullable FROM ShapeCopy WHERE id=1")&&q.next()&&q.value(0).toByteArray()==precise.toByteArray());q.finish();
    db.close();assert(db.open());installJetSqlFunctions(db);assert(nativeTableDecimalTypes(db,"DecimalDesigner")==afterShapes&&nativeTableDecimalTypes(db,"DecimalDesignerCopy")==shapes&&nativeTableDecimalTypes(db,"ShapeCopy")==afterShapes);
    assert(q.exec("SELECT count(*) FROM DecimalDesigner")&&q.next()&&q.value(0).toInt()==3);q.finish();assert(q.exec("SELECT count(*) FROM DecimalDesignerCopy")&&q.next()&&q.value(0).toInt()==3);q.finish();db.close();
}
void testMakeTableDirectFieldStorage() {
    using namespace linaccess;
    QTemporaryDir tmp;assert(tmp.isValid());
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-make-table-field-storage");db.setDatabaseName(tmp.filePath("typed.linaccess"));assert(db.open());installJetSqlFunctions(db);
    auto dao=makeDaoDatabase(db);
    const auto run=[&](const QString& sql){dao->member("Execute",{VbaValue::string(sql.toStdString())});};
    auto table=dao->member("CreateTableDef",{VbaValue::string("TypedSource")}).object;
    const std::vector<std::tuple<QString,int,int>> fields{{"Label",10,7},{"Notes",12,0},{"ByteValue",2,1},{"ShortValue",3,2},{"LongValue",4,4},{"SingleValue",6,4},{"DoubleValue",7,8},{"Flag",1,1},{"Payload",11,0}};
    for(const auto& [name,type,size]:fields) {
        std::vector<VbaValue> args{VbaValue::string(name.toStdString()),VbaValue::integer(type)};
        if(type==10)args.push_back(VbaValue::longInteger(size));
        auto field=table->member("CreateField",args).object;
        if(type==10) {
            field->assign("Required",VbaValue::logical(true));field->assign("AllowZeroLength",VbaValue::logical(false));
            field->assign("DefaultValue",VbaValue::string("\"Alpha\""));field->assign("ValidationRule",VbaValue::string("Like \"A*\""));
        }
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    }
    dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    QSqlQuery q(db);
    assert(q.exec("CREATE UNIQUE INDEX SourceLabel ON TypedSource(Label)"));
    assert(q.exec("INSERT INTO TypedSource VALUES('Alpha','memo contents',255,-32768,2147483647,0.5,1.25,-1,X'0001FF')"));
    assert(q.exec("INSERT INTO TypedSource VALUES('Aβ',NULL,NULL,NULL,NULL,NULL,NULL,NULL,NULL)"));
    const auto sourceDigest=[&]{
        QSqlQuery read(db);assert(read.exec("SELECT * FROM TypedSource ORDER BY Label"));QList<QVariantList> rows;
        while(read.next()){QVariantList row;for(int i=0;i<read.record().count();++i)row.append(read.value(i));rows.append(row);}return rows;
    };
    const auto original=sourceDigest();
    auto make=dao->member("CreateQueryDef",{VbaValue::string("TypedMake"),VbaValue::string("PARAMETERS [minimum] Long; SELECT T.Label AS [Short Label], T.Notes,T.ByteValue,T.ShortValue,T.LongValue,T.SingleValue,T.DoubleValue,T.Flag,T.Payload INTO TypedCopy FROM TypedSource AS T WHERE T.LongValue >= [minimum] OR T.LongValue Is Null")}).object;
    make->member("Parameters",{VbaValue::string("minimum")}).object->assign("Value",VbaValue::longInteger(0));
    make->member("Execute",{});assert(make->member("RecordsAffected",{}).asNumber()==2);
    const auto check=[&](const QString& name,bool alias){
        auto created=dao->member("TableDefs",{VbaValue::string(name.toStdString())}).object;
        assert(created->member("Indexes",{}).object->member("Count",{}).asNumber()==0);
        for(const auto& [field,type,size]:fields) {
            const auto key=alias&&field=="Label"?QString("Short Label"):field;
            auto actual=created->member("Fields",{VbaValue::string(key.toStdString())}).object;
            assert(actual->member("Type",{}).asNumber()==type&&actual->member("Size",{}).asNumber()==size);
        }
        return created;
    };
    auto copied=check("TypedCopy",true);
    assert(q.exec("SELECT * FROM TypedCopy ORDER BY [Short Label]"));QList<QVariantList> copiedRows;
    while(q.next()){QVariantList row;for(int i=0;i<q.record().count();++i)row.append(q.value(i));copiedRows.append(row);}q.finish();assert(copiedRows==original);
    // Intrinsic field sizes are retained. Source Required/validation,
    // default and unique index do not become destination restrictions.
    assert(q.exec("INSERT INTO TypedCopy DEFAULT VALUES"));assert(q.exec("INSERT INTO TypedCopy([Short Label]) VALUES('Alpha'),(''),('B')"));
    assert(q.exec("SELECT COUNT(*) FROM TypedCopy WHERE [Short Label] IS NULL")&&q.next()&&q.value(0).toInt()==1);q.finish();
    const auto fails=[&](const auto& operation,int expected=0){int code=0;try{operation();}catch(const VbaRuntimeError& error){code=error.number;}assert(code&&(!expected||code==expected));};
    fails([&]{run("INSERT INTO TypedCopy([Short Label]) VALUES('12345678')");},3163);
    assert(!q.exec("INSERT INTO TypedCopy(ByteValue) VALUES(256)"));q.finish();
    assert(!q.exec("INSERT INTO TypedCopy(ShortValue) VALUES(32768)"));q.finish();
    assert(!q.exec("INSERT INTO TypedCopy(Payload) VALUES('not a blob')"));q.finish();
    fails([&]{make->member("Execute",{});},3010);
    run("SELECT T.* INTO EmptyTyped FROM TypedSource T WHERE LongValue < 0");assert(dao->member("RecordsAffected",{}).asNumber()==0);check("EmptyTyped",false);
    // A completely typed make-table result is a new, editable native
    // table, not a read-only copy of its source schema properties.
    run("SELECT Label,Notes,ByteValue INTO EditableMade FROM TypedSource");
    const auto editable=[&](){return dao->member("TableDefs",{VbaValue::string("EditableMade")}).object;};
    const auto localField=[&](const char* name){return editable()->member("Fields",{VbaValue::string(name)}).object;};
    auto label=localField("Label");
    assert(label->member("Type",{}).asNumber()==10&&label->member("Size",{}).asNumber()==7);
    assert(!label->member("Required",{}).truthy()&&label->member("AllowZeroLength",{}).truthy());
    assert(label->member("DefaultValue",{}).asText().empty()&&label->member("ValidationRule",{}).asText().empty());
    assert(label->member("Attributes",{}).asNumber()==2);
    label->assign("Size",VbaValue::longInteger(8));assert(label->member("Size",{}).asNumber()==8);
    run("INSERT INTO EditableMade(Label,ByteValue) VALUES('12345678',42)");
    fails([&]{label->assign("Size",VbaValue::longInteger(7));});
    assert(localField("Label")->member("Size",{}).asNumber()==8);
    label=localField("Label");label->assign("DefaultValue",VbaValue::string("\"new\""));
    label->assign("Required",VbaValue::logical(true));label->assign("AllowZeroLength",VbaValue::logical(false));
    label->assign("Name",VbaValue::string("LocalLabel"));assert(label->member("Name",{}).asText()=="LocalLabel");
    assert(localField("LocalLabel")->member("Size",{}).asNumber()==8&&localField("LocalLabel")->member("Required",{}).truthy()&&!localField("LocalLabel")->member("AllowZeroLength",{}).truthy());
    run("INSERT INTO EditableMade DEFAULT VALUES");
    assert(q.exec("SELECT COUNT(*) FROM EditableMade WHERE LocalLabel='new'")&&q.next()&&q.value(0).toInt()==1);q.finish();
    fails([&]{run("INSERT INTO EditableMade(LocalLabel) VALUES(NULL)");},3314);
    fails([&]{run("INSERT INTO EditableMade(LocalLabel) VALUES('')");});
    // A real native index can be created on the independently authored
    // table; no source index was inherited.
    auto idx=editable()->member("CreateIndex",{VbaValue::string("LocalLabelIndex")}).object;
    idx->member("Fields",{}).object->member("Append",{idx->member("CreateField",{VbaValue::string("LocalLabel")})});
    editable()->member("Indexes",{}).object->member("Append",{VbaValue::reference(idx)});
    assert(editable()->member("Indexes",{}).object->member("Count",{}).asNumber()==1);
    const auto csvPath=tmp.filePath("editable.csv");
    const auto writeCsv=[&](const QByteArray& data){QFile csv(csvPath);assert(csv.open(QIODevice::WriteOnly|QIODevice::Truncate)&&csv.write(data)==data.size());};
    const auto appendCsv=[&]{return nativeTransferText(db,{VbaValue::integer(0),VbaValue::string(""),VbaValue::string("EditableMade"),VbaValue::string(csvPath.toStdString()),VbaValue::logical(true),VbaValue::missing(),VbaValue::longInteger(65001)});};
    writeCsv("LocalLabel,Notes,ByteValue\r\nNéu,from csv,42\r\n");assert(appendCsv()==1);
    assert(q.exec("SELECT Notes,ByteValue FROM EditableMade WHERE LocalLabel='Néu'")&&q.next()&&q.value(0).toString()=="from csv"&&q.value(1).toInt()==42&&!q.next());q.finish();
    assert(q.exec("SELECT COUNT(*) FROM EditableMade")&&q.next());const auto beforeCsv=q.value(0).toInt();q.finish();
    writeCsv("LocalLabel,Notes,ByteValue\r\ngood,first,1\r\n123456789,too long,2\r\n");fails([&]{(void)appendCsv();});
    assert(q.exec("SELECT COUNT(*) FROM EditableMade")&&q.next()&&q.value(0).toInt()==beforeCsv);q.finish();
    auto sourceLabel=dao->member("TableDefs",{VbaValue::string("TypedSource")}).object->member("Fields",{VbaValue::string("Label")}).object;
    assert(sourceLabel->member("Size",{}).asNumber()==7&&sourceLabel->member("Required",{}).truthy()&&!sourceLabel->member("AllowZeroLength",{}).truthy());
    assert(sourceLabel->member("DefaultValue",{}).asText()=="\"Alpha\""&&!sourceLabel->member("ValidationRule",{}).asText().empty());
    run("SELECT * INTO CopiedAgain FROM TypedCopy WHERE [Short Label]='Alpha'");
    check("CopiedAgain",true);assert(dao->member("RecordsAffected",{}).asNumber()==2);
    fails([&]{run("INSERT INTO CopiedAgain([Short Label]) VALUES('12345678')");},3163);
    assert(db.transaction());run("SELECT * INTO RolledBack FROM TypedSource");check("RolledBack",false);assert(db.rollback());assert(!db.tables().contains("RolledBack"));
    assert(q.exec("SELECT COUNT(*) FROM _la_table_schema WHERE table_name='RolledBack'")&&q.next()&&q.value(0).toInt()==0);q.finish();
    // Reject malformed source data, without leaving a partial destination.
    assert(db.transaction());assert(q.exec("PRAGMA ignore_check_constraints=ON"));assert(q.exec("UPDATE TypedSource SET Label='too long for target' WHERE Label='Alpha'"));assert(q.exec("PRAGMA ignore_check_constraints=OFF"));
    fails([&]{run("SELECT * INTO FailedTyped FROM TypedSource");},3163);
    assert(!db.tables().contains("FailedTyped"));assert(q.exec("SELECT COUNT(*) FROM _la_table_schema WHERE table_name='FailedTyped'")&&q.next()&&q.value(0).toInt()==0);q.finish();assert(db.rollback());
    assert(sourceDigest()==original);
    // Projection expressions have no source-field capacity proof.
    run("SELECT Label & '!' AS Derived INTO ComputedText FROM TypedSource");
    assert(q.exec("SELECT Derived FROM ComputedText WHERE Derived='Alpha!'")&&q.next());q.finish();
    assert(q.exec("CREATE TABLE ImportedStorage(Label TEXT CHECK(linaccess_jet_text_capacity(\"Label\",5)),ByteValue INTEGER,DoubleValue REAL)"));
    assert(q.prepare("INSERT INTO _la_table_schema VALUES('ImportedStorage',?)"));
    q.addBindValue(QJsonDocument(QJsonArray{
        QJsonObject{{"name","Label"},{"source_origin","MDBTOOLS_MYSQL"},{"source_type","VARCHAR"},{"source_size",5}},
        QJsonObject{{"name","ByteValue"},{"source_origin","MDBTOOLS_MYSQL"},{"source_type","TINYINT"}},
        QJsonObject{{"name","DoubleValue"},{"source_origin","MDBTOOLS_MYSQL"},{"source_type","DOUBLE"}}}).toJson(QJsonDocument::Compact));
    assert(q.exec());q.finish();assert(q.exec("INSERT INTO ImportedStorage VALUES('hello',255,1.25)"));
    run("SELECT * INTO ImportedCopy FROM ImportedStorage");
    auto imported=dao->member("TableDefs",{VbaValue::string("ImportedCopy")}).object;
    for(const auto& [field,type,size]:std::vector<std::tuple<QString,int,int>>{{"Label",10,5},{"ByteValue",2,1},{"DoubleValue",7,8}}) {
        auto actual=imported->member("Fields",{VbaValue::string(field.toStdString())}).object;
        assert(actual->member("Type",{}).asNumber()==type&&actual->member("Size",{}).asNumber()==size);
    }
    assert(q.exec("SELECT Label,ByteValue,DoubleValue FROM ImportedCopy")&&q.next()&&q.value(0).toString()=="hello"&&q.value(1).toInt()==255&&q.value(2).toDouble()==1.25);q.finish();
    // Two independently proven physical sources, including same-named
    // columns with different capacities and an unmatched LEFT JOIN row.
    const std::vector<std::tuple<QString,int,int>> joinedFields{{"Left Label",10,7},{"Right Label",10,5},{"Notes",12,0},{"LeftByte",2,1},{"RightDouble",7,8}};
    const auto checkJoined=[&](const QString& name){
        auto created=dao->member("TableDefs",{VbaValue::string(name.toStdString())}).object;
        assert(created->member("Indexes",{}).object->member("Count",{}).asNumber()==0);
        for(const auto& [field,type,size]:joinedFields){
            auto actual=created->member("Fields",{VbaValue::string(field.toStdString())}).object;
            assert(actual->member("Type",{}).asNumber()==type&&actual->member("Size",{}).asNumber()==size);
        }
    };
    const QString projection="SELECT L.Label AS [Left Label],R.Label AS [Right Label],Notes,L.ByteValue AS LeftByte,R.DoubleValue AS RightDouble INTO ";
    run(projection+"JoinedCopy FROM TypedSource AS L LEFT JOIN ImportedStorage AS R ON L.ByteValue=R.ByteValue");
    assert(dao->member("RecordsAffected",{}).asNumber()==2);checkJoined("JoinedCopy");
    assert(q.exec("SELECT * FROM JoinedCopy ORDER BY [Left Label]")&&q.next()&&q.value(0).toString()=="Alpha"&&q.value(1).toString()=="hello"&&q.value(2).toString()=="memo contents"&&q.value(3).toInt()==255&&q.value(4).toDouble()==1.25);
    assert(q.next()&&q.value(0).toString()==QString::fromUtf8("Aβ")&&q.value(1).isNull()&&q.value(2).isNull()&&q.value(3).isNull()&&q.value(4).isNull()&&!q.next());q.finish();
    // Seven BMP characters, not seven UTF-8 bytes.
    const auto seven=QString::fromUtf8("ÄÖÜäöüß");assert(seven.size()==7&&seven.toUtf8().size()>7);
    run("INSERT INTO JoinedCopy([Left Label],[Right Label]) VALUES('"+seven+"','12345')");
    fails([&]{run("INSERT INTO JoinedCopy([Left Label]) VALUES('"+seven+"x')");},3163);
    fails([&]{run("INSERT INTO JoinedCopy([Right Label]) VALUES('123456')");},3163);
    assert(q.exec("SELECT COUNT(*) FROM JoinedCopy WHERE [Left Label]='"+seven+"'")&&q.next()&&q.value(0).toInt()==1);q.finish();
    const auto inner=dao->member("CreateQueryDef",{VbaValue::string("JoinedEmpty"),VbaValue::string(("PARAMETERS [maximum] Long; "+projection+"EmptyJoined FROM TypedSource L INNER JOIN ImportedStorage R ON L.ByteValue=R.ByteValue WHERE R.ByteValue<[maximum]").toStdString())}).object;
    inner->member("Parameters",{VbaValue::string("maximum")}).object->assign("Value",VbaValue::longInteger(0));inner->member("Execute",{});
    assert(inner->member("RecordsAffected",{}).asNumber()==0);checkJoined("EmptyJoined");
    run("SELECT L.Label AS SavedLabel,SavedLabel & R.Label AS Derived INTO MixedJoined FROM TypedSource L INNER JOIN ImportedStorage R ON L.ByteValue=R.ByteValue");
    auto saved=dao->member("TableDefs",{VbaValue::string("MixedJoined")}).object->member("Fields",{VbaValue::string("SavedLabel")}).object;
    assert(saved->member("Type",{}).asNumber()==10&&saved->member("Size",{}).asNumber()==7);
    assert(q.exec("SELECT SavedLabel,Derived FROM MixedJoined")&&q.next()&&q.value(0).toString()=="Alpha"&&q.value(1).toString()=="Alphahello");q.finish();
    assert(q.exec("INSERT INTO MixedJoined(Derived) VALUES('not constrained by input capacity')"));
    fails([&]{run("SELECT L.Label AS Same,R.Label AS Same INTO DuplicateJoined FROM TypedSource L INNER JOIN ImportedStorage R ON L.ByteValue=R.ByteValue");},3251);
    assert(!db.tables().contains("DuplicateJoined"));
    assert(q.exec("CREATE TEMP TABLE ImportedStorage(Label TEXT,ByteValue INTEGER,DoubleValue REAL)"));
    assert(q.exec("INSERT INTO temp.ImportedStorage VALUES('shadow data',255,0.5)"));
    run("SELECT L.Label AS SourceLabel,R.Label AS ShadowLabel INTO UnprovenJoined FROM TypedSource L INNER JOIN ImportedStorage R ON L.ByteValue=R.ByteValue");
    assert(q.exec("SELECT SourceLabel,ShadowLabel FROM UnprovenJoined")&&q.next()&&q.value(0).toString()=="Alpha"&&q.value(1).toString()=="shadow data");q.finish();
    assert(q.exec("SELECT COUNT(*) FROM _la_table_schema WHERE table_name='UnprovenJoined'")&&q.next()&&q.value(0).toInt()==0);q.finish();
    assert(q.exec("DROP TABLE temp.ImportedStorage"));
    assert(q.exec("SELECT Label,ByteValue,DoubleValue FROM ImportedStorage")&&q.next()&&q.value(0).toString()=="hello"&&q.value(1).toInt()==255&&q.value(2).toDouble()==1.25&&!q.next());q.finish();
    auto sourceQuery=dao->member("CreateQueryDef",{VbaValue::string("ProjectionBase"),VbaValue::string("SELECT T.Label AS NamedLabel,T.Notes AS NamedMemo FROM TypedSource AS T WHERE T.ByteValue=255")}).object;
    const auto checkSaved=[&](const QString& name,const QString& field,int size){
        auto created=dao->member("TableDefs",{VbaValue::string(name.toStdString())}).object;
        auto actual=created->member("Fields",{VbaValue::string(field.toStdString())}).object;
        assert(actual->member("Type",{}).asNumber()==10&&actual->member("Size",{}).asNumber()==size);
        assert(created->member("Indexes",{}).object->member("Count",{}).asNumber()==0);
        return created;
    };
    const auto makeSaved=dao->member("CreateQueryDef",{VbaValue::string("MakeProjectionBase"),VbaValue::string("SELECT Q.NamedLabel AS CopyLabel,Q.NamedMemo AS CopyMemo INTO SavedSourceCopy FROM ProjectionBase AS Q")}).object;
    makeSaved->member("Execute",{});assert(makeSaved->member("RecordsAffected",{}).asNumber()==1);
    auto savedCopy=checkSaved("SavedSourceCopy","CopyLabel",7);
    auto memo=savedCopy->member("Fields",{VbaValue::string("CopyMemo")}).object;
    assert(memo->member("Type",{}).asNumber()==12&&memo->member("Size",{}).asNumber()==0);
    assert(q.exec("SELECT CopyLabel,CopyMemo FROM SavedSourceCopy")&&q.next()&&q.value(0).toString()=="Alpha"&&q.value(1).toString()=="memo contents"&&!q.next());q.finish();
    run("SELECT Q.NamedLabel AS EmptyLabel INTO EmptySavedCopy FROM ProjectionBase Q WHERE Q.NamedLabel='missing'");
    assert(dao->member("RecordsAffected",{}).asNumber()==0);checkSaved("EmptySavedCopy","EmptyLabel",7);
    run("SELECT Q.* INTO WildSavedCopy FROM ProjectionBase AS Q");checkSaved("WildSavedCopy","NamedLabel",7);
    fails([&]{run("INSERT INTO SavedSourceCopy(CopyLabel) VALUES('12345678')");},3163);
    const auto derived=dao->member("CreateQueryDef",{VbaValue::string("MixedProjection"),VbaValue::string("SELECT T.Label AS DirectLabel,T.Label & '!' AS DerivedLabel FROM TypedSource AS T WHERE T.ByteValue=255")}).object;
    const auto makeMixed=dao->member("CreateQueryDef",{VbaValue::string("MakeMixedProjection"),VbaValue::string("SELECT Q.DirectLabel AS DirectCopy,Q.DerivedLabel AS DerivedCopy INTO MixedSavedCopy FROM MixedProjection AS Q")}).object;
    makeMixed->member("Execute",{});
    checkSaved("MixedSavedCopy","DirectCopy",7);
    assert(q.exec("SELECT DirectCopy,DerivedCopy FROM MixedSavedCopy")&&q.next()&&q.value(0).toString()=="Alpha"&&q.value(1).toString()=="Alpha!"&&!q.next());q.finish();
    assert(q.exec("INSERT INTO MixedSavedCopy(DerivedCopy) VALUES('not constrained by input capacity')"));
    fails([&]{dao->member("TableDefs",{VbaValue::string("MixedSavedCopy")}).object->member("Fields",{VbaValue::string("DirectCopy")}).object->assign("Size",VbaValue::longInteger(12));},383);

    sourceQuery->assign("SQL",VbaValue::string("SELECT R.Label AS NamedLabel FROM ImportedStorage AS R"));
    const auto makeChanged=dao->member("CreateQueryDef",{VbaValue::string("MakeChangedProjection"),VbaValue::string("SELECT Q.NamedLabel AS CopyLabel INTO ChangedSavedCopy FROM ProjectionBase AS Q")}).object;
    makeChanged->member("Execute",{});
    checkSaved("ChangedSavedCopy","CopyLabel",5);checkSaved("SavedSourceCopy","CopyLabel",7);
    assert(q.exec("SELECT CopyLabel FROM ChangedSavedCopy")&&q.next()&&q.value(0).toString()=="hello"&&!q.next());q.finish();
    // Alter the catalog without reinstalling its TEMP view. Do not copy
    // old rows with new metadata, or new rows with old metadata.
    assert(q.exec("SELECT definition FROM _la_objects WHERE kind='query' AND name='ProjectionBase'")&&q.next());
    const auto correctDefinition=q.value(0);auto stale=QJsonDocument::fromJson(correctDefinition.toByteArray()).object();q.finish();
    stale.insert("sql","SELECT T.Label AS NamedLabel FROM TypedSource AS T");
    assert(q.prepare("UPDATE _la_objects SET definition=? WHERE kind='query' AND name='ProjectionBase'"));
    q.addBindValue(QJsonDocument(stale).toJson(QJsonDocument::Compact));assert(q.exec());q.finish();
    fails([&]{(void)accessMakeTableSource(db,compileAccessQuery("SELECT Q.NamedLabel AS CopyLabel INTO StaleSavedCopy FROM ProjectionBase AS Q"));},3251);
    assert(!db.tables().contains("StaleSavedCopy"));
    run("SELECT Q.NamedLabel AS CopyLabel INTO RefreshedSavedCopy FROM ProjectionBase AS Q");
    assert(dao->member("RecordsAffected",{}).asNumber()==2);checkSaved("RefreshedSavedCopy","CopyLabel",7);
    assert(q.exec("SELECT CopyLabel FROM RefreshedSavedCopy ORDER BY CopyLabel")&&q.next()&&q.value(0).toString()=="Alpha"&&q.next()&&q.value(0).toString()==QString::fromUtf8("Aβ")&&!q.next());q.finish();
    assert(q.prepare("UPDATE _la_objects SET definition=? WHERE kind='query' AND name='ProjectionBase'"));q.addBindValue(correctDefinition);assert(q.exec());q.finish();
    // Substitute the registered view's actual SQL. Same output name,
    // a different physical source/size, must not bypass source identity.
    assert(q.exec("DROP VIEW temp.ProjectionBase"));
    assert(q.exec("CREATE TEMP VIEW ProjectionBase AS SELECT T.Label AS NamedLabel FROM TypedSource AS T"));
    // Physical-only make-table does not refresh unrelated saved views.
    run("SELECT Label INTO UnrelatedPhysical FROM TypedSource");checkSaved("UnrelatedPhysical","Label",7);
    fails([&]{(void)accessMakeTableSource(db,compileAccessQuery("SELECT Q.NamedLabel AS CopyLabel INTO SubstitutedSavedCopy FROM ProjectionBase AS Q"));},3251);
    assert(!db.tables().contains("SubstitutedSavedCopy"));
    run("SELECT Q.NamedLabel AS CopyLabel INTO RepairedViewCopy FROM ProjectionBase AS Q");checkSaved("RepairedViewCopy","CopyLabel",5);
    assert(q.exec("SELECT CopyLabel FROM RepairedViewCopy")&&q.next()&&q.value(0).toString()=="hello"&&!q.next());q.finish();
    sourceQuery->assign("SQL",VbaValue::string("SELECT R.Label AS NamedLabel FROM ImportedStorage AS R WHERE R.ByteValue=255"));
    run("SELECT Q.NamedLabel AS CopyLabel INTO RestoredSavedCopy FROM ProjectionBase AS Q");checkSaved("RestoredSavedCopy","CopyLabel",5);
    // New saved sources are executable immediately, for both Database.Execute
    // and an independent detached QueryDef. A sole inner wildcard inherits
    // exact physical field order, not an observed row's value types.
    const auto fresh=dao->member("CreateQueryDef",{VbaValue::string("FreshWildcard"),VbaValue::string("SELECT T.* FROM TypedSource T WHERE ByteValue=255")}).object;
    run("SELECT Q.Label AS LabelCopy,Q.Notes AS MemoCopy INTO FreshDirectCopy FROM FreshWildcard Q");
    auto freshCopy=checkSaved("FreshDirectCopy","LabelCopy",7);
    assert(dao->member("RecordsAffected",{}).asNumber()==1&&freshCopy->member("Fields",{VbaValue::string("MemoCopy")}).object->member("Type",{}).asNumber()==12);
    assert(q.exec("SELECT LabelCopy,MemoCopy FROM FreshDirectCopy")&&q.next()&&q.value(0).toString()=="Alpha"&&q.value(1).toString()=="memo contents"&&!q.next());q.finish();
    const auto detachedSource=dao->member("CreateQueryDef",{VbaValue::string("DetachedWildcard"),VbaValue::string("SELECT * FROM ImportedStorage")}).object;
    auto detachedMake=dao->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("PARAMETERS [maximum] Long; SELECT Q.Label AS EmptyLabel INTO DetachedSavedCopy FROM DetachedWildcard Q WHERE Q.ByteValue<[maximum]")}).object;
    detachedMake->member("Parameters",{VbaValue::string("maximum")}).object->assign("Value",VbaValue::longInteger(0));
    detachedMake->member("Execute",{});assert(detachedMake->member("RecordsAffected",{}).asNumber()==0);checkSaved("DetachedSavedCopy","EmptyLabel",5);
    fails([&]{run("INSERT INTO FreshDirectCopy(LabelCopy) VALUES('12345678')");},3163);
    // Two independently verified saved-query layers on top of a
    // wildcard source, and a flat saved LEFT JOIN with distinct field sizes.
    const auto layer2=dao->member("CreateQueryDef",{VbaValue::string("ChainLayer2"),VbaValue::string("SELECT W.Label AS AliasLabel FROM FreshWildcard AS W")}).object;
    const auto layer3=dao->member("CreateQueryDef",{VbaValue::string("ChainLayer3"),VbaValue::string("SELECT A.AliasLabel AS RenamedLabel FROM ChainLayer2 AS A")}).object;
    run("SELECT Q.RenamedLabel AS CopyLabel INTO ChainCopy FROM ChainLayer3 AS Q");
    assert(dao->member("RecordsAffected",{}).asNumber()==1);checkSaved("ChainCopy","CopyLabel",7);
    assert(q.exec("SELECT CopyLabel FROM ChainCopy")&&q.next()&&q.value(0).toString()=="Alpha"&&!q.next());q.finish();
    const auto joinedSource=dao->member("CreateQueryDef",{VbaValue::string("JoinedProjection"),VbaValue::string("SELECT L.Label AS LeftLabel,R.Label AS RightLabel FROM TypedSource L LEFT JOIN ImportedStorage R ON L.ByteValue=R.ByteValue")}).object;
    run("SELECT Q.* INTO SavedJoinedCopy FROM JoinedProjection Q");
    assert(dao->member("RecordsAffected",{}).asNumber()==2);checkSaved("SavedJoinedCopy","LeftLabel",7);checkSaved("SavedJoinedCopy","RightLabel",5);
    assert(q.exec("SELECT LeftLabel,RightLabel FROM SavedJoinedCopy ORDER BY LeftLabel")&&q.next()&&q.value(0).toString()=="Alpha"&&q.value(1).toString()=="hello"&&q.next()&&q.value(0).toString()==QString::fromUtf8("Aβ")&&q.value(1).isNull()&&!q.next());q.finish();
    fresh->assign("SQL",VbaValue::string("SELECT R.* FROM ImportedStorage R"));
    run("SELECT Q.RenamedLabel AS CopyLabel INTO ChangedChainCopy FROM ChainLayer3 AS Q");
    checkSaved("ChangedChainCopy","CopyLabel",5);checkSaved("ChainCopy","CopyLabel",7);
    assert(q.exec("SELECT CopyLabel FROM ChangedChainCopy")&&q.next()&&q.value(0).toString()=="hello"&&!q.next());q.finish();
    // A changed leaf's stale registered view must not acquire an old
    // type witness through an otherwise unchanged outer QueryDef chain.
    assert(q.exec("SELECT definition FROM _la_objects WHERE kind='query' AND name='FreshWildcard'")&&q.next());
    auto changedLeaf=QJsonDocument::fromJson(q.value(0).toByteArray()).object();q.finish();changedLeaf.insert("sql","SELECT T.* FROM TypedSource AS T");
    assert(q.prepare("UPDATE _la_objects SET definition=? WHERE kind='query' AND name='FreshWildcard'"));
    q.addBindValue(QJsonDocument(changedLeaf).toJson(QJsonDocument::Compact));assert(q.exec());q.finish();
    fails([&]{(void)accessMakeTableSource(db,compileAccessQuery("SELECT Q.RenamedLabel AS CopyLabel INTO StaleChain FROM ChainLayer3 AS Q"));},3251);
    assert(!db.tables().contains("StaleChain"));
    run("SELECT Q.RenamedLabel AS CopyLabel INTO RefreshedChain FROM ChainLayer3 AS Q");
    assert(dao->member("RecordsAffected",{}).asNumber()==2);checkSaved("RefreshedChain","CopyLabel",7);
    assert(q.exec("SELECT CopyLabel FROM RefreshedChain ORDER BY CopyLabel")&&q.next()&&q.value(0).toString()=="Alpha"&&q.next()&&q.value(0).toString()==QString::fromUtf8("Aβ")&&!q.next());q.finish();

    // Native exact Currency REAL and canonical Date can be authored in
    // a made table without copying their source defaults or constraints.
    auto moneyDate=dao->member("CreateTableDef",{VbaValue::string("MoneyDateSource")}).object;
    for(const auto& [name,type]:std::vector<std::pair<QString,int>>{{"Label",10},{"Money",5},{"Stamp",8}}) {
        std::vector<VbaValue> args{VbaValue::string(name.toStdString()),VbaValue::integer(type)};
        if(type==10)args.push_back(VbaValue::longInteger(8));
        auto field=moneyDate->member("CreateField",args).object;
        if(type==5)field->assign("DefaultValue",VbaValue::string("1.2345"));
        if(type==8)field->assign("DefaultValue",VbaValue::string("=#2026-12-29#"));
        moneyDate->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    }
    dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(moneyDate)});
    run("INSERT INTO MoneyDateSource VALUES('source',1.2345,#2026-12-29 12:34:56#)");
    run("SELECT Label,Money,Stamp INTO MadeMoneyDate FROM MoneyDateSource");
    assert(nativeFieldHasExactCurrencyStorage(db,"MadeMoneyDate","Money")&&nativeFieldHasCanonicalDateStorage(db,"MadeMoneyDate","Stamp"));
    auto made=dao->member("TableDefs",{VbaValue::string("MadeMoneyDate")}).object;
    auto money=made->member("Fields",{VbaValue::string("Money")}).object;auto stamp=made->member("Fields",{VbaValue::string("Stamp")}).object;
    assert(money->member("Type",{}).asNumber()==5&&money->member("Size",{}).asNumber()==8&&money->member("DefaultValue",{}).asText().empty());
    assert(stamp->member("Type",{}).asNumber()==8&&stamp->member("Size",{}).asNumber()==8&&stamp->member("DefaultValue",{}).asText().empty());
    money->assign("DefaultValue",VbaValue::string("2.3456"));
    stamp=made->member("Fields",{VbaValue::string("Stamp")}).object;stamp->assign("DefaultValue",VbaValue::string("=#2027-01-03#"));
    run("INSERT INTO MadeMoneyDate DEFAULT VALUES");
    assert(q.exec("SELECT Label,Money,Stamp FROM MadeMoneyDate ORDER BY rowid")&&q.next()&&q.value(0).toString()=="source"&&currencyFromRealStorage(q.value(1).toDouble()).currencyUnits==12345&&q.value(2).toString()=="2026-12-29 12:34:56"&&q.next()&&q.value(0).isNull()&&currencyFromRealStorage(q.value(1).toDouble()).currencyUnits==23456&&q.value(2).toString()=="2027-01-03 00:00:00"&&!q.next());q.finish();
    assert(!q.exec("INSERT INTO MadeMoneyDate(Money) VALUES(1.23456)"));q.finish();
    assert(!q.exec("INSERT INTO MadeMoneyDate(Stamp) VALUES('2027-01-03')"));q.finish();
    assert(q.exec("SELECT Label,Money,Stamp FROM MoneyDateSource")&&q.next()&&q.value(0).toString()=="source"&&currencyFromRealStorage(q.value(1).toDouble()).currencyUnits==12345&&q.value(2).toString()=="2026-12-29 12:34:56"&&!q.next());q.finish();
    // Legacy/native imported signed tick storage cannot be promoted by
    // converting exact high integers through binary floating-point.
    assert(q.exec("CREATE TABLE TickSource(v CURRENCY_TICKS CHECK(v IS NULL OR typeof(v)='integer'))"));
    assert(q.exec("INSERT INTO TickSource VALUES(9223372036854775807)"));
    assert(q.prepare("INSERT INTO _la_table_schema VALUES('TickSource',?)"));
    q.addBindValue(QJsonDocument(QJsonArray{QJsonObject{{"name","v"},{"source_type","CURRENCY"},{"source_origin","MDBTOOLS_MYSQL"}}}).toJson(QJsonDocument::Compact));assert(q.exec());q.finish();
    run("SELECT v INTO TickCopy FROM TickSource");
    assert(q.exec("SELECT v,typeof(v) FROM TickCopy")&&q.next()&&q.value(0).toLongLong()==std::numeric_limits<qint64>::max()&&q.value(1).toString()=="integer");q.finish();
    assert(!nativeFieldHasExactCurrencyStorage(db,"TickCopy","v"));
    db.close();assert(db.open());installJetSqlFunctions(db);dao=makeDaoDatabase(db);check("TypedCopy",true);check("EmptyTyped",false);check("CopiedAgain",true);checkJoined("JoinedCopy");checkJoined("EmptyJoined");checkSaved("SavedSourceCopy","CopyLabel",7);checkSaved("EmptySavedCopy","EmptyLabel",7);checkSaved("ChangedSavedCopy","CopyLabel",5);checkSaved("RefreshedSavedCopy","CopyLabel",7);checkSaved("RepairedViewCopy","CopyLabel",5);checkSaved("FreshDirectCopy","LabelCopy",7);checkSaved("DetachedSavedCopy","EmptyLabel",5);checkSaved("ChainCopy","CopyLabel",7);checkSaved("ChangedChainCopy","CopyLabel",5);checkSaved("RefreshedChain","CopyLabel",7);checkSaved("SavedJoinedCopy","RightLabel",5);
    assert(localField("LocalLabel")->member("Size",{}).asNumber()==8&&localField("LocalLabel")->member("Required",{}).truthy()&&editable()->member("Indexes",{}).object->member("Count",{}).asNumber()==1);
    assert(sourceDigest()==original);
    db.close();
}

void testExactDecimalDataExchange() {
    using namespace linaccess;
    QTemporaryDir tmp;assert(tmp.isValid());
    const auto setup=[&](const QString& name){
        auto db=QSqlDatabase::addDatabase("QSQLITE",name);db.setDatabaseName(tmp.filePath(name+".linaccess"));assert(db.open());installJetSqlFunctions(db);
        // Synthetic physical source with the same exact check and shape
        // contract as imported Jet Numeric. The destination itself is
        // constructed through the real native SELECT INTO runtime.
        QSqlQuery sql(db);assert(sql.exec("CREATE TABLE Seed(Wide DECIMAL_EXACT CHECK (linaccess_jet_decimal_field_valid(\"Wide\",28,4)),Tiny DECIMAL_EXACT CHECK (linaccess_jet_decimal_field_valid(\"Tiny\",28,28)))"));
        assert(sql.exec("CREATE TABLE _la_table_schema(table_name TEXT PRIMARY KEY,definition BLOB NOT NULL)"));
        assert(sql.prepare("INSERT INTO _la_table_schema VALUES('Seed',?)"));
        sql.addBindValue(QJsonDocument(QJsonArray{
            QJsonObject{{"name","Wide"},{"source_type","DECIMAL"},{"source_precision",28},{"source_scale",4}},
            QJsonObject{{"name","Tiny"},{"source_type","DECIMAL"},{"source_precision",28},{"source_scale",28}}}).toJson(QJsonDocument::Compact));
        assert(sql.exec());sql.finish();
        auto dao=makeDaoDatabase(db);dao->member("Execute",{VbaValue::string("SELECT Wide,Tiny INTO DecimalRows FROM Seed")});
        const QMap<QString,QPair<int,int>> expected{{"wide",{28,4}},{"tiny",{28,28}}};
        assert(nativeTableDecimalTypes(db,"DecimalRows")==expected);
        return db;
    };
    auto source=setup("decimal-exchange-source"),target=setup("decimal-exchange-target"),targetXml=setup("decimal-exchange-xml"),target16=setup("decimal-exchange-xml16");
    const auto write=[](const QString& path,const QByteArray& data){QFile file(path);assert(file.open(QIODevice::WriteOnly|QIODevice::Truncate)&&file.write(data)==data.size());};
    const auto read=[](const QString& path){QFile file(path);assert(file.open(QIODevice::ReadOnly));return file.readAll();};
    const auto csv=[&](QSqlDatabase db,int mode,const QString& path,const char* name="DecimalRows"){return nativeTransferText(db,{VbaValue::integer(mode),VbaValue::string(""),VbaValue::string(name),VbaValue::string(path.toStdString()),VbaValue::logical(true)});};
    const auto output=[&](int type,const char* name,const QString& path,const char* format){return nativeOutputTo(source,{VbaValue::integer(type),VbaValue::string(name),VbaValue::string(format),VbaValue::string(path.toStdString())});};
    const auto xml=[&](int type,const char* name,const QString& path,int encoding=0){return nativeExportXml(source,{VbaValue::integer(type),VbaValue::string(name),VbaValue::string(path.toStdString()),VbaValue::missing(),VbaValue::missing(),VbaValue::missing(),VbaValue::integer(encoding)});};
    const auto append=[&](QSqlDatabase db,const QString& path){return nativeImportXml(db,{VbaValue::string(path.toStdString()),VbaValue::integer(2)});};
    const auto input=tmp.filePath("in.csv"),exported=tmp.filePath("out.csv"),html=tmp.filePath("out.html"),rtf=tmp.filePath("out.rtf"),xml8=tmp.filePath("out.xml"),xml16=tmp.filePath("out16.xml");
    const QByteArray high="999999999999999999999999.9999",tiny="0.0000000000000000000000000001",negative="-9007199254740993.0001";
    write(input,"Wide,Tiny\r\n"+high+","+tiny+"\r\n"+negative+",-"+tiny+"\r\n+000.00000,000.000000\r\n,\r\n");
    assert(csv(source,0,input)==4);
    assert(csv(source,2,exported)==4);
    const auto exportedBytes=read(exported);
    assert(exportedBytes.contains(high+","+tiny)&&exportedBytes.contains(negative+",-"+tiny)&&exportedBytes.contains("0,0\r\n")&&exportedBytes.endsWith(",\r\n"));
    assert(csv(target,0,exported)==4);
    assert(output(0,"DecimalRows",html,"HTML (*.html)")==4&&read(html).contains(high)&&read(html).contains("data-null=\"true\""));
    assert(output(0,"DecimalRows",rtf,"Rich Text Format (*.rtf)")==4&&read(rtf).contains(negative));
    assert(xml(0,"DecimalRows",xml8)==4&&xml(0,"DecimalRows",xml16,1)==4);
    assert(append(targetXml,xml8)==4&&append(target16,xml16)==4);
    for(auto db:{source,target,targetXml,target16}) {
        QSqlQuery q(db);assert(q.exec("SELECT Wide,Tiny FROM DecimalRows ORDER BY rowid"));
        assert(q.next()&&q.value(0).toByteArray().size()==24&&qtFieldText(q.value(0),"DECIMAL_EXACT").toUtf8()==high&&qtFieldText(q.value(1),"DECIMAL_EXACT").toUtf8()==tiny);
        assert(q.next()&&qtFieldText(q.value(0),"DECIMAL_EXACT").toUtf8()==negative&&qtFieldText(q.value(1),"DECIMAL_EXACT").toUtf8()=="-"+tiny);
        assert(q.next()&&qtFieldText(q.value(0),"DECIMAL_EXACT")=="0"&&qtFieldText(q.value(1),"DECIMAL_EXACT")=="0");
        assert(q.next()&&q.value(0).isNull()&&q.value(1).isNull()&&!q.next());q.finish();
    }
    auto dao=makeDaoDatabase(source);
    dao->member("CreateQueryDef",{VbaValue::string("ExactAliases"),VbaValue::string("SELECT Wide AS [Exact Wide],Tiny AS [Exact Tiny] FROM DecimalRows")});
    assert(csv(source,2,exported,"ExactAliases")==4&&read(exported).contains("\"Exact Wide\"")&&read(exported).contains(high));
    assert(output(1,"ExactAliases",html,"HTML (*.html)")==4&&read(html).contains(high));
    assert(output(1,"ExactAliases",rtf,"Rich Text Format (*.rtf)")==4&&read(rtf).contains(tiny));
    assert(xml(1,"ExactAliases",xml8)==4&&read(xml8).contains("<Exact_x0020_Wide>"+high+"</Exact_x0020_Wide>"));
    dao->member("CreateQueryDef",{VbaValue::string("ExactComputed"),VbaValue::string("SELECT CDec('9007199254740993.0001') AS exact_value")});
    assert(csv(source,2,exported,"ExactComputed")==1&&read(exported).contains("9007199254740993.0001"));

    const auto refuse=[&](const auto& operation){bool failed=false;try{(void)operation();}catch(const VbaRuntimeError&){failed=true;}assert(failed);};
    const auto count=[&](QSqlDatabase db){QSqlQuery q(db);assert(q.exec("SELECT count(*) FROM DecimalRows")&&q.next());return q.value(0).toInt();};
    for(const auto& bad:QList<QByteArray>{"1.00001","1000000000000000000000000","1e-4","0.00000000000000000000000000001","not numeric"}){
        write(input,"Wide,Tiny\r\n1,0\r\n"+bad+",0\r\n");
        refuse([&]{return csv(target,0,input);});assert(count(target)==4);
        write(xml8,"<dataroot><DecimalRows><Wide>1</Wide></DecimalRows><DecimalRows><Wide>"+bad+"</Wide></DecimalRows></dataroot>");
        refuse([&]{return append(targetXml,xml8);});assert(count(targetXml)==4);
    }
    QSqlQuery src(source),dst(target);assert(dst.exec("PRAGMA ignore_check_constraints=ON"));
    write(input,"Wide,Tiny\r\n1,0\r\n");refuse([&]{return csv(target,0,input);});assert(dst.exec("PRAGMA ignore_check_constraints=OFF"));assert(count(target)==4);
    assert(dst.exec("CREATE TEMP TABLE DecimalRows(Wide DECIMAL_EXACT,Tiny DECIMAL_EXACT)"));
    refuse([&]{return csv(target,0,input);});assert(dst.exec("DROP TABLE temp.DecimalRows"));
    const auto old=read(html);assert(src.exec("PRAGMA ignore_check_constraints=ON"));assert(src.exec("INSERT INTO DecimalRows(Wide) VALUES(X'00')"));assert(src.exec("PRAGMA ignore_check_constraints=OFF"));src.finish();
    refuse([&]{return output(0,"DecimalRows",html,"HTML (*.html)");});assert(read(html)==old);
    assert(src.exec("CREATE TABLE BinaryRows(payload BLOB)"));assert(src.exec("INSERT INTO BinaryRows VALUES(X'80FF00')"));src.finish();
    refuse([&]{return output(0,"BinaryRows",html,"HTML (*.html)");});assert(read(html)==old);
    source.close();target.close();targetXml.close();target16.close();
}
void testNativeXmlAppend() {
    using namespace linaccess;
    QTemporaryDir tmp;assert(tmp.isValid());
    const auto setup=[&](const QString& name){
        auto db=QSqlDatabase::addDatabase("QSQLITE",name);db.setDatabaseName(tmp.filePath(name+".linaccess"));assert(db.open());
        auto dao=makeDaoDatabase(db);auto table=dao->member("CreateTableDef",{VbaValue::string("XML Rows")}).object;
        for(const auto& [name,type]:std::vector<std::pair<const char*,int>>{{"ID",4},{"A B",10},{"A_x0020_B",10},{"Label",10},{"WhenAt",8},{"Active",1}}){
            auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(type),VbaValue::integer(type==10?100:0)}).object;
            if(type==10){field->assign("AllowZeroLength",VbaValue::logical(true));if(QString(name)=="Label")field->assign("DefaultValue",VbaValue::string("\"fallback\""));}
            if(QString(name)=="ID")field->assign("Required",VbaValue::logical(true));
            table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
        }
        auto key=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;key->assign("Primary",VbaValue::logical(true));key->member("Fields",{}).object->member("Append",{key->member("CreateField",{VbaValue::string("ID")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(key)});
        dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
        // An explicitly typed native physical tick field, independent of REAL Currency.
        QSqlQuery sql(db);assert(sql.exec("ALTER TABLE [XML Rows] ADD COLUMN Amount CURRENCY_TICKS"));sql.finish();
        return db;
    };
    auto source=setup("xml-source"),target=setup("xml-target"),target16=setup("xml-target16");
    QSqlQuery input(source);assert(input.prepare("INSERT INTO [XML Rows] VALUES(1,?,?,NULL,'2026-12-28 12:34:56',-1,9007199254740993)"));
    input.addBindValue(QString::fromUtf8("é € 😀\r\n& <x>"));input.addBindValue(QStringLiteral(""));assert(input.exec());input.finish();
    assert(input.exec("INSERT INTO [XML Rows] VALUES(2,'','literal','',NULL,0,-1)"));input.finish();
    const auto xml8=tmp.filePath("rows8.xml"),xml16=tmp.filePath("rows16.xml"),bad=tmp.filePath("bad.xml");
    const auto exportXml=[&](const QString& path,int encoding){return nativeExportXml(source,{VbaValue::integer(0),VbaValue::string("XML Rows"),VbaValue::string(path.toStdString()),VbaValue::missing(),VbaValue::missing(),VbaValue::missing(),VbaValue::integer(encoding)});};
    const auto append=[&](QSqlDatabase db,const QString& path){return nativeImportXml(db,{VbaValue::string(path.toStdString()),VbaValue::integer(2)});};
    assert(exportXml(xml8,0)==2&&exportXml(xml16,1)==2);
    assert(append(target,xml8)==2&&append(target16,xml16)==2);
    for(auto db:{target,target16}){
        QSqlQuery sql(db);assert(sql.exec("SELECT * FROM [XML Rows] ORDER BY ID")&&sql.next());
        assert(sql.value(0).toInt()==1&&sql.value(1).toString()==QString::fromUtf8("é € 😀\r\n& <x>")&&!sql.value(2).isNull()&&sql.value(2).toString().isEmpty()&&sql.value(3).isNull()&&sql.value(4).toString()=="2026-12-28 12:34:56"&&sql.value(5).toInt()==-1&&sql.value(6).toLongLong()==9007199254740993LL);
        assert(sql.next()&&sql.value(0).toInt()==2&&!sql.value(1).isNull()&&sql.value(1).toString().isEmpty()&&sql.value(2).toString()=="literal"&&!sql.value(3).isNull()&&sql.value(3).toString().isEmpty()&&sql.value(4).isNull()&&sql.value(6).toLongLong()==-1&&!sql.next());sql.finish();
    }
    const auto write=[&](const QByteArray& data){QFile file(bad);assert(file.open(QIODevice::WriteOnly|QIODevice::Truncate)&&file.write(data)==data.size());};
    const auto unchanged=[&]{QSqlQuery q(target);assert(q.exec("SELECT count(*),sum(ID) FROM [XML Rows]")&&q.next()&&q.value(0).toInt()==2&&q.value(1).toInt()==3);};
    const auto refuse=[&](const auto& operation){bool failed=false;try{(void)operation();}catch(const VbaRuntimeError&){failed=true;}assert(failed);unchanged();};
    refuse([&]{return nativeImportXml(target,{VbaValue::string(xml8.toStdString())});});
    refuse([&]{return nativeImportXml(target,{VbaValue::string(xml8.toStdString()),VbaValue::integer(1)});});
    refuse([&]{return append(target,xml8);}); // duplicate original primary key
    write("<dataroot><XML_x0020_Rows><ID>3</ID></XML_x0020_Rows></dataroot>");
    refuse([&]{return nativeImportXml(target,{VbaValue::string(bad.toStdString()),VbaValue::integer(2)},"OtherTable");});
    for(const auto& contents:QList<QByteArray>{
        "<dataroot><XML_x0020_Rows><ID>3</ID></XML_x0020_Rows><XML_x0020_Rows><ID>1</ID></XML_x0020_Rows></dataroot>",
        "<dataroot><XML_x0020_Rows><Label>missing key</Label></XML_x0020_Rows></dataroot>",
        "<dataroot><XML_x0020_Rows><ID>3</ID><ID>4</ID></XML_x0020_Rows></dataroot>",
        "<dataroot><XML_x0020_Rows><ID>3</ID><Unknown>x</Unknown></XML_x0020_Rows></dataroot>",
        "<dataroot><XML_x0020_Rows><ID>3</ID><Amount>1.00001</Amount></XML_x0020_Rows></dataroot>",
        "<dataroot><XML_x0020_Rows><ID>3</ID><Label><Nested/></Label></XML_x0020_Rows></dataroot>",
        "<dataroot><XML_x0020_Rows><ID>3</ID></XML_x0020_Rows><Other><ID>4</ID></Other></dataroot>",
        "<?xml version=\"1.0\"?><!DOCTYPE dataroot [<!ENTITY x SYSTEM \"file:///nonexistent\">]><dataroot><XML_x0020_Rows><ID>3</ID><Label>&x;</Label></XML_x0020_Rows></dataroot>",
        "<dataroot xmlns:x=\"urn:test\"><XML_x0020_Rows><ID>3</ID></XML_x0020_Rows></dataroot>",
        "<dataroot><XML_x0020_Rows><ID>3</ID></XML_x0020_Rows></dataroot>extra"
    }){write(contents);refuse([&]{return append(target,bad);});}
    auto dao=makeDaoDatabase(target);auto generated=dao->member("CreateTableDef",{VbaValue::string("GeneratedRows")}).object;auto id=generated->member("CreateField",{VbaValue::string("ID"),VbaValue::integer(4)}).object;id->assign("Attributes",VbaValue::longInteger(16));generated->member("Fields",{}).object->member("Append",{VbaValue::reference(id)});dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(generated)});
    write("<dataroot><GeneratedRows><ID>5</ID></GeneratedRows></dataroot>");refuse([&]{return append(target,bad);});
    QSqlQuery gen(target);assert(gen.exec("SELECT count(*) FROM GeneratedRows")&&gen.next()&&gen.value(0).toInt()==0);gen.finish();
    source.close();target.close();target16.close();
}
void testNativeHtmlExport() {
    using namespace linaccess;
    QTemporaryDir tmp;assert(tmp.isValid());if(qEnvironmentVariableIsSet("LINACCESS_KEEP_OUTPUT_PROBE"))tmp.setAutoRemove(false);auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-html");db.setDatabaseName(tmp.filePath("html-project.linaccess"));assert(db.open());
    auto dao=makeDaoDatabase(db);QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE HtmlRows(id INTEGER PRIMARY KEY,Label TEXT,Amount CURRENCY_TICKS,Active BOOLEAN,WhenAt DATETIME)"));
    assert(sql.prepare("INSERT INTO HtmlRows VALUES(1,?,9007199254740993,-1,'2026-12-28 12:34:56')"));sql.addBindValue(QString::fromUtf8("<script>x</script> & \"é €\""));assert(sql.exec());
    assert(sql.exec("INSERT INTO HtmlRows VALUES(2,'',-1,0,'2026-01-02'),(3,NULL,0,NULL,NULL)"));sql.finish();
    (void)dao->member("CreateQueryDef",{VbaValue::string("HtmlQuery"),VbaValue::string("SELECT Label AS [Name & value], Amount AS [Cost] FROM HtmlRows WHERE id<=2 ORDER BY id")});
    (void)dao->member("CreateQueryDef",{VbaValue::string("HtmlAction"),VbaValue::string("UPDATE HtmlRows SET Label='bad'")});
    (void)dao->member("CreateQueryDef",{VbaValue::string("HtmlParam"),VbaValue::string("PARAMETERS p Long; SELECT id FROM HtmlRows WHERE id=p")});
    const auto tableFile=tmp.filePath("table.html"),queryFile=tmp.filePath("query.htm"),legacy=tmp.filePath("legacy.html"),sentinel=tmp.filePath("unchanged.html"),rtfFile=tmp.filePath("table.rtf"),rtfQuery=tmp.filePath("query.rtf");
    const auto read=[](const QString& name){QFile file(name);assert(file.open(QIODevice::ReadOnly));return file.readAll();};
    const auto write=[](const QString& name,const QByteArray& bytes){QFile file(name);assert(file.open(QIODevice::WriteOnly|QIODevice::Truncate)&&file.write(bytes)==bytes.size());};
    const auto output=[&](int type,const char* name,const QString& path,const char* format="HTML (*.html)",bool autoStart=false){return nativeOutputTo(db,{VbaValue::integer(type),VbaValue::string(name),VbaValue::string(format),VbaValue::string(path.toStdString()),VbaValue::logical(autoStart)});};
    const auto text=[&](const QString& path,int codePage,bool header){return nativeTransferText(db,{VbaValue::integer(8),VbaValue::string(""),VbaValue::string("HtmlRows"),VbaValue::string(path.toStdString()),VbaValue::logical(header),VbaValue::missing(),VbaValue::longInteger(codePage)});};
    assert(output(0,"HtmlRows",tableFile)==3);
    const auto html=read(tableFile);
    assert(html.contains("<meta charset=\"utf-8\">")&&html.contains("<th>Label</th>")&&html.contains("&lt;script&gt;x&lt;/script&gt; &amp; &quot;é €&quot;")&&!html.contains("<script>"));
    assert(html.contains("900719925474.0993")&&html.contains("-0.0001")&&html.contains("2026-12-28 12:34:56")&&html.contains("<td></td>")&&html.contains("<td data-null=\"true\"></td>"));
    assert(output(1,"HtmlQuery",queryFile,"HTML (*.htm; *.html)")==2);
    const auto query=read(queryFile);assert(query.contains("<th>Name &amp; value</th>")&&query.contains("<th>Cost</th>")&&!query.contains("<th>id</th>")&&query.contains("900719925474.0993"));
    assert(text(legacy,1252,false)==3);const auto old=read(legacy);assert(old.contains("windows-1252")&&old.contains(char(0x80))&&!old.contains("<th>"));
    write(sentinel,"unchanged");
    const auto error=[&](int expected,const std::function<void()>& operation){int actual=0;try{operation();}catch(const VbaRuntimeError& failure){actual=failure.number;}assert(actual==expected&&read(sentinel)=="unchanged");};
    error(3265,[&]{(void)output(1,"HtmlRows",sentinel);});error(3265,[&]{(void)output(0,"HtmlQuery",sentinel);});
    error(3251,[&]{(void)output(1,"HtmlAction",sentinel);});error(3251,[&]{(void)output(1,"HtmlParam",sentinel);});
    error(75,[&]{(void)output(0,"HtmlRows",sentinel,"Rich Text Format (*.rtf)");});
    error(3251,[&]{(void)output(0,"HtmlRows",sentinel,"Microsoft Excel (*.xls)");});
    error(3251,[&]{(void)output(0,"HtmlRows",sentinel,"HTML (*.html)",true);});
    error(3251,[&]{(void)nativeOutputTo(db,{VbaValue::integer(0),VbaValue::string("HtmlRows"),VbaValue::string("HTML (*.html)"),VbaValue::string(sentinel.toStdString()),VbaValue::logical(false),VbaValue::string("template.html")});});
    error(3251,[&]{(void)nativeOutputTo(db,{VbaValue::integer(0),VbaValue::string("HtmlRows"),VbaValue::string("HTML (*.html)"),VbaValue::string(sentinel.toStdString()),VbaValue::logical(false),VbaValue::missing(),VbaValue::integer(1)});});
    const auto wrongSuffix=tmp.filePath("wrong.csv");write(wrongSuffix,"protected");error(75,[&]{(void)output(0,"HtmlRows",wrongSuffix);});assert(read(wrongSuffix)=="protected");
    const auto symlink=tmp.filePath("database-link.html");assert(QFile::link(db.databaseName(),symlink));error(75,[&]{(void)output(0,"HtmlRows",symlink);});
    assert(sql.exec("SELECT count(*),sum(CASE WHEN Label='bad' THEN 1 ELSE 0 END) FROM HtmlRows")&&sql.next()&&sql.value(0).toInt()==3&&sql.value(1).toInt()==0);sql.finish();
    assert(sql.prepare("INSERT INTO HtmlRows(id,Label) VALUES(4,?)"));sql.addBindValue(QString::fromUtf8("emoji 😀"));assert(sql.exec());sql.finish();
    int failure=0;try{(void)text(legacy,1252,true);}catch(const VbaRuntimeError& e){failure=e.number;}assert(failure==3251&&read(legacy)==old);
    assert(output(0,"HtmlRows",tableFile)==4&&read(tableFile).contains("emoji 😀"));
    assert(sql.prepare("INSERT INTO HtmlRows(id,Label) VALUES(5,?)"));sql.addBindValue(QString::fromUtf8("{tag}\\ line\r\nnext\t😀"));assert(sql.exec());sql.finish();
    assert(output(0,"HtmlRows",rtfFile,"Rich Text Format (*.rtf)")==5);
    const auto rtf=read(rtfFile);
    assert(rtf.startsWith("{\\rtf1\\ansi")&&rtf.contains("\\trhdr")&&rtf.contains("900719925474.0993")&&rtf.contains("2026-12-28 12:34:56"));
    assert(rtf.contains(R"RTF(\{tag\}\\ line\line next\tab \u-10179?\u-8704?)RTF")&&rtf.contains("\\u233?")&&rtf.contains("\\u8364?"));
    assert(output(1,"HtmlQuery",rtfQuery,"Rich Text Format (*.rtf)")==2);
    const auto queryRtf=read(rtfQuery);assert(queryRtf.contains("Name & value")&&queryRtf.contains("900719925474.0993")&&!queryRtf.contains("emoji"));
    const auto xmlFile=tmp.filePath("table.xml"),xmlQuery=tmp.filePath("query.xml"),xml16=tmp.filePath("utf16.xml"),xmlSentinel=tmp.filePath("unchanged.xml");
    const auto exportXml=[&](int type,const char* name,const QString& path,int encoding=0){
        return nativeExportXml(db,{VbaValue::integer(type),VbaValue::string(name),VbaValue::string(path.toStdString()),VbaValue::missing(),VbaValue::missing(),VbaValue::missing(),VbaValue::integer(encoding)});
    };
    assert(exportXml(0,"htmlrows",xmlFile)==5&&exportXml(0,"HtmlRows",xml16,1)==5);
    const auto parseXml=[&](const QString& path,const QString& rowName){
        QXmlStreamReader parser(read(path));QList<QMap<QString,QString>> rows;
        assert(parser.readNextStartElement()&&parser.name()==u"dataroot");
        while(parser.readNextStartElement()){
            assert(parser.name()==rowName);QMap<QString,QString> row;
            while(parser.readNextStartElement()){const auto name=parser.name().toString();assert(!row.contains(name));row.insert(name,parser.readElementText());}
            rows.append(row);
        }
        while(!parser.atEnd())parser.readNext();
        assert(!parser.hasError());return rows;
    };
    const auto xmlRows=parseXml(xmlFile,"HtmlRows");
    assert(xmlRows.size()==5&&xmlRows==parseXml(xml16,"HtmlRows")&&read(xml16).startsWith(QByteArray::fromHex("fffe")));
    assert(xmlRows[0]["Label"]==QString::fromUtf8("<script>x</script> & \"é €\"")&&xmlRows[0]["Amount"]=="900719925474.0993"&&xmlRows[0]["Active"]=="1"&&xmlRows[0]["WhenAt"]=="2026-12-28T12:34:56");
    assert(xmlRows[1].contains("Label")&&xmlRows[1]["Label"].isEmpty()&&xmlRows[1]["Active"]=="0"&&!xmlRows[2].contains("Label")&&!xmlRows[2].contains("Active"));
    assert(xmlRows[4]["Label"]==QString::fromUtf8("{tag}\\ line\r\nnext\t😀"));
    assert(exportXml(1,"htmlquery",xmlQuery)==2);
    const auto queryXml=parseXml(xmlQuery,"HtmlQuery");assert(queryXml.size()==2&&queryXml[0]["Name_x0020__x0026__x0020_value"]==xmlRows[0]["Label"]&&queryXml[0]["Cost"]==xmlRows[0]["Amount"]&&!queryXml[0].contains("id"));
    (void)dao->member("CreateQueryDef",{VbaValue::string("EscapeNames"),VbaValue::string("SELECT id AS [A B], id AS [A_x0020_B] FROM HtmlRows WHERE id=1")});
    assert(exportXml(1,"EscapeNames",xmlQuery)==1);const auto escapedNames=parseXml(xmlQuery,"EscapeNames");assert(escapedNames[0].size()==2&&escapedNames[0]["A_x0020_B"]=="1"&&escapedNames[0]["A_x005f_x0020_B"]=="1");
    write(xmlSentinel,"unchanged");
    const auto xmlError=[&](int expected,const std::function<void()>& operation){int actual=0;try{operation();}catch(const VbaRuntimeError& failure){actual=failure.number;}assert(actual==expected&&read(xmlSentinel)=="unchanged");};
    xmlError(3265,[&]{(void)exportXml(1,"HtmlRows",xmlSentinel);});
    xmlError(3251,[&]{(void)exportXml(1,"HtmlAction",xmlSentinel);});
    xmlError(3251,[&]{(void)exportXml(1,"HtmlParam",xmlSentinel);});
    xmlError(3251,[&]{(void)nativeExportXml(db,{VbaValue::integer(0),VbaValue::string("HtmlRows"),VbaValue::string(xmlSentinel.toStdString()),VbaValue::string("schema.xsd")});});
    xmlError(3251,[&]{(void)exportXml(0,"HtmlRows",xmlSentinel,2);});
    xmlError(75,[&]{(void)exportXml(0,"HtmlRows","relative.xml");});
    const auto xmlBefore=read(xmlFile);
    const auto priorRtf=read(rtfFile);assert(sql.prepare("INSERT INTO HtmlRows(id,Label) VALUES(6,?)"));sql.addBindValue(QString(QChar(1)));assert(sql.exec());sql.finish();
    int rtfFailure=0;try{(void)output(0,"HtmlRows",rtfFile,"Rich Text Format (*.rtf)");}catch(const VbaRuntimeError& error){rtfFailure=error.number;}assert(rtfFailure==3251&&read(rtfFile)==priorRtf);
    int xmlFailure=0;try{(void)exportXml(0,"HtmlRows",xmlFile);}catch(const VbaRuntimeError& error){xmlFailure=error.number;}assert(xmlFailure==3251&&read(xmlFile)==xmlBefore);
    dao.reset();db.close();
}
void testNativePercentPosition() {
    using linaccess::VbaValue;auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-percent-position");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);assert(sql.exec("CREATE TABLE ProgressRows(id INTEGER PRIMARY KEY,note TEXT)"));assert(sql.exec("INSERT INTO ProgressRows VALUES(1,'one'),(2,'two'),(3,'three'),(4,'four'),(5,'five')"));sql.finish();auto dao=linaccess::makeDaoDatabase(db);
    const auto error=[](const std::function<void()>& operation,int expected){int number=0;try{operation();}catch(const linaccess::VbaRuntimeError& failure){number=failure.number;}assert(number==expected);};
    for(int type:{1,2,4}){auto rows=dao->member("OpenRecordset",{VbaValue::string("ProgressRows"),VbaValue::integer(type)}).object;rows->member("MoveFirst",{});auto percent=rows->member("PercentPosition",{});assert(percent.kind==VbaValue::Kind::Number && percent.numericType==VbaValue::NumericType::Single && percent.asNumber()==0);rows->member("MoveNext",{});assert(rows->member("PercentPosition",{}).asNumber()==20);rows->assign("PercentPosition",VbaValue::single(77));assert(rows->item("id").asNumber()==5 && rows->member("PercentPosition",{}).asNumber()==80);const auto bookmark=rows->member("Bookmark",{});rows->assign("PercentPosition",VbaValue::integer(0));assert(rows->item("id").asNumber()==1);if(type==2){rows->member("Edit",{});rows->assign("note",VbaValue::string("discard progress draft"));rows->assign("PercentPosition",VbaValue::integer(50));assert(rows->member("EditMode",{}).asNumber()==0 && sql.exec("SELECT note FROM ProgressRows WHERE id=1") && sql.next() && sql.value(0).toString()=="one");sql.finish();}rows->assign("PercentPosition",VbaValue::integer(100));assert(rows->item("id").asNumber()==5);auto clone=rows->member("Clone",{}).object;clone->assign("PercentPosition",VbaValue::integer(0));assert(clone->item("id").asNumber()==1 && rows->item("id").asNumber()==5);clone->member("Close",{});error([&]{rows->assign("PercentPosition",VbaValue::integer(101));},5);error([&]{rows->assign("PercentPosition",VbaValue{});},94);assert(rows->item("id").asNumber()==5);rows->member("MoveNext",{});error([&]{(void)rows->member("PercentPosition",{});},3021);rows->assign("Bookmark",bookmark);assert(rows->member("PercentPosition",{}).asNumber()==80);rows->member("Close",{});}
    auto empty=dao->member("OpenRecordset",{VbaValue::string("SELECT * FROM ProgressRows WHERE False"),VbaValue::integer(4)}).object;error([&]{(void)empty->member("PercentPosition",{});},3021);error([&]{empty->assign("PercentPosition",VbaValue::integer(50));},3021);empty->member("Close",{});
    Host host(db);const auto result=linaccess::executeVbaProcedure("Sub Progress()\nDim rs As DAO.Recordset\nSet rs=CurrentDb.OpenRecordset(\"ProgressRows\",dbOpenDynaset)\nrs.PercentPosition=77\nIf rs!id<>5 Or rs.PercentPosition<>80 Then Err.Raise 5\nrs.Close\nEnd Sub","Progress",host);assert(result.status==linaccess::VbaExecutionStatus::Completed);
}

void testNativeTextIndexSeek() {
    using linaccess::VbaValue;auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-text-index-seek");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);auto database=linaccess::makeDaoDatabase(db);auto table=database->member("CreateTableDef",{VbaValue::string("SeekTextRows")}).object;
    for(const auto* name:{"ID","Label","Rank"}){const bool isText=QString(name)=="Label";auto f=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(isText?10:4),VbaValue::integer(isText?12:0)}).object;f->assign("Required",VbaValue::logical(true));if(isText)f->assign("AllowZeroLength",VbaValue::logical(true));table->member("Fields",{}).object->member("Append",{VbaValue::reference(f)});}
    auto index=table->member("CreateIndex",{VbaValue::string("ByLabelRank")}).object;for(const auto* field:{"Label","Rank"})index->member("Fields",{}).object->member("Append",{index->member("CreateField",{VbaValue::string(field)})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});
    auto descending=table->member("CreateIndex",{VbaValue::string("DescLabel")}).object;auto descField=descending->member("CreateField",{VbaValue::string("Label")}).object;descField->assign("Attributes",VbaValue::integer(1));descending->member("Fields",{}).object->member("Append",{VbaValue::reference(descField)});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(descending)});database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    const QStringList labels{QStringLiteral(""),"A'quote","a'quote","a'quote",QString(QChar(0xe000)),QString::fromUcs4(U"\U00010000")};for(int i=0;i<labels.size();++i){sql.prepare("INSERT INTO SeekTextRows VALUES(?,?,?)");sql.addBindValue(i+1);sql.addBindValue(labels[i]);sql.addBindValue(i==3?2:1);assert(sql.exec());sql.finish();}
    auto rows=database->member("OpenRecordset",{VbaValue::string("SeekTextRows")}).object;rows->assign("Index",VbaValue::string("ByLabelRank"));const auto seek=[&](const char* comparison,int label,int rank,int expected){rows->member("Seek",{VbaValue::string(comparison),VbaValue::string(labels[label].toStdString()),VbaValue::integer(rank)});assert(!rows->member("NoMatch",{}).truthy() && rows->item("ID").asNumber()==expected);};seek("=",0,1,1);seek("=",2,2,4);seek(">",1,1,3);seek(">",4,1,6);seek("<",5,1,5);
    rows->member("Seek",{VbaValue::string(">="),VbaValue::string("a'quote")});assert(rows->item("ID").asNumber()==3);const auto bookmark=rows->member("Bookmark",{});rows->member("Seek",{VbaValue::string("="),VbaValue::string("A'QUOTE"),VbaValue::integer(1)});assert(rows->member("NoMatch",{}).truthy());rows->assign("Bookmark",bookmark);assert(rows->item("ID").asNumber()==3);int error=0;try{rows->member("Seek",{VbaValue::string("="),VbaValue::integer(2),VbaValue::integer(1)});}catch(const linaccess::VbaRuntimeError& e){error=e.number;}assert(error==13 && rows->item("ID").asNumber()==3);
    rows->assign("Index",VbaValue::string("DescLabel"));rows->member("MoveFirst",{});assert(rows->item("ID").asNumber()==6);rows->member("Seek",{VbaValue::string("="),VbaValue::string(labels[1].toStdString())});assert(rows->item("ID").asNumber()==2);rows->member("Close",{});
    auto indexes=table->member("Indexes",{}).object;auto tuple=indexes->member("Item",{VbaValue::string("ByLabelRank")}).object;auto labelIndex=indexes->member("Item",{VbaValue::string("DescLabel")}).object;auto count=tuple->member("Properties",{VbaValue::string("DistinctCount")}).object;assert(tuple->member("DistinctCount",{}).asNumber()==6 && labelIndex->member("DistinctCount",{}).asNumber()==5 && count->member("Type",{}).asNumber()==4 && count->member("Value",{}).asNumber()==6);
    assert(sql.exec("INSERT INTO SeekTextRows VALUES(7,'a''quote',2)"));sql.finish();assert(count->member("Value",{}).asNumber()==6 && labelIndex->member("DistinctCount",{}).asNumber()==5);assert(sql.exec("UPDATE SeekTextRows SET Rank=3 WHERE ID=7"));sql.finish();assert(count->member("Value",{}).asNumber()==7 && labelIndex->member("DistinctCount",{}).asNumber()==5);assert(sql.exec("DELETE FROM SeekTextRows WHERE ID=7"));sql.finish();assert(count->member("Value",{}).asNumber()==6);int readonly=0;try{count->assign("Value",VbaValue::longInteger(100));}catch(const linaccess::VbaRuntimeError& e){readonly=e.number;}assert(readonly==383);
}

void testNativeTableIndexSeek() {
    using linaccess::VbaValue;auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-index-seek");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);auto database=linaccess::makeDaoDatabase(db);auto table=database->member("CreateTableDef",{VbaValue::string("SeekRows")}).object;
    for(const auto* name:{"ID","A","B","N","Label"}) {const bool label=QString(name)=="Label";auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(label ? 10 : 4),VbaValue::longInteger(label ? 8 : 0)}).object;field->assign("Required",VbaValue::logical(QString(name)!="N"));table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});}const auto addIndex=[&](const char* name,QStringList fields,bool primary=false,bool descending=false) {auto index=table->member("CreateIndex",{VbaValue::string(name)}).object;if(primary) index->assign("Primary",VbaValue::logical(true));for(const auto& fieldName:fields) {auto field=index->member("CreateField",{VbaValue::string(fieldName.toStdString())}).object;if(descending) field->assign("Attributes",VbaValue::longInteger(1));index->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});}table->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});};addIndex("PrimaryKey",{"ID"},true);addIndex("ByA",{"A"});addIndex("ByAB",{"A","B"});addIndex("DescA",{"A"},false,true);addIndex("Nullable",{"N"});addIndex("TextKey",{"Label"});database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    for(const auto* values:{"30,3,2,NULL,'c'","10,1,2,NULL,'a'","20,3,1,NULL,'b'","40,5,0,NULL,'d'"}) database->member("Execute",{VbaValue::string((QString("INSERT INTO SeekRows VALUES(")+values+")").toStdString())});
    const auto error=[](const std::function<void()>& operation,int expected) {int number=0;try {operation();}catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;}assert(number==expected);};auto rows=database->member("OpenRecordset",{VbaValue::string("SeekRows")}).object;assert(rows->member("Type",{}).asNumber()==1 && rows->member("Index",{}).asText().empty());error([&] {rows->member("Seek",{VbaValue::string("="),VbaValue::integer(3)});},3251);rows->assign("Index",VbaValue::string("bya"));assert(rows->member("Index",{}).asText()=="ByA");rows->member("MoveFirst",{});assert(rows->item("ID").asNumber()==10);rows->member("MoveLast",{});assert(rows->item("ID").asNumber()==40);
    const auto seek=[&](const char* comparison,int value,int id) {rows->member("Seek",{VbaValue::string(comparison),VbaValue::longInteger(value)});assert(!rows->member("NoMatch",{}).truthy() && rows->item("ID").asNumber()==id);};seek("=",3,30);seek(">=",2,30);seek(">",3,40);seek("<",3,10);seek("<=",3,20);const auto bookmark=rows->member("Bookmark",{});rows->member("Seek",{VbaValue::string("="),VbaValue::integer(99)});assert(rows->member("NoMatch",{}).truthy());error([&] {(void)rows->item("ID");},3021);rows->assign("Bookmark",bookmark);assert(rows->item("ID").asNumber()==20 && !rows->member("NoMatch",{}).truthy());error([&] {rows->member("Seek",{VbaValue::string("="),VbaValue::string("3")});},13);
    rows->assign("Index",VbaValue::string("ByAB"));rows->member("Seek",{VbaValue::string("="),VbaValue::integer(3),VbaValue::integer(1)});assert(rows->item("ID").asNumber()==20);const auto compositeBookmark=rows->member("Bookmark",{});rows->member("Seek",{VbaValue::string("="),VbaValue::integer(3)});assert(rows->member("NoMatch",{}).truthy());rows->assign("Bookmark",compositeBookmark);rows->member("Seek",{VbaValue::string(">="),VbaValue::integer(3)});assert(rows->item("ID").asNumber()==20);rows->member("Seek",{VbaValue::string("<="),VbaValue::integer(3)});assert(rows->item("ID").asNumber()==10);rows->member("Seek",{VbaValue::string(">="),VbaValue::integer(3),VbaValue::missing()});assert(rows->item("ID").asNumber()==20);error([&] {rows->member("Seek",{VbaValue::string("="),VbaValue::integer(3),VbaValue{}});},3251);auto clone=rows->member("Clone",{}).object;assert(clone->member("Index",{}).asText()=="ByAB");clone->member("MoveFirst",{});assert(clone->item("ID").asNumber()==10 && rows->item("ID").asNumber()==20);error([&] {rows->assign("Index",VbaValue::string("ByA"));},3251);clone->member("Close",{});rows->assign("Index",VbaValue::string("DescA"));rows->member("MoveFirst",{});assert(rows->item("ID").asNumber()==40);seek("=",3,30);error([&] {rows->member("Seek",{VbaValue::string(">"),VbaValue::integer(1)});},3251);rows->assign("Index",VbaValue::string("Nullable"));rows->member("Seek",{VbaValue::string("="),VbaValue{}});assert(!rows->member("NoMatch",{}).truthy()&&rows->item("N").kind==VbaValue::Kind::Null);rows->member("Seek",{VbaValue::string(">"),VbaValue{}});assert(rows->member("NoMatch",{}).truthy());rows->assign("Index",VbaValue::string("TextKey"));rows->member("Seek",{VbaValue::string("="),VbaValue::string("b")});assert(rows->item("ID").asNumber()==20);rows->member("Seek",{VbaValue::string(">="),VbaValue::string("bb")});assert(rows->item("ID").asNumber()==30);rows->member("Seek",{VbaValue::string("<"),VbaValue::string("b")});assert(rows->item("ID").asNumber()==10);rows->member("Seek",{VbaValue::string("="),VbaValue::string("B")});assert(rows->member("NoMatch",{}).truthy());error([&] {rows->assign("Index",VbaValue::string("Missing"));},3265);assert(rows->member("Index",{}).asText()=="TextKey");rows->member("Close",{});
    auto tableRows=table->member("OpenRecordset",{}).object;assert(tableRows->member("Type",{}).asNumber()==1);tableRows->member("Close",{});auto dynaset=database->member("OpenRecordset",{VbaValue::string("SeekRows"),VbaValue::integer(2)}).object;error([&] {dynaset->assign("Index",VbaValue::string("ByA"));},3251);dynaset->member("Close",{});error([&] {(void)database->member("OpenRecordset",{VbaValue::string("SELECT * FROM SeekRows"),VbaValue::integer(1)});},3251);
    Host host(db);const auto result=linaccess::executeVbaProcedure("Sub Run()\nDim rs As DAO.Recordset\nSet rs=CurrentDb.OpenRecordset(\"SeekRows\",dbOpenTable)\nrs.Index=\"ByAB\"\nrs.Seek Key2:=1,Comparison:=\"=\",Key1:=3\nIf rs.NoMatch Or rs!ID<>20 Then Err.Raise 5\nrs.Close\nEnd Sub","Run",host);assert(result.status==linaccess::VbaExecutionStatus::Completed);
}

void testNativeIndexRename() {
    using linaccess::VbaValue;
    QTemporaryDir directory;assert(directory.isValid());
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-index-rename");db.setDatabaseName(directory.filePath("index-rename.sqlite"));assert(db.open());
    QSqlQuery sql(db);auto database=linaccess::makeDaoDatabase(db),tables=database->member("TableDefs",{}).object;
    const auto str=[](const char* value){return VbaValue::string(value);};
    auto table=database->member("CreateTableDef",{str("RenameKeys")}).object;
    for(const auto* name:{"ID","A","B"}){auto field=table->member("CreateField",{str(name),VbaValue::integer(4)}).object;field->assign("Required",VbaValue::logical(true));table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});}
    const auto add=[&](const char* name,QStringList fields,bool primary,bool unique,bool descending){
        auto index=table->member("CreateIndex",{str(name)}).object;if(primary)index->assign("Primary",VbaValue::logical(true));if(unique)index->assign("Unique",VbaValue::logical(true));
        for(int i=0;i<fields.size();++i){auto field=index->member("CreateField",{VbaValue::string(fields[i].toStdString())}).object;if(i==0&&descending)field->assign("Attributes",VbaValue::longInteger(1));index->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});}
        table->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});
    };
    add("PrimaryKey",{"ID"},true,false,false);add("UniqueB",{"B"},false,true,false);add("ByAB",{"A","B"},false,false,true);
    tables->member("Append",{VbaValue::reference(table)});
    assert(sql.exec("INSERT INTO RenameKeys VALUES(1,7,10),(2,9,20),(3,7,30)"));
    const auto error=[](const std::function<void()>& operation,int expected){int number=0;try{operation();}catch(const linaccess::VbaRuntimeError& e){number=e.number;if(number!=expected)std::cerr<<"Index rename error="<<number<<": "<<e.what()<<'\n';}assert(number==expected);};
    auto native=tables->member("Item",{str("RenameKeys")}).object;
    const auto current=[&](){return native->member("Indexes",{str("ByAB")}).object;};
    auto index=current();
    error([&]{index->assign("Name",str("UniqueB"));},3191);
    error([&]{index->assign("Name",str("byab"));},3251);
    error([&]{index->assign("Name",str(""));},5);
    error([&]{index->assign("Name",VbaValue{});},94);
    error([&]{index->assign("Name",VbaValue::integer(12));},13);
    error([&]{native->member("Indexes",{str("UniqueB")}).object->assign("Unique",VbaValue::logical(false));},383);
    index->assign("Name",str("ByAB"));assert(index->member("Name",{}).asText()=="ByAB");
    assert(sql.exec("CREATE TABLE rename_collision(v INTEGER)"));assert(sql.exec("CREATE INDEX RenameKeys_Occupied ON rename_collision(v)"));error([&]{current()->assign("Name",str("Occupied"));},3191);
    assert(sql.exec("CREATE TEMP VIEW rename_hint AS SELECT A FROM main.RenameKeys INDEXED BY RenameKeys_ByAB"));error([&]{current()->assign("Name",str("NewIndex"));},3251);assert(sql.exec("DROP VIEW rename_hint"));
    assert(sql.exec("CREATE VIEW rename_hint AS SELECT A FROM RenameKeys INDEXED BY RenameKeys_ByAB"));error([&]{current()->assign("Name",str("NewIndex"));},3251);assert(sql.exec("DROP VIEW rename_hint"));
    assert(sql.exec("CREATE TEMP TABLE _la_access_indexes(bad)"));error([&]{current()->assign("Name",str("NewIndex"));},3251);assert(sql.exec("DROP TABLE temp._la_access_indexes"));
    auto engine=linaccess::makeDaoEngine(db);engine->member("BeginTrans",{});error([&]{current()->assign("Name",str("NewIndex"));},3251);engine->member("Rollback",{});
    auto indexes=native->member("Indexes",{}).object;index=indexes->member("Item",{str("ByAB")}).object;
    auto oldUnique=indexes->member("Item",{str("UniqueB")}).object;auto oldFields=native->member("Fields",{}).object;
    auto fields=index->member("Fields",{}).object;auto name=index->member("Properties",{str("Name")}).object;
    auto rows=database->member("OpenRecordset",{str("RenameKeys")}).object;rows->assign("Index",str("ByAB"));rows->member("Seek",{str("="),VbaValue::integer(7),VbaValue::integer(30)});assert(rows->item("ID").asNumber()==3);
    index->assign("Name",str("New Index"));assert(name->scalarValue().asText()=="New Index"&&fields->member("Count",{}).asNumber()==2);
    assert(fields->member("Item",{VbaValue::integer(0)}).object->member("Attributes",{}).asNumber()==1&&fields->member("Item",{VbaValue::integer(1)}).object->member("Name",{}).asText()=="B");
    error([&]{oldUnique->member("Name",{});},3420);error([&]{oldFields->member("Count",{});},3420);error([&]{indexes->member("Count",{});},3420);
    error([&]{rows->member("Seek",{str("="),VbaValue::integer(7),VbaValue::integer(30)});},3265);
    indexes->member("Refresh",{});assert(indexes->member("Count",{}).asNumber()==3&&indexes->member("Item",{VbaValue::integer(2)}).object->member("Name",{}).asText()=="New Index");
    error([&]{indexes->member("Item",{str("ByAB")});},3265);
    name->assign("Value",str("Newer Index"));assert(index->member("Name",{}).asText()=="Newer Index"&&fields->member("Count",{}).asNumber()==2);
    rows->assign("Index",str("Newer Index"));rows->member("Seek",{str("="),VbaValue::integer(7),VbaValue::integer(30)});assert(rows->item("ID").asNumber()==3);rows->member("Close",{});
    Host host(db);const auto result=linaccess::executeVbaProcedure(R"VBA(Sub RenameIndex()
Dim ix As DAO.Index
Set ix=CurrentDb.TableDefs("RenameKeys").Indexes("Newer Index")
ix.Name="Final Index"
If ix.Name<>"Final Index" Then Err.Raise 5
End Sub)VBA","RenameIndex",host);
    assert(result.status==linaccess::VbaExecutionStatus::Completed);
    assert(sql.exec("SELECT ID,A,B FROM RenameKeys ORDER BY ID")&&sql.next()&&sql.value(0).toInt()==1&&sql.value(1).toInt()==7&&sql.value(2).toInt()==10&&sql.next()&&sql.value(0).toInt()==2&&sql.value(1).toInt()==9&&sql.value(2).toInt()==20&&sql.next()&&sql.value(0).toInt()==3&&sql.value(1).toInt()==7&&sql.value(2).toInt()==30&&!sql.next());sql.finish();
    assert(sql.exec("SELECT name FROM main.sqlite_schema WHERE type='index' AND tbl_name='RenameKeys' AND name LIKE 'RenameKeys_%' ORDER BY name")&&sql.next()&&sql.value(0).toString()=="RenameKeys_Final Index"&&sql.next()&&sql.value(0).toString()=="RenameKeys_UniqueB"&&!sql.next());sql.finish();
    db.close();assert(db.open());auto reopened=linaccess::makeDaoDatabase(db);
    auto final=reopened->member("OpenRecordset",{str("RenameKeys")}).object;final->assign("Index",str("Final Index"));final->member("MoveFirst",{});assert(final->item("ID").asNumber()==2);final->member("Close",{});
}

void testNativeConstraintIndexRename() {
    using linaccess::VbaValue;QTemporaryDir directory;assert(directory.isValid());
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-constraint-index-rename");db.setDatabaseName(directory.filePath("renamed-constraints.sqlite"));assert(db.open());QSqlQuery sql(db);assert(sql.exec("PRAGMA foreign_keys=ON"));
    auto database=linaccess::makeDaoDatabase(db),tables=database->member("TableDefs",{}).object;
    const auto str=[](const char* value){return VbaValue::string(value);};
    const auto error=[](const std::function<void()>& operation,int expected){int number=0;try{operation();}catch(const linaccess::VbaRuntimeError& e){number=e.number;if(number!=expected)std::cerr<<"Constraint index rename error="<<number<<": "<<e.what()<<'\n';}assert(number==expected);};
    auto parent=database->member("CreateTableDef",{str("KeyParent")}).object;
    for(const auto* name:{"ID","B","A"}){auto field=parent->member("CreateField",{str(name),VbaValue::integer(4)}).object;if(QString(name)=="ID")field->assign("Attributes",VbaValue::longInteger(16));else if(QString(name)=="B")field->assign("Required",VbaValue::logical(true));parent->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});}
    const auto add=[&](const char* name,const char* field,bool primary,bool unique,bool required){
        auto index=parent->member("CreateIndex",{str(name)}).object;
        if(primary)index->assign("Primary",VbaValue::logical(true));if(unique)index->assign("Unique",VbaValue::logical(true));if(required)index->assign("Required",VbaValue::logical(true));
        index->member("Fields",{}).object->member("Append",{index->member("CreateField",{str(field)})});parent->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});return index;
    };
    auto primary=add("OldPrimary","ID",true,false,false);add("OldUnique","B",false,true,true);add("OldRequired","A",false,false,true);
    auto heldFields=primary->member("Fields",{}).object;tables->member("Append",{VbaValue::reference(parent)});
    database->member("Execute",{str("INSERT INTO KeyParent(B,A) VALUES(10,100)")});
    database->member("Execute",{str("INSERT INTO KeyParent(B,A) VALUES(20,200)")});
    assert(sql.exec("SELECT sql FROM main.sqlite_schema WHERE name='KeyParent'")&&sql.next());const auto tableSql=sql.value(0).toString();sql.finish();
    assert(sql.exec("PRAGMA main.schema_version")&&sql.next());const auto schemaVersion=sql.value(0).toInt();sql.finish();
    auto native=tables->member("Item",{str("KeyParent")}).object;auto catalog=native->member("Indexes",{}).object;auto stalePrimary=catalog->member("Item",{str("OldPrimary")}).object;auto separateFields=native->member("Fields",{}).object;
    primary->assign("Name",str("NewPrimary"));assert(primary->member("Name",{}).asText()=="NewPrimary"&&primary->member("Primary",{}).truthy()&&primary->member("Unique",{}).truthy()&&heldFields->member("Count",{}).asNumber()==1);
    auto property=primary->member("Properties",{str("Name")}).object;primary->assignIndexedMember("Properties",{str("Name")},str("FinalPrimary"));assert(property->scalarValue().asText()=="FinalPrimary");
    error([&]{stalePrimary->member("Name",{});},3420);assert(catalog->member("Count",{}).asNumber()==3&&catalog->member("Item",{VbaValue::integer(0)}).object->member("Name",{}).asText()=="FinalPrimary");assert(separateFields->member("Count",{}).asNumber()==3);
    assert(sql.exec("PRAGMA main.schema_version")&&sql.next()&&sql.value(0).toInt()==schemaVersion);sql.finish();
    assert(sql.exec("SELECT sql FROM main.sqlite_schema WHERE name='KeyParent'")&&sql.next()&&sql.value(0).toString()==tableSql);sql.finish();
    auto child=database->member("CreateTableDef",{str("KeyChild")}).object;child->member("Fields",{}).object->member("Append",{child->member("CreateField",{str("RefB"),VbaValue::integer(4)})});tables->member("Append",{VbaValue::reference(child)});
    auto relation=database->member("CreateRelation",{str("UniqueMapping"),str("KeyParent"),str("KeyChild"),VbaValue::longInteger(4096)}).object;
    auto pair=relation->member("CreateField",{str("B")}).object;pair->assign("ForeignName",str("RefB"));relation->member("Fields",{}).object->member("Append",{VbaValue::reference(pair)});database->member("Relations",{}).object->member("Append",{VbaValue::reference(relation)});
    database->member("Execute",{str("INSERT INTO KeyChild(RefB) VALUES(10)")});
    auto unique=native->member("Indexes",{str("OldUnique")}).object;unique->member("Properties",{str("Name")}).object->assign("Value",str("FinalUnique"));assert(unique->member("Unique",{}).truthy()&&unique->member("Required",{}).truthy());
    assert(sql.exec("PRAGMA main.foreign_key_check")&&!sql.next());sql.finish();
    assert(sql.exec("PRAGMA main.foreign_key_list(KeyChild)")&&sql.next()&&sql.value(2).toString()=="KeyParent"&&sql.value(3).toString()=="RefB"&&sql.value(4).toString()=="B");sql.finish();
    auto required=native->member("Indexes",{str("OldRequired")}).object;required->assign("Name",str("FinalRequired"));assert(required->member("Required",{}).truthy()&&!required->member("Unique",{}).truthy());
    database->member("Execute",{str("INSERT INTO KeyParent(B,A) VALUES(30,300)")});
    assert(sql.exec("SELECT MAX(ID),SUM(B),SUM(A) FROM KeyParent")&&sql.next()&&sql.value(0).toInt()==3&&sql.value(1).toInt()==60&&sql.value(2).toInt()==600);sql.finish();
    error([&]{database->member("Execute",{str("INSERT INTO KeyParent(B,A) VALUES(10,300)")});},3022);
    error([&]{database->member("Execute",{str("INSERT INTO KeyParent(B,A) VALUES(40,NULL)")});},3314);
    assert(!sql.exec("INSERT INTO KeyChild(RefB) VALUES(999)"));sql.finish();
    assert(sql.exec("SELECT COUNT(*) FROM KeyParent")&&sql.next()&&sql.value(0).toInt()==3);sql.finish();
    auto cursor=database->member("OpenRecordset",{str("KeyParent")}).object;cursor->assign("Index",str("FinalPrimary"));cursor->member("MoveFirst",{});assert(cursor->item("ID").asNumber()==1);cursor->assign("Index",str("FinalUnique"));cursor->member("Seek",{str("="),VbaValue::integer(20)});assert(cursor->item("B").asNumber()==20);cursor->member("Close",{});
    db.close();assert(db.open());assert(sql.exec("PRAGMA foreign_keys=ON"));database=linaccess::makeDaoDatabase(db);auto reopened=database->member("TableDefs",{str("KeyParent")}).object;assert(reopened->member("Indexes",{str("FinalPrimary")}).object->member("Primary",{}).truthy()&&reopened->member("Indexes",{str("FinalUnique")}).object->member("Unique",{}).truthy()&&reopened->member("Indexes",{str("FinalRequired")}).object->member("Required",{}).truthy());
    assert(sql.exec("PRAGMA foreign_key_check")&&!sql.next());sql.finish();
}

void testNativeNullableIndexSeek() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-nullable-index-seek");db.setDatabaseName(":memory:");assert(db.open());
    auto database=linaccess::makeDaoDatabase(db);auto table=database->member("CreateTableDef",{VbaValue::string("NullableSeek")}).object;
    for(const auto* name:{"ID","A","N","Label","Payload","Tiny","Small"}) {
        const auto text=QString(name)=="Label";const auto type=text?10:QString(name)=="Tiny"?2:QString(name)=="Small"?3:4;
        auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(type),VbaValue::longInteger(text?8:0)}).object;
        field->assign("Required",VbaValue::logical(QString(name)!="N"&&!text&&type!=2&&type!=3));
        if(text)field->assign("AllowZeroLength",VbaValue::logical(true));
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    }
    const auto index=[&](const char* name,QStringList fields,bool primary=false,bool unique=false,bool desc=false){
        auto value=table->member("CreateIndex",{VbaValue::string(name)}).object;
        if(primary)value->assign("Primary",VbaValue::logical(true));
        if(unique)value->assign("Unique",VbaValue::logical(true));
        for(const auto& name:fields){
            auto field=value->member("CreateField",{VbaValue::string(name.toStdString())}).object;
            if(desc)field->assign("Attributes",VbaValue::longInteger(1));
            value->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
        }
        table->member("Indexes",{}).object->member("Append",{VbaValue::reference(value)});
    };
    index("PrimaryKey",{"ID"},true);index("ByANLabel",{"A","N","Label"});index("ByNA",{"N","A"});
    index("UniqueNullable",{"N","ID"},false,true);index("DescNullable",{"N"},false,false,true);index("BySmallTiny",{"Small","Tiny"});
    database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    for(const auto* values:{"1,1,NULL,NULL,11","2,1,NULL,'a',12","3,1,3,NULL,13","4,1,3,'',14","5,2,NULL,'b',15","6,2,9,'c',16"})
        database->member("Execute",{VbaValue::string((QString("INSERT INTO NullableSeek(ID,A,N,Label,Payload) VALUES(")+values+")").toStdString())});
    auto rows=database->member("OpenRecordset",{VbaValue::string("NullableSeek")}).object;
    const auto seek=[&](std::vector<VbaValue> args,int id){
        rows->member("Seek",args);assert(!rows->member("NoMatch",{}).truthy()&&rows->item("ID").asNumber()==id);
    };
    const auto fail=[](const auto& operation,int expected){int actual=0;try{operation();}catch(const linaccess::VbaRuntimeError& error){actual=error.number;}assert(actual==expected);};
    rows->assign("Index",VbaValue::string("ByANLabel"));
    const auto one=VbaValue::integer(1),two=VbaValue::integer(2),three=VbaValue::integer(3),null=VbaValue{},eq=VbaValue::string("=");
    seek({eq,one},1);seek({eq,one,null,null},1);seek({eq,one,null,VbaValue::string("a")},2);
    seek({eq,one,three},3);seek({eq,one,three,VbaValue::string("")},4);
    seek({VbaValue::string(">"),one,null,null},2);seek({VbaValue::string("<"),one,three},2);
    seek({VbaValue::string("<="),one,three,null},3);seek({VbaValue::string(">="),two},5);
    seek({eq,one,null,VbaValue::string("a")},2);
    const auto saved=rows->member("Bookmark",{});
    fail([&]{rows->member("Seek",{eq,one,VbaValue::missing(),VbaValue::string("a")});},3251);
    fail([&]{rows->member("Seek",{eq,null});},3251);
    fail([&]{rows->member("Seek",{eq,one,VbaValue::string("3")});},13);
    fail([&]{rows->member("Seek",{eq,one,null,three});},13);
    assert(rows->item("ID").asNumber()==2);
    auto clone=rows->member("Clone",{}).object;
    clone->member("Seek",{eq,one});assert(clone->item("ID").asNumber()==1&&rows->item("ID").asNumber()==2);
    clone->member("Close",{});
    // A selected NULL key must retain a real physical row during Move(0).
    QSqlQuery sql(db);assert(sql.exec("UPDATE NullableSeek SET Payload=82 WHERE ID=2"));sql.finish();
    rows->member("Move",{VbaValue::integer(0)});assert(rows->item("Payload").asNumber()==82&&rows->item("N").kind==VbaValue::Kind::Null);
    rows->member("Seek",{eq,two,three});assert(rows->member("NoMatch",{}).truthy());
    rows->assign("Bookmark",saved);assert(rows->item("ID").asNumber()==2);
    rows->assign("Index",VbaValue::string("ByNA"));seek({eq,null,two},5);
    rows->member("Seek",{eq,null});assert(rows->member("NoMatch",{}).truthy()); // A is required
    rows->member("Seek",{VbaValue::string(">"),null});assert(!rows->member("NoMatch",{}).truthy()&&rows->item("N").kind==VbaValue::Kind::Null);
    rows->member("Seek",{VbaValue::string(">"),null,two});assert(!rows->member("NoMatch",{}).truthy()&&rows->item("N").asNumber()==3);
    fail([&]{rows->assign("Index",VbaValue::string("UniqueNullable"));},3251);
    fail([&]{rows->assign("Index",VbaValue::string("DescNullable"));},3251);
    assert(rows->member("Index",{}).asText()=="ByNA"&&rows->item("N").asNumber()==3);
    rows->member("Requery",{});seek({eq,null,two},5);
    // Ordinary table edits must reload the actual nullable index order.
    rows->member("Edit",{});rows->assignItem("N",VbaValue::integer(4));rows->member("Update",{});
    seek({eq,VbaValue::integer(4),two},5);
    rows->member("Edit",{});rows->assignItem("N",null);rows->member("Update",{});seek({eq,null,two},5);
    rows->member("AddNew",{});rows->assignItem("ID",VbaValue::integer(7));rows->assignItem("A",three);rows->assignItem("Payload",VbaValue::integer(17));rows->member("Update",{});
    seek({eq,null,three},7);rows->member("Delete",{});rows->member("Requery",{});assert(rows->member("RecordCount",{}).asNumber()==6);
    // Native nullable Byte and Integer storage retains its actual bounds.
    assert(sql.exec("UPDATE NullableSeek SET Small=-32768,Tiny=255 WHERE ID=1"));sql.finish();
    assert(sql.exec("UPDATE NullableSeek SET Small=-32768 WHERE ID=2"));sql.finish();
    assert(sql.exec("UPDATE NullableSeek SET Small=32767,Tiny=0 WHERE ID=3"));sql.finish();
    rows->assign("Index",VbaValue::string("BySmallTiny"));
    seek({eq,VbaValue::integer(-32768)},2);seek({eq,VbaValue::integer(-32768),VbaValue::integer(255)},1);
    seek({VbaValue::string(">"),VbaValue::integer(-32768),VbaValue::integer(255)},3);
    seek({eq,VbaValue::integer(32767),VbaValue::integer(0)},3);
    assert(rows->member("Fields",{VbaValue::string("Tiny")}).object->member("Type",{}).asNumber()==2);
    assert(rows->member("Fields",{VbaValue::string("Small")}).object->member("Type",{}).asNumber()==3);
    rows->member("Close",{});
    Host host(db);const auto result=linaccess::executeVbaProcedure(
        "Sub Run()\nDim rs As DAO.Recordset\nSet rs=CurrentDb.OpenRecordset(\"NullableSeek\",dbOpenTable)\nrs.Index=\"ByANLabel\"\nrs.Seek Comparison:=\"=\",Key1:=1\nIf rs.NoMatch Or rs!ID<>1 Then Err.Raise 5\nrs.Seek Key3:=\"a\",Key2:=Null,Comparison:=\"=\",Key1:=1\nIf rs.NoMatch Or rs!ID<>2 Then Err.Raise 5\nrs.Close\nEnd Sub","Run",host);
    assert(result.status==linaccess::VbaExecutionStatus::Completed);
    assert(sql.exec("SELECT COUNT(*),SUM(Payload) FROM NullableSeek")&&sql.next()&&sql.value(0).toInt()==6&&sql.value(1).toInt()==151);sql.finish();
}

void testManagedSqlNamedConstraints() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-sql-constraints");db.setDatabaseName(":memory:");assert(db.open());
    const auto dao=makeDaoDatabase(db),tables=dao->member("TableDefs",{}).object,relations=dao->member("Relations",{}).object;QSqlQuery q(db);assert(q.exec("PRAGMA foreign_keys=ON"));q.finish();
    const auto str=[](const char* value){return VbaValue::string(value);};
    const auto run=[&](const char* sql){dao->member("Execute",{str(sql),VbaValue::integer(128)});};
    const auto ddl=[&](const char* sql){run(sql);assert(dao->member("RecordsAffected",{}).asNumber()==0);};
    const auto fail=[](const auto& operation,int expected){int actual=0;try{operation();}catch(const VbaRuntimeError& error){actual=error.number;}assert(actual&&(!expected||actual==expected));};
    const auto indexes=[&](const char* table){return tables->member("Item",{str(table)}).object->member("Indexes",{}).object;};
    const auto index=[&](const char* table,const char* name){return indexes(table)->member("Item",{str(name)}).object;};
    ddl("CREATE TABLE [Constraint parent] (A LONG, B SHORT, Label TEXT(8) NOT NULL, Flag BYTE, Payload LONGBINARY)");
    assert(q.exec("INSERT INTO [Constraint parent] VALUES(1,2,'a',NULL,X'00FF'),(1,3,'b',7,X'02')"));q.finish();
    const char* primary="ALTER TABLE [Constraint parent] ADD CONSTRAINT [Parent key] PRIMARY KEY (A,B)";
    const auto plan=compileAccessQuery(primary);assert(plan.managedConstraint&&plan.managedConstraint->columns==QStringList({"A","B"})&&plan.daoQueryType==96);fail([&]{(void)accessActionSql(db,plan);},3251);
    auto saved=dao->member("CreateQueryDef",{str("Add parent primary"),str(primary)}).object;assert(saved->member("Type",{}).asNumber()==96);saved->member("Execute",{});assert(saved->member("RecordsAffected",{}).asNumber()==0);
    assert(index("Constraint parent","Parent key")->member("Primary",{}).truthy());
    ddl("ALTER TABLE [Constraint parent] ADD CONSTRAINT LabelUnique UNIQUE (Label)");assert(index("Constraint parent","LabelUnique")->member("Unique",{}).truthy());
    fail([&]{ddl("ALTER TABLE [Constraint parent] ADD CONSTRAINT FlagRequired NOT NULL (Flag)");},3314);
    fail([&]{ddl("ALTER TABLE [Constraint parent] ADD CONSTRAINT NullableUnique UNIQUE (Flag)");},3251);
    run("UPDATE [Constraint parent] SET Flag=0 WHERE B=2");ddl("ALTER TABLE [Constraint parent] ADD CONSTRAINT FlagRequired NOT NULL (Flag)");assert(index("Constraint parent","FlagRequired")->member("Required",{}).truthy()&&!index("Constraint parent","FlagRequired")->member("Unique",{}).truthy());
    assert(!q.exec("UPDATE [Constraint parent] SET Flag=NULL WHERE B=2"));q.finish();ddl("ALTER TABLE [Constraint parent] DROP CONSTRAINT FlagRequired");run("UPDATE [Constraint parent] SET Flag=NULL WHERE B=2");
    assert(q.exec("SELECT A,B,Label,Flag,Payload FROM [Constraint parent] ORDER BY B")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toInt()==2&&q.value(2).toString()=="a"&&q.value(3).isNull()&&q.value(4).toByteArray()==QByteArray::fromHex("00ff")&&q.next()&&q.value(1).toInt()==3&&q.value(4).toByteArray()==QByteArray::fromHex("02")&&!q.next());q.finish();
    ddl("CREATE TABLE [Constraint child] (ID LONG NOT NULL CONSTRAINT ChildPK PRIMARY KEY, PA LONG, PB SHORT, Payload LONGBINARY)");
    assert(q.exec("INSERT INTO [Constraint child] VALUES(10,1,2,X'AB00'),(11,99,3,X'01'),(12,NULL,NULL,X'03')"));q.finish();
    const char* foreign="ALTER TABLE [Constraint child] ADD CONSTRAINT LinkParent FOREIGN KEY NO INDEX (PA,PB) REFERENCES [Constraint parent] (A,B) ON UPDATE CASCADE ON DELETE CASCADE;";
    fail([&]{ddl(foreign);},3251);assert(relations->member("Count",{}).asNumber()==0&&indexes("Constraint child")->member("Count",{}).asNumber()==1);
    run("UPDATE [Constraint child] SET PA=1 WHERE ID=11");ddl(foreign);assert(relations->member("Count",{}).asNumber()==1&&indexes("Constraint child")->member("Count",{}).asNumber()==1);
    auto relation=relations->member("Item",{str("LinkParent")}).object;assert(relation->member("Table",{}).asText()=="Constraint parent"&&relation->member("ForeignTable",{}).asText()=="Constraint child"&&relation->member("Attributes",{}).asNumber()==4352&&relation->member("Fields",{str("A")}).object->member("ForeignName",{}).asText()=="PA");
    assert(q.exec("PRAGMA main.foreign_key_list([Constraint child])")&&q.next()&&q.value(2).toString()=="Constraint parent"&&q.value(5).toString()=="CASCADE"&&q.value(6).toString()=="CASCADE"&&q.next()&&!q.next());q.finish();
    fail([&]{ddl("ALTER TABLE [Constraint parent] DROP CONSTRAINT LinkParent");},3265);
    fail([&]{ddl("ALTER TABLE [Constraint parent] DROP CONSTRAINT [Parent key]");},0);
    fail([&]{run("INSERT INTO [Constraint child] (ID,PA,PB) VALUES(20,9,9)");},3146);
    run("UPDATE [Constraint parent] SET A=5 WHERE B=2");assert(q.exec("SELECT PA,PB,Payload FROM [Constraint child] WHERE ID=10")&&q.next()&&q.value(0).toInt()==5&&q.value(1).toInt()==2&&q.value(2).toByteArray()==QByteArray::fromHex("ab00"));q.finish();
    run("DELETE FROM [Constraint parent] WHERE B=3");assert(q.exec("SELECT ID,PA,Payload FROM [Constraint child] ORDER BY ID")&&q.next()&&q.value(0).toInt()==10&&q.value(1).toInt()==5&&q.next()&&q.value(0).toInt()==12&&q.value(1).isNull()&&q.value(2).toByteArray()==QByteArray::fromHex("03")&&!q.next());q.finish();
    Host host(db);const auto result=executeVbaProcedure(R"VBA(Sub Run()
CurrentDb.Execute "ALTER TABLE [Constraint child] DROP CONSTRAINT LinkParent", dbFailOnError
CurrentDb.Execute "ALTER TABLE [Constraint child] ADD CONSTRAINT LinkImplicit FOREIGN KEY NO INDEX (PA,PB) REFERENCES [Constraint parent]", dbFailOnError
End Sub)VBA","Run",host);assert(result.status==VbaExecutionStatus::Completed);
    assert(relations->member("Item",{str("LinkImplicit")}).object->member("Attributes",{}).asNumber()==0);fail([&]{run("DELETE FROM [Constraint parent]");},3146);
    ddl("ALTER TABLE [Constraint child] DROP CONSTRAINT LinkImplicit");assert(relations->member("Count",{}).asNumber()==0);run("INSERT INTO [Constraint child] (ID,PA,PB) VALUES(20,9,9)");
    ddl("ALTER TABLE [Constraint parent] DROP CONSTRAINT [Parent key]");assert(indexes("Constraint parent")->member("Count",{}).asNumber()==1);run("INSERT INTO [Constraint parent] (A,B,Label) VALUES(NULL,NULL,'c')");
    ddl("ALTER TABLE [Constraint parent] DROP CONSTRAINT LabelUnique");assert(indexes("Constraint parent")->member("Count",{}).asNumber()==0);
    ddl("CREATE TABLE NamedRequired (N BYTE CONSTRAINT MRequired NOT NULL, V SHORT, W LONG, CONSTRAINT PairRequired NOT NULL(V,W), CONSTRAINT PairUnique UNIQUE(V,W))");
    assert(index("NamedRequired","MRequired")->member("Required",{}).truthy()&&index("NamedRequired","PairRequired")->member("Required",{}).truthy()&&index("NamedRequired","PairUnique")->member("Unique",{}).truthy());
    assert(!q.exec("INSERT INTO NamedRequired VALUES(NULL,2,3)"));q.finish();assert(!q.exec("INSERT INTO NamedRequired VALUES(1,NULL,3)"));q.finish();assert(q.exec("INSERT INTO NamedRequired VALUES(1,2,3)"));q.finish();
    ddl("ALTER TABLE NamedRequired DROP CONSTRAINT MRequired");assert(q.exec("INSERT INTO NamedRequired VALUES(NULL,4,5)"));q.finish();
    for(const auto* bad:{"ALTER TABLE [Constraint child] ADD CONSTRAINT Bad FOREIGN KEY (PA,PB) REFERENCES [Constraint parent](A,B)","ALTER TABLE [Constraint child] ADD CONSTRAINT Bad FOREIGN KEY NO INDEX (PA,PB) REFERENCES [Constraint parent](A,B) ON DELETE SET NULL","ALTER TABLE [Constraint child] ADD CONSTRAINT Bad UNIQUE (PA,PA)","ALTER TABLE [Constraint child] DROP CONSTRAINT ChildPK; DROP TABLE [Constraint child]"})fail([&]{ddl(bad);},3251);
    assert(indexes("Constraint child")->member("Count",{}).asNumber()==1&&relations->member("Count",{}).asNumber()==0);
    // SQL NO INDEX must preserve a preexisting checked unique child key and
    // expose the one-to-one relation identity, without creating an index.
    ddl("CREATE TABLE OneParent (ID LONG NOT NULL CONSTRAINT ParentPK PRIMARY KEY)");
    ddl("CREATE TABLE OneChild (P LONG NOT NULL CONSTRAINT ChildUnique UNIQUE)");
    run("INSERT INTO OneParent VALUES(5)");run("INSERT INTO OneChild VALUES(5)");
    const char* one="ALTER TABLE OneChild ADD CONSTRAINT OneToOne FOREIGN KEY NO INDEX (P) REFERENCES OneParent";
    auto engine=makeDaoEngine(db);engine->member("BeginTrans",{});fail([&]{ddl(one);},3251);engine->member("Rollback",{});assert(relations->member("Count",{}).asNumber()==0);
    ddl(one);assert(relations->member("Item",{str("OneToOne")}).object->member("Attributes",{}).asNumber()==1&&indexes("OneChild")->member("Count",{}).asNumber()==1);
    ddl("ALTER TABLE OneChild DROP CONSTRAINT OneToOne");assert(index("OneChild","ChildUnique")->member("Unique",{}).truthy());
    assert(q.exec("SELECT P FROM OneChild")&&q.next()&&q.value(0).toInt()==5&&!q.next());q.finish();
    ddl("CREATE INDEX OrdinaryOnly ON NamedRequired(N)");fail([&]{ddl("ALTER TABLE NamedRequired DROP CONSTRAINT OrdinaryOnly");},3251);assert(!index("NamedRequired","OrdinaryOnly")->member("Unique",{}).truthy());ddl("DROP INDEX OrdinaryOnly ON NamedRequired");
}

void testManagedSqlAlterColumns() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-alter-columns");db.setDatabaseName(":memory:");assert(db.open());
    const auto dao=makeDaoDatabase(db),tables=dao->member("TableDefs",{}).object;QSqlQuery q(db);
    const auto str=[](const char* value){return VbaValue::string(value);};
    const auto run=[&](const char* sql){dao->member("Execute",{str(sql),VbaValue::integer(128)});assert(dao->member("RecordsAffected",{}).asNumber()==0);};
    const auto fail=[](const auto& operation,int expected){int actual=0;try{operation();}catch(const VbaRuntimeError& error){actual=error.number;}assert(actual&&(!expected||actual==expected));};
    run("CREATE TABLE [Alter rows] (ID LONG NOT NULL CONSTRAINT [PK] PRIMARY KEY, N BYTE, Label TEXT(8), Amount SHORT, Payload LONGBINARY)");
    assert(q.exec("INSERT INTO [Alter rows] VALUES(1,NULL,'blank',-10,X'00FF'),(2,0,'zero',128,X'01'),(3,255,'edge',300,X'02')"));q.finish();
    run("CREATE INDEX ByN ON [Alter rows](N) WITH IGNORE NULL");
    const auto td=[&]{return tables->member("Item",{str("Alter rows")}).object;};const auto field=[&](const char* name){return td()->member("Fields",{str(name)}).object;};
    const auto index=[&]{return td()->member("Indexes",{str("ByN")}).object;};
    const auto rows=[&]{assert(q.exec("SELECT ID,N,Label,Amount,Payload FROM [Alter rows] ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&q.value(1).isNull()&&q.value(2).toString()=="blank"&&q.value(3).toInt()==-10&&q.value(4).toByteArray()==QByteArray::fromHex("00ff")&&q.next()&&q.value(0).toInt()==2&&q.value(1).toInt()==0&&q.value(4).toByteArray()==QByteArray::fromHex("01")&&q.next()&&q.value(0).toInt()==3&&q.value(1).toInt()==255&&q.value(3).toInt()==300&&q.value(4).toByteArray()==QByteArray::fromHex("02")&&!q.next());q.finish();};
    const auto assertMissing=[&](const char* name){fail([&]{(void)field(name);},3265);};
    const char* add="ALTER TABLE [Alter rows] ADD COLUMN [New text] TEXT(12)";
    const auto plan=compileAccessQuery(add);assert(plan.managedColumn&&plan.managedColumn->field.size==12&&plan.daoQueryType==96);fail([&]{(void)accessActionSql(db,plan);},3251);
    auto saved=dao->member("CreateQueryDef",{str("Add native field"),str(add)}).object;assert(saved->member("Type",{}).asNumber()==96);saved->member("Execute",{});assert(saved->member("RecordsAffected",{}).asNumber()==0);
    assert(field("New text")->member("Type",{}).asNumber()==10&&field("New text")->member("Size",{}).asNumber()==12&&index()->member("IgnoreNulls",{}).truthy());
    assert(q.exec("SELECT count(*) FROM [Alter rows] WHERE [New text] IS NULL")&&q.next()&&q.value(0).toInt()==3);q.finish();rows();
    run("ALTER TABLE [Alter rows] ADD COLUMN Extra INTEGER4");assert(field("Extra")->member("Type",{}).asNumber()==4);
    fail([&]{run("ALTER TABLE [Alter rows] ADD COLUMN RequiredByte BYTE NOT NULL");},3251);assertMissing("RequiredByte");rows();
    fail([&]{run("ALTER TABLE [Alter rows] ADD COLUMN [New text] TEXT(12)");},3191);
    fail([&]{run("ALTER TABLE [Alter rows] DROP COLUMN N");},3251);assert(index()->member("IgnoreNulls",{}).truthy());rows();
    fail([&]{run("ALTER TABLE [Alter rows] DROP COLUMN ID");},3251);rows();
    auto rs=td()->member("OpenRecordset",{VbaValue::integer(1)}).object;rs->assign("Index",str("ByN"));assert(rs->member("RecordCount",{}).asNumber()==2);rs->member("MoveFirst",{});assert(rs->item("N").asNumber()==0);rs->member("MoveNext",{});assert(rs->item("N").asNumber()==255);
    fail([&]{run("ALTER TABLE [Alter rows] DROP COLUMN Extra");},3211);rs->member("Close",{});
    assert(q.exec("DROP INDEX [Alter rows_ByN]"));q.finish();assert(q.exec("CREATE INDEX [Alter rows_ByN] ON [Alter rows](N ASC) WHERE N>0"));q.finish();
    fail([&]{run("ALTER TABLE [Alter rows] DROP COLUMN Extra");},3251);assert(field("Extra")->member("Type",{}).asNumber()==4);rows();
    assert(q.exec("DROP INDEX [Alter rows_ByN]"));q.finish();assert(q.exec(R"SQL(CREATE INDEX "Alter rows_ByN" ON "Alter rows" ("N" ASC) WHERE "N" IS NOT NULL)SQL"));q.finish();
    run("ALTER TABLE [Alter rows] DROP COLUMN Extra");assertMissing("Extra");assert(index()->member("IgnoreNulls",{}).truthy());rows();
    Host host(db);const auto result=executeVbaProcedure(R"VBA(Sub Run()
CurrentDb.Execute "ALTER TABLE [Alter rows] DROP COLUMN [New text]", dbFailOnError
CurrentDb.Execute "ALTER TABLE [Alter rows] ALTER COLUMN Label TEXT(16)", dbFailOnError
CurrentDb.Execute "ALTER TABLE [Alter rows] ALTER COLUMN Amount LONG", dbFailOnError
End Sub)VBA","Run",host);assert(result.status==VbaExecutionStatus::Completed);assertMissing("New text");assert(field("Label")->member("Size",{}).asNumber()==16&&field("Amount")->member("Type",{}).asNumber()==4);rows();
    fail([&]{run("ALTER TABLE [Alter rows] ALTER COLUMN Label TEXT(2)");},0);assert(field("Label")->member("Size",{}).asNumber()==16);rows();
    fail([&]{run("ALTER TABLE [Alter rows] ALTER COLUMN Amount BYTE");},0);assert(field("Amount")->member("Type",{}).asNumber()==4);rows();
    fail([&]{run("ALTER TABLE [Alter rows] ADD COLUMN Bad BYTE; DROP TABLE [Alter rows]");},3251);assertMissing("Bad");rows();
    run("CREATE TABLE EmptyOwned (n BYTE)");run("ALTER TABLE EmptyOwned ADD COLUMN RequiredLong LONG NOT NULL");assert(tables->member("Item",{str("EmptyOwned")}).object->member("Fields",{str("RequiredLong")}).object->member("Required",{}).truthy());assert(!q.exec("INSERT INTO EmptyOwned(n) VALUES(3)"));q.finish();assert(q.exec("INSERT INTO EmptyOwned VALUES(3,10)"));q.finish();
    auto engine=makeDaoEngine(db);engine->member("BeginTrans",{});run("ALTER TABLE [Alter rows] ADD COLUMN TransactionField BYTE");assert(field("TransactionField")->member("Type",{}).asNumber()==2);engine->member("Rollback",{});assertMissing("TransactionField");rows();
    run("CREATE TABLE LegacyColumns(n INTEGER)");run("ALTER TABLE LegacyColumns ADD COLUMN v INTEGER");run("ALTER TABLE LegacyColumns DROP COLUMN v");assert(q.exec("SELECT n FROM LegacyColumns")&&!q.next());q.finish();
    assert(q.exec("SELECT sql FROM main.sqlite_schema WHERE name='Alter rows_ByN'")&&q.next()&&equivalentNativeSchemaSql(q.value(0).toString(),R"SQL(CREATE INDEX "Alter rows_ByN" ON "Alter rows" ("N" ASC) WHERE "N" IS NOT NULL)SQL"));q.finish();
    rs=td()->member("OpenRecordset",{VbaValue::integer(1)}).object;rs->assign("Index",str("ByN"));assert(rs->member("RecordCount",{}).asNumber()==2);rs->member("MoveFirst",{});assert(rs->item("N").asNumber()==0);rs->member("Close",{});
}

void testManagedSqlCreateTable() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-create-table-ddl");db.setDatabaseName(directory.filePath("ddl.linaccess"));assert(db.open());
    const auto dao=makeDaoDatabase(db),tables=dao->member("TableDefs",{}).object;
    QSqlQuery q(db);
    const auto str=[](const char* value){return VbaValue::string(value);};
    const auto run=[&](const char* sql){dao->member("Execute",{str(sql),VbaValue::integer(128)});};
    const auto fail=[](const auto& operation,int expected){int actual=0;try{operation();}catch(const VbaRuntimeError& error){actual=error.number;}assert(actual&&(!expected||actual==expected));};
    const char* ddl="CREATE TABLE [Native SQL rows] ([ID] LONG NOT NULL, [Part] SHORT NOT NULL, [Label] TEXT(8) NOT NULL CONSTRAINT [Unique label] UNIQUE, [Small] BYTE, [Sample] SINGLE, [Wide] DOUBLE, [Stamp] DATETIME, [Money] CURRENCY, [Notes] MEMO, [Payload] LONGBINARY, CONSTRAINT [Composite key] PRIMARY KEY (ID,Part));";
    const auto plan=compileAccessQuery(ddl);assert(plan.managedTable&&plan.managedTable->fields.size()==10&&plan.managedTable->indexes.size()==2&&plan.daoQueryType==96);
    fail([&]{(void)accessActionSql(db,plan);},3251);
    auto saved=dao->member("CreateQueryDef",{str("Build native table"),str(ddl)}).object;assert(saved->member("Type",{}).asNumber()==96);saved->member("Execute",{});assert(saved->member("RecordsAffected",{}).asNumber()==0);
    auto td=tables->member("Item",{str("Native SQL rows")}).object;
    for(const auto& [name,type]:std::vector<std::pair<const char*,int>>{{"ID",4},{"Part",3},{"Label",10},{"Small",2},{"Sample",6},{"Wide",7},{"Stamp",8},{"Money",5},{"Notes",12},{"Payload",11}})assert(td->member("Fields",{str(name)}).object->member("Type",{}).asNumber()==type);
    const auto label=[&]{return tables->member("Item",{str("Native SQL rows")}).object->member("Fields",{str("Label")}).object;};
    assert(label()->member("Size",{}).asNumber()==8&&label()->member("Required",{}).truthy());
    const auto indexes=[&]{return tables->member("Item",{str("Native SQL rows")}).object->member("Indexes",{}).object;};
    assert(indexes()->member("Count",{}).asNumber()==2&&indexes()->member("Item",{str("Composite key")}).object->member("Primary",{}).truthy()&&indexes()->member("Item",{str("Unique label")}).object->member("Unique",{}).truthy());
    run("INSERT INTO [Native SQL rows] (ID,Part,Label,Small,Sample,Wide,Stamp,Money,Notes) VALUES (10,-2,'abc',255,0.1,4.125,#12/29/2026#,12.3456,'memo')");
    assert(q.exec("UPDATE [Native SQL rows] SET Payload=X'00FF'") );q.finish();
    assert(q.exec("SELECT ID,Part,Label,Small,Sample,Wide,Stamp,Money,Notes,Payload FROM [Native SQL rows]")&&q.next()&&q.value(0).toInt()==10&&q.value(1).toInt()==-2&&q.value(2).toString()=="abc"&&q.value(3).toInt()==255&&q.value(4).toDouble()==static_cast<double>(0.1f)&&q.value(5).toDouble()==4.125&&q.value(6).toString().startsWith("2026-12-29")&&q.value(7).toDouble()==12.3456&&q.value(8).toString()=="memo"&&q.value(9).toByteArray()==QByteArray::fromHex("00ff")&&!q.next());q.finish();
    for(const auto* raw:{"INSERT INTO [Native SQL rows](ID,Part,Label,Small) VALUES(11,3,'other',256)","INSERT INTO [Native SQL rows](ID,Part,Label) VALUES(10,-2,'other')","INSERT INTO [Native SQL rows](ID,Part,Label) VALUES(12,4,'abc')","INSERT INTO [Native SQL rows](ID,Part,Label) VALUES(12,4,'123456789')","INSERT INTO [Native SQL rows](ID,Part,Label) VALUES(12,4,NULL)"}){assert(!q.exec(raw));q.finish();}
    label()->assign("Size",VbaValue::integer(12));assert(label()->member("Size",{}).asNumber()==12);
    run("CREATE INDEX BySmall ON [Native SQL rows] (Small) WITH IGNORE NULL");assert(indexes()->member("Count",{}).asNumber()==3);
    run("DROP INDEX BySmall ON [Native SQL rows]");assert(indexes()->member("Count",{}).asNumber()==2);
    fail([&]{run(ddl);},3010);
    const auto absent=[&](const char* name){q.prepare("SELECT count(*) FROM main.sqlite_schema WHERE name=? COLLATE NOCASE");q.addBindValue(name);assert(q.exec()&&q.next()&&q.value(0).toInt()==0);q.finish();};
    for(const auto* bad:{"CREATE TABLE InvalidDDL (n BYTE, bad TEXT(256))","CREATE TABLE InvalidDDL (n BYTE, bad DECIMAL(20,4))","CREATE TABLE InvalidDDL (n BYTE, CONSTRAINT bad UNIQUE(n))","CREATE TABLE InvalidDDL (n BYTE, CONSTRAINT bad PRIMARY KEY(missing))","CREATE TABLE InvalidDDL (n BYTE, n LONG)","CREATE TABLE InvalidDDL (n BYTE); DROP TABLE [Native SQL rows]","CREATE TABLE InvalidDDL (n BYTE, x TEXT(2) REFERENCES nope(id))"}){fail([&]{run(bad);},0);absent("InvalidDDL");}
    assert(q.exec("CREATE TEMP TABLE Shadowed(n INTEGER)"));q.finish();fail([&]{run("CREATE TABLE Shadowed(n BYTE)");},3251);absent("Shadowed");assert(q.exec("DROP TABLE temp.Shadowed"));q.finish();
    assert(q.exec("PRAGMA ignore_check_constraints=ON"));q.finish();fail([&]{run("CREATE TABLE InvalidDDL(n BYTE)");},3251);absent("InvalidDDL");assert(q.exec("PRAGMA ignore_check_constraints=OFF"));q.finish();
    auto engine=makeDaoEngine(db);engine->member("BeginTrans",{});run("CREATE TABLE TransactionDDL(n BYTE)");assert(tables->member("Item",{str("TransactionDDL")}).object->member("Fields",{str("n")}).object->member("Type",{}).asNumber()==2);engine->member("Rollback",{});absent("TransactionDDL");
    Host host(db);const auto result=executeVbaProcedure(R"VBA(Sub Run()
CurrentDb.Execute "CREATE TABLE NativeCounterRows (ID COUNTER CONSTRAINT PKCounter PRIMARY KEY, Label TEXT(8) NOT NULL)", dbFailOnError
CurrentDb.Execute "INSERT INTO NativeCounterRows (Label) VALUES ('one')", dbFailOnError
CurrentDb.Execute "INSERT INTO NativeCounterRows (Label) VALUES ('two')", dbFailOnError
End Sub)VBA","Run",host);assert(result.status==VbaExecutionStatus::Completed);
    assert(q.exec("SELECT ID,Label FROM NativeCounterRows ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toString()=="one"&&q.next()&&q.value(0).toInt()==2&&q.value(1).toString()=="two"&&!q.next());q.finish();
    assert(!compileAccessQuery("CREATE TABLE LegacyRaw(v INTEGER)").managedTable);run("CREATE TABLE LegacyRaw(v INTEGER)");assert(q.exec("INSERT INTO LegacyRaw VALUES(5)") );q.finish();
    const auto reopened=QSqlDatabase::addDatabase("QSQLITE","dao-native-create-table-reopened");auto reader=reopened;reader.setDatabaseName(db.databaseName());assert(reader.open());auto reopenedDao=makeDaoDatabase(reader);auto reopenedTable=reopenedDao->member("TableDefs",{str("Native SQL rows")}).object;assert(reopenedTable->member("Fields",{str("Label")}).object->member("Size",{}).asNumber()==12&&reopenedTable->member("Indexes",{str("Composite key")}).object->member("Primary",{}).truthy());
}

void testManagedSqlBooleanCreateTable() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","managed-sql-boolean-create");db.setDatabaseName(":memory:");assert(db.open());
    auto dao=makeDaoDatabase(db),tables=dao->member("TableDefs",{}).object;QSqlQuery q(db);
    const auto run=[&](const QString& sql){dao->member("Execute",{VbaValue::string(sql.toStdString()),VbaValue::integer(128)});};
    const auto fail=[](auto operation,int wanted){int found=0;try{operation();}catch(const VbaRuntimeError& error){found=error.number;}assert(found==wanted);};
    const QString ddl="CREATE TABLE [Flag fields] (ID LONG NOT NULL CONSTRAINT [FlagPK] PRIMARY KEY, Label TEXT(8), A BIT NOT NULL, B BOOLEAN, C LOGICAL,D LOGICAL1,E YESNO)";
    const auto plan=compileAccessQuery(ddl);
    assert(plan.managedTable&&plan.managedTable->fields.size()==7&&plan.daoQueryType==96);
    for(qsizetype i=2;i<7;++i)assert(plan.managedTable->fields[i].type==1);
    auto saved=dao->member("CreateQueryDef",{VbaValue::string("Build flags"),VbaValue::string(ddl.toStdString())}).object;
    assert(saved->member("Type",{}).asNumber()==96);
    saved->member("Execute",{});assert(saved->member("RecordsAffected",{}).asNumber()==0);
    const auto table=tables->item("Flag fields").object;
    for(const auto* name:{"A","B","C","D","E"}) {
        const auto field=table->member("Fields",{VbaValue::string(name)}).object;
        assert(field->member("Type",{}).asNumber()==1&&field->member("Size",{}).asNumber()==1);
        assert(sqliteColumnTypes(db,"Flag fields").value(QString(name).toCaseFolded())=="BOOLEAN");
    }
    assert(table->member("Fields",{VbaValue::string("A")}).object->member("Required",{}).truthy());
    run("INSERT INTO [Flag fields] VALUES(1,'hello',True,False,True,False,True)");
    run("INSERT INTO [Flag fields] VALUES(2,'world',False,True,False,True,False)");
    assert(q.exec("SELECT A,B,C,D,E FROM [Flag fields] ORDER BY ID")&&q.next());
    for(int i=0;i<5;++i)assert(q.value(i).toInt()==(i%2?0:-1));
    assert(q.next());for(int i=0;i<5;++i)assert(q.value(i).toInt()==(i%2?-1:0));assert(!q.next());q.finish();
    auto rows=dao->member("OpenRecordset",{VbaValue::string("SELECT * FROM [Flag fields] ORDER BY ID")}).object;
    for(const auto* name:{"A","B","C","D","E"})assert(rows->item(name).kind==VbaValue::Kind::Boolean);
    assert(rows->item("A").truthy()&&!rows->item("B").truthy());rows->member("Close",{});
    for(const auto* name:{"A","B","C","D","E"}) {
        assert(!q.exec(QString("UPDATE [Flag fields] SET ")+name+"=2"));q.finish();
        assert(!q.exec(QString("UPDATE [Flag fields] SET ")+name+"='bad'"));q.finish();
    }
    assert(!q.exec("UPDATE [Flag fields] SET A=NULL"));q.finish();
    run("UPDATE [Flag fields] SET A=False,E=True WHERE ID=1");
    assert(dao->member("RecordsAffected",{}).asNumber()==1);
    assert(q.exec("SELECT A,E FROM [Flag fields] WHERE ID=1")&&q.next()&&q.value(0).toInt()==0&&q.value(1).toInt()==-1);q.finish();
    // Schema reconstruction must remain on the internal physical route.
    // The Boolean CHECK clauses must survive unrelated native field edits.
    auto label=table->member("Fields",{VbaValue::string("Label")}).object;
    label->assign("Size",VbaValue::integer(12));assert(label->member("Size",{}).asNumber()==12);
    assert(q.exec("SELECT A,B,C,D,E FROM [Flag fields] WHERE ID=2")&&q.next());
    for(int i=0;i<5;++i)assert(q.value(i).toInt()==(i%2?-1:0));q.finish();
    assert(!q.exec("UPDATE [Flag fields] SET E=2"));q.finish();
    for(const auto* alias:{"BIT","BOOLEAN","LOGICAL","LOGICAL1","YESNO"}) {
        const auto name=QString("Only")+alias,statement="CREATE TABLE "+name+"(Flag "+alias+")";
        assert(compileAccessQuery(statement).managedTable);run(statement);
        auto def=tables->item(name.toStdString()).object,field=def->member("Fields",{VbaValue::string("Flag")}).object;
        assert(field->member("Type",{}).asNumber()==1&&field->member("Size",{}).asNumber()==1);
        run("INSERT INTO "+name+" VALUES(True)");
        assert(q.exec("SELECT Flag FROM "+name)&&q.next()&&q.value(0).toInt()==-1);q.finish();
    }
    for(const auto* invalid:{"CREATE TABLE InvalidFlag(A YESNO(2))","CREATE TABLE InvalidFlag(A BIT); DROP TABLE [Flag fields]","CREATE TABLE InvalidFlag(A LOGICAL,A LONG)"}) {
        int error=0;try{run(invalid);}catch(const VbaRuntimeError& problem){error=problem.number;}assert(error);
        assert(q.exec("SELECT count(*) FROM main.sqlite_schema WHERE name='InvalidFlag'")&&q.next()&&q.value(0).toInt()==0);q.finish();
    }
    auto engine=makeDaoEngine(db);engine->member("BeginTrans",{});run("CREATE TABLE RollbackFlags(A YESNO)");run("INSERT INTO RollbackFlags VALUES(True)");engine->member("Rollback",{});
    assert(q.exec("SELECT count(*) FROM main.sqlite_schema WHERE name='RollbackFlags'")&&q.next()&&q.value(0).toInt()==0);q.finish();
    fail([&]{run(ddl);},3010);
}

void testNativeManagedSqlIndexOptions() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-index-ddl-options");db.setDatabaseName(":memory:");assert(db.open());
    const auto dao=makeDaoDatabase(db),tables=dao->member("TableDefs",{}).object,table=dao->member("CreateTableDef",{VbaValue::string("IndexOptions")}).object;
    for(const auto& [name,type]:std::vector<std::pair<const char*,int>>{{"A",4},{"B",4},{"Label",10},{"Payload",11}}){auto f=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(type),VbaValue::integer(type==10?20:0)}).object;table->member("Fields",{}).object->member("Append",{VbaValue::reference(f)});}
    tables->member("Append",{VbaValue::reference(table)});QSqlQuery q(db);assert(q.exec("INSERT INTO IndexOptions VALUES(1,10,'x',X'00FF'),(1,20,NULL,X'01'),(2,10,'z',X'02')"));q.finish();
    const auto run=[&](const char* command){dao->member("Execute",{VbaValue::string(command),VbaValue::integer(128)});assert(dao->member("RecordsAffected",{}).asNumber()==0);};
    const auto fail=[](const auto& operation,int expected){int actual=0;try{operation();}catch(const VbaRuntimeError& error){actual=error.number;}assert(actual&&(!expected||actual==expected));};
    const auto indexes=[&]{return dao->member("TableDefs",{VbaValue::string("IndexOptions")}).object->member("Indexes",{}).object;};
    const auto index=[&](const char* name){return indexes()->member("Item",{VbaValue::string(name)}).object;};
    const auto count=[&]{return indexes()->member("Count",{}).asNumber();};
    const auto notNull=[&](const QString& name){assert(q.exec("PRAGMA main.table_info(IndexOptions)"));bool found=false,required=false;while(q.next())if(q.value(1).toString()==name){found=true;required=q.value(3).toBool();}q.finish();assert(found);return required;};
    run("CREATE INDEX CompositeOrder ON IndexOptions (A DESC,B ASC)");assert(count()==1);
    auto order=index("CompositeOrder");assert(!order->member("Unique",{}).truthy()&&!order->member("Required",{}).truthy()&&!order->member("IgnoreNulls",{}).truthy());
    assert(order->member("Fields",{VbaValue::integer(0)}).object->member("Name",{}).asText()=="A"&&order->member("Fields",{VbaValue::integer(0)}).object->member("Attributes",{}).asNumber()==1);
    fail([&]{run("CREATE UNIQUE INDEX UnknownNullable ON IndexOptions (A,B)");},3251);
    fail([&]{run("CREATE INDEX DuplicatePrimary ON IndexOptions (A) WITH PRIMARY");},3022);assert(count()==1&&!notNull("A"));
    auto primary=dao->member("CreateQueryDef",{VbaValue::string("Create composite primary"),VbaValue::string("CREATE INDEX CompositePrimary ON IndexOptions (A,B) WITH PRIMARY; ")}).object;assert(primary->member("Type",{}).asNumber()==96);primary->member("Execute",{});assert(primary->member("RecordsAffected",{}).asNumber()==0);
    auto pk=index("CompositePrimary");assert(pk->member("Primary",{}).truthy()&&pk->member("Unique",{}).truthy()&&pk->member("Required",{}).truthy());assert(notNull("A")&&notNull("B"));
    assert(q.exec("PRAGMA main.table_info(IndexOptions)"));int primaryKeys=0;while(q.next())if(q.value(5).toInt()>0)++primaryKeys;assert(primaryKeys==2);q.finish();
    fail([&]{run("CREATE INDEX SecondPrimary ON IndexOptions (B) WITH PRIMARY");},3283);
    fail([&]{run("CREATE UNIQUE INDEX Labels ON IndexOptions (Label) WITH DISALLOW NULL");},3314);assert(!notNull("Label")&&count()==2);
    assert(q.exec("UPDATE IndexOptions SET Label='y' WHERE A=1 AND B=20"));q.finish();
    auto engine=makeDaoEngine(db);engine->member("BeginTrans",{});fail([&]{run("CREATE UNIQUE INDEX Labels ON IndexOptions (Label) WITH DISALLOW NULL");},3251);engine->member("Rollback",{});assert(!notNull("Label")&&count()==2);
    Host host(db);const auto result=executeVbaProcedure(R"VBA(Sub Run()
CurrentDb.Execute "CREATE UNIQUE INDEX Labels ON IndexOptions (Label) WITH DISALLOW NULL", dbFailOnError
If Not CurrentDb.TableDefs("IndexOptions").Indexes("Labels").Required Then Err.Raise 5
End Sub)VBA","Run",host);assert(result.status==VbaExecutionStatus::Completed);
    auto labels=index("Labels");assert(labels->member("Required",{}).truthy()&&labels->member("Unique",{}).truthy()&&!labels->member("IgnoreNulls",{}).truthy()&&notNull("Label"));
    assert(!q.exec("INSERT INTO IndexOptions VALUES(5,6,NULL,X'03')"));q.finish();assert(!q.exec("INSERT INTO IndexOptions VALUES(5,6,'x',X'03')"));q.finish();
    run("CREATE UNIQUE INDEX OrdinaryUnique ON IndexOptions (A,B)");assert(index("OrdinaryUnique")->member("Unique",{}).truthy());assert(count()==4);
    run("DROP INDEX OrdinaryUnique ON IndexOptions");run("DROP INDEX Labels ON IndexOptions");assert(!notNull("Label"));
    run("DROP INDEX CompositePrimary ON IndexOptions");assert(!notNull("A")&&!notNull("B"));run("DROP INDEX CompositeOrder ON IndexOptions");assert(count()==0);
    assert(q.exec("SELECT A,B,Label,Payload FROM IndexOptions ORDER BY rowid")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toInt()==10&&q.value(2).toString()=="x"&&q.value(3).toByteArray()==QByteArray::fromHex("00ff")&&q.next()&&q.value(2).toString()=="y"&&q.next()&&q.value(2).toString()=="z"&&!q.next());q.finish();
    assert(q.exec("INSERT INTO IndexOptions VALUES(NULL,NULL,NULL,NULL)"));q.finish();assert(q.exec("SELECT count(*) FROM IndexOptions")&&q.next()&&q.value(0).toInt()==4);q.finish();
}

void testNativeIgnoreNullsSqlDdl() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-ignore-nulls-ddl");db.setDatabaseName(":memory:");assert(db.open());
    const auto dao=makeDaoDatabase(db),tables=dao->member("TableDefs",{}).object,table=dao->member("CreateTableDef",{VbaValue::string("DDL index rows")}).object;
    for(const auto& [name,type]:std::vector<std::pair<const char*,int>>{{"ID",4},{"Maybe number",4},{"Maybe label",10}}){auto f=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(type),VbaValue::integer(type==10?20:0)}).object;f->assign("Required",VbaValue::logical(std::string(name)=="ID"));if(type==10)f->assign("AllowZeroLength",VbaValue::logical(true));table->member("Fields",{}).object->member("Append",{VbaValue::reference(f)});}
    auto primary=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;primary->assign("Primary",VbaValue::logical(true));primary->member("Fields",{}).object->member("Append",{primary->member("CreateField",{VbaValue::string("ID")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(primary)});tables->member("Append",{VbaValue::reference(table)});
    QSqlQuery q(db);assert(q.exec("INSERT INTO [DDL index rows] VALUES(1,NULL,'a'),(2,0,NULL),(3,-2,''),(4,0,'z')"));q.finish();
    const auto run=[&](const char* command){dao->member("Execute",{VbaValue::string(command),VbaValue::integer(128)});assert(dao->member("RecordsAffected",{}).asNumber()==0);};
    const auto fail=[](const auto& operation,int expected){int actual=0;try{operation();}catch(const VbaRuntimeError& error){actual=error.number;}assert(actual&&(!expected||actual==expected));};
    const auto indexes=[&]{return dao->member("TableDefs",{VbaValue::string("DDL index rows")}).object->member("Indexes",{}).object;};
    const char* numberDdl="/* Access 2003 */ CREATE INDEX [By number] ON [DDL index rows] ([Maybe number] ASC) WITH IGNORE NULL;";
    const auto compiled=compileAccessQuery(numberDdl);assert(compiled.managedIndex&&compiled.daoQueryType==96&&compiled.managedIndex->columns==QStringList{"Maybe number"});
    fail([&]{(void)accessActionSql(db,compiled);},3251);
    run(numberDdl);auto numbers=indexes()->member("Item",{VbaValue::string("By number")}).object;assert(numbers->member("IgnoreNulls",{}).truthy()&&numbers->member("DistinctCount",{}).asNumber()==2);
    const char* textDdl="create index [By label] on [DDL index rows] ([Maybe label]) with ignore null;";
    auto stored=dao->member("CreateQueryDef",{VbaValue::string("SQL create label index"),VbaValue::string(textDdl)}).object;assert(stored->member("Type",{}).asNumber()==96&&stored->member("SQL",{}).asText()==textDdl);stored->member("Execute",{});assert(stored->member("RecordsAffected",{}).asNumber()==0);
    assert(indexes()->member("Item",{VbaValue::string("By label")}).object->member("IgnoreNulls",{}).truthy());
    assert(indexes()->member("Count",{}).asNumber()==3);
    auto rows=dao->member("OpenRecordset",{VbaValue::string("DDL index rows"),VbaValue::integer(1)}).object;rows->assign("Index",VbaValue::string("By number"));assert(rows->member("RecordCount",{}).asNumber()==3);rows->member("Seek",{VbaValue::string("="),VbaValue::integer(0)});assert(!rows->member("NoMatch",{}).truthy()&&rows->item("Maybe number").asNumber()==0);
    fail([&]{run("DROP INDEX [By number] ON [DDL index rows]");},3211);rows->assign("Index",VbaValue::string("By label"));rows->member("Seek",{VbaValue::string("="),VbaValue::string("")});assert(rows->item("ID").asNumber()==3);rows->member("Close",{});
    assert(q.exec(R"SQL(SELECT COUNT(*) FROM "DDL index rows" INDEXED BY "DDL index rows_By number" WHERE "Maybe number" IS NOT NULL)SQL")&&q.next()&&q.value(0).toInt()==3);q.finish();
    for(const auto* unsupported:{"CREATE UNIQUE INDEX Bad ON [DDL index rows] ([Maybe number]) WITH IGNORE NULL","CREATE INDEX Bad ON [DDL index rows] ([Maybe number] DESC) WITH IGNORE NULL","CREATE INDEX Bad ON [DDL index rows] ([Maybe number],[Maybe label]) WITH IGNORE NULL","CREATE INDEX Bad ON [DDL index rows] (ID) WITH IGNORE NULL","CREATE INDEX Bad ON [DDL index rows] ([Maybe number]) WITH IGNORE NULL; DROP TABLE [DDL index rows]"})fail([&]{run(unsupported);},3251);
    assert(compileAccessQuery("CREATE INDEX X ON [DDL index rows] ([Maybe number]) WITH DISALLOW NULL").managedIndex->mode==AccessManagedIndexDeclaration::Mode::DisallowNull);
    fail([&]{run("CREATE INDEX X ON [DDL index rows] ([Maybe number]) WITH DISALLOW NULL");},3314);
    fail([&]{run(numberDdl);},3191);fail([&]{run("CREATE INDEX OtherPrimary ON [DDL index rows] (ID) WITH PRIMARY");},3283);
    assert(indexes()->member("Count",{}).asNumber()==3);
    // The logical name is scoped to the table; a conflicting physical
    // index on another table cannot leave an orphaned logical definition.
    assert(q.exec("CREATE TABLE LegacyIndexRows(v INTEGER)"));q.finish();assert(q.exec(R"SQL(CREATE INDEX "DDL index rows_Collision" ON LegacyIndexRows(v))SQL"));q.finish();
    fail([&]{run("CREATE INDEX Collision ON [DDL index rows] ([Maybe number]) WITH IGNORE NULL");},0);assert(indexes()->member("Count",{}).asNumber()==3);
    assert(q.exec(R"SQL(SELECT tbl_name FROM sqlite_schema WHERE name='DDL index rows_Collision')SQL")&&q.next()&&q.value(0).toString()=="LegacyIndexRows");q.finish();
    fail([&]{run("CREATE INDEX RawIgnore ON LegacyIndexRows(v) WITH IGNORE NULL");},3251);run("CREATE INDEX LegacyPlain ON LegacyIndexRows(v)");assert(q.exec("PRAGMA index_list(LegacyIndexRows)"));bool plain=false;while(q.next())if(q.value(1).toString()=="LegacyPlain")plain=!q.value(4).toBool();q.finish();assert(plain);
    auto engine=makeDaoEngine(db);engine->member("BeginTrans",{});run("CREATE INDEX TemporaryIndex ON [DDL index rows] ([Maybe number]) WITH IGNORE NULL");assert(indexes()->member("Count",{}).asNumber()==4);engine->member("Rollback",{});assert(indexes()->member("Count",{}).asNumber()==3);
    const auto drop=dao->member("CreateQueryDef",{VbaValue::string("SQL drop label index"),VbaValue::string("DROP INDEX [By label] ON [DDL index rows];")}).object;assert(drop->member("Type",{}).asNumber()==96);drop->member("Execute",{});assert(drop->member("RecordsAffected",{}).asNumber()==0);run("DROP INDEX [By number] ON [DDL index rows]");assert(indexes()->member("Count",{}).asNumber()==1);
    assert(q.exec("SELECT COUNT(*) FROM [DDL index rows]")&&q.next()&&q.value(0).toInt()==4);q.finish();
    Host host(db);const auto result=executeVbaProcedure(R"VBA(Sub Run()
CurrentDb.Execute "CREATE INDEX [By VBA] ON [DDL index rows] ([Maybe number]) WITH IGNORE NULL", dbFailOnError
If Not CurrentDb.TableDefs("DDL index rows").Indexes("By VBA").IgnoreNulls Then Err.Raise 5
CurrentDb.Execute "DROP INDEX [By VBA] ON [DDL index rows]", dbFailOnError
End Sub)VBA","Run",host);assert(result.status==VbaExecutionStatus::Completed);
    assert(indexes()->member("Count",{}).asNumber()==1);
}

void testNativeIgnoreNullsIndex() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-ignore-nulls-index");db.setDatabaseName(":memory:");assert(db.open());
    const auto dao=makeDaoDatabase(db),tables=dao->member("TableDefs",{}).object,table=dao->member("CreateTableDef",{VbaValue::string("IgnoreRows")}).object;
    for(const auto& [name,type]:std::vector<std::pair<const char*,int>>{{"ID",4},{"N",4},{"Label",10}}){auto f=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(type),VbaValue::integer(type==10?20:0)}).object;f->assign("Required",VbaValue::logical(std::string(name)=="ID"));if(type==10)f->assign("AllowZeroLength",VbaValue::logical(true));table->member("Fields",{}).object->member("Append",{VbaValue::reference(f)});}
    auto primary=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;primary->assign("Primary",VbaValue::logical(true));primary->member("Fields",{}).object->member("Append",{primary->member("CreateField",{VbaValue::string("ID")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(primary)});
    const auto builder=[&](const std::shared_ptr<VbaObject>& owner,const char* name,QStringList fields,bool unique=false,bool desc=false){auto i=owner->member("CreateIndex",{VbaValue::string(name)}).object;i->assign("IgnoreNulls",VbaValue::logical(true));i->assign("Unique",VbaValue::logical(unique));for(const auto& n:fields){auto f=i->member("CreateField",{VbaValue::string(n.toStdString())}).object;if(desc)f->assign("Attributes",VbaValue::longInteger(1));i->member("Fields",{}).object->member("Append",{VbaValue::reference(f)});}return i;};
    const auto append=[&](const auto& owner,const auto& i){owner->member("Indexes",{}).object->member("Append",{VbaValue::reference(i)});};
    auto n=builder(table,"ByN",{"N"});assert(n->member("IgnoreNulls",{}).truthy());append(table,n);tables->member("Append",{VbaValue::reference(table)});assert(n->member("IgnoreNulls",{}).truthy());
    const auto current=[&](const char* name){return dao->member("TableDefs",{VbaValue::string(name)}).object;};
    const auto index=[&](const char* name,const char* i){return current(name)->member("Indexes",{VbaValue::string(i)}).object;};
    const auto fail=[](const auto& operation,int expected){int actual=0;try{operation();}catch(const VbaRuntimeError& error){actual=error.number;}assert(actual==expected);};
    fail([&]{append(current("IgnoreRows"),builder(current("IgnoreRows"),"BadMulti",{"N","Label"}));},3251);
    fail([&]{append(current("IgnoreRows"),builder(current("IgnoreRows"),"BadUnique",{"N"},true));},3251);
    fail([&]{append(current("IgnoreRows"),builder(current("IgnoreRows"),"BadDesc",{"N"},false,true));},3251);
    auto label=builder(current("IgnoreRows"),"ByLabel",{"Label"});append(current("IgnoreRows"),label);assert(label->member("IgnoreNulls",{}).truthy());
    assert(current("IgnoreRows")->member("Indexes",{}).object->member("Count",{}).asNumber()==3);
    QSqlQuery q(db);assert(q.exec("INSERT INTO IgnoreRows VALUES(1,NULL,'a'),(2,5,NULL),(3,-2,'z'),(4,5,'')"));q.finish();
    const auto null=VbaValue{},eq=VbaValue::string("="),gt=VbaValue::string(">");
    auto rows=dao->member("OpenRecordset",{VbaValue::string("IgnoreRows"),VbaValue::integer(1)}).object;
    rows->member("AddNew",{});rows->assignItem("ID",VbaValue::integer(5));rows->assignItem("Label",VbaValue::string("b"));rows->member("Update",{});const auto hidden=rows->member("LastModified",{});rows->assign("Bookmark",hidden);assert(rows->item("N").kind==VbaValue::Kind::Null);
    assert(index("IgnoreRows","ByN")->member("DistinctCount",{}).asNumber()==2);assert(index("IgnoreRows","ByLabel")->member("DistinctCount",{}).asNumber()==4);
    rows->assign("Index",VbaValue::string("ByN"));assert(rows->member("RecordCount",{}).asNumber()==3);rows->member("MoveFirst",{});assert(rows->item("ID").asNumber()==3);
    rows->member("Seek",{eq,null});assert(rows->member("NoMatch",{}).truthy());rows->member("Seek",{gt,null});assert(!rows->member("NoMatch",{}).truthy()&&rows->item("ID").asNumber()==3);
    fail([&]{rows->assign("Bookmark",hidden);},3159);
    rows->member("Edit",{});rows->assignItem("N",null);fail([&]{rows->member("Update",{});},3251);rows->member("CancelUpdate",{});assert(rows->item("N").asNumber()==-2);
    rows->member("AddNew",{});rows->assignItem("ID",VbaValue::integer(6));fail([&]{rows->member("Update",{});},3251);rows->member("CancelUpdate",{});
    rows->assign("Index",VbaValue::string("ByLabel"));assert(rows->member("RecordCount",{}).asNumber()==4);rows->member("Seek",{eq,VbaValue::string("")});assert(rows->item("ID").asNumber()==4);
    auto clone=rows->member("Clone",{}).object;clone->member("Seek",{eq,VbaValue::string("a")});assert(clone->item("ID").asNumber()==1&&rows->item("ID").asNumber()==4);clone->member("Close",{});
    rows->assign("Index",VbaValue::string(""));assert(rows->member("RecordCount",{}).asNumber()==5);rows->assign("Bookmark",rows->member("LastModified",{}));assert(rows->item("ID").asNumber()==5);
    rows->assign("Index",VbaValue::string("ByN"));rows->member("AddNew",{});rows->assignItem("ID",VbaValue::integer(6));rows->assignItem("N",VbaValue::integer(9));rows->member("Update",{});rows->member("Seek",{eq,VbaValue::integer(9)});assert(rows->item("ID").asNumber()==6);rows->member("Delete",{});rows->member("Close",{});
    assert(q.exec("SELECT COUNT(*) FROM IgnoreRows INDEXED BY IgnoreRows_ByN WHERE N IS NOT NULL")&&q.next()&&q.value(0).toInt()==3);q.finish();
    auto renamed=index("IgnoreRows","ByN");renamed->assign("Name",VbaValue::string("NWithoutNull"));assert(renamed->member("IgnoreNulls",{}).truthy());
    updateNativeFieldProperties(db,"IgnoreRows","N",{{"DefaultValue",VbaValue::string("7")}});assert(index("IgnoreRows","NWithoutNull")->member("IgnoreNulls",{}).truthy());
    assert(copyNativeTable(db,"IgnoreRows","IgnoreCopy")=="IgnoreCopy");assert(index("IgnoreCopy","NWithoutNull")->member("DistinctCount",{}).asNumber()==2);
    current("IgnoreCopy")->assign("Name",VbaValue::string("IgnoreRenamed"));assert(index("IgnoreRenamed","NWithoutNull")->member("IgnoreNulls",{}).truthy());
    assert(q.exec("SELECT COUNT(*) FROM IgnoreRenamed INDEXED BY IgnoreRenamed_NWithoutNull WHERE N IS NOT NULL")&&q.next()&&q.value(0).toInt()==3);q.finish();
    // Partial predicate cannot be substituted with a superficially similar index.
    assert(q.exec("DROP INDEX IgnoreRenamed_NWithoutNull"));q.finish();assert(q.exec("CREATE INDEX IgnoreRenamed_NWithoutNull ON IgnoreRenamed(N ASC) WHERE N>0"));q.finish();
    fail([&]{(void)current("IgnoreRenamed")->member("Indexes",{}).object->member("Count",{});},3251);
    assert(q.exec("DROP INDEX IgnoreRenamed_NWithoutNull"));q.finish();assert(q.exec(R"SQL(CREATE INDEX "IgnoreRenamed_NWithoutNull" ON "IgnoreRenamed" ("N" ASC) WHERE "N" IS NOT NULL)SQL"));q.finish();
    current("IgnoreRenamed")->member("Indexes",{}).object->member("Delete",{VbaValue::string("NWithoutNull")});assert(current("IgnoreRenamed")->member("Indexes",{}).object->member("Count",{}).asNumber()==2);
    assert(q.exec("SELECT COUNT(*) FROM IgnoreRenamed")&&q.next()&&q.value(0).toInt()==5);q.finish();
    Host host(db);const auto result=executeVbaProcedure(R"VBA(Sub Run()
Dim rs As DAO.Recordset
Set rs=CurrentDb.OpenRecordset("IgnoreRows",dbOpenTable)
rs.Index="NWithoutNull"
rs.Seek ">",Null
If rs.NoMatch Or rs!N<>-2 Then Err.Raise 5
rs.Close
End Sub)VBA","Run",host);assert(result.status==VbaExecutionStatus::Completed);
}

void testNativeNullableScalarIndexSeek() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-nullable-scalar-seek");db.setDatabaseName(":memory:");assert(db.open());
    const auto dao=makeDaoDatabase(db),table=dao->member("CreateTableDef",{VbaValue::string("ScalarSeek")}).object;
    for(const auto& [name,type]:std::vector<std::pair<const char*,int>>{{"ID",4},{"Stamp",8},{"Money",5},{"FloatKey",6},{"DoubleKey",7}}){
        auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(type)}).object;
        field->assign("Required",VbaValue::logical(type==4));table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    }
    const auto index=[&](const char* name,QStringList fields,bool primary=false,bool unique=false,bool desc=false){
        auto value=table->member("CreateIndex",{VbaValue::string(name)}).object;
        if(primary)value->assign("Primary",VbaValue::logical(true));if(unique)value->assign("Unique",VbaValue::logical(true));
        for(const auto& n:fields){auto field=value->member("CreateField",{VbaValue::string(n.toStdString())}).object;if(desc)field->assign("Attributes",VbaValue::longInteger(1));value->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});}
        table->member("Indexes",{}).object->member("Append",{VbaValue::reference(value)});
    };
    index("PrimaryKey",{"ID"},true);index("DateMoney",{"Stamp","Money"});index("SingleDouble",{"FloatKey","DoubleKey"});index("MoneyOnly",{"Money"});
    index("UniqueDate",{"Stamp","ID"},false,true);index("DescendingDouble",{"DoubleKey"},false,false,true);
    dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    const auto null=VbaValue{},eq=VbaValue::string("="),gt=VbaValue::string(">"),lt=VbaValue::string("<"),date1=qtFieldValue("2026-11-08 12:00:00","DATETIME"),date2=qtFieldValue("2026-11-09 00:00:00","DATETIME");
    const auto minus=VbaValue::currency(-23456),plus=VbaValue::currency(12345),small=VbaValue::numeric(-0.2),large=VbaValue::numeric(0.1),dbl=VbaValue::numeric(9.8765432101234);
    const auto rows=dao->member("OpenRecordset",{VbaValue::string("ScalarSeek"),VbaValue::integer(1)}).object;
    const std::vector<std::vector<VbaValue>> cells{{null,null,null,null},{null,minus,null,dbl},{date1,null,small,null},{date1,plus,small,dbl},{date2,minus,large,VbaValue::numeric(-0.5)}};
    for(std::size_t n=0;n<cells.size();++n){rows->member("AddNew",{});rows->assignItem("ID",VbaValue::integer(static_cast<int>(n+1)));for(std::size_t f=0;f<4;++f)rows->assignItem(std::array<const char*,4>{"Stamp","Money","FloatKey","DoubleKey"}[f],cells[n][f]);rows->member("Update",{});}
    const auto seek=[&](std::vector<VbaValue> args,int id){rows->member("Seek",args);assert(!rows->member("NoMatch",{}).truthy()&&rows->item("ID").asNumber()==id);};
    const auto fail=[](const auto& operation,int expected){int actual=0;try{operation();}catch(const VbaRuntimeError& error){actual=error.number;}assert(actual==expected);};
    rows->assign("Index",VbaValue::string("DateMoney"));seek({eq,null},1);seek({eq,null,minus},2);seek({eq,date1},3);seek({eq,date1,plus},4);seek({lt,date1,plus},3);seek({gt,date1,null},4);seek({eq,date2,minus},5);
    assert(rows->item("Money").currencyUnits==-23456&&rows->item("Stamp").kind==VbaValue::Kind::Date);
    fail([&]{rows->member("Seek",{eq,VbaValue::string("2026-11-09"),minus});},13);assert(rows->item("ID").asNumber()==5);
    fail([&]{rows->assign("Index",VbaValue::string("UniqueDate"));},3251);assert(rows->member("Index",{}).asText()=="DateMoney");
    rows->assign("Index",VbaValue::string("SingleDouble"));seek({eq,null,null},1);seek({eq,null,dbl},2);seek({eq,small},3);seek({eq,small,dbl},4);seek({gt,small,dbl},5);
    assert(rows->item("FloatKey").numericType==VbaValue::NumericType::Single&&rows->item("DoubleKey").asNumber()==-0.5);
    fail([&]{rows->assign("Index",VbaValue::string("DescendingDouble"));},3251);assert(rows->item("ID").asNumber()==5);
    auto clone=rows->member("Clone",{}).object;clone->member("Seek",{eq,small,null});assert(clone->item("ID").asNumber()==3&&rows->item("ID").asNumber()==5);clone->member("Close",{});
    seek({eq,small,dbl},4);rows->member("Edit",{});rows->assignItem("DoubleKey",null);rows->assignItem("FloatKey",large);rows->member("Update",{});seek({eq,large},4);
    rows->member("Requery",{});seek({eq,large,null},4);rows->member("Close",{});
    // Reject malformed native values even if a raw writer temporarily
    // disabled the physical constraints and later turned them back on.
    QSqlQuery q(db);assert(q.exec("PRAGMA ignore_check_constraints=ON"));q.finish();
    assert(q.exec("UPDATE ScalarSeek SET FloatKey=0.1 WHERE ID=3"));q.finish();
    auto probe=dao->member("OpenRecordset",{VbaValue::string("ScalarSeek"),VbaValue::integer(1)}).object;
    fail([&]{probe->assign("Index",VbaValue::string("SingleDouble"));},3251);probe->member("Close",{});
    assert(q.exec("PRAGMA ignore_check_constraints=OFF"));q.finish();probe=dao->member("OpenRecordset",{VbaValue::string("ScalarSeek"),VbaValue::integer(1)}).object;
    fail([&]{probe->assign("Index",VbaValue::string("SingleDouble"));},3251);probe->member("Close",{});
    assert(q.prepare("UPDATE ScalarSeek SET FloatKey=? WHERE ID=3"));q.addBindValue(static_cast<double>(-0.2f));assert(q.exec());q.finish();
    probe=dao->member("OpenRecordset",{VbaValue::string("ScalarSeek"),VbaValue::integer(1)}).object;probe->assign("Index",VbaValue::string("SingleDouble"));probe->member("Seek",{eq,small,null});assert(probe->item("ID").asNumber()==3);probe->member("Close",{});
    Host host(db);const auto result=executeVbaProcedure("Sub Run()\nDim rs As DAO.Recordset\nSet rs=CurrentDb.OpenRecordset(\"ScalarSeek\",dbOpenTable)\nrs.Index=\"DateMoney\"\nrs.Seek Comparison:=\"=\",Key1:=#2026-11-08 12:00:00#\nIf rs.NoMatch Or rs!ID<>3 Then Err.Raise 5\nrs.Close\nEnd Sub","Run",host);assert(result.status==VbaExecutionStatus::Completed);
    assert(q.exec("SELECT COUNT(*) FROM ScalarSeek")&&q.next()&&q.value(0).toInt()==5);q.finish();
}

void testNativeDecimalRelations() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-decimal-relations");db.setDatabaseName(":memory:");assert(db.open());
    auto dao=makeDaoDatabase(db);QSqlQuery q(db);assert(q.exec("PRAGMA foreign_keys=ON"));q.finish();
    const auto build=[&](const char* name,int scale,bool unique){
        auto table=dao->member("CreateTableDef",{VbaValue::string(name)}).object;
        appendDesignerDecimalField(table,"KeyValue",28,scale,unique);
        table->member("Fields",{}).object->member("Append",{table->member("CreateField",{VbaValue::string("Payload"),VbaValue::integer(11)})});
        if(unique){auto index=table->member("CreateIndex",{VbaValue::string("UniqueKey")}).object;index->assign("Unique",VbaValue::logical(true));index->member("Fields",{}).object->member("Append",{index->member("CreateField",{VbaValue::string("KeyValue")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});}
        dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    };
    build("DecimalParent",4,true);build("DecimalChild",4,false);build("DecimalWrongShape",5,false);build("DecimalUniqueChild",4,true);
    const auto low=sqlDecimalFieldValue(decimalLiteral("9007199254740993.0001"),28,4),high=sqlDecimalFieldValue(decimalLiteral("9007199254740993.0002"),28,4),orphan=sqlDecimalFieldValue(decimalLiteral("9007199254740993.0003"),28,4),negative=sqlDecimalFieldValue(decimalLiteral("-9007199254740993.0001"),28,4);
    const auto insert=[&](const QString& name,const QVariant& value){assert(q.prepare("INSERT INTO "+name+"(KeyValue,Payload) VALUES(?,?)"));q.addBindValue(value);q.addBindValue(QByteArray::fromHex("0001ff"));const bool ok=q.exec();q.finish();return ok;};
    const auto error=[](const auto& operation,int expected){int actual=0;try{operation();}catch(const VbaRuntimeError& failure){actual=failure.number;}assert(actual==expected);};
    const auto relation=[&](const char* name,const char* child,int flags){auto r=dao->member("CreateRelation",{VbaValue::string(name),VbaValue::string("DecimalParent"),VbaValue::string(child),VbaValue::longInteger(flags)}).object;auto field=r->member("CreateField",{VbaValue::string("KeyValue")}).object;field->assign("ForeignName",VbaValue::string("KeyValue"));r->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});return r;};
    const auto append=[&](const auto& r){dao->member("Relations",{}).object->member("Append",{VbaValue::reference(r)});};
    const auto remove=[&](const char* name){dao->member("Relations",{}).object->member("Delete",{VbaValue::string(name)});};
    assert(nativeFieldHasExactDecimalRelationStorage(db,"DecimalParent","KeyValue"));
    assert(insert("DecimalParent",low)&&insert("DecimalParent",high)&&insert("DecimalChild",low)&&insert("DecimalChild",high)&&insert("DecimalChild",QVariant{}));
    error([&]{append(relation("WrongShape","DecimalWrongShape",256|4096));},3251);
    auto mapping=relation("DecimalMapping","DecimalChild",256|4096);
    assert(insert("DecimalChild",orphan));error([&]{append(mapping);},3251);
    assert(q.exec("PRAGMA foreign_key_list(DecimalChild)")&&!q.next());q.finish();
    assert(q.prepare("DELETE FROM DecimalChild WHERE KeyValue=?"));q.addBindValue(orphan);assert(q.exec()&&q.numRowsAffected()==1);q.finish();
    assert(q.exec("PRAGMA ignore_check_constraints=ON"));q.finish();error([&]{append(mapping);},3251);
    assert(q.exec("PRAGMA ignore_check_constraints=OFF"));q.finish();
    assert(q.exec("CREATE TEMP TABLE DecimalParent(KeyValue BLOB)"));q.finish();error([&]{append(mapping);},3251);assert(q.exec("DROP TABLE temp.DecimalParent"));q.finish();
    append(mapping);assert(!insert("DecimalChild",orphan));
    assert(q.exec("PRAGMA foreign_key_list(DecimalChild)")&&q.next()&&q.value(2).toString()=="DecimalParent"&&q.value(5).toString()=="CASCADE"&&q.value(6).toString()=="CASCADE");q.finish();
    assert(q.prepare("UPDATE DecimalParent SET KeyValue=? WHERE KeyValue=?"));q.addBindValue(negative);q.addBindValue(low);assert(q.exec()&&q.numRowsAffected()==1);q.finish();
    assert(q.exec("SELECT KeyValue,Payload FROM DecimalChild ORDER BY rowid")&&q.next()&&q.value(0)==negative&&q.value(1).toByteArray()==QByteArray::fromHex("0001ff")&&q.next()&&q.value(0)==high&&q.next()&&q.value(0).isNull()&&!q.next());q.finish();
    assert(q.prepare("DELETE FROM DecimalParent WHERE KeyValue=?"));q.addBindValue(negative);assert(q.exec());q.finish();
    assert(q.exec("SELECT KeyValue FROM DecimalChild ORDER BY rowid")&&q.next()&&q.value(0)==high&&q.next()&&q.value(0).isNull()&&!q.next());q.finish();
    error([&]{changeNativeDecimalFieldShape(db,"DecimalChild","KeyValue",28,5);},3251);
    remove("DecimalMapping");assert(insert("DecimalChild",orphan));
    assert(insert("DecimalUniqueChild",high));append(relation("DecimalOneToOne","DecimalUniqueChild",1|256|4096));assert(!insert("DecimalUniqueChild",high)&&!insert("DecimalUniqueChild",orphan));
    assert(dao->member("Relations",{}).object->member("Count",{}).asNumber()==1);remove("DecimalOneToOne");
    assert(dao->member("Relations",{}).object->member("Count",{}).asNumber()==0);
}

void testNativeDecimalIndexSeek() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-decimal-index-seek");db.setDatabaseName(":memory:");assert(db.open());
    auto dao=makeDaoDatabase(db),table=dao->member("CreateTableDef",{VbaValue::string("DecimalSeek")}).object;
    for(const auto* name:{"id","Payload"}){
        auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(4)}).object;
        field->assign("Required",VbaValue::logical(true));table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    }
    appendDesignerDecimalField(table,"Wide",28,4,true);
    appendDesignerDecimalField(table,"Tiny",28,28,false);
    const auto index=[&](const char* name,QStringList fields,bool primary=false,bool unique=false,bool desc=false){
        auto value=table->member("CreateIndex",{VbaValue::string(name)}).object;
        if(primary)value->assign("Primary",VbaValue::logical(true));
        if(unique)value->assign("Unique",VbaValue::logical(true));
        for(const auto& name:fields){
            auto field=value->member("CreateField",{VbaValue::string(name.toStdString())}).object;
            if(desc)field->assign("Attributes",VbaValue::longInteger(1));
            value->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
        }
        table->member("Indexes",{}).object->member("Append",{VbaValue::reference(value)});
    };
    index("PrimaryKey",{"id"},true);index("ByWide",{"Wide"});index("ByWideTiny",{"Wide","Tiny"});
    index("ByTiny",{"Tiny"});index("DescWide",{"Wide"},false,false,true);
    index("UniqueWideID",{"Wide","id"},false,true);
    index("UniqueTinyID",{"Tiny","id"},false,true);index("DescTiny",{"Tiny"},false,false,true);
    dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    const auto negative2=decimalLiteral("-9007199254740993.0002"),negative1=decimalLiteral("-9007199254740993.0001"),
        high1=decimalLiteral("9007199254740993.0001"),high2=decimalLiteral("9007199254740993.0002"),
        high3=decimalLiteral("9007199254740993.0003"),zero=decimalLiteral("0"),
        tiny1=decimalLiteral("0.0000000000000000000000000001"),tiny2=decimalLiteral("0.0000000000000000000000000002"),
        null=VbaValue{},eq=VbaValue::string("=");
    auto rows=dao->member("OpenRecordset",{VbaValue::string("DecimalSeek")}).object;
    const std::vector<std::pair<VbaValue,VbaValue>> values{{negative2,null},{negative1,tiny1},{zero,null},{high1,null},{high1,tiny1},{high1,tiny2},{high2,tiny2}};
    for(int i=0;i<int(values.size());++i){
        rows->member("AddNew",{});rows->assignItem("id",VbaValue::integer(i+1));rows->assignItem("Payload",VbaValue::integer(i+11));
        rows->assignItem("Wide",values[i].first);rows->assignItem("Tiny",values[i].second);rows->member("Update",{});
    }
    const auto seek=[&](std::vector<VbaValue> args,int id){
        rows->member("Seek",args);assert(!rows->member("NoMatch",{}).truthy()&&rows->item("id").asNumber()==id);
    };
    const auto fail=[](const auto& operation,int expected){int actual=0;try{operation();}catch(const VbaRuntimeError& error){actual=error.number;}assert(actual==expected);};
    rows->assign("Index",VbaValue::string("ByWide"));
    seek({eq,negative2},1);seek({eq,negative1},2);seek({eq,zero},3);
    seek({eq,high2},7);assert(rows->item("Wide").kind==VbaValue::Kind::Decimal&&rows->item("Wide").asText()==high2.asText());
    seek({VbaValue::string(">="),decimalLiteral("9007199254740993.00015")},7);
    seek({VbaValue::string("<"),negative1},1);
    rows->assign("Index",VbaValue::string("ByWideTiny"));
    seek({eq,high1},4);seek({eq,high1,null},4);seek({eq,high1,tiny1},5);seek({eq,high1,tiny2},6);
    seek({VbaValue::string(">"),high1,tiny1},6);seek({VbaValue::string("<"),high1,tiny1},4);
    seek({eq,high1,tiny1},5);
    const auto bookmark=rows->member("Bookmark",{});
    fail([&]{rows->member("Seek",{eq,VbaValue::string(high1.asText()),tiny1});},13);
    fail([&]{rows->member("Seek",{eq,VbaValue::numeric(1),tiny1});},13);
    fail([&]{rows->member("Seek",{eq,null,tiny1});},3251);
    assert(rows->item("id").asNumber()==5);
    auto clone=rows->member("Clone",{}).object;clone->member("Seek",{eq,high1,tiny2});
    assert(clone->item("id").asNumber()==6&&rows->item("id").asNumber()==5);clone->member("Close",{});
    QSqlQuery sql(db);assert(sql.exec("UPDATE DecimalSeek SET Payload=85 WHERE id=5"));sql.finish();
    rows->member("Move",{VbaValue::integer(0)});assert(rows->item("Payload").asNumber()==85&&rows->item("Tiny").asText()==tiny1.asText());
    rows->member("Seek",{eq,high3});assert(rows->member("NoMatch",{}).truthy());
    rows->assign("Bookmark",bookmark);assert(rows->item("id").asNumber()==5);
    rows->member("Edit",{});rows->assignItem("Tiny",tiny2);rows->member("Update",{});
    assert(rows->item("Tiny").asText()==tiny2.asText());
    rows->member("Edit",{});rows->assignItem("Tiny",tiny1);rows->member("Update",{});seek({eq,high1,tiny1},5);
    rows->assign("Index",VbaValue::string("ByTiny"));rows->member("Seek",{eq,null});assert(!rows->member("NoMatch",{}).truthy()&&rows->item("Tiny").kind==VbaValue::Kind::Null);
    rows->member("Seek",{VbaValue::string(">"),null});assert(rows->item("Tiny").asText()==tiny1.asText());
    fail([&]{rows->assign("Index",VbaValue::string("UniqueTinyID"));},3251);
    fail([&]{rows->assign("Index",VbaValue::string("DescTiny"));},3251);
    rows->assign("Index",VbaValue::string("DescWide"));rows->member("MoveFirst",{});assert(rows->item("id").asNumber()==7);
    seek({eq,negative1},2);fail([&]{rows->member("Seek",{VbaValue::string(">"),negative2});},3251);
    rows->assign("Index",VbaValue::string("UniqueWideID"));seek({eq,high1,VbaValue::integer(6)},6);
    // Disabled constraints must not authorize lookup on a stale proof.
    assert(sql.exec("PRAGMA ignore_check_constraints=ON"));sql.finish();
    fail([&]{rows->member("Seek",{eq,high1,VbaValue::integer(4)});},3251);
    assert(rows->item("id").asNumber()==6);
    assert(sql.exec("PRAGMA ignore_check_constraints=OFF"));sql.finish();
    rows->member("Requery",{});seek({eq,high1,VbaValue::integer(4)},4);rows->member("Close",{});
    Host host(db);const auto result=executeVbaProcedure(
        "Sub Run()\nDim rs As DAO.Recordset\nSet rs=CurrentDb.OpenRecordset(\"DecimalSeek\",dbOpenTable)\nrs.Index=\"ByWideTiny\"\nrs.Seek Comparison:=\"=\",Key1:=CDec(\"9007199254740993.0001\"),Key2:=CDec(\"0.0000000000000000000000000001\")\nIf rs.NoMatch Or rs!id<>5 Then Err.Raise 5\nrs.Close\nEnd Sub","Run",host);
    assert(result.status==VbaExecutionStatus::Completed);
    // Real corrupted cells, even after checking is re-enabled, cannot
    // enter an indexed snapshot. Restore the exact previous raw bytes.
    assert(sql.exec("SELECT Wide FROM DecimalSeek WHERE id=2")&&sql.next());const auto original=sql.value(0);sql.finish();
    for(const auto& invalid:{QVariant(QByteArray("bad")),sqlDecimalFieldValue(tiny1,28,28)}){
        assert(sql.exec("PRAGMA ignore_check_constraints=ON"));sql.finish();
        assert(sql.prepare("UPDATE DecimalSeek SET Wide=? WHERE id=2"));sql.addBindValue(invalid);assert(sql.exec());sql.finish();
        assert(sql.exec("PRAGMA ignore_check_constraints=OFF"));sql.finish();
        auto probe=dao->member("OpenRecordset",{VbaValue::string("DecimalSeek")}).object;
        fail([&]{probe->assign("Index",VbaValue::string("ByWide"));},3251);probe->member("Close",{});
        assert(sql.prepare("UPDATE DecimalSeek SET Wide=? WHERE id=2"));sql.addBindValue(original);assert(sql.exec());sql.finish();
    }
    auto restored=dao->member("OpenRecordset",{VbaValue::string("DecimalSeek")}).object;
    restored->assign("Index",VbaValue::string("ByWide"));restored->member("Seek",{eq,negative1});assert(restored->item("id").asNumber()==2);restored->member("Close",{});
    assert(sql.exec("SELECT id,Wide,Tiny,Payload FROM DecimalSeek ORDER BY id"));
    for(int i=0;i<int(values.size());++i){
        assert(sql.next()&&sql.value(0).toInt()==i+1&&sql.value(1)==sqlDecimalFieldValue(values[i].first,28,4)&&
               (values[i].second.kind==VbaValue::Kind::Null?sql.value(2).isNull():sql.value(2)==sqlDecimalFieldValue(values[i].second,28,28))&&
               sql.value(3).toInt()==(i==4?85:i+11));
    }
    assert(!sql.next());sql.finish();
}

void testNativeNumericTypeChanges() {
    using linaccess::VbaValue;auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-numeric-type-changes");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);auto database=linaccess::makeDaoDatabase(db);auto table=database->member("CreateTableDef",{VbaValue::string("NumberTypes")}).object;auto id=table->member("CreateField",{VbaValue::string("ID"),VbaValue::integer(4)}).object;id->assign("Attributes",VbaValue::longInteger(16));table->member("Fields",{}).object->member("Append",{VbaValue::reference(id)});auto field=table->member("CreateField",{VbaValue::string("Measured"),VbaValue::integer(4)}).object;field->assign("DefaultValue",VbaValue::string("7"));field->assign("ValidationRule",VbaValue::string(">=0 Or Is Null"));field->assign("ValidationText",VbaValue::string("Nicht negativ"));table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});auto index=table->member("CreateIndex",{VbaValue::string("MeasuredIndex")}).object;index->member("Fields",{}).object->member("Append",{index->member("CreateField",{VbaValue::string("Measured")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});database->member("Execute",{VbaValue::string("INSERT INTO NumberTypes DEFAULT VALUES")});database->member("Execute",{VbaValue::string("INSERT INTO NumberTypes(Measured) VALUES(NULL)")});
    const auto error=[](const std::function<void()>& operation,int expected) {int number=0;try {operation();}catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;}assert(number==expected);};error([&] {field->assign("Type",VbaValue::integer(7));},383);error([&] {linaccess::changeNativeNumericFieldType(db,"NumberTypes","ID",7);},3251);auto rows=database->member("OpenRecordset",{VbaValue::string("NumberTypes")}).object;linaccess::changeNativeNumericFieldType(db,"NumberTypes","Measured",7);error([&] {(void)rows->item("Measured");},3420);rows->member("Requery",{});assert(rows->member("Fields",{VbaValue::string("Measured")}).object->member("Type",{}).asNumber()==7 && rows->item("Measured").asNumber()==7);rows->member("Close",{});assert(sql.exec("SELECT typeof(Measured),COUNT(*) FROM NumberTypes WHERE Measured=7") && sql.next() && sql.value(0).toString()=="real" && sql.value(1).toInt()==1);sql.finish();assert(sql.exec("SELECT COUNT(*) FROM NumberTypes WHERE Measured IS NULL") && sql.next() && sql.value(0).toInt()==1);sql.finish();
    linaccess::changeNativeNumericFieldType(db,"NumberTypes","Measured",2);assert(table->member("Fields",{VbaValue::string("Measured")}).object->member("Type",{}).asNumber()==2);linaccess::changeNativeNumericFieldType(db,"NumberTypes","Measured",3);linaccess::changeNativeNumericFieldType(db,"NumberTypes","Measured",4);linaccess::changeNativeNumericFieldType(db,"NumberTypes","Measured",6);linaccess::changeNativeNumericFieldType(db,"NumberTypes","Measured",7);database->member("Execute",{VbaValue::string("UPDATE NumberTypes SET Measured=0.1 WHERE ID=1")});error([&] {linaccess::changeNativeNumericFieldType(db,"NumberTypes","Measured",6);},3251);error([&] {linaccess::changeNativeNumericFieldType(db,"NumberTypes","Measured",4);},3251);assert(table->member("Fields",{VbaValue::string("Measured")}).object->member("Type",{}).asNumber()==7);assert(sql.exec("SELECT Measured FROM NumberTypes WHERE ID=1") && sql.next() && sql.value(0).toDouble()==0.1);sql.finish();
    database->member("Execute",{VbaValue::string("UPDATE NumberTypes SET Measured=300 WHERE ID=1")});error([&] {linaccess::changeNativeNumericFieldType(db,"NumberTypes","Measured",2);},6);database->member("Execute",{VbaValue::string("UPDATE NumberTypes SET Measured=7 WHERE ID=1")});field=table->member("Fields",{VbaValue::string("Measured")}).object;field->assign("DefaultValue",VbaValue::string("0.1"));error([&] {linaccess::changeNativeNumericFieldType(db,"NumberTypes","Measured",6);},3251);field->assign("DefaultValue",VbaValue::string("7"));error([&] {database->member("Execute",{VbaValue::string("UPDATE NumberTypes SET Measured=-1")});},3317);assert(table->member("Indexes",{}).object->member("Count",{}).asNumber()==1);assert(sql.exec("SELECT value FROM _la_counter32_sequences WHERE table_name='NumberTypes'") && sql.next() && sql.value(0).toInt()==2);sql.finish();database->member("Execute",{VbaValue::string("INSERT INTO NumberTypes DEFAULT VALUES")});assert(sql.exec("SELECT ID,Measured FROM NumberTypes WHERE ID=3") && sql.next() && sql.value(1).toDouble()==7);sql.finish();
}

void testNativeRecordValidation() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-record-validation");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);auto database=makeDaoDatabase(db);
    auto table=database->member("CreateTableDef",{VbaValue::string("Bookings")}).object;
    const auto add=[&](const char* name,int type) {auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(type)}).object;table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});};
    add("StartDate",8);add("EndDate",8);add("MinValue",4);add("Max Value",4);
    const auto rule="EndDate > StartDate And [Max Value]>=MinValue";
    auto properties=table->member("Properties",{}).object;
    auto ruleProperty=properties->member("Item",{VbaValue::string("ValidationRule")}).object;
    auto nameProperty=table->member("Properties",{VbaValue::string("Name")}).object;
    auto textProperty=table->member("Properties",{VbaValue::string("ValidationText")}).object;
    textProperty->assign("Value",VbaValue::string("Zeitraum oder Bereich ungueltig"));
    ruleProperty->assign("Value",VbaValue::string(rule));assert(table->member("ValidationRule",{}).asText()==rule);
    assert(ruleProperty->member("Type",{}).asNumber()==10&&textProperty->scalarValue().asText()=="Zeitraum oder Bereich ungueltig");
    database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    auto execute=[&](const char* action){database->member("Execute",{VbaValue::string(action)});};
    auto error=[](const std::function<void()>& operation,int expected,const std::string& message={}) {int n=0;std::string actual;try{operation();}catch(const VbaRuntimeError& e){n=e.number;actual=e.what();}assert(n==expected);if(!message.empty())assert(actual==message);};
    assert(properties==table->member("Properties",{}).object&&ruleProperty==table->member("Properties",{VbaValue::string("ValidationRule")}).object);
    assert(ruleProperty->scalarValue().asText()==rule&&nameProperty->scalarValue().asText()=="Bookings");
    auto countProperty=properties->member("Item",{VbaValue::string("RecordCount")}).object;
    assert(countProperty->scalarValue().asNumber()==0);
    execute("INSERT INTO Bookings VALUES(#2025-01-01#,#2025-01-02#,1,2)");
    assert(countProperty->scalarValue().asNumber()==1);
    error([&]{countProperty->assign("Value",VbaValue::longInteger(10));},383);

    error([&]{execute("INSERT INTO Bookings VALUES(#2025-01-02#,#2025-01-01#,1,2)");},3317,"Zeitraum oder Bereich ungueltig");
    error([&]{execute("INSERT INTO Bookings VALUES(#2025-01-01#,#2025-01-02#,3,2)");},3317);
    error([&]{execute("INSERT INTO Bookings VALUES(#2025-01-01#,NULL,1,2)");},3317);
    error([&]{ruleProperty->assign("Value",VbaValue::string("MinValue>[Max Value]"));},3317);
    assert(ruleProperty->scalarValue().asText()==rule);
    assert(table->member("ValidationRule",{}).asText()==rule);
    error([&]{table->assign("ValidationRule",VbaValue::string("StartDate>=MinValue"));},3251);
    error([&]{table->assign("ValidationRule",VbaValue::string("MissingField>MinValue"));},3265);
    error([&]{table->assign("ValidationRule",VbaValue::string("EndDate>StartDate; DELETE FROM Bookings"));},3251);
    auto rows=database->member("OpenRecordset",{VbaValue::string("Bookings")}).object;
    rows->member("MoveFirst",{});rows->member("Edit",{});rows->assignItem("Max Value",VbaValue::longInteger(0));
    error([&]{rows->member("Update",{});},3317);assert(rows->item("Max Value").asNumber()==0);
    rows->assignItem("Max Value",VbaValue::longInteger(3));rows->member("Update",{});rows->member("Close",{});
    table->assign("ValidationRule",VbaValue::string("EndDate > StartDate And [Max Value]>=MinValue Or EndDate Is Null"));
    execute("INSERT INTO Bookings VALUES(#2025-01-01#,NULL,1,2)");
    auto field=table->member("Fields",{VbaValue::string("Max Value")}).object;field->assign("Name",VbaValue::string("UpperLimit"));
    assert(table->member("ValidationRule",{}).asText().find("[UpperLimit]")!=std::string::npos);
    table->assign("ValidationText",VbaValue::string("Bereich pruefen"));
    error([&]{execute("UPDATE Bookings SET UpperLimit=0 WHERE EndDate Is Not Null");},3317,"Bereich pruefen");
    nameProperty->assign("Value",VbaValue::string("RenamedBookings"));
    assert(nameProperty->scalarValue().asText()=="RenamedBookings"&&countProperty->scalarValue().asNumber()==2);
    assert(table->member("ValidationText",{}).asText()=="Bereich pruefen");
    error([&]{execute("UPDATE RenamedBookings SET UpperLimit=0 WHERE EndDate Is Not Null");},3317);
    assert(copyNativeTable(db,"RenamedBookings","BookingsCopy")=="BookingsCopy");
    auto copy=database->member("TableDefs",{VbaValue::string("BookingsCopy")}).object;
    assert(copy->member("ValidationRule",{}).asText()==table->member("ValidationRule",{}).asText());
    error([&]{execute("UPDATE BookingsCopy SET UpperLimit=0 WHERE EndDate Is Not Null");},3317);
    copy->assign("ValidationRule",VbaValue::string(""));
    execute("UPDATE BookingsCopy SET UpperLimit=0");
    assert(sql.exec("SELECT COUNT(*) FROM RenamedBookings WHERE UpperLimit>0")&&sql.next()&&sql.value(0).toInt()==2);sql.finish();
    Host host(db);const auto actual=executeVbaProcedure(R"VBA(Sub RecordValidation()
Dim t As DAO.TableDef
Set t=CurrentDb.TableDefs("RenamedBookings")
If t.ValidationText<>"Bereich pruefen" Then Err.Raise 5
On Error Resume Next
CurrentDb.Execute "UPDATE RenamedBookings SET UpperLimit=0 WHERE EndDate Is Not Null"
Dim validationError As Long
validationError=Err.Number
On Error GoTo 0
If validationError<>3317 Then Err.Raise 5
End Sub
)VBA","RecordValidation",host);assert(actual.status==VbaExecutionStatus::Completed);
    database->member("TableDefs",{}).object->member("Delete",{VbaValue::string("BookingsCopy")});
    database->member("TableDefs",{}).object->member("Delete",{VbaValue::string("RenamedBookings")});
    error([&]{properties->member("Refresh",{});},3420);
    error([&]{nameProperty->scalarValue();},3420);
    error([&]{ruleProperty->member("Type",{});},3420);
    error([&]{table->member("Properties",{});},3420);
    assert(sql.exec("SELECT COUNT(*) FROM _la_table_validation")&&sql.next()&&sql.value(0).toInt()==0);sql.finish();
}
void testNativeScopedFormProofPhases() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-form-proof-phases");db.setDatabaseName(":memory:");assert(db.open());installJetSqlFunctions(db);
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE ProofRows(id INTEGER PRIMARY KEY,qty INTEGER)"));assert(sql.exec("INSERT INTO ProofRows VALUES(1,10)"));sql.finish();
    const QStringList fields{"id","qty"};
    const auto observe=[&](int id){QVariantList row;sql.prepare("SELECT id,qty FROM ProofRows WHERE id=?");sql.addBindValue(id);assert(sql.exec());if(sql.next())row={sql.value(0),sql.value(1)};sql.finish();return row;};
    const auto fail=[](const std::function<void()>& operation){int code=0;try{operation();}catch(const VbaRuntimeError& error){code=error.number;}assert(code==3197);};
    auto editor=makeDaoFormRowEditor(db,"ProofRows",1,fields,observe(1));editor->assignItem("qty",VbaValue::integer(20));
    std::vector<bool> phases;
    const auto editProof=[&](bool after){phases.push_back(after);assert(observe(1).at(1).toInt()==(after?20:10));if(after)throw VbaRuntimeError(3197,"Synthetic proof refusal");};
    fail([&]{(void)updateDaoFormRowEditor(editor,editProof);});assert((phases==std::vector<bool>{false,true})&&observe(1).at(1).toInt()==10&&editor->item("qty").asNumber()==20);
    phases.clear();(void)updateDaoFormRowEditor(editor,[&](bool after){phases.push_back(after);assert(observe(1).at(1).toInt()==(after?20:10));});assert((phases==std::vector<bool>{false,true})&&observe(1).at(1).toInt()==20);
    auto adder=makeDaoFormRowAdder(db,"ProofRows",fields);adder->assignItem("id",VbaValue::integer(2));adder->assignItem("qty",VbaValue::integer(30));
    phases.clear();fail([&]{(void)updateDaoFormRowAdder(adder,{QVariant(1)},[&](bool after){phases.push_back(after);assert(observe(2).isEmpty()!=after);if(after)throw VbaRuntimeError(3197,"Synthetic proof refusal");});});
    assert((phases==std::vector<bool>{false,true})&&observe(2).isEmpty());phases.clear();
    (void)updateDaoFormRowAdder(adder,{QVariant(1)},[&](bool after){phases.push_back(after);assert(observe(2).isEmpty()!=after);});assert((phases==std::vector<bool>{false,true})&&observe(2).at(1).toInt()==30);
    const auto first=observe(1),second=observe(2);phases.clear();
    fail([&]{deleteDaoFormRow(db,"ProofRows",2,fields,second,{QVariant(1),QVariant(2)},{first,second},{},{},[&](bool after){phases.push_back(after);assert(observe(2).isEmpty()==after);if(after)throw VbaRuntimeError(3197,"Synthetic proof refusal");});});
    assert((phases==std::vector<bool>{false,true})&&observe(2).at(1).toInt()==30);phases.clear();
    deleteDaoFormRow(db,"ProofRows",2,fields,second,{QVariant(1),QVariant(2)},{first,second},{},{},[&](bool after){phases.push_back(after);assert(observe(2).isEmpty()==after);});
    assert((phases==std::vector<bool>{false,true})&&observe(2).isEmpty()&&observe(1).at(1).toInt()==20);
}
void testNativeRecordCalendarValidation() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-record-calendar-validation");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    auto dao=makeDaoDatabase(db),table=dao->member("CreateTableDef",{VbaValue::string("Deliveries")}).object;
    for(const auto* name:{"OrderDate","ShipDate","Qty"}) {
        auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(std::string_view(name)=="Qty"?4:8)}).object;
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    }
    const auto rule=R"RULE((Not(ShipDate<OrderDate Or ShipDate>OrderDate+30) And ShipDate<=DateAdd("m",1,OrderDate) And OrderDate>=DateSerial(2024,1,1) And Qty>0) Or ShipDate Is Null)RULE";
    table->assign("ValidationText",VbaValue::string("Lieferfrist ungueltig"));
    table->assign("ValidationRule",VbaValue::string(rule));dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    const auto run=[&](const std::string& statement){dao->member("Execute",{VbaValue::string(statement)});};
    const auto error=[](const std::function<void()>& operation,int expected,const std::string& message={}){int number=0;std::string actual;try{operation();}catch(const VbaRuntimeError& failure){number=failure.number;actual=failure.what();}if(number!=expected)std::cerr<<"Calendar rule expected "<<expected<<" got "<<number<<" "<<actual<<std::endl;assert(number==expected);if(!message.empty())assert(message==actual);};
    run("INSERT INTO Deliveries VALUES(#2024-01-31#,#2024-02-29#,1)");
    run("INSERT INTO Deliveries VALUES(#2024-01-31#,NULL,1)");
    run("INSERT INTO Deliveries VALUES(NULL,NULL,1)");
    error([&]{run("INSERT INTO Deliveries VALUES(#2024-01-31#,#2024-03-01#,1)");},3317,"Lieferfrist ungueltig");
    error([&]{run("INSERT INTO Deliveries VALUES(#2024-01-31#,#2024-01-30#,1)");},3317);
    error([&]{run("INSERT INTO Deliveries VALUES(NULL,#2024-02-01#,1)");},3317);
    error([&]{run("INSERT INTO Deliveries VALUES(#2023-12-31#,#2024-01-01#,1)");},3317);
    error([&]{run("INSERT INTO Deliveries VALUES(#2024-01-31#,#2024-02-01#,0)");},3317);
    for(const auto* bad:{"ShipDate>Qty+1","Qty>OrderDate+1","ShipDate>OrderDate+0.5","ShipDate>OrderDate+100000","ShipDate>DateAdd(\"d\",1,OrderDate)+1","ShipDate>DateAdd(\"bad\",1,OrderDate)","ShipDate>OrderDate+1; DELETE FROM Deliveries"})
        error([&]{table->assign("ValidationRule",VbaValue::string(bad));},3251);
    assert(table->member("ValidationRule",{}).asText()==rule);
    // Renaming both references must preserve the physical offset, the
    // old rows, and the complete validation condition.
    table->member("Fields",{VbaValue::string("OrderDate")}).object->assign("Name",VbaValue::string("Order Date"));
    const auto renamed=table->member("ValidationRule",{}).asText();
    assert(renamed.find("[Order Date] + 30")!=std::string::npos&&renamed.find("DateAdd(\"m\",1,[Order Date])")!=std::string::npos);
    error([&]{run("UPDATE Deliveries SET ShipDate=#2024-03-01# WHERE ShipDate Is Not Null");},3317,"Lieferfrist ungueltig");
    assert(sql.exec("SELECT ShipDate FROM Deliveries WHERE ShipDate Is Not Null")&&sql.next()&&sql.value(0).toString()=="2024-02-29 00:00:00"&&!sql.next());sql.finish();
    assert(copyNativeTable(db,"Deliveries","DeliveriesCopy")=="DeliveriesCopy");
    auto copy=dao->member("TableDefs",{VbaValue::string("DeliveriesCopy")}).object;
    assert(copy->member("ValidationRule",{}).asText()==renamed);
    error([&]{run("INSERT INTO DeliveriesCopy VALUES(#2024-01-31#,#2024-03-01#,1)");},3317);
    copy->assign("ValidationRule",VbaValue::string(R"RULE(ShipDate <= [Order Date]+60 Or ShipDate Is Null)RULE"));
    run("INSERT INTO DeliveriesCopy VALUES(#2024-01-31#,#2024-03-01#,1)");
    assert(sql.exec("SELECT (SELECT count(*) FROM Deliveries),(SELECT count(*) FROM DeliveriesCopy)")&&sql.next()&&sql.value(0).toInt()==3&&sql.value(1).toInt()==4);sql.finish();
    // Also use the real local clock in a separate native record rule,
    // with values derived without a fixed-date assumption.
    auto live=dao->member("CreateTableDef",{VbaValue::string("LiveDelivery")}).object;
    live->member("Fields",{}).object->member("Append",{live->member("CreateField",{VbaValue::string("Stamp"),VbaValue::integer(8)})});
    live->assign("ValidationRule",VbaValue::string(R"RULE(Stamp>=Date()-1 And Stamp<=DateAdd("d",1,Date()))RULE"));
    dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(live)});
    const auto today=QDate::currentDate();
    run("INSERT INTO LiveDelivery VALUES(#"+today.toString(Qt::ISODate).toStdString()+"#)");
    error([&]{run("INSERT INTO LiveDelivery VALUES(#"+today.addDays(-3).toString(Qt::ISODate).toStdString()+"#)");},3317);
}
void testNativeRecordListsAndUnknown() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-record-list-validation");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);auto dao=makeDaoDatabase(db);
    auto table=dao->member("CreateTableDef",{VbaValue::string("TypedRecordRules")}).object;
    for(const auto& item:std::vector<std::pair<std::string,int>>{{"Status",10},{"Amount",5},{"Stamp",8},{"Units",4}}) {
        auto field=table->member("CreateField",{VbaValue::string(item.first),VbaValue::integer(item.second),VbaValue::longInteger(item.second==10?20:0)}).object;
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    }
    const auto rule=R"RULE((Status In ("Closed","Status approved") And Amount Between 0.0001 And 549755813887.9999 And Amount Not In (0.0002,549755813887.9998) And Stamp In (#2024-02-29#,DateSerial(2024,3,1)) And Units Not Between 3 And 6) Or (Status Is Null And Amount Is Null And Stamp Is Null And Units Is Null))RULE";
    table->assign("ValidationText",VbaValue::string("Kombinationsregel"));
    table->assign("ValidationRule",VbaValue::string(rule));dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    auto run=[&](const std::string& statement){dao->member("Execute",{VbaValue::string(statement)});};
    auto error=[](const std::function<void()>& operation,int expected){int number=0;std::string message;try{operation();}catch(const VbaRuntimeError& failure){number=failure.number;message=failure.what();}if(number!=expected)std::cerr<<"Record list expected "<<expected<<" got "<<number<<" "<<message<<std::endl;assert(number==expected);};
    run("INSERT INTO TypedRecordRules VALUES('CLOSED',549755813887.9999,#2024-02-29#,7)");
    run("INSERT INTO TypedRecordRules VALUES('Status approved',0.0001,#2024-03-01#,1)");
    run("INSERT INTO TypedRecordRules VALUES(NULL,NULL,NULL,NULL)");
    for(const auto* values:{"('closed',549755813887.9998,#2024-02-29#,7)","('closed',0.0002,#2024-02-29#,7)","('closed',0.0000,#2024-02-29#,7)","('closed',0.0001,#2024-03-02#,7)","('closed',0.0001,#2024-02-29#,5)","('wrong',0.0001,#2024-02-29#,7)","(NULL,0.0001,#2024-02-29#,7)"})
        error([&]{run(std::string("INSERT INTO TypedRecordRules VALUES")+values);},3317);
    for(const auto* bad:{"Amount In (0.00001)","Units Between 1 And Stamp","Status In ('',4)","Stamp In (DateSerial(24,1,1))","Units In ()","Units Not In (1,2);DELETE FROM TypedRecordRules"})
        error([&]{table->assign("ValidationRule",VbaValue::string(bad));},3251);
    assert(table->member("ValidationRule",{}).asText()==rule);
    table->member("Fields",{VbaValue::string("Status")}).object->assign("Name",VbaValue::string("State"));
    const auto rewritten=table->member("ValidationRule",{}).asText();
    assert(rewritten.find("[State] In")!=std::string::npos&&rewritten.find("Status approved")!=std::string::npos);
    assert(sql.exec("SELECT Amount FROM TypedRecordRules WHERE [State]='CLOSED'")&&sql.next()&&qtFieldValue(sql.value(0),"CURRENCY_REAL").currencyUnits==5497558138879999LL);sql.finish();
    // Fresh record comparisons (v2 and later) preserve unknown under NOT.
    auto fresh=dao->member("CreateTableDef",{VbaValue::string("FreshUnknown")}).object;
    fresh->member("Fields",{}).object->member("Append",{fresh->member("CreateField",{VbaValue::string("Status"),VbaValue::integer(10),VbaValue::longInteger(20)})});
    const std::string negation="Not(Status=\"blocked\")";
    fresh->assign("ValidationRule",VbaValue::string(negation));dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(fresh)});
    run("INSERT INTO FreshUnknown VALUES('okay')");
    error([&]{run("INSERT INTO FreshUnknown VALUES(NULL)");},3317);
    error([&]{run("INSERT INTO FreshUnknown VALUES('BLOCKED')");},3317);
    fresh->assign("ValidationRule",VbaValue::string("Not(Status In (\"blocked\",\"cancelled\")) Or Status Is Null"));
    run("INSERT INTO FreshUnknown VALUES(NULL)");
    error([&]{run("INSERT INTO FreshUnknown VALUES('cancelled')");},3317);
    // Construct the exact pre-version-two physical CHECK with the original
    // rule metadata, then prove it stays reconstructible without changing
    // its data before an explicit rule edit.
    auto legacy=dao->member("CreateTableDef",{VbaValue::string("LegacyUnknown")}).object;
    legacy->member("Fields",{}).object->member("Append",{legacy->member("CreateField",{VbaValue::string("Status"),VbaValue::integer(10),VbaValue::longInteger(20)})});
    legacy->assign("ValidationRule",VbaValue::string(negation));dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(legacy)});
    assert(sql.exec("SELECT sql FROM sqlite_schema WHERE name='LegacyUnknown'")&&sql.next());auto ddl=sql.value(0).toString();sql.finish();
    // Strip only the new v2 CASE wrapper from actual native generated SQL,
    // leaving the exact historical text predicate and all other clauses.
    const QRegularExpression wrapper(R"REG(\(\s*CASE\s+WHEN\s+(?:"Status"|\[Status\]|Status)\s+IS\s+NULL\s+THEN\s+NULL\s+ELSE\s+(COALESCE\s*\(.*?)\s+END\s*\))REG",QRegularExpression::CaseInsensitiveOption);
    const auto oldPredicate=wrapper.match(ddl);if(!oldPredicate.hasMatch())std::cerr<<"Legacy synthetic source: "<<ddl.toStdString()<<std::endl;assert(oldPredicate.hasMatch());
    ddl.replace(oldPredicate.capturedStart(),oldPredicate.capturedLength(),oldPredicate.captured(1));
    assert(sql.exec("DROP TABLE LegacyUnknown"));const bool recreated=sql.exec(ddl);if(!recreated)std::cerr<<"Legacy synthetic DDL: "<<ddl.toStdString()<<" "<<sql.lastError().text().toStdString()<<std::endl;assert(recreated);
    assert(sql.exec("UPDATE main._la_table_validation SET definition=json_set(definition,'$.version',1) WHERE table_name='LegacyUnknown'"));
    // The historical inner COALESCE made this NULL row pass.
    run("INSERT INTO LegacyUnknown VALUES(NULL)");
    assert(copyNativeTable(db,"LegacyUnknown","LegacyUnknownCopy")=="LegacyUnknownCopy");
    auto old=dao->member("TableDefs",{VbaValue::string("LegacyUnknown")}).object;
    assert(old->member("ValidationRule",{}).asText()==negation);
    error([&]{old->assign("ValidationRule",VbaValue::string(negation));},3317);
    assert(sql.exec("SELECT count(*) FROM LegacyUnknown WHERE Status Is Null")&&sql.next()&&sql.value(0).toInt()==1);sql.finish();
    run("DELETE FROM LegacyUnknown WHERE Status Is Null");old->assign("ValidationRule",VbaValue::string(negation));
    error([&]{run("INSERT INTO LegacyUnknown VALUES(NULL)");},3317);
    assert(sql.exec("SELECT count(*) FROM LegacyUnknownCopy WHERE Status Is Null")&&sql.next()&&sql.value(0).toInt()==1);sql.finish();
}
void testGroupedNativeRecordValidation() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-grouped-record-validation");db.setDatabaseName(":memory:");assert(db.open());
    auto database=makeDaoDatabase(db),table=database->member("CreateTableDef",{VbaValue::string("CostRecords")}).object;
    const auto add=[&](const char* name,int type){auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(type),VbaValue::longInteger(type==10?20:0)}).object;table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});};
    add("Status",10);add("ConfirmedStatus",10);add("Amount",5);add("Limit",5);add("Stamp",8);
    const auto rule=R"RULE((Status="closed" And ConfirmedStatus=Status And (Amount>0.0000 And Amount<=Limit) And Stamp>=#2025-01-01#) Or (Status Like "draft Status*" And Amount Is Null))RULE";
    table->assign("ValidationText",VbaValue::string("Kostenregel"));
    table->assign("ValidationRule",VbaValue::string(rule));database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    auto execute=[&](const char* action){database->member("Execute",{VbaValue::string(action)});};
    auto error=[](const std::function<void()>& operation,int expected){int n=0;try{operation();}catch(const VbaRuntimeError& e){n=e.number;}assert(n==expected);};
    execute("INSERT INTO CostRecords VALUES('CLOSED','closed',0.0001,0.0002,#2025-01-01#)");
    execute("INSERT INTO CostRecords VALUES('closed','CLOSED',549755813887.9998,549755813887.9999,#2025-02-01#)");
    execute("INSERT INTO CostRecords VALUES('DRAFT Status next',NULL,NULL,NULL,NULL)");
    error([&]{execute("INSERT INTO CostRecords VALUES('closed','closed',0.0000,0.0002,#2025-01-01#)");},3317);
    error([&]{execute("INSERT INTO CostRecords VALUES('closed','closed',549755813887.9999,549755813887.9998,#2025-01-01#)");},3317);
    error([&]{execute("INSERT INTO CostRecords VALUES('closed','wrong',0.0001,0.0002,#2025-01-01#)");},3317);
    error([&]{execute("INSERT INTO CostRecords VALUES('closed','closed',0.0001,0.0002,#2024-12-31#)");},3317);
    error([&]{execute("INSERT INTO CostRecords VALUES('draft Status',NULL,0.0001,NULL,NULL)");},3317);
    error([&]{execute("INSERT INTO CostRecords VALUES(NULL,NULL,NULL,NULL,NULL)");},3317);
    error([&]{table->assign("ValidationRule",VbaValue::string("(Status=\"closed\" Or"));},3251);
    error([&]{table->assign("ValidationRule",VbaValue::string("(Status=\"closed\"))"));},3251);
    error([&]{table->assign("ValidationRule",VbaValue::string("Amount>1.00001"));},3251);
    error([&]{table->assign("ValidationRule",VbaValue::string("Stamp>=#2025-02-30#"));},3251);
    error([&]{table->assign("ValidationRule",VbaValue::string("Status Like \"[x\""));},93);
    error([&]{table->assign("ValidationRule",VbaValue::string("Amount>=Limit And (Status=\"closed\") /*not a rule*/"));},3251);
    assert(table->member("ValidationRule",{}).asText()==rule);
    // Renaming the field must not rewrite a string literal containing the
    // old field name, and a subsequent rebuild must keep the grouped rule.
    auto status=table->member("Fields",{VbaValue::string("Status")}).object;status->assign("Name",VbaValue::string("State"));
    table->assign("ValidationText",VbaValue::string("Neue Kostenregel"));
    assert(table->member("ValidationRule",{}).asText().find("[State]")!=std::string::npos);
    assert(table->member("ValidationRule",{}).asText().find("draft Status*")!=std::string::npos);
    execute("UPDATE CostRecords SET [State]='DRAFT Status again' WHERE Amount Is Null");
    auto records=database->member("OpenRecordset",{VbaValue::string("CostRecords"),VbaValue::integer(1)}).object;
    assert(records->member("ValidationRule",{}).asText()==table->member("ValidationRule",{}).asText());
    assert(records->member("ValidationText",{}).asText()=="Neue Kostenregel");
    error([&]{records->assign("ValidationRule",VbaValue::string(""));},383);
    records->member("Close",{});
    auto snapshot=database->member("OpenRecordset",{VbaValue::string("CostRecords"),VbaValue::integer(4)}).object;
    error([&]{snapshot->member("ValidationRule",{});},3251);snapshot->member("Close",{});
    error([&]{execute("UPDATE CostRecords SET Amount=0 WHERE [State]='closed'");},3317);
    QSqlQuery sql(db);assert(sql.exec("SELECT Amount FROM CostRecords WHERE Amount IS NOT NULL ORDER BY Amount")&&sql.next()&&qtFieldValue(sql.value(0),"CURRENCY_REAL").currencyUnits==1);
    assert(sql.next()&&qtFieldValue(sql.value(0),"CURRENCY_REAL").currencyUnits==5497558138879998LL&&!sql.next());sql.finish();
    assert(sql.exec("SELECT count(*) FROM CostRecords")&&sql.next()&&sql.value(0).toInt()==3);sql.finish();
}

void testNativeTextValidation() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-text-validation");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);auto database=makeDaoDatabase(db);
    auto table=database->member("CreateTableDef",{VbaValue::string("TextRules")}).object;
    auto id=table->member("CreateField",{VbaValue::string("ID"),VbaValue::integer(4)}).object;id->assign("Attributes",VbaValue::longInteger(16));
    table->member("Fields",{}).object->member("Append",{VbaValue::reference(id)});
    const auto add=[&](const char* name,int type,const std::string& rule,const char* message,const std::string& defaultValue={}) {
        auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(type),VbaValue::longInteger(type==10?20:0)}).object;
        field->assign("ValidationText",VbaValue::string(message));field->assign("ValidationRule",VbaValue::string(rule));
        if(!defaultValue.empty())field->assign("DefaultValue",VbaValue::string(defaultValue));
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});return field;
    };
    const std::string codeRule=R"RULE(Like "A###" Or Like "literal%_*")RULE";
    const std::string statusRule=R"RULE(In ("open","closed","O'Brien") Or Is Null)RULE";
    auto code=add("Code",10,codeRule,"Ungültiger Code","\"A001\"");
    auto status=add("Status",10,statusRule,"Unbekannter Status");
    auto memo=add("Notes",12,R"RULE(Not Like "*[0-9]*" Or Is Null)RULE","Keine Ziffern in Notizen");
    database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    assert(code->member("ValidationRule",{}).asText()==codeRule&&memo->member("ValidationRule",{}).asText()==R"RULE(Not Like "*[0-9]*" Or Is Null)RULE");
    const auto execute=[&](const char* statement){database->member("Execute",{VbaValue::string(statement)});};
    const auto error=[](const std::function<void()>& operation,int expected){int actual=0;try{operation();}catch(const VbaRuntimeError& failure){actual=failure.number;}assert(actual==expected);};
    execute("INSERT INTO TextRules DEFAULT VALUES");
    execute("INSERT INTO TextRules(Code,Status,Notes) VALUES('a123','OPEN','abc')");
    execute("INSERT INTO TextRules(Code,Status) VALUES('literal%_tail','O''Brien')");
    error([&]{execute("INSERT INTO TextRules(Code) VALUES(NULL)");},3317);
    error([&]{execute("INSERT INTO TextRules(Code) VALUES('A12')");},3317);
    error([&]{execute("INSERT INTO TextRules(Code) VALUES('literalXXtail')");},3317);
    error([&]{execute("INSERT INTO TextRules(Status) VALUES('other')");},3317);
    error([&]{execute("INSERT INTO TextRules(Notes) VALUES('abc1')");},3317);
    assert(sql.exec("SELECT count(*) FROM TextRules")&&sql.next()&&sql.value(0).toInt()==3);sql.finish();
    error([&]{code->assign("ValidationRule",VbaValue::string(R"RULE(Like "Z*")RULE"));},3317);
    assert(code->member("ValidationRule",{}).asText()==codeRule);
    error([&]{code->assign("ValidationRule",VbaValue::string(R"RULE(Like "A*" ; DELETE FROM TextRules)RULE"));},3251);
    error([&]{code->assign("ValidationRule",VbaValue::string(R"RULE(Like "[a")RULE"));},93);
    error([&]{code->assign("ValidationRule",VbaValue::string(R"RULE(Like "A*" Or)RULE"));},3251);
    auto rows=database->member("OpenRecordset",{VbaValue::string("TextRules")}).object;auto field=rows->member("Fields",{VbaValue::string("Code")}).object;
    assert(field->member("ValidationRule",{}).asText()==codeRule&&field->member("ValidationText",{}).asText()=="Ungültiger Code");
    rows->member("MoveFirst",{});rows->member("Edit",{});rows->assignItem("Code",VbaValue::string("bad"));
    int number=0;std::string message;try{rows->member("Update",{});}catch(const VbaRuntimeError& failure){number=failure.number;message=failure.what();}
    assert(number==3317&&message=="Ungültiger Code"&&rows->item("Code").asText()=="bad");
    rows->assignItem("Code",VbaValue::string("A002"));rows->member("Update",{});rows->member("Close",{});
    // Native table bulk append validates the same predicate before staging.
    AccessTableModel model(nullptr,db);model.setTable("TextRules");model.setEditStrategy(QSqlTableModel::OnManualSubmit);assert(model.select());
    int rejected=0;QString reason;QObject::connect(&model,&AccessTableModel::editRejected,&model,[&](int n,const QString& m){rejected=n;reason=m;});
    const auto count=model.rowCount();
    assert(!model.setTypedRecordBlock(count,QStringList{"Code"},{{QVariant{}}}));
    assert(rejected==3317&&reason=="Ungültiger Code"&&!model.isDirty()&&model.rowCount()==count);
    assert(model.setTypedRecordBlock(count,QStringList{"Code"},{{QString("A777")}})&&model.submitTransactionally());
    model.clear();
    code=table->member("Fields",{VbaValue::string("Code")}).object;code->assign("Name",VbaValue::string("CodeValue"));
    error([&]{execute("INSERT INTO TextRules(CodeValue) VALUES('Awrong')");},3317);
    status=table->member("Fields",{VbaValue::string("Status")}).object;
    status->assign("ValidationRule",VbaValue::string(R"RULE(<> "forbidden" And Not In ("bad","wrong") Or Is Null)RULE"));
    error([&]{execute("UPDATE TextRules SET Status='BAD'");},3317);execute("UPDATE TextRules SET Status='ready' WHERE ID=1");
    assert(sql.exec("SELECT count(*) FROM TextRules")&&sql.next()&&sql.value(0).toInt()==4);sql.finish();
    Host host(db);const auto actual=executeVbaProcedure(R"VBA(Sub TextValidation()
Dim f As DAO.Field
Set f=CurrentDb.TableDefs("TextRules").Fields("CodeValue")
If f.ValidationText<>"Ungültiger Code" Then Err.Raise 5
On Error Resume Next
CurrentDb.Execute "INSERT INTO TextRules(CodeValue) VALUES('wrong')"
Dim validationError As Long
validationError=Err.Number
On Error GoTo 0
If validationError<>3317 Then Err.Raise 5
End Sub
)VBA","TextValidation",host);
    assert(actual.status==VbaExecutionStatus::Completed);
}
void testNativeDateValidation() {
    using linaccess::VbaValue;auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-date-validation");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);auto database=linaccess::makeDaoDatabase(db);auto table=database->member("CreateTableDef",{VbaValue::string("CheckedDates")}).object;
    auto field=table->member("CreateField",{VbaValue::string("Stamp"),VbaValue::integer(8)}).object;field->assign("DefaultValue",VbaValue::string("Date()"));field->assign("ValidationRule",VbaValue::string("Between #2000-01-01# And #2099-12-31 23:59:59# Or Is Null"));field->assign("ValidationText",VbaValue::string("Datum außerhalb des Bereichs"));table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});database->member("Execute",{VbaValue::string("INSERT INTO CheckedDates DEFAULT VALUES")});database->member("Execute",{VbaValue::string("INSERT INTO CheckedDates VALUES(NULL)")});
    const auto error=[](const std::function<void()>& operation,int expected) {int number=0;try {operation();}catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;}assert(number==expected);};error([&] {database->member("Execute",{VbaValue::string("INSERT INTO CheckedDates VALUES('1999-12-31')")});},3317);error([&] {field->assign("ValidationRule",VbaValue::string(">=#2026-02-30#"));},3251);error([&] {field->assign("ValidationRule",VbaValue::string(">=#31/12/2026#"));},3251);error([&] {field->assign("ValidationRule",VbaValue::string(">=0"));},3251);
    field->assign("ValidationRule",VbaValue::string(">=#2000-01-01# And <=Date() Or Is Null"));database->member("Execute",{VbaValue::string("INSERT INTO CheckedDates DEFAULT VALUES")});error([&] {database->member("Execute",{VbaValue::string("INSERT INTO CheckedDates VALUES('9999-12-31')")});},3317);field->assign("ValidationRule",VbaValue::string("<=Now() Or Is Null"));database->member("Execute",{VbaValue::string("INSERT INTO CheckedDates DEFAULT VALUES")});field->assign("DefaultValue",VbaValue::string("Time()"));field->assign("ValidationRule",VbaValue::string(">=#1899-12-30# And <=Now() Or Is Null"));database->member("Execute",{VbaValue::string("INSERT INTO CheckedDates DEFAULT VALUES")});assert(sql.exec("SELECT COUNT(*) FROM CheckedDates WHERE Stamp LIKE '1899-12-30 %'") && sql.next() && sql.value(0).toInt()==1);sql.finish();field->assign("Name",VbaValue::string("WhenValue"));table->assign("Name",VbaValue::string("RenamedCheckedDates"));error([&] {database->member("Execute",{VbaValue::string("INSERT INTO RenamedCheckedDates VALUES('9999-12-31')")});},3317);
}

void testNativeFieldOrder() {
    using linaccess::VbaValue;auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-field-order");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);auto database=linaccess::makeDaoDatabase(db);auto table=database->member("CreateTableDef",{VbaValue::string("OrderRows")}).object;
    auto id=table->member("CreateField",{VbaValue::string("ID"),VbaValue::integer(4)}).object;id->assign("Attributes",VbaValue::longInteger(16));table->member("Fields",{}).object->member("Append",{VbaValue::reference(id)});auto value=table->member("CreateField",{VbaValue::string("Value"),VbaValue::integer(6)}).object;value->assign("DefaultValue",VbaValue::string("0.1"));value->assign("ValidationRule",VbaValue::string(">=0"));table->member("Fields",{}).object->member("Append",{VbaValue::reference(value)});auto stamp=table->member("CreateField",{VbaValue::string("Stamp"),VbaValue::integer(8)}).object;stamp->assign("DefaultValue",VbaValue::string("Now()"));table->member("Fields",{}).object->member("Append",{VbaValue::reference(stamp)});table->member("Fields",{}).object->member("Append",{table->member("CreateField",{VbaValue::string("Payload"),VbaValue::integer(11)})});table->member("Fields",{}).object->member("Append",{table->member("CreateField",{VbaValue::string("Label"),VbaValue::integer(10),VbaValue::longInteger(8)})});
    for(const char* field:{"ID","Value"}) {auto index=table->member("CreateIndex",{VbaValue::string(field)}).object;if(QString(field)=="ID") index->assign("Primary",VbaValue::logical(true));index->member("Fields",{}).object->member("Append",{index->member("CreateField",{VbaValue::string(field)})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});}database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    database->member("Execute",{VbaValue::string("INSERT INTO OrderRows DEFAULT VALUES")});database->member("Execute",{VbaValue::string("INSERT INTO OrderRows DEFAULT VALUES")});sql.prepare("UPDATE OrderRows SET Payload=? WHERE ID=1");sql.addBindValue(QByteArray::fromHex("0001ff"));assert(sql.exec());sql.finish();assert(sql.exec("CREATE VIEW OrderView AS SELECT * FROM OrderRows"));assert(sql.exec("CREATE TABLE AuditOrder(value INTEGER)"));assert(sql.exec("CREATE TRIGGER AuditOrderUpdate AFTER UPDATE ON OrderRows BEGIN INSERT INTO AuditOrder VALUES(1); END"));
    const auto error=[](const std::function<void()>& operation,int expected) {int number=0;try {operation();}catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;}assert(number==expected);};auto payload=table->member("Fields",{VbaValue::string("Payload")}).object;payload->assign("OrdinalPosition",VbaValue::integer(3));error([&] {payload->assign("OrdinalPosition",VbaValue::longInteger(-1));},3251);error([&] {payload->assign("OrdinalPosition",VbaValue::longInteger(5));},3251);
    auto rows=database->member("OpenRecordset",{VbaValue::string("OrderRows")}).object;auto clone=rows->member("Clone",{}).object;rows->member("Edit",{});rows->assign("Value",VbaValue::single(0.25f));payload->assign("OrdinalPosition",VbaValue::integer(0));assert(payload->member("OrdinalPosition",{}).asNumber()==0);error([&] {(void)rows->item("Value");},3420);error([&] {(void)clone->member("Fields",{VbaValue::string("Payload")});},3420);rows->member("Requery",{});assert(rows->member("Fields",{VbaValue::integer(0)}).object->member("Name",{}).asText()=="Payload" && rows->item("Value").asNumber()==static_cast<double>(0.1f));rows->member("Close",{});clone->member("Close",{});
    auto counter=table->member("Fields",{VbaValue::string("ID")}).object;counter->assign("OrdinalPosition",VbaValue::integer(4));assert(counter->member("OrdinalPosition",{}).asNumber()==4);assert(sql.exec("SELECT * FROM OrderView WHERE ID=1") && sql.record().fieldName(0)=="Payload" && sql.record().fieldName(4)=="ID" && sql.next() && sql.value(0).toByteArray()==QByteArray::fromHex("0001ff"));sql.finish();assert(sql.exec("SELECT value FROM _la_counter32_sequences WHERE table_name='OrderRows'") && sql.next() && sql.value(0).toInt()==2);sql.finish();database->member("Execute",{VbaValue::string("INSERT INTO OrderRows DEFAULT VALUES")});database->member("Execute",{VbaValue::string("UPDATE OrderRows SET Value=0.3 WHERE ID=3")});assert(sql.exec("SELECT COUNT(*) FROM AuditOrder") && sql.next() && sql.value(0).toInt()==1);sql.finish();assert(sql.exec("SELECT Value,Stamp FROM OrderRows WHERE ID=3") && sql.next() && sql.value(0).toDouble()==static_cast<double>(0.3f) && QDateTime::fromString(sql.value(1).toString(),"yyyy-MM-dd HH:mm:ss").isValid());sql.finish();
}

void testNativeBooleanValidation() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-boolean-validation");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);auto dao=makeDaoDatabase(db);
    const auto run=[&](const std::string& statement){dao->member("Execute",{VbaValue::string(statement)});};
    const auto error=[&](auto action,int expected,const std::string& message={}){int number=0;std::string description;try{action();}catch(const VbaRuntimeError& e){number=e.number;description=e.what();}assert(number==expected&&(message.empty()||description==message));};
    const auto field=[&](auto table,const char* name,int type){auto value=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(type)}).object;table->member("Fields",{}).object->member("Append",{VbaValue::reference(value)});return value;};
    const auto append=[&](auto table){dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});};
    const auto physical=[&](int id,int value){sql.prepare("SELECT Enabled FROM BooleanFields WHERE ID=?");sql.addBindValue(id);assert(sql.exec()&&sql.next()&&!sql.value(0).isNull()&&sql.value(0).toInt()==value);sql.finish();};
    auto fields=dao->member("CreateTableDef",{VbaValue::string("BooleanFields")}).object;
    field(fields,"ID",4);auto flag=field(fields,"Enabled",1);
    flag->assign("DefaultValue",VbaValue::string("True"));
    flag->assign("ValidationRule",VbaValue::string("=True Or Is Null"));flag->assign("ValidationText",VbaValue::string("Confirmation required"));
    append(fields);
    run("INSERT INTO BooleanFields(ID) VALUES(1)");physical(1,-1);
    run("INSERT INTO BooleanFields VALUES(2,Null)");
    error([&]{run("INSERT INTO BooleanFields VALUES(3,False)");},3317,"Confirmation required");
    error([&]{flag->assign("ValidationRule",VbaValue::string("=True"));},3317);
    assert(flag->member("ValidationRule",{}).asText()=="=True Or Is Null");
    run("DELETE FROM BooleanFields WHERE ID=2");flag->assign("ValidationRule",VbaValue::string("Not In(False)"));
    error([&]{run("INSERT INTO BooleanFields VALUES(2,Null)");},3317,"Confirmation required");
    // Actual typed datasheet append: invalid drafts remain unstaged;
    // a valid Boolean uses canonical -1 storage and the same constraint.
    AccessTableModel model(nullptr,db);model.setTable("BooleanFields");model.setEditStrategy(QSqlTableModel::OnManualSubmit);assert(model.select());
    assert(!model.setTypedRecordBlock(model.rowCount(),{"ID","Enabled"},{{3,0}}));
    assert(model.lastError().nativeErrorCode()=="3317"&&!model.isDirty()&&model.rowCount()==1);
    assert(!model.setTypedRecordBlock(model.rowCount(),{"ID","Enabled"},{{3,QVariant{}}}));
    assert(model.lastError().nativeErrorCode()=="3317"&&!model.isDirty());
    assert(model.setTypedRecordBlock(model.rowCount(),{"ID","Enabled"},{{3,-1}}));
    assert(model.submitAll());model.clear();physical(3,-1);
    auto rows=dao->member("OpenRecordset",{VbaValue::string("BooleanFields")}).object;
    rows->member("MoveFirst",{});rows->member("Edit",{});rows->assignItem("Enabled",VbaValue::logical(false));
    error([&]{rows->member("Update",{});},3317,"Confirmation required");
    assert(!rows->item("Enabled").truthy()&&rows->member("EditMode",{}).asNumber()==1);physical(1,-1);
    rows->member("CancelUpdate",{});rows->member("Close",{});
    for(const auto* invalid:{"=Yes","=TrueX","=True;DELETE FROM BooleanFields","In(True,'False')","=Now()"})
        error([&]{flag->assign("ValidationRule",VbaValue::string(invalid));},3251);
    assert(flag->member("ValidationRule",{}).asText()=="Not In(False)");
    flag->assign("Name",VbaValue::string("Confirmed"));
    run("INSERT INTO BooleanFields(ID,Confirmed) VALUES(4,True)");
    assert(sql.exec("SELECT Confirmed FROM BooleanFields WHERE ID=4")&&sql.next()&&sql.value(0).toInt()==-1);sql.finish();
    assert(fields->member("Fields",{VbaValue::string("Confirmed")}).object->member("ValidationRule",{}).asText()=="Not In(False)");

    // Boolean record literals and lists preserve UNKNOWN until the final
    // rule decision, rather than allowing a negation of Null to succeed.
    auto record=dao->member("CreateTableDef",{VbaValue::string("BooleanRecords")}).object;
    field(record,"Flag",1);field(record,"Waiver",1);field(record,"Units",4);
    const std::string rule="(Flag In(True) And (Waiver Not In(True) Or Waiver Is Null)) Or (Flag Is Null And Waiver=True)";
    record->assign("ValidationRule",VbaValue::string(rule));record->assign("ValidationText",VbaValue::string("Invalid approval"));append(record);
    for(const auto* value:{"(True,False,1)","(True,Null,2)","(Null,True,3)"})run(std::string("INSERT INTO BooleanRecords VALUES")+value);
    for(const auto* value:{"(False,False,4)","(True,True,4)","(Null,Null,4)","(Null,False,4)"})
        error([&]{run(std::string("INSERT INTO BooleanRecords VALUES")+value);},3317,"Invalid approval");
    for(const auto* invalid:{"Units=True","Units In(False)","Flag=Yes","Flag Like True","Flag=True;DELETE FROM BooleanRecords"})
        error([&]{record->assign("ValidationRule",VbaValue::string(invalid));},QString(invalid)=="Flag=Yes"?3265:3251);
    assert(record->member("ValidationRule",{}).asText()==rule);
    assert(sql.exec("SELECT count(*) FROM BooleanRecords")&&sql.next()&&sql.value(0).toInt()==3);sql.finish();
    record->assign("ValidationRule",VbaValue::string("Flag Between True And True Or Flag Is Null"));
    run("INSERT INTO BooleanRecords VALUES(True,True,4)");
    error([&]{run("INSERT INTO BooleanRecords VALUES(False,False,5)");},3317,"Invalid approval");

    // A v2 record rule was allowed to resolve a bare True as a real
    // field name. Reconstruct that historical rule's exact physical CHECK;
    // do not reinterpret a saved rule while copying/renaming the table.
    auto legacy=dao->member("CreateTableDef",{VbaValue::string("LegacyBoolean")}).object;
    field(legacy,"Flag",1);field(legacy,"True",1);
    legacy->assign("ValidationRule",VbaValue::string("Flag=[True]"));append(legacy);
    run("INSERT INTO LegacyBoolean VALUES(False,False)");run("INSERT INTO LegacyBoolean VALUES(True,True)");
    assert(sql.exec("UPDATE main._la_table_validation SET definition=json_set(definition,'$.version',2,'$.rule','Flag=True') WHERE table_name='LegacyBoolean'"));sql.finish();
    // The designer submits both values. Editing the message without
    // changing the rule must not reinterpret a legacy field reference.
    updateNativeTableValidation(db,"LegacyBoolean","Flag=True","Legacy field comparison");
    assert(sql.exec("SELECT json_extract(definition,'$.version') FROM main._la_table_validation WHERE table_name='LegacyBoolean'")&&sql.next()&&sql.value(0).toInt()==2);sql.finish();
    auto legacyMessage=dao->member("TableDefs",{VbaValue::string("LegacyBoolean")}).object;
    assert(legacyMessage->member("ValidationText",{}).asText()=="Legacy field comparison");
    assert(copyNativeTable(db,"LegacyBoolean","LegacyBooleanCopy")=="LegacyBooleanCopy");
    auto old=dao->member("TableDefs",{VbaValue::string("LegacyBoolean")}).object;
    assert(old->member("ValidationRule",{}).asText()=="Flag=True");
    error([&]{old->assign("ValidationRule",VbaValue::string("Flag=True"));},3317);
    assert(sql.exec("SELECT json_extract(definition,'$.version') FROM main._la_table_validation WHERE table_name='LegacyBoolean'")&&sql.next()&&sql.value(0).toInt()==2);sql.finish();
    run("DELETE FROM LegacyBoolean WHERE Flag=False");old->assign("ValidationRule",VbaValue::string("Flag=True"));
    assert(sql.exec("SELECT json_extract(definition,'$.version') FROM main._la_table_validation WHERE table_name='LegacyBoolean'")&&sql.next()&&sql.value(0).toInt()==3);sql.finish();
    run("INSERT INTO LegacyBoolean VALUES(True,False)");
    error([&]{run("INSERT INTO LegacyBooleanCopy VALUES(True,False)");},3317);
    old->assign("ValidationRule",VbaValue::string("Flag=True Or Flag=[True]"));
    old->member("Fields",{VbaValue::string("True")}).object->assign("Name",VbaValue::string("Alternate"));
    const auto rewritten=old->member("ValidationRule",{}).asText();
    assert(rewritten.find("True")!=std::string::npos&&rewritten.find("[Alternate]")!=std::string::npos);
    run("INSERT INTO LegacyBoolean VALUES(False,False)");
    error([&]{run("INSERT INTO LegacyBoolean VALUES(False,True)");},3317);
}

void testNativeNumericValidation() {
    using linaccess::VbaValue;auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-validation");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);auto database=linaccess::makeDaoDatabase(db);auto table=database->member("CreateTableDef",{VbaValue::string("ValidationRows")}).object;
    auto id=table->member("CreateField",{VbaValue::string("ID"),VbaValue::integer(4)}).object;id->assign("Attributes",VbaValue::longInteger(16));table->member("Fields",{}).object->member("Append",{VbaValue::reference(id)});auto amount=table->member("CreateField",{VbaValue::string("Amount"),VbaValue::integer(4)}).object;amount->assign("ValidationRule",VbaValue::string(">=0 And <=10 Or Is Null"));amount->assign("ValidationText",VbaValue::string("Wert außerhalb des Bereichs 'ÄÖ'"));amount->assign("DefaultValue",VbaValue::string("5"));table->member("Fields",{}).object->member("Append",{VbaValue::reference(amount)});database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});assert(amount->member("ValidationRule",{}).asText()==">=0 And <=10 Or Is Null");
    const auto error=[](const std::function<void()>& operation,int expected) {int number=0;try {operation();}catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;}assert(number==expected);};database->member("Execute",{VbaValue::string("INSERT INTO ValidationRows DEFAULT VALUES")});database->member("Execute",{VbaValue::string("INSERT INTO ValidationRows(Amount) VALUES(10)")});database->member("Execute",{VbaValue::string("INSERT INTO ValidationRows(Amount) VALUES(NULL)")});error([&] {database->member("Execute",{VbaValue::string("UPDATE ValidationRows SET Amount=Amount+1")});},3317);assert(sql.exec("SELECT SUM(Amount),COUNT(*) FROM ValidationRows") && sql.next() && sql.value(0).toInt()==15 && sql.value(1).toInt()==3);sql.finish();
    auto rows=database->member("OpenRecordset",{VbaValue::string("ValidationRows")}).object;auto metadata=rows->member("Fields",{VbaValue::string("Amount")}).object;assert(metadata->member("ValidationRule",{}).asText()==">=0 And <=10 Or Is Null" && metadata->member("ValidationText",{}).asText()=="Wert außerhalb des Bereichs 'ÄÖ'");error([&] {metadata->assign("ValidationText",VbaValue::string("changed"));},383);rows->member("MoveFirst",{});rows->member("Edit",{});rows->assign("Amount",VbaValue::longInteger(11));{int number=0;std::string description;try {rows->member("Update",{});}catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;description=failure.what();}assert(number==3317 && description=="Wert außerhalb des Bereichs 'ÄÖ'");}assert(rows->item("Amount").asNumber()==11);rows->assign("Amount",VbaValue::longInteger(6));rows->member("Update",{});rows->member("Close",{});
    auto field=table->member("Fields",{VbaValue::string("Amount")}).object;error([&] {field->assign("ValidationRule",VbaValue::string("Between 0 And 5 Or Is Null"));},3317);assert(field->member("ValidationRule",{}).asText()==">=0 And <=10 Or Is Null");error([&] {field->assign("ValidationRule",VbaValue::string(">=0; DELETE FROM ValidationRows"));},3251);error([&] {field->assign("ValidationRule",VbaValue::string(">=1e999"));},3251);error([&] {field->assign("ValidationRule",VbaValue::string(">=0 Or"));},3251);error([&] {field->assign("ValidationText",VbaValue::string(std::string(256,'x')));},3251);field->assign("ValidationText",VbaValue::string("Neuer Bereich"));field->assign("ValidationRule",VbaValue::string("Between 0 And 12 Or Is Null"));assert(field->member("ValidationRule",{}).asText()=="Between 0 And 12 Or Is Null");database->member("Execute",{VbaValue::string("UPDATE ValidationRows SET Amount=12 WHERE Amount=10")});field->assign("Name",VbaValue::string("Measured"));table->assign("Name",VbaValue::string("RenamedValidation"));error([&] {database->member("Execute",{VbaValue::string("INSERT INTO RenamedValidation(Measured) VALUES(13)")});},3317);
    field=table->member("Fields",{VbaValue::string("Measured")}).object;field->assign("ValidationRule",VbaValue::string("<0 Or >=5 And <=12 Or Is Null"));database->member("Execute",{VbaValue::string("INSERT INTO RenamedValidation(Measured) VALUES(-2)")});error([&] {database->member("Execute",{VbaValue::string("INSERT INTO RenamedValidation(Measured) VALUES(3)")});},3317);field->assign("ValidationText",VbaValue::string(""));field->assign("ValidationRule",VbaValue::string(""));database->member("Execute",{VbaValue::string("INSERT INTO RenamedValidation(Measured) VALUES(13)")});assert(field->member("ValidationRule",{}).asText().empty());
    for(const int type:{1,2,3,6,7}) {auto checked=table->member("CreateField",{VbaValue::string(("N"+QString::number(type)).toStdString()),VbaValue::integer(type)}).object;checked->assign("ValidationRule",VbaValue::string(">=-1e0 And <=1 Or Is Null"));table->member("Fields",{}).object->member("Append",{VbaValue::reference(checked)});}database->member("Execute",{VbaValue::string("INSERT INTO RenamedValidation(N1,N2,N3,N6,N7) VALUES(True,1,-1,0.1,0.1)")});error([&] {database->member("Execute",{VbaValue::string("UPDATE RenamedValidation SET N7=2")});},3317);
}

void testNativeNullValidation() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-null-validation");db.setDatabaseName(":memory:");assert(db.open());
    auto database=makeDaoDatabase(db);QSqlQuery sql(db);
    const auto execute=[&](const std::string& query){database->member("Execute",{VbaValue::string(query)});};
    const auto error=[](const std::function<void()>& operation,int expected,const std::string& message={}) {
        int number=0;std::string actual;try{operation();}catch(const VbaRuntimeError& failure){number=failure.number;actual=failure.what();}
        assert(number==expected&&(message.empty()||actual==message));
    };
    auto table=database->member("CreateTableDef",{VbaValue::string("NullRules")}).object;
    const auto add=[&](const char* name,int type,const char* rule,const char* message) {
        auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(type)}).object;
        field->assign("ValidationRule",VbaValue::string(rule));field->assign("ValidationText",VbaValue::string(message));
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    };
    add("Qty",4,">=0","Qty required by rule");add("Stamp",8,">=#2000-01-01#","Date required by rule");add("Amount",5,"Between 0.0001 And 2.0001","Money required by rule");
    database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    error([&]{execute("INSERT INTO NullRules VALUES(NULL,#2025-01-01#,1.0001)");},3317,"Qty required by rule");
    error([&]{execute("INSERT INTO NullRules(Qty,Amount) VALUES(1,1.0001)");},3317,"Date required by rule");
    error([&]{execute("INSERT INTO NullRules VALUES(1,#2025-01-01#,NULL)");},3317,"Money required by rule");
    execute("INSERT INTO NullRules VALUES(1,#2025-01-01#,1.0001)");
    error([&]{execute("UPDATE NullRules SET Qty=NULL");},3317,"Qty required by rule");
    AccessTableModel model(nullptr,db);model.setTable("NullRules");model.setEditStrategy(QSqlTableModel::OnManualSubmit);assert(model.select());
    assert(!model.setTypedRecordBlock(model.rowCount(),{"Qty","Stamp","Amount"},{{QVariant{},QString("2025-01-01 00:00:00"),1.0}}));
    assert(model.lastError().nativeErrorCode()=="3317"&&!model.isDirty()&&model.rowCount()==1);model.clear();
    const auto field=[&](const char* name){return table->member("Fields",{VbaValue::string(name)}).object;};
    field("Qty")->assign("ValidationRule",VbaValue::string("Between 0 And 5 Or Is Null"));
    field("Stamp")->assign("ValidationRule",VbaValue::string("Between #2000-01-01# And #2099-01-01# Or Is Null"));
    field("Amount")->assign("ValidationRule",VbaValue::string("Between 0.0001 And 2.0001 Or Is Null"));
    execute("INSERT INTO NullRules VALUES(NULL,NULL,NULL)");
    error([&]{field("Qty")->assign("ValidationRule",VbaValue::string("Is Not Null"));},3317);
    assert(field("Qty")->member("ValidationRule",{}).asText()=="Between 0 And 5 Or Is Null");
    execute("UPDATE NullRules SET Qty=NULL");field("Qty")->assign("ValidationRule",VbaValue::string("Is Null"));
    error([&]{execute("UPDATE NullRules SET Qty=1");},3317);
    assert(sql.exec("SELECT COUNT(*) FROM NullRules WHERE Qty IS NULL")&&sql.next()&&sql.value(0).toInt()==2);sql.finish();
    // A previous LinAccess project has no strict-null marker and used the
    // old physical CHECK expression. Its existing rows must remain legal
    // unless the owner explicitly changes the rule.
    auto legacy=database->member("CreateTableDef",{VbaValue::string("LegacyNulls")}).object;
    auto value=legacy->member("CreateField",{VbaValue::string("Measured"),VbaValue::integer(4)}).object;
    value->assign("ValidationRule",VbaValue::string(">=0"));value->assign("ValidationText",VbaValue::string("legacy"));
    legacy->member("Fields",{}).object->member("Append",{VbaValue::reference(value)});
    database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(legacy)});
    const auto legacySql=compileAccessQuery("CREATE TABLE [LegacyNulls] ([Measured] INTEGER4 CHECK ([Measured] IS NULL OR (typeof([Measured])='integer' AND [Measured]=linaccess_jet_field_store('INTEGER4',[Measured]))) CHECK (linaccess_jet_validation(([Measured]>=0),'legacy')))").sql;
    assert(sql.exec("DROP TABLE LegacyNulls"));assert(sql.exec(legacySql));
    assert(sql.exec("UPDATE _la_table_schema SET definition=json_remove(definition,'$[0].native_validation_strict_null') WHERE table_name='LegacyNulls'"));
    execute("INSERT INTO LegacyNulls VALUES(NULL)");execute("INSERT INTO LegacyNulls VALUES(2)");
    const auto legacyField=[&]{return database->member("TableDefs",{VbaValue::string("LegacyNulls")}).object->member("Fields",{VbaValue::string("Measured")}).object;};
    legacyField()->assign("ValidationText",VbaValue::string("changed legacy message"));
    legacyField()->assign("ValidationRule",VbaValue::string(">=0"));
    execute("INSERT INTO LegacyNulls VALUES(NULL)");
    error([&]{legacyField()->assign("ValidationRule",VbaValue::string(">=1"));},3317);
    assert(legacyField()->member("ValidationRule",{}).asText()==">=0");
    legacyField()->assign("ValidationRule",VbaValue::string(">=1 Or Is Null"));
    execute("INSERT INTO LegacyNulls VALUES(NULL)");
    assert(sql.exec("SELECT COUNT(*) FROM LegacyNulls WHERE Measured IS NULL")&&sql.next()&&sql.value(0).toInt()==3);sql.finish();
    assert(sql.exec("SELECT json_extract(definition,'$[0].native_validation_strict_null') FROM _la_table_schema WHERE table_name='LegacyNulls'")&&sql.next()&&sql.value(0).toInt()==1);sql.finish();
}
void testGroupedNativeFieldValidation() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-grouped-field-validation");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    auto dao=makeDaoDatabase(db),table=dao->member("CreateTableDef",{VbaValue::string("GroupedFields")}).object;
    const auto add=[&](const char* name,int type,const std::string& rule) {
        auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(type),VbaValue::longInteger(type==10?40:0)}).object;
        field->assign("ValidationRule",VbaValue::string(rule));field->assign("ValidationText",VbaValue::string(name));
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    };
    const std::string number="((>=0 And <=2) Or In (10,12)) And Not (In (1)) Or Is Null";
    const std::string dates="In (#2025-01-01#,#2025-01-03#) Or (Between #2025-02-01# And #2025-02-28# And Is Not Null)";
    const std::string money="Not Between 1.0001 And 2.0001 And In (0.0001,1.0001,2.0002)";
    const std::string text=R"RULE(((Like "A*" Or In ("(Or)","O'Brien")) And Not (Like "*bad*")) Or Is Null)RULE";
    add("Qty",4,number);add("Stamp",8,dates);add("Amount",5,money);add("Code",10,text);
    dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    const auto execute=[&](const std::string& query){dao->member("Execute",{VbaValue::string(query)});};
    const auto error=[](const std::function<void()>& operation,int expected,const std::string& message={}) {
        int actual=0;std::string result;try{operation();}catch(const VbaRuntimeError& failure){actual=failure.number;result=failure.what();}
        assert(actual==expected&&(message.empty()||result==message));
    };
    execute("INSERT INTO GroupedFields VALUES(0,#2025-01-01#,0.0001,'A-good')");
    execute("INSERT INTO GroupedFields VALUES(2,#2025-01-03#,2.0002,'(Or)')");
    execute("INSERT INTO GroupedFields VALUES(10,#2025-02-15#,0.0001,'O''Brien')");
    execute("INSERT INTO GroupedFields VALUES(NULL,#2025-02-01#,0.0001,NULL)");
    error([&]{execute("INSERT INTO GroupedFields VALUES(1,#2025-01-01#,0.0001,'A-good')");},3317,"Qty");
    error([&]{execute("INSERT INTO GroupedFields VALUES(11,#2025-01-01#,0.0001,'A-good')");},3317,"Qty");
    error([&]{execute("INSERT INTO GroupedFields VALUES(12,#2025-03-01#,0.0001,'A-good')");},3317,"Stamp");
    error([&]{execute("INSERT INTO GroupedFields VALUES(12,NULL,0.0001,'A-good')");},3317,"Stamp");
    error([&]{execute("INSERT INTO GroupedFields VALUES(12,#2025-01-01#,1.0001,'A-good')");},3317,"Amount");
    error([&]{execute("INSERT INTO GroupedFields VALUES(12,#2025-01-01#,NULL,'A-good')");},3317,"Amount");
    error([&]{execute("INSERT INTO GroupedFields VALUES(12,#2025-01-01#,0.0001,'Abad')");},3317,"Code");
    const auto field=[&](const char* name){return table->member("Fields",{VbaValue::string(name)}).object;};
    error([&]{field("Code")->assign("ValidationRule",VbaValue::string(R"RULE(Not (Like "bad*"))RULE"));},3317);
    assert(field("Code")->member("ValidationRule",{}).asText()==text);
    for(const auto* rule:{"(>=0 Or)","(>=0",">=0)","()","Not ()","(>=0); DELETE FROM GroupedFields","In (1,2,)","In (1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17)","(((((((((>=0)))))))))"})
        error([&]{field("Qty")->assign("ValidationRule",VbaValue::string(rule));},3251);
    assert(field("Qty")->member("ValidationRule",{}).asText()==number);
    AccessTableModel model(nullptr,db);model.setTable("GroupedFields");model.setEditStrategy(QSqlTableModel::OnManualSubmit);assert(model.select());
    assert(!model.setTypedRecordBlock(model.rowCount(),{"Qty","Stamp","Amount","Code"},{{1,QString("2025-01-01 00:00:00"),0.0001,QString("A-good")}}));
    assert(!model.isDirty()&&model.rowCount()==4&&model.lastError().nativeErrorCode()=="3317");model.clear();
    field("Qty")->assign("ValidationRule",VbaValue::string("Not In (1,3,11) Or Is Null"));
    execute("INSERT INTO GroupedFields VALUES(12,#2025-01-01#,2.0002,'A-final')");
    assert(sql.exec("SELECT COUNT(*) FROM GroupedFields")&&sql.next()&&sql.value(0).toInt()==5);sql.finish();
}

void testNativeAccessDateLiterals() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-access-date-literals");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    auto dao=makeDaoDatabase(db),table=dao->member("CreateTableDef",{VbaValue::string("DateLiterals")}).object;
    const auto add=[&](const char* name,const char* defaultValue,const char* rule) {
        auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(8)}).object;
        field->assign("DefaultValue",VbaValue::string(defaultValue));
        if(*rule)field->assign("ValidationRule",VbaValue::string(rule));
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    };
    add("Stamp","#12/31/2003 6:05 PM#","Between #12/31/2003 6:05 PM# And #1/1/2004 12:00 AM#");
    add("Clock","#7:08 AM#","In (#7:08 AM#,#12:00 AM#,#12:00 PM#)");
    add("USDate","#1/2/2003#","");
    dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    const auto execute=[&](const std::string& query){dao->member("Execute",{VbaValue::string(query)});};
    const auto error=[](const std::function<void()>& operation,int expected){int actual=0;try{operation();}catch(const VbaRuntimeError& failure){actual=failure.number;}assert(actual==expected);};
    execute("INSERT INTO DateLiterals DEFAULT VALUES");
    assert(sql.exec("SELECT Stamp,Clock,USDate FROM DateLiterals")&&sql.next()&&sql.value(0).toString()=="2003-12-31 18:05:00"&&sql.value(1).toString()=="1899-12-30 07:08:00"&&sql.value(2).toString()=="2003-01-02 00:00:00");sql.finish();
    execute("INSERT INTO DateLiterals(Stamp,Clock) VALUES(#2004-01-01#,'1899-12-30 00:00:00')");
    error([&]{execute("INSERT INTO DateLiterals(Stamp) VALUES(#2004-01-12#)");},3317);
    error([&]{execute("UPDATE DateLiterals SET Clock='1899-12-30 07:09:00'");},3317);
    auto clock=table->member("Fields",{VbaValue::string("Clock")}).object;
    clock->assign("DefaultValue",VbaValue::string("=#12:00 PM#"));execute("INSERT INTO DateLiterals DEFAULT VALUES");
    assert(sql.exec("SELECT count(*) FROM DateLiterals WHERE Clock='1899-12-30 12:00:00'")&&sql.next()&&sql.value(0).toInt()==1);sql.finish();
    const auto originalDefault=clock->member("DefaultValue",{}).asText();assert(originalDefault=="=#12:00 PM#");
    for(const auto* value:{"#2/29/2003#","#31/12/2003#","#12/31/03#","#13:00 PM#","#25:00#","#12:60#","#12:00:60#","#0001-01-01#"})
        error([&]{clock->assign("DefaultValue",VbaValue::string(value));},3251);
    assert(clock->member("DefaultValue",{}).asText()==originalDefault);
    auto stamp=table->member("Fields",{VbaValue::string("Stamp")}).object;
    error([&]{stamp->assign("ValidationRule",VbaValue::string(">=#12/31/2003 6:06 PM#"));},3317);
    assert(stamp->member("ValidationRule",{}).asText()=="Between #12/31/2003 6:05 PM# And #1/1/2004 12:00 AM#");
    assert(sql.exec("SELECT count(*) FROM DateLiterals")&&sql.next()&&sql.value(0).toInt()==3);sql.finish();
}

void testNativeDateConstructorDefaults() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-date-constructor-default");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    auto dao=makeDaoDatabase(db),table=dao->member("CreateTableDef",{VbaValue::string("CalendarDefaults")}).object;
    const auto add=[&](const char* name,const char* defaultValue,const char* rule) {
        auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(8)}).object;
        field->assign("DefaultValue",VbaValue::string(defaultValue));field->assign("ValidationRule",VbaValue::string(rule));
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    };
    add("Stamp","=DateSerial(2024,3,0)","Between DateSerial(2024,2,1) And DateSerial(2024,3,0)");
    add("Clock","TimeSerial(25,2,3)","In (TimeSerial(25,2,3),TimeSerial(0,0,0))");
    dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    const auto execute=[&](const std::string& query){dao->member("Execute",{VbaValue::string(query)});};
    const auto error=[](const std::function<void()>& operation,int expected){int actual=0;std::string message;try{operation();}catch(const VbaRuntimeError& failure){actual=failure.number;message=failure.what();}if(actual!=expected)std::cerr<<"Date constructor expected "<<expected<<" got "<<actual<<" "<<message<<std::endl;assert(actual==expected);};
    execute("INSERT INTO CalendarDefaults DEFAULT VALUES");
    assert(sql.exec("SELECT Stamp,Clock FROM CalendarDefaults")&&sql.next()&&sql.value(0).toString()=="2024-02-29 00:00:00"&&sql.value(1).toString()=="1899-12-31 01:02:03");sql.finish();
    error([&]{execute("INSERT INTO CalendarDefaults(Stamp) VALUES(#2024-03-01#)");},3317);
    error([&]{execute("UPDATE CalendarDefaults SET Clock='1899-12-30 01:02:03'");},3317);
    auto stamp=table->member("Fields",{VbaValue::string("Stamp")}).object;
    const auto originalDefault=stamp->member("DefaultValue",{}).asText();
    assert(originalDefault=="=DateSerial(2024,3,0)");
    auto rows=dao->member("OpenRecordset",{VbaValue::string("CalendarDefaults")}).object;
    assert(rows->member("Fields",{VbaValue::string("Clock")}).object->member("DefaultValue",{}).asText()=="TimeSerial(25,2,3)");rows->member("Close",{});
    // A different expression which resolves to the same stored date must
    // retain its own authored spelling rather than being ignored.
    stamp->assign("DefaultValue",VbaValue::string("DateSerial(2024,2,29)"));
    assert(stamp->member("DefaultValue",{}).asText()=="DateSerial(2024,2,29)");
    stamp->assign("Required",VbaValue::logical(true));
    assert(stamp->member("DefaultValue",{}).asText()=="DateSerial(2024,2,29)");
    stamp->assign("DefaultValue",VbaValue::string(originalDefault));
    for(const auto* value:{"DateSerial(24,1,1)","DateSerial(100,1,0)","TimeSerial(32768,0,0)","DateSerial(Year(Date()),1,1)","DateSerial(2024,1,1): DeleteTable()","DateSerial(2024,2)","TimeSerial(1,2,3.5)"})
        error([&]{stamp->assign("DefaultValue",VbaValue::string(value));},3251);
    assert(stamp->member("DefaultValue",{}).asText()==originalDefault);
    stamp->assign("DefaultValue",VbaValue::string("DateSerial(2024,2,28)"));
    auto clock=table->member("Fields",{VbaValue::string("Clock")}).object;clock->assign("DefaultValue",VbaValue::string("TimeSerial(0,0,0)"));
    execute("INSERT INTO CalendarDefaults DEFAULT VALUES");
    assert(sql.exec("SELECT Stamp,Clock FROM CalendarDefaults ORDER BY Stamp")&&sql.next()&&sql.value(0).toString()=="2024-02-28 00:00:00"&&sql.value(1).toString()=="1899-12-30 00:00:00"&&sql.next()&&sql.value(0).toString()=="2024-02-29 00:00:00"&&sql.value(1).toString()=="1899-12-31 01:02:03");sql.finish();
    // The Clock schema update invalidated earlier field objects. Reacquire
    // Stamp before testing its own later rule migration.
    stamp=table->member("Fields",{VbaValue::string("Stamp")}).object;
    error([&]{stamp->assign("ValidationRule",VbaValue::string(">=DateSerial(2024,3,1)"));},3317);
    assert(stamp->member("ValidationRule",{}).asText()=="Between DateSerial(2024,2,1) And DateSerial(2024,3,0)");
    error([&]{stamp->assign("ValidationRule",VbaValue::string(">=DateSerial(Year(Date()),1,1)"));},3251);
    assert(sql.exec("SELECT count(*) FROM CalendarDefaults")&&sql.next()&&sql.value(0).toInt()==2);sql.finish();
    assert(stamp->member("DefaultValue",{}).asText()=="DateSerial(2024,2,28)");
    auto renamed=table->member("Fields",{VbaValue::string("Clock")}).object;renamed->assign("Name",VbaValue::string("Moment"));
    assert(renamed->member("DefaultValue",{}).asText()=="TimeSerial(0,0,0)");
    assert(sql.exec("SELECT definition FROM _la_table_schema WHERE table_name='CalendarDefaults'")&&sql.next());const auto metadata=sql.value(0);sql.finish();
    assert(sql.exec("UPDATE _la_table_schema SET definition=json_set(definition,'$[0].native_date_default_source','DateSerial(2024,3,1)') WHERE table_name='CalendarDefaults'"));
    error([&]{(void)table->member("Fields",{VbaValue::string("Stamp")}).object->member("DefaultValue",{});},3251);
    sql.prepare("UPDATE _la_table_schema SET definition=? WHERE table_name='CalendarDefaults'");sql.addBindValue(metadata);assert(sql.exec());sql.finish();
    assert(table->member("Fields",{VbaValue::string("Stamp")}).object->member("DefaultValue",{}).asText()=="DateSerial(2024,2,28)");
    // Copy the real native schema/data, not a CREATE TABLE AS projection.
    assert(copyNativeTable(db,"CalendarDefaults","CalendarDefaultsCopy")=="CalendarDefaultsCopy");
    auto copy=dao->member("TableDefs",{VbaValue::string("CalendarDefaultsCopy")}).object;
    auto copiedStamp=copy->member("Fields",{VbaValue::string("Stamp")}).object;
    assert(copiedStamp->member("DefaultValue",{}).asText()=="DateSerial(2024,2,28)");
    assert(copy->member("Fields",{VbaValue::string("Moment")}).object->member("DefaultValue",{}).asText()=="TimeSerial(0,0,0)");
    execute("INSERT INTO CalendarDefaultsCopy DEFAULT VALUES");
    copiedStamp->assign("DefaultValue",VbaValue::string("= DateSerial(2024,2,27)"));
    assert(copiedStamp->member("DefaultValue",{}).asText()=="= DateSerial(2024,2,27)");
    execute("INSERT INTO CalendarDefaultsCopy DEFAULT VALUES");execute("INSERT INTO CalendarDefaults DEFAULT VALUES");
    assert(sql.exec("SELECT Stamp,Moment FROM CalendarDefaultsCopy ORDER BY rowid")&&sql.next()&&sql.value(0).toString()=="2024-02-29 00:00:00"&&sql.value(1).toString()=="1899-12-31 01:02:03"&&sql.next()&&sql.value(0).toString()=="2024-02-28 00:00:00"&&sql.next()&&sql.value(0).toString()=="2024-02-28 00:00:00"&&sql.next()&&sql.value(0).toString()=="2024-02-27 00:00:00"&&!sql.next());sql.finish();
    assert(sql.exec("SELECT Stamp FROM CalendarDefaults ORDER BY rowid")&&sql.next()&&sql.value(0).toString()=="2024-02-29 00:00:00"&&sql.next()&&sql.value(0).toString()=="2024-02-28 00:00:00"&&sql.next()&&sql.value(0).toString()=="2024-02-28 00:00:00"&&!sql.next());sql.finish();
    assert(table->member("Fields",{VbaValue::string("Stamp")}).object->member("DefaultValue",{}).asText()=="DateSerial(2024,2,28)");
}
void testNativeRelativeDateDefaults() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-relative-date-default");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    auto dao=makeDaoDatabase(db),table=dao->member("CreateTableDef",{VbaValue::string("RelativeDates")}).object;
    const auto add=[&](const char* name,const std::string& defaultValue,const std::string& rule) {
        auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(8)}).object;
        field->assign("DefaultValue",VbaValue::string(defaultValue));if(!rule.empty())field->assign("ValidationRule",VbaValue::string(rule));
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    };
    const std::string due=R"DEFAULT(= DateAdd ("d",7, Date()))DEFAULT";
    add("Due",due,R"RULE(Between DateAdd("d",6,Date()) And DateAdd("d",8,Date()))RULE");
    add("Moment",R"DEFAULT(DateAdd("h",-2,Now()))DEFAULT","");
    dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    auto field=table->member("Fields",{VbaValue::string("Due")}).object;assert(field->member("DefaultValue",{}).asText()==due);
    const auto execute=[&](const std::string& query){dao->member("Execute",{VbaValue::string(query)});};
    const auto error=[](const std::function<void()>& operation,int expected){int actual=0;try{operation();}catch(const VbaRuntimeError& failure){actual=failure.number;}assert(actual==expected);};
    const auto before=QDateTime::currentDateTime();execute("INSERT INTO RelativeDates DEFAULT VALUES");const auto after=QDateTime::currentDateTime();
    assert(sql.exec("SELECT Due,Moment FROM RelativeDates")&&sql.next());const auto originalDue=sql.value(0).toString();const auto originalMoment=QDateTime::fromString(sql.value(1).toString(),"yyyy-MM-dd HH:mm:ss");sql.finish();
    assert(originalDue==before.date().addDays(7).toString(Qt::ISODate)+" 00:00:00"||originalDue==after.date().addDays(7).toString(Qt::ISODate)+" 00:00:00");
    assert(originalMoment.isValid()&&originalMoment.toSecsSinceEpoch()>=before.addSecs(-7200).toSecsSinceEpoch()&&originalMoment.toSecsSinceEpoch()<=after.addSecs(-7200).toSecsSinceEpoch());
    error([&]{execute("INSERT INTO RelativeDates(Due) VALUES(#2000-01-01#)");},3317);
    auto rows=dao->member("OpenRecordset",{VbaValue::string("RelativeDates")}).object;rows->member("AddNew",{});
    const auto frozen=sqlFieldValue(rows->item("Due"),"DATETIME").toString();
    const auto frozenMoment=sqlFieldValue(rows->item("Moment"),"DATETIME").toString();rows->member("Update",{});
    assert(sql.exec("SELECT Due,Moment FROM RelativeDates ORDER BY rowid DESC LIMIT 1")&&sql.next()&&sql.value(0).toString()==frozen&&sql.value(1).toString()==frozenMoment);sql.finish();rows->member("Close",{});
    for(const auto* value:{R"DEFAULT(DateAdd("bad",7,Date()))DEFAULT",R"DEFAULT(DateAdd("d",Rnd(),Date()))DEFAULT",R"DEFAULT(DateAdd("d",1.5,Date()))DEFAULT",R"DEFAULT(DateAdd("d",7,Other()))DEFAULT"})
        error([&]{field->assign("DefaultValue",VbaValue::string(value));},3251);
    assert(field->member("DefaultValue",{}).asText()==due);
    field->assign("DefaultValue",VbaValue::string(R"DEFAULT(DateAdd("d",6,Date()))DEFAULT"));execute("INSERT INTO RelativeDates DEFAULT VALUES");
    assert(sql.exec("SELECT Due FROM RelativeDates ORDER BY rowid")&&sql.next()&&sql.value(0).toString()==originalDue&&sql.next()&&sql.value(0).toString()==frozen&&sql.next()&&sql.value(0).toString()==QDate::currentDate().addDays(6).toString(Qt::ISODate)+" 00:00:00");sql.finish();
    error([&]{field->assign("ValidationRule",VbaValue::string(R"RULE(>=DateAdd("d",9,Date()))RULE"));},3317);
    assert(sql.exec("SELECT count(*) FROM RelativeDates")&&sql.next()&&sql.value(0).toInt()==3);sql.finish();
    assert(copyNativeTable(db,"RelativeDates","RelativeDatesCopy")=="RelativeDatesCopy");
    auto copy=dao->member("TableDefs",{VbaValue::string("RelativeDatesCopy")}).object;
    auto copiedDue=copy->member("Fields",{VbaValue::string("Due")}).object;
    assert(copiedDue->member("DefaultValue",{}).asText()==R"DEFAULT(DateAdd("d",6,Date()))DEFAULT");
    assert(copy->member("Fields",{VbaValue::string("Moment")}).object->member("DefaultValue",{}).asText()==R"DEFAULT(DateAdd("h",-2,Now()))DEFAULT");
    copiedDue->assign("DefaultValue",VbaValue::string("= Date() + 8"));
    copiedDue->assign("ValidationRule",VbaValue::string("Between Date()+6 And Date()+8"));
    assert(copiedDue->member("DefaultValue",{}).asText()=="= Date() + 8");
    auto copiedMoment=copy->member("Fields",{VbaValue::string("Moment")}).object;
    copiedMoment->assign("DefaultValue",VbaValue::string("Now() - 2"));
    const auto copyBefore=QDateTime::currentDateTime();execute("INSERT INTO RelativeDatesCopy DEFAULT VALUES");const auto copyAfter=QDateTime::currentDateTime();
    assert(sql.exec("SELECT Due,Moment FROM RelativeDatesCopy ORDER BY rowid")&&sql.next()&&sql.value(0).toString()==originalDue&&sql.next()&&sql.value(0).toString()==frozen&&sql.value(1).toString()==frozenMoment&&sql.next()&&sql.next());
    const auto copiedDate=sql.value(0).toString();const auto copiedTime=QDateTime::fromString(sql.value(1).toString(),"yyyy-MM-dd HH:mm:ss");assert(!sql.next());sql.finish();
    assert(copiedDate==copyBefore.date().addDays(8).toString(Qt::ISODate)+" 00:00:00"||copiedDate==copyAfter.date().addDays(8).toString(Qt::ISODate)+" 00:00:00");
    assert(copiedTime.isValid()&&copiedTime.toSecsSinceEpoch()>=copyBefore.addDays(-2).toSecsSinceEpoch()&&copiedTime.toSecsSinceEpoch()<=copyAfter.addDays(-2).toSecsSinceEpoch());
    copiedDue=copy->member("Fields",{VbaValue::string("Due")}).object;
    for(const auto* value:{"Date()+1.5","Now()+Rnd()","Date()+100000","Time()+1","Date()+1+2"})
        error([&]{copiedDue->assign("DefaultValue",VbaValue::string(value));},3251);
    error([&]{execute("INSERT INTO RelativeDatesCopy(Due) VALUES(#2000-01-01#)");},3317);
    assert(copiedDue->member("DefaultValue",{}).asText()=="= Date() + 8");
    assert(table->member("Fields",{VbaValue::string("Due")}).object->member("DefaultValue",{}).asText()==R"DEFAULT(DateAdd("d",6,Date()))DEFAULT");
    execute("INSERT INTO RelativeDates DEFAULT VALUES");
    assert(sql.exec("SELECT Due FROM RelativeDates ORDER BY rowid DESC LIMIT 1")&&sql.next()&&sql.value(0).toString()==QDate::currentDate().addDays(6).toString(Qt::ISODate)+" 00:00:00");sql.finish();
}
void testNativeDateRelations() {
    using linaccess::VbaValue;auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-date-relations");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);assert(sql.exec("PRAGMA foreign_keys=ON"));auto database=linaccess::makeDaoDatabase(db);
    for(const auto* name:{"DateParent","DateChild"}) {auto table=database->member("CreateTableDef",{VbaValue::string(name)}).object;table->member("Fields",{}).object->member("Append",{table->member("CreateField",{VbaValue::string("KeyValue"),VbaValue::integer(8)})});if(QString(name)=="DateParent") {auto key=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;key->assign("Primary",VbaValue::logical(true));key->member("Fields",{}).object->member("Append",{key->member("CreateField",{VbaValue::string("KeyValue")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(key)});}else {auto clock=table->member("CreateField",{VbaValue::string("Moment"),VbaValue::integer(8)}).object;clock->assign("DefaultValue",VbaValue::string("Now()"));table->member("Fields",{}).object->member("Append",{VbaValue::reference(clock)});table->member("Fields",{}).object->member("Append",{table->member("CreateField",{VbaValue::string("Payload"),VbaValue::integer(11)})});}database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});assert(linaccess::nativeFieldHasCanonicalDateStorage(db,name,"KeyValue"));}
    database->member("Execute",{VbaValue::string("INSERT INTO DateParent VALUES('2026-11-08')")});sql.prepare("INSERT INTO DateChild(KeyValue,Payload) VALUES(?,?)");sql.addBindValue("2026-11-08 00:00:00");sql.addBindValue(QByteArray::fromHex("0001ff"));assert(sql.exec());sql.finish();database->member("Execute",{VbaValue::string("INSERT INTO DateChild(KeyValue) VALUES(NULL)")});assert(sql.exec("SELECT Moment FROM DateChild WHERE KeyValue IS NOT NULL") && sql.next());const auto frozen=sql.value(0).toString();sql.finish();
    const auto relation=[&](const char* name,const char* parent) {auto result=database->member("CreateRelation",{VbaValue::string(name),VbaValue::string(parent),VbaValue::string("DateChild"),VbaValue::longInteger(256|4096)}).object;auto pair=result->member("CreateField",{VbaValue::string("KeyValue")}).object;pair->assign("ForeignName",VbaValue::string("KeyValue"));result->member("Fields",{}).object->member("Append",{VbaValue::reference(pair)});return result;};auto mapping=relation("DateMapping","DateParent");database->member("Relations",{}).object->member("Append",{VbaValue::reference(mapping)});
    const auto error=[](const std::function<void()>& operation,int expected) {int number=0;try {operation();}catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;}assert(number==expected);};error([&] {database->member("Execute",{VbaValue::string("INSERT INTO DateChild(KeyValue) VALUES('2026-11-10')")});},3146);error([&] {database->member("Execute",{VbaValue::string("INSERT INTO DateParent VALUES('2026-11-08 00:00:00')")});},3022);
    database->member("Execute",{VbaValue::string("UPDATE DateParent SET KeyValue='2026-11-09'")});assert(sql.exec("SELECT KeyValue,Moment,Payload FROM DateChild WHERE KeyValue IS NOT NULL") && sql.next() && sql.value(0).toString()=="2026-11-09 00:00:00" && sql.value(1).toString()==frozen && sql.value(2).toByteArray()==QByteArray::fromHex("0001ff"));sql.finish();database->member("Execute",{VbaValue::string("DELETE FROM DateParent")});assert(sql.exec("SELECT COUNT(*) FROM DateChild WHERE KeyValue IS NULL") && sql.next() && sql.value(0).toInt()==1);sql.finish();database->member("Relations",{}).object->member("Delete",{VbaValue::string("DateMapping")});
    assert(sql.exec("CREATE TABLE LegacyDateParent(KeyValue DATETIME NOT NULL UNIQUE)"));const QJsonArray metadata{QJsonObject{{"name","KeyValue"},{"source_type","DATETIME"},{"source_origin","DAO_NATIVE"},{"native_attributes",1},{"native_required",true}}};sql.prepare("INSERT INTO _la_table_schema VALUES('LegacyDateParent',?)");sql.addBindValue(QJsonDocument(metadata).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();assert(!linaccess::nativeFieldHasCanonicalDateStorage(db,"LegacyDateParent","KeyValue"));auto unsupported=relation("LegacyDateMapping","LegacyDateParent");error([&] {database->member("Relations",{}).object->member("Append",{VbaValue::reference(unsupported)});},3251);assert(database->member("Relations",{}).object->member("Count",{}).asNumber()==0);
}

void testNativeCalculatedTableDefaults() {
    using namespace linaccess;
    QTemporaryDir tmp;assert(tmp.isValid());
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-calculated-defaults");db.setDatabaseName(tmp.filePath("calculated.linaccess"));assert(db.open());
    auto dao=makeDaoDatabase(db);auto builder=dao->member("CreateTableDef",{VbaValue::string("CalculatedRows")}).object;
    const auto add=[&](const char* name,int type,const char* expression){
        auto field=builder->member("CreateField",{VbaValue::string(name),VbaValue::integer(type),VbaValue::integer(type==10?20:0)}).object;
        if(QString(name)=="ID")field->assign("Attributes",VbaValue::longInteger(16));
        if(expression){field->assign("DefaultValue",VbaValue::string(expression));assert(field->member("DefaultValue",{}).asText()==expression);}
        builder->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    };
    add("ID",4,nullptr);add("Qty",4,"= 2 * (3+4)");add("Price",5,R"DEF(CCur("12.34") + CCur("0.0001"))DEF");
    add("Label",10,R"DEF("O'Brien-" & CStr(4))DEF");add("Active",1,"2 > 1");add("Optional",4,"IIf(True,Null,7)");add("Ratio",6,"Round(1.2345,2)");
    dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(builder)});
    auto table=dao->member("TableDefs",{VbaValue::string("CalculatedRows")}).object;
    const auto field=[&](const char* name){return table->member("Fields",{VbaValue::string(name)}).object;};
    assert(field("Qty")->member("DefaultValue",{}).asText()=="= 2 * (3+4)");
    assert(field("Price")->member("DefaultValue",{}).asText()==R"DEF(CCur("12.34") + CCur("0.0001"))DEF");
    assert(field("Label")->member("DefaultValue",{}).asText()==R"DEF("O'Brien-" & CStr(4))DEF");
    const auto execute=[&](const char* sql){dao->member("Execute",{VbaValue::string(sql)});};
    QSqlQuery sql(db);execute("INSERT INTO CalculatedRows DEFAULT VALUES");
    auto rows=dao->member("OpenRecordset",{VbaValue::string("CalculatedRows"),VbaValue::integer(2)}).object;
    rows->member("AddNew",{});assert(rows->item("Qty").asNumber()==14&&rows->item("Label").asText()=="O'Brien-4"&&rows->item("Price").currencyUnits==123401&&rows->item("Active").truthy()&&rows->item("Optional").kind==VbaValue::Kind::Null&&rows->item("Ratio").asNumber()==static_cast<double>(1.23f));
    rows->member("Update",{});rows->member("Close",{});rows.reset();
    auto quantity=field("Qty");
    const auto refuse=[&](const auto& operation){bool rejected=false;try{operation();}catch(const VbaRuntimeError&){rejected=true;}assert(rejected);};
    for(const auto* expression:{"Date()","CInt(Now())","IIf(True,5,Date())","[Price]+1","DLookup(\"Qty\",\"CalculatedRows\")","Rnd()","2147483647+1"})
        refuse([&]{quantity->assign("DefaultValue",VbaValue::string(expression));});
    assert(quantity->member("DefaultValue",{}).asText()=="= 2 * (3+4)");
    quantity->assign("DefaultValue",VbaValue::string("CLng(20)+1"));quantity->assign("Required",VbaValue::logical(true));execute("INSERT INTO CalculatedRows DEFAULT VALUES");
    assert(quantity->member("DefaultValue",{}).asText()=="CLng(20)+1");
    assert(sql.exec("SELECT Qty,Price,Label,Active,Optional,Ratio FROM CalculatedRows ORDER BY ID"));
    for(int i=0;i<3;++i){assert(sql.next()&&sql.value(0).toInt()==(i<2?14:21)&&qtFieldValue(sql.value(1),"CURRENCY_REAL").currencyUnits==123401&&sql.value(2).toString()=="O'Brien-4"&&sql.value(3).toInt()==-1&&sql.value(4).isNull()&&sql.value(5).toDouble()==static_cast<double>(1.23f));}assert(!sql.next());sql.finish();
    assert(copyNativeTable(db,"CalculatedRows","CalculatedCopy")=="CalculatedCopy");
    auto copy=dao->member("TableDefs",{VbaValue::string("CalculatedCopy")}).object;
    assert(copy->member("Fields",{VbaValue::string("Qty")}).object->member("DefaultValue",{}).asText()=="CLng(20)+1");
    assert(copy->member("Fields",{VbaValue::string("Price")}).object->member("DefaultValue",{}).asText()==R"DEF(CCur("12.34") + CCur("0.0001"))DEF");
    auto price=field("Price");price->assign("DefaultValue",VbaValue::string("CCur(5) + CCur(\"0.0002\")"));execute("INSERT INTO CalculatedRows DEFAULT VALUES");
    assert(price->member("DefaultValue",{}).asText()=="CCur(5) + CCur(\"0.0002\")");
    quantity=field("Qty");quantity->assign("DefaultValue",VbaValue::string("9"));execute("INSERT INTO CalculatedRows DEFAULT VALUES");
    assert(quantity->member("DefaultValue",{}).asText()=="9");
    assert(sql.exec("SELECT Qty,Price FROM CalculatedRows ORDER BY ID DESC LIMIT 1")&&sql.next()&&sql.value(0).toInt()==9&&qtFieldValue(sql.value(1),"CURRENCY_REAL").currencyUnits==50002);sql.finish();
    // Metadata is evidence, not an instruction to run arbitrary expressions.
    assert(sql.exec("SELECT definition FROM _la_table_schema WHERE table_name='CalculatedRows'")&&sql.next());const auto original=sql.value(0);auto metadata=QJsonDocument::fromJson(original.toByteArray()).array();sql.finish();
    for(int i=0;i<metadata.size();++i){auto item=metadata[i].toObject();if(item["name"].toString()=="Price"){item.insert("native_scalar_default_source","CCur(99)");metadata[i]=item;}}
    const auto writeMetadata=[&](const QVariant& data){assert(sql.prepare("UPDATE _la_table_schema SET definition=? WHERE table_name='CalculatedRows'"));sql.addBindValue(data);assert(sql.exec());sql.finish();};
    writeMetadata(QJsonDocument(metadata).toJson(QJsonDocument::Compact));refuse([&]{(void)field("Price")->member("DefaultValue",{});});writeMetadata(original);
    assert(field("Price")->member("DefaultValue",{}).asText()=="CCur(5) + CCur(\"0.0002\")");
    db.close();assert(db.open());auto reopened=makeDaoDatabase(db)->member("TableDefs",{VbaValue::string("CalculatedRows")}).object;
    assert(reopened->member("Fields",{VbaValue::string("Price")}).object->member("DefaultValue",{}).asText()=="CCur(5) + CCur(\"0.0002\")");db.close();
}
void testNativeDateDefaults() {
    using linaccess::VbaValue;auto db=QSqlDatabase::addDatabase("QSQLITE","dao-native-date-defaults");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);auto database=linaccess::makeDaoDatabase(db);auto table=database->member("CreateTableDef",{VbaValue::string("DateRows")}).object;
    auto id=table->member("CreateField",{VbaValue::string("ID"),VbaValue::integer(4)}).object;id->assign("Attributes",VbaValue::longInteger(16));table->member("Fields",{}).object->member("Append",{VbaValue::reference(id)});
    for(const auto& item:std::vector<std::pair<const char*,const char*>>{{"Today","Date()"},{"Moment","= Now ( )"},{"Clock","Time()"},{"Fixed","= #2026-11-08#"}}) {auto field=table->member("CreateField",{VbaValue::string(item.first),VbaValue::integer(8)}).object;field->assign("DefaultValue",VbaValue::string(item.second));table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});}database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    assert(table->member("Fields",{VbaValue::string("Moment")}).object->member("DefaultValue",{}).asText()=="= Now ( )");const auto before=QDateTime::currentDateTime();database->member("Execute",{VbaValue::string("INSERT INTO DateRows DEFAULT VALUES")});const auto after=QDateTime::currentDateTime();
    assert(sql.exec("SELECT Today,Moment,Clock,Fixed FROM DateRows") && sql.next());const auto today=sql.value(0).toString();const auto moment=QDateTime::fromString(sql.value(1).toString(),"yyyy-MM-dd HH:mm:ss");const auto clock=sql.value(2).toString();assert(today==before.date().toString(Qt::ISODate)+" 00:00:00" || today==after.date().toString(Qt::ISODate)+" 00:00:00");assert(moment.isValid() && moment.toSecsSinceEpoch()>=before.toSecsSinceEpoch() && moment.toSecsSinceEpoch()<=after.toSecsSinceEpoch());assert(clock.startsWith("1899-12-30 ") && QTime::fromString(clock.mid(11),"HH:mm:ss").isValid());assert(sql.value(3).toString()=="2026-11-08 00:00:00");sql.finish();
    auto rows=database->member("OpenRecordset",{VbaValue::string("DateRows")}).object;rows->member("AddNew",{});assert(rows->item("Today").kind==VbaValue::Kind::Date && rows->item("Moment").kind==VbaValue::Kind::Date && rows->item("Clock").kind==VbaValue::Kind::Date);const auto frozen=linaccess::sqlFieldValue(rows->item("Moment"),"DATETIME").toString();rows->member("Update",{});assert(sql.exec("SELECT Moment FROM DateRows WHERE ID=2") && sql.next() && sql.value(0).toString()==frozen);sql.finish();rows->member("AddNew",{});rows->assign("Moment",VbaValue{});rows->member("Update",{});assert(sql.exec("SELECT Moment FROM DateRows WHERE ID=3") && sql.next() && sql.value(0).isNull());sql.finish();
    const auto literals=linaccess::nativeTableLiteralDefaults(db,"DateRows");assert(!literals.contains("moment") && literals.value("fixed").toString()=="2026-11-08 00:00:00");const auto dates=linaccess::nativeTableDateDefaults(db,"DateRows");assert(dates.size()==4 && !dates.contains("id"));assert(sql.exec("SELECT value FROM _la_counter32_sequences WHERE table_name='DateRows'") && sql.next() && sql.value(0).toInt()==3);sql.finish();
    auto fixed=table->member("Fields",{VbaValue::string("Fixed")}).object;int invalid=0;try {fixed->assign("DefaultValue",VbaValue::string("#2026-02-30#"));}catch(const linaccess::VbaRuntimeError& failure) {invalid=failure.number;}assert(invalid==3251);fixed->assign("DefaultValue",VbaValue::string("= #2026-11-09 12:30#"));
    auto field=table->member("Fields",{VbaValue::string("Moment")}).object;field->assign("DefaultValue",VbaValue::string("Date()"));assert(field->member("DefaultValue",{}).asText()=="Date()");int number=0;try {field->assign("DefaultValue",VbaValue::string("UnsupportedClock()"));}catch(const linaccess::VbaRuntimeError& failure) {number=failure.number;}assert(number==3251 && field->member("DefaultValue",{}).asText()=="Date()");
    rows->member("Requery",{});rows->member("AddNew",{});assert(linaccess::sqlFieldValue(rows->item("Moment"),"DATETIME").toString().endsWith(" 00:00:00"));rows->member("CancelUpdate",{});table->assign("Name",VbaValue::string("RenamedDates"));database->member("Execute",{VbaValue::string("INSERT INTO RenamedDates DEFAULT VALUES")});assert(sql.exec("SELECT Moment FROM RenamedDates WHERE ID=5") && sql.next() && sql.value(0).toString().endsWith(" 00:00:00"));sql.finish();
    assert(sql.exec("SELECT Fixed FROM RenamedDates WHERE ID=5") && sql.next() && sql.value(0).toString()=="2026-11-09 12:30:00");sql.finish();assert(linaccess::accessLiteralDefaultSql(" = 7 ")==QString("7") && linaccess::accessLiteralDefaultSql("=True")==QString("-1") && linaccess::accessLiteralDefaultSql("=\"a=b\"")==QString("'a=b'"));
    assert(!sql.exec("INSERT INTO RenamedDates(Fixed) VALUES('2026-11-08')"));assert(sql.exec("SELECT Moment FROM RenamedDates WHERE ID=2") && sql.next() && sql.value(0).toString()==frozen);sql.finish();
}

void testProjectErrorContexts() {
    using namespace linaccess;
    const QString firstName="native-error-first",secondName="native-error-second";
    {
        auto first=QSqlDatabase::addDatabase("QSQLITE",firstName),second=QSqlDatabase::addDatabase("QSQLITE",secondName);
        first.setDatabaseName(":memory:");second.setDatabaseName(":memory:");assert(first.open() && second.open());
        auto one=projectVbaErrorObject(first),same=projectVbaErrorObject(first),other=projectVbaErrorObject(second);
        assert(one==same && one!=other);one->assign("Number",VbaValue::longInteger(901));assert(same->member("Number",{}).number==901 && other->member("Number",{}).number==0);
        resetVbaProjectState(first);int code=0;try{(void)one->member("Number",{});}catch(const VbaRuntimeError& error){code=error.number;}assert(code==3420);
        auto replacement=projectVbaErrorObject(first);assert(replacement!=one && replacement->member("Number",{}).number==0);
        first.close();code=0;try{replacement->assign("Number",VbaValue::longInteger(902));}catch(const VbaRuntimeError& error){code=error.number;}assert(code==3420);assert(other->member("Number",{}).number==0);
        second.close();
    }
    QSqlDatabase::removeDatabase(firstName);QSqlDatabase::removeDatabase(secondName);
}
void testNativeDaoArrays() {
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-dao-arrays");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);assert(sql.exec("CREATE TABLE native_array_rows(id INTEGER PRIMARY KEY,value INTEGER)"));assert(sql.exec("INSERT INTO native_array_rows VALUES(1,17),(2,23)"));Host host(db);
    const auto bangFields=linaccess::executeVbaProcedure(R"VBA(Sub SingleBangFields()
Dim rows As DAO.Recordset
Dim mask!
mask!=7
Set rows=CurrentDb.OpenRecordset("SELECT 2 AS [And]")
Me!ActualBangField=CStr(rows!And+1) & ":" & CStr(mask! And 3)
rows.Close
End Sub
)VBA","SingleBangFields",host);
    if(bangFields.status!=linaccess::VbaExecutionStatus::Completed) std::cerr << "DAO Single/bang: " << bangFields.errorNumber << "/" << bangFields.line << " " << bangFields.explanation << "\n";
    assert(bangFields.status==linaccess::VbaExecutionStatus::Completed && host.fields["ActualBangField"]=="3:3");

    const std::string source=R"VBA(Option Explicit
Private Sub GrowDatabases(ByRef items() As DAO.Database)
ReDim Preserve items(1 To 2)
Set items(2)=CurrentDb
End Sub
Private Function DatabaseArray As DAO.Database()
Dim items(1 To 1) As DAO.Database
Set items(1)=CurrentDb
DatabaseArray=items
End Function
Function NativeDaoArrayProbe As Long
Dim dbs() As DAO.Database, sets(0 To 0) As DAO.Recordset, fields(0 To 0) As DAO.Field, current As DAO.Database, item As Variant
ReDim dbs(1 To 1)
Set current=CurrentDb
Set dbs(1)=current
If Not dbs(1) Is current Then Err.Raise 5
Set sets(0)=dbs(1).OpenRecordset("SELECT id,value FROM native_array_rows ORDER BY id",dbOpenSnapshot)
Set fields(0)=sets(0).Fields("value")
NativeDaoArrayProbe=fields(0).Value
sets(0).MoveNext
NativeDaoArrayProbe=NativeDaoArrayProbe+fields(0).Value
GrowDatabases dbs
If TypeName(dbs)<>"Database()" Or TypeName(sets)<>"Recordset()" Or TypeName(fields)<>"Field()" Then Err.Raise 5
If VarType(dbs)<>8201 Then Err.Raise 5
NativeDaoArrayProbe=NativeDaoArrayProbe+UBound(dbs)+sets(0).Type
For Each item In DatabaseArray()
If Not TypeOf item Is DAO.Database Then Err.Raise 5
NativeDaoArrayProbe=NativeDaoArrayProbe+1
Next
On Error Resume Next
Set sets(0)=CurrentDb
NativeDaoArrayProbe=NativeDaoArrayProbe+Err.Number
On Error GoTo 0
sets(0).Close
End Function
Function ClosedDaoArrayProbe As Long
Dim sets(0 To 0) As DAO.Recordset, fields(0 To 0) As DAO.Field
Set sets(0)=CurrentDb.OpenRecordset("native_array_rows")
Set fields(0)=sets(0).Fields("value")
sets(0).Close
On Error Resume Next
ClosedDaoArrayProbe=fields(0).Value
ClosedDaoArrayProbe=Err.Number
End Function
)VBA";
    for(const auto& probe:std::vector<std::pair<const char*,int>>{{"NativeDaoArrayProbe",60},{"ClosedDaoArrayProbe",3420}}) {const auto result=linaccess::executeVbaProcedure(source,probe.first,host);if(result.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"DAO array "<<probe.first<<": "<<result.explanation<<" line "<<result.line<<" error "<<result.errorNumber<<"\n";assert(result.status==linaccess::VbaExecutionStatus::Completed && result.typedReturnValue->number==probe.second);}
}
void testImportedQueryOverlay() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());
    const auto path=directory.filePath("query-overlay.linaccess");
    auto db=QSqlDatabase::addDatabase("QSQLITE","query-overlay");db.setDatabaseName(path);assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,value INTEGER)"));
    assert(q.exec("INSERT INTO records VALUES (1,9),(2,8)"));
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,status TEXT,format TEXT,source_bytes BLOB,source_sha256 TEXT)"));
    const QString origin(64,'a');const QByteArray source("SELECT id,value FROM records ORDER BY id"),dependent("SELECT id,value FROM OriginalQuery ORDER BY id");
    for(const auto& entry:QVector<QPair<QString,QByteArray>>{{"OriginalQuery",source},{"DependentQuery",dependent}}) {
        assert(q.prepare("INSERT INTO _la_access_artifacts(kind,name,status,format,source_bytes,source_sha256) VALUES('query',?,'source_only','access-query-sql',?,?)"));
        q.addBindValue(entry.first);q.addBindValue(entry.second);q.addBindValue(origin);assert(q.exec());q.finish();
    }
    assert(installAccessQueryViews(db)==2);
    const auto baseline=importedQuerySourceRevision(db,"OriginalQuery");assert(baseline);
    auto database=makeDaoDatabase(db),catalog=database->member("QueryDefs",{}).object;
    const auto get=[&](const char* name){return catalog->item(name).object;};
    const auto checkRows=[&](const std::shared_ptr<VbaObject>& def,int count,int first) {
        auto rs=def->member("OpenRecordset",{VbaValue::integer(4)}).object;
        assert(!rs->member("EOF",{}).truthy()&&rs->item("id").asNumber()==first);
        rs->member("MoveLast",{});assert(rs->member("RecordCount",{}).asNumber()==count);rs->member("Close",{});
    };
    const auto getDefinition=[&] {
        QSqlQuery read(db);assert(read.exec("SELECT definition FROM main._la_objects WHERE kind='query' AND name='OriginalQuery'"));
        assert(read.next());return read.value(0).toString();
    };
    const auto old=get("OriginalQuery"),dependentHandle=get("DependentQuery");
    assert(catalog->member("Count",{}).asNumber()==2);checkRows(old,2,1);checkRows(dependentHandle,2,1);
    const auto reject=[&](const auto& operation,int expected){int error=0;try{operation();}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==expected);};
    reject([&]{(void)storeImportedQueryOverlay(db,*baseline,"DELETE FROM records");},3251);
    reject([&]{(void)storeImportedQueryOverlay(db,*baseline,"SELECT * FROM missing_table");},3251);
    bool activeOwned=false;assert(accessQuerySource(db,"OriginalQuery",nullptr,&activeOwned)==baseline->sql&&!activeOwned);
    assert(catalog->member("Count",{}).asNumber()==2);checkRows(dependentHandle,2,1);
    const auto setSourceHash=[&](const QString& hash){
        assert(q.prepare("UPDATE main._la_access_artifacts SET source_sha256=? WHERE kind='query' AND name='OriginalQuery'"));
        q.addBindValue(hash);assert(q.exec()&&q.numRowsAffected()==1);q.finish();
    };
    setSourceHash(QString(64,'b'));reject([&]{(void)storeImportedQueryOverlay(db,*baseline,"SELECT id,value FROM records WHERE id=2");},3420);setSourceHash(origin);
    auto encoded=storeImportedQueryOverlay(db,*baseline,"SELECT id,value FROM records WHERE id=2");
    assert(encoded==getDefinition()&&importedQuerySourceRevision(db,"OriginalQuery")==baseline);
    assert(catalog->member("Count",{}).asNumber()==2);
    reject([&]{(void)old->member("SQL",{});},3420);
    const auto active=get("OriginalQuery");assert(active!=old&&active->member("SQL",{}).asText()=="SELECT id,value FROM records WHERE id=2");
    checkRows(active,1,2);checkRows(dependentHandle,1,2);
    // Persisted logical view resolves through a fresh independent project connection.
    auto reopened=QSqlDatabase::addDatabase("QSQLITE","query-overlay-reopen");reopened.setDatabaseName(path);assert(reopened.open());
    assert(installAccessQueryViews(reopened,true)==2);
    auto other=makeDaoDatabase(reopened);checkRows(other->member("QueryDefs",{VbaValue::string("DependentQuery")}).object,1,2);
    other.reset();reopened.close();
    reject([&]{active->assign("Name",VbaValue::string("RenamedQuery"));},3251);
    reject([&]{catalog->member("Delete",{VbaValue::string("OriginalQuery")});},3251);
    reject([&]{restoreImportedQueryOverlay(db,"OriginalQuery","{}");},3420);
    reject([&]{active->assign("SQL",VbaValue::string("SELECT * FROM missing_table"));},3251);
    assert(getDefinition()==encoded);checkRows(dependentHandle,1,2);
    active->assign("SQL",VbaValue::string("SELECT id,value FROM records WHERE id=1"));
    const auto edited=getDefinition();assert(edited!=encoded);checkRows(active,1,1);checkRows(dependentHandle,1,1);
    reject([&]{restoreImportedQueryOverlay(db,"OriginalQuery",encoded);},3420);
    // An externally changed archive invalidates the logical overlay and its
    // owned temp view; restoring the verified archive restores its identity.
    setSourceHash(QString(64,'c'));reject([&]{(void)accessQuerySource(db,"OriginalQuery");},3420);
    assert(installAccessQueryViews(db)>=0&&!db.driver()->property("la_query_views").toStringList().contains("OriginalQuery"));
    assert(!q.exec("SELECT * FROM temp.OriginalQuery"));q.finish();setSourceHash(origin);
    assert(installAccessQueryViews(db)==2);checkRows(dependentHandle,1,1);
    restoreImportedQueryOverlay(db,"OriginalQuery",edited);
    reject([&]{(void)active->member("SQL",{});},3420);
    assert(catalog->member("Count",{}).asNumber()==2);const auto restored=get("OriginalQuery");assert(restored!=active&&restored!=old);
    checkRows(restored,2,1);checkRows(dependentHandle,2,1);
    assert(importedQuerySourceRevision(db,"OriginalQuery")==baseline);
    assert(q.exec("SELECT COUNT(*),SUM(value) FROM records")&&q.next()&&q.value(0).toInt()==2&&q.value(1).toInt()==17);q.finish();
}
void testRootCurrencyAssignmentExact() {
    using namespace linaccess;
    const QLocale previous;
    QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    auto db=QSqlDatabase::addDatabase("QSQLITE","exact-root-currency-assignment");db.setDatabaseName(":memory:");assert(db.open());
    auto dao=makeDaoDatabase(db);QSqlQuery q(db);
    const auto run=[&](const QString& sql){dao->member("Execute",{VbaValue::string(sql.toStdString()),VbaValue::integer(128)});};
    const auto error=[&](const QString& sql,int wanted){int found=0;try{run(sql);}catch(const VbaRuntimeError& failure){found=failure.number;}assert(found==wanted);};
    const auto maximum=std::numeric_limits<qlonglong>::max(),minimum=std::numeric_limits<qlonglong>::min();
    assert(q.exec("CREATE TABLE ExactRoot(ID INTEGER4 PRIMARY KEY, Amount CURRENCY_TICKS, Legacy CURRENCY_REAL, RawText TEXT)"));
    const QString insert="INSERT INTO ExactRoot(ID,Amount,Legacy,RawText) VALUES(1,CCur('922337203685477.5807'),CCur('7,5'),'7,5')";
    const auto plan=compileAccessQuery(insert);
    const auto action=accessActionSql(db,plan);
    assert(action.contains("linaccess_jet_ccur_exact")&&action.contains("CURRENCY_TICKS','CURRENCY_TICKS"));
    assert(action.contains("CURRENCY_REAL','CURRENCY_REAL"));
    run(insert);
    run("INSERT INTO ExactRoot(ID,Amount,Legacy,RawText) VALUES(2,CCur('-922337203685477,5808'),CCur('-7,5'),'922337203685477,5807')");
    const auto money=[&](int id,qlonglong value){assert(q.prepare("SELECT Amount FROM ExactRoot WHERE ID=?"));q.addBindValue(id);assert(q.exec()&&q.next()&&q.value(0).toLongLong()==value&&q.value(0).metaType().id()==QMetaType::LongLong&&!q.next());q.finish();};
    money(1,maximum);money(2,minimum);
    run("UPDATE ExactRoot SET Amount=CCur(RawText) WHERE ID=2");money(2,maximum);
    auto parameter=dao->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("PARAMETERS p TEXT(40); UPDATE ExactRoot SET Amount=CCur(p) WHERE ID=1")}).object;
    parameter->member("Parameters",{VbaValue::string("p")}).object->assign("Value",VbaValue::string("-922337203685477,5808"));
    parameter->member("Execute",{});assert(parameter->member("RecordsAffected",{}).asNumber()==1);money(1,minimum);
    // Type-proven CCur(Date/Boolean etc.) uses the exact typed callback.
    run("UPDATE ExactRoot SET Amount=CCur(CBool(True)) WHERE ID=2");money(2,-10000);
    run("UPDATE ExactRoot SET Amount=CCur('1,23455') WHERE ID=2");money(2,12346);
    error("UPDATE ExactRoot SET Amount=CCur('922337203685477,5808') WHERE ID=2",6);money(2,12346);
    error("UPDATE ExactRoot SET Amount=CCur(Null) WHERE ID=2",94);money(2,12346);
    error("UPDATE ExactRoot SET Amount=CCur('7,5,0') WHERE ID=2",13);money(2,12346);
    // A REAL consumer still refuses values whose exact representation
    // cannot cross that transport, rolling back a simultaneous tick update.
    error("UPDATE ExactRoot SET Amount=CCur('22,5'),Legacy=CCur('922337203685477,5807') WHERE ID=2",3251);money(2,12346);
    assert(q.exec("SELECT Legacy FROM ExactRoot WHERE ID=2")&&q.next()&&q.value(0).toDouble()==-7.5);q.finish();
    // Do not reclassify a nested CCur or a text/non-exact destination.
    const auto nested=accessActionSql(db,compileAccessQuery("UPDATE ExactRoot SET Amount=CDbl(CCur('7,5')) WHERE ID=2"));
    assert(!nested.contains("linaccess_jet_ccur_exact"));
    const auto text=accessActionSql(db,compileAccessQuery("UPDATE ExactRoot SET RawText=CCur('7,5') WHERE ID=1"));
    assert(!text.contains("linaccess_jet_ccur_exact"));
    assert(q.exec("CREATE TEMP TABLE ExactRoot(ID INTEGER4,Amount CURRENCY_TICKS)"));
    error("UPDATE ExactRoot SET Amount=CCur('7,5')",3251);
    assert(q.exec("DROP TABLE temp.ExactRoot"));q.finish();money(1,minimum);money(2,12346);
    assert(q.exec("CREATE TABLE AppendInput(ID INTEGER4, RawText TEXT, Flag BOOLEAN, Tag TEXT)"));
    assert(q.exec("INSERT INTO AppendInput VALUES(3,'922337203685477,5807',-1,'linaccess_jet_ccur'),(4,'-922337203685477.5808',0,'a''b'),(5,'922337203685477,5808',-1,'overflow')"));q.finish();
    const QString append="INSERT INTO ExactRoot(ID,Amount,Legacy,RawText) SELECT ID,CCur(RawText) AS Converted,CCur('2,5') AS Ordinary,Tag FROM AppendInput WHERE ID<5";
    const auto appendSql=accessActionSql(db,compileAccessQuery(append));
    assert(appendSql.contains("linaccess_jet_ccur_exact")&&appendSql.contains("CURRENCY_TICKS','CURRENCY_TICKS"));
    assert(appendSql.contains("CURRENCY_REAL','CURRENCY_REAL"));
    run(append);money(3,maximum);money(4,minimum);
    assert(q.exec("SELECT Legacy,RawText FROM ExactRoot WHERE ID IN(3,4) ORDER BY ID")&&q.next()&&q.value(0).toDouble()==2.5&&q.value(1).toString()=="linaccess_jet_ccur"&&q.next()&&q.value(0).toDouble()==2.5&&q.value(1).toString()=="a'b"&&!q.next());q.finish();
    run("INSERT INTO ExactRoot(ID,Amount) SELECT 6,CCur(CBool(True)) AS Converted");money(6,-10000);
    auto appendParameter=dao->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("PARAMETERS p TEXT(40); INSERT INTO ExactRoot(ID,Amount) SELECT 7,CCur(p)")}).object;
    appendParameter->member("Parameters",{VbaValue::string("p")}).object->assign("Value",VbaValue::string("922337203685477,5807"));
    appendParameter->member("Execute",{});assert(appendParameter->member("RecordsAffected",{}).asNumber()==1);money(7,maximum);
    // Materialized multirow append is statement-atomic when a later row fails.
    error("INSERT INTO ExactRoot(ID,Amount) SELECT ID+10,CCur(RawText) AS Converted FROM AppendInput",6);
    assert(q.exec("SELECT COUNT(*) FROM ExactRoot WHERE ID>=13")&&q.next()&&q.value(0).toInt()==0);q.finish();
    error("INSERT INTO ExactRoot(ID,Amount,Legacy) SELECT 8,CCur('7,5') AS ExactValue,CCur('922337203685477,5807') AS LegacyValue",3251);
    assert(q.exec("SELECT COUNT(*) FROM ExactRoot WHERE ID=8")&&q.next()&&q.value(0).toInt()==0);q.finish();
    const auto rootInWhere=accessActionSql(db,compileAccessQuery("INSERT INTO ExactRoot(ID,Amount) SELECT ID+20,CCur(RawText) AS Converted FROM AppendInput WHERE Converted>0"));
    assert(!rootInWhere.contains("linaccess_jet_ccur_exact"));
    const auto duplicate=accessActionSql(db,compileAccessQuery("INSERT INTO ExactRoot(ID,Amount,Legacy) SELECT 9,CCur('7,5') AS SameName,CCur('8,5') AS SameName"));
    assert(!duplicate.contains("linaccess_jet_ccur_exact"));
    const auto ordered=accessActionSql(db,compileAccessQuery("INSERT INTO ExactRoot(ID,Amount) SELECT ID+20,CCur(RawText) AS Converted FROM AppendInput ORDER BY Converted"));
    assert(!ordered.contains("linaccess_jet_ccur_exact"));
    const auto nestedAppend=accessActionSql(db,compileAccessQuery("INSERT INTO ExactRoot(ID,Amount) SELECT 8,CDbl(CCur('7,5')) AS Converted"));
    assert(!nestedAppend.contains("linaccess_jet_ccur_exact"));
    assert(q.exec("SELECT COUNT(*),SUM(ID) FROM AppendInput")&&q.next()&&q.value(0).toInt()==3&&q.value(1).toInt()==12);q.finish();
    QLocale::setDefault(previous);
}

void testNativeSqlStrConv() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-sql-strconv");db.setDatabaseName(":memory:");assert(db.open());
    auto dao=makeDaoDatabase(db);QSqlQuery q(db);
    assert(q.exec("CREATE TABLE SqlNames(ID INTEGER4 PRIMARY KEY,RawText TEXT,Mode INTEGER2,OutputText TEXT)"));
    assert(q.exec("INSERT INTO SqlNames VALUES(1,'äÖÜ ÖÖS',3,'old1'),(2,'Привет',1,'old2'),(4,'ß',3,'old4')"));q.finish();
    assert(q.prepare("INSERT INTO SqlNames VALUES(3,?,2,'old3')"));q.addBindValue(QString("ÄB")+QChar(0)+"ÖD");assert(q.exec());q.finish();
    const auto rows=[&](const QString& sql){return dao->member("OpenRecordset",{VbaValue::string(sql.toStdString())}).object;};
    const auto run=[&](const QString& sql){dao->member("Execute",{VbaValue::string(sql.toStdString()),VbaValue::integer(128)});};
    const auto fail=[&](const QString& sql,int expected,bool action=false){int code=0;try{if(action)run(sql);else rows(sql);}catch(const VbaRuntimeError& error){code=error.number;}assert(code==expected);};
    const auto definition=dao->member("CreateQueryDef",{VbaValue::string("NativeNames"),VbaValue::string("SELECT ID,StrConv(RawText,Mode) AS DisplayName FROM SqlNames WHERE ID<4 ORDER BY ID")}).object;
    const auto selected=definition->member("OpenRecordset",{}).object;
    assert(selected->item("DisplayName").asText()=="Äöü Öös");
    QVector<QString> types;const auto names=accessQueryColumns(db,compileAccessQuery("SELECT ID,StrConv(RawText,Mode) AS DisplayName FROM SqlNames WHERE ID<4 ORDER BY ID"),&types);
    assert(names.value(1)=="DisplayName"&&types.value(1)=="TEXT");
    // A computed String may become dbText or dbMemo in Jet. Without an
    // Access field receipt, the native Text result kind must not invent
    // a specific DAO field type or size.
    int typeError=0;try{selected->member("Fields",{VbaValue::string("DisplayName")}).object->member("Type",{});}catch(const VbaRuntimeError& error){typeError=error.number;}assert(typeError==3251);
    selected->member("MoveNext",{});assert(selected->item("DisplayName").asText()=="ПРИВЕТ");
    selected->member("MoveNext",{});assert(selected->item("DisplayName").asText()==std::string("äb\0öd",7));selected->member("MoveNext",{});assert(selected->member("EOF",{}).truthy());selected->member("Close",{});
    auto dependent=rows("SELECT DisplayName FROM NativeNames WHERE ID=1 AND StrConv(DisplayName,2)='äöü öös'");
    assert(dependent->item("DisplayName").asText()=="Äöü Öös");dependent->member("Close",{});
    auto parameter=dao->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("PARAMETERS p INTEGER; SELECT StrConv(RawText,p) AS DisplayName FROM SqlNames WHERE ID=1")}).object;
    parameter->member("Parameters",{VbaValue::string("p")}).object->assign("Value",VbaValue::integer(1));
    auto upper=parameter->member("OpenRecordset",{}).object;assert(upper->item("DisplayName").asText()=="ÄÖÜ ÖÖS");upper->member("Close",{});
    auto scalar=rows("SELECT StrConv('a-B öZ',CInt(3)) AS Proper,Len(StrConv('äB',3)) AS Size");
    assert(scalar->item("Proper").asText()=="A-b Öz"&&scalar->item("Size").asNumber()==2);scalar->member("Close",{});
    run("UPDATE SqlNames SET OutputText=StrConv(RawText,Mode) WHERE ID<4");
    assert(q.exec("SELECT OutputText FROM SqlNames ORDER BY ID")&&q.next()&&q.value(0).toString()=="Äöü Öös"&&q.next()&&q.value(0).toString()=="ПРИВЕТ"&&q.next()&&q.value(0).toString()==QString("äb")+QChar(0)+"öd"&&q.next()&&q.value(0).toString()=="old4");q.finish();
    fail("UPDATE SqlNames SET OutputText=StrConv(RawText,3)",3251,true);
    auto unchanged=rows("SELECT OutputText FROM SqlNames WHERE ID=2");assert(unchanged->item("OutputText").asText()=="ПРИВЕТ");unchanged->member("Close",{});
    assert(q.exec("SELECT RawText FROM SqlNames ORDER BY ID")&&q.next()&&q.value(0).toString()=="äÖÜ ÖÖS"&&q.next()&&q.value(0).toString()=="Привет"&&q.next()&&q.value(0).toString()==QString("ÄB")+QChar(0)+"ÖD"&&q.next()&&q.value(0).toString()=="ß");q.finish();
    for(const auto& [sql,expected]:QList<QPair<QString,int>>{{"SELECT StrConv('abc')",450},{"SELECT StrConv('abc',Null)",94},{"SELECT StrConv(Null,3)",3251},{"SELECT StrConv('ä',1,1031)",3251},{"SELECT StrConv(12,3)",3251},{"SELECT StrConv(CCur(7.5),3)",3251},{"SELECT StrConv('ß',3)",3251}})
        fail(sql,expected);
    assert(q.exec("SELECT COUNT(*),SUM(ID) FROM SqlNames")&&q.next()&&q.value(0).toInt()==4&&q.value(1).toInt()==10);q.finish();
}

void testLocalizedExplicitSqlCasts() {
    using namespace linaccess;
    const QLocale previous;
    QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    auto db=QSqlDatabase::addDatabase("QSQLITE","localized-explicit-sql-casts");db.setDatabaseName(":memory:");assert(db.open());
    auto dao=makeDaoDatabase(db);QSqlQuery q(db);
    const auto run=[&](const QString& sql){dao->member("Execute",{VbaValue::string(sql.toStdString()),VbaValue::integer(128)});};
    const auto rows=[&](const QString& sql){return dao->member("OpenRecordset",{VbaValue::string(sql.toStdString())}).object;};
    const auto error=[&](const QString& statement,int expected,bool action=false){int code=0;try{if(action)run(statement);else rows(statement);}catch(const VbaRuntimeError& failure){code=failure.number;}assert(code==expected);};
    assert(q.exec("CREATE TABLE LocalizedSqlInput(ID INTEGER4, ValueText TEXT)"));
    assert(q.exec("INSERT INTO LocalizedSqlInput VALUES(1,'7,5'),(2,'2,5'),(3,'9007199254740993,0001')"));q.finish();
    auto converted=rows("SELECT CCur(ValueText) AS money,CDbl(ValueText) AS wide,CSng(ValueText) AS singlevalue,CInt(ValueText) AS rounded,CLng(ValueText) AS whole,CByte(ValueText) AS bytevalue,CBool(ValueText) AS flag,Val(ValueText) AS invariant FROM LocalizedSqlInput WHERE ID=1");
    assert(converted->item("money").kind==VbaValue::Kind::Currency&&converted->item("money").currencyUnits==75000);
    assert(converted->item("wide").numericType==VbaValue::NumericType::Double&&converted->item("wide").number==7.5);
    assert(converted->item("singlevalue").numericType==VbaValue::NumericType::Single&&converted->item("singlevalue").number==7.5);
    assert(converted->item("rounded").numericType==VbaValue::NumericType::Integer&&converted->item("rounded").number==8);
    assert(converted->item("whole").numericType==VbaValue::NumericType::Long&&converted->item("whole").number==8);
    assert(converted->item("bytevalue").numericType==VbaValue::NumericType::Byte&&converted->item("bytevalue").number==8);
    assert(converted->item("flag").kind==VbaValue::Kind::Boolean&&converted->item("flag").truthy()&&converted->item("invariant").number==7);
    converted->member("Close",{});
    auto exact=rows("SELECT CDec(ValueText) AS DecValue FROM LocalizedSqlInput WHERE CDec(ValueText)>CDec('9007199254740993,0000')");
    assert(exact->item("DecValue").kind==VbaValue::Kind::Decimal&&exact->item("DecValue").text=="9007199254740993.0001");
    exact->member("MoveNext",{});assert(exact->member("EOF",{}).truthy());exact->member("Close",{});
    auto qdef=dao->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("PARAMETERS p TEXT(20); SELECT CInt(p) AS rounded,CCur(p) AS money")}).object;
    qdef->member("Parameters",{VbaValue::string("p")}).object->assign("Value",VbaValue::string("2,5"));
    auto bound=qdef->member("OpenRecordset",{}).object;assert(bound->item("rounded").asNumber()==2&&bound->item("money").currencyUnits==25000);bound->member("Close",{});
    auto scalar=rows("SELECT CCur('1,23455') AS money,CDec('0,0000000000000000000000000001') AS exactValue,CBool('0,0') AS flag");
    assert(scalar->item("money").currencyUnits==12346&&scalar->item("exactValue").text=="0.0000000000000000000000000001"&&!scalar->item("flag").truthy());scalar->member("Close",{});
    // Only explicit conversion obtains the locale adapter. The ordinary
    // storage callback and implicit assignment remain invariant.
    assert(q.exec("CREATE TABLE LocaleCurrencyTarget(ID INTEGER4, Amount CURRENCY_TICKS)"));
    assert(q.exec("INSERT INTO LocaleCurrencyTarget VALUES(1,0)"));q.finish();
    run("UPDATE LocaleCurrencyTarget SET Amount=CCur('7,5') WHERE ID=1");
    assert(q.exec("SELECT Amount FROM LocaleCurrencyTarget WHERE ID=1")&&q.next()&&q.value(0).toLongLong()==75000);q.finish();
    // A standalone CCur still uses the established bounded REAL channel.
    // The existing exact Currency arithmetic route must retain every tick.
    error("SELECT CCur('922337203685477,5807')",3251);
    run("UPDATE LocaleCurrencyTarget SET Amount=CCur('0,0') WHERE ID=1");
    auto money=rows("SELECT Amount+CCur('922337203685477,5807') AS ExactMoney FROM LocaleCurrencyTarget");
    assert(money->item("ExactMoney").kind==VbaValue::Kind::Currency&&money->item("ExactMoney").currencyUnits==std::numeric_limits<std::int64_t>::max());money->member("Close",{});
    run("UPDATE LocaleCurrencyTarget SET Amount=Amount+CCur('922337203685477,5807') WHERE ID=1");
    assert(q.exec("SELECT Amount FROM LocaleCurrencyTarget WHERE ID=1")&&q.next()&&q.value(0).toLongLong()==std::numeric_limits<qlonglong>::max());q.finish();
    error("UPDATE LocaleCurrencyTarget SET Amount=Amount+CCur('0,0001') WHERE ID=1",6,true);
    error("UPDATE LocaleCurrencyTarget SET Amount=Amount+CCur('922337203685477,5808') WHERE ID=1",6,true);
    assert(q.exec("SELECT Amount FROM LocaleCurrencyTarget WHERE ID=1")&&q.next()&&q.value(0).toLongLong()==std::numeric_limits<qlonglong>::max());q.finish();
    assert(!q.exec("SELECT linaccess_jet_currency_store('7,5')"));q.finish();
    assert(q.exec("SELECT linaccess_jet_currency_store('7.5')")&&q.next()&&q.value(0).toDouble()==7.5);q.finish();
    assert(q.exec("CREATE TABLE LocaleRealTarget(ID INTEGER4, Amount CURRENCY_REAL)"));
    assert(q.exec("INSERT INTO LocaleRealTarget VALUES(1,0)"));q.finish();
    run("UPDATE LocaleRealTarget SET Amount=CCur('7,5') WHERE ID=1");
    int implicit=0;try{run("UPDATE LocaleRealTarget SET Amount='12,5' WHERE ID=1");}catch(const VbaRuntimeError& failure){implicit=failure.number;}assert(implicit);
    assert(q.exec("SELECT Amount FROM LocaleRealTarget")&&q.next()&&q.value(0).toDouble()==7.5);q.finish();
    error("SELECT CCur(Null)",94);error("SELECT CDec('7,5,2')",13);
    error("SELECT CByte('255,5')",6);error("SELECT CDbl('1.234,5')",13);
    QLocale::setDefault(QLocale::c());
    for(const auto* function:{"CCur","CDec","CDbl","CInt","CBool"})error(QString("SELECT ")+function+"('7,5')",13);
    auto invariant=rows("SELECT CCur('7.5') AS money,Val('7,5') AS v");assert(invariant->item("money").currencyUnits==75000&&invariant->item("v").number==7);invariant->member("Close",{});
    QLocale::setDefault(previous);
    assert(q.exec("SELECT count(*) FROM LocalizedSqlInput")&&q.next()&&q.value(0).toInt()==3);q.finish();
}

void testImportedGroupedMakeTableOrigins() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","grouped-make-table-origins");db.setDatabaseName(":memory:");assert(db.open());
    auto dao=makeDaoDatabase(db);QSqlQuery q(db);
    const auto run=[&](const QString& sql){dao->member("Execute",{VbaValue::string(sql.toStdString())});};
    auto left=dao->member("CreateTableDef",{VbaValue::string("GroupLeft")}).object;
    for(const auto& [name,type,size]:std::vector<std::tuple<const char*,int,int>>{{"ID",4,4},{"Label",10,7},{"Amount",7,8},{"Flag",1,1}}) {
        auto field=left->member("CreateField",{VbaValue::string(name),VbaValue::integer(type),VbaValue::integer(size)});
        left->member("Fields",{}).object->member("Append",{field});
    }
    dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(left)});
    run("CREATE TABLE GroupRight (ID LONG, Note TEXT(12))");
    assert(q.exec("INSERT INTO GroupLeft VALUES(1,'first',1.25,0),(2,'second',2.5,-1)"));q.finish();
    assert(q.exec("INSERT INTO GroupRight VALUES(1,'first note'),(2,'second note')"));q.finish();
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,status TEXT,format TEXT,source_bytes BLOB,source_sha256 TEXT)"));
    const QString origin(64,'c');
    const QByteArray first="SELECT L.Label AS GroupLabel,R.Note AS GroupNote,L.Amount AS GroupAmount,L.Flag AS GroupFlag FROM GroupLeft L INNER JOIN GroupRight R ON L.ID=R.ID GROUP BY L.Label,R.Note,L.Amount,L.Flag;";
    const QByteArray second="SELECT B.GroupLabel AS CopyLabel,B.GroupNote AS CopyNote,B.GroupAmount AS CopyAmount,B.GroupFlag AS CopyFlag FROM GroupBase B;";
    const auto put=[&](const QString& name,const QByteArray& source) {
        assert(q.prepare("INSERT INTO _la_access_artifacts(kind,name,status,format,source_bytes,source_sha256) VALUES('query',?,'source_only','access-query-sql',?,?)"));
        q.addBindValue(name);q.addBindValue(source);q.addBindValue(origin);assert(q.exec());q.finish();
    };
    put("GroupBase",first);put("GroupFinal",second);
    const auto field=[](QString name,int type,int size,QString table={},QString source={}){return QJsonObject{{"name",name},{"dao_type",type},{"size",size},{"source_table",table},{"source_field",source}};};
    const auto receipt=[&](QString name,QByteArray source,QJsonArray fields){
        return QJsonObject{{"name",name},{"status","metadata_only"},{"query_type",0},{"sql_sha256",QString::fromLatin1(QCryptographicHash::hash(source,QCryptographicHash::Sha256).toHex())},{"fields",fields},{"parameters",QJsonArray{}}};
    };
    const QJsonArray baseFields{field("GroupLabel",10,7,"GroupLeft","Label"),field("GroupNote",10,12,"GroupRight","Note"),
        field("GroupAmount",7,8,"GroupLeft","Amount"),field("GroupFlag",1,1,"GroupLeft","Flag")};
    const QJsonArray fields{field("CopyLabel",10,7,"GroupLeft","Label"),field("CopyNote",10,12,"GroupRight","Note"),
        field("CopyAmount",7,8,"GroupLeft","Amount"),field("CopyFlag",1,1,"GroupLeft","Flag")};
    const auto base=receipt("GroupBase",first,baseFields),final=receipt("GroupFinal",second,fields);
    const auto sidecar=[&](QJsonObject finalRow){
        assert(q.exec("DELETE FROM _la_access_artifacts WHERE kind='query_metadata'"));
        const auto bytes=QJsonDocument(QJsonObject{{"format","linaccess-access-query-fields-v1"},{"records_executed",false},{"queries",QJsonArray{base,finalRow}}}).toJson(QJsonDocument::Compact);
        assert(q.prepare("INSERT INTO _la_access_artifacts(kind,name,status,format,source_bytes,source_sha256) VALUES('query_metadata','(DAO query fields)','metadata_only','access-dao-field-metadata',?,?)"));
        q.addBindValue(bytes);q.addBindValue(origin);assert(q.exec());q.finish();
    };
    sidecar(final);assert(installAccessQueryViews(db)>0);
    const auto proof=accessMakeTableSource(db,compileAccessQuery("SELECT Q.* INTO GroupCopy FROM GroupFinal Q"));
    assert(proof.savedNumeric&&proof.savedNumeric->physicalOrigins.size()==4);
    run("SELECT Q.* INTO GroupCopy FROM GroupFinal Q");
    assert(dao->member("RecordsAffected",{}).asNumber()==2);
    const auto checkTypes=[&](const QString& name){
        const auto types=sqliteColumnTypes(db,name);
        assert(types.value("copylabel")=="VARCHAR(7)"&&types.value("copynote")=="VARCHAR(12)");
        assert(types.value("copyamount")=="DOUBLE"&&types.value("copyflag")=="BOOLEAN");
        const auto def=dao->member("TableDefs",{VbaValue::string(name.toStdString())}).object;
        auto fields=def->member("Fields",{}).object;
        assert(fields->item("CopyLabel").object->member("Size",{}).asNumber()==7);
        assert(fields->item("CopyNote").object->member("Size",{}).asNumber()==12);
    };
    checkTypes("GroupCopy");
    assert(q.exec("SELECT CopyLabel,CopyNote,CopyAmount,CopyFlag FROM GroupCopy ORDER BY CopyLabel")&&q.next());
    assert(q.value(0).toString()=="first"&&q.value(1).toString()=="first note"&&q.value(2).toDouble()==1.25&&q.value(3).toInt()==0);
    assert(q.next()&&q.value(0).toString()=="second"&&q.value(1).toString()=="second note"&&q.value(2).toDouble()==2.5&&q.value(3).toInt()==-1&&!q.next());q.finish();
    assert(!q.exec("UPDATE GroupCopy SET CopyLabel='too long'"));q.finish();
    run("SELECT Q.* INTO EmptyGroupCopy FROM GroupFinal Q WHERE Q.CopyAmount=99");
    assert(dao->member("RecordsAffected",{}).asNumber()==0);checkTypes("EmptyGroupCopy");
    auto mismatch=final;auto modified=fields;modified[0]=field("CopyLabel",10,8,"GroupLeft","Label");mismatch["fields"]=modified;sidecar(mismatch);
    run("SELECT Q.* INTO WrongGroupCopy FROM GroupFinal Q");
    assert(sqliteColumnTypes(db,"WrongGroupCopy").value("copylabel")!="VARCHAR(7)");
    modified=fields;modified[1]=field("CopyNote",10,12,"GroupLeft","Label");mismatch["fields"]=modified;sidecar(mismatch);
    run("SELECT Q.* INTO WrongGroupOrigin FROM GroupFinal Q");
    assert(sqliteColumnTypes(db,"WrongGroupOrigin").value("copynote")!="VARCHAR(12)");
    auto def=dao->member("TableDefs",{VbaValue::string("GroupCopy")}).object;
    auto label=def->member("Fields",{VbaValue::string("CopyLabel")}).object;
    label->assign("Size",VbaValue::integer(8));
    assert(label->member("Size",{}).asNumber()==8);
    run("UPDATE GroupCopy SET CopyLabel='eight888' WHERE CopyLabel='first'");
    assert(dao->member("RecordsAffected",{}).asNumber()==1);
    assert(q.exec("SELECT Label FROM GroupLeft ORDER BY ID")&&q.next()&&q.value(0).toString()=="first"&&q.next()&&q.value(0).toString()=="second"&&!q.next());q.finish();
}

void testImportedComputedScalarMakeTableTypes() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","computed-scalar-make-table");db.setDatabaseName(":memory:");assert(db.open());
    auto dao=makeDaoDatabase(db);QSqlQuery q(db);
    const auto run=[&](const QString& sql){dao->member("Execute",{VbaValue::string(sql.toStdString())});};
    assert(q.exec("CREATE TABLE ScalarRows(ID INTEGER4, SmallValue INTEGER2, Quantity DOUBLE, Flag BOOLEAN)"));
    assert(q.exec("INSERT INTO ScalarRows VALUES(1,-12,1.25,0),(2,32767,2.5,-1)"));q.finish();
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,status TEXT,format TEXT,source_bytes BLOB,source_sha256 TEXT)"));
    const QString origin(64,'c');
    const QByteArray first="SELECT ID,CByte(ID) AS ByteKey,CInt(SmallValue) AS ShortKey,CLng(ID) AS LongKey,CSng(Quantity) AS Reading,CBool(Flag) AS Enabled,CDbl(Quantity) AS ExactDouble FROM ScalarRows;";
    const QByteArray second="SELECT [ScalarBase].[ByteKey],[ScalarBase].[ShortKey],[ScalarBase].[LongKey],[ScalarBase].[Reading],[ScalarBase].[Enabled],[ScalarBase].[ExactDouble] FROM ScalarBase;";
    const auto put=[&](const QString& name,const QByteArray& source) {
        assert(q.prepare("INSERT INTO _la_access_artifacts(kind,name,status,format,source_bytes,source_sha256) VALUES('query',?,'source_only','access-query-sql',?,?)"));
        q.addBindValue(name);q.addBindValue(source);q.addBindValue(origin);assert(q.exec());q.finish();
    };
    put("ScalarBase",first);put("ScalarFinal",second);
    const auto field=[](QString name,int type,int size,QString table={},QString source={}){return QJsonObject{{"name",name},{"dao_type",type},{"size",size},{"source_table",table},{"source_field",source}};};
    const auto receipt=[&](QString name,QByteArray source,QJsonArray fields){
        return QJsonObject{{"name",name},{"status","metadata_only"},{"query_type",0},{"sql_sha256",QString::fromLatin1(QCryptographicHash::hash(source,QCryptographicHash::Sha256).toHex())},{"fields",fields},{"parameters",QJsonArray{}}};
    };
    const QJsonArray fields{field("ByteKey",2,1),field("ShortKey",3,2),field("LongKey",4,4),
                            field("Reading",6,4),field("Enabled",1,1),field("ExactDouble",7,8)};
    auto baseFields=fields;baseFields.prepend(field("ID",4,4,"ScalarRows","ID"));
    const auto base=receipt("ScalarBase",first,baseFields);
    const auto final=receipt("ScalarFinal",second,fields);
    const auto sidecar=[&](QJsonObject finalRow){
        assert(q.exec("DELETE FROM _la_access_artifacts WHERE kind='query_metadata'"));
        const auto bytes=QJsonDocument(QJsonObject{{"format","linaccess-access-query-fields-v1"},{"records_executed",false},{"queries",QJsonArray{base,finalRow}}}).toJson(QJsonDocument::Compact);
        assert(q.prepare("INSERT INTO _la_access_artifacts(kind,name,status,format,source_bytes,source_sha256) VALUES('query_metadata','(DAO query fields)','metadata_only','access-dao-field-metadata',?,?)"));
        q.addBindValue(bytes);q.addBindValue(origin);assert(q.exec());q.finish();
    };
    sidecar(final);assert(installAccessQueryViews(db)>0);
    const auto proof=accessMakeTableSource(db,compileAccessQuery("SELECT Q.* INTO ScalarCopy FROM ScalarFinal Q"));
    assert(proof.savedNumeric&&proof.savedNumeric->storageTypes==QVector<QString>({"INTEGER1","INTEGER2","INTEGER4","SINGLE_REAL","BOOLEAN","DOUBLE"}));
    run("SELECT Q.* INTO ScalarCopy FROM ScalarFinal Q");
    assert(dao->member("RecordsAffected",{}).asNumber()==2);
    const std::vector<std::tuple<QString,QString,int,int>> wanted{{"ByteKey","INTEGER1",2,1},{"ShortKey","INTEGER2",3,2},{"LongKey","INTEGER4",4,4},{"Reading","SINGLE_REAL",6,4},{"Enabled","BOOLEAN",1,1},{"ExactDouble","DOUBLE",7,8}};
    const auto checkTypes=[&](const QString& table){
        const auto types=sqliteColumnTypes(db,table);auto fields=dao->member("TableDefs",{VbaValue::string(table.toStdString())}).object->member("Fields",{}).object;
        for(const auto& [name,type,daoType,size]:wanted){
            assert(types.value(name.toCaseFolded())==type);
            auto result=fields->item(name.toStdString()).object;
            assert(result->member("Type",{}).asNumber()==daoType&&result->member("Size",{}).asNumber()==size);
        }
    };
    checkTypes("ScalarCopy");
    auto row=dao->member("OpenRecordset",{VbaValue::string("SELECT * FROM ScalarCopy ORDER BY ByteKey")}).object;
    assert(row->item("ByteKey").numericType==VbaValue::NumericType::Byte&&row->item("ByteKey").asNumber()==1);
    assert(row->item("ShortKey").numericType==VbaValue::NumericType::Integer&&row->item("ShortKey").asNumber()==-12);
    assert(row->item("LongKey").numericType==VbaValue::NumericType::Long&&row->item("LongKey").asNumber()==1);
    assert(row->item("Reading").numericType==VbaValue::NumericType::Single&&row->item("Reading").asNumber()==1.25);
    assert(row->item("Enabled").kind==VbaValue::Kind::Boolean&&!row->item("Enabled").truthy());
    assert(row->item("ExactDouble").numericType==VbaValue::NumericType::Double&&row->item("ExactDouble").asNumber()==1.25);
    row->member("MoveNext",{});assert(row->item("ShortKey").asNumber()==32767&&row->item("Enabled").boolean&&row->item("Reading").asNumber()==2.5);
    row->member("MoveNext",{});assert(row->member("EOF",{}).truthy());row->member("Close",{});
    // Checked destination storage is independent and rejects raw invalid
    // writes instead of relying on the observed values of two source rows.
    assert(!q.exec("UPDATE ScalarCopy SET ByteKey=256"));q.finish();
    assert(!q.exec("UPDATE ScalarCopy SET ShortKey=32768"));q.finish();
    assert(!q.exec("UPDATE ScalarCopy SET LongKey=2147483648"));q.finish();
    assert(!q.exec("UPDATE ScalarCopy SET Enabled=1"));q.finish();
    assert(!q.exec("UPDATE ScalarCopy SET Reading='bad'"));q.finish();
    assert(!q.exec("UPDATE ScalarCopy SET ExactDouble='bad'"));q.finish();
    assert(q.exec("SELECT count(*) FROM ScalarCopy")&&q.next()&&q.value(0).toInt()==2);q.finish();
    auto editable=dao->member("TableDefs",{VbaValue::string("ScalarCopy")}).object;
    const auto reading=editable->member("Fields",{VbaValue::string("Reading")}).object;
    const auto places=reading->member("Properties",{VbaValue::string("DecimalPlaces")}).object;
    places->assign("Value",VbaValue::byte(2));assert(places->member("Value",{}).asNumber()==2);
    run("UPDATE ScalarCopy SET ByteKey=7 WHERE ByteKey=1");
    assert(dao->member("RecordsAffected",{}).asNumber()==1);
    assert(q.exec("SELECT ByteKey,Reading FROM ScalarCopy WHERE ByteKey=7")&&q.next()&&q.value(0).toInt()==7&&q.value(1).toDouble()==1.25&&!q.next());q.finish();
    assert(q.exec("SELECT SmallValue,Flag FROM ScalarRows ORDER BY ID")&&q.next()&&q.value(0).toInt()==-12&&q.value(1).toInt()==0);
    assert(q.next()&&q.value(0).toInt()==32767&&q.value(1).toInt()==-1&&!q.next());q.finish();
    run("SELECT Q.ByteKey,Q.ShortKey,Q.LongKey,Q.Reading,Q.Enabled,Q.ExactDouble INTO EmptyScalarCopy FROM ScalarBase Q WHERE Q.ID=99");
    assert(dao->member("RecordsAffected",{}).asNumber()==0);checkTypes("EmptyScalarCopy");
    // A conflicting native Long vs imported Double receipt is not a
    // supported output type conversion.
    auto mismatch=final;auto modified=fields;modified[2]=field("LongKey",7,8);mismatch["fields"]=modified;sidecar(mismatch);
    run("SELECT LongKey INTO ConflictingScalarCopy FROM ScalarFinal");
    assert(sqliteColumnTypes(db,"ConflictingScalarCopy").value("longkey")!="DOUBLE");
}

void testImportedComputedMakeTableTypes() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","computed-imported-make-table");db.setDatabaseName(":memory:");assert(db.open());
    auto dao=makeDaoDatabase(db);QSqlQuery q(db);
    const auto run=[&](const QString& sql){dao->member("Execute",{VbaValue::string(sql.toStdString())});};
    assert(q.exec("CREATE TABLE NumericSource (ID INTEGER4, Amount DOUBLE, Flag BOOLEAN)"));
    assert(q.exec("INSERT INTO NumericSource VALUES(1,12.3456,0),(2,2.5,-1)"));q.finish();
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,status TEXT,format TEXT,source_bytes BLOB,source_sha256 TEXT)"));
    const QString origin(64,'a'),otherOrigin(64,'b');
    const QByteArray first="SELECT ID,CDbl(Amount) AS Base,Flag FROM NumericSource;";
    const QByteArray second="SELECT SourceLayer.ID,IIf([Flag]=0,[Base],[Base]*[Flag]) AS Price,Sum(IIf([Flag]=0,[Base],[Base]*[Flag])) AS Total FROM SourceLayer GROUP BY SourceLayer.ID,IIf([Flag]=0,[Base],[Base]*[Flag]);";
    const auto put=[&](const QString& name,const QByteArray& source,const QString& hash){
        assert(q.prepare("INSERT INTO _la_access_artifacts(kind,name,status,format,source_bytes,source_sha256) VALUES('query',?,'source_only','access-query-sql',?,?)"));
        q.addBindValue(name);q.addBindValue(source);q.addBindValue(hash);assert(q.exec());q.finish();
    };
    put("SourceLayer",first,origin);put("FinalLayer",second,origin);
    const auto field=[](QString name,int type,int size,QString table={},QString source={}){return QJsonObject{{"name",name},{"dao_type",type},{"size",size},{"source_table",table},{"source_field",source}};};
    const auto row=[&](QString name,QByteArray source,QJsonArray fields){
        return QJsonObject{{"name",name},{"status","metadata_only"},{"query_type",0},{"sql_sha256",QString::fromLatin1(QCryptographicHash::hash(source,QCryptographicHash::Sha256).toHex())},{"fields",fields},{"parameters",QJsonArray{}}};
    };
    const auto base=row("SourceLayer",first,{field("ID",4,4,"NumericSource","ID"),field("Base",7,8),field("Flag",1,1,"NumericSource","Flag")});
    const auto final=row("FinalLayer",second,{field("ID",4,4,"NumericSource","ID"),field("Price",5,8),field("Total",7,8)});
    const auto sidecar=[&](QJsonObject finalRow,bool executed=false){
        assert(q.exec("DELETE FROM _la_access_artifacts WHERE kind='query_metadata'"));
        const auto bytes=QJsonDocument(QJsonObject{{"format","linaccess-access-query-fields-v1"},{"records_executed",executed},{"queries",QJsonArray{base,finalRow}}}).toJson(QJsonDocument::Compact);
        assert(q.prepare("INSERT INTO _la_access_artifacts(kind,name,status,format,source_bytes,source_sha256) VALUES('query_metadata','(DAO query fields)','metadata_only','access-dao-field-metadata',?,?)"));
        q.addBindValue(bytes);q.addBindValue(origin);assert(q.exec());q.finish();
    };
    sidecar(final);
    assert(installAccessQueryViews(db)>0);
    const auto proof=accessMakeTableSource(db,compileAccessQuery("SELECT Q.Price AS P,Q.Total AS T INTO ComputedCopy FROM FinalLayer Q"));
    assert(proof.savedNumeric&&proof.savedNumeric->name=="FinalLayer"&&proof.savedNumeric->storageTypes==QVector<QString>({"DOUBLE","DOUBLE"}));
    run("SELECT Q.Price AS P,Q.Total AS T INTO ComputedCopy FROM FinalLayer Q");
    assert(dao->member("RecordsAffected",{}).asNumber()==2);
    const auto types=[&](QString table){return sqliteColumnTypes(db,table);};
    assert(types("ComputedCopy").value("p")=="CURRENCY_TICKS"&&types("ComputedCopy").value("t")=="DOUBLE");
    assert(q.exec("SELECT P,T FROM ComputedCopy ORDER BY P DESC")&&q.next()&&q.value(0).toLongLong()==123456&&q.value(1).toDouble()==12.3456);
    assert(q.next()&&q.value(0).toLongLong()==-25000&&q.value(1).toDouble()==-2.5&&!q.next());q.finish();
    auto table=dao->member("TableDefs",{VbaValue::string("ComputedCopy")}).object;
    assert(table->member("Fields",{VbaValue::string("P")}).object->member("Type",{}).asNumber()==5&&table->member("Fields",{VbaValue::string("T")}).object->member("Type",{}).asNumber()==7);
    auto rec=dao->member("OpenRecordset",{VbaValue::string("SELECT P,T FROM ComputedCopy ORDER BY P DESC")}).object;
    assert(rec->item("P").kind==VbaValue::Kind::Currency&&rec->item("P").currencyUnits==123456&&rec->item("T").kind==VbaValue::Kind::Number&&rec->item("T").numericType==VbaValue::NumericType::Double);rec->member("Close",{});
    run("SELECT Q.* INTO EmptyComputedCopy FROM FinalLayer Q WHERE Q.ID=99");
    assert(dao->member("RecordsAffected",{}).asNumber()==0&&types("EmptyComputedCopy").value("price")=="CURRENCY_TICKS"&&types("EmptyComputedCopy").value("total")=="DOUBLE");
    // A changed/missing DAO receipt or computed outer expression is not an
    // authoritative output type. Keep the existing untyped fallback.
    auto bad=final;bad["sql_sha256"]=QString(64,'c');sidecar(bad);
    run("SELECT Price,Total INTO StaleMetadataCopy FROM FinalLayer");
    assert(types("StaleMetadataCopy").value("price")!="CURRENCY_TICKS");
    sidecar(final,true);run("SELECT Price,Total INTO ExecutedMetadataCopy FROM FinalLayer");
    assert(types("ExecutedMetadataCopy").value("price")!="CURRENCY_TICKS");
    auto partial=final;partial["fields"]=QJsonArray{field("Price",5,8),field("Total",7,8)};sidecar(partial);
    run("SELECT Price,Total INTO PartialMetadataCopy FROM FinalLayer");
    assert(types("PartialMetadataCopy").value("price")!="CURRENCY_TICKS");
    sidecar(final);
    run("SELECT Price+1 AS shifted,Total INTO ComputedExpressionCopy FROM FinalLayer");
    assert(types("ComputedExpressionCopy").value("shifted")!="CURRENCY_TICKS");
    assert(q.exec("DROP VIEW temp.FinalLayer"));assert(q.exec("CREATE TEMP VIEW FinalLayer AS SELECT ID,999 AS Price,999 AS Total FROM NumericSource"));
    assert(!accessMakeTableSource(db,compileAccessQuery("SELECT Price,Total INTO SubstitutedNumericCopy FROM FinalLayer")).savedNumeric);
    run("SELECT Price,Total INTO RepairedNumericCopy FROM FinalLayer");
    assert(types("RepairedNumericCopy").value("price")=="CURRENCY_TICKS");
    assert(q.exec("UPDATE _la_access_artifacts SET source_sha256='"+otherOrigin+"' WHERE name='SourceLayer'"));
    run("SELECT Price,Total INTO OtherArchiveCopy FROM FinalLayer");
    assert(types("OtherArchiveCopy").value("price")!="CURRENCY_TICKS");

    // Source-only legacy catalog (same shape as the historical query
    // corpus) must not be rejected by optional imported-metadata proof.
    auto legacy=QSqlDatabase::addDatabase("QSQLITE","computed-legacy-make-table");legacy.setDatabaseName(":memory:");assert(legacy.open());
    auto legacyDao=makeDaoDatabase(legacy);QSqlQuery old(legacy);
    assert(old.exec("CREATE TABLE NumericSource (ID INTEGER4, Amount DOUBLE, Flag BOOLEAN)"));
    assert(old.exec("INSERT INTO NumericSource VALUES(1,12.3456,0),(2,2.5,-1)"));
    assert(old.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB)"));
    for(const auto& [name,source]:std::vector<std::pair<QString,QByteArray>>{{"SourceLayer",first},{"FinalLayer",second}}) {
        assert(old.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('query',?,?)"));
        old.addBindValue(name);old.addBindValue(source);assert(old.exec());old.finish();
    }
    legacyDao->member("Execute",{VbaValue::string("SELECT Price,Total INTO LegacyComputedCopy FROM FinalLayer")});
    assert(sqliteColumnTypes(legacy,"LegacyComputedCopy").value("price")!="CURRENCY_TICKS");
    assert(old.exec("SELECT Price,Total FROM LegacyComputedCopy ORDER BY Price DESC")&&old.next()&&old.value(0).toDouble()==12.3456&&old.value(1).toDouble()==12.3456);
    assert(old.next()&&old.value(0).toDouble()==-2.5&&old.value(1).toDouble()==-2.5&&!old.next());old.finish();
}

void testProvenImportedQueryDefType() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","proven-imported-querytype");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery q(db);
    assert(q.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,value INTEGER)"));
    assert(q.exec("INSERT INTO records VALUES (1,9),(2,9)"));
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,status TEXT,format TEXT,source_bytes BLOB,source_sha256 TEXT)"));
    const QString origin(64,'a'),otherOrigin(64,'b');
    const QByteArray select="SELECT id,value FROM records;",update="UPDATE records SET value=1;",cross="TRANSFORM Sum(value) SELECT id FROM records GROUP BY id PIVOT id;";
    const auto put=[&](const QString& name,const QByteArray& source) {
        assert(q.prepare("INSERT INTO _la_access_artifacts(kind,name,status,format,source_bytes,source_sha256) VALUES('query',?,'source_only','access-query-sql',?,?)"));
        q.addBindValue(name);q.addBindValue(source);q.addBindValue(origin);assert(q.exec());q.finish();
    };
    const QByteArray declared="PARAMETERS p Text; SELECT p AS actual;";
    const QByteArray direct="SELECT id,value,IIf([Forms]![Example]![Find]='9',1,0) AS matched FROM records WHERE value=[Forms]![Example]![Find];";
    const QByteArray quoted="SELECT '[Forms]![Example]![Find]' AS literal FROM records;";
    const QByteArray wrapper="SELECT [OriginalDirect].[id], [OriginalDirect].[matched] FROM [OriginalDirect];";
    const QByteArray grouped="SELECT [OriginalDirect].[matched] FROM [OriginalDirect] GROUP BY [OriginalDirect].[matched];";
    const QByteArray badGrouped="SELECT [OriginalDirect].[id], [OriginalDirect].[matched] FROM [OriginalDirect] GROUP BY [OriginalDirect].[matched];";
    put("OriginalSelect",select);put("OriginalUpdate",update);put("OriginalCrosstab",cross);put("OriginalDeclared",declared);put("OriginalDirect",direct);put("OriginalQuoted",quoted);put("OriginalWrapper",wrapper);put("OriginalGrouped",grouped);put("OriginalBadGrouped",badGrouped);
    const auto row=[&](const QString& name,const QByteArray& source,int type,const QString& status="metadata_only"){
        return QJsonObject{{"name",name},{"query_type",type},{"status",status},{"sql_sha256",QString::fromLatin1(QCryptographicHash::hash(source,QCryptographicHash::Sha256).toHex())}};
    };
    const QJsonObject idField{{"name","id"},{"dao_type",4},{"size",4},{"source_table","records"},{"source_field","id"}};
    const QJsonObject computedField{{"name","value"},{"dao_type",10},{"size",0},{"source_table",""},{"source_field",""}};
    auto selectRow=row("OriginalSelect",select,0),crossRow=row("OriginalCrosstab",cross,16);
    selectRow["fields"]=QJsonArray{idField,computedField};crossRow["fields"]=QJsonArray{idField};
    const QJsonObject implicitParameter{{"name","[Forms]![Example]![Find]"},{"dao_type",10}};
    const QJsonObject declaredParameter{{"name","p"},{"dao_type",10}};
    auto declaredRow=row("OriginalDeclared",declared,0);
    crossRow["parameters"]=QJsonArray{implicitParameter};
    declaredRow["parameters"]=QJsonArray{implicitParameter,declaredParameter};
    auto directRow=row("OriginalDirect",direct,0),quotedRow=row("OriginalQuoted",quoted,0);
    directRow["parameters"]=QJsonArray{implicitParameter};quotedRow["parameters"]=QJsonArray{implicitParameter};
    const QJsonObject matchedField{{"name","matched"},{"dao_type",4},{"size",4},{"source_table",""},{"source_field",""}};
    directRow["fields"]=QJsonArray{idField,computedField,matchedField};
    auto wrapperRow=row("OriginalWrapper",wrapper,0);wrapperRow["parameters"]=QJsonArray{implicitParameter};
    wrapperRow["fields"]=QJsonArray{idField,matchedField};
    auto groupedRow=row("OriginalGrouped",grouped,0),badGroupedRow=row("OriginalBadGrouped",badGrouped,0);
    groupedRow["parameters"]=QJsonArray{implicitParameter};groupedRow["fields"]=QJsonArray{matchedField};
    badGroupedRow["parameters"]=QJsonArray{implicitParameter};badGroupedRow["fields"]=QJsonArray{idField,matchedField};
    const QJsonArray rows{selectRow,row("OriginalUpdate",update,48,"not_inspected_nonlocal_or_action"),crossRow,declaredRow,directRow,quotedRow,wrapperRow,groupedRow,badGroupedRow};
    const auto sidecar=[&](const QJsonArray& entries,const QString& hash=QString(64,'a'),bool executed=false,bool duplicate=false){
        if(!duplicate)assert(q.exec("DELETE FROM _la_access_artifacts WHERE kind='query_metadata'"));
        const auto bytes=QJsonDocument(QJsonObject{{"format","linaccess-access-query-fields-v1"},{"records_executed",executed},{"queries",entries}}).toJson(QJsonDocument::Compact);
        assert(q.prepare("INSERT INTO _la_access_artifacts(kind,name,status,format,source_bytes,source_sha256) VALUES('query_metadata','(DAO query fields)','metadata_only','access-dao-field-metadata',?,?)"));
        q.addBindValue(bytes);q.addBindValue(hash);assert(q.exec());q.finish();
    };
    sidecar(rows);
    auto database=makeDaoDatabase(db);
    const auto get=[&](const char* name){return database->member("QueryDefs",{VbaValue::string(name)}).object;};
    auto first=get("OriginalSelect"),action=get("OriginalUpdate"),unsupported=get("OriginalCrosstab");
    assert(first->member("Type",{}).asNumber()==0&&first->member("Type",{}).numericType==VbaValue::NumericType::Integer);
    assert(action->member("Type",{}).asNumber()==48&&unsupported->member("Type",{}).asNumber()==16);
    assert(unsupported->member("SQL",{}).asText()==cross.toStdString());
    auto originalType=unsupported->member("Properties",{VbaValue::string("Type")}).object;
    auto originalSql=unsupported->member("Properties",{VbaValue::string("SQL")}).object;
    assert(originalType->scalarValue().asNumber()==16&&originalSql->scalarValue().asText()==cross.toStdString());
    auto originalParameters=unsupported->member("Parameters",{}).object;
    assert(originalParameters->member("Count",{}).asNumber()==1&&originalParameters->enumerate().size()==1);
    auto implicit=originalParameters->member("Item",{VbaValue::integer(0)}).object;
    assert(implicit->member("Name",{}).asText()=="[Forms]![Example]![Find]"&&implicit->member("Type",{}).asNumber()==10);
    assert(implicit->member("Properties",{VbaValue::string("Name")}).object->scalarValue().asText()=="[Forms]![Example]![Find]");
    assert(implicit->member("Properties",{VbaValue::string("Type")}).object->scalarValue().asNumber()==10);
    assert(originalParameters->item("[forms]![example]![find]").object==implicit);
    int unboundRead=0,unboundWrite=0;
    try{(void)implicit->member("Value",{});}catch(const VbaRuntimeError& error){unboundRead=error.number;}
    try{implicit->assign("Value",VbaValue::string("sample"));}catch(const VbaRuntimeError& error){unboundWrite=error.number;}
    assert(unboundRead==3251&&unboundWrite==3251);
    auto declaredDef=get("OriginalDeclared"),declaredParams=declaredDef->member("Parameters",{}).object;
    assert(declaredParams->member("Count",{}).asNumber()==2);
    auto bound=declaredParams->member("Item",{VbaValue::integer(1)}).object;
    assert(bound->member("Name",{}).asText()=="p"&&bound->member("Type",{}).asNumber()==10);
    bound->assign("Value",VbaValue::string("sample"));
    auto boundRs=declaredDef->member("OpenRecordset",{}).object;
    assert(boundRs->item("actual").asText()=="sample");boundRs->member("Close",{});
    auto badParams=rows;auto badDeclared=declaredRow;auto wrongType=declaredParameter;wrongType["dao_type"]=4;
    badDeclared["parameters"]=QJsonArray{implicitParameter,wrongType};badParams[3]=badDeclared;sidecar(badParams);
    // Mismatching metadata cannot alter a real compiler binding or its type.
    assert(declaredParams->member("Count",{}).asNumber()==1);
    int invalidated=0;try{(void)bound->member("Type",{});}catch(const VbaRuntimeError& error){invalidated=error.number;}assert(invalidated==3420);
    assert(declaredParams->member("Item",{VbaValue::integer(0)}).object->member("Type",{}).asNumber()==10);
    assert(declaredParams->item("p").object->member("Value",{}).asText()=="sample");
    badDeclared["parameters"]=QJsonArray{declaredParameter,declaredParameter};badParams[3]=badDeclared;sidecar(badParams);
    assert(declaredParams->member("Count",{}).asNumber()==1);
    sidecar(rows);
    // Real SELECT with a direct proven form-reference override. No override
    // must continue to resolve the existing live form context.
    int formCalls=0;
    setJetSqlObjectResolver(db,[&](auto,auto,auto){++formCalls;return VbaValue::string("9");});
    auto directDef=get("OriginalDirect"),directParam=directDef->member("Parameters",{VbaValue::integer(0)}).object;
    auto contextual=directDef->member("OpenRecordset",{VbaValue::integer(4)}).object;
    assert(contextual->item("id").asNumber()==1&&formCalls>0);contextual->member("Close",{});
    const int priorCalls=formCalls;
    directParam->assign("Value",VbaValue::string("9"));
    auto overridden=directDef->member("OpenRecordset",{VbaValue::integer(4)}).object;
    assert(overridden->item("id").asNumber()==1&&overridden->item("matched").asNumber()==1&&formCalls==priorCalls);
    assert(directDef->member("SQL",{}).asText()==direct.toStdString());
    directParam->assign("Value",VbaValue::string("not a match"));
    auto noMatch=directDef->member("OpenRecordset",{VbaValue::integer(4)}).object;
    assert(noMatch->member("EOF",{}).truthy()&&formCalls==priorCalls);noMatch->member("Close",{});
    overridden->member("Requery",{});assert(overridden->item("id").asNumber()==1&&formCalls==priorCalls);
    overridden->member("Close",{});
    auto wrapperDef=get("OriginalWrapper"),wrapperParam=wrapperDef->member("Parameters",{VbaValue::integer(0)}).object;
    wrapperParam->assign("Value",VbaValue::string("9"));
    auto wrapperRows=wrapperDef->member("OpenRecordset",{VbaValue::integer(4)}).object;
    assert(wrapperRows->member("Fields",{}).object->member("Count",{}).asNumber()==2);
    assert(wrapperRows->item("id").asNumber()==1&&wrapperRows->item("matched").asNumber()==1&&formCalls==priorCalls);
    wrapperRows->member("MoveLast",{});assert(wrapperRows->member("RecordCount",{}).asNumber()==2);
    wrapperRows->member("Close",{});
    auto groupedDef=get("OriginalGrouped"),groupedParameter=groupedDef->member("Parameters",{VbaValue::integer(0)}).object;
    groupedParameter->assign("Value",VbaValue::string("9"));
    auto groupedRs=groupedDef->member("OpenRecordset",{VbaValue::integer(4)}).object;
    groupedRs->member("MoveLast",{});assert(groupedRs->member("RecordCount",{}).asNumber()==1&&groupedRs->item("matched").asNumber()==1&&formCalls==priorCalls);
    groupedRs->member("Close",{});assert(groupedDef->member("SQL",{}).asText()==grouped.toStdString());
    auto badGroupedDef=get("OriginalBadGrouped"),badGroupedParameter=badGroupedDef->member("Parameters",{VbaValue::integer(0)}).object;
    int badGroupRefused=0;try{badGroupedParameter->assign("Value",VbaValue::string("9"));}catch(const VbaRuntimeError& error){badGroupRefused=error.number;}assert(badGroupRefused==3251);
    assert(wrapperDef->member("SQL",{}).asText()==wrapper.toStdString());
    auto quotedDef=get("OriginalQuoted");auto quotedParam=quotedDef->member("Parameters",{VbaValue::integer(0)}).object;
    int quotedRefused=0;try{quotedParam->assign("Value",VbaValue::string("9"));}catch(const VbaRuntimeError& error){quotedRefused=error.number;}assert(quotedRefused==3251);
    auto staleRows=rows;auto staleDirect=directRow;staleDirect["parameters"]=QJsonArray{};staleRows[4]=staleDirect;sidecar(staleRows);
    int overrideRefused=0;try{(void)directDef->member("OpenRecordset",{VbaValue::integer(4)});}catch(const VbaRuntimeError& error){overrideRefused=error.number;}assert(overrideRefused==3251);
    int inheritedRefused=0;try{(void)wrapperDef->member("OpenRecordset",{VbaValue::integer(4)});}catch(const VbaRuntimeError& error){inheritedRefused=error.number;}assert(inheritedRefused==3251);
    sidecar(rows);
    setJetSqlObjectResolver(db,{});
    auto fields=first->member("Fields",{}).object, computed=fields->member("Item",{VbaValue::integer(1)}).object;
    assert(fields->member("Count",{}).asNumber()==2);
    assert(computed->member("Type",{}).asNumber()==10&&computed->member("Size",{}).asNumber()==0);
    assert(computed->member("SourceTable",{}).asText().empty()&&computed->member("SourceField",{}).asText().empty());
    const auto prop=[](const std::shared_ptr<VbaObject>& field,const char* name){return field->member("Properties",{VbaValue::string(name)}).object;};
    auto originalId=fields->member("Item",{VbaValue::integer(0)}).object;
    auto originalSize=prop(computed,"Size");
    assert(prop(originalId,"Name")->scalarValue().asText()=="id");
    assert(prop(originalId,"Type")->scalarValue().asNumber()==4&&prop(originalId,"Size")->scalarValue().asNumber()==4);
    assert(prop(originalId,"SourceTable")->scalarValue().asText()=="records"&&prop(originalId,"SourceField")->scalarValue().asText()=="id");
    assert(prop(computed,"OrdinalPosition")->scalarValue().asNumber()==1&&prop(computed,"Type")->scalarValue().asNumber()==10);
    assert(originalSize->scalarValue().asNumber()==0&&prop(computed,"SourceTable")->scalarValue().asText().empty()&&prop(computed,"SourceField")->scalarValue().asText().empty());
    assert(prop(unsupported->member("Fields",{VbaValue::integer(0)}).object,"SourceTable")->scalarValue().asText()=="records");
    assert(unsupported->member("Fields",{VbaValue::integer(0)}).object->member("SourceTable",{}).asText()=="records");
    auto changed=rows;auto changedRow=selectRow;auto changedField=computedField;changedField["size"]=50;
    changedRow["fields"]=QJsonArray{idField,changedField};changed[0]=changedRow;sidecar(changed);
    int stale=0;try{(void)computed->member("Size",{});}catch(const VbaRuntimeError& error){stale=error.number;}assert(stale==3420);
    assert(first->member("Fields",{VbaValue::integer(1)}).object->member("Size",{}).asNumber()==50);
    stale=0;try{(void)originalSize->scalarValue();}catch(const VbaRuntimeError& error){stale=error.number;}assert(stale==3420);
    assert(prop(first->member("Fields",{VbaValue::integer(1)}).object,"Size")->scalarValue().asNumber()==50);
    changedField["name"]="not_original";changedField["size"]=-1;changedRow["fields"]=QJsonArray{idField,changedField};changed[0]=changedRow;sidecar(changed);
    // Invalid metadata never displaces a working derived field definition.
    assert(first->member("Fields",{VbaValue::integer(1)}).object->member("Name",{}).asText()=="value");
    changedRow["fields"]=QJsonArray{};changed[0]=changedRow;sidecar(changed);
    assert(first->member("Fields",{}).object->member("Count",{}).asNumber()==2);
    changedRow["fields"]=QJsonArray{idField,idField};changed[0]=changedRow;sidecar(changed);
    assert(first->member("Fields",{}).object->member("Count",{}).asNumber()==2);
    auto actionRow=row("OriginalUpdate",update,48);actionRow["fields"]=QJsonArray{idField};
    changed=rows;changed[1]=actionRow;sidecar(changed);
    int actionFields=0;try{(void)action->member("Fields",{});}catch(const VbaRuntimeError& error){actionFields=error.number;}assert(actionFields==3251);
    sidecar(rows);
    bool rejected=false;try{(void)unsupported->member("OpenRecordset",{});}catch(const std::exception&){rejected=true;}assert(rejected);
    assert(q.exec("SELECT value FROM records")&&q.next()&&q.value(0).toInt()==9);q.finish(); // metadata never executed UPDATE
    auto record=first->member("OpenRecordset",{}).object;assert(record&&record->item("value").asNumber()==9);record->member("Close",{});
    const auto refuse=[&]{int error=0;try{(void)first->member("Type",{});}catch(const VbaRuntimeError& e){error=e.number;}assert(error==3251);};
    sidecar(rows,otherOrigin);refuse();sidecar(rows,origin,true);refuse();
    auto badRows=rows;auto bad=badRows[0].toObject();bad["sql_sha256"]=QString(64,'c');badRows[0]=bad;sidecar(badRows);refuse();
    badRows=rows;bad=badRows[0].toObject();bad["query_type"]=99;badRows[0]=bad;sidecar(badRows);refuse();
    badRows=rows;badRows.append(rows[0]);sidecar(badRows);refuse();
    sidecar(rows);sidecar(rows,origin,false,true);refuse();sidecar(rows);
    assert(first->member("Type",{}).asNumber()==0);
    int readOnly=0;try{first->assign("Type",VbaValue::integer(48));}catch(const VbaRuntimeError& e){readOnly=e.number;}assert(readOnly==383);
    // Detached SQL changes cannot keep the original classification.
    first->assign("SQL",VbaValue::string("SELECT id FROM records;"));refuse();
    first->member("Close",{}); // Reopen the unchanged archived QueryDef for the copy checks.
    assert(q.exec("SELECT value FROM records")&&q.next()&&q.value(0).toInt()==9);q.finish();
    // A native independent SQL copy can expose exact source metadata,
    // but that evidence must be verified dynamically and cease after edits.
    assert(q.exec("CREATE TABLE IF NOT EXISTS main._la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    const auto putCopy=[&](const QString& name,const QString& original,const QByteArray& sql,const QString& sourceHash=QString(64,'a')) {
        const QJsonObject provenance{{"name",original},{"source_sha256",sourceHash},
            {"sql_sha256",QString::fromLatin1(QCryptographicHash::hash(sql,QCryptographicHash::Sha256).toHex())}};
        const QJsonObject definition{{"sql",QString::fromUtf8(sql)},{"imported_query_origin",provenance}};
        assert(q.prepare("INSERT INTO main._la_objects(kind,name,definition) VALUES('query',?,?)"));
        q.addBindValue(name);q.addBindValue(QString::fromUtf8(QJsonDocument(definition).toJson(QJsonDocument::Compact)));
        assert(q.exec());q.finish();
    };
    putCopy("CopySelect","OriginalSelect",select);putCopy("CopyDeclared","OriginalDeclared",declared);
    putCopy("CopyUnsupported","OriginalCrosstab",cross);putCopy("CopyDirect","OriginalDirect",direct);
    putCopy("UnprovenCopy","OriginalSelect",select,otherOrigin);
    auto copied=get("CopySelect"),copiedFields=copied->member("Fields",{}).object;
    auto copiedValue=copiedFields->member("Item",{VbaValue::integer(1)}).object;
    assert(copied->member("Type",{}).asNumber()==0&&copiedValue->member("Type",{}).asNumber()==10&&copiedValue->member("Size",{}).asNumber()==0);
    assert(copiedValue->member("SourceTable",{}).asText().empty()&&copiedValue->member("SourceField",{}).asText().empty());
    auto copyRs=copied->member("OpenRecordset",{VbaValue::integer(4)}).object;
    assert(copyRs->item("value").asNumber()==9);copyRs->member("Close",{});
    // The raw synthetic SQLite INTEGER column does not itself prove a DAO
    // field type. Invalid provenance must fall back to that honest refusal.
    const auto assertUnprovenField=[&](const std::shared_ptr<VbaObject>& query) {
        auto field=query->member("Fields",{VbaValue::integer(1)}).object;
        assert(field->member("Name",{}).asText()=="value");
        int error=0;try{(void)field->member("Type",{});}catch(const VbaRuntimeError& failure){error=failure.number;}
        assert(error==3251);
    };
    assertUnprovenField(get("UnprovenCopy"));
    const auto archiveSql=[&](const QByteArray& source) {
        assert(q.prepare("UPDATE main._la_access_artifacts SET source_bytes=? WHERE kind='query' AND name='OriginalSelect'"));
        q.addBindValue(source);assert(q.exec()&&q.numRowsAffected()==1);q.finish();
    };
    archiveSql("SELECT id FROM records;");
    int staleCopyField=0;try{(void)copiedValue->member("Size",{});}catch(const VbaRuntimeError& error){staleCopyField=error.number;}
    assert(staleCopyField==3420);assertUnprovenField(copied);
    archiveSql(select);
    assert(copied->member("Fields",{VbaValue::integer(1)}).object->member("Type",{}).asNumber()==10);
    auto currentCopyField=copied->member("Fields",{VbaValue::integer(1)}).object;
    copied->assign("SQL",VbaValue::string("SELECT id FROM records;"));
    assert(copied->member("Fields",{}).object->member("Count",{}).asNumber()==1);
    staleCopyField=0;try{(void)currentCopyField->member("Name",{});}catch(const VbaRuntimeError& error){staleCopyField=error.number;}assert(staleCopyField==3420);
    assert(get("OriginalSelect")->member("Fields",{VbaValue::integer(1)}).object->member("Type",{}).asNumber()==10);
    auto copiedDeclared=get("CopyDeclared"),copiedParams=copiedDeclared->member("Parameters",{}).object;
    assert(copiedParams->member("Count",{}).asNumber()==2);
    auto copiedP=copiedParams->item("p").object,copiedImplicit=copiedParams->item("[Forms]![Example]![Find]").object;
    assert(copiedImplicit->member("Type",{}).asNumber()==10&&copiedP->member("Type",{}).asNumber()==10);
    copiedP->assign("Value",VbaValue::string("copy value"));
    auto paramRs=copiedDeclared->member("OpenRecordset",{}).object;
    assert(paramRs->item("actual").asText()=="copy value");paramRs->member("Close",{});
    int noImplicit=0;try{copiedImplicit->assign("Value",VbaValue::string("x"));}catch(const VbaRuntimeError& error){noImplicit=error.number;}assert(noImplicit==3251);
    auto copiedDirect=get("CopyDirect")->member("Parameters",{VbaValue::integer(0)}).object;
    noImplicit=0;try{copiedDirect->assign("Value",VbaValue::string("9"));}catch(const VbaRuntimeError& error){noImplicit=error.number;}assert(noImplicit==3251);
    copiedDeclared->assign("SQL",VbaValue::string("PARAMETERS n Long; SELECT n AS actual;"));
    assert(copiedParams->member("Count",{}).asNumber()==1&&copiedParams->item("n").object->member("Type",{}).asNumber()==4);
    int staleCopyParam=0;try{(void)copiedP->member("Type",{});}catch(const VbaRuntimeError& error){staleCopyParam=error.number;}assert(staleCopyParam==3420);
    auto copiedUnsupported=get("CopyUnsupported");
    assert(copiedUnsupported->member("Type",{}).asNumber()==16&&copiedUnsupported->member("Fields",{}).object->member("Count",{}).asNumber()==1);
    rejected=false;try{(void)copiedUnsupported->member("OpenRecordset",{});}catch(const std::exception&){rejected=true;}assert(rejected);
    copiedUnsupported->assign("SQL",VbaValue::string("SELECT id FROM records;"));
    assert(copiedUnsupported->member("Type",{}).asNumber()==0&&copiedUnsupported->member("Fields",{}).object->member("Count",{}).asNumber()==1);
    unsupported->member("Close",{});
    // This final shadow lives only in the disposable in-memory database.
    // Avoid unrelated DROP TABLE while prepared DAO schema handles still exist.
    assert(q.exec("CREATE TABLE OriginalDirect (id INTEGER, matched INTEGER)"));
    int shadowRefused=0;try{(void)wrapperDef->member("OpenRecordset",{VbaValue::integer(4)});}catch(const VbaRuntimeError& error){shadowRefused=error.number;}assert(shadowRefused==3251);
}


int main(int argc, char** argv) {
    QCoreApplication app(argc, argv);
    testProvenImportedQueryDefType();
    testNativeQueryCatalogProperties();
    testImportedComputedMakeTableTypes();
    testImportedComputedScalarMakeTableTypes();
    testImportedGroupedMakeTableOrigins();
    testLocalizedExplicitSqlCasts();
    testNativeSqlStrConv();
    testRootCurrencyAssignmentExact();
    testImportedQueryOverlay();
    testProjectErrorContexts();
    testNativeDaoArrays();
    testNativeIntrinsicFieldProperties();
    testNativeFieldDisplayProperties();
    testNativeDateInputMaskProperty();
    testNativeNullFormatDisplay();
    testNativeDecimalPlacesAuthoring();
    testNativeLookupAuthoring();
    testNativeDateIndexSeek();
    testNativeTableIndexSeek();
    testNativeIndexRename();
    testNativeConstraintIndexRename();
    testNativeNullableIndexSeek();
    testNativeNullableScalarIndexSeek();
    testNativeIgnoreNullsIndex();
    testNativeIgnoreNullsSqlDdl();
    testNativeManagedSqlIndexOptions();
    testManagedSqlCreateTable();
    testManagedSqlBooleanCreateTable();
    testManagedSqlAlterColumns();
    testManagedSqlNamedConstraints();
    testNativeDecimalIndexSeek();
    testNativeDecimalRelations();
    testNativeTextIndexSeek();
    testNativePercentPosition();
    testNativeTransferText();
    testMakeTableDirectFieldStorage();
    testExactDecimalDataExchange();
    testNativeDesignerDecimal();
    testExactDecimalValidationRules();
    testNativeHtmlExport();
    testNativeXmlAppend();
    testNativeNumericTypeChanges();
    testNativeDateValidation();
    testNativeRecordValidation();
    testNativeRecordCalendarValidation();
    testNativeScopedFormProofPhases();
    testNativeRecordListsAndUnknown();
    testGroupedNativeRecordValidation();
    testNativeTextValidation();
    testNativeFieldOrder();
    testNativeBooleanValidation();
    testNativeNumericValidation();
    testNativeNullValidation();
    testGroupedNativeFieldValidation();
    testNativeAccessDateLiterals();
    testNativeDateConstructorDefaults();
    testNativeRelativeDateDefaults();
    testNativeDateRelations();
    testNativeDateDefaults();
    testNativeCalculatedTableDefaults();
    testNativeSingleRelations();
    testNativeCurrencyRelations();
    testNativeSingleSchemaAndWrites();
    testNativeDaoWriteCapability();
    testExistingNativeTableRename();
    testShadowedDaoRowIdentity();
    testExistingNativePrimaryIndexes();
    testNativeFieldPropertyChanges();
    testOneToOneNativeRelations();
    testEnforcedNativeRelations();
    testDetachedRelationCreation();
    testDetachedTableCreation();
    testAppendNativeAutoNumber();
    testVariantArraysDao();
    testAccessEvalNumericOracle();
    testOwnedQueryRename();
    testDaoGetRows();
    testNativeOptimisticRecordset();
    testNativeMoveZeroRefresh();
    testNativeRecordsetPopulation();
    testForwardOnlyDao();
    testNativeRecordsetsCollection();
    testOwnedQueryDefs();
    testSqlVbaFunctions();
    testDdlRecordsAffected();
    testTypedSqlTargets();
    testDeclaredParameterTypes();
    testIntegerConversionDao();
    testBooleanQueryParameters();
    testDaoCursors();
    testDaoTransactions();
    testTableDefSchemaFields();
    testDaoRelations();
    testDaoSingleFields();
    testDaoIndexes();
    testDaoTableGenerations();
    testSqlRgbDao();
    auto db = QSqlDatabase::addDatabase("QSQLITE"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery q(db);
    assert(q.exec("CREATE TABLE items (id INTEGER PRIMARY KEY, qty REAL, label TEXT DEFAULT 'default')"));
    assert(q.exec("INSERT INTO items VALUES (1,2,NULL),(2,3,'two')"));
    assert(q.exec("CREATE TABLE unicode_values(id INTEGER PRIMARY KEY,[Änderung] INTEGER)"));
    assert(q.exec("INSERT INTO unicode_values VALUES(1,3)"));
    Host host(db);
    const auto unicode=linaccess::executeVbaProcedure(R"VBA(Sub Übertragen()
Dim größe As Double
Dim sätze As DAO.Recordset
größe=4
Set sätze=CurrentDb.OpenRecordset("unicode_values")
sätze.Edit
sätze!Änderung=sätze!Änderung+größe
sätze.Update
sätze.Close
End Sub)VBA","Übertragen",host);
    assert(unicode.status==linaccess::VbaExecutionStatus::Completed);
    assert(q.exec("SELECT [Änderung] FROM unicode_values WHERE id=1") && q.next() && q.value(0).toInt()==7); q.finish();
    {
        auto database=linaccess::makeDaoDatabase(db);
        const auto definitions=database->member("TableDefs",{}).object;
        assert(definitions==database->member("TableDefs",{}).object);
        int wrongThreadMember=0,wrongThreadEnumeration=0;
        std::thread foreign([&] {
            try { (void)definitions->member("Count",{}); } catch(const linaccess::VbaRuntimeError& error) { wrongThreadMember=error.number; }
            try { (void)definitions->enumerate(); } catch(const linaccess::VbaRuntimeError& error) { wrongThreadEnumeration=error.number; }
        });
        foreign.join(); assert(wrongThreadMember==3251 && wrongThreadEnumeration==3251);
        assert(definitions->member("Count",{}).asNumber()==2 && definitions->member("Count",{}).numericType==linaccess::VbaValue::NumericType::Integer);
        assert(q.exec("CREATE TABLE _la_private_metadata(secret TEXT)"));
        assert(q.exec("CREATE VIEW visible_query AS SELECT * FROM items"));
        assert(definitions->member("Count",{}).asNumber()==2);
        const auto table=database->member("TableDefs",{linaccess::VbaValue::string("ITEMS")}).object;
        assert(table==definitions->member("Item",{linaccess::VbaValue::numeric(0)}).object);
        assert(table==definitions->item("items").object);
        assert(table->member("Name",{}).asText()=="items");
        const auto recordCount=table->member("RecordCount",{}); assert(recordCount.asNumber()==2 && recordCount.numericType==linaccess::VbaValue::NumericType::Long);
        try { table->assign("RecordCount",linaccess::VbaValue::integer(8)); assert(false); }
        catch(const linaccess::VbaRuntimeError& error) { assert(error.number==383); }
        try { (void)table->member("RecordCount",{linaccess::VbaValue::integer(0)}); assert(false); }
        catch(const linaccess::VbaRuntimeError& error) { assert(error.number==450); }
        assert(q.exec("SAVEPOINT record_count_probe"));
        assert(q.exec("INSERT INTO items VALUES(3,9,'probe')")); assert(table->member("RecordCount",{}).asNumber()==3);
        assert(q.exec("ROLLBACK TO record_count_probe")); assert(q.exec("RELEASE record_count_probe"));
        assert(table->member("RecordCount",{}).asNumber()==2);
        assert(q.exec("CREATE TEMP TABLE items(id INTEGER)")); assert(q.exec("INSERT INTO temp.items VALUES(1)"));
        assert(table->member("RecordCount",{}).asNumber()==2); assert(q.exec("DROP TABLE temp.items"));
        assert(definitions->enumerate().size()==2);
        for (const auto& [arguments,number]:std::vector<std::pair<std::vector<linaccess::VbaValue>,int>>{
            {{},450},{{linaccess::VbaValue{}},94},{{linaccess::VbaValue::numeric(-1)},3265},{{linaccess::VbaValue::string("missing")},3265}}) {
            try { (void)definitions->member("Item",arguments); assert(false); }
            catch(const linaccess::VbaRuntimeError& error) { assert(error.number==number); }
        }
        auto rows=table->member("OpenRecordset",{}).object;
        const auto recordFields=rows->member("Fields",{}).object;
        assert(recordFields==rows->member("Fields",{linaccess::VbaValue::missing()}).object);
        const auto firstField=rows->member("Fields",{linaccess::VbaValue::empty()}).object;
        assert(firstField->member("Name",{}).asText()=="id" && firstField==recordFields->member("Item",{linaccess::VbaValue::numeric(0.5)}).object);
        const auto namedField=recordFields->member("Item",{linaccess::VbaValue::string("QTY")}).object;
        assert(namedField->member("Name",{}).asText()=="qty" && namedField==recordFields->enumerate()[1].object);
        for(const auto& [index,expected]:std::vector<std::pair<linaccess::VbaValue,int>>{{{},94},{linaccess::VbaValue::integer(-1),3265},{linaccess::VbaValue::string("absent"),3265}}) {
            try { (void)rows->member("Fields",{index}); assert(false); }
            catch(const linaccess::VbaRuntimeError& error) { assert(error.number==expected); }
        }
        int duplicateField=0;
        try {
            const auto duplicateRows=database->member("OpenRecordset",{linaccess::VbaValue::string("SELECT id AS same,qty AS same FROM items")}).object;
            duplicateRows->member("MoveLast",{});duplicateRows->member("MoveFirst",{});assert(duplicateRows->member("RecordCount",{}).asNumber()==2);
            (void)duplicateRows->member("Fields",{linaccess::VbaValue::integer(0)});
        } catch(const linaccess::VbaRuntimeError& error) { duplicateField=error.number; }
        assert(duplicateField==3251);
        rows->member("Edit",{}); rows->assignItem("qty",linaccess::VbaValue::numeric(2.5)); rows->member("Update",{}); rows->member("Close",{});
        assert(q.exec("SELECT qty FROM items WHERE id=1") && q.next() && q.value(0).toDouble()==2.5); q.finish();
        assert(q.exec("UPDATE items SET qty=2 WHERE id=1"));
        assert(q.exec("CREATE TABLE transient_table(value INTEGER)"));
        assert(definitions->member("Count",{}).asNumber()==3);
        auto transient=definitions->item("transient_table").object;
        assert(q.exec("DROP TABLE transient_table"));
        assert(definitions->member("Count",{}).asNumber()==2);
        definitions->member("Refresh",{});
        try { (void)definitions->member("Refresh",{linaccess::VbaValue::integer(1)}); assert(false); }
        catch(const linaccess::VbaRuntimeError& error) { assert(error.number==450); }
        try { (void)transient->member("Name",{}); assert(false); }
        catch(const linaccess::VbaRuntimeError& error) { assert(error.number==3420); }
        assert(q.exec("CREATE TABLE transient_table(value INTEGER)"));
        assert(definitions->item("transient_table").object!=transient);
        assert(q.exec("DROP TABLE transient_table"));
    }
    {
        auto closedDb=QSqlDatabase::addDatabase("QSQLITE","closed-tabledefs"); closedDb.setDatabaseName(":memory:"); assert(closedDb.open());
        QSqlQuery schema(closedDb); assert(schema.exec("CREATE TABLE one_table(value INTEGER)")); schema.finish();
        auto database=linaccess::makeDaoDatabase(closedDb);
        auto definitions=database->member("TableDefs",{}).object;
        auto definition=definitions->item("one_table").object; closedDb.close();
        for (const auto& object:{definitions,definition}) {
            try { (void)object->member(object==definitions ? "Count" : "Name",{}); assert(false); }
            catch(const linaccess::VbaRuntimeError& error) { assert(error.number==3420); }
        }
    }
    {
        const auto database=linaccess::makeDaoDatabase(db);
        auto definition=database->member("CreateQueryDef",{linaccess::VbaValue::string(""),linaccess::VbaValue::string("PARAMETERS [minimum] Long; SELECT id,qty,label INTO [made table] FROM items WHERE id>=[minimum]")}).object;
        definition->member("Parameters",{linaccess::VbaValue::string("minimum")}).object->assign("Value",linaccess::VbaValue::numeric(1));
        assert(db.transaction());
        definition->member("Execute",{});
        assert(definition->member("RecordsAffected",{}).asNumber()==2);
        assert(q.exec("SELECT id,qty,label FROM [made table] ORDER BY id") && q.next());
        assert(q.value(0).toInt()==1 && q.value(1).toDouble()==2 && q.value(2).isNull());
        assert(q.next() && q.value(0).toInt()==2 && q.value(1).toDouble()==3 && q.value(2).toString()=="two"); assert(!q.next()); q.finish();
        bool exists=false;
        try { definition->member("Execute",{}); } catch(const linaccess::VbaRuntimeError& error) { exists=error.number==3010; }
        assert(exists && db.rollback() && !db.tables().contains("made table"));
        database->member("Execute",{linaccess::VbaValue::string("SELECT id,label INTO [empty table] FROM items WHERE id<0")});
        assert(database->member("RecordsAffected",{}).asNumber()==0);
        assert(q.exec("SELECT COUNT(*) FROM [empty table]") && q.next() && q.value(0).toInt()==0); q.finish();
        database->member("Execute",{linaccess::VbaValue::string("DROP TABLE [empty table]")});
        bool external=false;
        try { (void)linaccess::compileAccessQuery("SELECT id INTO [copy] IN 'external.mdb' FROM items"); }
        catch(const linaccess::VbaRuntimeError& error) { external=error.number==3251; }
        assert(external && !db.tables().contains("copy"));
        assert(db.transaction());
        bool failedCreation=false;
        try { database->member("Execute",{linaccess::VbaValue::string("SELECT absent_function(id) AS value INTO [failed table] FROM items")}); }
        catch(const linaccess::VbaRuntimeError& error) { failedCreation=error.number==3085; }
        assert(failedCreation && !db.tables().contains("failed table"));
        assert(q.exec("INSERT INTO items VALUES(3,9,'outer transaction survives')")); q.finish();
        assert(db.rollback());
        assert(q.exec("SELECT COUNT(*) FROM items") && q.next() && q.value(0).toInt()==2); q.finish();
        bool selected=false;
        try { database->member("Execute",{linaccess::VbaValue::string("WITH values_source AS (SELECT 1) SELECT * FROM values_source")}); }
        catch(const linaccess::VbaRuntimeError& error) { selected=error.number==3065; }
        assert(selected);
    }
    for (const auto& mode:std::vector<std::pair<std::string,bool>>{{"Binary",false},{"Text",true},{"Database",true},{"Binary",false}}) {
        const auto result=linaccess::executeVbaProcedure("Option Compare "+mode.first+"\nFunction CompareMode() As Boolean\nWith CurrentDb.TableDefs(\"items\")\nCompareMode=(.Name=\"ITEMS\")\nEnd With\nEnd Function\n","CompareMode",host);
        assert(result.status==linaccess::VbaExecutionStatus::Completed && result.typedReturnValue && result.typedReturnValue->boolean==mode.second);
    }
    const auto withResult=linaccess::executeVbaProcedure(R"VBA(Sub WithRecords()
With OpenOnce()
.Edit
.Fields("qty").Value=2.75
.Update
With .Fields("qty")
Me!NestedValue=.Value
End With
.Close
End With
End Sub
Function OpenOnce() As Object
Me!Opened=CLng(Nz(Me!Opened,0))+1
Set OpenOnce=CurrentDb.OpenRecordset("items")
End Function)VBA","WithRecords",host);
    assert(withResult.status==linaccess::VbaExecutionStatus::Completed);
    assert(host.fields["Opened"]=="1" && host.fields["NestedValue"]=="2.75");
    assert(q.exec("SELECT qty FROM items WHERE id=1") && q.next() && q.value(0).toDouble()==2.75); q.finish();
    const auto withResume=linaccess::executeVbaProcedure(R"VBA(Sub WithResume()
On Error GoTo Repair
With CurrentDb.OpenRecordset("items")
.Edit
.Fields("qty").Value=1/0
.Fields("qty").Value=2.5
.Update
.Close
End With
Exit Sub
Repair:
Resume Next
End Sub)VBA","WithResume",host);
    assert(withResume.status==linaccess::VbaExecutionStatus::Completed);
    assert(q.exec("SELECT qty FROM items WHERE id=1") && q.next() && q.value(0).toDouble()==2.5); q.finish();
    const auto withExit=linaccess::executeVbaProcedure(R"VBA(Sub WithExit()
Dim i As Long
With CurrentDb.OpenRecordset("items")
For i=1 To 3
With .Fields("qty")
If i=1 Then Exit For
End With
Next
.Close
End With
End Sub)VBA","WithExit",host);
    assert(withExit.status==linaccess::VbaExecutionStatus::Completed);
    assert(linaccess::validateVbaProcedure("Sub IllegalWith()\n.Value=1\nEnd Sub","IllegalWith").status!=linaccess::VbaExecutionStatus::Completed);
    assert(q.exec("UPDATE items SET qty=2 WHERE id=1")); q.finish();
    const auto result = linaccess::executeVbaProcedure(R"VBA(
Sub Run()
Dim db As DAO.Database
Dim rs As DAO.Recordset
Dim total As Double
Set db = CurrentDb()
Set rs = db.OpenRecordset("items", dbOpenDynaset)
total = 0
Do While Not rs.EOF
    total = total + rs!qty
    rs.Edit
    rs!qty = rs!qty * 2
    rs.Update
    rs.MoveNext
Loop
rs.AddNew
rs!qty = total
rs.Fields("label").Value = "new"
rs.Update
rs.Close
Set rs = Nothing
End Sub
)VBA", "Run", host);
    if (result.status != linaccess::VbaExecutionStatus::Completed) std::cerr << result.explanation << " line " << result.line << '\n';
    assert(result.status == linaccess::VbaExecutionStatus::Completed);
    assert(q.exec("SELECT qty FROM items ORDER BY id"));
    assert(q.next() && q.value(0).toDouble() == 4);
    assert(q.next() && q.value(0).toDouble() == 6);
    assert(q.next() && q.value(0).toDouble() == 5);
    assert(!q.next());
    auto run = [&](const char* body) {
        return linaccess::executeVbaProcedure(std::string("Sub Test()\nDim rs As DAO.Recordset\nSet rs = CurrentDb.OpenRecordset(\"items\")\n") + body + "\nEnd Sub", "Test", host);
    };
    assert(run("Me!DefaultQty=rs(\"qty\")\nMe!DefaultIndex=rs(0)\nMe!DefaultNull=IsNull(rs(\"label\"))\nMe!ImplicitQty=rs.Fields(\"qty\")+1\nrs.Edit\nrs(\"qty\").Value=4.25\nrs.Update\nrs.MoveNext\nMe!DefaultString=(rs.Fields(\"label\")=\"two\")\nrs.Close").status==linaccess::VbaExecutionStatus::Completed);
    assert(host.fields["DefaultQty"]=="4" && host.fields["DefaultIndex"]=="1" && host.fields["DefaultNull"]=="True"
        && host.fields["ImplicitQty"]=="5" && host.fields["DefaultString"]=="True");
    assert(q.exec("SELECT qty FROM items WHERE id=1") && q.next() && q.value(0).toDouble()==4.25); q.finish();
    assert(q.exec("UPDATE items SET qty=4 WHERE id=1")); q.finish();
    assert(run("rs.Edit\nrs!qty = 99\nrs.CancelUpdate\nrs.Requery").status == linaccess::VbaExecutionStatus::Completed);
    assert(run("rs!qty = 99").status == linaccess::VbaExecutionStatus::Error);
    assert(run("rs.Close\nrs.MoveNext").status == linaccess::VbaExecutionStatus::Error);
    assert(run("rs.Delete").status == linaccess::VbaExecutionStatus::Completed);
    assert(q.exec("SELECT COUNT(*) FROM items")); assert(q.next() && q.value(0).toInt() == 2);
    assert(run("rs.AddNew\nrs.Update").status == linaccess::VbaExecutionStatus::Completed);
    assert(q.exec("SELECT label FROM items ORDER BY id DESC LIMIT 1")); assert(q.next() && q.value(0).toString() == "default");
    const auto readonly = linaccess::executeVbaProcedure("Sub Test()\nDim rs As DAO.Recordset\nSet rs = CurrentDb.OpenRecordset(\"SELECT * FROM items\", dbOpenSnapshot)\nrs.Edit\nEnd Sub", "Test", host);
    assert(readonly.status == linaccess::VbaExecutionStatus::Error);
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB)"));
    q.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES ('query',?,?)");
    q.addBindValue("minimum");
    q.addBindValue(QByteArray("PARAMETERS [Minimum] Long, [Pattern] Text(255); SELECT id,qty,label FROM items WHERE qty >= [Minimum] AND label LIKE [Pattern]"));
    assert(q.exec());
    {
        const auto imported=host.currentDatabase()->member("QueryDefs",{linaccess::VbaValue::string("minimum")}).object;
        int typeError=0; try { (void)imported->member("Type",{}); }
        catch(const linaccess::VbaRuntimeError& failure) { typeError=failure.number; }
        assert(typeError==3251);
    }
    const auto parameterized = linaccess::executeVbaProcedure(R"VBA(
Sub QueryParameters()
Dim definition As DAO.QueryDef
Dim rows As DAO.Recordset
Set definition = CurrentDb.QueryDefs("minimum")
definition.Parameters("minimum").Value = 3
definition.Parameters("pattern").Value = "t*"
Set rows = definition.OpenRecordset(dbOpenSnapshot)
If Not rows.EOF Then rows.MoveLast
Me!Result = CStr(rows.RecordCount)
rows.Close
Set definition = CurrentDb.CreateQueryDef("", "PARAMETERS [Identifier] Long; UPDATE items SET label = 'changed' WHERE id=[Identifier]")
definition.Parameters(0).Value = 2
definition.Execute(128)
Me!Affected = CStr(definition.RecordsAffected)
End Sub
)VBA", "QueryParameters", host);
    if (parameterized.status != linaccess::VbaExecutionStatus::Completed)
        std::cerr << "QueryDef regression failed at line " << parameterized.line << ": " << parameterized.explanation << '\n';
    assert(parameterized.status == linaccess::VbaExecutionStatus::Completed);
    assert(host.fields["Result"] == "1" && host.fields["Affected"] == "1");
    assert(q.exec("SELECT label FROM items WHERE id=2")); assert(q.next() && q.value(0).toString() == "changed");
    const auto parameterCollection=linaccess::executeVbaProcedure(R"VBA(
Sub CollectionExecution()
Dim definition As DAO.QueryDef
Dim parameters As Object
Dim parameter As DAO.Parameter
Dim first As DAO.Parameter
Dim rows As DAO.Recordset
Dim names As String
Set definition=CurrentDb.CreateQueryDef("", "PARAMETERS [first] Long, [second] Long; SELECT [first]+[second] AS result")
Set parameters=definition.Parameters
Set first=parameters.Item(Index:=0)
If Not (first Is definition.Parameters(Index:="FIRST")) Then Err.Raise 5
Me!ParameterIdentity=CStr(first Is definition.Parameters("FIRST"))
Me!ParameterCount=CStr(parameters.Count)
If VarType(parameters.Count)<>vbInteger Then Err.Raise 5
names=""
For Each parameter In parameters
Let parameter=3
names=names & parameter.Name & ":"
Next
Me!ParameterNames=names
parameters.Refresh
If Not (first Is parameters.Item(Index:="first")) Then Err.Raise 5
If first.Value<>3 Or parameters.Item(Index:="second").Value<>3 Then Err.Raise 5
Set rows=definition.OpenRecordset(dbOpenSnapshot)
Me!CollectionValue=CStr(rows.Fields(0).Value)
rows.Close
definition.SQL="PARAMETERS [replacement] Long; SELECT [replacement] AS result"
parameters.Refresh
Me!ReplacementCount=CStr(parameters.Count)
On Error Resume Next
Me!InvalidName=first.Name
Me!StaleParameter=CStr(Err.Number)
On Error GoTo 0
definition.Close
Err.Clear
On Error Resume Next
Me!InvalidCount=parameters.Count
Me!ClosedParameters=CStr(Err.Number)
Err.Clear
parameters.Refresh
Me!ClosedParameterRefresh=CStr(Err.Number)
End Sub
)VBA","CollectionExecution",host);
    assert(parameterCollection.status==linaccess::VbaExecutionStatus::Completed);
    assert(host.fields["ParameterIdentity"]=="True" && host.fields["ParameterCount"]=="2");
    assert(host.fields["ParameterNames"]=="first:second:" && host.fields["CollectionValue"]=="6");
    assert(host.fields["ReplacementCount"]=="1" && host.fields["StaleParameter"]=="3420" && host.fields["ClosedParameters"]=="3420" && host.fields["ClosedParameterRefresh"]=="3420");
    auto emptyDefinition=host.currentDatabase()->member("CreateQueryDef",{linaccess::VbaValue::string(""),linaccess::VbaValue::string("SELECT 1")}).object;
    auto emptyParameters=emptyDefinition->member("Parameters",{}).object;
    assert(emptyParameters->member("Count",{}).asNumber()==0 && emptyParameters->enumerate().empty());
    emptyParameters->member("Refresh",{});
    int refreshArguments=0; try { emptyParameters->member("Refresh",{linaccess::VbaValue::integer(1)}); }
    catch(const linaccess::VbaRuntimeError& error) { refreshArguments=error.number; } assert(refreshArguments==450);
    bool absentIndex=false;
    try { (void)emptyParameters->member("Item",{linaccess::VbaValue::numeric(0)}); }
    catch(const linaccess::VbaRuntimeError& error) { absentIndex=error.number==3265; }
    assert(absentIndex);
    auto replaced=host.currentDatabase()->member("CreateQueryDef",{linaccess::VbaValue::string(""),linaccess::VbaValue::string("PARAMETERS [same] Long; SELECT [same]")}).object;
    auto collection=replaced->member("Parameters",{}).object;
    auto oldParameter=collection->member("Item",{linaccess::VbaValue::numeric(0)}).object;
    replaced->assign("SQL",linaccess::VbaValue::string("PARAMETERS [same] Text; SELECT [same]"));
    auto newParameter=collection->item("SAME").object;
    assert(newParameter!=oldParameter && collection->member("Count",{}).asNumber()==1);
    bool staleReference=false;
    try { (void)oldParameter->member("Value",{}); }
    catch(const linaccess::VbaRuntimeError& error) { staleReference=error.number==3420; }
    assert(staleReference);
    newParameter->assign("Value",linaccess::VbaValue::string("new value"));
    auto replacementRows=replaced->member("OpenRecordset",{}).object;
    assert(replacementRows->member("Fields",{linaccess::VbaValue::numeric(0)}).object->member("Value",{}).asText()=="new value");
    replacementRows->member("Close",{});
    replaced->member("Close",{});
    bool closedName=false;
    try { (void)newParameter->member("Name",{}); }
    catch(const linaccess::VbaRuntimeError& error) { closedName=error.number==3420; }
    assert(closedName);
    const auto missingParameter = linaccess::executeVbaProcedure(
        "Sub Test()\nDim definition As DAO.QueryDef\nDim rows As DAO.Recordset\nSet definition=CurrentDb.QueryDefs(\"minimum\")\nSet rows=definition.OpenRecordset()\nEnd Sub", "Test", host);
    assert(missingParameter.status == linaccess::VbaExecutionStatus::Error && missingParameter.errorNumber == 3061);
    const auto storeQuery = [&](const QString& name, const QByteArray& sql) {
        q.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES ('query',?,?)");
        q.addBindValue(name); q.addBindValue(sql); assert(q.exec());
    };
    storeQuery("base", "SELECT * FROM items");
    storeQuery("child", "SELECT * FROM base WHERE qty >= 3");
    assert(q.exec("CREATE TEMP VIEW user_view AS SELECT 42 AS answer"));
    storeQuery("user_view", "SELECT 99 AS answer");
    assert(linaccess::installAccessQueryViews(db) >= 2);
    assert(q.exec("SELECT COUNT(*) FROM child")); assert(q.next() && q.value(0).toInt() == 2);
    q.finish();
    storeQuery("BASE", "SELECT * FROM items WHERE id=2");
    assert(linaccess::installAccessQueryViews(db) >= 2);
    assert(q.exec("SELECT COUNT(*) FROM child")); assert(q.next() && q.value(0).toInt() == 1);
    assert(q.exec("SELECT answer FROM user_view")); assert(q.next() && q.value(0).toInt() == 42);
    q.finish();
    assert(q.exec("CREATE TABLE ranking(id INTEGER PRIMARY KEY, category TEXT, score INTEGER)"));
    assert(q.exec("INSERT INTO ranking VALUES (1,'A',10),(2,'A',10),(3,'B',5),(4,'B',5)"));
    const auto native = linaccess::makeDaoDatabase(db);
    const auto countRows = [&](const char* sql) {
        auto rows = native->member("OpenRecordset",{linaccess::VbaValue::string(sql)});
        if(!rows.object->member("EOF",{}).truthy())rows.object->member("MoveLast",{});
        return rows.object->member("RecordCount",{}).asNumber();
    };
    assert(countRows("SELECT DISTINCTROW category FROM ranking") == 4);
    assert(countRows("SELECT DISTINCT category FROM ranking") == 2);
    assert(countRows("SELECT TOP 1 category FROM ranking ORDER BY score DESC") == 2);
    assert(countRows("SELECT TOP 3 id FROM ranking ORDER BY score DESC") == 4);
    assert(countRows("SELECT TOP 1 id FROM ranking ORDER BY score DESC,id ASC") == 1);
    assert(countRows("SELECT TOP 2 id FROM ranking") == 2);
    assert(countRows("SELECT TOP 25 PERCENT id FROM ranking ORDER BY score DESC")==2);
    assert(countRows("SELECT TOP 75 PERCENT id FROM ranking ORDER BY score DESC")==4);
    assert(countRows("SELECT TOP 25 PERCENT id FROM ranking")==1);
    assert(q.exec("CREATE TABLE ranking_children(key_value INTEGER)"));assert(q.exec("INSERT INTO ranking_children VALUES(10),(10),(10)"));q.finish();
    assert(countRows("SELECT DISTINCTROW r.category FROM ranking r INNER JOIN ranking_children c ON r.score=c.key_value")==2);
    assert(countRows("SELECT DISTINCTROW category FROM ranking r INNER JOIN ranking_children c ON r.score=c.key_value")==2);
    bool readonlyDistinctRow=false;try{QVector<linaccess::AccessQueryColumn> fields;(void)linaccess::editableAccessQueryTable(db,"SELECT DISTINCTROW r.* FROM ranking r INNER JOIN ranking_children c ON r.score=c.key_value",nullptr,nullptr,&fields);}catch(const linaccess::VbaRuntimeError& error){readonlyDistinctRow=error.number==3251;}assert(readonlyDistinctRow);
    auto aliasRows = native->member("OpenRecordset",{linaccess::VbaValue::string("SELECT TOP 1 -score AS score FROM ranking ORDER BY score DESC")});
    aliasRows.object->member("MoveLast",{});aliasRows.object->member("MoveFirst",{});
    assert(aliasRows.object->member("RecordCount",{}).asNumber() == 2);
    assert(aliasRows.object->member("Fields",{linaccess::VbaValue::numeric(0)}).object->member("Value",{}).asNumber() == -5);
    bool rejectedOrderedDistinct = false;
    try { (void)linaccess::compileAccessQuery("SELECT DISTINCT TOP 2 category FROM ranking ORDER BY category"); }
    catch (...) { rejectedOrderedDistinct = true; }
    assert(rejectedOrderedDistinct);
    bool rejectedOrdinal = false;
    try { (void)linaccess::compileAccessQuery("SELECT TOP 1 score FROM ranking ORDER BY 1"); }
    catch (...) { rejectedOrdinal = true; }
    assert(rejectedOrdinal);
    QString expensive = "SELECT 1 AS n UNION ALL SELECT count(*) FROM ";
    for (int i = 0; i < 12; ++i) expensive += (i ? ",ranking r" : "ranking r") + QString::number(i);
    bool rejectedPartialResult = false;
    try { (void)native->member("OpenRecordset",{linaccess::VbaValue::string(expensive.toStdString())}); }
    catch (const linaccess::VbaRuntimeError& error) { rejectedPartialResult = error.number == 3035; }
    assert(rejectedPartialResult);
    bool rejectedExecuteSelect = false;
    try { (void)native->member("Execute",{linaccess::VbaValue::string("SELECT 1")}); }
    catch (const linaccess::VbaRuntimeError& error) { rejectedExecuteSelect = error.number == 3065; }
    assert(rejectedExecuteSelect);
    bool rejectedDistinctRowJoin = false;
    try { (void)linaccess::compileAccessQuery("SELECT DISTINCTROW a.id FROM ranking a JOIN ranking b ON a.id=b.id"); }
    catch (...) { rejectedDistinctRowJoin = true; }
    assert(rejectedDistinctRowJoin);
    const auto mixed = linaccess::compileAccessQuery("PARAMETERS p Text; SELECT p, 'p', \"p\" WHERE 'a%' LIKE p");
    const auto bindings = linaccess::bindAccessQueryParameters(mixed,{{"p","a%"}});
    assert(bindings.value(":la_parameter_0").toString() == "a%");
    assert(bindings.value(":la_parameter_0_like").toString() == "a\\%");
    const auto datePlan = linaccess::compileAccessQuery("SELECT #12/31/2003# = #2003-12-31#, Date(), Now()");
    assert(q.exec(datePlan.sql)); assert(q.next() && q.value(0).toInt() == -1);
    assert(q.value(1).toString().endsWith("00:00:00"));
    assert(q.value(2).toString().size() == 19);
    const auto dateParameters = linaccess::compileAccessQuery("PARAMETERS d DateTime; SELECT d");
    const auto dateValues = linaccess::bindAccessQueryParameters(dateParameters,{{"d","2003-12-31"}});
    assert(dateValues.value(":la_parameter_0").toString() == "2003-12-31 00:00:00");
    bool ambiguousDate = false;
    try { (void)linaccess::compileAccessQuery("SELECT #1/2/03#"); } catch (...) { ambiguousDate = true; }
    assert(ambiguousDate);
    {
        linaccess::SqliteExecutionBudget budget(db,100000);
        assert(!q.exec("WITH RECURSIVE forever(x) AS (VALUES(1) UNION ALL SELECT x+1 FROM forever) SELECT sum(x) FROM forever"));
    }
    assert(q.exec("SELECT 1")); assert(q.next() && q.value(0).toInt() == 1);
    const auto boolValue = linaccess::qtFieldValue(QVariant(-1),"BOOLEAN");
    assert(boolValue.kind == linaccess::VbaValue::Kind::Boolean && boolValue.boolean);
    const auto textValue = linaccess::sqlFieldValue(linaccess::VbaValue::numeric(3),"TEXT");
    assert(textValue.metaType().id() == QMetaType::QString && textValue.toString() == "3");
    assert(linaccess::sqlFieldValue(linaccess::VbaValue::string("2003-12-31"),"DATETIME").toString() == "2003-12-31 00:00:00");
    bool refusedLoss = false;
    try { (void)linaccess::qtFieldValue(QVariant(qlonglong(9007199254740993LL)),"INTEGER"); }
    catch (const linaccess::VbaRuntimeError& error) { refusedLoss = error.number == 6; }
    assert(refusedLoss);

    assert(q.exec("CREATE TABLE enumeration_values(a INTEGER,b INTEGER)"));
    assert(q.exec("INSERT INTO enumeration_values VALUES(2,3)"));
    const auto enumerated = linaccess::executeVbaProcedure(R"VBA(
Sub Enumerate()
Dim rs As DAO.Recordset
Dim fld As DAO.Field
Dim i As Long
Dim visits As Long
Set rs = CurrentDb.OpenRecordset("enumeration_values")
Me!Count = rs.Fields.Count
Me!First = rs.Fields.Item(0).Name
For i = 1 To 2
For Each fld In rs.Fields
visits = visits + 1
Next fld
Next i
Me!Visits = visits
rs.Edit
For Each fld In rs.Fields
fld.Value = fld.Value * 2
Next
rs.Update
rs.Bookmark=rs.LastModified
visits = 0
For Each fld In rs.Fields
If fld.Name = "a" Then
visits = visits + 1
Exit For
End If
visits = 100
Next
Me!Exited = visits
rs.Close
End Sub
)VBA","Enumerate",host);
    if (enumerated.status != linaccess::VbaExecutionStatus::Completed) std::cerr << enumerated.explanation << " at " << enumerated.line << "\n";
    assert(enumerated.status == linaccess::VbaExecutionStatus::Completed);
    assert(host.fields["Count"] == "2" && host.fields["First"] == "a");
    assert(host.fields["Visits"] == "4" && host.fields["Exited"] == "1");
    assert(q.exec("SELECT a,b FROM enumeration_values") && q.next());
    assert(q.value(0).toInt()==4 && q.value(1).toInt()==6); q.finish();
    const auto enumerationError = linaccess::executeVbaProcedure(R"VBA(
Sub Recover()
Dim rs As DAO.Recordset
Dim fld As DAO.Field
Dim count As Long
On Error GoTo Failed
Set rs = CurrentDb.OpenRecordset("enumeration_values")
For Each fld In rs.Fields
Err.Raise 11
count = count + 1
Next fld
Me!Recovered = count
Exit Sub
Failed:
Resume Next
End Sub
)VBA","Recover",host);
    assert(enumerationError.status == linaccess::VbaExecutionStatus::Completed);
    assert(host.fields["Recovered"] == "2");
    const auto wrongCollection = linaccess::executeVbaProcedure(
        "Sub Bad()\nDim x\nFor Each x In CurrentDb\nNext\nEnd Sub","Bad",host);
    assert(wrongCollection.status == linaccess::VbaExecutionStatus::Error && wrongCollection.errorNumber == 438);
    assert(linaccess::validateVbaProcedure("Sub Bad()\nExit For\nEnd Sub","Bad").status == linaccess::VbaExecutionStatus::Error);

    assert(q.exec("CREATE TABLE property_collision(EOF INTEGER,Fields TEXT,Type INTEGER)"));
    assert(q.exec("INSERT INTO property_collision VALUES(9,'field',7)"));
    const auto collision = linaccess::executeVbaProcedure(R"VBA(
Sub Collision()
Dim rs As DAO.Recordset
Dim fld As DAO.Field
Set rs = CurrentDb.OpenRecordset("property_collision")
Me!EofField = rs!EOF
Me!EofProperty = rs.EOF
Me!FieldsField = rs!Fields
Me!FieldsCount = rs.Fields.Count
Me!CursorType = rs.Type
Me!CursorTypeKind = VarType(rs.Type)
Me!TypeField = rs!Type
rs.Edit
Set fld = rs!EOF
fld.Value = 10
Me!FieldReference = rs!EOF.Value
rs!Fields.Value = "changed"
rs!Type.Value = 11
rs.Update
rs.Close
End Sub
)VBA","Collision",host);
    assert(collision.status == linaccess::VbaExecutionStatus::Completed);
    assert(host.fields["EofField"]=="9" && host.fields["EofProperty"]=="False");
    assert(host.fields["FieldsField"]=="field" && host.fields["FieldsCount"]=="3");
    assert(host.fields["FieldReference"]=="10");
    assert(host.fields["CursorType"]=="1" && host.fields["CursorTypeKind"]=="2" && host.fields["TypeField"]=="7");
    assert(q.exec("SELECT Type FROM property_collision") && q.next() && q.value(0).toInt()==11); q.finish();
    {
        using linaccess::VbaValue;
        auto database=host.currentDatabase();
        auto dynaset=database->member("OpenRecordset",{VbaValue::string("property_collision"),VbaValue::integer(2)}).object;
        auto clone=dynaset->member("Clone",{}).object;
        assert(dynaset->member("Type",{}).asNumber()==2 && clone->member("Type",{}).asNumber()==2);
        auto snapshot=database->member("OpenRecordset",{VbaValue::string("SELECT * FROM property_collision"),VbaValue::integer(4)}).object;
        assert(snapshot->member("Type",{}).asNumber()==4 && !snapshot->member("Updatable",{}).boolean);
        auto readonlyDynaset=database->member("OpenRecordset",{VbaValue::string("SELECT * FROM property_collision"),VbaValue::integer(2)}).object;
        assert(readonlyDynaset->member("Type",{}).asNumber()==2 && !readonlyDynaset->member("Updatable",{}).boolean);
        auto definition=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("SELECT * FROM property_collision")}).object;
        auto queryDynaset=definition->member("OpenRecordset",{VbaValue::integer(2)}).object;
        auto querySnapshot=definition->member("OpenRecordset",{VbaValue::integer(4)}).object;
        assert(queryDynaset->member("Type",{}).asNumber()==2 && querySnapshot->member("Type",{}).asNumber()==4);
        for(const auto& kind:std::vector<VbaValue>{VbaValue::numeric(2.5),VbaValue::string("2"),VbaValue::missing()}) {
            auto converted=database->member("OpenRecordset",{VbaValue::string("property_collision"),kind}).object;
            assert(converted->member("Type",{}).asNumber()==(kind.kind==VbaValue::Kind::Missing ? 1 : 2)); converted->member("Close",{});
            auto parameterized=definition->member("OpenRecordset",{kind}).object;
            assert(parameterized->member("Type",{}).asNumber()==2); parameterized->member("Close",{});
        }
        auto rounded=definition->member("OpenRecordset",{VbaValue::numeric(3.5)}).object;
        assert(rounded->member("Type",{}).asNumber()==4); rounded->member("Close",{});
        for(const auto& invalid:std::vector<std::pair<VbaValue,int>>{{VbaValue::numeric(2.6),3251},{VbaValue::empty(),3251},{VbaValue{},94},{VbaValue::string("invalid"),13}}) {
            int problem=0;
            try { (void)database->member("OpenRecordset",{VbaValue::string("property_collision"),invalid.first}); }
            catch(const linaccess::VbaRuntimeError& failure) { problem=failure.number; }
            assert(problem==invalid.second);
        }


        int error=0; try { dynaset->assign("Type",VbaValue::integer(4)); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
        assert(error==383 && dynaset->member("Type",{}).asNumber()==2);
        error=0; try { (void)dynaset->member("Type",{VbaValue::integer(0)}); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==450);
        clone->member("Close",{}); dynaset->member("Close",{});
        error=0; try { (void)dynaset->member("Type",{}); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==3420);
        auto frozen=linaccess::makeDaoSnapshot(db,{"id"},{},{{QVariant(1)}});
        error=0; try { (void)frozen->member("Type",{}); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==3251);
    }

    assert(q.exec("SELECT EOF FROM property_collision") && q.next() && q.value(0).toInt()==10); q.finish();
    assert(q.exec("SELECT Fields FROM property_collision") && q.next() && q.value(0).toString()=="changed"); q.finish();
    std::cout << "DAO recordset iteration, edit, insert, fields, cancel, delete and read-only checks passed\n";
}

void testDaoTransactions() {
    using linaccess::VbaValue;
    QTemporaryDir directory; assert(directory.isValid());
    auto db=QSqlDatabase::addDatabase("QSQLITE","dao-workspace-writer"); db.setDatabaseName(directory.filePath("project.linaccess")); assert(db.open());
    QSqlQuery setup(db); assert(setup.exec("CREATE TABLE balances(id INTEGER PRIMARY KEY,amount INTEGER NOT NULL)"));
    assert(setup.exec("INSERT INTO balances VALUES(1,100),(2,200)")); setup.finish();
    auto reader=QSqlDatabase::addDatabase("QSQLITE","dao-workspace-reader"); reader.setDatabaseName(db.databaseName()); assert(reader.open());
    const auto amount=[&](QSqlDatabase source,int id=1) { QSqlQuery q(source); q.prepare("SELECT amount FROM balances WHERE id=?"); q.addBindValue(id); assert(q.exec() && q.next()); return q.value(0).toInt(); };
    const auto error=[&](const std::function<void()>& operation,int expected) { int number=0; try { operation(); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; } assert(number==expected); };
    auto engine=linaccess::makeDaoEngine(db),database=linaccess::makeDaoDatabase(db);
    auto spaces=engine->member("Workspaces",{}).object;
    auto workspace=engine->defaultMember({VbaValue::numeric(0)},true).object;
    assert(engine==linaccess::makeDaoEngine(db));
    assert(workspace==spaces->member("Item",{VbaValue::string("#Default Workspace#")}).object);
    assert(spaces->member("Count",{}).asNumber()==1 && spaces->enumerate().size()==1 && spaces->member("Count",{}).numericType==VbaValue::NumericType::Integer);
    auto databases=workspace->member("Databases",{}).object;
    assert(databases->member("Count",{}).asNumber()==1 && databases->enumerate().size()==1 && databases->member("Count",{}).numericType==VbaValue::NumericType::Integer);
    const auto defaultDatabase=workspace->defaultMember({VbaValue::numeric(0)},true).object;
    assert(defaultDatabase->member("Transactions",{}).truthy());
    assert(defaultDatabase==workspace->defaultMember({VbaValue::numeric(0)},true).object);
    error([&] { engine->defaultMember({VbaValue::numeric(1)},true); },3265);
    error([&] { workspace->member("CommitTrans",{}); },3034);
    error([&] { workspace->member("Rollback",{}); },3034);
    workspace->member("BeginTrans",{});
    database->member("Execute",{VbaValue::string("UPDATE balances SET amount=90 WHERE id=1")});
    database->member("Execute",{VbaValue::string("UPDATE balances SET amount=210 WHERE id=2")});
    assert(amount(db)==90 && amount(reader)==100);
    error([&] { workspace->member("CommitTrans",{VbaValue{}}); },94);
    error([&] { workspace->member("CommitTrans",{VbaValue::numeric(2)}); },5);
    error([&] { workspace->member("CommitTrans",{VbaValue::numeric(1)}); },3251);
    assert(amount(reader)==100);
    workspace->member("CommitTrans",{VbaValue::numeric(0)}); assert(amount(reader)==90 && amount(reader,2)==210);
    auto rows=database->member("OpenRecordset",{VbaValue::string("balances")}).object;
    const auto bookmark=rows->member("Bookmark",{});
    auto field=rows->member("Fields",{VbaValue::string("amount")}).object;
    const auto restartable=database->member("OpenRecordset",{VbaValue::string("SELECT id,amount FROM balances"),VbaValue::integer(4)}).object;
    assert(restartable->member("Restartable",{}).truthy() && !rows->member("Restartable",{}).truthy());
    error([&] {restartable->member("Restartable",{VbaValue::integer(1)});},450);
    error([&] {restartable->assign("Restartable",VbaValue::logical(false));},383);
    auto snapshot=linaccess::makeDaoSnapshot(db,{"id","amount"},{{"id","INTEGER"},{"amount","INTEGER"}},{{1,90},{2,210}},{1,2});
    workspace->member("BeginTrans",{}); rows->member("Edit",{}); rows->assignItem("amount",VbaValue::numeric(7)); rows->member("Update",{});
    assert(amount(db)==7 && amount(reader)==90);
    workspace->member("Rollback",{}); assert(amount(db)==90 && amount(reader)==90);
    error([&] { field->member("Value",{}); },3420); error([&] { rows->member("EOF",{}); },3420);
    assert(restartable->member("Restartable",{}).truthy() && !snapshot->member("Restartable",{}).truthy());
    restartable->member("Requery",{});assert(restartable->item("amount").asNumber()==90);
    restartable->member("Close",{});error([&] {restartable->member("Restartable",{});},3420);
    error([&] { linaccess::refreshDaoSnapshot(snapshot,{"bad"},{},{{1}},{1}); },3251);
    error([&] { snapshot->member("EOF",{}); },3420);
    linaccess::refreshDaoSnapshot(snapshot,{"id","amount"},{{"id","INTEGER"},{"amount","INTEGER"}},{{1,90},{2,210}},{1,2});
    assert(snapshot->item("amount").asNumber()==90);
    rows->member("Requery",{}); assert(rows->item("amount").asNumber()==90);
    error([&] { rows->assign("Bookmark",bookmark); },3159);
    workspace->member("BeginTrans",{}); database->member("Execute",{VbaValue::string("INSERT INTO balances VALUES(3,300)")});
    workspace->member("BeginTrans",{}); database->member("Execute",{VbaValue::string("UPDATE balances SET amount=8 WHERE id=1")});
    error([&] { workspace->member("Rollback",{}); },3251); assert(amount(db)==8 && amount(reader)==90);
    workspace->member("CommitTrans",{}); workspace->member("Rollback",{});
    QSqlQuery count(db); assert(count.exec("SELECT COUNT(*) FROM balances") && count.next() && count.value(0).toInt()==2); count.finish();
    assert(amount(db)==90);
    for(int depth=0;depth<5;++depth) workspace->member("BeginTrans",{});
    error([&] { workspace->member("BeginTrans",{}); },3003);
    for(int depth=0;depth<4;++depth) workspace->member("CommitTrans",{});
    workspace->member("Rollback",{});
    rows->member("Requery",{}); auto clone=rows->member("Clone",{}).object;
    error([&] { workspace->member("BeginTrans",{}); },3251); clone->member("Close",{});
    workspace->member("BeginTrans",{}); error([&] { rows->member("Clone",{}); },3251); workspace->member("Rollback",{});
    Host host(db);
    const auto result=linaccess::executeVbaProcedure(R"VBA(Sub Restore(ByVal session As DAO.Workspace)
session.BeginTrans
CurrentDb.Execute "UPDATE balances SET amount=999 WHERE id=1",dbFailOnError
session.Rollback
End Sub
Sub Transfer()
Dim eng As DAO.DBEngine
Dim spaces As DAO.Workspaces
Dim session As DAO.Workspace
Set eng=DBEngine
Set spaces=eng.Workspaces
Set session=spaces(0)
session.BeginTrans
CurrentDb.Execute "UPDATE balances SET amount=amount-10 WHERE id=1",dbFailOnError
CurrentDb.Execute "UPDATE balances SET amount=amount+10 WHERE id=2",dbFailOnError
session.CommitTrans
Call Restore(DBEngine(0))
End Sub)VBA","Transfer",host);
    if (result.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Workspace VBA status="<<static_cast<int>(result.status)<<", error="<<result.errorNumber<<", line="<<result.line<<"\n";
    assert(result.status==linaccess::VbaExecutionStatus::Completed && amount(reader)==80 && amount(reader,2)==220);
    engine->member("BeginTrans",{}); database->member("Execute",{VbaValue::string("UPDATE balances SET amount=5 WHERE id=1")});
    db.close(); assert(amount(reader)==80);
    error([&] { workspace->member("Name",{}); },3420); error([&] { database->member("Name",{}); },3420); error([&] { spaces->member("Count",{}); },3420);
    assert(db.open()); auto reopened=linaccess::makeDaoEngine(db); assert(reopened!=engine);
    reopened->member("BeginTrans",{}); linaccess::makeDaoDatabase(db)->member("Execute",{VbaValue::string("UPDATE balances SET amount=70 WHERE id=1")});
    reopened->member("CommitTrans",{}); assert(amount(reader)==70);
    reader.close(); db.close();
}
