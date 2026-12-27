#include "access_query.hpp"
#include "dao_database.hpp"
#include "vba_runtime.hpp"
#include <QCoreApplication>
#include <QSqlQuery>
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>
#include <iostream>

int main(int argc,char** argv) {
    QCoreApplication application(argc,argv); using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE"); db.setDatabaseName(":memory:"); assert(db.open()); QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE target(id INTEGER PRIMARY KEY,stock REAL,note TEXT,flag INTEGER,bytes BLOB)"));
    assert(sql.exec("CREATE TABLE source(id INTEGER,delta REAL,note TEXT,flag INTEGER,bytes BLOB)"));
    assert(sql.exec("INSERT INTO target VALUES(1,10,'old',0,NULL),(2,20,'old',-1,NULL),(3,30,'untouched',0,NULL)"));
    assert(sql.exec("INSERT INTO source VALUES(1,2,NULL,-1,x'00ff'),(2,5,'new',0,x'7f80')"));
    auto database=makeDaoDatabase(db);
    const auto execute=[&](const char* text) { return database->member("Execute",{VbaValue::string(text),VbaValue::numeric(128)}); };
    execute("UPDATE target AS d INNER JOIN source AS s ON d.id=s.id SET d.stock=d.stock+s.delta,d.note=s.note,d.flag=s.flag,d.bytes=s.bytes WHERE d.id<=2");
    assert(database->member("RecordsAffected",{}).asNumber()==2);
    assert(sql.exec("SELECT stock,note,flag,bytes FROM target ORDER BY id") && sql.next());
    assert(sql.value(0).toDouble()==12 && sql.value(1).isNull() && sql.value(2).toInt()==-1 && sql.value(3).toByteArray()==QByteArray::fromHex("00ff"));
    assert(sql.next() && sql.value(0).toDouble()==25 && sql.value(1).toString()=="new" && sql.value(2).toInt()==0 && sql.value(3).toByteArray()==QByteArray::fromHex("7f80"));
    assert(sql.next() && sql.value(0).toDouble()==30 && sql.value(1).toString()=="untouched"); sql.finish();
    auto definition=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("PARAMETERS [step] Long; UPDATE target AS d INNER JOIN source AS s ON d.id=s.id SET d.stock=d.stock+[step] WHERE s.id=1")}).object;
    definition->member("Parameters",{VbaValue::string("step")}).object->assign("Value",VbaValue::numeric(3)); definition->member("Execute",{});
    assert(definition->member("RecordsAffected",{}).asNumber()==1);
    assert(sql.exec("SAVEPOINT identical_source"));
    assert(sql.exec("INSERT INTO source SELECT * FROM source WHERE id=2"));
    execute("UPDATE target AS d INNER JOIN source AS s ON d.id=s.id SET d.stock=d.stock+s.delta,d.note=s.note,d.bytes=s.bytes");
    assert(database->member("RecordsAffected",{}).asNumber()==2);
    assert(sql.exec("SELECT stock,note,bytes FROM target WHERE id=2") && sql.next() && sql.value(0).toDouble()==30 && sql.value(1).toString()=="new" && sql.value(2).toByteArray()==QByteArray::fromHex("7f80")); sql.finish();
    assert(sql.exec("ROLLBACK TO identical_source") && sql.exec("RELEASE identical_source"));
    assert(sql.exec("INSERT INTO source VALUES(2,7,'ambiguous',0,NULL)"));
    int error=0; try { execute("UPDATE target AS d INNER JOIN source AS s ON d.id=s.id SET d.stock=d.stock+s.delta"); }
    catch (const VbaRuntimeError& failure) { error=failure.number; assert(std::string(failure.what())=="Joined UPDATE has conflicting source values for one target"); } assert(error==3251);
    assert(sql.exec("SELECT stock FROM target ORDER BY id") && sql.next() && sql.value(0).toDouble()==15);
    assert(sql.next() && sql.value(0).toDouble()==25 && sql.next() && sql.value(0).toDouble()==30); sql.finish();
    execute("UPDATE target AS d INNER JOIN target AS s ON d.id=s.id+1 SET d.stock=s.stock");
    assert(database->member("RecordsAffected",{}).asNumber()==2);
    assert(sql.exec("SELECT stock FROM target ORDER BY id") && sql.next() && sql.value(0).toDouble()==15);
    assert(sql.next() && sql.value(0).toDouble()==15 && sql.next() && sql.value(0).toDouble()==25); sql.finish();
    execute("UPDATE source AS s INNER JOIN target AS t ON s.id=t.id SET t.note='comma, WHERE; JOIN' WHERE s.id=1");
    assert(database->member("RecordsAffected",{}).asNumber()==1);
    assert(sql.exec("SELECT note FROM target WHERE id=1") && sql.next() && sql.value(0).toString()=="comma, WHERE; JOIN"); sql.finish();
    assert(sql.exec("CREATE TABLE shadow(rowid TEXT,id INTEGER PRIMARY KEY,value INTEGER)"));
    assert(sql.exec("INSERT INTO shadow VALUES('text identity',1,0)"));
    execute("UPDATE shadow AS d INNER JOIN source AS s ON d.id=s.id SET d.value=42 WHERE s.id=1");
    assert(sql.exec("SELECT rowid,value FROM shadow") && sql.next() && sql.value(0).toString()=="text identity" && sql.value(1).toInt()==42); sql.finish();
    assert(sql.exec("CREATE VIEW readonly_target AS SELECT * FROM target"));
    assert(sql.exec("CREATE TABLE no_rowid(id INTEGER PRIMARY KEY,value INTEGER) WITHOUT ROWID"));
    assert(sql.exec("INSERT INTO no_rowid VALUES(1,0)"));
    for (const auto* text:{
        "UPDATE target AS d LEFT JOIN source AS s ON d.id=s.id SET s.delta=1",
        "UPDATE target AS d RIGHT JOIN source AS s ON d.id=s.id SET d.stock=1",
        "UPDATE target AS d FULL OUTER JOIN source AS s ON d.id=s.id SET d.stock=1",
        "UPDATE target AS d INNER JOIN source AS s ON d.id=s.id SET d.stock=1,s.delta=2",
        "UPDATE readonly_target AS d INNER JOIN source AS s ON d.id=s.id SET d.stock=1",
        "UPDATE no_rowid AS d INNER JOIN source AS s ON d.id=s.id SET d.value=1"}) {
        error=0; try { execute(text); } catch (const VbaRuntimeError& failure) { error=failure.number; } assert(error==3251);
    }
    execute("UPDATE target AS d INNER JOIN source AS s ON d.id=s.id SET d.stock=1 WHERE s.id=999");
    assert(database->member("RecordsAffected",{}).asNumber()==0);
    assert(sql.exec("CREATE TABLE outer_left(id INTEGER PRIMARY KEY,value INTEGER)"));
    assert(sql.exec("CREATE TABLE outer_right(id INTEGER PRIMARY KEY,value INTEGER)"));
    assert(sql.exec("INSERT INTO outer_left VALUES(1,10),(2,20)"));
    assert(sql.exec("INSERT INTO outer_right VALUES(1,100),(3,300)"));
    execute("UPDATE outer_left AS l LEFT OUTER JOIN outer_right AS r ON l.id=r.id SET l.value=r.value");
    assert(database->member("RecordsAffected",{}).asNumber()==2);
    assert(sql.exec("SELECT value FROM outer_left ORDER BY id") && sql.next() && sql.value(0).toInt()==100 && sql.next() && sql.value(0).isNull()); sql.finish();
    execute("UPDATE outer_left AS l LEFT JOIN outer_right AS r ON l.id=r.id SET l.value=7 WHERE r.id Is Null");
    assert(database->member("RecordsAffected",{}).asNumber()==1);
    assert(sql.exec("SELECT value FROM outer_left WHERE id=2") && sql.next() && sql.value(0).toInt()==7); sql.finish();
    execute("UPDATE outer_left AS l RIGHT OUTER JOIN outer_right AS r ON l.id=r.id SET r.value=l.value");
    assert(database->member("RecordsAffected",{}).asNumber()==2);
    assert(sql.exec("SELECT value FROM outer_right ORDER BY id") && sql.next() && sql.value(0).toInt()==100 && sql.next() && sql.value(0).isNull()); sql.finish();
    execute("UPDATE outer_left AS l RIGHT JOIN outer_right AS r ON l.id=r.id SET r.value=9 WHERE l.id Is Null");
    assert(database->member("RecordsAffected",{}).asNumber()==1);
    assert(sql.exec("SELECT value FROM outer_right WHERE id=3") && sql.next() && sql.value(0).toInt()==9); sql.finish();
    // A qualified IS NOT NULL test on the nullable side excludes unmatched
    // rows. Never synthesize a writable row or pick a conflicting source.
    execute("UPDATE outer_left AS l RIGHT JOIN outer_right AS r ON l.id=r.id SET l.value=r.id WHERE ((([l].[value]) Is Not Null));");
    assert(database->member("RecordsAffected",{}).asNumber()==1);
    assert(sql.exec("SELECT id,value FROM outer_left ORDER BY id") && sql.next() && sql.value(1).toInt()==1);
    assert(sql.next() && sql.value(0).toInt()==2 && sql.value(1).toInt()==7 && !sql.next()); sql.finish();
    execute("UPDATE outer_left AS l LEFT JOIN outer_right AS r ON l.id=r.id SET r.value=66 WHERE r.id IS NOT NULL");
    assert(database->member("RecordsAffected",{}).asNumber()==1);
    assert(sql.exec("SELECT id,value FROM outer_right ORDER BY id") && sql.next() && sql.value(1).toInt()==66);
    assert(sql.next() && sql.value(0).toInt()==3 && sql.value(1).toInt()==9 && !sql.next()); sql.finish();
    // The presence proof may be a required conjunct, including within
    // parentheses. Other criteria retain their real SQL/parameter semantics.
    assert(sql.exec("SAVEPOINT conjunctive_outer"));
    execute("UPDATE outer_left AS l RIGHT JOIN outer_right AS r ON l.id=r.id SET l.value=41 WHERE r.id IS NOT NULL AND (((l.id) IS NOT NULL) AND (r.value=66 OR r.id=3))");
    assert(database->member("RecordsAffected",{}).asNumber()==1);
    assert(sql.exec("SELECT id,value FROM outer_left ORDER BY id") && sql.next() && sql.value(1).toInt()==41);
    assert(sql.next() && sql.value(0).toInt()==2 && sql.value(1).toInt()==7 && !sql.next());sql.finish();
    auto filtered=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string(
        "PARAMETERS [minimum] Long; UPDATE outer_left AS l LEFT JOIN outer_right AS r ON l.id=r.id SET r.value=l.value WHERE ((l.value >= [minimum]) AND (r.id IS NOT NULL));")}).object;
    filtered->member("Parameters",{VbaValue::string("minimum")}).object->assign("Value",VbaValue::numeric(40));
    filtered->member("Execute",{});assert(filtered->member("RecordsAffected",{}).asNumber()==1);
    assert(sql.exec("SELECT id,value FROM outer_right ORDER BY id") && sql.next() && sql.value(1).toInt()==41);
    assert(sql.next() && sql.value(0).toInt()==3 && sql.value(1).toInt()==9 && !sql.next());sql.finish();
    execute("UPDATE outer_left AS l LEFT JOIN outer_right AS r ON l.id=r.id SET r.value=99 WHERE r.id IS NOT NULL AND l.value>99");
    assert(database->member("RecordsAffected",{}).asNumber()==0);
    assert(sql.exec("ROLLBACK TO conjunctive_outer") && sql.exec("RELEASE conjunctive_outer"));
    // The existence proof is not an authorization to write a different
    // TEMP relation sharing the target's name.
    assert(sql.exec("CREATE TEMP TABLE outer_left(id INTEGER PRIMARY KEY,value INTEGER)"));
    assert(sql.exec("INSERT INTO temp.outer_left VALUES(1,111)"));
    error=0;try { execute("UPDATE outer_left AS l RIGHT JOIN outer_right AS r ON l.id=r.id SET l.value=3 WHERE l.id IS NOT NULL AND r.id=1"); }
    catch(const VbaRuntimeError& failure) {error=failure.number;}assert(error==3251);
    assert(sql.exec("SELECT value FROM temp.outer_left") && sql.next() && sql.value(0).toInt()==111);sql.finish();
    assert(sql.exec("SELECT value FROM main.outer_left WHERE id=1") && sql.next() && sql.value(0).toInt()==1);sql.finish();
    assert(sql.exec("DROP TABLE temp.outer_left"));
    assert(sql.exec("CREATE TEMP VIEW outer_left AS SELECT * FROM main.outer_left"));
    error=0;try { execute("UPDATE outer_left AS l RIGHT JOIN outer_right AS r ON l.id=r.id SET l.value=3 WHERE l.id IS NOT NULL AND r.id=1"); }
    catch(const VbaRuntimeError& failure) {error=failure.number;}assert(error==3251);
    assert(sql.exec("DROP VIEW temp.outer_left"));
    for(const auto* unsafe:{
        "UPDATE outer_left AS l RIGHT JOIN outer_right AS r ON l.id=r.id SET l.value=3 WHERE r.id IS NOT NULL",
        "UPDATE outer_left AS l RIGHT JOIN outer_right AS r ON l.id=r.id SET l.value=3 WHERE (l.id IS NOT NULL OR r.id=3) AND r.id IS NOT NULL",
        "UPDATE outer_left AS l RIGHT JOIN outer_right AS r ON l.id=r.id SET l.value=3 WHERE NOT (l.id IS NOT NULL AND r.id=1)",
        "UPDATE outer_left AS l RIGHT JOIN outer_right AS r ON l.id=r.id SET l.value=3 WHERE NOT (l.id IS NOT NULL) AND r.id=1",
        "UPDATE outer_left AS l RIGHT JOIN outer_right AS r ON l.id=r.id SET l.value=3 WHERE (r.id=1 AND l.id IS NOT NULL) OR r.id=3",
        "UPDATE outer_left AS l RIGHT JOIN outer_right AS r ON l.id=r.id SET l.value=3 WHERE r.id BETWEEN 1 AND l.id IS NOT NULL",
        "UPDATE outer_left AS l RIGHT JOIN outer_right AS r ON l.id=r.id SET l.value=3 WHERE l.id IS NULL",
        "UPDATE outer_left AS l RIGHT JOIN outer_right AS r ON l.id=r.id SET l.value=3 WHERE l.id IS NOT NULL OR r.id=3",
        "UPDATE outer_left AS l RIGHT JOIN outer_right AS r ON l.id=r.id SET l.value=3 WHERE (l.id IS NOT NULL) OR (r.id IS NOT NULL)",
        "UPDATE outer_left AS l RIGHT JOIN outer_right AS r ON l.id=r.id SET l.value=3 WHERE Nz(l.id,1) IS NOT NULL"}) {
        error=0;try { execute(unsafe); } catch(const VbaRuntimeError& failure) { error=failure.number; } assert(error==3251);
    }
    error=0;try { execute("UPDATE absent_target AS l RIGHT JOIN outer_right AS r ON l.id=r.id SET l.value=r.id WHERE l.id IS NOT NULL"); }
    catch(const VbaRuntimeError& failure) { error=failure.number; } assert(error==3078);
    assert(!db.tables().contains("absent_target"));
    assert(sql.exec("CREATE TABLE outer_duplicates(id INTEGER,value INTEGER)"));
    assert(sql.exec("INSERT INTO outer_duplicates VALUES(1,21),(2,51),(2,52),(3,66)"));
    error=0;try { execute("UPDATE outer_left AS l RIGHT JOIN outer_duplicates AS s ON l.id=s.id SET l.value=s.value WHERE l.id IS NOT NULL"); }
    catch(const VbaRuntimeError& failure) { error=failure.number; } assert(error==3251);
    assert(sql.exec("SELECT value FROM outer_left ORDER BY id") && sql.next() && sql.value(0).toInt()==1);
    assert(sql.next() && sql.value(0).toInt()==7 && !sql.next()); sql.finish();
    assert(sql.exec("CREATE TABLE outer_required(id INTEGER PRIMARY KEY,value INTEGER NOT NULL)"));
    assert(sql.exec("INSERT INTO outer_required VALUES(1,11),(2,22)"));
    error=0; try { execute("UPDATE outer_required AS d LEFT JOIN outer_right AS s ON d.id=s.id SET d.value=s.value"); }
    catch(const VbaRuntimeError& failure) { error=failure.number; } assert(error==3314);
    assert(sql.exec("SELECT value FROM outer_required ORDER BY id") && sql.next() && sql.value(0).toInt()==11 && sql.next() && sql.value(0).toInt()==22); sql.finish();
    error=0; try { execute("UPDATE target AS d LEFT JOIN source AS s ON d.id=s.id SET d.stock=s.delta"); }
    catch(const VbaRuntimeError& failure) { error=failure.number; } assert(error==3251);
    assert(sql.exec("SELECT stock FROM target ORDER BY id") && sql.next() && sql.value(0).toDouble()==15 && sql.next() && sql.value(0).toDouble()==15 && sql.next() && sql.value(0).toDouble()==25); sql.finish();
    assert(sql.exec("CREATE TABLE color_target(id INTEGER PRIMARY KEY,packed INTEGER)"));
    assert(sql.exec("CREATE TABLE color_source(id INTEGER,r REAL,g REAL,b REAL)"));
    assert(sql.exec("INSERT INTO color_target VALUES(1,99),(2,99)"));
    assert(sql.exec("INSERT INTO color_source VALUES(1,255,0,0),(2,0,0,255)"));
    execute("UPDATE color_target AS d INNER JOIN color_source AS s ON d.id=s.id SET d.packed=RGB(s.r,s.g,s.b)");
    assert(database->member("RecordsAffected",{}).asNumber()==2);
    assert(sql.exec("SELECT packed FROM color_target ORDER BY id") && sql.next() && sql.value(0).toInt()==255 && sql.next() && sql.value(0).toInt()==16711680); sql.finish();
    assert(sql.exec("UPDATE color_target SET packed=99")); assert(sql.exec("UPDATE color_source SET r=NULL WHERE id=2"));
    error=0; try { execute("UPDATE color_target AS d INNER JOIN color_source AS s ON d.id=s.id SET d.packed=RGB(s.r,s.g,s.b)"); }
    catch(const VbaRuntimeError& failure) { error=failure.number; } assert(error==94);
    assert(sql.exec("SELECT MIN(packed),MAX(packed) FROM color_target") && sql.next() && sql.value(0).toInt()==99 && sql.value(1).toInt()==99); sql.finish();
    assert(sql.exec("UPDATE color_source SET r=0 WHERE id=2"));
    const auto colorView=compileAccessQuery("SELECT id,RGB(r,g,b) AS shade FROM color_source");
    assert(sql.exec("CREATE VIEW color_view AS "+colorView.sql));
    execute("UPDATE color_target AS d INNER JOIN color_view AS s ON d.id=s.id SET d.packed=s.shade");
    assert(sql.exec("SELECT packed FROM color_target ORDER BY id") && sql.next() && sql.value(0).toInt()==255 && sql.next() && sql.value(0).toInt()==16711680); sql.finish();
    assert(sql.exec("UPDATE color_target SET packed=99")); assert(sql.exec("INSERT INTO color_source VALUES(1,0,255,0)"));
    error=0; try { execute("UPDATE color_target AS d INNER JOIN color_view AS s ON d.id=s.id SET d.packed=s.shade"); }
    catch(const VbaRuntimeError& failure) { error=failure.number; } assert(error==3251);
    assert(sql.exec("SELECT MIN(packed),MAX(packed) FROM color_target") && sql.next() && sql.value(0).toInt()==99 && sql.value(1).toInt()==99); sql.finish();
    assert(sql.exec("DELETE FROM color_source WHERE g=255"));
    assert(sql.exec("ALTER TABLE color_source ADD COLUMN palette_index INTEGER"));
    assert(sql.exec("UPDATE color_source SET palette_index=CASE id WHEN 1 THEN 12 ELSE 9 END"));
    const auto legacyView=compileAccessQuery("SELECT id,QBColor(palette_index) AS shade FROM color_source");
    assert(sql.exec("CREATE VIEW legacy_color_view AS "+legacyView.sql));
    execute("UPDATE color_target AS d INNER JOIN legacy_color_view AS s ON d.id=s.id SET d.packed=s.shade");
    assert(sql.exec("SELECT packed FROM color_target ORDER BY id") && sql.next() && sql.value(0).toInt()==255 && sql.next() && sql.value(0).toInt()==0xff0000); sql.finish();
    assert(sql.exec("UPDATE color_target SET packed=99")); assert(sql.exec("UPDATE color_source SET palette_index=16 WHERE id=2"));
    error=0; try { execute("UPDATE color_target AS d INNER JOIN legacy_color_view AS s ON d.id=s.id SET d.packed=s.shade"); }
    catch(const VbaRuntimeError& failure) { error=failure.number; } assert(error==5);
    assert(sql.exec("SELECT MIN(packed),MAX(packed) FROM color_target") && sql.next() && sql.value(0).toInt()==99 && sql.value(1).toInt()==99); sql.finish();
    // Imported Long and DateTime fields can be copied/joined without ever
    // reading an unrelated Currency column on either table.
    assert(sql.exec("CREATE TABLE day_target(stamp TEXT,seq INTEGER,amount CURRENCY_TICKS)"));
    assert(sql.exec("CREATE TABLE day_source(stamp TEXT,seq INTEGER,amount CURRENCY_TICKS,derived INTEGER GENERATED ALWAYS AS (amount+0))"));
    assert(sql.exec("CREATE TABLE _la_table_schema(table_name TEXT PRIMARY KEY,definition TEXT)"));
    assert(sql.exec(R"sql(INSERT INTO _la_table_schema SELECT name,
        '[{"name":"stamp","source_type":"DATETIME"},{"name":"seq","source_type":"INT"},{"name":"amount","source_type":"CURRENCY"}]'
        FROM sqlite_schema WHERE name IN ('day_target','day_source'))sql"));
    assert(sql.exec("INSERT INTO day_target VALUES('2026-01-01 00:00:00',11,9007199254740993),('2026-01-02 00:00:00',12,-1)"));
    assert(sql.exec("INSERT INTO day_source(stamp,seq,amount) VALUES('2026-01-01 00:00:00',22,-9007199254740993)"));
    execute("UPDATE day_target INNER JOIN day_source ON day_target.stamp=day_source.stamp SET day_target.seq=[day_source].[seq];");
    assert(database->member("RecordsAffected",{}).asNumber()==1);
    assert(sql.exec("CREATE VIEW hidden_money AS SELECT stamp,amount+0 AS seq FROM day_source"));
    for(const auto* text:{
        "UPDATE day_target AS d INNER JOIN day_source AS s ON d.stamp=s.stamp SET d.amount=s.seq",
        "UPDATE day_target AS d INNER JOIN day_source AS s ON d.stamp=s.stamp SET d.seq=s.amount",
        "UPDATE day_target AS d INNER JOIN day_source AS s ON d.amount=s.amount SET d.seq=s.seq",
        "UPDATE day_target AS d INNER JOIN day_source AS s ON d.stamp=s.stamp SET d.seq=s.seq WHERE s.amount<0",
        "UPDATE day_target AS d INNER JOIN day_source AS s ON d.stamp=s.stamp SET d.seq=s.stamp",
        "UPDATE day_target AS d INNER JOIN day_source AS s ON d.stamp=s.stamp SET d.seq=s.derived",
        "UPDATE day_target AS d INNER JOIN hidden_money AS s ON d.stamp=s.stamp SET d.seq=s.seq",
        "UPDATE day_target AS d INNER JOIN day_source AS s ON d.stamp=s.stamp SET d.amount=s.amount+0"}) {
        error=0;try { execute(text); } catch(const VbaRuntimeError& failure) { error=failure.number; } assert(error==3251);
    }
    execute("UPDATE day_target AS d RIGHT JOIN day_source AS s ON d.stamp=s.stamp SET d.seq=s.seq WHERE ((d.seq) Is Not Null)");
    assert(database->member("RecordsAffected",{}).asNumber()==1);
    for(const auto* unsafe:{
        "UPDATE day_target AS d RIGHT JOIN day_source AS s ON d.stamp=s.stamp SET d.seq=s.seq WHERE d.seq IS NOT NULL AND s.amount<0",
        "UPDATE day_target AS d RIGHT JOIN day_source AS s ON d.stamp=s.stamp SET d.seq=s.seq WHERE d.amount IS NOT NULL",
        "UPDATE day_target AS d RIGHT JOIN day_source AS s ON d.stamp=s.stamp SET d.seq=s.amount WHERE d.seq IS NOT NULL",
        "UPDATE day_target AS d RIGHT JOIN day_source AS s ON d.stamp=s.stamp SET d.amount=s.seq WHERE d.seq IS NOT NULL"}) {
        error=0;try { execute(unsafe); } catch(const VbaRuntimeError& failure) { error=failure.number; } assert(error==3251);
    }
    // Same physical Currency tick storage now copies exact signed 64-bit
    // values, never going through double. The older non-money lane stays
    // checked, and a bad source value rolls the whole action back.
    assert(sql.exec("SAVEPOINT exact_joined_currency"));
    assert(sql.exec("INSERT INTO day_source(stamp,seq,amount) VALUES('2026-01-02 00:00:00',33,9223372036854775807)"));
    execute("UPDATE day_target AS d INNER JOIN day_source AS s ON d.stamp=s.stamp SET d.seq=s.seq,d.amount=s.amount");
    assert(database->member("RecordsAffected",{}).asNumber()==2);
    assert(sql.exec("SELECT seq,amount,typeof(amount) FROM day_target ORDER BY stamp") && sql.next());
    assert(sql.value(0).toInt()==22 && sql.value(1).toLongLong()==-9007199254740993LL && sql.value(2).toString()=="integer");
    assert(sql.next() && sql.value(0).toInt()==33 && sql.value(1).toLongLong()==9223372036854775807LL && sql.value(2).toString()=="integer");sql.finish();
    assert(sql.exec("UPDATE day_source SET amount=CASE seq WHEN 22 THEN -9223372036854775808 ELSE NULL END"));
    execute("UPDATE day_target AS d RIGHT JOIN day_source AS s ON d.stamp=s.stamp SET d.amount=s.amount WHERE d.seq IS NOT NULL");
    assert(sql.exec("SELECT amount,typeof(amount) FROM day_target ORDER BY stamp") && sql.next());
    assert(sql.value(0).toLongLong()==(-9223372036854775807LL-1) && sql.value(1).toString()=="integer");assert(sql.next() && sql.value(0).isNull());sql.finish();
    assert(sql.exec("UPDATE day_source SET amount=CASE seq WHEN 22 THEN 10001 ELSE 1.5 END"));
    error=0;try {execute("UPDATE day_target AS d INNER JOIN day_source AS s ON d.stamp=s.stamp SET d.amount=s.amount");}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==13);
    assert(sql.exec("SELECT amount FROM day_target ORDER BY stamp") && sql.next() && sql.value(0).toLongLong()==(-9223372036854775807LL-1) && sql.next() && sql.value(0).isNull());sql.finish();
    assert(sql.exec("UPDATE day_source SET amount=10001"));assert(sql.exec("INSERT INTO day_source(stamp,seq,amount) VALUES('2026-01-02 00:00:00',33,10002)"));
    error=0;try {execute("UPDATE day_target AS d INNER JOIN day_source AS s ON d.stamp=s.stamp SET d.amount=s.amount");}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);
    assert(sql.exec("SELECT amount FROM day_target ORDER BY stamp") && sql.next() && sql.value(0).toLongLong()==(-9223372036854775807LL-1) && sql.next() && sql.value(0).isNull());sql.finish();
    assert(sql.exec("ROLLBACK TO exact_joined_currency") && sql.exec("RELEASE exact_joined_currency"));
    // Checked Currency actions can now select on direct ordinary fields,
    // with an independent mandatory presence proof on the nullable side.
    assert(sql.exec("SAVEPOINT exact_joined_filter"));
    assert(sql.exec("INSERT INTO day_source(stamp,seq,amount) VALUES('2026-01-02 00:00:00',33,9223372036854775807),('2026-01-03 00:00:00',44,12345)"));
    execute("UPDATE day_target AS d INNER JOIN day_source AS s ON d.stamp=s.stamp SET d.amount=s.amount WHERE s.seq>=22 AND s.seq<33");
    assert(database->member("RecordsAffected",{}).asNumber()==1);
    assert(sql.exec("SELECT amount FROM day_target ORDER BY stamp") && sql.next() && sql.value(0).toLongLong()==-9007199254740993LL && sql.next() && sql.value(0).toLongLong()==-1);sql.finish();
    execute("UPDATE day_target AS d RIGHT JOIN day_source AS s ON d.stamp=s.stamp SET d.seq=s.seq,d.amount=s.amount WHERE (d.seq IS NOT NULL) AND (s.seq=33 OR s.seq=44)");
    assert(database->member("RecordsAffected",{}).asNumber()==1);
    assert(sql.exec("SELECT seq,amount FROM day_target ORDER BY stamp") && sql.next() && sql.value(0).toInt()==22 && sql.value(1).toLongLong()==-9007199254740993LL);
    assert(sql.next() && sql.value(0).toInt()==33 && sql.value(1).toLongLong()==9223372036854775807LL && !sql.next());sql.finish();
    for(const auto* unsafe:{
        "UPDATE day_target AS d RIGHT JOIN day_source AS s ON d.stamp=s.stamp SET d.amount=s.amount WHERE d.seq IS NOT NULL OR s.seq=44",
        "UPDATE day_target AS d RIGHT JOIN day_source AS s ON d.stamp=s.stamp SET d.amount=s.amount WHERE d.seq IS NOT NULL AND s.amount IS NOT NULL",
        "UPDATE day_target AS d INNER JOIN day_source AS s ON d.stamp=s.stamp SET d.amount=s.amount WHERE s.seq+0>1",
        "UPDATE day_target AS d INNER JOIN day_source AS s ON d.stamp=s.stamp SET d.amount=s.amount WHERE s.seq=d.amount",
        "UPDATE day_target AS d INNER JOIN day_source AS s ON d.stamp=s.stamp SET d.amount=s.amount WHERE s.seq=2147483648"}) {
        error=0;try {execute(unsafe);}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);
    }
    assert(sql.exec("DELETE FROM day_source WHERE seq=33"));
    execute("UPDATE day_target AS d LEFT JOIN day_source AS s ON d.stamp=s.stamp SET d.amount=s.amount WHERE d.seq>=22");
    assert(database->member("RecordsAffected",{}).asNumber()==2);
    assert(sql.exec("SELECT amount FROM day_target ORDER BY stamp") && sql.next() && sql.value(0).toLongLong()==-9007199254740993LL && sql.next() && sql.value(0).isNull());sql.finish();
    assert(sql.exec("ROLLBACK TO exact_joined_filter") && sql.exec("RELEASE exact_joined_filter"));
    assert(sql.exec("SAVEPOINT exact_joined_parameters"));
    assert(sql.exec("INSERT INTO day_source(stamp,seq,amount) VALUES('2026-01-02 00:00:00',33,9223372036854775807),('2026-01-03 00:00:00',44,12345)"));
    const auto parameterSql="PARAMETERS [minimum] Long, [cutoff] DateTime; UPDATE day_target AS d RIGHT JOIN day_source AS s ON d.stamp=s.stamp SET d.amount=s.amount WHERE d.seq IS NOT NULL AND (s.seq >= [minimum] AND s.stamp <= [cutoff])";
    auto parameterUpdate=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string(parameterSql)}).object;
    auto criteria=parameterUpdate->member("Parameters",{}).object;
    criteria->member("Item",{VbaValue::string("minimum")}).object->assign("Value",VbaValue::integer(23));
    criteria->member("Item",{VbaValue::string("cutoff")}).object->assign("Value",VbaValue::string("2026-01-03 00:00:00"));
    parameterUpdate->member("Execute",{});assert(parameterUpdate->member("RecordsAffected",{}).asNumber()==1);
    assert(sql.exec("SELECT amount FROM day_target ORDER BY stamp") && sql.next() && sql.value(0).toLongLong()==9007199254740993LL && sql.next() && sql.value(0).toLongLong()==9223372036854775807LL && !sql.next());sql.finish();
    criteria->member("Item",{VbaValue::string("minimum")}).object->assign("Value",VbaValue{});parameterUpdate->member("Execute",{});assert(parameterUpdate->member("RecordsAffected",{}).asNumber()==0);
    auto forged=compileAccessQuery(parameterSql);assert(forged.parameters.size()==2);forged.parameters[0].type="double";
    error=0;try {(void)accessActionSql(db,forged);}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);
    auto unsafeParameter=database->member("CreateQueryDef",{VbaValue::string(""),VbaValue::string("PARAMETERS p Currency; UPDATE day_target AS d INNER JOIN day_source AS s ON d.stamp=s.stamp SET d.amount=s.amount WHERE s.seq>=p")}).object;
    unsafeParameter->member("Parameters",{VbaValue::string("p")}).object->assign("Value",VbaValue::integer(1));error=0;try {unsafeParameter->member("Execute",{});}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);
    assert(sql.exec("SELECT amount FROM day_target ORDER BY stamp") && sql.next() && sql.value(0).toLongLong()==9007199254740993LL && sql.next() && sql.value(0).toLongLong()==9223372036854775807LL);sql.finish();
    assert(sql.exec("ROLLBACK TO exact_joined_parameters") && sql.exec("RELEASE exact_joined_parameters"));
    assert(sql.exec("CREATE TEMP TABLE day_source(stamp DATETIME,seq INTEGER4)"));
    error=0;try { execute("UPDATE day_target AS d INNER JOIN day_source AS s ON d.stamp=s.stamp SET d.seq=s.seq"); }
    catch(const VbaRuntimeError& failure) { error=failure.number; } assert(error==3251);
    assert(sql.exec("SELECT seq,amount FROM day_target ORDER BY stamp") && sql.next());
    assert(sql.value(0).toInt()==22 && sql.value(1).toLongLong()==9007199254740993LL);
    assert(sql.next() && sql.value(0).toInt()==12 && sql.value(1).toLongLong()==-1);sql.finish();
    std::cout<<"Joined UPDATE: native arithmetic, parameters, typed NULL/binary values, frozen self-join, preserved outer targets, Currency isolation, NULL/ambiguity/constraint rollback and writable-target boundaries passed\n";
}
