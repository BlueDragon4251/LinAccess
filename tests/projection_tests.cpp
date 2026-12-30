#include "access_query.hpp"
#include "dao_database.hpp"
#include "jet_sql_functions.hpp"
#include "sqlite_execution.hpp"
#include <QCoreApplication>
#include <QSqlQuery>
#include <QSet>
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>
#include <cmath>
int main(int argc,char** argv) {
    QCoreApplication app(argc,argv);
    auto db=QSqlDatabase::addDatabase("QSQLITE"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE [Physical table] (id INTEGER PRIMARY KEY, label TEXT)"));
    assert(query.exec("INSERT INTO [Physical table] VALUES (1,'one'),(2,'two'),(3,'three')"));query.finish();
    {
        const auto base=linaccess::compileAccessQuery("SELECT * FROM [Physical table]");
        const auto filter=linaccess::filterAccessQueryPlan(db,base,"id>1");
        const auto sorted=linaccess::sortAccessQueryPlan(db,filter,"[Physical table].[id] DESC","Physical table");
        const auto rows=linaccess::executeAccessQueryPlan(db,sorted,{});
        assert(rows.rows.size()==2&&rows.rows[0][0].toInt()==3&&rows.rows[1][0].toInt()==2);
        const auto refused=[](const auto& operation){int error=0;try{operation();}catch(const linaccess::VbaRuntimeError& e){error=e.number;}assert(error==3251);};
        refused([&]{(void)linaccess::sortAccessQueryPlan(db,base,"Other.id DESC","Physical table");});
        refused([&]{(void)linaccess::sortAccessQueryPlan(db,base,"[Physical table].id DESC");});
        const auto projection=linaccess::compileAccessQuery("SELECT id FROM [Physical table]");
        refused([&]{(void)linaccess::sortAccessQueryPlan(db,projection,"[Physical table].id DESC","Physical table");});
        assert(query.exec("CREATE TEMP VIEW [Physical table] AS SELECT 9 AS id,'shadow' AS label"));
        refused([&]{(void)linaccess::sortAccessQueryPlan(db,base,"[Physical table].id DESC","Physical table");});
        assert(query.exec("DROP VIEW temp.[Physical table]"));assert(query.exec("DROP TABLE [Physical table]"));query.finish();
    }
    assert(query.exec("CREATE TABLE a(id INTEGER,flag INTEGER)"));
    assert(query.exec("CREATE TABLE b(id INTEGER,flag INTEGER)"));
    assert(query.exec("CREATE TABLE c(id INTEGER)"));
    assert(query.exec("INSERT INTO a VALUES(1,10)"));
    assert(query.exec("INSERT INTO b VALUES(1,20)"));
    assert(query.exec("INSERT INTO c VALUES(1)"));
    {
        // Actual Access 11 QueryDef field metadata for the matching Kassa
        // login query qualifies all duplicate direct columns by source.
        assert(query.exec("CREATE TABLE rank_left(id INTEGER,join_key INTEGER,score INTEGER)"));
        assert(query.exec("CREATE TABLE rank_right(id INTEGER,join_key INTEGER,score INTEGER)"));
        assert(query.exec("INSERT INTO rank_left VALUES(10,1,7),(11,1,7),(12,2,8)"));
        assert(query.exec("INSERT INTO rank_right VALUES(20,1,9),(21,2,9)"));query.finish();
        const QString sql="SELECT TOP 1 rank_left.id,rank_right.id,rank_left.score,rank_right.score FROM rank_left INNER JOIN rank_right ON rank_left.join_key=rank_right.join_key ORDER BY rank_left.score,rank_right.score DESC";
        const auto plan=linaccess::compileAccessQuery(sql);const auto result=linaccess::executeAccessQueryPlan(db,plan,{});
        const QStringList expected{"rank_left.id","rank_right.id","rank_left.score","rank_right.score"};
        assert(result.columns==expected&&result.rows.size()==2);
        QSet<int> leftIds;for(const auto& row:result.rows){leftIds.insert(row[0].toInt());assert(row[1].toInt()==20&&row[2].toInt()==7&&row[3].toInt()==9);}assert((leftIds==QSet<int>{10,11}));
        auto database=linaccess::makeDaoDatabase(db);
        auto rows=database->member("OpenRecordset",{linaccess::VbaValue::string(sql.toStdString()),linaccess::VbaValue::numeric(4)}).object;
        const auto fields=rows->member("Fields",{}).object->enumerate();assert(fields.size()==4);
        for(int i=0;i<4;++i)assert(fields[i].object->member("Name",{}).asText()==expected[i].toStdString());
        assert(rows->member("Fields",{linaccess::VbaValue::string("rank_right.id")}).object->member("Value",{}).asNumber()==20);
        rows->member("Close",{});
        // A unique direct field still has its ordinary unqualified label;
        // equal explicit aliases and repeated same-owner fields are not
        // silently made into different source names.
        const auto unique=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT rank_left.id,rank_right.score FROM rank_left INNER JOIN rank_right ON rank_left.join_key=rank_right.join_key"),{});
        assert((unique.columns==QStringList{"id","score"}));
        const auto explicitDuplicates=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT rank_left.id AS same,rank_right.id AS same FROM rank_left INNER JOIN rank_right ON rank_left.join_key=rank_right.join_key"),{});
        assert((explicitDuplicates.columns==QStringList{"same","same"}));
        const auto repeated=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT rank_left.id,rank_left.id FROM rank_left"),{});
        assert((repeated.columns==QStringList{"id","id"}));
    }
    assert(query.exec("CREATE TABLE distinct_parent(k INTEGER)"));
    assert(query.exec("CREATE TABLE distinct_child(k INTEGER)"));
    assert(query.exec("INSERT INTO distinct_parent VALUES(1),(1),(2),(2)"));
    assert(query.exec("INSERT INTO distinct_child VALUES(1),(1)")); query.finish();
    const auto distinctAll=linaccess::compileAccessQuery("SELECT DISTINCTROW * FROM distinct_parent INNER JOIN distinct_child ON distinct_parent.k=distinct_child.k");
    const auto duplicates=linaccess::executeAccessQueryPlan(db,distinctAll,{});
    assert(duplicates.rows.size()==4 && duplicates.columns.size()==2);
    for (const auto& row : duplicates.rows) assert(row[0].toInt()==1 && row[1].toInt()==1);
    const auto outer=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT DISTINCTROW * FROM distinct_parent LEFT JOIN distinct_child ON distinct_parent.k=distinct_child.k WHERE distinct_parent.k=2"),{});
    assert(outer.rows.size()==2);
    for (const auto& row : outer.rows) assert(row[0].toInt()==2 && row[1].isNull());
    const auto derived=linaccess::compileAccessQuery("PARAMETERS [wanted] Value; SELECT DISTINCTROW * FROM [SELECT distinct_parent.k AS k FROM distinct_parent INNER JOIN distinct_child ON distinct_parent.k=distinct_child.k]. AS picked WHERE picked.k=[wanted]");
    assert(derived.parameters.size()==1);
    const auto picked=linaccess::executeAccessQueryPlan(db,derived,linaccess::bindAccessQueryParameters(derived,{{"wanted",1}}));
    assert(picked.rows.size()==4 && picked.columns.size()==1);
    const auto none=linaccess::executeAccessQueryPlan(db,derived,linaccess::bindAccessQueryParameters(derived,{{"wanted",2}}));
    assert(none.rows.empty());
    const auto nested=linaccess::compileAccessQuery("SELECT * FROM [SELECT * FROM [SELECT 'bracket ] and [ text' AS label]. AS inside_query]. AS outside_query");
    const auto nestedRows=linaccess::executeAccessQueryPlan(db,nested,{});
    assert(nestedRows.rows.size()==1 && nestedRows.rows.front().front().toString()=="bracket ] and [ text");
    const auto ordinary=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT 1 AS [SELECT ordinary identifier]"),{});
    assert(ordinary.columns.front()=="SELECT ordinary identifier");
    const auto parentRows=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT DISTINCTROW distinct_parent.k FROM distinct_parent INNER JOIN distinct_child ON distinct_parent.k=distinct_child.k"),{});
    // Two physically distinct parent rows with the same displayed k must
    // both survive, but the two matching children must not multiply them.
    assert(parentRows.columns==QStringList({"k"})&&parentRows.rows.size()==2&&parentRows.rows[0][0].toInt()==1&&parentRows.rows[1][0].toInt()==1);
    const auto childRows=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT DISTINCTROW c.k AS picked FROM distinct_parent AS p INNER JOIN distinct_child AS c ON p.k=c.k WHERE p.k=1 ORDER BY picked DESC"),{});assert(childRows.columns==QStringList({"picked"})&&childRows.rows.size()==2);
    const auto bracketedJoin=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT DISTINCTROW p.k FROM ((distinct_parent AS p INNER JOIN distinct_child AS c ON p.k=c.k)) WHERE c.k=1 ORDER BY p.k"),{});assert(bracketedJoin.rows.size()==2&&bracketedJoin.columns.size()==1);
    const auto wildcard=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT DISTINCTROW p.* FROM distinct_parent p JOIN distinct_child c ON p.k=c.k"),{});assert(wildcard.rows.size()==2&&wildcard.columns.size()==1);
    const auto both=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT DISTINCTROW p.k AS parentkey,c.k AS childkey FROM distinct_parent p JOIN distinct_child c ON p.k=c.k"),{});assert(both.rows.size()==4&&both.columns.size()==2);
    const auto selectedParent=linaccess::compileAccessQuery("PARAMETERS [wanted] Long; SELECT DISTINCTROW p.k FROM distinct_parent p JOIN distinct_child c ON p.k=c.k WHERE c.k=[wanted] ORDER BY p.k");assert(linaccess::executeAccessQueryPlan(db,selectedParent,linaccess::bindAccessQueryParameters(selectedParent,{{"wanted",1}})).rows.size()==2);assert(linaccess::executeAccessQueryPlan(db,selectedParent,linaccess::bindAccessQueryParameters(selectedParent,{{"wanted",2}})).rows.empty());
    for(const auto* unsafe:{"SELECT DISTINCTROW p.k FROM distinct_parent p LEFT JOIN distinct_child c ON p.k=c.k","SELECT DISTINCTROW p.k FROM distinct_parent p JOIN distinct_child c ON p.k=c.k ORDER BY c.k"}){bool refused=false;try{(void)linaccess::compileAccessQuery(unsafe);}catch(const linaccess::VbaRuntimeError& error){refused=error.number==3085;}assert(refused);}
    const auto ambiguous=linaccess::compileAccessQuery("SELECT DISTINCTROW k FROM distinct_parent INNER JOIN distinct_child ON distinct_parent.k=distinct_child.k");assert(ambiguous.deferredDistinctRow);bool ambiguousRejected=false;try{(void)linaccess::executeAccessQueryPlan(db,ambiguous,{});}catch(const linaccess::VbaRuntimeError& error){ambiguousRejected=error.number==3085;}assert(ambiguousRejected);
    assert(query.exec("CREATE TABLE unique_parent(k INTEGER,company TEXT,sortKey INTEGER)"));assert(query.exec("INSERT INTO unique_parent VALUES(1,'same',4),(1,'same',7),(2,'other',5)"));query.finish();
    const auto unqualified=linaccess::compileAccessQuery("SELECT DISTINCTROW company FROM unique_parent INNER JOIN distinct_child ON unique_parent.k=distinct_child.k ORDER BY company");assert(unqualified.deferredDistinctRow&&!query.prepare(unqualified.sql));query.finish();const auto uniqueRows=linaccess::executeAccessQueryPlan(db,unqualified,{});assert(uniqueRows.columns==QStringList({"company"})&&uniqueRows.rows.size()==2&&uniqueRows.rows[0][0].toString()=="same"&&uniqueRows.rows[1][0].toString()=="same");assert(linaccess::accessQueryColumns(db,unqualified)==QStringList({"company"}));
    const auto plainClause=linaccess::compileAccessQuery("SELECT DISTINCTROW p.company,p.sortKey FROM unique_parent p INNER JOIN distinct_child c ON p.k=c.k WHERE company='same' ORDER BY sortKey DESC");assert(plainClause.deferredDistinctRow);auto plainRows=linaccess::executeAccessQueryPlan(db,plainClause,{});assert(plainRows.rows.size()==2&&plainRows.rows[0][1].toInt()==7&&plainRows.rows[1][1].toInt()==4);
    const auto plainSort=linaccess::compileAccessQuery("SELECT DISTINCTROW company FROM unique_parent p JOIN distinct_child c ON p.k=c.k WHERE sortKey>4 ORDER BY sortKey DESC");auto sortedCompany=linaccess::executeAccessQueryPlan(db,plainSort,{});assert(sortedCompany.rows.size()==1&&sortedCompany.rows[0][0].toString()=="same");
    auto modified=unqualified;modified.sql="SELECT 1";bool guarded=false;try{(void)linaccess::executeAccessQueryPlan(db,modified,{});}catch(const linaccess::VbaRuntimeError& error){guarded=error.number==3251;}assert(guarded);
    assert(query.exec("CREATE TEMP TABLE unique_parent(k INTEGER,company TEXT,sortKey INTEGER)"));query.finish();bool shadowRejected=false;try{(void)linaccess::executeAccessQueryPlan(db,unqualified,{});}catch(const linaccess::VbaRuntimeError& error){shadowRejected=error.number==3085;}assert(shadowRejected);assert(query.exec("DROP TABLE temp.unique_parent"));query.finish();
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB)"));
    const auto artifact=[&](const char* name,const char* sql) {
        query.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('query',?,?)");
        query.addBindValue(name); query.addBindValue(QByteArray(sql)); assert(query.exec()); query.finish();
    };
    artifact("joined","SELECT b.id, b.flag FROM c RIGHT JOIN (a LEFT JOIN b ON a.id=b.id) ON c.id=a.id");
    artifact("consumer","SELECT joined.id, joined.flag FROM joined");
    assert(linaccess::installAccessQueryViews(db)==2);
    linaccess::AccessQueryModel model;
    model.execute(db,"SELECT consumer.id,consumer.flag FROM consumer");
    assert(model.rowCount()==1 && model.columnCount()==2);
    assert(model.headerData(0,Qt::Horizontal,Qt::DisplayRole).toString()=="id");
    assert(model.headerData(1,Qt::Horizontal,Qt::DisplayRole).toString()=="flag");
    assert(model.data(model.index(0,0)).toInt()==1 && model.data(model.index(0,1)).toInt()==20);
    model.execute(db,"SELECT b.id AS explicit_label,b.flag FROM b");
    assert(model.headerData(0,Qt::Horizontal,Qt::DisplayRole).toString()=="explicit_label");
    model.execute(db,"SELECT DISTINCT b.id,b.flag FROM b");
    assert(model.headerData(0,Qt::Horizontal,Qt::DisplayRole).toString()=="id");
    model.execute(db,"SELECT TOP 1 b.id,b.flag FROM b ORDER BY b.id");
    assert(model.columnCount()==2 && model.rowCount()==1 && model.data(model.index(0,1)).toInt()==20);
    assert(query.exec("INSERT INTO b VALUES(2,20),(3,20),(4,30)")); query.finish();
    artifact("best","SELECT TOP 2 b.id,b.flag FROM b ORDER BY b.flag");
    artifact("best_consumer","SELECT best.id,best.flag FROM best ORDER BY id");
    artifact("aaa_latest","SELECT TOP 1 id,flag FROM best ORDER BY id DESC");
    assert(linaccess::installAccessQueryViews(db)==5);
    assert(linaccess::installAccessQueryViews(db)==5);
    model.execute(db,"SELECT * FROM best_consumer");
    assert(model.rowCount()==3 && model.columnCount()==2);
    assert(model.data(model.index(0,0)).toInt()==1 && model.data(model.index(2,0)).toInt()==3);
    model.execute(db,"SELECT * FROM aaa_latest");
    assert(model.rowCount()==1 && model.columnCount()==2 && model.data(model.index(0,0)).toInt()==3);
    artifact("rank collision","SELECT TOP 1 id+100 AS __la_top_rank,flag FROM b ORDER BY id");
    assert(linaccess::installAccessQueryViews(db)==6);
    model.execute(db,"SELECT __la_top_rank FROM [rank collision]");
    assert(model.rowCount()==1 && model.columnCount()==1 && model.data(model.index(0,0)).toInt()==101);
    artifact("delayed","SELECT TOP 1 id FROM later ORDER BY id");
    assert(linaccess::installAccessQueryViews(db)==6);
    assert(query.exec("CREATE TABLE later(id INTEGER)")); assert(query.exec("INSERT INTO later VALUES(7)")); query.finish();
    assert(linaccess::installAccessQueryViews(db)==7);
    model.execute(db,"SELECT id FROM delayed"); assert(model.rowCount()==1 && model.data(model.index(0,0)).toInt()==7);
    int calls=0;
    linaccess::setJetSqlObjectResolver(db,[&](auto,auto,auto) { ++calls; return linaccess::VbaValue::numeric(2003); });
    artifact("no_evaluation","SELECT TOP 1 Forms!filter!year AS year FROM b ORDER BY id");
    assert(linaccess::installAccessQueryViews(db)==8 && calls==0);
    model.execute(db,"SELECT year FROM no_evaluation");
    assert(model.rowCount()==1 && model.data(model.index(0,0)).toInt()==2003 && calls>0);
    assert(query.exec("CREATE TABLE ordering(id INTEGER PRIMARY KEY,score INTEGER,enabled INTEGER)"));
    assert(query.exec("INSERT INTO ordering VALUES(1,NULL,0),(2,NULL,0),(3,7,1),(4,7,1),(5,9,0),(6,8,1)")); query.finish();
    model.execute(db,"SELECT TOP 1 id,score FROM ordering ORDER BY score");
    assert(model.rowCount()==2 && model.data(model.index(0,1)).isNull() && model.data(model.index(1,1)).isNull());
    model.execute(db,"SELECT TOP 1 id,score FROM ordering ORDER BY score DESC");
    assert(model.rowCount()==1 && model.data(model.index(0,0)).toInt()==5);
    model.execute(db,"SELECT TOP 1 id,score FROM ordering WHERE enabled=1 OR id=5 ORDER BY score");
    assert(model.rowCount()==2);
    model.execute(db,"PARAMETERS p Long; SELECT TOP 1 id,score AS ranked FROM ordering WHERE enabled=[p] ORDER BY ranked",{{"p",1}});
    assert(model.rowCount()==2 && model.columnCount()==2 && model.data(model.index(0,1)).toInt()==7);
    assert(query.exec("CREATE TABLE big(id INTEGER PRIMARY KEY,flag INTEGER)"));
    assert(query.exec("WITH RECURSIVE n(x) AS (SELECT 1 UNION ALL SELECT x+1 FROM n WHERE x<20000) INSERT INTO big SELECT x,0 FROM n"));
    assert(query.exec("CREATE VIEW big_view AS SELECT id,flag FROM big")); query.finish();
    {
        linaccess::SqliteExecutionBudget outer(db,10000,5000);
        model.execute(db,"SELECT TOP 1 id,flag FROM big_view WHERE (((flag)=0)) ORDER BY id");
        assert(model.rowCount()==1 && model.data(model.index(0,0)).toInt()==1);
    }
    calls=0;
    linaccess::setJetSqlObjectResolver(db,[&](auto,auto,auto) { return linaccess::VbaValue::numeric(++calls); });
    assert(query.exec("CREATE VIEW unstable AS SELECT id,linaccess_jet_object_value('forms','filter','year') AS token FROM b")); query.finish();
    model.execute(db,"SELECT TOP 1 id,token FROM unstable ORDER BY token");
    assert(model.rowCount()==1 && calls>0);
    assert(query.exec("CREATE TABLE left_side(k INTEGER,label TEXT)"));
    assert(query.exec("CREATE TABLE right_side(k INTEGER,name TEXT)"));
    assert(query.exec("INSERT INTO left_side VALUES(1,'a'),(1,'b'),(NULL,'left null')"));
    assert(query.exec("INSERT INTO right_side VALUES(1,'matched'),(2,'unmatched'),(NULL,'right null')")); query.finish();
    const auto joined=QString("SELECT left_side.label,right_side.name,IIf(left_side.k IS NULL,0,1) AS matched FROM left_side RIGHT JOIN right_side ON left_side.k=right_side.k ORDER BY right_side.k,left_side.label");
    const auto joinedPlan=linaccess::compileAccessQuery(joined);
    assert(!joinedPlan.rightJoinSql.isEmpty() && joinedPlan.rightJoinSources.size()==2);
    model.execute(db,joined); assert(model.rowCount()==4 && model.columnCount()==3);
    assert(query.exec("SELECT left_side.label,right_side.name,CASE WHEN left_side.k IS NULL THEN 0 ELSE 1 END FROM left_side RIGHT JOIN right_side ON left_side.k=right_side.k ORDER BY right_side.k,left_side.label"));
    int row=0;
    while (query.next()) {
        for (int column=0;column<3;++column) {
            const auto actual=model.data(model.index(row,column)),expected=query.value(column);
            assert(actual.isNull()==expected.isNull());
            if (!actual.isNull()) assert(actual.toString()==expected.toString());
        }
        ++row;
    }
    assert(row==4); query.finish();
    assert(linaccess::compileAccessQuery("SELECT * FROM left_side RIGHT JOIN right_side ON left_side.k=right_side.k").rightJoinSql.isEmpty());
    artifact("lineage_source","SELECT a.id AS original_key,a.flag AS amount FROM a");
    artifact("lineage_consumer","SELECT a.id,a.flag FROM lineage_source");
    artifact("pure_aliases","SELECT a.flag AS first_value,first_value+1 AS second_value,second_value & '!' AS text_value FROM lineage_source");
    artifact("repeated_origins","SELECT a.id AS one,a.id AS two FROM a");
    assert(linaccess::installAccessQueryViews(db)>0);
    model.execute(db,"SELECT * FROM lineage_consumer");
    assert(model.rowCount()==1 && model.data(model.index(0,0)).toInt()==1 && model.data(model.index(0,1)).toInt()==10);
    model.execute(db,"SELECT * FROM pure_aliases");
    assert(model.rowCount()==1 && model.data(model.index(0,1)).toInt()==11 && model.data(model.index(0,2)).toString()=="11!");
    model.execute(db,"SELECT a.flag FROM lineage_source AS saved INNER JOIN c ON a.id=c.id");
    assert(model.rowCount()==1 && model.data(model.index(0,0)).toInt()==10);
    bool ambiguousOrigin=false;
    try { model.execute(db,"SELECT a.id FROM repeated_origins"); }
    catch(const linaccess::VbaRuntimeError& error) { ambiguousOrigin=error.number==3146; }
    assert(ambiguousOrigin);
    bool missingField=false;
    try { model.execute(db,"SELECT repeated_origins.missing_field,a.id FROM repeated_origins"); }
    catch(const linaccess::VbaRuntimeError& error) { missingField=error.number==3061; }
    assert(missingField);
    calls=0;
    bool volatileAlias=false;
    try { model.execute(db,"SELECT Forms!Filter!Year AS x,x+1 FROM a"); }
    catch(const linaccess::VbaRuntimeError& error) { volatileAlias=error.number==3146; }
    assert(volatileAlias && calls==0);

    model.execute(db,"SELECT .5e+2 AS positive,-.25 AS negative,.5e-2 AS small,'literal .5e+2' AS text_value FROM a");
    assert(model.rowCount()==1 && model.data(model.index(0,0)).toDouble()==50
        && model.data(model.index(0,1)).toDouble()==-.25 && model.data(model.index(0,2)).toDouble()==.005
        && model.data(model.index(0,3)).toString()=="literal .5e+2");
    assert(query.exec("CREATE TABLE tax_totals(id INTEGER PRIMARY KEY,tax REAL,gross REAL)"));
    assert(query.exec("INSERT INTO tax_totals VALUES(1,20,120),(2,0,50),(3,NULL,40),(4,20,NULL)")); query.finish();
    model.execute(db,"SELECT IIf(tax=20,gross/1.2,0) AS net20,IIf(tax=0,gross,0) AS net0,IIf(tax=20,net20*.2,0) AS tax20,net20+net0+tax20 AS checked FROM tax_totals ORDER BY id");
    assert(model.rowCount()==4 && model.columnCount()==4);
    const double expected[][4]={{100,0,20,120},{0,50,0,50},{0,0,0,0}};
    for (int row=0;row<3;++row) for (int column=0;column<4;++column)
        assert(std::abs(model.data(model.index(row,column)).toDouble()-expected[row][column])<1e-10);
    assert(model.data(model.index(3,0)).isNull() && model.data(model.index(3,1)).toInt()==0
        && model.data(model.index(3,2)).isNull() && model.data(model.index(3,3)).isNull());
    model.execute(db,"SELECT IIf(id=1,100,200) AS gross,gross+1 AS original_column FROM tax_totals ORDER BY id");
    assert(model.data(model.index(0,0)).toInt()==100 && model.data(model.index(0,1)).toInt()==121);
    calls=0; bool nestedVolatile=false;
    try { model.execute(db,"SELECT IIf(True,Forms!Filter!Year,0) AS x,x+1 FROM tax_totals"); }
    catch(const linaccess::VbaRuntimeError& error) { nestedVolatile=error.number==3146; }
    assert(nestedVolatile && calls==0);

    // Integer percentage, ties at the boundary, count after WHERE, no hidden
    // output column, both direct and saved query (including alias collision).
    model.execute(db,"SELECT TOP 34 PERCENT id,score FROM ordering ORDER BY score");assert(model.rowCount()==4&&model.columnCount()==2);
    model.execute(db,"SELECT TOP 25 PERCENT id FROM ordering WHERE enabled=1 ORDER BY score DESC");assert(model.rowCount()==1&&model.data(model.index(0,0)).toInt()==6);
    model.execute(db,"SELECT TOP 100 PERCENT id FROM ordering ORDER BY id");assert(model.rowCount()==6);
    model.execute(db,"SELECT TOP 1 PERCENT id FROM ordering ORDER BY score");assert(model.rowCount()==2);
    model.execute(db,"SELECT TOP 50 PERCENT id FROM ordering");assert(model.rowCount()==3&&model.columnCount()==1);
    model.execute(db,"SELECT TOP 50 PERCENT id FROM ordering WHERE id<0");assert(model.rowCount()==0&&model.columnCount()==1);
    const auto pctPlan=linaccess::compileAccessQuery("PARAMETERS [floor] Long; SELECT TOP 50 PERCENT id,score FROM ordering WHERE id >= [floor] ORDER BY id");assert(pctPlan.topPercent==50&&pctPlan.parameters.size()==1);auto pct=linaccess::executeAccessQueryPlan(db,pctPlan,linaccess::bindAccessQueryParameters(pctPlan,{{"floor",3}}));assert(pct.rows.size()==2&&pct.rows[0][0].toInt()==3&&pct.rows[1][0].toInt()==4);
    artifact("percent collision","SELECT TOP 34 PERCENT id+100 AS __la_top_rank,score FROM ordering ORDER BY score");artifact("percent consumer","SELECT __la_top_rank,score FROM [percent collision] ORDER BY __la_top_rank");assert(linaccess::installAccessQueryViews(db)>0);model.execute(db,"SELECT * FROM [percent consumer]");assert(model.rowCount()==4&&model.columnCount()==2&&model.data(model.index(0,0)).toInt()==101&&model.data(model.index(3,0)).toInt()==104);
    model.execute(db,"SELECT TOP 50 PERCENT enabled,Count(*) AS n FROM ordering GROUP BY enabled ORDER BY n DESC");assert(model.rowCount()==2&&model.columnCount()==2&&model.data(model.index(0,1)).toInt()==3&&model.data(model.index(1,1)).toInt()==3);
    assert(query.exec("CREATE TABLE percent_money(id INTEGER PRIMARY KEY,amount CURRENCY_TICKS)"));assert(query.exec("INSERT INTO percent_money VALUES(1,9007199254740992),(2,9007199254740993),(3,9007199254740993),(4,-10)"));query.finish();
    const auto money=linaccess::compileAccessQuery("SELECT TOP 25 PERCENT amount FROM percent_money ORDER BY amount DESC");auto moneyRows=linaccess::executeAccessQueryPlan(db,money,{});assert(moneyRows.rows.size()==2&&moneyRows.columnTypes[0]=="CURRENCY_TICKS"&&moneyRows.rows[0][0].toLongLong()==9007199254740993LL&&moneyRows.rows[1][0].toLongLong()==9007199254740993LL);
    const auto bounded=linaccess::compileAccessQuery("SELECT TOP 34 PERCENT id,score FROM ordering ORDER BY score");const auto filtered=linaccess::filterAccessQueryPlan(db,bounded,"id>=4");auto boundedResult=linaccess::executeAccessQueryPlan(db,filtered,{});assert(boundedResult.columns==QStringList({"id","score"})&&boundedResult.rows.size()==1&&boundedResult.rows[0][0].toInt()==4);
    const auto sorted=linaccess::sortAccessQueryPlan(db,bounded,"id DESC");boundedResult=linaccess::executeAccessQueryPlan(db,sorted,{});assert(boundedResult.rows.size()==4&&boundedResult.rows.front()[0].toInt()==4&&boundedResult.rows.back()[0].toInt()==1);
    const auto collision=linaccess::compileAccessQuery("SELECT TOP 34 PERCENT id+100 AS __la_top_rank,score FROM ordering ORDER BY score");auto collisionResult=linaccess::executeAccessQueryPlan(db,linaccess::filterAccessQueryPlan(db,collision,"__la_top_rank>=104"),{});assert(collisionResult.columns==QStringList({"__la_top_rank","score"})&&collisionResult.rows.size()==1&&collisionResult.rows[0][0].toInt()==104);
    const auto parameterFilter=linaccess::filterAccessQueryPlan(db,pctPlan,"id>3");auto parameterRows=linaccess::executeAccessQueryPlan(db,parameterFilter,linaccess::bindAccessQueryParameters(parameterFilter,{{"floor",3}}));assert(parameterRows.rows.size()==1&&parameterRows.rows[0][0].toInt()==4);
    const auto normal=linaccess::compileAccessQuery("SELECT TOP 2 id,score FROM ordering ORDER BY score");auto normalRows=linaccess::executeAccessQueryPlan(db,linaccess::filterAccessQueryPlan(db,normal,"id>1"),{});assert(normalRows.rows.size()==1&&normalRows.rows[0][0].toInt()==2);
    bool duplicateRanked=false;try{(void)linaccess::filterAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT TOP 2 id AS same,score AS same FROM ordering ORDER BY id"),"same=1");}catch(const linaccess::VbaRuntimeError& error){duplicateRanked=error.number==3251;}assert(duplicateRanked);
    for(const auto* invalid:{"SELECT TOP 0 PERCENT id FROM ordering","SELECT TOP 101 PERCENT id FROM ordering","SELECT DISTINCT TOP 50 PERCENT score FROM ordering ORDER BY score"}){bool refused=false;try{(void)linaccess::compileAccessQuery(invalid);}catch(const linaccess::VbaRuntimeError&){refused=true;}assert(refused);}

    artifact("distinctrow_saved","SELECT DISTINCTROW p.k AS value FROM distinct_parent p JOIN distinct_child c ON p.k=c.k");artifact("distinctrow_consumer","SELECT value FROM distinctrow_saved");assert(linaccess::installAccessQueryViews(db)>0);model.execute(db,"SELECT * FROM distinctrow_consumer");assert(model.rowCount()==2&&model.columnCount()==1&&model.data(model.index(0,0)).toInt()==1&&model.data(model.index(1,0)).toInt()==1);

    artifact("unqualified distinctrow","SELECT DISTINCTROW company FROM unique_parent INNER JOIN distinct_child ON unique_parent.k=distinct_child.k ORDER BY company");assert(linaccess::installAccessQueryViews(db)>0);model.execute(db,"SELECT * FROM [unqualified distinctrow]");assert(model.rowCount()==2&&model.columnCount()==1&&model.data(model.index(1,0)).toString()=="same");

}
