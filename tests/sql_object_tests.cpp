#include "access_query.hpp"
#include "jet_sql_functions.hpp"
#include "vba_runtime.hpp"
#include <QCoreApplication>
#include <QSqlError>
#include <QSqlQuery>
#include <limits>
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>

namespace {
void checkVbaCurrencyTransport(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery query(db);
    query.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('vba','MoneyFunctions',?)");
    query.addBindValue(QByteArray(R"VBA(Public Function TickEcho(ByVal value As Currency) As Currency
TickEcho=value
End Function
Public Function TickKind(ByVal value As Variant) As Integer
TickKind=VarType(value)
End Function
Public Function TickSmall() As Currency
TickSmall=CCur("0.0001")
End Function
)VBA"));
    assert(query.exec()); query.finish();
    assert(query.exec("CREATE TABLE vba_amounts(amount CURRENCY_TICKS,legacy CURRENCY_REAL)"));
    assert(query.exec("INSERT INTO vba_amounts VALUES(9223372036854775807,0.125),(-9223372036854775808,0.5),(NULL,NULL)"));
    query.finish();
    const auto typed=executeAccessQueryPlan(db,compileAccessQuery(
        "SELECT TickEcho(amount) AS echoed,TickKind(amount) AS exact_type,TickKind(legacy) AS real_type,"
        "TickKind(TickEcho(amount)) AS nested_type FROM vba_amounts WHERE amount IS NOT NULL ORDER BY rowid"),{});
    assert(typed.columnTypes==QVector<QString>({"CURRENCY_TICKS","INTEGER2","INTEGER2","INTEGER2"}));
    assert(typed.rows.size()==2 && typed.rows[0][0].toLongLong()==std::numeric_limits<qint64>::max()
           && typed.rows[1][0].toLongLong()==std::numeric_limits<qint64>::min());
    for(const auto& row:typed.rows)
        assert(row[1].toInt()==6 && row[2].toInt()==6 && row[3].toInt()==6);
    const auto nulls=executeAccessQueryPlan(db,compileAccessQuery(
        "SELECT TickKind(amount) AS exact_type,TickKind(legacy) AS real_type FROM vba_amounts WHERE amount IS NULL"),{});
    assert(nulls.rows.size()==1 && nulls.rows[0][0].toInt()==1 && nulls.rows[0][1].toInt()==1);
    // Public, uncompiled SQLite callers get bounded major units, never raw ticks.
    assert(query.exec("SELECT TickSmall()+1") && query.next() && query.value(0).toDouble()==1.0001);
    query.finish();
    // Persisting even a correctly tagged payload strips its temporary subtype.
    assert(query.exec("CREATE TABLE vba_bytes AS SELECT linaccess_vba_arg_currency(1,1) AS payload"));
    assert(query.exec("SELECT typeof(payload),length(payload) FROM vba_bytes") && query.next()
        && query.value(0).toString()=="blob" && query.value(1).toInt()==8);
    query.finish();
    assert(!query.exec("SELECT TickKind(payload) FROM vba_bytes"));
    assert(jetSqlFunctionErrorNumber(query.lastError().text().toCaseFolded().toStdString())==3251);
}
}
int main(int argc,char** argv) {
    QCoreApplication app(argc,argv);
    auto db=QSqlDatabase::addDatabase("QSQLITE"); db.setDatabaseName(":memory:"); assert(db.open());
    linaccess::AccessQueryModel model;
    bool missing=false;
    try { model.execute(db,"SELECT Formulare!filter!year"); }
    catch(const linaccess::VbaRuntimeError& error) { missing=error.number==3061; }
    assert(missing && model.rowCount()==0);
    missing=false;try {model.execute(db,"SELECT Forms!filter.Caption");}catch(const linaccess::VbaRuntimeError& error) {missing=error.number==3061;}assert(missing && model.rowCount()==0);
    auto year=linaccess::VbaValue::numeric(2003);
    linaccess::setJetSqlObjectResolver(db,[&](std::string_view collection,std::string_view object,std::string_view field) {
        assert(collection=="forms" || collection=="reports");
        assert(object=="filter");
        if (field=="year") return year;
        if (field=="flag") return linaccess::VbaValue::logical(true);
        if (field=="null") return linaccess::VbaValue{};
        throw linaccess::VbaRuntimeError(2465,"Missing test field");
    });
    model.execute(db,"SELECT [Formulare]![filter]![year].Value, Forms!filter!flag, Berichte!filter!null");
    assert(model.data(model.index(0,0)).toInt()==2003);
    assert(model.data(model.index(0,1)).toInt()==-1);
    assert(model.data(model.index(0,2)).isNull());
    std::string title="actual resolver text";linaccess::setJetSqlObjectPropertyResolver(db,[&](std::string_view collection,std::string_view object,std::optional<std::string_view> field,std::string_view property) {
        assert(collection=="forms" || collection=="reports");assert(object=="filter");if(!field && property=="Caption") return linaccess::VbaValue::string(title);if(field && *field=="dot.name" && property=="Tag") return linaccess::VbaValue::string("literal dotted field");if(field && *field=="flag" && property=="Visible") return linaccess::VbaValue::logical(true);throw linaccess::VbaRuntimeError(438,"Unknown property");
    });
    model.execute(db,"SELECT [Formulare]![filter].[Caption] AS title, Forms!filter![dot.name].Tag AS dotted, Berichte!filter!flag.Visible AS flag");assert(model.data(model.index(0,0)).toString()==QString::fromStdString(title) && model.data(model.index(0,1)).toString()=="literal dotted field" && model.data(model.index(0,2)).toInt()==-1);
    year=linaccess::VbaValue::string("002004");
    model.execute(db,"SELECT Forms!filter!year & '-x'");
    assert(model.data(model.index(0,0)).toString()=="002004-x");
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB)"));
    query.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('query','live_values',?)");
    query.addBindValue(QByteArray("SELECT Formulare!filter!year AS year")); assert(query.exec()); query.finish();
    assert(linaccess::installAccessQueryViews(db)==1);
    model.execute(db,"SELECT year FROM live_values"); assert(model.data(model.index(0,0)).toString()=="002004");
    year=linaccess::VbaValue::numeric(2005);
    model.execute(db,"SELECT year FROM live_values"); assert(model.data(model.index(0,0)).toInt()==2005);
    model.execute(db,"PARAMETERS item Value; SELECT [item]",{{"item",42}});
    assert(model.data(model.index(0,0)).toInt()==42 && model.data(model.index(0,0)).metaType().id()!=QMetaType::QString);
    model.execute(db,"PARAMETERS item Value; SELECT [item]",{{"item","0042"}});
    assert(model.data(model.index(0,0)).toString()=="0042");
    model.execute(db,"PARAMETERS item Value; SELECT [item]",{{"item",true}});
    assert(model.data(model.index(0,0)).toInt()==-1);
    model.execute(db,"PARAMETERS item Value; SELECT [item]",{{"item",QVariant{}}});
    assert(model.data(model.index(0,0)).isNull());
    model.execute(db,"PARAMETERS item Value; SELECT [item]",{{"item",QByteArray("binary")}});
    assert(model.data(model.index(0,0)).toByteArray()==QByteArray("binary"));
    bool invalid=false;
    try { model.execute(db,"PARAMETERS item Value; SELECT [item]",{{"item",QStringList{"unsupported"}}}); }
    catch(const linaccess::VbaRuntimeError& error) { invalid=error.number==13; }
    assert(invalid);
    query.clear();
    checkVbaCurrencyTransport(db);
    db.close(); assert(db.open());
    year=linaccess::VbaValue::numeric(2006);
    model.execute(db,"SELECT Forms!filter!year"); assert(model.data(model.index(0,0)).toInt()==2006);
    auto separate=QSqlDatabase::addDatabase("QSQLITE","separate-objects"); separate.setDatabaseName(":memory:"); assert(separate.open());
    missing=false;
    try { model.execute(separate,"SELECT Forms!filter!year"); }
    catch(const linaccess::VbaRuntimeError& error) { missing=error.number==3061; }
    assert(missing);
    missing=false;try {model.execute(separate,"SELECT Forms!filter.Caption");}catch(const linaccess::VbaRuntimeError& error) {missing=error.number==3061;}assert(missing);title="after reconnect";model.execute(db,"SELECT Forms!filter.Caption");assert(model.data(model.index(0,0)).toString()=="after reconnect");
    missing=false;
    try { model.execute(db,"SELECT Forms!filter!missing"); }
    catch(const linaccess::VbaRuntimeError& error) { missing=error.number==2465; }
    assert(missing);
}
