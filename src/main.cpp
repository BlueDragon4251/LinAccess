#include "mainwindow.hpp"
#include "native_project_file.hpp"
#include "access_query.hpp"
#include "jet_sql_functions.hpp"
#include "access_autonumber.hpp"
#include "vba_runtime.hpp"
#include "native_classic_style.hpp"

#include <QApplication>
#include <QSqlQuery>
#include <sqlite3.h>
#include <iostream>

namespace {
int checkSqlBackend(int argc,char** argv) {
    QCoreApplication application(argc,argv);
    auto db=QSqlDatabase::addDatabase("QSQLITE"); db.setDatabaseName(":memory:");
    if (!db.open()) return 1;
    try {
        linaccess::installJetSqlFunctions(db);
        QSqlQuery query(db);
        for (const auto* sql : {"CREATE TABLE a(id INTEGER)","CREATE TABLE b(id INTEGER)","CREATE TABLE c(id INTEGER)","CREATE TABLE d(id INTEGER)",
             "INSERT INTO a VALUES(1),(2)","INSERT INTO b VALUES(1),(3)","INSERT INTO c VALUES(1),(4)","INSERT INTO d VALUES(1),(5)",
             "CREATE TEMP VIEW backend_nested AS SELECT a.id AS ai,b.id AS bi,c.id AS ci,d.id AS di FROM a RIGHT JOIN (b RIGHT JOIN (c LEFT JOIN d ON c.id=d.id) ON b.id=c.id) ON a.id=b.id"})
            if (!query.exec(QString::fromLatin1(sql))) return 1;
        linaccess::AccessQueryModel model;
        model.execute(db,"SELECT * FROM backend_nested ORDER BY ci");
        if (model.rowCount()!=2 || model.columnCount()!=4 || model.data(model.index(0,0)).toInt()!=1
            || model.data(model.index(1,2)).toInt()!=4 || !model.data(model.index(1,0)).isNull()
            || !model.data(model.index(1,1)).isNull() || !model.data(model.index(1,3)).isNull()) return 1;
        if (!query.exec("CREATE TABLE backend_counter(id INTEGER NOT NULL DEFAULT ("+linaccess::accessCounterDefault("backend_counter","id")+"),label TEXT UNIQUE)")) return 1;
        linaccess::createAccessCounter(db,"backend_counter","id");
        if (!query.exec("INSERT INTO backend_counter VALUES(50,'seed')")
            || !query.exec("INSERT INTO backend_counter(label)VALUES('generated')")
            || !query.exec("SELECT id FROM backend_counter WHERE label='generated'") || !query.next() || query.value(0).toInt()!=51) return 1;
        query.finish();
        if (query.exec("INSERT INTO backend_counter(label)VALUES('generated')")) return 1;
        if (!query.exec("DELETE FROM backend_counter WHERE id=51")
            || !query.exec("INSERT INTO backend_counter(label)VALUES('no reuse')")
            || !query.exec("SELECT id FROM backend_counter WHERE label='no reuse'") || !query.next() || query.value(0).toInt()!=52) return 1;
        std::cout<<"SQLite backend verified: "<<SQLITE_VERSION<<"; nested JOIN/NULL and counter regressions passed\n";
        return 0;
    } catch (const linaccess::VbaRuntimeError& error) {
        std::cerr<<"SQLite backend check failed: error "<<error.number<<'\n'; return 1;
    } catch (const std::exception&) { return 1; }
}
}

int main(int argc, char* argv[]) {
    if (argc==2 && QByteArray(argv[1])=="--check-sql-backend") return checkSqlBackend(argc,argv);
    if (argc==3 && QByteArray(argv[1])=="--check-project") {
        QCoreApplication application(argc,argv);
        const auto error=linaccess::inspectProjectFile(application.arguments().at(2),true);
        if(!error.isEmpty()) {std::cerr<<error.toStdString()<<'\n';return 1;}
        std::cout<<"LinAccess-Projektkatalog geprüft.\n";return 0;
    }
    QApplication application(argc, argv);
    application.setApplicationName("LinAccess");
    application.setOrganizationName("LinAccess Community");
    const auto args=application.arguments();
    QString project;
    if(args.size()==2 && !args.at(1).startsWith('-')) project=args.at(1);
    else if(args.size()==3 && (args.at(1)=="--open" || args.at(1)=="--")) project=args.at(2);
    else if(args.size()!=1) {
        std::cerr<<"Usage: linaccess [existing-project.linaccess] or linaccess --check-project PATH\n";return args.size()==2 && args.at(1)=="--help" ? 0 : 2;
    }
    linaccess::initializeClassicStyle();
    MainWindow window;
    window.show();
    if(!project.isEmpty() && !window.openNativeProjectFile(project)) return 1;
    return application.exec();
}
