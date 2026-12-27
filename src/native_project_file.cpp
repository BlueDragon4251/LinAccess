#include "native_project_file.hpp"
#include <QFileInfo>
#include <QScopeGuard>
#include <QSqlError>
#include <QSqlQuery>
#include <QUrl>
#include <QUuid>
#include <QVector>

namespace linaccess {
namespace {
QString quote(QString value) {return '"'+value.replace('"',"\"\"")+'"';}
struct Column {QString name,type;bool required;int primary;};
const QVector<QPair<QString,QVector<Column>>> catalogs{
    {"_la_objects",{{"kind","TEXT",true,1},{"name","TEXT",true,2},{"definition","TEXT",true,0}}},
    {"_la_import_log",{{"id","INTEGER",false,1},{"source_file","TEXT",false,0},{"kind","TEXT",false,0},{"name","TEXT",false,0},{"status","TEXT",false,0},{"details","TEXT",false,0}}},
    {"_la_access_artifacts",{{"id","INTEGER",false,1},{"source_sha256","TEXT",true,0},{"source_filename","TEXT",true,0},
        {"kind","TEXT",true,0},{"name","TEXT",true,0},{"status","TEXT",true,0},{"format","TEXT",true,0},{"detail","TEXT",true,0},{"source_bytes","BLOB",false,0}}}
};
QString invalid(const QString& name) {return "Ungültiger LinAccess-Projektkatalog: "+name;}
}
QString inspectProjectCatalog(QSqlDatabase db,bool requireNative) {
    if(!db.isOpen()) return "SQLite-Projekt ist nicht geöffnet.";
    QSqlQuery query(db);
    if(!query.exec("SELECT count(*) FROM main.sqlite_schema") || !query.next()) return "Die Datei ist keine lesbare SQLite-Datenbank.";
    query.finish();
    for(const auto& [name,columns]:catalogs) {
        if(!query.prepare("SELECT type,sql FROM main.sqlite_schema WHERE name=? COLLATE NOCASE")) return invalid(name);
        query.addBindValue(name);if(!query.exec()) return invalid(name);
        if(!query.next()) {
            if(query.lastError().isValid() || requireNative) return invalid(name);
            query.finish();continue;
        }
        const auto type=query.value(0).toString(),ddl=query.value(1).toString().trimmed();
        if(type!="table" || !ddl.startsWith("CREATE TABLE",Qt::CaseInsensitive) || query.next() || query.lastError().isValid()) return invalid(name);
        query.finish();
        if(!query.exec("PRAGMA main.table_xinfo("+quote(name)+")")) return invalid(name);
        qsizetype i=0;
        while(query.next()) {
            if(i>=columns.size()) return invalid(name);
            const auto& column=columns[i++];
            if(query.value(1).toString()!=column.name || query.value(2).toString().trimmed().toUpper()!=column.type ||
               query.value(3).toBool()!=column.required || !query.value(4).isNull() ||
               query.value(5).toInt()!=column.primary || query.value(6).toInt()!=0) return invalid(name);
        }
        if(i!=columns.size() || query.lastError().isValid()) return invalid(name);
        query.finish();
        if(name=="_la_access_artifacts") {
            if(!query.exec("PRAGMA main.index_list("+quote(name)+")")) return invalid(name);
            QStringList unique;
            while(query.next()) if(query.value(2).toBool() && !query.value(4).toBool()) unique.append(query.value(1).toString());
            if(query.lastError().isValid()) return invalid(name);
            query.finish();bool matching=false;
            for(const auto& index:unique) {
                if(!query.exec("PRAGMA main.index_info("+quote(index)+")")) return invalid(name);
                QStringList fields;while(query.next()) fields.append(query.value(2).toString());
                if(query.lastError().isValid()) return invalid(name);
                matching|=fields==QStringList{"source_sha256","kind","name","format"};query.finish();
            }
            if(!matching) return invalid(name);
        }
    }
    return {};
}
QString inspectProjectFile(const QString& path,bool requireNative) {
    QFileInfo file(path);
    if(path.isEmpty() || !file.exists() || !file.isFile()) return "Die Projektdatei existiert nicht oder ist keine reguläre Datei.";
    if(file.suffix().compare("mdb",Qt::CaseInsensitive)==0 || file.suffix().compare("accdb",Qt::CaseInsensitive)==0)
        return "Access-Dateien bitte über 'Access untersuchen' öffnen. Sie dürfen nicht als SQLite-Projekt geöffnet werden.";
    if(requireNative && file.suffix().compare("linaccess",Qt::CaseInsensitive)!=0)
        return "Beim Dateistart wird eine bestehende .linaccess-Projektdatei benötigt.";
    const auto name="linaccess-preflight-"+QUuid::createUuid().toString(QUuid::WithoutBraces);
    auto probe=QSqlDatabase::addDatabase("QSQLITE",name);
    const auto cleanup=qScopeGuard([&]{probe.close();probe=QSqlDatabase();QSqlDatabase::removeDatabase(name);});
    probe.setDatabaseName(file.absoluteFilePath());
    probe.setConnectOptions("QSQLITE_OPEN_READONLY;QSQLITE_BUSY_TIMEOUT=1000");
    if(!probe.open()) return "Die SQLite-Projektdatei kann nicht gelesen werden.";
    return inspectProjectCatalog(probe,requireNative);
}
QString openExistingProjectConnection(QSqlDatabase db,const QString& absolutePath) {
    if(db.isOpen() || !QFileInfo(absolutePath).isAbsolute()) return "Ungültiger Projekt-Verbindungszustand.";
    // The QSQLITE driver's normal read-write mode creates missing files.
    // SQLite's mode=rw URI forbids that, including a removal between the
    // file check and the actual open. Percent-encode spaces, #, ? and %.
    db.setConnectOptions("QSQLITE_OPEN_URI");
    db.setDatabaseName(QUrl::fromLocalFile(absolutePath).toString(QUrl::FullyEncoded)+"?mode=rw");
    if(!db.open()) {const auto error=db.lastError().text(); db.setDatabaseName(absolutePath);return "SQLite: "+error;}
    {
        QSqlQuery actual(db);
        if(!actual.exec("PRAGMA main.database_list") || !actual.next() || actual.value(1).toString()!="main" ||
           QFileInfo(actual.value(2).toString()).canonicalFilePath()!=QFileInfo(absolutePath).canonicalFilePath() ||
           QFileInfo(absolutePath).canonicalFilePath().isEmpty()) {
            actual.finish();db.close();db.setDatabaseName(absolutePath);return "SQLite-Projektpfad konnte nicht bestätigt werden.";
        }
    }
    // Changing QSqlDatabase's configured name while it is open does not
    // change the physical connection. Preserve the normal local project path
    // for CurrentProject.FullName, relative file paths and generation checks.
    db.setDatabaseName(absolutePath);
    if(!db.isOpen() || db.databaseName()!=absolutePath) {db.close();return "SQLite-Projektpfad konnte nicht übernommen werden.";}
    return {};
}
}
