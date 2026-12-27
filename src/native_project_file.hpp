#pragma once
#include <QSqlDatabase>
#include <QString>
namespace linaccess {
// Empty error means success. A manual SQLite open may initialize missing
// LinAccess catalogs; an external launcher must already have the full format.
QString inspectProjectFile(const QString& path,bool requireNative);
QString inspectProjectCatalog(QSqlDatabase db,bool requireNative);
QString openExistingProjectConnection(QSqlDatabase db,const QString& absolutePath);
}
