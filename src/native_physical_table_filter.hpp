#pragma once
#include <QMap>
#include <QString>
#include <QStringList>
#include <QSqlDatabase>

namespace linaccess {
// Compile an Access filter in the actual native table's checked physical
// field domain, without turning a Currency/Decimal storage key into a
// generic SQLite number comparison.
QString accessPhysicalTableWhereClause(QSqlDatabase database,const QString& table,
    const QStringList& modelColumns,const QMap<QString,QString>& modelTypes,const QString& criteria);
}
