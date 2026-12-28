#pragma once
#include "vba_expression.hpp"
#include <QSqlDatabase>
namespace linaccess {
// Access 2003 named table/query OutputTo, bounded native HTML/RTF output.
qlonglong nativeImportXml(QSqlDatabase database,const std::vector<VbaValue>& arguments,const QString& expectedTable={});
qlonglong nativeExportXml(QSqlDatabase database,const std::vector<VbaValue>& arguments);
qlonglong nativeOutputTo(QSqlDatabase database,const std::vector<VbaValue>& arguments);
}
