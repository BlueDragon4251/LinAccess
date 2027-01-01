#pragma once
#include "access_query.hpp"
namespace linaccess {
// DAO-only checked projection of one physical target in a direct inner join.
QString editableAccessJoinedQueryTable(QSqlDatabase db,const QString& source,QString* filter,QVector<QPair<int,Qt::SortOrder>>* sort,QVector<AccessQueryColumn>* projection,const QMap<QString,QVariant>* parameters=nullptr);
}
