#pragma once
#include <QJsonObject>
#include <QString>
#include <mdbtools.h>

namespace linaccess {
// Narrow read-only ACE2010 attachment catalog/row reader. Returns verified
// associations and encoded FileData, never follows or executes attachments.
QJsonObject readAceAttachmentData(MdbHandle* mdb,const QString& tableName);
}
