#pragma once
#include <QByteArray>
#include <QByteArrayView>
#include <QString>
#include <optional>
namespace linaccess {
struct AccessAttachmentData {
    QString fileExtension; // Metadata only; not a destination path.
    QByteArray payload;
    bool compressed{};
};
// Bounded ACE FileData wrapper only. The caller must establish that an actual
// complex column is an attachment and identify its owning row separately.
std::optional<AccessAttachmentData> decodeAccessAttachment(QByteArrayView encoded);
std::optional<QByteArray> encodeAccessAttachment(const QString& extension,QByteArrayView payload,bool compress);
}
