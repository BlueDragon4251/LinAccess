#pragma once

#include <QByteArray>
#include <QByteArrayView>
#include <QString>
#include <optional>

namespace linaccess {

struct AccessOlePackage {
    QString displayName; // Untrusted metadata. The caller chooses any destination path.
    QByteArray payload;
};

// Reads a bounded, embedded Access Package with the simple OLE1 wrapper.
// The input BLOB is read-only. Malformed and unsupported values return nullopt.
std::optional<AccessOlePackage> extractAccessOlePackage(QByteArrayView blob);

// Generates the same bounded embedded-file shape with synthetic, non-local
// path metadata. No OLE server is launched; the input name is a display name.
std::optional<QByteArray> buildAccessOlePackage(const QString& name,QByteArrayView payload);

}
