#pragma once

#include <QByteArray>
#include <QString>
#include <QStringList>
#include <QVector>
#include <QMap>
#include <optional>
#include "access_attachment.hpp"

namespace linaccess {
struct AccessCatalogEntry {
    QString kind;
    QString name;
    bool internal{};
};

struct AccessRelation {
    QString childTable;
    QString childColumn;
    QString parentTable;
    QString parentColumn;
    QString name;
    quint32 flags{};
    int ordinal{};
};

// ACE2010 read-only attachment evidence. Parent row is a 1-based physical
// source view position, not a durable primary key. The complex key is the
// actual hidden-table foreign key, unique only within this column.
struct AccessAttachmentParent {int row{},key{};};
struct AccessAttachmentRecord {
    int id{},parentKey{};
    QString name,fileType;
    QByteArray encoded;
    AccessAttachmentData data;
    std::optional<int> flags;
    QByteArray timestampBits;
    bool externalUrlPresent{};
};
struct AccessAttachmentColumn {
    QString name;
    QVector<AccessAttachmentParent> parents;
    QVector<AccessAttachmentRecord> attachments;
};
struct AccessAttachmentCatalog {
    QString sourceSha256;
    QVector<AccessAttachmentColumn> columns;
    QStringList unsupportedColumns;
};

// Only reads the Access file. No VBA is loaded or executed, and no file is altered.
class AccessCatalog {
public:
    explicit AccessCatalog(QString file);
    QString formatVersion() const;
    QVector<AccessCatalogEntry> objects() const;
    QVector<AccessRelation> relationships() const;
    QString querySql(const QString& name) const;
    QStringList missingQuerySources(const QString& sql) const;
    QString tableSchema(const QString& name) const;
    QByteArray singleValues(const QString& name) const;
    QByteArray doubleValues(const QString& name) const;
    QByteArray currencyValues(const QString& name) const;
    QByteArray decimalValues(const QString& name) const;
    AccessAttachmentCatalog attachments(const QString& name) const;
    // Decode exact Currency/Single/Double labels; storage/coercion remains separate.
    static QMap<QString,QString> floatingSourceTypes(const QString& accessSchema);
    // Explicit unprefixed hexadecimal MDBTools binary serialization when requested.
    static QByteArray exportTable(const QString& source, const QString& table,bool binaryHex=false);
    static QByteArray tool(const QString& executable, const QStringList& args,
                           const QByteArray& input = {});
private:
    QString file_;
};
}
