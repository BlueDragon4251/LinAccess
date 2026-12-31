#pragma once
#include <QByteArray>
#include <QStringList>
#include <QVector>
#include <QMap>
#include <QJsonObject>
#include <optional>
namespace linaccess {
struct AccessSourceIndex {
    QString name;
    int kind{},flags{};
    QStringList columns;
    QVector<bool> descending;
    bool operator==(const AccessSourceIndex&) const = default;
};
struct AccessSourceFieldDisplay {
    std::optional<QString> caption,description,format;
    std::optional<bool> required,allowZeroLength;
    bool formatProven{},inputMaskProven{},defaultAbsent{},requiredAbsent{},allowZeroLengthAbsent{};
    std::optional<QJsonObject> presentation;
    bool operator==(const AccessSourceFieldDisplay&) const = default;
};
// Missing component means unknown, not a proven empty property catalog.
std::optional<QMap<QString,AccessSourceFieldDisplay>> checkedAccessSourceFieldDisplayProperties(const QByteArray& json,const QStringList& columns);
// Strict versioned metadata produced by the read-only native MDB helper.
// Caller supplies the actual ordered column names; no index names are inferred.
QVector<AccessSourceIndex> checkedAccessSourceIndexes(const QByteArray& json,const QStringList& columns);
}
