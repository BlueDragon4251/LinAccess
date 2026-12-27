#pragma once
#include "native_source_view.hpp"
#include <QJsonObject>
#include <QJsonValue>

namespace linaccess {
struct NativeFormOptions {
    bool edits{}, additions{}, deletions{}, dataEntry{};
    QJsonObject definition() const {
        return {{"version",1},{"allow_edits",edits},{"allow_additions",additions},
                {"allow_deletions",deletions},{"data_entry",dataEntry}};
    }
};
inline NativeFormOptions nativeFormOptions(const QJsonValue& value,bool writableTable) {
    if(value.isUndefined()) return {writableTable,writableTable,writableTable,false};
    const auto body=value.toObject();
    if(!value.isObject() || body.size()!=5 || body.value("version")!=QJsonValue(1)
        || !body.value("allow_edits").isBool() || !body.value("allow_additions").isBool()
        || !body.value("allow_deletions").isBool() || !body.value("data_entry").isBool())
        throw VbaRuntimeError(5,"Ungültige gespeicherte Formular-Eingabeeinstellungen.");
    return {body.value("allow_edits").toBool(),body.value("allow_additions").toBool(),
            body.value("allow_deletions").toBool(),body.value("data_entry").toBool()};
}
inline void validateNativeFormOptions(const NativeFormOptions& options,bool writableTable,const NativeSourceView& view) {
    if(!writableTable && (options.edits || options.additions || options.deletions || options.dataEntry))
        throw VbaRuntimeError(3251,"Dateneingabe und Bearbeitung benötigen eine direkte Tabelle.");
    if(options.dataEntry && options.additions && (view.filterOn || view.orderOn))
        throw VbaRuntimeError(3251,"Reine Dateneingabe mit aktivem Startfilter oder aktiver Startsortierung wird noch nicht unterstützt.");
}
inline QStringList nativeFormOptionProperties(const NativeFormOptions& options) {
    return {"    AllowEdits ="+QString::number(options.edits?-1:0),
            "    AllowAdditions ="+QString::number(options.additions?-1:0),
            "    AllowDeletions ="+QString::number(options.deletions?-1:0),
            "    DataEntry ="+QString::number(options.dataEntry?-1:0)};
}
}
