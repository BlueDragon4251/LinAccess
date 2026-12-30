#pragma once
#include "native_source_view.hpp"
#include <QJsonObject>
#include <QJsonValue>

namespace linaccess {
struct NativeFormOptions {
    bool edits{}, additions{}, deletions{}, dataEntry{}, keyPreview{};
    int cycle{};
    int recordsetType{};
    bool navigationButtons{true};
    int scrollBars{3};
    bool recordSelectors{true};
    bool autoCenter{};
    QJsonObject definition() const {
        const bool customChrome=!navigationButtons||scrollBars!=3||!recordSelectors||autoCenter;
        QJsonObject result{{"version",autoCenter?6:!recordSelectors?5:customChrome?4:recordsetType==0?2:3},{"allow_edits",edits},{"allow_additions",additions},
                {"allow_deletions",deletions},{"data_entry",dataEntry},{"key_preview",keyPreview},{"cycle",cycle}};
        if(recordsetType!=0||customChrome) result.insert("recordset_type",recordsetType);
        if(customChrome) {result.insert("navigation_buttons",navigationButtons);result.insert("scroll_bars",scrollBars);}
        if(!recordSelectors||autoCenter)result.insert("record_selectors",recordSelectors);
        if(autoCenter)result.insert("auto_center",true);
        return result;
    }
};
inline NativeFormOptions nativeFormOptions(const QJsonValue& value,bool writableTable) {
    if(value.isUndefined()) return {writableTable,writableTable,writableTable,false};
    const auto body=value.toObject();
    const bool old=body.value("version")==QJsonValue(1), current=body.value("version")==QJsonValue(2), snapshot=body.value("version")==QJsonValue(3),
        center=body.value("version")==QJsonValue(6),marker=body.value("version")==QJsonValue(5)||center,chrome=body.value("version")==QJsonValue(4)||marker;
    const auto scroll=body.value("scroll_bars");
    if(!value.isObject() || (!old && !current && !snapshot && !chrome) || body.size()!=(old?5:center?12:marker?11:chrome?10:snapshot?8:7)
        || !body.value("allow_edits").isBool() || !body.value("allow_additions").isBool()
        || !body.value("allow_deletions").isBool() || !body.value("data_entry").isBool()
        || (!old && (!body.value("key_preview").isBool() || (body.value("cycle")!=QJsonValue(0) && body.value("cycle")!=QJsonValue(1))))
        || (snapshot && body.value("recordset_type")!=QJsonValue(2))
        || (chrome && (!body.value("navigation_buttons").isBool()
            || (scroll!=QJsonValue(0)&&scroll!=QJsonValue(1)&&scroll!=QJsonValue(2)&&scroll!=QJsonValue(3))
            || (body.value("recordset_type")!=QJsonValue(0)&&body.value("recordset_type")!=QJsonValue(2))))
        || (marker&&!body.value("record_selectors").isBool())
        || (center&&body.value("auto_center")!=QJsonValue(true)))
        throw VbaRuntimeError(5,"Ungültige gespeicherte Formular-Eingabeeinstellungen.");
    return {body.value("allow_edits").toBool(),body.value("allow_additions").toBool(),
            body.value("allow_deletions").toBool(),body.value("data_entry").toBool(),body.value("key_preview").toBool(),body.value("cycle").toInt(),snapshot?2:chrome?body.value("recordset_type").toInt():0,
            chrome?body.value("navigation_buttons").toBool():true,chrome?scroll.toInt():3,marker?body.value("record_selectors").toBool():true,center};
}
inline void validateNativeFormOptions(const NativeFormOptions& options,bool writableTable,const NativeSourceView& view,bool writableQuery=false,bool fullQueryWrites=false,bool completeProjection=false,bool entryStartViewProven=false) {
    if(options.scrollBars<0||options.scrollBars>3)throw VbaRuntimeError(5,"Ungültige Formular-Scrollleisten.");
    if(options.recordsetType==2 && options.dataEntry) throw VbaRuntimeError(3251,"Snapshot-Formulare unterstützen keine reine Dateneingabe.");
    if(!writableTable && (options.edits || options.additions || options.deletions || options.dataEntry)) {
        if(!writableQuery || (view.filterOn && !completeProjection) || (!fullQueryWrites && (!options.edits || options.additions || options.deletions || options.dataEntry)))
            throw VbaRuntimeError(3251,"Abfragebearbeitung benötigt eine geprüfte Einzeltabelle mit einem vollständigen Originalspaltensatz für zusätzliche Filter und ohne neue/löschbare Datensätze bei begrenzten Abfragen.");
    }
    if(options.dataEntry && options.additions && (view.filterOn || view.orderOn) && !entryStartViewProven)
        throw VbaRuntimeError(3251,"Reine Dateneingabe benötigt einen geprüften Startfilter und eine geprüfte Startsortierung.");
}
inline QStringList nativeFormOptionProperties(const NativeFormOptions& options) {
    return {"    AllowEdits ="+QString::number(options.edits?-1:0),
            "    AllowAdditions ="+QString::number(options.additions?-1:0),
            "    AllowDeletions ="+QString::number(options.deletions?-1:0),
            "    DataEntry ="+QString::number(options.dataEntry?-1:0),
            "    KeyPreview ="+QString::number(options.keyPreview?-1:0),
            "    Cycle ="+QString::number(options.cycle),
            "    RecordsetType ="+QString::number(options.recordsetType),
            "    NavigationButtons ="+QString::number(options.navigationButtons?-1:0),
            "    ScrollBars ="+QString::number(options.scrollBars),
            "    RecordSelectors ="+QString::number(options.recordSelectors?-1:0),
            "    AutoCenter ="+QString::number(options.autoCenter?-1:0)};
}
}
