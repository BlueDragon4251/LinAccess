#pragma once
#include "native_source_view.hpp"
#include <QJsonObject>
#include <QJsonValue>

namespace linaccess {
// Shared authoring/runtime boundary for actual continuous TextBox input.
// Proven Jet integer and floating subtypes, Currency, exact Decimal
// and DateTime use the existing typed form conversion path.
inline bool nativeContinuousWritableField(const QString& type,const QString& format,bool decimalProven=false) {
    const auto storage=type.toUpper(),mask=format.toCaseFolded();
    const bool plain=storage=="TEXT"||storage.startsWith("VARCHAR")||storage.startsWith("CHAR")||storage=="CLOB";
    if(plain)return format.isEmpty();
    if(storage=="INTEGER1"||storage=="INTEGER2"||storage=="INTEGER4"||storage=="CURRENCY_TICKS"||
       storage=="CURRENCY_REAL"||storage=="SINGLE_REAL"||storage=="REAL"||storage=="DOUBLE"||(storage=="DECIMAL_EXACT"&&decimalProven))
        return mask.isEmpty()||mask=="general number"||mask=="fixed"||mask=="standard"||mask=="currency";
    if(storage=="DATETIME"||storage=="DATE")return mask.isEmpty()||mask=="general date";
    return false;
}
struct NativeFormOptions {
    bool edits{}, additions{}, deletions{}, dataEntry{}, keyPreview{};
    int cycle{};
    int recordsetType{};
    bool navigationButtons{true};
    int scrollBars{3};
    bool recordSelectors{true};
    bool autoCenter{};
    bool controlBox{true},closeButton{true};
    int minMaxButtons{3};
    bool allowFilters{true};
    int defaultView{};
    int viewsAllowed{};
    QJsonObject definition() const {
        const bool datasheet=defaultView!=0,restricted=viewsAllowed!=0;
        const bool customWindow=!controlBox||!closeButton||minMaxButtons!=3||!allowFilters||datasheet||restricted;
        const bool customChrome=!navigationButtons||scrollBars!=3||!recordSelectors||autoCenter||customWindow;
        QJsonObject result{{"version",restricted?10:datasheet?9:!allowFilters?8:customWindow?7:autoCenter?6:!recordSelectors?5:customChrome?4:recordsetType==0?2:3},{"allow_edits",edits},{"allow_additions",additions},
                {"allow_deletions",deletions},{"data_entry",dataEntry},{"key_preview",keyPreview},{"cycle",cycle}};
        if(recordsetType!=0||customChrome) result.insert("recordset_type",recordsetType);
        if(customChrome) {result.insert("navigation_buttons",navigationButtons);result.insert("scroll_bars",scrollBars);}
        if(!recordSelectors||autoCenter||customWindow)result.insert("record_selectors",recordSelectors);
        if(autoCenter||customWindow)result.insert("auto_center",autoCenter);
        if(customWindow) {result.insert("control_box",controlBox);result.insert("close_button",closeButton);result.insert("min_max_buttons",minMaxButtons);}
        if(!allowFilters||datasheet||restricted)result.insert("allow_filters",allowFilters);
        if(datasheet||restricted)result.insert("default_view",defaultView);
        if(restricted)result.insert("views_allowed",viewsAllowed);
        return result;
    }
};
inline NativeFormOptions nativeFormOptions(const QJsonValue& value,bool writableTable) {
    if(value.isUndefined()) return {writableTable,writableTable,writableTable,false};
    const auto body=value.toObject();
    const bool old=body.value("version")==QJsonValue(1), current=body.value("version")==QJsonValue(2), snapshot=body.value("version")==QJsonValue(3),
        restricted=body.value("version")==QJsonValue(10),datasheet=body.value("version")==QJsonValue(9),filterPolicy=body.value("version")==QJsonValue(8),window=body.value("version")==QJsonValue(7)||filterPolicy||datasheet||restricted,center=body.value("version")==QJsonValue(6)||window,marker=body.value("version")==QJsonValue(5)||center,chrome=body.value("version")==QJsonValue(4)||marker;
    const auto scroll=body.value("scroll_bars"),minMax=body.value("min_max_buttons");
    if(!value.isObject() || (!old && !current && !snapshot && !chrome) || body.size()!=(old?5:restricted?18:datasheet?17:filterPolicy?16:window?15:center?12:marker?11:chrome?10:snapshot?8:7)
        || !body.value("allow_edits").isBool() || !body.value("allow_additions").isBool()
        || !body.value("allow_deletions").isBool() || !body.value("data_entry").isBool()
        || (!old && (!body.value("key_preview").isBool() || (body.value("cycle")!=QJsonValue(0) && body.value("cycle")!=QJsonValue(1))))
        || (snapshot && body.value("recordset_type")!=QJsonValue(2))
        || (chrome && (!body.value("navigation_buttons").isBool()
            || (scroll!=QJsonValue(0)&&scroll!=QJsonValue(1)&&scroll!=QJsonValue(2)&&scroll!=QJsonValue(3))
            || (body.value("recordset_type")!=QJsonValue(0)&&body.value("recordset_type")!=QJsonValue(2))))
        || (marker&&!body.value("record_selectors").isBool())
        || (center&&!window&&body.value("auto_center")!=QJsonValue(true))
        || (window&&(!body.value("auto_center").isBool()||!body.value("control_box").isBool()||!body.value("close_button").isBool()
            || (minMax!=QJsonValue(0)&&minMax!=QJsonValue(1)&&minMax!=QJsonValue(2)&&minMax!=QJsonValue(3))
            || (!filterPolicy&&!datasheet&&!restricted&&body.value("control_box")==QJsonValue(true)&&body.value("close_button")==QJsonValue(true)&&minMax==QJsonValue(3))))
        || (filterPolicy&&body.value("allow_filters")!=QJsonValue(false))
        || (datasheet&&(!body.value("allow_filters").isBool()||(body.value("default_view")!=QJsonValue(1)&&body.value("default_view")!=QJsonValue(2))))
        || (restricted&&(!body.value("allow_filters").isBool()||(body.value("default_view")!=QJsonValue(0)&&body.value("default_view")!=QJsonValue(1)&&body.value("default_view")!=QJsonValue(2))
            ||(body.value("views_allowed")!=QJsonValue(1)&&body.value("views_allowed")!=QJsonValue(2)))))
        throw VbaRuntimeError(5,"Ungültige gespeicherte Formular-Eingabeeinstellungen.");
    return {body.value("allow_edits").toBool(),body.value("allow_additions").toBool(),
            body.value("allow_deletions").toBool(),body.value("data_entry").toBool(),body.value("key_preview").toBool(),body.value("cycle").toInt(),snapshot?2:chrome?body.value("recordset_type").toInt():0,
            chrome?body.value("navigation_buttons").toBool():true,chrome?scroll.toInt():3,marker?body.value("record_selectors").toBool():true,center?body.value("auto_center").toBool():false,
            window?body.value("control_box").toBool():true,window?body.value("close_button").toBool():true,window?minMax.toInt():3,(datasheet||restricted)?body.value("allow_filters").toBool():!filterPolicy,(restricted||datasheet)?body.value("default_view").toInt():0,restricted?body.value("views_allowed").toInt():0};
}
inline void validateNativeFormOptions(const NativeFormOptions& options,bool writableTable,const NativeSourceView& view,bool writableQuery=false,bool fullQueryWrites=false,bool completeProjection=false,bool entryStartViewProven=false) {
    if(options.defaultView<0||options.defaultView>2)throw VbaRuntimeError(5,"Ungültige Formular-Standardansicht.");
    if(options.defaultView==1&&((options.recordsetType!=2&&
        ((options.edits||options.additions||options.deletions)&&!writableTable))||
        (options.dataEntry&&(!writableTable||(options.additions&&(view.filterOn||view.orderOn))))))
        throw VbaRuntimeError(3251,"Endlosformulare unterstützen Datensatzänderungen in direkten Tabellen; reine Dateneingabe benötigt eine direkte Tabelle ohne Startfilter oder Startsortierung.");
    if(options.viewsAllowed<0||options.viewsAllowed>2)throw VbaRuntimeError(5,"Ungültige erlaubte Formularansichten.");
    if(options.scrollBars<0||options.scrollBars>3)throw VbaRuntimeError(5,"Ungültige Formular-Scrollleisten.");
    if(options.minMaxButtons<0||options.minMaxButtons>3)throw VbaRuntimeError(5,"Ungültige Formular-Fensterschaltflächen.");
    if(options.recordsetType==2 && options.dataEntry) throw VbaRuntimeError(3251,"Snapshot-Formulare unterstützen keine reine Dateneingabe.");
    if(!writableTable && (options.edits || options.additions || options.deletions || options.dataEntry)) {
        if(!writableQuery || (view.filterOn && !completeProjection) || (!fullQueryWrites && (!options.edits || options.additions || options.deletions || options.dataEntry)))
            throw VbaRuntimeError(3251,"Abfragebearbeitung benötigt eine geprüfte Einzeltabelle mit einem vollständigen Originalspaltensatz für zusätzliche Filter und ohne neue/löschbare Datensätze bei begrenzten Abfragen.");
    }
    if(options.dataEntry && options.additions && (view.filterOn || view.orderOn) && !entryStartViewProven)
        throw VbaRuntimeError(3251,"Reine Dateneingabe benötigt einen geprüften Startfilter und eine geprüfte Startsortierung.");
}
inline QStringList nativeFormOptionProperties(const NativeFormOptions& options) {
    QStringList result{"    AllowEdits ="+QString::number(options.edits?-1:0),
            "    AllowAdditions ="+QString::number(options.additions?-1:0),
            "    AllowDeletions ="+QString::number(options.deletions?-1:0),
            "    DataEntry ="+QString::number(options.dataEntry?-1:0),
            "    KeyPreview ="+QString::number(options.keyPreview?-1:0),
            "    Cycle ="+QString::number(options.cycle),
            "    RecordsetType ="+QString::number(options.recordsetType),
            "    NavigationButtons ="+QString::number(options.navigationButtons?-1:0),
            "    ScrollBars ="+QString::number(options.scrollBars),
            "    RecordSelectors ="+QString::number(options.recordSelectors?-1:0),
            "    AutoCenter ="+QString::number(options.autoCenter?-1:0),
            "    ControlBox ="+QString::number(options.controlBox?-1:0),
            "    CloseButton ="+QString::number(options.closeButton?-1:0),
            "    MinMaxButtons ="+QString::number(options.minMaxButtons)};
    if(!options.allowFilters)result.append("    AllowFilters =0");
    if(options.defaultView!=0)result<<"    DefaultView ="+QString::number(options.defaultView);
    if(options.viewsAllowed!=0)result<<"    ViewsAllowed ="+QString::number(options.viewsAllowed);
    return result;
}
}
