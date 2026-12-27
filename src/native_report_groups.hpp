#pragma once
#include "vba_expression.hpp"
#include <QJsonArray>
#include <QJsonObject>
#include <QSet>
#include <QStringList>
#include <QVector>
#include <optional>
namespace linaccess {
// Shared by the designer, stored report encoder and import/render planner.
inline bool nativeReportGroupModeSupported(QString type,int mode,int interval,std::optional<int> dateGrouping={}) {
    type=type.trimmed().toUpper();
    if(mode==0) return interval==1;
    if(interval<1) return false;
    if(mode==1) return type.contains("CHAR") || type.contains("TEXT") || type=="MEMO" || type=="CLOB";
    if(mode==9) return type=="INTEGER" || type=="INT" || type=="INTEGER1" || type=="INTEGER2" || type=="INTEGER4" || type=="SMALLINT" || type=="TINYINT"
        || type=="CURRENCY_TICKS" || type=="CURRENCY_REAL" || type=="DECIMAL_EXACT";
    if(!type.contains("DATE")) return false;
    // Access documents Sunday–Saturday weeks for explicit US DateGrouping.
    // Locale-defined weeks, biweekly origins and negative/approximate intervals
    // still require independent Access reference evidence.
    if(mode==5) return dateGrouping==0 && interval==1;
    if(mode==2 || mode==3 || mode==4 || mode==6) return interval==1;
    if(mode==7) return interval<=24 && 24%interval==0;
    if(mode==8) return interval<=60 && 60%interval==0;
    return false;
}
struct NativeReportGroupDefinition {QString field;bool descending{},header{true};QString footer;bool repeatHeader{};int groupOn{},groupInterval{1},keepTogether{};};
inline QVector<NativeReportGroupDefinition> nativeReportGroups(const QJsonValue& value,const QStringList& columns,const QVector<QString>& types={},std::optional<int> dateGrouping={}) {
    if(value.isUndefined()) return {};
    if(!value.isArray() || value.toArray().size()>10) throw VbaRuntimeError(3251,"Native report grouping requires at most ten levels");
    QVector<NativeReportGroupDefinition> groups;QSet<QString> fields;
    for(const auto& entry:value.toArray()) {
        if(!entry.isObject()) throw VbaRuntimeError(5,"Invalid native report group");const auto item=entry.toObject();
        if(!item.value("field").isString() || (item.contains("descending") && !item.value("descending").isBool())
            || (item.contains("header") && !item.value("header").isBool()) || (item.contains("footer_expression") && !item.value("footer_expression").isString()) || (item.contains("repeat_header") && !item.value("repeat_header").isBool())) throw VbaRuntimeError(5,"Invalid native report group properties");
        QString field;int position=-1;for(const auto& candidate:columns) if(candidate.compare(item.value("field").toString(),Qt::CaseInsensitive)==0) {if(!field.isEmpty()) throw VbaRuntimeError(5,"Ambiguous native report group field");field=candidate;position=columns.indexOf(candidate);}
        const auto type=types.value(position).toUpper();if(type=="BLOB" || type.contains("BINARY")) throw VbaRuntimeError(3251,"Binary report group keys are unsupported");
        if(field.isEmpty()) throw VbaRuntimeError(3265,"Native report group field is not in the source");
        if(field.contains(']') || field.contains('\n') || field.contains('\r') || field.contains(QChar(0))) throw VbaRuntimeError(3251,"Native report group field identifier unsupported");
        if(fields.contains(field.toCaseFolded())) throw VbaRuntimeError(5,"Duplicate native report group field");fields.insert(field.toCaseFolded());
        const auto expression=item.value("footer_expression").toString().trimmed();
        if((!expression.isEmpty() && !expression.startsWith('=')) || expression.size()>32768 || expression.contains('\n') || expression.contains('\r') || expression.contains(QChar(0))) throw VbaRuntimeError(5,"Group footer calculation must be a single expression starting with equals");
        const bool repeat=item.value("repeat_header").toBool();if(repeat && !item.value("header").toBool(true)) throw VbaRuntimeError(5,"Repeating group header requires a header");
        const auto onValue=item.value("group_on"),intervalValue=item.value("group_interval");
        const int groupOn=onValue.isUndefined()?0:onValue.toInt(-1);
        const int groupInterval=intervalValue.isUndefined()?1:intervalValue.toInt(-1);
        if((!onValue.isUndefined() && (!onValue.isDouble() || onValue.toDouble()!=groupOn)) ||
            (!intervalValue.isUndefined() && (!intervalValue.isDouble() || intervalValue.toDouble()!=groupInterval)))
            throw VbaRuntimeError(5,"Invalid native report grouping mode or interval");
        if(!nativeReportGroupModeSupported(type,groupOn,groupInterval,dateGrouping)) throw VbaRuntimeError(3251,"Grouping mode or interval unsupported for this field type");
        const auto keepValue=item.value("keep_together");
        const int keepTogether=keepValue.isUndefined()?0:keepValue.toInt(-1);
        if(!keepValue.isUndefined() && (!keepValue.isDouble() || keepValue.toDouble()!=keepTogether || keepTogether<0 || keepTogether>2))
            throw VbaRuntimeError(5,"Invalid report group KeepTogether setting");
        if((groupOn || keepTogether) && !item.value("header").toBool(true) && expression.isEmpty()) throw VbaRuntimeError(5,"Grouping mode or KeepTogether requires a group header or footer");
        groups.append({field,item.value("descending").toBool(),item.value("header").toBool(true),expression,repeat,groupOn,groupInterval,keepTogether});
    }
    return groups;
}
}
