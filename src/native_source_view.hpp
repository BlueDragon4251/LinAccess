#pragma once
#include "access_query.hpp"
#include "vba_runtime.hpp"
#include <QJsonObject>
#include <QJsonValue>
#include <QSqlDatabase>
#include <QStringList>
namespace linaccess {
struct NativeSourceView {QString filter,order;bool filterOn{},orderOn{};
    bool empty() const {return filter.isEmpty() && order.isEmpty() && !filterOn && !orderOn;}
    QJsonObject definition() const {return {{"version",1},{"filter",filter},{"order_by",order},{"filter_on_load",filterOn},{"order_by_on_load",orderOn}};}
};
inline NativeSourceView nativeSourceView(const QJsonValue& value) {
    if(value.isUndefined()) return {};
    const auto body=value.toObject();
    if(!value.isObject() || body.size()!=5 || body.value("version")!=QJsonValue(1) || !body.value("filter").isString() || !body.value("order_by").isString() || !body.value("filter_on_load").isBool() || !body.value("order_by_on_load").isBool())
        throw VbaRuntimeError(5,"Ungültiger gespeicherter Startfilter oder Sortierung.");
    NativeSourceView result{body.value("filter").toString().trimmed(),body.value("order_by").toString().trimmed(),body.value("filter_on_load").toBool(),body.value("order_by_on_load").toBool()};
    for(const auto& text:{result.filter,result.order}) if(text.size()>32768 || !text.isValidUtf16() || text.contains(QChar::Null) || text.contains('\n') || text.contains('\r')) throw VbaRuntimeError(5,"Startfilter und Sortierung müssen einzeilige SQL-Ausdrücke sein.");
    if((result.filterOn && result.filter.isEmpty()) || (result.orderOn && result.order.isEmpty())) throw VbaRuntimeError(5,"Aktiver Startfilter oder Sortierung darf nicht leer sein.");
    return result;
}
inline AccessQueryPlan nativeSourceViewPlan(QSqlDatabase db,const QString& source) {
    if(source.trimmed().isEmpty()) throw VbaRuntimeError(3251,"Startfilter/Sortierung braucht eine gebundene Datenquelle.");
    if(installAccessQueryViews(db)<0) throw VbaRuntimeError(3251,"Datenquellen sind beschäftigt.");
    if(db.tables(QSql::Tables).contains(source,Qt::CaseInsensitive) || db.tables(QSql::Views).contains(source,Qt::CaseInsensitive)) {auto name=source;name.replace(']',"]]");return compileAccessQuery("SELECT * FROM ["+name+"]");}
    return compileAccessQuery(source.trimmed().startsWith("SELECT",Qt::CaseInsensitive) || source.trimmed().startsWith("PARAMETERS",Qt::CaseInsensitive) ? source : accessQuerySource(db,source));
}
inline void validateNativeSourceView(QSqlDatabase db,const QString& source,const NativeSourceView& settings,bool validateInactiveFilter=true) {
    if(settings.empty()) return;
    auto plan=nativeSourceViewPlan(db,source);
    if(!plan.makeTable.isEmpty() || !plan.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive)) throw VbaRuntimeError(3251,"Startfilter/Sortierung benötigt eine Auswahlabfrage.");
    // Access 2003 stores Filter in form Design View without validating
    // the expression; it is checked when the filter is applied. Retain
    // validation of active startup filters and the separate report lane.
    if(!settings.filter.isEmpty()&&(settings.filterOn||validateInactiveFilter)) plan=filterAccessQueryPlan(db,plan,settings.filter);
    if(!settings.order.isEmpty()) plan=sortAccessQueryPlan(db,plan,settings.order,source);
    if(accessQueryColumns(db,plan).isEmpty()) throw VbaRuntimeError(3251,"Startfilter/Sortierung konnte nicht vorbereitet werden.");
}
template<class Quote> inline QStringList nativeSourceViewProperties(const NativeSourceView& settings,Quote quoted) {
    if(settings.empty()) return {};
    return {"Filter ="+quoted(settings.filter),"FilterOnLoad ="+QString::number(settings.filterOn ? -1 : 0),"OrderBy ="+quoted(settings.order),"OrderByOnLoad ="+QString::number(settings.orderOn ? -1 : 0)};
}
}
