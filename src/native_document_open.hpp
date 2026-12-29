#pragma once
#include "vba_qt_value.hpp"
#include <QString>
namespace linaccess {
struct NativeModuleOpenArguments {QString name,procedure;};
// Callers scalarize exactly once and recheck their actual execution context.
inline NativeModuleOpenArguments nativeModuleOpenArguments(const std::vector<VbaValue>& values) {
    if(values.size()>2) throw VbaRuntimeError(450,"OpenModule accepts at most two arguments");
    const auto text=[&](std::size_t index) {if(index>=values.size() || values[index].kind==VbaValue::Kind::Missing || values[index].kind==VbaValue::Kind::Empty) return QString{};if(values[index].kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"Invalid Null OpenModule argument");return QString::fromStdString(values[index].asText());};
    NativeModuleOpenArguments result{text(0),text(1)};if(result.name.isEmpty() && result.procedure.isEmpty()) throw VbaRuntimeError(5,"OpenModule requires a module or procedure name");return result;
}
struct NativeFormOpenArguments : VbaOpenFormArguments {QString namedFilter;};
inline NativeFormOpenArguments nativeFormOpenArguments(std::vector<VbaValue> values) {
    if(values.empty() || values[0].kind==VbaValue::Kind::Missing) throw VbaRuntimeError(450,"OpenForm requires a name");
    for(std::size_t index=1;index<values.size();++index) if(values[index].kind==VbaValue::Kind::Missing) values[index]=VbaValue::empty();
    QString named;
    if(values.size()>2) {
        if(values[2].kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"Invalid Null form FilterName");
        named=QString::fromStdString(values[2].asText());values[2]=VbaValue::empty();
        if(named.size()>255 || !named.isValidUtf16() || named.contains(QChar::Null))
            throw VbaRuntimeError(5,"Invalid form FilterName");
    }
    // Only the real document host can resolve the saved QueryDef. The
    // generic VbaHost parser retains its original unsupported contract.
    return {parseVbaOpenFormArguments(values),named};
}
struct NativeReportOpenArguments {QString name,where,namedFilter;std::optional<QString> openArgs;int windowMode{};bool print{};};
// The actual caller scalarizes once and rechecks its project/document context.
inline NativeReportOpenArguments nativeReportOpenArguments(const std::vector<VbaValue>& values) {
    if(values.empty() || values.size()>6 || values[0].kind==VbaValue::Kind::Missing) throw VbaRuntimeError(450,"OpenReport requires a name and up to five optional arguments");
    for(std::size_t index=0;index<values.size();++index) if(index!=5 && values[index].kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"Invalid Null OpenReport argument");
    const auto omitted=[&](std::size_t index) {return index>=values.size() || values[index].kind==VbaValue::Kind::Missing || values[index].kind==VbaValue::Kind::Empty;};
    const auto number=[&](std::size_t index,int fallback) {return omitted(index) ? fallback : static_cast<int>(coerceVbaModuleValue(values[index],"long").number);};
    NativeReportOpenArguments result;result.name=QString::fromStdString(values[0].asText());if(result.name.isEmpty()) throw VbaRuntimeError(2103,"Report name unavailable");
    const int view=number(1,0);
    if(view!=0 && view!=2) throw VbaRuntimeError(3251,"OpenReport supports normal output and preview");
    result.print=view==0;
    if(!omitted(2)) result.namedFilter=QString::fromStdString(values[2].asText());
    if(result.namedFilter.size()>255 || !result.namedFilter.isValidUtf16() || result.namedFilter.contains(QChar::Null))
        throw VbaRuntimeError(5,"Invalid report FilterName");
    if(!omitted(3)) result.where=QString::fromStdString(values[3].asText());if(result.where.size()>32768) throw VbaRuntimeError(5,"Report WhereCondition too long");
    result.windowMode=number(4,0);if(result.windowMode<0 || result.windowMode>3) throw VbaRuntimeError(3251,"Report window mode unsupported");
    if(result.print && result.windowMode!=0) throw VbaRuntimeError(3251,"Normal report output requires the normal window mode");
    if(!omitted(5) && values[5].kind!=VbaValue::Kind::Null) {if(values[5].kind!=VbaValue::Kind::Text) throw VbaRuntimeError(3251,"Report OpenArgs currently requires text or Null");(void)vbaStringCodeUnits(values[5].text);result.openArgs=QString::fromStdString(values[5].text);}
    return result;
}
}
