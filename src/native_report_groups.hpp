#pragma once
#include "vba_expression.hpp"
#include "access_format.hpp"
#include "vba_decimal.hpp"
#include <QJsonArray>
#include <QRegularExpression>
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
// Only a single, unambiguous numeric Sum([field]) is supported for a
// cumulative group footer. Ordinary non-running footer expressions are unchanged.
inline int nativeReportFooterSumColumn(const QString& expression,const QStringList& columns,const QVector<QString>& types) {
    static const QRegularExpression sum(R"(^=\s*Sum\s*\(\s*\[([^\[\]]+)\]\s*\)\s*$)",QRegularExpression::CaseInsensitiveOption);
    const auto match=sum.match(expression.trimmed());if(!match.hasMatch())return -1;
    int column=-1;for(int i=0;i<columns.size();++i)if(columns[i].compare(match.captured(1),Qt::CaseInsensitive)==0){if(column>=0)return -1;column=i;}
    static const QSet<QString> numeric{"INTEGER","INT","INTEGER1","INTEGER2","INTEGER4","REAL","DOUBLE","SINGLE_REAL","CURRENCY_REAL","CURRENCY_TICKS","DECIMAL_EXACT"};
    return column>=0 && numeric.contains(types.value(column).trimmed().toUpper())?column:-1;
}
inline QString nativeReportFooterFormat(const QJsonValue& value,const QString& expression,const QStringList& columns,const QVector<QString>& types) {
    if(value.isUndefined())return {};
    if(!value.isString())throw VbaRuntimeError(5,"Invalid report footer format");
    const auto mask=value.toString();if(mask.isEmpty())return {};
    if(mask.toUtf8().size()>1024 || !mask.isValidUtf16() || mask.contains(QChar::Null) || mask.contains('\n') || mask.contains('\r'))throw VbaRuntimeError(5,"Invalid report footer format length");
    static const QRegularExpression aggregate(R"(^=\s*(Count|Sum|Avg|Min|Max|Var|VarP|StDev|StDevP|First|Last)\s*\(\s*(?:\[([^\[\]]+)\]|(\*))\s*\)\s*$)",QRegularExpression::CaseInsensitiveOption);
    const auto match=aggregate.match(expression.trimmed());
    if(!match.hasMatch())throw VbaRuntimeError(3251,"Footer format requires a proven direct-field aggregate");
    const auto function=match.captured(1).toCaseFolded();int column=-1;
    if(!match.captured(3).isEmpty()) {
        if(function!="count")throw VbaRuntimeError(3251,"Only Count accepts all records");
    } else {
        for(int i=0;i<columns.size();++i)if(columns[i].compare(match.captured(2),Qt::CaseInsensitive)==0){
            if(column>=0)throw VbaRuntimeError(3251,"Ambiguous footer aggregate field");column=i;
        }
        if(column<0)throw VbaRuntimeError(3251,"Footer aggregate field unavailable");
    }
    const auto type=types.value(column).trimmed().toUpper();std::vector<VbaValue> samples;
    const bool selector=function=="first"||function=="last",extremum=function=="min"||function=="max";
    static const QSet<QString> numbers{"INTEGER","INT","INTEGER1","INTEGER2","INTEGER4","REAL","DOUBLE","SINGLE_REAL"};
    const bool typedNumeric=function=="sum"||extremum||selector;
    if(function=="count")samples={VbaValue::numeric(12),VbaValue::numeric(0)};
    else if(typedNumeric&&(type=="CURRENCY_TICKS"||type=="CURRENCY_REAL"))samples={VbaValue::currency(123456),VbaValue::currency(-123456),VbaValue::currency(0)};
    else if(typedNumeric&&type=="DECIMAL_EXACT")samples={decimalLiteral("12.3456"),decimalLiteral("-12.3456"),decimalLiteral("0")};
    else if(numbers.contains(type))samples={VbaValue::numeric(12.3456),VbaValue::numeric(-12.3456),VbaValue::numeric(0)};
    else if((extremum||selector)&&type.contains("DATE"))samples={VbaValue::dateSerial(45678.5),VbaValue::dateSerial(-1.25)};
    else if(selector&&(type=="BOOLEAN"||type=="YESNO"))samples={VbaValue::logical(true),VbaValue::logical(false)};
    else if(selector&&(type.contains("CHAR")||type.contains("TEXT")||type=="MEMO"||type=="CLOB"))samples={VbaValue::string("Abc"),VbaValue::string("")};
    else throw VbaRuntimeError(3251,"Footer aggregate result type unsupported");
    // Validate the actual result type, not the input type of Count or a
    // guessed numeric conversion for statistics. Runtime scope/coercion is
    // still enforced by the existing report-expression evaluator.
    for(const auto& sample:samples)(void)formatAccessValue(sample,mask.toUtf8().toStdString(),true);
    return mask;
}
struct NativeReportGroupDefinition {QString field;bool descending{},header{true};QString footer;bool repeatHeader{};int groupOn{},groupInterval{1},keepTogether{};bool footerRunningSum{};QString footerFormat;int headerForceNewPage{},footerForceNewPage{};};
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
        const auto footerRunningValue=item.value("footer_running_sum");
        if(!footerRunningValue.isUndefined() && !footerRunningValue.isBool())throw VbaRuntimeError(5,"Invalid group footer running sum setting");
        const bool footerRunning=footerRunningValue.toBool();
        if(footerRunning && nativeReportFooterSumColumn(expression,columns,types)<0)throw VbaRuntimeError(3251,"Running group footer requires Sum([numeric field])");
        const auto footerFormat=nativeReportFooterFormat(item.value("footer_format"),expression,columns,types);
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
        const auto pageBreak=[&](const char* key) {
            const auto v=item.value(key);const int n=v.isUndefined()?0:v.toInt(-1);
            if(!v.isUndefined()&&(!v.isDouble()||v.toDouble()!=n||n<0||n>3))throw VbaRuntimeError(5,"Invalid report group ForceNewPage");
            return n;
        };
        const int headerBreak=pageBreak("header_force_new_page"),footerBreak=pageBreak("footer_force_new_page");
        if((headerBreak&&!item.value("header").toBool(true))||(footerBreak&&expression.isEmpty()))throw VbaRuntimeError(5,"Group page break requires its actual header or footer");
        groups.append({field,item.value("descending").toBool(),item.value("header").toBool(true),expression,repeat,groupOn,groupInterval,keepTogether,footerRunning,footerFormat,headerBreak,footerBreak});
    }
    bool hasBreak=false,hasConflict=false;
    for(const auto& group:groups){hasBreak=hasBreak||group.headerForceNewPage||group.footerForceNewPage;hasConflict=hasConflict||group.keepTogether||group.repeatHeader;}
    if(hasBreak&&hasConflict)throw VbaRuntimeError(3251,"Group page breaks with repeating or kept-together groups are not yet supported");
    return groups;
}
}
