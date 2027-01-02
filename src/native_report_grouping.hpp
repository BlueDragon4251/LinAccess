#pragma once
#include "access_form_import.hpp"
#include "vba_qt_value.hpp"
#include "vba_decimal.hpp"
#include "vba_calendar.hpp"
#include "native_report_groups.hpp"
#include "native_utf.hpp"
#include <chrono>
#include <QSet>
#include <algorithm>
#include <cmath>
#include <numeric>
#include <optional>
namespace linaccess {
struct NativeReportGroupPlan {
    struct Level {int column{};bool descending{};QString header,footer;bool repeatHeader{};int groupOn{},groupInterval{1},keepTogether{};};
    QVector<Level> levels;
    QVector<int> order;
    QVector<QVector<QPair<int,int>>> ranges; // Sorted row, half-open scope per level.
};
inline int nativeReportGroupCompare(const VbaValue& a,const VbaValue& b) {
    if(a.kind==VbaValue::Kind::Null || b.kind==VbaValue::Kind::Null)
        return a.kind==b.kind ? 0 : a.kind==VbaValue::Kind::Null ? -1 : 1;
    if(a.kind!=b.kind) throw VbaRuntimeError(3251,"Mixed report group key types are unsupported");
    if(a.kind==VbaValue::Kind::Text) return QString::compare(QString::fromStdString(a.text),QString::fromStdString(b.text),Qt::CaseInsensitive);
    if(a.kind==VbaValue::Kind::Currency) return (a.currencyUnits>b.currencyUnits)-(a.currencyUnits<b.currencyUnits);
    if(a.kind==VbaValue::Kind::Decimal) return decimalCompare(a,b);
    if(a.kind==VbaValue::Kind::Date) {
        if(!std::isfinite(a.number) || !std::isfinite(b.number))
            throw VbaRuntimeError(3251,"Non-finite report Date group key");
        return compareVbaDateSerials(a.number,b.number);
    }
    if(a.kind==VbaValue::Kind::Number || a.kind==VbaValue::Kind::Boolean) {
        const auto x=a.asNumber(),y=b.asNumber();if(!std::isfinite(x) || !std::isfinite(y)) throw VbaRuntimeError(3251,"Non-finite report group key");return (x>y)-(x<y);
    }
    throw VbaRuntimeError(3251,"Report group key type unsupported");
}
inline VbaValue nativeReportGroupKey(const VbaValue& value,int mode,int interval,std::optional<int> dateGrouping={}) {
    if(!mode || value.kind==VbaValue::Kind::Null) return value;
    if(interval<1) throw VbaRuntimeError(5,"Invalid report group interval");
    if(mode==1) {
        if(value.kind!=VbaValue::Kind::Text) throw VbaRuntimeError(3251,"Prefix grouping requires text values");
        auto prefix=nativeUtf16(value.text);
        if(prefix.size()>static_cast<std::size_t>(interval)) prefix.resize(interval);
        // Reject an unrepresentable split surrogate rather than silently
        // generating the same replacement character for different keys.
        return VbaValue::string(nativeUtf8(prefix));
    }
    if(mode==9) {
        if(value.kind==VbaValue::Kind::Currency) {
            if(value.currencyUnits<0) throw VbaRuntimeError(3251,"Negative report intervals require Access reference verification");
            return decimalLiteral(std::to_string(value.currencyUnits/(static_cast<std::int64_t>(interval)*10000)));
        }
        if(value.kind==VbaValue::Kind::Decimal) return decimalNonnegativeIntervalKey(value,interval);
        if(value.kind!=VbaValue::Kind::Number || !std::isfinite(value.number) || value.number<0
            || std::trunc(value.number)!=value.number || value.number>9007199254740992.0)
            throw VbaRuntimeError(3251,"Numeric interval requires a nonnegative exact integer, Currency or Decimal");
        return decimalLiteral(std::to_string(static_cast<std::uint64_t>(value.number)/static_cast<unsigned>(interval)));
    }
    if(value.kind!=VbaValue::Kind::Date) throw VbaRuntimeError(3251,"Calendar grouping requires Date values");
    (void)VbaValue::dateSerial(value.number);
    // Automation Date's negative fractional part is a positive time of day.
    const auto whole=std::trunc(value.number);
    const auto day=static_cast<int>(whole);
    const auto civil=std::chrono::sys_days(std::chrono::year(1899)/12/30)+std::chrono::days(day);
    const auto parts=std::chrono::year_month_day(civil);
    const int year=int(parts.year()),month=int(unsigned(parts.month()));
    // qtFieldValue accepts whole-second dates; use the same second boundary
    // as vbaDateText to suppress floating-point errors at exact minutes.
    const int seconds=std::min(86399,static_cast<int>(std::floor(std::abs(value.number-whole)*86400.0+0.00005)));
    switch(mode) {
    case 2:return VbaValue::numeric(year);
    case 3:return VbaValue::numeric(year*4+(month-1)/3);
    case 4:return VbaValue::numeric(year*12+month-1);
    case 5: {
        if(dateGrouping!=0 || interval!=1) throw VbaRuntimeError(3251,"Week grouping requires explicit US DateGrouping and interval one");
        const auto offset=std::chrono::weekday(civil).c_encoding();const auto sunday=civil-std::chrono::days(offset);
        // The documented Sunday-Saturday rule fixes within-year boundaries.
        // The first-week-of-year interaction across years needs a real oracle.
        if(std::chrono::year_month_day(sunday).year()!=parts.year() || std::chrono::year_month_day(sunday+std::chrono::days(6)).year()!=parts.year()) throw VbaRuntimeError(3251,"Cross-year week grouping is not yet verified");
        return VbaValue::numeric(day-static_cast<int>(offset));
    }
    case 6:return VbaValue::numeric(day);
    case 7:return VbaValue::numeric(static_cast<double>(day)*24+seconds/3600/interval*interval);
    case 8:return VbaValue::numeric(static_cast<double>(day)*1440+seconds/60/interval*interval);
    default:throw VbaRuntimeError(3251,"Unsupported report grouping mode");
    }
}
// An explicit sorting level with no band can use its raw field key.
// Access 2003's sorting/grouping properties require a header or footer
// to set non-default GroupOn, GroupInterval or KeepTogether. Where no
// band exists and every other band has a proven level link, these are
// operational sort settings, not recovered source property values.
inline bool nativeReportSortOnlyLevel(const AccessFormLayout& layout,int index) {
    if(index<0||index>=layout.reportGroups.size())return false;
    const auto& group=layout.reportGroups[index];
    if(!group.controlSource||group.controlSource->trimmed().isEmpty()||!group.sortOrder||
       group.groupHeader.value_or(false)||group.groupFooter.value_or(false)||
       (group.groupOn&&*group.groupOn!=0)||(group.groupInterval&&*group.groupInterval!=1)||(group.keepTogether&&*group.keepTogether!=0))return false;
    for(const auto& band:layout.reportGroupSections)if(!band.levelProven||band.level==index||band.level<0||band.level>=layout.reportGroups.size())return false;
    return true;
}
inline std::optional<NativeReportGroupPlan> nativeReportGrouping(const AccessFormLayout& layout,const QStringList& columns,
    const QMap<QString,QString>& types,const QVector<QVariantList>& rows,const QVector<QString>& columnTypes={}) {
    NativeReportGroupPlan plan;bool inactive=false;QSet<QString> sections;
    for(int index=0;index<layout.reportGroups.size();++index) {
        const auto& source=layout.reportGroups[index];const auto expression=source.controlSource.value_or(QString()).trimmed();
        if(expression.isEmpty()) {if(source.groupHeader.value_or(false) || source.groupFooter.value_or(false)) return {};inactive=true;continue;}
        // The narrow sort-only case needs no grouping interval or
        // pagination property. All real grouped bands still require
        // complete source evidence. Do not modify imported metadata.
        const bool sortOnly=nativeReportSortOnlyLevel(layout,index);
        if(inactive||!source.sortOrder||(!sortOnly&&(!source.groupHeader||!source.groupFooter||!source.groupOn||!source.groupInterval||!source.keepTogether)))return {};
        const bool header=source.groupHeader.value_or(false),footer=source.groupFooter.value_or(false);
        const int groupOn=source.groupOn.value_or(0),groupInterval=source.groupInterval.value_or(1),keepTogether=source.keepTogether.value_or(0);
        if(keepTogether<0||keepTogether>2)return {};
        auto field=expression;if(field.startsWith('[') && field.endsWith(']')) {field=field.mid(1,field.size()-2);field.replace("]]","]");}
        int column=-1;for(int i=0;i<columns.size();++i) if(columns[i].compare(field,Qt::CaseInsensitive)==0) {if(column>=0) return {};column=i;}
        if(column<0) return {};
        // The runtime type map intentionally carries only special conversion
        // types; prepared per-position metadata also proves ordinary Text.
        const auto type=columnTypes.value(column,types.value(columns[column].toCaseFolded())).toUpper();if(type=="BLOB" || type.contains("BINARY")) return {};
        if(!nativeReportGroupModeSupported(type,groupOn,groupInterval,layout.reportDateGrouping) ||
            ((groupOn||keepTogether)&&!header&&!footer))return {};
        NativeReportGroupPlan::Level level{column,*source.sortOrder,{},{},false,groupOn,groupInterval,keepTogether};
        for(const auto& band:layout.reportGroupSections) if(band.level==index) {
            if(!band.levelProven) return {};
            auto& target=band.header ? level.header : level.footer;
            if(!target.isEmpty() || !layout.sectionHeights.contains(band.section)) return {};
            if(band.header && band.repeatHeader) {
                // A repeated native header shows the representative group key.
                // Arbitrary row-dependent imported header expressions need an oracle.
                for(const auto& control:layout.controls) if(control.section==band.section && control.type=="TextBox") {
                    auto field=control.controlSource.trimmed();if(field.startsWith('[') && field.endsWith(']')) field=field.mid(1,field.size()-2);
                    if(field.compare(columns[column],Qt::CaseInsensitive)!=0 || control.runningSum || control.canGrow) return {};
                }
                level.repeatHeader=true;
            }
            target=band.section;sections.insert(band.section);
        }
        if(header!=!level.header.isEmpty()||footer!=!level.footer.isEmpty())return {};
        plan.levels.append(level);
    }
    if(sections.size()!=layout.reportGroupSections.size()) return {};
    bool hasBreak=false,hasConflict=layout.detailForceNewPage!=0;
    for(const auto& band:layout.reportGroupSections){
        if(band.forceNewPage<0||band.forceNewPage>3||(band.forceNewPage&&(layout.sectionHeights.value(band.section)<=0||!layout.sectionVisible.value(band.section,true)||layout.sectionDisplayWhen.value(band.section)==2)))return {};
        hasBreak=hasBreak||band.forceNewPage;hasConflict=hasConflict||band.repeatHeader;
    }
    for(const auto& level:plan.levels)hasConflict=hasConflict||level.keepTogether;
    // Keep/repeat/detail-break precedence needs an independent Access
    // oracle. Refuse rather than silently ignoring any requested setting.
    if(hasBreak&&hasConflict)return {};
    if(plan.levels.isEmpty()) return plan;
    if(rows.size()>1000000/plan.levels.size()) throw VbaRuntimeError(3251,"Report group key bound exceeded");
    QVector<QVector<VbaValue>> keys;keys.reserve(rows.size());qsizetype textBytes=0;
    for(const auto& row:rows) {
        QVector<VbaValue> key;key.reserve(plan.levels.size());
        for(const auto& level:plan.levels) {
            if(level.column>=row.size()) return {};
            const auto mapped=types.value(columns[level.column].toCaseFolded()).toUpper();
            const auto proven=columnTypes.value(level.column,mapped).toUpper();
            const auto& cell=row[level.column];const auto storage=cell.metaType().id();
            if(storage==QMetaType::QByteArray && (proven!="DECIMAL_EXACT" || mapped!="DECIMAL_EXACT")) return {};
            if(level.groupOn==9 && !cell.isNull() && proven.contains("INT") &&
                storage!=QMetaType::Int && storage!=QMetaType::LongLong && storage!=QMetaType::UInt && storage!=QMetaType::ULongLong)
                throw VbaRuntimeError(13,"Integer interval requires actual integral storage");
            if(level.groupOn==9 && (proven=="DECIMAL_EXACT" || proven.startsWith("CURRENCY_")) && mapped!=proven)
                throw VbaRuntimeError(3251,"Exact report interval type is ambiguous");
            auto value=qtFieldValue(cell,mapped);
            if(value.kind==VbaValue::Kind::Text) {textBytes+=value.text.size();if(textBytes>16*1024*1024) throw VbaRuntimeError(3251,"Report group text bound exceeded");}
            value=nativeReportGroupKey(value,level.groupOn,level.groupInterval,layout.reportDateGrouping);
            (void)nativeReportGroupCompare(value,value);key.append(std::move(value));
        }
        keys.append(std::move(key));
    }
    plan.order.resize(rows.size());std::iota(plan.order.begin(),plan.order.end(),0);
    std::stable_sort(plan.order.begin(),plan.order.end(),[&](int a,int b) {
        for(int i=0;i<plan.levels.size();++i) {const auto order=nativeReportGroupCompare(keys[a][i],keys[b][i]);if(order) return plan.levels[i].descending ? order>0 : order<0;}return false;
    });
    plan.ranges.resize(plan.levels.size());
    for(int level=0;level<plan.levels.size();++level) {
        auto& ranges=plan.ranges[level];ranges.resize(rows.size());int begin=0;
        for(int position=1;position<=rows.size();++position) {
            bool changed=position==rows.size();
            if(!changed) for(int key=0;key<=level;++key) if(nativeReportGroupCompare(keys[plan.order[position-1]][key],keys[plan.order[position]][key])) {changed=true;break;}
            if(changed) {for(int row=begin;row<position;++row) ranges[row]={begin,position};begin=position;}
        }
    }
    return plan;
}
}
