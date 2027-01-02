#pragma once
#include "access_form_import.hpp"
#include "native_conditional_format.hpp"
#include <QCryptographicHash>
#include <QJsonArray>
#include <QJsonDocument>
#include <QJsonObject>
#include <QMap>
#include <QSet>
#include <QRegularExpression>
#include <algorithm>
#include <cmath>

namespace linaccess {
// Native authoring metadata, deliberately distinct from an imported
// Access ConditionalFormat binary or an Access 11 reference observation.
using NativeConditionalDesign=QMap<QString,std::vector<NativeConditionalRule>>;
inline constexpr char nativeConditionalDesignMarker[]="\n    LinAccessNativeConditionalDesign = ";
inline constexpr char nativeReportConditionalDesignMarker[]="\n    LinAccessNativeReportConditionalDesign = ";

// Only the fixed-detail, proved fixed group-band and report-total rendering lanes.
struct NativeConditionalAggregate {
    QString field;
    bool count{},allRecords{};
};
inline std::optional<NativeConditionalAggregate> nativeConditionalAggregate(const QString& source) {
    static const QRegularExpression aggregate(R"AGG(^=\s*(Sum|Count)\s*\(\s*\[([^\[\]]+)\]\s*\)\s*$)AGG",QRegularExpression::CaseInsensitiveOption);
    static const QRegularExpression countAll(R"AGG(^=\s*Count\s*\(\s*\*\s*\)\s*$)AGG",QRegularExpression::CaseInsensitiveOption);
    if(countAll.match(source.trimmed()).hasMatch())return NativeConditionalAggregate{{},true,true};
    const auto match=aggregate.match(source.trimmed());
    if(!match.hasMatch())return {};
    return NativeConditionalAggregate{match.captured(2),match.captured(1).compare("Count",Qt::CaseInsensitive)==0,false};
}
inline const AccessReportGroupSection* nativeConditionalGroupBand(const AccessFormLayout& layout,const AccessVisualControl& control) {
    const AccessReportGroupSection* found=nullptr;
    for(const auto& section:layout.reportGroupSections)if(section.section==control.section&&section.levelProven){
        if(found||section.level<0)return nullptr;found=&section;
    }
    return found;
}
inline bool nativeConditionalReportTarget(const AccessFormLayout& layout,const AccessVisualControl& control) {
    if(control.type!="TextBox"||control.runningSum||!control.visible||control.displayWhen==2||layout.sectionCanGrow.value(control.section)||layout.sectionCanShrink.value(control.section))return false;
    if(control.section=="Section")return true;
    const auto* band=nativeConditionalGroupBand(layout,control);
    if(band&&band->header){const auto source=control.controlSource.trimmed();return !source.isEmpty()&&!source.startsWith('=');}
    return (control.section=="FormFooter"||(band&&!band->header))&&nativeConditionalAggregate(control.controlSource).has_value();
}
inline bool nativeConditionalReportReference(const AccessFormLayout& layout,const AccessVisualControl& target,const AccessVisualControl& reference) {
    if(reference.section==target.section)return nativeConditionalReportTarget(layout,reference);
    const auto* footer=nativeConditionalGroupBand(layout,target);const auto* header=nativeConditionalGroupBand(layout,reference);
    const auto source=reference.controlSource.trimmed();
    return footer&&!footer->header&&header&&header->header&&footer->level==header->level&&reference.type=="TextBox"&&!reference.runningSum&&!source.isEmpty()&&!source.startsWith('=');
}

inline NativeConditionalDesign nativeConditionalDesign(const QJsonValue& value,const AccessFormLayout& layout,bool report=false) {
    if(value.isUndefined())return {};
    if(!value.isObject()||value.toObject().size()>255)throw VbaRuntimeError(5,"Invalid native conditional-format design");
    const auto body=value.toObject();
    if(body.isEmpty())return {};
    if(report?layout.kind!=AccessDocumentKind::Report:(layout.kind!=AccessDocumentKind::Form||layout.defaultView!=0||layout.viewsAllowed==2))
        throw VbaRuntimeError(3251,"Native conditional design requires supported Form View or fixed report detail");
    const auto control=[&](const QString& name)->const AccessVisualControl*{
        const AccessVisualControl* found=nullptr;
        for(const auto& item:layout.controls)if(item.name.compare(name,Qt::CaseInsensitive)==0){
            if(found)throw VbaRuntimeError(5,"Ambiguous conditional design control");
            found=&item;
        }
        if(!found||(found->type!="TextBox"&&!(!report&&found->type=="ComboBox"&&!found->controlSource.trimmed().isEmpty()&&!found->controlSource.trimmed().startsWith('=')))||(!report&&found->section!="Section")||found->tabPageIndex>=0||found->optionGroupIndex>=0||(report&&found->runningSum))
            throw VbaRuntimeError(3251,"Conditional design requires a supported standalone textbox or bound lookup");
        return found;
    };
    const auto integer=[](const QJsonValue& input,int lower,int upper){
        const auto n=input.toDouble(-1);
        if(!input.isDouble()||!std::isfinite(n)||std::trunc(n)!=n||n<lower||n>upper)
            throw VbaRuntimeError(5,"Invalid conditional design numeric property");
        return static_cast<int>(n);
    };
    const auto boolean=[](const QJsonValue& input){
        if(!input.isBool())throw VbaRuntimeError(13,"Conditional design style requires Boolean");
        return input.toBool();
    };
    const auto expression=[](const QJsonValue& input){
        const auto text=input.toString();
        if(!input.isString()||text.isEmpty()||text.size()>512||!text.isValidUtf16()||text.contains(QChar(0))||text.contains('\n')||text.contains('\r'))
            throw VbaRuntimeError(5,"Invalid conditional design expression text");
        return VbaValue::string(text.toUtf8().toStdString());
    };
    static const QSet<QString> keys{"type","operator","expression1","expression2","font_bold","font_italic","font_underline","fore_color","back_color"};
    NativeConditionalDesign result;
    for(auto at=body.begin();at!=body.end();++at){
        const auto target=control(at.key());
        if((report&&!nativeConditionalReportTarget(layout,*target))||target->name!=at.key()||target->backStyle!=1||target->conditionalFormatSeen||!at.value().isArray()||at.value().toArray().isEmpty()||at.value().toArray().size()>3)
            throw VbaRuntimeError(3251,"Invalid conditional design target or rule count");
        const auto key=target->name.toCaseFolded();if(result.contains(key))throw VbaRuntimeError(5,"Duplicate conditional design target");
        std::vector<NativeConditionalRule> rules;
        for(const auto& entry:at.value().toArray()){
            if(!entry.isObject())throw VbaRuntimeError(5,"Conditional design rule requires object");
            const auto rule=entry.toObject();
            for(auto p=rule.begin();p!=rule.end();++p)if(!keys.contains(p.key()))throw VbaRuntimeError(3251,"Unsupported conditional design property");
            const auto type=integer(rule.value("type"),0,2);
            const NativeConditionalStyle style{boolean(rule.value("font_bold")),boolean(rule.value("font_italic")),boolean(rule.value("font_underline")),
                integer(rule.value("fore_color"),0,0xffffff),integer(rule.value("back_color"),0,0xffffff)};
            NativeConditionalRule parsed;
            if(type==2){
                if(report)throw VbaRuntimeError(3251,"Report conditions do not use input focus");
                if(rule.contains("operator")||rule.contains("expression1")||rule.contains("expression2"))throw VbaRuntimeError(5,"Focus condition has no operands");
                parsed=nativeConditionalFocus(style);
            }else if(type==1){
                const auto first=expression(rule.value("expression1"));
                if(rule.contains("operator")||rule.contains("expression2"))throw VbaRuntimeError(5,"Expression condition does not use a comparison operator");
                parsed=nativeConditionalExpression(first,style);
                const auto* reference=control(QString::fromUtf8(parsed.expressionControl));
                if(report&&!nativeConditionalReportReference(layout,*target,*reference))throw VbaRuntimeError(3251,"Unsupported report conditional band reference");
            }else{
                const auto first=expression(rule.value("expression1"));
                const auto op=integer(rule.value("operator"),0,7);const bool two=op==0||op==1;
                if(two!=rule.contains("expression2"))throw VbaRuntimeError(450,"Conditional design comparison argument count");
                parsed=nativeConditionalRule(op,first,two?std::optional<VbaValue>(expression(rule.value("expression2"))):std::nullopt,style);
            }
            if(report&&target->section!="Section"&&parsed.textComparison()){
                const auto* operand=type==1?control(QString::fromUtf8(parsed.expressionControl)):target;
                const auto* band=nativeConditionalGroupBand(layout,*operand);
                if(!band||!band->header)throw VbaRuntimeError(3251,"Text group conditions require a proved header field");
            }
            rules.push_back(std::move(parsed));
        }
        result.insert(key,std::move(rules));
    }
    return result;
}
inline QByteArray nativeConditionalDesignRevision(const QJsonObject& value) {
    return QCryptographicHash::hash(QJsonDocument(value).toJson(QJsonDocument::Compact),QCryptographicHash::Sha256).toHex();
}
}
