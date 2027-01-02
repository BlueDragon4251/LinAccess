#pragma once
#include "access_format.hpp"
#include <QString>

namespace linaccess {
// Access 11 synthetic RTF evidence: a directly bound Currency field with
// no explicit mask used the regional currency display. Keep the scope to
// automatic DecimalPlaces and the report presentation path.
inline bool defaultReportCurrencyDisplay(const VbaValue& value,const QString& mask,int places,const QString& source,bool runningSum) {
    const auto bound=source.trimmed();
    return !runningSum&&mask.isEmpty()&&!bound.isEmpty()&&!bound.startsWith('=')&&places==255&&value.kind==VbaValue::Kind::Currency;
}
inline VbaValue formatNativeReportControl(const VbaValue& value,const QString& mask,int places,const QString& source,bool runningSum) {
    const auto actualMask=defaultReportCurrencyDisplay(value,mask,places,source,runningSum)?QStringLiteral("Currency"):mask;
    try {return formatAccessTableNumber(value,actualMask.toUtf8().toStdString(),places);}
    catch(const VbaRuntimeError& failure) {
        // The exact unchanged Kassenbericht design with two artificial
        // rows retained its calculated labels and Long Date text under
        // these two inapplicable report Format properties. Do not turn
        // this into general VBA Format coercion or an unknown-mask fallback.
        const bool observedMask=mask==QStringLiteral("#,##0.00 €;-#,##0.00 €")||
            mask.compare(QStringLiteral("Short Date"),Qt::CaseInsensitive)==0;
        if(observedMask&&failure.number==13&&value.kind==VbaValue::Kind::Text&&value.text.size()<=16*1024*1024) {
            const auto text=QString::fromUtf8(value.text.data(),value.text.size());
            if(text.isValidUtf16()&&!text.contains(QChar(0))&&text.toUtf8().toStdString()==value.text)return value;
        }
        throw;
    }
}
}
