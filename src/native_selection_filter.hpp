#pragma once
#include "native_find_value.hpp"
#include <QVariant>

namespace linaccess {
// One complete stored value in a proven field. The caller establishes the
// physical/query field name and owns any draft/selection/source checks.
inline QString nativeSelectionFilterCriterion(QString field,const QString& suppliedType,const QVariant& raw,const QString& activeCriteria={}) {
    const auto type=suppliedType.toUpper();
    if(field.isEmpty()||!field.isValidUtf16()||field.contains(QChar::Null))return {};
    const auto kind=nativeFindFieldKind(type);
    if(kind==NativeFindFieldKind::Unsupported)return {};
    field.replace(']',"]]");
    const auto identifier='['+field+']';
    QString condition;
    if(raw.isNull())condition=identifier+" IS NULL";
    else {
        QString literal;
        if(kind==NativeFindFieldKind::Text&&raw.metaType().id()==QMetaType::QString) {
            auto value=raw.toString();
            if(value.size()>8192||!value.isValidUtf16()||value.contains(QChar::Null)||value.contains('\r')||value.contains('\n'))return {};
            value.replace("'","''");literal="'"+value+"'";
        } else if(type=="CURRENCY_TICKS"&&(raw.metaType().id()==QMetaType::LongLong||raw.metaType().id()==QMetaType::Int)) {
            // Give the Jet compiler the exact typed operand, not a bare
            // fractional SQL literal (which may be Double).
            literal="CCur('"+QString::fromStdString(VbaValue::currency(raw.toLongLong()).asText())+"')";
        } else if(type.contains("INT")&&(raw.metaType().id()==QMetaType::Int||raw.metaType().id()==QMetaType::LongLong)) {
            const auto number=raw.toLongLong();if(number< -2147483648LL||number>2147483647LL)return {};
            literal=QString::number(number);
        } else return {};
        condition=identifier+" = "+literal;
    }
    const auto combined=!activeCriteria.trimmed().isEmpty()?"("+activeCriteria+") AND ("+condition+")":condition;
    return combined.size()<=32768?combined:QString{};
}
}
