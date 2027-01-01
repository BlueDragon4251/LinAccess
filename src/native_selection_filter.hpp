#pragma once
#include "native_find_value.hpp"
#include <QVariant>
#include <QDateTime>
#include <QTime>

namespace linaccess {
// One complete stored value in a proven field. The caller establishes the
// physical/query field name and owns any draft/selection/source checks.
inline QString nativeSelectionFilterCriterion(QString field,const QString& suppliedType,const QVariant& raw,const QString& activeCriteria={},bool exclude=false) {
    const auto type=suppliedType.toUpper();
    if(field.isEmpty()||!field.isValidUtf16()||field.contains(QChar::Null))return {};
    const auto kind=nativeFindFieldKind(type);
    if(kind==NativeFindFieldKind::Unsupported)return {};
    field.replace(']',"]]");
    const auto identifier='['+field+']';
    QString condition;
    if(raw.isNull())condition=identifier+(exclude?" IS NOT NULL":" IS NULL");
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
        } else try {
            if(kind==NativeFindFieldKind::Date) {
                if((raw.metaType().id()==QMetaType::QDateTime&&raw.toDateTime().time().msec()!=0)||
                   (raw.metaType().id()==QMetaType::QTime&&raw.toTime().msec()!=0))return {};
                const auto date=qtFieldValue(raw,type);
                if(date.kind!=VbaValue::Kind::Date)return {};
                const auto iso=sqlFieldValue(date,type).toString();
                if(iso.size()!=19)return {};
                literal="#"+iso+"#";
            } else if(kind==NativeFindFieldKind::Boolean) {
                const auto meta=raw.metaType().id();
                if(meta!=QMetaType::Bool&&meta!=QMetaType::Int&&meta!=QMetaType::LongLong)return {};
                const auto number=raw.toLongLong();if(number!=0&&number!=1&&number!=-1)return {};
                literal=number?"True":"False";
            } else if(kind==NativeFindFieldKind::Decimal||type=="CURRENCY_REAL") {
                const auto value=qtFieldValue(raw,type);
                if((kind==NativeFindFieldKind::Decimal&&value.kind!=VbaValue::Kind::Decimal)||
                   (type=="CURRENCY_REAL"&&value.kind!=VbaValue::Kind::Currency))return {};
                literal=(kind==NativeFindFieldKind::Decimal?"CDec('":"CCur('")+QString::fromStdString(value.asText())+"')";
            } else if((type=="SINGLE_REAL"||type=="DOUBLE"||type=="REAL"||type=="FLOAT")&&
                      (raw.metaType().id()==QMetaType::Double||raw.metaType().id()==QMetaType::Float)) {
                const auto number=raw.toDouble();
                if(!std::isfinite(number))return {};
                const auto value=qtFieldValue(raw,type);
                if(value.kind!=VbaValue::Kind::Number||value.number!=number)return {};
                literal=(type=="SINGLE_REAL"?"CSng(":"CDbl(")+QString::number(number,'g',std::numeric_limits<double>::max_digits10)+")";
            } else return {};
        }catch(const std::exception&){return {};}
        condition=identifier+(exclude?" <> ":" = ")+literal;
    }
    const auto combined=!activeCriteria.trimmed().isEmpty()?"("+activeCriteria+") AND ("+condition+")":condition;
    return combined.size()<=32768?combined:QString{};
}
}
