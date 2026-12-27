#pragma once
#include "access_query.hpp"
#include "native_row_source_type.hpp"
#include "vba_expression.hpp"
#include "vba_runtime.hpp"
#include <QElapsedTimer>
#include <QRegularExpression>
#include <QScopeGuard>
#include <cmath>
#include <functional>

namespace linaccess {
using NativeListCallback=std::function<VbaValue(const VbaValue&,int,int,int)>;
struct NativeListCallbackData {
    AccessQueryResult result;
    QVector<int> widths;
    VbaValue id;
};

// Bounded eager materialization of a documented Access callback session.
// The caller retains the ID and invokes End on Requery or close. During
// failure, attempt End at most once instead of silently abandoning state.
inline NativeListCallbackData loadNativeListCallback(const NativeListCallback& call,int configuredColumns) {
    NativeListCallbackData data;data.id=VbaValue::empty();
    bool initialized=false,completed=false;
    const auto cleanup=qScopeGuard([&]{if(initialized&&!completed)try{(void)call(data.id,0,0,9);}catch(...){}});
    QElapsedTimer timer;timer.start();
    const auto ask=[&](int code,int row=0,int col=0){
        if(timer.hasExpired(10000))throw VbaRuntimeError(3035,"List callback time budget exceeded");
        return call(data.id,row,col,code);
    };
    const auto nonzero=[](const VbaValue& value) {
        if(value.kind==VbaValue::Kind::Null||value.kind==VbaValue::Kind::Empty)return false;
        if(value.kind!=VbaValue::Kind::Number&&value.kind!=VbaValue::Kind::Boolean)throw VbaRuntimeError(13,"List callback requires numeric result");
        return std::isfinite(value.asNumber())&&value.asNumber()!=0;
    };
    const auto integer=[](const VbaValue& value){
        if(value.kind!=VbaValue::Kind::Number)throw VbaRuntimeError(13,"List callback requires integer result");
        const auto n=value.asNumber();if(!std::isfinite(n)||std::trunc(n)!=n||n<-2147483648.0||n>2147483647.0)throw VbaRuntimeError(5,"Invalid list callback integer");
        return static_cast<int>(n);
    };
    if(configuredColumns<1||configuredColumns>32)throw VbaRuntimeError(3251,"List callback supports 1 to 32 columns");
    initialized=nonzero(ask(0));if(!initialized)throw VbaRuntimeError(3251,"List callback initialization refused");
    data.id=ask(1);if(!nonzero(data.id))throw VbaRuntimeError(3251,"List callback Open returned no ID");
    const int rowCount=integer(ask(3)),columns=integer(ask(4));
    if(rowCount<0||rowCount>1000||columns!=configuredColumns||qint64(rowCount)*columns>4000)
        throw VbaRuntimeError(3251,"List callback requires a known bounded row count and matching columns");
    for(int col=0;col<columns;++col) {
        const auto width=[&]{const auto value=ask(5,0,col);return value.kind==VbaValue::Kind::Null||value.kind==VbaValue::Kind::Empty ? -1 : integer(value);};
        const int estimate=width(),actual=width();
        if(estimate!=actual||actual<-1||actual>32767)throw VbaRuntimeError(3251,"List callback column width is not stable/supported");
        data.widths.append(actual<0?-1:qRound(actual/15.0));
        data.result.columns.append("Column"+QString::number(col+1));
        data.result.columnTypes.append(QString{});
    }
    bool askFormat=true;
    for(int row=0;row<rowCount;++row){
        QVariantList values;
        for(int col=0;col<columns;++col){
            const auto v=ask(6,row,col);QString type;QVariant cell;
            if(v.kind==VbaValue::Kind::Null) {}
            else if(v.kind==VbaValue::Kind::Text){type="TEXT";cell=QString::fromUtf8(v.text);}
            else if(v.kind==VbaValue::Kind::Boolean){type="BOOLEAN";cell=v.boolean;}
            else if(v.kind==VbaValue::Kind::Currency){type="CURRENCY_TICKS";cell=QVariant::fromValue(static_cast<qlonglong>(v.currencyUnits));}
            else if(v.kind==VbaValue::Kind::Number && std::isfinite(v.number)){
                if(v.numericType==VbaValue::NumericType::Long||v.numericType==VbaValue::NumericType::Integer||v.numericType==VbaValue::NumericType::Byte){
                    type="INTEGER4";cell=QVariant::fromValue(static_cast<qint64>(integer(v)));
                }else{type="REAL";cell=v.number;}
            }else throw VbaRuntimeError(3251,"List callback value subtype is not supported");
            auto& previous=data.result.columnTypes[col];
            if(!type.isEmpty()){if(!previous.isEmpty()&&previous!=type)throw VbaRuntimeError(3251,"Mixed list callback column types unsupported");previous=type;}
            values.append(cell);
            if(askFormat){const auto format=ask(7,row,col);if(format.kind==VbaValue::Kind::Null||format.kind==VbaValue::Kind::Empty)askFormat=false;
                else if(format.kind!=VbaValue::Kind::Number||format.number!=-1)throw VbaRuntimeError(3251,"Custom list callback cell formatting unsupported");}
        }
        data.result.rows.append(values);
    }
    for(int col=0;col<columns;++col)if(!data.result.columnTypes[col].isEmpty())data.result.types.insert(data.result.columns[col].toCaseFolded(),data.result.columnTypes[col]);
    completed=true;return data;
}
}
