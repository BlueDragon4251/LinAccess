#pragma once
#include "vba_expression.hpp"
#include "vba_calendar.hpp"
#include <QDateTime>
#include <QString>
#include <QRegularExpression>
#include <cmath>
namespace linaccess {
inline VbaValue nativeControlDefaultLiteral(QString expression) {
    expression=expression.trimmed(); if(expression.startsWith('=')) expression=expression.mid(1).trimmed();
    if(expression.compare("Null",Qt::CaseInsensitive)==0) return {};
    if(expression.compare("True",Qt::CaseInsensitive)==0 || expression.compare("Yes",Qt::CaseInsensitive)==0) return linaccess::VbaValue::logical(true);
    if(expression.compare("False",Qt::CaseInsensitive)==0 || expression.compare("No",Qt::CaseInsensitive)==0) return linaccess::VbaValue::logical(false);
    static const QRegularExpression quoted(R"literal(^"(?:[^"]|"")*"$)literal");
    static const QRegularExpression number(R"(^[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?$)");
    if(quoted.match(expression).hasMatch()) return linaccess::VbaValue::string(expression.mid(1,expression.size()-2).replace("\"\"","\"").toUtf8().toStdString());
    if(number.match(expression).hasMatch()) {
        bool valid=false; const auto value=expression.toDouble(&valid);
        if(!valid || !std::isfinite(value)) throw linaccess::VbaRuntimeError(6,"Default numeric literal overflow");
        return linaccess::VbaValue::numeric(value);
    }
    // Evaluate only the closed, side-effect-free clock/calendar subset.
    // The expression itself remains persisted; sample at initialization.
    static const QRegularExpression clock(R"(^\s*(Date|Now|Time)\s*\(\s*\)$)",QRegularExpression::CaseInsensitiveOption);
    const auto clockMatch=clock.match(expression);
    if(clockMatch.hasMatch()){
        const auto token=clockMatch.captured(1).toCaseFolded();const auto now=QDateTime::currentDateTime();
        const auto canonical=token=="date"?now.date().toString(Qt::ISODate):token=="time"?now.time().toString("HH:mm:ss"):now.toString("yyyy-MM-dd HH:mm:ss");
        return vbaDateValue(VbaValue::string(canonical.toStdString()));
    }
    static const QRegularExpression calendar(R"(^(DateSerial|TimeSerial)\s*\(\s*([+-]?[0-9]{1,5})\s*,\s*([+-]?[0-9]{1,5})\s*,\s*([+-]?[0-9]{1,5})\s*\)$)",QRegularExpression::CaseInsensitiveOption);
    const auto calendarMatch=calendar.match(expression);
    if(calendarMatch.hasMatch()){
        std::vector<VbaValue> args;
        for(int i=2;i<=4;++i)args.emplace_back(VbaValue::longInteger(calendarMatch.captured(i).toInt()));
        return vbaCalendarFunction(calendarMatch.captured(1).toCaseFolded().toStdString(),args);
    }
    if(expression.size()>255)throw VbaRuntimeError(5,"Default expression exceeds 255 characters");
    // Reuse the VBA constant scanner/isolated host. No form fields, user
    // functions, database access or other runtime services are available.
    return evaluateVbaClosedConstantExpression(expression.toUtf8().toStdString());
}
}
