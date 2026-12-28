#pragma once
#include <QMap>
#include <QRegularExpression>
#include <QSqlDatabase>
#include <QString>
#include <QVariant>
#include <optional>
namespace linaccess {
inline std::optional<QString> nativeDateDefaultSql(const QString& expression) {
    static const QRegularExpression shape(R"(^\s*=?\s*(Date|Now|Time)\s*\(\s*\)\s*$)",QRegularExpression::CaseInsensitiveOption);
    const auto match=shape.match(expression);if(match.hasMatch())return "linaccess_jet_default_"+match.captured(1).toLower()+"()";
    static const QRegularExpression offset(R"lit(^\s*=?\s*DateAdd\s*\(\s*"(yyyy|q|m|y|d|ww|w|h|n|s)"\s*,\s*([+-]?[0-9]{1,5})\s*,\s*(Date|Now|Time)\s*\(\s*\)\s*\)\s*$)lit",QRegularExpression::CaseInsensitiveOption);
    const auto parsed=offset.match(expression);
    if(parsed.hasMatch())return "linaccess_jet_default_dateadd('"+parsed.captured(1).toLower()+"',"+QString::number(parsed.captured(2).toInt())+
        ",linaccess_jet_default_"+parsed.captured(3).toLower()+"())";
    // Access date +/- whole days uses the same checked calendar offset,
    // with an independent authored expression retained in field metadata.
    static const QRegularExpression arithmetic(R"(^\s*=?\s*(Date|Now)\s*\(\s*\)\s*([+-])\s*([0-9]{1,5})\s*$)",QRegularExpression::CaseInsensitiveOption);
    const auto days=arithmetic.match(expression);if(!days.hasMatch())return {};
    const int amount=days.captured(3).toInt()*(days.captured(2)=="-"?-1:1);
    return "linaccess_jet_default_dateadd('d',"+QString::number(amount)+",linaccess_jet_default_"+days.captured(1).toLower()+"())";
}
inline std::optional<QString> nativeDateDefaultExpression(QString sql) {
    QString token;for(const auto character:sql)if(!character.isSpace())token+=character;token=token.toLower();while(token.startsWith('(')&&token.endsWith(')'))token=token.mid(1,token.size()-2);
    if(token=="linaccess_jet_default_date()")return "Date()";if(token=="linaccess_jet_default_now()")return "Now()";if(token=="linaccess_jet_default_time()")return "Time()";
    static const QRegularExpression offset(R"(^linaccess_jet_default_dateadd\('(yyyy|q|m|y|d|ww|w|h|n|s)',(-?[0-9]{1,5}),linaccess_jet_default_(date|now|time)\(\)\)$)");
    const auto parsed=offset.match(token);if(!parsed.hasMatch())return {};
    auto clock=parsed.captured(3);clock[0]=clock[0].toUpper();
    return "DateAdd(\""+parsed.captured(1)+"\","+QString::number(parsed.captured(2).toInt())+","+clock+"())";
}
// Bounded ISO/US #date#/#time# or constant DateSerial/TimeSerial; canonical SQL string.
std::optional<QString> nativeDateLiteralSql(const QString& expression);
// Evaluates only literal Date defaults and bounded owned native clock expressions.
// Never executes counter generators, VBA or an arbitrary SQL default expression.
QMap<QString,QVariant> nativeTableDateDefaults(QSqlDatabase database,const QString& table);
// Datasheet new-row/append buffers also include proven owned scalar expressions.
QMap<QString,QVariant> nativeTableCalculatedAndDateDefaults(QSqlDatabase database,const QString& table);
}
