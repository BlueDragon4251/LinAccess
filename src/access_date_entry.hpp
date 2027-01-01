#pragma once
#include <QDate>
#include <QTime>
#include <QLocale>
#include <QRegularExpression>
#include <QSet>
#include <QStringList>
#include <optional>

namespace linaccess {
// Numeric regional Short Date entry is a UI conversion, not the physical
// date codec. Restrict it to unambiguous numeric locale patterns.
struct NumericShortDateLayout {
    QStringList tokens;
    QString separator;
    bool yearLast() const {return tokens.size()==3&&tokens[2].startsWith('y');}
    QString display(const QDate& date) const {
        QStringList parts;
        for(const auto& token:tokens) {
            const int n=token[0]=='d'?date.day():token[0]=='M'?date.month():date.year()%100;
            parts.append(QString::number(n).rightJustified(2,'0'));
        }
        return parts.join(separator);
    }
};
inline std::optional<NumericShortDateLayout> numericShortDateLayout(const QLocale& locale) {
    static const QRegularExpression datePattern(R"(^([dMy]{1,4})([./-])([dMy]{1,4})([./-])([dMy]{1,4})$)");
    const auto pattern=datePattern.match(locale.dateFormat(QLocale::ShortFormat));
    if(!pattern.hasMatch()||pattern.captured(2)!=pattern.captured(4))return {};
    const QStringList tokens{pattern.captured(1),pattern.captured(3),pattern.captured(5)};
    QSet<QChar> seen;
    for(const auto& token:tokens) {
        const auto kind=token[0];
        if(seen.contains(kind)||token!=QString(token.size(),kind))return {};
        if(kind=='y'?(token.size()!=2&&token.size()!=4):token.size()>2)return {};
        seen.insert(kind);
    }
    return NumericShortDateLayout{tokens,pattern.captured(2)};
}
inline std::optional<QString> numericShortDateEntry(const QString& input,const QLocale& locale,bool twoDigitYear=false) {
    static const QRegularExpression digits(R"(^[0-9]+$)");
    const auto layout=numericShortDateLayout(locale);
    if(!layout||(twoDigitYear&&!layout->yearLast()))return {};
    const auto parts=input.trimmed().split(layout->separator);
    if(parts.size()!=3)return {};
    int day=0,month=0,year=0;
    for(int i=0;i<3;++i) {
        const auto kind=layout->tokens[i][0];const auto part=parts[i];
        if(!digits.match(part).hasMatch())return {};
        if(kind=='y') {
            if(part.size()!=2&&(twoDigitYear||part.size()!=4))return {};
            year=part.toInt();if(part.size()==2)year+=year<30?2000:1900;
        } else {
            if(part.size()>2)return {};
            if(kind=='d')day=part.toInt();else month=part.toInt();
        }
    }
    const QDate date(year,month,day);
    if(year<100||!date.isValid())return {};
    return date.toString(Qt::ISODate);
}
// A numeric regional date followed by a 24-hour time remains a user
// entry conversion. Keep the date-order/pivot proof from Short Date
// and validate the time independently before emitting canonical text.
inline std::optional<QString> numericRegionalDateTimeEntry(const QString& input,const QLocale& locale) {
    static const QRegularExpression pattern(R"(^(.+?)\s+([0-9]{1,2}):([0-9]{2})(?::([0-9]{2}))?$)");
    const auto match=pattern.match(input.trimmed());
    if(!match.hasMatch())return {};
    const auto date=numericShortDateEntry(match.captured(1),locale);
    const QTime time(match.captured(2).toInt(),match.captured(3).toInt(),match.captured(4).isEmpty()?0:match.captured(4).toInt());
    if(!date||!time.isValid())return {};
    return *date+' '+time.toString("HH:mm:ss");
}
}
