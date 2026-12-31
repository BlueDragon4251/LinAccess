#pragma once
#include <QString>
#include <QStringView>

namespace linaccess {
// Access 2003 '0' is obligatory, '9' optional. Only a contiguous
// required prefix followed by an optional digit suffix is admitted:
// blank optional positions can be omitted without shifting required
// positions. No separators, embedded spaces, storage flags or prompts.
inline int nativeRequiredDigitMask(QStringView mask) {
    if(mask.isEmpty()||mask.size()>64)return 0;
    int required=0;bool optional=false;
    for(const QChar ch:mask) {
        if(ch==QLatin1Char('9'))optional=true;
        else if(ch==QLatin1Char('0')&&!optional)++required;
        else return 0;
    }
    return required;
}
inline bool nativeAsciiMaskDigits(QStringView text) {
    for(const QChar ch:text)if(ch<QLatin1Char('0')||ch>QLatin1Char('9'))return false;
    return true;
}
inline bool nativeRequiredDigitMaskComplete(QStringView text,int required,int capacity) {
    return text.isEmpty()||(text.size()>=required&&text.size()<=capacity&&nativeAsciiMaskDigits(text));
}
}
