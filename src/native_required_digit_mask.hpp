#pragma once
#include <QString>
#include <QStringView>

namespace linaccess {
// Access 2003 '0' means an obligatory decimal digit. No separators,
// optional characters, casing, storage flags or custom prompts here.
inline int nativeRequiredDigitMask(QStringView mask) {
    if(mask.isEmpty()||mask.size()>64)return 0;
    for(const QChar ch:mask)if(ch!=QLatin1Char('0'))return 0;
    return static_cast<int>(mask.size());
}
inline bool nativeAsciiMaskDigits(QStringView text) {
    for(const QChar ch:text)if(ch<QLatin1Char('0')||ch>QLatin1Char('9'))return false;
    return true;
}
inline bool nativeRequiredDigitMaskComplete(QStringView text,int digits) {
    return text.isEmpty()||(text.size()==digits&&nativeAsciiMaskDigits(text));
}
}
