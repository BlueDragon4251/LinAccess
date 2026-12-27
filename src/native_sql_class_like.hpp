#pragma once
#include "vba_like.hpp"
#include "vba_runtime.hpp"
#include <QString>
namespace linaccess {
inline bool nativeSqlClassLike(const QString& input,const QString& pattern) {
    // Keep the existing ASCII-insensitive SQL LIKE comparison policy, not
    // a claim about a Windows Jet database's locale sort/collation order.
    if(input.size()>1000000 || pattern.size()>16384 || (!pattern.isEmpty() && input.size()>1000000/pattern.size())) throw VbaRuntimeError(3251,"Jet SQL extended LIKE exceeds its native pattern bound.");
    const auto supplementary=[](const QString& text) {for(auto ch:text) if(ch.isSurrogate()) return true;return false;};
    if(!input.isValidUtf16() || !pattern.isValidUtf16() || input.contains(QChar::Null) || pattern.contains(QChar::Null) || supplementary(input) || supplementary(pattern))
        throw VbaRuntimeError(3251,"Jet SQL extended LIKE requires bounded BMP text without NUL.");
    const auto fold=[](char16_t ch) {return ch>=u'A' && ch<=u'Z' ? static_cast<char16_t>(ch+(u'a'-u'A')) : ch;};
    return matchVbaLikePattern(input.toStdU16String(),pattern.toStdU16String(),true,[&](char16_t left,char16_t right) {
        left=fold(left);right=fold(right);return (left>right)-(left<right);
    });
}
}
