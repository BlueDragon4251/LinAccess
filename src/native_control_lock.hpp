#pragma once
#include <QString>

namespace linaccess {
// Native Form controls with an actual read-only input adapter. Individual
// members of an option group use their group's lock, not a separately
// authored member policy. Other Access control kinds remain unsupported.
inline bool nativeFormLockableType(const QString& type) {
    return type=="TextBox" || type=="ComboBox" || type=="ListBox" ||
        type=="CheckBox" || type=="OptionButton" || type=="OptionGroup";
}
inline bool nativeFormLockableControl(const QString& type,int optionGroupIndex) {
    return nativeFormLockableType(type) && optionGroupIndex<0;
}
}
