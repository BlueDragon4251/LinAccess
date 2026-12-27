#pragma once
#include "access_form_import.hpp"
#include "native_column_widths.hpp"
namespace linaccess {
// Access 2003 automatically enables LimitToList for an ordinal binding
// or a bound column other than the first visible one.
inline bool nativeComboLimitToList(const AccessVisualControl& control) {
    if(control.limitToList||control.boundColumn==0)return true;
    const auto widths=nativeColumnWidths(control.columnWidths);
    int display=0;for(int column=0;column<control.columnCount;++column)
        if(widths.value(column,-1)!=0){display=column;break;}
    return control.boundColumn!=display+1;
}
}
