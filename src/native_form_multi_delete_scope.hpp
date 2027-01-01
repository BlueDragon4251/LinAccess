#pragma once

#include "access_form_import.hpp"

namespace linaccess {

// The grouped direct-table path does not emulate per-record VBA
// callbacks yet. It is restricted to forms without bound callbacks.
inline bool nativeFormRangeEventFree(const AccessFormLayout& layout,bool ignoreUnboundButtons) {
    for(const auto& binding:layout.events)
        if(!binding.trimmed().isEmpty())return false;
    for(const auto& c:layout.controls) {
        // Unbound command buttons are absent from the datasheet; their
        // callbacks cannot be invoked by a header/cell selection.
        if(ignoreUnboundButtons&&c.type=="CommandButton"&&c.controlSource.trimmed().isEmpty())continue;
        for(const auto* binding:{&c.onClick,&c.onChange,&c.onUndo,&c.onDirty,&c.onGotFocus,&c.onLostFocus,
            &c.onExit,&c.onEnter,&c.onNotInList,&c.afterUpdate,&c.beforeUpdate,&c.onDblClick,
            &c.onKeyDown,&c.onKeyPress,&c.onKeyUp,&c.onMouseDown,&c.onMouseUp,&c.onMouseMove})
            if(!binding->trimmed().isEmpty())return false;
    }
    return true;
}
inline bool nativeFormMultiDeleteEventFree(const AccessFormLayout& layout) {
    return nativeFormRangeEventFree(layout,false);
}
inline bool nativeFormColumnRangeEventFree(const AccessFormLayout& layout) {
    return nativeFormRangeEventFree(layout,true);
}
}
