#pragma once
#include "access_form_import.hpp"
#include <QRect>
#include <QtMath>
#include <optional>

namespace linaccess {
// Print geometry must follow the actual TWIP endpoints rather than the
// interactive form's minimum hit-target dimensions. Only an exactly contained
// horizontal line can occupy the final pixel at the lower section boundary.
// A zero-height report footer cannot have a printable area. A contained
// zero-height label or textbox may nonetheless be visible in the original
// design and participate in logical report calculations. Keep its actual
// source metadata, but never render the interactive minimum-sized widget.
inline bool nativeReportZeroHeightFooterControl(const AccessFormLayout& layout,const AccessVisualControl& control) {
    if(layout.kind!=AccessDocumentKind::Report||control.section!="FormFooter"||
       !layout.sectionHeights.contains(control.section)||layout.sectionHeights.value(control.section)!=0||
       (control.type!="TextBox"&&control.type!="Label")||control.height!=0||control.top!=layout.sectionOffsets.value(control.section)||
       control.left<0||control.width<=0||qint64(control.left)+control.width>layout.width||control.canGrow||control.canShrink||control.runningSum||control.hideDuplicates||
       layout.sectionCanGrow.value(control.section)||layout.sectionCanShrink.value(control.section)||layout.reportFooterForceNewPage)return false;
    return true;
}
inline std::optional<QRect> nativeReportControlGeometry(const AccessFormLayout& layout,const AccessVisualControl& control) {
    if(layout.kind!=AccessDocumentKind::Report || !layout.sectionHeights.contains(control.section))return {};
    if(control.type!="Label"&&control.type!="TextBox"&&control.type!="Rectangle"&&control.type!="Line"&&control.type!="Image"&&control.type!="ComboBox")return {};
    const qint64 top=layout.sectionOffsets.value(control.section),height=layout.sectionHeights.value(control.section),bottom=top+height;
    const qint64 right=qint64(control.left)+control.width,controlBottom=qint64(control.top)+control.height;
    // An imported label may begin one reference pixel before the left
    // report boundary. Keep that origin; the report canvas clips at zero.
    // Do not move the label or admit arbitrarily off-page controls.
    const bool leftClippedLabel=control.type=="Label"&&control.left>=-15&&control.left<0&&right>0;
    if((control.left<0&&!leftClippedLabel)||control.width<=0||right>layout.width||control.top<top||controlBottom>bottom||height<=0)return {};
    const int sectionTop=qRound(top/15.0),sectionBottom=qRound(bottom/15.0),pageRight=qRound(layout.width/15.0);
    if(sectionBottom<=sectionTop||pageRight<=0)return {};
    const int x=qMin(qRound(control.left/15.0),pageRight-1),r=qBound(x+1,qRound(right/15.0),pageRight);
    if(control.type=="Line") {
        if(control.height!=0||control.lineBorderWidth<0||control.lineBorderWidth>6||control.lineBorderStyle<0||control.lineBorderStyle>1)return {};
        const int thickness=qMax(1,qRound(control.lineBorderWidth*96.0/72.0));
        if(thickness>sectionBottom-sectionTop)return {};
        const int y=qBound(sectionTop,qRound(control.top/15.0)-thickness/2,sectionBottom-thickness);
        return QRect(x,y,r-x,thickness);
    }
    if(control.height<=0)return {};
    const int y=qMin(qRound(control.top/15.0),sectionBottom-1),b=qBound(y+1,qRound(controlBottom/15.0),sectionBottom);
    return QRect(x,y,r-x,b-y);
}
}
