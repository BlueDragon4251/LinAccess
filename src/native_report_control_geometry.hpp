#pragma once
#include "access_form_import.hpp"
#include <QRect>
#include <QtMath>
#include <optional>

namespace linaccess {
// Print geometry must follow the actual TWIP endpoints rather than the
// interactive form's minimum hit-target dimensions. Only an exactly contained
// horizontal line can occupy the final pixel at the lower section boundary.
inline std::optional<QRect> nativeReportControlGeometry(const AccessFormLayout& layout,const AccessVisualControl& control) {
    if(layout.kind!=AccessDocumentKind::Report || !layout.sectionHeights.contains(control.section))return {};
    if(control.type!="Label"&&control.type!="TextBox"&&control.type!="Rectangle"&&control.type!="Line"&&control.type!="Image")return {};
    const qint64 top=layout.sectionOffsets.value(control.section),height=layout.sectionHeights.value(control.section),bottom=top+height;
    const qint64 right=qint64(control.left)+control.width,controlBottom=qint64(control.top)+control.height;
    if(control.left<0||control.width<=0||right>layout.width||control.top<top||controlBottom>bottom||height<=0)return {};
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
