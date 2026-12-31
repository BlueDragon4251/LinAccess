#pragma once
#include "native_report_printer.hpp"
#include "access_form_import.hpp"
#include <QPageLayout>
#include <QPageSize>
#include <QRectF>
#include <optional>

namespace linaccess {

// A local printer/paper selection may replace the old driver settings,
// but must not silently discard item layout or scale semantics. Rendering
// still checks all report sources, controls, events and grouping rules.
inline bool importedReportPageReplacementEligible(const AccessFormLayout& layout,const AccessReportPrinterSelection& selection) {
    if(layout.kind!=AccessDocumentKind::Report||selection.kind==AccessReportPrinterKind::Unsupported||
       (!selection.legacyDriverSettings&&!selection.legacyPageSettings)||!selection.prtMip||!selection.publicDevMode)return false;
    const auto& item=*selection.prtMip;const auto& mode=*selection.publicDevMode;
    if(item.dataOnly||item.itemsAcross!=1||item.rowSpacing!=0||!mode.orientation||
       (*mode.orientation!=1&&*mode.orientation!=2)||(mode.scale&&*mode.scale!=100))return false;
    if(item.defaultSize)return true;
    if(item.itemWidth!=layout.width||item.itemHeight<=0||item.itemHeight>52500||
       !layout.reportDetailPrintBinding.trimmed().isEmpty()||!layout.reportDetailFormatBinding.trimmed().isEmpty()||
       !layout.reportGroupFormatBindings.isEmpty()||!layout.reportGroupPrintBindings.isEmpty()||
       !layout.reportPageBinding.trimmed().isEmpty()||layout.sectionCanShrink.value("Section"))return false;
    const int origin=layout.sectionOffsets.value("Section");
    for(const auto& control:layout.controls) {
        if(control.canGrow||control.canShrink)return false;
        if(control.section=="Section"&&control.visible&&control.displayWhen!=2&&
           (control.left<0||qint64(control.left)+control.width>item.itemWidth||control.top<origin||
            qint64(control.top)-origin+control.height>item.itemHeight))return false;
    }
    return true;
}

// Portable physical page geometry only. This does not establish a
// Windows driver configuration or permission to submit a print job.
inline std::optional<QPageLayout> nativeImportedReportPageLayout(const AccessReportPrinterSelection& selection) {
    if(!selection.prtMip||!selection.publicDevMode)return {};
    const auto& mip=*selection.prtMip;const auto& mode=*selection.publicDevMode;
    if(mip.dataOnly||(!mip.defaultSize&&(mip.itemWidth<=0||mip.itemHeight<=0))||mip.itemsAcross!=1||mip.rowSpacing!=0||
       !mode.orientation||(*mode.orientation!=1&&*mode.orientation!=2)||
       (mode.scale&&*mode.scale!=100))return {};
    const auto media=accessReportPortablePaperSize(mode);
    if(!media)return {};
    const QPageSize size(QSizeF(media->width()/10.0,media->height()/10.0),QPageSize::Millimeter,{},QPageSize::ExactMatch);
    if(!size.isValid())return {};
    QPageLayout result(size,*mode.orientation==2?QPageLayout::Landscape:QPageLayout::Portrait,QMarginsF(),QPageLayout::Millimeter);
    const auto mm=[](int twips){return double(twips)*25.4/1440.0;};
    if(!result.setMargins(QMarginsF(mm(mip.left),mm(mip.top),mm(mip.right),mm(mip.bottom)))||!result.isValid()||
       result.paintRect(QPageLayout::Millimeter).isEmpty())return {};
    return result;
}
}
