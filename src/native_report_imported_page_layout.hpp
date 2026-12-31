#pragma once
#include "native_report_printer.hpp"
#include <QPageLayout>
#include <QPageSize>
#include <QRectF>
#include <optional>

namespace linaccess {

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
