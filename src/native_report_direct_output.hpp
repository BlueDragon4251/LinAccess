#pragma once
#include "native_report_printer.hpp"
#include <QPrinter>
#include <functional>
#include <utility>

namespace linaccess {
// Internal injection seam for native regression tests. No environment,
// project property, VBA member, or user-facing setting can install it.
// The real runtime always enumerates installed printers when absent.
struct NativeReportOutputTestBackend {
    QString defaultPrinter;
    QStringList availablePrinters;
    std::function<void(const QString&,QPrinter&)> configurePdf;
};
inline thread_local const NativeReportOutputTestBackend* nativeReportOutputTestBackend = nullptr;
class ScopedNativeReportOutputTestBackend {
public:
    explicit ScopedNativeReportOutputTestBackend(NativeReportOutputTestBackend backend)
        : backend_(std::move(backend)), previous_(nativeReportOutputTestBackend) {
        nativeReportOutputTestBackend=&backend_;
    }
    ~ScopedNativeReportOutputTestBackend(){nativeReportOutputTestBackend=previous_;}
    ScopedNativeReportOutputTestBackend(const ScopedNativeReportOutputTestBackend&)=delete;
    ScopedNativeReportOutputTestBackend& operator=(const ScopedNativeReportOutputTestBackend&)=delete;
private:
    NativeReportOutputTestBackend backend_;
    const NativeReportOutputTestBackend* previous_{};
};
}
