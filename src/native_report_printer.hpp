#pragma once
#include <QByteArray>
#include <QString>
#include <QStringList>
#include <optional>
#include <QMetaType>
#include "native_report_legacy_paper.hpp"

namespace linaccess {
enum class AccessReportPrinterKind { Default, Named, Unsupported };
struct AccessReportPrinterSelection {
    AccessReportPrinterKind kind{AccessReportPrinterKind::Unsupported};
    QString device;
    bool legacyDriverSettings{},legacyPageSettings{};
    std::optional<AccessReportPrtMip> prtMip;
    std::optional<AccessReportPublicDevMode> publicDevMode;
};

// Read only a report-root Access 11 ANSI DEVNAMES block. The returned
// target is a routing identity, not proof of printer driver or page setup.
// Malformed or ambiguous metadata is never interpreted as default.
inline AccessReportPrinterSelection decodeAccessReportDevNames(const QByteArray& bytes) {
    using Kind=AccessReportPrinterKind;
    if(bytes.size()<11||bytes.size()>4096)return {};
    const auto word=[&](int at){return static_cast<unsigned>(static_cast<unsigned char>(bytes[at]))|
        (static_cast<unsigned>(static_cast<unsigned char>(bytes[at+1]))<<8);};
    const int driver=word(0),device=word(2),output=word(4);const auto flags=word(6);
    if(driver<8||device<=driver||output<=device||output>=bytes.size()||flags>1)return {};
    const auto field=[&](int first,int end)->std::optional<QByteArray> {
        const auto nul=bytes.indexOf('\0',first);
        if(nul<first||nul>=end)return {};
        // Offsets delimit independent C strings. Saved Access 11
        // DEVNAMES can include unused bytes after the terminator.
        return bytes.mid(first,nul-first);
    };
    const auto driverName=field(driver,device),deviceName=field(device,output),outputName=field(output,bytes.size());
    if(!driverName||!deviceName||!outputName)return {};
    if(flags==1)return {Kind::Default,{}};
    if(driverName->isEmpty()||deviceName->isEmpty()||outputName->isEmpty())return {};
    // DOS printer metadata is ANSI and may use a legacy codepage.
    // Only the exact portable ASCII name is used as a queue identity;
    // a name that cannot be decoded uniquely is never guessed.
    for(const auto ch:*deviceName)if(static_cast<unsigned char>(ch)<32||static_cast<unsigned char>(ch)>126)return {};
    return {Kind::Named,QString::fromLatin1(*deviceName)};
}
inline std::optional<QString> resolveAccessReportPrinter(const AccessReportPrinterSelection& selection,
        const QString& systemDefault,const QStringList& availableNames) {
    using Kind=AccessReportPrinterKind;
    if(selection.kind==Kind::Unsupported)return {};
    const auto name=selection.kind==Kind::Default?systemDefault:selection.device;
    if(name.isEmpty()||availableNames.count(name)!=1)return {};
    return name;
}

AccessReportPrinterSelection parseAccessReportPrinterSelection(const QString& source);
}
Q_DECLARE_METATYPE(linaccess::AccessReportPrinterSelection)
