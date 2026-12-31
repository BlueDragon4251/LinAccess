#pragma once
#include <QByteArray>
#include <QSize>
#include <QtGlobal>
#include <optional>

namespace linaccess {

// Access 11 SaveAsText stores the example's fourteen little-endian VBA
// Long fields (28 UTF-16 characters / 56 bytes). Reserved fields are
// preserved as numbers but not interpreted as print behavior.
struct AccessReportPrtMip {
    int left{},top{},right{},bottom{};
    bool dataOnly{};
    int itemWidth{},itemHeight{};
    bool defaultSize{};
    int itemsAcross{},columnSpacing{},rowSpacing{},itemLayout{},reservedFastPrint{},reservedDatasheet{};
};
inline std::optional<AccessReportPrtMip> decodeAccessReportPrtMip(const QByteArray& bytes) {
    if(bytes.size()!=56)return {};
    const auto number=[&](int index){
        quint32 value=0;for(int j=0;j<4;++j)value|=quint32(static_cast<unsigned char>(bytes[index*4+j]))<<(j*8);
        return static_cast<int>(value<=0x7fffffffu?qint64(value):qint64(value)-0x100000000ll);
    };
    const auto flag=[](int value){return value==0||value==1||value==-1;};
    if(!flag(number(4))||!flag(number(7)))return {};
    AccessReportPrtMip result{number(0),number(1),number(2),number(3),number(4)!=0,
        number(5),number(6),number(7)!=0,number(8),number(9),number(10),number(11),number(12),number(13)};
    if(result.left<0||result.top<0||result.right<0||result.bottom<0||result.itemWidth<0||result.itemHeight<0||
       result.columnSpacing<0||result.rowSpacing<0||result.itemsAcross<1||result.itemsAcross>1000||
       (result.itemLayout!=1953&&result.itemLayout!=1954))return {};
    return result;
}

// DEVMODEA public member flags establish which numeric values are
// meaningful. Neither the saved vendor-specific payload nor the device
// name is reconstructed or interpreted here.
struct AccessReportPublicDevMode {
    quint32 fields{};
    int driverExtraBytes{};
    std::optional<int> orientation,paperSize,paperLength,paperWidth,scale,copies,bin,quality,color,duplex,yResolution,ttOption,collate;
};
inline std::optional<AccessReportPublicDevMode> decodeAccessReportPublicDevMode(const QByteArray& bytes) {
    if(bytes.size()<156||bytes.size()>156+65535)return {};
    const auto word=[&](int at){return unsigned(static_cast<unsigned char>(bytes[at]))|
        (unsigned(static_cast<unsigned char>(bytes[at+1]))<<8);};
    const int size=word(36),extra=word(38);if(size!=156||bytes.size()!=size+extra)return {};
    quint32 flags=0;for(int j=0;j<4;++j)flags|=quint32(static_cast<unsigned char>(bytes[40+j]))<<(j*8);
    const auto value=[&](quint32 flag,int at)->std::optional<int>{
        if(!(flags&flag))return {};
        const auto n=word(at);return n<0x8000?int(n):int(n)-65536;
    };
    return AccessReportPublicDevMode{flags,extra,value(0x1,44),value(0x2,46),value(0x4,48),value(0x8,50),
        value(0x10,52),value(0x100,54),value(0x200,56),value(0x400,58),value(0x800,60),value(0x1000,62),
        value(0x2000,64),value(0x4000,66),value(0x8000,68)};
}

// Portable physical media dimensions in 1/10 mm, independent of
// orientation. Only explicit dimensions or documented standard codes
// qualify; an unknown paper code does not become an inferred roll size.
inline std::optional<QSize> accessReportPortablePaperSize(const AccessReportPublicDevMode& mode) {
    std::optional<QSize> standard;
    if(mode.paperSize) {
        switch(*mode.paperSize){
        case 1:standard=QSize(2159,2794);break; // Letter
        case 5:standard=QSize(2159,3556);break; // Legal
        case 8:standard=QSize(2970,4200);break; // A3
        case 9:standard=QSize(2100,2970);break; // A4
        case 11:standard=QSize(1480,2100);break; // A5
        case 70:standard=QSize(1050,1480);break; // A6
        default:break;
        }
    }
    if(mode.paperWidth||mode.paperLength) {
        if(!mode.paperWidth||!mode.paperLength||*mode.paperWidth<1||*mode.paperLength<1)return {};
        const QSize explicitSize(*mode.paperWidth,*mode.paperLength);
        if(standard&&*standard!=explicitSize)return {};
        return explicitSize;
    }
    return standard;
}
}
