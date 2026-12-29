#pragma once
#include "access_form_import.hpp"
#include <QImage>
#include <QtEndian>
#include <optional>
#include <array>

namespace linaccess {
// Access 11 PictureData may hold a classic EMF preceded by an eight-byte
// picture wrapper. Only an independently checked single full-frame raster
// transfer is supported. Never execute metafile records or open linked files.
inline QImage decodeNativeReportEmbeddedRaster(const AccessVisualControl& control) {
    if(control.type!="Image"||control.pictureDataInvalid||!control.pictureDataSeen||control.pictureType!=0||control.pictureSizeMode!=1||!control.controlSource.isEmpty())return {};
    const auto& raw=control.embeddedPicture;
    if(raw.size()<128||raw.size()>8*1024*1024)return {};
    const auto u=[&](qsizetype offset){return qFromLittleEndian<quint32>(reinterpret_cast<const uchar*>(raw.constData()+offset));};
    const auto i=[&](qsizetype offset){return static_cast<qint32>(u(offset));};
    const qsizetype base=8;
    if(u(0)!=14||u(base)!=1||u(base+4)!=108||u(base+40)!=0x464d4520||u(base+44)!=0x10000||u(base+48)!=raw.size()-base||u(base+8)!=0||u(base+12)!=0)return {};
    const quint32 records=u(base+52);if(records<8||records>32||u(base+60)!=0||u(base+64)!=0||u(base+68)!=0)return {};
    const qint64 vw=qint64(i(base+16))+1,vh=qint64(i(base+20))+1;
    if(vw<=0||vh<=0||vw>8192||vh>8192)return {};
    qsizetype at=base+108;quint32 count=1;bool map=false,viewport=false,window=false,origin=false,stretchMode=false,drawn=false,eof=false,comment=false;
    int ww=0,wh=0;QImage image;
    while(at+8<=raw.size()&&++count<=records) {
        const auto type=u(at),length=u(at+4);
        if(length<8||length%4||length>raw.size()-at)return {};
        if(type==70) {
            // Public downlevel WMF representation, not a drawing operation in
            // this classic EMF. Require its documented header and size.
            if(comment||map||drawn||length<36||u(at+8)!=length-12||u(at+12)!=0x43494447||u(at+16)!=0x80000001||u(at+20)!=0x300||u(at+28)!=0||u(at+32)>length-36||length-36-u(at+32)>3)return {};
            comment=true;
        } else if(type==17) {if(map||drawn||length!=12||u(at+8)!=8)return {};map=true;}
        else if(type==11) {if(!map||viewport||drawn||length!=16||i(at+8)!=vw||i(at+12)!=vh)return {};viewport=true;}
        else if(type==9) {if(!viewport||drawn||length!=16)return {};ww=i(at+8);wh=i(at+12);if(ww<=0||wh<=0||ww>8192||wh>8192)return {};window=true;}
        else if(type==10) {if(!window||drawn||length!=16||u(at+8)||u(at+12))return {};origin=true;}
        else if(type==21) {if(!window||drawn||stretchMode||length!=12||u(at+8)!=3)return {};stretchMode=true;}
        else if(type==24||type==25) {if(!stretchMode||drawn||length!=12||u(at+8)>0xffffff)return {};}
        else if(type==81) {
            if(!map||!viewport||!window||!origin||!stretchMode||drawn||length<120||u(at+8)||u(at+12)||i(at+16)!=vw-1||i(at+20)!=vh-1||u(at+24)||u(at+28)||u(at+32)||u(at+36)||i(at+40)!=ww||i(at+44)!=wh||u(at+48)!=80||u(at+52)!=40||u(at+56)!=120||u(at+64)||u(at+68)!=0x00cc0020||i(at+72)!=ww||i(at+76)!=wh)return {};
            const qint64 stride=(qint64(ww)*3+3)&~qint64(3),bytes=stride*wh;
            if(bytes>8*1024*1024||u(at+60)!=bytes||length!=120+bytes||u(at+80)!=40||i(at+84)!=ww||i(at+88)!=wh||u(at+92)!=0x00180001||u(at+96)||u(at+100)!=bytes||u(at+112)||u(at+116))return {};
            image=QImage(ww,wh,QImage::Format_RGB32);if(image.isNull())return {};
            for(int y=0;y<wh;++y){const auto* source=reinterpret_cast<const uchar*>(raw.constData()+at+120+stride*(wh-1-y));auto* target=reinterpret_cast<QRgb*>(image.scanLine(y));for(int x=0;x<ww;++x)target[x]=qRgb(source[x*3+2],source[x*3+1],source[x*3]);}
            drawn=true;
        } else if(type==37) {if(!drawn||length!=12||(u(at+8)!=0x80000000&&u(at+8)!=0x80000007))return {};}
        else if(type==48) {if(!drawn||length!=12||u(at+8)!=0x8000000f)return {};}
        else if(type==75) {if(!drawn||length!=16||u(at+8)||u(at+12)!=5)return {};}
        else if(type==14) {if(!drawn||length!=20||u(at+8)||u(at+12)!=16||u(at+16)!=20||at+length!=raw.size())return {};eof=true;}
        else return {};
        at+=length;if(eof)break;
    }
    if(!eof||count!=records||at!=raw.size())return {};
    return image;
}
}
