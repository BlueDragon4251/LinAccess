#include "access_attachment.hpp"
#include <QtEndian>
#include <zlib.h>
#include <algorithm>
namespace linaccess {
namespace {
constexpr qsizetype maxBytes=16*1024*1024;
constexpr qsizetype maxUnits=32767;
constexpr qsizetype wrapperBytes=8,contentHeader=12;
bool extensionValid(const QString& extension) {
    return extension.size()<=maxUnits && extension.isValidUtf16() &&
        std::none_of(extension.begin(),extension.end(),[](QChar ch) {
            return ch.isNull() || ch.category()==QChar::Other_Control || ch=='/' || ch=='\\' || ch==':';
        });
}
void append32(QByteArray& target,quint32 number) {
    char bytes[4];qToLittleEndian(number,bytes);target.append(bytes,4);
}
}
std::optional<AccessAttachmentData> decodeAccessAttachment(QByteArrayView encoded) {
    if(encoded.size()<wrapperBytes || encoded.size()>maxBytes) return {};
    const auto flag=qFromLittleEndian<quint32>(encoded.data());
    const auto declared=qFromLittleEndian<quint32>(encoded.data()+4);
    if(flag>1 || declared<contentHeader+2 || declared>maxBytes) return {};
    auto body=encoded.sliced(wrapperBytes);
    QByteArray expanded;
    if(flag==0) {
        if(body.size()!=declared) return {};
    } else {
        // Bound both the claimed and the actual inflated size; reject trailing
        // compressed bytes, concatenated streams and mismatched length fields.
        expanded.resize(declared);uLongf outputSize=declared;uLong inputSize=static_cast<uLong>(body.size());
        const auto result=uncompress2(reinterpret_cast<Bytef*>(expanded.data()),&outputSize,
                                      reinterpret_cast<const Bytef*>(body.data()),&inputSize);
        if(result!=Z_OK || outputSize!=declared || inputSize!=static_cast<uLong>(body.size())) return {};
        body=QByteArrayView(expanded);
    }
    const auto header=qFromLittleEndian<quint32>(body.data());
    const auto marker=qFromLittleEndian<quint32>(body.data()+4);
    const auto chars=qFromLittleEndian<quint32>(body.data()+8);
    if(marker!=1 || !chars || chars>maxUnits+1 || header!=contentHeader+2*chars || header>declared) return {};
    if(qFromLittleEndian<quint16>(body.data()+header-2)!=0) return {};
    QString extension(chars-1,Qt::Uninitialized);
    for(qsizetype i=0;i<extension.size();++i) extension[i]=QChar(qFromLittleEndian<quint16>(body.data()+contentHeader+2*i));
    if(!extensionValid(extension)) return {};
    return AccessAttachmentData{extension,QByteArray(body.data()+header,declared-header),flag==1};
}
std::optional<QByteArray> encodeAccessAttachment(const QString& extension,QByteArrayView payload,bool compress) {
    if(!extensionValid(extension) || payload.size()>maxBytes) return {};
    const auto chars=extension.size()+1,header=contentHeader+2*chars;
    if(header+payload.size()>maxBytes) return {};
    QByteArray body;body.reserve(header+payload.size());
    append32(body,static_cast<quint32>(header));append32(body,1);append32(body,static_cast<quint32>(chars));
    for(const auto ch:extension) {char bytes[2];qToLittleEndian<quint16>(ch.unicode(),bytes);body.append(bytes,2);}
    body.append("\0\0",2);body.append(payload.data(),payload.size());
    QByteArray result;append32(result,compress?1:0);append32(result,static_cast<quint32>(body.size()));
    if(compress) {
        uLongf compressedSize=compressBound(static_cast<uLong>(body.size()));
        QByteArray packed(static_cast<qsizetype>(compressedSize),Qt::Uninitialized);
        if(compress2(reinterpret_cast<Bytef*>(packed.data()),&compressedSize,reinterpret_cast<const Bytef*>(body.constData()),static_cast<uLong>(body.size()),3)!=Z_OK) return {};
        packed.resize(static_cast<qsizetype>(compressedSize));result.append(packed);
    } else result.append(body);
    if(result.size()>maxBytes) return {};
    return result;
}
}
