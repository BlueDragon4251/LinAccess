#pragma once

#include "access_catalog.hpp"
#include "csv.hpp"
#include <QCryptographicHash>
#include <QFile>
#include <QFileInfo>
#include <QSet>
#include <QtEndian>
#include <stdexcept>

namespace linaccess {
namespace jetMacroDetail {

inline void require(bool ok) {
    if(!ok) throw std::runtime_error("Jet4-Makroquelle ist unvollständig, mehrdeutig oder nicht unterstützt.");
}

inline QByteArray digest(const QString& path) {
    QFile file(path);
    QCryptographicHash hash(QCryptographicHash::Sha256);
    require(file.open(QIODevice::ReadOnly) && hash.addData(&file));
    return hash.result().toHex();
}

inline QString text(const std::string& value) {
    const auto decoded=QString::fromUtf8(value);
    require(decoded.toUtf8().toStdString()==value && !decoded.contains(QChar(0)));
    return decoded;
}

inline int number(const std::string& value) {
    bool ok=false;
    const auto parsed=text(value).toInt(&ok);
    require(ok && std::to_string(parsed)==value);
    return parsed;
}

inline QByteArray binary(const std::string& value) {
    require(!value.empty() && value.size()<=2*1024*1024 && value.size()%2==0);
    const QByteArray hex(value.data(),value.size());
    const auto decoded=QByteArray::fromHex(hex);
    require(decoded.toHex()==hex.toLower());
    return decoded;
}

// Little-endian UTF-16 fields in both structures use byte lengths. Never
// silently discard invalid code units or turn embedded NULs into separators.
inline QString stringAt(const char* bytes,qsizetype length) {
    require(length>0 && length%2==0);
    QString value(length/2,Qt::Uninitialized);
    qFromLittleEndian<quint16>(bytes,length/2,value.data());
    require(value.isValidUtf16());
    for(const QChar ch:value)
        require(ch.category()!=QChar::Other_Control && ch!=QChar(0x2028) && ch!=QChar(0x2029));
    return value;
}

inline QMap<QString,QString> directory(const QByteArray& data) {
    require(data.startsWith(QByteArray(4,0)));
    QMap<QString,QString> folders;
    QSet<QString> names,numbers;
    for(qsizetype at=4;at<data.size();) {
        require(data.size()-at>=2 && data[at]==4 && folders.size()<1024);
        const auto length=static_cast<unsigned char>(data[at+1]);
        at+=2;
        require(length>=6 && length<=data.size()-at);
        const auto name=stringAt(data.constData()+at,length-4);
        const auto number=QString::number(qFromLittleEndian<quint32>(data.constData()+at+length-4));
        require(name.size()<=64 && name==name.trimmed() && !names.contains(name.toCaseFolded()) && !numbers.contains(number));
        names.insert(name.toCaseFolded());
        numbers.insert(number);
        folders.insert(name,number);
        at+=length;
    }
    return folders;
}

// Reconstruct the observed, unconditional Jet4 macro grid as SaveAsText.
// This is a source decoder only. No Access actions or expressions run here.
// Reject unknown signatures, conditions, labels, sparse arguments and deltas
// rather than synthesizing an incomplete program.
inline QByteArray source(const QByteArray& data) {
    static const auto signature=QByteArray::fromHex("ffffffffffffffff00000200ffffffffffffffffffffffffffffffff0400330033000000");
    require(data.size()>40 && data.size()<=1024*1024 && data.mid(4,36)==signature);
    const auto columns=qFromLittleEndian<quint32>(data.constData());
    require(columns==0 || columns==3);
    QString output="Version =0\r\nColumnsShown ="+QString::number(columns)+"\r\n";
    int row=0;
    for(qsizetype at=40;at<data.size();) {
        require(data.size()-at>=36 && ++row<=1024);
        quint16 header[17];
        qFromLittleEndian<quint16>(data.constData()+at,17,header);
        require(header[1]==row);
        for(int i=2;i<6;++i) require(header[i]==0xffff);
        struct Action { const char* name; int count; };
        static const QMap<int,Action> actions{{13,{"GoToControl",1}},{21,{"MoveSize",4}},{33,{"RunCode",1}},
                                              {38,{"SendKeys",2}},{40,{"SetValue",2}},{45,{"StopMacro",0}}};
        const auto action=actions.constFind(header[0]);
        require(action!=actions.cend());
        output+="Begin\r\n    Action =\""+QString::fromLatin1(action->name)+"\"\r\n";
        at+=34;
        const int length=header[16];
        require(length%2==0 && length+2<=data.size()-at);
        const auto* payload=data.constData()+at;
        int offset=0;
        for(int i=0;i<10;++i) {
            if(i>=action->count) { require(header[i+6]==0xffff); continue; }
            require(header[i+6]==offset);
            const auto begin=offset;
            while(offset<length && qFromLittleEndian<quint16>(payload+offset)!=0) offset+=2;
            require(offset<length);
            auto value=stringAt(payload+begin,offset-begin);
            value.replace("\\","\\\\").replace("\"","\\\"");
            output+="    Argument =\""+value+"\"\r\n";
            offset+=2;
        }
        require(offset==length && qFromLittleEndian<quint16>(payload+length)==0);
        output+="End\r\n";
        at+=length+2;
    }
    QByteArray bytes(2+2*output.size(),Qt::Uninitialized);
    qToLittleEndian<quint16>(0xfeff,bytes.data());
    qToLittleEndian<quint16>(output.constData(),output.size(),bytes.data()+2);
    return bytes;
}

inline QSet<QString> catalogNames(const QString& file) {
    const auto data=AccessCatalog::tool("mdb-sql",{"-P","-H","-F",file},
        "SELECT Id, ParentId, Name, Type, Flags FROM MSysObjects;\n");
    require(!data.contains('"'));
    const auto rows=parseTsvDetailed({data.constData(),static_cast<size_t>(data.size())});
    QSet<int> scripts,parents;
    QSet<QString> names;
    for(const auto& row:rows) {
        require(row.size()==5);
        const auto type=number(row[3].value);
        if(type==3 && row[2].value=="Scripts") {
            require(scripts.isEmpty());
            scripts.insert(number(row[0].value));
        }
        if(type!=-32766) continue;
        const auto name=text(row[2].value);
        require(number(row[4].value)==0 && !name.startsWith('~') && !name.startsWith("MSys",Qt::CaseInsensitive));
        require(!names.contains(name) && names.size()<1024);
        names.insert(name);
        parents.insert(number(row[1].value));
    }
    require(names.isEmpty() || parents==scripts);
    return names;
}

inline QMap<QString,QByteArray> extract(const QString& file) {
    if(AccessCatalog(file).formatVersion()!="JET4") return {};
    auto names=catalogNames(file);
    if(names.isEmpty()) return {};
    // The existing process boundary enforces the time and output limits.
    // Read only the active Scripts directory, never DirDataCopy or SCRATCH.
    const auto data=AccessCatalog::tool("mdb-export",{"-d","\t","-b","hex",file,"MSysAccessStorage"});
    require(data.startsWith("DateCreate\tDateUpdate\tId\tLv\tName\tParentId\tType\n"));
    const auto rows=parseTsvDetailed({data.constData(),static_cast<size_t>(data.size())});
    require(!rows.empty() && rows.size()<=65536);
    struct Entry { int id,type; const std::string* bytes; };
    QMap<int,QMap<QString,Entry>> children;
    QSet<int> ids;
    int root=0;
    for(size_t i=1;i<rows.size();++i) {
        const auto& row=rows[i];
        require(row.size()==7);
        const auto id=number(row[2].value),parent=number(row[5].value),type=number(row[6].value);
        const auto name=text(row[4].value);
        require(id>0 && !ids.contains(id) && (type==1 || type==2) && !children[parent].contains(name));
        ids.insert(id);
        if(name=="MSysAccessStorage_ROOT") {
            require(!root && parent==id && type==1);
            root=id;
        }
        children[parent].insert(name,{id,type,&row[3].value});
    }
    const auto child=[&](int parent,const QString& name,int type) {
        const auto group=children.constFind(parent);
        require(group!=children.cend());
        const auto entry=group->constFind(name);
        require(entry!=group->cend() && entry->type==type);
        return *entry;
    };
    require(root!=0);
    const auto scripts=child(root,"Scripts",1).id;
    const auto folders=directory(binary(*child(scripts,QString(QChar(3))+"DirData",2).bytes));
    // Never assume an unknown stream is harmless. It may contain a
    // pending revision of the active directory or an action-grid delta.
    const QSet<QString> streams{QString(QChar(3))+"DirData",QString(QChar(3))+"DirDataCopy",
                                "PropData","PropDataCopy"};
    int count=0;
    const auto entries=children.value(scripts);
    for(auto it=entries.cbegin();it!=entries.cend();++it) {
        if(it->type==1) ++count;
        else require(streams.contains(it.key()));
    }
    require(count==folders.size() && count==names.size());
    QMap<QString,QByteArray> result;
    qsizetype total=0;
    for(auto it=folders.cbegin();it!=folders.cend();++it) {
        require(names.remove(it.key()));
        const auto folder=child(scripts,it.value(),1).id;
        require(children.value(folder).size()==1);
        const auto bytes=source(binary(*child(folder,"Blob",2).bytes));
        total+=bytes.size();
        require(total<=8*1024*1024);
        result.insert(it.key(),bytes);
    }
    return result;
}
} // namespace jetMacroDetail

// An empty result means no supported Jet4 catalog entries. Inconsistent or
// unsupported grids are rejected as a unit, never partially returned.
inline QMap<QString,QByteArray> jetMacroSources(const QString& path,const QByteArray& expectedSha256Hex={}) {
    const QFileInfo info(path);
    jetMacroDetail::require(!path.contains(QChar(0)) && info.isFile());
    const auto file=info.absoluteFilePath();
    const auto before=jetMacroDetail::digest(file);
    jetMacroDetail::require(expectedSha256Hex.isEmpty() || expectedSha256Hex.toLower()==before);
    const auto sources=jetMacroDetail::extract(file);
    jetMacroDetail::require(before==jetMacroDetail::digest(file));
    return sources;
}
} // namespace linaccess
