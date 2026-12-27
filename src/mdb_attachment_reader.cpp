#include "mdb_attachment_reader.hpp"
#include <QJsonArray>
#include <QMap>
#include <QSet>
#include <QtEndian>
#include <cstring>
#include <memory>
#include <limits>

namespace linaccess {
namespace {
constexpr qsizetype maxFile=8*1024*1024,maxTotal=10*1024*1024;
constexpr unsigned maxRows=10000;
struct Object {qint32 id{};QString name;quint32 page{};quint32 flags{};};
// MSysObjects itself is the fixed catalog table at definition page 2. Read
// only scalar identifiers, never its LvProp OLE stream or other properties.
class Table {
public:
    Table(MdbHandle* mdb, const Object& object):mdb_(mdb),table_(nullptr,&mdb_free_tabledef) {
        entry_.mdb=mdb;entry_.object_type=MDB_TABLE;entry_.table_pg=object.page;entry_.flags=object.flags;
        const auto bytes=object.name.toUtf8();if(bytes.isEmpty() || bytes.size()>=static_cast<qsizetype>(sizeof(entry_.object_name))) throw 1;
        std::memcpy(entry_.object_name,bytes.constData(),bytes.size());
        table_.reset(mdb_read_table(&entry_));
        if(!table_ || !mdb_read_columns(table_.get()) || !table_->columns || table_->columns->len!=table_->num_cols || table_->num_cols>1024) throw 1;
        for(unsigned i=0;i<table_->columns->len;++i) {
            auto* col=static_cast<MdbColumn*>(g_ptr_array_index(table_->columns,i));if(!col) throw 1;
            const auto size=strnlen(col->name,sizeof(col->name));if(!size || size==sizeof(col->name)) throw 1;
            const auto bytes=QByteArray(col->name,size);const auto name=QString::fromUtf8(bytes);
            if(!name.isValidUtf16() || name.toUtf8()!=bytes || columns_.contains(name.toCaseFolded())) throw 1;
            columns_.insert(name.toCaseFolded(),col);
        }
        if(table_->num_rows>maxRows) throw 1;
        mdb_rewind_table(table_.get());
    }
    Table(const Table&)=delete;Table& operator=(const Table&)=delete;
    MdbColumn* column(const QString& name,int type) const {
        auto* col=columns_.value(name.toCaseFolded());if(!col || col->col_type!=type) throw 1;return col;
    }
    const QMap<QString,MdbColumn*>& columns() const {return columns_;}
    MdbTableDef* get() const {return table_.get();}
    MdbHandle* mdb() const {return mdb_;}
    bool next() {
        if(!mdb_fetch_row(table_.get())) {if(rows_!=table_->num_rows) throw 1;return false;}
        if(++rows_>maxRows || rows_>table_->num_rows) throw 1;return true;
    }
    unsigned row() const {return rows_;}
private:
    MdbHandle* mdb_;MdbCatalogEntry entry_{};
    std::unique_ptr<MdbTableDef,decltype(&mdb_free_tabledef)> table_;
    QMap<QString,MdbColumn*> columns_;unsigned rows_{};
};
QByteArrayView raw(const Table& t,const MdbColumn* col) {
    if(col->cur_value_len<0 || col->cur_value_start<0 || col->cur_value_start>t.mdb()->fmt->pg_size ||
       col->cur_value_len>t.mdb()->fmt->pg_size-col->cur_value_start) throw 1;
    return QByteArrayView(reinterpret_cast<const char*>(t.mdb()->pg_buf)+col->cur_value_start,col->cur_value_len);
}
qint32 integer(const Table& t,const MdbColumn* col) {
    const auto p=raw(t,col);if(p.size()!=4) throw 1;return qFromLittleEndian<qint32>(p.data());
}
qint16 smallInteger(const Table& t,const MdbColumn* col) {
    const auto p=raw(t,col);if(p.size()!=2) throw 1;return qFromLittleEndian<qint16>(p.data());
}
QString exactText(const Table& t,const MdbColumn* col) {
    const auto p=raw(t,col);if(p.isEmpty()) return {};
    QString result;qsizetype at=0;bool single=false;const bool compressed=p.size()>=2 && static_cast<unsigned char>(p[0])==0xff && static_cast<unsigned char>(p[1])==0xfe;
    if(compressed) {at=2;single=true;}
    while(at<p.size()) {
        if(compressed && p[at]==0) {single=!single;++at;continue;}
        if(single) result.append(QChar(static_cast<unsigned char>(p[at++])));
        else {if(p.size()-at<2) throw 1;result.append(QChar(qFromLittleEndian<quint16>(p.data()+at)));at+=2;}
    }
    if(!result.isValidUtf16() || result.contains(QChar(0)) || result.size()>32767) throw 1;
    return result;
}
bool safeDisplay(const QString& name) {
    if(name.isEmpty() || name.size()>32767) return false;
    for(auto ch:name) if(ch.category()==QChar::Other_Control) return false;
    return true;
}
QMap<qint32,Object> catalog(MdbHandle* mdb) {
    Table sys(mdb,Object{2,"MSysObjects",2,0});auto id=sys.column("Id",MDB_LONGINT),name=sys.column("Name",MDB_TEXT),type=sys.column("Type",MDB_INT),flags=sys.column("Flags",MDB_LONGINT);
    QMap<qint32,Object> objects;QSet<QString> names;
    while(sys.next()) {
        if(smallInteger(sys,type)!=MDB_TABLE) continue;const auto key=integer(sys,id);const auto text=exactText(sys,name);
        const quint32 page=static_cast<quint32>(key)&0x00ffffffu;
        if(page<2 || !safeDisplay(text) || objects.contains(key) || names.contains(text.toCaseFolded())) throw 1;
        names.insert(text.toCaseFolded());objects.insert(key,Object{key,text,page,static_cast<quint32>(integer(sys,flags))});
    }
    return objects;
}
Object namedObject(const QMap<qint32,Object>& objects,const QString& name) {
    for(const auto& object:objects) if(object.name.compare(name,Qt::CaseInsensitive)==0) return object;
    throw 1;
}
QByteArray oleBytes(const Table& table,const MdbColumn* col) {
    const auto data=raw(table,col);if(data.size()<MDB_MEMO_OVERHEAD) throw 1;
    const auto header=qFromLittleEndian<quint32>(data.data());const auto len=header&0x00ffffffu, flag=header&0xff000000u;
    if(len>maxFile || len<8) throw 1;
    if(flag==0x80000000u) {if(data.size()-MDB_MEMO_OVERHEAD!=len) throw 1;return QByteArray(data.data()+MDB_MEMO_OVERHEAD,len);}
    if(flag!=0 && flag!=0x40000000u) throw 1;
    if(data.size()!=MDB_MEMO_OVERHEAD) throw 1;
    quint32 pointer=qFromLittleEndian<quint32>(data.data()+4);QByteArray result;result.reserve(len);QSet<quint32> seen;
    while(pointer) {
        if(pointer>static_cast<quint32>(std::numeric_limits<int>::max()) || pointer>>8<2 || seen.contains(pointer) || seen.size()>=16384) throw 1;
        seen.insert(pointer);void* buf=nullptr;int offset=0;size_t bytes=0;
        if(mdb_find_pg_row(table.mdb(),static_cast<int>(pointer),&buf,&offset,&bytes)!=0 || !buf || offset<0 ||
           offset>=table.mdb()->fmt->pg_size || bytes>static_cast<size_t>(table.mdb()->fmt->pg_size-offset)) throw 1;
        const auto* p=static_cast<const char*>(buf);
        if(static_cast<unsigned char>(p[0])!=1 || (pointer&0xffu)>=qFromLittleEndian<quint16>(p+table.mdb()->fmt->row_count_offset)) throw 1;
        if(flag==0x40000000u) {if(bytes!=len) throw 1;return QByteArray(p+offset,static_cast<qsizetype>(bytes));}
        if(bytes<=4 || bytes-4>static_cast<size_t>(len-result.size())) throw 1;
        result.append(p+offset+4,static_cast<qsizetype>(bytes-4));pointer=qFromLittleEndian<quint32>(p+offset);
    }
    if(result.size()!=len) throw 1;return result;
}
struct ColumnData {QString name;QJsonArray parents;QSet<qint32> keys;};
QMap<QString,int> attachmentShape() {return {{"fileurl",MDB_MEMO},{"filename",MDB_TEXT},{"filetype",MDB_TEXT},{"filedata",MDB_OLE},{"filetimestamp",MDB_DATETIME},{"fileflags",MDB_LONGINT}};}
void checkTypeShape(Table& t) {
    const auto shape=attachmentShape();if(t.columns().size()!=shape.size()) throw 1;
    for(auto it=shape.cbegin();it!=shape.cend();++it) (void)t.column(it.key(),it.value());
}
QJsonArray flatRows(Table& t,const ColumnData& parent,qsizetype& bytesTotal) {
    const auto shape=attachmentShape();if(t.columns().size()!=shape.size()+2) throw 1;
    for(auto it=shape.cbegin();it!=shape.cend();++it) (void)t.column(it.key(),it.value());
    MdbColumn* primary=nullptr;MdbColumn* foreign=nullptr;
    for(auto it=t.columns().cbegin();it!=t.columns().cend();++it) if(!shape.contains(it.key())) {
        auto* col=it.value();if(col->col_type!=MDB_LONGINT || col->col_size!=4 || col->is_uuid_auto) throw 1;
        auto*& slot=col->is_long_auto ? primary : foreign;if(slot) throw 1;slot=col;
    }
    if(!primary || !foreign) throw 1;
    // Require the actual single-column primary index, not only an auto flag.
    if(t.get()->num_idxs>4096) throw 1;
    mdb_read_indices(t.get());if(!t.get()->indices || t.get()->indices->len!=t.get()->num_idxs) throw 1;
    int primaryCount=0;for(unsigned i=0;i<t.get()->indices->len;++i) {
        const auto* index=static_cast<const MdbIndex*>(g_ptr_array_index(t.get()->indices,i));if(!index) throw 1;
        if(index->index_type!=1) continue;++primaryCount;
        if(index->num_keys!=1 || index->key_col_num[0]<1 || index->key_col_num[0]>static_cast<int>(t.get()->columns->len) ||
           g_ptr_array_index(t.get()->columns,index->key_col_num[0]-1)!=primary) throw 1;
    }
    if(primaryCount!=1) throw 1;
    auto* filename=t.column("FileName",MDB_TEXT);auto* type=t.column("FileType",MDB_TEXT);
    auto* file=t.column("FileData",MDB_OLE);auto* flags=t.column("FileFlags",MDB_LONGINT);
    auto* stamp=t.column("FileTimeStamp",MDB_DATETIME);auto* url=t.column("FileURL",MDB_MEMO);
    QJsonArray rows;QSet<qint32> ids;
    while(t.next()) {
        const auto id=integer(t,primary),key=integer(t,foreign);const auto name=exactText(t,filename),extension=exactText(t,type);
        if(id<=0 || ids.contains(id) || !parent.keys.contains(key) || !safeDisplay(name) || extension.size()>32767) throw 1;
        ids.insert(id);const auto bytes=oleBytes(t,file);if(bytes.size()>maxTotal-bytesTotal) throw 1;bytesTotal+=bytes.size();
        const auto date=raw(t,stamp);if(!date.isEmpty() && date.size()!=8) throw 1;
        QJsonObject row{{"id",id},{"key",key},{"name",name},{"type",extension},{"encoded",QString::fromLatin1(bytes.toBase64())},
                       {"flags",raw(t,flags).isEmpty()?QJsonValue(QJsonValue::Null):QJsonValue(integer(t,flags))},
                       {"timestamp_bits",date.isEmpty()?QJsonValue(QJsonValue::Null):QJsonValue(QString::fromLatin1(QByteArray(date.data(),date.size()).toHex()))},
                       {"external_url_present",!raw(t,url).isEmpty()}};
        rows.append(row);
    }
    return rows;
}
}
QJsonObject readAceAttachmentData(MdbHandle* mdb,const QString& tableName) {
    if(!mdb || mdb->f->jet_version!=MDB_VER_ACCDB_2010 || tableName.startsWith("MSys",Qt::CaseInsensitive) || tableName.startsWith('~')) throw 1;
    const auto objects=catalog(mdb);const auto parentObject=namedObject(objects,tableName);
    if(parentObject.name!=tableName || (parentObject.flags&0x80000002u)) throw 1;
    QMap<QString,ColumnData> columns;QMap<QString,MdbColumn*> fields;
    {
        Table parent(mdb,parentObject);
        for(auto* value:parent.columns()) if(value->col_type==MDB_COMPLEX) {
            const auto name=QString::fromUtf8(value->name);if(value->col_size!=4 || columns.size()>=8) throw 1;
            columns.insert(name.toCaseFolded(),ColumnData{name,{},{}});fields.insert(name.toCaseFolded(),value);
        }
        if(columns.isEmpty()) return {{"format","linaccess-ace-attachments-v1"},{"source_table",tableName},{"columns",QJsonArray{}},{"unsupported_columns",QJsonArray{}}};
        while(parent.next()) for(auto it=columns.begin();it!=columns.end();++it) {
            const auto key=integer(parent,fields.value(it.key()));if(key<=0 || it->keys.contains(key)) throw 1;
            it->keys.insert(key);it->parents.append(QJsonObject{{"row",static_cast<int>(parent.row())},{"key",key}});
        }
    }
    struct Mapping {qint32 type{},flat{};};QMap<QString,Mapping> mappings;QSet<qint32> flatIds;
    {
        Table map(mdb,namedObject(objects,"MSysComplexColumns"));
        const auto* owner=map.column("ConceptualTableID",MDB_LONGINT);const auto* name=map.column("ColumnName",MDB_TEXT);
        const auto* flat=map.column("FlatTableID",MDB_LONGINT);const auto* type=map.column("ComplexTypeObjectID",MDB_LONGINT);
        while(map.next()) if(integer(map,owner)==parentObject.id) {
            const auto text=exactText(map,name),folded=text.toCaseFolded();const auto flatId=integer(map,flat),typeId=integer(map,type);
            if(!columns.contains(folded) || columns.value(folded).name!=text || mappings.contains(folded) || flatIds.contains(flatId) || !objects.contains(flatId) || !objects.contains(typeId) || flatId==typeId || flatId==parentObject.id) throw 1;
            flatIds.insert(flatId);mappings.insert(folded,{typeId,flatId});
        }
    }
    if(mappings.size()!=columns.size()) throw 1;
    QJsonArray output,unsupported;qsizetype total=0;
    for(auto it=mappings.cbegin();it!=mappings.cend();++it) {
        const auto& data=columns[it.key()];const auto type=objects.value(it->type);
        if(type.name.compare("MSysComplexType_Attachment",Qt::CaseInsensitive)!=0) {unsupported.append(data.name);continue;}
        {Table typeTable(mdb,type);checkTypeShape(typeTable);}
        Table flat(mdb,objects.value(it->flat));output.append(QJsonObject{{"column",data.name},{"parents",data.parents},{"attachments",flatRows(flat,data,total)}});
    }
    return {{"format","linaccess-ace-attachments-v1"},{"source_table",tableName},{"columns",output},{"unsupported_columns",unsupported}};
}
}
