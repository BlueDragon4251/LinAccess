#include "dao_attachment_recordset.hpp"
#include <QFile>
#include <QFileInfo>
#include <QDir>
#include <QtEndian>
#include <bit>
#include <cmath>
#include <limits>
#include <iterator>

namespace linaccess {
namespace {
QString text(std::string_view value) {return QString::fromUtf8(value.data(),value.size());}
std::string fold(std::string_view value) {return text(value).toCaseFolded().toStdString();}
struct ChildState {
    QVector<AccessAttachmentRecord> records;
    std::function<void()> parent;
    qsizetype position{};
    quint64 navigation{};
    bool closed{};
    void check() const {
        if(closed) throw VbaRuntimeError(3420,"DAO: Attachment Recordset is closed");
        if(parent) parent();
    }
    const AccessAttachmentRecord& current() const {
        check();
        if(position<0 || position>=records.size()) throw VbaRuntimeError(3021,"DAO: No current attachment");
        return records[position];
    }
    void move(qsizetype target) {
        check();
        if(navigation==std::numeric_limits<quint64>::max()) throw VbaRuntimeError(6,"DAO: Attachment navigation generation overflow");
        position=target;++navigation;
    }
};
struct ChildFieldDefinition {const char* name;int type;};
constexpr ChildFieldDefinition fields[]{{"FileName",10},{"FileType",10},{"FileData",11},
    {"FileFlags",4},{"FileTimeStamp",8},{"FileURL",12}};
int fieldIndex(const VbaValue& argument) {
    const auto value=scalarVbaValue(argument);
    if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null attachment field name");
    if(value.kind!=VbaValue::Kind::Text) throw VbaRuntimeError(3251,"DAO: Attachment field ordinal is not proven");
    const auto name=text(value.asText());
    for(int i=0;i<static_cast<int>(std::size(fields));++i) if(name.compare(fields[i].name,Qt::CaseInsensitive)==0) return i;
    throw VbaRuntimeError(3265,"DAO: Attachment field not found");
}
VbaValue fieldValue(const AccessAttachmentRecord& record,int field) {
    switch(field) {
    case 0:return VbaValue::string(record.name.toStdString());
    case 1:return VbaValue::string(record.fileType.toStdString());
    case 3:return record.flags ? VbaValue::longInteger(*record.flags) : VbaValue{};
    case 4: {
        if(record.timestampBits.isEmpty()) return VbaValue{};
        if(record.timestampBits.size()!=8) throw VbaRuntimeError(3251,"DAO: Attachment timestamp evidence is invalid");
        const auto value=std::bit_cast<double>(qFromLittleEndian<quint64>(record.timestampBits.constData()));
        if(!std::isfinite(value)) throw VbaRuntimeError(3251,"DAO: Attachment timestamp evidence is invalid");
        return VbaValue::dateSerial(value);
    }
    case 2:throw VbaRuntimeError(3251,"DAO: Attachment FileData is reserved; use SaveToFile");
    default:throw VbaRuntimeError(3251,"DAO: Original FileURL value was not retained");
    }
}
class ChildField final:public VbaObject {
public:
    ChildField(std::shared_ptr<ChildState> state,int field):state_(std::move(state)),field_(field){}
    std::string_view className() const override {return "Field2";}
    bool isNativeType(std::string_view type) const override {return type=="dao.field" || type=="dao.field2";}
    bool hasScalarDefault() const override {return true;}
    VbaValue scalarValue() override {return member("Value",{});}
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        if(fold(name)=="savetofile" || fold(name)=="loadfromfile") return VbaArgumentSignature{{"FileName"},1};
        return {};
    }
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        state_->check();const auto key=fold(name);
        if(key=="loadfromfile") throw VbaRuntimeError(3027,"DAO: Attachment snapshot is read-only");
        if(key=="savetofile") {
            if(args.size()!=1) throw VbaRuntimeError(450,"DAO: SaveToFile requires FileName");
            if(field_!=2) throw VbaRuntimeError(3251,"DAO: SaveToFile requires FileData");
            const auto prior=state_->navigation;const auto record=state_->current();
            const auto scalar=scalarVbaValue(args.front());
            if(scalar.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"DAO: Null attachment destination");
            if(scalar.kind!=VbaValue::Kind::Text) throw VbaRuntimeError(13,"DAO: SaveToFile requires a text path");
            const auto path=text(scalar.asText());
            state_->check();
            if(state_->navigation!=prior || state_->current().id!=record.id) throw VbaRuntimeError(3219,"DAO: Attachment changed during destination evaluation");
            if(path.isEmpty() || path.contains(QChar(0)) || !path.isValidUtf16() || !QDir::isAbsolutePath(path) ||
               path.startsWith(':') || !QFileInfo(path).isAbsolute()) throw VbaRuntimeError(52,"DAO: SaveToFile requires an absolute local file path");
            const QFileInfo target(path);
            if(target.exists() || target.isSymLink()) throw VbaRuntimeError(58,"DAO: Attachment destination already exists");
            if(!QFileInfo(target.absolutePath()).isDir()) throw VbaRuntimeError(76,"DAO: Attachment destination directory does not exist");
            // NewOnly is atomic at open, including a competing creator or
            // a dangling symbolic link. Never append, follow FileURL, or
            // derive a destination from the archived attachment name.
            QFile file(path);
            if(!file.open(QIODevice::WriteOnly|QIODevice::NewOnly)) throw VbaRuntimeError(75,"DAO: Attachment destination could not be created");
            if(file.write(record.data.payload)!=record.data.payload.size() || !file.flush())
                throw VbaRuntimeError(75,"DAO: Attachment write failed; destination may be incomplete");
            file.close();
            if(file.error()!=QFileDevice::NoError) throw VbaRuntimeError(75,"DAO: Attachment close failed; destination may be incomplete");
            return {};
        }
        if(!args.empty()) throw VbaRuntimeError(450,"DAO: Attachment field property takes no arguments");
        if(key=="name") return VbaValue::string(fields[field_].name);
        if(key=="type") return VbaValue::integer(fields[field_].type);
        if(key=="iscomplex" || key=="dataupdatable") return VbaValue::logical(false);
        if(key=="value") return fieldValue(state_->current(),field_);
        throw VbaRuntimeError(438,"DAO: Attachment field member unsupported");
    }
    void assign(std::string_view,const VbaValue&) override {state_->check();throw VbaRuntimeError(3027,"DAO: Attachment snapshot is read-only");}
    void assignDefaultMember(const std::vector<VbaValue>&,const VbaValue&) override {assign("Value",{});}
private:
    std::shared_ptr<ChildState> state_;int field_;
};
class ChildFields final:public VbaObject {
public:
    explicit ChildFields(std::shared_ptr<ChildState> state):state_(std::move(state)){}
    std::string_view className() const override {return "Fields";}
    bool isNativeType(std::string_view type) const override {return type=="dao.fields";}
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {if(fold(name)=="item") return VbaArgumentSignature{{"Index"},1};return {};}
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        state_->check();
        if(fold(name)!="item") throw VbaRuntimeError(3251,"DAO: Attachment field collection enumeration/order is not proven");
        if(args.size()!=1) throw VbaRuntimeError(450,"DAO: Attachment Fields.Item requires a name");
        const auto field=fieldIndex(args.front());state_->check();
        return VbaValue::reference(std::make_shared<ChildField>(state_,field));
    }
    VbaValue item(std::string_view name) override {return member("Item",{VbaValue::string(std::string(name))});}
private:std::shared_ptr<ChildState> state_;
};
class AttachmentRecordset final:public VbaObject {
public:
    explicit AttachmentRecordset(std::shared_ptr<ChildState> state):state_(std::move(state)){}
    std::string_view className() const override {return "Recordset2";}
    bool isNativeType(std::string_view type) const override {return type=="dao.recordset" || type=="dao.recordset2";}
    std::optional<VbaArgumentSignature> argumentSignature(std::string_view name) const override {if(fold(name)=="fields") return VbaArgumentSignature{{"Index"},0};return {};}
    VbaValue item(std::string_view name) override {return member(name,{});}
    VbaValue objectItem(std::string_view name) override {return member("Fields",{VbaValue::string(std::string(name))});}
    VbaValue defaultMember(const std::vector<VbaValue>& args,bool reference) override {
        if(args.size()!=1) throw VbaRuntimeError(450,"DAO: Attachment Recordset requires a field name");
        auto field=member("Fields",args);
        return reference?field:field.object->member("Value",{});
    }
    VbaValue member(std::string_view name,const std::vector<VbaValue>& args) override {
        state_->check();const auto key=fold(name);
        if(key=="fields") {
            auto collection=std::make_shared<ChildFields>(state_);
            if(args.empty() || (args.size()==1 && args.front().kind==VbaValue::Kind::Missing)) return VbaValue::reference(collection);
            return collection->member("Item",args);
        }
        if(!args.empty()) throw VbaRuntimeError(450,"DAO: Attachment Recordset member takes no arguments");
        if(key=="close") {state_->closed=true;state_->records.clear();state_->parent={};return {};}
        if(key=="updatable") return VbaValue::logical(false);
        if(key=="recordcount") return VbaValue::longInteger(static_cast<int>(state_->records.size()));
        if(key=="bof") return VbaValue::logical(state_->records.isEmpty() || state_->position<0);
        if(key=="eof") return VbaValue::logical(state_->records.isEmpty() || state_->position>=state_->records.size());
        if(key=="movefirst" || key=="movelast" || key=="movenext" || key=="moveprevious") {
            if(state_->records.isEmpty() || (key=="movenext" && state_->position>=state_->records.size()) ||
                (key=="moveprevious" && state_->position<0)) throw VbaRuntimeError(3021,"DAO: No current attachment");
            const auto target=key=="movefirst"?0:key=="movelast"?state_->records.size()-1:key=="movenext"?state_->position+1:state_->position-1;
            state_->move(target);return {};
        }
        if(key=="edit" || key=="addnew" || key=="update" || key=="delete" || key=="cancelupdate")
            throw VbaRuntimeError(3027,"DAO: Attachment snapshot is read-only");
        return fieldValue(state_->current(),fieldIndex(VbaValue::string(std::string(name))));
    }
    void assign(std::string_view,const VbaValue&) override {state_->check();throw VbaRuntimeError(3027,"DAO: Attachment snapshot is read-only");}
private:std::shared_ptr<ChildState> state_;
};
}
VbaValue openReadOnlyAttachmentRecordset(const AccessAttachmentColumn& column,int key,std::function<void()> checkParent) {
    int matches=0;for(const auto& parent:column.parents) if(parent.key==key) ++matches;
    if(key<=0 || matches!=1) throw VbaRuntimeError(3251,"DAO: Attachment parent key is not proven");
    auto state=std::make_shared<ChildState>();state->parent=std::move(checkParent);
    for(const auto& record:column.attachments) if(record.parentKey==key) state->records.append(record);
    state->check();return VbaValue::reference(std::make_shared<AttachmentRecordset>(std::move(state)));
}
}
