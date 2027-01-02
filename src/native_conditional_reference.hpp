#pragma once
#include "access_form_import.hpp"
#include "native_conditional_format.hpp"
#include "vba_source_codec.hpp"
#include <QCryptographicHash>
#include <QJsonArray>
#include <QJsonDocument>
#include <QJsonObject>
#include <QMap>
#include <QRegularExpression>
#include <QSet>
#include <QSqlDatabase>
#include <QSqlQuery>
#include <QSqlError>
#include <QUuid>
#include <optional>
#include <stdexcept>

namespace linaccess {
// A matched reference is evidence from the isolated design-view exporter.
// An unsupported or unavailable control is never replaced with an empty
// live rule collection; the original opaque stream remains authoritative.
struct NativeConditionalEvidence {
    QMap<QString,std::vector<NativeConditionalRule>> supported;
    QSet<QString> unavailable;
    int expected{};
    bool complete() const{return expected>0&&unavailable.isEmpty()&&supported.size()==expected;}
};
namespace conditionalReference {
inline bool hash(const QString& value) {
    static const QRegularExpression pattern("^[0-9a-f]{64}$");
    return pattern.match(value).hasMatch();
}
inline void require(bool condition) {
    if(!condition)throw std::runtime_error("Malformed conditional-format reference");
}
inline QString string(const QJsonValue& value,int maximum) {
    const auto text=value.toString();
    require(value.isString()&&text.size()<=maximum&&text.isValidUtf16()&&!text.contains(QChar(0)));
    return text;
}
inline qint64 integer(const QJsonValue& value,qint64 minimum,qint64 maximum) {
    require(value.isDouble());
    const auto d=value.toDouble();
    require(std::isfinite(d)&&d>=double(minimum)&&d<=double(maximum)&&std::trunc(d)==d);
    return static_cast<qint64>(d);
}
inline bool boolean(const QJsonValue& value) {
    require(value.isBool());return value.toBool();
}
inline bool usableColor(qint32 color) {
    const auto bits=static_cast<quint32>(color);
    return bits<=0x00ffffffU||bits==0x80000008U||bits==0x80000012U||bits==0x80000005U||bits==0x8000000fU;
}
inline VbaValue operand(const QJsonValue& encoded) {
    require(encoded.isObject());const auto item=encoded.toObject();
    const auto type=string(item.value("managed_type"),32);
    const auto value=item.value("value");
    if(type=="NullReference"||type=="DBNull"){require(value.isNull());return {};}
    if(type=="String")return VbaValue::string(string(value,4096).toUtf8().toStdString());
    if(type=="Boolean")return VbaValue::logical(boolean(value));
    if(type=="Byte"||type=="Int16"||type=="Int32"||type=="Int64"){
        const auto text=string(value,32);static const QRegularExpression whole("^[+-]?[0-9]+$");require(whole.match(text).hasMatch());
        bool ok=false;const auto number=text.toLongLong(&ok);require(ok);
        if(type=="Byte"){require(number>=0&&number<=255);return VbaValue::byte(static_cast<unsigned char>(number));}
        if(type=="Int16"){require(number>=-32768&&number<=32767);return VbaValue::integer(static_cast<std::int16_t>(number));}
        if(type=="Int32"){require(number>=INT32_MIN&&number<=INT32_MAX);return VbaValue::longInteger(static_cast<std::int32_t>(number));}
        // Access 11 has no LongLong Variant. Preserve the observed type
        // in the sidecar, rather than relabelling it as a Currency/Long.
        throw VbaRuntimeError(3251,"Observed Int64 conditional operand is not supported");
    }
    if(type=="Decimal")return decimalLiteral(string(value,64).toStdString());
    if(type=="Single"||type=="Double"){
        const auto text=string(value,64);bool ok=false;const auto number=text.toDouble(&ok);require(ok&&std::isfinite(number));
        if(type=="Single"){const auto narrow=static_cast<float>(number);require(std::isfinite(narrow));return VbaValue::single(narrow);}
        return VbaValue::numeric(number);
    }
    // A managed DateTime is not a native numeric rule here.
    if(type=="DateTime"){(void)string(value,64);throw VbaRuntimeError(3251,"Observed DateTime conditional operand is not supported");}
    throw std::runtime_error("Unknown managed conditional operand type");
}
inline NativeConditionalRule rule(const QJsonObject& item,int index) {
    require(integer(item.value("index"),0,2)==index);
    const auto type=integer(item.value("type"),0,2);
    const auto fore=static_cast<qint32>(integer(item.value("fore_color"),INT32_MIN,INT32_MAX));
    const auto back=static_cast<qint32>(integer(item.value("back_color"),INT32_MIN,INT32_MAX));
    NativeConditionalStyle style{boolean(item.value("font_bold")),boolean(item.value("font_italic")),boolean(item.value("font_underline")),fore,back};
    const bool enabled=boolean(item.value("enabled"));
    if(!enabled||!usableColor(fore)||!usableColor(back))
        throw VbaRuntimeError(3251,"Conditional enable or colour semantics not supported");
    const auto first=item.value("expression1"),second=item.value("expression2"),operatorValue=item.value("operator");
    if(type==0){
        const auto op=static_cast<int>(integer(operatorValue,0,7));const bool two=op==0||op==1;
        if(!two)require(second.isNull());
        return nativeConditionalRule(op,operand(first),two?std::optional<VbaValue>(operand(second)):std::nullopt,style);
    }
    require(operatorValue.isNull()&&second.isNull());
    if(type==1)return nativeConditionalExpression(operand(first),style);
    require(first.isNull());
    throw VbaRuntimeError(3251,"Conditional focus type not supported");
}
}
// Match the *actual* source bytes and origin hash from the imported
// database artifact. The caller must pass that verified origin rather than
// an origin supplied by the reference itself. No writes or execution.
inline std::optional<NativeConditionalEvidence> nativeConditionalReferenceForObject(
        const QByteArray& evidence,const QByteArray& originalSource,const QString& originalOrigin,
        const QString& kind,const QString& name) {
    using namespace conditionalReference;
    try{
        require(evidence.size()>0&&evidence.size()<=1024*1024&&originalSource.size()>0&&originalSource.size()<=16*1024*1024&&hash(originalOrigin.toLower()));
        require(kind=="form"||kind=="report");require(!name.isEmpty()&&name.size()<=1024);
        QJsonParseError error;const auto json=QJsonDocument::fromJson(evidence,&error);
        require(error.error==QJsonParseError::NoError&&json.isObject());const auto payload=json.object();
        require(payload.value("format").toString()=="linaccess-access11-conditional-reference-v1");
        require(payload.value("view").toString()=="design"&&hash(string(payload.value("handoff_sha256"),64))&&
            string(payload.value("source_sha256"),64)==originalOrigin.toLower()&&!boolean(payload.value("records_read"))&&!boolean(payload.value("vba_requested")));
        static const QRegularExpression version("^11(?:[.,][0-9]+)*$");
        require(version.match(string(payload.value("access_version"),32)).hasMatch());
        const auto layout=parseAccessFormLayout(decodeVbaSource(originalSource));
        require((layout.kind==AccessDocumentKind::Report)==(kind=="report"));
        QMap<QString,QString> expected;
        for(const auto& control:layout.controls)if(control.conditionalFormatSeen){
            require(!control.name.isEmpty()&&!control.conditionalFormatInvalid&&!expected.contains(control.name.toCaseFolded()));
            expected.insert(control.name.toCaseFolded(),control.name);
        }
        require(!expected.isEmpty()&&expected.size()<=255);
        const auto sourceHash=QString::fromLatin1(QCryptographicHash::hash(originalSource,QCryptographicHash::Sha256).toHex());
        require(payload.value("objects").isArray());const auto objects=payload.value("objects").toArray();
        require(!objects.isEmpty()&&objects.size()<=256);QSet<QString> objectKeys;std::optional<QJsonObject> selected;
        for(const auto& value:objects){
            require(value.isObject());const auto object=value.toObject();
            const auto objectKind=string(object.value("kind"),16),objectName=string(object.value("name"),1024);
            require((objectKind=="form"||objectKind=="report")&&!objectName.isEmpty()&&hash(string(object.value("source_sha256"),64)));
            const auto key=objectKind+QChar(0)+objectName.toCaseFolded();
            require(!objectKeys.contains(key));objectKeys.insert(key);
            if(objectKind==kind&&objectName==name)selected=object;
        }
        require(selected.has_value()&&selected->value("source_sha256").toString()==sourceHash);
        NativeConditionalEvidence result;result.expected=static_cast<int>(expected.size());
        const auto status=string(selected->value("status"),32);
        if(status=="unavailable"){
            require(selected->value("controls").isUndefined());
            for(auto at=expected.cbegin();at!=expected.cend();++at)result.unavailable.insert(at.key());
            return result;
        }
        require(status=="inspected"&&selected->value("controls").isArray());
        const auto controls=selected->value("controls").toArray();require(controls.size()==expected.size());
        QSet<QString> seen;
        for(const auto& entry:controls){
            require(entry.isObject());const auto control=entry.toObject();
            const auto controlName=string(control.value("control"),64),key=controlName.toCaseFolded();
            require(expected.contains(key)&&expected.value(key)==controlName&&!seen.contains(key));seen.insert(key);
            const auto readStatus=string(control.value("status"),32);
            if(readStatus=="unavailable"){
                require(control.value("rules").isUndefined()&&control.value("count").isUndefined());result.unavailable.insert(key);continue;
            }
            require((readStatus=="read"||readStatus=="read_empty")&&control.value("rules").isArray());
            const auto count=integer(control.value("count"),0,3);const auto rules=control.value("rules").toArray();
            require(rules.size()==count&&(count==0)==(readStatus=="read_empty"));
            if(count==0){result.unavailable.insert(key);continue;}
            std::vector<NativeConditionalRule> supported;
            bool unsupported=false;
            for(int i=0;i<rules.size();++i){
                require(rules[i].isObject());
                try{supported.push_back(rule(rules[i].toObject(),i));}
                catch(const VbaRuntimeError&){unsupported=true;}
            }
            if(unsupported){result.unavailable.insert(key);continue;}
            require(supported.size()==static_cast<std::size_t>(count));result.supported.insert(key,std::move(supported));
        }
        return result;
    } catch(const std::exception&){return {};}
}

// A retry can add previously unread observations, but cannot reinterpret
// an already read rule or replace the source/object/control identity.
inline bool nativeConditionalReferenceStrictSupplement(const QJsonObject& prior,const QJsonObject& next) {
    for(const auto* key:{"format","source_sha256","handoff_sha256","access_version","view","records_read","vba_requested"})
        if(prior.value(key)!=next.value(key))return false;
    const auto indexObjects=[](const QJsonObject& packet){
        QMap<QString,QJsonObject> result;
        for(const auto& item:packet.value("objects").toArray()){
            const auto o=item.toObject();const auto key=o.value("kind").toString()+QChar(0)+o.value("name").toString();
            if(result.contains(key)||o.value("status").toString()!="inspected")return QMap<QString,QJsonObject>{};
            result.insert(key,o);
        }
        return result;
    };
    const auto indexControls=[](const QJsonObject& object){
        QMap<QString,QJsonObject> result;
        for(const auto& item:object.value("controls").toArray()){
            const auto c=item.toObject();const auto name=c.value("control").toString();
            if(name.isEmpty()||result.contains(name))return QMap<QString,QJsonObject>{};
            result.insert(name,c);
        }
        return result;
    };
    const auto previous=indexObjects(prior),incoming=indexObjects(next);
    if(previous.isEmpty()||previous.keys()!=incoming.keys())return false;
    bool added=false;
    for(auto at=previous.cbegin();at!=previous.cend();++at){
        const auto candidate=incoming.value(at.key());
        if(at->value("source_sha256")!=candidate.value("source_sha256"))return false;
        const auto old=indexControls(*at),fresh=indexControls(candidate);
        if(old.isEmpty()||old.keys()!=fresh.keys())return false;
        for(auto c=old.cbegin();c!=old.cend();++c){
            const auto observed=fresh.value(c.key());const auto before=c->value("status").toString(),after=observed.value("status").toString();
            if(before=="read"||before=="read_empty"){
                if(before!=after||c->value("count")!=observed.value("count")||c->value("rules")!=observed.value("rules"))return false;
            }else if(before=="unavailable"){
                if(after=="read"||after=="read_empty")added=true;
                else if(after!="unavailable")return false;
            }else return false;
        }
    }
    return added;
}

// Store one current, exact design-only packet against existing source
// artifacts. A strict superset may archive the former packet atomically.
// A savepoint protects an enclosing DAO/SQLite transaction; no form/report
// source, data rows, or base catalog entries are replaced.
struct NativeConditionalImport {
    int objects{},observedControls{};
    bool inserted{},supplemented{};
};
inline NativeConditionalImport nativeImportConditionalReference(QSqlDatabase db,const QByteArray& evidence) {
    using namespace conditionalReference;
    require(db.isOpen()&&evidence.size()>0&&evidence.size()<=1024*1024);
    QJsonParseError error;const auto json=QJsonDocument::fromJson(evidence,&error);
    require(error.error==QJsonParseError::NoError&&json.isObject());const auto payload=json.object();
    const auto origin=string(payload.value("source_sha256"),64);require(hash(origin)&&payload.value("objects").isArray());
    const auto objects=payload.value("objects").toArray();require(!objects.isEmpty()&&objects.size()<=256);
    const auto savepoint="la_conditional_"+QUuid::createUuid().toString(QUuid::WithoutBraces).remove('-');
    QSqlQuery command(db);
    if(!command.exec("SAVEPOINT "+savepoint))throw std::runtime_error("Could not begin conditional reference import");
    try{
        NativeConditionalImport result;QString filename;
        QMap<QString,QByteArray> exactSources;
        for(const auto& item:objects){
            require(item.isObject());const auto obj=item.toObject();
            const auto kind=string(obj.value("kind"),16),name=string(obj.value("name"),1024);
            require((kind=="form"||kind=="report")&&!name.isEmpty());
            QSqlQuery source(db);
            require(source.prepare("SELECT source_filename,source_bytes FROM main._la_access_artifacts "
                "WHERE source_sha256=? COLLATE NOCASE AND kind=? AND name=? AND status='source_only' AND format='access-saveastext' LIMIT 2"));
            source.addBindValue(origin);source.addBindValue(kind);source.addBindValue(name);
            require(source.exec()&&source.next());
            const auto sourceFilename=source.value(0).toString();const auto bytes=source.value(1).toByteArray();
            require(!source.next()&&!source.lastError().isValid()&&!sourceFilename.isEmpty());
            if(filename.isEmpty())filename=sourceFilename;else require(filename==sourceFilename);
            require(nativeConditionalReferenceForObject(evidence,bytes,origin,kind,name).has_value());
            const auto key=kind+QChar(0)+name;require(!exactSources.contains(key));exactSources.insert(key,bytes);++result.objects;
            if(obj.value("status").toString()=="inspected")for(const auto& control:obj.value("controls").toArray())
                if(control.toObject().value("status").toString()=="read")++result.observedControls;
        }
        require(result.observedControls>0);
        QSqlQuery existing(db);
        require(existing.prepare("SELECT status,format,source_bytes FROM main._la_access_artifacts "
            "WHERE source_sha256=? COLLATE NOCASE AND kind='conditional_reference' AND name='Access 11 conditional formats' LIMIT 2"));
        existing.addBindValue(origin);require(existing.exec());
        bool insertCurrent=true;
        if(existing.next()){
            require(existing.value(0).toString()=="metadata_only"&&existing.value(1).toString()=="access-conditional-design-metadata");
            const auto priorBytes=existing.value(2).toByteArray();
            require(!existing.next()&&!existing.lastError().isValid());existing.finish();
            if(priorBytes==evidence)insertCurrent=false;
            else{
                QJsonParseError oldError;const auto oldJson=QJsonDocument::fromJson(priorBytes,&oldError);
                require(oldError.error==QJsonParseError::NoError&&oldJson.isObject());
                const auto oldPayload=oldJson.object();require(nativeConditionalReferenceStrictSupplement(oldPayload,payload));
                for(const auto& item:oldPayload.value("objects").toArray()){
                    const auto prior=item.toObject();const auto kind=prior.value("kind").toString(),name=prior.value("name").toString();
                    require(nativeConditionalReferenceForObject(priorBytes,exactSources.value(kind+QChar(0)+name),origin,kind,name).has_value());
                }
                const auto priorDigest=QString::fromLatin1(QCryptographicHash::hash(priorBytes,QCryptographicHash::Sha256).toHex());
                QSqlQuery archive(db);require(archive.prepare("UPDATE main._la_access_artifacts SET kind='conditional_reference_history',name=? "
                    "WHERE source_sha256=? COLLATE NOCASE AND kind='conditional_reference' AND name='Access 11 conditional formats' AND source_bytes=?"));
                archive.addBindValue("Access 11 conditional formats ("+priorDigest+")");archive.addBindValue(origin);archive.addBindValue(priorBytes);
                require(archive.exec()&&archive.numRowsAffected()==1);result.supplemented=true;
            }
        }else{require(!existing.lastError().isValid());existing.finish();}
        if(insertCurrent){
            QSqlQuery insert(db);require(insert.prepare("INSERT INTO main._la_access_artifacts "
                "(source_sha256,source_filename,kind,name,status,format,detail,source_bytes) VALUES "
                "(?,?,'conditional_reference','Access 11 conditional formats','metadata_only','access-conditional-design-metadata','Verified exact design-only reference',?)"));
            insert.addBindValue(origin);insert.addBindValue(filename);insert.addBindValue(evidence);
            require(insert.exec()&&insert.numRowsAffected()==1);result.inserted=true;
        }
        require(command.exec("RELEASE "+savepoint));return result;
    }catch(...){
        (void)command.exec("ROLLBACK TO "+savepoint);(void)command.exec("RELEASE "+savepoint);throw;
    }
}
inline std::optional<NativeConditionalEvidence> nativeConditionalReferenceFromProject(QSqlDatabase db,
        const QByteArray& source,const QString& kind,const QString& name) {
    if(!db.isOpen()||(kind!="form"&&kind!="report"))return {};
    QSqlQuery query(db);
    if(!query.prepare("SELECT original.source_sha256,reference.source_bytes FROM main._la_access_artifacts original "
        "JOIN main._la_access_artifacts reference ON reference.source_sha256=original.source_sha256 COLLATE NOCASE "
        "WHERE original.kind=? AND original.name=? AND original.source_bytes=? AND original.status='source_only' "
        "AND original.format='access-saveastext' AND reference.kind='conditional_reference' AND reference.name='Access 11 conditional formats' "
        "AND reference.status='metadata_only' AND reference.format='access-conditional-design-metadata' LIMIT 2"))return {};
    query.addBindValue(kind);query.addBindValue(name);query.addBindValue(source);
    if(!query.exec()||!query.next())return {};
    const auto origin=query.value(0).toString();const auto evidence=query.value(1).toByteArray();
    if(query.next()||query.lastError().isValid())return {};
    return nativeConditionalReferenceForObject(evidence,source,origin,kind,name);
}
}
