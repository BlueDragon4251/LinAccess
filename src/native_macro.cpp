#include "native_macro.hpp"
#include "native_document_open.hpp"
#include "vba_source_codec.hpp"
#include <QMap>
#include <QSqlRecord>
#include <QSqlDriver>
namespace linaccess {
const QVector<NativeMacroSignature>& nativeMacroSignatures() {
    static const QVector<NativeMacroSignature> signatures{
        {"Maximize",{},0},{"Minimize",{},0},{"Restore",{},0},{"ApplyFilter",{"text","text"},0},{"ShowAllRecords",{},0},{"RepaintObject",{"long","text"},0},{"SetValue",{"text","text"},2},{"GoToControl",{"text"},1},{"Hourglass",{"boolean"},1},{"SetWarnings",{"boolean"},1},{"FindRecord",{"text","long","boolean","long","boolean","long","boolean"},1},{"FindNext",{},0},{"PrintOut",{"long","long","long","long","long","boolean"},0},{"GoToRecord",{"long","text","long","long"},0},{"MessageBox",{"text","boolean","text","text"},1},{"TransferText",{"long","text","text","text","boolean","text","long"},4},{"OutputTo",{"long","text","text","text","boolean","text","long"},4},{"TransferDatabase",{"long","text","text","long","text","text","boolean","boolean"},0},{"RunSQL",{"text","boolean"},1},{"OpenTable",{"text","long","long"},1},
        {"OpenQuery",{"text","long","long"},1},{"OpenForm",{"text","long","text","text","long","long","text"},1},
        {"OpenReport",{"text","long","text","text","long","text"},1},{"OpenModule",{"text","text"},0},{"RunCommand",{"long"},1},
        {"SelectObject",{"long","text","boolean"},2},{"Close",{"long","text","long"},0},{"DeleteObject",{"long","text"},2},{"Rename",{"text","long","text"},3},{"CopyObject",{"text","text","long","text"},0},{"RunCode",{"text"},1},{"Echo",{"boolean","text"},1},{"Requery",{"text"},0},{"StopAllMacros",{},0},{"StopMacro",{},0},{"CancelEvent",{},0},{"RunMacro",{"text","long","text"},1},
        {"MoveSize",{"long","long","long","long"},0},{"SendKeys",{"text","boolean"},1}};
    return signatures;
}
bool nativeMacroNameValid(const QString& name) {
    return !name.trimmed().isEmpty() && name.size()<=64 && name.isValidUtf16() && !name.contains(QChar(0)) && !name.contains('.') && !name.trimmed().startsWith('=') && !name.trimmed().startsWith('[');
}
bool nativeMacroCallNameValid(const QString& name) {
    const auto parts=name.split('.');if(parts.isEmpty() || parts.size()>2) return false;
    for(const auto& part:parts) if(!nativeMacroNameValid(part)) return false;return true;
}
std::optional<QString> nativeMacroRepeatExpression(const QString& value) {
    const auto expression=value.trimmed();
    if(expression.size()>4096 || !expression.isValidUtf16() || expression.contains(QChar(0))) throw VbaRuntimeError(5,"Invalid RunMacro repeat expression text");
    if(expression.isEmpty()) return {};
    if(!validVbaExpression(expression.toUtf8().toStdString())) throw VbaRuntimeError(3251,"RunMacro repeat expression syntax unsupported");
    return expression;
}

std::array<std::optional<int>,4> nativeMacroMoveSizeArguments(const std::vector<VbaValue>& arguments) {
    std::array<std::optional<int>,4> twips;
    if(arguments.size()>twips.size()) throw VbaRuntimeError(450,"MoveSize accepts at most four arguments");
    bool supplied=false;
    for(std::size_t index=0;index<arguments.size();++index) {
        const auto& argument=arguments[index];
        if(argument.kind==VbaValue::Kind::Missing) continue;
        if(argument.kind!=VbaValue::Kind::Number || !std::isfinite(argument.number)
            || std::trunc(argument.number)!=argument.number)
            throw VbaRuntimeError(13,"MoveSize requires whole twips");
        if(argument.number<std::numeric_limits<qint16>::min() || argument.number>std::numeric_limits<qint16>::max())
            throw VbaRuntimeError(6,"MoveSize exceeds the supported twips range");
        if(index>=2 && argument.number<=0) throw VbaRuntimeError(5,"MoveSize dimensions must be positive");
        twips[index]=static_cast<int>(argument.number);
        supplied=true;
    }
    if(!supplied) throw VbaRuntimeError(450,"MoveSize requires at least one argument");
    return twips;
}

QVector<NativeMacroAction> parseNativeMacro(const QJsonObject& definition,const QString& requestedGroup) {
    if(definition.size()!=2) throw VbaRuntimeError(3251,"Unknown native macro attributes are not supported");
    if(QJsonDocument(definition).toJson(QJsonDocument::Compact).size()>1024*1024) throw VbaRuntimeError(3035,"Native macro size limit exceeded");
    if(definition.value("version")==QJsonValue(2)) {
        if(!definition.value("groups").isArray()) throw VbaRuntimeError(3251,"Native macro groups require an ordered list");
        const auto groups=definition.value("groups").toArray();if(groups.isEmpty() || groups.size()>64) throw VbaRuntimeError(3251,"Native macro group count requires 1 to 64");
        QStringList names;QVector<NativeMacroAction> selected;int total=0;
        for(const auto& value:groups) {
            if(!value.isObject()) throw VbaRuntimeError(13,"Invalid native submacro");const auto group=value.toObject();const auto name=group.value("name").toString();
            if(group.size()!=2 || name!=name.trimmed() || !nativeMacroNameValid(name) || !group.value("actions").isArray()) throw VbaRuntimeError(3251,"Invalid native submacro definition");
            if(names.contains(name,Qt::CaseInsensitive)) throw VbaRuntimeError(3251,"Duplicate native submacro name");
            QVector<NativeMacroAction> actions;try {actions=parseNativeMacro(QJsonObject{{"version",1},{"actions",group.value("actions")}});}catch(const VbaRuntimeError& error) {throw VbaRuntimeError(error.number,"Teilmakro "+name.toStdString()+": "+error.what(),error.source,error.helpFile,error.helpContext);}total+=actions.size();if(total>256) throw VbaRuntimeError(3251,"Native macro groups exceed 256 total actions");
            if((requestedGroup.isEmpty() && names.isEmpty()) || name.compare(requestedGroup,Qt::CaseInsensitive)==0) selected=actions;
            names.append(name);
        }
        if(selected.isEmpty()) throw VbaRuntimeError(2485,"Native submacro not found");return selected;
    }
    if(!requestedGroup.isEmpty()) throw VbaRuntimeError(2485,"Native macro has no named submacros");
    if(definition.value("version")!=QJsonValue(1) || !definition.value("actions").isArray()) throw VbaRuntimeError(3251,"Unsupported native macro definition");
    const auto entries=definition.value("actions").toArray();
    if(entries.isEmpty() || entries.size()>256) throw VbaRuntimeError(3251,"Native macros require 1 to 256 actions");
    QVector<NativeMacroAction> actions;bool conditionalBlock=false;
    for(const auto& entry:entries) {
        if(!entry.isObject()) throw VbaRuntimeError(13,"Invalid native macro action");
        const auto object=entry.toObject();if(object.size()<2 || object.size()>3 || (object.size()==3 && !object.contains("condition"))) throw VbaRuntimeError(3251,"Unknown native macro action attributes are not supported");const auto name=object.value("action").toString();
        const NativeMacroSignature* signature=nullptr;
        for(const auto& candidate:nativeMacroSignatures()) if(candidate.name.compare(name,Qt::CaseInsensitive)==0) {signature=&candidate;break;}
        if(!signature) throw VbaRuntimeError(3251,"Native macro action is not implemented");
        if(!object.value("arguments").isArray()) throw VbaRuntimeError(13,"Native macro arguments require a list");
        const auto arguments=object.value("arguments").toArray();
        if(arguments.size()<signature->required || arguments.size()>signature->types.size()) throw VbaRuntimeError(450,"Native macro action argument count invalid");
        NativeMacroAction action{signature->name,{},std::nullopt};
        if(object.contains("condition")) {
            if(!object.value("condition").isString()) throw VbaRuntimeError(13,"Native macro condition requires an expression string");
            const auto condition=object.value("condition").toString().trimmed();
            if(condition.size()>4096 || !condition.isValidUtf16() || condition.contains(QChar(0))) throw VbaRuntimeError(5,"Invalid native macro condition text");
            if(!condition.isEmpty()) {
                if(condition=="...") {if(!conditionalBlock) throw VbaRuntimeError(3251,"Macro condition continuation requires a preceding conditional block");}
                else if(!validVbaExpression(condition.toUtf8().toStdString())) throw VbaRuntimeError(3251,"Native macro condition syntax unsupported");
                action.condition=condition;
            }
        }
        for(int index=0;index<arguments.size();++index) {
            const auto value=arguments[index];const auto type=signature->types[index];
            if(index>=signature->required && value.isNull()) {action.arguments.push_back(VbaValue::missing());continue;}
            if(type=="text" && value.isString()) {
                const auto text=value.toString();if(text.size()>262144 || !text.isValidUtf16() || text.contains(QChar(0))) throw VbaRuntimeError(5,"Invalid native macro text");
                if(index==0 && signature->required && text.trimmed().isEmpty()) throw VbaRuntimeError(5,"Native macro target cannot be empty");
                if(signature->name=="MessageBox") {
                    if(index==0) {if(text.size()>255) throw VbaRuntimeError(5,"MessageBox message argument exceeds 255 characters");if(text.startsWith('=' ) && !validVbaExpression(text.mid(1).toUtf8().toStdString())) throw VbaRuntimeError(3251,"MessageBox expression syntax unsupported");}
                    if(index==2 && !QStringList{"none","critical","warning?","warning!","information",""}.contains(text.toCaseFolded())) throw VbaRuntimeError(5,"MessageBox requires a supported named message type");
                }
                if(signature->name=="ApplyFilter" && index==1 && text.size()>256) throw VbaRuntimeError(5,"ApplyFilter macro condition exceeds 256 characters");
                if(signature->name=="SetValue") {if(index==0) (void)nativeMacroSetValueTarget(text);else (void)nativeMacroSetValueExpression(text);}
                if(signature->name=="RunCode") (void)nativeMacroFunctionName(text);
                if(signature->name=="RunMacro" && index==2) (void)nativeMacroRepeatExpression(text);
                action.arguments.push_back(VbaValue::string(text.toUtf8().toStdString()));
            } else if(type=="boolean" && value.isBool()) action.arguments.push_back(VbaValue::logical(value.toBool()));
            else if(type=="long" && value.isDouble() && std::isfinite(value.toDouble()) && std::trunc(value.toDouble())==value.toDouble()
                && value.toDouble()>=std::numeric_limits<qint32>::min() && value.toDouble()<=std::numeric_limits<qint32>::max()) action.arguments.push_back(VbaValue::longInteger(static_cast<qint32>(value.toDouble())));
            else throw VbaRuntimeError(13,"Native macro action argument type invalid");
        }
        if(action.name=="MoveSize") (void)nativeMacroMoveSizeArguments(action.arguments);
        if(action.name=="SendKeys") {
            // Validate the entire sequence before an earlier action can change data.
            // Only literal text after an unconditional focus request is supported.
            const auto keys=QString::fromStdString(action.arguments.front().asText());
            static const QRegularExpression literals(R"(\A(?:[\p{L}\p{N} .,]|\{[a-zA-Z0-9]\})+\z)");
            if(actions.isEmpty() || actions.back().name!="GoToControl" || actions.back().condition ||
               action.condition || keys.size()>255 || !literals.match(keys).hasMatch())
                throw VbaRuntimeError(3251,"Macro SendKeys requires literal text immediately after GoToControl");
        }
        if(action.name=="OpenModule") {
            const auto request=nativeModuleOpenArguments(action.arguments);
            if(request.name.size()>64 || request.procedure.size()>255) throw VbaRuntimeError(5,"Invalid OpenModule name");
        }
        conditionalBlock=action.condition.has_value();actions.push_back(std::move(action));
    }
    return actions;
}
namespace {
// Access exports a sequence of grid rows. Keep this grammar separate from the
// native document parser, then validate the entire converted document there.
QString macroFragment(const QString& text) {
    if(text.size()<2 || text.front()!='"' || text.back()!='"')
        throw VbaRuntimeError(3251,"SaveAsText macro property requires quoted text");
    QString result;
    for(qsizetype i=1;i<text.size()-1;++i) {
        const auto ch=text.at(i);
        if(ch=='"') throw VbaRuntimeError(3251,"Unexpected quote in SaveAsText macro");
        if(ch!='\\') {result+=ch;continue;}
        if(++i>=text.size()-1) throw VbaRuntimeError(3251,"Incomplete SaveAsText escape");
        if(text.at(i)=='\\' || text.at(i)=='"') result+=text.at(i);
        else {
            const auto code=text.mid(i,3);
            if(code=="015") result+='\r';
            else if(code=="012") result+='\n';
            else if(code=="011") result+='\t';
            else throw VbaRuntimeError(3251,"Unsupported SaveAsText macro escape");
            i+=2;
        }
    }
    return result;
}

QJsonArray macroArguments(const QString& action,const QStringList& arguments) {
    const NativeMacroSignature* signature=nullptr;
    for(const auto& candidate:nativeMacroSignatures())
        if(candidate.name.compare(action,Qt::CaseInsensitive)==0) {signature=&candidate;break;}
    if(!signature) throw VbaRuntimeError(3251,"Unsupported SaveAsText macro action");
    if(arguments.size()>signature->types.size()) throw VbaRuntimeError(450,"Too many SaveAsText macro arguments");
    QJsonArray converted;
    for(qsizetype i=0;i<arguments.size();++i) {
        const auto& value=arguments.at(i);
        const auto& type=signature->types.at(i);
        if(value.isEmpty() && i>=signature->required) converted.append(QJsonValue::Null);
        else if(type=="boolean") {
            if(value=="-1" || value.compare("Yes",Qt::CaseInsensitive)==0) converted.append(true);
            else if(value=="0" || value.compare("No",Qt::CaseInsensitive)==0) converted.append(false);
            else throw VbaRuntimeError(13,"Unsupported SaveAsText Boolean");
        } else if(type=="long") {
            bool valid=false;
            const auto number=value.toInt(&valid,10);
            if(!valid) throw VbaRuntimeError(13,"SaveAsText macro argument requires a Long");
            converted.append(number);
        } else if(signature->name=="MessageBox" && i==2 && value=="0") converted.append("None");
        else {
            const bool expression=(signature->name=="MessageBox" && i==0) || (signature->name=="SetValue" && i==1);
            if(value.trimmed().startsWith('=') && !expression)
                throw VbaRuntimeError(3251,"Dynamic SaveAsText macro arguments unsupported");
            converted.append(value);
        }
    }
    return converted;
}
}

// Classic standalone SaveAsText macros only. XML-backed macros can encode
// extra control flow absent from their compatibility grid, so refuse them.
QJsonObject decodeAccessMacroSource(const QByteArray& bytes) {
    if(bytes.size()>1024*1024) throw VbaRuntimeError(3035,"SaveAsText macro size limit exceeded");
    const auto text=decodeVbaSource(bytes);
    if(!text.isValidUtf16() || text.contains(QChar(0)) || text.contains(QChar::ReplacementCharacter))
        throw VbaRuntimeError(13,"Invalid SaveAsText macro encoding");
    if(text.count('\n')>32768) throw VbaRuntimeError(3035,"SaveAsText macro line limit exceeded");
    const auto lines=text.split('\n');
    QMap<QString,int> header;
    QJsonArray groups,actions;
    QString group;
    int rows=0;
    const auto finishGroup=[&] {
        if(actions.isEmpty()) throw VbaRuntimeError(3251,"Empty SaveAsText macro group");
        groups.append(QJsonObject{{"name",group},{"actions",actions}});
        actions=QJsonArray{};
    };
    for(qsizetype index=0;index<lines.size();++index) {
        const auto line=lines.at(index).trimmed();
        if(line.isEmpty()) continue;
        if(!rows && line!="Begin") {
            const auto equals=line.indexOf('=');
            const auto key=line.left(equals).trimmed();
            bool valid=false;
            const auto value=line.mid(equals+1).trimmed().toInt(&valid,10);
            if(!valid || value<0 || header.contains(key) ||
               !((key=="Version" && value<=196611) || (key=="ColumnsShown" && value<=15) ||
                 (key=="PublishOption" && value<=2)))
                throw VbaRuntimeError(3251,"Invalid SaveAsText macro header");
            header.insert(key,value);
            continue;
        }
        if(line!="Begin" || !header.contains("Version") || !header.contains("ColumnsShown"))
            throw VbaRuntimeError(3251,"Expected a SaveAsText macro row");
        if(++rows>1024) throw VbaRuntimeError(3035,"SaveAsText macro row limit exceeded");
        QMap<QString,QString> fields;
        QStringList arguments;
        for(++index;index<lines.size();++index) {
            const auto property=lines.at(index).trimmed();
            if(property=="End") break;
            if(property.isEmpty()) continue;
            const auto equals=property.indexOf('=');
            const auto key=property.left(equals).trimmed();
            if(equals<1 || (key!="Action" && key!="Argument" && key!="MacroName" && key!="Condition" && key!="Comment") ||
               fields.contains(key)) throw VbaRuntimeError(3251,"Invalid SaveAsText macro row property");
            QString value=macroFragment(property.mid(equals+1).trimmed());
            while(index+1<lines.size() && lines.at(index+1).trimmed().startsWith('"'))
                value+=macroFragment(lines.at(++index).trimmed());
            if(key=="Argument") {
                if(arguments.size()>=8) throw VbaRuntimeError(450,"Too many SaveAsText macro arguments");
                arguments.append(value);
            } else fields.insert(key,value);
        }
        if(index==lines.size()) throw VbaRuntimeError(3251,"Unterminated SaveAsText macro row");
        if(fields.value("Comment").trimmed().startsWith("_AXL:",Qt::CaseInsensitive))
            throw VbaRuntimeError(3251,"XML-backed SaveAsText macros unsupported");
        if(!fields.value("MacroName").isEmpty()) {
            if(!group.isEmpty()) finishGroup();
            else if(!actions.isEmpty()) throw VbaRuntimeError(3251,"Mixed named and unnamed SaveAsText macros");
            group=fields.value("MacroName");
        }
        auto action=fields.value("Action");
        if(action.isEmpty()) {
            if(!arguments.isEmpty() || !fields.value("Condition").isEmpty())
                throw VbaRuntimeError(3251,"SaveAsText macro row has no action");
            continue;
        }
        if(action.compare("MsgBox",Qt::CaseInsensitive)==0) action="MessageBox";
        QJsonObject entry{{"action",action},{"arguments",macroArguments(action,arguments)}};
        if(fields.contains("Condition")) entry.insert("condition",fields.value("Condition"));
        actions.append(entry);
    }
    if(group.isEmpty()) return {{"version",1},{"actions",actions}};
    finishGroup();
    return {{"version",2},{"groups",groups}};
}

namespace {
const QString importedSourceFilter="kind='macro' AND status='source_only' AND format='access-saveastext' AND length(CAST(source_bytes AS BLOB))>0";
QString macroCatalogMatch(QSqlDatabase database,const QString& requested,bool imported) {
    const auto table=imported ? QString("_la_access_artifacts") : QString("_la_objects");
    QSqlQuery catalog(database);
    catalog.prepare("SELECT type FROM main.sqlite_schema WHERE name=? COLLATE NOCASE LIMIT 1");
    catalog.addBindValue(table);
    if(!catalog.exec()) throw VbaRuntimeError(3146,"Native macro catalog unavailable");
    if(!catalog.next()) {
        if(catalog.lastError().isValid()) throw VbaRuntimeError(3146,"Native macro catalog read failed");
        return {};
    }
    if(catalog.value(0).toString()!="table") throw VbaRuntimeError(3146,"Physical macro catalog required");
    catalog.finish();
    if(imported) {
        // Older metadata-only catalogs have no source format or status.
        if(!catalog.exec("SELECT * FROM main._la_access_artifacts LIMIT 0"))
            throw VbaRuntimeError(3146,"Imported macro catalog unavailable");
        const auto schema=catalog.record();
        if(!schema.contains("status") || !schema.contains("format")) return {};
        catalog.finish();
    }
    QSqlQuery names(database);
    names.setForwardOnly(true);
    if(!names.exec("SELECT name FROM main."+table+" WHERE "+(imported ? importedSourceFilter : QString("kind='macro'"))))
        throw VbaRuntimeError(3146,"Native macro catalog unavailable");
    QElapsedTimer timer;timer.start();int count=0;QString found;
    while(names.next()) {
        if(++count>1000000) throw VbaRuntimeError(3251,"Native macro catalog limit exceeded");
        if(timer.hasExpired(5000)) throw VbaRuntimeError(3035,"Native macro catalog deadline exceeded");
        const auto candidate=names.value(0).toString();
        if(candidate.compare(requested,Qt::CaseInsensitive)==0) {if(!found.isEmpty()) throw VbaRuntimeError(3251,"Native macro name is ambiguous");found=candidate;}
    }
    if(names.lastError().isValid()) throw VbaRuntimeError(3146,"Native macro catalog read failed");return found;
}
}
QString nativeMacroCatalogName(QSqlDatabase database,const QString& requested) {
    // Startup and editor ownership always use the native catalog alone.
    return macroCatalogMatch(database,requested,false);
}

QVector<NativeMacroAction> loadNativeMacro(QSqlDatabase database,const QString& name,QByteArray* revision) {
    if(revision) revision->clear();
    if(!nativeMacroCallNameValid(name)) throw VbaRuntimeError(3251,"Invalid native macro call name");
    const auto parts=name.split('.');
    auto canonical=nativeMacroCatalogName(database,parts[0]);
    const bool imported=canonical.isEmpty();
    // A native AutoExec may invoke other native macros. Do not silently
    // extend that startup chain to newly imported source.
    if(imported && !database.driver()->property("la_native_autoexec_active").toBool())
        canonical=macroCatalogMatch(database,parts[0],true);
    if(canonical.isEmpty()) throw VbaRuntimeError(2485,"Native macro not found");
    const auto field=imported ? QString("source_bytes") : QString("definition");
    const auto table=imported ? QString("_la_access_artifacts WHERE ")+importedSourceFilter : QString("_la_objects WHERE kind='macro'");
    QSqlQuery query(database);
    query.prepare("SELECT length(CAST("+field+" AS BLOB)), CASE WHEN length(CAST("+field+" AS BLOB))<=1048576 THEN "+
                  field+" END FROM main."+table+" AND name=? COLLATE BINARY LIMIT 2");
    query.addBindValue(canonical);
    if(!query.exec()) throw VbaRuntimeError(3146,"Native macro catalog unavailable");
    if(!query.next()) throw VbaRuntimeError(2485,"Native macro not found");
    if(query.value(0).toLongLong()>1024*1024) throw VbaRuntimeError(3035,"Native macro size limit exceeded");
    const auto bytes=query.value(1).toByteArray();
    if(query.next()) throw VbaRuntimeError(3251,"Native macro name is ambiguous");
    if(query.lastError().isValid()) throw VbaRuntimeError(3146,"Native macro catalog read failed");
    const auto reviewed=database.driver()->property("la_reviewed_macro_name").toString();
    if(!reviewed.isEmpty() && reviewed.compare(canonical,Qt::CaseInsensitive)==0 &&
       (!imported || database.driver()->property("la_reviewed_macro_source").toByteArray()!=bytes))
        throw VbaRuntimeError(3420,"Reviewed macro source changed");
    if(revision) *revision=bytes;
    const auto group=parts.value(1);
    if(imported) return parseNativeMacro(decodeAccessMacroSource(bytes),group);
    QJsonParseError error;
    const auto document=QJsonDocument::fromJson(bytes,&error);
    if(error.error!=QJsonParseError::NoError || !document.isObject()) throw VbaRuntimeError(13,"Invalid native macro document");
    return parseNativeMacro(document.object(),group);
}
}
