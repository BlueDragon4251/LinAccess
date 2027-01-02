#pragma once
#include "vba_analyzer.hpp"
#include "vba_conditional.hpp"
#include "native_form_events.hpp"
#include "native_form_controls.hpp"
#include "native_conditional_design.hpp"
#include "native_row_source_type.hpp"
#include "access_query.hpp"
#include "native_joined_query.hpp"
#include "access_table_import.hpp"
#include "access_autonumber.hpp"
#include "native_source_view.hpp"
#include "native_form_options.hpp"
#include "native_schema_editor.hpp"
#include "native_document_precision.hpp"
#include "native_table_lookup.hpp"
#include "native_continuous_combo_lookup.hpp"
#include "vba_runtime.hpp"
#include "vba_qt_value.hpp"
#include <QByteArray>
#include <QJsonArray>
#include <QJsonDocument>
#include <QJsonObject>
#include <QSet>
#include <QSqlDatabase>
#include <QSqlQuery>
#include <QSqlError>
#include <QSqlDriver>
#include <sqlite3.h>
#include <QSqlRecord>
#include <QSqlIndex>
#include <array>
#include <cmath>
#include <functional>

namespace linaccess {
struct NativeStoredForm { QString name; QByteArray layout,code; bool parameterized{},authoredActions{},linkedCurrentOnly{}; };

inline bool nativeFormHasAuthoredActions(const QJsonObject& definition) {
    if(!definition.value("vba").toString().trimmed().isEmpty() || !definition.value("original_vba_base64").toString().isEmpty() ||
       !definition.value("events").toObject().isEmpty() || !definition.value("field_events").toObject().isEmpty() || definition.value("timer_interval").toInt()>0)return true;
    for(const auto& item:definition.value("controls").toArray()){
        const auto control=item.toObject();
        if(!control.value("onclick").toString().trimmed().isEmpty()||
           nativeRowSourceCallbackType(control.value("row_source_type").toString()))return true;
    }
    return false;
}
inline bool nativeFormLinkedCurrentOnly(const QJsonObject& definition) {
    if(!definition.value("original_vba_base64").toString().isEmpty() || !definition.value("field_events").toObject().isEmpty() || definition.value("timer_interval").toInt()>0)return false;
    for(const auto& item:definition.value("controls").toArray()){
        const auto control=item.toObject();
        if(!control.value("onclick").toString().trimmed().isEmpty()||
           nativeRowSourceCallbackType(control.value("row_source_type").toString()))return false;
    }
    const auto events=definition.value("events").toObject();for(auto it=events.begin();it!=events.end();++it) {
        if(it.key().compare("OnCurrent",Qt::CaseInsensitive)!=0 || it.value().toString().compare("[Event Procedure]",Qt::CaseInsensitive)!=0)return false;
    }
    const auto code=definition.value("vba").toString().toUtf8();if(code.isEmpty())return false;
    const auto analysis=analyzeVba(preprocessVbaConditional(std::string_view(code.constData(),static_cast<size_t>(code.size()))));
    return analysis.procedures.size()==1 && QString::fromStdString(analysis.procedures.front().name).compare("Form_Current",Qt::CaseInsensitive)==0 && QString::fromStdString(analysis.procedures.front().kind).compare("Sub",Qt::CaseInsensitive)==0;
}
// Native designer metadata for automatically generated bound TextBoxes.
// No access-right or encryption semantics are implied by input presentation.
inline bool nativeFormDateMaskType(QStringView type) {
    return type.compare(u"DATE",Qt::CaseInsensitive)==0||type.compare(u"DATETIME",Qt::CaseInsensitive)==0;
}
inline QJsonObject nativeBoundFieldOptions(const QJsonValue& value,const QStringList& fields) {
    if(value.isUndefined()) return {};
    if(!value.isObject() || value.toObject().size()>255) throw VbaRuntimeError(5,"Invalid bound field options");
    QSet<QString> known;for(const auto& field:fields) known.insert(field.toCaseFolded());
    QJsonObject result;const auto body=value.toObject();
    for(auto it=body.begin();it!=body.end();++it) {
        const auto key=it.key().toCaseFolded();
        if(!known.contains(key) || result.contains(key) || !it.value().isObject()) throw VbaRuntimeError(5,"Unknown or duplicate bound field options");
        const auto options=it.value().toObject();QJsonObject normalized;
        for(auto property=options.begin();property!=options.end();++property) {
            if(property.key()=="locked" || property.key()=="enabled" || property.key()=="tab_stop" || property.key()=="enter_key_behavior") {
                if(!property.value().isBool()) throw VbaRuntimeError(13,"Bound field state requires a Boolean");
            } else if(property.key()=="input_mask") {
                if(!property.value().isString() || (!property.value().toString().isEmpty() &&
                   property.value().toString()!="Password"&&property.value().toString()!="99/99/00;0"))
                    throw VbaRuntimeError(3251,"Unsupported native bound field input mask");
            } else if(property.key()=="control_tip_text") {
                if(!property.value().isString())throw VbaRuntimeError(13,"Bound field ControlTipText requires text");
                const auto tip=property.value().toString();
                if(tip.size()>255||!tip.isValidUtf16()||tip.contains(QChar::Null)||tip.contains('\n')||tip.contains('\r'))
                    throw VbaRuntimeError(5,"Invalid bound field ControlTipText");
            } else throw VbaRuntimeError(5,"Unknown bound field property");
            normalized.insert(property.key(),property.value());
        }
        result.insert(key,normalized);
    }
    return result;
}


inline bool nativeFormLookupPhysicalSource(QSqlDatabase db,const QString& table) {return nativeDocumentPhysicalSource(db,table);}

inline QJsonObject nativeBoundFieldLookups(const QJsonValue& value,const QStringList& fields,QSqlDatabase db,const QString& table) {
    if(value.isUndefined())return {};
    if(!value.isObject()||value.toObject().size()>255)throw VbaRuntimeError(5,"Invalid bound lookup catalog");
    if(value.toObject().isEmpty())return {};
    if(!nativeFormLookupPhysicalSource(db,table))throw VbaRuntimeError(3251,"Bound lookup requires a physical form table");
    QSet<QString> known;for(const auto& field:fields)known.insert(field.toCaseFolded());
    const auto types=sqliteColumnTypes(db,table);const auto body=value.toObject();QJsonObject result;
    for(auto it=body.constBegin();it!=body.constEnd();++it) {
        const auto key=it.key().toCaseFolded();
        if(!known.contains(key)||result.contains(key))throw VbaRuntimeError(5,"Unknown or repeated bound lookup field");
        QJsonObject configuration;try{configuration=checkedNativeLookupPresentation(it.value());}
        catch(const std::exception&){throw VbaRuntimeError(3251,"Invalid bound lookup definition");}
        if(!nativeTableLookup(db,configuration,types.value(key)))throw VbaRuntimeError(3251,"Bound lookup source is unsupported");
        result.insert(key,configuration);
    }
    return result;
}
// Access table Lookup properties are copied when a new bound control is
// generated. Previously authored controls retain their original snapshot
// (or their original TextBox) even when the table's design changes.
inline QJsonObject inheritedNativeFormLookups(QSqlDatabase db,const QString& table,const QJsonArray& selected,const QJsonObject& previous,const QJsonObject& options={},const QJsonObject& overrides={}) {
    QJsonObject result;const bool same=previous.value("table").toString().compare(table,Qt::CaseInsensitive)==0;
    QSet<QString> priorFields,selectedFields;
    if(same)for(const auto& item:previous.value("fields").toArray())priorFields.insert(item.toString().toCaseFolded());
    for(const auto& item:selected)selectedFields.insert(item.toString().toCaseFolded());
    for(auto it=overrides.constBegin();it!=overrides.constEnd();++it) {
        if(!selectedFields.contains(it.key())||(it.value()!="text"&&it.value()!="inherit"))
            throw VbaRuntimeError(5,"Invalid bound lookup override");
    }
    const auto prior= same?previous.value("field_lookups").toObject():QJsonObject{};
    const bool physical=nativeFormLookupPhysicalSource(db,table);
    const auto display=physical?nativeTableFieldDisplayProperties(db,table):QMap<QString,NativeFieldDisplayProperties>{};
    const auto types=physical?sqliteColumnTypes(db,table):QMap<QString,QString>{};
    for(const auto& item:selected) {
        const auto key=item.toString().toCaseFolded(),mode=overrides.value(key).toString();
        if(mode=="text")continue;
        const bool explicitRefresh=mode=="inherit";
        if(!explicitRefresh&&priorFields.contains(key)) {if(prior.contains(key))result.insert(key,prior.value(key));continue;}
        const auto fail=[&]{if(explicitRefresh)throw VbaRuntimeError(3251,"Nachschlagefeld kann nicht übernommen werden: "+item.toString().toStdString());};
        if(!physical||!options.value(key).toObject().value("input_mask").toString().isEmpty()){fail();continue;}
        const auto observed=display.value(key).sourcePresentation;if(!observed||observed->value("displaycontrol")!=111){fail();continue;}
        QJsonObject configuration;
        for(const auto& property:{"displaycontrol","rowsourcetype","rowsource","boundcolumn","columncount","columnheads","columnwidths","limittolist"})
            if(observed->contains(property))configuration.insert(property,observed->value(property));
        bool supported=false;
        try{
            (void)checkedNativeLookupPresentation(configuration);
            const auto source=configuration.value("rowsource").toString();
            if(!source.contains(QChar(10))&&!source.contains(QChar(13)))supported=nativeTableLookup(db,configuration,types.value(key)).has_value();
        }catch(const std::exception&){/* Unsupported or missing original lookup remains a TextBox unless explicitly requested. */}
        if(supported)result.insert(key,configuration);else fail();
    }
    return result;
}

// Prepare real field metadata only; SELECT expressions are never evaluated here.
inline QStringList nativeFormSourceColumns(QSqlDatabase database,const QString& source,bool* parameterized=nullptr,QVector<QString>* columnTypes=nullptr) {
    if(parameterized) *parameterized=false;
    if(!database.isOpen() || source.isEmpty() || source.contains(QChar::Null))
        throw VbaRuntimeError(3251,"Native form data source unavailable");
    if(database.tables(QSql::Tables).contains(source,Qt::CaseInsensitive)) {
        QStringList columns; const auto record=database.record(source);
        const auto types=columnTypes?sqliteColumnTypes(database,source):QMap<QString,QString>{};if(columnTypes)columnTypes->clear();
        for(int index=0;index<record.count();++index){columns.append(record.fieldName(index));if(columnTypes)columnTypes->append(types.value(record.fieldName(index).toCaseFolded()));}
        return columns;
    }
    if(installAccessQueryViews(database)<0) throw VbaRuntimeError(3251,"Native form query views are busy");
    QString query=source;
    if(database.tables(QSql::Views).contains(source,Qt::CaseInsensitive)) {
        auto name=source; name.replace(']',"]]"); query="SELECT * FROM ["+name+"]";
    } else if(!source.trimmed().startsWith("SELECT",Qt::CaseInsensitive)
        && !source.trimmed().startsWith("PARAMETERS",Qt::CaseInsensitive)) query=accessQuerySource(database,source);
    const auto plan=compileAccessQuery(query);
    if(!plan.makeTable.isEmpty() || !plan.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive))
        throw VbaRuntimeError(3251,"Native form requires a read-only SELECT source");
    if(parameterized) *parameterized=!plan.parameters.isEmpty();
    return accessQueryColumns(database,plan,columnTypes);
}

// Physical ACE attachment snapshots are archives, not editable form sources.
inline bool nativeFormWritableTable(QSqlDatabase database,const QString& source) {
    if(source.isEmpty() || !database.tables(QSql::Tables).contains(source,Qt::CaseInsensitive)) return false;
    try {return !aceAttachmentTableArchive(database,source).has_value();}
    catch(const std::exception&) {throw VbaRuntimeError(3251,"ACE attachment snapshot protection cannot be verified");}
}

struct NativeFormQueryWriteProof {
    QString sql,table,predicate,ordering;
    QStringList physicalFields,visibleFields,physicalSortFields;
    bool completeUnaliased{},parameterized{},joined{};
    QString parameterSource;
    qint64 schemaVersion{};
};
// Reuse the checked single-source and single-target INNER JOIN physical
// projection proofs. Only explicit native form authoring enables this
// existing-row write adapter; arbitrary joined/mixed projections and
// temporary views are not themselves a physical write target.
inline NativeFormQueryWriteProof nativeFormQueryWriteProof(QSqlDatabase db,const QString& source,const QMap<QString,QVariant>* parameterValues=nullptr) {
    if(source.trimmed().isEmpty() || db.tables(QSql::Tables).contains(source,Qt::CaseInsensitive))
        throw VbaRuntimeError(3251,"Form query edit source must be a saved or inline selection");
    NativeFormQueryWriteProof proof;
    proof.sql=(source.trimmed().startsWith("SELECT",Qt::CaseInsensitive) || source.trimmed().startsWith("PARAMETERS",Qt::CaseInsensitive))?source:accessQuerySource(db,source);
    const auto plan=compileAccessQuery(proof.sql);proof.parameterized=!plan.parameters.isEmpty();proof.parameterSource=plan.source;
    QMap<QString,QVariant> prepareOnly;
    if(proof.parameterized && !parameterValues) {
        for(const auto& item:plan.parameters) {
            const auto value=QSet<QString>{"text","varchar","char"}.contains(item.type)?QVariant(QStringLiteral("")):
               QSet<QString>{"date","datetime"}.contains(item.type)?QVariant(QStringLiteral("2000-01-01")):QVariant(0);
            prepareOnly.insert(item.name.toCaseFolded(),value);
        }
        parameterValues=&prepareOnly;
    }
    QVector<QPair<int,Qt::SortOrder>> order;QVector<AccessQueryColumn> projection;
    try{proof.table=editableAccessQueryTable(db,proof.sql,&proof.predicate,&order,&projection,proof.parameterized?parameterValues:nullptr);}
    catch(const VbaRuntimeError& error) {
        if(error.number!=3251)throw;
        proof.table=editableAccessJoinedQueryTable(db,proof.sql,&proof.predicate,&order,&projection,proof.parameterized?parameterValues:nullptr);
        if(proof.predicate.isEmpty())throw VbaRuntimeError(3251,"Joined form requires the checked lookup membership predicate");
        proof.joined=true;
    }
    const auto columns=db.record(proof.table);QStringList clauses;
    proof.completeUnaliased=projection.size()==columns.count();
    QSet<QString> projectedPhysical;
    for(int i=0;i<projection.size();++i) {
        const auto& field=projection[i];const auto physical=columns.fieldName(field.column);
        if(physical.isEmpty()) throw VbaRuntimeError(3251,"Form query field mapping is unavailable");
        proof.physicalFields.append(physical);proof.visibleFields.append(field.alias.isEmpty()?physical:field.alias);
        projectedPhysical.insert(physical.toCaseFolded());
        proof.completeUnaliased &= field.column==i && field.alias.isEmpty();
    }
    const auto pk=db.primaryIndex(proof.table);
    if(pk.count()==0) throw VbaRuntimeError(3251,"Form query primary key unavailable");
    for(int i=0;i<pk.count();++i) if(!projectedPhysical.contains(pk.fieldName(i).toCaseFolded()))
        throw VbaRuntimeError(3251,"Editable form projection must include every primary-key field");
    const auto quote=[](QString name){name.replace('"',"\"\"");return '"'+name+'"';};
    for(const auto& item:order) {
        // Partial/aliased projections may expose an output alias with the
        // same name as a different physical sort column. Qualify it.
        const auto physical=columns.fieldName(item.first);
        if(physical.isEmpty())throw VbaRuntimeError(3251,"Form query sort field unavailable");
        proof.physicalSortFields.append(physical);
        const auto field=(proof.completeUnaliased?QString{}:quote(proof.table)+'.')+quote(physical);
        clauses.append(field+(item.second==Qt::DescendingOrder?" DESC":" ASC"));
    }
    if(!clauses.isEmpty()) proof.ordering=" ORDER BY "+clauses.join(',');
    QSqlQuery generation(db);
    if(!generation.exec("PRAGMA main.schema_version") || !generation.next()) throw VbaRuntimeError(3146,"Form query schema generation unavailable");
    proof.schemaVersion=generation.value(0).toLongLong();
    return proof;
}
inline bool nativeFormWritableQuery(QSqlDatabase db,const QString& source) {
    try {(void)nativeFormQueryWriteProof(db,source);return true;}
    catch(const VbaRuntimeError&) {return false;}
}
inline bool nativeFormCompleteProjection(QSqlDatabase db,const QString& source) {
    try {return nativeFormQueryWriteProof(db,source).completeUnaliased;}
    catch(const VbaRuntimeError&) {return false;}
}
inline bool nativeFormUnfilteredQuery(QSqlDatabase db,const QString& source) {
    try {const auto proof=nativeFormQueryWriteProof(db,source);return proof.predicate.isEmpty() && proof.completeUnaliased;}
    catch(const VbaRuntimeError&) {return false;}
}
// The designer and the final stored-form loader share the same closed
// physical projection/filter proof as runtime DAO DataEntry. Ordinary
// read-only source views are not restricted by this extra authoring check.
inline bool nativeEntryStartViewProof(QSqlDatabase db,const QString& source,const NativeFormOptions& options,const NativeSourceView& view,bool writableTable,bool fullQueryWrites) {
    if(!options.dataEntry||!options.additions||(!view.filterOn&&!view.orderOn))return false;
    if(!writableTable&&!fullQueryWrites)throw VbaRuntimeError(3251,"Dateneingabe-Startansicht benötigt eine vollständige physische Tabelle oder ungefilterte Abfrage.");
    const auto quoted=[](QString name){return '['+name.replace(']',"]]")+']';};
    const auto proof=nativeFormQueryWriteProof(db,writableTable?"SELECT * FROM "+quoted(source.trimmed()):source.trimmed());
    if(!proof.completeUnaliased||proof.parameterized||!proof.predicate.isEmpty()||
       (writableTable&&proof.table.compare(source.trimmed(),Qt::CaseInsensitive)!=0))
        throw VbaRuntimeError(3251,"Dateneingabe-Startansicht benötigt die vollständige ursprüngliche Tabelle.");
    validateNativeSourceView(db,source,view,false);
    if(view.filterOn){
        const auto filter=nativeFormQueryWriteProof(db,"SELECT * FROM "+quoted(proof.table)+" WHERE ("+view.filter+")");
        if(filter.table!=proof.table||!filter.completeUnaliased||filter.parameterized||!filter.ordering.isEmpty()||
           filter.predicate.isEmpty()||filter.physicalFields!=proof.physicalFields)
            throw VbaRuntimeError(3251,"Dateneingabe-Startfilter kann nicht physisch überprüft werden.");
    }
    if(view.orderOn)(void)accessOrderByClause(view.order,proof.visibleFields,writableTable?source.trimmed():QString{});
    return true;
}
// Runtime adapter for owned _la_objects definitions, not an Access export or
// an alteration of imported SaveAsText/VBA bytes.
// A direct physical master supplies checked raw values; writes additionally
// require the complete persisted primary key. Query children remain read-only.
inline NativeLinkedSubform checkedNativeLinkedSubform(QSqlDatabase database,const QString& master,const QString& masterField,const QString& child,const QString& childField,bool editExisting=false,bool addNew=false,bool deleteExisting=false) {
    const auto masters=nativeLinkedSubformFields(masterField),children=nativeLinkedSubformFields(childField);
    if(masters.isEmpty() || masters.size()!=children.size() || master.compare(child,Qt::CaseInsensitive)==0 || !nativeFormWritableTable(database,master))
        throw VbaRuntimeError(3251,"Linked subform requires a direct physical master table and matching fields");
    const bool directChild=nativeFormWritableTable(database,child);
    if(!directChild && (editExisting || addNew || deleteExisting || database.tables(QSql::Tables).contains(child,Qt::CaseInsensitive)))throw VbaRuntimeError(3251,"Linked editing or multiple keys require a distinct writable physical child table");
    const auto pk=database.primaryIndex(master);QStringList pkFields;for(int i=0;i<pk.count();++i)pkFields.append(pk.fieldName(i));
    if(editExisting) {
        if(pk.count()!=masters.size())throw VbaRuntimeError(3251,"Linked master requires its full primary key for writes");
        for(const auto& field:masters)if(!pkFields.contains(field,Qt::CaseInsensitive))throw VbaRuntimeError(3251,"Linked master requires its full primary key for writes");
    }
    static const QSet<QString> integer{"INTEGER","INT","INTEGER1","INTEGER2","INTEGER4","SMALLINT","TINYINT"};
    static const QRegularExpression textShape("^(TEXT|(?:VAR)?CHAR(?:\\s*\\(\\s*[0-9]+\\s*\\))?)$");
    const auto verify=[&](const QString& table,const QString& field){
        QSqlQuery check(database);check.prepare("SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE");check.addBindValue(table);if(!check.exec() || check.next())throw VbaRuntimeError(3251,"Linked table must not be shadowed");check.finish();
        check.prepare("SELECT 1 FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE");check.addBindValue(table);if(!check.exec() || !check.next())throw VbaRuntimeError(3251,"Linked table unavailable");check.finish();
        const auto type=sqliteColumnTypes(database,table).value(field.toCaseFolded()).trimmed().toUpper();
        if(integer.contains(type))return QString("integer");
        if(textShape.match(type).hasMatch())return QString("text");
        throw VbaRuntimeError(3251,"Linked fields must be ordinary integers or proven text");
    };
    NativeLinkedSubform result{master,masterField,child,childField,editExisting,addNew,deleteExisting,false,{},{}};
    for(int i=0;i<masters.size();++i) {
        const auto masterType=verify(master,masters[i]);const bool textKey=masterType=="text";
        result.pairs.append({masters[i],children[i],{},textKey});
        if(directChild && verify(child,children[i])!=masterType)throw VbaRuntimeError(3251,"Master/child link types must match");
        if(textKey || (editExisting && masters.size()>1)) {
            // Every component of a composite key must be explicitly non-Null;
            // text additionally requires native BINARY equality on both sides.
            if(!directChild)throw VbaRuntimeError(3251,"Text query link collation is not proven");
            const auto handle=database.driver()->handle();
            if(!handle.isValid() || QByteArray(handle.typeName())!="sqlite3*")throw VbaRuntimeError(3251,"Link metadata proof unavailable");
            auto* connection=*static_cast<sqlite3* const*>(handle.constData());if(!connection)throw VbaRuntimeError(3251,"Link connection unavailable");
            const auto prove=[&](const QString& table,const QString& field,bool primary){const char* collation=nullptr;int notNull=0,pk=0;
                if(sqlite3_table_column_metadata(connection,"main",table.toUtf8().constData(),field.toUtf8().constData(),nullptr,&collation,&notNull,&pk,nullptr)!=SQLITE_OK || (textKey && (!collation || QByteArray(collation)!="BINARY")) || (primary && (!notNull || !pk)))throw VbaRuntimeError(3251,"Linked keys require non-Null master fields and BINARY text collation");};
            prove(master,masters[i],editExisting);if(textKey)prove(child,children[i],false);
        }
    }
    if(!directChild) {
        // Read-only named selection: prove an actual exposed integer link
        // column; never invent a missing query or bind an implicit parameter.
        const auto source=child.startsWith("SELECT",Qt::CaseInsensitive) || child.startsWith("PARAMETERS",Qt::CaseInsensitive)?child:accessQuerySource(database,child);const auto plan=compileAccessQuery(source);
        if(!plan.parameters.isEmpty() || !plan.makeTable.isEmpty() || !plan.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive))throw VbaRuntimeError(3251,"Linked query child requires a parameter-free selection");
        QVector<QString> types;const auto columns=accessQueryColumns(database,plan,&types);
        for(const auto& field:children) {int column=-1;
            for(int i=0;i<columns.size();++i)if(columns[i].compare(field,Qt::CaseInsensitive)==0){if(column>=0)throw VbaRuntimeError(3251,"Ambiguous linked query field");column=i;}
            if(column<0 || !integer.contains(types.value(column).trimmed().toUpper()))throw VbaRuntimeError(3251,"Linked query field must be a proven integer");
        }
        result.querySource=source;
    }
    if((addNew || deleteExisting) && !editExisting)throw VbaRuntimeError(3251,"Linked insertion/deletion requires editable child");
    if(editExisting) {
        const auto fields=database.record(child);QSet<QString> used;for(int i=0;i<fields.count();++i)used.insert(fields.fieldName(i).toCaseFolded());
        QStringList declarations,predicates;int suffix=0;
        for(auto& pair:result.pairs) {
            QString parameter="LinkedMasterValue";while(used.contains(parameter.toCaseFolded()))parameter="LinkedMasterValue"+QString::number(++suffix);
            pair.parameter=parameter.toCaseFolded();used.insert(pair.parameter);declarations.append(parameter+(pair.text?" Text":" Long"));predicates.append("["+pair.child+"]="+parameter);
        }
        auto table=child;table.replace(']',"]]");
        result.querySource="PARAMETERS "+declarations.join(", ")+"; SELECT * FROM ["+table+"] WHERE "+predicates.join(" AND ");
        const auto proof=nativeFormQueryWriteProof(database,result.querySource);
        if(!proof.parameterized || !proof.completeUnaliased || proof.table.compare(child,Qt::CaseInsensitive)!=0)throw VbaRuntimeError(3251,"Linked child write proof unavailable");
    }
    return result;
}
// A separate read-only link for an explicitly unbound TextBox master.
// A query may project formatted text without a declared SQLite output type;
// the runtime applies binary StrComp and rechecks every returned key as a
// QString. Never turn this dynamic control into a physical write key.
inline NativeLinkedSubform checkedNativeUnboundTextSubform(QSqlDatabase database,const QString& master,const QString& masterField,const QString& child,const QString& childField) {
    const auto masters=nativeLinkedSubformFields(masterField),children=nativeLinkedSubformFields(childField);
    if(masters.size()!=1||children.size()!=1||(!master.isEmpty()&&!nativeDocumentPhysicalSource(database,master))||master.compare(child,Qt::CaseInsensitive)==0||database.tables(QSql::Tables).contains(child,Qt::CaseInsensitive))
        throw VbaRuntimeError(3251,"Unbound text link requires one control and a read-only query child");
    const auto source=child.startsWith("SELECT",Qt::CaseInsensitive)||child.startsWith("PARAMETERS",Qt::CaseInsensitive)?child:accessQuerySource(database,child);
    const auto plan=compileAccessQuery(source);
    if(!plan.parameters.isEmpty()||!plan.makeTable.isEmpty()||!plan.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive))throw VbaRuntimeError(3251,"Unbound text link requires a parameter-free selection");
    QVector<QString> types;const auto columns=accessQueryColumns(database,plan,&types);int column=-1;
    for(int i=0;i<columns.size();++i)if(columns[i].compare(children[0],Qt::CaseInsensitive)==0){if(column>=0)throw VbaRuntimeError(3251,"Ambiguous linked text output");column=i;}
    if(column<0||(!types.value(column).isEmpty()&&!nativeFindTextType(types.value(column))))throw VbaRuntimeError(3251,"Linked text output must be textual or verified at runtime");
    NativeLinkedSubform result{master,masterField,child,childField,false,false,false,false,{},source,true};
    result.pairs.append(NativeLinkPair{masters[0],children[0],{},true});return result;
}
inline std::optional<QVariant> checkedLinkedMasterValue(const QVariant& cell,bool textKey) {
    if(cell.isNull() || !cell.isValid())return {};
    if(textKey) {
        if(cell.metaType().id()!=QMetaType::QString)return {};
        const auto value=cell.toString();if(value.size()>255 || !value.isValidUtf16() || value.contains(QChar::Null))return {};
        return QVariant(value);
    }
    bool valid=false;const auto value=cell.toLongLong(&valid);const auto kind=cell.metaType().id();
    if(!valid || (kind!=QMetaType::Int && kind!=QMetaType::LongLong) || value<std::numeric_limits<qint32>::min() || value>std::numeric_limits<qint32>::max())return {};
    return QVariant(static_cast<qint32>(value));
}
// Author only existing native subform sources. Inspect their saved
// definitions without instantiating any form, running VBA or opening rows.
// A parent currently being edited is the root of the candidate graph.
inline void validateNativeSubformGraph(QSqlDatabase database,const QString& root,const QJsonObject& definition) {
    const auto hasChild=[](const QJsonObject& object){for(const auto& item:object.value("controls").toArray())if(item.toObject().value("type")=="Subform")return true;return false;};
    if(!hasChild(definition))return;
    if(!database.tables(QSql::Tables).contains("_la_objects",Qt::CaseInsensitive))throw VbaRuntimeError(3265,"Native subform catalog unavailable");
    QMap<QString,QString> names;QSet<QString> imported;QSqlQuery catalog(database);
    if(!catalog.exec("SELECT name FROM main._la_objects WHERE kind='form'"))throw VbaRuntimeError(3146,"Native subform catalog unavailable");
    int count=0;while(catalog.next()){if(++count>1000000)throw VbaRuntimeError(3251,"Native subform catalog bound exceeded");const auto name=catalog.value(0).toString(),key=name.toCaseFolded();if(names.contains(key))throw VbaRuntimeError(5,"Ambiguous native subform name");names.insert(key,name);}if(catalog.lastError().isValid())throw VbaRuntimeError(3146,"Native subform catalog read failed");catalog.finish();
    if(database.tables(QSql::Tables).contains("_la_access_artifacts",Qt::CaseInsensitive)) {
        if(!catalog.exec("SELECT name FROM main._la_access_artifacts WHERE kind='form'"))throw VbaRuntimeError(3146,"Imported form catalog unavailable");
        while(catalog.next()){if(++count>1000000)throw VbaRuntimeError(3251,"Native subform catalog bound exceeded");imported.insert(catalog.value(0).toString().toCaseFolded());}if(catalog.lastError().isValid())throw VbaRuntimeError(3146,"Imported form catalog read failed");catalog.finish();
    }
    QSet<QString> active{root.toCaseFolded()};int nodes=0;
    std::function<void(const QJsonObject&,int)> visit=[&](const QJsonObject& object,int depth){
        for(const auto& item:object.value("controls").toArray()) {
            const auto body=item.toObject();if(body.value("type")!="Subform")continue;
            const auto key=nativeSubformName(body.value("source_object").toString()).toCaseFolded();
            if(depth>=8 || ++nodes>64 || active.contains(key))throw VbaRuntimeError(3251,"Recursive or excessively nested native subform");
            if(!names.contains(key))throw VbaRuntimeError(3265,"Native subform source does not exist");
            if(imported.contains(key))throw VbaRuntimeError(5,"Native and imported subform names conflict");
            QSqlQuery query(database);query.prepare("SELECT definition FROM main._la_objects WHERE kind='form' AND name=?");query.addBindValue(names.value(key));
            if(!query.exec() || !query.next())throw VbaRuntimeError(3146,"Native subform definition unavailable");
            QJsonParseError err;const auto saved=QJsonDocument::fromJson(query.value(0).toByteArray(),&err);if(query.next() || query.lastError().isValid() || err.error!=QJsonParseError::NoError || !saved.isObject())throw VbaRuntimeError(3251,"Native subform definition invalid");query.finish();
            const auto candidate=saved.object();bool parameterized=false;const auto source=candidate.value("table").toString();
            if(!source.isEmpty())(void)nativeFormSourceColumns(database,source,&parameterized);
            if(parameterized)throw VbaRuntimeError(3061,"Parameterized subform requires manual opening");
            const auto masterField=body.value("link_master_field").toString(),childField=body.value("link_child_field").toString();
            if(!masterField.isEmpty() || !childField.isEmpty()) {
                const bool editExisting=body.value("link_edit_existing").toBool(),addNew=body.value("link_add_new").toBool(),deleteExisting=body.value("link_delete_existing").toBool();
                (void)checkedNativeLinkedSubform(database,object.value("table").toString(),masterField,source,childField,editExisting,addNew,deleteExisting);
                if(editExisting) {const auto options=nativeFormOptions(candidate.value("form_options"),true);if(!options.edits || (addNew && !options.additions) || (deleteExisting && !options.deletions) || options.recordsetType!=0)throw VbaRuntimeError(3251,"Linked child must permit existing-row editing");}
                const bool currentOnly=nativeFormLinkedCurrentOnly(candidate);
                if((nativeFormHasAuthoredActions(candidate) && (!currentOnly || addNew || deleteExisting)) || hasChild(candidate) || candidate.value("form_options").toObject().value("data_entry").toBool())throw VbaRuntimeError(3251,"Linked child requires bounded native events and a flat source");
                const auto view=nativeSourceView(candidate.value("start_view"));if(view.filterOn || view.orderOn)throw VbaRuntimeError(3251,"Linked child start filters and sorting are not supported");
            }
            active.insert(key);visit(candidate,depth+1);active.remove(key);
        }
    };visit(definition,0);
}
// Independently saved datasheet presentation. Control geometry and
// field order in the ordinary Form View are deliberately not rewritten.
inline QJsonObject checkedNativeFormDatasheetLayout(const QJsonValue& value,const QStringList& fields) {
    if(value.isUndefined())return {};
    if(!value.isObject()||fields.isEmpty()||fields.size()>255)throw VbaRuntimeError(5,"Invalid saved form datasheet layout");
    const auto body=value.toObject();
    const auto integer=[](const QJsonValue& item,int low,int high) {
        const double n=item.toDouble();
        if(!item.isDouble()||!std::isfinite(n)||n!=std::floor(n)||n<low||n>high)
            throw VbaRuntimeError(5,"Invalid saved form datasheet measurement");
        return static_cast<int>(n);
    };
    if(body.size()!=3||integer(body.value("version"),1,1)!=1||!body.value("columns").isObject())
        throw VbaRuntimeError(5,"Unknown form datasheet layout version");
    const int height=integer(body.value("row_height"),-1,32767);
    if(height==0)throw VbaRuntimeError(5,"Zero saved form datasheet height is unsupported");
    const auto columns=body.value("columns").toObject();
    if(columns.size()!=fields.size())throw VbaRuntimeError(5,"Saved form datasheet fields do not match the design");
    QSet<int> orders;int visible=0;
    for(const auto& field:fields) {
        const auto item=columns.value(field);
        if(!item.isObject())throw VbaRuntimeError(5,"A saved form datasheet column is missing");
        const auto column=item.toObject();
        if(column.size()!=3||!column.value("hidden").isBool())throw VbaRuntimeError(5,"Invalid saved form datasheet column");
        const int order=integer(column.value("order"),1,fields.size());
        const int width=integer(column.value("width"),-1,32767);
        if(width==0||orders.contains(order))throw VbaRuntimeError(5,"Unproven saved form datasheet width or order");
        orders.insert(order);visible+=!column.value("hidden").toBool();
    }
    if(!visible)throw VbaRuntimeError(5,"Saved form datasheet has no visible column");
    return body;
}
inline NativeStoredForm nativeStoredForm(QString name,const QJsonObject& definition,QSqlDatabase database) {
    const auto quoted=[](QString value) {
        if(value.contains('\n') || value.contains('\r') || value.contains(QChar::Null))
            throw VbaRuntimeError(3251,"Multiline native form metadata is not implemented");
        value.replace('"',"\"\""); return QStringLiteral("\"")+value+QStringLiteral("\"");
    };
    const auto table=definition.value("table").toString();
    const auto fields=definition.value("fields").toArray();
    if(fields.size()>255) throw VbaRuntimeError(3251,"Native stored form accepts at most 255 bound fields");
    bool requiresFieldTypes=false;
    const auto rawFieldOptions=definition.value("field_options").toObject();
    for(auto it=rawFieldOptions.constBegin();it!=rawFieldOptions.constEnd();++it) {
        const auto properties=it.value().toObject();
        requiresFieldTypes|=properties.value("input_mask").toString()=="99/99/00;0"||properties.value("enter_key_behavior").toBool();
    }
    for(const auto& item:definition.value("controls").toArray()) {
        const auto control=item.toObject();
        requiresFieldTypes|=control.value("input_mask").toString()=="99/99/00;0"||control.value("enter_key_behavior").toBool();
    }
    bool parameterized=false;QVector<QString> precisionTypes;
    const auto schema=table.isEmpty() ? QStringList{} : nativeFormSourceColumns(database,table,&parameterized,
        definition.contains("field_decimal_places")||requiresFieldTypes?&precisionTypes:nullptr);
    const auto sourceView=nativeSourceView(definition.value("start_view"));validateNativeSourceView(database,table,sourceView,false);
    const bool writableTable=nativeFormWritableTable(database,table);
    const auto options=nativeFormOptions(definition.value("form_options"),writableTable);
    const bool queryUpdates=!writableTable && definition.contains("form_options") && (options.edits || options.additions || options.deletions || options.dataEntry) && nativeFormWritableQuery(database,table);
    const bool fullQueryWrites=queryUpdates && nativeFormUnfilteredQuery(database,table);
    if(definition.contains("form_options")) validateNativeFormOptions(options,writableTable,sourceView,queryUpdates,fullQueryWrites,queryUpdates && nativeFormCompleteProjection(database,table),
        nativeEntryStartViewProof(database,table,options,sourceView,writableTable,fullQueryWrites));
    QStringList names; QSet<QString> used;
    for(const auto& field:fields) {
        if(!field.isString() || field.toString().isEmpty())
            throw VbaRuntimeError(3251,"Native stored form field binding is unsupported");
        const auto column=field.toString(); bool found=false;
        int matches=0;
        for(const auto& actual:schema) if(actual.compare(column,Qt::CaseInsensitive)==0) ++matches;
        found=matches==1;
        if(!found || used.contains(column.toCaseFolded())) throw VbaRuntimeError(3251,"Native stored form field is missing or duplicated");
        (void)quoted(column); names.push_back(column); used.insert(column.toCaseFolded());
    }
    const auto savedDatasheet=checkedNativeFormDatasheetLayout(definition.value("datasheet_layout"),names);
    const auto savedColumns=savedDatasheet.value("columns").toObject();
    const auto unique=[&used](QString base) {
        auto candidate=base; int suffix=1;
        while(used.contains(candidate.toCaseFolded())) candidate=base+QString::number(suffix++);
        used.insert(candidate.toCaseFolded()); return candidate;
    };
    const auto formEvents=nativeEventOverrides(definition.value("events"),nativeFormMacroEvents());
    const auto fieldEvents=nativeFieldEventOverrides(definition.value("field_events"),names);
    const auto timerInterval=nativeFormTimerInterval(definition.value("timer_interval"));
    auto code=definition.value("vba").toString(); QSet<QString> procedures;
    const auto utf8=code.toUtf8(); const auto analysis=analyzeVba(preprocessVbaConditional(std::string_view(utf8.constData(),static_cast<std::size_t>(utf8.size()))));
    for(const auto& procedure:analysis.procedures) procedures.insert(QString::fromStdString(procedure.name).toCaseFolded());
    QMap<QString,QString> sourceFieldTypes;
    for(int i=0;i<schema.size()&&i<precisionTypes.size();++i)sourceFieldTypes.insert(schema[i].toCaseFolded(),precisionTypes[i]);
    const auto extra=nativeFormControls(definition.value("controls"),names,schema,procedures,name,database,sourceFieldTypes);
    validateNativeSubformGraph(database,name,definition);
    for(const auto& name:extra.names) used.insert(name.toCaseFolded());
    const auto positions=definition.value("field_layout").toObject();
    QList<std::array<int,4>> geometry;
    int formWidth=6000,buttonTop=240+names.size()*420;
    for(int index=0;index<names.size();++index) {
        const auto saved=positions.value(names[index]);
        if(!saved.isUndefined() && !saved.isObject()) throw VbaRuntimeError(3251,"Native field layout must be an object");
        const auto properties=saved.toObject();
        std::array<int,4> rectangle{2160,240+index*420,3300,300};
        const std::array<QString,4> keys{"left","top","width","height"};
        for(int part=0;part<4;++part) if(properties.contains(keys[part])) {
            const auto value=properties.value(keys[part]); const auto number=value.toDouble(-1);
            if(!value.isDouble() || !std::isfinite(number) || number!=std::floor(number) || number<(part<2 ? 0 : 1) || number>30000)
                throw VbaRuntimeError(5,"Native field geometry is outside supported twip bounds");
            rectangle[part]=static_cast<int>(number);
        }
        if(rectangle[0]+rectangle[2]>30000 || rectangle[1]+rectangle[3]>30000)
            throw VbaRuntimeError(5,"Native field extends outside supported layout bounds");
        formWidth=qMax(formWidth,rectangle[0]+rectangle[2]+240);
        buttonTop=qMax(buttonTop,rectangle[1]+rectangle[3]+240);
        geometry.push_back(rectangle);
    }
    formWidth=qMax(formWidth,extra.width);buttonTop=qMax(buttonTop,extra.bottom);
    QStringList lines{"Begin Form","    Caption = "+quoted(definition.value("caption").toString(name)),
        "    RecordSource = "+quoted(table),"    Width = "+QString::number(formWidth)};
    lines+=nativeSourceViewProperties(sourceView,quoted);
    if(definition.contains("timer_interval")) lines<<"    TimerInterval = "+QString::number(timerInterval);
    if(definition.contains("form_options")) lines+=nativeFormOptionProperties(options);
    else if(!table.isEmpty() && !writableTable) lines<<"    AllowAdditions =0"<<"    AllowEdits =0"<<"    AllowDeletions =0";
    if(!savedDatasheet.isEmpty())lines<<"    RowHeight ="+QString::number(savedDatasheet.value("row_height").toInt());
    if(queryUpdates) lines<<"    LinAccessQueryUpdateOnly =1";
    if(fullQueryWrites) lines<<"    LinAccessQueryFullWrites =1";
    if(options.defaultView==2||!names.isEmpty())lines<<"    LinAccessAuthoredDatasheet =1";
    for(const auto* event:{"OnOpen","OnLoad","OnResize","OnCurrent","OnFilter","OnApplyFilter","OnActivate","OnDeactivate","OnUnload","OnClose","BeforeInsert","AfterInsert","BeforeUpdate","AfterUpdate","OnDirty","OnUndo","OnDblClick","OnError","OnTimer","OnDelete","BeforeDelConfirm","AfterDelConfirm","OnKeyDown","OnKeyPress","OnKeyUp"}) {
        const QString property=QString::fromLatin1(event);
        auto procedure=property.startsWith("On") ? property.mid(2) : property;
        if(formEvents.contains(property)) {if(!formEvents.value(property).isEmpty()) lines<<"    "+property+" = "+quoted(formEvents.value(property));}
        else if(procedures.contains(("Form_"+procedure).toCaseFolded())) lines<<"    "+property+" = \"[Event Procedure]\"";
    }
    lines<<"    Begin Section"<<"        Name = \"Detail\""<<"        Height = "+QString::number(buttonTop+700);
    const auto captions=definition.value("field_captions").toObject();
    if(definition.contains("field_formats") && !definition.value("field_formats").isObject()) throw VbaRuntimeError(5,"Invalid native field Format catalog");
    const auto formats=definition.value("field_formats").toObject();
    const auto boundOptions=nativeBoundFieldOptions(definition.value("field_options"),names);
    const auto lookups=nativeBoundFieldLookups(definition.value("field_lookups"),names,database,table);
    if(options.defaultView==1&&options.recordsetType==0&&(options.edits||options.additions)) {
        // Do not save an authored definition that the initial editable
        // continuous lane cannot actually represent. Imported designs
        // remain unmodified and have an explicit unsupported fallback.
        if(timerInterval>0||!code.trimmed().isEmpty()||!lookups.isEmpty())
            throw VbaRuntimeError(3251,"Bearbeitbare Endlosformulare benötigen einfache gebundene Felder ohne Ereignisse.");
        const auto continuousPhysicalTypes=sqliteColumnTypes(database,table);
        QSet<QString> projected;
        for(const auto& field:names)projected.insert(field.toCaseFolded());
        const auto controls=definition.value("controls").toArray();
        for(const auto& item:controls) {
            const auto control=item.toObject();const auto kind=control.value("type").toString();
            if((kind!="CheckBox"&&kind!="Label"&&kind!="ComboBox")||!control.value("container").toString().isEmpty()||
               !control.value("onclick").toString().trimmed().isEmpty()||control.value("enabled")==QJsonValue(false))
                throw VbaRuntimeError(3251,"Nur einfache Kontrollkästchen, Kombinationsfelder und Beschriftungen sind in diesem Endlosformular unterstützt.");
            if(kind=="Label")continue;
            auto field=control.value("control_source").toString().trimmed();
            if(field.startsWith('[')&&field.endsWith(']'))field=field.mid(1,field.size()-2).replace("]]","]");
            const auto key=field.toCaseFolded();const auto type=continuousPhysicalTypes.value(key).toUpper();
            if(key.isEmpty()||projected.contains(key))
                throw VbaRuntimeError(3251,"Endlosformular-Steuerelement braucht ein eindeutiges gebundenes Feld.");
            if(kind=="CheckBox"&&!QStringList{"BOOLEAN","INTEGER2","INTEGER4"}.contains(type))
                throw VbaRuntimeError(3251,"Endlosformular-Checkbox braucht ein gebundenes Ja/Nein- oder Ganzzahlfeld.");
            if(kind=="ComboBox") {
                AccessVisualControl proof;proof.type="ComboBox";proof.section="Section";proof.controlSource=field;
                proof.rowSourceType=control.value("row_source_type").toString("Table/Query");proof.rowSource=control.value("row_source").toString();
                proof.columnCount=control.value("column_count").toInt(1);proof.boundColumn=control.value("bound_column").toInt(1);
                proof.columnWidths=control.value("column_widths").toString();proof.columnHeads=control.value("column_heads").toBool();
                proof.limitToList=control.value("limit_to_list").toBool();
                if(!nativeEditableContinuousComboShape(proof,type))
                    throw VbaRuntimeError(3251,"Endlosformular-Kombinationsfeld benötigt eine statische Nachschlageliste mit gebundenem Schlüssel.");
                if(proof.rowSourceType=="Table/Query") {
                    const QJsonObject presentation{{"displaycontrol",111},{"rowsourcetype","Table/Query"},{"boundcolumn",1},
                        {"columncount",proof.columnCount},{"columnheads",false},{"limittolist",true},
                        {"columnwidths",proof.columnWidths},{"rowsource",proof.rowSource}};
                    if(!nativeTableLookup(database,presentation,type))
                        throw VbaRuntimeError(3251,"Endlosformular-Kombinationsfeld benötigt eine geprüfte physische Nachschlageliste.");
                }
                (void)nativeContinuousComboLookup(database,proof,{field},{type},{});
            }
            projected.insert(key);
        }
        for(auto it=formEvents.cbegin();it!=formEvents.cend();++it)if(!it.value().isEmpty())
            throw VbaRuntimeError(3251,"Formularereignisse sind in bearbeitbaren Endlosformularen noch nicht unterstützt.");
        for(auto it=fieldEvents.cbegin();it!=fieldEvents.cend();++it)for(auto event=it.value().cbegin();event!=it.value().cend();++event)if(!event.value().isEmpty())
            throw VbaRuntimeError(3251,"Feldereignisse sind in bearbeitbaren Endlosformularen noch nicht unterstützt.");
        const auto generated=generatedAccessColumns(database,table);
        const auto types=sqliteColumnTypes(database,table);
        const auto decimalShapes=types.values().contains("DECIMAL_EXACT")?nativeTableDecimalTypes(database,table):QMap<QString,QPair<int,int>>{};
        for(const auto& field:names) {
            const auto key=field.toCaseFolded(),type=types.value(key).toUpper();
            const auto properties=boundOptions.value(key).toObject();
            if(type.isEmpty()||type.contains("BLOB")||type.contains("BINARY")||type.contains("OBJECT")||
               properties.value("enabled")==QJsonValue(false)||!properties.value("input_mask").toString().isEmpty()||
               (!generated.contains(key)&&!properties.value("locked").toBool()&&!nativeContinuousWritableField(type,formats.value(key).toString(),decimalShapes.contains(key))))
                throw VbaRuntimeError(3251,"Bearbeitbare Endlosformulare unterstützen Text-, Ganzzahl-, Gleitkomma-, Währungs-, exakte Decimal- und Datumsfelder mit geprüften Formaten sowie gesperrte Werte.");
        }
    }
    const auto& precisionFieldTypes=sourceFieldTypes;
    const auto places=nativeDocumentPrecisionCatalog(definition.value("field_decimal_places"),names,precisionFieldTypes);
    for(int index=0;index<names.size();++index) {
        const auto& field=names[index]; const auto eventPrefix=nativeFormEventPrefix(field);
        const auto& rectangle=geometry[index]; const int top=rectangle[1];
        const bool datasheet=options.defaultView==2;
        const auto generatedLabel=unique("LinAccessLabel");
        const QStringList labelLines{"        Begin Label","            Name = "+quoted(generatedLabel),
            "            Caption = "+quoted(captions.value(field).toString(field)),
            "            Left = "+QString::number(qMax(0,rectangle[0]-1920)),"            Top = "+QString::number(top),"            Width = 1800","            Height = 300","        End"};
        if(!datasheet)lines+=labelLines;
        auto binding=field;
        if(binding.startsWith('=') || (binding.startsWith('[') && binding.endsWith(']')) || binding.trimmed()!=binding) {
            binding.replace(']',"]]");binding='['+binding+']';
        }
        const auto lookup=lookups.value(field.toCaseFolded()).toObject();
        lines<<(lookup.isEmpty()?QString("        Begin TextBox"):QString("        Begin ComboBox"))<<"            Name = "+quoted(field)<<"            ControlSource = "+quoted(binding)
             <<"            EventProcPrefix = "+quoted(eventPrefix)<<"            Left = "+QString::number(rectangle[0])<<"            Top = "+QString::number(top)
             <<"            Width = "+QString::number(rectangle[2])<<"            Height = "+QString::number(rectangle[3])<<"            TabIndex = "+QString::number(index);
        if(savedDatasheet.isEmpty())lines<<"            ColumnOrder ="+QString::number(index+1)<<"            ColumnWidth ="+QString::number(rectangle[2]);
        else {
            const auto column=savedColumns.value(field).toObject();
            lines<<"            ColumnOrder ="+QString::number(column.value("order").toInt())
                 <<"            ColumnWidth ="+QString::number(column.value("width").toInt())
                 <<"            ColumnHidden ="+QString::number(column.value("hidden").toBool()?-1:0);
        }
        if(!datasheet)lines<<"            LinAccessDatasheetLabel = "+quoted(generatedLabel);
        if(!lookup.isEmpty()) {
            lines<<"            RowSourceType = "+quoted(lookup.value("rowsourcetype").toString())
                 <<"            RowSource = "+quoted(lookup.value("rowsource").toString())
                 <<"            BoundColumn = "+QString::number(lookup.value("boundcolumn").toInt())
                 <<"            ColumnCount = "+QString::number(lookup.value("columncount").toInt())
                 <<"            ColumnHeads = 0"
                 <<"            ColumnWidths = "+quoted(lookup.value("columnwidths").toString())
                 <<"            LimitToList = "+QString::number(lookup.value("limittolist").toBool()?-1:0);
        }
        if(const auto format=formats.value(field.toCaseFolded());!format.isUndefined()) {if(!format.isString()) throw VbaRuntimeError(5,"Invalid native form field Format");lines<<"            Format = "+quoted(format.toString());}
        if(places.contains(field.toCaseFolded()))lines<<"            DecimalPlaces = "+QString::number(places.value(field.toCaseFolded()).toInt());
        const auto properties=boundOptions.value(field.toCaseFolded()).toObject();
        if(properties.contains("enabled")) lines<<"            Enabled ="+QString::number(properties.value("enabled").toBool()?-1:0);
        if(properties.contains("locked")) lines<<"            Locked ="+QString::number(properties.value("locked").toBool()?-1:0);
        if(properties.contains("tab_stop")) lines<<"            TabStop ="+QString::number(properties.value("tab_stop").toBool()?-1:0);
        if(properties.contains("enter_key_behavior")) {
            if(!lookup.isEmpty())throw VbaRuntimeError(3251,"EnterKeyBehavior requires a TextBox, not an inherited ComboBox");
            if(properties.value("enter_key_behavior").toBool()) {
                const auto type=precisionFieldTypes.value(field.toCaseFolded()).toUpper();
                if(!properties.value("input_mask").toString().isEmpty()||!formats.value(field.toCaseFolded()).toString().isEmpty()||
                   (type!="TEXT"&&!type.startsWith("VARCHAR")&&!type.startsWith("CHAR")&&type!="CLOB"))
                    throw VbaRuntimeError(3251,"EnterKeyBehavior requires a proven unformatted plain-text field");
            }
            lines<<"            EnterKeyBehavior ="+QString::number(properties.value("enter_key_behavior").toBool()?-1:0);
        }
        if(!properties.value("control_tip_text").toString().isEmpty())lines<<"            ControlTipText = "+quoted(properties.value("control_tip_text").toString());
        if(properties.contains("input_mask")) {
            const auto mask=properties.value("input_mask").toString();
            if(!lookup.isEmpty()&&!mask.isEmpty())throw VbaRuntimeError(3251,"Input mask is not supported on an inherited ComboBox");
            if(mask=="Password"&&!formats.value(field.toCaseFolded()).toString().isEmpty())
                throw VbaRuntimeError(3251,"Password mask and a Format are not supported together");
            if(mask=="99/99/00;0"&&!nativeFormDateMaskType(precisionFieldTypes.value(field.toCaseFolded())))
                throw VbaRuntimeError(3251,"The regional numeric date mask requires a proven DateTime source field");
            lines<<"            InputMask = "+quoted(mask);
        }
        const auto bindings=fieldEvents.value(field.toCaseFolded());
        for(const auto* event:{"OnClick","OnChange","OnGotFocus","OnLostFocus","OnExit","OnEnter","OnDirty","OnUndo","BeforeUpdate","AfterUpdate","OnDblClick","OnKeyDown","OnKeyPress","OnKeyUp","OnMouseDown","OnMouseUp","OnMouseMove"}) {
            const QString property=QString::fromLatin1(event);
            const auto procedure=property.startsWith("On") ? property.mid(2) : property;
            if(bindings.contains(property)) {if(!bindings.value(property).isEmpty()) lines<<"            "+property+" = "+quoted(bindings.value(property));}
            else if(procedures.contains((eventPrefix+"_"+procedure).toCaseFolded())) lines<<"            "+property+" = \"[Event Procedure]\"";
        }
        // The generated label is attached to the bound control for the
        // datasheet column caption; its Form View geometry stays intact.
        if(datasheet)for(const auto& labelLine:labelLines)lines<<"    "+labelLine;
        lines<<"        End";
    }
    lines.append(extra.lines);
    const auto button=[&](const QString& eventPrefix,const QString& caption,int left,const QString& fallback) {
        const auto handler=eventPrefix+"_Click";
        if(!procedures.contains(handler.toCaseFolded())) {
            if(fallback.isEmpty()) return;
            code+="\nPrivate Sub "+handler+"()\n"+fallback+"\nEnd Sub\n";
        }
        lines<<"        Begin CommandButton"<<"            Name = "+quoted(unique(eventPrefix))<<"            EventProcPrefix = "+quoted(eventPrefix)
             <<"            Caption = "+quoted(caption)<<"            Left = "+QString::number(left)<<"            Top = "+QString::number(buttonTop)
             <<"            Width = 1500"<<"            Height = 420"<<"            TabIndex = "+QString::number(names.size()+extra.names.size()+left/1700)
             <<"            OnClick = \"[Event Procedure]\"";
        for(const auto* event:{"MouseDown","MouseUp","MouseMove"})
            if(procedures.contains((eventPrefix+"_"+event).toCaseFolded())) lines<<"            On"+QString::fromLatin1(event)+" = \"[Event Procedure]\"";
        lines<<"        End";
    };
    if(writableTable && options.recordsetType!=2 && options.defaultView!=1) {
        button("btnNeu","Neu",240,"DoCmd.GoToRecord , , acNewRec");
        button("btnSpeichern","Speichern",1940,"DoCmd.RunCommand acCmdSaveRecord");
    } else if(queryUpdates && options.recordsetType!=2) {
        if(fullQueryWrites && options.additions) button("btnNeu","Neu",240,"DoCmd.GoToRecord , , acNewRec");
        if(options.edits || options.additions) button("btnSpeichern","Speichern",1940,"DoCmd.RunCommand acCmdSaveRecord");
    }
    button("btnAktion","Aktion",3640,{});
    lines<<"    End"<<"End";
    auto layout=lines.join('\n').toUtf8();
    if(definition.contains("conditional_formats")){
        const auto value=definition.value("conditional_formats");
        const auto design=nativeConditionalDesign(value,parseAccessFormLayout(QString::fromUtf8(layout)));
        if(!design.isEmpty()){
            // The marker is native-only revision identity, not a made-up
            // Access SaveAsText ConditionalFormat stream. It binds the
            // exact generated source to the stored rule definition.
            const auto end=layout.indexOf('\n');
            layout.insert(end,QByteArray(nativeConditionalDesignMarker)+char(34)+nativeConditionalDesignRevision(value.toObject())+char(34));
        }
    }
    return {std::move(name),layout,code.toUtf8(),parameterized,nativeFormHasAuthoredActions(definition),nativeFormLinkedCurrentOnly(definition)};
}

inline std::optional<NativeStoredForm> loadNativeStoredForm(QSqlDatabase database,const QString& name) {
    if(!database.isOpen() || !database.tables().contains("_la_objects",Qt::CaseInsensitive)) return {};
    QSqlQuery query(database); QString canonical; int rows=0;
    if(!query.exec("SELECT name FROM main._la_objects WHERE kind='form'")) throw VbaRuntimeError(3146,"Native form catalog query failed");
    while(query.next()) {
        if(++rows>1000000) throw VbaRuntimeError(3251,"Native form catalog limit exceeded");
        const auto candidate=query.value(0).toString();
        if(candidate.compare(name,Qt::CaseInsensitive)!=0) continue;
        if(!canonical.isEmpty()) throw VbaRuntimeError(5,"Native form name is ambiguous");
        canonical=candidate;
    }
    query.finish(); if(canonical.isEmpty()) return {};
    if(database.tables().contains("_la_access_artifacts",Qt::CaseInsensitive)) {
        if(!query.exec("SELECT name FROM main._la_access_artifacts WHERE kind='form'")) throw VbaRuntimeError(3146,"Imported form catalog query failed");
        while(query.next()) {
            if(++rows>1000000) throw VbaRuntimeError(3251,"Native form catalog limit exceeded");
            if(query.value(0).toString().compare(canonical,Qt::CaseInsensitive)==0) throw VbaRuntimeError(5,"Stored and imported form names conflict");
        }
        query.finish();
    }
    query.prepare("SELECT definition FROM main._la_objects WHERE kind='form' AND name=?"); query.addBindValue(canonical);
    if(!query.exec() || !query.next()) throw VbaRuntimeError(3146,"Native form definition query failed");
    const auto bytes=query.value(0).toByteArray(); query.finish();
    QJsonParseError error; const auto document=QJsonDocument::fromJson(bytes,&error);
    if(error.error!=QJsonParseError::NoError || !document.isObject()) throw VbaRuntimeError(3251,"Native form definition is invalid");
    return nativeStoredForm(canonical,document.object(),database);
}
}
