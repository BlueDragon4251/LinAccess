#pragma once
#include "native_project_startup.hpp"
#include "native_datasheet_page_store.hpp"

namespace linaccess {
struct NativeDocumentRevision {
    QString kind,name,definition;
};

inline QString nativeDocumentKind(int type) {
    return type==1 ? QString("query") : type==2 ? QString("form") : type==3 ? QString("report") : QString{};
}

inline std::optional<NativeDocumentRevision> findNativeDocument(QSqlDatabase db,const QString& kind,const QString& name) {
    if(kind!="query" && kind!="form" && kind!="report") throw VbaRuntimeError(3251,"Native document type not implemented");
    QSqlQuery query(db);query.prepare("SELECT name,definition FROM main._la_objects WHERE kind=?");query.addBindValue(kind);
    if(!query.exec()) throw VbaRuntimeError(3146,"Native document catalog could not be read");
    std::optional<NativeDocumentRevision> found;int rows=0;
    while(query.next()) {
        if(++rows>1000000) throw VbaRuntimeError(3251,"Native document catalog limit exceeded");
        if(query.value(0).toString().compare(name,Qt::CaseInsensitive)!=0) continue;
        if(found) throw VbaRuntimeError(5,"Native document name is ambiguous");
        found=NativeDocumentRevision{kind,query.value(0).toString(),query.value(1).toString()};
    }
    if(query.lastError().isValid()) throw VbaRuntimeError(3146,"Native document catalog could not be read completely");
    query.finish();
    query.prepare("SELECT name FROM main._la_access_artifacts WHERE kind=?");query.addBindValue(kind);
    if(!query.exec()) throw VbaRuntimeError(3146,"Archive catalog could not be read");
    while(query.next()) {
        if(++rows>1000000) throw VbaRuntimeError(3251,"Native document catalog limit exceeded");
        if(query.value(0).toString().compare(name,Qt::CaseInsensitive)==0)
            throw VbaRuntimeError(3251,"Imported documents cannot be replaced or edited by this native command");
    }
    if(query.lastError().isValid()) throw VbaRuntimeError(3146,"Archive catalog could not be read completely");
    return found;
}

enum class NativeDocumentMutation { Copy, Rename, Delete };
inline QString changeNativeDocument(QSqlDatabase db,const NativeDocumentRevision& expected,
                                    NativeDocumentMutation mutation,const QString& destination={}) {
    const bool copy=mutation==NativeDocumentMutation::Copy,remove=mutation==NativeDocumentMutation::Delete;
    if(expected.kind=="query" && !copy) throw VbaRuntimeError(3251,"Query rename/deletion uses the DAO query catalog");
    if(!remove && (destination.isEmpty() || destination.trimmed()!=destination || destination.size()>64
                   || !destination.isValidUtf16() || destination.contains(QChar::Null) || destination.contains('\n') || destination.contains('\r')))
        throw VbaRuntimeError(5,"Invalid native document name");
    QSqlQuery query(db);
    if(!query.exec("SAVEPOINT linaccess_document_change")) throw VbaRuntimeError(3146,"Native document could not be locked");
    auto rollback=qScopeGuard([&] {query.finish();query.exec("ROLLBACK TO linaccess_document_change");query.exec("RELEASE linaccess_document_change");});
    const auto current=findNativeDocument(db,expected.kind,expected.name);
    if(!current || current->name!=expected.name || current->definition!=expected.definition)
        throw VbaRuntimeError(3420,"Native document has changed; select it again");
    const auto definition=QJsonDocument::fromJson(expected.definition.toUtf8());
    if(!definition.isObject()) throw VbaRuntimeError(3251,"Invalid native document definition");
    if(!remove) {
        const auto other=findNativeDocument(db,expected.kind,destination);
        if(other && (copy || other->name!=expected.name)) throw VbaRuntimeError(3012,"Native document name already exists");
    }
    if(!copy && !remove && destination==expected.name) {
        if(!query.exec("RELEASE linaccess_document_change")) throw VbaRuntimeError(3146,"Native document change could not be completed");
        rollback.dismiss();return destination;
    }
    // A configured native startup form must not silently become unresolved.
    // Other SQL/VBA/form references are deliberately not rewritten.
    NativeStartupFormSetting startup;
    const bool adjustStartup=!copy && expected.kind=="form" &&
        (startup=readNativeStartupForm(db)).form.compare(expected.name,Qt::CaseInsensitive)==0;
    if(copy) {
        query.prepare("INSERT INTO main._la_objects(kind,name,definition) VALUES(?,?,?)");
        query.addBindValue(expected.kind);query.addBindValue(destination);query.addBindValue(expected.definition);
    } else {
        if(remove) query.prepare("DELETE FROM main._la_objects WHERE kind=? AND name=? AND definition=?");
        else {query.prepare("UPDATE main._la_objects SET name=? WHERE kind=? AND name=? AND definition=?");query.addBindValue(destination);}
        query.addBindValue(expected.kind);query.addBindValue(expected.name);query.addBindValue(expected.definition);
    }
    if(!query.exec() || query.numRowsAffected()!=1) throw VbaRuntimeError(3146,"Native document could not be changed");
    query.finish();
    if(copy && expected.kind=="query") {
        const auto source=datasheet_page_store::read(db,"query",expected.name);
        const auto target=datasheet_page_store::read(db,"query",destination);
        if(target.present) throw VbaRuntimeError(3251,"Destination query has orphaned datasheet page settings");
        if(source.present) datasheet_page_store::save(db,"query",destination,target,datasheet_page_store::decode(source));
    }
    if(adjustStartup) saveNativeStartupForm(db,startup,remove ? QString{} : destination);
    if(!query.exec("RELEASE linaccess_document_change")) throw VbaRuntimeError(3146,"Native document change could not be completed");
    rollback.dismiss();
    return remove ? QString{} : destination;
}
}
