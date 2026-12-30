#pragma once
#include "native_project_startup.hpp"
#include "native_datasheet_page_store.hpp"
#include "native_report_page_store.hpp"
#include "access_query.hpp"
#include "vba_source_codec.hpp"
#include <QCryptographicHash>
#include <QRegularExpression>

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

// Native designers create a new object only when its name is clear. Existing
// definitions are saved against the exact captured catalog revision, never an
// upsert of a name the user might have mistyped or another editor replaced.
inline NativeDocumentRevision storeNativeDesign(QSqlDatabase db,const QString& kind,const QString& name,
                                               const QJsonObject& definition,const std::optional<NativeDocumentRevision>& expected) {
    if(kind!="form" && kind!="report") throw VbaRuntimeError(3251,"Dieser native Entwurfstyp wird nicht unterstützt.");
    if(name.isEmpty() || name.trimmed()!=name || name.size()>64 || !name.isValidUtf16() || name.contains(QChar::Null) || name.contains('\n') || name.contains('\r'))
        throw VbaRuntimeError(5,"Ungültiger Objektname.");
    QSqlQuery query(db);
    if(!query.exec("SAVEPOINT linaccess_designer_save")) throw VbaRuntimeError(3146,"Entwurf konnte nicht gesperrt werden.");
    auto rollback=qScopeGuard([&] {query.finish();query.exec("ROLLBACK TO linaccess_designer_save");query.exec("RELEASE linaccess_designer_save");});
    const auto current=findNativeDocument(db,kind,name);
    auto stored=definition;
    if(expected) {
        if(expected->kind!=kind || expected->name!=name || !current || current->name!=name)
            throw VbaRuntimeError(3420,"Gespeicherter Entwurf wurde geändert oder entfernt. Bitte neu öffnen.");
        if(current->definition!=expected->definition) {
            // Report preview has its own explicit page-setup save action. It
            // is not part of the designer draft and must survive the design
            // save, but no other concurrent design modification may be lost.
            const auto prior=QJsonDocument::fromJson(expected->definition.toUtf8());const auto latest=QJsonDocument::fromJson(current->definition.toUtf8());
            auto oldBody=prior.object(),newBody=latest.object();const auto oldPage=oldBody.take("page_setup"),newPage=newBody.take("page_setup");
            if(kind!="report" || !prior.isObject() || !latest.isObject() || oldBody!=newBody || oldPage==newPage)
                throw VbaRuntimeError(3420,"Gespeicherter Entwurf wurde geändert oder entfernt. Bitte neu öffnen.");
            if(newPage.isUndefined()) stored.remove("page_setup");
            else { (void)report_page_store::load(db,name);stored.insert("page_setup",newPage); }
        }
        query.prepare("UPDATE main._la_objects SET definition=? WHERE kind=? AND name=? AND CAST(definition AS TEXT)=?");
        query.addBindValue(QString::fromUtf8(QJsonDocument(stored).toJson(QJsonDocument::Compact)));query.addBindValue(kind);query.addBindValue(name);query.addBindValue(current->definition);
    } else {
        if(current) throw VbaRuntimeError(3012,"Der Objektname existiert bereits.");
        query.prepare("INSERT INTO main._la_objects(kind,name,definition) VALUES(?,?,?)");
        query.addBindValue(kind);query.addBindValue(name);query.addBindValue(QString::fromUtf8(QJsonDocument(stored).toJson(QJsonDocument::Compact)));
    }
    if(!query.exec() || query.numRowsAffected()!=1) throw VbaRuntimeError(3146,"Entwurf konnte nicht gespeichert werden.");
    query.finish();
    if(!query.exec("RELEASE linaccess_designer_save")) throw VbaRuntimeError(3146,"Entwurf konnte nicht abgeschlossen werden.");
    rollback.dismiss();return {kind,name,QString::fromUtf8(QJsonDocument(stored).toJson(QJsonDocument::Compact))};
}

// Access 11 exports preserve QueryDef.SQL as UTF-8 bytes.  A copy becomes
// an independent native SQL draft, not a replacement for the archived
// object or a claim that every original QueryDef property is implemented.
struct ImportedQueryCopyRevision {
    qint64 id=0;
    QString name,sourceSha,sql;
    QByteArray bytesHash;
    bool operator==(const ImportedQueryCopyRevision&) const = default;
};
inline std::optional<ImportedQueryCopyRevision> findImportedQueryCopy(QSqlDatabase db,const QString& name) {
    QSqlQuery query(db);
    if(!query.exec("SELECT id,name,status,format,source_sha256,source_bytes FROM main._la_access_artifacts WHERE kind='query'"))
        throw VbaRuntimeError(3146,"Imported query catalog unavailable");
    std::optional<ImportedQueryCopyRevision> result;int rows=0;
    while(query.next()) {
        if(++rows>1000000) throw VbaRuntimeError(3251,"Imported query catalog limit exceeded");
        const auto actual=query.value(1).toString();
        if(actual.compare(name,Qt::CaseInsensitive)!=0) continue;
        if(result) throw VbaRuntimeError(5,"Imported query name is ambiguous");
        const auto hash=query.value(4).toString().toLower();
        const auto bytes=query.value(5).toByteArray();
        const auto decoded=QString::fromUtf8(bytes);
        if(query.value(2).toString()!="source_only" || query.value(3).toString()!="access-query-sql"
                || !QRegularExpression("^[0-9a-f]{64}$").match(hash).hasMatch()
                || bytes.size()>16*1024*1024 || decoded.trimmed().isEmpty() || decoded.contains(QChar::Null)
                || decoded.toUtf8()!=bytes || decodeVbaSource(bytes)!=decoded)
            throw VbaRuntimeError(3251,"Imported query has no proven UTF-8 SQL source");
        result=ImportedQueryCopyRevision{query.value(0).toLongLong(),actual,hash,decoded,
            QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()};
    }
    if(query.lastError().isValid()) throw VbaRuntimeError(3146,"Imported query catalog read failed");
    query.finish();
    if(result) {
        QString canonical;bool owned=false;
        if(accessQuerySource(db,result->name,&canonical,&owned)!=result->sql || owned || canonical!=result->name)
            throw VbaRuntimeError(3251,"Imported query SQL identity could not be established");
    }
    return result;
}
inline void checkQueryCopyDestination(QSqlDatabase db,const QString& destination) {
    // Includes temporary query views, so no native name shadows a different
    // stored/executable object. Archive and native catalog checks are separate.
    QSqlQuery names(db);
    if(!names.exec("SELECT name FROM main.sqlite_schema WHERE type IN ('table','view') UNION ALL SELECT name FROM temp.sqlite_schema WHERE type IN ('table','view')"))
        throw VbaRuntimeError(3146,"Query destination catalog unavailable");
    int rows=0;
    while(names.next()) {
        if(++rows>1000000) throw VbaRuntimeError(3251,"Query destination catalog limit exceeded");
        if(names.value(0).toString().compare(destination,Qt::CaseInsensitive)==0)
            throw VbaRuntimeError(3010,"Query destination already belongs to a table or view");
    }
    if(names.lastError().isValid()) throw VbaRuntimeError(3146,"Query destination catalog read failed");
}
inline QString copyImportedQuery(QSqlDatabase db,const ImportedQueryCopyRevision& expected,const QString& destination) {
    if(destination.isEmpty() || destination.trimmed()!=destination || destination.size()>64
            || !destination.isValidUtf16() || destination.contains(QChar::Null) || destination.contains('\n') || destination.contains('\r'))
        throw VbaRuntimeError(5,"Invalid query copy name");
    QSqlQuery query(db);
    if(!query.exec("SAVEPOINT linaccess_imported_query_copy")) throw VbaRuntimeError(3146,"Imported query could not be locked");
    auto rollback=qScopeGuard([&] {query.finish();query.exec("ROLLBACK TO linaccess_imported_query_copy");query.exec("RELEASE linaccess_imported_query_copy");});
    const auto current=findImportedQueryCopy(db,expected.name);
    if(!current || *current!=expected) throw VbaRuntimeError(3420,"Imported query changed; select it again");
    if(findNativeDocument(db,"query",destination)) throw VbaRuntimeError(3012,"Native query name already exists");
    checkQueryCopyDestination(db,destination);
    const auto source=datasheet_page_store::read(db,"query",expected.name);
    const auto target=datasheet_page_store::read(db,"query",destination);
    if(target.present) throw VbaRuntimeError(3251,"Destination query has orphaned datasheet page settings");
    const QJsonObject provenance{{"name",expected.name},{"source_sha256",expected.sourceSha},
        {"sql_sha256",QString::fromLatin1(expected.bytesHash)}};
    const QJsonObject definition{{"sql",expected.sql},{"imported_query_origin",provenance}};
    query.prepare("INSERT INTO main._la_objects(kind,name,definition) VALUES('query',?,?)");
    query.addBindValue(destination);query.addBindValue(QString::fromUtf8(QJsonDocument(definition).toJson(QJsonDocument::Compact)));
    if(!query.exec() || query.numRowsAffected()!=1) throw VbaRuntimeError(3146,"Imported query copy could not be saved");
    query.finish();
    if(source.present) datasheet_page_store::save(db,"query",destination,target,datasheet_page_store::decode(source));
    if(!query.exec("RELEASE linaccess_imported_query_copy")) throw VbaRuntimeError(3146,"Imported query copy could not be completed");
    rollback.dismiss();return destination;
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
        if(copy && expected.kind=="query") checkQueryCopyDestination(db,destination);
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
        if(remove) query.prepare("DELETE FROM main._la_objects WHERE kind=? AND name=? AND CAST(definition AS TEXT)=?");
        else {query.prepare("UPDATE main._la_objects SET name=? WHERE kind=? AND name=? AND CAST(definition AS TEXT)=?");query.addBindValue(destination);}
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
