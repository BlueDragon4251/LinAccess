#pragma once
#include "access_query.hpp"
#include "vba_runtime.hpp"
#include <QJsonDocument>
#include <QJsonObject>
#include <QSqlQuery>
#include <QSqlError>
#include <QMap>
#include <QSet>
namespace linaccess {
struct NativeDependencyObject {QString kind,name;};
struct NativeDependencyRow {QString direction,kind,name,status;};
struct NativeDependencyView {QVector<NativeDependencyRow> rows;int unexamined{};bool selectedSourceUnknown{};};
// Metadata-only view, no saved query/view installation and no SQL execution.
// A name must resolve uniquely in the actual catalog; a missing name is shown
// explicitly. Archived queries are names only, never parsed as native designs.
inline NativeDependencyView nativeObjectDependencies(QSqlDatabase db,const QString& selectedKind,const QString& selectedName) {
    if(!db.isOpen() || !QSet<QString>{"table","query","form","report"}.contains(selectedKind)) throw VbaRuntimeError(3251,"Objektabhängigkeiten nicht verfügbar.");
    struct Design {QString kind,name;std::optional<QStringList> sources;};
    QVector<Design> designs;QMap<QString,QVector<NativeDependencyObject>> names;QSet<QString> activeOverlays;QSqlQuery query(db);
    int count=0;
    const auto addName=[&](const QString& kind,const QString& name) {
        auto& candidates=names[name.toCaseFolded()];for(const auto& item:candidates) if(item.kind==kind && item.name==name) return;
        candidates.append({kind,name});
    };
    if(!query.exec("SELECT name FROM main.sqlite_schema WHERE type='table' ORDER BY name")) throw VbaRuntimeError(3146,"Tabellenkatalog nicht lesbar.");
    while(query.next()) {
        if(++count>100000) throw VbaRuntimeError(3035,"Objektkatalog zu groß.");const auto name=query.value(0).toString();
        if(!name.startsWith("_la_",Qt::CaseInsensitive) && !name.startsWith("sqlite_",Qt::CaseInsensitive)) addName("table",name);
    }
    if(query.lastError().isValid()) throw VbaRuntimeError(3146,"Tabellenkatalog unvollständig.");query.finish();
    if(!query.exec("SELECT kind,name,CASE WHEN length(CAST(definition AS BLOB))<=1048576 THEN definition ELSE NULL END FROM main._la_objects WHERE kind IN ('query','form','report') ORDER BY kind,name")) throw VbaRuntimeError(3146,"Entwurfskatalog nicht lesbar.");
    while(query.next()) {
        if(++count>100000) throw VbaRuntimeError(3035,"Objektkatalog zu groß.");
        const auto kind=query.value(0).toString(),name=query.value(1).toString();if(kind=="query") addName(kind,name);
        const auto document=QJsonDocument::fromJson(query.value(2).toByteArray());std::optional<QStringList> sources;
        if(document.isObject()) {
            const auto body=document.object();
            if(kind=="query"&&body.contains("imported_query_overlay")) {
                if(!matchesImportedQueryOverlay(db,name,body))throw VbaRuntimeError(3420,"Originalabfrage der Änderungsebene ist nicht mehr nachgewiesen.");
                activeOverlays.insert(name.toCaseFolded());
            }
            const auto value=body.value(kind=="form" ? "table" : "sql");
            if(value.isString()) {
                const auto source=value.toString();
                if(kind=="form" && source.trimmed().isEmpty()) sources=QStringList{};
                else if(kind=="form" && !source.simplified().startsWith("SELECT ",Qt::CaseInsensitive) && !source.simplified().startsWith("PARAMETERS ",Qt::CaseInsensitive)) {
                    if(source.size()<=64 && source.isValidUtf16() && !source.contains(QChar::Null) && !source.contains('\n') && !source.contains('\r') && !source.contains(';')) sources=QStringList{source};
                } else sources=nativeSelectSourceReferences(source);
            }
        }
        designs.append({kind,name,sources});
    }
    if(query.lastError().isValid()) throw VbaRuntimeError(3146,"Entwurfskatalog unvollständig.");query.finish();
    if(!query.exec("SELECT DISTINCT name FROM main._la_access_artifacts WHERE kind='query' ORDER BY name")) throw VbaRuntimeError(3146,"Importkatalog nicht lesbar.");
    while(query.next()) {if(++count>100000) throw VbaRuntimeError(3035,"Objektkatalog zu groß.");const auto name=query.value(0).toString();if(!activeOverlays.contains(name.toCaseFolded()))addName("access_query",name);}
    if(query.lastError().isValid()) throw VbaRuntimeError(3146,"Importkatalog unvollständig.");query.finish();
    NativeDependencyView result;
    const auto append=[&](NativeDependencyRow row) {
        if(result.rows.size()>=10000) throw VbaRuntimeError(3035,"Zu viele direkte Objektabhängigkeiten.");result.rows.append(std::move(row));
    };
    for(const auto& design:designs) {
        const bool selected=design.kind==selectedKind && design.name==selectedName;
        if(!design.sources) {++result.unexamined;if(selected) result.selectedSourceUnknown=true;continue;}
        for(const auto& name:*design.sources) {
            const auto candidates=names.value(name.toCaseFolded());
            if(selected) {
                if(candidates.size()==1) append({"Verwendet",candidates.front().kind,candidates.front().name,"Direkt"});
                else append({"Verwendet",QString{},name,candidates.isEmpty() ? "Nicht gefunden" : "Mehrdeutig"});
            }
            for(const auto& candidate:candidates) if(candidate.kind==selectedKind && candidate.name==selectedName) {
                append({"Verwendet von",design.kind,design.name,candidates.size()==1 ? "Direkt" : "Mehrdeutig"});break;
            }
        }
    }
    return result;
}
}
