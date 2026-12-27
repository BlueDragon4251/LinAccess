#pragma once
#include "access_query.hpp"
#include "vba_runtime.hpp"
#include <QJsonDocument>
#include <QJsonObject>
#include <QSqlDatabase>
#include <QSqlQuery>
#include <QSqlError>
#include <QStringList>
#include <optional>
namespace linaccess {
// Deliberately separate from normal DAO Rename. Called by the native UI's
// explicit direct-source repair action; both rename and updates commit together.
QStringList renameNativeQueryAndDirectSources(QSqlDatabase db,const QString& oldName,const QString& newName);

inline std::optional<QString> replaceSingleNativeSelectSource(const QString& sql,const QString& oldName,const QString& newName) {
    const auto sources=nativeSelectSourceReferences(sql);
    if(!sources || sources->size()!=1 || sources->front().compare(oldName,Qt::CaseInsensitive)!=0) return {};
    struct Part {enum Kind {Word,Identifier,String,Punctuation} kind;QString value;qsizetype start,end;};
    QVector<Part> parts;
    const auto wordCharacter=[](QChar ch){return ch.isLetterOrNumber() || ch=='_' || ch=='$';};
    for(qsizetype i=0;i<sql.size();) {
        if(sql[i].isSpace()) {++i;continue;}
        const auto start=i;const auto first=sql[i];
        if(sql.mid(i,2)=="--" || sql.mid(i,2)=="/*") return {}; // No comment rewriting.
        if(first=='[' || first=='\'' || first=='"' || first=='#') {
            const auto endChar=first=='[' ? QChar(']') : first;QString value;bool closed=false;++i;
            while(i<sql.size()) {
                const auto ch=sql[i++];if(ch!=endChar) {value.append(ch);continue;}
                if(first!='#' && i<sql.size() && sql[i]==endChar) {value.append(ch);++i;continue;}
                closed=true;break;
            }
            if(!closed) return {};
            parts.append({first=='[' ? Part::Identifier : Part::String,value,start,i});continue;
        }
        if(wordCharacter(first)) {while(i<sql.size() && wordCharacter(sql[i])) ++i;parts.append({Part::Word,sql.mid(start,i-start),start,i});continue;}
        ++i;parts.append({Part::Punctuation,QString(first),start,i});
    }
    qsizetype relation=-1;int depth=0;
    for(qsizetype i=0;i<parts.size();++i) {
        const auto& part=parts[i];
        if(part.kind==Part::Punctuation && part.value=="(") ++depth;
        if(part.kind==Part::Punctuation && part.value==")") --depth;
        if(part.kind==Part::Word && part.value.compare("JOIN",Qt::CaseInsensitive)==0) return {};
        if(!depth && part.kind==Part::Word && part.value.compare("FROM",Qt::CaseInsensitive)==0) {
            if(relation>=0 || i+1>=parts.size()) return {};relation=i+1;
        }
    }
    if(relation<0 || depth || (parts[relation].kind!=Part::Word && parts[relation].kind!=Part::Identifier) || parts[relation].value.compare(oldName,Qt::CaseInsensitive)!=0) return {};
    // Qualified references would also need a bound name-map repair. Leave
    // those sources unchanged rather than fixing only half of a statement.
    for(qsizetype i=0;i+1<parts.size();++i) if(i!=relation && (parts[i].kind==Part::Word || parts[i].kind==Part::Identifier) && parts[i].value.compare(oldName,Qt::CaseInsensitive)==0 && parts[i+1].kind==Part::Punctuation && parts[i+1].value==".") return {};
    auto escaped=newName;escaped.replace(']',"]]");auto result=sql;
    result.replace(parts[relation].start,parts[relation].end-parts[relation].start,'['+escaped+']');
    const auto changed=nativeSelectSourceReferences(result);
    if(!changed || changed->size()!=1 || changed->front()!=newName) return {};
    (void)compileAccessQuery(result);return result;
}

struct NativeDirectSourceChange {QString kind,name;QVariant previous;QString next;};
inline QVector<NativeDirectSourceChange> nativeDirectSourceChanges(QSqlDatabase db,const QString& oldName,const QString& newName) {
    QSqlQuery query(db);
    for(const auto* schema:{"main","temp"}) {
        if(!query.exec(QString("SELECT 1 FROM ")+schema+".sqlite_schema WHERE type='trigger' AND tbl_name='_la_objects' COLLATE NOCASE LIMIT 1")) throw VbaRuntimeError(3146,"Entwurfskatalog nicht prüfbar.");
        if(query.next()) throw VbaRuntimeError(3251,"Direkte Verweiskorrektur mit Katalogtriggern nicht unterstützt.");query.finish();
    }
    query.prepare("SELECT 1 FROM main.sqlite_schema WHERE name=? COLLATE NOCASE UNION ALL SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE AND type='table' UNION ALL SELECT 1 FROM main._la_access_artifacts WHERE kind='query' AND name=? COLLATE NOCASE LIMIT 1");
    query.addBindValue(oldName);query.addBindValue(oldName);query.addBindValue(oldName);
    if(!query.exec()) throw VbaRuntimeError(3146,"Quellname nicht prüfbar.");if(query.next()) throw VbaRuntimeError(3251,"Mehrdeutige Abfragequelle kann nicht korrigiert werden.");query.finish();
    if(!query.exec("SELECT kind,name,CASE WHEN length(CAST(definition AS BLOB))<=1048576 THEN definition ELSE NULL END FROM main._la_objects WHERE kind IN ('query','form','report') ORDER BY kind,name")) throw VbaRuntimeError(3146,"Entwurfskatalog nicht lesbar.");
    QVector<NativeDirectSourceChange> changes;int rows=0;qsizetype bytes=0;
    while(query.next()) {
        if(++rows>10000) throw VbaRuntimeError(3035,"Entwurfskatalog zu groß.");
        const auto kind=query.value(0).toString(),name=query.value(1).toString();if(kind=="query" && name.compare(oldName,Qt::CaseInsensitive)==0) continue;
        const auto previous=query.value(2);const auto raw=previous.toByteArray();bytes+=raw.size();if(bytes>32*1024*1024) throw VbaRuntimeError(3035,"Entwurfskatalog überschreitet das Korrekturlimit.");
        const auto document=QJsonDocument::fromJson(raw);if(!document.isObject()) continue;
        auto body=document.object();const QString key=kind=="form" ? "table" : "sql";const auto value=body.value(key);if(!value.isString()) continue;
        const auto original=value.toString();std::optional<QString> replacement;
        if(kind=="form" && original.compare(oldName,Qt::CaseInsensitive)==0) replacement=newName;
        else replacement=replaceSingleNativeSelectSource(original,oldName,newName);
        if(!replacement || *replacement==original) continue;
        body.insert(key,*replacement);
        // A stored visual designer state is keyed by the exact source hash;
        // it must not later overwrite the corrected SQL with the old source.
        if(body.contains("visual_query")) body.remove("visual_query");
        changes.append({kind,name,previous,QString::fromUtf8(QJsonDocument(body).toJson(QJsonDocument::Compact))});
    }
    if(query.lastError().isValid()) throw VbaRuntimeError(3146,"Entwurfskatalog unvollständig.");return changes;
}
inline QStringList applyNativeDirectSourceChanges(QSqlDatabase db,const QVector<NativeDirectSourceChange>& changes) {
    QStringList corrected;QSqlQuery update(db);
    for(const auto& change:changes) {
        if(!update.prepare("UPDATE main._la_objects SET definition=? WHERE kind=? AND name=? AND definition COLLATE BINARY IS ?")) throw VbaRuntimeError(3146,"Verweiskorrektur nicht verfügbar.");
        update.addBindValue(change.next);update.addBindValue(change.kind);update.addBindValue(change.name);update.addBindValue(change.previous);
        if(!update.exec() || update.numRowsAffected()!=1) throw VbaRuntimeError(3420,"Entwurfsrevision wurde geändert; Umbenennung zurückgenommen.");update.finish();
        corrected.append(change.kind+": "+change.name);
    }
    return corrected;
}
}
