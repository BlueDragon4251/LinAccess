#pragma once
#include "native_stored_form.hpp"
#include <QScopeGuard>
#include <QSqlError>
#include <QUuid>
#include <optional>

namespace linaccess {
// Native-only project option, not an imported Access database property.
// The reserved catalog key is separate from all executable object kinds.
struct NativeStartupFormSetting {
    QString form;
    std::optional<QString> revision;
    bool valid=true;
    QString identity; // stable native property identity; empty for legacy v1
};

inline NativeStartupFormSetting readNativeStartupForm(QSqlDatabase db,bool allowInvalid=false) {
    QSqlQuery query(db);
    if(!query.exec("SELECT kind,name,definition FROM main._la_objects WHERE kind='project_settings' COLLATE NOCASE AND name='startup' COLLATE NOCASE"))
        throw VbaRuntimeError(3146,"Startoptionen konnten nicht gelesen werden");
    if(!query.next()) {
        if(query.lastError().isValid()) throw VbaRuntimeError(3146,"Startoptionen konnten nicht gelesen werden");
        return {};
    }
    const auto kind=query.value(0).toString(),name=query.value(1).toString(),bytes=query.value(2).toString();
    if(kind!="project_settings" || name!="startup" || query.next())
        throw VbaRuntimeError(5,"Mehrdeutige Startoptionen");
    if(query.lastError().isValid()) throw VbaRuntimeError(3146,"Startoptionen konnten nicht vollständig gelesen werden");
    QJsonParseError error;
    const auto document=QJsonDocument::fromJson(bytes.toUtf8(),&error);
    const auto value=document.object();
    const auto form=value.value("form").toString();
    const auto version=value.value("version");
    const auto identity=value.value("identity").toString();
    const auto uuid=QUuid::fromString(identity);
    const bool legacy=version.isDouble() && version.toDouble()==1 && value.size()==2 && !form.isEmpty();
    const bool native=version.isDouble() && version.toDouble()==2 && value.size()==3 &&
        value.value("identity").isString() && !uuid.isNull() && uuid.toString(QUuid::WithoutBraces)==identity;
    if(error.error!=QJsonParseError::NoError || !document.isObject() || (!legacy && !native) ||
       !value.value("form").isString() || form.size()>255 || form.contains(QChar::Null)) {
        if(allowInvalid) return {{},bytes,false};
        throw VbaRuntimeError(5,"Ungültige native Startoptionen");
    }
    return {form,bytes,true,native ? identity : QString{}};
}

// An explicit DAO blank setting still exists as a property; the native GUI
// clearing/deleting action retains its established remove-setting behavior.
inline void saveNativeStartupForm(QSqlDatabase db,const NativeStartupFormSetting& expected,QString name,bool retainBlank=false) {
    QSqlQuery query(db);
    if(!query.exec("SAVEPOINT linaccess_startup_setting")) throw VbaRuntimeError(3146,"Startoptionen konnten nicht gesperrt werden");
    auto rollback=qScopeGuard([&] {query.finish();query.exec("ROLLBACK TO linaccess_startup_setting");query.exec("RELEASE linaccess_startup_setting");});
    if(readNativeStartupForm(db,true).revision!=expected.revision) throw VbaRuntimeError(3420,"Startoptionen wurden zwischenzeitlich geändert");
    if(!name.isEmpty()) {
        const auto form=loadNativeStoredForm(db,name);
        if(!form || form->name.size()>255 || form->name.contains(QChar::Null))
            throw VbaRuntimeError(2102,"Nur vorhandene eigene native Formulare können als Startformular gewählt werden");
        if(form->parameterized) throw VbaRuntimeError(3251,"Startformulare mit Parametereingabe werden noch nicht unterstützt");
        name=form->name;
    }
    if(name.isEmpty() && !retainBlank && !expected.revision) {if(!query.exec("RELEASE linaccess_startup_setting")) throw VbaRuntimeError(3146,"Startoptionen konnten nicht abgeschlossen werden");rollback.dismiss();return;}
    if(name.isEmpty() && !retainBlank) {
        if(!query.prepare("DELETE FROM main._la_objects WHERE kind='project_settings' AND name='startup' AND definition=?"))
            throw VbaRuntimeError(3146,"Startoptionen konnten nicht vorbereitet werden");
        query.addBindValue(*expected.revision);
    } else {
        const auto identity=expected.identity.isEmpty() ? QUuid::createUuid().toString(QUuid::WithoutBraces) : expected.identity;
        const auto data=QString::fromUtf8(QJsonDocument(QJsonObject{{"version",2},{"form",name},{"identity",identity}}).toJson(QJsonDocument::Compact));
        if(expected.revision) {
            if(!query.prepare("UPDATE main._la_objects SET definition=? WHERE kind='project_settings' AND name='startup' AND definition=?"))
                throw VbaRuntimeError(3146,"Startoptionen konnten nicht vorbereitet werden");
            query.addBindValue(data);query.addBindValue(*expected.revision);
        } else {
            if(!query.prepare("INSERT INTO main._la_objects(kind,name,definition) VALUES('project_settings','startup',?)"))
                throw VbaRuntimeError(3146,"Startoptionen konnten nicht vorbereitet werden");
            query.addBindValue(data);
        }
    }
    if(!query.exec() || query.numRowsAffected()!=1) throw VbaRuntimeError(3146,"Startoptionen konnten nicht gespeichert werden");
    query.finish();
    if(!query.exec("RELEASE linaccess_startup_setting")) throw VbaRuntimeError(3146,"Startoptionen konnten nicht abgeschlossen werden");
    rollback.dismiss();
}
}
