#pragma once
#include "native_report_page_store.hpp"
#include <QCryptographicHash>
#include <QRegularExpression>
#include <QSqlError>
#include <QVariant>

namespace linaccess::imported_report_page_store {
struct Identity {
    QString name,origin,layoutHash,codeHash;
    bool operator==(const Identity&) const = default;
};
struct Setting {
    QString raw;
    QPageLayout layout;
    AccessReportPrinterSelection printer;
};
inline QString hash(const QByteArray& bytes) {
    return QString::fromLatin1(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex());
}
inline bool tableExists(QSqlDatabase db,const QString& name) {
    QSqlQuery q(db);
    if(!q.prepare("SELECT 1 FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE BINARY"))
        throw VbaRuntimeError(3146,"Imported report page setup catalog lookup failed");
    q.addBindValue(name);
    if(!q.exec())throw VbaRuntimeError(3146,"Imported report page setup catalog lookup failed");
    return q.next();
}
// Page settings belong to a particular imported revision, not to an
// unqualified report name. Old bridge catalogs without complete provenance
// cannot establish this identity and remain in the legacy preview lane.
inline std::optional<Identity> identify(QSqlDatabase db,const QString& name,const QByteArray& layout,const QByteArray& code) {
    if(!db.isOpen()||name.isEmpty()||layout.isEmpty()||!tableExists(db,"_la_access_artifacts"))return {};
    if(report_page_store::definition(db,name))return {};
    QSqlQuery q(db);
    if(!q.exec("SELECT kind,name,status,format,source_sha256,source_bytes FROM main._la_access_artifacts WHERE kind IN ('report','vba')"))
        return {};
    QString origin,codeOrigin;
    bool seenReport=false,seenCode=false;
    const auto codeName="Report_"+name;
    static const QRegularExpression hex("^[0-9a-f]{64}$");
    int rows=0;
    while(q.next()) {
        if(++rows>1000000) return {};
        const bool report=q.value(0).toString()=="report";
        const auto expected=report?name:codeName;
        const auto actual=q.value(1).toString();
        if(actual.compare(expected,Qt::CaseInsensitive)!=0)continue;
        if(actual!=expected||q.value(2).toString()!="source_only"||
           q.value(3).toString()!=(report?"access-saveastext":"vbide-export"))return {};
        const auto sourceOrigin=q.value(4).toString().toLower();
        if(!hex.match(sourceOrigin).hasMatch())return {};
        const auto bytes=q.value(5);
        if(bytes.isNull()||bytes.toByteArray()!=(report?layout:code))return {};
        if(report) {
            if(seenReport)return {};
            seenReport=true;origin=sourceOrigin;
        } else {
            if(seenCode)return {};
            seenCode=true;codeOrigin=sourceOrigin;
        }
    }
    if(q.lastError().isValid()||!seenReport||(!seenCode&&!code.isEmpty())||(seenCode&&codeOrigin!=origin))return {};
    return Identity{name,origin,hash(layout),hash(code)};
}
inline void bindIdentity(QSqlQuery& q,const Identity& identity) {
    q.addBindValue(identity.name);q.addBindValue(identity.origin);
    q.addBindValue(identity.layoutHash);q.addBindValue(identity.codeHash);
}
inline std::optional<Setting> load(QSqlDatabase db,const Identity& identity) {
    if(!tableExists(db,"_la_imported_report_page_setup"))return {};
    QSqlQuery q(db);
    if(!q.prepare("SELECT settings FROM main._la_imported_report_page_setup WHERE name=? COLLATE BINARY AND origin=? COLLATE BINARY AND layout_hash=? COLLATE BINARY AND code_hash=? COLLATE BINARY"))
        throw VbaRuntimeError(3146,"Imported report page setup lookup failed");
    bindIdentity(q,identity);
    if(!q.exec())throw VbaRuntimeError(3146,"Imported report page setup lookup failed");
    if(!q.next())return {};
    const auto raw=q.value(0).toString();
    if(q.next()||q.lastError().isValid())throw VbaRuntimeError(3251,"Imported report page setup ambiguous");
    QJsonParseError error;
    const auto document=QJsonDocument::fromJson(raw.toUtf8(),&error);
    if(error.error!=QJsonParseError::NoError||!document.isObject())throw VbaRuntimeError(3251,"Imported report page setup invalid");
    const auto settings=document.object();
    const auto printer=report_page_store::decodePrinter(settings);
    if(!printer)throw VbaRuntimeError(3251,"Imported report printer missing");
    return Setting{raw,report_page_store::decodeLayout(settings),*printer};
}
// The original artifact and expected setting must still match in the same
// transaction. Source tables and bytes are never modified by this operation.
inline void save(QSqlDatabase db,const Identity& identity,const QByteArray& layoutSource,
        const QByteArray& codeSource,const QPageLayout& layout,const AccessReportPrinterSelection& printer,
        const std::optional<QString>& expectedRaw) {
    if(printer.legacyDriverSettings||printer.legacyPageSettings||printer.prtMip||printer.publicDevMode)
        throw VbaRuntimeError(3251,"A native printer selection is required");
    const auto raw=QString::fromUtf8(QJsonDocument(report_page_store::encodeSettings(layout,printer)).toJson(QJsonDocument::Compact));
    QSqlQuery q(db);
    if(!q.exec("SAVEPOINT la_imported_report_page_save"))throw VbaRuntimeError(3146,"Imported report page setup transaction unavailable");
    try {
        const auto current=identify(db,identity.name,layoutSource,codeSource);
        if(!current||*current!=identity)throw VbaRuntimeError(3420,"Imported report source changed; reopen page setup");
        const auto old=load(db,identity);
        if((old?std::optional<QString>(old->raw):std::nullopt)!=expectedRaw)
            throw VbaRuntimeError(3420,"Imported report page setup changed; reopen page setup");
        if(!q.exec("CREATE TABLE IF NOT EXISTS main._la_imported_report_page_setup(name TEXT NOT NULL,origin TEXT NOT NULL,layout_hash TEXT NOT NULL,code_hash TEXT NOT NULL,settings TEXT NOT NULL,PRIMARY KEY(name,origin,layout_hash,code_hash))"))
            throw VbaRuntimeError(3146,"Imported report page setup storage unavailable");
        if(old) {
            if(!q.prepare("UPDATE main._la_imported_report_page_setup SET settings=? WHERE name=? COLLATE BINARY AND origin=? COLLATE BINARY AND layout_hash=? COLLATE BINARY AND code_hash=? COLLATE BINARY AND settings=? COLLATE BINARY"))
                throw VbaRuntimeError(3146,"Imported report page setup update unavailable");
            q.addBindValue(raw);bindIdentity(q,identity);q.addBindValue(old->raw);
        } else {
            if(!q.prepare("INSERT INTO main._la_imported_report_page_setup(name,origin,layout_hash,code_hash,settings) VALUES(?,?,?,?,?)"))
                throw VbaRuntimeError(3146,"Imported report page setup insert unavailable");
            bindIdentity(q,identity);q.addBindValue(raw);
        }
        if(!q.exec()||q.numRowsAffected()!=1)throw VbaRuntimeError(3146,"Imported report page setup could not be saved");
        q.finish();
        if(!q.exec("RELEASE la_imported_report_page_save"))throw VbaRuntimeError(3146,"Imported report page setup commit failed");
    } catch(...) {
        q.finish();q.exec("ROLLBACK TO la_imported_report_page_save");q.exec("RELEASE la_imported_report_page_save");throw;
    }
}
}

Q_DECLARE_METATYPE(linaccess::imported_report_page_store::Identity)
