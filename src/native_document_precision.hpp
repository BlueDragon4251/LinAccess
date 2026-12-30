#pragma once
#include "access_query.hpp"
#include "native_schema_editor.hpp"
#include "native_find_value.hpp"
#include <QJsonObject>
#include <QSqlDatabase>
#include <QSqlQuery>
#include <QSqlRecord>

namespace linaccess {
inline bool nativeDocumentNumericPrecisionType(const QString& type) {
    const auto kind=nativeFindFieldKind(type);
    return kind==NativeFindFieldKind::Number||kind==NativeFindFieldKind::Currency||kind==NativeFindFieldKind::Decimal;
}
inline int nativeDocumentPrecisionValue(const QJsonValue& value) {
    const int places=value.toInt(-1);
    if(!value.isDouble()||value.toDouble()!=places||places<0||(places>15&&places!=255))throw VbaRuntimeError(5,"Invalid bound DecimalPlaces value");
    return places;
}
inline QJsonObject nativeDocumentPrecisionCatalog(const QJsonValue& value,const QStringList& selected,const QMap<QString,QString>& types) {
    if(value.isUndefined())return {};
    if(!value.isObject()||value.toObject().size()>255)throw VbaRuntimeError(5,"Invalid bound DecimalPlaces catalog");
    QSet<QString> known;for(const auto& field:selected)known.insert(field.toCaseFolded());
    const auto object=value.toObject();QJsonObject result;
    for(auto it=object.constBegin();it!=object.constEnd();++it) {
        const auto key=it.key().toCaseFolded();
        if(!known.contains(key)||result.contains(key)||!nativeDocumentNumericPrecisionType(types.value(key)))throw VbaRuntimeError(5,"DecimalPlaces requires a selected numeric field");
        result.insert(key,nativeDocumentPrecisionValue(it.value()));
    }
    return result;
}
// Do not inherit by a coincidental output name. Physical tables must have no
// TEMP shadow or conflicting saved query, and query fields must have a proven
// direct physical projection (including an explicitly mapped alias).
inline bool nativeDocumentPhysicalSource(QSqlDatabase db,const QString& table) {
    if(table.isEmpty()||table.startsWith("_la_",Qt::CaseInsensitive)||table.startsWith("sqlite_",Qt::CaseInsensitive))return false;
    QSqlQuery q(db);q.prepare("SELECT name FROM main.sqlite_schema WHERE type='table' AND upper(substr(sql,1,13))='CREATE TABLE ' AND name=? COLLATE NOCASE AND NOT EXISTS(SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE)");
    q.addBindValue(table);q.addBindValue(table);if(!q.exec()||!q.next())return false;
    const bool match=q.value(0).toString().compare(table,Qt::CaseInsensitive)==0&&!q.next();q.finish();if(!match)return false;
    try{(void)accessQuerySource(db,table);return false;}catch(const VbaRuntimeError& error){if(error.number!=3265)throw;}
    return true;
}
inline QMap<QString,NativeFieldDisplayProperties> nativeDocumentInheritedDisplay(QSqlDatabase db,const QString& source) {
    if(source.isEmpty())return {};
    QString table=source;QVector<AccessQueryColumn> projection;
    if(nativeDocumentPhysicalSource(db,table)) {
        const auto record=db.record(table);for(int i=0;i<record.count();++i)projection.append(AccessQueryColumn{i,{}});
    }else{
        QString sql=source;
        try {
            if(!sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive))sql=accessQuerySource(db,source);
            table=editableAccessQueryTable(db,sql,nullptr,nullptr,&projection);
        }catch(const VbaRuntimeError&){return {};}
        if(!nativeDocumentPhysicalSource(db,table))return {};
    }
    const auto display=nativeTableFieldDisplayProperties(db,table);const auto record=db.record(table);QMap<QString,NativeFieldDisplayProperties> result;
    for(const auto& field:projection) {
        if(field.column<0||field.column>=record.count())throw VbaRuntimeError(3251,"Bound precision projection unavailable");
        const auto physical=record.fieldName(field.column),name=(field.alias.isEmpty()?physical:field.alias).toCaseFolded();
        if(const auto props=display.constFind(physical.toCaseFolded());props!=display.cend()) {
            auto projected=*props;
            // An explicit projected alias remains the field caption; only
            // inherit numeric presentation from its proved physical origin.
            if(!field.alias.isEmpty())projected.caption.reset();
            result.insert(name,projected);
        }
    }
    return result;
}
inline QJsonObject nativeDocumentInheritedPrecision(const QMap<QString,NativeFieldDisplayProperties>& display) {
    QJsonObject result;for(auto it=display.cbegin();it!=display.cend();++it)if(const auto places=it.value().decimalPlaces;places&&(*places==255||(*places>=0&&*places<=15)))result.insert(it.key(),*places);return result;
}
inline QJsonObject nativeDocumentInheritedPrecision(QSqlDatabase db,const QString& source) {return nativeDocumentInheritedPrecision(nativeDocumentInheritedDisplay(db,source));}
}
