#pragma once
#include "access_field_presentation.hpp"
#include "access_query.hpp"
#include "native_column_widths.hpp"
#include "access_table_import.hpp"
#include "vba_qt_value.hpp"
#include "native_report_combo_lookup.hpp"
#include <QSqlDatabase>
#include <QSqlQuery>
#include <QSqlError>
#include <QSet>
#include <QHash>
#include <optional>

namespace linaccess {
struct NativeTableLookupChoice {
    QVariant key;
    QString caption;
};
struct NativeTableLookup {
    QVector<NativeTableLookupChoice> choices;
    QHash<QString,QString> captions;
    std::optional<QString> caption(const QVariant& value) const {
        const auto key=nativeReportLookupKey(value);
        if(!key || !captions.contains(*key))return {};
        return captions.value(*key);
    }
};
// A deliberately bounded table lookup: two direct physical columns, stored
// key in the first (hidden) column, one visible caption, LimitToList and no
// headings. Do not run original SQL, callbacks, expressions or missing
// references. Generate a read-only projection of independently proven names.
inline std::optional<NativeTableLookup> nativeTableLookup(QSqlDatabase db,const QJsonObject& presentation,const QString& fieldType) {
    if(presentation.value("displaycontrol")!=111 || presentation.value("rowsourcetype")!="Table/Query" ||
       presentation.value("boundcolumn")!=1 || presentation.value("columncount")!=2 ||
       presentation.value("columnheads")!=false || presentation.value("limittolist")!=true ||
       !presentation.value("columnwidths").isString() || !presentation.value("rowsource").isString())return {};
    const auto unsupported=[] {throw VbaRuntimeError(3251,"Native table lookup source is unsupported or unproven");};
    const auto widths=nativeColumnWidths(presentation.value("columnwidths").toString());
    if(widths.size()!=2 || widths[0]!=0 || widths[1]<=0)return {};
    // Access exports identifiers such as 3_tbl_Rezepte unquoted. A token
    // must resolve to one actual physical table/column; never evaluate it.
    const QString ident=R"((?:\[(?:[^\]\r\n]|\]\])+\]|[A-Za-z0-9_]+))";
    const auto unbracket=[](QString name){if(name.startsWith('[')&&name.endsWith(']')){name=name.mid(1,name.size()-2);name.replace("]]","]");}return name;};
    const auto quoted=[](QString name){name.replace('"',"\"\"");return '"'+name+'"';};
    const auto source=presentation.value("rowsource").toString().trimmed();
    if(source.isEmpty()||source.size()>8192)unsupported();
    const QRegularExpression statement("^SELECT\\s+(.+?)\\s+FROM\\s+("+ident+")(?:\\s+ORDER\\s+BY\\s+(.+?))?\\s*;?$",QRegularExpression::CaseInsensitiveOption|QRegularExpression::DotMatchesEverythingOption);
    const auto match=statement.match(source);
    if(!match.hasMatch())unsupported();
    const auto requested=unbracket(match.captured(2));
    if(requested.startsWith("_la_",Qt::CaseInsensitive)||requested.startsWith("sqlite_",Qt::CaseInsensitive))unsupported();
    QSqlQuery tableQuery(db);tableQuery.prepare("SELECT name FROM main.sqlite_schema WHERE type='table' AND upper(substr(sql,1,13))='CREATE TABLE ' AND name=? COLLATE NOCASE AND NOT EXISTS(SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE)");tableQuery.addBindValue(requested);tableQuery.addBindValue(requested);
    if(!tableQuery.exec())throw VbaRuntimeError(3146,"Table lookup catalogue unavailable");
    if(!tableQuery.next())throw VbaRuntimeError(3078,"Table lookup physical source missing");
    const auto table=tableQuery.value(0).toString();if(tableQuery.next())unsupported();tableQuery.finish();
    try{(void)accessQuerySource(db,table);unsupported();}catch(const VbaRuntimeError& error){if(error.number!=3265)throw;}
    QSqlQuery schema(db);if(!schema.exec("PRAGMA main.table_info("+quoted(table)+")"))throw VbaRuntimeError(3146,"Table lookup schema unavailable");
    QStringList fields;while(schema.next())fields.append(schema.value(1).toString());schema.finish();
    const auto sourceTypes=sqliteColumnTypes(db,table);
    const QRegularExpression direct("^(?:("+ident+")\\s*\\.\\s*)?("+ident+")$",QRegularExpression::CaseInsensitiveOption);
    const auto canonical=[&](const QString& text) {
        const auto m=direct.match(text.trimmed());if(!m.hasMatch()||(!m.captured(1).isEmpty()&&unbracket(m.captured(1)).compare(requested,Qt::CaseInsensitive)!=0))unsupported();
        QString field;for(const auto& name:fields)if(name.compare(unbracket(m.captured(2)),Qt::CaseInsensitive)==0){if(!field.isEmpty())unsupported();field=name;}
        if(field.isEmpty())throw VbaRuntimeError(3061,"Table lookup field missing");return field;
    };
    const auto projection=match.captured(1).split(',');if(projection.size()!=2)unsupported();
    const auto keyField=canonical(projection[0]),captionField=canonical(projection[1]);if(keyField==captionField)unsupported();
    const auto family=[](const QString& type){static const QSet<QString> integers{"INTEGER","INT","INTEGER1","INTEGER2","INTEGER4","SMALLINT","TINYINT","BIGINT","LONG"};if(integers.contains(type.toUpper()))return QString("I");if(type=="TEXT"||type=="VARCHAR"||type=="MEMO")return QString("T");return QString{};};
    const auto keyFamily=family(sourceTypes.value(keyField.toCaseFolded())),captionFamily=family(sourceTypes.value(captionField.toCaseFolded()));
    if(keyFamily.isEmpty()||captionFamily.isEmpty()||family(fieldType)!=keyFamily)unsupported();
    QStringList ordering; if(!match.captured(3).isEmpty())for(auto item:match.captured(3).split(',')){
        const auto direction=QRegularExpression("\\s+(ASC|DESC)\\s*$",QRegularExpression::CaseInsensitiveOption).match(item);
        QString order=" ASC";if(direction.hasMatch()){order=" "+direction.captured(1).toUpper();item.truncate(direction.capturedStart());}
        ordering.append(quoted(canonical(item))+order);
    }
    const auto sql="SELECT "+quoted(keyField)+","+quoted(captionField)+" FROM main."+quoted(table)+(ordering.isEmpty()?QString{}:" ORDER BY "+ordering.join(','))+" LIMIT 10001";
    QSqlQuery rows(db);if(!rows.exec(sql))throw VbaRuntimeError(3146,"Table lookup read failed");
    NativeTableLookup result;QSet<QString> seen;qsizetype units=0;
    while(rows.next()){
        if(result.choices.size()>=10000)unsupported();
        const auto key=rows.value(0),value=rows.value(1);
        const auto identity=nativeReportLookupKey(key);if(!identity||!identity->startsWith(keyFamily+':'))unsupported();
        const auto folded=keyFamily=="T"?identity->toCaseFolded():*identity;if(seen.contains(folded))unsupported();seen.insert(folded);
        QString caption;if(!value.isNull()){
            const auto checked=nativeReportLookupKey(value);
            if(!checked||!checked->startsWith(captionFamily+':'))unsupported();
            caption=checked->mid(2);if(caption.contains(QChar(0))||caption.contains('\n')||caption.contains('\r'))unsupported();
        }
        units+=identity->size()+caption.size();if(units>4000000)unsupported();
        result.choices.append({key,caption});result.captions.insert(*identity,caption);
    }
    if(rows.lastError().isValid())throw VbaRuntimeError(3146,"Table lookup read failed");
    return result;
}
}
