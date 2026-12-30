#pragma once
#include "access_field_presentation.hpp"
#include "access_query.hpp"
#include "access_value_list.hpp"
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
#include <bit>
#include <cmath>

namespace linaccess {
struct NativeTableLookupChoice {
    QVariant key;
    QString caption;
    QStringList displayCells,witness;
};
struct NativeTableLookup {
    QVector<NativeTableLookupChoice> choices;
    QVector<int> visibleWidths;
    bool allowFreeText{};
    QHash<QString,int> keyRows;
    const NativeTableLookupChoice* choice(const QVariant& value) const {
        const auto key=nativeReportLookupKey(value);
        if(!key || !keyRows.contains(*key))return nullptr;
        return &choices[keyRows.value(*key)];
    }
    std::optional<QString> caption(const QVariant& value) const {
        if(const auto* found=choice(value))return found->caption;
        return {};
    }
};
inline QString nativeTableLookupFamily(QString type) {
    type=type.trimmed().toUpper();
    static const QSet<QString> integers{"INTEGER","INT","INTEGER1","INTEGER2","INTEGER4","SMALLINT","TINYINT","BIGINT","LONG"};
    if(integers.contains(type))return "I";
    if(type=="TEXT"||type=="VARCHAR"||type=="MEMO"||
       QRegularExpression(R"(^(?:VARCHAR|CHAR|TEXT)\s*\(\s*[0-9]+\s*\)$)").match(type).hasMatch())return "T";
    if(type=="DOUBLE"||type=="REAL"||type=="FLOAT"||type=="SINGLE"||type=="SINGLE_REAL")return "F";
    return {};
}
// Bounded direct one/two/three-column physical projections, stored key in
// the first column and no headings. A hidden key requires LimitToList;
// unrestricted input is supported only when the key itself is visible first.
// Never execute original SQL, callbacks, expressions or missing references.
inline std::optional<NativeTableLookup> nativeTableLookup(QSqlDatabase db,const QJsonObject& presentation,const QString& fieldType) {
    if(presentation.value("displaycontrol")==111 && presentation.value("rowsourcetype")=="Value List" &&
       presentation.value("boundcolumn")==1 && presentation.value("columncount")==1 &&
       presentation.value("columnheads")==false && presentation.value("limittolist").isBool() &&
       presentation.value("rowsource").isString() && nativeTableLookupFamily(fieldType)=="T") {
        NativeTableLookup result;result.visibleWidths={-1};result.allowFreeText=!presentation.value("limittolist").toBool();
        if(presentation.contains("columnwidths")) {
            const auto widths=nativeColumnWidths(presentation.value("columnwidths").toString());
            if(widths.size()!=1||widths.first()==0)return {};
            result.visibleWidths=widths;
        }
        const auto values=parseAccessValueList(presentation.value("rowsource").toString(),1);
        QSet<QString> seen;qsizetype units=0;
        for(const auto& row:values.rows) {
            const auto key=row.value(0);const auto identity=nativeReportLookupKey(key);
            if(!identity||!identity->startsWith("T:")||seen.contains(identity->toCaseFolded()))
                throw VbaRuntimeError(3251,"Value List text key is unavailable or ambiguous");
            const auto caption=key.toString();if(caption.contains(QChar(0)))throw VbaRuntimeError(3251,"Value List text contains NUL");
            seen.insert(identity->toCaseFolded());units+=caption.size()+identity->size();if(units>4000000)throw VbaRuntimeError(3035,"Value List text limit exceeded");
            result.keyRows.insert(*identity,result.choices.size());
            result.choices.append({key,caption,{caption},{*identity}});
        }
        return result;
    }
    if(presentation.value("displaycontrol")!=111 || presentation.value("rowsourcetype")!="Table/Query" ||
       presentation.value("boundcolumn")!=1 || presentation.value("columncount").toInt()<1 || presentation.value("columncount").toInt()>3 ||
       presentation.value("columnheads")!=false || !presentation.value("limittolist").isBool() ||
       !presentation.value("columnwidths").isString() || !presentation.value("rowsource").isString())return {};
    const auto unsupported=[] {throw VbaRuntimeError(3251,"Native table lookup source is unsupported or unproven");};
    const auto widths=nativeColumnWidths(presentation.value("columnwidths").toString());
    const int count=presentation.value("columncount").toInt();
    if(widths.size()!=count)return {};
    const bool restricted=presentation.value("limittolist").toBool();
    QVector<int> visible;
    for(int col=0;col<count;++col){if(widths[col]<0)return {};if(widths[col]>0)visible.append(col);}
    if(visible.isEmpty()||(!restricted&&visible.first()!=0))return {};
    // The existing editor supports at most two visible columns; preserve
    // raw fallback for configurations with a third visible column.
    if(visible.size()>2)return {};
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
    const auto projection=match.captured(1).split(',');if(projection.size()!=count)unsupported();
    QStringList projected;QSet<QString> projectedNames;
    for(const auto& item:projection){const auto name=canonical(item);if(projectedNames.contains(name.toCaseFolded()))unsupported();projectedNames.insert(name.toCaseFolded());projected.append(name);}
    const auto keyField=projected[0];

    const auto keyFamily=nativeTableLookupFamily(sourceTypes.value(keyField.toCaseFolded()));
    if((keyFamily!="I"&&keyFamily!="T")||nativeTableLookupFamily(fieldType)!=keyFamily)unsupported();
    QStringList visibleFamilies;
    for(const int col:visible){const auto kind=nativeTableLookupFamily(sourceTypes.value(projected[col].toCaseFolded()));if(kind.isEmpty())unsupported();visibleFamilies.append(kind);}
    QStringList ordering; if(!match.captured(3).isEmpty())for(auto item:match.captured(3).split(',')){
        const auto direction=QRegularExpression("\\s+(ASC|DESC)\\s*$",QRegularExpression::CaseInsensitiveOption).match(item);
        QString order=" ASC";if(direction.hasMatch()){order=" "+direction.captured(1).toUpper();item.truncate(direction.capturedStart());}
        ordering.append(quoted(canonical(item))+order);
    }
    QStringList sqlColumns;for(const auto& column:projected)sqlColumns.append(quoted(column));
    const auto sql="SELECT "+sqlColumns.join(',')+" FROM main."+quoted(table)+(ordering.isEmpty()?QString{}:" ORDER BY "+ordering.join(','))+" LIMIT 10001";
    QSqlQuery rows(db);if(!rows.exec(sql))throw VbaRuntimeError(3146,"Table lookup read failed");
    NativeTableLookup result;result.allowFreeText=!restricted;for(const int col:visible)result.visibleWidths.append(widths[col]);
    QSet<QString> seen;qsizetype units=0;
    while(rows.next()){
        if(result.choices.size()>=10000)unsupported();
        const auto key=rows.value(0);
        const auto identity=nativeReportLookupKey(key);if(!identity||!identity->startsWith(keyFamily+':'))unsupported();
        const auto folded=keyFamily=="T"?identity->toCaseFolded():*identity;if(seen.contains(folded))unsupported();seen.insert(folded);
        NativeTableLookupChoice choice;choice.key=key;units+=identity->size();
        for(int position=0;position<visible.size();++position) {
            const auto value=rows.value(visible[position]);const auto kind=visibleFamilies[position];
            QString display,witness="N:";
            if(!value.isNull()){
                if(kind=="F") {
                    if(value.metaType().id()!=QMetaType::Double && value.metaType().id()!=QMetaType::Float)unsupported();
                    const auto number=value.toDouble();if(!std::isfinite(number))unsupported();
                    display=QString::number(number,'g',15);
                    witness="F:"+QString::number(std::bit_cast<quint64>(number),16);
                } else {
                    const auto checked=nativeReportLookupKey(value);
                    if(!checked||!checked->startsWith(kind+':'))unsupported();
                    display=checked->mid(2);witness=*checked;
                }
                // Multiline source text is valid (four actual article
                // descriptions contain CR/LF). Preserve the entire value
                // rather than dropping the list or changing its witness.
                if(display.contains(QChar(0)))unsupported();
            }
            units+=display.size()+witness.size();if(units>4000000)unsupported();
            choice.displayCells.append(display);choice.witness.append(witness);
        }
        choice.caption=choice.displayCells.first();
        result.keyRows.insert(*identity,result.choices.size());
        result.choices.append(std::move(choice));
    }
    if(rows.lastError().isValid())throw VbaRuntimeError(3146,"Table lookup read failed");
    return result;
}
}
