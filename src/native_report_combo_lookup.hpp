#pragma once
#include "access_form_import.hpp"
#include "access_query.hpp"
#include "native_column_widths.hpp"
#include "vba_runtime.hpp"
#include <QSqlDatabase>
#include <QSqlQuery>
#include <QSqlError>
#include <QSet>
#include <QHash>
#include <QRegularExpression>
#include <QVariant>
#include <optional>
#include <limits>

namespace linaccess {
struct NativeReportLookupCaption {QString text;bool numeric{};};
// Keep integer and text keys distinct; never compare display text or coerce
// an orphaned key into a different stored type. Text case-fold collisions are
// refused rather than depending on a different Jet/SQLite collation.
inline std::optional<QString> nativeReportLookupKey(const QVariant& value) {
    if(value.isNull())return {};
    switch(value.metaType().id()) {
    case QMetaType::Int:case QMetaType::LongLong:case QMetaType::UInt:return "I:"+QString::number(value.toLongLong());
    case QMetaType::ULongLong:if(value.toULongLong()<=quint64(std::numeric_limits<qint64>::max()))return "I:"+QString::number(value.toLongLong());return {};
    case QMetaType::QString:return "T:"+value.toString();
    default:return {};
    }
}
struct NativeReportLookup {
    int recordColumn{-1};QString keyFamily;QHash<QString,NativeReportLookupCaption> captions;
    NativeReportLookupCaption caption(const QVariant& value) const {
        if(value.isNull())return {};
        const auto key=nativeReportLookupKey(value);if(!key||!key->startsWith(keyFamily+':')||!captions.contains(*key))throw VbaRuntimeError(3251,"Report lookup key unavailable or unproved");
        return captions.value(*key);
    }
};
// An initially closed set of direct, static physical table projections.
// A saved QueryDef may supply this same shape, but its SQL is parsed rather
// than executed, and arbitrary expressions, joins and parameters are refused.
inline NativeReportLookup nativeReportComboLookup(QSqlDatabase db,const AccessVisualControl& control,const QStringList& recordColumns,const QVector<QString>& recordTypes,const QVector<QVariantList>& recordRows) {
    const auto unsupported=[] {throw VbaRuntimeError(3251,"Report lookup configuration unsupported");};
    const auto family=[](QString type){type=type.trimmed().toUpper();static const QSet<QString> integers{"INTEGER","INT","INTEGER1","INTEGER2","INTEGER4","SMALLINT","TINYINT","BIGINT","LONG"};if(integers.contains(type))return QString("I");if(QRegularExpression(R"(^(?:TEXT|CHAR|VARCHAR|NCHAR|NVARCHAR|MEMO|LONGTEXT)(?:\([0-9]+\))?$)").match(type).hasMatch())return QString("T");return QString{};};
    if(control.type!="ComboBox"||control.section!="Section"||control.boundColumn<=0||control.columnCount<=0||control.columnCount>32||control.boundColumn>control.columnCount||!control.format.isEmpty()||control.textAlign<0||control.textAlign>3||control.canGrow||control.canShrink||control.runningSum||control.hideDuplicates||!control.onClick.isEmpty()||!control.onChange.isEmpty()||!control.onNotInList.isEmpty()||!control.beforeUpdate.isEmpty()||!control.afterUpdate.isEmpty())unsupported();
    const auto type=control.rowSourceType.trimmed();if(!type.isEmpty()&&type.compare("Table/Query",Qt::CaseInsensitive)!=0&&type.compare("Tabelle/Abfrage",Qt::CaseInsensitive)!=0)unsupported();
    NativeReportLookup result;
    auto field=control.controlSource.trimmed();if(field.startsWith('[')&&field.endsWith(']')){field=field.mid(1,field.size()-2);field.replace("]]","]");}
    for(int col=0;col<recordColumns.size();++col)if(recordColumns[col].compare(field,Qt::CaseInsensitive)==0){if(result.recordColumn>=0)unsupported();result.recordColumn=col;}
    if(result.recordColumn<0||field.isEmpty())unsupported();
    const auto widths=nativeColumnWidths(control.columnWidths);const auto rawWidths=control.columnWidths.split(';');
    int visible=-1;for(int col=0;col<control.columnCount;++col){const int width=widths.value(col,-1);if(width==0){if(!QRegularExpression(R"(^0+(?:[.,]0+)?\s*(cm|mm|in|pt)?$)",QRegularExpression::CaseInsensitiveOption).match(rawWidths.value(col).trimmed()).hasMatch())unsupported();continue;}visible=col;break;}
    if(visible<0)unsupported();
    const auto quote=[](QString name){name.replace('"',"\"\"");return '"'+name+'"';};
    const auto unbracket=[](QString name){if(name.startsWith('[')&&name.endsWith(']')){name=name.mid(1,name.size()-2);name.replace("]]","]");}return name;};
    const auto tableName=[&](const QString& name)->QString{
        if(name.isEmpty()||name.startsWith("_la_",Qt::CaseInsensitive)||name.startsWith("sqlite_",Qt::CaseInsensitive))return {};
        QSqlQuery query(db);query.prepare("SELECT name FROM main.sqlite_schema WHERE type='table' AND upper(substr(sql,1,13))='CREATE TABLE ' AND name=? COLLATE NOCASE AND NOT EXISTS(SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE)");query.addBindValue(name);query.addBindValue(name);
        if(!query.exec())throw VbaRuntimeError(3146,"Report lookup catalogue unavailable");
        if(!query.next())return {};const auto found=query.value(0).toString();if(query.next())unsupported();return found;
    };
    auto source=control.rowSource.trimmed();if(source.isEmpty()||source.size()>8192)unsupported();
    QString table;QStringList projected,orderFields;
    if(!source.startsWith("SELECT ",Qt::CaseInsensitive)) {
        table=tableName(unbracket(source));
        if(table.isEmpty()){
            try{source=accessQuerySource(db,unbracket(source)).trimmed();}
            catch(const VbaRuntimeError& error){if(error.number==3265)throw VbaRuntimeError(3078,"Report lookup source missing");throw;}
            if(!source.startsWith("SELECT ",Qt::CaseInsensitive))unsupported();
        }
    }
    if(table.isEmpty()) {
        const QString ident=R"((?:\[(?:[^\]\r\n]|\]\])+\]|[A-Za-z_][A-Za-z0-9_]*))";
        const QRegularExpression shape("^SELECT\\s+(.+?)\\s+FROM\\s+("+ident+")(?:\\s+ORDER\\s+BY\\s+(.+?))?\\s*;?$",QRegularExpression::CaseInsensitiveOption|QRegularExpression::DotMatchesEverythingOption);
        const auto statement=shape.match(source);if(!statement.hasMatch())unsupported();
        const auto named=unbracket(statement.captured(2));table=tableName(named);if(table.isEmpty())throw VbaRuntimeError(3078,"Report lookup physical source missing");
        const QRegularExpression direct("^(?:("+ident+")\\s*\\.\\s*)?("+ident+")$",QRegularExpression::CaseInsensitiveOption);
        const auto column=[&](QString text){const auto m=direct.match(text.trimmed());if(!m.hasMatch()||(!m.captured(1).isEmpty()&&unbracket(m.captured(1)).compare(named,Qt::CaseInsensitive)!=0))unsupported();return unbracket(m.captured(2));};
        for(const auto& item:statement.captured(1).split(','))projected.append(column(item));
        if(!statement.captured(3).isEmpty())for(auto item:statement.captured(3).split(',')){item.remove(QRegularExpression("\\s+(ASC|DESC)\\s*$",QRegularExpression::CaseInsensitiveOption));orderFields.append(column(item));}
    }
    // Prove the physical name and each direct field. A same-named saved
    // definition is ambiguous even if SQLite would select the table first.
    try{(void)accessQuerySource(db,table);unsupported();}catch(const VbaRuntimeError& error){if(error.number!=3265)throw;}
    QSqlQuery schema(db);if(!schema.exec("PRAGMA main.table_info("+quote(table)+")"))throw VbaRuntimeError(3146,"Report lookup schema unavailable");
    QStringList fields;QHash<QString,QString> types;while(schema.next()){const auto name=schema.value(1).toString();fields.append(name);types.insert(name,schema.value(2).toString());}schema.finish();
    if(projected.isEmpty())projected=fields;
    if(projected.size()<control.columnCount||projected.size()>255)unsupported();
    const auto canonicalField=[&](const QString& name){QString found;for(const auto& candidate:fields)if(candidate.compare(name,Qt::CaseInsensitive)==0){if(!found.isEmpty())unsupported();found=candidate;}if(found.isEmpty())throw VbaRuntimeError(3061,"Report lookup field missing");return found;};
    for(auto& col:projected)col=canonicalField(col);for(const auto& col:orderFields)(void)canonicalField(col);
    const auto keyField=projected[control.boundColumn-1],displayField=projected[visible];
    result.keyFamily=family(types.value(keyField));const auto displayFamily=family(types.value(displayField));
    if(result.keyFamily.isEmpty()||displayFamily.isEmpty()||family(recordTypes.value(result.recordColumn))!=result.keyFamily)unsupported();
    QSqlQuery query(db);if(!query.exec("SELECT "+quote(keyField)+","+quote(displayField)+" FROM main."+quote(table)+" LIMIT 10001"))throw VbaRuntimeError(3146,"Report lookup read unavailable");
    int rows=0;qsizetype textUnits=0;QSet<QString> folded;
    while(query.next()){
        if(++rows>10000)unsupported();const auto keyValue=query.value(0),display=query.value(1);if(keyValue.isNull())continue;
        const auto key=nativeReportLookupKey(keyValue);if(!key||!key->startsWith(result.keyFamily+':'))unsupported();const auto fold=key->startsWith("T:")?key->toCaseFolded():*key;
        if(folded.contains(fold))throw VbaRuntimeError(3251,"Report lookup ambiguous key");folded.insert(fold);
        NativeReportLookupCaption caption;
        if(!display.isNull()){
            const auto checked=nativeReportLookupKey(display);if(!checked||!checked->startsWith(displayFamily+':'))unsupported();caption.numeric=checked->startsWith("I:");caption.text=checked->mid(2);
            if(caption.text.contains('\n')||caption.text.contains('\r')||caption.text.contains(QChar(0)))unsupported();
        }
        textUnits+=key->size()+caption.text.size();if(textUnits>4000000)unsupported();result.captions.insert(*key,caption);
    }
    if(query.lastError().isValid())throw VbaRuntimeError(3146,"Report lookup read failed");query.finish();
    for(const auto& row:recordRows){if(result.recordColumn>=row.size())unsupported();(void)result.caption(row[result.recordColumn]);}
    return result;
}
}
