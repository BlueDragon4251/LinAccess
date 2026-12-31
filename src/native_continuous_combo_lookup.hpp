#pragma once
#include "native_report_combo_lookup.hpp"
#include "access_value_list.hpp"
#include "native_combo_policy.hpp"

namespace linaccess {
// A static Value List uses the same typed key/caption contract as the
// physical lookup. Never coerce its textual keys into numeric records.
inline NativeReportLookup nativeContinuousComboLookup(QSqlDatabase db,const AccessVisualControl& control,
        const QStringList& recordColumns,const QVector<QString>& recordTypes,const QVector<QVariantList>& recordRows) {
    const auto sourceType=control.rowSourceType.trimmed();
    const bool valueList=sourceType.compare("Value List",Qt::CaseInsensitive)==0||sourceType.compare("Wertliste",Qt::CaseInsensitive)==0;
    if(!valueList)return nativeReportComboLookup(db,control,recordColumns,recordTypes,recordRows);
    const auto unsupported=[] {throw VbaRuntimeError(3251,"Continuous Value List lookup configuration unsupported");};
    if(control.type!="ComboBox"||control.section!="Section"||control.boundColumn<=0||control.columnCount<=0||
       control.columnCount>32||control.boundColumn>control.columnCount||!control.format.isEmpty()||!control.inputMask.isEmpty()||
       control.textAlign<0||control.textAlign>3||control.canGrow||control.canShrink||control.runningSum||control.hideDuplicates||
       !control.onClick.isEmpty()||!control.onChange.isEmpty()||!control.onNotInList.isEmpty()||!control.beforeUpdate.isEmpty()||!control.afterUpdate.isEmpty())
        unsupported();
    NativeReportLookup result;result.keyFamily="T";
    auto field=control.controlSource.trimmed();
    if(field.startsWith('[')&&field.endsWith(']')){field=field.mid(1,field.size()-2);field.replace("]]","]");}
    for(int col=0;col<recordColumns.size();++col)if(recordColumns[col].compare(field,Qt::CaseInsensitive)==0){
        if(result.recordColumn>=0)unsupported();result.recordColumn=col;
    }
    static const QRegularExpression text(R"(^(?:TEXT|CHAR|VARCHAR|NCHAR|NVARCHAR|MEMO|LONGTEXT)(?:\([0-9]+\))?$)");
    if(result.recordColumn<0||field.isEmpty()||!text.match(recordTypes.value(result.recordColumn).trimmed().toUpper()).hasMatch())unsupported();
    const auto widths=nativeColumnWidths(control.columnWidths);const auto rawWidths=control.columnWidths.split(';');
    int visible=-1;
    for(int col=0;col<control.columnCount;++col) {
        const int width=widths.value(col,-1);
        if(width==0) {
            if(!QRegularExpression(R"(^0+(?:[.,]0+)?\s*(cm|mm|in|pt)?$)",QRegularExpression::CaseInsensitiveOption).match(rawWidths.value(col).trimmed()).hasMatch())unsupported();
            continue;
        }
        visible=col;break;
    }
    if(visible<0||control.rowSource.size()>8192)unsupported();
    auto source=parseAccessValueList(control.rowSource.trimmed(),control.columnCount);
    if(control.columnHeads&&!source.rows.isEmpty())source.rows.removeFirst(); // Exact native row model semantics.
    QSet<QString> folded;qsizetype units=0;
    for(const auto& row:source.rows) {
        const auto keyValue=row.value(control.boundColumn-1),display=row.value(visible);
        if(keyValue.isNull())continue;
        const auto key=nativeReportLookupKey(keyValue);
        if(!key||!key->startsWith("T:")||folded.contains(key->toCaseFolded()))unsupported();
        const auto caption=display.isNull()?QString{}:display.toString();
        if(key->contains(QChar(0))||caption.contains(QChar(0))||caption.contains('\n')||caption.contains('\r'))unsupported();
        units+=key->size()+caption.size();if(units>4000000)unsupported();
        folded.insert(key->toCaseFolded());result.captions.insert(*key,{caption,false});
    }
    for(const auto& row:recordRows) {
        if(result.recordColumn>=row.size())unsupported();(void)result.caption(row[result.recordColumn]);
    }
    return result;
}
inline bool nativeEditableContinuousComboShape(const AccessVisualControl& control,const QString& type) {
    const auto source=control.rowSourceType.trimmed();
    const bool isTable=source.compare("Table/Query",Qt::CaseInsensitive)==0;
    const bool isValue=source.compare("Value List",Qt::CaseInsensitive)==0||source.compare("Wertliste",Qt::CaseInsensitive)==0;
    const bool text=type=="TEXT"||type.startsWith("VARCHAR(")||type.startsWith("CHAR(");
    return control.type=="ComboBox"&&(isTable||isValue)&&control.boundColumn==1&&control.columnCount>=1&&control.columnCount<=3&&
        !control.columnHeads&&nativeComboLimitToList(control)&&(text||(isTable&&(type=="INTEGER2"||type=="INTEGER4")));
}
}
