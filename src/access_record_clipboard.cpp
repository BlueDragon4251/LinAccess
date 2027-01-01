#include "access_form_preview.hpp"
#include "native_form_multi_delete_scope.hpp"
#include "dao_database.hpp"
#include "access_autonumber.hpp"
#include "csv.hpp"
#include <QRegularExpression>
#include "jet_sql_functions.hpp"
#include "native_grid_mime.hpp"
#include "native_grid_clipboard.hpp"
#include "sqlite_execution.hpp"
#include "vba_qt_value.hpp"
#include <QApplication>
#include <QClipboard>
#include <QComboBox>
#include <QJsonArray>
#include <QJsonDocument>
#include <QJsonObject>
#include <QLineEdit>
#include <QTableView>
#include <QHeaderView>
#include <QItemSelectionModel>
#include <QMimeData>
#include <QScopedValueRollback>
#include <QScopeGuard>
#include <QSet>
#include <QSignalBlocker>
#include <QSqlError>
#include <QSqlQuery>

namespace {
using linaccess::VbaRuntimeError;
QString identifier(QString name) { return '"'+name.replace('"',"\"\"")+'"'; }
QString tabCell(QString value) {
    if (value.contains('\t') || value.contains('\r') || value.contains('\n') || value.contains('"')) {
        value.replace('"',"\"\""); return '"'+value+'"';
    }
    return value;
}
}

void AccessFormPreview::copyCurrentRecord() {
    if (recordCommandRunning_) throw VbaRuntimeError(2046,"Copy during record command unavailable");
    auto* datasheet=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    const auto encodeTypedRange=[&](QAbstractItemModel* model,const QVector<int>& columns,int first,int last) {
        if(!model||columns.isEmpty()||columns.size()>255||first<0||last<first||last>=recordRows_.size()||last-first+1>1000)
            throw VbaRuntimeError(3251,"Typed clipboard range is not proved");
        checkPhysicalRecordSource();
        QSqlQuery schema(db_);
        if(!schema.exec("PRAGMA main.schema_version")||!schema.next()||schema.value(0).toLongLong()!=loadedPhysicalSchemaVersion_)
            throw VbaRuntimeError(3420,"Clipboard source schema changed");
        schema.finish();
        QVector<int> physical;QJsonArray names;QStringList physicalLabels;QSet<int> seen;
        for(int column:columns) {
            const auto name=model->headerData(column,Qt::Horizontal,Qt::UserRole).toString();
            int field=-1;const linaccess::AccessVisualControl* control=nullptr;
            for(const auto& item:layout_.controls)if(item.name.compare(name,Qt::CaseInsensitive)==0) {
                if(control)throw VbaRuntimeError(3251,"Ambiguous clipboard control");control=&item;
            }
            if(!control||control->type!="TextBox")
                throw VbaRuntimeError(3251,"Clipboard field binding is not proved");
            auto binding=control->controlSource.trimmed();
            if(binding.startsWith('[')&&binding.endsWith(']'))binding=binding.mid(1,binding.size()-2).replace("]]","]");
            if(binding.isEmpty()||binding.startsWith('='))
                throw VbaRuntimeError(3251,"Clipboard field binding is not proved");
            // The visible control name is not necessarily the
            // physical field name. Resolve its direct ControlSource,
            // not the attached label or the displayed value.
            for(int i=0;i<dataColumns_.size();++i) if(dataColumns_[i].compare(binding,Qt::CaseInsensitive)==0) {
                if(field>=0)throw VbaRuntimeError(3251,"Ambiguous clipboard field");field=i;
            }
            if(field<0||seen.contains(field)||dataTypes_.value(dataColumns_[field].toCaseFolded()).isEmpty())
                throw VbaRuntimeError(3251,"Clipboard physical field is not proved");
            seen.insert(field);physical.append(field);names.append(dataColumns_[field]);physicalLabels.append(tabCell(dataColumns_[field]));
        }
        QJsonArray rows;
        for(int row=first;row<=last;++row) {
            if(recordRows_.at(row).size()!=dataColumns_.size())throw VbaRuntimeError(3251,"Clipboard source row changed");
            QJsonArray cells;
            for(int field:physical) {
                auto value=recordRows_.at(row).at(field);
                const auto type=dataTypes_.value(dataColumns_[field].toCaseFolded());
                if(!value.isNull()&&type=="DECIMAL_EXACT")
                    value=QString::fromStdString(linaccess::qtFieldValue(value,type).asText());
                cells.append(linaccess::nativeGridEncode(value,type));
            }
            rows.append(cells);
        }
        const auto data=QJsonDocument(QJsonObject{{"version",1},{"fields",names},{"rows",rows},{"form_range",true}}).toJson(QJsonDocument::Compact);
        if(data.size()>linaccess::nativeGridMimeLimit)throw VbaRuntimeError(3035,"Typed clipboard exceeds its native limit");
        return std::pair<QByteArray,QStringList>{data,physicalLabels};
    };
    const bool columnSelected=datasheet&&datasheet->property("la_form_column_anchor").isValid();
    const auto extend=datasheet?datasheet->property("la_form_extend_selection").toMap():QVariantMap{};
    if(extend.value("selected").toBool()) {
        if(!datasheet||!property("la_form_datasheet_active").toBool()||
            (property("la_form_datasheet_editable").toBool()&&
             (!property("la_form_column_range_capable").toBool()||!linaccess::nativeFormColumnRangeEventFree(layout_)))||
            recordSelected_||columnSelected||dirty_||dataTruncated_||currentRecordIndex_!=extend.value("row").toInt()+1)
            throw VbaRuntimeError(3251,"Unproven Extend selection");
        const auto text=linaccess::nativeGridClipboardText(*datasheet,[&](const QModelIndex& cell) {
            if(datasheet->model()->data(cell,Qt::CheckStateRole).isValid())throw VbaRuntimeError(3251,"Unsupported Extend clipboard field");
            return datasheet->model()->data(cell,Qt::DisplayRole).toString();
        });
        // Preserve the plain cell-only clipboard for all rectangles.
        // On a bounded stored-row rectangle of a proved direct writable
        // form, also attach exact native field values for matching
        // rectangle paste or the existing named PasteAppend path.
        if(property("la_form_column_range_capable").toBool()&&linaccess::nativeFormColumnRangeEventFree(layout_)&&directTable_)try {
            auto* model=datasheet->model();auto* selection=datasheet->selectionModel();
            if(!model||!selection)throw VbaRuntimeError(3251,"No visible source selection");
            const auto selected=selection->selectedIndexes();
            if(selected.isEmpty()||selected.size()>255000)throw VbaRuntimeError(3251,"Unproved stored clipboard selection");
            int first=selected.front().row(),last=first;
            for(const auto& cell:selected) {
                if(datasheet->isColumnHidden(cell.column())||datasheet->isRowHidden(cell.row()))
                    throw VbaRuntimeError(3251,"Clipboard rectangle contains hidden fields or rows");
                first=qMin(first,cell.row());last=qMax(last,cell.row());
            }
            if(first<0||last>=recordRows_.size()||last>=rowIds_.size()||last-first+1>1000)
                throw VbaRuntimeError(3251,"Unproved stored clipboard rows");
            QVector<int> columns;
            for(int visual=0;visual<datasheet->horizontalHeader()->count();++visual) {
                const int column=datasheet->horizontalHeader()->logicalIndex(visual);
                if(!datasheet->isColumnHidden(column)&&selection->isSelected(model->index(first,column)))columns.append(column);
            }
            if(columns.isEmpty()||columns.size()>255||qint64(last-first+1)*columns.size()!=selected.size())
                throw VbaRuntimeError(3251,"Unproved stored clipboard fields");
            for(int row=first;row<=last;++row) {
                if(rowIds_.value(row).isNull())throw VbaRuntimeError(3251,"Unproved stored clipboard row identity");
                for(int column:columns)if(!selection->isSelected(model->index(row,column)))
                    throw VbaRuntimeError(3251,"Unproved clipboard rectangle cells");
            }
            const auto data=encodeTypedRange(model,columns,first,last).first;
            auto* mime=new QMimeData;mime->setText(text);mime->setData(linaccess::nativeGridMime,data);
            QApplication::clipboard()->setMimeData(mime);return;
        }catch(const VbaRuntimeError&) {
            // Keep the already proved displayed text when native physical
            // typing is unavailable or the range exceeds its bound.
        }
        QApplication::clipboard()->setText(text);return;
    }
    if (!recordSelected_&&!columnSelected) {
        auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());
        if (editor && isAncestorOf(editor)) { editor->copy(); return; }
        throw VbaRuntimeError(2046,"Copy requires record or text selection");
    }
    if (layout_.kind!=linaccess::AccessDocumentKind::Form || !dataSourceAvailable_ || currentRecordIndex_<1 || currentRecordIndex_>recordRows_.size())
        throw VbaRuntimeError(2046,"Record copy unavailable");
    if(auto* grid=datasheet;grid&&(columnSelected||grid->property("la_form_record_tail").isValid()||grid->property("la_form_record_all").toBool())) {
        // Copy the supported multiple-record selection as visible values
        // with their field names, never hidden physical
        // fields or a misleading single-record typed clipboard block.
        const int anchor=currentRecordIndex_-1,tail=grid->property("la_form_record_tail").toInt();
        const bool all=columnSelected||grid->property("la_form_record_all").toBool();
        const int first=all?0:qMin(anchor,tail),last=all?int(recordRows_.size())-1:qMax(anchor,tail);
        auto* model=grid->model();auto* selection=grid->selectionModel();
        const bool typedRange=columnSelected?property("la_form_column_range_capable").toBool():property("la_form_multi_delete_capable").toBool();
        if(!property("la_form_datasheet_active").toBool()||
            ((property("la_form_datasheet_editable").toBool()||(directTable_&&(layout_.allowEdits||layout_.allowAdditions||layout_.allowDeletions)))&&
             !typedRange)||
            dirty_||!model||!selection||first<0||last>=recordRows_.size()||last>=model->rowCount()||
            qint64(last-first+1)*model->columnCount()>1000000)
            throw VbaRuntimeError(3251,"Unproven multiple-record clipboard selection");
        QVector<int> columns;QStringList labels;
        const int columnAnchor=grid->property("la_form_column_anchor").toInt(),columnTail=grid->property("la_form_column_tail").toInt();
        const int firstColumn=qMin(columnAnchor,columnTail),lastColumn=qMax(columnAnchor,columnTail);
        int rank=0;
        for(int visual=0;visual<grid->horizontalHeader()->count();++visual) {
            const int column=grid->horizontalHeader()->logicalIndex(visual);
            if(grid->isColumnHidden(column))continue;
            const int currentRank=rank++;
            if(columnSelected&&(currentRank<firstColumn||currentRank>lastColumn))continue;
            columns.append(column);labels.append(tabCell(model->headerData(column,Qt::Horizontal,Qt::UserRole).toString()));
        }
        if(columnSelected&&(dataTruncated_||
            (property("la_form_datasheet_editable").toBool()&&
             (!property("la_form_column_range_capable").toBool()||!linaccess::nativeFormColumnRangeEventFree(layout_)))||
            firstColumn<0||lastColumn>=rank||columns.size()!=lastColumn-firstColumn+1||
            selection->selectedIndexes().size()!=qint64(last-first+1)*columns.size()))
            throw VbaRuntimeError(3251,"Unproven column clipboard selection");
        if(columns.isEmpty())throw VbaRuntimeError(2046,"No visible fields");
        QString text=labels.join('\t');
        for(int row=first;row<=last;++row) {
            if(grid->isRowHidden(row))throw VbaRuntimeError(3251,"Hidden clipboard record");
            QStringList values;
            for(int column:columns) {
                const auto cell=model->index(row,column);
                if(!selection->isSelected(cell)||model->data(cell,Qt::CheckStateRole).isValid())
                    throw VbaRuntimeError(3251,"Unproven plain-text clipboard rectangle");
                const auto value=model->data(cell,Qt::DisplayRole).toString();
                if(value.contains(QChar::Null)||!value.isValidUtf16())throw VbaRuntimeError(3251,"Unsupported clipboard text");
                values.append(tabCell(value));
            }
            text+='\n';text+=values.join('\t');
            if(text.size()>4*1024*1024)throw VbaRuntimeError(3035,"Clipboard text exceeds its native limit");
        }
        // Preserve the plain-text clipboard in all supported ranges.
        // On a bounded complete direct form, independently map each visible
        // text control to its actual physical column before also publishing
        // the existing typed multi-row MIME. Never infer a query/alias type
        // from the displayed value or include an undisplayed bound column.
        if(typedRange&&directTable_&&!dataTruncated_&&
            last-first+1<=1000&&columns.size()<=255) {
            try {
                const auto [data,physicalLabels]=encodeTypedRange(model,columns,first,last);
                const auto namedText=physicalLabels.join('\t')+text.mid(labels.join('\t').size());
                if(namedText.size()>4*1024*1024)throw VbaRuntimeError(3035,"Named clipboard text exceeds its native limit");
                auto* mime=new QMimeData;mime->setText(namedText);mime->setData(linaccess::nativeGridMime,data);
                QApplication::clipboard()->setMimeData(mime);return;
            }catch(const VbaRuntimeError&) {
                // A proven display rectangle remains useful for external
                // copy even when its native physical typing is unavailable.
            }
        }
        QApplication::clipboard()->setText(text);return;
    }
    if (!saveRecord()) throw VbaRuntimeError(2501,"Copy save cancelled");
    const auto& row=recordRows_[currentRecordIndex_-1];
    if (dataColumns_.size()>255 || row.size()!=dataColumns_.size()) throw VbaRuntimeError(3035,"Clipboard column limit exceeded");
    QJsonArray fields; QStringList labels,values;
    for (qsizetype i=0;i<row.size();++i) {
        const auto& name=dataColumns_[i];
        const auto& value=row[i];
        const auto type=dataTypes_.value(name.toCaseFolded());
        auto storage=value;
        auto storageType=type;
        QString text;
        if(!value.isNull() && (type=="CURRENCY_REAL" || type=="CURRENCY_TICKS" || type=="DECIMAL_EXACT")) {
            const auto scalar=linaccess::qtFieldValue(value,type);
            text=QString::fromStdString(scalar.asText());
            if(type=="DECIMAL_EXACT") storage=text;
            if(type=="CURRENCY_REAL") {
                storage=QVariant::fromValue(static_cast<qlonglong>(scalar.currencyUnits));
                storageType="CURRENCY_TICKS";
            }
        } else {
            text=value.metaType().id()==QMetaType::QByteArray ? QStringLiteral("0x")+QString::fromLatin1(value.toByteArray().toHex()) : value.toString();
        }
        auto field=linaccess::nativeGridEncode(storage,storageType);
        field.insert("name",name);
        fields.append(field);
        labels.append(tabCell(name));
        values.append(tabCell(text));
    }
    const auto data=QJsonDocument(QJsonObject{{"version",1},{"fields",fields}}).toJson(QJsonDocument::Compact);
    if (data.size()>linaccess::nativeGridMimeLimit) throw VbaRuntimeError(3035,"Clipboard record limit exceeded");
    auto* mime=new QMimeData; mime->setData(linaccess::nativeRecordMime,data); mime->setText(labels.join('\t')+'\n'+values.join('\t'));
    QApplication::clipboard()->setMimeData(mime);
}

void AccessFormPreview::pasteAppendRecord() {
    if(partialDatasheetQuery_)throw linaccess::VbaRuntimeError(3251,"Partial datasheet bulk append requires a separate checked insertion path");
    if(linkedSubform_)throw linaccess::VbaRuntimeError(3251,"Linked form bulk append requires a separate checked insertion path");
    using linaccess::VbaValue;
    if (recordCommandRunning_ || layout_.kind!=linaccess::AccessDocumentKind::Form || !layout_.allowAdditions || !directTable_ || !dataSourceAvailable_)
        throw VbaRuntimeError(2046,"Record append unavailable");
    for (const auto* event:{"beforeinsert","afterinsert","beforeupdate","afterupdate","ondirty"})
        if (!layout_.events.value(event).trimmed().isEmpty()) throw VbaRuntimeError(3251,"PasteAppend insertion event pipeline unsupported");
    const auto* mime=QApplication::clipboard()->mimeData();
    if (!mime) throw VbaRuntimeError(2046,"No native record on clipboard");
    const bool recordMime=mime->hasFormat(linaccess::nativeRecordMime),gridMime=mime->hasFormat(linaccess::nativeGridMime);
    if(recordMime && gridMime) throw VbaRuntimeError(2046,"Ambiguous native clipboard formats");
    const bool external=!recordMime&&!gridMime;
    const bool formRange=gridMime&&linaccess::nativeClipboardObject(mime->data(linaccess::nativeGridMime)).value("form_range")==QJsonValue(true);
    linaccess::NativeClipboardBlock block;
    if(recordMime) block=linaccess::nativeRecordDecode(mime->data(linaccess::nativeRecordMime));
    else if(gridMime) block.rows=linaccess::nativeGridDecodeBlock(mime->data(linaccess::nativeGridMime),&block.fields);
    else {
        if(!mime->hasText())throw VbaRuntimeError(2046,"No named record data on clipboard");
        const auto text=mime->text();if(!text.contains('\n')&&!text.contains('\r'))throw VbaRuntimeError(2046,"External append requires a header and records");
        if(text.size()>4*1024*1024 || !text.isValidUtf16() || text.contains(QChar::Null))throw VbaRuntimeError(3035,"External append text exceeds supported size or encoding");
        const auto utf8=text.toUtf8();std::vector<std::vector<linaccess::CsvField>> parsed;
        try{parsed=linaccess::parseTsvDetailed(std::string_view(utf8.constData(),utf8.size()));}catch(const std::exception&){throw VbaRuntimeError(13,"Invalid external tab-delimited data");}
        if(parsed.size()<2 || parsed.size()>1001 || parsed.front().size()>255)throw VbaRuntimeError(3035,"External append requires 1–1000 records and a header");
        QSet<QString> seen;for(const auto& field:parsed.front()){const auto name=QString::fromUtf8(field.value),key=name.toCaseFolded();if(name.isEmpty()||seen.contains(key))throw VbaRuntimeError(13,"External append requires unique field names");seen.insert(key);block.fields.append(name);}
        for(size_t row=1;row<parsed.size();++row){if(parsed[row].size()!=parsed.front().size())throw VbaRuntimeError(13,"External append field shape mismatch");QVector<QVariant> values;for(const auto& cell:parsed[row])values.append(!cell.quoted&&cell.value.empty()?QVariant{}:QVariant(QString::fromUtf8(cell.value)));block.rows.append(std::move(values));}
    }
    if(block.fields.isEmpty() || block.fields.size()>255 || block.rows.isEmpty() || block.rows.size()>1000)
        throw VbaRuntimeError(3035,"Clipboard record shape or append limit exceeded");
    if(recordMime && block.fields.size()!=dataColumns_.size())throw VbaRuntimeError(13,"Clipboard field shape mismatch");
    QMap<QString,int> source;
    for(int i=0;i<block.fields.size();++i) {
        const auto key=block.fields[i].toCaseFolded();if(!dataColumns_.contains(block.fields[i],Qt::CaseInsensitive))throw VbaRuntimeError(3265,"Clipboard column unavailable");source.insert(key,i);
    }
    QString table;
    for (const auto& candidate:db_.tables()) if (candidate.compare(physicalFormTable_,Qt::CaseInsensitive)==0) { table=candidate; break; }
    if (table.isEmpty()) throw VbaRuntimeError(3078,"Append table unavailable");
    checkPhysicalRecordSource();
    QSet<QString> counters;QMap<QString,QJsonObject> fieldMetadata;
    bool hasFieldMetadata=false;
    QSqlQuery metadata(db_); metadata.prepare("SELECT definition FROM main._la_table_schema WHERE table_name=?"); metadata.addBindValue(table);
    if (metadata.exec() && metadata.next()) {
        hasFieldMetadata=true;
        for (const auto& value:QJsonDocument::fromJson(metadata.value(0).toByteArray()).array()) {
            const auto field=value.toObject();const auto name=field["name"].toString().toCaseFolded();
            if(field["auto_number"].toBool())counters.insert(name);
            fieldMetadata.insert(name,field);
        }
    }
    metadata.finish();
    // Only the explicit native range format may omit an unbound target
    // field with a proved physical literal default or nullable no-default. Existing generic/single
    // record clipboard formats retain their previous complete-field checks.
    QMap<QString,QString> physicalDefaults;QSet<QString> physicalNullableWithoutDefault;
    const bool defaultOmissions=formRange&&directTable_&&!layout_.nativeQueryUpdateOnly&&!layout_.nativeQueryFullWrites&&
        !linkedSubform_&&!layout_.dataEntry&&!filterOn_&&!orderByOn_&&!dataTruncated_&&!dirty_&&
        layout_.recordSource.trimmed().compare(table,Qt::CaseInsensitive)==0&&linaccess::nativeFormMultiDeleteEventFree(layout_);
    if(defaultOmissions) {
        QSqlQuery defaults(db_);
        if(!defaults.prepare("SELECT name,dflt_value,\"notnull\" FROM pragma_table_xinfo(?,'main') WHERE hidden=0 AND pk=0"))
            throw VbaRuntimeError(3146,"Clipboard destination defaults unavailable");
        defaults.addBindValue(table);
        if(!defaults.exec())throw VbaRuntimeError(3146,"Clipboard destination defaults unavailable");
        while(defaults.next()) {
            const auto field=defaults.value(0).toString().toCaseFolded();
            if(!defaults.value(1).isNull())physicalDefaults.insert(field,defaults.value(1).toString().trimmed());
            else if(defaults.value(2).toInt()==0)physicalNullableWithoutDefault.insert(field);
        }
    }
    const auto generated=linaccess::generatedAccessColumns(db_,table);
    QStringList columns,placeholders;QVector<QVariantList> values(block.rows.size());
    for (const auto& column:dataColumns_) {
        const auto name=column.toCaseFolded();
        if (counters.contains(name) && !generated.contains(name)) throw VbaRuntimeError(3251,"Counter generation for this column unsupported");
        if (generated.contains(name)) continue;
        if (!source.contains(name)) {
            const auto literal=physicalDefaults.value(name);
            static const QRegularExpression literalDefault("^(?:'([^']|'')*'|[+-]?[0-9]+(?:\\.[0-9]+)?|NULL)$",QRegularExpression::CaseInsensitiveOption);
            bool unbound=true;
            for(const auto& control:layout_.controls) {
                auto binding=control.controlSource.trimmed();
                if(binding.startsWith('[')&&binding.endsWith(']'))binding=binding.mid(1,binding.size()-2);
                if(binding.compare(column,Qt::CaseInsensitive)==0){unbound=false;break;}
            }
            const auto field=fieldMetadata.value(name);
            const bool literalProved=!literal.isEmpty()&&literalDefault.match(literal).hasMatch()&&
                (!hasFieldMetadata||(field["has_default"].toBool()&&field["default_sql"].toString().trimmed()==literal));
            const bool nullProved=physicalNullableWithoutDefault.contains(name)&&
                (!hasFieldMetadata||(field["required"].isBool()&&!field["required"].toBool()&&
                    field["has_default"].isBool()&&!field["has_default"].toBool()&&field["primary_key_order"].toInt()==0));
            if(!defaultOmissions||!unbound||(!literalProved&&!nullProved))
                throw VbaRuntimeError(3265,"Clipboard column unavailable");
            continue;
        }
        const auto type=dataTypes_.value(name);
        for(int row=0;row<block.rows.size();++row) {
            auto value=block.rows[row][source.value(name)];
            if(external && !value.isNull()) {
                const auto typeName=type.toUpper(), text=value.toString();
                const bool textual=typeName=="TEXT" || typeName.contains("CHAR") || typeName.contains("MEMO");
                if(typeName.contains("BLOB") || typeName=="DECIMAL_EXACT" || (!textual && text.isEmpty()))throw VbaRuntimeError(13,"External append field type mismatch");
                if(!textual && typeName.contains("BOOL")) {const auto token=text.toCaseFolded();if(token=="true"||token=="1"||token=="-1")value=true;else if(token=="false"||token=="0")value=false;else throw VbaRuntimeError(13,"External append invalid Boolean");}
                else if(!textual && typeName.contains("INT")){static const QRegularExpression integral("^[+-]?[0-9]+$");bool valid=false;const auto number=text.toLongLong(&valid);if(!valid||!integral.match(text).hasMatch())throw VbaRuntimeError(13,"External append invalid integral value");if((typeName=="INTEGER1"&&(number<0||number>255))||(typeName=="INTEGER2"&&(number<-32768||number>32767))||(typeName=="INTEGER4"&&(number<-2147483648LL||number>2147483647LL)))throw VbaRuntimeError(6,"External append integral overflow");value=QVariant::fromValue(number);}
                else if(!textual && typeName.contains("DATE")){static const QRegularExpression iso("^[0-9]{4}-[0-9]{2}-[0-9]{2}( [0-9]{2}:[0-9]{2}:[0-9]{2})?$");if(!iso.match(text).hasMatch())throw VbaRuntimeError(13,"External append requires ISO date/time");}
                else if(!textual && typeName!="CURRENCY_REAL" && typeName!="CURRENCY_TICKS" && !typeName.contains("REAL") && !typeName.contains("DOUBLE") && !typeName.contains("FLOAT") && !typeName.contains("NUM"))throw VbaRuntimeError(3251,"External append field type unsupported");
            }
            if (value.metaType()==QMetaType::fromType<linaccess::NativeGridCurrency>()) {
                if (type!="CURRENCY_TICKS" && type!="CURRENCY_REAL" && type!="TEXT") throw VbaRuntimeError(13,"Clipboard Currency column type mismatch");
                value=linaccess::sqlFieldValue(VbaValue::currency(value.value<linaccess::NativeGridCurrency>().units),type);
            } else if (!value.isNull() && type!="BLOB" && type!="TEXT" && !(type.contains("INT",Qt::CaseInsensitive) && value.metaType().id()==QMetaType::LongLong))
                value=linaccess::sqlFieldValue(linaccess::qtFieldValue(value,type),type);
            if (!value.isNull() && ((type=="BLOB")!=(value.metaType().id()==QMetaType::QByteArray))) throw VbaRuntimeError(13,"Clipboard column type mismatch");
            values[row].append(value);
        }
        columns.append(identifier(column));placeholders.append("?");
    }
    const auto expectedQuerySql=queryWriteSql_;const auto expectedGeneration=queryWriteSchemaVersion_;const auto expectedColumns=dataColumns_;const auto expectedTypes=dataTypes_;const auto expectedIdentity=recordIdentity_;
    if (!saveRecord()) throw VbaRuntimeError(2501,"Append save cancelled");
    if(!dataSourceAvailable_ || !directTable_ || table.compare(physicalFormTable_,Qt::CaseInsensitive)!=0 || expectedColumns!=dataColumns_ || expectedTypes!=dataTypes_ || expectedIdentity!=recordIdentity_ || (layout_.nativeQueryFullWrites && (expectedQuerySql!=queryWriteSql_ || expectedGeneration!=queryWriteSchemaVersion_))) throw VbaRuntimeError(3420,"Append source changed");
    QScopedValueRollback<bool> running(recordCommandRunning_,true);
    const auto snapshot=recordsetSnapshot_; const auto oldId=currentRecordIndex_>0 ? rowIds_.value(currentRecordIndex_-1) : QVariant{};
    static unsigned long long sequence=0; const auto savepoint="linaccess_append_"+QString::number(++sequence);
    linaccess::AccessCounterSqlScope counterScope(db_);
    QSqlQuery sql(db_); if (!sql.exec("SAVEPOINT "+savepoint)) throw VbaRuntimeError(3146,"Append transaction unavailable");
    bool released=false,displayed=false;
    const auto rollback=qScopeGuard([&] {
        if (released) return;
        QSqlQuery undo(db_); (void)undo.exec("ROLLBACK TO "+savepoint); (void)undo.exec("RELEASE "+savepoint);
        if (displayed) {
            loadRecords(); const int index=oldId.isNull() ? 0 : rowIds_.indexOf(oldId)+1;
            const QSignalBlocker blocked(recordSelector_); recordSelector_->setCurrentIndex(index); currentRecordIndex_=index; loadRecord(); recordsetSnapshot_=snapshot;
        }
    });
    checkPhysicalRecordSource();
    const auto returned=" RETURNING "+identifier(recordIdentity_);
    const auto insert=columns.isEmpty() ? "INSERT INTO main."+identifier(table)+" DEFAULT VALUES"+returned : "INSERT INTO main."+identifier(table)+"("+columns.join(',')+") VALUES("+placeholders.join(',')+")"+returned;
    QVector<QVariant> identities;
    {
        linaccess::SqliteExecutionBudget budget(db_);
        if (!sql.prepare(insert)) throw VbaRuntimeError(3146,"Append preparation failed");
        for(const auto& row:values) {
            for(int i=0;i<row.size();++i)sql.bindValue(i,row[i]);
            if (!sql.exec()) {
                const auto message=sql.lastError().text().toCaseFolded();
                const auto typed=linaccess::jetSqlFunctionErrorNumber(message.toStdString());
                const int number=typed ? *typed : message.contains("unique constraint") || message.contains("primary key") ? 3022 : message.contains("not null") ? 3314 : message.contains("foreign key") ? 3201 : message.contains("interrupted") ? 3035 : 3146;
                throw VbaRuntimeError(number,"Record append failed");
            }
            if(!sql.next()) throw VbaRuntimeError(3146,"Appended row identity unavailable");
            const auto id=sql.value(0);
            if(id.isNull() || identities.contains(id) || sql.next() || sql.lastError().isValid()) throw VbaRuntimeError(3146,"Appended row identity is ambiguous");
            identities.append(id);sql.finish();
        }
    }
    if(layout_.nativeQueryFullWrites) checkPhysicalRecordSource();
    loadRecords(); displayed=true;
    if (!dataSourceAvailable_ || dataTruncated_) throw VbaRuntimeError(3035,"Complete appended record view unavailable");
    for(const auto& id:identities) if(!rowIds_.contains(id))throw VbaRuntimeError(3251,"Appended record excluded by current form filter");
    const int index=rowIds_.indexOf(identities.last())+1;
    if (!sql.exec("RELEASE "+savepoint)) throw VbaRuntimeError(3146,"Append commit failed");
    released=true;
    counterScope.complete(true);
    if (snapshot) { linaccess::refreshDaoSnapshot(snapshot,dataColumns_,dataTypes_,recordRows_,rowIds_); recordsetSnapshot_=snapshot; }
    { const QSignalBlocker blocked(recordSelector_); recordSelector_->setCurrentIndex(index); currentRecordIndex_=index; loadRecord(); }
    if (opened_ && initialCurrentDispatched_) (void)formEvent("OnCurrent","Form_Current");
}
