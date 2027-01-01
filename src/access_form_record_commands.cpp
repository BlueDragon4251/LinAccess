#include "access_form_preview.hpp"
#include "native_form_multi_delete_scope.hpp"
#include "dao_database.hpp"
#include "native_observed_record.hpp"
#include "vba_qt_value.hpp"
#include "native_access_warnings.hpp"
#include "sqlite_execution.hpp"
#include <QComboBox>
#include <QToolButton>
#include <QTableView>
#include <QHeaderView>
#include <QLabel>
#include <QListView>
#include <QMessageBox>
#include <QScopedValueRollback>
#include <QScopeGuard>
#include <QSignalBlocker>
#include <QSqlQuery>
#include <QSqlError>

namespace {
QString identifier(QString name) { return '"'+name.replace('"',"\"\"")+'"'; }
}

linaccess::NativeGoToRecordArguments linaccess::nativeGoToRecordArguments(const std::vector<VbaValue>& values) {
    if(values.size()>4) throw VbaRuntimeError(450,"GoToRecord accepts at most four arguments");
    const auto omitted=[&](std::size_t index) {
        return index>=values.size() || values[index].kind==VbaValue::Kind::Missing || values[index].kind==VbaValue::Kind::Empty;
    };
    const auto number=[&](std::size_t index,int fallback) {
        return omitted(index) ? fallback : static_cast<int>(coerceVbaModuleValue(values[index],"long").number);
    };
    NativeGoToRecordArguments result;
    result.type=number(0,-1);
    if(!omitted(1)) result.name=QString::fromStdString(coerceVbaModuleValue(values[1],"string").asText());
    result.action=number(2,1);
    result.offset=number(3,1);
    if(result.type==3) throw VbaRuntimeError(3251,"GoToRecord does not navigate report records");
    if(result.type< -1 || result.type>2 || (result.type==-1 && !result.name.isEmpty()))
        throw VbaRuntimeError(3251,"GoToRecord object type/name unsupported");
    if(result.action<0 || result.action>5) throw VbaRuntimeError(5,"Invalid GoToRecord action");
    if((result.action==0 || result.action==1 || result.action==4) && result.offset<1)
        throw VbaRuntimeError(2105,"Invalid record navigation offset");
    return result;
}

void AccessFormPreview::navigateFormRecord(int action,int offset) {
    using linaccess::VbaRuntimeError;
    if(layout_.kind!=linaccess::AccessDocumentKind::Form)
        throw VbaRuntimeError(438,"Report does not support record navigation");
    if(closed_ || closing_ || openCancelled_)
        throw VbaRuntimeError(2450,"GoToRecord form is not open");
    if(recordCommandRunning_) throw VbaRuntimeError(3251,"Navigation during record command unsupported");
    if(!dataSourceAvailable_) throw VbaRuntimeError(dataSourceErrorNumber_ ? dataSourceErrorNumber_ : 2046,"Record source unavailable");
    const bool additions=layout_.allowAdditions && directTable_;
    if(action==5 && !additions) throw VbaRuntimeError(2046,"New records are unavailable");
    const auto requiresRecordEnd=[&] {
        return action==3 || action==5 || ((action==0 || action==1) && currentRecordIndex_==0);
    };
    if(dataTruncated_ && requiresRecordEnd()) throw VbaRuntimeError(3035,"Incomplete record navigation");

    const QPointer<AccessFormPreview> selected=this;
    if(!saveRecord()) throw VbaRuntimeError(2501,"Record navigation save cancelled");
    if(!selected || closed_ || closing_ || openCancelled_ || !dataSourceAvailable_)
        throw VbaRuntimeError(2501,"GoToRecord target became unavailable during save");

    const qint64 count=recordSelector_->count()-1;
    const qint64 current=currentRecordIndex_ ? currentRecordIndex_ : count+1;
    qint64 target;
    switch(action) {
    case 0: target=current-offset; break;
    case 1: target=current+offset; break;
    case 2: target=1; break;
    case 3: target=count; break;
    case 4: target=offset; break;
    case 5: target=count+1; break;
    default: throw VbaRuntimeError(5,"Invalid record navigation action");
    }
    if(dataTruncated_ && (requiresRecordEnd() || target>count))
        throw VbaRuntimeError(3035,"Incomplete record navigation");
    const bool newRecord=target==count+1 && (action==1 || action==5);
    if(newRecord && !(layout_.allowAdditions && directTable_))
        throw VbaRuntimeError(2046,"New records are unavailable");
    if(!newRecord && (target<1 || target>count))
        throw VbaRuntimeError(2105,"Cannot go to specified record");
    const int index=newRecord ? 0 : static_cast<int>(target);
    selectRecord(index);
    if(!selected || closed_ || currentRecordIndex_!=index)
        throw VbaRuntimeError(2501,"Record navigation cancelled");
}

void AccessFormPreview::clearRecordSelection() {
    bool columnSelected=false,extendActive=false;
    if(auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly)) {
        columnSelected=grid->property("la_form_column_anchor").isValid();
        const auto extend=grid->property("la_form_extend_selection").toMap();
        extendActive=!extend.isEmpty();
        if(extendActive&&status_&&status_->text()=="EXT")status_->setText(extend.value("status").toString());
        grid->setProperty("la_form_extend_selection",QVariant{});
        grid->setProperty("la_form_column_anchor",QVariant{});
        grid->setProperty("la_form_column_tail",QVariant{});
        grid->setProperty("la_form_record_tail",QVariant{});
        grid->setProperty("la_form_record_all",QVariant{});
        grid->verticalHeader()->viewport()->setProperty("la_form_record_drag",QVariant{});
        grid->viewport()->setProperty("la_form_cell_selection_drag",QVariant{});
    }
    if (!recordSelected_) {if(columnSelected||extendActive)syncFormDatasheetSelection();return;}
    recordSelected_=false; recordSelector_->setStyleSheet({});updateRecordMarker();syncFormDatasheetSelection();
}
void AccessFormPreview::selectCurrentRecordForCommand() {
    using linaccess::VbaRuntimeError;
    if (recordCommandRunning_ || layout_.kind!=linaccess::AccessDocumentKind::Form || !dataSourceAvailable_ || currentRecordIndex_<1)
        throw VbaRuntimeError(2046,"Record selection unavailable");
    if (!saveRecord()) throw VbaRuntimeError(2501,"Record selection save cancelled");
    // Record selection is separate from the record-number navigator. Preserve
    // the existing keyboard path when it is visible; otherwise give focus
    // to the current-record selector or the form itself, not a hidden widget.
    auto* marker=findChild<QToolButton*>("access-current-record-marker",Qt::FindDirectChildrenOnly);
    auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    auto* continuous=findChild<QListView*>("access-form-continuous",Qt::FindDirectChildrenOnly);
    if(grid&&property("la_form_datasheet_active").toBool()&&grid->isVisible())grid->setFocus(Qt::OtherFocusReason);
    else if(continuous&&property("la_form_continuous_active").toBool()&&continuous->isVisible())continuous->setFocus(Qt::OtherFocusReason);
    else if(marker&&marker->isVisible()&&(marker->hasFocus()||recordSelector_->isHidden()))marker->setFocus(Qt::OtherFocusReason);
    else if(recordSelector_->isVisible())recordSelector_->setFocus(Qt::OtherFocusReason);
    else setFocus(Qt::OtherFocusReason);
    if(grid) {
        if(grid->property("la_form_extend_selection").isValid())clearRecordSelection();
        grid->setProperty("la_form_column_anchor",QVariant{});
        grid->setProperty("la_form_column_tail",QVariant{});
        grid->setProperty("la_form_record_tail",QVariant{});
        grid->setProperty("la_form_record_all",QVariant{});
        grid->verticalHeader()->viewport()->setProperty("la_form_record_drag",QVariant{});
    }
    recordSelected_=true;
    recordSelector_->setStyleSheet("QComboBox { background-color: palette(highlight); color: palette(highlighted-text); }");
    updateRecordMarker();syncFormDatasheetSelection();
}
void AccessFormPreview::deleteCurrentRecord() {
    using linaccess::VbaRuntimeError; using linaccess::VbaValue;
    if (recordCommandRunning_ || layout_.kind!=linaccess::AccessDocumentKind::Form || !layout_.allowDeletions || !layout_.allowEdits || !directTable_ || !dataSourceAvailable_ || currentRecordIndex_<1 || currentRecordIndex_>rowIds_.size())
        throw VbaRuntimeError(2046,"Record deletion unavailable");
    if(auto* grid=findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);grid&&
        (grid->property("la_form_record_tail").isValid()||grid->property("la_form_record_all").toBool())) {
        // Do not turn a selected range into a single-record deletion.
        // Access 2003's per-record event sequence is a separate path;
        // support only the proven ordinary direct-table event-free case.
        auto* model=grid->model();auto* selection=grid->selectionModel();
        const int anchor=currentRecordIndex_-1,tail=grid->property("la_form_record_tail").toInt();
        const bool all=grid->property("la_form_record_all").toBool();
        const int first=all?0:qMin(anchor,tail),last=all?int(recordRows_.size())-1:qMax(anchor,tail);
        if(!recordSelected_||!property("la_form_multi_delete_capable").toBool()||
            !property("la_form_datasheet_active").toBool()||!grid->isVisible()||
            dirty_||insertionStarted_||!pendingControls_.isEmpty()||!bufferedTextControls_.isEmpty()||!recordFieldEdits_.isEmpty()||
            dataTruncated_||layout_.nativeQueryUpdateOnly||layout_.nativeQueryFullWrites||linkedSubform_||layout_.dataEntry||
            filterOn_||orderByOn_||formRecordsetEditor_||!linaccess::nativeFormMultiDeleteEventFree(layout_)||
            layout_.recordSource.trimmed().compare(physicalFormTable_,Qt::CaseInsensitive)!=0||
            recordIdentity_.isEmpty()||!model||!selection||rowIds_.size()!=recordRows_.size()||
            first<0||last>=recordRows_.size()||last>=model->rowCount()||model->columnCount()<1||last-first+1<2)
            throw VbaRuntimeError(3251,"Multiple-record deletion source unavailable");
        if(last-first+1>1000||qint64(last-first+1)*model->columnCount()>1000000)
            throw VbaRuntimeError(3035,"Multiple-record deletion exceeds supported bounds");
        if(selection->selectedIndexes().size()!=qint64(last-first+1)*model->columnCount())
            throw VbaRuntimeError(3251,"Multiple-record selection is not complete");
        for(int row=first;row<=last;++row)for(int col=0;col<model->columnCount();++col)
            if(!selection->isSelected(model->index(row,col))||grid->isRowHidden(row))
                throw VbaRuntimeError(3251,"Multiple-record selection is not complete");
        QScopedValueRollback<bool> running(recordCommandRunning_,true);
        const auto oldId=rowIds_[anchor];const auto oldTable=physicalFormTable_,oldIdentity=recordIdentity_;
        const auto snapshot=recordsetSnapshot_;
        const auto fields=dataColumns_;QStringList physicalFields;
        for(const auto& field:fields)physicalFields.append(identifier(physicalFormField(field)));
        QVector<QVariant> ids;QVector<QVariantList> observedRows;
        for(int row=first;row<=last;++row) {
            const auto key=rowIds_.at(row);
            if(key.isNull()||ids.contains(key)||recordRows_.at(row).size()!=fields.size())
                throw VbaRuntimeError(3251,"Multiple-record identity unavailable");
            ids.append(key);observedRows.append(recordRows_.at(row));
        }
        checkPhysicalRecordSource();
        QSqlQuery sql(db_);
        if(!sql.exec("PRAGMA main.schema_version")||!sql.next()||sql.value(0).toLongLong()!=loadedPhysicalSchemaVersion_)
            throw VbaRuntimeError(3420,"Multiple-record source schema changed");
        sql.finish();
        // Access 2003 may warn about related records when a cascade is
        // configured. Do not reuse the simpler warning for unproved
        // cascading or SQL-trigger side effects in this bounded path.
        if(!sql.prepare("SELECT 1 FROM main.sqlite_schema WHERE type='trigger' AND tbl_name=? COLLATE NOCASE UNION ALL "
                        "SELECT 1 FROM temp.sqlite_schema WHERE type='trigger' AND tbl_name=? COLLATE NOCASE LIMIT 1"))
            throw VbaRuntimeError(3146,"Multiple-record trigger proof unavailable");
        sql.addBindValue(oldTable);sql.addBindValue(oldTable);
        if(!sql.exec())throw VbaRuntimeError(3146,"Multiple-record trigger proof unavailable");
        if(sql.next())throw VbaRuntimeError(3251,"Triggered multiple-record deletion is unsupported");
        sql.finish();
        if(!sql.prepare("SELECT 1 FROM main.sqlite_schema AS s, pragma_foreign_key_list(s.name,'main') AS f "
                        "WHERE s.type='table' AND f.[table]=? COLLATE NOCASE AND f.on_delete NOT IN ('NO ACTION','RESTRICT') LIMIT 1"))
            throw VbaRuntimeError(3146,"Multiple-record relationship proof unavailable");
        sql.addBindValue(oldTable);
        if(!sql.exec())throw VbaRuntimeError(3146,"Multiple-record relationship proof unavailable");
        if(sql.next())throw VbaRuntimeError(3251,"Cascading multiple-record deletion is unsupported");
        sql.finish();
        static unsigned long long batchSequence=0;
        const auto savepoint="linaccess_delete_group_"+QString::number(++batchSequence);
        if(!sql.exec("SAVEPOINT "+savepoint))throw VbaRuntimeError(3146,"Multiple-record deletion transaction unavailable");
        bool released=false,displayed=false;
        const auto restore=[&] {
            loadRecords();const int index=rowIds_.indexOf(oldId)+1;
            const QSignalBlocker blocked(recordSelector_);
            recordSelector_->setCurrentIndex(index);currentRecordIndex_=index;loadRecord();recordsetSnapshot_=snapshot;
        };
        const auto rollback=qScopeGuard([&]{
            if(released)return;
            QSqlQuery undo(db_);(void)undo.exec("ROLLBACK TO "+savepoint);(void)undo.exec("RELEASE "+savepoint);
            if(displayed)restore();
        });
        for(int row=0;row<ids.size();++row) {
            QVariantList values;
            const auto criteria=identifier(oldIdentity)+"=?"+linaccess::observedRecordPredicate(physicalFields,observedRows.at(row),values);
            if(!sql.prepare("DELETE FROM main."+identifier(oldTable)+" WHERE "+criteria))
                throw VbaRuntimeError(3146,"Multiple-record deletion preparation failed");
            sql.addBindValue(ids.at(row));for(const auto& value:values)sql.addBindValue(value);
            {
                linaccess::SqliteExecutionBudget budget(db_);
                if(!sql.exec()) {
                    const auto message=sql.lastError().text().toCaseFolded();
                    throw VbaRuntimeError(message.contains("foreign key")?3200:message.contains("interrupted")?3035:3146,"Multiple-record deletion failed");
                }
            }
            if(sql.numRowsAffected()!=1) {
                sql.finish();QSqlQuery current(db_);
                if(!current.prepare("SELECT 1 FROM main."+identifier(oldTable)+" WHERE "+identifier(oldIdentity)+"=?"))
                    throw VbaRuntimeError(3146,"Delete conflict check failed");
                current.addBindValue(ids.at(row));
                if(!current.exec())throw VbaRuntimeError(3146,"Delete conflict check failed");
                if(current.next())throw VbaRuntimeError(3197,"Record changed before deletion; Requery required");
                if(current.lastError().isValid())throw VbaRuntimeError(3146,"Delete conflict check failed");
                throw VbaRuntimeError(3021,"Record no longer available");
            }
            sql.finish();
        }
        displayed=true;loadRecords();
        if(!dataSourceAvailable_||physicalFormTable_!=oldTable||recordIdentity_!=oldIdentity)
            throw VbaRuntimeError(3420,"Multiple-record source could not reload");
        {
            const QSignalBlocker blocked(recordSelector_);
            const int index=qMin(first+1,int(recordRows_.size()));
            recordSelector_->setCurrentIndex(index);currentRecordIndex_=index;loadRecord();
        }
        // The existing single-record path likewise uses a native warning
        // after staging and a savepoint rollback for a declined deletion.
        if(linaccess::nativeWarningsEnabled()) {
            QMessageBox confirmation(QMessageBox::Question,"LinAccess",QString("%1 Datensätze löschen?").arg(ids.size()),QMessageBox::Yes|QMessageBox::No,this);
            confirmation.setObjectName("access-delete-confirm");confirmation.setTextFormat(Qt::PlainText);confirmation.setDefaultButton(QMessageBox::No);
            if(confirmation.exec()!=QMessageBox::Yes) {
                if(!sql.exec("ROLLBACK TO "+savepoint)||!sql.exec("RELEASE "+savepoint))
                    throw VbaRuntimeError(3146,"Multiple-record deletion rollback failed");
                released=true;restore();throw VbaRuntimeError(2501,"Record deletion cancelled");
            }
        }
        checkPhysicalRecordSource();
        if(!sql.exec("RELEASE "+savepoint))throw VbaRuntimeError(3146,"Multiple-record deletion commit failed");
        released=true;
        for(const auto& key:ids)dataEntryRows_.remove(key.toLongLong());
        if(snapshot&&!dataTruncated_){linaccess::refreshDaoSnapshot(snapshot,dataColumns_,dataTypes_,recordRows_,rowIds_);recordsetSnapshot_=snapshot;}
        return;
    }
    for(const auto* property:{"ondelete","beforedelconfirm","afterdelconfirm"}) {
        const auto binding=layout_.events.value(property).trimmed();
        if(!binding.isEmpty() && binding.compare("[Event Procedure]",Qt::CaseInsensitive)!=0)
            throw VbaRuntimeError(3251,"Delete macro/function binding unsupported");
    }
    if (!saveRecord()) throw VbaRuntimeError(2501,"Record deletion save cancelled");
    if(!dataSourceAvailable_ || !directTable_ || currentRecordIndex_<1 || currentRecordIndex_>rowIds_.size()) throw VbaRuntimeError(3420,"Deletion source no longer available");
    QScopedValueRollback<bool> running(recordCommandRunning_,true);
    const auto oldId=rowIds_[currentRecordIndex_-1]; const int oldIndex=currentRecordIndex_;
    const auto oldFields=dataColumns_;const auto oldValues=recordRows_.value(oldIndex-1);
    const auto oldTable=physicalFormTable_,oldIdentity=recordIdentity_;const auto oldProjection=queryWritePhysicalFields_;
    const auto oldQuery=queryWriteSql_;const auto oldPredicate=queryWritePredicate_;const auto oldGeneration=queryWriteSchemaVersion_;
    const auto snapshot=recordsetSnapshot_;
    const auto callback=[&](const QString& property,const QString& name,std::vector<VbaValue>& arguments) {
        if (layout_.events.value(property.toCaseFolded()).compare("[Event Procedure]",Qt::CaseInsensitive)!=0) return;
        const auto result=executeProcedure(name,arguments); eventResults_.insert(property.toCaseFolded(),result);
        if (result.status!=linaccess::VbaExecutionStatus::Completed)
            throw VbaRuntimeError(result.errorNumber ? result.errorNumber : 3251,"Record deletion event failed");
        if (dirty_) throw VbaRuntimeError(3251,"Editing a record during deletion unsupported");
    };
    std::vector<VbaValue> cancel{VbaValue::numeric(0)};
    callback("OnDelete","Form_Delete",cancel);
    if (cancel.front().kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"Invalid Null delete cancellation");
    if (cancel.front().truthy()) throw VbaRuntimeError(2501,"Delete event cancelled");
    if(currentRecordIndex_!=oldIndex || rowIds_.value(oldIndex-1)!=oldId || physicalFormTable_!=oldTable ||
       recordIdentity_!=oldIdentity || dataColumns_!=oldFields || queryWritePhysicalFields_!=oldProjection || queryWriteSql_!=oldQuery ||
       queryWritePredicate_!=oldPredicate || queryWriteSchemaVersion_!=oldGeneration)
        throw VbaRuntimeError(3420,"Deletion source changed during validation");
    checkPhysicalRecordSource();
    static unsigned long long sequence=0;
    const auto savepoint="linaccess_delete_"+QString::number(++sequence);
    QSqlQuery sql(db_);
    if (!sql.exec("SAVEPOINT "+savepoint)) throw VbaRuntimeError(3146,"Delete transaction unavailable");
    bool released=false, displayed=false;
    const auto restore=[&] {
        loadRecords();
        const auto index=rowIds_.indexOf(oldId)+1;
        const QSignalBlocker blocked(recordSelector_);
        recordSelector_->setCurrentIndex(index); currentRecordIndex_=index; loadRecord();
        recordsetSnapshot_=snapshot;
    };
    const auto rollback=qScopeGuard([&] {
        if (released) return;
        QSqlQuery undo(db_); (void)undo.exec("ROLLBACK TO "+savepoint); (void)undo.exec("RELEASE "+savepoint);
        if (displayed) restore();
    });
    const bool linkedDeletion=linkedSubform_ && linkedSubform_->deleteExisting && linkedValue_.has_value();
    const bool checkedDeletion=layout_.nativeQueryFullWrites || partialDatasheetQuery_ || linkedDeletion;
    if(layout_.nativeQueryUpdateOnly) {
        if(!checkedDeletion) throw VbaRuntimeError(2046,"Filtered query deletion unavailable");
        checkPhysicalRecordSource();checkQueryVisibleRow(oldId);
    }
    auto criteria=identifier(recordIdentity_)+"=?";
    if(linkedDeletion) {if(queryWritePredicate_.isEmpty())throw VbaRuntimeError(3420,"Linked deletion membership unavailable");criteria+=" AND ("+queryWritePredicate_+")";}
    QStringList fields;for(const auto& field:oldFields)fields.append(identifier(physicalFormField(field)));
    QVariantList observedValues;criteria+=linaccess::observedRecordPredicate(fields,oldValues,observedValues);
    if (!sql.prepare("DELETE FROM main."+identifier(physicalFormTable_)+" WHERE "+criteria))
        throw VbaRuntimeError(3146,"Delete preparation failed");
    sql.addBindValue(oldId);
    for(const auto& value:observedValues)sql.addBindValue(value);
    {
        linaccess::SqliteExecutionBudget budget(db_);
        if (!sql.exec()) {
            const auto message=sql.lastError().text().toCaseFolded();
            throw VbaRuntimeError(message.contains("foreign key") ? 3200 : message.contains("interrupted") ? 3035 : 3146,"Record deletion failed");
        }
    }
    if(sql.numRowsAffected()!=1) {
        sql.finish();QSqlQuery current(db_);
        if(!current.prepare("SELECT 1 FROM main."+identifier(physicalFormTable_)+" WHERE "+identifier(recordIdentity_)+"=?"))
            throw VbaRuntimeError(3146,"Delete conflict check failed");
        current.addBindValue(oldId);
        if(!current.exec())throw VbaRuntimeError(3146,"Delete conflict check failed");
        if(current.next())throw VbaRuntimeError(3197,"Record changed before deletion; Requery required");
        if(current.lastError().isValid())throw VbaRuntimeError(3146,"Delete conflict check failed");
        throw VbaRuntimeError(3021,"Record no longer available");
    }
    sql.finish();
    if(checkedDeletion) checkPhysicalRecordSource();
    loadRecords(); displayed=true;
    if(checkedDeletion && !dataSourceAvailable_) throw VbaRuntimeError(3420,"Query form deletion could not reload its original source");
    {
        const QSignalBlocker blocked(recordSelector_);
        const int index=qMin(oldIndex,static_cast<int>(recordRows_.size()));
        recordSelector_->setCurrentIndex(index); currentRecordIndex_=index; loadRecord();
    }
    if (opened_ && initialCurrentDispatched_) (void)formEvent("OnCurrent","Form_Current");
    std::vector<VbaValue> before{VbaValue::numeric(0),VbaValue::numeric(1)};
    callback("BeforeDelConfirm","Form_BeforeDelConfirm",before);
    if (before[0].kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"Invalid Null confirmation cancellation");
    int status=before[0].truthy() ? 1 : 0;
    if (!status) {
        if (before[1].kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"Invalid Null confirmation response");
        const auto response=linaccess::sqlFieldValue(before[1],"INTEGER").toLongLong();
        if (response!=0 && response!=1) throw VbaRuntimeError(5,"Invalid delete confirmation response");
        if (response==1 && linaccess::nativeWarningsEnabled()) {
            QMessageBox confirmation(QMessageBox::Question,"LinAccess","Diesen Datensatz löschen?",QMessageBox::Yes|QMessageBox::No,this);
            confirmation.setObjectName("access-delete-confirm"); confirmation.setTextFormat(Qt::PlainText);
            confirmation.setDefaultButton(QMessageBox::No);
            if (confirmation.exec()!=QMessageBox::Yes) status=2;
        }
    }
    if (status) {
        if (!sql.exec("ROLLBACK TO "+savepoint) || !sql.exec("RELEASE "+savepoint)) throw VbaRuntimeError(3146,"Delete rollback failed");
        released=true; restore();
    } else {
        if(checkedDeletion) checkPhysicalRecordSource();
        if (!sql.exec("RELEASE "+savepoint)) throw VbaRuntimeError(3146,"Delete commit failed");
        released=true;
        dataEntryRows_.remove(oldId.toLongLong());
        if (snapshot && !dataTruncated_) {
            linaccess::refreshDaoSnapshot(snapshot,dataColumns_,dataTypes_,recordRows_,rowIds_); recordsetSnapshot_=snapshot;
        }
    }
    std::vector<VbaValue> after{VbaValue::numeric(status)};
    callback("AfterDelConfirm","Form_AfterDelConfirm",after);
    if (status) throw VbaRuntimeError(2501,"Record deletion cancelled");
}
