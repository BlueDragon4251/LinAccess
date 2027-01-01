#include "native_schema_editor.hpp"
#include "access_format.hpp"
#include "access_date_entry.hpp"
#include "native_field_defaults.hpp"
#include "native_field_validation.hpp"
#include "dao_database.hpp"
#include "native_observed_record.hpp"
#include "access_table_model.hpp"
#include "native_joined_query.hpp"
#include "native_physical_table_filter.hpp"
#include <sqlite3.h>
#include "access_table_import.hpp"
#include "access_autonumber.hpp"
#include "vba_qt_value.hpp"
#include "native_find_value.hpp"
#include "native_text_replace.hpp"
#include "native_grid_mime.hpp"
#include "sqlite_execution.hpp"
#include "vba_currency.hpp"
#include <QSqlError>
#include <QElapsedTimer>
#include <QSqlRecord>
#include <QSqlIndex>
#include <limits>
#include <QSignalBlocker>
#include <QScopedValueRollback>
#include <QScopeGuard>
#include <QSqlQuery>
#include <QSqlDriver>
#include <algorithm>
namespace linaccess {
namespace {
bool floatingDisplay(const QString& type) { return type!="CURRENCY_REAL" && (type.contains("REAL",Qt::CaseInsensitive) || type.contains("FLOA",Qt::CaseInsensitive) || type.contains("DOUB",Qt::CaseInsensitive)); }
bool checkedDisplay(const QString& type) { return type=="DECIMAL_EXACT" || type=="CURRENCY_TICKS" || type=="CURRENCY_REAL" || type=="INTEGER1" || type=="INTEGER2" || type=="INTEGER4" || floatingDisplay(type); }
QVariant checkedInput(const QString& type,const QVariant& input) {
    const bool emptyNumeric=input.metaType().id()==QMetaType::QString && input.toString().isEmpty()
        && (type=="CURRENCY_REAL" || type=="CURRENCY_TICKS" || type.contains("INT",Qt::CaseInsensitive) || floatingDisplay(type) || type.contains("DATE",Qt::CaseInsensitive));
    const auto scalar=emptyNumeric ? VbaValue{} : qtFieldValue(input,(type.contains("BOOL",Qt::CaseInsensitive) || type.contains("DATE",Qt::CaseInsensitive))?type:QString{});
    return sqlFieldValue(scalar,type);
}
QMap<QString,QVariant> pendingScalarDefaults(QSqlDatabase db,const QString& table,const QMap<QString,QString>& types) {
    auto result=nativeTableCalculatedAndDateDefaults(db,table);
    if(types.values().contains("DECIMAL_EXACT")) {
        const auto defaults=nativeTableLiteralDefaults(db,table);
        for(auto it=defaults.cbegin();it!=defaults.cend();++it) if(types.value(it.key())=="DECIMAL_EXACT") result.insert(it.key(),it.value());
    }
    return result;
}
QString editMessage(int number) {
    if(number==6) return QStringLiteral("Zahlenwert außerhalb des zulässigen Bereichs.");
    if(number==13) return QStringLiteral("Der Wert passt nicht zum Spaltentyp.");
    if(number==2501) return QStringLiteral("Zuerst die Zelleingabe abschließen und Änderungen speichern oder verwerfen.");
    if(number==2448) return QStringLiteral("Dieses Feld ist schreibgeschützt.");
    if(number==3317) return QStringLiteral("Der Wert verletzt die Gültigkeitsregel des Feldes.");
    if(number==3197) return QStringLiteral("Datensatz wurde inzwischen geändert, gelöscht oder ist nicht eindeutig. Änderungen bleiben ungespeichert.");
    if(number==3251) return QStringLiteral("Dieser Wert wird für den Spaltentyp noch nicht unterstützt.");
    return QStringLiteral("Der Wert kann nicht übernommen werden.");
}
}
AccessTableModel::AccessTableModel(QObject* parent,QSqlDatabase database):QSqlTableModel(parent,database) {
    connect(this,&QAbstractItemModel::dataChanged,this,[this](const QModelIndex& first,const QModelIndex& last) {
        if(!blockMutation_) clearBlockHistory();
        if(editStrategy()==OnManualSubmit) for(int row=first.row();row<=last.row();++row) dirtyRows_.insert(row);
    });
    connect(this,&QAbstractItemModel::rowsInserted,this,[this] {if(!blockMutation_) clearBlockHistory();});
    connect(this,&QAbstractItemModel::rowsRemoved,this,[this] {if(!blockMutation_) clearBlockHistory();});
}
bool AccessTableModel::rejectEdit(int number,const QString& message) {
    setLastError(QSqlError("LinAccess",message,QSqlError::StatementError,QString::number(number)));
    emit editRejected(number,message); return false;
}
bool AccessTableModel::reject(int number) { return rejectEdit(number,editMessage(number)); }
bool AccessTableModel::refreshTypes() {
    types_.clear();decimalTypes_.clear();captions_.clear();descriptions_.clear();formats_.clear();decimalPlaces_.clear();lookupDefinitions_.clear();lookups_.clear();unavailableLookups_.clear();
    generated_.clear();nativeOwnedFields_.clear();attachmentCounts_.clear();metadataError_=0;snapshotReadOnly_=false;
    try {
        if(const auto archive=aceAttachmentTableArchive(database(),tableName())) {
            snapshotReadOnly_=true;
            const auto evidence=loadAceAttachmentArchive(database(),*archive);
            for(const auto& group:evidence.columns) {
                auto& counts=attachmentCounts_[group.name.toCaseFolded()];
                for(const auto& parent:group.parents) counts.insert(parent.key,0);
                for(const auto& entry:group.attachments) ++counts[entry.parentKey];
            }
        }
        types_=sqliteColumnTypes(database(),tableName());
        if(types_.values().contains("DECIMAL_EXACT")) decimalTypes_=nativeTableDecimalTypes(database(),tableName());
        generated_=generatedAccessColumns(database(),tableName());
        const auto properties=nativeTableFieldDisplayProperties(database(),tableName());
        for(auto it=properties.cbegin();it!=properties.cend();++it) {
            if(it.value().caption) captions_.insert(it.key(),*it.value().caption);
            if(it.value().description) descriptions_.insert(it.key(),*it.value().description);
            if(it.value().format) formats_.insert(it.key(),*it.value().format);
            if(it.value().nativeOwned) nativeOwnedFields_.insert(it.key());
            if(it.value().decimalPlaces && checkedDisplay(types_.value(it.key()))) decimalPlaces_.insert(it.key(),*it.value().decimalPlaces);
            if(it.value().sourcePresentation && it.value().sourcePresentation->value("displaycontrol")==111 &&
               it.value().sourcePresentation->value("limittolist").isBool()) {
                try {
                    const auto lookup=nativeTableLookup(database(),*it.value().sourcePresentation,types_.value(it.key()));
                    if(lookup) {lookupDefinitions_.insert(it.key(),*it.value().sourcePresentation);lookups_.insert(it.key(),*lookup);}
                    else unavailableLookups_.insert(it.key());
                } catch(const std::exception&) {unavailableLookups_.insert(it.key());}
            }
        }
        return true;
    }
    catch(const VbaRuntimeError& error) { metadataError_=error.number; return reject(error.number); }
    catch(const std::exception&) {metadataError_=3251;snapshotReadOnly_=true;return reject(3251);}
}
QVariant AccessTableModel::checkedColumnInput(int column,const QVariant& rawInput) const {
    const auto type=columnType(column);QVariant input=rawInput;
    // Keep the invariant dot input and typed clipboard transport. A plain
    // decimal using the active locale is an additional canonical input,
    // not a grouping/currency-symbol guess. Exact types stay exact; binary
    // floating types use their existing checked native conversion.
    if((type=="CURRENCY_TICKS"||type=="CURRENCY_REAL"||type=="DECIMAL_EXACT"||floatingDisplay(type))&&input.metaType().id()==QMetaType::QString)
        if(const auto canonical=accessLocalizedExplicitNumber(input.toString().toUtf8().toStdString()))input=QString::fromStdString(*canonical);
    if(type=="CURRENCY_TICKS") {
        if(input.metaType()==QMetaType::fromType<NativeGridCurrency>()) return sqlFieldValue(VbaValue::currency(input.value<NativeGridCurrency>().units),type);
        if(replayingHistory_ && (input.metaType().id()==QMetaType::LongLong || input.metaType().id()==QMetaType::Int)) return sqlFieldValue(qtFieldValue(input,type),type);
        return checkedInput(type,input);
    }
    if(type.contains("DATE",Qt::CaseInsensitive) && input.metaType().id()==QMetaType::QString) {
        if(const auto date=numericShortDateEntry(input.toString(),QLocale()))return checkedInput(type,*date);
        if(const auto dateTime=numericRegionalDateTimeEntry(input.toString(),QLocale()))return checkedInput(type,*dateTime);
    }
    if(type!="DECIMAL_EXACT") return checkedInput(type,input);
    const auto shape=decimalTypes_.constFind(record().fieldName(column).toCaseFolded());if(shape==decimalTypes_.cend()) throw VbaRuntimeError(3251,"Decimal column write context is not proven");
    VbaValue value;
    if(input.isNull() || (input.metaType().id()==QMetaType::QString && input.toString().isEmpty())) value=VbaValue{};
    else if(input.metaType()==QMetaType::fromType<NativeGridCurrency>()) value=VbaValue::currency(input.value<NativeGridCurrency>().units);
    else if(input.metaType().id()==QMetaType::QString) value=VbaValue::string(input.toString().toStdString());
    else if(input.metaType().id()==QMetaType::Bool) value=VbaValue::logical(input.toBool());
    else if(input.metaType().id()==QMetaType::Double || input.metaType().id()==QMetaType::Float) value=VbaValue::numeric(input.toDouble());
    else if(input.metaType().id()==QMetaType::LongLong || input.metaType().id()==QMetaType::ULongLong || input.metaType().id()==QMetaType::Int || input.metaType().id()==QMetaType::UInt) value=VbaValue::string(input.toString().toStdString());
    else if(replayingHistory_ && input.metaType().id()==QMetaType::QByteArray) value=qtFieldValue(input,"DECIMAL_EXACT");
    else throw VbaRuntimeError(13,"Decimal input requires a supported numeric/text value");
    return sqlDecimalFieldValue(value,shape->first,shape->second);
}
void AccessTableModel::clearJoinedWriteSource() {
    joinedSource_.clear();joinedPredicate_.clear();joinedOverlaySource_.clear();joinedOverlayPredicate_.clear();joinedProjection_.clear();joinedOrdering_.clear();joinedColumns_.clear();joinedSchemaVersion_=0;
}
bool AccessTableModel::setJoinedWriteSource(const QString& source) {
    if(saving_||changing_||isDirty()||hasJoinedWriteSource()||source.isEmpty())return reject(3251);
    try {
        QString predicate;QVector<QPair<int,Qt::SortOrder>> order;QVector<AccessQueryColumn> projection;
        const auto target=editableAccessJoinedQueryTable(database(),source,&predicate,&order,&projection);
        if(target!=tableName()||predicate.isEmpty()||projection.isEmpty())return reject(3251);
        QSqlQuery version(database());if(!version.exec("PRAGMA main.schema_version")||!version.next())return reject(3420);
        const auto revision=version.value(0).toLongLong();version.finish();QSet<int> columns;QVector<QPair<int,QString>> fields;
        for(const auto& item:projection){if(item.column<0||item.column>=record().count()||columns.contains(item.column))return reject(3251);columns.insert(item.column);fields.append({item.column,item.alias});}
        joinedSource_=source;joinedPredicate_=predicate;joinedProjection_=fields;joinedOrdering_=order;joinedColumns_=columns;joinedSchemaVersion_=revision;
        if(!joinedWriteSourceValid()){clearJoinedWriteSource();return reject(3420);}
        QSqlTableModel::setFilter(joinedPredicate_);return true;
    } catch(const VbaRuntimeError& error){clearJoinedWriteSource();return reject(error.number);}
    catch(const std::exception&){clearJoinedWriteSource();return reject(3251);}
}
bool AccessTableModel::joinedWriteSourceValid() const {
    if(!hasJoinedWriteSource())return false;
    try {
        QSqlQuery version(database());if(!version.exec("PRAGMA main.schema_version")||!version.next()||version.value(0).toLongLong()!=joinedSchemaVersion_)return false;version.finish();
        QString predicate;QVector<QPair<int,Qt::SortOrder>> order;QVector<AccessQueryColumn> projection;
        if(editableAccessJoinedQueryTable(database(),joinedSource_,&predicate,&order,&projection)!=tableName()||predicate!=joinedPredicate_||order!=joinedOrdering_)return false;
        QVector<QPair<int,QString>> fields;for(const auto& item:projection)fields.append({item.column,item.alias});
        return fields==joinedProjection_&&checkedJoinedOverlay(joinedOverlaySource_)==joinedOverlayPredicate_;
    }catch(const std::exception&){return false;}
}
bool AccessTableModel::joinedFieldWritable(int column) const {
    if(!hasJoinedWriteSource())return true;
    if(!joinedColumns_.contains(column))return false;
    const auto name=record().fieldName(column);const auto key=primaryKey();
    for(int i=0;i<key.count();++i)if(key.fieldName(i).compare(name,Qt::CaseInsensitive)==0)return false;
    return !name.isEmpty();
}
bool AccessTableModel::supportsJoinedOverlay() const {
    if(!hasJoinedWriteSource()||joinedProjection_.isEmpty()||joinedProjection_.size()!=record().count())return false;
    for(int i=0;i<joinedProjection_.size();++i)if(joinedProjection_[i].first!=i||!joinedProjection_[i].second.isEmpty())return false;
    return true;
}
QString AccessTableModel::checkedJoinedOverlay(const QString& criteria) const {
    if(criteria.trimmed().isEmpty())return {};
    if(!supportsJoinedOverlay())throw VbaRuntimeError(3251,"Joined filter requires the full unaliased physical projection");
    QStringList fields;QMap<QString,QString> types;const auto physical=record();
    for(int i=0;i<physical.count();++i){const auto name=physical.fieldName(i);fields.append(name);types.insert(name.toCaseFolded(),fieldSqlType(i));}
    const auto compiled=accessPhysicalTableWhereClause(database(),tableName(),fields,types,criteria);
    // Reject unknown double-quoted columns rather than letting SQLite's
    // legacy string-literal fallback silently remove all visible rows.
    const auto handle=database().driver()->handle();
    if(!handle.isValid()||QByteArray(handle.typeName())!="sqlite3*")throw VbaRuntimeError(3251,"Joined filter connection unavailable");
    auto* connection=*static_cast<sqlite3* const*>(handle.constData());int prior=0;
    if(!connection||sqlite3_db_config(connection,SQLITE_DBCONFIG_DQS_DML,-1,&prior)!=SQLITE_OK||sqlite3_db_config(connection,SQLITE_DBCONFIG_DQS_DML,0,nullptr)!=SQLITE_OK)
        throw VbaRuntimeError(3251,"Strict joined filter preparation unavailable");
    const auto restore=qScopeGuard([&]{sqlite3_db_config(connection,SQLITE_DBCONFIG_DQS_DML,prior,nullptr);});
    const auto quote=[](QString name){return '"'+name.replace('"',"\"\"")+'"';};
    QSqlQuery check(database());
    if(!check.prepare("SELECT 1 FROM main."+quote(tableName())+" WHERE ("+compiled+")"))throw VbaRuntimeError(3075,"Joined filter does not resolve against the physical table");
    return compiled;
}
QString AccessTableModel::joinedEffectiveFilter() const {
    return joinedOverlayPredicate_.isEmpty()?joinedPredicate_:"("+joinedPredicate_+") AND ("+joinedOverlayPredicate_+")";
}
bool AccessTableModel::setJoinedOverlay(const QString& criteria) {
    if(saving_||changing_||isDirty())return reject(2501);
    if(!supportsJoinedOverlay()||!joinedWriteSourceValid())return reject(3420);
    try {
        const auto checked=checkedJoinedOverlay(criteria);
        joinedOverlaySource_=criteria.trimmed();joinedOverlayPredicate_=checked;
        setLastError({});QSqlTableModel::setFilter(joinedEffectiveFilter());return true;
    } catch(const VbaRuntimeError& error){return reject(error.number);}
    catch(const std::exception&){return reject(3251);}
}
void AccessTableModel::setFilter(const QString& filter) {
    if(hasJoinedWriteSource()&&filter!=joinedEffectiveFilter()){(void)rejectEdit(3251,"Verknüpfte Datenblattfilter benötigen eine geprüfte Originalbedingung.");return;}
    QSqlTableModel::setFilter(filter);
}
void AccessTableModel::setTable(const QString& table) {
    if(saving_ || changing_) { (void)reject(2501); return; }
    clearJoinedWriteSource();queryAliases_.clear();sourceSort_.clear();advancedSort_.clear();clearBlockHistory();dirtyRows_.clear(); deletedRows_.clear(); submittedKeys_.clear(); insertedKey_.clear(); refreshedObservations_.clear(); QSqlTableModel::setTable(table); (void)refreshTypes();
}
bool AccessTableModel::select() {
    if(saving_ || changing_) return reject(2501);
    if(hasJoinedWriteSource()&&(!joinedWriteSourceValid()||filter()!=joinedEffectiveFilter()))return reject(3420);
    clearBlockHistory();const bool result=refreshTypes() && QSqlTableModel::select();
    if(result) { dirtyRows_.clear(); deletedRows_.clear(); refreshedObservations_.clear(); }
    return result;
}
void AccessTableModel::clear() {
    if(saving_ || changing_) { (void)reject(2501); return; }
    clearJoinedWriteSource();queryAliases_.clear();sourceSort_.clear();advancedSort_.clear();clearBlockHistory();refreshedObservations_.clear();QSqlTableModel::clear();decimalTypes_.clear();captions_.clear();descriptions_.clear();lookupDefinitions_.clear();lookups_.clear();unavailableLookups_.clear(); dirtyRows_.clear(); deletedRows_.clear(); submittedKeys_.clear(); insertedKey_.clear();
}
QVector<QPersistentModelIndex> AccessTableModel::rowAnchors(const QSet<int>& rows) const {
    QVector<QPersistentModelIndex> result; result.reserve(rows.size());
    for(int row:rows) if(row>=0 && row<rowCount()) result.push_back(index(row,0));
    return result;
}
QSet<int> AccessTableModel::anchoredRows(const QVector<QPersistentModelIndex>& anchors) const {
    QSet<int> result; for(const auto& anchor:anchors) if(anchor.isValid()) result.insert(anchor.row()); return result;
}
void AccessTableModel::revertRow(int row) {
    if(!blockMutation_) clearBlockHistory();
    if(saving_) { (void)reject(2501); return; }
    const QScopedValueRollback<bool> changing(changing_,true);
    auto dirty=dirtyRows_,deleted=deletedRows_; dirty.remove(row); deleted.remove(row);
    const auto dirtyAnchors=rowAnchors(dirty),deleteAnchors=rowAnchors(deleted);
    QSqlTableModel::revertRow(row);
    dirtyRows_=anchoredRows(dirtyAnchors); deletedRows_=anchoredRows(deleteAnchors);
}
bool AccessTableModel::hasPendingRecord(int row) const {
    if(editStrategy()!=OnManualSubmit || row<0 || row>=rowCount()) return false;
    if(deletedRows_.contains(row) || !indexInQuery(index(row,0)).isValid()) return true;
    for(int column=0;column<columnCount();++column) if(isDirty(index(row,column))) return true;
    return false;
}
bool AccessTableModel::undoPendingRecord(int row) {
    if(saving_ || changing_) return reject(2501);
    if(!hasPendingRecord(row)) return rejectEdit(2046,"Keine ungespeicherten Änderungen im aktuellen Datensatz.");
    revertRow(row);
    setLastError({});
    return true;
}
bool AccessTableModel::insertRows(int row,int count,const QModelIndex& parent) {
    if(saving_ || changing_) return reject(2501);
    if(isReadOnly()) return reject(2448);
    if(hasJoinedWriteSource())return reject(3251);
    const QScopedValueRollback<bool> changing(changing_,true);
    QMap<QString,QVariant> dateDefaults;if(count>0 && editStrategy()==OnManualSubmit) {try {dateDefaults=pendingScalarDefaults(database(),tableName(),types_);}catch(const VbaRuntimeError& error) {return reject(error.number);}}
    const auto dirtyAnchors=rowAnchors(dirtyRows_),deleteAnchors=rowAnchors(deletedRows_);
    const bool accepted=QSqlTableModel::insertRows(row,count,parent);
    if(accepted && !dateDefaults.isEmpty()) for(int inserted=row;inserted<row+count;++inserted) for(auto it=dateDefaults.cbegin();it!=dateDefaults.cend();++it) {const int column=fieldIndex(it.key());if(column>=0) setRawModelData(index(inserted,column),it.value(),Qt::EditRole);}
    dirtyRows_=anchoredRows(dirtyAnchors); deletedRows_=anchoredRows(deleteAnchors);
    if(accepted && editStrategy()==OnManualSubmit) for(int i=0;i<count;++i) dirtyRows_.insert(row+i);
    return accepted;
}
bool AccessTableModel::removeRows(int row,int count,const QModelIndex& parent) {
    if(saving_ || changing_) return reject(2501);
    if(isReadOnly()) return reject(2448);
    if(hasJoinedWriteSource())return reject(3251);
    const QScopedValueRollback<bool> changing(changing_,true);
    const auto dirtyAnchors=rowAnchors(dirtyRows_),deleteAnchors=rowAnchors(deletedRows_);
    QVector<QPersistentModelIndex> removed;
    if(!parent.isValid() && row>=0 && count>0 && static_cast<qint64>(row)+count<=rowCount())
        for(int i=0;i<count;++i) if(indexInQuery(index(row+i,0)).isValid()) removed.push_back(index(row+i,0));
    const bool accepted=QSqlTableModel::removeRows(row,count,parent);
    dirtyRows_=anchoredRows(dirtyAnchors); deletedRows_=anchoredRows(deleteAnchors);
    if(accepted && editStrategy()==OnManualSubmit) for(const auto& anchor:removed) if(anchor.isValid()) {
        dirtyRows_.insert(anchor.row()); deletedRows_.insert(anchor.row());
    }
    return accepted;
}
bool AccessTableModel::stageRecordDeletions(const QVector<int>& rows) {
    if(saving_ || changing_) return reject(2501);
    if(isReadOnly()) return reject(2448);
    if(hasJoinedWriteSource())return reject(3251);
    if(editStrategy()!=OnManualSubmit || primaryKey().isEmpty() || rows.isEmpty() || rows.size()>1000000) return reject(3251);
    if(!canPasteOverUpdates()) return reject(3251);
    auto ordered=rows;std::sort(ordered.begin(),ordered.end(),std::greater<int>());
    for(int i=0;i<ordered.size();++i) {
        const int row=ordered[i];
        if(row<0 || row>=rowCount() || (i && ordered[i-1]==row) || deletedRows_.contains(row)) return reject(3251);
        if(!isStoredRecord(row)) continue;
        const auto values=record(row);const auto key=primaryKey();
        for(int field=0;field<key.count();++field) if(values.value(key.fieldName(field)).isNull()) return reject(3251);
    }
    BlockHistory history;history.originalRows=rowCount();history.applied=true;history.deletions=ordered;
    QVector<BlockHistory> nextHistory;
    QVector<int> staged;
    try {
        history.before=captureUpdates();
        for(const int row:ordered) if(!isStoredRecord(row)) ++history.removedInserts;
        if(!replayingHistory_) nextHistory=prepareBlockHistory(history);
        staged.reserve(ordered.size());
    }
    catch(const VbaRuntimeError& error) {return rejectEdit(error.number,QString::fromUtf8(error.what()));}
    catch(const std::bad_alloc&) {return reject(7);}
    const QScopedValueRollback<bool> mutation(blockMutation_,true);
    for(const int row:ordered) {
        if(!removeRows(row,1)) {
            const auto problem=lastError();
            if(history.before.isEmpty()) {for(const int undone:staged) revertRow(undone);}
            else if(!restoreUpdates(history.before,history.originalRows)) {clearBlockHistory();return reject(3251);}
            setLastError(problem);return false;
        }
        staged.push_back(row);
    }
    if(!replayingHistory_) {undoHistory_.swap(nextHistory);redoHistory_.clear();}
    setLastError({});return true;
}
bool AccessTableModel::setReadOnly(bool value) {
    if(saving_ || changing_) return reject(2501);
    if(snapshotReadOnly_ && !value) return reject(2448);
    if(readOnly_==value) return true;
    if(isDirty()) return reject(2501);
    readOnly_=value;
    if(rowCount()>0 && columnCount()>0) emit dataChanged(index(0,0),index(rowCount()-1,columnCount()-1));
    return true;
}
bool AccessTableModel::canSubmitCurrentRecordAlone(int row,bool allowInsert) const {
    if(row<0 || row>=rowCount() || primaryKey().isEmpty() || deletedRows_.contains(row)) return false;
    if(!indexInQuery(index(row,0)).isValid()) {
        if(!allowInsert) return false;
        const auto values=record(row);bool supplied=false;
        for(int column=0;column<columnCount();++column)
            if(values.isGenerated(column) && !generated_.contains(values.fieldName(column).toCaseFolded()) && !QSqlTableModel::data(index(row,column),Qt::EditRole).isNull()) supplied=true;
        if(!supplied) return false;
    }
    bool currentDirty=false;
    for(int column=0;column<columnCount();++column) currentDirty|=isDirty(index(row,column));
    if(!currentDirty) return false;
    auto candidates=dirtyRows_; candidates.unite(deletedRows_);
    for(int candidate:candidates) if(candidate!=row && candidate>=0 && candidate<rowCount())
        for(int column=0;column<columnCount();++column) if(isDirty(index(candidate,column))) return false;
    return true;
}
bool AccessTableModel::submitExistingRecord(int row) {
    if(saving_ || changing_) return reject(2501);
    if(isReadOnly()) return reject(2448);
    if(metadataError_) return reject(metadataError_);
    if(editStrategy()!=OnManualSubmit || row<0 || row>=rowCount() || deletedRows_.contains(row)
        || !indexInQuery(index(row,0)).isValid() || primaryKey().isEmpty()) return reject(3251);
    if(!hasPendingRecord(row)) {setLastError({});return true;}
    const auto primary=primaryKey();
    QStringList keyFields;QVariantList keyValues,keyBindings;
    const auto quote=[](QString name){return '"'+name.replace('"',"\"\"")+'"';};
    QVariantList observation;
    try{observation=observedRowValues(row);}catch(const VbaRuntimeError& error){return reject(error.number);}
    for(int field=0;field<primary.count();++field) {
        const int column=fieldIndex(primary.fieldName(field));
        if(column<0 || column>=observation.size() || observation[column].isNull() || isDirty(index(row,column))) return reject(3251);
        keyFields.append(quote(primary.fieldName(field)));keyValues.append(observation[column]);
    }
    QString keyWhere;try{keyWhere="1"+observedRecordPredicate(keyFields,keyValues,keyBindings);}catch(const VbaRuntimeError& error){return reject(error.number);}
    auto values=record(row);
    for(int column=0;column<values.count();++column) {
        const bool generated=values.isGenerated(column);
        values.setValue(column,QSqlTableModel::data(index(row,column),Qt::EditRole));values.setGenerated(column,generated);
    }
    int counterError=0;
    {
        const QScopedValueRollback<bool> saving(saving_,true);
        auto db=database();AccessCounterSqlScope counters(db);
        if(!db.transaction()) {setLastError(db.lastError());return false;}
        if(!updateRowInTable(row,values)) {const auto problem=lastError();db.rollback();setLastError(problem);return false;}
        // Refresh after commit must still address this original key. Reject
        // disappeared/trigger-rekeyed records before retiring any cached edit.
        QSqlQuery check(db);
        check.prepare("SELECT 1 FROM main."+quote(tableName())+" WHERE "+keyWhere);
        for(const auto& value:keyBindings)check.addBindValue(value);
        if(!check.exec()) {const auto problem=check.lastError();db.rollback();setLastError(problem);return false;}
        if(!check.next()) {check.finish();db.rollback();return reject(3251);}check.finish();
        if(!db.commit()) {const auto problem=db.lastError();db.rollback();setLastError(problem);return false;}
        try {counters.complete(true);} catch(const VbaRuntimeError& error) {counterError=error.number;}
    }
    clearBlockHistory();submittedKeys_.clear();
    // Qt selectRow replaces only this cache record. No reselect/reordering or
    // restoration of unrelated update/insert/delete drafts is necessary.
    bool refreshed;
    {
        const QScopedValueRollback<bool> rawKeys(rawIdentityLookup_,true);
        refreshed=QSqlTableModel::selectRow(row);
    }
    if(refreshed) for(int field=0;field<primary.count();++field) {
        const auto actual=QSqlTableModel::data(index(row,fieldIndex(primary.fieldName(field))),Qt::EditRole);
        if(actual.isNull() || actual.metaType()!=keyValues[field].metaType() || actual!=keyValues[field]) {refreshed=false;break;}
    }
    if(refreshed) rememberRefreshedRow(row);
    else QSqlTableModel::revertRow(row); // Never retry a committed write.
    dirtyRows_.remove(row);deletedRows_.remove(row);
    if(!refreshed || counterError) {
        const auto problem=lastError();
        setLastError(QSqlError("LinAccess",QStringLiteral("Datensatz gespeichert; die Ansicht konnte nicht vollständig aktualisiert werden. ")+problem.text(),QSqlError::StatementError,counterError ? QString::number(counterError) : QStringLiteral("3146")));
        return false;
    }
    setLastError({});return true;
}
bool AccessTableModel::submitTransactionally() {
    submittedKeys_.clear();
    if(saving_ || changing_) return reject(2501);
    if(isReadOnly()) return reject(2448);
    if(editStrategy()!=OnManualSubmit) return reject(3251);
    // A clean save can retry a failed metadata refresh after a committed write.
    if(!isDirty()) return select();
    if(metadataError_) return reject(metadataError_);
    struct Pending { int row; enum Kind { Update,Insert,Delete } kind; QSqlRecord values; };
    QVector<Pending> pending;
    auto candidates=dirtyRows_; candidates.unite(deletedRows_);
    auto rows=candidates.values(); std::sort(rows.begin(),rows.end());
    for(int row:rows) {
        if(row<0 || row>=rowCount()) continue;
        bool dirty=false; for(int col=0;col<columnCount();++col) dirty|=isDirty(index(row,col));
        if(!dirty) continue;
        const auto kind=deletedRows_.contains(row) ? Pending::Delete : !indexInQuery(index(row,0)).isValid() ? Pending::Insert : Pending::Update;
        auto values=record(row);
        for(int col=0;col<values.count();++col) {
            const bool generated=values.isGenerated(col);
            values.setValue(col,QSqlTableModel::data(index(row,col),Qt::EditRole)); values.setGenerated(col,generated);
        }
        pending.push_back({row,kind,std::move(values)});
    }
    if(pending.isEmpty()) return reject(3251);
    QMap<int,QMap<QString,QVariant>> committedKeys;
    {
        const QScopedValueRollback<bool> saving(saving_,true);
        auto db=database();
        AccessCounterSqlScope counterScope(db);
        if(!db.transaction()) { setLastError(db.lastError()); return false; }
        for(const auto& item:pending) {
            const bool accepted=item.kind==Pending::Insert ? insertRowIntoTable(item.values)
                : item.kind==Pending::Delete ? deleteRowFromTable(item.row) : updateRowInTable(item.row,item.values);
            if(!accepted) { const auto problem=lastError(); db.rollback(); setLastError(problem); return false; }
            if(item.kind==Pending::Insert && !insertedKey_.isEmpty()) committedKeys.insert(item.row,insertedKey_);
        }
        if(!db.commit()) { const auto problem=db.lastError(); db.rollback(); setLastError(problem); return false; }
        try {counterScope.complete(true);} catch(const VbaRuntimeError& error) {return reject(error.number);}
    }
    submittedKeys_=std::move(committedKeys);
    // No Qt cache entry is marked submitted before the database commit succeeds.
    // Once committed, retire the drafts even if metadata/query refresh fails:
    // otherwise retrying Save can execute an already committed INSERT again.
    QSqlTableModel::revertAll(); dirtyRows_.clear(); deletedRows_.clear();
    if(select()) return true;
    const auto problem=lastError();
    setLastError(QSqlError("LinAccess",QStringLiteral("Änderungen gespeichert; die Ansicht konnte nicht aktualisiert werden. ")+problem.text(),problem.type(),problem.nativeErrorCode()));
    return false;
}
bool AccessTableModel::replaceAllWholeText(int column,const QString& search,const QString& replacement,Qt::CaseSensitivity sensitivity,int* count) {
    return replaceAllLiteralText(column,search,replacement,1,sensitivity,count);
}
bool AccessTableModel::replaceAllLiteralText(int column,const QString& search,const QString& replacement,int mode,Qt::CaseSensitivity sensitivity,int* count) {
    return replaceAllLiteralTextColumns({column},search,replacement,mode,sensitivity,count);
}
bool AccessTableModel::replaceAllLiteralTextColumns(const QVector<int>& columns,const QString& search,const QString& replacement,int mode,Qt::CaseSensitivity sensitivity,int* count) {
    if(count) *count=0;
    if(saving_ || changing_ || isDirty()) return reject(2501);
    if(isReadOnly()) return reject(2448);
    if(editStrategy()!=OnManualSubmit || columns.isEmpty() || columns.size()>columnCount()) return reject(3251);
    if(metadataError_) return reject(metadataError_);
    if(search.isEmpty() || mode<0 || mode>2) return reject(5);
    if(search.size()>1000000 || replacement.size()>1000000) return reject(3251);
    const auto primary=primaryKey();
    if(primary.isEmpty()) return rejectEdit(3251,"Alle ersetzen erfordert eine Tabelle mit Primärschlüssel.");
    QSet<int> unique;int firstColumn=columnCount(),lastColumn=-1;
    for(const auto column:columns) {
        if(!isTextColumn(column) || unique.contains(column)) return reject(3251);
        if(isGeneratedColumn(column)) return reject(2448);
        unique.insert(column);firstColumn=std::min(firstColumn,column);lastColumn=std::max(lastColumn,column);
        const auto name=record().fieldName(column);
        for(int field=0;field<primary.count();++field)
            if(primary.fieldName(field).compare(name,Qt::CaseInsensitive)==0) return rejectEdit(3251,"Primärschlüsselfelder können hier nicht gemeinsam ersetzt werden.");
    }
    QVector<QPair<int,int>> matches;QSet<int> affectedRows;QVector<QVariant> prepared;qsizetype outputUnits=0;QElapsedTimer clock;clock.start();
    try {
        (void)replaceNativeText({},search,replacement,mode,sensitivity,true);
        setLastError({});
        while(canFetchMore({})) {
            if(clock.hasExpired(5000)) return reject(3035);
            if(rowCount()>1000000) return reject(3251);
            fetchMore({});
        }
        if(lastError().isValid()) return false;
        if(rowCount()>1000000) return reject(3251);
        for(int row=0;row<rowCount();++row) for(const auto column:columns) {
            const auto target=index(row,column); const auto value=QSqlTableModel::data(target,Qt::EditRole);
            if(clock.hasExpired(5000)) return reject(3035);
            if(value.isNull()) continue;
            const auto changed=replaceNativeText(value.toString(),search,replacement,mode,sensitivity,true);if(!changed.matched) continue;
            if(!(flags(target)&Qt::ItemIsEditable) || !indexInQuery(target).isValid()) return reject(2448);
            if(changed.value.size()>16*1024*1024-outputUnits) return reject(3251);outputUnits+=changed.value.size();
            if(matches.size()>=1000000) return reject(3251);
            matches.append({row,column});affectedRows.insert(row);prepared.append(checkedColumnInput(column,changed.value));
        }
    } catch(const VbaRuntimeError& error) { return reject(error.number); }
      catch(const std::bad_alloc&) { return reject(7); }
    if(matches.isEmpty()) { setLastError({}); return true; }
    int failure=0;
    {
        const QScopedValueRollback<bool> saving(saving_,true);
        const QScopedValueRollback<bool> changing(changing_,true);
        {
            const QSignalBlocker blocked(this);
            try {
                for(int cell=0;cell<matches.size();++cell) if(!setRawModelData(index(matches[cell].first,matches[cell].second),prepared[cell],Qt::EditRole)) { failure=3251; break; }
            } catch(const std::bad_alloc&) { failure=7; }
              catch(const std::exception&) { failure=3251; }
            if(failure) {
                for(const auto row:affectedRows) QSqlTableModel::revertRow(row);
                dirtyRows_.clear(); deletedRows_.clear();
            }
        }
        emit dataChanged(index(matches.front().first,firstColumn),index(matches.back().first,lastColumn),{Qt::DisplayRole,Qt::EditRole});
    }
    if(failure) { dirtyRows_.clear(); deletedRows_.clear(); return reject(failure); }
    if(!submitTransactionally()) {
        const auto problem=lastError();
        // Entry was clean. A failed SQL transaction must leave neither partial
        // database updates nor replacement drafts for a later unrelated Save.
        if(isDirty()) {
            const QScopedValueRollback<bool> saving(saving_,true);
            // Qualified row rollback bypasses our saving guard; revertAll
            // dispatches virtual revertRow and would leave the drafts intact.
            for(const auto row:affectedRows) QSqlTableModel::revertRow(row);
            dirtyRows_.clear(); deletedRows_.clear();
        }
        setLastError(problem); return false;
    }
    if(count) *count=matches.size();
    return true;
}
bool AccessTableModel::setSourceSort(const QVector<QPair<int,Qt::SortOrder>>& ordering) {
    if(saving_ || changing_ || isDirty()) return reject(2501);
    if(ordering.isEmpty() || ordering.size()>10) return reject(3251);
    QSet<int> unique;
    for(const auto& item:ordering) {
        if(item.first<0 || item.first>=columnCount() || unique.contains(item.first) || (item.second!=Qt::AscendingOrder && item.second!=Qt::DescendingOrder)) return reject(3251);
        unique.insert(item.first);
    }
    sourceSort_=ordering;sortColumn_=ordering.front().first;sortOrder_=ordering.front().second;
    QSqlTableModel::setSort(sortColumn_,sortOrder_);return true;
}
bool AccessTableModel::prepareFilterSort(const QVector<QPair<int,Qt::SortOrder>>& ordering) {
    // All keys are validated before changing model state. This is only
    // called for actual physical tables, never to rewrite a query's source ORDER BY.
    if(saving_||changing_||isDirty()||!sourceSort_.isEmpty())return reject(2501);
    if(ordering.size()>10)return reject(3251);
    QSet<int> unique;
    for(const auto& item:ordering) {
        const auto column=item.first,order=int(item.second);
        if(column<0||column>=columnCount()||unique.contains(column)||(order!=int(Qt::AscendingOrder)&&order!=int(Qt::DescendingOrder))||
           attachmentCounts_.contains(record().fieldName(column).toCaseFolded()))return reject(3251);
        unique.insert(column);
    }
    advancedSort_=ordering.size()>1?ordering:QVector<QPair<int,Qt::SortOrder>>{};
    sortColumn_=ordering.isEmpty()?-1:ordering.front().first;sortOrder_=ordering.isEmpty()?Qt::AscendingOrder:ordering.front().second;
    QSqlTableModel::setSort(sortColumn_,sortOrder_);return true;
}
bool AccessTableModel::prepareQueryFilterSort(const QVector<QPair<int,Qt::SortOrder>>& ordering,const QVector<QPair<int,Qt::SortOrder>>& base) {
    // The caller has proved the current complete saved-query projection
    // and its original ORDER BY. Keep that base separate from the overlay.
    if(saving_||changing_||isDirty())return reject(2501);
    const auto valid=[&](const QVector<QPair<int,Qt::SortOrder>>& keys){
        if(keys.size()>10)return false;QSet<int> seen;
        for(const auto& item:keys){
            if(item.first<0||item.first>=columnCount()||seen.contains(item.first)||(item.second!=Qt::AscendingOrder&&item.second!=Qt::DescendingOrder)||
               attachmentCounts_.contains(record().fieldName(item.first).toCaseFolded()))return false;
            seen.insert(item.first);
        }return true;
    };
    if(!valid(ordering)||!valid(base))return reject(3251);
    sourceSort_=base;advancedSort_=ordering;
    const auto& effective=advancedSort_.isEmpty()?sourceSort_:advancedSort_;
    sortColumn_=effective.isEmpty()?-1:effective.front().first;sortOrder_=effective.isEmpty()?Qt::AscendingOrder:effective.front().second;
    QSqlTableModel::setSort(sortColumn_,sortOrder_);return true;
}
bool AccessTableModel::prepareFilterSort(int column,Qt::SortOrder order) {
    if(column< -1||(order!=Qt::AscendingOrder&&order!=Qt::DescendingOrder))return reject(3251);
    return prepareFilterSort(column<0?QVector<QPair<int,Qt::SortOrder>>{}:QVector<QPair<int,Qt::SortOrder>>{{column,order}});
}
void AccessTableModel::setSort(int column,Qt::SortOrder order) {
    advancedSort_.clear();
    if(!sourceSort_.isEmpty() && sourceSort_.front()!=qMakePair(column,order)) sourceSort_.clear();
    QSqlTableModel::setSort(column,order);
}
QString AccessTableModel::orderByClause() const {
    const auto& ordering=advancedSort_.isEmpty()?sourceSort_:advancedSort_;
    if(ordering.isEmpty()) return QSqlTableModel::orderByClause();
    QStringList terms;const auto* driver=database().driver();
    for(const auto& item:ordering) terms.push_back(driver->escapeIdentifier(tableName(),QSqlDriver::TableName)+"."+driver->escapeIdentifier(record().fieldName(item.first),QSqlDriver::FieldName)+(item.second==Qt::DescendingOrder ? " DESC" : " ASC"));
    return "ORDER BY "+terms.join(',');
}
void AccessTableModel::sort(int column,Qt::SortOrder order) {
    const bool protectedEditor=protectSort_; protectSort_=false;
    if(protectedEditor || isDirty()) {
        reject(2501); emit sortRestored(sortColumn_,sortOrder_); return;
    }
    if(column>=0 && column<columnCount() && attachmentCounts_.contains(record().fieldName(column).toCaseFolded())) {
        reject(3251);emit sortRestored(sortColumn_,sortOrder_);return;
    }
    advancedSort_.clear();sortColumn_=column; sortOrder_=order; QSqlTableModel::sort(column,order);
}
bool AccessTableModel::isSearchableColumn(int column) const {
    return column>=0 && column<columnCount() && !metadataError_ && !attachmentCounts_.contains(record().fieldName(column).toCaseFolded()) && nativeFindFieldKind(columnType(column))!=NativeFindFieldKind::Unsupported;
}
QString AccessTableModel::fieldSqlType(int column) const {
    if(column<0 || column>=columnCount()) throw VbaRuntimeError(5,"Invalid FindRecord column");
    if(metadataError_) throw VbaRuntimeError(metadataError_,"FindRecord field metadata is unavailable");
    return columnType(column);
}
bool AccessTableModel::isTextColumn(int column) const {
    if(column<0 || column>=columnCount() || metadataError_) return false;
    const auto type=columnType(column);
    return type.contains("TEXT",Qt::CaseInsensitive) || type.contains("CHAR",Qt::CaseInsensitive) || type.contains("CLOB",Qt::CaseInsensitive);
}
QString AccessTableModel::columnType(int column) const { return types_.value(record().fieldName(column).toCaseFolded()); }
bool AccessTableModel::setQueryColumnAliases(const QMap<int,QString>& aliases) {
    for(auto it=aliases.cbegin();it!=aliases.cend();++it) if(it.key()<0 || it.key()>=columnCount() || it.value().isEmpty()) return reject(3251);
    queryAliases_=aliases;if(columnCount()) emit headerDataChanged(Qt::Horizontal,0,columnCount()-1);return true;
}
QVariant AccessTableModel::headerData(int section,Qt::Orientation orientation,int role) const {
    if(orientation==Qt::Horizontal&&role==Qt::UserRole&&section>=0&&section<columnCount())
        return queryAliases_.value(section,record().fieldName(section));
    if(orientation==Qt::Horizontal && section>=0 && section<columnCount() && attachmentCounts_.contains(record().fieldName(section).toCaseFolded())) {
        if(role==Qt::DisplayRole) return record().fieldName(section)+" (Anhänge)";
        if(role==Qt::ToolTipRole) return QString("Schreibgeschütztes Anhangsfeld; Dateien über Anhänge zum Datensatz öffnen.");
    }
    if(orientation==Qt::Horizontal && role==Qt::DisplayRole && queryAliases_.contains(section)) return queryAliases_.value(section);
    if(orientation==Qt::Horizontal && section>=0 && section<columnCount()) {const auto field=record().fieldName(section),key=field.toCaseFolded();if(role==Qt::DisplayRole && !captions_.value(key).isEmpty()) return captions_.value(key);if(role==Qt::ToolTipRole && (captions_.contains(key) || descriptions_.contains(key))) return field+(descriptions_.value(key).isEmpty() ? QString{} : "\n"+descriptions_.value(key));if(role==Qt::StatusTipRole && descriptions_.contains(key)) return descriptions_.value(key);}return QSqlTableModel::headerData(section,orientation,role);
}
QVariant AccessTableModel::data(const QModelIndex& index,int role) const {
    if(rawIdentityLookup_ && role==Qt::EditRole)return QSqlTableModel::data(index,role);
    if(index.isValid() && (role==Qt::DisplayRole || role==Qt::ToolTipRole)) {
        const auto key=record().fieldName(index.column()).toCaseFolded();
        if(const auto group=attachmentCounts_.constFind(key);group!=attachmentCounts_.cend()) {
            const auto value=QSqlTableModel::data(index,Qt::EditRole);bool valid=false;const auto physicalKey=value.toLongLong(&valid);
            if(!valid || !group->contains(physicalKey)) return QString("Anhangszuordnung fehlt");
            if(role==Qt::ToolTipRole) return QString("Originaler Komplexschlüssel: %1").arg(physicalKey);
            const auto count=group->value(physicalKey);return count==0 ? QString("Keine Anhänge") : QString("%1 Anhang/Anhänge").arg(count);
        }
    }
    if(index.isValid() && (role==Qt::DisplayRole || role==Qt::ToolTipRole)) {
        const auto key=record().fieldName(index.column()).toCaseFolded();
        if(const auto lookup=lookups_.constFind(key);lookup!=lookups_.cend()) {
            const auto stored=QSqlTableModel::data(index,Qt::EditRole);
            if(!stored.isNull()) {
                const auto caption=lookup->caption(stored);
                if(caption && role==Qt::DisplayRole)return *caption;
                if(!caption && role==Qt::DisplayRole)return lookup->allowFreeText?stored.toString():QString("Nicht zugeordnet (%1)").arg(stored.toString());
                return QString("Gespeicherter Schlüssel: %1").arg(stored.toString());
            }
        }
        if(role==Qt::ToolTipRole && unavailableLookups_.contains(key))
            return QString("Nachschlagequelle oder Konfiguration nicht unterstützt; gespeicherter Wert bleibt unverändert.");
    }
    if(index.isValid() && role==Qt::StatusTipRole) {const auto key=record().fieldName(index.column()).toCaseFolded();if(descriptions_.contains(key)) return descriptions_.value(key);}
    if(index.isValid() && columnType(index.column()).contains("BOOL",Qt::CaseInsensitive)) {
        if(role==Qt::CheckStateRole) {
            const auto value=QSqlTableModel::data(index,Qt::EditRole);
            if(value.isNull()) return Qt::PartiallyChecked;
            try { return qtFieldValue(value,"BOOLEAN").boolean ? Qt::Checked : Qt::Unchecked; }
            catch(const VbaRuntimeError&) { return {}; }
        }
        if(role==Qt::DisplayRole) return {};
    }
    const auto raw=QSqlTableModel::data(index,role);
    if(!index.isValid() || (role!=Qt::DisplayRole && role!=Qt::EditRole)) return raw;
    const auto name=record().fieldName(index.column()).toCaseFolded(),type=types_.value(name);
    if(generated_.contains(name) && (raw.isNull() || raw.metaType().id()==QMetaType::QString) && role==Qt::DisplayRole) return QStringLiteral("(AutoWert)");
    if(role==Qt::DisplayRole && !formats_.value(name).isEmpty()) {
        if(raw.isNull()) {
            if(!type.contains("BOOL",Qt::CaseInsensitive)&&!type.contains("BLOB",Qt::CaseInsensitive))
                if(const auto literal=accessExplicitNullDisplay(formats_.value(name).toUtf8().toStdString()))return QString::fromStdString(*literal);
        } else {
            try {return formattedText(index);}catch(const VbaRuntimeError& failure) {return QStringLiteral("#Fehler (%1)").arg(failure.number);}
        }
    }
    // Typed null spin/date editors otherwise materialize their own defaults.
    // A null QString selects the text editor without losing SQL NULL identity.
    if(role==Qt::EditRole && raw.isNull() && !type.contains("BOOL",Qt::CaseInsensitive) && !type.contains("BLOB",Qt::CaseInsensitive))
        return QVariant(QMetaType::fromType<QString>());
    if(!checkedDisplay(type) || raw.isNull() || (role==Qt::EditRole && type!="DECIMAL_EXACT" && type!="CURRENCY_REAL" && type!="CURRENCY_TICKS" && !floatingDisplay(type))) return raw;
    try {
        const auto value=qtFieldValue(raw,type);
        if(floatingDisplay(type) && value.kind==VbaValue::Kind::Number)
            return QString::number(value.number,'g',std::numeric_limits<double>::max_digits10);
        return QString::fromStdString(value.asText());
    }
    catch(const VbaRuntimeError& error) { return QStringLiteral("#Fehler (%1)").arg(error.number); }
}
QString AccessTableModel::formattedText(const QModelIndex& index) const {
    if(!index.isValid() || index.model()!=this || index.row()<0 || index.row()>=rowCount() || index.column()<0 || index.column()>=columnCount()) throw VbaRuntimeError(5,"Formatted cell index is invalid");
    if(metadataError_) throw VbaRuntimeError(metadataError_,"Formatted column metadata is unavailable");
    if(attachmentCounts_.contains(record().fieldName(index.column()).toCaseFolded())) return data(index,Qt::DisplayRole).toString();
    const auto field=record().fieldName(index.column()).toCaseFolded();
    const auto mask=formats_.value(field);
    const auto raw=QSqlTableModel::data(index,Qt::EditRole);
    if(mask.isEmpty() || columnType(index.column()).contains("BOOL",Qt::CaseInsensitive)) return clipboardText(index);
    if(raw.isNull()) {
        if(!columnType(index.column()).contains("BLOB",Qt::CaseInsensitive))
            if(const auto literal=accessExplicitNullDisplay(mask.toUtf8().toStdString()))return QString::fromStdString(*literal);
        return clipboardText(index);
    }
    if((raw.metaType().id()==QMetaType::QByteArray && columnType(index.column())!="DECIMAL_EXACT") || columnType(index.column()).contains("BLOB",Qt::CaseInsensitive)) throw VbaRuntimeError(3251,"Binary cells have no text format");
    const auto value=qtFieldValue(raw,columnType(index.column()));const auto pattern=mask.toUtf8().toStdString();
    if(decimalPlaces_.contains(field)) return QString::fromStdString(formatAccessTableNumber(value,pattern,decimalPlaces_.value(field)).asText());
    return QString::fromStdString(formatAccessValue(value,pattern,true).asText());
}
QString AccessTableModel::clipboardText(const QModelIndex& index) const {
    if(!index.isValid() || index.model()!=this) throw VbaRuntimeError(5,"Clipboard cell index is invalid");
    if(metadataError_) throw VbaRuntimeError(metadataError_,"Clipboard column metadata is unavailable");
    if(attachmentCounts_.contains(record().fieldName(index.column()).toCaseFolded())) throw VbaRuntimeError(3251,"Attachment cells are not scalar clipboard values");
    const auto raw=QSqlTableModel::data(index,Qt::EditRole);
    if(raw.isNull()) return {};
    const auto type=columnType(index.column());
    if((raw.metaType().id()==QMetaType::QByteArray && type!="DECIMAL_EXACT") || type.contains("BLOB",Qt::CaseInsensitive)) throw VbaRuntimeError(3251,"Binary cells cannot be copied as text");
    const auto value=qtFieldValue(raw,type);
    if(value.kind==VbaValue::Kind::Number)
        return QString::number(value.number,'g',std::numeric_limits<double>::max_digits10);
    return QString::fromStdString(value.asText());
}
Qt::ItemFlags AccessTableModel::flags(const QModelIndex& index) const {
    auto result=QSqlTableModel::flags(index); if(!index.isValid()) return result;
    if(isReadOnly()||!joinedFieldWritable(index.column())) return result & ~(Qt::ItemIsEditable|Qt::ItemIsUserCheckable);
    const auto type=columnType(index.column());
    if((type=="DECIMAL_EXACT" && !decimalTypes_.contains(record().fieldName(index.column()).toCaseFolded())) || metadataError_ || generated_.contains(record().fieldName(index.column()).toCaseFolded()) || (type.contains("BLOB",Qt::CaseInsensitive) && !binaryWriting_)) return result & ~Qt::ItemIsEditable;
    if(type.contains("BOOL",Qt::CaseInsensitive)) result |= Qt::ItemIsUserCheckable;
    if(checkedDisplay(type)) {
        try { (void)qtFieldValue(QSqlTableModel::data(index,Qt::EditRole),type); }
        catch(const VbaRuntimeError&) { result &= ~Qt::ItemIsEditable; }
    }
    return result;
}
std::optional<NativeTableLookup> AccessTableModel::lookupChoices(const QModelIndex& index) const {
    if(!index.isValid()||index.model()!=this||!flags(index).testFlag(Qt::ItemIsEditable))return {};
    const auto key=record().fieldName(index.column()).toCaseFolded();
    if(!lookups_.contains(key))return {};
    return lookups_.value(key);
}
bool AccessTableModel::hasOriginalShortDateMask(const QModelIndex& index) const {
    if(!index.isValid()||index.model()!=this||!flags(index).testFlag(Qt::ItemIsEditable)||
       !columnType(index.column()).contains("DATE",Qt::CaseInsensitive))return false;
    const auto locale=numericShortDateLayout(QLocale());
    if(!locale||!locale->yearLast())return false;
    try {
        const auto field=record().fieldName(index.column()).toCaseFolded();
        const auto display=nativeTableFieldDisplayProperties(database(),tableName()).value(field);
        // Original Jet4 InputMask provenance or a checked authored native
        // DateTime mask is required. Neither is inferred from Format.
        if(display.nativeOwned)return display.nativeInputMask==QString("99/99/00;0");
        return display.sourcePresentation&&display.sourcePresentation->value("inputmask")=="99/99/00;0";
    }catch(const std::exception&) {return false;}
}
bool AccessTableModel::commitOriginalShortDateMask(const QModelIndex& index,const QString& text,const QLocale& locale,const QVariant& original) {
    if(!hasOriginalShortDateMask(index)||locale!=QLocale()||index.data(Qt::EditRole)!=original)
        return reject(3197);
    if(text.isEmpty())return setData(index,QVariant{},Qt::EditRole);
    const auto canonical=numericShortDateEntry(text,locale,true);
    if(!canonical)return rejectEdit(13,"Eingabemaske: gültiges Datum mit zweistelligem Jahr erforderlich.");
    return setData(index,*canonical,Qt::EditRole);
}
bool AccessTableModel::commitLookupChoice(const QModelIndex& index,const QVariant& key,const QStringList& witness) {
    if(!index.isValid()||index.model()!=this||!flags(index).testFlag(Qt::ItemIsEditable))return reject(2448);
    const auto field=record().fieldName(index.column()).toCaseFolded();
    if(!lookupDefinitions_.contains(field))return reject(3251);
    try {
        // Re-read the live lookup; a changed caption/key is never silently
        // accepted from an older popup snapshot.
        const auto current=nativeTableFieldDisplayProperties(database(),tableName()).value(field).sourcePresentation;
        if(!current || *current!=lookupDefinitions_.value(field))return reject(3197);
        const auto fresh=nativeTableLookup(database(),*current,types_.value(field));
        if(!fresh)return reject(3251);
        if(!key.isNull()){
            const auto* actual=fresh->choice(key);
            if(!actual||actual->witness!=witness)return rejectEdit(3197,"Nachschlagewert wurde inzwischen geändert; bitte erneut auswählen.");
        }
        if(!setData(index,key,Qt::EditRole))return false;
        return true;
    } catch(const VbaRuntimeError& error){return reject(error.number);}
    catch(const std::exception&){return reject(3251);}
}
bool AccessTableModel::commitLookupText(const QModelIndex& index,const QString& text) {
    if(!index.isValid()||index.model()!=this||!flags(index).testFlag(Qt::ItemIsEditable))return reject(2448);
    const auto field=record().fieldName(index.column()).toCaseFolded();
    if(!lookupDefinitions_.contains(field)||!lookups_.value(field).allowFreeText)return reject(3251);
    try {
        const auto current=nativeTableFieldDisplayProperties(database(),tableName()).value(field).sourcePresentation;
        if(!current||*current!=lookupDefinitions_.value(field))return reject(3197);
        const auto fresh=nativeTableLookup(database(),*current,types_.value(field));
        if(!fresh||!fresh->allowFreeText)return reject(3251);
        // An explicitly typed empty string is distinct from selecting Null.
        return setData(index,QVariant(text.isEmpty()?QStringLiteral(""):text),Qt::EditRole);
    }catch(const VbaRuntimeError& error){return reject(error.number);}
    catch(const std::exception&){return reject(3251);}
}
bool AccessTableModel::setRawModelData(const QModelIndex& index,const QVariant& value,int role) {
    if(index.isValid()&&!joinedFieldWritable(index.column()))return reject(3164);
    // Qt captures primaryValues on the first edit. Its internal record must
    // retain physical Currency/Decimal values, not the editor's text.
    const QScopedValueRollback<bool> rawKeys(rawIdentityLookup_,true);
    return QSqlTableModel::setData(index,value,role);
}
bool AccessTableModel::setData(const QModelIndex& index,const QVariant& value,int role) {
    if(saving_ || changing_) return reject(2501);
    if(isReadOnly()) return reject(2448);
    if(!index.isValid() || index.model()!=this) return false;
    const bool checkbox=role==Qt::CheckStateRole && columnType(index.column()).contains("BOOL",Qt::CaseInsensitive);
    if(role!=Qt::EditRole && !checkbox) return setRawModelData(index,value,role);
    if(!(flags(index)&Qt::ItemIsEditable)) return reject(2448);
    const QScopedValueRollback<bool> changing(changing_,true);
    try {
        const auto type=columnType(index.column());
        QVariant input=value;
        if(checkbox) {
            bool valid=false; const auto state=value.toInt(&valid);
            if(!valid || state<Qt::Unchecked || state>Qt::Checked) return reject(5);
            input=state==Qt::PartiallyChecked ? QVariant{} : QVariant(state==Qt::Checked);
        }
        const auto converted=checkedColumnInput(index.column(),input);
        const bool accepted=setRawModelData(index,converted,Qt::EditRole);
        if(accepted) { setLastError({}); if(checkbox) emit dataChanged(index,index,{Qt::CheckStateRole}); }
        return accepted;
    } catch(const VbaRuntimeError& error) { return reject(error.number); }
}
bool AccessTableModel::repeatPreviousValue(const QModelIndex& target) {
    if(saving_ || changing_) return reject(2501);
    if(isReadOnly()) return reject(2448);
    if(editStrategy()!=OnManualSubmit) return reject(3251);
    if(!target.isValid() || target.model()!=this || target.row()==0) return reject(5);
    const auto source=index(target.row()-1,target.column());
    if(!flags(target).testFlag(Qt::ItemIsEditable) || !flags(source).testFlag(Qt::ItemIsEditable)) return reject(2448);
    try {
        const auto raw=QSqlTableModel::data(source,Qt::EditRole);
        // Checked textual conversion retains supported Currency precision and
        // Date/Boolean types; preserve SQL NULL independently of empty text.
        return setData(target,raw.isNull() ? QVariant{} : QVariant(clipboardText(source)),Qt::EditRole);
    } catch(const VbaRuntimeError& error) { return reject(error.number); }
}
bool AccessTableModel::insertExplicitDefault(const QModelIndex& target) {
    if(saving_||changing_)return reject(2501);
    if(isReadOnly())return reject(2448);
    if(editStrategy()!=OnManualSubmit)return reject(3251);
    if(!target.isValid()||target.model()!=this||!flags(target).testFlag(Qt::ItemIsEditable))return reject(2448);
    try {
        const auto initial=nativeTableExplicitFieldDefault(database(),tableName(),record().fieldName(target.column()));
        if(!initial)return reject(2046);
        if(initial->isNull())return setData(target,QVariant{},Qt::EditRole);
        const auto type=columnType(target.column());
        if((initial->metaType().id()==QMetaType::QByteArray&&type!="DECIMAL_EXACT")||type.contains("BLOB",Qt::CaseInsensitive))return reject(3251);
        const auto scalar=qtFieldValue(*initial,type);
        const QVariant text=scalar.kind==VbaValue::Kind::Number?QVariant(QString::number(scalar.number,'g',std::numeric_limits<double>::max_digits10)):QVariant(QString::fromStdString(scalar.asText()));
        return setData(target,text,Qt::EditRole);
    }catch(const VbaRuntimeError& error){return reject(error.number);}
}
bool AccessTableModel::setDataBlock(const QModelIndex& first,const QVector<QVector<QString>>& values) {
    if(!first.isValid() || first.model()!=this) return reject(5);
    return setDataBlock(first.row(),first.column(),values);
}
bool AccessTableModel::isGeneratedColumn(int column) const {
    return !metadataError_ && column>=0 && column<columnCount() && generated_.contains(record().fieldName(column).toCaseFolded());
}
bool AccessTableModel::isPasteColumn(int column,bool binary) const {
    return !isReadOnly() && !metadataError_ && column>=0 && column<columnCount() && joinedFieldWritable(column)
        && !generated_.contains(record().fieldName(column).toCaseFolded())
        && (columnType(column)!="DECIMAL_EXACT" || decimalTypes_.contains(record().fieldName(column).toCaseFolded()))
        && (binary || !columnType(column).contains("BLOB",Qt::CaseInsensitive));
}
bool AccessTableModel::setDataBlock(int firstRow,int firstColumn,const QVector<QVector<QString>>& values) {
    QVector<QVector<QVariant>> prepared;
    try {for(const auto& row:values) {QVector<QVariant> cells;cells.reserve(row.size());for(const auto& cell:row) cells.push_back(cell);prepared.push_back(std::move(cells));}}
    catch(const std::bad_alloc&) {return reject(7);}
    return applyDataBlock(firstRow,firstColumn,prepared,false);
}
bool AccessTableModel::setTypedDataBlock(int firstRow,int firstColumn,const QVector<QVector<QVariant>>& values) {
    return applyDataBlock(firstRow,firstColumn,values,true);
}
bool AccessTableModel::setDataBlock(int firstRow,const QVector<int>& columns,const QVector<QVector<QString>>& values) {
    if(columns.isEmpty()) return reject(5);QVector<QVector<QVariant>> prepared;
    try {for(const auto& row:values) {QVector<QVariant> cells;for(const auto& cell:row) cells.push_back(cell);prepared.push_back(std::move(cells));}}
    catch(const std::bad_alloc&) {return reject(7);}
    return applyDataBlock(firstRow,columns.front(),prepared,false,nullptr,false,nullptr,&columns);
}
bool AccessTableModel::setTypedDataBlock(int firstRow,const QVector<int>& columns,const QVector<QVector<QVariant>>& values) {
    if(columns.isEmpty()) return reject(5);return applyDataBlock(firstRow,columns.front(),values,true,nullptr,false,nullptr,&columns);
}
bool AccessTableModel::setTypedRecordBlock(int firstRow,const QStringList& fields,const QVector<QVector<QVariant>>& values) {
    if(firstRow!=rowCount()) return reject(3251);
    if(fields.isEmpty() || fields.size()>columnCount() || values.isEmpty()) return reject(13);
    if(values.size()>1000000/columnCount()) return reject(3251);
    try {
        QMap<QString,int> source,target;QSet<int> supplied;
        for(int column=0;column<columnCount();++column) {const auto name=record().fieldName(column).toCaseFolded();if(target.contains(name)) return reject(3251);target.insert(name,column);}
        for(int column=0;column<fields.size();++column) {const auto name=fields[column].toCaseFolded();if(source.contains(name) || !target.contains(name)) return reject(13);source.insert(name,column);supplied.insert(target.value(name));}
        QVector<QVector<QVariant>> mapped;mapped.reserve(values.size());
        for(const auto& row:values) {
            if(row.size()!=fields.size()) return reject(13);QVector<QVariant> cells(columnCount());
            for(auto field=source.cbegin();field!=source.cend();++field) cells[target.value(field.key())]=row[field.value()];
            mapped.push_back(std::move(cells));
        }
        return applyDataBlock(firstRow,0,mapped,true,nullptr,true,&supplied);
    } catch(const std::bad_alloc&) {return reject(7);}
}
void AccessTableModel::checkRecordAppend(const QVector<QVector<QVariant>>& rows,const QSet<int>& supplied,const QMap<QString,QVariant>& pendingDefaults) const {
    const auto db=database();
    const auto table=record();
    const auto primary=primaryKey();
    QSqlQuery info(db);
    const auto name=db.driver()->escapeIdentifier(tableName(),QSqlDriver::TableName);
    if(!info.exec("PRAGMA main.table_info("+name+")")) throw VbaRuntimeError(3146,"Die Zielspalten konnten nicht geprüft werden.");
    struct Field {bool required;bool hasDefault;};
    QVector<Field> physicalFields;
    while(info.next()) {
        const int column=physicalFields.size();
        if(column>=table.count() || table.fieldName(column)!=info.value(1).toString())
            throw VbaRuntimeError(3251,"Die Zielspalten haben sich geändert.");
        const bool manualRowId=primary.count()==1 && info.value(5).toInt()==1 && info.value(2).toString().compare("INTEGER",Qt::CaseInsensitive)==0;
        auto initial=info.value(4).toString().trimmed();
        while(initial.startsWith('(') && initial.endsWith(')')) initial=initial.mid(1,initial.size()-2).trimmed();
        physicalFields.push_back({info.value(3).toBool() || manualRowId,!info.value(4).isNull() && initial.compare("NULL",Qt::CaseInsensitive)!=0});
    }
    if(info.lastError().isValid() || physicalFields.size()!=table.count())
        throw VbaRuntimeError(3251,"Die Zielspalten konnten nicht vollständig geprüft werden.");
    info.finish();

    std::shared_ptr<VbaObject> fields;
    std::optional<QMap<QString,QVariant>> literals;std::optional<QSet<QString>> strictNullFields;
    SqliteExecutionBudget budget(db);
    for(int column=0;column<table.count();++column) {
        if(isGeneratedColumn(column)) continue;
        const auto fieldName=table.fieldName(column);
        const auto key=fieldName.toCaseFolded();
        const auto physical=physicalFields[column];
        const bool explicitValue=supplied.contains(column);
        const bool hasPendingDefault=pendingDefaults.contains(key);
        if(!explicitValue && !hasPendingDefault && !physical.hasDefault && physical.required)
            throw VbaRuntimeError(3314,"Für das Pflichtfeld "+fieldName.toStdString()+" fehlt ein Wert.");

        int capacity=0;
        bool nonempty=false;
        QString predicate,validationText;
        if(nativeOwnedFields_.contains(key)) {
            if(!fields) {
                const auto dao=makeDaoDatabase(db);
                const auto definition=dao->member("TableDefs",{VbaValue::string(tableName().toStdString())}).object;
                fields=definition->member("Fields",{}).object;
            }
            const auto field=fields->member("Item",{VbaValue::string(fieldName.toStdString())}).object;
            const int type=field->member("Type",{}).asNumber();
            if(type==10) capacity=field->member("Size",{}).asNumber();
            if(type==10 || type==12) {
                try {nonempty=!field->member("AllowZeroLength",{}).truthy();}
                catch(const VbaRuntimeError& error) {if(error.number!=3251) throw;}
            }
            const auto rule=QString::fromStdString(field->member("ValidationRule",{}).asText());
            if(!rule.isEmpty()) {
                if(!strictNullFields)strictNullFields=nativeFieldValidationStrictNulls(db,tableName());
                predicate=nativeFieldValidationPredicate(type,rule,"candidate",strictNullFields->contains(key));
                validationText=QString::fromStdString(field->member("ValidationText",{}).asText());
            }
        }
        if(!physical.required && !capacity && !nonempty && predicate.isEmpty()) continue;
        QVariant initial;
        if(!explicitValue) {
            if(hasPendingDefault) initial=pendingDefaults.value(key);
            else if(physical.hasDefault) {
                if(!literals) literals=nativeTableLiteralDefaults(db,tableName());
                if(!literals->contains(key)) continue; // Other SQL defaults remain the database's responsibility.
                initial=literals->value(key);
            }
        }
        QSqlQuery validate(db);
        if(!predicate.isEmpty() && !validate.prepare("SELECT "+predicate+" FROM (SELECT ? AS candidate)"))
            throw VbaRuntimeError(3146,"Die Gültigkeitsregel konnte nicht vorbereitet werden.");
        for(const auto& row:rows) {
            const auto value=explicitValue ? row[column] : initial;
            if(value.isNull()) {
                if(physical.required) throw VbaRuntimeError(3314,"Für das Pflichtfeld "+fieldName.toStdString()+" fehlt ein Wert.");
            }
            if(!value.isNull() && capacity && value.toString().size()>capacity) throw VbaRuntimeError(3163,"Der Text überschreitet die Feldgröße von "+fieldName.toStdString()+".");
            if(!value.isNull() && nonempty && value.toString().isEmpty()) throw VbaRuntimeError(3315,"Das Feld "+fieldName.toStdString()+" erlaubt keinen leeren Text.");
            if(!predicate.isEmpty()) {
                validate.bindValue(0,value);
                if(!validate.exec() || !validate.next()) throw VbaRuntimeError(3146,"Die Gültigkeitsregel konnte nicht ausgewertet werden.");
                if(!validate.value(0).isNull() && !validate.value(0).toBool())
                    throw VbaRuntimeError(3317,validationText.isEmpty() ? "Der Wert verletzt die Gültigkeitsregel von "+fieldName.toStdString()+"." : validationText.toStdString());
                validate.finish();
            }
        }
    }
}
bool AccessTableModel::applyDataBlock(int firstRow,int firstColumn,const QVector<QVector<QVariant>>& values,bool typed,const QMap<QString,QVariant>* restoredDefaults,bool skipGenerated,const QSet<int>* suppliedColumns,const QVector<int>* mappedColumns) {
    if(saving_ || changing_) return reject(2501);
    if(isReadOnly()) return reject(2448);
    const QScopedValueRollback<bool> changing(changing_,true);
    const QScopedValueRollback<bool> blockMutation(blockMutation_,true);
    if(editStrategy()!=QSqlTableModel::OnManualSubmit) return reject(3251);
    if(!canPasteOverUpdates()) return rejectEdit(3251,"Der vorhandene Entwurfsumfang überschreitet die native Bereichsgrenze.");
    if(skipGenerated && (!typed || !suppliedColumns || firstColumn!=0 || firstRow!=rowCount())) return reject(3251);
    if(metadataError_) return reject(metadataError_);
    if(firstRow<0 || firstRow>rowCount() || firstColumn<0 || firstColumn>=columnCount() || values.isEmpty() || values.front().isEmpty()) return reject(5);
    const auto columns=values.front().size();
    if(mappedColumns) {if(skipGenerated || mappedColumns->size()!=columns) return reject(5);QSet<int> unique;for(const int column:*mappedColumns) {if(column<0 || column>=columnCount() || unique.contains(column)) return reject(5);unique.insert(column);}}
    qint64 endRow=static_cast<qint64>(firstRow)+values.size();
    if(values.size()>1000000/columns || endRow>std::numeric_limits<int>::max()
        || (!mappedColumns && static_cast<qint64>(firstColumn)+columns>columnCount())) return reject(5);
    while(!skipGenerated && rowCount()<endRow && canFetchMore()) {
        const int previous=rowCount();fetchMore();if(rowCount()==previous) break;
    }
    int originalRows=rowCount();
    const int appended=std::max(0,static_cast<int>(endRow)-originalRows);
    if(hasJoinedWriteSource()&&appended>0)return reject(3251);
    struct Cell { int offset,column; QVariant value; };
    QVector<Cell> checked;QMap<QString,QVariant> dateDefaults;BlockHistory history;
    history.firstColumn=firstColumn;history.applied=true;history.skipGenerated=skipGenerated;if(mappedColumns) history.columns=*mappedColumns;if(suppliedColumns) history.suppliedColumns=*suppliedColumns;
    QVector<BlockHistory> nextHistory;
    try {
        if(appended) dateDefaults=restoredDefaults ? *restoredDefaults : pendingScalarDefaults(database(),tableName(),types_);
        history.dateDefaults=dateDefaults;
        checked.reserve(values.size()*columns);
        for(qsizetype row=0;row<values.size();++row) {
            if(values[row].size()!=columns) return reject(5);
            QVector<QVariant> historyRow;historyRow.reserve(columns);
            for(qsizetype column=0;column<columns;++column) {
                const int targetRow=firstRow+row,targetColumn=mappedColumns ? (*mappedColumns)[column] : firstColumn+column;
                const auto type=columnType(targetColumn);
                if(skipGenerated && (isGeneratedColumn(targetColumn) || !suppliedColumns->contains(targetColumn))) {historyRow.push_back(QVariant{});continue;}
                if(targetRow<originalRows) {
                    if(deletedRows_.contains(targetRow)) return reject(2448);
                    if(!(flags(index(targetRow,targetColumn))&Qt::ItemIsEditable) && !(typed && type.contains("BLOB",Qt::CaseInsensitive) && isPasteColumn(targetColumn,true))) return reject(2448);
                } else if(!isPasteColumn(targetColumn,typed)) return reject(2448);
                const auto input=values[row][column];QVariant converted;
                if(typed && input.isNull()) converted={};
                else if(type=="DECIMAL_EXACT" || type=="CURRENCY_TICKS") converted=checkedColumnInput(targetColumn,input);
                else if(typed && input.metaType()==QMetaType::fromType<NativeGridCurrency>()) {
                    const auto exact=VbaValue::currency(input.value<NativeGridCurrency>().units);
                    if(nativeFindTextType(type) || type=="CURRENCY_REAL") converted=sqlFieldValue(exact,type);
                    else if(type!="SINGLE_REAL" && (type.contains("REAL",Qt::CaseInsensitive) || type.contains("DOUB",Qt::CaseInsensitive) || type.contains("FLOA",Qt::CaseInsensitive))) converted=currencyToRealStorage(exact);
                    else return reject(3251);
                }
                else if(typed && type.contains("BLOB",Qt::CaseInsensitive)) {
                    if(input.metaType().id()!=QMetaType::QByteArray) return reject(13);
                    converted=input;
                } else if(typed && input.metaType().id()==QMetaType::QByteArray) return reject(13);
                else if(typed && (type=="INTEGER" || type=="INT" || type=="BIGINT") && (input.metaType().id()==QMetaType::LongLong || input.metaType().id()==QMetaType::Int)) converted=input;
                else if(typed && (input.metaType().id()==QMetaType::Double || input.metaType().id()==QMetaType::Bool)) converted=sqlFieldValue(input.metaType().id()==QMetaType::Bool ? VbaValue::logical(input.toBool()) : VbaValue::numeric(input.toDouble()),type);
                else converted=checkedColumnInput(targetColumn,input);
                checked.push_back({static_cast<int>(row),targetColumn,converted});historyRow.push_back(converted);
            }
            history.values.push_back(std::move(historyRow));
        }
        if(skipGenerated) {
            checkRecordAppend(history.values,*suppliedColumns,dateDefaults);
            // Load all stored rows after preflight so a refused record leaves
            // the existing draft history at its current fetch boundary.
            while(canFetchMore()) {
                const int previous=rowCount();
                if(previous>=1000000) return reject(3251);
                fetchMore();
                if(rowCount()==previous && canFetchMore()) return reject(3251);
            }
            firstRow=originalRows=rowCount();
            endRow=static_cast<qint64>(firstRow)+values.size();
        }
        history.firstRow=firstRow;
        history.originalRows=originalRows;
        history.before=captureUpdates();
        if(!replayingHistory_) nextHistory=prepareBlockHistory(history);
    } catch(const VbaRuntimeError& error) { return rejectEdit(error.number,QString::fromUtf8(error.what())); }
      catch(const std::bad_alloc&) { return reject(7); }
    int failure=0;
    try {if(appended && !QSqlTableModel::insertRows(originalRows,appended)) failure=3251;}
    catch(const std::bad_alloc&) {failure=7;}
    catch(const std::exception&) {failure=3251;}
    {
        const QSignalBlocker blocked(this);
        const QScopedValueRollback<bool> binary(binaryWriting_,typed);
        try {
            if(!failure && appended) for(int row=originalRows;row<endRow;++row) for(auto it=dateDefaults.cbegin();it!=dateDefaults.cend();++it) {
                const int column=fieldIndex(it.key());
                if(column>=0 && !setRawModelData(index(row,column),it.value(),Qt::EditRole)) {failure=3251;break;}
            }
            if(!failure) for(const auto& cell:checked) if(!setRawModelData(index(firstRow+cell.offset,cell.column),cell.value,Qt::EditRole)) { failure=3251; break; }
        } catch(const std::bad_alloc&) { failure=7; }
          catch(const std::exception&) { failure=3251; }
    }
    if(failure) {
        const bool restored=skipGenerated ? discardAppendedRows(originalRows) : restoreUpdates(history.before,originalRows);
        if(!restored) clearBlockHistory();
        return reject(restored ? failure : 3251);
    }
    for(int row=originalRows;row<endRow;++row) dirtyRows_.insert(row);
    if(!replayingHistory_) {undoHistory_.swap(nextHistory);redoHistory_.clear();}
    const int firstChanged=mappedColumns ? *std::min_element(mappedColumns->cbegin(),mappedColumns->cend()) : firstColumn;
    const int lastChanged=mappedColumns ? *std::max_element(mappedColumns->cbegin(),mappedColumns->cend()) : firstColumn+columns-1;
    const auto last=index(firstRow+values.size()-1,lastChanged);
    if(!failure) setLastError({});
    emit dataChanged(index(firstRow,firstChanged),last,{Qt::DisplayRole,Qt::EditRole,Qt::CheckStateRole});
    emit headerDataChanged(Qt::Vertical,firstRow,last.row());
    if(failure) return reject(failure);
    return true;
}
bool AccessTableModel::canPasteOverUpdates() const {
    return !isDirty() || static_cast<qint64>(rowCount())*columnCount()<=1000000;
}
bool AccessTableModel::discardAppendedRows(int first) {
    while(rowCount()>first) {
        const int last=rowCount()-1;
        if(isStoredRecord(last)) return false;
        QSqlTableModel::revertRow(last);
        if(rowCount()!=last) return false;
        dirtyRows_.remove(last);
    }
    return rowCount()==first;
}
QVector<AccessTableModel::CachedUpdate> AccessTableModel::captureUpdates() const {
    QVector<CachedUpdate> updates;if(!isDirty()) return updates;
    if(!canPasteOverUpdates()) throw VbaRuntimeError(3251,"Pending cache exceeds the native range snapshot bound");
    for(int row=0;row<rowCount();++row) {
        CachedUpdate update;update.row=row;
        update.kind=deletedRows_.contains(row) ? CachedUpdate::Delete : !indexInQuery(index(row,0)).isValid() ? CachedUpdate::Insert : CachedUpdate::Update;
        const auto values=record(row);
        for(int column=0;column<columnCount();++column) {
            const bool include=update.kind==CachedUpdate::Insert ? values.isGenerated(column) : update.kind==CachedUpdate::Delete || isDirty(index(row,column));
            if(!include) continue;
            if(generated_.contains(record().fieldName(column).toCaseFolded())) {
                if(update.kind==CachedUpdate::Update) throw VbaRuntimeError(3251,"A protected pending field cannot be restored");
                continue;
            }
            update.columns.push_back(column);update.values.push_back(QSqlTableModel::data(index(row,column),Qt::EditRole));
        }
        if(update.kind!=CachedUpdate::Update || !update.columns.isEmpty()) updates.push_back(std::move(update));
    }
    return updates;
}
bool AccessTableModel::restoreUpdates(const QVector<CachedUpdate>& updates,int originalRows) {
    if(hasJoinedWriteSource()&&std::any_of(updates.cbegin(),updates.cend(),[](const auto& item){return item.kind!=CachedUpdate::Update;}))return false;
    const auto inserted=std::count_if(updates.cbegin(),updates.cend(),[](const auto& update) {return update.kind==CachedUpdate::Insert;});
    if(inserted>originalRows) return false;const int physicalRows=originalRows-inserted;
    QSqlTableModel::revertAll();dirtyRows_.clear();deletedRows_.clear();
    while(rowCount()<physicalRows && canFetchMore()) {const auto before=rowCount();fetchMore();if(rowCount()==before) break;}
    if(rowCount()!=physicalRows) return false;
    for(const auto& update:updates) if(update.kind==CachedUpdate::Insert && !QSqlTableModel::insertRows(update.row,1)) return false;
    if(rowCount()!=originalRows) return false;
    {
        const QSignalBlocker blocked(this);const QScopedValueRollback<bool> binary(binaryWriting_,true);
        for(const auto& update:updates) {
            if(update.row<0 || update.row>=rowCount()) return false;
            for(int cell=0;cell<update.columns.size();++cell) if(!setRawModelData(index(update.row,update.columns[cell]),update.values[cell],Qt::EditRole)) return false;
            dirtyRows_.insert(update.row);
        }
    }
    for(const auto& update:updates) if(update.kind==CachedUpdate::Delete) {
        if(!QSqlTableModel::removeRows(update.row,1)) return false;
        deletedRows_.insert(update.row);
    }
    if(!updates.isEmpty()) emit dataChanged(index(updates.front().row,0),index(updates.back().row,columnCount()-1),{Qt::DisplayRole,Qt::EditRole,Qt::CheckStateRole});
    return true;
}
void AccessTableModel::clearBlockHistory() {
    undoHistory_.clear();redoHistory_.clear();++historyGeneration_;
}
QVector<AccessTableModel::BlockHistory> AccessTableModel::prepareBlockHistory(const BlockHistory& history) const {
    constexpr qint64 budget=256LL*1024*1024;
    const auto cost=[&](const BlockHistory& action) {
        qint64 bytes=256+4LL*(action.deletions.size()+action.columns.size()+action.suppliedColumns.size());
        const auto valueCost=[](const QVariant& value)->qint64 {
            return 64+(value.metaType().id()==QMetaType::QString ? 2LL*value.toString().size() : value.metaType().id()==QMetaType::QByteArray ? value.toByteArray().size() : 0);
        };
        for(const auto& row:action.values) {bytes+=32;for(const auto& value:row) bytes+=valueCost(value);if(bytes>budget) return bytes;}
        for(const auto& row:action.before) {bytes+=64+4LL*row.columns.size();for(const auto& value:row.values) bytes+=valueCost(value);if(bytes>budget) return bytes;}
        for(auto it=action.dateDefaults.cbegin();it!=action.dateDefaults.cend();++it) bytes+=32+2LL*it.key().size()+valueCost(it.value());
        return bytes;
    };
    const auto newest=cost(history);
    if(newest>budget) throw VbaRuntimeError(3251,"Native range undo snapshot exceeds its memory budget");
    auto next=undoHistory_;
    if(!next.isEmpty()) {
        const auto& previous=next.back();
        const auto rows=qMax<qint64>(previous.originalRows,static_cast<qint64>(previous.firstRow)+previous.values.size())-previous.removedInserts;
        if(history.originalRows!=rows) next.clear(); // New physical fetch boundary.
    }
    next.append(history);
    while(next.size()>64) next.removeFirst();
    qint64 total=newest;int first=next.size()-1;
    while(first>0) {const auto previous=cost(next[first-1]);if(previous>budget-total) break;total+=previous;--first;}
    if(first) next.erase(next.begin(),next.begin()+first);
    return next;
}
bool AccessTableModel::canUndoBlock() const {
    if(isReadOnly() || saving_ || changing_ || undoHistory_.isEmpty()) return false;
    const auto& history=undoHistory_.back();
    return rowCount()==qMax<qint64>(history.originalRows,static_cast<qint64>(history.firstRow)+history.values.size())-history.removedInserts;
}
bool AccessTableModel::canRedoBlock() const {
    if(isReadOnly() || saving_ || changing_ || redoHistory_.isEmpty()) return false;
    const auto& history=redoHistory_.back();
    return isDirty()==!history.before.isEmpty() && rowCount()==history.originalRows;
}
bool AccessTableModel::undoBlock() {
    if(!canUndoBlock()) return rejectEdit(2046,"Keine unveränderte Bereichsaktion zum Rückgängigmachen vorhanden.");
    try {
        const auto history=undoHistory_.back();auto nextUndo=undoHistory_,nextRedo=redoHistory_;
        nextUndo.removeLast();nextRedo.append(history);const auto generation=historyGeneration_;
        const QScopedValueRollback<bool> changing(changing_,true),blockMutation(blockMutation_,true);
        if(history.skipGenerated) {
            if(!discardAppendedRows(history.originalRows)) {clearBlockHistory();return reject(3251);}
        } else if(!history.deletions.isEmpty() && history.before.isEmpty()) {
            for(const int row:history.deletions) {QSqlTableModel::revertRow(row);dirtyRows_.remove(row);deletedRows_.remove(row);}
        } else if(!restoreUpdates(history.before,history.originalRows)) {clearBlockHistory();return reject(3251);}
        if(generation!=historyGeneration_) return reject(2501);
        undoHistory_.swap(nextUndo);redoHistory_.swap(nextRedo);setLastError({});return true;
    } catch(const std::bad_alloc&) {return reject(7);}
}
bool AccessTableModel::redoBlock() {
    if(!canRedoBlock()) return rejectEdit(2046,"Keine Bereichsaktion zum Wiederherstellen vorhanden.");
    try {
        const auto history=redoHistory_.back();auto nextUndo=undoHistory_,nextRedo=redoHistory_;
        nextUndo.append(history);nextRedo.removeLast();const auto generation=historyGeneration_;
        const QScopedValueRollback<bool> replay(replayingHistory_,true);
        const bool accepted=!history.deletions.isEmpty() ? stageRecordDeletions(history.deletions)
            : applyDataBlock(history.firstRow,history.firstColumn,history.values,true,&history.dateDefaults,history.skipGenerated,history.skipGenerated ? &history.suppliedColumns : nullptr,history.columns.isEmpty() ? nullptr : &history.columns);
        if(!accepted) return false;
        if(generation!=historyGeneration_) return reject(2501);
        undoHistory_.swap(nextUndo);redoHistory_.swap(nextRedo);setLastError({});return true;
    } catch(const std::bad_alloc&) {return reject(7);}
}
QVariantList AccessTableModel::observedRowValues(int row) const {
    const auto anchor=index(row,0);
    if(!anchor.isValid() || !indexInQuery(anchor).isValid())throw VbaRuntimeError(3251,"Observed grid row unavailable");
    // Qt selectRow refreshes the per-row cache, not the original query
    // model. Preserve the committed refreshed baseline even when other
    // rows have pending inserts/deletes and row numbers move.
    for(const auto& prior:refreshedObservations_)if(prior.anchor.isValid() && prior.anchor==anchor)return prior.values;
    QVariantList observed;
    for(int column=0;column<record().count();++column) {
        const auto cell=index(row,column);if(!indexInQuery(cell).isValid())throw VbaRuntimeError(3251,"Observed grid field unavailable");
        observed.append(QSqlQueryModel::data(cell,Qt::EditRole));
    }
    return observed;
}
void AccessTableModel::rememberRefreshedRow(int row) {
    const QPersistentModelIndex anchor(index(row,0));
    refreshedObservations_.removeIf([&](const auto& entry){return !entry.anchor.isValid() || entry.anchor==anchor;});
    if(!anchor.isValid())return;
    QVariantList observed;
    for(int column=0;column<record().count();++column)observed.append(QSqlTableModel::data(index(row,column),Qt::EditRole));
    refreshedObservations_.append({anchor,std::move(observed)});
}
bool AccessTableModel::changeObservedRow(int row,const QSqlRecord* values) {
    // Bind the original raw QSqlQueryModel row, not the formatted EditRole
    // or the pending Qt cache. The complete observed tuple also provides a
    // safe single-row proof for native tables without a primary key.
    if(isReadOnly()) return reject(2448);if(metadataError_) return reject(metadataError_);
    if(hasJoinedWriteSource()) {
        if(!values)return reject(3251);
        if(!joinedWriteSourceValid()||filter()!=joinedEffectiveFilter())return reject(3420);
        const auto handle=database().driver()->handle();
        if(editStrategy()!=OnManualSubmit||!handle.isValid()||QByteArray(handle.typeName())!="sqlite3*")return reject(3251);
        auto* connection=*static_cast<sqlite3* const*>(handle.constData());
        if(!connection||sqlite3_get_autocommit(connection))return reject(3251);
    }
    if(database().driverName()!=QStringLiteral("QSQLITE") || row<0 || row>=rowCount())return reject(3251);
    const auto quote=[](QString name){return '"'+name.replace('"',"\"\"")+'"';};
    QSqlQuery scope(database());
    scope.prepare("SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE AND type IN ('table','view')");
    scope.addBindValue(tableName());if(!scope.exec()){setLastError(scope.lastError());return false;}if(scope.next())return reject(3251);
    if(scope.lastError().isValid()){setLastError(scope.lastError());return false;}scope.finish();
    scope.prepare("SELECT name FROM main.sqlite_schema WHERE name=? COLLATE NOCASE AND type='table'");
    scope.addBindValue(tableName());if(!scope.exec()){setLastError(scope.lastError());return false;}if(!scope.next())return reject(3251);
    const auto table="main."+quote(scope.value(0).toString());scope.finish();
    const auto original=record();
    if(original.isEmpty())return reject(3251);
    QStringList fields,assignments;QVariantList observed,changed,originalValues;
    try{observed=observedRowValues(row);}catch(const VbaRuntimeError& error){return reject(error.number);}
    for(int field=0;field<original.count();++field)fields.append(quote(original.fieldName(field)));
    if(values) for(int field=0;field<values->count();++field) if(values->isGenerated(field) && !generated_.contains(values->fieldName(field).toCaseFolded())) {
        if(!joinedFieldWritable(field)) {
            const auto prior=observed.value(field),proposed=values->value(field);
            if(prior.isNull()!=proposed.isNull()||(!prior.isNull()&&(prior.metaType()!=proposed.metaType()||prior!=proposed)))return reject(3164);
            continue;
        }
        if(columnType(field)=="DECIMAL_EXACT" && !decimalTypes_.contains(values->fieldName(field).toCaseFolded()))return reject(3251);
        assignments.append(quote(values->fieldName(field))+"=?");changed.append(values->value(field));
    }
    if(values && assignments.isEmpty())return reject(3251);
    QString where;
    try{where="1"+observedRecordPredicate(fields,observed,originalValues);}catch(const VbaRuntimeError& error){return reject(error.number);}
    if(hasJoinedWriteSource())where+=" AND ("+joinedEffectiveFilter()+")";
    const auto statement=(values ? "UPDATE "+table+" SET "+assignments.join(',') : "DELETE FROM "+table)+" WHERE "+where+" AND (SELECT COUNT(*) FROM "+table+" WHERE "+where+")=1";
    SqliteExecutionBudget budget(database());QSqlQuery query(database());if(!query.prepare(statement)){setLastError(query.lastError());return false;}
    for(const auto& value:changed)query.addBindValue(value);
    for(int pass=0;pass<2;++pass)for(const auto& value:originalValues)query.addBindValue(value);
    if(!query.exec()){setLastError(query.lastError());return false;}
    if(query.numRowsAffected()!=1)return reject(3197);
    query.finish();
    if(hasJoinedWriteSource()) {
        QStringList keyFields;QVariantList keyValues,keyBindings;const auto key=primaryKey();
        for(int i=0;i<key.count();++i){const int col=fieldIndex(key.fieldName(i));if(col<0||col>=observed.size()||observed[col].isNull())return reject(3251);keyFields.append(quote(key.fieldName(i)));keyValues.append(observed[col]);}
        if(keyFields.isEmpty())return reject(3251);QString keyWhere;
        try{keyWhere="1"+observedRecordPredicate(keyFields,keyValues,keyBindings);}catch(const VbaRuntimeError& error){return reject(error.number);}
        if(!query.prepare("SELECT 1 FROM "+table+" WHERE "+keyWhere+" AND ("+joinedEffectiveFilter()+")")){setLastError(query.lastError());return false;}
        for(const auto& item:keyBindings)query.addBindValue(item);
        if(!query.exec()){setLastError(query.lastError());return false;}
        if(!query.next())return rejectEdit(3251,"Datensatz muss in der verknüpften Abfrage verbleiben; Änderung zurückgesetzt.");
        query.finish();
    }
    return true;
}
bool AccessTableModel::updateRowInTable(int row,const QSqlRecord& values) {
    auto changed=values;emit beforeUpdate(row,changed);return changeObservedRow(row,&changed);
}
bool AccessTableModel::deleteRowFromTable(int row) {
    emit beforeDelete(row);return changeObservedRow(row,nullptr);
}
bool AccessTableModel::insertRowIntoTable(const QSqlRecord& row) {
    if(hasJoinedWriteSource())return reject(3251);
    insertedKey_.clear();
    auto values=row;
    bool hasValues=false;
    for(int i=0;i<values.count();++i) {
        if(generated_.contains(values.fieldName(i).toCaseFolded())) values.setGenerated(i,false);
        hasValues|=values.isGenerated(i);
    }
    const auto db=database();
    AccessCounterSqlScope counterScope(db);
    try {
        bool inserted=false;
        if(hasValues || db.driverName()!=QStringLiteral("QSQLITE")) {
            inserted=QSqlTableModel::insertRowIntoTable(values);
        } else {
            // Qt's SQLite INSERT builder has no statement for an empty field list.
            emit beforeInsert(values);
            const auto* driver=db.driver();
            const auto statement=driver->sqlStatement(QSqlDriver::InsertStatement,tableName(),values,true);
            QSqlQuery insert(db);
            if(statement.isEmpty()) inserted=insert.exec("INSERT INTO "+driver->escapeIdentifier(tableName(),QSqlDriver::TableName)+" DEFAULT VALUES");
            else if(insert.prepare(statement)) {
                for(int field=0;field<values.count();++field) if(values.isGenerated(field)) insert.addBindValue(values.value(field));
                inserted=insert.exec();
            }
            if(!inserted) setLastError(insert.lastError());
        }
        counterScope.complete(inserted);
        if(!inserted) return false;
    } catch(const VbaRuntimeError& error) {return reject(error.number);}
    // Capture actual generated keys on this connection inside the transaction.
    // SQLite restores last_insert_rowid after triggers; another connection
    // cannot change it. Never infer a key from MAX(), row order or draft text.
    const auto primary=primaryKey();
    if(db.driverName()!=QStringLiteral("QSQLITE") || primary.isEmpty()) return true;
    QString rowid;
    for(const auto& candidate:{QStringLiteral("_rowid_"),QStringLiteral("rowid"),QStringLiteral("oid")}) {
        bool shadowed=false;
        for(int field=0;field<values.count();++field) if(values.fieldName(field).compare(candidate,Qt::CaseInsensitive)==0) { shadowed=true; break; }
        if(!shadowed) { rowid=candidate; break; }
    }
    if(rowid.isEmpty()) return true;
    QStringList fields;
    for(int field=0;field<primary.count();++field) fields.push_back(db.driver()->escapeIdentifier(primary.fieldName(field),QSqlDriver::FieldName));
    QSqlQuery inserted(db);
    // Ignored inserts, WITHOUT ROWID tables and trigger-deleted rows yield no
    // bookmark; successful writes must not become failures of optional UI state.
    if(!inserted.exec("SELECT "+fields.join(',')+" FROM "+db.driver()->escapeIdentifier(tableName(),QSqlDriver::TableName)
        +" WHERE "+db.driver()->escapeIdentifier(rowid,QSqlDriver::FieldName)+"=last_insert_rowid() AND changes()=1") || !inserted.next()) return true;
    for(int field=0;field<primary.count();++field) {
        const auto value=inserted.value(field);
        if(value.isNull()) { insertedKey_.clear(); break; }
        insertedKey_.insert(primary.fieldName(field),value);
    }
    return true;
}
}
