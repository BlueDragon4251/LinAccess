#pragma once
#include <QLocale>
#include <QSqlTableModel>
#include <QMap>
#include <QSet>
#include <QVector>
#include <QPersistentModelIndex>
#include <QStringList>
#include <optional>
#include "native_table_lookup.hpp"
namespace linaccess {
class AccessTableModel final : public QSqlTableModel {
    Q_OBJECT
public:
    explicit AccessTableModel(QObject* parent,QSqlDatabase database);
    void setTable(const QString& table) override;
    bool select() override;
    void setFilter(const QString& filter) override;
    bool setJoinedWriteSource(const QString& source);
    bool hasJoinedWriteSource() const { return !joinedSource_.isEmpty(); }
    bool joinedWriteSourceValid() const;
    bool supportsJoinedOverlay() const;
    bool setJoinedOverlay(const QString& criteria);
    void clear() override;
    void revertRow(int row) override;
    bool insertRows(int row,int count,const QModelIndex& parent={}) override;
    bool removeRows(int row,int count,const QModelIndex& parent={}) override;
    bool stageRecordDeletions(const QVector<int>& rows);
    bool submitTransactionally();
    bool submitExistingRecord(int row);
    bool replaceAllWholeText(int column,const QString& search,const QString& replacement,Qt::CaseSensitivity sensitivity,int* count);
    bool replaceAllLiteralText(int column,const QString& search,const QString& replacement,int mode,Qt::CaseSensitivity sensitivity,int* count);
    bool replaceAllLiteralTextColumns(const QVector<int>& columns,const QString& search,const QString& replacement,int mode,Qt::CaseSensitivity sensitivity,int* count);
    bool hasPendingRecord(int row) const;
    bool isPendingRecordDeleted(int row) const { return deletedRows_.contains(row); }
    bool isStoredRecord(int row) const { return row>=0 && row<rowCount() && indexInQuery(index(row,0)).isValid(); }
    bool undoPendingRecord(int row);
    QMap<QString,QVariant> submittedPrimaryKey(int originalRow) const { return submittedKeys_.value(originalRow); }
    bool canSubmitCurrentRecordAlone(int row,bool allowInsert=false) const;
    bool rejectEdit(int number,const QString& message);
    bool isTextColumn(int column) const;
    bool isSearchableColumn(int column) const;
    QString fieldSqlType(int column) const;
    bool setReadOnly(bool value);
    std::optional<NativeTableLookup> lookupChoices(const QModelIndex& index) const;
    bool commitLookupChoice(const QModelIndex& index,const QVariant& key,const QStringList& witness);
    bool commitLookupText(const QModelIndex& index,const QString& text);
    bool hasOriginalShortDateMask(const QModelIndex& index) const;
    bool commitOriginalShortDateMask(const QModelIndex& index,const QString& text,const QLocale& locale,const QVariant& original);
    bool isReadOnly() const { return readOnly_ || snapshotReadOnly_; }
    bool setQueryColumnAliases(const QMap<int,QString>& aliases);
    bool setSourceSort(const QVector<QPair<int,Qt::SortOrder>>& ordering);
    QPair<int,Qt::SortOrder> nativeSortState() const { return {sortColumn_,sortOrder_}; }
    QVector<QPair<int,Qt::SortOrder>> nativeSortOrdering() const {
        if(!advancedSort_.isEmpty())return advancedSort_;
        if(!sourceSort_.isEmpty())return sourceSort_;
        return sortColumn_<0?QVector<QPair<int,Qt::SortOrder>>{}:QVector<QPair<int,Qt::SortOrder>>{{sortColumn_,sortOrder_}};
    }
    bool prepareFilterSort(const QVector<QPair<int,Qt::SortOrder>>& ordering);
    bool prepareQueryFilterSort(const QVector<QPair<int,Qt::SortOrder>>& ordering,const QVector<QPair<int,Qt::SortOrder>>& base);
    bool prepareFilterSort(int column,Qt::SortOrder order);
    void setSort(int column,Qt::SortOrder order) override;
    void sort(int column,Qt::SortOrder order=Qt::AscendingOrder) override;
    void protectNextSort() { protectSort_=true; }
    QVariant headerData(int section,Qt::Orientation orientation,int role=Qt::DisplayRole) const override;
    QVariant data(const QModelIndex& index,int role=Qt::DisplayRole) const override;
    Qt::ItemFlags flags(const QModelIndex& index) const override;
    bool setData(const QModelIndex& index,const QVariant& value,int role=Qt::EditRole) override;
    QString clipboardText(const QModelIndex& index) const;
    QString formattedText(const QModelIndex& index) const;
    bool repeatPreviousValue(const QModelIndex& target);
    bool insertExplicitDefault(const QModelIndex& target);
    bool setDataBlock(const QModelIndex& first,const QVector<QVector<QString>>& values);
    bool setDataBlock(int firstRow,int firstColumn,const QVector<QVector<QString>>& values);
    bool isPasteColumn(int column,bool binary=false) const;
    bool isGeneratedColumn(int column) const;
    bool setTypedDataBlock(int firstRow,int firstColumn,const QVector<QVector<QVariant>>& values);
    bool setDataBlock(int firstRow,const QVector<int>& columns,const QVector<QVector<QString>>& values);
    bool setTypedDataBlock(int firstRow,const QVector<int>& columns,const QVector<QVector<QVariant>>& values);
    bool setTypedRecordBlock(int firstRow,const QStringList& fields,const QVector<QVector<QVariant>>& values);
    bool canPasteOverUpdates() const;
    bool canUndoBlock() const;
    bool canRedoBlock() const;
    bool undoBlock();
    bool redoBlock();
signals:
    void editRejected(int number,const QString& message);
    void sortRestored(int column,Qt::SortOrder order);
protected:
    QString orderByClause() const override;
    bool insertRowIntoTable(const QSqlRecord& record) override;
    bool updateRowInTable(int row,const QSqlRecord& record) override;
    bool deleteRowFromTable(int row) override;
private:
    bool applyDataBlock(int firstRow,int firstColumn,const QVector<QVector<QVariant>>& values,bool typed,const QMap<QString,QVariant>* restoredDefaults=nullptr,bool skipGenerated=false,const QSet<int>* suppliedColumns=nullptr,const QVector<int>* mappedColumns=nullptr);
    void checkRecordAppend(const QVector<QVector<QVariant>>& rows,const QSet<int>& supplied,const QMap<QString,QVariant>& pendingDefaults) const;
    bool discardAppendedRows(int first);
    bool refreshTypes();
    bool changeObservedRow(int row,const QSqlRecord* values);
    void clearJoinedWriteSource();
    bool joinedFieldWritable(int column) const;
    QString joinedEffectiveFilter() const;
    QString checkedJoinedOverlay(const QString& criteria) const;
    QVariantList observedRowValues(int row) const;
    void rememberRefreshedRow(int row);
    bool setRawModelData(const QModelIndex& index,const QVariant& value,int role);
    QVariant checkedColumnInput(int column,const QVariant& input) const;
    bool reject(int number);
    QString columnType(int column) const;
    QVector<QPersistentModelIndex> rowAnchors(const QSet<int>& rows) const;
    QSet<int> anchoredRows(const QVector<QPersistentModelIndex>& anchors) const;
    QMap<QString,QString> types_,captions_,descriptions_,formats_;
    QMap<QString,int> decimalPlaces_;
    QMap<QString,QJsonObject> lookupDefinitions_;
    QMap<QString,NativeTableLookup> lookups_;
    QSet<QString> unavailableLookups_;
    QMap<QString,QPair<int,int>> decimalTypes_;
    QMap<QString,QMap<qint64,int>> attachmentCounts_;
    QMap<int,QString> queryAliases_;
    QSet<QString> generated_,nativeOwnedFields_;
    QString joinedSource_,joinedPredicate_,joinedOverlaySource_,joinedOverlayPredicate_;
    QVector<QPair<int,QString>> joinedProjection_;
    QVector<QPair<int,Qt::SortOrder>> joinedOrdering_;
    QSet<int> joinedColumns_;
    qint64 joinedSchemaVersion_{};
    int metadataError_{};
    QVector<QPair<int,Qt::SortOrder>> sourceSort_,advancedSort_;
    int sortColumn_{-1};
    Qt::SortOrder sortOrder_{Qt::AscendingOrder};
    bool protectSort_{};
    QSet<int> dirtyRows_,deletedRows_;
    QMap<QString,QVariant> insertedKey_;
    QMap<int,QMap<QString,QVariant>> submittedKeys_;
    struct RefreshedObservation {QPersistentModelIndex anchor;QVariantList values;};
    QVector<RefreshedObservation> refreshedObservations_;
    bool rawIdentityLookup_{};
    struct CachedUpdate {enum Kind {Update,Insert,Delete};int row{};Kind kind{Update};QVector<int> columns;QVector<QVariant> values;};
    QVector<CachedUpdate> captureUpdates() const;
    bool restoreUpdates(const QVector<CachedUpdate>& updates,int originalRows);
    struct BlockHistory {
        int firstRow{},firstColumn{},originalRows{},removedInserts{};bool applied{},skipGenerated{};
        QVector<int> deletions;
        QVector<QVector<QVariant>> values;QVector<int> columns;QMap<QString,QVariant> dateDefaults;QVector<CachedUpdate> before;QSet<int> suppliedColumns;
    };
    void clearBlockHistory();
    QVector<BlockHistory> prepareBlockHistory(const BlockHistory& history) const;
    QVector<BlockHistory> undoHistory_,redoHistory_;
    quint64 historyGeneration_{};
    bool replayingHistory_{};
    bool blockMutation_{};
    bool changing_{},saving_{},readOnly_{},snapshotReadOnly_{},binaryWriting_{};
};
}
