#pragma once
#include "vba_expression.hpp"
#include <QSqlDatabase>
#include <QMap>
#include <QStringList>
#include <QVariant>
#include <QVector>
#include <functional>
#include <optional>

namespace linaccess {
// SQLite-backed subset of DAO. Unsupported members throw; original MDBs are
// never opened for writing. Database must refer to the LinAccess project copy.
// Immutable literal defaults from a real main-schema table; never runs generators.
QMap<QString,QVariant> nativeTableLiteralDefaults(QSqlDatabase database,const QString& table);
// An explicitly declared, proven physical field default. An engaged Null
// differs from an absent or unsupported default. Never reserves a counter.
std::optional<QVariant> nativeTableExplicitFieldDefault(QSqlDatabase database,const QString& table,const QString& field);
// Bounded standalone native physical table clone, including stored values and allocator.
QString copyNativeTable(QSqlDatabase database,const QString& source,const QString& destination);
// Bounded Access 2003 delimited text transfer, shared by VBA/macro/GUI.
qlonglong nativeTransferText(QSqlDatabase database,const std::vector<VbaValue>& arguments);
qlonglong nativeTransferDatabase(QSqlDatabase database,const std::vector<VbaValue>& arguments);
struct ImportedQuerySourceRevision;
// Explicit, archive-preserving logical-name SELECT overlay. The caller must
// supply the source captured before editing and the exact prior owned JSON,
// or no prior JSON when activating for the first time.
QString storeImportedQueryOverlay(QSqlDatabase database,const ImportedQuerySourceRevision& expected,
    const QString& sql,const std::optional<QString>& previous={});
void restoreImportedQueryOverlay(QSqlDatabase database,const QString& name,const QString& expectedDefinition);
std::shared_ptr<VbaObject> makeDaoDatabase(QSqlDatabase database);
std::shared_ptr<VbaObject> makeDaoEngine(QSqlDatabase database);
// Isolated physical one-row DAO edit for a clean direct-table form. It
// never exposes a writable snapshot or selects another row on conflict.
std::shared_ptr<VbaObject> makeDaoFormRowEditor(QSqlDatabase database,const QString& table,qlonglong rowid,
    const QStringList& columns,const QVariantList& observed,bool allowProjection=false,
    const QString& membershipPredicate={},const QStringList& stableSortFields={},const QStringList& protectedFields={});
bool daoFormRowEditorFieldWritable(const std::shared_ptr<VbaObject>& editor,const QString& field);
QVariantList updateDaoFormRowEditor(const std::shared_ptr<VbaObject>& editor,const std::function<void(bool)>& verifyLinkedRows={});
struct DaoFormAddedRow {qlonglong rowid{};QVariantList values;};
std::shared_ptr<VbaObject> makeDaoFormRowAdder(QSqlDatabase database,const QString& table,const QStringList& columns,
    const QMap<QString,QVariant>& fixedFields={},const QString& membershipPredicate={});
DaoFormAddedRow updateDaoFormRowAdder(const std::shared_ptr<VbaObject>& editor,const QVector<QVariant>& previousIds,const std::function<void(bool)>& verifyLinkedRows={});
void deleteDaoFormRow(QSqlDatabase database,const QString& table,qlonglong rowid,const QStringList& columns,const QVariantList& observed,
    const QVector<QVariant>& loadedIds,const QVector<QVariantList>& loadedRows,
    const QString& membershipPredicate={},const QString& masterPredicate={},const std::function<void(bool)>& verifyLinkedRows={});
std::shared_ptr<VbaObject> makeDaoSnapshot(QSqlDatabase database,const QStringList& columns,
                                        const QMap<QString,QString>& types,const QVector<QVariantList>& rows,const QVector<QVariant>& ids={},
                                        const QString& physicalMetadataSource={},const QStringList& physicalMetadataFields={},
                                        std::optional<int> provenFormRecordsetType={});
void refreshDaoSnapshot(const std::shared_ptr<VbaObject>& recordset,const QStringList& columns,
                        const QMap<QString,QString>& types,const QVector<QVariantList>& rows,const QVector<QVariant>& ids,
                        const QMap<qlonglong,qlonglong>& identityChanges={});
VbaValue daoBookmarkAt(const std::shared_ptr<VbaObject>& recordset,qsizetype position);
qsizetype daoBookmarkPosition(const std::shared_ptr<VbaObject>& recordset,const VbaValue& bookmark);
}
