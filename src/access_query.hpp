#pragma once
#include <QAbstractTableModel>
#include <QStringList>
#include <QMap>
#include <QSqlDatabase>
#include <QString>
#include <QVariant>
#include <QVector>
#include <QPair>
#include <QJsonObject>
#include <optional>

namespace linaccess {
// Strict native-token comparison for guarded schema reconstruction; no SQL execution.
bool equivalentNativeSchemaSql(const QString& left,const QString& right);
bool nativeSchemaUsesIndexHints(const QString& sql);
struct AccessQueryParameter {
    QString name;
    QString type;
    QString binding;
    bool likePattern{};
    bool direct{};
    bool currencyTicks{}; // Strict table-free bare Currency-parameter projections only.
};
struct AccessCounterDeclaration {
    QString table,column;
    qint32 seed{1},increment{1};
    bool reseed{};
};
// A narrowly parsed Access 2003 index statement. It must execute through
// the DAO-owned index catalog, never through an unmanaged SQLite statement.
struct AccessManagedIndexDeclaration {
    enum class Mode { Ordinary, IgnoreNulls, DisallowNull, Primary, Drop };
    QString table,index;
    QStringList columns;
    QVector<bool> descending;
    Mode mode{Mode::Ordinary};
    bool unique{};
    bool operator==(const AccessManagedIndexDeclaration&) const=default;
};
// Checked local Access SQL table authoring. Types are DAO DataTypeEnum values.
struct AccessManagedTableDeclaration {
    struct Field {QString name;int type{},size{};bool required{},counter{};bool operator==(const Field&) const=default;};
    struct Index {QString name;QStringList columns;bool primary{},requiredOnly{};bool operator==(const Index&) const=default;};
    QString table;
    QVector<Field> fields;
    QVector<Index> indexes;
    bool operator==(const AccessManagedTableDeclaration&) const=default;
};
struct AccessManagedColumnDeclaration {
    enum class Mode { Add, Drop, Alter };
    QString table,sqlType;
    AccessManagedTableDeclaration::Field field;
    Mode mode{Mode::Add};
    bool explicitJet{};
    bool operator==(const AccessManagedColumnDeclaration&) const=default;
};
struct AccessManagedConstraintDeclaration {
    enum class Mode { Primary, Unique, Required, Foreign, Drop };
    QString table,name,parent;
    QStringList columns,parentColumns;
    Mode mode{Mode::Primary};
    bool updateCascade{},deleteCascade{};
    bool operator==(const AccessManagedConstraintDeclaration&) const=default;
};
struct AccessQueryPlan {
    QString sql;
    QString makeTable;
    QVector<AccessQueryParameter> parameters;
    int topLimit{};
    int topPercent{}; // Nonzero for TOP n PERCENT; hidden rank compares to topLimit=1.
    bool hiddenRank{};
    QString topOneSql;
    QString topOneTable;
    QString topOneColumn;
    QString rightJoinSql;
    QStringList rightJoinSources;
    QString updateTarget;
    QString updateIdentity;
    QString updateSource;
    qsizetype updateSourceOffset{};
    QVector<QString> resultTypes; // Proven projection types; empty entries are unknown.
    QString source;
    QString compiledSql;
    bool currencyContextResolved{};
    QVector<AccessCounterDeclaration> counters;
    QByteArray currencyParameterRootHash; // Original pure binding SQL, retained across wrappers.
    bool currencyParameterDerived{}; // Checked wrapper retaining a pure full-range Currency binding source.
    bool deferredDistinctRow{}; // Unqualified DISTINCTROW needs actual unique physical field ownership.
    bool deferredDecimalAction{}; // Must pass a proven physical action adapter before execution.
    int daoQueryType{-1}; // Native DAO source kind, unknown until classified by the compiler.
    std::optional<AccessManagedIndexDeclaration> managedIndex;
    std::optional<AccessManagedTableDeclaration> managedTable;
    std::optional<AccessManagedColumnDeclaration> managedColumn;
    std::optional<AccessManagedConstraintDeclaration> managedConstraint;
};
struct AccessQueryResult {
    QStringList columns;
    QVector<QVariantList> rows;
    QMap<QString,QString> types; // Only proven, unambiguous output-column types.
    QVector<QString> columnTypes; // Per-position proven UI types; preserves the DAO type contract.
    QVector<QPair<QString,QString>> fieldOrigins; // Proven main-schema physical table/field; absent entries are unknown.
};
AccessQueryResult executeAccessQueryPlan(QSqlDatabase db, const AccessQueryPlan& plan,
                                       const QMap<QString,QVariant>& bindings);
// Schema only: prepare without stepping records or evaluating user expressions.
QStringList accessQueryColumns(QSqlDatabase db,const AccessQueryPlan& plan,QVector<QString>* columnTypes=nullptr,QVector<QPair<QString,QString>>* fieldOrigins=nullptr);
class AccessQueryModel final : public QAbstractTableModel {
public:
    explicit AccessQueryModel(QObject* parent = nullptr) : QAbstractTableModel(parent) {}
    void execute(QSqlDatabase db, const QString& source, const QMap<QString,QVariant>& parameters = {});
    void executeFiltered(QSqlDatabase db,const QString& source,const QMap<QString,QVariant>& parameters,const QString& criteria);
    void executeFilteredSorted(QSqlDatabase db,const QString& source,const QMap<QString,QVariant>& parameters,const QString& criteria,const QString& orderBy);
    int rowCount(const QModelIndex& parent = {}) const override { return parent.isValid() ? 0 : result_.rows.size(); }
    int columnCount(const QModelIndex& parent = {}) const override { return parent.isValid() ? 0 : result_.columns.size(); }
    QVariant data(const QModelIndex& index, int role = Qt::DisplayRole) const override;
    QString clipboardText(const QModelIndex& index) const;
    QString fieldSqlType(int column) const;
    QVariant headerData(int section, Qt::Orientation orientation, int role = Qt::DisplayRole) const override;
private:
    AccessQueryResult result_;
};
// Jet ANSI-89 strings, named PARAMETERS and basic LIKE patterns. Unsupported
// grammar remains an explicit error; this is not a complete Jet SQL translator.
QString accessLikePattern(const QString& value);
// Lexically observed direct SELECT sources only; nullopt means an unproven
// statement shape. Never prepares or evaluates projections, criteria or VBA.
std::optional<QStringList> nativeSelectSourceReferences(const QString& source);
// Checked single predicate compiled through the Jet adapter, without extra clauses.
QString accessWhereClause(const QString& criteria);
// Recover a checked original Jet WHERE from a complete same-table saved filter.
QString checkedAccessNamedFilter(QSqlDatabase db,const QString& source,const QString& expectedTable);
// Bounded scalar domain expression; no clauses, aggregates or unregistered calls.
QString accessScalarDomainExpression(const QString& expression,bool deterministicOnly=false);
QString accessVisualQueryScalarExpression(const QString& expression);
AccessQueryPlan compileAccessQuery(const QString& source);
// Internal generated CREATE TABLE only; preserves checked physical column
// definitions and never routes them back into the public Access DDL parser.
AccessQueryPlan compileNativePhysicalTableDefinition(const QString& source);
// Bounded direct, token-matched Forms reference to an explicit Text bind.
// The caller must separately prove the original DAO parameter identity.
std::optional<AccessQueryPlan> compileDirectFormParameter(const QString& source,const QString& parameterName);
struct AccessSavedProjection {QString relation;QStringList columns;bool groupAll{};};
// A narrow projection of one named saved query, not arbitrary SQL expansion.
std::optional<AccessSavedProjection> directSavedProjection(const QString& source);
// Read-only totals source; caller must refresh/execute the source. A nonempty
// column and displayType witness a single typed aggregate display only.
struct AccessReadOnlyTotals {QString column,displayType;};
std::optional<AccessReadOnlyTotals> readOnlyTotalsFormSource(QSqlDatabase db,const QString& source);
AccessQueryPlan bindSavedProjection(QSqlDatabase db,const AccessSavedProjection& projection,const AccessQueryPlan& inner);
// Explicitly bind one proven missing field of a nonparameterized original saved SELECT.
AccessQueryPlan bindMissingSavedProjection(QSqlDatabase db,const AccessSavedProjection& projection,const AccessQueryPlan& inner,const QString& missingField);
// Bounded original DISTINCTROW wrapper comparing its declared VALUE parameter
// with one missing field from a direct saved projection.
struct AccessMissingProjectionFilter {AccessSavedProjection projection;QString parameter,missing,alias;};
std::optional<AccessMissingProjectionFilter> directMissingProjectionFilter(const QString& source);
AccessQueryPlan bindMissingProjectionFilter(const AccessMissingProjectionFilter& filter,const AccessQueryPlan& boundProjection,const AccessQueryPlan& original);
// Bind an already-known native recordset schema; no result-value type inference.
AccessQueryPlan compileAccessFindCriteria(const QString& criteria,const QMap<QString,QString>& fieldTypes);
// Resolves compiled action metadata against the live writable destination.
QString accessActionSql(QSqlDatabase db,const AccessQueryPlan& plan);
struct AccessSavedNumericProjection {
    QString name,sql;
    QStringList sourceColumns;
    QVector<QString> fields,storageTypes; // Direct outer projection; proven ordinary numeric input units.
    QVector<QPair<QString,QString>> physicalOrigins; // Lexical and prepared main storage agreement (requires receipt validation).
};
struct AccessMakeTableSource {
    QString sql;
    QStringList columns;
    QVector<QString> types;
    QVector<QPair<QString,QString>> directOrigins; // Lexically direct projection plus matching SQLite origin.
    QVector<QPair<int,int>> decimalShapes; // Empty unless an exact Decimal output requires explicit storage.
    std::optional<AccessSavedNumericProjection> savedNumeric;
};
// Refresh only named sources of a bounded make-table before its action savepoint.
void refreshAccessMakeTableViews(QSqlDatabase db,const AccessQueryPlan& plan);
// Recover the SELECT source and check the provenance of any exact Decimal outputs.
AccessMakeTableSource accessMakeTableSource(QSqlDatabase db,const AccessQueryPlan& plan);
AccessQueryPlan filterAccessQueryPlan(QSqlDatabase db,const AccessQueryPlan& source,const QString& criteria);
QString accessOrderByClause(const QString& orderBy,const QStringList& columns,const QString& tableQualifier={},QStringList* selectedFields=nullptr);
// Only a directly named, unshadowed physical source with the complete
// same output names may qualify an outer OrderBy field.
QString accessDirectOrderQualifier(QSqlDatabase db,const QString& source,const QStringList& columns);
AccessQueryPlan sortAccessQueryPlan(QSqlDatabase db,const AccessQueryPlan& source,const QString& orderBy,const QString& directSource={});
// Exact archive identity, read independently of the active query catalog.
struct ImportedQuerySourceRevision {
    qint64 id=0;
    QString name,sourceSha,sql;
    QByteArray bytesHash;
    bool operator==(const ImportedQuerySourceRevision&) const=default;
};
std::optional<ImportedQuerySourceRevision> importedQuerySourceRevision(QSqlDatabase db,const QString& name);
bool matchesImportedQueryOverlay(QSqlDatabase db,const QString& name,const QJsonObject& definition);
int installAccessQueryViews(QSqlDatabase db, bool freshConnection = false);
QString accessQuerySource(QSqlDatabase db, const QString& name,QString* canonical=nullptr,bool* owned=nullptr,bool allowEmpty=false);
// Editable keyed single-table sources. Explicit field projections require an output mapping.
struct AccessQueryColumn {int column;QString alias;};
QString editableAccessQueryTable(QSqlDatabase db,const QString& source,QString* filter=nullptr,QVector<QPair<int,Qt::SortOrder>>* sort=nullptr,QVector<AccessQueryColumn>* projection=nullptr,const QMap<QString,QVariant>* formParameters=nullptr);
QMap<QString,QVariant> bindAccessQueryParameters(const AccessQueryPlan& plan,
                                                const QMap<QString,QVariant>& values);
}
