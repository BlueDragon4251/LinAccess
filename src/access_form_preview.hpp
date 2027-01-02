#pragma once

#include "access_form_import.hpp"
#include "vba_runtime.hpp"
#include "vba_expression.hpp"
#include "native_form_controls.hpp"
#include "native_conditional_format.hpp"

#include <QDialog>
#include <QMap>
#include <QPointer>
#include <QSet>
#include <QSqlDatabase>
#include <QVariant>
#include <QVector>

#include <optional>
#include <functional>

namespace linaccess { struct NativePrintOutArguments; class NativeConditionalStore; }
class QComboBox;
class QColor;
class QTimer;
class QLabel;
class QWidget;
class QCloseEvent;
class QToolBar;
class QVBoxLayout;
class QPrinter;
class QAction;
class QLineEdit;
class QCheckBox;
class QKeyEvent;
class QHBoxLayout;
class QTableView;
class QJsonObject;

namespace linaccess {
struct NativeDocumentParameters {QString source;QMap<QString,QVariant> values;};
struct NativeGoToRecordArguments {
    int type=-1;
    QString name;
    int action=1;
    int offset=1;
};
// Callers resolve scalar defaults before routing the request.
NativeGoToRecordArguments nativeGoToRecordArguments(const std::vector<VbaValue>& values);
}

// Renders controls from Access 2003 SaveAsText instead of placing them in an
// unrelated auto-generated QFormLayout. Only supported VBA handlers can run.
class AccessFormPreview final : public QDialog {
public:
    AccessFormPreview(QString formName, const QByteArray& source,
                      const QByteArray& vbaSource, QSqlDatabase database,
                      QWidget* parent = nullptr,bool embedded=false,QString whereCondition={},std::optional<QString> openArgs={},int windowMode=0,int dataMode=-1,std::optional<QString> recordSourceOverride={},std::optional<linaccess::NativeDocumentParameters> recordParameters={},std::function<void()> reportParameterPromptGuard={},std::optional<linaccess::NativeLinkedSubform> linkedSubform={},QString namedDocumentFilter={},int requestedFormView=-1);
    // Trusted native report designer preview: exact current validated draft,
    // not a saved catalog revision and not an imported reference.
    AccessFormPreview(QString formName,const QByteArray& source,const QByteArray& vbaSource,QSqlDatabase database,
                      QWidget* parent,bool embedded,QString whereCondition,std::optional<QString> openArgs,int windowMode,int dataMode,std::optional<QString> recordSourceOverride,std::optional<linaccess::NativeDocumentParameters> recordParameters,std::function<void()> reportParameterPromptGuard,std::optional<linaccess::NativeLinkedSubform> linkedSubform,QString namedDocumentFilter,int requestedFormView,const QByteArray& nativeReportDraftProof);

    linaccess::VbaExecutionResult executeProcedure(const QString& name,std::vector<linaccess::VbaValue>& arguments);
    bool exportLayoutPdf(const QString& path);
    bool exportReportPdf(const QString& path);
    void verifyPreparedReportSource() const;
    std::optional<linaccess::VbaExecutionResult> eventResult(const QString& property) const {
        const auto found = eventResults_.constFind(property.toCaseFolded());
        return found==eventResults_.cend() ? std::nullopt : std::optional<linaccess::VbaExecutionResult>(*found);
    }
    int renderedControls() const { return renderedControls_; }
    QString documentName() const { return formName_; }
    linaccess::AccessDocumentKind documentKind() const { return layout_.kind; }
    bool isPopupDocument() const { return layout_.popup; }
    bool hasDataSource() const { return dataSourceAvailable_; }
    int dataSourceErrorNumber() const { return dataSourceErrorNumber_; }
    bool cancelledByOpen() const { return openCancelled_; }
    bool hasUnsavedChanges() const { return dirty_; }
    bool canSwitchFormView(int view) const;
    bool canChangeFormDatasheetPresentation() const;
    AccessFormPreview* focusedReadOnlyDatasheetChild(QWidget* focus) const;
    bool canRunFormDatasheetEditCommand(int command) const;
    void runFormDatasheetEditCommand(int command);
    bool canRunFormTextFilterCommand(int command,QLineEdit* editor) const;
    void runFormTextFilterCommand(int command,QLineEdit* editor);
    bool canRunFormTextRecordCommand(int command,QLineEdit* editor) const;
    void runFormTextRecordCommand(int command,QLineEdit* editor);
    QLineEdit* clipboardTextEditor(QWidget* candidate) const;
    bool canRunFormTextEditCommand(int command,QLineEdit* editor) const;
    void runFormTextEditCommand(int command,QLineEdit* editor);
    bool canRunFormDatasheetFormatCommand(int command) const;
    void runFormDatasheetFormatCommand(int command);
    bool canSaveFormDatasheetLayout() const;
    void saveFormDatasheetLayout();
    QString selectedFormDatasheetColumn() const;
    QStringList restorableFormDatasheetColumns() const;
    void switchFormView(int view);
    static bool projectIsClosing(const QSqlDatabase& database);
    static bool closeProjectDocuments(const QSqlDatabase& database);
    static bool closeApplicationDocuments();
    static void quitApplication();
    static void activateDatabaseWindow(QSqlDatabase database,QWidget* window);
    static bool databaseWindowActive(QWidget* window=nullptr);
    static QVector<QPointer<AccessFormPreview>> projectDocuments(const QSqlDatabase& database);
    static bool projectObjectLoaded(const QSqlDatabase& database,linaccess::AccessDocumentKind kind,const QString& name);
    static void navigateDataRecord(QSqlDatabase database,QWidget* context,
        const linaccess::NativeGoToRecordArguments& request,AccessFormPreview* caller=nullptr);
    static bool activateProjectDocument(QSqlDatabase database,QWidget* projectWindow,AccessFormPreview* target);
    static void cycleProjectDocuments(QSqlDatabase database,QWidget* projectWindow,bool backwards,AccessFormPreview* current=nullptr);
    static AccessFormPreview* showDocument(linaccess::AccessDocumentKind kind,QString name,
        const QByteArray& source,const QByteArray& vba,QSqlDatabase database,QWidget* projectOwner=nullptr,
        std::optional<QString> recordSourceOverride={},std::function<void()> parameterPromptGuard={});
    void accept() override;
    void reject() override;

private:
    QString controlMemberName(const QString& name) const;
    QString controlEventPrefix(const QString& name) const;
    std::shared_ptr<linaccess::VbaObject> recordsetSnapshot();
    void beginLiveRecordsetEdit();
    std::shared_ptr<linaccess::VbaObject> makeRecordsetRowEditorAt(int position) const;
    std::shared_ptr<linaccess::VbaObject> makeRecordsetRowAdder() const;
    QString linkedRecordsetMasterPredicate() const;
    void beginLiveRecordsetAdd();
    std::shared_ptr<linaccess::VbaObject> checkedLiveRecordsetEditor();
    void updateLiveRecordsetEdit();
    void cancelLiveRecordsetEdit();
    void deleteLiveRecordsetCurrent();
    bool dataEntryRecordsetSourceEligible() const;
    QString entryFilterMembershipPredicate() const;
    void verifyEntryFilterMembership(std::optional<qlonglong> deleted={}) const;
    bool directRecordsetScopeEligible() const;
    void verifyDirectRecordsetScope(std::optional<qlonglong> changed={},std::optional<qlonglong> deleted={},
        QMap<qlonglong,QVariantList>* beforeRows=nullptr) const;
    QVector<QVariant> recordsetPreviousIds() const;
    void checkLiveRecordsetEditSource(bool adding=false,bool queryEdit=false,bool independentEntryCursor=false) const;
    void verifyLiveLinkedChildObservations(const QSet<QString>& emptiedTables={}) const;
    QVector<int> liveRecordsetPhysicalOrder() const;
    linaccess::VbaValue evalExpression(std::string_view expression);
    static bool supportsControlFont(const linaccess::AccessVisualControl& control);
    void applyControlFont(QWidget* widget,const linaccess::AccessVisualControl& control);
    static QColor resolveOleColor(qint32 color);
    static void applyForeColor(QWidget* widget,const linaccess::AccessVisualControl& control);
    static void applyControlBackground(QWidget* widget,const linaccess::AccessVisualControl& control);
    static bool supportsTextAlignment(const linaccess::AccessVisualControl& control);
    static void applyTextAlignment(QWidget* widget,const linaccess::AccessVisualControl& control);
    static void applyControlTipText(QWidget* widget,const QString& text);
    void refreshTextAlignments();
    void refreshTextAlignments(bool completedCalculation);
    linaccess::NativeConditionalStore* conditionalStore(bool create) const;
    void recoverNativeConditionalFormats(const QByteArray& source);
    void recoverAuthoredConditionalFormats();
    std::shared_ptr<linaccess::NativeConditionalCollection> makeConditionalCollection(const QString& key,const std::vector<linaccess::NativeConditionalRule>& rules) const;
    std::shared_ptr<linaccess::NativeConditionalCollection> nativeConditionalCollection(const QString& name);
    void refreshConditionalFormats();
    void refreshConditionalFormats(bool allowCalculated);
    linaccess::NativeConditionalStyle nativeConditionalBaseStyle(const QString& name) const;
    linaccess::VbaValue nativeConditionalOperand(const QString& target,const linaccess::NativeConditionalRule& rule) const;

    void buildControls(QWidget* canvas);
    struct ReadOnlySortAnchor {QString field;qlonglong key{};};
    bool loadRecords(const std::optional<ReadOnlySortAnchor>& anchor=std::nullopt);
    void buildFormDatasheet(QHBoxLayout* body);
    void buildContinuousForm(QHBoxLayout* body);
    bool canRenderContinuousForm() const;
    bool continuousFormEditableCurrent() const;
    void positionContinuousEditors();
    void refreshContinuousForm();
    void syncContinuousFormSelection();
    void finishFormDatasheetHeaderGesture(QTableView* grid,const QVariantMap& gesture);
    void updateFormDatasheetHeaderInteraction();
    bool formDatasheetEditableCurrent() const;
    int formDatasheetControlIndex(const QString& name) const;
    linaccess::VbaValue formDatasheetColumnProperty(const QString& name,const QString& property) const;
    linaccess::VbaValue formDatasheetRowHeight() const;
    void setSingleFormExtent(const QString& section,int twips);
    void setFormDatasheetRowHeight(const linaccess::VbaValue& value);
    void commitOwnedFormDatasheetLayout(const QString& revision,const QJsonObject& proposal);
    void setFormDatasheetColumnProperty(const QString& name,const QString& property,const linaccess::VbaValue& value);
    void commitFormDatasheetColumns(linaccess::AccessFormLayout candidate,const QString& selected);
    void setFormDatasheetColumnVisibility(const QMap<QString,bool>& visible);
    void refreshFormDatasheet();
    void syncFormDatasheetSelection();
    void positionFormDatasheetLookupEditor();
    void refreshExistingRecords(bool currentOnly=false);
    void setFilterState(const QString& filter,bool enabled,const std::function<void()>& afterSaveProof={},
        const std::optional<ReadOnlySortAnchor>& anchor=std::nullopt);
    void applyUserFilterPolicy();
    void setDataEntryState(bool enabled);
    void setRecordsetTypeState(int mode);
    void setAdditionPolicy(bool enabled);
    void setOrderState(const QString& orderBy,bool enabled,const std::optional<ReadOnlySortAnchor>& anchor=std::nullopt);
    void setRecordSourceState(const QString& source);
    void setTextControlSourceState(const QString& name,const QString& source);
    void loadBoundControl(const linaccess::AccessVisualControl& control);
    void loadRecord();
    static bool supportsControlDefault(const linaccess::AccessVisualControl& control);
    void initializeControlDefaults(bool unbound);
    bool saveRecord();
    bool saveOwnRecord();
    void checkPhysicalRecordSource(bool forceLinkedDaoProof=false) const;
    void checkQueryVisibleRow(const QVariant& id) const;
    QString physicalRowIdentity() const;
    QSet<QString> protectedFormFields() const;
    QString physicalFormField(const QString& visible) const;
    QVariant boundFieldSqlValue(const linaccess::VbaValue& value,const QString& field,const QString& type) const;
    void setTimerInterval(int interval);
    void applyFormNavigationChrome();
    void updateRecordMarker();
    void navigateFormRecord(int action,int offset);
    void selectCurrentRecordForCommand();
    void selectAllFormRecordsForCommand();
    void deleteCurrentRecord();
    void copyCurrentRecord();
    int editFormTextSelection(int command,QLineEdit* editor);
    int cutFocusedFormText();
    int pasteCurrentFormRectangle(bool menuTarget=false);
    void pasteAppendRecord();
    void clearRecordSelection();
    linaccess::VbaExecutionResult runHandler(const QString& handler);
    linaccess::VbaExecutionResult runBoundEvent(const QString& binding,const QString& handler,std::vector<linaccess::VbaValue>* arguments=nullptr);
    linaccess::VbaExecutionResult runControlBinding(const QString& control,const QString& event,const QString& binding);
    bool eventFilter(QObject* watched,QEvent* event) override;
    linaccess::VbaExecutionResult formEvent(const QString& property,const QString& handler);
    void markDirty(const QString& control,bool userEdit=false);
    bool dispatchBufferedTextDirty(const QString& control,QWidget* widget);
    void dispatchControlFocusTransition(QWidget* oldWidget,QWidget* newWidget);
    QString controlFocusOwner(QWidget* widget) const;
    bool permitControlExit(QWidget* oldWidget,QWidget* targetWidget);
    bool focusControlWithEvents(QWidget* oldWidget,QWidget* targetWidget,Qt::FocusReason reason);
    static void configureComboAutoExpand(QComboBox* combo,bool enabled);
    bool prepareComboAutoExpandInput(QObject* watched,const QKeyEvent* key);
    static bool supportsControlFocusEvents(const linaccess::AccessVisualControl& control);
    void applyControlStates();
    bool flatTabScope() const;
    bool advanceTabFocus(bool next);
    bool commitControl(const QString& control);
    bool commitControls();
    bool zoomFocusedText();
    void openFindDialog(bool menuTarget=false,QLineEdit* normalEditor=nullptr);
    void openReplaceDialog(QLineEdit* normalEditor=nullptr);
    std::optional<ReadOnlySortAnchor> readOnlyQuerySortAnchor() const;
    QString currentFormDatasheetSortField() const;
    bool supportsFormDatasheetFilterCommand() const;
    QString currentFormDatasheetFilterCriterion(bool exclude=false) const;
    void runFormDatasheetFilterCommand(int command);
    QPair<bool,bool> savedFormFilterSortState() const;
    void changeFormDatasheetFilterSort(bool filterEnabled,bool sortEnabled,bool preserveAnchor,QLineEdit* normalEditor=nullptr,const std::optional<QString>& replacementFilter={},const std::optional<QString>& replacementOrder={});
    bool canRunFormAdvancedCriteria() const;
    void runFormAdvancedCriteria(QLineEdit* normalEditor);
    int normalFormSearchColumn(QLineEdit* editor) const;
    QVariantMap normalFormSearchContext(QLineEdit* editor) const;
    int normalFormRecordColumn(QLineEdit* editor) const;
    int normalFormFilterColumn(QLineEdit* editor) const;
    QString normalFormSelectionFilterCriterion(QLineEdit* editor,bool exclude) const;
    QVariantMap datasheetUserFilterContext(QTableView* grid) const;
    QString prepareUserFilterEvent(const QString& proposed,int applyType,const std::function<QVariantMap()>& capture);
    void runUserFilterEventCommand(int command,const QString& proposed,const std::function<QVariantMap()>& capture,QLineEdit* normalEditor=nullptr);
    void sortCurrentFormDatasheet(bool descending);
    QString findNextRecord(QString text,QString field,int mode,bool caseSensitive,int origin=0,bool requireValidation=false,int direction=2,std::optional<linaccess::VbaValue> value={},bool formatted=false,QString formatControl={},bool wildcards=false,QStringList allowedFields={});
    void repeatFind(bool requireValidation=false);
    void selectRecord(int target);
    void selectRecordImpl(int target,const linaccess::VbaValue* bookmark);
    void selectStoredBookmark(const linaccess::VbaValue& bookmark);
    bool prepareClose();
    void setDocumentVisible(bool visible);
    static bool closeDocuments(const QVector<AccessFormPreview*>& roots,AccessFormPreview* closingRoot=nullptr);
    bool event(QEvent* event) override;
    void dispatchFormResize();
    void activateDocument();
    void initialCurrent();
    void closeEvent(QCloseEvent* event) override;
    void keyPressEvent(QKeyEvent* event) override;
    void keyReleaseEvent(QKeyEvent* event) override;
    bool dispatchKeyboardEvent(QObject* watched,QKeyEvent* event);
    bool ownsKeyboardFocus() const;
    bool handleDocumentKey(QKeyEvent* event);
    bool applyFormFieldShortcut(QLineEdit* line,bool insertFieldDefault,bool sheetCell,bool rollbackOnRejected=false);
    void rememberControlEdit(QObject* watched);
    bool undoFormEdit();
    void undoKeyboardEdit();
    bool undoControlEdit(const QString& name);
    void updateDirtyFromRecord();
    void openOtherForm(const QString& name,const QString& where={},std::optional<QString> openArgs={},int windowMode=0,int dataMode=-1,const QString& namedDocumentFilter={},int requestedFormView=0);
    void openOtherDocument(linaccess::AccessDocumentKind kind,const QString& name,const QString& where,std::optional<QString> openArgs={},int windowMode=0,int dataMode=-1,bool printReport=false,const QString& namedDocumentFilter={},int requestedFormView=-1);
    void closeOtherDocument(int type,const std::optional<QString>& name,int save);
    std::optional<linaccess::VbaValue> getModuleMember(std::string_view name,bool publicOnly,std::vector<linaccess::VbaValue> arguments={});
    std::optional<linaccess::VbaValue> invokeModuleProperty(std::string_view name,linaccess::VbaPropertyAccess access,std::vector<linaccess::VbaValue> arguments,bool publicOnly);
    bool setModuleMember(std::string_view name,const linaccess::VbaValue& value,bool publicOnly,bool reference=false);
    std::optional<std::string> getField(std::string_view name) const;
    void ensureWritableControl(std::string_view name) const;
    void setField(std::string_view name, std::optional<std::string> value);
    linaccess::VbaValue getFieldValue(std::string_view name) const;
    linaccess::VbaValue calculatedControlValue(const QString& name) const;
    void refreshCalculatedControls();
    void refreshFormattedControl(const QString& name);
    void displayFormattedControl(QWidget* widget,const QString& name,const linaccess::VbaValue& value,const QString& raw) const;
    linaccess::VbaValue controlColumnValue(const QString& name,const std::vector<linaccess::VbaValue>& arguments);
    void setFieldValue(std::string_view name,const linaccess::VbaValue& value,bool initializingDefault=false);
    void setRecordFieldValue(const QString& name,const linaccess::VbaValue& value);
    friend class PreviewVbaHost;
    friend void connectPreviewSqlObjects(QSqlDatabase db);
    friend std::shared_ptr<linaccess::VbaObject> makePreviewFormObject(AccessFormPreview&);
    friend std::shared_ptr<linaccess::VbaObject> makePreviewReportsObject(AccessFormPreview&);
    friend std::shared_ptr<linaccess::VbaObject> makePreviewFormsObject(AccessFormPreview&);
    friend std::shared_ptr<linaccess::VbaObject> makePreviewControlsObject(AccessFormPreview&);
    friend std::shared_ptr<linaccess::VbaObject> makePreviewControlObject(AccessFormPreview&,const QString&);
    friend class PreviewApplicationObject;
    friend class PreviewDoCmdObject;
    friend class PreviewScreenObject;
    friend class PreviewCommandBarsObject;
    friend class PreviewCommandBarObject;
    friend class PreviewCommandControlsObject;
    friend class PreviewCommandControlObject;
    friend std::shared_ptr<linaccess::VbaObject> makePreviewCommandControlObject(AccessFormPreview&,QAction*);
    friend std::shared_ptr<linaccess::VbaObject> makePreviewApplicationObject(AccessFormPreview&);
    friend std::shared_ptr<linaccess::VbaObject> makePreviewCommandBarObject(AccessFormPreview&,QWidget*);
    friend class PreviewObjectBase;
    friend class PreviewFormObject;
    friend class PreviewSectionObject;
    friend class PreviewReportGroupObject;
    friend class PreviewRecordsetObject;
    friend class PreviewWritableCloneObject;
    friend class PreviewRecordFieldObject;
    friend class PreviewFormsObject;
    friend class PreviewControlsObject;
    friend class PreviewControlObject;
    friend class PreviewItemsSelectedObject;
    friend class PreviewFormatConditionsObject;
    friend class PreviewFormatConditionObject;
    bool requeryFocusedListControl();
    struct ValueListMutation {int index;bool adding,headingOnly;};
    std::optional<QList<QVariant>> linkedMasterTuple(const linaccess::NativeLinkedSubform& link) const;
    bool syncUnboundTextLinkedChildren(const QString& masterName);
    void requeryControl(std::string_view name,std::optional<ValueListMutation> mutation={});
    void endRowSourceCallback(const QString& name);
    void endRowSourceCallbacks();

    std::weak_ptr<linaccess::VbaObject> formObject_, formsObject_, reportsObject_, controlsObject_;
    QMap<QString,std::weak_ptr<linaccess::VbaObject>> controlObjects_,sectionObjects_;
    QMap<int,std::weak_ptr<linaccess::VbaObject>> reportGroupObjects_;
    std::unordered_map<std::string,std::shared_ptr<linaccess::VbaModuleState>> moduleStates_;
    std::weak_ptr<linaccess::VbaObject> applicationObject_,doCmdObject_,screenObject_;
    QMap<QWidget*,std::weak_ptr<linaccess::VbaObject>> commandBarObjects_;
    QMap<QAction*,std::weak_ptr<linaccess::VbaObject>> commandControlObjects_;
    QToolBar* printToolbar_{};
    bool printingDocument_{};
    void printCurrentDocument();
    void showDocumentPrintDialog(bool asCommand=false,const linaccess::NativePrintOutArguments* options=nullptr);
    void printReportDirect(const linaccess::NativePrintOutArguments* options=nullptr);
    void buildPrintToolbar(QVBoxLayout* layout);
    bool renderLayout(QPrinter& printer);
    bool renderReport(QPrinter& printer);
    void buildReportPageView(QVBoxLayout* layout,QWidget* layoutView);
    void refreshReportPageView();
    bool writePdf(const QString& path,bool report,const QPrinter* settings=nullptr);
    QMap<QString,linaccess::VbaExecutionResult> eventResults_;
    QString formName_;
    std::optional<QString> openArgs_;
    QString vba_;
    linaccess::AccessFormLayout layout_;
    QSqlDatabase db_;
    std::optional<linaccess::NativeDocumentParameters> recordParameters_;
    std::optional<linaccess::NativeLinkedSubform> linkedSubform_;
    std::optional<QList<QVariant>> linkedValue_;
    bool reportManualParameters_{};
    // Opening VBA and report parameter selection can still change a source
    // or saved query. Hold values until the initial load/Open boundary,
    // never a wrapper callback.
    struct DocumentNamedFilterProof {
        QString recordSource,recordSql,target,name,source,predicate,filter;
        qint64 schemaVersion{};
        bool fromCaller{};
    };
    QString checkedDocumentNamedFilterTarget(QString* recordSql=nullptr) const;
    DocumentNamedFilterProof prepareDocumentNamedFilter(const QString& named,const QString& criteria,bool fromCaller) const;
    void verifyPendingNamedFilter() const;
    std::optional<DocumentNamedFilterProof> pendingNamedFilter_;
    QString loadedReportSourceSql_;
    quint64 windowSequence_{};
    QComboBox* recordSelector_{};
    QPointer<QDialog> findDialog_;
    struct FindState { QString text,field,formatControl; int mode{-1},direction{2}; bool sensitive{},advance{},formatted{},wildcards{}; std::optional<linaccess::VbaValue> value; } findState_;
    QTimer* formTimer_{};
    bool timerDispatching_{};
    QSize lastFormResizeSize_;
    QLineEdit* filterEditor_{};
    QCheckBox* filterToggle_{};
    QString filter_;
    bool filterOn_{};
    QString orderBy_;
    bool orderByOn_{},changingOrder_{};
    bool changingFilter_{},changingRecordSource_{},changingControlSource_{};
    bool changingDataEntry_{};
    QSet<qlonglong> dataEntryRows_;
    QString dataEntryQuerySql_,dataEntryQueryTable_;
    qint64 dataEntryQuerySchemaVersion_{-1};
    QLabel* status_{};
    QMap<QString,QPointer<QWidget>> controls_;
    QMap<QString,std::function<void()>> rowSourceCallbackEnds_;
    QSet<QString> rowSourceCallbackBusy_;
    QMap<QString,QPointer<AccessFormPreview>> subforms_;
    QMap<QString,int> subformErrors_;
    mutable QSet<QString> calculatingControls_;
    mutable QMap<QString,std::shared_ptr<linaccess::VbaValue>> calculatedValues_;
    mutable QMap<QString,std::shared_ptr<linaccess::VbaValue>> formattedControlValues_;
    QMap<QString,std::shared_ptr<linaccess::VbaValue>> reportAggregateValues_;
    QMap<QString,QVector<std::shared_ptr<linaccess::VbaValue>>> reportRunningValues_;
    bool reportAggregateCaching_{};
    std::optional<QPair<int,int>> reportGroupRange_;
    int reportPrintPage_{},reportPrintPages_{};
    QPointer<QWidget> reportPageView_;
    int dataSourceErrorNumber_{};
    QStringList dataColumns_;
    QMap<QString,QString> dataTypes_;
    QVector<QString> dataColumnTypes_; // Prepared source metadata, separate from runtime coercion types.
    QMap<QString,QVariant> tableLiteralDefaults_;
    QMap<QString,QVariant> recordFieldEdits_;
    QVector<QVariantList> recordRows_;
    QVector<QVariant> rowIds_;
    std::shared_ptr<linaccess::VbaObject> recordsetSnapshot_;
    std::shared_ptr<linaccess::VbaObject> formRecordsetEditor_,formRecordsetEditSnapshot_;
    int formRecordsetEditIndex_{};bool formRecordsetAdding_{};
    std::weak_ptr<linaccess::VbaObject> formRecordsetLastModifiedSnapshot_;
    std::optional<linaccess::VbaValue> formRecordsetLastModified_;
    std::optional<int> formRecordsetDeletedOrdinal_;
    std::weak_ptr<linaccess::VbaObject> formRecordsetNoMatch_;
    int renderedControls_{};
    bool dataSourceAvailable_{};
    bool loadedTotalsSource_{};
    bool directTable_{};
    // Runtime-only lane for a checked flat partial datasheet query.
    bool partialDatasheetQuery_{};
    // Runtime opening presentation, distinct from the saved DefaultView.
    int openingFormView_{};
    bool explicitDatasheetView_{};
    QString recordIdentity_,physicalFormTable_,queryWriteSql_,queryWritePredicate_,queryWriteOrdering_;
    QStringList queryWritePhysicalFields_,queryWriteVisibleFields_;
    QString queryWriteVisibleSql_,queryWriteIdentityAlias_;
    QString entryFilterSql_,entryFilterIdentityAlias_,entryFilterPhysicalPredicate_;
    QString directRecordsetScopeSql_;
    qint64 queryWriteSchemaVersion_{};
    qint64 loadedPhysicalSchemaVersion_{-1};
    bool refreshingRecords_{};
    bool openCancelled_{};
    bool opened_{};
    bool hasActivated_{};
    bool nativeActivationPending_{};
    bool initialCurrentDeferred_{};
    bool initialCurrentDispatched_{};
    bool closed_{};
    bool closing_{};
    bool vbaCloseMayAbortBlankDraft_{};
    bool dirty_{};
    quint64 recordWriteSequence_{};
    bool insertionStarted_{};
    bool insertionEventRunning_{};
    bool loading_{};
    bool saving_{};
    bool formDataErrorDispatch_{};
    bool recordCommandRunning_{};
    bool findingRecord_{};
    bool visibilityChanging_{};
    bool nativeDialog_{};
    bool recordSelected_{};
    bool navigating_{};
    bool cyclingFocus_{};
    bool dispatchingControlFocusEvents_{};
    bool dispatchingControlExit_{};
    bool controlledFocusTransferRunning_{};
    bool initialized_{};
    bool deliveringKeyReplacement_{};
    bool dataTruncated_{};
    int currentRecordIndex_{};
    QSet<QString> pendingControls_;
    QSet<QString> bufferedTextControls_;
    QSet<QString> dirtyTextControlEpisodes_;
    QString updatingControl_;
    QString validatingControl_;
    QMap<QString,std::shared_ptr<linaccess::VbaValue>> editOriginals_;
};
