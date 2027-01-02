#include "native_class_definition.hpp"
#include "vba_class.hpp"
#include "execution_capabilities.hpp"
#include "native_capability_report.hpp"
#include "native_designer_history.hpp"
#include "native_form_controls.hpp"
#include "native_form_layout_designer.hpp"
#include "native_query_builder.hpp"
#include "native_report_group_designer.hpp"
#include <QCryptographicHash>
#include "native_schema_editor.hpp"
#include "native_field_defaults.hpp"
#include "mainwindow.hpp"
#include "native_project_file.hpp"
#include "native_project_startup.hpp"
#include "native_document_catalog.hpp"
#include "native_designer_dialog.hpp"
#include "native_macro.hpp"
#include "native_module_debugger.hpp"
#include "vba_debugger.hpp"
#include "native_debug_output.hpp"
#include <QDockWidget>
#include "native_macro_editor_draft.hpp"
#include "native_macro_argument_editor.hpp"
#include "native_macro_storage.hpp"
#include "native_object_dependencies.hpp"
#include "native_dependency_repair.hpp"
#include "native_source_view.hpp"
#include "native_module_definition.hpp"
#include "native_standard_module_host.hpp"
#include "native_form_event_editor.hpp"
#include "native_grid_clipboard.hpp"
#include "native_datasheet_print.hpp"
#include "native_output_to.hpp"
#include "native_datasheet_page_store.hpp"
#include "native_report_page_setup.hpp"
#include "native_query_view.hpp"
#include "native_physical_table_filter.hpp"
#include "native_selection_filter.hpp"
#include "native_filter_criteria_window.hpp"
#include "native_advanced_filter_window.hpp"
#include "native_advanced_query_store.hpp"
#include "native_filter_for_input.hpp"
#include <QWidgetAction>
#include "native_input_box.hpp"
#include "native_index_designer.hpp"
#include "native_field_designer.hpp"
#include "native_relation_designer.hpp"
#include "native_edit_menu.hpp"
#include "native_classic_style.hpp"
#include "native_options_dialog.hpp"
#include <QCloseEvent>
#include <QKeyEvent>
#include <QShortcut>
#include <QScopeGuard>
#include <QScopedValueRollback>

#include "access_inspector.hpp"
#include "ace_attachment_viewer.hpp"
#include "access_table_import.hpp"
#include "access_autonumber.hpp"
#include "access_form_import.hpp"
#include "access_form_preview.hpp"
#include "native_document_parameter_prompt.hpp"
#include "native_stored_form.hpp"
#include "native_bound_date_mask.hpp"
#include "native_stored_report.hpp"
#include "vba_module_context.hpp"
#include "access_form_objects.hpp"
#include "bridge_importer.hpp"
#include "native_conditional_reference.hpp"
#include "native_conditional_designer.hpp"
#include "vba_analyzer.hpp"
#include "vba_runtime.hpp"
#include "dao_database.hpp"
#include "dao_schema_change.hpp"
#include "vba_qt_value.hpp"
#include "access_query.hpp"
#include "jet_sql_functions.hpp"
#include "access_table_model.hpp"
#include "native_joined_query.hpp"
#include "access_table_delegate.hpp"
#include "access_table_view.hpp"
#include "access_format.hpp"
#include "vba_decimal.hpp"
#include "vba_source_codec.hpp"

#include <cmath>
#include <QAction>
#include <QApplication>
#include <QCheckBox>
#include <QComboBox>
#include <QDialog>
#include <QDialogButtonBox>
#include <QFileDialog>
#include <QFile>
#include <QFileInfo>
#include <QFormLayout>
#include <QSpinBox>
#include <QDoubleSpinBox>
#include <QSignalBlocker>
#include <QHeaderView>
#include <QHBoxLayout>
#include <QInputDialog>
#include <QJsonArray>
#include <QUuid>
#include <QJsonDocument>
#include <QLabel>
#include <QLineEdit>
#include <QClipboard>
#include <QMimeData>
#include <QListWidget>
#include <QMap>
#include <QMessageBox>
#include <QPlainTextEdit>
#include <QPrinter>
#include <QPrintDialog>
#include <QPrintPreviewWidget>
#include <QPushButton>
#include <QSqlDriver>
#include <QSqlError>
#include <QSqlQuery>
#include <QSqlQueryModel>
#include <QSqlRecord>
#include <QSqlIndex>
#include <QSqlTableModel>
#include <QStatusBar>
#include <QSplitter>
#include <QTabWidget>
#include <QTabBar>
#include <QMouseEvent>
#include <QTableView>
#include <QAbstractScrollArea>
#include <QTableWidget>
#include <QTextBrowser>
#include <QTextDocument>
#include <QTextBlock>
#include <QToolBar>
#include <QMenuBar>
#include <QMenu>
#include <QTreeWidgetItemIterator>
#include <QTreeWidget>
#include <QTreeWidgetItem>
#include <QVBoxLayout>

#include <set>
#include <memory>
#include <functional>
#include <optional>
#include <stdexcept>

namespace {
// Include a hidden or subform instance, not only visible top-level windows.
// The shared query source cannot change while any project document is loaded.
bool hasLoadedOverlayDocument(const QSqlDatabase& db) {
    for(auto* widget:QApplication::allWidgets())
        if(auto* preview=dynamic_cast<AccessFormPreview*>(widget);preview&&
           AccessFormPreview::projectObjectLoaded(db,preview->documentKind(),preview->documentName()))return true;
    return false;
}
void tagProjectObject(QWidget* widget,QObject* owner,const QSqlDatabase& database,const QString& kind,const QString& name) {
    if(name.isEmpty()) return;
    widget->setProperty("la_project_object_kind",kind);
    widget->setProperty("la_project_object_name",name);
    widget->setProperty("la_project_object_connection",database.connectionName());
    widget->setProperty("la_project_object_database",database.databaseName());
    widget->setProperty("la_project_object_generation",owner->property("la_project_generation"));
}
QString quoteSql(QString name) {
    name.replace('"', "\"\"");
    return '"' + name + '"';
}
bool nativeEditableQueryCriteriaReady(QWidget* page);
bool nativeEditableQueryOrderingReady(QWidget* page);
bool nativeReadOnlyQueryCriteriaReady(QWidget* page,QSqlDatabase db);
QTableView* nativeDataFilterView(QWidget* page) {
    if(!page)return nullptr;
    const auto kind=page->property("la_project_object_kind").toString();
    if(kind=="table") {
        for(auto* candidate:page->findChildren<QTableView*>())
            if(auto* table=dynamic_cast<linaccess::AccessTableView*>(candidate))return table;
    } else if(kind=="query") {
        if(page->property("la_editable_query").toBool())
            return dynamic_cast<linaccess::AccessTableView*>(page->findChild<QTableView*>("native-editable-query-view"));
        return dynamic_cast<linaccess::NativeQueryView*>(page->findChild<QTableView*>("native-query-view"));
    }
    return nullptr;
}
bool nativeDataFilterReady(QWidget* page) {
    auto* view=nativeDataFilterView(page);if(!view||!view->isVisible()||!view->isEnabled())return false;
    if(page->property("la_editable_query").toBool())return nativeEditableQueryCriteriaReady(page);
    if(auto* table=dynamic_cast<linaccess::AccessTableView*>(view)) {
        const auto* model=qobject_cast<linaccess::AccessTableModel*>(table->model());
        return model&&!model->isDirty()&&!table->hasActiveCellEditor();
    }
    return dynamic_cast<linaccess::AccessQueryModel*>(view->model())&&!page->property("la_datasheet_query_source").toString().isEmpty();
}
QString nativeDataSelectionFilter(QWidget* page,bool exclude=false) {
    if(!nativeDataFilterReady(page))return {};
    auto* view=nativeDataFilterView(page);const auto cell=view->currentIndex();
    if(!cell.isValid()||view->isColumnHidden(cell.column())||view->isRowHidden(cell.row())||!view->selectionModel())return {};
    const auto selected=view->selectionModel()->selectedIndexes();
    if(selected.size()>1||(!selected.isEmpty()&&selected.front()!=cell))return {};
    QString field,type;QVariant raw;QStringList columns;
    try {
        if(auto* table=dynamic_cast<linaccess::AccessTableView*>(view)) {
            const auto* model=qobject_cast<linaccess::AccessTableModel*>(table->model());
            if(!model||!model->isStoredRecord(cell.row())||!model->isSearchableColumn(cell.column()))return {};
            const auto record=model->record(cell.row());
            for(int i=0;i<record.count();++i)columns.append(record.fieldName(i));
            field=record.fieldName(cell.column());type=model->fieldSqlType(cell.column());raw=model->QSqlTableModel::data(cell,Qt::EditRole);
        } else {
            const auto* model=dynamic_cast<linaccess::AccessQueryModel*>(view->model());if(!model)return {};
            for(int i=0;i<model->columnCount();++i)columns.append(model->headerData(i,Qt::Horizontal).toString());
            field=columns.value(cell.column());type=model->fieldSqlType(cell.column());raw=model->data(cell,Qt::EditRole);
        }
        if(std::count_if(columns.cbegin(),columns.cend(),[&](const auto& name){return name.compare(field,Qt::CaseInsensitive)==0;})!=1)return {};
        return linaccess::nativeSelectionFilterCriterion(field,type,raw,page->property("la_datasheet_filter").toString(),exclude);
    }catch(const std::exception&){return {};}
}
QVariantList nativeSortVariant(const QVector<QPair<int,Qt::SortOrder>>& ordering) {
    QVariantList result;for(const auto& item:ordering)result.append(QVariantMap{{"column",item.first},{"order",int(item.second)}});return result;
}
QVector<QPair<int,Qt::SortOrder>> nativeSortFromVariant(const QVariantList& value) {
    QVector<QPair<int,Qt::SortOrder>> result;QSet<int> seen;
    if(value.size()>10)throw linaccess::VbaRuntimeError(3251,"Saved sort ordering exceeds bounds");
    for(const auto& item:value) {
        const auto map=item.toMap();bool colOk=false,orderOk=false;const int column=map.value("column").toInt(&colOk),order=map.value("order").toInt(&orderOk);
        if(!colOk||!orderOk||column<0||seen.contains(column)||(order!=int(Qt::AscendingOrder)&&order!=int(Qt::DescendingOrder)))throw linaccess::VbaRuntimeError(3420,"Saved sort ordering invalid");
        seen.insert(column);result.append({column,static_cast<Qt::SortOrder>(order)});
    }return result;
}
bool canRunNativeDataFilterCommand(QWidget* page,int command) {
    if(command==207&&page&&page->property("la_editable_query").toBool()) {
        if(!nativeEditableQueryCriteriaReady(page))return false;
        const auto filter=page->property("la_datasheet_filter").toString();
        const auto prior=page->property("la_query_filter_by_form_state").toMap();
        return filter.trimmed().isEmpty()||(prior.value("filter").toString()==filter&&prior.value("source")==page->property("la_editable_query_source")&&prior.value("object")==page->property("la_project_object_name"));
    }
    if(!nativeDataFilterReady(page))return false;
    // Removing or restoring a user's sort is not the same as clearing
    // an editable query overlay. Retain the proven query ordering route.
    if(page->property("la_editable_query").toBool()&&(command==93||command==144)) {
        if(!nativeEditableQueryOrderingReady(page))return false;
        const auto filter=page->property("la_datasheet_filter").toString();
        if(command==144)return !filter.isEmpty()||!page->property("la_query_sort").toList().isEmpty();
        return filter.isEmpty()&&(!page->property("la_datasheet_last_filter").toString().isEmpty()||!page->property("la_datasheet_last_sort").toList().isEmpty());
    }
    if(command==208||command==277)return !nativeDataSelectionFilter(page,command==277).isEmpty();
    const auto filter=page->property("la_datasheet_filter").toString();
    auto* table=dynamic_cast<linaccess::AccessTableView*>(nativeDataFilterView(page));
    const auto* model=table?qobject_cast<linaccess::AccessTableModel*>(table->model()):nullptr;
    if(command==99) {
        if(page->property("la_project_object_kind").toString()=="query") {
            const bool editable=page->property("la_editable_query").toBool();
            const auto db=QSqlDatabase::database(page->property("la_project_object_connection").toString(),false);
            if(editable?!nativeEditableQueryOrderingReady(page):!nativeReadOnlyQueryCriteriaReady(page,db))return false;
            if(filter.trimmed().isEmpty())return true;
            const auto prior=page->property("la_query_advanced_state").toMap();
            return prior.value("filter").toString()==filter&&prior.value("object")==page->property("la_project_object_name")&&
                prior.value("source")==page->property(editable?"la_editable_query_source":"la_datasheet_query_source")&&prior.value("sort").toList()==page->property("la_query_sort").toList();
        }
        if(page->property("la_project_object_kind").toString()!="table"||!model||model->tableName()!=page->property("la_project_object_name").toString())return false;
        if(filter.trimmed().isEmpty())return true;
        const auto prior=page->property("la_advanced_filter_state").toMap();const auto sort=model->nativeSortOrdering();
        return prior.value("filter").toString()==filter&&prior.value("table").toString()==model->tableName()&&prior.value("sort").toList()==nativeSortVariant(sort);
    }
    if(command==207) {
        if(page->property("la_project_object_kind").toString()=="query"&&!page->property("la_editable_query").toBool()&&page->property("la_query_data_mode").toInt()==2&&page->property("la_datasheet_query_parameters").toMap().isEmpty()) {
            const auto prior=page->property("la_query_filter_by_form_state").toMap();
            return filter.trimmed().isEmpty()||(prior.value("filter").toString()==filter&&prior.value("source").toString()==page->property("la_datasheet_query_source").toString()&&prior.value("object")==page->property("la_project_object_name"));
        }
        const auto saved=page->property("la_table_filter_by_form_state").toMap();
        return page->property("la_project_object_kind").toString()=="table"&&model&&model->tableName()==page->property("la_project_object_name").toString()&&
            (filter.trimmed().isEmpty()||(saved.value("filter").toString()==filter&&saved.value("table").toString()==model->tableName()));
    }
    if(command==144)return !filter.isEmpty()||(model&&model->nativeSortState().first>=0)||!page->property("la_query_sort").toList().isEmpty();
    if(command==93)return filter.isEmpty()&&(!page->property("la_datasheet_last_filter").toString().isEmpty()||
        !page->property("la_datasheet_last_sort").toList().isEmpty());
    return false;
}
QVariantMap tableCommandFailure(int number,const QString& description) {
    return {{"handled",true},{"error",number},{"description",description}};
}
QString editableSourceSchema(QSqlDatabase db,const QString& table) {
    QSqlQuery schema(db);
    schema.prepare("SELECT sql FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE");
    schema.addBindValue(table);
    if(!schema.exec() || !schema.next()) throw linaccess::VbaRuntimeError(3251,"Die Quelltabelle ist nicht mehr verfügbar.");
    return schema.value(0).toString();
}
// Only owned, unparameterized joined selections can enter this grid
// lane. Keep the existing single-table path and read-only fallbacks.
QString checkedEditableGridSource(QSqlDatabase db,const QString& source,bool allowJoined,QString* predicate=nullptr,
                                  QVector<QPair<int,Qt::SortOrder>>* sort=nullptr,QVector<linaccess::AccessQueryColumn>* projection=nullptr,bool* joined=nullptr) {
    using namespace linaccess;
    if(joined)*joined=false;
    try{return editableAccessQueryTable(db,source,predicate,sort,projection);}
    catch(const VbaRuntimeError& error){if(error.number!=3251||!allowJoined)throw;}
    QString checkedPredicate;QVector<QPair<int,Qt::SortOrder>> checkedSort;QVector<AccessQueryColumn> checkedProjection;
    const auto table=editableAccessJoinedQueryTable(db,source,&checkedPredicate,&checkedSort,&checkedProjection);
    if(predicate)*predicate=checkedPredicate;if(sort)*sort=checkedSort;if(projection)*projection=checkedProjection;if(joined)*joined=true;
    return table;
}
struct NativeQueryCriteriaProof {QString object,source,table,schema;QStringList fields,types;QVector<QPair<int,Qt::SortOrder>> baseSort;qint64 version{};bool operator==(const NativeQueryCriteriaProof&)const=default;};
NativeQueryCriteriaProof nativeReadOnlyCriteriaProof(QSqlDatabase db,QWidget* page,linaccess::AccessQueryModel* model) {
    using namespace linaccess;
    if(!page||!model||page->property("la_project_object_kind").toString()!="query"||page->property("la_editable_query").toBool()||page->property("la_query_data_mode").toInt()!=2||!page->property("la_datasheet_query_parameters").toMap().isEmpty())throw VbaRuntimeError(3251,"Query criteria require an unparameterized read-only result");
    NativeQueryCriteriaProof proof;proof.object=page->property("la_project_object_name").toString();proof.source=page->property("la_datasheet_query_source").toString();
    if(proof.object.isEmpty()||proof.source.isEmpty()||accessQuerySource(db,proof.object)!=proof.source)throw VbaRuntimeError(3420,"Saved query changed while its data result is open");
    QVector<AccessQueryColumn> projection;proof.table=editableAccessQueryTable(db,proof.source,nullptr,nullptr,&projection);
    const auto record=db.record(proof.table);const auto types=sqliteColumnTypes(db,proof.table);QSet<QString> seen;
    if(projection.size()!=model->columnCount()||projection.isEmpty())throw VbaRuntimeError(3251,"Query criteria require an exact physical field projection");
    for(int i=0;i<projection.size();++i) {
        const auto& col=projection[i];if(col.column<0||col.column>=record.count()||!col.alias.isEmpty())throw VbaRuntimeError(3251,"Query criteria require unaliased physical fields");
        const auto field=record.fieldName(col.column);const auto key=field.toCaseFolded();if(field.isEmpty()||seen.contains(key)||model->headerData(i,Qt::Horizontal,Qt::DisplayRole).toString()!=field)throw VbaRuntimeError(3420,"Query result field identity changed");
        seen.insert(key);proof.fields.append(field);proof.types.append(types.value(key).toUpper());
    }
    proof.schema=editableSourceSchema(db,proof.table);QSqlQuery q(db);if(!q.exec("PRAGMA main.schema_version")||!q.next())throw VbaRuntimeError(3420,"Cannot validate query source schema generation");proof.version=q.value(0).toLongLong();return proof;
}
QVariantMap nativeQuerySortProofState(const NativeQueryCriteriaProof& proof) {
    return {{"object",proof.object},{"source",proof.source},{"table",proof.table},{"schema",proof.schema},{"version",proof.version},{"fields",proof.fields},{"types",proof.types},{"base_sort",nativeSortVariant(proof.baseSort)}};
}
QString nativeQueryOrderText(const NativeQueryCriteriaProof& proof,const QVector<QPair<int,Qt::SortOrder>>& ordering) {
    QSet<int> seen;QStringList terms;
    for(const auto& key:ordering) {
        if(key.first<0||key.first>=proof.fields.size()||seen.contains(key.first)||
           (key.second!=Qt::AscendingOrder&&key.second!=Qt::DescendingOrder)||linaccess::nativeFindFieldKind(proof.types[key.first])==linaccess::NativeFindFieldKind::Unsupported)
            throw linaccess::VbaRuntimeError(3251,"Query sort field unsupported");
        seen.insert(key.first);auto field=proof.fields[key.first];field.replace(']',"]]");
        terms.append("["+field+"]"+(key.second==Qt::DescendingOrder?" DESC":" ASC"));
    }return terms.join(", ");
}
bool nativeReadOnlyQueryCriteriaReady(QWidget* page,QSqlDatabase db) {
    if(!page||!db.isOpen()||page->property("la_project_object_connection").toString()!=db.connectionName()||
       page->property("la_project_object_database").toString()!=db.databaseName())return false;
    auto* view=nativeDataFilterView(page);auto* model=view?dynamic_cast<linaccess::AccessQueryModel*>(view->model()):nullptr;
    if(!model||!view||!view->isVisible()||!view->isEnabled())return false;
    try{const auto proof=nativeReadOnlyCriteriaProof(db,page,model);return page->property("la_query_sort").toList().isEmpty()||page->property("la_query_sort_proof").toMap()==nativeQuerySortProofState(proof);}catch(const std::exception&){return false;}
}
NativeQueryCriteriaProof nativeEditableQueryCriteriaProof(QSqlDatabase db,QWidget* page,linaccess::AccessTableView* view,linaccess::AccessTableModel* model) {
    using namespace linaccess;
    if(!page||!view||!model||view->model()!=model||page->property("la_project_object_kind").toString()!="query"||!page->property("la_editable_query").toBool()||
       page->property("la_query_data_mode").toInt()!=1||view->property("la_projected_query").toBool()||model->database().connectionName()!=db.connectionName()||
       model->database().databaseName()!=db.databaseName())throw VbaRuntimeError(3251,"Query criteria require an exact editable physical projection");
    NativeQueryCriteriaProof proof;
    proof.object=page->property("la_project_object_name").toString();proof.source=page->property("la_editable_query_source").toString();
    if(proof.object.isEmpty()||proof.source.isEmpty()||accessQuerySource(db,proof.object)!=proof.source)throw VbaRuntimeError(3420,"Saved query changed while its editable result is open");
    QString base;QVector<AccessQueryColumn> projection;
    if(model->hasJoinedWriteSource()&&(!model->supportsJoinedOverlay()||!model->joinedWriteSourceValid()))
        throw VbaRuntimeError(3420,"Joined query criteria source changed");
    proof.table=checkedEditableGridSource(db,proof.source,model->hasJoinedWriteSource(),&base,&proof.baseSort,&projection);
    const auto physical=db.record(proof.table),record=model->record();const auto types=sqliteColumnTypes(db,proof.table);
    if(proof.table!=model->tableName()||base!=page->property("la_datasheet_base_filter").toString()||projection.isEmpty()||projection.size()!=physical.count()||
       physical.count()!=record.count()||record.count()!=model->columnCount())throw VbaRuntimeError(3420,"Editable query base or fields changed");
    for(int i=0;i<projection.size();++i) {
        const auto field=physical.fieldName(i),type=types.value(field.toCaseFolded()).toUpper();
        if(projection[i].column!=i||!projection[i].alias.isEmpty()||record.fieldName(i)!=field||model->fieldSqlType(i).toUpper()!=type)
            throw VbaRuntimeError(3420,"Editable query physical field identity changed");
        proof.fields.append(field);proof.types.append(type);
    }
    proof.schema=editableSourceSchema(db,proof.table);
    if(proof.schema!=page->property("la_editable_query_schema").toString())throw VbaRuntimeError(3420,"Editable query physical schema changed");
    QSqlQuery q(db);if(!q.exec("PRAGMA main.schema_version")||!q.next())throw VbaRuntimeError(3420,"Cannot validate editable query source schema generation");
    proof.version=q.value(0).toLongLong();return proof;
}
bool nativeEditableQueryCriteriaReady(QWidget* page) {
    auto* view=page?dynamic_cast<linaccess::AccessTableView*>(page->findChild<QTableView*>("native-editable-query-view")):nullptr;
    auto* model=view?qobject_cast<linaccess::AccessTableModel*>(view->model()):nullptr;
    if(!view||!view->isVisible()||!view->isEnabled()||!model||model->isDirty()||view->hasActiveCellEditor())return false;
    try{(void)nativeEditableQueryCriteriaProof(model->database(),page,view,model);return true;}catch(const std::exception&){return false;}
}
bool nativeEditableQueryOrderingReady(QWidget* page) {
    if(!nativeEditableQueryCriteriaReady(page))return false;
    auto* view=dynamic_cast<linaccess::AccessTableView*>(nativeDataFilterView(page));
    auto* model=view?qobject_cast<linaccess::AccessTableModel*>(view->model()):nullptr;
    try{
        const auto proof=nativeEditableQueryCriteriaProof(model->database(),page,view,model);
        const auto overlay=nativeSortFromVariant(page->property("la_query_sort").toList());
        if(!overlay.isEmpty()&&page->property("la_query_sort_proof").toMap()!=nativeQuerySortProofState(proof))return false;
        return model->nativeSortOrdering()==(overlay.isEmpty()?proof.baseSort:overlay);
    }catch(const std::exception&){return false;}
}
QVariantMap validateEditableQuerySource(QWidget* page,linaccess::AccessTableModel* model) {
    if(!page || !page->property("la_editable_query").toBool()) return {};
    try {
        if(model->hasJoinedWriteSource()) {
            bool owned=false;QString canonical;const auto source=page->property("la_editable_query_source").toString();
            const auto actual=linaccess::accessQuerySource(model->database(),page->property("la_project_object_name").toString(),&canonical,&owned);
            if(!owned||actual!=source||!model->joinedWriteSourceValid()||editableSourceSchema(model->database(),model->tableName())!=page->property("la_editable_query_schema").toString())
                return tableCommandFailure(3420,"Die verknüpfte Quellabfrage wurde geändert. Abfrage schließen und erneut öffnen.");
            return {};
        }
        QVector<linaccess::AccessQueryColumn> projection;const auto table=linaccess::editableAccessQueryTable(model->database(),page->property("la_editable_query_source").toString(),nullptr,nullptr,&projection);
        if(table!=model->tableName() || editableSourceSchema(model->database(),table)!=page->property("la_editable_query_schema").toString())
            return tableCommandFailure(3251,"Die Quellstruktur wurde geändert. Abfrage schließen und erneut öffnen.");
    } catch(const linaccess::VbaRuntimeError&) {
        return tableCommandFailure(3251,"Die Quellstruktur wurde geändert. Abfrage schließen und erneut öffnen.");
    }
    return {};
}
QVariantMap focusedDataTextCommand(QWidget* scope,int command) {
    if(!scope || (command!=189 && command!=190 && command!=191 && command!=199 && command!=292)) return {};
    QPointer<QLineEdit> editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());
    QWidget* parent=editor.data();
    while(parent && parent!=scope) parent=parent->parentWidget();
    if(editor && parent) {
        if(!editor->isVisible() || !editor->isEnabled()) return tableCommandFailure(2046,"Kein verfügbares aktives Textfeld.");
        if(command==199 || command==292) {
            if(editor->isReadOnly()) return tableCommandFailure(2448,"Das aktive Textfeld ist schreibgeschützt.");
            if(!(command==292 ? editor->isUndoAvailable() : editor->isRedoAvailable())) return tableCommandFailure(2046,"Kein entsprechender Textbearbeitungsschritt verfügbar.");
            if(command==292) editor->undo(); else editor->redo();
            return {{"handled",true},{"error",0}};
        }
        if(command==189 || command==190) {
            if(editor->echoMode()!=QLineEdit::Normal || !editor->hasSelectedText()) return tableCommandFailure(2046,"Kein kopierbarer Text ausgewählt.");
            if(command==189 && editor->isReadOnly()) return tableCommandFailure(2448,"Das aktive Textfeld ist schreibgeschützt.");
            const auto selected=editor->selectedText();
            if(selected.size()>4*1024*1024 || selected.contains(QChar(0))) return tableCommandFailure(3251,"Dieser Zwischenablageumfang wird noch nicht unterstützt.");
            if(command==189) editor->cut(); else editor->copy();
            return {{"handled",true},{"error",0}};
        }
        if(editor->isReadOnly()) return tableCommandFailure(2448,"Das aktive Textfeld ist schreibgeschützt.");
        const auto* mime=QApplication::clipboard()->mimeData();
        if(!mime || !mime->hasText()) return tableCommandFailure(2046,"Die Zwischenablage enthält keinen einfügbaren Text.");
        const auto text=QApplication::clipboard()->text();
        if(text.size()>4*1024*1024 || text.contains(QChar(0))) return tableCommandFailure(3251,"Dieser Zwischenablageumfang wird noch nicht unterstützt.");
        editor->paste();
        return {{"handled",true},{"error",0}};
    }
    return {};
}

QVariantMap tableModelFailure(linaccess::AccessTableModel* model,int fallback) {
    if(!model) return tableCommandFailure(2501,"Tabellendokument wurde während des Befehls geschlossen.");
    const auto problem=model->lastError();
    bool valid=false; const int native=problem.nativeErrorCode().toInt(&valid);
    int number=problem.driverText()=="LinAccess" && valid && native>0 ? native : fallback;
    if(const auto function=linaccess::jetSqlFunctionErrorNumber(problem.text().toLower().toStdString())) number=*function;
    return tableCommandFailure(number,problem.isValid() ? problem.text() : QStringLiteral("Tabellenbefehl abgebrochen."));
}
void messageError(QWidget* parent, const QString& explanation) {
    QMessageBox::critical(parent, "LinAccess — Fehler", explanation);
}
void showMacroOutcome(MainWindow* window,const QString& name,const QVariantMap& result) {
    if(const int error=result.value("error").toInt()) {
        QMessageBox failure(QMessageBox::Critical,"Makro fehlgeschlagen",{},QMessageBox::Ok,window);
        failure.setTextFormat(Qt::PlainText);
        failure.setText(QString("Fehler %1: %2").arg(error).arg(result.value("description").toString()));
        failure.exec();
    } else window->statusBar()->showMessage(result.value("stopped").toBool() ? "Makroausführung beendet." : "Makro ausgeführt: "+name);
}
void checkImportedMacro(QSqlDatabase db,const QString& name,const QByteArray& shown) {
    if(!linaccess::nativeMacroNameValid(name) || !linaccess::nativeMacroCatalogName(db,name).isEmpty())
        throw linaccess::VbaRuntimeError(3251,"Der Name bezeichnet kein eindeutiges importiertes Makro.");
    QByteArray revision;
    (void)linaccess::loadNativeMacro(db,name,&revision);
    if(revision!=shown) throw linaccess::VbaRuntimeError(3420,"Die Makroquelle hat sich geändert. Bitte erneut öffnen.");
}
QPushButton* addButton(QBoxLayout* layout, const QString& name) {
    auto* button = new QPushButton(name);
    layout->addWidget(button);
    return button;
}
void installDesignerSaveShortcut(NativeDesignerDialog& dialog,QPushButton* save) {
    dialog.setSaveButton(save);
    auto* status=new QLabel(&dialog); status->setObjectName("native-designer-save-status");
    dialog.layout()->addWidget(status);
    auto* shortcut=new QShortcut(QKeySequence::Save,&dialog); shortcut->setContext(Qt::WidgetWithChildrenShortcut);
    QObject::connect(shortcut,&QShortcut::activated,&dialog,&NativeDesignerDialog::saveKeepingOpen);
}
void trackDesignerChanges(QDialog& dialog) {
    dialog.setProperty("la_designer_state_available",true);
    const bool fresh=dialog.property("la_project_object_name").toString().isEmpty();
    dialog.setProperty("la_designer_new",fresh);
    if(!dialog.windowTitle().contains("[*]")) dialog.setWindowTitle(dialog.windowTitle()+" [*]");
    dialog.setWindowModified(fresh);
    const QPointer<QDialog> guarded=&dialog;
    const auto changed=[guarded] {
        if(!guarded) return;
        guarded->setWindowModified(true);
        if(auto* status=guarded->findChild<QLabel*>("native-designer-save-status")) status->setText("Nicht gespeicherte Änderungen");
    };
    for(auto* editor:dialog.findChildren<QLineEdit*>()) QObject::connect(editor,&QLineEdit::textChanged,&dialog,changed);
    for(auto* editor:dialog.findChildren<QPlainTextEdit*>()) QObject::connect(editor,&QPlainTextEdit::textChanged,&dialog,changed);
    for(auto* editor:dialog.findChildren<QComboBox*>()) if(!editor->property("la_designer_transient").toBool()) QObject::connect(editor,&QComboBox::currentTextChanged,&dialog,changed);
    for(auto* editor:dialog.findChildren<QCheckBox*>()) if(!editor->property("la_designer_transient").toBool()) QObject::connect(editor,&QCheckBox::toggled,&dialog,changed);
    for(auto* editor:dialog.findChildren<QSpinBox*>()) QObject::connect(editor,&QSpinBox::valueChanged,&dialog,changed);
    const auto trackModel=[&](QAbstractItemModel* model) {
        QObject::connect(model,&QAbstractItemModel::dataChanged,&dialog,changed);
        QObject::connect(model,&QAbstractItemModel::rowsInserted,&dialog,changed);
        QObject::connect(model,&QAbstractItemModel::rowsRemoved,&dialog,changed);
        QObject::connect(model,&QAbstractItemModel::rowsMoved,&dialog,changed);
        QObject::connect(model,&QAbstractItemModel::modelReset,&dialog,changed);
    };
    for(auto* list:dialog.findChildren<QListWidget*>()) trackModel(list->model());
    for(auto* table:dialog.findChildren<QTableWidget*>()) trackModel(table->model());
}
void completeDesignerSave(QDialog& dialog,const QString& name) {
    dialog.setProperty("la_editor_saved_name",name);
    dialog.setProperty("la_designer_new",false); dialog.setWindowModified(false);
    if(auto* status=dialog.findChild<QLabel*>("native-designer-save-status")) status->setText("Gespeichert: "+name);
    if(!dialog.property("la_editor_keep_open").toBool()) dialog.accept();
}
std::optional<QJsonObject> editSourceView(QWidget* owner,const QJsonObject& prior,const std::function<void(const linaccess::NativeSourceView&)>& validate) {
    const auto initial=linaccess::nativeSourceView(prior.isEmpty() ? QJsonValue(QJsonValue::Undefined) : QJsonValue(prior));
    QDialog dialog(owner);dialog.setObjectName("native-source-view-dialog");dialog.setWindowTitle("Startfilter und Sortierung");dialog.resize(640,250);
    auto* layout=new QVBoxLayout(&dialog);auto* help=new QLabel("Gespeicherte Filterbedingung und Sortierfelder (ohne WHERE bzw. ORDER BY). Die Checkboxen bestimmen, ob sie beim Öffnen aktiv sind.",&dialog);help->setWordWrap(true);layout->addWidget(help);
    auto* filter=new QLineEdit(initial.filter,&dialog);filter->setObjectName("native-source-filter");filter->setPlaceholderText("z. B. id >= 2");filter->setMaxLength(32768);layout->addWidget(filter);
    auto* filterOn=new QCheckBox("Filter beim Öffnen aktivieren",&dialog);filterOn->setObjectName("native-source-filter-on");filterOn->setChecked(initial.filterOn);layout->addWidget(filterOn);
    auto* order=new QLineEdit(initial.order,&dialog);order->setObjectName("native-source-order");order->setPlaceholderText("z. B. id DESC");order->setMaxLength(32768);layout->addWidget(order);
    auto* orderOn=new QCheckBox("Sortierung beim Öffnen aktivieren",&dialog);orderOn->setObjectName("native-source-order-on");orderOn->setChecked(initial.orderOn);layout->addWidget(orderOn);
    auto* status=new QLabel(&dialog);status->setObjectName("native-source-view-status");status->setWordWrap(true);layout->addWidget(status);
    auto* buttons=new QDialogButtonBox(QDialogButtonBox::Ok|QDialogButtonBox::Cancel,&dialog);buttons->setObjectName("native-source-view-buttons");layout->addWidget(buttons);std::optional<QJsonObject> result;
    QObject::connect(buttons,&QDialogButtonBox::rejected,&dialog,&QDialog::reject);
    QObject::connect(buttons,&QDialogButtonBox::accepted,&dialog,[&] {try {
        const auto candidate=linaccess::nativeSourceView(linaccess::NativeSourceView{filter->text(),order->text(),filterOn->isChecked(),orderOn->isChecked()}.definition());validate(candidate);
        result=candidate.empty()?QJsonObject{}:candidate.definition();dialog.accept();
    }catch(const std::exception& error) {status->setText(QString::fromUtf8(error.what()));}});
    dialog.exec();return result;
}
std::optional<QJsonObject> editFormOptions(QWidget* owner,const QJsonObject& prior,bool writable,bool writableQuery,bool fullQueryWrites,bool completeProjection,const std::function<void(const linaccess::NativeFormOptions&)>& validate) {
    const auto initial=linaccess::nativeFormOptions(prior.isEmpty()?QJsonValue(QJsonValue::Undefined):QJsonValue(prior),writable);
    QDialog dialog(owner);dialog.setObjectName("native-form-options-dialog");dialog.setWindowTitle("Formular: Dateneingabe, Bearbeitung und Navigation");dialog.resize(540,523);
    auto* layout=new QVBoxLayout(&dialog);auto* help=new QLabel("Diese Einstellungen gelten beim Öffnen des Formulars. Sie sind keine Datenbank-Zugriffsrechte: VBA kann Felder bearbeiten und OpenForm kann den Eingabemodus überschreiben. Eine geprüfte Einzeltabellen-Abfrage erlaubt ausdrücklich vorhandene Datensätze zu ändern, aber keine neuen oder gelöschten Datensätze.",&dialog);help->setWordWrap(true);layout->addWidget(help);
    const auto checkbox=[&](const QString& name,const QString& label,bool checked) {
        auto* box=new QCheckBox(label,&dialog);box->setObjectName(name);box->setChecked(checked);layout->addWidget(box);return box;
    };
    if(!writable && !writableQuery) help->setText("Diese Datenquelle kann im Formular nur gelesen werden.");
    if(writableQuery) help->setText((fullQueryWrites ? QString("Geprüfte ungefilterte Einzeltabellen-Abfrage mit allen Spalten: Bearbeiten, Hinzufügen und Löschen können einzeln aktiviert werden.") : QString("Geprüfte begrenzte Einzeltabellen-Abfrage: vorhandene Datensätze können bearbeitet werden; Hinzufügen/Löschen bleibt gesperrt."))+
        (completeProjection?" Eigene Formularsortierung und Filter werden unterstützt.":" Eigene Sortierung wird unterstützt; zusätzliche Formularfilter benötigen alle Originalspalten."));
    auto* edits=checkbox("native-form-option-edits","Vorhandene Datensätze bearbeiten",initial.edits);
    auto* additions=checkbox("native-form-option-additions","Neue Datensätze hinzufügen",initial.additions);
    auto* deletions=checkbox("native-form-option-deletions","Bestehende Datensätze löschen (auch Bearbeiten erforderlich)",initial.deletions);
    auto* entry=checkbox("native-form-option-data-entry","Nur Dateneingabe: vorhandene Datensätze beim Öffnen ausblenden",initial.dataEntry);
    auto* snapshot=checkbox("native-form-option-snapshot","Snapshot: gebundene Daten immer schreibgeschützt",initial.recordsetType==2);
    auto* preview=checkbox("native-form-option-key-preview","Tastaturereignisse zuerst an das Formular senden",initial.keyPreview);
    auto* cycle=new QComboBox(&dialog);cycle->setObjectName("native-form-option-cycle");cycle->addItems({"Tab-Wechsel: Alle Datensätze","Tab-Wechsel: Aktueller Datensatz"});cycle->setCurrentIndex(initial.cycle);layout->addWidget(cycle);
    auto* openingView=new QComboBox(&dialog);openingView->setObjectName("native-form-option-default-view");openingView->setAccessibleName("Standardansicht (DefaultView)");
    openingView->addItem("Standardansicht: Einzelnes Formular",0);openingView->addItem("Standardansicht: Endlosformular",1);openingView->addItem("Standardansicht: Datenblatt",2);openingView->setCurrentIndex(openingView->findData(initial.defaultView));layout->addWidget(openingView);
    auto* allowedViews=new QComboBox(&dialog);allowedViews->setObjectName("native-form-option-views-allowed");allowedViews->setAccessibleName("Erlaubte Ansichten (ViewsAllowed)");
    allowedViews->addItem("Erlaubte Ansichten: Formular und Datenblatt",0);allowedViews->addItem("Erlaubte Ansichten: Nur Formular",1);allowedViews->addItem("Erlaubte Ansichten: Nur Datenblatt",2);allowedViews->setCurrentIndex(allowedViews->findData(initial.viewsAllowed));layout->addWidget(allowedViews);
    auto* navigation=checkbox("native-form-option-navigation-buttons","Datensatznavigation anzeigen (NavigationButtons)",initial.navigationButtons);
    auto* allowFilters=checkbox("native-form-option-allow-filters","Benutzerfilter erlauben (AllowFilters)",initial.allowFilters);
    auto* marker=checkbox("native-form-option-record-selectors","Datensatzmarkierer anzeigen (RecordSelectors)",initial.recordSelectors);
    auto* center=checkbox("native-form-option-auto-center","Fenster beim Öffnen zentrieren (AutoCenter)",initial.autoCenter);
    auto* windowRow=new QHBoxLayout();
    auto* controlBox=new QCheckBox("Systemmenü (ControlBox)",&dialog);controlBox->setObjectName("native-form-option-control-box");controlBox->setChecked(initial.controlBox);windowRow->addWidget(controlBox);
    auto* closeButton=new QCheckBox("Schließen (CloseButton)",&dialog);closeButton->setObjectName("native-form-option-close-button");closeButton->setChecked(initial.closeButton);windowRow->addWidget(closeButton);
    layout->addLayout(windowRow);
    auto* minMax=new QComboBox(&dialog);minMax->setObjectName("native-form-option-min-max-buttons");minMax->setAccessibleName("Minimieren und Maximieren (MinMaxButtons)");
    minMax->addItems({"Fensterschaltflächen: Keine","Fensterschaltflächen: Minimieren","Fensterschaltflächen: Maximieren","Fensterschaltflächen: Beide"});minMax->setCurrentIndex(initial.minMaxButtons);layout->addWidget(minMax);
    auto* scroll=new QComboBox(&dialog);scroll->setObjectName("native-form-option-scroll-bars");scroll->setAccessibleName("Scrollleisten (ScrollBars)");
    scroll->addItems({"Scrollleisten: Keine","Scrollleisten: Horizontal","Scrollleisten: Vertikal","Scrollleisten: Beide"});scroll->setCurrentIndex(initial.scrollBars);layout->addWidget(scroll);
    auto* status=new QLabel(&dialog);status->setObjectName("native-form-options-status");status->setWordWrap(true);layout->addWidget(status);
    auto* buttons=new QDialogButtonBox(QDialogButtonBox::Ok|QDialogButtonBox::Cancel|QDialogButtonBox::RestoreDefaults,&dialog);buttons->setObjectName("native-form-options-buttons");layout->addWidget(buttons);
    std::optional<QJsonObject> result;
    QObject::connect(buttons,&QDialogButtonBox::rejected,&dialog,&QDialog::reject);
    QObject::connect(buttons->button(QDialogButtonBox::RestoreDefaults),&QPushButton::clicked,&dialog,[&] {edits->setChecked(writable);additions->setChecked(writable);deletions->setChecked(writable);entry->setChecked(false);preview->setChecked(false);snapshot->setChecked(false);cycle->setCurrentIndex(0);openingView->setCurrentIndex(0);allowedViews->setCurrentIndex(0);navigation->setChecked(true);allowFilters->setChecked(true);marker->setChecked(true);center->setChecked(false);controlBox->setChecked(true);closeButton->setChecked(true);minMax->setCurrentIndex(3);scroll->setCurrentIndex(3);status->clear();});
    QObject::connect(buttons,&QDialogButtonBox::accepted,&dialog,[&] {try {
        const linaccess::NativeFormOptions candidate{edits->isChecked(),additions->isChecked(),deletions->isChecked(),entry->isChecked(),preview->isChecked(),cycle->currentIndex(),snapshot->isChecked()?2:0,navigation->isChecked(),scroll->currentIndex(),marker->isChecked(),center->isChecked(),controlBox->isChecked(),closeButton->isChecked(),minMax->currentIndex(),allowFilters->isChecked(),openingView->currentData().toInt(),allowedViews->currentData().toInt()};validate(candidate);
        const auto defaults=linaccess::nativeFormOptions(QJsonValue(QJsonValue::Undefined),writable);
        result=candidate.definition()==defaults.definition()?QJsonObject{}:candidate.definition();dialog.accept();
    }catch(const std::exception& error){status->setText(QString::fromUtf8(error.what()));}});
    dialog.exec();return result;
}
struct DocumentFieldShape {QString source;QStringList columns;QVector<QString> types;};
DocumentFieldShape documentFieldShape(QSqlDatabase db,const QString& source) {
    const auto plan=linaccess::nativeSourceViewPlan(db,source);
    if(!plan.makeTable.isEmpty() || !plan.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive)) throw linaccess::VbaRuntimeError(3251,"Feldeigenschaften benötigen eine Auswahlabfrage.");
    DocumentFieldShape result;result.source=plan.source;result.columns=linaccess::accessQueryColumns(db,plan,&result.types);
    QSet<QString> names;for(const auto& column:result.columns) {if(column.isEmpty() || names.contains(column.toCaseFolded())) throw linaccess::VbaRuntimeError(5,"Mehrdeutige Feldnamen.");names.insert(column.toCaseFolded());}
    return result;
}
struct DocumentFieldRow {QString name,type,caption;std::optional<QString> format;QJsonObject options;QString lookupMode;std::optional<int> decimalPlaces;};
void checkNewDocumentFormat(const QString& mask,const QString& type) {
    if(mask.isEmpty()) return;
    if(mask.toUtf8().size()>1024 || !mask.isValidUtf16() || mask.contains(QChar::Null) || mask.contains('\n') || mask.contains('\r'))
        throw linaccess::VbaRuntimeError(5,"Das Format muss einzeilig sein und darf höchstens 1024 UTF-8-Bytes umfassen.");
    using linaccess::VbaValue;const auto declared=type.toUpper();std::vector<VbaValue> samples;
    if(declared.contains("DATE")) samples={VbaValue::dateSerial(45658.5)};
    else if(declared.startsWith("CURRENCY_")) samples={VbaValue::currency(123456),VbaValue::currency(-123456),VbaValue::currency(0)};
    else if(declared=="DECIMAL_EXACT") samples={linaccess::decimalLiteral("12.3456"),linaccess::decimalLiteral("-12.3456"),linaccess::decimalLiteral("0")};
    else if(declared.contains("BOOL") || declared=="BIT") samples={VbaValue::logical(true),VbaValue::logical(false)};
    else if(declared.contains("INT") || declared.contains("REAL") || declared.contains("DOUB") || declared.contains("FLOA") || declared=="NUMERIC") samples={VbaValue::numeric(12.3456),VbaValue::numeric(-12.3456),VbaValue::numeric(0)};
    else if(declared.contains("TEXT") || declared.contains("CHAR") || declared=="MEMO" || declared=="CLOB") samples={VbaValue::string("Ab12"),VbaValue::string("")};
    else throw linaccess::VbaRuntimeError(3251,"Der Feldtyp reicht für eine neue geprüfte Formatmaske nicht aus.");
    for(const auto& sample:samples) (void)linaccess::formatAccessValue(sample,mask.toUtf8().toStdString(),true);
}
std::optional<QList<DocumentFieldRow>> editDocumentFields(QWidget* owner,const QList<DocumentFieldRow>& initial,bool form) {
    if(initial.isEmpty() || initial.size()>255) throw linaccess::VbaRuntimeError(5,"Keine unterstützten Felder ausgewählt.");
    QDialog dialog(owner);dialog.setObjectName("native-document-field-dialog");dialog.setWindowTitle("Feldeigenschaften");dialog.resize(form?1180:960,440);
    auto* layout=new QVBoxLayout(&dialog);auto* help=new QLabel(form?
        "Beschriftung und Format ändern nur die Darstellung. Sperren und Tabstopp steuern die Bedienung; Passwortmaske verdeckt Zeichen, verschlüsselt aber keine Daten. Datumsfelder unterstützen die regionale Kurzdatumsmaske. Nachschlagen: bestehendes Feld beibehalten, Textfeld wählen oder erneut aus der Tabelle übernehmen. Dezimalstellen wirken bei numerischen Textfeldern mit vordefiniertem Format.":
        "Beschriftung und Format gelten für den Bericht, nicht für die Quelldaten. Gleiche aufeinanderfolgende Werte können ausgeblendet werden. Dezimalstellen wirken bei vordefinierten numerischen Formaten.",&dialog);
    help->setWordWrap(true);layout->addWidget(help);
    auto* grid=new QTableWidget(initial.size(),form?12:7,&dialog);grid->setObjectName("native-document-fields-grid");
    QStringList headers{"Feld","Typ","Beschriftung","Format"};if(form) headers<< "Gesperrt"<<"Aktiviert"<<"Tabstopp"<<"Eingabemaske"<<"Nachschlagen";else headers<<"Wiederholungen ausblenden"<<"Drucksichtbarkeit";headers<<"Dezimalstellen";if(form)headers<<"Hinweistext (ControlTipText)"<<"Enter: Neue Zeile";grid->setHorizontalHeaderLabels(headers);
    grid->horizontalHeader()->setSectionResizeMode(QHeaderView::ResizeToContents);grid->horizontalHeader()->setSectionResizeMode(2,QHeaderView::Stretch);grid->horizontalHeader()->setSectionResizeMode(3,QHeaderView::Stretch);
    for(int row=0;row<initial.size();++row) {
        const auto item=initial[row];for(int c=0;c<4;++c) {
            const QStringList values{item.name,item.type.isEmpty()?QString("Unbekannt"):item.type,item.caption,item.format.value_or(QString{})};
            auto* cell=new QTableWidgetItem(values[c]);if(c<2) cell->setFlags(cell->flags()&~Qt::ItemIsEditable);grid->setItem(row,c,cell);
        }
        if(form) {
            const QList<bool> checked{item.options.value("locked").toBool(false),item.options.value("enabled").toBool(true),item.options.value("tab_stop").toBool(true)};
            for(int c=4;c<7;++c) {auto* box=new QCheckBox(grid);box->setAccessibleName(headers[c]);box->setChecked(checked[c-4]);grid->setCellWidget(row,c,box);}
            const auto mask=item.options.value("input_mask").toString();
            if(linaccess::nativeFormDateMaskType(item.type)) {
                auto* choice=new QComboBox(grid);choice->setObjectName("native-bound-date-input-mask");choice->setAccessibleName(headers[7]);
                choice->addItem("Keine",QString{});choice->addItem("99/99/00;0",QString("99/99/00;0"));choice->addItem("Password",QString("Password"));
                choice->setCurrentIndex(qMax(0,choice->findData(mask)));grid->setCellWidget(row,7,choice);
            }else{
                auto* box=new QCheckBox(grid);box->setAccessibleName("Passwortmaske");box->setChecked(mask=="Password");
                grid->setCellWidget(row,7,box);
            }
            auto* lookup=new QComboBox(grid);lookup->setAccessibleName(headers[8]);lookup->setObjectName("native-form-lookup-mode");
            lookup->addItem("Beibehalten / automatisch",QString{});
            lookup->addItem("Textfeld",QString("text"));
            lookup->addItem("Nachschlagefeld neu übernehmen",QString("inherit"));
            lookup->setCurrentIndex(qMax(0,lookup->findData(item.lookupMode)));grid->setCellWidget(row,8,lookup);
            auto* controlTip=new QLineEdit(grid);controlTip->setObjectName("native-bound-control-tip-text");controlTip->setAccessibleName(headers[10]);
            controlTip->setMaxLength(255);controlTip->setText(item.options.value("control_tip_text").toString());grid->setCellWidget(row,10,controlTip);
            auto* enterBehavior=new QCheckBox(grid);enterBehavior->setObjectName("native-bound-enter-key-behavior");enterBehavior->setAccessibleName(headers[11]);
            const auto type=item.type.toUpper();const bool textType=type=="TEXT"||type.startsWith("VARCHAR")||type.startsWith("CHAR")||type=="CLOB";
            enterBehavior->setEnabled(textType);enterBehavior->setChecked(item.options.value("enter_key_behavior").toBool());grid->setCellWidget(row,11,enterBehavior);

        }else{
            auto* box=new QCheckBox(grid);box->setAccessibleName(headers[4]);box->setChecked(item.options.value("hide_duplicates").toBool());grid->setCellWidget(row,4,box);
            auto* display=new QComboBox(grid);display->setAccessibleName(headers[5]);display->addItem("Immer",0);display->addItem("Nur Druck",1);display->addItem("Nur Bildschirm",2);
            const int mode=item.options.value("display_when").toInt(0);if(display->findData(mode)<0)display->addItem("Nicht unterstützt",mode);
            display->setCurrentIndex(display->findData(mode));grid->setCellWidget(row,5,display);
        }
        auto* places=new QComboBox(grid);places->setObjectName("native-document-decimal-places");places->setAccessibleName("Dezimalstellen");
        places->addItem("Automatisch",255);for(int n=0;n<=15;++n)places->addItem(QString::number(n),n);
        places->setCurrentIndex(qMax(0,places->findData(item.decimalPlaces.value_or(255))));places->setEnabled(linaccess::nativeDocumentNumericPrecisionType(item.type));grid->setCellWidget(row,form?9:6,places);
    }
    layout->addWidget(grid,1);auto* status=new QLabel(&dialog);status->setObjectName("native-document-field-status");status->setWordWrap(true);layout->addWidget(status);
    auto* buttons=new QDialogButtonBox(QDialogButtonBox::Ok|QDialogButtonBox::Cancel,&dialog);buttons->setObjectName("native-document-field-buttons");layout->addWidget(buttons);
    std::optional<QList<DocumentFieldRow>> result;
    QObject::connect(buttons,&QDialogButtonBox::rejected,&dialog,&QDialog::reject);
    QObject::connect(buttons,&QDialogButtonBox::accepted,&dialog,[&] {try {
        QList<DocumentFieldRow> rows=initial;
        for(int row=0;row<rows.size();++row) {
            auto& field=rows[row];field.caption=grid->item(row,2)->text();
            if(field.caption.size()>1024 || !field.caption.isValidUtf16() || field.caption.contains(QChar::Null) || field.caption.contains('\r') || field.caption.contains('\n'))
                throw linaccess::VbaRuntimeError(5,"Ungültige Feldbeschriftung.");
            const auto format=grid->item(row,3)->text();
            if(format!=field.format.value_or(QString{})) {checkNewDocumentFormat(format,field.type);field.format=format;}
            auto* places=qobject_cast<QComboBox*>(grid->cellWidget(row,form?9:6));const int chosenPlaces=places->currentData().toInt();
            if(places->isEnabled()&&chosenPlaces!=field.decimalPlaces.value_or(255))field.decimalPlaces=chosenPlaces;
            if(form) {
                QJsonObject options;const auto checked=[&](int c){return qobject_cast<QCheckBox*>(grid->cellWidget(row,c))->isChecked();};
                if(checked(4))options.insert("locked",true);if(!checked(5))options.insert("enabled",false);if(!checked(6))options.insert("tab_stop",false);
                QString mask;
                if(auto* choice=qobject_cast<QComboBox*>(grid->cellWidget(row,7)))mask=choice->currentData().toString();
                else if(checked(7))mask="Password";
                if(mask=="Password"&&!format.isEmpty())throw linaccess::VbaRuntimeError(3251,"Passwortmaske und Format können nicht kombiniert werden.");
                if(!mask.isEmpty())options.insert("input_mask",mask);
                const auto tip=qobject_cast<QLineEdit*>(grid->cellWidget(row,10))->text();
                if(tip.size()>255||!tip.isValidUtf16()||tip.contains(QChar::Null)||tip.contains('\n')||tip.contains('\r'))
                    throw linaccess::VbaRuntimeError(5,"Ungültiger Hinweistext.");
                if(!tip.isEmpty())options.insert("control_tip_text",tip);
                field.lookupMode=qobject_cast<QComboBox*>(grid->cellWidget(row,8))->currentData().toString();
                auto* enterBehavior=qobject_cast<QCheckBox*>(grid->cellWidget(row,11));
                if(enterBehavior->isChecked()) {
                    if(!enterBehavior->isEnabled()||!mask.isEmpty()||!format.isEmpty()||field.lookupMode=="inherit")
                        throw linaccess::VbaRuntimeError(3251,"Enter: Neue Zeile benötigt ein einfaches Textfeld ohne Format oder Eingabemaske.");
                    options.insert("enter_key_behavior",true);
                }
                field.options=options;
                if(!mask.isEmpty()&&field.lookupMode=="inherit")throw linaccess::VbaRuntimeError(3251,"Eingabemaske und Nachschlagefeld können nicht kombiniert werden.");
            }else{field.options=QJsonObject{};if(qobject_cast<QCheckBox*>(grid->cellWidget(row,4))->isChecked())field.options.insert("hide_duplicates",true);
                const int mode=qobject_cast<QComboBox*>(grid->cellWidget(row,5))->currentData().toInt();if(mode<0||mode>2)throw linaccess::VbaRuntimeError(5,"Ungültige Drucksichtbarkeit");if(mode)field.options.insert("display_when",mode);
            }
        }
        result=std::move(rows);dialog.accept();
    }catch(const std::exception& error){status->setText(QString::fromUtf8(error.what()));}});
    dialog.exec();return result;
}
QString asText(const QVariant& value) {
    return value.isNull() ? QString{} : value.toString();
}
bool isSelect(const QString& sql) {
    return sql.trimmed().startsWith("SELECT ", Qt::CaseInsensitive)
        || sql.trimmed().startsWith("SELECT\n", Qt::CaseInsensitive);
}


}

MainWindow::~MainWindow() { disconnect(tabs_,nullptr,this,nullptr); linaccess::resetVbaProjectState(db_); }

MainWindow::MainWindow(QWidget* parent) : QMainWindow(parent) {
    setWindowTitle("LinAccess");
    resize(1260, 790);
    db_ = QSqlDatabase::addDatabase("QSQLITE", "linaccess-main");

    auto* splitter = new QSplitter(this);
    explorer_ = new QTreeWidget(splitter);
    explorer_->setObjectName("database-explorer");
    explorer_->setAccessibleName("Datenbankobjekte");
    explorer_->installEventFilter(this);
    explorer_->setHeaderHidden(true);
    explorer_->setMinimumWidth(220);
    tabs_ = new QTabWidget(splitter);
    tabs_->setTabsClosable(true);
    tabs_->installEventFilter(this); tabs_->tabBar()->installEventFilter(this);
    connect(tabs_,&QTabWidget::currentChanged,this,[this] {
        auto* focus=QApplication::focusWidget();
        if(!tabs_->currentWidget()) activeDataPage_.clear();
        else if(focus && (focus==tabs_ || tabs_->isAncestorOf(focus))) activeDataPage_=tabs_->currentWidget();
    });
    splitter->addWidget(explorer_);
    splitter->addWidget(tabs_);
    splitter->setStretchFactor(1, 1);
    setCentralWidget(splitter);
    connect(tabs_, &QTabWidget::tabCloseRequested, this, [this](int index) {
        QWidget* page = tabs_->widget(index);
        if(!canCloseDataPage(page)) return;
        tabs_->removeTab(index); page->hide();
        for(auto* model:page->findChildren<QSqlTableModel*>()) model->clear();
        page->deleteLater();
    });
    connect(explorer_, &QTreeWidget::itemDoubleClicked,
            this, &MainWindow::openExplorerItem);
    explorer_->setContextMenuPolicy(Qt::CustomContextMenu);
    connect(explorer_,&QTreeWidget::customContextMenuRequested,this,&MainWindow::showExplorerContextMenu);

    auto* toolbar = addToolBar("Projekt");
    auto action = [this, toolbar](QMenu* menu, const QString& label, auto callback) {
        auto* item = toolbar->addAction(label);
        menu->addAction(item);
        connect(item, &QAction::triggered, this, callback);
        return item;
    };
    auto* fileMenu=menuBar()->addMenu("&Datei");
    fileMenu->setObjectName("project-file-menu");
    auto* createProject=action(fileMenu,"Neu", [this] { newDatabase(); });
    auto* openProject=action(fileMenu,"Öffnen", [this] { chooseDatabase(); });
    createProject->setObjectName("project-new"); createProject->setShortcut(QKeySequence::New);
    openProject->setObjectName("project-open"); openProject->setShortcut(QKeySequence::Open);
    action(fileMenu,"Access untersuchen", [this] { inspectAccess(); });
    action(fileMenu,"Bridge-Export öffnen", [this] { inspectBridgeExport(); });
    auto* conditionalReference=fileMenu->addAction("Access-Formatierungsreferenz ergänzen...");
    conditionalReference->setObjectName("native-conditional-reference-import");
    connect(conditionalReference,&QAction::triggered,this,[this]{inspectConditionalReference();});
    action(fileMenu,"Makros aus MDB ergänzen", [this] {
        if(!hasProject()) return;
        const auto path=QFileDialog::getOpenFileName(this,"Jet-4-Makros prüfen",{},"Microsoft Access (*.mdb *.MDB)");
        if(path.isEmpty()) return;
        BridgeImporter dialog(path,db_,this);
        dialog.exec();
        refreshExplorer();
    });
    auto* importCsv=fileMenu->addAction("CSV in ausgewählte Tabelle importieren...");importCsv->setObjectName("native-csv-import");
    auto* exportCsv=fileMenu->addAction("Ausgewählte Tabelle/Abfrage als CSV exportieren...");exportCsv->setObjectName("native-csv-export");
    connect(importCsv,&QAction::triggered,this,[this]{transferSelectedText(true);});connect(exportCsv,&QAction::triggered,this,[this]{transferSelectedText(false);});
    auto* importXml=fileMenu->addAction("XML in ausgewählte Tabelle importieren...");importXml->setObjectName("native-xml-import");
    auto* exportData=fileMenu->addAction("Ausgewählte Tabelle/Abfrage als HTML, RTF oder XML exportieren...");exportData->setObjectName("native-formatted-export");
    connect(importXml,&QAction::triggered,this,[this]{transferSelectedFormattedData(true);});connect(exportData,&QAction::triggered,this,[this]{transferSelectedFormattedData(false);});
    connect(fileMenu,&QMenu::aboutToShow,this,[this,importCsv,exportCsv,importXml,exportData]{const auto* item=explorer_->currentItem();const auto kind=item?item->data(0,Qt::UserRole).toString():QString{};const bool table=db_.isOpen()&&kind=="table",data=db_.isOpen()&&(kind=="table"||kind=="query");importCsv->setEnabled(table);importXml->setEnabled(table);exportCsv->setEnabled(data);exportData->setEnabled(data);});
    fileMenu->addSeparator();
    auto* printData=fileMenu->addAction("Datenblatt &drucken...\tStrg+P"); printData->setObjectName("datasheet-print");
    auto* pdfData=fileMenu->addAction("Datenblatt als PDF..."); pdfData->setObjectName("datasheet-pdf");
    auto* previewData=fileMenu->addAction("Datenblatt-Seitenansicht..."); previewData->setObjectName("datasheet-preview");
    auto* setupData=fileMenu->addAction("Datenblatt: Seite einrichten..."); setupData->setObjectName("datasheet-page-setup");
    connect(setupData,&QAction::triggered,this,[this] {
        const QPointer<MainWindow> self=this; const auto result=setupDatasheetPage();
        if(self) if(const int error=result.value("error").toInt()) self->statusBar()->showMessage(result.value("description").toString()+" ("+QString::number(error)+")",10000);
    });
    connect(previewData,&QAction::triggered,this,[this] {
        const QPointer<MainWindow> self=this; const auto result=previewDatasheet();
        if(self) if(const int error=result.value("error").toInt()) self->statusBar()->showMessage(result.value("description").toString()+" ("+QString::number(error)+")",10000);
    });
    const auto outputData=[this](bool pdf) {
        const QPointer<MainWindow> self=this;
        const auto result=outputDatasheet(pdf);
        if(self) if(const int error=result.value("error").toInt()) self->statusBar()->showMessage(result.value("description").toString()+" ("+QString::number(error)+")",10000);
    };
    connect(printData,&QAction::triggered,this,[outputData] { outputData(false); });
    connect(pdfData,&QAction::triggered,this,[outputData] { outputData(true); });
    connect(fileMenu,&QMenu::aboutToShow,this,[this,printData,pdfData,previewData,setupData] {
        const bool enabled=activeDataPage_ && tabs_->currentWidget()==activeDataPage_ && !activePreviewDocument()
            && AccessFormPreview::databaseWindowActive(this) && !QApplication::activeModalWidget() && !datasheetOutputActive_;
        printData->setEnabled(enabled); pdfData->setEnabled(enabled); previewData->setEnabled(enabled); setupData->setEnabled(enabled);
    });
    fileMenu->addAction("Beenden",this,[this] { close(); });
    const auto activeForm=[this]() -> QPointer<AccessFormPreview> {
        if(!db_.isOpen()||QApplication::activeModalWidget())return {};
        const auto* active=activePreviewDocument();
        for(const auto& candidate:AccessFormPreview::projectDocuments(db_))
            if(candidate&&candidate==active&&candidate->documentKind()==linaccess::AccessDocumentKind::Form)return candidate;
        return {};
    };
    const auto activeDataForm=[this,activeForm]() -> QPointer<AccessFormPreview> {
        const auto root=activeForm();if(!root)return {};
        auto* focus=QApplication::focusWidget();
        bool menuFocus=!focus||focus==this||focus==menuBar();
        for(auto* ancestor=focus;ancestor&&!menuFocus;ancestor=ancestor->parentWidget())
            if(ancestor==menuBar())menuFocus=true;
        if(menuFocus)focus=root->focusWidget();
        if(auto* child=root->focusedReadOnlyDatasheetChild(focus))return child;
        return root;
    };
    auto* editMenu=linaccess::addNativeEditMenu(menuBar(),this,activeDataForm);
    struct MenuDocumentTarget {bool formScope{};QPointer<AccessFormPreview> form;QPointer<QWidget> page;QPointer<QLineEdit> textEditor;QPointer<QMenu> textMenu;};
    auto searchTarget=std::make_shared<MenuDocumentTarget>();
    const auto invokeDataMenu=[this,activeDataForm](const std::shared_ptr<MenuDocumentTarget>& target,int code) {
        if(target->formScope) {
            const auto form=activeDataForm();
            if(!form||form!=target->form)return;
            try {
                if(target->textMenu) {
                    const auto editor=linaccess::nativeEditFocusedFormText(form,this,target->textMenu);
                    if(!editor||editor!=target->textEditor||!form->canRunFormTextRecordCommand(code,editor))return;
                    form->runFormTextRecordCommand(code,editor);
                } else {
                    if(!form->canRunFormDatasheetEditCommand(code))return;
                    form->runFormDatasheetEditCommand(code);
                }
            }
            catch(const linaccess::VbaRuntimeError& error){statusBar()->showMessage(QString::fromUtf8(error.what())+" ("+QString::number(error.number)+")",10000);}
            return;
        }
        if(target->page&&target->page==activeDataPage_&&tabs_->currentWidget()==target->page&&!activePreviewDocument()&&AccessFormPreview::databaseWindowActive(this)) {
            const auto result=dispatchTableCommand(code);
            if((code==208||code==277||code==93||code==144)&&result.value("error").toInt())
                statusBar()->showMessage(result.value("description").toString()+" ("+result.value("error").toString()+")",10000);
        }
    };
    editMenu->addSeparator();
    auto* findTable=editMenu->addAction("&Suchen...\tStrg+F"); findTable->setObjectName("table-find"); findTable->setEnabled(false);
    auto* replaceTable=editMenu->addAction("&Ersetzen...\tStrg+H"); replaceTable->setObjectName("table-replace"); replaceTable->setEnabled(false);
    connect(replaceTable,&QAction::triggered,this,[invokeDataMenu,searchTarget] {invokeDataMenu(searchTarget,29);});
    auto* findNext=editMenu->addAction("&Weitersuchen\tUmschalt+F4"); findNext->setObjectName("table-find-next"); findNext->setEnabled(false);
    connect(findTable,&QAction::triggered,this,[invokeDataMenu,searchTarget] {invokeDataMenu(searchTarget,30);});
    connect(findNext,&QAction::triggered,this,[invokeDataMenu,searchTarget] {invokeDataMenu(searchTarget,341);});
    connect(editMenu,&QMenu::aboutToShow,this,[this,editMenu,activeDataForm,searchTarget,findTable,findNext,replaceTable] {
        *searchTarget={};
        if(const auto form=activeDataForm();form&&linaccess::nativeEditFocusedFormGrid(form,this,editMenu)) {
            searchTarget->formScope=true;searchTarget->form=form;
            findTable->setEnabled(form->canRunFormDatasheetEditCommand(30));
            replaceTable->setEnabled(form->canRunFormDatasheetEditCommand(29));
            findNext->setEnabled(form->canRunFormDatasheetEditCommand(341));
            return;
        } else if(form) {
            auto* editor=linaccess::nativeEditFocusedFormText(form,this,editMenu);
            searchTarget->formScope=true;searchTarget->form=form;searchTarget->textEditor=editor;searchTarget->textMenu=editMenu;
            findTable->setEnabled(form->canRunFormTextRecordCommand(30,editor));
            replaceTable->setEnabled(form->canRunFormTextRecordCommand(29,editor));
            findNext->setEnabled(form->canRunFormTextRecordCommand(341,editor));
            return;
        }
        linaccess::AccessTableView* view=nullptr;
        if(!activePreviewDocument() && AccessFormPreview::databaseWindowActive(this) && activeDataPage_ && tabs_->currentWidget()==activeDataPage_)
            for(auto* candidate:activeDataPage_->findChildren<QTableView*>()) if((view=dynamic_cast<linaccess::AccessTableView*>(candidate))) break;
        const auto* model=view ? qobject_cast<linaccess::AccessTableModel*>(view->model()) : nullptr;
        if(view)searchTarget->page=activeDataPage_;
        bool textColumn=false;
        if(model) for(int column=0;column<model->columnCount();++column) if(!view->isColumnHidden(column) && model->isSearchableColumn(column)) { textColumn=true; break; }
        bool replaceColumn=false;
        if(model && !model->isReadOnly()) for(int column=0;column<model->columnCount();++column)
            if(!view->isColumnHidden(column) && model->isTextColumn(column)) { replaceColumn=true; break; }
        replaceTable->setEnabled(replaceColumn && !QApplication::activeModalWidget());
        findTable->setEnabled(textColumn && !QApplication::activeModalWidget());
        findNext->setEnabled(view && view->hasFindText() && !QApplication::activeModalWidget());
    });
    auto* viewMenu=menuBar()->addMenu("&Ansicht");viewMenu->setObjectName("native-view-menu");
    auto* formView=viewMenu->addAction("Formularansicht");formView->setObjectName("native-form-view");
    auto* datasheetView=viewMenu->addAction("Datenblattansicht");datasheetView->setObjectName("native-form-datasheet-view");

    auto* saveFormLayout=new QAction("Formular &speichern\tStrg+S",fileMenu);saveFormLayout->setObjectName("native-form-layout-save");fileMenu->insertAction(printData,saveFormLayout);
    const auto updateSaveFormLayout=[activeForm,saveFormLayout] {const auto form=activeForm();saveFormLayout->setEnabled(form&&form->canSaveFormDatasheetLayout());};
    updateSaveFormLayout();connect(fileMenu,&QMenu::aboutToShow,this,updateSaveFormLayout);
    connect(saveFormLayout,&QAction::triggered,this,[this,activeForm,updateSaveFormLayout] {
        if(const auto form=activeForm())try{form->saveFormDatasheetLayout();}
        catch(const std::exception& error){statusBar()->showMessage(QString::fromUtf8(error.what()),10000);}
        updateSaveFormLayout();
    });
    const auto updateFormView=[activeForm,formView,datasheetView] {
        const auto form=activeForm();formView->setEnabled(form&&form->canSwitchFormView(0));datasheetView->setEnabled(form&&form->canSwitchFormView(2));
    };
    const auto switchView=[this,activeForm,updateFormView](int view) {
        if(const auto form=activeForm())try{form->switchFormView(view);}
        catch(const linaccess::VbaRuntimeError& error){statusBar()->showMessage(QString::fromUtf8(error.what())+" ("+QString::number(error.number)+")",10000);}
        updateFormView();
    };
    updateFormView();connect(viewMenu,&QMenu::aboutToShow,this,updateFormView);
    connect(formView,&QAction::triggered,this,[switchView]{switchView(0);});
    connect(datasheetView,&QAction::triggered,this,[switchView]{switchView(2);});
    viewMenu->addSeparator();
    auto* dependencies=viewMenu->addAction("Objektabhängigkeiten anzeigen...");dependencies->setObjectName("native-object-dependencies");
    const auto canDependencies=[this] {const auto* item=explorer_->currentItem();return db_.isOpen() && item && !QApplication::activeModalWidget() && QSet<QString>{"table","query","form","report"}.contains(item->data(0,Qt::UserRole).toString());};
    const auto updateDependencies=[dependencies,canDependencies] {dependencies->setEnabled(canDependencies());};
    updateDependencies();connect(explorer_,&QTreeWidget::currentItemChanged,this,updateDependencies);connect(viewMenu,&QMenu::aboutToShow,this,updateDependencies);
    connect(dependencies,&QAction::triggered,this,[this,canDependencies] {if(canDependencies()) {const auto* item=explorer_->currentItem();showObjectDependencies(item->data(0,Qt::UserRole).toString(),item->text(0));}});

    auto* objectMenu=menuBar()->addMenu("&Einfügen");
    objectMenu->setObjectName("project-insert-menu");
    toolbar->addSeparator();
    action(objectMenu,"+ Tabelle", [this] { newTable(); });
    action(objectMenu,"+ Abfrage", [this] { editQuery(); });
    action(objectMenu,"+ Formular", [this] { editForm(); });
    action(objectMenu,"+ Bericht", [this] { editReport(); });
    action(objectMenu,"+ Makro", [this] { editMacro(); });
    action(objectMenu,"+ Modul", [this] { editModule(); });
    action(objectMenu,"+ Klasse", [this] { editClass(); });
    auto* formatMenu=menuBar()->addMenu("&Format");formatMenu->setObjectName("native-format-menu");
    auto* columnWidth=formatMenu->addAction("Spaltenbreite...");columnWidth->setObjectName("native-form-column-width");
    auto* rowHeight=formatMenu->addAction("Zeilenhöhe...");rowHeight->setObjectName("native-form-row-height");
    auto* hideColumn=formatMenu->addAction("Spalte ausblenden");hideColumn->setObjectName("native-form-column-hide");
    auto* unhideColumn=formatMenu->addAction("Spalten einblenden...");unhideColumn->setObjectName("native-form-column-unhide");
    const auto updateFormat=[activeForm,columnWidth,rowHeight,hideColumn,unhideColumn] {
        const auto form=activeForm();
        columnWidth->setEnabled(form&&form->canRunFormDatasheetFormatCommand(117));
        rowHeight->setEnabled(form&&form->canRunFormDatasheetFormatCommand(116));
        hideColumn->setEnabled(form&&form->canRunFormDatasheetFormatCommand(79));
        unhideColumn->setEnabled(form&&form->canRunFormDatasheetFormatCommand(80));
    };
    const auto runFormat=[this,activeForm,updateFormat](int code) {
        if(const auto form=activeForm())try{form->runFormDatasheetFormatCommand(code);}
        catch(const linaccess::VbaRuntimeError& error){statusBar()->showMessage(QString::fromUtf8(error.what())+" ("+QString::number(error.number)+")",10000);}
        updateFormat();
    };
    connect(columnWidth,&QAction::triggered,this,[runFormat]{runFormat(117);});
    connect(rowHeight,&QAction::triggered,this,[runFormat]{runFormat(116);});
    connect(hideColumn,&QAction::triggered,this,[runFormat]{runFormat(79);});
    connect(unhideColumn,&QAction::triggered,this,[runFormat]{runFormat(80);});
    updateFormat();connect(formatMenu,&QMenu::aboutToShow,this,updateFormat);
    auto* debugOutput=new QDockWidget("Debug-Ausgabe",this);debugOutput->setObjectName("native-debug-output-dock");debugOutput->setWidget(createNativeDebugOutputView(debugOutput,"native-debug-output"));addDockWidget(Qt::BottomDockWidgetArea,debugOutput);debugOutput->hide();auto* debugOutputAction=debugOutput->toggleViewAction();debugOutputAction->setObjectName("native-debug-output-toggle");viewMenu->addAction(debugOutputAction);
    auto* renameTable=viewMenu->addAction("Tabelle &umbenennen...");renameTable->setObjectName("native-table-rename");
    connect(renameTable,&QAction::triggered,this,[this] {
        const auto* item=explorer_->currentItem();if(!item || item->data(0,Qt::UserRole).toString()!="table" || QApplication::activeModalWidget() || !db_.isOpen()) return;const auto oldName=item->text(0);
        for(auto* model:findChildren<linaccess::AccessTableModel*>()) if(model->tableName().compare(oldName,Qt::CaseInsensitive)==0) {messageError(this,"Schließen Sie die Tabelle und zugehörige bearbeitbare Abfragen vor dem Umbenennen.");return;}
        QInputDialog input(this);input.setObjectName("native-table-rename");input.setWindowTitle("Tabelle umbenennen");input.setLabelText("Neuer Tabellenname. Gespeicherte Access-Abfragen und Formularbindungen müssen anschließend angepasst werden.");input.setTextValue(oldName);if(auto* editor=input.findChild<QLineEdit*>()) editor->setMaxLength(64);if(input.exec()!=QDialog::Accepted) return;const auto newName=input.textValue().trimmed();if(newName==oldName) return;
        try {linaccess::makeDaoDatabase(db_)->member("TableDefs",{linaccess::VbaValue::string(oldName.toStdString())}).object->assign("Name",linaccess::VbaValue::string(newName.toStdString()));}
        catch(const linaccess::DaoStoredSchemaChange& error) {refreshExplorer();messageError(this,"Tabelle wurde umbenannt. Bitte das Projekt neu öffnen.\n"+QString::fromUtf8(error.what()));return;}catch(const std::exception& error) {messageError(this,QString::fromUtf8(error.what()));return;}
        refreshExplorer();for(auto* entry:explorer_->findItems(newName,Qt::MatchExactly|Qt::MatchRecursive,0)) if(entry->data(0,Qt::UserRole).toString()=="table") {explorer_->setCurrentItem(entry);break;}statusBar()->showMessage("Tabelle umbenannt: "+newName);
    });
    connect(viewMenu,&QMenu::aboutToShow,this,[this,renameTable] {const auto* item=explorer_->currentItem();renameTable->setEnabled(db_.isOpen() && item && item->data(0,Qt::UserRole).toString()=="table" && !QApplication::activeModalWidget());});
    auto* openQueryResult=viewMenu->addAction("Abfrage als schreibgeschütztes Datenblatt öffnen");openQueryResult->setObjectName("native-query-open-readonly");
    const auto canOpenQueryResult=[this] {
        const auto* item=explorer_->currentItem();
        return db_.isOpen() && item && item->data(0,Qt::UserRole).toString()=="query"
            && !QApplication::activeModalWidget() && queryExecutionDepth_==0 && !property("la_module_project_closing").toBool();
    };
    const auto updateQueryResult=[openQueryResult,canOpenQueryResult] {openQueryResult->setEnabled(canOpenQueryResult());};
    openQueryResult->setEnabled(false);
    connect(explorer_,&QTreeWidget::currentItemChanged,this,updateQueryResult);
    connect(viewMenu,&QMenu::aboutToShow,this,updateQueryResult);
    connect(openQueryResult,&QAction::triggered,this,[this,canOpenQueryResult] {
        if(!canOpenQueryResult()) return;
        const auto name=explorer_->currentItem()->text(0);
        // An explicit switch to read-only first validates and commits any
        // active draft through the same normal tab-close path.
        if(auto* existing=findOpenQuery(name);existing && existing->property("la_query_data_mode").toInt()!=2) {
            const auto closed=closeQueryDocument(1,name,0);
            if(closed.value("error").toInt()) {statusBar()->showMessage(closed.value("description").toString());return;}
        }
        // Reuse the actual DoCmd.OpenQuery read-only document path. It
        // rejects action/make-table queries before execution and prompts
        // for declared parameters before creating a result tab.
        const auto result=openQueryDocument(name,0,2);
        if(const int error=result.value("error").toInt()) {
            if(error==2501) statusBar()->showMessage(result.value("description").toString());
            else messageError(this,result.value("description").toString());
        }
    });
    auto* openQueryDefault=viewMenu->addAction("Abfrage öffnen");openQueryDefault->setObjectName("native-query-open-default");
    auto* editQueryDesign=viewMenu->addAction("Abfrageentwurf bearbeiten...");editQueryDesign->setObjectName("native-query-edit");
    const auto canEditImportedQuery=[this] {
        const auto* item=explorer_->currentItem();
        if(!db_.isOpen()||!item||QApplication::activeModalWidget()||queryExecutionDepth_>0
                ||property("la_module_project_closing").toBool()||tabs_->count()||hasLoadedOverlayDocument(db_)
                ||item->data(0,Qt::UserRole).toString()!="access_artifact"||item->data(0,Qt::UserRole+2).toString()!="query")return false;
        try {
            const auto original=linaccess::findImportedQueryCopy(db_,item->data(0,Qt::UserRole+3).toString());
            return original&&original->id==item->data(0,Qt::UserRole+1).toLongLong();
        }catch(const std::exception&){return false;}
    };
    const auto updateQueryActions=[canOpenQueryResult,canEditImportedQuery,openQueryDefault,editQueryDesign] {
        openQueryDefault->setEnabled(canOpenQueryResult());editQueryDesign->setEnabled(canOpenQueryResult()||canEditImportedQuery());
    };
    updateQueryActions();connect(explorer_,&QTreeWidget::currentItemChanged,this,updateQueryActions);connect(viewMenu,&QMenu::aboutToShow,this,updateQueryActions);
    connect(openQueryDefault,&QAction::triggered,this,[this,canOpenQueryResult] {if(canOpenQueryResult()) openNavigatorQuery(explorer_->currentItem()->text(0));});
    connect(editQueryDesign,&QAction::triggered,this,[this,canOpenQueryResult,canEditImportedQuery] {
        if(canOpenQueryResult())editQuery(explorer_->currentItem()->text(0));
        else if(canEditImportedQuery())editQuery(explorer_->currentItem()->data(0,Qt::UserRole+3).toString());
    });
    auto* renameQuery=viewMenu->addAction("Abfrage umbenennen...");renameQuery->setObjectName("native-query-rename");
    connect(renameQuery,&QAction::triggered,this,[this] {
        const auto* item=explorer_->currentItem();if(!item || item->data(0,Qt::UserRole).toString()!="query" || QApplication::activeModalWidget() || !db_.isOpen()) return;const auto oldName=item->text(0);
        if(findOpenQuery(oldName)) {messageError(this,"Schließen Sie die Abfrage vor dem Umbenennen.");return;}
        try {
            bool owned=false;(void)linaccess::accessQuerySource(db_,oldName,nullptr,&owned,true);if(!owned) throw linaccess::VbaRuntimeError(3251,"Importierte Abfragen können noch nicht umbenannt werden.");
            const auto definition=linaccess::makeDaoDatabase(db_)->member("QueryDefs",{linaccess::VbaValue::string(oldName.toStdString())}).object;
            QInputDialog input(this);input.setObjectName("native-query-rename");input.setWindowTitle("Abfrage umbenennen");input.setLabelText("Neuer Abfragename. Verweise in anderen Abfragen, Formularen, Berichten und VBA müssen anschließend angepasst werden.");input.setTextValue(oldName);if(auto* editor=input.findChild<QLineEdit*>()) editor->setMaxLength(64);if(input.exec()!=QDialog::Accepted) return;const auto newName=input.textValue().trimmed();if(newName==oldName) return;
            definition->assign("Name",linaccess::VbaValue::string(newName.toStdString()));refreshExplorer();for(auto* entry:explorer_->findItems(newName,Qt::MatchExactly|Qt::MatchRecursive,0)) if(entry->data(0,Qt::UserRole).toString()=="query") {explorer_->setCurrentItem(entry);break;}statusBar()->showMessage("Abfrage umbenannt: "+newName);
        }catch(const std::exception& error) {messageError(this,QString::fromUtf8(error.what()));}
    });
    connect(viewMenu,&QMenu::aboutToShow,this,[this,renameQuery] {const auto* item=explorer_->currentItem();bool owned=false;if(db_.isOpen() && item && item->data(0,Qt::UserRole).toString()=="query" && !QApplication::activeModalWidget()) try {(void)linaccess::accessQuerySource(db_,item->text(0),nullptr,&owned,true);}catch(const std::exception&) {}renameQuery->setEnabled(owned);});
    auto* repairQuery=viewMenu->addAction("Abfrage umbenennen und direkte Datenquellen korrigieren...");repairQuery->setObjectName("native-query-rename-repair");
    const auto canRepair=[this] {
        const auto* item=explorer_->currentItem();return db_.isOpen() && item && item->data(0,Qt::UserRole).toString()=="query" && !QApplication::activeModalWidget() && !queryExecutionDepth_ && !macroExecutionDepth_ && !linaccess::nativeProjectMacrosActive(db_);
    };
    const auto updateRepair=[repairQuery,canRepair] {repairQuery->setEnabled(canRepair());};updateRepair();connect(explorer_,&QTreeWidget::currentItemChanged,this,updateRepair);connect(viewMenu,&QMenu::aboutToShow,this,updateRepair);
    connect(repairQuery,&QAction::triggered,this,[this,canRepair] {
        if(!canRepair()) return;const auto name=explorer_->currentItem()->text(0),identity=db_.databaseName();const auto generation=property("la_project_generation");
        const auto closed=[this] {
            for(int i=0;i<tabs_->count();++i) if(tabs_->widget(i)->property("la_project_object_kind").toString()=="query") return false;
            for(const auto& type:{QString("form"),QString("report")}) for(const auto& object:objectNames(type)) if(AccessFormPreview::projectObjectLoaded(db_,type=="form" ? linaccess::AccessDocumentKind::Form : linaccess::AccessDocumentKind::Report,object)) return false;
            return AccessFormPreview::projectDocuments(db_).isEmpty();
        };
        try {
            if(!closed()) throw linaccess::VbaRuntimeError(3251,"Alle geöffneten Abfragen, Formulare und Berichte vor der Verweiskorrektur schließen.");
            const auto before=linaccess::findNativeDocument(db_,"query",name);if(!before) throw linaccess::VbaRuntimeError(7874,"Eigene Abfrage nicht gefunden.");
            QInputDialog input(this);input.setObjectName("native-query-rename-repair-dialog");input.setWindowTitle("Abfrage umbenennen und direkte Verweise korrigieren");
            input.setLabelText("Neuer Name. Nur eindeutige direkte Formulardatenquellen und einquellige, unqualifizierte SELECT-Quellen nativer Entwürfe werden korrigiert. VBA, Makros, komplexe/indirekte oder importierte Verweise bleiben unverändert.");input.setTextValue(name);if(auto* e=input.findChild<QLineEdit*>()) e->setMaxLength(64);if(input.exec()!=QDialog::Accepted) return;
            if(!db_.isOpen() || db_.databaseName()!=identity || property("la_project_generation")!=generation || !closed()) throw linaccess::VbaRuntimeError(3420,"Projekt oder geöffnete Dokumente haben sich geändert.");
            const auto current=linaccess::findNativeDocument(db_,"query",name);if(!current || current->name!=before->name || current->definition!=before->definition) throw linaccess::VbaRuntimeError(3420,"Abfrage wurde zwischenzeitlich geändert.");
            const auto next=input.textValue().trimmed();const auto repaired=linaccess::renameNativeQueryAndDirectSources(db_,name,next);refreshExplorer();
            for(auto* item:explorer_->findItems(next,Qt::MatchExactly|Qt::MatchRecursive,0)) if(item->data(0,Qt::UserRole).toString()=="query") {explorer_->setCurrentItem(item);break;}
            statusBar()->showMessage(QString("Abfrage umbenannt; %1 direkte Entwürfe korrigiert. Andere Verweise bleiben unverändert.").arg(repaired.size()));
        }catch(const std::exception& error) {messageError(this,QString::fromUtf8(error.what()));}
    });
    const auto documentSelection=[this](bool copy) {
        const auto* item=explorer_->currentItem();
        if(!db_.isOpen() || !item || QApplication::activeModalWidget() || queryExecutionDepth_>0) return false;
        const auto kind=item->data(0,Qt::UserRole).toString();
        if(copy && kind=="access_artifact" && item->data(0,Qt::UserRole+2).toString()=="query") try {
            const auto imported=linaccess::findImportedQueryCopy(db_,item->data(0,Qt::UserRole+3).toString());
            return imported && imported->id==item->data(0,Qt::UserRole+1).toLongLong();
        }catch(const std::exception&) {return false;}
        if(copy && kind=="table") try {
            const auto fields=linaccess::nativeTableFieldDisplayProperties(db_,item->text(0));return !fields.isEmpty();
        }catch(const std::exception&) {return false;}
        return kind=="form" || kind=="report" || kind=="macro" || (copy && kind=="query");
    };
    const auto documentOperation=[this,documentSelection](linaccess::NativeDocumentMutation mutation) {
        const bool copy=mutation==linaccess::NativeDocumentMutation::Copy,remove=mutation==linaccess::NativeDocumentMutation::Delete;
        if(!documentSelection(copy)) return;
        const auto* item=explorer_->currentItem();
        const bool importedSelection=copy && item->data(0,Qt::UserRole).toString()=="access_artifact";
        const auto kind=importedSelection ? item->data(0,Qt::UserRole+2).toString() : item->data(0,Qt::UserRole).toString();
        const auto name=importedSelection ? item->data(0,Qt::UserRole+3).toString() : item->text(0);
        const auto selectedId=importedSelection ? item->data(0,Qt::UserRole+1).toLongLong() : 0;
        const auto identity=db_.databaseName();const auto generation=property("la_project_generation");
        const auto loaded=[&] {return !copy && AccessFormPreview::projectObjectLoaded(db_,kind=="form" ? linaccess::AccessDocumentKind::Form : linaccess::AccessDocumentKind::Report,name);};
        try {
            if(kind=="macro") {
                if(remove) return; // Macro deletion has its own confirmation below.
                const auto revision=linaccess::readNativeMacroRevision(db_,name);
                if(!revision) throw linaccess::VbaRuntimeError(2485,"Eigenes Makro ist nicht verfügbar.");
                QInputDialog input(this);input.setObjectName(copy ? "native-document-copy-dialog" : "native-document-rename-dialog");
                input.setWindowTitle(copy ? "Makroobjekt kopieren" : "Makroobjekt umbenennen");
                input.setLabelText("Neuer Name für das vollständige Makro mit allen Teilmakros. Verweise bleiben unverändert. AutoExec wird beim vertrauenswürdigen Projektstart automatisch ausgeführt.");
                input.setTextValue(copy ? name.left(58)+" Kopie" : name);if(auto* editor=input.findChild<QLineEdit*>()) editor->setMaxLength(64);
                if(input.exec()!=QDialog::Accepted) return;
                if(!db_.isOpen() || db_.databaseName()!=identity || property("la_project_generation")!=generation) throw linaccess::VbaRuntimeError(3420,"Das Projekt hat sich geändert.");
                const auto target=linaccess::changeNativeMacro(db_,*revision,input.textValue(),copy);refreshExplorer();
                for(auto* item:explorer_->findItems(target,Qt::MatchExactly|Qt::MatchRecursive,0)) if(item->data(0,Qt::UserRole).toString()==kind) {explorer_->setCurrentItem(item);break;}
                statusBar()->showMessage(copy ? "Makro kopiert: "+target : "Makro umbenannt: "+target);return;
            }
            if(copy && kind=="table") {
                const auto held=linaccess::makeDaoDatabase(db_)->member("TableDefs",{linaccess::VbaValue::string(name.toStdString())}).object;
                QInputDialog input(this);input.setObjectName("native-document-copy-dialog");input.setWindowTitle("Tabelle kopieren");
                input.setLabelText("Name für die Kopie der gespeicherten Tabellenstruktur und Daten. Verknüpfte Tabellen/Beziehungen werden noch nicht kopiert.");
                input.setTextValue(name.left(58)+" Kopie");if(auto* editor=input.findChild<QLineEdit*>()) editor->setMaxLength(64);
                if(input.exec()!=QDialog::Accepted) return;
                if(!db_.isOpen() || db_.databaseName()!=identity || property("la_project_generation")!=generation || QString::fromStdString(held->member("Name",{}).asText())!=name)
                    throw linaccess::VbaRuntimeError(3420,"Die gewählte Quelltabelle hat sich geändert.");
                const auto result=copyDatabaseObject(input.textValue(),0,name);if(const int error=result.value("error").toInt()) throw linaccess::VbaRuntimeError(error,result.value("description").toString().toStdString());
                statusBar()->showMessage("Tabelle kopiert: "+input.textValue());return;
            }
            const auto imported=importedSelection ? linaccess::findImportedQueryCopy(db_,name) : std::nullopt;
            if(importedSelection && (!imported || imported->id!=selectedId)) throw linaccess::VbaRuntimeError(3420,"Die gewählte Abfragequelle hat sich geändert.");
            const auto revision=imported ? std::nullopt : linaccess::findNativeDocument(db_,kind,name);
            if(!imported && !revision) throw linaccess::VbaRuntimeError(7874,"Eigenes Objekt wurde nicht gefunden.");
            if(loaded()) throw linaccess::VbaRuntimeError(3251,"Formular oder Bericht zuerst schließen.");
            QString destination;
            if(remove) {
                QMessageBox confirm(QMessageBox::Question,"Formular/Bericht löschen","Objekt „"+name+"“ löschen? Tabellen bleiben erhalten; Verweise werden nicht automatisch angepasst. Ein gelöschtes Startformular wird aus den Startoptionen entfernt.",QMessageBox::Yes|QMessageBox::No,this);
                confirm.setObjectName("native-document-delete-confirm");confirm.setDefaultButton(QMessageBox::No);
                if(confirm.exec()!=QMessageBox::Yes) return;
            } else {
                QInputDialog input(this);input.setObjectName(copy ? "native-document-copy-dialog" : "native-document-rename-dialog");input.setWindowTitle(copy ? "Objekt kopieren" : "Objekt umbenennen");
                input.setLabelText(imported ? "Name der bearbeitbaren SQL-Kopie. Originalabfrage, Daten und Verweise bleiben unverändert." : copy ? "Name der eigenständigen Entwurfskopie (Daten bleiben unverändert)." : "Neuer Name. VBA-, SQL- und Formularverweise werden nicht automatisch angepasst.");
                input.setTextValue(copy ? name.left(58)+" Kopie" : name);if(auto* editor=input.findChild<QLineEdit*>()) editor->setMaxLength(64);
                if(input.exec()!=QDialog::Accepted) return;destination=input.textValue();
            }
            if(!db_.isOpen() || db_.databaseName()!=identity || property("la_project_generation")!=generation || loaded()) throw linaccess::VbaRuntimeError(3420,"Objekt oder Projekt hat sich geändert.");
            const auto target=imported ? linaccess::copyImportedQuery(db_,*imported,destination) : linaccess::changeNativeDocument(db_,*revision,mutation,destination);refreshExplorer();
            if(!target.isEmpty()) for(auto* current:explorer_->findItems(target,Qt::MatchExactly|Qt::MatchRecursive,0)) if(current->data(0,Qt::UserRole).toString()==kind) {explorer_->setCurrentItem(current);break;}
            statusBar()->showMessage(remove ? "Objekt gelöscht: "+name : copy ? "Objekt kopiert: "+target : "Objekt umbenannt: "+target);
        }catch(const std::exception& error) {messageError(this,QString::fromUtf8(error.what()));}
    };
    // Explicit, reversible edit of the logical imported SELECT. For safety,
    // close existing data documents before changing a shared query source.
    const auto overlayReady=[this]{
        return db_.isOpen()&&!QApplication::activeModalWidget()&&!queryExecutionDepth_
            && tabs_->count()==0&&!hasLoadedOverlayDocument(db_);
    };
    const auto selectedOverlay=[this,overlayReady]()->std::optional<linaccess::NativeDocumentRevision>{
        const auto* item=explorer_->currentItem();if(!overlayReady()||!item||item->data(0,Qt::UserRole).toString()!="query")return {};
        try {
            const auto revision=linaccess::findNativeDocument(db_,"query",item->text(0));
            if(revision&&linaccess::matchesImportedQueryOverlay(db_,revision->name,QJsonDocument::fromJson(revision->definition.toUtf8()).object()))return revision;
        }catch(const std::exception&){}
        return {};
    };
    auto* restoreOriginal=viewMenu->addAction("Originalabfrage wiederherstellen...");
    restoreOriginal->setObjectName("native-query-overlay-restore");
    const auto updateOverlays=[selectedOverlay,restoreOriginal]{restoreOriginal->setEnabled(selectedOverlay().has_value());};
    updateOverlays();connect(explorer_,&QTreeWidget::currentItemChanged,this,updateOverlays);connect(viewMenu,&QMenu::aboutToShow,this,updateOverlays);
    connect(restoreOriginal,&QAction::triggered,this,[this,selectedOverlay,overlayReady] {
        const auto revision=selectedOverlay();if(!revision)return;
        const auto identity=db_.databaseName();const auto generation=property("la_project_generation");
        QMessageBox confirm(QMessageBox::Question,"Originalabfrage wiederherstellen",
            "Bearbeitete SQL-Änderungsebene für „"+revision->name+"“ verwerfen? Das unveränderte archivierte Original wird wieder aktiv.",QMessageBox::Yes|QMessageBox::No,this);
        confirm.setObjectName("native-query-overlay-restore-confirm");confirm.setDefaultButton(QMessageBox::No);
        if(confirm.exec()!=QMessageBox::Yes)return;
        try {
            if(!overlayReady()||db_.databaseName()!=identity||property("la_project_generation")!=generation)
                throw linaccess::VbaRuntimeError(3420,"Projekt oder geöffnete Dokumente haben sich geändert.");
            linaccess::restoreImportedQueryOverlay(db_,revision->name,revision->definition);
            refreshExplorer();
            for(QTreeWidgetItemIterator it(explorer_);*it;++it)if((*it)->data(0,Qt::UserRole).toString()=="access_artifact"
                &&(*it)->data(0,Qt::UserRole+2).toString()=="query"&&(*it)->data(0,Qt::UserRole+3).toString()==revision->name){explorer_->setCurrentItem(*it);break;}
            statusBar()->showMessage("Originalabfrage wieder aktiv: "+revision->name);
        }catch(const std::exception& error){messageError(this,QString::fromUtf8(error.what()));}
    });
    auto* copyDocument=viewMenu->addAction("Tabelle/Abfrage/Formular/Bericht/Makro kopieren...");copyDocument->setObjectName("native-document-copy");
    auto* renameDocument=viewMenu->addAction("Formular/Bericht/Makro umbenennen...");renameDocument->setObjectName("native-document-rename");
    auto* deleteDocument=viewMenu->addAction("Formular/Bericht löschen...");deleteDocument->setObjectName("native-document-delete");
    const auto available=[this,documentSelection,copyDocument,renameDocument,deleteDocument] {copyDocument->setEnabled(documentSelection(true));renameDocument->setEnabled(documentSelection(false));const auto* item=explorer_->currentItem();deleteDocument->setEnabled(documentSelection(false) && item && item->data(0,Qt::UserRole).toString()!="macro");};
    available();connect(explorer_,&QTreeWidget::currentItemChanged,this,available);connect(viewMenu,&QMenu::aboutToShow,this,available);
    connect(copyDocument,&QAction::triggered,this,[documentOperation] {documentOperation(linaccess::NativeDocumentMutation::Copy);});
    connect(renameDocument,&QAction::triggered,this,[documentOperation] {documentOperation(linaccess::NativeDocumentMutation::Rename);});
    connect(deleteDocument,&QAction::triggered,this,[documentOperation] {documentOperation(linaccess::NativeDocumentMutation::Delete);});
    auto* deleteObject=viewMenu->addAction("Ausgewähltes Objekt löschen...");deleteObject->setObjectName("native-object-delete");
    const auto selectedOwned=[this] {const auto* item=explorer_->currentItem();if(!db_.isOpen() || !item || QApplication::activeModalWidget()) return false;const auto kind=item->data(0,Qt::UserRole).toString();try {if(kind=="macro") return linaccess::readNativeMacroRevision(db_,item->text(0)).has_value();if(kind=="query") {bool owned=false;(void)linaccess::accessQuerySource(db_,item->text(0),nullptr,&owned,true);return owned;}if(kind=="table") {const auto fields=linaccess::nativeTableFieldDisplayProperties(db_,item->text(0));return !fields.isEmpty() && !linaccess::aceAttachmentTableArchive(db_,item->text(0)).has_value();}}catch(const std::exception&) {}return false;};
    connect(deleteObject,&QAction::triggered,this,[this,selectedOwned] {
        if(!selectedOwned()) return;const auto* item=explorer_->currentItem();const auto kind=item->data(0,Qt::UserRole).toString(),name=item->text(0);
        if(kind=="macro") {
            try {const auto revision=linaccess::readNativeMacroRevision(db_,name);if(!revision) throw linaccess::VbaRuntimeError(2485,"Eigenes Makro ist nicht verfügbar.");const auto identity=db_.databaseName();const auto generation=property("la_project_generation");
                QMessageBox question(QMessageBox::Question,"Makroobjekt löschen","Makroobjekt „"+name+"“ mit allen Teilmakros löschen? Gespeicherte Verweise werden nicht automatisch angepasst.",QMessageBox::Yes|QMessageBox::No,this);question.setObjectName("native-object-delete-confirm");question.setDefaultButton(QMessageBox::No);if(question.exec()!=QMessageBox::Yes) return;
                if(!db_.isOpen() || db_.databaseName()!=identity || property("la_project_generation")!=generation) throw linaccess::VbaRuntimeError(3420,"Das Projekt hat sich geändert.");linaccess::deleteNativeMacro(db_,*revision);refreshExplorer();statusBar()->showMessage("Makro gelöscht: "+name);
            }catch(const std::exception& error) {messageError(this,QString::fromUtf8(error.what()));}return;
        }
        const int type=kind=="table" ? 0 : 1;
        try {const auto held=linaccess::makeDaoDatabase(db_)->member(type==0 ? "TableDefs" : "QueryDefs",{linaccess::VbaValue::string(name.toStdString())}).object;
            QMessageBox question(QMessageBox::Question,"Datenbankobjekt löschen","Objekt „"+name+"“ und seine enthaltenen Daten löschen? Gespeicherte Verweise werden nicht automatisch angepasst.",QMessageBox::Yes|QMessageBox::No,this);question.setObjectName("native-object-delete-confirm");question.setDefaultButton(QMessageBox::No);if(question.exec()!=QMessageBox::Yes) return;
            if(QString::fromStdString(held->member("Name",{}).asText())!=name) throw linaccess::VbaRuntimeError(3420,"Das ausgewählte Objekt hat sich geändert.");const auto result=deleteDatabaseObject(type,name);if(const int error=result.value("error").toInt()) throw linaccess::VbaRuntimeError(error,result.value("description").toString().toStdString());statusBar()->showMessage("Objekt gelöscht: "+name);
        }catch(const std::exception& error) {messageError(this,QString::fromUtf8(error.what()));}
    });
    connect(viewMenu,&QMenu::aboutToShow,this,[deleteObject,selectedOwned] {deleteObject->setEnabled(selectedOwned());});
    auto* runMacro=viewMenu->addAction("Ausgewähltes Makro ausführen");runMacro->setObjectName("native-macro-run");
    const auto canRunMacro=[this] {
        const auto* item=explorer_->currentItem();
        return db_.isOpen() && !QApplication::activeModalWidget() && queryExecutionDepth_==0 && macroExecutionDepth_==0
            && !linaccess::nativeProjectMacrosActive(db_) && item && item->data(0,Qt::UserRole+2).toString()=="macro"
            && !item->data(0,Qt::UserRole+4).toBool();
    };
    const auto updateRunMacro=[runMacro,canRunMacro] {runMacro->setEnabled(canRunMacro());};updateRunMacro();
    connect(viewMenu,&QMenu::aboutToShow,this,updateRunMacro);connect(explorer_,&QTreeWidget::currentItemChanged,this,updateRunMacro);
    connect(runMacro,&QAction::triggered,this,[this,canRunMacro,updateRunMacro] {
        if(!canRunMacro()) return;
        // The explorer refreshes while the dispatch guard is still active.
        const auto restoreAction=qScopeGuard(updateRunMacro);
        const auto* item=explorer_->currentItem();
        if(item->data(0,Qt::UserRole).toString()=="access_artifact") {
            showAccessArtifact(item->data(0,Qt::UserRole+1).toInt());
            return;
        }
        const auto name=item->text(0);
        // A stale native tree entry must not fall through to an import.
        try {
            if(linaccess::nativeMacroCatalogName(db_,name)!=name)
                throw linaccess::VbaRuntimeError(3420,"Makroauswahl ist veraltet. Bitte aktualisieren.");
        } catch(const std::exception& error) {messageError(this,QString::fromUtf8(error.what()));return;}
        showMacroOutcome(this,name,runProjectMacro(name));
    });
    auto* editRelations=viewMenu->addAction("&Beziehungen bearbeiten...");editRelations->setObjectName("native-relations-edit");
    connect(editRelations,&QAction::triggered,this,[this] {
        if(!db_.isOpen() || QApplication::activeModalWidget()) return;
        if(!findChildren<linaccess::AccessTableModel*>().isEmpty()) {messageError(this,"Schließen Sie Tabellen und bearbeitbare Abfragen vor Änderungen an Beziehungen.");return;}
        const auto* item=explorer_->currentItem();linaccess::editNativeRelations(this,db_,item && item->data(0,Qt::UserRole).toString()=="table" ? item->text(0) : QString{});
    });
    connect(viewMenu,&QMenu::aboutToShow,this,[this,editRelations] {editRelations->setEnabled(db_.isOpen() && !QApplication::activeModalWidget());});
    auto* editFields=viewMenu->addAction("Tabellen&felder bearbeiten...");editFields->setObjectName("native-table-fields-edit");
    connect(editFields,&QAction::triggered,this,[this] {
        const auto* item=explorer_->currentItem();if(!item || item->data(0,Qt::UserRole).toString()!="table" || QApplication::activeModalWidget() || !db_.isOpen()) return;
        const auto table=item->text(0);
        for(auto* model:findChildren<linaccess::AccessTableModel*>()) if(model->tableName().compare(table,Qt::CaseInsensitive)==0) {messageError(this,"Schließen Sie die Tabelle und zugehörige bearbeitbare Abfragen vor der Strukturänderung.");return;}
        linaccess::editNativeFields(this,db_,table);
    });
    connect(viewMenu,&QMenu::aboutToShow,this,[this,editFields] {const auto* item=explorer_->currentItem();editFields->setEnabled(db_.isOpen() && item && item->data(0,Qt::UserRole).toString()=="table" && !QApplication::activeModalWidget());});
    auto* editIndexes=viewMenu->addAction("Tabellen&indizes bearbeiten...");editIndexes->setObjectName("native-table-indexes");
    connect(editIndexes,&QAction::triggered,this,[this] {
        const auto* item=explorer_->currentItem();if(!item || item->data(0,Qt::UserRole).toString()!="table" || QApplication::activeModalWidget() || !db_.isOpen()) return;
        const auto table=item->text(0);
        for(auto* model:findChildren<linaccess::AccessTableModel*>()) if(model->tableName().compare(table,Qt::CaseInsensitive)==0) {messageError(this,"Schließen Sie die Tabelle und zugehörige bearbeitbare Abfragen vor Änderungen an Indizes oder Primärschlüsseln.");return;}
        linaccess::editNativeIndexes(this,db_,table);
    });
    connect(viewMenu,&QMenu::aboutToShow,this,[this,editIndexes] {
        const auto* item=explorer_->currentItem();editIndexes->setEnabled(db_.isOpen() && item && item->data(0,Qt::UserRole).toString()=="table" && !QApplication::activeModalWidget());
    });
    auto* editStoredForm=viewMenu->addAction("Formular&entwurf bearbeiten..."); editStoredForm->setObjectName("native-form-edit");
    connect(editStoredForm,&QAction::triggered,this,[this] {
        const auto* item=explorer_->currentItem(); if(item && item->data(0,Qt::UserRole).toString()=="form") editForm(item->text(0));
    });
    connect(viewMenu,&QMenu::aboutToShow,this,[this,editStoredForm] {
        const auto* item=explorer_->currentItem(); editStoredForm->setEnabled(db_.isOpen() && item && item->data(0,Qt::UserRole).toString()=="form" && !QApplication::activeModalWidget());
    });
    auto* editStoredReport=viewMenu->addAction("Berichtsentwurf bearbeiten..."); editStoredReport->setObjectName("native-report-edit");
    connect(editStoredReport,&QAction::triggered,this,[this] {
        const auto* item=explorer_->currentItem(); if(item && item->data(0,Qt::UserRole).toString()=="report") editReport(item->text(0));
    });
    connect(viewMenu,&QMenu::aboutToShow,this,[this,editStoredReport] {
        const auto* item=explorer_->currentItem(); editStoredReport->setEnabled(db_.isOpen() && item && item->data(0,Qt::UserRole).toString()=="report" && !QApplication::activeModalWidget());
    });
    viewMenu->addSeparator();
    action(viewMenu,"Aktualisieren", [this] { refreshExplorer(); });
    viewMenu->addSeparator();
    auto* classicStyle=viewMenu->addAction("&Klassische Oberfläche");
    classicStyle->setObjectName("classic-interface"); classicStyle->setCheckable(true);
    classicStyle->setChecked(qApp->property("la_classic_style").toBool());
    classicStyle->setEnabled(linaccess::classicStyleAvailable());
    connect(classicStyle,&QAction::toggled,this,[classicStyle](bool enabled) {
        if (linaccess::setClassicStyle(enabled)) QSettings().setValue("ui/classicStyle",enabled);
        else {
            const QSignalBlocker blocked(classicStyle);
            classicStyle->setChecked(qApp->property("la_classic_style").toBool());
        }
    });
    auto* recordsMenu=menuBar()->addMenu("Da&tensätze");recordsMenu->setObjectName("native-records-menu");
    auto* sortMenu=recordsMenu->addMenu("Sortieren");
    auto* ascending=sortMenu->addAction("Aufsteigend");ascending->setObjectName("native-sort-ascending");
    auto* descending=sortMenu->addAction("Absteigend");descending->setObjectName("native-sort-descending");
    auto* filterMenu=recordsMenu->addMenu("Filter");
    auto* filterByForm=filterMenu->addAction("Formularbasierter Filter");filterByForm->setObjectName("native-filter-by-form");
    auto* advancedFilter=filterMenu->addAction("Spezialfilter/Sortierung");advancedFilter->setObjectName("native-filter-advanced");
    auto* filterSelection=filterMenu->addAction("Auswahlbasierter Filter");filterSelection->setObjectName("native-filter-selection");
    auto* filterExclude=filterMenu->addAction("Auswahlausschließender Filter");filterExclude->setObjectName("native-filter-exclude-selection");
    auto* applyFilter=recordsMenu->addAction("Filter/Sortierung anwenden");applyFilter->setObjectName("native-filter-apply");
    auto* removeFilter=recordsMenu->addAction("Filter/Sortierung entfernen");removeFilter->setObjectName("native-filter-remove");
    auto* gotoMenu=recordsMenu->addMenu("Gehe zu");
    auto* first=gotoMenu->addAction("Erster Datensatz");first->setObjectName("native-record-first");
    auto* previous=gotoMenu->addAction("Vorheriger Datensatz");previous->setObjectName("native-record-previous");
    auto* next=gotoMenu->addAction("Nächster Datensatz");next->setObjectName("native-record-next");
    auto* last=gotoMenu->addAction("Letzter Datensatz");last->setObjectName("native-record-last");
    auto* newRecord=gotoMenu->addAction("Neuer Datensatz");newRecord->setObjectName("native-record-new");
    recordsMenu->addSeparator();
    auto* saveRecord=recordsMenu->addAction("Datensatz speichern");saveRecord->setObjectName("native-record-save");
    auto* deleteRecord=recordsMenu->addAction("Datensatz löschen");deleteRecord->setObjectName("native-record-delete");
    auto recordTarget=std::make_shared<MenuDocumentTarget>();
    const QVector<QPair<QAction*,int>> recordCommands{{ascending,163},{descending,164},{filterByForm,207},{advancedFilter,99},{filterSelection,208},{filterExclude,277},{applyFilter,93},{removeFilter,144},{first,67},{previous,66},{next,65},{last,68},
        {newRecord,28},{saveRecord,97},{deleteRecord,223}};
    for(const auto& item:recordCommands)item.first->setEnabled(false);
    const auto updateRecords=[this,recordsMenu,activeDataForm,recordTarget,recordCommands] {
        *recordTarget={};
        for(const auto& item:recordCommands)item.first->setEnabled(false);
        if(const auto form=activeDataForm();form&&linaccess::nativeEditFocusedFormGrid(form,this,recordsMenu)) {
            recordTarget->formScope=true;recordTarget->form=form;
            for(const auto& item:recordCommands)item.first->setEnabled(form->canRunFormDatasheetEditCommand(item.second));
        } else if(form) {
            if(auto* editor=linaccess::nativeEditFocusedFormText(form,this,recordsMenu)) {
                recordTarget->formScope=true;recordTarget->form=form;recordTarget->textEditor=editor;recordTarget->textMenu=recordsMenu;
                for(const auto& item:recordCommands)item.first->setEnabled(form->canRunFormTextRecordCommand(item.second,editor));
            }
        } else if(!activePreviewDocument()&&AccessFormPreview::databaseWindowActive(this)&&activeDataPage_&&
            tabs_->currentWidget()==activeDataPage_&&!QApplication::activeModalWidget()) {
            for(auto* candidate:activeDataPage_->findChildren<QTableView*>())if(auto* table=dynamic_cast<linaccess::AccessTableView*>(candidate)) {
                if(auto* model=qobject_cast<linaccess::AccessTableModel*>(table->model())) {
                    recordTarget->page=activeDataPage_;
                    const auto cell=table->currentIndex();const bool valid=cell.isValid();
                    for(const auto& item:recordCommands) {
                        const int code=item.second;bool enabled=false;
                        if(code==99||code==207||code==208||code==277||code==93||code==144)enabled=canRunNativeDataFilterCommand(activeDataPage_,code);
                        else if(code==163||code==164)enabled=valid;
                        else if(code==67||code==68)enabled=model->rowCount()>0;
                        else if(code==66)enabled=valid&&cell.row()>0;
                        else if(code==65)enabled=valid&&(cell.row()+1<model->rowCount()||model->canFetchMore(QModelIndex{}));
                        else if(code==28)enabled=!model->isReadOnly();
                        else if(code==97)enabled=!model->isReadOnly()&&model->isDirty();
                        else if(code==223)enabled=!model->isReadOnly()&&valid;
                        item.first->setEnabled(enabled);
                    }
                }
                break;
            }
            if(!recordTarget->page&&nativeDataFilterReady(activeDataPage_)) {
                recordTarget->page=activeDataPage_;
                for(const auto& item:recordCommands)
                    if(item.second==99||item.second==207||item.second==208||item.second==277||item.second==93||item.second==144)
                        item.first->setEnabled(canRunNativeDataFilterCommand(activeDataPage_,item.second));
            }
        }
    };
    connect(recordsMenu,&QMenu::aboutToShow,this,updateRecords);
    for(const auto& item:recordCommands)connect(item.first,&QAction::triggered,this,[invokeDataMenu,recordTarget,code=item.second]{invokeDataMenu(recordTarget,code);});
    auto* toolsMenu=menuBar()->addMenu("E&xtras");
    auto* capabilities=toolsMenu->addAction("Kompatibilität und Ausführungsbeobachtungen…");capabilities->setObjectName("project-capabilities");connect(capabilities,&QAction::triggered,this,[this] {if(hasProject()) showNativeCapabilityReport(this,db_);});
    auto* startupOptions=toolsMenu->addAction("Projekt-Startoptionen...");startupOptions->setObjectName("native-project-startup");
    startupOptions->setEnabled(false);
    connect(toolsMenu,&QMenu::aboutToShow,this,[this,startupOptions] {startupOptions->setEnabled(hasProject() && !QApplication::activeModalWidget());});
    connect(startupOptions,&QAction::triggered,this,[this] {
        if(!hasProject() || QApplication::activeModalWidget() || queryExecutionDepth_ || macroExecutionDepth_) return;
        const QPointer<MainWindow> owner=this;const auto identity=db_.databaseName();const auto generation=property("la_project_generation");
        const auto guard=[owner,identity,generation] {if(!owner || !owner->db_.isOpen() || owner->db_.databaseName()!=identity || owner->property("la_project_generation")!=generation) throw linaccess::VbaRuntimeError(3420,"Das Projekt hat sich geändert");};
        try {
            const auto prior=linaccess::readNativeStartupForm(db_,true);
            QDialog dialog(this);dialog.setObjectName("native-project-startup-dialog");dialog.setWindowTitle("Projekt-Startoptionen");dialog.resize(510,180);
            auto* layout=new QVBoxLayout(&dialog);
            auto* description=new QLabel("Beim bewussten Öffnen im Programm wird dieses eigene Formular nach einem erfolgreich beendeten AutoExec geöffnet. Externer Dateistart und Umschalttaste überspringen beide Startautomatiken.",&dialog);
            description->setWordWrap(true);layout->addWidget(description);
            if(!prior.valid) {auto* warning=new QLabel("Die gespeicherten Startoptionen sind ungültig. Speichern ersetzt sie durch die hier gewählte Option; Abbrechen lässt sie unverändert.",&dialog);warning->setWordWrap(true);layout->addWidget(warning);}
            auto* form=new QComboBox(&dialog);form->setObjectName("native-project-startup-form");form->setAccessibleName("Startformular");
            form->addItem("Kein Startformular",QString{});
            for(const auto& name:objectNames("form")) form->addItem(name,name);
            if(!prior.form.isEmpty()) {
                const auto index=form->findData(prior.form);
                if(index>=0) form->setCurrentIndex(index);
                else {form->addItem("Fehlendes Startformular: "+prior.form,prior.form);form->setCurrentIndex(form->count()-1);}
            }
            layout->addWidget(form);
            auto* buttons=new QDialogButtonBox(QDialogButtonBox::Save|QDialogButtonBox::Cancel,&dialog);layout->addWidget(buttons);
            connect(buttons,&QDialogButtonBox::rejected,&dialog,&QDialog::reject);
            connect(buttons,&QDialogButtonBox::accepted,&dialog,[&] {
                try {guard();linaccess::saveNativeStartupForm(db_,prior,form->currentData().toString());dialog.accept();}
                catch(const std::exception& error) {messageError(&dialog,QString::fromUtf8(error.what()));}
            });
            dialog.exec();
        }catch(const std::exception& error) {if(owner) messageError(this,QString::fromUtf8(error.what()));}
    });
    auto* options=toolsMenu->addAction("&Optionen..."); options->setObjectName("application-options");
    connect(options,&QAction::triggered,this,[this,classicStyle] { linaccess::showNativeOptions(this,classicStyle); });
    auto* windowMenu=menuBar()->addMenu("&Fenster");
    windowMenu->setObjectName("window-menu");
    auto* nextWindow=windowMenu->addAction("Nächstes Fenster\tStrg+F6");
    auto* previousWindow=windowMenu->addAction("Vorheriges Fenster\tStrg+Umschalt+F6");
    // The existing key handlers retain form KeyPreview/cancellation semantics.
    connect(nextWindow,&QAction::triggered,this,[this] { AccessFormPreview::cycleProjectDocuments(db_,this,false,activePreviewDocument()); });
    connect(previousWindow,&QAction::triggered,this,[this] { AccessFormPreview::cycleProjectDocuments(db_,this,true,activePreviewDocument()); });
    auto* databaseWindow=windowMenu->addAction("Datenbankfenster\tF11");
    connect(databaseWindow,&QAction::triggered,this,[this] { (void)AccessFormPreview::activateProjectDocument(db_,this,nullptr); });
    windowMenu->addSeparator();
    auto* closeAll=windowMenu->addAction("Alle schließen");
    connect(closeAll,&QAction::triggered,this,[this] {
        if(QApplication::activeModalWidget() || !AccessFormPreview::closeProjectDocuments(db_)) return;
        while(tabs_->count()) {
            const auto count=tabs_->count(); emit tabs_->tabCloseRequested(count-1);
            if(tabs_->count()==count) break;
        }
    });
    connect(windowMenu,&QMenu::aboutToShow,this,[this,windowMenu] {
        for(auto* item:windowMenu->actions()) if(item->property("la_document_entry").toBool()) { windowMenu->removeAction(item); delete item; }
        const auto documents=AccessFormPreview::projectDocuments(db_);
        if(documents.isEmpty() && tabs_->count()==0) return;
        windowMenu->addSeparator()->setProperty("la_document_entry",true);
        int number=0;
        for(int index=0;index<tabs_->count();++index) {
            const QPointer<QWidget> page=tabs_->widget(index);
            auto title=tabs_->tabText(index); title.replace('&',"&&"); ++number;
            auto* item=windowMenu->addAction((number<10 ? "&" : "")+QString::number(number)+" "+title);
            item->setProperty("la_document_entry",true); item->setProperty("la_tab_title",tabs_->tabText(index));
            item->setCheckable(true); item->setChecked(!activePreviewDocument() && activeDataPage_==page);
            connect(item,&QAction::triggered,this,[this,page] { if(page) (void)activateDataPage(page); });
        }
        for(const auto& document:documents) {
            ++number;
            auto title=document->windowTitle(); title.replace('&',"&&");
            auto* item=windowMenu->addAction((number<10 ? "&" : "")+QString::number(number)+" "+title);
            item->setProperty("la_document_entry",true); item->setCheckable(true); item->setChecked(activePreviewDocument()==document);
            connect(item,&QAction::triggered,this,[this,document] { if(document && finishActiveDataEditors()) (void)AccessFormPreview::activateProjectDocument(db_,this,document); });
        }
    });
    auto* helpMenu=menuBar()->addMenu("&?");
    auto* about=helpMenu->addAction("Über &LinAccess..."); about->setObjectName("application-about");
    connect(about,&QAction::triggered,this,[this] {
        QMessageBox::about(this,"Über LinAccess","LinAccess\nNative Datenbankanwendung für Linux.\nEntwicklungsstand: Access-Kompatibilität ist noch nicht vollständig.");
    });
    statusBar()->showMessage("Neue SQLite-Datenbank erstellen oder Access-Datei untersuchen");
}

int MainWindow::selectDatabaseObject(int objectType,const QString& name,bool activate) {
    if(!db_.isOpen()) return 3078;
    const QStringList kinds{"table","query","form","report","macro","module"};
    if(objectType<0 || objectType>=kinds.size()) return 3251;
    const auto locate=[&](int& error) -> QTreeWidgetItem* {
        QTreeWidgetItem* target=nullptr;
        const std::function<void(QTreeWidgetItem*)> visit=[&](QTreeWidgetItem* item) {
            if(item->data(0,Qt::UserRole+2).toString()==kinds[objectType]
                && (name.isEmpty() ? item->data(0,Qt::UserRole+4).toBool()
                    : !item->data(0,Qt::UserRole+4).toBool() && item->data(0,Qt::UserRole+3).toString().compare(name,Qt::CaseInsensitive)==0)) {
                if(target) error=5; else target=item;
            }
            for(int index=0;index<item->childCount();++index) visit(item->child(index));
        };
        for(int index=0;index<explorer_->topLevelItemCount();++index) visit(explorer_->topLevelItem(index));
        if(!target && !error) error=7874;
        return target;
    };
    int error=0; auto* target=locate(error); if(error) return error;
    if(QApplication::activeModalWidget()) return 2046;
    if(!activate) return 0;
    focusDatabaseWindow(); if(!AccessFormPreview::databaseWindowActive(this)) return 2501;
    target=locate(error); if(error) return error;
    explorer_->setCurrentItem(target); explorer_->scrollToItem(target); return 0;
}

bool MainWindow::finishActiveDataEditors() {
    if(activePreviewDocument() || !activeDataPage_ || tabs_->indexOf(activeDataPage_)<0) return true;
    for(auto* candidate:activeDataPage_->findChildren<QTableView*>())
        if(auto* view=dynamic_cast<linaccess::AccessTableView*>(candidate);view && !view->finishEditing()) return false;
    return true;
}

QVariantMap MainWindow::saveDataPage(QWidget* page,bool interactive,bool currentOnly) {
    QPointer<MainWindow> self=this;
    QPointer<linaccess::AccessTableView> table;
    if(page) for(auto* candidate:page->findChildren<QTableView*>()) if(auto* view=dynamic_cast<linaccess::AccessTableView*>(candidate)) { table=view; break; }
    QPointer<linaccess::AccessTableModel> model=table ? qobject_cast<linaccess::AccessTableModel*>(table->model()) : nullptr;
    if(!table || !model) return tableCommandFailure(2046,"Kein aktives natives Tabellendokument.");
    if(model->isReadOnly()) return tableCommandFailure(2046,"Speichern ist in der schreibgeschützten Tabelle nicht verfügbar.");
    const auto failure=[&](int fallback) { return tableModelFailure(model,fallback); };
    if(!table->finishEditing()) return failure(2501);
    if(!self || !model || !table) return tableCommandFailure(2501,"Tabellendokument wurde während der Eingabevalidierung geschlossen.");
    const auto sourceError=validateEditableQuerySource(page,model);
    if(!sourceError.isEmpty()) return sourceError;
    const auto selected=table->currentIndex();
    if(currentOnly && !model->canSubmitCurrentRecordAlone(selected.row(),true)) {
        if(!model->submitExistingRecord(selected.row())) return failure(3146);
        return {{"handled",true},{"error",0}};
    }
    const auto primary=model->primaryKey();
    QMap<QString,QVariant> selectedKey;
    if(selected.isValid() && primary.count()) {
        const auto record=model->record(selected.row());
        for(int i=0;i<primary.count();++i) {
            const auto field=primary.fieldName(i); const auto value=record.value(field);
            if(value.isNull()) { selectedKey.clear(); break; }
            selectedKey.insert(field,value);
        }
    }
    if(!model->submitTransactionally()) {
        const auto result=failure(3146);
        if(interactive && self) messageError(this,result.value("description").toString());
        return result;
    }
    if(!self || !model || !table) return tableCommandFailure(2501,"Tabellendokument wurde beim Speichern geschlossen.");
    if(selected.isValid()) {
        const auto insertedKey=model->submittedPrimaryKey(selected.row());
        if(!insertedKey.isEmpty()) selectedKey=insertedKey;
    }
    // Model submission/reset invalidates Qt indexes. Restore the same keyed
    // record rather than a row number that may now identify another row.
    if(!selectedKey.isEmpty()) {
        int row=0;
        while(row<1000000) {
            if(row>=model->rowCount()) {
                if(!model->canFetchMore()) break;
                const auto count=model->rowCount(); model->fetchMore();
                if(model->rowCount()==count) break;
            }
            const auto record=model->record(row);
            bool matches=true;
            for(auto key=selectedKey.cbegin();key!=selectedKey.cend();++key)
                if(record.value(key.key())!=key.value()) { matches=false; break; }
            if(matches) { table->setCurrentIndex(model->index(row,selected.column())); table->scrollTo(table->currentIndex()); break; }
            ++row;
        }
    }
    return {{"handled",true},{"error",0}};
}

QVariantMap MainWindow::runProjectMacro(const QString& name) {
    if(!db_.isOpen()) return tableCommandFailure(3420,"Projekt ist geschlossen.");
    if(QApplication::activeModalWidget() || queryExecutionDepth_>0 || macroExecutionDepth_>0 || linaccess::nativeProjectMacrosActive(db_)) return tableCommandFailure(2046,"Makro kann in diesem Kontext nicht gestartet werden.");
    const QPointer<MainWindow> owner=this;const auto identity=db_.databaseName(),connection=db_.connectionName();const auto generation=property("la_project_generation");
    const auto check=[owner,identity,connection,generation] {if(!owner || !owner->db_.isOpen() || owner->db_.databaseName()!=identity || owner->db_.connectionName()!=connection || owner->property("la_project_generation")!=generation) throw linaccess::VbaRuntimeError(3420,"Makro gehört nicht mehr zum aktuellen Projekt.");};
    QScopedValueRollback<int> execution(macroExecutionDepth_,macroExecutionDepth_+1);
    const auto refresh=qScopeGuard([owner] {if(owner && owner->db_.isOpen()) owner->refreshExplorer();});
    try {linaccess::NativeStandardModuleHost host(this,db_,check);(void)host.applicationObject()->member("DoCmd",{}).object->member("RunMacro",{linaccess::VbaValue::string(name.toStdString())});check();return {{"handled",true},{"error",0}};}
    catch(const linaccess::VbaExecutionStopped&) {return {{"handled",true},{"error",0},{"stopped",true}};}
    catch(const linaccess::VbaRuntimeError& error) {auto result=tableCommandFailure(error.number,QString::fromUtf8(error.what()));result.insert("source",QString::fromStdString(error.source));result.insert("help_file",QString::fromStdString(error.helpFile));result.insert("help_context",error.helpContext);return result;}
    catch(const std::exception& error) {return tableCommandFailure(3146,QString::fromUtf8(error.what()));}
}

QVariantMap MainWindow::renameDatabaseObject(const QString& newName,int objectType,const QString& oldName) {
    if(!db_.isOpen()) return tableCommandFailure(3420,"Das Projekt ist geschlossen.");
    if(QApplication::activeModalWidget() || queryExecutionDepth_>0) return tableCommandFailure(2046,"Umbenennen ist in diesem Kontext nicht verfügbar.");
    if(objectType<0 || objectType>4) return tableCommandFailure(3251,"DoCmd.Rename unterstützt hier eigene Tabellen, Abfragen, Formulare, Berichte und Makros mit ausdrücklichem Objekttyp und Namen.");
    try {
        if(objectType==4) {
            const auto canonical=linaccess::nativeMacroCatalogName(db_,oldName);
            if(canonical.isEmpty()) return tableCommandFailure(linaccess::importedMacroNameExists(db_,oldName) ? 3251 : 2485,"Eigenes Makroobjekt nicht gefunden.");
            const auto revision=linaccess::readNativeMacroRevision(db_,canonical);if(!revision) return tableCommandFailure(3420,"Makroobjekt wurde geändert.");
            const auto target=linaccess::changeNativeMacro(db_,*revision,newName,false);refreshExplorer();
            for(auto* item:explorer_->findItems(target,Qt::MatchExactly|Qt::MatchRecursive,0)) if(item->data(0,Qt::UserRole).toString()=="macro") {explorer_->setCurrentItem(item);break;}
            return {{"handled",true},{"error",0}};
        }
        if(objectType==2 || objectType==3) {
            const auto kind=linaccess::nativeDocumentKind(objectType);
            if(AccessFormPreview::projectObjectLoaded(db_,objectType==2 ? linaccess::AccessDocumentKind::Form : linaccess::AccessDocumentKind::Report,oldName))
                return tableCommandFailure(3251,"Formular oder Bericht vor dem Umbenennen schließen.");
            const auto revision=linaccess::findNativeDocument(db_,kind,oldName);
            if(!revision) return tableCommandFailure(7874,"Eigenes Objekt wurde nicht gefunden.");
            const auto canonical=linaccess::changeNativeDocument(db_,*revision,linaccess::NativeDocumentMutation::Rename,newName);refreshExplorer();
            for(auto* item:explorer_->findItems(canonical,Qt::MatchExactly|Qt::MatchRecursive,0)) if(item->data(0,Qt::UserRole).toString()==kind) {explorer_->setCurrentItem(item);break;}
            return {{"handled",true},{"error",0}};
        }
        const auto kind=objectType==0 ? QString("table") : QString("query");
        if(objectType==0) {for(auto* model:findChildren<linaccess::AccessTableModel*>()) if(model->tableName().compare(oldName,Qt::CaseInsensitive)==0) return tableCommandFailure(3251,"Tabelle und zugehörige bearbeitbare Abfragen vor dem Umbenennen schließen.");}
        else if(findOpenQuery(oldName)) return tableCommandFailure(3251,"Abfrage vor dem Umbenennen schließen.");
        const auto definition=linaccess::makeDaoDatabase(db_)->member(objectType==0 ? "TableDefs" : "QueryDefs",{linaccess::VbaValue::string(oldName.toStdString())}).object;
        definition->assign("Name",linaccess::VbaValue::string(newName.toStdString()));const auto canonical=QString::fromStdString(definition->member("Name",{}).asText());refreshExplorer();
        for(auto* entry:explorer_->findItems(canonical,Qt::MatchExactly|Qt::MatchRecursive,0)) if(entry->data(0,Qt::UserRole).toString()==kind) {explorer_->setCurrentItem(entry);break;}
        return {{"handled",true},{"error",0}};
    }catch(const linaccess::DaoStoredSchemaChange& error) {refreshExplorer();return tableCommandFailure(3251,"Änderung gespeichert; Projekt neu öffnen. "+QString::fromUtf8(error.what()));}
    catch(const linaccess::VbaRuntimeError& error) {return tableCommandFailure(error.number,QString::fromUtf8(error.what()));}
    catch(const std::exception& error) {return tableCommandFailure(3146,QString::fromUtf8(error.what()));}
}

QVariantMap MainWindow::deleteDatabaseObject(int objectType,const QString& name) {
    if(!db_.isOpen()) return tableCommandFailure(3420,"Das Projekt ist geschlossen.");
    if(QApplication::activeModalWidget() || queryExecutionDepth_>0) return tableCommandFailure(2046,"Löschen ist in diesem Kontext nicht verfügbar.");
    if(objectType<0 || objectType>4) return tableCommandFailure(3251,"DeleteObject unterstützt hier eigene Tabellen, Abfragen, Formulare, Berichte und Makros mit ausdrücklichem Objekttyp und Namen.");
    try {
        if(objectType==2 || objectType==3) {
            const auto kind=linaccess::nativeDocumentKind(objectType);
            if(AccessFormPreview::projectObjectLoaded(db_,objectType==2 ? linaccess::AccessDocumentKind::Form : linaccess::AccessDocumentKind::Report,name))
                return tableCommandFailure(3251,"Formular oder Bericht vor dem Löschen schließen.");
            const auto revision=linaccess::findNativeDocument(db_,kind,name);
            if(!revision) return tableCommandFailure(7874,"Eigenes Objekt wurde nicht gefunden.");
            (void)linaccess::changeNativeDocument(db_,*revision,linaccess::NativeDocumentMutation::Delete);refreshExplorer();
            return {{"handled",true},{"error",0}};
        }
        if(objectType==4) {const auto revision=linaccess::readNativeMacroRevision(db_,name);if(!revision) throw linaccess::VbaRuntimeError(linaccess::importedMacroNameExists(db_,name) ? 3251 : 2485,"Kein eigenes gespeichertes Makroobjekt verfügbar.");linaccess::deleteNativeMacro(db_,*revision);refreshExplorer();return {{"handled",true},{"error",0}};}
        if(objectType==0) {
            const auto fields=linaccess::nativeTableFieldDisplayProperties(db_,name);if(fields.isEmpty()) return tableCommandFailure(3251,"DeleteObject benötigt eine verfügbare lokale Tabelle.");if(linaccess::aceAttachmentTableArchive(db_,name))return tableCommandFailure(3027,"Die ACE-Archivkopie ist schreibgeschützt.");
            for(auto* model:findChildren<linaccess::AccessTableModel*>()) if(model->tableName().compare(name,Qt::CaseInsensitive)==0) return tableCommandFailure(3251,"Tabelle und zugehörige bearbeitbare Abfragen vor dem Löschen schließen.");
        }else if(findOpenQuery(name)) return tableCommandFailure(3251,"Abfrage vor dem Löschen schließen.");
        linaccess::makeDaoDatabase(db_)->member(objectType==0 ? "TableDefs" : "QueryDefs",{}).object->member("Delete",{linaccess::VbaValue::string(name.toStdString())});refreshExplorer();return {{"handled",true},{"error",0}};
    }catch(const linaccess::VbaRuntimeError& error) {return tableCommandFailure(error.number,QString::fromUtf8(error.what()));}
    catch(const std::exception& error) {return tableCommandFailure(3146,QString::fromUtf8(error.what()));}
}

QVariantMap MainWindow::copyDatabaseObject(const QString& newName,int objectType,const QString& oldName) {
    if(!db_.isOpen()) return tableCommandFailure(3420,"Das Projekt ist geschlossen.");
    if(QApplication::activeModalWidget() || queryExecutionDepth_>0) return tableCommandFailure(2046,"Kopieren ist in diesem Kontext nicht verfügbar.");
    try {
        if(objectType==4) {
            const auto canonical=linaccess::nativeMacroCatalogName(db_,oldName);
            if(canonical.isEmpty()) return tableCommandFailure(linaccess::importedMacroNameExists(db_,oldName) ? 3251 : 2485,"Eigenes Makroobjekt nicht gefunden.");
            const auto revision=linaccess::readNativeMacroRevision(db_,canonical);if(!revision) return tableCommandFailure(3420,"Makroobjekt wurde geändert.");
            const auto target=linaccess::changeNativeMacro(db_,*revision,newName,true);refreshExplorer();
            for(auto* item:explorer_->findItems(target,Qt::MatchExactly|Qt::MatchRecursive,0)) if(item->data(0,Qt::UserRole).toString()=="macro") {explorer_->setCurrentItem(item);break;}
            return {{"handled",true},{"error",0}};
        }
        if(objectType==0) {
            for(auto* model:findChildren<linaccess::AccessTableModel*>()) if(model->tableName().compare(oldName,Qt::CaseInsensitive)==0)
                return tableCommandFailure(3251,"Quelldatenblatt vor der Tabellenkopie schließen.");
            const auto canonical=linaccess::copyNativeTable(db_,oldName,newName);refreshExplorer();
            for(auto* item:explorer_->findItems(canonical,Qt::MatchExactly|Qt::MatchRecursive,0)) if(item->data(0,Qt::UserRole).toString()=="table") {explorer_->setCurrentItem(item);break;}
            return {{"handled",true},{"error",0}};
        }
        const auto kind=linaccess::nativeDocumentKind(objectType);
        if(kind.isEmpty()) return tableCommandFailure(3251,"CopyObject unterstützt hier eigene Tabellen, Abfragen, Formulare, Berichte und Makros im aktuellen Projekt.");
        const auto imported=kind=="query" ? linaccess::findImportedQueryCopy(db_,oldName) : std::nullopt;
        const auto revision=imported ? std::nullopt : linaccess::findNativeDocument(db_,kind,oldName);
        if(!imported && !revision) return tableCommandFailure(7874,"Eigenes Objekt wurde nicht gefunden.");
        const auto canonical=imported ? linaccess::copyImportedQuery(db_,*imported,newName) : linaccess::changeNativeDocument(db_,*revision,linaccess::NativeDocumentMutation::Copy,newName);refreshExplorer();
        for(auto* item:explorer_->findItems(canonical,Qt::MatchExactly|Qt::MatchRecursive,0)) if(item->data(0,Qt::UserRole).toString()==kind) {explorer_->setCurrentItem(item);break;}
        return {{"handled",true},{"error",0}};
    }catch(const linaccess::VbaRuntimeError& error) {return tableCommandFailure(error.number,QString::fromUtf8(error.what()));}
    catch(const std::exception& error) {return tableCommandFailure(3146,QString::fromUtf8(error.what()));}
}

QWidget* MainWindow::findOpenQuery(const QString& name) const {
    for(int index=0;index<tabs_->count();++index) {
        auto* page=tabs_->widget(index);
        if(page->property("la_project_object_kind").toString()=="query"
            && page->property("la_project_object_name").toString().compare(name,Qt::CaseInsensitive)==0) return page;
    }
    return nullptr;
}

QVariantMap MainWindow::openQueryDocument(const QString& name,int view,int mode) {
    return loadQueryDocument(name,view,mode,nullptr);
}

QVariantMap MainWindow::loadQueryDocument(const QString& name,int view,int mode,QWidget* refresh) {
    if(!db_.isOpen() || QApplication::activeModalWidget()) return tableCommandFailure(2046,"Abfrage kann in diesem Kontext nicht geöffnet werden.");
    if(view!=0 || (mode!=1 && mode!=2)) return tableCommandFailure(3251,"Abfrage-Dokumente unterstützen bisher Normalansicht mit acEdit oder acReadOnly.");
    if(name.isEmpty()) return tableCommandFailure(7874,"Kein Abfragename angegeben.");
    if(auto* existing=findOpenQuery(name);existing && !refresh) {
        if(existing->property("la_query_data_mode").toInt()!=mode) return tableCommandFailure(3251,"Die geöffnete Abfrage hat einen anderen Datenmodus.");
        if(!activateDataPage(existing)) return tableCommandFailure(2501,"Abfrageaktivierung wurde abgebrochen.");
        return {{"handled",true},{"error",0}};
    }
    const QPointer<MainWindow> self=this;
    const QPointer<QWidget> refreshing=refresh;
    if(refreshing && tabs_->indexOf(refreshing)<0) return tableCommandFailure(2501,"Abfragedokument ist nicht mehr geöffnet.");
    if(executingQueries_.contains(name.toCaseFolded())) return tableCommandFailure(3251,"Rekursive Ausführung derselben Abfrage ist nicht implementiert.");
    const auto database=db_; const auto identity=db_.databaseName();
    const auto generation=property("la_project_generation").toULongLong();
    const auto alive=[self,identity,generation] {
        return self && self->db_.isOpen() && self->db_.databaseName()==identity && self->property("la_project_generation").toULongLong()==generation;
    };
    try {
        QString canonical;bool owned=false;QString source;
        try {source=linaccess::accessQuerySource(database,name,&canonical,&owned);}
        catch(const linaccess::VbaRuntimeError& error) {if(error.number==3265) return tableCommandFailure(7874,"Gespeicherte Abfrage nicht gefunden.");throw;}
        const auto revisionMatches=[&] {
            if(!alive()) return false;
            QString currentName;bool currentOwned=false;
            try {return linaccess::accessQuerySource(database,canonical,&currentName,&currentOwned)==source && currentName==canonical && currentOwned==owned;}
            catch(const std::exception&) {return false;}
        };
        const auto plan=linaccess::compileAccessQuery(source);
        if(!plan.makeTable.isEmpty() || !isSelect(plan.sql)) return tableCommandFailure(3251,"Nur schreibgeschützte SELECT-Abfragen werden als Dokument geöffnet.");
        if(mode==1) {
            QVector<linaccess::AccessQueryColumn> projection;const auto table=checkedEditableGridSource(database,source,owned,nullptr,nullptr,&projection);
            if(refresh) {
                if(!refreshing || !refreshing->property("la_editable_query").toBool() || refreshing->property("la_editable_query_source").toString()!=source)
                    return tableCommandFailure(3251,"Geänderte Definitionen geöffneter bearbeitbarer Abfragen sind noch nicht implementiert.");
                const auto key=canonical.toCaseFolded(); executingQueries_.insert(key); ++queryExecutionDepth_;
                const auto finished=qScopeGuard([self,key] { if(self) { self->executingQueries_.remove(key); --self->queryExecutionDepth_; } });
                if(!refreshing->property("la_query_sort").toList().isEmpty()&&!nativeEditableQueryOrderingReady(refreshing))
                    return tableCommandFailure(3420,"Gespeicherte Abfrage-Sortierung wurde geändert.");
                return requeryTableDataPage(refreshing);
            }
            const int error=showTable(table,false,false,canonical,source);
            if(error) return tableCommandFailure(error,"Bearbeitbare Abfrage konnte nicht geöffnet werden.");
            return {{"handled",true},{"error",0}};
        }
        if(!refreshing && (!finishActiveDataEditors() || !AccessFormPreview::activateProjectDocument(database,this,nullptr))) return tableCommandFailure(2501,"Dokumentwechsel wurde abgebrochen.");
        if(!alive()) return tableCommandFailure(2501,"Projekt wurde während des Dokumentwechsels geschlossen.");
        if(!revisionMatches()) return tableCommandFailure(3420,"Gespeicherte Abfrage wurde während des Öffnens geändert.");
        QMap<QString,QVariant> parameters;
        for(const auto& parameter:plan.parameters) {
            bool accepted=false;
            const auto value=QInputDialog::getText(self,"Abfrageparameter",parameter.name+" ("+parameter.type+")",QLineEdit::Normal,{},&accepted);
            if(!alive() || !accepted) return tableCommandFailure(2501,"Abfrageparameter wurden abgebrochen.");
            if(!revisionMatches()) return tableCommandFailure(3420,"Gespeicherte Abfrage wurde während der Parametereingabe geändert.");
            parameters.insert(parameter.name.toCaseFolded(),value);
        }
        std::optional<NativeQueryCriteriaProof> sortProof;QPointer<QTableView> sortedView;QPointer<linaccess::AccessQueryModel> sortedModel;QString orderText;
        const auto order=refreshing?refreshing->property("la_query_sort").toList():QVariantList{};
        if(!order.isEmpty()) {
            sortedView=refreshing->findChild<QTableView*>("native-query-view");
            sortedModel=sortedView?dynamic_cast<linaccess::AccessQueryModel*>(sortedView->model()):nullptr;
            sortProof=nativeReadOnlyCriteriaProof(database,refreshing,sortedModel);
            if(sortProof->source!=source||nativeQuerySortProofState(*sortProof)!=refreshing->property("la_query_sort_proof").toMap())
                throw linaccess::VbaRuntimeError(3420,"Query sort source changed before Requery");
            orderText=nativeQueryOrderText(*sortProof,nativeSortFromVariant(order));
        }
        auto page=std::make_unique<QWidget>();
        auto* layout=new QVBoxLayout(page.get());
        layout->addWidget(new QLabel("Abfrage: "+canonical+" — Schreibgeschützt",page.get()));
        auto* model=new linaccess::AccessQueryModel(page.get());
        {
            const auto key=canonical.toCaseFolded();
            if(executingQueries_.contains(key)) return tableCommandFailure(3251,"Rekursive Ausführung derselben Abfrage ist nicht implementiert.");
            executingQueries_.insert(key); ++queryExecutionDepth_;
            const auto finished=qScopeGuard([self,key] { if(self) { self->executingQueries_.remove(key); --self->queryExecutionDepth_; } });
            model->executeFilteredSorted(database,source,parameters,refreshing ? refreshing->property("la_datasheet_filter").toString() : QString{},orderText);
        }
        if(!alive() || linaccess::vbaExecutionStopRequested()) return tableCommandFailure(2501,"Abfrageöffnung wurde beendet.");
        if(refresh) {
            if(!refreshing || tabs_->indexOf(refreshing)<0) return tableCommandFailure(2501,"Abfragedokument wurde während der Ausführung geschlossen.");
            const QPointer<QTableView> target=refreshing->findChild<QTableView*>("native-query-view");
            if(!target) return tableCommandFailure(2501,"Abfrageansicht ist nicht mehr verfügbar.");
            if(sortProof) {
                if(!revisionMatches()||target!=sortedView||!sortedModel||target->model()!=sortedModel||nativeReadOnlyCriteriaProof(database,refreshing,sortedModel)!=*sortProof||
                   refreshing->property("la_query_sort").toList()!=order||model->columnCount()!=sortProof->fields.size())
                    throw linaccess::VbaRuntimeError(3420,"Query sort source changed during Requery");
                for(int i=0;i<model->columnCount();++i)if(model->headerData(i,Qt::Horizontal,Qt::DisplayRole).toString()!=sortProof->fields[i])
                    throw linaccess::VbaRuntimeError(3420,"Query sort result fields changed");
            } else if(refreshing->property("la_datasheet_query_source").toString()!=source) {
                refreshing->setProperty("la_datasheet_last_sort",QVariant{});refreshing->setProperty("la_query_last_sort_proof",QVariant{});refreshing->setProperty("la_query_advanced_state",QVariant{});
            }
            const int column=qMax(0,target->currentIndex().column());
            const QPointer<QAbstractItemModel> previous=target->model();
            const QPointer<linaccess::AccessQueryModel> replacement=model;
            model->setParent(refreshing); target->setModel(model);
            if(previous) previous->deleteLater();
            if(!alive() || !refreshing || !target || !replacement || tabs_->indexOf(refreshing)<0)
                return tableCommandFailure(2501,"Abfragedokument wurde beim Ergebnisaustausch geschlossen.");
            refreshing->setProperty("la_datasheet_query_source",source);refreshing->setProperty("la_datasheet_query_parameters",parameters);
            if(model->rowCount() && model->columnCount()) target->setCurrentIndex(model->index(0,qMin(column,model->columnCount()-1)));
            if(!alive() || !refreshing || !target || !replacement || linaccess::vbaExecutionStopRequested())
                return tableCommandFailure(2501,"Abfragedokument wurde während der Auswahl geschlossen.");
            return {{"handled",true},{"error",0}};
        }
        auto* table=new linaccess::NativeQueryView(page.get()); table->setObjectName("native-query-view"); table->setModel(model); table->setEditTriggers(QAbstractItemView::NoEditTriggers);
        if(model->rowCount() && model->columnCount()) table->setCurrentIndex(model->index(0,0));
        table->installEventFilter(this); layout->addWidget(table);
        auto* document=page.release(); document->setParent(tabs_);
        const QPointer<QWidget> registered=document;
        tagProjectObject(document,this,db_,"query",canonical); document->setProperty("la_project_object_scope","tab");
        document->setProperty("la_query_data_mode",2);document->setProperty("la_datasheet_query_source",source);document->setProperty("la_datasheet_query_parameters",parameters);installDatasheetFilter(document,layout);
        table->setContextMenuPolicy(Qt::CustomContextMenu);
        connect(table,&QWidget::customContextMenuRequested,document,[self=QPointer<MainWindow>(this),page=QPointer<QWidget>(document),view=QPointer<linaccess::NativeQueryView>(table)](const QPoint& point) {
            using namespace linaccess;
            if(!self||!page||!view||self->activeDataPage_!=page||self->tabs_->currentWidget()!=page||activePreviewDocument()||!AccessFormPreview::databaseWindowActive(self)||!view->selectionModel())return;
            const auto clicked=view->indexAt(point);if(clicked.isValid()&&!view->selectionModel()->isSelected(clicked))view->setCurrentIndex(clicked);
            QMenu menu;menu.setObjectName("native-query-context-menu");QObject::connect(view,&QObject::destroyed,&menu,&QMenu::close);
            const QPointer<QMenu> popup=&menu;
            auto* copy=menu.addAction("&Kopieren");copy->setEnabled(view->selectionModel()->hasSelection());QObject::connect(copy,&QAction::triggered,&menu,[self,view]{try{if(view)view->copySelection();}catch(const VbaRuntimeError& error){if(self)self->statusBar()->showMessage(QString::fromUtf8(error.what()),10000);}});
            try {
                auto* model=dynamic_cast<AccessQueryModel*>(view->model());const auto proof=nativeReadOnlyCriteriaProof(self->db_,page,model);
                const auto cell=view->currentIndex();const auto field=proof.fields.value(cell.column());const auto daoType=nativeCriteriaDaoType(proof.types.value(cell.column()));
                if(daoType&&!field.isEmpty()&&!nativeDataSelectionFilter(page,false).isEmpty()) {
                    const auto database=self->db_.databaseName(),connection=self->db_.connectionName();const auto generation=self->property("la_project_generation");
                    const auto snapshot=[self,page,view,proof,field,database,connection,generation]() -> QVariantMap {
                        if(!self||!page||!view||self->activeDataPage_!=page||self->tabs_->currentWidget()!=page||activePreviewDocument()||!AccessFormPreview::databaseWindowActive(self)||
                           !self->db_.isOpen()||self->db_.databaseName()!=database||self->db_.connectionName()!=connection||self->property("la_project_generation")!=generation||!nativeDataFilterReady(page)||nativeDataSelectionFilter(page,false).isEmpty())return {};
                        try{auto* model=dynamic_cast<AccessQueryModel*>(view->model());if(nativeReadOnlyCriteriaProof(self->db_,page,model)!=proof)return {};
                            const auto cell=view->currentIndex();if(!cell.isValid()||proof.fields.value(cell.column())!=field)return {};QVariantList raw;for(int i=0;i<model->columnCount();++i)raw.append(model->data(model->index(cell.row(),i),Qt::EditRole));
                            return {{"row",cell.row()},{"column",cell.column()},{"values",raw},{"filter",page->property("la_datasheet_filter")}};
                        }catch(const std::exception&){return {};}
                    };
                    auto recorded=std::make_shared<QVariantMap>(snapshot());auto anchor=std::make_shared<QPersistentModelIndex>(cell);
                    if(!recorded->isEmpty()) {
                        const auto valid=[snapshot,recorded,anchor,view]{return view&&anchor->isValid()&&view->currentIndex()==*anchor&&snapshot()==*recorded;};
                        menu.addSeparator();
                        for(const auto& item:QVector<QPair<int,QString>>{{208,"Auswahlbasierter Filter"},{277,"Auswahlausschließender Filter"},{144,"Filter/Sortierung entfernen"}}) {
                            auto* action=menu.addAction(item.second);action->setObjectName("query-context-filter-"+QString::number(item.first));action->setEnabled(canRunNativeDataFilterCommand(page,item.first));
                            QObject::connect(action,&QAction::triggered,&menu,[self,valid,code=item.first]{if(self&&valid()){const auto r=self->dispatchTableCommand(code);if(r.value("error").toInt())self->statusBar()->showMessage(r.value("description").toString(),10000);}});
                        }
                        auto* entry=new QWidgetAction(&menu);auto* row=new QWidget(&menu);auto* layout=new QHBoxLayout(row);layout->setContentsMargins(8,3,8,3);auto* label=new QLabel("Filtern nach:",row);auto* input=new NativeFilterForInput(row);input->setObjectName("native-query-filter-for-input");input->setAccessibleName("Filtern nach");input->setMaxLength(8192);label->setBuddy(input);layout->addWidget(label);layout->addWidget(input);entry->setDefaultWidget(row);menu.addAction(entry);
                        const QPointer<NativeFilterForInput> expression=input;
                        input->submit=[self,page,view,valid,snapshot,recorded,anchor,popup,expression,field,daoType](bool close) {
                            if(!self||!popup||!expression)return;if(!valid()){popup->close();return;}
                            try {
                                const auto term=QString::fromStdString(nativeBuildCriteria({VbaValue::string(field.toStdString()),VbaValue::integer(daoType),VbaValue::string(expression->text().toStdString())}).asText());
                                const auto prior=recorded->value("filter").toString();const auto proposed=prior.trimmed().isEmpty()?term:"("+prior+") AND ("+term+")";
                                if(proposed.size()>32768)throw VbaRuntimeError(3251,"Filter criteria too large");
                                const int column=recorded->value("column").toInt();const auto result=self->filterDatasheetInternal(proposed,false,{});
                                if(!self||!popup||!expression||!view||!page)return;
                                if(const auto error=result.value("error").toInt())throw VbaRuntimeError(error,result.value("description").toString().toStdString());
                                // The result model was replaced by the real query
                                // executor. Confirm a fresh model/cell proof.
                                if(view->currentIndex().isValid()&&column>=0&&column<view->model()->columnCount()&&!view->isColumnHidden(column))view->setCurrentIndex(view->model()->index(view->currentIndex().row(),column));
                                if(close){popup->close();return;}
                                *anchor=QPersistentModelIndex(view->currentIndex());*recorded=snapshot();if(recorded->isEmpty()||!anchor->isValid()){popup->close();return;}
                                expression->clear();expression->setFocus();
                            }catch(const VbaRuntimeError& error){if(self)self->statusBar()->showMessage("Filter nicht angewendet ("+QString::number(error.number)+").",10000);}
                            catch(const std::exception&){if(self)self->statusBar()->showMessage("Filter nicht angewendet.",10000);}
                        };
                    }
                }
            }catch(const std::exception&) {/* Unproven result retains the read-only copy menu. */}
            if(view)menu.exec(view->viewport()->mapToGlobal(point));
        });

        for(const auto key:{QKeySequence(Qt::ControlModifier|Qt::Key_W),QKeySequence(Qt::ControlModifier|Qt::Key_F4)}) {
            auto* close=new QShortcut(key,document); close->setContext(Qt::WidgetWithChildrenShortcut);
            connect(close,&QShortcut::activated,document,[this,document] { const int index=tabs_->indexOf(document); if(index>=0) emit tabs_->tabCloseRequested(index); });
        }
        for(const auto key:{QKeySequence(Qt::ControlModifier|Qt::Key_C),QKeySequence(Qt::ControlModifier|Qt::Key_Insert)}) {
            auto* copy=new QShortcut(key,document); copy->setContext(Qt::WidgetWithChildrenShortcut);
            connect(copy,&QShortcut::activated,document,[this] {
                const auto result=dispatchTableCommand(190);
                if(result.value("error").toInt()) statusBar()->showMessage(result.value("description").toString(),10000);
            });
        }
        for(const auto key:{QKeySequence(Qt::ControlModifier|Qt::Key_F),QKeySequence(Qt::ShiftModifier|Qt::Key_F4)}) {
            auto* find=new QShortcut(key,document); find->setContext(Qt::WidgetWithChildrenShortcut);
            connect(find,&QShortcut::activated,document,[this,key] {
                const auto result=dispatchTableCommand(key==QKeySequence(Qt::ControlModifier|Qt::Key_F) ? 30 : 341);
                if(result.value("error").toInt()) statusBar()->showMessage(result.value("description").toString(),10000);
            });
        }
        auto* zoom=new QShortcut(QKeySequence(Qt::ShiftModifier|Qt::Key_F2),document); zoom->setContext(Qt::WidgetWithChildrenShortcut);
        connect(zoom,&QShortcut::activated,document,[this] {
            const auto result=dispatchTableCommand(179);
            if(result.value("error").toInt()) statusBar()->showMessage(result.value("description").toString(),10000);
        });
        auto* requery=new QShortcut(QKeySequence(Qt::ShiftModifier|Qt::Key_F9),document);
        requery->setContext(Qt::WidgetWithChildrenShortcut);
        connect(requery,&QShortcut::activated,document,[this] {
            const auto result=requeryTableDocument();
            if(const int error=result.value("error").toInt()) statusBar()->showMessage(result.value("description").toString()+" ("+QString::number(error)+")",10000);
        });
        tabs_->setCurrentIndex(tabs_->addTab(document,"Abfrage: "+canonical));
        const bool activated=activateDataPage(document);
        if(!alive() || !registered) return tableCommandFailure(2501,"Abfragedokument wurde während der Aktivierung geschlossen.");
        if(!activated) {
            const int index=tabs_->indexOf(document); if(index>=0) tabs_->removeTab(index);
            document->deleteLater(); return tableCommandFailure(2501,"Abfrageaktivierung wurde abgebrochen.");
        }
        table->setFocus();
        return {{"handled",true},{"error",0}};
    } catch(const linaccess::VbaExecutionStopped&) { return tableCommandFailure(2501,"Abfrageöffnung wurde beendet."); }
    catch(const linaccess::VbaRuntimeError& error) { return tableCommandFailure(error.number,QString::fromUtf8(error.what())); }
    catch(const std::exception&) { return tableCommandFailure(3146,"Abfrage konnte nicht ausgeführt werden."); }
}

QVariantMap MainWindow::closeQueryDocument(int type,const QString& name,int save) {
    const bool active=!activePreviewDocument() && AccessFormPreview::databaseWindowActive(this) && activeDataPage_
        && tabs_->currentWidget()==activeDataPage_ && activeDataPage_->property("la_project_object_kind").toString()=="query";
    if(type!=1 && !(type==-1 && active)) return {};
    if(save<0 || save>2) return tableCommandFailure(5,"Ungültige Speicheroption.");
    if(!db_.isOpen() || QApplication::activeModalWidget()) return tableCommandFailure(2046,"Abfrage kann in diesem Kontext nicht geschlossen werden.");
    const QPointer<QWidget> page=name.isEmpty() ? (active ? activeDataPage_.data() : nullptr) : findOpenQuery(name);
    if(!page || tabs_->indexOf(page)<0) return tableCommandFailure(3251,"Die angeforderte offene Abfrage ist nicht verfügbar.");
    if(page->property("la_editable_query").toBool()) return closeTableDataPage(page);
    tabs_->removeTab(tabs_->indexOf(page)); page->hide(); page->deleteLater();
    return {{"handled",true},{"error",0}};
}

QVariantMap MainWindow::dispatchTableCommand(int command) {
    const QPointer<QWidget> page=activeDataPage_;
    if(!db_.isOpen() || activePreviewDocument() || !AccessFormPreview::databaseWindowActive(this) || !page || tabs_->indexOf(page)<0 || tabs_->currentWidget()!=page) return {};
    if(QApplication::activeModalWidget()) return tableCommandFailure(2046,"Tabellenbefehl ist durch ein modales Fenster blockiert.");
    if(command==99&&page->property("la_project_object_kind").toString()=="query") {
        if(!canRunNativeDataFilterCommand(page,command))return tableCommandFailure(2046,"Spezialfilter für diese Abfrage nicht verfügbar.");
        using namespace linaccess;
        const bool editable=page->property("la_editable_query").toBool();
        const QPointer<MainWindow> self=this;const QPointer<QTableView> view=nativeDataFilterView(page);
        const QPointer<QAbstractItemModel> model=view?view->model():nullptr;
        if(!model||!view)return tableCommandFailure(2046,"Abfrageansicht nicht verfügbar.");
        const auto database=db_.databaseName(),connection=db_.connectionName();const auto generation=property("la_project_generation");
        const auto resolve=[&] {
            if(!self||!page||!view||!model||view->model()!=model||!db_.isOpen()||db_.databaseName()!=database||db_.connectionName()!=connection||
               property("la_project_generation")!=generation||activeDataPage_!=page||tabs_->currentWidget()!=page||
               activePreviewDocument()||!AccessFormPreview::databaseWindowActive(this)||(editable?!nativeEditableQueryOrderingReady(page):!nativeReadOnlyQueryCriteriaReady(page,db_)))
                throw VbaRuntimeError(3420,"Advanced query filter result changed");
            if(editable)return nativeEditableQueryCriteriaProof(db_,page,dynamic_cast<AccessTableView*>(view.data()),qobject_cast<AccessTableModel*>(model.data()));
            return nativeReadOnlyCriteriaProof(db_,page,dynamic_cast<AccessQueryModel*>(model.data()));
        };
        try {
            const auto proof=resolve();const auto initial=page->property("la_datasheet_filter").toString();
            const auto order=page->property("la_query_sort").toList();const auto prior=page->property("la_query_advanced_state").toMap();
            QVector<NativeAdvancedFilterField> fields;
            for(int i=0;i<proof.fields.size();++i)if(nativeFindFieldKind(proof.types.value(i))!=NativeFindFieldKind::Unsupported)
                fields.append({proof.fields[i],i,nativeCriteriaDaoType(proof.types[i]),true});
            QVariantList saved;
            if(prior.value("object").toString()==proof.object&&prior.value("source").toString()==proof.source&&prior.value("filter").toString()==initial&&prior.value("sort").toList()==order) {
                if(prior.value("schema").toString()!=proof.schema||prior.value("schema_version").toLongLong()!=proof.version)throw VbaRuntimeError(3420,"Saved advanced query schema changed");
                saved=prior.value("columns").toList();
            }else if(!initial.trimmed().isEmpty())throw VbaRuntimeError(3251,"Previous query filter cannot be reconstructed");
            else for(const auto& key:nativeSortFromVariant(order)){
                const auto it=std::find_if(fields.cbegin(),fields.cend(),[&](const auto& field){return field.column==key.first;});
                if(it==fields.cend())throw VbaRuntimeError(3420,"Query sort field changed");
                saved.append(QVariantMap{{"column",key.first},{"field",it->name},{"sort",int(key.second)},{"criteria",QStringList{}}});
            }
            const auto result=nativeAdvancedFilterWindow(this,proof.object,fields,saved);
            if(!result.applied)return {{"handled",true},{"error",0}};
            if(resolve()!=proof||page->property("la_datasheet_filter").toString()!=initial||page->property("la_query_sort").toList()!=order)
                throw VbaRuntimeError(3420,"Advanced query target changed");
            const auto applied=filterDatasheetInternal(result.filter,result.filter.isEmpty(),{},result.sort);
            if(page&&applied.value("error").toInt()==0)page->setProperty("la_query_advanced_state",QVariantMap{{"filter",result.filter},{"object",proof.object},{"source",proof.source},{"schema",proof.schema},{"schema_version",proof.version},{"sort",nativeSortVariant(result.sort)},{"columns",result.columns}});
            return applied;
        }catch(const VbaRuntimeError& error){return tableCommandFailure(error.number,QString::fromUtf8(error.what()));}
        catch(const std::exception&){return tableCommandFailure(3146,"Spezialfilter der Abfrage fehlgeschlagen.");}
    }
    if(command==99) {
        if(!canRunNativeDataFilterCommand(page,command))return tableCommandFailure(2046,"Spezialfilter/Sortierung ist für dieses Datenblatt nicht verfügbar.");
        using namespace linaccess;
        const QPointer<MainWindow> self=this;
        const QPointer<AccessTableView> table=dynamic_cast<AccessTableView*>(nativeDataFilterView(page));
        const QPointer<AccessTableModel> model=table?qobject_cast<AccessTableModel*>(table->model()):nullptr;
        if(!model||!table)return tableCommandFailure(2046,"Tabellenansicht nicht verfügbar.");
        try {
            const auto name=model->tableName(),database=db_.databaseName(),connection=db_.connectionName(),schema=editableSourceSchema(db_,name);
            const auto schemaVersion=[&]{QSqlQuery q(db_);if(!q.exec("PRAGMA main.schema_version")||!q.next())throw VbaRuntimeError(3420,"Cannot validate advanced filter schema generation");return q.value(0).toLongLong();};
            const auto version=schemaVersion();const auto generation=property("la_project_generation");
            if(model->database().connectionName()!=connection||model->database().databaseName()!=database)throw VbaRuntimeError(3420,"Advanced filter database changed");
            const auto initial=page->property("la_datasheet_filter").toString();const auto order=model->nativeSortOrdering();
            const auto prior=page->property("la_advanced_filter_state").toMap();
            QVector<NativeAdvancedFilterField> fields;const auto record=model->record();
            for(int i=0;i<record.count();++i) {
                if(!model->isSearchableColumn(i))continue;
                const auto type=nativeCriteriaDaoType(model->fieldSqlType(i).toUpper());
                fields.append({record.fieldName(i),i,type,true});
            }
            QVariantList saved;
            if(prior.value("filter").toString()==initial&&prior.value("table").toString()==name&&prior.value("sort").toList()==nativeSortVariant(order)) {
                if(prior.value("schema").toString()!=schema||prior.value("schema_version").toLongLong()!=version)throw VbaRuntimeError(3420,"Saved advanced filter schema changed");
                saved=prior.value("columns").toList();
            } else if(!initial.trimmed().isEmpty())throw VbaRuntimeError(3251,"Previous filter cannot be reconstructed as a native design grid");
            else for(const auto& key:order) {
                const auto it=std::find_if(fields.cbegin(),fields.cend(),[&](const auto& field){return field.column==key.first;});
                if(it==fields.cend())throw VbaRuntimeError(3251,"Current sort field unavailable in advanced filter");
                saved.append(QVariantMap{{"column",key.first},{"field",it->name},{"sort",int(key.second)},{"criteria",QStringList{}}});
            }
            const auto prove=[&] {
                if(!self||!page||!table||!model||!db_.isOpen()||db_.databaseName()!=database||db_.connectionName()!=connection||property("la_project_generation")!=generation||
                   activeDataPage_!=page||tabs_->currentWidget()!=page||table->model()!=model||model->tableName()!=name||!nativeDataFilterReady(page)||
                   page->property("la_datasheet_filter").toString()!=initial||model->nativeSortOrdering()!=order||editableSourceSchema(db_,name)!=schema||schemaVersion()!=version)
                    throw VbaRuntimeError(3420,"Advanced filter source changed");
            };
            QStringList recordFields;for(int i=0;i<record.count();++i)recordFields.append(record.fieldName(i));
            NativeAdvancedTableQueryStore store(db_,name,schema,recordFields,fields,prove);
            bool savedAny=false;NativeAdvancedFilterIO io;
            io.save=[&](QWidget* dialog,const NativeAdvancedFilterResult& result){const bool saved=store.save(dialog,result);savedAny|=saved;return saved;};
            io.load=[&](QWidget* dialog){return store.load(dialog);};
            const auto result=nativeAdvancedFilterWindow(this,name,fields,saved,false,io);
            if(savedAny&&self)refreshExplorer();
            if(!result.applied)return {{ "handled",true},{"error",0}};
            prove();
            const auto applied=filterDatasheetInternal(result.filter,result.filter.isEmpty(),{},result.sort);
            if(page&&applied.value("error").toInt()==0)page->setProperty("la_advanced_filter_state",QVariantMap{{"filter",result.filter},{"table",name},{"schema",schema},{"schema_version",version},{"sort",nativeSortVariant(result.sort)},{"columns",result.columns}});
            return applied;
        }catch(const VbaRuntimeError& error){return tableCommandFailure(error.number,QString::fromUtf8(error.what()));}
        catch(const std::exception&){return tableCommandFailure(3146,"Spezialfilter/Sortierung fehlgeschlagen.");}
    }
    if(command==207&&page->property("la_project_object_kind").toString()=="query") {
        if(!canRunNativeDataFilterCommand(page,command))return tableCommandFailure(2046,"Formularbasierter Abfragefilter ist für dieses Datenblatt nicht verfügbar.");
        using namespace linaccess;
        const bool editable=page->property("la_editable_query").toBool();
        const QPointer<MainWindow> self=this;
        const QPointer<QTableView> view=editable?page->findChild<QTableView*>("native-editable-query-view"):nativeDataFilterView(page);
        const QPointer<QAbstractItemModel> model=view?view->model():nullptr;
        if(!model||!view)return tableCommandFailure(2046,"Abfrageansicht nicht verfügbar.");
        const auto database=db_.databaseName(),connection=db_.connectionName();const auto generation=property("la_project_generation");
        const auto resolve=[&]() -> NativeQueryCriteriaProof {
            if(!self||!page||!view||!model||view->model()!=model||!db_.isOpen()||db_.databaseName()!=database||db_.connectionName()!=connection||property("la_project_generation")!=generation||
               activeDataPage_!=page||tabs_->currentWidget()!=page||activePreviewDocument()||!AccessFormPreview::databaseWindowActive(this)||
               (editable?!nativeEditableQueryCriteriaReady(page):!nativeDataFilterReady(page)))throw VbaRuntimeError(3420,"Query filter document changed");
            if(editable)return nativeEditableQueryCriteriaProof(db_,page,dynamic_cast<AccessTableView*>(view.data()),qobject_cast<AccessTableModel*>(model.data()));
            return nativeReadOnlyCriteriaProof(db_,page,dynamic_cast<AccessQueryModel*>(model.data()));
        };
        try {
            const auto proof=resolve();const auto initial=page->property("la_datasheet_filter").toString();const auto savedState=page->property("la_query_filter_by_form_state").toMap();
            if(!initial.trimmed().isEmpty()&&(savedState.value("table").toString()!=proof.table||savedState.value("schema").toString()!=proof.schema||savedState.value("schema_version").toLongLong()!=proof.version))throw VbaRuntimeError(3420,"Saved query criteria source changed");
            QVector<NativeCriteriaField> fields;QVector<NativeCriteriaLabel> labels;auto* header=view->horizontalHeader();const int h=qMax(20,header->height()),rowHeight=qMax(24,view->verticalHeader()->defaultSectionSize());int x=0;
            for(int visual=0;visual<header->count();++visual) {const int logical=header->logicalIndex(visual);if(view->isColumnHidden(logical))continue;
                const int width=qMax(20,header->sectionSize(logical));if(x+width>16384)throw VbaRuntimeError(3251,"Filter By Form surface exceeds bounds");
                const auto field=proof.fields.value(logical);const auto type=nativeCriteriaDaoType(proof.types.value(logical));
                labels.append({field,QRect(x,0,width,h),header->font(),Qt::AlignVCenter|Qt::AlignLeft,false});
                if(type&&!field.isEmpty())fields.append({field.toCaseFolded(),field,QRect(x,h,width,rowHeight),view->font(),type,true});x+=width;
            }
            const auto rows=initial.trimmed().isEmpty()?QVariantList{}:savedState.value("rows").toList();const auto result=nativeFilterCriteriaWindow(this,proof.object,QSize(x,h+rowHeight+8),fields,labels,rows);
            if(!result.applied)return {{"handled",true},{"error",0}};
            if(resolve()!=proof||page->property("la_datasheet_filter").toString()!=initial)throw VbaRuntimeError(3420,"Query filter target or criteria changed");
            const auto applied=filterDatasheetInternal(result.filter,result.filter.isEmpty(),{});
            if(page&&applied.value("error").toInt()==0)page->setProperty("la_query_filter_by_form_state",QVariantMap{{"filter",result.filter},{"object",proof.object},{"source",proof.source},{"table",proof.table},{"schema",proof.schema},{"schema_version",proof.version},{"rows",result.rows}});
            return applied;
        }catch(const VbaRuntimeError& error){return tableCommandFailure(error.number,QString::fromUtf8(error.what()));}
        catch(const std::exception&){return tableCommandFailure(3146,"Formularbasierter Abfragefilter fehlgeschlagen.");}
    }
    if(command==207) {
        if(!canRunNativeDataFilterCommand(page,command))return tableCommandFailure(2046,"Formularbasierter Filter ist für dieses Datenblatt nicht verfügbar.");
        const QPointer<MainWindow> self=this;const QPointer<linaccess::AccessTableView> table=dynamic_cast<linaccess::AccessTableView*>(nativeDataFilterView(page));
        const QPointer<linaccess::AccessTableModel> model=table?qobject_cast<linaccess::AccessTableModel*>(table->model()):nullptr;
        if(!model||!table)return tableCommandFailure(2046,"Tabellenansicht nicht verfügbar.");
        try {
            using namespace linaccess;
            const auto name=model->tableName(),database=db_.databaseName(),connection=db_.connectionName(),schema=editableSourceSchema(db_,name);
            const auto schemaVersion=[&]{QSqlQuery q(db_);if(!q.exec("PRAGMA main.schema_version")||!q.next())throw VbaRuntimeError(3420,"Cannot validate table schema generation");return q.value(0).toLongLong();};
            const auto version=schemaVersion();if(model->database().connectionName()!=connection||model->database().databaseName()!=database)throw VbaRuntimeError(3420,"Table filter database changed");
            const auto initial=page->property("la_datasheet_filter").toString();const auto generation=property("la_project_generation");
            const auto savedState=page->property("la_table_filter_by_form_state").toMap();
            if(!initial.trimmed().isEmpty()&&(savedState.value("schema").toString()!=schema||savedState.value("schema_version").toLongLong()!=version))throw VbaRuntimeError(3420,"Saved table filter field schema changed");
            const auto fieldsRecord=model->record();auto* header=table->horizontalHeader();const int h=qMax(20,header->height());const int rowHeight=qMax(24,table->verticalHeader()->defaultSectionSize());int x=0;
            QVector<NativeCriteriaField> fields;QVector<NativeCriteriaLabel> labels;QSet<QString> used;
            for(int visual=0;visual<header->count();++visual) {
                const int logical=header->logicalIndex(visual);if(table->isColumnHidden(logical))continue;
                const int width=qMax(20,header->sectionSize(logical));if(x+width>16384)throw VbaRuntimeError(3251,"Filter By Form surface exceeds bounds");
                labels.append({model->headerData(logical,Qt::Horizontal,Qt::DisplayRole).toString(),QRect(x,0,width,h),header->font(),Qt::AlignVCenter|Qt::AlignLeft,false});
                if(logical>=0&&logical<fieldsRecord.count()&&model->isSearchableColumn(logical)) {
                    const auto field=fieldsRecord.fieldName(logical),key=field.toCaseFolded();const auto type=nativeCriteriaDaoType(model->fieldSqlType(logical).toUpper());
                    if(type&&!used.contains(key)){used.insert(key);fields.append({key,field,QRect(x,h,width,rowHeight),table->font(),type,true});}
                }
                x+=width;
            }
            const auto rows=initial.trimmed().isEmpty()?QVariantList{}:savedState.value("rows").toList();
            const auto initialOrder=model->nativeSortOrdering();
            const auto prove=[&]{
                if(!self||!page||!table||!model||!db_.isOpen()||db_.databaseName()!=database||db_.connectionName()!=connection||property("la_project_generation")!=generation||
                   activeDataPage_!=page||tabs_->currentWidget()!=page||table->model()!=model||model->tableName()!=name||!nativeDataFilterReady(page)||
                   page->property("la_datasheet_filter").toString()!=initial||model->nativeSortOrdering()!=initialOrder||editableSourceSchema(db_,name)!=schema||schemaVersion()!=version)
                    throw VbaRuntimeError(3420,"Filter By Form source changed");
            };
            QVector<NativeAdvancedFilterField> advancedFields;QStringList physicalFields;
            for(int i=0;i<fieldsRecord.count();++i) {
                physicalFields.append(fieldsRecord.fieldName(i));
                if(model->isSearchableColumn(i))advancedFields.append({fieldsRecord.fieldName(i),i,nativeCriteriaDaoType(model->fieldSqlType(i).toUpper()),true});
            }
            NativeAdvancedTableQueryStore store(db_,name,schema,physicalFields,advancedFields,prove);
            bool savedAny=false;std::optional<QVector<QPair<int,Qt::SortOrder>>> pendingSort;NativeCriteriaIO io;
            io.save=[&](QWidget* dialog,const NativeCriteriaWindowResult& draft){
                const auto advanced=advancedFromCriteriaRows(advancedFields,fields,draft.rows,pendingSort.value_or(initialOrder));
                const bool saved=store.save(dialog,advanced);savedAny|=saved;return saved;
            };
            io.load=[&](QWidget* dialog)->std::optional<QVariantList>{
                const auto entries=store.load(dialog);if(!entries)return std::nullopt;
                const auto advanced=compileNativeAdvancedColumns(advancedFields,*entries);
                const auto rows=criteriaRowsFromAdvanced(advanced,fields);
                pendingSort=advanced.sort;return rows;
            };
            const auto result=nativeFilterCriteriaWindow(this,name,QSize(x,h+rowHeight+8),fields,labels,rows,false,io);
            if(savedAny&&self)refreshExplorer();
            if(!result.applied)return {{"handled",true},{"error",0}};
            prove();
            const auto applied=filterDatasheetInternal(result.filter,result.filter.isEmpty(),{},pendingSort);
            if(page&&applied.value("error").toInt()==0)page->setProperty("la_table_filter_by_form_state",QVariantMap{{"filter",result.filter},{"table",name},{"schema",schema},{"schema_version",version},{"rows",result.rows}});
            return applied;
        }catch(const linaccess::VbaRuntimeError& error){return tableCommandFailure(error.number,QString::fromUtf8(error.what()));}
        catch(const std::exception&){return tableCommandFailure(3146,"Formularbasierter Tabellenfilter fehlgeschlagen.");}
    }
    if(command==208||command==277||command==93||command==144) {
        if(!canRunNativeDataFilterCommand(page,command))return tableCommandFailure(2046,"Filterbefehl ist für diese Auswahl nicht verfügbar.");
        auto* table=dynamic_cast<linaccess::AccessTableView*>(nativeDataFilterView(page));
        const auto* model=table?qobject_cast<linaccess::AccessTableModel*>(table->model()):nullptr;
        if(command==208||command==277) {
            const auto criteria=nativeDataSelectionFilter(page,command==277);
            if(criteria.isEmpty())return tableCommandFailure(2046,"Kein unterstützter vollständiger Feldwert ausgewählt.");
            return filterDatasheetInternal(criteria,false,{});
        }
        if(command==144) {
            const auto previous=page->property("la_datasheet_filter").toString();
            const auto previousProof=page->property("la_query_sort_proof");
            const bool editable=page->property("la_editable_query").toBool();
            std::optional<QVector<QPair<int,Qt::SortOrder>>> order=model&&!editable?std::optional(model->nativeSortOrdering()):std::nullopt;
            if(editable||(!model&&!page->property("la_query_sort").toList().isEmpty())) {
                try{order=nativeSortFromVariant(page->property("la_query_sort").toList());}
                catch(const linaccess::VbaRuntimeError& error){return tableCommandFailure(error.number,QString::fromUtf8(error.what()));}
            }
            const auto result=filterDatasheetInternal({},true,{},order?std::optional(QVector<QPair<int,Qt::SortOrder>>{}):std::nullopt);
            if(page&&result.value("error").toInt()==0) {
                page->setProperty("la_datasheet_last_filter",previous);
                page->setProperty("la_datasheet_last_sort",order?QVariant(nativeSortVariant(*order)):QVariant{});
                if(!model||editable)page->setProperty("la_query_last_sort_proof",previousProof);
            }
            return result;
        }
        const auto criteria=page->property("la_datasheet_last_filter").toString();
        std::optional<QVector<QPair<int,Qt::SortOrder>>> restore;
        if(page->property("la_datasheet_last_sort").isValid()) {
            try{restore=nativeSortFromVariant(page->property("la_datasheet_last_sort").toList());
                if((!model||page->property("la_editable_query").toBool())&&!restore->isEmpty()) {
                    auto* view=nativeDataFilterView(page);
                    const auto proof=model?nativeEditableQueryCriteriaProof(db_,page,dynamic_cast<linaccess::AccessTableView*>(view),const_cast<linaccess::AccessTableModel*>(model)):
                        nativeReadOnlyCriteriaProof(db_,page,view?dynamic_cast<linaccess::AccessQueryModel*>(view->model()):nullptr);
                    if(page->property("la_query_last_sort_proof").toMap()!=nativeQuerySortProofState(proof))throw linaccess::VbaRuntimeError(3420,"Saved query sort source changed");
                }}
            catch(const linaccess::VbaRuntimeError& error){return tableCommandFailure(error.number,QString::fromUtf8(error.what()));}
        }
        return filterDatasheetInternal(criteria,criteria.trimmed().isEmpty(),{},restore);
    }
    if(command==32) return setupDatasheetPage();
    if(command==340) return outputDatasheet(false);
    if(command==54) return previewDatasheet();
    if((page->property("la_project_object_kind").toString()=="query" && !page->property("la_editable_query").toBool())) {
        if(const auto focused=focusedDataTextCommand(page->findChild<QTableView*>("native-query-view"),command);focused.value("handled").toBool()) return focused;
    }
    if((page->property("la_project_object_kind").toString()=="query" && !page->property("la_editable_query").toBool()) && (command==50 || command==109)) {
        auto* view=page->findChild<QTableView*>("native-query-view");
        if(!view || !view->model() || !view->selectionModel()) return tableCommandFailure(2046,"Kein natives Abfrageergebnis verfügbar.");
        if(command==50) {
            if(!view->currentIndex().isValid()) return tableCommandFailure(2046,"Kein aktueller Abfragedatensatz.");
            view->selectionModel()->select(view->currentIndex(),QItemSelectionModel::ClearAndSelect|QItemSelectionModel::Rows);
        } else {
            if(static_cast<qint64>(view->model()->rowCount())*view->model()->columnCount()>1000000)
                return tableCommandFailure(3251,"Abfrageauswahl überschreitet die native Zellgrenze.");
            view->selectAll();
        }
        view->setFocus(); return {{"handled",true},{"error",0}};
    }
    if((page->property("la_project_object_kind").toString()=="query" && !page->property("la_editable_query").toBool()) && command==190) {
        auto* view=dynamic_cast<linaccess::NativeQueryView*>(page->findChild<QTableView*>("native-query-view"));
        if(!view) return tableCommandFailure(2046,"Kein natives Abfrageergebnis verfügbar.");
        try {
            view->copySelection();
            return {{"handled",true},{"error",0}};
        } catch(const linaccess::VbaRuntimeError& error) { return tableCommandFailure(error.number,"Die Abfrageauswahl kann nicht verlustfrei als Text kopiert werden."); }
    }
    if((page->property("la_project_object_kind").toString()=="query" && !page->property("la_editable_query").toBool()) && (command==30 || command==341)) {
        auto* view=dynamic_cast<linaccess::NativeQueryView*>(page->findChild<QTableView*>("native-query-view"));
        if(!view) return tableCommandFailure(2046,"Keine native Abfrageansicht.");
        try {
            if(command==30 || !view->hasFindText()) view->openFindDialog(); else view->repeatFind();
            return {{"handled",true},{"error",0}};
        } catch(const linaccess::VbaRuntimeError& error) { return tableCommandFailure(error.number,QString::fromUtf8(error.what())); }
    }
    if((page->property("la_project_object_kind").toString()=="query" && !page->property("la_editable_query").toBool()) && command==179) {
        auto* view=dynamic_cast<linaccess::NativeQueryView*>(page->findChild<QTableView*>("native-query-view"));
        if(!view || (QApplication::focusWidget() && QApplication::focusWidget()->window()!=view->window()))
            return tableCommandFailure(2046,"Kein aktives Abfragefeld für Zoom.");
        try { view->zoomField(); return {{"handled",true},{"error",0}}; }
        catch(const linaccess::VbaRuntimeError& error) { return tableCommandFailure(error.number,QString::fromUtf8(error.what())); }
    }
    if(command==97) return saveDataPage(page,false);
    if(command>=65 && command<=68) {
        const int actions[]{1,0,2,3};
        return navigateTableDocument({},actions[command-65],1,false);
    }
    if(command==28 || command==38 || command==223 || command==50 || command==109 || command==189 || command==190 || command==191 || command==199 || command==292 || command==179 || command==163 || command==164 || command==29 || command==30 || command==341) {
        QPointer<linaccess::AccessTableView> table;
        for(auto* candidate:page->findChildren<QTableView*>()) if(auto* view=dynamic_cast<linaccess::AccessTableView*>(candidate)) { table=view; break; }
        QPointer<linaccess::AccessTableModel> model=table ? qobject_cast<linaccess::AccessTableModel*>(table->model()) : nullptr;
        if(!table || !model) return tableCommandFailure(2046,"Keine aktive Tabellenzelle verfügbar.");
        if(const auto focused=focusedDataTextCommand(table,command);focused.value("handled").toBool()) return focused;
        if((command!=28 && command!=38 && command!=292 && command!=199 && command!=109 && command!=29 && command!=30 && command!=341 && !(command==191 && model->rowCount()==0)) && !table->currentIndex().isValid()) return tableCommandFailure(2046,"Keine aktive Tabellenzelle verfügbar.");
        if(command==28) {
            const QPointer<MainWindow> self=this;
            if(!table->finishEditing()) return tableModelFailure(model,2501);
            if(!self || !table || !model) return tableCommandFailure(2501,"Tabellendokument wurde während der Validierung geschlossen.");
            if(model->isDirty() && model->hasPendingRecord(table->currentIndex().row())) {
                const auto saved=saveDataPage(page,false,true);
                if(saved.value("error").toInt()) return saved;
            }
            if(!self || !table || !model) return tableCommandFailure(2501,"Tabellendokument wurde während des Speicherns geschlossen.");
            if(!table->insertRecord()) return tableModelFailure(model,2501);
        } else if(command==223) {
            if(!table->deleteCurrentRecord()) return tableModelFailure(model,2501);
        } else if(command==29) {
            if(!table->openReplaceDialog()) return tableModelFailure(model,2046);
        } else if(command==30 || command==341) {
            if(!(command==30 ? table->openFindDialog() : table->repeatFind())) return tableModelFailure(model,2046);
        } else if(command==109) {
            if(!table->selectAllRecords()) return tableModelFailure(model,2501);
        } else if(command==190) {
            if(!table->copySelection()) return tableModelFailure(model,2501);
        } else if(command==191 || command==38) {
            if(!table->pasteSelection(command==38)) return tableModelFailure(model,2046);
        } else if(command==199 || command==292) {
            if(!table->undoPastedBlock(command==199)) return tableModelFailure(model,2046);
        } else if(command==189) {
            if(!table->cutSelection()) return tableModelFailure(model,2046);
        } else if(command==179) {
            if(!table->zoomCurrentCell()) return tableModelFailure(model,2046);
        } else if(command==163 || command==164) {
            QPointer<MainWindow> self=this;
            if(!table->finishEditing()) return tableModelFailure(model,2501);
            if(!self || !table || !model) return tableCommandFailure(2501,"Tabellendokument wurde während der Validierung geschlossen.");
            if(model->isDirty()) {
                if(!model->canSubmitCurrentRecordAlone(table->currentIndex().row()))
                    return tableCommandFailure(3251,"Sortieren mit weiteren Tabellenentwürfen ist noch nicht implementiert.");
                const auto saved=saveDataPage(page,false);
                if(saved.value("error").toInt()) return saved;
            }
            if(!self || !table || !model || !table->currentIndex().isValid()) return tableCommandFailure(2501,"Keine aktive Tabellenzelle nach dem Speichern.");
            const int column=table->currentIndex().column();
            QMap<QString,QVariant> key;
            const auto primary=model->primaryKey();
            const auto record=model->record(table->currentIndex().row());
            for(int field=0;field<primary.count();++field) key.insert(primary.fieldName(field),record.value(primary.fieldName(field)));
            table->sortByColumn(column,command==164 ? Qt::DescendingOrder : Qt::AscendingOrder);
            if(!self || !table || !model) return tableCommandFailure(2501,"Tabellendokument wurde während der Sortierung geschlossen.");
            if(model->lastError().isValid()) return tableModelFailure(model,3146);
            if(!key.isEmpty()) {
                int row=0;
                for(;row<1000000;++row) {
                    while(row>=model->rowCount() && model->canFetchMore()) {
                        const int before=model->rowCount(); model->fetchMore();
                        if(!self || !table || !model) return tableCommandFailure(2501,"Tabellendokument wurde beim Laden geschlossen.");
                        if(model->rowCount()==before) break;
                    }
                    if(row>=model->rowCount()) break;
                    const auto candidate=model->record(row);
                    bool matches=true;
                    for(auto field=key.cbegin();field!=key.cend();++field)
                        if(candidate.value(field.key())!=field.value()) { matches=false; break; }
                    if(matches) { table->setCurrentIndex(model->index(row,column)); table->scrollTo(table->currentIndex()); break; }
                }
                if(row>=1000000) return tableCommandFailure(3251,"Aktueller Datensatz überschreitet die native Suchgrenze nach der Sortierung.");
            }
        } else {
            if(!table->finishEditing()) return tableModelFailure(model,2501);
            if(!table || !model || !table->currentIndex().isValid()) return tableCommandFailure(2501,"Tabellenauswahl ist nicht mehr verfügbar.");
            const QPersistentModelIndex current=table->currentIndex();
            // Select this complete record explicitly, independent of the view
            // selection anchor established when the datasheet first opened.
            table->selectionModel()->select(current,QItemSelectionModel::ClearAndSelect|QItemSelectionModel::Rows);
            if(table && current.isValid() && table->selectionModel())
                table->selectionModel()->setCurrentIndex(current,QItemSelectionModel::NoUpdate);
        }
        return {{"handled",true},{"error",0}};
    }
    return tableCommandFailure(3251,"Dieser native Tabellenbefehl ist noch nicht implementiert.");
}

QVariantMap MainWindow::setDatabaseWindowState(const QString& command) {
    if(!db_.isOpen()) return tableCommandFailure(3420,"Projekt ist geschlossen.");
    if(auto* modal=QApplication::activeModalWidget()) return tableCommandFailure(modal->objectName()=="native-module-editor" ? 3251 : 2046,"Fensterbefehl ist in diesem modalen Entwurf nicht verfügbar.");
    if(queryExecutionDepth_ || datasheetOutputActive_ || activePreviewDocument() || !AccessFormPreview::databaseWindowActive(this)) return tableCommandFailure(2046,"Kein aktives natives Datenbankfenster.");
    const QPointer<MainWindow> alive=this;
    if(command=="maximize") showMaximized();else if(command=="minimize") showMinimized();else if(command=="restore") showNormal();else return tableCommandFailure(5,"Ungültiger Fensterbefehl.");
    if(!alive || !db_.isOpen()) return tableCommandFailure(2501,"Projekt wurde während des Fensterbefehls geschlossen.");return {{"handled",true},{"error",0}};
}

void MainWindow::installDatasheetFilter(QWidget* rawPage,QBoxLayout* layout) {
    auto* row=new QHBoxLayout;auto* button=addButton(row,"Filter…");button->setObjectName("native-datasheet-filter-open");row->addStretch();layout->addLayout(row);
    const QPointer<QWidget> page=rawPage;connect(button,&QPushButton::clicked,rawPage,[this,page] {
        if(!page || !activateDataPage(page)) return;const QPointer<MainWindow> self=this;const auto generation=property("la_project_generation");const auto identity=db_.databaseName();
        QDialog dialog(this);dialog.setObjectName("native-datasheet-filter-dialog");dialog.setWindowTitle("Datenblatt filtern");auto* content=new QVBoxLayout(&dialog);content->addWidget(new QLabel("Bedingung (ohne WHERE):",&dialog));auto* expression=new QLineEdit(page->property("la_datasheet_filter").toString(),&dialog);expression->setObjectName("native-datasheet-filter-expression");expression->setMaxLength(32768);content->addWidget(expression);
        auto* buttons=new QHBoxLayout;auto* apply=addButton(buttons,"Anwenden");apply->setObjectName("native-datasheet-filter-apply");auto* clear=addButton(buttons,"Alle Datensätze");clear->setObjectName("native-datasheet-filter-clear");auto* cancel=addButton(buttons,"Abbrechen");content->addLayout(buttons);connect(apply,&QPushButton::clicked,&dialog,&QDialog::accept);connect(clear,&QPushButton::clicked,&dialog,[&dialog] {dialog.done(2);});connect(cancel,&QPushButton::clicked,&dialog,&QDialog::reject);
        const int accepted=dialog.exec();if(!self || !accepted) return;if(!page || !db_.isOpen() || db_.databaseName()!=identity || property("la_project_generation")!=generation || tabs_->indexOf(page)<0 || activeDataPage_!=page) {statusBar()->showMessage("Das Datenblatt ist nicht mehr verfügbar. (2501)",10000);return;}
        const auto result=filterDatasheet(expression->text(),accepted==2 || expression->text().trimmed().isEmpty());if(self && result.value("error").toInt()) statusBar()->showMessage(result.value("description").toString()+" ("+result.value("error").toString()+")",10000);
    });
}

QVariantMap MainWindow::filterDatasheet(const QString& criteria,bool clear) {
    return filterDatasheetInternal(criteria,clear,{});
}

QVariantMap MainWindow::filterDatasheetNamed(const QString& named,const QString& criteria) {
    return filterDatasheetInternal(criteria,false,named);
}

QVariantMap MainWindow::filterDatasheetInternal(const QString& criteria,bool clear,const QString& named,std::optional<QVector<QPair<int,Qt::SortOrder>>> requestedSort) {
    const QPointer<MainWindow> self=this;const QPointer<QWidget> page=activeDataPage_;
    if(!db_.isOpen() || queryExecutionDepth_ || datasheetOutputActive_ || QApplication::activeModalWidget() || activePreviewDocument() || !AccessFormPreview::databaseWindowActive(this) || !page || tabs_->indexOf(page)<0 || tabs_->currentWidget()!=page) return tableCommandFailure(2046,"Kein aktives Datenblatt zum Filtern verfügbar.");
    if(page->property("la_joined_editable_query").toBool()&&(!page->property("la_joined_query_overlay").toBool()||!named.trimmed().isEmpty()))
        return tableCommandFailure(3251,"Verknüpfte Datenblattfilter benötigen alle ursprünglichen Felder; benannte Filter noch nicht unterstützt.");
    const QPointer<QTableView> view=page->findChild<QTableView*>();if(!view) return tableCommandFailure(2046,"Datenblattansicht ist nicht verfügbar.");const auto generation=property("la_project_generation");const auto identity=db_.databaseName();
    const auto alive=[self,page,view,generation,identity] {return self && page && view && self->db_.isOpen() && self->db_.databaseName()==identity && self->property("la_project_generation")==generation && self->tabs_->indexOf(page)>=0 && self->activeDataPage_==page && self->tabs_->currentWidget()==page && !linaccess::vbaExecutionStopRequested();};
    try {
        auto filter=clear ? QString{} : criteria.trimmed();
        const bool hasName=!named.trimmed().isEmpty();
        struct NamedTargetProof {
            QString table,source,schema,base;
            QStringList fields;
            qint64 schemaVersion{};
            bool query{},editable{};
            bool operator==(const NamedTargetProof&) const = default;
        };
        const QPointer<QAbstractItemModel> originalModel=hasName ? view->model() : nullptr;
        std::optional<NamedTargetProof> namedTarget;
        QString original,namedCriteria;
        const auto fieldsMatch=[](QAbstractItemModel* model,const QStringList& fields) {
            if(!model || model->columnCount()!=fields.size())return false;
            if(auto* table=qobject_cast<linaccess::AccessTableModel*>(model)) {
                const auto record=table->record();
                for(int i=0;i<fields.size();++i)if(record.fieldName(i)!=fields[i])return false;
                return true;
            }
            if(!dynamic_cast<linaccess::AccessQueryModel*>(model))return false;
            for(int i=0;i<fields.size();++i)
                if(model->headerData(i,Qt::Horizontal,Qt::DisplayRole).toString()!=fields[i])return false;
            return true;
        };
        const auto resolveNamedTarget=[&]() -> NamedTargetProof {
            if(!alive() || !originalModel || view->model()!=originalModel ||
                page->property("la_project_object_connection").toString()!=db_.connectionName() ||
                page->property("la_project_object_database").toString()!=identity ||
                page->property("la_project_object_generation")!=generation)
                throw linaccess::VbaRuntimeError(3420,"Named filter document changed");
            NamedTargetProof proof;
            const auto kind=page->property("la_project_object_kind").toString();
            const auto name=page->property("la_project_object_name").toString();
            auto* table=qobject_cast<linaccess::AccessTableModel*>(originalModel.data());
            if(kind=="table") {
                if(!table || !dynamic_cast<linaccess::AccessTableView*>(view.data()) || name!=table->tableName())
                    throw linaccess::VbaRuntimeError(3251,"Named filter requires an actual physical table");
                proof.table=name;proof.editable=true;
            } else if(kind=="query") {
                proof.query=true;proof.editable=page->property("la_editable_query").toBool();
                proof.source=page->property(proof.editable?"la_editable_query_source":"la_datasheet_query_source").toString();
                if(proof.source.isEmpty() || name.isEmpty() ||
                   (!proof.editable && !page->property("la_datasheet_query_parameters").toMap().isEmpty()))
                    throw linaccess::VbaRuntimeError(3251,"Named query filter requires an unparameterized complete source");
                try {
                    if(linaccess::accessQuerySource(db_,name)!=proof.source)
                        throw linaccess::VbaRuntimeError(3420,"Saved query changed while its datasheet is open");
                } catch(const linaccess::VbaRuntimeError&) {
                    throw linaccess::VbaRuntimeError(3420,"Saved query could not be reconfirmed");
                }
                QVector<linaccess::AccessQueryColumn> projection;
                proof.table=linaccess::editableAccessQueryTable(db_,proof.source,&proof.base,nullptr,&projection);
                const auto record=db_.record(proof.table);
                if(projection.size()!=record.count())
                    throw linaccess::VbaRuntimeError(3251,"Named query filter requires the full physical projection");
                for(int i=0;i<projection.size();++i)
                    if(projection[i].column!=i || !projection[i].alias.isEmpty())
                        throw linaccess::VbaRuntimeError(3251,"Named query filter requires unaliased physical fields");
                if(proof.editable) {
                    if(!table || !dynamic_cast<linaccess::AccessTableView*>(view.data()) ||
                       view->property("la_projected_query").toBool() || proof.table!=table->tableName() ||
                       proof.base!=page->property("la_datasheet_base_filter").toString() ||
                       editableSourceSchema(db_,proof.table)!=page->property("la_editable_query_schema").toString())
                        throw linaccess::VbaRuntimeError(3420,"Editable query source or projection changed");
                } else if(table || !dynamic_cast<linaccess::AccessQueryModel*>(originalModel.data()) ||
                          page->property("la_query_data_mode").toInt()!=2)
                    throw linaccess::VbaRuntimeError(3251,"Named query filter requires the actual query-result view");
            } else throw linaccess::VbaRuntimeError(3251,"Named filter requires a table or complete query datasheet");
            if(table && (table->database().connectionName()!=db_.connectionName() || table->database().databaseName()!=identity))
                throw linaccess::VbaRuntimeError(3420,"Named filter database changed");
            const auto record=db_.record(proof.table);
            for(int i=0;i<record.count();++i)proof.fields.append(record.fieldName(i));
            if(proof.fields.isEmpty() || !fieldsMatch(originalModel.data(),proof.fields))
                throw linaccess::VbaRuntimeError(3420,"Named filter model fields changed");
            proof.schema=editableSourceSchema(db_,proof.table);
            QSqlQuery generationQuery(db_);
            if(!generationQuery.exec("PRAGMA main.schema_version")||!generationQuery.next())
                throw linaccess::VbaRuntimeError(3146,"Named filter schema generation unavailable");
            proof.schemaVersion=generationQuery.value(0).toLongLong();
            return proof;
        };
        const auto verifyNamedTarget=[&] {
            if(!hasName)return;
            try {
                if(!namedTarget || resolveNamedTarget()!=*namedTarget ||
                   linaccess::accessQuerySource(db_,named)!=original ||
                   linaccess::checkedAccessNamedFilter(db_,original,namedTarget->table)!=namedCriteria)
                    throw linaccess::VbaRuntimeError(3420,"Named filter or query source changed");
            }catch(const linaccess::VbaRuntimeError&){
                throw linaccess::VbaRuntimeError(3420,"Named filter or query source could not be reconfirmed");
            }
        };
        if(hasName) {
            if(clear)return tableCommandFailure(3251,"Gespeicherter Filter kann nicht als Löschbefehl verwendet werden.");
            namedTarget=resolveNamedTarget();
            original=linaccess::accessQuerySource(db_,named);
            namedCriteria=linaccess::checkedAccessNamedFilter(db_,original,namedTarget->table);
            filter=filter.isEmpty() ? namedCriteria : "("+namedCriteria+") AND ("+filter+")";
        }
        if(!clear && filter.isEmpty()) return tableCommandFailure(5,"Filterbedingung fehlt.");
        const int column=qMax(0,view->currentIndex().column());
        if(auto* table=dynamic_cast<linaccess::AccessTableView*>(view.data())) {
            const QPointer<linaccess::AccessTableModel> model=qobject_cast<linaccess::AccessTableModel*>(table->model());if(!model) return tableCommandFailure(3251,"Tabellenmodell ist nicht verfügbar.");
            QString compiled;
            if(page->property("la_project_object_kind").toString()=="table") {
                QStringList fields;QMap<QString,QString> types;const auto record=model->record();
                for(int i=0;i<record.count();++i){const auto name=record.fieldName(i);fields.append(name);types.insert(name.toCaseFolded(),model->fieldSqlType(i));}
                compiled=linaccess::accessPhysicalTableWhereClause(db_,model->tableName(),fields,types,filter);
            } else {
                std::optional<NativeQueryCriteriaProof> physical;
                if(page->property("la_editable_query").toBool()) {
                    try{physical=nativeEditableQueryCriteriaProof(db_,page,table,model);}catch(const linaccess::VbaRuntimeError&){}
                }
                if(physical) {
                    QMap<QString,QString> types;for(int i=0;i<physical->fields.size();++i)types.insert(physical->fields[i].toCaseFolded(),physical->types[i]);
                    compiled=linaccess::accessPhysicalTableWhereClause(db_,physical->table,physical->fields,types,filter);
                } else compiled=linaccess::accessWhereClause(filter);
            }
            if(!table->finishEditing() || !alive() || !model) return tableCommandFailure(2501,"Filterwechsel wurde abgebrochen.");
            const auto sourceError=validateEditableQuerySource(page,model);if(!sourceError.isEmpty()) return sourceError;if(model->isDirty()) return tableCommandFailure(2501,"Datenblattänderungen vor dem Filterwechsel speichern oder verwerfen.");
            verifyNamedTarget();
            const auto base=page->property("la_datasheet_base_filter").toString();const auto desired=base.isEmpty() ? compiled : compiled.isEmpty() ? base : "("+base+") AND ("+compiled+")";const auto previous=model->filter();const int previousRow=view->currentIndex().row();
            const auto priorCriteria=page->property("la_datasheet_filter").toString();
            const auto previousSort=model->nativeSortOrdering();const bool editable=page->property("la_editable_query").toBool();
            const auto previousOverlay=editable?nativeSortFromVariant(page->property("la_query_sort").toList()):QVector<QPair<int,Qt::SortOrder>>{};
            std::optional<NativeQueryCriteriaProof> sortProof;QVector<QPair<int,Qt::SortOrder>> nextOverlay,desiredSort;
            if(editable&&(requestedSort||!previousOverlay.isEmpty())) {
                if(!nativeEditableQueryOrderingReady(page))return tableCommandFailure(3420,"Bearbeitbare Abfrage-Sortierung wurde geändert.");
                sortProof=nativeEditableQueryCriteriaProof(db_,page,table,model);
                nextOverlay=requestedSort?*requestedSort:previousOverlay;
                (void)nativeQueryOrderText(*sortProof,nextOverlay);
                desiredSort=nextOverlay.isEmpty()?sortProof->baseSort:nextOverlay;
            }else if(requestedSort) {
                if(page->property("la_project_object_kind").toString()!="table")return tableCommandFailure(3251,"Sortierungswechsel erfordert eine bewiesene physische Quelle.");
                desiredSort=*requestedSort;
            }
            const bool changingSort=(requestedSort||sortProof)&&desiredSort!=previousSort;
            if(changingSort&&!(sortProof?model->prepareQueryFilterSort(nextOverlay,sortProof->baseSort):model->prepareFilterSort(desiredSort)))
                return tableModelFailure(model,3251);
            if(previous!=desired || !model->query().isActive() || changingSort) {
                ++queryExecutionDepth_;const auto finished=qScopeGuard([self] {if(self) --self->queryExecutionDepth_;});
                const auto selectFilter=[&](const QString& sql) {
                    const bool automatic=model->query().isActive();
                    if(changingSort&&sql==model->filter()) (void)model->select();
                    else {
                        if(model->hasJoinedWriteSource())(void)model->setJoinedOverlay(sql==desired?filter:priorCriteria);
                        else model->setFilter(sql);
                        if(!alive()||!model)return false;
                        if(!automatic&&(!model->hasJoinedWriteSource()||!model->lastError().isValid()))(void)model->select();
                    }
                    return alive()&&model;
                };
                if(!selectFilter(desired)) return tableCommandFailure(2501,"Datenblatt wurde beim Filtern geschlossen.");
                if(model->lastError().isValid()) {
                    const auto message=model->lastError().text().toCaseFolded();auto failure=tableModelFailure(model,message.contains("syntax error")||message.contains("incomplete input")?3075:3146);
                    if(changingSort&&!(sortProof?model->prepareQueryFilterSort(previousOverlay,sortProof->baseSort):model->prepareFilterSort(previousSort)))return tableModelFailure(model,3146);
                    if(!selectFilter(previous))return tableCommandFailure(2501,"Datenblatt wurde beim Wiederherstellen geschlossen.");
                    if(model->lastError().isValid())failure["description"]=failure.value("description").toString()+" Der vorherige Filter konnte nicht wiederhergestellt werden.";
                    else if(previousRow>=0&&previousRow<model->rowCount()&&column<model->columnCount())view->setCurrentIndex(model->index(previousRow,column));
                    return failure;
                }
            }
            if(changingSort) {
                const QSignalBlocker indicator(table->horizontalHeader());
                table->horizontalHeader()->setSortIndicator(desiredSort.isEmpty()?-1:desiredSort.front().first,desiredSort.isEmpty()?Qt::AscendingOrder:desiredSort.front().second);
            }
            if(sortProof&&page) {
                if(!alive()||nativeEditableQueryCriteriaProof(db_,page,table,model)!=*sortProof||model->nativeSortOrdering()!=desiredSort)
                    return tableCommandFailure(3420,"Bearbeitbare Abfrage-Sortierquelle hat sich geändert.");
                page->setProperty("la_query_sort",nativeSortVariant(nextOverlay));
                page->setProperty("la_query_sort_proof",nextOverlay.isEmpty()?QVariant{}:QVariant(nativeQuerySortProofState(*sortProof)));
            }
        } else {
            const auto previousOrdering=page->property("la_query_sort").toList();
            const auto ordering=requestedSort?*requestedSort:nativeSortFromVariant(previousOrdering);
            const bool ordered=requestedSort.has_value()||!ordering.isEmpty();
            std::optional<NativeQueryCriteriaProof> proof;QString orderText;
            auto* previousQueryModel=dynamic_cast<linaccess::AccessQueryModel*>(view->model());
            if(ordered) {
                if(!previousQueryModel)return tableCommandFailure(3251,"Abfrage-Sortierungsquelle ist nicht verfügbar.");
                proof=nativeReadOnlyCriteriaProof(db_,page,previousQueryModel);
                if(!previousOrdering.isEmpty()&&page->property("la_query_sort_proof").toMap()!=nativeQuerySortProofState(*proof))
                    throw linaccess::VbaRuntimeError(3420,"Query sort source changed");
                orderText=nativeQueryOrderText(*proof,ordering);
            }
            // The read-only query controller compiles against the actual
            // typed output projection. An untyped SELECT * preflight
            // incorrectly rejects exact Decimal criteria.
            linaccess::validateAccessFilterText(filter);
            const auto source=page->property("la_datasheet_query_source").toString();if(source.isEmpty() || !dynamic_cast<linaccess::AccessQueryModel*>(view->model())) return tableCommandFailure(3251,"Abfragequelle ist nicht verfügbar.");
            verifyNamedTarget();
            auto replacement=std::make_unique<linaccess::AccessQueryModel>();++queryExecutionDepth_;const auto finished=qScopeGuard([self] {if(self) --self->queryExecutionDepth_;});replacement->executeFilteredSorted(db_,source,page->property("la_datasheet_query_parameters").toMap(),filter,orderText);if(!alive()) return tableCommandFailure(2501,"Abfrage wurde beim Filtern geschlossen.");
            if(proof&&(view->model()!=previousQueryModel||nativeReadOnlyCriteriaProof(db_,page,previousQueryModel)!=*proof||!fieldsMatch(replacement.get(),proof->fields)))
                return tableCommandFailure(3420,"Abfrageergebnis oder Sortierfelder haben sich geändert.");
            verifyNamedTarget();
            if(hasName && !fieldsMatch(replacement.get(),namedTarget->fields))return tableCommandFailure(3420,"Abfrageergebnis besitzt nicht mehr die bestätigten Felder.");
            const QPointer<QAbstractItemModel> previous=view->model();auto* model=replacement.release();model->setParent(page);view->setModel(model);if(previous) previous->deleteLater();if(!alive()) return tableCommandFailure(2501,"Abfrage wurde beim Ergebnisaustausch geschlossen.");
            if(ordered) {
                page->setProperty("la_query_sort",nativeSortVariant(ordering));
                page->setProperty("la_query_sort_proof",ordering.isEmpty()?QVariant{}:QVariant(nativeQuerySortProofState(*proof)));
            }
        }
        if(!alive()) return tableCommandFailure(2501,"Datenblatt wurde beim Filtern geschlossen.");
        page->setProperty("la_datasheet_filter",filter);
        if(!filter.isEmpty()) {
            page->setProperty("la_datasheet_last_filter",filter);
            if(!requestedSort){page->setProperty("la_datasheet_last_sort",QVariant{});}
        }
        if(view->model()->rowCount() && view->model()->columnCount()) view->setCurrentIndex(view->model()->index(0,qMin(column,view->model()->columnCount()-1)));if(!alive()) return tableCommandFailure(2501,"Datenblatt wurde während der Auswahl geschlossen.");return {{"handled",true},{"error",0}};
    }catch(const linaccess::VbaRuntimeError& error) {return tableCommandFailure(error.number,QString::fromUtf8(error.what()));}catch(const linaccess::VbaExecutionStopped&) {return tableCommandFailure(2501,"Filtern wurde beendet.");}catch(const std::exception& error) {return tableCommandFailure(3146,QString::fromUtf8(error.what()));}
}

QVariantMap MainWindow::repaintDatabaseObject(int type,const QString& name) {
    if(!db_.isOpen()) return tableCommandFailure(3420,"Projekt ist geschlossen.");if(queryExecutionDepth_>0) return tableCommandFailure(2046,"Neuzeichnen während einer laufenden Abfrage ist nicht verfügbar.");
    const QStringList kinds{"table","query","form","report","macro","module"};QPointer<QWidget> target;
    const auto belongs=[&](QWidget* widget) {return widget && widget->property("la_project_object_connection").toString()==db_.connectionName() && widget->property("la_project_object_database").toString()==db_.databaseName() && widget->property("la_project_object_generation")==property("la_project_generation");};
    if(type==-1) {auto* modal=QApplication::activeModalWidget();auto* active=QApplication::activeWindow();if(belongs(modal) && kinds.contains(modal->property("la_project_object_kind").toString())) target=modal;else if(belongs(active) && active->property("la_project_object_kind").toString()=="module") target=active;else if(!activePreviewDocument() && AccessFormPreview::databaseWindowActive(this) && activeDataPage_ && tabs_->currentWidget()==activeDataPage_) target=activeDataPage_;else return {};}
    else if(type==0 || type==1) {target=name.isEmpty() ? activeDataPage_.data() : type==0 ? findOpenTable(name) : findOpenQuery(name);if(!target || tabs_->indexOf(target)<0 || target->property("la_project_object_kind").toString()!=kinds[type]) return tableCommandFailure(3251,"Angefordertes Datenblatt ist nicht geöffnet.");}
    else if(type==4 || type==5) {for(auto* widget:QApplication::allWidgets()) if(belongs(widget) && widget->isVisible() && widget->property("la_project_object_kind").toString()==kinds[type] && (name.isEmpty() ? widget==QApplication::activeModalWidget() || (type==5 && widget==QApplication::activeWindow()) : widget->property("la_project_object_name").toString().compare(name,Qt::CaseInsensitive)==0)) {if(target) return tableCommandFailure(5,"Entwurfsziel ist mehrdeutig.");target=widget;}if(!target) return tableCommandFailure(3251,"Angeforderter Entwurf ist nicht geöffnet.");}
    else return tableCommandFailure(3251,"Neuzeichnen dieses Objekttyps ist nicht implementiert.");
    target->repaint();if(!target) return tableCommandFailure(2501,"Dokument wurde beim Neuzeichnen geschlossen.");
    QVector<QPointer<QAbstractScrollArea>> areas;for(auto* area:target->findChildren<QAbstractScrollArea*>()) areas.push_back(area);for(const auto& area:areas) if(area && area->viewport()) area->viewport()->repaint();
    return {{"handled",true},{"error",0}};
}

QVariantMap MainWindow::requeryTableDocument() {
    const QPointer<QWidget> page=activeDataPage_;
    if(!db_.isOpen() || activePreviewDocument() || !AccessFormPreview::databaseWindowActive(this) || !page || tabs_->indexOf(page)<0 || tabs_->currentWidget()!=page) return {};
    if(QApplication::activeModalWidget()) return tableCommandFailure(2046,"Neuabfrage ist durch ein modales Fenster blockiert.");
    if(page->property("la_project_object_kind").toString()=="query")
        return loadQueryDocument(page->property("la_project_object_name").toString(),0,page->property("la_editable_query").toBool() ? 1 : 2,page);
    return requeryTableDataPage(page);
}

QVariantMap MainWindow::requeryTableDataPage(QWidget* rawPage) {
    const QPointer<QWidget> page=rawPage;
    QPointer<linaccess::AccessTableView> table;
    for(auto* candidate:page->findChildren<QTableView*>()) if(auto* view=dynamic_cast<linaccess::AccessTableView*>(candidate)) { table=view; break; }
    QPointer<linaccess::AccessTableModel> model=table ? qobject_cast<linaccess::AccessTableModel*>(table->model()) : nullptr;
    if(!table || !model) return {};
    const QPointer<MainWindow> self=this;
    if(!table->finishEditing()) return tableModelFailure(model,2501);
    if(!self || !table || !model) return tableCommandFailure(2501,"Tabellendokument wurde während der Validierung geschlossen.");
    const auto sourceError=validateEditableQuerySource(page,model);
    if(!sourceError.isEmpty()) return sourceError;
    const int column=qMax(0,table->currentIndex().column());
    if(model->isDirty()) {
        if(!model->canSubmitCurrentRecordAlone(table->currentIndex().row()))
            return tableCommandFailure(3251,"Neuabfrage mit weiteren Tabellenentwürfen ist noch nicht implementiert.");
        const auto saved=saveDataPage(page,false);
        if(saved.value("error").toInt()) return saved;
    }
    if(!self || !table || !model) return tableCommandFailure(2501,"Tabellendokument wurde während des Speicherns geschlossen.");
    if(!model->select()) return tableModelFailure(model,3146);
    if(table && model && model->rowCount() && model->columnCount())
        table->setCurrentIndex(model->index(0,qMin(column,model->columnCount()-1)));
    return {{"handled",true},{"error",0}};
}

QVariantMap MainWindow::tableKeyboardContext() {
    const QPointer<QWidget> page=activeDataPage_;
    if(!db_.isOpen() || activePreviewDocument() || !AccessFormPreview::databaseWindowActive(this) || !page || tabs_->indexOf(page)<0 || tabs_->currentWidget()!=page) return {};
    bool native=false;
    for(auto* candidate:page->findChildren<QTableView*>()) if(auto* view=dynamic_cast<linaccess::AccessTableView*>(candidate);view && qobject_cast<linaccess::AccessTableModel*>(view->model())) { native=true; break; }
    if(!native && page->property("la_project_object_kind").toString()=="query") {
        auto* view=page->findChild<QTableView*>("native-query-view");
        native=view && dynamic_cast<linaccess::AccessQueryModel*>(view->model());
    }
    if(!native) return {};
    QVariantMap result{{"handled",true},{"connection",db_.connectionName()},{"database",db_.databaseName()}};
    auto* focus=QApplication::focusWidget();
    auto* parent=focus;
    while(parent && parent!=page) parent=parent->parentWidget();
    if(!focus || !parent) return result; // QWidget::isAncestorOf stops at a dialog window.

    if(auto* modal=QApplication::activeModalWidget(); modal && modal!=focus->window()) return result;
    result.insert("target",QVariant::fromValue(static_cast<QObject*>(focus)));
    return result;
}

QVariantMap MainWindow::findTableRecord(const QVariantMap& request) {
    QPointer<QWidget> page=activeDataPage_;
    if(!db_.isOpen() || activePreviewDocument() || !AccessFormPreview::databaseWindowActive(this) || !page || tabs_->indexOf(page)<0 || tabs_->currentWidget()!=page) return {};
    if(QApplication::activeModalWidget()) return tableCommandFailure(2046,"FindRecord ist durch ein modales Fenster blockiert.");
    try {
        if(request.value("repeat").toBool()){
            if(page->property("la_project_object_kind").toString()=="query" && !page->property("la_editable_query").toBool()){
                auto* view=dynamic_cast<linaccess::NativeQueryView*>(page->findChild<QTableView*>("native-query-view"));if(!view || !view->hasFindText())return tableCommandFailure(2046,"Keine vorherige Abfragesuche vorhanden.");view->repeatFind();return {{"handled",true},{"error",0}};
            }
            for(auto* candidate:page->findChildren<QTableView*>())if(auto* table=dynamic_cast<linaccess::AccessTableView*>(candidate)){if(!table->hasFindText())return tableCommandFailure(2046,"Keine vorherige Tabellensuche vorhanden.");if(!table->repeatFind())return tableModelFailure(qobject_cast<linaccess::AccessTableModel*>(table->model()),2046);return {{"handled",true},{"error",0}};}
            return tableCommandFailure(2046,"Keine aktive Datenblattansicht für FindNext.");
        }
        const auto sought=linaccess::nativeFindValueFromPayload(request);
        const int mode=request.value("match").toInt(),direction=request.value("direction").toInt();
        const bool sensitive=request.value("sensitive").toBool(),first=request.value("first").toBool(),formatted=request.value("formatted").toBool(),all=request.value("allfields").toBool();
        if(mode<0 || mode>2 || direction<0 || direction>2) return tableCommandFailure(5,"Ungültiger FindRecord-Vergleich oder Suchrichtung.");
        const bool textValue=sought.kind==linaccess::VbaValue::Kind::Text;
        if(formatted && !textValue) return tableCommandFailure(3251,"Formatierte Suche benötigt wörtlichen Text.");
        const auto text=linaccess::nativeFindValueText(sought);
        if(textValue && text.isEmpty()) return tableCommandFailure(3251,"Leere FindRecord-Suche ist noch nicht implementiert.");
        const bool wildcards=textValue && linaccess::nativeFindHasWildcards(text);
        if(wildcards) (void)linaccess::nativeFindTextMatches({},text,mode,sensitive,true);
        if(!textValue && mode!=1) return tableCommandFailure(3251,"Typisierte FindRecord-Suche unterstützt nur ganze Feldwerte.");
        if(page->property("la_project_object_kind").toString()=="query" && !page->property("la_editable_query").toBool()) {
            auto* view=dynamic_cast<linaccess::NativeQueryView*>(page->findChild<QTableView*>("native-query-view"));
            if(!view || !view->currentIndex().isValid()) return tableCommandFailure(2046,"Kein aktuelles Abfragefeld für FindRecord.");
            const int column=view->currentIndex().column();
            auto* result=dynamic_cast<linaccess::AccessQueryModel*>(view->model());
            if(!result || (!all && (view->isColumnHidden(column) || (!formatted && !linaccess::nativeFindSupports(sought,result->fieldSqlType(column))))))
                return tableCommandFailure(3251,"FindRecord-Suchwert und Abfragefeldtyp passen nicht zum unterstützten Teilumfang.");
            linaccess::NativeTableFindArguments arguments{text,all ? -1 : column,mode,sensitive,first ? 1 : 2,direction};arguments.formatted=formatted;arguments.wildcards=wildcards;
            if(!textValue) arguments.value=sought;
            view->findText(std::move(arguments));
            return {{"handled",true},{"error",0}};
        }
        QPointer<linaccess::AccessTableView> table;
        for(auto* candidate:page->findChildren<QTableView*>()) if(auto* view=dynamic_cast<linaccess::AccessTableView*>(candidate)) { table=view; break; }
        QPointer<linaccess::AccessTableModel> model=table ? qobject_cast<linaccess::AccessTableModel*>(table->model()) : nullptr;
        if(!table || !model || !table->currentIndex().isValid()) return tableCommandFailure(2046,"Kein aktuelles Tabellenfeld für FindRecord.");
        const int column=table->currentIndex().column();
        if(!all && (table->isColumnHidden(column) || (!formatted && !linaccess::nativeFindSupports(sought,model->fieldSqlType(column)))))
            return tableCommandFailure(3251,"FindRecord-Suchwert und aktueller Feldtyp passen nicht zum unterstützten Teilumfang.");
        linaccess::NativeTableFindArguments arguments{text,all ? -1 : column,mode,sensitive,first ? 1 : 2,direction};arguments.formatted=formatted;arguments.wildcards=wildcards;
        if(!textValue) arguments.value=sought;
        if(table->findText(std::move(arguments))<0) return tableModelFailure(model,2501);
        return {{"handled",true},{"error",0}};
    } catch(const linaccess::VbaRuntimeError& error) { return tableCommandFailure(error.number,QString::fromUtf8(error.what())); }
}

QVariantMap MainWindow::navigateQueryDocument(const QString& name,int action,int offset,const QString& projectConnection) {
    if(projectConnection!=db_.connectionName()) return tableCommandFailure(3420,"Abfragenavigation gehört zu einem anderen Projekt.");
    if(!db_.isOpen() || QApplication::activeModalWidget()) return tableCommandFailure(2046,"Abfragenavigation ist in diesem Kontext nicht verfügbar.");
    const bool active=!activePreviewDocument() && AccessFormPreview::databaseWindowActive(this) && activeDataPage_
        && tabs_->currentWidget()==activeDataPage_;
    const QPointer<QWidget> page=name.isEmpty() ? (active ? activeDataPage_.data() : nullptr) : findOpenQuery(name);
    if(!page || tabs_->indexOf(page)<0 || page->property("la_project_object_kind").toString()!="query")
        return tableCommandFailure(3251,"Die angeforderte offene Abfrage ist nicht verfügbar.");
    const QPointer<MainWindow> self=this;
    if((!active || activeDataPage_!=page) && !activateDataPage(page))
        return tableCommandFailure(2501,"Abfrageaktivierung wurde abgebrochen.");
    if(!self || !page || activeDataPage_!=page || tabs_->currentWidget()!=page
        || activePreviewDocument() || !AccessFormPreview::databaseWindowActive(this))
        return tableCommandFailure(2501,"Abfragedokument ist nach der Aktivierung nicht verfügbar.");
    return navigateTableDocument({},action,offset,false,projectConnection);
}

QVariantMap MainWindow::focusDataDocumentField(const QString& name,const QString& projectConnection) {
    const bool active=!activePreviewDocument()&&AccessFormPreview::databaseWindowActive(this)&&activeDataPage_&&
        tabs_->indexOf(activeDataPage_)>=0&&tabs_->currentWidget()==activeDataPage_;
    if(!active)return {};
    if(projectConnection!=db_.connectionName())return tableCommandFailure(3420,"Datenblattfokus gehört zu einem anderen Projekt.");
    if(!db_.isOpen()||QApplication::activeModalWidget())return tableCommandFailure(2046,"Datenblattfokus ist in diesem Kontext nicht verfügbar.");
    if(name.isEmpty()||name.contains(QChar(0)))return tableCommandFailure(2465,"Datenblattfeld ist nicht verfügbar.");
    const QPointer<MainWindow> self=this;const QPointer<QWidget> page=activeDataPage_;const auto generation=property("la_project_generation");
    const auto kind=page->property("la_project_object_kind").toString();
    if(kind!="table"&&kind!="query")return tableCommandFailure(2046,"Kein natives Datenblatt verfügbar.");
    const auto samePage=[&]{return self&&page&&db_.isOpen()&&property("la_project_generation")==generation&&activeDataPage_==page&&
        tabs_->currentWidget()==page&&!activePreviewDocument()&&AccessFormPreview::databaseWindowActive(this)&&!QApplication::activeModalWidget();};
    QPointer<linaccess::AccessTableView> table;QPointer<QTableView> view;
    if(kind=="query"&&!page->property("la_editable_query").toBool())view=page->findChild<QTableView*>("native-query-view");
    else for(auto* candidate:page->findChildren<QTableView*>())if(auto* actual=dynamic_cast<linaccess::AccessTableView*>(candidate)){table=actual;view=actual;break;}
    QPointer<QAbstractItemModel> model=view?view->model():nullptr;
    QPointer<linaccess::AccessTableModel> typed=table?qobject_cast<linaccess::AccessTableModel*>(model.data()):nullptr;
    if(!view||!model||(table&&!typed)||(!table&&!dynamic_cast<linaccess::AccessQueryModel*>(model.data())))return tableCommandFailure(2046,"Kein natives Datenblattmodell verfügbar.");
    const auto findField=[&] {
        int found=-1;for(int col=0;col<model->columnCount();++col)if(model->headerData(col,Qt::Horizontal,Qt::UserRole).toString().compare(name,Qt::CaseInsensitive)==0){if(found>=0)return -2;found=col;}
        return found;
    };
    const int col=findField();if(col==-2)return tableCommandFailure(5,"Datenblattfeld ist mehrdeutig.");
    if(col<0)return tableCommandFailure(2465,"Datenblattfeld ist nicht verfügbar.");
    if(view->isColumnHidden(col))return tableCommandFailure(2110,"Ausgeblendetes Datenblattfeld kann keinen Fokus erhalten.");
    const QPersistentModelIndex current(view->currentIndex());
    if(!current.isValid()||(typed&&typed->isPendingRecordDeleted(current.row())))return tableCommandFailure(2105,"Kein aktueller Datensatz.");
    if(table&&!table->finishEditing())return tableModelFailure(typed,2501);
    if(!samePage()||!view||!model||view->model()!=model||!current.isValid()||view->currentIndex().row()!=current.row())return tableCommandFailure(2501,"Datenblattdatensatz hat sich während der Validierung geändert.");
    const int selected=findField();if(selected<0||view->isColumnHidden(selected)||(typed&&typed->isPendingRecordDeleted(current.row())))return tableCommandFailure(2110,"Datenblattfeld ist nach der Validierung nicht verfügbar.");
    const auto target=model->index(current.row(),selected);if(!target.isValid())return tableCommandFailure(2105,"Datenblattzelle ist nicht verfügbar.");
    view->setCurrentIndex(target);view->scrollTo(target);view->setFocus(Qt::OtherFocusReason);
    if(!samePage()||!view||view->currentIndex()!=target)return tableCommandFailure(2110,"Datenblattfeld konnte keinen Fokus erhalten.");
    return {{"handled",true},{"error",0}};
}

QVariantMap MainWindow::navigateTableDocument(const QString& name,int action,int offset,bool explicitTable,const QString& projectConnection) {
    const bool active= !activePreviewDocument() && AccessFormPreview::databaseWindowActive(this) && activeDataPage_
        && tabs_->indexOf(activeDataPage_)>=0 && tabs_->currentWidget()==activeDataPage_;
    if(!explicitTable && !active) return {};
    if(!projectConnection.isEmpty() && projectConnection!=db_.connectionName())
        return tableCommandFailure(3420,"Tabellennavigation gehört zu einem anderen Projekt.");
    if(action<0 || action>5) return tableCommandFailure(5,"Ungültige Datensatznavigation.");
    if((action==0 || action==1 || action==4) && offset<1) return tableCommandFailure(2105,"Ungültiger Datensatzabstand.");
    if(!db_.isOpen() || QApplication::activeModalWidget()) return tableCommandFailure(2046,"Tabellennavigation ist in diesem Kontext nicht verfügbar.");
    QPointer<MainWindow> self=this;
    QPointer<QWidget> page=name.isEmpty() ? (active ? activeDataPage_.data() : nullptr) : findOpenTable(name);
    if(!page) return tableCommandFailure(3251,"Die angeforderte offene Tabelle ist nicht verfügbar.");
    const auto kind=page->property("la_project_object_kind").toString();
    if(explicitTable && kind!="table") return tableCommandFailure(3251,"Das aktive Dokument ist keine Tabelle.");
    if(kind!="table" && kind!="query") return tableCommandFailure(2046,"Kein natives Datenblatt verfügbar.");
    const auto generation=property("la_project_generation");
    const auto targetActive=[&] {
        return self && page && db_.isOpen() && property("la_project_generation")==generation && activeDataPage_==page
            && tabs_->currentWidget()==page && !activePreviewDocument() && AccessFormPreview::databaseWindowActive(this)
            && !QApplication::activeModalWidget();
    };
    if((!active || page!=activeDataPage_) && !activateDataPage(page)) return tableCommandFailure(2501,"Tabellenaktivierung wurde abgebrochen.");
    if(!targetActive()) return tableCommandFailure(2501,"Datenblatt ist nach der Aktivierung nicht verfügbar.");
    if(kind=="query" && !page->property("la_editable_query").toBool()) {
        const QPointer<QTableView> view=page->findChild<QTableView*>("native-query-view");
        auto* result=view ? dynamic_cast<linaccess::AccessQueryModel*>(view->model()) : nullptr;
        if(!result) return tableCommandFailure(2046,"Kein natives Abfrageergebnis verfügbar.");
        if(action==5) return tableCommandFailure(2448,"Schreibgeschützte Abfrage erlaubt keinen neuen Datensatz.");
        const auto current=view->currentIndex();
        if((action==0 || action==1) && !current.isValid()) return tableCommandFailure(2105,"Kein aktueller Datensatz.");
        const qint64 target=action==2 ? 0 : action==3 ? static_cast<qint64>(result->rowCount())-1
            : action==4 ? static_cast<qint64>(offset)-1
            : static_cast<qint64>(current.row())+(action==0 ? -static_cast<qint64>(offset) : offset);
        if(target<0 || target>=result->rowCount()) return tableCommandFailure(2105,"Der angeforderte Datensatz ist nicht verfügbar.");
        const auto destination=result->index(static_cast<int>(target),current.isValid() ? current.column() : 0);
        if(!destination.isValid()) return tableCommandFailure(2105,"Der angeforderte Datensatz ist nicht verfügbar.");
        view->setCurrentIndex(destination); view->scrollTo(destination); view->setFocus();
        return {{"handled",true},{"error",0}};
    }
    QPointer<linaccess::AccessTableView> table;
    for(auto* candidate:page->findChildren<QTableView*>()) if(auto* view=dynamic_cast<linaccess::AccessTableView*>(candidate)) { table=view; break; }
    QPointer<linaccess::AccessTableModel> model=table ? qobject_cast<linaccess::AccessTableModel*>(table->model()) : nullptr;
    if(!table || !model) return tableCommandFailure(2046,"Kein natives Tabellendokument.");
    if(action==5) return dispatchTableCommand(28);
    if(!table->finishEditing()) return tableModelFailure(model,2501);
    if(!targetActive() || !table || !model) return tableCommandFailure(2501,"Datenblatt ist nach der Validierung nicht verfügbar.");
    // A clean current record can move without writing unrelated drafts. Save
    // only the current existing record, or a sole populated inserted record.
    if(model->isDirty() && model->hasPendingRecord(table->currentIndex().row())) {
        const auto saved=saveDataPage(page,false,true);
        if(saved.value("error").toInt()) return saved;
        if(!targetActive() || !table || !model) return tableCommandFailure(2501,"Datenblatt ist nach dem Speichern nicht verfügbar.");
    }
    const auto current=table->currentIndex();
    qint64 target=action==2 ? 0 : action==4 ? static_cast<qint64>(offset)-1
        : action==0 ? static_cast<qint64>(current.row())-offset : static_cast<qint64>(current.row())+offset;
    if((action==0 || action==1) && !current.isValid()) return tableCommandFailure(2105,"Kein aktueller Datensatz.");
    if(target<0 && action!=3) return tableCommandFailure(2105,"Der angeforderte Datensatz ist nicht verfügbar.");
    constexpr int rowLimit=1000000;
    if(target>=rowLimit && action!=3) return tableCommandFailure(3251,"Datensatzziel überschreitet die native Navigationsgrenze.");
    while(model->canFetchMore() && (action==3 || target>=model->rowCount())) {
        if(model->rowCount()>=rowLimit) return tableCommandFailure(3251,"Datensatzmenge überschreitet die native Navigationsgrenze.");
        const int before=model->rowCount(); model->fetchMore();
        if(!targetActive() || !table || !model) return tableCommandFailure(2501,"Datenblatt ist nach dem Laden nicht verfügbar.");
        if(model->rowCount()>rowLimit) return tableCommandFailure(3251,"Datensatzmenge überschreitet die native Navigationsgrenze.");
        if(model->rowCount()==before) {
            if(model->lastError().isValid()) return tableModelFailure(model,3146);
            break;
        }
    }
    if(action==3) target=static_cast<qint64>(model->rowCount())-1;
    if(target<0 || target>=model->rowCount()) return tableCommandFailure(2105,"Der angeforderte Datensatz ist nicht verfügbar.");
    const auto destination=model->index(static_cast<int>(target),current.isValid() ? current.column() : 0);
    if(!destination.isValid()) return tableCommandFailure(2105,"Der angeforderte Datensatz ist nicht verfügbar.");
    table->setCurrentIndex(destination); table->scrollTo(destination); table->setFocus();
    return {{"handled",true},{"error",0}};
}

QVariantMap MainWindow::closeTableDocument(int type,const QString& name,int save) {
    const bool active= !activePreviewDocument() && AccessFormPreview::databaseWindowActive(this) && activeDataPage_
        && tabs_->indexOf(activeDataPage_)>=0 && tabs_->currentWidget()==activeDataPage_;
    if(type!=0 && !(type==-1 && active)) return {};
    if(save<0 || save>2) return tableCommandFailure(5,"Ungültige Speicheroption für das Schließen.");
    if(!db_.isOpen() || QApplication::activeModalWidget()) return tableCommandFailure(2046,"Tabelle kann in diesem Kontext nicht geschlossen werden.");
    QPointer<QWidget> page;
    if(name.isEmpty()) { if(active) page=activeDataPage_; }
    else page=findOpenTable(name);
    if(!page || page->property("la_project_object_kind").toString()!="table") return tableCommandFailure(3251,"Die angeforderte offene Tabelle ist nicht verfügbar.");
    return closeTableDataPage(page);
}

QVariantMap MainWindow::closeTableDataPage(QWidget* rawPage) {
    const QPointer<MainWindow> self=this;
    const QPointer<QWidget> page=rawPage;
    QPointer<linaccess::AccessTableView> table;
    for(auto* candidate:page->findChildren<QTableView*>()) if(auto* view=dynamic_cast<linaccess::AccessTableView*>(candidate)) { table=view; break; }
    QPointer<linaccess::AccessTableModel> model=table ? qobject_cast<linaccess::AccessTableModel*>(table->model()) : nullptr;
    if(!table || !model) return tableCommandFailure(2046,"Kein natives Tabellendokument.");
    if(!table->finishEditing()) return tableModelFailure(model,2501);
    if(!self || !page || !model || !table) return tableCommandFailure(2501,"Tabellendokument wurde während der Validierung geschlossen.");
    // Save options concern object design. Pending record data is validated and
    // committed independently, including acSaveNo, before disposing its view.
    if(model->isDirty()) {
        const auto result=saveDataPage(page,false);
        if(result.value("error").toInt()) return result;
    }
    if(!self || !page || !model || !table || tabs_->indexOf(page)<0) return tableCommandFailure(2501,"Tabellendokument ist nicht mehr verfügbar.");
    if(QApplication::activeModalWidget()) return tableCommandFailure(2046,"Schließen ist durch ein modales Fenster blockiert.");
    if(!canCloseDataPage(page)) return tableCommandFailure(2501,"Tabellenänderungen konnten nicht abgeschlossen werden.");
    tabs_->removeTab(tabs_->indexOf(page)); page->hide();
    for(auto* pending:page->findChildren<QSqlTableModel*>()) pending->clear();
    page->deleteLater();
    return {{"handled",true},{"error",0}};
}

QWidget* MainWindow::findOpenTable(const QString& name) const {
    for(int index=0;index<tabs_->count();++index) {
        auto* page=tabs_->widget(index);
        if(page->property("la_project_object_kind").toString()!="table") continue;
        for(auto* candidate:page->findChildren<QTableView*>()) if(auto* view=dynamic_cast<linaccess::AccessTableView*>(candidate)) {
            const auto* model=qobject_cast<linaccess::AccessTableModel*>(view->model());
            if(model && model->tableName().compare(name,Qt::CaseInsensitive)==0) return page;
        }
    }
    return nullptr;
}

int MainWindow::openTableDocument(const QString& name,int view,int mode) {
    if(!db_.isOpen() || QApplication::activeModalWidget()) return 2046;
    if(name.isEmpty() || name.contains(QChar(0))) return 5;
    if(view!=0 || (mode!=1 && mode!=2)) return 3251;
    QString canonical;
    for(const auto& candidate:tableNames()) if(candidate.compare(name,Qt::CaseInsensitive)==0) { canonical=candidate; break; }
    if(canonical.isEmpty()) return 7874;
    return showTable(canonical,mode==2,false);
}

int MainWindow::activateOpenModule(const QString& name) {
    if(!db_.isOpen()) return 3420;if(name.isEmpty()) return 450;
    if(AccessFormPreview::projectIsClosing(db_) || property("la_module_project_closing").toBool()) return 2501;
    QPointer<QDialog> selected;
    for(auto* editor:findChildren<QDialog*>("native-module-editor")) if(editor->isVisible()
        && editor->property("la_project_object_connection").toString()==db_.connectionName()
        && editor->property("la_project_object_database").toString()==db_.databaseName()
        && editor->property("la_project_object_generation")==property("la_project_generation")
        && editor->property("la_project_object_name").toString().compare(name,Qt::CaseInsensitive)==0) {
        if(selected) return 5;selected=editor;
    }
    if(!selected) return 3251;
    if(QApplication::activeModalWidget() && QApplication::activeModalWidget()!=selected) return 2046;
    selected->setWindowState(selected->windowState() & ~Qt::WindowMinimized);selected->show();selected->raise();selected->activateWindow();QApplication::setActiveWindow(selected);
    if(!selected) return 2501;if(auto* source=selected->findChild<QPlainTextEdit*>("native-module-source")) source->setFocus(Qt::OtherFocusReason);return 0;
}

int MainWindow::activateOpenQuery(const QString& name) {
    if(!db_.isOpen() || QApplication::activeModalWidget()) return 2046;
    if(name.isEmpty()) return 450;
    auto* page=findOpenQuery(name);
    if(!page) return 3251;
    return activateDataPage(page) ? 0 : 2501;
}

int MainWindow::activateOpenTable(const QString& name) {
    if(!db_.isOpen() || QApplication::activeModalWidget()) return 2046;
    if(name.isEmpty()) return 450;
    auto* page=findOpenTable(name);
    if(!page) return 3251; // Closed-table selection/error equivalence remains unsupported.
    return activateDataPage(page) ? 0 : 2501;
}

bool MainWindow::activateDataPage(QWidget* page) {
    const QPointer<QWidget> selected=page;
    if(!db_.isOpen() || !selected || tabs_->indexOf(selected)<0 || QApplication::activeModalWidget() || !finishActiveDataEditors()) return false;
    if(!AccessFormPreview::activateProjectDocument(db_,this,nullptr) || !selected || tabs_->indexOf(selected)<0) return false;
    tabs_->setCurrentWidget(selected); activeDataPage_=selected;
    if(isMinimized()) showNormal(); else show();
    raise(); activateWindow();
    for(auto* view:selected->findChildren<QTableView*>()) {
        view->setFocus(Qt::ShortcutFocusReason); return true;
    }
    selected->setFocus(Qt::ShortcutFocusReason); return true;
}

void MainWindow::cycleDocument(bool backwards) {
    if(!db_.isOpen() || QApplication::activeModalWidget()) return;
    QVector<QPointer<QWidget>> pages;
    for(int index=0;index<tabs_->count();++index) pages.append(tabs_->widget(index));
    const auto documents=AccessFormPreview::projectDocuments(db_);
    int current=0;
    if(auto* native=activePreviewDocument()) {
        const int index=documents.indexOf(native); if(index<0) return;
        current=1+pages.size()+index;
    } else if(activeDataPage_) {
        const int index=pages.indexOf(activeDataPage_); if(index>=0) current=1+index;
    }
    const int count=1+pages.size()+documents.size();
    const int target=(current+(backwards ? count-1 : 1))%count;
    if(target>0 && target<=pages.size()) { if(pages[target-1]) (void)activateDataPage(pages[target-1]); return; }
    if(!finishActiveDataEditors()) return;
    if(target==0) { (void)AccessFormPreview::activateProjectDocument(db_,this,nullptr); return; }
    const auto selected=documents[target-1-pages.size()];
    if(selected) (void)AccessFormPreview::activateProjectDocument(db_,this,selected);
}

void MainWindow::focusDatabaseWindow() {
    if(!db_.isOpen() || QApplication::activeModalWidget() || !finishActiveDataEditors()) return;
    AccessFormPreview::activateDatabaseWindow(db_,this);
    if(!AccessFormPreview::databaseWindowActive(this)) return; // A handler may activate another document.
    activeDataPage_.clear();
    if(isMinimized()) showNormal(); else show();
    raise(); activateWindow(); explorer_->show();
    if(auto* splitter=qobject_cast<QSplitter*>(explorer_->parentWidget())) {
        auto sizes=splitter->sizes();
        if(sizes.size()>1 && sizes[0]==0) { sizes[0]=qMax(200,splitter->width()/5); sizes[1]=qMax(1,splitter->width()-sizes[0]); splitter->setSizes(sizes); }
    }
    explorer_->setFocus(Qt::ShortcutFocusReason);
}

QVariantMap MainWindow::outputDatasheet(bool pdf,const QString& path) { return outputDatasheetInternal(pdf ? 1 : 0,path); }
QVariantMap MainWindow::previewDatasheet() { return outputDatasheetInternal(2,{}); }
QVariantMap MainWindow::setupDatasheetPage() { return outputDatasheetInternal(3,{}); }
QVariantMap MainWindow::outputDatasheetInternal(int mode,const QString& requestedPath) {
    const bool pdf=mode==1;
    if(datasheetOutputActive_ || queryExecutionDepth_ || QApplication::activeModalWidget() || !db_.isOpen()
        || activePreviewDocument() || !AccessFormPreview::databaseWindowActive(this)
        || !activeDataPage_ || tabs_->currentWidget()!=activeDataPage_)
        return tableCommandFailure(2046,"Kein aktives Datenblatt für die Ausgabe verfügbar.");
    const QPointer<MainWindow> self=this;
    const QPointer<QWidget> page=activeDataPage_;
    const QPointer<QTableView> view=page->findChild<QTableView*>();
    const auto generation=property("la_project_generation");
    const auto identity=db_.databaseName();
    const auto alive=[self,page,view,generation,identity] {
        return self && page && view && self->db_.isOpen() && self->db_.databaseName()==identity
            && self->property("la_project_generation")==generation && self->tabs_->indexOf(page)>=0
            && self->tabs_->currentWidget()==page && self->activeDataPage_==page
            && !activePreviewDocument() && AccessFormPreview::databaseWindowActive(self)
            && !linaccess::vbaExecutionStopRequested();
    };
    if(!view) return tableCommandFailure(2046,"Keine Datenblattansicht verfügbar.");
    datasheetOutputActive_=true; ++queryExecutionDepth_;
    const auto finished=qScopeGuard([self] { if(self) { self->datasheetOutputActive_=false; --self->queryExecutionDepth_; } });
    try {
        if(auto* table=dynamic_cast<linaccess::AccessTableView*>(view.data())) {
            if(!table->finishEditing()) return tableModelFailure(qobject_cast<linaccess::AccessTableModel*>(table->model()),2501);
            if(!alive()) return tableCommandFailure(2501,"Datenblatt wurde geschlossen.");
            const auto source=validateEditableQuerySource(page,qobject_cast<linaccess::AccessTableModel*>(table->model()));
            if(source.value("error").toInt()) return source;
        }
        QSet<int> selectedRows;
        if(mode==0 && view->selectionModel()) for(const auto& index:view->selectionModel()->selectedRows()) selectedRows.insert(index.row());
        const auto snapshot=linaccess::nativeDatasheetSnapshot(*view,page->property("la_project_object_name").toString());
        auto selected=snapshot; selected.rows.clear(); selected.sourceRows.clear();
        for(int i=0;i<snapshot.rows.size();++i) if(selectedRows.contains(snapshot.sourceRows[i])) {
            selected.rows.append(snapshot.rows[i]); selected.sourceRows.append(snapshot.sourceRows[i]);
        }
        const QPointer<QAbstractItemModel> capturedModel=view->model();
        if(!alive()) return tableCommandFailure(2501,"Datenblatt wurde während der Vorbereitung geschlossen.");
        const auto kind=page->property("la_project_object_kind").toString(),name=page->property("la_project_object_name").toString();
        const auto stored=linaccess::datasheet_page_store::read(db_,kind,name);
        QPageLayout layout; bool repair=false;
        if(page->property("la_datasheet_page_layout").isValid()) layout=page->property("la_datasheet_page_layout").value<QPageLayout>();
        else try { layout=linaccess::datasheet_page_store::decode(stored); }
        catch(const linaccess::VbaRuntimeError&) { if(mode!=3) throw; layout=linaccess::datasheet_page_store::defaults(); repair=true; }
        if(mode==3) {
            QPointer<NativeReportPageSetupDialog> dialog=new NativeReportPageSetupDialog(layout,this,!name.isEmpty() && (kind=="table" || kind=="query"));
            dialog->setObjectName("native-datasheet-page-setup");
            if(repair) dialog->setWindowTitle("Seite einrichten – Einstellungen reparieren");
            auto* save=dialog->findChild<QCheckBox*>("report-page-save"); save->setText("Im Projekt speichern"); save->setToolTip("Für benannte Tabellen und Abfragen verfügbar.");
            const int result=dialog->exec(); const auto selected=dialog ? dialog->pageLayout() : layout;
            const bool persist=dialog && dialog->saveToDesign(); if(dialog) delete dialog;
            if(!alive() || view->model()!=capturedModel) return tableCommandFailure(2501,"Datenblatt wurde während der Seiteneinrichtung geschlossen.");
            if(result!=QDialog::Accepted) return tableCommandFailure(2501,"Seiteneinrichtung abgebrochen.");
            if(persist) linaccess::datasheet_page_store::save(db_,kind,name,stored,selected);
            if(!alive() || view->model()!=capturedModel) return tableCommandFailure(2501,"Datenblatt wurde beim Speichern der Seiteneinrichtung geschlossen.");
            page->setProperty("la_datasheet_page_layout",QVariant::fromValue(selected));
        } else if(mode==2) {
            // Destroy the preview widget before its stack-owned printer.
            QPrinter printer(QPrinter::HighResolution); printer.setOutputFormat(QPrinter::PdfFormat);
            if(!printer.setPageLayout(layout)) throw linaccess::VbaRuntimeError(3251,"Seitenlayout kann nicht übertragen werden.");
            QPointer<QDialog> dialog=new QDialog(this); dialog->setObjectName("native-datasheet-preview");
            dialog->setWindowTitle("Datenblatt-Seitenansicht — "+snapshot.title); dialog->resize(900,700);
            auto* layout=new QVBoxLayout(dialog); auto* navigation=new QHBoxLayout;
            auto* number=new QSpinBox(dialog); number->setObjectName("datasheet-preview-page"); number->setRange(1,1); number->setKeyboardTracking(false);
            auto* total=new QLabel(dialog); total->setObjectName("datasheet-preview-total");
            navigation->addWidget(number); navigation->addWidget(total); navigation->addStretch();
            auto* smaller=addButton(navigation,"Verkleinern"); auto* larger=addButton(navigation,"Vergrößern"); layout->addLayout(navigation);
            auto* pages=new QPrintPreviewWidget(&printer,dialog); pages->setObjectName("datasheet-preview-pages");
            pages->setZoomMode(QPrintPreviewWidget::FitInView); layout->addWidget(pages,1);
            auto* close=new QDialogButtonBox(QDialogButtonBox::Close,dialog); layout->addWidget(close);
            connect(close,&QDialogButtonBox::rejected,dialog,&QDialog::reject);
            QVariantMap failure;
            connect(pages,&QPrintPreviewWidget::paintRequested,dialog,[&snapshot,&failure,alive,pages,total](QPrinter* target) {
                pages->setProperty("la_datasheet_pages_valid",false);
                if(!failure.isEmpty()) return;
                try {
                    if(!alive()) throw linaccess::VbaRuntimeError(2501,"Datenblatt wurde während der Seitenansicht geschlossen.");
                    linaccess::renderNativeDatasheet(snapshot,*target);
                    pages->setProperty("la_datasheet_pages_valid",true);
                } catch(const linaccess::VbaRuntimeError& error) {
                    failure=tableCommandFailure(error.number,QString::fromUtf8(error.what()));
                    total->setText(failure.value("description").toString()); pages->setEnabled(false);
                }
            });
            connect(pages,&QPrintPreviewWidget::previewChanged,dialog,[pages,number,total,&failure] {
                if(!failure.isEmpty()) return;
                const QSignalBlocker blocked(number); number->setMaximum(qMax(1,pages->pageCount())); number->setValue(qMax(1,pages->currentPage()));
                total->setText("von "+QString::number(pages->pageCount()));
            });
            connect(number,&QSpinBox::valueChanged,pages,&QPrintPreviewWidget::setCurrentPage);
            connect(smaller,&QPushButton::clicked,pages,[pages] { pages->zoomOut(); });
            connect(larger,&QPushButton::clicked,pages,[pages] { pages->zoomIn(); });
            dialog->exec(); if(dialog) delete dialog;
            if(!failure.isEmpty()) return failure;
            if(!alive() || view->model()!=capturedModel) return tableCommandFailure(2501,"Datenblatt wurde während der Seitenansicht geschlossen.");
        } else if(pdf) {
            auto path=requestedPath;
            if(path.isEmpty()) {
                // A heap dialog can be destroyed safely together with its owner.
                QPointer<QFileDialog> dialog=new QFileDialog(this,"Datenblatt als PDF speichern",{},"PDF (*.pdf)");
                dialog->setAcceptMode(QFileDialog::AcceptSave); dialog->setDefaultSuffix("pdf");
                const int accepted=dialog->exec();
                if(dialog && accepted==QDialog::Accepted && !dialog->selectedFiles().isEmpty()) path=dialog->selectedFiles().front();
                if(dialog) delete dialog;
                if(path.isEmpty()) return tableCommandFailure(2501,"PDF-Ausgabe abgebrochen.");
            }
            if(!alive() || view->model()!=capturedModel) return tableCommandFailure(2501,"Datenblatt ist nach dem Dialog nicht mehr verfügbar.");
            if(QFileInfo(path).canonicalFilePath()==QFileInfo(identity).canonicalFilePath())
                return tableCommandFailure(75,"Die geöffnete Projektdatei darf nicht durch PDF ersetzt werden.");
            linaccess::exportNativeDatasheetPdf(snapshot,path,layout);
        } else {
            QPrinter printer(QPrinter::HighResolution);
            const bool layoutApplied=printer.setPageLayout(layout);
            QPointer<QPrintDialog> dialog=new QPrintDialog(&printer,this);
            dialog->setOption(QAbstractPrintDialog::PrintSelection,!selected.rows.isEmpty());
            dialog->setOption(QAbstractPrintDialog::PrintPageRange,true);
            const int accepted=dialog->exec(); if(dialog) delete dialog;
            if(accepted!=QDialog::Accepted) return tableCommandFailure(2501,"Druckausgabe abgebrochen.");
            if(!alive() || view->model()!=capturedModel) return tableCommandFailure(2501,"Datenblatt ist nach dem Dialog nicht mehr verfügbar.");
            if(!layoutApplied && !printer.setPageLayout(layout)) throw linaccess::VbaRuntimeError(3251,"Seitenlayout kann nicht übertragen werden.");
            if(printer.printRange()!=QPrinter::AllPages && printer.printRange()!=QPrinter::PageRange && printer.printRange()!=QPrinter::Selection)
                return tableCommandFailure(3251,"Dieser Druckbereich wird noch nicht unterstützt.");
            if(printer.printRange()==QPrinter::Selection && selected.rows.isEmpty())
                return tableCommandFailure(3251,"Keine vollständig markierten sichtbaren Datensätze für die Ausgabe vorhanden.");
            const auto& output=printer.printRange()==QPrinter::Selection ? selected : snapshot;
            const int copies=printer.copyCount(); const bool collated=printer.collateCopies();
            if(copies<1 || copies>100) return tableCommandFailure(3251,"Datenblatt unterstützt 1 bis 100 Druckexemplare.");
            const int first=printer.printRange()==QPrinter::PageRange ? printer.fromPage() : 1;
            const int last=printer.printRange()==QPrinter::PageRange ? printer.toPage() : 0;
            const bool reverse=printer.pageOrder()==QPrinter::LastPageFirst;
            if(printer.outputFormat()==QPrinter::PdfFormat) {
                const auto path=printer.outputFileName();
                if(path.isEmpty() || QFileInfo(path).canonicalFilePath()==QFileInfo(identity).canonicalFilePath())
                    return tableCommandFailure(75,"Kein zulässiges PDF-Ziel ausgewählt.");
                linaccess::exportNativeDatasheetPdf(output,path,printer.pageLayout(),first,last,reverse,copies,collated);
            } else {
                if(!printer.outputFileName().isEmpty()) return tableCommandFailure(3251,"Native Druckdateien außer PDF werden noch nicht unterstützt.");
                const int renderedCopies=printer.supportsMultipleCopies() ? 1 : copies;
                if(renderedCopies>1) printer.setCopyCount(1);
                linaccess::renderNativeDatasheet(output,printer,first,last,reverse,renderedCopies,collated);
                if(printer.printerState()==QPrinter::Error) return tableCommandFailure(3146,"Druckgerät meldet einen Fehler.");
            }
        }
        return {{"handled",true},{"error",0}};
    } catch(const linaccess::VbaRuntimeError& error) {
        return tableCommandFailure(error.number,QString::fromUtf8(error.what()));
    }
}

bool MainWindow::eventFilter(QObject* watched,QEvent* event) {
    if(!tabs_) return QMainWindow::eventFilter(watched,event);
    if(watched==explorer_ && event->type()==QEvent::KeyPress && !QApplication::activeModalWidget()) {
        const auto* key=static_cast<QKeyEvent*>(event);const auto modifiers=key->modifiers() & ~Qt::KeypadModifier;
        auto* item=explorer_->currentItem();
        if(item && modifiers==Qt::NoModifier) {
            const auto kind=item->data(0,Qt::UserRole).toString();
            if(!kind.isEmpty() && (key->key()==Qt::Key_Return || key->key()==Qt::Key_Enter)) {openExplorerItem(item,0);return true;}
            if(key->key()==Qt::Key_F2 && (kind=="table" || kind=="query" || kind=="form" || kind=="report" || kind=="macro")) {
                triggerExplorerAction(kind=="table" ? "native-table-rename" : kind=="query" ? "native-query-rename" : "native-document-rename");return true;
            }
        }
    }
    if(watched==tabs_->tabBar() && (event->type()==QEvent::MouseButtonPress || event->type()==QEvent::MouseButtonRelease)) {
        const int index=tabs_->tabBar()->tabAt(static_cast<QMouseEvent*>(event)->position().toPoint());
        if(index>=0) {
            if(activePreviewDocument()) {
                if(!AccessFormPreview::activateProjectDocument(db_,this,nullptr)) return true;
            } else if(index!=tabs_->currentIndex() && !finishActiveDataEditors()) return true;
        }
    }
    if((watched==tabs_ || watched==tabs_->tabBar()) && event->type()==QEvent::KeyPress) {
        const auto* key=static_cast<QKeyEvent*>(event);
        const auto modifiers=key->modifiers() & ~Qt::KeypadModifier;
        const bool control=modifiers==Qt::ControlModifier || modifiers==(Qt::ControlModifier|Qt::ShiftModifier);
        const bool changeTab=(control && (key->key()==Qt::Key_Tab || key->key()==Qt::Key_Backtab || key->key()==Qt::Key_PageUp || key->key()==Qt::Key_PageDown))
            || (watched==tabs_->tabBar() && modifiers==Qt::NoModifier && (key->key()==Qt::Key_Left || key->key()==Qt::Key_Right || key->key()==Qt::Key_Home || key->key()==Qt::Key_End));
        if(changeTab && !finishActiveDataEditors()) return true;
    }
    if(event->type()==QEvent::FocusIn && db_.isOpen()) {
        const QPointer<MainWindow> self=this;
        if(watched==explorer_) {
            AccessFormPreview::activateDatabaseWindow(db_,this);
            if(!self) return true;
            if(AccessFormPreview::databaseWindowActive(this)) activeDataPage_.clear();
        } else if(auto* widget=qobject_cast<QWidget*>(watched);widget && (dynamic_cast<linaccess::AccessTableView*>(widget)
            || widget->property("la_cell_index").isValid() || widget==tabs_ || widget==tabs_->tabBar())) {
            QPointer<QWidget> guarded=widget;
            QPointer<QWidget> page=widget;
            while(page && tabs_->indexOf(page)<0) page=page->parentWidget();
            if(!page && (widget==tabs_ || widget==tabs_->tabBar())) page=tabs_->currentWidget();
            if(page) {
                AccessFormPreview::activateDatabaseWindow(db_,this);
                if(!self || !guarded) return true;
                if(page && tabs_->indexOf(page)>=0 && !activePreviewDocument()) activeDataPage_=page;
            }
        }
    }
    return QMainWindow::eventFilter(watched,event);
}

void MainWindow::keyPressEvent(QKeyEvent* event) {
    if(event->key()==Qt::Key_P && event->modifiers()==Qt::ControlModifier) {
        const QPointer<MainWindow> self=this;
        const auto result=outputDatasheet(false);
        if(self) if(const int error=result.value("error").toInt()) self->statusBar()->showMessage(result.value("description").toString()+" ("+QString::number(error)+")",10000);
        event->accept(); return;
    }
    if(event->key()==Qt::Key_F6 && (event->modifiers()==Qt::ControlModifier || event->modifiers()==(Qt::ControlModifier|Qt::ShiftModifier))) {
        AccessFormPreview::cycleProjectDocuments(db_,this,event->modifiers().testFlag(Qt::ShiftModifier)); event->accept(); return;
    }
    if(event->key()==Qt::Key_F11 && event->modifiers()==Qt::NoModifier) { focusDatabaseWindow(); event->accept(); return; }
    if((event->key()==Qt::Key_O || event->key()==Qt::Key_N) && event->modifiers()==Qt::ControlModifier) {
        if(!QApplication::activeModalWidget()) { if(event->key()==Qt::Key_O) chooseDatabase(); else newDatabase(); }
        event->accept(); return;
    }
    QMainWindow::keyPressEvent(event);
}

bool MainWindow::hasProject() {
    if (db_.isOpen()) return true;
    QMessageBox::information(this, "Projekt erforderlich", "Zuerst ein SQLite-Projekt öffnen oder erstellen.");
    return false;
}

void MainWindow::newDatabase() {
    auto path = QFileDialog::getSaveFileName(this, "Projekt erstellen", "datenbank.linaccess", "LinAccess (*.linaccess)");
    if (path.isEmpty()) return;
    if(QFileInfo(path).suffix().isEmpty()) path+=".linaccess";
    openDatabase(path,ProjectOpen::New);
}

void MainWindow::chooseDatabase() {
    const auto path = QFileDialog::getOpenFileName(this, "Projekt öffnen", {},
                                                  "LinAccess / SQLite (*.linaccess *.sqlite *.db);;Alle Dateien (*)");
    if (!path.isEmpty()) openDatabase(path);
}

bool MainWindow::openNativeProjectFile(const QString& path) {
    return openDatabase(path,ProjectOpen::NativeLaunch);
}

bool MainWindow::openDatabase(const QString& path,ProjectOpen mode) {
    const bool create=mode==ProjectOpen::New,launch=mode==ProjectOpen::NativeLaunch;
    if (path.endsWith(".mdb", Qt::CaseInsensitive) || path.endsWith(".accdb", Qt::CaseInsensitive)) {
        messageError(this, "Access-Dateien bitte über 'Access untersuchen' öffnen. "
                           "Sie dürfen nicht als SQLite-Projekt geöffnet werden.");
        return false;
    }
    const auto requested=QFileInfo(path).absoluteFilePath();
    if(create) {
        const QFileInfo target(requested);
        if(path.isEmpty() || target.exists() || target.isSymLink()) {
            messageError(this,"Diese Datei existiert bereits und wird nicht überschrieben.");return false;
        }
    } else {
        const auto failure=linaccess::inspectProjectFile(path,launch);
        if(!failure.isEmpty()) {messageError(this,failure);return false;}
    }
    const bool bypassStartup=launch || QApplication::keyboardModifiers().testFlag(Qt::ShiftModifier);
    if (!AccessFormPreview::closeProjectDocuments(db_)) return false;
    // Create exclusively only after the current project's close was accepted.
    // Existing-file opens never use the driver's default create-if-missing.
    if(create) {
        QFile target(requested);
        if(!target.open(QIODevice::WriteOnly|QIODevice::NewOnly)) {
            messageError(this,"Die neue Projektdatei konnte nicht exklusiv erstellt werden.");return false;
        }
        target.close();
    }
    const auto projectPath=QFileInfo(requested).canonicalFilePath();
    if(projectPath.isEmpty()) {messageError(this,"Die Projektdatei ist nicht mehr verfügbar.");return false;}
    if(!create) {
        // Dialogs during close might have given another process time to
        // change the selection. Recheck before releasing the old connection.
        const auto failure=linaccess::inspectProjectFile(requested,launch);
        if(!failure.isEmpty()) {messageError(this,failure);return false;}
    }
    setProperty("la_project_generation",QVariant::fromValue<qulonglong>(property("la_project_generation").toULongLong()+1));
    setProperty("la_native_current_projects",QVariant{});
    setProperty("la_native_document_contexts",QVariant{});
    setProperty("la_native_file_dialog",QVariant{});
    setProperty("la_native_module_applications",QVariant{});
    setProperty("la_startup_macro_status","none");
    setProperty("la_startup_form_status","none");
    while (tabs_->count()) {
        auto* widget = tabs_->widget(0);
        tabs_->removeTab(0);
        delete widget;
    }
    linaccess::resetVbaProjectState(db_);
    db_.close();
    const auto failOpen=[this](const QString& error) {
        db_.close();databasePath_.clear();setWindowTitle("LinAccess");refreshExplorer();
        statusBar()->showMessage("Kein Projekt geöffnet.");
        messageError(this,error);return false;
    };
    const auto openFailure=linaccess::openExistingProjectConnection(db_,projectPath);
    if(!openFailure.isEmpty()) return failOpen(openFailure);
    // Verify the actual opened database again, not just the preflight path.
    const auto catalogFailure=linaccess::inspectProjectCatalog(db_,launch);
    if(!catalogFailure.isEmpty()) return failOpen(catalogFailure);
    connectPreviewSqlObjects(db_);
    QSqlQuery query(db_);
    if(!query.exec("PRAGMA foreign_keys=ON")) return failOpen("SQLite: "+query.lastError().text());
    // Manual SQLite open and creation may initialize the three catalogs, but
    // a file-manager launch only accepts an already complete native project.
    if(!launch) {
        if(!query.exec("SAVEPOINT linaccess_project_init")) return failOpen("Projektinitialisierung: "+query.lastError().text());
        const auto initializeFailed=[&] {
            const auto error=query.lastError().text();query.finish();query.exec("ROLLBACK TO linaccess_project_init");query.exec("RELEASE linaccess_project_init");
            return failOpen("Projektinitialisierung: "+error);
        };
        if(!query.exec("CREATE TABLE IF NOT EXISTS _la_objects ("
                    "kind TEXT NOT NULL, name TEXT NOT NULL, definition TEXT NOT NULL, "
                    "PRIMARY KEY (kind,name))") ||
           !query.exec("CREATE TABLE IF NOT EXISTS _la_import_log ("
                    "id INTEGER PRIMARY KEY AUTOINCREMENT, source_file TEXT, kind TEXT, "
                    "name TEXT, status TEXT, details TEXT)") ||
           !query.exec("CREATE TABLE IF NOT EXISTS _la_access_artifacts ("
                    "id INTEGER PRIMARY KEY AUTOINCREMENT, "
                    "source_sha256 TEXT NOT NULL, source_filename TEXT NOT NULL, "
                    "kind TEXT NOT NULL, name TEXT NOT NULL, status TEXT NOT NULL, "
                    "format TEXT NOT NULL, detail TEXT NOT NULL, source_bytes BLOB, "
                    "UNIQUE(source_sha256,kind,name,format))") ||
           !query.exec("RELEASE linaccess_project_init")) return initializeFailed();
    }
    query.finish();
    try {if(linaccess::installAccessQueryViews(db_,true)<0) return failOpen("Abfragekatalog konnte nicht geöffnet werden.");}
    catch(const std::exception& error) {return failOpen(QString::fromUtf8(error.what()));}
    databasePath_ = projectPath;
    setWindowTitle("LinAccess — " + QFileInfo(projectPath).fileName());
    statusBar()->showMessage(projectPath);
    refreshExplorer();
    if(explorer_->hasFocus()) AccessFormPreview::activateDatabaseWindow(db_,this);
    const QPointer<MainWindow> startupOwner=this;
    const auto startupGeneration=property("la_project_generation");
    const auto stillOpening=[startupOwner,projectPath,startupGeneration] {
        return startupOwner && startupOwner->db_.isOpen() && startupOwner->db_.databaseName()==projectPath &&
            startupOwner->property("la_project_generation")==startupGeneration;
    };
    linaccess::NativeStartupFormSetting startupForm;
    if(bypassStartup) setProperty("la_startup_form_status","bypassed");
    else {
        try {startupForm=linaccess::readNativeStartupForm(db_);}
        catch(const std::exception& error) {
            setProperty("la_startup_form_status","failed");messageError(this,QString("Startoptionen: ")+QString::fromUtf8(error.what()));
            return true;
        }
    }
    bool macroCompleted=true;
    try {
        const auto startup=linaccess::nativeMacroCatalogName(db_,"AutoExec");
        if(!startup.isEmpty()) {
            if(bypassStartup) {setProperty("la_startup_macro_status","bypassed");statusBar()->showMessage(launch ? "AutoExec beim Dateistart übersprungen." : "AutoExec mit Umschalttaste übersprungen.");}
            else {
                // Prevent a nested RunMacro from silently starting an imported
                // source during native AutoExec, including calls from VBA.
                const QPointer<QSqlDriver> driver=db_.driver();
                const auto previous=driver->property("la_native_autoexec_active");
                driver->setProperty("la_native_autoexec_active",true);
                const auto restore=qScopeGuard([&] {if(driver) driver->setProperty("la_native_autoexec_active",previous);});
                const auto outcome=runProjectMacro(startup);
                if(!stillOpening()) return true;
                if(const int error=outcome.value("error").toInt()) throw linaccess::VbaRuntimeError(error,outcome.value("description").toString().toStdString());
                const bool stopped=outcome.value("stopped").toBool();macroCompleted=!stopped;setProperty("la_startup_macro_status",stopped ? "stopped" : "completed");statusBar()->showMessage(stopped ? "AutoExec beendet." : "AutoExec ausgeführt.");
            }
        }
    }catch(const linaccess::VbaRuntimeError& error) {if(!stillOpening()) return true;macroCompleted=false;setProperty("la_startup_macro_status","failed");statusBar()->showMessage(QString("AutoExec fehlgeschlagen: Fehler %1").arg(error.number));messageError(this,QString("AutoExec: Fehler %1: %2").arg(error.number).arg(QString::fromUtf8(error.what())));}
    if(!stillOpening()) return true;
    if(bypassStartup) {
        statusBar()->showMessage(launch ? "Startautomatiken beim Dateistart übersprungen." : "Startautomatiken mit Umschalttaste übersprungen.");
        return true;
    }
    if(startupForm.form.isEmpty()) return true;
    if(!macroCompleted) {setProperty("la_startup_form_status","not-run");return true;}
    try {
        // Do not silently use a new selection made by startup code, or a
        // same-name imported artifact. Resolve the saved native definition
        // only after successful native AutoExec initialized its dependencies.
        if(linaccess::readNativeStartupForm(db_).revision!=startupForm.revision) throw linaccess::VbaRuntimeError(3420,"Startoptionen wurden beim Öffnen geändert");
        const auto form=linaccess::loadNativeStoredForm(db_,startupForm.form);
        if(!form) throw linaccess::VbaRuntimeError(2102,"Das gespeicherte Startformular fehlt");
        if(form->parameterized) throw linaccess::VbaRuntimeError(3251,"Startformulare mit Parametereingabe werden noch nicht unterstützt");
        const QPointer<AccessFormPreview> document=AccessFormPreview::showDocument(linaccess::AccessDocumentKind::Form,form->name,form->layout,form->code,db_,this);
        if(!stillOpening()) return true;
        if(!document) {setProperty("la_startup_form_status","cancelled");statusBar()->showMessage("Startformular nicht geöffnet.");return true;}
        for(const auto* event:{"OnOpen","OnLoad","OnResize","OnActivate","OnCurrent"})
            if(const auto outcome=document->eventResult(event);outcome && outcome->status!=linaccess::VbaExecutionStatus::Completed)
                throw linaccess::VbaRuntimeError(outcome->errorNumber,"Ein Ereignis des Startformulars ist fehlgeschlagen");
        setProperty("la_startup_form_status","opened");statusBar()->showMessage("Startformular geöffnet: "+form->name);
    }catch(const std::exception& error) {
        if(stillOpening()) {setProperty("la_startup_form_status","failed");messageError(this,QString("Startformular: ")+QString::fromUtf8(error.what()));}
    }
    return true;
}

QStringList MainWindow::tableNames() {
    QStringList names;
    if (!db_.isOpen()) return names;
    QSqlQuery query(db_);
    if (query.exec("SELECT name FROM sqlite_master WHERE type='table' ORDER BY name COLLATE NOCASE")) {
        while (query.next()) {
            const auto name = query.value(0).toString();
            if (!name.startsWith("_la_", Qt::CaseInsensitive) &&
                !name.startsWith("sqlite_", Qt::CaseInsensitive)) names << name;
        }
    }
    return names;
}

QStringList MainWindow::objectNames(const QString& kind) {
    QStringList names;
    QSqlQuery query(db_);
    query.prepare("SELECT name FROM main._la_objects WHERE kind=? ORDER BY name COLLATE NOCASE");
    query.addBindValue(kind);
    if (query.exec()) while (query.next()) names << query.value(0).toString();
    return names;
}

QJsonObject MainWindow::objectDefinition(const QString& kind, const QString& name) {
    QSqlQuery query(db_);
    query.prepare("SELECT definition FROM main._la_objects WHERE kind=? AND name=?");
    query.addBindValue(kind);
    query.addBindValue(name);
    if (query.exec() && query.next())
        return QJsonDocument::fromJson(query.value(0).toByteArray()).object();
    return {};
}

bool MainWindow::saveObject(const QString& kind, const QString& name, const QJsonObject& definition) {
    if (name.trimmed().isEmpty()) {
        messageError(this, "Ein Name ist erforderlich.");
        return false;
    }
    QSqlQuery query(db_);
    query.prepare("INSERT INTO main._la_objects(kind,name,definition) VALUES(?,?,?) "
                  "ON CONFLICT(kind,name) DO UPDATE SET definition=excluded.definition");
    query.addBindValue(kind);
    query.addBindValue(name.trimmed());
    query.addBindValue(QString::fromUtf8(QJsonDocument(definition).toJson(QJsonDocument::Compact)));
    if (!query.exec()) {
        messageError(this, query.lastError().text());
        return false;
    }
    refreshExplorer();
    return true;
}

bool MainWindow::refreshNativeQueryCatalog(const QString& connection,const QString& path) {
    if(!db_.isOpen()||db_.connectionName()!=connection||db_.databaseName()!=path)return false;
    refreshExplorer();return true;
}
void MainWindow::refreshExplorer() {
    const auto* previous=explorer_->currentItem();const bool sameProject=explorer_->property("la_explorer_project_generation")==property("la_project_generation");
    const auto previousKind=previous && sameProject ? previous->data(0,Qt::UserRole).toString() : QString{};
    const auto previousFamily=previous && sameProject ? previous->data(0,Qt::UserRole+2).toString() : QString{};
    const auto previousName=previous && sameProject ? previous->data(0,Qt::UserRole+3).toString() : QString{};
    const int previousArtifact=previous && sameProject ? previous->data(0,Qt::UserRole+1).toInt() : 0;
    const bool previousGroup=previous && sameProject && previous->data(0,Qt::UserRole+4).toBool();
    explorer_->clear();explorer_->setProperty("la_explorer_project_generation",property("la_project_generation"));
    if (!db_.isOpen()) return;
    QMap<QString,QTreeWidgetItem*> groups;
    const auto group = [this,&groups](const QString& label, const QString& kind, const QStringList& names) {
        auto* parent = new QTreeWidgetItem(explorer_, {label});
        groups.insert(kind,parent); parent->setData(0,Qt::UserRole+2,kind); parent->setData(0,Qt::UserRole+4,true);
        for (const auto& name : names) {
            auto* item = new QTreeWidgetItem(parent, {name});
            item->setData(0, Qt::UserRole, kind);
            item->setData(0,Qt::UserRole+2,kind); item->setData(0,Qt::UserRole+3,name);
        }
        parent->setExpanded(true);
    };
    group("Tabellen", "table", tableNames());
    group("Abfragen", "query", objectNames("query"));
    group("Formulare", "form", objectNames("form"));
    group("Berichte", "report", objectNames("report"));
    group("Makros", "macro", objectNames("macro"));
    group("Module", "module", objectNames("module"));
    group("Klassenmodule", "class", objectNames("class"));
    QSqlQuery artifacts(db_);
    if (artifacts.exec("SELECT id,kind,name,status FROM _la_access_artifacts "
                       "ORDER BY kind,name COLLATE NOCASE")) {
        auto* accessGroup = new QTreeWidgetItem(explorer_, {"Weitere Access-Quellobjekte"});
        while (artifacts.next()) {
            const auto kind=artifacts.value(1).toString();
            const bool selectable=kind=="form" || kind=="report" || kind=="query" || kind=="macro";
            auto* item = new QTreeWidgetItem(selectable ? groups.value(kind) : accessGroup, {
                (kind=="ace_attachments" ? QString("ACE-Anhangsarchiv") : artifacts.value(1).toString()) + ": " + artifacts.value(2).toString()
                + " [" + artifacts.value(3).toString() + "]"});
            item->setData(0, Qt::UserRole, "access_artifact");
            item->setData(0, Qt::UserRole + 1, artifacts.value(0).toInt());
            if(selectable) { item->setData(0,Qt::UserRole+2,kind); item->setData(0,Qt::UserRole+3,artifacts.value(2).toString()); }
        }
        accessGroup->setExpanded(true);
    }
    if(previousKind.isEmpty() && !previousGroup) return;
    const std::function<void(QTreeWidgetItem*)> restore=[&](QTreeWidgetItem* item) {
        bool match=false;
        if(previousGroup) match=item->data(0,Qt::UserRole+4).toBool() && item->data(0,Qt::UserRole+2).toString()==previousFamily;
        else if(previousKind=="access_artifact") match=item->data(0,Qt::UserRole).toString()==previousKind && item->data(0,Qt::UserRole+1).toInt()==previousArtifact;
        else match=item->data(0,Qt::UserRole).toString()==previousKind && item->data(0,Qt::UserRole+3).toString()==previousName;
        if(match) {explorer_->setCurrentItem(item);explorer_->scrollToItem(item);return;}
        for(int index=0;index<item->childCount();++index) restore(item->child(index));
    };
    for(int index=0;index<explorer_->topLevelItemCount();++index) restore(explorer_->topLevelItem(index));

}

void MainWindow::triggerExplorerAction(const QString& actionName) {
    // Use the same enable-state updates as the View menu rather than
    // introducing a parallel set of object mutation commands.
    if(auto* view=findChild<QMenu*>("native-view-menu")) QMetaObject::invokeMethod(view,"aboutToShow",Qt::DirectConnection);
    if(auto* action=findChild<QAction*>(actionName);action && action->isEnabled()) action->trigger();
}

void MainWindow::openNavigatorQuery(const QString& name) {
    if(!hasProject() || QApplication::activeModalWidget()) return;
    try {
        QString canonical;bool owned=false;
        const auto source=linaccess::accessQuerySource(db_,name,&canonical,&owned,true);
        if(!owned) throw linaccess::VbaRuntimeError(3251,"Importierte Abfragen über die Quellenansicht öffnen.");
        if(auto* existing=findOpenQuery(canonical)) {
            if(!activateDataPage(existing)) statusBar()->showMessage("Abfrageaktivierung wurde abgebrochen.");
            return;
        }
        // Opening an action query in the Navigator never executes it.
        bool select=false,parameterized=false;
        try {const auto plan=linaccess::compileAccessQuery(source);select=plan.makeTable.isEmpty() && isSelect(plan.sql);parameterized=!plan.parameters.isEmpty();}
        catch(const linaccess::VbaRuntimeError&) {}
        if(!select) {statusBar()->showMessage("Aktionsabfrage oder nicht ausführbare Definition: Entwurf geöffnet.");editQuery(canonical);return;}
        int mode=2;
        if(!parameterized) {
            try {QVector<linaccess::AccessQueryColumn> projection;(void)checkedEditableGridSource(db_,source,owned,nullptr,nullptr,&projection);mode=1;}
            catch(const linaccess::VbaRuntimeError& error) {
                if(error.number!=3251) throw;
            }
        }
        const auto result=openQueryDocument(canonical,0,mode);
        if(const int error=result.value("error").toInt()) {
            if(error==2501) statusBar()->showMessage(result.value("description").toString());
            else messageError(this,result.value("description").toString());
        }
    }catch(const std::exception& error) {messageError(this,QString::fromUtf8(error.what()));}
}

void MainWindow::transferSelectedText(bool importing) {
    if(!hasProject() || QApplication::activeModalWidget()) return;
    const auto* item=explorer_->currentItem();const auto kind=item?item->data(0,Qt::UserRole).toString():QString{};
    if(kind!="table" && (importing || kind!="query")){statusBar()->showMessage("Zuerst eine geeignete Tabelle oder Abfrage auswählen.",10000);return;}
    const auto name=item->text(0),identity=db_.databaseName();const auto generation=property("la_project_generation");
    const auto check=[&]{if(!db_.isOpen()||db_.databaseName()!=identity||property("la_project_generation")!=generation)throw linaccess::VbaRuntimeError(3420,"Das Projekt hat sich geändert.");};
    const auto ready=[&]{if(!allowProjectClose(db_.connectionName()))return false;if(importing){if(!AccessFormPreview::projectDocuments(db_).isEmpty()){statusBar()->showMessage("Vor dem CSV-Import alle Formulare und Berichte schließen.",10000);return false;}for(int i=0;i<tabs_->count();++i)if(tabs_->widget(i)->findChild<QTableView*>()){statusBar()->showMessage("Vor dem CSV-Import alle Datenblätter schließen.",10000);return false;}}return true;};
    if(!ready())return;
    try {
        if(importing){const auto fields=linaccess::nativeTableFieldDisplayProperties(db_,name);if(fields.isEmpty()||!std::all_of(fields.cbegin(),fields.cend(),[](const auto& field){return field.nativeOwned;}))throw linaccess::VbaRuntimeError(3251,"CSV-Import benötigt eine vorhandene eigene Tabelle.");}
        QDialog options(this);options.setObjectName("native-csv-options");options.setWindowTitle(importing?"CSV importieren":"CSV exportieren");auto* form=new QFormLayout(&options);
        auto* description=new QLabel((importing?QString("Zeilen an vorhandene Tabelle anhängen: "):QString("Gespeicherte Daten exportieren: "))+name,&options);description->setTextFormat(Qt::PlainText);description->setWordWrap(true);form->addRow(description);
        auto* encoding=new QComboBox(&options);encoding->setObjectName("native-csv-encoding");encoding->addItem("UTF-8",65001);encoding->addItem("Windows-1252",1252);form->addRow("Zeichensatz",encoding);
        auto* header=new QCheckBox("Erste Zeile enthält Feldnamen",&options);header->setObjectName("native-csv-headers");header->setChecked(true);form->addRow(header);
        auto* info=new QLabel("Komma als Trennzeichen. Leere unquotierte Werte sind Null; Text in Anführungszeichen bleibt Text. Nur unterstützte Feldtypen.",&options);info->setWordWrap(true);form->addRow(info);
        auto* buttons=new QDialogButtonBox(QDialogButtonBox::Ok|QDialogButtonBox::Cancel,&options);form->addRow(buttons);connect(buttons,&QDialogButtonBox::accepted,&options,&QDialog::accept);connect(buttons,&QDialogButtonBox::rejected,&options,&QDialog::reject);if(options.exec()!=QDialog::Accepted)return;check();
        QFileDialog chooser(this,importing?"CSV-Datei auswählen":"CSV-Datei speichern");chooser.setObjectName("native-csv-file");chooser.setOption(QFileDialog::DontUseNativeDialog);chooser.setNameFilter("Textdateien (*.csv *.txt)");chooser.setAcceptMode(importing?QFileDialog::AcceptOpen:QFileDialog::AcceptSave);chooser.setFileMode(importing?QFileDialog::ExistingFile:QFileDialog::AnyFile);if(!importing){chooser.setDefaultSuffix("csv");chooser.selectFile("daten.csv");}
        if(chooser.exec()!=QDialog::Accepted || chooser.selectedFiles().size()!=1)return;check();if(!ready())return;
        using linaccess::VbaValue;const auto count=linaccess::nativeTransferText(db_,{VbaValue::integer(importing?0:2),VbaValue::string(""),VbaValue::string(name.toStdString()),VbaValue::string(chooser.selectedFiles().front().toStdString()),VbaValue::logical(header->isChecked()),VbaValue::missing(),VbaValue::longInteger(encoding->currentData().toInt())});
        statusBar()->showMessage(QString(importing?"%1 Zeilen importiert.":"%1 Zeilen exportiert.").arg(count),10000);
    }catch(const std::exception& error){messageError(this,QString::fromUtf8(error.what()));}
}

void MainWindow::transferSelectedFormattedData(bool importing) {
    if(!hasProject()||QApplication::activeModalWidget())return;
    const auto* item=explorer_->currentItem();const auto kind=item?item->data(0,Qt::UserRole).toString():QString{};
    if(kind!="table"&&(importing||kind!="query")){statusBar()->showMessage("Zuerst eine geeignete Tabelle oder Abfrage auswählen.",10000);return;}
    const auto name=item->text(0),identity=db_.databaseName();const auto generation=property("la_project_generation");
    const auto check=[&]{
        if(!db_.isOpen()||db_.databaseName()!=identity||property("la_project_generation")!=generation)
            throw linaccess::VbaRuntimeError(3420,"Das Projekt hat sich geändert.");
        const auto* selected=explorer_->currentItem();
        if(!selected||selected->data(0,Qt::UserRole).toString()!=kind||selected->text(0)!=name)
            throw linaccess::VbaRuntimeError(3420,"Die Objektauswahl hat sich geändert.");
    };
    const auto ready=[&]{
        if(!allowProjectClose(db_.connectionName()))return false;
        if(importing){
            if(!AccessFormPreview::projectDocuments(db_).isEmpty()){statusBar()->showMessage("Vor dem XML-Import alle Formulare und Berichte schließen.",10000);return false;}
            for(int i=0;i<tabs_->count();++i)if(tabs_->widget(i)->findChild<QTableView*>()){
                statusBar()->showMessage("Vor dem XML-Import alle Datenblätter schließen.",10000);return false;
            }
        }
        return true;
    };
    if(!ready())return;
    try {
        QDialog options(this);options.setObjectName("native-formatted-options");
        options.setWindowTitle(importing?"XML importieren":"Daten exportieren");
        auto* layout=new QFormLayout(&options);
        auto* description=new QLabel((importing?QString("Zeilen an vorhandene Tabelle anhängen: "):QString("Gespeicherte Daten exportieren: "))+name,&options);
        description->setTextFormat(Qt::PlainText);description->setWordWrap(true);layout->addRow(description);
        auto* format=new QComboBox(&options);format->setObjectName("native-formatted-format");
        if(!importing){format->addItem("HTML-Datentabelle (*.html)",0);format->addItem("Rich Text (*.rtf)",1);}
        format->addItem("XML-Daten (*.xml)",2);layout->addRow("Dateiformat",format);
        auto* encoding=new QComboBox(&options);encoding->setObjectName("native-formatted-encoding");
        encoding->addItem("UTF-8",0);encoding->addItem("UTF-16",1);encoding->setEnabled(!importing&&format->currentData().toInt()==2);
        if(!importing){layout->addRow("XML-Zeichensatz",encoding);connect(format,qOverload<int>(&QComboBox::currentIndexChanged),&options,[format,encoding]{encoding->setEnabled(format->currentData().toInt()==2);});}else encoding->hide();
        auto* info=new QLabel(importing?"Nur XML-Daten mit genau dieser vorhandenen Tabelle. Fehlende Felder werden als Null importiert, nicht als Standardwert. Keine Schemaerstellung oder automatischen Schlüssel.":"Exportiert Daten, nicht das Formular- oder Berichtsdesign. Nur unterstützte Feldtypen. XML enthält keine Schema- oder Layoutinformationen.",&options);
        info->setWordWrap(true);layout->addRow(info);
        auto* buttons=new QDialogButtonBox(QDialogButtonBox::Ok|QDialogButtonBox::Cancel,&options);
        layout->addRow(buttons);connect(buttons,&QDialogButtonBox::accepted,&options,&QDialog::accept);connect(buttons,&QDialogButtonBox::rejected,&options,&QDialog::reject);
        if(options.exec()!=QDialog::Accepted)return;check();
        const int chosen=format->currentData().toInt(),code=encoding->currentData().toInt();
        const auto suffix=chosen==0?QString("html"):chosen==1?QString("rtf"):QString("xml");
        const auto filter=chosen==0?QString("HTML-Dokument (*.html *.htm)"):chosen==1?QString("Rich Text (*.rtf)"):QString("XML-Daten (*.xml)");
        QFileDialog chooser(this,importing?"XML-Datei auswählen":"Exportdatei speichern");
        chooser.setObjectName("native-formatted-file");chooser.setOption(QFileDialog::DontUseNativeDialog);chooser.setNameFilter(filter);
        chooser.setAcceptMode(importing?QFileDialog::AcceptOpen:QFileDialog::AcceptSave);
        chooser.setFileMode(importing?QFileDialog::ExistingFile:QFileDialog::AnyFile);
        if(!importing){chooser.setDefaultSuffix(suffix);chooser.selectFile("daten."+suffix);}
        if(chooser.exec()!=QDialog::Accepted||chooser.selectedFiles().size()!=1)return;
        check();if(!ready())return;check();
        using linaccess::VbaValue;
        const auto object=VbaValue::string(name.toStdString()),file=VbaValue::string(chooser.selectedFiles().front().toStdString());
        const auto type=VbaValue::integer(kind=="table"?0:1);
        qlonglong count=0;
        if(importing)count=linaccess::nativeImportXml(db_,{file,VbaValue::integer(2)},name);
        else if(chosen==2)count=linaccess::nativeExportXml(db_,{type,object,file,VbaValue::missing(),VbaValue::missing(),VbaValue::missing(),VbaValue::integer(code)});
        else count=linaccess::nativeOutputTo(db_,{type,object,VbaValue::string(chosen==0?"HTML (*.html)":"Rich Text Format (*.rtf)"),file});
        statusBar()->showMessage(QString(importing?"%1 Zeilen importiert.":"%1 Zeilen exportiert.").arg(count),10000);
    }catch(const std::exception& error){messageError(this,QString::fromUtf8(error.what()));}
}

void MainWindow::showExplorerContextMenu(const QPoint& position) {
    if(!hasProject() || QApplication::activeModalWidget()) return;
    auto* item=explorer_->itemAt(position);if(!item) return;
    const auto kind=item->data(0,Qt::UserRole).toString(),name=item->text(0);
    if(kind.isEmpty()) return;
    const auto artifactId=item->data(0,Qt::UserRole+1).toInt();
    const bool importedQuery=kind=="access_artifact" && item->data(0,Qt::UserRole+2).toString()=="query";
    const auto artifactName=item->data(0,Qt::UserRole+3).toString();
    const auto identity=db_.databaseName();const auto generation=property("la_project_generation");
    explorer_->setCurrentItem(item);
    QMenu menu(this);menu.setObjectName("native-explorer-context");
    auto* open=menu.addAction(kind=="access_artifact" ? "Quellobjekt untersuchen" : "Öffnen");open->setObjectName("navigator-open");
    QAction* design=nullptr;QAction* readOnly=nullptr;
    if(kind=="query" || kind=="form" || kind=="report" || importedQuery) {
        design=menu.addAction("Entwurfsansicht");design->setObjectName("navigator-design");
    }
    if(kind=="query" || importedQuery) {
        readOnly=menu.addAction(importedQuery ? "Aktuelle Abfragequelle als Datenblatt öffnen (schreibgeschützt)" : "Schreibgeschütztes Datenblatt");readOnly->setObjectName("navigator-readonly");
    }
    QMap<QAction*,QString> operations;
    const auto append=[&](const QString& label,const QString& id) {auto* entry=menu.addAction(label);entry->setObjectName("navigator-"+id);operations.insert(entry,id);};
    if(kind=="table") {append("Felder bearbeiten...","native-table-fields-edit");append("Indizes bearbeiten...","native-table-indexes");}
    if(QSet<QString>{"table","query","form","report"}.contains(kind)) append("Objektabhängigkeiten anzeigen...","native-object-dependencies");
    if(kind=="query") append("Umbenennen + direkte Datenquellen korrigieren...","native-query-rename-repair");
    if(kind=="table") append("CSV importieren...","native-csv-import");
    if(kind=="table" || kind=="query") append("Als CSV exportieren...","native-csv-export");
    if(kind=="table") append("XML importieren...","native-xml-import");
    if(kind=="table" || kind=="query") append("Als HTML, RTF oder XML exportieren...","native-formatted-export");
    if(kind=="macro") append("Makro ausführen","native-macro-run");
    if(importedQuery) append("Bearbeitbare SQL-Kopie erstellen...","native-document-copy");
    if(kind=="query") append("Originalabfrage wiederherstellen...","native-query-overlay-restore");
    if(kind=="table" || kind=="query" || kind=="form" || kind=="report" || kind=="macro") {
        menu.addSeparator();append("Kopieren...","native-document-copy");
        append("Umbenennen...",kind=="table" ? "native-table-rename" : kind=="query" ? "native-query-rename" : "native-document-rename");
        append("Löschen...",kind=="form" || kind=="report" ? "native-document-delete" : "native-object-delete");
    }
    auto* chosen=menu.exec(explorer_->viewport()->mapToGlobal(position));if(!chosen) return;
    if(!db_.isOpen() || db_.databaseName()!=identity || property("la_project_generation")!=generation || QApplication::activeModalWidget()) return;
    QTreeWidgetItem* current=nullptr;
    for(QTreeWidgetItemIterator it(explorer_);*it;++it) if((*it)->data(0,Qt::UserRole).toString()==kind && (*it)->text(0)==name &&
        (kind!="access_artifact" || (*it)->data(0,Qt::UserRole+1).toInt()==artifactId)) {if(current) return;current=*it;}
    if(!current) return;
    explorer_->setCurrentItem(current);
    if(chosen==open) openExplorerItem(current,0);
    else if(chosen==design) triggerExplorerAction((kind=="query"||importedQuery) ? "native-query-edit" : kind=="form" ? "native-form-edit" : "native-report-edit");
    else if(chosen==readOnly) {
        if(!importedQuery) triggerExplorerAction("native-query-open-readonly");
        else try {
            // Imported entries can retain historical revisions. Opening a
            // data document uses the current source, not a silently newer
            // revision than the one the operator clicked.
            QString canonical;bool owned=false;(void)linaccess::accessQuerySource(db_,artifactName,&canonical,&owned);
            QSqlQuery latest(db_);latest.prepare("SELECT id FROM main._la_access_artifacts WHERE kind='query' AND name=? COLLATE NOCASE ORDER BY id DESC LIMIT 1");latest.addBindValue(canonical);
            if(owned || !latest.exec() || !latest.next() || latest.value(0).toInt()!=artifactId)
                throw linaccess::VbaRuntimeError(3420,"Diese Abfragequelle ist nicht die aktuelle Revision. Bitte die aktuelle Quelle auswählen.");
            latest.finish();
            const auto result=openQueryDocument(canonical,0,2);
            if(const int error=result.value("error").toInt()) {
                if(error==2501) statusBar()->showMessage(result.value("description").toString());
                else messageError(this,result.value("description").toString());
            }
        }catch(const std::exception& error) {messageError(this,QString::fromUtf8(error.what()));}
    }
    else if(operations.value(chosen)=="native-csv-import" || operations.value(chosen)=="native-csv-export") transferSelectedText(operations.value(chosen)=="native-csv-import");
    else if(operations.value(chosen)=="native-xml-import" || operations.value(chosen)=="native-formatted-export") transferSelectedFormattedData(operations.value(chosen)=="native-xml-import");
    else if(operations.contains(chosen)) triggerExplorerAction(operations.value(chosen));
}

void MainWindow::showObjectDependencies(const QString& kind,const QString& name) {
    if(!hasProject() || QApplication::activeModalWidget()) return;
    try {
        const auto dependencies=linaccess::nativeObjectDependencies(db_,kind,name);
        const auto readable=[](const QString& value) {
            static const QMap<QString,QString> labels{{"table","Tabelle"},{"query","Abfrage"},{"form","Formular"},{"report","Bericht"},{"access_query","Archivierte Access-Abfrage"}};
            return labels.value(value,value);
        };
        QDialog dialog(this);dialog.setObjectName("native-dependency-dialog");dialog.setWindowTitle("Objektabhängigkeiten: "+name);dialog.resize(720,460);
        auto* layout=new QVBoxLayout(&dialog);auto* intro=new QLabel(readable(kind)+": "+name,&dialog);intro->setTextFormat(Qt::PlainText);intro->setWordWrap(true);layout->addWidget(intro);
        auto* rows=new QTableWidget(dependencies.rows.size(),4,&dialog);rows->setObjectName("native-dependency-rows");rows->setHorizontalHeaderLabels({"Richtung","Objekttyp","Name","Befund"});rows->setEditTriggers(QAbstractItemView::NoEditTriggers);rows->setSelectionBehavior(QAbstractItemView::SelectRows);
        rows->horizontalHeader()->setSectionResizeMode(QHeaderView::ResizeToContents);rows->horizontalHeader()->setSectionResizeMode(2,QHeaderView::Stretch);layout->addWidget(rows,1);
        for(int i=0;i<dependencies.rows.size();++i) {
            const auto& row=dependencies.rows[i];const QStringList cells{row.direction,readable(row.kind),row.name,row.status};
            for(int j=0;j<cells.size();++j) rows->setItem(i,j,new QTableWidgetItem(cells[j]));
        }
        auto* status=new QLabel((dependencies.rows.isEmpty() ? QString("Keine direkten Verweise in den ausgewerteten Entwürfen gefunden.\n") : QString{})+(dependencies.selectedSourceUnknown ? QString("Die Datenquelle des gewählten Entwurfs konnte nicht eindeutig ausgewertet werden.\n") : QString{})+QString("%1 nicht ausgewertete native Entwürfe. VBA, Makros, importierte Entwürfe, Steuerelementausdrücke und indirekte Verweise werden nicht geprüft. Namen und gespeicherte Definitionen bleiben unverändert.").arg(dependencies.unexamined),&dialog);status->setObjectName("native-dependency-status");status->setTextFormat(Qt::PlainText);status->setWordWrap(true);layout->addWidget(status);
        auto* close=new QDialogButtonBox(QDialogButtonBox::Close,&dialog);connect(close,&QDialogButtonBox::rejected,&dialog,&QDialog::reject);layout->addWidget(close);
        dialog.exec();
    }catch(const std::exception& error) {messageError(this,QString::fromUtf8(error.what()));}
}

void MainWindow::openExplorerItem(QTreeWidgetItem* item, int) {
    if (!item || !hasProject()) return;
    const auto kind = item->data(0, Qt::UserRole).toString();
    const auto name = item->text(0);
    if (kind == "table") showTable(name);
    else if (kind == "query") openNavigatorQuery(name);
    else if (kind == "form") runForm(name);
    else if (kind == "report") runReport(name);
    else if (kind == "macro") editMacro(name);
    else if (kind == "module") editModule(name);
    else if (kind == "class") editClass(name);
    else if (kind == "access_artifact") showAccessArtifact(
        item->data(0, Qt::UserRole + 1).toInt());
}

void MainWindow::inspectAccess() {
    const auto path = QFileDialog::getOpenFileName(this, "Access-Datei auswählen", {},
                                                  "Microsoft Access (*.mdb *.accdb)");
    if (path.isEmpty()) return;
    AccessInspector dialog(path, db_, this);
    dialog.exec();
    refreshExplorer();
}

void MainWindow::inspectBridgeExport() {
    const auto directory = QFileDialog::getExistingDirectory(this, "Ordner mit Bridge-manifest.json auswählen");
    if (directory.isEmpty()) return;
    BridgeImporter dialog(directory, db_, this);
    dialog.exec();
    refreshExplorer();
}

void MainWindow::inspectConditionalReference() {
    if(!hasProject()||QApplication::activeModalWidget())return;
    const auto identity=db_.databaseName();const auto generation=property("la_project_generation");
    const auto check=[&]{
        if(!db_.isOpen()||db_.databaseName()!=identity||property("la_project_generation")!=generation)
            throw linaccess::VbaRuntimeError(3420,"Das Projekt hat sich geändert.");
    };
    try{
        QFileDialog chooser(this,"Access 2003 Formatierungsreferenz auswählen");
        chooser.setObjectName("native-conditional-reference-file");chooser.setOption(QFileDialog::DontUseNativeDialog);
        chooser.setNameFilter("Formatierungsreferenz (*.json)");chooser.setFileMode(QFileDialog::ExistingFile);
        chooser.setAcceptMode(QFileDialog::AcceptOpen);
        if(chooser.exec()!=QDialog::Accepted||chooser.selectedFiles().size()!=1)return;check();
        QFile file(chooser.selectedFiles().front());
        if(!file.open(QIODevice::ReadOnly)||file.size()<=0||file.size()>1024*1024)
            throw std::runtime_error("Ungültige oder zu große Formatierungsreferenz.");
        const auto evidence=file.read(1024*1024+1);
        if(evidence.isEmpty()||evidence.size()>1024*1024||!file.atEnd())throw std::runtime_error("Formatierungsreferenz konnte nicht vollständig gelesen werden.");
        if(QMessageBox::question(this,"Access 2003 Formatierungsreferenz",
            "Nur geprüfte, passende Regelmetadaten ergänzen? Originalquellen und Datensätze bleiben unverändert. Die Darstellung der Originalregeln ist noch nicht vollständig unterstützt.",
            QMessageBox::Yes|QMessageBox::No,QMessageBox::No)!=QMessageBox::Yes)return;
        check();const auto result=linaccess::nativeImportConditionalReference(db_,evidence);refreshExplorer();
        statusBar()->showMessage(result.supplemented?QString("%1 Objekte, %2 gelesene Regelgruppen. Die vorige Referenz wurde erhalten.").arg(result.objects).arg(result.observedControls):
            result.inserted?QString("%1 Objekte, %2 gelesene Regelgruppen als Metadaten ergänzt.").arg(result.objects).arg(result.observedControls):
            QString("Identische Formatierungsreferenz ist bereits vorhanden."),10000);
    }catch(const std::exception& error){messageError(this,QString("Formatierungsreferenz nicht übernommen: ")+QString::fromUtf8(error.what()));}
}

void MainWindow::showAccessArtifact(int id) {
    QSqlQuery query(db_);
    query.prepare("SELECT kind,name,status,format,detail,CASE WHEN kind='ace_attachments' THEN NULL ELSE source_bytes END FROM _la_access_artifacts WHERE id=?");
    query.addBindValue(id);
    if (!query.exec() || !query.next()) {
        messageError(this, "Quellobjekt nicht gefunden");
        return;
    }
    if(query.value(0).toString()=="ace_attachments") {
        query.finish();try {linaccess::showAceAttachmentViewer(this,linaccess::loadAceAttachmentArchive(db_,id));}
        catch(const std::exception& error) {messageError(this,QString::fromUtf8(error.what()));}return;
    }
    QDialog dialog(this);
    dialog.setObjectName("access-artifact-details");
    const auto artifactName=query.value(1).toString();
    dialog.setWindowTitle(query.value(0).toString() + ": " + artifactName);
    dialog.resize(850, 680);
    auto* outer = new QVBoxLayout(&dialog);
    const auto kind = query.value(0).toString();
    if(kind=="query") tagProjectObject(&dialog,this,db_,kind,artifactName);
    const auto status = query.value(2).toString();
    const auto format=query.value(3).toString();
    const auto detail=query.value(4).toString();
    const auto bytes=query.value(5).toByteArray();
    query.finish();
    outer->addWidget(new QLabel("Status: " + status
        + " | Format: " + format
        + " | Access-Layouts und vollständiges VBA sind NICHT kompatibel."));
    if (!detail.isEmpty()) outer->addWidget(new QLabel(detail));
    auto* source = new QPlainTextEdit(&dialog);
    source->setReadOnly(true);
    const int previewLimit=kind=="macro" ? 1024*1024 : 512*1024;
    source->setPlainText((kind == "vba" || format == "access-saveastext"
        ? linaccess::decodeVbaSource(bytes.left(previewLimit))
        : QString::fromUtf8(bytes.left(previewLimit)))
        + (bytes.size() > previewLimit ? "\n\n[Vorschau gekürzt; Originalbytes bleiben gespeichert]" : ""));
    outer->addWidget(source);
    if(kind=="macro") {
        auto* notice=new QLabel(&dialog);
        notice->setObjectName("imported-macro-status");
        notice->setTextFormat(Qt::PlainText);
        notice->setWordWrap(true);
        outer->addWidget(notice);
        auto* run=addButton(outer,"Importiertes Makro ausführen…");
        run->setObjectName("imported-macro-run");
        run->setAutoDefault(false);
        run->setEnabled(false);
        if(status!="source_only" || format!="access-saveastext" || bytes.isEmpty()) {
            notice->setText("Keine ausführbare Access-Makroquelle verfügbar.");
        } else try {
            checkImportedMacro(db_,artifactName,bytes);
            notice->setText("Prüfen Sie vor dem Start den Quelltext. Bei Makrogruppen startet das erste Teilmakro.");
            run->setEnabled(true);
        } catch(const linaccess::VbaRuntimeError& error) {
            notice->setText(QString("Makro nicht ausführbar (Fehler %1). %2").arg(error.number).arg(QString::fromUtf8(error.what())));
        }
        const auto generation=property("la_project_generation");
        const auto identity=db_.databaseName();
        bool confirmed=false;
        connect(run,&QPushButton::clicked,&dialog,[&] {
            QMessageBox prompt(QMessageBox::Warning,"Importiertes Makro ausführen",{},QMessageBox::Yes|QMessageBox::No,&dialog);
            prompt.setObjectName("imported-macro-confirm");
            prompt.setTextFormat(Qt::PlainText);
            prompt.setText("Das importierte Makro „"+artifactName+"“ kann Daten ändern oder löschen und weiteren Code ausführen. "
                           "Starten Sie es nur, wenn Sie der Quelle vertrauen. Jetzt ausführen?");
            prompt.setDefaultButton(QMessageBox::No);
            if(prompt.exec()!=QMessageBox::Yes) return;
            confirmed=true;
            dialog.accept();
        });
        if(dialog.exec()!=QDialog::Accepted || !confirmed) return;
        try {
            if(!db_.isOpen() || db_.databaseName()!=identity || property("la_project_generation")!=generation)
                throw linaccess::VbaRuntimeError(3420,"Das Projekt hat sich geändert.");
            checkImportedMacro(db_,artifactName,bytes);
            // Bind the runner's own catalog read to exactly what was shown.
            const QPointer<QSqlDriver> driver=db_.driver();
            const auto priorName=driver->property("la_reviewed_macro_name");
            const auto priorSource=driver->property("la_reviewed_macro_source");
            const auto restore=qScopeGuard([&] {
                if(!driver) return;
                driver->setProperty("la_reviewed_macro_name",priorName);
                driver->setProperty("la_reviewed_macro_source",priorSource);
            });
            driver->setProperty("la_reviewed_macro_name",artifactName);
            driver->setProperty("la_reviewed_macro_source",bytes);
            showMacroOutcome(this,artifactName,runProjectMacro(artifactName));
        } catch(const linaccess::VbaRuntimeError& error) {
            showMacroOutcome(this,artifactName,tableCommandFailure(error.number,QString::fromUtf8(error.what())));
        }
        return;
    }
    if (kind == "query" && status == "source_only" && !bytes.isEmpty()) {
        auto* execute = new QPushButton("Abfrage ausführen", &dialog);
        outer->addWidget(execute);
        const auto text = linaccess::decodeVbaSource(bytes).trimmed();
        connect(execute, &QPushButton::clicked, &dialog, [this, text, &dialog] {
            try {
                const auto plan = linaccess::compileAccessQuery(text);
                QMap<QString,QVariant> parameters;
                for (const auto& parameter : plan.parameters) {
                    bool accepted = false;
                    const auto value = QInputDialog::getText(&dialog,"Abfrageparameter",
                        parameter.name + " (" + parameter.type + ")",QLineEdit::Normal,{},&accepted);
                    if (!accepted) return;
                    parameters.insert(parameter.name.toCaseFolded(),value);
                }
                if (isSelect(plan.sql)) {
                    QDialog result(&dialog);
                    result.setWindowTitle("Abfrageergebnis");
                    result.resize(900,620);
                    auto* layout = new QVBoxLayout(&result);
                    auto* model = new linaccess::AccessQueryModel(&result);
                    model->execute(db_,text,parameters);
                    auto* table = new QTableView(&result);
                    table->setModel(model);
                    layout->addWidget(table);
                    result.exec();
                } else {
                    auto database = linaccess::makeDaoDatabase(db_);
                    const auto definition = database->member("CreateQueryDef",{
                        linaccess::VbaValue::string(""),linaccess::VbaValue::string(text.toUtf8().toStdString())});
                    for (auto it = parameters.cbegin(); it != parameters.cend(); ++it) {
                        const auto parameter = definition.object->member("Parameters",{linaccess::VbaValue::string(it.key().toUtf8().toStdString())});
                        parameter.object->assign("Value",linaccess::qtFieldValue(it.value()));
                    }
                    definition.object->member("Execute",{});
                    QMessageBox::information(&dialog,"Abfrage ausgeführt","Die Projektkopie wurde aktualisiert.");
                }
            } catch (const std::exception& error) {
                messageError(&dialog,QString::fromUtf8(error.what()));
            }
        });
    }

    if (kind == "report" && status == "source_only" && !bytes.isEmpty()) {
        auto* open = new QPushButton("Access-Bericht öffnen (Layoutansicht)", &dialog);
        outer->addWidget(open);
        const auto name = artifactName;
        connect(open, &QPushButton::clicked, &dialog, [this, name, bytes, &dialog] {
            try {
                QSqlQuery vba(db_);
                vba.prepare("SELECT source_bytes FROM _la_access_artifacts WHERE kind='vba' AND name=? ORDER BY id DESC LIMIT 1");
                vba.addBindValue("Report_" + name);
                const auto module = vba.exec() && vba.next() ? vba.value(0).toByteArray() : QByteArray{};
                vba.finish(); dialog.accept();
                (void)AccessFormPreview::showDocument(linaccess::AccessDocumentKind::Report,name,bytes,module,db_,this);
            } catch(const std::exception& error) { messageError(this,QString::fromUtf8(error.what())); }
        });
    }
    if (kind == "form" && status == "source_only" && !bytes.isEmpty()) {
        const auto formName = artifactName;
        auto* open = new QPushButton("Access-Formular öffnen (Originalanordnung soweit unterstützt)", &dialog);
        outer->addWidget(open);
        connect(open, &QPushButton::clicked, &dialog, [this, formName, bytes, &dialog] {
            try {
                QSqlQuery vba(db_);
                vba.prepare("SELECT source_bytes FROM _la_access_artifacts WHERE kind='vba' "
                            "AND name=? ORDER BY id DESC LIMIT 1");
                vba.addBindValue("Form_" + formName);
                const auto module = vba.exec() && vba.next() ? vba.value(0).toByteArray() : QByteArray{};
                vba.finish(); dialog.accept();
                (void)AccessFormPreview::showDocument(linaccess::AccessDocumentKind::Form,formName,bytes,module,db_,this);
            } catch(const std::exception& error) { messageError(this,QString::fromUtf8(error.what())); }
        });
        auto* convert = new QPushButton("Als natives Formular übernehmen (Teilkonvertierung)", &dialog);
        outer->addWidget(convert);
        connect(convert, &QPushButton::clicked, &dialog,
                [this, &dialog, formName, bytes, id] {
            const auto draft = linaccess::parseAccessFormText(linaccess::decodeVbaSource(bytes));
            if (draft.recordSource.isEmpty()) {
                messageError(this, "Die Access-Formularquelle hat keine einfache Datenquelle (RecordSource).");
                return;
            }
            if (!tableNames().contains(draft.recordSource, Qt::CaseInsensitive)) {
                messageError(this, "Formular nicht konvertierbar: Die Datenquelle '"
                    + draft.recordSource + "' fehlt im LinAccess-Projekt. "
                      "Die benötigte Access-Tabelle erst separat importieren. "
                      "Für Abfragequellen das native Access-Formular öffnen.");
                return;
            }
            QSqlQuery existing(db_);
            existing.prepare("SELECT 1 FROM main._la_objects WHERE kind='form' AND name=?");
            existing.addBindValue(formName);
            if (!existing.exec()) { messageError(this, existing.lastError().text()); return; }
            if (existing.next()) {
                messageError(this, "Ein natives Formular mit diesem Namen existiert bereits. "
                                   "Es wird nicht überschrieben.");
                return;
            }

            QSqlQuery schema(db_);
            if (!schema.exec("PRAGMA table_info(" + quoteSql(draft.recordSource) + ")")) {
                messageError(this, schema.lastError().text());
                return;
            }
            QStringList available;
            while (schema.next()) available << schema.value(1).toString();
            QJsonArray chosen;
            for (const auto& sourceField : draft.controlSources) {
                for (const auto& column : available) {
                    if (column.compare(sourceField, Qt::CaseInsensitive) == 0
                        && !chosen.contains(column)) {
                        chosen.append(column);
                        break;
                    }
                }
            }
            if (chosen.isEmpty()) {
                messageError(this, "Keine in der SQLite-Tabelle vorhandenen Formularfelder gefunden.");
                return;
            }
            QSqlQuery vb(db_);
            vb.prepare("SELECT source_bytes FROM _la_access_artifacts "
                       "WHERE kind='vba' AND status='source_only' AND name=? "
                       "ORDER BY id DESC LIMIT 1");
            vb.addBindValue("Form_" + formName);
            if (!vb.exec()) { messageError(this, vb.lastError().text()); return; }
            const QByteArray originalVba = vb.next() ? vb.value(0).toByteArray() : QByteArray{};
            const QJsonObject converted = {
                {"table", draft.recordSource},
                {"fields", chosen},
                {"vba", linaccess::decodeVbaSource(originalVba)},
                {"original_vba_base64", QString::fromLatin1(originalVba.toBase64())},
                {"language", "vba_subset_experimental"},
                {"source_form_artifact_id", id},
                {"import_status", "partial_native_form"}
            };
            if (!saveObject("form", formName, converted)) return;
            QMessageBox::information(&dialog, "Formular teilkonvertiert",
                "Ein natives LinAccess-Formular mit " + QString::number(chosen.size())
                + " tatsächlich vorhandenen Tabellenfeldern wurde erstellt. "
                  "Die Originalgeometrie, Unterformulare, Kombinationslisten und "
                  "nicht vorhandene Felder werden NICHT rekonstruiert. "
                + (originalVba.isEmpty() ? "Kein passendes VBA-Modul vorhanden."
                                         : "Das originale VBA-Modul wurde zur eingeschränkten Laufzeit übernommen."));
            dialog.accept();
        });
    }
    if (kind == "vba" && status == "source_only" && !bytes.isEmpty()) {
        const auto text = linaccess::decodeVbaSource(bytes);
        const auto analysis = linaccess::analyzeVba(text.toUtf8().toStdString());
        auto* procedures = new QComboBox(&dialog);
        for (const auto& procedure : analysis.procedures)
            procedures->addItem(QString::fromStdString(procedure.kind) + " "
                + QString::fromStdString(procedure.name), QString::fromStdString(linaccess::vbaProcedureExecutionName(procedure)));
        auto* run = new QPushButton("VBA-Prozedur ausführen (eingeschränkte Laufzeit)", &dialog);
        run->setEnabled(!analysis.procedures.empty() && bytes.size() <= 1024 * 1024);
        outer->addWidget(procedures);
        outer->addWidget(run);
        auto* runtimeResult = new QLabel(&dialog);
        runtimeResult->setWordWrap(true);
        outer->addWidget(runtimeResult);
        connect(run, &QPushButton::clicked, &dialog, [this, &dialog, text, procedures, runtimeResult] {
            class ModuleHost final : public linaccess::VbaHost {
            public:
                ModuleHost(QWidget* dialog, QSqlDatabase database)
                    : dialog_(dialog), database_(std::move(database)) {}
                std::shared_ptr<linaccess::VbaObject> errorObject() override {return linaccess::projectVbaErrorObject(database_);}
                std::shared_ptr<linaccess::VbaRandomState> randomState() override {return linaccess::projectVbaRandomState(database_);}
                linaccess::VbaEnumAliases projectEnumAliases() override {return linaccess::projectVbaEnumAliases(database_);}
                std::optional<std::string> field(std::string_view) override {
                    throw std::runtime_error("Me! benötigt einen geöffneten Formularkontext");
                }
                void setField(std::string_view, std::optional<std::string>) override {
                    throw std::runtime_error("Kein Formularkontext für Me! vorhanden");
                }
                void message(std::string_view value) override {
                    QMessageBox::information(dialog_, "VBA MsgBox",
                        QString::fromUtf8(value.data(), static_cast<qsizetype>(value.size())));
                }
                void executionObserved(std::string_view source,std::string_view procedure,const linaccess::VbaExecutionResult& result,bool stopped) override {linaccess::recordVbaObservation(database_,source,procedure,result,stopped,"imported_module");}
                void quitApplication() override { AccessFormPreview::quitApplication(); }
                void saveRecord() override {
                    throw std::runtime_error("DoCmd benötigt einen geöffneten Formularkontext");
                }
                std::string mapStringCase(std::string_view text,bool upper) override {return linaccess::accessMappedCase(text,upper);}
                linaccess::VbaValue calendarName(bool month,int number,bool abbreviated,int firstDay) override {return linaccess::accessCalendarName(month,number,abbreviated,firstDay);}
                linaccess::VbaValue formatValue(const linaccess::VbaValue& value,std::string_view mask,bool stringResult,int firstDay,int firstWeek) override {
                    return linaccess::formatAccessValue(value,mask,stringResult,firstDay,firstWeek);
                }
                std::shared_ptr<linaccess::VbaObject> currentDatabase() override { return linaccess::makeDaoDatabase(database_); }
                void executeSql(std::string_view sql) override {
                    auto database = linaccess::makeDaoDatabase(database_);
                    (void)database->member("Execute",{linaccess::VbaValue::string(std::string(sql))});
                }
            private:
                QWidget* dialog_;
                QSqlDatabase database_;
            } host(&dialog, db_);
            const auto result = linaccess::executeVbaProcedure(
                text.toUtf8().toStdString(), procedures->currentData().toString().toUtf8().toStdString(), host);
            if (result.status == linaccess::VbaExecutionStatus::Completed)
                runtimeResult->setText("Prozedur ausgeführt (eingeschränkte VBA-Teilmenge)."
                    + (result.returnValue ? " Rückgabewert: "
                        + QString::fromUtf8(result.returnValue->data(), result.returnValue->size()) : ""));
            else runtimeResult->setText("Nicht ausgeführt / Fehler bei Zeile "
                + QString::number(result.line) + ": " + QString::fromStdString(result.explanation));
        });
    }
    dialog.exec();
}

void MainWindow::newTable() {
    if (!hasProject()) return;
    QDialog dialog(this); dialog.setObjectName("native-table-designer");
    dialog.setWindowTitle("Neue Tabelle"); dialog.resize(1020,480);
    auto* outer=new QVBoxLayout(&dialog);
    auto* name=new QLineEdit(&dialog); name->setObjectName("native-table-name"); name->setPlaceholderText("Tabellenname"); outer->addWidget(name);
    outer->addWidget(new QLabel("Felder",&dialog));
    auto* automaticKey=new QCheckBox("AutoWert-Primärschlüssel id anlegen",&dialog);automaticKey->setObjectName("native-table-automatic-key");automaticKey->setChecked(true);outer->addWidget(automaticKey);
    auto* grid=new QTableWidget(0,8,&dialog); grid->setObjectName("native-table-fields");
    grid->setHorizontalHeaderLabels({"Feldname","Datentyp","Pflichtfeld (ja/nein)","Standardwert (optional)","Textgröße (1–255)","Leere Zeichenfolge zulassen","Präzision (1–28)","Dezimalstellen"});
    grid->horizontalHeader()->setSectionResizeMode(QHeaderView::Stretch); outer->addWidget(grid);
    outer->addWidget(new QLabel("TEXT: bis 255 Zeichen; MEMO: längerer Text; DECIMAL: exakte Präzision und Dezimalstellen.",&dialog));
    outer->addWidget(new QLabel("Standardwerte: Literal, optional mit =; Datum auch #ISO-Datum#, Date(), Now() oder Time().",&dialog));
    const auto addRow=[grid] {
        const int row=grid->rowCount(); grid->insertRow(row);
        grid->setItem(row,0,new QTableWidgetItem());
        auto* type=new QComboBox(grid); type->addItems({"TEXT","MEMO","BYTE","SMALLINT","INTEGER","CURRENCY","SINGLE","REAL","DATE","BOOLEAN","BLOB","DECIMAL"}); type->setItemData(type->findText("CURRENCY"),"Vier Nachkommastellen; unterstützte Beträge von −549.755.813.887,9999 bis +549.755.813.887,9999.",Qt::ToolTipRole); grid->setCellWidget(row,1,type);
        grid->setItem(row,2,new QTableWidgetItem("nein")); grid->setItem(row,3,new QTableWidgetItem());
        auto* allowZero=new QCheckBox(grid);allowZero->setChecked(true);grid->setCellWidget(row,5,allowZero);
        auto* size=new QTableWidgetItem("255");grid->setItem(row,4,size);
        auto* precision=new QTableWidgetItem("18");auto* scale=new QTableWidgetItem("0");
        precision->setFlags(Qt::ItemFlags{});scale->setFlags(Qt::ItemFlags{});
        grid->setItem(row,6,precision);grid->setItem(row,7,scale);
        connect(type,&QComboBox::currentTextChanged,grid,[size,allowZero,precision,scale](const QString& value) {
            const auto editable=Qt::ItemIsEnabled|Qt::ItemIsSelectable|Qt::ItemIsEditable;
            allowZero->setEnabled(value=="TEXT" || value=="MEMO");size->setFlags(value=="TEXT" ? editable : Qt::ItemFlags{});
            const auto decimal=value=="DECIMAL"?editable:Qt::ItemFlags{};precision->setFlags(decimal);scale->setFlags(decimal);
        });
    };
    auto* plus=addButton(outer,"+ Feld"); plus->setObjectName("native-table-add-field"); connect(plus,&QPushButton::clicked,&dialog,addRow); addRow();
    auto* buttons=new QDialogButtonBox(QDialogButtonBox::Save|QDialogButtonBox::Cancel,&dialog); outer->addWidget(buttons);
    connect(buttons,&QDialogButtonBox::rejected,&dialog,&QDialog::reject);
    connect(buttons,&QDialogButtonBox::accepted,&dialog,[&] {
        const auto tableName=name->text().trimmed();
        if(tableName.isEmpty() || tableName.startsWith("_la_",Qt::CaseInsensitive) || tableName.startsWith("sqlite_",Qt::CaseInsensitive)) {
            messageError(&dialog,"Ungültiger/reservierter Tabellenname"); return;
        }
        struct FieldSpec {QString name,type,defaultValue;bool required;int size;bool allowZero;int precision{},scale{};};QVector<FieldSpec> fields;std::set<QString> seen;if(automaticKey->isChecked()) seen.insert("id");
        for(int row=0;row<grid->rowCount();++row) {
            const auto field=grid->item(row,0)->text().trimmed(); if(field.isEmpty()) continue;
            if(field.startsWith("_la_",Qt::CaseInsensitive) || seen.contains(field.toCaseFolded())) {
                messageError(&dialog,"Reservierter oder doppelter Feldname: "+field); return;
            }
            seen.insert(field.toCaseFolded());
            const auto type=qobject_cast<QComboBox*>(grid->cellWidget(row,1))->currentText();
            int size=0;
            if(type=="TEXT") {bool valid=false;size=grid->item(row,4)->text().trimmed().toInt(&valid);if(!valid || size<1 || size>255) {messageError(&dialog,"Für Textfelder eine Feldgröße von 1 bis 255 eingeben.");return;}}
            const auto required=grid->item(row,2)->text().trimmed().toLower();
            if(required!="ja" && required!="nein" && !required.isEmpty()) { messageError(&dialog,"Pflichtfeld muss ja oder nein sein"); return; }
            const auto token=grid->item(row,3)->text().trimmed();
            if(type=="DECIMAL"){
                bool validPrecision=false,validScale=false;const auto precision=grid->item(row,6)->text().trimmed().toInt(&validPrecision),scale=grid->item(row,7)->text().trimmed().toInt(&validScale);
                if(!validPrecision||!validScale||precision<1||precision>28||scale<0||scale>precision){
                    messageError(&dialog,"DECIMAL: Präzision 1 bis 28, Dezimalstellen 0 bis Präzision.");return;
                }
                // Validate and encode the original literal in the internal
                // designer helper, not via a floating SQLite SELECT result.
                fields.append({field,type,token,required=="ja",0,false,precision,scale});continue;
            }
            QString defaultSql;bool authoredDate=false;
            if(type=="DATE" && linaccess::nativeDateDefaultSql(token)) {defaultSql=" DEFAULT "+token;authoredDate=true;}
            else if(!token.isEmpty()) {
                std::optional<QString> literal;try {if(type=="DATE") {literal=linaccess::nativeDateLiteralSql(token);authoredDate=literal.has_value();}if(!literal) literal=linaccess::accessLiteralDefaultSql(token);}catch(const linaccess::VbaRuntimeError&) {messageError(&dialog,"Datum-Standardwert als gültiges ISO- oder US-Datum eingeben, etwa #2026-11-08# oder #11/8/2026#.");return;}
                if(!literal || token.size()>255) { messageError(&dialog,"Standardwert: Literal mit höchstens 255 Zeichen eingeben; allgemeine Ausdrücke sind noch nicht unterstützt."); return; }
                QSqlQuery value(db_);
                if(!value.exec("SELECT "+*literal) || !value.next()) { messageError(&dialog,"Standardwert konnte nicht gelesen werden."); return; }
                const auto scalar=value.value(0); defaultSql=*literal;
                if(!scalar.isNull()) {
                    const auto kind=scalar.metaType().id(); const bool numeric=kind==QMetaType::Int || kind==QMetaType::LongLong || kind==QMetaType::Double;
                    if((type=="TEXT" || type=="MEMO") && kind!=QMetaType::QString) { messageError(&dialog,"Text-Standardwert in Anführungszeichen eingeben."); return; }
                    if(type=="TEXT" && scalar.toString().size()>size) {messageError(&dialog,"Text-Standardwert überschreitet die gewählte Feldgröße.");return;}
                    if(type=="INTEGER" || type=="SMALLINT" || type=="BYTE") {
                        if(!numeric || (kind==QMetaType::Double && (std::floor(scalar.toDouble())!=scalar.toDouble() || std::abs(scalar.toDouble())>9007199254740991.0))) {
                            messageError(&dialog,"Ganzzahligen Standardwert eingeben."); return;
                        }
                        try {(void)linaccess::qtFieldValue(scalar,type=="INTEGER" ? "INTEGER4" : type=="SMALLINT" ? "INTEGER2" : "INTEGER1");}
                        catch(const linaccess::VbaRuntimeError&) {messageError(&dialog,"Standardwert liegt außerhalb des gewählten Ganzzahltyps.");return;}
                        defaultSql=QString::number(scalar.toLongLong());
                    }
                    if((type=="SINGLE" || type=="REAL" || type=="CURRENCY") && !numeric) { messageError(&dialog,"Numerischen Standardwert eingeben."); return; }
                    if(type=="SINGLE") {try {(void)linaccess::sqlFieldValue(linaccess::qtFieldValue(scalar,{}),"SINGLE_REAL");}catch(const linaccess::VbaRuntimeError&) {messageError(&dialog,"Standardwert liegt außerhalb des unterstützten Single-Bereichs.");return;}}
                    if(type=="BOOLEAN") {
                        if(!numeric) { messageError(&dialog,"Boolean-Standardwert als True, False oder Zahl eingeben."); return; }
                        defaultSql=scalar.toDouble()==0 ? "0" : "-1";
                    }
                    if(type=="DATE") {
                        try { (void)linaccess::qtFieldValue(scalar,"DATE"); }
                        catch(const linaccess::VbaRuntimeError&) { messageError(&dialog,"Datum-Standardwert als gültigen ISO-Text in Anführungszeichen eingeben."); return; }
                    }
                    if(type=="BLOB") { messageError(&dialog,"Binärfelder unterstützen hier nur Null als Standardwert."); return; }
                }
                defaultSql=" DEFAULT "+defaultSql;
            }
            fields.append({field,type,authoredDate?token:defaultSql.isEmpty() ? QString{} : defaultSql.mid(9),required=="ja",size,qobject_cast<QCheckBox*>(grid->cellWidget(row,5))->isChecked()});
        }
        if(fields.isEmpty() && !automaticKey->isChecked()) { messageError(&dialog,"Mindestens ein Feld anlegen"); return; }
        try {
            using linaccess::VbaValue;
            auto database=linaccess::makeDaoDatabase(db_);
            auto table=database->member("CreateTableDef",{VbaValue::string(tableName.toStdString())}).object;
            auto catalog=table->member("Fields",{}).object;
            if(automaticKey->isChecked()) {
                auto id=table->member("CreateField",{VbaValue::string("id"),VbaValue::integer(4)}).object;
                id->assign("Attributes",VbaValue::longInteger(16));catalog->member("Append",{VbaValue::reference(id)});
            }
            for(const auto& spec:fields) {
                if(spec.type=="DECIMAL"){linaccess::appendDesignerDecimalField(table,spec.name,spec.precision,spec.scale,spec.required,spec.defaultValue);continue;}
                const int type=spec.type=="TEXT" ? 10 : spec.type=="MEMO" ? 12 : spec.type=="BYTE" ? 2 : spec.type=="SMALLINT" ? 3 : spec.type=="INTEGER" ? 4 : spec.type=="CURRENCY" ? 5 : spec.type=="SINGLE" ? 6 : spec.type=="REAL" ? 7 : spec.type=="DATE" ? 8 : spec.type=="BOOLEAN" ? 1 : 11;
                auto field=table->member("CreateField",{VbaValue::string(spec.name.toStdString()),VbaValue::integer(static_cast<std::int16_t>(type)),VbaValue::longInteger(spec.size)}).object;
                field->assign("Required",VbaValue::logical(spec.required));if(type==10 || type==12) field->assign("AllowZeroLength",VbaValue::logical(spec.allowZero));
                if(!spec.defaultValue.isEmpty()) field->assign("DefaultValue",VbaValue::string(spec.defaultValue.toStdString()));
                catalog->member("Append",{VbaValue::reference(field)});
            }
            if(automaticKey->isChecked()) {
                auto primary=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;primary->assign("Primary",VbaValue::logical(true));
                primary->member("Fields",{}).object->member("Append",{primary->member("CreateField",{VbaValue::string("id")})});
                table->member("Indexes",{}).object->member("Append",{VbaValue::reference(primary)});
            }
            database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
        } catch(const std::exception& error) {
            messageError(&dialog,QString::fromUtf8(error.what()));return;
        }
        dialog.accept();
    });
    if(dialog.exec()!=QDialog::Accepted) return;
    refreshExplorer();
}

int MainWindow::showTable(const QString& name,bool readOnly,bool interactive,const QString& queryName,const QString& querySource) {
    if(!db_.isOpen() || QApplication::activeModalWidget()) return 2046;
    std::optional<qint64> aceArchive;
    try {aceArchive=linaccess::aceAttachmentTableArchive(db_,name);}
    catch(const std::exception& error) {if(interactive) messageError(this,QString::fromUtf8(error.what()));return 3251;}
    if(aceArchive) readOnly=true;
    if(auto* existing=queryName.isEmpty() ? findOpenTable(name) : findOpenQuery(queryName)) {
        if(!interactive) for(auto* candidate:existing->findChildren<QTableView*>()) if(auto* view=dynamic_cast<linaccess::AccessTableView*>(candidate)) {
            const auto* model=qobject_cast<linaccess::AccessTableModel*>(view->model());
            if(model && model->isReadOnly()!=readOnly) return 3251;
        }
        return activateDataPage(existing) ? 0 : 2501;
    }
    if(!readOnly) for(int i=0;i<tabs_->count();++i) {
        for(auto* candidate:tabs_->widget(i)->findChildren<linaccess::AccessTableModel*>())
            if(!candidate->isReadOnly() && candidate->tableName().compare(name,Qt::CaseInsensitive)==0) return 3251;
    }
    const QPointer<MainWindow> self=this;
    const auto database=db_; const auto identity=db_.databaseName(); const auto generation=property("la_project_generation").toULongLong();
    const auto alive=[self,identity,generation] { return self && self->db_.isOpen() && self->db_.databaseName()==identity && self->property("la_project_generation").toULongLong()==generation; };
    if(!finishActiveDataEditors() || !alive() || !AccessFormPreview::activateProjectDocument(database,this,nullptr) || !alive()) return 2501;
    if(!readOnly) for(int i=0;i<tabs_->count();++i) {
        for(auto* candidate:tabs_->widget(i)->findChildren<linaccess::AccessTableModel*>())
            if(!candidate->isReadOnly() && candidate->tableName().compare(name,Qt::CaseInsensitive)==0) return 3251;
    }
    QString sourceSchema,sourceFilter;QVector<QPair<int,Qt::SortOrder>> sourceSort;QVector<linaccess::AccessQueryColumn> sourceProjection;bool joinedQuery=false;
    if(!queryName.isEmpty()) {
        try {
            bool owned=false;QString canonical;
            if(linaccess::accessQuerySource(database,queryName,&canonical,&owned)!=querySource) return 3420;
            if(checkedEditableGridSource(database,querySource,owned,&sourceFilter,&sourceSort,&sourceProjection,&joinedQuery)!=name) return 3251;
            sourceSchema=editableSourceSchema(database,name);
        } catch(const linaccess::VbaRuntimeError&) { return 3251; }
    }
    auto ownedPage=std::make_unique<QWidget>(); auto* page=ownedPage.get();
    tagProjectObject(page,this,database,queryName.isEmpty() ? "table" : "query",queryName.isEmpty() ? name : queryName);
    if(!queryName.isEmpty()) {
        page->setProperty("la_editable_query",true); page->setProperty("la_query_data_mode",1);
        page->setProperty("la_editable_query_source",querySource);
        page->setProperty("la_editable_query_schema",sourceSchema);
        page->setProperty("la_joined_editable_query",joinedQuery);
        bool completeJoined=joinedQuery&&sourceProjection.size()==database.record(name).count()&&!sourceProjection.isEmpty();
        for(int i=0;completeJoined&&i<sourceProjection.size();++i)completeJoined=sourceProjection[i].column==i&&sourceProjection[i].alias.isEmpty();
        page->setProperty("la_joined_query_overlay",completeJoined);
    }
    page->setProperty("la_project_object_scope","tab");
    auto* outer = new QVBoxLayout(page);
    outer->addWidget(new QLabel((queryName.isEmpty() ? "Tabelle: " + name : "Abfrage: " + queryName) + (readOnly ? " — Schreibgeschützt" : joinedQuery ? " — Vorhandene Treffer bearbeiten; mit 'Speichern' festschreiben" : " — Zelländerungen mit 'Speichern' festschreiben")));
    installDatasheetFilter(page,outer);
    if(joinedQuery&&!page->property("la_joined_query_overlay").toBool())if(auto* filter=page->findChild<QPushButton*>("native-datasheet-filter-open"))filter->setEnabled(false);
    auto* actions = new QHBoxLayout();
    auto* add = addButton(actions, "+ Datensatz");
    auto* remove = addButton(actions, "Datensatz löschen");
    auto* save = addButton(actions, "Speichern");
    auto* discard = addButton(actions, "Verwerfen");
    for(auto* button:{add,remove,save,discard}) button->setEnabled(!readOnly);
    if(joinedQuery){add->setEnabled(false);remove->setEnabled(false);}
    outer->addLayout(actions);
    auto* model = new linaccess::AccessTableModel(page, database);
    connect(model,&linaccess::AccessTableModel::editRejected,page,[self](int number,const QString& message) { if(self) self->statusBar()->showMessage(message+" ("+QString::number(number)+")",10000); });
    connect(model,&QAbstractItemModel::dataChanged,page,[self] { if(self) self->statusBar()->clearMessage(); });
    model->setTable(name);
    page->setProperty("la_datasheet_base_filter",sourceFilter);
    if(joinedQuery) {
        model->setEditStrategy(QSqlTableModel::OnManualSubmit);
        if(!model->setJoinedWriteSource(querySource))return 3251;
    } else if(!sourceFilter.isEmpty()) model->setFilter(sourceFilter);
    if(!sourceSort.isEmpty() && !model->setSourceSort(sourceSort)) return 3251;
    model->setEditStrategy(QSqlTableModel::OnManualSubmit);
    (void)model->setReadOnly(readOnly);
    bool selected=false;
    {
        const auto key=queryName.toCaseFolded();
        if(!key.isEmpty()) { if(executingQueries_.contains(key)) return 3251; executingQueries_.insert(key); }
        ++queryExecutionDepth_;
        const auto finished=qScopeGuard([self,key] { if(self) { if(!key.isEmpty()) self->executingQueries_.remove(key); --self->queryExecutionDepth_; } });
        selected=model->select();
    }
    if(!alive()) return 2501;
    if(!selected) {
        const auto problem=model->lastError();
        bool valid=false; const int code=problem.nativeErrorCode().toInt(&valid);
        if(interactive) messageError(this,problem.text());
        return problem.driverText()=="LinAccess" && valid ? code : 3146;
    }
    auto* table = new linaccess::AccessTableView(page);
    if(!queryName.isEmpty()) table->setObjectName("native-editable-query-view");
    table->installEventFilter(this);
    table->setModel(model);
    table->setItemDelegate(new linaccess::AccessTableDelegate(table));
    if(!sourceProjection.isEmpty()) {
        const auto applyProjection=[view=QPointer<linaccess::AccessTableView>(table),sourceModel=QPointer<linaccess::AccessTableModel>(model),sourceProjection] {
            if(!view || !sourceModel) return;
            QSet<int> selected;QMap<int,QString> aliases;bool reordered=false;int previous=-1;
            for(int visual=0;visual<sourceProjection.size();++visual) {const auto& field=sourceProjection[visual];if(field.column<0 || field.column>=sourceModel->columnCount()) return;selected.insert(field.column);if(!field.alias.isEmpty()) aliases.insert(field.column,field.alias);reordered|=field.column<previous;previous=field.column;view->horizontalHeader()->moveSection(view->horizontalHeader()->visualIndex(field.column),visual);}
            for(int column=0;column<sourceModel->columnCount();++column) view->setColumnHidden(column,!selected.contains(column));
            (void)sourceModel->setQueryColumnAliases(aliases);
            view->setProperty("la_projected_query_reordered",reordered);view->setProperty("la_projected_query",selected.size()!=sourceModel->columnCount() || reordered || !aliases.isEmpty());
        };
        applyProjection();connect(model,&QAbstractItemModel::modelReset,table,applyProjection);
    }

    table->setRecordNavigationHandler([self=QPointer<MainWindow>(this),page=QPointer<QWidget>(page),table=QPointer<linaccess::AccessTableView>(table),model=QPointer<linaccess::AccessTableModel>(model)](linaccess::AccessTableView::RecordMove action,int distance) {
        if(!self || !page || !table || !model) return false;
        if(self->tabs_->indexOf(page)<0) return model->rejectEdit(2501,"Das Datenblatt ist nicht mehr geöffnet.");
        if(!table->finishEditing() || !self || !page || !table || !model) return false;
        if(!self->activateDataPage(page)) return model ? model->rejectEdit(2501,"Datensatzwechsel wurde bei der Aktivierung abgebrochen.") : false;
        if(!self || !page || !table || !model) return false;
        const auto result=self->navigateTableDocument({},static_cast<int>(action),distance,false);
        if(!self || !page || !table || !model) return false;
        if(!result.value("handled").toBool()) return model->rejectEdit(2046,"Datensatzwechsel ist nicht verfügbar.");
        if(const int error=result.value("error").toInt()) return model->rejectEdit(error,result.value("description").toString());
        return true;
    });
    table->setContextMenuExtension([self=QPointer<MainWindow>(this),page=QPointer<QWidget>(page),table=QPointer<linaccess::AccessTableView>(table),model=QPointer<linaccess::AccessTableModel>(model)](QMenu& menu) {
        using namespace linaccess;
        if(!self||!page||!table||!model||!nativeDataFilterReady(page)||nativeDataSelectionFilter(page,false).isEmpty())return;
        const bool editable=page->property("la_editable_query").toBool();
        if(!editable&&page->property("la_project_object_kind").toString()!="table")return;
        std::optional<NativeQueryCriteriaProof> proof;
        if(editable)try{proof=nativeEditableQueryCriteriaProof(self->db_,page,table,model);}catch(const std::exception&){return;}
        const auto cell=table->currentIndex();const auto field=model->record(cell.row()).fieldName(cell.column());const auto daoType=nativeCriteriaDaoType(model->fieldSqlType(cell.column()).toUpper());if(!daoType)return;
        const auto name=model->tableName(),database=self->db_.databaseName(),connection=self->db_.connectionName();const auto generation=self->property("la_project_generation");
        const auto schema=[self,name]()->QVariantMap{if(!self||!self->db_.isOpen())return {};try{QSqlQuery q(self->db_);if(!q.exec("PRAGMA main.schema_version")||!q.next())return {};return {{"schema",editableSourceSchema(self->db_,name)},{"version",q.value(0)}};}catch(const std::exception&){return {};}};
        const auto initialSchema=schema();if(initialSchema.isEmpty())return;
        const auto snapshot=[self,page,table,model,name,database,connection,generation,schema,initialSchema,field,proof]() -> QVariantMap {
            if(!self||!page||!table||!model||self->activeDataPage_!=page||self->tabs_->currentWidget()!=page||table->model()!=model||activePreviewDocument()||!AccessFormPreview::databaseWindowActive(self)||
               !self->db_.isOpen()||self->db_.databaseName()!=database||self->db_.connectionName()!=connection||self->property("la_project_generation")!=generation||model->tableName()!=name||
               !nativeDataFilterReady(page)||schema()!=initialSchema||nativeDataSelectionFilter(page,false).isEmpty())return {};
            if(proof)try{if(nativeEditableQueryCriteriaProof(self->db_,page,table,model)!=*proof)return {};}catch(const std::exception&){return {};}
            const auto cell=table->currentIndex();const auto record=model->record(cell.row());if(record.fieldName(cell.column())!=field)return {};
            QVariantList raw;for(int i=0;i<record.count();++i)raw.append(model->QSqlTableModel::data(model->index(cell.row(),i),Qt::EditRole));
            return {{"row",cell.row()},{"column",cell.column()},{"values",raw},{"filter",page->property("la_datasheet_filter")}};
        };
        auto recorded=std::make_shared<QVariantMap>(snapshot());if(recorded->isEmpty())return;
        auto anchor=std::make_shared<QPersistentModelIndex>(cell);const QPointer<QMenu> popup=&menu;
        const auto valid=[snapshot,recorded,anchor,table]{return table&&anchor->isValid()&&table->currentIndex()==*anchor&&snapshot()==*recorded;};
        menu.addSeparator();
        for(const auto& item:QVector<QPair<int,QString>>{{208,"Auswahlbasierter Filter"},{277,"Auswahlausschließender Filter"},{144,"Filter/Sortierung entfernen"}}) {
            if(editable&&item.first==144)continue;
            auto* action=menu.addAction(item.second);action->setObjectName("datasheet-context-filter-"+QString::number(item.first));action->setEnabled(canRunNativeDataFilterCommand(page,item.first));
            QObject::connect(action,&QAction::triggered,&menu,[self,valid,code=item.first]{if(self&&valid()){const auto r=self->dispatchTableCommand(code);if(r.value("error").toInt())self->statusBar()->showMessage(r.value("description").toString(),10000);}});
        }
        auto* entry=new QWidgetAction(&menu);auto* row=new QWidget(&menu);auto* layout=new QHBoxLayout(row);layout->setContentsMargins(8,3,8,3);auto* label=new QLabel("Filtern nach:",row);auto* input=new NativeFilterForInput(row);input->setObjectName("native-table-filter-for-input");input->setAccessibleName("Filtern nach");input->setMaxLength(8192);label->setBuddy(input);layout->addWidget(label);layout->addWidget(input);entry->setDefaultWidget(row);menu.addAction(entry);
        const QPointer<NativeFilterForInput> expression=input;
        input->submit=[self,page,table,model,valid,snapshot,recorded,anchor,popup,expression,field,daoType](bool close) {
            if(!self||!popup||!expression)return;if(!valid()){popup->close();return;}
            try {
                const auto term=QString::fromStdString(nativeBuildCriteria({VbaValue::string(field.toStdString()),VbaValue::integer(daoType),VbaValue::string(expression->text().toStdString())}).asText());
                const auto prior=recorded->value("filter").toString();const auto proposed=prior.trimmed().isEmpty()?term:"("+prior+") AND ("+term+")";
                if(proposed.size()>32768)throw VbaRuntimeError(3251,"Filter criteria too large");
                const int column=recorded->value("column").toInt();const auto result=self->filterDatasheetInternal(proposed,false,{});
                if(!self||!popup||!expression||!model||!table||!page)return;
                if(const auto error=result.value("error").toInt())throw VbaRuntimeError(error,result.value("description").toString().toStdString());
                if(table->currentIndex().isValid()&&column>=0&&column<model->columnCount()&&!table->isColumnHidden(column))table->setCurrentIndex(model->index(table->currentIndex().row(),column));
                if(close){popup->close();return;}
                *anchor=QPersistentModelIndex(table->currentIndex());*recorded=snapshot();if(recorded->isEmpty()||!anchor->isValid()){popup->close();return;}
                expression->clear();expression->setFocus();
            }catch(const VbaRuntimeError& error){if(self)self->statusBar()->showMessage("Filter nicht angewendet ("+QString::number(error.number)+").",10000);}
            catch(const std::exception&){if(self)self->statusBar()->showMessage("Filter nicht angewendet.",10000);}
        };
    });
    table->setRecordNavigationGuard([self=QPointer<MainWindow>(this),page=QPointer<QWidget>(page),table=QPointer<linaccess::AccessTableView>(table),model=QPointer<linaccess::AccessTableModel>(model)] {
        if(!self || !page || !table || !model) return false;
        if(QApplication::activeModalWidget()) return model->rejectEdit(2046,"Suche ist durch ein modales Fenster blockiert.");
        if(self->tabs_->indexOf(page)<0) return model->rejectEdit(2501,"Tabellendokument ist nicht mehr geöffnet.");
        if((self->tabs_->currentWidget()!=page || activePreviewDocument() || !AccessFormPreview::databaseWindowActive(self)) && !self->activateDataPage(page))
            return model ? model->rejectEdit(2501,"Tabellenaktivierung wurde vor der Suche abgebrochen.") : false;
        if(!self || !page || !table || !model) return false;
        if(!model->isDirty() || !model->hasPendingRecord(table->currentIndex().row())) return true;
        const auto saved=self->saveDataPage(page,false,true);
        if(const int error=saved.value("error").toInt()) {
            if(model) return model->rejectEdit(error,saved.value("description").toString());
            return false;
        }
        return bool(self && page && table && model);
    });
    {
        const auto key=queryName.toCaseFolded(); if(!key.isEmpty()) executingQueries_.insert(key); ++queryExecutionDepth_;
        const auto finished=qScopeGuard([self,key] { if(self) { if(!key.isEmpty()) self->executingQueries_.remove(key); --self->queryExecutionDepth_; } });
        if(!sourceSort.isEmpty()) table->horizontalHeader()->setSortIndicator(sourceSort.front().first,sourceSort.front().second);
        else if(!queryName.isEmpty())table->horizontalHeader()->setSortIndicator(-1,Qt::AscendingOrder);
        table->setSortingEnabled(true);
    }
    if(!alive()) return 2501;
    table->horizontalHeader()->setSectionResizeMode(QHeaderView::Interactive);
    outer->addWidget(table);
    if(aceArchive && queryName.isEmpty()) {
        auto* attachments=addButton(actions,"Anhänge zum Datensatz …");attachments->setObjectName("ace-project-row-attachments");
        connect(attachments,&QPushButton::clicked,page,[this,table,model,database,name,id=*aceArchive] {
            if(!table->currentIndex().isValid()) return;
            try {
                if(linaccess::aceAttachmentTableArchive(database,name)!=id) throw std::runtime_error("ACE-Tabellenarchiv hat sich geändert");
                const auto evidence=linaccess::loadAceAttachmentArchive(database,id);
                const auto record=model->record(table->currentIndex().row());QMap<QString,QVariant> keys;
                for(const auto& group:evidence.columns) keys.insert(group.name,record.value(group.name));
                const auto row=linaccess::aceAttachmentSourceRow(evidence,keys);
                linaccess::showAceAttachmentViewer(this,evidence,{},row);
            } catch(const std::exception& error) {messageError(this,QString::fromUtf8(error.what()));}
        });
    }
    connect(add, &QPushButton::clicked, page, [table] { (void)table->insertRecord(); });
    connect(remove, &QPushButton::clicked, page, [table] { (void)table->deleteCurrentRecord(); });
    connect(discard, &QPushButton::clicked, page, [model] { model->revertAll(); });
    connect(save, &QPushButton::clicked, page, [this,page] { (void)saveDataPage(page,true); });
    auto* saveShortcut=new QShortcut(QKeySequence::Save,page);
    saveShortcut->setContext(Qt::WidgetWithChildrenShortcut);
    connect(saveShortcut,&QShortcut::activated,save,&QPushButton::click);
    for(const auto key:{Qt::Key_Return,Qt::Key_Enter}) {
        auto* recordSaveShortcut=new QShortcut(QKeySequence(Qt::ShiftModifier|key),page);
        recordSaveShortcut->setContext(Qt::WidgetWithChildrenShortcut);
        connect(recordSaveShortcut,&QShortcut::activated,save,&QPushButton::click);
    }
    auto* requeryShortcut=new QShortcut(QKeySequence(Qt::ShiftModifier|Qt::Key_F9),page);
    requeryShortcut->setContext(Qt::WidgetWithChildrenShortcut);
    connect(requeryShortcut,&QShortcut::activated,page,[this] {
        const auto result=requeryTableDocument();
        if(const int error=result.value("error").toInt())
            statusBar()->showMessage(result.value("description").toString()+" ("+QString::number(error)+")",10000);
    });
    for(const auto key:{QKeySequence(Qt::ControlModifier|Qt::Key_W),QKeySequence(Qt::ControlModifier|Qt::Key_F4)}) {
        auto* closeShortcut=new QShortcut(key,page); closeShortcut->setContext(Qt::WidgetWithChildrenShortcut);
        connect(closeShortcut,&QShortcut::activated,page,[this,page] {
            const auto index=tabs_->indexOf(page); if(index>=0) emit tabs_->tabCloseRequested(index);
        });
    }
    page=ownedPage.release(); page->setParent(tabs_);
    const QPointer<QWidget> registered=page;
    tabs_->setCurrentIndex(tabs_->addTab(page, queryName.isEmpty() ? name : "Abfrage: "+queryName));
    const QPointer<linaccess::AccessTableModel> registeredModel=model;
    const QPointer<linaccess::AccessTableView> registeredView=table;
    // A newly opened populated datasheet needs a real current field for keyboard
    // navigation and DoCmd.FindRecord, including an ordinary table.
    if(registeredModel && registeredView && model->rowCount() && model->columnCount()) table->setCurrentIndex(model->index(0,sourceProjection.isEmpty() ? 0 : sourceProjection.front().column));
    if(!alive() || !registered || !registeredModel || !registeredView) return 2501;
    const bool activated=activateDataPage(page);
    if(!alive() || !registered) return 2501;
    if(!activated) { const int index=tabs_->indexOf(registered); if(index>=0) tabs_->removeTab(index); registered->deleteLater(); return 2501; }
    return 0;
}

QVariantMap MainWindow::openModuleDocument(const QString& requestedName,const QString& requestedProcedure) {
    try {
        if(!db_.isOpen()) throw linaccess::VbaRuntimeError(3420,"Module project is closed");
        if(AccessFormPreview::projectIsClosing(db_) || property("la_module_project_closing").toBool()) throw linaccess::VbaRuntimeError(2501,"Module project is closing");
        if(requestedName.isEmpty() && requestedProcedure.isEmpty()) throw linaccess::VbaRuntimeError(5,"OpenModule requires a module or procedure name");
        if(requestedName.size()>64 || requestedProcedure.size()>255 || requestedName.contains(QChar(0)) || requestedProcedure.contains(QChar(0))) throw linaccess::VbaRuntimeError(5,"Invalid OpenModule name");
        QMap<QString,QString> names;QSet<QString> classes;const auto sources=linaccess::standardVbaModuleSources(db_,&names,&classes);
        const auto editorFor=[&](const QString& name) -> QDialog* {
            QDialog* found=nullptr;
            for(auto* editor:findChildren<QDialog*>("native-module-editor")) if(editor->isVisible()
                && editor->property("la_project_object_connection").toString()==db_.connectionName()
                && editor->property("la_project_object_generation")==property("la_project_generation")
                && editor->property("la_project_object_name").toString().compare(name,Qt::CaseInsensitive)==0) {
                if(found) throw linaccess::VbaRuntimeError(5,"Module editor is ambiguous");found=editor;
            }
            return found;
        };
        const auto sourceFor=[&](const QString& key) {if(auto* editor=editorFor(names.value(key,key))) return editor->findChild<QPlainTextEdit*>("native-module-source")->toPlainText();return linaccess::decodeVbaSource(sources.value(key));};
        QString key=requestedName.toCaseFolded();
        if(key.isEmpty()) {
            for(auto it=sources.cbegin();it!=sources.cend();++it) {
                const auto code=sourceFor(it.key());if(classes.contains(it.key()) || linaccess::isVbaClassModule(code.toUtf8().toStdString())) continue;
                for(const auto& procedure:linaccess::analyzeVba(code.toUtf8().toStdString()).procedures)
                    if(QString::fromStdString(procedure.name).compare(requestedProcedure,Qt::CaseInsensitive)==0) {
                        if(!key.isEmpty() && key!=it.key()) throw linaccess::VbaRuntimeError(3251,"Procedure is ambiguous; specify its module");key=it.key();break;
                    }
            }
        }
        if(!sources.contains(key) || classes.contains(key)) throw linaccess::VbaRuntimeError(3251,"Current-project standard module unavailable");
        const auto code=sourceFor(key);if(linaccess::isVbaClassModule(code.toUtf8().toStdString())) throw linaccess::VbaRuntimeError(3251,"Class/document module opening is not supported by this editor");
        std::optional<linaccess::VbaProcedure> target;
        if(!requestedProcedure.isEmpty()) {
            for(const auto& procedure:linaccess::analyzeVba(code.toUtf8().toStdString()).procedures)
                if(QString::fromStdString(procedure.name).compare(requestedProcedure,Qt::CaseInsensitive)==0) {target=procedure;break;}
            if(!target) throw linaccess::VbaRuntimeError(3251,"Requested module procedure unavailable");
        }
        const auto name=names.value(key,key);QPointer<QDialog> editor=editorFor(name);
        if(!editor) {
            const bool imported=objectDefinition("module",name).isEmpty();
            editor=createModuleEditor(name,sources.value(key),imported);if(!editor) throw linaccess::VbaRuntimeError(3251,"Module editor unavailable");
            editor->setProperty("la_module_modeless",true);editor->setProperty("la_editor_keep_open",true);editor->setWindowModality(Qt::NonModal);
            connect(editor,&QDialog::finished,editor,&QObject::deleteLater);editor->show();
        }
        auto* text=editor->findChild<QPlainTextEdit*>("native-module-source");
        QTextCursor cursor(text->document());if(target) cursor=QTextCursor(text->document()->findBlockByNumber(qMax(0,target->line-1)));
        text->setTextCursor(cursor);text->centerCursor();
        if(target) {auto* procedures=editor->findChild<QComboBox*>("native-module-procedure");const int index=procedures->findData(QString::fromStdString(linaccess::vbaProcedureExecutionName(*target)));if(index>=0) procedures->setCurrentIndex(index);}
        editor->show();editor->raise();editor->activateWindow();text->setFocus(Qt::OtherFocusReason);return {{"handled",true},{"error",0}};
    } catch(const linaccess::VbaRuntimeError& error) {return tableCommandFailure(error.number,QString::fromUtf8(error.what()));}
      catch(const std::exception&) {return tableCommandFailure(3251,"Native module opening failed");}
}
QVariantMap MainWindow::closeModuleDocument(int type,const QString& name,int save) {
    if(type!=5 && type!=-1) return {};
    QPointer<QDialog> target;
    for(auto* editor:findChildren<QDialog*>("native-module-editor")) if(editor->isVisible()
        && editor->property("la_project_object_connection").toString()==db_.connectionName()
        && editor->property("la_project_object_generation")==property("la_project_generation")
        && (name.isEmpty() ? editor==QApplication::activeWindow() || editor==QApplication::activeModalWidget() : editor->property("la_project_object_name").toString().compare(name,Qt::CaseInsensitive)==0)) {
        if(target) return tableCommandFailure(5,"Module close target ambiguous");target=editor;
    }
    if(!target) return type==5 ? tableCommandFailure(3251,"Module close target unavailable") : QVariantMap{};
    if(save<0 || save>2) return tableCommandFailure(5,"Invalid module Close save option");
    if(property("la_module_project_closing").toBool() || target->property("la_module_busy").toInt()>0)
        return tableCommandFailure(2501,"Module editor is busy");
    if(save==1 && target->isWindowModified()) {
        auto* button=target->findChild<QPushButton*>("native-module-save");if(!button || !button->isEnabled()) return tableCommandFailure(3251,"Module source is read-only");
        const auto keep=target->property("la_editor_keep_open");target->setProperty("la_editor_keep_open",true);button->click();if(!target) return {{"handled",true},{"error",0}};target->setProperty("la_editor_keep_open",keep);
        if(target->isWindowModified()) return tableCommandFailure(2501,"Module save failed or cancelled");
    }
    const auto old=target->property("la_module_discard_close");target->setProperty("la_module_discard_close",save==2);const auto reset=qScopeGuard([target,old] {if(target) target->setProperty("la_module_discard_close",old);});
    if(!target->close()) return tableCommandFailure(2501,"Module close cancelled");return {{"handled",true},{"error",0}};
}
void MainWindow::editModule(const QString& existingName) {
    if(property("la_module_project_closing").toBool()) return;
    if(!existingName.isEmpty()) for(auto* editor:findChildren<QDialog*>("native-module-editor"))
        if(editor->isVisible() && editor->property("la_module_modeless").toBool() && editor->property("la_project_object_generation")==property("la_project_generation") && editor->property("la_project_object_name").toString().compare(existingName,Qt::CaseInsensitive)==0) {editor->raise();editor->activateWindow();return;}
    try {const QPointer<QDialog> editor=createModuleEditor(existingName);if(editor) {editor->exec();if(editor) delete editor.data();}}
    catch(const std::exception& error) {messageError(this,QString::fromUtf8(error.what()));}
}
QDialog* MainWindow::createModuleEditor(const QString& existingName,const QByteArray& imported,bool readOnly) {
    if(!hasProject()) return nullptr;const auto old=existingName.isEmpty() ? QJsonObject{} : objectDefinition("module",existingName);
    try {if(!existingName.isEmpty() && !readOnly) (void)linaccess::nativeModuleSource(old);if(imported.size()>1024*1024) throw linaccess::VbaRuntimeError(3035,"Module source exceeds editor limit");}catch(const std::exception& error) {messageError(this,QString::fromUtf8(error.what()));return nullptr;}
    auto* dialog=new NativeDesignerDialog(this);dialog->setObjectName("native-module-editor");dialog->setWindowTitle("Standardmodul bearbeiten");dialog->resize(900,650);tagProjectObject(dialog,this,db_,"module",existingName);auto* layout=new QVBoxLayout(dialog);
    const QPointer<MainWindow> owner=this;const auto identity=db_.databaseName();const auto generation=property("la_project_generation");
    const auto checkProject=[owner,identity,generation] {if(!owner || !owner->db_.isOpen() || owner->db_.databaseName()!=identity || owner->property("la_project_generation")!=generation) throw linaccess::VbaRuntimeError(3420,"Das Modul gehört nicht mehr zum aktuellen Projekt.");};

    auto* name=new QLineEdit(existingName,dialog);name->setObjectName("native-module-name");name->setMaxLength(64);name->setReadOnly(!existingName.isEmpty());name->setPlaceholderText("Name des Standardmoduls");layout->addWidget(name);
    auto* source=new QPlainTextEdit(dialog);source->setObjectName("native-module-source");source->setPlainText(readOnly ? linaccess::decodeVbaSource(imported) : old.value("vba").toString());source->setReadOnly(readOnly);source->setPlaceholderText("VBA-Quelltext für ein Standardmodul");layout->addWidget(source,1);
    if(readOnly) {dialog->setWindowTitle("Importierte Modulquelle (schreibgeschützt)");}
    auto* note=new QLabel("Öffentliche Funktionen stehen unterstützten VBA-, Eval- und SQL-Aufrufen zur Verfügung. Ausführen verwendet das gespeicherte Modul ohne Pflichtargumente. Die native VBA-Sprache ist eingeschränkt; Klassenmodule und ein Formularkontext werden hier nicht bereitgestellt.",dialog);note->setWordWrap(true);layout->addWidget(note);
    auto* row=new QHBoxLayout;auto* analyze=addButton(row,"Analysieren");analyze->setObjectName("native-module-analyze");auto* save=addButton(row,"Speichern");save->setObjectName("native-module-save");auto* remove=addButton(row,"Modul löschen");remove->setObjectName("native-module-delete");save->setEnabled(!readOnly);remove->setEnabled(!readOnly && !existingName.isEmpty());layout->addLayout(row);installDesignerSaveShortcut(*dialog,save);
    auto* execution=new QHBoxLayout;auto* procedures=new QComboBox(dialog);procedures->setObjectName("native-module-procedure");procedures->setProperty("la_designer_transient",true);execution->addWidget(procedures,1);auto* run=addButton(execution,"Prozedur ausführen (F5)");run->setObjectName("native-module-run");auto* debug=addButton(execution,"Debuggen (F8)");debug->setObjectName("native-module-debug");layout->addLayout(execution);auto breakpoints=std::make_shared<NativeModuleBreakpoints>();installNativeModuleBreakpoints(*dialog,*source,breakpoints,db_);
    auto* runShortcut=new QShortcut(QKeySequence(Qt::Key_F5),dialog);connect(runShortcut,&QShortcut::activated,run,&QPushButton::click);
    auto* debugShortcut=new QShortcut(QKeySequence(Qt::Key_F8),source);debugShortcut->setContext(Qt::WidgetShortcut);connect(debugShortcut,&QShortcut::activated,debug,&QPushButton::click);
    const auto updateProcedures=[source,procedures,run,debug,readOnly] {const auto selected=procedures->currentData();procedures->clear();for(const auto& procedure:linaccess::analyzeVba(source->toPlainText().toUtf8().toStdString()).procedures) procedures->addItem(QString::fromStdString(procedure.kind)+" "+QString::fromStdString(procedure.name),QString::fromStdString(linaccess::vbaProcedureExecutionName(procedure)));const int index=procedures->findData(selected);if(index>=0) procedures->setCurrentIndex(index);run->setEnabled(!readOnly && procedures->count()>0);debug->setEnabled(!readOnly && procedures->count()>0);};
    updateProcedures();connect(analyze,&QPushButton::clicked,dialog,updateProcedures);
    connect(source,&QPlainTextEdit::textChanged,dialog,[run,debug] {run->setEnabled(false);debug->setEnabled(false);});
    auto* result=new QTextBrowser(dialog);result->setObjectName("native-module-result");result->setMaximumHeight(140);layout->addWidget(result);
    connect(analyze,&QPushButton::clicked,dialog,[source,result] {const auto analysis=linaccess::analyzeVba(source->toPlainText().toUtf8().toStdString());QStringList lines{QString("Syntaxinventar: %1 Prozeduren; kein Ausführungsnachweis.").arg(analysis.procedures.size())};for(const auto& flag:analysis.compatibilityFlags) lines.append(QString::fromStdString(flag));result->setPlainText(lines.join('\n'));});
    const auto executeModule=[this,dialog,existingName,checkProject,source,run,debug,save,remove,analyze,name,procedures,runShortcut,debugShortcut,breakpoints,result,readOnly](bool stepping) {
        const QPointer<QDialog> guarded=dialog;NativeModuleEditorBusy busy(dialog);
        try {
            checkProject();if(readOnly) throw linaccess::VbaRuntimeError(3251,"Imported source is read-only in this editor");const auto saved=dialog->property("la_editor_saved_name").toString();const auto current=saved.isEmpty() ? existingName : saved;
            if(current.isEmpty() || dialog->isWindowModified()) throw linaccess::VbaRuntimeError(3251,"Modul vor der Ausführung speichern und analysieren.");
            const auto code=linaccess::nativeModuleSource(objectDefinition("module",current));
            const auto catalog=linaccess::standardVbaModuleSources(db_);
            if(!catalog.contains(current.toCaseFolded()) || catalog.value(current.toCaseFolded())!=code) throw linaccess::VbaRuntimeError(3420,"Gespeicherter Modulkatalog hat sich geändert.");
            if(code!=source->toPlainText().toUtf8()) throw linaccess::VbaRuntimeError(3251,"Die gespeicherte Modulrevision hat sich geändert. Modul neu öffnen.");
            const QList<QWidget*> protectedWidgets{run,debug,save,remove,analyze,name,source,procedures};for(auto* widget:protectedWidgets) widget->setEnabled(false);runShortcut->setEnabled(false);debugShortcut->setEnabled(false);const auto restore=qScopeGuard([&] {if(!guarded) return;for(auto* widget:protectedWidgets) widget->setEnabled(true);remove->setEnabled(!current.isEmpty());name->setReadOnly(!current.isEmpty());runShortcut->setEnabled(true);debugShortcut->setEnabled(true);if(dialog->isVisible()) {dialog->raise();dialog->activateWindow();source->setFocus(Qt::OtherFocusReason);}});
            linaccess::VbaExecutionResult outcome;bool stopped=false;QString debuggerError;
            const auto inspected=runNativeModuleDebugger(*dialog,db_,current,code,procedures->currentData().toString(),*breakpoints,stepping,checkProject);if(!guarded) return;outcome=inspected.execution;stopped=inspected.stopped;debuggerError=inspected.debuggerError;
            if(stopped) result->setPlainText("Ausführung im Debugger beendet. Bereits ausgeführte Datenbankänderungen bleiben erhalten."+(debuggerError.isEmpty() ? QString{} : "\n"+debuggerError));
            else if(outcome.status==linaccess::VbaExecutionStatus::Completed) result->setPlainText("Prozedur ausgeführt."+(outcome.returnValue ? " Rückgabewert: "+QString::fromStdString(*outcome.returnValue) : QString{}));
            else result->setPlainText(QString("Fehler %1 in Zeile %2: %3").arg(outcome.errorNumber ? outcome.errorNumber : 3251).arg(outcome.line).arg(QString::fromStdString(outcome.explanation)));
        }catch(const linaccess::VbaRuntimeError& error) {if(guarded) result->setPlainText(QString("Fehler %1: %2").arg(error.number).arg(QString::fromUtf8(error.what())));}
    };
    connect(run,&QPushButton::clicked,dialog,[executeModule] {executeModule(false);});connect(debug,&QPushButton::clicked,dialog,[executeModule] {executeModule(true);});
    connect(save,&QPushButton::clicked,dialog,[this,dialog,checkProject,name,source,existingName,remove,updateProcedures,readOnly] {
        NativeModuleEditorBusy busy(dialog);
        try {
            checkProject();if(readOnly) throw linaccess::VbaRuntimeError(3251,"Imported source is read-only");
            const auto moduleName=name->text().trimmed();if(!linaccess::nativeModuleNameValid(moduleName)) throw linaccess::VbaRuntimeError(5,"Ungültiger Standardmodulname.");
            const QJsonObject definition{{"version",1},{"vba",source->toPlainText()}};(void)linaccess::nativeModuleSource(definition);
            const auto saved=dialog->property("la_editor_saved_name").toString();const auto current=saved.isEmpty() ? existingName : saved;
            const auto modules=linaccess::standardVbaModuleSources(db_);if(current.isEmpty() && modules.contains(moduleName.toCaseFolded())) throw linaccess::VbaRuntimeError(3010,"Modulname ist bereits vorhanden. Öffnen Sie das vorhandene native Modul oder wählen Sie einen anderen Namen.");
            if(!current.isEmpty() && current!=moduleName) throw linaccess::VbaRuntimeError(3251,"Modulumbenennung ist hier nicht implementiert.");
            const auto encoded=QString::fromUtf8(QJsonDocument(definition).toJson(QJsonDocument::Compact));QSqlQuery store(db_);
            if(current.isEmpty()) {store.prepare("INSERT INTO main._la_objects(kind,name,definition) VALUES('module',?,?)");store.addBindValue(moduleName);store.addBindValue(encoded);}
            else {store.prepare("UPDATE main._la_objects SET definition=? WHERE kind='module' AND name=? COLLATE BINARY AND definition=?");store.addBindValue(encoded);store.addBindValue(current);store.addBindValue(dialog->property("la_module_revision"));}
            if(!store.exec()) throw linaccess::VbaRuntimeError(3146,"Native module save failed");
            if(store.numRowsAffected()!=1) throw linaccess::VbaRuntimeError(3420,"Module revision changed; reopen it before saving");
            dialog->setProperty("la_module_revision",encoded);refreshExplorer();
            {name->setText(moduleName);name->setReadOnly(true);remove->setEnabled(true);tagProjectObject(dialog,this,db_,"module",moduleName);completeDesignerSave(*dialog,moduleName);updateProcedures();}
        }catch(const std::exception& error) {messageError(dialog,QString::fromUtf8(error.what()));}
    });
    connect(remove,&QPushButton::clicked,dialog,[this,dialog,checkProject,existingName,readOnly] {
        NativeModuleEditorBusy busy(dialog);try {checkProject();if(readOnly) throw linaccess::VbaRuntimeError(3251,"Imported source is read-only");
        const auto saved=dialog->property("la_editor_saved_name").toString();const auto moduleName=saved.isEmpty() ? existingName : saved;if(moduleName.isEmpty()) return;
        QSqlQuery snapshot(db_);snapshot.prepare("SELECT definition FROM main._la_objects WHERE kind='module' AND name=? COLLATE BINARY");snapshot.addBindValue(moduleName);if(!snapshot.exec() || !snapshot.next()) {messageError(dialog,"Gespeichertes Modul ist nicht verfügbar.");return;}const auto previous=snapshot.value(0);snapshot.finish();
        if(QMessageBox::question(dialog,"Modul löschen","Gespeichertes Modul und ungespeicherten Text wirklich verwerfen?",QMessageBox::Yes|QMessageBox::No,QMessageBox::No)!=QMessageBox::Yes) return;
        checkProject();
        QSqlQuery query(db_);query.prepare("DELETE FROM main._la_objects WHERE kind='module' AND name=? COLLATE BINARY AND definition=?");query.addBindValue(moduleName);query.addBindValue(previous);
        if(!query.exec() || query.numRowsAffected()!=1) {messageError(dialog,"Modul wurde zwischenzeitlich geändert oder konnte nicht gelöscht werden.");return;}refreshExplorer();dialog->accept();
        }catch(const std::exception& error) {messageError(dialog,QString::fromUtf8(error.what()));}
    });
    if(!existingName.isEmpty() && !readOnly) {QSqlQuery revision(db_);revision.prepare("SELECT definition FROM main._la_objects WHERE kind='module' AND name=? COLLATE BINARY");revision.addBindValue(existingName);if(!revision.exec() || !revision.next()) {delete dialog;throw linaccess::VbaRuntimeError(3420,"Module revision unavailable");}dialog->setProperty("la_module_revision",revision.value(0));}
    trackDesignerChanges(*dialog);return dialog;
}

void MainWindow::editMacro(const QString& existingName) {
    if(!hasProject() || property("la_module_project_closing").toBool()) return;
    QJsonObject old;std::optional<linaccess::NativeMacroRevision> revision;
    try {if(!existingName.isEmpty()) {revision=linaccess::readNativeMacroRevision(db_,existingName);if(!revision) throw linaccess::VbaRuntimeError(2485,"Gespeichertes Makro ist nicht verfügbar.");QJsonParseError error;const auto document=QJsonDocument::fromJson(revision->definition.toByteArray(),&error);if(error.error!=QJsonParseError::NoError || !document.isObject()) throw linaccess::VbaRuntimeError(13,"Ungültige native Makrodefinition.");old=document.object();(void)linaccess::parseNativeMacro(old);}}catch(const std::exception& error) {messageError(this,QString::fromUtf8(error.what()));return;}
    NativeDesignerDialog dialog(this);dialog.setObjectName("native-macro-designer");dialog.setWindowTitle("Makro bearbeiten");dialog.resize(1000,600);tagProjectObject(&dialog,this,db_,"macro",existingName);
    const QPointer<MainWindow> owner=this;const auto identity=db_.databaseName();const auto generation=property("la_project_generation");
    const auto checkProject=[owner,identity,generation] {if(!owner || !owner->db_.isOpen() || owner->db_.databaseName()!=identity || owner->property("la_project_generation")!=generation) throw linaccess::VbaRuntimeError(3420,"Makro gehört nicht mehr zum aktuellen Projekt.");};
    auto* layout=new QVBoxLayout(&dialog);auto* name=new QLineEdit(existingName,&dialog);name->setObjectName("native-macro-name");name->setMaxLength(64);name->setReadOnly(!existingName.isEmpty());name->setPlaceholderText("Name des Makros / der Makrogruppe");layout->addWidget(name);
    auto* groupRow=new QHBoxLayout;auto* grouped=new QCheckBox("Makrogruppe",&dialog);grouped->setObjectName("native-macro-group-mode");grouped->setProperty("la_designer_transient",true);groupRow->addWidget(grouped);
    auto* selector=new QComboBox(&dialog);selector->setObjectName("native-macro-group");selector->setProperty("la_designer_transient",true);groupRow->addWidget(selector,1);
    auto* groupName=new QLineEdit(&dialog);groupName->setObjectName("native-macro-group-name");groupName->setMaxLength(64);groupName->setPlaceholderText("Name des Teilmakros");groupRow->addWidget(groupName,1);
    auto* groupAdd=addButton(groupRow,"Teilmakro hinzufügen");groupAdd->setObjectName("native-macro-group-add");auto* groupRemove=addButton(groupRow,"Teilmakro entfernen");groupRemove->setObjectName("native-macro-group-remove");auto* groupUp=addButton(groupRow,"↑");groupUp->setObjectName("native-macro-group-up");auto* groupDown=addButton(groupRow,"↓");groupDown->setObjectName("native-macro-group-down");layout->addLayout(groupRow);
    auto* list=new QTableWidget(0,5,&dialog);list->setObjectName("native-macro-actions");list->setHorizontalHeaderLabels({"Aktion","Argument 1 (Ziel / SQL / Befehl)","Argument 2","Argument 3","Bedingung (optional)"});list->horizontalHeader()->setSectionResizeMode(QHeaderView::Stretch);list->setSelectionBehavior(QAbstractItemView::SelectRows);layout->addWidget(list);
    auto* help=new QLabel("Aktionen laufen von oben nach unten. Eine Makrogruppe startet ohne Teilnamen ihr erstes Teilmakro; gezielter Aufruf: Gruppe.Teilmakro. Verweise werden beim Umbenennen nicht automatisch geändert. RunMacro: Makroname, optionale Anzahl und Wiederholungsbedingung; bei Bedingung darf die Anzahl leer bleiben. RunSQL: SQL und optional Ja/Nein für Transaktion. RunCode: Funktion(...). MessageBox: Meldung (auch =Ausdruck), Ja/Nein, benannter Typ und Titel; alle Argumente über Argumente… bearbeiten. Übergeben unterscheidet leeren Text vom Standardwert. StopMacro beendet den aktuellen Ablauf.",&dialog);help->setWordWrap(true);layout->addWidget(help);
    auto* buttons=new QHBoxLayout;auto* add=addButton(buttons,"Aktion hinzufügen");add->setObjectName("native-macro-add");auto* arguments=addButton(buttons,"Argumente…");arguments->setObjectName("native-macro-arguments");auto* remove=addButton(buttons,"Aktion entfernen");auto* up=addButton(buttons,"Nach oben");auto* down=addButton(buttons,"Nach unten");auto* save=addButton(buttons,"Speichern");save->setObjectName("native-macro-save");auto* deleteMacro=addButton(buttons,"Makroobjekt löschen");deleteMacro->setObjectName("native-macro-delete");deleteMacro->setEnabled(revision.has_value());layout->addLayout(buttons);installDesignerSaveShortcut(dialog,save);
    QVector<linaccess::NativeMacroGroupDraft> groups;int current=0;
    const bool groupMode=old.value("version")==QJsonValue(2);grouped->setChecked(groupMode);
    if(groupMode) for(const auto& value:old.value("groups").toArray()) {const auto group=value.toObject();groups.push_back({group.value("name").toString(),linaccess::nativeMacroDraftRows(group.value("actions").toArray())});}
    else groups.push_back({{},old.isEmpty() ? QVector<linaccess::NativeMacroRowDraft>{linaccess::NativeMacroRowDraft{}} : linaccess::nativeMacroDraftRows(old.value("actions").toArray())});
    const auto dirty=[&] {dialog.setWindowModified(true);if(auto* status=dialog.findChild<QLabel*>("native-designer-save-status")) status->setText("Nicht gespeicherte Änderungen");};
    const auto append=[&](const linaccess::NativeMacroRowDraft& entry) {const int row=list->rowCount();if(row>=256) return;list->insertRow(row);auto* action=new QComboBox(list);for(const auto& signature:linaccess::nativeMacroSignatures()) action->addItem(signature.name);action->setCurrentText(entry.action);list->setCellWidget(row,0,action);for(int index=0;index<4;++index) list->setItem(row,index+1,new QTableWidgetItem(entry.cells[index]));list->item(row,1)->setData(Qt::UserRole,entry.extraArguments);list->item(row,1)->setData(Qt::UserRole+1,QVariant::fromValue(entry.presence));QObject::connect(action,&QComboBox::currentTextChanged,&dialog,dirty);list->setCurrentCell(row,1);};
    const auto capture=[&] {auto& group=groups[current];group.rows.clear();if(grouped->isChecked()) group.name=groupName->text().trimmed();for(int row=0;row<list->rowCount();++row) {linaccess::NativeMacroRowDraft draft;draft.action=qobject_cast<QComboBox*>(list->cellWidget(row,0))->currentText();for(int index=0;index<4;++index) draft.cells[index]=list->item(row,index+1)->text();draft.extraArguments=list->item(row,1)->data(Qt::UserRole).toStringList();draft.presence=list->item(row,1)->data(Qt::UserRole+1).value<QVector<int>>();group.rows.push_back(draft);}};
    QObject::connect(arguments,&QPushButton::clicked,&dialog,[&] {
        arguments->setFocus(Qt::ShortcutFocusReason);const int row=list->currentRow();if(row<0) return;linaccess::NativeMacroRowDraft draft;draft.action=qobject_cast<QComboBox*>(list->cellWidget(row,0))->currentText();for(int index=0;index<4;++index) draft.cells[index]=list->item(row,index+1)->text();draft.extraArguments=list->item(row,1)->data(Qt::UserRole).toStringList();draft.presence=list->item(row,1)->data(Qt::UserRole+1).value<QVector<int>>();
        const auto edited=linaccess::editNativeMacroArguments(&dialog,std::move(draft));if(!edited) return;for(int index=0;index<3;++index) list->item(row,index+1)->setText(edited->cells[index]);list->item(row,1)->setData(Qt::UserRole,edited->extraArguments);list->item(row,1)->setData(Qt::UserRole+1,QVariant::fromValue(edited->presence));dirty();
    });
    QObject::connect(list->model(),&QAbstractItemModel::dataChanged,&dialog,[&](const QModelIndex& first,const QModelIndex& last,const QList<int>& roles) {
        if(!roles.isEmpty() && !roles.contains(Qt::DisplayRole) && !roles.contains(Qt::EditRole)) return;
        for(int row=first.row();row<=last.row();++row) {auto* item=list->item(row,1);if(!item) continue;auto presence=item->data(Qt::UserRole+1).value<QVector<int>>();for(int column=qMax(1,first.column());column<=qMin(3,last.column());++column) {while(presence.size()<column) presence.push_back(-1);presence[column-1]=-1;}item->setData(Qt::UserRole+1,QVariant::fromValue(presence));}
    });
    const auto totalRows=[&] {qsizetype count=list->rowCount();for(int index=0;index<groups.size();++index) if(index!=current) count+=groups[index].rows.size();return count;};
    const auto controls=[&] {const bool enabled=grouped->isChecked();add->setEnabled(totalRows()<256);selector->setEnabled(enabled);groupName->setEnabled(enabled);groupAdd->setEnabled(enabled && groups.size()<64 && totalRows()<256);groupRemove->setEnabled(enabled && groups.size()>1);groupUp->setEnabled(enabled && current>0);groupDown->setEnabled(enabled && current+1<groups.size());};
    const auto render=[&] {const QSignalBlocker modelSignals(list->model()),nameSignals(groupName),selectorSignals(selector);list->setRowCount(0);for(const auto& row:groups[current].rows) append(row);groupName->setText(groups[current].name);selector->clear();for(const auto& group:groups) selector->addItem(group.name.isEmpty() ? "(ohne Namen)" : group.name);selector->setCurrentIndex(current);controls();};render();
    QObject::connect(groupName,&QLineEdit::textChanged,&dialog,[&](const QString& value) {groups[current].name=value;const QSignalBlocker blocked(selector);selector->setItemText(current,value.isEmpty() ? "(ohne Namen)" : value);});
    QObject::connect(selector,&QComboBox::currentIndexChanged,&dialog,[&](int index) {if(index<0 || index>=groups.size() || index==current) return;capture();current=index;render();});
    QObject::connect(grouped,&QCheckBox::toggled,&dialog,[&](bool enabled) {if(!enabled && groups.size()>1) {const QSignalBlocker blocked(grouped);grouped->setChecked(true);messageError(&dialog,"Vor dem Umwandeln bis auf ein Teilmakro reduzieren.");return;}capture();controls();dirty();if(enabled) groupName->setFocus();});
    QObject::connect(groupAdd,&QPushButton::clicked,&dialog,[&] {if(groups.size()>=64 || totalRows()>=256) return;capture();groups.push_back({{},QVector<linaccess::NativeMacroRowDraft>{linaccess::NativeMacroRowDraft{}}});current=groups.size()-1;render();dirty();groupName->setFocus();});
    QObject::connect(groupRemove,&QPushButton::clicked,&dialog,[&] {if(groups.size()<2) return;groups.removeAt(current);current=qMin(current,static_cast<int>(groups.size())-1);render();dirty();});
    const auto moveGroup=[&](int delta) {const int target=current+delta;if(target<0 || target>=groups.size()) return;capture();groups.swapItemsAt(current,target);current=target;render();dirty();};QObject::connect(groupUp,&QPushButton::clicked,&dialog,[&] {moveGroup(-1);});QObject::connect(groupDown,&QPushButton::clicked,&dialog,[&] {moveGroup(1);});
    QObject::connect(list->model(),&QAbstractItemModel::rowsInserted,&dialog,controls);QObject::connect(list->model(),&QAbstractItemModel::rowsRemoved,&dialog,controls);
    QObject::connect(add,&QPushButton::clicked,&dialog,[&] {if(totalRows()<256) append({});});QObject::connect(remove,&QPushButton::clicked,&dialog,[&] {if(list->currentRow()>=0) list->removeRow(list->currentRow());});
    const auto move=[&](int distance) {const int row=list->currentRow(),target=row+distance;if(row<0 || target<0 || target>=list->rowCount()) return;auto* first=qobject_cast<QComboBox*>(list->cellWidget(row,0));auto* second=qobject_cast<QComboBox*>(list->cellWidget(target,0));const auto action=first->currentText();first->setCurrentText(second->currentText());second->setCurrentText(action);const auto firstPresence=list->item(row,1)->data(Qt::UserRole+1),secondPresence=list->item(target,1)->data(Qt::UserRole+1);const auto extra=list->item(row,1)->data(Qt::UserRole);list->item(row,1)->setData(Qt::UserRole,list->item(target,1)->data(Qt::UserRole));list->item(target,1)->setData(Qt::UserRole,extra);for(int column=1;column<5;++column) {const auto value=list->item(row,column)->text();list->item(row,column)->setText(list->item(target,column)->text());list->item(target,column)->setText(value);}list->item(row,1)->setData(Qt::UserRole+1,secondPresence);list->item(target,1)->setData(Qt::UserRole+1,firstPresence);list->setCurrentCell(target,1);};QObject::connect(up,&QPushButton::clicked,&dialog,[&] {move(-1);});QObject::connect(down,&QPushButton::clicked,&dialog,[&] {move(1);});
    QObject::connect(save,&QPushButton::clicked,&dialog,[&] {
        try {checkProject();save->setFocus(Qt::ShortcutFocusReason);if(!linaccess::nativeMacroNameValid(name->text().trimmed())) throw linaccess::VbaRuntimeError(5,"Ungültiger Makro-Objektname.");capture();QJsonObject definition;
            if(grouped->isChecked()) {QJsonArray entries;for(const auto& group:groups) entries.append(QJsonObject{{"name",group.name.trimmed()},{"actions",linaccess::nativeMacroDraftActions(group.rows)}});definition={{"version",2},{"groups",entries}};}
            else definition={{"version",1},{"actions",linaccess::nativeMacroDraftActions(groups[0].rows)}};
            (void)linaccess::parseNativeMacro(definition);
            revision=linaccess::storeNativeMacro(db_,name->text().trimmed(),definition,revision);refreshExplorer();name->setText(revision->name);name->setReadOnly(true);deleteMacro->setEnabled(true);tagProjectObject(&dialog,this,db_,"macro",revision->name);completeDesignerSave(dialog,revision->name);
        }catch(const std::exception& error) {messageError(&dialog,QString::fromUtf8(error.what()));}
    });
    QObject::connect(deleteMacro,&QPushButton::clicked,&dialog,[&] {
        try {checkProject();if(!revision) return;const auto snapshot=*revision;
            if(QMessageBox::question(&dialog,"Makroobjekt löschen","Gespeichertes Makroobjekt mit allen Teilmakros und ungespeicherten Änderungen wirklich löschen?",QMessageBox::Yes|QMessageBox::No,QMessageBox::No)!=QMessageBox::Yes) return;
            checkProject();linaccess::deleteNativeMacro(db_,snapshot);refreshExplorer();dialog.accept();
        }catch(const std::exception& error) {messageError(&dialog,QString::fromUtf8(error.what()));}
    });trackDesignerChanges(dialog);dialog.exec();
}

void MainWindow::editQuery(const QString& existingName) {
    if (!hasProject() || QApplication::activeModalWidget() || property("la_module_project_closing").toBool()) return;
    const QPointer<MainWindow> owner=this;const auto identity=db_.databaseName();const auto generation=property("la_project_generation");
    const auto checkProject=[owner,identity,generation]{if(!owner || !owner->db_.isOpen() || owner->db_.databaseName()!=identity || owner->property("la_project_generation")!=generation)throw linaccess::VbaRuntimeError(3420,"Die Abfrage gehört nicht mehr zum aktuellen Projekt.");};
    QString storedName;QJsonObject old;auto expectedSql=std::make_shared<std::optional<QString>>();
    auto pendingOriginal=std::make_shared<std::optional<linaccess::ImportedQuerySourceRevision>>();
    if(!existingName.isEmpty()) try {
        bool owned=false;const auto source=linaccess::accessQuerySource(db_,existingName,&storedName,&owned,true);
        if(!owned) {
            const auto* item=explorer_->currentItem();
            if(!item||item->data(0,Qt::UserRole).toString()!="access_artifact"||item->data(0,Qt::UserRole+2).toString()!="query"
                    ||item->data(0,Qt::UserRole+3).toString()!=storedName||tabs_->count()||hasLoadedOverlayDocument(db_))
                throw linaccess::VbaRuntimeError(3251,"Vor der Bearbeitung einer Originalabfrage alle Datenblätter, Formulare und Berichte schließen und die Originalabfrage auswählen.");
            *pendingOriginal=linaccess::findImportedQueryCopy(db_,storedName);
            if(!*pendingOriginal||(**pendingOriginal).id!=item->data(0,Qt::UserRole+1).toLongLong()||(**pendingOriginal).sql!=source)
                throw linaccess::VbaRuntimeError(3420,"Die gewählte Originalabfrage hat sich geändert.");
            *expectedSql=source;
        }else {
        if(findOpenQuery(storedName)) {
            const auto closed=closeQueryDocument(1,storedName,0);
            if(const int error=closed.value("error").toInt()) {
                statusBar()->showMessage(closed.value("description").toString());return;
            }
        }
        checkProject();
        const auto revision=linaccess::findNativeDocument(db_,"query",storedName);if(!revision) throw linaccess::VbaRuntimeError(3420,"Gespeicherte Abfrage ist nicht mehr verfügbar.");
        old=QJsonDocument::fromJson(revision->definition.toUtf8()).object();
        if(!old.value("sql").isString()) throw linaccess::VbaRuntimeError(3251,"Gespeicherte Abfrage ist ungültig.");
        *expectedSql=old.value("sql").toString();
        }
    }catch(const std::exception& error) {if(owner) messageError(this,QString::fromUtf8(error.what()));return;}
    auto visual=std::make_shared<QJsonObject>(old.value("visual_query").toObject());
    NativeDesignerDialog dialog(this); dialog.setObjectName("native-query-designer");
    dialog.setWindowTitle("SQL-Abfrage");
    tagProjectObject(&dialog,this,db_,"query",storedName);
    dialog.resize(920, 700);
    auto* outer = new QVBoxLayout(&dialog);
    auto* name = new QLineEdit(storedName, &dialog);
    name->setObjectName("native-query-name"); name->setPlaceholderText("Name der Abfrage");name->setMaxLength(64);name->setReadOnly(!storedName.isEmpty());
    name->setAccessibleName(name->placeholderText());
    outer->addWidget(name);
    auto* sql = new QPlainTextEdit(&dialog);
    sql->setObjectName("native-query-sql"); sql->setPlaceholderText("SQL-Abfrage");
    sql->setAccessibleName(sql->placeholderText());
    sql->setMaximumHeight(190);
    if(expectedSql->has_value()) sql->setPlainText(**expectedSql);
    const auto initialRenderedSql=sql->toPlainText();
    outer->addWidget(sql);
    auto* buttons = new QHBoxLayout();
    auto* design=addButton(buttons,"Entwurf…");design->setObjectName("native-query-design");
    auto* run = addButton(buttons, "Ausführen"); run->setObjectName("native-query-run");
    auto* save = addButton(buttons, "Speichern");
    outer->addLayout(buttons);
    save->setObjectName("native-query-save"); installDesignerSaveShortcut(dialog,save);
    const auto hash=[](const QString& value){return QString::fromLatin1(QCryptographicHash::hash(value.toUtf8(),QCryptographicHash::Sha256).toHex());};
    connect(design,&QPushButton::clicked,&dialog,[this,sql,visual,checkProject,hash,&dialog]{
        try{checkProject();const auto originalSql=sql->toPlainText();auto initial=visual->value("sql_sha256").toString()==hash(originalSql) ? visual->value("design").toObject() : QJsonObject{};if(initial.isEmpty())if(const auto reversed=linaccess::nativeQueryDesignFromSql(db_,originalSql))initial=reversed->state;
            const auto edited=linaccess::editNativeQueryDesign(&dialog,db_,initial,checkProject,true,true,originalSql);checkProject();if(!edited)return;
            const QJsonObject metadata{{"sql_sha256",hash(edited->sql)},{"design",edited->state}};
            if(originalSql!=edited->sql){auto cursor=sql->textCursor();cursor.beginEditBlock();cursor.select(QTextCursor::Document);cursor.insertText(edited->sql);cursor.endEditBlock();}
            if(*visual!=metadata){*visual=metadata;dialog.setWindowModified(true);}
        }catch(const std::exception& error){messageError(&dialog,QString::fromUtf8(error.what()));}
    });
    auto* model = new linaccess::AccessQueryModel(&dialog);
    auto* view = new QTableView(&dialog);
    view->setAccessibleName("Abfrageergebnis");
    view->setModel(model);
    outer->addWidget(view);
    auto* feedback=new QLabel(&dialog); feedback->setObjectName("native-query-feedback"); outer->addWidget(feedback);
    connect(run, &QPushButton::clicked, &dialog, [this, sql, model, view, feedback, checkProject, &dialog] {
        try {
            checkProject();const auto statement=sql->toPlainText();const auto plan=linaccess::compileAccessQuery(statement);
            QMap<QString,QVariant> parameters;
            for(const auto& parameter:plan.parameters) {
                bool accepted=false;
                const auto value=QInputDialog::getText(&dialog,"Abfrageparameter",parameter.name+" ("+parameter.type+")",QLineEdit::Normal,{},&accepted);
                if(!accepted) return;
                checkProject();
                if(!dialog.isVisible() || sql->toPlainText()!=statement) throw linaccess::VbaRuntimeError(3420,"Abfrageentwurf wurde während der Parametereingabe geändert.");
                parameters.insert(parameter.name.toCaseFolded(),value);
            }
            checkProject();
            if(!dialog.isVisible() || sql->toPlainText()!=statement) throw linaccess::VbaRuntimeError(3420,"Abfrageentwurf wurde vor der Ausführung geändert.");
            view->setVisible(false);
            if(plan.makeTable.isEmpty() && isSelect(plan.sql)) {
                model->execute(db_,statement,parameters); view->setVisible(true);
                feedback->setText(model->rowCount()==1 ? QStringLiteral("1 Datensatz") : QString("%1 Datensätze").arg(model->rowCount()));
            } else {
                const auto definition=linaccess::makeDaoDatabase(db_)->member("CreateQueryDef",{linaccess::VbaValue::string(""),linaccess::VbaValue::string(statement.toUtf8().toStdString())}).object;
                for(auto it=parameters.cbegin();it!=parameters.cend();++it) definition->member("Parameters",{linaccess::VbaValue::string(it.key().toUtf8().toStdString())}).object->assign("Value",linaccess::qtFieldValue(it.value()));
                definition->member("Execute",{});
                const auto count=definition->member("RecordsAffected",{}).asNumber();
                feedback->setText(count==1 ? QStringLiteral("1 Datensatz geändert") : QString("%1 Datensätze geändert").arg(count));
                refreshExplorer();
            }
        } catch(const std::exception& error) { feedback->clear(); messageError(&dialog,QString::fromUtf8(error.what())); }
    });
    connect(save, &QPushButton::clicked, &dialog, [this, name, sql, visual, checkProject, hash, &dialog,old,storedName,expectedSql,pendingOriginal,initialRenderedSql] {
        try {
            checkProject();const auto statement=sql->toPlainText();
            const auto candidate=name->text().trimmed();
            if(candidate.isEmpty() || candidate.size()>64 || !candidate.isValidUtf16() || candidate.contains(QChar::Null) || candidate.contains(QChar(10)) || candidate.contains(QChar(13)))
                throw linaccess::VbaRuntimeError(5,"Ungültiger Abfragename.");
            if(*pendingOriginal) {
                if(candidate!=storedName||tabs_->count()||hasLoadedOverlayDocument(db_))
                    throw linaccess::VbaRuntimeError(3251,"Vor der Änderung einer Originalabfrage alle anderen Datenblätter, Formulare und Berichte schließen.");
                const auto current=linaccess::findImportedQueryCopy(db_,storedName);
                if(!current||*current!=**pendingOriginal)throw linaccess::VbaRuntimeError(3420,"Originalabfrage wurde zwischenzeitlich geändert. Bitte neu öffnen.");
                // Qt's text editor normalizes CRLF. An unchanged save needs
                // no native definition and must not replace the exact bytes.
                if(statement==initialRenderedSql) {completeDesignerSave(dialog,candidate);return;}
                (void)linaccess::storeImportedQueryOverlay(db_,**pendingOriginal,statement);
                pendingOriginal->reset();*expectedSql=statement;name->setReadOnly(true);refreshExplorer();
                for(auto* item:explorer_->findItems(candidate,Qt::MatchExactly|Qt::MatchRecursive,0))if(item->data(0,Qt::UserRole).toString()=="query"){explorer_->setCurrentItem(item);break;}
                tagProjectObject(&dialog,this,db_,"query",candidate);completeDesignerSave(dialog,candidate);return;
            }
            (void)linaccess::compileAccessQuery(statement);
            auto savedName=dialog.property("la_editor_saved_name").toString();if(savedName.isEmpty()) savedName=storedName;
            QJsonObject content=old;const auto revision=linaccess::findNativeDocument(db_,"query",candidate);
            if(expectedSql->has_value()) {
                if(candidate!=savedName || !revision || revision->name!=savedName) throw linaccess::VbaRuntimeError(3420,"Die gespeicherte Abfrage wurde umbenannt oder entfernt.");
                content=QJsonDocument::fromJson(revision->definition.toUtf8()).object();
                if(!content.value("sql").isString() || content.value("sql").toString()!=**expectedSql) throw linaccess::VbaRuntimeError(3420,"Gespeicherter SQL-Entwurf wurde geändert. Bitte neu öffnen.");
            } else {
                if(revision) throw linaccess::VbaRuntimeError(3012,"Der Abfragename existiert bereits.");
                for(const auto& table:tableNames()) if(table.compare(candidate,Qt::CaseInsensitive)==0)
                    throw linaccess::VbaRuntimeError(3010,"Der Name gehört bereits zu einer Tabelle.");
            }
            if(revision&&content.contains("imported_query_overlay")) {
                if(tabs_->count()||hasLoadedOverlayDocument(db_))
                    throw linaccess::VbaRuntimeError(3251,"Vor der Änderung einer Originalabfrage alle Datenblätter, Formulare und Berichte schließen.");
                const auto original=linaccess::importedQuerySourceRevision(db_,candidate);
                if(!original)throw linaccess::VbaRuntimeError(3420,"Originalabfrage fehlt.");
                (void)linaccess::storeImportedQueryOverlay(db_,*original,statement,revision->definition);
                *expectedSql=statement;name->setText(candidate);name->setReadOnly(true);refreshExplorer();
                tagProjectObject(&dialog,this,db_,"query",candidate);completeDesignerSave(dialog,candidate);return;
            }
            content.insert("sql",statement);
            if(visual->value("sql_sha256").toString()==hash(statement))content.insert("visual_query",*visual);else content.remove("visual_query");
            const auto bytes=QString::fromUtf8(QJsonDocument(content).toJson(QJsonDocument::Compact));
            QSqlQuery write(db_);
            if(revision) {
                if(!write.prepare("UPDATE main._la_objects SET definition=? WHERE kind='query' AND name=? AND CAST(definition AS TEXT)=?")) throw linaccess::VbaRuntimeError(3146,"Abfrage konnte nicht vorbereitet werden.");
                write.addBindValue(bytes);write.addBindValue(candidate);write.addBindValue(revision->definition);
            } else {
                if(!write.prepare("INSERT INTO main._la_objects(kind,name,definition) VALUES('query',?,?)")) throw linaccess::VbaRuntimeError(3146,"Abfrage konnte nicht vorbereitet werden.");
                write.addBindValue(candidate);write.addBindValue(bytes);
            }
            if(!write.exec() || write.numRowsAffected()!=1) throw linaccess::VbaRuntimeError(3420,"Abfrage wurde zwischenzeitlich geändert oder konnte nicht gespeichert werden.");
            *expectedSql=statement;name->setText(candidate);name->setReadOnly(true);refreshExplorer();
            tagProjectObject(&dialog,this,db_,"query",candidate);completeDesignerSave(dialog,candidate);
        }catch(const std::exception& error) {messageError(&dialog,QString::fromUtf8(error.what()));}
    });
    trackDesignerChanges(dialog);
    dialog.exec();
}

void MainWindow::editForm(const QString& existingName) {
    if (!hasProject() || QApplication::activeModalWidget() || property("la_module_project_closing").toBool()) return;
    const QPointer<MainWindow> owner=this;const auto identity=db_.databaseName();const auto generation=property("la_project_generation");
    const auto checkProject=[owner,identity,generation]{if(!owner || !owner->db_.isOpen() || owner->db_.databaseName()!=identity || owner->property("la_project_generation")!=generation)throw linaccess::VbaRuntimeError(3420,"Das Formular gehört nicht mehr zum aktuellen Projekt.");};
    auto revision=std::make_shared<std::optional<linaccess::NativeDocumentRevision>>();QJsonObject old;QString canonical;
    if(!existingName.isEmpty()) try {
        *revision=linaccess::findNativeDocument(db_,"form",existingName);
        if(!*revision) throw linaccess::VbaRuntimeError(7874,"Eigenes Formular wurde nicht gefunden.");
        canonical=(**revision).name;
        for(const auto& document:AccessFormPreview::projectDocuments(db_))
            if(document && document->documentKind()==linaccess::AccessDocumentKind::Form && document->documentName().compare(canonical,Qt::CaseInsensitive)==0)
                if(!document->close()) return;
        checkProject();
        if(AccessFormPreview::projectObjectLoaded(db_,linaccess::AccessDocumentKind::Form,canonical)) throw linaccess::VbaRuntimeError(3251,"Formular zuerst vollständig schließen.");
        const auto current=linaccess::findNativeDocument(db_,"form",canonical);
        if(!current || current->name!=canonical || current->definition!=(**revision).definition) throw linaccess::VbaRuntimeError(3420,"Gespeicherter Entwurf wurde geändert. Bitte neu öffnen.");
        const auto decoded=QJsonDocument::fromJson(current->definition.toUtf8());if(!decoded.isObject()) throw linaccess::VbaRuntimeError(3251,"Ungültiger Formularentwurf.");old=decoded.object();
    }catch(const std::exception& error) {if(owner) messageError(this,QString::fromUtf8(error.what()));return;}
    auto visual=std::make_shared<QJsonObject>(old.value("visual_query").toObject());
    auto startView=std::make_shared<QJsonObject>(old.value("start_view").toObject());
    try {(void)linaccess::nativeSourceView(old.value("start_view"));}catch(const std::exception& error){messageError(this,QString::fromUtf8(error.what()));return;}
    auto formOptions=std::make_shared<QJsonObject>(old.value("form_options").toObject());
    try {(void)linaccess::nativeFormOptions(old.value("form_options"),false);}catch(const std::exception& error){messageError(this,QString::fromUtf8(error.what()));return;}
    const auto hash=[](const QString& value){return QString::fromLatin1(QCryptographicHash::hash(value.toUtf8(),QCryptographicHash::Sha256).toHex());};
    QJsonObject formEvents,priorFieldOptions;QMap<QString,QMap<QString,QString>> priorFieldEvents;int formTimerInterval=0;
    QPointer<linaccess::NativeDesignerHistory> history;
    QJsonArray extraControls=old.value("controls").toArray();
    if(old.contains("conditional_formats")&&!old.value("conditional_formats").isObject()){messageError(this,"Ungültiger Katalog für bedingte Formatierung.");return;}
    QJsonObject conditionalDraft=old.value("conditional_formats").toObject();
    if(old.contains("controls") && !old.value("controls").isArray()) {messageError(this,"Ungültiger Steuerelementkatalog.");return;}
    try {
        formEvents=linaccess::nativeEventObject(linaccess::nativeEventOverrides(old.value("events"),linaccess::nativeFormMacroEvents()));formTimerInterval=linaccess::nativeFormTimerInterval(old.value("timer_interval"));
        QStringList names;for(const auto& value:old.value("fields").toArray()) names.append(value.toString());priorFieldEvents=linaccess::nativeFieldEventOverrides(old.value("field_events"),names);priorFieldOptions=linaccess::nativeBoundFieldOptions(old.value("field_options"),names);
    } catch(const std::exception& error) {messageError(this,QString::fromUtf8(error.what()));return;}

    NativeDesignerDialog dialog(this);
    dialog.setObjectName("native-form-designer");
    dialog.setWindowTitle("Formulardesigner — experimentelle VBA-Ereignislaufzeit");
    tagProjectObject(&dialog,this,db_,"form",canonical);
    dialog.resize(820, 690);
    auto* outer = new QVBoxLayout(&dialog);
    auto* name = new QLineEdit(canonical, &dialog);
    name->setObjectName("native-form-name"); name->setPlaceholderText("Formularname");name->setMaxLength(64);name->setReadOnly(!canonical.isEmpty());
    outer->addWidget(name);
    auto* caption=new QLineEdit(old.value("caption").toString(canonical),&dialog);
    caption->setObjectName("native-form-caption"); caption->setPlaceholderText("Formularüberschrift");
    outer->addWidget(caption);
    auto* source = new QComboBox(&dialog); source->setObjectName("native-form-source");
    source->setEditable(true);source->setSizeAdjustPolicy(QComboBox::AdjustToMinimumContentsLengthWithIcon);source->setMinimumContentsLength(24);
    auto sourceNames=tableNames(); sourceNames.append(objectNames("query")); sourceNames.removeDuplicates();
    source->addItem(QString{});source->addItems(sourceNames);
    outer->addWidget(new QLabel("Datenquelle: Tabelle, Abfrage oder SELECT; leer für ein ungebundenes Formular"));
    outer->addWidget(source);auto* sourceDesign=new QPushButton("Datenquelle entwerfen…",&dialog);sourceDesign->setObjectName("native-form-source-design");outer->addWidget(sourceDesign);
    auto* sourceViewButton=new QPushButton("Startfilter und Sortierung…",&dialog);sourceViewButton->setObjectName("native-form-source-view");auto* sourceOptionsRow=new QHBoxLayout;sourceOptionsRow->addWidget(sourceViewButton);
    auto* formOptionsButton=new QPushButton("Dateneingabe, Bearbeitung und Navigation…",&dialog);formOptionsButton->setObjectName("native-form-options");sourceOptionsRow->addWidget(formOptionsButton);outer->addLayout(sourceOptionsRow);
    auto* sourceStatus=new QLabel(&dialog); sourceStatus->setObjectName("native-form-source-status");
    sourceStatus->setWordWrap(true); outer->addWidget(sourceStatus);
    auto* fields = new QListWidget(&dialog); fields->setObjectName("native-form-fields");
    fields->setDragDropMode(QAbstractItemView::InternalMove); fields->setDefaultDropAction(Qt::MoveAction);
    fields->setMaximumHeight(170);
    outer->addWidget(new QLabel("Formularfelder — ziehen für Reihenfolge, F2 für Beschriftung"));
    outer->addWidget(fields);
    auto* geometryRow=new QHBoxLayout();
    outer->addWidget(new QLabel("Ausgewähltes Feld: Position und Größe in Twips"));
    QList<QSpinBox*> geometry;
    const QStringList geometryKeys{"left","top","width","height"};
    const QStringList geometryLabels{"Links","Oben","Breite","Höhe"};
    for(int part=0;part<4;++part) {
        geometryRow->addWidget(new QLabel(geometryLabels[part],&dialog));
        auto* value=new QSpinBox(&dialog); value->setRange(part<2 ? 0 : 1,30000);
        value->setObjectName("native-form-field-"+geometryKeys[part]); value->setEnabled(false);
        geometryRow->addWidget(value); geometry.push_back(value);
        connect(value,&QSpinBox::valueChanged,&dialog,[fields,part,geometryKeys](int number) {
            if(auto* item=fields->currentItem()) {
                auto properties=item->data(Qt::UserRole+1).toJsonObject();
                properties.insert(geometryKeys[part],number); item->setData(Qt::UserRole+1,properties);
            }
        });
    }
    outer->addLayout(geometryRow);
    const auto updateGeometry=[fields,geometry,geometryKeys] {
        auto* item=fields->currentItem(); int ordinal=0;
        for(int row=0;row<fields->row(item);++row) if(fields->item(row)->checkState()==Qt::Checked) ++ordinal;
        const auto properties=item ? item->data(Qt::UserRole+1).toJsonObject() : QJsonObject{};
        const QList<int> defaults{2160,240+ordinal*420,3300,300};
        for(int part=0;part<geometry.size();++part) {
            const QSignalBlocker blocked(geometry[part]);
            geometry[part]->setEnabled(item!=nullptr);
            geometry[part]->setValue(properties.value(geometryKeys[part]).toInt(defaults[part]));
        }
    };
    connect(fields,&QListWidget::currentItemChanged,&dialog,updateGeometry);
    connect(fields,&QListWidget::itemChanged,&dialog,updateGeometry);
    connect(fields->model(),&QAbstractItemModel::rowsMoved,&dialog,updateGeometry);
    auto populate = [this, fields, source, old,sourceStatus,priorFieldEvents,priorFieldOptions,revision] {
        fields->clear(); sourceStatus->clear(); const auto table=source->currentText(); if(table.isEmpty()) {sourceStatus->setText("Ungebundenes Formular — eigene Steuerelemente und VBA verwenden.");return;}
        QStringList available;QMap<QString,linaccess::NativeFieldDisplayProperties> display;QJsonObject inheritedMasks;
        const bool physical=db_.tables(QSql::Tables).contains(table,Qt::CaseInsensitive);
        QString conventionalId;
        try {
            // Keep the familiar default field selection, but an id is a real
            // bindable column, not a reserved form name. Offer it explicitly
            // (AutoNumber read-only is enforced by the actual form runtime).
            for(const auto& column:linaccess::nativeFormSourceColumns(db_,table)) {
                if(physical && column.compare("id",Qt::CaseInsensitive)==0) conventionalId=column;
                else available.append(column);
            }
            if(!conventionalId.isEmpty()) available.append(conventionalId);
            display=linaccess::nativeDocumentInheritedDisplay(db_,table);
            if(physical)inheritedMasks=linaccess::nativeInheritedBoundDateMasks(db_,table);
            if(!physical) sourceStatus->setText(linaccess::nativeFormWritableQuery(db_,table) ? "Abfrageformular: standardmäßig schreibgeschützt, Bearbeitung in den Formularoptionen aktivierbar." : "Abfrageformular: schreibgeschützt; deklarierte Parameter werden beim manuellen Öffnen abgefragt.");
            else if(!linaccess::nativeFormWritableTable(db_,table)) sourceStatus->setText("Archiv-Tabelle: schreibgeschützt.");
        } catch(const linaccess::VbaRuntimeError& error) {
            sourceStatus->setText("Datenquelle nicht verfügbar (Fehler "+QString::number(error.number)+")."); return;
        } catch(...) { sourceStatus->setText("Datenquelle nicht verfügbar."); return; }
        const auto previous=old.value("fields").toArray(); const bool sameSource=old.value("table").toString()==table;
        const auto inheritedPrecision=linaccess::nativeDocumentInheritedPrecision(display);
        const auto saved=revision->has_value()?QJsonDocument::fromJson((**revision).definition.toUtf8()).object():old;
        const bool samePrecisionSource=saved.value("table").toString()==table;
        const auto savedFields=samePrecisionSource?saved.value("fields").toArray():QJsonArray{};
        const auto priorPrecision=samePrecisionSource?saved.value("field_decimal_places").toObject():QJsonObject{};
        const auto captions=sameSource ? old.value("field_captions").toObject() : QJsonObject{};
        QStringList ordered;
        if(sameSource) for(const auto& value:previous) if(available.contains(value.toString()) && !ordered.contains(value.toString())) ordered.push_back(value.toString());
        for(const auto& field:available) if(!ordered.contains(field)) ordered.push_back(field);
        for(const auto& field:ordered) {
            auto inherited=display.value(field.toCaseFolded()).caption.value_or(field);if(inherited.isEmpty()) inherited=field;auto* item=new QListWidgetItem(captions.value(field).toString(inherited),fields);
            item->setData(Qt::UserRole,field); item->setToolTip("Gebundenes Feld: "+field+(display.value(field.toCaseFolded()).description ? "\n"+*display.value(field.toCaseFolded()).description : QString{}));
            if(sameSource) item->setData(Qt::UserRole+1,old.value("field_layout").toObject().value(field).toObject());
            if(sameSource) item->setData(Qt::UserRole+2,linaccess::nativeEventObject(priorFieldEvents.value(field.toCaseFolded())));
            const auto priorFormat=sameSource?old.value("field_formats").toObject().value(field.toCaseFolded()):QJsonValue(QJsonValue::Undefined);
            if(priorFormat.isString()) item->setData(Qt::UserRole+3,priorFormat.toString());
            else if((!sameSource||!previous.contains(field))&&display.value(field.toCaseFolded()).format) item->setData(Qt::UserRole+3,*display.value(field.toCaseFolded()).format);
            if(sameSource&&previous.contains(field))item->setData(Qt::UserRole+4,priorFieldOptions.value(field.toCaseFolded()).toObject());
            else if(inheritedMasks.value(field.toCaseFolded()).isString())
                item->setData(Qt::UserRole+4,QJsonObject{{"input_mask",inheritedMasks.value(field.toCaseFolded())}});
            const auto priorPlaces=savedFields.contains(field)?priorPrecision.value(field.toCaseFolded()):inheritedPrecision.value(field.toCaseFolded());
            if(priorPlaces.isDouble())item->setData(Qt::UserRole+6,linaccess::nativeDocumentPrecisionValue(priorPlaces));
            item->setFlags(item->flags()|Qt::ItemIsUserCheckable|Qt::ItemIsEditable);
            const bool selected=sameSource && !previous.isEmpty() ? previous.contains(field) : field!=conventionalId;
            item->setCheckState(selected ? Qt::Checked : Qt::Unchecked);
        }
    };
    auto* controlsEditor=new QPushButton("Steuerelemente...",&dialog);controlsEditor->setObjectName("native-form-controls");auto* propertyButtons=new QHBoxLayout;propertyButtons->addWidget(controlsEditor);
    connect(controlsEditor,&QPushButton::clicked,&dialog,[&] {
        try {QStringList selected;for(int row=0;row<fields->count();++row) if(fields->item(row)->checkState()==Qt::Checked) selected.append(fields->item(row)->data(Qt::UserRole).toString());
            QVector<QString> types;const auto schema=source->currentText().isEmpty() ? QStringList{} : linaccess::nativeFormSourceColumns(db_,source->currentText(),nullptr,&types);
            QMap<QString,QString> schemaTypes;for(int i=0;i<schema.size()&&i<types.size();++i)schemaTypes.insert(schema[i].toCaseFolded(),types[i]);
            const auto before=extraControls;
            if(linaccess::editNativeFormControls(&dialog,extraControls,selected,schema,name->text().trimmed(),db_,schemaTypes) && extraControls!=before) {dialog.setWindowModified(true);if(history) history->record();}
        }catch(const std::exception& error) {messageError(&dialog,QString::fromUtf8(error.what()));}
    });
    auto* visualLayout=new QPushButton("Visueller Entwurf…",&dialog);visualLayout->setObjectName("native-form-visual-layout");propertyButtons->addWidget(visualLayout);
    connect(visualLayout,&QPushButton::clicked,&dialog,[&] {
        try {
            checkProject();QStringList selected;QList<linaccess::NativeLayoutElement> elements;
            const auto rectangle=[](const QJsonObject& value,const QRect& fallback){return QRect(value.value("left").toInt(fallback.x()),value.value("top").toInt(fallback.y()),value.value("width").toInt(fallback.width()),value.value("height").toInt(fallback.height()));};
            for(int row=0;row<fields->count();++row)if(fields->item(row)->checkState()==Qt::Checked) {
                auto* field=fields->item(row);const auto key=field->data(Qt::UserRole).toString();const int ordinal=selected.size();selected.append(key);
                elements.append({key,field->text(),"TextBox",{},rectangle(field->data(Qt::UserRole+1).toJsonObject(),QRect(2160,240+ordinal*420,3300,300)),QSize(1,1),row,-1});
            }
            QJsonArray selectedJson;QJsonObject optionDraft,lookupDraft;
            for(int row=0;row<fields->count();++row)if(fields->item(row)->checkState()==Qt::Checked) {
                const auto* field=fields->item(row);const auto key=field->data(Qt::UserRole).toString();selectedJson.append(key);
                const auto options=field->data(Qt::UserRole+4).toJsonObject();if(!options.isEmpty())optionDraft.insert(key.toCaseFolded(),options);
                const auto mode=field->data(Qt::UserRole+5).toString();if(!mode.isEmpty())lookupDraft.insert(key.toCaseFolded(),mode);
            }
            const auto saved=revision->has_value()?QJsonDocument::fromJson((**revision).definition.toUtf8()).object():old;
            const auto inherited=linaccess::inheritedNativeFormLookups(db_,source->currentText(),selectedJson,saved,optionDraft,lookupDraft);
            for(auto& element:elements)if(inherited.contains(element.name.toCaseFolded()))element.type="ComboBox";
            QVector<QString> types;const auto schema=source->currentText().isEmpty()?QStringList{}:linaccess::nativeFormSourceColumns(db_,source->currentText(),nullptr,&types);
            QMap<QString,QString> schemaTypes;for(int i=0;i<schema.size()&&i<types.size();++i)schemaTypes.insert(schema[i].toCaseFolded(),types[i]);
            (void)linaccess::nativeFormControls(extraControls,selected,schema,{},name->text().trimmed(),db_,schemaTypes);
            for(int row=0;row<extraControls.size();++row) {
                const auto item=extraControls[row].toObject();const auto type=item.value("type").toString();QSize minimum(1,1);
                if(type=="Subform")minimum=QSize(900,900);if(type=="OptionGroup")minimum=QSize(600,240+360*static_cast<int>(item.value("options").toArray().size()));
                elements.append({item.value("name").toString(),item.value("caption").toString(),type,item.value("container").toString().trimmed(),rectangle(item,QRect(240,240+(selected.size()+row)*420,2200,300)),minimum,-1,row});
            }
            if(elements.isEmpty()){messageError(&dialog,"Wähle zuerst Formularfelder oder füge Steuerelemente hinzu.");return;}
            const auto original=elements;
            const auto geometryObject=[](QJsonObject object,const QRect& rect){object.insert("left",rect.x());object.insert("top",rect.y());object.insert("width",rect.width());object.insert("height",rect.height());return object;};
            const auto candidateControls=[&](const QList<linaccess::NativeLayoutElement>& draft){auto candidate=extraControls;for(int i=0;i<draft.size();++i){const auto& item=draft[i];if(item.controlRow>=0 && item.rect!=original[i].rect)candidate[item.controlRow]=geometryObject(candidate[item.controlRow].toObject(),item.rect);}return candidate;};
            if(history)history->checkpoint();
            if(!linaccess::editNativeFormLayout(&dialog,elements,[&](const auto& draft){(void)linaccess::nativeFormControls(candidateControls(draft),selected,schema,{},name->text().trimmed(),db_,schemaTypes);}))return;
            checkProject();bool changed=false;
            {const QSignalBlocker fieldSignals(fields),modelSignals(fields->model());for(int i=0;i<elements.size();++i)if(elements[i].fieldRow>=0 && elements[i].rect!=original[i].rect){auto* field=fields->item(elements[i].fieldRow);field->setData(Qt::UserRole+1,geometryObject(field->data(Qt::UserRole+1).toJsonObject(),elements[i].rect));changed=true;}}
            const auto next=candidateControls(elements);if(next!=extraControls){extraControls=next;changed=true;}if(changed){updateGeometry();dialog.setWindowModified(true);if(history)history->checkpoint();}
        }catch(const std::exception& error){messageError(&dialog,QString::fromUtf8(error.what()));}
    });
    auto* conditionalEditor=new QPushButton("Bedingte Formatierung…",&dialog);conditionalEditor->setObjectName("native-form-conditional");propertyButtons->addWidget(conditionalEditor);
    connect(conditionalEditor,&QPushButton::clicked,&dialog,[&]{
        try{
            checkProject();QJsonArray chosen;QJsonObject options,overrides;
            for(int i=0;i<fields->count();++i)if(fields->item(i)->checkState()==Qt::Checked){
                const auto* item=fields->item(i);const auto key=item->data(Qt::UserRole).toString();chosen.append(key);
                const auto properties=item->data(Qt::UserRole+4).toJsonObject();if(!properties.isEmpty())options.insert(key.toCaseFolded(),properties);
                const auto mode=item->data(Qt::UserRole+5).toString();if(!mode.isEmpty())overrides.insert(key.toCaseFolded(),mode);
            }
            const auto prior=revision->has_value()?QJsonDocument::fromJson((**revision).definition.toUtf8()).object():old;
            const auto lookups=linaccess::inheritedNativeFormLookups(db_,source->currentText(),chosen,prior,options,overrides);
            QJsonObject draft{{"table",source->currentText()},{"fields",chosen},{"controls",extraControls},{"field_options",options},{"field_lookups",lookups}};
            if(auto* code=dialog.findChild<QPlainTextEdit*>("native-form-vba"))draft.insert("vba",code->toPlainText());
            if(!formOptions->isEmpty())draft.insert("form_options",*formOptions);
            // The final save validates the complete design again, including current VBA and bindings.
            const auto stored=linaccess::nativeStoredForm(name->text().trimmed(),draft,db_);auto layout=linaccess::parseAccessFormLayout(QString::fromUtf8(stored.layout));
            auto edited=linaccess::editNativeConditionalDesign(&dialog,layout,conditionalDraft);checkProject();
            if(edited&&*edited!=conditionalDraft){conditionalDraft=*edited;dialog.setWindowModified(true);if(history)history->record();}
        }catch(const std::exception& e){messageError(&dialog,QString::fromUtf8(e.what()));}
    });
    auto* eventEditor=new QPushButton("Ereignisse zuordnen...",&dialog);eventEditor->setObjectName("native-form-event-bindings");propertyButtons->addWidget(eventEditor);
    auto* fieldEditor=new QPushButton("Feldeigenschaften…",&dialog);fieldEditor->setObjectName("native-form-field-properties");propertyButtons->addWidget(fieldEditor);outer->addLayout(propertyButtons);
    connect(eventEditor,&QPushButton::clicked,&dialog,[&] {
        QStringList chosen;QMap<QString,QJsonObject> bindings;
        for(int row=0;row<fields->count();++row) if(fields->item(row)->checkState()==Qt::Checked) {const auto field=fields->item(row)->data(Qt::UserRole).toString();chosen.append(field);const auto events=fields->item(row)->data(Qt::UserRole+2).toJsonObject();if(!events.isEmpty()) bindings.insert(field.toCaseFolded(),events);}
        const auto beforeForm=formEvents;const auto beforeFields=bindings;const int beforeInterval=formTimerInterval;
        try {if(linaccess::editNativeFormEvents(&dialog,formEvents,bindings,formTimerInterval,chosen,objectNames("macro"))) {
            for(int row=0;row<fields->count();++row) if(fields->item(row)->checkState()==Qt::Checked) {const auto events=bindings.value(fields->item(row)->data(Qt::UserRole).toString().toCaseFolded());if(events!=fields->item(row)->data(Qt::UserRole+2).toJsonObject()) fields->item(row)->setData(Qt::UserRole+2,events);}
            if(formEvents!=beforeForm || bindings!=beforeFields || formTimerInterval!=beforeInterval) {dialog.setWindowModified(true);if(auto* status=dialog.findChild<QLabel*>("native-designer-save-status")) status->setText("Nicht gespeicherte Änderungen");}
            if(history && (formEvents!=beforeForm || bindings!=beforeFields || formTimerInterval!=beforeInterval)) history->record();
        }} catch(const std::exception& error) {messageError(&dialog,QString::fromUtf8(error.what()));}
    });
    connect(source, &QComboBox::currentTextChanged, &dialog, populate);
    if (!old.isEmpty()) source->setCurrentText(old.value("table").toString());
    populate();
    outer->addWidget(new QLabel(
        "VBA-Modul — experimenteller Teilinterpreter für wenige Form-/Button-Ereignisse; "
        "keine vollständige Microsoft-VBA-Kompatibilität"));
    auto* vba = new QPlainTextEdit(&dialog); vba->setObjectName("native-form-vba");
    vba->setPlaceholderText("Private Sub Form_Load()\n    MsgBox \"Hallo\"\nEnd Sub");
    vba->setPlainText(old.value("vba").toString());
    auto importedBytes = std::make_shared<QByteArray>(QByteArray::fromBase64(
        old.value("original_vba_base64").toString().toLatin1()));
    outer->addWidget(vba, 1);
    auto* row = new QHBoxLayout();
    auto* importBas = addButton(row, ".bas/.cls laden");
    auto* importBridge = addButton(row, "VBA aus Bridge übernehmen");
    auto* analyze = addButton(row, "VBA analysieren");
    auto* save = addButton(row, "Formular speichern"); save->setObjectName("native-form-save");
    outer->addLayout(row);
    installDesignerSaveShortcut(dialog,save);
    auto* findings = new QTextBrowser(&dialog);
    findings->setMaximumHeight(105);
    outer->addWidget(findings);
    connect(importBas, &QPushButton::clicked, &dialog, [this, vba, importedBytes] {
        const auto path = QFileDialog::getOpenFileName(this, "VBA-Modul laden", {}, "VBA (*.bas *.cls *.txt)");
        if (path.isEmpty()) return;
        QFile file(path);
        if (!file.open(QIODevice::ReadOnly)) { messageError(this, file.errorString()); return; }
        *importedBytes = file.readAll();
        vba->setPlainText(linaccess::decodeVbaSource(*importedBytes));
        QMessageBox::information(this, "Original gesichert",
            "Die Originalbytes des VBA-Moduls werden zusätzlich zur Textansicht gespeichert. "
            "UTF-8, UTF-16LE und Windows-1252 werden zur Anzeige erkannt. "
            "Andere historische Windows-Codepages müssen ggf. manuell geprüft werden.");
    });
    connect(importBridge, &QPushButton::clicked, &dialog, [this, vba, importedBytes] {
        QSqlQuery query(db_);
        if (!query.exec("SELECT id,name FROM _la_access_artifacts WHERE kind='vba' "
                        "AND status='source_only' AND length(source_bytes)>0 ORDER BY name")) {
            messageError(this, query.lastError().text());
            return;
        }
        QStringList choices;
        QVector<int> ids;
        while (query.next()) {
            ids.append(query.value(0).toInt());
            choices << query.value(1).toString() + " (#" + query.value(0).toString() + ")";
        }
        if (choices.isEmpty()) {
            QMessageBox::information(this, "VBA", "Noch keine VBA-Module aus einer Access-Bridge importiert.");
            return;
        }
        bool confirmed = false;
        const auto name = QInputDialog::getItem(this, "Access-VBA auswählen",
            "Importierte VBA-Quelle (Originalbytes bleiben erhalten)", choices, 0, false, &confirmed);
        if (!confirmed) return;
        const auto index = choices.indexOf(name);
        if (index < 0) return;
        query.prepare("SELECT source_bytes FROM _la_access_artifacts WHERE id=?");
        query.addBindValue(ids[index]);
        if (!query.exec() || !query.next()) { messageError(this, "VBA-Quelle verschwunden"); return; }
        *importedBytes = query.value(0).toByteArray();
        vba->setPlainText(linaccess::decodeVbaSource(*importedBytes));
    });
    connect(analyze, &QPushButton::clicked, &dialog, [vba, findings] {
        const auto result = linaccess::analyzeVba(vba->toPlainText().toUtf8().toStdString());
        QStringList lines;
        lines << "Prozeduren: " + QString::number(result.procedures.size());
        for (const auto& proc : result.procedures) {
            lines << QString::fromStdString(proc.kind) + " " + QString::fromStdString(proc.name)
                   + " (Zeile " + QString::number(proc.line) + ")";
        }
        for (const auto& issue : result.compatibilityFlags)
            lines << "Noch nicht implementierte Abhängigkeit: " + QString::fromStdString(issue);
        findings->setPlainText(lines.join('\n'));
    });
    connect(save, &QPushButton::clicked, &dialog, [this, &dialog, name, caption, source, fields, vba, importedBytes,old,&formEvents,&formTimerInterval,&history,&extraControls,&conditionalDraft,visual,hash,checkProject,revision,startView,formOptions] {
        try{checkProject();}catch(const std::exception& error){messageError(&dialog,QString::fromUtf8(error.what()));return;}
        QJsonArray chosen; QJsonObject captions,positions,eventBindings,fieldOptions,editedFormats,lookupOverrides,places;
        for(int index=0;index<fields->count();++index) if(fields->item(index)->checkState()==Qt::Checked) {
            const auto field=fields->item(index)->data(Qt::UserRole).toString(); chosen.append(field); captions.insert(field,fields->item(index)->text());
            const auto position=fields->item(index)->data(Qt::UserRole+1).toJsonObject();
            if(!position.isEmpty()) positions.insert(field,position);
            const auto events=fields->item(index)->data(Qt::UserRole+2).toJsonObject();if(!events.isEmpty()) eventBindings.insert(field.toCaseFolded(),events);
            const auto format=fields->item(index)->data(Qt::UserRole+3);if(format.isValid()) editedFormats.insert(field.toCaseFolded(),format.toString());
            const auto options=fields->item(index)->data(Qt::UserRole+4).toJsonObject();if(!options.isEmpty()) fieldOptions.insert(field.toCaseFolded(),options);
            const auto lookup=fields->item(index)->data(Qt::UserRole+5).toString();if(!lookup.isEmpty())lookupOverrides.insert(field.toCaseFolded(),lookup);
            if(const auto precision=fields->item(index)->data(Qt::UserRole+6);precision.isValid())places.insert(field.toCaseFolded(),precision.toInt());

        }
        auto content=revision->has_value() ? QJsonDocument::fromJson((**revision).definition.toUtf8()).object() : old;
        const bool sameFormatSource=content.value("table").toString()==source->currentText();
        const auto previousFormats=sameFormatSource ? content.value("field_formats").toObject() : QJsonObject{};
        QJsonObject formats;QMap<QString,linaccess::NativeFieldDisplayProperties> inherited;
        try {if(!source->currentText().isEmpty()) inherited=linaccess::nativeDocumentInheritedDisplay(db_,source->currentText());}catch(const std::exception& error) {messageError(&dialog,QString::fromUtf8(error.what()));return;}
        for(const auto& value:chosen) {const auto key=value.toString().toCaseFolded();if(editedFormats.contains(key)) formats.insert(key,editedFormats.value(key));else if(previousFormats.contains(key)) formats.insert(key,previousFormats.value(key));else if((!sameFormatSource||!content.value("fields").toArray().contains(value))&&inherited.value(key).format) formats.insert(key,*inherited.value(key).format);}
        content.insert("field_formats",formats);if(places.isEmpty())content.remove("field_decimal_places");else content.insert("field_decimal_places",places);if(fieldOptions.isEmpty()) content.remove("field_options");else content.insert("field_options",fieldOptions);
        try {
            const auto lookups=linaccess::inheritedNativeFormLookups(db_,source->currentText(),chosen,content,fieldOptions,lookupOverrides);
            if(lookups.isEmpty())content.remove("field_lookups");else content.insert("field_lookups",lookups);
        }catch(const std::exception& error){messageError(&dialog,QString::fromUtf8(error.what()));return;}
        // Preserve the saved independent datasheet format on ordinary
        // geometry/caption edits, but never apply it to a different source
        // or a different set of bound fields.
        if(content.contains("datasheet_layout")) {
            QSet<QString> priorFields,newFields;
            for(const auto& field:content.value("fields").toArray())priorFields.insert(field.toString());
            for(const auto& field:chosen)newFields.insert(field.toString());
            if(!sameFormatSource||priorFields!=newFields)content.remove("datasheet_layout");
        }
        content.insert("table",source->currentText()); content.insert("fields",chosen);
        if(formOptions->isEmpty()) content.remove("form_options");else content.insert("form_options",*formOptions);
        if(startView->isEmpty()) content.remove("start_view");else content.insert("start_view",*startView);
        if(visual->value("sql_sha256").toString()==hash(source->currentText()))content.insert("visual_query",*visual);else content.remove("visual_query");
        content.insert("caption",caption->text()); content.insert("field_captions",captions); content.insert("vba",vba->toPlainText());
        content.insert("field_layout",positions);
        content.insert("controls",extraControls);
        if(conditionalDraft.isEmpty())content.remove("conditional_formats");else content.insert("conditional_formats",conditionalDraft);
        content.insert("events",formEvents);content.insert("field_events",eventBindings);content.insert("timer_interval",formTimerInterval);
        content.insert("original_vba_base64",QString::fromLatin1(importedBytes->toBase64())); content.insert("language","vba_subset_experimental");
        try {
            const auto candidate=name->text().trimmed();
            (void)linaccess::nativeStoredForm(candidate,content,db_);checkProject();
            if(AccessFormPreview::projectObjectLoaded(db_,linaccess::AccessDocumentKind::Form,candidate)) throw linaccess::VbaRuntimeError(3251,"Formular zuerst schließen.");
            *revision=linaccess::storeNativeDesign(db_,"form",candidate,content,*revision);
            // The refresh/disable choice is a one-shot draft action. The
            // resulting saved snapshot (or absence) is the new form design.
            {const QSignalBlocker blockFields(fields),blockModel(fields->model());
                for(int row=0;row<fields->count();++row)fields->item(row)->setData(Qt::UserRole+5,QVariant{});}
            name->setText((**revision).name);name->setReadOnly(true);refreshExplorer();
            tagProjectObject(&dialog,this,db_,"form",(**revision).name);completeDesignerSave(dialog,(**revision).name);
            if(history) history->markSaved();
        }catch(const std::exception& error) {messageError(&dialog,QString::fromUtf8(error.what()));}
    });
    trackDesignerChanges(dialog);
    auto* historyButtons=new QHBoxLayout;outer->insertLayout(2,historyButtons);
    const auto capture=[name,caption,source,fields,vba,importedBytes,&formEvents,&formTimerInterval,&extraControls,&conditionalDraft,visual,checkProject,startView,formOptions] {
        checkProject();
        QJsonArray items;
        for(int row=0;row<fields->count();++row) {
            const auto* item=fields->item(row);
            QJsonObject properties{{"field",item->data(Qt::UserRole).toString()},{"caption",item->text()},
                {"checked",item->checkState()==Qt::Checked},{"layout",item->data(Qt::UserRole+1).toJsonObject()},
                {"events",item->data(Qt::UserRole+2).toJsonObject()},{"options",item->data(Qt::UserRole+4).toJsonObject()},{"tooltip",item->toolTip()}};
            if(const auto format=item->data(Qt::UserRole+3);format.isValid())properties.insert("format",format.toString());
            const auto lookup=item->data(Qt::UserRole+5).toString();if(!lookup.isEmpty())properties.insert("lookup_override",lookup);
            if(const auto precision=item->data(Qt::UserRole+6);precision.isValid())properties.insert("decimal_places",precision.toInt());
            items.append(properties);
        }
        return QJsonObject{{"name",name->text()},{"caption",caption->text()},{"source",source->currentText()},
            {"fields",items},{"vba",vba->toPlainText()},{"original_vba",QString::fromLatin1(importedBytes->toBase64())},
            {"events",formEvents},{"timer_interval",formTimerInterval},{"controls",extraControls},{"conditional_formats",conditionalDraft},{"visual_query",*visual},{"start_view",*startView},{"form_options",*formOptions}};
    };
    const auto restore=[name,caption,source,fields,vba,importedBytes,findings,updateGeometry,populate,&formEvents,&formTimerInterval,&extraControls,&conditionalDraft,visual,checkProject,startView,formOptions](const QJsonObject& state) {
        checkProject();*visual=state.value("visual_query").toObject();*startView=state.value("start_view").toObject();*formOptions=state.value("form_options").toObject();
        const QSignalBlocker blockName(name),blockCaption(caption),blockSource(source),blockFields(fields),blockModel(fields->model()),blockCode(vba);
        const auto current=fields->currentItem() ? fields->currentItem()->data(Qt::UserRole).toString() : QString{};
        if(!name->isReadOnly()) name->setText(state.value("name").toString());caption->setText(state.value("caption").toString());
        source->setCurrentText(state.value("source").toString());populate();fields->clear();
        int selection=-1;
        for(const auto& value:state.value("fields").toArray()) {
            const auto item=value.toObject();auto* entry=new QListWidgetItem(item.value("caption").toString(),fields);
            entry->setData(Qt::UserRole,item.value("field").toString());entry->setData(Qt::UserRole+1,item.value("layout").toObject());
            entry->setData(Qt::UserRole+2,item.value("events").toObject());entry->setToolTip(item.value("tooltip").toString());
            if(item.value("format").isString())entry->setData(Qt::UserRole+3,item.value("format").toString());
            entry->setData(Qt::UserRole+4,item.value("options").toObject());
            if(item.value("lookup_override").isString())entry->setData(Qt::UserRole+5,item.value("lookup_override").toString());
            if(item.value("decimal_places").isDouble())entry->setData(Qt::UserRole+6,linaccess::nativeDocumentPrecisionValue(item.value("decimal_places")));
            entry->setFlags(entry->flags()|Qt::ItemIsUserCheckable|Qt::ItemIsEditable);entry->setCheckState(item.value("checked").toBool() ? Qt::Checked : Qt::Unchecked);
            if(item.value("field").toString()==current) selection=fields->row(entry);
        }
        fields->setCurrentRow(selection>=0 ? selection : fields->count() ? 0 : -1);updateGeometry();
        vba->setPlainText(state.value("vba").toString());*importedBytes=QByteArray::fromBase64(state.value("original_vba").toString().toLatin1());
        formEvents=state.value("events").toObject();formTimerInterval=state.value("timer_interval").toInt();extraControls=state.value("controls").toArray();conditionalDraft=state.value("conditional_formats").toObject();findings->clear();
    };
    const auto checkRevert=[this,revision,checkProject]{
        checkProject();if(!revision->has_value())throw linaccess::VbaRuntimeError(3420,"Kein gespeicherter Formularentwurf verfügbar.");
        const auto current=linaccess::findNativeDocument(db_,"form",(**revision).name);
        if(!current||current->name!=(**revision).name||current->definition!=(**revision).definition)
            throw linaccess::VbaRuntimeError(3420,"Gespeicherter Formularentwurf wurde geändert. Bitte neu öffnen.");
    };
    history=new linaccess::NativeDesignerHistory(dialog,*historyButtons,capture,restore,20,checkRevert);
    connect(sourceViewButton,&QPushButton::clicked,&dialog,[this,&dialog,source,startView,formOptions,checkProject,history] {
        try {checkProject();const auto captured=source->currentText();const auto result=editSourceView(&dialog,*startView,[&](const auto& settings){checkProject();if(source->currentText()!=captured) throw linaccess::VbaRuntimeError(3420,"Datenquelle wurde geändert.");linaccess::validateNativeSourceView(db_,captured,settings,false);
            if(!formOptions->isEmpty()) {
                const bool table=linaccess::nativeFormWritableTable(db_,captured);
                const auto options=linaccess::nativeFormOptions(*formOptions,table);
                const bool query=!table && linaccess::nativeFormWritableQuery(db_,captured);
                const bool full=query&&linaccess::nativeFormUnfilteredQuery(db_,captured);
                linaccess::validateNativeFormOptions(options,table,settings,query,full,query && linaccess::nativeFormCompleteProjection(db_,captured),
                    linaccess::nativeEntryStartViewProof(db_,captured,options,settings,table,full));
            }});checkProject();if(result && *result!=*startView) {*startView=*result;dialog.setWindowModified(true);if(history) history->record();}}
        catch(const std::exception& error){messageError(&dialog,QString::fromUtf8(error.what()));}
    });
    connect(formOptionsButton,&QPushButton::clicked,&dialog,[this,&dialog,source,startView,formOptions,checkProject,history] {
        try {
            checkProject();const auto captured=source->currentText();const bool writable=linaccess::nativeFormWritableTable(db_,captured);
            const bool writableQuery=!writable && linaccess::nativeFormWritableQuery(db_,captured);
            const bool fullQueryWrites=writableQuery && linaccess::nativeFormUnfilteredQuery(db_,captured);
            const bool completeProjection=writableQuery && linaccess::nativeFormCompleteProjection(db_,captured);
            const auto result=editFormOptions(&dialog,*formOptions,writable,writableQuery,fullQueryWrites,completeProjection,[&](const auto& settings) {
                checkProject();if(source->currentText()!=captured || linaccess::nativeFormWritableTable(db_,captured)!=writable) throw linaccess::VbaRuntimeError(3420,"Datenquelle wurde geändert.");
                const auto view=linaccess::nativeSourceView(startView->isEmpty()?QJsonValue(QJsonValue::Undefined):QJsonValue(*startView));
                const bool full=fullQueryWrites&&linaccess::nativeFormUnfilteredQuery(db_,captured);
                linaccess::validateNativeFormOptions(settings,writable,view,writableQuery && linaccess::nativeFormWritableQuery(db_,captured),full,completeProjection && linaccess::nativeFormCompleteProjection(db_,captured),
                    linaccess::nativeEntryStartViewProof(db_,captured,settings,view,writable,full));
            });
            checkProject();if(result && *result!=*formOptions) {*formOptions=*result;dialog.setWindowModified(true);if(history) history->record();}
        }catch(const std::exception& error){messageError(&dialog,QString::fromUtf8(error.what()));}
    });
    connect(fieldEditor,&QPushButton::clicked,&dialog,[this,&dialog,source,fields,checkProject,history,updateGeometry] {
        try {
            checkProject();const auto captured=source->currentText();const auto shape=documentFieldShape(db_,captured);
            QList<DocumentFieldRow> rows;
            const auto selected=[&] {QStringList result;for(int i=0;i<fields->count();++i) if(fields->item(i)->checkState()==Qt::Checked) result.append(fields->item(i)->data(Qt::UserRole).toString());return result;};
            const auto names=selected();
            for(int i=0;i<fields->count();++i) if(fields->item(i)->checkState()==Qt::Checked) {
                auto* item=fields->item(i);const auto name=item->data(Qt::UserRole).toString();const auto position=shape.columns.indexOf(name);
                if(position<0) throw linaccess::VbaRuntimeError(3420,"Formularfeld wurde geändert.");
                const auto format=item->data(Qt::UserRole+3);
                const auto places=item->data(Qt::UserRole+6);
                rows.append({name,shape.types.value(position),item->text(),format.isValid()?std::optional<QString>(format.toString()):std::nullopt,item->data(Qt::UserRole+4).toJsonObject(),item->data(Qt::UserRole+5).toString(),places.isValid()?std::optional<int>(places.toInt()):std::nullopt});
            }
            const auto edited=editDocumentFields(&dialog,rows,true);if(!edited)return;
            checkProject();const auto now=documentFieldShape(db_,captured);
            if(captured!=source->currentText() || names!=selected() || now.source!=shape.source || now.columns!=shape.columns || now.types!=shape.types)
                throw linaccess::VbaRuntimeError(3420,"Formulardatenquelle wurde geändert.");
            bool changed=false;int index=0;
            {const QSignalBlocker blockFields(fields),blockModel(fields->model());
                for(int i=0;i<fields->count();++i) if(fields->item(i)->checkState()==Qt::Checked) {
                    const auto& row=(*edited)[index];const auto& prior=rows[index++];auto* item=fields->item(i);
                    if(row.caption!=prior.caption || row.format!=prior.format || row.options!=prior.options || row.lookupMode!=prior.lookupMode || row.decimalPlaces!=prior.decimalPlaces) {
                        changed=true;item->setText(row.caption);item->setData(Qt::UserRole+3,row.format?QVariant(*row.format):QVariant{});item->setData(Qt::UserRole+4,row.options);item->setData(Qt::UserRole+5,row.lookupMode.isEmpty()?QVariant{}:QVariant(row.lookupMode));item->setData(Qt::UserRole+6,row.decimalPlaces?QVariant(*row.decimalPlaces):QVariant{});
                    }
                }
            }
            if(changed) {updateGeometry();dialog.setWindowModified(true);if(history)history->record();}
        }catch(const std::exception& error){messageError(&dialog,QString::fromUtf8(error.what()));}
    });
    const auto record=[history] {if(history) history->record();};
    connect(name,&QLineEdit::textChanged,history,record);connect(caption,&QLineEdit::textChanged,history,record);
    connect(source,&QComboBox::currentTextChanged,history,record);connect(vba,&QPlainTextEdit::textChanged,history,record);
    connect(fields->model(),&QAbstractItemModel::dataChanged,history,record);
    connect(fields->model(),&QAbstractItemModel::rowsInserted,history,record);connect(fields->model(),&QAbstractItemModel::rowsRemoved,history,record);
    connect(fields->model(),&QAbstractItemModel::rowsMoved,history,record);
    connect(sourceDesign,&QPushButton::clicked,&dialog,[this,source,visual,hash,checkProject,history,&dialog]{
        try{checkProject();const auto originalSql=source->currentText();auto initial=visual->value("sql_sha256").toString()==hash(originalSql) ? visual->value("design").toObject() : QJsonObject{};if(initial.isEmpty())if(const auto reversed=linaccess::nativeQueryDesignFromSql(db_,originalSql))initial=reversed->state;
            const auto edited=linaccess::editNativeQueryDesign(&dialog,db_,initial,checkProject,false,false,originalSql);checkProject();if(!edited)return;
            const QJsonObject metadata{{"sql_sha256",hash(edited->sql)},{"design",edited->state}};if(*visual==metadata && source->currentText()==edited->sql)return;
            *visual=metadata;source->setCurrentText(edited->sql);if(history)history->record();
        }catch(const std::exception& error){messageError(&dialog,QString::fromUtf8(error.what()));}
    });
    dialog.exec();
}

void MainWindow::runForm(const QString& name) {
    if (!hasProject() || !finishActiveDataEditors()) return;
    try {
        const auto revision=linaccess::findNativeDocument(db_,"form",name);
        const QPointer<MainWindow> owner=this;const auto identity=db_.databaseName();const auto generation=property("la_project_generation");
        const auto guard=[owner,identity,generation,revision] {
            if(!owner || !owner->db_.isOpen() || owner->db_.databaseName()!=identity || owner->property("la_project_generation")!=generation || !revision)
                throw linaccess::VbaRuntimeError(3420,"Projekt oder Dokument wurde geändert.");
            const auto now=linaccess::findNativeDocument(owner->db_,revision->kind,revision->name);
            if(!now || now->name!=revision->name || now->definition!=revision->definition) throw linaccess::VbaRuntimeError(3420,"Gespeicherter Entwurf wurde während des Öffnens geändert.");
        };
        const auto form=linaccess::loadNativeStoredForm(db_,name);
        if(!form) throw linaccess::VbaRuntimeError(2102,"Gespeichertes Formular ist nicht verfügbar.");
        (void)AccessFormPreview::showDocument(linaccess::AccessDocumentKind::Form,form->name,form->layout,form->code,db_,this,std::nullopt,guard);
    } catch(const std::exception& error) { messageError(this,QString::fromUtf8(error.what())); }
}

void MainWindow::runReport(const QString& name) {
    if (!hasProject() || !finishActiveDataEditors()) return;
    try {
        const auto revision=linaccess::findNativeDocument(db_,"report",name);
        const QPointer<MainWindow> owner=this;const auto identity=db_.databaseName();const auto generation=property("la_project_generation");
        const auto guard=[owner,identity,generation,revision] {
            if(!owner || !owner->db_.isOpen() || owner->db_.databaseName()!=identity || owner->property("la_project_generation")!=generation || !revision)
                throw linaccess::VbaRuntimeError(3420,"Projekt oder Dokument wurde geändert.");
            const auto now=linaccess::findNativeDocument(owner->db_,revision->kind,revision->name);
            if(!now || now->name!=revision->name || now->definition!=revision->definition) throw linaccess::VbaRuntimeError(3420,"Gespeicherter Entwurf wurde während des Öffnens geändert.");
        };
        const auto report=linaccess::loadNativeStoredReport(db_,name);
        if (!report) throw linaccess::VbaRuntimeError(2103,"Gespeicherter Bericht ist nicht verfügbar.");
        (void)AccessFormPreview::showDocument(linaccess::AccessDocumentKind::Report,report->name,report->layout,report->code,db_,this,report->recordSource,guard);
    } catch(const std::exception& error) { messageError(this,QString::fromUtf8(error.what())); }
}
void MainWindow::editReport(const QString& existingName) {
    if (!hasProject() || QApplication::activeModalWidget() || property("la_module_project_closing").toBool()) return;
    const QPointer<MainWindow> owner=this;const auto identity=db_.databaseName();const auto generation=property("la_project_generation");
    const auto checkProject=[owner,identity,generation]{if(!owner || !owner->db_.isOpen() || owner->db_.databaseName()!=identity || owner->property("la_project_generation")!=generation)throw linaccess::VbaRuntimeError(3420,"Der Bericht gehört nicht mehr zum aktuellen Projekt.");};
    auto revision=std::make_shared<std::optional<linaccess::NativeDocumentRevision>>();QJsonObject old;QString canonical;
    if(!existingName.isEmpty()) try {
        *revision=linaccess::findNativeDocument(db_,"report",existingName);
        if(!*revision) throw linaccess::VbaRuntimeError(7874,"Eigener Bericht wurde nicht gefunden.");
        canonical=(**revision).name;
        for(const auto& document:AccessFormPreview::projectDocuments(db_))
            if(document && document->documentKind()==linaccess::AccessDocumentKind::Report && document->documentName().compare(canonical,Qt::CaseInsensitive)==0)
                if(!document->close()) return;
        checkProject();
        if(AccessFormPreview::projectObjectLoaded(db_,linaccess::AccessDocumentKind::Report,canonical)) throw linaccess::VbaRuntimeError(3251,"Bericht zuerst vollständig schließen.");
        const auto current=linaccess::findNativeDocument(db_,"report",canonical);
        if(!current || current->name!=canonical || current->definition!=(**revision).definition) throw linaccess::VbaRuntimeError(3420,"Gespeicherter Entwurf wurde geändert. Bitte neu öffnen.");
        const auto decoded=QJsonDocument::fromJson(current->definition.toUtf8());if(!decoded.isObject()) throw linaccess::VbaRuntimeError(3251,"Ungültiger Berichtsentwurf.");old=decoded.object();
    }catch(const std::exception& error) {if(owner) messageError(this,QString::fromUtf8(error.what()));return;}
    auto visual=std::make_shared<QJsonObject>(old.value("visual_query").toObject());
    // Draft metadata belongs to the design state, not the current saved
    // revision used for compare-and-swap. Page setup is external to this
    // designer and always follows the latest saved revision.
    auto draftBase=std::make_shared<QJsonObject>(old);draftBase->remove("page_setup");
    QPointer<linaccess::NativeDesignerHistory> history;
    const auto hash=[](const QString& value){return QString::fromLatin1(QCryptographicHash::hash(value.toUtf8(),QCryptographicHash::Sha256).toHex());};
    NativeDesignerDialog dialog(this); dialog.setObjectName("native-report-designer");
    dialog.setWindowTitle("Berichtsentwurf"); tagProjectObject(&dialog,this,db_,"report",canonical); dialog.resize(930,720);
    auto* outer=new QVBoxLayout(&dialog);
    auto* name=new QLineEdit(canonical,&dialog); name->setObjectName("native-report-name"); name->setPlaceholderText("Berichtname");name->setMaxLength(64);name->setReadOnly(!canonical.isEmpty()); outer->addWidget(name);
    auto* title=new QLineEdit(old.value("title").toString(),&dialog); title->setObjectName("native-report-title"); title->setPlaceholderText("Überschrift"); outer->addWidget(title);
    auto* sql=new QPlainTextEdit(&dialog); sql->setObjectName("native-report-sql"); sql->setPlaceholderText("SQL-Datenquelle des Berichts"); sql->setPlainText(old.value("sql").toString()); outer->addWidget(sql,1);
    auto* design=new QPushButton("Datenquelle entwerfen…",&dialog);design->setObjectName("native-report-source-design");outer->addWidget(design);
    connect(design,&QPushButton::clicked,&dialog,[this,sql,visual,checkProject,hash,&dialog,&history]{
        try{checkProject();if(history)history->checkpoint();const auto originalSql=sql->toPlainText();auto initial=visual->value("sql_sha256").toString()==hash(originalSql) ? visual->value("design").toObject() : QJsonObject{};if(initial.isEmpty())if(const auto reversed=linaccess::nativeQueryDesignFromSql(db_,originalSql))initial=reversed->state;
            const auto edited=linaccess::editNativeQueryDesign(&dialog,db_,initial,checkProject,false,false,originalSql);checkProject();if(!edited)return;
            const QJsonObject metadata{{"sql_sha256",hash(edited->sql)},{"design",edited->state}};
            if(*visual==metadata&&sql->toPlainText()==edited->sql)return;
            *visual=metadata;auto cursor=sql->textCursor();cursor.beginEditBlock();cursor.select(QTextCursor::Document);cursor.insertText(edited->sql);cursor.endEditBlock();
            dialog.setWindowModified(true);if(history)history->checkpoint();
        }catch(const std::exception& error){messageError(&dialog,QString::fromUtf8(error.what()));}
    });
    if(old.contains("groups") && !old.value("groups").isArray()) {messageError(this,"Die gespeicherte Gruppierung ist ungültig.");return;}
    auto* dateGrouping=new QComboBox(&dialog);dateGrouping->setObjectName("native-report-date-grouping");
    dateGrouping->addItem("Datumsgruppen: nicht festgelegt",-1);dateGrouping->addItem("Datumsgruppen: US (Sonntag–Samstag)",0);dateGrouping->addItem("Datumsgruppen: Systemeinstellung",1);
    const auto previousDateGrouping=old.value("date_grouping");
    if(!previousDateGrouping.isUndefined() && (!previousDateGrouping.isDouble() || (previousDateGrouping.toDouble()!=0 && previousDateGrouping.toDouble()!=1))) {messageError(this,"Ungültige Datumsgruppierung.");return;}
    dateGrouping->setCurrentIndex(dateGrouping->findData(previousDateGrouping.toInt(-1)));dateGrouping->setToolTip("Wochen: nur ausdrücklich gewählte US-Einstellung, Intervall 1; Jahresgrenzen bleiben ungeprüft.");outer->addWidget(dateGrouping);
    auto startView=std::make_shared<QJsonObject>(old.value("start_view").toObject());
    try {(void)linaccess::nativeSourceView(old.value("start_view"));}catch(const std::exception& error){messageError(this,QString::fromUtf8(error.what()));return;}
    auto displayDraft=std::make_shared<QJsonObject>();auto layoutDraft=std::make_shared<QJsonObject>();
    auto* sourceViewButton=new QPushButton("Startfilter und Sortierung…",&dialog);sourceViewButton->setObjectName("native-report-source-view");
    auto* fieldEditor=new QPushButton("Feldeigenschaften…",&dialog);fieldEditor->setObjectName("native-report-field-properties");
    auto* reportLayout=new QPushButton("Visueller Detailentwurf…",&dialog);reportLayout->setObjectName("native-report-visual-layout");
    auto* displayButtons=new QHBoxLayout;displayButtons->addWidget(sourceViewButton);displayButtons->addWidget(fieldEditor);displayButtons->addWidget(reportLayout);outer->addLayout(displayButtons);
    connect(sourceViewButton,&QPushButton::clicked,&dialog,[this,&dialog,sql,startView,checkProject,&history] {
        try {checkProject();if(history)history->checkpoint();const auto captured=sql->toPlainText();const auto result=editSourceView(&dialog,*startView,[&](const auto& settings){checkProject();if(sql->toPlainText()!=captured) throw linaccess::VbaRuntimeError(3420,"Datenquelle wurde geändert.");linaccess::validateNativeSourceView(db_,captured,settings);});checkProject();if(result && *result!=*startView) {*startView=*result;dialog.setWindowModified(true);if(history)history->checkpoint();}}
        catch(const std::exception& error){messageError(&dialog,QString::fromUtf8(error.what()));}
    });
    auto groups=std::make_shared<QJsonArray>(old.value("groups").toArray());
    auto* groupButton=new QPushButton("Gruppieren und sortieren…",&dialog);groupButton->setObjectName("native-report-group-design");outer->addWidget(groupButton);
    connect(groupButton,&QPushButton::clicked,&dialog,[this,&dialog,sql,groups,checkProject,dateGrouping,&history] {
        try {checkProject();if(history)history->checkpoint();const int mode=dateGrouping->currentData().toInt();const auto edited=linaccess::editNativeReportGroups(&dialog,db_,sql->toPlainText(),*groups,checkProject,mode>=0 ? std::optional<int>(mode) : std::nullopt);checkProject();if(edited&&*groups!=*edited){*groups=*edited;dialog.setWindowModified(true);if(history)history->checkpoint();}}
        catch(const std::exception& error) {messageError(&dialog,QString::fromUtf8(error.what()));}
    });
    auto* canGrow=new QCheckBox("Text vertikal erweitern (CanGrow)",&dialog); canGrow->setObjectName("native-report-cangrow");
    canGrow->setChecked(old.value("can_grow").toBool());
    canGrow->setToolTip("Ausgerichtete oder untereinanderliegende Textfelder mit begrenztem Seitenumbruch zwischen Textzeilen."); outer->addWidget(canGrow);
    auto* canShrink=new QCheckBox("Textfelder vertikal verkürzen (CanShrink)",&dialog);canShrink->setObjectName("native-report-canshrink");canShrink->setChecked(old.value("can_shrink").toBool());canShrink->setToolTip("Ausgerichtete Textfelder mit wenig oder leerem Inhalt verkürzen; feste Nachbarfelder können dies verhindern.");outer->addWidget(canShrink);
    auto* detailShrink=new QCheckBox("Auch Detailbereich verkürzen (CanShrink)",&dialog);detailShrink->setObjectName("native-report-detail-canshrink");detailShrink->setChecked(old.value("detail_can_shrink").toBool());detailShrink->setToolTip("Erfordert verkürzbare Textfelder; sonst bleibt die Höhe des Detailbereichs unverändert.");outer->addWidget(detailShrink);
    auto* detailKeep=new QCheckBox("Detailbereich zusammenhalten (KeepTogether)",&dialog);detailKeep->setObjectName("native-report-detail-keep");detailKeep->setChecked(old.value("detail_keep_together").toBool());detailKeep->setToolTip("Beginnt einen nicht mehr passenden Detailbereich auf einer neuen Seite; sonst darf er an sicheren Grenzen geteilt werden.");outer->addWidget(detailKeep);
    const auto oldRunningMode=old.value("running_sum_mode");
    if(!oldRunningMode.isUndefined() && (!oldRunningMode.isDouble() || (oldRunningMode.toDouble()!=1 && oldRunningMode.toDouble()!=2))) {messageError(this,"Der gespeicherte Bereich der laufenden Summe ist ungültig.");return;}
    auto* runningMode=new QComboBox(&dialog);runningMode->setObjectName("native-report-running-mode");
    runningMode->addItem("Über alle Datensätze",2);runningMode->addItem("Je innerster Gruppe",1);
    runningMode->setCurrentIndex(runningMode->findData(oldRunningMode.toInt(2)));
    runningMode->setToolTip("Je Gruppe beginnt die Summe beim Wechsel der innersten Gruppe mit Kopf oder Fuß neu.");
    auto* runningField=new QLineEdit(old.value("running_sum_field").toString(),&dialog);
    runningField->setObjectName("native-report-running-field");runningField->setPlaceholderText("Optional: numerischer Feldname der Datenquelle");
    runningField->setToolTip("Dieses Detailfeld zeigt die laufende Summe im gewählten Bereich. Nullwerte ohne explizite Umwandlung werden nicht unterstützt.");
    auto* runningRow=new QHBoxLayout;runningRow->addWidget(new QLabel("Laufende Summe (Feldname)",&dialog));runningRow->addWidget(runningField,1);runningRow->addWidget(runningMode);outer->addLayout(runningRow);
    const auto oldRunningGrow=old.value("running_sum_can_grow");
    if(!oldRunningGrow.isUndefined() && !oldRunningGrow.isBool()) {messageError(this,"Die gespeicherte Textvergrößerung der laufenden Summe ist ungültig.");return;}
    auto* runningGrow=new QCheckBox("Laufende Summe bei Bedarf vertikal erweitern",&dialog);runningGrow->setObjectName("native-report-running-cangrow");runningGrow->setChecked(oldRunningGrow.toBool());
    runningGrow->setEnabled(!runningField->text().trimmed().isEmpty());
    connect(runningField,&QLineEdit::textChanged,&dialog,[runningGrow](const QString& text){runningGrow->setEnabled(!text.trimmed().isEmpty());});outer->addWidget(runningGrow);
    const auto oldRunningNull=old.value("running_sum_null_as_zero");
    if(!oldRunningNull.isUndefined() && !oldRunningNull.isBool()) {messageError(this,"Die gespeicherte Null-Behandlung der laufenden Summe ist ungültig.");return;}
    auto* runningNull=new QCheckBox("Fehlende Werte (NULL) ausdrücklich als 0 summieren",&dialog);runningNull->setObjectName("native-report-running-null-as-zero");runningNull->setChecked(oldRunningNull.toBool());
    runningNull->setEnabled(!runningField->text().trimmed().isEmpty());
    connect(runningField,&QLineEdit::textChanged,&dialog,[runningNull](const QString& text){runningNull->setEnabled(!text.trimmed().isEmpty());});outer->addWidget(runningNull);
    auto* pageHeaderMode=new QComboBox(&dialog);pageHeaderMode->setObjectName("native-report-page-header-mode");
    auto* pageFooterMode=new QComboBox(&dialog);pageFooterMode->setObjectName("native-report-page-footer-mode");
    const QStringList pageModes{"Auf allen Seiten","Nicht mit Berichtskopf","Nicht mit Berichtsfuß","Nicht mit Berichtskopf oder Berichtsfuß"};
    pageHeaderMode->addItems(pageModes);pageFooterMode->addItems(pageModes);
    pageHeaderMode->setCurrentIndex(qBound(0,old.value("page_header").toInt(),3));pageFooterMode->setCurrentIndex(qBound(0,old.value("page_footer").toInt(),3));
    auto* pageBandModes=new QHBoxLayout;
    pageBandModes->addWidget(new QLabel("Seitenkopf",&dialog));pageBandModes->addWidget(pageHeaderMode,1);
    pageBandModes->addWidget(new QLabel("Seitenfuß",&dialog));pageBandModes->addWidget(pageFooterMode,1);outer->addLayout(pageBandModes);
    for(auto* mode:{pageHeaderMode,pageFooterMode}) mode->setToolTip("Bei ‚Nicht mit Berichtsfuß‘ beginnt der Berichtsfuß auf einer neuen Seite.");
    auto* headerBreak=new QComboBox(&dialog); headerBreak->setObjectName("native-report-header-break");
    headerBreak->addItems({"Kein erzwungener Seitenwechsel","Vor dem Berichtskopf","Nach dem Berichtskopf","Vor und nach dem Berichtskopf"});
    headerBreak->setCurrentIndex(qBound(0,old.value("header_force_new_page").toInt(),3));
    outer->addWidget(new QLabel("Seitenwechsel im Berichtskopf",&dialog)); outer->addWidget(headerBreak);
    auto* pageBreak=new QComboBox(&dialog); pageBreak->setObjectName("native-report-page-break");
    pageBreak->addItems({"Kein erzwungener Seitenwechsel","Vor jedem Detailbereich","Nach jedem Detailbereich","Vor und nach jedem Detailbereich"});
    pageBreak->setCurrentIndex(qBound(0,old.value("detail_force_new_page").toInt(),3));
    outer->addWidget(new QLabel("Seitenwechsel im Detailbereich",&dialog)); outer->addWidget(pageBreak);
    auto* footerExpression=new QLineEdit(old.value("footer_expression").toString(),&dialog);
    footerExpression->setObjectName("native-report-footer-expression"); footerExpression->setPlaceholderText("=Sum([Betrag])");
    outer->addWidget(new QLabel("Berechnung im Berichtsfuß (optional, mit = beginnen)",&dialog)); outer->addWidget(footerExpression);
    auto* footerFormat=new QLineEdit(old.value("footer_format").toString(),&dialog);footerFormat->setObjectName("native-report-footer-format");footerFormat->setPlaceholderText("Optional, z. B. 0.0000");footerFormat->setMaxLength(1024);
    footerFormat->setToolTip("Zahlenformat für Sum([numerisches Feld]) oder Count(*).");auto* footerFormatRow=new QHBoxLayout;footerFormatRow->addWidget(new QLabel("Berichtsfuß-Zahlenformat",&dialog));footerFormatRow->addWidget(footerFormat,1);outer->addLayout(footerFormatRow);
    auto* footerBreak=new QComboBox(&dialog); footerBreak->setObjectName("native-report-footer-break");
    footerBreak->addItems({"Kein erzwungener Seitenwechsel","Vor dem Berichtsfuß","Nach dem Berichtsfuß","Vor und nach dem Berichtsfuß"});
    footerBreak->setCurrentIndex(qBound(0,old.value("footer_force_new_page").toInt(),3));
    outer->addWidget(new QLabel("Seitenwechsel im Berichtsfuß",&dialog)); outer->addWidget(footerBreak);
    outer->addWidget(new QLabel("VBA-Ereignisse: Open, Load, NoData und Close. Druck-/Format-Ereignisse sind noch nicht unterstützt.",&dialog));
    auto* vba=new QPlainTextEdit(&dialog); vba->setObjectName("native-report-vba"); vba->setPlaceholderText("Private Sub Report_Load()\nEnd Sub"); vba->setPlainText(old.value("vba").toString()); outer->addWidget(vba,1);
    auto codeFont=QFontDatabase::systemFont(QFontDatabase::FixedFont); codeFont.setPointSize(10);
    sql->setFont(codeFont); vba->setFont(codeFont);
    auto* row=new QHBoxLayout; auto* preview=addButton(row,"Vorschau"); preview->setObjectName("native-report-preview");
    auto* pdf=addButton(row,"PDF exportieren");pdf->setObjectName("native-report-export-pdf"); auto* save=addButton(row,"Speichern"); save->setObjectName("native-report-save"); outer->addLayout(row);
    installDesignerSaveShortcut(dialog,save);
    const auto definition=[this,draftBase,title,sql,vba,canGrow,canShrink,detailShrink,detailKeep,runningField,runningMode,runningGrow,runningNull,pageBreak,headerBreak,footerExpression,footerFormat,footerBreak,pageHeaderMode,pageFooterMode,groups,visual,hash,checkProject,revision,dateGrouping,startView,displayDraft,layoutDraft] {
        checkProject();auto content=*draftBase;
        if(revision->has_value()){
            const auto page=QJsonDocument::fromJson((**revision).definition.toUtf8()).object().value("page_setup");
            if(!page.isUndefined())content.insert("page_setup",page);
        }
        const bool changedSource=content.value("sql").toString()!=sql->toPlainText();
        if(changedSource || !content.contains("field_captions") || !content.contains("field_formats")) {
            QJsonObject captions,formats;const auto display=linaccess::nativeDocumentInheritedDisplay(db_,sql->toPlainText());
            if(changedSource) {const auto places=linaccess::nativeDocumentInheritedPrecision(display);if(places.isEmpty())content.remove("field_decimal_places");else content.insert("field_decimal_places",places);}
            for(auto it=display.cbegin();it!=display.cend();++it) {
                if(it.value().caption && !it.value().caption->isEmpty()) captions.insert(it.key(),*it.value().caption);
                if(it.value().format) formats.insert(it.key(),*it.value().format);
            }
            if(changedSource || !content.contains("field_captions")) content.insert("field_captions",captions);
            content.insert("field_formats",formats);
        }
        if(displayDraft->value("source").toString()==sql->toPlainText() && displayDraft->contains("captions")) {
            content.insert("field_captions",displayDraft->value("captions").toObject());content.insert("field_formats",displayDraft->value("formats").toObject());content.insert("field_hide_duplicates",displayDraft->value("hide_duplicates").toObject());content.insert("field_display_when",displayDraft->value("display_when").toObject());const auto places=displayDraft->value("decimal_places").toObject();if(places.isEmpty())content.remove("field_decimal_places");else content.insert("field_decimal_places",places);
        }
        if(changedSource){content.remove("field_layout");if(!displayDraft->contains("hide_duplicates")||displayDraft->value("source").toString()!=sql->toPlainText())content.remove("field_hide_duplicates");if(!displayDraft->contains("display_when")||displayDraft->value("source").toString()!=sql->toPlainText())content.remove("field_display_when");}
        if(layoutDraft->value("source").toString()==sql->toPlainText() && layoutDraft->contains("layout"))content.insert("field_layout",layoutDraft->value("layout").toObject());
        content.insert("title",title->text()); content.insert("sql",sql->toPlainText());
        if(startView->isEmpty()) content.remove("start_view");else content.insert("start_view",*startView);
        if(visual->value("sql_sha256").toString()==hash(sql->toPlainText()))content.insert("visual_query",*visual);else content.remove("visual_query");
        content.insert("vba",vba->toPlainText()); content.insert("can_grow",canGrow->isChecked());content.insert("can_shrink",canShrink->isChecked());content.insert("detail_can_shrink",detailShrink->isChecked());content.insert("detail_keep_together",detailKeep->isChecked());
        content.insert("running_sum_field",runningField->text().trimmed());content.insert("running_sum_mode",runningMode->currentData().toInt());content.insert("running_sum_can_grow",runningGrow->isEnabled() && runningGrow->isChecked());content.insert("running_sum_null_as_zero",runningNull->isEnabled() && runningNull->isChecked());
        content.insert("groups",*groups);const int dateMode=dateGrouping->currentData().toInt();if(dateMode<0) content.remove("date_grouping");else content.insert("date_grouping",dateMode);
        content.insert("page_header",pageHeaderMode->currentIndex());content.insert("page_footer",pageFooterMode->currentIndex());
        content.insert("detail_force_new_page",pageBreak->currentIndex());
        content.insert("header_force_new_page",headerBreak->currentIndex());
        content.insert("footer_expression",footerExpression->text());if(footerFormat->text().isEmpty())content.remove("footer_format");else content.insert("footer_format",footerFormat->text());
        content.insert("footer_force_new_page",footerBreak->currentIndex());
        content.insert("language","vba_subset_experimental"); return content;
    };
    connect(reportLayout,&QPushButton::clicked,&dialog,[this,&dialog,sql,definition,layoutDraft,checkProject,&history] {
        try {if(history)history->checkpoint();
            checkProject();const auto captured=sql->toPlainText();const auto shape=documentFieldShape(db_,captured);const auto prior=definition();
            const auto originalLayout=prior.value("field_layout");const auto geometry=linaccess::nativeReportDetailGeometry(shape.columns,originalLayout);const auto captions=prior.value("field_captions").toObject();
            QList<linaccess::NativeLayoutElement> elements;for(int i=0;i<shape.columns.size();++i){const auto field=shape.columns[i];elements.append({field,captions.value(field.toCaseFolded()).toString(field),"TextBox",{},geometry.fields[i],QSize(1,1),i,-1});}
            const auto candidate=[&](const QList<linaccess::NativeLayoutElement>& draft){auto positions=originalLayout.toObject();for(int i=0;i<draft.size();++i)if(draft[i].rect!=geometry.fields[i]){const auto r=draft[i].rect;positions.insert(draft[i].name.toCaseFolded(),QJsonObject{{"left",r.x()},{"top",r.y()},{"width",r.width()},{"height",r.height()}});}return positions;};
            if(!linaccess::editNativeFormLayout(&dialog,elements,[&](const auto& draft){(void)linaccess::nativeReportDetailGeometry(shape.columns,candidate(draft));}))return;
            checkProject();const auto now=documentFieldShape(db_,captured);if(sql->toPlainText()!=captured || now.source!=shape.source || now.columns!=shape.columns || now.types!=shape.types)throw linaccess::VbaRuntimeError(3420,"Berichtsdatenquelle wurde geändert.");
            const auto positions=candidate(elements);if(positions!=originalLayout.toObject()){*layoutDraft=QJsonObject{{"source",captured},{"layout",positions}};dialog.setWindowModified(true);if(history)history->checkpoint();}
        }catch(const std::exception& error){messageError(&dialog,QString::fromUtf8(error.what()));}
    });
    connect(fieldEditor,&QPushButton::clicked,&dialog,[this,&dialog,sql,definition,displayDraft,checkProject,&history] {
        try {if(history)history->checkpoint();
            checkProject();const auto captured=sql->toPlainText();const auto shape=documentFieldShape(db_,captured);const auto prior=definition();
            const auto captions=prior.value("field_captions").toObject(),formats=prior.value("field_formats").toObject(),hidden=prior.value("field_hide_duplicates").toObject(),displayModes=prior.value("field_display_when").toObject(),places=prior.value("field_decimal_places").toObject();
            QList<DocumentFieldRow> rows;
            for(int i=0;i<shape.columns.size();++i) {
                const auto field=shape.columns[i],key=field.toCaseFolded();const auto format=formats.value(key);
                QJsonObject options;if(hidden.value(key).toBool())options.insert("hide_duplicates",true);if(const int mode=displayModes.value(key).toInt(0))options.insert("display_when",mode);
                const auto precision=places.value(key);rows.append({field,shape.types.value(i),captions.value(key).toString(field),format.isString()?std::optional<QString>(format.toString()):std::nullopt,options,{},precision.isDouble()?std::optional<int>{linaccess::nativeDocumentPrecisionValue(precision)}:std::nullopt});
            }
            const auto edited=editDocumentFields(&dialog,rows,false);if(!edited)return;
            checkProject();const auto now=documentFieldShape(db_,captured);
            if(sql->toPlainText()!=captured || now.source!=shape.source || now.columns!=shape.columns || now.types!=shape.types)
                throw linaccess::VbaRuntimeError(3420,"Berichtsdatenquelle wurde geändert.");
            QJsonObject newCaptions,newFormats,newHidden,newDisplay,newPlaces;bool changed=false;
            for(int i=0;i<edited->size();++i) {
                const auto& field=(*edited)[i];newCaptions.insert(field.name.toCaseFolded(),field.caption);if(field.format)newFormats.insert(field.name.toCaseFolded(),*field.format);
                if(field.options.value("hide_duplicates").toBool())newHidden.insert(field.name.toCaseFolded(),true);if(const int mode=field.options.value("display_when").toInt())newDisplay.insert(field.name.toCaseFolded(),mode);if(field.decimalPlaces)newPlaces.insert(field.name.toCaseFolded(),*field.decimalPlaces);changed|=field.caption!=rows[i].caption || field.format!=rows[i].format||field.options!=rows[i].options||field.decimalPlaces!=rows[i].decimalPlaces;
            }
            if(changed) {*displayDraft=QJsonObject{{"source",captured},{"captions",newCaptions},{"formats",newFormats},{"hide_duplicates",newHidden},{"display_when",newDisplay},{"decimal_places",newPlaces}};dialog.setWindowModified(true);if(history)history->checkpoint();}
        }catch(const std::exception& error){messageError(&dialog,QString::fromUtf8(error.what()));}
    });
    auto* conditionalEditor=new QPushButton("Bedingte Formatierung…",&dialog);conditionalEditor->setObjectName("native-report-conditional");outer->addWidget(conditionalEditor);
    connect(conditionalEditor,&QPushButton::clicked,&dialog,[this,&dialog,name,definition,draftBase,checkProject,&history]{
        try{
            checkProject();if(history)history->checkpoint();auto content=definition();
            const auto previous=content.take("conditional_formats");
            if(!previous.isUndefined()&&!previous.isObject())throw linaccess::VbaRuntimeError(3251,"Ungültige bedingte Formatierung");
            const auto candidate=name->text().trimmed().isEmpty()?QString("Berichtsvorschau"):name->text().trimmed();
            const auto prepared=linaccess::nativeStoredReport(candidate,content,db_);const auto layout=linaccess::parseAccessFormLayout(QString::fromUtf8(prepared.layout));
            const auto edited=linaccess::editNativeConditionalDesign(&dialog,layout,previous.toObject());checkProject();
            if(edited&&*edited!=previous.toObject()){if(edited->isEmpty())draftBase->remove("conditional_formats");else draftBase->insert("conditional_formats",*edited);dialog.setWindowModified(true);if(history)history->checkpoint();}
        }catch(const std::exception& e){messageError(&dialog,QString::fromUtf8(e.what()));}
    });
    const auto packet=[this,name,definition,checkProject,revision] {
        checkProject();const auto requested=name->text().trimmed();const auto candidate=requested.isEmpty() ? QString("Berichtsvorschau") : requested;
        const auto current=linaccess::findNativeDocument(db_,"report",candidate);
        if(!revision->has_value() && current) throw linaccess::VbaRuntimeError(3012,"Der Objektname existiert bereits. Bitte einen anderen Namen für die Vorschau wählen.");
        if(revision->has_value() && (!current || current->name!=(**revision).name)) throw linaccess::VbaRuntimeError(3420,"Gespeicherter Bericht wurde umbenannt oder entfernt.");
        if(revision->has_value() && current->definition!=(**revision).definition) {
            const auto prior=QJsonDocument::fromJson((**revision).definition.toUtf8()),latest=QJsonDocument::fromJson(current->definition.toUtf8());
            auto oldBody=prior.object(),newBody=latest.object();const auto oldPage=oldBody.take("page_setup"),newPage=newBody.take("page_setup");
            if(!prior.isObject() || !latest.isObject() || oldBody!=newBody || oldPage==newPage)
                throw linaccess::VbaRuntimeError(3420,"Gespeicherter Bericht wurde geändert.");
            if(!newPage.isUndefined()) (void)linaccess::report_page_store::load(db_,candidate);
        }
        const auto content=definition();auto report=linaccess::nativeStoredReport(candidate,content,db_);
        const auto proof=report.layout.contains(linaccess::nativeReportConditionalDesignMarker)?QJsonDocument(content).toJson(QJsonDocument::Compact):QByteArray{};
        return std::make_pair(std::move(report),proof);
    };
    const auto verifyPacket=[this,packet](const std::pair<linaccess::NativeStoredReport,QByteArray>& reviewed,AccessFormPreview* allowed=nullptr) {
        const auto current=packet();const auto& now=current.first;const auto& before=reviewed.first;
        if(current.second!=reviewed.second)throw linaccess::VbaRuntimeError(3420,"Berichtsentwurf wurde geändert.");
        if(now.name!=before.name || now.layout!=before.layout || now.code!=before.code || now.recordSource!=before.recordSource || now.parameterized!=before.parameterized)
            throw linaccess::VbaRuntimeError(3420,"Berichtsentwurf wurde während des Öffnens geändert.");
        if(!allowed && AccessFormPreview::projectObjectLoaded(db_,linaccess::AccessDocumentKind::Report,before.name))
            throw linaccess::VbaRuntimeError(5,"Ein Bericht mit diesem Namen ist bereits geöffnet.");
        for(const auto& instance:AccessFormPreview::projectDocuments(db_))
            if(instance && instance!=allowed && instance->documentKind()==linaccess::AccessDocumentKind::Report && instance->documentName().compare(before.name,Qt::CaseInsensitive)==0)
                throw linaccess::VbaRuntimeError(5,"Ein Bericht mit diesem Namen ist bereits geöffnet.");
    };
    connect(preview,&QPushButton::clicked,&dialog,[this,&dialog,packet,verifyPacket] {
        try {
            const auto reviewed=packet();const auto& report=reviewed.first;const auto guard=[&]{verifyPacket(reviewed);};guard();
            AccessFormPreview document(report.name,report.layout,report.code,db_,&dialog,false,{},std::nullopt,0,-1,report.recordSource,{},guard,{}, {},-1,reviewed.second);
            if (!document.cancelledByOpen() && AccessFormPreview::projectObjectLoaded(db_,linaccess::AccessDocumentKind::Report,report.name))
                document.exec();
        } catch(const std::exception& error) { messageError(&dialog,QString::fromUtf8(error.what())); }
    });
    connect(pdf,&QPushButton::clicked,&dialog,[this,&dialog,name,packet,verifyPacket] {
        try {
            const auto reviewed=packet();const auto& report=reviewed.first;const auto guard=[&]{verifyPacket(reviewed);};guard();
            AccessFormPreview document(report.name,report.layout,report.code,db_,&dialog,false,{},std::nullopt,0,-1,report.recordSource,{},guard,{}, {},-1,reviewed.second);
            if(document.cancelledByOpen())return;
            const auto close=qScopeGuard([&]{(void)document.close();});
            const auto path=QFileDialog::getSaveFileName(&dialog,"PDF speichern",name->text()+".pdf","PDF (*.pdf)");if(path.isEmpty())return;
            verifyPacket(reviewed,&document);document.verifyPreparedReportSource();
            if(!document.exportReportPdf(path)) throw linaccess::VbaRuntimeError(3251,"Bericht konnte nicht vollständig ausgegeben werden.");
        } catch(const std::exception& error) { messageError(&dialog,QString::fromUtf8(error.what())); }
    });
    connect(save,&QPushButton::clicked,&dialog,[this,&dialog,name,definition,checkProject,revision,draftBase,displayDraft,layoutDraft,&history] {
        try {if(history)history->checkpoint();
            const auto candidate=name->text().trimmed();const auto content=definition();
            (void)linaccess::nativeStoredReport(candidate,content,db_);checkProject();
            if(AccessFormPreview::projectObjectLoaded(db_,linaccess::AccessDocumentKind::Report,candidate)) throw linaccess::VbaRuntimeError(3251,"Bericht zuerst schließen.");
            *revision=linaccess::storeNativeDesign(db_,"report",candidate,content,*revision);
            name->setText((**revision).name);name->setReadOnly(true);refreshExplorer();
            tagProjectObject(&dialog,this,db_,"report",(**revision).name);completeDesignerSave(dialog,(**revision).name);
            *draftBase=QJsonDocument::fromJson((**revision).definition.toUtf8()).object();draftBase->remove("page_setup");
            *displayDraft=QJsonObject{};*layoutDraft=QJsonObject{};
            if(history)history->markSaved(true);
        } catch(const std::exception& error) { messageError(&dialog,QString::fromUtf8(error.what())); }
    });
    trackDesignerChanges(dialog);
    auto* historyButtons=new QHBoxLayout;outer->insertLayout(2,historyButtons);
    // Capture raw control state, never compile or execute the current SQL
    // just to record/restore an editor draft.
    const QList<QLineEdit*> lines{name,title,runningField,footerExpression,footerFormat};
    const QList<QPlainTextEdit*> texts{sql,vba};
    const QList<QComboBox*> combos{dateGrouping,runningMode,pageHeaderMode,pageFooterMode,pageBreak,headerBreak,footerBreak};
    const QList<QCheckBox*> checks{canGrow,canShrink,detailShrink,detailKeep,runningGrow,runningNull};
    const auto capture=[lines,texts,combos,checks,draftBase,visual,startView,groups,displayDraft,layoutDraft,checkProject]{
        checkProject();QJsonObject state;
        for(auto* field:lines)state.insert(field->objectName(),field->text());
        for(auto* field:texts)state.insert(field->objectName(),field->toPlainText());
        for(auto* field:combos)state.insert(field->objectName(),field->currentIndex());
        for(auto* field:checks)state.insert(field->objectName(),field->isChecked());
        state.insert("base",*draftBase);state.insert("visual",*visual);state.insert("start",*startView);
        state.insert("groups",*groups);state.insert("display",*displayDraft);state.insert("layout",*layoutDraft);return state;
    };
    const auto restore=[lines,texts,combos,checks,draftBase,visual,startView,groups,displayDraft,layoutDraft,checkProject](const QJsonObject& state){
        checkProject();*draftBase=state.value("base").toObject();*visual=state.value("visual").toObject();*startView=state.value("start").toObject();
        *groups=state.value("groups").toArray();*displayDraft=state.value("display").toObject();*layoutDraft=state.value("layout").toObject();
        for(auto* field:lines)if(!field->isReadOnly())field->setText(state.value(field->objectName()).toString());
        for(auto* field:texts)field->setPlainText(state.value(field->objectName()).toString());
        for(auto* field:combos)field->setCurrentIndex(state.value(field->objectName()).toInt());
        for(auto* field:checks)field->setChecked(state.value(field->objectName()).toBool());
    };
    const auto checkRevert=[this,revision,checkProject]{
        checkProject();if(!revision->has_value())throw linaccess::VbaRuntimeError(3420,"Kein gespeicherter Berichtsentwurf verfügbar.");
        const auto current=linaccess::findNativeDocument(db_,"report",(**revision).name);
        if(!current||current->name!=(**revision).name)
            throw linaccess::VbaRuntimeError(3420,"Gespeicherter Berichtsentwurf wurde geändert. Bitte neu öffnen.");
        if(current->definition!=(**revision).definition){
            const auto prior=QJsonDocument::fromJson((**revision).definition.toUtf8()),latest=QJsonDocument::fromJson(current->definition.toUtf8());
            auto oldBody=prior.object(),newBody=latest.object();const auto oldPage=oldBody.take("page_setup"),newPage=newBody.take("page_setup");
            if(!prior.isObject()||!latest.isObject()||oldBody!=newBody||oldPage==newPage)
                throw linaccess::VbaRuntimeError(3420,"Gespeicherter Berichtsentwurf wurde geändert. Bitte neu öffnen.");
            if(!newPage.isUndefined())(void)linaccess::report_page_store::load(db_,current->name);
        }
    };
    history=new linaccess::NativeDesignerHistory(dialog,*historyButtons,capture,restore,20,checkRevert);
    const auto record=[history]{if(history)history->record();};
    for(auto* field:lines)connect(field,&QLineEdit::textChanged,history,record);
    for(auto* field:texts)connect(field,&QPlainTextEdit::textChanged,history,record);
    for(auto* field:combos)connect(field,&QComboBox::currentIndexChanged,history,record);
    for(auto* field:checks)connect(field,&QCheckBox::toggled,history,record);
    dialog.exec();
}

bool MainWindow::canCloseDataPage(QWidget* page) {
    if(!page) return true;
    for(auto* candidate:page->findChildren<QTableView*>()) if(auto* view=dynamic_cast<linaccess::AccessTableView*>(candidate)) {
        const auto* model=qobject_cast<linaccess::AccessTableModel*>(view->model());
        if((model && model->isDirty()) || view->hasPendingEditor()) {
            statusBar()->showMessage("Zelleingabe abschließen und Tabellenänderungen speichern oder verwerfen.",10000); return false;
        }
    }
    return true;
}
bool MainWindow::allowProjectClose(const QString& connection) {
    if(!connection.isEmpty() && connection!=db_.connectionName()) return true;
    if(property("la_module_project_closing").toBool()) return false;
    if(linaccess::vbaDebuggerBusy()) {statusBar()->showMessage("Debugger fortsetzen oder beenden, bevor das Projekt geschlossen wird.",10000);return false;}
    if(queryExecutionDepth_>0) { statusBar()->showMessage("Projektwechsel während einer laufenden Abfrage ist noch nicht verfügbar.",10000); return false; }
    if(macroExecutionDepth_>0 || linaccess::nativeProjectMacrosActive(db_)) {statusBar()->showMessage("Projektwechsel während eines laufenden Makros ist nicht verfügbar.",10000);return false;}
    for(int i=0;i<tabs_->count();++i) if(!canCloseDataPage(tabs_->widget(i))) return false;
    return true;
}

std::optional<linaccess::NativeProjectCloseGuard::Completion> MainWindow::prepareProjectClose(const QString& connection) {
    if(!connection.isEmpty() && connection!=db_.connectionName()) return Completion{};
    if(!allowProjectClose(connection)) return std::nullopt;

    QVector<QPointer<NativeDesignerDialog>> editors;
    const auto generation=property("la_project_generation");
    for(auto* child:findChildren<QDialog*>(QString(),Qt::FindDirectChildrenOnly)) {
        auto* editor=dynamic_cast<NativeDesignerDialog*>(child);
        if(!editor || !editor->isVisible()) continue;
        // Untitled designers are owned by this window before they have a catalog identity.
        const auto editorGeneration=editor->property("la_project_object_generation");
        if(!editorGeneration.isValid() || editorGeneration==generation) editors.append(editor);
    }

    const QPointer<MainWindow> owner=this;
    const auto previous=property("la_module_project_closing");
    setProperty("la_module_project_closing",true);
    QVector<QPointer<NativeDesignerDialog>> prepared;
    const auto finish=[owner,previous](const auto& dialogs,bool proceed) {
        for(const auto& dialog:dialogs)
            if(dialog) dialog->finishProjectClose(proceed);
        if(owner) owner->setProperty("la_module_project_closing",previous);
    };
    auto rollback=qScopeGuard([&] { finish(prepared,false); });
    for(const auto& editor:editors) {
        if(!owner || !editor || !editor->prepareProjectClose()) return std::nullopt;
        prepared.append(editor);
    }
    rollback.dismiss();
    return [finish,prepared=std::move(prepared)](bool proceed) { finish(prepared,proceed); };
}

void MainWindow::closeEvent(QCloseEvent* event) {
    if (!AccessFormPreview::closeProjectDocuments(db_)) event->ignore();
    else QMainWindow::closeEvent(event);
}

void MainWindow::editClass(const QString& existingName) {
    if(!hasProject() || property("la_module_project_closing").toBool()) return;
    const auto old=existingName.isEmpty() ? QJsonObject{} : objectDefinition("class",existingName);
    try {if(!existingName.isEmpty()) (void)linaccess::nativeClassModuleSource(old,existingName);}catch(const std::exception& error){messageError(this,QString::fromUtf8(error.what()));return;}
    NativeDesignerDialog dialog(this);dialog.setObjectName("native-class-editor");dialog.setWindowTitle("Klassenmodul bearbeiten");dialog.resize(900,650);tagProjectObject(&dialog,this,db_,"class",existingName);auto* layout=new QVBoxLayout(&dialog);
    const QPointer<MainWindow> owner=this;const auto identity=db_.databaseName();const auto generation=property("la_project_generation");
    const auto check=[owner,identity,generation]{if(!owner || !owner->db_.isOpen() || owner->db_.databaseName()!=identity || owner->property("la_project_generation")!=generation) throw linaccess::VbaRuntimeError(3420,"Klassenmodul gehört nicht mehr zum aktuellen Projekt.");};
    auto* name=new QLineEdit(existingName,&dialog);name->setObjectName("native-class-name");name->setMaxLength(64);name->setReadOnly(!existingName.isEmpty());name->setPlaceholderText("Klassenname (Buchstaben, Ziffern, Unterstrich)");layout->addWidget(name);
    auto* source=new QPlainTextEdit(&dialog);source->setObjectName("native-class-source");source->setPlainText(old.isEmpty() ? QStringLiteral("Option Explicit\n") : old.value("vba").toString());layout->addWidget(source,1);
    auto* note=new QLabel("Instanzen in Standardmodulen oder Formularcode mit New erzeugen; Referenzen als Object oder Variant halten. Öffentliche Methodenparameter benötigen derzeit ByVal. Class_Initialize wird ausgeführt; Class_Terminate, benutzerdefinierte Standardmember und As-New-Deklarationen sind noch nicht unterstützt.",&dialog);note->setWordWrap(true);layout->addWidget(note);
    auto* row=new QHBoxLayout;auto* analyze=addButton(row,"Prüfen");analyze->setObjectName("native-class-analyze");auto* save=addButton(row,"Speichern");save->setObjectName("native-class-save");auto* remove=addButton(row,"Klasse löschen");remove->setObjectName("native-class-delete");remove->setEnabled(!existingName.isEmpty());auto* close=addButton(row,"Schließen");layout->addLayout(row);installDesignerSaveShortcut(dialog,save);connect(close,&QPushButton::clicked,&dialog,&QDialog::reject);
    auto* result=new QTextBrowser(&dialog);result->setObjectName("native-class-result");result->setMaximumHeight(130);layout->addWidget(result);
    const auto definition=[&] {
        const auto className=name->text().trimmed();if(!linaccess::nativeClassNameValid(className)) throw linaccess::VbaRuntimeError(5,"Ungültiger nativer Klassenname.");
        auto code=source->toPlainText();if(!linaccess::isVbaClassModule(code.toUtf8().toStdString())) code="VERSION 1.0 CLASS\nAttribute VB_Name = \""+className+"\"\n"+code;
        QJsonObject value{{"version",1},{"vba",code}};(void)linaccess::nativeClassModuleSource(value,className);return value;
    };
    connect(analyze,&QPushButton::clicked,&dialog,[&]{try{check();const auto value=definition();(void)linaccess::compileNativeVbaClass(name->text().trimmed().toStdString(),value.value("vba").toString().toUtf8().toStdString());result->setPlainText("Native Klassensyntax geprüft. Es wurde keine Instanz erzeugt und keine Prozedur ausgeführt.");}catch(const std::exception& error){result->setPlainText(QString::fromUtf8(error.what()));}});
    connect(save,&QPushButton::clicked,&dialog,[&]{try {
        check();const auto className=name->text().trimmed();const auto value=definition();const auto saved=dialog.property("la_editor_saved_name").toString();const auto current=saved.isEmpty() ? existingName : saved;
        const auto catalog=linaccess::standardVbaModuleSources(db_);if(current.isEmpty() && catalog.contains(className.toCaseFolded())) throw linaccess::VbaRuntimeError(3010,"Klassen-/Modulname ist bereits vorhanden.");
        if(!current.isEmpty() && current!=className) throw linaccess::VbaRuntimeError(3251,"Klassenumbenennung ist hier nicht implementiert.");
        if(saveObject("class",className,value)) {source->setPlainText(value.value("vba").toString());name->setText(className);name->setReadOnly(true);remove->setEnabled(true);tagProjectObject(&dialog,this,db_,"class",className);completeDesignerSave(dialog,className);result->setPlainText("Klassenquelle gespeichert. Neue Instanzen werden mit New erzeugt; bestehende Instanzen einer geänderten Revision werden ungültig.");}
    }catch(const std::exception& error){messageError(&dialog,QString::fromUtf8(error.what()));}});
    connect(remove,&QPushButton::clicked,&dialog,[&]{try {
        check();const auto saved=dialog.property("la_editor_saved_name").toString();const auto className=saved.isEmpty() ? existingName : saved;if(className.isEmpty()) return;
        QSqlQuery snapshot(db_);snapshot.prepare("SELECT definition FROM main._la_objects WHERE kind='class' AND name=? COLLATE BINARY");snapshot.addBindValue(className);if(!snapshot.exec() || !snapshot.next()) throw linaccess::VbaRuntimeError(3420,"Klassenquelle ist nicht mehr verfügbar.");const auto previous=snapshot.value(0);snapshot.finish();
        if(QMessageBox::question(&dialog,"Klasse löschen","Gespeicherte Klasse und ungespeicherten Text wirklich verwerfen?",QMessageBox::Yes|QMessageBox::No,QMessageBox::No)!=QMessageBox::Yes) return;check();
        QSqlQuery query(db_);query.prepare("DELETE FROM main._la_objects WHERE kind='class' AND name=? COLLATE BINARY AND definition=?");query.addBindValue(className);query.addBindValue(previous);if(!query.exec() || query.numRowsAffected()!=1) throw linaccess::VbaRuntimeError(3420,"Klassenquelle wurde zwischenzeitlich geändert.");refreshExplorer();dialog.accept();
    }catch(const std::exception& error){messageError(&dialog,QString::fromUtf8(error.what()));}});
    trackDesignerChanges(dialog);dialog.exec();
}
