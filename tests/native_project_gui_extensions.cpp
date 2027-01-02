#include <QSpinBox>
#include "jet_sql_functions.hpp"
#include <QScopeGuard>
#include <cmath>
#include <QTemporaryDir>
#include <QFile>
#include <QProcess>
#include <QStandardPaths>
#include <QAbstractScrollArea>
#include <QScrollBar>
#include <QLocale>
#include <QClipboard>
#include "execution_capabilities.hpp"
#include "native_project_gui_extensions.hpp"
#include "native_conditional_reference.hpp"
#include <QFileDialog>
#include "native_schema_editor.hpp"
#include "native_stored_form.hpp"
#include "native_form_layout_designer.hpp"
#include "native_stored_report.hpp"
#include "native_query_builder.hpp"
#include <QMouseEvent>
#include "native_document_catalog.hpp"
#include <QListWidget>
#include <QCheckBox>
#include <QDialogButtonBox>
#include "mainwindow.hpp"
#include "native_standard_module_host.hpp"
#include "native_macro_editor_draft.hpp"
#include "native_macro_storage.hpp"
#include "access_form_preview.hpp"
#include "access_form_objects.hpp"
#include "access_table_view.hpp"
#include "dao_database.hpp"
#include "vba_decimal.hpp"
#include "vba_qt_value.hpp"
#include "access_query.hpp"
#include <QComboBox>
#include <QItemSelectionModel>
#include <QInputDialog>
#include <QPointer>
#include <QAction>
#include <QApplication>
#include <QDialog>
#include <QEvent>
#include <QContextMenuEvent>
#include <QLineEdit>
#include <QMessageBox>
#include <QMenu>
#include <QPlainTextEdit>
#include <QPrintPreviewWidget>
#include <QPushButton>
#include <QSqlQuery>
#include <QSqlError>
#include <QSqlRecord>
#include <QTabWidget>
#include <QTableWidget>
#include <QTreeView>
#include <QTreeWidget>
#include <QTreeWidgetItemIterator>
#include <QTextBlock>
#include <QTextBrowser>
#include <QLabel>
#include <QTest>
#include <QTimer>
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>
namespace {
QAction* action(MainWindow& window,const QString& text) {
    for(auto* candidate:window.findChildren<QAction*>()) if(candidate->text()==text) return candidate;
    assert(false);return nullptr;
}
void discardDesignerDraft(QDialog* editor) {
    assert(editor->isWindowModified());
    QTimer::singleShot(0,editor,[] {
        auto* prompt=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());
        assert(prompt && prompt->button(QMessageBox::Discard));
        prompt->button(QMessageBox::Discard)->click();
    });
    assert(editor->close());
}
}
void testNativeRepaintObject(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;class PaintProbe final : public QObject {public:int paints{};bool eventFilter(QObject*,QEvent* event) override {if(event->type()==QEvent::Paint) ++paints;return false;}};QSqlQuery sql(db);assert(sql.exec("CREATE TABLE repaint_rows(id INTEGER PRIMARY KEY,n INTEGER)"));assert(sql.exec("INSERT INTO repaint_rows VALUES(1,10),(2,20)"));assert(sql.exec("CREATE TABLE repaint_lookup(id INTEGER PRIMARY KEY,n INTEGER)"));assert(sql.exec("INSERT INTO repaint_lookup VALUES(1,5)"));sql.finish();linaccess::NativeStandardModuleHost host(&window,db,[] {});auto application=host.applicationObject();auto commands=application->member("DoCmd",{}).object;commands->member("OpenTable",{VbaValue::string("repaint_rows")});auto* tabs=window.findChild<QTabWidget*>();auto* view=dynamic_cast<linaccess::AccessTableView*>(tabs->currentWidget()->findChild<QTableView*>());assert(view);auto* model=qobject_cast<linaccess::AccessTableModel*>(view->model());assert(model);const int row=model->index(0,0).data().toInt()==1 ? 0 : 1,column=model->fieldIndex("n");view->setCurrentIndex(model->index(row,column));assert(model->setData(model->index(row,column),77));view->edit(model->index(row,column));QApplication::processEvents();auto* editor=QApplication::focusWidget();assert(editor);auto* editorText=qobject_cast<QLineEdit*>(editor);if(!editorText) editorText=editor->findChild<QLineEdit*>();assert(editorText);editorText->setFocus();QTest::keyClick(editorText,Qt::Key_A,Qt::ControlModifier);QTest::keyClicks(editorText,"78");PaintProbe tablePaint;view->viewport()->installEventFilter(&tablePaint);const auto current=view->currentIndex();const auto beforeDraft=editorText->text();commands->member("RepaintObject",{VbaValue::integer(0),VbaValue::string("repaint_rows")});if(!(tablePaint.paints>0 && view->currentIndex()==current && model->isDirty() && model->index(row,column).data(Qt::EditRole).toInt()==77 && editorText->text()=="78")) qFatal("Repaint table: paint=%d index=%d dirty=%d model=%d draft=%d visible=%d updates=%d before=%d type=%s",tablePaint.paints,view->currentIndex()==current,model->isDirty(),model->index(row,column).data(Qt::EditRole).toInt(),editorText->text().toInt(),view->viewport()->isVisible(),view->viewport()->updatesEnabled(),beforeDraft.toInt(),editor->metaObject()->className());assert(sql.exec("SELECT n FROM repaint_rows WHERE id=1") && sql.next() && sql.value(0).toInt()==10);sql.finish();QTest::keyClick(editor,Qt::Key_Escape);model->revertAll();commands->member("Close",{VbaValue::integer(0),VbaValue::string("repaint_rows"),VbaValue::integer(2)});
    auto database=linaccess::makeDaoDatabase(db);database->member("CreateQueryDef",{VbaValue::string("RepaintQuery"),VbaValue::string("SELECT id,n FROM repaint_rows")});commands->member("OpenQuery",{VbaValue::string("RepaintQuery"),VbaValue::integer(0),VbaValue::integer(2)});auto* query=tabs->currentWidget()->findChild<QTableView*>("native-query-view");assert(query);PaintProbe queryPaint;query->viewport()->installEventFilter(&queryPaint);linaccess::storeNativeMacro(db,"RepaintDefault",{{"version",1},{"actions",QJsonArray{QJsonObject{{"action","RepaintObject"},{"arguments",QJsonArray{}}}}}});commands->member("RunMacro",{VbaValue::string("RepaintDefault")});assert(queryPaint.paints>0);commands->member("Close",{VbaValue::integer(1),VbaValue::string("RepaintQuery")});
    const QByteArray source=R"FORM(Begin Form
RecordSource ="repaint_rows"
Width =2400
Begin Section
Height =1000
Begin TextBox
Name ="Value"
ControlSource ="n"
Width =1800
Height =300
End
Begin TextBox
Name ="Calc"
ControlSource ="=DLookup(""n"",""repaint_lookup"",""id=1"")"
Top =400
Width =1800
Height =300
End
End
End)FORM";AccessFormPreview form("RepaintForm",source,{},db,&window);form.show();QApplication::processEvents();auto root=makePreviewFormObject(form);auto* calculated=form.findChild<QLineEdit*>("access-control-Calc");assert(calculated && calculated->text()=="5");root->member("Controls",{VbaValue::string("Value")}).object->assign("Value",VbaValue::integer(44));assert(sql.exec("UPDATE repaint_lookup SET n=30 WHERE id=1"));assert(calculated->text()=="5");commands->member("RepaintObject",{VbaValue::integer(2),VbaValue::string("RepaintForm")});assert(calculated->text()=="30" && root->member("Dirty",{}).boolean);assert(sql.exec("SELECT n FROM repaint_rows WHERE id=1") && sql.next() && sql.value(0).toInt()==10);sql.finish();assert(sql.exec("UPDATE repaint_lookup SET n=31 WHERE id=1"));root->member("Repaint",{});assert(calculated->text()=="31");assert(sql.exec("UPDATE repaint_lookup SET n=32 WHERE id=1"));makePreviewApplicationObject(form)->member("DoCmd",{}).object->member("RunMacro",{VbaValue::string("RepaintDefault")});assert(calculated->text()=="32" && root->member("Dirty",{}).boolean);root->assign("Dirty",VbaValue::logical(false));assert(form.close());
    sql.prepare("INSERT INTO _la_objects VALUES('report','RepaintReport',?)");sql.addBindValue(QJsonDocument(QJsonObject{{"sql","SELECT id,n FROM repaint_rows"},{"title","Native repaint reference"}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();commands->member("OpenReport",{VbaValue::string("RepaintReport"),VbaValue::integer(2)});AccessFormPreview* report=nullptr;for(const auto& document:AccessFormPreview::projectDocuments(db)) if(document && document->documentName()=="RepaintReport") report=document;assert(report);auto* pages=report->findChild<QPrintPreviewWidget*>("access-report-pages");assert(pages);int renders=0;const auto repaintConnection=QObject::connect(pages,&QPrintPreviewWidget::paintRequested,pages,[&](QPrinter*) {++renders;});commands->member("RepaintObject",{VbaValue::integer(3),VbaValue::string("RepaintReport")});assert(renders==1 && report->findChild<QWidget*>("access-report-page-view")->property("la_report_pages_valid").toBool());QObject::disconnect(repaintConnection);commands->member("Close",{VbaValue::integer(3),VbaValue::string("RepaintReport"),VbaValue::integer(2)});
    QTimer::singleShot(0,&window,[&] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-module-editor");dialog->findChild<QLineEdit*>("native-module-name")->setText("RepaintEditorModule");auto* text=dialog->findChild<QPlainTextEdit*>("native-module-source");text->setPlainText("Public Sub RepaintReference()\nEnd Sub");QApplication::setActiveWindow(dialog);dialog->activateWindow();text->setFocus();QApplication::processEvents();QTest::keyClick(text,Qt::Key_S,Qt::ControlModifier);QApplication::processEvents();assert(dialog->isVisible() && !dialog->isWindowModified());text->appendPlainText("' pending repaint");const auto draft=text->toPlainText();assert(dialog->isWindowModified());PaintProbe editorPaint;text->viewport()->installEventFilter(&editorPaint);commands->member("RepaintObject",{VbaValue::integer(5),VbaValue::string("RepaintEditorModule")});commands->member("RepaintObject",{});assert(editorPaint.paints>0 && dialog->isWindowModified() && text->toPlainText()==draft);discardDesignerDraft(dialog);});action(window,"+ Modul")->trigger();int error=0;try {commands->member("RepaintObject",{VbaValue::integer(2),VbaValue::string("ClosedRepaintTarget")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==2450);
}


void testNativeSetValueDoubleEvaluation(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE double_eval_rows(id INTEGER PRIMARY KEY,n INTEGER)"));assert(sql.exec("INSERT INTO double_eval_rows VALUES(1,10)"));assert(sql.exec("CREATE TABLE double_eval_audit(n INTEGER)"));
    const auto source=QByteArray("Begin Form\nRecordSource =\"double_eval_rows\"\nWidth =2400\nBegin Section\nHeight =1000\nBegin TextBox\nName =\"Value\"\nControlSource =\"n\"\nWidth =1800\nHeight =300\nEnd\nEnd\nEnd");
    AccessFormPreview form("DoubleEvaluationForm",source,{},db,&window);form.show();QApplication::processEvents();auto root=makePreviewFormObject(form);auto control=root->member("Controls",{VbaValue::string("Value")}).object;
    sql.prepare("INSERT INTO _la_objects VALUES('module','DoubleEvaluationCode',?)");sql.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"vba","Public Function GetSetValueExpression() As String\nCurrentDb.Execute \"INSERT INTO double_eval_audit VALUES(1)\"\nGetSetValueExpression=\"Forms!DoubleEvaluationForm!Value+2\"\nEnd Function"}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();
    const auto macro=[&](const QString& name,const QString& expression) {linaccess::storeNativeMacro(db,name,{{"version",1},{"actions",QJsonArray{QJsonObject{{"action","SetValue"},{"arguments",QJsonArray{"Forms!DoubleEvaluationForm!Value",expression}}}}}});};
    macro("DoubleEvaluationNumber","=42");macro("DoubleEvaluationReference","=\"Forms!DoubleEvaluationForm!Value+1\"");macro("DoubleEvaluationFunction","=GetSetValueExpression()");macro("DoubleEvaluationNull","=Null");macro("DoubleEvaluationError","=CVErr(2015)");macro("DoubleEvaluationDivision","=\"1/0\"");macro("DoubleEvaluationSyntax","=\"1+\"");macro("DoubleEvaluationPrefix","=\"=1\"");macro("DoubleEvaluationLength","=String(4097,65)");
    linaccess::NativeStandardModuleHost host(&window,db,[] {});const auto native=host.applicationObject()->member("DoCmd",{}).object;const auto bound=makePreviewApplicationObject(form)->member("DoCmd",{}).object;
    for(const auto& commands:{native,bound}) {
        commands->member("RunMacro",{VbaValue::string("DoubleEvaluationNumber")});assert(control->scalarValue().number==42);commands->member("RunMacro",{VbaValue::string("DoubleEvaluationReference")});assert(control->scalarValue().number==43);commands->member("RunMacro",{VbaValue::string("DoubleEvaluationFunction")});assert(control->scalarValue().number==45);assert(root->member("Dirty",{}).boolean);root->assign("Dirty",VbaValue::logical(false));
        for(const auto& failure:std::vector<std::pair<const char*,int>>{{"DoubleEvaluationNull",94},{"DoubleEvaluationError",2015},{"DoubleEvaluationDivision",11},{"DoubleEvaluationSyntax",3251},{"DoubleEvaluationPrefix",3251},{"DoubleEvaluationLength",5}}) {int error=0;try {commands->member("RunMacro",{VbaValue::string(failure.first)});}catch(const linaccess::VbaRuntimeError& result) {error=result.number;}if(error!=failure.second) qFatal("SetValue double evaluation %s expected=%d actual=%d",failure.first,failure.second,error);assert(control->scalarValue().number==45 && !root->member("Dirty",{}).boolean);}
    }
    assert(sql.exec("SELECT COUNT(*) FROM double_eval_audit") && sql.next() && sql.value(0).toInt()==2);sql.finish();assert(sql.exec("SELECT n FROM double_eval_rows WHERE id=1") && sql.next() && sql.value(0).toInt()==45);sql.finish();assert(form.close());assert(sql.exec("DELETE FROM _la_objects WHERE kind='module' AND name='DoubleEvaluationCode'"));
}

void testNativeFormRecordFields(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE record_field_rows(id INTEGER PRIMARY KEY AUTOINCREMENT,visible INTEGER,hidden INTEGER DEFAULT 7 CHECK(hidden>=0),note TEXT)"));assert(sql.exec("INSERT INTO record_field_rows(visible,hidden,note) VALUES(10,20,'initial'),(30,40,NULL)"));
    const QByteArray source=R"FORM(Begin Form
RecordSource ="record_field_rows"
Width =2400
Begin Section
Height =1000
Begin TextBox
Name ="VisibleControl"
ControlSource ="visible"
Width =1800
Height =300
End
Begin TextBox
Name ="CalculatedControl"
ControlSource ="=[hidden]+1"
Top =400
Width =1800
Height =300
End
End
End)FORM";
    const QByteArray ownCode=R"VBA(Sub ChangeOwnFields()
Me.hidden=Me.hidden+2
Me!note="local field"
Me!visible=12
End Sub
Sub RefuseMissingOwnField()
Me.NotAField=5
End Sub
)VBA";
    AccessFormPreview form("RecordFieldsForm",source,ownCode,db,&window);form.show();QApplication::processEvents();auto root=makePreviewFormObject(form);auto field=root->objectItem("hidden").object;auto note=root->objectItem("note").object;auto visible=root->objectItem("visible").object;auto* calculated=form.findChild<QLineEdit*>("access-control-CalculatedControl");assert(field && field->isNativeType("access.formfield") && field->member("Name",{}).asText()=="hidden" && field->scalarValue().number==20 && calculated->text()=="21");assert(visible->isNativeType("access.control") && root->member("Controls",{}).object->member("Count",{}).number==2);
    std::vector<VbaValue> ownArguments;assert(form.executeProcedure("ChangeOwnFields",ownArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(field->scalarValue().asNumber()==22&&note->scalarValue().asText()=="local field"&&visible->scalarValue().asNumber()==12&&calculated->text()=="23"&&root->member("Dirty",{}).truthy());
    const auto invalid=form.executeProcedure("RefuseMissingOwnField",ownArguments);assert(invalid.errorNumber==2465);root->member("Undo",{});assert(field->scalarValue().asNumber()==20&&!root->member("Dirty",{}).truthy());
    linaccess::NativeStandardModuleHost host(&window,db,[] {});const auto commands=host.applicationObject()->member("DoCmd",{}).object;
    const auto run=linaccess::executeVbaProcedure(R"VBA(Public Sub ChangeUnboundRecordField()
Forms!RecordFieldsForm!hidden=Forms!RecordFieldsForm!hidden+5
Forms!RecordFieldsForm!note="Änderung"
Forms!RecordFieldsForm!visible=11
End Sub)VBA","ChangeUnboundRecordField",host);if(run.status!=linaccess::VbaExecutionStatus::Completed) qFatal("record field assignment error=%d",run.errorNumber);assert(field->scalarValue().number==25 && note->scalarValue().asText()=="Änderung" && visible->scalarValue().number==11 && calculated->text()=="26" && root->member("Dirty",{}).boolean);assert(sql.exec("SELECT hidden,note,visible FROM record_field_rows WHERE id=1") && sql.next() && sql.value(0).toInt()==20 && sql.value(1).toString()=="initial" && sql.value(2).toInt()==10);sql.finish();root->assign("Dirty",VbaValue::logical(false));assert(sql.exec("SELECT hidden,note,visible FROM record_field_rows WHERE id=1") && sql.next() && sql.value(0).toInt()==25 && sql.value(1).toString()==QString::fromUtf8("Änderung") && sql.value(2).toInt()==11);sql.finish();
    linaccess::storeNativeMacro(db,"RecordFieldMacro",{{"version",1},{"actions",QJsonArray{QJsonObject{{"action","SetValue"},{"arguments",QJsonArray{"Forms!RecordFieldsForm!hidden","Forms!RecordFieldsForm!hidden+1"}}},QJsonObject{{"action","SetValue"},{"arguments",QJsonArray{"Forms!RecordFieldsForm!note","Null"}}}}}});for(const auto& cmd:{commands,makePreviewApplicationObject(form)->member("DoCmd",{}).object}) {cmd->member("RunMacro",{VbaValue::string("RecordFieldMacro")});assert(field->scalarValue().number==26 && note->scalarValue().kind==VbaValue::Kind::Null);root->member("Undo",{});assert(field->scalarValue().number==25 && note->scalarValue().asText()=="Änderung" && !root->member("Dirty",{}).boolean);}
    field->assign("Value",VbaValue::integer(-1));int error=0;try {root->assign("Dirty",VbaValue::logical(false));}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==2501 && root->member("Dirty",{}).boolean && field->scalarValue().number==-1);assert(sql.exec("SELECT hidden FROM record_field_rows WHERE id=1") && sql.next() && sql.value(0).toInt()==25);sql.finish();field->assign("Value",VbaValue::integer(27));root->assign("Dirty",VbaValue::logical(false));
    field->assign("Value",VbaValue::integer(28));auto* visibleEditor=form.findChild<QLineEdit*>("access-control-VisibleControl");assert(visibleEditor);visibleEditor->setFocus();QApplication::processEvents();QTest::keyClick(visibleEditor,Qt::Key_A,Qt::ControlModifier);QTest::keyClicks(visibleEditor,"99");assert(visibleEditor->text()=="99");visible->member("Undo",{});assert(root->member("Dirty",{}).boolean && field->scalarValue().number==28 && visible->scalarValue().number==11);root->member("Undo",{});
    error=0;try {root->objectItem("id").object->assign("Value",VbaValue::integer(99));}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==2448 && !root->member("Dirty",{}).boolean);
    commands->member("GoToRecord",{VbaValue::integer(2),VbaValue::string("RecordFieldsForm"),VbaValue::integer(5)});assert(field->scalarValue().number==7);field->assign("Value",VbaValue::integer(8));note->assign("Value",VbaValue::string("new field row"));root->assign("Dirty",VbaValue::logical(false));assert(sql.exec("SELECT hidden,note FROM record_field_rows WHERE id=3") && sql.next() && sql.value(0).toInt()==8 && sql.value(1).toString()=="new field row");sql.finish();commands->member("GoToRecord",{VbaValue::integer(2),VbaValue::string("RecordFieldsForm"),VbaValue::integer(2)});assert(field->scalarValue().number==27 && note->scalarValue().asText()=="Änderung");
    assert(form.close());error=0;try {field->assign("Value",VbaValue::integer(100));}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==2450);
    assert(sql.exec("CREATE VIEW record_field_readonly AS SELECT hidden,note FROM record_field_rows"));auto readonlySource=source;readonlySource.replace("record_field_rows","record_field_readonly");AccessFormPreview readonly("RecordFieldsReadonly",readonlySource,{},db,&window);auto readonlyRoot=makePreviewFormObject(readonly);assert(readonlyRoot->objectItem("hidden").object->scalarValue().number==27);error=0;try {readonlyRoot->assignItem("hidden",VbaValue::integer(100));}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==2448 && !readonlyRoot->member("Dirty",{}).boolean);assert(readonly.close());
}

void testNativeTypedSelectionFilters(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE typed_filter_rows(id INTEGER PRIMARY KEY, label TEXT, amount CURRENCY_TICKS)"));
    assert(sql.exec("INSERT INTO typed_filter_rows VALUES(1,'O''Reilly*',12345),(2,'Other',12346),(3,'O''ReillyX',12345),(4,'Large exact',9007199254740992),(5,'Adjacent exact',9007199254740993),(6,NULL,NULL)"));sql.finish();
    sql.prepare("INSERT INTO _la_objects VALUES('query',?,?)");sql.addBindValue("Typed selection readonly");
    sql.addBindValue(QString::fromUtf8(QJsonDocument(QJsonObject{{"sql","SELECT id,label,amount FROM typed_filter_rows ORDER BY id DESC"}}).toJson(QJsonDocument::Compact)));assert(sql.exec());sql.finish();
    NativeStandardModuleHost host(&window,db,[]{});auto commands=host.applicationObject()->member("DoCmd",{}).object;
    commands->member("OpenTable",{VbaValue::string("typed_filter_rows")});
    auto* tabs=window.findChild<QTabWidget*>();auto* page=tabs->currentWidget();auto* view=page->findChild<QTableView*>();auto* model=qobject_cast<AccessTableModel*>(view->model());
    assert(tabs&&page&&view&&model&&model->rowCount()==6);
    const auto apply=[&](QString text){commands->member("ApplyFilter",{VbaValue::missing(),VbaValue::string(text.toStdString())});};
    // This old path silently returned zero rows for two valid Currency
    // values. High adjacent ticks also must not compare through Double.
    model->sort(0,Qt::DescendingOrder);apply("[amount] = CCur('1.2345')");
    assert(model->rowCount()==2&&model->QSqlTableModel::data(model->index(0,2),Qt::EditRole).toLongLong()==12345&&model->QSqlTableModel::data(model->index(1,2),Qt::EditRole).toLongLong()==12345);
    commands->member("ShowAllRecords",{});assert(model->rowCount()==6);
    apply("[typed_filter_rows].[amount] = CCur('900719925474.0992')");
    assert(model->rowCount()==1&&model->record(0).value("id").toInt()==4);
    commands->member("ShowAllRecords",{});assert(model->rowCount()==6);
    auto* records=window.findChild<QMenu*>("native-records-menu");assert(records);
    auto* filter=records->findChild<QAction*>("native-filter-selection");auto* remove=records->findChild<QAction*>("native-filter-remove");auto* reapply=records->findChild<QAction*>("native-filter-apply");assert(filter&&remove&&reapply);
    const auto refresh=[&]{assert(QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection));};
    const auto byId=[&](int id,int column){
        for(int row=0;row<view->model()->rowCount();++row)if(view->model()->index(row,0).data().toInt()==id){
            const auto cell=view->model()->index(row,column);view->setCurrentIndex(cell);view->selectionModel()->select(cell,QItemSelectionModel::ClearAndSelect);
            QApplication::setActiveWindow(&window);view->setFocus();QApplication::processEvents();return;
        }assert(false);
    };
    byId(1,2);refresh();assert(filter->isEnabled());filter->trigger();QApplication::processEvents();
    assert(model->rowCount()==2&&model->record(0).value("id").toInt()==3&&model->record(1).value("id").toInt()==1&&!model->isDirty());
    byId(1,1);assert(executeVbaProcedure("Sub SelectionFilter()\nDoCmd.RunCommand acCmdFilterBySelection\nEnd Sub","SelectionFilter",host).status==VbaExecutionStatus::Completed);
    assert(model->rowCount()==1&&model->record(0).value("id").toInt()==1&&page->property("la_datasheet_filter").toString().contains(" AND "));
    refresh();assert(remove->isEnabled());remove->trigger();QApplication::processEvents();
    assert(model->rowCount()==6&&model->nativeSortState().first==-1&&page->property("la_datasheet_filter").toString().isEmpty());
    refresh();assert(reapply->isEnabled());reapply->trigger();QApplication::processEvents();
    assert(model->rowCount()==1&&model->record(0).value("id").toInt()==1&&model->nativeSortState()==qMakePair(0,Qt::DescendingOrder));
    commands->member("RunCommand",{VbaValue::integer(144)});assert(model->rowCount()==6);
    byId(6,2);refresh();assert(filter->isEnabled());filter->trigger();assert(model->rowCount()==1&&model->record(0).value("id").toInt()==6);
    commands->member("RunCommand",{VbaValue::integer(144)});assert(model->rowCount()==6);
    byId(1,2);view->selectionModel()->select(model->index(view->currentIndex().row(),1),QItemSelectionModel::Select);refresh();assert(!filter->isEnabled());
    assert(!model->isDirty());commands->member("Close",{VbaValue::integer(0),VbaValue::string("typed_filter_rows")});
    // Real read-only query result: the same field-value and toolbar routes
    // use its actual typed projection, never an editable backing model.
    commands->member("OpenQuery",{VbaValue::string("Typed selection readonly"),VbaValue::integer(0),VbaValue::integer(2)});
    page=tabs->currentWidget();view=page->findChild<QTableView*>("native-query-view");assert(view&&view->model()->rowCount()==6);
    byId(3,2);refresh();assert(filter->isEnabled());filter->trigger();QApplication::processEvents();
    assert(view->model()->rowCount()==2&&view->model()->index(0,0).data().toInt()==3&&view->model()->index(1,0).data().toInt()==1&&!(view->model()->flags(view->model()->index(0,2))&Qt::ItemIsEditable));
    refresh();assert(remove->isEnabled());remove->trigger();assert(view->model()->rowCount()==6);
    refresh();assert(reapply->isEnabled());reapply->trigger();assert(view->model()->rowCount()==2);
    commands->member("RunCommand",{VbaValue::integer(144)});assert(view->model()->rowCount()==6);
    commands->member("Close",{VbaValue::integer(1),VbaValue::string("Typed selection readonly")});
    assert(sql.exec("SELECT count(*),sum(amount=12345),sum(amount IS NULL),sum(amount=9007199254740992),sum(amount=9007199254740993) FROM typed_filter_rows")&&sql.next()&&sql.value(0).toInt()==6&&sql.value(1).toInt()==2&&sql.value(2).toInt()==1&&sql.value(3).toInt()==1&&sql.value(4).toInt()==1);sql.finish();
    assert(sql.exec("DELETE FROM _la_objects WHERE kind='query' AND name='Typed selection readonly'"));assert(sql.exec("DROP TABLE typed_filter_rows"));sql.finish();
}

void testNativeSelectionValueKinds(MainWindow& window,QSqlDatabase db,const std::function<void(const char*)>& phase) {
    using namespace linaccess;
    // Use the real native designer's Decimal declaration instead of
    // synthesizing unverified field precision/scale metadata.
    auto dao=makeDaoDatabase(db);auto table=dao->member("CreateTableDef",{VbaValue::string("typed_selection_values")}).object;
    const auto fields=table->member("Fields",{}).object;
    for(const auto& item:std::vector<std::pair<std::string,int>>{{"id",4},{"stamp",8},{"flag",1},{"singlev",6},{"doublev",7},{"money",5}}) {
        fields->member("Append",{table->member("CreateField",{VbaValue::string(item.first),VbaValue::integer(item.second)})});
    }
    appendDesignerDecimalField(table,"precise",28,4,false);
    auto index=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;index->assign("Primary",VbaValue::logical(true));index->member("Fields",{}).object->member("Append",{index->member("CreateField",{VbaValue::string("id")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});
    dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    const auto types=sqliteColumnTypes(db,"typed_selection_values");
    QSqlQuery sql(db);assert(sql.prepare("INSERT INTO typed_selection_values(id,stamp,flag,singlev,doublev,money,precise) VALUES(?,?,?,?,?,?,?)"));
    for(int row=1;row<=3;++row) {
        sql.bindValue(0,row);
        if(row==3)for(int col=1;col<7;++col)sql.bindValue(col,QVariant{});
        else {
            sql.bindValue(1,row==1?"2004-02-29 12:34:56":"2004-02-29 12:34:57");sql.bindValue(2,row==1?-1:0);
            sql.bindValue(3,row==1?static_cast<double>(0.1f):static_cast<double>(0.2f));
            sql.bindValue(4,row==1?0.1:0.10000000000000002);
            sql.bindValue(5,sqlFieldValue(VbaValue::currency(row==1?12345:12346),types.value("money")));
            sql.bindValue(6,sqlDecimalFieldValue(decimalLiteral(row==1?"9007199254740993.0001":"9007199254740993.0002"),28,4));
        }
        assert(sql.exec());
    }sql.finish();
    const auto digest=[&] {
        assert(sql.exec("SELECT * FROM typed_selection_values ORDER BY id"));QVector<QVariantList> rows;
        while(sql.next()){QVariantList row;for(int i=0;i<sql.record().count();++i)row.append(sql.value(i));rows.append(row);}sql.finish();return rows;
    };
    const auto before=digest();assert(before.size()==3);
    NativeStandardModuleHost host(&window,db,[]{});auto commands=host.applicationObject()->member("DoCmd",{}).object;
    commands->member("OpenTable",{VbaValue::string("typed_selection_values")});
    auto* tabs=window.findChild<QTabWidget*>();auto* page=tabs->currentWidget();auto* view=page->findChild<QTableView*>();auto* model=qobject_cast<AccessTableModel*>(view->model());assert(model&&model->rowCount()==3);
    auto* records=window.findChild<QMenu*>("native-records-menu");assert(records);
    auto* filter=records->findChild<QAction*>("native-filter-selection");auto* exclude=records->findChild<QAction*>("native-filter-exclude-selection");auto* remove=records->findChild<QAction*>("native-filter-remove");assert(filter&&exclude&&remove);
    const auto refresh=[&]{assert(QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection));};
    const auto select=[&](int id,int col){
        for(int r=0;r<view->model()->rowCount();++r)if(view->model()->index(r,0).data().toInt()==id){
            const auto cell=view->model()->index(r,col);view->setCurrentIndex(cell);view->selectionModel()->select(cell,QItemSelectionModel::ClearAndSelect);QApplication::setActiveWindow(&window);view->setFocus();QApplication::processEvents();return;
        }assert(false);
    };
    for(int col=1;col<7;++col) {
        select(1,col);refresh();assert(filter->isEnabled()&&exclude->isEnabled());filter->trigger();QApplication::processEvents();
        assert(view->model()->rowCount()==1&&view->model()->index(0,0).data().toInt()==1);refresh();assert(remove->isEnabled());remove->trigger();
        select(1,col);refresh();exclude->trigger();QApplication::processEvents();
        assert(view->model()->rowCount()==1&&view->model()->index(0,0).data().toInt()==2);commands->member("RunCommand",{VbaValue::integer(144)});
        select(3,col);refresh();filter->trigger();QApplication::processEvents();assert(view->model()->rowCount()==1&&view->model()->index(0,0).data().toInt()==3);commands->member("RunCommand",{VbaValue::integer(144)});
        select(3,col);refresh();exclude->trigger();QApplication::processEvents();assert(view->model()->rowCount()==2);
        commands->member("RunCommand",{VbaValue::integer(144)});assert(view->model()->rowCount()==3);
    }
    // True native table context menu, not a synthetic command route.
    // Tab applies and retains the input; Enter closes with an additional
    // exact Currency predicate; a stale selected cell must not be used.
    const auto contextPopup=[&](bool stale){QTimer::singleShot(0,&window,[&,stale]{auto* menu=qobject_cast<QMenu*>(QApplication::activePopupWidget());assert(menu&&menu->objectName()=="native-datasheet-context-menu");
        QPointer<QLineEdit> input=menu->findChild<QLineEdit*>("native-table-filter-for-input");assert(input&&input->isVisible());QTest::mouseClick(input,Qt::LeftButton);QApplication::processEvents();assert(input->hasFocus());
        if(stale){input->setText("1.2345");view->setCurrentIndex(view->model()->index(1,2));QApplication::processEvents();if(input&&menu->isVisible())QTest::keyClick(input,Qt::Key_Return);return;}
        input->setText(">=1.2345");QTest::keyClick(input,Qt::Key_Tab);QApplication::processEvents();assert(menu->isVisible()&&input&&input->hasFocus()&&view->model()->rowCount()==2&&view->currentIndex().column()==5);
        input->setText(">1.2345");QTest::keyClick(input,Qt::Key_Return);
    });const auto pos=view->visualRect(view->currentIndex()).center();QContextMenuEvent e(QContextMenuEvent::Mouse,pos,view->viewport()->mapToGlobal(pos));QApplication::sendEvent(view->viewport(),&e);QApplication::processEvents();};
    select(1,5);contextPopup(false);assert(view->model()->rowCount()==1&&view->model()->index(0,0).data().toInt()==2&&view->currentIndex().column()==5&&digest()==before);
    commands->member("RunCommand",{VbaValue::integer(144)});assert(view->model()->rowCount()==3);
    select(1,5);contextPopup(true);assert(view->model()->rowCount()==3&&page->property("la_datasheet_filter").toString().isEmpty()&&digest()==before);
    // A real physical table also supports the shared Filter By Form row
    // layout, typed predicates across fields and native saved criteria.
    auto* byForm=records->findChild<QAction*>("native-filter-by-form");assert(byForm);select(1,5);refresh();assert(byForm->isEnabled());
    const auto criteriaView=[&](bool initial,bool apply){QTimer::singleShot(0,&window,[&,initial,apply]{auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="access-filter-by-form");auto* tabs=dialog->findChild<QTabWidget*>("access-filter-by-form-tabs");assert(tabs&&tabs->count()>=2);
        auto* money=tabs->widget(0)->findChild<QLineEdit*>("access-filter-by-form-money");auto* flag=tabs->widget(0)->findChild<QLineEdit*>("access-filter-by-form-flag");auto* id=tabs->widget(1)->findChild<QLineEdit*>("access-filter-by-form-id");assert(money&&flag&&id&&money->width()==qMax(20,view->columnWidth(5)));
        if(initial){assert(money->text().isEmpty()&&flag->text().isEmpty()&&id->text().isEmpty());money->setText(">1.2345");flag->setText("False");id->setText("1");assert(tabs->count()==3);
            if(page->property("la_project_object_kind").toString()=="table") {
            auto* saveQuery=dialog->findChild<QPushButton*>("filter-by-form-save-query");auto* loadQuery=dialog->findChild<QPushButton*>("filter-by-form-load-query");assert(saveQuery&&loadQuery);
            QTimer::singleShot(0,&window,[&]{auto* prompt=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(prompt);prompt->setTextValue("Filter By Form saved");prompt->accept();});
            saveQuery->click();assert(accessQuerySource(db,"Filter By Form saved").contains("WHERE")&&view->model()->rowCount()==3&&digest()==before);
            money->setText(">999");
            QTimer::singleShot(0,&window,[&]{auto* prompt=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(prompt&&prompt->comboBoxItems().contains("Filter By Form saved"));prompt->setTextValue("Filter By Form saved");prompt->accept();});
            loadQuery->click();assert(dialog->isVisible()&&tabs->widget(0)->findChild<QLineEdit*>("access-filter-by-form-money")->text()==">1.2345"&&tabs->widget(1)->findChild<QLineEdit*>("access-filter-by-form-id")->text()=="1");
            }
        }
        else {assert(money->text()==">1.2345"&&flag->text()=="False"&&id->text()=="1");id->setText("3");}
        if(apply)dialog->findChild<QPushButton*>("access-filter-by-form-apply")->click();else dialog->reject();});};
    const auto displayed=[&]{QSet<int> ids;for(int r=0;r<view->model()->rowCount();++r)ids.insert(view->model()->index(r,0).data().toInt());return ids;};
    criteriaView(true,true);byForm->trigger();assert(displayed()==QSet<int>({1,2})&&digest()==before&&!model->isDirty());
    select(1,5);refresh();assert(byForm->isEnabled());criteriaView(false,false);byForm->trigger();assert(displayed()==QSet<int>({1,2}));
    select(1,5);criteriaView(false,true);commands->member("RunCommand",{VbaValue::integer(207)});assert(displayed()==QSet<int>({2,3}));
    commands->member("RunCommand",{VbaValue::integer(144)});assert(view->model()->rowCount()==3);
    commands->member("ApplyFilter",{VbaValue::missing(),VbaValue::string("[id]=1")});refresh();assert(!byForm->isEnabled());commands->member("RunCommand",{VbaValue::integer(144)});
    assert(!model->isDirty()&&digest()==before);
    // Actual Access-style advanced filter design surface: AND within a
    // criterion row, OR across rows, and sort independent of filtering.
    auto* advanced=records->findChild<QAction*>("native-filter-advanced");assert(advanced);
    const auto advancedWindow=[&](bool initial,bool apply){QTimer::singleShot(0,&window,[&,initial,apply]{
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="access-advanced-filter");
        auto* grid=dialog->findChild<QTableWidget*>("access-advanced-filter-grid");assert(grid&&grid->rowCount()==10&&grid->columnCount()==8);
        const auto field=[&](int col){return dialog->findChild<QComboBox*>("advanced-field-"+QString::number(col));};
        const auto sort=[&](int col){return dialog->findChild<QComboBox*>("advanced-sort-"+QString::number(col));};
        const auto criterion=[&](int col,int row){return dialog->findChild<QLineEdit*>("advanced-criterion-"+QString::number(col)+"-"+QString::number(row));};
        auto* submit=dialog->findChild<QPushButton*>("access-advanced-filter-apply");assert(submit);
        if(initial) {
            field(0)->setCurrentIndex(field(0)->findData(5));sort(0)->setCurrentIndex(sort(0)->findData(-1));criterion(0,0)->setText(">1.2345");
            field(1)->setCurrentIndex(field(1)->findData(2));criterion(1,0)->setText("False");
            field(2)->setCurrentIndex(field(2)->findData(0));sort(2)->setCurrentIndex(sort(2)->findData(int(Qt::DescendingOrder)));criterion(2,1)->setText("1");
            // Duplicate physical order keys remain unsupported rather than
            // silently conflicting. Multiple distinct keys are valid.
            field(3)->setCurrentIndex(field(3)->findData(0));sort(3)->setCurrentIndex(sort(3)->findData(int(Qt::AscendingOrder)));submit->click();assert(dialog->isVisible());
            sort(3)->setCurrentIndex(sort(3)->findData(-1));field(3)->setCurrentIndex(field(3)->findData(-1));
            // Save writes a real query definition, not the live table filter.
            auto* saveQuery=dialog->findChild<QPushButton*>("advanced-save-query");auto* loadQuery=dialog->findChild<QPushButton*>("advanced-load-query");assert(saveQuery&&loadQuery);
            const auto answerName=[&]{QTimer::singleShot(0,&window,[&]{auto* prompt=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(prompt);prompt->setTextValue("Advanced typed filter");prompt->accept();});};
            answerName();saveQuery->click();assert(dialog->isVisible()&&view->model()->rowCount()==3&&page->property("la_datasheet_filter").toString().isEmpty()&&digest()==before);
            const auto savedSql=accessQuerySource(db,"Advanced typed filter");assert(savedSql.startsWith("SELECT * FROM")&&savedSql.contains("ORDER BY")&&savedSql.contains("WHERE"));
            criterion(0,0)->setText(">999");answerName();saveQuery->click();assert(accessQuerySource(db,"Advanced typed filter")==savedSql);
            QTimer::singleShot(0,&window,[&]{auto* prompt=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(prompt&&prompt->comboBoxItems().contains("Advanced typed filter"));prompt->setTextValue("Advanced typed filter");prompt->accept();});
            loadQuery->click();assert(dialog->isVisible()&&criterion(0,0)->text()==">1.2345"&&criterion(2,1)->text()=="1"&&view->model()->rowCount()==3);
        }else {
            assert(field(0)->currentData().toInt()==5&&criterion(0,0)->text()==">1.2345"&&field(1)->currentData().toInt()==2&&criterion(1,0)->text()=="False");
            assert(field(2)->currentData().toInt()==0&&sort(2)->currentData().toInt()==int(Qt::DescendingOrder)&&criterion(2,1)->text()=="1");criterion(2,1)->setText("3");
        }
        if(apply)submit->click();else dialog->reject();
    });};
    select(1,5);refresh();assert(advanced->isEnabled());advancedWindow(true,true);commands->member("RunCommand",{VbaValue::integer(99)});
    assert(displayed()==QSet<int>({1,2})&&model->record(0).value("id").toInt()==2&&model->nativeSortState()==qMakePair(0,Qt::DescendingOrder)&&digest()==before);
    select(1,5);refresh();assert(advanced->isEnabled());advancedWindow(false,false);advanced->trigger();assert(displayed()==QSet<int>({1,2}));
    select(1,5);advancedWindow(false,true);advanced->trigger();assert(displayed()==QSet<int>({2,3})&&model->record(0).value("id").toInt()==3&&digest()==before);
    commands->member("RunCommand",{VbaValue::integer(144)});assert(displayed()==QSet<int>({1,2,3})&&model->nativeSortState().first==-1);
    commands->member("RunCommand",{VbaValue::integer(93)});assert(displayed()==QSet<int>({2,3})&&model->record(0).value("id").toInt()==3&&digest()==before);
    commands->member("RunCommand",{VbaValue::integer(144)});assert(displayed()==QSet<int>({1,2,3}));
    commands->member("ApplyFilter",{VbaValue::missing(),VbaValue::string("[id]=1")});refresh();assert(!advanced->isEnabled());commands->member("RunCommand",{VbaValue::integer(144)});
    // Load the actual advanced-grid saved query into the form-shaped
    // criteria view. Both the AND/OR rows and saved descending sort apply.
    select(1,5);refresh();assert(byForm->isEnabled());
    QTimer::singleShot(0,&window,[&]{auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="access-filter-by-form");
        auto* loadQuery=dialog->findChild<QPushButton*>("filter-by-form-load-query");assert(loadQuery);
        QTimer::singleShot(0,&window,[&]{auto* prompt=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(prompt&&prompt->comboBoxItems().contains("Advanced typed filter"));prompt->setTextValue("Advanced typed filter");prompt->accept();});
        loadQuery->click();auto* tabs=dialog->findChild<QTabWidget*>("access-filter-by-form-tabs");
        assert(tabs&&tabs->widget(0)->findChild<QLineEdit*>("access-filter-by-form-money")->text()==">1.2345"&&tabs->widget(1)->findChild<QLineEdit*>("access-filter-by-form-id")->text()=="1");
        dialog->findChild<QPushButton*>("access-filter-by-form-apply")->click();
    });byForm->trigger();assert(displayed()==QSet<int>({1,2})&&model->record(0).value("id").toInt()==2&&model->nativeSortState()==qMakePair(0,Qt::DescendingOrder)&&digest()==before);
    commands->member("RunCommand",{VbaValue::integer(144)});
    assert(!model->isDirty()&&digest()==before);commands->member("Close",{VbaValue::integer(0),VbaValue::string("typed_selection_values")});
    commands->member("OpenQuery",{VbaValue::string("Filter By Form saved"),VbaValue::integer(0),VbaValue::integer(2)});
    page=tabs->currentWidget();view=page->findChild<QTableView*>("native-query-view");assert(view&&view->model()->columnCount()==7&&displayed()==QSet<int>({1,2})&&digest()==before);
    commands->member("Close",{VbaValue::integer(1),VbaValue::string("Filter By Form saved")});
    commands->member("OpenQuery",{VbaValue::string("Advanced typed filter"),VbaValue::integer(0),VbaValue::integer(2)});
    page=tabs->currentWidget();view=page->findChild<QTableView*>("native-query-view");assert(view&&view->model()->columnCount()==7&&view->model()->rowCount()==2);
    assert(view->model()->index(0,0).data().toInt()==2&&view->model()->index(1,0).data().toInt()==1&&digest()==before);
    commands->member("Close",{VbaValue::integer(1),VbaValue::string("Advanced typed filter")});
    // Actual tied records demonstrate that the second ordering key is
    // used, not just stored as metadata next to the first sort.
    assert(sql.exec("CREATE TABLE advanced_order_rows(id INTEGER PRIMARY KEY,bucket INTEGER,val INTEGER)"));
    assert(sql.exec("INSERT INTO advanced_order_rows VALUES(1,1,1),(4,1,1),(2,2,1),(3,2,1),(5,2,0)"));sql.finish();
    commands->member("OpenTable",{VbaValue::string("advanced_order_rows")});page=tabs->currentWidget();view=page->findChild<QTableView*>();model=qobject_cast<AccessTableModel*>(view->model());assert(model&&model->rowCount()==5);
    const auto ordered=[&]{QVector<int> result;for(int r=0;r<model->rowCount();++r)result.append(model->record(r).value("id").toInt());return result;};
    const QVector<QPair<int,Qt::SortOrder>> expectedSort{{1,Qt::AscendingOrder},{0,Qt::DescendingOrder}};
    const auto multi=[&](bool initial){QTimer::singleShot(0,&window,[&,initial]{
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="access-advanced-filter");
        const auto field=[&](int col){return dialog->findChild<QComboBox*>("advanced-field-"+QString::number(col));};
        const auto sort=[&](int col){return dialog->findChild<QComboBox*>("advanced-sort-"+QString::number(col));};
        auto* criteria=dialog->findChild<QLineEdit*>("advanced-criterion-2-0");assert(criteria);
        if(initial){field(0)->setCurrentIndex(field(0)->findData(1));sort(0)->setCurrentIndex(sort(0)->findData(int(Qt::AscendingOrder)));
            field(1)->setCurrentIndex(field(1)->findData(0));sort(1)->setCurrentIndex(sort(1)->findData(int(Qt::DescendingOrder)));
            field(2)->setCurrentIndex(field(2)->findData(2));criteria->setText("1");dialog->findChild<QPushButton*>("access-advanced-filter-apply")->click();
        }else {assert(field(0)->currentData().toInt()==1&&sort(0)->currentData().toInt()==int(Qt::AscendingOrder)&&field(1)->currentData().toInt()==0&&sort(1)->currentData().toInt()==int(Qt::DescendingOrder)&&criteria->text()=="1");dialog->reject();}
    });};
    select(1,0);refresh();assert(advanced->isEnabled());multi(true);advanced->trigger();
    assert(ordered()==QVector<int>({4,1,3,2})&&model->nativeSortOrdering()==expectedSort&&!model->isDirty());
    select(1,0);multi(false);commands->member("RunCommand",{VbaValue::integer(99)});assert(ordered()==QVector<int>({4,1,3,2}));
    commands->member("RunCommand",{VbaValue::integer(144)});assert(model->rowCount()==5&&model->nativeSortOrdering().isEmpty());
    commands->member("RunCommand",{VbaValue::integer(93)});assert(ordered()==QVector<int>({4,1,3,2})&&model->nativeSortOrdering()==expectedSort);
    select(4,0);refresh();auto* ascending=records->findChild<QAction*>("native-sort-ascending");assert(ascending&&ascending->isEnabled());ascending->trigger();
    assert((ordered()==QVector<int>({1,2,3,4})&&model->nativeSortOrdering()==QVector<QPair<int,Qt::SortOrder>>({{0,Qt::AscendingOrder}})));
    assert(sql.exec("SELECT COUNT(*) FROM advanced_order_rows")&&sql.next()&&sql.value(0).toInt()==5);sql.finish();
    commands->member("Close",{VbaValue::integer(0),VbaValue::string("advanced_order_rows")});
    // Actual readonly query result order, independent of the underlying
    // table's state. The saved source has a WHERE and its own ORDER BY.
    sql.prepare("INSERT INTO _la_objects VALUES('query',?,?)");sql.addBindValue("Advanced ordered read-only");
    sql.addBindValue(QString::fromUtf8(QJsonDocument(QJsonObject{{"sql","SELECT bucket,id,val FROM advanced_order_rows WHERE val=1 ORDER BY id"}}).toJson(QJsonDocument::Compact)));assert(sql.exec());sql.finish();
    commands->member("OpenQuery",{VbaValue::string("Advanced ordered read-only"),VbaValue::integer(0),VbaValue::integer(2)});
    page=tabs->currentWidget();view=page->findChild<QTableView*>("native-query-view");assert(view&&view->model()->columnCount()==3);
    const auto readOrder=[&]{QVector<int> result;for(int r=0;r<view->model()->rowCount();++r)result.append(view->model()->index(r,1).data().toInt());return result;};
    const auto focusRead=[&]{view->setCurrentIndex(view->model()->index(0,1));view->selectionModel()->select(view->currentIndex(),QItemSelectionModel::ClearAndSelect);QApplication::setActiveWindow(&window);view->setFocus();QApplication::processEvents();refresh();};
    const auto advancedRead=[&](bool initial){QTimer::singleShot(0,&window,[&,initial]{
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="access-advanced-filter");
        const auto field=[&](int col){return dialog->findChild<QComboBox*>("advanced-field-"+QString::number(col));};
        const auto sort=[&](int col){return dialog->findChild<QComboBox*>("advanced-sort-"+QString::number(col));};
        auto* criteria=dialog->findChild<QLineEdit*>("advanced-criterion-1-0");assert(criteria);
        if(initial){field(0)->setCurrentIndex(field(0)->findText("bucket"));sort(0)->setCurrentIndex(sort(0)->findData(int(Qt::AscendingOrder)));
            field(1)->setCurrentIndex(field(1)->findText("id"));sort(1)->setCurrentIndex(sort(1)->findData(int(Qt::DescendingOrder)));criteria->setText(">1");
            dialog->findChild<QPushButton*>("access-advanced-filter-apply")->click();
        }else {assert(field(0)->currentText()=="bucket"&&sort(0)->currentData().toInt()==int(Qt::AscendingOrder)&&field(1)->currentText()=="id"&&sort(1)->currentData().toInt()==int(Qt::DescendingOrder)&&criteria->text()==">1");dialog->reject();}
    });};
    assert(readOrder()==QVector<int>({1,2,3,4}));focusRead();assert(advanced->isEnabled());QPointer<QAbstractItemModel> originalRead=view->model();advancedRead(true);advanced->trigger();
    assert(view->model()!=originalRead&&readOrder()==QVector<int>({4,3,2}));
    QPointer<QAbstractItemModel> beforeRequery=view->model();commands->member("Requery",{});assert(view->model()!=beforeRequery&&readOrder()==QVector<int>({4,3,2}));
    focusRead();assert(advanced->isEnabled());advancedRead(false);commands->member("RunCommand",{VbaValue::integer(99)});assert(readOrder()==QVector<int>({4,3,2}));
    commands->member("RunCommand",{VbaValue::integer(144)});assert(readOrder()==QVector<int>({1,2,3,4}));
    commands->member("RunCommand",{VbaValue::integer(93)});assert(readOrder()==QVector<int>({4,3,2}));
    commands->member("ShowAllRecords",{});assert(readOrder()==QVector<int>({4,1,3,2}));
    focusRead();commands->member("RunCommand",{VbaValue::integer(144)});assert(readOrder()==QVector<int>({1,2,3,4}));
    commands->member("RunCommand",{VbaValue::integer(93)});assert(readOrder()==QVector<int>({4,1,3,2}));
    assert(sql.exec("SELECT COUNT(*) FROM advanced_order_rows")&&sql.next()&&sql.value(0).toInt()==5);sql.finish();
    commands->member("Close",{VbaValue::integer(1),VbaValue::string("Advanced ordered read-only")});
    phase("table and readonly query advanced ordering");
    // Same exact tied physical source, but this time the actual writable
    // complete saved-query grid. Base ORDER BY and user order are distinct.
    sql.prepare("INSERT INTO _la_objects VALUES('query',?,?)");sql.addBindValue("Advanced ordered editable");
    sql.addBindValue(QString::fromUtf8(QJsonDocument(QJsonObject{{"sql","SELECT * FROM advanced_order_rows WHERE val=1 ORDER BY id ASC"}}).toJson(QJsonDocument::Compact)));assert(sql.exec());sql.finish();
    commands->member("OpenQuery",{VbaValue::string("Advanced ordered editable"),VbaValue::integer(0),VbaValue::integer(1)});
    page=tabs->currentWidget();view=page->findChild<QTableView*>("native-editable-query-view");assert(view);model=qobject_cast<AccessTableModel*>(view->model());assert(model&&!model->isReadOnly());
    const QVector<QPair<int,Qt::SortOrder>> baseSort{{0,Qt::AscendingOrder}};const auto orderedBase=page->property("la_datasheet_base_filter");
    assert(ordered()==QVector<int>({1,2,3,4})&&model->nativeSortOrdering()==baseSort&&!orderedBase.toString().isEmpty());
    focusRead();assert(advanced->isEnabled());advancedRead(true);advanced->trigger();
    assert(view->model()==model&&ordered()==QVector<int>({4,3,2})&&model->nativeSortOrdering()==expectedSort&&page->property("la_datasheet_base_filter")==orderedBase);
    commands->member("Requery",{});assert(view->model()==model&&ordered()==QVector<int>({4,3,2})&&model->nativeSortOrdering()==expectedSort);
    focusRead();assert(advanced->isEnabled());advancedRead(false);commands->member("RunCommand",{VbaValue::integer(99)});assert(ordered()==QVector<int>({4,3,2}));
    commands->member("RunCommand",{VbaValue::integer(144)});assert(ordered()==QVector<int>({1,2,3,4})&&model->nativeSortOrdering()==baseSort);
    commands->member("RunCommand",{VbaValue::integer(93)});assert(ordered()==QVector<int>({4,3,2})&&model->nativeSortOrdering()==expectedSort);
    commands->member("ShowAllRecords",{});assert(ordered()==QVector<int>({4,1,3,2})&&model->nativeSortOrdering()==expectedSort);
    focusRead();commands->member("RunCommand",{VbaValue::integer(144)});assert(ordered()==QVector<int>({1,2,3,4})&&model->nativeSortOrdering()==baseSort);
    commands->member("RunCommand",{VbaValue::integer(93)});assert(ordered()==QVector<int>({4,1,3,2})&&model->nativeSortOrdering()==expectedSort);
    assert(page->property("la_datasheet_base_filter")==orderedBase&&!model->isDirty());
    assert(sql.exec("SELECT COUNT(*) FROM advanced_order_rows")&&sql.next()&&sql.value(0).toInt()==5);sql.finish();
    commands->member("Close",{VbaValue::integer(1),VbaValue::string("Advanced ordered editable")});
    // Read-only query result transports exact Decimal as canonical text,
    // yet the menu must still form an exact typed predicate.
    sql.prepare("INSERT INTO _la_objects VALUES('query',?,?)");sql.addBindValue("Typed value kinds readonly");
    sql.addBindValue(QString::fromUtf8(QJsonDocument(QJsonObject{{"sql","SELECT id,stamp,precise FROM typed_selection_values ORDER BY id"}}).toJson(QJsonDocument::Compact)));assert(sql.exec());sql.finish();
    commands->member("OpenQuery",{VbaValue::string("Typed value kinds readonly"),VbaValue::integer(0),VbaValue::integer(2)});
    page=tabs->currentWidget();view=page->findChild<QTableView*>("native-query-view");assert(view&&view->model()->rowCount()==3);
    // Actual saved read-only physical projection, not a table substitution.
    // Date and integer criteria use the underlying physical types; Decimal
    // is not exposed as a BuildCriteria input until its grammar is proven.
    const auto queryCriteria=[&](bool initial,bool apply){QTimer::singleShot(0,&window,[&,initial,apply]{auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="access-filter-by-form");auto* tabs=dialog->findChild<QTabWidget*>("access-filter-by-form-tabs");assert(tabs&&tabs->count()>=2);
        auto* id=tabs->widget(0)->findChild<QLineEdit*>("access-filter-by-form-id");auto* stamp=tabs->widget(0)->findChild<QLineEdit*>("access-filter-by-form-stamp");auto* alternative=tabs->widget(1)->findChild<QLineEdit*>("access-filter-by-form-stamp");assert(id&&stamp&&alternative&&!tabs->widget(0)->findChild<QLineEdit*>("access-filter-by-form-precise")&&stamp->width()==qMax(20,view->columnWidth(1)));
        if(initial){assert(id->text().isEmpty()&&stamp->text().isEmpty()&&alternative->text().isEmpty());id->setText("<>2");stamp->setText("<2004-03-01");alternative->setText("Is Null");}
        else {assert(id->text()=="<>2"&&stamp->text()=="<2004-03-01"&&alternative->text()=="Is Null");id->setText("2");}
        if(apply)dialog->findChild<QPushButton*>("access-filter-by-form-apply")->click();else dialog->reject();});};
    select(1,1);refresh();assert(byForm->isEnabled());queryCriteria(true,true);byForm->trigger();assert(displayed()==QSet<int>({1,3})&&digest()==before);
    select(1,1);refresh();assert(byForm->isEnabled());queryCriteria(false,false);byForm->trigger();assert(displayed()==QSet<int>({1,3}));
    select(1,1);queryCriteria(false,true);commands->member("RunCommand",{VbaValue::integer(207)});assert(displayed()==QSet<int>({2,3}));
    commands->member("ShowAllRecords",{});assert(view->model()->rowCount()==3);
    // The true read-only result context menu must keep the actual field
    // when Tab replaces the model, not reuse its now-invalid old index.
    const auto queryPopup=[&](bool stale){QTimer::singleShot(0,&window,[&,stale]{auto* menu=qobject_cast<QMenu*>(QApplication::activePopupWidget());assert(menu&&menu->objectName()=="native-query-context-menu");QPointer<QLineEdit> input=menu->findChild<QLineEdit*>("native-query-filter-for-input");assert(input&&input->isVisible());QTest::mouseClick(input,Qt::LeftButton);QApplication::processEvents();assert(input->hasFocus());
        if(stale){input->setText("1");view->setCurrentIndex(view->model()->index(1,1));QApplication::processEvents();if(input&&menu->isVisible())QTest::keyClick(input,Qt::Key_Return);return;}
        const QPointer<QAbstractItemModel> original=view->model();input->setText("<3");QTest::keyClick(input,Qt::Key_Tab);QApplication::processEvents();assert(menu->isVisible()&&input&&input->hasFocus()&&view->model()!=original&&displayed()==QSet<int>({1,2})&&view->currentIndex().column()==0);
        input->setText(">1");QTest::keyClick(input,Qt::Key_Return);
    });const auto pos=view->visualRect(view->currentIndex()).center();QContextMenuEvent e(QContextMenuEvent::Mouse,pos,view->viewport()->mapToGlobal(pos));QApplication::sendEvent(view->viewport(),&e);QApplication::processEvents();};
    select(1,0);queryPopup(false);assert(displayed()==QSet<int>({2})&&view->currentIndex().column()==0&&digest()==before);
    commands->member("ShowAllRecords",{});assert(view->model()->rowCount()==3);
    select(1,0);queryPopup(true);assert(view->model()->rowCount()==3&&page->property("la_datasheet_filter").toString().isEmpty()&&digest()==before);
    commands->member("ApplyFilter",{VbaValue::missing(),VbaValue::string("[precise] = CDec('9007199254740993.0001')")});
    assert(view->model()->rowCount()==1&&view->model()->index(0,0).data().toInt()==1);
    commands->member("ShowAllRecords",{});assert(view->model()->rowCount()==3);
    select(1,2);refresh();assert(filter->isEnabled());filter->trigger();assert(view->model()->rowCount()==1&&view->model()->index(0,0).data().toInt()==1);
    commands->member("RunCommand",{VbaValue::integer(144)});select(1,1);refresh();assert(exclude->isEnabled());exclude->trigger();assert(view->model()->rowCount()==1&&view->model()->index(0,0).data().toInt()==2);
    commands->member("RunCommand",{VbaValue::integer(144)});commands->member("Close",{VbaValue::integer(1),VbaValue::string("Typed value kinds readonly")});
    // Actual editable saved query, not a physical table opened under a
    // different name. Its base WHERE, writable model and typed Currency
    // overlay must remain intact when the transient filter is removed.
    const auto queryJson=[](const QString& source){return QString::fromUtf8(QJsonDocument(QJsonObject{{"sql",source}}).toJson(QJsonDocument::Compact));};
    const auto queryName=QString("Typed value kinds editable"),baseSql=QString("SELECT * FROM typed_selection_values WHERE id<>3");
    sql.prepare("INSERT INTO _la_objects VALUES('query',?,?)");sql.addBindValue(queryName);sql.addBindValue(queryJson(baseSql));assert(sql.exec());sql.finish();
    commands->member("OpenQuery",{VbaValue::string(queryName.toStdString()),VbaValue::integer(0),VbaValue::integer(1)});
    page=tabs->currentWidget();view=page->findChild<QTableView*>("native-editable-query-view");assert(view);model=qobject_cast<AccessTableModel*>(view->model());
    assert(model&&!model->isReadOnly()&&displayed()==QSet<int>({1,2}));const auto base=page->property("la_datasheet_base_filter");assert(!base.toString().isEmpty());
    select(1,5);refresh();assert(byForm->isEnabled());criteriaView(true,true);byForm->trigger();
    assert(view->model()==model&&displayed()==QSet<int>({1,2})&&!model->isDirty()&&digest()==before);
    select(1,5);refresh();assert(byForm->isEnabled());criteriaView(false,false);byForm->trigger();assert(displayed()==QSet<int>({1,2}));
    select(1,5);criteriaView(false,true);commands->member("RunCommand",{VbaValue::integer(207)});
    assert(view->model()==model&&displayed()==QSet<int>({2})&&page->property("la_datasheet_base_filter")==base&&digest()==before);
    commands->member("ShowAllRecords",{});assert(displayed()==QSet<int>({1,2})&&view->model()==model&&!model->isDirty());
    // Same native writable grid shortcut input, now with an exact query
    // source proof instead of merely a table name. The model stays writable.
    select(1,5);contextPopup(false);assert(displayed()==QSet<int>({2})&&view->model()==model&&view->currentIndex().column()==5&&page->property("la_datasheet_base_filter")==base&&digest()==before);
    commands->member("ShowAllRecords",{});assert(displayed()==QSet<int>({1,2}));
    select(1,5);contextPopup(true);assert(displayed()==QSet<int>({1,2})&&page->property("la_datasheet_filter").toString().isEmpty());
    select(1,5);refresh();assert(filter->isEnabled()&&exclude->isEnabled());filter->trigger();assert(displayed()==QSet<int>({1})&&view->model()==model&&digest()==before);
    commands->member("ShowAllRecords",{});select(1,5);refresh();exclude->trigger();assert(displayed()==QSet<int>({2})&&digest()==before);
    commands->member("ShowAllRecords",{});assert(displayed()==QSet<int>({1,2})&&page->property("la_datasheet_base_filter")==base&&!model->isDirty());
    // Change the saved query while the criteria window is open. Its old
    // field/source proof must not authorize applying the new criterion.
    select(1,5);refresh();assert(byForm->isEnabled());
    QTimer::singleShot(0,&window,[&]{auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="access-filter-by-form");
        auto* money=dialog->findChild<QLineEdit*>("access-filter-by-form-money");assert(money);money->setText(">1.2345");
        sql.prepare("UPDATE _la_objects SET definition=? WHERE kind='query' AND name=?");sql.addBindValue(queryJson("SELECT * FROM typed_selection_values WHERE id=1"));sql.addBindValue(queryName);assert(sql.exec());sql.finish();
        dialog->findChild<QPushButton*>("access-filter-by-form-apply")->click();
    });byForm->trigger();assert(displayed()==QSet<int>({1,2})&&page->property("la_datasheet_filter").toString().isEmpty()&&digest()==before);
    sql.prepare("UPDATE _la_objects SET definition=? WHERE kind='query' AND name=?");sql.addBindValue(queryJson(baseSql));sql.addBindValue(queryName);assert(sql.exec());sql.finish();
    commands->member("Close",{VbaValue::integer(1),VbaValue::string(queryName.toStdString())});
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
RecordSource ="typed_selection_values"
AllowEdits =NotDefault
AllowAdditions =NotDefault
AllowDeletions =NotDefault
Begin Section
Begin TextBox
Name ="stamp"
ControlSource ="stamp"
ColumnOrder =1
ColumnWidth =1800
End
Begin TextBox
Name ="precise"
ControlSource ="precise"
ColumnOrder =2
ColumnWidth =1800
End
End
End
)FORM";
    AccessFormPreview preview("Typed selection form",source,{},db,&window);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);auto formCommands=makePreviewApplicationObject(preview)->member("DoCmd",{}).object;
    auto* grid=preview.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&grid->model()->rowCount()==3);
    formCommands->member("ApplyFilter",{VbaValue::missing(),VbaValue::string("[precise] = CDec('9007199254740993.0001')")});
    assert(grid->model()->rowCount()==1&&root->item("id").asNumber()==1);
    formCommands->member("ShowAllRecords",{});assert(grid->model()->rowCount()==3);
    grid->setCurrentIndex(grid->model()->index(0,1));grid->setFocus();QApplication::processEvents();assert(preview.canRunFormDatasheetEditCommand(208));
    formCommands->member("RunCommand",{VbaValue::integer(208)});assert(grid->model()->rowCount()==1&&root->item("id").asNumber()==1);
    formCommands->member("RunCommand",{VbaValue::integer(144)});
    grid->setCurrentIndex(grid->model()->index(0,0));grid->setFocus();QApplication::processEvents();
    assert(preview.canRunFormDatasheetEditCommand(277));assert(executeVbaProcedure("Sub ExcludeDate()\nDoCmd.RunCommand acCmdFilterExcludingSelection\nEnd Sub","ExcludeDate",host).status==VbaExecutionStatus::Completed);
    assert(grid->model()->rowCount()==1&&root->item("id").asNumber()==2);
    formCommands->member("RunCommand",{VbaValue::integer(144)});assert(grid->model()->rowCount()==3&&!preview.hasUnsavedChanges()&&preview.close()&&digest()==before);
    // Same exact physical values, now ordinary Form View with real active
    // fields. Compare the raw typed recordset, not formatted textbox text.
    auto normalSource=source;normalSource.replace("DefaultView =2","DefaultView =0");
    normalSource.replace("ColumnWidth =1800","ColumnWidth =1800\nWidth =3000\nHeight =400");
    normalSource.replace("Name =\"precise\"","Name =\"precise\"\nTop =500");
    AccessFormPreview normal("Typed selection normal form",normalSource,{},db,&window);normal.show();QApplication::setActiveWindow(&normal);QApplication::processEvents();
    auto normalRoot=makePreviewFormObject(normal);auto normalCommands=makePreviewApplicationObject(normal)->member("DoCmd",{}).object;
    auto* precision=normal.findChild<QLineEdit*>("access-control-precise");auto* stamp=normal.findChild<QLineEdit*>("access-control-stamp");assert(precision&&stamp&&precision->isVisible()&&stamp->isVisible());
    const auto count=[&]{return normalRoot->member("RecordsetClone",{}).object->member("RecordCount",{}).asNumber();};
    assert(count()==3&&normalRoot->item("id").asNumber()==1);precision->setFocus();precision->deselect();QApplication::processEvents();assert(precision->hasFocus());
    normalRoot->assign("OrderBy",VbaValue::string("[id] DESC"));normalRoot->assign("OrderByOn",VbaValue::logical(true));
    precision->setFocus();precision->deselect();QApplication::processEvents();assert(normalRoot->item("id").asNumber()==1);
    normalCommands->member("RunCommand",{VbaValue::integer(208)});assert(count()==1&&normalRoot->item("id").asNumber()==1&&normalRoot->member("OrderByOn",{}).truthy());
    precision->setFocus();normalCommands->member("RunCommand",{VbaValue::integer(144)});assert(count()==3&&!normalRoot->member("FilterOn",{}).truthy()&&!normalRoot->member("OrderByOn",{}).truthy());
    precision->setFocus();normalCommands->member("RunCommand",{VbaValue::integer(93)});assert(count()==1&&normalRoot->member("FilterOn",{}).truthy()&&normalRoot->member("OrderByOn",{}).truthy());
    precision->setFocus();normalCommands->member("RunCommand",{VbaValue::integer(144)});assert(count()==3&&normalRoot->item("id").asNumber()==1);
    stamp->setFocus();stamp->deselect();QApplication::processEvents();assert(stamp->hasFocus());normalCommands->member("RunCommand",{VbaValue::integer(277)});assert(count()==1&&normalRoot->item("id").asNumber()==2);
    stamp->setFocus();normalCommands->member("RunCommand",{VbaValue::integer(144)});assert(count()==3&&normal.close()&&digest()==before);
    phase("typed table/query and form selection filters");
    // Actual direct physical Form View and Datasheet View share the QBE
    // grid, not a table substitution. Verify source criteria and OrderBy
    // are applied as one overlay, with no writes, and restore them together.
    const auto advancedFormDialog=[&](bool initial,bool apply,int queryIO=0){QTimer::singleShot(0,&window,[&,initial,apply,queryIO]{
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="access-advanced-filter");
        const auto field=[&](int col){return dialog->findChild<QComboBox*>("advanced-field-"+QString::number(col));};
        const auto sort=[&](int col){return dialog->findChild<QComboBox*>("advanced-sort-"+QString::number(col));};
        const auto criterion=[&](int col,int row){return dialog->findChild<QLineEdit*>("advanced-criterion-"+QString::number(col)+"-"+QString::number(row));};
        if(initial){assert(field(0)->findText("money")>=0&&field(1)->findText("id")>=0);field(0)->setCurrentIndex(field(0)->findText("money"));criterion(0,0)->setText(">1.2345");
            field(1)->setCurrentIndex(field(1)->findText("id"));sort(1)->setCurrentIndex(sort(1)->findData(int(Qt::DescendingOrder)));criterion(1,1)->setText("1");}
        else {assert(field(0)->currentText()=="money"&&criterion(0,0)->text()==">1.2345"&&field(1)->currentText()=="id"&&sort(1)->currentData().toInt()==int(Qt::DescendingOrder)&&criterion(1,1)->text()=="1");criterion(1,1)->setText("3");}
        if(queryIO) {
            auto* saveQuery=dialog->findChild<QPushButton*>("advanced-save-query");auto* loadQuery=dialog->findChild<QPushButton*>("advanced-load-query");assert(saveQuery&&loadQuery);
            if(queryIO==1) {
                QTimer::singleShot(0,&window,[&]{auto* prompt=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(prompt);prompt->setTextValue("Advanced form saved");prompt->accept();});
                saveQuery->click();assert(accessQuerySource(db,"Advanced form saved").contains("ORDER BY")&&dialog->isVisible()&&digest()==before);
            }
            criterion(0,0)->setText(">999");
            QTimer::singleShot(0,&window,[&]{auto* prompt=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(prompt&&prompt->comboBoxItems().contains("Advanced form saved"));prompt->setTextValue("Advanced form saved");prompt->accept();});
            loadQuery->click();assert(dialog->isVisible()&&criterion(0,0)->text()==">1.2345"&&criterion(1,1)->text()=="1"&&digest()==before);
        }
        if(apply)dialog->findChild<QPushButton*>("access-advanced-filter-apply")->click();else dialog->reject();
    });};
    for(bool datasheet:{false,true}) {
        AccessFormPreview advancedPreview(datasheet?"Advanced datasheet form":"Advanced normal form",datasheet?source:normalSource,{},db,&window);
        advancedPreview.show();QApplication::setActiveWindow(&advancedPreview);QApplication::processEvents();
        auto root=makePreviewFormObject(advancedPreview);auto cmds=makePreviewApplicationObject(advancedPreview)->member("DoCmd",{}).object;
        auto* table=advancedPreview.findChild<QTableView*>("access-form-datasheet");auto* edit=advancedPreview.findChild<QLineEdit*>("access-control-precise");
        const auto focus=[&]{if(datasheet){assert(table&&table->isVisible()&&table->model()->rowCount()>0);table->setCurrentIndex(table->model()->index(0,1));table->setFocus();}
            else{assert(edit&&edit->isVisible());edit->setFocus();edit->deselect();}QApplication::setActiveWindow(&advancedPreview);QApplication::processEvents();};
        const auto count=[&]{return root->member("RecordsetClone",{}).object->member("RecordCount",{}).asNumber();};
        focus();assert(count()==3);advancedFormDialog(true,true,datasheet?2:1);assert(executeVbaProcedure("Sub AdvancedFormFilter()\nDoCmd.RunCommand acCmdAdvancedFilterSort\nEnd Sub","AdvancedFormFilter",host).status==VbaExecutionStatus::Completed);
        assert(count()==2&&root->member("FilterOn",{}).truthy()&&root->member("OrderByOn",{}).truthy()&&root->member("OrderBy",{}).asText().find("DESC")!=std::string::npos);
        cmds->member("RunCommand",{VbaValue::integer(67)});assert(root->item("id").asNumber()==2);
        focus();advancedFormDialog(false,false);cmds->member("RunCommand",{VbaValue::integer(99)});assert(count()==2);
        focus();advancedFormDialog(false,true);cmds->member("RunCommand",{VbaValue::integer(99)});assert(count()==2);
        cmds->member("RunCommand",{VbaValue::integer(67)});assert(root->item("id").asNumber()==3);
        focus();cmds->member("RunCommand",{VbaValue::integer(144)});assert(count()==3&&!root->member("FilterOn",{}).truthy()&&!root->member("OrderByOn",{}).truthy());
        focus();cmds->member("RunCommand",{VbaValue::integer(93)});assert(count()==2&&root->member("FilterOn",{}).truthy()&&root->member("OrderByOn",{}).truthy());
        cmds->member("RunCommand",{VbaValue::integer(67)});assert(root->item("id").asNumber()==3&&!advancedPreview.hasUnsavedChanges()&&advancedPreview.close()&&digest()==before);
    }
    commands->member("OpenQuery",{VbaValue::string("Advanced form saved"),VbaValue::integer(0),VbaValue::integer(2)});
    page=tabs->currentWidget();view=page->findChild<QTableView*>("native-query-view");assert(view&&view->model()->columnCount()==7&&view->model()->rowCount()==2);
    assert(view->model()->index(0,0).data().toInt()==2&&view->model()->index(1,0).data().toInt()==1&&digest()==before);
    commands->member("Close",{VbaValue::integer(1),VbaValue::string("Advanced form saved")});
    phase("advanced filter in ordinary direct normal/datasheet forms and saved query");
    auto shapeSource=normalSource;
    const QByteArray shapeControls=R"FORM(Begin TextBox
Name ="money"
ControlSource ="money"
ColumnOrder =3
ColumnWidth =1800
Top =1000
Width =3000
Height =400
End
Begin TextBox
Name ="id"
ControlSource ="id"
ColumnOrder =4
ColumnWidth =1800
Top =1500
Width =3000
Height =400
End
)FORM";
    shapeSource.insert(shapeSource.indexOf("Begin TextBox"),shapeControls);
    for(bool datasheet:{false,true}) {
        auto actualSource=shapeSource;if(datasheet)actualSource.replace("DefaultView =0","DefaultView =2");
        AccessFormPreview shaped(datasheet?"Shaped saved filter datasheet":"Shaped saved filter normal",actualSource,{},db,&window);shaped.show();QApplication::setActiveWindow(&shaped);QApplication::processEvents();
        auto root=makePreviewFormObject(shaped);auto cmds=makePreviewApplicationObject(shaped)->member("DoCmd",{}).object;
        auto* table=shaped.findChild<QTableView*>("access-form-datasheet");auto* edit=shaped.findChild<QLineEdit*>("access-control-money");
        if(datasheet){assert(table&&table->isVisible());int column=-1;for(int i=0;i<table->model()->columnCount();++i)if(table->model()->headerData(i,Qt::Horizontal).toString().compare("money",Qt::CaseInsensitive)==0)column=i;assert(column>=0);table->setCurrentIndex(table->model()->index(0,column));table->setFocus();}
        else{assert(edit&&edit->isVisible());edit->setFocus();edit->deselect();}QApplication::processEvents();
        const auto count=[&]{return root->member("RecordsetClone",{}).object->member("RecordCount",{}).asNumber();};assert(count()==3);
        QTimer::singleShot(0,&window,[&,datasheet]{auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="access-filter-by-form");
            auto* loadQuery=dialog->findChild<QPushButton*>("filter-by-form-load-query");auto* saveQuery=dialog->findChild<QPushButton*>("filter-by-form-save-query");assert(loadQuery&&saveQuery);
            QTimer::singleShot(0,&window,[&,datasheet]{auto* prompt=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(prompt);const QString name=datasheet?"Form shaped saved":"Advanced form saved";assert(prompt->comboBoxItems().contains(name));prompt->setTextValue(name);prompt->accept();});
            loadQuery->click();auto* tabs=dialog->findChild<QTabWidget*>("access-filter-by-form-tabs");
            assert(tabs&&tabs->widget(0)->findChild<QLineEdit*>("access-filter-by-form-money")->text()==">1.2345"&&tabs->widget(1)->findChild<QLineEdit*>("access-filter-by-form-id")->text()=="1"&&count()==3);
            if(!datasheet) {
                QTimer::singleShot(0,&window,[&]{auto* prompt=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(prompt);prompt->setTextValue("Form shaped saved");prompt->accept();});
                saveQuery->click();assert(accessQuerySource(db,"Form shaped saved").contains("ORDER BY")&&count()==3&&digest()==before);
            }
            dialog->findChild<QPushButton*>("access-filter-by-form-apply")->click();
        });cmds->member("RunCommand",{VbaValue::integer(207)});
        assert(count()==2&&root->member("FilterOn",{}).truthy()&&root->member("OrderByOn",{}).truthy());
        cmds->member("RunCommand",{VbaValue::integer(67)});assert(root->item("id").asNumber()==2&&!shaped.hasUnsavedChanges()&&shaped.close()&&digest()==before);
    }
    commands->member("OpenQuery",{VbaValue::string("Form shaped saved"),VbaValue::integer(0),VbaValue::integer(2)});
    page=tabs->currentWidget();view=page->findChild<QTableView*>("native-query-view");assert(view&&view->model()->columnCount()==7&&view->model()->rowCount()==2);
    assert(view->model()->index(0,0).data().toInt()==2&&view->model()->index(1,0).data().toInt()==1&&digest()==before);
    commands->member("Close",{VbaValue::integer(1),VbaValue::string("Form shaped saved")});
    phase("form-shaped criteria query save and cross-load");
    // Event-bound form windows: Access 2003 explicitly uses FilterType=1,
    // ApplyType=2 on close, and exposes the draft predicate before applying.
    const QByteArray eventCode=R"VBA(Sub Form_Filter(Cancel As Integer, FilterType As Integer)
Me.Tag="F" & CStr(FilterType)
If Me.Caption="deny-open" Then Cancel=True
If Me.Caption="clear" Then Me.Filter=""
End Sub
Sub Form_ApplyFilter(Cancel As Integer, ApplyType As Integer)
Me.Tag=Me.Tag & "A" & CStr(ApplyType) & "|" & Me.Filter
If Me.Caption="deny-apply" Then Cancel=True
If Me.Caption="amend" And ApplyType=acApplyFilter Then Me.Filter="[id]=2"
End Sub
)VBA";
    for(bool datasheet:{false,true}) {
        auto eventSource=datasheet?source:normalSource;eventSource.replace("RecordSource =","OnFilter =\"[Event Procedure]\"\nOnApplyFilter =\"[Event Procedure]\"\nRecordSource =");
        AccessFormPreview form(datasheet?"Advanced event datasheet":"Advanced event normal",eventSource,eventCode,db,&window);form.show();QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form);auto cmds=makePreviewApplicationObject(form)->member("DoCmd",{}).object;
        auto* table=form.findChild<QTableView*>("access-form-datasheet");auto* edit=form.findChild<QLineEdit*>("access-control-precise");
        const auto focus=[&]{if(datasheet){assert(table&&table->isVisible());table->setCurrentIndex(table->model()->index(0,1));table->setFocus();}
            else{assert(edit&&edit->isVisible());edit->setFocus();edit->deselect();}QApplication::setActiveWindow(&form);QApplication::processEvents();};
        const auto count=[&]{return root->member("RecordsetClone",{}).object->member("RecordCount",{}).asNumber();};
        const auto command=[&](int expected=0){int error=0;try{cmds->member("RunCommand",{VbaValue::integer(99)});}catch(const VbaRuntimeError& result){error=result.number;}assert(error==expected);};
        const auto tag=[&]{return root->member("Tag",{}).asText();};
        root->assign("Caption",VbaValue::string("deny-open"));focus();command(2501);assert(tag()=="F1"&&count()==3);
        root->assign("Caption",VbaValue::string("allow"));focus();advancedFormDialog(true,false);command();assert(tag().starts_with("F1A2|")&&tag().find("money")!=std::string::npos&&count()==3&&!root->member("FilterOn",{}).truthy()&&!root->member("OrderByOn",{}).truthy());
        root->assign("Caption",VbaValue::string("deny-apply"));focus();advancedFormDialog(true,true);command(2501);assert(tag().starts_with("F1A1|")&&count()==3&&!root->member("FilterOn",{}).truthy()&&!root->member("OrderByOn",{}).truthy());
        root->assign("Filter",VbaValue::string("[id]=3"));root->assign("Caption",VbaValue::string("clear"));focus();advancedFormDialog(true,true);command();assert(tag().starts_with("F1A1|")&&count()==2&&root->member("FilterOn",{}).truthy()&&root->member("OrderByOn",{}).truthy());
        cmds->member("RunCommand",{VbaValue::integer(67)});assert(root->item("id").asNumber()==2);
        root->assign("Caption",VbaValue::string("allow"));focus();advancedFormDialog(false,false);command();assert(tag().starts_with("F1A2|")&&count()==2);
        root->assign("Caption",VbaValue::string("amend"));focus();advancedFormDialog(false,true);command();assert(tag().starts_with("F1A1|")&&count()==1&&root->item("id").asNumber()==2&&root->member("OrderByOn",{}).truthy());
        focus();cmds->member("RunCommand",{VbaValue::integer(144)});assert(tag().find("A0|")!=std::string::npos&&count()==3&&!root->member("FilterOn",{}).truthy()&&!root->member("OrderByOn",{}).truthy());
        assert(!form.hasUnsavedChanges()&&form.close()&&digest()==before);
    }
    assert(sql.exec("DELETE FROM _la_objects WHERE kind='query' AND name='Typed value kinds readonly'"));sql.finish();
    dao->member("TableDefs",{}).object->member("Delete",{VbaValue::string("typed_selection_values")});
}

void testNativeProjectFilters(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;QSqlQuery sql(db);assert(sql.exec("CREATE TABLE filter_rows(id INTEGER PRIMARY KEY,n INTEGER,label TEXT,stamp DATETIME)"));assert(sql.exec("INSERT INTO filter_rows VALUES(1,10,'Alpha','2003-01-01 00:00:00'),(2,20,'Beta','2004-02-29 00:00:00'),(3,30,NULL,NULL)"));
    const auto saveQuery=[&](const QString& name,const QString& source) {sql.prepare("INSERT INTO _la_objects VALUES('query',?,?)");sql.addBindValue(name);sql.addBindValue(QJsonDocument(QJsonObject{{"sql",source}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();};saveQuery("FilterEditable","SELECT * FROM filter_rows WHERE n>=20");saveQuery("FilterReadonly","SELECT id,n,label FROM filter_rows ORDER BY id");saveQuery("FilterParameterized","PARAMETERS wanted LONG; SELECT id,n FROM filter_rows WHERE n>=[wanted] ORDER BY id");saveQuery("FilterNamedDate","SELECT [filter_rows].* FROM [filter_rows] WHERE [filter_rows].[stamp]>=#1/1/2004#;");saveQuery("FilterNamedSorted","SELECT * FROM filter_rows WHERE n>=20 ORDER BY id");saveQuery("FilterNamedAction","DELETE FROM filter_rows WHERE id=2");saveQuery("FilterNamedWide","SELECT * FROM filter_rows WHERE id<=2");saveQuery("FilterFullReadonly","SELECT * FROM filter_rows WHERE n>=20 ORDER BY id DESC");saveQuery("FilterNamedOther","SELECT * FROM filter_other WHERE n>=20");assert(sql.exec("CREATE TABLE filter_other(id INTEGER PRIMARY KEY,n INTEGER)"));assert(sql.exec("INSERT INTO filter_other VALUES (1,20)"));
    linaccess::storeNativeMacro(db,"FilterMacro",{{"version",1},{"actions",QJsonArray{QJsonObject{{"action","ApplyFilter"},{"arguments",QJsonArray{QJsonValue::Null,"n>=20"}}}}}});linaccess::storeNativeMacro(db,"FilterClearMacro",{{"version",1},{"actions",QJsonArray{QJsonObject{{"action","ShowAllRecords"},{"arguments",QJsonArray{}}}}}});
    linaccess::storeNativeMacro(db,"FilterNamedMacro",{{"version",1},{"actions",QJsonArray{QJsonObject{{"action","ApplyFilter"},{"arguments",QJsonArray{"FilterEditable","id=3"}}}}}});
    linaccess::NativeStandardModuleHost host(&window,db,[] {});auto commands=host.applicationObject()->member("DoCmd",{}).object;commands->member("OpenTable",{VbaValue::string("filter_rows")});auto* tabs=window.findChild<QTabWidget*>();assert(tabs);auto* page=tabs->currentWidget();auto* view=page->findChild<QTableView*>();auto* model=qobject_cast<linaccess::AccessTableModel*>(view->model());assert(model && model->rowCount()==3);model->sort(model->fieldIndex("id"),Qt::AscendingOrder);
    const auto apply=[&](const QString& filter) {commands->member("ApplyFilter",{VbaValue::missing(),VbaValue::string(filter.toStdString())});};const auto failure=[&](const QString& filter,int expected) {int error=0;try {apply(filter);}catch(const linaccess::VbaRuntimeError& result) {error=result.number;}if(error!=expected) qFatal("ApplyFilter expected=%d actual=%d",expected,error);};
    apply("label Like 'A*'");assert(model->rowCount()==1 && model->record(0).value("id").toInt()==1);commands->member("ShowAllRecords",{});assert(model->rowCount()==3);commands->member("RunMacro",{VbaValue::string("FilterMacro")});assert(model->rowCount()==2 && model->record(0).value("id").toInt()==2);failure("n=",3075);assert(model->rowCount()==2 && page->property("la_datasheet_filter").toString()=="n>=20");failure("n=20; DELETE FROM filter_rows",3251);failure("n IN (SELECT n FROM filter_rows)",3251);failure(QString(32769,'1'),5);assert(model->rowCount()==2);
    assert(model->setData(model->index(0,model->fieldIndex("n")),21));failure("id=3",2501);assert(model->isDirty() && model->record(0).value("n").toInt()==21);model->revertAll();commands->member("RunMacro",{VbaValue::string("FilterClearMacro")});assert(model->rowCount()==3);
    const auto replaceQuery=[&](const QString& name,const QString& source) {
        sql.prepare("UPDATE _la_objects SET definition=? WHERE kind='query' AND name=?");
        sql.addBindValue(QJsonDocument(QJsonObject{{"sql",source}}).toJson(QJsonDocument::Compact));sql.addBindValue(name);
        assert(sql.exec()&&sql.numRowsAffected()==1);sql.finish();
    };
    const auto applyNamed=[&](const QString& name,const QString& criteria=QString{}) {
        commands->member("ApplyFilter",{VbaValue::string(name.toStdString()),criteria.isEmpty()?VbaValue::missing():VbaValue::string(criteria.toStdString())});
    };
    const auto namedFailure=[&](const QString& name,int expected) {
        int error=0;try {applyNamed(name);}catch(const linaccess::VbaRuntimeError& result) {error=result.number;}
        if(error!=expected) qFatal("Named ApplyFilter %s expected=%d actual=%d",qPrintable(name),expected,error);
    };
    applyNamed("FilterNamedDate");assert(model->rowCount()==1 && model->record(0).value("id").toInt()==2);
    applyNamed("FilterEditable");assert(model->rowCount()==2 && model->record(0).value("id").toInt()==2);
    applyNamed("FilterEditable","id=3");assert(model->rowCount()==1 && model->record(0).value("id").toInt()==3);
    const auto namedPrior=page->property("la_datasheet_filter").toString();
    for(const auto& name:{"FilterReadonly","FilterParameterized","FilterNamedSorted","FilterNamedAction","FilterNamedOther"}) {
        namedFailure(name,3251);assert(model->rowCount()==1 && model->record(0).value("id").toInt()==3 && page->property("la_datasheet_filter").toString()==namedPrior);
    }
    namedFailure("FilterDoesNotExist",3265);assert(model->rowCount()==1 && page->property("la_datasheet_filter").toString()==namedPrior);
    assert(model->setData(model->index(0,model->fieldIndex("n")),31));namedFailure("FilterEditable",2501);
    assert(model->isDirty() && model->record(0).value("n").toInt()==31 && page->property("la_datasheet_filter").toString()==namedPrior);
    model->revertAll();commands->member("ShowAllRecords",{});assert(model->rowCount()==3);
    commands->member("RunMacro",{VbaValue::string("FilterNamedMacro")});assert(model->rowCount()==1 && model->record(0).value("id").toInt()==3);
    commands->member("ShowAllRecords",{});assert(model->rowCount()==3);
    assert(sql.exec("SELECT n FROM filter_rows WHERE id=3") && sql.next() && sql.value(0).toInt()==30);sql.finish();
    const auto filterDialog=[&](const QString& value,bool clear,bool cancel) {QTimer::singleShot(0,&window,[&,value,clear,cancel] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-datasheet-filter-dialog");auto* input=dialog->findChild<QLineEdit*>("native-datasheet-filter-expression");assert(input);input->setText(value);if(cancel) dialog->reject();else dialog->findChild<QPushButton*>(clear ? "native-datasheet-filter-clear" : "native-datasheet-filter-apply")->click();});page->findChild<QPushButton*>("native-datasheet-filter-open")->click();};filterDialog("id=3",false,false);assert(model->rowCount()==1 && model->record(0).value("id").toInt()==3);filterDialog("id=1",false,true);assert(model->rowCount()==1 && model->record(0).value("id").toInt()==3);filterDialog({},true,false);assert(model->rowCount()==3);apply("stamp>=#1/1/2004#");assert(model->rowCount()==1 && model->record(0).value("id").toInt()==2);commands->member("Close",{VbaValue::integer(0),VbaValue::string("filter_rows")});
    commands->member("OpenQuery",{VbaValue::string("FilterEditable"),VbaValue::integer(0),VbaValue::integer(1)});
    page=tabs->currentWidget();view=page->findChild<QTableView*>();model=qobject_cast<linaccess::AccessTableModel*>(view->model());assert(model && model->rowCount()==2);
    model->sort(model->fieldIndex("id"),Qt::AscendingOrder);
    // FilterName must intersect the original WHERE, never bring id=1 into
    // this editable query. Keep existing rows, sort and draft cache.
    applyNamed("FilterNamedWide");assert(model->rowCount()==1&&model->record(0).value("id").toInt()==2);
    const auto editableNamed=page->property("la_datasheet_filter").toString();
    assert(model->setData(model->index(0,model->fieldIndex("n")),21));
    namedFailure("FilterEditable",2501);assert(model->isDirty()&&model->record(0).value("n").toInt()==21&&page->property("la_datasheet_filter").toString()==editableNamed);
    model->revertAll();
    replaceQuery("FilterEditable","SELECT * FROM filter_rows WHERE n>=10");
    namedFailure("FilterNamedWide",3420);assert(model->rowCount()==1&&model->record(0).value("id").toInt()==2&&page->property("la_datasheet_filter").toString()==editableNamed);
    replaceQuery("FilterEditable","SELECT * FROM filter_rows WHERE n>=20");
    commands->member("RunMacro",{VbaValue::string("FilterNamedMacro")});assert(model->rowCount()==1&&model->record(0).value("id").toInt()==3);
    commands->member("ShowAllRecords",{});assert(model->rowCount()==2&&model->record(0).value("id").toInt()==2);
    apply("id=3");assert(model->rowCount()==1 && model->record(0).value("id").toInt()==3);
    commands->member("ShowAllRecords",{});assert(model->rowCount()==2 && model->record(0).value("id").toInt()==2);
    commands->member("Close",{VbaValue::integer(1),VbaValue::string("FilterEditable")});

    // Read-only complete query: preserve original filtering and descending
    // order even when applying a broader named selection. A catalog
    // mutation must leave the materialized model and old filter intact.
    commands->member("OpenQuery",{VbaValue::string("FilterFullReadonly"),VbaValue::integer(0),VbaValue::integer(2)});
    page=tabs->currentWidget();view=page->findChild<QTableView*>("native-query-view");
    assert(view&&view->model()->rowCount()==2&&view->model()->index(0,0).data().toInt()==3);
    applyNamed("FilterNamedWide");assert(view->model()->rowCount()==1&&view->model()->index(0,0).data().toInt()==2);
    const auto readonlyNamed=page->property("la_datasheet_filter").toString();const auto* namedResult=view->model();
    replaceQuery("FilterFullReadonly","SELECT * FROM filter_rows WHERE n>=10 ORDER BY id DESC");
    namedFailure("FilterNamedWide",3420);
    assert(view->model()==namedResult&&view->model()->rowCount()==1&&page->property("la_datasheet_filter").toString()==readonlyNamed);
    replaceQuery("FilterFullReadonly","SELECT * FROM filter_rows WHERE n>=20 ORDER BY id DESC");
    applyNamed("FilterNamedWide","id=1");assert(view->model()->rowCount()==0);
    commands->member("ShowAllRecords",{});assert(view->model()->rowCount()==2&&view->model()->index(0,0).data().toInt()==3&&view->model()->index(1,0).data().toInt()==2);
    applyNamed("FilterNamedDate");assert(view->model()->rowCount()==1&&view->model()->index(0,0).data().toInt()==2);
    commands->member("Requery",{});assert(view->model()->rowCount()==1&&view->model()->index(0,0).data().toInt()==2);
    commands->member("Close",{VbaValue::integer(1),VbaValue::string("FilterFullReadonly")});

    commands->member("OpenQuery",{VbaValue::string("FilterReadonly"),VbaValue::integer(0),VbaValue::integer(2)});page=tabs->currentWidget();view=page->findChild<QTableView*>("native-query-view");assert(view && view->model()->rowCount()==3);namedFailure("FilterEditable",3251);assert(view->model()->rowCount()==3);apply("n>=20");assert(view->model()->rowCount()==2 && view->model()->index(0,0).data().toInt()==2);const auto* previous=view->model();failure("n=",3075);assert(view->model()==previous && view->model()->rowCount()==2);commands->member("Requery",{});assert(view->model()->rowCount()==2 && page->property("la_datasheet_filter").toString()=="n>=20");commands->member("ShowAllRecords",{});assert(view->model()->rowCount()==3);commands->member("Close",{VbaValue::integer(1),VbaValue::string("FilterReadonly")});
    commands->member("OpenQuery",{VbaValue::string("FilterReadonly"),VbaValue::integer(0),VbaValue::integer(1)});
    page=tabs->currentWidget();view=page->findChild<QTableView*>();model=qobject_cast<linaccess::AccessTableModel*>(view->model());assert(model&&model->rowCount()==3);
    namedFailure("FilterEditable",3251);assert(model->rowCount()==3);
    commands->member("Close",{VbaValue::integer(1),VbaValue::string("FilterReadonly")});
    QTimer::singleShot(0,&window,[&] {auto* dialog=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(dialog);dialog->setTextValue("20");dialog->accept();});commands->member("OpenQuery",{VbaValue::string("FilterParameterized"),VbaValue::integer(0),VbaValue::integer(2)});page=tabs->currentWidget();view=page->findChild<QTableView*>("native-query-view");assert(view && view->model()->rowCount()==2);namedFailure("FilterEditable",3251);assert(view->model()->rowCount()==2);apply("id=3");assert(view->model()->rowCount()==1 && view->model()->index(0,0).data().toInt()==3);commands->member("ShowAllRecords",{});assert(view->model()->rowCount()==2);commands->member("Close",{VbaValue::integer(1),VbaValue::string("FilterParameterized")});
    const QByteArray formSource=R"FORM(Begin Form
RecordSource ="filter_rows"
Width =2400
Begin Section
Height =500
Begin TextBox
Name ="Value"
ControlSource ="n"
Width =1800
Height =300
End
End
End)FORM";
    AccessFormPreview form("FilterForm",formSource,{},db,&window);form.show();QApplication::processEvents();auto root=makePreviewFormObject(form);auto bound=makePreviewApplicationObject(form)->member("DoCmd",{}).object;auto* records=form.findChild<QComboBox*>("access-record-selector");assert(records && records->count()==4);root->objectItem("Value").object->assign("Value",VbaValue::integer(12));bound->member("RunMacro",{VbaValue::string("FilterMacro")});assert(root->member("FilterOn",{}).boolean && records->count()==3 && root->objectItem("Value").object->scalarValue().number==20);assert(sql.exec("SELECT n FROM filter_rows WHERE id=1") && sql.next() && sql.value(0).toInt()==12);sql.finish();bound->member("ShowAllRecords",{});assert(!root->member("FilterOn",{}).boolean && records->count()==4);bound->member("RunMacro",{VbaValue::string("FilterNamedMacro")});assert(records->count()==2 && root->objectItem("Value").object->scalarValue().number==30);bound->member("ShowAllRecords",{});assert(records->count()==4);commands->member("ApplyFilter",{VbaValue::missing(),VbaValue::string("id=3")});assert(records->count()==2 && root->objectItem("Value").object->scalarValue().number==30);assert(form.close());
    auto reportSource=formSource;reportSource.replace("Begin Form","Begin Report");reportSource.replace("RecordSource =\"filter_rows\"","RecordSource =\"filter_rows\"\nOnOpen =\"[Event Procedure]\"");AccessFormPreview report("FilterReport",reportSource,"Private Sub Report_Open(Cancel As Integer)\nDoCmd.ApplyFilter WhereCondition:=\"id=2\"\nEnd Sub",db,&window);assert(report.eventResult("OnOpen") && report.eventResult("OnOpen")->status==linaccess::VbaExecutionStatus::Completed);auto reportRoot=makePreviewFormObject(report);assert(reportRoot->member("FilterOn",{}).boolean && reportRoot->objectItem("Value").object->scalarValue().number==20);report.show();QApplication::processEvents();auto reportCommands=makePreviewApplicationObject(report)->member("DoCmd",{}).object;int reportError=0;try {reportCommands->member("ApplyFilter",{VbaValue::missing(),VbaValue::string("id=1")});}catch(const linaccess::VbaRuntimeError& result) {reportError=result.number;}assert(reportError==2046 && reportRoot->objectItem("Value").object->scalarValue().number==20);assert(report.close());
    window.focusDatabaseWindow();int error=0;try {commands->member("ShowAllRecords",{});}catch(const linaccess::VbaRuntimeError& result) {error=result.number;}assert(error==2046);
    // Remove only the new scratch objects before subsequent independent GUI tests.
    assert(sql.exec("SELECT COUNT(*) FROM filter_other WHERE id=1 AND n=20") && sql.next() && sql.value(0).toInt()==1);sql.finish();
    assert(sql.exec("DELETE FROM _la_objects WHERE kind='query' AND name IN ('FilterNamedDate','FilterNamedSorted','FilterNamedAction','FilterNamedOther','FilterNamedWide','FilterFullReadonly')"));
    assert(sql.exec("DELETE FROM _la_objects WHERE kind='macro' AND name='FilterNamedMacro'"));
    assert(sql.exec("DROP TABLE filter_other"));
}

void testNativeWindowStateCommands(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;QSqlQuery sql(db);assert(sql.exec("CREATE TABLE native_window_rows(id INTEGER PRIMARY KEY,n INTEGER)"));assert(sql.exec("INSERT INTO native_window_rows VALUES(1,10)"));
    const auto macro=[&](const QString& name,const QStringList& commands) {QJsonArray actions;for(const auto& command:commands) actions.append(QJsonObject{{"action",command},{"arguments",QJsonArray{}}});linaccess::storeNativeMacro(db,name,{{"version",1},{"actions",actions}});};macro("NativeWindowSequence",{"Maximize","Minimize","Restore"});macro("NativeWindowMaxRestore",{"Maximize","Restore"});
    class StateProbe final:public QObject {public:QVector<Qt::WindowStates> states;bool saw(Qt::WindowState flag) const {for(const auto flags:states) if(flag==Qt::WindowNoState ? flags==Qt::WindowNoState : flags.testFlag(flag)) return true;return false;}bool eventFilter(QObject* watched,QEvent* event) override {if(event->type()==QEvent::WindowStateChange) if(auto* widget=qobject_cast<QWidget*>(watched)) states.append(widget->windowState() & (Qt::WindowMaximized|Qt::WindowMinimized));return false;}};
    linaccess::NativeStandardModuleHost host(&window,db,[] {});auto commands=host.applicationObject()->member("DoCmd",{}).object;commands->member("OpenTable",{VbaValue::string("native_window_rows")});window.showNormal();QApplication::processEvents();auto* page=window.findChild<QTabWidget*>()->currentWidget();auto* view=page->findChild<QTableView*>();auto* model=qobject_cast<linaccess::AccessTableModel*>(view->model());assert(model && model->setData(model->index(0,model->fieldIndex("n")),77));
    const auto execution=linaccess::executeVbaProcedure("Public Sub NativeMaximize()\nDoCmd.Maximize\nEnd Sub","NativeMaximize",host);assert(execution.status==linaccess::VbaExecutionStatus::Completed && window.isMaximized());commands->member("Minimize",{});assert(window.isMinimized());commands->member("Restore",{});assert(!window.isMaximized() && !window.isMinimized());StateProbe rootStates;window.installEventFilter(&rootStates);commands->member("RunMacro",{VbaValue::string("NativeWindowSequence")});window.removeEventFilter(&rootStates);assert(rootStates.saw(Qt::WindowMaximized) && rootStates.saw(Qt::WindowMinimized) && rootStates.saw(Qt::WindowNoState));assert(model->isDirty() && model->record(0).value("n").toInt()==77);assert(sql.exec("SELECT n FROM native_window_rows") && sql.next() && sql.value(0).toInt()==10);sql.finish();int error=0;try {commands->member("Maximize",{VbaValue::integer(1)});}catch(const linaccess::VbaRuntimeError& result) {error=result.number;}assert(error==450);model->revertAll();commands->member("Close",{VbaValue::integer(0),VbaValue::string("native_window_rows")});
    const QByteArray source=R"FORM(Begin Form
RecordSource ="native_window_rows"
Width =2400
Begin Section
Height =500
Begin TextBox
Name ="Value"
ControlSource ="n"
Width =1800
Height =300
End
End
End)FORM";
    AccessFormPreview form("NativeWindowForm",source,{},db,&window);form.show();QApplication::processEvents();auto root=makePreviewFormObject(form);root->objectItem("Value").object->assign("Value",VbaValue::integer(55));commands->member("Maximize",{});assert(form.isMaximized() && !window.isMaximized());commands->member("Minimize",{});assert(form.isMinimized());commands->member("SelectObject",{VbaValue::integer(2),VbaValue::string("NativeWindowForm"),VbaValue::logical(false)});commands->member("Restore",{});assert(!form.isMinimized() && !form.isMaximized());StateProbe formStates;form.installEventFilter(&formStates);makePreviewApplicationObject(form)->member("DoCmd",{}).object->member("RunMacro",{VbaValue::string("NativeWindowMaxRestore")});form.removeEventFilter(&formStates);assert(formStates.saw(Qt::WindowMaximized) && formStates.saw(Qt::WindowNoState));assert(root->member("Dirty",{}).boolean && root->objectItem("Value").object->scalarValue().number==55);assert(sql.exec("SELECT n FROM native_window_rows") && sql.next() && sql.value(0).toInt()==10);sql.finish();root->member("Undo",{});assert(form.close());
    QTimer::singleShot(0,&window,[&] {
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());
        assert(editor && editor->objectName()=="native-module-editor");
        auto* text=editor->findChild<QPlainTextEdit*>("native-module-source");
        text->setPlainText("Public Sub NativeWindowDraft()\nEnd Sub");
        const auto draft=text->toPlainText();
        int failure=0;
        try {commands->member("Maximize",{});} catch(const linaccess::VbaRuntimeError& result) {failure=result.number;}
        assert(failure==3251 && editor->isWindowModified() && text->toPlainText()==draft);
        discardDesignerDraft(editor);
    });action(window,"+ Modul")->trigger();window.showNormal();
}

void testNativeMoveSize(MainWindow& window,QSqlDatabase database) {
    using linaccess::VbaValue;
    const auto definition=[](const QJsonArray& arguments) {
        return QJsonObject{{"version",1},{"actions",QJsonArray{
            QJsonObject{{"action","MoveSize"},{"arguments",arguments}}}}};
    };
    const auto errorFrom=[](const auto& operation) {
        try {operation();} catch(const linaccess::VbaRuntimeError& error) {return error.number;}
        return 0;
    };
    const QJsonValue omitted(QJsonValue::Null);
    assert(errorFrom([&] {linaccess::parseNativeMacro(definition({}));})==450);
    assert(errorFrom([&] {linaccess::parseNativeMacro(definition({omitted,omitted,omitted,omitted}));})==450);
    assert(errorFrom([&] {linaccess::parseNativeMacro(definition({15,15,15,15,15}));})==450);
    assert(errorFrom([&] {linaccess::parseNativeMacro(definition({15.5}));})==13);
    assert(errorFrom([&] {linaccess::parseNativeMacro(definition({"15"}));})==13);
    assert(errorFrom([&] {linaccess::parseNativeMacro(definition({32768}));})==6);
    assert(errorFrom([&] {linaccess::parseNativeMacro(definition({omitted,omitted,0}));})==5);

    const auto full=definition({210,390,7500,5250});
    const auto height=definition({omitted,omitted,omitted,6000});
    const auto heightActions=height.value("actions").toArray();
    assert(linaccess::nativeMacroDraftActions(linaccess::nativeMacroDraftRows(heightActions))==heightActions);
    linaccess::storeNativeMacro(database,"ResizeProjectForm",full);
    linaccess::storeNativeMacro(database,"ResizeFormHeight",height);
    linaccess::storeNativeMacro(database,"ResizeFormTooSmall",definition({omitted,omitted,30}));
    const auto persisted=linaccess::loadNativeMacro(database,"ResizeFormHeight");
    assert(persisted.size()==1 && persisted.front().arguments.size()==4);
    assert(persisted.front().arguments[0].kind==VbaValue::Kind::Missing && persisted.front().arguments[3].number==6000);

    linaccess::NativeStandardModuleHost host(&window,database,[] {});
    auto commands=host.applicationObject()->member("DoCmd",{}).object;
    const auto run=[&](const auto& commandHost,const std::string& name) {
        commandHost->member("RunMacro",{VbaValue::string(name)});
    };
    window.focusDatabaseWindow();
    const auto projectGeometry=window.geometry();
    assert(errorFrom([&] {run(commands,"ResizeProjectForm");})==2046);
    assert(errorFrom([&] {commands->member("MoveSize",{VbaValue::integer(210)});})==2046);
    assert(window.geometry()==projectGeometry);

    QSqlQuery sql(database);
    assert(sql.exec("CREATE TABLE native_move_size_rows(id INTEGER PRIMARY KEY,n INTEGER)"));
    assert(sql.exec("INSERT INTO native_move_size_rows VALUES(1,10)"));
    const QByteArray source=R"FORM(Begin Form
RecordSource ="native_move_size_rows"
Width =2400
Begin Section
Height =500
Begin TextBox
Name ="Value"
ControlSource ="n"
Width =1800
Height =300
End
End
End)FORM";
    const QByteArray code=R"VBA(Sub ResizeFromForm()
DoCmd.MoveSize Height:=6300, Right:=300
End Sub
Function ReadWindowWidth() As Integer
ReadWindowWidth = Me.WindowWidth
End Function
Function ReadWindowLeft() As Integer
ReadWindowLeft = WindowLeft
End Function
Sub MoveByObject()
Me.Move Height:=6450, Width:=7950, Left:=390, Top:=540
End Sub
Sub RefuseGeometryAssignment()
Me.WindowWidth = 15
End Sub
)VBA";
    AccessFormPreview form("NativeMoveSizeForm",source,code,database,&window);
    form.show();
    QApplication::processEvents();
    QApplication::setActiveWindow(&form);
    auto formObject=makePreviewFormObject(form);
    formObject->objectItem("Value").object->assign("Value",VbaValue::integer(71));
    const auto origin=window.mapToGlobal(QPoint{});
    run(commands,"ResizeProjectForm");
    assert(form.geometry()==QRect(origin+QPoint(14,26),QSize(500,350)));
    for(const auto* name:{"access-record-selector","access-filter","access-filter-on","access-save-record"}) {
        const auto* control=form.findChild<QWidget*>(name);
        assert(control && control->isVisible() && form.rect().contains(QRect(control->mapTo(&form,QPoint{}),control->size())));
    }

    auto formCommands=makePreviewApplicationObject(form)->member("DoCmd",{}).object;
    run(formCommands,"ResizeFormHeight");
    const QRect expected(origin+QPoint(14,26),QSize(500,400));
    assert(form.geometry()==expected && window.geometry()==projectGeometry);
    const auto standardResize=linaccess::executeVbaProcedure("Sub ResizeFromStandard()\nDoCmd.MoveSize , 450, 7800\nEnd Sub","ResizeFromStandard",host);
    assert(standardResize.status==linaccess::VbaExecutionStatus::Completed);
    assert(form.geometry()==QRect(origin+QPoint(14,30),QSize(520,400)));
    std::vector<VbaValue> resizeArgs;
    assert(form.executeProcedure("ResizeFromForm",resizeArgs).status==linaccess::VbaExecutionStatus::Completed);
    assert(form.geometry()==QRect(origin+QPoint(20,30),QSize(520,420)));
    run(commands,"ResizeProjectForm");run(formCommands,"ResizeFormHeight");assert(form.geometry()==expected);
    const auto windowFrame=form.frameGeometry();
    const auto projectFrame=window.frameGeometry();
    for(const auto& [property,twips]:std::vector<std::pair<std::string,int>>{
        {"WindowLeft",(windowFrame.x()-projectFrame.x())*15},
        {"WindowTop",(windowFrame.y()-projectFrame.y())*15},
        {"WindowWidth",windowFrame.width()*15},{"WindowHeight",windowFrame.height()*15}}) {
        const auto value=formObject->member(property,{});
        assert(value.kind==VbaValue::Kind::Number&&value.numericType==VbaValue::NumericType::Integer&&value.number==twips);
        assert(errorFrom([&] {formObject->member(property,{VbaValue::integer(1)});})==450);
        assert(errorFrom([&] {formObject->assign(property,VbaValue::integer(15));})==383);
    }
    const auto readWidth=form.executeProcedure("ReadWindowWidth",resizeArgs);
    assert(readWidth.status==linaccess::VbaExecutionStatus::Completed&&readWidth.typedReturnValue&&readWidth.typedReturnValue->number==windowFrame.width()*15);
    const auto readLeft=form.executeProcedure("ReadWindowLeft",resizeArgs);
    assert(readLeft.status==linaccess::VbaExecutionStatus::Completed&&readLeft.typedReturnValue&&readLeft.typedReturnValue->number==(windowFrame.x()-projectFrame.x())*15);
    const auto refusedAssignment=form.executeProcedure("RefuseGeometryAssignment",resizeArgs);
    assert(refusedAssignment.status==linaccess::VbaExecutionStatus::Error&&refusedAssignment.errorNumber==383);
    const auto readHeight=linaccess::executeVbaProcedure("Function ReadHeight() As Integer\nReadHeight=Forms(\"NativeMoveSizeForm\").WindowHeight\nEnd Function","ReadHeight",host);
    assert(readHeight.status==linaccess::VbaExecutionStatus::Completed&&readHeight.typedReturnValue&&readHeight.typedReturnValue->number==windowFrame.height()*15);
    const auto moveByObject=form.executeProcedure("MoveByObject",resizeArgs);
    assert(moveByObject.status==linaccess::VbaExecutionStatus::Completed);
    const QRect movedFrame(projectFrame.topLeft()+QPoint(26,36),QSize(530,430));
    assert(form.frameGeometry()==movedFrame);
    assert(formObject->member("WindowLeft",{}).number==390&&formObject->member("WindowHeight",{}).number==6450);
    const auto moveFromStandard=linaccess::executeVbaProcedure("Sub MoveFromStandard()\nForms(\"NativeMoveSizeForm\").Move 450\nEnd Sub","MoveFromStandard",host);
    assert(moveFromStandard.status==linaccess::VbaExecutionStatus::Completed);
    const QRect leftOnly(projectFrame.topLeft()+QPoint(30,36),QSize(530,430));
    assert(form.frameGeometry()==leftOnly&&window.geometry()==projectGeometry);
    assert(errorFrom([&]{formObject->member("Move",{});})==450);
    assert(errorFrom([&]{formObject->member("Move",{VbaValue::missing(),VbaValue::integer(15)});})==450);
    assert(errorFrom([&]{formObject->member("Move",{VbaValue::integer(15),VbaValue::missing(),VbaValue::integer(3000)});})==450);
    assert(errorFrom([&]{formObject->member("Move",{VbaValue::integer(15),VbaValue::integer(15),VbaValue::integer(0)});})==5);
    assert(form.frameGeometry()==leftOnly);
    run(commands,"ResizeProjectForm");run(formCommands,"ResizeFormHeight");
    assert(form.geometry()==expected);
    form.setMinimumWidth(90);
    assert(errorFrom([&] {run(formCommands,"ResizeFormTooSmall");})==5 && form.geometry()==expected);
    assert(errorFrom([&] {formCommands->member("MoveSize",{VbaValue::missing(),VbaValue::missing(),VbaValue::integer(30)});})==5&&form.geometry()==expected);
    assert(formObject->member("Dirty",{}).boolean);
    assert(formObject->objectItem("Value").object->scalarValue().number==71);
    assert(sql.exec("SELECT n FROM native_move_size_rows") && sql.next() && sql.value(0).toInt()==10);
    sql.finish();

    form.showMaximized();
    QApplication::processEvents();
    const auto maximized=form.geometry();
    assert(errorFrom([&] {run(formCommands,"ResizeFormHeight");})==2046);
    assert(errorFrom([&] {formCommands->member("MoveSize",{VbaValue::integer(210)});})==2046);
    assert(form.isMaximized() && form.geometry()==maximized);
    assert(errorFrom([&] {formObject->member("WindowWidth",{});})==3251);
    assert(errorFrom([&] {formObject->member("Move",{VbaValue::integer(15)});})==3251);
    form.showNormal();
    formObject->member("Undo",{});
    assert(form.close());
    window.focusDatabaseWindow();
    assert(linaccess::loadNativeMacro(database,"ResizeFormHeight").front().arguments[3].number==6000);

    // An Access popup uses the desktop frame even when the project origin is offset.
    window.move(180,135);
    auto popupSource=source;
    popupSource.replace("Begin Form\n","Begin Form\nPopUp =NotDefault\n");
    AccessFormPreview popup("NativeMoveSizePopup",popupSource,{},database,&window);
    assert(popup.isPopupDocument());
    popup.show();
    QApplication::processEvents();
    QApplication::setActiveWindow(&popup);
    const auto projectOrigin=window.mapToGlobal(QPoint{});
    assert(!projectOrigin.isNull());
    run(commands,"ResizeProjectForm");
    const QRect popupFrame(14,26,500,350);
    assert(popup.frameGeometry()==popupFrame);
    assert(errorFrom([&] {makePreviewFormObject(popup)->member("WindowLeft",{});})==3251);
    assert(errorFrom([&] {makePreviewFormObject(popup)->member("Move",{VbaValue::integer(15)});})==3251);
    assert(popup.frameGeometry()==popupFrame);
    auto popupCommands=makePreviewApplicationObject(popup)->member("DoCmd",{}).object;
    run(popupCommands,"ResizeFormHeight");
    assert(popup.frameGeometry()==QRect(14,26,500,400));
    assert(window.mapToGlobal(QPoint{})==projectOrigin);
    assert(popup.close());
    window.focusDatabaseWindow();
    window.setGeometry(projectGeometry);
}

void testNativeControlGeometry(MainWindow& window,QSqlDatabase database) {
    using linaccess::VbaValue;
    const auto errorFrom=[](const auto& operation) {
        try {operation();} catch(const linaccess::VbaRuntimeError& error) {return error.number;}
        return 0;
    };
    QSqlQuery sql(database);
    assert(sql.exec("CREATE TABLE native_control_geometry_rows(id INTEGER PRIMARY KEY,n INTEGER)"));
    assert(sql.exec("INSERT INTO native_control_geometry_rows VALUES(1,10)"));
    const QByteArray source=R"FORM(Begin Form
RecordSource ="native_control_geometry_rows"
Width =7500
Begin FormHeader
Height =900
Begin Label
Name ="Title"
Caption ="Header"
Left =150
Top =150
Width =1800
Height =450
End
End
Begin Section
Height =3000
Begin TextBox
Name ="Value"
ControlSource ="n"
Left =300
Top =450
Width =1800
Height =450
End
Begin CommandButton
Name ="SizeButton"
Caption ="Button"
Left =3000
Top =450
Width =1200
Height =450
End
End
End)FORM";
    const QByteArray code=R"VBA(Sub Reposition()
Me!Value.Left = 600
Me!Value.Top = 750
Me!Value.Width = 2100
Me!Value.Height = 600
Me!SizeButton.Height = 750
Me!Title.Top = 300
End Sub
Function ReadControlTop() As Integer
ReadControlTop = Me!Value.Top
End Function
)VBA";
    AccessFormPreview form("NativeControlGeometry",source,code,database,&window);
    form.show();QApplication::processEvents();QApplication::setActiveWindow(&form);
    auto root=makePreviewFormObject(form);
    auto value=root->objectItem("Value").object;
    auto title=root->objectItem("Title").object;
    auto button=root->objectItem("SizeButton").object;
    auto* valueWidget=form.findChild<QLineEdit*>("access-control-Value");
    auto* titleWidget=form.findChild<QLabel*>("access-control-Title");
    auto* buttonWidget=form.findChild<QPushButton*>("access-control-SizeButton");
    assert(valueWidget&&titleWidget&&buttonWidget);
    const auto property=[](const auto& object,const std::string& name,int twips){
        const auto result=object->member(name,{});
        assert(result.kind==VbaValue::Kind::Number&&result.numericType==VbaValue::NumericType::Integer&&result.number==twips);
    };
    property(value,"Left",300);property(value,"Top",450);property(value,"Width",1800);property(value,"Height",450);
    property(title,"Top",150);property(button,"Top",450);
    assert(valueWidget->geometry()==QRect(20,90,120,30));
    assert(titleWidget->geometry()==QRect(10,10,120,30));
    assert(buttonWidget->geometry()==QRect(200,90,80,30));
    value->assign("Value",VbaValue::integer(77));
    const auto formGeometry=form.geometry();
    std::vector<VbaValue> args;
    const auto execution=form.executeProcedure("Reposition",args);
    assert(execution.status==linaccess::VbaExecutionStatus::Completed);
    property(value,"Left",600);property(value,"Top",750);property(value,"Width",2100);property(value,"Height",600);
    property(button,"Height",750);property(title,"Top",300);
    assert(valueWidget->geometry()==QRect(40,110,140,40));
    assert(titleWidget->geometry()==QRect(10,20,120,30));
    assert(buttonWidget->geometry()==QRect(200,90,80,50));
    const auto top=form.executeProcedure("ReadControlTop",args);
    assert(top.status==linaccess::VbaExecutionStatus::Completed&&top.typedReturnValue&&top.typedReturnValue->number==750);
    linaccess::NativeStandardModuleHost host(&window,database,[] {});
    const auto standardWidth=linaccess::executeVbaProcedure("Sub ResizeField()\nForms(\"NativeControlGeometry\").Controls(\"Value\").Width=2250\nEnd Sub","ResizeField",host);
    assert(standardWidth.status==linaccess::VbaExecutionStatus::Completed);
    property(value,"Width",2250);assert(valueWidget->geometry()==QRect(40,110,150,40));
    assert(errorFrom([&]{value->member("Top",{VbaValue::integer(1)});})==450);
    assert(errorFrom([&]{value->assign("Width",VbaValue{});})==94);
    assert(errorFrom([&]{value->assign("Width",VbaValue::integer(0));})==5);
    assert(errorFrom([&]{value->assign("Left",VbaValue::integer(-15));})==5);
    assert(errorFrom([&]{value->assign("Top",VbaValue::integer(2900));})==3251);
    assert(errorFrom([&]{value->assign("Width",VbaValue::longInteger(32768));})==6);
    property(value,"Width",2250);property(value,"Top",750);
    assert(form.geometry()==formGeometry&&valueWidget->geometry()==QRect(40,110,150,40));
    assert(root->member("Dirty",{}).boolean&&value->member("Value",{}).number==77);
    assert(sql.exec("SELECT n FROM native_control_geometry_rows")&&sql.next()&&sql.value(0).toInt()==10);sql.finish();
    root->member("Undo",{});assert(form.close());
    AccessFormPreview reopened("NativeControlGeometry",source,code,database,&window);reopened.show();QApplication::processEvents();
    auto reopenedValue=makePreviewFormObject(reopened)->objectItem("Value").object;
    property(reopenedValue,"Left",300);property(reopenedValue,"Top",450);property(reopenedValue,"Width",1800);property(reopenedValue,"Height",450);
    assert(reopened.close());window.focusDatabaseWindow();
}

void testNativeChoiceControlGeometry(MainWindow& window,QSqlDatabase database) {
    using linaccess::VbaValue;
    const auto errorFrom=[](const auto& operation) {
        try {operation();} catch(const linaccess::VbaRuntimeError& error) {return error.number;}
        return 0;
    };
    const QByteArray source=R"FORM(Begin Form
Width =9000
Begin Section
Height =4800
Begin ComboBox
Name ="Choice"
RowSourceType ="Value List"
RowSource ="red;green;blue"
Left =300
Top =300
Width =1800
Height =450
End
Begin ListBox
Name ="Choices"
RowSourceType ="Value List"
RowSource ="red;green;blue"
Left =300
Top =1000
Width =1800
Height =1200
End
Begin CheckBox
Name ="Check"
Caption ="Check"
Left =3000
Top =300
Width =1500
Height =450
End
Begin ToggleButton
Name ="Toggle"
Caption ="Toggle"
Left =3000
Top =1000
Width =1500
Height =450
End
Begin OptionButton
Name ="Option"
Caption ="Option"
Left =3000
Top =1800
Width =1500
Height =450
End
Begin TextBox
Name ="Attached"
Left =6000
Top =300
Width =1500
Height =450
Begin Label
Name ="AttachedLabel"
Caption ="Attachment"
Left =4800
Top =300
Width =900
Height =450
End
End
End
End)FORM";
    const QByteArray code=R"VBA(Sub ResizeChoices()
Me!Choice.Width=2100
Me!Choices.Height=1500
Me!Check.Left=3300
Me!Toggle.Top=1200
Me!Option.Width=1800
End Sub
)VBA";
    AccessFormPreview form("NativeChoiceGeometry",source,code,database,&window);
    form.show();QApplication::processEvents();QApplication::setActiveWindow(&form);
    auto root=makePreviewFormObject(form);
    auto combo=root->objectItem("Choice").object, list=root->objectItem("Choices").object;
    auto check=root->objectItem("Check").object,toggle=root->objectItem("Toggle").object,option=root->objectItem("Option").object;
    auto* comboWidget=form.findChild<QComboBox*>("access-control-Choice");
    auto* listWidget=form.findChild<QTreeView*>("access-control-Choices");
    auto* checkWidget=form.findChild<QCheckBox*>("access-control-Check");
    auto* toggleWidget=form.findChild<QPushButton*>("access-control-Toggle");
    auto* optionWidget=form.findChild<QCheckBox*>("access-control-Option");
    assert(comboWidget&&listWidget&&checkWidget&&toggleWidget&&optionWidget);
    const auto comboCount=combo->member("ListCount",{}).number,listCount=list->member("ListCount",{}).number;
    assert(comboCount==3&&listCount==3);
    const auto checkBefore=checkWidget->checkState(),optionBefore=optionWidget->checkState();const auto toggleBefore=toggleWidget->isChecked();
    const auto property=[](const auto& object,const std::string& name,int twips){ const auto result=object->member(name,{});assert(result.kind==VbaValue::Kind::Number&&result.numericType==VbaValue::NumericType::Integer&&result.number==twips);};
    property(combo,"Width",1800);property(list,"Height",1200);property(check,"Left",3000);property(toggle,"Top",1000);property(option,"Width",1500);
    std::vector<VbaValue> args;const auto execution=form.executeProcedure("ResizeChoices",args);assert(execution.status==linaccess::VbaExecutionStatus::Completed);
    property(combo,"Width",2100);property(list,"Height",1500);property(check,"Left",3300);property(toggle,"Top",1200);property(option,"Width",1800);
    assert(comboWidget->geometry()==QRect(20,20,140,30)&&listWidget->geometry()==QRect(20,67,120,100));
    assert(checkWidget->geometry()==QRect(220,20,100,30)&&toggleWidget->geometry()==QRect(200,80,100,30)&&optionWidget->geometry()==QRect(200,120,120,30));
    assert(combo->member("ListCount",{}).number==comboCount&&list->member("ListCount",{}).number==listCount);
    assert(checkWidget->checkState()==checkBefore&&optionWidget->checkState()==optionBefore&&toggleWidget->isChecked()==toggleBefore);
    auto attached=root->objectItem("Attached").object, attachedLabel=root->objectItem("AttachedLabel").object;
    assert(errorFrom([&]{attached->assign("Left",VbaValue::integer(6300));})==3251);
    assert(errorFrom([&]{attachedLabel->member("Left",{});})==3251);
    assert(!root->member("Dirty",{}).boolean&&form.close());window.focusDatabaseWindow();
}

void testNativeFormExtent(MainWindow& window,QSqlDatabase database) {
    using linaccess::VbaValue;
    const auto errorFrom=[](const auto& operation){try{operation();}catch(const linaccess::VbaRuntimeError& error){return error.number;}return 0;};
    QSqlQuery sql(database);assert(sql.exec("CREATE TABLE native_form_extent_rows(id INTEGER PRIMARY KEY,n INTEGER)"));assert(sql.exec("INSERT INTO native_form_extent_rows VALUES(1,10)"));
    const QByteArray source=R"FORM(Begin Form
RecordSource ="native_form_extent_rows"
Width =7500
Begin FormHeader
Height =900
BackColor =255
Begin Label
Name ="Title"
Caption ="Title"
Left =150
Top =150
Width =1800
Height =450
End
End
Begin Section
Height =3000
BackColor =65280
Begin TextBox
Name ="Value"
ControlSource ="n"
Left =300
Top =450
Width =1800
Height =450
End
End
Begin FormFooter
Height =600
BackColor =16711680
Begin Label
Name ="Footer"
Caption ="Footer"
Left =150
Top =150
Width =1800
Height =300
End
End
End)FORM";
    const QByteArray code=R"VBA(Sub ResizeLayout()
Me.Width=9000
Me.Section(1).Height=1200
Me.Section(0).Height=3300
End Sub
Function ReadWidth() As Integer
ReadWidth=Me.Width
End Function
Function ReadControlSection() As Integer
ReadControlSection=Me!Value.Section
End Function
)VBA";
    AccessFormPreview form("NativeFormExtent",source,code,database,&window);form.show();QApplication::processEvents();QApplication::setActiveWindow(&form);
    auto root=makePreviewFormObject(form);auto header=root->member("Section",{VbaValue::integer(1)}).object;
    auto detail=root->member("Section",{VbaValue::integer(0)}).object,footer=root->member("Section",{VbaValue::integer(2)}).object;
    auto value=root->objectItem("Value").object;
    auto* canvas=form.findChild<QWidget*>("access-form-canvas");auto* title=form.findChild<QLabel*>("access-control-Title");auto* editor=form.findChild<QLineEdit*>("access-control-Value");auto* foot=form.findChild<QLabel*>("access-control-Footer");
    assert(canvas&&title&&editor&&foot);
    const auto property=[](const auto& object,const std::string& name,int twips){const auto result=object->member(name,{});assert(result.kind==VbaValue::Kind::Number&&result.numericType==VbaValue::NumericType::Integer&&result.number==twips);};
    property(root,"Width",7500);property(header,"Height",900);property(detail,"Height",3000);property(footer,"Height",600);
    property(root->objectItem("Title").object,"Section",1);property(value,"Section",0);property(root->objectItem("Footer").object,"Section",2);
    assert(errorFrom([&]{value->assign("Section",VbaValue::integer(1));})==3251);
    assert(errorFrom([&]{root->member("CurrentSectionTop",{});})==3251);
    assert(canvas->size()==QSize(570,390));assert(title->geometry()==QRect(10,10,120,30)&&editor->geometry()==QRect(20,90,120,30)&&foot->geometry()==QRect(10,270,120,20));
    // Existing runtime section colors are part of the actual layout and must
    // follow the resized sections, rather than keep stale paint rectangles.
    header->assign("BackColor",VbaValue::longInteger(65535));
    value->assign("Value",VbaValue::integer(88));const auto frame=form.geometry();
    std::vector<VbaValue> args;const auto execution=form.executeProcedure("ResizeLayout",args);assert(execution.status==linaccess::VbaExecutionStatus::Completed);
    property(root,"Width",9000);property(header,"Height",1200);property(detail,"Height",3300);property(footer,"Height",600);
    property(value,"Top",450);assert(canvas->size()==QSize(670,430));
    assert(title->geometry()==QRect(10,10,120,30)&&editor->geometry()==QRect(20,110,120,30)&&foot->geometry()==QRect(10,310,120,20));
    QApplication::processEvents();const auto raster=canvas->grab().toImage();
    assert(raster.pixelColor(3,70)==QColor(255,255,0)&&raster.pixelColor(3,90)==QColor(0,255,0)&&raster.pixelColor(3,310)==QColor(0,0,255));
    const auto sectionRead=form.executeProcedure("ReadControlSection",args);
    assert(sectionRead.status==linaccess::VbaExecutionStatus::Completed&&sectionRead.typedReturnValue&&sectionRead.typedReturnValue->number==0);
    const auto read=form.executeProcedure("ReadWidth",args);assert(read.status==linaccess::VbaExecutionStatus::Completed&&read.typedReturnValue&&read.typedReturnValue->number==9000);
    assert(errorFrom([&]{root->assign("Width",VbaValue::integer(600));})==3251);
    assert(errorFrom([&]{header->assign("Height",VbaValue::integer(300));})==3251);
    assert(errorFrom([&]{detail->assign("Height",VbaValue::integer(-1));})==5);
    assert(errorFrom([&]{root->assign("Width",VbaValue::longInteger(32768));})==6);
    assert(canvas->size()==QSize(670,430)&&editor->geometry()==QRect(20,110,120,30)&&form.geometry()==frame);
    assert(root->member("Dirty",{}).boolean&&value->member("Value",{}).number==88);assert(sql.exec("SELECT n FROM native_form_extent_rows")&&sql.next()&&sql.value(0).toInt()==10);sql.finish();
    root->member("Undo",{});assert(form.close());
    AccessFormPreview reopened("NativeFormExtent",source,code,database,&window);reopened.show();QApplication::processEvents();auto reopenedRoot=makePreviewFormObject(reopened);
    property(reopenedRoot,"Width",7500);property(reopenedRoot->member("Section",{VbaValue::integer(1)}).object,"Height",900);assert(reopened.close());window.focusDatabaseWindow();
}

void testNativeFormInterior(MainWindow& window,QSqlDatabase database) {
    using linaccess::VbaValue;
    const auto errorFrom=[](const auto& operation){try{operation();}catch(const linaccess::VbaRuntimeError& error){return error.number;}return 0;};
    const QByteArray source=R"FORM(Begin Form
Width =15000
Begin Section
Height =15000
Begin Label
Name ="Title"
Caption ="Title"
Left =150
Top =150
Width =1800
Height =450
End
End
End)FORM";
    const QByteArray code=R"VBA(Sub GrowInterior()
Me.InsideWidth=Me.InsideWidth+300
Me.InsideHeight=Me.InsideHeight+150
End Sub
Function ReadInsideWidth() As Long
ReadInsideWidth=Me.InsideWidth
End Function
Sub ScrollDetail()
Me.CurrentSectionLeft=-450
Me.CurrentSectionTop=-600
End Sub
Function ReadDetailTop() As Integer
ReadDetailTop=Me.CurrentSectionTop
End Function
)VBA";
    AccessFormPreview form("NativeFormInterior",source,code,database,&window);form.show();form.resize(520,360);QApplication::processEvents();QApplication::setActiveWindow(&form);
    auto root=makePreviewFormObject(form);auto* area=form.findChild<QAbstractScrollArea*>("access-form-scroll-area");
    auto* label=form.findChild<QLabel*>("access-control-Title");assert(area&&area->viewport()&&label);
    const auto before=area->viewport()->size(),windowSize=form.size();const auto labelGeometry=label->geometry();
    const bool horizontal=area->horizontalScrollBar()->isVisible(),vertical=area->verticalScrollBar()->isVisible();assert(horizontal&&vertical);
    const auto property=[](const auto& object,const std::string& name,int twips){const auto result=object->member(name,{});assert(result.kind==VbaValue::Kind::Number&&result.numericType==VbaValue::NumericType::Long&&result.number==twips);};
    property(root,"InsideWidth",before.width()*15);property(root,"InsideHeight",before.height()*15);
    assert(root->member("Width",{}).number==15000);
    std::vector<VbaValue> args;const auto execution=form.executeProcedure("GrowInterior",args);assert(execution.status==linaccess::VbaExecutionStatus::Completed);
    const QSize expected=before+QSize(20,10);assert(area->viewport()->size()==expected&&form.size()==windowSize+QSize(20,10));
    property(root,"InsideWidth",expected.width()*15);property(root,"InsideHeight",expected.height()*15);
    const auto read=form.executeProcedure("ReadInsideWidth",args);assert(read.status==linaccess::VbaExecutionStatus::Completed&&read.typedReturnValue&&read.typedReturnValue->number==expected.width()*15);
    linaccess::NativeStandardModuleHost host(&window,database,[] {});
    const auto standardHeight=linaccess::executeVbaProcedure("Function ReadHeight() As Long\nReadHeight=Forms(\"NativeFormInterior\").InsideHeight\nEnd Function","ReadHeight",host);
    assert(standardHeight.status==linaccess::VbaExecutionStatus::Completed&&standardHeight.typedReturnValue&&standardHeight.typedReturnValue->number==expected.height()*15);
    assert(errorFrom([&]{root->assign("InsideWidth",VbaValue{});})==94);
    assert(errorFrom([&]{root->assign("InsideHeight",VbaValue::longInteger(0));})==5);
    assert(errorFrom([&]{root->assign("InsideWidth",VbaValue::numeric(2147483648.0));})==6);
    assert(area->viewport()->size()==expected&&label->geometry()==labelGeometry&&root->member("Width",{}).number==15000);
    assert(area->horizontalScrollBar()->isVisible()==horizontal&&area->verticalScrollBar()->isVisible()==vertical);
    area->horizontalScrollBar()->setValue(120);area->verticalScrollBar()->setValue(150);
    const int horizontalOffset=area->horizontalScrollBar()->value(),verticalOffset=area->verticalScrollBar()->value();
    assert(horizontalOffset==120&&verticalOffset==150);
    assert(errorFrom([&]{root->assign("InsideWidth",VbaValue::longInteger(18000));})==3251);
    assert(area->viewport()->size()==expected&&form.size()==windowSize+QSize(20,10));
    assert(area->horizontalScrollBar()->value()==horizontalOffset&&area->verticalScrollBar()->value()==verticalOffset);
    assert(area->horizontalScrollBar()->isVisible()&&area->verticalScrollBar()->isVisible());
    const auto position=[](const auto& object,const std::string& name,int twips){const auto result=object->member(name,{});assert(result.kind==VbaValue::Kind::Number&&result.numericType==VbaValue::NumericType::Integer&&result.number==twips);};
    position(root,"CurrentSectionLeft",-1800);position(root,"CurrentSectionTop",-2250);
    const auto scroll=form.executeProcedure("ScrollDetail",args);assert(scroll.status==linaccess::VbaExecutionStatus::Completed);
    assert(area->horizontalScrollBar()->value()==30&&area->verticalScrollBar()->value()==40);
    position(root,"CurrentSectionLeft",-450);position(root,"CurrentSectionTop",-600);
    const auto detailTop=form.executeProcedure("ReadDetailTop",args);assert(detailTop.status==linaccess::VbaExecutionStatus::Completed&&detailTop.typedReturnValue&&detailTop.typedReturnValue->number==-600);
    assert(errorFrom([&]{root->assign("CurrentSectionLeft",VbaValue::integer(15));})==3251);
    assert(errorFrom([&]{root->assign("CurrentSectionTop",VbaValue::integer(-32768));})==3251);
    assert(errorFrom([&]{root->assign("CurrentSectionTop",VbaValue{});})==94);
    assert(area->horizontalScrollBar()->value()==30&&area->verticalScrollBar()->value()==40);
    assert(errorFrom([&]{root->member("CurrentSectionTop",{VbaValue::integer(0)});})==450);
    position(root->objectItem("Title").object,"Section",0);
    assert(!root->member("Dirty",{}).boolean&&form.close());window.focusDatabaseWindow();
}

void testNativeReportControlGeometry(MainWindow& window,QSqlDatabase database) {
    using linaccess::VbaValue;
    const auto errorFrom=[](const auto& operation){try{operation();}catch(const linaccess::VbaRuntimeError& error){return error.number;}return 0;};
    QSqlQuery sql(database);assert(sql.exec("CREATE TABLE native_report_geometry(id INTEGER PRIMARY KEY,grp TEXT,marker TEXT)"));
    assert(sql.exec("INSERT INTO native_report_geometry VALUES(1,'B','ROW_BMARK'),(2,'A','ROW_AMARK')"));sql.finish();
    const QByteArray source=R"REPORT(Begin Report
RecordSource ="SELECT id,grp,marker FROM native_report_geometry ORDER BY id"
Width =5000
OnOpen ="[Event Procedure]"
Begin BreakLevel
ControlSource ="grp"
SortOrder =0
GroupHeader =-1
GroupFooter =-1
GroupOn =0
GroupInterval =1
KeepTogether =0
End
Begin BreakHeader
Name ="GroupHeader"
BreakLevel =0
Height =900
Begin TextBox
Name ="HeaderText"
ControlSource ="grp"
Left =150
Top =120
Width =2400
Height =300
End
End
Begin Section
Name ="DetailBody"
Height =900
Begin TextBox
Name ="RowText"
ControlSource ="marker"
Left =300
Top =150
Width =2400
Height =300
End
End
Begin BreakFooter
Name ="GroupFooter"
BreakLevel =0
Height =900
Begin Label
Name ="FooterText"
Caption ="GROUP_END"
Left =450
Top =180
Width =2400
Height =300
End
End
End)REPORT";
    const QByteArray code=R"VBA(Private Sub Report_Open(Cancel As Integer)
Me.Tag=CStr(Me!HeaderText.Section) & ":" & CStr(Me!RowText.Top) & ":" & CStr(Me!FooterText.Section)
End Sub
Function ReadGeometry() As Integer
ReadGeometry = Me!HeaderText.Left + Me!FooterText.Top
End Function
)VBA";
    AccessFormPreview report("NativeReportGeometry",source,code,database,&window);report.show();QApplication::processEvents();
    auto root=makePreviewFormObject(report);assert(root->member("Tag",{}).asText()=="5:150:6");
    const auto header=root->objectItem("HeaderText").object, detail=root->objectItem("RowText").object,footer=root->objectItem("FooterText").object;
    const auto property=[](const auto& object,const std::string& name,int twips){const auto result=object->member(name,{});assert(result.kind==VbaValue::Kind::Number&&result.numericType==VbaValue::NumericType::Integer&&result.number==twips);};
    property(header,"Section",5);property(header,"Left",150);property(header,"Top",120);property(header,"Width",2400);property(header,"Height",300);
    property(detail,"Section",0);property(detail,"Left",300);property(detail,"Top",150);property(footer,"Section",6);property(footer,"Left",450);property(footer,"Top",180);
    std::vector<VbaValue> args;const auto read=report.executeProcedure("ReadGeometry",args);assert(read.status==linaccess::VbaExecutionStatus::Completed&&read.typedReturnValue&&read.typedReturnValue->number==330);
    assert(errorFrom([&]{header->assign("Left",VbaValue::integer(300));})==3251);
    assert(errorFrom([&]{footer->assign("Section",VbaValue::integer(0));})==3251);
    QTemporaryDir output;assert(output.isValid());const auto pdf=output.filePath("group-geometry.pdf");
    assert(report.exportReportPdf(pdf));QFile file(pdf);assert(file.open(QIODevice::ReadOnly)&&file.read(5)=="%PDF-"&&file.size()>1000);file.close();
    const auto textTool=QStandardPaths::findExecutable("pdftotext");
    if(!textTool.isEmpty()) {QProcess text;text.start(textTool,{"-layout",pdf,"-"});assert(text.waitForFinished(5000)&&text.exitCode()==0);const auto contents=text.readAllStandardOutput();assert(contents.contains("ROW_AMARK")&&contents.contains("ROW_BMARK")&&contents.count("GROUP_END")==2);}
    property(header,"Top",120);property(detail,"Top",150);property(footer,"Top",180);
    assert(report.close());window.focusDatabaseWindow();
}

void testNativeReportEventGeometry(MainWindow& window,QSqlDatabase database) {
    QSqlQuery sql(database);assert(sql.exec("CREATE TABLE native_report_event_geometry(id INTEGER PRIMARY KEY,marker TEXT)"));
    assert(sql.exec("INSERT INTO native_report_event_geometry VALUES(1,'ROW_KEEP'),(2,'FORMAT_SKIP'),(3,'PRINT_SKIP')"));sql.finish();
    const QByteArray source=R"REPORT(Begin Report
RecordSource ="SELECT id,marker FROM native_report_event_geometry ORDER BY id"
Width =5000
Begin Section
Name ="DetailGeometry"
Height =900
OnFormat ="[Event Procedure]"
OnPrint ="[Event Procedure]"
Begin Label
Name ="Title"
Caption ="TITLE"
Left =300
Top =120
Width =1200
Height =300
End
Begin TextBox
Name ="RowText"
ControlSource ="marker"
Left =300
Top =450
Width =2400
Height =300
End
End
End)REPORT";
    const QByteArray code=R"VBA(Option Explicit
Private Sub DetailGeometry_Format(Cancel As Integer, FormatCount As Integer)
If Me!RowText.Width = 2400 And Me!RowText.Section = 0 And Me!RowText = "FORMAT_SKIP" Then Cancel = True
End Sub
Private Sub DetailGeometry_Print(Cancel As Integer, PrintCount As Integer)
If Me!Title.Left = 300 And Me!RowText.Top = 450 And Me!RowText.Height = 300 And Me!RowText = "PRINT_SKIP" Then Cancel = True
End Sub
)VBA";
    QTemporaryDir output;assert(output.isValid());
    const auto generate=[&](const QString& name,const QByteArray& layout,const QByteArray& vba,const QString& pdf){
        AccessFormPreview report(name,layout,vba,database,&window);assert(report.exportReportPdf(pdf));assert(report.close());
        QFile file(pdf);assert(file.open(QIODevice::ReadOnly)&&file.read(5)=="%PDF-"&&file.size()>1000);
    };
    auto baseline=source;baseline.replace("OnFormat =\"[Event Procedure]\"","OnFormat =\"\"");baseline.replace("OnPrint =\"[Event Procedure]\"","OnPrint =\"\"");
    const auto baselinePath=output.filePath("baseline.pdf"),actualPath=output.filePath("actual.pdf");
    generate("Geometry baseline",baseline,{},baselinePath);generate("Geometry events",source,code,actualPath);
    const auto textTool=QStandardPaths::findExecutable("pdftotext");
    if(!textTool.isEmpty()) {
        const auto textOf=[&](const QString& path){QProcess process;process.start(textTool,{"-layout",path,"-"});assert(process.waitForFinished(5000)&&process.exitCode()==0);return process.readAllStandardOutput();};
        const auto before=textOf(baselinePath),after=textOf(actualPath);
        assert(before.contains("ROW_KEEP")&&before.contains("FORMAT_SKIP")&&before.contains("PRINT_SKIP"));
        assert(after.contains("ROW_KEEP")&&!after.contains("FORMAT_SKIP")&&!after.contains("PRINT_SKIP"));
    }
    auto badCode=code;badCode.replace("If Me!Title.Left = 300","Me!RowText.Width = 3000\nIf Me!Title.Left = 300");
    AccessFormPreview refused("Geometry write refused",source,badCode,database,&window);assert(!refused.exportReportPdf(output.filePath("refused.pdf")));assert(refused.close());
    assert(sql.exec("SELECT count(*) FROM native_report_event_geometry")&&sql.next()&&sql.value(0).toInt()==3);sql.finish();window.focusDatabaseWindow();
}

void testNativeGroupedEventGeometry(MainWindow& window,QSqlDatabase database) {
    QSqlQuery sql(database);assert(sql.exec("CREATE TABLE native_group_event_geometry(id INTEGER PRIMARY KEY,grp TEXT,marker TEXT,head TEXT,foot TEXT)"));
    assert(sql.exec("INSERT INTO native_group_event_geometry VALUES(1,'B','ROW_BMARK','HEADER_B','FOOTER_B'),(2,'A','ROW_AMARK','HEADER_A','FOOTER_A')"));sql.finish();
    const QByteArray source=R"REPORT(Begin Report
RecordSource ="SELECT id,grp,marker,head,foot FROM native_group_event_geometry ORDER BY id"
Width =5000
Begin BreakLevel
ControlSource ="grp"
SortOrder =0
GroupHeader =-1
GroupFooter =-1
GroupOn =0
GroupInterval =1
KeepTogether =0
End
Begin BreakHeader
Name ="GeometryHeader"
BreakLevel =0
Height =900
OnPrint ="[Event Procedure]"
Begin TextBox
Name ="HeaderText"
ControlSource ="head"
Left =150
Top =120
Width =2400
Height =300
End
End
Begin Section
Name ="GeometryDetail"
Height =900
Begin TextBox
Name ="RowText"
ControlSource ="marker"
Left =300
Top =150
Width =2400
Height =300
End
End
Begin BreakFooter
Name ="GeometryFooter"
BreakLevel =0
Height =900
OnPrint ="[Event Procedure]"
Begin TextBox
Name ="FooterText"
ControlSource ="foot"
Left =450
Top =180
Width =2400
Height =300
End
End
End)REPORT";
    const QByteArray code=R"VBA(Option Explicit
Private Sub GeometryHeader_Print(Cancel As Integer, PrintCount As Integer)
If Me!HeaderText.Section = 5 And Me!HeaderText.Top = 120 And Me!grp = "A" Then Cancel = True
End Sub
Private Sub GeometryFooter_Print(Cancel As Integer, PrintCount As Integer)
If Me!FooterText.Section = 6 And Me!FooterText.Left = 450 And Me!grp = "B" Then Cancel = True
End Sub
)VBA";
    QTemporaryDir output;assert(output.isValid());
    const auto generate=[&](const QString& name,const QByteArray& layout,const QByteArray& vba,const QString& pdf){
        AccessFormPreview report(name,layout,vba,database,&window);assert(report.exportReportPdf(pdf));assert(report.close());
        QFile file(pdf);assert(file.open(QIODevice::ReadOnly)&&file.read(5)=="%PDF-"&&file.size()>1000);
    };
    auto baseline=source;baseline.replace("OnPrint =\"[Event Procedure]\"","OnPrint =\"\"");
    const auto baselinePath=output.filePath("baseline.pdf"),actualPath=output.filePath("actual.pdf");
    generate("Group geometry baseline",baseline,{},baselinePath);generate("Group geometry events",source,code,actualPath);
    const auto textTool=QStandardPaths::findExecutable("pdftotext");
    if(!textTool.isEmpty()) {
        const auto textOf=[&](const QString& path){QProcess process;process.start(textTool,{"-layout",path,"-"});assert(process.waitForFinished(5000)&&process.exitCode()==0);return process.readAllStandardOutput();};
        const auto before=textOf(baselinePath),after=textOf(actualPath);
        assert(before.contains("HEADER_A")&&before.contains("HEADER_B")&&before.contains("FOOTER_A")&&before.contains("FOOTER_B"));
        assert(!after.contains("HEADER_A")&&after.contains("HEADER_B")&&after.contains("FOOTER_A")&&!after.contains("FOOTER_B"));
        assert(after.contains("ROW_AMARK")&&after.contains("ROW_BMARK"));
    }
    auto formatSource=source;formatSource.replace("OnPrint =", "OnFormat =");
    auto formatCode=code;formatCode.replace("_Print(","_Format(");formatCode.replace("PrintCount","FormatCount");
    const auto formattedPath=output.filePath("group-formatted.pdf");generate("Group format geometry",formatSource,formatCode,formattedPath);
    if(!textTool.isEmpty()) {QProcess process;process.start(textTool,{"-layout",formattedPath,"-"});assert(process.waitForFinished(5000)&&process.exitCode()==0);const auto formatted=process.readAllStandardOutput();assert(!formatted.contains("HEADER_A")&&formatted.contains("HEADER_B")&&formatted.contains("FOOTER_A")&&!formatted.contains("FOOTER_B")&&formatted.contains("ROW_AMARK")&&formatted.contains("ROW_BMARK"));}
    auto badCode=code;badCode.replace("Me!grp = \"A\"","Me!HeaderText = \"HEADER_A\"");
    AccessFormPreview refused("Group geometry alias refused",source,badCode,database,&window);assert(!refused.exportReportPdf(output.filePath("refused.pdf")));assert(refused.close());
    assert(sql.exec("SELECT count(*) FROM native_group_event_geometry")&&sql.next()&&sql.value(0).toInt()==2);sql.finish();window.focusDatabaseWindow();
}

void testNativeReportFormatGeometryWrite(MainWindow& window,QSqlDatabase database) {
    using linaccess::VbaValue;
    QSqlQuery sql(database);assert(sql.exec("CREATE TABLE native_report_format_geometry(id INTEGER PRIMARY KEY,marker TEXT)"));assert(sql.exec("INSERT INTO native_report_format_geometry VALUES(1,'ROW_FIRST'),(2,'ROW_SECOND')"));sql.finish();
    const QByteArray source=R"REPORT(Begin Report
RecordSource ="SELECT id,marker FROM native_report_format_geometry ORDER BY id"
Width =5000
Begin Section
Name ="GeometryDetail"
Height =900
OnFormat ="[Event Procedure]"
Begin TextBox
Name ="RowText"
ControlSource ="marker"
Left =300
Top =150
Width =2400
Height =300
End
End
End)REPORT";
    const QByteArray code=R"VBA(Option Explicit
Private Sub GeometryDetail_Format(Cancel As Integer, FormatCount As Integer)
Me!RowText.Left=IIf(Me!id=1,300,1500)
Me!RowText.Top=IIf(Me!RowText.Left=1500,300,150)
Me!RowText.Width=2100
Me!RowText.Height=300
End Sub
)VBA";
    QTemporaryDir output;assert(output.isValid());const auto beforePath=output.filePath("before.pdf"),afterPath=output.filePath("after.pdf");
    auto baseline=source;baseline.replace("OnFormat =\"[Event Procedure]\"","OnFormat =\"\"");
    AccessFormPreview original("Format move baseline",baseline,{},database,&window);assert(original.exportReportPdf(beforePath)&&original.close());
    AccessFormPreview report("Format move actual",source,code,database,&window);assert(report.exportReportPdf(afterPath));
    auto control=makePreviewFormObject(report)->objectItem("RowText").object;
    assert(control->member("Left",{}).number==300&&control->member("Top",{}).number==150&&control->member("Width",{}).number==2400);
    assert(report.close());
    const auto textTool=QStandardPaths::findExecutable("pdftotext");
    if(!textTool.isEmpty()) {
        const auto textOf=[&](const QString& path){QProcess process;process.start(textTool,{"-bbox",path,"-"});assert(process.waitForFinished(5000)&&process.exitCode()==0);return QString::fromUtf8(process.readAllStandardOutput());};
        const auto coordinates=[](const QString& text,const QString& marker){const QRegularExpression expr(QStringLiteral(R"bbox(<word[^>]*xMin="([0-9.]+)"[^>]*yMin="([0-9.]+)"[^>]*>)bbox")+QRegularExpression::escape(marker)+"</word>");const auto match=expr.match(text);assert(match.hasMatch());return QPointF(match.captured(1).toDouble(),match.captured(2).toDouble());};
        const auto before=textOf(beforePath),after=textOf(afterPath);
        const auto first=coordinates(after,"ROW_FIRST")-coordinates(before,"ROW_FIRST"),second=coordinates(after,"ROW_SECOND")-coordinates(before,"ROW_SECOND");
        assert(std::abs(first.x())<1.0&&std::abs(first.y())<1.0);
        assert(std::abs(second.x()-60.0)<1.0&&std::abs(second.y()-7.5)<1.0);
    }
    QFile originalPdf(beforePath);assert(originalPdf.open(QIODevice::ReadOnly));const auto originalBytes=originalPdf.readAll();originalPdf.close();
    auto bad=code;bad.replace("IIf(Me!id=1,300,1500)","4800");AccessFormPreview refused("Format move refusal",source,bad,database,&window);
    assert(!refused.exportReportPdf(beforePath)&&refused.close());assert(originalPdf.open(QIODevice::ReadOnly)&&originalPdf.readAll()==originalBytes);originalPdf.close();
    assert(sql.exec("SELECT count(*) FROM native_report_format_geometry")&&sql.next()&&sql.value(0).toInt()==2);sql.finish();window.focusDatabaseWindow();
}

void testNativeReportFormatThenPrintGeometry(MainWindow& window,QSqlDatabase database) {
    QSqlQuery sql(database);assert(sql.exec("CREATE TABLE native_format_print_geometry(id INTEGER PRIMARY KEY,marker TEXT)"));assert(sql.exec("INSERT INTO native_format_print_geometry VALUES(1,'ROW_FIRST'),(2,'ROW_SECOND'),(3,'ROW_THIRD')"));sql.finish();
    const QByteArray source=R"REPORT(Begin Report
RecordSource ="SELECT id,marker FROM native_format_print_geometry ORDER BY id"
Width =5000
Begin Section
Name ="GeometryDetail"
Height =900
OnFormat ="[Event Procedure]"
OnPrint ="[Event Procedure]"
Begin TextBox
Name ="RowText"
ControlSource ="marker"
Left =300
Top =150
Width =2400
Height =300
End
End
End)REPORT";
    const QByteArray code=R"VBA(Option Explicit
Private Sub GeometryDetail_Format(Cancel As Integer, FormatCount As Integer)
Me!RowText.Left=IIf(Me!id=2,1500,IIf(Me!id=3,900,300))
End Sub
Private Sub GeometryDetail_Print(Cancel As Integer, PrintCount As Integer)
If Me!RowText.Left = 1500 And Me!RowText = "ROW_SECOND" Then Cancel = True
End Sub
)VBA";
    QTemporaryDir output;assert(output.isValid());const auto beforePath=output.filePath("before.pdf"),afterPath=output.filePath("after.pdf");
    auto baseline=source;baseline.replace("OnFormat =\"[Event Procedure]\"","OnFormat =\"\"");baseline.replace("OnPrint =\"[Event Procedure]\"","OnPrint =\"\"");
    AccessFormPreview original("Format-to-print baseline",baseline,{},database,&window);assert(original.exportReportPdf(beforePath)&&original.close());
    AccessFormPreview report("Format-to-print actual",source,code,database,&window);assert(report.exportReportPdf(afterPath));
    assert(makePreviewFormObject(report)->objectItem("RowText").object->member("Left",{}).number==300);assert(report.close());
    const auto textTool=QStandardPaths::findExecutable("pdftotext");
    if(!textTool.isEmpty()) {
        const auto textOf=[&](const QString& path){QProcess process;process.start(textTool,{"-bbox",path,"-"});assert(process.waitForFinished(5000)&&process.exitCode()==0);return QString::fromUtf8(process.readAllStandardOutput());};
        const auto coordinates=[](const QString& text,const QString& marker){const QRegularExpression expr(QStringLiteral(R"bbox(<word[^>]*xMin="([0-9.]+)"[^>]*yMin="([0-9.]+)"[^>]*>)bbox")+QRegularExpression::escape(marker)+"</word>");const auto match=expr.match(text);assert(match.hasMatch());return QPointF(match.captured(1).toDouble(),match.captured(2).toDouble());};
        const auto before=textOf(beforePath),after=textOf(afterPath);assert(before.contains("ROW_SECOND")&&!after.contains("ROW_SECOND"));
        const auto first=coordinates(after,"ROW_FIRST")-coordinates(before,"ROW_FIRST"),third=coordinates(after,"ROW_THIRD")-coordinates(before,"ROW_THIRD");
        assert(std::abs(first.x())<1.0&&std::abs(first.y())<1.0);
        assert(std::abs(third.x()-30.0)<1.0&&std::abs(third.y())<1.0);
    }
    auto bad=code;bad.replace("If Me!RowText.Left = 1500","Me!RowText.Width = 1500\nIf Me!RowText.Left = 1500");
    AccessFormPreview refused("Print geometry write refusal",source,bad,database,&window);assert(!refused.exportReportPdf(output.filePath("refused.pdf"))&&refused.close());
    assert(sql.exec("SELECT count(*) FROM native_format_print_geometry")&&sql.next()&&sql.value(0).toInt()==3);sql.finish();window.focusDatabaseWindow();
}

void testNativeGroupFormatGeometryWrite(MainWindow& window,QSqlDatabase database) {
    QSqlQuery sql(database);assert(sql.exec("CREATE TABLE group_format_write_rows(id INTEGER PRIMARY KEY,grp TEXT,marker TEXT,head TEXT,foot TEXT)"));
    assert(sql.exec("INSERT INTO group_format_write_rows VALUES(1,'B','ROW_BFIRST','HEADER_B','FOOTER_BFIRST'),(2,'A','ROW_AFIRST','HEADER_A','FOOTER_AFIRST'),(3,'B','ROW_BLAST','HEADER_BLAST','FOOTER_B'),(4,'A','ROW_ALAST','HEADER_ALAST','FOOTER_A')"));sql.finish();
    const QByteArray source=R"REPORT(Begin Report
RecordSource ="SELECT id,grp,marker,head,foot FROM group_format_write_rows ORDER BY id"
Width =5000
Begin BreakLevel
ControlSource ="grp"
SortOrder =0
GroupHeader =-1
GroupFooter =-1
GroupOn =0
GroupInterval =1
KeepTogether =0
End
Begin BreakHeader
Name ="GeometryHeader"
BreakLevel =0
Height =900
OnFormat ="[Event Procedure]"
OnPrint ="[Event Procedure]"
Begin TextBox
Name ="HeaderText"
ControlSource ="head"
Left =150
Top =120
Width =2400
Height =300
End
End
Begin Section
Name ="GeometryDetail"
Height =900
Begin TextBox
Name ="RowText"
ControlSource ="marker"
Left =300
Top =150
Width =2400
Height =300
End
End
Begin BreakFooter
Name ="GeometryFooter"
BreakLevel =0
Height =900
OnFormat ="[Event Procedure]"
OnPrint ="[Event Procedure]"
Begin TextBox
Name ="FooterText"
ControlSource ="foot"
Left =450
Top =180
Width =2400
Height =300
End
End
End)REPORT";
    const QByteArray code=R"VBA(Option Explicit
Private Sub GeometryHeader_Format(Cancel As Integer, FormatCount As Integer)
Me!HeaderText.Left=IIf(Me!grp="B",1350,750)
End Sub
Private Sub GeometryHeader_Print(Cancel As Integer, PrintCount As Integer)
If Me!HeaderText.Left=750 And Me!grp="A" Then Cancel=True
End Sub
Private Sub GeometryFooter_Format(Cancel As Integer, FormatCount As Integer)
Me!FooterText.Top=IIf(Me!grp="A",480,330)
End Sub
Private Sub GeometryFooter_Print(Cancel As Integer, PrintCount As Integer)
If Me!FooterText.Top=330 And Me!grp="B" Then Cancel=True
End Sub
)VBA";
    QTemporaryDir output;assert(output.isValid());const auto beforePath=output.filePath("before.pdf"),afterPath=output.filePath("after.pdf");
    auto baseline=source;baseline.replace("OnFormat =\"[Event Procedure]\"","OnFormat =\"\"");baseline.replace("OnPrint =\"[Event Procedure]\"","OnPrint =\"\"");
    AccessFormPreview original("Group format write baseline",baseline,{},database,&window);assert(original.exportReportPdf(beforePath)&&original.close());
    AccessFormPreview report("Group format write actual",source,code,database,&window);assert(report.exportReportPdf(afterPath));
    auto root=makePreviewFormObject(report);assert(root->objectItem("HeaderText").object->member("Left",{}).number==150&&root->objectItem("FooterText").object->member("Top",{}).number==180);assert(report.close());
    const auto textTool=QStandardPaths::findExecutable("pdftotext");
    if(!textTool.isEmpty()) {
        const auto textOf=[&](const QString& path){QProcess process;process.start(textTool,{"-bbox",path,"-"});assert(process.waitForFinished(5000)&&process.exitCode()==0);return QString::fromUtf8(process.readAllStandardOutput());};
        const auto coordinates=[](const QString& text,const QString& marker){const QRegularExpression expr(QStringLiteral(R"bbox(<word[^>]*xMin="([0-9.]+)"[^>]*yMin="([0-9.]+)"[^>]*>)bbox")+QRegularExpression::escape(marker)+"</word>");const auto match=expr.match(text);assert(match.hasMatch());return QPointF(match.captured(1).toDouble(),match.captured(2).toDouble());};
        const auto before=textOf(beforePath),after=textOf(afterPath);assert(before.contains("HEADER_A")&&before.contains("FOOTER_B")&&!after.contains("HEADER_A")&&!after.contains("FOOTER_B"));
        const auto header=coordinates(after,"HEADER_B")-coordinates(before,"HEADER_B"),footer=coordinates(after,"FOOTER_A")-coordinates(before,"FOOTER_A");
        assert(std::abs(header.x()-60.0)<1.0&&std::abs(header.y())<1.0&&std::abs(footer.x())<1.0&&std::abs(footer.y()-15.0)<1.0);
        for(const auto* marker:{"ROW_AFIRST","ROW_ALAST","ROW_BFIRST","ROW_BLAST"})assert(after.contains(marker));
    }
    auto bad=code;bad.replace("Me!HeaderText.Left=IIf", "Me!FooterText.Left=IIf");
    AccessFormPreview refused("Group cross-section write refusal",source,bad,database,&window);assert(!refused.exportReportPdf(output.filePath("refused.pdf"))&&refused.close());
    auto badRead=code;badRead.replace("If Me!HeaderText.Left=750", "If Me!FooterText.Top=750");
    AccessFormPreview refusedRead("Group cross-section transient read refusal",source,badRead,database,&window);assert(!refusedRead.exportReportPdf(output.filePath("refused-read.pdf"))&&refusedRead.close());
    assert(sql.exec("SELECT count(*) FROM group_format_write_rows")&&sql.next()&&sql.value(0).toInt()==4);sql.finish();window.focusDatabaseWindow();
}

void testNativeGroupedDetailFormatGeometry(MainWindow& window,QSqlDatabase database) {
    QSqlQuery sql(database);assert(sql.exec("CREATE TABLE group_detail_geo_rows(id INTEGER PRIMARY KEY,grp TEXT,marker TEXT,head TEXT,foot TEXT)"));
    assert(sql.exec("INSERT INTO group_detail_geo_rows VALUES(1,'B','ROW_BFIRST','HEADER_B','FOOTER_BFIRST'),(2,'A','ROW_AFIRST','HEADER_A','FOOTER_AFIRST'),(3,'B','ROW_BLAST','HEADER_BLAST','FOOTER_B'),(4,'A','ROW_ALAST','HEADER_ALAST','FOOTER_A')"));sql.finish();
    const QByteArray source=R"REPORT(Begin Report
RecordSource ="SELECT id,grp,marker,head,foot FROM group_detail_geo_rows ORDER BY id"
Width =5000
Begin BreakLevel
ControlSource ="grp"
SortOrder =0
GroupHeader =-1
GroupFooter =-1
GroupOn =0
GroupInterval =1
KeepTogether =0
End
Begin BreakHeader
Name ="GeometryHeader"
BreakLevel =0
Height =900
Begin TextBox
Name ="HeaderText"
ControlSource ="head"
Left =150
Top =120
Width =2400
Height =300
End
End
Begin Section
Name ="GeometryDetail"
Height =900
OnFormat ="[Event Procedure]"
OnPrint ="[Event Procedure]"
Begin TextBox
Name ="RowText"
ControlSource ="marker"
Left =300
Top =150
Width =2400
Height =300
End
End
Begin BreakFooter
Name ="GeometryFooter"
BreakLevel =0
Height =900
Begin TextBox
Name ="FooterText"
ControlSource ="foot"
Left =450
Top =180
Width =2400
Height =300
End
End
End)REPORT";
    const QByteArray code=R"VBA(Option Explicit
Private Sub GeometryDetail_Format(Cancel As Integer, FormatCount As Integer)
If Me!id=2 Then
Me!RowText.Left=1500
Else
Me!RowText.Left=IIf(Me!id=3,900,300)
End If
End Sub
Private Sub GeometryDetail_Print(Cancel As Integer, PrintCount As Integer)
If Me!RowText.Left=1500 And Me!id=2 Then Cancel=True
End Sub
)VBA";
    QTemporaryDir output;assert(output.isValid());const auto beforePath=output.filePath("before.pdf"),afterPath=output.filePath("after.pdf");
    auto baseline=source;baseline.replace("OnFormat =\"[Event Procedure]\"","OnFormat =\"\"");baseline.replace("OnPrint =\"[Event Procedure]\"","OnPrint =\"\"");
    AccessFormPreview original("Grouped detail geometry baseline",baseline,{},database,&window);assert(original.exportReportPdf(beforePath)&&original.close());
    AccessFormPreview report("Grouped detail geometry actual",source,code,database,&window);assert(report.exportReportPdf(afterPath));
    assert(makePreviewFormObject(report)->objectItem("RowText").object->member("Left",{}).number==300);assert(report.close());
    const auto textTool=QStandardPaths::findExecutable("pdftotext");
    if(!textTool.isEmpty()) {
        const auto textOf=[&](const QString& path){QProcess process;process.start(textTool,{"-bbox",path,"-"});assert(process.waitForFinished(5000)&&process.exitCode()==0);return QString::fromUtf8(process.readAllStandardOutput());};
        const auto coordinates=[](const QString& text,const QString& marker){const QRegularExpression expr(QStringLiteral(R"bbox(<word[^>]*xMin="([0-9.]+)"[^>]*yMin="([0-9.]+)"[^>]*>)bbox")+QRegularExpression::escape(marker)+"</word>");const auto match=expr.match(text);assert(match.hasMatch());return QPointF(match.captured(1).toDouble(),match.captured(2).toDouble());};
        const auto before=textOf(beforePath),after=textOf(afterPath);assert(before.contains("ROW_AFIRST")&&!after.contains("ROW_AFIRST"));
        const auto moved=coordinates(after,"ROW_BLAST")-coordinates(before,"ROW_BLAST");assert(std::abs(moved.x()-30.0)<1.0&&std::abs(moved.y())<1.0);
        for(const auto* marker:{"ROW_BFIRST","ROW_ALAST","HEADER_A","HEADER_B","FOOTER_A","FOOTER_B"})assert(after.contains(marker));
    }
    auto bad=code;bad.replace("Me!RowText.Left=1500","Me!HeaderText.Left=1500");
    AccessFormPreview refused("Grouped detail cross-band write refusal",source,bad,database,&window);assert(!refused.exportReportPdf(output.filePath("refused.pdf"))&&refused.close());
    auto incomplete=code;incomplete.replace("Else\nMe!RowText.Left=IIf(Me!id=3,900,300)\n","");
    AccessFormPreview refusedBranch("Incomplete Format geometry branch refusal",source,incomplete,database,&window);assert(!refusedBranch.exportReportPdf(output.filePath("refused-branch.pdf"))&&refusedBranch.close());
    assert(sql.exec("SELECT count(*) FROM group_detail_geo_rows")&&sql.next()&&sql.value(0).toInt()==4);sql.finish();window.focusDatabaseWindow();
}

void testNativeGroupedFormatVisibility(MainWindow& window,QSqlDatabase database) {
    QSqlQuery sql(database);assert(sql.exec("CREATE TABLE group_format_visibility_rows(id INTEGER PRIMARY KEY,grp TEXT,marker TEXT,head TEXT,foot TEXT)"));
    assert(sql.exec("INSERT INTO group_format_visibility_rows VALUES(1,'B','ROW_BFIRST','HEADER_B','FOOTER_BFIRST'),(2,'A','ROW_AFIRST','HEADER_A','FOOTER_AFIRST'),(3,'B','ROW_BLAST','HEADER_BLAST','FOOTER_B'),(4,'A','ROW_ALAST','HEADER_ALAST','FOOTER_A')"));sql.finish();
    const QByteArray source=R"REPORT(Begin Report
RecordSource ="SELECT id,grp,marker,head,foot FROM group_format_visibility_rows ORDER BY id"
Width =5000
Begin BreakLevel
ControlSource ="grp"
SortOrder =0
GroupHeader =-1
GroupFooter =-1
GroupOn =0
GroupInterval =1
KeepTogether =0
End
Begin BreakHeader
Name ="VisibilityHeader"
BreakLevel =0
Height =900
OnFormat ="[Event Procedure]"
Begin TextBox
Name ="HeaderText"
ControlSource ="head"
Left =150
Top =120
Width =2400
Height =300
End
Begin Label
Name ="HeaderFlag"
Caption ="HFLAG"
Left =2800
Top =120
Width =1800
Height =300
End
End
Begin Section
Name ="VisibilityDetail"
Height =900
OnFormat ="[Event Procedure]"
Begin TextBox
Name ="RowText"
ControlSource ="marker"
Left =300
Top =150
Width =2400
Height =300
End
Begin Label
Name ="DetailFlag"
Caption ="DFLAG"
Left =3000
Top =150
Width =1800
Height =300
End
End
Begin BreakFooter
Name ="VisibilityFooter"
BreakLevel =0
Height =900
OnFormat ="[Event Procedure]"
Begin TextBox
Name ="FooterText"
ControlSource ="foot"
Left =450
Top =180
Width =2400
Height =300
End
Begin Label
Name ="FooterFlag"
Caption ="FFLAG"
Left =3000
Top =180
Width =1800
Height =300
End
End
End)REPORT";
    const QByteArray code=R"VBA(Option Explicit
Private Sub VisibilityHeader_Format(Cancel As Integer, FormatCount As Integer)
Me!HeaderFlag.Visible=(Me!grp="B")
End Sub
Private Sub VisibilityDetail_Format(Cancel As Integer, FormatCount As Integer)
If Me!grp="A" Then
Me!DetailFlag.Visible=True
Else
Me!DetailFlag.Visible=False
End If
End Sub
Private Sub VisibilityFooter_Format(Cancel As Integer, FormatCount As Integer)
Me!FooterFlag.Visible=(Me!grp="A")
End Sub
)VBA";
    QTemporaryDir output;assert(output.isValid());const auto beforePath=output.filePath("before.pdf"),afterPath=output.filePath("after.pdf");
    auto baseline=source;baseline.replace("OnFormat =\"[Event Procedure]\"","OnFormat =\"\"");
    AccessFormPreview original("Group visibility baseline",baseline,{},database,&window);assert(original.exportReportPdf(beforePath)&&original.close());
    AccessFormPreview report("Group visibility actual",source,code,database,&window);assert(report.exportReportPdf(afterPath));
    auto root=makePreviewFormObject(report);for(const auto* name:{"HeaderFlag","DetailFlag","FooterFlag"})assert(root->objectItem(name).object->member("Visible",{}).boolean);assert(report.close());
    const auto textTool=QStandardPaths::findExecutable("pdftotext");
    if(!textTool.isEmpty()){
        const auto textOf=[&](const QString& path){QProcess process;process.start(textTool,{"-layout",path,"-"});assert(process.waitForFinished(5000)&&process.exitCode()==0);return QString::fromUtf8(process.readAllStandardOutput());};
        const auto before=textOf(beforePath),after=textOf(afterPath);assert(before.count("HFLAG")==2&&before.count("DFLAG")==4&&before.count("FFLAG")==2);assert(after.count("HFLAG")==1&&after.count("DFLAG")==2&&after.count("FFLAG")==1);
        const auto sameLine=[&](const QString& marker,const QString& flag){for(const auto& line:after.split('\n'))if(line.contains(marker))return line.contains(flag);return false;};
        assert(sameLine("HEADER_B","HFLAG")&&!sameLine("HEADER_A","HFLAG")&&sameLine("FOOTER_A","FFLAG")&&!sameLine("FOOTER_B","FFLAG"));
        assert(sameLine("ROW_AFIRST","DFLAG")&&sameLine("ROW_ALAST","DFLAG")&&!sameLine("ROW_BFIRST","DFLAG")&&!sameLine("ROW_BLAST","DFLAG"));
    }
    auto printReadSource=source;printReadSource.replace("OnFormat =\"[Event Procedure]\"","OnFormat =\"[Event Procedure]\"\nOnPrint =\"[Event Procedure]\"");
    const auto printReadCode=code+QByteArray(R"VBA(Private Sub VisibilityHeader_Print(Cancel As Integer, PrintCount As Integer)
If Not Me!HeaderFlag.IsVisible And Me!grp="A" Then Cancel=True
End Sub
Private Sub VisibilityDetail_Print(Cancel As Integer, PrintCount As Integer)
If Not Me!DetailFlag.IsVisible And Me!id=1 Then Cancel=True
End Sub
Private Sub VisibilityFooter_Print(Cancel As Integer, PrintCount As Integer)
If Not Me!FooterFlag.IsVisible And Me!grp="B" Then Cancel=True
End Sub
)VBA");
    const auto printReadPath=output.filePath("format-print-visible.pdf");
    AccessFormPreview printRead("Grouped effective visibility",printReadSource,printReadCode,database,&window);assert(printRead.exportReportPdf(printReadPath)&&printRead.close());
    if(!textTool.isEmpty()) {QProcess process;process.start(textTool,{"-layout",printReadPath,"-"});assert(process.waitForFinished(5000)&&process.exitCode()==0);const auto contents=process.readAllStandardOutput();assert(!contents.contains("HEADER_A")&&!contents.contains("FOOTER_B")&&!contents.contains("ROW_BFIRST")&&contents.contains("HEADER_B")&&contents.contains("FOOTER_A")&&contents.contains("ROW_BLAST")&&contents.contains("ROW_AFIRST")&&contents.contains("ROW_ALAST"));}
    auto crossRead=printReadCode;crossRead.replace("Me!DetailFlag.IsVisible","Me!HeaderFlag.IsVisible");
    AccessFormPreview refusedRead("Grouped cross-band IsVisible refusal",printReadSource,crossRead,database,&window);assert(!refusedRead.exportReportPdf(output.filePath("refused-read.pdf"))&&refusedRead.close());
    auto bad=code;bad.replace("Me!HeaderFlag.Visible=", "Me!FooterFlag.Visible=");
    AccessFormPreview refused("Group cross-section visibility refusal",source,bad,database,&window);assert(!refused.exportReportPdf(output.filePath("refused.pdf"))&&refused.close());
    auto printSource=source,printCode=code;printSource.replace("OnFormat =","OnPrint =");printCode.replace("_Format(","_Print(");printCode.replace("FormatCount","PrintCount");
    AccessFormPreview printRefused("Group Print visibility refusal",printSource,printCode,database,&window);assert(!printRefused.exportReportPdf(output.filePath("refused-print.pdf"))&&printRefused.close());
    assert(sql.exec("SELECT count(*) FROM group_format_visibility_rows")&&sql.next()&&sql.value(0).toInt()==4);sql.finish();window.focusDatabaseWindow();
}

void testNativeBoundControlIsVisibleRead(MainWindow& window,QSqlDatabase database) {
    QSqlQuery sql(database);assert(sql.exec("CREATE TABLE bound_visible_rows(id INTEGER PRIMARY KEY,marker TEXT)"));assert(sql.exec("INSERT INTO bound_visible_rows VALUES(1,'ROW_KEEP'),(2,'ROW_DROP')"));sql.finish();
    const QByteArray source=R"REPORT(Begin Report
RecordSource ="SELECT id,marker FROM bound_visible_rows ORDER BY id"
Width =5000
Begin Section
Name ="VisibilityDetail"
Height =900
OnPrint ="[Event Procedure]"
Begin TextBox
Name ="Marker"
ControlSource ="marker"
Left =300
Top =150
Width =2400
Height =300
End
End
End)REPORT";
    const QByteArray code=R"VBA(Private Sub VisibilityDetail_Print(Cancel As Integer, PrintCount As Integer)
If Me!Marker.IsVisible And Me!Marker = "ROW_DROP" Then Cancel=True
End Sub
)VBA";
    QTemporaryDir output;assert(output.isValid());const auto pdf=output.filePath("bound-visible.pdf");
    AccessFormPreview report("Bound effective visibility",source,code,database,&window);assert(report.exportReportPdf(pdf)&&report.close());
    const auto textTool=QStandardPaths::findExecutable("pdftotext");if(!textTool.isEmpty()){QProcess process;process.start(textTool,{"-layout",pdf,"-"});assert(process.waitForFinished(5000)&&process.exitCode()==0);const auto contents=process.readAllStandardOutput();assert(contents.contains("ROW_KEEP")&&!contents.contains("ROW_DROP"));}
    assert(sql.exec("SELECT count(*) FROM bound_visible_rows")&&sql.next()&&sql.value(0).toInt()==2);sql.finish();window.focusDatabaseWindow();
}

void testNativeReportPrintIsVisibleAssignment(MainWindow& window,QSqlDatabase database) {
    QSqlQuery sql(database);assert(sql.exec("CREATE TABLE print_isvisible_rows(id INTEGER PRIMARY KEY,grp TEXT,marker TEXT)"));
    assert(sql.exec("INSERT INTO print_isvisible_rows VALUES(1,'A','ROW_FIRST'),(2,'A','ROW_DUP'),(3,'B','ROW_THIRD')"));sql.finish();
    const QByteArray source=R"REPORT(Begin Report
RecordSource ="SELECT id,grp,marker FROM print_isvisible_rows ORDER BY id"
Width =5000
Begin Section
Name ="VisibilityDetail"
Height =900
OnPrint ="[Event Procedure]"
Begin TextBox
Name ="DupText"
ControlSource ="grp"
HideDuplicates =-1
Left =150
Top =150
Width =600
Height =300
End
Begin TextBox
Name ="RowText"
ControlSource ="marker"
Left =900
Top =150
Width =2400
Height =300
End
Begin Label
Name ="MarkLabel"
Caption ="MARKFLAG"
Left =3500
Top =150
Width =1400
Height =300
End
End
End)REPORT";
    const QByteArray code=R"VBA(Option Explicit
Private Sub VisibilityDetail_Print(Cancel As Integer, PrintCount As Integer)
Me!MarkLabel.IsVisible=Me!DupText.IsVisible
If Me!MarkLabel.IsVisible And Me!RowText="ROW_DUP" Then Cancel=True
End Sub
)VBA";
    QTemporaryDir output;assert(output.isValid());const auto beforePath=output.filePath("before.pdf"),afterPath=output.filePath("after.pdf");
    auto baseline=source;baseline.replace("OnPrint =\"[Event Procedure]\"","OnPrint =\"\"");
    AccessFormPreview original("IsVisible assignment baseline",baseline,{},database,&window);assert(original.exportReportPdf(beforePath)&&original.close());
    AccessFormPreview report("IsVisible assignment actual",source,code,database,&window);assert(report.exportReportPdf(afterPath));
    assert(makePreviewFormObject(report)->objectItem("MarkLabel").object->member("Visible",{}).boolean);assert(report.close());
    const auto textTool=QStandardPaths::findExecutable("pdftotext");
    if(!textTool.isEmpty()) {
        const auto textOf=[&](const QString& path){QProcess process;process.start(textTool,{"-layout",path,"-"});assert(process.waitForFinished(5000)&&process.exitCode()==0);return QString::fromUtf8(process.readAllStandardOutput());};
        const auto before=textOf(beforePath),after=textOf(afterPath);assert(before.count("MARKFLAG")==3&&after.count("MARKFLAG")==2);
        const auto lineOf=[&](const QString& marker){for(const auto& line:after.split('\n'))if(line.contains(marker))return line;return QString{};};
        assert(lineOf("ROW_FIRST").contains("MARKFLAG")&&lineOf("ROW_THIRD").contains("MARKFLAG"));
        assert(!lineOf("ROW_DUP").isEmpty()&&!lineOf("ROW_DUP").contains("MARKFLAG"));
    }
    auto bad=code;bad.replace("Me!MarkLabel.IsVisible=", "Me!DupText.IsVisible=");
    AccessFormPreview refused("IsVisible bound write refused",source,bad,database,&window);assert(!refused.exportReportPdf(output.filePath("refused.pdf"))&&refused.close());
    auto formatSource=source,formatCode=code;formatSource.replace("OnPrint =","OnFormat =");formatCode.replace("_Print(","_Format(");formatCode.replace("PrintCount","FormatCount");
    AccessFormPreview refusedFormat("IsVisible Format write refused",formatSource,formatCode,database,&window);assert(!refusedFormat.exportReportPdf(output.filePath("refused-format.pdf"))&&refusedFormat.close());
    assert(sql.exec("SELECT count(*) FROM print_isvisible_rows")&&sql.next()&&sql.value(0).toInt()==3);sql.finish();window.focusDatabaseWindow();
}

void testNativeReportPrintIsVisibleAfterFormat(MainWindow& window,QSqlDatabase database) {
    QSqlQuery sql(database);assert(sql.exec("CREATE TABLE group_print_visible_rows(id INTEGER PRIMARY KEY,grp TEXT,marker TEXT,head TEXT,foot TEXT)"));
    assert(sql.exec("INSERT INTO group_print_visible_rows VALUES(1,'B','ROW_BFIRST','HEADER_B','FOOTER_BFIRST'),(2,'A','ROW_AFIRST','HEADER_A','FOOTER_AFIRST'),(3,'B','ROW_BLAST','HEADER_BLAST','FOOTER_B'),(4,'A','ROW_ALAST','HEADER_ALAST','FOOTER_A')"));sql.finish();
    const QByteArray source=R"REPORT(Begin Report
RecordSource ="SELECT id,grp,marker,head,foot FROM group_print_visible_rows ORDER BY id"
Width =5000
Begin BreakLevel
ControlSource ="grp"
SortOrder =0
GroupHeader =-1
GroupFooter =-1
GroupOn =0
GroupInterval =1
KeepTogether =0
End
Begin BreakHeader
Name ="VisibilityHeader"
BreakLevel =0
Height =900
OnFormat ="[Event Procedure]"
OnPrint ="[Event Procedure]"
Begin TextBox
Name ="HeaderText"
ControlSource ="head"
Left =150
Top =120
Width =2400
Height =300
End
Begin Label
Name ="HeaderSource"
Caption ="HSOURCE"
Left =2800
Top =120
Width =1000
Height =300
End
Begin Label
Name ="HeaderMirror"
Caption ="HMIRROR"
Left =3900
Top =120
Width =1000
Height =300
End
End
Begin Section
Name ="VisibilityDetail"
Height =900
OnFormat ="[Event Procedure]"
OnPrint ="[Event Procedure]"
Begin TextBox
Name ="RowText"
ControlSource ="marker"
Left =300
Top =150
Width =2400
Height =300
End
Begin Label
Name ="DetailSource"
Caption ="DSOURCE"
Left =2800
Top =150
Width =1000
Height =300
End
Begin Label
Name ="DetailMirror"
Caption ="DMIRROR"
Left =3900
Top =150
Width =1000
Height =300
End
End
Begin BreakFooter
Name ="VisibilityFooter"
BreakLevel =0
Height =900
OnFormat ="[Event Procedure]"
OnPrint ="[Event Procedure]"
Begin TextBox
Name ="FooterText"
ControlSource ="foot"
Left =450
Top =180
Width =2200
Height =300
End
Begin Label
Name ="FooterSource"
Caption ="FSOURCE"
Left =2800
Top =180
Width =1000
Height =300
End
Begin Label
Name ="FooterMirror"
Caption ="FMIRROR"
Left =3900
Top =180
Width =1000
Height =300
End
End
End)REPORT";
    const QByteArray code=R"VBA(Option Explicit
Private Sub VisibilityHeader_Format(Cancel As Integer, FormatCount As Integer)
Me!HeaderSource.Visible=(Me!grp="B")
If Me!HeaderSource.Visible<>(Me!grp="B") Then Cancel=True
End Sub
Private Sub VisibilityHeader_Print(Cancel As Integer, PrintCount As Integer)
Me!HeaderMirror.IsVisible=Me!HeaderSource.IsVisible
If Me!HeaderSource.Visible<>Me!HeaderSource.IsVisible Then Cancel=True
If Not Me!HeaderMirror.Visible Then Cancel=True
If Me!HeaderMirror.IsVisible And Me!grp="A" Then Cancel=True
End Sub
Private Sub VisibilityDetail_Format(Cancel As Integer, FormatCount As Integer)
Me!DetailSource.Visible=(Me!grp="A")
If Me!DetailSource.Visible<>(Me!grp="A") Then Cancel=True
End Sub
Private Sub VisibilityDetail_Print(Cancel As Integer, PrintCount As Integer)
Me!DetailMirror.IsVisible=Me!DetailSource.IsVisible
If Me!DetailSource.Visible<>Me!DetailSource.IsVisible Then Cancel=True
If Not Me!DetailMirror.Visible Then Cancel=True
If Me!DetailMirror.IsVisible And Me!grp="B" Then Cancel=True
End Sub
Private Sub VisibilityFooter_Format(Cancel As Integer, FormatCount As Integer)
Me!FooterSource.Visible=(Me!grp="A")
If Me!FooterSource.Visible<>(Me!grp="A") Then Cancel=True
End Sub
Private Sub VisibilityFooter_Print(Cancel As Integer, PrintCount As Integer)
Me!FooterMirror.IsVisible=Me!FooterSource.IsVisible
If Me!FooterSource.Visible<>Me!FooterSource.IsVisible Then Cancel=True
If Not Me!FooterMirror.Visible Then Cancel=True
If Me!FooterMirror.IsVisible And Me!grp="B" Then Cancel=True
End Sub
)VBA";
    QTemporaryDir output;assert(output.isValid());const auto pdf=output.filePath("group-isvisible-write.pdf");
    AccessFormPreview report("Grouped Print visibility actual",source,code,database,&window);assert(report.exportReportPdf(pdf));
    auto root=makePreviewFormObject(report);for(const auto* name:{"HeaderSource","HeaderMirror","DetailSource","DetailMirror","FooterSource","FooterMirror"})assert(root->objectItem(name).object->member("Visible",{}).boolean);assert(report.close());
    const auto textTool=QStandardPaths::findExecutable("pdftotext");
    if(!textTool.isEmpty()){
        QProcess process;process.start(textTool,{"-layout",pdf,"-"});assert(process.waitForFinished(5000)&&process.exitCode()==0);const auto contents=QString::fromUtf8(process.readAllStandardOutput());
        const auto lineOf=[&](const QString& marker){for(const auto& line:contents.split('\n'))if(line.contains(marker))return line;return QString{};};
        for(const auto* name:{"HEADER_A","HEADER_B","ROW_AFIRST","ROW_ALAST","ROW_BFIRST","ROW_BLAST","FOOTER_A","FOOTER_B"})assert(!lineOf(name).isEmpty());
        assert(contents.count("HSOURCE")==1&&contents.count("HMIRROR")==1&&contents.count("DSOURCE")==2&&contents.count("DMIRROR")==2&&contents.count("FSOURCE")==1&&contents.count("FMIRROR")==1);
        assert(lineOf("HEADER_B").contains("HMIRROR")&&!lineOf("HEADER_A").contains("HMIRROR")&&lineOf("ROW_AFIRST").contains("DMIRROR")&&!lineOf("ROW_BFIRST").contains("DMIRROR")&&lineOf("FOOTER_A").contains("FMIRROR")&&!lineOf("FOOTER_B").contains("FMIRROR"));
    }
    auto cross=code;cross.replace("Me!HeaderMirror.IsVisible=", "Me!FooterMirror.IsVisible=");
    AccessFormPreview crossRefused("Grouped cross-band IsVisible write refusal",source,cross,database,&window);assert(!crossRefused.exportReportPdf(output.filePath("cross.pdf"))&&crossRefused.close());
    auto crossPropertyRead=code;crossPropertyRead.replace("Me!HeaderSource.Visible<>Me!HeaderSource.IsVisible","Me!FooterSource.Visible<>Me!HeaderSource.IsVisible");
    AccessFormPreview refusedProperty("Grouped cross-band Visible read refusal",source,crossPropertyRead,database,&window);assert(!refusedProperty.exportReportPdf(output.filePath("cross-visible-read.pdf"))&&refusedProperty.close());
    auto overlap=code;overlap.replace("Me!HeaderMirror.IsVisible=", "Me!HeaderSource.IsVisible=");
    AccessFormPreview overlapRefused("Grouped overlapping visibility refusal",source,overlap,database,&window);assert(!overlapRefused.exportReportPdf(output.filePath("overlap.pdf"))&&overlapRefused.close());
    assert(sql.exec("SELECT count(*) FROM group_print_visible_rows")&&sql.next()&&sql.value(0).toInt()==4);sql.finish();
    const QByteArray detailSource=R"REPORT(Begin Report
RecordSource ="SELECT id,marker FROM group_print_visible_rows ORDER BY id"
Width =5000
Begin Section
Name ="VisibilityDetail"
Height =900
OnFormat ="[Event Procedure]"
OnPrint ="[Event Procedure]"
Begin TextBox
Name ="RowText"
ControlSource ="marker"
Left =300
Top =150
Width =2400
Height =300
End
Begin Label
Name ="SourceMark"
Caption ="SRCFLAG"
Left =2800
Top =150
Width =1000
Height =300
End
Begin Label
Name ="MirrorMark"
Caption ="MIRFLAG"
Left =3900
Top =150
Width =1000
Height =300
End
End
End)REPORT";
    const QByteArray detailCode=R"VBA(Private Sub VisibilityDetail_Format(Cancel As Integer, FormatCount As Integer)
Me!SourceMark.Visible=(Me!id=1)
End Sub
Private Sub VisibilityDetail_Print(Cancel As Integer, PrintCount As Integer)
Me!MirrorMark.IsVisible=Me!SourceMark.IsVisible
End Sub
)VBA";
    const auto detailPdf=output.filePath("detail-isvisible-write.pdf");AccessFormPreview detail("Detail Print visibility actual",detailSource,detailCode,database,&window);assert(detail.exportReportPdf(detailPdf)&&detail.close());
    if(!textTool.isEmpty()){QProcess process;process.start(textTool,{"-layout",detailPdf,"-"});assert(process.waitForFinished(5000)&&process.exitCode()==0);const auto contents=process.readAllStandardOutput();assert(contents.count("SRCFLAG")==1&&contents.count("MIRFLAG")==1&&contents.contains("ROW_BFIRST")&&contents.contains("ROW_AFIRST")&&contents.contains("ROW_BLAST")&&contents.contains("ROW_ALAST"));}
    window.focusDatabaseWindow();
}

void testNativeMacroContinuations(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;QSqlQuery sql(db);assert(sql.exec("CREATE TABLE macro_continuation_gate(id INTEGER PRIMARY KEY,n INTEGER)"));assert(sql.exec("INSERT INTO macro_continuation_gate VALUES(1,0)"));assert(sql.exec("CREATE TABLE macro_continuation_audit(n INTEGER)"));
    sql.prepare("INSERT INTO _la_objects VALUES('module','MacroContinuationCode',?)");sql.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"vba","Public Function MacroContinuationGate() As Boolean\nCurrentDb.Execute \"UPDATE macro_continuation_gate SET n=n+1 WHERE id=1\"\nMacroContinuationGate=(DLookup(\"n\",\"macro_continuation_gate\",\"id=1\") Mod 2)=1\nEnd Function"}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();
    QTimer::singleShot(0,&window,[&] {auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-macro-designer");editor->findChild<QLineEdit*>("native-macro-name")->setText("ContinuationEditor");auto* rows=editor->findChild<QTableWidget*>("native-macro-actions");assert(rows);rows->item(0,1)->setText("INSERT INTO macro_continuation_audit VALUES(11)");rows->item(0,4)->setText("MacroContinuationGate()");editor->findChild<QPushButton*>("native-macro-add")->click();rows->item(1,1)->setText("INSERT INTO macro_continuation_audit VALUES(22)");rows->item(1,4)->setText("...");editor->findChild<QPushButton*>("native-macro-add")->click();rows->item(2,1)->setText("INSERT INTO macro_continuation_audit VALUES(33)");editor->findChild<QPushButton*>("native-macro-save")->click();assert(!editor->isWindowModified());});action(window,"+ Makro")->trigger();
    assert(sql.exec("SELECT definition FROM _la_objects WHERE kind='macro' AND name='ContinuationEditor'") && sql.next());assert(QJsonDocument::fromJson(sql.value(0).toByteArray()).object().value("actions").toArray()[1].toObject().value("condition").toString()=="...");sql.finish();
    const auto reset=[&](int value=0) {assert(sql.exec("DELETE FROM macro_continuation_audit"));assert(sql.exec("UPDATE macro_continuation_gate SET n="+QString::number(value)));};const auto count=[&](int value) {QSqlQuery query(db);assert(query.exec("SELECT COUNT(*) FROM macro_continuation_audit WHERE n="+QString::number(value)) && query.next());return query.value(0).toInt();};const auto gate=[&] {QSqlQuery query(db);assert(query.exec("SELECT n FROM macro_continuation_gate WHERE id=1") && query.next());return query.value(0).toInt();};
    linaccess::NativeStandardModuleHost host(&window,db,[] {});auto commands=host.applicationObject()->member("DoCmd",{}).object;commands->member("RunMacro",{VbaValue::string("ContinuationEditor"),VbaValue::integer(2)});assert(gate()==2 && count(11)==1 && count(22)==1 && count(33)==2);
    const QByteArray source=R"FORM(Begin Form
RecordSource ="macro_continuation_gate"
Width =1800
Begin Section
Height =500
Begin TextBox
Name ="Value"
ControlSource ="n"
Width =1500
Height =300
End
End
End)FORM";
    reset();AccessFormPreview form("MacroContinuationForm",source,{},db,&window);form.show();QApplication::processEvents();auto bound=makePreviewApplicationObject(form)->member("DoCmd",{}).object;bound->member("RunMacro",{VbaValue::string("ContinuationEditor"),VbaValue::integer(2)});assert(gate()==2 && count(11)==1 && count(22)==1 && count(33)==2);assert(form.close());
    const auto actionDefinition=[](const QString& name,const QString& argument,const QString& condition=QString{}) {QJsonObject result{{"action",name},{"arguments",QJsonArray{argument}}};if(!condition.isEmpty()) result.insert("condition",condition);return result;};
    linaccess::storeNativeMacro(db,"ContinuationChild",{{"version",1},{"actions",QJsonArray{actionDefinition("RunSQL","INSERT INTO macro_continuation_audit VALUES(99)","False"),actionDefinition("RunSQL","INSERT INTO macro_continuation_audit VALUES(44)")}}});linaccess::storeNativeMacro(db,"ContinuationParent",{{"version",1},{"actions",QJsonArray{actionDefinition("RunMacro","ContinuationChild","MacroContinuationGate()"),actionDefinition("RunSQL","INSERT INTO macro_continuation_audit VALUES(55)","..."),actionDefinition("RunSQL","INSERT INTO macro_continuation_audit VALUES(66)")}}});reset();commands->member("RunMacro",{VbaValue::string("ContinuationParent")});assert(gate()==1 && count(44)==1 && count(55)==1 && count(66)==1 && count(99)==0);reset(1);commands->member("RunMacro",{VbaValue::string("ContinuationParent")});assert(gate()==2 && count(44)==0 && count(55)==0 && count(66)==1);
    const auto raw=[&](const QString& name,const QJsonObject& definition) {sql.prepare("INSERT INTO _la_objects VALUES('macro',?,?)");sql.addBindValue(name);sql.addBindValue(QJsonDocument(definition).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();};raw("ContinuationOrphan",{{"version",1},{"actions",QJsonArray{actionDefinition("RunSQL","INSERT INTO macro_continuation_audit VALUES(77)"),actionDefinition("RunSQL","INSERT INTO macro_continuation_audit VALUES(88)","...")}}});raw("ContinuationOtherGroup",{{"version",2},{"groups",QJsonArray{QJsonObject{{"name","First"},{"actions",QJsonArray{actionDefinition("RunSQL","INSERT INTO macro_continuation_audit VALUES(77)")}}},QJsonObject{{"name","Broken"},{"actions",QJsonArray{actionDefinition("RunSQL","INSERT INTO macro_continuation_audit VALUES(88)","...")}}}}}});reset();for(const auto* name:{"ContinuationOrphan","ContinuationOtherGroup"}) {int error=0;try {commands->member("RunMacro",{VbaValue::string(name)});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==3251 && gate()==0 && count(77)==0 && count(88)==0);}commands->member("RunMacro",{VbaValue::string("ContinuationEditor")});assert(gate()==1 && count(11)==1 && count(22)==1 && count(33)==1);assert(sql.exec("DELETE FROM _la_objects WHERE kind='module' AND name='MacroContinuationCode'"));
}

void testNativeSqlObjectProperties(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;QSqlQuery sql(db);assert(sql.exec("CREATE TABLE sql_property_rows(id INTEGER PRIMARY KEY,n INTEGER,hidden TEXT)"));assert(sql.exec("INSERT INTO sql_property_rows VALUES(1,10,'initial'),(2,20,NULL),(3,30,NULL)"));
    const QByteArray source=R"FORM(Begin Form
Caption ="Property header"
RecordSource ="sql_property_rows"
Width =3600
Begin Section
Height =1400
Begin TextBox
Name ="Value"
ControlSource ="n"
Width =1500
Height =300
End
Begin TextBox
Name ="dot.name"
Top =350
Width =1500
Height =300
End
Begin Label
Name ="Label Caption"
Caption ="Label's caption"
Top =700
Width =3000
Height =300
End
Begin ComboBox
Name ="Choice"
RowSource ="SELECT id,n FROM sql_property_rows ORDER BY id"
ColumnCount =2
BoundColumn =1
Top =1050
Width =1800
Height =300
End
End
End)FORM";
    AccessFormPreview form("SQL Property Form",source,{},db,&window);form.show();QApplication::processEvents();auto root=makePreviewFormObject(form);root->assign("Tag",VbaValue::string("form's tag"));auto control=root->objectItem("Value").object;control->assign("Tag",VbaValue::string("control tag"));root->objectItem("dot.name").object->assign("Tag",VbaValue::string("dotted tag"));linaccess::AccessQueryModel model;
    model.execute(db,"SELECT Forms![SQL Property Form].Caption AS title, Forms![SQL Property Form].Visible AS shown, Forms![SQL Property Form].Tag AS tag, Forms![SQL Property Form]!Value.Tag AS control_tag, Formulare![SQL Property Form]![dot.name].Tag AS dotted, Forms![SQL Property Form]![Label Caption].Caption AS label, Forms![SQL Property Form]!Choice.ListCount AS choices, Forms![SQL Property Form].OpenArgs AS args");assert(model.rowCount()==1 && model.columnCount()==8 && model.data(model.index(0,0)).toString()=="Property header" && model.data(model.index(0,1)).toInt()==-1 && model.data(model.index(0,2)).toString()=="form's tag" && model.data(model.index(0,3)).toString()=="control tag" && model.data(model.index(0,4)).toString()=="dotted tag" && model.data(model.index(0,5)).toString()=="Label's caption" && model.data(model.index(0,6)).toInt()==3 && model.data(model.index(0,7)).isNull());assert(!root->member("Dirty",{}).boolean);
    control->assign("Value",VbaValue::integer(42));root->objectItem("hidden").object->assign("Value",VbaValue::string("draft hidden"));model.execute(db,"SELECT Forms![SQL Property Form].Dirty AS dirty, Forms![SQL Property Form].CurrentRecord AS current_row, Forms![SQL Property Form]!Value.OldValue AS previous, Forms![SQL Property Form]!Value.Value AS current_value, Forms![SQL Property Form]!hidden AS hidden_value, Forms![SQL Property Form]!hidden.Name AS field_name");assert(model.data(model.index(0,0)).toInt()==-1 && model.data(model.index(0,1)).toInt()==1 && model.data(model.index(0,2)).toInt()==10 && model.data(model.index(0,3)).toInt()==42 && model.data(model.index(0,4)).toString()=="draft hidden" && model.data(model.index(0,5)).toString()=="hidden");assert(sql.exec("SELECT n,hidden FROM sql_property_rows WHERE id=1") && sql.next() && sql.value(0).toInt()==10 && sql.value(1).toString()=="initial");sql.finish();
    const auto reject=[&](const QString& statement,int expected) {int number=0;try {model.execute(db,statement);}catch(const linaccess::VbaRuntimeError& error) {number=error.number;}if(number!=expected) qFatal("SQL property expected=%d actual=%d",expected,number);};reject("SELECT Forms![SQL Property Form].Undo",438);reject("SELECT Forms![SQL Property Form]!Value.Undo",438);reject("SELECT Forms![SQL Property Form]!Value.Parent",438);assert(root->member("Dirty",{}).boolean && control->scalarValue().number==42);
    assert(sql.exec("CREATE VIEW live_sql_property_view AS "+linaccess::compileAccessQuery("SELECT Forms![SQL Property Form].Caption AS title, Forms![SQL Property Form]!Value.Tag AS tag").sql));root->assign("Caption",VbaValue::string("Changed property header"));control->assign("Tag",VbaValue::string("changed tag"));model.execute(db,"SELECT title,tag FROM live_sql_property_view");assert(model.data(model.index(0,0)).toString()=="Changed property header" && model.data(model.index(0,1)).toString()=="changed tag");
    {auto other=QSqlDatabase::addDatabase("QSQLITE","foreign-sql-properties");other.setDatabaseName(":memory:");assert(other.open());QSqlQuery otherSql(other);assert(otherSql.exec("CREATE TABLE sql_property_rows(id INTEGER PRIMARY KEY,n INTEGER,hidden TEXT)"));assert(otherSql.exec("INSERT INTO sql_property_rows VALUES(1,99,NULL)"));auto foreignSource=source;foreignSource.replace("Property header","Foreign property header");AccessFormPreview otherForm("SQL Property Form",foreignSource,{},other);linaccess::AccessQueryModel otherModel;otherModel.execute(other,"SELECT Forms![SQL Property Form].Caption AS title");assert(otherModel.data(otherModel.index(0,0)).toString()=="Foreign property header");model.execute(db,"SELECT Forms![SQL Property Form].Caption AS title");assert(model.data(model.index(0,0)).toString()=="Changed property header");assert(otherForm.close());}QSqlDatabase::removeDatabase("foreign-sql-properties");
    {AccessFormPreview duplicate("SQL Property Form",source,{},db,&window);reject("SELECT Forms![SQL Property Form].Caption",5);reject("SELECT Forms![SQL Property Form]!Value",5);assert(duplicate.close());}model.execute(db,"SELECT Forms![SQL Property Form]!Value AS current_value");assert(model.data(model.index(0,0)).toInt()==42);
    const QByteArray reportSource=R"FORM(Begin Report
Caption ="Report property header"
RecordSource ="sql_property_rows"
Width =1800
Begin Section
Height =500
Begin TextBox
Name ="Value"
ControlSource ="n"
Width =1500
Height =300
End
End
End)FORM";AccessFormPreview report("SQL Property Report",reportSource,{},db,&window);model.execute(db,"SELECT Berichte![SQL Property Report].Caption AS title, Reports![SQL Property Report]!Value.Name AS control_name");assert(model.data(model.index(0,0)).toString()=="Report property header" && model.data(model.index(0,1)).toString()=="Value");assert(report.close());reject("SELECT Reports![SQL Property Report].Caption",2451);root->member("Undo",{});assert(form.close());reject("SELECT Forms![SQL Property Form].Caption",2450);
}

void testNativeModuleDebugger(MainWindow& window,QSqlDatabase db) {
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE debugger_audit(n INTEGER)"));
    const QString code=R"VBA(Public Sub DebugEntry()
Dim n As Long
Dim a(0 To 299) As Long
Dim text As String
n=1
a(299)=9
text=String(600,"x")
DebugChild n
CurrentDb.Execute "INSERT INTO debugger_audit VALUES(" & n & ")"
n=1/0
CurrentDb.Execute "INSERT INTO debugger_audit VALUES(99)"
End Sub
Private Sub DebugChild(ByRef n As Long)
n=n+2
End Sub)VBA";
    const auto audit=[&] {QSqlQuery query(db);assert(query.exec("SELECT n FROM debugger_audit ORDER BY rowid"));QList<int> values;while(query.next()) values.append(query.value(0).toInt());return values;};
    QTimer::singleShot(0,&window,[&] {auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-module-editor");editor->findChild<QLineEdit*>("native-module-name")->setText("NativeDebuggerProbe");auto* source=editor->findChild<QPlainTextEdit*>("native-module-source");source->setPlainText(code);QApplication::setActiveWindow(editor);source->setFocus();QApplication::processEvents();QTest::keyClick(source,Qt::Key_S,Qt::ControlModifier);QApplication::processEvents();assert(!editor->isWindowModified());
        const auto mark=[&] {source->setTextCursor(QTextCursor(source->document()->findBlockByNumber(7)));source->setFocus();QApplication::processEvents();QTest::keyClick(source,Qt::Key_F9);QApplication::processEvents();};mark();assert(editor->findChild<QLabel*>("native-module-breakpoint-status")->text().contains("gesetzt") && !editor->isWindowModified());
        const auto local=[&](QDialog* debugger,const QString& name) {auto* values=debugger->findChild<QTreeWidget*>("native-debugger-locals");assert(values);const auto found=values->findItems(name,Qt::MatchExactly,0);assert(found.size()==1);return found.front();};const auto openValue=[&](QDialog* debugger,QTreeWidgetItem* item) {auto* values=debugger->findChild<QTreeWidget*>("native-debugger-locals");values->doItemsLayout();values->scrollToItem(item);values->setCurrentItem(item);const auto rectangle=values->visualItemRect(item);assert(rectangle.isValid());QTest::mouseClick(values->viewport(),Qt::LeftButton,Qt::NoModifier,rectangle.center());QTest::mouseDClick(values->viewport(),Qt::LeftButton,Qt::NoModifier,rectangle.center());};
        int stage=0;bool inspecting=false;QTimer probe;probe.setInterval(1);QObject::connect(&probe,&QTimer::timeout,&window,[&] {if(inspecting) return;auto* debugger=qobject_cast<QDialog*>(QApplication::activeModalWidget());if(!debugger || debugger->objectName()!="native-module-debugger") return;auto* into=debugger->findChild<QPushButton*>("native-debugger-step-into");auto* skip=debugger->findChild<QPushButton*>("native-debugger-skip-error");if(!into->isEnabled() && !skip->isEnabled()) return;auto* stack=debugger->findChild<QTreeWidget*>("native-debugger-stack");assert(stack);
            if(stage==0) {assert(stack->topLevelItemCount()==1 && stack->topLevelItem(0)->text(1)=="8" && local(debugger,"n")->text(3)=="1" && audit().isEmpty() && !source->isEnabled());assert(!window.close() && db.isOpen());inspecting=true;bool textRead=false;QTimer textProbe;textProbe.setInterval(1);QObject::connect(&textProbe,&QTimer::timeout,&window,[&] {auto* inspector=qobject_cast<QDialog*>(QApplication::activeModalWidget());if(!inspector || inspector->objectName()!="native-debugger-value-inspector") return;assert(inspector->findChild<QPlainTextEdit*>("native-debugger-inspector-text")->toPlainText()==QString(600,'x'));textRead=true;inspector->accept();});textProbe.start();openValue(debugger,local(debugger,"text"));textProbe.stop();assert(textRead);bool arrayRead=false;QTimer arrayProbe;arrayProbe.setInterval(1);QObject::connect(&arrayProbe,&QTimer::timeout,&window,[&] {auto* inspector=qobject_cast<QDialog*>(QApplication::activeModalWidget());if(!inspector || inspector->objectName()!="native-debugger-value-inspector") return;auto* next=inspector->findChild<QPushButton*>("native-debugger-array-next");next->click();next->click();auto* items=inspector->findChild<QTreeWidget*>("native-debugger-array-items");assert(items->topLevelItemCount()==44 && items->topLevelItem(43)->text(0)=="#299" && items->topLevelItem(43)->text(2)=="9");arrayRead=true;inspector->accept();});arrayProbe.start();openValue(debugger,local(debugger,"a"));arrayProbe.stop();assert(arrayRead);inspecting=false;stage=1;into->click();}
            else if(stage==1) {assert(stack->topLevelItemCount()==2 && stack->topLevelItem(0)->text(0).endsWith(".DebugChild") && local(debugger,"n")->text(3)=="1");stage=2;debugger->findChild<QPushButton*>("native-debugger-step-out")->click();}
            else if(stage==2) {assert(stack->topLevelItemCount()==1 && stack->topLevelItem(0)->text(1)=="9" && local(debugger,"n")->text(3)=="3");stage=3;debugger->findChild<QPushButton*>("native-debugger-step-over")->click();}
            else if(stage==3) {assert(stack->topLevelItem(0)->text(1)=="10" && audit()==QList<int>({3}));stage=4;debugger->findChild<QPushButton*>("native-debugger-continue")->click();}
            else if(stage==4) {assert(skip->isEnabled() && debugger->findChild<QLabel*>("native-debugger-status")->text().contains("11") && local(debugger,"n")->text(3)=="3");stage=5;skip->click();}
            else {assert(stage==5 && stack->topLevelItem(0)->text(1)=="11" && local(debugger,"err")->child(0)->text(3)=="11" && audit()==QList<int>({3}));stage=6;debugger->findChild<QPushButton*>("native-debugger-continue")->click();}
        });probe.start();editor->findChild<QPushButton*>("native-module-run")->click();probe.stop();assert(stage==6 && audit()==QList<int>({3,99}) && !editor->isWindowModified() && source->isEnabled());auto* result=editor->findChild<QTextBrowser*>("native-module-result");assert(result->toPlainText().startsWith("Prozedur ausgeführt."));
        assert(sql.exec("DELETE FROM debugger_audit"));bool aborted=false;QTimer abortProbe;abortProbe.setInterval(1);QObject::connect(&abortProbe,&QTimer::timeout,&window,[&] {auto* debugger=qobject_cast<QDialog*>(QApplication::activeModalWidget());if(debugger && debugger->objectName()=="native-module-debugger" && debugger->findChild<QPushButton*>("native-debugger-continue")->isEnabled()) {aborted=true;debugger->findChild<QPushButton*>("native-debugger-stop")->click();}});abortProbe.start();editor->findChild<QPushButton*>("native-module-run")->click();abortProbe.stop();assert(aborted && audit().isEmpty() && result->toPlainText().contains("im Debugger beendet"));mark();if(!editor->findChild<QLabel*>("native-module-breakpoint-status")->text().contains("entfernt")) qFatal("Debugger F9 after stop: status=%s focus=%d active=%d enabled=%d",qPrintable(editor->findChild<QLabel*>("native-module-breakpoint-status")->text()),source->hasFocus(),editor->isActiveWindow(),source->isEnabled());
        int errors=0;QTimer errorProbe;errorProbe.setInterval(1);QObject::connect(&errorProbe,&QTimer::timeout,&window,[&] {auto* debugger=editor->findChild<QDialog*>("native-module-debugger");if(!debugger || !debugger->isVisible()) return;auto* skip=debugger->findChild<QPushButton*>("native-debugger-skip-error");auto* resume=debugger->findChild<QPushButton*>("native-debugger-continue");if(skip->isEnabled()) {++errors;resume->click();}else if(resume->isEnabled()) resume->click();else if(debugger->findChild<QPushButton*>("native-debugger-close")->isEnabled()) {assert(!debugger->findChild<QTreeWidget*>("native-debugger-stack")->isEnabled() && !debugger->findChild<QTreeWidget*>("native-debugger-locals")->isEnabled());debugger->findChild<QPushButton*>("native-debugger-close")->click();}});errorProbe.start();editor->findChild<QPushButton*>("native-module-run")->click();errorProbe.stop();assert(errors==1 && audit()==QList<int>({3}) && result->toPlainText().contains("Fehler 11"));
        auto fixed=code;fixed.replace("n=1/0","n=4");source->setPlainText(fixed);source->setFocus();QApplication::processEvents();QTest::keyClick(source,Qt::Key_S,Qt::ControlModifier);QApplication::processEvents();assert(!editor->isWindowModified());assert(sql.exec("DELETE FROM debugger_audit"));editor->findChild<QPushButton*>("native-module-run")->click();assert(audit()==QList<int>({3,99}) && result->toPlainText().startsWith("Prozedur ausgeführt."));editor->reject();
    });action(window,"+ Modul")->trigger();
}

void testNativeCapabilityReport(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    clearExecutionObservations(db);QSqlQuery query(db);assert(query.exec("CREATE TABLE capability_audit(n INTEGER)"));
    const QByteArray source="Public Sub CapabilityRoot()\nCapabilityChild\nEnd Sub\nPrivate Sub CapabilityChild()\nCurrentDb.Execute \"INSERT INTO capability_audit VALUES(7)\"\nEnd Sub\nPublic Sub CapabilityFailure()\nDim n As Long\nn=1/0\nEnd Sub\nPublic Sub CapabilityNeverRun()\nCurrentDb.Execute \"INSERT INTO capability_audit VALUES(99)\"\nEnd Sub";
    const auto save=[&](QByteArray bytes) {query.prepare("INSERT OR REPLACE INTO _la_objects VALUES('module','CapabilityProbe',?)");query.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"vba",QString::fromUtf8(bytes)}}).toJson(QJsonDocument::Compact));assert(query.exec());query.finish();};save(source);
    const auto find=[&](const QJsonObject& report) {for(const auto& value:report["artifacts"].toArray()) {const auto item=value.toObject();if(item["origin"]=="native" && item["name"]=="CapabilityProbe") return item;}assert(false);return QJsonObject{};};
    auto item=find(projectCapabilityReport(db));assert(item["procedures"].toArray().size()==4 && executionObservations(db).isEmpty());for(const auto& value:item["procedures"].toArray()) assert(value.toObject()["execution"]=="not_observed");
    assert(query.exec("SELECT COUNT(*) FROM capability_audit") && query.next() && query.value(0).toInt()==0);query.finish();
    NativeStandardModuleHost host(&window,db,[] {});assert(executeVbaProcedure(source.toStdString(),"CapabilityRoot",host).status==VbaExecutionStatus::Completed);assert(executeVbaProcedure(source.toStdString(),"CapabilityFailure",host).errorNumber==11);
    item=find(projectCapabilityReport(db));bool root=false,child=false,failure=false,never=false;for(const auto& value:item["procedures"].toArray()) {const auto entry=value.toObject();const auto name=entry["name"].toString();if(name=="CapabilityRoot") root=entry["last_source_result"]=="completed";if(name=="CapabilityChild") child=entry["last_source_result"]=="completed";if(name=="CapabilityFailure") failure=entry["last_source_result"]=="error" && entry["observations"].toArray().last().toObject()["error"].toInt()==11;if(name=="CapabilityNeverRun") never=entry["execution"]=="not_observed";}assert(root && child && failure && never);
    assert(query.exec("SELECT n FROM capability_audit") && query.next() && query.value(0).toInt()==7 && !query.next());query.finish();
    save(source+"\n'changed revision");item=find(projectCapabilityReport(db));for(const auto& value:item["procedures"].toArray()) assert(value.toObject()["execution"]=="not_observed");
    const auto encoded=QJsonDocument(projectCapabilityReport(db)).toJson();assert(!encoded.contains("INSERT INTO capability_audit") && !encoded.contains("n=1/0"));
    QTimer::singleShot(0,&window,[&] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="project-capability-report" && dialog->findChild<QTreeWidget*>("project-capability-items")->topLevelItemCount()>0);dialog->reject();});window.findChild<QAction*>("project-capabilities")->trigger();
    assert(query.exec("INSERT INTO _la_objects VALUES('module','CapabilityBroken','{}')"));const auto unavailableTypes=projectCapabilityReport(db);assert(unavailableTypes["enum_type_environment"]=="unavailable" && unavailableTypes["enum_type_environment_error"]==3251);bool invalid=false;for(const auto& value:unavailableTypes["artifacts"].toArray()) {const auto entry=value.toObject();if(entry["name"]=="CapabilityBroken") invalid=entry["capability"]=="invalid_definition";}assert(invalid);assert(query.exec("DELETE FROM _la_objects WHERE kind='module' AND name='CapabilityBroken'"));query.finish();
    query.prepare("INSERT INTO _la_objects VALUES('module','CapabilityBadEnum',?)");query.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"vba","Public Enum Double\nFirst=1\nEnd Enum\nSub BadEnum()\nMsgBox \"unreached\"\nEnd Sub"}}).toJson(QJsonDocument::Compact));assert(query.exec());query.finish();
    const auto badEnumReport=projectCapabilityReport(db);assert(badEnumReport["enum_type_environment_error"]==5);bool rejectedEnum=false;
    for(const auto& value:badEnumReport["artifacts"].toArray()) {const auto item=value.toObject();if(item["name"]!="CapabilityBadEnum") continue;for(const auto& value:item["procedures"].toArray()) if(value.toObject()["name"]=="BadEnum") rejectedEnum=value.toObject()["validation_error"]==5;}
    assert(rejectedEnum && query.exec("DELETE FROM _la_objects WHERE kind='module' AND name='CapabilityBadEnum'"));query.finish();
    QSqlQuery rollback(db);assert(rollback.exec("SAVEPOINT capability_observations"));assert(executeVbaProcedure(source.toStdString(),"CapabilityRoot",host).status==VbaExecutionStatus::Completed);assert(rollback.exec("ROLLBACK TO capability_observations") && rollback.exec("RELEASE capability_observations"));assert(!executionObservations(db).isEmpty());
    const QString select="SELECT n FROM capability_audit";query.prepare("INSERT INTO _la_objects VALUES('query','CapabilityQuery',?)");query.addBindValue(QJsonDocument(QJsonObject{{"sql",select}}).toJson(QJsonDocument::Compact));assert(query.exec());query.finish();assert(executeAccessQueryPlan(db,compileAccessQuery(select),{}).rows.size()==1);
    const QString missing="SELECT missing_column FROM capability_audit";query.prepare("INSERT INTO _la_objects VALUES('query','CapabilityMissingQuery',?)");query.addBindValue(QJsonDocument(QJsonObject{{"sql",missing}}).toJson(QJsonDocument::Compact));assert(query.exec());query.finish();bool failedQuery=false;try {(void)executeAccessQueryPlan(db,compileAccessQuery(missing),{});}catch(const VbaRuntimeError&) {failedQuery=true;}assert(failedQuery);
    storeNativeMacro(db,"CapabilityMacro",{{"version",1},{"actions",QJsonArray{QJsonObject{{"action","RunSQL"},{"arguments",QJsonArray{"INSERT INTO capability_audit VALUES(8)"}}},QJsonObject{{"action","StopMacro"},{"arguments",QJsonArray{}}}}}});host.applicationObject()->member("DoCmd",{}).object->member("RunMacro",{VbaValue::string("CapabilityMacro")});
    bool observedSelect=false,observedFailure=false,observedMacro=false;for(const auto& value:projectCapabilityReport(db)["artifacts"].toArray()) {const auto entry=value.toObject();if(entry["origin"]!="native") continue;if(entry["name"]=="CapabilityQuery") observedSelect=entry["last_source_result"]=="completed";if(entry["name"]=="CapabilityMissingQuery") observedFailure=entry["last_source_result"]=="error";if(entry["name"]=="CapabilityMacro") observedMacro=entry["last_source_result"]=="stopped" && entry["capability"]=="macro_syntax_accepted_runtime_unproven";}assert(observedSelect && observedFailure && observedMacro);
    clearExecutionObservations(db);assert(executionObservations(db).isEmpty());
}

void testNativeConditionCoercions(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;QSqlQuery query(db);assert(query.exec("CREATE TABLE condition_audit(n INTEGER)"));
    const auto action=[](QString condition,int value) {return QJsonObject{{"action","RunSQL"},{"arguments",QJsonArray{QString("INSERT INTO condition_audit VALUES(%1)").arg(value)}},{"condition",condition}};};
    storeNativeMacro(db,"ConditionCoercion",{{"version",1},{"actions",QJsonArray{action("\"True\"",1),action("\"False\"",99),action("Null",99),action("\"#TRUE#\"",2),action("\"#FALSE#\"",99)}}});NativeStandardModuleHost host(&window,db,[] {});auto commands=host.applicationObject()->member("DoCmd",{}).object;
    commands->member("RunMacro",{VbaValue::string("ConditionCoercion"),VbaValue::longInteger(2),VbaValue::string("\"True\"")});assert(query.exec("SELECT n FROM condition_audit ORDER BY rowid"));QList<int> values;while(query.next()) values.append(query.value(0).toInt());assert(values==QList<int>({1,2,1,2}));query.finish();
    commands->member("RunMacro",{VbaValue::string("ConditionCoercion"),VbaValue::longInteger(2),VbaValue::string("\"False\"")});assert(query.exec("SELECT COUNT(*) FROM condition_audit") && query.next() && query.value(0).toInt()==4);query.finish();
}

void testNativeFocusedRequery(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE focus_requery_records(id INTEGER PRIMARY KEY,label TEXT)"));
    assert(sql.exec("INSERT INTO focus_requery_records VALUES(1,'stored')"));
    assert(sql.exec("CREATE TABLE focus_requery_rows(id INTEGER PRIMARY KEY,label TEXT)"));
    assert(sql.exec("INSERT INTO focus_requery_rows VALUES(1,'initial')"));
    const QByteArray source=R"FORM(Begin Form
RecordSource ="focus_requery_records"
Begin Section
Begin TextBox
Name ="editLabel"
ControlSource ="label"
Width =1800
Height =300
End
Begin ComboBox
Name ="pick"
RowSource ="SELECT id,label FROM focus_requery_rows ORDER BY id"
ColumnCount =2
ColumnWidths ="0;1440"
Top =400
Width =1800
Height =300
End
Begin ListBox
Name ="listing"
RowSource ="SELECT id,label FROM focus_requery_rows ORDER BY id"
ColumnCount =2
ColumnWidths ="0;1440"
Top =800
Width =1800
Height =1000
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub RequeryFocused()
DoCmd.Requery
End Sub
Sub RequeryFocusedApplication()
Application.DoCmd.Requery
End Sub
Sub RequeryNamed()
DoCmd.Requery "pick"
End Sub
)VBA";
    AccessFormPreview caller("FocusRequeryCaller",source,code,db,&window);
    AccessFormPreview target("FocusRequeryTarget",source,{},db,&window);
    caller.show();
    target.show();
    QApplication::setActiveWindow(&target);
    QApplication::processEvents();
    assert(activePreviewDocument()==&target);

    auto callerForm=makePreviewFormObject(caller);
    auto targetForm=makePreviewFormObject(target);
    auto* callerCombo=caller.findChild<QComboBox*>("access-control-pick");
    auto* combo=target.findChild<QComboBox*>("access-control-pick");
    auto* list=target.findChild<QTreeView*>("access-control-listing");
    auto* editLabel=target.findChild<QLineEdit*>("access-control-editLabel");
    assert(callerCombo && combo && combo->lineEdit() && list && editLabel);
    assert(callerForm->objectMember("pick",{}).object->member("ListCount",{}).asNumber()==1);
    assert(targetForm->objectMember("pick",{}).object->member("ListCount",{}).asNumber()==1);
    assert(list->model()->rowCount()==1);

    const auto run=[&](const char* procedure) {
        std::vector<VbaValue> arguments;
        assert(caller.executeProcedure(procedure,arguments).status==linaccess::VbaExecutionStatus::Completed);
    };
    combo->lineEdit()->setFocus();
    assert(combo->lineEdit()->hasFocus());
    targetForm->assignItem("editLabel",VbaValue::string("pending"));
    assert(sql.exec("INSERT INTO focus_requery_rows VALUES(2,'combo update')"));
    run("RequeryFocused");
    assert(combo->count()==2 && callerCombo->count()==1 && list->model()->rowCount()==1);
    assert(target.hasUnsavedChanges() && editLabel->text()=="pending");

    assert(sql.exec("INSERT INTO focus_requery_rows VALUES(3,'list update')"));
    list->setFocus();
    assert(list->hasFocus());
    run("RequeryFocusedApplication");
    assert(list->model()->rowCount()==3 && list->model()->index(2,1).data().toString()=="list update");
    assert(combo->count()==2 && callerCombo->count()==1 && target.hasUnsavedChanges());

    run("RequeryNamed");
    assert(combo->count()==3 && callerCombo->count()==1 && target.hasUnsavedChanges());
    assert(sql.exec("SELECT label FROM focus_requery_records WHERE id=1") && sql.next() && sql.value(0).toString()=="stored");
    sql.finish();
    targetForm->member("Undo",{});

    assert(sql.exec("UPDATE focus_requery_records SET label='outside' WHERE id=1"));
    editLabel->setFocus();
    assert(editLabel->hasFocus());
    run("RequeryFocused");
    assert(editLabel->text()=="outside" && !target.hasUnsavedChanges());
    assert(target.close() && caller.close());
}

void testNativeDataFieldFocus(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);
    auto database=makeDaoDatabase(db),definition=database->member("CreateTableDef",{VbaValue::string("data_field_focus_rows")}).object;
    auto fields=definition->member("Fields",{}).object;
    fields->member("Append",{definition->member("CreateField",{VbaValue::string("id"),VbaValue::integer(4)})});
    for(const auto* name:{"label","hidden"})fields->member("Append",{definition->member("CreateField",{VbaValue::string(name),VbaValue::integer(10),VbaValue::integer(100)})});
    auto primary=definition->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;primary->assign("Primary",VbaValue::logical(true));
    primary->member("Fields",{}).object->member("Append",{primary->member("CreateField",{VbaValue::string("id")})});definition->member("Indexes",{}).object->member("Append",{VbaValue::reference(primary)});
    database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(definition)});
    assert(sql.exec("INSERT INTO data_field_focus_rows VALUES(1,'first','one'),(2,'second','two')"));sql.finish();
    linaccess::updateNativeFieldProperties(db,"data_field_focus_rows","label",{{"Caption",VbaValue::string("Distinct caption")}});
    const auto source="SELECT id,label AS [Result alias] FROM data_field_focus_rows ORDER BY id";
    for(const auto& name:QStringList{"DataFieldFocusReadonly","DataFieldFocusEditable"}) {
        sql.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('query',?,?)");sql.addBindValue(name);sql.addBindValue(QJsonDocument(QJsonObject{{"sql",source}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();
    }
    NativeStandardModuleHost host(&window,db,[] {});auto app=host.applicationObject();auto commands=app->member("DoCmd",{}).object;
    const auto go=[&](QString field){commands->member("GoToControl",{VbaValue::string(field.toStdString())});};
    const auto failed=[&](QString field,int expected){int error=0;try{go(field);}catch(const VbaRuntimeError& e){error=e.number;}assert(error==expected);};
    const auto exactRows=[&] {assert(sql.exec("SELECT id,label,hidden FROM data_field_focus_rows ORDER BY id")&&sql.next()&&sql.value(0).toInt()==1&&sql.value(1).toString()=="first"&&sql.value(2).toString()=="one"&&sql.next()&&sql.value(0).toInt()==2&&sql.value(1).toString()=="second"&&sql.value(2).toString()=="two"&&!sql.next());sql.finish();};
    auto* tabs=window.findChild<QTabWidget*>();assert(tabs);
    commands->member("OpenTable",{VbaValue::string("data_field_focus_rows")});
    auto* table=dynamic_cast<AccessTableView*>(tabs->currentWidget()->findChild<QTableView*>());auto* model=table?qobject_cast<AccessTableModel*>(table->model()):nullptr;assert(model&&model->rowCount()==2);
    const int id=model->fieldIndex("id"),label=model->fieldIndex("label"),hidden=model->fieldIndex("hidden");
    assert(model->headerData(label,Qt::Horizontal).toString()=="Distinct caption");QApplication::setActiveWindow(&window);table->setCurrentIndex(model->index(1,id));table->setFocus();QApplication::processEvents();assert(table->hasFocus());
    // Same-row field selection may validate the current cell but never save
    // unrelated pending record drafts or use a user-facing caption as a key.
    assert(model->setData(model->index(0,label),QString("pending first"),Qt::EditRole));
    go("[LaBeL]");assert(table->currentIndex()==model->index(1,label)&&table->hasFocus()&&model->isDirty()&&model->record(0).value("label").toString()=="pending first");
    failed("Distinct caption",2465);assert(table->currentIndex()==model->index(1,label)&&model->isDirty());
    table->edit(table->currentIndex());QApplication::processEvents();
    auto* editor=table->findChild<QLineEdit*>();assert(editor&&editor->isVisible());editor->selectAll();QTest::keyClicks(editor,"pending second");
    go("hidden");assert(table->currentIndex()==model->index(1,hidden)&&model->record(1).value("label").toString()=="pending second"&&model->record(0).value("label").toString()=="pending first"&&model->isDirty());
    exactRows();go("label");
    table->setColumnHidden(hidden,true);failed("hidden",2110);assert(table->currentIndex()==model->index(1,label));table->setColumnHidden(hidden,false);
    exactRows();model->revertAll();table->setCurrentIndex(model->index(1,id));table->setFocus();
    // A real distinct VBA form opens/targets the table while its own Me
    // remains the form. Named standard-module and form caller routes agree.
    const QByteArray code=R"VBA(Sub FocusTable()
DoCmd.OpenTable "data_field_focus_rows"
DoCmd.GoToControl "[hidden]"
Me.Tag="caller kept"
End Sub
)VBA";
    AccessFormPreview caller("DataFieldFocusCaller","Begin Form\nEnd\n",code,db,&window);
    std::vector<VbaValue> args;auto run=caller.executeProcedure("FocusTable",args);assert(run.status==VbaExecutionStatus::Completed&&makePreviewFormObject(caller)->member("Tag",{}).asText()=="caller kept");
    assert(table->currentIndex().column()==hidden&&table->hasFocus());assert(caller.close());
    commands->member("Close",{VbaValue::integer(0),VbaValue::string("data_field_focus_rows"),VbaValue::integer(2)});
    commands->member("OpenQuery",{VbaValue::string("DataFieldFocusReadonly"),VbaValue::integer(0),VbaValue::integer(2)});
    auto* view=tabs->currentWidget()->findChild<QTableView*>("native-query-view");assert(view&&view->model()->rowCount()==2&&view->model()->columnCount()==2);
    QApplication::setActiveWindow(&window);view->setCurrentIndex(view->model()->index(1,0));view->setFocus();QApplication::processEvents();assert(view->hasFocus());go("[Result alias]");assert(view->currentIndex()==view->model()->index(1,1)&&view->hasFocus());
    failed("label",2465);assert(view->currentIndex()==view->model()->index(1,1));commands->member("Close",{VbaValue::integer(1),VbaValue::string("DataFieldFocusReadonly"),VbaValue::integer(2)});
    commands->member("OpenQuery",{VbaValue::string("DataFieldFocusEditable"),VbaValue::integer(0),VbaValue::integer(1)});
    table=dynamic_cast<AccessTableView*>(tabs->currentWidget()->findChild<QTableView*>("native-editable-query-view"));model=table?qobject_cast<AccessTableModel*>(table->model()):nullptr;
    assert(model&&model->rowCount()==2&&table->isColumnHidden(model->fieldIndex("hidden"))&&model->headerData(model->fieldIndex("label"),Qt::Horizontal).toString()=="Result alias");
    QApplication::setActiveWindow(&window);table->setCurrentIndex(model->index(1,model->fieldIndex("id")));table->setFocus();QApplication::processEvents();assert(table->hasFocus());go("[Result alias]");assert(table->currentIndex()==model->index(1,model->fieldIndex("label"))&&table->hasFocus());
    failed("hidden",2110);failed("label",2465);assert(table->currentIndex()==model->index(1,model->fieldIndex("label"))&&!model->isDirty());exactRows();
    commands->member("Close",{VbaValue::integer(1),VbaValue::string("DataFieldFocusEditable"),VbaValue::integer(2)});
    assert(sql.exec("DELETE FROM _la_objects WHERE kind='query' AND name IN ('DataFieldFocusReadonly','DataFieldFocusEditable')"));sql.finish();
}

void testActiveNativeDataSheetSelection(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);
    auto database=makeDaoDatabase(db),definition=database->member("CreateTableDef",{VbaValue::string("active_sheet_selection_rows")}).object;
    auto fields=definition->member("Fields",{}).object;
    fields->member("Append",{definition->member("CreateField",{VbaValue::string("id"),VbaValue::integer(4)})});
    for(const auto* name:{"label","hidden"})fields->member("Append",{definition->member("CreateField",{VbaValue::string(name),VbaValue::integer(10),VbaValue::integer(100)})});
    auto primary=definition->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;primary->assign("Primary",VbaValue::logical(true));
    primary->member("Fields",{}).object->member("Append",{primary->member("CreateField",{VbaValue::string("id")})});definition->member("Indexes",{}).object->member("Append",{VbaValue::reference(primary)});
    database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(definition)});

    assert(sql.exec("INSERT INTO active_sheet_selection_rows VALUES(1,'one','first'),(2,'two','second'),(3,'three','third')"));sql.finish();
    sql.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('query',?,?)");sql.addBindValue("ActiveSheetSelectionQuery");sql.addBindValue(QJsonDocument(QJsonObject{{"sql","SELECT label AS [Shown first], id FROM active_sheet_selection_rows ORDER BY id"}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();
    NativeStandardModuleHost host(&window,db,[] {});auto app=host.applicationObject(),commands=app->member("DoCmd",{}).object,screen=app->member("Screen",{}).object;auto* tabs=window.findChild<QTabWidget*>();assert(tabs);
    commands->member("OpenTable",{VbaValue::string("active_sheet_selection_rows")});
    auto* table=dynamic_cast<AccessTableView*>(tabs->currentWidget()->findChild<QTableView*>());auto* model=table?qobject_cast<AccessTableModel*>(table->model()):nullptr;assert(model&&model->rowCount()==3);
    QApplication::setActiveWindow(&window);table->setCurrentIndex(model->index(1,model->fieldIndex("label")));table->setFocus();QApplication::processEvents();assert(table->hasFocus());
    auto saved=screen->member("ActiveDatasheet",{}).object;assert(saved&&saved->isNativeType("access.form")&&screen->member("ActiveDatasheet",{}).object==saved&&saved->member("Name",{}).asText()=="active_sheet_selection_rows");
    const auto read=[&](const char* property){return saved->member(property,{}).asNumber();};
    assert(read("CurrentView")==2&&read("CurrentRecord")==2&&read("SelTop")==2&&read("SelLeft")==2&&read("SelHeight")==0&&read("SelWidth")==0);
    auto* selection=table->selectionModel();selection->select(QItemSelection(model->index(0,0),model->index(1,1)),QItemSelectionModel::ClearAndSelect);
    assert(read("SelTop")==1&&read("SelLeft")==1&&read("SelHeight")==2&&read("SelWidth")==2);
    saved->assign("SelWidth",VbaValue::longInteger(0));assert(selection->selectedIndexes().isEmpty()&&read("SelTop")==2&&read("SelLeft")==2&&read("SelWidth")==0&&read("SelHeight")==0);
    selection->select(model->index(0,0),QItemSelectionModel::ClearAndSelect);selection->select(model->index(2,2),QItemSelectionModel::Select);
    int error=0;try{saved->member("SelWidth",{});}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);
    saved->assign("SelHeight",VbaValue::longInteger(0));
    // The existing one-writer rule prevents an editable query over an open
    // writable table. A read-only query can coexist with that table.
    commands->member("OpenQuery",{VbaValue::string("ActiveSheetSelectionQuery"),VbaValue::integer(0),VbaValue::integer(2)});
    auto* readonly=tabs->currentWidget()->findChild<QTableView*>("native-query-view");assert(readonly&&readonly->model()->columnCount()==2&&readonly->model()->rowCount()==3);
    QApplication::setActiveWindow(&window);readonly->setCurrentIndex(readonly->model()->index(2,0));readonly->setFocus();QApplication::processEvents();assert(readonly->hasFocus());
    auto querySheet=screen->member("ActiveDatasheet",{}).object;assert(querySheet!=saved&&querySheet->isNativeType("access.form")&&querySheet->member("Name",{}).asText()=="ActiveSheetSelectionQuery");
    assert(querySheet->member("SelTop",{}).asNumber()==3&&querySheet->member("SelLeft",{}).asNumber()==1&&querySheet->member("SelWidth",{}).asNumber()==0);
    commands->member("GoToControl",{VbaValue::string("id")});assert(querySheet->member("SelLeft",{}).asNumber()==2&&querySheet->member("CurrentRecord",{}).asNumber()==3);
    assert(saved->member("Name",{}).asText()=="active_sheet_selection_rows"&&read("SelTop")==2);
    commands->member("Close",{VbaValue::integer(1),VbaValue::string("ActiveSheetSelectionQuery"),VbaValue::integer(2)});
    error=0;try{querySheet->member("Name",{});}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3420);
    commands->member("Close",{VbaValue::integer(0),VbaValue::string("active_sheet_selection_rows"),VbaValue::integer(2)});
    error=0;try{saved->member("SelTop",{});}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3420);
    commands->member("OpenQuery",{VbaValue::string("ActiveSheetSelectionQuery"),VbaValue::integer(0),VbaValue::integer(1)});
    auto* view=dynamic_cast<AccessTableView*>(tabs->currentWidget()->findChild<QTableView*>("native-editable-query-view"));auto* queryModel=view?qobject_cast<AccessTableModel*>(view->model()):nullptr;assert(queryModel&&view->isColumnHidden(queryModel->fieldIndex("hidden")));
    QApplication::setActiveWindow(&window);view->setCurrentIndex(queryModel->index(2,queryModel->fieldIndex("label")));view->setFocus();QApplication::processEvents();assert(view->hasFocus());
    auto editable=screen->member("ActiveDatasheet",{}).object;assert(editable!=saved&&editable!=querySheet&&editable->member("SelTop",{}).asNumber()==3&&editable->member("SelLeft",{}).asNumber()==1);
    commands->member("GoToControl",{VbaValue::string("id")});assert(editable->member("SelLeft",{}).asNumber()==2&&editable->member("CurrentRecord",{}).asNumber()==3&&!queryModel->isDirty());
    view->selectionModel()->select(QItemSelection(queryModel->index(0,0),queryModel->index(2,2)),QItemSelectionModel::ClearAndSelect);
    assert(editable->member("SelWidth",{}).asNumber()==2&&editable->member("SelHeight",{}).asNumber()==3&&editable->member("SelLeft",{}).asNumber()==1);
    editable->assign("SelHeight",VbaValue::longInteger(0));
    commands->member("Close",{VbaValue::integer(1),VbaValue::string("ActiveSheetSelectionQuery"),VbaValue::integer(2)});
    error=0;try{editable->member("Name",{});}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3420);
    assert(sql.exec("SELECT COUNT(*),SUM(id) FROM active_sheet_selection_rows")&&sql.next()&&sql.value(0).toInt()==3&&sql.value(1).toInt()==6);sql.finish();
    assert(sql.exec("DELETE FROM _la_objects WHERE kind='query' AND name='ActiveSheetSelectionQuery'"));sql.finish();
}

void testNativeDataSheetRectangleWrites(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);
    auto database=makeDaoDatabase(db),definition=database->member("CreateTableDef",{VbaValue::string("sheet_rectangle_write_rows")}).object;
    const auto fields=definition->member("Fields",{}).object;
    fields->member("Append",{definition->member("CreateField",{VbaValue::string("id"),VbaValue::integer(4)})});
    for(const auto* name:{"label","note","other","hidden"})fields->member("Append",{definition->member("CreateField",{VbaValue::string(name),VbaValue::integer(10),VbaValue::integer(100)})});
    auto primary=definition->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;primary->assign("Primary",VbaValue::logical(true));
    primary->member("Fields",{}).object->member("Append",{primary->member("CreateField",{VbaValue::string("id")})});definition->member("Indexes",{}).object->member("Append",{VbaValue::reference(primary)});
    database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(definition)});
    for(int row=1;row<=5;++row){
        assert(sql.prepare("INSERT INTO sheet_rectangle_write_rows VALUES(?,?,?,?,?)"));sql.addBindValue(row);for(const auto* prefix:{"a","b","c","d"})sql.addBindValue(QString(prefix)+QString::number(row));assert(sql.exec());sql.finish();
    }
    sql.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('query',?,?)");sql.addBindValue("SheetRectangleWriteQuery");
    sql.addBindValue(QJsonDocument(QJsonObject{{"sql","SELECT note AS [First], label, id, other FROM sheet_rectangle_write_rows ORDER BY id"}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();
    NativeStandardModuleHost host(&window,db,[] {});auto app=host.applicationObject(),commands=app->member("DoCmd",{}).object,screen=app->member("Screen",{}).object;auto* tabs=window.findChild<QTabWidget*>();assert(tabs);
    const auto exercise=[&](QTableView& grid, const QVector<int>& order) {
        auto* model=grid.model();assert(model&&model->rowCount()==5&&order.size()>=4);
        QApplication::setActiveWindow(&window);grid.setCurrentIndex(model->index(1,order[1]));grid.setFocus();QApplication::processEvents();assert(grid.hasFocus());
        auto sheet=screen->member("ActiveDatasheet",{}).object;
        const auto read=[&](const char* key){return sheet->member(key,{}).asNumber();};
        const auto write=[&](const char* key,int value){sheet->assign(key,VbaValue::longInteger(value));};
        auto* selection=grid.selectionModel();QItemSelection rectangle;
        for(int col=0;col<2;++col)rectangle.select(model->index(0,order[col]),model->index(1,order[col]));
        selection->select(rectangle,QItemSelectionModel::ClearAndSelect);
        assert(read("SelTop")==1&&read("SelLeft")==1&&read("SelHeight")==2&&read("SelWidth")==2);
        const auto exact=[&](int top,int left,int height,int width) {
            assert(read("SelTop")==top&&read("SelLeft")==left&&read("SelHeight")==height&&read("SelWidth")==width&&read("CurrentRecord")==2&&grid.currentIndex()==model->index(1,order[1]));
            const auto selected=selection->selectedIndexes();assert(selected.size()==height*width);
            for(int row=top-1;row<top-1+height;++row)for(int col=left-1;col<left-1+width;++col)assert(selection->isSelected(model->index(row,order[col])));
        };
        const std::string source=R"VBA(Sub ResizeActualSheet()
Dim ds As Form
Set ds = Screen.ActiveDatasheet
ds.SelHeight = 3
If ds.SelHeight <> 3 Or ds.SelWidth <> 2 Then Err.Raise 5
ds.SelWidth = 3
End Sub
)VBA";
        assert(executeVbaProcedure(source,"ResizeActualSheet",host).status==VbaExecutionStatus::Completed);
        exact(1,1,3,3);
        write("SelTop",2);exact(2,1,3,3);
        write("SelLeft",2);exact(2,2,3,3);
        const auto failed=[&](const char* key,int value,int expected){int error=0;try{write(key,value);}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==expected);};
        failed("SelTop",5,5);exact(2,2,3,3);
        failed("SelLeft",order.size(),5);exact(2,2,3,3);
        failed("SelTop",3,3251);exact(2,2,3,3);
        failed("SelHeight",-1,5);exact(2,2,3,3);
        write("SelWidth",0);assert(selection->selectedIndexes().isEmpty()&&read("SelHeight")==0&&read("SelWidth")==0);
        failed("SelHeight",2,3251);assert(selection->selectedIndexes().isEmpty());
        selection->select(grid.currentIndex(),QItemSelectionModel::ClearAndSelect|QItemSelectionModel::Rows);failed("SelLeft",2,3251);assert(read("SelWidth")==order.size());write("SelHeight",0);
        selection->select(grid.currentIndex(),QItemSelectionModel::ClearAndSelect|QItemSelectionModel::Columns);failed("SelTop",2,3251);assert(read("SelHeight")==5);write("SelWidth",0);
        // Positive setters do not commit an actual open text cell or
        // change its draft. The editor must retain its own focus and text.
        const int physicalId=model->index(1,0).data(Qt::EditRole).toInt();
        QSqlQuery check(db);assert(check.prepare("SELECT label FROM sheet_rectangle_write_rows WHERE id=?"));check.addBindValue(physicalId);
        assert(check.exec()&&check.next());const auto original=check.value(0);assert(!check.next());check.finish();
        assert(model->index(1,order[1]).data(Qt::EditRole)==original);
        grid.edit(grid.currentIndex());QApplication::processEvents();
        auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid.isAncestorOf(editor));
        editor->selectAll();QTest::keyClicks(editor,"only editor draft");
        failed("SelHeight",2,3251);assert(editor->hasFocus()&&editor->text()=="only editor draft");
        QTest::keyClick(editor,Qt::Key_Escape);QApplication::processEvents();
        assert(model->index(1,order[1]).data(Qt::EditRole)==original);
        assert(check.prepare("SELECT label FROM sheet_rectangle_write_rows WHERE id=?"));check.addBindValue(physicalId);assert(check.exec()&&check.next()&&check.value(0)==original&&!check.next());check.finish();
        return sheet;
    };
    commands->member("OpenTable",{VbaValue::string("sheet_rectangle_write_rows")});
    auto* table=dynamic_cast<AccessTableView*>(tabs->currentWidget()->findChild<QTableView*>());auto* model=table?qobject_cast<AccessTableModel*>(table->model()):nullptr;assert(model&&model->columnCount()==5);
    const int draftId=model->record(4).value("id").toInt();
    assert(model->setData(model->index(4,model->fieldIndex("other")),QString("unrelated draft"),Qt::EditRole));
    auto sheet=exercise(*table,table->visibleModelColumns());assert(model->isDirty()&&model->record(4).value("other").toString()=="unrelated draft");
    assert(sql.prepare("SELECT other FROM sheet_rectangle_write_rows WHERE id=?"));sql.addBindValue(draftId);assert(sql.exec()&&sql.next()&&sql.value(0).toString()==QString("c")+QString::number(draftId)&&!sql.next());sql.finish();model->revertAll();
    commands->member("Close",{VbaValue::integer(0),VbaValue::string("sheet_rectangle_write_rows"),VbaValue::integer(2)});
    commands->member("OpenQuery",{VbaValue::string("SheetRectangleWriteQuery"),VbaValue::integer(0),VbaValue::integer(1)});
    auto* view=dynamic_cast<AccessTableView*>(tabs->currentWidget()->findChild<QTableView*>("native-editable-query-view"));auto* queryModel=view?qobject_cast<AccessTableModel*>(view->model()):nullptr;assert(queryModel&&view->isColumnHidden(queryModel->fieldIndex("hidden")));
    assert(view->visibleModelColumns()==QVector<int>({queryModel->fieldIndex("note"),queryModel->fieldIndex("label"),queryModel->fieldIndex("id"),queryModel->fieldIndex("other")}));
    auto projected=exercise(*view,view->visibleModelColumns());assert(projected!=sheet&&!queryModel->isDirty());
    commands->member("Close",{VbaValue::integer(1),VbaValue::string("SheetRectangleWriteQuery"),VbaValue::integer(2)});
    assert(sql.exec("SELECT id,label,note,other,hidden FROM sheet_rectangle_write_rows ORDER BY id"));int row=0;
    while(sql.next()){++row;assert(sql.value(0).toInt()==row);for(int col=1;col<5;++col)assert(sql.value(col).toString()==QString(QChar('a'+col-1))+QString::number(row));}assert(row==5);sql.finish();
    assert(sql.exec("DELETE FROM _la_objects WHERE kind='query' AND name='SheetRectangleWriteQuery'"));sql.finish();
}

void testLongNativeTableAndQueryEditors(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);auto database=makeDaoDatabase(db),definition=database->member("CreateTableDef",{VbaValue::string("native_long_memo_rows")}).object;
    const auto fields=definition->member("Fields",{}).object;
    fields->member("Append",{definition->member("CreateField",{VbaValue::string("id"),VbaValue::integer(4)})});
    fields->member("Append",{definition->member("CreateField",{VbaValue::string("memo"),VbaValue::integer(12)})});
    for(const auto* name:{"label","hidden"})fields->member("Append",{definition->member("CreateField",{VbaValue::string(name),VbaValue::integer(10),VbaValue::integer(100)})});
    auto primary=definition->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;primary->assign("Primary",VbaValue::logical(true));
    primary->member("Fields",{}).object->member("Append",{primary->member("CreateField",{VbaValue::string("id")})});definition->member("Indexes",{}).object->member("Append",{VbaValue::reference(primary)});
    database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(definition)});
    const QString original=QString("head\r\n")+QString(40000,'x')+QString::fromUtf8("ö😀\nend");
    assert(sql.prepare("INSERT INTO native_long_memo_rows VALUES(1,?,'first','secret')"));sql.addBindValue(original);assert(sql.exec());sql.finish();
    assert(sql.exec("INSERT INTO native_long_memo_rows VALUES(2,'other memo','second','kept')"));sql.finish();
    sql.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('query',?,?)");sql.addBindValue("NativeLongMemoProjection");
    sql.addBindValue(QJsonDocument(QJsonObject{{"sql","SELECT memo AS [Long memo], id, label FROM native_long_memo_rows ORDER BY id"}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();
    NativeStandardModuleHost host(&window,db,[] {});auto commands=host.applicationObject()->member("DoCmd",{}).object;auto* tabs=window.findChild<QTabWidget*>();assert(tabs);
    const auto exact=[&](const QString& wanted){
        assert(sql.exec("SELECT id,memo,label,hidden FROM native_long_memo_rows ORDER BY id")&&sql.next()&&sql.value(0).toInt()==1&&sql.value(1).toString()==wanted&&sql.value(2).toString()=="first"&&sql.value(3).toString()=="secret"&&sql.next()&&sql.value(0).toInt()==2&&sql.value(1).toString()=="other memo"&&sql.value(2).toString()=="second"&&sql.value(3).toString()=="kept"&&!sql.next());sql.finish();
    };
    const auto exercise=[&](AccessTableView& grid,const QString& wanted,const QString& suffix) {
        auto* model=qobject_cast<AccessTableModel*>(grid.model());assert(model&&model->rowCount()==2);
        int row=-1;for(int i=0;i<model->rowCount();++i)if(model->record(i).value("id").toInt()==1)row=i;
        const int col=model->fieldIndex("memo");assert(row>=0&&col>=0&&!grid.isColumnHidden(col));const QPersistentModelIndex cell(model->index(row,col));
        const auto open=[&]{
            QApplication::setActiveWindow(&window);grid.setCurrentIndex(cell);grid.setFocus();QApplication::processEvents();grid.edit(cell);QApplication::processEvents();
            auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid.isAncestorOf(editor)&&editor->text()==wanted&&editor->maxLength()>=wanted.size());return editor;
        };
        auto* editor=open();editor->setCursorPosition(editor->text().size());QTest::keyClick(editor,Qt::Key_Return,Qt::ControlModifier);QApplication::processEvents();assert(QApplication::focusWidget()==editor&&editor->text()==wanted+"\r\n"&&!model->isDirty());QTest::keyClicks(editor,"cancel");assert(editor->text()==wanted+"\r\ncancel");
        QTest::keyClick(editor,Qt::Key_Escape);QApplication::processEvents();assert(!model->isDirty());exact(wanted);
        editor=open();assert(grid.finishEditing()&&!model->isDirty());exact(wanted);
        if(suffix.isEmpty())return;
        editor=open();editor->setCursorPosition(editor->text().size());QTest::keyClick(editor,Qt::Key_Enter,Qt::ControlModifier);QTest::keyClicks(editor,suffix.mid(2));assert(editor->text()==wanted+suffix);
        assert(grid.finishEditing()&&model->isDirty()&&model->record(row).value("memo").toString()==wanted+suffix);exact(wanted);
        grid.setFocus();commands->member("RunCommand",{VbaValue::integer(97)});assert(!model->isDirty());exact(wanted+suffix);
    };
    for(const auto& step:QVector<QPair<bool,QString>>{{false,"\r\nT"},{false,{}},{true,"\r\nQ"},{true,{}}}) {
        if(step.first)commands->member("OpenQuery",{VbaValue::string("NativeLongMemoProjection"),VbaValue::integer(0),VbaValue::integer(1)});
        else commands->member("OpenTable",{VbaValue::string("native_long_memo_rows")});
        auto* grid=dynamic_cast<AccessTableView*>(tabs->currentWidget()->findChild<QTableView*>());assert(grid);
        if(step.first){auto* model=qobject_cast<AccessTableModel*>(grid->model());assert(model&&grid->isColumnHidden(model->fieldIndex("hidden"))&&model->headerData(model->fieldIndex("memo"),Qt::Horizontal).toString()=="Long memo");}
        QString wanted=original;if(step.first||step.second.isEmpty())wanted+="\r\nT";if(step.first&&step.second.isEmpty())wanted+="\r\nQ";
        exercise(*grid,wanted,step.second);
        commands->member("Close",{VbaValue::integer(step.first?1:0),VbaValue::string(step.first?"NativeLongMemoProjection":"native_long_memo_rows"),VbaValue::integer(2)});
    }
    exact(original+"\r\nT\r\nQ");assert(sql.exec("DELETE FROM _la_objects WHERE kind='query' AND name='NativeLongMemoProjection'"));sql.finish();
}


void testNativeGeneratedEnterBehavior(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE generated_enter_rows(id INTEGER PRIMARY KEY, Note TEXT, Qty INTEGER4)"));assert(q.exec("INSERT INTO generated_enter_rows VALUES(1,'first',1),(2,'second',2)"));q.finish();
    const QString name="Generated Enter behavior";
    QAction* create=nullptr;for(auto* action:window.findChildren<QAction*>())if(action->text()=="+ Formular"){create=action;break;}assert(create);
    QTimer::singleShot(0,&window,[&]{
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-form-designer");designer->findChild<QLineEdit*>("native-form-name")->setText(name);designer->findChild<QComboBox*>("native-form-source")->setCurrentText("generated_enter_rows");
        auto* list=designer->findChild<QListWidget*>("native-form-fields");assert(list);for(int i=0;i<list->count();++i){auto* item=list->item(i);const auto field=item->data(Qt::UserRole).toString();item->setCheckState(field=="Note"||field=="Qty"?Qt::Checked:Qt::Unchecked);}
        const auto openFieldOptions=[&](bool accept){QTimer::singleShot(0,designer,[&,accept]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-document-field-dialog");auto* grid=dialog->findChild<QTableWidget*>("native-document-fields-grid");assert(grid&&grid->columnCount()==12);
            int note=-1,qty=-1;for(int r=0;r<grid->rowCount();++r){if(grid->item(r,0)->text()=="Note")note=r;if(grid->item(r,0)->text()=="Qty")qty=r;}assert(note>=0&&qty>=0);
            auto* box=qobject_cast<QCheckBox*>(grid->cellWidget(note,11));auto* numeric=qobject_cast<QCheckBox*>(grid->cellWidget(qty,11));assert(box&&box->objectName()=="native-bound-enter-key-behavior"&&box->isEnabled()&&!box->isChecked()&&numeric&&!numeric->isEnabled());box->setChecked(true);
            auto* buttons=dialog->findChild<QDialogButtonBox*>("native-document-field-buttons");assert(buttons);
            if(accept){auto* mask=qobject_cast<QCheckBox*>(grid->cellWidget(note,7));assert(mask);mask->setChecked(true);buttons->button(QDialogButtonBox::Ok)->click();assert(dialog->isVisible()&&!dialog->findChild<QLabel*>("native-document-field-status")->text().isEmpty());mask->setChecked(false);}
            buttons->button(accept?QDialogButtonBox::Ok:QDialogButtonBox::Cancel)->click();
        });designer->findChild<QPushButton*>("native-form-field-properties")->click();};
        openFieldOptions(false);openFieldOptions(true);designer->findChild<QPushButton*>("native-form-save")->click();
    });create->trigger();
    const auto revision=findNativeDocument(db,"form",name);assert(revision);const auto def=QJsonDocument::fromJson(revision->definition.toUtf8()).object();assert(def.value("field_options").toObject().value("note").toObject().value("enter_key_behavior").toBool());
    const auto stored=loadNativeStoredForm(db,name);assert(stored);auto layout=parseAccessFormLayout(QString::fromUtf8(stored->layout));int seen=0;for(auto& control:layout.controls)if(control.name=="Note"){assert(control.enterKeyBehavior);++seen;}assert(seen==1);
    {
        AccessFormPreview preview(stored->name,stored->layout,stored->code,db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();auto root=makePreviewFormObject(preview);auto obj=root->objectMember("Note",{}).object;auto* field=preview.findChild<QLineEdit*>("access-control-Note");assert(obj&&field&&obj->member("EnterKeyBehavior",{}).truthy());field->setFocus();QApplication::processEvents();field->setCursorPosition(field->text().size());QTest::keyClick(field,Qt::Key_Return);assert(field->hasFocus()&&field->text()=="first\r\n"&&preview.hasUnsavedChanges());QTest::keyClick(field,Qt::Key_Escape);assert(!preview.hasUnsavedChanges()&&preview.close());
    }
    auto invalid=def;auto options=invalid.value("field_options").toObject();options.insert("qty",QJsonObject{{"enter_key_behavior",true}});invalid.insert("field_options",options);int refused=0;try{(void)nativeStoredForm(name,invalid,db);}catch(const VbaRuntimeError& error){refused=error.number;}assert(refused==3251);
    assert(q.exec("SELECT id,Note,Qty FROM generated_enter_rows ORDER BY id")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toString()=="first"&&q.value(2).toInt()==1&&q.next()&&q.value(0).toInt()==2&&q.value(1).toString()=="second"&&q.value(2).toInt()==2&&!q.next());q.finish();
    assert(window.deleteDatabaseObject(2,name).value("error").toInt()==0);assert(q.exec("DROP TABLE generated_enter_rows"));q.finish();
}

void testNativePhysicalDefaultKeys(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE default_key_physical(id INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT DEFAULT 'preset', Qty INTEGER4 DEFAULT 7, Other TEXT, EmptyText TEXT DEFAULT '', Nullable TEXT DEFAULT NULL, Amount CURRENCY_TICKS DEFAULT 123456, Stamp DATETIME DEFAULT '2027-01-02 03:04:05')"));
    assert(q.exec("INSERT INTO default_key_physical VALUES(1,'first',1,'keep','nonempty','value',10000,'2000-01-01 01:02:03'),(2,'second',2,'keep2','two','value2',20000,'2001-02-03 04:05:06')"));q.finish();
    q.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('query',?,?)");q.addBindValue("DefaultKeyProjection");q.addBindValue(QJsonDocument(QJsonObject{{"sql","SELECT Note AS [Caption], id, Qty, Other, EmptyText, Nullable, Amount, Stamp FROM default_key_physical ORDER BY id"}}).toJson(QJsonDocument::Compact));assert(q.exec());q.finish();
    NativeStandardModuleHost host(&window,db,[] {});auto commands=host.applicationObject()->member("DoCmd",{}).object;auto* tabs=window.findChild<QTabWidget*>();assert(tabs);
    const auto physical=[&](const QString& note,int qty,const QVariant& empty,const QVariant& nullable,qint64 amount,QString stamp){assert(q.exec("SELECT id,Note,Qty,Other,EmptyText,Nullable,Amount,Stamp FROM default_key_physical ORDER BY id")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toString()==note&&q.value(2).toInt()==qty&&q.value(3).toString()=="keep");assert(empty.isNull()?q.value(4).isNull():!q.value(4).isNull()&&q.value(4).toString()==empty.toString());assert(nullable.isNull()?q.value(5).isNull():q.value(5).toString()==nullable.toString());assert(q.value(6).toLongLong()==amount&&q.value(7).toString()==stamp);assert(q.next()&&q.value(0).toInt()==2&&q.value(1).toString()=="second"&&q.value(2).toInt()==2&&q.value(3).toString()=="keep2"&&q.value(4).toString()=="two"&&q.value(5).toString()=="value2"&&q.value(6).toLongLong()==20000&&q.value(7).toString()=="2001-02-03 04:05:06"&&!q.next());q.finish();};
    for(bool projection:{false,true}){
        if(projection)commands->member("OpenQuery",{VbaValue::string("DefaultKeyProjection"),VbaValue::integer(0),VbaValue::integer(1)});else commands->member("OpenTable",{VbaValue::string("default_key_physical")});
        auto* grid=dynamic_cast<AccessTableView*>(tabs->currentWidget()->findChild<QTableView*>());assert(grid);auto* model=qobject_cast<AccessTableModel*>(grid->model());assert(model);
        const auto rowOf=[&]{for(int i=0;i<model->rowCount();++i)if(model->record(i).value("id").toInt()==1)return i;return -1;};
        const auto key=[&](QString field){const int row=rowOf(),col=model->fieldIndex(field);assert(row>=0&&col>=0&&!grid->isColumnHidden(col));grid->setCurrentIndex(model->index(row,col));grid->setFocus();QApplication::processEvents();QTest::keyClick(grid,Qt::Key_Space,Qt::ControlModifier|Qt::AltModifier);QApplication::processEvents();assert(grid->hasFocus());};
        key("id");assert(!model->isDirty()&&model->record(rowOf()).value("id").toInt()==1);
        key("Other");assert(!model->isDirty()&&model->record(rowOf()).value("Other").toString()=="keep");
        key("Note");key("Qty");key("EmptyText");key("Nullable");key("Amount");key("Stamp");auto row=model->record(rowOf());assert(row.value("Note").toString()=="preset"&&row.value("Qty").toInt()==7&&!row.value("EmptyText").isNull()&&row.value("EmptyText").toString().isEmpty()&&row.value("Nullable").isNull()&&row.value("Amount").toString()=="12.3456"&&row.value("Stamp").toString()=="2027-01-02 03:04:05"&&model->isDirty());
        physical("first",1,"nonempty","value",10000,"2000-01-01 01:02:03");commands->member("RunCommand",{VbaValue::integer(97)});assert(!model->isDirty());physical("preset",7,QStringLiteral(""),{},123456,"2027-01-02 03:04:05");
        commands->member("Close",{VbaValue::integer(projection?1:0),VbaValue::string(projection?"DefaultKeyProjection":"default_key_physical"),VbaValue::integer(2)});
        if(!projection){assert(q.exec("UPDATE default_key_physical SET Note='first',Qty=1,EmptyText='nonempty',Nullable='value',Amount=10000,Stamp='2000-01-01 01:02:03' WHERE id=1"));q.finish();}
    }
    physical("preset",7,QStringLiteral(""),{},123456,"2027-01-02 03:04:05");
    assert(q.exec("DELETE FROM _la_objects WHERE kind='query' AND name='DefaultKeyProjection'"));assert(q.exec("DROP TABLE default_key_physical"));q.finish();
}

void testNativeActivePhysicalDefaultKeys(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE default_key_active(id INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT DEFAULT 'preset', Qty INTEGER4 DEFAULT 7, Other TEXT, EmptyText TEXT DEFAULT '', Nullable TEXT DEFAULT NULL, Amount CURRENCY_TICKS DEFAULT 123456, Stamp DATETIME DEFAULT '2027-01-02 03:04:05')"));
    assert(q.exec("INSERT INTO default_key_active VALUES(1,'first',1,'keep','nonempty','value',10000,'2000-01-01 01:02:03'),(2,'second',2,'keep2','two','value2',20000,'2001-02-03 04:05:06')"));q.finish();
    q.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('query',?,?)");q.addBindValue("ActiveDefaultKeyProjection");q.addBindValue(QJsonDocument(QJsonObject{{"sql","SELECT Note AS [Caption], id, Qty, Other, EmptyText, Nullable, Amount, Stamp FROM default_key_active ORDER BY id"}}).toJson(QJsonDocument::Compact));assert(q.exec());q.finish();
    NativeStandardModuleHost host(&window,db,[] {});auto commands=host.applicationObject()->member("DoCmd",{}).object;auto* tabs=window.findChild<QTabWidget*>();assert(tabs);
    const auto physical=[&](const QString& note,int qty,const QVariant& empty,const QVariant& nullable,qint64 amount,QString stamp){assert(q.exec("SELECT id,Note,Qty,Other,EmptyText,Nullable,Amount,Stamp FROM default_key_active ORDER BY id")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toString()==note&&q.value(2).toInt()==qty&&q.value(3).toString()=="keep");assert(empty.isNull()?q.value(4).isNull():!q.value(4).isNull()&&q.value(4).toString()==empty.toString());assert(nullable.isNull()?q.value(5).isNull():q.value(5).toString()==nullable.toString());assert(q.value(6).toLongLong()==amount&&q.value(7).toString()==stamp);assert(q.next()&&q.value(0).toInt()==2&&q.value(1).toString()=="second"&&q.value(2).toInt()==2&&q.value(3).toString()=="keep2"&&q.value(4).toString()=="two"&&q.value(5).toString()=="value2"&&q.value(6).toLongLong()==20000&&q.value(7).toString()=="2001-02-03 04:05:06"&&!q.next());q.finish();};
    for(bool projection:{false,true}){
        if(projection)commands->member("OpenQuery",{VbaValue::string("ActiveDefaultKeyProjection"),VbaValue::integer(0),VbaValue::integer(1)});else commands->member("OpenTable",{VbaValue::string("default_key_active")});
        auto* grid=dynamic_cast<AccessTableView*>(tabs->currentWidget()->findChild<QTableView*>());assert(grid);auto* model=qobject_cast<AccessTableModel*>(grid->model());assert(model);
        const auto rowOf=[&]{for(int i=0;i<model->rowCount();++i)if(model->record(i).value("id").toInt()==1)return i;return -1;};
        const auto open=[&](QString field){const int row=rowOf(),col=model->fieldIndex(field);assert(row>=0&&col>=0&&!grid->isColumnHidden(col));grid->setCurrentIndex(model->index(row,col));grid->setFocus();QApplication::processEvents();QTest::keyClick(grid,Qt::Key_F2);auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor));return editor;};
        const auto key=[&](QLineEdit* editor){QTest::keyClick(editor,Qt::Key_Space,Qt::ControlModifier|Qt::AltModifier);QApplication::processEvents();assert(editor->hasFocus());};
        auto* editor=open("Other");editor->selectAll();QTest::keyClicks(editor,"unsaved");key(editor);assert(editor->text()=="unsaved"&&!model->isDirty());QTest::keyClick(editor,Qt::Key_Escape);QApplication::processEvents();assert(!model->isDirty());
        for(const auto& item:QVector<QPair<QString,QString>>{{"Note","preset"},{"Qty","7"},{"EmptyText",""},{"Nullable",""},{"Amount","12.3456"},{"Stamp","2027-01-02 03:04:05"}}) {
            editor=open(item.first);editor->selectAll();QTest::keyClicks(editor,"transient");key(editor);assert(editor->text()==item.second&&model->isDirty());
            physical("first",1,"nonempty","value",10000,"2000-01-01 01:02:03");assert(grid->finishEditing());
        }
        const auto pending=model->record(rowOf());assert(pending.value("Note").toString()=="preset"&&pending.value("Qty").toInt()==7&&!pending.value("EmptyText").isNull()&&pending.value("EmptyText").toString().isEmpty()&&pending.value("Nullable").isNull()&&pending.value("Amount").toString()=="12.3456"&&pending.value("Stamp").toString()=="2027-01-02 03:04:05");
        commands->member("RunCommand",{VbaValue::integer(97)});assert(!model->isDirty());physical("preset",7,QStringLiteral(""),{},123456,"2027-01-02 03:04:05");
        commands->member("Close",{VbaValue::integer(projection?1:0),VbaValue::string(projection?"ActiveDefaultKeyProjection":"default_key_active"),VbaValue::integer(2)});
        if(!projection){assert(q.exec("UPDATE default_key_active SET Note='first',Qty=1,EmptyText='nonempty',Nullable='value',Amount=10000,Stamp='2000-01-01 01:02:03' WHERE id=1"));q.finish();}
    }
    physical("preset",7,QStringLiteral(""),{},123456,"2027-01-02 03:04:05");
    assert(q.exec("DELETE FROM _la_objects WHERE kind='query' AND name='ActiveDefaultKeyProjection'"));assert(q.exec("DROP TABLE default_key_active"));q.finish();
}


void testNativeRegionalDateTimePaste(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    const auto previousLocale=QLocale();
    const auto restore=qScopeGuard([&]{QLocale::setDefault(previousLocale);});
    QSqlQuery q(db);assert(q.exec("CREATE TABLE regional_datetime_ui(ID INTEGER PRIMARY KEY,Stamp DATETIME,Label TEXT)"));
    assert(q.exec("INSERT INTO regional_datetime_ui VALUES(1,'2026-12-31 13:15:00','keep')"));q.finish();
    q.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('query',?,?)");q.addBindValue("RegionalDateTimeProjection");
    q.addBindValue(QJsonDocument(QJsonObject{{"sql","SELECT Stamp AS [Moment], ID, Label FROM regional_datetime_ui ORDER BY ID"}}).toJson(QJsonDocument::Compact));assert(q.exec());q.finish();
    NativeStandardModuleHost host(&window,db,[] {});auto commands=host.applicationObject()->member("DoCmd",{}).object;
    auto* tabs=window.findChild<QTabWidget*>();assert(tabs);
    const auto physical=[&]{assert(q.exec("SELECT Stamp,Label FROM regional_datetime_ui WHERE ID=1")&&q.next()&&q.value(1).toString()=="keep");const auto value=q.value(0).toString();q.finish();return value;};
    for(bool projection:{false,true}) {
        if(projection)commands->member("OpenQuery",{VbaValue::string("RegionalDateTimeProjection"),VbaValue::integer(0),VbaValue::integer(1)});
        else commands->member("OpenTable",{VbaValue::string("regional_datetime_ui")});
        auto* grid=dynamic_cast<AccessTableView*>(tabs->currentWidget()->findChild<QTableView*>());auto* model=grid?qobject_cast<AccessTableModel*>(grid->model()):nullptr;assert(grid&&model);
        const auto select=[&]{
            int row=-1;for(int i=0;i<model->rowCount();++i)if(model->record(i).value("ID").toInt()==1){row=i;break;}
            const int column=model->fieldIndex("Stamp");assert(row>=0&&column>=0&&!grid->isColumnHidden(column));
            const auto cell=model->index(row,column);QApplication::setActiveWindow(&window);grid->setCurrentIndex(cell);grid->setFocus();QApplication::processEvents();return cell;};
        const auto paste=[&](QString text){QApplication::clipboard()->setText(text);QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();};
        QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
        auto cell=select();paste("30.12.2026 14:25:36");
        assert(model->data(cell,Qt::EditRole).toString()=="2026-12-30 14:25:36"&&physical()=="2026-12-31 13:15:00"&&model->hasPendingRecord(cell.row()));
        commands->member("RunCommand",{VbaValue::integer(97)});assert(!model->isDirty()&&physical()=="2026-12-30 14:25:36");
        QLocale::setDefault(QLocale(QLocale::English,QLocale::UnitedStates));
        cell=select();paste("12/29/2026 08:09");
        assert(model->data(cell,Qt::EditRole).toString()=="2026-12-29 08:09:00"&&physical()=="2026-12-30 14:25:36");
        commands->member("RunCommand",{VbaValue::integer(97)});assert(!model->isDirty()&&physical()=="2026-12-29 08:09:00");
        cell=select();paste("02/31/2026 13:01:00");assert(!model->isDirty()&&physical()=="2026-12-29 08:09:00");
        paste("12/29/2026 24:10:00");assert(!model->isDirty()&&physical()=="2026-12-29 08:09:00");
        commands->member("Close",{VbaValue::integer(projection?1:0),VbaValue::string(projection?"RegionalDateTimeProjection":"regional_datetime_ui"),VbaValue::integer(2)});
        if(!projection){assert(q.exec("UPDATE regional_datetime_ui SET Stamp='2026-12-31 13:15:00' WHERE ID=1"));q.finish();}
    }
    assert(q.exec("DELETE FROM _la_objects WHERE kind='query' AND name='RegionalDateTimeProjection'"));
    assert(q.exec("DROP TABLE regional_datetime_ui"));q.finish();
}


void testNativeJoinedQueryDatasheet(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE joined_grid_target(id INTEGER PRIMARY KEY,lookup_id INTEGER,label TEXT,amount CURRENCY_TICKS,secret TEXT)"));
    assert(sql.exec("CREATE TABLE joined_grid_lookup(id INTEGER PRIMARY KEY,active INTEGER)"));
    assert(sql.exec("INSERT INTO joined_grid_target VALUES(1,7,'one',9007199254740993,'keep1'),(2,8,'two',10000,'keep2'),(3,9,'outside',30000,'keep3')"));
    assert(sql.exec("INSERT INTO joined_grid_lookup VALUES(7,1),(8,1),(9,0)"));sql.finish();
    const QString name="Native joined editable grid",mixedName="Native mixed joined grid";
    const QString source="SELECT t.label AS [Label],t.id AS [Key],t.lookup_id AS [LookupKey],t.amount AS [Cost] FROM joined_grid_target AS t INNER JOIN joined_grid_lookup AS u ON t.lookup_id=u.id WHERE u.active=1 ORDER BY t.id";
    const QString mixed="SELECT t.id,u.active FROM joined_grid_target AS t INNER JOIN joined_grid_lookup AS u ON t.lookup_id=u.id";
    const auto json=[](const QString& text){return QString::fromUtf8(QJsonDocument(QJsonObject{{"sql",text}}).toJson(QJsonDocument::Compact));};
    for(const auto& item:{qMakePair(name,source),qMakePair(mixedName,mixed)}) {
        assert(sql.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('query',?,?)"));sql.addBindValue(item.first);sql.addBindValue(json(item.second));assert(sql.exec());sql.finish();
    }
    const auto verify=[&](int row,int lookup,const QString& label,qint64 amount,const QString& secret){
        assert(sql.prepare("SELECT lookup_id,label,amount,secret FROM joined_grid_target WHERE id=?"));sql.addBindValue(row);assert(sql.exec()&&sql.next()&&sql.value(0).toInt()==lookup&&sql.value(1).toString()==label&&sql.value(2).toLongLong()==amount&&sql.value(3).toString()==secret);sql.finish();
    };
    NativeStandardModuleHost host(&window,db,[] {});auto commands=host.applicationObject()->member("DoCmd",{}).object;
    QAction* refresh=nullptr;for(auto* candidate:window.findChildren<QAction*>())if(candidate->text()=="Aktualisieren"){refresh=candidate;break;}assert(refresh);refresh->trigger();
    const auto navigatorOpen=[&](const QString& wanted){
        auto* explorer=window.findChild<QTreeWidget*>("database-explorer");assert(explorer);QTreeWidgetItem* found=nullptr;
        for(QTreeWidgetItemIterator it(explorer);*it;++it)if((*it)->data(0,Qt::UserRole).toString()=="query"&&(*it)->text(0)==wanted){assert(!found);found=*it;}
        assert(found);explorer->setCurrentItem(found);assert(QMetaObject::invokeMethod(explorer,"itemDoubleClicked",Qt::DirectConnection,Q_ARG(QTreeWidgetItem*,found),Q_ARG(int,0)));QApplication::processEvents();
    };
    navigatorOpen(name);
    auto* tabs=window.findChild<QTabWidget*>();assert(tabs);auto* page=tabs->currentWidget();auto* table=dynamic_cast<AccessTableView*>(page->findChild<QTableView*>("native-editable-query-view"));auto* model=table?qobject_cast<AccessTableModel*>(table->model()):nullptr;
    assert(model&&model->hasJoinedWriteSource()&&model->joinedWriteSourceValid()&&model->rowCount()==2&&page->property("la_joined_editable_query").toBool());
    const int id=model->fieldIndex("id"),lookup=model->fieldIndex("lookup_id"),label=model->fieldIndex("label"),cost=model->fieldIndex("amount"),secret=model->fieldIndex("secret");
    assert(table->isColumnHidden(secret)&&table->horizontalHeader()->logicalIndex(0)==label&&model->headerData(label,Qt::Horizontal).toString()=="Label"&&model->headerData(id,Qt::Horizontal).toString()=="Key");
    assert(!(model->flags(model->index(0,id))&Qt::ItemIsEditable)&&!(model->flags(model->index(0,secret))&Qt::ItemIsEditable)&&(model->flags(model->index(0,label))&Qt::ItemIsEditable)&&(model->flags(model->index(0,cost))&Qt::ItemIsEditable));
    for(auto* button:page->findChildren<QPushButton*>())if(button->text()=="+ Datensatz"||button->text()=="Datensatz löschen"||button->objectName()=="native-datasheet-filter-open")assert(!button->isEnabled());
    assert(!model->insertRows(model->rowCount(),1)&&!model->removeRows(0,1)&&!model->stageRecordDeletions({0})&&!model->setData(model->index(0,secret),QString("bad hidden"),Qt::EditRole));
    table->setCurrentIndex(model->index(0,label));table->setFocus();QApplication::setActiveWindow(&window);QApplication::processEvents();table->edit(table->currentIndex());QApplication::processEvents();
    auto* editor=table->findChild<QLineEdit*>();assert(editor&&editor->isVisible());editor->selectAll();QTest::keyClicks(editor,"joined keyboard");
    commands->member("RunCommand",{VbaValue::integer(97)});verify(1,7,"joined keyboard",9007199254740993LL,"keep1");
    assert(!model->isDirty());QApplication::processEvents();table->setCurrentIndex(model->index(0,cost));table->setFocus();QApplication::processEvents();
    QTest::keyClick(table,Qt::Key_F2);QApplication::processEvents();auto* moneyEditor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(moneyEditor&&moneyEditor->isVisible()&&table->isAncestorOf(moneyEditor));
    moneyEditor->selectAll();QTest::keyClicks(moneyEditor,"900719925474.0995");commands->member("RunCommand",{VbaValue::integer(97)});
    verify(1,7,"joined keyboard",9007199254740995LL,"keep1");
    assert(model->setData(model->index(0,label),QString("stale lookup"),Qt::EditRole));assert(sql.exec("UPDATE joined_grid_lookup SET active=0 WHERE id=7"));sql.finish();
    assert(!model->submitTransactionally());assert(model->lastError().nativeErrorCode()=="3197"&&model->isDirty());verify(1,7,"joined keyboard",9007199254740995LL,"keep1");
    model->revertAll();assert(model->select()&&model->rowCount()==1&&model->record(0).value("id").toInt()==2);
    assert(model->setData(model->index(0,lookup),9,Qt::EditRole));assert(!model->submitTransactionally());assert(model->isDirty());verify(2,8,"two",10000,"keep2");model->revertAll();assert(model->select());
    assert(model->setData(model->index(0,label),QString("stale definition"),Qt::EditRole));
    auto changed=source;changed.replace("u.active=1","u.active=0");
    assert(sql.prepare("UPDATE _la_objects SET definition=? WHERE kind='query' AND name=?"));sql.addBindValue(json(changed));sql.addBindValue(name);assert(sql.exec());sql.finish();
    int rejected=0;try{commands->member("RunCommand",{VbaValue::integer(97)});}catch(const VbaRuntimeError& error){rejected=error.number;}assert(rejected==3420);verify(2,8,"two",10000,"keep2");
    assert(sql.prepare("UPDATE _la_objects SET definition=? WHERE kind='query' AND name=?"));sql.addBindValue(json(source));sql.addBindValue(name);assert(sql.exec());sql.finish();model->revertAll();assert(model->select());
    assert(sql.exec("ALTER TABLE joined_grid_lookup ADD COLUMN hint TEXT"));sql.finish();assert(!model->joinedWriteSourceValid()&&!model->select());
    commands->member("Close",{VbaValue::integer(1),VbaValue::string(name.toStdString()),VbaValue::integer(2)});
    assert(window.openQueryDocument(mixedName,0,1).value("error").toInt()==3251);
    navigatorOpen(mixedName);auto* read=tabs->currentWidget()->findChild<QTableView*>("native-query-view");
    assert(read&&read->model()->rowCount()==3&&!read->model()->flags(read->model()->index(0,0)).testFlag(Qt::ItemIsEditable));
    commands->member("Close",{VbaValue::integer(1),VbaValue::string(mixedName.toStdString()),VbaValue::integer(2)});
    verify(1,7,"joined keyboard",9007199254740995LL,"keep1");verify(2,8,"two",10000,"keep2");verify(3,9,"outside",30000,"keep3");
    assert(sql.exec("DELETE FROM _la_objects WHERE kind='query' AND name IN ('Native joined editable grid','Native mixed joined grid')"));sql.finish();
    assert(sql.exec("DROP TABLE joined_grid_target"));sql.finish();assert(sql.exec("DROP TABLE joined_grid_lookup"));sql.finish();
}

void testNativeJoinedQueryGridFilters(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE join_filter_target(id INTEGER PRIMARY KEY,lookup_id INTEGER,amount CURRENCY_TICKS,note TEXT)"));
    assert(sql.exec("CREATE TABLE join_filter_lookup(id INTEGER PRIMARY KEY,enabled INTEGER)"));
    assert(sql.exec("INSERT INTO join_filter_target VALUES(1,7,9007199254740993,'one'),(2,8,10000,'two'),(3,9,20000,'excluded'),(4,7,9007199254740994,'four'),(5,10,30000,'missing')"));
    assert(sql.exec("INSERT INTO join_filter_lookup VALUES(7,1),(8,1),(9,0)"));sql.finish();
    const QString name="Native joined grid criteria",source="SELECT t.* FROM join_filter_target AS t INNER JOIN join_filter_lookup AS u ON t.lookup_id=u.id WHERE u.enabled=1 ORDER BY t.id DESC";
    assert(sql.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('query',?,?)"));sql.addBindValue(name);sql.addBindValue(QString::fromUtf8(QJsonDocument(QJsonObject{{"sql",source}}).toJson(QJsonDocument::Compact)));assert(sql.exec());sql.finish();
    NativeStandardModuleHost host(&window,db,[] {});auto commands=host.applicationObject()->member("DoCmd",{}).object;
    commands->member("OpenQuery",{VbaValue::string(name.toStdString()),VbaValue::integer(0),VbaValue::integer(1)});
    auto* tabs=window.findChild<QTabWidget*>();assert(tabs);auto* page=tabs->currentWidget();auto* view=dynamic_cast<AccessTableView*>(page->findChild<QTableView*>("native-editable-query-view"));auto* model=view?qobject_cast<AccessTableModel*>(view->model()):nullptr;
    assert(model&&model->hasJoinedWriteSource()&&model->supportsJoinedOverlay()&&page->property("la_joined_query_overlay").toBool());const auto base=page->property("la_datasheet_base_filter").toString();
    const auto ids=[&]{QVector<int> result;for(int row=0;row<model->rowCount();++row)result.append(model->record(row).value("id").toInt());return result;};
    const auto focus=[&](int row,int column){view->setCurrentIndex(model->index(row,column));view->selectionModel()->select(view->currentIndex(),QItemSelectionModel::ClearAndSelect);QApplication::setActiveWindow(&window);view->setFocus();QApplication::processEvents();};
    const auto apply=[&](const QString& criteria){commands->member("ApplyFilter",{VbaValue::missing(),VbaValue::string(criteria.toStdString())});};
    const auto command=[&](int number){commands->member("RunCommand",{VbaValue::integer(static_cast<std::int16_t>(number))});};
    assert(ids()==QVector<int>({4,2,1}));focus(0,3);assert(model->setData(model->index(0,3),QString("pending"),Qt::EditRole));
    int blocked=0;try{apply("id>=2");}catch(const VbaRuntimeError& error){blocked=error.number;}assert(blocked==2501&&model->isDirty()&&ids()==QVector<int>({4,2,1}));model->revertAll();
    focus(0,0);apply("id>=2");assert(ids()==QVector<int>({4,2})&&model->filter().contains(base));
    int invalid=0;try{apply("[missing_field]=1");}catch(const VbaRuntimeError& error){invalid=error.number;}assert(invalid==3075&&ids()==QVector<int>({4,2})&&model->filter().contains(base));
    focus(1,1);command(208);assert(ids()==QVector<int>({2}));commands->member("ShowAllRecords",{});assert(ids()==QVector<int>({4,2,1})&&model->filter()==base);
    focus(0,0);apply("amount = CDec('900719925474.0993')");assert(ids()==QVector<int>({1}));commands->member("ShowAllRecords",{});assert(ids()==QVector<int>({4,2,1}));
    focus(0,0);QTimer::singleShot(0,&window,[&]{
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="access-filter-by-form");
        auto* sheets=dialog->findChild<QTabWidget*>("access-filter-by-form-tabs");assert(sheets&&sheets->count()>=2);
        auto* id=sheets->widget(0)->findChild<QLineEdit*>("access-filter-by-form-id");assert(id);id->setText(">=2");
        dialog->findChild<QPushButton*>("access-filter-by-form-apply")->click();
    });command(207);assert(ids()==QVector<int>({4,2}));command(144);assert(ids()==QVector<int>({4,2,1}));
    focus(0,0);QTimer::singleShot(0,&window,[&]{
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="access-advanced-filter");
        auto* field=dialog->findChild<QComboBox*>("advanced-field-0");auto* sort=dialog->findChild<QComboBox*>("advanced-sort-0");auto* criteria=dialog->findChild<QLineEdit*>("advanced-criterion-0-0");
        assert(field&&sort&&criteria);field->setCurrentIndex(field->findText("id"));sort->setCurrentIndex(sort->findData(int(Qt::AscendingOrder)));criteria->setText(">=2");dialog->findChild<QPushButton*>("access-advanced-filter-apply")->click();
    });command(99);assert(ids()==QVector<int>({2,4}));commands->member("Requery",{});assert(ids()==QVector<int>({2,4})&&model->filter().contains(base));
    focus(0,0);command(144);assert(ids()==QVector<int>({4,2,1})&&model->filter()==base);command(93);assert(ids()==QVector<int>({2,4}));
    assert(model->setData(model->index(0,3),QString("filtered edit"),Qt::EditRole));command(97);
    assert(sql.exec("SELECT note FROM join_filter_target WHERE id=2")&&sql.next()&&sql.value(0).toString()=="filtered edit");sql.finish();
    assert(sql.exec("SELECT COUNT(*) FROM join_filter_target")&&sql.next()&&sql.value(0).toInt()==5);sql.finish();
    commands->member("Close",{VbaValue::integer(1),VbaValue::string(name.toStdString()),VbaValue::integer(2)});
    assert(sql.exec("DELETE FROM _la_objects WHERE kind='query' AND name='Native joined grid criteria'"));sql.finish();
    assert(sql.exec("DROP TABLE join_filter_target"));sql.finish();assert(sql.exec("DROP TABLE join_filter_lookup"));sql.finish();
}
void testNativeLayoutAlignment(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    // Drive the actual shared visual designer, not a separate geometry model.
    const auto box=[](QGraphicsView* view,const QString& name){
        for(auto* item:view->scene()->items())if(item->data(0).toString()==name)
            if(auto* rect=dynamic_cast<layout_designer::LayoutBox*>(item))return rect;
        return static_cast<layout_designer::LayoutBox*>(nullptr);
    };
    const auto select=[&](QGraphicsView* view,const QString& first,const QString& second) {
        const auto click=[&](const QString& name,Qt::KeyboardModifiers modifiers){
            auto* item=box(view,name);assert(item);const auto r=item->geometry();
            const auto point=view->mapFromScene(QPointF(r.left()+r.width()/3.0,r.top()+r.height()/3.0));
            assert(view->viewport()->rect().contains(point));QTest::mouseClick(view->viewport(),Qt::LeftButton,modifiers,point);
        };
        click(first,Qt::NoModifier);click(second,Qt::ShiftModifier);
        assert(view->scene()->selectedItems().size()==2&&box(view,first)->isSelected()&&box(view,second)->isSelected());
    };
    const auto command=[](QDialog* dialog,const char* name){
        auto* action=dialog->findChild<QAction*>(name);assert(action&&action->isEnabled());action->trigger();
    };
    const auto rect=[&](QGraphicsView* view,const char* name){auto* item=box(view,name);assert(item);return item->geometry();};
    QList<NativeLayoutElement> elements{
        {"A","A","TextBox",{},QRect(150,150,300,150)},
        {"B","B","Label",{},QRect(600,600,450,300)},
        {"C","C","TextBox",{},QRect(1200,150,600,450)},
        {"D","D","CommandButton",{},QRect(2400,600,750,300)},
        {"Keep","Keep","TextBox",{},QRect(4200,900,450,300)},
        {"PageScope","PageScope","Page",{},QRect(0,0,1200,1200)},
        {"Wide","Wide","TextBox","PageScope",QRect(0,0,900,300)},
        {"Edge","Edge","TextBox","PageScope",QRect(900,600,300,300)}
    };
    const auto before=elements;
    for(bool accept:{false,true}){
        QTimer::singleShot(0,&window,[&,accept]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-form-layout-designer");
            auto* view=dialog->findChild<QGraphicsView*>("native-form-layout-canvas");assert(view);QApplication::processEvents();
            assert(!dialog->findChild<QAction*>("native-layout-align-left")->isEnabled());
            select(view,"A","B");command(dialog,"native-layout-align-left");
            assert(rect(view,"A")==QRect(150,150,300,150)&&rect(view,"B")==QRect(150,600,450,300));
            command(dialog,"native-layout-align-top"); // would overlap; no partial change
            assert(rect(view,"A")==QRect(150,150,300,150)&&rect(view,"B")==QRect(150,600,450,300));
            assert(dialog->findChild<QLabel*>("native-form-layout-status")->text().contains("überlappenden"));
            command(dialog,"native-layout-align-right");assert(rect(view,"A").right()==rect(view,"B").right()&&rect(view,"A").left()==300);
            command(dialog,"native-layout-size-narrowest");assert(rect(view,"A").width()==300&&rect(view,"B").width()==300);
            command(dialog,"native-layout-size-tallest");assert(rect(view,"A").height()==300&&rect(view,"B").height()==300);
            // The Access-style selection rectangle uses the real canvas.
            const auto rubberStart=view->mapFromScene(QPointF(1100,90)),rubberEnd=view->mapFromScene(QPointF(3350,1000));auto* viewport=view->viewport();
            assert(viewport->rect().contains(rubberStart)&&viewport->rect().contains(rubberEnd));
            QTest::mousePress(viewport,Qt::LeftButton,Qt::NoModifier,rubberStart);
            QMouseEvent rubberMove(QEvent::MouseMove,QPointF(rubberEnd),QPointF(viewport->mapToGlobal(rubberEnd)),Qt::NoButton,Qt::LeftButton,Qt::NoModifier);
            QApplication::sendEvent(viewport,&rubberMove);QTest::mouseRelease(viewport,Qt::LeftButton,Qt::NoModifier,rubberEnd);
            assert(view->scene()->selectedItems().size()==2&&box(view,"C")->isSelected()&&box(view,"D")->isSelected());
            command(dialog,"native-layout-align-top");assert(rect(view,"C").top()==150&&rect(view,"D").top()==150);
            command(dialog,"native-layout-align-bottom");assert(rect(view,"C").bottom()==rect(view,"D").bottom()&&rect(view,"D").top()==300);
            command(dialog,"native-layout-size-widest");assert(rect(view,"C").width()==750&&rect(view,"D").width()==750);
            command(dialog,"native-layout-size-shortest");assert(rect(view,"C").height()==300&&rect(view,"D").height()==300);
            assert(rect(view,"Keep")==before[4].rect);
            auto* scope=dialog->findChild<QComboBox*>("native-form-layout-scope");assert(scope&&scope->count()==2);scope->setCurrentIndex(1);QApplication::processEvents();
            assert(!dialog->findChild<QAction*>("native-layout-align-left")->isEnabled());
            select(view,"Wide","Edge");command(dialog,"native-layout-size-widest");
            assert(rect(view,"Wide")==before[6].rect&&rect(view,"Edge")==before[7].rect);
            dialog->findChild<QDialogButtonBox*>("native-form-layout-buttons")->button(accept?QDialogButtonBox::Ok:QDialogButtonBox::Cancel)->click();
        });
        assert(editNativeFormLayout(&window,elements,[](const auto& candidate){assert(candidate.size()==8);})==accept);
        if(!accept)for(int i=0;i<elements.size();++i)assert(elements[i].rect==before[i].rect);
    }
    assert(elements[0].rect==QRect(300,150,300,300)&&elements[1].rect==QRect(150,600,300,300));
    assert(elements[2].rect==QRect(1200,150,750,300)&&elements[3].rect==QRect(2400,300,750,300));
    for(int i=4;i<elements.size();++i)assert(elements[i].rect==before[i].rect);

    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE native_alignment_rows(id INTEGER PRIMARY KEY, left_text TEXT, right_text TEXT)"));
    assert(sql.exec("INSERT INTO native_alignment_rows VALUES(1,'ALIGNED_LEFT','ALIGNED_RIGHT')"));sql.finish();
    const QString name="Native aligned form";
    const auto geometry=[](int x,int y,int w,int h){return QJsonObject{{"left",x},{"top",y},{"width",w},{"height",h}};};
    QTimer::singleShot(0,&window,[&]{
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText(name);
        designer->findChild<QComboBox*>("native-form-source")->setCurrentText("native_alignment_rows");
        auto* list=designer->findChild<QListWidget*>("native-form-fields");assert(list);QListWidgetItem *left=nullptr,*right=nullptr;
        for(int i=0;i<list->count();++i){
            auto* item=list->item(i);const auto field=item->data(Qt::UserRole).toString();
            item->setCheckState(field=="id"?Qt::Unchecked:Qt::Checked);
            if(field=="left_text")left=item;if(field=="right_text")right=item;
        }
        assert(left&&right);
        const auto beforeLeft=geometry(1000,300,1200,300),beforeRight=geometry(1600,1200,1800,450);
        left->setData(Qt::UserRole+1,beforeLeft);right->setData(Qt::UserRole+1,beforeRight);
        QTimer::singleShot(0,designer,[&]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-form-layout-designer");
            auto* view=dialog->findChild<QGraphicsView*>("native-form-layout-canvas");assert(view);QApplication::processEvents();
            select(view,"left_text","right_text");command(dialog,"native-layout-align-left");command(dialog,"native-layout-size-widest");command(dialog,"native-layout-size-tallest");
            assert(rect(view,"left_text")==QRect(1000,300,1800,450)&&rect(view,"right_text")==QRect(1000,1200,1800,450));
            dialog->findChild<QDialogButtonBox*>("native-form-layout-buttons")->button(QDialogButtonBox::Ok)->click();
        });
        designer->findChild<QPushButton*>("native-form-visual-layout")->click();
        const auto afterLeft=geometry(1000,300,1800,450),afterRight=geometry(1000,1200,1800,450);
        assert(left->data(Qt::UserRole+1).toJsonObject()==afterLeft&&right->data(Qt::UserRole+1).toJsonObject()==afterRight);
        auto* undo=designer->findChild<QPushButton*>("native-designer-undo");auto* redo=designer->findChild<QPushButton*>("native-designer-redo");assert(undo&&redo&&undo->isEnabled());undo->click();
        // Undo rebuilds the list; resolve live items again rather than use old pointers.
        const auto fieldGeometry=[&](const QString& wanted){for(int i=0;i<list->count();++i)if(list->item(i)->data(Qt::UserRole).toString()==wanted)return list->item(i)->data(Qt::UserRole+1).toJsonObject();return QJsonObject{};};
        assert(fieldGeometry("left_text")==beforeLeft&&fieldGeometry("right_text")==beforeRight&&redo->isEnabled());redo->click();
        assert(fieldGeometry("left_text")==afterLeft&&fieldGeometry("right_text")==afterRight);
        designer->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    const auto revision=findNativeDocument(db,"form",name);assert(revision);const auto positions=QJsonDocument::fromJson(revision->definition.toUtf8()).object().value("field_layout").toObject();
    assert(positions.value("left_text").toObject()==geometry(1000,300,1800,450)&&positions.value("right_text").toObject()==geometry(1000,1200,1800,450));
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    {
        AccessFormPreview preview(stored->name,stored->layout,stored->code,db);preview.show();QApplication::processEvents();
        auto root=makePreviewFormObject(preview);
        for(const auto* field:{"left_text","right_text"}){
            auto control=root->objectItem(field).object;assert(control&&control->member("Left",{}).number==1000&&control->member("Width",{}).number==1800&&control->member("Height",{}).number==450);
        }
        assert(preview.findChild<QLineEdit*>("access-control-left_text")->text()=="ALIGNED_LEFT");
        assert(preview.findChild<QLineEdit*>("access-control-right_text")->text()=="ALIGNED_RIGHT");assert(preview.close());
    }
    assert(window.deleteDatabaseObject(2,name).value("error").toInt()==0);
    const QString reportName="Native aligned report";
    QTimer::singleShot(0,&window,[&]{
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-report-designer");
        designer->findChild<QLineEdit*>("native-report-name")->setText(reportName);
        designer->findChild<QPlainTextEdit*>("native-report-sql")->setPlainText("SELECT left_text,right_text FROM native_alignment_rows");
        QTimer::singleShot(0,designer,[&]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-form-layout-designer");
            auto* view=dialog->findChild<QGraphicsView*>("native-form-layout-canvas");assert(view);QApplication::processEvents();
            const auto beforeLeft=rect(view,"left_text"),beforeRight=rect(view,"right_text");assert(beforeLeft.top()==30&&beforeRight.top()==30&&beforeRight.height()==270);
            const auto drag=[&](QPointF from,QPointF to){
                const auto start=view->mapFromScene(from),end=view->mapFromScene(to);auto* viewport=view->viewport();
                assert(viewport->rect().contains(start)&&viewport->rect().contains(end));QTest::mousePress(viewport,Qt::LeftButton,Qt::NoModifier,start);
                QMouseEvent move(QEvent::MouseMove,QPointF(end),QPointF(viewport->mapToGlobal(end)),Qt::NoButton,Qt::LeftButton,Qt::NoModifier);QApplication::sendEvent(viewport,&move);
                QTest::mouseRelease(viewport,Qt::LeftButton,Qt::NoModifier,end);QApplication::processEvents();
            };
            const auto start=QPointF(beforeRight.left()+600,beforeRight.top()+105);drag(start,start+QPointF(0,300));
            auto* right=box(view,"right_text");assert(right&&right->geometry().top()==330);
            const auto corner=right->pos()+right->rect().bottomRight()-QPointF(45,45);drag(corner,corner+QPointF(0,150));assert(right->geometry().height()==420);
            select(view,"left_text","right_text");command(dialog,"native-layout-align-top");command(dialog,"native-layout-size-tallest");
            assert(rect(view,"left_text")==QRect(beforeLeft.x(),30,beforeLeft.width(),420)&&rect(view,"right_text")==QRect(beforeRight.x(),30,beforeRight.width(),420));
            dialog->findChild<QDialogButtonBox*>("native-form-layout-buttons")->button(QDialogButtonBox::Ok)->click();
        });
        designer->findChild<QPushButton*>("native-report-visual-layout")->click();designer->findChild<QPushButton*>("native-report-save")->click();
    });action(window,"+ Bericht")->trigger();
    const auto reportRevision=findNativeDocument(db,"report",reportName);assert(reportRevision);
    const auto reportPositions=QJsonDocument::fromJson(reportRevision->definition.toUtf8()).object().value("field_layout").toObject();
    for(const auto* field:{"left_text","right_text"})assert(reportPositions.value(field).toObject().value("top").toInt()==30&&reportPositions.value(field).toObject().value("height").toInt()==420);
    const auto savedReport=loadNativeStoredReport(db,reportName);assert(savedReport);
    // The stored native report carries its SQL separately. Open it through
    // DoCmd, which binds the actual saved source before the preview runs.
    {NativeStandardModuleHost host(&window,db,[]{});auto commands=host.applicationObject()->member("DoCmd",{}).object;assert(commands);
        commands->member("OpenReport",{VbaValue::string(reportName.toStdString()),VbaValue::integer(2)});
        AccessFormPreview* preview=nullptr;for(const auto& document:AccessFormPreview::projectDocuments(db))if(document&&document->documentName()==reportName)preview=document;
        assert(preview&&preview->hasDataSource());QTemporaryDir output;assert(output.isValid());const auto pdf=output.filePath("aligned.pdf");assert(preview->exportReportPdf(pdf));
        const auto textTool=QStandardPaths::findExecutable("pdftotext");if(!textTool.isEmpty()){QProcess read;read.start(textTool,{"-layout",pdf,"-"});assert(read.waitForFinished(5000)&&read.exitCode()==0);const auto text=read.readAllStandardOutput();assert(text.contains("ALIGNED_LEFT")&&text.contains("ALIGNED_RIGHT"));}
        commands->member("Close",{VbaValue::integer(3),VbaValue::string(reportName.toStdString()),VbaValue::integer(2)});
    }
    assert(window.deleteDatabaseObject(3,reportName).value("error").toInt()==0);
    assert(sql.exec("SELECT left_text,right_text FROM native_alignment_rows WHERE id=1")&&sql.next()&&sql.value(0).toString()=="ALIGNED_LEFT"&&sql.value(1).toString()=="ALIGNED_RIGHT");sql.finish();
    assert(sql.exec("DROP TABLE native_alignment_rows"));sql.finish();
}

void testNativeReportDesignerHistory(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE history_report_a(id INTEGER PRIMARY KEY, label TEXT, qty INTEGER)"));
    assert(query.exec("CREATE TABLE history_report_b(id INTEGER PRIMARY KEY, label TEXT, qty INTEGER)"));
    assert(query.exec("INSERT INTO history_report_a VALUES(1,'HISTORY_A',10)"));
    assert(query.exec("INSERT INTO history_report_b VALUES(1,'HISTORY_B',20)"));query.finish();
    const QString name="Native report history",sourceA="SELECT label,qty FROM history_report_a",sourceB="SELECT label,qty FROM history_report_b";
    const auto persisted=[&]{const auto revision=findNativeDocument(db,"report",name);assert(revision);return QJsonDocument::fromJson(revision->definition.toUtf8()).object();};
    QJsonObject baseline;
    QTimer::singleShot(0,&window,[&]{
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-report-designer");
        auto* title=designer->findChild<QLineEdit*>("native-report-title");auto* source=designer->findChild<QPlainTextEdit*>("native-report-sql");
        auto* undo=designer->findChild<QPushButton*>("native-designer-undo");auto* redo=designer->findChild<QPushButton*>("native-designer-redo");assert(title&&source&&undo&&redo);
        auto* revert=designer->findChild<QPushButton*>("native-designer-revert");assert(revert&&!revert->isEnabled());
        designer->findChild<QLineEdit*>("native-report-name")->setText(name);title->setText("History title");source->setPlainText(sourceA);
        QTimer::singleShot(0,designer,[&]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-document-field-dialog");
            auto* grid=dialog->findChild<QTableWidget*>("native-document-fields-grid");int row=-1;
            for(int i=0;i<grid->rowCount();++i)if(grid->item(i,0)->text()=="label")row=i;
            assert(row>=0);grid->item(row,2)->setText("Original history caption");
            dialog->findChild<QDialogButtonBox*>("native-document-field-buttons")->button(QDialogButtonBox::Ok)->click();
        });designer->findChild<QPushButton*>("native-report-field-properties")->click();
        // Both actual captured source-specific geometry and a separate
        // modal group edit must survive/cancel independently.
        const auto layout=[&](int expectedTop,int delta,bool accept){
            QTimer::singleShot(0,designer,[&,expectedTop,delta,accept]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-form-layout-designer");
                auto* view=dialog->findChild<QGraphicsView*>("native-form-layout-canvas");assert(view);QApplication::processEvents();
                layout_designer::LayoutBox* item=nullptr;for(auto* child:view->scene()->items())if(child->data(0).toString()=="label")item=dynamic_cast<layout_designer::LayoutBox*>(child);
                assert(item&&item->geometry().top()==expectedTop);
                if(delta){
                    const auto from=item->pos()+QPointF(600,105),to=from+QPointF(0,delta);
                    const auto start=view->mapFromScene(from),end=view->mapFromScene(to);auto* viewport=view->viewport();
                    assert(viewport->rect().contains(start)&&viewport->rect().contains(end));
                    QTest::mousePress(viewport,Qt::LeftButton,Qt::NoModifier,start);QMouseEvent move(QEvent::MouseMove,QPointF(end),QPointF(viewport->mapToGlobal(end)),Qt::NoButton,Qt::LeftButton,Qt::NoModifier);
                    QApplication::sendEvent(viewport,&move);QTest::mouseRelease(viewport,Qt::LeftButton,Qt::NoModifier,end);assert(item->geometry().top()==expectedTop+delta);
                }
                dialog->findChild<QDialogButtonBox*>("native-form-layout-buttons")->button(accept?QDialogButtonBox::Ok:QDialogButtonBox::Cancel)->click();
            });designer->findChild<QPushButton*>("native-report-visual-layout")->click();
        };
        layout(30,300,true);
        const auto save=[&]{QApplication::setActiveWindow(designer);designer->activateWindow();title->setFocus();QTest::keyClick(title,Qt::Key_S,Qt::ControlModifier);QApplication::processEvents();assert(designer->isVisible()&&!designer->isWindowModified());};
        save();baseline=persisted();
        assert(baseline.value("sql").toString()==sourceA&&baseline.value("field_captions").toObject().value("label").toString()=="Original history caption");
        assert(baseline.value("field_layout").toObject().value("label").toObject().value("top").toInt()==330);
        layout(330,150,true);assert(designer->isWindowModified()&&persisted()==baseline);undo->click();assert(!designer->isWindowModified());layout(330,0,false);
        redo->click();assert(designer->isWindowModified());layout(480,0,false);undo->click();assert(!designer->isWindowModified());
        const auto group=[&](int count,bool add){
            QTimer::singleShot(0,designer,[&,count,add]{
                auto* modal=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(modal&&modal->objectName()=="native-report-group-designer");
                auto* grid=modal->findChild<QTableWidget*>("native-report-groups-list");assert(grid&&grid->rowCount()==count);
                if(add){modal->findChild<QPushButton*>("native-report-group-add")->click();qobject_cast<QComboBox*>(grid->cellWidget(0,0))->setCurrentText("label");}
                modal->findChild<QDialogButtonBox*>("native-report-group-buttons")->button(add?QDialogButtonBox::Ok:QDialogButtonBox::Cancel)->click();
            });designer->findChild<QPushButton*>("native-report-group-design")->click();
        };
        group(0,true);assert(designer->isWindowModified()&&persisted()==baseline);undo->click();assert(!designer->isWindowModified());group(0,false);
        redo->click();assert(designer->isWindowModified());group(1,false);undo->click();assert(!designer->isWindowModified());
        // History captures raw text, never tries to compile incomplete SQL.
        source->setPlainText("SELECT FROM");undo->click();assert(source->toPlainText()==sourceA&&!designer->isWindowModified());
        redo->click();assert(source->toPlainText()=="SELECT FROM"&&designer->isWindowModified()&&persisted()==baseline);undo->click();assert(source->toPlainText()==sourceA);
        source->setPlainText(sourceB);assert(designer->isWindowModified());save();assert(!redo->isEnabled());
        const auto savedB=persisted();assert(savedB.value("sql").toString()==sourceB&&!savedB.contains("field_layout"));
        undo->click();assert(source->toPlainText()==sourceA&&designer->isWindowModified()&&persisted()==savedB);layout(330,0,false);
        redo->click();assert(source->toPlainText()==sourceB&&!designer->isWindowModified()&&persisted()==savedB);
        undo->click();assert(source->toPlainText()==sourceA);save();const auto restored=persisted();
        assert(restored.value("sql").toString()==sourceA&&restored.value("field_layout")==baseline.value("field_layout")&&restored.value("field_captions")==baseline.value("field_captions"));
        // The original Access 2003 undo list holds the last 20 actions.
        for(int i=1;i<=22;++i){title->setText(QString("History step %1").arg(i));layout(330,0,false);}
        for(int i=22;i>2;--i){assert(undo->isEnabled());undo->click();assert(title->text()==QString("History step %1").arg(i-1));}
        assert(!undo->isEnabled()&&redo->isEnabled()&&persisted()==restored);
        for(int i=3;i<=22;++i){assert(redo->isEnabled());redo->click();assert(title->text()==QString("History step %1").arg(i));}
        assert(!redo->isEnabled());title->setText("History title");save();
        assert(persisted().value("title").toString()=="History title"&&!revert->isEnabled());
        const auto savedBeforeRevert=persisted();
        group(0,true);title->setText("Unsaved report title");source->setPlainText("SELECT FROM");auto* code=designer->findChild<QPlainTextEdit*>("native-report-vba");assert(code);code->setPlainText("unfinished report VBA");
        assert(designer->isWindowModified()&&revert->isEnabled()&&persisted()==savedBeforeRevert);
        revert->click();assert(title->text()=="History title"&&source->toPlainText()==sourceA&&code->toPlainText().isEmpty());
        assert(!designer->isWindowModified()&&!revert->isEnabled()&&!undo->isEnabled()&&!redo->isEnabled()&&persisted()==savedBeforeRevert);
        group(0,false);layout(330,0,false);
        designer->reject();
    });action(window,"+ Bericht")->trigger();
    NativeStandardModuleHost host(&window,db,[]{});auto commands=host.applicationObject()->member("DoCmd",{}).object;assert(commands);
    commands->member("OpenReport",{VbaValue::string(name.toStdString()),VbaValue::integer(2)});
    AccessFormPreview* report=nullptr;for(const auto& document:AccessFormPreview::projectDocuments(db))if(document&&document->documentName()==name)report=document;
    assert(report&&report->hasDataSource());QTemporaryDir output;assert(output.isValid());const auto pdf=output.filePath("history.pdf");assert(report->exportReportPdf(pdf));
    const auto textTool=QStandardPaths::findExecutable("pdftotext");if(!textTool.isEmpty()){
        QProcess reader;reader.start(textTool,{"-layout",pdf,"-"});assert(reader.waitForFinished(5000)&&reader.exitCode()==0);const auto text=reader.readAllStandardOutput();
        assert(text.contains("Original history caption")&&text.contains("HISTORY_A")&&!text.contains("HISTORY_B"));
    }
    commands->member("Close",{VbaValue::integer(3),VbaValue::string(name.toStdString()),VbaValue::integer(2)});
    assert(window.deleteDatabaseObject(3,name).value("error").toInt()==0);
    for(const auto* table:{"history_report_a","history_report_b"}){assert(query.exec(QString("SELECT count(*) FROM ")+table)&&query.next()&&query.value(0).toInt()==1);query.finish();assert(query.exec(QString("DROP TABLE ")+table));query.finish();}
}

void testNativeFormDesignerRevert(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE revert_form_a(id INTEGER PRIMARY KEY, label TEXT)"));
    assert(query.exec("CREATE TABLE revert_form_b(id INTEGER PRIMARY KEY, label TEXT)"));
    assert(query.exec("INSERT INTO revert_form_a VALUES(1,'REVERT_A')"));
    assert(query.exec("INSERT INTO revert_form_b VALUES(1,'REVERT_B')"));query.finish();
    const QString name="Native form revert",baselineCode="Public Sub SavedProcedure()\nEnd Sub\n";
    QTimer::singleShot(0,&window,[&]{
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-form-designer");
        auto* title=designer->findChild<QLineEdit*>("native-form-caption");auto* source=designer->findChild<QComboBox*>("native-form-source");
        auto* code=designer->findChild<QPlainTextEdit*>("native-form-vba");auto* revert=designer->findChild<QPushButton*>("native-designer-revert");
        auto* undo=designer->findChild<QPushButton*>("native-designer-undo");auto* redo=designer->findChild<QPushButton*>("native-designer-redo");assert(title&&source&&code&&revert&&undo&&redo&&!revert->isEnabled());
        designer->findChild<QLineEdit*>("native-form-name")->setText(name);source->setCurrentText("revert_form_a");title->setText("Saved form caption");code->setPlainText(baselineCode);
        auto* list=designer->findChild<QListWidget*>("native-form-fields");assert(list);const QJsonObject geometry{{"left",1500},{"top",300},{"width",1500},{"height",300}};
        for(int i=0;i<list->count();++i){auto* item=list->item(i);const auto field=item->data(Qt::UserRole).toString();item->setCheckState(field=="label"?Qt::Checked:Qt::Unchecked);if(field=="label")item->setData(Qt::UserRole+1,geometry);}
        const auto save=[&]{QApplication::setActiveWindow(designer);designer->activateWindow();title->setFocus();QTest::keyClick(title,Qt::Key_S,Qt::ControlModifier);QApplication::processEvents();assert(designer->isVisible()&&!designer->isWindowModified());};
        const auto persisted=[&]{auto revision=findNativeDocument(db,"form",name);assert(revision);return revision->definition;};
        save();const auto baseline=persisted();assert(!revert->isEnabled());
        const auto fieldGeometry=[&]{for(int i=0;i<list->count();++i)if(list->item(i)->data(Qt::UserRole).toString()=="label"){assert(list->item(i)->checkState()==Qt::Checked);return list->item(i)->data(Qt::UserRole+1).toJsonObject();}return QJsonObject{};};
        assert(fieldGeometry()==geometry);
        title->setText("Unsaved form caption");source->setCurrentText("revert_form_b");code->setPlainText("unfinished VBA");assert(revert->isEnabled());revert->click();
        assert(title->text()=="Saved form caption"&&source->currentText()=="revert_form_a"&&code->toPlainText()==baselineCode&&fieldGeometry()==geometry);
        assert(!designer->isWindowModified()&&!revert->isEnabled()&&!undo->isEnabled()&&!redo->isEnabled()&&persisted()==baseline);
        // A newer catalog definition must never be treated as the old
        // locally saved revision; refusal preserves the current draft.
        auto external=QJsonDocument::fromJson(baseline.toUtf8()).object();external.insert("caption","External synthetic edit");
        QSqlQuery update(db);const auto setDefinition=[&](const QString& value){assert(update.prepare("UPDATE _la_objects SET definition=? WHERE kind='form' AND name=?"));update.addBindValue(value);update.addBindValue(name);assert(update.exec()&&update.numRowsAffected()==1);update.finish();};
        const auto externalJson=QString::fromUtf8(QJsonDocument(external).toJson(QJsonDocument::Compact));setDefinition(externalJson);
        title->setText("Keep this draft");assert(revert->isEnabled());revert->click();
        assert(title->text()=="Keep this draft"&&designer->isWindowModified()&&persisted()==externalJson);
        assert(designer->findChild<QLabel*>("native-designer-history-status")->text().contains("geändert"));
        setDefinition(baseline);revert->click();assert(title->text()=="Saved form caption"&&!designer->isWindowModified()&&persisted()==baseline);
        // The form now has the same 20-step bound as the report.
        for(int i=1;i<=21;++i){
            title->setText(QString("Form step %1").arg(i));
            // Modal entry flushes the pending editor changes, so each
            // operation is distinct without depending on timer scheduling.
            QTimer::singleShot(0,designer,[]{auto* modal=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(modal&&modal->objectName()=="native-form-layout-designer");modal->findChild<QDialogButtonBox*>("native-form-layout-buttons")->button(QDialogButtonBox::Cancel)->click();});
            designer->findChild<QPushButton*>("native-form-visual-layout")->click();
        }
        for(int i=21;i>1;--i){assert(undo->isEnabled());undo->click();assert(title->text()==QString("Form step %1").arg(i-1));}
        assert(!undo->isEnabled()&&redo->isEnabled()&&revert->isEnabled());revert->click();
        assert(title->text()=="Saved form caption"&&!undo->isEnabled()&&!redo->isEnabled()&&!designer->isWindowModified()&&persisted()==baseline);
        designer->reject();
    });action(window,"+ Formular")->trigger();
    const auto stored=loadNativeStoredForm(db,name);assert(stored);AccessFormPreview preview(stored->name,stored->layout,stored->code,db);
    assert(preview.findChild<QLineEdit*>("access-control-label")->text()=="REVERT_A"&&preview.close());
    assert(window.deleteDatabaseObject(2,name).value("error").toInt()==0);
    for(const auto* table:{"revert_form_a","revert_form_b"}){assert(query.exec(QString("SELECT count(*) FROM ")+table)&&query.next()&&query.value(0).toInt()==1);query.finish();assert(query.exec(QString("DROP TABLE ")+table));query.finish();}
}

void testNativeQueryReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE [manual source]([row id] INTEGER PRIMARY KEY,[Value] TEXT,[other] TEXT)"));
    assert(sql.exec("INSERT INTO [manual source] VALUES(1,'A','x'),(2,'B','x'),(3,'A',NULL),(4,'B','y'),(5,'C','z')"));sql.finish();
    const QString original="SELECT [Value] AS [Label], [row id] FROM [manual source] WHERE ((([manual source].[row id])>=2) AND ([other] Is Not Null)) ORDER BY [Value] DESC, [row id] ASC;";
    const auto reversed=nativeQueryDesignFromSql(db,original);assert(reversed&&reversed->state.value("table").toString()=="manual source");
    const auto rows=reversed->state.value("fields").toArray();assert(rows.size()==3&&rows[0].toObject().value("alias").toString()=="Label"&&rows[0].toObject().value("sort").toInt()==2);
    assert(rows[1].toObject().value("criteria").toString()==">= 2"&&rows[1].toObject().value("sort").toInt()==1);
    assert(!rows[2].toObject().value("visible").toBool()&&rows[2].toObject().value("criteria").toString()=="IS NOT NULL");
    const auto compareSql=[&](const QString& candidate,const QString& reference){
        QSqlQuery actual(db),expected(db);assert(actual.exec(compileAccessQuery(candidate).sql)&&expected.exec(reference));int count=0;
        while(expected.next()){assert(actual.next());for(int i=0;i<expected.record().count();++i)assert(actual.value(i)==expected.value(i));++count;}
        assert(!actual.next());return count;
    };
    assert(compareSql(reversed->sql,"SELECT [Value] AS [Label],[row id] FROM [manual source] WHERE [row id]>=2 AND other IS NOT NULL ORDER BY [Value] DESC,[row id] ASC")==3);
    const auto hidden=nativeQueryDesignFromSql(db,"SELECT [Value],[row id] FROM [manual source] ORDER BY [other] ASC,[Value] DESC,[row id]");
    assert(hidden&&compareSql(hidden->sql,"SELECT [Value],[row id] FROM [manual source] ORDER BY other ASC,[Value] DESC,[row id] ASC")==5);
    const auto distinct=nativeQueryDesignFromSql(db,"SELECT DISTINCT [Value] FROM [manual source] ORDER BY [Value]");assert(distinct&&distinct->state.value("distinct").toBool());
    const auto top=nativeQueryDesignFromSql(db,"SELECT TOP 2 [row id] FROM [manual source] ORDER BY [row id] DESC");assert(top&&top->state.value("top").toInt()==2);
    const auto grouped=nativeQueryDesignFromSql(db,"SELECT [Value] FROM [manual source] GROUP BY [Value] ORDER BY [Value]");assert(grouped&&grouped->state.value("totals").toBool()&&compareSql(grouped->sql,"SELECT [Value] FROM [manual source] GROUP BY [Value] ORDER BY [Value]")==3);
    for(const auto* unsupported:{
        "SELECT *, [Value] FROM [manual source]",
        "SELECT [Value],[row id] FROM [manual source] ORDER BY [row id],[Value]",
        "SELECT [Value] FROM [manual source] WHERE ([row id]>1 OR [row id]<3) AND [other] IS NOT NULL",
        "SELECT [Value] FROM [manual source] WHERE [row id]>1 AND [row id]<3",
        "SELECT [Value] AS [other] FROM [manual source] ORDER BY [other]",
        "SELECT [Value] FROM [manual source] AS m",
        "SELECT [Value] FROM [manual source] UNION SELECT [Value] FROM [manual source]",
        "SELECT [Value] FROM [manual source] WHERE [row id] IN (SELECT [row id] FROM [manual source])",
        "SELECT [missing] FROM [manual source]",
        "SELECT [Value] FROM [manual source]; DELETE FROM [manual source]"
    })assert(!nativeQueryDesignFromSql(db,unsupported));

    const QString queryName="Manual reverse query";QString changed;
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(queryName);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");auto* design=editor->findChild<QPushButton*>("native-query-design");assert(source&&design);
        const QString unsupported="SELECT *, [Value] FROM [manual source]";source->setPlainText(unsupported);
        QTimer::singleShot(0,editor,[&]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
            assert(dialog->findChild<QLabel*>("native-query-builder-source-notice")&&dialog->findChild<QComboBox*>("native-query-builder-source")->currentIndex()<0);
            assert(!dialog->findChild<QPushButton*>("native-query-builder-apply")->isEnabled());dialog->reject();
        });design->click();assert(source->toPlainText()==unsupported);source->setPlainText(original);
        const auto open=[&](bool modify){
            QTimer::singleShot(0,editor,[&,modify]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
                assert(!dialog->findChild<QLabel*>("native-query-builder-source-notice")&&dialog->findChild<QComboBox*>("native-query-builder-source")->currentText()=="manual source");
                auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==3);
                assert(grid->item(0,1)->text()=="Value"&&grid->item(0,2)->text()=="Label"&&grid->item(0,0)->checkState()==Qt::Checked);
                assert(grid->item(1,1)->text()=="row id"&&grid->item(1,4)->text()==">= 2"&&qobject_cast<QComboBox*>(grid->cellWidget(1,3))->currentIndex()==1);
                assert(grid->item(2,1)->text()=="other"&&grid->item(2,0)->checkState()==Qt::Unchecked&&grid->item(2,4)->text()=="IS NOT NULL");
                if(modify)grid->item(1,4)->setText(">= 4");
                auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
            });design->click();
        };
        const auto save=[&]{QApplication::setActiveWindow(editor);editor->activateWindow();source->setFocus();QTest::keyClick(source,Qt::Key_S,Qt::ControlModifier);QApplication::processEvents();assert(editor->isVisible()&&!editor->isWindowModified());};
        const auto persisted=[&]{auto revision=findNativeDocument(db,"query",queryName);assert(revision);return QJsonDocument::fromJson(revision->definition.toUtf8()).object();};
        open(false);assert(source->toPlainText()==original);save();const auto first=persisted();
        assert(first.value("sql").toString()==original&&first.value("visual_query").toObject().value("design").toObject().value("table").toString()=="manual source");
        open(true);changed=source->toPlainText();assert(changed!=original&&compareSql(changed,"SELECT [Value] AS [Label],[row id] FROM [manual source] WHERE [row id]>=4 AND other IS NOT NULL ORDER BY [Value] DESC,[row id] ASC")==2);
        auto* grid=editor->findChild<QTableView*>();editor->findChild<QPushButton*>("native-query-run")->click();assert(grid&&grid->model()->rowCount()==2&&grid->model()->headerData(0,Qt::Horizontal).toString()=="Label"&&grid->model()->index(0,0).data().toString()=="C"&&grid->model()->index(1,1).data().toInt()==4);
        save();assert(persisted().value("sql").toString()==changed);editor->reject();
    });action(window,"+ Abfrage")->trigger();
    const auto queryRevision=findNativeDocument(db,"query",queryName);assert(queryRevision&&QJsonDocument::fromJson(queryRevision->definition.toUtf8()).object().value("sql").toString()==changed);

    // The form and report source editors use the same verified reverse path.
    const auto sourceCheck=[&](QDialog* editor,QPushButton* design){
        QTimer::singleShot(0,editor,[&]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
            assert(dialog->findChild<QComboBox*>("native-query-builder-source")->currentText()=="manual source");
            auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(fields&&fields->item(0,1)->text()=="row id"&&fields->item(1,1)->text()=="Value");
            assert(dialog->findChild<QPushButton*>("native-query-builder-apply")->isEnabled());dialog->findChild<QPushButton*>("native-query-builder-apply")->click();
        });design->click();
    };
    const QString formSql="SELECT [row id],[Value] FROM [manual source] WHERE [row id]>=2 ORDER BY [row id]";
    const QString formName="Reverse source form",reportName="Reverse source report";
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-form-designer");
        editor->findChild<QLineEdit*>("native-form-name")->setText(formName);auto* source=editor->findChild<QComboBox*>("native-form-source");source->setCurrentText(formSql);
        sourceCheck(editor,editor->findChild<QPushButton*>("native-form-source-design"));assert(source->currentText()==formSql);
        editor->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-report-designer");
        editor->findChild<QLineEdit*>("native-report-name")->setText(reportName);auto* source=editor->findChild<QPlainTextEdit*>("native-report-sql");source->setPlainText(formSql);
        sourceCheck(editor,editor->findChild<QPushButton*>("native-report-source-design"));assert(source->toPlainText()==formSql);
        editor->findChild<QPushButton*>("native-report-save")->click();
    });action(window,"+ Bericht")->trigger();
    NativeStandardModuleHost host(&window,db,[]{});auto commands=host.applicationObject()->member("DoCmd",{}).object;assert(commands);
    commands->member("OpenForm",{VbaValue::string(formName.toStdString())});AccessFormPreview* form=nullptr;
    for(const auto& doc:AccessFormPreview::projectDocuments(db))if(doc&&doc->documentName()==formName)form=doc;
    assert(form&&form->hasDataSource()&&form->findChild<QLineEdit*>("access-control-row id")->text()=="2");
    commands->member("Close",{VbaValue::integer(2),VbaValue::string(formName.toStdString()),VbaValue::integer(2)});
    commands->member("OpenReport",{VbaValue::string(reportName.toStdString()),VbaValue::integer(2)});AccessFormPreview* report=nullptr;
    for(const auto& doc:AccessFormPreview::projectDocuments(db))if(doc&&doc->documentName()==reportName)report=doc;
    assert(report&&report->hasDataSource());QTemporaryDir output;assert(output.isValid());assert(report->exportReportPdf(output.filePath("reverse-source.pdf")));
    commands->member("Close",{VbaValue::integer(3),VbaValue::string(reportName.toStdString()),VbaValue::integer(2)});
    assert(window.deleteDatabaseObject(2,formName).value("error").toInt()==0&&window.deleteDatabaseObject(3,reportName).value("error").toInt()==0&&window.deleteDatabaseObject(1,queryName).value("error").toInt()==0);
    assert(sql.exec("SELECT count(*) FROM [manual source]")&&sql.next()&&sql.value(0).toInt()==5);sql.finish();assert(sql.exec("DROP TABLE [manual source]"));sql.finish();
}

void testNativeQueryJoinReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE reverse_parent(id INTEGER PRIMARY KEY, code TEXT, label TEXT)"));
    assert(sql.exec("CREATE TABLE reverse_child(owner INTEGER, code TEXT, marker TEXT)"));
    assert(sql.exec("CREATE TABLE reverse_extra(owner INTEGER, flag TEXT)"));
    assert(sql.exec("INSERT INTO reverse_parent VALUES(1,'A','one'),(2,'B','two'),(3,'C','three')"));
    assert(sql.exec("INSERT INTO reverse_child VALUES(1,'A','child_one'),(1,'B','mismatch'),(2,'B','child_two'),(4,'D','orphan')"));
    assert(sql.exec("INSERT INTO reverse_extra VALUES(1,'flag_one')"));sql.finish();
    const auto compareSql=[&](const QString& candidate,const QString& reference){
        QSqlQuery actual(db),expected(db);assert(actual.exec(compileAccessQuery(candidate).sql)&&expected.exec(reference));int count=0;
        while(expected.next()){assert(actual.next());for(int i=0;i<expected.record().count();++i)assert(actual.value(i)==expected.value(i));++count;}
        assert(!actual.next());return count;
    };
    const QString nested="SELECT [reverse_parent].[id], [c].[marker], [e].[flag] FROM ([reverse_parent] LEFT JOIN [reverse_child] AS [c] ON (([reverse_parent].[id]=[c].[owner]) AND ([c].[code]=[reverse_parent].[code]))) LEFT JOIN [reverse_extra] AS [e] ON [c].[owner]=[e].[owner] ORDER BY [reverse_parent].[id];";
    const QString reference="SELECT p.id,c.marker,e.flag FROM reverse_parent AS p LEFT JOIN reverse_child AS c ON p.id=c.owner AND p.code=c.code LEFT JOIN reverse_extra AS e ON c.owner=e.owner ORDER BY p.id";
    const auto nestedDesign=nativeQueryDesignFromSql(db,nested);assert(nestedDesign&&compareSql(nestedDesign->sql,reference)==3);
    const auto joins=nestedDesign->state.value("joins").toArray();assert(joins.size()==2);
    const auto first=joins[0].toObject(),second=joins[1].toObject();assert(first.value("kind").toString()=="LEFT"&&first.value("alias").toString()=="c"&&first.value("conditions").toArray().size()==2&&second.value("alias").toString()=="e");
    assert(first.value("conditions").toArray()[1].toObject().value("left_table").toString()=="reverse_parent");
    const auto inner=nativeQueryDesignFromSql(db,"SELECT reverse_parent.id,reverse_child.marker FROM reverse_parent INNER JOIN reverse_child ON reverse_parent.id=reverse_child.owner AND reverse_parent.code=reverse_child.code ORDER BY reverse_parent.id");
    assert(inner&&compareSql(inner->sql,"SELECT p.id,c.marker FROM reverse_parent p INNER JOIN reverse_child c ON p.id=c.owner AND p.code=c.code ORDER BY p.id")==2);
    const auto right=nativeQueryDesignFromSql(db,"SELECT reverse_parent.id,reverse_child.marker FROM reverse_parent RIGHT JOIN reverse_child ON reverse_child.owner=reverse_parent.id AND reverse_child.code=reverse_parent.code ORDER BY reverse_child.marker");
    assert(right&&compareSql(right->sql,"SELECT p.id,c.marker FROM reverse_parent p RIGHT JOIN reverse_child c ON c.owner=p.id AND c.code=p.code ORDER BY c.marker")==4);
    const auto reversedOperator=nativeQueryDesignFromSql(db,"SELECT reverse_parent.id,reverse_child.marker FROM reverse_parent INNER JOIN reverse_child ON reverse_child.owner>reverse_parent.id ORDER BY reverse_parent.id,reverse_child.marker");
    assert(reversedOperator&&reversedOperator->state.value("joins").toArray()[0].toObject().value("conditions").toArray()[0].toObject().value("operator").toString()=="<");
    assert(compareSql(reversedOperator->sql,"SELECT p.id,c.marker FROM reverse_parent p INNER JOIN reverse_child c ON c.owner>p.id ORDER BY p.id,c.marker")==4);
    for(const auto* unsupported:{
        "SELECT code FROM reverse_parent INNER JOIN reverse_child ON reverse_parent.id=reverse_child.owner",
        "SELECT reverse_parent.id FROM reverse_parent INNER JOIN reverse_child ON reverse_parent.id=reverse_child.owner OR reverse_parent.code=reverse_child.code",
        "SELECT reverse_parent.id FROM reverse_parent INNER JOIN reverse_child ON reverse_parent.id=reverse_parent.id",
        "SELECT reverse_parent.id FROM reverse_parent INNER JOIN reverse_child AS reverse_parent ON reverse_parent.id=reverse_parent.owner",
        "SELECT p.id FROM reverse_parent AS p INNER JOIN reverse_child c ON p.id=c.owner",
        "SELECT reverse_parent.id FROM reverse_parent LEFT JOIN (reverse_child INNER JOIN reverse_extra ON reverse_child.owner=reverse_extra.owner) ON reverse_parent.id=reverse_child.owner"
    })assert(!nativeQueryDesignFromSql(db,unsupported));

    const QString name="Native recovered join";
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(name);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(nested);
        const auto open=[&](bool modify){
            QTimer::singleShot(0,editor,[&,modify]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
                assert(dialog->findChild<QComboBox*>("native-query-builder-source")->currentText()=="reverse_parent");
                auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(fields&&fields->item(0,1)->data(Qt::UserRole+2).toString()=="reverse_parent"&&fields->item(1,1)->data(Qt::UserRole+2).toString()=="c"&&fields->item(2,1)->data(Qt::UserRole+2).toString()=="e");
                QTimer::singleShot(0,dialog,[&]{
                    auto* joinsDialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(joinsDialog&&joinsDialog->objectName()=="native-query-joins");
                    const auto preview=joinsDialog->findChild<QPlainTextEdit*>("native-query-join-sql")->toPlainText();assert(preview.count("LEFT JOIN")==2&&preview.contains("[c].[owner]")&&preview.contains("[c].[code]")&&preview.contains("[e].[owner]"));
                    joinsDialog->reject();
                });dialog->findChild<QPushButton*>("native-query-builder-joins")->click();
                if(modify)fields->item(0,4)->setText(">=2");
                auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
            });editor->findChild<QPushButton*>("native-query-design")->click();
        };
        open(false);assert(source->toPlainText()==nested);
        open(true);assert(source->toPlainText()!=nested&&compareSql(source->toPlainText(),"SELECT p.id,c.marker,e.flag FROM reverse_parent p LEFT JOIN reverse_child c ON p.id=c.owner AND p.code=c.code LEFT JOIN reverse_extra e ON c.owner=e.owner WHERE p.id>=2 ORDER BY p.id")==2);
        editor->findChild<QPushButton*>("native-query-run")->click();auto* result=editor->findChild<QTableView*>();assert(result&&result->model()->rowCount()==2&&result->model()->index(0,0).data().toInt()==2&&result->model()->index(1,0).data().toInt()==3);
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    const auto revision=findNativeDocument(db,"query",name);assert(revision);
    const auto saved=QJsonDocument::fromJson(revision->definition.toUtf8()).object();assert(saved.value("visual_query").toObject().value("design").toObject().value("joins").toArray().size()==2);
    assert(window.deleteDatabaseObject(1,name).value("error").toInt()==0);
    for(const auto* table:{"reverse_parent","reverse_child","reverse_extra"}){assert(sql.exec(QString("DROP TABLE ")+table));sql.finish();}
}

void testNativeQueryTotalsReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE reverse_totals(category TEXT,amount INTEGER,qty INTEGER,active INTEGER)"));
    assert(sql.exec("INSERT INTO reverse_totals VALUES('A',10,1,1),('A',20,2,1),('A',99,9,0),('B',5,3,1),('B',7,4,1),('B',NULL,NULL,1)"));sql.finish();
    const auto compareSql=[&](const QString& candidate,const QString& reference){
        QSqlQuery actual(db),expected(db);assert(actual.exec(compileAccessQuery(candidate).sql)&&expected.exec(reference));int count=0;
        while(expected.next()){assert(actual.next());for(int i=0;i<expected.record().count();++i)assert(actual.value(i)==expected.value(i));++count;}
        assert(!actual.next());return count;
    };
    const QString query="SELECT category, Sum(amount) AS total, Count(qty) AS entries FROM reverse_totals WHERE active=1 GROUP BY category HAVING Sum(amount)>10 ORDER BY category";
    const auto totals=nativeQueryDesignFromSql(db,query);assert(totals&&totals->state.value("totals").toBool());
    const auto fields=totals->state.value("fields").toArray();assert(fields.size()==4);
    assert(fields[0].toObject().value("total").toString()=="Group By"&&fields[1].toObject().value("total").toString()=="Sum"&&fields[1].toObject().value("criteria").toString()=="> 10"&&fields[2].toObject().value("total").toString()=="Count");
    assert(fields[3].toObject().value("total").toString()=="Where"&&!fields[3].toObject().value("visible").toBool()&&fields[3].toObject().value("criteria").toString()=="= 1");
    assert(compareSql(totals->sql,"SELECT category,SUM(amount) AS total,COUNT(qty) AS entries FROM reverse_totals WHERE active=1 GROUP BY category HAVING SUM(amount)>10 ORDER BY category")==2);
    const auto global=nativeQueryDesignFromSql(db,"SELECT Count(qty) AS entries FROM reverse_totals WHERE active=1");assert(global&&compareSql(global->sql,"SELECT COUNT(qty) AS entries FROM reverse_totals WHERE active=1")==1);
    const auto hidden=nativeQueryDesignFromSql(db,"SELECT Sum(amount) AS total FROM reverse_totals GROUP BY category ORDER BY category");assert(hidden&&compareSql(hidden->sql,"SELECT SUM(amount) AS total FROM reverse_totals GROUP BY category ORDER BY category")==2);
    const auto aggregateSort=nativeQueryDesignFromSql(db,"SELECT category,Sum(amount) AS total FROM reverse_totals WHERE active=1 GROUP BY category ORDER BY Sum(amount) DESC");assert(aggregateSort&&compareSql(aggregateSort->sql,"SELECT category,SUM(amount) AS total FROM reverse_totals WHERE active=1 GROUP BY category ORDER BY SUM(amount) DESC")==2);
    for(const auto* unsupported:{
        "SELECT Count(*) AS n FROM reverse_totals",
        "SELECT Sum(amount) AS total FROM reverse_totals WHERE amount>qty",
        "SELECT category, active,Sum(amount) AS total FROM reverse_totals GROUP BY active,category",
        "SELECT category,Sum(amount) AS total FROM reverse_totals GROUP BY category HAVING total>10",
        "SELECT category,Sum(amount+Now()) AS total FROM reverse_totals GROUP BY category",
        "SELECT category,First(Sum(amount)) AS total FROM reverse_totals GROUP BY category"
    })assert(!nativeQueryDesignFromSql(db,unsupported));
    auto dao=makeDaoDatabase(db);
    dao->member("CreateQueryDef",{VbaValue::string("ReverseSavedTotalsSource"),VbaValue::string("SELECT category,amount,qty,active FROM reverse_totals")});
    const QString savedSource="SELECT category,Sum(amount) AS total,Count(qty) AS entries FROM ReverseSavedTotalsSource WHERE active=1 GROUP BY category HAVING Sum(amount)>10 ORDER BY category;";
    const auto saved=nativeQueryDesignFromSql(db,savedSource);assert(saved&&saved->state.value("table").toString()=="ReverseSavedTotalsSource");
    assert(compareSql(saved->sql,"SELECT category,SUM(amount) AS total,COUNT(qty) AS entries FROM reverse_totals WHERE active=1 GROUP BY category HAVING SUM(amount)>10 ORDER BY category")==2);
    const QString name="Native recovered totals";
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(name);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(savedSource);
        const auto open=[&](bool modify){
            QTimer::singleShot(0,editor,[&,modify]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
                assert(dialog->findChild<QComboBox*>("native-query-builder-source")->currentText()=="ReverseSavedTotalsSource");
                auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(fields&&fields->rowCount()==4);
                assert(fields->item(0,1)->data(Qt::UserRole+1).toString()=="Group By"&&fields->item(1,1)->data(Qt::UserRole+1).toString()=="Sum"&&fields->item(2,1)->data(Qt::UserRole+1).toString()=="Count"&&fields->item(3,1)->data(Qt::UserRole+1).toString()=="Where");
                QTimer::singleShot(0,dialog,[&]{
                    auto* modal=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(modal&&modal->objectName()=="native-query-totals");
                    assert(modal->findChild<QCheckBox*>("native-query-totals-enabled")->isChecked());auto* grid=modal->findChild<QTableWidget*>("native-query-total-fields");
                    assert(grid&&qobject_cast<QComboBox*>(grid->cellWidget(1,1))->currentText()=="Sum"&&qobject_cast<QComboBox*>(grid->cellWidget(3,1))->currentText()=="Where");modal->reject();
                });dialog->findChild<QPushButton*>("native-query-builder-totals")->click();
                if(modify)fields->item(1,4)->setText(">20");
                auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
            });editor->findChild<QPushButton*>("native-query-design")->click();
        };
        open(false);assert(source->toPlainText()==savedSource);open(true);assert(source->toPlainText()!=savedSource);
        assert(compareSql(source->toPlainText(),"SELECT category,SUM(amount) AS total,COUNT(qty) AS entries FROM reverse_totals WHERE active=1 GROUP BY category HAVING SUM(amount)>20 ORDER BY category")==1);
        editor->findChild<QPushButton*>("native-query-run")->click();auto* result=editor->findChild<QTableView*>();assert(result&&result->model()->rowCount()==1&&result->model()->index(0,0).data().toString()=="A"&&result->model()->index(0,1).data().toDouble()==30.0&&result->model()->index(0,2).data().toInt()==2);
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    const auto revision=findNativeDocument(db,"query",name);assert(revision&&QJsonDocument::fromJson(revision->definition.toUtf8()).object().value("visual_query").toObject().value("design").toObject().value("totals").toBool());
    assert(window.deleteDatabaseObject(1,name).value("error").toInt()==0&&window.deleteDatabaseObject(1,"ReverseSavedTotalsSource").value("error").toInt()==0);
    assert(installAccessQueryViews(db)>=0);assert(sql.exec("SELECT count(*) FROM reverse_totals")&&sql.next()&&sql.value(0).toInt()==6);sql.finish();assert(sql.exec("DROP TABLE reverse_totals"));sql.finish();
}

void testNativeQueryCriteriaReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE reverse_criteria(id INTEGER PRIMARY KEY,category TEXT,amount INTEGER,active INTEGER)"));
    assert(sql.exec("INSERT INTO reverse_criteria VALUES(1,'A',10,1),(2,'A',20,0),(3,'B',5,1),(4,'B',7,0),(5,'C',NULL,1),(6,'D',15,1),(7,'A',NULL,1)"));sql.finish();
    const auto compareSql=[&](const QString& candidate,const QString& reference){
        QSqlQuery actual(db),expected(db);assert(actual.exec(compileAccessQuery(candidate).sql)&&expected.exec(reference));int count=0;
        while(expected.next()){assert(actual.next());for(int i=0;i<expected.record().count();++i)assert(actual.value(i)==expected.value(i));++count;}
        assert(!actual.next());return count;
    };
    const QString original="SELECT id,category FROM reverse_criteria WHERE ((category IN ('A','D') AND amount BETWEEN 10 AND 20) OR (category='B' AND active=1) OR amount IS NULL) ORDER BY id;";
    const auto recovered=nativeQueryDesignFromSql(db,original);assert(recovered&&recovered->state.value("groups").toInt()==3);
    const auto fields=recovered->state.value("fields").toArray();assert(fields.size()==4);
    assert(fields[1].toObject().value("criteria").toString()=="IN ('A', 'D')"&&fields[1].toObject().value("or_criteria").toArray()[0].toString()=="= 'B'");
    assert(fields[2].toObject().value("criteria").toString()=="BETWEEN 10 AND 20"&&fields[2].toObject().value("or_criteria").toArray()[0].toString().isEmpty()&&fields[2].toObject().value("or_criteria").toArray()[1].toString()=="IS NULL");
    assert(fields[3].toObject().value("criteria").toString().isEmpty()&&fields[3].toObject().value("or_criteria").toArray()[0].toString()=="= 1");
    assert(compareSql(recovered->sql,original)==6);
    const auto repeated=nativeQueryDesignFromSql(db,"SELECT id FROM reverse_criteria WHERE id<2 OR id>5 ORDER BY id");assert(repeated&&compareSql(repeated->sql,"SELECT id FROM reverse_criteria WHERE id<2 OR id>5 ORDER BY id")==3);
    const auto precedence=nativeQueryDesignFromSql(db,"SELECT id FROM reverse_criteria WHERE category='A' OR category='B' AND active=1 ORDER BY id");assert(precedence&&compareSql(precedence->sql,"SELECT id FROM reverse_criteria WHERE category='A' OR category='B' AND active=1 ORDER BY id")==4);
    const auto totals=nativeQueryDesignFromSql(db,"SELECT category,Sum(amount) AS total FROM reverse_criteria GROUP BY category HAVING Sum(amount)>25 OR Sum(amount)<13 ORDER BY category");
    assert(totals&&compareSql(totals->sql,"SELECT category,SUM(amount) AS total FROM reverse_criteria GROUP BY category HAVING SUM(amount)>25 OR SUM(amount)<13 ORDER BY category")==2);
    for(const auto* unsupported:{
        "SELECT id FROM reverse_criteria WHERE (category='A' OR category='B') AND active=1",
        "SELECT id FROM reverse_criteria WHERE id>1 AND id<5",
        "SELECT id FROM reverse_criteria WHERE id IN (SELECT id FROM reverse_criteria)",
        "SELECT id FROM reverse_criteria WHERE id BETWEEN 1 AND active",
        "SELECT id FROM reverse_criteria WHERE id=1 OR id=2 OR id=3 OR id=4 OR id=5 OR id=6 OR id=7 OR id=8 OR id=9",
        "SELECT category,Sum(amount) AS total FROM reverse_criteria WHERE active=1 GROUP BY category HAVING Sum(amount)>25 OR Sum(amount)<13"
    })assert(!nativeQueryDesignFromSql(db,unsupported));
    const QString name="Native recovered criteria";
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(name);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(original);
        const auto open=[&](bool modify){
            QTimer::singleShot(0,editor,[&,modify]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
                auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==4&&grid->columnCount()==7);
                assert(grid->item(1,4)->text()=="IN ('A', 'D')"&&grid->item(1,5)->text()=="= 'B'"&&grid->item(2,6)->text()=="IS NULL");
                if(modify)grid->item(3,5)->setText("= 0");
                auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
            });editor->findChild<QPushButton*>("native-query-design")->click();
        };
        open(false);assert(source->toPlainText()==original);open(true);assert(source->toPlainText()!=original);
        assert(compareSql(source->toPlainText(),"SELECT id,category FROM reverse_criteria WHERE (category IN ('A','D') AND amount BETWEEN 10 AND 20) OR (category='B' AND active=0) OR amount IS NULL ORDER BY id")==6);
        editor->findChild<QPushButton*>("native-query-run")->click();auto* result=editor->findChild<QTableView*>();assert(result&&result->model()->rowCount()==6&&result->model()->index(2,0).data().toInt()==4);
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    const auto revision=findNativeDocument(db,"query",name);assert(revision&&QJsonDocument::fromJson(revision->definition.toUtf8()).object().value("visual_query").toObject().value("design").toObject().value("groups").toInt()==3);
    assert(window.deleteDatabaseObject(1,name).value("error").toInt()==0);
    assert(sql.exec("SELECT count(*) FROM reverse_criteria")&&sql.next()&&sql.value(0).toInt()==7);sql.finish();assert(sql.exec("DROP TABLE reverse_criteria"));
}

void testNativeQueryCalculatedReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE Rückgabe(id INTEGER PRIMARY KEY,Betrag INTEGER,Kategorie TEXT)"));
    assert(sql.exec("INSERT INTO Rückgabe VALUES(1,10,'A'),(2,20,'B'),(3,NULL,'C'),(4,-5,'A')"));sql.finish();
    const auto compareSql=[&](const QString& candidate,const QString& reference){
        QSqlQuery actual(db),expected(db);assert(actual.exec(compileAccessQuery(candidate).sql)&&expected.exec(reference));int count=0;
        while(expected.next()){assert(actual.next());for(int i=0;i<expected.record().count();++i)assert(actual.value(i)==expected.value(i));++count;}
        assert(!actual.next());return count;
    };
    const QString name="Native calculated recovered";
    const QString original="SELECT id, IIf([Betrag] Is Null,0,[Betrag]*2) AS Ergebnis, [Kategorie] & '-' AS Kennung FROM Rückgabe WHERE id>0 ORDER BY id;";
    const auto recovered=nativeQueryDesignFromSql(db,original);assert(recovered);
    const auto fields=recovered->state.value("fields").toArray();
    assert(fields.size()==3&&fields[0].toObject().value("name").toString()=="id");
    assert(fields[1].toObject().value("expression").toString()=="IIf([Betrag] Is Null,0,[Betrag]*2)"&&fields[1].toObject().value("alias").toString()=="Ergebnis");
    assert(fields[2].toObject().value("expression").toString()=="[Kategorie] & '-'"&&fields[2].toObject().value("alias").toString()=="Kennung");
    assert(compareSql(recovered->sql,"SELECT id,CASE WHEN Betrag IS NULL THEN 0 ELSE Betrag*2 END AS Ergebnis,Kategorie||'-' AS Kennung FROM Rückgabe WHERE id>0 ORDER BY id")==4);
    const auto unicode=nativeQueryDesignFromSql(db,"SELECT Rückgabe.Betrag AS Größe FROM Rückgabe ORDER BY id");assert(unicode&&compareSql(unicode->sql,"SELECT Betrag AS Größe FROM Rückgabe ORDER BY id")==4);
    const auto arithmetic=nativeQueryDesignFromSql(db,"SELECT id, (Betrag+2)*3 AS Wert FROM Rückgabe ORDER BY id");assert(arithmetic&&compareSql(arithmetic->sql,"SELECT id,(Betrag+2)*3 AS Wert FROM Rückgabe ORDER BY id")==4);
    assert(sql.exec("CREATE TABLE reverse_calc_join(id INTEGER PRIMARY KEY,note TEXT)"));assert(sql.exec("INSERT INTO reverse_calc_join VALUES(1,'one'),(6,'six')"));sql.finish();
    const auto joined=nativeQueryDesignFromSql(db,"SELECT Rückgabe.id, Rückgabe.Betrag*2 AS Wert FROM Rückgabe LEFT JOIN reverse_calc_join ON Rückgabe.id=reverse_calc_join.id ORDER BY Rückgabe.id");
    assert(joined&&compareSql(joined->sql,"SELECT Rückgabe.id,Rückgabe.Betrag*2 AS Wert FROM Rückgabe LEFT JOIN reverse_calc_join ON Rückgabe.id=reverse_calc_join.id ORDER BY Rückgabe.id")==4);
    for(const auto* unsupported:{
        "SELECT reverse_calc_join.id, Rückgabe.Betrag*2 AS Wert FROM Rückgabe RIGHT JOIN reverse_calc_join ON Rückgabe.id=reverse_calc_join.id",
        "SELECT Betrag*2 FROM Rückgabe",
        "SELECT id,Now() AS Uhr FROM Rückgabe",
        "SELECT id,[Forms]![Any]![Value].Tag AS Feld FROM Rückgabe",
        "SELECT id, (SELECT Betrag FROM Rückgabe) AS Wert FROM Rückgabe",
        "SELECT Kategorie, Betrag*2 AS Wert FROM Rückgabe GROUP BY Kategorie,Betrag",
        "SELECT Betrag*2 AS Wert FROM Rückgabe ORDER BY Wert",
        "SELECT Count(*) AS Gesamt FROM Rückgabe"
    })assert(!nativeQueryDesignFromSql(db,unsupported));
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(name);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(original);
        const auto open=[&](bool modify){
            QTimer::singleShot(0,editor,[&,modify]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
                auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==5);
                assert(grid->item(3,1)->text()=="Betrag"&&grid->item(3,0)->checkState()==Qt::Unchecked&&grid->item(4,1)->text()=="Kategorie"&&grid->item(4,0)->checkState()==Qt::Unchecked);
                assert(grid->item(1,1)->data(Qt::UserRole).toBool()&&grid->item(1,1)->text()=="IIf([Betrag] Is Null,0,[Betrag]*2)"&&grid->item(1,2)->text()=="Ergebnis");
                assert(grid->item(2,1)->data(Qt::UserRole).toBool()&&grid->item(2,2)->text()=="Kennung");
                if(modify)grid->item(1,1)->setText("IIf([Betrag] Is Null,0,[Betrag]*3)");
                auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
            });editor->findChild<QPushButton*>("native-query-design")->click();
        };
        open(false);assert(source->toPlainText()==original);open(true);assert(source->toPlainText()!=original);
        assert(compareSql(source->toPlainText(),"SELECT id,CASE WHEN Betrag IS NULL THEN 0 ELSE Betrag*3 END AS Ergebnis,Kategorie||'-' AS Kennung FROM Rückgabe WHERE id>0 ORDER BY id")==4);
        editor->findChild<QPushButton*>("native-query-run")->click();auto* result=editor->findChild<QTableView*>();assert(result&&result->model()->rowCount()==4&&result->model()->index(1,1).data().toInt()==60&&result->model()->index(2,1).data().toInt()==0);
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    const auto revision=findNativeDocument(db,"query",name);assert(revision&&QJsonDocument::fromJson(revision->definition.toUtf8()).object().value("visual_query").toObject().value("design").toObject().value("fields").toArray()[1].toObject().value("expression").toString()=="IIf([Betrag] Is Null,0,[Betrag]*3)");
    assert(window.deleteDatabaseObject(1,name).value("error").toInt()==0);
    assert(sql.exec("SELECT count(*) FROM Rückgabe")&&sql.next()&&sql.value(0).toInt()==4);sql.finish();assert(sql.exec("DROP TABLE reverse_calc_join"));assert(sql.exec("DROP TABLE Rückgabe"));
}

void testNativeQueryRightJoinBudget(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE reverse_budget_l(id INTEGER4 PRIMARY KEY)"));
    assert(sql.exec("CREATE TABLE reverse_budget_r(id INTEGER4 PRIMARY KEY)"));
    assert(sql.exec("WITH RECURSIVE seq(n) AS (VALUES(1) UNION ALL SELECT n+1 FROM seq WHERE n<2000) INSERT INTO reverse_budget_r SELECT n FROM seq"));
    assert(sql.exec("INSERT INTO reverse_budget_l SELECT id FROM reverse_budget_r WHERE id%2=0"));sql.finish();
    const QString name="Native recovered right join";
    const QString sourceSql="SELECT reverse_budget_r.id AS rid,IIf(reverse_budget_l.id=reverse_budget_r.id,1,0) AS matched FROM reverse_budget_l RIGHT JOIN reverse_budget_r ON reverse_budget_l.id=reverse_budget_r.id ORDER BY reverse_budget_r.id";
    const auto recovered=nativeQueryDesignFromSql(db,sourceSql);assert(recovered);
    const auto originalPlan=compileAccessQuery(sourceSql),canonicalPlan=compileAccessQuery(recovered->sql);
    assert(!originalPlan.rightJoinSql.isEmpty()&&!canonicalPlan.rightJoinSql.isEmpty()&&recovered->state.value("joins").toArray()[0].toObject().value("kind").toString()=="RIGHT");
    const auto original=executeAccessQueryPlan(db,originalPlan,{}),canonical=executeAccessQueryPlan(db,canonicalPlan,{});
    assert(original.columns==canonical.columns&&original.columnTypes==canonical.columnTypes&&original.rows==canonical.rows&&canonical.rows.size()==2000);
    for(int row=0;row<2000;++row)assert(canonical.rows[row][0].toInt()==row+1&&canonical.rows[row][1].toInt()==((row+1)%2==0?1:0));
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(name);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(sourceSql);
        QTimer::singleShot(0,editor,[&]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
            auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==3&&grid->item(1,1)->data(Qt::UserRole).toBool());
            QTimer::singleShot(0,dialog,[&]{
                auto* joins=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(joins&&joins->objectName()=="native-query-joins");
                assert(joins->findChild<QPlainTextEdit*>("native-query-join-sql")->toPlainText().contains("RIGHT JOIN"));joins->reject();
            });dialog->findChild<QPushButton*>("native-query-builder-joins")->click();
            grid->item(1,1)->setText("IIf(reverse_budget_l.id=reverse_budget_r.id,2,0)");
            auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
        });editor->findChild<QPushButton*>("native-query-design")->click();
        assert(source->toPlainText()!=sourceSql&&!compileAccessQuery(source->toPlainText()).rightJoinSql.isEmpty());
        editor->findChild<QPushButton*>("native-query-run")->click();auto* result=editor->findChild<QTableView*>();assert(result&&result->model()->rowCount()==2000&&result->model()->index(1,1).data().toInt()==2&&result->model()->index(1998,1).data().toInt()==0);
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    const auto revision=findNativeDocument(db,"query",name);assert(revision&&QJsonDocument::fromJson(revision->definition.toUtf8()).object().value("visual_query").toObject().value("design").toObject().value("joins").toArray()[0].toObject().value("kind").toString()=="RIGHT");
    assert(window.deleteDatabaseObject(1,name).value("error").toInt()==0);assert(sql.exec("DROP TABLE reverse_budget_l"));assert(sql.exec("DROP TABLE reverse_budget_r"));
}

void testNativeQueryWildcardReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE reverse_star(id INTEGER PRIMARY KEY,note TEXT,amount INTEGER)"));
    assert(sql.exec("INSERT INTO reverse_star VALUES(1,'A',10),(2,'B',20),(3,'C',NULL)"));sql.finish();
    const auto compareSql=[&](const QString& candidate,const QString& reference){
        QSqlQuery actual(db),expected(db);assert(actual.exec(compileAccessQuery(candidate).sql)&&expected.exec(reference));int count=0;assert(actual.record().count()==expected.record().count());
        for(int i=0;i<actual.record().count();++i)assert(actual.record().fieldName(i)==expected.record().fieldName(i));
        while(expected.next()){assert(actual.next());for(int i=0;i<expected.record().count();++i)assert(actual.value(i)==expected.value(i));++count;}
        assert(!actual.next());return count;
    };
    const QString original="SELECT DISTINCTROW * FROM reverse_star WHERE id>1 ORDER BY id;";
    const auto recovered=nativeQueryDesignFromSql(db,original);assert(recovered);
    const auto fields=recovered->state.value("fields").toArray();assert(fields.size()==2&&fields[0].toObject().value("wildcard").toString()=="all"&&fields[1].toObject().value("criteria").toString()=="> 1"&&!fields[1].toObject().value("visible").toBool());
    assert(compareSql(recovered->sql,"SELECT * FROM reverse_star WHERE id>1 ORDER BY id")==2);
    const auto qualified=nativeQueryDesignFromSql(db,"SELECT reverse_star.* FROM reverse_star ORDER BY id");
    assert(qualified&&qualified->state.value("fields").toArray()[0].toObject().value("wildcard").toString()=="source"&&compareSql(qualified->sql,"SELECT * FROM reverse_star ORDER BY id")==3);
    const auto distinct=nativeQueryDesignFromSql(db,"SELECT DISTINCT * FROM reverse_star ORDER BY id");
    assert(distinct&&compareSql(distinct->sql,"SELECT DISTINCT * FROM reverse_star ORDER BY id")==3);
    for(const auto* unsupported:{
        "SELECT *,note FROM reverse_star",
        "SELECT foreign_table.* FROM reverse_star",
        "SELECT * FROM reverse_star GROUP BY id",
        "SELECT * FROM reverse_star UNION SELECT * FROM reverse_star"
    })assert(!nativeQueryDesignFromSql(db,unsupported));
    auto dao=makeDaoDatabase(db);dao->member("CreateQueryDef",{VbaValue::string("ReverseStarSource"),VbaValue::string("SELECT id,note,amount FROM reverse_star")});
    const auto saved=nativeQueryDesignFromSql(db,"SELECT ReverseStarSource.* FROM ReverseStarSource ORDER BY id");
    assert(saved&&compareSql(saved->sql,"SELECT id,note,amount FROM reverse_star ORDER BY id")==3);
    const QString name="Native recovered wildcard";QString edited;
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(name);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(original);
        const auto open=[&](bool modify){
            QTimer::singleShot(0,editor,[&,modify]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
                auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==4&&grid->item(0,1)->text()=="*"&&grid->item(0,0)->checkState()==Qt::Checked&&!qobject_cast<QComboBox*>(grid->cellWidget(0,3))->isEnabled());
                assert(grid->item(1,1)->text()=="id"&&grid->item(1,0)->checkState()==Qt::Unchecked&&grid->item(1,4)->text()=="> 1"&&!(grid->item(0,4)->flags()&Qt::ItemIsEditable));
                assert(grid->item(2,0)->checkState()==Qt::Unchecked&&grid->item(3,0)->checkState()==Qt::Unchecked);
                if(modify)grid->item(1,4)->setText("> 2");
                auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
            });editor->findChild<QPushButton*>("native-query-design")->click();
        };
        open(false);assert(source->toPlainText()==original);open(true);edited=source->toPlainText();assert(edited!=original&&edited.contains("SELECT DISTINCTROW *",Qt::CaseInsensitive));
        assert(compareSql(edited,"SELECT * FROM reverse_star WHERE id>2 ORDER BY id")==1);
        editor->findChild<QPushButton*>("native-query-run")->click();auto* result=editor->findChild<QTableView*>();assert(result&&result->model()->rowCount()==1&&result->model()->columnCount()==3&&result->model()->index(0,0).data().toInt()==3);
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    const auto revision=findNativeDocument(db,"query",name);assert(revision&&QJsonDocument::fromJson(revision->definition.toUtf8()).object().value("visual_query").toObject().value("design").toObject().value("fields").toArray()[0].toObject().value("wildcard").toString()=="all");
    assert(sql.exec("ALTER TABLE reverse_star ADD COLUMN extra TEXT DEFAULT 'new'"));sql.finish();
    const auto grown=executeAccessQueryPlan(db,compileAccessQuery(edited),{});assert(grown.rows.size()==1&&grown.columns.size()==4&&grown.columns[3]=="extra"&&grown.rows[0][3].toString()=="new");
    const auto afterGrowth=nativeQueryDesignFromSql(db,edited);assert(afterGrowth&&afterGrowth->state.value("fields").toArray()[0].toObject().value("wildcard").toString()=="all");
    // Native authoring adds a real wildcard rather than a frozen field list.
    QTimer::singleShot(0,&window,[&]{
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
        dialog->findChild<QComboBox*>("native-query-builder-source")->setCurrentText("reverse_star");
        auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==4);
        dialog->findChild<QPushButton*>("native-query-builder-wildcard-add")->click();
        assert(grid->rowCount()==5&&grid->item(4,1)->text()=="*"&&grid->item(4,0)->checkState()==Qt::Checked);
        for(int i=0;i<4;++i)assert(grid->item(i,0)->checkState()==Qt::Unchecked);
        auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
    });
    const auto authored=editNativeQueryDesign(&window,db,{},[]{});assert(authored&&authored->sql.contains("SELECT *",Qt::CaseInsensitive)&&compareSql(authored->sql,"SELECT * FROM reverse_star")==3);
    assert(window.deleteDatabaseObject(1,name).value("error").toInt()==0&&window.deleteDatabaseObject(1,"ReverseStarSource").value("error").toInt()==0);
    assert(installAccessQueryViews(db)>=0);assert(sql.exec("DROP TABLE reverse_star"));
}

void testNativeQueryCalculatedTotalsReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE reverse_agg(id INTEGER PRIMARY KEY,category TEXT,amount INTEGER,qty INTEGER,marker TEXT)"));
    assert(sql.exec("INSERT INTO reverse_agg VALUES(1,'A',10,2,'first A'),(2,'A',20,3,'last A'),(3,'B',7,4,'first B'),(4,'B',NULL,2,'last B')"));sql.finish();
    const QString name="Native calculated totals";
    const QString original="SELECT DISTINCTROW category,Sum(amount*qty) AS total,Last(marker) AS final FROM reverse_agg GROUP BY category ORDER BY category;";
    const auto recovered=nativeQueryDesignFromSql(db,original);assert(recovered);
    const auto fields=recovered->state.value("fields").toArray();assert(fields.size()==3&&recovered->state.value("distinctRow").toBool()&&recovered->state.value("totals").toBool());
    assert(fields[1].toObject().value("expression").toString()=="amount*qty"&&fields[1].toObject().value("total").toString()=="Sum"&&fields[2].toObject().value("total").toString()=="Last");
    const auto before=executeAccessQueryPlan(db,compileAccessQuery(original),{}),after=executeAccessQueryPlan(db,compileAccessQuery(recovered->sql),{});
    assert(before.columns==after.columns&&before.columnTypes==after.columnTypes&&before.rows==after.rows&&after.rows.size()==2);
    assert(after.rows[0][0].toString()=="A"&&after.rows[0][1].toDouble()==80&&after.rows[0][2].toString()=="last A");
    assert(after.rows[1][0].toString()=="B"&&after.rows[1][1].toDouble()==28&&after.rows[1][2].toString()=="last B");
    const auto first=nativeQueryDesignFromSql(db,"SELECT category,First(marker) AS initial FROM reverse_agg GROUP BY category ORDER BY category");assert(first&&first->state.value("fields").toArray()[1].toObject().value("total").toString()=="First");
    const auto firstRows=executeAccessQueryPlan(db,compileAccessQuery(first->sql),{});assert(firstRows.rows.size()==2&&firstRows.rows[0][1].toString()=="first A"&&firstRows.rows[1][1].toString()=="first B");
    const auto top=nativeQueryDesignFromSql(db,"SELECT TOP 1 category,Last(id) AS latest FROM reverse_agg GROUP BY category ORDER BY Last(id) DESC");assert(top);
    const auto topRows=executeAccessQueryPlan(db,compileAccessQuery(top->sql),{});assert(topRows.rows.size()==1&&topRows.rows[0][0].toString()=="B"&&topRows.rows[0][1].toInt()==4);
    for(const auto* unsupported:{
        "SELECT category,Sum(amount*Now()) AS total FROM reverse_agg GROUP BY category",
        "SELECT category,Sum(Sum(amount)) AS total FROM reverse_agg GROUP BY category",
        "SELECT category,Sum(amount+qty) FROM reverse_agg GROUP BY category",
        "SELECT category,amount*qty AS total FROM reverse_agg GROUP BY category,amount,qty",
        "SELECT Count(*) AS count_all FROM reverse_agg"
    })assert(!nativeQueryDesignFromSql(db,unsupported));
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(name);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(original);
        QTimer::singleShot(0,editor,[&]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
            auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==6&&grid->item(1,1)->text()=="amount*qty"&&grid->item(1,1)->data(Qt::UserRole+1).toString()=="Sum");
            QTimer::singleShot(0,dialog,[&]{
                auto* totals=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(totals&&totals->objectName()=="native-query-totals");
                auto* modes=totals->findChild<QTableWidget*>("native-query-total-fields");
                assert(modes&&qobject_cast<QComboBox*>(modes->cellWidget(1,1))->currentText()=="Sum"&&qobject_cast<QComboBox*>(modes->cellWidget(2,1))->currentText()=="Last");
                assert(qobject_cast<QComboBox*>(modes->cellWidget(2,1))->findText("First")>=0);totals->reject();
            });dialog->findChild<QPushButton*>("native-query-builder-totals")->click();
            grid->item(1,1)->setText("amount*qty*2");auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
        });editor->findChild<QPushButton*>("native-query-design")->click();
        assert(source->toPlainText()!=original&&source->toPlainText().contains("DISTINCTROW"));
        editor->findChild<QPushButton*>("native-query-run")->click();auto* result=editor->findChild<QTableView*>();assert(result&&result->model()->rowCount()==2&&result->model()->index(0,1).data().toDouble()==160&&result->model()->index(1,1).data().toDouble()==56&&result->model()->index(1,2).data().toString()=="last B");
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    const auto revision=findNativeDocument(db,"query",name);assert(revision&&QJsonDocument::fromJson(revision->definition.toUtf8()).object().value("visual_query").toObject().value("design").toObject().value("fields").toArray()[1].toObject().value("expression").toString()=="amount*qty*2");
    assert(window.deleteDatabaseObject(1,name).value("error").toInt()==0);assert(sql.exec("DROP TABLE reverse_agg"));
}

void testNativeQueryCalculatedGroupingReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE reverse_grouped(stamp DATETIME,amount INTEGER,active INTEGER)"));
    assert(sql.exec("INSERT INTO reverse_grouped VALUES('2025-01-03 12:00:00',10,-1),('2025-01-14 08:00:00',20,-1),('2025-02-01 09:00:00',7,-1),('2025-02-05 13:01:00',80,0),('2024-12-10 10:00:00',5,-1)"));sql.finish();
    const QString name="Native calculated grouping";
    const QString original="SELECT DISTINCTROW Format$([stamp],'yyyy') AS Jahr,Format$([stamp],'mm') AS Monat,Sum(IIf([active],[amount],0)) AS Summe FROM reverse_grouped GROUP BY FORMAT$([stamp], 'yyyy'),Format$([stamp],'mm') ORDER BY Format$([stamp],'yyyy') DESC, Format$([stamp],'mm') DESC;";
    const auto recovered=nativeQueryDesignFromSql(db,original);assert(recovered);
    const auto fields=recovered->state.value("fields").toArray();assert(fields.size()==3&&recovered->state.value("totals").toBool());
    assert(fields[0].toObject().value("expression").toString()=="Format$([stamp],'yyyy')"&&fields[0].toObject().value("total").toString()=="Group By"&&fields[0].toObject().value("sort").toInt()==2);
    assert(fields[1].toObject().value("expression").toString()=="Format$([stamp],'mm')"&&fields[1].toObject().value("sort").toInt()==2&&fields[2].toObject().value("total").toString()=="Sum");
    const auto before=executeAccessQueryPlan(db,compileAccessQuery(original),{}),after=executeAccessQueryPlan(db,compileAccessQuery(recovered->sql),{});
    assert(before.columns==after.columns&&before.columnTypes==after.columnTypes&&before.rows==after.rows&&after.rows.size()==3);
    const auto compareIndependent=[&](const auto& rows,int multiplier){
        QSqlQuery expected(db);assert(expected.exec("SELECT strftime('%Y',stamp),strftime('%m',stamp),SUM(CASE WHEN active<>0 THEN amount ELSE 0 END) FROM reverse_grouped GROUP BY strftime('%Y',stamp),strftime('%m',stamp) ORDER BY 1 DESC,2 DESC"));
        for(const auto& row:rows){assert(expected.next());assert(row[0].toString()==expected.value(0).toString()&&row[1].toString()==expected.value(1).toString()&&row[2].toDouble()==expected.value(2).toDouble()*multiplier);}assert(!expected.next());
    };
    compareIndependent(after.rows,1);
    const auto aggregateOrder=nativeQueryDesignFromSql(db,"SELECT Format$([stamp],'yyyy') AS Jahr,Sum(amount*2) AS total FROM reverse_grouped GROUP BY Format$([stamp],'yyyy') ORDER BY Sum(amount*2) DESC");
    assert(aggregateOrder&&aggregateOrder->state.value("fields").toArray()[1].toObject().value("sort").toInt()==2);
    for(const auto* unsupported:{
        "SELECT Format$([stamp],'yyyy') AS Jahr,Sum(amount) AS total FROM reverse_grouped GROUP BY Format$([stamp],'YYYY')",
        "SELECT Sum(amount) AS total FROM reverse_grouped GROUP BY Format$([stamp],'yyyy') ORDER BY Format$([stamp],'mm')",
        "SELECT Format$([stamp],'yyyy') AS Jahr,Format$([stamp],'mm') AS Monat,Sum(amount) AS total FROM reverse_grouped GROUP BY Format$([stamp],'mm'),Format$([stamp],'yyyy')",
        "SELECT Format$([stamp],'yyyy') AS Jahr,Sum(amount) AS total FROM reverse_grouped GROUP BY Format$([stamp],'yyyy') ORDER BY Jahr",
        "SELECT Format$([stamp],'yyyy') AS Jahr,Sum(amount) AS total FROM reverse_grouped GROUP BY Format$([stamp],'yyyy') ORDER BY Sum(amount*2)"
    })assert(!nativeQueryDesignFromSql(db,unsupported));
    QString edited;
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(name);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(original);
        const auto open=[&](bool modify){
            QTimer::singleShot(0,editor,[&,modify]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
                auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==6);
                assert(grid->item(0,1)->text()=="Format$([stamp],'yyyy')"&&grid->item(0,1)->data(Qt::UserRole+1).toString()=="Group By"&&qobject_cast<QComboBox*>(grid->cellWidget(0,3))->currentIndex()==2);
                assert(grid->item(1,1)->data(Qt::UserRole+1).toString()=="Group By"&&qobject_cast<QComboBox*>(grid->cellWidget(1,3))->currentIndex()==2&&grid->item(2,1)->data(Qt::UserRole+1).toString()=="Sum");
                if(modify)grid->item(2,1)->setText("IIf([active],[amount]*2,0)");
                auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
            });editor->findChild<QPushButton*>("native-query-design")->click();
        };
        open(false);assert(source->toPlainText()==original);open(true);edited=source->toPlainText();assert(edited!=original);
        const auto result=executeAccessQueryPlan(db,compileAccessQuery(edited),{});assert(result.rows.size()==3);compareIndependent(result.rows,2);
        editor->findChild<QPushButton*>("native-query-run")->click();auto* grid=editor->findChild<QTableView*>();assert(grid&&grid->model()->rowCount()==3&&grid->model()->index(0,2).data().toDouble()==14&&grid->model()->index(1,2).data().toDouble()==60);
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    const auto revision=findNativeDocument(db,"query",name);assert(revision&&QJsonDocument::fromJson(revision->definition.toUtf8()).object().value("visual_query").toObject().value("design").toObject().value("fields").toArray()[0].toObject().value("expression").toString()=="Format$([stamp],'yyyy')");
    assert(window.deleteDatabaseObject(1,name).value("error").toInt()==0);assert(sql.exec("DROP TABLE reverse_grouped"));
}

void testNativeQueryAliasExpressionReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE reverse_alias_totals(stamp DATETIME,amount INTEGER,category TEXT)"));
    assert(sql.exec("INSERT INTO reverse_alias_totals VALUES('2025-01-03 12:00:00',10,'A'),('2025-01-14 08:00:00',20,'B'),('2025-02-01 09:00:00',7,'A'),('2024-12-10 10:00:00',5,'C')"));sql.finish();
    const QString name="Native alias total expression";
    const QString original="SELECT Format$([stamp],'yyyy') AS Jahr, Format$([stamp],'mm') AS Monat, [Monat] & '.' & [Jahr] AS Periode, Sum(amount) AS Summe FROM reverse_alias_totals GROUP BY Format$([stamp],'yyyy'),Format$([stamp],'mm') ORDER BY Format$([stamp],'yyyy') DESC,Format$([stamp],'mm') DESC;";
    const auto recovered=nativeQueryDesignFromSql(db,original);assert(recovered);
    const auto fields=recovered->state.value("fields").toArray();assert(fields.size()==4&&fields[2].toObject().value("expression").toString()=="[Monat] & '.' & [Jahr]"&&fields[2].toObject().value("total").toString()=="Expression");
    const auto before=executeAccessQueryPlan(db,compileAccessQuery(original),{}),after=executeAccessQueryPlan(db,compileAccessQuery(recovered->sql),{});
    assert(before.columns==after.columns&&before.columnTypes==after.columnTypes&&before.rows==after.rows&&after.rows.size()==3);
    assert(after.rows[0][2].toString()=="02.2025"&&after.rows[1][2].toString()=="01.2025"&&after.rows[1][3].toDouble()==30);
    for(const auto* unsupported:{
        "SELECT [Monat] & '.' & [Jahr] AS Periode,Format$([stamp],'yyyy') AS Jahr,Format$([stamp],'mm') AS Monat,Sum(amount) AS total FROM reverse_alias_totals GROUP BY Format$([stamp],'yyyy'),Format$([stamp],'mm')",
        "SELECT Format$([stamp],'yyyy') AS Jahr, [Jahr] & [category] AS bad,Sum(amount) AS total FROM reverse_alias_totals GROUP BY Format$([stamp],'yyyy')",
        "SELECT Format$([stamp],'yyyy') AS category, [category] & 'x' AS collision,Sum(amount) AS total FROM reverse_alias_totals GROUP BY Format$([stamp],'yyyy')"
    })assert(!nativeQueryDesignFromSql(db,unsupported));
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(name);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(original);
        const auto open=[&](bool modify){
            QTimer::singleShot(0,editor,[&,modify]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
                auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==6);
                assert(grid->item(2,1)->text()=="[Monat] & '.' & [Jahr]"&&grid->item(2,1)->data(Qt::UserRole+1).toString()=="Expression");
                QTimer::singleShot(0,dialog,[&]{
                    auto* totals=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(totals&&totals->objectName()=="native-query-totals");
                    auto* modes=totals->findChild<QTableWidget*>("native-query-total-fields");assert(modes&&qobject_cast<QComboBox*>(modes->cellWidget(2,1))->currentText()=="Expression");totals->reject();
                });dialog->findChild<QPushButton*>("native-query-builder-totals")->click();
                if(modify)grid->item(2,1)->setText("[Jahr] & '-' & [Monat]");
                auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
            });editor->findChild<QPushButton*>("native-query-design")->click();
        };
        open(false);assert(source->toPlainText()==original);open(true);assert(source->toPlainText()!=original);
        const auto rows=executeAccessQueryPlan(db,compileAccessQuery(source->toPlainText()),{});assert(rows.rows.size()==3);
        QSqlQuery expected(db);assert(expected.exec("SELECT strftime('%Y',stamp)||'-'||strftime('%m',stamp),SUM(amount) FROM reverse_alias_totals GROUP BY strftime('%Y',stamp),strftime('%m',stamp) ORDER BY 1 DESC"));
        for(const auto& row:rows.rows){assert(expected.next()&&row[2].toString()==expected.value(0).toString()&&row[3].toDouble()==expected.value(1).toDouble());}assert(!expected.next());expected.finish();
        editor->findChild<QPushButton*>("native-query-run")->click();auto* grid=editor->findChild<QTableView*>();assert(grid&&grid->model()->rowCount()==3&&grid->model()->index(0,2).data().toString()=="2025-02");
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    const auto revision=findNativeDocument(db,"query",name);assert(revision&&QJsonDocument::fromJson(revision->definition.toUtf8()).object().value("visual_query").toObject().value("design").toObject().value("fields").toArray()[2].toObject().value("total").toString()=="Expression");
    assert(window.deleteDatabaseObject(1,name).value("error").toInt()==0);assert(sql.exec("DROP TABLE reverse_alias_totals"));
}

void testNativeQueryWrappedAggregateReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE reverse_wrapped(category TEXT,amount INTEGER,active INTEGER)"));
    assert(sql.exec("INSERT INTO reverse_wrapped VALUES('A',10,1),('A',15,1),('B',5,1),('C',NULL,1),('D',90,0)"));sql.finish();
    const QString name="Native wrapped aggregate";
    const QString original="SELECT category,Sum(amount) AS total FROM reverse_wrapped WHERE active=1 GROUP BY category HAVING (((Sum([amount])) Is Not Null) AND ((category)<>'D')) ORDER BY ((Sum(amount))) DESC;";
    const auto recovered=nativeQueryDesignFromSql(db,original);assert(recovered);
    const auto fields=recovered->state.value("fields").toArray();assert(fields.size()==3&&fields[1].toObject().value("total").toString()=="Sum"&&fields[1].toObject().value("criteria").toString()=="IS NOT NULL"&&fields[1].toObject().value("sort").toInt()==2);
    const auto originalRows=executeAccessQueryPlan(db,compileAccessQuery(original),{}),canonicalRows=executeAccessQueryPlan(db,compileAccessQuery(recovered->sql),{});
    assert(originalRows.columns==canonicalRows.columns&&originalRows.columnTypes==canonicalRows.columnTypes&&originalRows.rows==canonicalRows.rows&&canonicalRows.rows.size()==2);
    assert(canonicalRows.rows[0][0].toString()=="A"&&canonicalRows.rows[0][1].toDouble()==25&&canonicalRows.rows[1][1].toDouble()==5);
    const auto wrappedCount=nativeQueryDesignFromSql(db,"SELECT category,Count(amount) AS n FROM reverse_wrapped GROUP BY category HAVING (((Count(amount)))>0) ORDER BY category");
    assert(wrappedCount&&executeAccessQueryPlan(db,compileAccessQuery(wrappedCount->sql),{}).rows.size()==3);
    for(const auto* unsupported:{
        "SELECT category,Sum(amount) AS total FROM reverse_wrapped WHERE (Sum(amount))>1 GROUP BY category",
        "SELECT category,Sum(amount) AS total FROM reverse_wrapped GROUP BY category HAVING (Sum(amount)>1",
        "SELECT category,Sum(amount) AS total FROM reverse_wrapped GROUP BY category HAVING ((Sum(amount))>1 AND (Sum(amount))<30)"
    })assert(!nativeQueryDesignFromSql(db,unsupported));
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(name);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(original);
        const auto open=[&](bool modify){
            QTimer::singleShot(0,editor,[&,modify]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
                auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==3&&grid->item(1,1)->data(Qt::UserRole+1).toString()=="Sum"&&grid->item(1,4)->text()=="IS NOT NULL");
                if(modify)grid->item(1,4)->setText("> 10");
                auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
            });editor->findChild<QPushButton*>("native-query-design")->click();
        };
        open(false);assert(source->toPlainText()==original);open(true);assert(source->toPlainText()!=original);
        auto changed=executeAccessQueryPlan(db,compileAccessQuery(source->toPlainText()),{});assert(changed.rows.size()==1&&changed.rows[0][0].toString()=="A"&&changed.rows[0][1].toDouble()==25);
        QSqlQuery expected(db);assert(expected.exec("SELECT category,SUM(amount) FROM reverse_wrapped WHERE active=1 GROUP BY category HAVING SUM(amount)>10 AND category<>'D' ORDER BY SUM(amount) DESC")&&expected.next());
        assert(changed.rows[0][0].toString()==expected.value(0).toString()&&changed.rows[0][1].toDouble()==expected.value(1).toDouble()&&!expected.next());expected.finish();
        editor->findChild<QPushButton*>("native-query-run")->click();auto* grid=editor->findChild<QTableView*>();assert(grid&&grid->model()->rowCount()==1&&grid->model()->index(0,1).data().toDouble()==25);
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    const auto revision=findNativeDocument(db,"query",name);assert(revision&&QJsonDocument::fromJson(revision->definition.toUtf8()).object().value("visual_query").toObject().value("design").toObject().value("fields").toArray()[1].toObject().value("criteria").toString()=="> 10");
    assert(window.deleteDatabaseObject(1,name).value("error").toInt()==0);assert(sql.exec("DROP TABLE reverse_wrapped"));
}

void testNativeQueryNestedInnerReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE reverse_tree_a(id INTEGER PRIMARY KEY)"));
    assert(sql.exec("CREATE TABLE reverse_tree_b(id INTEGER PRIMARY KEY,label TEXT)"));
    assert(sql.exec("CREATE TABLE reverse_tree_c(cid INTEGER PRIMARY KEY,a INTEGER,b INTEGER)"));
    assert(sql.exec("CREATE TABLE reverse_tree_d(id INTEGER PRIMARY KEY,c INTEGER,marker TEXT)"));
    assert(sql.exec("INSERT INTO reverse_tree_a VALUES(1),(2),(3)"));
    assert(sql.exec("INSERT INTO reverse_tree_b VALUES(10,'B1'),(20,'B2')"));
    assert(sql.exec("INSERT INTO reverse_tree_c VALUES(100,1,10),(101,1,10),(102,2,20),(103,9,20),(104,NULL,10)"));
    assert(sql.exec("INSERT INTO reverse_tree_d VALUES(1,100,'one'),(2,100,'two'),(3,101,'three'),(4,102,'four'),(5,103,'orphan')"));sql.finish();
    const QString name="Native nested inner";
    const QString original="SELECT reverse_tree_a.id AS aid,reverse_tree_c.cid,reverse_tree_d.marker,reverse_tree_b.label FROM (reverse_tree_a INNER JOIN (reverse_tree_b INNER JOIN reverse_tree_c ON reverse_tree_b.id=reverse_tree_c.b) ON reverse_tree_a.id=reverse_tree_c.a) INNER JOIN reverse_tree_d ON reverse_tree_c.cid=reverse_tree_d.c ORDER BY reverse_tree_a.id,reverse_tree_c.cid,reverse_tree_d.marker;";
    const auto recovered=nativeQueryDesignFromSql(db,original);assert(recovered);
    const auto joins=recovered->state.value("joins").toArray();assert(joins.size()==3&&joins[0].toObject().value("table").toString()=="reverse_tree_c"&&joins[1].toObject().value("table").toString()=="reverse_tree_b"&&joins[2].toObject().value("table").toString()=="reverse_tree_d");
    const auto before=executeAccessQueryPlan(db,compileAccessQuery(original),{}),after=executeAccessQueryPlan(db,compileAccessQuery(recovered->sql),{});
    assert(before.columns==after.columns&&before.columnTypes==after.columnTypes&&before.rows==after.rows&&after.rows.size()==4);
    assert(after.rows[0][1].toInt()==100&&after.rows[1][1].toInt()==100&&after.rows[2][1].toInt()==101&&after.rows[3][1].toInt()==102);
    for(const auto* unsupported:{
        "SELECT reverse_tree_a.id FROM reverse_tree_a LEFT JOIN (reverse_tree_b INNER JOIN reverse_tree_c ON reverse_tree_b.id=reverse_tree_c.b) ON reverse_tree_a.id=reverse_tree_c.a",
        "SELECT reverse_tree_a.id FROM reverse_tree_a INNER JOIN (reverse_tree_b LEFT JOIN reverse_tree_c ON reverse_tree_b.id=reverse_tree_c.b) ON reverse_tree_a.id=reverse_tree_c.a",
        "SELECT reverse_tree_a.id FROM reverse_tree_a INNER JOIN (reverse_tree_b INNER JOIN reverse_tree_c ON reverse_tree_b.id>reverse_tree_c.b) ON reverse_tree_a.id=reverse_tree_c.a",
        "SELECT TOP 1 reverse_tree_a.id FROM reverse_tree_a INNER JOIN (reverse_tree_b INNER JOIN reverse_tree_c ON reverse_tree_b.id=reverse_tree_c.b) ON reverse_tree_a.id=reverse_tree_c.a",
        "SELECT First(reverse_tree_a.id) AS f FROM reverse_tree_a INNER JOIN (reverse_tree_b INNER JOIN reverse_tree_c ON reverse_tree_b.id=reverse_tree_c.b) ON reverse_tree_a.id=reverse_tree_c.a",
        "SELECT reverse_tree_a.id FROM reverse_tree_a INNER JOIN (reverse_tree_b INNER JOIN reverse_tree_d ON reverse_tree_b.label=reverse_tree_d.marker) ON reverse_tree_a.id=reverse_tree_d.c"
    })assert(!nativeQueryDesignFromSql(db,unsupported));
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(name);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(original);
        const auto open=[&](bool modify){
            QTimer::singleShot(0,editor,[&,modify]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
                auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==9&&grid->item(3,1)->text()=="reverse_tree_b.label");
                QTimer::singleShot(0,dialog,[&]{
                    auto* joinsDialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(joinsDialog&&joinsDialog->objectName()=="native-query-joins");
                    const auto preview=joinsDialog->findChild<QPlainTextEdit*>("native-query-join-sql")->toPlainText();assert(preview.count("INNER JOIN")==3&&preview.contains("[reverse_tree_c].[a]")&&preview.contains("[reverse_tree_c].[b]"));joinsDialog->reject();
                });dialog->findChild<QPushButton*>("native-query-builder-joins")->click();
                if(modify)grid->item(3,4)->setText("= 'B1'");
                auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
            });editor->findChild<QPushButton*>("native-query-design")->click();
        };
        open(false);assert(source->toPlainText()==original);open(true);assert(source->toPlainText()!=original);
        const auto changed=executeAccessQueryPlan(db,compileAccessQuery(source->toPlainText()),{});assert(changed.rows.size()==3);
        QSqlQuery expected(db);assert(expected.exec("SELECT a.id,c.cid,d.marker,b.label FROM reverse_tree_c c INNER JOIN reverse_tree_a a ON a.id=c.a INNER JOIN reverse_tree_b b ON b.id=c.b INNER JOIN reverse_tree_d d ON c.cid=d.c WHERE b.label='B1' ORDER BY a.id,c.cid,d.marker"));
        for(const auto& row:changed.rows){assert(expected.next());for(int i=0;i<4;++i)assert(row[i]==expected.value(i));}assert(!expected.next());expected.finish();
        editor->findChild<QPushButton*>("native-query-run")->click();auto* grid=editor->findChild<QTableView*>();assert(grid&&grid->model()->rowCount()==3&&grid->model()->index(2,1).data().toInt()==101);
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    const auto revision=findNativeDocument(db,"query",name);assert(revision&&QJsonDocument::fromJson(revision->definition.toUtf8()).object().value("visual_query").toObject().value("design").toObject().value("joins").toArray().size()==3);
    assert(window.deleteDatabaseObject(1,name).value("error").toInt()==0);assert(sql.exec("DROP TABLE reverse_tree_a"));assert(sql.exec("DROP TABLE reverse_tree_b"));assert(sql.exec("DROP TABLE reverse_tree_c"));assert(sql.exec("DROP TABLE reverse_tree_d"));
}

void testNativeQueryNegatedExclusionsReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE reverse_exclusions(category TEXT,customer INTEGER,amount INTEGER)"));
    assert(sql.exec("INSERT INTO reverse_exclusions VALUES('A',1,5),('A',1,10),('A',8,20),('B',99,30),('B',2,40),('C',NULL,50)"));sql.finish();
    const QString name="Native exclusion criteria";
    const QString original="SELECT category,Sum(amount) AS total FROM reverse_exclusions GROUP BY category,customer HAVING (Not (customer)=99 And Not (customer)=8) ORDER BY category;";
    const auto recovered=nativeQueryDesignFromSql(db,original);assert(recovered);
    const auto fields=recovered->state.value("fields").toArray();assert(fields.size()==3&&fields[2].toObject().value("name").toString()=="customer"&&!fields[2].toObject().value("visible").toBool()&&fields[2].toObject().value("criteria").toString()=="NOT IN (99, 8)");
    const auto before=executeAccessQueryPlan(db,compileAccessQuery(original),{}),after=executeAccessQueryPlan(db,compileAccessQuery(recovered->sql),{});
    assert(before.columns==after.columns&&before.columnTypes==after.columnTypes&&before.rows==after.rows&&after.rows.size()==2);
    assert(after.rows[0][0].toString()=="A"&&after.rows[0][1].toDouble()==15&&after.rows[1][0].toString()=="B"&&after.rows[1][1].toDouble()==40);
    const auto direct=nativeQueryDesignFromSql(db,"SELECT category,customer FROM reverse_exclusions WHERE customer NOT IN (99,8) ORDER BY category");
    assert(direct&&executeAccessQueryPlan(db,compileAccessQuery(direct->sql),{}).rows.size()==3);
    const auto complement=nativeQueryDesignFromSql(db,"SELECT category,customer FROM reverse_exclusions WHERE Not (customer)<2 ORDER BY category");
    assert(complement&&complement->state.value("fields").toArray()[1].toObject().value("criteria").toString()==">= 2"&&executeAccessQueryPlan(db,compileAccessQuery(complement->sql),{}).rows.size()==3);
    for(const auto* unsupported:{
        "SELECT category FROM reverse_exclusions WHERE customer<>1 AND customer>2",
        "SELECT category FROM reverse_exclusions WHERE category<>'A' AND category<>'B'",
        "SELECT category FROM reverse_exclusions WHERE customer<>1.5 AND customer<>2",
        "SELECT category FROM reverse_exclusions WHERE customer NOT IN (SELECT customer FROM reverse_exclusions)"
    })assert(!nativeQueryDesignFromSql(db,unsupported));
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(name);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(original);
        const auto open=[&](bool modify){
            QTimer::singleShot(0,editor,[&,modify]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
                auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==3&&grid->item(2,1)->text()=="customer"&&grid->item(2,4)->text()=="NOT IN (99, 8)");
                if(modify)grid->item(2,4)->setText("NOT IN (99, 8, 2)");
                auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
            });editor->findChild<QPushButton*>("native-query-design")->click();
        };
        open(false);assert(source->toPlainText()==original);open(true);assert(source->toPlainText()!=original);
        const auto changed=executeAccessQueryPlan(db,compileAccessQuery(source->toPlainText()),{});assert(changed.rows.size()==1&&changed.rows[0][0].toString()=="A"&&changed.rows[0][1].toDouble()==15);
        QSqlQuery expected(db);assert(expected.exec("SELECT category,SUM(amount) FROM reverse_exclusions GROUP BY category,customer HAVING customer NOT IN (99,8,2) ORDER BY category")&&expected.next());assert(changed.rows[0][0].toString()==expected.value(0).toString()&&changed.rows[0][1].toDouble()==expected.value(1).toDouble()&&!expected.next());expected.finish();
        editor->findChild<QPushButton*>("native-query-run")->click();auto* grid=editor->findChild<QTableView*>();assert(grid&&grid->model()->rowCount()==1&&grid->model()->index(0,1).data().toDouble()==15);
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    const auto revision=findNativeDocument(db,"query",name);assert(revision&&QJsonDocument::fromJson(revision->definition.toUtf8()).object().value("visual_query").toObject().value("design").toObject().value("fields").toArray()[2].toObject().value("criteria").toString()=="NOT IN (99, 8, 2)");
    assert(window.deleteDatabaseObject(1,name).value("error").toInt()==0);assert(sql.exec("DROP TABLE reverse_exclusions"));
}

void testNativeQueryCalendarDateReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE reverse_calendar(category TEXT,amount INTEGER)"));
    assert(sql.exec("INSERT INTO reverse_calendar VALUES('A',10),('A',20),('B',5)"));sql.finish();
    const QString name="Native calendar date query";
    const QString original="SELECT Date() AS Heute,category,Sum(amount) AS total FROM reverse_calendar GROUP BY Date(),category ORDER BY category;";
    const auto recovered=nativeQueryDesignFromSql(db,original);assert(recovered);
    const auto fields=recovered->state.value("fields").toArray();assert(fields.size()==3&&fields[0].toObject().value("expression").toString()=="Date()"&&fields[0].toObject().value("total").toString()=="Group By");
    const auto dateBefore=QDate::currentDate();
    const auto before=executeAccessQueryPlan(db,compileAccessQuery(original),{}),after=executeAccessQueryPlan(db,compileAccessQuery(recovered->sql),{});
    const auto dateAfter=QDate::currentDate();assert(before.columns==after.columns&&before.columnTypes==after.columnTypes&&before.rows.size()==2&&after.rows.size()==2);
    if(dateBefore==dateAfter)assert(before.rows==after.rows);
    for(const auto& rows:{before.rows,after.rows}){assert(rows[0][1].toString()=="A"&&rows[0][2].toDouble()==30&&rows[1][2].toDouble()==5);for(const auto& row:rows){const auto date=QDate::fromString(row[0].toString().left(10),Qt::ISODate);assert(date==dateBefore||date==dateAfter);}}
    assert(accessVisualQueryScalarExpression("Date()")=="Date()");
    for(const auto* expression:{"Date(1)","Now()","Time()","Timer()","Rnd()","FileLen('x')","[Forms]![Any]![Value].Tag"}){
        bool refused=false;try{(void)accessVisualQueryScalarExpression(expression);}catch(const VbaRuntimeError&){refused=true;}assert(refused);
    }
    bool unchangedDefault=false;try{(void)accessScalarDomainExpression("Date()",true);}catch(const VbaRuntimeError&){unchangedDefault=true;}assert(unchangedDefault);
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(name);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(original);
        const auto open=[&](bool modify){
            QTimer::singleShot(0,editor,[&,modify]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
                auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==3&&grid->item(0,1)->text()=="Date()"&&grid->item(0,1)->data(Qt::UserRole+1).toString()=="Group By");
                if(modify)grid->item(0,1)->setText("DateAdd('d',1,Date())");
                auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
            });editor->findChild<QPushButton*>("native-query-design")->click();
        };
        open(false);assert(source->toPlainText()==original);open(true);assert(source->toPlainText()!=original);
        const auto changedBefore=QDate::currentDate().addDays(1);const auto changed=executeAccessQueryPlan(db,compileAccessQuery(source->toPlainText()),{});const auto changedAfter=QDate::currentDate().addDays(1);
        assert(changed.rows.size()==2&&changed.rows[0][2].toDouble()==30);
        for(const auto& row:changed.rows){const auto date=QDate::fromString(row[0].toString().left(10),Qt::ISODate);assert(date==changedBefore||date==changedAfter);}
        editor->findChild<QPushButton*>("native-query-run")->click();auto* grid=editor->findChild<QTableView*>();assert(grid&&grid->model()->rowCount()==2&&grid->model()->index(0,2).data().toDouble()==30);
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    const auto revision=findNativeDocument(db,"query",name);assert(revision&&QJsonDocument::fromJson(revision->definition.toUtf8()).object().value("visual_query").toObject().value("design").toObject().value("fields").toArray()[0].toObject().value("expression").toString()=="DateAdd('d',1,Date())");
    assert(window.deleteDatabaseObject(1,name).value("error").toInt()==0);assert(sql.exec("DROP TABLE reverse_calendar"));
}

void testNativeQueryCalculatedCriterionReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE reverse_calc_condition(id INTEGER PRIMARY KEY,active INTEGER,cash INTEGER)"));
    assert(sql.exec("INSERT INTO reverse_calc_condition VALUES(1,1,20),(2,0,80),(3,1,NULL),(4,1,30)"));sql.finish();
    const QString name="Native calculated criterion";
    const QString original="SELECT TOP 5 id,IIf([active],[cash],Null) AS OptionValue FROM reverse_calc_condition GROUP BY id,IIf([active],[cash],Null) HAVING (((id) Is Not Null) AND ((IIf([active],[cash],Null)) Is Not Null)) ORDER BY id DESC;";
    const auto recovered=nativeQueryDesignFromSql(db,original);assert(recovered);
    const auto fields=recovered->state.value("fields").toArray();assert(fields.size()==2&&fields[1].toObject().value("expression").toString()=="IIf([active],[cash],Null)"&&fields[1].toObject().value("criteria").toString()=="IS NOT NULL");
    const auto before=executeAccessQueryPlan(db,compileAccessQuery(original),{}),after=executeAccessQueryPlan(db,compileAccessQuery(recovered->sql),{});
    assert(before.columns==after.columns&&before.columnTypes==after.columnTypes&&before.rows==after.rows&&after.rows.size()==2);
    assert(after.rows[0][0].toInt()==4&&after.rows[0][1].toInt()==30&&after.rows[1][0].toInt()==1&&after.rows[1][1].toInt()==20);
    const auto aggregate=nativeQueryDesignFromSql(db,"SELECT active,Sum(IIf([active],[cash],0)) AS total FROM reverse_calc_condition GROUP BY active HAVING ((Sum(IIf([active],[cash],0)))>10) ORDER BY active");assert(aggregate);
    const auto aggregateRows=executeAccessQueryPlan(db,compileAccessQuery(aggregate->sql),{});assert(aggregateRows.rows.size()==1&&aggregateRows.rows[0][1].toDouble()==50);
    for(const auto* unsupported:{
        "SELECT id,IIf([active],[cash],Null) AS val FROM reverse_calc_condition GROUP BY id,IIf([active],[cash],Null) HAVING IIf([active],[cash],0)>5",
        "SELECT id FROM reverse_calc_condition WHERE IIf([active],[cash],0)>5",
        "SELECT id,IIf([active],[cash],Null) AS val FROM reverse_calc_condition WHERE IIf([active],[cash],Null)>5 GROUP BY id,IIf([active],[cash],Null)",
        "SELECT id,IIf([active],[cash],Null) AS val FROM reverse_calc_condition GROUP BY id,IIf([active],[cash],Null) HAVING IIf([active],[cash],Null)>5 AND IIf([active],[cash],Null)<40"
    })assert(!nativeQueryDesignFromSql(db,unsupported));
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(name);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(original);
        const auto open=[&](bool modify){
            QTimer::singleShot(0,editor,[&,modify]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
                auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==4&&grid->item(1,1)->text()=="IIf([active],[cash],Null)"&&grid->item(1,4)->text()=="IS NOT NULL");
                if(modify)grid->item(1,4)->setText("> 20");
                auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
            });editor->findChild<QPushButton*>("native-query-design")->click();
        };
        open(false);assert(source->toPlainText()==original);open(true);assert(source->toPlainText()!=original);
        const auto changed=executeAccessQueryPlan(db,compileAccessQuery(source->toPlainText()),{});assert(changed.rows.size()==1&&changed.rows[0][0].toInt()==4&&changed.rows[0][1].toInt()==30);
        QSqlQuery expected(db);assert(expected.exec("SELECT id,CASE WHEN active<>0 THEN cash ELSE NULL END FROM reverse_calc_condition GROUP BY id,CASE WHEN active<>0 THEN cash ELSE NULL END HAVING CASE WHEN active<>0 THEN cash ELSE NULL END >20 ORDER BY id DESC")&&expected.next());assert(changed.rows[0][0]==expected.value(0)&&changed.rows[0][1]==expected.value(1)&&!expected.next());expected.finish();
        editor->findChild<QPushButton*>("native-query-run")->click();auto* grid=editor->findChild<QTableView*>();assert(grid&&grid->model()->rowCount()==1&&grid->model()->index(0,1).data().toInt()==30);
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    const auto revision=findNativeDocument(db,"query",name);assert(revision&&QJsonDocument::fromJson(revision->definition.toUtf8()).object().value("visual_query").toObject().value("design").toObject().value("fields").toArray()[1].toObject().value("criteria").toString()=="> 20");
    assert(window.deleteDatabaseObject(1,name).value("error").toInt()==0);assert(sql.exec("DROP TABLE reverse_calc_condition"));
}

void testNativeQueryNestedRightReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE reverse_outer_a(id INTEGER PRIMARY KEY)"));
    assert(sql.exec("CREATE TABLE reverse_outer_b(id INTEGER PRIMARY KEY)"));
    assert(sql.exec("CREATE TABLE reverse_outer_c(cid INTEGER PRIMARY KEY,a INTEGER,b INTEGER)"));
    assert(sql.exec("CREATE TABLE reverse_outer_d(id INTEGER PRIMARY KEY,c INTEGER,marker TEXT)"));
    assert(sql.exec("INSERT INTO reverse_outer_a VALUES(1),(2)"));
    assert(sql.exec("INSERT INTO reverse_outer_b VALUES(10),(20)"));
    assert(sql.exec("INSERT INTO reverse_outer_c VALUES(100,1,10),(101,9,10),(102,2,99),(103,NULL,NULL)"));
    assert(sql.exec("INSERT INTO reverse_outer_d VALUES(1,100,'one'),(2,100,'two'),(3,102,'three')"));sql.finish();
    const QString name="Native nested right";
    const QString original="SELECT reverse_outer_a.id AS aid,reverse_outer_b.id AS bid,reverse_outer_c.cid,reverse_outer_d.marker FROM reverse_outer_a RIGHT JOIN (reverse_outer_b RIGHT JOIN (reverse_outer_c LEFT JOIN reverse_outer_d ON reverse_outer_c.cid=reverse_outer_d.c) ON reverse_outer_b.id=reverse_outer_c.b) ON reverse_outer_a.id=reverse_outer_c.a ORDER BY reverse_outer_c.cid,reverse_outer_d.marker;";
    const auto recovered=nativeQueryDesignFromSql(db,original);assert(recovered);
    const auto joins=recovered->state.value("joins").toArray();assert(recovered->state.value("table").toString()=="reverse_outer_c"&&joins.size()==3);
    for(const auto& j:joins)assert(j.toObject().value("kind").toString()=="LEFT");
    assert(joins[0].toObject().value("table").toString()=="reverse_outer_d"&&joins[1].toObject().value("table").toString()=="reverse_outer_b"&&joins[2].toObject().value("table").toString()=="reverse_outer_a");
    const auto before=executeAccessQueryPlan(db,compileAccessQuery(original),{}),after=executeAccessQueryPlan(db,compileAccessQuery(recovered->sql),{});
    assert(before.columns==after.columns&&before.columnTypes==after.columnTypes&&before.rows==after.rows&&after.rows.size()==5);
    assert(after.rows[0][0].toInt()==1&&after.rows[1][2].toInt()==100&&after.rows[2][0].isNull()&&after.rows[2][1].toInt()==10&&after.rows[2][3].isNull()&&after.rows[3][1].isNull()&&after.rows[4][0].isNull()&&after.rows[4][1].isNull());
    // An unprojected calculated grouping key is a real hidden design row.
    const QString hiddenSql="SELECT reverse_outer_c.a,Count(reverse_outer_d.id) AS cnt FROM reverse_outer_c LEFT JOIN reverse_outer_d ON reverse_outer_c.cid=reverse_outer_d.c GROUP BY reverse_outer_c.a,IIf(reverse_outer_c.b=10,1,0) ORDER BY reverse_outer_c.a";
    const auto hidden=nativeQueryDesignFromSql(db,hiddenSql);assert(hidden);
    const auto hiddenFields=hidden->state.value("fields").toArray();assert(hiddenFields.size()==3&&hiddenFields[2].toObject().value("expression").toString()=="IIf(reverse_outer_c.b=10,1,0)"&&!hiddenFields[2].toObject().value("visible").toBool()&&hiddenFields[2].toObject().value("alias").toString().isEmpty());
    const auto hiddenBefore=executeAccessQueryPlan(db,compileAccessQuery(hiddenSql),{}),hiddenAfter=executeAccessQueryPlan(db,compileAccessQuery(hidden->sql),{});assert(hiddenBefore.columns==hiddenAfter.columns&&hiddenBefore.rows==hiddenAfter.rows&&hiddenAfter.rows.size()==4);
    for(const auto* unsupported:{
        "SELECT reverse_outer_a.id FROM (reverse_outer_a INNER JOIN reverse_outer_b ON reverse_outer_a.id=reverse_outer_b.id) RIGHT JOIN (reverse_outer_c LEFT JOIN reverse_outer_d ON reverse_outer_c.cid=reverse_outer_d.c) ON reverse_outer_a.id=reverse_outer_c.a",
        "SELECT reverse_outer_a.id FROM reverse_outer_a LEFT JOIN (reverse_outer_b RIGHT JOIN reverse_outer_c ON reverse_outer_b.id=reverse_outer_c.b) ON reverse_outer_a.id=reverse_outer_c.a",
        "SELECT TOP 1 reverse_outer_c.cid FROM reverse_outer_a RIGHT JOIN (reverse_outer_b RIGHT JOIN reverse_outer_c ON reverse_outer_b.id=reverse_outer_c.b) ON reverse_outer_a.id=reverse_outer_c.a"
    })assert(!nativeQueryDesignFromSql(db,unsupported));
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(name);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(original);
        const auto open=[&](bool modify){
            QTimer::singleShot(0,editor,[&,modify]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
                auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==8&&grid->item(2,1)->text()=="reverse_outer_c.cid");
                assert(dialog->findChild<QComboBox*>("native-query-builder-source")->currentText()=="reverse_outer_c");
                QTimer::singleShot(0,dialog,[&]{
                    auto* joinsDialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(joinsDialog&&joinsDialog->objectName()=="native-query-joins");
                    const auto preview=joinsDialog->findChild<QPlainTextEdit*>("native-query-join-sql")->toPlainText();assert(preview.count("LEFT JOIN")==3);joinsDialog->reject();
                });dialog->findChild<QPushButton*>("native-query-builder-joins")->click();
                if(modify)grid->item(2,4)->setText(">= 102");
                auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
            });editor->findChild<QPushButton*>("native-query-design")->click();
        };
        open(false);assert(source->toPlainText()==original);open(true);assert(source->toPlainText()!=original);
        auto changed=executeAccessQueryPlan(db,compileAccessQuery(source->toPlainText()),{});assert(changed.rows.size()==2);
        QSqlQuery expected(db);assert(expected.exec("SELECT a.id,b.id,c.cid,d.marker FROM reverse_outer_c c LEFT JOIN reverse_outer_d d ON c.cid=d.c LEFT JOIN reverse_outer_b b ON b.id=c.b LEFT JOIN reverse_outer_a a ON a.id=c.a WHERE c.cid>=102 ORDER BY c.cid,d.marker"));
        for(const auto& row:changed.rows){assert(expected.next());for(int i=0;i<4;++i)assert(row[i]==expected.value(i));}assert(!expected.next());expected.finish();
        editor->findChild<QPushButton*>("native-query-run")->click();auto* grid=editor->findChild<QTableView*>();assert(grid&&grid->model()->rowCount()==2&&grid->model()->index(1,0).data().isNull()&&grid->model()->index(1,2).data().toInt()==103);
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    const auto revision=findNativeDocument(db,"query",name);assert(revision&&QJsonDocument::fromJson(revision->definition.toUtf8()).object().value("visual_query").toObject().value("design").toObject().value("table").toString()=="reverse_outer_c");
    assert(window.deleteDatabaseObject(1,name).value("error").toInt()==0);assert(sql.exec("DROP TABLE reverse_outer_a"));assert(sql.exec("DROP TABLE reverse_outer_b"));assert(sql.exec("DROP TABLE reverse_outer_c"));assert(sql.exec("DROP TABLE reverse_outer_d"));
}

void testNativeQueryDirectFormValuesReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE reverse_live(id INTEGER PRIMARY KEY,alt INTEGER,amount INTEGER)"));
    assert(sql.exec("INSERT INTO reverse_live VALUES(1,10,5),(2,20,7),(3,2,9)"));sql.finish();
    int calls=0;setJetSqlObjectResolver(db,[&](std::string_view collection,std::string_view form,std::string_view field){
        assert(collection=="forms"&&form=="ReverseInput"&&field=="Choice");++calls;return VbaValue::integer(2);
    });
    const QString original="SELECT id,IIf([Formulare]![ReverseInput]![Choice]=id,1,0) AS matched FROM reverse_live WHERE (id=[Formulare]![ReverseInput]![Choice]) OR (alt=[Formulare]![ReverseInput]![Choice]) ORDER BY id;";
    const auto recovered=nativeQueryDesignFromSql(db,original);assert(recovered&&calls==0);
    const auto fields=recovered->state.value("fields").toArray();assert(fields.size()==3&&fields[1].toObject().value("expression").toString()=="IIf([Formulare]![ReverseInput]![Choice]=id,1,0)");
    assert(fields[0].toObject().value("criteria").toString()=="= [Formulare]![ReverseInput]![Choice]"&&fields[2].toObject().value("or_criteria").toArray()[0].toString()=="= [Formulare]![ReverseInput]![Choice]");
    const auto before=executeAccessQueryPlan(db,compileAccessQuery(original),{}),after=executeAccessQueryPlan(db,compileAccessQuery(recovered->sql),{});
    assert(calls>0&&before.columns==after.columns&&before.columnTypes==after.columnTypes&&before.rows==after.rows&&after.rows.size()==2);
    assert(after.rows[0][0].toInt()==2&&after.rows[0][1].toInt()==1&&after.rows[1][0].toInt()==3&&after.rows[1][1].toInt()==0);
    for(const auto* expression:{"[Forms]![Any]![Value].Tag","[Forms]![Any]![Value]![Nested]","[Reports]![Any]![Value]","[Application].Name"}){
        bool refused=false;try{(void)accessVisualQueryScalarExpression(expression);}catch(const VbaRuntimeError&){refused=true;}assert(refused);
    }
    bool unchangedDefault=false;try{(void)accessScalarDomainExpression("[Forms]![Any]![Value]",true);}catch(const VbaRuntimeError&){unchangedDefault=true;}assert(unchangedDefault);
    const int reads=calls;
    QTimer::singleShot(0,&window,[&]{
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
        auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==4&&grid->columnCount()==6);
        assert(grid->item(0,4)->text()=="= [Formulare]![ReverseInput]![Choice]"&&grid->item(2,5)->text()=="= [Formulare]![ReverseInput]![Choice]");
        grid->item(0,4)->setText(">= [Formulare]![ReverseInput]![Choice]");
        auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled()&&calls==reads);apply->click();
    });
    const auto edited=editNativeQueryDesign(&window,db,recovered->state,[]{},true,true,original);assert(edited&&edited->sql!=original&&calls==reads);
    const auto changed=executeAccessQueryPlan(db,compileAccessQuery(edited->sql),{});assert(calls>reads&&changed.rows.size()==2&&changed.rows[0][0].toInt()==2&&changed.rows[1][0].toInt()==3);
    setJetSqlObjectResolver(db,{});assert(sql.exec("DROP TABLE reverse_live"));
}

void testNativeQueryRepeatedFieldsReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE reverse_repeat(id INTEGER PRIMARY KEY,category TEXT,amount INTEGER)"));
    assert(sql.exec("INSERT INTO reverse_repeat VALUES(1,'A',10),(2,'A',20),(3,'A',-5),(4,'B',7),(5,'B',NULL)"));sql.finish();
    const QString name="Native repeated fields";
    const QString original="SELECT category,Sum(amount) AS total,Avg(amount) AS mean,Count(amount) AS n FROM reverse_repeat WHERE amount>0 GROUP BY category ORDER BY Sum(amount) DESC,Avg(amount) DESC;";
    const auto recovered=nativeQueryDesignFromSql(db,original);assert(recovered);
    const auto fields=recovered->state.value("fields").toArray();assert(fields.size()==5);
    assert(fields[1].toObject().value("name").toString()=="amount"&&fields[1].toObject().value("total").toString()=="Sum"&&fields[2].toObject().value("total").toString()=="Avg"&&fields[3].toObject().value("total").toString()=="Count"&&fields[4].toObject().value("total").toString()=="Where"&&!fields[4].toObject().value("visible").toBool());
    const auto before=executeAccessQueryPlan(db,compileAccessQuery(original),{}),after=executeAccessQueryPlan(db,compileAccessQuery(recovered->sql),{});
    assert(before.columns==after.columns&&before.columnTypes==after.columnTypes&&before.rows==after.rows&&after.rows.size()==2);
    assert(after.rows[0][1].toDouble()==30&&after.rows[0][2].toDouble()==15&&after.rows[0][3].toInt()==2);
    const auto duplicate=nativeQueryDesignFromSql(db,"SELECT amount AS a,amount AS b FROM reverse_repeat ORDER BY amount");
    assert(duplicate&&executeAccessQueryPlan(db,compileAccessQuery(duplicate->sql),{}).rows.size()==5);
    const auto grouped=nativeQueryDesignFromSql(db,"SELECT category AS k1,category AS k2,Sum(amount) AS total FROM reverse_repeat GROUP BY category,category ORDER BY category");
    assert(grouped&&executeAccessQueryPlan(db,compileAccessQuery(grouped->sql),{}).rows.size()==2);
    const auto groupedAggregate=nativeQueryDesignFromSql(db,"SELECT amount,Count(amount) AS n FROM reverse_repeat GROUP BY amount ORDER BY amount");
    assert(groupedAggregate&&executeAccessQueryPlan(db,compileAccessQuery(groupedAggregate->sql),{}).rows.size()==5);
    for(const auto* unsupported:{
        "SELECT amount,amount FROM reverse_repeat",
        "SELECT amount AS dup,category AS dup FROM reverse_repeat",
        "SELECT category,Sum(amount) AS total,Avg(amount) AS mean FROM reverse_repeat GROUP BY category ORDER BY Avg(amount),Sum(amount)"
    })assert(!nativeQueryDesignFromSql(db,unsupported));
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(name);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(original);
        const auto open=[&](bool modify){
            QTimer::singleShot(0,editor,[&,modify]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
                auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==6);
                assert(grid->item(1,1)->text()=="amount"&&grid->item(1,1)->data(Qt::UserRole+1).toString()=="Sum"&&grid->item(2,1)->data(Qt::UserRole+1).toString()=="Avg"&&grid->item(4,1)->data(Qt::UserRole+1).toString()=="Where");
                if(modify)grid->item(2,4)->setText("> 10");
                auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
            });editor->findChild<QPushButton*>("native-query-design")->click();
        };
        open(false);assert(source->toPlainText()==original);open(true);assert(source->toPlainText()!=original);
        auto changed=executeAccessQueryPlan(db,compileAccessQuery(source->toPlainText()),{});assert(changed.rows.size()==1&&changed.rows[0][0].toString()=="A"&&changed.rows[0][1].toDouble()==30);
        editor->findChild<QPushButton*>("native-query-run")->click();auto* grid=editor->findChild<QTableView*>();assert(grid&&grid->model()->rowCount()==1&&grid->model()->index(0,2).data().toDouble()==15);
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    const auto revision=findNativeDocument(db,"query",name);assert(revision&&QJsonDocument::fromJson(revision->definition.toUtf8()).object().value("visual_query").toObject().value("design").toObject().value("fields").toArray()[2].toObject().value("criteria").toString()=="> 10");
    QTimer::singleShot(0,&window,[&]{
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
        dialog->findChild<QComboBox*>("native-query-builder-source")->setCurrentText("reverse_repeat");
        auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==3);
        grid->setCurrentCell(2,1);dialog->findChild<QPushButton*>("native-query-builder-field-duplicate")->click();
        assert(grid->rowCount()==4&&grid->item(3,1)->text()=="amount");
        QApplication::processEvents();QLineEdit* edit=nullptr;for(auto* child:grid->viewport()->findChildren<QLineEdit*>())if(child->isVisible()){assert(!edit);edit=child;}assert(edit);edit->setText("AmountAgain");QTest::keyClick(edit,Qt::Key_Tab);QApplication::processEvents();assert(grid->item(3,2)->text()=="AmountAgain");
        auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
    });const auto authored=editNativeQueryDesign(&window,db,{},[]{});assert(authored&&executeAccessQueryPlan(db,compileAccessQuery(authored->sql),{}).columns.size()==4);
    assert(window.deleteDatabaseObject(1,name).value("error").toInt()==0);assert(sql.exec("DROP TABLE reverse_repeat"));
}

void testNativeGroupedPhysicalExpressionReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE reverse_group_expr(tax INTEGER4,amount INTEGER4,hidden INTEGER4)"));
    assert(sql.exec("INSERT INTO reverse_group_expr VALUES(0,7,3),(1,11,4),(1,22,5),(2,24,6),(NULL,99,7)"));sql.finish();
    const QString name="Native grouped physical expression";
    const QString original="SELECT tax,amount AS GrossVal,IIf([tax]=1,[GrossVal]/(1+([tax]/10)),0) AS Net10,0 AS Tax0,IIf([tax]=1,[Net10]*([tax]/10),0) AS Tax10 FROM reverse_group_expr GROUP BY tax,amount ORDER BY tax,amount;";
    const auto recovered=nativeQueryDesignFromSql(db,original);assert(recovered);
    const auto fields=recovered->state.value("fields").toArray();assert(fields.size()==5&&fields[2].toObject().value("total").toString()=="Expression"&&fields[3].toObject().value("total").toString()=="Expression"&&fields[4].toObject().value("total").toString()=="Expression");
    const auto before=executeAccessQueryPlan(db,compileAccessQuery(original),{}),after=executeAccessQueryPlan(db,compileAccessQuery(recovered->sql),{});
    assert(before.columns==after.columns&&before.columnTypes==after.columnTypes&&before.rows==after.rows&&after.rows.size()==5);
    int matched=0;for(const auto& row:after.rows){if(!row[0].isNull()&&row[0].toInt()==1){const double gross=row[1].toDouble();assert((gross==11||gross==22)&&qAbs(row[2].toDouble()-gross/1.1)<0.00001&&qAbs(row[4].toDouble()-gross/11)<0.00001);++matched;}}assert(matched==2);
    // No implicit ungrouped reference, alias forward-reference, collision
    // or live object is accepted by the enhanced expression rule.
    for(const auto* unsupported:{
        "SELECT tax,amount AS GrossVal,IIf([hidden]=1,[GrossVal],0) AS bad FROM reverse_group_expr GROUP BY tax,amount",
        "SELECT tax,IIf([tax]=1,[GrossVal],0) AS bad,amount AS GrossVal FROM reverse_group_expr GROUP BY tax,amount",
        "SELECT hidden AS tax,IIf([tax]=1,1,0) AS bad FROM reverse_group_expr GROUP BY tax,hidden",
        "SELECT tax,amount AS GrossVal,IIf(Forms!Foo!Bar=1,[GrossVal],0) AS bad FROM reverse_group_expr GROUP BY tax,amount",
        "SELECT tax,Sum(amount) AS GrossVal,IIf([tax]=1,[GrossVal],0) AS bad FROM reverse_group_expr GROUP BY tax"
    })assert(!nativeQueryDesignFromSql(db,unsupported));
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(name);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(original);
        const auto open=[&](bool modify){
            QTimer::singleShot(0,editor,[&,modify]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
                auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==6);
                assert(grid->item(2,1)->data(Qt::UserRole+1).toString()=="Expression"&&grid->item(3,1)->text()=="0");
                if(modify)grid->item(3,1)->setText("5");
                auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
            });editor->findChild<QPushButton*>("native-query-design")->click();
        };
        open(false);assert(source->toPlainText()==original);open(true);assert(source->toPlainText()!=original);
        auto changed=executeAccessQueryPlan(db,compileAccessQuery(source->toPlainText()),{});assert(changed.rows.size()==5);
        for(const auto& row:changed.rows)assert(row[3].toInt()==5);
        editor->findChild<QPushButton*>("native-query-run")->click();auto* grid=editor->findChild<QTableView*>();assert(grid&&grid->model()->rowCount()==5&&grid->model()->index(0,3).data().toInt()==5);
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    const auto revision=findNativeDocument(db,"query",name);assert(revision&&QJsonDocument::fromJson(revision->definition.toUtf8()).object().value("visual_query").toObject().value("design").toObject().value("fields").toArray()[3].toObject().value("expression").toString()=="5");
    assert(window.deleteDatabaseObject(1,name).value("error").toInt()==0);assert(sql.exec("DROP TABLE reverse_group_expr"));
}

void testNativeCalculatedNestedRightRootReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE reverse_nested_a(id INTEGER PRIMARY KEY)"));
    assert(sql.exec("CREATE TABLE reverse_nested_b(id INTEGER PRIMARY KEY)"));
    assert(sql.exec("CREATE TABLE reverse_nested_c(cid INTEGER PRIMARY KEY,a INTEGER,b INTEGER)"));
    assert(sql.exec("CREATE TABLE reverse_nested_d(id INTEGER PRIMARY KEY,c INTEGER,marker TEXT)"));
    assert(sql.exec("INSERT INTO reverse_nested_a VALUES(1),(2)"));
    assert(sql.exec("INSERT INTO reverse_nested_b VALUES(10),(20)"));
    assert(sql.exec("INSERT INTO reverse_nested_c VALUES(100,1,10),(101,9,10),(102,2,99),(103,NULL,NULL)"));
    assert(sql.exec("INSERT INTO reverse_nested_d VALUES(1,100,'one'),(2,100,'two'),(3,102,'three')"));sql.finish();
    const QString name="Native calculated nested right pair";
    const QString original="SELECT reverse_nested_c.cid,reverse_nested_a.id AS aid,reverse_nested_b.id AS bid,reverse_nested_d.marker,IIf([reverse_nested_b].[id] Is Null,'missing','present') AS presence FROM (reverse_nested_a RIGHT JOIN (reverse_nested_b RIGHT JOIN reverse_nested_c ON reverse_nested_b.id=reverse_nested_c.b) ON reverse_nested_a.id=reverse_nested_c.a) INNER JOIN reverse_nested_d ON reverse_nested_c.cid=reverse_nested_d.c ORDER BY reverse_nested_c.cid,reverse_nested_d.marker;";
    const auto recovered=nativeQueryDesignFromSql(db,original);assert(recovered);
    const auto joins=recovered->state.value("joins").toArray();assert(recovered->state.value("table").toString()=="reverse_nested_c"&&joins.size()==3);
    assert(joins[0].toObject().value("table").toString()=="reverse_nested_b"&&joins[0].toObject().value("kind").toString()=="LEFT"&&joins[1].toObject().value("table").toString()=="reverse_nested_a"&&joins[1].toObject().value("kind").toString()=="LEFT"&&joins[2].toObject().value("kind").toString()=="INNER");
    const auto before=executeAccessQueryPlan(db,compileAccessQuery(original),{}),after=executeAccessQueryPlan(db,compileAccessQuery(recovered->sql),{});
    assert(before.columns==after.columns&&before.columnTypes==after.columnTypes&&before.rows==after.rows&&after.rows.size()==3);
    assert(after.rows[0][0].toInt()==100&&after.rows[1][0].toInt()==100&&after.rows[0][4].toString()=="present"&&after.rows[2][0].toInt()==102&&after.rows[2][2].isNull()&&after.rows[2][4].toString()=="missing");
    assert(!nativeQueryDesignFromSql(db,"SELECT TOP 1 reverse_nested_c.cid FROM reverse_nested_a RIGHT JOIN (reverse_nested_b RIGHT JOIN reverse_nested_c ON reverse_nested_b.id=reverse_nested_c.b) ON reverse_nested_a.id=reverse_nested_c.a"));
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(name);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(original);
        const auto open=[&](bool modify){
            QTimer::singleShot(0,editor,[&,modify]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
                auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==9&&grid->item(0,1)->text()=="reverse_nested_c.cid");
                assert(dialog->findChild<QComboBox*>("native-query-builder-source")->currentText()=="reverse_nested_c");
                if(modify)grid->item(0,4)->setText(">= 102");
                auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
            });editor->findChild<QPushButton*>("native-query-design")->click();
        };
        open(false);assert(source->toPlainText()==original);open(true);assert(source->toPlainText()!=original);
        auto changed=executeAccessQueryPlan(db,compileAccessQuery(source->toPlainText()),{});assert(changed.rows.size()==1&&changed.rows[0][0].toInt()==102&&changed.rows[0][2].isNull()&&changed.rows[0][4].toString()=="missing");
        editor->findChild<QPushButton*>("native-query-run")->click();auto* grid=editor->findChild<QTableView*>();assert(grid&&grid->model()->rowCount()==1&&grid->model()->index(0,4).data().toString()=="missing");
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    const auto revision=findNativeDocument(db,"query",name);assert(revision&&QJsonDocument::fromJson(revision->definition.toUtf8()).object().value("visual_query").toObject().value("design").toObject().value("table").toString()=="reverse_nested_c");
    assert(window.deleteDatabaseObject(1,name).value("error").toInt()==0);assert(sql.exec("DROP TABLE reverse_nested_a"));assert(sql.exec("DROP TABLE reverse_nested_b"));assert(sql.exec("DROP TABLE reverse_nested_c"));assert(sql.exec("DROP TABLE reverse_nested_d"));
}

void testNativeRankedNestedInnerGroupsReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE reverse_rank_a(id INTEGER PRIMARY KEY)"));
    assert(sql.exec("CREATE TABLE reverse_rank_b(id INTEGER PRIMARY KEY,label TEXT)"));
    assert(sql.exec("CREATE TABLE reverse_rank_c(cid INTEGER PRIMARY KEY,a INTEGER,b INTEGER,score INTEGER4)"));
    assert(sql.exec("INSERT INTO reverse_rank_a VALUES(1),(2)"));
    assert(sql.exec("INSERT INTO reverse_rank_b VALUES(10,'A'),(20,'B'),(30,'C'),(40,'D')"));
    assert(sql.exec("INSERT INTO reverse_rank_c VALUES(100,1,10,10),(101,1,10,5),(102,2,20,10),(103,2,30,9),(104,1,40,NULL),(105,99,30,99)"));sql.finish();
    const QString name="Native ranked nested inner groups";
    const QString original="SELECT TOP 1 Max(reverse_rank_c.score) AS highest, reverse_rank_b.label FROM reverse_rank_a INNER JOIN (reverse_rank_b INNER JOIN reverse_rank_c ON reverse_rank_b.id=reverse_rank_c.b) ON reverse_rank_a.id=reverse_rank_c.a GROUP BY reverse_rank_b.label ORDER BY Max(reverse_rank_c.score) DESC;";
    const auto recovered=nativeQueryDesignFromSql(db,original);assert(recovered);
    assert(recovered->state.value("top").toInt()==1&&recovered->state.value("totals").toBool()&&recovered->state.value("joins").toArray().size()==2);
    const auto fields=recovered->state.value("fields").toArray();assert(fields.size()==2&&fields[0].toObject().value("total").toString()=="Max"&&fields[0].toObject().value("sort").toInt()==2);
    const auto before=executeAccessQueryPlan(db,compileAccessQuery(original),{}),after=executeAccessQueryPlan(db,compileAccessQuery(recovered->sql),{});
    assert(before.columns==after.columns&&before.columnTypes==after.columnTypes&&before.rows.size()==2&&after.rows.size()==2);
    const auto groups=[](const auto& rows){QSet<QString> labels;for(const auto& row:rows){assert(row[0].toInt()==10);labels.insert(row[1].toString());}return labels;};
    assert(groups(before.rows)==groups(after.rows)&&groups(after.rows)==QSet<QString>({"A","B"}));
    for(const auto* unsupported:{
        "SELECT TOP 1 Max(reverse_rank_c.score) AS highest,reverse_rank_b.label FROM reverse_rank_a INNER JOIN (reverse_rank_b INNER JOIN reverse_rank_c ON reverse_rank_b.id=reverse_rank_c.b) ON reverse_rank_a.id=reverse_rank_c.a GROUP BY reverse_rank_b.label",
        "SELECT TOP 10 PERCENT Max(reverse_rank_c.score) AS highest,reverse_rank_b.label FROM reverse_rank_a INNER JOIN (reverse_rank_b INNER JOIN reverse_rank_c ON reverse_rank_b.id=reverse_rank_c.b) ON reverse_rank_a.id=reverse_rank_c.a GROUP BY reverse_rank_b.label ORDER BY Max(reverse_rank_c.score) DESC",
        "SELECT TOP 1 Sum(reverse_rank_c.score) AS highest,reverse_rank_b.label FROM reverse_rank_a INNER JOIN (reverse_rank_b INNER JOIN reverse_rank_c ON reverse_rank_b.id=reverse_rank_c.b) ON reverse_rank_a.id=reverse_rank_c.a GROUP BY reverse_rank_b.label ORDER BY Sum(reverse_rank_c.score) DESC",
        "SELECT TOP 1 Max(reverse_rank_b.label) AS highest,reverse_rank_a.id FROM reverse_rank_a INNER JOIN (reverse_rank_b INNER JOIN reverse_rank_c ON reverse_rank_b.id=reverse_rank_c.b) ON reverse_rank_a.id=reverse_rank_c.a GROUP BY reverse_rank_a.id ORDER BY Max(reverse_rank_b.label) DESC"
    })assert(!nativeQueryDesignFromSql(db,unsupported));
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(name);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(original);
        const auto open=[&](bool modify){
            QTimer::singleShot(0,editor,[&,modify]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
                auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==7&&grid->item(0,1)->data(Qt::UserRole+1).toString()=="Max");
                auto* top=dialog->findChild<QSpinBox*>("native-query-builder-top");assert(top&&top->value()==1);
                if(modify)top->setValue(3);
                auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
            });editor->findChild<QPushButton*>("native-query-design")->click();
        };
        open(false);assert(source->toPlainText()==original);open(true);assert(source->toPlainText()!=original);
        auto changed=executeAccessQueryPlan(db,compileAccessQuery(source->toPlainText()),{});assert(changed.rows.size()==3&&changed.rows[2][0].toInt()==9&&changed.rows[2][1].toString()=="C");
        editor->findChild<QPushButton*>("native-query-run")->click();auto* grid=editor->findChild<QTableView*>();assert(grid&&grid->model()->rowCount()==3&&grid->model()->index(2,1).data().toString()=="C");
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    const auto revision=findNativeDocument(db,"query",name);assert(revision&&QJsonDocument::fromJson(revision->definition.toUtf8()).object().value("visual_query").toObject().value("design").toObject().value("top").toInt()==3);
    assert(window.deleteDatabaseObject(1,name).value("error").toInt()==0);assert(sql.exec("DROP TABLE reverse_rank_a"));assert(sql.exec("DROP TABLE reverse_rank_b"));assert(sql.exec("DROP TABLE reverse_rank_c"));
}

void testNativeQualifiedDuplicateProjectionReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE reverse_dup_a(id INTEGER PRIMARY KEY,label TEXT,link INTEGER)"));
    assert(sql.exec("CREATE TABLE reverse_dup_b(id INTEGER PRIMARY KEY,label TEXT)"));
    assert(sql.exec("INSERT INTO reverse_dup_a VALUES(5,'a5',100),(7,'a7',200),(8,'orphan',999)"));
    assert(sql.exec("INSERT INTO reverse_dup_b VALUES(100,'b100'),(200,'b200')"));sql.finish();
    const QString name="Native qualified duplicate projection";
    const QString original="SELECT TOP 1 reverse_dup_a.id,reverse_dup_a.label,reverse_dup_b.id,reverse_dup_b.label FROM reverse_dup_a INNER JOIN reverse_dup_b ON reverse_dup_a.link=reverse_dup_b.id ORDER BY reverse_dup_a.id DESC,reverse_dup_b.id DESC;";
    const auto recovered=nativeQueryDesignFromSql(db,original);assert(recovered);
    const auto fields=recovered->state.value("fields").toArray();assert(fields.size()==4&&fields[0].toObject().value("alias").toString().isEmpty()&&fields[2].toObject().value("alias").toString().isEmpty());
    const auto before=executeAccessQueryPlan(db,compileAccessQuery(original),{}),after=executeAccessQueryPlan(db,compileAccessQuery(recovered->sql),{});
    const QStringList expectedNames{"reverse_dup_a.id","reverse_dup_a.label","reverse_dup_b.id","reverse_dup_b.label"};
    assert(before.columns==expectedNames&&before.columns==after.columns&&before.columnTypes==after.columnTypes&&before.rows==after.rows&&after.rows.size()==1);
    assert(after.rows[0][0].toInt()==7&&after.rows[0][1].toString()=="a7"&&after.rows[0][2].toInt()==200&&after.rows[0][3].toString()=="b200");
    for(const auto* unsupported:{
        "SELECT reverse_dup_a.id,reverse_dup_a.id FROM reverse_dup_a",
        "SELECT reverse_dup_a.id AS same,reverse_dup_b.id AS same FROM reverse_dup_a INNER JOIN reverse_dup_b ON reverse_dup_a.link=reverse_dup_b.id",
        "SELECT reverse_dup_a.id,reverse_dup_b.id,reverse_dup_a.label AS [reverse_dup_b.id] FROM reverse_dup_a INNER JOIN reverse_dup_b ON reverse_dup_a.link=reverse_dup_b.id"
    })assert(!nativeQueryDesignFromSql(db,unsupported));
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(name);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(original);
        const auto open=[&](bool modify){
            QTimer::singleShot(0,editor,[&,modify]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
                auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==5&&grid->item(0,1)->text()=="reverse_dup_a.id"&&grid->item(2,1)->text()=="reverse_dup_b.id"&&grid->item(0,2)->text().isEmpty());
                auto* top=dialog->findChild<QSpinBox*>("native-query-builder-top");assert(top&&top->value()==1);
                if(modify)top->setValue(2);
                auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
            });editor->findChild<QPushButton*>("native-query-design")->click();
        };
        open(false);assert(source->toPlainText()==original);open(true);assert(source->toPlainText()!=original);
        auto changed=executeAccessQueryPlan(db,compileAccessQuery(source->toPlainText()),{});assert(changed.columns==expectedNames&&changed.rows.size()==2&&changed.rows[1][0].toInt()==5&&changed.rows[1][2].toInt()==100);
        editor->findChild<QPushButton*>("native-query-run")->click();auto* grid=editor->findChild<QTableView*>();assert(grid&&grid->model()->rowCount()==2&&grid->model()->index(1,2).data().toInt()==100);
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    const auto revision=findNativeDocument(db,"query",name);assert(revision&&QJsonDocument::fromJson(revision->definition.toUtf8()).object().value("visual_query").toObject().value("design").toObject().value("top").toInt()==2);
    // The genuine saved query now has qualified output columns. Access
    // permits query.source.field references to those names.
    assert(installAccessQueryViews(db)>=0);
    const QString childName="Native qualified child projection";
    const QString childSql="SELECT [Native qualified duplicate projection].[reverse_dup_a].[id],[Native qualified duplicate projection].[reverse_dup_b].[label] FROM [Native qualified duplicate projection] ORDER BY [Native qualified duplicate projection].[reverse_dup_a].[id] DESC;";
    const auto child=nativeQueryDesignFromSql(db,childSql);assert(child);
    const auto childFields=child->state.value("fields").toArray();
    assert(childFields.size()==2&&childFields[0].toObject().value("name").toString()=="reverse_dup_a.id"&&childFields[0].toObject().value("alias").toString()=="id"&&childFields[1].toObject().value("alias").toString()=="label");
    const auto originalChild=executeAccessQueryPlan(db,compileAccessQuery(childSql),{}),rebuiltChild=executeAccessQueryPlan(db,compileAccessQuery(child->sql),{});
    assert(originalChild.columns==QStringList({"id","label"})&&originalChild.columns==rebuiltChild.columns&&originalChild.columnTypes==rebuiltChild.columnTypes&&originalChild.rows==rebuiltChild.rows&&rebuiltChild.rows.size()==2&&rebuiltChild.rows[0][0].toInt()==7&&rebuiltChild.rows[0][1].toString()=="b200");
    assert(sql.exec("CREATE TABLE reverse_dup_dotted([x.y] INTEGER4)"));sql.finish();
    assert(!nativeQueryDesignFromSql(db,"SELECT [reverse_dup_dotted].[x].[y] FROM reverse_dup_dotted"));
    assert(!nativeQueryDesignFromSql(db,"SELECT [Native qualified duplicate projection].[reverse_dup_a].[absent] FROM [Native qualified duplicate projection]"));
    assert(sql.exec("DROP TABLE reverse_dup_dotted"));sql.finish();
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(childName);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(childSql);
        const auto open=[&](bool modify){
            QTimer::singleShot(0,editor,[&,modify]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
                auto* grid=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(grid&&grid->rowCount()==4&&grid->item(0,1)->text()=="reverse_dup_a.id"&&grid->item(0,2)->text()=="id");
                if(modify)grid->item(0,4)->setText(">= 7");
                auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
            });editor->findChild<QPushButton*>("native-query-design")->click();
        };
        open(false);assert(source->toPlainText()==childSql);open(true);assert(source->toPlainText()!=childSql);
        const auto rows=executeAccessQueryPlan(db,compileAccessQuery(source->toPlainText()),{});assert(rows.columns==QStringList({"id","label"})&&rows.rows.size()==1&&rows.rows[0][0].toInt()==7&&rows.rows[0][1].toString()=="b200");
        editor->findChild<QPushButton*>("native-query-run")->click();auto* grid=editor->findChild<QTableView*>();assert(grid&&grid->model()->rowCount()==1&&grid->model()->index(0,1).data().toString()=="b200");
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    assert(window.deleteDatabaseObject(1,childName).value("error").toInt()==0);
    assert(window.deleteDatabaseObject(1,name).value("error").toInt()==0);assert(installAccessQueryViews(db)>=0);assert(sql.exec("DROP TABLE reverse_dup_a"));assert(sql.exec("DROP TABLE reverse_dup_b"));
}

void testNativeJoinedUpdateReverse(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE reverse_update_d(id INTEGER PRIMARY KEY,stamp DATETIME,seq INTEGER4)"));
    assert(sql.exec("CREATE TABLE reverse_update_s(stamp DATETIME,seq INTEGER4,alt INTEGER4)"));
    assert(sql.exec("INSERT INTO reverse_update_d VALUES(1,'2026-01-01 00:00:00',11),(2,'2026-01-02 00:00:00',12)"));
    assert(sql.exec("INSERT INTO reverse_update_s VALUES('2026-01-01 00:00:00',22,33)"));sql.finish();
    const QString name="Native direct joined update";
    const QString original="UPDATE reverse_update_d INNER JOIN reverse_update_s ON reverse_update_d.stamp=reverse_update_s.stamp SET reverse_update_d.seq=[reverse_update_s].[seq];";
    const auto recovered=nativeQueryDesignFromSql(db,original);assert(recovered);
    assert(recovered->state.value("action").toObject().value("type").toString()=="update"&&recovered->state.value("action").toObject().value("updates").toObject().value("seq").toString()=="[reverse_update_s].[seq]");
    const auto values=[&]{QList<int> values;assert(sql.exec("SELECT seq FROM reverse_update_d ORDER BY id"));while(sql.next())values.append(sql.value(0).toInt());sql.finish();return values;};
    const QList<int> initial{11,12},first{22,12},edited{33,12};assert(values()==initial);
    // Preparing and restoring the design has not executed a single write.
    for(const auto& text:QStringList{original,recovered->sql}){
        assert(db.transaction());auto dao=makeDaoDatabase(db);dao->member("Execute",{VbaValue::string(text.toStdString()),VbaValue::integer(128)});
        assert(dao->member("RecordsAffected",{}).asNumber()==1&&values()==first);assert(db.rollback());assert(values()==initial);
    }
    for(const auto* unsupported:{
        "UPDATE reverse_update_d INNER JOIN reverse_update_s ON reverse_update_d.stamp=reverse_update_s.stamp SET reverse_update_d.seq=reverse_update_s.seq+1",
        "UPDATE reverse_update_d INNER JOIN reverse_update_s ON reverse_update_d.stamp=reverse_update_s.stamp SET reverse_update_d.seq=reverse_update_s.seq WHERE reverse_update_d.id=1",
        "UPDATE reverse_update_d LEFT JOIN reverse_update_s ON reverse_update_d.stamp=reverse_update_s.stamp SET reverse_update_d.seq=reverse_update_s.seq",
        "UPDATE reverse_update_d INNER JOIN reverse_update_s ON reverse_update_d.stamp=reverse_update_s.stamp SET reverse_update_d.seq=reverse_update_s.stamp"
    })assert(!nativeQueryDesignFromSql(db,unsupported));
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText(name);auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");source->setPlainText(original);
        const auto open=[&](bool modify){
            QTimer::singleShot(0,editor,[&,modify]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-query-builder");
                QTimer::singleShot(0,dialog,[&,modify]{
                    auto* actionDialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(actionDialog&&actionDialog->objectName()=="native-query-action");
                    auto* type=actionDialog->findChild<QComboBox*>("native-query-action-type");assert(type&&type->currentData().toString()=="update"&&!(type->model()->flags(type->model()->index(type->findData("delete"),0))&Qt::ItemIsEnabled));
                    auto* updates=actionDialog->findChild<QTableWidget*>("native-query-action-updates");assert(updates&&updates->rowCount()==3);int row=-1;
                    for(int i=0;i<updates->rowCount();++i)if(updates->item(i,0)->text()=="seq")row=i;
                    assert(row>=0&&updates->item(row,0)->checkState()==Qt::Checked);auto* edit=qobject_cast<QLineEdit*>(updates->cellWidget(row,1));assert(edit&&edit->text()=="[reverse_update_s].[seq]");
                    if(modify)edit->setText("[reverse_update_s].[alt]");
                    actionDialog->findChild<QPushButton*>("native-query-action-apply")->click();
                });dialog->findChild<QPushButton*>("native-query-builder-action")->click();assert(values()==initial);
                auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply&&apply->isEnabled());apply->click();
            });editor->findChild<QPushButton*>("native-query-design")->click();
        };
        open(false);assert(source->toPlainText()==original&&values()==initial);open(true);assert(source->toPlainText()!=original&&values()==initial);
        assert(compileAccessQuery(source->toPlainText()).daoQueryType==48);
        editor->findChild<QPushButton*>("native-query-run")->click();assert(values()==edited);
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    const auto revision=findNativeDocument(db,"query",name);assert(revision&&QJsonDocument::fromJson(revision->definition.toUtf8()).object().value("visual_query").toObject().value("design").toObject().value("action").toObject().value("updates").toObject().value("seq").toString()=="[reverse_update_s].[alt]");
    assert(window.deleteDatabaseObject(1,name).value("error").toInt()==0);assert(sql.exec("DROP TABLE reverse_update_d"));assert(sql.exec("DROP TABLE reverse_update_s"));
}

void testNativeConditionalReferenceImport(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QTemporaryDir tmp;assert(tmp.isValid());
    const QByteArray source=R"FORM(Begin Form
Width =4000
Begin Section
Height =500
Begin TextBox
Name ="Amount"
Width =1600
Height =300
ConditionalFormat = Begin
0x0102
End
End
End
End
)FORM";
    const auto origin=QString::fromLatin1(QCryptographicHash::hash("native-conditional-gui-probe",QCryptographicHash::Sha256).toHex());
    const auto sourceHash=QString::fromLatin1(QCryptographicHash::hash(source,QCryptographicHash::Sha256).toHex());
    QSqlQuery q(db);assert(q.exec("SAVEPOINT conditional_gui_test"));const auto cleanup=qScopeGuard([&]{assert(q.exec("ROLLBACK TO conditional_gui_test")&&q.exec("RELEASE conditional_gui_test"));action(window,"Aktualisieren")->trigger();});
    assert(q.prepare("INSERT INTO _la_access_artifacts(source_sha256,source_filename,kind,name,status,format,detail,source_bytes) VALUES (?,'synthetic.mdb','form','ConditionalGuiSynthetic','source_only','access-saveastext','',?)"));
    q.addBindValue(origin);q.addBindValue(source);assert(q.exec());q.finish();
    const QJsonObject rule{{"index",0},{"type",0},{"operator",5},{"expression1",QJsonObject{{"managed_type","Int32"},{"value","100"}}},
        {"expression2",QJsonValue::Null},{"fore_color",255},{"back_color",16777215},{"font_bold",true},{"font_italic",false},{"font_underline",false},{"enabled",true}};
    const QJsonObject object{{"kind","form"},{"name","ConditionalGuiSynthetic"},{"source_sha256",sourceHash},{"status","inspected"},
        {"controls",QJsonArray{QJsonObject{{"control","Amount"},{"status","read"},{"count",1},{"rules",QJsonArray{rule}}}}}};
    const QByteArray bytes=QJsonDocument(QJsonObject{{"format","linaccess-access11-conditional-reference-v1"},{"source_sha256",origin},{"handoff_sha256",QString(64,'b')},
        {"access_version","11.0"},{"view","design"},{"records_read",false},{"vba_requested",false},{"objects",QJsonArray{object}}}).toJson();
    const auto path=tmp.filePath("reference.json");QFile file(path);assert(file.open(QIODevice::WriteOnly)&&file.write(bytes)==bytes.size());file.close();
    auto* import=window.findChild<QAction*>("native-conditional-reference-import");assert(import);
    const auto run=[&](QMessageBox::StandardButton choice){
        bool chooserSeen=false,promptSeen=false;
        QTimer::singleShot(0,&window,[&]{
            auto* dialog=qobject_cast<QFileDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-conditional-reference-file");
            chooserSeen=true;dialog->selectFile(path);
            QTimer::singleShot(0,&window,[&]{auto* prompt=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(prompt&&prompt->button(choice));promptSeen=true;prompt->button(choice)->click();});
            static_cast<QDialog*>(dialog)->accept();
        });
        import->trigger();assert(chooserSeen&&promptSeen);
    };
    run(QMessageBox::No);assert(!nativeConditionalReferenceFromProject(db,source,"form","ConditionalGuiSynthetic"));
    run(QMessageBox::Yes);auto found=nativeConditionalReferenceFromProject(db,source,"form","ConditionalGuiSynthetic");
    assert(found&&found->complete()&&found->supported["amount"].front().matches(VbaValue::integer(99)));
    run(QMessageBox::Yes);assert(q.prepare("SELECT COUNT(*) FROM _la_access_artifacts WHERE source_sha256=? AND kind='conditional_reference'"));
    q.addBindValue(origin);assert(q.exec()&&q.next()&&q.value(0).toInt()==1);q.finish();
    assert(q.prepare("SELECT source_bytes FROM _la_access_artifacts WHERE source_sha256=? AND kind='form'"));
    q.addBindValue(origin);assert(q.exec()&&q.next()&&q.value(0).toByteArray()==source);q.finish();
}

void testNativeReportConditionalDesigner(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE report_conditional_gui(id INTEGER4 PRIMARY KEY, grp INTEGER4, amount INTEGER4)"));assert(q.exec("INSERT INTO report_conditional_gui VALUES(1,1,10),(2,2,20)"));q.finish();
    const QString name="Native report condition GUI";QTemporaryDir output;assert(output.isValid());
    QTimer::singleShot(0,&window,[&]{
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-report-designer");
        designer->findChild<QLineEdit*>("native-report-name")->setText(name);designer->findChild<QPlainTextEdit*>("native-report-sql")->setPlainText("SELECT grp,amount FROM report_conditional_gui ORDER BY id");
        QTimer::singleShot(0,designer,[&]{auto* modal=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(modal&&modal->objectName()=="native-report-group-designer");auto* grid=modal->findChild<QTableWidget*>("native-report-groups-list");assert(grid);modal->findChild<QPushButton*>("native-report-group-add")->click();qobject_cast<QComboBox*>(grid->cellWidget(0,0))->setCurrentText("grp");qobject_cast<QLineEdit*>(grid->cellWidget(0,3))->setText("=Sum([amount])");modal->findChild<QDialogButtonBox*>("native-report-group-buttons")->button(QDialogButtonBox::Ok)->click();});
        designer->findChild<QPushButton*>("native-report-group-design")->click();
        designer->findChild<QLineEdit*>("native-report-footer-expression")->setText("=Count(*)");
        auto* launch=designer->findChild<QPushButton*>("native-report-conditional");assert(launch);
        auto edit=[&](QString targetName,QString text,bool accept){QTimer::singleShot(0,designer,[&,targetName,text,accept]{auto* modal=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(modal&&modal->objectName()=="native-conditional-designer");auto* target=modal->findChild<QComboBox*>("conditional-target");assert(target->findData(targetName)>=0);target->setCurrentIndex(target->findData(targetName));if(modal->findChild<QPushButton*>("conditional-delete")->isEnabled()==false)modal->findChild<QPushButton*>("conditional-add")->click();auto* type=modal->findChild<QComboBox*>("conditional-type-1");assert(type&&type->count()==2);modal->findChild<QComboBox*>("conditional-operator-1")->setCurrentIndex(5);modal->findChild<QLineEdit*>("conditional-first-1")->setText(text);modal->findChild<QCheckBox*>("conditional-bold-1")->setChecked(true);modal->findChild<QDialogButtonBox*>("conditional-buttons")->button(accept?QDialogButtonBox::Ok:QDialogButtonBox::Cancel)->click();});launch->click();};
        edit("amount","15",true);edit("amount","5",false);edit("native_group_footer_0","15",true);edit("native_report_summary","3",true);assert(!findNativeDocument(db,"report",name));
        bool seenPreview=false;
        QTimer::singleShot(0,designer,[&]{auto* preview=dynamic_cast<AccessFormPreview*>(QApplication::activeModalWidget());assert(preview&&preview->documentName()==name&&preview->hasDataSource()&&!findNativeDocument(db,"report",name));assert(preview->exportReportPdf(output.filePath("report-draft-condition.pdf")));seenPreview=true;preview->reject();});
        designer->findChild<QPushButton*>("native-report-preview")->click();assert(seenPreview&&!findNativeDocument(db,"report",name));
        designer->findChild<QPushButton*>("native-report-save")->click();const auto revision=findNativeDocument(db,"report",name);assert(revision);
        const auto body=QJsonDocument::fromJson(revision->definition.toUtf8()).object();const auto rule=body.value("conditional_formats").toObject().value("amount").toArray().at(0).toObject();assert(rule.value("expression1").toString()=="15"&&rule.value("font_bold").toBool());assert(body.value("conditional_formats").toObject().value("native_group_footer_0").toArray().at(0).toObject().value("expression1").toString()=="15");assert(body.value("footer_expression").toString()=="=Count(*)"&&body.value("conditional_formats").toObject().value("native_report_summary").toArray().at(0).toObject().value("expression1").toString()=="3");designer->reject();
    });action(window,"+ Bericht")->trigger();
    const auto stored=loadNativeStoredReport(db,name);assert(stored);AccessFormPreview preview(name,stored->layout,stored->code,db,nullptr,false,{},std::nullopt,0,-1,stored->recordSource);assert(preview.exportReportPdf(output.filePath("report-condition.pdf"))&&preview.close());
    assert(window.deleteDatabaseObject(3,name).value("error").toInt()==0);assert(q.exec("DROP TABLE report_conditional_gui"));
}

void testNativeConditionalDesigner(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE conditional_design_gui(id INTEGER PRIMARY KEY, amount INTEGER)"));
    assert(q.exec("INSERT INTO conditional_design_gui VALUES(1,10)"));q.finish();
    const QString name="Conditional design GUI";
    QTimer::singleShot(0,&window,[&]{
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText(name);
        designer->findChild<QComboBox*>("native-form-source")->setCurrentText("conditional_design_gui");
        auto* fields=designer->findChild<QListWidget*>("native-form-fields");for(int i=0;i<fields->count();++i)fields->item(i)->setCheckState(Qt::Checked);
        auto* launch=designer->findChild<QPushButton*>("native-form-conditional");assert(launch);
        auto edit=[&](const QString& text,bool accept){
            QTimer::singleShot(0,designer,[&,text,accept]{
                auto* modal=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(modal&&modal->objectName()=="native-conditional-designer");
                auto* target=modal->findChild<QComboBox*>("conditional-target");assert(target&&target->findData("amount")>=0);target->setCurrentIndex(target->findData("amount"));
                if(modal->findChild<QLabel*>("conditional-count")->text().contains("0 / 3"))modal->findChild<QPushButton*>("conditional-add")->click();
                modal->findChild<QComboBox*>("conditional-operator-1")->setCurrentIndex(5);
                modal->findChild<QLineEdit*>("conditional-first-1")->setText(text);
                modal->findChild<QCheckBox*>("conditional-bold-1")->setChecked(true);
                modal->findChild<QDialogButtonBox*>("conditional-buttons")->button(accept?QDialogButtonBox::Ok:QDialogButtonBox::Cancel)->click();
            });launch->click();
        };
        edit("20",true);edit("5",false);
        auto* undo=designer->findChild<QPushButton*>("native-designer-undo");auto* redo=designer->findChild<QPushButton*>("native-designer-redo");assert(undo&&redo&&undo->isEnabled());undo->click();
        QTimer::singleShot(0,designer,[&]{auto* modal=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(modal&&modal->objectName()=="native-conditional-designer");auto* target=modal->findChild<QComboBox*>("conditional-target");target->setCurrentIndex(target->findData("amount"));assert(modal->findChild<QLabel*>("conditional-count")->text().contains("0 / 3"));modal->findChild<QDialogButtonBox*>("conditional-buttons")->button(QDialogButtonBox::Cancel)->click();});
        launch->click();assert(redo->isEnabled());redo->click();
        QTimer::singleShot(0,designer,[&]{auto* modal=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(modal&&modal->objectName()=="native-conditional-designer");auto* target=modal->findChild<QComboBox*>("conditional-target");assert(target->findData("id")>=0);target->setCurrentIndex(target->findData("id"));modal->findChild<QPushButton*>("conditional-add")->click();modal->findChild<QComboBox*>("conditional-type-1")->setCurrentIndex(2);assert(!modal->findChild<QLineEdit*>("conditional-first-1")->isEnabled());modal->findChild<QCheckBox*>("conditional-italic-1")->setChecked(true);modal->findChild<QDialogButtonBox*>("conditional-buttons")->button(QDialogButtonBox::Ok)->click();});
        launch->click();
        QTimer::singleShot(0,designer,[&]{
            auto* modal=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(modal&&modal->objectName()=="native-conditional-designer");
            auto* target=modal->findChild<QComboBox*>("conditional-target");target->setCurrentIndex(target->findData("amount"));assert(modal->findChild<QLabel*>("conditional-count")->text().contains("1 / 3"));
            auto* add=modal->findChild<QPushButton*>("conditional-add");add->click();add->click();assert(!add->isEnabled());
            modal->findChild<QComboBox*>("conditional-operator-2")->setCurrentIndex(5);modal->findChild<QLineEdit*>("conditional-first-2")->setText("30");
            modal->findChild<QComboBox*>("conditional-operator-3")->setCurrentIndex(4);modal->findChild<QLineEdit*>("conditional-first-3")->setText("100");
            auto* remove=modal->findChild<QPushButton*>("conditional-delete");
            QTimer::singleShot(0,modal,[&]{auto* deletion=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(deletion&&deletion->objectName()=="conditional-delete-dialog");deletion->findChild<QCheckBox*>("conditional-delete-2")->setChecked(true);deletion->findChild<QDialogButtonBox*>("conditional-delete-buttons")->button(QDialogButtonBox::Ok)->click();});remove->click();
            assert(add->isEnabled()&&modal->findChild<QLineEdit*>("conditional-first-2")->text()=="100");
            QTimer::singleShot(0,modal,[&]{auto* deletion=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(deletion&&deletion->objectName()=="conditional-delete-dialog");deletion->findChild<QCheckBox*>("conditional-delete-2")->setChecked(true);deletion->findChild<QDialogButtonBox*>("conditional-delete-buttons")->button(QDialogButtonBox::Ok)->click();});remove->click();
            add->click();assert(modal->findChild<QLineEdit*>("conditional-first-2")->text().isEmpty());
            QTimer::singleShot(0,modal,[&]{auto* deletion=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(deletion&&deletion->objectName()=="conditional-delete-dialog");deletion->findChild<QCheckBox*>("conditional-delete-2")->setChecked(true);deletion->findChild<QDialogButtonBox*>("conditional-delete-buttons")->button(QDialogButtonBox::Ok)->click();});remove->click();
            modal->findChild<QDialogButtonBox*>("conditional-buttons")->button(QDialogButtonBox::Ok)->click();
        });launch->click();
        auto* title=designer->findChild<QLineEdit*>("native-form-caption");
        QApplication::setActiveWindow(designer);designer->activateWindow();title->setFocus();QTest::keyClick(title,Qt::Key_S,Qt::ControlModifier);QApplication::processEvents();
        const auto revision=findNativeDocument(db,"form",name);assert(revision);
        const auto body=QJsonDocument::fromJson(revision->definition.toUtf8()).object();
        const auto rules=body.value("conditional_formats").toObject().value("amount").toArray();
        assert(rules.size()==1&&rules[0].toObject().value("expression1").toString()=="20"&&rules[0].toObject().value("font_bold").toBool());
        const auto focusRule=body.value("conditional_formats").toObject().value("id").toArray().at(0).toObject();assert(focusRule.value("type").toInt()==2&&focusRule.value("font_italic").toBool()&&!focusRule.contains("expression1"));
        designer->reject();
    });action(window,"+ Formular")->trigger();
    const auto stored=loadNativeStoredForm(db,name);assert(stored);AccessFormPreview preview(stored->name,stored->layout,stored->code,db);
    auto* amount=preview.findChild<QLineEdit*>("access-control-amount");auto* id=preview.findChild<QLineEdit*>("access-control-id");assert(amount&&id&&amount->text()=="10"&&amount->font().bold());
    preview.show();QApplication::setActiveWindow(&preview);preview.activateWindow();amount->setFocus();QApplication::processEvents();assert(!id->font().italic());id->setFocus();QApplication::processEvents();assert(id->font().italic());amount->setFocus();QApplication::processEvents();assert(!id->font().italic()&&preview.close());
    assert(window.deleteDatabaseObject(2,name).value("error").toInt()==0);
    assert(q.exec("DROP TABLE conditional_design_gui"));
}

void testNativeProjectGuiExtensions(MainWindow& window,QSqlDatabase db,const std::function<void(const char*)>& phase) {
    testNativeFocusedRequery(window,db);
    testNativeDataFieldFocus(window,db);
    testActiveNativeDataSheetSelection(window,db);
    testNativeDataSheetRectangleWrites(window,db);
    testLongNativeTableAndQueryEditors(window,db);
    testNativeGeneratedEnterBehavior(window,db);
    testNativeLayoutAlignment(window,db);phase("native visual form alignment and sizing");
    testNativeReportDesignerHistory(window,db);phase("native report designer undo/redo and revert");
    testNativeFormDesignerRevert(window,db);phase("native form saved-draft revert");
    testNativeQueryReverse(window,db);phase("native SQL to visual query reverse");
    testNativeQueryJoinReverse(window,db);phase("native joined SQL to visual query reverse");
    testNativeQueryTotalsReverse(window,db);phase("native totals and saved-query source reverse");
    testNativeQueryCriteriaReverse(window,db);phase("native alternative criteria reverse");
    testNativeQueryCalculatedReverse(window,db);phase("native calculated projection reverse");
    testNativeQueryRightJoinBudget(window,db);phase("native optimized right join reverse");
    testNativeQueryWildcardReverse(window,db);phase("native wildcard projection reverse");
    testNativeQueryCalculatedTotalsReverse(window,db);phase("native calculated total operands reverse");
    testNativeQueryCalculatedGroupingReverse(window,db);phase("native calculated grouping and ordering reverse");
    testNativeQueryAliasExpressionReverse(window,db);phase("native grouped alias expression reverse");
    testNativeQueryWrappedAggregateReverse(window,db);phase("native wrapped aggregate criteria reverse");
    testNativeQueryNestedInnerReverse(window,db);phase("native nested inner graph reverse");
    testNativeQueryNegatedExclusionsReverse(window,db);phase("native negated integer exclusion reverse");
    testNativeQueryCalendarDateReverse(window,db);phase("native calendar date expression reverse");
    testNativeQueryCalculatedCriterionReverse(window,db);phase("native calculated field criteria reverse");
    testNativeQueryNestedRightReverse(window,db);phase("native nested right orientation reverse");
    testNativeQueryDirectFormValuesReverse(window,db);phase("native direct form control SQL reverse");
    testNativeQueryRepeatedFieldsReverse(window,db);phase("native repeated physical field reverse");
    testNativeGroupedPhysicalExpressionReverse(window,db);phase("native grouped physical expression reverse");
    testNativeCalculatedNestedRightRootReverse(window,db);phase("native calculated nested right root reverse");
    testNativeRankedNestedInnerGroupsReverse(window,db);phase("native ranked nested inner groups reverse");
    testNativeQualifiedDuplicateProjectionReverse(window,db);phase("native qualified duplicate projection reverse");
    testNativeJoinedUpdateReverse(window,db);phase("native joined update reverse");
    testNativePhysicalDefaultKeys(window,db);
    testNativeActivePhysicalDefaultKeys(window,db);
    testNativeJoinedQueryDatasheet(window,db);phase("native joined query editable datasheet");
    testNativeJoinedQueryGridFilters(window,db);phase("native joined query typed overlays");
    testNativeRegionalDateTimePaste(window,db);phase("native regional datetime paste");
    testNativeRepaintObject(window,db);
    testNativeSetValueDoubleEvaluation(window,db);
    testNativeFormRecordFields(window,db);
    phase("native control commands and form record fields");
    testNativeProjectFilters(window,db);
    testNativeTypedSelectionFilters(window,db);phase("typed physical table and read-only query selection filters");
    testNativeSelectionValueKinds(window,db,phase);phase("event-bound advanced form filters");
    testNativeWindowStateCommands(window,db);
    testNativeMoveSize(window,db);
    testNativeControlGeometry(window,db);
    testNativeChoiceControlGeometry(window,db);
    testNativeFormExtent(window,db);
    testNativeFormInterior(window,db);
    phase("native form window and control geometry");
    testNativeReportControlGeometry(window,db);
    testNativeReportEventGeometry(window,db);
    testNativeGroupedEventGeometry(window,db);
    testNativeReportFormatGeometryWrite(window,db);
    testNativeReportFormatThenPrintGeometry(window,db);
    testNativeGroupFormatGeometryWrite(window,db);
    testNativeGroupedDetailFormatGeometry(window,db);
    testNativeGroupedFormatVisibility(window,db);
    testNativeBoundControlIsVisibleRead(window,db);
    testNativeReportPrintIsVisibleAssignment(window,db);
    testNativeReportPrintIsVisibleAfterFormat(window,db);
    phase("native report geometry and Format/Print events");
    testNativeMacroContinuations(window,db);
    phase("native filters, window commands and macro continuations");
    testNativeSqlObjectProperties(window,db);
    testNativeModuleDebugger(window,db);
    phase("native SQL object properties and module debugger");
    testNativeCapabilityReport(window,db);
    testNativeConditionCoercions(window,db);
    testNativeConditionalReferenceImport(window,db);phase("native conditional-format reference import");
    testNativeConditionalDesigner(window,db);phase("native conditional-format designer");
    testNativeReportConditionalDesigner(window,db);phase("native report conditional-format designer");
}
