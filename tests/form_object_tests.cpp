#include <iostream>
#include <QColor>
#include <QPalette>
#include <QMouseEvent>
#include "native_grid_mime.hpp"
#include "access_table_import.hpp"
#include "vba_qt_value.hpp"
#include <QJsonDocument>
#include <QTableWidget>
#include <QDialogButtonBox>
#include "native_document_catalog.hpp"
#include "native_stored_form.hpp"
#include "native_form_controls.hpp"
#include "native_conditional_reference.hpp"
#include "access_form_preview.hpp"
#include "access_form_objects.hpp"
#include "access_query.hpp"
#include "access_format.hpp"
#include "native_access_warnings.hpp"
#include <QLineEdit>
#include <QScrollArea>
#include <QClipboard>
#include <QMimeData>
#include <QTest>
#include <QLabel>
#include <QComboBox>
#include <QToolBar>
#include <QToolButton>
#include <QAction>
#include <QMainWindow>
#include <QStatusBar>
#include <QProgressBar>
#include <QMessageBox>
#include <QMenuBar>
#include <QMenu>
#include <QPushButton>
#include <QSqlQuery>
#include <QApplication>
#include <QTableView>
#include <QListView>
#include <QCheckBox>
#include <QScrollBar>
#include <QHeaderView>
#include <QFileDialog>
#include <QFile>
#include <QTemporaryDir>
#include <QTimer>
#include <QFileInfo>
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>

namespace {
void testPostCloseGlobalForms() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","post-close-forms");
    db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);assert(query.exec("CREATE TABLE records(id INTEGER PRIMARY KEY, label TEXT)"));
    assert(query.exec("INSERT INTO records VALUES(1,'before')"));
    auto otherDb=QSqlDatabase::addDatabase("QSQLITE","post-close-other-project");
    otherDb.setDatabaseName(":memory:");assert(otherDb.open());
    QSqlQuery otherQuery(otherDb);assert(otherQuery.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,label TEXT)"));
    assert(otherQuery.exec("INSERT INTO records VALUES(1,'other project')"));
    const QByteArray form=R"FORM(Begin Form
RecordSource ="records"
Begin Section
Height =1000
Begin TextBox
Name ="label"
ControlSource ="label"
End
End
End
)FORM";
    const QByteArray code=R"VBA(
Sub CloseAndContinue()
DoCmd.Close acForm, "closing"
If Forms.Count <> 1 Then Err.Raise 5
If Forms(0).Name <> "survivor" Then Err.Raise 5
Forms!survivor!label = "after close"
Forms!survivor.Dirty = False
End Sub
)VBA";
    QMainWindow owner,otherOwner;
    AccessFormPreview survivor("survivor",form,{},db,&owner);
    AccessFormPreview closing("closing",form,code,db,&owner);
    AccessFormPreview unrelated("survivor",form,{},otherDb,&otherOwner);
    survivor.show();closing.show();unrelated.show();QApplication::processEvents();
    auto stale=makePreviewFormObject(closing);
    std::vector<VbaValue> none;const auto result=closing.executeProcedure("CloseAndContinue",none);
    assert(result.status==VbaExecutionStatus::Completed&&!closing.isVisible()&&survivor.isVisible());
    assert(query.exec("SELECT label FROM records WHERE id=1")&&query.next()&&query.value(0).toString()=="after close");query.finish();
    assert(otherQuery.exec("SELECT label FROM records WHERE id=1")&&otherQuery.next()&&otherQuery.value(0).toString()=="other project");otherQuery.finish();
    int error=0;try{(void)stale->member("Name",{});}catch(const VbaRuntimeError& e){error=e.number;}assert(error==2450);
    assert(survivor.close()&&unrelated.close());
}
void testRuntimeTextControlSource() {
    auto db=QSqlDatabase::addDatabase("QSQLITE","runtime-text-controlsource");
    db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE rebind_rows(id INTEGER PRIMARY KEY, title TEXT, quantity INTEGER, optional TEXT)"));
    assert(query.exec("INSERT INTO rebind_rows VALUES(1,'first',12,NULL),(2,'second',34,'present')"));
    const QByteArray form=R"FORM(Begin Form
RecordSource ="rebind_rows"
Begin Section
Height =2000
Begin TextBox
Name ="editor"
ControlSource ="title"
End
Begin TextBox
Name ="mirror"
ControlSource ="=Nz([editor],0)"
Top =400
End
Begin TextBox
Name ="notes"
Top =800
End
Begin CommandButton
Name ="Switch"
OnClick ="[Event Procedure]"
Top =1200
End
End
End
)FORM";
    const QByteArray code=R"VBA(
Sub Switch_Click()
Me.Controls("editor").ControlSource = "[quantity]"
End Sub
)VBA";
    AccessFormPreview preview("rebind form",form,code,db);preview.show();
    QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto control=root->member("Controls",{linaccess::VbaValue::string("editor")}).object;
    auto* editor=preview.findChild<QLineEdit*>("access-control-editor");
    auto* mirror=preview.findChild<QLineEdit*>("access-control-mirror");
    auto* notes=preview.findChild<QLineEdit*>("access-control-notes");
    auto* selector=preview.findChild<QComboBox*>("access-record-selector");
    assert(editor&&mirror&&notes&&selector&&editor->text()=="first"&&mirror->text()=="first");
    root->assignItem("notes",linaccess::VbaValue::string("unbound note"));
    const auto position=selector->currentIndex();
    preview.findChild<QPushButton*>("access-control-Switch")->click();
    assert(control->member("ControlSource",{}).asText()=="[quantity]"&&control->member("Value",{}).asNumber()==12);
    assert(editor->text()=="12"&&mirror->text()=="12"&&!editor->isReadOnly()&&!preview.hasUnsavedChanges());
    assert(selector->currentIndex()==position&&notes->text()=="unbound note");
    control->assign("Value",linaccess::VbaValue::longInteger(19));
    assert(preview.hasUnsavedChanges());
    int error=0;try{control->assign("ControlSource",linaccess::VbaValue::string("title"));}catch(const linaccess::VbaRuntimeError& e){error=e.number;}
    assert(error==3251&&control->member("ControlSource",{}).asText()=="[quantity]"&&control->member("Value",{}).asNumber()==19);
    root->assign("Dirty",linaccess::VbaValue::logical(false));
    assert(query.exec("SELECT title,quantity,optional FROM rebind_rows WHERE id=1")&&query.next());
    assert(query.value(0).toString()=="first"&&query.value(1).toInt()==19&&query.value(2).isNull());query.finish();
    control->assign("ControlSource",linaccess::VbaValue::string("= [quantity] + 1"));
    assert(control->member("Value",{}).asNumber()==20&&editor->text()=="20"&&mirror->text()=="20"&&editor->isReadOnly()&&!preview.hasUnsavedChanges());
    error=0;try{control->assign("Value",linaccess::VbaValue::longInteger(99));}catch(const linaccess::VbaRuntimeError& e){error=e.number;}assert(error!=0);
    control->assign("ControlSource",linaccess::VbaValue::string("optional"));
    assert(control->member("Value",{}).kind==linaccess::VbaValue::Kind::Null&&editor->text().isEmpty()&&!editor->isReadOnly()&&!preview.hasUnsavedChanges());
    selector->setCurrentIndex(2);
    assert(control->member("Value",{}).asText()=="present"&&editor->text()=="present");
    control->assign("ControlSource",linaccess::VbaValue::string("title"));
    assert(control->member("Value",{}).asText()=="second"&&mirror->text()=="second");
    error=0;try{control->assign("ControlSource",linaccess::VbaValue::string("unknown_field"));}catch(const linaccess::VbaRuntimeError& e){error=e.number;}
    assert(error==3265&&control->member("ControlSource",{}).asText()=="title"&&editor->text()=="second");
    control->assign("Value",linaccess::VbaValue::string("new second"));root->assign("Dirty",linaccess::VbaValue::logical(false));
    assert(query.exec("SELECT title,quantity,optional FROM rebind_rows WHERE id=2")&&query.next());assert(query.value(0).toString()=="new second"&&query.value(1).toInt()==34&&query.value(2).toString()=="present");query.finish();
    assert(!preview.hasUnsavedChanges()&&notes->text()=="unbound note");
    control->assign("ControlSource",linaccess::VbaValue::string("=1/0"));
    assert(control->member("Value",{}).kind==linaccess::VbaValue::Kind::Error&&editor->isReadOnly());
    control->assign("ControlSource",linaccess::VbaValue::string("title"));
    assert(control->member("Value",{}).asText()=="new second"&&editor->text()=="new second"&&!editor->isReadOnly());
    auto unbound=root->member("Controls",{linaccess::VbaValue::string("notes")}).object;
    unbound->assign("ControlSource",linaccess::VbaValue::string("optional"));
    assert(unbound->member("Value",{}).asText()=="present"&&notes->text()=="present"&&!preview.hasUnsavedChanges());
    unbound->assign("Value",linaccess::VbaValue::string("bound note"));
    root->assign("Dirty",linaccess::VbaValue::logical(false));
    assert(query.exec("SELECT title,quantity,optional FROM rebind_rows WHERE id=2")&&query.next());assert(query.value(0).toString()=="new second"&&query.value(1).toInt()==34&&query.value(2).toString()=="bound note");query.finish();
    assert(preview.close());
    AccessFormPreview reopened("rebind form",form,code,db);
    assert(makePreviewFormObject(reopened)->member("Controls",{linaccess::VbaValue::string("editor")}).object->member("ControlSource",{}).asText()=="title");
    assert(reopened.close());
}
void testNativeTableDefaults() {
    auto db=QSqlDatabase::addDatabase("QSQLITE","form-table-defaults"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE defaults_rows(id INTEGER PRIMARY KEY AUTOINCREMENT,qty INTEGER DEFAULT 7,label TEXT DEFAULT 'table value',flag BOOLEAN DEFAULT 0)"));
    const QByteArray layout=R"LAYOUT(Begin Form
RecordSource ="defaults_rows"
OnCurrent ="[Event Procedure]"
Begin Section
Height =1200
Begin TextBox
Name ="qty"
ControlSource ="qty"
DefaultValue ="11"
End
Begin TextBox
Name ="label"
ControlSource ="label"
End
Begin CheckBox
Name ="flag"
ControlSource ="flag"
End
End
End
)LAYOUT";
    const QByteArray code=R"VBA(Sub Form_Current()
Me.Tag=CStr(Me!qty) & ":" & Me!label & ":" & CStr(Me!flag)
End Sub
Sub StoreDefaults()
Me!label="saved value"
Me.Dirty=False
End Sub
)VBA";
    AccessFormPreview preview("table defaults",layout,code,db); preview.show(); QApplication::processEvents();
    auto object=makePreviewFormObject(preview);
    assert(preview.hasDataSource());
    assert(object->member("Tag",{}).asText()=="11:table value:False");
    assert(!object->member("Dirty",{}).truthy());
    assert(sql.exec("SELECT COUNT(*) FROM defaults_rows") && sql.next() && sql.value(0).toInt()==0); sql.finish();
    std::vector<linaccess::VbaValue> args;
    assert(preview.executeProcedure("StoreDefaults",args).status==linaccess::VbaExecutionStatus::Completed);
    assert(sql.exec("SELECT qty,label,flag FROM defaults_rows") && sql.next());
    assert(sql.value(0).toInt()==11 && sql.value(1).toString()=="saved value" && sql.value(2).toInt()==0); sql.finish();
    assert(preview.close());
}
void testNativeStatusMeter() {
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-status-meter"); db.setDatabaseName(":memory:"); assert(db.open());
    QMainWindow window; window.setCentralWidget(new QWidget(&window));
    const QByteArray source="Begin Form\nBegin Section\nHeight =600\nEnd\nEnd\n";
    const QByteArray module=R"VBA(Sub StartMeter()
If Not IsNull(SysCmd(Action:=acSysCmdInitMeter,Argument2:="Loading rows",Argument3:=200)) Then Err.Raise 5
End Sub
Sub AdvanceMeter()
SysCmd acSysCmdUpdateMeter,Argument2:=100
End Sub
Sub StatusMessage()
Application.SysCmd acSysCmdSetStatus,"Sorting rows"
End Sub
Sub ClearMessage()
SysCmd acSysCmdClearStatus
End Sub
Sub BusyProcedure()
DoCmd.Hourglass HourglassOn:=True
If Screen.MousePointer<>vbHourglass Then Err.Raise 5
NestedBusy
If Screen.MousePointer<>vbHourglass Then Err.Raise 5
End Sub
Sub NestedBusy()
If Screen.MousePointer<>vbHourglass Then Err.Raise 5
End Sub
Sub BusyFailure()
DoCmd.Hourglass True
Err.Raise 5
End Sub
Sub EchoOff()
Application.Echo EchoOn:=False,bstrStatusBarText:="Importing rows"
End Sub
Sub EchoOn()
DoCmd.Echo EchoOn:=True,StatusBarText:="Ready"
End Sub


)VBA";
    AccessFormPreview preview("native status",source,module,db,&window);
    window.show(); preview.show(); QApplication::processEvents();
    std::vector<linaccess::VbaValue> args;
    assert(preview.executeProcedure("StartMeter",args).status==linaccess::VbaExecutionStatus::Completed);
    auto* status=window.statusBar();
    auto* meter=status->findChild<QProgressBar*>("access-syscmd-meter");
    assert(meter && meter->maximum()==200 && meter->value()==0 && status->currentMessage()=="Loading rows");
    assert(preview.executeProcedure("AdvanceMeter",args).status==linaccess::VbaExecutionStatus::Completed && meter->value()==100);
    const auto application=makePreviewApplicationObject(preview);
    assert(!QApplication::overrideCursor());
    assert(preview.executeProcedure("BusyProcedure",args).status==linaccess::VbaExecutionStatus::Completed && !QApplication::overrideCursor());
    assert(preview.executeProcedure("BusyFailure",args).errorNumber==5 && !QApplication::overrideCursor());
    const auto screen=application->member("Screen",{}).object;
    screen->assign("MousePointer",linaccess::VbaValue::integer(11));
    assert(QApplication::overrideCursor() && screen->member("MousePointer",{}).asNumber()==11);
    screen->assign("MousePointer",linaccess::VbaValue::integer(0));
    assert(!QApplication::overrideCursor());
    QApplication::setOverrideCursor(QCursor(Qt::CrossCursor));
    int foreignCursorError=0;
    try { application->member("DoCmd",{}).object->member("Hourglass",{linaccess::VbaValue::logical(true)}); }
    catch(const linaccess::VbaRuntimeError& failure) { foreignCursorError=failure.number; }
    assert(foreignCursorError==3251 && QApplication::overrideCursor()->shape()==Qt::CrossCursor);
    QApplication::restoreOverrideCursor();

    assert(preview.executeProcedure("EchoOff",args).status==linaccess::VbaExecutionStatus::Completed);
    auto* selector=preview.findChild<QComboBox*>("access-record-selector"); assert(selector);
    assert(!window.centralWidget()->updatesEnabled() && !selector->updatesEnabled() && status->updatesEnabled());
    assert(status->currentMessage()=="Importing rows" && meter->value()==100);
    AccessFormPreview late("echo late",source,{},db,&window); late.show(); QApplication::processEvents();
    auto* lateSelector=late.findChild<QComboBox*>("access-record-selector"); assert(lateSelector && !lateSelector->updatesEnabled());
    QMessageBox message(QMessageBox::Information,"Native modal message","Synthetic modal message",QMessageBox::Ok,&window);
    QTimer::singleShot(0,&message,[&] { assert(message.updatesEnabled()); message.accept(); });
    message.exec();
    assert(preview.executeProcedure("EchoOn",args).status==linaccess::VbaExecutionStatus::Completed);
    assert(window.centralWidget()->updatesEnabled() && selector->updatesEnabled() && lateSelector->updatesEnabled());
    assert(status->currentMessage()=="Ready" && meter->value()==100);
    assert(late.close());
    window.centralWidget()->setUpdatesEnabled(false);
    application->member("Echo",{linaccess::VbaValue::logical(false)});
    application->member("Echo",{linaccess::VbaValue::logical(true)});
    assert(!window.centralWidget()->updatesEnabled()); window.centralWidget()->setUpdatesEnabled(true);

    int error=0;
    try { application->member("SysCmd",{linaccess::VbaValue::integer(2),linaccess::VbaValue::integer(201)}); }
    catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
    assert(error==5 && meter->value()==100);
    assert(preview.executeProcedure("StatusMessage",args).status==linaccess::VbaExecutionStatus::Completed);
    assert(!status->findChild<QProgressBar*>("access-syscmd-meter") && status->currentMessage()=="Sorting rows");
    assert(preview.executeProcedure("ClearMessage",args).status==linaccess::VbaExecutionStatus::Completed && status->currentMessage().isEmpty());
    assert(preview.close()); error=0;
    try { application->member("SysCmd",{linaccess::VbaValue::integer(5)}); }
    catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
    assert(error==2450);
}

void testNativeFilePicker() {
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-file-picker"); db.setDatabaseName(":memory:"); assert(db.open());
    QTemporaryDir directory; assert(directory.isValid()); const auto path=directory.filePath("picker.txt");
    QFile file(path); assert(file.open(QIODevice::WriteOnly)); assert(file.write("synthetic picker fixture")==24); file.close();
    const QByteArray source="Begin Form\nBegin Section\nHeight =600\nEnd\nEnd\n";
    const QByteArray module=R"VBA(Sub PickFile()
Dim picker As Office.FileDialog, filters As Office.FileDialogFilters, entry As Office.FileDialogFilter
Dim selected As Office.FileDialogSelectedItems, item As Variant, count As Long
Set picker=Application.FileDialog(DialogType:=msoFileDialogFilePicker)
If Not TypeOf picker Is Office.FileDialog Then Err.Raise 5
picker.Title="Native file selection"
picker.AllowMultiSelect=False
picker.InitialFileName=Me.Tag
Set filters=picker.Filters
filters.Clear
filters.Add "Second","*.csv"
filters.Add "First","*.txt",Position:=1
count=0
For Each entry In filters
count=count+1
If Not TypeOf entry Is Office.FileDialogFilter Then Err.Raise 5
If count=1 And entry.Description<>"First" Then Err.Raise 5
If count=2 And entry.Description<>"Second" Then Err.Raise 5
Next
If count<>2 Then Err.Raise 5
picker.FilterIndex=2
filters.Delete filter:=1
If filters.Count<>1 Or filters(1).Description<>"Second" Or picker.FilterIndex<>1 Then Err.Raise 5
On Error Resume Next
filters.Delete filter:=0
count=Err.Number
On Error GoTo 0
If count<>5 Then Err.Raise 5
If filters.Count<>1 Then Err.Raise 5
filters.Delete filter:=1
If filters.Count<>0 Or picker.FilterIndex<>1 Then Err.Raise 5
filters.Clear
count=0
For Each entry In filters
Err.Raise 5
Next
filters.Add Description:="Text files",Extensions:="*.txt"
filters.Add Description:="Remove before Show",Extensions:="*.csv"
filters.Delete filter:=2
If filters.Count<>1 Then Err.Raise 5
Set entry=filters.Item(1)
If entry.Description<>"Text files" Or entry.Extensions<>"*.txt" Then Err.Raise 5
If picker.Show<>-1 Then Err.Raise 5
Set selected=picker.SelectedItems
If selected.Count<>1 Then Err.Raise 5
For Each item In selected
count=count+1
Me.Tag=item
Next
If count<>1 Or picker.SelectedItems(1)<>Me.Tag Then Err.Raise 5
End Sub
Sub CancelFile()
Dim picker As FileDialog
Set picker=Application.FileDialog(msoFileDialogFilePicker)
If picker.Title<>"Native file selection" Then Err.Raise 5
If picker.Show<>0 Then Err.Raise 5
If picker.SelectedItems.Count<>0 Then Err.Raise 5
End Sub
Sub PickFolder()
Dim picker As Office.FileDialog
Set picker=Application.FileDialog(msoFileDialogFolderPicker)
picker.InitialFileName=Me.Tag
If picker.DialogType<>4 Then Err.Raise 5
If picker.Show<>-1 Then Err.Raise 5
Me.Tag=picker.SelectedItems(1)
End Sub
)VBA";
    AccessFormPreview preview("native picker",source,module,db); preview.show(); QApplication::processEvents();
    auto object=makePreviewFormObject(preview); object->assign("Tag",linaccess::VbaValue::string(path.toStdString()));
    QTimer::singleShot(0,&preview,[path] {
        auto* dialog=qobject_cast<QFileDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->objectName()=="access-file-dialog");
        assert(dialog->windowTitle()=="Native file selection" && dialog->fileMode()==QFileDialog::ExistingFile);
        assert(dialog->nameFilters().size()==1 && dialog->nameFilters().front().contains("*.txt"));
        dialog->selectFile(path); assert(QMetaObject::invokeMethod(dialog,"accept",Qt::DirectConnection));
    });
    std::vector<linaccess::VbaValue> args;
    const auto picked=preview.executeProcedure("PickFile",args);
    assert(picked.status==linaccess::VbaExecutionStatus::Completed);
    assert(object->member("Tag",{}).asText()==path.toStdString());
    QTimer::singleShot(0,&preview,[] {
        auto* dialog=qobject_cast<QFileDialog*>(QApplication::activeModalWidget()); assert(dialog); dialog->reject();
    });
    assert(preview.executeProcedure("CancelFile",args).status==linaccess::VbaExecutionStatus::Completed);
    object->assign("Tag",linaccess::VbaValue::string(directory.path().toStdString()));
    QTimer::singleShot(0,&preview,[folder=directory.path()] {
        auto* dialog=qobject_cast<QFileDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->fileMode()==QFileDialog::Directory);
        dialog->setDirectory(QFileInfo(folder).absolutePath()); dialog->selectFile(folder);
        assert(QMetaObject::invokeMethod(dialog,"accept",Qt::DirectConnection));
    });
    assert(preview.executeProcedure("PickFolder",args).status==linaccess::VbaExecutionStatus::Completed);
    assert(QFileInfo(QString::fromStdString(object->member("Tag",{}).asText())).isDir());
    auto picker=makePreviewApplicationObject(preview)->member("FileDialog",{linaccess::VbaValue::longInteger(3)}).object;
    auto selected=picker->member("SelectedItems",{}).object;
    assert(preview.close()); int error=0;
    try { selected->member("Count",{}); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
    assert(error==2450);
}
}

void testNativeBoundControlTips() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-bound-control-tips");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB,source_sha256 TEXT,status TEXT,format TEXT)"));
    assert(query.exec("CREATE TABLE BoundTips(ID INTEGER4 PRIMARY KEY, NameText TEXT, Amount DOUBLE)"));
    assert(query.exec("INSERT INTO BoundTips VALUES(1,'original',7.5)"));query.finish();
    const QJsonObject options{{"nametext",QJsonObject{{"control_tip_text","Text \"eingeben\""},{"locked",true}}},{"amount",QJsonObject{{"control_tip_text",QString(255,'x')}}}};
    QJsonObject definition{{"table","BoundTips"},{"fields",QJsonArray{"NameText","Amount"}},{"field_options",options},{"vba",""}};
    const auto stored=nativeStoredForm("Bound tips",definition,db);
    const auto revision=storeNativeDesign(db,"form","Bound tips",definition,std::nullopt);
    const auto opened=loadNativeStoredForm(db,"Bound tips");assert(opened&&opened->layout==stored.layout);
    AccessFormPreview preview(opened->name,opened->layout,opened->code,db);
    auto root=makePreviewFormObject(preview);
    const auto name=root->objectMember("NameText",{}).object,amount=root->objectMember("Amount",{}).object;
    assert(name&&amount&&name->member("ControlTipText",{}).asText()=="Text \"eingeben\""&&name->member("Locked",{}).truthy());
    assert(amount->member("ControlTipText",{}).asText().size()==255);
    assert(preview.findChild<QWidget*>("access-control-NameText")->toolTip()=="Text \"eingeben\"");
    assert(preview.findChild<QWidget*>("access-control-Amount")->toolTip()==QString(255,'x'));
    assert(preview.close());
    for(const auto& [bad,number]:std::vector<std::pair<QJsonValue,int>>{{QString(256,'x'),5},{QString("a\nb"),5},{QJsonValue(1),13}}) {
        auto changed=definition;auto fields=options,field=fields["nametext"].toObject();field.insert("control_tip_text",bad);fields["nametext"]=field;changed["field_options"]=fields;
        int failure=0;try{(void)nativeStoredForm("Bound tips",changed,db);}catch(const VbaRuntimeError& error){failure=error.number;}assert(failure==number);
        assert(findNativeDocument(db,"form","Bound tips")->definition==revision.definition);
    }
    assert(query.exec("SELECT NameText,Amount FROM BoundTips")&&query.next()&&query.value(0).toString()=="original"&&query.value(1).toDouble()==7.5&&!query.next());query.finish();
}

void testNativeControlTipAuthoring() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-control-tip-design");db.setDatabaseName(directory.filePath("tips.linaccess"));assert(db.open());
    QSqlQuery query(db);assert(query.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));query.finish();
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB,source_sha256 TEXT,status TEXT,format TEXT)"));query.finish();
    QJsonArray controls{
        QJsonObject{{"type","CommandButton"},{"name","HintButton"},{"caption","Weiter"},{"tag","keep"},{"control_tip_text","Vorher"}},
        QJsonObject{{"type","TextBox"},{"name","HintInput"}},
        QJsonObject{{"type","Label"},{"name","HintLabel"},{"caption","Beschreibung"}}
    };
    QWidget parent;
    const auto editor=[](){auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-form-controls-editor");return dialog;};
    QTimer::singleShot(0,&parent,[&] {
        auto* dialog=editor();auto* grid=dialog->findChild<QTableWidget*>("native-form-controls-grid");
        auto* tip=dialog->findChild<QLineEdit*>("native-form-control-tip-text");auto* tag=dialog->findChild<QLineEdit*>("native-form-control-tag");
        assert(grid&&tip&&tag&&tip->isEnabled()&&tip->maxLength()==255&&tip->text()=="Vorher");
        tip->setText("Weiter mit \"Änderung\"");
        grid->setCurrentCell(1,1);assert(tip->text().isEmpty());tip->setText(QString(255,'x'));
        grid->setCurrentCell(2,1);tip->setText("Beschreibung öffnen");
        grid->setCurrentCell(0,1);assert(tip->text()=="Weiter mit \"Änderung\""&&tag->text()=="keep");
        // A temporary unsupported type disables the property without
        // destroying the row's draft when the user changes their mind.
        auto* type=qobject_cast<QComboBox*>(grid->cellWidget(0,0));type->setCurrentText("Subform");
        assert(!tip->isEnabled()&&tip->text().isEmpty());tag->setText("keep-v2");
        type->setCurrentText("CommandButton");assert(tip->isEnabled()&&tip->text()=="Weiter mit \"Änderung\"");
        grid->setCurrentCell(1,1);assert(tip->text()==QString(255,'x'));
        dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
    });
    assert(editNativeFormControls(&parent,controls,{},{},"TipDesign",db));
    assert(controls[0].toObject().value("control_tip_text")=="Weiter mit \"Änderung\""&&controls[0].toObject().value("tag")=="keep-v2");
    assert(controls[1].toObject().value("control_tip_text").toString().size()==255&&controls[2].toObject().value("control_tip_text")=="Beschreibung öffnen");
    QJsonObject definition{{"table",""},{"fields",QJsonArray{}},{"caption","Hinweise"},{"controls",controls},{"vba",""}};
    (void)nativeStoredForm("TipDesign",definition,db);
    auto revision=storeNativeDesign(db,"form","TipDesign",definition,std::nullopt);
    const auto verify=[&](const QString& inputTip) {
        const auto stored=loadNativeStoredForm(db,"TipDesign");assert(stored);
        AccessFormPreview preview(stored->name,stored->layout,stored->code,db);
        const auto root=makePreviewFormObject(preview);
        for(const auto& [name,tip]:std::vector<std::pair<QString,QString>>{{"HintButton","Weiter mit \"Änderung\""},{"HintInput",inputTip},{"HintLabel","Beschreibung öffnen"}}) {
            const auto control=root->objectMember(name.toStdString(),{}).object;
            auto* widget=preview.findChild<QWidget*>("access-control-"+name);
            assert(control&&widget&&control->member("ControlTipText",{}).asText()==tip.toStdString()&&widget->toolTip()==tip);
        }
        assert(preview.close());
    };
    verify(QString(255,'x'));
    const auto before=controls;
    QTimer::singleShot(0,&parent,[&]{auto* dialog=editor();auto* tip=dialog->findChild<QLineEdit*>("native-form-control-tip-text");assert(tip->text()=="Weiter mit \"Änderung\"");tip->setText("not saved");dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Cancel)->click();});
    assert(!editNativeFormControls(&parent,controls,{},{},"TipDesign",db)&&controls==before);
    assert(findNativeDocument(db,"form","TipDesign")->definition==revision.definition);
    QTimer::singleShot(0,&parent,[&]{auto* dialog=editor();auto* grid=dialog->findChild<QTableWidget*>("native-form-controls-grid");grid->setCurrentCell(1,1);auto* tip=dialog->findChild<QLineEdit*>("native-form-control-tip-text");assert(tip->text()==QString(255,'x'));tip->clear();dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();});
    assert(editNativeFormControls(&parent,controls,{},{},"TipDesign",db));
    definition.insert("controls",controls);(void)nativeStoredForm("TipDesign",definition,db);revision=storeNativeDesign(db,"form","TipDesign",definition,revision);
    verify("");
    auto invalid=controls;auto object=invalid[0].toObject();object.insert("control_tip_text",QString(256,'x'));invalid[0]=object;
    int failure=0;try{(void)nativeFormControls(invalid,{},{},{});}catch(const VbaRuntimeError& error){failure=error.number;}assert(failure==5);
    assert(findNativeDocument(db,"form","TipDesign")->definition==revision.definition);
    db.close();
    auto reopened=QSqlDatabase::addDatabase("QSQLITE","native-control-tip-reopen");reopened.setDatabaseName(directory.filePath("tips.linaccess"));assert(reopened.open());
    const auto saved=loadNativeStoredForm(reopened,"TipDesign");assert(saved);
    const auto reopenedLayout=parseAccessFormLayout(QString::fromUtf8(saved->layout));QMap<QString,QString> tips;
    for(const auto& control:reopenedLayout.controls)tips.insert(control.name,control.controlTipText);
    assert(tips.value("HintButton")=="Weiter mit \"Änderung\""&&tips.value("HintInput").isEmpty()&&tips.value("HintLabel")=="Beschreibung öffnen");
}

void testNativeWindowChrome() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-window-chrome");db.setDatabaseName(":memory:");assert(db.open());
    struct Example {QByteArray options;bool control,close;int minmax,border;};
    const std::vector<Example> examples={
        {"",true,true,3,2},
        {"MinButton = NotDefault\n",true,true,2,2},
        {"MaxButton = NotDefault\n",true,true,1,2},
        {"MinButton = NotDefault\nMaxButton = NotDefault\n",true,true,0,2},
        {"ControlBox = NotDefault\n",false,true,3,2},
        {"CloseButton = NotDefault\n",true,false,3,2},
        {"BorderStyle = 3\n",true,true,3,3},
        {"BorderStyle = 0\n",true,true,3,0},
        {"BorderStyle = 1\nMinMaxButtons = 1\n",true,true,1,1}
    };
    QMainWindow project;project.show();QApplication::processEvents();
    for(const auto& example:examples) {
        const QByteArray source="Begin Form\n"+example.options+"Begin Section\nHeight =1500\nEnd\nEnd\n";
        const auto layout=parseAccessFormLayout(QString::fromUtf8(source));
        assert(layout.controlBox==example.control&&layout.closeButton==example.close&&layout.minMaxButtons==example.minmax&&layout.windowBorderStyle==example.border);
        AccessFormPreview preview("Native window chrome",source,{},db,&project);
        const auto check=[&] {
            auto root=makePreviewFormObject(preview);
            assert(root->objectMember("ControlBox",{}).truthy()==example.control&&root->member("CloseButton",{}).truthy()==example.close);
            assert(root->member("MinMaxButtons",{}).asNumber()==example.minmax&&root->member("BorderStyle",{}).asNumber()==example.border);
            const auto flags=preview.windowFlags();
            const bool title=example.border!=0,box=title&&example.control,minmax=box&&example.border!=3;
            assert(flags.testFlag(Qt::FramelessWindowHint)==!title&&flags.testFlag(Qt::WindowTitleHint)==title);
            assert(flags.testFlag(Qt::WindowSystemMenuHint)==box&&flags.testFlag(Qt::WindowCloseButtonHint)==(box&&example.close));
            assert(flags.testFlag(Qt::WindowMinimizeButtonHint)==(minmax&&static_cast<bool>(example.minmax&1)));
            assert(flags.testFlag(Qt::WindowMaximizeButtonHint)==(minmax&&static_cast<bool>(example.minmax&2)));
            for(const auto* name:{"ControlBox","CloseButton","MinMaxButtons","BorderStyle"}) {
                int error=0;try{root->assign(name,VbaValue::integer(0));}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);
            }
        };
        check();preview.show();QApplication::processEvents();check();
        // Access permits programmatic closing independently of title-bar
        // controls. The native document lifetime path must remain usable.
        assert(preview.close());
    }
    const QByteArray report="Begin Report\nControlBox = NotDefault\nBegin Section\nHeight =1500\nEnd\nEnd\n";
    AccessFormPreview reportPreview("Native report chrome",report,{},db,&project);
    assert(!makePreviewFormObject(reportPreview)->member("ControlBox",{}).truthy());
    assert(!reportPreview.windowFlags().testFlag(Qt::WindowCloseButtonHint)&&reportPreview.close());
    QWidget parent(&project);const QByteArray childSource="Begin Form\nBorderStyle = 0\nBegin Section\nHeight =1500\nEnd\nEnd\n";
    AccessFormPreview child("Embedded window chrome",childSource,{},db,&parent,true);
    assert(!child.isWindow()&&makePreviewFormObject(child)->member("BorderStyle",{}).asNumber()==0&&child.close());
}

void testNativeNullControlFormat() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-null-control-format");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE NullFormRows(ID INTEGER4 PRIMARY KEY, Amount CURRENCY_TICKS, Note TEXT)"));
    assert(sql.exec("INSERT INTO NullFormRows VALUES(1,NULL,NULL)"));sql.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="NullFormRows"
Width =6000
Begin Section
Height =2200
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
Format ="0.00;(0.00);""zero"";""N/A"""
Width =2000
Height =300
End
Begin TextBox
Name ="Note"
ControlSource ="Note"
Format ="@;""not set"""
Top =400
Width =2000
Height =300
End
Begin CommandButton
Name ="Other"
Caption ="Other"
Top =800
Width =2000
Height =300
End
End
End
)FORM";
    AccessFormPreview preview("Null format bound controls",source,{},db);
    preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto* amount=preview.findChild<QLineEdit*>("access-control-Amount");auto* note=preview.findChild<QLineEdit*>("access-control-Note");
    auto* other=preview.findChild<QPushButton*>("access-control-Other");assert(amount&&note&&other);
    other->setFocus();QApplication::processEvents();
    assert(other->hasFocus()&&amount->text()=="N/A"&&note->text()=="not set");
    assert(root->item("Amount").kind==VbaValue::Kind::Null&&root->item("Note").kind==VbaValue::Kind::Null&&!preview.hasUnsavedChanges());
    amount->setFocus();QApplication::processEvents();assert(amount->hasFocus()&&amount->text().isEmpty());
    other->setFocus();QApplication::processEvents();assert(amount->text()=="N/A"&&!preview.hasUnsavedChanges());
    note->setFocus();QApplication::processEvents();assert(note->hasFocus()&&note->text().isEmpty());
    other->setFocus();QApplication::processEvents();assert(note->text()=="not set"&&!preview.hasUnsavedChanges());
    assert(sql.exec("SELECT Amount IS NULL,Note IS NULL FROM NullFormRows WHERE ID=1")&&sql.next()&&sql.value(0).toBool()&&sql.value(1).toBool());sql.finish();
    root->assignItem("Amount",VbaValue::currency(12500));root->assignItem("Note",VbaValue::string("present"));
    assert(root->item("Amount").currencyUnits==12500&&root->item("Note").asText()=="present");
    root->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT Amount,Note FROM NullFormRows WHERE ID=1")&&sql.next()&&sql.value(0).toLongLong()==12500&&sql.value(1).toString()=="present");sql.finish();
    assert(preview.close());
}

void testNativeFormDatasheetMetadata() {
    using namespace linaccess;
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
ViewsAllowed =2
RowHeight =450
DatasheetFontName ="Arial Unicode MS"
DatasheetFontHeight =7
DatasheetFontWeight =700
DatasheetGridlinesBehavior =3
DatasheetGridlinesColor =12632256
Begin Section
Begin TextBox
Name ="Hidden"
ColumnOrder =0
ColumnWidth =0
ColumnHidden =NotDefault
End
Begin TextBox
Name ="Visible"
ColumnOrder =2
ColumnWidth =1875
Visible = NotDefault
End
Begin TextBox
Name ="Default"
End
End
End
)FORM";
    const auto parsed=parseAccessFormLayout(QString::fromUtf8(source));
    assert(parsed.defaultView==2&&parsed.viewsAllowed==2&&parsed.datasheetRowHeight==450);
    assert(parsed.datasheetFont.name=="Arial Unicode MS"&&parsed.datasheetFont.size==7&&parsed.datasheetFont.weight==700);
    assert(parsed.datasheetGridlinesBehavior==3&&parsed.datasheetGridlinesColor==12632256);
    assert(parsed.controls.size()==3);
    const auto& hidden=parsed.controls[0];assert(hidden.visible&&hidden.datasheetColumnHidden==true&&hidden.datasheetColumnOrder==0&&hidden.datasheetColumnWidth==0);
    const auto& shown=parsed.controls[1];assert(!shown.visible&&!shown.datasheetColumnHidden&&shown.datasheetColumnOrder==2&&shown.datasheetColumnWidth==1875);
    const auto& defaults=parsed.controls[2];assert(!defaults.datasheetColumnHidden&&!defaults.datasheetColumnWidth&&!defaults.datasheetColumnOrder);
    const auto defaultForm=parseAccessFormLayout("Begin Form\nBegin Section\nEnd\nEnd\n");
    assert(defaultForm.defaultView==0&&defaultForm.viewsAllowed==0&&!defaultForm.datasheetFont.size&&!defaultForm.datasheetRowHeight);
    auto explicitEmptyFont=source;explicitEmptyFont.replace("Arial Unicode MS","");
    const auto emptyFont=parseAccessFormLayout(QString::fromUtf8(explicitEmptyFont));
    assert(emptyFont.datasheetFont.name.has_value()&&emptyFont.datasheetFont.name->isEmpty()&&!defaultForm.datasheetFont.name);
    for(const auto& invalid:QList<QPair<QByteArray,QByteArray>>{{"DefaultView =2","DefaultView =5"},{"ViewsAllowed =2","ViewsAllowed =3"},{"ColumnWidth =1875","ColumnWidth =-3"},{"ColumnOrder =2","ColumnOrder =-1"},{"DatasheetGridlinesBehavior =3","DatasheetGridlinesBehavior =4"}}) {
        auto wrong=source;wrong.replace(invalid.first,invalid.second);bool rejected=false;
        try{(void)parseAccessFormLayout(QString::fromUtf8(wrong));}catch(const std::runtime_error&){rejected=true;}assert(rejected);
    }
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-form-datasheet-metadata");db.setDatabaseName(":memory:");assert(db.open());
    AccessFormPreview preview("Datasheet metadata",source,{},db);
    auto root=makePreviewFormObject(preview);
    assert(root->objectMember("DefaultView",{}).asNumber()==2&&root->member("ViewsAllowed",{}).asNumber()==2);
    int error=0;try{root->assign("DefaultView",VbaValue::integer(0));}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);
    assert(root->member("DefaultView",{}).asNumber()==2&&preview.close());
}

void testNativeContinuousStaticBands() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","continuous-static-bands");
    db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);assert(query.exec("CREATE TABLE BandRows(ID INTEGER PRIMARY KEY, Note TEXT)"));
    for(int i=1;i<=20;++i) {
        assert(query.prepare("INSERT INTO BandRows VALUES(?,?)"));
        query.addBindValue(i);query.addBindValue(QString("row %1").arg(i));assert(query.exec());
    }
    query.finish();
    const QByteArray shape=R"FORM(Begin Form
DefaultView =1
RecordsetType =2
RecordSource ="BandRows"
Width =18000
Begin FormHeader
Name ="Header"
Height =600
BackColor =255
Begin Label
Name ="HeaderLabel"
Caption ="Head"
Left =1800
Top =60
Width =600
Height =300
BackStyle =1
BackColor =16711680
End
Begin Label
Name ="PrintLabel"
Caption ="Print"
Left =300
Top =60
Width =600
Height =300
BackStyle =1
BackColor =16711680
DisplayWhen =1
End
End
Begin Section
Name ="Detail"
Height =900
Begin TextBox
Name ="Note"
ControlSource ="Note"
Left =1800
Top =60
Width =3000
Height =300
End
End
Begin FormFooter
Name ="Footer"
Height =450
BackColor =65280
Begin Label
Name ="FooterLabel"
Caption ="Foot"
Left =1800
Top =60
Width =600
Height =300
BackStyle =1
BackColor =16711680
End
End
End
)FORM";
    const QByteArray appearanceCode=R"VBA(
Public Sub ChangeBandColors()
    Me.Section(1).BackColor = 65535
    Me.Controls("HeaderLabel").BackColor = 16711935
End Sub
Public Sub EmptyBandCaption()
    Me.Controls("HeaderLabel").Caption = ""
End Sub
Public Sub SetBandCaption()
    Me.Controls("HeaderLabel").Caption = "X"
    Me.Controls("HeaderLabel").ForeColor = 0
    Me.Controls("HeaderLabel").FontBold = False
    Me.Controls("HeaderLabel").TextAlign = 1
End Sub
Public Sub StyleBandCaption()
    Me.Controls("HeaderLabel").ForeColor = 65280
    Me.Controls("HeaderLabel").FontBold = True
    Me.Controls("HeaderLabel").TextAlign = 3
End Sub
Public Sub TransparentBandCaption()
    Me.Controls("HeaderLabel").BackStyle = 0
End Sub
Public Sub HideBand()
    Me.Section(1).Visible = False
    Me.Section(2).DisplayWhen = 1
End Sub
Public Sub ShowBand()
    Me.Section(1).Visible = True
    Me.Section(2).DisplayWhen = 2
    Me.Controls("PrintLabel").DisplayWhen = 2
End Sub
)VBA";
    AccessFormPreview preview("Continuous fixed bands",shape,appearanceCode,db);
    preview.resize(600,380);preview.show();QApplication::processEvents();
    auto* list=preview.findChild<QListView*>("access-form-continuous");
    auto* header=preview.findChild<QWidget*>("access-form-continuous-header");
    auto* footer=preview.findChild<QWidget*>("access-form-continuous-footer");
    assert(list&&header&&footer&&list->isVisible()&&header->isVisible()&&footer->isVisible());
    assert(header->height()==40&&footer->height()==30&&header->geometry().bottom()<list->geometry().top()&&list->geometry().bottom()<footer->geometry().top());
    assert(list->model()->rowCount()==20&&list->model()->columnCount()==1&&list->model()->data(list->model()->index(0,0)).toString()=="row 1");
    assert(list->horizontalScrollBar()->maximum()>=60&&list->verticalScrollBar()->maximum()>0);
    const int left=list->viewport()->geometry().left(),partX=left+20+120+2;
    const auto pixel=[](QWidget* w,int x,int y){return w->grab().toImage().pixelColor(x,y);};
    assert(pixel(header,left+20+20+2,6)==QColor(Qt::red)); // Print-only label is not rendered.
    assert(pixel(header,partX,6)==QColor(Qt::blue)&&pixel(footer,partX,6)==QColor(Qt::blue));
    const auto headerRect=header->geometry(),footerRect=footer->geometry();
    list->horizontalScrollBar()->setValue(60);list->verticalScrollBar()->setValue(list->verticalScrollBar()->maximum());QApplication::processEvents();
    assert(header->geometry()==headerRect&&footer->geometry()==footerRect);
    assert(pixel(header,partX-60,6)==QColor(Qt::blue)&&pixel(header,partX,6)==QColor(Qt::red));
    assert(pixel(footer,partX-60,6)==QColor(Qt::blue)&&pixel(footer,partX,6)==QColor(Qt::green));
    list->horizontalScrollBar()->setValue(0);list->verticalScrollBar()->setValue(0);QApplication::processEvents();
    const auto second=list->visualRect(list->model()->index(1,0));assert(second.isValid());
    QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,QPoint(35,second.center().y()));QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    assert(root->member("CurrentRecord",{}).asNumber()==2&&root->item("Note").asText()=="row 2"&&!preview.hasUnsavedChanges());
    assert(preview.canSwitchFormView(2));preview.switchFormView(2);
    assert(header->isHidden()&&footer->isHidden()&&list->isHidden()&&root->member("CurrentView",{}).asNumber()==2);
    assert(preview.canSwitchFormView(0));preview.switchFormView(0);
    assert(header->isVisible()&&footer->isVisible()&&list->isVisible()&&root->member("CurrentRecord",{}).asNumber()==2);
    // Exercise actual form VBA, not a second style model or mocked call.
    std::vector<VbaValue> none;
    const auto run=[&](const QString& name){const auto result=preview.executeProcedure(name,none);assert(result.status==VbaExecutionStatus::Completed);QApplication::processEvents();};
    auto heading=root->member("Section",{VbaValue::integer(1)}).object;
    auto ending=root->member("Section",{VbaValue::integer(2)}).object;
    auto label=root->objectMember("HeaderLabel",{}).object;
    auto printLabel=root->objectMember("PrintLabel",{}).object;
    list->horizontalScrollBar()->setValue(0);QApplication::processEvents();
    const int liveLeft=list->viewport()->geometry().left(),livePart=liveLeft+20+120;
    const QRect labelRect(livePart,4,40,20);
    const auto renderedLabel=[&]{return header->grab().toImage().copy(labelRect);};
    run("ChangeBandColors");
    assert(heading->member("BackColor",{}).asNumber()==65535&&label->member("BackColor",{}).asNumber()==16711935);
    assert(pixel(header,liveLeft+5,6)==QColor(Qt::yellow)&&pixel(header,livePart+2,6)==QColor(Qt::magenta));
    const auto originalGlyphs=renderedLabel();run("EmptyBandCaption");
    assert(label->member("Caption",{}).asText().empty()&&renderedLabel()!=originalGlyphs);
    const auto emptyGlyphs=renderedLabel();for(int y=0;y<emptyGlyphs.height();++y)for(int x=0;x<emptyGlyphs.width();++x)assert(emptyGlyphs.pixelColor(x,y)==QColor(Qt::magenta));
    run("SetBandCaption");const auto unstyled=renderedLabel();assert(unstyled!=emptyGlyphs&&label->member("Caption",{}).asText()=="X");
    run("StyleBandCaption");assert(renderedLabel()!=unstyled&&label->member("FontBold",{}).boolean&&label->member("TextAlign",{}).asNumber()==3&&label->member("ForeColor",{}).asNumber()==65280);
    run("TransparentBandCaption");assert(pixel(header,livePart+2,6)==QColor(Qt::yellow));
    run("HideBand");assert(header->isHidden()&&footer->isHidden()&&list->isVisible()&&!heading->member("Visible",{}).boolean&&ending->member("DisplayWhen",{}).asNumber()==1);
    assert(root->member("CurrentRecord",{}).asNumber()==2&&!preview.hasUnsavedChanges());
    assert(preview.canSwitchFormView(2));preview.switchFormView(2);
    run("ShowBand");
    assert(header->isHidden()&&footer->isHidden()&&list->isHidden()&&root->member("CurrentView",{}).asNumber()==2&&root->member("CurrentRecord",{}).asNumber()==2);
    assert(preview.canSwitchFormView(0));preview.switchFormView(0);
    assert(header->isVisible()&&footer->isVisible()&&heading->member("Visible",{}).boolean&&ending->member("DisplayWhen",{}).asNumber()==2&&printLabel->member("DisplayWhen",{}).asNumber()==2);
    assert(pixel(header,list->viewport()->geometry().left()+20+20+2,6)==QColor(Qt::blue));
    assert(root->member("CurrentRecord",{}).asNumber()==2&&!preview.hasUnsavedChanges());
    int rejected=0;try{heading->assign("DisplayWhen",VbaValue::integer(3));}catch(const VbaRuntimeError& error){rejected=error.number;}assert(rejected==5&&heading->member("DisplayWhen",{}).asNumber()==0);
    assert(preview.close());
    auto printOnly=shape;printOnly.replace("Begin FormFooter\n","Begin FormFooter\nDisplayWhen =1\n");
    AccessFormPreview noFooter("Print-only footer",printOnly,{},db);noFooter.show();QApplication::processEvents();
    assert(noFooter.findChild<QListView*>("access-form-continuous")->isVisible()&&noFooter.findChild<QWidget*>("access-form-continuous-header")->isVisible()&&noFooter.findChild<QWidget*>("access-form-continuous-footer")->isHidden());
    assert(noFooter.close());
    auto unsupported=shape;unsupported.replace("Begin Label\nName =\"HeaderLabel\"","Begin TextBox\nName =\"HeaderLabel\"");
    AccessFormPreview fallback("Unsupported bound band",unsupported,{},db);fallback.show();QApplication::processEvents();
    assert(fallback.findChild<QListView*>("access-form-continuous")->isHidden()&&fallback.findChild<QLabel*>("access-record-status")->text().contains("Endlosformular"));
    assert(fallback.close());
    assert(query.exec("SELECT ID,Note FROM BandRows ORDER BY ID"));for(int i=1;i<=20;++i){assert(query.next()&&query.value(0).toInt()==i&&query.value(1).toString()==QString("row %1").arg(i));}assert(!query.next());

    query.finish();assert(query.exec("CREATE TABLE BandAmounts(ID INTEGER PRIMARY KEY, Amount CURRENCY_TICKS)"));
    assert(query.exec("INSERT INTO BandAmounts VALUES(1,12345),(2,-45678)"));
    const QByteArray amounts=R"FORM(Begin Form
DefaultView =1
RecordsetType =2
RecordSource ="BandAmounts"
Width =6000
Begin Section
Name ="Detail"
Height =600
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
Left =120
Top =60
Width =3000
Height =300
Format ="0.00"
End
End
End
)FORM";
    const QByteArray amountCode=R"VBA(Public Sub ChangeFormat()
    Me.Controls("Amount").Format = "0.0000"
End Sub
)VBA";
    AccessFormPreview formatted("Continuous numeric format",amounts,amountCode,db);formatted.show();QApplication::processEvents();
    auto* amountView=formatted.findChild<QListView*>("access-form-continuous");assert(amountView&&amountView->isVisible());
    const auto amountText=[](qlonglong ticks,const char* mask){return QString::fromStdString(formatAccessTableNumber(VbaValue::currency(ticks),mask,255).asText());};
    assert(amountView->model()->data(amountView->model()->index(0,0)).toString()==amountText(12345,"0.00"));
    assert(formatted.executeProcedure("ChangeFormat",none).status==VbaExecutionStatus::Completed);
    assert(amountView->model()->data(amountView->model()->index(0,0)).toString()==amountText(12345,"0.0000")&&amountView->model()->data(amountView->model()->index(1,0)).toString()==amountText(-45678,"0.0000"));
    assert(!formatted.hasUnsavedChanges()&&formatted.close());
    assert(query.exec("SELECT Amount FROM BandAmounts ORDER BY ID")&&query.next()&&query.value(0).toLongLong()==12345&&query.next()&&query.value(0).toLongLong()==-45678&&!query.next());
}

void testNativeEditableContinuousExistingRows() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-editable-continuous");
    db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE EditRows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT NOT NULL CHECK(length(Note)>0), Detail TEXT)"));
    assert(query.exec("INSERT INTO EditRows(Note,Detail) VALUES('one','detail1'),('two','detail2'),('three','detail3')"));
    assert(query.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY AUTOINCREMENT, source_sha256 TEXT NOT NULL, source_filename TEXT NOT NULL, kind TEXT NOT NULL, name TEXT NOT NULL, status TEXT NOT NULL, format TEXT NOT NULL, detail TEXT NOT NULL, source_bytes BLOB, UNIQUE(source_sha256,kind,name,format))"));
    query.finish();
    const QString name="Editable continuous";
    NativeFormOptions options{true,false,false,false};options.defaultView=1;
    const QJsonObject definition{{"table","EditRows"},{"fields",QJsonArray{"ID","Note","Detail"}},{"caption","Editable rows"},{"form_options",options.definition()}};
    assert(query.exec("CREATE TABLE UnsupportedNumericRows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Amount DECIMAL_EXACT)"));query.finish();
    const QJsonObject unsupported{{"table","UnsupportedNumericRows"},{"fields",QJsonArray{"ID","Amount"}},{"caption","Unsupported writable numeric"},{"form_options",options.definition()}};
    int rejected=0;try{(void)nativeStoredForm("Numeric continuous",unsupported,db);}catch(const VbaRuntimeError& error){rejected=error.number;}assert(rejected==3251);
    auto entryOnly=options;entryOnly.dataEntry=true;entryOnly.additions=true;rejected=0;try{validateNativeFormOptions(entryOnly,true,NativeSourceView{"ID>0",{},true,false},false,false,false,true);}catch(const VbaRuntimeError& error){rejected=error.number;}assert(rejected==3251);
    (void)nativeStoredForm(name,definition,db);
    (void)storeNativeDesign(db,"form",name,definition,std::nullopt);
    QMainWindow parent;parent.show();
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    auto preview=AccessFormPreview::showDocument(AccessDocumentKind::Form,stored->name,stored->layout,stored->code,db,&parent);
    assert(preview);preview->resize(900,650);QApplication::setActiveWindow(preview);QApplication::processEvents();
    auto root=makePreviewFormObject(*preview);
    auto* list=preview->findChild<QListView*>("access-form-continuous");
    auto* note=preview->findChild<QLineEdit*>("access-control-Note");
    auto* id=preview->findChild<QLineEdit*>("access-control-ID");
    auto* detail=preview->findChild<QLineEdit*>("access-control-Detail");
    auto* canvas=preview->findChild<QWidget*>("access-form-canvas");
    assert(list&&note&&id&&detail&&canvas&&list->isVisible());
    assert(note->parentWidget()==list->viewport()&&detail->parentWidget()==list->viewport()&&id->parentWidget()==list->viewport()&&id->isReadOnly()&&!note->isReadOnly());
    assert(root->member("CurrentView",{}).asNumber()==1&&root->member("CurrentRecord",{}).asNumber()==1&&list->model()->rowCount()==3);
    const auto physical=[&](int row)->QString{assert(query.prepare("SELECT Note FROM EditRows WHERE ID=?"));query.addBindValue(row);assert(query.exec()&&query.next());const auto value=query.value(0).toString();query.finish();return value;};
    const auto rejectedFirst=list->visualRect(list->model()->index(0,0)),rejectedSecond=list->visualRect(list->model()->index(1,0));
    const auto rejectedPoint=note->geometry().center()+rejectedSecond.topLeft()-rejectedFirst.topLeft();
    QTest::mouseClick(note,Qt::LeftButton);note->selectAll();QTest::keyClick(note,Qt::Key_Backspace);QApplication::processEvents();
    assert(preview->hasUnsavedChanges()&&physical(1)=="one");
    QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,rejectedPoint);QApplication::processEvents();
    assert(root->member("CurrentRecord",{}).asNumber()==1&&list->currentIndex().row()==0&&preview->hasUnsavedChanges()&&physical(1)=="one"&&physical(2)=="two");
    QTest::mouseClick(note,Qt::LeftButton);note->selectAll();QTest::keyClicks(note,"changed one");QApplication::processEvents();
    assert(preview->hasUnsavedChanges()&&root->member("Dirty",{}).boolean&&note->text()=="changed one"&&physical(1)=="one");
    QTest::keyClick(note,Qt::Key_Tab);QApplication::processEvents();
    assert(QApplication::focusWidget()==detail&&root->member("CurrentRecord",{}).asNumber()==1&&preview->hasUnsavedChanges()&&physical(1)=="one");
    const auto first=list->visualRect(list->model()->index(0,0)),second=list->visualRect(list->model()->index(1,0));
    const auto secondField=note->geometry().center()+second.topLeft()-first.topLeft();
    assert(first.isValid()&&second.isValid()&&list->viewport()->rect().contains(secondField));
    QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,secondField);QApplication::processEvents();
    assert(root->member("CurrentRecord",{}).asNumber()==2&&physical(1)=="changed one"&&physical(2)=="two"&&!preview->hasUnsavedChanges());
    assert(note->text()=="two"&&note->parentWidget()==list->viewport()&&QApplication::focusWidget()==note);
    note->selectAll();QTest::keyClicks(note,"draft two");QApplication::processEvents();
    assert(preview->hasUnsavedChanges()&&physical(2)=="two");
    QTest::keyClick(note,Qt::Key_Escape);QApplication::processEvents();
    assert(note->text()=="two"&&physical(2)=="two"&&!preview->hasUnsavedChanges());
    note->selectAll();QTest::keyClicks(note,"saved two");QApplication::processEvents();
    QTest::keyClick(note,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
    assert(physical(2)=="saved two"&&!preview->hasUnsavedChanges()&&root->member("CurrentRecord",{}).asNumber()==2);
    assert(preview->canSwitchFormView(2));preview->switchFormView(2);
    auto* grid=preview->findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&list->isHidden()&&note->parentWidget()==canvas);
    assert(root->member("CurrentView",{}).asNumber()==2&&root->member("CurrentRecord",{}).asNumber()==2);
    assert(preview->canSwitchFormView(0));preview->switchFormView(0);
    assert(note->parentWidget()==list->viewport()&&note->isVisible()&&note->text()=="saved two"&&root->member("CurrentRecord",{}).asNumber()==2);
    assert(list->model()->rowCount()==3&&!preview->hasUnsavedChanges()&&preview->close());
    assert(query.exec("SELECT ID,Note,Detail FROM EditRows ORDER BY ID")&&query.next()&&query.value(0).toInt()==1&&query.value(1).toString()=="changed one"&&query.value(2).toString()=="detail1"&&query.next()&&query.value(0).toInt()==2&&query.value(1).toString()=="saved two"&&query.value(2).toString()=="detail2"&&query.next()&&query.value(0).toInt()==3&&query.value(1).toString()=="three"&&query.value(2).toString()=="detail3"&&!query.next());

    query.finish();
    const QByteArray importedSource=R"FORM(Begin Form
DefaultView =1
RecordsetType =0
AllowEdits =-1
AllowAdditions =0
AllowDeletions =0
RecordSource ="EditRows"
Width =6000
Begin Section
Name ="Detail"
Height =600
Begin TextBox
Name ="Note"
ControlSource ="Note"
Left =120
Top =60
Width =3000
Height =300
End
End
End
)FORM";
    AccessFormPreview imported("Imported editable continuous",importedSource,{},db,&parent);
    imported.resize(700,500);imported.show();QApplication::setActiveWindow(&imported);QApplication::processEvents();
    auto* importedList=imported.findChild<QListView*>("access-form-continuous");
    auto* importedNote=imported.findChild<QLineEdit*>("access-control-Note");
    assert(importedList&&importedNote&&importedList->isVisible()&&importedNote->parentWidget()==importedList->viewport()&&!importedNote->isReadOnly());
    const auto row3=importedList->visualRect(importedList->model()->index(2,0));assert(row3.isValid());
    QTest::mouseClick(importedList->viewport(),Qt::LeftButton,Qt::NoModifier,QPoint(row3.left()+45,row3.top()+12));QApplication::processEvents();
    auto importedRoot=makePreviewFormObject(imported);
    assert(importedRoot->member("CurrentRecord",{}).asNumber()==3&&importedNote->text()=="three"&&QApplication::focusWidget()==importedNote);
    importedNote->selectAll();QTest::keyClicks(importedNote,"imported three");QApplication::processEvents();
    assert(imported.hasUnsavedChanges()&&physical(3)=="three");
    QTest::keyClick(importedNote,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
    assert(!imported.hasUnsavedChanges()&&physical(3)=="imported three"&&physical(1)=="changed one"&&physical(2)=="saved two"&&imported.close());
}

void testNativeTypedContinuousExistingRows() {
    using namespace linaccess;
    const auto oldLocale=QLocale();QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-typed-continuous");
    db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE TypedRows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Tiny INTEGER1, Small INTEGER2, Big INTEGER4, Price CURRENCY_TICKS, Stamp DATETIME, HiddenNote TEXT)"));
    assert(query.exec("INSERT INTO TypedRows(Tiny,Small,Big,Price,Stamp,HiddenNote) VALUES(2,-3,4,123456,'2026-12-31 13:15:00','keep one'),(5,6,7,-98765,'2027-01-02 07:30:05','keep two')"));
    assert(query.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY AUTOINCREMENT, source_sha256 TEXT NOT NULL, source_filename TEXT NOT NULL, kind TEXT NOT NULL, name TEXT NOT NULL, status TEXT NOT NULL, format TEXT NOT NULL, detail TEXT NOT NULL, source_bytes BLOB, UNIQUE(source_sha256,kind,name,format))"));
    query.finish();
    NativeFormOptions options{true,false,false,false};options.defaultView=1;
    const QString name="Typed continuous";
    const QJsonObject definition{{"table","TypedRows"},{"fields",QJsonArray{"ID","Tiny","Small","Big","Price","Stamp"}},
        {"caption","Typed records"},{"form_options",options.definition()},
        {"field_formats",QJsonObject{{"small","Fixed"},{"big","General Number"},{"price","Currency"},{"stamp","General Date"}}}};
    (void)nativeStoredForm(name,definition,db);
    (void)storeNativeDesign(db,"form",name,definition,std::nullopt);
    QMainWindow parent;parent.show();
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    auto preview=AccessFormPreview::showDocument(AccessDocumentKind::Form,stored->name,stored->layout,stored->code,db,&parent);
    assert(preview);preview->resize(900,690);QApplication::setActiveWindow(preview);QApplication::processEvents();
    auto root=makePreviewFormObject(*preview);
    auto* list=preview->findChild<QListView*>("access-form-continuous");assert(list&&list->isVisible()&&list->model()->rowCount()==2);
    auto* tiny=preview->findChild<QLineEdit*>("access-control-Tiny");
    auto* small=preview->findChild<QLineEdit*>("access-control-Small");
    auto* big=preview->findChild<QLineEdit*>("access-control-Big");
    auto* price=preview->findChild<QLineEdit*>("access-control-Price");
    auto* stamp=preview->findChild<QLineEdit*>("access-control-Stamp");
    for(auto* field:{tiny,small,big,price,stamp})assert(field&&field->isVisible()&&!field->isReadOnly()&&field->parentWidget()==list->viewport());
    const auto physical=[&](int id){assert(query.prepare("SELECT Tiny,Small,Big,Price,Stamp,HiddenNote FROM TypedRows WHERE ID=?"));query.addBindValue(id);assert(query.exec()&&query.next());QVariantList result;for(int i=0;i<6;++i)result.append(query.value(i));assert(!query.next());query.finish();return result;};
    const auto first=physical(1),second=physical(2);
    const auto edit=[&](QLineEdit* field,const QString& text) {
        field->setFocus(Qt::OtherFocusReason);QApplication::processEvents();assert(QApplication::focusWidget()==field);
        field->selectAll();if(text.isEmpty())QTest::keyClick(field,Qt::Key_Backspace);else QTest::keyClicks(field,text);
        QApplication::processEvents();
    };
    const auto tab=[&](QLineEdit* field){QTest::keyClick(field,Qt::Key_Tab);QApplication::processEvents();};
    edit(tiny,"256");tab(tiny);
    assert(QApplication::focusWidget()==tiny&&tiny->text()=="256"&&preview->hasUnsavedChanges()&&physical(1)==first);
    const auto invalidFirst=list->visualRect(list->model()->index(0,0)),invalidSecond=list->visualRect(list->model()->index(1,0));
    const auto invalidTarget=tiny->geometry().center()+invalidSecond.topLeft()-invalidFirst.topLeft();
    assert(list->viewport()->rect().contains(invalidTarget));
    QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,invalidTarget);QApplication::processEvents();
    assert(root->member("CurrentRecord",{}).asNumber()==1&&list->currentIndex().row()==0&&preview->hasUnsavedChanges()&&physical(1)==first&&physical(2)==second);
    edit(tiny,"254");tab(tiny);
    assert(QApplication::focusWidget()==small&&root->item("Tiny").asNumber()==254&&physical(1)==first);
    edit(small,"-32768");tab(small);
    assert(QApplication::focusWidget()==big&&root->item("Small").asNumber()==-32768);
    edit(big,"2147483647");tab(big);
    assert(QApplication::focusWidget()==price&&root->item("Big").asNumber()==2147483647);
    edit(price,"-12,34565");tab(price);
    assert(QApplication::focusWidget()==stamp&&root->item("Price").currencyUnits==-123456&&physical(1)==first);
    edit(stamp,"2026-02-31 13:01:00");QTest::keyClick(stamp,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
    assert(preview->hasUnsavedChanges()&&QApplication::focusWidget()==stamp&&physical(1)==first);
    edit(stamp,"2026-12-30 14:25:36");
    QTest::keyClick(stamp,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
    const auto saved=physical(1);assert(!preview->hasUnsavedChanges()&&saved[0].toInt()==254&&saved[1].toInt()==-32768&&saved[2].toLongLong()==2147483647LL&&saved[3].toLongLong()==-123456&&saved[4].toString()=="2026-12-30 14:25:36"&&saved[5].toString()=="keep one");
    assert(root->member("CurrentRecord",{}).asNumber()==1&&physical(2)==second);
    const auto firstRect=list->visualRect(list->model()->index(0,0)),secondRect=list->visualRect(list->model()->index(1,0));
    const auto secondPrice=price->geometry().center()+secondRect.topLeft()-firstRect.topLeft();
    assert(list->viewport()->rect().contains(secondPrice));
    QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,secondPrice);QApplication::processEvents();
    assert(root->member("CurrentRecord",{}).asNumber()==2&&QApplication::focusWidget()==price);
    edit(price,"not-a-price");QTest::keyClick(price,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
    assert(preview->hasUnsavedChanges()&&physical(2)==second&&QApplication::focusWidget()==price);
    QTest::keyClick(price,Qt::Key_Escape);QApplication::processEvents();
    assert(!preview->hasUnsavedChanges()&&physical(2)==second&&root->item("Price").currencyUnits==-98765);
    edit(price,QString());tab(price);assert(root->item("Price").kind==VbaValue::Kind::Null);
    edit(stamp,QString());QTest::keyClick(stamp,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
    const auto nulled=physical(2);assert(!preview->hasUnsavedChanges()&&nulled[0]==second[0]&&nulled[1]==second[1]&&nulled[2]==second[2]&&nulled[3].isNull()&&nulled[4].isNull()&&nulled[5]==second[5]&&physical(1)==saved);
    assert(preview->close());QLocale::setDefault(oldLocale);
}

void testNativeFloatingContinuousRows() {
    using namespace linaccess;
    const auto oldLocale=QLocale();QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-floating-continuous");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE FloatContinuous(ID INTEGER PRIMARY KEY AUTOINCREMENT, Flt SINGLE_REAL, Wide REAL, Legacy CURRENCY_REAL, Note TEXT)"));
    assert(q.exec("INSERT INTO FloatContinuous(Flt,Wide,Legacy,Note) VALUES(1.25,1.2345678901234567,12.3456,'keep one'),(2.5,2.25,-1.25,'keep two')"));q.finish();
    assert(q.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY AUTOINCREMENT, source_sha256 TEXT NOT NULL, source_filename TEXT NOT NULL, kind TEXT NOT NULL, name TEXT NOT NULL, status TEXT NOT NULL, format TEXT NOT NULL, detail TEXT NOT NULL, source_bytes BLOB, UNIQUE(source_sha256,kind,name,format))"));q.finish();
    NativeFormOptions options{true,false,false,false};options.defaultView=1;
    const QString name="Floating continuous";
    const QJsonObject definition{{"table","FloatContinuous"},{"fields",QJsonArray{"ID","Flt","Wide","Legacy"}},{"form_options",options.definition()},
        {"field_formats",QJsonObject{{"wide","General Number"},{"legacy","Currency"}}}};
    (void)nativeStoredForm(name,definition,db);(void)storeNativeDesign(db,"form",name,definition,std::nullopt);
    QMainWindow parent;parent.show();const auto stored=loadNativeStoredForm(db,name);assert(stored);
    auto preview=AccessFormPreview::showDocument(AccessDocumentKind::Form,stored->name,stored->layout,stored->code,db,&parent);
    assert(preview);preview->resize(900,690);QApplication::setActiveWindow(preview);QApplication::processEvents();
    auto root=makePreviewFormObject(*preview);
    auto* list=preview->findChild<QListView*>("access-form-continuous");assert(list&&list->isVisible()&&list->model()->rowCount()==2);
    auto* flt=preview->findChild<QLineEdit*>("access-control-Flt");
    auto* wide=preview->findChild<QLineEdit*>("access-control-Wide");
    auto* legacy=preview->findChild<QLineEdit*>("access-control-Legacy");
    for(auto* field:{flt,wide,legacy})assert(field&&field->isVisible()&&!field->isReadOnly()&&field->parentWidget()==list->viewport());
    const auto row=[&](int id){assert(q.prepare("SELECT Flt,Wide,Legacy,Note FROM FloatContinuous WHERE ID=?"));q.addBindValue(id);assert(q.exec()&&q.next());QVariantList result;for(int i=0;i<4;++i)result.append(q.value(i));assert(!q.next());q.finish();return result;};
    const auto first=row(1),second=row(2);
    const auto edit=[&](QLineEdit* field,const QString& text){field->setFocus(Qt::OtherFocusReason);QApplication::processEvents();assert(QApplication::focusWidget()==field);field->selectAll();if(text.isEmpty())QTest::keyClick(field,Qt::Key_Backspace);else QTest::keyClicks(field,text);QApplication::processEvents();};
    const auto tab=[&](QLineEdit* field){QTest::keyClick(field,Qt::Key_Tab);QApplication::processEvents();};
    edit(flt,"3.5e38");tab(flt);assert(QApplication::focusWidget()==flt&&preview->hasUnsavedChanges()&&row(1)==first);
    edit(flt,"1,00000011920928955078125");tab(flt);
    const double precise=static_cast<double>(static_cast<float>(1.00000011920928955078125));
    assert(QApplication::focusWidget()==wide&&root->item("Flt").numericType==VbaValue::NumericType::Single&&root->item("Flt").number==precise);
    edit(wide,"1234567890,1234567");tab(wide);assert(QApplication::focusWidget()==legacy&&root->item("Wide").number==1234567890.1234567&&row(1)==first);
    edit(legacy,"-1234,5678");QTest::keyClick(legacy,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
    const auto saved=row(1);assert(!preview->hasUnsavedChanges()&&saved[0].toDouble()==precise&&saved[1].toDouble()==1234567890.1234567&&qtFieldValue(saved[2],"CURRENCY_REAL").currencyUnits==-12345678&&saved[3]==first[3]&&row(2)==second);
    const auto firstRect=list->visualRect(list->model()->index(0,0)),secondRect=list->visualRect(list->model()->index(1,0));
    const auto secondField=wide->geometry().center()+secondRect.topLeft()-firstRect.topLeft();assert(list->viewport()->rect().contains(secondField));
    QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,secondField);QApplication::processEvents();assert(root->member("CurrentRecord",{}).asNumber()==2&&QApplication::focusWidget()==wide);
    edit(wide,"1e309");QTest::keyClick(wide,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
    assert(preview->hasUnsavedChanges()&&row(2)==second);QTest::keyClick(wide,Qt::Key_Escape);QApplication::processEvents();assert(!preview->hasUnsavedChanges()&&row(2)==second);
    edit(wide,QString());QTest::keyClick(wide,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
    assert(row(2)[1].isNull()&&row(1)==saved&&!preview->hasUnsavedChanges()&&preview->close());
    assert(q.exec("UPDATE FloatContinuous SET Flt=1.2345678901234567 WHERE ID=1"));q.finish();
    const auto invalidRow=row(1);bool refused=false;
    try{AccessFormPreview invalid("Noncanonical continuous",stored->layout,stored->code,db);}
    catch(const VbaRuntimeError& error){refused=error.number==3251;}
    assert(refused&&row(1)==invalidRow);
    QLocale::setDefault(oldLocale);
}

void testNativeExactDecimalContinuousRows() {
    using namespace linaccess;
    const auto oldLocale=QLocale();QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-decimal-continuous");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE _la_import_log(source_file,kind,name,status,details)"));q.finish();
    const auto schema=parseMdbSchema("CREATE TABLE `DecimalContinuous`\n(\n`ID` INT NOT NULL,\n`Amount` NUMERIC(28,4),\n`Note` VARCHAR(30)\n);\nALTER TABLE `DecimalContinuous` ADD PRIMARY KEY (`ID`);\n");
    importAccessTable(db,"technical-decimal-continuous","DecimalContinuous",schema,parseCsvDetailed("ID,Amount,Note\n1,9007199254740993.0001,keep one\n2,-1.25,keep two\n"));
    assert(q.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY AUTOINCREMENT, source_sha256 TEXT NOT NULL, source_filename TEXT NOT NULL, kind TEXT NOT NULL, name TEXT NOT NULL, status TEXT NOT NULL, format TEXT NOT NULL, detail TEXT NOT NULL, source_bytes BLOB, UNIQUE(source_sha256,kind,name,format))"));q.finish();
    NativeFormOptions options{true,false,false,false};options.defaultView=1;
    const QString name="Exact Decimal continuous";
    const QJsonObject definition{{"table","DecimalContinuous"},{"fields",QJsonArray{"Amount"}},{"form_options",options.definition()},
        {"field_formats",QJsonObject{{"amount","General Number"}}}};
    (void)nativeStoredForm(name,definition,db);(void)storeNativeDesign(db,"form",name,definition,std::nullopt);
    QMainWindow parent;parent.show();auto stored=loadNativeStoredForm(db,name);assert(stored);
    auto preview=AccessFormPreview::showDocument(AccessDocumentKind::Form,stored->name,stored->layout,stored->code,db,&parent);
    assert(preview);preview->resize(900,690);QApplication::setActiveWindow(preview);QApplication::processEvents();
    auto root=makePreviewFormObject(*preview);
    auto* list=preview->findChild<QListView*>("access-form-continuous");auto* amount=preview->findChild<QLineEdit*>("access-control-Amount");
    assert(list&&list->isVisible()&&list->model()->rowCount()==2&&amount&&amount->isVisible()&&!amount->isReadOnly()&&amount->parentWidget()==list->viewport());
    const auto row=[&](int id){assert(q.prepare("SELECT Amount,Note FROM DecimalContinuous WHERE ID=?"));q.addBindValue(id);assert(q.exec()&&q.next());const QVariantList values{q.value(0),q.value(1)};assert(!q.next());q.finish();return values;};
    const auto first=row(1),second=row(2);assert(root->item("Amount").kind==VbaValue::Kind::Decimal&&root->item("Amount").text=="9007199254740993.0001");
    const auto edit=[&](const QString& value){amount->setFocus(Qt::OtherFocusReason);QApplication::processEvents();assert(QApplication::focusWidget()==amount);amount->selectAll();if(value.isEmpty())QTest::keyClick(amount,Qt::Key_Backspace);else QTest::keyClicks(amount,value);QApplication::processEvents();};
    const auto save=[&]{QTest::keyClick(amount,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();};
    edit("1,00001");save();assert(preview->hasUnsavedChanges()&&QApplication::focusWidget()==amount&&row(1)==first);
    edit("-999999999999999999999999,9999");save();
    const auto saved=row(1);assert(!preview->hasUnsavedChanges()&&qtFieldText(saved[0],"DECIMAL_EXACT")=="-999999999999999999999999.9999"&&saved[0].metaType().id()==QMetaType::QByteArray&&saved[1]==first[1]&&row(2)==second);
    const auto a=list->visualRect(list->model()->index(0,0)),b=list->visualRect(list->model()->index(1,0));
    const auto point=amount->geometry().center()+b.topLeft()-a.topLeft();assert(list->viewport()->rect().contains(point));
    QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,point);QApplication::processEvents();assert(root->member("CurrentRecord",{}).asNumber()==2&&QApplication::focusWidget()==amount);
    edit("9007199254740993,0002");QTest::keyClick(amount,Qt::Key_Escape);QApplication::processEvents();assert(!preview->hasUnsavedChanges()&&row(2)==second);
    edit(QString());save();assert(!preview->hasUnsavedChanges()&&row(2)[0].isNull()&&row(2)[1]==second[1]&&row(1)==saved&&preview->close());
    QLocale::setDefault(oldLocale);
}

void testNativeAddableContinuousRows() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-addable-continuous");
    db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE AddRows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT NOT NULL DEFAULT 'default note', Qty INTEGER4 DEFAULT 5, HiddenNote TEXT DEFAULT 'hidden')"));
    assert(query.exec("INSERT INTO AddRows(Note,Qty,HiddenNote) VALUES('one',2,'original')"));
    assert(query.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY AUTOINCREMENT, source_sha256 TEXT NOT NULL, source_filename TEXT NOT NULL, kind TEXT NOT NULL, name TEXT NOT NULL, status TEXT NOT NULL, format TEXT NOT NULL, detail TEXT NOT NULL, source_bytes BLOB, UNIQUE(source_sha256,kind,name,format))"));
    query.finish();
    NativeFormOptions options{true,true,false,false};options.defaultView=1;
    const QString name="Addable continuous";
    const QJsonObject definition{{"table","AddRows"},{"fields",QJsonArray{"ID","Note","Qty"}},{"caption","Add records"},{"form_options",options.definition()}};
    (void)nativeStoredForm(name,definition,db);
    (void)storeNativeDesign(db,"form",name,definition,std::nullopt);
    QMainWindow parent;parent.show();
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    auto preview=AccessFormPreview::showDocument(AccessDocumentKind::Form,stored->name,stored->layout,stored->code,db,&parent);
    assert(preview);preview->resize(900,650);QApplication::setActiveWindow(preview);QApplication::processEvents();
    auto root=makePreviewFormObject(*preview);
    auto* list=preview->findChild<QListView*>("access-form-continuous");
    auto* note=preview->findChild<QLineEdit*>("access-control-Note");
    auto* qty=preview->findChild<QLineEdit*>("access-control-Qty");
    auto* id=preview->findChild<QLineEdit*>("access-control-ID");
    assert(list&&note&&qty&&id&&list->isVisible()&&list->model()->rowCount()==2&&list->model()->headerData(1,Qt::Vertical).toString()=="*");
    const auto count=[&]{assert(query.exec("SELECT count(*) FROM AddRows")&&query.next());const auto value=query.value(0).toInt();query.finish();return value;};
    assert(root->member("CurrentRecord",{}).asNumber()==1&&!root->member("NewRecord",{}).truthy()&&count()==1&&note->text()=="one");
    root->assign("AllowAdditions",VbaValue::logical(false));QApplication::processEvents();
    assert(list->isVisible()&&list->model()->rowCount()==1&&root->member("CurrentRecord",{}).asNumber()==1&&!note->isReadOnly());
    root->assign("AllowAdditions",VbaValue::logical(true));QApplication::processEvents();
    assert(list->model()->rowCount()==2&&list->model()->headerData(1,Qt::Vertical).toString()=="*");
    const auto clickRow=[&](int row){
        const auto current=list->visualRect(list->currentIndex()),target=list->visualRect(list->model()->index(row,0));
        const auto point=note->geometry().center()+target.topLeft()-current.topLeft();
        assert(target.isValid()&&list->viewport()->rect().contains(point));
        QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,point);QApplication::processEvents();
    };
    clickRow(1);
    assert(root->member("CurrentRecord",{}).asNumber()==2&&root->member("NewRecord",{}).truthy()&&!preview->hasUnsavedChanges()&&count()==1);
    assert(note->text()=="default note"&&root->item("Qty").asNumber()==5&&root->item("ID").kind==VbaValue::Kind::Null&&id->isReadOnly()&&note->parentWidget()==list->viewport());
    clickRow(0);assert(root->member("CurrentRecord",{}).asNumber()==1&&!root->member("NewRecord",{}).truthy()&&count()==1&&note->text()=="one");
    clickRow(1);assert(root->member("NewRecord",{}).truthy()&&QApplication::focusWidget()==note);
    note->selectAll();QTest::keyClicks(note,"new record");QApplication::processEvents();
    assert(preview->hasUnsavedChanges()&&count()==1&&root->member("NewRecord",{}).truthy());
    QTest::keyClick(note,Qt::Key_Tab);QApplication::processEvents();assert(QApplication::focusWidget()==qty);
    qty->selectAll();QTest::keyClicks(qty,"42");QApplication::processEvents();
    QTest::keyClick(qty,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
    assert(!preview->hasUnsavedChanges()&&!root->member("NewRecord",{}).truthy()&&root->member("CurrentRecord",{}).asNumber()==2&&root->item("ID").asNumber()==2&&count()==2&&list->model()->rowCount()==3&&list->model()->headerData(2,Qt::Vertical).toString()=="*");
    assert(query.exec("SELECT ID,Note,Qty,HiddenNote FROM AddRows ORDER BY ID")&&query.next()&&query.value(0).toInt()==1&&query.value(1).toString()=="one"&&query.value(2).toInt()==2&&query.value(3).toString()=="original"&&query.next()&&query.value(0).toInt()==2&&query.value(1).toString()=="new record"&&query.value(2).toInt()==42&&query.value(3).toString()=="hidden"&&!query.next());query.finish();
    // A second new-row draft can be undone without manufacturing a row.
    clickRow(2);
    assert(root->member("NewRecord",{}).truthy()&&note->text()=="default note"&&root->item("Qty").asNumber()==5&&count()==2);
    note->selectAll();QTest::keyClicks(note,"abandon");QApplication::processEvents();
    assert(preview->hasUnsavedChanges()&&count()==2);
    root->member("Undo",{});QApplication::processEvents();
    assert(!preview->hasUnsavedChanges()&&root->member("NewRecord",{}).truthy()&&note->text()=="default note"&&root->item("Qty").asNumber()==5&&count()==2&&list->model()->rowCount()==3);
    assert(preview->close()&&count()==2);
    // AllowEdits and AllowAdditions are independent. In an add-only
    // continuous form the existing row widgets are truly read-only.
    auto addOnly=options;addOnly.edits=false;
    const QString addOnlyName="Add-only continuous";
    auto addOnlyDefinition=definition;addOnlyDefinition.insert("form_options",addOnly.definition());
    (void)nativeStoredForm(addOnlyName,addOnlyDefinition,db);(void)storeNativeDesign(db,"form",addOnlyName,addOnlyDefinition,std::nullopt);
    const auto addOnlyStored=loadNativeStoredForm(db,addOnlyName);assert(addOnlyStored);
    auto addOnlyPreview=AccessFormPreview::showDocument(AccessDocumentKind::Form,addOnlyStored->name,addOnlyStored->layout,addOnlyStored->code,db,&parent);
    assert(addOnlyPreview);addOnlyPreview->resize(900,690);QApplication::setActiveWindow(addOnlyPreview);QApplication::processEvents();
    auto addOnlyRoot=makePreviewFormObject(*addOnlyPreview);
    auto* addOnlyList=addOnlyPreview->findChild<QListView*>("access-form-continuous");
    auto* addOnlyNote=addOnlyPreview->findChild<QLineEdit*>("access-control-Note");
    assert(addOnlyList&&addOnlyNote&&addOnlyList->isVisible()&&addOnlyList->model()->rowCount()==3&&addOnlyNote->isReadOnly()&&addOnlyNote->text()=="one");
    QTest::mouseClick(addOnlyNote,Qt::LeftButton);addOnlyNote->selectAll();QTest::keyClicks(addOnlyNote,"blocked");QApplication::processEvents();
    assert(!addOnlyPreview->hasUnsavedChanges()&&addOnlyNote->text()=="one"&&count()==2);
    const auto existing=addOnlyList->visualRect(addOnlyList->currentIndex()),fresh=addOnlyList->visualRect(addOnlyList->model()->index(2,0));
    const auto point=addOnlyNote->geometry().center()+fresh.topLeft()-existing.topLeft();assert(addOnlyList->viewport()->rect().contains(point));
    QTest::mouseClick(addOnlyList->viewport(),Qt::LeftButton,Qt::NoModifier,point);QApplication::processEvents();
    assert(addOnlyRoot->member("NewRecord",{}).truthy()&&!addOnlyNote->isReadOnly()&&addOnlyNote->text()=="default note"&&count()==2);
    addOnlyNote->selectAll();QTest::keyClicks(addOnlyNote,"add only");QApplication::processEvents();
    QTest::keyClick(addOnlyNote,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
    assert(count()==3&&!addOnlyPreview->hasUnsavedChanges()&&!addOnlyRoot->member("NewRecord",{}).truthy()&&addOnlyNote->isReadOnly()&&addOnlyNote->text()=="add only");
    assert(query.exec("SELECT Note,Qty,HiddenNote FROM AddRows WHERE ID=3")&&query.next()&&query.value(0).toString()=="add only"&&query.value(1).toInt()==5&&query.value(2).toString()=="hidden"&&!query.next());query.finish();
    assert(addOnlyPreview->close());
    assert(query.exec("CREATE TABLE EmptyAddRows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT NOT NULL DEFAULT 'empty default', Qty INTEGER4 DEFAULT 8, HiddenNote TEXT DEFAULT 'empty hidden')"));query.finish();
    const QString emptyName="Empty add-only continuous";
    auto emptyDefinition=addOnlyDefinition;emptyDefinition.insert("table","EmptyAddRows");
    (void)nativeStoredForm(emptyName,emptyDefinition,db);(void)storeNativeDesign(db,"form",emptyName,emptyDefinition,std::nullopt);
    const auto emptyStored=loadNativeStoredForm(db,emptyName);assert(emptyStored);
    auto emptyPreview=AccessFormPreview::showDocument(AccessDocumentKind::Form,emptyStored->name,emptyStored->layout,emptyStored->code,db,&parent);
    assert(emptyPreview);emptyPreview->show();QApplication::setActiveWindow(emptyPreview);QApplication::processEvents();
    auto emptyRoot=makePreviewFormObject(*emptyPreview);
    auto* emptyList=emptyPreview->findChild<QListView*>("access-form-continuous");
    auto* emptyNote=emptyPreview->findChild<QLineEdit*>("access-control-Note");
    assert(emptyList&&emptyNote&&emptyList->isVisible()&&emptyList->model()->rowCount()==1&&emptyRoot->member("CurrentRecord",{}).asNumber()==1&&emptyRoot->member("NewRecord",{}).truthy()&&!emptyPreview->hasUnsavedChanges()&&!emptyNote->isReadOnly()&&emptyNote->text()=="empty default"&&emptyRoot->item("Qty").asNumber()==8);
    assert(query.exec("SELECT count(*) FROM EmptyAddRows")&&query.next()&&query.value(0).toInt()==0);query.finish();
    QTest::mouseClick(emptyNote,Qt::LeftButton);emptyNote->selectAll();QTest::keyClicks(emptyNote,"first actual row");QApplication::processEvents();
    assert(emptyPreview->hasUnsavedChanges());QTest::keyClick(emptyNote,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
    assert(!emptyPreview->hasUnsavedChanges()&&!emptyRoot->member("NewRecord",{}).truthy()&&emptyList->model()->rowCount()==2&&emptyNote->isReadOnly());
    assert(query.exec("SELECT ID,Note,Qty,HiddenNote FROM EmptyAddRows")&&query.next()&&query.value(0).toInt()==1&&query.value(1).toString()=="first actual row"&&query.value(2).toInt()==8&&query.value(3).toString()=="empty hidden"&&!query.next());query.finish();
    assert(emptyPreview->close());
}

void testNativeContinuousDataEntry() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-continuous-entry");
    db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE EntryRows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT NOT NULL DEFAULT 'fresh default', Qty INTEGER4 DEFAULT 5, HiddenNote TEXT DEFAULT 'hidden')"));
    assert(query.exec("INSERT INTO EntryRows(Note,Qty,HiddenNote) VALUES('historical A',2,'original A'),('historical B',3,'original B')"));
    assert(query.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY AUTOINCREMENT, source_sha256 TEXT NOT NULL, source_filename TEXT NOT NULL, kind TEXT NOT NULL, name TEXT NOT NULL, status TEXT NOT NULL, format TEXT NOT NULL, detail TEXT NOT NULL, source_bytes BLOB, UNIQUE(source_sha256,kind,name,format))"));
    query.finish();
    NativeFormOptions options{true,true,false,true};options.defaultView=1;
    const QString name="Entry continuous";
    const QJsonObject definition{{"table","EntryRows"},{"fields",QJsonArray{"ID","Note","Qty"}},{"caption","Enter data"},{"form_options",options.definition()}};
    (void)nativeStoredForm(name,definition,db);
    (void)storeNativeDesign(db,"form",name,definition,std::nullopt);
    QMainWindow parent;parent.show();
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    auto preview=AccessFormPreview::showDocument(AccessDocumentKind::Form,stored->name,stored->layout,stored->code,db,&parent);
    assert(preview);preview->resize(900,650);QApplication::setActiveWindow(preview);QApplication::processEvents();
    auto root=makePreviewFormObject(*preview);
    auto* list=preview->findChild<QListView*>("access-form-continuous");
    auto* note=preview->findChild<QLineEdit*>("access-control-Note");
    auto* qty=preview->findChild<QLineEdit*>("access-control-Qty");
    auto* id=preview->findChild<QLineEdit*>("access-control-ID");
    assert(list&&note&&qty&&id&&list->isVisible());
    const auto count=[&]{assert(query.exec("SELECT count(*) FROM EntryRows")&&query.next());const auto value=query.value(0).toInt();query.finish();return value;};
    const auto physical=[&]{
        assert(query.exec("SELECT ID,Note,Qty,HiddenNote FROM EntryRows ORDER BY ID")&&query.next()&&query.value(0).toInt()==1&&query.value(1).toString()=="historical A"&&query.value(2).toInt()==2&&query.value(3).toString()=="original A"&&query.next()&&query.value(0).toInt()==2&&query.value(1).toString()=="historical B"&&query.value(2).toInt()==3&&query.value(3).toString()=="original B"&&query.next()&&query.value(0).toInt()==3&&query.value(1).toString()=="session row"&&query.value(2).toInt()==42&&query.value(3).toString()=="hidden"&&!query.next());query.finish();
    };
    assert(root->member("DataEntry",{}).truthy()&&root->member("CurrentView",{}).asNumber()==1&&root->member("NewRecord",{}).truthy()&&root->member("CurrentRecord",{}).asNumber()==1&&list->model()->rowCount()==1&&list->model()->headerData(0,Qt::Vertical).toString()=="*"&&note->parentWidget()==list->viewport()&&note->text()=="fresh default"&&root->item("Qty").asNumber()==5&&root->item("ID").kind==VbaValue::Kind::Null&&count()==2&&!preview->hasUnsavedChanges());
    QTest::mouseClick(note,Qt::LeftButton);note->selectAll();QTest::keyClicks(note,"session row");QApplication::processEvents();
    assert(preview->hasUnsavedChanges()&&count()==2);
    QTest::keyClick(note,Qt::Key_Tab);QApplication::processEvents();assert(QApplication::focusWidget()==qty);
    qty->selectAll();QTest::keyClicks(qty,"42");QApplication::processEvents();
    QTest::keyClick(qty,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
    assert(!preview->hasUnsavedChanges()&&!root->member("NewRecord",{}).truthy()&&root->member("CurrentRecord",{}).asNumber()==1&&root->item("ID").asNumber()==3&&list->isVisible()&&list->model()->rowCount()==2&&list->model()->headerData(1,Qt::Vertical).toString()=="*"&&note->text()=="session row");
    physical();
    const auto first=list->visualRect(list->currentIndex()),second=list->visualRect(list->model()->index(1,0));
    const auto point=note->geometry().center()+second.topLeft()-first.topLeft();assert(list->viewport()->rect().contains(point));
    QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,point);QApplication::processEvents();
    assert(root->member("NewRecord",{}).truthy()&&note->text()=="fresh default"&&root->item("Qty").asNumber()==5&&count()==3);
    note->selectAll();QTest::keyClicks(note,"discard this");QApplication::processEvents();assert(preview->hasUnsavedChanges());
    root->member("Undo",{});QApplication::processEvents();assert(!preview->hasUnsavedChanges()&&root->member("NewRecord",{}).truthy()&&note->text()=="fresh default"&&count()==3);
    root->assign("DataEntry",VbaValue::logical(false));QApplication::processEvents();
    assert(!root->member("DataEntry",{}).truthy()&&list->isVisible()&&list->model()->rowCount()==4&&list->model()->data(list->model()->index(0,1)).toString()=="historical A"&&list->model()->data(list->model()->index(1,1)).toString()=="historical B"&&list->model()->data(list->model()->index(2,1)).toString()=="session row");
    physical();
    root->assign("DataEntry",VbaValue::logical(true));QApplication::processEvents();
    assert(root->member("DataEntry",{}).truthy()&&list->isVisible()&&list->model()->rowCount()==1&&root->member("NewRecord",{}).truthy()&&note->text()=="fresh default");
    root->assign("AllowAdditions",VbaValue::logical(false));QApplication::processEvents();
    assert(root->member("DataEntry",{}).truthy()&&!root->member("AllowAdditions",{}).truthy()&&list->isVisible()&&list->model()->rowCount()==3&&!root->member("NewRecord",{}).truthy()&&list->model()->data(list->model()->index(0,1)).toString()=="historical A"&&list->model()->data(list->model()->index(2,1)).toString()=="session row");
    physical();
    assert(preview->close()&&count()==3);
}

void testNativeContinuousRecordSelectorDelete() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-continuous-delete");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE DeleteRows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT NOT NULL CHECK(length(Note)>0), HiddenNote TEXT)"));
    assert(query.exec("INSERT INTO DeleteRows(Note,HiddenNote) VALUES('one','hidden1'),('two','hidden2'),('three','hidden3')"));
    assert(query.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY AUTOINCREMENT, source_sha256 TEXT NOT NULL, source_filename TEXT NOT NULL, kind TEXT NOT NULL, name TEXT NOT NULL, status TEXT NOT NULL, format TEXT NOT NULL, detail TEXT NOT NULL, source_bytes BLOB, UNIQUE(source_sha256,kind,name,format))"));
    query.finish();
    const QString name="Selectable continuous records";
    NativeFormOptions options{true,true,true,false};options.defaultView=1;
    const QJsonObject definition{{"table","DeleteRows"},{"fields",QJsonArray{"ID","Note"}},{"caption","Delete records"},{"form_options",options.definition()}};
    (void)nativeStoredForm(name,definition,db);(void)storeNativeDesign(db,"form",name,definition,std::nullopt);
    QMainWindow parent;parent.show();
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    auto preview=AccessFormPreview::showDocument(AccessDocumentKind::Form,stored->name,stored->layout,stored->code,db,&parent);
    assert(preview);preview->resize(900,650);QApplication::setActiveWindow(preview);QApplication::processEvents();
    auto root=makePreviewFormObject(*preview);
    auto* list=preview->findChild<QListView*>("access-form-continuous");
    auto* note=preview->findChild<QLineEdit*>("access-control-Note");
    assert(list&&note&&list->isVisible()&&list->model()->rowCount()==4);
    const auto rows=[&]{QStringList result;assert(query.exec("SELECT ID,Note,HiddenNote FROM DeleteRows ORDER BY ID"));while(query.next())result.append(query.value(0).toString()+":"+query.value(1).toString()+":"+query.value(2).toString());query.finish();return result;};
    const auto initial=rows();assert(initial==QStringList({"1:one:hidden1","2:two:hidden2","3:three:hidden3"}));
    const auto selectMarker=[&](int row){
        auto index=list->model()->index(row,0);list->scrollTo(index);QApplication::processEvents();
        const auto rect=list->visualRect(index);const QPoint mark(rect.left()+10,rect.center().y());assert(rect.isValid()&&list->viewport()->rect().contains(mark));
        QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,mark);QApplication::processEvents();
    };
    QTest::mouseClick(note,Qt::LeftButton);note->selectAll();QTest::keyClick(note,Qt::Key_Backspace);QApplication::processEvents();
    assert(preview->hasUnsavedChanges()&&rows()==initial);
    selectMarker(1);
    assert(root->member("CurrentRecord",{}).asNumber()==1&&root->member("SelHeight",{}).asNumber()==0&&list->currentIndex().row()==0&&preview->hasUnsavedChanges()&&rows()==initial);
    root->member("Undo",{});QApplication::processEvents();
    assert(!preview->hasUnsavedChanges()&&root->item("ID").asNumber()==1&&rows()==initial);
    selectMarker(1);
    assert(root->member("SelHeight",{}).asNumber()==1&&root->member("CurrentRecord",{}).asNumber()==2&&root->item("ID").asNumber()==2&&QApplication::focusWidget()==list&&rows()==initial);
    QApplication::clipboard()->clear();QTest::keyClick(list,Qt::Key_C,Qt::ControlModifier);QApplication::processEvents();
    assert(QApplication::clipboard()->mimeData()->hasFormat("application/x-linaccess-record-v1")&&QApplication::clipboard()->text().split('\n').value(1)=="2\ttwo\thidden2"&&rows()==initial);
    QTest::keyClick(list,Qt::Key_Escape);QApplication::processEvents();assert(root->member("SelHeight",{}).asNumber()==0&&rows()==initial);
    selectMarker(1);assert(root->member("SelHeight",{}).asNumber()==1);
    const auto deleteKey=[&](QMessageBox::StandardButton choice,bool expectedDialog) {
        int seen=0;QTimer timer;timer.setInterval(5);
        QObject::connect(&timer,&QTimer::timeout,[&]{
            if(auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget())) {
                if(box->objectName()=="access-delete-confirm"){++seen;timer.stop();box->button(choice)->click();}
                else {seen+=100;timer.stop();box->reject();}
            }
        });
        timer.start();QTest::keyClick(list,Qt::Key_Delete);timer.stop();QApplication::processEvents();
        assert(seen==(expectedDialog?1:0));
    };
    const bool oldWarnings=nativeWarningsEnabled();setNativeWarningsEnabled(true);
    deleteKey(QMessageBox::No,true);assert(rows()==initial&&root->item("ID").asNumber()==2&&list->model()->rowCount()==4);
    selectMarker(1);deleteKey(QMessageBox::Yes,true);
    const auto remaining=QStringList({"1:one:hidden1","3:three:hidden3"});
    assert(rows()==remaining&&root->item("ID").asNumber()==3&&root->member("CurrentRecord",{}).asNumber()==2&&list->model()->rowCount()==3&&!preview->hasUnsavedChanges());
    // The marker on the blank row does not select a physical row.
    selectMarker(2);assert(root->member("NewRecord",{}).truthy()&&root->member("SelHeight",{}).asNumber()==0);
    deleteKey(QMessageBox::No,false);assert(rows()==remaining);
    // A selected existing record still obeys the actual AllowDeletions and
    // AllowEdits policies; neither disabled route gets a confirmation.
    root->assign("AllowDeletions",VbaValue::logical(false));selectMarker(0);assert(root->item("ID").asNumber()==1);
    deleteKey(QMessageBox::No,false);assert(rows()==remaining);
    root->assign("AllowDeletions",VbaValue::logical(true));root->assign("AllowEdits",VbaValue::logical(false));QApplication::processEvents();
    assert(note->isReadOnly()&&list->isVisible());
    selectMarker(0);deleteKey(QMessageBox::No,false);assert(rows()==remaining&&root->item("ID").asNumber()==1);
    setNativeWarningsEnabled(oldWarnings);
    assert(preview->close());
}

void testNativeReadOnlyFormDatasheet() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-readonly-form-datasheet");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE SheetRows(ID INTEGER4 PRIMARY KEY,Note TEXT,Amount CURRENCY_TICKS,Secret TEXT)"));
    assert(sql.exec("INSERT INTO SheetRows VALUES(1,'first',12500,'hidden one'),(2,'second',-25000,'hidden two')"));sql.finish();
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
RecordSource ="SheetRows"
AllowEdits =NotDefault
AllowAdditions =NotDefault
AllowDeletions =NotDefault
DatasheetFontHeight =10
RowHeight =450
DatasheetGridlinesBehavior =3
DatasheetGridlinesColor =12632256
Begin Section
Begin TextBox
Name ="ID"
ControlSource ="ID"
ColumnOrder =1
ColumnHidden =NotDefault
ColumnWidth =0
End
Begin TextBox
Name ="Note"
ControlSource ="Note"
Visible =NotDefault
ColumnOrder =2
ColumnWidth =1800
Begin Label
Caption ="Description"
Name ="NoteLabel"
End
End
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
ColumnOrder =3
ColumnWidth =1050
Format ="0.00"
End
Begin TextBox
Name ="Secret"
ControlSource ="Secret"
ColumnWidth =0
End
End
End
)FORM";
    AccessFormPreview preview("Native readonly datasheet",source,{},db);
    preview.show();QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto* grid=preview.findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    auto* canvas=preview.findChild<QScrollArea*>("access-form-scroll-area",Qt::FindDirectChildrenOnly);
    assert(grid&&canvas&&grid->isVisible()&&canvas->isHidden()&&root->member("CurrentView",{}).asNumber()==2);
    auto* model=grid->model();assert(model->rowCount()==2&&model->columnCount()==2);
    assert(model->headerData(0,Qt::Horizontal).toString()=="Description"&&model->headerData(1,Qt::Horizontal).toString()=="Amount");
    assert(grid->columnWidth(0)==120&&grid->columnWidth(1)==70&&grid->font().pointSize()==10&&grid->verticalHeader()->defaultSectionSize()==30&&grid->showGrid());
    const auto amountText=[](qlonglong ticks){return QString::fromStdString(formatAccessTableNumber(VbaValue::currency(ticks),"0.00",255).asText());};
    assert(model->data(model->index(0,0)).toString()=="first"&&model->data(model->index(1,0)).toString()=="second");
    assert(model->data(model->index(0,1)).toString()==amountText(12500)&&model->data(model->index(1,1)).toString()==amountText(-25000));
    assert(!(model->flags(model->index(0,0))&Qt::ItemIsEditable));
    grid->setCurrentIndex(model->index(1,1));QApplication::processEvents();
    assert(root->member("CurrentRecord",{}).asNumber()==2&&root->item("ID").asNumber()==2&&root->item("Secret").asText()=="hidden two");
    assert(root->item("Amount").currencyUnits==-25000&&!preview.hasUnsavedChanges());
    const auto amount=root->objectMember("Amount",{}).object;amount->assign("Format",VbaValue::string("0.000"));
    assert(model->data(model->index(1,1)).toString()==QString::fromStdString(formatAccessTableNumber(VbaValue::currency(-25000),"0.000",255).asText()));
    amount->assign("Format",VbaValue::string("0.00"));
    assert(sql.exec("UPDATE SheetRows SET Note='updated' WHERE ID=2"));sql.finish();
    root->member("Requery",{});assert(model->data(model->index(1,0)).toString()=="updated");
    root->assign("Filter",VbaValue::string("[ID] = 2"));root->assign("FilterOn",VbaValue::logical(true));
    assert(model->rowCount()==1&&model->data(model->index(0,0)).toString()=="updated"&&root->item("ID").asNumber()==2);
    root->assign("Filter",VbaValue::string("[ID] = 999"));
    assert(model->rowCount()==0&&model->columnCount()==2&&!grid->currentIndex().isValid()&&root->member("CurrentView",{}).asNumber()==2);
    root->assign("FilterOn",VbaValue::logical(false));assert(model->rowCount()==2);
    // Access exposes mutable edit policies even on a saved read-only
    // datasheet. The unsupported writable-grid lane must not prohibit the
    // existing native property transition or conceal an editable form.
    for(const auto* property:{"AllowEdits","AllowAdditions","AllowDeletions"}) {
        root->assign(property,VbaValue::logical(true));assert(root->member(property,{}).truthy());
        if(QString::fromLatin1(property)=="AllowDeletions") {
            // No cell editor is required when AllowEdits stays false;
            // Access 2003 also disables Delete Record in this policy.
            assert(root->member("CurrentView",{}).asNumber()==2&&grid->isVisible()&&canvas->isHidden());
            assert(!(model->flags(model->index(0,0))&Qt::ItemIsEditable));
        }else assert(root->member("CurrentView",{}).asNumber()==1&&grid->isHidden()&&canvas->isVisible());
        root->assign(property,VbaValue::logical(false));
        assert(!root->member(property,{}).truthy()&&root->member("CurrentView",{}).asNumber()==2&&grid->isVisible()&&canvas->isHidden());
    }
    root->assign("AllowEdits",VbaValue::logical(true));
    root->assignItem("Amount",VbaValue::currency(99999));
    assert(preview.hasUnsavedChanges()&&root->item("Amount").currencyUnits==99999);
    root->assign("AllowEdits",VbaValue::logical(false));
    assert(preview.hasUnsavedChanges()&&root->member("CurrentView",{}).asNumber()==1&&grid->isHidden()&&canvas->isVisible());
    root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&root->member("CurrentView",{}).asNumber()==2&&grid->isVisible());
    assert(!preview.hasUnsavedChanges()&&preview.close());
    auto editable=source;editable.replace("AllowEdits =NotDefault\n","");AccessFormPreview fallback("Unsupported editable datasheet",editable,{},db);
    fallback.show();QApplication::processEvents();
    assert(makePreviewFormObject(fallback)->member("CurrentView",{}).asNumber()==1);
    assert(fallback.findChild<QTableView*>("access-form-datasheet")->isHidden()&&fallback.close());
    // Query-result forms already materialize the complete bounded query.
    // The proven readonly datasheet retains it; unsupported views retain
    // the existing 10,000-row cap instead of broadening every form.
    assert(sql.exec("CREATE TABLE LongRows(ID INTEGER4 PRIMARY KEY,Note TEXT,Amount CURRENCY_TICKS,Secret TEXT)"));
    assert(sql.exec("WITH RECURSIVE seq(n) AS (SELECT 1 UNION ALL SELECT n+1 FROM seq WHERE n<10017) INSERT INTO LongRows SELECT n,'row '||n,n*100,'hidden' FROM seq"));sql.finish();
    auto longSource=source;longSource.replace("SheetRows","SELECT ID,Note,Amount,Secret FROM LongRows ORDER BY ID");
    AccessFormPreview complete("Complete bounded query datasheet",longSource,{},db);
    complete.show();QApplication::processEvents();auto completeRoot=makePreviewFormObject(complete);
    auto* whole=complete.findChild<QTableView*>("access-form-datasheet");auto* navigation=complete.findChild<QComboBox*>("access-record-selector");
    assert(whole&&whole->isVisible()&&whole->model()->rowCount()==10017&&navigation&&navigation->count()==10018);
    auto completeCursor=completeRoot->member("RecordsetClone",{}).object;assert(completeCursor->member("RecordCount",{}).asNumber()==10017);
    whole->setCurrentIndex(whole->model()->index(10016,1));QApplication::processEvents();
    assert(completeRoot->member("CurrentRecord",{}).asNumber()==10017&&completeRoot->item("ID").asNumber()==10017);
    assert(whole->model()->data(whole->model()->index(10016,0)).toString()=="row 10017");
    assert(!complete.hasUnsavedChanges()&&complete.close());

    // A read-only simple query can keep an independently proved projected
    // physical primary key even when its output name differs from the
    // hidden bound control name. Do not invent identity for keyless SQL.
    assert(sql.exec("CREATE TABLE SortRows(ID INTEGER4 NOT NULL PRIMARY KEY,Note TEXT,Amount CURRENCY_TICKS,Secret TEXT)"));
    assert(sql.exec("INSERT INTO SortRows SELECT ID,Note,Amount,Secret FROM SheetRows"));sql.finish();
    auto aliased=source;aliased.replace("SheetRows","SELECT ID AS SourceKey,Note,Amount,Secret FROM SortRows ORDER BY ID");
    aliased.replace("ControlSource =\"ID\"","ControlSource =\"SourceKey\"");
    AccessFormPreview aliasSort("Read-only keyed alias sort",aliased,{},db);
    aliasSort.show();QApplication::setActiveWindow(&aliasSort);QApplication::processEvents();
    auto aliasRoot=makePreviewFormObject(aliasSort);auto* aliasGrid=aliasSort.findChild<QTableView*>("access-form-datasheet");
    assert(aliasGrid&&aliasGrid->isVisible()&&aliasGrid->model()->rowCount()==2);
    aliasGrid->setCurrentIndex(aliasGrid->model()->index(1,0));aliasGrid->setFocus();QApplication::processEvents();
    assert(aliasRoot->item("ID").asNumber()==2);
    makePreviewApplicationObject(aliasSort)->member("DoCmd",{}).object->member("RunCommand",{VbaValue::integer(164)});
    assert(aliasRoot->item("ID").asNumber()==2&&aliasRoot->member("CurrentRecord",{}).asNumber()==1&&aliasGrid->currentIndex().column()==0&&
           aliasGrid->model()->data(aliasGrid->model()->index(0,0)).toString()=="updated"&&!aliasSort.hasUnsavedChanges());
    assert(aliasSort.close());
    auto keyless=source;keyless.replace("SheetRows","SELECT Note,Amount,Secret FROM SortRows ORDER BY Note");
    const QByteArray hiddenId="Begin TextBox\nName =\"ID\"\nControlSource =\"ID\"\nColumnOrder =1\nColumnHidden =NotDefault\nColumnWidth =0\nEnd\n";
    assert(keyless.count(hiddenId)==1);keyless.replace(hiddenId,"");
    keyless.replace("ColumnOrder =2","ColumnOrder =1");keyless.replace("ColumnOrder =3","ColumnOrder =2");
    AccessFormPreview noKey("Read-only keyless sort refusal",keyless,{},db);
    noKey.show();QApplication::setActiveWindow(&noKey);QApplication::processEvents();
    auto noKeyRoot=makePreviewFormObject(noKey);auto* noKeyGrid=noKey.findChild<QTableView*>("access-form-datasheet");
    assert(noKeyGrid&&noKeyGrid->isVisible()&&noKeyGrid->model()->rowCount()==2);
    noKeyGrid->setCurrentIndex(noKeyGrid->model()->index(0,0));noKeyGrid->setFocus();QApplication::processEvents();
    int sortError=0;try{makePreviewApplicationObject(noKey)->member("DoCmd",{}).object->member("RunCommand",{VbaValue::integer(164)});}
    catch(const VbaRuntimeError& error){sortError=error.number;}
    assert(sortError==2046&&!noKeyRoot->member("OrderByOn",{}).truthy()&&noKeyRoot->item("Note").asText()=="first"&&!noKey.hasUnsavedChanges());
    assert(noKey.close());
    auto unsupported=longSource;unsupported.replace("AllowEdits =NotDefault\n","");
    AccessFormPreview limited("Unsupported query preview",unsupported,{},db);
    auto* boundedSelector=limited.findChild<QComboBox*>("access-record-selector");
    assert(boundedSelector&&boundedSelector->count()==10001&&makePreviewFormObject(limited)->member("CurrentView",{}).asNumber()==1);
    assert(limited.close());
    // RecordsetType Snapshot is read-only regardless of the three saved
    // Allow* values. Changing the actual recordset type is independent of
    // its opening view, and unsupported editable datasheets fall back.
    auto snapshot=source;for(const QByteArray flag:{"AllowEdits =NotDefault\n","AllowAdditions =NotDefault\n","AllowDeletions =NotDefault\n"})
        snapshot.replace(flag,"");
    snapshot.replace("DefaultView =2\n","DefaultView =2\nRecordsetType =2\n");
    AccessFormPreview frozen("Snapshot datasheet",snapshot,{},db);
    frozen.show();QApplication::processEvents();auto frozenRoot=makePreviewFormObject(frozen);
    auto* frozenGrid=frozen.findChild<QTableView*>("access-form-datasheet");
    assert(frozenGrid&&frozenGrid->isVisible()&&frozenGrid->model()->rowCount()==2&&frozenRoot->member("CurrentView",{}).asNumber()==2);
    assert(frozenRoot->member("RecordsetType",{}).asNumber()==2&&frozenRoot->member("AllowEdits",{}).truthy()&&
           frozenRoot->member("AllowAdditions",{}).truthy()&&frozenRoot->member("AllowDeletions",{}).truthy());
    assert(!(frozenGrid->model()->flags(frozenGrid->model()->index(0,0))&Qt::ItemIsEditable));
    frozenRoot->assign("AllowEdits",VbaValue::logical(false));frozenRoot->assign("AllowEdits",VbaValue::logical(true));
    assert(frozenGrid->isVisible()&&frozenRoot->member("CurrentView",{}).asNumber()==2);
    frozenRoot->assign("RecordsetType",VbaValue::integer(0));
    assert(frozenGrid->isHidden()&&frozenRoot->member("CurrentView",{}).asNumber()==1&&frozenRoot->member("RecordsetType",{}).asNumber()==0);
    frozenRoot->assign("RecordsetType",VbaValue::integer(2));
    assert(frozenGrid->isVisible()&&frozenRoot->member("CurrentView",{}).asNumber()==2&&frozenGrid->model()->rowCount()==2&&!frozen.hasUnsavedChanges());
    assert(frozen.close());


}

void testNativeEditableFormDatasheet() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-editable-form-datasheet");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE EditRows(ID INTEGER PRIMARY KEY AUTOINCREMENT,Note TEXT CHECK(length(Note)<=8),LockedText TEXT,Secret TEXT)"));
    assert(q.exec("INSERT INTO EditRows VALUES(1,'first','locked1','hidden1'),(2,'second','locked2','hidden2'),(3,NULL,'locked3','hidden3')"));q.finish();
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
RecordSource ="EditRows"
AllowAdditions =NotDefault
AllowDeletions =NotDefault
Begin Section
Begin TextBox
Name ="ID"
ControlSource ="ID"
ColumnOrder =1
ColumnWidth =900
End
Begin TextBox
Name ="Note"
ControlSource ="Note"
ColumnOrder =2
ColumnWidth =1800
End
Begin TextBox
Name ="LockedText"
ControlSource ="LockedText"
Locked =NotDefault
ColumnOrder =3
ColumnWidth =1500
End
Begin TextBox
Name ="Secret"
ControlSource ="Secret"
ColumnOrder =4
ColumnHidden =NotDefault
ColumnWidth =0
End
End
End
)FORM";
    AccessFormPreview preview("Native existing record datasheet",source,{},db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    const auto root=makePreviewFormObject(preview);auto* grid=preview.findChild<QTableView*>("access-form-datasheet");auto* canvas=preview.findChild<QScrollArea*>("access-form-scroll-area");
    assert(grid&&grid->isVisible()&&canvas&&canvas->isHidden()&&root->member("CurrentView",{}).asNumber()==2);
    auto* model=grid->model();assert(model->rowCount()==3&&model->columnCount()==3);
    assert(!(model->flags(model->index(0,0))&Qt::ItemIsEditable)&&(model->flags(model->index(0,1))&Qt::ItemIsEditable)&&!(model->flags(model->index(0,2))&Qt::ItemIsEditable));
    assert(!model->setData(model->index(0,0),"999",Qt::EditRole));
    assert(!model->setData(model->index(1,1),"wrong row",Qt::EditRole));
    const auto physical=[&](int id){q.prepare("SELECT Note FROM EditRows WHERE ID=?");q.addBindValue(id);assert(q.exec()&&q.next());const auto value=q.value(0);q.finish();return value;};
    const auto edit=[&](int row,const QString& text) {
        grid->setCurrentIndex(model->index(row,1));grid->setFocus();QApplication::processEvents();
        QTest::keyClick(grid,Qt::Key_F2);QApplication::processEvents();
        auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor));
        editor->selectAll();QTest::keyClicks(editor,text);QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();
    };

    grid->setCurrentIndex(model->index(0,1));grid->setFocus();QApplication::processEvents();
    QApplication::clipboard()->setText("pasted");
    QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();
    assert(preview.hasUnsavedChanges()&&physical(1).toString()=="first"&&model->data(model->index(0,1)).toString()=="pasted");
    QTest::keyClick(grid,Qt::Key_Escape);QApplication::processEvents();
    assert(!preview.hasUnsavedChanges()&&physical(1).toString()=="first"&&model->data(model->index(0,1)).toString()=="first");
    grid->setCurrentIndex(model->index(0,2));grid->setFocus();QApplication::processEvents();
    QApplication::clipboard()->setText("blocked");QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();
    assert(!preview.hasUnsavedChanges()&&root->item("LockedText").asText()=="locked1"&&physical(1).toString()=="first");
    grid->setCurrentIndex(model->index(0,1));QApplication::processEvents();grid->setFocus();
    QApplication::clipboard()->setText("one\ttwo");QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);
    assert(!preview.hasUnsavedChanges()&&physical(1).toString()=="first");
    auto* block=new QMimeData;block->setText("unrelated");block->setData(nativeGridMime,"{}");QApplication::clipboard()->setMimeData(block);
    QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);
    assert(!preview.hasUnsavedChanges()&&physical(1).toString()=="first");
    QApplication::clipboard()->setText("saved");QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);
    assert(preview.hasUnsavedChanges()&&physical(1).toString()=="first");
    grid->setCurrentIndex(model->index(1,1));QApplication::processEvents();
    assert(!preview.hasUnsavedChanges()&&physical(1).toString()=="saved"&&root->member("CurrentRecord",{}).asNumber()==2);
    edit(0,"first");grid->setCurrentIndex(model->index(1,1));QApplication::processEvents();
    assert(!preview.hasUnsavedChanges()&&physical(1).toString()=="first");
    grid->setCurrentIndex(model->index(0,1));grid->setFocus();QTest::keyClick(grid,Qt::Key_F2);QApplication::processEvents();
    auto* pasteEditor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(pasteEditor&&grid->isAncestorOf(pasteEditor));
    pasteEditor->selectAll();QApplication::clipboard()->setText("editor");QTest::keyClick(pasteEditor,Qt::Key_V,Qt::ControlModifier);
    QTest::keyClick(pasteEditor,Qt::Key_Return);QApplication::processEvents();
    assert(preview.hasUnsavedChanges()&&physical(1).toString()=="first"&&model->data(model->index(0,1)).toString()=="editor");
    QTest::keyClick(grid,Qt::Key_Escape);QApplication::processEvents();assert(!preview.hasUnsavedChanges());
    edit(0,"draft");assert(preview.hasUnsavedChanges()&&grid->isVisible()&&root->member("CurrentView",{}).asNumber()==2);
    assert(root->item("Note").asText()=="draft"&&model->data(model->index(0,1)).toString()=="draft"&&physical(1).toString()=="first");
    assert(root->member("Dirty",{}).truthy()&&root->objectMember("Note",{}).object->member("OldValue",{}).asText()=="first");
    root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&grid->isVisible()&&model->data(model->index(0,1)).toString()=="first"&&physical(1).toString()=="first");
    edit(0,"saved");assert(preview.hasUnsavedChanges()&&physical(1).toString()=="first");
    grid->setCurrentIndex(model->index(1,1));QApplication::processEvents();
    assert(!preview.hasUnsavedChanges()&&physical(1).toString()=="saved"&&root->member("CurrentRecord",{}).asNumber()==2&&root->item("Secret").asText()=="hidden2");
    edit(1,"too-long!" );assert(preview.hasUnsavedChanges());
    grid->setCurrentIndex(model->index(0,1));QApplication::processEvents();
    assert(preview.hasUnsavedChanges()&&grid->isVisible()&&root->member("CurrentRecord",{}).asNumber()==2&&grid->currentIndex().row()==1);
    assert(physical(2).toString()=="second"&&model->data(model->index(1,1)).toString()=="too-long!");
    root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&model->data(model->index(1,1)).toString()=="second");
    edit(1,"manual");assert(preview.hasUnsavedChanges()&&physical(2).toString()=="second");
    auto* save=preview.findChild<QPushButton*>("access-save-record");assert(save&&save->isEnabled());QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();
    assert(!preview.hasUnsavedChanges()&&physical(2).toString()=="manual"&&root->member("CurrentRecord",{}).asNumber()==2);
    root->assignItem("LockedText",VbaValue::string("program"));assert(preview.hasUnsavedChanges()&&grid->isVisible()&&model->data(model->index(1,2)).toString()=="program");
    root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&model->data(model->index(1,2)).toString()=="locked2");
    grid->setCurrentIndex(model->index(2,1));QApplication::processEvents();
    assert(model->setData(model->index(2,1),QString(),Qt::EditRole)&&physical(3).isNull()&&!preview.hasUnsavedChanges()&&root->item("Note").kind==VbaValue::Kind::Null);
    root->assign("AllowEdits",VbaValue::logical(false));assert(grid->isVisible()&&!(model->flags(model->index(2,1))&Qt::ItemIsEditable));
    root->assign("AllowEdits",VbaValue::logical(true));assert(grid->isVisible()&&(model->flags(model->index(2,1))&Qt::ItemIsEditable));
    assert(!preview.hasUnsavedChanges()&&preview.close());
}


void testNativeFormSelectionFilter() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-selection-filter");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE FilterRows(ID INTEGER PRIMARY KEY,Note TEXT,Amount CURRENCY_TICKS)"));
    assert(q.exec("INSERT INTO FilterRows VALUES(1,'O''Reilly*',12345),(2,'O''Reilly*',12346),(3,'O''ReillyX',12345),(4,NULL,12345),(5,'',12345)"));q.finish();
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
RecordSource ="FilterRows"
AllowAdditions =NotDefault
AllowDeletions =NotDefault
Begin Section
Begin TextBox
Name ="Note"
ControlSource ="Note"
ColumnOrder =1
ColumnWidth =1800
End
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
ColumnOrder =2
ColumnWidth =1800
End
End
End
)FORM";
    AccessFormPreview preview("Selection filter",source,{},db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);auto commands=makePreviewApplicationObject(preview)->member("DoCmd",{}).object;
    auto* grid=preview.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&grid->model()->rowCount()==5);
    const auto select=[&](int row,int column){grid->setCurrentIndex(grid->model()->index(row,column));grid->setFocus();QApplication::processEvents();assert(grid->hasFocus());};
    const auto command=[&](int code){commands->member("RunCommand",{VbaValue::integer(code)});QApplication::processEvents();};
    select(0,0);assert(preview.canRunFormDatasheetEditCommand(208));command(208);
    assert(root->member("FilterOn",{}).truthy()&&grid->model()->rowCount()==2&&root->item("Note").asText()=="O'Reilly*");
    select(0,1);command(208);assert(grid->model()->rowCount()==1&&root->item("ID").asNumber()==1&&root->item("Amount").currencyUnits==12345);
    select(0,1);command(144);assert(!root->member("FilterOn",{}).truthy()&&grid->model()->rowCount()==5);
    command(93);assert(root->member("FilterOn",{}).truthy()&&grid->model()->rowCount()==1);command(144);
    select(3,0);command(208);assert(grid->model()->rowCount()==1&&root->item("ID").asNumber()==4&&root->item("Note").kind==VbaValue::Kind::Null);
    command(144);select(4,0);command(208);assert(grid->model()->rowCount()==1&&root->item("ID").asNumber()==5&&root->item("Note").kind==VbaValue::Kind::Text&&root->item("Note").asText().empty());
    command(144);select(0,0);command(50);assert(!preview.canRunFormDatasheetEditCommand(208));
    QTest::keyClick(grid,Qt::Key_Escape);select(0,0);root->assign("AllowFilters",VbaValue::logical(false));
    assert(!preview.canRunFormDatasheetEditCommand(208)&&!preview.hasUnsavedChanges()&&!root->member("FilterOn",{}).truthy());
    assert(q.exec("SELECT count(*),sum(Amount),sum(Note IS NULL),sum(Note='') FROM FilterRows")&&q.next()&&q.value(0).toInt()==5&&q.value(1).toLongLong()==61726&&q.value(2).toInt()==1&&q.value(3).toInt()==1);q.finish();assert(preview.close());
    // Retain original event bindings even though their scheduling remains
    // unsupported; the selection command cannot silently bypass them.
    auto eventSource=source;eventSource.replace("DefaultView =2","DefaultView =2\nOnFilter =\"[Event Procedure]\"\nOnApplyFilter =\"[Event Procedure]\"");
    const auto parsed=parseAccessFormLayout(QString::fromUtf8(eventSource));assert(!parsed.events.value("onfilter").isEmpty()&&!parsed.events.value("onapplyfilter").isEmpty());
    AccessFormPreview eventful("Selection filter event boundary",eventSource,{},db);eventful.show();QApplication::setActiveWindow(&eventful);QApplication::processEvents();
    auto* eventGrid=eventful.findChild<QTableView*>("access-form-datasheet");
    if(eventGrid&&eventGrid->isVisible()){assert(eventGrid->model()->rowCount()==5);eventGrid->setCurrentIndex(eventGrid->model()->index(0,0));eventGrid->setFocus();QApplication::processEvents();}
    assert(eventful.hasDataSource()&&!eventful.canRunFormDatasheetEditCommand(208)&&!eventful.hasUnsavedChanges()&&eventful.close());
}

void testNativePasteEventfulFormDatasheet() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-paste-eventful-form-datasheet");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE PasteEvents(ID INTEGER PRIMARY KEY, Note TEXT)"));assert(q.exec("INSERT INTO PasteEvents VALUES(1,'first'),(2,'second')"));q.finish();
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
RecordSource ="PasteEvents"
AllowAdditions =NotDefault
AllowDeletions =NotDefault
Begin Section
Begin TextBox
Name ="Note"
ControlSource ="Note"
OnDirty ="[Event Procedure]"
OnChange ="[Event Procedure]"
BeforeUpdate ="[Event Procedure]"
AfterUpdate ="[Event Procedure]"
ColumnOrder =1
ColumnWidth =1800
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub Note_Dirty(Cancel As Integer)
Me.Tag=Me.Tag & "D"
End Sub
Sub Note_Change()
Me.Tag=Me.Tag & "C"
End Sub
Sub Note_BeforeUpdate(Cancel As Integer)
Me.Tag=Me.Tag & "B"
End Sub
Sub Note_AfterUpdate()
Me.Tag=Me.Tag & "A"
End Sub
Public Sub PasteViaVba()
DoCmd.RunCommand acCmdPaste
End Sub
Public Sub CutViaVba()
DoCmd.RunCommand acCmdCut
End Sub
)VBA";
    AccessFormPreview preview("Paste events",source,code,db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    // Bound control callbacks still use the established normal Form
    // View rather than claiming unsupported eventful grid presentation.
    auto root=makePreviewFormObject(preview);auto* grid=preview.findChild<QTableView*>("access-form-datasheet");
    auto* note=preview.findChild<QLineEdit*>("access-control-Note");
    assert((!grid||grid->isHidden())&&note&&note->isVisible()&&root->member("CurrentView",{}).asNumber()==1);
    note->setFocus();note->selectAll();QApplication::processEvents();
    QApplication::clipboard()->setText("pasted");QTest::keyClick(note,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();
    assert(preview.hasUnsavedChanges()&&root->member("Tag",{}).asText()=="DC"&&note->text()=="pasted");
    assert(q.exec("SELECT Note FROM PasteEvents WHERE ID=1")&&q.next()&&q.value(0).toString()=="first");q.finish();
    QTest::keyClick(note,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
    assert(!preview.hasUnsavedChanges()&&root->member("Tag",{}).asText()=="DCBA");
    assert(q.exec("SELECT Note FROM PasteEvents WHERE ID=1")&&q.next()&&q.value(0).toString()=="pasted");q.finish();
    root->assign("Tag",VbaValue::string(""));note->setFocus();note->selectAll();QApplication::processEvents();
    QApplication::clipboard()->setText("via VBA");std::vector<VbaValue> args;const auto viaVba=preview.executeProcedure("PasteViaVba",args);
    assert(viaVba.status==VbaExecutionStatus::Completed&&preview.hasUnsavedChanges()&&root->member("Tag",{}).asText()=="DC"&&note->text()=="via VBA");
    assert(q.exec("SELECT Note FROM PasteEvents WHERE ID=1")&&q.next()&&q.value(0).toString()=="pasted");q.finish();
    QTest::keyClick(note,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
    assert(!preview.hasUnsavedChanges()&&root->member("Tag",{}).asText()=="DCBA");
    assert(q.exec("SELECT Note FROM PasteEvents WHERE ID=1")&&q.next()&&q.value(0).toString()=="via VBA");q.finish();
    root->assign("Tag",VbaValue::string(""));note->setFocus();note->setSelection(4,3);QApplication::processEvents();
    QApplication::clipboard()->setText("sentinel");
    const auto viaCut=preview.executeProcedure("CutViaVba",args);
    assert(viaCut.status==VbaExecutionStatus::Completed&&preview.hasUnsavedChanges()&&root->member("Tag",{}).asText()=="DC"&&note->text()=="via "&&QApplication::clipboard()->text()=="VBA");
    assert(q.exec("SELECT Note FROM PasteEvents WHERE ID=1")&&q.next()&&q.value(0).toString()=="via VBA");q.finish();
    note->deselect();const auto refused=preview.executeProcedure("CutViaVba",args);
    assert(refused.errorNumber==2046&&note->text()=="via "&&root->member("Tag",{}).asText()=="DC"&&QApplication::clipboard()->text()=="VBA");
    QTest::keyClick(note,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
    assert(!preview.hasUnsavedChanges()&&root->member("Tag",{}).asText()=="DCBA");
    assert(q.exec("SELECT Note FROM PasteEvents WHERE ID=1")&&q.next()&&q.value(0).toString()=="via ");q.finish();assert(preview.close());
}

void testNativeAddableFormDatasheet() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-addable-form-datasheet");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE AddRows(ID INTEGER PRIMARY KEY AUTOINCREMENT,Note TEXT DEFAULT 'default' CHECK(length(Note)<=8),Other TEXT DEFAULT 'other')"));
    assert(q.exec("INSERT INTO AddRows(ID,Note,Other) VALUES(1,'first','existing')"));q.finish();
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
RecordSource ="AddRows"
AllowDeletions =NotDefault
Begin Section
Begin TextBox
Name ="ID"
ControlSource ="ID"
ColumnOrder =1
ColumnWidth =900
End
Begin TextBox
Name ="Note"
ControlSource ="Note"
ColumnOrder =2
ColumnWidth =1800
End
Begin TextBox
Name ="Other"
ControlSource ="Other"
ColumnOrder =3
ColumnWidth =1800
End
End
End
)FORM";
    const auto count=[&]{assert(q.exec("SELECT count(*) FROM AddRows")&&q.next());const auto n=q.value(0).toInt();q.finish();return n;};
    AccessFormPreview preview("Native addable datasheet",source,{},db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    const auto root=makePreviewFormObject(preview);auto* grid=preview.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&root->member("CurrentView",{}).asNumber()==2);
    auto* model=grid->model();assert(model->rowCount()==2&&model->columnCount()==3&&model->headerData(1,Qt::Vertical).toString()=="*");
    assert(!(model->flags(model->index(1,0))&Qt::ItemIsEditable)&&(model->flags(model->index(1,1))&Qt::ItemIsEditable));
    auto selectNew=[&]{grid->setCurrentIndex(model->index(model->rowCount()-1,1));QApplication::processEvents();assert(root->member("NewRecord",{}).truthy()&&grid->isVisible());};
    auto editNew=[&](const QString& text){selectNew();grid->setFocus();QTest::keyClick(grid,Qt::Key_F2);QApplication::processEvents();auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor));editor->selectAll();QTest::keyClicks(editor,text);QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();assert(preview.hasUnsavedChanges()&&root->member("NewRecord",{}).truthy()&&grid->isVisible()&&model->data(model->index(model->rowCount()-1,1)).toString()==text);};
    selectNew();assert(!preview.hasUnsavedChanges()&&root->item("Note").asText()=="default"&&root->item("Other").asText()=="other"&&model->data(model->index(1,1)).toString()=="default"&&count()==1);
    QApplication::clipboard()->setText("pasted");grid->setFocus();
    QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();
    assert(preview.hasUnsavedChanges()&&root->member("NewRecord",{}).truthy()&&model->data(model->index(1,1)).toString()=="pasted"&&count()==1&&root->item("Other").asText()=="other");
    QTest::keyClick(grid,Qt::Key_Escape);QApplication::processEvents();
    assert(!preview.hasUnsavedChanges()&&root->member("NewRecord",{}).truthy()&&model->data(model->index(1,1)).toString()=="default"&&count()==1);
    editNew("draft");assert(count()==1);root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&root->member("NewRecord",{}).truthy()&&model->data(model->index(1,1)).toString()=="default"&&count()==1);
    editNew("too-long!");grid->setCurrentIndex(model->index(0,1));QApplication::processEvents();assert(root->member("NewRecord",{}).truthy()&&preview.hasUnsavedChanges()&&grid->currentIndex().row()==1&&count()==1);root->member("Undo",{});
    editNew("added");assert(count()==1);grid->setCurrentIndex(model->index(0,1));QApplication::processEvents();assert(!root->member("NewRecord",{}).truthy()&&!preview.hasUnsavedChanges()&&count()==2&&model->rowCount()==3&&model->headerData(2,Qt::Vertical).toString()=="*");
    assert(q.exec("SELECT ID,Note,Other FROM AddRows WHERE Note='added'")&&q.next()&&q.value(0).toLongLong()==2&&q.value(2).toString()=="other");q.finish();
    selectNew();grid->setCurrentIndex(model->index(0,1));QApplication::processEvents();assert(count()==2&&!preview.hasUnsavedChanges());
    root->assign("AllowEdits",VbaValue::logical(false));assert(grid->isVisible()&&!(model->flags(model->index(0,1))&Qt::ItemIsEditable)&&(model->flags(model->index(2,1))&Qt::ItemIsEditable));
    selectNew();grid->setFocus();QApplication::clipboard()->setText("one\ttwo");
    QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();
    assert(!preview.hasUnsavedChanges()&&root->member("NewRecord",{}).truthy()&&count()==2);
    QApplication::clipboard()->setText("addonly");QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();
    assert(preview.hasUnsavedChanges()&&root->member("NewRecord",{}).truthy()&&count()==2);
    QTest::keyClick(grid,Qt::Key_Escape);QApplication::processEvents();
    assert(!preview.hasUnsavedChanges()&&root->item("Note").asText()=="default"&&count()==2);
    editNew("third");auto* save=preview.findChild<QPushButton*>("access-save-record");assert(save&&save->isEnabled());QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();assert(count()==3&&!preview.hasUnsavedChanges()&&!root->member("NewRecord",{}).truthy()&&model->rowCount()==4);
    root->assign("AllowAdditions",VbaValue::logical(false));assert(grid->isVisible()&&model->rowCount()==3&&!(model->flags(model->index(0,1))&Qt::ItemIsEditable));
    root->assign("AllowEdits",VbaValue::logical(true));assert(grid->isVisible()&&model->rowCount()==3&&(model->flags(model->index(0,1))&Qt::ItemIsEditable));
    assert(preview.close());
    // An empty source with additions enabled opens the actual new row,
    // without materializing a database row merely by displaying defaults.
    assert(q.exec("DELETE FROM AddRows"));q.finish();
    AccessFormPreview empty("Empty addable datasheet",source,{},db);empty.show();QApplication::processEvents();
    auto emptyRoot=makePreviewFormObject(empty);auto* emptyGrid=empty.findChild<QTableView*>("access-form-datasheet");
    assert(emptyGrid&&emptyGrid->isVisible()&&emptyGrid->model()->rowCount()==1&&emptyGrid->model()->headerData(0,Qt::Vertical).toString()=="*");
    assert(emptyRoot->member("NewRecord",{}).truthy()&&!empty.hasUnsavedChanges()&&count()==0&&emptyRoot->item("Note").asText()=="default");
    emptyGrid->setCurrentIndex(emptyGrid->model()->index(0,1));emptyGrid->setFocus();QTest::keyClick(emptyGrid,Qt::Key_F2);QApplication::processEvents();
    auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&emptyGrid->isAncestorOf(editor));editor->selectAll();QTest::keyClicks(editor,"empty");QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();
    assert(count()==0&&empty.hasUnsavedChanges());auto* emptySave=empty.findChild<QPushButton*>("access-save-record");assert(emptySave&&emptySave->isEnabled());QTest::mouseClick(emptySave,Qt::LeftButton);QApplication::processEvents();
    assert(count()==1&&!empty.hasUnsavedChanges()&&emptyGrid->model()->rowCount()==2&&!emptyRoot->member("NewRecord",{}).truthy());
    assert(q.exec("SELECT ID,Note,Other FROM AddRows")&&q.next()&&q.value(0).toLongLong()==4&&q.value(1).toString()=="empty"&&q.value(2).toString()=="other");q.finish();assert(empty.close());
}

void testNativeDeletableFormDatasheet() {
    using namespace linaccess;
    const bool previousWarnings=nativeWarningsEnabled();setNativeWarningsEnabled(true);
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-deletable-form-datasheet");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("PRAGMA foreign_keys=ON"));
    assert(q.exec("CREATE TABLE DeleteRows(ID INTEGER PRIMARY KEY AUTOINCREMENT,Note TEXT CHECK(length(Note)<=8))"));
    assert(q.exec("CREATE TABLE DeleteRefs(Parent INTEGER REFERENCES DeleteRows(ID) ON DELETE RESTRICT)"));
    assert(q.exec("INSERT INTO DeleteRows VALUES(1,'first'),(2,'second'),(3,'third')"));assert(q.exec("INSERT INTO DeleteRefs VALUES(2)"));q.finish();
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
RecordSource ="DeleteRows"
Begin Section
Begin TextBox
Name ="ID"
ControlSource ="ID"
ColumnOrder =1
ColumnWidth =900
End
Begin TextBox
Name ="Note"
ControlSource ="Note"
ColumnOrder =2
ColumnWidth =1800
End
End
End
)FORM";
    AccessFormPreview preview("Native deletable datasheet",source,{},db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    const auto root=makePreviewFormObject(preview);auto* grid=preview.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&grid->verticalHeader()->isVisible()&&root->member("CurrentView",{}).asNumber()==2);
    auto* model=grid->model();assert(model->rowCount()==4&&model->columnCount()==2);
    const auto count=[&]{assert(q.exec("SELECT count(*) FROM DeleteRows")&&q.next());const auto n=q.value(0).toInt();q.finish();return n;};
    const auto select=[&](int row){auto* header=grid->verticalHeader();QTest::mouseClick(header->viewport(),Qt::LeftButton,Qt::NoModifier,QPoint(header->viewport()->width()/2,header->sectionViewportPosition(row)+header->sectionSize(row)/2));QApplication::processEvents();};
    const auto rowSelected=[&](int row){const auto selected=grid->selectionModel()->selectedIndexes();return selected.size()==model->columnCount()&&std::all_of(selected.begin(),selected.end(),[&](const auto& cell){return cell.row()==row;});};
    bool expectDialog=false,seen=false,unexpected=false;QMessageBox::StandardButton answer=QMessageBox::No;
    QTimer responder;QObject::connect(&responder,&QTimer::timeout,&preview,[&]{auto* dialog=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());if(!dialog)return;if(dialog->objectName()!="access-delete-confirm"||!expectDialog)unexpected=true;seen=true;assert(dialog->defaultButton()==dialog->button(QMessageBox::No));dialog->button(expectDialog?answer:QMessageBox::No)->click();});responder.start(1);
    const auto press=[&](bool confirmation=false,QMessageBox::StandardButton decision=QMessageBox::No){expectDialog=confirmation;answer=decision;seen=false;grid->setFocus();QTest::keyClick(grid,Qt::Key_Delete);QApplication::processEvents();assert(!unexpected&&seen==confirmation);expectDialog=false;};
    select(1);assert(rowSelected(1)&&root->item("ID").asNumber()==2);
    QTest::keyClick(grid,Qt::Key_C,Qt::ControlModifier);const auto* clipboard=QApplication::clipboard()->mimeData();
    assert(clipboard&&clipboard->hasFormat("application/x-linaccess-record-v1")&&clipboard->text()=="ID\tNote\n2\tsecond"&&count()==3);
    press();assert(count()==3&&root->item("ID").asNumber()==2&&rowSelected(1)); // FK restriction
    select(0);assert(rowSelected(0)&&root->item("ID").asNumber()==1);press(true,QMessageBox::No);assert(count()==3&&model->rowCount()==4&&root->item("ID").asNumber()==1);
    select(0);assert(rowSelected(0));press(true,QMessageBox::Yes);assert(count()==2&&model->rowCount()==3&&root->item("ID").asNumber()==2);
    select(1);assert(rowSelected(1)&&root->item("ID").asNumber()==3);
    root->assign("AllowDeletions",VbaValue::logical(false));select(1);press();assert(count()==2);
    root->assign("AllowDeletions",VbaValue::logical(true));root->assign("AllowEdits",VbaValue::logical(false));select(1);press();assert(count()==2&&!(model->flags(model->index(1,1))&Qt::ItemIsEditable));
    root->assign("AllowEdits",VbaValue::logical(true));select(1);assert(rowSelected(1));
    // Selecting an ordinary cell clears the record selection; Escape
    // cancels any cell editor triggered by typing and no row is removed.
    QTest::mouseClick(grid->viewport(),Qt::LeftButton,Qt::NoModifier,grid->visualRect(model->index(1,1)).center());QApplication::processEvents();assert(!rowSelected(1));
    QTest::keyClick(grid,Qt::Key_Delete);QApplication::processEvents();if(auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());editor&&grid->isAncestorOf(editor))QTest::keyClick(editor,Qt::Key_Escape);
    assert(count()==2&&!unexpected);root->member("Undo",{});
    grid->setFocus();QTest::keyClick(grid,Qt::Key_Plus,Qt::ControlModifier);QApplication::processEvents();
    assert(root->member("NewRecord",{}).truthy()&&grid->currentIndex().row()==model->rowCount()-1&&count()==2);
    select(model->rowCount()-1);assert(root->member("NewRecord",{}).truthy()&&!rowSelected(model->rowCount()-1));press();if(auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());editor&&grid->isAncestorOf(editor))QTest::keyClick(editor,Qt::Key_Escape);assert(count()==2&&!unexpected);root->member("Undo",{});
    // Dirty invalid draft must block selecting a different row for delete.
    grid->setCurrentIndex(model->index(0,1));QApplication::processEvents();assert(root->item("ID").asNumber()==2);
    assert(model->setData(model->index(0,1),QString("too-long!"),Qt::EditRole)&&preview.hasUnsavedChanges());
    select(1);assert(root->item("ID").asNumber()==2&&preview.hasUnsavedChanges()&&!rowSelected(0)&&!rowSelected(1)&&count()==2);root->member("Undo",{});
    // When additions are disabled, deleting the final persisted row
    // leaves a real empty datasheet, not a substitute form layout.
    assert(q.exec("DELETE FROM DeleteRefs"));q.finish();root->assign("AllowAdditions",VbaValue::logical(false));
    grid->setCurrentIndex(model->index(1,1));QApplication::processEvents();assert(root->item("ID").asNumber()==3&&!rowSelected(1));
    expectDialog=true;answer=QMessageBox::Yes;seen=false;grid->setFocus();QTest::keyClick(grid,Qt::Key_Minus,Qt::ControlModifier);QApplication::processEvents();expectDialog=false;
    assert(seen&&!unexpected&&count()==1&&model->rowCount()==1&&grid->isVisible());
    select(0);press(true,QMessageBox::Yes);assert(count()==0&&model->rowCount()==0&&grid->isVisible()&&preview.hasDataSource()&&root->member("CurrentView",{}).asNumber()==2);
    responder.stop();assert(preview.close());setNativeWarningsEnabled(previousWarnings);
}

void testNativeMultipleDeleteFormDatasheet() {
    using namespace linaccess;
    const bool previousWarnings=nativeWarningsEnabled();setNativeWarningsEnabled(true);
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-multiple-delete-form-datasheet");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("PRAGMA foreign_keys=ON"));
    assert(q.exec("CREATE TABLE DeleteRows(ID INTEGER PRIMARY KEY AUTOINCREMENT,Note TEXT CHECK(length(Note)<=8))"));
    assert(q.exec("CREATE TABLE DeleteRefs(Parent INTEGER REFERENCES DeleteRows(ID) ON DELETE RESTRICT)"));
    assert(q.exec("INSERT INTO DeleteRows VALUES(1,'first'),(2,'second'),(3,'third')"));assert(q.exec("INSERT INTO DeleteRefs VALUES(2)"));q.finish();
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
RecordSource ="DeleteRows"
Begin Section
Begin TextBox
Name ="ID"
ControlSource ="ID"
ColumnOrder =1
ColumnWidth =900
End
Begin TextBox
Name ="Note"
ControlSource ="Note"
ColumnOrder =2
ColumnWidth =1800
End
End
End
)FORM";
    AccessFormPreview preview("Native multiple-delete datasheet",source,{},db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    const auto root=makePreviewFormObject(preview);auto* grid=preview.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&grid->verticalHeader()->isVisible()&&root->member("CurrentView",{}).asNumber()==2);
    auto* model=grid->model();assert(model->rowCount()==4&&model->columnCount()==2);
    const auto count=[&]{assert(q.exec("SELECT count(*) FROM DeleteRows")&&q.next());const auto n=q.value(0).toInt();q.finish();return n;};
    const auto select=[&](int row){auto* header=grid->verticalHeader();QTest::mouseClick(header->viewport(),Qt::LeftButton,Qt::NoModifier,QPoint(header->viewport()->width()/2,header->sectionViewportPosition(row)+header->sectionSize(row)/2));QApplication::processEvents();};

    const auto selectFirstTwo=[&]{
        grid->setFocus();select(0);QTest::keyClick(grid,Qt::Key_Down,Qt::ShiftModifier);
        assert(root->member("SelTop",{}).asNumber()==1&&root->member("SelHeight",{}).asNumber()==2&&root->member("SelWidth",{}).asNumber()==2);
        assert(grid->selectionModel()->selectedIndexes().size()==4&&root->item("ID").asNumber()==1);
    };
    const auto ids=[&]{QVector<int> result;assert(q.exec("SELECT ID FROM DeleteRows ORDER BY ID"));while(q.next())result.append(q.value(0).toInt());q.finish();return result;};
    const QVector<int> original{1,2,3};
    auto commands=makePreviewApplicationObject(preview)->member("DoCmd",{}).object;
    // A real drag through the row-selector viewport extends the stored
    // range, but hovering over the virtual new-record slot cannot add it.
    auto* header=grid->verticalHeader();auto* selector=header->viewport();
    const auto point=[&](int row){return QPoint(selector->width()/2,header->sectionViewportPosition(row)+header->sectionSize(row)/2);};
    QTest::mousePress(selector,Qt::LeftButton,Qt::NoModifier,point(0));
    const auto move=[&](int row){const auto where=point(row);QMouseEvent event(QEvent::MouseMove,QPointF(where),QPointF(selector->mapToGlobal(where)),Qt::NoButton,Qt::LeftButton,Qt::NoModifier);QApplication::sendEvent(selector,&event);};
    move(1);assert(root->member("SelHeight",{}).asNumber()==2);
    move(3);assert(root->member("SelHeight",{}).asNumber()==2&&!grid->selectionModel()->isSelected(model->index(3,0)));
    QTest::mouseRelease(selector,Qt::LeftButton,Qt::NoModifier,point(3));QApplication::processEvents();
    assert(root->item("ID").asNumber()==1&&root->member("SelHeight",{}).asNumber()==2&&ids()==original);
    QTest::keyClick(grid,Qt::Key_Escape);
    selectFirstTwo();assert(ids()==original);
    QApplication::clipboard()->setText("old clipboard");
    QTest::keyClick(grid,Qt::Key_C,Qt::ControlModifier);
    assert(QApplication::clipboard()->text()=="ID\tNote\n1\tfirst\n2\tsecond"&&ids()==original);
    // The second row's foreign key refuses deletion. The first must not
    // be silently deleted. No confirmation is introduced before a valid batch.
    int error=0;try{commands->member("RunCommand",{VbaValue::numeric(223)});}catch(const VbaRuntimeError& failure){error=failure.number;}
    assert(error==3200&&ids()==original&&count()==3);
    assert(q.exec("DELETE FROM DeleteRefs"));q.finish();
    // A changed second row must also roll back any earlier delete.
    assert(q.exec("UPDATE DeleteRows SET Note='changed' WHERE ID=2"));q.finish();
    selectFirstTwo();error=0;try{commands->member("RunCommand",{VbaValue::numeric(223)});}catch(const VbaRuntimeError& failure){error=failure.number;}
    assert(error==3197&&ids()==original&&count()==3);
    assert(q.exec("SELECT Note FROM DeleteRows WHERE ID=2")&&q.next()&&q.value(0).toString()=="changed");q.finish();
    assert(q.exec("UPDATE DeleteRows SET Note='second' WHERE ID=2"));q.finish();
    selectFirstTwo();
    bool seen=false;int dialogs=0;QMessageBox::StandardButton answer=QMessageBox::No;
    QTimer responder;QObject::connect(&responder,&QTimer::timeout,&preview,[&]{
        if(auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget())) {
            assert(box->objectName()=="access-delete-confirm");++dialogs;seen=true;box->button(answer)->click();
        }
    });responder.start(1);
    error=0;try{commands->member("RunCommand",{VbaValue::numeric(223)});}catch(const VbaRuntimeError& failure){error=failure.number;}
    assert(seen&&dialogs==1&&ids()==original&&error==2501);
    selectFirstTwo();answer=QMessageBox::Yes;
    grid->setFocus();QTest::keyClick(grid,Qt::Key_Minus,Qt::ControlModifier);QApplication::processEvents();
    const QVector<int> remaining{3};
    assert(dialogs==2&&ids()==remaining&&count()==1&&root->item("ID").asNumber()==3&&!preview.hasUnsavedChanges());
    // Existing SetWarnings control suppresses the confirmation for a
    // valid subsequent batch, with no additional product-side dialog.
    assert(q.exec("INSERT INTO DeleteRows VALUES(4,'four'),(5,'five')"));q.finish();
    const QVector<int> newIds{3,4,5};
    const auto selectLastTwo=[&]{root->member("Requery",{});QApplication::processEvents();
        grid->setFocus();select(1);QTest::keyClick(grid,Qt::Key_Down,Qt::ShiftModifier);
        assert(root->member("SelHeight",{}).asNumber()==2);};
    setNativeWarningsEnabled(false);
    // A cascade or SQL trigger is a separate side-effect/confirmation
    // path; do not silently delete related records or change other rows.
    assert(q.exec("CREATE TABLE CascadeRefs(Parent INTEGER REFERENCES DeleteRows(ID) ON DELETE CASCADE)"));
    assert(q.exec("INSERT INTO CascadeRefs VALUES(4)"));q.finish();
    selectLastTwo();error=0;try{commands->member("RunCommand",{VbaValue::numeric(223)});}catch(const VbaRuntimeError& failure){error=failure.number;}
    assert(error==3251&&ids()==newIds&&q.exec("SELECT Parent FROM CascadeRefs")&&q.next()&&q.value(0).toInt()==4);q.finish();
    assert(q.exec("DROP TABLE CascadeRefs"));
    assert(q.exec("CREATE TRIGGER DeleteSideEffect AFTER DELETE ON DeleteRows BEGIN UPDATE DeleteRows SET Note='oops' WHERE ID=3; END"));q.finish();
    selectLastTwo();error=0;try{commands->member("RunCommand",{VbaValue::numeric(223)});}catch(const VbaRuntimeError& failure){error=failure.number;}
    assert(error==3251&&ids()==newIds&&q.exec("SELECT Note FROM DeleteRows WHERE ID=3")&&q.next()&&q.value(0).toString()=="third");q.finish();
    assert(q.exec("DROP TRIGGER DeleteSideEffect"));q.finish();
    selectLastTwo();QTest::keyClick(grid,Qt::Key_Delete);QApplication::processEvents();
    assert(dialogs==2&&ids()==remaining&&count()==1&&!preview.hasUnsavedChanges());

    assert(q.exec("INSERT INTO DeleteRows VALUES(6,'six'),(7,'seven')"));q.finish();
    root->member("Requery",{});QApplication::processEvents();grid->setFocus();
    grid->setCurrentIndex(model->index(1,1));QApplication::processEvents();
    assert(root->item("ID").asNumber()==6&&model->rowCount()==4);
    QTest::keyClick(grid,Qt::Key_A,Qt::ControlModifier);
    assert(root->member("SelTop",{}).asNumber()==1&&root->member("SelHeight",{}).asNumber()==3&&root->member("SelWidth",{}).asNumber()==2);
    assert(grid->selectionModel()->selectedIndexes().size()==6&&!grid->selectionModel()->isSelected(model->index(3,0))&&root->item("ID").asNumber()==6);
    QApplication::clipboard()->setText("old clipboard");QTest::keyClick(grid,Qt::Key_C,Qt::ControlModifier);
    assert(QApplication::clipboard()->text()=="ID\tNote\n3\tthird\n6\tsix\n7\tseven");
    QTest::keyClick(grid,Qt::Key_Escape);assert(root->member("SelHeight",{}).asNumber()==0);
    QTest::keyClick(grid,Qt::Key_Space,Qt::ControlModifier|Qt::ShiftModifier);
    assert(root->member("SelHeight",{}).asNumber()==3);
    QTest::keyClick(grid,Qt::Key_Escape);assert(root->member("SelHeight",{}).asNumber()==0);
    commands->member("RunCommand",{VbaValue::numeric(109)});
    assert(root->member("SelHeight",{}).asNumber()==3);
    QTest::keyClick(grid,Qt::Key_Delete);QApplication::processEvents();
    assert(dialogs==2&&count()==0&&model->rowCount()==1&&root->member("NewRecord",{}).truthy()&&!preview.hasUnsavedChanges());
    grid->setFocus();QTest::keyClick(grid,Qt::Key_A,Qt::ControlModifier);
    assert(root->member("SelHeight",{}).asNumber()==0&&count()==0);
    // A single stored row still takes the existing ordinary record path.
    assert(q.exec("INSERT INTO DeleteRows VALUES(8,'only')"));q.finish();
    root->member("Requery",{});QApplication::processEvents();grid->setCurrentIndex(model->index(0,1));grid->setFocus();
    QTest::keyClick(grid,Qt::Key_A,Qt::ControlModifier);
    assert(root->member("SelHeight",{}).asNumber()==1&&root->item("ID").asNumber()==8&&!grid->selectionModel()->isSelected(model->index(1,0)));
    QTest::keyClick(grid,Qt::Key_Delete);QApplication::processEvents();
    assert(dialogs==2&&count()==0&&model->rowCount()==1&&root->member("NewRecord",{}).truthy());
    responder.stop();assert(preview.close());setNativeWarningsEnabled(previousWarnings);
}


void testNativeTypedRectanglePaste() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-typed-rectangle-paste");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);
    for(const auto table:{"TypedSource","TypedTarget"})assert(q.exec(QString("CREATE TABLE %1(ID INTEGER PRIMARY KEY AUTOINCREMENT,Missing TEXT,EmptyText TEXT,Amount CURRENCY_TICKS,Stamp DATETIME,Octet INTEGER1)").arg(table)));
    assert(q.exec("INSERT INTO TypedSource(Missing,EmptyText,Amount,Stamp,Octet) VALUES(NULL,'',9007199254740991,'2026-12-30 14:25:36',255)"));
    assert(q.exec("INSERT INTO TypedTarget(Missing,EmptyText,Amount,Stamp,Octet) VALUES('before',NULL,10000,'2027-01-02 07:30:05',1)"));q.finish();
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
RecordSource ="TypedSource"
Begin Section
Begin TextBox
Name ="Missing"
ControlSource ="Missing"
ColumnOrder =1
ColumnWidth =1500
End
Begin TextBox
Name ="EmptyText"
ControlSource ="EmptyText"
ColumnOrder =2
ColumnWidth =1500
End
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
ColumnOrder =3
ColumnWidth =1500
End
Begin TextBox
Name ="Stamp"
ControlSource ="Stamp"
ColumnOrder =4
ColumnWidth =2400
End
Begin TextBox
Name ="Octet"
ControlSource ="Octet"
ColumnOrder =5
ColumnWidth =1200
End
End
End
)FORM";
    const auto physical=[&](QString table){
        assert(q.exec("SELECT Missing,EmptyText,Amount,Stamp,Octet FROM "+table)&&q.next());
        const QVariantList result{q.value(0),q.value(1),q.value(2),q.value(3),q.value(4)};assert(!q.next());q.finish();return result;
    };
    const auto expected=physical("TypedSource");const auto before=physical("TypedTarget");
    AccessFormPreview original("Copy typed rectangle",source,{},db);original.resize(900,600);original.show();QApplication::setActiveWindow(&original);QApplication::processEvents();
    auto* a=original.findChild<QTableView*>("access-form-datasheet");assert(a&&a->isVisible());
    a->setCurrentIndex(a->model()->index(0,0));a->setFocus();QApplication::processEvents();
    QTest::keyClick(a,Qt::Key_Space,Qt::ControlModifier);for(int n=0;n<4;++n)QTest::keyClick(a,Qt::Key_Right,Qt::ShiftModifier);
    QTest::keyClick(a,Qt::Key_C,Qt::ControlModifier);
    const auto* mime=QApplication::clipboard()->mimeData();assert(mime&&mime->hasFormat(nativeGridMime)&&!mime->hasFormat(nativeRecordMime));
    const auto columnPayload=mime->data(nativeGridMime);
    QStringList names;const auto copied=nativeGridDecodeBlock(columnPayload,&names);
    assert((names==QStringList{"Missing","EmptyText","Amount","Stamp","Octet"})&&copied.size()==1&&copied[0][0].isNull()&&!copied[0][1].isNull()&&copied[0][1].toString().isEmpty()&&copied[0][2].value<NativeGridCurrency>().units==9007199254740991LL);
    QTest::keyClick(a,Qt::Key_Escape);
    QTest::keyClick(a,Qt::Key_F8);for(int n=0;n<4;++n)QTest::keyClick(a,Qt::Key_Right);
    QTest::keyClick(a,Qt::Key_C,Qt::ControlModifier);
    const auto* rectangleMime=QApplication::clipboard()->mimeData();assert(rectangleMime&&rectangleMime->hasFormat(nativeGridMime)&&!rectangleMime->hasFormat(nativeRecordMime));
    const auto payload=rectangleMime->data(nativeGridMime);const auto plain=rectangleMime->text();
    QStringList cellNames;const auto cellValues=nativeGridDecodeBlock(payload,&cellNames);
    assert(cellNames==names&&cellValues.size()==1&&cellValues[0][0].isNull()&&!cellValues[0][1].isNull()&&cellValues[0][1].toString().isEmpty()&&cellValues[0][2].value<NativeGridCurrency>().units==9007199254740991LL&&cellValues[0][4].toLongLong()==255);
    assert(plain.startsWith("\t\t")&&!plain.contains("Missing"));
    auto destSource=source;destSource.replace("TypedSource","TypedTarget");
    const QByteArray pasteCode="Public Sub PasteTypedRange()\nDoCmd.RunCommand acCmdPaste\nEnd Sub\n";
    AccessFormPreview dest("Paste typed rectangle",destSource,pasteCode,db);dest.resize(900,600);dest.show();QApplication::setActiveWindow(&dest);QApplication::processEvents();
    auto root=makePreviewFormObject(dest);auto* grid=dest.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());
    const auto select=[&]{
        grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,0));QApplication::processEvents();
        QTest::keyClick(grid,Qt::Key_F8);for(int n=0;n<4;++n)QTest::keyClick(grid,Qt::Key_Right);
        assert(root->member("SelHeight",{}).asNumber()==1&&root->member("SelWidth",{}).asNumber()==5);
    };
    auto altered=nativeClipboardObject(payload);auto alteredNames=altered.value("fields").toArray();alteredNames[0]="Other";
    altered.insert("fields",alteredNames);auto* wrong=new QMimeData;wrong->setText(plain);
    wrong->setData(nativeGridMime,QJsonDocument(altered).toJson(QJsonDocument::Compact));QApplication::clipboard()->setMimeData(wrong);
    select();QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();assert(!dest.hasUnsavedChanges()&&physical("TypedTarget")==before);
    QTest::keyClick(grid,Qt::Key_Escape);
    auto overflow=nativeClipboardObject(payload);auto overflowRows=overflow.value("rows").toArray();auto overflowCells=overflowRows[0].toArray();
    overflowCells[4]=QJsonObject{{"kind","integer"},{"value","256"}};overflowRows[0]=overflowCells;overflow.insert("rows",overflowRows);
    auto* badValue=new QMimeData;badValue->setText(plain);badValue->setData(nativeGridMime,QJsonDocument(overflow).toJson(QJsonDocument::Compact));QApplication::clipboard()->setMimeData(badValue);
    select();QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();assert(!dest.hasUnsavedChanges()&&physical("TypedTarget")==before);
    QTest::keyClick(grid,Qt::Key_Escape);
    auto* restored=new QMimeData;restored->setText(plain);restored->setData(nativeGridMime,payload);QApplication::clipboard()->setMimeData(restored);
    select();QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();
    assert(dest.hasUnsavedChanges()&&root->item("Missing").kind==VbaValue::Kind::Null&&root->item("EmptyText").kind==VbaValue::Kind::Text&&root->item("EmptyText").asText().empty()&&root->item("Amount").currencyUnits==9007199254740991LL&&root->item("Stamp").kind==VbaValue::Kind::Date&&root->item("Octet").asNumber()==255&&physical("TypedTarget")==before);
    QTest::keyClick(grid,Qt::Key_Escape);QApplication::processEvents();assert(!dest.hasUnsavedChanges()&&physical("TypedTarget")==before);
    std::vector<VbaValue> args;const auto unavailable=dest.executeProcedure("PasteTypedRange",args);
    assert(unavailable.errorNumber==2046&&!dest.hasUnsavedChanges()&&physical("TypedTarget")==before);
    select();const auto viaVba=dest.executeProcedure("PasteTypedRange",args);
    assert(viaVba.status==VbaExecutionStatus::Completed&&dest.hasUnsavedChanges()&&root->item("Missing").kind==VbaValue::Kind::Null&&root->item("EmptyText").kind==VbaValue::Kind::Text&&root->item("Amount").currencyUnits==9007199254740991LL&&physical("TypedTarget")==before);
    QTest::keyClick(grid,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
    const auto saved=physical("TypedTarget");
    assert(!dest.hasUnsavedChanges()&&saved==expected&&saved[0].isNull()&&!saved[1].isNull()&&saved[1].toString().isEmpty()&&saved[4].toInt()==255&&physical("TypedSource")==expected);
    assert(dest.close()&&original.close());
}

void testNativeSingleRecordRectanglePaste() {
    using namespace linaccess;
    const auto previousLocale=QLocale();QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-single-record-rectangle-paste");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE PasteRows(ID INTEGER PRIMARY KEY AUTOINCREMENT,Note TEXT,Stamp DATETIME,Amount CURRENCY_TICKS,LockedText TEXT)"));
    assert(q.exec("INSERT INTO PasteRows(Note,Stamp,Amount,LockedText) VALUES('first','2026-12-31 13:15:00',10000,'locked'),('second','2027-01-02 07:30:05',25000,'other')"));q.finish();
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
RecordSource ="PasteRows"
Begin Section
Begin TextBox
Name ="Note"
ControlSource ="Note"
ColumnOrder =1
ColumnWidth =1500
End
Begin TextBox
Name ="Stamp"
ControlSource ="Stamp"
Format ="General Date"
ColumnOrder =2
ColumnWidth =2400
End
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
ColumnOrder =3
ColumnWidth =1200
End
Begin TextBox
Name ="LockedText"
ControlSource ="LockedText"
Locked =NotDefault
ColumnOrder =4
ColumnWidth =1500
End
End
End
)FORM";
    const QByteArray code="Public Sub PasteRange()\nDoCmd.RunCommand acCmdPaste\nEnd Sub\n";
    AccessFormPreview preview("Paste current record rectangle",source,code,db);preview.resize(900,600);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);auto* grid=preview.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&grid->model()->columnCount()==4);
    const auto physical=[&]{
        QVector<QVariantList> rows;assert(q.exec("SELECT Note,Stamp,Amount,LockedText FROM PasteRows ORDER BY ID"));
        while(q.next())rows.append(QVariantList{q.value(0),q.value(1),q.value(2),q.value(3)});q.finish();return rows;
    };
    const auto baseline=physical();assert(baseline.size()==2);
    const auto select=[&](int width) {
        grid->setCurrentIndex(grid->model()->index(0,0));grid->setFocus();QApplication::processEvents();
        QTest::keyClick(grid,Qt::Key_F8);
        for(int i=1;i<width;++i)QTest::keyClick(grid,Qt::Key_Right);
        assert(root->member("SelTop",{}).asNumber()==1&&root->member("SelHeight",{}).asNumber()==1&&root->member("SelWidth",{}).asNumber()==width);
    };
    const auto paste=[&](const QString& text){QApplication::clipboard()->setText(text);QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();};
    select(2);root->assign("SelWidth",VbaValue::integer(1));assert(root->member("SelWidth",{}).asNumber()==1);
    paste("single draft");assert(preview.hasUnsavedChanges()&&root->item("Note").asText()=="single draft"&&physical()==baseline);
    QTest::keyClick(grid,Qt::Key_Escape);QApplication::processEvents();assert(!preview.hasUnsavedChanges()&&physical()==baseline);
    select(3);QApplication::clipboard()->setText("new note\t30.12.2026 14:25:36\t7,5");
    std::vector<VbaValue> noArgs;const auto pasteResult=preview.executeProcedure("PasteRange",noArgs);
    assert(pasteResult.status==VbaExecutionStatus::Completed);
    assert(preview.hasUnsavedChanges()&&root->item("Note").asText()=="new note"&&root->item("Stamp").kind==VbaValue::Kind::Date&&root->item("Amount").kind==VbaValue::Kind::Currency&&root->item("Amount").currencyUnits==75000&&physical()==baseline);
    QTest::keyClick(grid,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
    const auto changed=physical();assert(!preview.hasUnsavedChanges()&&changed.size()==2&&changed[0][0].toString()=="new note"&&changed[0][1].toString()=="2026-12-30 14:25:36"&&changed[0][2].toLongLong()==75000&&changed[0][3]==baseline[0][3]&&changed[1]==baseline[1]);
    select(3);paste("must undo\t31.02.2027\t9,5");assert(!preview.hasUnsavedChanges()&&root->item("Note").asText()=="new note"&&physical()==changed);
    QTest::keyClick(grid,Qt::Key_Escape);
    select(4);paste("no\t30.12.2026 14:25:36\t8,5\tchange locked");assert(!preview.hasUnsavedChanges()&&physical()==changed);
    QTest::keyClick(grid,Qt::Key_Escape);
    select(3);QApplication::clipboard()->setText("too few\t7,5");
    const auto rejected=preview.executeProcedure("PasteRange",noArgs);
    assert(rejected.status!=VbaExecutionStatus::Completed&&rejected.errorNumber==13&&!preview.hasUnsavedChanges()&&physical()==changed);
    QTest::keyClick(grid,Qt::Key_Escape);
    select(3);paste("must not change\t\t7,5");assert(!preview.hasUnsavedChanges()&&physical()==changed);
    QTest::keyClick(grid,Qt::Key_Escape);
    select(3);paste("first\t31.12.2026 13:15:00\t1,0");
    assert(preview.hasUnsavedChanges()&&physical()==changed);
    QTest::keyClick(grid,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();assert(!preview.hasUnsavedChanges()&&physical()==baseline);
    // Ordinary selected field and real F2 editor use the same VBA
    // command, without requiring an explicit selected rectangle.
    grid->setCurrentIndex(grid->model()->index(0,0));grid->setFocus();QApplication::processEvents();
    QApplication::clipboard()->setText("vba field");
    assert(preview.executeProcedure("PasteRange",noArgs).status==VbaExecutionStatus::Completed&&preview.hasUnsavedChanges()&&root->item("Note").asText()=="vba field"&&physical()==baseline);
    QTest::keyClick(grid,Qt::Key_Escape);QApplication::processEvents();assert(!preview.hasUnsavedChanges()&&physical()==baseline);
    QTest::keyClick(grid,Qt::Key_F2);QApplication::processEvents();auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor));
    editor->selectAll();QApplication::clipboard()->setText("vba editor");
    assert(preview.executeProcedure("PasteRange",noArgs).status==VbaExecutionStatus::Completed&&editor->text()=="vba editor");
    QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();assert(preview.hasUnsavedChanges()&&root->item("Note").asText()=="vba editor"&&physical()==baseline);
    QTest::keyClick(grid,Qt::Key_Escape);QApplication::processEvents();assert(!preview.hasUnsavedChanges()&&physical()==baseline);
    assert(preview.close());QLocale::setDefault(previousLocale);
}

void testNativeMultiColumnHeaderMove() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-multi-column-header-move");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE HeaderRows(ID INTEGER PRIMARY KEY AUTOINCREMENT,A TEXT,B TEXT,C TEXT,D TEXT)"));
    assert(q.exec("INSERT INTO HeaderRows(A,B,C,D) VALUES('a1','b1','c1','d1'),('a2','b2','c2','d2')"));q.finish();
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
RecordSource ="HeaderRows"
Begin Section
Begin TextBox
Name ="A"
ControlSource ="A"
ColumnOrder =1
ColumnWidth =900
End
Begin TextBox
Name ="B"
ControlSource ="B"
ColumnOrder =2
ColumnWidth =1050
End
Begin TextBox
Name ="C"
ControlSource ="C"
ColumnOrder =3
ColumnWidth =1200
End
Begin TextBox
Name ="D"
ControlSource ="D"
ColumnOrder =4
ColumnWidth =1350
End
End
End
)FORM";
    AccessFormPreview preview("Move selected columns",source,{},db);preview.resize(900,600);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);auto* grid=preview.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&grid->model()->columnCount()==4);
    auto* header=grid->horizontalHeader();auto* surface=header->viewport();
    const auto names=[&] {QStringList result;for(int n=0;n<grid->model()->columnCount();++n)result.append(grid->model()->headerData(n,Qt::Horizontal,Qt::UserRole).toString());return result;};
    const auto point=[&](int n,int fraction){return QPoint(header->sectionViewportPosition(n)+header->sectionSize(n)*fraction/4,surface->height()/2);};
    const auto press=[&](int n){QTest::mousePress(surface,Qt::LeftButton,Qt::NoModifier,point(n,2));};
    const auto move=[&](const QPoint& where){QMouseEvent e(QEvent::MouseMove,QPointF(where),QPointF(surface->mapToGlobal(where)),Qt::NoButton,Qt::LeftButton,Qt::NoModifier);QApplication::sendEvent(surface,&e);};
    const auto release=[&](const QPoint& where){QTest::mouseRelease(surface,Qt::LeftButton,Qt::NoModifier,where);QApplication::processEvents();};
    const QStringList initial{"A","B","C","D"};assert(names()==initial&&header->sectionsMovable());
    const auto original=[&]{assert(q.exec("SELECT A,B,C,D FROM HeaderRows ORDER BY ID"));for(int i=1;i<=2;++i){assert(q.next());for(int c=0;c<4;++c)assert(q.value(c).toString()==QString(QChar('a'+c))+QString::number(i));}assert(!q.next());q.finish();};
    grid->setCurrentIndex(grid->model()->index(1,0));grid->setFocus();QApplication::processEvents();
    press(1);move(point(2,2));release(point(2,2));
    assert(root->member("SelLeft",{}).asNumber()==2&&root->member("SelWidth",{}).asNumber()==2&&root->member("SelHeight",{}).asNumber()==2);
    press(2);move(point(1,2));release(point(1,2));assert(names()==initial&&root->member("SelWidth",{}).asNumber()==2); // drop inside selected block
    press(2);move(point(3,3));assert(names()==initial);
    auto* guide=surface->findChild<QWidget*>("access-form-column-move-guide");assert(guide&&guide->isVisible());
    release(point(3,3));assert(!guide->isVisible());
    const QStringList moved{"A","D","B","C"};
    assert(names()==moved&&root->member("CurrentRecord",{}).asNumber()==2&&!preview.hasUnsavedChanges());
    assert(grid->columnWidth(0)==60&&grid->columnWidth(1)==90&&grid->columnWidth(2)==70&&grid->columnWidth(3)==80);
    for(int i=0;i<moved.size();++i)assert(root->objectMember(moved[i].toStdString(),{}).object->member("ColumnOrder",{}).asNumber()==i+1);
    original();
    // Select the relocated block and drag it to the left half of D.
    QTest::keyClick(grid,Qt::Key_Escape);
    press(2);move(point(3,2));release(point(3,2));assert(root->member("SelWidth",{}).asNumber()==2);
    press(2);move(point(1,1));release(point(1,1));
    assert(names()==initial&&root->member("CurrentRecord",{}).asNumber()==2&&!preview.hasUnsavedChanges());
    // First press in the field-selection edge, then drag across
    // adjacent stored cells (not through the row/column selectors).
    QTest::keyClick(grid,Qt::Key_Escape);
    auto* cells=grid->viewport();
    const auto cellPoint=[&](int row,int column,bool edge){const auto rect=grid->visualRect(grid->model()->index(row,column));return QPoint(edge?rect.left()+2:rect.center().x(),rect.center().y());};
    QTest::mousePress(cells,Qt::LeftButton,Qt::NoModifier,cellPoint(0,1,true));
    const auto dragCell=[&](int row,int column){const auto where=cellPoint(row,column,false);QMouseEvent e(QEvent::MouseMove,QPointF(where),QPointF(cells->mapToGlobal(where)),Qt::NoButton,Qt::LeftButton,Qt::NoModifier);QApplication::sendEvent(cells,&e);};
    dragCell(1,2);
    assert(root->member("SelTop",{}).asNumber()==1&&root->member("SelLeft",{}).asNumber()==2&&root->member("SelHeight",{}).asNumber()==2&&root->member("SelWidth",{}).asNumber()==2);
    assert(root->member("CurrentRecord",{}).asNumber()==1&&grid->selectionModel()->selectedIndexes().size()==4);
    dragCell(2,2);assert(root->member("SelHeight",{}).asNumber()==2&&!grid->selectionModel()->isSelected(grid->model()->index(2,2)));
    dragCell(0,1);assert(root->member("SelHeight",{}).asNumber()==1&&root->member("SelWidth",{}).asNumber()==1);
    dragCell(1,2);QTest::mouseRelease(cells,Qt::LeftButton,Qt::NoModifier,cellPoint(1,2,false));QApplication::processEvents();
    QTest::keyClick(grid,Qt::Key_C,Qt::ControlModifier);assert(QApplication::clipboard()->text()=="b1\tc1\r\nb2\tc2");
    assert(!QApplication::clipboard()->mimeData()->hasFormat(nativeRecordMime)&&!preview.hasUnsavedChanges());
    QTest::keyClick(grid,Qt::Key_Escape);assert(root->member("SelHeight",{}).asNumber()==0);
    grid->setCurrentIndex(grid->model()->index(1,0));QApplication::processEvents();
    const auto d=root->objectMember("D",{}).object;d->assign("ColumnHidden",VbaValue::logical(true));QApplication::processEvents();
    assert((names()==QStringList{"A","B","C"})&&!header->sectionsMovable());
    press(1);move(point(2,2));release(point(2,2));assert(root->member("SelWidth",{}).asNumber()==2);
    press(1);move(point(0,1));release(point(0,1));
    assert((names()==QStringList{"A","B","C"})&&root->member("CurrentRecord",{}).asNumber()==2&&!preview.hasUnsavedChanges());
    d->assign("ColumnHidden",VbaValue::logical(false));QApplication::processEvents();
    assert(names()==initial&&header->sectionsMovable());
    original();assert(preview.close());
}

void testNativeTypedFormRangeClipboard() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-typed-form-range-clipboard");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);
    assert(q.exec("CREATE TABLE CopySource(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Amount CURRENCY_TICKS, Internal TEXT)"));
    assert(q.exec("INSERT INTO CopySource VALUES(1,'',12345,'source secret'),(2,NULL,-25000,'source other')"));
    assert(q.exec("CREATE TABLE CopyDestination(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Amount CURRENCY_TICKS, Internal TEXT DEFAULT 'dest default')"));q.finish();
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
RecordSource ="CopySource"
Begin Section
Begin TextBox
Name ="Note"
ControlSource ="Note"
ColumnOrder =1
ColumnWidth =1800
End
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
ColumnOrder =2
ColumnWidth =1200
End
End
End
)FORM";
    AccessFormPreview original("Copy source",source,{},db);original.show();QApplication::setActiveWindow(&original);QApplication::processEvents();
    auto root=makePreviewFormObject(original);auto* grid=original.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&grid->model()->columnCount()==2);
    grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,0));QApplication::processEvents();
    // Select a visible column on the same editable source, not a row.
    grid->setCurrentIndex(grid->model()->index(1,1));QApplication::processEvents();
    assert(root->member("CurrentRecord",{}).asNumber()==2);
    auto* columnHeader=grid->horizontalHeader();
    auto* columnViewport=columnHeader->viewport();
    const auto columnPoint=[&](int column){return QPoint(columnHeader->sectionViewportPosition(column)+columnHeader->sectionSize(column)/2,columnViewport->height()/2);};
    const int priorWidth=columnHeader->sectionSize(1);
    grid->setCurrentIndex(grid->model()->index(1,0));QApplication::processEvents();
    // Click a header interior without moving/resizing the header.
    QTest::mouseClick(columnViewport,Qt::LeftButton,Qt::NoModifier,columnPoint(1));QApplication::processEvents();
    assert(root->member("SelTop",{}).asNumber()==1&&root->member("SelLeft",{}).asNumber()==2&&root->member("SelHeight",{}).asNumber()==2&&root->member("SelWidth",{}).asNumber()==1);
    assert(columnHeader->sectionSize(1)==priorWidth&&columnHeader->visualIndex(1)==1&&grid->currentIndex().column()==1&&root->member("CurrentRecord",{}).asNumber()==2&&!original.hasUnsavedChanges());
    QTest::keyClick(grid,Qt::Key_C,Qt::ControlModifier);
    QStringList clickedFields;const auto clickedRows=nativeGridDecodeBlock(QApplication::clipboard()->mimeData()->data(nativeGridMime),&clickedFields);
    assert(clickedFields==QStringList{"Amount"}&&clickedRows.size()==2&&clickedRows[0][0].value<NativeGridCurrency>().units==12345);
    QTest::keyClick(grid,Qt::Key_Escape);assert(root->member("SelHeight",{}).asNumber()==0);
    // Access selects adjacent columns on the first drag, rather than
    // moving an unselected heading on that first press.
    QTest::mousePress(columnViewport,Qt::LeftButton,Qt::NoModifier,columnPoint(0));
    const auto dragTo=[&](int column){const auto point=columnPoint(column);QMouseEvent motion(QEvent::MouseMove,QPointF(point),QPointF(columnViewport->mapToGlobal(point)),Qt::NoButton,Qt::LeftButton,Qt::NoModifier);QApplication::sendEvent(columnViewport,&motion);};
    dragTo(1);assert(root->member("SelTop",{}).asNumber()==1&&root->member("SelLeft",{}).asNumber()==1&&root->member("SelWidth",{}).asNumber()==2&&root->member("SelHeight",{}).asNumber()==2);
    assert(columnHeader->visualIndex(0)==0&&columnHeader->visualIndex(1)==1&&root->member("CurrentRecord",{}).asNumber()==2);
    dragTo(0);assert(root->member("SelWidth",{}).asNumber()==1);
    dragTo(1);QTest::mouseRelease(columnViewport,Qt::LeftButton,Qt::NoModifier,columnPoint(1));QApplication::processEvents();
    assert(root->member("SelWidth",{}).asNumber()==2&&grid->selectionModel()->selectedIndexes().size()==4);
    QTest::keyClick(grid,Qt::Key_C,Qt::ControlModifier);QStringList dragFields;const auto dragRows=nativeGridDecodeBlock(QApplication::clipboard()->mimeData()->data(nativeGridMime),&dragFields);
    assert((dragFields==QStringList{"Note","Amount"})&&dragRows.size()==2&&!dragRows[0][0].isNull()&&dragRows[1][0].isNull()&&dragRows[1][1].value<NativeGridCurrency>().units==-25000);
    // The existing one-column layout mover must not accidentally
    // reorder one member of a selected multi-column block.
    QTest::mousePress(columnViewport,Qt::LeftButton,Qt::NoModifier,columnPoint(1));dragTo(0);
    QTest::mouseRelease(columnViewport,Qt::LeftButton,Qt::NoModifier,columnPoint(0));QApplication::processEvents();
    assert(columnHeader->visualIndex(0)==0&&columnHeader->visualIndex(1)==1&&root->member("SelWidth",{}).asNumber()==2);
    QTest::keyClick(grid,Qt::Key_Escape);
    const auto origin=columnPoint(1);
    // A first selection drag that returns to the start selects just
    // that original column; it must not reorder the stored layout.
    QTest::mousePress(columnViewport,Qt::LeftButton,Qt::NoModifier,origin);
    const auto moved=origin+QPoint(QApplication::startDragDistance()+1,0);
    for(const auto point:{moved,origin}) {
        QMouseEvent motion(QEvent::MouseMove,QPointF(point),QPointF(columnViewport->mapToGlobal(point)),Qt::NoButton,Qt::LeftButton,Qt::NoModifier);
        QApplication::sendEvent(columnViewport,&motion);
    }
    QTest::mouseRelease(columnViewport,Qt::LeftButton,Qt::NoModifier,origin);QApplication::processEvents();
    assert(root->member("SelHeight",{}).asNumber()==2&&root->member("SelWidth",{}).asNumber()==1&&columnHeader->sectionSize(1)==priorWidth&&columnHeader->visualIndex(1)==1);
    QTest::keyClick(grid,Qt::Key_Escape);
    const auto grip=QPoint(columnHeader->sectionViewportPosition(1)+priorWidth-1,origin.y());
    QTest::mouseClick(columnViewport,Qt::LeftButton,Qt::NoModifier,grip);QApplication::processEvents();
    assert(root->member("SelHeight",{}).asNumber()==0&&columnHeader->sectionSize(1)==priorWidth);
    {
        auto snapshotSource=source;snapshotSource.replace("DefaultView =2\n","DefaultView =2\nRecordsetType =2\nAllowEdits =NotDefault\nAllowAdditions =NotDefault\nAllowDeletions =NotDefault\n");
        AccessFormPreview frozen("Readonly header copy",snapshotSource,{},db);frozen.show();QApplication::setActiveWindow(&frozen);QApplication::processEvents();
        const auto frozenRoot=makePreviewFormObject(frozen);auto* frozenGrid=frozen.findChild<QTableView*>("access-form-datasheet");
        assert(frozenGrid&&frozenGrid->isVisible()&&frozenGrid->model()->rowCount()==2);
        auto* frozenHeader=frozenGrid->horizontalHeader();auto* frozenViewport=frozenHeader->viewport();
        frozenGrid->setCurrentIndex(frozenGrid->model()->index(1,0));QApplication::processEvents();
        QTest::mouseClick(frozenViewport,Qt::LeftButton,Qt::NoModifier,QPoint(frozenHeader->sectionViewportPosition(1)+frozenHeader->sectionSize(1)/2,frozenViewport->height()/2));QApplication::processEvents();
        assert(frozenRoot->member("SelHeight",{}).asNumber()==2&&frozenRoot->member("SelLeft",{}).asNumber()==2&&frozenRoot->member("CurrentRecord",{}).asNumber()==2&&!frozen.hasUnsavedChanges());
        QTest::keyClick(frozenGrid,Qt::Key_C,Qt::ControlModifier);
        assert(QApplication::clipboard()->text().startsWith("Amount\n")&&!QApplication::clipboard()->mimeData()->hasFormat(nativeRecordMime));
        assert(frozen.close());
    }
    QApplication::setActiveWindow(&original);grid->setCurrentIndex(grid->model()->index(1,1));grid->setFocus();QApplication::processEvents();
    QTest::keyClick(grid,Qt::Key_Space,Qt::ControlModifier);
    assert(root->member("SelTop",{}).asNumber()==1&&root->member("SelLeft",{}).asNumber()==2&&root->member("SelHeight",{}).asNumber()==2&&root->member("SelWidth",{}).asNumber()==1);
    assert(grid->selectionModel()->selectedIndexes().size()==2&&root->member("CurrentRecord",{}).asNumber()==2&& !grid->selectionModel()->isSelected(grid->model()->index(2,1)));
    QTest::keyClick(grid,Qt::Key_C,Qt::ControlModifier);
    const auto* columnMime=QApplication::clipboard()->mimeData();assert(columnMime&&columnMime->hasFormat(nativeGridMime)&&!columnMime->hasFormat(nativeRecordMime));
    QStringList copiedColumn;const auto columnRows=nativeGridDecodeBlock(columnMime->data(nativeGridMime),&copiedColumn);
    assert(copiedColumn==QStringList{"Amount"}&&columnRows.size()==2&&columnRows[0][0].value<NativeGridCurrency>().units==12345&&columnRows[1][0].value<NativeGridCurrency>().units==-25000);
    QTest::keyClick(grid,Qt::Key_Left,Qt::ShiftModifier);
    assert(root->member("SelWidth",{}).asNumber()==2&&grid->selectionModel()->selectedIndexes().size()==4);
    QTest::keyClick(grid,Qt::Key_C,Qt::ControlModifier);
    QStringList expandedColumns;const auto expandedRows=nativeGridDecodeBlock(QApplication::clipboard()->mimeData()->data(nativeGridMime),&expandedColumns);
    assert((expandedColumns==QStringList{"Note","Amount"})&&expandedRows.size()==2&&!expandedRows[0][0].isNull()&&expandedRows[1][0].isNull());
    QTest::keyClick(grid,Qt::Key_Right,Qt::ShiftModifier);assert(root->member("SelWidth",{}).asNumber()==1&&root->member("CurrentRecord",{}).asNumber()==2);
    QTest::keyClick(grid,Qt::Key_Escape);
    assert(root->member("SelHeight",{}).asNumber()==0&&root->member("CurrentRecord",{}).asNumber()==2&&!original.hasUnsavedChanges());
    QTest::keyClick(grid,Qt::Key_Space,Qt::ControlModifier);assert(root->member("SelWidth",{}).asNumber()==1);
    root->assign("AllowDeletions",VbaValue::logical(false));QApplication::processEvents();
    assert(root->member("SelHeight",{}).asNumber()==2&&root->member("SelWidth",{}).asNumber()==1);
    root->assign("AllowDeletions",VbaValue::logical(true));QApplication::processEvents();
    root->assign("AllowEdits",VbaValue::logical(false));QApplication::processEvents();
    assert(root->member("SelHeight",{}).asNumber()==0&&root->member("CurrentRecord",{}).asNumber()==2);
    root->assign("AllowEdits",VbaValue::logical(true));QApplication::processEvents();
    assert(root->member("SelHeight",{}).asNumber()==0&&!original.hasUnsavedChanges());
    grid->setCurrentIndex(grid->model()->index(0,0));QApplication::processEvents();
    // Explicit F8 rectangle is independent of a column or record range.
    QTest::keyClick(grid,Qt::Key_F8);QTest::keyClick(grid,Qt::Key_Right);QTest::keyClick(grid,Qt::Key_Down);QTest::keyClick(grid,Qt::Key_Down);
    assert(root->member("CurrentRecord",{}).asNumber()==1&&root->member("SelWidth",{}).asNumber()==2&&root->member("SelHeight",{}).asNumber()==2);
    assert(grid->selectionModel()->selectedIndexes().size()==4&&!grid->selectionModel()->isSelected(grid->model()->index(2,0))&&!original.hasUnsavedChanges());
    const auto rendered=[&](int row,int column){return grid->model()->data(grid->model()->index(row,column),Qt::DisplayRole).toString();};
    QTest::keyClick(grid,Qt::Key_C,Qt::ControlModifier);
    assert(QApplication::clipboard()->text()==rendered(0,0)+"\t"+rendered(0,1)+"\r\n"+rendered(1,0)+"\t"+rendered(1,1));
    const auto* rectMime=QApplication::clipboard()->mimeData();assert(rectMime->hasFormat(nativeGridMime)&&!rectMime->hasFormat(nativeRecordMime));
    const auto rectPayload=rectMime->data(nativeGridMime);const auto rectText=rectMime->text();
    QStringList rectNames;const auto rectRows=nativeGridDecodeBlock(rectPayload,&rectNames);
    assert((rectNames==QStringList{"Note","Amount"})&&rectRows.size()==2&&!rectRows[0][0].isNull()&&rectRows[0][0].toString().isEmpty()&&rectRows[1][0].isNull()&&rectRows[0][1].value<NativeGridCurrency>().units==12345&&rectRows[1][1].value<NativeGridCurrency>().units==-25000);
    QTest::keyClick(grid,Qt::Key_F8,Qt::ShiftModifier);
    assert(root->member("SelWidth",{}).asNumber()==2&&root->member("SelHeight",{}).asNumber()==1);
    root->assign("SelTop",VbaValue::integer(2));root->assign("SelWidth",VbaValue::integer(1));root->assign("SelLeft",VbaValue::integer(2));
    assert(root->member("SelTop",{}).asNumber()==2&&root->member("SelLeft",{}).asNumber()==2&&root->member("SelWidth",{}).asNumber()==1&&root->member("CurrentRecord",{}).asNumber()==1);
    QTest::keyClick(grid,Qt::Key_C,Qt::ControlModifier);assert(QApplication::clipboard()->text()==rendered(1,1));
    int invalidRange=0;try{root->assign("SelHeight",VbaValue::integer(2));}catch(const VbaRuntimeError& error){invalidRange=error.number;}
    assert(invalidRange==5&&root->member("SelHeight",{}).asNumber()==1&&!original.hasUnsavedChanges());
    root->assign("SelWidth",VbaValue::integer(0));assert(root->member("SelHeight",{}).asNumber()==0);
    QTest::keyClick(grid,Qt::Key_F8);QTest::keyClick(grid,Qt::Key_Right);
    root->assign("AllowEdits",VbaValue::logical(false));QApplication::processEvents();assert(root->member("SelHeight",{}).asNumber()==0);
    root->assign("AllowEdits",VbaValue::logical(true));QApplication::processEvents();assert(root->member("SelHeight",{}).asNumber()==0&&!original.hasUnsavedChanges());
    QTest::keyClick(grid,Qt::Key_A,Qt::ControlModifier);assert(root->member("SelHeight",{}).asNumber()==2);
    QTest::keyClick(grid,Qt::Key_C,Qt::ControlModifier);
    const auto* mime=QApplication::clipboard()->mimeData();assert(mime&&mime->hasFormat(nativeGridMime)&&!mime->hasFormat(nativeRecordMime));
    QStringList fields;const auto rows=nativeGridDecodeBlock(mime->data(nativeGridMime),&fields);
    assert((fields==QStringList{"Note","Amount"})&&rows.size()==2&&rows[0].size()==2&&rows[1].size()==2);
    assert(!rows[0][0].isNull()&&rows[0][0].toString().isEmpty()&&rows[1][0].isNull());
    assert(rows[0][1].value<NativeGridCurrency>().units==12345&&rows[1][1].value<NativeGridCurrency>().units==-25000);
    auto destSource=source;destSource.replace("CopySource","CopyDestination");
    AccessFormPreview destination("Copy destination",destSource,{},db);destination.show();QApplication::setActiveWindow(&destination);QApplication::processEvents();
    auto commands=makePreviewApplicationObject(destination)->member("DoCmd",{}).object;
    commands->member("RunCommand",{VbaValue::numeric(38)});
    assert(q.exec("SELECT ID,Note,Amount,Internal FROM CopyDestination ORDER BY ID"));
    assert(q.next()&&q.value(0).toInt()==1&&!q.value(1).isNull()&&q.value(1).toString().isEmpty()&&q.value(2).toLongLong()==12345&&q.value(3).toString()=="dest default");
    assert(q.next()&&q.value(0).toInt()==2&&q.value(1).isNull()&&q.value(2).toLongLong()==-25000&&q.value(3).toString()=="dest default"&&!q.next());q.finish();
    assert(q.exec("SELECT count(*) FROM CopySource WHERE (ID=1 AND Note='' AND Amount=12345 AND Internal='source secret') OR (ID=2 AND Note IS NULL AND Amount=-25000 AND Internal='source other')")&&q.next()&&q.value(0).toInt()==2);q.finish();
    assert(destination.close());
    assert(q.exec("CREATE TABLE CopyRectangle(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Amount CURRENCY_TICKS, Internal TEXT DEFAULT 'rect default')"));q.finish();
    auto rectangleSource=source;rectangleSource.replace("CopySource","CopyRectangle");
    AccessFormPreview rectangleDestination("Paste copied rectangle",rectangleSource,{},db);rectangleDestination.show();QApplication::setActiveWindow(&rectangleDestination);QApplication::processEvents();
    auto* rectangleClipboard=new QMimeData;rectangleClipboard->setData(nativeGridMime,rectPayload);rectangleClipboard->setText(rectText);QApplication::clipboard()->setMimeData(rectangleClipboard);
    makePreviewApplicationObject(rectangleDestination)->member("DoCmd",{}).object->member("RunCommand",{VbaValue::numeric(38)});
    assert(q.exec("SELECT ID,Note,Amount,Internal FROM CopyRectangle ORDER BY ID"));
    assert(q.next()&&q.value(0).toInt()==1&&!q.value(1).isNull()&&q.value(1).toString().isEmpty()&&q.value(2).toLongLong()==12345&&q.value(3).toString()=="rect default");
    assert(q.next()&&q.value(0).toInt()==2&&q.value(1).isNull()&&q.value(2).toLongLong()==-25000&&q.value(3).toString()=="rect default"&&!q.next());q.finish();assert(rectangleDestination.close());
    // An omitted required field without a proved default must not be
    // populated from the unrelated hidden source value or silently ignored.
    assert(q.exec("CREATE TABLE CopyRequired(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Amount CURRENCY_TICKS, Internal TEXT NOT NULL)"));q.finish();
    auto requiredSource=source;requiredSource.replace("CopySource","CopyRequired");
    AccessFormPreview required("Copy required",requiredSource,{},db);required.show();QApplication::setActiveWindow(&required);QApplication::processEvents();
    auto requiredCommands=makePreviewApplicationObject(required)->member("DoCmd",{}).object;
    int error=0;try{requiredCommands->member("RunCommand",{VbaValue::numeric(38)});}catch(const VbaRuntimeError& failure){error=failure.number;}
    assert(error==3265&&q.exec("SELECT count(*) FROM CopyRequired")&&q.next()&&q.value(0).toInt()==0);q.finish();assert(required.close());
    // A renamed control still resolves its unique direct physical
    // ControlSource, not the control name or display caption.
    auto aliasSource=source;aliasSource.replace("Name =\"Note\"","Name =\"DisplayedNote\"");
    AccessFormPreview alias("Copy alias",aliasSource,{},db);alias.show();QApplication::setActiveWindow(&alias);QApplication::processEvents();
    auto* aliasGrid=alias.findChild<QTableView*>("access-form-datasheet");assert(aliasGrid&&aliasGrid->isVisible());
    aliasGrid->setFocus();aliasGrid->setCurrentIndex(aliasGrid->model()->index(0,0));QApplication::processEvents();
    QTest::keyClick(aliasGrid,Qt::Key_A,Qt::ControlModifier);assert(makePreviewFormObject(alias)->member("SelHeight",{}).asNumber()==2);

    QTest::keyClick(aliasGrid,Qt::Key_C,Qt::ControlModifier);
    const auto* aliasMime=QApplication::clipboard()->mimeData();
    const bool aliasTyped=aliasMime&&aliasMime->hasFormat(nativeGridMime);
    if(aliasTyped) {
        QStringList aliasFields;const auto aliasRows=nativeGridDecodeBlock(aliasMime->data(nativeGridMime),&aliasFields);
        assert(aliasFields==fields&&aliasRows.size()==2&&!aliasRows[0][0].isNull()&&aliasRows[0][0].toString().isEmpty()&&aliasRows[1][0].isNull()&&aliasRows[0][1].value<NativeGridCurrency>().units==12345&&aliasRows[1][1].value<NativeGridCurrency>().units==-25000&&aliasMime->text().startsWith("Note\tAmount\n"));
    }
    assert(alias.close());
    // Separate actual nullable-destination check using original unaliased
    // native copy so one missing feature cannot mask the other.
    QApplication::setActiveWindow(&original);root->member("Requery",{});QApplication::processEvents();grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,0));QApplication::processEvents();
    QTest::keyClick(grid,Qt::Key_A,Qt::ControlModifier);QTest::keyClick(grid,Qt::Key_C,Qt::ControlModifier);
    assert(QApplication::clipboard()->mimeData()->hasFormat(nativeGridMime));
    assert(q.exec("CREATE TABLE CopyNullable(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Amount CURRENCY_TICKS, Internal TEXT)"));q.finish();
    auto nullableSource=source;nullableSource.replace("CopySource","CopyNullable");
    AccessFormPreview nullable("Copy nullable",nullableSource,{},db);nullable.show();QApplication::setActiveWindow(&nullable);QApplication::processEvents();
    auto nullableCommands=makePreviewApplicationObject(nullable)->member("DoCmd",{}).object;
    error=0;try{nullableCommands->member("RunCommand",{VbaValue::numeric(38)});}catch(const VbaRuntimeError& failure){error=failure.number;}
    const bool nullableCopied=error==0;
    if(nullableCopied) {
        assert(q.exec("SELECT ID,Note,Amount,Internal FROM CopyNullable ORDER BY ID"));
        assert(q.next()&&q.value(0).toInt()==1&&!q.value(1).isNull()&&q.value(1).toString().isEmpty()&&q.value(2).toLongLong()==12345&&q.value(3).isNull());
        assert(q.next()&&q.value(0).toInt()==2&&q.value(1).isNull()&&q.value(2).toLongLong()==-25000&&q.value(3).isNull()&&!q.next());q.finish();
    }
    assert(aliasTyped&&nullableCopied);
    assert(nullable.close()&&original.close());

}

void testNativeDateFormDatasheet() {
    using namespace linaccess;
    const auto previousLocale=QLocale();QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-date-form-datasheet");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE DateEditRows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Stamp DATETIME, Note TEXT DEFAULT 'new')"));
    assert(q.exec("INSERT INTO DateEditRows(ID,Stamp,Note) VALUES(1,'2026-12-31 13:15:00','first'),(2,'2027-01-02 07:30:05','second')"));q.finish();
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
RecordSource ="DateEditRows"
Begin Section
Begin TextBox
Name ="ID"
ControlSource ="ID"
ColumnOrder =1
ColumnWidth =900
End
Begin TextBox
Name ="Stamp"
ControlSource ="Stamp"
Format ="General Date"
ColumnOrder =2
ColumnWidth =2400
End
Begin TextBox
Name ="Note"
ControlSource ="Note"
ColumnOrder =3
ColumnWidth =1800
End
End
End
)FORM";
    AccessFormPreview preview("Native date datasheet",source,{},db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);auto* grid=preview.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&root->member("CurrentView",{}).asNumber()==2);
    auto* model=grid->model();assert(model->rowCount()==3&&model->columnCount()==3&&(model->flags(model->index(0,1))&Qt::ItemIsEditable));
    const auto value=[](const QString& text){return qtFieldValue(text,"DATETIME");};
    const auto display=[&](const QString& text){return QString::fromStdString(formatAccessTableNumber(value(text),"General Date",255).asText());};
    const auto physical=[&](int id){q.prepare("SELECT Stamp FROM DateEditRows WHERE ID=?");q.addBindValue(id);assert(q.exec()&&q.next());const auto result=q.value(0);q.finish();return result;};
    const auto begin=[&](int row){grid->setCurrentIndex(model->index(row,1));grid->setFocus();QApplication::processEvents();QTest::keyClick(grid,Qt::Key_F2);QApplication::processEvents();auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor));return editor;};
    const auto edit=[&](int row,const QString& text){auto* editor=begin(row);editor->selectAll();if(text.isEmpty())QTest::keyClick(editor,Qt::Key_Backspace);else QTest::keyClicks(editor,text);QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();};
    const QString first="2026-12-31 13:15:00",second="2027-01-02 07:30:05",changed="2026-12-30 14:25:36",invalid="2026-02-31 13:01:00";
    assert(model->data(model->index(0,1)).toString()==display(first));
    auto* editor=begin(0);assert(editor->text()==first);QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();assert(!preview.hasUnsavedChanges()&&physical(1).toString()==first);

    grid->setCurrentIndex(model->index(0,1));grid->setFocus();QApplication::processEvents();
    QApplication::clipboard()->setText("30.12.2026 14:25:36");QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();
    assert(preview.hasUnsavedChanges()&&root->item("Stamp").kind==VbaValue::Kind::Date&&root->item("Stamp").number==value(changed).number&&physical(1).toString()==first);
    QTest::keyClick(grid,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
    assert(!preview.hasUnsavedChanges()&&physical(1).toString()==changed);
    edit(0,first);QTest::keyClick(grid,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
    assert(!preview.hasUnsavedChanges()&&physical(1).toString()==first);
    QApplication::clipboard()->setText("31.02.2026");QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();
    assert(preview.hasUnsavedChanges()&&physical(1).toString()==first&&model->data(model->index(0,1),Qt::EditRole).toString()=="31.02.2026");
    QTest::keyClick(grid,Qt::Key_Escape);QApplication::processEvents();assert(!preview.hasUnsavedChanges()&&physical(1).toString()==first);

    QApplication::clipboard()->setText("30.12.2026 24:10:00");QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();
    assert(preview.hasUnsavedChanges()&&physical(1).toString()==first&&model->data(model->index(0,1),Qt::EditRole).toString()=="30.12.2026 24:10:00");
    QTest::keyClick(grid,Qt::Key_Escape);QApplication::processEvents();assert(!preview.hasUnsavedChanges()&&physical(1).toString()==first);
    QLocale::setDefault(QLocale(QLocale::English,QLocale::UnitedStates));
    QApplication::clipboard()->setText("12/30/2026 14:25");QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();
    assert(preview.hasUnsavedChanges()&&root->item("Stamp").kind==VbaValue::Kind::Date&&root->item("Stamp").number==value("2026-12-30 14:25:00").number&&physical(1).toString()==first);
    QTest::keyClick(grid,Qt::Key_Escape);QApplication::processEvents();assert(!preview.hasUnsavedChanges()&&physical(1).toString()==first);
    QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    edit(0,changed);assert(preview.hasUnsavedChanges()&&grid->isVisible()&&root->item("Stamp").kind==VbaValue::Kind::Date&&root->item("Stamp").number==value(changed).number);
    assert(model->data(model->index(0,1)).toString()==display(changed)&&model->data(model->index(0,1),Qt::EditRole).toString()==changed&&physical(1).toString()==first);
    grid->setCurrentIndex(model->index(1,1));QApplication::processEvents();assert(!preview.hasUnsavedChanges()&&physical(1).toString()==changed);
    edit(1,invalid);assert(preview.hasUnsavedChanges()&&grid->isVisible()&&model->data(model->index(1,1),Qt::EditRole).toString()==invalid);
    grid->setCurrentIndex(model->index(0,1));QApplication::processEvents();assert(root->item("ID").asNumber()==2&&preview.hasUnsavedChanges()&&physical(2).toString()==second);
    edit(1,"2026-12-29 08:09:10");root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&model->data(model->index(1,1)).toString()==display(second));
    edit(1,QString());assert(preview.hasUnsavedChanges()&&root->item("Stamp").kind==VbaValue::Kind::Null&&model->data(model->index(1,1)).toString().isEmpty());
    auto* save=preview.findChild<QPushButton*>("access-save-record");QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();assert(!preview.hasUnsavedChanges()&&physical(2).isNull());
    grid->setCurrentIndex(model->index(model->rowCount()-1,1));grid->setFocus();QApplication::processEvents();
    assert(root->member("NewRecord",{}).truthy()&&!preview.hasUnsavedChanges());
    QApplication::clipboard()->setText("31.02.2027");QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();
    assert(preview.hasUnsavedChanges()&&model->data(grid->currentIndex(),Qt::EditRole).toString()=="31.02.2027");
    QTest::keyClick(grid,Qt::Key_Escape);QApplication::processEvents();
    assert(!preview.hasUnsavedChanges()&&root->member("NewRecord",{}).truthy());
    const QString added="2027-01-05 13:12:11";
    QApplication::clipboard()->setText("05.01.2027 13:12:11");QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();
    assert(root->member("NewRecord",{}).truthy()&&preview.hasUnsavedChanges()&&root->item("Stamp").kind==VbaValue::Kind::Date&&root->item("Note").asText()=="new");
    QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();assert(!preview.hasUnsavedChanges()&&physical(3).toString()==added&&model->rowCount()==4);
    // Keep the existing F2/new-record regression independent of paste.
    edit(model->rowCount()-1,added);assert(root->member("NewRecord",{}).truthy()&&preview.hasUnsavedChanges());
    QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();
    assert(!preview.hasUnsavedChanges()&&physical(4).toString()==added&&model->rowCount()==5);
    assert(preview.close());QLocale::setDefault(previousLocale);
}

void testNativePartialQueryDatasheet() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-partial-query-datasheet");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE PartialRows(ID INTEGER PRIMARY KEY AUTOINCREMENT, HiddenNote TEXT DEFAULT 'default', Note TEXT, Stamp DATETIME)"));
    assert(q.exec("INSERT INTO PartialRows(ID,HiddenNote,Note,Stamp) VALUES(1,'untouched','first','2026-12-31 13:15:00')"));q.finish();
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
RecordSource ="SELECT [PartialRows].[ID], [PartialRows].[Note], [PartialRows].[Stamp] FROM [PartialRows]"
Begin Section
Begin TextBox
Name ="ID"
ControlSource ="ID"
ColumnWidth =900
End
Begin TextBox
Name ="Note"
ControlSource ="Note"
ColumnWidth =1800
End
Begin TextBox
Name ="Stamp"
ControlSource ="Stamp"
Format ="General Date"
ColumnWidth =2400
End
End
End
)FORM";
    {
        AccessFormPreview preview("Native partial query",source,{},db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
        const auto root=makePreviewFormObject(preview);
        auto* grid=preview.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());
        auto* model=grid->model();assert(model->rowCount()==2&&model->columnCount()==3);
        assert(!(model->flags(model->index(0,0))&Qt::ItemIsEditable)&&(model->flags(model->index(0,1))&Qt::ItemIsEditable));
        const auto value=[&](int id,int col){q.prepare("SELECT HiddenNote,Note,Stamp FROM PartialRows WHERE ID=?");q.addBindValue(id);assert(q.exec()&&q.next());const auto v=q.value(col);q.finish();return v;};
        assert(model->setData(model->index(0,1),QString("edited"),Qt::EditRole)&&preview.hasUnsavedChanges()&&value(1,1).toString()=="first");
        auto* save=preview.findChild<QPushButton*>("access-save-record");
        QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();
        assert(!preview.hasUnsavedChanges()&&value(1,0).toString()=="untouched"&&value(1,1).toString()=="edited");
        grid->setCurrentIndex(model->index(1,1));QApplication::processEvents();assert(root->member("NewRecord",{}).truthy());
        assert(model->setData(model->index(1,1),QString("new"),Qt::EditRole));
        QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();
        assert(!preview.hasUnsavedChanges()&&value(2,0).toString()=="default"&&value(2,1).toString()=="new");
        root->assign("AllowAdditions",VbaValue::logical(false));assert(model->rowCount()==2);
        root->assign("AllowAdditions",VbaValue::logical(true));assert(model->rowCount()==3);
        root->assign("AllowEdits",VbaValue::logical(false));assert(!(model->flags(model->index(0,1))&Qt::ItemIsEditable));
        root->assign("AllowEdits",VbaValue::logical(true));assert(model->flags(model->index(0,1))&Qt::ItemIsEditable);
        root->assign("RecordsetType",VbaValue::integer(2));assert(grid->isVisible()&&model->rowCount()==2&&!(model->flags(model->index(0,1))&Qt::ItemIsEditable));
        root->assign("RecordsetType",VbaValue::integer(0));assert(grid->isVisible()&&model->rowCount()==3&&(model->flags(model->index(0,1))&Qt::ItemIsEditable));
        assert(preview.close());
    }
    const auto refuse=[&](QByteArray candidate){
        AccessFormPreview preview("Unproven partial query",candidate,{},db);preview.show();QApplication::processEvents();
        assert(!preview.property("la_form_datasheet_editable").toBool());assert(preview.close());
    };
    auto filtered=source;filtered.replace("FROM [PartialRows]\"","FROM [PartialRows] WHERE [PartialRows].[ID]>0\"");refuse(filtered);
    auto aliased=source;aliased.replace("[PartialRows].[Note],","[PartialRows].[Note] AS OtherNote,");aliased.replace("ControlSource =\"Note\"","ControlSource =\"OtherNote\"");refuse(aliased);
    assert(q.exec("CREATE TABLE RequiredRows(ID INTEGER PRIMARY KEY AUTOINCREMENT, HiddenNote TEXT NOT NULL, Note TEXT, Stamp DATETIME)"));q.finish();
    auto required=source;required.replace("PartialRows","RequiredRows");refuse(required);
    assert(q.exec("CREATE TABLE NoRowidRows(ID INTEGER PRIMARY KEY, HiddenNote TEXT, Note TEXT, Stamp DATETIME) WITHOUT ROWID"));q.finish();
    auto withoutRowid=source;withoutRowid.replace("PartialRows","NoRowidRows");refuse(withoutRowid);
    assert(q.exec("CREATE TEMP TABLE PartialRows(ID INTEGER PRIMARY KEY, HiddenNote TEXT, Note TEXT, Stamp DATETIME)"));q.finish();
    refuse(source);
}

void testNativeAuthoredLimitedQueryDatasheet() {
    using namespace linaccess;
    const auto previousLocale=QLocale();QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("limited-query-datasheet.sqlite");
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-limited-query-datasheet");db.setDatabaseName(path);assert(db.open());
    auto peer=QSqlDatabase::addDatabase("QSQLITE","native-limited-query-datasheet-peer");peer.setDatabaseName(path);assert(peer.open());
    QSqlQuery q(db),other(peer);assert(q.exec("CREATE TABLE sheet_rows(id INTEGER PRIMARY KEY,lookup_id INTEGER,label TEXT,amount CURRENCY_TICKS,secret TEXT)"));
    assert(q.exec("CREATE TABLE sheet_lookup(id INTEGER PRIMARY KEY,enabled INTEGER)"));
    assert(q.exec("INSERT INTO sheet_rows VALUES(1,7,'one',10000,'keep A'),(2,8,'two',20001,'keep B'),(3,9,'outside',30000,'keep C')"));
    assert(q.exec("INSERT INTO sheet_lookup VALUES(7,1),(8,1),(9,0)"));q.finish();
    NativeFormOptions options{true,false,false,false};options.defaultView=2;
    const QJsonArray fields{"Key","Label","Cost"};
    const auto packetFor=[&](const QString& name,const QString& source){return nativeStoredForm(name,QJsonObject{{"table",source},{"fields",fields},{"form_options",options.definition()}},db);};
    const auto verify=[&](int id,const QString& label,qint64 amount,const QString& secret){
        assert(other.prepare("SELECT label,amount,secret FROM sheet_rows WHERE id=?"));other.addBindValue(id);assert(other.exec()&&other.next()&&other.value(0).toString()==label&&other.value(1).toLongLong()==amount&&other.value(2).toString()==secret);other.finish();
    };
    const auto packet=packetFor("Authored joined query datasheet","SELECT t.id AS [Key],t.label AS [Label],t.amount AS [Cost] FROM sheet_rows AS t INNER JOIN sheet_lookup AS u ON t.lookup_id=u.id WHERE u.enabled=1 ORDER BY t.id");
    {
        AccessFormPreview preview(packet.name,packet.layout,packet.code,db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
        auto root=makePreviewFormObject(preview);auto* grid=preview.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&root->member("CurrentView",{}).asNumber()==2);
        auto* model=grid->model();assert(model->rowCount()==2&&model->columnCount()==3&&!root->member("AllowAdditions",{}).truthy()&&!root->member("AllowDeletions",{}).truthy());
        assert(!(model->flags(model->index(0,0))&Qt::ItemIsEditable)&&(model->flags(model->index(0,1))&Qt::ItemIsEditable)&&(model->flags(model->index(0,2))&Qt::ItemIsEditable));
        const auto edit=[&](int row,int column,const QString& value){
            grid->setCurrentIndex(model->index(row,column));grid->setFocus();QApplication::processEvents();
            QTest::keyClick(grid,Qt::Key_F2);QApplication::processEvents();auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor));editor->selectAll();QTest::keyClicks(editor,value);QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();
        };
        assert(!model->setData(model->index(0,0),"123",Qt::EditRole));
        edit(0,1,"grid joined");assert(preview.hasUnsavedChanges()&&grid->isVisible());verify(1,"one",10000,"keep A");
        grid->setCurrentIndex(model->index(1,1));QApplication::processEvents();assert(!preview.hasUnsavedChanges()&&root->item("Key").asNumber()==2);verify(1,"grid joined",10000,"keep A");
        edit(1,2,"900719925474,0993");assert(preview.hasUnsavedChanges());root->assign("Dirty",VbaValue::logical(false));verify(2,"two",9007199254740993LL,"keep B");
        edit(0,1,"stale lookup");assert(preview.hasUnsavedChanges());assert(other.exec("UPDATE sheet_lookup SET enabled=0 WHERE id=7"));other.finish();
        bool rejected=false;try{root->assign("Dirty",VbaValue::logical(false));}catch(const VbaRuntimeError& error){rejected=error.number==2501;}assert(rejected&&preview.hasUnsavedChanges());verify(1,"grid joined",10000,"keep A");
        root->member("Undo",{});root->member("Requery",{});assert(grid->isVisible()&&model->rowCount()==1&&root->item("Key").asNumber()==2);assert(preview.close());
    }
    const QString parameterized="PARAMETERS floor Currency; SELECT id AS [Key],label AS [Label],amount AS [Cost] FROM sheet_rows WHERE amount>=floor ORDER BY id";
    const auto parameterPacket=packetFor("Authored parameter query datasheet",parameterized);const auto plan=compileAccessQuery(parameterized);
    NativeDocumentParameters params{plan.source,{{"floor",QStringLiteral("900719925474.0993")}}};
    {
        AccessFormPreview preview(parameterPacket.name,parameterPacket.layout,parameterPacket.code,db,nullptr,false,{}, {},0,-1,{},params);
        preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();auto root=makePreviewFormObject(preview);
        auto* grid=preview.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&root->member("CurrentView",{}).asNumber()==2);
        auto* model=grid->model();assert(model->rowCount()==1&&root->item("Key").asNumber()==2&&(model->flags(model->index(0,1))&Qt::ItemIsEditable));
        assert(model->setData(model->index(0,1),QString("parameter grid"),Qt::EditRole));root->assign("Dirty",VbaValue::logical(false));
        verify(2,"parameter grid",9007199254740993LL,"keep B");assert(preview.close());
    }
    verify(1,"grid joined",10000,"keep A");verify(3,"outside",30000,"keep C");assert(other.exec("SELECT COUNT(*) FROM sheet_rows")&&other.next()&&other.value(0).toInt()==3);other.finish();
    peer.close();db.close();QLocale::setDefault(previousLocale);
}
void testNativeNumericFormDatasheet() {
    using namespace linaccess;
    const auto previousLocale=QLocale();QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-numeric-form-datasheet");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE NumericEditRows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Tiny INTEGER1, Small INTEGER2, Big INTEGER4, Price CURRENCY_TICKS, HiddenNote TEXT DEFAULT 'keep')"));
    assert(q.exec("INSERT INTO NumericEditRows(ID,Tiny,Small,Big,Price,HiddenNote) VALUES(1,2,-3,4,123456,'untouched'),(2,5,6,7,-98765,'second')"));q.finish();
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
RecordSource ="NumericEditRows"
Begin Section
Begin TextBox
Name ="ID"
ControlSource ="ID"
ColumnOrder =1
ColumnWidth =900
End
Begin TextBox
Name ="Tiny"
ControlSource ="Tiny"
ColumnOrder =2
ColumnWidth =900
End
Begin TextBox
Name ="Small"
ControlSource ="Small"
ColumnOrder =3
ColumnWidth =1200
Format ="Fixed"
End
Begin TextBox
Name ="Big"
ControlSource ="Big"
ColumnOrder =4
ColumnWidth =1500
Format ="General Number"
End
Begin TextBox
Name ="Price"
ControlSource ="Price"
ColumnOrder =5
ColumnWidth =2400
Format ="Currency"
End
End
End
)FORM";
    const auto row=[&](int id){q.prepare("SELECT Tiny,Small,Big,Price,HiddenNote FROM NumericEditRows WHERE ID=?");q.addBindValue(id);assert(q.exec()&&q.next());QVariantList v;for(int i=0;i<5;++i)v.append(q.value(i));assert(!q.next());q.finish();return v;};
    const auto amountText=[](qlonglong ticks){return QString::fromStdString(VbaValue::currency(ticks).asText());};
    const auto amountDisplay=[](qlonglong ticks){return QString::fromStdString(formatAccessTableNumber(VbaValue::currency(ticks),"Currency",255).asText());};
    {
        AccessFormPreview preview("Native numeric datasheet",source,{},db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
        const auto root=makePreviewFormObject(preview);
        auto* grid=preview.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());
        auto* model=grid->model();assert(model->rowCount()==3&&model->columnCount()==5);
        assert(!(model->flags(model->index(0,0))&Qt::ItemIsEditable));for(int c=1;c<5;++c)assert(model->flags(model->index(0,c))&Qt::ItemIsEditable);
        const auto original=row(1);
        assert(model->data(model->index(0,4),Qt::EditRole).toString()==amountText(123456)&&model->data(model->index(0,4)).toString()==amountDisplay(123456));

        grid->setCurrentIndex(model->index(0,4));grid->setFocus();QApplication::processEvents();
        QApplication::clipboard()->setText("7,5000");QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();
        assert(preview.hasUnsavedChanges()&&root->item("Price").currencyUnits==75000&&row(1)==original);
        QTest::keyClick(grid,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
        assert(!preview.hasUnsavedChanges()&&row(1)[3].toLongLong()==75000);
        QApplication::clipboard()->setText("12,3456");QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);
        QTest::keyClick(grid,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
        assert(!preview.hasUnsavedChanges()&&row(1)==original);
        QApplication::clipboard()->setText("not-a-price");QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();
        assert(preview.hasUnsavedChanges()&&row(1)==original&&model->data(model->index(0,4),Qt::EditRole).toString()=="not-a-price");
        QApplication::clipboard()->setText("9,2500");QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();
        assert(preview.hasUnsavedChanges()&&root->item("Price").currencyUnits==92500&&row(1)==original);
        QTest::keyClick(grid,Qt::Key_Escape);QApplication::processEvents();assert(!preview.hasUnsavedChanges()&&row(1)==original);
        grid->setCurrentIndex(model->index(0,1));grid->setFocus();QApplication::processEvents();
        QApplication::clipboard()->setText("256");QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();
        assert(preview.hasUnsavedChanges()&&row(1)==original&&model->data(model->index(0,1),Qt::EditRole).toString()=="256");
        QTest::keyClick(grid,Qt::Key_Escape);QApplication::processEvents();assert(!preview.hasUnsavedChanges()&&row(1)==original);
        const auto begin=[&](int r,int c){grid->setCurrentIndex(model->index(r,c));grid->setFocus();QApplication::processEvents();QTest::keyClick(grid,Qt::Key_F2);QApplication::processEvents();auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor));return editor;};
        auto* editor=begin(0,4);assert(editor->text()==amountText(123456));QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();assert(!preview.hasUnsavedChanges()&&row(1)==original);
        editor=begin(0,4);editor->selectAll();QTest::keyClicks(editor,"-12,34565");QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();
        assert(preview.hasUnsavedChanges()&&row(1)==original&&root->item("Price").currencyUnits==-123456&&model->data(model->index(0,4)).toString()==amountDisplay(-123456)&&model->data(model->index(0,4),Qt::EditRole).toString()==amountText(-123456));
        const auto edit=[&](int r,int c,const QString& text){grid->setCurrentIndex(model->index(r,c));QApplication::processEvents();return model->setData(model->index(r,c),text,Qt::EditRole);};
        assert(edit(0,1,"255")&&edit(0,2,"-32768")&&edit(0,3,"2147483647"));
        assert(root->item("Tiny").asNumber()==255&&root->item("Small").asNumber()==-32768&&root->item("Big").asNumber()==2147483647&&row(1)==original);
        auto* save=preview.findChild<QPushButton*>("access-save-record");assert(save);
        assert(!edit(0,1,"256")&&preview.hasUnsavedChanges()&&grid->isVisible()&&model->data(model->index(0,1),Qt::EditRole).toString()=="256");
        grid->setCurrentIndex(model->index(1,2));QApplication::processEvents();assert(root->item("ID").asNumber()==1&&row(1)==original);
        assert(edit(0,1,"254"));QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();
        auto stored=row(1);assert(!preview.hasUnsavedChanges()&&stored[0].toInt()==254&&stored[1].toInt()==-32768&&stored[2].toLongLong()==2147483647&&stored[3].toLongLong()==-123456&&stored[4].toString()=="untouched");
        assert(!edit(1,2,"-32769")&&model->data(model->index(1,2),Qt::EditRole).toString()=="-32769");root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&row(2)[1].toInt()==6);
        assert(!edit(1,3,"2147483648")&&model->data(model->index(1,3),Qt::EditRole).toString()=="2147483648");root->member("Undo",{});assert(!preview.hasUnsavedChanges());
        assert(!edit(1,4,"not-a-price")&&grid->isVisible());root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&row(2)[3].toLongLong()==-98765);
        assert(edit(1,4,QString())&&root->item("Price").kind==VbaValue::Kind::Null);
        QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();assert(!preview.hasUnsavedChanges()&&row(2)[3].isNull());
        assert(edit(model->rowCount()-1,1,"0")&&edit(model->rowCount()-1,2,"32767")&&edit(model->rowCount()-1,3,"-2147483648"));
        assert(edit(model->rowCount()-1,4,"922337203685477.5807")&&root->member("NewRecord",{}).truthy());
        QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();
        const auto added=row(3);assert(!preview.hasUnsavedChanges()&&added[0].toInt()==0&&added[1].toInt()==32767&&added[2].toLongLong()==-2147483648LL&&added[3].toLongLong()==std::numeric_limits<qlonglong>::max()&&added[4].toString()=="keep");
        assert(preview.close());
    }
    {
        auto partial=source;partial.replace("RecordSource =\"NumericEditRows\"","RecordSource =\"SELECT ID,Tiny,Small,Big,Price FROM NumericEditRows\"");
        AccessFormPreview preview("Native partial numeric datasheet",partial,{},db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
        auto* grid=preview.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&grid->model()->rowCount()==4);
        auto* model=grid->model();grid->setCurrentIndex(model->index(2,4));QApplication::processEvents();
        assert(model->data(model->index(2,4),Qt::EditRole).toString()==amountText(std::numeric_limits<qlonglong>::max()));
        assert(!model->setData(model->index(2,4),QString("922337203685477.5808"),Qt::EditRole)&&preview.hasUnsavedChanges());
        assert(row(3)[3].toLongLong()==std::numeric_limits<qlonglong>::max());
        assert(model->setData(model->index(2,4),QString("-922337203685477.5808"),Qt::EditRole));
        QTest::mouseClick(preview.findChild<QPushButton*>("access-save-record"),Qt::LeftButton);QApplication::processEvents();
        assert(!preview.hasUnsavedChanges()&&row(3)[3].toLongLong()==std::numeric_limits<qlonglong>::min()&&row(3)[4].toString()=="keep"&&preview.close());
    }
    QLocale::setDefault(previousLocale);
}

void testNativeExactDecimalFormDatasheet() {
    using namespace linaccess;
    const auto previousLocale=QLocale();QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-exact-decimal-datasheet");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE _la_import_log(source_file,kind,name,status,details)"));q.finish();
    const auto schema=parseMdbSchema("CREATE TABLE `ExactRows`\n(\n`ID` INT NOT NULL,\n`Amount` NUMERIC(28,4),\n`Note` VARCHAR(30)\n);\nALTER TABLE `ExactRows` ADD PRIMARY KEY (`ID`);\n");
    importAccessTable(db,"technical-decimal-form","ExactRows",schema,parseCsvDetailed("ID,Amount,Note\n1,9007199254740993.0001,unchanged\n2,-1.25,second\n"));
    assert(q.exec("CREATE TABLE LegacyRows(ID INTEGER PRIMARY KEY, Amount CURRENCY_REAL, Note TEXT)"));
    assert(q.exec("INSERT INTO LegacyRows VALUES(1,12.3456,'unchanged'),(2,-1.25,'second')"));q.finish();
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
RecordSource ="ExactRows"
Begin Section
Begin TextBox
Name ="ID"
ControlSource ="ID"
Locked = NotDefault
ColumnOrder =1
ColumnWidth =900
End
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
ColumnOrder =2
ColumnWidth =4200
Format ="General Number"
End
End
End
)FORM";
    const auto row=[&](const QString& name,int id) {
        assert(q.prepare("SELECT Amount,Note FROM "+name+" WHERE ID=?"));q.addBindValue(id);assert(q.exec()&&q.next());
        const QVariantList result{q.value(0),q.value(1)};assert(!q.next());q.finish();return result;
    };
    for(const bool legacy:{false,true}) {
        const QString table=legacy?"LegacyRows":"ExactRows";auto form=source;form.replace("ExactRows",table.toUtf8());
        const QString type=legacy?"CURRENCY_REAL":"DECIMAL_EXACT";
        const QString initial=legacy?"12.3456":"9007199254740993.0001";
        const QString change=legacy?"-1234.5678":"-999999999999999999999999.9999";
        QString localChange=change;localChange.replace('.',',');
        AccessFormPreview preview("Native exact numeric datasheet "+table,form,{},db);
        preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
        const auto root=makePreviewFormObject(preview);
        auto* grid=preview.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());
        auto* model=grid->model();assert(model->flags(model->index(0,1))&Qt::ItemIsEditable);
        const auto original=row(table,1);
        assert(model->data(model->index(0,1),Qt::EditRole).toString()==initial);
        grid->setCurrentIndex(model->index(0,1));grid->setFocus();QApplication::processEvents();
        QApplication::clipboard()->setText(localChange);QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();
        assert(preview.hasUnsavedChanges()&&root->item("Amount").asText()==change.toStdString()&&row(table,1)==original);
        auto* save=preview.findChild<QPushButton*>("access-save-record");assert(save);
        QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();
        const auto saved=row(table,1);
        assert(!preview.hasUnsavedChanges()&&qtFieldText(saved[0],type)==change&&saved[1]==original[1]);
        assert(saved[0].metaType().id()==(legacy?QMetaType::Double:QMetaType::QByteArray));
        grid->setCurrentIndex(model->index(0,1));grid->setFocus();QApplication::processEvents();
        QTest::keyClick(grid,Qt::Key_F2);QApplication::processEvents();
        auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor)&&editor->text()==change);
        QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();assert(!preview.hasUnsavedChanges()&&row(table,1)==saved);
        const QString invalid=legacy?"549755813888,0000":"1,00001";
        assert(!model->setData(model->index(0,1),invalid,Qt::EditRole)&&preview.hasUnsavedChanges()&&grid->isVisible());
        assert(model->data(model->index(0,1),Qt::EditRole).toString()==invalid&&row(table,1)==saved);
        root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&row(table,1)==saved);
        grid->setCurrentIndex(model->index(1,1));QApplication::processEvents();
        assert(model->setData(model->index(1,1),QString(),Qt::EditRole)&&root->item("Amount").kind==VbaValue::Kind::Null);
        QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();assert(row(table,2)[0].isNull()&&!preview.hasUnsavedChanges());
        assert(preview.close());
    }
    {
        auto partial=source;partial.replace("RecordSource =\"ExactRows\"","RecordSource =\"SELECT ID,Amount FROM ExactRows\"");
        AccessFormPreview preview("Native partial decimal datasheet",partial,{},db);
        preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
        auto* grid=preview.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());
        auto* model=grid->model();assert(model->flags(model->index(0,1))&Qt::ItemIsEditable);
        grid->setCurrentIndex(model->index(0,1));QApplication::processEvents();
        assert(model->setData(model->index(0,1),QString("9007199254740993,0002"),Qt::EditRole));
        QTest::mouseClick(preview.findChild<QPushButton*>("access-save-record"),Qt::LeftButton);QApplication::processEvents();
        const auto stored=row("ExactRows",1);
        assert(!preview.hasUnsavedChanges()&&qtFieldText(stored[0],"DECIMAL_EXACT")=="9007199254740993.0002"&&stored[1].toString()=="unchanged"&&preview.close());
    }
    {
        assert(q.exec("CREATE TABLE ExactLookup(ID INTEGER4 NOT NULL PRIMARY KEY, Enabled INTEGER4)"));
        assert(q.exec("INSERT INTO ExactLookup VALUES(1,1),(2,0)"));q.finish();
        NativeFormOptions options{true,false,false,false};options.defaultView=2;
        const QJsonArray fields{"Key","Val"};
        for(const bool joined:{false,true}) {
            const QString query=joined?
                "SELECT t.ID AS [Key],t.Amount AS [Val] FROM ExactRows AS t INNER JOIN ExactLookup AS u ON t.ID=u.ID WHERE u.Enabled=1":
                "SELECT ID AS [Key],Amount AS [Val] FROM ExactRows WHERE ID=1";
            const auto packet=nativeStoredForm(joined?"Decimal joined aliases":"Decimal aliases",QJsonObject{{"table",query},{"fields",fields},{"form_options",options.definition()}},db);
            AccessFormPreview preview(packet.name,packet.layout,packet.code,db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
            const auto root=makePreviewFormObject(preview);
            auto* grid=preview.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());
            auto* model=grid->model();assert(model->rowCount()==1&&model->columnCount()==2);
            assert(!(model->flags(model->index(0,0))&Qt::ItemIsEditable)&&(model->flags(model->index(0,1))&Qt::ItemIsEditable));
            const auto prior=row("ExactRows",1),second=row("ExactRows",2);
            const QString changed=joined?"-9007199254740993.0004":"9007199254740993.0003";
            QString regional=changed;regional.replace('.',',');
            grid->setCurrentIndex(model->index(0,1));grid->setFocus();QApplication::processEvents();
            QApplication::clipboard()->setText(regional);QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();
            assert(preview.hasUnsavedChanges()&&root->item("Val").asText()==changed.toStdString()&&row("ExactRows",1)==prior);
            root->assign("Dirty",VbaValue::logical(false));QApplication::processEvents();
            const auto saved=row("ExactRows",1);
            assert(!preview.hasUnsavedChanges()&&qtFieldText(saved[0],"DECIMAL_EXACT")==changed&&saved[1]==prior[1]&&row("ExactRows",2)==second);
            if(joined) {
                assert(model->setData(model->index(0,1),QString("1,2345"),Qt::EditRole));
                assert(q.exec("UPDATE ExactLookup SET Enabled=0 WHERE ID=1"));q.finish();
                bool refused=false;try{root->assign("Dirty",VbaValue::logical(false));}catch(const VbaRuntimeError& error){refused=error.number==2501;}
                assert(refused&&preview.hasUnsavedChanges()&&row("ExactRows",1)==saved);
                root->member("Undo",{});assert(!preview.hasUnsavedChanges());
                root->member("Requery",{});QApplication::processEvents();assert(model->rowCount()==0);
            }
            assert(preview.close());
        }
    }
    // A type declaration alone is not proof of a physical Decimal shape.
    assert(q.exec("CREATE TABLE UnownedRows(ID INTEGER PRIMARY KEY, Amount DECIMAL_EXACT)"));assert(q.exec("INSERT INTO UnownedRows VALUES(1,NULL)"));q.finish();
    auto unsupported=source;unsupported.replace("ExactRows","UnownedRows");
    AccessFormPreview unowned("Unowned decimal",unsupported,{},db);unowned.show();QApplication::processEvents();
    auto* unownedGrid=unowned.findChild<QTableView*>("access-form-datasheet");assert(!unownedGrid||!unownedGrid->isVisible());assert(unowned.close());
    QLocale::setDefault(previousLocale);
}

void testNativeFloatingFormDatasheet() {
    using namespace linaccess;
    const auto previousLocale=QLocale();QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-floating-form-datasheet");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE FloatRows(ID INTEGER PRIMARY KEY, Small SINGLE_REAL, Wide REAL, Note TEXT)"));
    const double initialSmall=static_cast<double>(static_cast<float>(1.2345678)),initialWide=1.2345678901234567;
    assert(q.prepare("INSERT INTO FloatRows VALUES(1,?,?,'untouched')"));q.addBindValue(initialSmall);q.addBindValue(initialWide);assert(q.exec());q.finish();
    assert(q.exec("INSERT INTO FloatRows VALUES(2,NULL,NULL,'second')"));q.finish();
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
RecordSource ="FloatRows"
Begin Section
Begin TextBox
Name ="ID"
ControlSource ="ID"
Locked = NotDefault
ColumnOrder =1
ColumnWidth =900
End
Begin TextBox
Name ="Small"
ControlSource ="Small"
ColumnOrder =2
ColumnWidth =3300
End
Begin TextBox
Name ="Wide"
ControlSource ="Wide"
ColumnOrder =3
ColumnWidth =3300
Format ="General Number"
End
End
End
)FORM";
    const auto row=[&](int id){assert(q.prepare("SELECT Small,Wide,Note FROM FloatRows WHERE ID=?"));q.addBindValue(id);assert(q.exec()&&q.next());QVariantList result{q.value(0),q.value(1),q.value(2)};assert(!q.next());q.finish();return result;};
    {
        AccessFormPreview preview("Native floating datasheet",source,{},db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
        const auto root=makePreviewFormObject(preview);
        auto* grid=preview.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());
        auto* model=grid->model();assert(model->flags(model->index(0,1))&Qt::ItemIsEditable);assert(model->flags(model->index(0,2))&Qt::ItemIsEditable);
        const auto original=row(1);
        assert(root->item("Small").numericType==VbaValue::NumericType::Single&&root->item("Small").number==initialSmall&&root->item("Wide").number==initialWide);
        for(int column=1;column<=2;++column) {
            grid->setCurrentIndex(model->index(0,column));grid->setFocus();QApplication::processEvents();QTest::keyClick(grid,Qt::Key_F2);QApplication::processEvents();
            auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor));
            bool ok=false;const double raw=editor->text().toDouble(&ok);assert(ok&&raw==(column==1?initialSmall:initialWide));
            QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();assert(!preview.hasUnsavedChanges()&&row(1)==original);
        }
        grid->setCurrentIndex(model->index(0,1));grid->setFocus();QApplication::processEvents();
        QApplication::clipboard()->setText("1,00000011920928955078125");QTest::keyClick(grid,Qt::Key_V,Qt::ControlModifier);QApplication::processEvents();
        const double changedSmall=static_cast<double>(static_cast<float>(1.00000011920928955078125));
        assert(preview.hasUnsavedChanges()&&root->item("Small").number==changedSmall&&root->item("Small").numericType==VbaValue::NumericType::Single&&row(1)==original);
        grid->setCurrentIndex(model->index(0,2));QApplication::processEvents();
        assert(model->setData(model->index(0,2),QString("1234567890,1234567"),Qt::EditRole));
        assert(root->item("Wide").number==1234567890.1234567&&row(1)==original);
        root->assign("Dirty",VbaValue::logical(false));QApplication::processEvents();
        const auto saved=row(1);assert(!preview.hasUnsavedChanges()&&saved[0].toDouble()==changedSmall&&saved[1].toDouble()==1234567890.1234567&&saved[2]==original[2]);
        for(int column=1;column<=2;++column) {
            grid->setCurrentIndex(model->index(0,column));QApplication::processEvents();
            const QString invalid=column==1?"3.5e38":"1e309";
            assert(!model->setData(model->index(0,column),invalid,Qt::EditRole));
            assert(preview.hasUnsavedChanges()&&model->data(model->index(0,column),Qt::EditRole).toString()==invalid&&row(1)==saved);
            root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&row(1)==saved);
        }
        grid->setCurrentIndex(model->index(1,2));QApplication::processEvents();
        assert(model->setData(model->index(1,2),QString("0,125"),Qt::EditRole)&&root->item("Wide").number==0.125);
        root->assign("Dirty",VbaValue::logical(false));assert(row(2)[1].toDouble()==0.125);
        assert(model->setData(model->index(1,2),QString(),Qt::EditRole)&&root->item("Wide").kind==VbaValue::Kind::Null);
        root->assign("Dirty",VbaValue::logical(false));assert(row(2)[1].isNull()&&preview.close());
    }
    // A noncanonical binary64 value cannot establish a genuine Single lane.
    assert(q.exec("UPDATE FloatRows SET Small=1.2345678901234567 WHERE ID=1"));q.finish();
    AccessFormPreview mismatch("Noncanonical Single",source,{},db);mismatch.show();QApplication::processEvents();
    auto* mismatchGrid=mismatch.findChild<QTableView*>("access-form-datasheet");assert(!mismatchGrid||!mismatchGrid->isVisible());assert(mismatch.close());
    QLocale::setDefault(previousLocale);
}

void testNativePartialQueryDatasheetCapacity() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-partial-datasheet-capacity");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE LimitRows(ID INTEGER PRIMARY KEY AUTOINCREMENT, HiddenNote TEXT DEFAULT 'keep', Note TEXT)"));
    assert(q.exec("WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i+1 FROM n WHERE i<9999) INSERT INTO LimitRows(Note) SELECT 'original' FROM n"));q.finish();
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
RecordSource ="SELECT ID,Note FROM LimitRows"
Begin Section
Begin TextBox
Name ="ID"
ControlSource ="ID"
ColumnOrder =1
ColumnWidth =900
End
Begin TextBox
Name ="Note"
ControlSource ="Note"
ColumnOrder =2
ColumnWidth =1800
End
End
End
)FORM";
    const auto state=[&]{assert(q.exec("SELECT (SELECT count(*) FROM LimitRows),(SELECT seq FROM sqlite_sequence WHERE name='LimitRows')")&&q.next());const auto result=qMakePair(q.value(0).toInt(),q.value(1).toInt());q.finish();return result;};
    AccessFormPreview preview("Native partial capacity",source,{},db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    const auto root=makePreviewFormObject(preview);
    auto* grid=preview.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());auto* model=grid->model();
    assert(model->rowCount()==10000&&state()==qMakePair(9999,9999));
    const auto edit=[&](int row,const QString& text){grid->setCurrentIndex(model->index(row,1));QApplication::processEvents();return model->setData(model->index(row,1),text,Qt::EditRole);};
    auto* save=preview.findChild<QPushButton*>("access-save-record");assert(save);
    assert(edit(9999,"at capacity")&&root->member("NewRecord",{}).truthy());QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();
    assert(!preview.hasUnsavedChanges()&&state()==qMakePair(10000,10000)&&model->rowCount()==10001);
    assert(edit(10000,"over capacity")&&root->member("NewRecord",{}).truthy());QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();
    assert(preview.hasUnsavedChanges()&&state()==qMakePair(10000,10000)&&model->rowCount()==10001&&grid->isVisible());
    assert(preview.findChild<QLabel*>("access-record-status")->text().contains("10000"));
    root->member("Undo",{});assert(!preview.hasUnsavedChanges());
    assert(edit(0,"existing still editable"));QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();
    assert(!preview.hasUnsavedChanges()&&state()==qMakePair(10000,10000));
    assert(q.exec("SELECT Note,HiddenNote FROM LimitRows WHERE ID=1")&&q.next()&&q.value(0).toString()=="existing still editable"&&q.value(1).toString()=="keep");q.finish();
    const auto previousWarnings=nativeWarningsEnabled();setNativeWarningsEnabled(true);
    grid->scrollTo(model->index(0,0));QApplication::processEvents();auto* header=grid->verticalHeader();
    QTest::mouseClick(header->viewport(),Qt::LeftButton,Qt::NoModifier,QPoint(header->width()/2,header->sectionViewportPosition(0)+header->sectionSize(0)/2));QApplication::processEvents();
    assert(grid->selectionModel()->isRowSelected(0,QModelIndex()));
    bool seen=false;QTimer reply;QObject::connect(&reply,&QTimer::timeout,[&]{
        auto* message=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());
        if(!message)return;assert(message->objectName()=="access-delete-confirm");seen=true;message->button(QMessageBox::Yes)->click();
    });
    reply.start(1);grid->setFocus();QTest::keyClick(grid,Qt::Key_Delete);reply.stop();QApplication::processEvents();
    setNativeWarningsEnabled(previousWarnings);
    assert(seen&&state()==qMakePair(9999,10000)&&model->rowCount()==10000&&grid->isVisible());
    assert(edit(9999,"after deletion"));QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();
    assert(!preview.hasUnsavedChanges()&&state()==qMakePair(10000,10001)&&preview.close());
}
void testNativeGroupedFormDatasheet() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-grouped-form-datasheet");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE GroupRows(ID INTEGER4 PRIMARY KEY,Category INTEGER4)"));
    assert(q.exec("INSERT INTO GroupRows VALUES(1,9),(2,9),(3,7),(4,5)"));
    assert(q.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    const QString grouped="SELECT TOP 1 GroupRows.Category FROM GroupRows GROUP BY GroupRows.Category HAVING GroupRows.Category<9 ORDER BY GroupRows.Category DESC";
    const auto put=[&](const QString& sql){
        q.prepare("INSERT OR REPLACE INTO _la_objects VALUES('query','Grouped',?)");
        q.addBindValue(QString::fromUtf8(QJsonDocument(QJsonObject{{"sql",sql}}).toJson(QJsonDocument::Compact)));
        assert(q.exec());q.finish();
    };
    put(grouped);assert(installAccessQueryViews(db)>=1);
    const QString outer="SELECT [Grouped].[Category] FROM [Grouped]";
    assert(readOnlyTotalsFormSource(db,grouped)&&readOnlyTotalsFormSource(db,outer));
    assert(!readOnlyTotalsFormSource(db,"SELECT TOP 1 GroupRows.Category FROM GroupRows ORDER BY GroupRows.Category DESC"));
    assert(!readOnlyTotalsFormSource(db,"SELECT 'GROUP BY' AS Category FROM GroupRows"));
    assert(!readOnlyTotalsFormSource(db,"SELECT GroupRows.ID FROM GroupRows GROUP BY GroupRows.Category"));
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
RecordSource ="SELECT [Grouped].[Category] FROM [Grouped]"
Begin Section
Begin TextBox
Name ="Category"
ControlSource ="Category"
ColumnWidth =900
End
End
End
)FORM";
    AccessFormPreview preview("Grouped datasheet",source,{},db);preview.show();QApplication::processEvents();
    auto root=makePreviewFormObject(preview);auto* grid=preview.findChild<QTableView*>("access-form-datasheet");
    assert(grid&&grid->isVisible()&&grid->model()->rowCount()==1&&grid->model()->columnCount()==1&&root->member("CurrentView",{}).asNumber()==2);
    assert(grid->model()->data(grid->model()->index(0,0)).toString()=="7"&&root->item("Category").asNumber()==7);
    assert(root->member("AllowEdits",{}).truthy()&&root->member("AllowAdditions",{}).truthy()&&root->member("AllowDeletions",{}).truthy());
    assert(!(grid->model()->flags(grid->model()->index(0,0))&Qt::ItemIsEditable));
    // Requery under a different, non-grouped definition must not keep
    // the old proof. TOP by itself never makes the form read-only.
    put("SELECT TOP 1 GroupRows.Category FROM GroupRows ORDER BY GroupRows.Category DESC");
    root->member("Requery",{});assert(root->member("CurrentView",{}).asNumber()==1&&grid->isHidden()&&root->item("Category").asNumber()==9);
    put(grouped);root->member("Requery",{});assert(root->member("CurrentView",{}).asNumber()==2&&grid->isVisible()&&root->item("Category").asNumber()==7);
    assert(!preview.hasUnsavedChanges()&&preview.close());
    assert(q.exec("CREATE TABLE main.Grouped(Category INTEGER4)"));q.finish();
    assert(installAccessQueryViews(db)>=0&&!readOnlyTotalsFormSource(db,outer));
    assert(q.exec("DROP TABLE main.Grouped"));assert(q.exec("CREATE TEMP TABLE GroupRows(Category INTEGER4)"));q.finish();
    assert(!readOnlyTotalsFormSource(db,grouped));
}

void testNativeLongAggregateFormDatasheet() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-long-aggregate-datasheet");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE TotalsRows(ID INTEGER PRIMARY KEY,Value INTEGER,TextValue TEXT)"));
    assert(q.exec("INSERT INTO TotalsRows VALUES(1,9,'9'),(2,-7,'7'),(3,NULL,'5')"));
    assert(q.exec("CREATE TABLE _la_table_schema(table_name TEXT PRIMARY KEY,definition TEXT NOT NULL)"));
    q.prepare("INSERT INTO _la_table_schema VALUES('TotalsRows',?)");
    const QJsonArray fields{QJsonObject{{"name","Value"},{"source_type","INT"}}};
    q.addBindValue(QString::fromUtf8(QJsonDocument(fields).toJson(QJsonDocument::Compact)));assert(q.exec());q.finish();
    assert(q.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    const QString maximum="SELECT Max(TotalsRows.Value) AS Number FROM TotalsRows;",minimum="SELECT Min(TotalsRows.Value) AS Number FROM TotalsRows;";
    const QString outer="SELECT [Totals].[Number] FROM [Totals]";
    const auto put=[&](const QString& sql){q.prepare("INSERT OR REPLACE INTO _la_objects VALUES('query','Totals',?)");q.addBindValue(QString::fromUtf8(QJsonDocument(QJsonObject{{"sql",sql}}).toJson(QJsonDocument::Compact)));assert(q.exec());q.finish();};
    put(maximum);assert(installAccessQueryViews(db)>=1);
    const auto direct=readOnlyTotalsFormSource(db,maximum),saved=readOnlyTotalsFormSource(db,outer);
    assert(direct&&saved&&direct->column=="Number"&&saved->displayType=="INTEGER4");
    assert(!readOnlyTotalsFormSource(db,"SELECT MAX(TotalsRows.ID) AS Number FROM TotalsRows")); // undeclared SQLite INTEGER
    assert(!readOnlyTotalsFormSource(db,"SELECT MAX(TotalsRows.TextValue) AS Number FROM TotalsRows"));
    assert(!readOnlyTotalsFormSource(db,"SELECT SUM(TotalsRows.Value) AS Number FROM TotalsRows"));
    assert(!readOnlyTotalsFormSource(db,"SELECT MAX(TotalsRows.Value)+1 AS Number FROM TotalsRows"));
    assert(!readOnlyTotalsFormSource(db,"SELECT [Totals].[Wrong] FROM [Totals]"));
    const auto result=executeAccessQueryPlan(db,compileAccessQuery(outer),{});assert(result.rows.size()==1&&result.columnTypes.value(0).isEmpty());
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
RecordSource ="SELECT [Totals].[Number] FROM [Totals]"
Begin Section
Begin TextBox
Name ="Number"
ControlSource ="Number"
ColumnWidth =900
End
End
End
)FORM";
    AccessFormPreview preview("Long aggregate datasheet",source,{},db);preview.show();QApplication::processEvents();
    auto root=makePreviewFormObject(preview);auto* grid=preview.findChild<QTableView*>("access-form-datasheet");
    const auto visible=[&](const QString& expected){assert(grid&&grid->isVisible()&&grid->model()->rowCount()==1&&grid->model()->columnCount()==1&&root->member("CurrentView",{}).asNumber()==2);assert(grid->model()->data(grid->model()->index(0,0)).toString()==expected);assert(!(grid->model()->flags(grid->model()->index(0,0))&Qt::ItemIsEditable));};
    visible("9");assert(root->item("Number").asNumber()==9&&root->member("AllowEdits",{}).truthy());
    put(minimum);root->member("Requery",{});visible("-7");assert(root->item("Number").asNumber()==-7);
    assert(q.exec("UPDATE TotalsRows SET Value=NULL"));q.finish();root->member("Requery",{});visible("");assert(root->item("Number").kind==VbaValue::Kind::Null);
    // The declaration alone cannot certify malformed native result storage.
    const auto rejectMalformed=[&](int expected) {
        bool refused=false;try{root->member("Requery",{});}catch(const VbaRuntimeError& error){assert(error.number==expected);refused=true;}
        assert(refused&&!preview.hasDataSource()&&grid->isHidden()&&root->member("CurrentView",{}).asNumber()==1);
    };
    put(maximum);assert(q.exec("UPDATE TotalsRows SET Value=2147483648 WHERE ID=1"));q.finish();rejectMalformed(6);
    assert(q.exec("UPDATE TotalsRows SET Value=1.5 WHERE ID=1"));q.finish();rejectMalformed(13);
    assert(q.exec("UPDATE TotalsRows SET Value=12 WHERE ID=1"));q.finish();root->member("Requery",{});visible("12");
    put("SELECT TotalsRows.Value AS Number FROM TotalsRows ORDER BY ID");root->member("Requery",{});assert(grid->isHidden()&&root->member("CurrentView",{}).asNumber()==1);
    assert(!preview.hasUnsavedChanges()&&preview.close());
}

void testNativeReadOnlyComputedDatasheet() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-readonly-computed-datasheet");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE MixedRows(ID INTEGER4 PRIMARY KEY,Value REAL,Flag BOOLEAN)"));
    assert(q.exec("INSERT INTO MixedRows VALUES(1,1.25,-1),(2,2.50,0)"));
    assert(q.exec("CREATE TABLE ChangeTrace(event TEXT)"));q.finish();
    const QByteArray source=R"FORM(Begin Form
DefaultView =2
RecordSource ="SELECT ID,IIf(ID=1,[Value], 'bad') AS Price,Flag FROM MixedRows WHERE ID=1"
AllowEdits =NotDefault
AllowAdditions =NotDefault
AllowDeletions =NotDefault
Begin Section
Begin TextBox
Name ="ID"
ControlSource ="ID"
ColumnOrder =1
ColumnHidden =NotDefault
End
Begin TextBox
Name ="Price"
ControlSource ="Price"
ColumnOrder =2
ColumnWidth =1500
Locked =NotDefault
Format ="0.00"
OnChange ="[Event Procedure]"
End
Begin CheckBox
Name ="Flag"
ControlSource ="Flag"
ColumnHidden =NotDefault
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub Price_Change()
CurrentDb.Execute "INSERT INTO ChangeTrace VALUES('change')"
End Sub
)VBA";
    const auto plan=compileAccessQuery("SELECT ID,IIf(ID=1,[Value], 'bad') AS Price,Flag FROM MixedRows WHERE ID=1");
    const auto result=executeAccessQueryPlan(db,plan,{});
    assert(result.rows.size()==1&&result.types.value("price").isEmpty()&&result.columnTypes.value(1).isEmpty()&&result.rows[0][1].metaType().id()==QMetaType::Double);
    AccessFormPreview preview("Readonly computed datasheet",source,code,db);preview.show();QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto* grid=preview.findChild<QTableView*>("access-form-datasheet");
    assert(grid&&grid->isVisible()&&grid->model()->rowCount()==1&&grid->model()->columnCount()==1&&root->member("CurrentView",{}).asNumber()==2);
    assert(grid->model()->data(grid->model()->index(0,0)).toString()==QString::fromStdString(formatAccessTableNumber(VbaValue::numeric(1.25),"0.00",255).asText()));
    assert(root->item("ID").asNumber()==1&&root->item("Flag").truthy()&&!preview.hasUnsavedChanges());
    const auto trace=[&]{assert(q.exec("SELECT count(*) FROM ChangeTrace")&&q.next());const auto n=q.value(0).toInt();q.finish();return n;};
    assert(trace()==0);grid->setCurrentIndex(grid->model()->index(0,0));QApplication::processEvents();assert(trace()==0);
    std::vector<VbaValue> args;assert(preview.executeProcedure("Price_Change",args).status==VbaExecutionStatus::Completed);
    assert(trace()==1&&!preview.hasUnsavedChanges()&&preview.close());
    auto wrong=source;wrong.replace("WHERE ID=1","WHERE ID=2");
    AccessFormPreview invalid("Unsupported nonnumeric computed datasheet",wrong,code,db);invalid.show();QApplication::processEvents();
    assert(makePreviewFormObject(invalid)->member("CurrentView",{}).asNumber()==1&&invalid.findChild<QTableView*>("access-form-datasheet")->isHidden()&&invalid.close());
}

void testNativeSavedWindowSize() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-saved-window-size");db.setDatabaseName(":memory:");assert(db.open());
    const QByteArray shape="Left =1200\nTop =-300\nRight =12000\nBottom =8700\n";
    const auto source=[&](const QByteArray& options,const QByteArray& edges){return QByteArray("Begin Form\n")+options+edges+"Begin Section\nHeight =1500\nEnd\nEnd\n";};
    const auto saved=source("AutoResize = NotDefault\nAutoCenter = NotDefault\n",shape);
    const auto layout=parseAccessFormLayout(QString::fromUtf8(saved));
    assert(!layout.autoResize&&layout.autoCenter&&layout.windowLeft==1200&&layout.windowTop==-300&&layout.windowRight==12000&&layout.windowBottom==8700);
    QMainWindow project;project.setGeometry(120,80,1200,900);project.show();QApplication::processEvents();
    AccessFormPreview preview("Saved native window size",saved,{},db,&project);
    const QSize expected(720,600);assert(preview.size()==expected);
    const auto expectedPosition=project.mapToGlobal(project.rect().center())-QPoint(expected.width()/2,expected.height()/2);
    assert((preview.pos()-expectedPosition).manhattanLength()<=4);
    auto root=makePreviewFormObject(preview);assert(!root->objectMember("AutoResize",{}).truthy());
    int error=0;try{root->assign("AutoResize",VbaValue::logical(true));}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);
    preview.show();QApplication::processEvents();assert(preview.size()==expected);
    preview.resize(780,650);preview.hide();preview.show();QApplication::processEvents();assert(preview.size()==QSize(780,650)&&preview.close());
    for(const auto& edges:{QByteArray("Left =1200\nRight =12000\nBottom =8700\n"),QByteArray("Left =1200\nTop =8700\nRight =12000\nBottom =8700\n"),QByteArray("Left =1200\nTop =bad\nRight =12000\nBottom =8700\n"),QByteArray("Left =-2147483648\nTop =0\nRight =2147483647\nBottom =9000\n")}) {
        AccessFormPreview fallback("Unproven saved size",source("AutoResize = NotDefault\n",edges),{},db,&project);
        assert(!makePreviewFormObject(fallback)->member("AutoResize",{}).truthy()&&fallback.size()==QSize(950,720)&&fallback.close());
    }
    AccessFormPreview automatic("Default opening size",source({},shape),{},db,&project);
    assert(makePreviewFormObject(automatic)->member("AutoResize",{}).truthy()&&automatic.size()==QSize(950,720)&&automatic.close());
    QWidget parent(&project);AccessFormPreview embedded("Embedded saved size",saved,{},db,&parent,true);
    assert(!embedded.isWindow()&&embedded.size()!=expected&&embedded.close());
}

void testNativeDocumentAutoCenter() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-document-auto-center");db.setDatabaseName(":memory:");assert(db.open());
    const QByteArray form="Begin Form\nAutoCenter = NotDefault\nWidth =4000\nBegin Section\nHeight =1500\nEnd\nEnd\n";
    const QByteArray report="Begin Report\nAutoCenter = NotDefault\nWidth =4000\nBegin Section\nHeight =1500\nEnd\nEnd\n";
    const QByteArray defaultForm="Begin Form\nBegin Section\nHeight =1500\nEnd\nEnd\n";
    assert(parseAccessFormLayout(QString::fromUtf8(form)).autoCenter);
    assert(parseAccessFormLayout(QString::fromUtf8(report)).autoCenter);
    assert(!parseAccessFormLayout(QString::fromUtf8(defaultForm)).autoCenter);
    QMainWindow project;project.setGeometry(120,80,1200,900);project.show();QApplication::processEvents();
    const QByteArray appearanceCode=R"VBA(Sub ReadAppearance()
If Not Me.AutoCenter Or Not Me.AutoResize Then Err.Raise 5
If Not Me.ControlBox Or Not Me.CloseButton Then Err.Raise 5
If Me.MinMaxButtons<>3 Or Me.BorderStyle<>2 Then Err.Raise 5
Dim failure As Long
On Error Resume Next
Me.AutoCenter=False
failure=Err.Number
Err.Clear
On Error GoTo 0
If failure<>3251 Or Not Me.AutoCenter Then Err.Raise 5
On Error Resume Next
Me.BorderStyle=0
failure=Err.Number
Err.Clear
On Error GoTo 0
If failure<>3251 Or Me.BorderStyle<>2 Then Err.Raise 5
End Sub
)VBA";
    for(const auto& [name,source]:std::vector<std::pair<QString,QByteArray>>{{"Center form",form},{"Center report",report}}) {
        AccessFormPreview preview(name,source,appearanceCode,db,&project);
        const auto expected=project.mapToGlobal(project.rect().center())-QPoint(preview.width()/2,preview.height()/2);
        assert((preview.pos()-expected).manhattanLength()<=4);
        auto root=makePreviewFormObject(preview);
        assert(root->objectMember("AutoCenter",{}).truthy());
        std::vector<VbaValue> none;const auto appearance=preview.executeProcedure("ReadAppearance",none);
        if(appearance.status!=VbaExecutionStatus::Completed)qWarning("Direct Me appearance error %d, line %d: %s",appearance.errorNumber,appearance.line,appearance.explanation.c_str());
        assert(appearance.status==VbaExecutionStatus::Completed);
        int error=0;try{root->assign("AutoCenter",VbaValue::logical(false));}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);
        assert(root->member("AutoCenter",{}).truthy());
        preview.show();QApplication::processEvents();
        const auto centered=preview.geometry().center();
        assert((centered-project.mapToGlobal(project.rect().center())).manhattanLength()<=12);
        // Later movement is not overridden on visibility change.
        const auto target=preview.pos()+QPoint(32,27);preview.move(target);preview.hide();preview.show();QApplication::processEvents();
        assert((preview.pos()-target).manhattanLength()<=4);assert(preview.close());
    }
    AccessFormPreview defaultPreview("Default center",defaultForm,{},db,&project);
    assert(!makePreviewFormObject(defaultPreview)->member("AutoCenter",{}).truthy());assert(defaultPreview.close());
    QWidget parent(&project);parent.setGeometry(30,40,300,200);
    AccessFormPreview embedded("Embedded center",form,{},db,&parent,true);
    assert(!embedded.isWindow()&&embedded.pos()==QPoint(0,0));assert(makePreviewFormObject(embedded)->member("AutoCenter",{}).truthy());
    assert(embedded.close());
}

void testNativeFormNavigationChrome() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-form-navigation-chrome");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);assert(query.exec("CREATE TABLE NavRows(ID INTEGER4 PRIMARY KEY, Label TEXT)"));
    assert(query.exec("INSERT INTO NavRows VALUES(1,'first'),(2,'second')"));query.finish();
    const QByteArray layout=R"FORM(Begin Form
RecordSource ="NavRows"
NavigationButtons = NotDefault
ScrollBars = 0
Width =25500
Begin Section
Height =18500
Begin TextBox
Name ="Label"
ControlSource ="Label"
Width =1600
Height =300
End
End
End
)FORM";
    assert(!parseAccessFormLayout(QString::fromUtf8(layout)).navigationButtons);
    assert(parseAccessFormLayout(QString::fromUtf8(layout)).scrollBars==0);
    const QByteArray navigationCode=R"VBA(Sub AdjustNavigation()
Me.NavigationButtons=False
Me.RecordSelectors=False
Me.ScrollBars=2
If Me.NavigationButtons Or Me.RecordSelectors Or Me.ScrollBars<>2 Then Err.Raise 5
On Error Resume Next
Me.ScrollBars=4
Dim failure As Long
failure=Err.Number
Err.Clear
On Error GoTo 0
If failure<>5 Or Me.ScrollBars<>2 Then Err.Raise 5
End Sub
)VBA";
    AccessFormPreview preview("Native navigation chrome",layout,navigationCode,db);
    preview.resize(560,360);preview.show();QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto* selector=preview.findChild<QComboBox*>("access-record-selector",Qt::FindDirectChildrenOnly);
    auto* label=preview.findChild<QLabel*>("access-record-selector-label",Qt::FindDirectChildrenOnly);
    auto* scroll=preview.findChild<QScrollArea*>("access-form-scroll-area",Qt::FindDirectChildrenOnly);
    assert(selector&&label&&scroll&&selector->isHidden()&&label->isHidden());
    assert(!root->objectMember("NavigationButtons",{}).truthy()&&root->member("ScrollBars",{}).numericType==VbaValue::NumericType::Byte);
    const auto assertMode=[&](int mode){assert(root->member("ScrollBars",{}).asNumber()==mode);assert(scroll->horizontalScrollBarPolicy()==(mode&1?Qt::ScrollBarAsNeeded:Qt::ScrollBarAlwaysOff));assert(scroll->verticalScrollBarPolicy()==(mode&2?Qt::ScrollBarAsNeeded:Qt::ScrollBarAlwaysOff));};
    assertMode(0);
    auto records=root->member("Recordset",{}).object;assert(records&&root->item("Label").asText()=="first");
    records->member("MoveNext",{});assert(root->item("Label").asText()=="second"&&selector->isHidden()&&selector->currentIndex()==2);
    auto* marker=preview.findChild<QToolButton*>("access-current-record-marker",Qt::FindDirectChildrenOnly);
    auto* editor=preview.findChild<QLineEdit*>("access-control-Label");
    assert(marker&&marker->isVisible()&&marker->isEnabled()&&editor&&root->objectMember("RecordSelectors",{}).truthy());
    QApplication::setActiveWindow(&preview);editor->setFocus();QApplication::processEvents();editor->selectAll();QTest::keyClicks(editor,"draft");
    assert(preview.hasUnsavedChanges()&&marker->text()==QStringLiteral("✎"));
    root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&editor->text()=="second"&&marker->text()==QStringLiteral("▶"));
    QTest::mouseClick(marker,Qt::LeftButton);
    assert(root->member("SelHeight",{}).asNumber()==1&&marker->hasFocus()&&marker->property("la_record_selected").toBool());
    QApplication::clipboard()->clear();QTest::keyClick(marker,Qt::Key_C,Qt::ControlModifier);
    assert(QApplication::clipboard()->text().contains("second"));
    root->assign("RecordSelectors",VbaValue::logical(false));assert(marker->isHidden()&&selector->isHidden()&&!root->member("RecordSelectors",{}).truthy());
    auto commands=makePreviewApplicationObject(preview)->member("DoCmd",{}).object;
    commands->member("RunCommand",{VbaValue::integer(50)});
    assert(root->member("SelHeight",{}).asNumber()==1&&QApplication::focusWidget()==&preview);
    QApplication::clipboard()->clear();QTest::keyClick(&preview,Qt::Key_C,Qt::ControlModifier);
    assert(QApplication::clipboard()->text().contains("second"));
    root->assign("RecordSelectors",VbaValue::logical(true));assert(marker->isVisible());
    root->assign("NavigationButtons",VbaValue::logical(true));QApplication::processEvents();
    assert(root->objectMember("NavigationButtons",{}).truthy()&&selector->isVisible()&&label->isVisible()&&selector->currentIndex()==2);
    for(const int mode:{1,2,3,0}) {root->assign("ScrollBars",VbaValue::integer(mode));assertMode(mode);}
    for(const auto& [value,expected]:std::vector<std::pair<VbaValue,int>>{{VbaValue{},94},{VbaValue::integer(4),5},{VbaValue::integer(-1),5}}) {
        int failure=0;try{root->assign("ScrollBars",value);}catch(const VbaRuntimeError& error){failure=error.number;}assert(failure==expected);assertMode(0);
    }
    int failure=0;try{root->assign("NavigationButtons",VbaValue{});}catch(const VbaRuntimeError& error){failure=error.number;}assert(failure==94&&selector->isVisible());
    std::vector<VbaValue> none;const auto navigation=preview.executeProcedure("AdjustNavigation",none);
    if(navigation.status!=VbaExecutionStatus::Completed)qWarning("Direct Me navigation error %d, line %d: %s",navigation.errorNumber,navigation.line,navigation.explanation.c_str());
    assert(navigation.status==VbaExecutionStatus::Completed&&selector->isHidden()&&marker->isHidden());
    assertMode(2);assert(selector->currentIndex()==2&&root->item("Label").asText()=="second");
    assert(!preview.hasUnsavedChanges()&&query.exec("SELECT COUNT(*),SUM(ID) FROM NavRows")&&query.next()&&query.value(0).toInt()==2&&query.value(1).toInt()==3);query.finish();
    assert(preview.close());
    AccessFormPreview reopened("Native navigation reopened",layout,{},db);
    auto reopenedRoot=makePreviewFormObject(reopened);assert(!reopenedRoot->member("NavigationButtons",{}).truthy()&&reopenedRoot->member("ScrollBars",{}).asNumber()==0);assert(reopened.close());
    const QByteArray defaults="Begin Form\nBegin Section\nHeight =1000\nEnd\nEnd\n";
    const auto parsed=parseAccessFormLayout(QString::fromUtf8(defaults));assert(parsed.navigationButtons&&parsed.recordSelectors&&parsed.scrollBars==3);
    const auto older=QJsonObject{{"version",1},{"allow_edits",true},{"allow_additions",false},{"allow_deletions",false},{"data_entry",false}};
    const auto fromV1=nativeFormOptions(older,true);
    assert(fromV1.navigationButtons&&fromV1.scrollBars==3&&fromV1.definition().value("version")==2);
    auto v2=fromV1.definition();assert(nativeFormOptions(v2,true).definition()==v2);
    auto snapshot=fromV1;snapshot.recordsetType=2;const auto v3=snapshot.definition();
    assert(v3.value("version")==3&&nativeFormOptions(v3,true).definition()==v3);
    snapshot.navigationButtons=false;snapshot.scrollBars=2;const auto v4=snapshot.definition();
    assert(v4.value("version")==4&&nativeFormOptions(v4,true).definition()==v4&&nativeFormOptions(v4,true).recordSelectors);
    auto noMarker=snapshot;noMarker.recordSelectors=false;const auto v5=noMarker.definition();
    assert(v5.value("version")==5&&nativeFormOptions(v5,true).definition()==v5&&!nativeFormOptions(v5,true).recordSelectors);
    // RecordSelectors is independent: default navigation and scroll choices
    // must not erase the nondefault marker setting.
    auto independent=fromV1;independent.recordSelectors=false;
    const auto independentResult=nativeFormOptions(independent.definition(),true);
    assert(independentResult.navigationButtons&&independentResult.scrollBars==3&&!independentResult.recordSelectors);
    auto invalidMarker=v5;invalidMarker.insert("record_selectors",0);int markerReason=0;
    try{(void)nativeFormOptions(invalidMarker,true);}catch(const VbaRuntimeError& error){markerReason=error.number;}assert(markerReason==5);
    for(const auto& previous:{v2,v3,v4,v5})assert(!nativeFormOptions(previous,true).autoCenter);
    auto centered=fromV1;centered.autoCenter=true;const auto v6=centered.definition();
    assert(v6.value("version")==6&&v6.size()==12&&v6.value("auto_center")==QJsonValue(true));
    auto centerRoundtrip=nativeFormOptions(v6,true);assert(centerRoundtrip.autoCenter&&centerRoundtrip.recordSelectors&&centerRoundtrip.navigationButtons&&centerRoundtrip.scrollBars==3&&centerRoundtrip.definition()==v6);
    auto combined=noMarker;combined.autoCenter=true;auto combinedRoundtrip=nativeFormOptions(combined.definition(),true);
    assert(combinedRoundtrip.autoCenter&&!combinedRoundtrip.recordSelectors&&!combinedRoundtrip.navigationButtons&&combinedRoundtrip.scrollBars==2&&combinedRoundtrip.recordsetType==2);
    combinedRoundtrip.autoCenter=false;assert(combinedRoundtrip.definition()==v5);
    for(const auto bad:{QJsonValue(false),QJsonValue(1),QJsonValue(QString("true"))}) {
        auto invalid=v6;invalid.insert("auto_center",bad);int error=0;try{(void)nativeFormOptions(invalid,true);}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==5);
    }
    for(const auto& previous:{v2,v3,v4,v5,v6}) {
        const auto options=nativeFormOptions(previous,true);assert(options.controlBox&&options.closeButton&&options.minMaxButtons==3);
    }
    auto windowChrome=fromV1;windowChrome.controlBox=false;windowChrome.closeButton=false;windowChrome.minMaxButtons=1;
    const auto v7=windowChrome.definition();assert(v7.value("version")==7&&v7.size()==15&&v7.value("auto_center")==QJsonValue(false));
    auto windowRoundtrip=nativeFormOptions(v7,true);
    assert(!windowRoundtrip.controlBox&&!windowRoundtrip.closeButton&&windowRoundtrip.minMaxButtons==1&&!windowRoundtrip.autoCenter&&windowRoundtrip.definition()==v7);
    windowRoundtrip.controlBox=true;windowRoundtrip.closeButton=true;windowRoundtrip.minMaxButtons=3;assert(windowRoundtrip.definition()==v2);

    for(const auto& previous:{v2,v3,v4,v5,v6,v7}) {
        auto oldPolicy=nativeFormOptions(previous,true);assert(oldPolicy.allowFilters);
        const auto oldProperties=nativeFormOptionProperties(oldPolicy);
        oldPolicy.allowFilters=false;
        const auto v8=oldPolicy.definition();assert(v8.value("version")==8&&v8.size()==16&&v8.value("allow_filters")==QJsonValue(false));
        auto reloaded=nativeFormOptions(v8,true);assert(!reloaded.allowFilters&&reloaded.definition()==v8);
        assert(nativeFormOptionProperties(reloaded).last()=="    AllowFilters =0");
        reloaded.allowFilters=true;assert(reloaded.definition()==previous&&nativeFormOptionProperties(reloaded)==oldProperties);
        for(const auto bad:{QJsonValue(true),QJsonValue(0),QJsonValue(QString("false"))}) {
            auto malformed=v8;malformed.insert("allow_filters",bad);int reason=0;
            try{(void)nativeFormOptions(malformed,true);}catch(const VbaRuntimeError& error){reason=error.number;}assert(reason==5);
        }
    }
    auto disabledFilters=fromV1;disabledFilters.allowFilters=false;
    const auto filterPacket=nativeStoredForm("Authored user filter policy",{{"table","NavRows"},{"fields",QJsonArray{"ID","Label"}},{"form_options",disabledFilters.definition()}},db);
    AccessFormPreview filtered(filterPacket.name,filterPacket.layout,filterPacket.code,db);
    auto filterRoot=makePreviewFormObject(filtered);
    assert(!filterRoot->member("AllowFilters",{}).truthy()&&!filtered.findChild<QLineEdit*>("access-filter")->isEnabled());
    filterRoot->assign("Filter",VbaValue::string("ID=2"));filterRoot->assign("FilterOn",VbaValue::logical(true));
    assert(filterRoot->item("Label").asText()=="second"&&!filtered.findChild<QLineEdit*>("access-filter")->isEnabled()&&filtered.close());
    auto centeredWindow=combinedRoundtrip;centeredWindow.autoCenter=true;centeredWindow.closeButton=false;
    const auto combinedWindow=nativeFormOptions(centeredWindow.definition(),true);
    assert(combinedWindow.autoCenter&&!combinedWindow.closeButton&&!combinedWindow.recordSelectors&&combinedWindow.recordsetType==2);
    for(const auto& [key,value]:QList<QPair<QString,QJsonValue>>{{"control_box",QJsonValue(0)},{"close_button",QJsonValue(QString("false"))},{"min_max_buttons",QJsonValue(4)},{"min_max_buttons",QJsonValue(1.5)},{"auto_center",QJsonValue(0)}}) {
        auto malformed=v7;malformed.insert(key,value);int reason=0;
        try{(void)nativeFormOptions(malformed,true);}catch(const VbaRuntimeError& error){reason=error.number;}assert(reason==5);
    }
    const auto windowPacket=nativeStoredForm("Authored window chrome",{{"table","NavRows"},{"fields",QJsonArray{"ID","Label"}},{"form_options",v7}},db);
    AccessFormPreview windowPreview(windowPacket.name,windowPacket.layout,windowPacket.code,db);
    auto windowRoot=makePreviewFormObject(windowPreview);
    assert(!windowRoot->member("ControlBox",{}).truthy()&&!windowRoot->member("CloseButton",{}).truthy()&&windowRoot->member("MinMaxButtons",{}).asNumber()==1);
    assert(!windowPreview.windowFlags().testFlag(Qt::WindowSystemMenuHint)&&!windowPreview.windowFlags().testFlag(Qt::WindowCloseButtonHint)&&!windowPreview.windowFlags().testFlag(Qt::WindowMinimizeButtonHint)&&windowPreview.close());
    const auto centerPacket=nativeStoredForm("Authored centered form",{{"table","NavRows"},{"fields",QJsonArray{"ID","Label"}},{"form_options",v6}},db);
    QMainWindow owningProject;owningProject.setGeometry(120,80,1200,900);owningProject.show();QApplication::processEvents();
    AccessFormPreview centeredPreview(centerPacket.name,centerPacket.layout,centerPacket.code,db,&owningProject);
    assert(makePreviewFormObject(centeredPreview)->member("AutoCenter",{}).truthy());
    const auto centeredPosition=owningProject.mapToGlobal(owningProject.rect().center())-QPoint(centeredPreview.width()/2,centeredPreview.height()/2);
    assert((centeredPreview.pos()-centeredPosition).manhattanLength()<=4);assert(centeredPreview.close());
    auto noSnapshot=snapshot;noSnapshot.recordsetType=0;assert(nativeFormOptions(noSnapshot.definition(),true).recordsetType==0);
    for(const auto& [key,value]:QList<QPair<QString,QJsonValue>>{{"navigation_buttons",QJsonValue(0)},{"scroll_bars",QJsonValue(4)},{"scroll_bars",QJsonValue(1.5)},{"recordset_type",QJsonValue(1)}}) {
        auto invalid=v4;invalid.insert(key,value);int reason=0;
        try{(void)nativeFormOptions(invalid,true);}catch(const VbaRuntimeError& error){reason=error.number;}assert(reason==5);
    }
    const auto packet=nativeStoredForm("Authored navigation chrome",{{"table","NavRows"},{"fields",QJsonArray{"ID","Label"}},{"form_options",v4}},db);
    AccessFormPreview authored(packet.name,packet.layout,packet.code,db);
    auto authoredRoot=makePreviewFormObject(authored);assert(!authoredRoot->member("NavigationButtons",{}).truthy()&&authoredRoot->member("ScrollBars",{}).asNumber()==2&&authoredRoot->member("RecordsetType",{}).asNumber()==2);
    assert(authored.close());
    const auto noMarkerPacket=nativeStoredForm("Without record selector",{{"table","NavRows"},{"fields",QJsonArray{"ID","Label"}},{"form_options",v5}},db);
    AccessFormPreview authoredWithout(noMarkerPacket.name,noMarkerPacket.layout,noMarkerPacket.code,db);
    auto withoutRoot=makePreviewFormObject(authoredWithout);
    auto* savedMarker=authoredWithout.findChild<QToolButton*>("access-current-record-marker",Qt::FindDirectChildrenOnly);
    assert(savedMarker&&savedMarker->isHidden()&&!withoutRoot->member("RecordSelectors",{}).truthy()&&!withoutRoot->member("NavigationButtons",{}).truthy());
    assert(authoredWithout.close());
}

void testNativeDigitAutoTab() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-digit-autotab");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE AutoTabRows(ID INTEGER4 PRIMARY KEY, Code TEXT, Other TEXT)"));
    assert(sql.exec("INSERT INTO AutoTabRows VALUES(1,'123','stay')"));sql.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="AutoTabRows"
Begin Section
Begin TextBox
Name ="Code"
ControlSource ="Code"
InputMask ="00099"
AutoTab =NotDefault
TabIndex =0
BeforeUpdate ="[Event Procedure]"
Width =1800
Height =300
End
Begin TextBox
Name ="Other"
ControlSource ="Other"
TabIndex =1
Top =400
Width =1800
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub Code_BeforeUpdate(Cancel As Integer)
If Me.Tag="cancel" Then Cancel=1
End Sub
Sub DisableAutoTab()
Me.Code.AutoTab=False
End Sub
)VBA";
    AccessFormPreview preview("Digit AutoTab",source,code,db);
    preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto control=root->objectMember("Code",{}).object;
    auto* editor=preview.findChild<QLineEdit*>("access-control-Code");
    auto* other=preview.findChild<QLineEdit*>("access-control-Other");
    assert(editor&&other&&control->member("AutoTab",{}).truthy());
    assert(!root->objectMember("Other",{}).object->member("AutoTab",{}).truthy());
    editor->setFocus();editor->selectAll();QTest::keyClicks(editor,"456");QApplication::processEvents();
    assert(editor->text()=="456"&&editor->hasFocus());
    QTest::keyClicks(editor,"78");QApplication::processEvents();QTest::qWait(10);
    if(!(editor->text()=="45678"&&other->hasFocus()&&root->item("Code").asText()=="45678"))
        qWarning("AutoTab synthetic probe: text=%s focus=%s value=%s autotab=%d digits=%d user=%d",qPrintable(editor->text()),
            qPrintable(QApplication::focusWidget()?QApplication::focusWidget()->objectName():QString("none")),
            root->item("Code").asText().c_str(),editor->property("la_access_auto_tab").toBool(),
            editor->property("la_digit_mask_capacity").toInt(),editor->property("la_digit_mask_user_edit").toBool());
    assert(editor->text()=="45678"&&other->hasFocus()&&root->item("Code").asText()=="45678");
    root->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT Code,Other FROM AutoTabRows WHERE ID=1")&&sql.next()&&sql.value(0).toString()=="45678"&&sql.value(1).toString()=="stay");sql.finish();
    editor->setFocus();QApplication::processEvents();
    control->assign("Text",VbaValue::string("98765"));QApplication::processEvents();
    assert(editor->hasFocus()&&editor->text()=="98765");
    root->assign("Dirty",VbaValue::logical(false));
    root->assign("Tag",VbaValue::string("cancel"));editor->setFocus();editor->selectAll();QTest::keyClicks(editor,"11223");QApplication::processEvents();
    assert(editor->text()=="11223"&&editor->hasFocus()&&preview.hasUnsavedChanges());
    assert(sql.exec("SELECT Code FROM AutoTabRows WHERE ID=1")&&sql.next()&&sql.value(0).toString()=="98765");sql.finish();
    root->member("Undo",{});assert(editor->text()=="98765");
    root->assign("Tag",VbaValue::string(""));
    std::vector<VbaValue> none;assert(preview.executeProcedure("DisableAutoTab",none).status==VbaExecutionStatus::Completed);
    assert(!control->member("AutoTab",{}).truthy());
    editor->setFocus();editor->selectAll();QTest::keyClicks(editor,"55555");QApplication::processEvents();
    assert(editor->hasFocus()&&editor->text()=="55555");
    root->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT COUNT(*),Code FROM AutoTabRows")&&sql.next()&&sql.value(0).toInt()==1&&sql.value(1).toString()=="55555");sql.finish();
    assert(preview.close());
}

void testNativeRequiredDigitMasks() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-required-digit-mask");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE MaskRows(ID INTEGER4 PRIMARY KEY, Code TEXT)"));
    assert(sql.exec("INSERT INTO MaskRows VALUES(1,'1234'),(2,'legacy'),(3,NULL)"));
    assert(sql.exec("CREATE TABLE MaskEvents(event TEXT)"));sql.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="MaskRows"
Begin Section
Begin TextBox
Name ="Code"
ControlSource ="Code"
InputMask ="0000"
BeforeUpdate ="[Event Procedure]"
Width =1800
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub Code_BeforeUpdate(Cancel As Integer)
CurrentDb.Execute "INSERT INTO MaskEvents VALUES('before')"
End Sub
)VBA";
    AccessFormPreview preview("Required digits",source,code,db);
    preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto control=root->objectMember("Code",{}).object;
    auto* editor=preview.findChild<QLineEdit*>("access-control-Code");
    auto* selector=preview.findChild<QComboBox*>("access-record-selector");
    assert(editor&&selector&&!editor->isReadOnly()&&editor->validator()&&editor->text()=="1234");
    const auto stored=[&](int id,const QString& expected) {
        sql.prepare("SELECT Code FROM MaskRows WHERE ID=?");sql.addBindValue(id);assert(sql.exec()&&sql.next()&&sql.value(0).toString()==expected);sql.finish();
    };
    const auto eventCount=[&]{assert(sql.exec("SELECT COUNT(*) FROM MaskEvents")&&sql.next());const auto n=sql.value(0).toInt();sql.finish();return n;};
    editor->setFocus();editor->selectAll();QTest::keyClicks(editor,"x");
    assert(editor->text()=="1234"&&!preview.hasUnsavedChanges());
    editor->selectAll();QTest::keyClicks(editor,"12");
    assert(editor->text()=="12"&&preview.hasUnsavedChanges());
    int error=0;try{root->assign("Dirty",VbaValue::logical(false));}catch(const VbaRuntimeError& failure){error=failure.number;}
    assert(error==2501&&eventCount()==0&&editor->text()=="12");stored(1,"1234");
    QTest::keyClicks(editor,"99");
    assert(editor->text()=="1299");root->assign("Dirty",VbaValue::logical(false));
    assert(eventCount()==1);stored(1,"1299");
    // Code writes bypass the typing-only rule without truncating data.
    control->assign("Value",VbaValue::string("VBA-value"));root->assign("Dirty",VbaValue::logical(false));
    assert(editor->text()=="VBA-value");stored(1,"VBA-value");
    editor->setFocus();QApplication::processEvents();
    control->assign("Text",VbaValue::string("VBA-text"));root->assign("Dirty",VbaValue::logical(false));
    assert(editor->text()=="VBA-text");stored(1,"VBA-text");
    selector->setCurrentIndex(2);assert(editor->text()=="legacy"&&!preview.hasUnsavedChanges());stored(2,"legacy");
    editor->setFocus();editor->selectAll();QTest::keyClicks(editor,"5678");root->assign("Dirty",VbaValue::logical(false));stored(2,"5678");
    selector->setCurrentIndex(3);assert(root->item("Code").kind==VbaValue::Kind::Null&&editor->text().isEmpty()&&!preview.hasUnsavedChanges());
    control->assign("InputMask",VbaValue::string("000"));assert(editor->validator()&&!editor->isReadOnly());
    editor->setFocus();QTest::keyClicks(editor,"9876");
    assert(editor->text()=="987");root->assign("Dirty",VbaValue::logical(false));stored(3,"987");
    control->assign("InputMask",VbaValue::string("00099"));
    editor->selectAll();QTest::keyClicks(editor,"12");
    error=0;try{root->assign("Dirty",VbaValue::logical(false));}catch(const VbaRuntimeError& failure){error=failure.number;}
    assert(error==2501&&editor->text()=="12");stored(3,"987");
    QTest::keyClicks(editor,"3456");assert(editor->text()=="12345");
    root->assign("Dirty",VbaValue::logical(false));stored(3,"12345");
    editor->selectAll();QTest::keyClicks(editor,"987");root->assign("Dirty",VbaValue::logical(false));stored(3,"987");
    error=0;try{control->assign("InputMask",VbaValue::string("090"));}catch(const VbaRuntimeError& failure){error=failure.number;}
    assert(error==3251&&control->member("InputMask",{}).asText()=="00099"&&editor->text()=="987");
    control->assign("InputMask",VbaValue::string(""));
    assert(!editor->validator()&&!editor->isReadOnly()&&editor->text()=="987");
    editor->setFocus();editor->selectAll();QTest::keyClicks(editor,"free");root->assign("Dirty",VbaValue::logical(false));stored(3,"free");
    assert(preview.close());
}

void testNativeControlTips() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-control-tips");db.setDatabaseName(":memory:");assert(db.open());
    const QByteArray layout=R"FORM(Begin Form
Width =4200
Begin Section
Height =1500
Begin CommandButton
Name ="TipButton"
Caption ="Open"
ControlTipText ="Original Hinweis"
Width =1600
Height =400
End
Begin TextBox
Name ="TipInput"
Top =500
ControlTipText ="Eingabe auswählen"
InputMask ="00/00"
Width =1600
Height =300
End
Begin Label
Name ="TipLabel"
Top =1000
Caption ="Label"
ControlTipText ="Beschreibung"
Width =1600
Height =300
End
End
End
)FORM";
    AccessFormPreview preview("Native ControlTipText",layout,{},db);
    preview.show();QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    const auto get=[&](const char* name){return root->objectMember(name,{}).object;};
    auto button=get("TipButton"),input=get("TipInput"),label=get("TipLabel");
    auto* buttonWidget=preview.findChild<QWidget*>("access-control-TipButton");
    auto* editWidget=preview.findChild<QWidget*>("access-control-TipInput");
    auto* labelWidget=preview.findChild<QWidget*>("access-control-TipLabel");
    assert(buttonWidget&&editWidget&&labelWidget);
    assert(button->member("ControlTipText",{}).asText()=="Original Hinweis"&&buttonWidget->toolTip()=="Original Hinweis");
    assert(label->member("ControlTipText",{}).asText()=="Beschreibung"&&labelWidget->toolTip()=="Beschreibung");
    assert(input->member("ControlTipText",{}).asText()=="Eingabe auswählen");
    const auto diagnostic=editWidget->toolTip();assert(diagnostic.contains("3251")&&diagnostic!="Eingabe auswählen");
    input->assign("ControlTipText",VbaValue::string("Neuer Eingabehinweis"));
    assert(input->member("ControlTipText",{}).asText()=="Neuer Eingabehinweis"&&editWidget->toolTip()==diagnostic);
    input->assign("InputMask",VbaValue::string(""));
    assert(editWidget->toolTip()=="Neuer Eingabehinweis");
    button->assign("ControlTipText",VbaValue::string("A <b>literal</b>"));
    assert(button->member("ControlTipText",{}).asText()=="A <b>literal</b>"&&buttonWidget->toolTip().contains("&lt;b&gt;"));
    for(const auto& [value,expected]:std::vector<std::pair<VbaValue,int>>{{VbaValue{},94},{VbaValue::string(std::string(256,'x')),5}}) {
        int failure=0;try{button->assign("ControlTipText",value);}catch(const VbaRuntimeError& error){failure=error.number;}assert(failure==expected);
        assert(button->member("ControlTipText",{}).asText()=="A <b>literal</b>");
    }
    button->assign("ControlTipText",VbaValue::string(std::string(255,'x')));
    assert(button->member("ControlTipText",{}).asText().size()==255&&buttonWidget->toolTip().size()==255);
    button->assign("ControlTipText",VbaValue::string(""));
    assert(button->member("ControlTipText",{}).asText().empty()&&buttonWidget->toolTip().isEmpty());
    assert(!preview.hasUnsavedChanges()&&preview.close());
    AccessFormPreview reopened("Native ControlTipText reopened",layout,{},db);
    auto reopenedRoot=makePreviewFormObject(reopened);
    assert(reopenedRoot->objectMember("TipButton",{}).object->member("ControlTipText",{}).asText()=="Original Hinweis");
    assert(reopened.close());
}

void testNativeConditionalLookupReference() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-conditional-lookup");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE LookupRuleRows(ID INTEGER4 PRIMARY KEY, ChoiceID INTEGER4, Note TEXT)"));assert(q.exec("INSERT INTO LookupRuleRows VALUES(1,1,'first'),(2,2,'second'),(3,NULL,'missing')"));q.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="LookupRuleRows"
DefaultView =0
ViewsAllowed =1
Width =5000
AllowAdditions =0
Begin Section
Height =1200
Begin ComboBox
Name ="Choice"
ControlSource ="ChoiceID"
RowSourceType ="Value List"
RowSource ="1;Alpha;2;Beta"
ColumnCount =2
BoundColumn =1
ColumnWidths ="0;1440"
Width =1600
Height =300
End
Begin TextBox
Name ="Note"
ControlSource ="Note"
ForeColor =0
BackColor =16777215
Top =400
Width =2600
Height =300
End
End
End
)FORM";
    AccessFormPreview preview("Bound lookup conditional operand",source,{},db);preview.show();QApplication::processEvents();
    auto root=makePreviewFormObject(preview);auto* note=preview.findChild<QLineEdit*>("access-control-Note");auto* combo=preview.findChild<QComboBox*>("access-control-Choice");auto* selector=preview.findChild<QComboBox*>("access-record-selector");assert(note&&combo&&selector);
    auto rules=root->objectMember("Note",{}).object->objectMember("FormatConditions",{}).object;
    auto rule=rules->objectMember("Add",{VbaValue::integer(1),VbaValue::missing(),VbaValue::string("[Choice] = 2")}).object;
    rule->assign("BackColor",VbaValue::longInteger(65535));
    assert(!combo->property("la_rows_loaded").toBool());
    selector->setCurrentIndex(2);QApplication::processEvents();assert(!combo->property("la_rows_loaded").toBool()&&note->palette().color(QPalette::Active,QPalette::Base)==QColor(Qt::yellow)&&!note->property("la_conditional_error").toInt());
    selector->setCurrentIndex(1);QApplication::processEvents();root->objectMember("Choice",{}).object->member("Requery",{});
    const auto state=[&](int row,int value,QString caption,QColor color){selector->setCurrentIndex(row);QApplication::processEvents();assert(root->item("Choice").asNumber()==value&&combo->currentText()==caption&&note->palette().color(QPalette::Active,QPalette::Base)==color&&!note->property("la_conditional_error").toInt());};
    state(1,1,"Alpha",Qt::white);state(2,2,"Beta",Qt::yellow);selector->setCurrentIndex(3);QApplication::processEvents();assert(root->item("Choice").kind==VbaValue::Kind::Null&&note->palette().color(QPalette::Active,QPalette::Base)==QColor(Qt::white));
    state(1,1,"Alpha",Qt::white);root->assignItem("Choice",VbaValue::integer(2));assert(root->item("Choice").asNumber()==2&&combo->currentText()=="Beta"&&note->palette().color(QPalette::Active,QPalette::Base)==QColor(Qt::yellow));root->member("Undo",{});state(1,1,"Alpha",Qt::white);
    const QJsonObject condition{{"type",1},{"expression1","[Choice] = 2"},{"font_bold",false},{"font_italic",false},{"font_underline",false},{"fore_color",0},{"back_color",65535}};
    const auto design=nativeConditionalDesign(QJsonObject{{"Note",QJsonArray{condition}}},parseAccessFormLayout(QString::fromUtf8(source)));assert(design.size()==1);
    const auto comboDesign=nativeConditionalDesign(QJsonObject{{"Choice",QJsonArray{condition}}},parseAccessFormLayout(QString::fromUtf8(source)));assert(comboDesign.size()==1);
    auto comboRules=root->objectMember("Choice",{}).object->objectMember("FormatConditions",{}).object;
    auto comboRule=comboRules->objectMember("Add",{VbaValue::integer(0),VbaValue::integer(2),VbaValue::integer(2)}).object;
    comboRule->assign("BackColor",VbaValue::longInteger(65535));comboRule->assign("FontBold",VbaValue::logical(true));assert(combo->lineEdit());
    const auto comboAppearance=[&](QColor c,bool bold){assert(combo->palette().color(QPalette::Active,QPalette::Base)==c&&combo->lineEdit()->palette().color(QPalette::Active,QPalette::Base)==c&&combo->lineEdit()->font().bold()==bold);};
    comboAppearance(Qt::white,false);state(2,2,"Beta",Qt::yellow);comboAppearance(Qt::yellow,true);state(1,1,"Alpha",Qt::white);comboAppearance(Qt::white,false);
    auto focusRule=comboRules->objectMember("Add",{VbaValue::integer(2)}).object;focusRule->assign("BackColor",VbaValue::longInteger(16711680));
    QApplication::setActiveWindow(&preview);preview.activateWindow();note->setFocus();QApplication::processEvents();comboAppearance(Qt::white,false);combo->setFocus();QApplication::processEvents();assert(QApplication::focusWidget()==combo||combo->isAncestorOf(QApplication::focusWidget()));comboAppearance(Qt::blue,false);note->setFocus();QApplication::processEvents();comboAppearance(Qt::white,false);
    assert(!preview.hasUnsavedChanges()&&preview.close());
    assert(q.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB,source_sha256 TEXT,status TEXT,format TEXT)"));q.finish();
    const QJsonObject lookup{{"type","ComboBox"},{"name","Choice"},{"control_source","ChoiceID"},{"row_source_type","Value List"},{"row_source","1;Alpha;2;Beta"},{"column_count",2},{"bound_column",1},{"column_widths","0;1440"}};
    const QJsonObject valueCondition{{"type",0},{"operator",2},{"expression1","2"},{"font_bold",true},{"font_italic",false},{"font_underline",false},{"fore_color",0},{"back_color",65535}};
    const QJsonObject def{{"table","LookupRuleRows"},{"fields",QJsonArray{"ID","Note"}},{"controls",QJsonArray{lookup}},{"conditional_formats",QJsonObject{{"Choice",QJsonArray{valueCondition}}}}};
    const QString name="Saved lookup formatting";(void)storeNativeDesign(db,"form",name,def,{});const auto stored=loadNativeStoredForm(db,name);assert(stored);AccessFormPreview saved(name,stored->layout,stored->code,db);auto* savedCombo=saved.findChild<QComboBox*>("access-control-Choice");auto* savedSelector=saved.findChild<QComboBox*>("access-record-selector");assert(savedCombo&&savedSelector&&savedCombo->property("la_conditional_design_live").toBool());savedSelector->setCurrentIndex(2);auto savedRoot=makePreviewFormObject(saved);savedRoot->objectMember("Choice",{}).object->member("Requery",{});QApplication::processEvents();assert(savedRoot->item("Choice").asNumber()==2&&savedCombo->currentText()=="Beta"&&savedCombo->lineEdit()->palette().color(QPalette::Active,QPalette::Base)==QColor(Qt::yellow)&&savedCombo->lineEdit()->font().bold());assert(saved.close());
    assert(q.exec("SELECT ChoiceID FROM LookupRuleRows ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&q.next()&&q.value(0).toInt()==2&&q.next()&&q.value(0).isNull()&&!q.next());q.finish();
    std::cout<<"Bound lookup conditional formatting: actual typed key rather than caption, textbox expression, displayed combo value and focus, navigation, Null, Undo and saved lookup design verified\n";
}

void testNativeConditionalFractionalSign() {
    using namespace linaccess;
    const NativeConditionalStyle style{true,false,false,0,65535};
    const auto negative=nativeConditionalRule(5,VbaValue::string("0"),{},style);
    const auto nonnegative=nativeConditionalRule(6,VbaValue::string("0.00"),{},style);
    for(const double n:{-0.125,-std::numeric_limits<double>::denorm_min(),-0.0,0.0,0.125,std::numeric_limits<double>::denorm_min()}) {
        assert(negative.matches(VbaValue::numeric(n))==(n<0)&&nonnegative.matches(VbaValue::numeric(n))==(n>=0));
    }
    assert(negative.matches(VbaValue::single(-0.25f)));
    const auto between=nativeConditionalRule(0,VbaValue::string("0"),VbaValue::string("0"),style);
    assert(between.matches(VbaValue::numeric(-0.0))&&!between.matches(VbaValue::numeric(0.25)));
    int failure=0;try{(void)nativeConditionalRule(5,VbaValue::string("0.1"),{},style).matches(VbaValue::numeric(0.125));}catch(const VbaRuntimeError& e){failure=e.number;}assert(failure==3251);
    for(auto invalid:{std::numeric_limits<double>::infinity(),-std::numeric_limits<double>::infinity(),std::numeric_limits<double>::quiet_NaN()}){failure=0;try{(void)negative.matches(VbaValue::numeric(invalid));}catch(const VbaRuntimeError& e){failure=e.number;}assert(failure==3251);}
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-fractional-sign");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery q(db);
    assert(q.exec("CREATE TABLE FractionRows(ID INTEGER4 PRIMARY KEY, Amount DOUBLE)"));assert(q.exec("INSERT INTO FractionRows VALUES(1,0.125)"));q.finish();
    const QByteArray source=R"FORM(Begin Form
DefaultView =0
ViewsAllowed =1
Width =5000
Begin Section
Height =1200
Begin TextBox
Name ="Total"
ControlSource ="=DSum(""Amount"",""FractionRows"")"
Enabled = NotDefault
Locked = NotDefault
ForeColor =0
BackColor =16777215
Width =2600
Height =300
End
End
End
)FORM";
    AccessFormPreview preview("Fractional sign conditions",source,{},db);auto root=makePreviewFormObject(preview);auto* widget=preview.findChild<QLineEdit*>("access-control-Total");assert(widget&&!widget->isEnabled());
    auto rules=root->objectMember("Total",{}).object->objectMember("FormatConditions",{}).object;
    auto first=rules->objectMember("Add",{VbaValue::integer(0),VbaValue::integer(5),VbaValue::integer(0)}).object;first->assign("ForeColor",VbaValue::longInteger(255));
    auto second=rules->objectMember("Add",{VbaValue::integer(0),VbaValue::integer(6),VbaValue::integer(0)}).object;second->assign("ForeColor",VbaValue::longInteger(32768));
    const auto check=[&](double value,QColor color){assert(root->item("Total").kind==VbaValue::Kind::Number&&root->item("Total").asNumber()==value&&!widget->property("la_conditional_error").toInt()&&widget->palette().color(QPalette::Disabled,QPalette::Text)==color);};
    check(0.125,QColor(0,128,0));assert(q.exec("UPDATE FractionRows SET Amount=-0.25"));q.finish();root->member("Recalc",{});check(-0.25,Qt::red);
    assert(q.exec("UPDATE FractionRows SET Amount=0"));q.finish();root->member("Recalc",{});check(0,QColor(0,128,0));
    assert(!preview.hasUnsavedChanges()&&preview.close());std::cout<<"Conditional exact zero comparisons: finite floating signs, signed zero, nonzero guard and actual cached DSum colors verified\n";
}

void testNativeDisabledLockedTextboxAppearance() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-disabled-locked-style");db.setDatabaseName(":memory:");assert(db.open());
    const QByteArray source=R"FORM(Begin Form
DefaultView =0
ViewsAllowed =1
Width =5000
Begin Section
Height =1200
Begin TextBox
Name ="Display"
ControlSource ="=30"
Enabled = NotDefault
Locked = NotDefault
ForeColor =255
BackColor =65535
Width =2600
Height =300
End
End
End
)FORM";
    AccessFormPreview preview("Disabled locked display",source,{},db);preview.show();QApplication::processEvents();
    auto root=makePreviewFormObject(preview);auto display=root->objectMember("Display",{}).object;auto* widget=preview.findChild<QLineEdit*>("access-control-Display");assert(widget&&!widget->isEnabled()&&widget->isReadOnly()&&!widget->hasFocus());
    const auto colors=[&](QColor fore,QColor back){assert(widget->palette().color(QPalette::Disabled,QPalette::Text)==fore&&widget->palette().color(QPalette::Disabled,QPalette::Base)==back);};
    colors(Qt::red,Qt::yellow);
    display->assign("Locked",VbaValue::logical(false));assert(!widget->isEnabled());colors(QApplication::palette().color(QPalette::Disabled,QPalette::Text),QApplication::palette().color(QPalette::Disabled,QPalette::Base));
    display->assign("Locked",VbaValue::logical(true));colors(Qt::red,Qt::yellow);
    auto rule=display->objectMember("FormatConditions",{}).object->objectMember("Add",{VbaValue::integer(0),VbaValue::integer(4),VbaValue::integer(20)}).object;
    rule->assign("ForeColor",VbaValue::longInteger(32768));rule->assign("BackColor",VbaValue::longInteger(16777215));colors(QColor(0,128,0),Qt::white);assert(!widget->isEnabled()&&!widget->hasFocus());
    // Changing ordinary disabled/locked state after a completed calculation
    // must not replace its matched appearance with the base colors.
    display->assign("Locked",VbaValue::logical(false));colors(QApplication::palette().color(QPalette::Disabled,QPalette::Text),QApplication::palette().color(QPalette::Disabled,QPalette::Base));
    assert(widget->palette().color(QPalette::Active,QPalette::Text)==QColor(0,128,0)&&widget->palette().color(QPalette::Active,QPalette::Base)==QColor(Qt::white));
    display->assign("Locked",VbaValue::logical(true));colors(QColor(0,128,0),Qt::white);
    display->objectMember("FormatConditions",{}).object->member("Delete",{});colors(Qt::red,Qt::yellow);
    assert(!preview.hasUnsavedChanges()&&preview.close());std::cout<<"Disabled locked Access-style textbox: normal colors, no input/focus, conditional colors and palette reset verified\n";
}

void testNativeUnboundConditionalRules() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-unbound-conditional");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE UnboundRuleData(ID INTEGER4 PRIMARY KEY, Amount INTEGER4)"));assert(q.exec("INSERT INTO UnboundRuleData VALUES(1,10),(2,20)"));q.finish();
    const QByteArray source=R"FORM(Begin Form
DefaultView =0
ViewsAllowed =1
Width =5000
Begin Section
Height =1200
Begin TextBox
Name ="Total"
ControlSource ="=DSum(""Amount"",""UnboundRuleData"")"
ForeColor =0
BackColor =16777215
Width =2600
Height =300
End
End
End
)FORM";
    AccessFormPreview preview("Unbound conditional sum",source,{},db);
    auto root=makePreviewFormObject(preview);auto* total=preview.findChild<QLineEdit*>("access-control-Total");assert(total&&!preview.hasDataSource());
    auto rules=root->objectMember("Total",{}).object->objectMember("FormatConditions",{}).object;
    auto rule=rules->objectMember("Add",{VbaValue::integer(0),VbaValue::integer(4),VbaValue::integer(20)}).object;
    rule->assign("BackColor",VbaValue::longInteger(65535));assert(root->item("Total").asNumber()==30&&total->palette().color(QPalette::Active,QPalette::Base)==QColor(Qt::yellow));
    assert(!total->property("la_conditional_error").toInt()&&!preview.hasUnsavedChanges()&&preview.close());
    auto missing=source;missing.replace("Begin Form\n","Begin Form\nRecordSource =\"MissingSource\"\n");
    AccessFormPreview unavailable("Missing source is not an unbound form",missing,{},db);int error=0;try{(void)makePreviewFormObject(unavailable)->objectMember("Total",{}).object->objectMember("FormatConditions",{});}catch(const VbaRuntimeError& e){error=e.number;}assert(error==3251&&unavailable.close());
    assert(q.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB,source_sha256 TEXT,status TEXT,format TEXT)"));q.finish();
    const QJsonObject condition{{"type",0},{"operator",4},{"expression1","20"},{"font_bold",true},{"font_italic",false},{"font_underline",false},{"fore_color",0},{"back_color",65535}};
    const QJsonObject definition{{"table",""},{"fields",QJsonArray{}},{"controls",QJsonArray{QJsonObject{{"type","TextBox"},{"name","Total"},{"control_source","=DSum(\"Amount\",\"UnboundRuleData\")"}}}},{"conditional_formats",QJsonObject{{"Total",QJsonArray{condition}}}}};
    const QString name="Saved unbound conditions";(void)storeNativeDesign(db,"form",name,definition,{});const auto stored=loadNativeStoredForm(db,name);assert(stored);AccessFormPreview reopened(name,stored->layout,stored->code,db);auto* sum=reopened.findChild<QLineEdit*>("access-control-Total");assert(sum&&sum->property("la_conditional_design_live").toBool()&&sum->palette().color(QPalette::Active,QPalette::Base)==QColor(Qt::yellow)&&reopened.close());
    assert(q.exec("SELECT sum(Amount) FROM UnboundRuleData")&&q.next()&&q.value(0).toInt()==30);q.finish();std::cout<<"Unbound conditional rules: cached DSum, missing source refused, saved unbound design and unchanged rows verified\n";
}

void testNativeConditionalFocusRules() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-focus-conditional");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE FocusRows(ID INTEGER4 PRIMARY KEY, Amount INTEGER4)"));assert(q.exec("INSERT INTO FocusRows VALUES(1,90)"));q.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="FocusRows"
DefaultView =0
ViewsAllowed =1
Width =5000
AllowAdditions =0
Begin Section
Height =1200
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
FontWeight =400
ForeColor =0
BackColor =16777215
Width =2600
Height =300
End
Begin TextBox
Name ="KeyID"
ControlSource ="ID"
Top =400
Width =2000
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(
Public Sub InstallFocus()
Dim rule As Access.FormatCondition
Set rule = Me.Amount.FormatConditions.Add(acFieldHasFocus)
rule.BackColor = 65535
rule.FontBold = True
End Sub
)VBA";
    AccessFormPreview preview("Focus conditional rules",source,code,db);preview.show();QApplication::setActiveWindow(&preview);preview.activateWindow();QApplication::processEvents();
    auto root=makePreviewFormObject(preview);auto* amount=preview.findChild<QLineEdit*>("access-control-Amount");auto* key=preview.findChild<QLineEdit*>("access-control-KeyID");assert(amount&&key);
    const auto focus=[&](QWidget* widget){widget->setFocus(Qt::OtherFocusReason);QApplication::processEvents();assert(QApplication::focusWidget()==widget);};
    const auto state=[&](QColor background,bool bold){assert(amount->palette().color(QPalette::Active,QPalette::Base)==background&&amount->font().bold()==bold&&!amount->property("la_conditional_error").toInt());};
    focus(key);std::vector<VbaValue> none;assert(preview.executeProcedure("InstallFocus",none).status==VbaExecutionStatus::Completed);
    auto rules=root->objectMember("Amount",{}).object->objectMember("FormatConditions",{}).object;
    assert(rules->member("Count",{}).asNumber()==1&&rules->member("Item",{VbaValue::integer(0)}).object->member("Type",{}).asNumber()==2);
    state(Qt::white,false);focus(amount);state(Qt::yellow,true);focus(key);state(Qt::white,false);
    auto second=rules->objectMember("Add",{VbaValue::integer(0),VbaValue::integer(2),VbaValue::integer(90)}).object;
    second->assign("BackColor",VbaValue::longInteger(16711680));state(Qt::blue,false);
    focus(amount);state(Qt::yellow,true);focus(key);state(Qt::blue,false);
    rules->member("Item",{VbaValue::integer(0)}).object->member("Modify",{VbaValue::integer(0),VbaValue::integer(2),VbaValue::integer(90)});state(Qt::yellow,true);
    rules->member("Delete",{});state(Qt::white,false);assert(!preview.hasUnsavedChanges()&&preview.close());
    assert(q.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB,source_sha256 TEXT,status TEXT,format TEXT)"));q.finish();
    const QJsonObject focusRule{{"type",2},{"font_bold",true},{"font_italic",false},{"font_underline",false},{"fore_color",0},{"back_color",65535}};
    const QJsonObject def{{"table","FocusRows"},{"fields",QJsonArray{"ID","Amount"}},{"conditional_formats",QJsonObject{{"Amount",QJsonArray{focusRule}}}}};
    const QString name="Saved focus conditions";(void)storeNativeDesign(db,"form",name,def,{});
    const auto stored=loadNativeStoredForm(db,name);assert(stored);AccessFormPreview saved(name,stored->layout,stored->code,db);saved.show();QApplication::setActiveWindow(&saved);saved.activateWindow();QApplication::processEvents();
    auto* a=saved.findChild<QLineEdit*>("access-control-Amount");auto* k=saved.findChild<QLineEdit*>("access-control-ID");assert(a&&k&&a->property("la_conditional_design_live").toBool());
    focus(k);assert(a->palette().color(QPalette::Active,QPalette::Base)==QColor(Qt::white));focus(a);assert(a->palette().color(QPalette::Active,QPalette::Base)==QColor(Qt::yellow)&&a->font().bold());focus(k);assert(a->palette().color(QPalette::Active,QPalette::Base)==QColor(Qt::white)&&!a->font().bold());assert(!saved.hasUnsavedChanges()&&saved.close());
    auto invalid=focusRule;invalid.insert("expression1","123");auto bad=def;bad.insert("conditional_formats",QJsonObject{{"Amount",QJsonArray{invalid}}});int error=0;try{(void)nativeStoredForm(name,bad,db);}catch(const VbaRuntimeError& e){error=e.number;}assert(error==5);
    assert(q.exec("SELECT Amount FROM FocusRows")&&q.next()&&q.value(0).toInt()==90&&!q.next());q.finish();
    std::cout<<"Native focus conditional rules: actual focus changes, VBA Add/Modify, first match, saved revision and base style restored, data unchanged\n";
}

void testNativeConditionalFieldValueRules() {
    using namespace linaccess;
    // Independently verify exact numeric comparisons including values
    // indistinguishable as binary floating-point doubles.
    const NativeConditionalStyle style{true,false,false,0,65535};
    for(int op=0;op<8;++op){auto rule=nativeConditionalRule(op,VbaValue::integer(3),op<2?std::optional<VbaValue>(VbaValue::integer(7)):std::nullopt,style);
        const bool expected[]={true,false,false,true,true,false,true,false};assert(rule.matches(VbaValue::integer(5))==expected[op]);}
    const auto exact=nativeConditionalRule(2,VbaValue::currency(9007199254740991LL),{},style);
    assert(exact.matches(VbaValue::currency(9007199254740991LL))&&!exact.matches(VbaValue::currency(9007199254740990LL)));
    const auto decimal=nativeConditionalRule(4,VbaValue::string("0.0000000000000000000000000001"),{},style);
    assert(decimal.matches(decimalLiteral("0.0000000000000000000000000002")));
    for(const auto& bad:{VbaValue::string("[Amount]"),VbaValue::string("1,2"),VbaValue::numeric(1.25),VbaValue::logical(true)}){
        int error=0;try{(void)nativeConditionalRule(2,bad,{},style);}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);
    }

    auto db=QSqlDatabase::addDatabase("QSQLITE","native-conditional-rules");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);assert(query.exec("CREATE TABLE ConditionalRows(ID INTEGER4 PRIMARY KEY, Amount INTEGER4)"));
    assert(query.exec("INSERT INTO ConditionalRows VALUES(1,90),(2,110),(3,220),(4,NULL)"));query.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="ConditionalRows"
DefaultView =0
ViewsAllowed =1
Width =5000
AllowAdditions =0
Begin Section
Height =1200
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
FontWeight =400
ForeColor =0
BackColor =16777215
Width =2600
Height =300
End
Begin TextBox
Name ="KeyID"
ControlSource ="ID"
Top =400
Width =2000
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(
Public Sub InstallRules()
Dim rules As Access.FormatConditions
Dim first As Access.FormatCondition
Dim second As Access.FormatCondition
Set rules = Me.Amount.FormatConditions
Set first = rules.Add(acFieldValue, acBetween, 100, 200)
first.BackColor = 65535
first.FontBold = True
Set second = rules.Add(acFieldValue, acLessThan, 120)
second.ForeColor = 255
second.FontItalic = True
End Sub
)VBA";
    AccessFormPreview preview("Native first-match conditional styles",source,code,db);preview.show();QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto control=root->objectMember("Amount",{}).object;
    auto* amount=preview.findChild<QLineEdit*>("access-control-Amount");
    auto* selector=preview.findChild<QComboBox*>("access-record-selector");assert(amount&&selector);
    std::vector<VbaValue> none;const auto install=preview.executeProcedure("InstallRules",none);
    if(install.status!=VbaExecutionStatus::Completed)std::cerr<<"Conditional VBA error "<<install.errorNumber<<" line "<<install.line<<'\n';
    assert(install.status==VbaExecutionStatus::Completed);
    auto rules=control->objectMember("FormatConditions",{}).object;assert(rules&&rules->member("Count",{}).asNumber()==2);
    const auto appearance=[&](QColor foreground,QColor background,bool bold,bool italic){
        assert(amount->palette().color(QPalette::Active,QPalette::Text)==foreground&&amount->palette().color(QPalette::Active,QPalette::Base)==background);
        assert(amount->font().bold()==bold&&amount->font().italic()==italic&&amount->property("la_conditional_error").toInt()==0);
    };
    const QColor black(0,0,0),white(255,255,255),red(255,0,0),yellow(255,255,0);
    const auto record=[&](int row){selector->setCurrentIndex(row+1);QApplication::processEvents();assert(root->item("KeyID").asNumber()==row+1&&!preview.hasUnsavedChanges());};
    appearance(red,white,false,true);assert(root->item("Amount").asNumber()==90);
    record(1);appearance(black,yellow,true,false);assert(root->item("Amount").asNumber()==110);
    record(2);appearance(black,white,false,false);
    root->assignItem("Amount",VbaValue::longInteger(115));assert(preview.hasUnsavedChanges());appearance(black,yellow,true,false);
    root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&root->item("Amount").asNumber()==220);appearance(black,white,false,false);
    record(3);assert(root->item("Amount").kind==VbaValue::Kind::Null);appearance(black,white,false,false);
    record(1);
    auto first=rules->objectMember("Item",{VbaValue::integer(0)}).object;
    assert(first->member("Expression1",{}).asNumber()==100&&first->member("Expression2",{}).asNumber()==200);
    first->member("Modify",{VbaValue::integer(0),VbaValue::integer(4),VbaValue::integer(130)});
    appearance(red,white,false,true);
    auto third=rules->objectMember("Add",{VbaValue::integer(0),VbaValue::integer(2),VbaValue::integer(110)}).object;
    assert(third&&rules->member("Count",{}).asNumber()==3);
    int failure=0;try{(void)rules->member("Add",{VbaValue::integer(0),VbaValue::integer(2),VbaValue::integer(110)});}catch(const VbaRuntimeError& e){failure=e.number;}
    assert(failure==3251&&rules->member("Count",{}).asNumber()==3);
    rules->member("Delete",{});assert(rules->member("Count",{}).asNumber()==0);appearance(black,white,false,false);
    failure=0;try{(void)first->member("Type",{});}catch(const VbaRuntimeError& e){failure=e.number;}assert(failure==3420);
    assert(query.exec("SELECT Amount FROM ConditionalRows ORDER BY ID")&&query.next()&&query.value(0).toInt()==90&&query.next()&&query.value(0).toInt()==110&&query.next()&&query.value(0).toInt()==220&&query.next()&&query.value(0).isNull()&&!query.next());query.finish();
    assert(preview.close());
    auto opaque=source;opaque.replace("ControlSource =\"Amount\"","ControlSource =\"Amount\"\nConditionalFormat = Begin\n0x0102\nEnd");
    AccessFormPreview original("Opaque rules remain untouched",opaque,{},db);
    failure=0;try{auto c=makePreviewFormObject(original)->objectMember("Amount",{}).object;(void)c->objectMember("FormatConditions",{});}catch(const VbaRuntimeError& e){failure=e.number;}assert(failure==3251&&original.close());
    std::cout<<"Native numeric FormatConditions: VBA creation, first-match styles, navigation, Undo, limits and opaque-source refusal verified\n";
}

void testNativeConditionalExpressionRules() {
    using namespace linaccess;
    const NativeConditionalStyle style{false,true,false,255,16777215};
    const auto expression=nativeConditionalExpression(VbaValue::string(" [Betrag netto] <= 120.5 "),style);
    assert(expression.type==1&&expression.expressionControl=="Betrag netto"&&expression.first.asText()==" [Betrag netto] <= 120.5 ");
    assert(expression.matches(decimalLiteral("120.5"))&&!expression.matches(decimalLiteral("120.5001"))&&!expression.matches(VbaValue{}));
    const auto isNull=nativeConditionalExpression(VbaValue::string("IsNull ( [Amount] )"),style);
    const auto notNull=nativeConditionalExpression(VbaValue::string("Not ISNULL([Amount])"),style);
    assert(isNull.matches(VbaValue{})&&!isNull.matches(VbaValue::integer(0))&&!notNull.matches(VbaValue{})&&notNull.matches(VbaValue::integer(0)));
    for(const auto& value:{VbaValue::string(""),VbaValue::string("Österreich"),VbaValue::empty(),VbaValue::numeric(-0.125),VbaValue::single(1.25f),VbaValue::dateSerial(45678.5),VbaValue::logical(false)})assert(!isNull.matches(value)&&notNull.matches(value));
    for(const auto& unproven:{VbaValue::errorValue(13),VbaValue::missing(),VbaValue::byteArray({1,2})}){int error=0;try{(void)notNull.matches(unproven);}catch(const VbaRuntimeError& e){error=e.number;}assert(error==3251);}
    for(const std::string bad:{"Rnd() > 0","[Amount]+1 > 0","[Amount] <= [Limit]","[Amount] <= 120 Or True","IsNull([Amount]) Or True","Not [Amount] <= 3","[Amount] = 1,2","[A[B] = 1","[Amount] = 1e5"}){
        int error=0;try{(void)nativeConditionalExpression(VbaValue::string(bad),style);}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);
    }
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-conditional-expressions");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);assert(query.exec("CREATE TABLE ExpressionRows(ID INTEGER4 PRIMARY KEY, Amount INTEGER4, Note TEXT)"));
    assert(query.exec("INSERT INTO ExpressionRows VALUES(1,110,'alpha'),(2,220,'beta'),(3,NULL,'gamma')"));query.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="ExpressionRows"
DefaultView =0
ViewsAllowed =1
Width =5000
AllowAdditions =0
Begin Section
Height =1500
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
Width =1600
Height =300
End
Begin TextBox
Name ="Note"
ControlSource ="Note"
FontWeight =400
ForeColor =0
BackColor =16777215
Top =400
Width =2600
Height =300
End
Begin TextBox
Name ="KeyID"
ControlSource ="ID"
Top =800
Width =2000
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(
Public Sub InstallExpressions()
Dim rules As Access.FormatConditions
Dim condition As Access.FormatCondition
Set rules = Me.Note.FormatConditions
Set condition = rules.Add(Type:=acExpression, Expression1:="[Amount] <= 120")
condition.ForeColor = 255
condition.FontBold = True
Set condition = rules.Add(acExpression, , "IsNull([Amount])")
condition.BackColor = 65535
End Sub
)VBA";
    AccessFormPreview preview("Native conditional referenced values",source,code,db);preview.show();QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto noteControl=root->objectMember("Note",{}).object;
    auto* note=preview.findChild<QLineEdit*>("access-control-Note");
    auto* selector=preview.findChild<QComboBox*>("access-record-selector");assert(note&&selector);
    std::vector<VbaValue> none;const auto install=preview.executeProcedure("InstallExpressions",none);
    if(install.status!=VbaExecutionStatus::Completed)std::cerr<<"Conditional expression VBA error "<<install.errorNumber<<" line "<<install.line<<'\n';
    assert(install.status==VbaExecutionStatus::Completed);
    auto rules=noteControl->objectMember("FormatConditions",{}).object;assert(rules&&rules->member("Count",{}).asNumber()==2);
    const QColor black(0,0,0),white(255,255,255),red(255,0,0),yellow(255,255,0);
    const auto appearance=[&](QColor foreground,QColor background,bool bold,const QString& value){
        assert(note->palette().color(QPalette::Active,QPalette::Text)==foreground&&note->palette().color(QPalette::Active,QPalette::Base)==background);
        assert(note->font().bold()==bold&&note->property("la_conditional_error").toInt()==0&&note->text()==value);
    };
    const auto record=[&](int row){selector->setCurrentIndex(row+1);QApplication::processEvents();assert(root->item("KeyID").asNumber()==row+1&&!preview.hasUnsavedChanges());};
    appearance(red,white,true,"alpha");
    record(1);appearance(black,white,false,"beta");
    root->assignItem("Amount",VbaValue::longInteger(115));assert(preview.hasUnsavedChanges());appearance(red,white,true,"beta");
    root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&root->item("Amount").asNumber()==220);appearance(black,white,false,"beta");
    record(2);appearance(black,yellow,false,"gamma");
    auto first=rules->objectMember("Item",{VbaValue::integer(0)}).object;
    assert(first->member("Type",{}).asNumber()==1&&first->member("Expression1",{}).asText()=="[Amount] <= 120"&&first->member("Expression2",{}).kind==VbaValue::Kind::Null);
    int failure=0;try{(void)first->member("Operator",{});}catch(const VbaRuntimeError& e){failure=e.number;}assert(failure==3251);
    const auto addInvalid=[&](std::string value,int expected){
        int error=0;try{(void)rules->member("Add",{VbaValue::integer(1),VbaValue::missing(),VbaValue::string(std::move(value))});}catch(const VbaRuntimeError& e){error=e.number;}
        assert(error==expected&&rules->member("Count",{}).asNumber()==2);
    };
    addInvalid("[Missing] = 1",2465);addInvalid("[Note] = 1",3251);addInvalid("[Amount]+1 > 0",3251);
    failure=0;try{(void)rules->member("Add",{VbaValue::integer(0),VbaValue::integer(2),VbaValue::integer(1)});}catch(const VbaRuntimeError& e){failure=e.number;}assert(failure==3251&&rules->member("Count",{}).asNumber()==2);
    failure=0;try{first->member("Modify",{VbaValue::integer(1),VbaValue::missing(),VbaValue::string("[Missing] = 1")});}catch(const VbaRuntimeError& e){failure=e.number;}assert(failure==2465&&first->member("Expression1",{}).asText()=="[Amount] <= 120");
    first->member("Modify",{VbaValue::integer(1),VbaValue::integer(99),VbaValue::string("[KeyID] >= 2"),VbaValue::string("ignored")});
    // First match wins, even when the second IsNull condition is also true.
    appearance(red,white,true,"gamma");
    record(0);appearance(black,white,false,"alpha");
    rules->member("Delete",{});assert(rules->member("Count",{}).asNumber()==0);
    assert(query.exec("SELECT Amount,Note FROM ExpressionRows ORDER BY ID")&&query.next()&&query.value(0).toInt()==110&&query.value(1).toString()=="alpha"&&query.next()&&query.value(0).toInt()==220&&query.value(1).toString()=="beta"&&query.next()&&query.value(0).isNull()&&query.value(1).toString()=="gamma"&&!query.next());query.finish();
    assert(preview.close());
    std::cout<<"Native conditional expressions: named and omitted arguments, cross-control formatting, IsNull, first-match and guarded mutations verified\n";
}

void testNativeConditionalTextReferences() {
    using namespace linaccess;
    const NativeConditionalStyle style{false,false,false,0,8421504};
    const auto text=nativeConditionalExpression(VbaValue::string(R"EXPR([Mode]="PRICE")EXPR"),style);
    assert(text.type==1&&text.textComparison()&&text.matches(VbaValue::string("price"))&&!text.matches(VbaValue{}));
    const auto quote=nativeConditionalExpression(VbaValue::string(R"EXPR([Mode]="A""B")EXPR"),style);
    assert(quote.matches(VbaValue::string("a\"b"))&&!quote.matches(VbaValue::string("ab")));
    const auto empty=nativeConditionalExpression(VbaValue::string(R"EXPR([Mode]="")EXPR"),style);
    assert(empty.matches(VbaValue::empty())&&empty.matches(VbaValue::string(""))&&!empty.matches(VbaValue{}));
    const auto different=nativeConditionalExpression(VbaValue::string(R"EXPR([Mode]<>"PRICE")EXPR"),style);
    assert(different.matches(VbaValue::string("qty"))&&!different.matches(VbaValue::string("Price"))&&!different.matches(VbaValue{}));
    for(const std::string bad:{R"EXPR([Mode]>"A")EXPR",R"EXPR([Mode]="A" & "B")EXPR",R"EXPR([Mode]="Ä")EXPR"}){
        int error=0;try{(void)nativeConditionalExpression(VbaValue::string(bad),style);}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);
    }
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-conditional-text");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);assert(query.exec("CREATE TABLE TextConditionRows(ID INTEGER4 PRIMARY KEY, Amount INTEGER4, Note TEXT)"));
    assert(query.exec("INSERT INTO TextConditionRows VALUES(1,1,'alpha'),(2,9,'beta')"));query.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="TextConditionRows"
DefaultView =0
ViewsAllowed =1
Width =5000
AllowAdditions =0
Begin Section
Height =2400
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
Width =1600
Height =300
End
Begin TextBox
Name ="Note"
ControlSource ="Note"
FontWeight =400
ForeColor =0
BackColor =16777215
Top =400
Width =2600
Height =300
End
Begin TextBox
Name ="KeyID"
ControlSource ="ID"
Top =800
Width =2000
Height =300
End
Begin TextBox
Name ="ColourOpt"
ControlSource ="=IIf([Amount]=[KeyID],\"GRAU\",\"WEISS\")"
Visible =NotDefault
Locked =NotDefault
TabStop =NotDefault
Top =1200
Width =2000
Height =300
End
Begin TextBox
Name ="Mode"
Top =1600
Width =2000
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(
Public Sub InstallTextRules()
Dim rules As Access.FormatConditions
Dim condition As Access.FormatCondition
Set rules = Me.Note.FormatConditions
Set condition = rules.Add(acExpression, , "[ColourOpt]=""GRAU""")
condition.BackColor = 8421504
Set condition = rules.Add(acExpression, , "[Mode]=""PRICE""")
condition.ForeColor = 255
End Sub
)VBA";
    AccessFormPreview preview("Native cached conditional texts",source,code,db);preview.show();QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto noteControl=root->objectMember("Note",{}).object;
    auto* note=preview.findChild<QLineEdit*>("access-control-Note");
    auto* colour=preview.findChild<QLineEdit*>("access-control-ColourOpt");
    auto* selector=preview.findChild<QComboBox*>("access-record-selector");assert(note&&colour&&selector&&colour->isHidden());
    assert(root->item("ColourOpt").asText()=="GRAU");
    std::vector<VbaValue> none;const auto install=preview.executeProcedure("InstallTextRules",none);
    if(install.status!=VbaExecutionStatus::Completed)std::cerr<<"Conditional text VBA error "<<install.errorNumber<<" line "<<install.line<<'\n';
    assert(install.status==VbaExecutionStatus::Completed);
    auto rules=noteControl->objectMember("FormatConditions",{}).object;assert(rules&&rules->member("Count",{}).asNumber()==2);
    const QColor black(0,0,0),white(255,255,255),red(255,0,0),gray(128,128,128);
    const auto appearance=[&](QColor foreground,QColor background,const QString& value){
        assert(note->palette().color(QPalette::Active,QPalette::Text)==foreground&&note->palette().color(QPalette::Active,QPalette::Base)==background);
        assert(note->property("la_conditional_error").toInt()==0&&note->text()==value);
    };
    appearance(black,gray,"alpha");
    root->assignItem("Mode",VbaValue::string("price"));
    assert(!preview.hasUnsavedChanges());appearance(black,gray,"alpha"); // first rule wins
    selector->setCurrentIndex(2);QApplication::processEvents();assert(root->item("KeyID").asNumber()==2&&root->item("ColourOpt").asText()=="WEISS");
    // Unbound control state is explicitly assigned, not inferred from navigation.
    root->assignItem("Mode",VbaValue::string("price"));appearance(red,white,"beta");
    root->assignItem("Amount",VbaValue::longInteger(2));assert(root->item("ColourOpt").asText()=="GRAU"&&preview.hasUnsavedChanges());appearance(black,gray,"beta");
    root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&root->item("Amount").asNumber()==9&&root->item("ColourOpt").asText()=="WEISS");
    root->assignItem("Mode",VbaValue::string("price"));appearance(red,white,"beta");
    root->assignItem("Mode",VbaValue::string("qty"));appearance(black,white,"beta");
    auto first=rules->objectMember("Item",{VbaValue::integer(0)}).object;
    assert(first->member("Expression1",{}).asText()==R"EXPR([ColourOpt]="GRAU")EXPR");
    int failure=0;try{first->member("Modify",{VbaValue::integer(1),VbaValue::missing(),VbaValue::string(R"EXPR([Amount]="9")EXPR")});}catch(const VbaRuntimeError& error){failure=error.number;}
    assert(failure==3251&&first->member("Expression1",{}).asText()==R"EXPR([ColourOpt]="GRAU")EXPR");
    assert(query.exec("SELECT Amount,Note FROM TextConditionRows ORDER BY ID")&&query.next()&&query.value(0).toInt()==1&&query.value(1).toString()=="alpha"&&query.next()&&query.value(0).toInt()==9&&query.value(1).toString()=="beta"&&!query.next());query.finish();
    assert(preview.close());
    std::cout<<"Native conditional texts: cached calculated and unbound references, first-match, Undo and exact source text verified\n";
}


void testNativeConditionalCalculatedNumbers() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-conditional-calculated-numeric");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);assert(query.exec("CREATE TABLE CalculatedConditionRows(ID INTEGER4 PRIMARY KEY, Amount CURRENCY_TICKS, Note TEXT)"));
    assert(query.exec("INSERT INTO CalculatedConditionRows VALUES(1,50001,'A'),(2,49999,'B'),(3,NULL,'C')"));query.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="CalculatedConditionRows"
DefaultView =0
ViewsAllowed =1
Width =5000
AllowAdditions =0
Begin Section
Height =1600
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
Width =1600
Height =300
End
Begin TextBox
Name ="Twice"
ControlSource ="=[Amount]*2"
ForeColor =0
BackColor =16777215
Width =1600
Top =400
Height =300
End
Begin TextBox
Name ="Note"
ControlSource ="Note"
ForeColor =0
BackColor =16777215
Width =1600
Top =800
Height =300
End
Begin TextBox
Name ="KeyID"
ControlSource ="ID"
Top =1200
Width =1600
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(
Public Sub InstallCalculatedRules()
Dim first As Access.FormatCondition
Dim second As Access.FormatCondition
Dim third As Access.FormatCondition
Set first = Me.Twice.FormatConditions.Add(acFieldValue, acGreaterThan, 10)
first.BackColor = 65535
Set second = Me.Note.FormatConditions.Add(acExpression, , "[Twice] <= 10")
second.ForeColor = 255
Set third = Me.Note.FormatConditions.Add(acExpression, , "IsNull([Twice])")
third.BackColor = 65280
End Sub
)VBA";
    AccessFormPreview preview("Calculated numeric reference",source,code,db);preview.show();QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto* twice=preview.findChild<QLineEdit*>("access-control-Twice");auto* note=preview.findChild<QLineEdit*>("access-control-Note");auto* selector=preview.findChild<QComboBox*>("access-record-selector");
    assert(twice&&note&&selector&&preview.hasDataSource());
    std::vector<VbaValue> args;const auto install=preview.executeProcedure("InstallCalculatedRules",args);
    if(install.status!=VbaExecutionStatus::Completed)std::cerr<<"Calculated numeric rule setup error "<<install.errorNumber<<" line "<<install.line<<'\n';
    assert(install.status==VbaExecutionStatus::Completed);
    const auto state=[&](bool high,bool low,bool null){
        assert(twice->palette().color(QPalette::Active,QPalette::Base)==(high?QColor(Qt::yellow):QColor(Qt::white)));
        assert(note->palette().color(QPalette::Active,QPalette::Text)==(low?QColor(Qt::red):QColor(Qt::black)));
        assert(note->palette().color(QPalette::Active,QPalette::Base)==(null?QColor(Qt::green):QColor(Qt::white)));
        assert(!twice->property("la_conditional_error").toInt()&&!note->property("la_conditional_error").toInt());
    };
    const auto value=[&](qlonglong units){const auto current=root->item("Twice");assert(current.kind==VbaValue::Kind::Currency&&current.currencyUnits==units);};
    state(true,false,false);value(100002);
    selector->setCurrentIndex(2);QApplication::processEvents();assert(root->item("KeyID").asNumber()==2);state(false,true,false);value(99998);
    root->assignItem("Amount",VbaValue::currency(60000));state(true,false,false);value(120000);assert(preview.hasUnsavedChanges());
    root->member("Undo",{});state(false,true,false);value(99998);assert(!preview.hasUnsavedChanges());
    selector->setCurrentIndex(3);QApplication::processEvents();assert(root->item("KeyID").asNumber()==3);state(false,false,true);assert(root->item("Twice").kind==VbaValue::Kind::Null);
    selector->setCurrentIndex(1);QApplication::processEvents();state(true,false,false);value(100002);
    assert(query.exec("SELECT Amount FROM CalculatedConditionRows ORDER BY ID")&&query.next()&&query.value(0).toLongLong()==50001&&query.next()&&query.value(0).toLongLong()==49999&&query.next()&&query.value(0).isNull()&&!query.next());query.finish();
    assert(preview.close());
    std::cout<<"Native calculated numeric conditions: actual Currency cache, field-value and cross-control styles, Null, navigation and Undo verified\n";
}


void testNativeConditionalFieldText() {
    using namespace linaccess;
    const NativeConditionalStyle style{false,false,false,0,16777215};
    const auto quote=nativeConditionalRule(2,VbaValue::string(R"EXPR("A""B")EXPR"),{},style);
    assert(quote.type==0&&quote.textComparison()&&quote.matches(VbaValue::string("a\"b"))&&!quote.matches(VbaValue::string("AB"))&&!quote.matches(VbaValue{}));
    const auto empty=nativeConditionalRule(2,VbaValue::string(R"EXPR("")EXPR"),{},style);
    assert(empty.matches(VbaValue::string(""))&&empty.matches(VbaValue::empty())&&!empty.matches(VbaValue{}));
    const auto numericText=nativeConditionalRule(2,VbaValue::string(R"EXPR("100")EXPR"),{},style);
    assert(numericText.matches(VbaValue::string("100")));int error=0;try{(void)numericText.matches(VbaValue::integer(100));}catch(const VbaRuntimeError& e){error=e.number;}assert(error==3251);
    for(const std::string bad:{R"EXPR("A" & "B")EXPR",R"EXPR("A)EXPR",R"EXPR("Ä")EXPR","Seattle"}){
        error=0;try{(void)nativeConditionalRule(2,VbaValue::string(bad),{},style);}catch(const VbaRuntimeError& e){error=e.number;}assert(error==3251);
    }
    error=0;try{(void)nativeConditionalRule(4,VbaValue::string(R"EXPR("Seattle")EXPR"),{},style);}catch(const VbaRuntimeError& e){error=e.number;}assert(error==3251);
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-conditional-field-text");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);assert(query.exec("CREATE TABLE CityConditionRows(ID INTEGER4 PRIMARY KEY,City TEXT,Stamp DATETIME,Wide REAL)"));
    assert(query.exec("INSERT INTO CityConditionRows VALUES(1,'Seattle','2026-12-31 13:45:00',-0.125),(2,'seattle',NULL,NULL),(3,'Portland','2027-01-01 08:15:00',0.0),(4,'',NULL,1.25),(5,NULL,NULL,NULL),(6,'A\"B','2027-01-02 09:00:00',2.5)"));query.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="CityConditionRows"
DefaultView =0
ViewsAllowed =1
Width =5000
AllowAdditions =0
Begin Section
Height =1800
Begin TextBox
Name ="City"
ControlSource ="City"
ForeColor =0
BackColor =16777215
Width =2600
Height =300
End
Begin TextBox
Name ="KeyID"
ControlSource ="ID"
Top =400
Width =1600
Height =300
End
Begin TextBox
Name ="Stamp"
ControlSource ="Stamp"
Top =800
Width =2600
Height =300
End
Begin TextBox
Name ="Wide"
ControlSource ="Wide"
Top =1200
Width =2600
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(
Public Sub InstallFieldTextRules()
Dim rules As Access.FormatConditions
Dim first As Access.FormatCondition
Dim second As Access.FormatCondition
Set rules = Me.City.FormatConditions
Set first = rules.Add(acFieldValue, acEqual, """Seattle""")
first.ForeColor = 255
Set second = rules.Add(acFieldValue, acNotEqual, """Seattle""")
second.BackColor = 65280
End Sub
)VBA";
    AccessFormPreview preview("Text field value conditions",source,code,db);preview.show();QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto* city=preview.findChild<QLineEdit*>("access-control-City");auto* selector=preview.findChild<QComboBox*>("access-record-selector");assert(city&&selector);
    std::vector<VbaValue> args;const auto install=preview.executeProcedure("InstallFieldTextRules",args);
    if(install.status!=VbaExecutionStatus::Completed)std::cerr<<"Field text rule setup error "<<install.errorNumber<<" line "<<install.line<<'\n';
    assert(install.status==VbaExecutionStatus::Completed);
    const auto state=[&](bool equal,bool different){
        assert(city->palette().color(QPalette::Active,QPalette::Text)==(equal?QColor(Qt::red):QColor(Qt::black)));
        assert(city->palette().color(QPalette::Active,QPalette::Base)==(different?QColor(Qt::green):QColor(Qt::white)));
        assert(!city->property("la_conditional_error").toInt());
    };
    const auto record=[&](int row){selector->setCurrentIndex(row+1);QApplication::processEvents();assert(root->item("KeyID").asNumber()==row+1&&!preview.hasUnsavedChanges());};
    state(true,false);record(1);state(true,false);record(2);state(false,true);
    root->assignItem("City",VbaValue::string("SEATTLE"));state(true,false);assert(preview.hasUnsavedChanges());
    root->member("Undo",{});state(false,true);assert(!preview.hasUnsavedChanges());
    record(3);state(false,true);record(4);state(false,false);record(5);state(false,true);
    auto rules=root->objectMember("City",{}).object->objectMember("FormatConditions",{}).object;
    assert(rules->member("Count",{}).asNumber()==2);auto first=rules->objectMember("Item",{VbaValue::integer(0)}).object;
    assert(first->member("Expression1",{}).asText()==R"EXPR("Seattle")EXPR");
    first->member("Modify",{VbaValue::integer(0),VbaValue::integer(2),VbaValue::string(R"EXPR("A""B")EXPR")});
    state(true,false);assert(first->member("Expression1",{}).asText()==R"EXPR("A""B")EXPR");
    rules->member("Delete",{});
    auto nullRule=rules->objectMember("Add",{VbaValue::integer(1),VbaValue::missing(),VbaValue::string("IsNull([City])")}).object;
    auto nonnullRule=rules->objectMember("Add",{VbaValue::integer(1),VbaValue::missing(),VbaValue::string("Not IsNull([City])")}).object;
    nullRule->assign("ForeColor",VbaValue::integer(255));nonnullRule->assign("BackColor",VbaValue::longInteger(65280));
    record(3);assert(root->item("City").kind==VbaValue::Kind::Text&&root->item("City").asText().empty());state(false,true);
    record(4);assert(root->item("City").kind==VbaValue::Kind::Null);state(true,false);
    root->assignItem("City",VbaValue::string("Österreich"));assert(preview.hasUnsavedChanges());state(false,true);
    root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&root->item("City").kind==VbaValue::Kind::Null);state(true,false);
    record(5);state(false,true);
    for(const std::string name:{"Stamp","Wide"}){
        auto collection=root->objectMember(name,{}).object->objectMember("FormatConditions",{}).object;
        auto missing=collection->objectMember("Add",{VbaValue::integer(1),VbaValue::missing(),VbaValue::string("IsNull(["+name+"])")}).object;
        auto present=collection->objectMember("Add",{VbaValue::integer(1),VbaValue::missing(),VbaValue::string("Not IsNull(["+name+"])")}).object;
        missing->assign("ForeColor",VbaValue::integer(255));present->assign("BackColor",VbaValue::longInteger(65280));
    }
    const auto typedState=[&](const char* name,bool missing){auto* widget=preview.findChild<QLineEdit*>("access-control-"+QString(name));assert(widget&&!widget->property("la_conditional_error").toInt());assert(widget->palette().color(QPalette::Active,QPalette::Text)==(missing?QColor(Qt::red):QColor(Qt::black)));assert(widget->palette().color(QPalette::Active,QPalette::Base)==(missing?QColor(Qt::white):QColor(Qt::green)));};
    record(0);assert(root->item("Stamp").kind==VbaValue::Kind::Date&&root->item("Wide").asNumber()==-0.125);typedState("Stamp",false);typedState("Wide",false);
    record(1);assert(root->item("Stamp").kind==VbaValue::Kind::Null&&root->item("Wide").kind==VbaValue::Kind::Null);typedState("Stamp",true);typedState("Wide",true);
    record(2);assert(root->item("Wide").asNumber()==0);typedState("Stamp",false);typedState("Wide",false);
    root->assignItem("Wide",VbaValue{});assert(preview.hasUnsavedChanges());typedState("Wide",true);root->member("Undo",{});typedState("Wide",false);assert(!preview.hasUnsavedChanges());
    assert(query.exec("SELECT Stamp,Wide FROM CityConditionRows WHERE ID=3")&&query.next()&&!query.value(0).isNull()&&query.value(1).toDouble()==0&&!query.next());query.finish();
    assert(query.exec("SELECT City FROM CityConditionRows ORDER BY ID")&&query.next()&&query.value(0).toString()=="Seattle"&&query.next()&&query.value(0).toString()=="seattle"&&query.next()&&query.value(0).toString()=="Portland"&&query.next()&&query.value(0).toString().isEmpty()&&!query.value(0).isNull()&&query.next()&&query.value(0).isNull()&&query.next()&&query.value(0).toString()=="A\"B"&&!query.next());query.finish();
    assert(preview.close());
    std::cout<<"Native field-value text conditions: quoted literals, case-insensitive equality, Null/empty, VBA Modify and Undo verified\n";
}


void testNativeStoredConditionalDesign() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-stored-conditional-design");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE NativeConditionRows(ID INTEGER4 PRIMARY KEY, Amount INTEGER4, City TEXT)"));
    assert(query.exec("INSERT INTO NativeConditionRows VALUES(1,90,'Seattle'),(2,110,'seattle'),(3,120,'Portland')"));
    assert(query.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB,source_sha256 TEXT,status TEXT,format TEXT)"));query.finish();
    const QJsonObject high{{"type",0},{"operator",4},{"expression1","100"},{"font_bold",true},{"font_italic",false},{"font_underline",false},{"fore_color",0},{"back_color",65535}};
    auto numeric=high;numeric["type"]=1;numeric.remove("operator");numeric["expression1"]="[Amount] <= 100";numeric["back_color"]=16711680;numeric["fore_color"]=16777215;
    auto text=high;text["operator"]=2;text["expression1"]=R"EXPR("Seattle")EXPR";text["fore_color"]=255;text["back_color"]=16777215;
    const QJsonObject authored{{"Amount",QJsonArray{high}},{"City",QJsonArray{numeric,text}}};
    QJsonObject definition{{"table","NativeConditionRows"},{"fields",QJsonArray{"ID","Amount","City"}},{"caption","Stored conditions"},{"conditional_formats",authored}};
    const auto name=QString("Stored conditions");
    const auto initial=nativeStoredForm(name,definition,db);
    const auto marker=QByteArray(nativeConditionalDesignMarker)+char(34)+nativeConditionalDesignRevision(authored)+char(34);
    assert(initial.layout.contains(marker));
    const auto layout=parseAccessFormLayout(QString::fromUtf8(initial.layout));
    assert(std::none_of(layout.controls.cbegin(),layout.controls.cend(),[](const auto& c){return c.conditionalFormatSeen;})); // not fabricated Access binary
    const auto reject=[&](QJsonObject bad){int error=0;try{(void)nativeStoredForm(name,bad,db);}catch(const VbaRuntimeError& e){error=e.number;}assert(error!=0);};
    auto bad=definition;bad["conditional_formats"]=QJsonObject{{"Missing",QJsonArray{high}}};reject(bad);
    bad=definition;bad["conditional_formats"]=QJsonObject{{"amount",QJsonArray{high}}};reject(bad);
    bad=definition;bad["conditional_formats"]=QJsonObject{{"Amount",QJsonArray{high,high,high,high}}};reject(bad);
    auto unsafe=numeric;unsafe["expression1"]="DangerousFunction()";bad=definition;bad["conditional_formats"]=QJsonObject{{"City",QJsonArray{unsafe}}};reject(bad);
    auto missing=numeric;missing["expression1"]="[Missing] > 4";bad=definition;bad["conditional_formats"]=QJsonObject{{"City",QJsonArray{missing}}};reject(bad);
    auto unknown=high;unknown["Unexpected"]="bad";bad=definition;bad["conditional_formats"]=QJsonObject{{"Amount",QJsonArray{unknown}}};reject(bad);
    bad=definition;bad["form_options"]=QJsonObject{{"default_view",2}};reject(bad);
    const auto revision=storeNativeDesign(db,"form",name,definition,{});
    const auto saved=loadNativeStoredForm(db,name);assert(saved&&saved->layout==initial.layout&&saved->code==initial.code);
    {
        AccessFormPreview preview(name,saved->layout,saved->code,db);preview.show();QApplication::processEvents();assert(preview.hasDataSource());
        auto root=makePreviewFormObject(preview);
        auto* amount=preview.findChild<QLineEdit*>("access-control-Amount");auto* city=preview.findChild<QLineEdit*>("access-control-City");auto* selector=preview.findChild<QComboBox*>("access-record-selector");
        assert(amount&&city&&selector&&amount->property("la_conditional_design_live").toBool()&&city->property("la_conditional_design_live").toBool());
        auto rules=root->objectMember("Amount",{}).object->objectMember("FormatConditions",{}).object;
        auto cityRules=root->objectMember("City",{}).object->objectMember("FormatConditions",{}).object;
        assert(rules->member("Count",{}).asNumber()==1&&cityRules->member("Count",{}).asNumber()==2);
        const auto state=[&](bool large,bool blue,bool red){
            assert(amount->palette().color(QPalette::Active,QPalette::Base)==(large?QColor(Qt::yellow):QColor(Qt::white)));
            assert(city->palette().color(QPalette::Active,QPalette::Base)==(blue?QColor(Qt::blue):QColor(Qt::white)));
            assert(city->palette().color(QPalette::Active,QPalette::Text)==(blue?QColor(Qt::white):red?QColor(Qt::red):QColor(Qt::black)));
        };
        state(false,true,false);selector->setCurrentIndex(2);QApplication::processEvents();assert(root->item("ID").asNumber()==2);state(true,false,true);
        selector->setCurrentIndex(3);QApplication::processEvents();state(true,false,false);
        root->assignItem("Amount",VbaValue::integer(80));state(false,true,false);assert(preview.hasUnsavedChanges());
        root->member("Undo",{});state(true,false,false);assert(!preview.hasUnsavedChanges());
        rules->member("Delete",{});state(false,false,false);
        assert(rules->member("Count",{}).asNumber()==0&&preview.close());
    }
    {
        AccessFormPreview reopened(name,saved->layout,saved->code,db);
        const auto collection=makePreviewFormObject(reopened)->objectMember("Amount",{}).object->objectMember("FormatConditions",{}).object;
        assert(collection->member("Count",{}).asNumber()==1&&reopened.close());
    }
    int error=0;try{AccessFormPreview grid(name,saved->layout,saved->code,db,nullptr,false,{}, {},0,-1,{}, {},{}, {},{},3);}catch(const VbaRuntimeError& e){error=e.number;}assert(error==3251);
    auto changed=high;changed["expression1"]="200";auto next=definition;next["conditional_formats"]=QJsonObject{{"Amount",QJsonArray{changed}},{"City",QJsonArray{numeric,text}}};
    const auto nextStored=nativeStoredForm(name,next,db);assert(nextStored.layout!=initial.layout&&nextStored.code==initial.code);
    (void)storeNativeDesign(db,"form",name,next,revision);
    error=0;try{AccessFormPreview stale(name,saved->layout,saved->code,db);}catch(const VbaRuntimeError& e){error=e.number;}assert(error==3420);
    {
        AccessFormPreview updated(name,nextStored.layout,nextStored.code,db);
        auto rules=makePreviewFormObject(updated)->objectMember("Amount",{}).object->objectMember("FormatConditions",{}).object;
        assert(rules->member("Item",{VbaValue::integer(0)}).object->member("Expression1",{}).asText()=="200"&&updated.close());
    }
    assert(query.exec("SELECT Amount FROM NativeConditionRows ORDER BY ID")&&query.next()&&query.value(0).toInt()==90&&query.next()&&query.value(0).toInt()==110&&query.next()&&query.value(0).toInt()==120&&!query.next());query.finish();
    db.close();std::cout<<"Native stored conditional design: strict rule validation, persisted revision, actual styles, runtime-only deletion and stale-source refusal verified\n";
}

void testNativeConditionalReferenceEvidence() {
    using namespace linaccess;
    // Synthetic fixture, not an Access 11 observation of the original Kassa.
    const QByteArray source=R"FORM(Begin Form
RecordSource ="ConditionalRefRows"
DefaultView =0
ViewsAllowed =0
AllowAdditions =0
Width =5000
Begin Section
Height =900
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
ForeColor =0
BackColor =16777215
Width =1600
Height =300
ConditionalFormat = Begin
0x0102
End
End
Begin TextBox
Name ="CaptionText"
ControlSource ="CaptionText"
ForeColor =0
BackColor =16777215
Top =400
Width =1600
Height =300
ConditionalFormat = Begin
0x0304
End
End
Begin TextBox
Name ="KeyID"
ControlSource ="ID"
Top =750
Width =1600
Height =150
End
End
End
)FORM";
    const QString origin(64,'a'),archive(64,'b'),sourceHash=QString::fromLatin1(QCryptographicHash::hash(source,QCryptographicHash::Sha256).toHex());
    const QJsonObject baseRule{{"index",0},{"type",0},{"operator",5},
        {"expression1",QJsonObject{{"managed_type","Int32"},{"value","100"}}},{"expression2",QJsonValue::Null},
        {"fore_color",255},{"back_color",16777215},{"font_bold",true},{"font_italic",false},{"font_underline",false},{"enabled",true}};
    auto expressionRule=baseRule;expressionRule["type"]=1;expressionRule["operator"]=QJsonValue::Null;
    expressionRule["expression1"]=QJsonObject{{"managed_type","String"},{"value","[Amount] <= 100"}};
    const QJsonObject numeric{{"control","Amount"},{"status","read"},{"count",1},{"rules",QJsonArray{baseRule}}};
    const QJsonObject text{{"control","CaptionText"},{"status","read"},{"count",1},{"rules",QJsonArray{expressionRule}}};
    const auto packet=[&](QJsonArray controls){
        QJsonObject obj{{"kind","form"},{"name","Synthetic"},{"source_sha256",sourceHash},{"status","inspected"},{"controls",controls}};
        return QJsonObject{{"format","linaccess-access11-conditional-reference-v1"},{"source_sha256",origin},{"handoff_sha256",archive},
            {"access_version","11.0"},{"view","design"},{"records_read",false},{"vba_requested",false},{"objects",QJsonArray{obj}}};
    };
    const auto read=[&](const QJsonObject& value,const QByteArray& original=QByteArray{},const QString& name="Synthetic"){
        return nativeConditionalReferenceForObject(QJsonDocument(value).toJson(),original.isEmpty()?source:original,origin,"form",name);
    };
    const auto full=packet(QJsonArray{numeric,text});auto result=read(full);
    assert(result&&result->complete()&&result->expected==2&&result->supported.size()==2);
    const auto first=result->supported["amount"].front(),second=result->supported["captiontext"].front();
    assert(first.style.bold&&first.style.foreColor==255&&first.matches(VbaValue::integer(99))&&!first.matches(VbaValue::integer(100)));
    assert(second.expressionControl=="Amount"&&second.matches(VbaValue::integer(100))&&!second.matches(VbaValue::integer(101)));
    auto fieldTextRule=baseRule;fieldTextRule["operator"]=2;
    fieldTextRule["expression1"]=QJsonObject{{"managed_type","String"},{"value",R"EXPR("Seattle")EXPR"}};
    auto fieldTextControl=text;fieldTextControl["rules"]=QJsonArray{fieldTextRule};
    result=read(packet(QJsonArray{numeric,fieldTextControl}));
    assert(result&&result->complete()&&result->supported["captiontext"].front().type==0&&
        result->supported["captiontext"].front().matches(VbaValue::string("seattle"))&&
        !result->supported["captiontext"].front().matches(VbaValue::string("Portland")));
    const QJsonObject unavailable{{"control","CaptionText"},{"status","unavailable"},{"stage","FormatConditions"},{"hresult","0x80070057"}};
    result=read(packet(QJsonArray{numeric,unavailable}));
    assert(result&&!result->complete()&&result->supported.size()==1&&result->unavailable.contains("captiontext"));
    const auto empty=QJsonObject{{"control","CaptionText"},{"status","read_empty"},{"count",0},{"rules",QJsonArray{}}};
    result=read(packet(QJsonArray{numeric,empty}));assert(result&&!result->complete()&&result->unavailable.contains("captiontext"));
    // Unsupported expressions or disabled-format metadata must not yield
    // partial executable rules for the same control.
    auto unsafe=expressionRule;unsafe["expression1"]=QJsonObject{{"managed_type","String"},{"value","DangerousFunction()"}};
    auto partialRule=text;partialRule["count"]=2;unsafe["index"]=1;partialRule["rules"]=QJsonArray{expressionRule,unsafe};
    result=read(packet(QJsonArray{numeric,partialRule}));assert(result&&!result->complete()&&!result->supported.contains("captiontext"));
    auto disabled=expressionRule;disabled["enabled"]=false;auto disabledControl=text;disabledControl["rules"]=QJsonArray{disabled};
    result=read(packet(QJsonArray{numeric,disabledControl}));assert(result&&!result->complete()&&result->unavailable.contains("captiontext"));
    assert(!read(packet(QJsonArray{numeric,numeric})));
    auto malformed=baseRule;malformed["fore_color"]=QString("255");auto malformedControl=numeric;malformedControl["rules"]=QJsonArray{malformed};
    assert(!read(packet(QJsonArray{malformedControl,text})));
    assert(!read(full,source+"\n"));assert(!read(full,{},"Another"));
    auto wrongOrigin=full;wrongOrigin["source_sha256"]=QString(64,'c');assert(!read(wrongOrigin));
    auto unsafeRead=full;unsafeRead["records_read"]=true;assert(!read(unsafeRead));
    auto duplicate=full;auto entries=duplicate.value("objects").toArray();entries.append(entries.first());duplicate["objects"]=entries;assert(!read(duplicate));
    auto unsupportedColor=expressionRule;unsupportedColor["fore_color"]=qint64(-2147483648LL);auto colorControl=text;colorControl["rules"]=QJsonArray{unsupportedColor};
    result=read(packet(QJsonArray{numeric,colorControl}));assert(result&&!result->complete());
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-conditional-evidence");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE _la_access_artifacts (id INTEGER PRIMARY KEY,source_sha256 TEXT,source_filename TEXT,kind TEXT,name TEXT,status TEXT,format TEXT,detail TEXT,source_bytes BLOB)"));
    assert(q.prepare("INSERT INTO _la_access_artifacts(source_sha256,source_filename,kind,name,status,format,source_bytes) VALUES (?,'synthetic.mdb','form','Synthetic','source_only','access-saveastext',?)"));
    q.addBindValue(origin);q.addBindValue(source);assert(q.exec());q.finish();
    const auto count=[&](){assert(q.exec("SELECT COUNT(*) FROM _la_access_artifacts")&&q.next());const auto n=q.value(0).toInt();q.finish();return n;};
    const auto bytes=QJsonDocument(full).toJson();
    assert(db.transaction());auto imported=nativeImportConditionalReference(db,bytes);
    assert(imported.inserted&&imported.objects==1&&imported.observedControls==2&&count()==2);
    assert(db.rollback()&&count()==1&&!nativeConditionalReferenceFromProject(db,source,"form","Synthetic"));
    const auto previousBytes=QJsonDocument(packet(QJsonArray{numeric,unavailable})).toJson();
    imported=nativeImportConditionalReference(db,previousBytes);assert(imported.inserted&&!imported.supplemented&&count()==2);
    result=nativeConditionalReferenceFromProject(db,source,"form","Synthetic");assert(result&&!result->complete()&&result->supported.size()==1);
    auto conflictingRule=baseRule;conflictingRule["fore_color"]=123;auto conflicting=numeric;conflicting["rules"]=QJsonArray{conflictingRule};
    bool rejected=false;try{(void)nativeImportConditionalReference(db,QJsonDocument(packet(QJsonArray{conflicting,text})).toJson());}catch(const std::exception&){rejected=true;}
    assert(rejected&&count()==2);
    auto wrongArchive=full;wrongArchive["handoff_sha256"]=QString(64,'c');
    rejected=false;try{(void)nativeImportConditionalReference(db,QJsonDocument(wrongArchive).toJson());}catch(const std::exception&){rejected=true;}assert(rejected&&count()==2);
    assert(db.transaction());imported=nativeImportConditionalReference(db,bytes);assert(imported.inserted&&imported.supplemented&&imported.observedControls==2&&count()==3);
    result=nativeConditionalReferenceFromProject(db,source,"form","Synthetic");assert(result&&result->complete());
    assert(db.rollback()&&count()==2);result=nativeConditionalReferenceFromProject(db,source,"form","Synthetic");assert(result&&!result->complete());
    imported=nativeImportConditionalReference(db,bytes);assert(imported.inserted&&imported.supplemented&&count()==3);
    assert(q.exec("SELECT source_bytes FROM _la_access_artifacts WHERE kind='conditional_reference_history'")&&q.next()&&q.value(0).toByteArray()==previousBytes&&!q.next());q.finish();
    result=nativeConditionalReferenceFromProject(db,source,"form","Synthetic");assert(result&&result->complete());
    imported=nativeImportConditionalReference(db,bytes);assert(!imported.inserted&&!imported.supplemented&&count()==3);
    rejected=false;try{(void)nativeImportConditionalReference(db,previousBytes);}catch(const std::exception&){rejected=true;}assert(rejected&&count()==3);
    rejected=false;try{(void)nativeImportConditionalReference(db,QJsonDocument(packet(QJsonArray{conflicting,text})).toJson());}catch(const std::exception&){rejected=true;}
    assert(rejected&&count()==3);
    result=nativeConditionalReferenceFromProject(db,source,"form","Synthetic");assert(result&&result->complete()&&result->supported["amount"].front().style.foreColor==255);
    assert(!nativeConditionalReferenceFromProject(db,source+"\n","form","Synthetic")&&!nativeConditionalReferenceFromProject(db,source,"report","Synthetic"));
    assert(q.exec("SELECT source_bytes FROM _la_access_artifacts WHERE kind='form'")&&q.next()&&q.value(0).toByteArray()==source&&!q.next());q.finish();

    assert(q.exec("CREATE TABLE ConditionalRefRows(ID INTEGER4 PRIMARY KEY, Amount INTEGER4, CaptionText TEXT)"));
    assert(q.exec("INSERT INTO ConditionalRefRows VALUES(1,99,'A'),(2,100,'B'),(3,101,'C'),(4,NULL,'D')"));q.finish();
    {
        AccessFormPreview preview("Synthetic",source,{},db);
        assert(preview.hasDataSource());preview.show();QApplication::processEvents();
        auto root=makePreviewFormObject(preview);
        auto* amount=preview.findChild<QLineEdit*>("access-control-Amount");
        auto* caption=preview.findChild<QLineEdit*>("access-control-CaptionText");
        auto* selector=preview.findChild<QComboBox*>("access-record-selector");
        assert(amount&&caption&&selector&&amount->property("la_conditional_reference_live").toBool()&&caption->property("la_conditional_reference_live").toBool());
        auto collection=root->objectMember("Amount",{}).object->objectMember("FormatConditions",{}).object;
        assert(collection&&collection->member("Count",{}).asNumber()==1);
        auto expression=root->objectMember("CaptionText",{}).object->objectMember("FormatConditions",{}).object;
        assert(expression&&expression->member("Count",{}).asNumber()==1);
        const auto color=[](QLineEdit* target){return target->palette().color(QPalette::Active,QPalette::Text);};
        const auto state=[&](bool a,bool b){
            assert(color(amount)==(a?QColor(255,0,0):QColor(0,0,0))&&amount->font().bold()==a);
            assert(color(caption)==(b?QColor(255,0,0):QColor(0,0,0))&&caption->font().bold()==b);
            assert(!amount->property("la_conditional_error").toInt()&&!caption->property("la_conditional_error").toInt());
        };
        const auto record=[&](int row){selector->setCurrentIndex(row+1);QApplication::processEvents();assert(root->item("KeyID").asNumber()==row+1&&!preview.hasUnsavedChanges());};
        state(true,true);record(1);state(false,true);record(2);state(false,false);
        root->assignItem("Amount",VbaValue::integer(99));state(true,true);assert(preview.hasUnsavedChanges());
        root->member("Undo",{});state(false,false);assert(!preview.hasUnsavedChanges());
        record(3);state(false,false);record(0);
        collection->member("Delete",{});state(false,true);
        assert(collection->member("Count",{}).asNumber()==0&&preview.close());
    }
    {
        AccessFormPreview reopened("Synthetic",source,{},db);
        auto original=makePreviewFormObject(reopened)->objectMember("Amount",{}).object->objectMember("FormatConditions",{}).object;
        assert(original->member("Count",{}).asNumber()==1&&reopened.close());
    }
    {
        AccessFormPreview mismatch("Synthetic",source+"\n",{},db);
        int error=0;try{(void)makePreviewFormObject(mismatch)->objectMember("Amount",{}).object->objectMember("FormatConditions",{});}catch(const VbaRuntimeError& e){error=e.number;}
        assert(error==3251&&mismatch.close());
    }
    int viewError=0;try{AccessFormPreview grid("Synthetic",source,{},db,nullptr,false,{}, {},0,-1,{}, {},{}, {},{},3);}catch(const VbaRuntimeError& e){viewError=e.number;}
    assert(viewError==3251);
    assert(q.exec("SELECT Amount FROM ConditionalRefRows ORDER BY ID")&&q.next()&&q.value(0).toInt()==99&&q.next()&&q.value(0).toInt()==100&&q.next()&&q.value(0).toInt()==101&&q.next()&&q.value(0).isNull()&&!q.next());q.finish();
    assert(q.exec("SELECT source_bytes FROM _la_access_artifacts WHERE kind='form'")&&q.next()&&q.value(0).toByteArray()==source&&!q.next());q.finish();
    db.close();
    std::cout<<"Conditional reference: exact source/origin/control identity, complete and unavailable rules, malformed and unsupported rejection verified\n";
}

void testStandaloneCheckboxTripleState() {
    using namespace linaccess;
    // Use nullable integer fields, not an assertion that Jet Boolean storage
    // itself accepts Null. The Access 11 property governs the control.
    auto db=QSqlDatabase::addDatabase("QSQLITE","standalone-triplestate");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery q(db);
    assert(q.exec("CREATE TABLE TripleRows(ID INTEGER PRIMARY KEY, Flag INTEGER4, OtherFlag INTEGER4)"));
    assert(q.exec("INSERT INTO TripleRows VALUES(1,NULL,NULL),(2,-1,0),(3,0,-1)"));q.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="TripleRows"
Width =6000
AllowAdditions =0
Begin CheckBox
TripleState =NotDefault
End
Begin Section
Height =2400
Begin CheckBox
Name ="Flag"
ControlSource ="Flag"
Left =300
Top =300
Width =1800
Height =450
End
Begin CheckBox
Name ="OtherFlag"
ControlSource ="OtherFlag"
TripleState =0
Left =300
Top =1000
Width =1800
Height =450
End
End
End)FORM";
    AccessFormPreview preview("Triple state",source,{},db);
    preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto* box=preview.findChild<QCheckBox*>("access-control-Flag");
    auto* other=preview.findChild<QCheckBox*>("access-control-OtherFlag");
    assert(box&&other&&box->isTristate()&&!other->isTristate()&&box->checkState()==Qt::PartiallyChecked&&other->checkState()==Qt::Unchecked);
    auto flag=root->objectMember("Flag",{}).object,otherObject=root->objectMember("OtherFlag",{}).object;
    assert(flag&&otherObject&&flag->member("TripleState",{}).truthy()&&!otherObject->member("TripleState",{}).truthy()&&root->item("Flag").kind==VbaValue::Kind::Null&&root->item("OtherFlag").kind==VbaValue::Kind::Null);
    const auto physical=[&](const QVariant& expected) {
        assert(q.exec("SELECT ID,Flag,OtherFlag FROM TripleRows ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&(expected.isNull()?q.value(1).isNull():q.value(1).toInt()==expected.toInt())&&q.value(2).isNull()&&q.next()&&q.value(0).toInt()==2&&q.value(1).toInt()==-1&&q.value(2).toInt()==0&&q.next()&&q.value(0).toInt()==3&&q.value(1).toInt()==0&&q.value(2).toInt()==-1&&!q.next());q.finish();
    };
    flag->assign("TripleState",VbaValue::logical(false));assert(!box->isTristate()&&box->checkState()==Qt::Unchecked&&root->item("Flag").kind==VbaValue::Kind::Null&&!preview.hasUnsavedChanges());physical({});
    flag->assign("TripleState",VbaValue::logical(true));assert(box->isTristate()&&box->checkState()==Qt::PartiallyChecked&&root->item("Flag").kind==VbaValue::Kind::Null&&!preview.hasUnsavedChanges());
    const auto click=[&]{QTest::mouseClick(box,Qt::LeftButton,Qt::NoModifier,QPoint(9,box->height()/2));QApplication::processEvents();};
    click();assert(box->checkState()==Qt::Checked&&root->item("Flag").asNumber()==-1&&preview.hasUnsavedChanges());physical({});
    root->assign("Dirty",VbaValue::logical(false));physical(-1);
    click();assert(box->checkState()==Qt::Unchecked&&root->item("Flag").asNumber()==0&&preview.hasUnsavedChanges());
    root->assign("Dirty",VbaValue::logical(false));physical(0);
    click();assert(box->checkState()==Qt::PartiallyChecked&&root->item("Flag").kind==VbaValue::Kind::Null&&preview.hasUnsavedChanges());
    root->assign("Dirty",VbaValue::logical(false));physical({});
    click();root->member("Undo",{});assert(box->checkState()==Qt::PartiallyChecked&&root->item("Flag").kind==VbaValue::Kind::Null&&!preview.hasUnsavedChanges());physical({});
    root->assignItem("OtherFlag",VbaValue{});assert(other->checkState()==Qt::Unchecked&&root->item("OtherFlag").kind==VbaValue::Kind::Null);
    root->assign("Dirty",VbaValue::logical(false));physical({});
    assert(preview.close());
}

void testNativeCheckboxTripleStateDesign() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-triplestate-design");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery q(db);
    assert(q.exec("CREATE TABLE DesignTriple(ID INTEGER PRIMARY KEY, Flag INTEGER4)"));
    assert(q.exec("INSERT INTO DesignTriple VALUES(1,NULL),(2,-1),(3,0)"));
    assert(q.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY AUTOINCREMENT, source_sha256 TEXT NOT NULL, source_filename TEXT NOT NULL, kind TEXT NOT NULL, name TEXT NOT NULL, status TEXT NOT NULL, format TEXT NOT NULL, detail TEXT NOT NULL, source_bytes BLOB, UNIQUE(source_sha256,kind,name,format))"));q.finish();
    QJsonArray controls{QJsonObject{{"type","CheckBox"},{"name","CheckFlag"},{"control_source","Flag"},{"left",300},{"top",1400},{"width",2200},{"height",450}},
                        QJsonObject{{"type","Label"},{"name","CaptionText"},{"caption","Flag"},{"left",300},{"top",2100},{"width",2200},{"height",450}}};
    auto controller=[&](bool enabled,bool accept) {
        QTimer::singleShot(0,[&]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog);
            auto* grid=dialog->findChild<QTableWidget*>("native-form-controls-grid");auto* box=dialog->findChild<QCheckBox*>("native-form-control-triple-state");assert(grid&&box&&grid->rowCount()==2);
            grid->setCurrentCell(1,1);assert(!box->isEnabled());
            grid->setCurrentCell(0,1);assert(box->isEnabled()&&box->isChecked()!=enabled);box->setChecked(enabled);
            auto* buttons=dialog->findChild<QDialogButtonBox*>(QString(),Qt::FindDirectChildrenOnly);assert(buttons);buttons->button(accept?QDialogButtonBox::Ok:QDialogButtonBox::Cancel)->click();
        });
        return editNativeFormControls(nullptr,controls,{"ID"},{"ID","Flag"},"Native triple",db,sqliteColumnTypes(db,"DesignTriple"));
    };
    assert(controller(true,true)&&controls[0].toObject().value("triple_state").toBool()&&!controls[1].toObject().contains("triple_state"));
    const auto verify=[&](bool expected) {
        const QJsonObject def{{"table","DesignTriple"},{"fields",QJsonArray{"ID"}},{"controls",controls}};
        const auto stored=nativeStoredForm("Native triple",def,db);
        const auto revision=findNativeDocument(db,"form","Native triple");
        (void)storeNativeDesign(db,"form","Native triple",def,revision);
        const auto reopened=loadNativeStoredForm(db,"Native triple");assert(reopened&&reopened->layout==stored.layout);
        AccessFormPreview preview(reopened->name,reopened->layout,reopened->code,db);preview.show();QApplication::processEvents();
        auto root=makePreviewFormObject(preview);auto obj=root->objectMember("CheckFlag",{}).object;auto* box=preview.findChild<QCheckBox*>("access-control-CheckFlag");
        assert(obj&&box&&obj->member("TripleState",{}).truthy()==expected&&box->isTristate()==expected&&box->checkState()==(expected?Qt::PartiallyChecked:Qt::Unchecked)&&root->item("CheckFlag").kind==VbaValue::Kind::Null);
        assert(!preview.hasUnsavedChanges()&&preview.close());
        assert(q.exec("SELECT ID,Flag FROM DesignTriple ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&q.value(1).isNull()&&q.next()&&q.value(0).toInt()==2&&q.value(1).toInt()==-1&&q.next()&&q.value(0).toInt()==3&&q.value(1).toInt()==0&&!q.next());q.finish();
    };
    verify(true);
    const auto original=controls;assert(!controller(false,false)&&controls==original);
    assert(controller(false,true)&&controls[0].toObject().contains("triple_state")&&!controls[0].toObject().value("triple_state").toBool());verify(false);
    auto invalid=controls[1].toObject();invalid.insert("triple_state",true);auto invalidControls=controls;invalidControls[1]=invalid;
    int refused=0;try{(void)nativeFormControls(invalidControls,{"ID"},{"ID","Flag"},{},"Invalid triple",db,sqliteColumnTypes(db,"DesignTriple"));}catch(const VbaRuntimeError& error){refused=error.number;}assert(refused==3251);
}

void testReadOnlyContinuousCheckboxes() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","continuous-checkbox-browse");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery q(db);
    assert(q.exec("CREATE TABLE CheckRows(ID INTEGER PRIMARY KEY, Flag INTEGER4, BinaryFlag INTEGER4)"));
    assert(q.exec("INSERT INTO CheckRows VALUES(1,-1,-1),(2,0,0),(3,NULL,NULL)"));q.finish();
    const QByteArray source=R"FORM(Begin Form
DefaultView =1
RecordsetType =2
AllowEdits =0
AllowAdditions =0
AllowDeletions =0
RecordSource ="CheckRows"
Width =6000
Begin Section
Height =900
Begin CheckBox
Name ="Flag"
ControlSource ="Flag"
TripleState =NotDefault
Left =300
Top =180
Width =1400
Height =450
End
Begin CheckBox
Name ="BinaryFlag"
ControlSource ="BinaryFlag"
TripleState =0
Left =2300
Top =180
Width =1400
Height =450
End
End
End)FORM";
    AccessFormPreview preview("Continuous checkboxes",source,{},db);
    preview.resize(900,650);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto* list=preview.findChild<QListView*>("access-form-continuous",Qt::FindDirectChildrenOnly);
    auto* box=preview.findChild<QCheckBox*>("access-control-Flag");
    auto* other=preview.findChild<QCheckBox*>("access-control-BinaryFlag");
    assert(list&&box&&other&&list->isVisible()&&list->model()->rowCount()==3&&list->model()->columnCount()==2);
    assert(root->item("Flag").asNumber()==-1&&box->checkState()==Qt::Checked&&!box->isVisible());
    const auto image=list->viewport()->grab().toImage();
    const auto crop=[&](int row,int x){const auto r=list->visualRect(list->model()->index(row,0));const QRect bounds=QRect(r.topLeft()+QPoint(20+x,12),QSize(80,30));assert(image.rect().contains(bounds));return image.copy(bounds);};
    const auto yes=crop(0,20),no=crop(1,20),missing=crop(2,20);
    assert(!yes.isNull()&&yes!=no&&no!=missing&&yes!=missing);
    assert(crop(0,153)!=crop(1,153)&&crop(1,153)==crop(2,153));
    const auto sel=[&](int row){const auto r=list->visualRect(list->model()->index(row,0));QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,r.center());QApplication::processEvents();};
    sel(1);assert(root->member("CurrentRecord",{}).asNumber()==2&&root->item("Flag").asNumber()==0&&box->checkState()==Qt::Unchecked);
    sel(2);assert(root->member("CurrentRecord",{}).asNumber()==3&&root->item("Flag").kind==VbaValue::Kind::Null&&box->checkState()==Qt::PartiallyChecked&&other->checkState()==Qt::Unchecked);
    const auto flag=root->objectMember("Flag",{}).object;assert(flag);
    flag->assign("TripleState",VbaValue::logical(false));QApplication::processEvents();
    const auto changed=list->viewport()->grab().toImage();const auto stateCrop=[&](const QImage& picture,int row){const auto r=list->visualRect(list->model()->index(row,0));return picture.copy(QRect(r.topLeft()+QPoint(40,12),QSize(80,30)));};
    assert(stateCrop(changed,1)==stateCrop(changed,2)&&root->item("Flag").kind==VbaValue::Kind::Null&&!preview.hasUnsavedChanges());
    flag->assign("TripleState",VbaValue::logical(true));QApplication::processEvents();
    const auto restored=list->viewport()->grab().toImage();assert(stateCrop(restored,1)!=stateCrop(restored,2)&&root->item("Flag").kind==VbaValue::Kind::Null);
    int denied=0;try{root->assignItem("Flag",VbaValue::integer(0));}catch(const VbaRuntimeError& error){denied=error.number;}assert(denied==2448&&!preview.hasUnsavedChanges());
    assert(q.exec("SELECT ID,Flag,BinaryFlag FROM CheckRows ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toInt()==-1&&q.value(2).toInt()==-1&&q.next()&&q.value(0).toInt()==2&&q.value(1).toInt()==0&&q.value(2).toInt()==0&&q.next()&&q.value(0).toInt()==3&&q.value(1).isNull()&&q.value(2).isNull()&&!q.next());q.finish();
    assert(preview.close());
}

void testEditableContinuousCheckbox() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","editable-continuous-checkbox");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery q(db);
    assert(q.exec("CREATE TABLE EditChecks(ID INTEGER PRIMARY KEY AUTOINCREMENT, Flag INTEGER4, Note TEXT DEFAULT 'keep')"));
    assert(q.exec("INSERT INTO EditChecks(ID,Flag) VALUES(1,0),(2,-1),(3,NULL)"));
    assert(q.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY AUTOINCREMENT, source_sha256 TEXT NOT NULL, source_filename TEXT NOT NULL, kind TEXT NOT NULL, name TEXT NOT NULL, status TEXT NOT NULL, format TEXT NOT NULL, detail TEXT NOT NULL, source_bytes BLOB, UNIQUE(source_sha256,kind,name,format))"));q.finish();
    NativeFormOptions opt{true,true,false,false};opt.defaultView=1;
    const QJsonArray controls{QJsonObject{{"type","CheckBox"},{"name","CheckFlag"},{"control_source","Flag"},{"left",300},{"top",1000},{"width",2200},{"height",450},{"triple_state",true}}};
    const QJsonObject def{{"table","EditChecks"},{"fields",QJsonArray{"ID"}},{"controls",controls},{"form_options",opt.definition()}};
    const auto stored=nativeStoredForm("Editable checks",def,db);(void)storeNativeDesign(db,"form","Editable checks",def,std::nullopt);
    const auto reopened=loadNativeStoredForm(db,"Editable checks");assert(reopened&&reopened->layout==stored.layout);
    AccessFormPreview preview(reopened->name,reopened->layout,reopened->code,db);preview.resize(1000,760);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto* list=preview.findChild<QListView*>("access-form-continuous",Qt::FindDirectChildrenOnly);
    auto* box=preview.findChild<QCheckBox*>("access-control-CheckFlag");
    assert(list&&box&&list->isVisible()&&box->isVisible()&&box->parentWidget()==list->viewport()&&list->model()->rowCount()==4&&box->checkState()==Qt::Unchecked);
    const auto value=[&](int id){assert(q.prepare("SELECT Flag,Note FROM EditChecks WHERE ID=?"));q.addBindValue(id);assert(q.exec()&&q.next());const auto result=q.value(0);assert(q.value(1).toString()=="keep"&&!q.next());q.finish();return result;};
    const auto click=[&]{QTest::mouseClick(box,Qt::LeftButton,Qt::NoModifier,QPoint(9,box->height()/2));QApplication::processEvents();};
    click();assert(root->item("CheckFlag").kind==VbaValue::Kind::Null&&preview.hasUnsavedChanges()&&value(1).toInt()==0);
    // Actual passive row indicator: previous row saves, new row toggles
    // once rather than editing the old row or opening a second editor.
    list->scrollTo(list->model()->index(1,0));QApplication::processEvents();
    const auto current=list->visualRect(list->currentIndex()),target=list->visualRect(list->model()->index(1,0));
    const auto point=box->mapTo(list->viewport(),QPoint(9,box->height()/2))+target.topLeft()-current.topLeft();
    assert(list->viewport()->rect().contains(point));
    QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,point);QApplication::processEvents();
    assert(root->member("CurrentRecord",{}).asNumber()==2&&box->checkState()==Qt::Unchecked&&preview.hasUnsavedChanges()&&value(1).isNull()&&value(2).toInt()==-1);
    root->assign("Dirty",VbaValue::logical(false));assert(value(2).toInt()==0&&value(3).isNull());
    click();root->member("Undo",{});assert(box->checkState()==Qt::Unchecked&&!preview.hasUnsavedChanges()&&value(2).toInt()==0);
    const auto blank=list->visualRect(list->model()->index(3,0));list->scrollTo(list->model()->index(3,0));QApplication::processEvents();
    const auto newRow=list->visualRect(list->model()->index(3,0));assert(blank.isValid()||newRow.isValid());
    QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,QPoint(newRow.left()+8,newRow.center().y()));QApplication::processEvents();
    assert(root->member("NewRecord",{}).truthy()&&!preview.hasUnsavedChanges()&&box->checkState()==Qt::PartiallyChecked);
    click();assert(box->checkState()==Qt::Checked&&preview.hasUnsavedChanges());
    root->assign("Dirty",VbaValue::logical(false));assert(value(4).toInt()==-1&&list->model()->rowCount()==5&&value(1).isNull()&&value(2).toInt()==0&&value(3).isNull());
    assert(preview.close());
}

void testFormObjects() {
    testEditableContinuousCheckbox();
    testReadOnlyContinuousCheckboxes();
    testNativeCheckboxTripleStateDesign();
    testStandaloneCheckboxTripleState();
    testNativeBoundControlTips();
    testNativeControlTipAuthoring();
    testNativeDigitAutoTab();
    testNativeRequiredDigitMasks();
    testNativeControlTips();
    testNativeConditionalLookupReference();
    testNativeConditionalFractionalSign();
    testNativeDisabledLockedTextboxAppearance();
    testNativeUnboundConditionalRules();
    testNativeConditionalFocusRules();
    testNativeConditionalFieldValueRules();
    testNativeConditionalExpressionRules();
    testNativeConditionalTextReferences();
    testNativeConditionalCalculatedNumbers();
    testNativeConditionalFieldText();
    testNativeStoredConditionalDesign();
    testNativeConditionalReferenceEvidence();
    testNativeWindowChrome();
    testNativeNullControlFormat();
    testNativeFormDatasheetMetadata();
    testNativeContinuousStaticBands();
    testNativeEditableContinuousExistingRows();
    testNativeTypedContinuousExistingRows();
    testNativeFloatingContinuousRows();
    testNativeExactDecimalContinuousRows();
    testNativeAddableContinuousRows();
    testNativeContinuousDataEntry();
    testNativeContinuousRecordSelectorDelete();
    testNativeReadOnlyFormDatasheet();
    testNativeReadOnlyComputedDatasheet();
    testNativeEditableFormDatasheet();
    testNativePasteEventfulFormDatasheet();
    testNativeFormSelectionFilter();
    testNativeAddableFormDatasheet();
    testNativeDeletableFormDatasheet();
    testNativeMultipleDeleteFormDatasheet();
    testNativeTypedFormRangeClipboard();
    testNativeMultiColumnHeaderMove();
    testNativeSingleRecordRectanglePaste();
    testNativeTypedRectanglePaste();
    testNativeDateFormDatasheet();
    testNativePartialQueryDatasheet();
    testNativeAuthoredLimitedQueryDatasheet();
    testNativeNumericFormDatasheet();
    testNativeExactDecimalFormDatasheet();
    testNativeFloatingFormDatasheet();
    testNativePartialQueryDatasheetCapacity();
    testNativeGroupedFormDatasheet();
    testNativeLongAggregateFormDatasheet();
    testNativeSavedWindowSize();
    testNativeDocumentAutoCenter();
    testNativeFormNavigationChrome();
    testPostCloseGlobalForms();
    testRuntimeTextControlSource();
    testNativeTableDefaults();
    testNativeStatusMeter();
    testNativeFilePicker();
    auto db = QSqlDatabase::addDatabase("QSQLITE","form-object-test");
    db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,name TEXT)"));
    assert(query.exec("INSERT INTO records VALUES(1,'original')"));
    const QByteArray form = R"FORM(Begin Form
RecordSource ="records"
Begin Section
Height =2000
Begin TextBox
Name ="Name.Field"
ControlSource ="name"
End
Begin TextBox
Name ="Summary"
Top =400
End
Begin CommandButton
Name ="Scan"
OnClick ="[Event Procedure]"
Top =800
End
Begin CommandButton
Name ="Write"
OnClick ="[Event Procedure]"
Top =1200
End
End
End
)FORM";
    const QByteArray code = R"VBA(
Sub Scan_Click()
Dim ctl As Control
Dim frm As Form
Dim count As Long
Dim formVisits As Long
For Each frm In Forms
formVisits = formVisits + 1
Next frm
If formVisits <> Forms.Count Then
Err.Raise 5
End If
Set frm = Me
If Not (frm Is Forms("first form")) Then
Err.Raise 5
End If
If Not (Me.Controls("Name.Field") Is frm.Controls("Name.Field")) Then
Err.Raise 5
End If
If Me.Controls("Name.Field").ControlSource <> "name" Then Err.Raise 5
If Me.Controls("Summary").ControlSource <> "" Then Err.Raise 5
For Each ctl In Me.Controls
If ctl.ControlType = acTextBox Then
count = count + 1
End If
Next ctl
Me!Summary = frm.Name & ":" & CStr(count) & ":" & CStr(Forms.Count)
End Sub
Sub Write_Click()
Dim ctl As Control
Set ctl = Forms("second form").Controls("Name.Field")
Let ctl = "changed"
Forms("second form").Dirty = False
Me!Summary = ctl.Value
End Sub
)VBA";
    AccessFormPreview first("first form",form,code,db);
    AccessFormPreview second("second form",form,{},db);
    auto* scan = first.findChild<QPushButton*>("access-control-Scan");
    auto* write = first.findChild<QPushButton*>("access-control-Write");
    auto* summary = first.findChild<QLineEdit*>("access-control-Summary");
    assert(scan && write && summary);
    scan->click(); assert(summary->text()=="first form:2:2");
    write->click(); assert(summary->text()=="changed");
    assert(query.exec("SELECT name FROM records WHERE id=1") && query.next());
    assert(query.value(0).toString()=="changed"); query.finish();
    auto forms = makePreviewFormsObject(first);
    assert(forms->enumerate().size()==2);
    assert(forms->member("Item",{linaccess::VbaValue::numeric(0)}).object->member("Name",{}).asText()=="first form");
    auto secondObject = forms->member("Item",{linaccess::VbaValue::string("SECOND FORM")}).object;
    auto controls = secondObject->member("Controls",{}).object;
    assert(controls->member("Count",{}).asNumber()==4);
    auto control = controls->member("Item",{linaccess::VbaValue::string("Name.Field")}).object;
    assert(control->member("ControlType",{}).asNumber()==109);
    assert(control->member("ControlSource",{}).asText()=="name");
    const auto ctlCollection=makePreviewFormObject(first)->member("Controls",{}).object;
    assert(ctlCollection->member("Item",{linaccess::VbaValue::string("Summary")}).object->member("ControlSource",{}).asText().empty());
    int controlSourceError=0;try{(void)ctlCollection->member("Item",{linaccess::VbaValue::string("Scan")}).object->member("ControlSource",{});}catch(const linaccess::VbaRuntimeError& error){controlSourceError=error.number;}assert(controlSourceError==438);
    control->assign("ControlSource",linaccess::VbaValue::string("id"));
    assert(control->member("ControlSource",{}).asText()=="id"&&control->member("Value",{}).asNumber()==1);
    control->assign("ControlSource",linaccess::VbaValue::string("name"));
    assert(control->member("ControlSource",{}).asText()=="name"&&control->member("Value",{}).asText()=="changed");
    control->assign("Visible",linaccess::VbaValue::logical(false));
    assert(!control->member("Visible",{}).boolean);
    control->assign("Visible",linaccess::VbaValue::logical(true));
    assert(control->member("Visible",{}).boolean);
    bool failed = false;
    try { (void)forms->member("Item",{linaccess::VbaValue::string("missing")}); }
    catch(const linaccess::VbaRuntimeError& error) { failed = error.number==2450; }
    assert(failed);
    assert(second.close());
    assert(forms->member("Count",{}).asNumber()==1);
    failed = false;
    try { (void)control->member("Value",{}); }
    catch(const linaccess::VbaRuntimeError& error) { failed = error.number==2450; }
    assert(failed);
    auto* temporary = new AccessFormPreview("temporary",form,{},db);
    auto retained = makePreviewFormObject(*temporary);
    delete temporary;
    failed = false;
    try { (void)retained->member("Name",{}); }
    catch(const linaccess::VbaRuntimeError& error) { failed = error.number==2450; }
    assert(failed);
    auto separate = QSqlDatabase::addDatabase("QSQLITE","form-object-other-project");
    separate.setDatabaseName(":memory:"); assert(separate.open());
    AccessFormPreview other("other project",form,{},separate);
    assert(forms->member("Count",{}).asNumber()==1);

    auto comboForm = form;
    comboForm.replace("Begin TextBox\nName =\"Summary\"", "Begin ComboBox\nName =\"Summary\"\nRowSource =\"SELECT name FROM records ORDER BY id\"");
    AccessFormPreview comboPreview("combo form",comboForm,{},db);
    auto comboObject = makePreviewFormObject(comboPreview)->member("Controls",{linaccess::VbaValue::string("Summary")}).object;
    auto* combo = comboPreview.findChild<QComboBox*>("access-control-Summary"); assert(combo);
    comboObject->member("Requery",{}); assert(combo->count()==1 && combo->itemText(0)=="changed");
    assert(query.exec("INSERT INTO records VALUES(2,'second')")); query.finish();
    comboObject->member("Requery",{}); assert(combo->count()==2 && !comboPreview.hasUnsavedChanges());
    assert(comboPreview.close());

    auto conflictForm = form;
    conflictForm.replace("Name.Field","Name");
    const QByteArray conflictCode = R"VBA(
Sub Scan_Click()
Me!Summary = Me.Name & ":" & Me!Name.Value & ":" & Forms!conflict!Name
End Sub
Sub Write_Click()
Forms!conflict!Name = "via bang"
Forms!conflict.Dirty = False
On Error Resume Next
Me.Name = "forbidden"
Me!Summary = CStr(Err.Number)
End Sub
)VBA";
    AccessFormPreview conflict("conflict",conflictForm,conflictCode,db);
    auto* conflictSummary = conflict.findChild<QLineEdit*>("access-control-Summary"); assert(conflictSummary);
    conflict.findChild<QPushButton*>("access-control-Scan")->click();
    assert(conflictSummary->text()=="conflict:changed:changed");
    conflict.findChild<QPushButton*>("access-control-Write")->click();
    assert(conflictSummary->text()=="438");
    assert(query.exec("SELECT name FROM records WHERE id=1") && query.next());
    assert(query.value(0).toString()=="via bang"); query.finish();
    assert(conflict.close());

    AccessFormPreview countNamed("Count",form,{},db);
    assert(forms->item("Count").object->member("Name",{}).asText()=="Count");
    assert(forms->member("Count",{}).asNumber()==2);
    assert(countNamed.close());

    auto firstObject = makePreviewFormObject(first);
    firstObject->assign("Caption",linaccess::VbaValue::string("Changed caption"));
    assert(first.windowTitle().startsWith("Changed caption"));
    assert(firstObject->member("Caption",{}).asText()=="Changed caption");
    auto scanObject = firstObject->member("Controls",{linaccess::VbaValue::string("Scan")}).object;
    scanObject->assign("Caption",linaccess::VbaValue::string("New button caption"));
    assert(scan->text()=="New button caption" && scanObject->member("Caption",{}).asText()=="New button caption");
    bool invalidCaption = false;
    try { (void)firstObject->member("Controls",{linaccess::VbaValue::string("Name.Field")}).object->member("Caption",{}); }
    catch(const linaccess::VbaRuntimeError& error) { invalidCaption = error.number==438; }
    assert(invalidCaption);

    auto reportSource = form;
    reportSource.replace("Begin Form","Begin Report");
    AccessFormPreview report("toolbar report",reportSource,{},db);
    auto application = makePreviewApplicationObject(report);
    auto bars = application->member("CommandBars",{}).object;
    assert(bars->member("Count",{}).asNumber()==1);
    auto bar = bars->member("Item",{linaccess::VbaValue::numeric(1)}).object;
    auto commandControls = bar->member("Controls",{}).object;
    auto command = commandControls->member("Item",{linaccess::VbaValue::numeric(1)}).object;
    auto* toolbar = report.findChild<QToolBar*>("access-print-preview-toolbar"); assert(toolbar);
    assert(command->member("Caption",{}).asText()==toolbar->actions()[0]->text().toUtf8().toStdString());
    bool zeroRejected = false;
    try { (void)commandControls->member("Item",{linaccess::VbaValue::numeric(0)}); }
    catch(const linaccess::VbaRuntimeError& error) { zeroRejected = error.number==5; }
    assert(zeroRejected);
    command->assign("Caption",linaccess::VbaValue::string("Renamed command"));
    assert(toolbar->actions()[0]->text()=="Renamed command");
    assert(commandControls->member("Item",{linaccess::VbaValue::string("Renamed command")}).object==command);
    bar->assign("Enabled",linaccess::VbaValue::logical(false)); assert(!toolbar->isEnabled());
    bar->assign("Enabled",linaccess::VbaValue::logical(true)); assert(toolbar->isEnabled());
    delete toolbar->actions()[0];
    bool deletedRejected = false;
    try { (void)command->member("Caption",{}); }
    catch(const linaccess::VbaRuntimeError& error) { deletedRejected = error.number==91; }
    assert(deletedRejected); assert(report.close());


    const QByteArray formatCode=R"VBA(
Sub Scan_Click()
Me!Summary = Format$("2003-12-31 18:05:06", "yyyy") & ":" & Format("2003-12-31", "mm")
End Sub
Sub Write_Click()
On Error Resume Next
Me!Summary = Format$(Null, "yyyy")
Me!Summary = CStr(Err.Number)
End Sub
)VBA";
    AccessFormPreview formatted("formatted",form,formatCode,db);
    formatted.findChild<QPushButton*>("access-control-Scan")->click();
    assert(formatted.findChild<QLineEdit*>("access-control-Summary")->text()=="2003:12");
    formatted.findChild<QPushButton*>("access-control-Write")->click();
    assert(formatted.findChild<QLineEdit*>("access-control-Summary")->text()=="94");
    assert(formatted.close());

    const QByteArray referenceCode=R"VBA(
Sub Scan_Click()
Dim ctl As Control
Dim same As Control
Set ctl = Me.Summary
Set same = (Me!Summary)
If Not (ctl Is same) Then
Err.Raise 5
End If
Me.Summary.Enabled = False
Me("Sum" & "mary").Visible = False
Forms![reference context]!Summary.Value = "live"
Set ctl = Forms![reference context]!Summary
ctl.Value = ctl.Value & ":reference"
Me!Summary.Visible = True
Me.Scan.Requery
End Sub
Sub Write_Click()
On Error Resume Next
Dim ctl As Control
Set ctl = Me.Caption
Me!Summary = CStr(Err.Number)
End Sub
)VBA";
    AccessFormPreview referenceContext("reference context",form,referenceCode,db);
    std::vector<linaccess::VbaValue> referenceArgs;
    const auto references=referenceContext.executeProcedure("Scan_Click",referenceArgs);
    assert(references.status==linaccess::VbaExecutionStatus::Completed);
    auto* referenceInput=referenceContext.findChild<QLineEdit*>("access-control-Summary");
    assert(referenceInput && referenceInput->text()=="live:reference" && !referenceInput->isEnabled() && !referenceInput->isHidden());
    assert(referenceContext.executeProcedure("Write_Click",referenceArgs).status==linaccess::VbaExecutionStatus::Completed);
    assert(referenceInput->text()=="13");
    assert(referenceContext.close());

    QMainWindow projectWindow;
    auto* projectToolbar=projectWindow.addToolBar("Project");
    auto* projectAction=projectToolbar->addAction("Open"); projectToolbar->setEnabled(false);
    projectToolbar->addSeparator();
    const QByteArray commandCode=R"VBA(
Sub Scan_Click()
Dim bar As Variant
Dim command As Variant
Dim count As Long
For Each bar In CommandBars
bar.Enabled = True
For Each command In bar.Controls
command.Caption = command.Caption & "!"
count = count + 1
Next command
Next bar
If Not (CommandBars(1) Is Application.CommandBars("Project")) Then
Err.Raise 5
End If
Me!Summary = CStr(count)
End Sub
Sub Write_Click()
CommandBars("Project").Visible = False
End Sub
)VBA";
    AccessFormPreview projectForm("toolbar context",form,commandCode,db,&projectWindow);
    assert(projectForm.executeProcedure("Scan_Click",referenceArgs).status==linaccess::VbaExecutionStatus::Completed);
    assert(projectToolbar->isEnabled() && projectAction->text()=="Open!");
    assert(projectForm.findChild<QLineEdit*>("access-control-Summary")->text()=="1");
    assert(projectForm.executeProcedure("Write_Click",referenceArgs).status==linaccess::VbaExecutionStatus::Completed);
    assert(projectToolbar->isHidden());
    auto projectBar=makePreviewApplicationObject(projectForm)->member("CommandBars",{linaccess::VbaValue::string("Project")}).object;
    auto projectCommands=projectBar->member("Controls",{}).object;
    delete projectToolbar;
    bool removedBar=false,removedControls=false;
    try { (void)projectBar->member("Enabled",{}); } catch(const linaccess::VbaRuntimeError& error) { removedBar=error.number==91; }
    try { (void)projectCommands->enumerate(); } catch(const linaccess::VbaRuntimeError& error) { removedControls=error.number==91; }
    assert(removedBar && removedControls); assert(projectForm.close());

    QMainWindow menuWindow;
    auto* menuBar=menuWindow.menuBar();
    auto* fileMenu=menuBar->addMenu("&Datei");
    auto* openAction=fileMenu->addAction("Öffnen");
    auto* sharedToolbar=menuWindow.addToolBar("Project"); sharedToolbar->addAction(openAction);
    int menuCommands=0;
    QObject::connect(openAction,&QAction::triggered,[&] { ++menuCommands; });
    const QByteArray menuCode=R"VBA(
Sub Scan_Click()
Dim bar As Variant
Dim popup As Variant
Set bar = CommandBars.ActiveMenuBar
If Not (bar Is CommandBars("Menu Bar")) Then
Err.Raise 5
End If
bar.Enabled = False
Set popup = bar.Controls(1)
If popup.Type <> 10 Then
Err.Raise 5
End If
popup.Controls(1).Caption = "Start"
popup.Controls(1).Enabled = False
Me!Summary = popup.Controls(1).Caption & ":" & CStr(CommandBars.Count)
End Sub
Sub Write_Click()
CommandBars.ActiveMenuBar.Enabled = True
CommandBars.ActiveMenuBar.Controls(1).Controls(1).Enabled = True
End Sub
)VBA";
    AccessFormPreview menuForm("native menus",form,menuCode,db,&menuWindow);
    assert(menuForm.executeProcedure("Scan_Click",referenceArgs).status==linaccess::VbaExecutionStatus::Completed);
    assert(!menuBar->isEnabled() && !openAction->isEnabled() && openAction->text()=="Start");
    assert(menuForm.findChild<QLineEdit*>("access-control-Summary")->text()=="Start:2");
    assert(menuForm.executeProcedure("Write_Click",referenceArgs).status==linaccess::VbaExecutionStatus::Completed);
    assert(menuBar->isEnabled() && openAction->isEnabled()); openAction->trigger(); assert(menuCommands==1);
    auto nativeBar=makePreviewApplicationObject(menuForm)->member("CommandBars",{}).object->member("ActiveMenuBar",{}).object;
    auto popup=nativeBar->member("Controls",{linaccess::VbaValue::numeric(1)}).object;
    auto popupItems=popup->member("Controls",{}).object;
    delete fileMenu;
    bool removedPopup=false;
    try { (void)popupItems->enumerate(); } catch(const linaccess::VbaRuntimeError& error) { removedPopup=error.number==91; }
    assert(removedPopup);
    delete menuBar;
    bool removedMenu=false;
    try { (void)nativeBar->member("Enabled",{}); } catch(const linaccess::VbaRuntimeError& error) { removedMenu=error.number==91; }
    assert(removedMenu && menuForm.close());

    AccessFormPreview parameters("sql parameters",form,{},db);
    auto input=makePreviewFormObject(parameters);
    input->assignItem("Summary",linaccess::VbaValue::numeric(2003));
    linaccess::AccessQueryModel sqlValues;
    sqlValues.execute(db,"SELECT Formulare![sql parameters]!Summary");
    assert(sqlValues.data(sqlValues.index(0,0)).toInt()==2003);
    input->assignItem("Summary",linaccess::VbaValue::string("002004"));
    sqlValues.execute(db,"SELECT Forms![sql parameters]!Summary.Value");
    assert(sqlValues.data(sqlValues.index(0,0)).toString()=="002004");
    AccessFormPreview otherParameters("sql parameters",form,{},separate);
    makePreviewFormObject(otherParameters)->assignItem("Summary",linaccess::VbaValue::numeric(9999));
    sqlValues.execute(db,"SELECT Forms![sql parameters]!Summary");
    assert(sqlValues.data(sqlValues.index(0,0)).toString()=="002004");
    sqlValues.execute(separate,"SELECT Forms![sql parameters]!Summary");
    assert(sqlValues.data(sqlValues.index(0,0)).toInt()==9999);
    assert(parameters.close());
    bool closedSqlRejected=false;
    try { sqlValues.execute(db,"SELECT Formulare![sql parameters]!Summary"); }
    catch(const linaccess::VbaRuntimeError& error) { closedSqlRejected=error.number==2450; }
    assert(closedSqlRejected); assert(otherParameters.close());
    auto retainedField = firstObject->member("Controls",{linaccess::VbaValue::string("Name.Field")}).object;
    delete first.findChild<QLineEdit*>("access-control-Name.Field");
    bool deletedFieldRejected = false;
    try { (void)retainedField->member("Value",{}); }
    catch(const linaccess::VbaRuntimeError& error) { deletedFieldRejected = error.number==2465; }
    assert(deletedFieldRejected);
    assert(firstObject->member("Controls",{}).object->member("Count",{}).asNumber()==3);
    assert(first.close());
}
