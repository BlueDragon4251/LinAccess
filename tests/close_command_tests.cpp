#include "access_form_preview.hpp"
#include "access_form_objects.hpp"
#include "dao_database.hpp"
#include "native_standard_module_host.hpp"
#include "native_macro_storage.hpp"
#include "native_form_options.hpp"
#include <QJsonDocument>
#include <QMainWindow>
#include <iostream>
#include <QApplication>
#include <QComboBox>
#include <QAbstractItemView>
#include <QSqlQuery>
#include <QTest>
#include <QTimer>
#include <QMessageBox>
#include <QGroupBox>
#include <QLabel>
#include <QButtonGroup>
#include <QPushButton>
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>

void testCloseCommands() {
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-close-commands"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery query(db); assert(query.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,value TEXT)"));
    assert(query.exec("INSERT INTO records VALUES(1,'original')"));
    assert(query.exec("CREATE TABLE events(name TEXT)"));
    const QByteArray definition=R"FORM(Begin Form
RecordSource ="records"
OnUnload ="[Event Procedure]"
OnClose ="[Event Procedure]"
Begin Section
Begin TextBox
Name ="value"
ControlSource ="value"
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub Form_Unload(Cancel As Integer)
If Me.Tag="stay" Then
Cancel=1
End If
If Me.Tag="recursive" Then
DoCmd.Close
End If
End Sub
Sub Form_Close()
CurrentDb.Execute "INSERT INTO events VALUES('close')"
End Sub
)VBA";
    const QByteArray ownerCode=R"VBA(Sub CloseForm(name As String)
DoCmd.Close acForm,name,acSaveNo
End Sub
Sub CloseReport(name As String)
Application.DoCmd.Close acReport,name,acSavePrompt
End Sub
Sub CloseActive()
DoCmd.Close
End Sub
)VBA";
    AccessFormPreview owner("controller","Begin Form\nEnd\n",ownerCode,db);
    auto commands=makePreviewApplicationObject(owner)->member("DoCmd",{}).object;
    assert(commands==makePreviewApplicationObject(owner)->member("DoCmd",{}).object);
    AccessFormPreview child("target",definition,code,db);
    auto childModel=makePreviewFormObject(child);
    childModel->assign("Tag",linaccess::VbaValue::string("stay"));
    childModel->assignItem("value",linaccess::VbaValue::string("saved despite SaveNo"));
    std::vector<linaccess::VbaValue> args{linaccess::VbaValue::string("TARGET")};
    auto result=owner.executeProcedure("CloseForm",args);
    assert(result.status==linaccess::VbaExecutionStatus::Error && result.errorNumber==2501);
    assert(childModel->member("Name",{}).asText()=="target");
    assert(query.exec("SELECT value FROM records") && query.next() && query.value(0).toString()=="saved despite SaveNo"); query.finish();
    assert(query.exec("SELECT COUNT(*) FROM events") && query.next() && query.value(0).toInt()==0); query.finish();
    childModel->assign("Tag",linaccess::VbaValue::string("recursive"));
    result=owner.executeProcedure("CloseForm",args);
    assert(result.status==linaccess::VbaExecutionStatus::Error && result.errorNumber==2501);
    childModel->assign("Tag",linaccess::VbaValue::string(""));
    assert(owner.executeProcedure("CloseForm",args).status==linaccess::VbaExecutionStatus::Completed);
    bool invalid=false;
    try { (void)childModel->member("Name",{}); } catch(const linaccess::VbaRuntimeError& error) { invalid=error.number==2450; }
    assert(invalid);
    assert(query.exec("SELECT COUNT(*) FROM events") && query.next() && query.value(0).toInt()==1); query.finish();
    assert(owner.executeProcedure("CloseForm",args).errorNumber==2450);
    auto reportDefinition=definition; reportDefinition.replace("Begin Form","Begin Report");
    AccessFormPreview report("target",reportDefinition,{},db);
    assert(owner.executeProcedure("CloseForm",args).errorNumber==2450);
    assert(owner.executeProcedure("CloseReport",args).status==linaccess::VbaExecutionStatus::Completed);
    assert(owner.executeProcedure("CloseReport",args).errorNumber==2451);
    for (const auto& [arguments,error]:std::vector<std::pair<std::vector<linaccess::VbaValue>,int>>{
        {{linaccess::VbaValue{}},94},{{linaccess::VbaValue::numeric(0)},3251},
        {{linaccess::VbaValue::numeric(4294967298.)},6},
        {{linaccess::VbaValue::numeric(2),linaccess::VbaValue::string("controller"),linaccess::VbaValue::numeric(99)},5}}) {
        try { (void)commands->member("Close",arguments); assert(false); }
        catch(const linaccess::VbaRuntimeError& failure) { assert(failure.number==error); }
    }
    std::vector<linaccess::VbaValue> none;
    AccessFormPreview active("active","Begin Form\nEnd\n",{},db);
    active.show(); active.activateWindow(); QApplication::processEvents();
    assert(owner.executeProcedure("CloseActive",none).status==linaccess::VbaExecutionStatus::Completed);
    assert(makePreviewFormsObject(owner)->member("Count",{}).asNumber()==1);
    {
        using namespace linaccess;
        auto dao=makeDaoDatabase(db),table=dao->member("CreateTableDef",{VbaValue::string("required_close_rows")}).object;
        for(const auto& [name,type]:{std::pair{"id",4},std::pair{"label",10},std::pair{"qty",4}}) {
            auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(type),VbaValue::longInteger(type==10?20:0)}).object;
            if(std::string_view(name)=="id"||std::string_view(name)=="label")field->assign("Required",VbaValue::logical(true));
            table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
        }
        auto index=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;index->assign("Primary",VbaValue::logical(true));index->member("Fields",{}).object->member("Append",{index->member("CreateField",{VbaValue::string("id")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
        dao->member("Execute",{VbaValue::string("INSERT INTO required_close_rows(id,label,qty) VALUES(1,'existing',5)")});
        assert(query.exec("CREATE TABLE IF NOT EXISTS _la_objects(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,definition TEXT)"));query.finish();
        const QJsonObject closeAction{{"action","Close"},{"arguments",QJsonArray{2,"RequiredDraft",2}}};
        storeNativeMacro(db,"CloseRequiredDraftMacro",QJsonObject{{"version",1},{"actions",QJsonArray{closeAction}}});
        const QByteArray requiredLayout=R"FORM(Begin Form
RecordSource ="required_close_rows"
Begin Section
Height =1200
Begin TextBox
Name ="id"
ControlSource ="id"
Width =1600
Height =300
End
Begin TextBox
Name ="label"
ControlSource ="label"
Top =400
Width =1600
Height =300
End
Begin TextBox
Name ="qty"
ControlSource ="qty"
Top =800
Width =1600
Height =300
End
End
End
)FORM";
        const QByteArray saveCode=R"VBA(Sub SaveDraft()
DoCmd.RunCommand acCmdSaveRecord
End Sub
)VBA";
        std::vector<VbaValue> requiredName{VbaValue::string("RequiredDraft")};
        const auto count=[&](int n){assert(query.exec("SELECT count(*) FROM required_close_rows")&&query.next()&&query.value(0).toInt()==n);query.finish();};
        const auto newDraft=[&](AccessFormPreview& draft) {
            draft.show();draft.activateWindow();QApplication::setActiveWindow(&draft);QApplication::processEvents();
            auto* selector=draft.findChild<QComboBox*>("access-record-selector");assert(selector&&selector->count()>1);selector->setCurrentIndex(0);
            auto root=makePreviewFormObject(draft);root->assignItem("id",VbaValue::longInteger(2));root->assignItem("qty",VbaValue::longInteger(9));
            assert(root->item("label").kind==VbaValue::Kind::Null&&root->member("Dirty",{}).truthy());return root;
        };
        {
            AccessFormPreview draft("RequiredDraft",requiredLayout,saveCode,db);auto root=newDraft(draft);
            const auto save=draft.executeProcedure("SaveDraft",none);assert(save.status==VbaExecutionStatus::Error&&root->member("Dirty",{}).truthy());
            assert(!draft.close()&&root->member("Dirty",{}).truthy());count(1);
            int macroError=0;try{commands->member("RunMacro",{VbaValue::string("CloseRequiredDraftMacro")});}catch(const VbaRuntimeError& error){macroError=error.number;}
            assert(macroError==2501&&root->member("Dirty",{}).truthy());count(1);
            const auto closed=owner.executeProcedure("CloseForm",requiredName);assert(closed.status==VbaExecutionStatus::Completed);
            int unavailable=0;try{root->member("Name",{});}catch(const VbaRuntimeError& error){unavailable=error.number;}assert(unavailable==2450);count(1);
        }
        {
            // Existing-row conflict/constraint failures never discard edits.
            AccessFormPreview draft("RequiredDraft",requiredLayout,{},db);draft.show();QApplication::processEvents();auto root=makePreviewFormObject(draft);root->assignItem("label",VbaValue{});
            assert(root->member("Dirty",{}).truthy());assert(owner.executeProcedure("CloseForm",requiredName).errorNumber==2501&&root->member("Dirty",{}).truthy());
            assert(query.exec("SELECT label FROM required_close_rows WHERE id=1")&&query.next()&&query.value(0).toString()=="existing");query.finish();root->member("Undo",{});assert(draft.close());
        }
        {
            // Unproven event semantics: an explicit cancellation remains.
            auto eventLayout=requiredLayout;eventLayout.replace("Begin Form\n","Begin Form\nBeforeUpdate =\"[Event Procedure]\"\n");
            AccessFormPreview draft("RequiredDraft",eventLayout,"Sub Form_BeforeUpdate(Cancel As Integer)\nCancel=True\nEnd Sub\n",db);auto root=newDraft(draft);
            assert(owner.executeProcedure("CloseForm",requiredName).errorNumber==2501&&root->member("Dirty",{}).truthy());root->member("Undo",{});assert(draft.close());count(1);
        }
        {
            // A changed schema cannot authorize discarding the old draft.
            AccessFormPreview draft("RequiredDraft",requiredLayout,{},db);auto root=newDraft(draft);
            assert(query.exec("CREATE TABLE unrelated_required_close_schema(n INTEGER)"));query.finish();
            assert(owner.executeProcedure("CloseForm",requiredName).errorNumber==2501&&root->member("Dirty",{}).truthy());count(1);
            root->member("Undo",{});assert(draft.close());
        }
        {
            // A complete new record is still saved through ordinary Close.
            AccessFormPreview draft("RequiredDraft",requiredLayout,{},db);auto root=newDraft(draft);root->assignItem("label",VbaValue::string("completed"));
            assert(owner.executeProcedure("CloseForm",requiredName).status==VbaExecutionStatus::Completed);count(2);
            assert(query.exec("SELECT label,qty FROM required_close_rows WHERE id=2")&&query.next()&&query.value(0).toString()=="completed"&&query.value(1).toInt()==9);query.finish();
        }
        {
            auto errorLayout=requiredLayout;errorLayout.replace("Begin Form\n","Begin Form\nOnError =\"[Event Procedure]\"\n");
            const QByteArray errorCode=R"VBA(Sub Form_Error(DataErr As Integer, Response As Integer)
Me.Tag=CStr(DataErr)
If DataErr=3022 Then Response=acDataErrContinue
End Sub
Sub BadVba()
Err.Raise 5
End Sub
)VBA";
            AccessFormPreview draft("ErrorDraft",errorLayout,errorCode,db);auto root=newDraft(draft);
            auto* save=draft.findChild<QPushButton*>("access-save-record");auto* status=draft.findChild<QLabel*>("access-record-status");assert(save&&status);
            root->assignItem("label",VbaValue::string("duplicate"));
            save->click();auto event=draft.eventResult("OnError");assert(event&&event->status==VbaExecutionStatus::Completed&&root->member("Tag",{}).asText()=="3022");
            assert(root->member("Dirty",{}).truthy()&&!status->text().startsWith("SQL:"));count(2);root->member("Undo",{});
            root=newDraft(draft);root->assignItem("id",VbaValue::longInteger(3));save->click();event=draft.eventResult("OnError");assert(event&&event->status==VbaExecutionStatus::Completed&&root->member("Tag",{}).asText()=="3314");
            assert(root->member("Dirty",{}).truthy()&&status->text().startsWith("SQL:"));count(2);
            const auto bad=draft.executeProcedure("BadVba",none);assert(bad.errorNumber==5&&root->member("Tag",{}).asText()=="3314");
            root->member("Undo",{});assert(draft.close());
            AccessFormPreview invalid("ErrorDraftBad",errorLayout,"Sub Form_Error(DataErr As Integer, Response As Integer)\nResponse=2\nEnd Sub\n",db);
            auto invalidRoot=newDraft(invalid);invalidRoot->assignItem("label",VbaValue::string("duplicate"));
            auto* invalidSave=invalid.findChild<QPushButton*>("access-save-record");assert(invalidSave);invalidSave->click();
            const auto invalidEvent=invalid.eventResult("OnError");assert(invalidEvent&&invalidEvent->status==VbaExecutionStatus::Error&&invalidEvent->errorNumber==5&&invalidRoot->member("Dirty",{}).truthy());count(2);
            invalidRoot->member("Undo",{});assert(invalid.close());
            // Named macro and expression bindings use the noncancellable
            // event lifecycle, without synthesizing a ByRef Response.
            const QJsonObject tagAction{{"action","SetValue"},{"arguments",QJsonArray{"Me.Tag","\"macro error\""}}};
            storeNativeMacro(db,"ActualErrorMacro",QJsonObject{{"version",1},{"actions",QJsonArray{tagAction}}});
            const QByteArray bindingCode=R"VBA(Sub InstallMacro()
Me.OnError="ActualErrorMacro"
If Me.OnError<>"ActualErrorMacro" Then Err.Raise 5
End Sub
Sub InstallExpression()
Me.OnError="=ErrorHook()"
End Sub
Function ErrorHook()
Me.Tag="expression error"
ErrorHook=0
End Function
)VBA";
            AccessFormPreview binding("ErrorBindings",requiredLayout,bindingCode,db);auto bindingRoot=newDraft(binding);
            auto* bindingSave=binding.findChild<QPushButton*>("access-save-record");auto* bindingStatus=binding.findChild<QLabel*>("access-record-status");assert(bindingSave&&bindingStatus);
            assert(binding.executeProcedure("InstallMacro",none).status==VbaExecutionStatus::Completed);
            bindingRoot->assignItem("label",VbaValue::string("duplicate"));bindingSave->click();
            assert(binding.eventResult("OnError")->status==VbaExecutionStatus::Completed&&bindingRoot->member("Tag",{}).asText()=="macro error"&&bindingRoot->member("Dirty",{}).truthy()&&bindingStatus->text().startsWith("SQL:"));count(2);bindingRoot->member("Undo",{});
            bindingRoot=newDraft(binding);assert(binding.executeProcedure("InstallExpression",none).status==VbaExecutionStatus::Completed);
            bindingRoot->assignItem("label",VbaValue::string("duplicate"));bindingSave->click();
            assert(binding.eventResult("OnError")->status==VbaExecutionStatus::Completed&&bindingRoot->member("Tag",{}).asText()=="expression error"&&bindingRoot->member("Dirty",{}).truthy()&&bindingStatus->text().startsWith("SQL:"));count(2);bindingRoot->member("Undo",{});assert(binding.close());
            const QByteArray undoCode=R"VBA(Sub Form_Error(DataErr As Integer, Response As Integer)
Me.Undo
Response=acDataErrContinue
End Sub
Sub Form_Undo(Cancel As Integer)
Cancel=True
End Sub
)VBA";
            auto cancelledLayout=errorLayout;cancelledLayout.replace("Begin Form\n","Begin Form\nOnUndo =\"[Event Procedure]\"\n");
            AccessFormPreview cancelledUndo("ErrorUndoCancelled",cancelledLayout,undoCode,db);auto cancelRoot=newDraft(cancelledUndo);cancelRoot->assignItem("label",VbaValue::string("duplicate"));
            cancelledUndo.findChild<QPushButton*>("access-save-record")->click();assert(cancelledUndo.eventResult("OnUndo")->cancelled&&cancelledUndo.eventResult("OnError")->status==VbaExecutionStatus::Completed&&cancelRoot->member("Dirty",{}).truthy());count(2);
            cancelRoot->assign("OnUndo",VbaValue::string(""));cancelRoot->member("Undo",{});assert(cancelledUndo.close());
            AccessFormPreview explicitUndo("ErrorUndo",errorLayout,undoCode,db);auto undoRoot=newDraft(explicitUndo);undoRoot->assignItem("label",VbaValue::string("duplicate"));
            explicitUndo.findChild<QPushButton*>("access-save-record")->click();assert(explicitUndo.eventResult("OnError")->status==VbaExecutionStatus::Completed&&!undoRoot->member("Dirty",{}).truthy());count(2);assert(explicitUndo.close());
        }
    }
    assert(owner.close());
}

void testComboDropdown() {
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-dropdown"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE choices(id INTEGER PRIMARY KEY,label TEXT)"));
    assert(query.exec("INSERT INTO choices VALUES(1,'first'),(2,'second')"));
    const QByteArray definition=R"FORM(Begin Form
Begin Section
Begin ComboBox
Name ="selection"
RowSourceType ="Table/Query"
RowSource ="SELECT id,label FROM choices ORDER BY id"
ColumnCount =2
End
Begin TextBox
Name ="plain"
End
End
End
)FORM";
    const QByteArray code="Sub OpenList()\nselection.Dropdown\nEnd Sub\nSub Invalid()\nplain.Dropdown\nEnd Sub\n";
    AccessFormPreview form("dropdown",definition,code,db); std::vector<linaccess::VbaValue> none;
    assert(form.executeProcedure("OpenList",none).errorNumber==2110);
    form.show(); QApplication::processEvents();
    assert(form.executeProcedure("OpenList",none).status==linaccess::VbaExecutionStatus::Completed);
    auto* combo=form.findChild<QComboBox*>("access-control-selection"); assert(combo && combo->view()->isVisible());
    assert(combo->count()==2);
    const auto position=combo->view()->visualRect(combo->model()->index(1,0)).center();
    QTest::mouseClick(combo->view()->viewport(),Qt::LeftButton,Qt::NoModifier,position);
    assert(makePreviewFormObject(form)->item("selection").asNumber()==2);
    combo->hidePopup(); combo->setEnabled(false);
    assert(form.executeProcedure("OpenList",none).errorNumber==2110);
    assert(form.executeProcedure("Invalid",none).errorNumber==438);
    assert(form.close());
}

void testOpenFormCommands() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-openform-commands"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,value TEXT)"));
    assert(query.exec("INSERT INTO records VALUES(1,'first'),(2,'second')"));
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB)"));
    auto store=[&](const QString& kind,const QString& name,const QByteArray& bytes) {
        query.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES(?,?,?)");
        query.addBindValue(kind); query.addBindValue(name); query.addBindValue(bytes); assert(query.exec()); query.finish();
    };
    const QByteArray definition="Begin Form\nRecordSource =\"records\"\nOnOpen =\"[Event Procedure]\"\nBegin Section\nBegin TextBox\nName =\"value\"\nControlSource =\"value\"\nEnd\nEnd\nEnd\n";
    store("form","target",definition);
    store("vba","Form_target","Sub Form_Open(Cancel As Integer)\nMe.Tag=Me.Filter\nEnd Sub\n");
    const QByteArray code=R"VBA(Sub OpenFiltered(criteria As String)
DoCmd.OpenForm "TARGET",acNormal,,criteria
Me.Tag=Forms("target").Name
If Not (Screen.ActiveForm Is Forms("target")) Then Err.Raise 5
Forms("target").Controls("value").SetFocus
If Not (Screen.ActiveControl Is Forms("target").Controls("value")) Then Err.Raise 5
End Sub
Sub OpenObject(criteria As String)
Application.DoCmd.OpenForm "target",,,criteria
End Sub
Sub OpenAndWrite(criteria As String)
DoCmd.OpenForm "target",,,criteria
Forms("target")!value="continued"
Forms("target").Dirty=False
Me.Tag=Forms("target")!value
End Sub
Sub OpenMissing()
DoCmd.OpenForm "missing"
End Sub
Sub OpenDesign()
DoCmd.OpenForm "target",acDesign
End Sub
Sub OpenNamed()
DoCmd.OpenForm "target",,"named"
End Sub
Sub OpenUnsupportedMode()
DoCmd.OpenForm "target",,,,99
End Sub
)VBA";
    AccessFormPreview owner("controller","Begin Form\nEnd\n",code,db);
    for (const auto* procedure:{"OpenFiltered","OpenObject"}) {
        std::vector<VbaValue> args{VbaValue::string("[id]=2")};
        assert(owner.executeProcedure(procedure,args).status==linaccess::VbaExecutionStatus::Completed);
        AccessFormPreview* child=nullptr;
        for (auto* widget:QApplication::topLevelWidgets()) if (auto* form=dynamic_cast<AccessFormPreview*>(widget);form && form!=&owner && form->isVisible()) { assert(!child); child=form; }
        assert(child && !child->isModal());
        auto object=makePreviewFormObject(*child);
        assert(object->member("Filter",{}).asText()=="[id]=2");
        assert(object->member("Tag",{}).asText()=="[id]=2");
        assert(object->member("FilterOn",{}).truthy());
        assert(object->item("value").asText()=="second");
        auto* selector=child->findChild<QComboBox*>("access-record-selector"); assert(selector && selector->count()==2);
        assert(makePreviewFormsObject(owner)->member("Count",{}).asNumber()==2);
        object->assign("Tag",VbaValue::string("reused instance"));
        assert(owner.executeProcedure("OpenObject",args).status==linaccess::VbaExecutionStatus::Completed);
        assert(makePreviewFormsObject(owner)->item("target").object==object && object->member("Tag",{}).asText()=="reused instance");
        assert(child->close());
        bool invalidated=false;
        try { (void)object->member("Name",{}); } catch(const linaccess::VbaRuntimeError& error) { invalidated=error.number==2450; }
        assert(invalidated);
    }
    std::vector<VbaValue> write{VbaValue::string("[id]=2")};
    assert(owner.executeProcedure("OpenAndWrite",write).status==linaccess::VbaExecutionStatus::Completed);
    assert(makePreviewFormObject(owner)->member("Tag",{}).asText()=="continued");
    assert(query.exec("SELECT value FROM records WHERE id=2") && query.next() && query.value(0).toString()=="continued"); query.finish();
    makePreviewApplicationObject(owner)->member("DoCmd",{}).object->member("Close",{VbaValue::numeric(2),VbaValue::string("target")});

    std::vector<VbaValue> none;
    for (const auto& [procedure,number]:std::vector<std::pair<QString,int>>{{"OpenMissing",2102},{"OpenDesign",3251},{"OpenNamed",3265},{"OpenUnsupportedMode",3251}}) {
        const auto result=owner.executeProcedure(procedure,none);
        assert(result.status==linaccess::VbaExecutionStatus::Error && result.errorNumber==number);
    }
    std::vector<VbaValue> malformed{VbaValue::string("[id]>")};
    assert(owner.executeProcedure("OpenFiltered",malformed).errorNumber==3075);
    store("vba","Form_target","Sub Form_Open(Cancel As Integer)\nErr.Raise 11\nEnd Sub\n");
    std::vector<VbaValue> valid{VbaValue::string("[id]=2")};
    assert(owner.executeProcedure("OpenFiltered",valid).errorNumber==11);
    store("vba","Form_target","Sub Form_Open(Cancel As Integer)\nCancel=1\nEnd Sub\n");
    std::vector<VbaValue> args{VbaValue::string("[id]=2")};
    assert(owner.executeProcedure("OpenFiltered",args).errorNumber==2501);

    // Modal controls user interaction, without blocking the VBA continuation.
    auto modal=definition; modal.replace("Begin Form\n","Begin Form\nModal =-1\nOnUnload =\"[Event Procedure]\"\n");
    store("form","target",modal);
    store("vba","Form_target",R"VBA(Sub Form_Open(Cancel As Integer)
Me.Tag=Me.Filter
End Sub
Sub Form_Unload(Cancel As Integer)
If Me.Tag="block" Then Cancel=1
End Sub
Sub CloseThenMessage()
DoCmd.Close acForm,"target"
MsgBox "closed window remains alive during execution"
End Sub
)VBA");
    assert(owner.executeProcedure("OpenFiltered",args).status==linaccess::VbaExecutionStatus::Completed);
    QPointer<AccessFormPreview> modalChild;
    for (auto* widget:QApplication::topLevelWidgets()) if (auto* form=dynamic_cast<AccessFormPreview*>(widget);form && form!=&owner && form->isVisible()) { assert(!modalChild); modalChild=form; }
    assert(modalChild); assert(modalChild->isModal());
    assert(makePreviewFormObject(owner)->member("Tag",{}).asText()=="target");
    auto retained=makePreviewFormObject(*modalChild);
    retained->assign("Tag",VbaValue::string("block")); assert(!AccessFormPreview::closeProjectDocuments(db) && modalChild->isVisible());
    retained->assign("Tag",VbaValue::string("allowed"));
    bool observedMessage=false; QTimer answer; answer.setInterval(1);
    QObject::connect(&answer,&QTimer::timeout,[&] {
        if (auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget())) {
            assert(modalChild); observedMessage=true; answer.stop(); box->accept();
        }
    }); answer.start();
    QTimer messageDeadline; messageDeadline.setSingleShot(true);
    QObject::connect(&messageDeadline,&QTimer::timeout,[] { assert(false && "Modeless self-close MsgBox timed out"); }); messageDeadline.start(3000);
    assert(modalChild->executeProcedure("CloseThenMessage",none).status==linaccess::VbaExecutionStatus::Completed);
    messageDeadline.stop();
    assert(observedMessage && modalChild); QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete); assert(modalChild.isNull());
    bool invalidated=false;
    try { (void)retained->member("Name",{}); } catch(const linaccess::VbaRuntimeError& error) { invalidated=error.number==2450; }
    assert(invalidated);
    assert(owner.executeProcedure("OpenFiltered",args).status==linaccess::VbaExecutionStatus::Completed);
    auto remaining=makePreviewFormsObject(owner)->item("target").object;
    assert(owner.close());
    assert(remaining->member("Name",{}).asText()=="target");
    assert(AccessFormPreview::closeProjectDocuments(db));
    invalidated=false;
    try { (void)remaining->member("Name",{}); } catch(const linaccess::VbaRuntimeError& error) { invalidated=error.number==2450; }
    assert(invalidated);

    // An actual caller-supplied OpenForm FilterName selects the target
    // physical form source before Form_Open. The generic headless host
    // still cannot pretend to resolve a saved query.
    {
        assert(query.exec("CREATE TABLE named_form_rows(id INTEGER PRIMARY KEY AUTOINCREMENT,value TEXT,stamp DATETIME)"));
        assert(query.exec("INSERT INTO named_form_rows VALUES(1,'first','2003-01-01 00:00:00'),(2,'second','2004-01-01 00:00:00'),(3,'third','2005-01-01 00:00:00')"));
        assert(query.exec("CREATE TABLE named_form_other(id INTEGER PRIMARY KEY,value TEXT,stamp DATETIME)"));
        assert(query.exec("INSERT INTO named_form_other VALUES(2,'unrelated','2004-01-01 00:00:00')"));
        assert(query.exec("CREATE TABLE named_form_events(phase TEXT)"));
        store("query","CallerFormImported","SELECT [named_form_rows].* FROM [named_form_rows] WHERE [named_form_rows].[id]>=2;");
        store("query","CallerFormPartial","SELECT id FROM named_form_rows WHERE id=2");
        store("query","CallerFormAction","DELETE FROM named_form_rows WHERE id=2");
        store("query","CallerFormOther","SELECT * FROM named_form_other WHERE id=2");
        auto dao=linaccess::makeDaoDatabase(db);
        auto native=dao->member("CreateQueryDef",{VbaValue::string("CallerFormNative"),VbaValue::string("SELECT * FROM named_form_rows WHERE stamp>=#1/1/2005#")}).object;
        auto namedLayout=definition;namedLayout.replace("RecordSource =\"records\"","RecordSource =\"named_form_rows\"");
        namedLayout.replace("OnOpen =\"[Event Procedure]\"","OnOpen =\"[Event Procedure]\"\nOnLoad =\"[Event Procedure]\"\nOnCurrent =\"[Event Procedure]\"");
        const QByteArray namedCode=R"VBA(Sub Form_Open(Cancel As Integer)
If Not Me.FilterOn Then Err.Raise 5
Me.Tag=Me!value
CurrentDb.Execute "INSERT INTO named_form_events VALUES('open')"
End Sub
Sub Form_Load()
If Not Me.FilterOn Then Err.Raise 5
CurrentDb.Execute "INSERT INTO named_form_events VALUES('load')"
End Sub
Sub Form_Current()
CurrentDb.Execute "INSERT INTO named_form_events VALUES('current')"
End Sub
)VBA";
        store("form","CallerNamedForm",namedLayout);store("vba","Form_CallerNamedForm",namedCode);
        auto nonPhysical=namedLayout;nonPhysical.replace("RecordSource =\"named_form_rows\"","RecordSource =\"SELECT value FROM named_form_rows\"");
        store("form","CallerPartialForm",nonPhysical);store("vba","Form_CallerPartialForm",namedCode);
        const auto conflict=[&](const QString& name,const QByteArray& body) {
            store("form",name,namedLayout);store("vba","Form_"+name,QByteArray("Sub Form_Open(Cancel As Integer)\n")+body+"\nEnd Sub");
        };
        conflict("CallerFormSourceConflict","Me.RecordSource=\"named_form_other\"");
        conflict("CallerFormFilterConflict","Me.FilterOn=False");
        conflict("CallerFormNamedConflict","DoCmd.ApplyFilter FilterName:=\"CallerFormImported\"");
        conflict("CallerFormEntryConflict","Me.DataEntry=True");
        conflict("CallerFormQueryChanged","CurrentDb.QueryDefs(\"CallerFormNative\").SQL=\"SELECT * FROM named_form_rows WHERE id=1\"");
        conflict("CallerFormCancel","Cancel=True");
        const QJsonObject ownedDefinition{{"table","named_form_rows"},{"fields",QJsonArray{"value","stamp"}},{"vba",QString::fromUtf8(namedCode)}};
        assert(query.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('form','CallerOwnedForm',?)"));
        query.addBindValue(QJsonDocument(ownedDefinition).toJson(QJsonDocument::Compact));assert(query.exec());query.finish();

        QMainWindow project;
        AccessFormPreview caller("named form controller","Begin Form\nEnd\n",
            "Public Sub OpenNamedSelected()\nApplication.DoCmd.OpenForm FormName:=\"CallerNamedForm\", FilterName:=\"CallerFormImported\", WhereCondition:=\"id=2\"\nEnd Sub",db,&project);
        caller.show();QApplication::processEvents();
        const auto commands=makePreviewApplicationObject(caller)->member("DoCmd",{}).object;
        const auto openCount=[&](const QString& phase) {
            query.prepare("SELECT COUNT(*) FROM named_form_events WHERE phase=?");query.addBindValue(phase);
            assert(query.exec()&&query.next());const auto result=query.value(0).toInt();query.finish();return result;
        };
        const auto locate=[&](const QString& name) {
            QPointer<AccessFormPreview> result;
            for(const auto& item:AccessFormPreview::projectDocuments(db))if(item&&item->documentName()==name){assert(!result);result=item;}
            assert(result);return result;
        };
        const auto refuse=[&](const QString& form,const QString& name,int expected,int mode=-1) {
            int error=0;try {
                commands->member("OpenForm",{VbaValue::string(form.toStdString()),VbaValue::integer(0),VbaValue::string(name.toStdString()),VbaValue::missing(),VbaValue::integer(mode)});
            }catch(const linaccess::VbaRuntimeError& result){error=result.number;}
            if(error!=expected)std::cerr<<"OpenForm named filter error expected="<<expected<<" actual="<<error<<"\n";
            assert(error==expected);
        };
        refuse("CallerNamedForm","AbsentCallerFormFilter",3265);
        for(const auto* name:{"CallerFormPartial","CallerFormAction","CallerFormOther"})refuse("CallerNamedForm",name,3251);
        refuse("CallerPartialForm","CallerFormImported",3251);
        refuse("CallerPartialForm","CallerFormImported",3251,0);
        assert(openCount("open")==0);
        std::vector<VbaValue> noArgs;
        assert(caller.executeProcedure("OpenNamedSelected",noArgs).status==linaccess::VbaExecutionStatus::Completed);
        auto selected=locate("CallerNamedForm");auto selectedRoot=makePreviewFormObject(*selected);
        assert(selectedRoot->member("FilterOn",{}).truthy()&&selectedRoot->member("Tag",{}).asText()=="second");
        assert(selectedRoot->member("Recordset",{}).object->member("RecordCount",{}).asNumber()==1);
        assert(openCount("open")==1&&openCount("load")==1&&openCount("current")==1);
        assert(query.exec("SELECT phase FROM named_form_events ORDER BY rowid")&&query.next()&&query.value(0).toString()=="open"&&query.next()&&query.value(0).toString()=="load"&&query.next()&&query.value(0).toString()=="current"&&!query.next());query.finish();
        selectedRoot->objectItem("value").object->assign("Value",VbaValue::string("changed second"));
        assert(selectedRoot->member("Dirty",{}).truthy());
        refuse("CallerNamedForm","CallerFormNative",3251);
        assert(selectedRoot->member("Dirty",{}).truthy()&&selectedRoot->objectItem("value").object->scalarValue().asText()=="changed second"&&openCount("open")==1);
        selectedRoot->assign("Dirty",VbaValue::logical(false));
        assert(query.exec("SELECT value FROM named_form_rows ORDER BY id")&&query.next()&&query.value(0).toString()=="first"&&query.next()&&query.value(0).toString()=="changed second"&&query.next()&&query.value(0).toString()=="third"&&!query.next());query.finish();
        // Runtime filters can change again after the opening proof is complete.
        selectedRoot->assign("FilterOn",VbaValue::logical(false));assert(selectedRoot->member("Recordset",{}).object->member("RecordCount",{}).asNumber()==3);
        assert(selected->close());QApplication::processEvents();
        linaccess::NativeStandardModuleHost host(&project,db,[]{});
        const auto result=linaccess::executeVbaProcedure("Public Sub OpenOwnedNamed()\nDoCmd.OpenForm FormName:=\"CallerOwnedForm\", FilterName:=\"CallerFormNative\", DataMode:=acFormReadOnly\nEnd Sub","OpenOwnedNamed",host);
        if(result.status!=linaccess::VbaExecutionStatus::Completed)std::cerr<<"Owned named form failed "<<result.errorNumber<<" "<<result.explanation<<"\n";
        assert(result.status==linaccess::VbaExecutionStatus::Completed);
        auto owned=locate("CallerOwnedForm");auto ownedRoot=makePreviewFormObject(*owned);
        assert(ownedRoot->member("Tag",{}).asText()=="third"&&!ownedRoot->member("AllowEdits",{}).truthy());
        assert(ownedRoot->member("Recordset",{}).object->member("RecordCount",{}).asNumber()==1);
        assert(owned->close());QApplication::processEvents();
        const auto beforeConflicts=openCount("open");
        refuse("CallerFormSourceConflict","CallerFormImported",3251);
        refuse("CallerFormFilterConflict","CallerFormImported",3251);
        refuse("CallerFormNamedConflict","CallerFormImported",3251);
        refuse("CallerFormEntryConflict","CallerFormImported",3251);
        refuse("CallerFormQueryChanged","CallerFormNative",3420);
        native->assign("SQL",VbaValue::string("SELECT * FROM named_form_rows WHERE stamp>=#1/1/2005#"));
        refuse("CallerFormCancel","CallerFormImported",2501);
        assert(openCount("open")==beforeConflicts);
        for(const auto& item:AccessFormPreview::projectDocuments(db))assert(!item||item==&caller);
        linaccess::storeNativeMacro(db,"CallerOpenFormMacro",{{"version",1},{"actions",QJsonArray{QJsonObject{{"action","OpenForm"},{"arguments",QJsonArray{"CallerNamedForm",0,"CallerFormImported"}}}}}});
        host.applicationObject()->member("DoCmd",{}).object->member("RunMacro",{VbaValue::string("CallerOpenFormMacro")});
        auto macroForm=locate("CallerNamedForm");assert(makePreviewFormObject(*macroForm)->member("Recordset",{}).object->member("RecordCount",{}).asNumber()==2);
        assert(macroForm->close());
        // DataMode:=acFormAdd uses the same verified initial predicate as
        // a native entry start view; the matching original rows stay hidden.
        store("query","CallerEntryFilter","SELECT * FROM named_form_rows WHERE value <> 'excluded'");
        auto entryLayout=namedLayout;
        entryLayout.replace("OnLoad =\"[Event Procedure]\"\n","");
        entryLayout.replace("OnCurrent =\"[Event Procedure]\"\n","");
        store("form","CallerEntryForm",entryLayout);
        store("vba","Form_CallerEntryForm",R"VBA(Sub Form_Open(Cancel As Integer)
If Not Me.FilterOn Or Not Me.DataEntry Then Err.Raise 5
If Me.Recordset.RecordCount<>0 Then Err.Raise 5
End Sub
)VBA");
        int unsafe=0;
        try{commands->member("OpenForm",{VbaValue::string("CallerEntryForm"),VbaValue::integer(0),VbaValue::string("CallerEntryFilter"),VbaValue::string("Len(value)>0"),VbaValue::integer(0)});}
        catch(const linaccess::VbaRuntimeError& error){unsafe=error.number;}assert(unsafe==3251);
        commands->member("OpenForm",{VbaValue::string("CallerEntryForm"),VbaValue::integer(0),VbaValue::string("CallerEntryFilter"),VbaValue::missing(),VbaValue::integer(0)});
        auto entry=locate("CallerEntryForm");auto entryRoot=makePreviewFormObject(*entry),live=entryRoot->member("Recordset",{}).object;
        assert(entryRoot->member("DataEntry",{}).truthy()&&entryRoot->member("FilterOn",{}).truthy()&&live->member("RecordCount",{}).asNumber()==0);
        live->member("AddNew",{});live->assignItem("value",VbaValue::string("new entry"));live->member("Update",{});
        live->assign("Bookmark",live->member("LastModified",{}));assert(live->item("value").asText()=="new entry"&&live->member("RecordCount",{}).asNumber()==1);
        auto clone=entryRoot->member("RecordsetClone",{}).object;assert(clone->member("Updatable",{}).truthy());clone->member("MoveFirst",{});
        clone->member("AddNew",{});clone->assignItem("value",VbaValue::string("new clone"));clone->member("Update",{});
        clone->assign("Bookmark",clone->member("LastModified",{}));assert(clone->item("value").asText()=="new clone");
        clone->member("AddNew",{});clone->assignItem("value",VbaValue::string("excluded"));
        int outside=0;try{clone->member("Update",{});}catch(const linaccess::VbaRuntimeError& error){outside=error.number;}
        assert(outside==3251);clone->member("CancelUpdate",{});
        entryRoot->member("Requery",{});assert(live->member("RecordCount",{}).asNumber()==2);
        assert(query.exec("SELECT COUNT(*) FROM named_form_rows WHERE value='excluded'")&&query.next()&&query.value(0).toInt()==0);query.finish();
        assert(entry->close());QApplication::processEvents();
        commands->member("OpenForm",{VbaValue::string("CallerEntryForm"),VbaValue::integer(0),VbaValue::string("CallerEntryFilter"),VbaValue::missing(),VbaValue::integer(0)});
        entry=locate("CallerEntryForm");entryRoot=makePreviewFormObject(*entry);live=entryRoot->member("Recordset",{}).object;
        assert(live->member("RecordCount",{}).asNumber()==0);
        entryRoot->assign("DataEntry",VbaValue::logical(false));assert(live->member("RecordCount",{}).asNumber()==5);
        assert(entry->close());
        // The same caller-named predicate can initialize a complete
        // native unfiltered query entry session without exposing old rows.
        store("query","CallerEntryQuery","SELECT * FROM named_form_rows ORDER BY id DESC");
        const QJsonObject queryEntryDefinition{{"table","CallerEntryQuery"},{"fields",QJsonArray{"id","value","stamp"}},
            {"form_options",linaccess::NativeFormOptions{true,true,true,false}.definition()}};
        assert(query.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('form','CallerQueryEntryForm',?)"));
        query.addBindValue(QJsonDocument(queryEntryDefinition).toJson(QJsonDocument::Compact));assert(query.exec());query.finish();
        commands->member("OpenForm",{VbaValue::string("CallerQueryEntryForm"),VbaValue::integer(0),VbaValue::string("CallerEntryFilter"),VbaValue::missing(),VbaValue::integer(0)});
        auto queryEntry=locate("CallerQueryEntryForm");auto queryRoot=makePreviewFormObject(*queryEntry),queryRows=queryRoot->member("Recordset",{}).object;
        assert(queryRoot->member("DataEntry",{}).truthy()&&queryRoot->member("FilterOn",{}).truthy()&&queryRows->member("RecordCount",{}).asNumber()==0);
        queryRows->member("AddNew",{});queryRows->assignItem("value",VbaValue::string("query entry"));queryRows->member("Update",{});
        queryRows->assign("Bookmark",queryRows->member("LastModified",{}));assert(queryRows->item("value").asText()=="query entry");
        queryRows->member("AddNew",{});queryRows->assignItem("value",VbaValue::string("excluded"));
        outside=0;try{queryRows->member("Update",{});}catch(const linaccess::VbaRuntimeError& error){outside=error.number;}
        assert(outside==3251);queryRows->member("CancelUpdate",{});queryRoot->member("Requery",{});assert(queryRows->member("RecordCount",{}).asNumber()==1);
        assert(queryEntry->close()&&caller.close());
        assert(query.exec("SELECT value FROM named_form_other WHERE id=2")&&query.next()&&query.value(0).toString()=="unrelated");query.finish();
    }
}

void testOptionGroups() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-option-groups"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery query(db); assert(query.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,choice INTEGER)"));
    assert(query.exec("INSERT INTO records VALUES(1,1)"));
    assert(query.exec("CREATE TABLE events(value INTEGER)"));
    const QByteArray definition=R"FORM(Begin Form
RecordSource ="records"
Begin Section
Height =3000
Begin OptionGroup
Name ="selection"
ControlSource ="choice"
DefaultValue ="1"
Width =3000
Height =2000
AfterUpdate ="[Event Procedure]"
OnClick ="[Event Procedure]"
Begin
Begin ToggleButton
Name ="first"
OptionValue =1
Top =300
End
Begin ToggleButton
Name ="second"
OptionValue =2
Top =800
OnClick ="[Event Procedure]"
End
End
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub BracketValue()
Dim selection As Boolean
selection=False
If [selection]=2 Then
Me.Tag="selected"
Else
Me.Tag="clear"
End If
If [selection].ControlType<>acOptionGroup Then
Err.Raise 5
End If
End Sub
Sub selection_AfterUpdate()
CurrentDb.Execute "INSERT INTO events VALUES(" & Me.selection & ")"
End Sub
Sub selection_Click()
If Me.selection<>2 Then
Err.Raise 5
End If
End Sub
)VBA";
    const auto layout=linaccess::parseAccessFormLayout(QString::fromUtf8(definition));
    assert(layout.controls.size()==3 && layout.controls[1].optionGroupIndex==0 && layout.controls[2].optionGroupIndex==0);
    AccessFormPreview bound("bound options",definition,code,db);
    auto object=makePreviewFormObject(bound);
    auto* first=bound.findChild<QPushButton*>("access-control-first");
    auto* second=bound.findChild<QPushButton*>("access-control-second"); assert(first && second);
    assert(first->isChecked() && !second->isChecked() && object->item("selection").asNumber()==1);
    std::vector<VbaValue> noArguments;
    assert(bound.executeProcedure("BracketValue",noArguments).status==linaccess::VbaExecutionStatus::Completed && object->member("Tag",{}).asText()=="clear");
    bound.show(); QApplication::processEvents();
    QTest::mouseClick(second,Qt::LeftButton);
    assert(!first->isChecked() && second->isChecked() && object->item("selection").asNumber()==2);
    assert(bound.executeProcedure("BracketValue",noArguments).status==linaccess::VbaExecutionStatus::Completed && object->member("Tag",{}).asText()=="selected");
    const auto clicked=bound.eventResult("control:selection:Click");
    assert(!bound.eventResult("control:second:Click"));
    assert(clicked && clicked->status==linaccess::VbaExecutionStatus::Completed);
    assert(query.exec("SELECT value FROM events") && query.next() && query.value(0).toInt()==2 && !query.next()); query.finish();
    assert(bound.close());
    assert(query.exec("SELECT choice FROM records WHERE id=1") && query.next() && query.value(0).toInt()==2); query.finish();
    auto unbound=definition; unbound.replace("RecordSource =\"records\"",""); unbound.replace("ControlSource =\"choice\"","");
    AccessFormPreview plain("unbound options",unbound,{},db); auto plainObject=makePreviewFormObject(plain);
    auto group=plainObject->member("Controls",{VbaValue::string("selection")}).object;
    assert(group->member("ControlType",{}).asNumber()==103 && plainObject->item("selection").asNumber()==1);
    auto children=group->member("Controls",{}).object;
    assert(children->member("Count",{}).asNumber()==2&&children->enumerate().size()==2);
    assert(children->member("Item",{VbaValue::integer(0)}).object->member("Name",{}).asText()=="first");
    assert(group->member("Controls",{VbaValue::string("SECOND")}).object->member("OptionValue",{}).asNumber()==2);
    assert(children->member("Parent",{}).object->member("Name",{}).asText()=="selection");
    try{children->member("Item",{VbaValue::string("selection")});assert(false);}catch(const linaccess::VbaRuntimeError& error){assert(error.number==2465);}
    auto* buttons=plain.findChild<QButtonGroup*>("access-options"); assert(buttons && buttons->checkedButton());
    group->assign("Value",VbaValue{}); assert(plainObject->item("selection").kind==VbaValue::Kind::Null && !buttons->checkedButton());
    group->assign("Value",VbaValue::numeric(2)); assert(buttons->checkedButton()==plain.findChild<QPushButton*>("access-control-second"));
    try { group->assign("Value",VbaValue::numeric(1.5)); assert(false); } catch(const linaccess::VbaRuntimeError& error) { assert(error.number==3251); }
    assert(plainObject->item("selection").asNumber()==2);
    group->member("Requery",{});assert(plainObject->item("selection").asNumber()==2&&!plain.hasUnsavedChanges()&&buttons->checkedButton()==plain.findChild<QPushButton*>("access-control-second"));
    assert(plain.close());
    auto computed=definition;computed.replace("DefaultValue =\"1\"","DefaultValue =\"=(1+1)\"");
    const QByteArray assignChoice=R"VBA(Sub PickFirst()
Me.selection.Controls("first").Value=True
End Sub
Sub PickSecond()
Me.second.Value=True
End Sub
Sub RemapFirst()
Me.selection.Controls("first").OptionValue=7
End Sub
)VBA";
    AccessFormPreview defaultGroup("computed option default",computed,assignChoice,db);
    auto owner=makePreviewFormObject(defaultGroup);auto* selector=defaultGroup.findChild<QComboBox*>("access-record-selector");assert(selector);selector->setCurrentIndex(0);
    assert(owner->item("selection").asNumber()==2&&defaultGroup.findChild<QPushButton*>("access-control-second")->isChecked()&&!defaultGroup.hasUnsavedChanges());
    assert(query.exec("SELECT count(*) FROM records")&&query.next()&&query.value(0).toInt()==1);query.finish();
    auto one=owner->objectMember("first",{}).object,two=owner->objectMember("second",{}).object;
    assert(one->member("OptionValue",{}).numericType==VbaValue::NumericType::Long&&one->member("OptionValue",{}).asNumber()==1&&two->member("OptionValue",{}).asNumber()==2);
    one->assign("Value",VbaValue::logical(false));assert(!defaultGroup.hasUnsavedChanges());
    try{two->assign("Value",VbaValue::logical(false));assert(false);}catch(const linaccess::VbaRuntimeError& error){assert(error.number==3251);}
    assert(defaultGroup.executeProcedure("PickFirst",noArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(one->member("Value",{}).truthy()&&!two->member("Value",{}).truthy()&&owner->item("selection").asNumber()==1&&defaultGroup.hasUnsavedChanges());
    owner->member("Undo",{});
    assert(owner->item("selection").asNumber()==2&&!defaultGroup.hasUnsavedChanges());
    assert(defaultGroup.executeProcedure("PickFirst",noArguments).status==linaccess::VbaExecutionStatus::Completed);
    owner->assign("Dirty",VbaValue::logical(false));
    assert(query.exec("SELECT choice FROM records WHERE id=2")&&query.next()&&query.value(0).toInt()==1);query.finish();
    selector->setCurrentIndex(0);
    assert(owner->item("selection").asNumber()==2&&!defaultGroup.hasUnsavedChanges());
    assert(defaultGroup.executeProcedure("RemapFirst",noArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(one->member("OptionValue",{}).asNumber()==7&&owner->item("selection").asNumber()==2&&!defaultGroup.hasUnsavedChanges());
    // An unselected remap must not write or reset the current group.
    try{one->assign("OptionValue",VbaValue::longInteger(2));assert(false);}catch(const linaccess::VbaRuntimeError& error){assert(error.number==3251);}
    assert(defaultGroup.executeProcedure("PickFirst",noArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(owner->item("selection").asNumber()==7&&defaultGroup.hasUnsavedChanges());
    one->assign("OptionValue",VbaValue::longInteger(7));
    try{one->assign("OptionValue",VbaValue::longInteger(8));assert(false);}catch(const linaccess::VbaRuntimeError& error){assert(error.number==3251);}
    // The currently selected value is deliberately not changed by remapping.
    assert(one->member("OptionValue",{}).asNumber()==7&&owner->item("selection").asNumber()==7);
    owner->assign("Dirty",VbaValue::logical(false));
    assert(query.exec("SELECT choice FROM records WHERE id=3")&&query.next()&&query.value(0).toInt()==7);query.finish();
    assert(defaultGroup.close());
}
