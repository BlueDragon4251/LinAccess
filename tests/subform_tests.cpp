#include "access_form_preview.hpp"
#include "access_form_objects.hpp"
#include "access_query.hpp"
#include "native_stored_form.hpp"
#include "native_form_controls.hpp"
#include <QCheckBox>
#include <QTableWidget>
#include <QDialogButtonBox>
#include <QPushButton>
#include <QTimer>
#include <QJsonDocument>
#include <QSqlQuery>
#include <QLineEdit>
#include <QListView>
#include <QMessageBox>
#include <QClipboard>
#include <QMimeData>
#include "native_document_catalog.hpp"
#include <QComboBox>
#include <QTabWidget>
#include <QTabBar>
#include <QApplication>
#include <QTest>
#include <iostream>
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>
#include <QStyleOptionComboBox>
#include "native_combo_popup_test.hpp"
namespace {
void testNativeDomainLookup() {
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-domain-lookup"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE lookup_values(id INTEGER PRIMARY KEY,label TEXT,qty REAL,moment DATETIME,flag BOOLEAN,cash REAL)"));
    assert(query.exec("INSERT INTO lookup_values VALUES(1,'before',10.5,'2026-11-04 00:00:00',1,12.3456),(2,'O''Brien',3.5,NULL,0,0),(3,'',NULL,NULL,NULL,NULL),(4,NULL,NULL,NULL,NULL,NULL)"));
    assert(query.exec("CREATE TABLE _la_table_schema(table_name TEXT PRIMARY KEY,definition TEXT)"));
    query.prepare("INSERT INTO _la_table_schema VALUES('lookup_values',?)");
    query.addBindValue(QString(R"JSON([{"name":"cash","source_type":"CURRENCY"}])JSON")); assert(query.exec()); query.finish();
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB)"));
    query.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('query','Lookup Alias',?)");
    query.addBindValue(QByteArray("SELECT id,label AS [display name],qty,moment,flag,cash FROM lookup_values")); assert(query.exec()); query.finish();
    query.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('query','Lookup Ordered',?)");
    query.addBindValue(QByteArray("SELECT id,label,qty,moment,flag,cash FROM lookup_values ORDER BY id")); assert(query.exec()); query.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="lookup_values"
Begin Section
Height =1500
Begin TextBox
Name ="Edited"
ControlSource ="label"
End
Begin TextBox
Name ="LookedUp"
ControlSource ="=DLookup(""label"",""lookup_values"",""id=1"")"
Top =400
End
End
End
)FORM";
    const QByteArray module=R"VBA(Sub Checks()
If DLookup("label","lookup_values","id=1")<>"before" Then Err.Raise 5
If DLookup(Expr:="[display name]",Domain:="lookup alias",Criteria:="id=2")<>"O'Brien" Then Err.Raise 5
If Application.DLookup(Domain:="lookup_values",Expr:="qty",Criteria:="id=2")<>3.5 Then Err.Raise 5
If TypeName(DLookup("moment","lookup_values","id=1"))<>"Date" Then Err.Raise 5
If DLookup("moment","lookup_values","id=1")<>DateSerial(2026,11,4) Then Err.Raise 5
If TypeName(DLookup("flag","lookup_values","id=1"))<>"Boolean" Then Err.Raise 5
If DLookup("flag","lookup_values","id=1")<>True Then Err.Raise 5
If TypeName(DLookup("cash","lookup_values","id=1"))<>"Currency" Then Err.Raise 5
If DLookup("cash","lookup_values","id=1")<>CCur("12.3456") Then Err.Raise 5
If DMin("qty","lookup_values")<>3.5 Then Err.Raise 5
If Application.DMax(Domain:="lookup_values",Expr:="qty")<>10.5 Then Err.Raise 5
If DAvg(Expr:="qty",Domain:="lookup_values")<>7 Then Err.Raise 5
If DAvg("qty","lookup_values","id=1")<>10.5 Then Err.Raise 5
If Not IsNull(DMin("qty","lookup_values","id=99")) Then Err.Raise 5
If Not IsNull(DMax("qty","lookup_values","id=3")) Then Err.Raise 5
If Not IsNull(DAvg("qty","lookup_values","id=99")) Then Err.Raise 5
If TypeName(DMin("moment","lookup_values"))<>"Date" Then Err.Raise 5
If DMax("moment","lookup_values")<>DateSerial(2026,11,4) Then Err.Raise 5
If TypeName(Application.DMax("cash","lookup_values"))<>"Currency" Then Err.Raise 5
If DMax("cash","lookup_values")<>CCur("12.3456") Then Err.Raise 5
If DMin("cash","lookup_values")<>CCur(0) Then Err.Raise 5
If TypeName(DSum("cash","lookup_values"))<>"Currency" Then Err.Raise 5
If DSum("cash","lookup_values")<>CCur("12.3456") Then Err.Raise 5
If TypeName(Application.DSum(Expr:="cash",Domain:="lookup_values"))<>"Currency" Then Err.Raise 5
If Application.DSum("CCur(qty)","lookup_values","qty Is Not Null")<>CCur(14) Then Err.Raise 5
If Application.DCount("*","lookup_values")<>4 Then Err.Raise 5
If Application.DCount(Domain:="lookup_values",Expr:="cash")<>2 Then Err.Raise 5
If Application.DCount("cash","lookup_values","id>2")<>0 Then Err.Raise 5
If Not IsNull(Application.DSum("cash","lookup_values","id>2")) Then Err.Raise 5
If DFirst("label","Lookup Ordered")<>"before" Then Err.Raise 5
If Not IsNull(Application.DLast(Domain:="Lookup Ordered",Expr:="label")) Then Err.Raise 5
If DLast("qty","Lookup Ordered","qty Is Not Null")<>3.5 Then Err.Raise 5
If DFirst(Expr:="qty",Domain:="Lookup Ordered",Criteria:="qty Is Not Null")<>10.5 Then Err.Raise 5
If Not IsNull(DFirst("id","Lookup Ordered","id=99")) Then Err.Raise 5
If Not IsNull(DLast("id","Lookup Ordered","id=99")) Then Err.Raise 5
If TypeName(DLast("cash","Lookup Ordered","id=1"))<>"Currency" Then Err.Raise 5
If DLookup("[qty]*2","lookup_values","id=1")<>21 Then Err.Raise 5
If DLookup("[qty]+[id]","lookup_values","id=2")<>5.5 Then Err.Raise 5
If DLookup("[label] & ':' & [id]","lookup_values","id=2")<>"O'Brien:2" Then Err.Raise 5
If TypeName(DLookup("CCur([qty])","lookup_values","id=1"))<>"Currency" Then Err.Raise 5
If DLookup("DateAdd('d',1,[moment])","lookup_values","id=1")<>DateSerial(2026,11,5) Then Err.Raise 5
If Not IsNull(DLookup("[qty]*2","lookup_values","id=99")) Then Err.Raise 5
If DFirst("[qty]*2","Lookup Ordered")<>21 Then Err.Raise 5
If Not IsNull(DLast("[qty]*2","Lookup Ordered")) Then Err.Raise 5
If DMin("[qty]*2","lookup_values")<>7 Then Err.Raise 5
If DMax("[qty]*2","lookup_values")<>21 Then Err.Raise 5
If DAvg("[qty]*2","lookup_values")<>14 Then Err.Raise 5
If DVar("[qty]*2","lookup_values")<>98 Then Err.Raise 5
If Abs(DStDev("[qty]*2","lookup_values")-Sqr(98))>0.000000001 Then Err.Raise 5
If DLookup("IIf([id]=1,'FROM SELECT','other')","lookup_values","id=1")<>"FROM SELECT" Then Err.Raise 5
If DVar("qty","lookup_values")<>24.5 Then Err.Raise 5
If Abs(Application.DStDev(Domain:="lookup_values",Expr:="qty")-Sqr(24.5))>0.000000001 Then Err.Raise 5
If DVarP("[qty]*2","lookup_values")<>49 Then Err.Raise 5
If Application.DStDevP(Domain:="lookup_values",Expr:="[qty]*2")<>7 Then Err.Raise 5
If DVarP(Expr:="qty",Domain:="lookup_values")<>12.25 Then Err.Raise 5
If DStDevP("qty","lookup_values")<>3.5 Then Err.Raise 5
If DVarP("qty","lookup_values","id=1")<>0 Then Err.Raise 5
If DStDevP("qty","lookup_values","id=1")<>0 Then Err.Raise 5
If Not IsNull(DVarP("qty","lookup_values","id=99")) Then Err.Raise 5
If Not IsNull(DStDevP("qty","lookup_values","id=99")) Then Err.Raise 5
If Not IsNull(DVar("qty","lookup_values","id=1")) Then Err.Raise 5
If Not IsNull(DStDev("qty","lookup_values","id=99")) Then Err.Raise 5
If Not IsNull(DLookup("label","lookup_values","id=99")) Then Err.Raise 5
If Not IsNull(DLookup("label","lookup_values","id=4")) Then Err.Raise 5
If IsNull(DLookup("label","lookup_values","id=3")) Then Err.Raise 5
If Len(DLookup("label","lookup_values","id=3"))<>0 Then Err.Raise 5
Dim arbitrary As Long
arbitrary=DLookup("id","lookup_values")
If arbitrary<1 Or arbitrary>4 Then Err.Raise 5
Me!Edited="draft"
If DLookup("label","lookup_values","id=1")<>"before" Then Err.Raise 5
Me.Dirty=False
If DLookup("label","lookup_values","id=1")<>"draft" Then Err.Raise 5
Me.Tag="lookups checked"
End Sub
Sub MissingDomain()
Dim value As Variant
value=DLookup("label","missing_lookup_domain")
End Sub
Sub UnsupportedExpression()
Dim value As Variant
value=DLookup("Sum(qty)","lookup_values")
End Sub
)VBA";
    AccessFormPreview form("lookup test",source,module,db);
    assert(form.findChild<QLineEdit*>("access-control-LookedUp")->text()=="before");
    std::vector<linaccess::VbaValue> args;
    const auto result=form.executeProcedure("Checks",args);
    if(result.status!=linaccess::VbaExecutionStatus::Completed)
        std::cerr<<"Synthetic DLookup: error="<<result.errorNumber<<", line="<<result.line<<", "<<result.explanation<<'\n';
    assert(result.status==linaccess::VbaExecutionStatus::Completed);
    assert(makePreviewFormObject(form)->member("Tag",{}).asText()=="lookups checked");
    assert(query.exec("SELECT label FROM lookup_values WHERE id=1") && query.next() && query.value(0).toString()=="draft"); query.finish();
    assert(form.executeProcedure("MissingDomain",args).errorNumber==3078);
    assert(form.executeProcedure("UnsupportedExpression",args).errorNumber==3251);
    for(const auto& invalid:QStringList{"qty FROM lookup_values","qty;DELETE FROM lookup_values","(SELECT qty FROM lookup_values)","qty, id","qty AS x","qty) --","unknown_function(qty)","Var(qty)","qty OVER()"}) {
        int refused=0;try{(void)linaccess::accessScalarDomainExpression(invalid);}catch(const linaccess::VbaRuntimeError& failure){refused=failure.number;}assert(refused==3251);
    }
    assert(query.exec("SELECT COUNT(*) FROM lookup_values") && query.next() && query.value(0).toInt()==4);query.finish();
    assert(form.close());
}
}
void testNativeLockedLinkedSubform() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-locked-linked-form");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE lock_master(id INTEGER PRIMARY KEY,label TEXT)"));
    assert(sql.exec("CREATE TABLE lock_detail(id INTEGER PRIMARY KEY,owner_id INTEGER NOT NULL,note TEXT)"));
    assert(sql.exec("INSERT INTO lock_master VALUES(1,'first'),(2,'second'),(3,'empty')"));
    assert(sql.exec("INSERT INTO lock_detail VALUES(1,1,'A1'),(2,1,'A2'),(3,2,'B1')"));
    assert(sql.exec("CREATE TABLE _la_objects(kind TEXT,name TEXT,definition TEXT,PRIMARY KEY(kind,name))"));sql.finish();
    const QJsonObject childDef{{"table","lock_detail"},{"fields",QJsonArray{"id","owner_id","note"}},{"form_options",NativeFormOptions{true,true,true,false}.definition()}};
    sql.prepare("INSERT INTO _la_objects VALUES('form','Locked detail',?)");sql.addBindValue(QString::fromUtf8(QJsonDocument(childDef).toJson(QJsonDocument::Compact)));assert(sql.exec());sql.finish();
    QJsonArray controls{QJsonObject{{"type","Subform"},{"name","Details"},{"left",300},{"top",2200},{"width",12000},{"height",7000},{"source_object","Locked detail"},{"link_master_field","id"},{"link_child_field","owner_id"},{"link_edit_existing",true},{"link_add_new",true},{"link_delete_existing",true}}};
    const auto setDesignLock=[&](bool enabled) {
        QTimer::singleShot(0,[&]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog);
            auto* grid=dialog->findChild<QTableWidget*>("native-form-controls-grid");auto* box=dialog->findChild<QCheckBox*>("native-form-control-locked");
            assert(grid&&box&&grid->rowCount()==1);grid->setCurrentCell(0,1);assert(box->isEnabled()&&box->isChecked()!=enabled);box->setChecked(enabled);
            auto* buttons=dialog->findChild<QDialogButtonBox*>(QString(),Qt::FindDirectChildrenOnly);assert(buttons);buttons->button(QDialogButtonBox::Ok)->click();
        });
        assert(editNativeFormControls(nullptr,controls,QStringList{"id","label"},QStringList{"id","label"},"Locked parent",db));
        const auto control=controls[0].toObject();assert(control.value("locked").toBool()==enabled&&control.value("link_edit_existing").toBool()&&control.value("link_add_new").toBool()&&control.value("link_delete_existing").toBool());
    };
    setDesignLock(true);
    auto unlinked=controls[0].toObject();
    for(const auto* key:{"link_master_field","link_child_field","link_edit_existing","link_add_new","link_delete_existing"})unlinked.remove(key);
    int unlinkedRefusal=0;try{(void)nativeFormControls(QJsonArray{unlinked},{"id","label"},{"id","label"},{},"Unsupported lock",db);}catch(const VbaRuntimeError& error){unlinkedRefusal=error.number;}assert(unlinkedRefusal==3251);
    const auto design=[&]{return nativeStoredForm("Locked parent",QJsonObject{{"table","lock_master"},{"fields",QJsonArray{"id","label"}},{"controls",controls}},db);};
    const auto stored=design();const auto verify=[&](int id,int owner,const QString& note) {
        sql.prepare("SELECT owner_id,note FROM lock_detail WHERE id=?");sql.addBindValue(id);assert(sql.exec()&&sql.next()&&sql.value(0).toInt()==owner&&sql.value(1).toString()==note);sql.finish();
    };
    int rejectionSequence=0;
    const auto reject=[&](auto action,int expected){++rejectionSequence;int result=0;try{action();}catch(const VbaRuntimeError& error){result=error.number;}
        if(result!=expected)std::cerr<<"Locked linked subform rejection "<<rejectionSequence<<": expected "<<expected<<", got "<<result<<"\n";
        assert(result==expected);
    };
    {
        AccessFormPreview parent(stored.name,stored.layout,stored.code,db);parent.show();QApplication::setActiveWindow(&parent);QApplication::processEvents();
        auto root=makePreviewFormObject(parent),container=root->objectMember("Details",{}).object;
        auto* child=dynamic_cast<AccessFormPreview*>(parent.findChild<QWidget*>("access-control-Details"));assert(child&&child->hasDataSource());
        auto childRoot=container->member("Form",{}).object;assert(childRoot&&container->member("Locked",{}).truthy()&&child->isEnabled());
        auto* note=child->findChild<QLineEdit*>("access-control-note");auto* parentSelector=parent.findChild<QComboBox*>("access-record-selector");auto* childSelector=child->findChild<QComboBox*>("access-record-selector");
        assert(note&&parentSelector&&childSelector&&note->isReadOnly()&&note->text()=="A1"&&childSelector->count()==3);
        assert(!childRoot->member("AllowEdits",{}).truthy()&&!childRoot->member("AllowAdditions",{}).truthy()&&!childRoot->member("AllowDeletions",{}).truthy()&&childRoot->member("RecordsetType",{}).asNumber()==2);
        note->setFocus();note->selectAll();QTest::keyClicks(note,"forbidden");assert(note->text()=="A1"&&!child->hasUnsavedChanges());
        reject([&]{childRoot->assignItem("note",VbaValue::string("forbidden"));},2448);
        for(const auto* policy:{"AllowEdits","AllowAdditions","AllowDeletions","DataEntry"})
            reject([&]{childRoot->assign(policy,VbaValue::logical(true));},3251);
        reject([&]{childRoot->assign("RecordsetType",VbaValue::integer(0));},3251);
        reject([&]{container->assign("Locked",VbaValue::logical(false));},3251);
        auto live=childRoot->member("Recordset",{}).object,clone=childRoot->member("RecordsetClone",{}).object;
        assert(live&&clone&&!clone->member("Updatable",{}).truthy());
        for(const auto* op:{"Edit","AddNew","Delete"}){
            reject([&]{live->member(op,{});},QString(op)=="Delete"?2046:3251);
            // The existing detached snapshot uses its own explicit
            // read-only exception rather than the live adapter's 3251.
            bool cloneRejected=false;
            try{clone->member(op,{});}catch(const std::runtime_error& error){
                const auto message=QString::fromUtf8(error.what());
                cloneRejected=message==(QString(op)=="Delete"?"DAO: Cannot delete this Recordset":"DAO: Recordset is read-only");
            }
            assert(cloneRejected);
        }
        verify(1,1,"A1");verify(2,1,"A2");verify(3,2,"B1");
        childSelector->setCurrentIndex(2);assert(note->text()=="A2");
        parentSelector->setCurrentIndex(2);assert(note->text()=="B1"&&childSelector->count()==2);
        parentSelector->setCurrentIndex(3);assert(childSelector->count()==1&&note->text().isEmpty());
        parentSelector->setCurrentIndex(1);assert(note->text()=="A1"&&childSelector->count()==3);
        // Parent remains independently editable, even though its child is a snapshot.
        root->assignItem("label",VbaValue::string("changed master"));root->assign("Dirty",VbaValue::logical(false));
        assert(sql.exec("SELECT label FROM lock_master WHERE id=1")&&sql.next()&&sql.value(0).toString()=="changed master");sql.finish();
        verify(1,1,"A1");assert(parent.close());
    }
    // A design-time unlock retains the separately proven write permissions,
    // creating a fresh editable child instead of mutating the old snapshot.
    setDesignLock(false);const auto unlocked=design();
    {
        AccessFormPreview parent(unlocked.name,unlocked.layout,unlocked.code,db);parent.show();QApplication::setActiveWindow(&parent);QApplication::processEvents();
        auto container=makePreviewFormObject(parent)->objectMember("Details",{}).object;
        auto childRoot=container->member("Form",{}).object;auto* child=dynamic_cast<AccessFormPreview*>(parent.findChild<QWidget*>("access-control-Details"));assert(child);
        auto* note=child->findChild<QLineEdit*>("access-control-note");assert(note&&!note->isReadOnly()&&!container->member("Locked",{}).truthy());
        assert(childRoot->member("AllowEdits",{}).truthy()&&childRoot->member("AllowAdditions",{}).truthy()&&childRoot->member("AllowDeletions",{}).truthy());
        note->setFocus();note->selectAll();QTest::keyClicks(note,"edited detail");childRoot->assign("Dirty",VbaValue::logical(false));
        verify(1,1,"edited detail");verify(2,1,"A2");verify(3,2,"B1");
        assert(parent.close());
    }
    // Explicit imported SaveAsText Locked must preserve the linked source,
    // and a truly missing source remains an ordinary unavailable child.
    assert(sql.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB)"));sql.finish();
    sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('form','Imported detail',?)");
    sql.addBindValue(QByteArray("Begin Form\nRecordSource =\"lock_detail\"\nBegin Section\nBegin TextBox\nName =\"note\"\nControlSource =\"note\"\nEnd\nEnd\nEnd"));assert(sql.exec());sql.finish();
    const QByteArray imported=R"FORM(Begin Form
RecordSource ="lock_master"
Begin Section
Begin Subform
Name ="Details"
SourceObject ="Form.Imported detail"
LinkMasterFields ="id"
LinkChildFields ="owner_id"
Locked =NotDefault
Width =4000
Height =4000
End
End
End
)FORM";
    AccessFormPreview fromAccess("Imported parent",imported,{},db);
    auto importedContainer=makePreviewFormObject(fromAccess)->objectMember("Details",{}).object;
    assert(importedContainer->member("Locked",{}).truthy());
    auto importedChild=importedContainer->member("Form",{}).object;assert(importedChild->item("note").asText()=="edited detail"&&!importedChild->member("AllowEdits",{}).truthy());assert(fromAccess.close());
    // The unnamed subform template also carries Locked. The explicit
    // false override remains distinct from the ordinary imported browse-only
    // link policy; neither case invents write permissions.
    auto inherited=imported;inherited.replace("Locked =NotDefault\n","");inherited.replace("Begin Section","Begin Subform\nLocked =NotDefault\nEnd\nBegin Section");
    for(bool overrideLock:{false,true}) {
        auto layout=inherited;if(overrideLock)layout.replace("Name =\"Details\"","Name =\"Details\"\nLocked =0");
        AccessFormPreview preview(overrideLock?"Explicit override":"Inherited lock",layout,{},db);
        auto link=makePreviewFormObject(preview)->objectMember("Details",{}).object;
        assert(link->member("Locked",{}).truthy()!=overrideLock);
        auto source=link->member("Form",{}).object;
        assert(source->item("note").asText()=="edited detail"&&!source->member("AllowEdits",{}).truthy());
        assert(preview.close());
    }
    auto missing=imported;missing.replace("Form.Imported detail","Form.Missing detail");
    AccessFormPreview unavailable("Missing parent",missing,{},db);
    reject([&]{makePreviewFormObject(unavailable)->objectMember("Details",{}).object->member("Form",{});},2455);
    assert(unavailable.close());
}

void testContinuousLinkedBrowseChild() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","continuous-linked-browse");
    db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE BrowseMasters(ID INTEGER PRIMARY KEY, Label TEXT)"));
    assert(query.exec("CREATE TABLE BrowseDetails(ID INTEGER PRIMARY KEY, OwnerID INTEGER NOT NULL, Note TEXT)"));
    assert(query.exec("INSERT INTO BrowseMasters VALUES(1,'first'),(2,'second'),(3,'empty')"));
    assert(query.exec("INSERT INTO BrowseDetails VALUES(1,1,'A1'),(2,1,'A2'),(3,2,'B1')"));
    assert(query.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY AUTOINCREMENT, source_sha256 TEXT NOT NULL, source_filename TEXT NOT NULL, kind TEXT NOT NULL, name TEXT NOT NULL, status TEXT NOT NULL, format TEXT NOT NULL, detail TEXT NOT NULL, source_bytes BLOB, UNIQUE(source_sha256,kind,name,format))"));
    query.finish();
    const auto physical=[&] {
        assert(query.exec("SELECT ID,OwnerID,Note FROM BrowseDetails ORDER BY ID")&&query.next()&&query.value(0).toInt()==1&&query.value(1).toInt()==1&&query.value(2).toString()=="A1"&&query.next()&&query.value(0).toInt()==2&&query.value(1).toInt()==1&&query.value(2).toString()=="A2"&&query.next()&&query.value(0).toInt()==3&&query.value(1).toInt()==2&&query.value(2).toString()=="B1"&&!query.next());query.finish();
        assert(query.exec("SELECT ID,Label FROM BrowseMasters ORDER BY ID")&&query.next()&&query.value(0).toInt()==1&&query.value(1).toString()=="first"&&query.next()&&query.value(0).toInt()==2&&query.value(1).toString()=="second"&&query.next()&&query.value(0).toInt()==3&&query.value(1).toString()=="empty"&&!query.next());query.finish();
    };
    NativeFormOptions childOptions{false,false,false,false};childOptions.defaultView=1;childOptions.recordsetType=2;
    const QString childName="Continuous child";
    const QJsonObject childDef{{"table","BrowseDetails"},{"fields",QJsonArray{"Note"}},{"caption","Details"},{"form_options",childOptions.definition()}};
    (void)nativeStoredForm(childName,childDef,db);
    (void)storeNativeDesign(db,"form",childName,childDef,std::nullopt);
    const QJsonArray controls{QJsonObject{{"type","Subform"},{"name","Details"},{"left",300},{"top",2200},{"width",12000},{"height",7000},{"source_object",childName},{"link_master_field","ID"},{"link_child_field","OwnerID"}}};
    const auto nativeParent=nativeStoredForm("Continuous master",QJsonObject{{"table","BrowseMasters"},{"fields",QJsonArray{"ID","Label"}},{"controls",controls}},db);
    const auto verify=[&](AccessFormPreview& parent,const QString& controlName,const QString& noteName) {
        parent.resize(1200,900);parent.show();QApplication::setActiveWindow(&parent);QApplication::processEvents();
        auto* child=dynamic_cast<AccessFormPreview*>(parent.findChild<QWidget*>("access-control-"+controlName));assert(child&&child->hasDataSource());
        auto parentRoot=makePreviewFormObject(parent),childRoot=makePreviewFormObject(*child);
        auto* list=child->findChild<QListView*>("access-form-continuous",Qt::FindDirectChildrenOnly);
        auto* selector=parent.findChild<QComboBox*>("access-record-selector",Qt::FindDirectChildrenOnly);
        auto* note=child->findChild<QLineEdit*>("access-control-"+noteName);
        assert(list&&selector&&note&&list->isVisible()&&list->model()->rowCount()==2&&list->model()->columnCount()==1&&note->isReadOnly()&&note->text()=="A1");
        assert(childRoot->member("DefaultView",{}).asNumber()==1&&childRoot->member("CurrentView",{}).asNumber()==1&&childRoot->member("RecordsetType",{}).asNumber()==2);
        assert(!childRoot->member("AllowEdits",{}).truthy()&&!childRoot->member("AllowAdditions",{}).truthy()&&!childRoot->member("AllowDeletions",{}).truthy());
        assert(list->model()->data(list->model()->index(0,0)).toString()=="A1"&&list->model()->data(list->model()->index(1,0)).toString()=="A2");
        list->scrollTo(list->model()->index(1,0));QApplication::processEvents();
        const auto row=list->visualRect(list->model()->index(1,0));assert(row.isValid()&&list->viewport()->rect().contains(row.center()));
        QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,row.center());QApplication::processEvents();
        assert(childRoot->member("CurrentRecord",{}).asNumber()==2&&parentRoot->member("CurrentRecord",{}).asNumber()==1&&note->text()=="A2");
        int refused=0;try{childRoot->assignItem(noteName.toUtf8().toStdString(),VbaValue::string("not writable"));}catch(const VbaRuntimeError& error){refused=error.number;}assert(refused==2448);
        physical();
        selector->setCurrentIndex(2);QApplication::processEvents();
        assert(list->isVisible()&&list->model()->rowCount()==1&&list->model()->data(list->model()->index(0,0)).toString()=="B1"&&childRoot->member("CurrentRecord",{}).asNumber()==1&&note->text()=="B1");
        selector->setCurrentIndex(3);QApplication::processEvents();
        assert(list->isVisible()&&list->model()->rowCount()==0&&note->text().isEmpty()&&child->hasDataSource());
        selector->setCurrentIndex(1);QApplication::processEvents();
        assert(list->model()->rowCount()==2&&childRoot->member("CurrentRecord",{}).asNumber()==1&&note->text()=="A1"&&parentRoot->member("CurrentRecord",{}).asNumber()==1);
        assert(!child->hasUnsavedChanges()&&!parent.hasUnsavedChanges());physical();
        assert(parent.close());physical();
    };
    {AccessFormPreview parent(nativeParent.name,nativeParent.layout,nativeParent.code,db);verify(parent,"Details","Note");}
    // An imported continuous child can use the existing proven linked
    // saved-query path; no alternate source or writable query is introduced.
    const auto artifact=[&](const QString& kind,const QString& name,const QByteArray& bytes) {
        assert(query.prepare("INSERT INTO _la_access_artifacts(source_sha256,source_filename,kind,name,status,format,detail,source_bytes) VALUES('fixture','test',?,?,'ok','text','',?)"));
        query.addBindValue(kind);query.addBindValue(name);query.addBindValue(bytes);assert(query.exec());query.finish();
    };
    artifact("query","Imported child query","SELECT d.ID,d.OwnerID AS LinkID,d.Note FROM BrowseDetails AS d INNER JOIN BrowseMasters AS m ON d.OwnerID=m.ID ORDER BY d.ID");
    artifact("form","Imported continuous child",R"FORM(Begin Form
DefaultView =1
RecordSource ="Imported child query"
Width =5100
Begin Section
Height =600
Begin TextBox
Name ="Note"
ControlSource ="Note"
Left = 100
Top = 100
Width = 3500
Height = 350
End
End
End)FORM");
    const QByteArray importedParent=R"FORM(Begin Form
RecordSource ="BrowseMasters"
Width =15000
Begin Section
Height =9500
Begin Subform
Name ="ImportedDetails"
SourceObject ="Form.Imported continuous child"
LinkMasterFields ="ID"
LinkChildFields ="LinkID"
Left =300
Top =600
Width =12000
Height =7000
End
End
End)FORM";
    {AccessFormPreview parent("Imported continuous master",importedParent,{},db);verify(parent,"ImportedDetails","Note");}
}


void testContinuousLinkedEditChild() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","continuous-linked-edit");
    db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE EditMasters(ID INTEGER PRIMARY KEY, Label TEXT)"));
    assert(sql.exec("CREATE TABLE EditDetails(ID INTEGER PRIMARY KEY AUTOINCREMENT, OwnerID INTEGER4 NOT NULL, Note TEXT)"));
    assert(sql.exec("INSERT INTO EditMasters VALUES(1,'first'),(2,'second'),(3,'empty')"));
    assert(sql.exec("INSERT INTO EditDetails VALUES(1,1,'A1'),(2,1,'A2'),(3,2,'B1')"));
    assert(sql.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));sql.finish();
    assert(sql.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY AUTOINCREMENT, source_sha256 TEXT NOT NULL, source_filename TEXT NOT NULL, kind TEXT NOT NULL, name TEXT NOT NULL, status TEXT NOT NULL, format TEXT NOT NULL, detail TEXT NOT NULL, source_bytes BLOB, UNIQUE(source_sha256,kind,name,format))"));sql.finish();
    NativeFormOptions options{true,false,false,false};options.defaultView=1;options.recordsetType=0;
    const QJsonObject childDef{{"table","EditDetails"},{"fields",QJsonArray{"ID","OwnerID","Note"}},{"caption","Details"},{"form_options",options.definition()}};
    (void)nativeStoredForm("Editable continuous child",childDef,db);
    (void)storeNativeDesign(db,"form","Editable continuous child",childDef,std::nullopt);
    const QJsonArray controls{QJsonObject{{"type","Subform"},{"name","Details"},{"left",300},{"top",2200},{"width",12000},{"height",7000},{"source_object","Editable continuous child"},{"link_master_field","ID"},{"link_child_field","OwnerID"},{"link_edit_existing",true}}};
    const auto stored=nativeStoredForm("Editable continuous master",QJsonObject{{"table","EditMasters"},{"fields",QJsonArray{"ID","Label"}},{"controls",controls}},db);
    const auto physical=[&](const QString& a,const QString& b,const QString& c) {
        assert(sql.exec("SELECT ID,OwnerID,Note FROM EditDetails ORDER BY ID")&&sql.next()&&sql.value(0).toInt()==1&&sql.value(1).toInt()==1&&sql.value(2).toString()==a&&sql.next()&&sql.value(0).toInt()==2&&sql.value(1).toInt()==1&&sql.value(2).toString()==b&&sql.next()&&sql.value(0).toInt()==3&&sql.value(1).toInt()==2&&sql.value(2).toString()==c&&!sql.next());sql.finish();
        assert(sql.exec("SELECT COUNT(*) FROM EditMasters")&&sql.next()&&sql.value(0).toInt()==3);sql.finish();
    };
    AccessFormPreview parent(stored.name,stored.layout,stored.code,db);
    parent.resize(1200,900);parent.show();QApplication::setActiveWindow(&parent);QApplication::processEvents();
    auto* child=dynamic_cast<AccessFormPreview*>(parent.findChild<QWidget*>("access-control-Details"));assert(child&&child->hasDataSource());
    auto root=makePreviewFormObject(parent),cr=makePreviewFormObject(*child);
    auto* list=child->findChild<QListView*>("access-form-continuous",Qt::FindDirectChildrenOnly);
    auto* note=child->findChild<QLineEdit*>("access-control-Note");
    auto* owner=child->findChild<QLineEdit*>("access-control-OwnerID");
    auto* id=child->findChild<QLineEdit*>("access-control-ID");
    auto* master=parent.findChild<QComboBox*>("access-record-selector",Qt::FindDirectChildrenOnly);
    assert(list&&note&&owner&&id&&master&&list->isVisible()&&list->model()->rowCount()==2&&note->parentWidget()==list->viewport()&&!note->isReadOnly()&&owner->isReadOnly()&&id->isReadOnly());
    assert(cr->member("AllowEdits",{}).truthy()&&!cr->member("AllowAdditions",{}).truthy()&&!cr->member("AllowDeletions",{}).truthy());
    const auto edit=[&](const QString& value){note->setFocus();note->selectAll();QTest::keyClicks(note,value);assert(child->hasUnsavedChanges());};
    edit("edited A1");physical("A1","A2","B1");
    list->scrollTo(list->model()->index(1,0));QApplication::processEvents();
    const auto row=list->visualRect(list->model()->index(1,0));assert(row.isValid());
    QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,QPoint(row.left()+8,row.center().y()));QApplication::processEvents();
    assert(cr->member("CurrentRecord",{}).asNumber()==2&&root->member("CurrentRecord",{}).asNumber()==1&&note->text()=="A2");
    physical("edited A1","A2","B1");
    edit("edited A2");cr->assign("Dirty",VbaValue::logical(false));physical("edited A1","edited A2","B1");
    edit("unsaved");cr->member("Undo",{});assert(note->text()=="edited A2"&&!child->hasUnsavedChanges());physical("edited A1","edited A2","B1");
    int denied=0;try{cr->assignItem("OwnerID",VbaValue::integer(2));}catch(const VbaRuntimeError& error){denied=error.number;}assert(denied==2448);
    master->setCurrentIndex(2);QApplication::processEvents();assert(list->isVisible()&&list->model()->rowCount()==1&&note->text()=="B1");
    edit("edited B1");cr->assign("Dirty",VbaValue::logical(false));physical("edited A1","edited A2","edited B1");
    master->setCurrentIndex(3);QApplication::processEvents();assert(list->isVisible()&&list->model()->rowCount()==0&&note->text().isEmpty());
    master->setCurrentIndex(1);QApplication::processEvents();assert(list->isVisible()&&list->model()->rowCount()==2&&note->text()=="edited A1");
    assert(!child->hasUnsavedChanges()&&!parent.hasUnsavedChanges()&&parent.close());physical("edited A1","edited A2","edited B1");
}

void testContinuousLinkedWriteChild() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","continuous-linked-write");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery q(db);
    assert(q.exec("CREATE TABLE WriteMasters(ID INTEGER PRIMARY KEY AUTOINCREMENT, Label TEXT)"));
    assert(q.exec("CREATE TABLE WriteDetails(ID INTEGER PRIMARY KEY AUTOINCREMENT, OwnerID INTEGER4 NOT NULL, Note TEXT NOT NULL DEFAULT 'fresh', HiddenNote TEXT DEFAULT 'hidden')"));
    assert(q.exec("INSERT INTO WriteMasters VALUES(1,'first'),(2,'second'),(3,'empty')"));
    assert(q.exec("INSERT INTO WriteDetails(ID,OwnerID,Note) VALUES(1,1,'A1'),(2,1,'A2'),(3,2,'B1')"));
    assert(q.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY AUTOINCREMENT, source_sha256 TEXT NOT NULL, source_filename TEXT NOT NULL, kind TEXT NOT NULL, name TEXT NOT NULL, status TEXT NOT NULL, format TEXT NOT NULL, detail TEXT NOT NULL, source_bytes BLOB, UNIQUE(source_sha256,kind,name,format))"));q.finish();
    NativeFormOptions opt{true,true,true,false};opt.defaultView=1;
    const QJsonObject def{{"table","WriteDetails"},{"fields",QJsonArray{"ID","OwnerID","Note"}},{"caption","Details"},{"form_options",opt.definition()}};
    (void)nativeStoredForm("Write child",def,db);(void)storeNativeDesign(db,"form","Write child",def,std::nullopt);
    const QJsonArray controls{QJsonObject{{"type","Subform"},{"name","Details"},{"left",300},{"top",2200},{"width",12000},{"height",7000},{"source_object","Write child"},{"link_master_field","ID"},{"link_child_field","OwnerID"},{"link_edit_existing",true},{"link_add_new",true},{"link_delete_existing",true}}};
    const auto stored=nativeStoredForm("Write master",QJsonObject{{"table","WriteMasters"},{"fields",QJsonArray{"ID","Label"}},{"controls",controls}},db);
    AccessFormPreview parent(stored.name,stored.layout,stored.code,db);parent.resize(1200,900);parent.show();QApplication::setActiveWindow(&parent);QApplication::processEvents();
    auto* child=dynamic_cast<AccessFormPreview*>(parent.findChild<QWidget*>("access-control-Details"));assert(child&&child->hasDataSource());
    auto root=makePreviewFormObject(parent),cr=makePreviewFormObject(*child);
    auto* list=child->findChild<QListView*>("access-form-continuous",Qt::FindDirectChildrenOnly);
    auto* note=child->findChild<QLineEdit*>("access-control-Note");
    auto* owner=child->findChild<QLineEdit*>("access-control-OwnerID");
    auto* master=parent.findChild<QComboBox*>("access-record-selector",Qt::FindDirectChildrenOnly);
    assert(list&&note&&owner&&master&&list->isVisible()&&list->model()->rowCount()==3&&list->model()->headerData(2,Qt::Vertical).toString()=="*");
    const auto count=[&]{assert(q.exec("SELECT count(*) FROM WriteDetails")&&q.next());const auto n=q.value(0).toInt();q.finish();return n;};
    const auto mastersUnchanged=[&]{assert(q.exec("SELECT ID,Label FROM WriteMasters ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toString()=="first"&&q.next()&&q.value(0).toInt()==2&&q.value(1).toString()=="second"&&q.next()&&q.value(0).toInt()==3&&q.value(1).toString()=="empty"&&!q.next());q.finish();};
    const auto verify=[&](int id,int owner,const QString& note) {assert(q.prepare("SELECT OwnerID,Note,HiddenNote FROM WriteDetails WHERE ID=?"));q.addBindValue(id);assert(q.exec()&&q.next()&&q.value(0).toInt()==owner&&q.value(1).toString()==note&&q.value(2).toString()=="hidden"&&!q.next());q.finish();};
    const auto select=[&](int n){list->scrollTo(list->model()->index(n,0));QApplication::processEvents();const auto row=list->visualRect(list->model()->index(n,0));assert(row.isValid()&&list->viewport()->rect().contains(QPoint(row.left()+8,row.center().y())));QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,QPoint(row.left()+8,row.center().y()));QApplication::processEvents();};
    const auto edit=[&](const QString& text){note->setFocus();note->selectAll();QTest::keyClicks(note,text);assert(child->hasUnsavedChanges());};
    select(2);assert(cr->member("NewRecord",{}).truthy()&&!child->hasUnsavedChanges()&&note->text()=="fresh"&&count()==3);
    assert(cr->item("OwnerID").asNumber()==1&&owner->isReadOnly());edit("new A");
    cr->assign("Dirty",VbaValue::logical(false));assert(count()==4&&list->model()->rowCount()==4&&!cr->member("NewRecord",{}).truthy());verify(4,1,"new A");
    select(3);assert(cr->member("NewRecord",{}).truthy());edit("abandon");cr->member("Undo",{});assert(!child->hasUnsavedChanges()&&count()==4&&note->text()=="fresh");
    master->setCurrentIndex(3);QApplication::processEvents();assert(root->member("CurrentRecord",{}).asNumber()==3&&list->isVisible()&&list->model()->rowCount()==1&&cr->member("NewRecord",{}).truthy()&&cr->item("OwnerID").asNumber()==3);
    edit("new C");cr->assign("Dirty",VbaValue::logical(false));assert(count()==5&&list->model()->rowCount()==2);verify(5,3,"new C");
    select(0);assert(cr->member("CurrentRecord",{}).asNumber()==1);
    QTest::keyClick(list,Qt::Key_C,Qt::ControlModifier);assert(QApplication::clipboard()->mimeData()->hasFormat("application/x-linaccess-record-v1")&&QApplication::clipboard()->text().split('\n').value(1)=="5\t3\tnew C\thidden");mastersUnchanged();
    const auto confirm=[&](QMessageBox::StandardButton button){QTimer::singleShot(0,[button]{auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box&&box->button(button));box->button(button)->click();});QTest::keyClick(list,Qt::Key_Delete);QApplication::processEvents();};
    confirm(QMessageBox::No);assert(count()==5&&root->member("CurrentRecord",{}).asNumber()==3);mastersUnchanged();verify(5,3,"new C");
    select(0);confirm(QMessageBox::Yes);assert(count()==4&&list->model()->rowCount()==1&&root->member("CurrentRecord",{}).asNumber()==3);mastersUnchanged();verify(1,1,"A1");verify(2,1,"A2");verify(3,2,"B1");verify(4,1,"new A");
    master->setCurrentIndex(2);QApplication::processEvents();assert(list->model()->rowCount()==2&&note->text()=="B1");
    select(0);QTest::keyClick(list,Qt::Key_Plus,Qt::ControlModifier);QApplication::processEvents();assert(cr->member("NewRecord",{}).truthy()&&root->member("CurrentRecord",{}).asNumber()==2&&count()==4);mastersUnchanged();
    assert(!child->hasUnsavedChanges()&&!parent.hasUnsavedChanges()&&parent.close()&&count()==4);
}


void testContinuousLinkedComboChild() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","continuous-linked-combo");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery q(db);
    assert(q.exec("CREATE TABLE ComboMasters(ID INTEGER PRIMARY KEY AUTOINCREMENT, Label TEXT)"));
    assert(q.exec("CREATE TABLE ComboDetails(ID INTEGER PRIMARY KEY AUTOINCREMENT, OwnerID INTEGER4 NOT NULL, Choice INTEGER4, Category TEXT DEFAULT 'A', Note TEXT DEFAULT 'fresh', HiddenNote TEXT DEFAULT 'hidden')"));
    assert(q.exec("CREATE TABLE ComboChoices(ID INTEGER4, Label TEXT)"));
    assert(q.exec("INSERT INTO ComboMasters VALUES(1,'first'),(2,'second'),(3,'empty')"));
    assert(q.exec("INSERT INTO ComboChoices VALUES(10,'First caption'),(20,'Second caption')"));
    assert(q.exec("INSERT INTO ComboDetails(ID,OwnerID,Choice,Category,Note) VALUES(1,1,10,'A','A1'),(2,1,20,'B','A2'),(3,2,10,'A','B1')"));
    assert(q.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY AUTOINCREMENT,source_sha256 TEXT NOT NULL,source_filename TEXT NOT NULL,kind TEXT NOT NULL,name TEXT NOT NULL,status TEXT NOT NULL,format TEXT NOT NULL,detail TEXT NOT NULL,source_bytes BLOB,UNIQUE(source_sha256,kind,name,format))"));q.finish();
    NativeFormOptions opt{true,true,true,false};opt.defaultView=1;
    const QJsonObject control{{"type","ComboBox"},{"name","ChosenCaption"},{"control_source","Choice"},
        {"row_source_type","Table/Query"},{"row_source","SELECT ID,Label FROM ComboChoices ORDER BY ID"},
        {"column_count",2},{"bound_column",1},{"column_widths","0;1800"},{"limit_to_list",true},{"left",4200},{"top",240},{"width",3300},{"height",420}};
    const QJsonObject valueList{{"type","ComboBox"},{"name","CategoryCaption"},{"control_source","Category"},
        {"row_source_type","Value List"},{"row_source","A;Alpha;B;Beta"},{"column_count",2},{"bound_column",1},
        {"column_widths","0;1800"},{"limit_to_list",false},{"left",4200},{"top",1000},{"width",3300},{"height",420}};
    const QJsonObject def{{"table","ComboDetails"},{"fields",QJsonArray{"ID","OwnerID","Note"}},{"caption","Details"},{"controls",QJsonArray{control,valueList}},{"form_options",opt.definition()}};
    (void)nativeStoredForm("Lookup child",def,db);(void)storeNativeDesign(db,"form","Lookup child",def,std::nullopt);
    const QJsonArray controls{QJsonObject{{"type","Subform"},{"name","Details"},{"left",300},{"top",2200},{"width",12000},{"height",7000},{"source_object","Lookup child"},{"link_master_field","ID"},{"link_child_field","OwnerID"},{"link_edit_existing",true},{"link_add_new",true},{"link_delete_existing",true}}};
    const auto stored=nativeStoredForm("Lookup master",QJsonObject{{"table","ComboMasters"},{"fields",QJsonArray{"ID","Label"}},{"controls",controls}},db);
    AccessFormPreview parent(stored.name,stored.layout,stored.code,db);parent.resize(1200,900);parent.show();QApplication::setActiveWindow(&parent);QApplication::processEvents();
    auto* child=dynamic_cast<AccessFormPreview*>(parent.findChild<QWidget*>("access-control-Details"));assert(child&&child->hasDataSource());
    auto root=makePreviewFormObject(parent),cr=makePreviewFormObject(*child),pick=cr->objectMember("ChosenCaption",{}).object,category=cr->objectMember("CategoryCaption",{}).object;
    auto* list=child->findChild<QListView*>("access-form-continuous",Qt::FindDirectChildrenOnly);
    auto* combo=child->findChild<QComboBox*>("access-control-ChosenCaption");
    auto* categoryWidget=child->findChild<QComboBox*>("access-control-CategoryCaption");
    auto* owner=child->findChild<QLineEdit*>("access-control-OwnerID");
    auto* master=parent.findChild<QComboBox*>("access-record-selector",Qt::FindDirectChildrenOnly);
    assert(list&&combo&&categoryWidget&&owner&&master&&list->isVisible()&&categoryWidget->isVisible()&&categoryWidget->parentWidget()==list->viewport()&&combo->isVisible()&&combo->parentWidget()==list->viewport()&&owner->isReadOnly()&&list->model()->rowCount()==3);
    const auto physical=[&](int id,int owner,int key,const QString& note,const QString& categoryKey) {
        assert(q.prepare("SELECT OwnerID,Choice,Note,HiddenNote,Category FROM ComboDetails WHERE ID=?"));q.addBindValue(id);
        assert(q.exec()&&q.next()&&q.value(0).toInt()==owner&&q.value(1).toInt()==key&&q.value(2).toString()==note&&q.value(3).toString()=="hidden"&&q.value(4).toString()==categoryKey&&!q.next());q.finish();
    };
    const auto masters=[&]{assert(q.exec("SELECT ID,Label FROM ComboMasters ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toString()=="first"&&q.next()&&q.value(0).toInt()==2&&q.value(1).toString()=="second"&&q.next()&&q.value(0).toInt()==3&&q.value(1).toString()=="empty"&&!q.next());q.finish();};
    const auto arrow=[&](QComboBox* widget){QStyleOptionComboBox option;option.initFrom(widget);option.rect=widget->rect();option.editable=true;
        const auto rect=widget->style()->subControlRect(QStyle::CC_ComboBox,&option,QStyle::SC_ComboBoxArrow,widget);assert(rect.isValid());return rect.center();};
    const auto choose=[&](QComboBox* widget,int row){linaccess_test::clickContinuousComboChoice(widget,row);};
    const auto activePopup=[&](QComboBox* widget){QTest::mouseClick(widget,Qt::LeftButton,Qt::NoModifier,arrow(widget));QApplication::processEvents();assert(widget->view()->isVisible());};
    const auto rowRect=[&](int row){return list->visualRect(list->model()->index(row,0));};
    const auto current=rowRect(0);const auto other=rowRect(1);const auto target=combo->mapTo(list->viewport(),arrow(combo))+other.topLeft()-current.topLeft();
    assert(list->viewport()->rect().contains(target));QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,target);QApplication::processEvents();
    assert(combo->view()->isVisible()&&cr->member("CurrentRecord",{}).asNumber()==2&&root->member("CurrentRecord",{}).asNumber()==1);
    choose(combo,0);assert(child->hasUnsavedChanges()&&pick->member("Value",{}).asNumber()==10);physical(2,1,20,"A2","B");
    cr->member("Undo",{});QApplication::processEvents();assert(pick->member("Value",{}).asNumber()==20&&!child->hasUnsavedChanges());
    activePopup(combo);choose(combo,0);activePopup(categoryWidget);choose(categoryWidget,0);assert(category->member("Value",{}).asText()=="A");
    const auto selectFirst=[&]{const auto first=rowRect(0);const QPoint mark(first.left()+8,first.center().y());assert(list->viewport()->rect().contains(mark));QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,mark);QApplication::processEvents();};
    selectFirst();assert(!child->hasUnsavedChanges()&&cr->member("CurrentRecord",{}).asNumber()==1);physical(1,1,10,"A1","A");physical(2,1,10,"A2","A");physical(3,2,10,"B1","A");masters();
    int denied=0;try{cr->assignItem("OwnerID",VbaValue::integer(2));}catch(const VbaRuntimeError& error){denied=error.number;}assert(denied==2448);
    master->setCurrentIndex(2);QApplication::processEvents();assert(root->member("CurrentRecord",{}).asNumber()==2&&list->model()->rowCount()==2&&combo->currentText()=="First caption"&&pick->member("Value",{}).asNumber()==10);
    activePopup(combo);choose(combo,1);activePopup(categoryWidget);choose(categoryWidget,1);cr->assign("Dirty",VbaValue::logical(false));physical(3,2,20,"B1","B");masters();
    master->setCurrentIndex(3);QApplication::processEvents();assert(root->member("CurrentRecord",{}).asNumber()==3&&list->model()->rowCount()==1&&cr->member("NewRecord",{}).truthy()&&cr->item("OwnerID").asNumber()==3&&pick->member("Value",{}).kind==VbaValue::Kind::Null&&category->member("Value",{}).asText()=="A");
    activePopup(combo);choose(combo,1);activePopup(categoryWidget);choose(categoryWidget,1);cr->assign("Dirty",VbaValue::logical(false));assert(!child->hasUnsavedChanges()&&list->model()->rowCount()==2);physical(4,3,20,"fresh","B");masters();
    physical(1,1,10,"A1","A");physical(2,1,10,"A2","A");physical(3,2,20,"B1","B");
    assert(parent.close()&&!parent.hasUnsavedChanges());masters();
}

void testSubforms() {
    testNativeLockedLinkedSubform();
    testContinuousLinkedBrowseChild();
    testContinuousLinkedEditChild();
    testContinuousLinkedWriteChild();
    testContinuousLinkedComboChild();
    testNativeDomainLookup();
    auto db=QSqlDatabase::addDatabase("QSQLITE","embedded-form-test"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE items(id INTEGER PRIMARY KEY,name TEXT,amount REAL)"));
    assert(query.exec("INSERT INTO items VALUES(1,'before',10.5),(2,'second',3.5),(3,'nullable',NULL)"));
    assert(query.exec("CREATE VIEW amount_domain AS SELECT id,amount FROM items WHERE id<3"));
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB)"));
    const QByteArray childSource=R"FORM(Begin Form
RecordSource ="items"
OnLoad ="[Event Procedure]"
OnUnload ="[Event Procedure]"
OnClose ="[Event Procedure]"
Begin Section
Height =1500
Begin TextBox
Name ="child_name"
Tag ="field metadata"
ControlSource ="name"
End
Begin TextBox
Name ="allow_close"
Top =400
End
Begin TextBox
Name ="total"
ControlSource ="=Sum([amount])"
Top =800
End
Begin TextBox
Name ="nonnull"
ControlSource ="=Count([amount])"
End
Begin TextBox
Name ="rowcount"
ControlSource ="=Count(*)"
End
Begin TextBox
Name ="localized"
ControlSource ="=Wenn(IstNull([total]);0;[total])"
End
Begin TextBox
Name ="domain_sum"
ControlSource ="=DSum(""amount"",""items"",""id<3"")"
End
Begin TextBox
Name ="domain_none"
ControlSource ="=DSum(""amount"",""items"",""id<0"")"
End
Begin TextBox
Name ="domain_count"
ControlSource ="=DCount(""amount"",""items"")"
End
Begin TextBox
Name ="domain_view"
ControlSource ="=DSum(""amount*2"",""amount_domain"")"
End
Begin TextBox
Name ="eager_error"
ControlSource ="=IIf(True,1,1/0)"
End
End
End
)FORM";
    const QByteArray childCode=R"VBA(
Sub CurrencyCheck()
Me!allow_close = CCur("922337203685477.5807")
End Sub
Sub DomainCheck()
Me!allow_close = DSum("amount", "items", "id=" & 2)
End Sub
Sub DomainFailure()
On Error GoTo Failed
Me!allow_close = DSum("amount", "missing_domain")
Exit Sub
Failed:
Me!allow_close = Err.Number
End Sub
Sub Form_Load()
Me!allow_close = 1
End Sub
Sub Form_Unload(Cancel As Integer)
If Me!allow_close = 0 Then
Cancel = 1
End If
End Sub
Sub Form_Close()
Me!allow_close = 2
End Sub
)VBA";
    const auto artifact=[&](const char* kind,const char* name,const QByteArray& bytes) {
        query.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES(?,?,?)");
        query.addBindValue(kind); query.addBindValue(name); query.addBindValue(bytes); assert(query.exec()); query.finish();
    };
    artifact("form","child",childSource); artifact("vba","Form_child",childCode);
    const QByteArray parentSource=R"FORM(Begin Form
Tag ="parent metadata"
Begin Section
Height =4000
Begin Subform
Name ="embedded records"
SourceObject ="Form.child"
Width =7000
Height =3500
End
Begin TextBox
Name ="offset"
Top =3500
End
Begin TextBox
Name ="combined"
ControlSource ="=[embedded records].[Form]![total]+[offset]"
Top =3800
End
Begin ComboBox
Name ="lookup"
RowSource ="SELECT id,name,amount FROM items ORDER BY id"
RowSourceType ="Table/Query"
BoundColumn =2
ColumnCount =3
End
Begin TextBox
Name ="lookup_id"
ControlSource ="=[lookup].Column(0)"
End
Begin TextBox
Name ="lookup_first"
ControlSource ="=[lookup].Column(1;0)"
End
Begin TextBox
Name ="global_offset"
ControlSource ="=[Formulare]![parent]![offset]+1"
End
Begin ComboBox
Name ="ordinal"
RowSource ="SELECT id,name,amount FROM items ORDER BY id"
BoundColumn =0
ColumnCount =3
End
Begin TextBox
Name ="manual_error"
End
Begin TextBox
Name ="cycle_one"
ControlSource ="=[cycle_two]"
End
Begin TextBox
Name ="cycle_two"
ControlSource ="=[cycle_one]"
End
End
End
)FORM";
    const QByteArray parentCode=R"VBA(
Sub Refresh()
Me![embedded records].Requery
End Sub
Sub Change()
Dim frm As Form
Set frm = Me![embedded records].Form
frm!child_name = "edited"
Me("embedded " & "records").Tag = "child metadata"
Me.Tag = Me.Tag & ":changed"
Me!offset = 2
End Sub
Sub CheckErrors()
Me!offset = CVErr(2015)
Me!manual_error = CStr(IsError(Me!combined))
End Sub
)VBA";
    const QByteArray defaultCode=R"VBA(Sub WriteDefault()
Dim child As Object
Set child=Forms("default parent")("embedded records").Form
child("child_name").Value="default call"
child.Dirty=False
End Sub
Function ReadDefault() As String
ReadDefault=Forms("default parent")("embedded records").Form("child_name")
End Function
Sub RestoreDefault()
Forms("default parent")("embedded records").Form("child_name").Value="before"
Forms("default parent")("embedded records").Form.Dirty=False
End Sub
)VBA";
    {
        AccessFormPreview defaultParent("default parent",parentSource,defaultCode,db);
        std::vector<linaccess::VbaValue> args;
        const auto read=defaultParent.executeProcedure("ReadDefault",args);
        assert(read.status==linaccess::VbaExecutionStatus::Completed && read.typedReturnValue->asText()=="before");
        assert(defaultParent.executeProcedure("WriteDefault",args).status==linaccess::VbaExecutionStatus::Completed);
        assert(query.exec("SELECT name FROM items WHERE id=1") && query.next() && query.value(0).toString()=="default call"); query.finish();
        assert(defaultParent.executeProcedure("RestoreDefault",args).status==linaccess::VbaExecutionStatus::Completed);
        assert(query.exec("SELECT name FROM items WHERE id=1") && query.next() && query.value(0).toString()=="before"); query.finish();
        assert(defaultParent.close());
    }
    AccessFormPreview parent("parent",parentSource,parentCode,db);
    auto* child=dynamic_cast<AccessFormPreview*>(parent.findChild<QWidget*>("access-control-embedded records"));
    assert(child && !child->isWindow() && child->hasDataSource());
    assert(child->eventResult("OnLoad") && child->eventResult("OnLoad")->status==linaccess::VbaExecutionStatus::Completed);
    auto form=makePreviewFormObject(parent)->member("Controls",{linaccess::VbaValue::string("embedded records")}).object->member("Form",{}).object;
    auto controls=form->member("Controls",{}).object;
    auto name=controls->member("Item",{linaccess::VbaValue::string("child_name")}).object;
    assert(name->member("Tag",{}).asText()=="field metadata");
    bool nullTag=false;
    try { name->assign("Tag",{}); } catch(const linaccess::VbaRuntimeError& error) { nullTag=error.number==94; }
    assert(nullTag && name->member("Tag",{}).asText()=="field metadata");
    assert(makePreviewFormObject(parent)->member("Tag",{}).asText()=="parent metadata");
    auto allow=controls->member("Item",{linaccess::VbaValue::string("allow_close")}).object;
    assert(form->item("total").asNumber()==14);
    assert(form->item("domain_sum").asNumber()==14);
    assert(form->item("domain_none").kind==linaccess::VbaValue::Kind::Null);
    assert(form->item("domain_count").asNumber()==2);
    assert(form->item("domain_view").asNumber()==28);
    std::vector<linaccess::VbaValue> domainArgs;
    assert(child->executeProcedure("CurrencyCheck",domainArgs).status==linaccess::VbaExecutionStatus::Completed);
    const auto preservedCurrency=allow->member("Value",{});
    assert(preservedCurrency.kind==linaccess::VbaValue::Kind::Currency && preservedCurrency.asText()=="922337203685477.5807");

    assert(child->executeProcedure("DomainCheck",domainArgs).status==linaccess::VbaExecutionStatus::Completed);
    assert(allow->member("Value",{}).asNumber()==3.5);
    assert(child->executeProcedure("DomainFailure",domainArgs).status==linaccess::VbaExecutionStatus::Completed);
    assert(allow->member("Value",{}).asNumber()==3078);
    allow->assign("Value",linaccess::VbaValue::numeric(1));

    assert(form->item("nonnull").asNumber()==2);
    assert(form->item("rowcount").asNumber()==3);
    assert(form->item("localized").asNumber()==14);
    const auto eager=form->item("eager_error");
    assert(eager.kind==linaccess::VbaValue::Kind::Error && eager.errorNumber==11);
    const auto parentControls=makePreviewFormObject(parent)->member("Controls",{}).object;
    const auto lookup=parentControls->member("Item",{linaccess::VbaValue::string("lookup")}).object;
    assert(lookup->member("Column",{linaccess::VbaValue::numeric(0)}).kind==linaccess::VbaValue::Kind::Null);
    lookup->assign("Value",linaccess::VbaValue::string("second"));
    assert(lookup->member("Value",{}).asText()=="second");
    assert(lookup->member("Column",{linaccess::VbaValue::numeric(0)}).asNumber()==2);
    assert(lookup->member("Column",{linaccess::VbaValue::numeric(2)}).asNumber()==3.5);
    assert(lookup->member("Column",{linaccess::VbaValue::numeric(1),linaccess::VbaValue::numeric(0)}).asText()=="before");
    assert(makePreviewFormObject(parent)->item("lookup_id").asNumber()==2);
    lookup->assign("Value",linaccess::VbaValue::string("nullable"));
    assert(lookup->member("Column",{linaccess::VbaValue::numeric(2)}).kind==linaccess::VbaValue::Kind::Null);
    const auto ordinal=parentControls->member("Item",{linaccess::VbaValue::string("ordinal")}).object;
    ordinal->assign("Value",linaccess::VbaValue::numeric(1));
    assert(ordinal->member("Column",{linaccess::VbaValue::numeric(0)}).asNumber()==2);
    assert(ordinal->member("Value",{}).asNumber()==1);
    assert(name->member("Value",{}).asText()=="before");
    assert(makePreviewFormsObject(parent)->member("Count",{}).asNumber()==1);
    assert(query.exec("UPDATE items SET name='external' WHERE id=1")); query.finish();
    std::vector<linaccess::VbaValue> arguments;
    assert(parent.executeProcedure("Refresh",arguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(name->member("Value",{}).asText()=="external");
    assert(parent.executeProcedure("Change",arguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(makePreviewFormObject(parent)->member("Tag",{}).asText()=="parent metadata:changed");
    assert(makePreviewFormObject(parent)->item("combined").asNumber()==16);
    assert(makePreviewFormObject(parent)->item("global_offset").asNumber()==3);
    assert(makePreviewFormObject(parent)->item("lookup_first").asText()=="before");
    assert(parent.findChild<QLineEdit*>("access-control-combined")->text()=="16");
    assert(parent.executeProcedure("CheckErrors",arguments).status==linaccess::VbaExecutionStatus::Completed);
    const auto propagated=makePreviewFormObject(parent)->item("combined");
    assert(propagated.kind==linaccess::VbaValue::Kind::Error && propagated.errorNumber==2015);
    assert(makePreviewFormObject(parent)->item("manual_error").asText()=="True");
    const auto cyclic=makePreviewFormObject(parent)->item("cycle_one");
    assert(cyclic.kind==linaccess::VbaValue::Kind::Error && cyclic.errorNumber==2455);
    linaccess::AccessQueryModel sql;
    bool rejectedError=false;
    try { sql.execute(db,"SELECT Forms!parent!combined"); }
    catch(const linaccess::VbaRuntimeError& error) { rejectedError=error.number==13; }
    assert(rejectedError);
    parentControls->member("Item",{linaccess::VbaValue::string("offset")}).object->assign("Value",linaccess::VbaValue::numeric(2));
    assert(makePreviewFormObject(parent)->member("Controls",{linaccess::VbaValue::string("embedded records")}).object->member("Tag",{}).asText()=="child metadata");
    allow->assign("Value",linaccess::VbaValue::numeric(0));
    assert(!parent.close());
    assert(form->member("Name",{}).asText()=="child");
    assert(!child->eventResult("OnClose"));
    assert(query.exec("SELECT name FROM items WHERE id=1") && query.next() && query.value(0).toString()=="edited"); query.finish();
    allow->assign("Value",linaccess::VbaValue::numeric(1));
    assert(parent.close());
    assert(child->eventResult("OnClose") && child->eventResult("OnClose")->status==linaccess::VbaExecutionStatus::Completed);
    bool closed=false;
    try { (void)form->member("Name",{}); } catch(const linaccess::VbaRuntimeError& error) { closed=error.number==2450; }
    assert(closed);

    auto linked=parentSource;
    linked.replace("SourceObject =\"Form.child\"","SourceObject =\"Form.child\"\nLinkMasterFields =\"id\"\nLinkChildFields =\"id\"");
    AccessFormPreview unsupported("linked",linked,parentCode,db);
    const auto rejected=unsupported.executeProcedure("Refresh",arguments);
    assert(rejected.status==linaccess::VbaExecutionStatus::Error && rejected.errorNumber==3251);
    assert(unsupported.close());
    // Imported saved SELECT child can be browsed with a proven integral
    // projection; existing unsupported direct/interactive imports remain.
    assert(query.exec("CREATE TABLE link_master(id INTEGER PRIMARY KEY, label TEXT)"));assert(query.exec("INSERT INTO link_master VALUES(1,'A'),(2,'B')"));assert(query.exec("CREATE TABLE link_detail(id INTEGER PRIMARY KEY,owner_id INTEGER,note TEXT)"));assert(query.exec("INSERT INTO link_detail VALUES(1,1,'A1'),(2,2,'B1'),(3,NULL,'unlinked')"));query.finish();
    artifact("query","linked_import_query",QByteArray("SELECT d.id,d.owner_id AS link_id,d.note,m.label FROM link_detail AS d INNER JOIN link_master AS m ON d.owner_id=m.id ORDER BY d.id"));
    artifact("form","linked_import_child",QByteArray(R"FORM(Begin Form
RecordSource ="linked_import_query"
Begin Section
Height =1800
Begin TextBox
Name ="note"
ControlSource ="note"
Width =1800
Height =300
End
End
End)FORM"));
    const QByteArray linkedImport=R"FORM(Begin Form
RecordSource ="link_master"
Begin Section
Height =5000
Begin Subform
Name ="query child"
SourceObject ="Form.linked_import_child"
LinkMasterFields ="id"
LinkChildFields ="link_id"
Width =4000
Height =4000
End
End
End)FORM";
    {
        AccessFormPreview imported("linked imported query",linkedImport,{},db);auto* child=dynamic_cast<AccessFormPreview*>(imported.findChild<QWidget*>("access-control-query child"));assert(child && child->hasDataSource());auto* childNote=child->findChild<QLineEdit*>("access-control-note");auto* parentSelector=imported.findChild<QComboBox*>("access-record-selector");assert(childNote && parentSelector && childNote->isReadOnly() && childNote->text()=="A1");parentSelector->setCurrentIndex(2);assert(childNote->text()=="B1" && child->findChild<QComboBox*>("access-record-selector")->count()==2);assert(imported.close());
    }

    // The imported inline RecordSource shape is common in Access SaveAsText.
    // Nonunique and nullable master keys are browse-only; every component must
    // match, and a Null component must never reveal unrelated rows.
    assert(query.exec("CREATE TABLE link_browse_master(id INTEGER PRIMARY KEY,group_id INTEGER,channel INTEGER)"));assert(query.exec("INSERT INTO link_browse_master VALUES(1,10,1),(2,10,2),(3,10,1),(4,NULL,1),(5,10,NULL),(6,20,1)"));assert(query.exec("CREATE TABLE link_browse_detail(id INTEGER PRIMARY KEY,owner_id INTEGER,channel_id INTEGER,note TEXT)"));assert(query.exec("INSERT INTO link_browse_detail VALUES(1,10,1,'10-1'),(2,10,2,'10-2'),(3,20,1,'20-1'),(4,NULL,1,'no owner'),(5,10,NULL,'no channel')"));query.finish();
    const QByteArray browseChild=R"FORM(Begin Form
RecordSource ="link_browse_detail"
Begin Section
Height =1800
Begin TextBox
Name ="note"
ControlSource ="note"
Width =1800
Height =300
End
End
End)FORM";
    int sequence=0;
    for(bool inlineQuery:{false,true}) {
        QByteArray childSource=browseChild;
        if(inlineQuery)childSource.replace("RecordSource =\"link_browse_detail\"","RecordSource =\"SELECT id,owner_id,channel_id,note FROM link_browse_detail ORDER BY id\"");
        const auto childName=QString("linked_browse_child_%1").arg(++sequence);artifact("form",childName.toUtf8().constData(),childSource);
        auto layout=linkedImport;layout.replace("RecordSource =\"link_master\"","RecordSource =\"link_browse_master\"");layout.replace("Form.linked_import_child",("Form."+childName).toUtf8());layout.replace("LinkMasterFields =\"id\"","LinkMasterFields =\"group_id;channel\"");layout.replace("LinkChildFields =\"link_id\"","LinkChildFields =\"owner_id;channel_id\"");
        AccessFormPreview imported(QString("linked browse %1").arg(sequence),layout,{},db);auto* child=dynamic_cast<AccessFormPreview*>(imported.findChild<QWidget*>("access-control-query child"));assert(child && child->hasDataSource());auto* childNote=child->findChild<QLineEdit*>("access-control-note");auto* parentSelector=imported.findChild<QComboBox*>("access-record-selector");auto* childSelector=child->findChild<QComboBox*>("access-record-selector");assert(childNote && parentSelector && childSelector && childNote->isReadOnly());
        const QStringList expected{"10-1","10-2","10-1","","","20-1"};for(int i=0;i<expected.size();++i) {parentSelector->setCurrentIndex(i+1);assert(child->hasDataSource() && childSelector->count()==(expected[i].isEmpty()?1:2) && childNote->text()==expected[i]);}
        parentSelector->setCurrentIndex(0);assert(childSelector->count()==1 && childNote->text().isEmpty());assert(imported.close());
    }

    // Actual Qt tab pages contain independent bound controls rather than
    // drawing every page's contents over each other on one form canvas.
    const QByteArray tabLayout=R"FORM(Begin Form
RecordSource ="items"
Width =9000
Begin Section
Height =5000
Begin Tab
Name ="DetailsTab"
Left =200
Top =200
Width =6000
Height =3500
Begin
Begin Page
Name ="NamePage"
Caption ="Name"
PageIndex =0
Left =350
Top =700
Width =5700
Height =2700
Begin
Begin TextBox
Name ="TabName"
ControlSource ="name"
Left =500
Top =900
Width =2000
Height =400
End
End
End
Begin Page
Name ="AmountPage"
Caption ="Amount"
PageIndex =1
Left =350
Top =700
Width =5700
Height =2700
Begin
Begin TextBox
Name ="TabAmount"
ControlSource ="amount"
Left =500
Top =900
Width =2000
Height =400
End
End
End
Begin Page
Name ="HiddenPage"
Caption ="Hidden"
PageIndex =2
Visible =0
Left =350
Top =700
Width =5700
Height =2700
End
End
End
End
End)FORM";
    {
        const auto parsed=linaccess::parseAccessFormLayout(QString::fromUtf8(tabLayout));assert(parsed.controls.size()==6 && parsed.controls[1].tabOwnerIndex==0 && parsed.controls[2].tabPageIndex==1 && parsed.controls[4].tabPageIndex==3);
        const QByteArray tabCode=R"VBA(Sub PageDemo()
Dim p As Object
Dim n As Long
For Each p In Me.Controls("DetailsTab").Pages
    n = n + 1
Next
If n <> 3 Then Err.Raise 5
If Me.Controls("DetailsTab").ControlType <> acTabCtl Then Err.Raise 5
If Me.Controls("DetailsTab").Pages("AmountPage").ControlType <> acPage Then Err.Raise 5
If Me.Controls("DetailsTab").Pages("AmountPage").Controls.Count <> 1 Then Err.Raise 5
If Me.Controls("DetailsTab").Pages("AmountPage").Controls("TabAmount").Value <> 3.5 Then Err.Raise 5
Me.Controls("DetailsTab").Pages("AmountPage").Caption = "Renamed amount"
Me.Controls("DetailsTab").Pages("AmountPage").PageIndex = 0
Me.Controls("DetailsTab").Value = 0
If Me.Controls("DetailsTab").Pages(0).Name <> "AmountPage" Then Err.Raise 5
End Sub
)VBA";
        AccessFormPreview imported("tab example",tabLayout,tabCode,db);imported.show();QApplication::processEvents();auto* tabs=imported.findChild<QTabWidget*>("access-control-DetailsTab");auto* first=imported.findChild<QLineEdit*>("access-control-TabName");auto* second=imported.findChild<QLineEdit*>("access-control-TabAmount");auto* selector=imported.findChild<QComboBox*>("access-record-selector");assert(tabs && first && second && selector && tabs->count()==3 && tabs->currentIndex()==0 && first->parentWidget()==tabs->widget(0) && second->parentWidget()==tabs->widget(1) && first->isVisible() && !second->isVisible() && !tabs->isTabVisible(2));
        auto tab=makePreviewControlsObject(imported)->member("Item",{linaccess::VbaValue::string("DetailsTab")}).object;assert(tab && tab->member("Value",{}).asText()=="0" && !imported.hasUnsavedChanges());
        QTest::mouseClick(tabs->tabBar(),Qt::LeftButton,Qt::NoModifier,tabs->tabBar()->tabRect(1).center());assert(tabs->currentIndex()==1 && !first->isVisible() && second->isVisible() && tab->member("Value",{}).asText()=="1" && !imported.hasUnsavedChanges());
        selector->setCurrentIndex(2);assert(tabs->currentIndex()==1 && second->text()=="3.5" && first->text()=="second");tab->assign("Value",linaccess::VbaValue::integer(0));assert(tabs->currentIndex()==0 && first->isVisible() && !second->isVisible() && !imported.hasUnsavedChanges());int rejected=0;try{tab->assign("Value",linaccess::VbaValue::integer(2));}catch(const linaccess::VbaRuntimeError& error){rejected=error.number;}assert(rejected==5 && tabs->currentIndex()==0);
        auto pages=tab->member("Pages",{}).object;assert(pages && pages->member("Count",{}).asText()=="3" && pages->enumerate().size()==3);auto amountPage=pages->member("Item",{linaccess::VbaValue::string("AmountPage")}).object;auto namePage=pages->member("Item",{linaccess::VbaValue::integer(0)}).object;assert(amountPage && namePage && amountPage->member("Visible",{}).truthy() && amountPage->member("PageIndex",{}).asText()=="1" && !second->isVisible());auto scoped=amountPage->member("Controls",{}).object;assert(scoped && scoped->member("Count",{}).asText()=="1");int outside=0;try{(void)scoped->member("Item",{linaccess::VbaValue::string("TabName")});}catch(const linaccess::VbaRuntimeError& error){outside=error.number;}assert(outside==2465);
        std::vector<linaccess::VbaValue> pageArguments;const auto pageAction=imported.executeProcedure("PageDemo",pageArguments);if(pageAction.status!=linaccess::VbaExecutionStatus::Completed){std::cerr<<"Tab Pages VBA failure "<<pageAction.errorNumber<<" line "<<pageAction.line<<" "<<pageAction.explanation<<"\n";assert(false);}assert(tabs->currentIndex()==0 && tabs->widget(0)==second->parentWidget() && tabs->tabText(0)=="Renamed amount" && amountPage->member("PageIndex",{}).asText()=="0" && pages->enumerate()[0].object->member("Name",{}).asText()=="AmountPage" && !imported.hasUnsavedChanges());
        namePage->assign("PageIndex",linaccess::VbaValue::integer(0));assert(tabs->widget(0)==first->parentWidget() && amountPage->member("PageIndex",{}).asText()=="1");amountPage->assign("Visible",linaccess::VbaValue::logical(false));assert(!amountPage->member("Visible",{}).truthy() && tabs->currentIndex()==0);amountPage->assign("Visible",linaccess::VbaValue::logical(true));tab->assign("Value",linaccess::VbaValue::integer(0));assert(first->isVisible() && !imported.hasUnsavedChanges());
        first->setFocus();first->selectAll();QTest::keyClicks(first,"tab edited");QTest::mouseClick(tabs->tabBar(),Qt::LeftButton,Qt::NoModifier,tabs->tabBar()->tabRect(1).center());assert(imported.hasUnsavedChanges());selector->setCurrentIndex(3);assert(!imported.hasUnsavedChanges() && query.exec("SELECT name FROM items WHERE id=2") && query.next() && query.value(0).toString()=="tab edited");query.finish();assert(imported.close());assert(query.exec("UPDATE items SET name='second' WHERE id=2"));query.finish();
    }
    // User page changes fire Change exactly once; programmatic Value, order
    // and visibility changes remain silent, including inside the handler.
    {
        auto eventful=tabLayout;eventful.replace("Name =\"DetailsTab\"","Name =\"DetailsTab\"\nOnChange =\"[Event Procedure]\"");
        const QByteArray code=R"VBA(Sub DetailsTab_Change()
Me.Tag = Me.Tag & CStr(Me.Controls("DetailsTab").Value)
If Me.Tag = "110" Then Me.Controls("DetailsTab").Value = 1
End Sub
)VBA";
        AccessFormPreview imported("tab change example",eventful,code,db);imported.show();QApplication::processEvents();auto* tabs=imported.findChild<QTabWidget*>("access-control-DetailsTab");auto form=makePreviewFormObject(imported);auto tab=makePreviewControlsObject(imported)->member("Item",{linaccess::VbaValue::string("DetailsTab")}).object;auto amountPage=tab->member("Pages",{linaccess::VbaValue::string("AmountPage")}).object;assert(tabs && tabs->currentIndex()==0 && form->member("Tag",{}).asText().empty());
        const auto click=[&](int i){QTest::mouseClick(tabs->tabBar(),Qt::LeftButton,Qt::NoModifier,tabs->tabBar()->tabRect(i).center());};click(1);assert(tabs->currentIndex()==1 && form->member("Tag",{}).asText()=="1" && !imported.hasUnsavedChanges());click(1);assert(form->member("Tag",{}).asText()=="1");
        tab->assign("Value",linaccess::VbaValue::integer(0));assert(tabs->currentIndex()==0 && form->member("Tag",{}).asText()=="1");tabs->tabBar()->setFocus();QTest::keyClick(tabs->tabBar(),Qt::Key_Right);assert(tabs->currentIndex()==1 && form->member("Tag",{}).asText()=="11");
        amountPage->assign("Visible",linaccess::VbaValue::logical(false));assert(tabs->currentIndex()==0 && form->member("Tag",{}).asText()=="11");amountPage->assign("Visible",linaccess::VbaValue::logical(true));amountPage->assign("PageIndex",linaccess::VbaValue::integer(0));amountPage->assign("PageIndex",linaccess::VbaValue::integer(1));assert(form->member("Tag",{}).asText()=="11");tab->assign("Value",linaccess::VbaValue::integer(1));click(0);assert(tabs->currentIndex()==1 && form->member("Tag",{}).asText()=="110" && !imported.hasUnsavedChanges());
        tab->assign("Style",linaccess::VbaValue::integer(2));assert(tab->member("Style",{}).asText()=="2" && tabs->tabBar()->isHidden());QTest::keyClick(tabs,Qt::Key_Tab,Qt::ControlModifier);assert(tabs->currentIndex()==1 && form->member("Tag",{}).asText()=="110");tab->assign("Value",linaccess::VbaValue::integer(0));assert(tabs->currentIndex()==0 && form->member("Tag",{}).asText()=="110");tab->assign("Style",linaccess::VbaValue::integer(1));assert(!tabs->tabBar()->isHidden() && !tabs->tabBar()->styleSheet().isEmpty());tab->assign("Style",linaccess::VbaValue::integer(0));assert(tabs->tabBar()->styleSheet().isEmpty() && tab->member("Style",{}).asText()=="0" && !imported.hasUnsavedChanges() && imported.close());
    }

    {
        auto wizard=tabLayout;wizard.replace("Name =\"DetailsTab\"","Name =\"DetailsTab\"\nStyle =2");AccessFormPreview imported("wizard tab",wizard,{},db);imported.show();QApplication::processEvents();auto* tabs=imported.findChild<QTabWidget*>("access-control-DetailsTab");auto tab=makePreviewControlsObject(imported)->member("Item",{linaccess::VbaValue::string("DetailsTab")}).object;assert(tabs && tabs->tabBar()->isHidden() && tab->member("Style",{}).asText()=="2" && tabs->currentIndex()==0);tab->assign("Value",linaccess::VbaValue::integer(1));assert(tabs->currentIndex()==1 && tabs->tabBar()->isHidden() && !imported.hasUnsavedChanges() && imported.close());
    }
    auto unsupportedTab=tabLayout;unsupportedTab.replace("PageIndex =1","PageIndex =0");bool invalidPage=false;try{(void)linaccess::parseAccessFormLayout(QString::fromUtf8(unsupportedTab));}catch(const std::exception&){invalidPage=true;}assert(invalidPage);

    auto cycle=parentSource; cycle.replace("Form.child","Form.cycle"); artifact("form","cycle",cycle);
    AccessFormPreview recursive("cycle",cycle,parentCode,db);
    const auto recursion=recursive.executeProcedure("Refresh",arguments);
    assert(recursion.status==linaccess::VbaExecutionStatus::Error && recursion.errorNumber==2455);
    assert(recursive.close());

    const QByteArray wrappedSource=R"FORM(Begin Form
Caption ="A ""quoted"" "
    "caption"
RecordSource ="SELECT id,na"
    "me,amount FROM items ORDER BY id"
Begin Section
Height =1500
Begin TextBox
Name ="bound name"
ControlSource ="na"
    "me"
End
Begin ComboBox
Name ="wrapped rows"
ColumnCount =2
RowSource ="SELECT id,na"
    "me FROM items ORDER BY id"
End
End
End
)FORM";
    const auto escaped=linaccess::parseAccessFormLayout(QString::fromUtf8(R"FORM(Begin Form
Caption ="A \"quoted\" "
    "caption"
Tag ="C:\data\folder"
Begin Section
Begin TextBox
Name ="escaped expression"
ControlSource ="=DSum(\"amount\",\"items\",\"id<3\")"
End
End
End
)FORM"));
    assert(escaped.caption=="A \"quoted\" caption");
    assert(escaped.tag==R"(C:\data\folder)");
    assert(escaped.controls.size()==1);
    assert(escaped.controls.front().controlSource==R"(=DSum("amount","items","id<3"))");
    const auto decoded=linaccess::parseAccessFormLayout(QString::fromUtf8(wrappedSource));
    assert(decoded.caption=="A \"quoted\" caption" && decoded.recordSource=="SELECT id,name,amount FROM items ORDER BY id");
    assert(linaccess::parseAccessFormText(QString::fromUtf8(wrappedSource)).recordSource==decoded.recordSource);
    AccessFormPreview wrapped("wrapped source",wrappedSource,{},db);
    assert(wrapped.hasDataSource());
    assert(makePreviewFormObject(wrapped)->item("bound name").asText()=="edited");
    const auto wrappedRows=makePreviewFormObject(wrapped)->member("Controls",{linaccess::VbaValue::string("wrapped rows")}).object;
    assert(wrappedRows->member("Column",{linaccess::VbaValue::numeric(1),linaccess::VbaValue::numeric(0)}).asText()=="edited");
    assert(wrapped.close());

    AccessFormPreview failedSource("failed source",parentSource,parentCode,db);
    assert(query.exec("DROP TABLE items")); query.finish();
    const auto failedRequery=failedSource.executeProcedure("Refresh",arguments);
    assert(failedRequery.status==linaccess::VbaExecutionStatus::Error && failedRequery.errorNumber==3078);
    auto* unavailable=dynamic_cast<AccessFormPreview*>(failedSource.findChild<QWidget*>("access-control-embedded records"));
    assert(unavailable && !unavailable->hasDataSource());
    assert(failedSource.close());
}
