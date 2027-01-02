#include "access_form_preview.hpp"
#include "access_form_objects.hpp"
#include "access_table_model.hpp"
#include "dao_database.hpp"
#include "vba_qt_value.hpp"
#include "jet_sql_functions.hpp"
#include "native_stored_form.hpp"
#include <QJsonArray>
#include <QJsonObject>
#include <QJsonDocument>
#include <QComboBox>
#include <QCheckBox>
#include <QTemporaryDir>
#include <QTableView>
#include <QMessageBox>
#include <QApplication>
#include <QLineEdit>
#include <QSqlQuery>
#include <iostream>
#include <QSqlError>
#include <QTimer>
#include <QPushButton>
#include <QTest>
#include <QLabel>
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>

static void testNativeObservedWrites() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("observed.sqlite");
    {
        auto db=QSqlDatabase::addDatabase("QSQLITE","observed-form");db.setDatabaseName(path);assert(db.open());
        auto other=QSqlDatabase::addDatabase("QSQLITE","observed-peer");other.setDatabaseName(path);assert(other.open());
        QSqlQuery sql(db),peer(other);
        assert(sql.exec("CREATE TABLE conflict_rows(id INTEGER PRIMARY KEY,label TEXT COLLATE NOCASE,qty INTEGER,note TEXT,raw BLOB)"));
        assert(sql.exec("INSERT INTO conflict_rows VALUES(1,'Alpha',1,NULL,X''),(2,'Second',2,'',X'00')"));
        assert(sql.exec("CREATE TABLE conflict_audit(id INTEGER)"));sql.finish();
        const QByteArray source=R"FORM(Begin Form
RecordSource ="conflict_rows"
AllowEdits =-1
AllowDeletions =-1
AllowAdditions =0
AfterUpdate ="[Event Procedure]"
Begin Section
Begin TextBox
Name ="id"
ControlSource ="id"
Width =1600
Height =300
End
Begin TextBox
Name ="qty"
ControlSource ="qty"
Top =400
Width =1600
Height =300
End
End
End
)FORM";
        const QByteArray code="Private Sub Form_AfterUpdate()\nCurrentDb.Execute \"INSERT INTO conflict_audit VALUES(1)\"\nEnd Sub\n";
        AccessFormPreview form("Optimistic form",source,code,db);form.show();QApplication::processEvents();
        auto root=makePreviewFormObject(form);auto commands=makePreviewApplicationObject(form)->member("DoCmd",{}).object;auto* qty=form.findChild<QLineEdit*>("access-control-qty");auto* id=form.findChild<QLineEdit*>("access-control-id");
        auto* save=form.findChild<QPushButton*>("access-save-record");auto* status=form.findChild<QLabel*>("access-record-status");
        assert(form.hasDataSource()&&qty&&id&&save&&status&&root->item("id").asNumber()==1);
        qty->setFocus();qty->selectAll();QTest::keyClicks(qty,"9");id->setFocus();QApplication::processEvents();assert(form.hasUnsavedChanges());
        assert(peer.exec("UPDATE conflict_rows SET label='ALPHA' WHERE id=1"));peer.finish();
        QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();
        assert(form.hasUnsavedChanges()&&root->item("qty").asNumber()==9&&status->text().contains("inzwischen geändert"));
        assert(sql.exec("SELECT label,qty,(SELECT count(*) FROM conflict_audit) FROM conflict_rows WHERE id=1")&&sql.next()&&sql.value(0).toString()=="ALPHA"&&sql.value(1).toInt()==1&&sql.value(2).toInt()==0);sql.finish();
        root->member("Undo",{});root->member("Requery",{});assert(root->item("qty").asNumber()==1&&!form.hasUnsavedChanges());
        root->objectMember("qty",{}).object->assign("Value",VbaValue::longInteger(9));QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();assert(!form.hasUnsavedChanges());
        assert(sql.exec("SELECT label,qty,typeof(raw),length(raw),(SELECT count(*) FROM conflict_audit) FROM conflict_rows WHERE id=1")&&sql.next()&&sql.value(0).toString()=="ALPHA"&&sql.value(1).toInt()==9&&sql.value(2).toString()=="blob"&&sql.value(3).toInt()==0&&sql.value(4).toInt()==1);sql.finish();
        assert(peer.exec("UPDATE conflict_rows SET raw=X'AA00' WHERE id=1"));peer.finish();
        int deletionError=0;try{commands->member("RunCommand",{VbaValue::longInteger(223)});}catch(const VbaRuntimeError& error){deletionError=error.number;}
        assert(deletionError==3197&&!form.hasUnsavedChanges()&&root->item("id").asNumber()==1);
        assert(sql.exec("SELECT count(*) FROM conflict_rows")&&sql.next()&&sql.value(0).toInt()==2);sql.finish();
        root->member("Requery",{});
        QTimer confirmation;confirmation.setInterval(1);QObject::connect(&confirmation,&QTimer::timeout,&form,[&]{
            if(auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget())){assert(box->objectName()=="access-delete-confirm");box->button(QMessageBox::Yes)->click();}
        });
        confirmation.start();commands->member("RunCommand",{VbaValue::longInteger(223)});confirmation.stop();
        assert(sql.exec("SELECT id FROM conflict_rows")&&sql.next()&&sql.value(0).toInt()==2&&!sql.next());sql.finish();assert(form.close());

        assert(sql.exec("CREATE TABLE grid_conflict(id INTEGER PRIMARY KEY,label TEXT COLLATE NOCASE,qty INTEGER,raw BLOB)"));
        assert(sql.exec("INSERT INTO grid_conflict VALUES(1,'Text',1,X''),(2,'Other',2,X'00')"));sql.finish();
        AccessTableModel model(nullptr,db);model.setEditStrategy(QSqlTableModel::OnManualSubmit);model.setTable("grid_conflict");assert(model.select());
        QTableView view;view.setModel(&model);view.show();QApplication::processEvents();
        const auto qtyColumn=model.fieldIndex("qty");
        assert(model.setData(model.index(0,qtyColumn),9));
        assert(peer.exec("UPDATE grid_conflict SET label='TEXT' WHERE id=1"));peer.finish();
        assert(!model.submitTransactionally()&&model.lastError().nativeErrorCode()=="3197"&&model.isDirty()&&model.data(model.index(0,qtyColumn),Qt::EditRole).toInt()==9);
        assert(sql.exec("SELECT label,qty FROM grid_conflict WHERE id=1")&&sql.next()&&sql.value(0).toString()=="TEXT"&&sql.value(1).toInt()==1);sql.finish();
        model.revertRow(0);assert(model.select());assert(model.setData(model.index(0,qtyColumn),9)&&model.submitTransactionally());
        assert(sql.exec("SELECT qty,typeof(raw),length(raw) FROM grid_conflict WHERE id=1")&&sql.next()&&sql.value(0).toInt()==9&&sql.value(1).toString()=="blob"&&sql.value(2).toInt()==0);sql.finish();
        assert(peer.exec("UPDATE grid_conflict SET raw=X'AA' WHERE id=1"));peer.finish();
        assert(model.stageRecordDeletions({0})&&!model.submitTransactionally()&&model.lastError().nativeErrorCode()=="3197"&&model.isPendingRecordDeleted(0));
        assert(sql.exec("SELECT count(*) FROM grid_conflict")&&sql.next()&&sql.value(0).toInt()==2);sql.finish();
        model.revertRow(0);assert(model.select()&&model.stageRecordDeletions({0})&&model.submitTransactionally());
        assert(sql.exec("SELECT id FROM grid_conflict")&&sql.next()&&sql.value(0).toInt()==2&&!sql.next());sql.finish();
        // Without a primary key, two indistinguishable physical rows must
        // never be updated as if they were the same selected record.
        assert(sql.exec("CREATE TABLE ambiguous_grid(label TEXT,qty INTEGER)"));assert(sql.exec("INSERT INTO ambiguous_grid VALUES('same',1),('same',1)"));sql.finish();
        model.setTable("ambiguous_grid");assert(model.select()&&model.setData(model.index(0,1),2));
        assert(!model.submitTransactionally()&&model.lastError().nativeErrorCode()=="3197"&&model.isDirty());
        assert(sql.exec("SELECT count(*),sum(qty) FROM ambiguous_grid")&&sql.next()&&sql.value(0).toInt()==2&&sql.value(1).toInt()==2);sql.finish();
        model.revertRow(0);view.close();
    }
    QSqlDatabase::removeDatabase("observed-peer");QSqlDatabase::removeDatabase("observed-form");
}

static void testNativeLiveRecordsetEdit() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("live-edit.sqlite");
    auto db=QSqlDatabase::addDatabase("QSQLITE","direct-form-edit");db.setDatabaseName(path);assert(db.open());
    auto peer=QSqlDatabase::addDatabase("QSQLITE","direct-form-edit-peer");peer.setDatabaseName(path);assert(peer.open());installJetSqlFunctions(peer);
    QSqlQuery sql(db),other(peer);auto database=makeDaoDatabase(db),table=database->member("CreateTableDef",{VbaValue::string("edit_rows")}).object;
    for(const auto& [name,type]:{std::pair{"id",4},std::pair{"qty",4},std::pair{"money",5}}) {
        auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(type)}).object;
        if(std::string_view(name)=="qty"){field->assign("ValidationRule",VbaValue::string(">=0"));field->assign("ValidationText",VbaValue::string("Menge positiv"));}
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    }
    auto index=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;index->assign("Primary",VbaValue::logical(true));
    index->member("Fields",{}).object->member("Append",{index->member("CreateField",{VbaValue::string("id")})});
    table->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});
    database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    database->member("Execute",{VbaValue::string("INSERT INTO edit_rows VALUES(1,1,1.0001)")});database->member("Execute",{VbaValue::string("INSERT INTO edit_rows VALUES(2,2,2.0002)")});
    assert(sql.exec("CREATE TABLE edit_audit(id INTEGER)"));
    assert(sql.exec("CREATE TRIGGER edit_rekey AFTER UPDATE ON edit_rows WHEN NEW.qty=77 BEGIN UPDATE edit_rows SET id=11 WHERE id=NEW.id; END"));sql.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="edit_rows"
OrderBy ="id ASC"
OrderByOn =-1
AllowEdits =-1
AllowAdditions =0
AfterUpdate ="[Event Procedure]"
Begin Section
Begin TextBox
Name ="id"
ControlSource ="id"
Width =1600
Height =300
End
Begin TextBox
Name ="qty"
ControlSource ="qty"
Top =400
Width =1600
Height =300
End
Begin TextBox
Name ="money"
ControlSource ="money"
Top =800
Width =1600
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub Form_AfterUpdate()
CurrentDb.Execute "INSERT INTO edit_audit VALUES(1)"
End Sub
Sub EditViaVba()
Dim r As DAO.Recordset
Set r=Me.Recordset
r.Edit
r!qty=7
r.Fields("money").Value=CCur("1.2345")
Me.Recordset.Update
End Sub
)VBA";
    AccessFormPreview form("direct DAO form edit",source,code,db);form.show();QApplication::processEvents();
    auto root=makePreviewFormObject(form),live=root->member("Recordset",{}).object,clone=root->member("RecordsetClone",{}).object;
    auto qty=live->member("Fields",{VbaValue::string("qty")}).object;clone->member("MoveFirst",{});
    const auto expect=[](int code,const std::function<void()>& operation){int actual=0;try{operation();}catch(const VbaRuntimeError& error){actual=error.number;}assert(actual==code);};
    const auto verify=[&](int quantity,int audits,std::int64_t amount) {assert(sql.exec("SELECT qty,money,(SELECT count(*) FROM edit_audit) FROM edit_rows WHERE id=1")&&sql.next()&&sql.value(0).toInt()==quantity&&qtFieldValue(sql.value(1),"CURRENCY_REAL").currencyUnits==amount&&sql.value(2).toInt()==audits);sql.finish();};
    assert(form.hasDataSource()&&root->item("id").asNumber()==1&&clone->item("qty").asNumber()==1);
    expect(3251,[&]{qty->assign("Value",VbaValue::longInteger(3));});
    live->member("Edit",{});assert(live->member("EditMode",{}).asNumber()==1&&qty->member("DataUpdatable",{}).truthy());
    expect(3164,[&]{live->assignItem("id",VbaValue::longInteger(4));});
    live->assignItem("qty",VbaValue::longInteger(-1));
    assert(root->item("qty").asNumber()==1&&live->item("qty").asNumber()==-1&&!form.hasUnsavedChanges()&&clone->item("qty").asNumber()==1);
    expect(2501,[&]{live->member("MoveNext",{});});expect(2501,[&]{root->member("Refresh",{});});
    expect(2501,[&]{root->member("Requery",{});});
    expect(3317,[&]{live->member("Update",{});});assert(live->member("EditMode",{}).asNumber()==1&&live->item("qty").asNumber()==-1);verify(1,0,10001);
    live->assignItem("qty",VbaValue::longInteger(3));root->member("Recordset",{}).object->member("Update",{});
    assert(live->member("EditMode",{}).asNumber()==0&&root->item("qty").asNumber()==3&&clone->item("qty").asNumber()==3);verify(3,0,10001);
    assert(live->member("LastModified",{}).bytes==live->member("Bookmark",{}).bytes);
    expect(383,[&]{live->assign("LastModified",live->member("Bookmark",{}));});
    live->member("Edit",{});qty->assign("Value",VbaValue::longInteger(4));assert(!form.close());live->member("CancelUpdate",{});assert(root->item("qty").asNumber()==3&&live->item("qty").asNumber()==3);verify(3,0,10001);
    // A user draft created separately during a DAO edit is never overwritten.
    live->member("Edit",{});qty->assign("Value",VbaValue::longInteger(4));root->objectMember("qty",{}).object->assign("Value",VbaValue::longInteger(9));
    assert(form.hasUnsavedChanges()&&root->item("qty").asNumber()==9);expect(2501,[&]{live->member("Update",{});});
    live->member("CancelUpdate",{});assert(form.hasUnsavedChanges()&&root->item("qty").asNumber()==9);root->member("Undo",{});verify(3,0,10001);
    assert(other.exec("UPDATE edit_rows SET qty=5 WHERE id=1"));other.finish();
    expect(3197,[&]{live->member("Edit",{});});assert(live->member("EditMode",{}).asNumber()==0);
    live->member("Move",{VbaValue::longInteger(0)});assert(root->item("qty").asNumber()==5);live->member("Edit",{});live->assignItem("qty",VbaValue::longInteger(6));
    assert(other.exec("UPDATE edit_rows SET qty=8 WHERE id=1"));other.finish();expect(3197,[&]{live->member("Update",{});});
    assert(live->item("qty").asNumber()==6&&live->member("EditMode",{}).asNumber()==1);verify(8,0,10001);live->member("CancelUpdate",{});live->member("Move",{VbaValue::longInteger(0)});
    // The trigger changes the physical key after the UPDATE. The scoped
    // savepoint must roll back both mutation and trigger, retaining the edit.
    live->member("Edit",{});live->assignItem("qty",VbaValue::longInteger(77));expect(3197,[&]{live->member("Update",{});});
    assert(live->member("EditMode",{}).asNumber()==1&&live->item("qty").asNumber()==77&&root->item("qty").asNumber()==8);verify(8,0,10001);
    assert(sql.exec("SELECT count(*) FROM edit_rows WHERE id=11")&&sql.next()&&sql.value(0).toInt()==0);sql.finish();live->member("CancelUpdate",{});
    std::vector<VbaValue> none;const auto actual=form.executeProcedure("EditViaVba",none);assert(actual.status==VbaExecutionStatus::Completed);
    assert(root->item("qty").asNumber()==7&&clone->item("qty").asNumber()==7&&live->member("EditMode",{}).asNumber()==0);verify(7,0,12345);
    // Outer Workspace transactions are not yet reconciled with bound form
    // snapshots. Refuse both Edit and an Update whose caller opened a
    // transaction after Edit. Independent peer observes the original.
    clone->member("Close",{});clone.reset();auto workspace=makeDaoEngine(db);
    const auto peerValue=[&]{assert(other.exec("SELECT qty FROM edit_rows WHERE id=1")&&other.next()&&other.value(0).toInt()==7);other.finish();};
    workspace->member("BeginTrans",{});expect(3251,[&]{live->member("Edit",{});});peerValue();workspace->member("Rollback",{});
    assert(root->item("qty").asNumber()==7);root->member("Requery",{});
    live->member("Edit",{});live->assignItem("qty",VbaValue::longInteger(10));workspace->member("BeginTrans",{});
    expect(3251,[&]{live->member("Update",{});});peerValue();assert(live->item("qty").asNumber()==10&&root->item("qty").asNumber()==7);
    workspace->member("CommitTrans",{});peerValue();live->member("CancelUpdate",{});verify(7,0,12345);
    assert(form.close());peer.close();db.close();
}

static void testNativeWritableIndependentFormClone() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("writable-form-clone.sqlite");
    auto db=QSqlDatabase::addDatabase("QSQLITE","writable-form-clone");db.setDatabaseName(path);assert(db.open());
    auto peer=QSqlDatabase::addDatabase("QSQLITE","writable-form-clone-peer");peer.setDatabaseName(path);assert(peer.open());installJetSqlFunctions(peer);
    QSqlQuery sql(db),other(peer);
    assert(sql.exec("CREATE TABLE clone_rows(id INTEGER PRIMARY KEY,qty INTEGER NOT NULL CHECK(qty>=0),label TEXT)"));
    assert(sql.exec("INSERT INTO clone_rows VALUES(1,1,'first'),(2,2,'second'),(3,3,'third')"));sql.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="clone_rows"
AllowEdits =-1
Begin Section
Begin TextBox
Name ="id"
ControlSource ="id"
Width =1600
Height =300
End
Begin TextBox
Name ="qty"
ControlSource ="qty"
Top =400
Width =1600
Height =300
End
Begin TextBox
Name ="label"
ControlSource ="label"
Top =800
Width =1600
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub CloneEditViaVba()
Dim r As DAO.Recordset
Set r=Me.RecordsetClone
r.FindFirst "id=3"
r.Edit
r!qty=30
r.Fields("label").Value="VBA clone saved"
r.Update
r.Close
End Sub
Sub LiveCloneEditViaVba()
Dim r As DAO.Recordset
Set r=Me.Recordset.Clone
If Not r.Updatable Then Err.Raise 5
r.FindFirst "id=3"
r.Edit
r!qty=31
r.Fields("label").Value="VBA live clone saved"
r.Update
r.Close
End Sub
)VBA";
    AccessFormPreview form("Writable independent clone",source,code,db);form.show();QApplication::processEvents();
    auto root=makePreviewFormObject(form),live=root->member("Recordset",{}).object,clone=root->member("RecordsetClone",{}).object,second=root->member("RecordsetClone",{}).object;
    const auto error=[](int expected,const std::function<void()>& operation){int actual=0;try{operation();}catch(const VbaRuntimeError& failure){actual=failure.number;}if(actual!=expected)qWarning("Independent clone expected %d got %d",expected,actual);assert(actual==expected);};
    const auto verify=[&](int id,int qty,const QString& label){other.prepare("SELECT qty,label FROM clone_rows WHERE id=?");other.addBindValue(id);assert(other.exec()&&other.next()&&other.value(0).toInt()==qty&&other.value(1).toString()==label);other.finish();};
    assert(form.hasDataSource()&&clone->member("Updatable",{}).truthy()&&live->item("id").asNumber()==1);
    assert(live->member("Updatable",{}).truthy()&&live->member("EditMode",{}).asNumber()==0&&!form.hasUnsavedChanges());
    error(450,[&]{(void)live->member("Updatable",{VbaValue::integer(0)});});
    error(383,[&]{live->assign("Updatable",VbaValue::logical(false));});
    verify(1,1,"first");
    clone->member("FindFirst",{VbaValue::string("id=2")});second->member("FindFirst",{VbaValue::string("id=2")});
    const auto bookmark=clone->member("Bookmark",{}),liveBookmark=live->member("Bookmark",{});
    auto qty=clone->member("Fields",{VbaValue::string("qty")}).object;
    assert(clone->member("Fields",{}).object->enumerate().size()==3&&qty->member("DataUpdatable",{}).truthy());
    assert(!clone->member("Fields",{VbaValue::string("id")}).object->member("DataUpdatable",{}).truthy());
    assert(clone->member("EditMode",{}).asNumber()==0&&live->member("EditMode",{}).asNumber()==0&&live->item("id").asNumber()==1);verify(2,2,"second");
    clone->member("Edit",{});assert(clone->member("EditMode",{}).asNumber()==1&&qty->member("DataUpdatable",{}).truthy());
    error(3164,[&]{clone->assignItem("id",VbaValue::longInteger(9));});
    qty->assign("Value",VbaValue::longInteger(20));clone->assignItem("label",VbaValue::string("clone pending"));
    error(2501,[&]{clone->member("MoveNext",{});});error(2501,[&]{clone->assign("Bookmark",liveBookmark);});
    assert(clone->item("qty").asNumber()==20&&second->item("qty").asNumber()==2&&live->item("id").asNumber()==1&&root->item("qty").asNumber()==1);verify(2,2,"second");
    // A user control draft must never be saved or overwritten by the
    // noncurrent clone. Cancel only the form draft, then commit the clone.
    root->objectMember("qty",{}).object->assign("Value",VbaValue::longInteger(8));assert(form.hasUnsavedChanges());
    assert(live->member("Updatable",{}).truthy()&&live->member("EditMode",{}).asNumber()==0&&form.hasUnsavedChanges()&&root->item("qty").asNumber()==8);verify(1,1,"first");
    error(2501,[&]{clone->member("Update",{});});verify(2,2,"second");root->member("Undo",{});
    clone->member("Update",{});verify(2,20,"clone pending");
    assert(clone->member("Bookmark",{}).bytes==bookmark.bytes&&clone->member("LastModified",{}).bytes==bookmark.bytes&&second->item("qty").asNumber()==20&&live->member("Bookmark",{}).bytes==liveBookmark.bytes&&root->item("qty").asNumber()==1);
    // Two independent buffers on one physical row must not overwrite each
    // other; the second retains its pending edit until explicitly cancelled.
    clone->member("Edit",{});second->member("Edit",{});clone->assignItem("qty",VbaValue::longInteger(21));second->assignItem("qty",VbaValue::longInteger(22));
    clone->member("Update",{});error(3197,[&]{second->member("Update",{});});second->member("CancelUpdate",{});verify(2,21,"clone pending");
    // Independent database mutation after Edit is also refused.
    clone->member("Edit",{});clone->assignItem("qty",VbaValue::longInteger(23));assert(other.exec("UPDATE clone_rows SET qty=24 WHERE id=2"));other.finish();
    error(3197,[&]{clone->member("Update",{});});clone->member("CancelUpdate",{});verify(2,24,"clone pending");
    root->member("Refresh",{});assert(clone->item("qty").asNumber()==24&&root->item("id").asNumber()==1);
    std::vector<VbaValue> args;const auto execution=form.executeProcedure("CloneEditViaVba",args);assert(execution.status==VbaExecutionStatus::Completed);
    verify(3,30,"VBA clone saved");assert(root->item("id").asNumber()==1&&live->member("Bookmark",{}).bytes==liveBookmark.bytes);
    auto liveClone=live->member("Clone",{}).object;
    assert(liveClone->member("Updatable",{}).truthy()&&liveClone!=live);
    liveClone->member("FindFirst",{VbaValue::string("id=2")});
    auto nested=liveClone->member("Clone",{}).object;nested->member("FindFirst",{VbaValue::string("id=2")});
    liveClone->member("Edit",{});liveClone->assignItem("qty",VbaValue::longInteger(25));
    assert(nested->item("qty").asNumber()==24&&live->item("id").asNumber()==1);
    liveClone->member("Update",{});verify(2,25,"clone pending");
    assert(nested->item("qty").asNumber()==25&&second->item("qty").asNumber()==25&&live->member("Bookmark",{}).bytes==liveBookmark.bytes);
    liveClone->member("Close",{});assert(nested->item("qty").asNumber()==25);nested->member("Close",{});
    const auto liveExecution=form.executeProcedure("LiveCloneEditViaVba",args);assert(liveExecution.status==VbaExecutionStatus::Completed);
    verify(3,31,"VBA live clone saved");assert(root->item("id").asNumber()==1&&live->member("Bookmark",{}).bytes==liveBookmark.bytes);
    clone->assign("Bookmark",liveBookmark);clone->member("Edit",{});clone->assignItem("qty",VbaValue::longInteger(11));clone->member("Update",{});
    assert(root->item("qty").asNumber()==11&&live->item("qty").asNumber()==11);verify(1,11,"first");
    root->member("Requery",{});error(3420,[&]{clone->member("Edit",{});});assert(clone->item("qty").asNumber()==11);
    clone->member("Close",{});assert(form.close());second->member("Close",{});peer.close();db.close();
}

static void testNativeDirectFilteredRecordsetScope() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("direct-filtered-cursor.sqlite");
    auto db=QSqlDatabase::addDatabase("QSQLITE","direct-filtered-cursor");db.setDatabaseName(path);assert(db.open());
    auto peer=QSqlDatabase::addDatabase("QSQLITE","direct-filtered-cursor-peer");peer.setDatabaseName(path);assert(peer.open());installJetSqlFunctions(peer);
    QSqlQuery sql(db),other(peer);
    assert(sql.exec("CREATE TABLE scope_rows(id INTEGER4 NOT NULL PRIMARY KEY,qty INTEGER4,amount CURRENCY_TICKS,note TEXT)"));
    assert(sql.exec("INSERT INTO scope_rows VALUES(1,20,9007199254740993,'first'),(2,30,9007199254740995,'second'),(3,1,1,'outside'),(4,40,9,'fourth')"));
    assert(sql.exec("CREATE TRIGGER scope_promote AFTER UPDATE ON scope_rows WHEN NEW.note='promote outside' BEGIN UPDATE scope_rows SET qty=11 WHERE id=3; END"));
    assert(sql.exec("CREATE TRIGGER scope_neighbor AFTER UPDATE ON scope_rows WHEN NEW.note='change neighbor' BEGIN UPDATE scope_rows SET note='changed' WHERE id=2; END"));
    assert(sql.exec("CREATE TRIGGER scope_delete AFTER DELETE ON scope_rows WHEN OLD.id=4 BEGIN UPDATE scope_rows SET qty=11 WHERE id=3; END"));sql.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="scope_rows"
AllowEdits =-1
AllowAdditions =-1
AllowDeletions =-1
Begin Section
Begin TextBox
Name ="id"
ControlSource ="id"
Width =1600
Height =300
End
Begin TextBox
Name ="qty"
ControlSource ="qty"
Top =400
Width =1600
Height =300
End
Begin TextBox
Name ="amount"
ControlSource ="amount"
Top =800
Width =2600
Height =300
End
Begin TextBox
Name ="note"
ControlSource ="note"
Top =1200
Width =2600
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub EditFilteredClone()
Dim r As DAO.Recordset
Set r=Me.RecordsetClone
r.FindFirst "id=1"
r.Edit
r.Fields("note").Value="VBA filtered clone"
r.Update
r.Close
End Sub
)VBA";
    AccessFormPreview form("Direct filtered DAO form",source,code,db);form.show();QApplication::processEvents();
    auto root=makePreviewFormObject(form),live=root->member("Recordset",{}).object;
    root->assign("Filter",VbaValue::string("qty>=10"));root->assign("FilterOn",VbaValue::logical(true));
    root->assign("OrderBy",VbaValue::string("qty DESC"));root->assign("OrderByOn",VbaValue::logical(true));
    const auto error=[](int expected,const std::function<void()>& operation){int actual=0;try{operation();}catch(const VbaRuntimeError& failure){actual=failure.number;}if(actual!=expected)qWarning("Direct filtered scope expected %d got %d",expected,actual);assert(actual==expected);};
    const auto verify=[&](int id,int quantity,qlonglong amount,const QString& note){other.prepare("SELECT qty,amount,note FROM scope_rows WHERE id=?");other.addBindValue(id);assert(other.exec()&&other.next()&&other.value(0).toInt()==quantity&&other.value(1).toLongLong()==amount&&other.value(2).toString()==note&&!other.next());other.finish();};
    live->member("FindFirst",{VbaValue::string("id=2")});const auto liveBookmark=live->member("Bookmark",{}).bytes;
    auto clone=root->member("RecordsetClone",{}).object;assert(live->member("RecordCount",{}).asNumber()==3&&root->item("id").asNumber()==2&&live->member("Updatable",{}).truthy()&&clone->member("Updatable",{}).truthy());
    assert(other.exec("UPDATE scope_rows SET note='peer changed before edit' WHERE id=2"));other.finish();
    clone->member("FindFirst",{VbaValue::string("id=1")});clone->member("Edit",{});clone->assignItem("amount",VbaValue::currency(9007199254740994LL));clone->member("Update",{});
    verify(2,30,9007199254740995LL,"peer changed before edit");verify(1,20,9007199254740994LL,"first");assert(live->member("Bookmark",{}).bytes==liveBookmark&&clone->item("id").asNumber()==1&&!form.hasUnsavedChanges());
    clone->member("Edit",{});clone->assignItem("qty",VbaValue::longInteger(21));error(3251,[&]{clone->member("Update",{});});assert(clone->member("EditMode",{}).asNumber()==1);verify(1,20,9007199254740994LL,"first");clone->member("CancelUpdate",{});
    clone->member("Edit",{});clone->assignItem("note",VbaValue::string("promote outside"));error(3197,[&]{clone->member("Update",{});});assert(clone->item("note").asText()=="promote outside"&&clone->member("EditMode",{}).asNumber()==1);verify(1,20,9007199254740994LL,"first");verify(3,1,1,"outside");clone->member("CancelUpdate",{});
    clone->member("Edit",{});clone->assignItem("note",VbaValue::string("change neighbor"));error(3197,[&]{clone->member("Update",{});});verify(2,30,9007199254740995LL,"peer changed before edit");clone->member("CancelUpdate",{});
    std::vector<VbaValue> none;assert(form.executeProcedure("EditFilteredClone",none).status==VbaExecutionStatus::Completed);verify(1,20,9007199254740994LL,"VBA filtered clone");
    error(3251,[&]{clone->member("AddNew",{});});
    clone->member("FindFirst",{VbaValue::string("id=4")});error(3197,[&]{clone->member("Delete",{});});verify(4,40,9,"fourth");verify(3,1,1,"outside");
    clone->member("Close",{});root->assign("OrderBy",VbaValue::string("id DESC"));
    live->member("FindFirst",{VbaValue::string("id=2")});live->member("Edit",{});live->assignItem("qty",VbaValue::longInteger(2));error(3251,[&]{live->member("Update",{});});verify(2,30,9007199254740995LL,"peer changed before edit");assert(live->member("EditMode",{}).asNumber()==1);live->assignItem("qty",VbaValue::longInteger(31));live->member("Update",{});verify(2,31,9007199254740995LL,"peer changed before edit");
    auto removals=root->member("Recordset",{}).object->member("Clone",{}).object;
    removals->member("FindFirst",{VbaValue::string("id=1")});removals->member("Delete",{});
    assert(other.exec("SELECT COUNT(*) FROM scope_rows WHERE id=1")&&other.next()&&other.value(0).toInt()==0);other.finish();
    verify(2,31,9007199254740995LL,"peer changed before edit");verify(3,1,1,"outside");verify(4,40,9,"fourth");assert(root->item("id").asNumber()==2&&live->member("RecordCount",{}).asNumber()==2);
    removals->member("Close",{});assert(form.close());peer.close();db.close();
    std::cout<<"Direct filtered form Recordset and Clone: stable exact writes, independent bookmarks, membership/order and trigger rollback, scoped deletion verified\n";
}

static void testNativeWritableCloneLifecycle() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("form-clone-lifecycle.sqlite");
    auto db=QSqlDatabase::addDatabase("QSQLITE","form-clone-lifecycle");db.setDatabaseName(path);assert(db.open());
    auto peer=QSqlDatabase::addDatabase("QSQLITE","form-clone-lifecycle-peer");peer.setDatabaseName(path);assert(peer.open());
    QSqlQuery sql(db),other(peer);auto database=makeDaoDatabase(db);
    auto table=database->member("CreateTableDef",{VbaValue::string("clone_lifecycle")}).object;
    auto id=table->member("CreateField",{VbaValue::string("id"),VbaValue::integer(4)}).object;id->assign("Attributes",VbaValue::longInteger(16));
    table->member("Fields",{}).object->member("Append",{VbaValue::reference(id)});
    auto label=table->member("CreateField",{VbaValue::string("label"),VbaValue::integer(10),VbaValue::longInteger(30)}).object;label->assign("Required",VbaValue::logical(true));label->assign("AllowZeroLength",VbaValue::logical(false));
    table->member("Fields",{}).object->member("Append",{VbaValue::reference(label)});
    auto qty=table->member("CreateField",{VbaValue::string("qty"),VbaValue::integer(4)}).object;qty->assign("DefaultValue",VbaValue::string("2"));qty->assign("ValidationRule",VbaValue::string(">=0"));qty->assign("ValidationText",VbaValue::string("Nonnegative"));
    table->member("Fields",{}).object->member("Append",{VbaValue::reference(qty)});
    auto index=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;index->assign("Primary",VbaValue::logical(true));index->member("Fields",{}).object->member("Append",{index->member("CreateField",{VbaValue::string("id")})});
    table->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    assert(sql.exec("INSERT INTO clone_lifecycle(label) VALUES('first'),('second')"));
    assert(sql.exec("CREATE TRIGGER blocked_clone_delete AFTER DELETE ON clone_lifecycle WHEN OLD.label='blocked' BEGIN DELETE FROM clone_lifecycle WHERE label='second'; END"));sql.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="clone_lifecycle"
AllowEdits =-1
AllowAdditions =-1
AllowDeletions =-1
Begin Section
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
    const QByteArray code=R"VBA(Sub CloneAppendViaVba()
Dim r As DAO.Recordset
Set r=Me.RecordsetClone
r.MoveFirst
r.AddNew
r!label="VBA clone"
r.Update
r.Bookmark=r.LastModified
If r!qty<>2 Then Err.Raise 5
r.Close
End Sub
Sub CloneDeleteViaVba()
Dim r As DAO.Recordset
Set r=Me.RecordsetClone
r.FindFirst "label='VBA clone'"
If r.NoMatch Then Err.Raise 5
r.Delete
r.Close
End Sub
)VBA";
    AccessFormPreview form("Clone lifecycle",source,code,db);form.show();QApplication::processEvents();
    auto root=makePreviewFormObject(form),live=root->member("Recordset",{}).object,clone=root->member("RecordsetClone",{}).object;
    const auto error=[](int expected,const std::function<void()>& operation){int actual=0;try{operation();}catch(const VbaRuntimeError& failure){actual=failure.number;}if(actual!=expected)qWarning("Clone lifecycle expected %d got %d",expected,actual);assert(actual==expected);};
    const auto count=[&](int expected){assert(other.exec("SELECT count(*) FROM clone_lifecycle")&&other.next()&&other.value(0).toInt()==expected);other.finish();};
    const auto first=live->member("Bookmark",{});clone->member("MoveLast",{});const auto second=clone->member("Bookmark",{});
    clone->member("AddNew",{});assert(clone->member("EditMode",{}).asNumber()==2&&clone->item("qty").asNumber()==2);
    error(3164,[&]{clone->assignItem("id",VbaValue::longInteger(99));});clone->assignItem("label",VbaValue::string("third"));clone->assignItem("qty",VbaValue::longInteger(-1));
    error(3317,[&]{clone->member("Update",{});});count(2);assert(clone->member("EditMode",{}).asNumber()==2);
    clone->assignItem("qty",VbaValue::longInteger(3));clone->member("Update",{});count(3);
    const auto third=clone->member("LastModified",{});
    assert(clone->member("Bookmark",{}).bytes==second.bytes&&live->member("Bookmark",{}).bytes==first.bytes&&root->item("label").asText()=="first");
    clone->assign("Bookmark",third);assert(clone->item("label").asText()=="third");
    std::vector<VbaValue> args;assert(form.executeProcedure("CloneAppendViaVba",args).status==VbaExecutionStatus::Completed);count(4);
    assert(form.executeProcedure("CloneDeleteViaVba",args).status==VbaExecutionStatus::Completed);count(3);
    assert(clone->member("Bookmark",{}).bytes==third.bytes&&live->member("Bookmark",{}).bytes==first.bytes);
    clone->member("Delete",{});count(2);assert(live->member("Bookmark",{}).bytes==first.bytes);
    // Deleting an earlier row must preserve the identity of the selected
    // later form row, including when a trigger tries to remove that row.
    live->member("MoveLast",{});assert(live->member("Bookmark",{}).bytes==second.bytes);
    clone->assign("Bookmark",first);clone->member("Edit",{});clone->assignItem("label",VbaValue::string("blocked"));clone->member("Update",{});
    error(3197,[&]{clone->member("Delete",{});});count(2);
    assert(live->member("Bookmark",{}).bytes==second.bytes&&root->item("label").asText()=="second");
    clone->member("Edit",{});clone->assignItem("label",VbaValue::string("first"));clone->member("Update",{});
    clone->member("Delete",{});count(1);assert(live->member("Bookmark",{}).bytes==second.bytes&&root->item("label").asText()=="second");
    clone->assign("Bookmark",second);clone->member("Delete",{});count(0);
    error(3167,[&]{live->item("label");});error(3021,[&]{clone->item("label");});
    root->member("Requery",{});auto empty=root->member("RecordsetClone",{}).object;
    assert(empty->member("BOF",{}).truthy()&&empty->member("EOF",{}).truthy()&&root->member("NewRecord",{}).truthy());
    empty->member("AddNew",{});empty->assignItem("label",VbaValue::string("first from empty clone"));empty->member("Update",{});count(1);
    // No implicit live navigation, even when the clone inserted the first row.
    assert(root->member("NewRecord",{}).truthy());
    const auto created=empty->member("LastModified",{});empty->assign("Bookmark",created);assert(empty->item("label").asText()=="first from empty clone");
    root->assign("Bookmark",created);assert(root->item("label").asText()=="first from empty clone"&&live->item("qty").asNumber()==2);
    empty->member("Close",{});assert(form.close());clone->member("Close",{});peer.close();db.close();
}

static void testNativeLiveRecordsetAdd() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("live-add.sqlite");
    auto db=QSqlDatabase::addDatabase("QSQLITE","direct-form-add");db.setDatabaseName(path);assert(db.open());
    auto peer=QSqlDatabase::addDatabase("QSQLITE","direct-form-add-peer");peer.setDatabaseName(path);assert(peer.open());
    QSqlQuery sql(db),other(peer);auto database=makeDaoDatabase(db);
    const auto makeTable=[&](const char* name){
        auto table=database->member("CreateTableDef",{VbaValue::string(name)}).object;
        auto id=table->member("CreateField",{VbaValue::string("id"),VbaValue::integer(4)}).object;id->assign("Attributes",VbaValue::longInteger(16));
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(id)});
        auto label=table->member("CreateField",{VbaValue::string("label"),VbaValue::integer(10),VbaValue::longInteger(20)}).object;label->assign("Required",VbaValue::logical(true));label->assign("AllowZeroLength",VbaValue::logical(false));
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(label)});
        auto qty=table->member("CreateField",{VbaValue::string("qty"),VbaValue::integer(4)}).object;qty->assign("DefaultValue",VbaValue::string("2"));qty->assign("ValidationRule",VbaValue::string(">=0"));qty->assign("ValidationText",VbaValue::string("Menge positiv"));
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(qty)});
        auto money=table->member("CreateField",{VbaValue::string("money"),VbaValue::integer(5)}).object;money->assign("DefaultValue",VbaValue::string("1.2345"));table->member("Fields",{}).object->member("Append",{VbaValue::reference(money)});
        auto index=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;index->assign("Primary",VbaValue::logical(true));index->member("Fields",{}).object->member("Append",{index->member("CreateField",{VbaValue::string("id")})});
        table->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    };
    makeTable("add_rows");makeTable("empty_add");
    database->member("Execute",{VbaValue::string("INSERT INTO add_rows(label) VALUES('first')")});
    const QByteArray source=R"FORM(Begin Form
RecordSource ="add_rows"
AllowEdits =-1
AllowAdditions =-1
Begin Section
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
    const QByteArray code=R"VBA(Sub AddViaVba()
Dim r As DAO.Recordset
Set r=Me.Recordset
If r.Fields("qty").ValidationRule<>">=0" Then Err.Raise 5
If r.Fields("qty").DefaultValue<>"2" Then Err.Raise 5
If r.Fields("label").Size<>20 Then Err.Raise 5
If Not r.Fields("label").Required Then Err.Raise 5
If r.Fields("label").AllowZeroLength Then Err.Raise 5
If r.Fields("qty").SourceTable<>"add_rows" Then Err.Raise 5
r.AddNew
r!label="third"
r.Fields("qty").Value=5
r.Update
r.Bookmark=r.LastModified
End Sub
)VBA";
    AccessFormPreview form("direct DAO form add",source,code,db);form.show();QApplication::processEvents();
    auto root=makePreviewFormObject(form),live=root->member("Recordset",{}).object,clone=root->member("RecordsetClone",{}).object;
    const auto expect=[](int code,const std::function<void()>& operation){int actual=0;try{operation();}catch(const VbaRuntimeError& error){actual=error.number;}if(actual!=code)qWarning("Direct AddNew expected error %d, observed %d",code,actual);assert(actual==code);};
    const auto count=[&](int n){assert(other.exec("SELECT count(*) FROM add_rows")&&other.next()&&other.value(0).toInt()==n);other.finish();};
    assert(form.hasDataSource()&&root->item("label").asText()=="first");const auto originalId=root->item("id").asNumber();
    clone->member("MoveFirst",{});expect(3021,[&]{live->member("LastModified",{});});
    for(const auto& cursor:{live,clone}) {
        auto label=cursor->member("Fields",{VbaValue::string("label")}).object;
        auto qty=cursor->member("Fields",{VbaValue::string("qty")}).object;
        auto money=cursor->member("Fields",{VbaValue::string("money")}).object;
        assert(label->member("Type",{}).asNumber()==10&&label->member("Size",{}).asNumber()==20);
        assert(label->member("Required",{}).truthy()&&!label->member("AllowZeroLength",{}).truthy());
        assert(qty->member("SourceTable",{}).asText()=="add_rows"&&qty->member("SourceField",{}).asText()=="qty");
        assert(qty->member("ValidationRule",{}).asText()==">=0"&&qty->member("DefaultValue",{}).asText()=="2");
        assert(money->member("Type",{}).asNumber()==5&&money->member("DefaultValue",{}).asText()=="1.2345");
        expect(383,[&]{qty->assign("ValidationRule",VbaValue::string(""));});
    }
    live->member("AddNew",{});assert(live->member("EditMode",{}).asNumber()==2&&live->item("label").kind==VbaValue::Kind::Null&&live->item("qty").asNumber()==2&&live->item("money").currencyUnits==12345);
    const auto newId=live->item("id").asNumber();assert(newId>originalId&&root->item("id").asNumber()==originalId);
    expect(3164,[&]{live->assignItem("id",VbaValue::longInteger(99));});live->assignItem("label",VbaValue::string("second"));live->assignItem("qty",VbaValue::longInteger(-1));
    expect(2501,[&]{live->member("MoveNext",{});});expect(3317,[&]{live->member("Update",{});});count(1);
    assert(live->member("EditMode",{}).asNumber()==2&&live->item("qty").asNumber()==-1&&root->item("id").asNumber()==originalId);
    live->assignItem("qty",VbaValue::longInteger(3));root->member("Recordset",{}).object->member("Update",{});count(2);
    assert(root->item("id").asNumber()==originalId&&clone->member("RecordCount",{}).asNumber()==2&&clone->item("label").asText()=="first");
    const auto inserted=live->member("LastModified",{});assert(inserted.bytes==root->member("Recordset",{}).object->member("LastModified",{}).bytes);
    live->assign("Bookmark",inserted);assert(root->item("id").asNumber()==newId&&root->item("label").asText()=="second"&&root->item("qty").asNumber()==3);
    clone->member("MoveLast",{});assert(clone->item("money").currencyUnits==12345);
    live->member("AddNew",{});const auto canceled=live->item("id").asNumber();live->assignItem("label",VbaValue::string("discard"));live->member("CancelUpdate",{});count(2);
    assert(root->item("label").asText()=="second"&&live->member("LastModified",{}).bytes==inserted.bytes);
    std::vector<VbaValue> none;const auto actual=form.executeProcedure("AddViaVba",none);assert(actual.status==VbaExecutionStatus::Completed);
    assert(root->item("id").asNumber()>canceled&&root->item("label").asText()=="third"&&root->item("qty").asNumber()==5);count(3);
    root->assign("Filter",VbaValue::string("qty>=0"));root->assign("FilterOn",VbaValue::logical(true));expect(3251,[&]{root->member("Recordset",{}).object->member("AddNew",{});});
    root->assign("FilterOn",VbaValue::logical(false));expect(3021,[&]{live->member("LastModified",{});});
    root->assign("OrderBy",VbaValue::string("qty DESC"));root->assign("OrderByOn",VbaValue::logical(true));expect(3251,[&]{root->member("Recordset",{}).object->member("AddNew",{});});
    root->assign("OrderByOn",VbaValue::logical(false));
    auto previousField=live->member("Fields",{VbaValue::string("qty")}).object;
    assert(previousField->member("ValidationRule",{}).asText()==">=0");
    auto definition=database->member("TableDefs",{VbaValue::string("add_rows")}).object;
    definition->member("Fields",{VbaValue::string("qty")}).object->assign("ValidationRule",VbaValue::string(">=1"));
    root->member("Requery",{});
    expect(3420,[&]{previousField->member("ValidationRule",{});});
    assert(live->member("Fields",{VbaValue::string("qty")}).object->member("ValidationRule",{}).asText()==">=1");
    assert(clone->member("Fields",{VbaValue::string("qty")}).object->member("ValidationRule",{}).asText()==">=0");count(3);
    assert(form.close());clone->member("Close",{});clone.reset();
    auto emptyLayout=source;emptyLayout.replace("add_rows","empty_add");emptyLayout.replace("AllowEdits =-1","AllowEdits =0");
    AccessFormPreview empty("first direct DAO row",emptyLayout,{},db);empty.show();QApplication::processEvents();
    auto emptyRoot=makePreviewFormObject(empty),emptyLive=emptyRoot->member("Recordset",{}).object;
    assert(empty.hasDataSource()&&emptyLive->member("RecordCount",{}).asNumber()==0);
    const auto emptyCount=[&](int count){assert(other.exec("SELECT count(*) FROM empty_add")&&other.next()&&other.value(0).toInt()==count);other.finish();};
    auto workspace=makeDaoEngine(db);workspace->member("BeginTrans",{});expect(3251,[&]{emptyLive->member("AddNew",{});});emptyCount(0);workspace->member("Rollback",{});emptyRoot->member("Requery",{});
    emptyLive->member("AddNew",{});const auto abortedId=emptyLive->item("id").asNumber();emptyLive->assignItem("label",VbaValue::string("not saved"));workspace->member("BeginTrans",{});
    expect(3251,[&]{emptyLive->member("Update",{});});emptyCount(0);assert(emptyLive->member("EditMode",{}).asNumber()==2);
    workspace->member("CommitTrans",{});emptyLive->member("CancelUpdate",{});emptyCount(0);
    emptyLive->member("AddNew",{});assert(emptyLive->item("id").asNumber()>abortedId);emptyLive->assignItem("label",VbaValue::string("only"));emptyLive->member("Update",{});
    assert(emptyLive->member("RecordCount",{}).asNumber()==1&&emptyRoot->item("label").asText()=="only"&&emptyLive->member("LastModified",{}).kind==VbaValue::Kind::ByteArray);
    assert(other.exec("SELECT count(*) FROM empty_add")&&other.next()&&other.value(0).toInt()==1);other.finish();assert(empty.close());
    peer.close();db.close();
}

static void testNativeLiveRecordsetBinary() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("live-binary.sqlite");
    auto db=QSqlDatabase::addDatabase("QSQLITE","direct-form-binary");db.setDatabaseName(path);assert(db.open());
    auto peer=QSqlDatabase::addDatabase("QSQLITE","direct-form-binary-peer");peer.setDatabaseName(path);assert(peer.open());installJetSqlFunctions(peer);
    QSqlQuery sql(db),other(peer);auto dao=makeDaoDatabase(db),table=dao->member("CreateTableDef",{VbaValue::string("binary_rows")}).object;
    for(const auto& [name,type]:{std::pair{"id",4},std::pair{"qty",4},std::pair{"payload",11}}) {
        auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(type)}).object;
        if(std::string_view(name)=="id")field->assign("Attributes",VbaValue::longInteger(16));
        if(std::string_view(name)=="qty"){field->assign("DefaultValue",VbaValue::string("1"));field->assign("ValidationRule",VbaValue::string(">=0"));}
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    }
    auto index=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;index->assign("Primary",VbaValue::logical(true));
    index->member("Fields",{}).object->member("Append",{index->member("CreateField",{VbaValue::string("id")})});
    table->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});
    dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    assert(sql.exec("INSERT INTO binary_rows(qty,payload) VALUES(1,X'00ff42'),(2,X'0102')"));sql.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="binary_rows"
AllowEdits =-1
AllowAdditions =-1
Begin Section
Begin TextBox
Name ="id"
ControlSource ="id"
Width =1600
Height =300
End
Begin TextBox
Name ="qty"
ControlSource ="qty"
Top =400
Width =1600
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub WriteBinary()
Dim r As DAO.Recordset, f As DAO.Field, a() As Byte, b() As Byte
Set r=Me.Recordset
Set f=r.Fields("payload")
a=f.GetChunk(0,1)
b=f.GetChunk(1,2)
b(0)=7
r.Edit
f.AppendChunk Val:=a
f.AppendChunk Val:=b
r.Update
If f.FieldSize<>3 Then Err.Raise 5
End Sub
)VBA";
    AccessFormPreview form("direct DAO binary",source,code,db);form.show();QApplication::processEvents();
    auto root=makePreviewFormObject(form),live=root->member("Recordset",{}).object,clone=root->member("RecordsetClone",{}).object;
    auto payload=live->member("Fields",{VbaValue::string("payload")}).object;
    const auto error=[](int expected,const std::function<void()>& operation){int actual=0;try{operation();}catch(const VbaRuntimeError& failure){actual=failure.number;}if(actual!=expected)qWarning("Direct binary expected %d, got %d",expected,actual);assert(actual==expected);};
    const auto read=[&](int id,const QByteArray& bytes,bool null=false){
        other.prepare("SELECT payload,typeof(payload) FROM binary_rows WHERE id=?");other.addBindValue(id);
        assert(other.exec()&&other.next()&&other.value(0).isNull()==null);
        if(!null)assert(other.value(1).toString()=="blob"&&other.value(0).toByteArray()==bytes);other.finish();
    };
    assert(form.hasDataSource()&&root->item("id").asNumber()==1);clone->member("MoveFirst",{});
    const auto bytes=VbaValue::byteArray({0,255,66});assert(payload->member("Value",{}).bytes==bytes.bytes&&payload->member("FieldSize",{}).asNumber()==3);
    error(3251,[&]{payload->member("AppendChunk",{bytes});});
    live->member("Edit",{});assert(payload->member("DataUpdatable",{}).truthy());
    error(3251,[&]{payload->assign("Value",VbaValue::string("not bytes"));});
    const auto excessive=VbaValue::byteArray(std::vector<unsigned char>(16*1024*1024+1,0xff));
    error(3251,[&]{payload->assign("Value",excessive);});error(3251,[&]{payload->member("AppendChunk",{excessive});});
    assert(payload->member("Value",{}).bytes==bytes.bytes);
    payload->assign("Value",VbaValue::byteArray({1,0,254}));error(3251,[&]{payload->member("AppendChunk",{bytes});});
    live->assignItem("qty",VbaValue::longInteger(-1));error(3317,[&]{live->member("Update",{});});
    read(1,QByteArray::fromHex("00ff42"));assert(payload->member("Value",{}).bytes==VbaValue::byteArray({1,0,254}).bytes);
    assert(clone->item("payload").bytes==bytes.bytes);live->member("CancelUpdate",{});read(1,QByteArray::fromHex("00ff42"));
    std::vector<VbaValue> none;const auto viaVba=form.executeProcedure("WriteBinary",none);assert(viaVba.status==VbaExecutionStatus::Completed);
    read(1,QByteArray::fromHex("000742"));assert(clone->item("payload").bytes==VbaValue::byteArray({0,7,66}).bytes);
    live->member("Edit",{});payload->member("AppendChunk",{VbaValue::byteArray({})});
    error(3251,[&]{payload->assign("Value",bytes);});live->member("Update",{});read(1,QByteArray("",0));
    assert(payload->member("Value",{}).kind==VbaValue::Kind::ByteArray&&payload->member("Value",{}).bytes.empty());
    live->member("Edit",{});payload->assign("Value",VbaValue{});live->member("Update",{});read(1,{},true);
    assert(payload->member("Value",{}).kind==VbaValue::Kind::Null);
    live->member("Edit",{});payload->assign("Value",bytes);
    assert(other.exec("UPDATE binary_rows SET payload=X'99' WHERE id=1"));other.finish();
    error(3197,[&]{live->member("Update",{});});read(1,QByteArray::fromHex("99"));live->member("CancelUpdate",{});live->member("Move",{VbaValue::longInteger(0)});
    // AddNew uses the same scoped binary buffer; appending does not move
    // the current form record and only the committed row is published.
    live->member("AddNew",{});const auto id=static_cast<int>(live->item("id").asNumber());
    payload->member("AppendChunk",{VbaValue::byteArray({0,1})});payload->member("AppendChunk",{VbaValue::byteArray({255})});
    assert(root->item("id").asNumber()==1&&clone->member("RecordCount",{}).asNumber()==2);
    live->member("Update",{});read(id,QByteArray::fromHex("0001ff"));assert(root->item("id").asNumber()==1&&clone->member("RecordCount",{}).asNumber()==3);
    live->assign("Bookmark",live->member("LastModified",{}));assert(root->item("id").asNumber()==id&&payload->member("FieldSize",{}).asNumber()==3);read(2,QByteArray::fromHex("0102"));
    clone->member("Close",{});assert(form.close());
    // A normal BLOB declaration without owned native LongBinary metadata
    // must not silently acquire a write capability (e.g. imported OLE).
    assert(sql.exec("CREATE TABLE unowned_binary(id INTEGER PRIMARY KEY,qty INTEGER,payload BLOB)"));
    assert(sql.exec("INSERT INTO unowned_binary VALUES(1,1,X'abcd')"));sql.finish();
    auto unknownSource=source;unknownSource.replace("binary_rows","unowned_binary");
    AccessFormPreview unknown("unowned binary",unknownSource,{},db);unknown.show();QApplication::processEvents();
    auto unknownRoot=makePreviewFormObject(unknown),unknownLive=unknownRoot->member("Recordset",{}).object;
    auto unknownPayload=unknownLive->member("Fields",{VbaValue::string("payload")}).object;
    assert(!unknownPayload->member("DataUpdatable",{}).truthy()&&unknownLive->member("EditMode",{}).asNumber()==0);
    unknownLive->member("Edit",{});assert(!unknownPayload->member("DataUpdatable",{}).truthy());
    error(3251,[&]{unknownPayload->member("SourceTable",{});});
    error(3251,[&]{unknownPayload->member("ValidationRule",{});});
    error(3164,[&]{unknownPayload->assign("Value",bytes);});error(3164,[&]{unknownPayload->member("AppendChunk",{bytes});});
    unknownLive->assignItem("qty",VbaValue::longInteger(2));unknownLive->member("Update",{});
    assert(other.exec("SELECT qty,hex(payload) FROM unowned_binary WHERE id=1")&&other.next()&&other.value(0).toInt()==2&&other.value(1).toString()=="ABCD");other.finish();
    assert(unknown.close());peer.close();db.close();
}


static void testNativeJoinedQueryRecordsetEdit() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("joined-query-form.sqlite");
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-joined-form");db.setDatabaseName(path);assert(db.open());
    auto peer=QSqlDatabase::addDatabase("QSQLITE","native-joined-form-peer");peer.setDatabaseName(path);assert(peer.open());installJetSqlFunctions(peer);
    QSqlQuery sql(db),other(peer);
    assert(sql.exec("CREATE TABLE join_form_rows(id INTEGER PRIMARY KEY,lookup_id INTEGER,note TEXT,amount CURRENCY_TICKS)"));
    assert(sql.exec("CREATE TABLE join_form_lookup(id INTEGER PRIMARY KEY,enabled INTEGER,fee CURRENCY_TICKS)"));
    assert(sql.exec("INSERT INTO join_form_rows VALUES(1,7,'one',9007199254740993),(2,8,'two',10000),(3,9,'excluded',30000),(4,10,'missing',40000)"));
    assert(sql.exec("INSERT INTO join_form_lookup VALUES(7,1,-9223372036854775808),(8,1,10000),(9,0,10000)"));sql.finish();
    const QString select="SELECT t.id AS [Key],t.note AS [Label],t.amount AS [Cost] FROM join_form_rows AS t INNER JOIN join_form_lookup AS u ON t.lookup_id=u.id WHERE u.enabled=1 ORDER BY t.id DESC";
    const QJsonArray fields{"Key","Label","Cost"};
    const auto packetFor=[&](const QString& name,const QString& source,const QJsonArray& columns){return nativeStoredForm(name,QJsonObject{{"table",source},{"fields",columns},{"form_options",NativeFormOptions{true,false,false,false}.definition()}},db);};
    const auto error=[](int expected,const std::function<void()>& operation){int actual=0;try{operation();}catch(const VbaRuntimeError& failure){actual=failure.number;}if(actual!=expected)qWarning("Joined form expected %d, got %d",expected,actual);assert(actual==expected);};
    const auto verify=[&](int id,const QString& note,qint64 amount){
        assert(other.prepare("SELECT note,amount FROM join_form_rows WHERE id=?"));other.addBindValue(id);assert(other.exec()&&other.next()&&other.value(0).toString()==note&&other.value(1).toLongLong()==amount);other.finish();
    };
    auto dao=makeDaoDatabase(db);
    auto query=dao->member("CreateQueryDef",{VbaValue::string("JoinedFormQuery"),VbaValue::string(select.toStdString())}).object;
    const auto packet=packetFor("Actual joined native form","JoinedFormQuery",fields);
    const QByteArray code=R"VBA(Sub EditJoinedForm()
Dim r As DAO.Recordset
Set r=Me.Recordset
r.Edit
r!Label="VBA joined form"
r.Update
End Sub
)VBA";
    assert(nativeFormWritableQuery(db,"JoinedFormQuery")&&!nativeFormUnfilteredQuery(db,"JoinedFormQuery"));
    assert(!nativeFormWritableQuery(db,"SELECT t.id,u.enabled FROM join_form_rows AS t INNER JOIN join_form_lookup AS u ON t.lookup_id=u.id"));
    {
        AccessFormPreview form(packet.name,packet.layout,code,db);form.show();QApplication::processEvents();
        auto root=makePreviewFormObject(form),live=root->member("Recordset",{}).object,clone=root->member("RecordsetClone",{}).object;
        assert(form.hasDataSource()&&live->member("RecordCount",{}).asNumber()==2&&clone->member("Updatable",{}).truthy());
        assert(root->item("Key").asNumber()==2);
        live->member("FindFirst",{VbaValue::string("Key=1")});clone->member("FindFirst",{VbaValue::string("Key=2")});
        assert(root->item("Key").asNumber()==1&&clone->item("Key").asNumber()==2);
        error(3251,[&]{live->member("AddNew",{});});error(2046,[&]{live->member("Delete",{});});
        auto* editor=form.findChild<QLineEdit*>("access-control-Label");assert(editor&&!editor->isReadOnly());editor->setFocus();editor->selectAll();QTest::keyClicks(editor,"native form saved");
        root->assign("Dirty",VbaValue::logical(false));verify(1,"native form saved",9007199254740993LL);
        live->member("Edit",{});live->assignItem("Cost",VbaValue::currency(9007199254740995LL));live->member("Update",{});verify(1,"native form saved",9007199254740995LL);
        std::vector<VbaValue> none;assert(form.executeProcedure("EditJoinedForm",none).status==VbaExecutionStatus::Completed);
        verify(1,"VBA joined form",9007199254740995LL);
        clone->member("Edit",{});clone->assignItem("Label",VbaValue::string("independent clone"));clone->member("Update",{});verify(2,"independent clone",10000);
        assert(root->item("Key").asNumber()==1&&clone->item("Key").asNumber()==2);
        live->member("Edit",{});live->assignItem("Label",VbaValue::string("stale lookup"));
        assert(other.exec("UPDATE join_form_lookup SET enabled=0 WHERE id=7"));other.finish();
        bool excluded=false;try{live->member("Update",{});}catch(const VbaRuntimeError& failure){excluded=failure.number==3251&&QString::fromUtf8(failure.what()).contains("membership");}assert(excluded);live->member("CancelUpdate",{});verify(1,"VBA joined form",9007199254740995LL);
        root->member("Requery",{});assert(live->member("RecordCount",{}).asNumber()==1&&root->item("Key").asNumber()==2);
        assert(other.exec("UPDATE join_form_lookup SET enabled=1 WHERE id=7"));other.finish();root->member("Requery",{});
        live->member("FindFirst",{VbaValue::string("Key=1")});live->member("Edit",{});live->assignItem("Label",VbaValue::string("changed query"));
        auto changedSelect=select;changedSelect.replace("DESC","ASC");query->assign("SQL",VbaValue::string(changedSelect.toStdString()));error(3420,[&]{live->member("Update",{});});live->member("CancelUpdate",{});verify(1,"VBA joined form",9007199254740995LL);
        query->assign("SQL",VbaValue::string(select.toStdString()));root->member("Requery",{});clone->member("Close",{});assert(form.close());
    }
    {
        const auto complete=packetFor("Complete joined projection","SELECT t.* FROM join_form_rows AS t INNER JOIN join_form_lookup AS u ON t.lookup_id=u.id WHERE u.enabled=1",QJsonArray{"id","lookup_id","note","amount"});
        AccessFormPreview form(complete.name,complete.layout,complete.code,db);form.show();QApplication::processEvents();auto root=makePreviewFormObject(form),live=root->member("Recordset",{}).object;
        assert(form.hasDataSource());root->assign("Filter",VbaValue::string("id=1"));root->assign("FilterOn",VbaValue::logical(true));assert(root->item("id").asNumber()==1&&live->member("RecordCount",{}).asNumber()==1);
        live->member("Edit",{});live->assignItem("note",VbaValue::string("actual joined filter"));live->member("Update",{});verify(1,"actual joined filter",9007199254740995LL);
        assert(form.close());
    }
    const QString parameterized="PARAMETERS price Currency, wantedFee Currency; SELECT t.id AS [Key],t.note AS [Label],t.amount AS [Cost] FROM join_form_rows AS t INNER JOIN join_form_lookup AS u ON t.lookup_id=u.id WHERE t.amount=price AND u.fee=wantedFee ORDER BY t.id";
    const auto paramPacket=packetFor("Joined exact parameter form",parameterized,fields);
    const auto plan=compileAccessQuery(parameterized);
    NativeDocumentParameters params{plan.source,{{"price",QStringLiteral("900719925474.0995")},{"wantedfee",QStringLiteral("-922337203685477.5808")}}};
    {
        AccessFormPreview form(paramPacket.name,paramPacket.layout,paramPacket.code,db,nullptr,false,{}, {},0,-1,{},params);
        form.show();QApplication::processEvents();auto root=makePreviewFormObject(form),live=root->member("Recordset",{}).object;
        assert(form.hasDataSource()&&live->member("RecordCount",{}).asNumber()==1&&root->item("Key").asNumber()==1&&root->item("Cost").currencyUnits==9007199254740995LL);
        live->member("Edit",{});live->assignItem("Label",VbaValue::string("exact parameter edit"));live->member("Update",{});verify(1,"exact parameter edit",9007199254740995LL);assert(form.close());
    }
    verify(2,"independent clone",10000);verify(3,"excluded",30000);verify(4,"missing",40000);
    assert(other.exec("SELECT COUNT(*) FROM join_form_lookup")&&other.next()&&other.value(0).toInt()==3);other.finish();
    peer.close();db.close();
}
static void testNativeLiveQueryRecordsetEdit() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("live-query-edit.sqlite");
    auto db=QSqlDatabase::addDatabase("QSQLITE","direct-query-form");db.setDatabaseName(path);assert(db.open());
    auto peer=QSqlDatabase::addDatabase("QSQLITE","direct-query-form-peer");peer.setDatabaseName(path);assert(peer.open());installJetSqlFunctions(peer);
    QSqlQuery sql(db),other(peer);
    assert(sql.exec("CREATE TABLE dao_query_rows(id INTEGER PRIMARY KEY,amount CURRENCY_TICKS,qty INTEGER,note TEXT)"));
    assert(sql.exec("INSERT INTO dao_query_rows VALUES(1,9007199254740993,1,'first'),(2,20001,2,'other')"));sql.finish();
    const QString source="SELECT note AS [Label],qty AS [Count],amount AS [Cost],id AS [Key] FROM dao_query_rows";
    const auto packetFor=[&](const QString& name,const QString& select,const QJsonArray& fields){
        return nativeStoredForm(name,QJsonObject{{"table",select},{"fields",fields},{"form_options",NativeFormOptions{true,false,false,false}.definition()}},db);
    };
    const QJsonArray fields{"Label","Count","Cost","Key"};
    const auto packet=packetFor("Full alias DAO query",source,fields);
    const QByteArray code=R"VBA(Sub EditQueryViaVba()
Dim r As DAO.Recordset
Set r=Me.Recordset
r.Edit
r.Fields("Label").Value="vba label"
r!Count=8
r.Update
End Sub
)VBA";
    AccessFormPreview form(packet.name,packet.layout,code,db);form.show();QApplication::processEvents();
    auto root=makePreviewFormObject(form),live=root->member("Recordset",{}).object,clone=root->member("RecordsetClone",{}).object;
    const auto error=[](int expected,const std::function<void()>& operation){int actual=0;try{operation();}catch(const VbaRuntimeError& failure){actual=failure.number;}if(actual!=expected)qWarning("Direct query expected %d, got %d",expected,actual);assert(actual==expected);};
    const auto read=[&](int qty,qlonglong amount,const QString& note) {
        assert(other.exec("SELECT amount,qty,note FROM dao_query_rows WHERE id=1")&&other.next()&&other.value(0).toLongLong()==amount&&other.value(1).toInt()==qty&&other.value(2).toString()==note);other.finish();
    };
    assert(form.hasDataSource());live->member("FindFirst",{VbaValue::string("Key=1")});clone->member("FindFirst",{VbaValue::string("Key=1")});
    assert(root->item("Key").asNumber()==1&&live->item("Cost").currencyUnits==9007199254740993LL);
    auto label=live->member("Fields",{VbaValue::string("Label")}).object;
    auto cost=live->member("Fields",{VbaValue::string("Cost")}).object;
    error(3251,[&]{label->member("SourceField",{});});error(3251,[&]{label->member("ValidationRule",{});});
    error(3251,[&]{live->member("AddNew",{});});error(2046,[&]{live->member("Delete",{});});
    live->member("Edit",{});assert(label->member("DataUpdatable",{}).truthy()&&cost->member("DataUpdatable",{}).truthy());
    error(3164,[&]{live->assignItem("Key",VbaValue::longInteger(3));});
    label->assign("Value",VbaValue::string("mapped note"));cost->assign("Value",VbaValue::currency(9007199254740995LL));live->assignItem("Count",VbaValue::longInteger(5));
    assert(root->item("Label").asText()=="first"&&clone->item("Label").asText()=="first");read(1,9007199254740993LL,"first");
    live->member("Update",{});read(5,9007199254740995LL,"mapped note");
    assert(root->item("Key").asNumber()==1&&root->item("Label").asText()=="mapped note"&&root->item("Count").asNumber()==5&&clone->item("Cost").currencyUnits==9007199254740995LL);
    assert(live->member("LastModified",{}).bytes==live->member("Bookmark",{}).bytes);
    live->member("Edit",{});label->assign("Value",VbaValue::string("pending"));
    assert(other.exec("UPDATE dao_query_rows SET qty=7 WHERE id=1"));other.finish();
    error(3197,[&]{live->member("Update",{});});read(7,9007199254740995LL,"mapped note");live->member("CancelUpdate",{});
    root->member("Requery",{});live->member("FindFirst",{VbaValue::string("Key=1")});
    std::vector<VbaValue> none;const auto viaVba=form.executeProcedure("EditQueryViaVba",none);assert(viaVba.status==VbaExecutionStatus::Completed);
    read(8,9007199254740995LL,"vba label");assert(root->item("Label").asText()=="vba label");
    assert(other.exec("SELECT amount,qty,note FROM dao_query_rows WHERE id=2")&&other.next()&&other.value(0).toLongLong()==20001&&other.value(1).toInt()==2&&other.value(2).toString()=="other");other.finish();
    assert(form.close());clone->member("Close",{});
    // A checked WHERE and physical ORDER BY now permit edits that keep
    // this record in the result and retain its observed sort key.
    const auto guarded=packetFor("Guarded query",source+" WHERE qty>=2 ORDER BY qty DESC",fields);
    AccessFormPreview guardedForm(guarded.name,guarded.layout,guarded.code,db);guardedForm.show();QApplication::processEvents();
    auto guardedRoot=makePreviewFormObject(guardedForm),guardedLive=guardedRoot->member("Recordset",{}).object,guardedClone=guardedRoot->member("RecordsetClone",{}).object;
    assert(guardedForm.hasDataSource());guardedLive->member("FindFirst",{VbaValue::string("Key=1")});guardedClone->member("FindFirst",{VbaValue::string("Key=1")});
    guardedLive->member("Edit",{});guardedLive->assignItem("Count",VbaValue::longInteger(1));
    error(3251,[&]{guardedLive->member("Update",{});});read(8,9007199254740995LL,"vba label");
    assert(guardedLive->item("Count").asNumber()==1&&guardedRoot->item("Count").asNumber()==8);
    guardedLive->assignItem("Count",VbaValue::longInteger(7));
    error(3251,[&]{guardedLive->member("Update",{});});read(8,9007199254740995LL,"vba label");
    guardedLive->assignItem("Count",VbaValue::longInteger(8));guardedLive->assignItem("Cost",VbaValue::currency(9007199254740996LL));
    guardedLive->member("Update",{});read(8,9007199254740996LL,"vba label");
    assert(guardedClone->item("Cost").currencyUnits==9007199254740996LL);
    guardedLive->member("Edit",{});guardedLive->assignItem("Cost",VbaValue::currency(9007199254740995LL));
    guardedLive->member("Update",{});read(8,9007199254740995LL,"vba label");
    // The active form order overrides the original physical query order.
    // The visible Label alias is the sort key, not the original numeric qty.
    guardedRoot->assign("OrderBy",VbaValue::string("Label ASC"));guardedRoot->assign("OrderByOn",VbaValue::logical(true));
    guardedLive->member("FindFirst",{VbaValue::string("Key=1")});guardedLive->member("Edit",{});
    guardedLive->assignItem("Label",VbaValue::string("sort moved"));
    error(3251,[&]{guardedLive->member("Update",{});});read(8,9007199254740995LL,"vba label");
    error(2501,[&]{guardedRoot->assign("OrderBy",VbaValue::string("Key DESC"));});
    guardedLive->assignItem("Label",VbaValue::string("vba label"));guardedLive->assignItem("Count",VbaValue::longInteger(9));
    guardedLive->member("Update",{});read(9,9007199254740995LL,"vba label");
    guardedLive->member("Edit",{});guardedLive->assignItem("Count",VbaValue::longInteger(8));guardedLive->member("Update",{});
    guardedRoot->assign("OrderByOn",VbaValue::logical(false));assert(guardedForm.close());guardedClone->member("Close",{});
    // A typed additional form filter on the complete unaliased source is
    // validated on the same row inside the protected DAO savepoint.
    const auto overlay=packetFor("Typed overlay query","SELECT * FROM dao_query_rows WHERE qty>=2",QJsonArray{"id","amount","qty","note"});
    AccessFormPreview overlayForm(overlay.name,overlay.layout,overlay.code,db);overlayForm.show();QApplication::processEvents();
    auto overlayRoot=makePreviewFormObject(overlayForm),overlayLive=overlayRoot->member("Recordset",{}).object;
    overlayRoot->assign("Filter",VbaValue::string("amount >= CDec('900719925474.0995')"));overlayRoot->assign("FilterOn",VbaValue::logical(true));
    assert(overlayLive->member("RecordCount",{}).asNumber()==1&&overlayRoot->item("id").asNumber()==1);
    overlayLive->member("Edit",{});overlayLive->assignItem("amount",VbaValue::currency(9007199254740994LL));
    error(3251,[&]{overlayLive->member("Update",{});});read(8,9007199254740995LL,"vba label");
    error(2501,[&]{overlayRoot->assign("FilterOn",VbaValue::logical(false));});
    overlayLive->assignItem("amount",VbaValue::currency(9007199254740995LL));overlayLive->assignItem("note",VbaValue::string("overlay saved"));
    overlayLive->member("Update",{});read(8,9007199254740995LL,"overlay saved");
    overlayLive->member("Edit",{});overlayLive->assignItem("note",VbaValue::string("vba label"));overlayLive->member("Update",{});
    assert(overlayForm.close());
    // A saved query is re-proved before committing a pending DAO buffer.
    assert(sql.exec("CREATE TABLE alternate_query_rows(id INTEGER PRIMARY KEY,amount CURRENCY_TICKS,qty INTEGER,note TEXT)"));
    assert(sql.exec("INSERT INTO alternate_query_rows VALUES(1,1111,1,'untouched')"));sql.finish();
    auto dao=makeDaoDatabase(db);
    auto saved=dao->member("CreateQueryDef",{VbaValue::string("SavedDaoAlias"),VbaValue::string(source.toStdString())}).object;
    const auto savedPacket=packetFor("Saved alias form","SavedDaoAlias",fields);
    AccessFormPreview savedForm(savedPacket.name,savedPacket.layout,savedPacket.code,db);savedForm.show();QApplication::processEvents();
    auto savedRoot=makePreviewFormObject(savedForm),savedLive=savedRoot->member("Recordset",{}).object;
    assert(savedForm.hasDataSource());savedLive->member("FindFirst",{VbaValue::string("Key=1")});savedLive->member("Edit",{});
    savedLive->assignItem("Label",VbaValue::string("wrong source"));
    auto alternate=source;alternate.replace("dao_query_rows","alternate_query_rows");
    saved->assign("SQL",VbaValue::string(alternate.toStdString()));
    error(3420,[&]{savedLive->member("Update",{});});read(8,9007199254740995LL,"vba label");
    assert(other.exec("SELECT note FROM alternate_query_rows WHERE id=1")&&other.next()&&other.value(0).toString()=="untouched");other.finish();
    savedLive->member("CancelUpdate",{});saved->assign("SQL",VbaValue::string(source.toStdString()));savedRoot->member("Requery",{});
    assert(savedForm.close());
    // A partial projection must never populate hidden columns with Null,
    // a default, stale form data or values from a different row.
    assert(sql.exec("ALTER TABLE dao_query_rows ADD COLUMN payload BLOB"));
    assert(sql.exec("UPDATE dao_query_rows SET payload=X'00ff42' WHERE id=1"));sql.finish();
    const auto partial=packetFor("Partial alias DAO query","SELECT note AS [qty],id AS [Key] FROM dao_query_rows",QJsonArray{"qty","Key"});
    const QByteArray partialCode=R"VBA(Sub EditCollidingAlias()
Dim r As DAO.Recordset
Set r=Me.Recordset
r.Edit
r.Fields("qty").Value="vba partial"
r.Update
End Sub
)VBA";
    AccessFormPreview partialForm(partial.name,partial.layout,partialCode,db);partialForm.show();QApplication::processEvents();
    auto partialRoot=makePreviewFormObject(partialForm),partialLive=partialRoot->member("Recordset",{}).object,partialClone=partialRoot->member("RecordsetClone",{}).object;
    assert(partialForm.hasDataSource());partialLive->member("FindFirst",{VbaValue::string("Key=1")});partialClone->member("FindFirst",{VbaValue::string("Key=1")});
    // Hidden fields edited before Edit are read fresh and preserved.
    assert(other.exec("UPDATE dao_query_rows SET qty=11,amount=9007199254740997 WHERE id=1"));other.finish();
    partialLive->member("Edit",{});error(3164,[&]{partialLive->assignItem("Key",VbaValue::longInteger(3));});
    error(3265,[&]{partialLive->member("Fields",{VbaValue::string("amount")});});
    partialLive->assignItem("qty",VbaValue::string("partial edit"));
    partialLive->member("Update",{});read(11,9007199254740997LL,"partial edit");
    assert(partialRoot->item("Key").asNumber()==1&&partialRoot->item("qty").asText()=="partial edit"&&partialClone->item("qty").asText()=="partial edit");
    assert(other.exec("SELECT hex(payload) FROM dao_query_rows WHERE id=1")&&other.next()&&other.value(0).toString()=="00FF42");other.finish();
    // A hidden-field change after Edit invalidates the whole observation.
    partialLive->member("Edit",{});partialLive->assignItem("qty",VbaValue::string("conflict"));
    assert(other.exec("UPDATE dao_query_rows SET qty=12,payload=X'0099' WHERE id=1"));other.finish();
    error(3197,[&]{partialLive->member("Update",{});});read(12,9007199254740997LL,"partial edit");
    assert(other.exec("SELECT hex(payload) FROM dao_query_rows WHERE id=1")&&other.next()&&other.value(0).toString()=="0099");other.finish();
    partialLive->member("CancelUpdate",{});partialRoot->member("Requery",{});
    partialLive->member("FindFirst",{VbaValue::string("Key=1")});
    const auto collisionResult=partialForm.executeProcedure("EditCollidingAlias",none);assert(collisionResult.status==VbaExecutionStatus::Completed);
    read(12,9007199254740997LL,"vba partial");
    assert(other.exec("SELECT hex(payload) FROM dao_query_rows WHERE id=1")&&other.next()&&other.value(0).toString()=="0099");other.finish();
    assert(partialRoot->item("qty").asText()=="vba partial");assert(partialForm.close());partialClone->member("Close",{});
    error(3251,[&]{(void)packetFor("Missing primary key","SELECT note AS [Label] FROM dao_query_rows",QJsonArray{"Label"});});
    // Hidden physical qty is both a WHERE/ORDER field and the name of the
    // visible Text alias. A trigger changing it must also roll back.
    assert(sql.exec("CREATE TRIGGER query_membership_guard AFTER UPDATE ON dao_query_rows WHEN NEW.note='trigger leave' BEGIN UPDATE dao_query_rows SET qty=0 WHERE id=NEW.id; END"));
    assert(sql.exec("CREATE TRIGGER query_sort_guard AFTER UPDATE ON dao_query_rows WHEN NEW.note='trigger sort' BEGIN UPDATE dao_query_rows SET qty=20 WHERE id=NEW.id; END"));sql.finish();
    const auto hidden=packetFor("Guarded hidden alias","SELECT note AS [qty], id AS [Key] FROM dao_query_rows WHERE qty>=2 ORDER BY dao_query_rows.qty DESC",QJsonArray{"qty","Key"});
    AccessFormPreview hiddenForm(hidden.name,hidden.layout,hidden.code,db);hiddenForm.show();QApplication::processEvents();
    auto hiddenRoot=makePreviewFormObject(hiddenForm),hiddenLive=hiddenRoot->member("Recordset",{}).object;
    assert(hiddenForm.hasDataSource());hiddenLive->member("FindFirst",{VbaValue::string("Key=1")});
    hiddenLive->member("Edit",{});hiddenLive->assignItem("qty",VbaValue::string("trigger leave"));error(3251,[&]{hiddenLive->member("Update",{});});
    read(12,9007199254740997LL,"vba partial");
    hiddenLive->assignItem("qty",VbaValue::string("trigger sort"));error(3251,[&]{hiddenLive->member("Update",{});});
    read(12,9007199254740997LL,"vba partial");
    hiddenLive->assignItem("qty",VbaValue::string("kept in query"));hiddenLive->member("Update",{});
    read(12,9007199254740997LL,"kept in query");assert(hiddenRoot->item("qty").asText()=="kept in query");
    // When the view is sorted by the visible alias qty, its physical note
    // is protected by the sort guard, not the hidden numeric qty.
    hiddenRoot->assign("OrderBy",VbaValue::string("qty ASC"));hiddenRoot->assign("OrderByOn",VbaValue::logical(true));
    hiddenLive->member("FindFirst",{VbaValue::string("Key=1")});hiddenLive->member("Edit",{});hiddenLive->assignItem("qty",VbaValue::string("alias position changed"));
    error(3251,[&]{hiddenLive->member("Update",{});});read(12,9007199254740997LL,"kept in query");
    hiddenLive->member("CancelUpdate",{});hiddenRoot->assign("OrderByOn",VbaValue::logical(false));hiddenLive->member("FindFirst",{VbaValue::string("Key=1")});
    assert(other.exec("UPDATE dao_query_rows SET qty=0 WHERE id=1"));other.finish();
    error(3197,[&]{hiddenLive->member("Edit",{});});read(0,9007199254740997LL,"kept in query");
    hiddenRoot->member("Requery",{});assert(hiddenLive->member("RecordCount",{}).asNumber()==1);assert(hiddenForm.close());peer.close();db.close();
}

static void testNativeParameterizedQueryRecordsetEdit() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("live-parameter-query.sqlite");
    auto db=QSqlDatabase::addDatabase("QSQLITE","direct-param-form");db.setDatabaseName(path);assert(db.open());
    auto peer=QSqlDatabase::addDatabase("QSQLITE","direct-param-form-peer");peer.setDatabaseName(path);assert(peer.open());installJetSqlFunctions(peer);
    QSqlQuery sql(db),other(peer);
    assert(sql.exec("CREATE TABLE dao_params(id INTEGER PRIMARY KEY,amount CURRENCY_TICKS,qty INTEGER,note TEXT)"));
    assert(sql.exec("INSERT INTO dao_params VALUES(1,9007199254740993,2,'first'),(2,9007199254740992,1,'neighbor'),(3,9223372036854775807,3,'O''Brien'),(4,NULL,0,'null')"));sql.finish();
    const auto packetFor=[&](const QString& name,const QString& source,const QJsonArray& fields){
        return nativeStoredForm(name,QJsonObject{{"table",source},{"fields",fields},{"form_options",NativeFormOptions{true,false,false,false}.definition()}},db);
    };
    const auto error=[](int expected,const std::function<void()>& operation){int actual=0;try{operation();}catch(const VbaRuntimeError& failure){actual=failure.number;}if(actual!=expected)qWarning("Direct parameters expected %d, got %d",expected,actual);assert(actual==expected);};
    const auto verify=[&](int id,int quantity,const QVariant& amount,const QString& note) {
        other.prepare("SELECT qty,amount,note FROM dao_params WHERE id=?");other.addBindValue(id);
        assert(other.exec()&&other.next()&&other.value(0).toInt()==quantity&&other.value(1)==amount&&other.value(2).toString()==note);other.finish();
    };
    const QString moneySql="PARAMETERS minimum Currency; SELECT note AS [Label],amount AS [Cost],id AS [Key] FROM dao_params WHERE amount>=minimum ORDER BY id";
    const auto moneyPacket=packetFor("Parameterized Currency DAO",moneySql,QJsonArray{"Label","Cost","Key"});
    const auto moneyPlan=compileAccessQuery(moneySql);
    NativeDocumentParameters moneyParams{moneyPlan.source,{{"minimum",QStringLiteral("900719925474.0993")}}};
    {
        AccessFormPreview unavailable(moneyPacket.name,moneyPacket.layout,moneyPacket.code,db);
        assert(!unavailable.hasDataSource()&&unavailable.dataSourceErrorNumber()==3061);assert(unavailable.close());
    }
    {
        AccessFormPreview money(moneyPacket.name,moneyPacket.layout,moneyPacket.code,db,nullptr,false,{}, {},0,-1,{},moneyParams);
        money.show();QApplication::processEvents();auto root=makePreviewFormObject(money),live=root->member("Recordset",{}).object;
        assert(money.hasDataSource()&&live->member("RecordCount",{}).asNumber()==2);
        live->member("FindFirst",{VbaValue::string("Key=1")});assert(live->item("Cost").currencyUnits==9007199254740993LL);
        live->member("Edit",{});live->assignItem("Label",VbaValue::string("currency saved"));live->assignItem("Cost",VbaValue::currency(9007199254740992LL));
        error(3251,[&]{live->member("Update",{});});verify(1,2,QVariant::fromValue(9007199254740993LL),"first");
        assert(live->item("Cost").currencyUnits==9007199254740992LL&&root->item("Label").asText()=="first");
        live->assignItem("Cost",VbaValue::currency(9007199254740993LL));live->member("Update",{});
        verify(1,2,QVariant::fromValue(9007199254740993LL),"currency saved");verify(2,1,QVariant::fromValue(9007199254740992LL),"neighbor");
        assert(root->item("Label").asText()=="currency saved");assert(money.close());
    }
    {
        auto nullParams=moneyParams;nullParams.values["minimum"]=QVariant{};
        AccessFormPreview empty(moneyPacket.name,moneyPacket.layout,moneyPacket.code,db,nullptr,false,{}, {},0,-1,{},nullParams);
        auto live=makePreviewFormObject(empty)->member("Recordset",{}).object;
        assert(empty.hasDataSource()&&live->member("RecordCount",{}).asNumber()==0);
        error(3251,[&]{live->member("Edit",{});});assert(empty.close());
    }
    const QString textSql="PARAMETERS wanted Text; SELECT id,qty,note FROM dao_params WHERE note=wanted";
    const auto textPacket=packetFor("Parameterized text DAO",textSql,QJsonArray{"id","qty","note"});
    const auto textPlan=compileAccessQuery(textSql);NativeDocumentParameters textParams{textPlan.source,{{"wanted",QStringLiteral("O'Brien")}}};
    AccessFormPreview textForm(textPacket.name,textPacket.layout,textPacket.code,db,nullptr,false,{}, {},0,-1,{},textParams);textForm.show();QApplication::processEvents();
    auto textRoot=makePreviewFormObject(textForm),textLive=textRoot->member("Recordset",{}).object;
    assert(textForm.hasDataSource()&&textLive->member("RecordCount",{}).asNumber()==1&&textRoot->item("id").asNumber()==3);
    textLive->member("Edit",{});textLive->assignItem("qty",VbaValue::longInteger(6));textLive->assignItem("note",VbaValue::string("other"));
    error(3251,[&]{textLive->member("Update",{});});verify(3,3,QVariant::fromValue(9223372036854775807LL),"O'Brien");
    textLive->assignItem("note",VbaValue::string("O'Brien"));textLive->member("Update",{});verify(3,6,QVariant::fromValue(9223372036854775807LL),"O'Brien");assert(textForm.close());
    const QString integerSql="PARAMETERS minimum Long; SELECT note AS [qty],id AS [Key] FROM dao_params WHERE qty>=minimum ORDER BY dao_params.qty DESC";
    const auto integerPacket=packetFor("Parameterized integer DAO",integerSql,QJsonArray{"qty","Key"});
    const auto integerPlan=compileAccessQuery(integerSql);NativeDocumentParameters integerParams{integerPlan.source,{{"minimum",2}}};
    const QByteArray code=R"VBA(Sub ParameterEdit()
Dim r As DAO.Recordset
Set r=Me.Recordset
r.Edit
r.Fields("qty").Value="parameter saved"
r.Update
End Sub
)VBA";
    AccessFormPreview integer(integerPacket.name,integerPacket.layout,code,db,nullptr,false,{}, {},0,-1,{},integerParams);integer.show();QApplication::processEvents();
    auto integerRoot=makePreviewFormObject(integer),integerLive=integerRoot->member("Recordset",{}).object;
    assert(integer.hasDataSource()&&integerLive->member("RecordCount",{}).asNumber()==2);
    integerLive->member("FindFirst",{VbaValue::string("Key=1")});
    std::vector<VbaValue> none;const auto viaVba=integer.executeProcedure("ParameterEdit",none);assert(viaVba.status==VbaExecutionStatus::Completed);
    verify(1,2,QVariant::fromValue(9007199254740993LL),"parameter saved");
    verify(2,1,QVariant::fromValue(9007199254740992LL),"neighbor");verify(3,6,QVariant::fromValue(9223372036854775807LL),"O'Brien");
    assert(integerRoot->item("qty").asText()=="parameter saved"&&integer.close());peer.close();db.close();
}

static void testNativeWritableQueryClone() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("query-form-clone.sqlite");
    auto db=QSqlDatabase::addDatabase("QSQLITE","query-form-clone");db.setDatabaseName(path);assert(db.open());
    auto peer=QSqlDatabase::addDatabase("QSQLITE","query-form-clone-peer");peer.setDatabaseName(path);assert(peer.open());installJetSqlFunctions(peer);
    QSqlQuery sql(db),other(peer);
    assert(sql.exec("CREATE TABLE query_clone(id INTEGER PRIMARY KEY,qty INTEGER,amount CURRENCY_TICKS,note TEXT,hidden TEXT)"));
    assert(sql.exec("INSERT INTO query_clone VALUES(1,5,9007199254740993,'first','A'),(2,7,9007199254740995,'second','B'),(3,1,1,'outside','C')"));sql.finish();
    const QString select="PARAMETERS floor Long; SELECT note AS [Label],amount AS [Cost],qty AS [Count],id AS [Key] FROM query_clone WHERE qty>=floor ORDER BY qty ASC";
    const auto packet=nativeStoredForm("Parameterized partial query clone",QJsonObject{{"table",select},{"fields",QJsonArray{"Label","Cost","Count","Key"}},{"form_options",NativeFormOptions{true,false,false,false}.definition()}},db);
    const auto plan=compileAccessQuery(select);NativeDocumentParameters params{plan.source,{{"floor",2}}};
    const QByteArray code=R"VBA(Sub CloneQueryEdit()
Dim r As DAO.Recordset
Set r=Me.RecordsetClone
r.FindFirst "Key=2"
r.Edit
r.Fields("Label").Value="VBA query clone"
r!Cost=CCur("900719925474.0998")
r.Update
r.Close
End Sub
)VBA";
    AccessFormPreview form(packet.name,packet.layout,code,db,nullptr,false,{}, {},0,-1,{},params);form.show();QApplication::processEvents();
    auto root=makePreviewFormObject(form),live=root->member("Recordset",{}).object,clone=root->member("RecordsetClone",{}).object;
    const auto error=[](int expected,const std::function<void()>& operation){int actual=0;try{operation();}catch(const VbaRuntimeError& failure){actual=failure.number;}if(actual!=expected)qWarning("Query clone expected %d got %d",expected,actual);assert(actual==expected);};
    const auto verify=[&](qlonglong amount,const QString& note){
        assert(other.exec("SELECT qty,amount,note,hidden FROM query_clone WHERE id=2")&&other.next()&&other.value(0).toInt()==7&&other.value(1).toLongLong()==amount&&other.value(2).toString()==note&&other.value(3).toString()=="B");other.finish();
    };
    assert(form.hasDataSource()&&clone->member("Updatable",{}).truthy()&&live->member("RecordCount",{}).asNumber()==2);
    assert(live->member("Updatable",{}).truthy()&&live->member("EditMode",{}).asNumber()==0&&!form.hasUnsavedChanges());verify(9007199254740995LL,"second");
    live->member("FindFirst",{VbaValue::string("Key=1")});clone->member("FindFirst",{VbaValue::string("Key=2")});
    const auto liveBookmark=live->member("Bookmark",{}),cloneBookmark=clone->member("Bookmark",{});
    error(3251,[&]{clone->member("AddNew",{});});error(2046,[&]{clone->member("Delete",{});});
    auto cost=clone->member("Fields",{VbaValue::string("Cost")}).object;assert(cost->member("DataUpdatable",{}).truthy()&&clone->member("EditMode",{}).asNumber()==0);
    assert(!clone->member("Fields",{VbaValue::string("Key")}).object->member("DataUpdatable",{}).truthy());
    assert(live->member("Fields",{VbaValue::string("Label")}).object->member("DataUpdatable",{}).truthy()&&live->member("EditMode",{}).asNumber()==0);verify(9007199254740995LL,"second");
    clone->member("Edit",{});assert(cost->member("DataUpdatable",{}).truthy());
    error(3164,[&]{clone->assignItem("Key",VbaValue::longInteger(8));});
    clone->assignItem("Count",VbaValue::longInteger(1));error(3251,[&]{clone->member("Update",{});});verify(9007199254740995LL,"second");
    clone->assignItem("Count",VbaValue::longInteger(6));error(3251,[&]{clone->member("Update",{});});verify(9007199254740995LL,"second");
    clone->assignItem("Count",VbaValue::longInteger(7));cost->assign("Value",VbaValue::currency(9007199254740996LL));clone->assignItem("Label",VbaValue::string("mapped query"));
    clone->member("Update",{});verify(9007199254740996LL,"mapped query");
    assert(root->item("Key").asNumber()==1&&live->member("Bookmark",{}).bytes==liveBookmark.bytes&&clone->member("Bookmark",{}).bytes==cloneBookmark.bytes&&clone->item("Cost").currencyUnits==9007199254740996LL);
    std::vector<VbaValue> args;assert(form.executeProcedure("CloneQueryEdit",args).status==VbaExecutionStatus::Completed);
    verify(9007199254740998LL,"VBA query clone");assert(root->item("Key").asNumber()==1&&clone->item("Cost").currencyUnits==9007199254740998LL);
    auto derived=live->member("Clone",{}).object;assert(derived->member("Updatable",{}).truthy());
    derived->member("FindFirst",{VbaValue::string("Key=2")});
    error(3251,[&]{derived->member("AddNew",{});});error(2046,[&]{derived->member("Delete",{});});
    derived->member("Edit",{});derived->assignItem("Count",VbaValue::longInteger(1));
    error(3251,[&]{derived->member("Update",{});});verify(9007199254740998LL,"VBA query clone");
    derived->assignItem("Count",VbaValue::longInteger(7));derived->assignItem("Cost",VbaValue::currency(9007199254740997LL));derived->member("Update",{});
    verify(9007199254740997LL,"VBA query clone");assert(clone->item("Cost").currencyUnits==9007199254740997LL&&live->member("Bookmark",{}).bytes==liveBookmark.bytes);
    derived->member("Close",{});
    assert(other.exec("SELECT qty,amount,note,hidden FROM query_clone WHERE id=3")&&other.next()&&other.value(0).toInt()==1&&other.value(1).toInt()==1&&other.value(2).toString()=="outside"&&other.value(3).toString()=="C");other.finish();
    clone->member("Close",{});assert(form.close());
    // Complete physical projection with an active form filter/order uses
    // the same actual visible-row and physical sort proof as the live form.
    const auto overlayPacket=nativeStoredForm("Overlay query clone",QJsonObject{{"table","SELECT * FROM query_clone"},{"fields",QJsonArray{"id","qty","amount","note","hidden"}},{"form_options",NativeFormOptions{true,true,true,false}.definition()}},db);
    AccessFormPreview overlay(overlayPacket.name,overlayPacket.layout,overlayPacket.code,db);overlay.show();QApplication::processEvents();
    auto oroot=makePreviewFormObject(overlay);
    oroot->assign("Filter",VbaValue::string("qty>=5"));oroot->assign("FilterOn",VbaValue::logical(true));
    oroot->assign("OrderBy",VbaValue::string("note ASC"));oroot->assign("OrderByOn",VbaValue::logical(true));
    auto oview=oroot->member("Recordset",{}).object,oc=oroot->member("RecordsetClone",{}).object;
    oview->member("FindFirst",{VbaValue::string("id=1")});oc->member("FindFirst",{VbaValue::string("id=2")});
    assert(oc->member("Updatable",{}).truthy()&&oview->member("RecordCount",{}).asNumber()==2);
    error(3251,[&]{oc->member("AddNew",{});});error(3251,[&]{oc->member("Delete",{});});
    oc->member("Edit",{});oc->assignItem("qty",VbaValue::longInteger(1));error(3251,[&]{oc->member("Update",{});});
    oc->assignItem("qty",VbaValue::longInteger(7));oc->assignItem("note",VbaValue::string("sort moved"));error(3251,[&]{oc->member("Update",{});});
    oc->assignItem("note",VbaValue::string("VBA query clone"));oc->assignItem("amount",VbaValue::currency(9007199254740999LL));oc->member("Update",{});
    verify(9007199254740999LL,"VBA query clone");assert(oroot->item("id").asNumber()==1&&oc->item("id").asNumber()==2);
    oc->member("Close",{});assert(overlay.close());peer.close();db.close();
}

static void testNativeFullQueryRecordsetLifecycle() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("live-full-query.sqlite");
    auto db=QSqlDatabase::addDatabase("QSQLITE","direct-full-query");db.setDatabaseName(path);assert(db.open());
    auto peer=QSqlDatabase::addDatabase("QSQLITE","direct-full-query-peer");peer.setDatabaseName(path);assert(peer.open());installJetSqlFunctions(peer);
    QSqlQuery sql(db),other(peer);auto dao=makeDaoDatabase(db),table=dao->member("CreateTableDef",{VbaValue::string("query_full_rows")}).object;
    for(const auto& [name,type]:{std::pair{"id",4},std::pair{"label",10},std::pair{"qty",4}}) {
        auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(type),VbaValue::longInteger(type==10?20:0)}).object;
        if(std::string_view(name)=="id")field->assign("Attributes",VbaValue::longInteger(16));
        if(std::string_view(name)=="label"){
            field->assign("Required",VbaValue::logical(true));field->assign("AllowZeroLength",VbaValue::logical(false));
            field->assign("ValidationRule",VbaValue::string("Like \"*\""));field->assign("ValidationText",VbaValue::string("Label rule"));
        }
        if(std::string_view(name)=="qty"){field->assign("DefaultValue",VbaValue::string("2"));field->assign("ValidationRule",VbaValue::string(">=0"));}
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    }
    auto index=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;index->assign("Primary",VbaValue::logical(true));
    index->member("Fields",{}).object->member("Append",{index->member("CreateField",{VbaValue::string("id")})});
    table->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    dao->member("Execute",{VbaValue::string("INSERT INTO query_full_rows(label) VALUES('first')")});
    dao->member("Execute",{VbaValue::string("INSERT INTO query_full_rows(label) VALUES('second')")});
    assert(sql.exec("CREATE TRIGGER query_delete_guard AFTER DELETE ON query_full_rows WHEN OLD.label='second' BEGIN DELETE FROM query_full_rows WHERE label='first'; END"));sql.finish();
    const QString select="SELECT * FROM query_full_rows ORDER BY id DESC";
    auto named=dao->member("CreateQueryDef",{VbaValue::string("FullDaoQuery"),VbaValue::string(select.toStdString())}).object;
    const auto packet=nativeStoredForm("Full query lifecycle",QJsonObject{{"table","FullDaoQuery"},{"fields",QJsonArray{"id","label","qty"}},{"form_options",NativeFormOptions{true,true,true,false}.definition()}},db);
    const QByteArray code=R"VBA(Sub NewByQuery()
Dim r As DAO.Recordset
Set r=Me.Recordset
r.AddNew
r!label="vba new"
r.Update
r.Bookmark=r.LastModified
End Sub
Sub DeleteByQuery()
Me.Recordset.Delete
End Sub
)VBA";
    AccessFormPreview form(packet.name,packet.layout,code,db);form.show();QApplication::processEvents();
    auto root=makePreviewFormObject(form),live=root->member("Recordset",{}).object,clone=root->member("RecordsetClone",{}).object;
    const auto error=[](int expected,const std::function<void()>& operation){int actual=0;try{operation();}catch(const VbaRuntimeError& failure){actual=failure.number;}if(actual!=expected)qWarning("Full query lifecycle expected %d, got %d",expected,actual);assert(actual==expected);};
    const auto count=[&](int n){assert(other.exec("SELECT count(*) FROM query_full_rows")&&other.next()&&other.value(0).toInt()==n);other.finish();};
    assert(form.hasDataSource()&&root->item("label").asText()=="second");clone->member("MoveFirst",{});const auto original=live->member("Bookmark",{});
    live->member("AddNew",{});assert(live->item("qty").asNumber()==2);live->assignItem("label",VbaValue::string("bad"));live->assignItem("qty",VbaValue::longInteger(-1));
    error(3317,[&]{live->member("Update",{});});count(2);assert(root->item("label").asText()=="second");live->member("CancelUpdate",{});
    live->member("AddNew",{});live->assignItem("label",VbaValue::string("third"));live->member("Update",{});count(3);
    const auto third=live->member("LastModified",{});assert(live->member("Bookmark",{}).bytes==original.bytes&&clone->member("RecordCount",{}).asNumber()==3);
    clone->member("MoveLast",{});assert(clone->item("label").asText()=="third"); // Appends even under descending query order.
    live->assign("Bookmark",third);assert(root->item("label").asText()=="third");
    std::vector<VbaValue> none;const auto removed=form.executeProcedure("DeleteByQuery",none);assert(removed.status==VbaExecutionStatus::Completed);
    count(2);error(3167,[&]{live->item("label");});error(3021,[&]{clone->item("label");});
    live->member("FindFirst",{VbaValue::string("label='second'")});assert(root->item("label").asText()=="second");
    error(3197,[&]{live->member("Delete",{});});count(2);assert(root->item("label").asText()=="second");
    const auto added=form.executeProcedure("NewByQuery",none);assert(added.status==VbaExecutionStatus::Completed);
    count(3);assert(root->item("label").asText()=="vba new"&&root->item("qty").asNumber()==2);
    root->member("Requery",{});live->member("MoveFirst",{});assert(root->item("label").asText()=="vba new");
    auto fullClone=root->member("RecordsetClone",{}).object;fullClone->member("MoveLast",{});
    const auto formMark=live->member("Bookmark",{}),originMark=fullClone->member("Bookmark",{});
    fullClone->member("AddNew",{});assert(fullClone->item("qty").asNumber()==2);fullClone->assignItem("label",VbaValue::string("clone query append"));
    fullClone->member("Update",{});count(4);assert(fullClone->member("Bookmark",{}).bytes==originMark.bytes&&live->member("Bookmark",{}).bytes==formMark.bytes);
    fullClone->assign("Bookmark",fullClone->member("LastModified",{}));assert(fullClone->item("label").asText()=="clone query append");
    fullClone->member("Delete",{});count(3);assert(live->member("Bookmark",{}).bytes==formMark.bytes&&root->item("label").asText()=="vba new");
    fullClone->member("Close",{});clone->member("Close",{});assert(form.close());
    // The projected Text alias qty deliberately shadows a different
    // hidden physical numeric field used by the typed query parameter.
    auto storedLabel=table->member("Fields",{VbaValue::string("label")}).object;
    auto caption=dao->member("CreateProperty",{VbaValue::string("Caption"),VbaValue::integer(10),VbaValue::string("Original label caption")}).object;
    storedLabel->member("Properties",{}).object->member("Append",{VbaValue::reference(caption)});
    const QString aliasSql="PARAMETERS minimum Long; SELECT label AS [qty],id AS [Key] FROM query_full_rows WHERE qty>=minimum ORDER BY query_full_rows.qty DESC";
    const auto aliasPacket=nativeStoredForm("Native alias metadata",QJsonObject{{"table",aliasSql},{"fields",QJsonArray{"qty","Key"}},{"form_options",NativeFormOptions{true,false,false,false}.definition()}},db);
    const auto aliasPlan=compileAccessQuery(aliasSql);NativeDocumentParameters params{aliasPlan.source,{{"minimum",2}}};
    const QByteArray aliasCode=R"VBA(Sub ReadAliasMetadata()
Dim f As DAO.Field, r As DAO.Recordset
Set r=Me.Recordset
Set f=r.Fields("qty")
If f.Name<>"qty" Or f.SourceField<>"label" Then Err.Raise 5
If f.SourceTable<>"query_full_rows" Or f.Type<>dbText Or f.Size<>20 Then Err.Raise 5
If Not f.Required Or f.AllowZeroLength Then Err.Raise 5
If f.ValidationRule<>"Like ""*""" Or f.ValidationText<>"Label rule" Then Err.Raise 5
If f.Properties("Caption").Value<>"Original label caption" Then Err.Raise 5
End Sub
)VBA";
    AccessFormPreview alias(aliasPacket.name,aliasPacket.layout,aliasCode,db,nullptr,false,{}, {},0,-1,{},params);alias.show();QApplication::processEvents();
    auto aliasRoot=makePreviewFormObject(alias),aliasLive=aliasRoot->member("Recordset",{}).object,aliasClone=aliasRoot->member("RecordsetClone",{}).object;
    assert(alias.hasDataSource());aliasLive->member("MoveFirst",{});aliasClone->member("MoveFirst",{});
    for(const auto& cursor:{aliasLive,aliasClone}) {
        auto f=cursor->member("Fields",{VbaValue::string("qty")}).object;
        assert(f->member("Name",{}).asText()=="qty"&&f->member("SourceField",{}).asText()=="label"&&f->member("SourceTable",{}).asText()=="query_full_rows");
        assert(f->member("Type",{}).asNumber()==10&&f->member("Size",{}).asNumber()==20&&f->member("Required",{}).truthy()&&!f->member("AllowZeroLength",{}).truthy());
        assert(f->member("ValidationRule",{}).asText()=="Like \"*\""&&f->member("ValidationText",{}).asText()=="Label rule");
        error(383,[&]{f->assign("ValidationRule",VbaValue::string(""));});
    }
    const auto metadataResult=alias.executeProcedure("ReadAliasMetadata",none);assert(metadataResult.status==VbaExecutionStatus::Completed);
    auto previousField=aliasLive->member("Fields",{VbaValue::string("qty")}).object;
    auto previousProperties=previousField->member("Properties",{}).object;
    auto previousCaption=previousProperties->member("Item",{VbaValue::string("Caption")}).object;
    auto clonedCaption=aliasClone->member("Fields",{VbaValue::string("qty")}).object->member("Properties",{VbaValue::string("Caption")}).object;
    assert(previousCaption->scalarValue().asText()=="Original label caption"&&clonedCaption->scalarValue().asText()=="Original label caption");
    error(383,[&]{previousCaption->assign("Value",VbaValue::string("not stored"));});error(3251,[&]{previousProperties->member("Count",{});});
    table->member("Fields",{VbaValue::string("label")}).object->assign("ValidationText",VbaValue::string("New label rule"));
    table->member("Fields",{VbaValue::string("label")}).object->member("Properties",{VbaValue::string("Caption")}).object->assign("Value",VbaValue::string("New label caption"));
    aliasRoot->member("Requery",{});error(3420,[&]{previousField->member("ValidationText",{});});
    error(3420,[&]{previousCaption->scalarValue();});error(3420,[&]{previousProperties->member("Item",{VbaValue::string("Caption")});});
    auto newCaption=aliasLive->member("Fields",{VbaValue::string("qty")}).object->member("Properties",{VbaValue::string("Caption")}).object;
    assert(newCaption->scalarValue().asText()=="New label caption"&&clonedCaption->scalarValue().asText()=="Original label caption");
    assert(aliasLive->member("Fields",{VbaValue::string("qty")}).object->member("ValidationText",{}).asText()=="New label rule");
    assert(aliasClone->member("Fields",{VbaValue::string("qty")}).object->member("ValidationText",{}).asText()=="Label rule");
    aliasClone->member("Close",{});error(3420,[&]{clonedCaption->scalarValue();});assert(alias.close());error(2450,[&]{newCaption->scalarValue();});peer.close();db.close();
}

static void testNativeLinkedDaoRecordsetEdit() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("linked-dao.sqlite");
    auto db=QSqlDatabase::addDatabase("QSQLITE","linked-dao-form");db.setDatabaseName(path);assert(db.open());
    auto peer=QSqlDatabase::addDatabase("QSQLITE","linked-dao-peer");peer.setDatabaseName(path);assert(peer.open());installJetSqlFunctions(peer);
    QSqlQuery sql(db),other(peer);
    assert(sql.exec("CREATE TABLE linked_dao_master(id INTEGER PRIMARY KEY,label TEXT)"));
    assert(sql.exec("CREATE TABLE linked_dao_child(id INTEGER PRIMARY KEY,parent_id INTEGER NOT NULL,note TEXT)"));
    assert(sql.exec("INSERT INTO linked_dao_master VALUES(1,'first'),(2,'second'),(3,'empty')"));
    assert(sql.exec("INSERT INTO linked_dao_child VALUES(1,1,'A1'),(2,1,'A2'),(3,2,'B1')"));
    assert(sql.exec("CREATE TRIGGER linked_dao_trigger AFTER UPDATE ON linked_dao_child WHEN NEW.note='remove master' BEGIN DELETE FROM linked_dao_master WHERE id=NEW.parent_id; END"));
    assert(sql.exec("CREATE TRIGGER linked_dao_master_transfer AFTER UPDATE ON linked_dao_master WHEN NEW.label='move child' BEGIN UPDATE linked_dao_child SET parent_id=2 WHERE id=1; END"));
    assert(sql.exec("CREATE TRIGGER linked_dao_insert AFTER INSERT ON linked_dao_child WHEN NEW.note='wrong link' BEGIN UPDATE linked_dao_child SET parent_id=2 WHERE id=NEW.id; END"));
    assert(sql.exec("CREATE TRIGGER linked_dao_delete_transfer AFTER DELETE ON linked_dao_child WHEN OLD.id=2 BEGIN UPDATE linked_dao_child SET parent_id=2 WHERE id=1; END"));
    assert(sql.exec("CREATE TRIGGER linked_dao_delete_master AFTER DELETE ON linked_dao_child WHEN OLD.id=5 BEGIN DELETE FROM linked_dao_master WHERE id=OLD.parent_id; END"));
    assert(sql.exec("CREATE TABLE _la_objects(kind TEXT,name TEXT,definition TEXT,PRIMARY KEY(kind,name))"));sql.finish();
    const QJsonObject childDef{{"table","linked_dao_child"},{"fields",QJsonArray{"id","parent_id","note"}},{"form_options",NativeFormOptions{true,true,true,false}.definition()}};
    sql.prepare("INSERT INTO _la_objects VALUES('form','DAO child',?)");sql.addBindValue(QString::fromUtf8(QJsonDocument(childDef).toJson(QJsonDocument::Compact)));assert(sql.exec());sql.finish();
    const QJsonObject linkedControl{{"type","Subform"},{"name","LinkedDAO"},{"left",300},{"top",2200},{"width",12000},{"height",7000},{"source_object","DAO child"},{"link_master_field","id"},{"link_child_field","parent_id"},{"link_edit_existing",true},{"link_add_new",true},{"link_delete_existing",true}};
    const auto packet=nativeStoredForm("DAO master form",QJsonObject{{"table","linked_dao_master"},{"fields",QJsonArray{"id","label"}},{"controls",QJsonArray{linkedControl}},{"form_options",NativeFormOptions{true,false,false,false}.definition()}},db);
    const QByteArray code=R"VBA(Sub ParentEditViaVba()
Dim r As DAO.Recordset
Set r=Me.Recordset
r.Edit
r!label="VBA master"
r.Update
End Sub
Sub ChildEditViaVba()
Dim r As DAO.Recordset
Set r=Me.Controls("LinkedDAO").Form.Recordset
r.Edit
r!note="VBA child"
r.Update
End Sub
Sub ChildAddViaVba()
Dim r As DAO.Recordset
Set r=Me.Controls("LinkedDAO").Form.Recordset
r.AddNew
r!id=5
r!note="VBA added"
r.Update
End Sub
Sub ChildDeleteViaVba()
Me.Controls("LinkedDAO").Form.Recordset.Delete
End Sub
Sub ChildCloneViaVba()
Dim r As DAO.Recordset
Set r=Me.Controls("LinkedDAO").Form.RecordsetClone
r.MoveFirst
r.AddNew
r!id=8
r!note="VBA clone added"
r.Update
r.Bookmark=r.LastModified
r.Edit
r!note="VBA clone saved"
r.Update
r.Delete
r.Close
End Sub
)VBA";
    AccessFormPreview parent(packet.name,packet.layout,code,db);parent.show();QApplication::processEvents();
    auto* child=dynamic_cast<AccessFormPreview*>(parent.findChild<QWidget*>("access-control-LinkedDAO"));
    auto* selector=parent.findChild<QComboBox*>("access-record-selector");
    assert(child&&child->hasDataSource()&&selector&&selector->currentIndex()==1);
    auto parentRoot=makePreviewFormObject(parent),childRoot=makePreviewFormObject(*child),live=childRoot->member("Recordset",{}).object,clone=childRoot->member("RecordsetClone",{}).object;
    const auto error=[](int expected,const std::function<void()>& operation){int actual=0;try{operation();}catch(const VbaRuntimeError& failure){actual=failure.number;}if(actual!=expected)qWarning("Linked DAO expected %d, got %d",expected,actual);assert(actual==expected);};
    const auto verify=[&](int id,int master,const QString& note) {
        other.prepare("SELECT parent_id,note FROM linked_dao_child WHERE id=?");other.addBindValue(id);
        assert(other.exec()&&other.next()&&other.value(0).toInt()==master&&other.value(1).toString()==note);other.finish();
    };
    live->member("FindFirst",{VbaValue::string("id=1")});clone->member("FindFirst",{VbaValue::string("id=1")});
    assert(live->item("parent_id").asNumber()==1&&childRoot->item("note").asText()=="A1");
    auto masterLive=parentRoot->member("Recordset",{}).object,masterClone=parentRoot->member("RecordsetClone",{}).object;
    masterClone->member("MoveFirst",{});
    const auto verifyMaster=[&](const QString& label){assert(other.exec("SELECT label FROM linked_dao_master WHERE id=1")&&other.next()&&other.value(0).toString()==label);other.finish();};
    live->member("Edit",{});error(2501,[&]{masterLive->member("Edit",{});});live->member("CancelUpdate",{});
    masterLive->member("Edit",{});assert(!masterLive->member("Fields",{VbaValue::string("id")}).object->member("DataUpdatable",{}).truthy());
    error(3164,[&]{masterLive->assignItem("id",VbaValue::longInteger(2));});
    error(2501,[&]{live->member("Edit",{});});
    masterLive->assignItem("label",VbaValue::string("move child"));error(3197,[&]{masterLive->member("Update",{});});
    verifyMaster("first");verify(1,1,"A1");assert(masterLive->item("label").asText()=="move child"&&parentRoot->item("label").asText()=="first");
    // A changed physical child cannot be silently ignored even before the
    // master writes; its independent peer edit remains intact.
    assert(other.exec("UPDATE linked_dao_child SET note='peer changed' WHERE id=2"));other.finish();
    masterLive->assignItem("label",VbaValue::string("master saved"));error(3197,[&]{masterLive->member("Update",{});});verifyMaster("first");verify(2,1,"peer changed");
    assert(other.exec("UPDATE linked_dao_child SET note='A2' WHERE id=2"));other.finish();
    live->member("FindFirst",{VbaValue::string("id=2")});
    const auto childBookmark=live->member("Bookmark",{});masterLive->member("Update",{});verifyMaster("master saved");
    assert(parentRoot->item("label").asText()=="master saved"&&masterClone->item("label").asText()=="master saved");
    assert(live->item("id").asNumber()==2&&live->member("Bookmark",{}).bytes==childBookmark.bytes&&childRoot->item("note").asText()=="A2");verify(1,1,"A1");
    masterLive->member("Edit",{});masterLive->assignItem("label",VbaValue::string("pending again"));
    childRoot->objectMember("note",{}).object->assign("Value",VbaValue::string("child draft"));
    error(2501,[&]{masterLive->member("Update",{});});verifyMaster("master saved");verify(2,1,"A2");
    masterLive->member("CancelUpdate",{});assert(childRoot->item("note").asText()=="child draft");childRoot->member("Undo",{});
    std::vector<VbaValue> parentArguments;assert(parent.executeProcedure("ParentEditViaVba",parentArguments).status==VbaExecutionStatus::Completed);
    verifyMaster("VBA master");assert(live->item("id").asNumber()==2&&childRoot->item("note").asText()=="A2");
    live->member("FindFirst",{VbaValue::string("id=1")});
    parentRoot->objectMember("label",{}).object->assign("Value",VbaValue::string("pending master"));
    error(2501,[&]{live->member("Edit",{});});parentRoot->member("Undo",{});
    live->member("Edit",{});assert(!live->member("Fields",{VbaValue::string("parent_id")}).object->member("DataUpdatable",{}).truthy());
    error(3164,[&]{live->assignItem("parent_id",VbaValue::longInteger(2));});
    live->assignItem("note",VbaValue::string("pending link"));
    selector->setCurrentIndex(2);assert(selector->currentIndex()==1&&live->item("note").asText()=="pending link"&&childRoot->item("note").asText()=="A1");
    assert(!parent.close());verify(1,1,"A1");live->member("Update",{});verify(1,1,"pending link");assert(clone->item("note").asText()=="pending link");
    live->member("Edit",{});live->assignItem("note",VbaValue::string("remove master"));
    error(3251,[&]{live->member("Update",{});});verify(1,1,"pending link");
    assert(other.exec("SELECT count(*) FROM linked_dao_master WHERE id=1")&&other.next()&&other.value(0).toInt()==1);other.finish();
    live->member("CancelUpdate",{});
    std::vector<VbaValue> none;const auto viaVba=parent.executeProcedure("ChildEditViaVba",none);assert(viaVba.status==VbaExecutionStatus::Completed);
    verify(1,1,"VBA child");verify(2,1,"A2");verify(3,2,"B1");
    live->member("AddNew",{});assert(live->item("parent_id").asNumber()==1&&!live->member("Fields",{VbaValue::string("parent_id")}).object->member("DataUpdatable",{}).truthy());
    error(3164,[&]{live->assignItem("parent_id",VbaValue::longInteger(2));});live->assignItem("id",VbaValue::longInteger(4));live->assignItem("note",VbaValue::string("wrong link"));
    error(3251,[&]{live->member("Update",{});});assert(other.exec("SELECT count(*) FROM linked_dao_child WHERE id=4")&&other.next()&&other.value(0).toInt()==0);other.finish();
    assert(live->item("parent_id").asNumber()==1&&childRoot->item("id").asNumber()==1);
    live->assignItem("note",VbaValue::string("linked add"));live->member("Update",{});verify(4,1,"linked add");
    assert(childRoot->item("id").asNumber()==1&&clone->member("RecordCount",{}).asNumber()==3);
    const auto addedViaVba=parent.executeProcedure("ChildAddViaVba",none);assert(addedViaVba.status==VbaExecutionStatus::Completed);
    verify(5,1,"VBA added");assert(childRoot->item("id").asNumber()==1&&clone->member("RecordCount",{}).asNumber()==4);
    live->member("FindFirst",{VbaValue::string("id=2")});error(3197,[&]{live->member("Delete",{});});verify(1,1,"VBA child");verify(2,1,"A2");
    live->member("FindFirst",{VbaValue::string("id=5")});error(3251,[&]{live->member("Delete",{});});verify(5,1,"VBA added");
    assert(other.exec("SELECT count(*) FROM linked_dao_master WHERE id=1")&&other.next()&&other.value(0).toInt()==1);other.finish();
    live->member("FindFirst",{VbaValue::string("id=4")});clone->member("FindFirst",{VbaValue::string("id=4")});
    const auto deletedViaVba=parent.executeProcedure("ChildDeleteViaVba",none);assert(deletedViaVba.status==VbaExecutionStatus::Completed);
    assert(other.exec("SELECT count(*) FROM linked_dao_child WHERE id=4")&&other.next()&&other.value(0).toInt()==0);other.finish();
    error(3167,[&]{live->item("id");});error(3021,[&]{clone->item("id");});assert(live->member("RecordCount",{}).asNumber()==3);
    selector->setCurrentIndex(2);assert(selector->currentIndex()==2&&childRoot->item("note").asText()=="B1");
    live->member("Edit",{});live->assignItem("note",VbaValue::string("missing master"));
    assert(other.exec("DELETE FROM linked_dao_master WHERE id=2"));other.finish();
    error(3420,[&]{live->member("Update",{});});verify(3,2,"B1");live->member("CancelUpdate",{});
    error(3420,[&]{live->member("Edit",{});});assert(other.exec("INSERT INTO linked_dao_master VALUES(2,'second')"));other.finish();
    parentRoot->member("Requery",{});clone->member("Close",{});
    // A persisted master without any children can create its first child.
    selector->setCurrentIndex(3);assert(parentRoot->item("id").asNumber()==3);
    auto emptyClone=childRoot->member("RecordsetClone",{}).object;assert(live->member("RecordCount",{}).asNumber()==0);
    live->member("AddNew",{});assert(live->item("parent_id").asNumber()==3);live->assignItem("id",VbaValue::longInteger(6));live->assignItem("note",VbaValue::string("first child"));
    assert(other.exec("SELECT count(*) FROM linked_dao_child WHERE parent_id=3")&&other.next()&&other.value(0).toInt()==0);other.finish();
    selector->setCurrentIndex(1);assert(parentRoot->item("id").asNumber()==3);
    live->member("Update",{});verify(6,3,"first child");assert(childRoot->item("id").asNumber()==6&&live->member("RecordCount",{}).asNumber()==1);
    assert(live->member("LastModified",{}).bytes==live->member("Bookmark",{}).bytes);emptyClone->member("MoveFirst",{});assert(emptyClone->item("id").asNumber()==6);
    selector->setCurrentIndex(1);assert(parentRoot->item("id").asNumber()==1&&live->member("RecordCount",{}).asNumber()==3);
    selector->setCurrentIndex(3);assert(parentRoot->item("id").asNumber()==3&&live->member("RecordCount",{}).asNumber()==1);
    live->member("MoveFirst",{});assert(childRoot->item("id").asNumber()==6);emptyClone->member("Close",{});
    live->member("Delete",{});assert(other.exec("SELECT count(*) FROM linked_dao_child WHERE parent_id=3")&&other.next()&&other.value(0).toInt()==0);other.finish();
    assert(other.exec("SELECT count(*) FROM linked_dao_master WHERE id=3")&&other.next()&&other.value(0).toInt()==1);other.finish();
    childRoot->member("Requery",{});assert(live->member("RecordCount",{}).asNumber()==0&&live->member("BOF",{}).truthy()&&live->member("EOF",{}).truthy());
    selector->setCurrentIndex(1);assert(live->member("RecordCount",{}).asNumber()==3);
    auto linkedClone=childRoot->member("RecordsetClone",{}).object;
    assert(linkedClone->member("Updatable",{}).truthy()&&!parentRoot->member("RecordsetClone",{}).object->member("Updatable",{}).truthy());
    live->member("FindFirst",{VbaValue::string("id=1")});linkedClone->member("FindFirst",{VbaValue::string("id=2")});
    const auto childMark=live->member("Bookmark",{}),independentMark=linkedClone->member("Bookmark",{});
    linkedClone->member("Edit",{});error(3164,[&]{linkedClone->assignItem("parent_id",VbaValue::longInteger(2));});
    linkedClone->assignItem("note",VbaValue::string("clone A2"));
    parentRoot->objectMember("label",{}).object->assign("Value",VbaValue::string("parent control draft"));
    error(2501,[&]{linkedClone->member("Update",{});});verify(2,1,"A2");parentRoot->member("Undo",{});
    linkedClone->member("Update",{});verify(2,1,"clone A2");
    assert(parentRoot->item("id").asNumber()==1&&live->member("Bookmark",{}).bytes==childMark.bytes&&linkedClone->member("Bookmark",{}).bytes==independentMark.bytes);
    linkedClone->member("AddNew",{});assert(linkedClone->item("parent_id").asNumber()==1);
    error(3164,[&]{linkedClone->assignItem("parent_id",VbaValue::longInteger(2));});
    linkedClone->assignItem("id",VbaValue::longInteger(7));linkedClone->assignItem("note",VbaValue::string("clone child"));linkedClone->member("Update",{});verify(7,1,"clone child");
    assert(linkedClone->member("Bookmark",{}).bytes==independentMark.bytes&&live->member("Bookmark",{}).bytes==childMark.bytes);
    assert(parent.executeProcedure("ChildCloneViaVba",none).status==VbaExecutionStatus::Completed);
    assert(other.exec("SELECT count(*) FROM linked_dao_child WHERE id=8")&&other.next()&&other.value(0).toInt()==0);other.finish();
    linkedClone->member("FindFirst",{VbaValue::string("id=5")});error(3251,[&]{linkedClone->member("Delete",{});});verify(5,1,"VBA added");
    assert(other.exec("SELECT count(*) FROM linked_dao_master WHERE id=1")&&other.next()&&other.value(0).toInt()==1);other.finish();
    linkedClone->member("FindFirst",{VbaValue::string("id=2")});error(3197,[&]{linkedClone->member("Delete",{});});verify(2,1,"clone A2");verify(1,1,"VBA child");
    linkedClone->member("FindFirst",{VbaValue::string("id=7")});linkedClone->member("Delete",{});
    assert(other.exec("SELECT count(*) FROM linked_dao_child WHERE id=7")&&other.next()&&other.value(0).toInt()==0);other.finish();
    assert(live->member("Bookmark",{}).bytes==childMark.bytes);
    // A held independent clone must not write through a new master tuple.
    linkedClone->member("FindFirst",{VbaValue::string("id=2")});linkedClone->member("Edit",{});linkedClone->assignItem("note",VbaValue::string("stale draft"));
    selector->setCurrentIndex(2);assert(parentRoot->item("id").asNumber()==2);
    error(3420,[&]{linkedClone->member("Update",{});});linkedClone->member("CancelUpdate",{});verify(2,1,"clone A2");
    assert(linkedClone->item("note").asText()=="clone A2");linkedClone->member("Close",{});
    auto newClone=childRoot->member("RecordsetClone",{}).object;newClone->member("MoveFirst",{});newClone->member("AddNew",{});
    assert(newClone->item("parent_id").asNumber()==2);newClone->assignItem("id",VbaValue::longInteger(8));newClone->assignItem("note",VbaValue::string("second master clone"));newClone->member("Update",{});verify(8,2,"second master clone");
    assert(childRoot->item("id").asNumber()==3&&parentRoot->item("id").asNumber()==2);newClone->member("Close",{});
    selector->setCurrentIndex(3);assert(parentRoot->item("id").asNumber()==3&&live->member("RecordCount",{}).asNumber()==0);
    auto firstLinkedClone=childRoot->member("RecordsetClone",{}).object;firstLinkedClone->member("AddNew",{});assert(firstLinkedClone->item("parent_id").asNumber()==3);
    firstLinkedClone->assignItem("id",VbaValue::longInteger(9));firstLinkedClone->assignItem("note",VbaValue::string("first independent child"));firstLinkedClone->member("Update",{});verify(9,3,"first independent child");
    assert(childRoot->member("NewRecord",{}).truthy()&&parentRoot->item("id").asNumber()==3);
    childRoot->assign("Bookmark",firstLinkedClone->member("LastModified",{}));assert(childRoot->item("id").asNumber()==9);
    firstLinkedClone->member("Close",{});assert(parent.close());
    // A composite, quoted text master key is checked by exact physical
    // tuple, not by an ambiguous label or partial key.
    assert(sql.exec("CREATE TABLE linked_text_master(k TEXT NOT NULL COLLATE BINARY,n INTEGER NOT NULL,PRIMARY KEY(k,n))"));
    assert(sql.exec("CREATE TABLE linked_text_child(id INTEGER PRIMARY KEY,parent_k TEXT NOT NULL COLLATE BINARY,parent_n INTEGER NOT NULL,note TEXT)"));
    assert(sql.exec("INSERT INTO linked_text_master VALUES('O''Brien',1),('O''Brien',2)"));
    assert(sql.exec("INSERT INTO linked_text_child VALUES(1,'O''Brien',1,'one'),(2,'O''Brien',2,'two')"));
    assert(sql.exec("CREATE TRIGGER linked_text_trigger AFTER UPDATE ON linked_text_child WHEN NEW.note='remove exact master' BEGIN DELETE FROM linked_text_master WHERE k=NEW.parent_k AND n=NEW.parent_n; END"));sql.finish();
    const QJsonObject textChildDef{{"table","linked_text_child"},{"fields",QJsonArray{"id","parent_k","parent_n","note"}},{"form_options",NativeFormOptions{true,true,true,false}.definition()}};
    sql.prepare("INSERT INTO _la_objects VALUES('form','DAO text child',?)");sql.addBindValue(QString::fromUtf8(QJsonDocument(textChildDef).toJson(QJsonDocument::Compact)));assert(sql.exec());sql.finish();
    const QJsonObject textControl{{"type","Subform"},{"name","LinkedText"},{"left",300},{"top",2200},{"width",12000},{"height",7000},{"source_object","DAO text child"},{"link_master_field","k;n"},{"link_child_field","parent_k;parent_n"},{"link_edit_existing",true},{"link_add_new",true},{"link_delete_existing",true}};
    const auto textPacket=nativeStoredForm("DAO text master",QJsonObject{{"table","linked_text_master"},{"fields",QJsonArray{"k","n"}},{"controls",QJsonArray{textControl}},{"form_options",NativeFormOptions{true,false,false,false}.definition()}},db);
    AccessFormPreview textMaster(textPacket.name,textPacket.layout,textPacket.code,db);textMaster.show();QApplication::processEvents();
    auto* textChild=dynamic_cast<AccessFormPreview*>(textMaster.findChild<QWidget*>("access-control-LinkedText"));
    assert(textChild&&textChild->hasDataSource());auto textRoot=makePreviewFormObject(*textChild),textLive=textRoot->member("Recordset",{}).object;
    textLive->member("MoveFirst",{});
    assert(textLive->member("RecordCount",{}).asNumber()==1&&textLive->item("parent_k").asText()=="O'Brien"&&textLive->item("parent_n").asNumber()==1);
    textLive->member("Edit",{});error(3164,[&]{textLive->assignItem("parent_k",VbaValue::string("wrong"));});error(3164,[&]{textLive->assignItem("parent_n",VbaValue::longInteger(2));});
    textLive->assignItem("note",VbaValue::string("remove exact master"));error(3251,[&]{textLive->member("Update",{});});
    assert(other.exec("SELECT count(*) FROM linked_text_master")&&other.next()&&other.value(0).toInt()==2);other.finish();
    textLive->assignItem("note",VbaValue::string("text tuple saved"));textLive->member("Update",{});
    assert(other.exec("SELECT parent_k,parent_n,note FROM linked_text_child ORDER BY id")&&other.next()&&other.value(0).toString()=="O'Brien"&&other.value(1).toInt()==1&&other.value(2).toString()=="text tuple saved"&&other.next()&&other.value(1).toInt()==2&&other.value(2).toString()=="two");other.finish();
    textLive->member("AddNew",{});assert(textLive->item("parent_k").asText()=="O'Brien"&&textLive->item("parent_n").asNumber()==1);
    error(3164,[&]{textLive->assignItem("parent_n",VbaValue::longInteger(2));});
    textLive->assignItem("id",VbaValue::longInteger(3));textLive->assignItem("note",VbaValue::string("composite add"));textLive->member("Update",{});
    assert(other.exec("SELECT parent_k,parent_n,note FROM linked_text_child WHERE id=3")&&other.next()&&other.value(0).toString()=="O'Brien"&&other.value(1).toInt()==1&&other.value(2).toString()=="composite add");other.finish();
    textLive->assign("Bookmark",textLive->member("LastModified",{}));textLive->member("Delete",{});
    assert(other.exec("SELECT count(*) FROM linked_text_child WHERE id=3")&&other.next()&&other.value(0).toInt()==0);other.finish();
    assert(other.exec("SELECT count(*) FROM linked_text_master")&&other.next()&&other.value(0).toInt()==2);other.finish();
    assert(other.exec("SELECT note FROM linked_text_child WHERE id=2")&&other.next()&&other.value(0).toString()=="two");other.finish();
    textLive->member("MoveFirst",{});auto textClone=textRoot->member("RecordsetClone",{}).object;textClone->member("MoveFirst",{});
    textClone->member("AddNew",{});assert(textClone->item("parent_k").asText()=="O'Brien"&&textClone->item("parent_n").asNumber()==1);
    error(3164,[&]{textClone->assignItem("parent_k",VbaValue::string("wrong"));});
    textClone->assignItem("id",VbaValue::longInteger(4));textClone->assignItem("note",VbaValue::string("composite clone"));textClone->member("Update",{});
    textClone->assign("Bookmark",textClone->member("LastModified",{}));assert(textClone->item("id").asNumber()==4&&textLive->item("id").asNumber()==1);
    assert(other.exec("SELECT parent_k,parent_n,note FROM linked_text_child WHERE id=4")&&other.next()&&other.value(0).toString()=="O'Brien"&&other.value(1).toInt()==1&&other.value(2).toString()=="composite clone");other.finish();
    textClone->member("Delete",{});assert(textLive->item("id").asNumber()==1);
    assert(other.exec("SELECT (SELECT count(*) FROM linked_text_child WHERE id=4),(SELECT note FROM linked_text_child WHERE id=2)")&&other.next()&&other.value(0).toInt()==0&&other.value(1).toString()=="two");other.finish();
    textClone->member("Close",{});assert(textMaster.close());peer.close();db.close();
}

static void testNativeReadonlyLinkedMasterDaoEdit() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("readonly-linked-master.sqlite");
    auto db=QSqlDatabase::addDatabase("QSQLITE","readonly-linked-master");db.setDatabaseName(path);assert(db.open());
    auto peer=QSqlDatabase::addDatabase("QSQLITE","readonly-linked-peer");peer.setDatabaseName(path);assert(peer.open());installJetSqlFunctions(peer);
    QSqlQuery sql(db),other(peer);
    assert(sql.exec("CREATE TABLE readonly_master(id INTEGER PRIMARY KEY,category TEXT NOT NULL,label TEXT)"));
    assert(sql.exec("CREATE TABLE readonly_child(k TEXT NOT NULL,n INTEGER NOT NULL,parent_code TEXT NOT NULL,note TEXT,PRIMARY KEY(k,n))"));
    assert(sql.exec("INSERT INTO readonly_master VALUES(1,'O''Brien','first'),(2,'other','second'),(3,'none','empty')"));
    assert(sql.exec("INSERT INTO readonly_child VALUES('a:1',1,'O''Brien','A1'),('a:1',2,'O''Brien','A2'),('a:1',3,'other','B1')"));
    assert(sql.exec("CREATE TRIGGER readonly_master_key_move AFTER UPDATE ON readonly_master WHEN NEW.label='move link' BEGIN UPDATE readonly_master SET category='other' WHERE id=NEW.id; END"));
    assert(sql.exec("CREATE TRIGGER readonly_master_child_move AFTER UPDATE ON readonly_master WHEN NEW.label='move readonly child' BEGIN UPDATE readonly_child SET parent_code='other' WHERE k='a:1' AND n=2; END"));
    assert(sql.exec("CREATE TRIGGER readonly_master_insert_move AFTER INSERT ON readonly_master WHEN NEW.label='insert moves child' BEGIN UPDATE readonly_child SET parent_code='other' WHERE k='a:1' AND n=2; END"));
    assert(sql.exec("CREATE TRIGGER readonly_master_delete_insert AFTER DELETE ON readonly_master WHEN OLD.label='delete creates child' BEGIN INSERT INTO readonly_child VALUES('unexpected',9,OLD.category,'unexpected orphan'); END"));
    assert(sql.exec("CREATE TABLE _la_objects(kind TEXT,name TEXT,definition TEXT,PRIMARY KEY(kind,name))"));sql.finish();
    const QJsonObject childDef{{"table","readonly_child"},{"fields",QJsonArray{"k","n","parent_code","note"}}};
    sql.prepare("INSERT INTO _la_objects VALUES('form','Readonly child',?)");sql.addBindValue(QString::fromUtf8(QJsonDocument(childDef).toJson(QJsonDocument::Compact)));assert(sql.exec());sql.finish();
    const QJsonObject linked{{"type","Subform"},{"name","ReadonlyLinked"},{"left",300},{"top",2200},{"width",12000},{"height",7000},{"source_object","Readonly child"},{"link_master_field","category"},{"link_child_field","parent_code"}};
    const auto packet=nativeStoredForm("Readonly master form",QJsonObject{{"table","readonly_master"},{"fields",QJsonArray{"id","category","label"}},{"controls",QJsonArray{linked}}},db);
    const QByteArray code=R"VBA(Sub AddMasterViaVba()
Dim r As DAO.Recordset
Set r=Me.Recordset
r.AddNew
r!id=5
r!category="vba"
r!label="VBA master added"
r.Update
End Sub
Sub DeleteMasterViaVba()
Me.Recordset.Delete
End Sub
)VBA";
    AccessFormPreview parent(packet.name,packet.layout,code,db);parent.show();QApplication::processEvents();
    auto* child=dynamic_cast<AccessFormPreview*>(parent.findChild<QWidget*>("access-control-ReadonlyLinked"));auto* select=parent.findChild<QComboBox*>("access-record-selector");
    assert(child&&child->hasDataSource()&&select&&select->currentIndex()==1);
    auto parentRoot=makePreviewFormObject(parent),master=parentRoot->member("Recordset",{}).object,childRoot=makePreviewFormObject(*child),live=childRoot->member("Recordset",{}).object;
    const auto error=[](int expected,const std::function<void()>& operation){int actual=0;std::string message;try{operation();}catch(const VbaRuntimeError& failure){actual=failure.number;message=failure.what();}if(actual!=expected)std::cerr<<"Readonly linked expected "<<expected<<" got "<<actual<<" "<<message<<std::endl;assert(actual==expected);};
    const auto verify=[&](const QString& name){assert(other.exec("SELECT category,label FROM readonly_master WHERE id=1")&&other.next()&&other.value(0).toString()=="O'Brien"&&other.value(1).toString()==name);other.finish();};
    live->member("FindFirst",{VbaValue::string("n=2")});assert(live->item("note").asText()=="A2"&&live->member("RecordCount",{}).asNumber()==2);
    const auto bookmark=live->member("Bookmark",{});error(3251,[&]{live->member("Edit",{});});
    master->member("Edit",{});assert(!master->member("Fields",{VbaValue::string("category")}).object->member("DataUpdatable",{}).truthy());
    error(3164,[&]{master->assignItem("category",VbaValue::string("other"));});
    master->assignItem("label",VbaValue::string("move link"));error(3251,[&]{master->member("Update",{});});verify("first");
    master->assignItem("label",VbaValue::string("move readonly child"));error(3197,[&]{master->member("Update",{});});verify("first");
    assert(other.exec("SELECT parent_code FROM readonly_child WHERE n=2")&&other.next()&&other.value(0).toString()=="O'Brien");other.finish();
    assert(other.exec("UPDATE readonly_child SET note='peer changed' WHERE n=1"));other.finish();
    master->assignItem("label",VbaValue::string("readonly saved"));error(3197,[&]{master->member("Update",{});});verify("first");
    assert(other.exec("SELECT note FROM readonly_child WHERE n=1")&&other.next()&&other.value(0).toString()=="peer changed");other.finish();
    assert(other.exec("UPDATE readonly_child SET note='A1' WHERE n=1"));other.finish();
    master->member("Update",{});verify("readonly saved");
    assert(parentRoot->item("label").asText()=="readonly saved"&&live->item("n").asNumber()==2&&live->member("Bookmark",{}).bytes==bookmark.bytes&&childRoot->item("note").asText()=="A2");
    select->setCurrentIndex(3);QApplication::processEvents();master=parentRoot->member("Recordset",{}).object;live=childRoot->member("Recordset",{}).object;
    assert(master->item("id").asNumber()==3&&live->member("RecordCount",{}).asNumber()==0);
    master->member("Edit",{});master->assignItem("label",VbaValue::string("empty parent saved"));master->member("Update",{});
    assert(other.exec("SELECT label FROM readonly_master WHERE id=3")&&other.next()&&other.value(0).toString()=="empty parent saved");other.finish();
    assert(live->member("RecordCount",{}).asNumber()==0);
    // Appending a master preserves the presently selected master and its
    // children. A trigger must not transfer the old child rowset as a
    // side effect of the new master insertion.
    select->setCurrentIndex(1);QApplication::processEvents();master=parentRoot->member("Recordset",{}).object;live=childRoot->member("Recordset",{}).object;
    live->member("FindFirst",{VbaValue::string("n=2")});const auto beforeAddChild=live->member("Bookmark",{});
    master->member("AddNew",{});master->assignItem("id",VbaValue::longInteger(4));master->assignItem("category",VbaValue::string("new"));master->assignItem("label",VbaValue::string("insert moves child"));
    error(3197,[&]{master->member("Update",{});});
    assert(other.exec("SELECT (SELECT count(*) FROM readonly_master WHERE id=4),(SELECT count(*) FROM readonly_child WHERE n=2 AND parent_code='O''Brien')")&&other.next()&&other.value(0).toInt()==0&&other.value(1).toInt()==1);other.finish();
    assert(parentRoot->item("id").asNumber()==1&&live->item("n").asNumber()==2);
    master->assignItem("label",VbaValue::string("new master saved"));master->member("Update",{});
    assert(parentRoot->item("id").asNumber()==1&&master->member("RecordCount",{}).asNumber()==4&&live->member("Bookmark",{}).bytes==beforeAddChild.bytes&&live->item("n").asNumber()==2);
    const auto newBookmark=master->member("LastModified",{});
    std::vector<VbaValue> args;assert(parent.executeProcedure("AddMasterViaVba",args).status==VbaExecutionStatus::Completed);
    assert(parentRoot->item("id").asNumber()==1&&master->member("RecordCount",{}).asNumber()==5&&live->item("n").asNumber()==2);
    master->assign("Bookmark",newBookmark);live=childRoot->member("Recordset",{}).object;
    assert(parentRoot->item("id").asNumber()==4&&live->member("RecordCount",{}).asNumber()==0);
    // Deletion of an empty linked master is a single guarded operation.
    // A trigger cannot introduce an invisible orphan under the deleted key.
    master->member("Edit",{});master->assignItem("label",VbaValue::string("delete creates child"));master->member("Update",{});
    error(3197,[&]{master->member("Delete",{});});
    assert(other.exec("SELECT (SELECT count(*) FROM readonly_master WHERE id=4),(SELECT count(*) FROM readonly_child WHERE k='unexpected')")&&other.next()&&other.value(0).toInt()==1&&other.value(1).toInt()==0);other.finish();
    assert(master->item("id").asNumber()==4&&live->member("RecordCount",{}).asNumber()==0);
    master->member("Edit",{});master->assignItem("label",VbaValue::string("delete safely"));master->member("Update",{});
    const auto deleted=parent.executeProcedure("DeleteMasterViaVba",args);assert(deleted.status==VbaExecutionStatus::Completed);
    assert(other.exec("SELECT (SELECT count(*) FROM readonly_master WHERE id=4),(SELECT count(*) FROM readonly_child)")&&other.next()&&other.value(0).toInt()==0&&other.value(1).toInt()==3);other.finish();
    error(3167,[&]{master->item("id");});assert(master->member("RecordCount",{}).asNumber()==4);
    master->member("MoveFirst",{});assert(parentRoot->item("id").asNumber()==1);live=childRoot->member("Recordset",{}).object;assert(live->member("RecordCount",{}).asNumber()==2);
    error(3251,[&]{master->member("Delete",{});});verify("readonly saved");
    assert(other.exec("SELECT label FROM readonly_master WHERE id=5")&&other.next()&&other.value(0).toString()=="VBA master added");other.finish();
    // A displayed empty child does not prove that every inbound relation
    // is empty. A genuine enforced cascade to an undisplayed table must
    // be rejected instead of silently deleting the dependent.
    assert(sql.exec("PRAGMA foreign_keys=ON"));assert(sql.exec("PRAGMA foreign_keys")&&sql.next()&&sql.value(0).toInt()==1);sql.finish();
    assert(sql.exec("CREATE TABLE hidden_dependent(id INTEGER PRIMARY KEY,parent_id INTEGER REFERENCES readonly_master(id) ON DELETE CASCADE)"));
    assert(sql.exec("INSERT INTO hidden_dependent VALUES(1,3)"));sql.finish();
    // Schema changes require a fresh form observation, not bypassing
    // the existing schema-generation guard.
    parentRoot->member("Requery",{});master=parentRoot->member("Recordset",{}).object;
    master->member("FindFirst",{VbaValue::string("id=3")});live=childRoot->member("Recordset",{}).object;
    assert(master->item("id").asNumber()==3&&live->member("RecordCount",{}).asNumber()==0);
    error(3251,[&]{master->member("Delete",{});});
    assert(other.exec("SELECT (SELECT count(*) FROM readonly_master WHERE id=3),(SELECT count(*) FROM hidden_dependent WHERE parent_id=3)")&&other.next()&&other.value(0).toInt()==1&&other.value(1).toInt()==1);other.finish();
    assert(master->item("id").asNumber()==3&&live->member("RecordCount",{}).asNumber()==0);
    assert(parent.close());peer.close();db.close();
}

static void testNativeLinkedMasterCascadeDelete() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("cascade-linked-master.sqlite");
    auto db=QSqlDatabase::addDatabase("QSQLITE","cascade-linked-master");db.setDatabaseName(path);assert(db.open());
    auto peer=QSqlDatabase::addDatabase("QSQLITE","cascade-linked-peer");peer.setDatabaseName(path);assert(peer.open());installJetSqlFunctions(peer);
    QSqlQuery sql(db),other(peer);
    assert(sql.exec("PRAGMA foreign_keys=ON"));assert(sql.exec("PRAGMA foreign_keys")&&sql.next()&&sql.value(0).toInt()==1);sql.finish();
    assert(sql.exec("CREATE TABLE cascade_master(id INTEGER PRIMARY KEY NOT NULL,code TEXT NOT NULL,label TEXT,UNIQUE(id,code))"));
    assert(sql.exec("CREATE TABLE cascade_child(id INTEGER PRIMARY KEY,parent_id INTEGER NOT NULL REFERENCES cascade_master(id) ON DELETE CASCADE,note TEXT)"));
    assert(sql.exec("CREATE TABLE cascade_readonly(k TEXT NOT NULL,n INTEGER NOT NULL,parent_id INTEGER NOT NULL,parent_code TEXT NOT NULL,payload BLOB,PRIMARY KEY(k,n),FOREIGN KEY(parent_id,parent_code) REFERENCES cascade_master(id,code) ON DELETE CASCADE)"));
    assert(sql.exec("INSERT INTO cascade_master VALUES(1,'O''Brien','first'),(2,'other','second'),(3,'empty','third')"));
    assert(sql.exec("INSERT INTO cascade_child VALUES(11,1,'bad cascade'),(12,1,'A2'),(21,2,'B1')"));
    assert(sql.exec("INSERT INTO cascade_readonly VALUES('a:1',1,1,'O''Brien',x'0102'),('a:1',2,1,'O''Brien',x'0304'),('b',1,2,'other',x'05ff')"));
    assert(sql.exec("CREATE TRIGGER cascade_changes_outside AFTER DELETE ON cascade_child WHEN OLD.note='bad cascade' BEGIN UPDATE cascade_child SET note='changed by cascade' WHERE id=21; END"));
    assert(sql.exec("CREATE TABLE _la_objects(kind TEXT,name TEXT,definition TEXT,PRIMARY KEY(kind,name))"));sql.finish();
    const auto addForm=[&](const QString& name,const QJsonObject& body){
        sql.prepare("INSERT INTO _la_objects VALUES('form',?,?)");sql.addBindValue(name);sql.addBindValue(QString::fromUtf8(QJsonDocument(body).toJson(QJsonDocument::Compact)));assert(sql.exec());sql.finish();
    };
    addForm("Cascade child",QJsonObject{{"table","cascade_child"},{"fields",QJsonArray{"id","parent_id","note"}},{"form_options",NativeFormOptions{true,true,true,false}.definition()}});
    addForm("Cascade readonly",QJsonObject{{"table","cascade_readonly"},{"fields",QJsonArray{"k","n","parent_id","parent_code"}}});
    const QJsonObject writable{{"type","Subform"},{"name","CascadeWritable"},{"left",300},{"top",2200},{"width",7600},{"height",7000},{"source_object","Cascade child"},{"link_master_field","id"},{"link_child_field","parent_id"},{"link_edit_existing",true},{"link_add_new",true},{"link_delete_existing",true}};
    const QJsonObject readonly{{"type","Subform"},{"name","CascadeReadonly"},{"left",8200},{"top",2200},{"width",7600},{"height",7000},{"source_object","Cascade readonly"},{"link_master_field","id;code"},{"link_child_field","parent_id;parent_code"}};
    const auto packet=nativeStoredForm("Cascade master form",QJsonObject{{"table","cascade_master"},{"fields",QJsonArray{"id","code","label"}},{"controls",QJsonArray{writable,readonly}},{"form_options",NativeFormOptions{true,true,true,false}.definition()}},db);
    const auto code=R"VBA(Sub DeleteCascadeViaVba()
Me.Recordset.Delete
End Sub
)VBA";
    AccessFormPreview parent(packet.name,packet.layout,code,db);parent.show();QApplication::processEvents();
    auto* a=dynamic_cast<AccessFormPreview*>(parent.findChild<QWidget*>("access-control-CascadeWritable"));
    auto* b=dynamic_cast<AccessFormPreview*>(parent.findChild<QWidget*>("access-control-CascadeReadonly"));
    assert(parent.hasDataSource()&&a&&a->hasDataSource()&&b&&b->hasDataSource());
    auto parentRoot=makePreviewFormObject(parent),aroot=makePreviewFormObject(*a),broot=makePreviewFormObject(*b);
    auto master=parentRoot->member("Recordset",{}).object,child=aroot->member("Recordset",{}).object,ro=broot->member("Recordset",{}).object;
    const auto error=[](int expected,const std::function<void()>& operation){int actual=0;try{operation();}catch(const VbaRuntimeError& failure){actual=failure.number;qWarning("Cascade expected %d got %d: %s",expected,actual,failure.what());}assert(actual==expected);};
    assert(master->item("id").asNumber()==1&&child->member("RecordCount",{}).asNumber()==2&&ro->member("RecordCount",{}).asNumber()==2);
    child->member("FindFirst",{VbaValue::string("id=11")});ro->member("FindFirst",{VbaValue::string("n=2")});
    const auto childBookmark=child->member("Bookmark",{}),roBookmark=ro->member("Bookmark",{});
    const auto verify=[&](int masterCount,int childCount,int roCount){
        assert(other.exec("SELECT (SELECT count(*) FROM cascade_master WHERE id=1),(SELECT count(*) FROM cascade_child WHERE parent_id=1),(SELECT count(*) FROM cascade_readonly WHERE parent_id=1),(SELECT note FROM cascade_child WHERE id=21),(SELECT hex(payload) FROM cascade_readonly WHERE parent_id=2)")&&other.next());
        assert(other.value(0).toInt()==masterCount&&other.value(1).toInt()==childCount&&other.value(2).toInt()==roCount&&other.value(3).toString()=="B1"&&other.value(4).toString()=="05FF");other.finish();
    };
    assert(sql.exec("PRAGMA foreign_keys=OFF"));assert(sql.exec("PRAGMA foreign_keys")&&sql.next()&&sql.value(0).toInt()==0);sql.finish();
    error(3251,[&]{master->member("Delete",{});});verify(1,2,2);
    assert(sql.exec("PRAGMA foreign_keys=ON"));assert(sql.exec("PRAGMA foreign_keys")&&sql.next()&&sql.value(0).toInt()==1);sql.finish();
    error(3197,[&]{master->member("Delete",{});});verify(1,2,2);
    assert(master->item("id").asNumber()==1&&child->member("Bookmark",{}).bytes==childBookmark.bytes&&ro->member("Bookmark",{}).bytes==roBookmark.bytes);
    child->member("Edit",{});child->assignItem("note",VbaValue::string("safe cascade"));child->member("Update",{});
    std::vector<VbaValue> args;assert(parent.executeProcedure("DeleteCascadeViaVba",args).status==VbaExecutionStatus::Completed);
    verify(0,0,0);error(3167,[&]{master->item("id");});assert(master->member("RecordCount",{}).asNumber()==2);
    master->member("MoveFirst",{});child=aroot->member("Recordset",{}).object;ro=broot->member("Recordset",{}).object;
    assert(master->item("id").asNumber()==2&&child->member("RecordCount",{}).asNumber()==1&&child->item("id").asNumber()==21&&ro->member("RecordCount",{}).asNumber()==1);
    // A real deeper cascade is not covered by the flat observations.
    assert(sql.exec("CREATE TABLE cascade_grandchild(id INTEGER PRIMARY KEY,child_id INTEGER REFERENCES cascade_child(id) ON DELETE CASCADE)"));
    assert(sql.exec("INSERT INTO cascade_grandchild VALUES(100,21)"));sql.finish();
    parentRoot->member("Requery",{});master=parentRoot->member("Recordset",{}).object;master->member("FindFirst",{VbaValue::string("id=2")});
    error(3251,[&]{master->member("Delete",{});});
    assert(other.exec("SELECT (SELECT count(*) FROM cascade_master WHERE id=2),(SELECT count(*) FROM cascade_child WHERE id=21),(SELECT count(*) FROM cascade_grandchild WHERE id=100)")&&other.next()&&other.value(0).toInt()==1&&other.value(1).toInt()==1&&other.value(2).toInt()==1);other.finish();
    assert(master->item("id").asNumber()==2&&parent.close());peer.close();db.close();
}

static void testNativeLinkedDaoFirstMaster() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("first-linked-master.sqlite");
    auto db=QSqlDatabase::addDatabase("QSQLITE","first-linked-master");db.setDatabaseName(path);assert(db.open());QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE first_master(id INTEGER PRIMARY KEY,label TEXT)"));
    assert(sql.exec("CREATE TABLE first_child(id INTEGER PRIMARY KEY,parent_id INTEGER NOT NULL,note TEXT)"));
    assert(sql.exec("INSERT INTO first_child VALUES(99,999,'foreign row')"));
    assert(sql.exec("CREATE TABLE _la_objects(kind TEXT,name TEXT,definition TEXT,PRIMARY KEY(kind,name))"));sql.finish();
    const QJsonObject childDef{{"table","first_child"},{"fields",QJsonArray{"id","parent_id","note"}},{"form_options",NativeFormOptions{true,true,true,false}.definition()}};
    sql.prepare("INSERT INTO _la_objects VALUES('form','First child',?)");sql.addBindValue(QString::fromUtf8(QJsonDocument(childDef).toJson(QJsonDocument::Compact)));assert(sql.exec());sql.finish();
    const QJsonObject linked{{"type","Subform"},{"name","FirstLinked"},{"left",300},{"top",2200},{"width",12000},{"height",7000},{"source_object","First child"},{"link_master_field","id"},{"link_child_field","parent_id"},{"link_edit_existing",true},{"link_add_new",true},{"link_delete_existing",true}};
    const auto packet=nativeStoredForm("First master form",QJsonObject{{"table","first_master"},{"fields",QJsonArray{"id","label"}},{"controls",QJsonArray{linked}}},db);
    AccessFormPreview parent(packet.name,packet.layout,packet.code,db);parent.show();QApplication::processEvents();
    auto* child=dynamic_cast<AccessFormPreview*>(parent.findChild<QWidget*>("access-control-FirstLinked"));assert(parent.hasDataSource()&&child&&child->hasDataSource());
    auto parentRoot=makePreviewFormObject(parent),master=parentRoot->member("Recordset",{}).object,childRoot=makePreviewFormObject(*child),live=childRoot->member("Recordset",{}).object;
    assert(master->member("RecordCount",{}).asNumber()==0&&live->member("RecordCount",{}).asNumber()==0);
    int rejected=0;try{live->member("AddNew",{});}catch(const VbaRuntimeError& error){rejected=error.number;}assert(rejected==3251);
    master->member("AddNew",{});master->assignItem("id",VbaValue::longInteger(10));master->assignItem("label",VbaValue::string("first master"));
    assert(live->member("RecordCount",{}).asNumber()==0&&sql.exec("SELECT count(*) FROM first_master")&&sql.next()&&sql.value(0).toInt()==0);sql.finish();
    master->member("Update",{});assert(master->member("RecordCount",{}).asNumber()==1&&parentRoot->item("id").asNumber()==10);
    live=childRoot->member("Recordset",{}).object;assert(live->member("RecordCount",{}).asNumber()==0);
    live->member("AddNew",{});assert(live->item("parent_id").asNumber()==10);live->assignItem("id",VbaValue::longInteger(1));live->assignItem("note",VbaValue::string("first linked row"));live->member("Update",{});
    assert(childRoot->item("id").asNumber()==1&&sql.exec("SELECT parent_id,note FROM first_child ORDER BY id")&&sql.next()&&sql.value(0).toInt()==10&&sql.value(1).toString()=="first linked row"&&sql.next()&&sql.value(0).toInt()==999&&sql.value(1).toString()=="foreign row"&&!sql.next());sql.finish();assert(parent.close());db.close();
}

static void testNativeLiveRecordsetDelete() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("live-delete.sqlite");
    auto db=QSqlDatabase::addDatabase("QSQLITE","direct-form-delete");db.setDatabaseName(path);assert(db.open());
    auto peer=QSqlDatabase::addDatabase("QSQLITE","direct-form-delete-peer");peer.setDatabaseName(path);assert(peer.open());
    QSqlQuery sql(db),other(peer);
    assert(sql.exec("PRAGMA foreign_keys=ON"));
    assert(sql.exec("CREATE TABLE delete_rows(id INTEGER PRIMARY KEY,qty INTEGER)"));assert(sql.exec("INSERT INTO delete_rows VALUES(1,10),(2,20),(3,30),(4,40)"));
    assert(sql.exec("CREATE TABLE delete_children(id INTEGER PRIMARY KEY,parent INTEGER REFERENCES delete_rows(id))"));assert(sql.exec("INSERT INTO delete_children VALUES(1,1)"));
    assert(sql.exec("CREATE TRIGGER replace_deleted AFTER DELETE ON delete_rows WHEN OLD.id=4 BEGIN INSERT INTO delete_rows VALUES(4,99); END"));
    assert(sql.exec("CREATE TABLE delete_events(event TEXT,id INTEGER)"));sql.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="delete_rows"
OrderBy ="id ASC"
OrderByOn =-1
AllowEdits =-1
AllowAdditions =0
AllowDeletions =-1
OnCurrent ="[Event Procedure]"
OnDelete ="[Event Procedure]"
BeforeDelConfirm ="[Event Procedure]"
AfterDelConfirm ="[Event Procedure]"
Begin Section
Begin TextBox
Name ="id"
ControlSource ="id"
Width =1600
Height =300
End
Begin TextBox
Name ="qty"
ControlSource ="qty"
Top =400
Width =1600
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub Form_Current()
CurrentDb.Execute "INSERT INTO delete_events VALUES('current'," & CLng(Me.id) & ")"
End Sub
Sub Form_Delete(Cancel As Integer)
CurrentDb.Execute "INSERT INTO delete_events VALUES('delete',0)"
End Sub
Sub Form_BeforeDelConfirm(Cancel As Integer, Response As Integer)
CurrentDb.Execute "INSERT INTO delete_events VALUES('beforeconfirm',0)"
End Sub
Sub Form_AfterDelConfirm(Status As Integer)
CurrentDb.Execute "INSERT INTO delete_events VALUES('afterconfirm',0)"
End Sub
Sub DeleteOne()
Me.Recordset.Delete
End Sub
)VBA";
    AccessFormPreview form("direct DAO form delete",source,code,db);form.show();QApplication::processEvents();
    auto root=makePreviewFormObject(form),live=root->member("Recordset",{}).object,hold=root->member("RecordsetClone",{}).object,removed=root->member("RecordsetClone",{}).object;
    auto* selector=form.findChild<QComboBox*>("access-record-selector");auto* qty=form.findChild<QLineEdit*>("access-control-qty");auto* status=form.findChild<QLabel*>("access-record-status");assert(selector&&qty&&status);
    const auto expect=[](int code,const std::function<void()>& operation){int actual=0;try{operation();}catch(const VbaRuntimeError& error){actual=error.number;}if(actual!=code)qWarning("Direct Delete expected %d, observed %d",code,actual);assert(actual==code);};
    const auto count=[&](int n){assert(other.exec("SELECT count(*) FROM delete_rows")&&other.next()&&other.value(0).toInt()==n);other.finish();};
    assert(form.hasDataSource()&&root->item("id").asNumber()==1);live->member("MoveLast",{});
    expect(3197,[&]{live->member("Delete",{});});count(4);assert(root->item("id").asNumber()==4&&root->item("qty").asNumber()==40);
    assert(other.exec("SELECT qty FROM delete_rows WHERE id=4")&&other.next()&&other.value(0).toInt()==40);other.finish();
    // Drop the replacement trigger before testing the ordinary path, then
    // use an actual Requery to establish the refreshed source schema.
    assert(sql.exec("DROP TRIGGER replace_deleted"));sql.finish();root->member("Requery",{});
    hold=root->member("RecordsetClone",{}).object;removed=root->member("RecordsetClone",{}).object;
    live->member("MoveFirst",{});live->member("MoveNext",{});assert(root->item("id").asNumber()==2);
    removed->member("MoveFirst",{});removed->member("MoveNext",{});const auto removedBookmark=removed->member("Bookmark",{});
    hold->member("MoveFirst",{});hold->member("Move",{VbaValue::longInteger(2)});const auto survivingBookmark=hold->member("Bookmark",{});assert(hold->item("id").asNumber()==3);
    root->objectMember("qty",{}).object->assign("Value",VbaValue::longInteger(21));expect(2501,[&]{live->member("Delete",{});});assert(form.hasUnsavedChanges());root->member("Undo",{});
    live->member("Edit",{});expect(2501,[&]{live->member("Delete",{});});live->member("CancelUpdate",{});
    assert(other.exec("UPDATE delete_rows SET qty=22 WHERE id=2"));other.finish();expect(3197,[&]{live->member("Delete",{});});count(4);assert(root->item("qty").asNumber()==20);
    live->member("Move",{VbaValue::longInteger(0)});assert(root->item("qty").asNumber()==22);
    assert(sql.exec("DELETE FROM delete_events"));sql.finish();
    std::vector<VbaValue> none;const auto actual=form.executeProcedure("DeleteOne",none);assert(actual.status==VbaExecutionStatus::Completed);
    count(3);assert(live->member("RecordCount",{}).asNumber()==3&&!live->member("BOF",{}).truthy()&&!live->member("EOF",{}).truthy());
    assert(selector->currentIndex()==-1&&qty->isReadOnly()&&status->text().contains("gelöscht")&&!form.hasUnsavedChanges());
    expect(3167,[&]{live->item("qty");});expect(3167,[&]{live->member("Bookmark",{});});expect(3167,[&]{live->member("Move",{VbaValue::longInteger(0)});});
    expect(3167,[&]{root->item("qty");});expect(2448,[&]{root->objectMember("qty",{}).object->assign("Value",VbaValue::longInteger(99));});
    expect(3159,[&]{live->assign("Bookmark",removedBookmark);});
    assert(hold->item("id").asNumber()==3&&hold->member("Bookmark",{}).bytes==survivingBookmark.bytes);
    assert(removed->member("RecordCount",{}).asNumber()==3);expect(3021,[&]{removed->item("id");});
    assert(sql.exec("SELECT count(*) FROM delete_events")&&sql.next()&&sql.value(0).toInt()==0);sql.finish();
    live->member("MoveNext",{});assert(root->item("id").asNumber()==3&& !qty->isReadOnly());
    assert(sql.exec("SELECT count(*) FROM delete_events WHERE event='current' AND id=3")&&sql.next()&&sql.value(0).toInt()==1);sql.finish();
    live->member("Delete",{});live->member("Move",{VbaValue::longInteger(-1)});assert(root->item("id").asNumber()==1);count(2);
    expect(3200,[&]{live->member("Delete",{});});count(2);assert(root->item("id").asNumber()==1);
    // Outer transactions are explicitly refused, not committed by a form savepoint.
    hold->member("Close",{});hold.reset();removed->member("Close",{});removed.reset();
    auto workspace=makeDaoEngine(db);workspace->member("BeginTrans",{});expect(3251,[&]{live->member("Delete",{});});count(2);workspace->member("Rollback",{});root->member("Requery",{});
    assert(sql.exec("DELETE FROM delete_children"));sql.finish();live->member("MoveFirst",{});live->member("Delete",{});live->member("MoveNext",{});assert(root->item("id").asNumber()==4);
    live->member("Delete",{});count(0);
    assert(live->member("RecordCount",{}).asNumber()==0&&!live->member("BOF",{}).truthy()&&!live->member("EOF",{}).truthy());
    expect(2105,[&]{live->member("MoveNext",{});});root->member("Requery",{});
    assert(root->member("Recordset",{}).object->member("BOF",{}).truthy()&&root->member("Recordset",{}).object->member("EOF",{}).truthy());
    assert(sql.exec("SELECT count(*) FROM delete_events WHERE event IN ('delete','beforeconfirm','afterconfirm')")&&sql.next()&&sql.value(0).toInt()==0);sql.finish();
    assert(form.close());
    // A replacement may reuse the logical key at a different hidden rowid.
    // The checked physical deletion must roll back this trigger as well.
    assert(sql.exec("CREATE TABLE delete_keys(keytext TEXT PRIMARY KEY,qty INTEGER)"));
    assert(sql.exec("INSERT INTO delete_keys(rowid,keytext,qty) VALUES(10,'A',10),(20,'B',20)"));
    assert(sql.exec("CREATE TRIGGER replace_logical AFTER DELETE ON delete_keys WHEN OLD.keytext='A' BEGIN INSERT INTO delete_keys(rowid,keytext,qty) VALUES(99,'A',99); END"));sql.finish();
    const QByteArray keyLayout=R"FORM(Begin Form
RecordSource ="delete_keys"
OrderBy ="keytext ASC"
OrderByOn =-1
Begin Section
Begin TextBox
Name ="keytext"
ControlSource ="keytext"
Width =1600
Height =300
End
Begin TextBox
Name ="qty"
ControlSource ="qty"
Top =400
Width =1600
Height =300
End
End
End
)FORM";
    AccessFormPreview keyed("logical rekey delete",keyLayout,{},db);keyed.show();QApplication::processEvents();auto keyedRoot=makePreviewFormObject(keyed);
    assert(keyed.hasDataSource()&&keyedRoot->item("keytext").asText()=="A");
    expect(3197,[&]{keyedRoot->member("Recordset",{}).object->member("Delete",{});});
    assert(other.exec("SELECT rowid,qty FROM delete_keys WHERE keytext='A'")&&other.next()&&other.value(0).toInt()==10&&other.value(1).toInt()==10);other.finish();
    assert(keyedRoot->item("qty").asNumber()==10&&keyed.close());
    // Direct SQLite change count excludes cascades. The adapter only
    // removes one cached member, so a cascade to another loaded identity
    // must roll back rather than leave a ghost record in the form.
    assert(sql.exec("CREATE TABLE cascade_rows(id INTEGER PRIMARY KEY,parent INTEGER REFERENCES cascade_rows(id) ON DELETE CASCADE,qty INTEGER)"));
    assert(sql.exec("INSERT INTO cascade_rows VALUES(1,NULL,10),(2,1,20),(3,NULL,30)"));sql.finish();
    auto cascadeLayout=source;cascadeLayout.replace("delete_rows","cascade_rows");AccessFormPreview cascade("cascade delete",cascadeLayout,{},db);
    cascade.show();QApplication::processEvents();auto cascadeRoot=makePreviewFormObject(cascade),cascadeLive=cascadeRoot->member("Recordset",{}).object,cascadeClone=cascadeRoot->member("RecordsetClone",{}).object;
    assert(cascade.hasDataSource()&&cascadeRoot->item("id").asNumber()==1);
    cascadeClone->member("MoveFirst",{});cascadeClone->member("MoveNext",{});const auto childMark=cascadeClone->member("Bookmark",{});
    cascadeClone->member("MoveNext",{});const auto unrelatedMark=cascadeClone->member("Bookmark",{});
    expect(3197,[&]{cascadeLive->member("Delete",{});});
    assert(other.exec("SELECT id,qty FROM cascade_rows ORDER BY id")&&other.next()&&other.value(0).toInt()==1&&other.value(1).toInt()==10&&other.next()&&other.value(0).toInt()==2&&other.value(1).toInt()==20&&other.next()&&other.value(0).toInt()==3&&other.value(1).toInt()==30&&!other.next());other.finish();
    assert(cascadeRoot->item("id").asNumber()==1&&cascadeLive->member("RecordCount",{}).asNumber()==3);
    cascadeLive->assign("Bookmark",childMark);assert(cascadeRoot->item("id").asNumber()==2);
    cascadeLive->assign("Bookmark",unrelatedMark);assert(cascadeRoot->item("id").asNumber()==3&&cascadeClone->item("id").asNumber()==3);assert(cascade.close());
    peer.close();db.close();
}

static void testWholeRecordValidation(QSqlDatabase db) {
    using namespace linaccess;
    auto database=makeDaoDatabase(db),table=database->member("CreateTableDef",{VbaValue::string("validated_records")}).object;
    for(const char* name:{"id","lowerbound","upperbound"}) {
        auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(4)}).object;
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    }
    auto index=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;index->assign("Primary",VbaValue::logical(true));
    index->member("Fields",{}).object->member("Append",{index->member("CreateField",{VbaValue::string("id")})});
    table->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});
    table->assign("ValidationText",VbaValue::string("Obergrenze muss groesser sein"));
    table->assign("ValidationRule",VbaValue::string("upperbound>lowerbound"));
    database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE validation_audit(event TEXT,id INT)"));
    assert(sql.exec("INSERT INTO validated_records VALUES(1,1,3),(2,5,7)"));sql.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="validated_records"
OrderBy ="id ASC"
OrderByOn =-1
AllowEdits =-1
AllowAdditions =0
AfterUpdate ="[Event Procedure]"
OnCurrent ="[Event Procedure]"
Begin Section
Begin TextBox
Name ="id"
ControlSource ="id"
Width =1600
Height =300
End
Begin TextBox
Name ="lowerbound"
ControlSource ="lowerbound"
Top =400
Width =1600
Height =300
End
Begin TextBox
Name ="upperbound"
ControlSource ="upperbound"
Top =800
Width =1600
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub Form_AfterUpdate()
CurrentDb.Execute "INSERT INTO validation_audit VALUES('saved'," & CLng(Me.id) & ")"
End Sub
Sub Form_Current()
CurrentDb.Execute "INSERT INTO validation_audit VALUES('current'," & CLng(Me.id) & ")"
End Sub
)VBA";
    AccessFormPreview form("Whole record rule",source,code,db);form.show();QApplication::processEvents();
    auto root=makePreviewFormObject(form);auto* low=form.findChild<QLineEdit*>("access-control-lowerbound");auto* high=form.findChild<QLineEdit*>("access-control-upperbound");
    auto* save=form.findChild<QPushButton*>("access-save-record");auto* select=form.findChild<QComboBox*>("access-record-selector");auto* status=form.findChild<QLabel*>("access-record-status");
    assert(form.hasDataSource()&&low&&high&&save&&select&&status&&root->item("id").asNumber()==1);
    const int firstIndex=select->currentIndex();assert(firstIndex>=0 && firstIndex+1<select->count());
    assert(sql.exec("DELETE FROM validation_audit"));sql.finish();
    low->setFocus();low->selectAll();QTest::keyClicks(low,"4");high->setFocus();QApplication::processEvents();
    assert(high->hasFocus()&&form.hasUnsavedChanges()&&root->item("lowerbound").asNumber()==4);
    QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();
    assert(form.hasUnsavedChanges()&&root->item("id").asNumber()==1&&root->item("lowerbound").asNumber()==4&&status->text().contains("Obergrenze muss groesser sein"));
    select->setCurrentIndex(firstIndex+1);QApplication::processEvents();
    assert(form.hasUnsavedChanges()&&root->item("id").asNumber()==1&&select->currentIndex()==firstIndex);
    assert(sql.exec("SELECT lowerbound,upperbound,(SELECT count(*) FROM validation_audit) FROM validated_records WHERE id=1")&&sql.next()&&sql.value(0).toInt()==1&&sql.value(1).toInt()==3&&sql.value(2).toInt()==0);sql.finish();
    high->setFocus();high->selectAll();QTest::keyClicks(high,"6");low->setFocus();QApplication::processEvents();
    QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();
    assert(!form.hasUnsavedChanges());assert(sql.exec("SELECT lowerbound,upperbound,(SELECT count(*) FROM validation_audit WHERE event='saved' AND id=1) FROM validated_records WHERE id=1")&&sql.next()&&sql.value(0).toInt()==4&&sql.value(1).toInt()==6&&sql.value(2).toInt()==1);sql.finish();
    select->setCurrentIndex(firstIndex+1);QApplication::processEvents();assert(root->item("id").asNumber()==2);
    assert(sql.exec("SELECT count(*) FROM validation_audit WHERE event='current' AND id=2")&&sql.next()&&sql.value(0).toInt()==1);sql.finish();assert(form.close());
}

static void testWholeRecordBooleanValidation() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-boolean-form-validation");db.setDatabaseName(":memory:");assert(db.open());
    auto database=makeDaoDatabase(db),table=database->member("CreateTableDef",{VbaValue::string("bool_form_rows")}).object;
    for(const char* name:{"id","eligible","confirmed","waiver"}) {
        const auto type=QString(name)=="id"?4:1;auto value=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(type)}).object;
        if(QString(name)=="eligible"){value->assign("ValidationRule",VbaValue::string("=True"));value->assign("ValidationText",VbaValue::string("Eligibility required"));}
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(value)});
    }
    auto index=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;index->assign("Primary",VbaValue::logical(true));
    index->member("Fields",{}).object->member("Append",{index->member("CreateField",{VbaValue::string("id")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});
    table->assign("ValidationText",VbaValue::string("Confirmation or waiver required"));
    table->assign("ValidationRule",VbaValue::string("confirmed=True Or waiver=True"));
    database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE bool_form_audit(event TEXT,id INT)"));
    assert(sql.exec("INSERT INTO bool_form_rows VALUES(1,-1,-1,0),(2,-1,-1,0)"));sql.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="bool_form_rows"
OrderBy ="id ASC"
OrderByOn =-1
AllowAdditions =0
AfterUpdate ="[Event Procedure]"
OnCurrent ="[Event Procedure]"
Begin Section
Begin TextBox
Name ="id"
ControlSource ="id"
Width =1600
Height =300
End
Begin CheckBox
Name ="eligible"
ControlSource ="eligible"
Caption ="Eligible"
Top =400
Width =1600
Height =300
End
Begin CheckBox
Name ="confirmed"
ControlSource ="confirmed"
Caption ="Confirmed"
Top =800
Width =1600
Height =300
End
Begin CheckBox
Name ="waiver"
ControlSource ="waiver"
Caption ="Waiver"
Top =1200
Width =1600
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub Form_AfterUpdate()
CurrentDb.Execute "INSERT INTO bool_form_audit VALUES('saved'," & CLng(Me.id) & ")"
End Sub
Sub Form_Current()
CurrentDb.Execute "INSERT INTO bool_form_audit VALUES('current'," & CLng(Me.id) & ")"
End Sub
)VBA";
    AccessFormPreview form("Boolean validation",source,code,db);form.show();QApplication::setActiveWindow(&form);QApplication::processEvents();
    auto root=makePreviewFormObject(form);auto* eligible=form.findChild<QCheckBox*>("access-control-eligible");auto* confirmed=form.findChild<QCheckBox*>("access-control-confirmed");auto* waiver=form.findChild<QCheckBox*>("access-control-waiver");auto* save=form.findChild<QPushButton*>("access-save-record");auto* selector=form.findChild<QComboBox*>("access-record-selector");auto* status=form.findChild<QLabel*>("access-record-status");
    assert(form.hasDataSource()&&eligible&&confirmed&&waiver&&save&&selector&&status&&eligible->isChecked()&&confirmed->isChecked()&&!waiver->isChecked());
    assert(sql.exec("DELETE FROM bool_form_audit"));sql.finish();
    const auto physical=[&](int yes,int confirm,int waived){assert(sql.exec("SELECT eligible,confirmed,waiver FROM bool_form_rows WHERE id=1")&&sql.next()&&sql.value(0).toInt()==yes&&sql.value(1).toInt()==confirm&&sql.value(2).toInt()==waived);sql.finish();};
    const auto events=[&](int saved,int current){assert(sql.exec("SELECT sum(event='saved'),sum(event='current') FROM bool_form_audit")&&sql.next()&&sql.value(0).toInt()==saved&&sql.value(1).toInt()==current);sql.finish();};
    const auto press=[&](QCheckBox* box){box->setFocus();QTest::keyClick(box,Qt::Key_Space);QApplication::processEvents();};
    press(eligible);assert(!eligible->isChecked()&&form.hasUnsavedChanges());QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();
    assert(form.hasUnsavedChanges()&&!eligible->isChecked()&&status->text().contains("Eligibility required"));physical(-1,-1,0);events(0,0);
    press(eligible);press(confirmed);assert(eligible->isChecked()&&!confirmed->isChecked()&&!waiver->isChecked()&&form.hasUnsavedChanges());
    QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();assert(form.hasUnsavedChanges()&&status->text().contains("Confirmation or waiver required"));physical(-1,-1,0);events(0,0);
    const int first=selector->currentIndex();selector->setCurrentIndex(first+1);assert(selector->currentIndex()==first&&root->item("id").asNumber()==1);physical(-1,-1,0);events(0,0);
    press(waiver);assert(waiver->isChecked());QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();
    assert(!form.hasUnsavedChanges());physical(-1,0,-1);events(1,0);
    selector->setCurrentIndex(first+1);assert(root->item("id").asNumber()==2);events(1,1);assert(form.close());
}

static void testWholeRecordCalendarValidation(QSqlDatabase db) {
    using namespace linaccess;
    auto dao=makeDaoDatabase(db),table=dao->member("CreateTableDef",{VbaValue::string("validated_deliveries")}).object;
    for(const char* name:{"id","ordered","shipped"}) {
        auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(std::string_view(name)=="id"?4:8)}).object;
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    }
    auto index=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;index->assign("Primary",VbaValue::logical(true));
    index->member("Fields",{}).object->member("Append",{index->member("CreateField",{VbaValue::string("id")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});
    table->assign("ValidationText",VbaValue::string("Lieferfrist ungueltig"));
    table->assign("ValidationRule",VbaValue::string(R"RULE(Not(shipped<ordered Or shipped>ordered+30) And shipped<=DateAdd("m",1,ordered))RULE"));
    dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    dao->member("Execute",{VbaValue::string("INSERT INTO validated_deliveries VALUES(1,#2024-01-31#,#2024-02-01#)")});
    const QByteArray source=R"FORM(Begin Form
RecordSource ="validated_deliveries"
AllowEdits =-1
AllowAdditions =0
Begin Section
Begin TextBox
Name ="id"
ControlSource ="id"
Width =1600
Height =300
End
Begin TextBox
Name ="ordered"
ControlSource ="ordered"
Top =400
Width =2800
Height =300
End
Begin TextBox
Name ="shipped"
ControlSource ="shipped"
Top =800
Width =2800
Height =300
End
End
End
)FORM";
    AccessFormPreview form("Delivery dates",source,{},db);form.show();QApplication::processEvents();
    auto* ordered=form.findChild<QLineEdit*>("access-control-ordered");auto* shipped=form.findChild<QLineEdit*>("access-control-shipped");
    auto* save=form.findChild<QPushButton*>("access-save-record");auto* status=form.findChild<QLabel*>("access-record-status");
    assert(form.hasDataSource()&&ordered&&shipped&&save&&status);
    shipped->setFocus();shipped->selectAll();QTest::keyClicks(shipped,"2024-03-01 00:00:00");ordered->setFocus();QApplication::processEvents();
    assert(form.hasUnsavedChanges());QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();
    assert(form.hasUnsavedChanges()&&status->text().contains("Lieferfrist ungueltig"));
    QSqlQuery sql(db);assert(sql.exec("SELECT shipped FROM validated_deliveries WHERE id=1")&&sql.next()&&sql.value(0).toString()=="2024-02-01 00:00:00");sql.finish();
    shipped->setFocus();shipped->selectAll();QTest::keyClicks(shipped,"2024-02-29 00:00:00");ordered->setFocus();QApplication::processEvents();
    QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();assert(!form.hasUnsavedChanges());
    assert(sql.exec("SELECT shipped FROM validated_deliveries WHERE id=1")&&sql.next()&&sql.value(0).toString()=="2024-02-29 00:00:00");sql.finish();assert(form.close());
}

static void testGoToRecordBoundaries(QSqlDatabase db) {
    using linaccess::VbaValue;
    const auto reject=[](const auto& commands,const std::vector<VbaValue>& args,int expected) {
        int number=0;
        try { (void)commands->member("GoToRecord",args); }
        catch(const linaccess::VbaRuntimeError& error) { number=error.number; }
        assert(number==expected);
    };
    const QByteArray queryLayout="Begin Form\nRecordSource =\"SELECT id,label FROM records ORDER BY id ASC\"\nEnd";
    AccessFormPreview queryForm("navigation_query",queryLayout,{},db);
    const auto queryCommands=makePreviewApplicationObject(queryForm)->member("DoCmd",{}).object;
    const auto queryModel=makePreviewFormObject(queryForm);
    queryCommands->member("GoToRecord",{VbaValue::integer(2),VbaValue::string("navigation_query"),VbaValue::integer(3)});
    assert(queryModel->item("id").asNumber()==30 && queryModel->member("CurrentRecord",{}).asNumber()==3);
    reject(queryCommands,{VbaValue::integer(2),VbaValue::string("navigation_query")},2046);
    assert(queryModel->item("id").asNumber()==30 && !queryModel->member("NewRecord",{}).truthy() && queryForm.close());

    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE limited_navigation(id INTEGER PRIMARY KEY)"));
    assert(sql.exec("WITH RECURSIVE seq(id) AS (VALUES(1) UNION ALL SELECT id+1 FROM seq WHERE id<10001) INSERT INTO limited_navigation SELECT id FROM seq"));
    const QByteArray boundedLayout="Begin Form\nRecordSource =\"limited_navigation\"\nOrderBy =\"id ASC\"\nOrderByOn =-1\nEnd";
    AccessFormPreview bounded("navigation_limit",boundedLayout,{},db);
    const auto boundedCommands=makePreviewApplicationObject(bounded)->member("DoCmd",{}).object;
    const auto boundedForm=makePreviewFormObject(bounded);
    boundedCommands->member("GoToRecord",{VbaValue::integer(2),VbaValue::string("navigation_limit"),VbaValue::integer(4),VbaValue::integer(10000)});
    assert(boundedForm->item("id").asNumber()==10000);
    for(const auto action:{1,3,5}) {
        reject(boundedCommands,{VbaValue::integer(2),VbaValue::string("navigation_limit"),VbaValue::integer(action)},3035);
        assert(boundedForm->item("id").asNumber()==10000);
    }
    assert(bounded.close());
    assert(sql.exec("DROP TABLE limited_navigation"));
}

static void testDataEntryLiveRecordset(int sourceMode) {
    using namespace linaccess;
    QTemporaryDir tmp;assert(tmp.isValid());
    auto db=QSqlDatabase::addDatabase("QSQLITE","entry-live-recordset-"+QString::number(sourceMode));db.setDatabaseName(tmp.filePath("entry.sqlite"));assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE entry_dao_probe(id INTEGER PRIMARY KEY AUTOINCREMENT,label TEXT,amount CURRENCY_TICKS DEFAULT 1234)"));
    assert(sql.exec("INSERT INTO entry_dao_probe(label) VALUES('old first'),('old second')"));sql.finish();
    const QString select="SELECT * FROM entry_dao_probe";
    QString source=sourceMode==0?QString("entry_dao_probe"):select;
    std::shared_ptr<VbaObject> savedQuery;
    if(sourceMode==2){
        source="EntrySavedQuery";
        savedQuery=makeDaoDatabase(db)->member("CreateQueryDef",{VbaValue::string(source.toStdString()),VbaValue::string(select.toStdString())}).object;
    }
    const auto packet=nativeStoredForm("Entry DAO",{{"table",source},{"fields",QJsonArray{"id","label","amount"}},
        {"form_options",NativeFormOptions{true,true,true,true}.definition()},
        {"vba", "Sub AddFirst()\nDim rs As DAO.Recordset\nSet rs=Me.Recordset\nrs.AddNew\nrs!label=\"first DAO\"\nrs.Update\nEnd Sub\n"}},db);
    const auto fail=[](const auto& operation,int expected){int actual=0;try{operation();}catch(const VbaRuntimeError& error){actual=error.number;}assert(actual==expected);};
    {
        AccessFormPreview preview(packet.name,packet.layout,packet.code,db);preview.show();QApplication::processEvents();
        auto root=makePreviewFormObject(preview);auto live=root->member("Recordset",{}).object;
        assert(preview.hasDataSource()&&root->member("DataEntry",{}).truthy()&&live->member("RecordCount",{}).asNumber()==0);
        std::vector<VbaValue> args;assert(preview.executeProcedure("AddFirst",args).status==VbaExecutionStatus::Completed);
        assert(live->item("id").asNumber()==3&&live->item("label").asText()=="first DAO"&&live->item("amount").currencyUnits==1234);
        assert(live->member("RecordCount",{}).asNumber()==1&&live->member("LastModified",{}).bytes==live->member("Bookmark",{}).bytes);
        auto clone=root->member("RecordsetClone",{}).object;assert(clone->member("Updatable",{}).truthy());
        live->member("AddNew",{});live->assignItem("label",VbaValue::string("second DAO"));live->assignItem("amount",VbaValue::currency(9007199254740993LL));live->member("Update",{});
        assert(live->member("RecordCount",{}).asNumber()==2&&live->item("id").asNumber()==3);
        live->assign("Bookmark",live->member("LastModified",{}));assert(live->item("id").asNumber()==4&&live->item("amount").currencyUnits==9007199254740993LL);
        root->member("Requery",{});assert(live->member("RecordCount",{}).asNumber()==2&&live->item("id").asNumber()==4);
        live->member("MoveFirst",{});assert(live->item("id").asNumber()==3);
        live->member("Edit",{});live->assignItem("label",VbaValue::string("cancelled"));live->member("CancelUpdate",{});assert(live->item("label").asText()=="first DAO");
        live->member("Edit",{});live->assignItem("label",VbaValue::string("edited DAO"));live->member("Update",{});assert(live->item("id").asNumber()==3&&live->item("label").asText()=="edited DAO");
        live->member("MoveLast",{});assert(live->item("id").asNumber()==4);live->member("Delete",{});
        fail([&]{(void)live->item("label");},3167);
        root->member("Requery",{});assert(live->member("RecordCount",{}).asNumber()==1&&live->item("id").asNumber()==3);
        assert(sql.exec("SELECT id,label,amount FROM entry_dao_probe ORDER BY id")&&sql.next()&&sql.value(0).toInt()==1&&sql.value(1).toString()=="old first"&&sql.value(2).toLongLong()==1234&&sql.next()&&sql.value(0).toInt()==2&&sql.value(1).toString()=="old second"&&sql.next()&&sql.value(0).toInt()==3&&sql.value(1).toString()=="edited DAO"&&!sql.next());sql.finish();
        // An external session-row deletion must not silently expand the
        // entry write scope to an unobserved, pre-entry physical row.
        assert(sql.exec("DELETE FROM entry_dao_probe WHERE id=3"));sql.finish();root->member("Requery",{});
        assert(live->member("RecordCount",{}).asNumber()==0);fail([&]{live->member("AddNew",{});},3251);
        root->assign("DataEntry",VbaValue::logical(false));assert(live->member("RecordCount",{}).asNumber()==2);
        assert(preview.close());
    }
    {
        AccessFormPreview preview(packet.name,packet.layout,packet.code,db);
        auto root=makePreviewFormObject(preview);auto live=root->member("Recordset",{}).object;
        assert(preview.hasDataSource()&&live->member("RecordCount",{}).asNumber()==0);
        assert(sql.exec("CREATE TEMP TRIGGER hidden_entry_trigger AFTER INSERT ON entry_dao_probe BEGIN UPDATE entry_dao_probe SET label='wrong' WHERE id=1; END"));sql.finish();
        fail([&]{live->member("AddNew",{});},3251);
        assert(sql.exec("SELECT label FROM entry_dao_probe WHERE id=1")&&sql.next()&&sql.value(0).toString()=="old first");sql.finish();
        assert(sql.exec("DROP TRIGGER temp.hidden_entry_trigger"));sql.finish();
        assert(preview.close());
    }
    {
        const auto packetClone=nativeStoredForm("Entry DAO clone",{{"table",source},{"fields",QJsonArray{"id","label","amount"}},
            {"form_options",NativeFormOptions{true,true,true,true}.definition()},
            {"vba", "Sub AddThroughClone()\nDim rs As DAO.Recordset\nSet rs=Me.RecordsetClone\nrs.AddNew\nrs!label=\"clone first\"\nrs.Update\nrs.Bookmark=rs.LastModified\nrs.Edit\nrs!label=\"clone edited\"\nrs.Update\nrs.Close\nEnd Sub\n"}},db);
        AccessFormPreview preview(packetClone.name,packetClone.layout,packetClone.code,db);preview.show();QApplication::processEvents();
        auto root=makePreviewFormObject(preview);auto live=root->member("Recordset",{}).object;
        auto initial=root->member("RecordsetClone",{}).object;
        assert(initial->member("Updatable",{}).truthy()&&initial->member("BOF",{}).truthy()&&root->member("NewRecord",{}).truthy());
        std::vector<VbaValue> args;assert(preview.executeProcedure("AddThroughClone",args).status==VbaExecutionStatus::Completed);
        assert(root->member("NewRecord",{}).truthy()&&live->member("RecordCount",{}).asNumber()==1);
        auto clone=root->member("RecordsetClone",{}).object;clone->member("MoveFirst",{});
        const auto first=clone->member("Bookmark",{});assert(clone->item("label").asText()=="clone edited");
        clone->member("AddNew",{});clone->assignItem("label",VbaValue::string("clone second"));
        clone->assignItem("amount",VbaValue::currency(9007199254740993LL));clone->member("Update",{});
        assert(root->member("NewRecord",{}).truthy()&&clone->member("Bookmark",{}).bytes==first.bytes&&live->member("RecordCount",{}).asNumber()==2);
        clone->assign("Bookmark",clone->member("LastModified",{}));assert(clone->item("amount").currencyUnits==9007199254740993LL);
        clone->member("Edit",{});clone->assignItem("label",VbaValue::string("cancelled"));clone->member("CancelUpdate",{});assert(clone->item("label").asText()=="clone second");
        clone->member("Delete",{});assert(root->member("NewRecord",{}).truthy()&&live->member("RecordCount",{}).asNumber()==1);
        root->assign("Bookmark",first);assert(live->item("label").asText()=="clone edited");
        live->member("AddNew",{});live->assignItem("label",VbaValue::string("mixed live"));live->member("Update",{});
        root->member("Requery",{});assert(live->member("RecordCount",{}).asNumber()==2&&live->item("label").asText()=="clone edited");
        fail([&]{clone->member("AddNew",{});},3420);clone->member("Close",{});
        auto current=root->member("RecordsetClone",{}).object;current->member("MoveLast",{});assert(current->item("label").asText()=="mixed live");
        assert(sql.exec("CREATE TEMP TRIGGER hidden_clone_trigger AFTER DELETE ON entry_dao_probe BEGIN UPDATE entry_dao_probe SET label='wrong' WHERE id=1; END"));sql.finish();
        fail([&]{current->member("Delete",{});},3251);
        assert(sql.exec("DROP TRIGGER temp.hidden_clone_trigger"));sql.finish();
        current->member("Delete",{});assert(live->member("RecordCount",{}).asNumber()==1&&live->item("label").asText()=="clone edited");
        assert(sql.exec("SELECT label FROM entry_dao_probe ORDER BY id")&&sql.next()&&sql.value(0).toString()=="old first"&&sql.next()&&sql.value(0).toString()=="old second"&&sql.next()&&sql.value(0).toString()=="clone edited"&&!sql.next());sql.finish();
        const auto activeId=live->item("id").asNumber();
        assert(sql.exec("DELETE FROM entry_dao_probe WHERE id="+QString::number(activeId,'f',0)));sql.finish();root->member("Requery",{});
        auto stale=root->member("RecordsetClone",{}).object;fail([&]{stale->member("AddNew",{});},3251);
        root->assign("DataEntry",VbaValue::logical(false));assert(live->member("RecordCount",{}).asNumber()==2);assert(preview.close());
    }
    if(sourceMode==2){
        assert(sql.exec("CREATE TABLE entry_other(id INTEGER PRIMARY KEY AUTOINCREMENT,label TEXT,amount CURRENCY_TICKS DEFAULT 1234)"));sql.finish();
        assert(savedQuery&&savedQuery->member("SQL",{}).asText()==select.toStdString());
        AccessFormPreview preview(packet.name,packet.layout,packet.code,db);
        const auto root=makePreviewFormObject(preview),live=root->member("Recordset",{}).object,clone=root->member("RecordsetClone",{}).object;
        assert(preview.hasDataSource()&&clone->member("Updatable",{}).truthy()&&live->member("RecordCount",{}).asNumber()==0);
        savedQuery->assign("SQL",VbaValue::string("SELECT * FROM entry_dao_probe WHERE id=1"));
        fail([&]{live->member("AddNew",{});},3420);
        fail([&]{clone->member("AddNew",{});},3420);
        assert(sql.exec("SELECT id,label FROM entry_dao_probe ORDER BY id")&&sql.next()&&sql.value(0).toInt()==1&&sql.value(1).toString()=="old first"&&sql.next()&&sql.value(0).toInt()==2&&sql.value(1).toString()=="old second"&&!sql.next());sql.finish();
        savedQuery->assign("SQL",VbaValue::string(select.toStdString()));
        root->member("Requery",{});
        live->member("AddNew",{});live->assignItem("label",VbaValue::string("own session source"));live->member("Update",{});
        const auto sessionId=live->item("id").asNumber();
        assert(sql.exec("INSERT INTO entry_other(id,label) VALUES("+QString::number(sessionId,'f',0)+",'unrelated preexisting')"));sql.finish();
        // Requery must not reinterpret a saved session's rowid as an old
        // physical row from a new complete query source of the same shape.
        savedQuery->assign("SQL",VbaValue::string("SELECT * FROM entry_other"));
        fail([&]{live->member("Edit",{});},3420);
        fail([&]{root->member("Requery",{});},3420);
        assert(!preview.hasDataSource());
        assert(sql.exec("SELECT id,label FROM entry_other")&&sql.next()&&sql.value(0).toDouble()==sessionId&&sql.value(1).toString()=="unrelated preexisting"&&!sql.next());sql.finish();
        savedQuery->assign("SQL",VbaValue::string(select.toStdString()));
        root->member("Requery",{});assert(preview.hasDataSource()&&live->member("RecordCount",{}).asNumber()==1&&live->item("label").asText()=="own session source");
        live->member("Delete",{});root->member("Requery",{});assert(live->member("RecordCount",{}).asNumber()==0);
        assert(preview.close());
    }
    {
        const QString orderedSql="SELECT * FROM entry_dao_probe ORDER BY label DESC,id DESC";
        QString orderedSource=sourceMode==0?QString("entry_dao_probe"):orderedSql;
        if(sourceMode==2){
            orderedSource="EntryOrderedQuery";
            (void)makeDaoDatabase(db)->member("CreateQueryDef",{VbaValue::string(orderedSource.toStdString()),VbaValue::string(orderedSql.toStdString())});
        }
        const auto ordered=nativeStoredForm("Ordered DataEntry",{{"table",orderedSource},{"fields",QJsonArray{"id","label","amount"}},
            {"form_options",NativeFormOptions{true,true,true,true}.definition()},
            {"vba","Sub FirstOrdered()\nDim r As DAO.Recordset\nSet r=Me.Recordset\nr.AddNew\nr!label=\"a entry\"\nr.Update\nEnd Sub\n"}},db);
        AccessFormPreview orderedPreview(ordered.name,ordered.layout,ordered.code,db);
        const auto root=makePreviewFormObject(orderedPreview),live=root->member("Recordset",{}).object;
        if(sourceMode==0){
            root->assign("OrderBy",VbaValue::string("[entry_dao_probe].[label] DESC,id DESC"));
            root->assign("OrderByOn",VbaValue::logical(true));assert(root->member("OrderByOn",{}).truthy());
        }
        auto initial=root->member("RecordsetClone",{}).object;
        assert(orderedPreview.hasDataSource()&&live->member("RecordCount",{}).asNumber()==0&&initial->member("Updatable",{}).truthy());
        std::vector<VbaValue> args;assert(orderedPreview.executeProcedure("FirstOrdered",args).status==VbaExecutionStatus::Completed);
        assert(live->item("label").asText()=="a entry");const auto aId=live->item("id").asNumber();
        live->member("AddNew",{});live->assignItem("label",VbaValue::string("z entry"));live->member("Update",{});
        assert(live->item("id").asNumber()==aId&&live->member("RecordCount",{}).asNumber()==2);
        live->member("MoveLast",{});assert(live->item("label").asText()=="z entry");const auto zId=live->item("id").asNumber();
        live->member("MoveFirst",{});assert(live->item("id").asNumber()==aId);
        auto clone=root->member("RecordsetClone",{}).object;clone->member("MoveFirst",{});
        const auto originalBookmark=clone->member("Bookmark",{});clone->member("AddNew",{});clone->assignItem("label",VbaValue::string("m entry"));clone->member("Update",{});
        assert(clone->member("Bookmark",{}).bytes==originalBookmark.bytes&&live->item("id").asNumber()==aId&&live->member("RecordCount",{}).asNumber()==3);
        clone->assign("Bookmark",clone->member("LastModified",{}));assert(clone->item("label").asText()=="m entry");
        live->member("MoveLast",{});assert(live->item("label").asText()=="m entry"); // appended until Requery
        live->member("MoveFirst",{});assert(live->item("id").asNumber()==aId);
        root->member("Requery",{});assert(live->item("id").asNumber()==aId&&live->member("RecordCount",{}).asNumber()==3);
        fail([&]{clone->member("AddNew",{});},3420);clone->member("Close",{});
        live->member("MoveFirst",{});assert(live->item("id").asNumber()==zId);
        live->member("MoveNext",{});assert(live->item("label").asText()=="m entry");
        live->member("MoveLast",{});assert(live->item("id").asNumber()==aId);
        auto orderedClone=root->member("RecordsetClone",{}).object;orderedClone->member("MoveFirst",{});
        orderedClone->member("Edit",{});orderedClone->assignItem("amount",VbaValue::currency(9007199254740993LL));orderedClone->member("Update",{});
        assert(live->item("id").asNumber()==aId);
        live->member("MoveFirst",{});assert(live->item("id").asNumber()==zId&&live->item("amount").currencyUnits==9007199254740993LL);
        live->member("Edit",{});live->assignItem("label",VbaValue::string("changed sort"));
        fail([&]{live->member("Update",{});},3251);live->member("CancelUpdate",{});assert(live->item("label").asText()=="z entry");
        assert(sql.exec("SELECT amount,label FROM entry_dao_probe WHERE id="+QString::number(zId,'f',0))&&sql.next()&&sql.value(0).toLongLong()==9007199254740993LL&&sql.value(1).toString()=="z entry");sql.finish();
        orderedClone->member("MoveNext",{});assert(orderedClone->item("label").asText()=="m entry");
        orderedClone->member("Edit",{});orderedClone->assignItem("label",VbaValue::string("changed clone sort"));fail([&]{orderedClone->member("Update",{});},3251);orderedClone->member("CancelUpdate",{});
        {
            // A real OrderBy overlay transition keeps the physical
            // selection but replaces old independent clone generations.
            root->assign("OrderBy",VbaValue::string("id ASC"));
            if(!root->member("OrderByOn",{}).truthy())root->assign("OrderByOn",VbaValue::logical(true));
            assert(live->item("id").asNumber()==zId&&root->member("OrderByOn",{}).truthy());
            fail([&]{orderedClone->member("AddNew",{});},3420);orderedClone->member("Close",{});
            live->member("MoveFirst",{});assert(live->item("id").asNumber()==aId);
            root->assign("OrderBy",VbaValue::string("label DESC,id DESC"));
            // Filtering an entry view must never expose or alter matching
            // pre-entry rows. AddNew may commit only within the actual filter.
            root->assign("Filter",VbaValue::string("id=1"));root->assign("FilterOn",VbaValue::logical(true));
            assert(live->member("RecordCount",{}).asNumber()==0);
            live->member("AddNew",{});live->assignItem("label",VbaValue::string("refused"));
            fail([&]{live->member("Update",{});},3251);live->member("CancelUpdate",{});
            root->assign("OrderBy",VbaValue::string("id ASC"));
            root->assign("Filter",VbaValue::string("label <> 'a entry'"));
            assert(live->member("RecordCount",{}).asNumber()==2);
            live->member("MoveFirst",{});assert(live->item("id").asNumber()==zId);
            auto filtered=root->member("RecordsetClone",{}).object;assert(filtered->member("Updatable",{}).truthy());
            filtered->member("MoveLast",{});assert(filtered->item("label").asText()=="m entry");
            filtered->member("Edit",{});filtered->assignItem("amount",VbaValue::currency(9007199254740993LL));filtered->member("Update",{});
            filtered->member("Edit",{});filtered->assignItem("label",VbaValue::string("a entry"));
            fail([&]{filtered->member("Update",{});},3251);filtered->member("CancelUpdate",{});
            live->member("Edit",{});live->assignItem("label",VbaValue::string("z edited"));live->member("Update",{});
            assert(live->item("label").asText()=="z edited");
            live->member("AddNew",{});live->assignItem("label",VbaValue::string("extra live"));live->member("Update",{});
            live->assign("Bookmark",live->member("LastModified",{}));assert(live->item("label").asText()=="extra live");
            filtered->member("AddNew",{});filtered->assignItem("label",VbaValue::string("extra clone"));filtered->member("Update",{});
            filtered->assign("Bookmark",filtered->member("LastModified",{}));assert(filtered->item("label").asText()=="extra clone"&&live->item("label").asText()=="extra live");
            filtered->member("AddNew",{});filtered->assignItem("label",VbaValue::string("a entry"));
            fail([&]{filtered->member("Update",{});},3251);filtered->member("CancelUpdate",{});
            assert(live->member("RecordCount",{}).asNumber()==4);
            filtered->member("Delete",{});assert(live->item("label").asText()=="extra live");
            live->member("Delete",{});root->member("Requery",{});
            assert(live->member("RecordCount",{}).asNumber()==2);
            live->member("MoveFirst",{});assert(live->item("label").asText()=="z edited");
            live->member("Edit",{});live->assignItem("label",VbaValue::string("z entry"));live->member("Update",{});
            // External changes to hidden session membership must be caught,
            // not confused with an ordinary filtered-out row.
            assert(sql.exec("UPDATE entry_dao_probe SET label='became visible' WHERE id="+QString::number(aId,'f',0)));sql.finish();
            fail([&]{live->member("Edit",{});},3420);
            assert(sql.exec("UPDATE entry_dao_probe SET label='a entry' WHERE id="+QString::number(aId,'f',0)));sql.finish();
            root->assign("FilterOn",VbaValue::logical(false));assert(live->member("RecordCount",{}).asNumber()==3);
            root->assign("OrderBy",VbaValue::string("label DESC,id DESC"));
            live->member("MoveFirst",{});assert(live->item("id").asNumber()==zId);
            orderedClone=root->member("RecordsetClone",{}).object;orderedClone->member("MoveFirst",{});orderedClone->member("MoveNext",{});
            assert(orderedClone->item("label").asText()=="m entry");
        }
        orderedClone->member("Delete",{});assert(live->item("id").asNumber()==zId&&live->member("RecordCount",{}).asNumber()==2);
        live->member("Delete",{});root->member("Requery",{});
        assert(live->member("RecordCount",{}).asNumber()==1&&live->item("id").asNumber()==aId);
        live->member("Delete",{});root->member("Requery",{});assert(live->member("RecordCount",{}).asNumber()==0);
        root->assign("DataEntry",VbaValue::logical(false));assert(live->member("RecordCount",{}).asNumber()==2);
        assert(sql.exec("SELECT id,label,amount FROM entry_dao_probe ORDER BY id")&&sql.next()&&sql.value(0).toInt()==1&&sql.value(1).toString()=="old first"&&sql.value(2).toLongLong()==1234&&sql.next()&&sql.value(0).toInt()==2&&sql.value(1).toString()=="old second"&&sql.value(2).toLongLong()==1234&&!sql.next());sql.finish();
        // Enter DataEntry with an already-active, deterministic form
        // filter/order overlay. A matching original row must stay hidden.
        root->assign("OrderBy",VbaValue::string("id DESC"));root->assign("OrderByOn",VbaValue::logical(true));
        root->assign("Filter",VbaValue::string("id=1"));root->assign("FilterOn",VbaValue::logical(true));
        assert(live->member("RecordCount",{}).asNumber()==1&&live->item("id").asNumber()==1);
        root->assign("DataEntry",VbaValue::logical(true));assert(root->member("FilterOn",{}).truthy()&&root->member("OrderByOn",{}).truthy()&&live->member("RecordCount",{}).asNumber()==0);
        root->assign("Filter",VbaValue::string("label='transition entry'"));
        live->member("AddNew",{});live->assignItem("label",VbaValue::string("transition entry"));live->member("Update",{});
        assert(live->member("RecordCount",{}).asNumber()==1&&live->item("label").asText()=="transition entry");
        live->member("Delete",{});root->member("Requery",{});assert(live->member("RecordCount",{}).asNumber()==0);
        root->assign("DataEntry",VbaValue::logical(false));assert(live->member("RecordCount",{}).asNumber()==2);
        assert(orderedPreview.close());
        if(sourceMode!=0)for(const auto* limited:{"SELECT id,label FROM entry_dao_probe","SELECT * FROM entry_dao_probe WHERE id=1"}){
            int refusal=0;try{(void)nativeStoredForm("Unsupported entry query",{{"table",limited},{"fields",QJsonArray{"id","label"}},
                {"form_options",NativeFormOptions{true,true,true,true}.definition()}},db);}catch(const VbaRuntimeError& error){refusal=error.number;}assert(refusal==3251);
        }
    }
    {
        const auto start=NativeSourceView{"label <> 'excluded stored'","label DESC,id DESC",true,true};
        QJsonObject definition{{"table",source},{"fields",QJsonArray{"id","label","amount"}},
            {"form_options",NativeFormOptions{true,true,true,true}.definition()},{"start_view",start.definition()}};
        const auto stored=nativeStoredForm("Stored entry start view",definition,db);
        auto invalid=definition;invalid.insert("start_view",NativeSourceView{"Len([label])>0","id ASC",true,true}.definition());
        int refusal=0;try{(void)nativeStoredForm("Unproven stored entry filter",invalid,db);}catch(const VbaRuntimeError& error){refusal=error.number;}assert(refusal==3251);
        auto badOrder=definition;badOrder.insert("start_view",NativeSourceView{"id>=1","missing_column DESC",true,true}.definition());
        refusal=0;try{(void)nativeStoredForm("Unproven stored entry sort",badOrder,db);}catch(const VbaRuntimeError& error){refusal=error.number;}assert(refusal!=0);
        double firstId=0,secondId=0;
        {
            AccessFormPreview preview(stored.name,stored.layout,stored.code,db);preview.show();QApplication::processEvents();const auto form=makePreviewFormObject(preview),live=form->member("Recordset",{}).object;
            assert(preview.hasDataSource()&&form->member("DataEntry",{}).truthy()&&form->member("FilterOn",{}).truthy()&&form->member("OrderByOn",{}).truthy()&&live->member("RecordCount",{}).asNumber()==0);
            live->member("AddNew",{});live->assignItem("label",VbaValue::string("a stored"));live->member("Update",{});assert(live->member("RecordCount",{}).asNumber()==1);live->assign("Bookmark",live->member("LastModified",{}));firstId=live->item("id").asNumber();
            auto clone=form->member("RecordsetClone",{}).object;assert(clone->member("Updatable",{}).truthy());clone->member("MoveFirst",{});
            clone->member("AddNew",{});clone->assignItem("label",VbaValue::string("z stored"));clone->member("Update",{});clone->assign("Bookmark",clone->member("LastModified",{}));secondId=clone->item("id").asNumber();
            clone->member("AddNew",{});clone->assignItem("label",VbaValue::string("excluded stored"));fail([&]{clone->member("Update",{});},3251);clone->member("CancelUpdate",{});
            form->member("Requery",{});assert(live->member("RecordCount",{}).asNumber()==2);live->member("MoveFirst",{});assert(live->item("id").asNumber()==secondId);live->member("MoveNext",{});assert(live->item("id").asNumber()==firstId);
            assert(preview.close());
        }
        {
            AccessFormPreview preview(stored.name,stored.layout,stored.code,db);const auto form=makePreviewFormObject(preview),live=form->member("Recordset",{}).object;
            assert(preview.hasDataSource()&&form->member("FilterOn",{}).truthy()&&form->member("OrderByOn",{}).truthy()&&live->member("RecordCount",{}).asNumber()==0);
            form->assign("DataEntry",VbaValue::logical(false));assert(live->member("RecordCount",{}).asNumber()==4);
            assert(preview.close());
        }
        assert(sql.exec("DELETE FROM entry_dao_probe WHERE id IN ("+QString::number(firstId,'f',0)+","+QString::number(secondId,'f',0)+")")&&sql.numRowsAffected()==2);sql.finish();
        assert(sql.exec("SELECT id,label FROM entry_dao_probe ORDER BY id")&&sql.next()&&sql.value(0).toInt()==1&&sql.value(1).toString()=="old first"&&sql.next()&&sql.value(0).toInt()==2&&sql.value(1).toString()=="old second"&&!sql.next());sql.finish();
    }
    {
        AccessFormPreview preview(packet.name,packet.layout,packet.code,db);
        const auto form=makePreviewFormObject(preview),live=form->member("Recordset",{}).object;
        live->member("AddNew",{});live->assignItem("label",VbaValue::string("hidden entry"));live->member("Update",{});
        const auto hiddenId=live->item("id").asNumber();
        live->member("AddNew",{});live->assignItem("label",VbaValue::string("visible entry"));live->member("Update",{});
        live->assign("Bookmark",live->member("LastModified",{}));const auto visibleId=live->item("id").asNumber();
        // General read filters continue to work, but the physical mutation
        // proof refuses functions in an otherwise valid read-only view.
        form->assign("Filter",VbaValue::string("Len([label])>0"));form->assign("FilterOn",VbaValue::logical(true));
        assert(preview.hasDataSource()&&live->member("RecordCount",{}).asNumber()==2);
        fail([&]{live->member("Edit",{});},3251);
        form->assign("Filter",VbaValue::string("label='visible entry'"));
        assert(live->item("id").asNumber()==visibleId&&live->member("RecordCount",{}).asNumber()==1);
        auto clone=form->member("RecordsetClone",{}).object;clone->member("MoveFirst",{});
        live->member("Edit",{});live->assignItem("amount",VbaValue::currency(9999));
        assert(sql.exec("DELETE FROM entry_dao_probe WHERE id="+QString::number(hiddenId,'f',0)));sql.finish();
        fail([&]{live->member("Update",{});},3420);live->member("CancelUpdate",{});
        fail([&]{clone->member("Edit",{});},3420);fail([&]{live->member("AddNew",{});},3420);
        assert(sql.exec("SELECT amount FROM entry_dao_probe WHERE id="+QString::number(visibleId,'f',0))&&sql.next()&&sql.value(0).toLongLong()==1234);sql.finish();
        form->member("Requery",{});assert(live->member("RecordCount",{}).asNumber()==1);
        fail([&]{live->member("Delete",{});},3420);
        // Initial rows and the surviving committed entry remain unchanged.
        form->assign("DataEntry",VbaValue::logical(false));assert(live->member("RecordCount",{}).asNumber()==3);
        assert(sql.exec("SELECT id,label FROM entry_dao_probe ORDER BY id")&&sql.next()&&sql.value(0).toInt()==1&&sql.value(1).toString()=="old first"&&sql.next()&&sql.value(0).toInt()==2&&sql.value(1).toString()=="old second"&&sql.next()&&sql.value(0).toDouble()==visibleId&&sql.value(1).toString()=="visible entry"&&!sql.next());sql.finish();
        assert(preview.close());
    }
    db.close();
}
int main(int argc,char** argv) {
    QApplication app(argc,argv);
    for(int sourceMode=0;sourceMode<3;++sourceMode)testDataEntryLiveRecordset(sourceMode); using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","current-record"); db.setDatabaseName(":memory:"); assert(db.open()); QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB)"));
    assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,label TEXT)")); assert(sql.exec("INSERT INTO records VALUES(10,'first'),(20,'second'),(30,'third')"));
    assert(sql.exec("CREATE TABLE positions(position INTEGER,type INTEGER)"));
    testNativeObservedWrites();
    testNativeLiveRecordsetEdit();
    testNativeWritableIndependentFormClone();
    testNativeDirectFilteredRecordsetScope();
    testNativeWritableCloneLifecycle();
    testNativeLiveRecordsetAdd();
    testNativeLiveRecordsetDelete();
    testNativeLiveRecordsetBinary();
    testNativeLiveQueryRecordsetEdit();
    testNativeJoinedQueryRecordsetEdit();
    testNativeParameterizedQueryRecordsetEdit();
    testNativeWritableQueryClone();
    testNativeFullQueryRecordsetLifecycle();
    testNativeLinkedDaoRecordsetEdit();
    testNativeReadonlyLinkedMasterDaoEdit();
    testNativeLinkedMasterCascadeDelete();
    testNativeLinkedDaoFirstMaster();
    testWholeRecordValidation(db);
    testWholeRecordBooleanValidation();
    testWholeRecordCalendarValidation(db);
    testGoToRecordBoundaries(db);
    {
        const QByteArray buttons=R"FORM(Begin Form
Begin Section
Begin TextBox
Name ="input"
Begin Label
Name ="input_label"
Caption ="&Input"
End
End
Begin CommandButton
Name ="accept"
Caption ="Accept"
Default =-1
OnClick ="[Event Procedure]"
Top =500
End
Begin CommandButton
Name ="other"
Cancel =-1
Caption ="Other"
OnClick ="[Event Procedure]"
Top =1000
End
End
End
)FORM";
        const QByteArray handlers=R"VBA(Sub accept_Click()
CurrentDb.Execute "INSERT INTO positions VALUES(101,0)"
End Sub
Sub other_Click()
CurrentDb.Execute "INSERT INTO positions VALUES(102,0)"
End Sub
Sub SwitchDefault()
Me.other.Default=True
End Sub
Sub SwitchCancel()
Me.accept.Cancel=True
End Sub
)VBA";
        AccessFormPreview defaults("default_buttons",buttons,handlers,db); defaults.show(); QApplication::processEvents();
        auto* input=defaults.findChild<QLineEdit*>("access-control-input");
        auto* accept=defaults.findChild<QPushButton*>("access-control-accept");
        auto* other=defaults.findChild<QPushButton*>("access-control-other");
        assert(input && accept && other && accept->isDefault());
        auto* label=defaults.findChild<QLabel*>("access-control-input_label"); assert(label && label->buddy()==input);
        defaults.activateWindow(); other->setFocus(); QApplication::processEvents();
        QTest::keyClick(other,Qt::Key_I,Qt::AltModifier); QApplication::processEvents();
        assert(input->hasFocus());
        QTest::keyClicks(input,"discard"); QTest::keyClick(input,Qt::Key_Escape);
        assert(input->text().isEmpty() && defaults.isVisible());
        assert(sql.exec("SELECT COUNT(*) FROM positions WHERE position=102") && sql.next() && sql.value(0).toInt()==1); sql.finish();
        input->setFocus(); QTest::keyClick(input,Qt::Key_Return);
        assert(sql.exec("SELECT COUNT(*) FROM positions WHERE position=101") && sql.next() && sql.value(0).toInt()==1); sql.finish();
        auto controls=makePreviewFormObject(defaults)->member("Controls",{}).object;
        auto second=controls->member("Item",{VbaValue::string("other")}).object;
        std::vector<VbaValue> buttonArgs;
        assert(defaults.executeProcedure("SwitchDefault",buttonArgs).status==linaccess::VbaExecutionStatus::Completed);
        assert(!accept->isDefault() && other->isDefault());
        input->setFocus(); QTest::keyClick(input,Qt::Key_Return);
        assert(sql.exec("SELECT COUNT(*) FROM positions WHERE position=102") && sql.next() && sql.value(0).toInt()==2); sql.finish();
        accept->setFocus(); QTest::keyClick(accept,Qt::Key_Return);
        assert(sql.exec("SELECT COUNT(*) FROM positions WHERE position=101") && sql.next() && sql.value(0).toInt()==2); sql.finish();
        assert(defaults.executeProcedure("SwitchCancel",buttonArgs).status==linaccess::VbaExecutionStatus::Completed);
        assert(!second->member("Cancel",{}).truthy());
        other->setFocus(); QTest::keyClick(other,Qt::Key_Escape);
        assert(sql.exec("SELECT COUNT(*) FROM positions WHERE position=101") && sql.next() && sql.value(0).toInt()==3); sql.finish();
        assert(defaults.close()); assert(sql.exec("DELETE FROM positions"));
    }
    {
        assert(sql.exec("CREATE TABLE mode_records(id INTEGER PRIMARY KEY,label TEXT)"));
        assert(sql.exec("INSERT INTO mode_records SELECT * FROM records"));
        const QByteArray readOnlyLayout=R"FORM(Begin Form
RecordSource ="mode_records"
OrderBy ="id"
OrderByOnLoad =-1
AllowEdits =0
AllowAdditions =0
AllowDeletions =0
OnOpen ="[Event Procedure]"
Begin Section
Begin TextBox
Name ="label"
ControlSource ="label"
BeforeUpdate ="[Event Procedure]"
End
Begin TextBox
Name ="destination"
Top =500
Begin Label
Name ="destination_label"
Caption ="&Destination"
Top =1000
End
End
Begin TextBox
Name ="id"
ControlSource ="id"
Top =1500
End
End
End
)FORM";
        sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('form','read_only_form',?)");
        sql.addBindValue(readOnlyLayout); assert(sql.exec()); sql.finish();
        sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('vba','Form_read_only_form',?)");
        sql.addBindValue(QByteArray("Sub Form_Open(Cancel As Integer)\nCurrentDb.Execute \"INSERT INTO positions VALUES(201,\" & CLng(Me.AllowEdits Or Me.AllowAdditions Or Me.AllowDeletions) & \")\"\nEnd Sub\nSub label_BeforeUpdate(Cancel As Integer)\nIf Me.label=\"blocked\" Then Cancel=True\nEnd Sub\nFunction TryFocus() As Long\nOn Error Resume Next\nMe.destination.SetFocus\nTryFocus=Err.Number\nEnd Function\n"));
        assert(sql.exec()); sql.finish();
        const QByteArray opener=R"VBA(Sub ReadOnlyOpen()
DoCmd.OpenForm FormName:="read_only_form",DataMode:=acFormReadOnly
End Sub
Sub AddOpen()
DoCmd.OpenForm FormName:="read_only_form",DataMode:=acFormAdd
End Sub
Sub EditableOpen()
DoCmd.OpenForm FormName:="read_only_form",DataMode:=acFormEdit
End Sub
Sub ReadOnlyClose()
DoCmd.Close ObjectType:=acForm,ObjectName:="read_only_form",Save:=acSaveNo
End Sub
)VBA";
        AccessFormPreview caller("readonly_caller","Begin Form\nBegin Section\nEnd\nEnd\n",opener,db);
        std::vector<VbaValue> args; assert(caller.executeProcedure("ReadOnlyOpen",args).status==linaccess::VbaExecutionStatus::Completed);
        assert(sql.exec("SELECT type FROM positions WHERE position=201") && sql.next() && sql.value(0).toInt()==0); sql.finish();
        AccessFormPreview* opened=nullptr;
        for(auto* widget:QApplication::topLevelWidgets())
            if(auto* candidate=dynamic_cast<AccessFormPreview*>(widget);candidate && candidate!=&caller && candidate->isVisible() && candidate->findChild<QLineEdit*>("access-control-label")) opened=candidate;
        assert(opened && opened->findChild<QLineEdit*>("access-control-label")->isReadOnly());
        auto form=makePreviewFormObject(*opened);
        assert(!form->member("AllowEdits",{}).truthy() && !form->member("AllowAdditions",{}).truthy() && !form->member("AllowDeletions",{}).truthy());
        assert(caller.executeProcedure("ReadOnlyClose",args).status==linaccess::VbaExecutionStatus::Completed);
        assert(caller.executeProcedure("EditableOpen",args).status==linaccess::VbaExecutionStatus::Completed);
        opened=nullptr;
        for(auto* widget:QApplication::topLevelWidgets())
            if(auto* candidate=dynamic_cast<AccessFormPreview*>(widget);candidate && candidate!=&caller && candidate->isVisible() && candidate->findChild<QLineEdit*>("access-control-label")) opened=candidate;
        assert(opened); auto* editor=opened->findChild<QLineEdit*>("access-control-label"); assert(!editor->isReadOnly());
        form=makePreviewFormObject(*opened);
        assert(form->member("AllowEdits",{}).truthy() && form->member("AllowAdditions",{}).truthy() && form->member("AllowDeletions",{}).truthy());
        opened->activateWindow(); QApplication::processEvents();
        editor->setFocus(); QApplication::processEvents(); assert(editor->hasFocus());
        editor->selectAll(); QTest::keyClicks(editor,"blocked");
        const auto prevented=opened->executeProcedure("TryFocus",args);
        assert(prevented.status==linaccess::VbaExecutionStatus::Completed && prevented.typedReturnValue && prevented.typedReturnValue->asNumber()==2110 && editor->hasFocus());
        QTest::keyClick(editor,Qt::Key_D,Qt::AltModifier); QApplication::processEvents(); assert(editor->hasFocus());
        editor->selectAll(); QTest::keyClicks(editor,"edited");
        const auto allowed=opened->executeProcedure("TryFocus",args);
        assert(allowed.status==linaccess::VbaExecutionStatus::Completed && allowed.typedReturnValue && allowed.typedReturnValue->asNumber()==0);
        assert(opened->findChild<QLineEdit*>("access-control-destination")->hasFocus());
        form->assign("Dirty",VbaValue::logical(false));
        assert(sql.exec("SELECT label FROM mode_records WHERE id=10") && sql.next() && sql.value(0).toString()=="edited"); sql.finish();
        auto clone=form->member("Recordset",{}).object->member("Clone",{}).object; clone->member("MoveFirst",{});
        const auto oldBookmark=form->member("Bookmark",{});
        auto* key=opened->findChild<QLineEdit*>("access-control-id"); assert(key);
        key->setFocus(); key->selectAll(); QTest::keyClicks(key,"101"); form->assign("Dirty",VbaValue::logical(false));
        assert(form->item("id").asNumber()==101 && form->member("CurrentRecord",{}).asNumber()==3);
        assert(clone->item("id").asNumber()==101); clone->assign("Bookmark",oldBookmark); assert(clone->item("id").asNumber()==101);
        form->assign("Bookmark",oldBookmark); assert(form->item("id").asNumber()==101);
        assert(sql.exec("SELECT label FROM mode_records WHERE id=101") && sql.next() && sql.value(0).toString()=="edited"); sql.finish();
        assert(caller.executeProcedure("ReadOnlyClose",args).status==linaccess::VbaExecutionStatus::Completed);
        assert(caller.executeProcedure("AddOpen",args).status==linaccess::VbaExecutionStatus::Completed);
        opened=nullptr;
        for(auto* widget:QApplication::topLevelWidgets())
            if(auto* candidate=dynamic_cast<AccessFormPreview*>(widget);candidate && candidate!=&caller && candidate->isVisible() && candidate->findChild<QLineEdit*>("access-control-label")) opened=candidate;
        assert(opened); form=makePreviewFormObject(*opened);
        assert(form->member("DataEntry",{}).truthy() && form->member("AllowAdditions",{}).truthy() && form->member("Recordset",{}).object->member("RecordCount",{}).asNumber()==0);
        editor=opened->findChild<QLineEdit*>("access-control-label"); editor->setFocus(); QTest::keyClicks(editor,"added"); form->assign("Dirty",VbaValue::logical(false));
        assert(form->item("label").asText()=="added" && form->member("Recordset",{}).object->member("RecordCount",{}).asNumber()==1);
        assert(sql.exec("SELECT COUNT(*) FROM mode_records") && sql.next() && sql.value(0).toInt()==4); sql.finish();
        assert(caller.executeProcedure("ReadOnlyClose",args).status==linaccess::VbaExecutionStatus::Completed);
        assert(caller.close()); assert(sql.exec("DELETE FROM positions"));
    }
    {
        assert(sql.exec("CREATE TABLE entry_records(id INTEGER PRIMARY KEY,label TEXT)"));
        assert(sql.exec("INSERT INTO entry_records VALUES(1,'old first'),(2,'old second')"));
        const QByteArray entryLayout=R"FORM(Begin Form
RecordSource ="entry_records"
DataEntry =-1
Filter ="id=1 Or id>0"
FilterOnLoad =-1
OrderBy ="id DESC"
OrderByOnLoad =-1
Begin Section
Begin TextBox
Name ="id"
ControlSource ="id"
End
Begin TextBox
Name ="label"
ControlSource ="label"
Top =500
End
End
End
)FORM";
        const QByteArray entryCode=R"VBA(Function NewState() As String
NewState=TypeName(NewRecord) & ":" & CStr(Me.NewRecord)
End Function
Sub StoreEntry()
If Not DataEntry Then Err.Raise 5
DoCmd.RunCommand acCmdSaveRecord
End Sub
Sub ShowAll()
Me.DataEntry=False
End Sub
Sub StartEntry()
Me.DataEntry=True
End Sub
Sub NewEntry()
DoCmd.GoToRecord Record:=acNewRec
End Sub
)VBA";
        AccessFormPreview entries("entry_form",entryLayout,entryCode,db); entries.show(); entries.activateWindow(); QApplication::processEvents();
        auto form=makePreviewFormObject(entries); auto records=form->member("Recordset",{}).object;
        std::vector<VbaValue> args;
        const auto fresh=entries.executeProcedure("NewState",args); assert(fresh.returnValue=="Integer:-1");
        assert(form->member("DataEntry",{}).truthy() && form->member("NewRecord",{}).truthy() && records->member("RecordCount",{}).asNumber()==0);
        auto* label=entries.findChild<QLineEdit*>("access-control-label"); auto* key=entries.findChild<QLineEdit*>("access-control-id"); assert(label && key);
        label->setFocus(); QTest::keyClicks(label,"fresh");
        assert(entries.executeProcedure("StoreEntry",args).status==linaccess::VbaExecutionStatus::Completed);
        assert(records->member("RecordCount",{}).asNumber()==1 && form->item("label").asText()=="fresh");
        assert(sql.exec("SELECT COUNT(*) FROM entry_records") && sql.next() && sql.value(0).toInt()==3); sql.finish();
        key->setFocus(); key->selectAll(); QTest::keyClicks(key,"13");
        assert(entries.executeProcedure("StoreEntry",args).status==linaccess::VbaExecutionStatus::Completed);
        assert(form->item("id").asNumber()==13 && records->member("RecordCount",{}).asNumber()==1);
        assert(entries.executeProcedure("NewEntry",args).status==linaccess::VbaExecutionStatus::Completed);
        label->setFocus(); QTest::keyClicks(label,"second fresh");
        assert(entries.executeProcedure("StoreEntry",args).status==linaccess::VbaExecutionStatus::Completed);
        assert(records->member("RecordCount",{}).asNumber()==2);
        assert(entries.executeProcedure("ShowAll",args).status==linaccess::VbaExecutionStatus::Completed);
        assert(!form->member("DataEntry",{}).truthy() && !form->member("FilterOn",{}).truthy() && !form->member("OrderByOn",{}).truthy());
        assert(records->member("RecordCount",{}).asNumber()==4);
        assert(entries.executeProcedure("StartEntry",args).status==linaccess::VbaExecutionStatus::Completed);
        assert(records->member("RecordCount",{}).asNumber()==0);
        form->assign("AllowAdditions",VbaValue::logical(false));
        assert(form->member("DataEntry",{}).truthy() && records->member("RecordCount",{}).asNumber()==4 && !form->member("NewRecord",{}).truthy());
        form->assign("AllowAdditions",VbaValue::logical(true));
        assert(records->member("RecordCount",{}).asNumber()==0 && form->member("NewRecord",{}).truthy());
        form->assign("AllowAdditions",VbaValue::logical(false));
        assert(sql.exec("DELETE FROM entry_records")); form->member("Requery",{});
        assert(records->member("RecordCount",{}).asNumber()==0 && !form->member("NewRecord",{}).truthy());
        const auto unavailable=entries.executeProcedure("NewState",args); assert(unavailable.returnValue=="Integer:0");
        assert(entries.close());
    }
    {
        assert(sql.exec("CREATE TABLE zero_records(id INTEGER PRIMARY KEY,label TEXT)"));assert(sql.exec("INSERT INTO zero_records VALUES(10,'existing')"));sql.finish();
        const QByteArray zeroLayout="Begin Form\nRecordSource =\"zero_records\"\nDataEntry =-1\nBegin Section\nBegin TextBox\nName =\"id\"\nControlSource =\"id\"\nEnd\nBegin TextBox\nName =\"label\"\nControlSource =\"label\"\nTop =500\nEnd\nEnd\nEnd\n";
        AccessFormPreview zero("zero_form",zeroLayout,"Sub DeleteRow()\nDoCmd.RunCommand acCmdDeleteRecord\nEnd Sub\n",db);zero.show();zero.activateWindow();QApplication::processEvents();
        auto model=makePreviewFormObject(zero);auto rows=model->member("Recordset",{}).object;
        auto* key=zero.findChild<QLineEdit*>("access-control-id");auto* label=zero.findChild<QLineEdit*>("access-control-label");assert(key && label);
        key->setFocus();QTest::keyClicks(key,"0");label->setFocus();QTest::keyClicks(label,"zero inserted");model->assign("Dirty",VbaValue::logical(false));
        assert(!zero.hasUnsavedChanges() && !model->member("NewRecord",{}).truthy() && model->item("id").asNumber()==0 && rows->member("RecordCount",{}).asNumber()==1);
        label->setFocus();label->selectAll();QTest::keyClicks(label,"zero updated");model->assign("Dirty",VbaValue::logical(false));
        assert(sql.exec("SELECT label FROM zero_records WHERE id=0") && sql.next() && sql.value(0).toString()=="zero updated");sql.finish();
        assert(sql.exec("SELECT label FROM zero_records WHERE id=10") && sql.next() && sql.value(0).toString()=="existing");sql.finish();
        assert(sql.exec("CREATE TEMP TABLE zero_records(id INTEGER PRIMARY KEY,label TEXT)"));assert(sql.exec("INSERT INTO temp.zero_records VALUES(0,'shadow')"));sql.finish();
        std::vector<VbaValue> arguments;const auto deletion=zero.executeProcedure("DeleteRow",arguments);assert(deletion.status==linaccess::VbaExecutionStatus::Error && deletion.errorNumber==3251);
        label->setFocus();label->selectAll();QTest::keyClicks(label,"intended main");bool refused=false;try {model->assign("Dirty",VbaValue::logical(false));}catch(const linaccess::VbaRuntimeError& error) {refused=error.number==2501;}assert(refused && zero.hasUnsavedChanges());
        assert(sql.exec("SELECT label FROM main.zero_records WHERE id=0") && sql.next() && sql.value(0).toString()=="zero updated");sql.finish();
        assert(sql.exec("SELECT label FROM temp.zero_records WHERE id=0") && sql.next() && sql.value(0).toString()=="shadow");sql.finish();
        assert(sql.exec("DROP TABLE temp.zero_records"));sql.finish();model->assign("Dirty",VbaValue::logical(false));assert(!zero.hasUnsavedChanges());
        assert(sql.exec("SELECT label FROM main.zero_records WHERE id=0") && sql.next() && sql.value(0).toString()=="intended main");sql.finish();assert(zero.close());
    }
    const QByteArray layout=R"FORM(Begin Form
RecordSource ="records"
OnCurrent ="[Event Procedure]"
Begin Section
Begin TextBox
Name ="label"
ControlSource ="label"
Width =4000
End
Begin TextBox
Name ="position"
ControlSource ="=CurrentRecord"
Top =500
Width =4000
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub Form_Current()
CurrentDb.Execute "INSERT INTO positions VALUES(" & CStr(Me.CurrentRecord) & "," & CStr(VarType(Me.CurrentRecord)) & ")"
End Sub
Function PositionValue()
PositionValue=CurrentRecord
End Function
Function ThroughCollections()
ThroughCollections=Forms("current_record").CurrentRecord+Screen.ActiveForm.CurrentRecord
End Function
Sub NextRow()
DoCmd.RunCommand 65
End Sub
Sub LastRow()
DoCmd.RunCommand 68
End Sub
Sub NewRow()
DoCmd.RunCommand 28
End Sub
Function SortRows()
OrderBy="[records].[id] DESC"
OrderByOn=True
SortRows=Me.CurrentRecord
End Function
Function SortAscending()
DoCmd.RunCommand acCmdSortAscending
SortAscending=Me.OrderBy
End Function
Function SortDescending()
DoCmd.RunCommand acCmdSortDescending
SortDescending=Me.OrderBy
End Function
Sub WritePosition()
Me.CurrentRecord=1
End Sub
Sub OpenIcon()
DoCmd.OpenForm FormName:="named_icon",WindowMode:=acIcon,OpenArgs:="icon"
End Sub
Sub CloseIcon()
DoCmd.Close ObjectName:="named_icon",ObjectType:=acForm,Save:=acSaveNo
End Sub
Sub MinimizeWindow()
DoCmd.Minimize
End Sub
Sub RestoreWindow()
DoCmd.Restore
End Sub
Sub MaximizeWindow()
DoCmd.Maximize
End Sub
Function DialogSequence() As String
CurrentDb.Execute "INSERT INTO dialog_events(phase,mode) VALUES('Before','close')"
DoCmd.OpenForm FormName:="named_dialog",WindowMode:=acDialog,OpenArgs:="close"
CurrentDb.Execute "INSERT INTO dialog_events(phase,mode) VALUES('After','close')"
CurrentDb.Execute "INSERT INTO dialog_events(phase,mode) VALUES('Before','hide')"
DoCmd.OpenForm FormName:="named_dialog",WindowMode:=acDialog,OpenArgs:="hide"
DialogSequence=CStr(Forms("named_dialog").Modal) & ":" & CStr(Forms("named_dialog").PopUp) & ":" & CStr(Forms("named_dialog").Visible)
CurrentDb.Execute "INSERT INTO dialog_events(phase,mode) VALUES('After','hide')"
DoCmd.Close ObjectName:="named_dialog",ObjectType:=acForm,Save:=acSaveNo
CurrentDb.Execute "INSERT INTO dialog_events(phase,mode) VALUES('Before','cancel')"
DoCmd.OpenForm FormName:="named_dialog",WindowMode:=acDialog,OpenArgs:="cancel"
CurrentDb.Execute "INSERT INTO dialog_events(phase,mode) VALUES('After','cancel')"
End Function
Function RunSqlNull() As Long
On Error Resume Next
DoCmd.RunSQL SQLStatement:=Null
If Err.Number=94 Then
RunSqlNull=RunSqlNull+1
End If
Err.Clear
DoCmd.RunSQL Null
If Err.Number=94 Then
RunSqlNull=RunSqlNull+1
End If
End Function
Function RunSqlTransactions() As Long
On Error Resume Next
DoCmd.RunSQL SQLStatement:="INSERT INTO named_unique VALUES(2),(1)",UseTransaction:=True
RunSqlTransactions=Err.Number
On Error GoTo 0
DoCmd.RunSQL "INSERT INTO named_unique VALUES(3)",False
DBEngine(0).BeginTrans
DoCmd.RunSQL "INSERT INTO named_unique VALUES(4)"
On Error Resume Next
DoCmd.RunSQL SQLStatement:="INSERT INTO named_unique VALUES(5),(1)",UseTransaction:=True
On Error GoTo 0
DBEngine(0).Rollback
End Function
Function NamedCommands() As String
DoCmd.RunSQL SQLStatement:="INSERT INTO named_calls VALUES(1)",UseTransaction:=True
DoCmd.RunSQL "INSERT INTO named_calls VALUES(2)",False
DoCmd.OpenForm WhereCondition:="[id]=20", FormName:="named_child", OpenArgs:="payload", DataMode:=acFormPropertySettings, WindowMode:=acWindowNormal
NamedCommands=Forms("named_child").OpenArgs & ":" & Forms("named_child")!label
DoCmd.Close Save:=2,ObjectName:="named_child",ObjectType:=2
DoCmd.OpenForm FormName:="named_child",OpenArgs:="new"
NamedCommands=NamedCommands & "|" & Forms("named_child").OpenArgs
DoCmd.Close Save:=2
DoCmd.OpenReport OpenArgs:="report-value",ReportName:="named_report",View:=acViewPreview
NamedCommands=NamedCommands & "|" & Reports("named_report").OpenArgs
DoCmd.Close Save:=acSaveNo,ObjectName:="named_report",ObjectType:=acReport
DoCmd.OpenForm FormName:="named_hidden",WindowMode:=acHidden,OpenArgs:="hidden"
NamedCommands=NamedCommands & "|" & CStr(Forms("named_hidden").Visible) & ":" & Forms("named_hidden").OpenArgs
CurrentDb.Execute "INSERT INTO open_arg_events VALUES('BeforeReveal','hidden')"
Forms("named_hidden").Visible=True
NamedCommands=NamedCommands & ":" & CStr(Forms("named_hidden").Visible)
DoCmd.OpenForm FormName:="named_hidden",WindowMode:=acHidden
NamedCommands=NamedCommands & ":" & CStr(Forms("named_hidden").Visible)
DoCmd.Close ObjectName:="named_hidden",ObjectType:=acForm,Save:=acSaveNo
End Function
)VBA";
    AccessFormPreview form("current_record",layout,code,db); form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents(); auto model=makePreviewFormObject(form);
    const auto position=[&](int wanted) { const auto value=model->member("CurrentRecord",{}); assert(value.kind==VbaValue::Kind::Number && value.numericType==VbaValue::NumericType::Long && value.asNumber()==wanted); auto* editor=form.findChild<QLineEdit*>("access-control-position"); assert(editor && editor->text()==QString::number(wanted)); };
    const auto run=[&](const char* name) { std::vector<VbaValue> args; return form.executeProcedure(name,args); };
    position(1); auto result=run("PositionValue"); assert(result.status==linaccess::VbaExecutionStatus::Completed && result.typedReturnValue->kind==VbaValue::Kind::Number && result.typedReturnValue->numericType==VbaValue::NumericType::Long && result.typedReturnValue->asNumber()==1);
    result=run("ThroughCollections"); assert(result.status==linaccess::VbaExecutionStatus::Completed && result.typedReturnValue->asNumber()==2);
    assert(run("NextRow").status==linaccess::VbaExecutionStatus::Completed); position(2); assert(model->item("id").asNumber()==20);
    model->assignItem("label",VbaValue::string("pending")); position(2); assert(form.hasUnsavedChanges());
    assert(sql.exec("SELECT label FROM records WHERE id=20") && sql.next() && sql.value(0).toString()=="second"); sql.finish();
    result=run("WritePosition"); assert(result.status==linaccess::VbaExecutionStatus::Error && result.errorNumber==438); position(2); assert(form.hasUnsavedChanges()); model->member("Undo",{});
    assert(run("LastRow").status==linaccess::VbaExecutionStatus::Completed); position(3);
    model->assign("OrderBy",VbaValue::string("[id] DESC")); assert(!model->member("OrderByOn",{}).truthy()); position(3);
    result=run("SortRows"); assert(result.status==linaccess::VbaExecutionStatus::Completed && result.typedReturnValue->asNumber()==1); position(1); assert(model->item("id").asNumber()==30);
    int badOrder=0; try { model->assign("OrderBy",VbaValue::string("missing DESC")); } catch(const linaccess::VbaRuntimeError& error) { badOrder=error.number; }
    assert(badOrder==3251 && model->member("OrderBy",{}).asText()=="[records].[id] DESC" && model->member("OrderByOn",{}).truthy()); position(1);
    model->assign("OrderByOn",VbaValue::logical(false)); position(3);
    auto* activeField=form.findChild<QLineEdit*>("access-control-label"); activeField->setFocus(); QApplication::processEvents(); assert(QApplication::focusWidget()==activeField);
    result=run("SortAscending"); assert(result.status==linaccess::VbaExecutionStatus::Completed && result.typedReturnValue->asText()=="[label] ASC"); position(3);
    result=run("SortDescending"); assert(result.status==linaccess::VbaExecutionStatus::Completed && result.typedReturnValue->asText()=="[label] DESC"); position(1);
    model->assign("OrderByOn",VbaValue::logical(false)); position(3);
    model->assign("Filter",VbaValue::string("id>=20")); model->assign("FilterOn",VbaValue::logical(true)); position(2);
    assert(run("NewRow").status==linaccess::VbaExecutionStatus::Completed); position(3); assert(model->member("NewRecord",{}).truthy() && !form.hasUnsavedChanges());
    assert(sql.exec("SELECT COUNT(*) FROM records") && sql.next() && sql.value(0).toInt()==3); sql.finish();
    assert(sql.exec("SELECT COUNT(*),MIN(type),MAX(type) FROM positions") && sql.next() && sql.value(0).toInt()>=5 && sql.value(1).toInt()==3 && sql.value(2).toInt()==3); sql.finish();
    assert(form.close()); int closed=0; try { model->member("CurrentRecord",{}); } catch(const linaccess::VbaRuntimeError& error) { closed=error.number; } assert(closed==2450);
    const QByteArray sortedLayout="Begin Form\nRecordSource =\"records\"\nOrderBy =\"[id] DESC\"\nOrderByOn =-1\nEnd\n";
    AccessFormPreview sorted("sorted_on_open",sortedLayout,{},db); auto sortedModel=makePreviewFormObject(sorted);
    assert(sortedModel->member("OrderByOn",{}).truthy() && sortedModel->item("id").asNumber()==30 && sorted.close());
    const QByteArray queryLayout="Begin Form\nRecordSource =\"SELECT id,label FROM records ORDER BY id DESC\"\nEnd\n";
    AccessFormPreview queryForm("sorted_query",queryLayout,{},db); auto queryModel=makePreviewFormObject(queryForm);
    assert(queryModel->item("id").asNumber()==30); queryModel->assign("OrderBy",VbaValue::string("id ASC")); queryModel->assign("OrderByOn",VbaValue::logical(true));
    assert(queryModel->item("id").asNumber()==10 && queryModel->member("CurrentRecord",{}).asNumber()==1 && queryForm.close());
    assert(sql.exec("CREATE TABLE named_calls(value INTEGER)"));
    assert(sql.exec("CREATE TABLE named_unique(value INTEGER UNIQUE)")); assert(sql.exec("INSERT INTO named_unique VALUES(1)"));
    assert(sql.exec("CREATE TABLE open_arg_events(phase TEXT,value TEXT)"));
    sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('form','named_child',?)");
    auto childLayout=layout; childLayout.replace("OnCurrent =\"[Event Procedure]\"","OnOpen =\"[Event Procedure]\"\nOnLoad =\"[Event Procedure]\"");
    sql.addBindValue(childLayout); assert(sql.exec()); sql.finish();
    sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('vba','Form_named_child',?)");
    sql.addBindValue(QByteArray(R"VBA(Sub Form_Open(Cancel As Integer)
CurrentDb.Execute "INSERT INTO open_arg_events VALUES('Open','" & Me.OpenArgs & "')"
End Sub
Sub Form_Load()
CurrentDb.Execute "INSERT INTO open_arg_events VALUES('Load','" & OpenArgs & "')"
End Sub
)VBA")); assert(sql.exec()); sql.finish();
    sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('report','named_report',?)");
    sql.addBindValue(QByteArray("Begin Report\nRecordSource =\"records\"\nOnOpen =\"[Event Procedure]\"\nEnd\n")); assert(sql.exec()); sql.finish();
    sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('vba','Report_named_report',?)");
    sql.addBindValue(QByteArray(R"VBA(Sub Report_Open(Cancel As Integer)
CurrentDb.Execute "INSERT INTO open_arg_events VALUES('ReportOpen','" & Me.OpenArgs & "')"
End Sub
)VBA")); assert(sql.exec()); sql.finish();
    auto hiddenLayout=childLayout;
    hiddenLayout.replace("OnLoad =\"[Event Procedure]\"","OnLoad =\"[Event Procedure]\"\nOnCurrent =\"[Event Procedure]\"\nOnActivate =\"[Event Procedure]\"");
    sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('form','named_hidden',?)");
    sql.addBindValue(hiddenLayout); assert(sql.exec()); sql.finish();
    sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('vba','Form_named_hidden',?)");
    sql.addBindValue(QByteArray(R"VBA(Sub Form_Open(Cancel As Integer)
CurrentDb.Execute "INSERT INTO open_arg_events VALUES('HiddenOpen','" & Me.OpenArgs & "')"
End Sub
Sub Form_Load()
CurrentDb.Execute "INSERT INTO open_arg_events VALUES('HiddenLoad','" & Me.OpenArgs & "')"
End Sub
Sub Form_Current()
CurrentDb.Execute "INSERT INTO open_arg_events VALUES('HiddenCurrent','" & Me.OpenArgs & "')"
End Sub
Sub Form_Activate()
CurrentDb.Execute "INSERT INTO open_arg_events VALUES('HiddenActivate','" & Me.OpenArgs & "')"
End Sub
)VBA")); assert(sql.exec()); sql.finish();
    assert(sql.exec("CREATE TABLE dialog_events(phase TEXT,mode TEXT,modal INTEGER,popup INTEGER)"));
    sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('form','named_dialog',?)");
    sql.addBindValue(QByteArray("Begin Form\nRecordSource =\"records\"\nOnOpen =\"[Event Procedure]\"\nOnLoad =\"[Event Procedure]\"\nOnActivate =\"[Event Procedure]\"\nOnCurrent =\"[Event Procedure]\"\nOnTimer =\"[Event Procedure]\"\nTimerInterval =25\nOnUnload =\"[Event Procedure]\"\nEnd\n")); assert(sql.exec()); sql.finish();
    sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('vba','Form_named_dialog',?)");
    sql.addBindValue(QByteArray(R"VBA(Private attempts As Long
Sub Form_Open(Cancel As Integer)
CurrentDb.Execute "INSERT INTO dialog_events VALUES('Open','" & OpenArgs & "'," & CStr(CLng(Me.Modal)) & "," & CStr(CLng(Me.PopUp)) & ")"
End Sub
Sub Form_Load()
CurrentDb.Execute "INSERT INTO dialog_events(phase,mode) VALUES('Load','" & OpenArgs & "')"
End Sub
Sub Form_Activate()
CurrentDb.Execute "INSERT INTO dialog_events(phase,mode) VALUES('Activate','" & OpenArgs & "')"
End Sub
Sub Form_Current()
CurrentDb.Execute "INSERT INTO dialog_events(phase,mode) VALUES('Current','" & OpenArgs & "')"
End Sub
Sub Form_Timer()
On Error Resume Next
attempts=attempts+1
CurrentDb.Execute "INSERT INTO dialog_events(phase,mode) VALUES('Timer','" & OpenArgs & "')"
If OpenArgs="hide" Then
Me.Visible=False
Else
DoCmd.Close
End If
End Sub
Sub Form_Unload(Cancel As Integer)
If OpenArgs="cancel" And attempts=1 Then
Cancel=1
CurrentDb.Execute "INSERT INTO dialog_events(phase,mode) VALUES('UnloadCancel','" & OpenArgs & "')"
Else
CurrentDb.Execute "INSERT INTO dialog_events(phase,mode) VALUES('Unload','" & OpenArgs & "')"
End If
End Sub
)VBA")); assert(sql.exec()); sql.finish();
    sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('form','named_icon',?)");
    sql.addBindValue(QByteArray("Begin Form\nRecordSource =\"records\"\nEnd\n")); assert(sql.exec()); sql.finish();
    AccessFormPreview namedForm("named_parent",layout,code,db); namedForm.show(); namedForm.activateWindow(); QApplication::processEvents();
    std::vector<VbaValue> namedArgs; const auto named=namedForm.executeProcedure("NamedCommands",namedArgs);
    if(named.status!=linaccess::VbaExecutionStatus::Completed) qWarning("Named DoCmd error=%d line=%d",named.errorNumber,named.line);
    assert(named.status==linaccess::VbaExecutionStatus::Completed && named.typedReturnValue->asText()=="payload:second|new|report-value|False:hidden:True:False");
    assert(sql.exec("SELECT COUNT(*) FROM named_calls") && sql.next() && sql.value(0).toInt()==2); sql.finish();
    const auto nullSql=namedForm.executeProcedure("RunSqlNull",namedArgs);
    assert(nullSql.status==linaccess::VbaExecutionStatus::Completed && nullSql.typedReturnValue->asNumber()==2);
    const auto transactions=namedForm.executeProcedure("RunSqlTransactions",namedArgs);
    if(transactions.status!=linaccess::VbaExecutionStatus::Completed) qWarning("RunSQL transaction error=%d line=%d",transactions.errorNumber,transactions.line);
    assert(transactions.status==linaccess::VbaExecutionStatus::Completed && transactions.typedReturnValue->asNumber()==3022);
    assert(sql.exec("SELECT COUNT(*),SUM(value) FROM named_unique") && sql.next() && sql.value(0).toInt()==2 && sql.value(1).toInt()==4); sql.finish();
    assert(makePreviewFormObject(namedForm)->member("OpenArgs",{}).kind==VbaValue::Kind::Null);
    assert(sql.exec("SELECT COUNT(*) FROM open_arg_events WHERE value IN('payload','new')") && sql.next() && sql.value(0).toInt()==4); sql.finish();
    assert(sql.exec("SELECT COUNT(*) FROM open_arg_events WHERE phase='ReportOpen' AND value='report-value'") && sql.next() && sql.value(0).toInt()==1); sql.finish();
    assert(sql.exec("SELECT group_concat(phase,',') FROM (SELECT phase FROM open_arg_events WHERE value='hidden' ORDER BY rowid)") && sql.next() && sql.value(0).toString()=="HiddenOpen,HiddenLoad,HiddenCurrent,BeforeReveal,HiddenActivate"); sql.finish();
    int readOnly=0; try { makePreviewFormObject(namedForm)->assign("OpenArgs",VbaValue::string("changed")); } catch(const linaccess::VbaRuntimeError& failure) { readOnly=failure.number; } assert(readOnly==438);
    QTimer deadline; deadline.setSingleShot(true); QObject::connect(&deadline,&QTimer::timeout,[] { qFatal("Native dialog execution deadline exceeded"); }); deadline.start(3000);
    const auto dialogs=namedForm.executeProcedure("DialogSequence",namedArgs); deadline.stop();
    if(dialogs.status!=linaccess::VbaExecutionStatus::Completed) qWarning("Dialog error=%d line=%d",dialogs.errorNumber,dialogs.line);
    assert(dialogs.status==linaccess::VbaExecutionStatus::Completed && dialogs.typedReturnValue->asText()=="True:True:False");
    for(const auto& mode:{QString("close"),QString("hide"),QString("cancel")}) {
        sql.prepare("SELECT group_concat(phase,',') FROM (SELECT phase FROM dialog_events WHERE mode=? ORDER BY rowid)"); sql.addBindValue(mode); assert(sql.exec() && sql.next());
        const auto wanted=mode=="close" ? "Before,Open,Load,Activate,Current,Timer,Unload,After" : mode=="hide" ? "Before,Open,Load,Activate,Current,Timer,After,Unload" : "Before,Open,Load,Activate,Current,Timer,UnloadCancel,Timer,Unload,After";
        assert(sql.value(0).toString()==wanted); sql.finish();
    }
    assert(sql.exec("SELECT COUNT(*) FROM dialog_events WHERE phase='Open' AND modal=-1 AND popup=-1") && sql.next() && sql.value(0).toInt()==3); sql.finish();
    namedForm.activateWindow(); QApplication::setActiveWindow(&namedForm); QApplication::processEvents();
    assert(namedForm.executeProcedure("OpenIcon",namedArgs).status==linaccess::VbaExecutionStatus::Completed);
    QPointer<AccessFormPreview> icon;
    for(auto* widget:QApplication::topLevelWidgets()) if(auto* candidate=dynamic_cast<AccessFormPreview*>(widget); candidate && candidate->isMinimized() && candidate!=&namedForm) {
        if(makePreviewFormObject(*candidate)->member("Name",{}).asText()=="named_icon") icon=candidate;
    }
    assert(icon && icon->isMinimized() && !namedForm.isMinimized());
    assert(makePreviewFormObject(*icon)->member("OpenArgs",{}).asText()=="icon");
    assert(namedForm.executeProcedure("RestoreWindow",namedArgs).status==linaccess::VbaExecutionStatus::Completed && !icon->isMinimized());
    assert(namedForm.executeProcedure("MinimizeWindow",namedArgs).status==linaccess::VbaExecutionStatus::Completed && icon->isMinimized() && !namedForm.isMinimized());
    assert(namedForm.executeProcedure("CloseIcon",namedArgs).status==linaccess::VbaExecutionStatus::Completed);
    namedForm.activateWindow(); QApplication::setActiveWindow(&namedForm); QApplication::processEvents();
    assert(namedForm.executeProcedure("MinimizeWindow",namedArgs).status==linaccess::VbaExecutionStatus::Completed && namedForm.isMinimized());
    assert(namedForm.executeProcedure("RestoreWindow",namedArgs).status==linaccess::VbaExecutionStatus::Completed && !namedForm.isMinimized() && !namedForm.isMaximized());
    assert(namedForm.executeProcedure("MaximizeWindow",namedArgs).status==linaccess::VbaExecutionStatus::Completed && namedForm.isMaximized());
    assert(namedForm.executeProcedure("RestoreWindow",namedArgs).status==linaccess::VbaExecutionStatus::Completed && !namedForm.isMinimized() && !namedForm.isMaximized());
    assert(namedForm.close());
    const QByteArray report="Begin Report\nRecordSource =\"records\"\nEnd\n"; AccessFormPreview reportForm("position_report",report,{},db); auto reportModel=makePreviewFormObject(reportForm);
    int unsupported=0; try { reportModel->member("CurrentRecord",{}); } catch(const linaccess::VbaRuntimeError& error) { unsupported=error.number; } assert(unsupported==438); assert(reportForm.close());
    assert(sql.exec("CREATE TABLE quit_steps(phase TEXT,code INTEGER)"));
    const QByteArray quitChildLayout="Begin Form\nOnTimer =\"[Event Procedure]\"\nTimerInterval =25\nEnd\n";
    sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('form','quit_cancel_child',?)"); sql.addBindValue(quitChildLayout); assert(sql.exec()); sql.finish();
    sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('vba','Form_quit_cancel_child',?)");
    sql.addBindValue(QByteArray(R"VBA(Private attempts As Long
Sub Form_Timer()
On Error Resume Next
attempts=attempts+1
If attempts=1 Then
DoCmd.Quit
CurrentDb.Execute "INSERT INTO quit_steps VALUES('cancel-number'," & CStr(Err.Number) & ")"
Else
DoCmd.Close
End If
End Sub
)VBA")); assert(sql.exec()); sql.finish();
    const QByteArray quitParentLayout="Begin Form\nOnUnload =\"[Event Procedure]\"\nEnd\n";
    const QByteArray cancelQuitCode=R"VBA(Private preventQuit As Boolean
Sub Form_Unload(Cancel As Integer)
If preventQuit Then
Cancel=1
End If
End Sub
Sub CancelledQuit()
preventQuit=True
DoCmd.OpenForm FormName:="quit_cancel_child",WindowMode:=acDialog
preventQuit=False
CurrentDb.Execute "INSERT INTO quit_steps VALUES('after-cancel',0)"
End Sub
)VBA";
    AccessFormPreview cancelQuitParent("quit_cancel_parent",quitParentLayout,cancelQuitCode,db); cancelQuitParent.show();
    QTimer quitDeadline; quitDeadline.setSingleShot(true); QObject::connect(&quitDeadline,&QTimer::timeout,[] { qFatal("Native Quit dialog execution deadline exceeded"); });
    quitDeadline.start(3000); const auto cancelledQuit=cancelQuitParent.executeProcedure("CancelledQuit",namedArgs); quitDeadline.stop();
    if(cancelledQuit.status!=linaccess::VbaExecutionStatus::Completed) qWarning("Cancelled Quit error=%d line=%d",cancelledQuit.errorNumber,cancelledQuit.line);
    assert(cancelledQuit.status==linaccess::VbaExecutionStatus::Completed && !cancelledQuit.exitSub);
    assert(sql.exec("SELECT COUNT(*) FROM quit_steps WHERE phase='cancel-number' AND code=2501") && sql.next() && sql.value(0).toInt()==1); sql.finish();
    assert(sql.exec("SELECT COUNT(*) FROM quit_steps WHERE phase='after-cancel'") && sql.next() && sql.value(0).toInt()==1); sql.finish();
    assert(cancelQuitParent.close());
    sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('form','quit_child',?)"); sql.addBindValue(quitChildLayout); assert(sql.exec()); sql.finish();
    sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('vba','Form_quit_child',?)");
    sql.addBindValue(QByteArray(R"VBA(Sub Form_Timer()
Application.Quit(Option:=acQuitSaveAll)
CurrentDb.Execute "INSERT INTO quit_steps VALUES('child-after',0)"
End Sub
)VBA")); assert(sql.exec()); sql.finish();
    const QByteArray quitCode=R"VBA(Sub QuitFromDialog()
On Error Resume Next
CurrentDb.Execute "INSERT INTO quit_steps VALUES('before',0)"
DoCmd.OpenForm FormName:="quit_child",WindowMode:=acDialog
CurrentDb.Execute "INSERT INTO quit_steps VALUES('after',0)"
End Sub
)VBA";
    AccessFormPreview quitParent("quit_parent",QByteArray("Begin Form\nEnd\n"),quitCode,db); quitParent.show();
    quitDeadline.start(3000); const auto quit=quitParent.executeProcedure("QuitFromDialog",namedArgs); quitDeadline.stop();
    if(quit.status!=linaccess::VbaExecutionStatus::Completed) qWarning("Quit propagation error=%d line=%d",quit.errorNumber,quit.line);
    assert(quit.status==linaccess::VbaExecutionStatus::Completed && quit.exitSub);
    assert(sql.exec("SELECT COUNT(*) FROM quit_steps WHERE phase='before'") && sql.next() && sql.value(0).toInt()==1); sql.finish();
    assert(sql.exec("SELECT COUNT(*) FROM quit_steps WHERE phase IN('after','child-after')") && sql.next() && sql.value(0).toInt()==0); sql.finish();

    const QByteArray startupLayout="Begin Form\nOnOpen =\"[Event Procedure]\"\nOnLoad =\"[Event Procedure]\"\nEnd\n";
    const QByteArray openQuit=R"VBA(Sub Form_Open(Cancel As Integer)
CurrentDb.Execute "INSERT INTO quit_steps VALUES('startup-open-before',0)"
DoCmd.Quit
CurrentDb.Execute "INSERT INTO quit_steps VALUES('startup-open-after',0)"
End Sub
Sub Form_Load()
CurrentDb.Execute "INSERT INTO quit_steps VALUES('startup-load-forbidden',0)"
End Sub
)VBA";
    assert(!AccessFormPreview::showDocument(linaccess::AccessDocumentKind::Form,"startup_open_quit",startupLayout,openQuit,db));
    const QByteArray loadQuit=R"VBA(Sub Form_Open(Cancel As Integer)
CurrentDb.Execute "INSERT INTO quit_steps VALUES('startup-open-normal',0)"
End Sub
Sub Form_Load()
CurrentDb.Execute "INSERT INTO quit_steps VALUES('startup-load-before',0)"
DoCmd.Quit()
CurrentDb.Execute "INSERT INTO quit_steps VALUES('startup-load-after',0)"
End Sub
)VBA";
    AccessFormPreview startupLoad("startup_load_quit",startupLayout,loadQuit,db);
    assert(startupLoad.cancelledByOpen() && startupLoad.isHidden());
    assert(sql.exec("SELECT COUNT(*) FROM quit_steps WHERE phase IN('startup-open-before','startup-open-normal','startup-load-before')") && sql.next() && sql.value(0).toInt()==3); sql.finish();
    assert(sql.exec("SELECT COUNT(*) FROM quit_steps WHERE phase IN('startup-open-after','startup-load-forbidden','startup-load-after')") && sql.next() && sql.value(0).toInt()==0); sql.finish();

}
