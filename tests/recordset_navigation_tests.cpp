#include "access_form_preview.hpp"
#include "access_form_objects.hpp"
#include "native_stored_form.hpp"
#include "dao_database.hpp"
#include "vba_source_codec.hpp"
#include "vba_analyzer.hpp"
#include <QApplication>
#include <QCryptographicHash>
#include <QDir>
#include <QFile>
#include <QJsonArray>
#include <QJsonObject>
#include <QJsonDocument>
#include <QMap>
#include <QRegularExpression>
#include <QComboBox>
#include <QStandardItemModel>
#include <QLineEdit>
#include <QPushButton>
#include <QAbstractButton>
#include <QMessageBox>
#include <QTimer>
#include <QScrollArea>
#include <QSqlQuery>
#include <QTest>
#include <QTreeView>
#include <QTemporaryDir>
#include <QToolButton>
#include <QLabel>
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>
#include <iostream>
#include <algorithm>

void testNativeFormRefresh() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());
    auto db=QSqlDatabase::addDatabase("QSQLITE","form-refresh-primary");db.setDatabaseName(directory.filePath("refresh.sqlite"));assert(db.open());
    auto peer=QSqlDatabase::addDatabase("QSQLITE","form-refresh-peer");peer.setDatabaseName(db.databaseName());assert(peer.open());
    QSqlQuery sql(db),other(peer);
    assert(sql.exec("CREATE TABLE refresh_rows(id INTEGER PRIMARY KEY,qty INTEGER)"));
    assert(sql.exec("INSERT INTO refresh_rows VALUES(1,10),(2,20),(3,1)"));
    assert(sql.exec("CREATE TABLE refresh_events(id INTEGER)"));sql.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="refresh_rows"
OnCurrent ="[Event Procedure]"
Begin Section
Begin TextBox
Name ="id"
ControlSource ="id"
Width =1500
Height =300
End
Begin TextBox
Name ="qty"
ControlSource ="qty"
Top =400
Width =1500
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(Private Sub Form_Current()
CurrentDb.Execute "INSERT INTO refresh_events VALUES(" & Me.id & ")"
End Sub
Sub RefreshNow()
Me.Refresh
End Sub
Sub RefreshCommand()
DoCmd.RunCommand acCmdRefresh
End Sub
Sub RefreshOne()
Me.Recordset.Move 0
End Sub
)VBA";
    AccessFormPreview preview("refresh native form",source,code,db);preview.show();QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    root->assign("Filter",VbaValue::string("qty>=10"));root->assign("FilterOn",VbaValue::logical(true));
    auto* selector=preview.findChild<QComboBox*>("access-record-selector");assert(selector&&selector->count()==3&&root->item("id").asNumber()==1);
    auto clone=root->member("RecordsetClone",{}).object;clone->member("MoveFirst",{});assert(clone->item("qty").asNumber()==10);
    const auto bookmark=clone->member("Bookmark",{});
    const auto eventCount=[&]{assert(sql.exec("SELECT count(*) FROM refresh_events")&&sql.next());const auto n=sql.value(0).toInt();sql.finish();return n;};
    const auto expect=[](int code,const std::function<void()>& operation){int actual=0;try{operation();}catch(const VbaRuntimeError& error){actual=error.number;}assert(actual==code);};
    const int initial=eventCount();
    assert(other.exec("UPDATE refresh_rows SET qty=CASE id WHEN 1 THEN 5 WHEN 2 THEN 30 ELSE qty END"));
    assert(other.exec("INSERT INTO refresh_rows VALUES(4,40)"));other.finish();
    std::vector<VbaValue> none;const auto one=preview.executeProcedure("RefreshOne",none);
    assert(one.status==VbaExecutionStatus::Completed&&selector->count()==3&&root->item("id").asNumber()==1&&root->item("qty").asNumber()==5&&eventCount()==initial);
    assert(clone->item("qty").asNumber()==5&&clone->member("RecordCount",{}).asNumber()==2);
    clone->member("MoveNext",{});assert(clone->item("qty").asNumber()==20); // only current row was re-read
    clone->assign("Bookmark",bookmark);
    const auto updated=preview.executeProcedure("RefreshNow",none);
    if(updated.status!=VbaExecutionStatus::Completed)std::cerr<<"Form Refresh error="<<updated.errorNumber<<" "<<updated.explanation<<"\n";
    assert(updated.status==VbaExecutionStatus::Completed&&selector->count()==3&&root->item("id").asNumber()==1&&root->item("qty").asNumber()==5&&!preview.hasUnsavedChanges());
    assert(eventCount()==initial+1);
    // Membership and held cursor identities are retained; even a row now
    // outside the old filter remains visible until an actual Requery.
    assert(clone->item("qty").asNumber()==5&&clone->member("RecordCount",{}).asNumber()==2);
    clone->member("MoveNext",{});assert(clone->item("qty").asNumber()==30);
    clone->assign("Bookmark",bookmark);assert(clone->item("qty").asNumber()==5);
    auto* refresh=preview.findChild<QToolButton*>("access-refresh-records");
    assert(refresh&&refresh->isEnabled()&&refresh->focusPolicy()==Qt::NoFocus&&!refresh->accessibleName().isEmpty());
    assert(other.exec("UPDATE refresh_rows SET qty=8 WHERE id=1"));other.finish();
    QTest::mouseClick(refresh,Qt::LeftButton);QApplication::processEvents();
    assert(root->item("qty").asNumber()==8&&selector->count()==3&&clone->item("qty").asNumber()==8&&eventCount()==initial+2);

    auto qty=root->objectMember("qty",{}).object;
    qty->assign("Value",VbaValue::longInteger(99));assert(preview.hasUnsavedChanges());
    assert(other.exec("UPDATE refresh_rows SET qty=6 WHERE id=1"));other.finish();
    expect(2501,[&]{root->member("Recordset",{}).object->member("Move",{VbaValue::longInteger(0)});});
    expect(2501,[&]{root->member("Refresh",{});});
    assert(qty->member("Value",{}).asNumber()==99&&preview.hasUnsavedChanges()&&eventCount()==initial+2);
    QTest::mouseClick(refresh,Qt::LeftButton);QApplication::processEvents();
    auto* refreshStatus=preview.findChild<QLabel*>("access-record-status");
    assert(refreshStatus&&refreshStatus->text().contains("speichern")&&qty->member("Value",{}).asNumber()==99&&preview.hasUnsavedChanges()&&eventCount()==initial+2);
    root->member("Undo",{});assert(!preview.hasUnsavedChanges());
    assert(preview.executeProcedure("RefreshCommand",none).status==VbaExecutionStatus::Completed);
    assert(root->item("qty").asNumber()==6&&eventCount()==initial+3);
    // A missing physical row is refused atomically in the bounded native
    // implementation instead of silently consuming its original membership.
    assert(other.exec("DELETE FROM refresh_rows WHERE id=2"));assert(other.exec("UPDATE refresh_rows SET qty=7 WHERE id=1"));other.finish();
    expect(3167,[&]{root->member("Refresh",{});});
    assert(root->item("qty").asNumber()==6&&selector->count()==3&&clone->item("qty").asNumber()==6&&eventCount()==initial+3);
    root->member("Requery",{});assert(selector->count()==2&&root->item("id").asNumber()==4&&root->item("qty").asNumber()==40);
    assert(other.exec("ALTER TABLE refresh_rows ADD COLUMN added TEXT"));other.finish();
    expect(3420,[&]{root->member("Refresh",{});});
    assert(root->item("qty").asNumber()==40&&!preview.hasUnsavedChanges());
    assert(preview.close());
    assert(sql.exec("SELECT qty FROM refresh_rows WHERE id=1")&&sql.next()&&sql.value(0).toInt()==7);sql.finish();
    // A native editable named query retains its parameterized selection
    // and physical identity, including aliases that shadow other fields.
    assert(sql.exec("CREATE TABLE refresh_projection(id INTEGER PRIMARY KEY,qty INTEGER,note TEXT,amount CURRENCY_TICKS)"));
    assert(sql.exec("INSERT INTO refresh_projection VALUES(1,10,'first',1111),(2,20,'second',9007199254740993),(3,1,'outside',3333)"));
    assert(sql.exec("CREATE TABLE _la_objects(kind TEXT,name TEXT,definition TEXT,PRIMARY KEY(kind,name))"));sql.finish();
    const QString querySource="PARAMETERS minimum Long; SELECT id AS [Key], note AS qty, amount AS [Cost] FROM refresh_projection WHERE qty>=minimum ORDER BY refresh_projection.qty DESC";
    const auto setQuery=[&](const QString& sourceText){
        assert(sql.prepare("INSERT OR REPLACE INTO _la_objects VALUES('query','Refresh projection',?)"));
        sql.addBindValue(QString::fromUtf8(QJsonDocument(QJsonObject{{"sql",sourceText}}).toJson(QJsonDocument::Compact)));
        assert(sql.exec());sql.finish();
    };
    setQuery(querySource);
    const auto packet=nativeStoredForm("Refresh projected form",{{"table","Refresh projection"},{"fields",QJsonArray{"Key","qty","Cost"}},
        {"form_options",NativeFormOptions{true,false,false,false}.definition()}},db);
    const NativeDocumentParameters params{compileAccessQuery(querySource).source,{{"minimum",10}}};
    AccessFormPreview projected(packet.name,packet.layout,packet.code,db,nullptr,false,{}, {},0,-1,{},params);
    projected.show();QApplication::processEvents();
    auto projectedRoot=makePreviewFormObject(projected);
    auto* projectedSelector=projected.findChild<QComboBox*>("access-record-selector");
    auto* projectedRefresh=projected.findChild<QToolButton*>("access-refresh-records");
    assert(projected.hasDataSource()&&projectedSelector&&projectedSelector->count()==3&&projectedRefresh&&projectedRefresh->isEnabled());
    auto projectedClone=projectedRoot->member("RecordsetClone",{}).object;
    projectedClone->member("MoveFirst",{});
    const auto projectedBookmark=projectedClone->member("Bookmark",{});
    assert(projectedRoot->item("Key").asNumber()==2&&projectedRoot->item("qty").asText()=="second"&&projectedClone->item("Cost").currencyUnits==9007199254740993LL);
    assert(other.exec("UPDATE refresh_projection SET qty=1,note='changed second',amount=9007199254740995 WHERE id=2"));
    assert(other.exec("UPDATE refresh_projection SET qty=30,note='changed first' WHERE id=1"));
    assert(other.exec("INSERT INTO refresh_projection VALUES(4,40,'new',4444)"));other.finish();
    QTest::mouseClick(projectedRefresh,Qt::LeftButton);QApplication::processEvents();
    assert(projectedSelector->count()==3&&projectedRoot->item("Key").asNumber()==2&&projectedRoot->item("qty").asText()=="changed second");
    assert(projectedClone->item("Cost").currencyUnits==9007199254740995LL&&projectedClone->item("qty").asText()=="changed second");
    projectedClone->member("MoveNext",{});assert(projectedClone->item("Key").asNumber()==1&&projectedClone->item("qty").asText()=="changed first");
    projectedClone->assign("Bookmark",projectedBookmark);assert(projectedClone->item("Key").asNumber()==2);
    // Changed named definition is rejected without updating an existing
    // clone, changing membership, or adopting the new source.
    setQuery("PARAMETERS minimum Long; SELECT id AS [Key], note AS qty, amount AS [Cost] FROM refresh_projection WHERE qty>minimum ORDER BY refresh_projection.qty DESC");
    assert(other.exec("UPDATE refresh_projection SET note='after definition change' WHERE id=2"));other.finish();
    expect(3420,[&]{projectedRoot->member("Refresh",{});});
    assert(projectedRoot->item("qty").asText()=="changed second"&&projectedClone->item("qty").asText()=="changed second"&&projectedSelector->count()==3);
    setQuery(querySource);
    projectedRoot->member("Requery",{});
    assert(projectedSelector->count()==3&&projectedRoot->item("Key").asNumber()==4&&projectedRoot->item("qty").asText()=="new");
    assert(projected.close());
    // Direct current-row refresh is keyed independently of rowid and
    // refuses a case-only key replacement, even on a NOCASE primary key.
    assert(sql.exec("CREATE TABLE current_keyed(keytext TEXT COLLATE NOCASE,keynum INTEGER,qty INTEGER,amount CURRENCY_TICKS,note TEXT,raw BLOB,PRIMARY KEY(keytext,keynum))"));
    assert(sql.exec("INSERT INTO current_keyed(rowid,keytext,keynum,qty,amount,note,raw) VALUES(10,'Alpha',1,10,9007199254740993,NULL,X''),(20,'Beta',2,20,9007199254740994,'',X'00')"));sql.finish();
    const QByteArray keyedSource=R"FORM(Begin Form
RecordSource ="current_keyed"
OrderBy ="keynum ASC"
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
    AccessFormPreview keyed("keyed row refresh",keyedSource,{},db);keyed.show();QApplication::processEvents();
    auto keyedRoot=makePreviewFormObject(keyed),live=keyedRoot->member("Recordset",{}).object,hold=keyedRoot->member("RecordsetClone",{}).object;
    assert(keyed.hasDataSource()&&keyedRoot->item("keytext").asText()=="Alpha");
    hold->member("MoveFirst",{});const auto firstKey=hold->member("Bookmark",{});
    assert(hold->item("amount").currencyUnits==9007199254740993LL);
    assert(other.exec("DELETE FROM current_keyed WHERE rowid=20"));assert(other.exec("UPDATE current_keyed SET qty=11,amount=9007199254740995,note='',raw=X'AB00' WHERE rowid=10"));other.finish();
    live->member("Move",{VbaValue::longInteger(0),VbaValue::missing()});
    assert(keyedRoot->item("qty").asNumber()==11&&hold->item("amount").currencyUnits==9007199254740995LL&&hold->item("note").kind==VbaValue::Kind::Text&&hold->item("note").asText().empty());
    const auto raw=hold->member("Fields",{VbaValue::string("raw")}).object;
    assert(raw->member("GetChunk",{VbaValue::longInteger(0),VbaValue::longInteger(2)}).bytes==std::vector<unsigned char>({0xAB,0x00}));
    assert(hold->member("RecordCount",{}).asNumber()==2);hold->member("MoveNext",{});assert(hold->item("keytext").asText()=="Beta");
    hold->assign("Bookmark",firstKey);assert(hold->item("keytext").asText()=="Alpha");
    expect(3167,[&]{keyedRoot->member("Refresh",{});});
    assert(other.exec("UPDATE current_keyed SET keytext='ALPHA',qty=99 WHERE rowid=10"));other.finish();
    expect(3167,[&]{live->member("Move",{VbaValue::longInteger(0)});});
    assert(keyedRoot->item("keytext").asText()=="Alpha"&&keyedRoot->item("qty").asNumber()==11&&hold->item("keytext").asText()=="Alpha");
    keyedRoot->member("Requery",{});assert(keyedRoot->item("keytext").asText()=="ALPHA");
    assert(other.exec("DELETE FROM current_keyed WHERE rowid=10"));assert(other.exec("INSERT INTO current_keyed(rowid,keytext,keynum,qty) VALUES(10,'replacement',9,98)"));other.finish();
    expect(3167,[&]{keyedRoot->member("Recordset",{}).object->member("Move",{VbaValue::longInteger(0)});});
    assert(keyedRoot->item("keytext").asText()=="ALPHA"&&keyedRoot->item("qty").asNumber()==99);
    assert(keyed.close());
    assert(sql.exec("CREATE TABLE current_no_key(qty INTEGER)"));assert(sql.exec("INSERT INTO current_no_key VALUES(1)"));sql.finish();
    AccessFormPreview noKey("unkeyed refresh",QByteArray("Begin Form\nRecordSource =\"current_no_key\"\nBegin Section\nBegin TextBox\nName =\"qty\"\nControlSource =\"qty\"\nWidth =1500\nHeight =300\nEnd\nEnd\nEnd\n"),{},db);
    auto noKeyRoot=makePreviewFormObject(noKey);assert(noKey.hasDataSource()&&noKeyRoot->item("qty").asNumber()==1);
    assert(other.exec("UPDATE current_no_key SET qty=2"));other.finish();
    expect(3251,[&]{noKeyRoot->member("Recordset",{}).object->member("Move",{VbaValue::longInteger(0)});});
    assert(noKeyRoot->item("qty").asNumber()==1&&noKey.close());
    peer.close();db.close();
}

void testRecordsetNavigation() {
    testNativeFormRefresh();
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","recordset-navigation"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery query(db); assert(query.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,label TEXT)"));
    assert(query.exec("INSERT INTO records VALUES(1,'first'),(2,'second'),(3,'third')"));
    // A real source change commits only the old form's validated record,
    // brings up the first record of the new source, and restores the previous
    // source on a preparation or execution failure.
    {
        assert(query.exec("CREATE TABLE source_first(id INTEGER PRIMARY KEY,label TEXT)"));
        assert(query.exec("INSERT INTO source_first VALUES(1,'first-a'),(2,'first-b')"));
        assert(query.exec("CREATE TABLE source_second(id INTEGER PRIMARY KEY,label TEXT)"));
        assert(query.exec("INSERT INTO source_second VALUES(1,'second-a'),(2,'second-b')"));query.finish();
        const QByteArray sourceLayout=R"FORM(Begin Form
RecordSource ="source_first"
BeforeUpdate ="[Event Procedure]"
OnCurrent="[Event Procedure]"
Begin Section
Height =900
Begin TextBox
Name ="id"
ControlSource ="id"
Locked =-1
End
Begin TextBox
Name ="label"
ControlSource ="label"
Top =400
End
End
End
)FORM";
        const QByteArray sourceCode=R"VBA(Sub Form_BeforeUpdate(Cancel As Integer)
If Me!label="blocked" Then Cancel=True
If Me!label="schema-change" Then CurrentDb.Execute "CREATE TABLE source_generation_marker(v INTEGER)"
End Sub
Sub Form_Current()
Me.Tag=Me.RecordSource
End Sub
Sub ChooseQuery()
Me.RecordSource="SELECT id,label FROM source_first WHERE id=2"
End Sub
Sub ChooseSecond()
RecordSource="source_second"
End Sub
Sub ShadowRecordSource()
Dim RecordSource As String
RecordSource="local-only"
Me.Tag=RecordSource
End Sub
)VBA";
        AccessFormPreview switching("source-changing form",sourceLayout,sourceCode,db);switching.show();switching.activateWindow();QApplication::processEvents();
        auto root=makePreviewFormObject(switching);auto controls=makePreviewControlsObject(switching);
        auto label=controls->member("Item",{VbaValue::string("label")}).object;
        auto* editor=switching.findChild<QLineEdit*>("access-control-label");auto* selector=switching.findChild<QComboBox*>("access-record-selector");
        assert(switching.hasDataSource() && editor && selector && editor->text()=="first-a");
        const auto get=[&](const QString& table,int id){assert(query.prepare("SELECT label FROM "+table+" WHERE id=?"));query.addBindValue(id);assert(query.exec() && query.next());const auto value=query.value(0).toString();query.finish();return value;};
        auto held=root->member("Recordset",{}).object->member("Fields",{VbaValue::string("label")}).object;
        label->assign("Value",VbaValue::string("pending"));
        int error=0;try {root->assign("RecordSource",VbaValue::string("SELECT id FROM source_first"));}catch(const VbaRuntimeError& err){error=err.number;}
        assert(error==3265 && get("source_first",1)=="first-a" && root->member("RecordSource",{}).asText()=="source_first" && editor->text()=="pending");
        label->assign("Value",VbaValue::string("blocked"));error=0;
        try {root->assign("RecordSource",VbaValue::string("source_second"));}catch(const VbaRuntimeError& err){error=err.number;}
        assert(error==2501 && editor->text()=="blocked" && get("source_first",1)=="first-a");
        label->assign("Value",VbaValue::string("schema-change"));error=0;
        try {root->assign("RecordSource",VbaValue::string("source_second"));}catch(const VbaRuntimeError& err){error=err.number;}
        assert(error==3420 && root->member("RecordSource",{}).asText()=="source_first" && get("source_first",1)=="schema-change");
        label->assign("Value",VbaValue::string("saved-first"));std::vector<VbaValue> args;
        assert(switching.executeProcedure("ChooseQuery",args).status==VbaExecutionStatus::Completed);
        assert(get("source_first",1)=="saved-first" && editor->text()=="first-b" && editor->isReadOnly() && selector->currentIndex()==1);
        assert(root->member("Tag",{}).asText()=="SELECT id,label FROM source_first WHERE id=2");
        selector->setCurrentIndex(0);assert(selector->currentIndex()==1);
        error=0;try {(void)held->scalarValue();}catch(const VbaRuntimeError& err){error=err.number;}assert(error==3420);
        assert(switching.executeProcedure("ShadowRecordSource",args).status==VbaExecutionStatus::Completed);
        assert(root->member("RecordSource",{}).asText()=="SELECT id,label FROM source_first WHERE id=2" && root->member("Tag",{}).asText()=="local-only");
        assert(switching.executeProcedure("ChooseSecond",args).status==VbaExecutionStatus::Completed);
        if(editor->isReadOnly() || editor->text()!="second-a" || root->member("Tag",{}).asText()!="source_second")
            std::cerr<<"Synthetic source switch: readonly="<<editor->isReadOnly()<<" text="<<editor->text().toStdString()<<" source="<<root->member("RecordSource",{}).asText()<<" tag="<<root->member("Tag",{}).asText()<<"\n";
        assert(!editor->isReadOnly() && editor->text()=="second-a" && root->member("Tag",{}).asText()=="source_second");
        label->assign("Value",VbaValue::string("saved-second"));root->assign("Dirty",VbaValue::logical(false));
        assert(get("source_second",1)=="saved-second" && get("source_first",2)=="first-b");
        selector->setCurrentIndex(2);assert(editor->text()=="second-b");
        error=0;try {root->assign("RecordSource",VbaValue::string("SELECT id,CInt(label) AS label FROM source_first"));}catch(const VbaRuntimeError& err){error=err.number;}
        assert(error!=0 && switching.hasDataSource() && root->member("RecordSource",{}).asText()=="source_second" && editor->text()=="second-b" && selector->currentIndex()==2);
        assert(get("source_first",1)=="saved-first" && get("source_second",1)=="saved-second" && switching.close());
    }
    // A surviving ACE guard without matching catalog is not ordinary writable data.
    {
        assert(query.exec("CREATE TABLE guarded(id INTEGER PRIMARY KEY,label TEXT)"));
        assert(query.exec("INSERT INTO guarded VALUES(1,'kept')"));
        assert(query.exec("CREATE TRIGGER _la_ace_ro_test BEFORE UPDATE ON guarded BEGIN SELECT RAISE(ABORT,'archive'); END"));
        query.finish();
        const QJsonObject definition{{"table","guarded"},{"fields",QJsonArray{"id","label"}}};
        int error=0;try {(void)nativeStoredForm("invalid archive",definition,db);}catch(const VbaRuntimeError& e){error=e.number;}
        assert(error==3251);
        const QByteArray guardLayout="Begin Form\nRecordSource =\"guarded\"\nBegin Section\nHeight =900\nBegin TextBox\nName =\"label\"\nControlSource =\"label\"\nEnd\nEnd\nEnd\n";
        AccessFormPreview guarded("guarded form",guardLayout,{},db);
        assert(!guarded.hasDataSource() && guarded.dataSourceErrorNumber()==3251);
        assert(guarded.close());
        assert(query.exec("SELECT label FROM guarded") && query.next() && query.value(0).toString()=="kept");query.finish();
        assert(query.exec("DROP TABLE guarded"));query.finish();
    }
    // RecordsetType Snapshot overrides all three native Allow* settings.
    {
        assert(query.exec("CREATE TABLE snapshot_probe(id INTEGER PRIMARY KEY,label TEXT)"));
        assert(query.exec("INSERT INTO snapshot_probe VALUES(1,'first'),(2,'second')"));query.finish();
        QJsonObject definition{{"table","snapshot_probe"},{"fields",QJsonArray{"id","label"}},
            {"form_options",NativeFormOptions{true,true,true,false,false,0,2}.definition()},
            {"vba",R"VBA(Sub Form_BeforeUpdate(Cancel As Integer)
If Me!label="blocked" Then Cancel=True
End Sub
Sub EnableDynaset()
RecordsetType=0
End Sub
Sub EnableSnapshot()
Me.RecordsetType=2
End Sub
Function CurrentDaoType() As Integer
CurrentDaoType=Me.Recordset.Type
End Function
Sub NewRow()
DoCmd.GoToRecord , , acNewRec
End Sub
Sub DeleteRow()
DoCmd.RunCommand acCmdDeleteRecord
End Sub
)VBA"}};
        const auto packet=nativeStoredForm("Snapshot probe",definition,db);
        assert(parseAccessFormLayout(QString::fromUtf8(packet.layout)).recordsetType==2);
        AccessFormPreview preview(packet.name,packet.layout,packet.code,db);preview.show();QApplication::processEvents();
        auto root=makePreviewFormObject(preview);
        auto label=makePreviewControlsObject(preview)->member("Item",{VbaValue::string("label")}).object;
        auto* editor=preview.findChild<QLineEdit*>("access-control-label");
        auto* selector=preview.findChild<QComboBox*>("access-record-selector");
        auto* model=qobject_cast<QStandardItemModel*>(selector->model());assert(model && editor);
        assert(preview.hasDataSource() && root->member("RecordsetType",{}).asNumber()==2 && editor->isReadOnly() && !model->item(0)->isEnabled());
        auto liveType=root->member("Recordset",{}).object,initialSnapshot=root->member("RecordsetClone",{}).object;
        assert(liveType->member("Type",{}).asNumber()==4&&initialSnapshot->member("Type",{}).asNumber()==4);
        assert(!liveType->member("Updatable",{}).truthy()&&!initialSnapshot->member("Updatable",{}).truthy());
        auto snapshotClone=liveType->member("Clone",{}).object;
        assert(snapshotClone->member("Type",{}).asNumber()==4&&!snapshotClone->member("Updatable",{}).truthy());
        int typeError=0;try{liveType->assign("Type",VbaValue::integer(2));}catch(const VbaRuntimeError& e){typeError=e.number;}assert(typeError==383);
        typeError=0;try{(void)liveType->member("Type",{VbaValue::integer(0)});}catch(const VbaRuntimeError& e){typeError=e.number;}assert(typeError==450);
        std::vector<VbaValue> typeArgs;auto typeResult=preview.executeProcedure("CurrentDaoType",typeArgs);
        assert(typeResult.status==VbaExecutionStatus::Completed&&typeResult.typedReturnValue&&typeResult.typedReturnValue->asNumber()==4);
        root->assign("AllowAdditions",VbaValue::logical(false));root->assign("AllowAdditions",VbaValue::logical(true));
        assert(!model->item(0)->isEnabled() && root->member("Recordset",{}).object->member("RecordCount",{}).asNumber()==2);
        int error=0;try {label->assign("Value",VbaValue::string("bad"));}catch(const VbaRuntimeError& e){error=e.number;}assert(error==2448);
        std::vector<VbaValue> args;
        assert(preview.executeProcedure("NewRow",args).errorNumber==2046);
        assert(preview.executeProcedure("DeleteRow",args).errorNumber==2046);
        assert(preview.executeProcedure("EnableDynaset",args).status==VbaExecutionStatus::Completed);
        assert(root->member("RecordsetType",{}).asNumber()==0 && !editor->isReadOnly() && model->item(0)->isEnabled());
        auto oldClone=root->member("RecordsetClone",{}).object;
        assert(liveType->member("Type",{}).asNumber()==2&&oldClone->member("Type",{}).asNumber()==2&&initialSnapshot->member("Type",{}).asNumber()==4);
        assert(liveType->member("Updatable",{}).truthy()&&liveType->member("EditMode",{}).asNumber()==0&&!preview.hasUnsavedChanges());
        auto dynasetClone=liveType->member("Clone",{}).object;
        assert(dynasetClone->member("Type",{}).asNumber()==2&&dynasetClone->member("Updatable",{}).truthy());dynasetClone->member("Close",{});
        typeResult=preview.executeProcedure("CurrentDaoType",typeArgs);assert(typeResult.status==VbaExecutionStatus::Completed&&typeResult.typedReturnValue&&typeResult.typedReturnValue->asNumber()==2);
        oldClone->member("FindFirst",{VbaValue::string("id=2")});const auto secondBookmark=oldClone->member("Bookmark",{});
        root->assign("RecordsetType",VbaValue::numeric(0));root->assign("Bookmark",secondBookmark);assert(editor->text()=="second");
        oldClone->member("FindFirst",{VbaValue::string("id=1")});root->assign("Bookmark",oldClone->member("Bookmark",{}));
        label->assign("Value",VbaValue::string("blocked"));
        assert(preview.executeProcedure("EnableSnapshot",args).errorNumber==2501 && editor->text()=="blocked" && !editor->isReadOnly());
        label->assign("Value",VbaValue::string("saved"));
        assert(preview.executeProcedure("EnableSnapshot",args).status==VbaExecutionStatus::Completed);
        assert(root->member("RecordsetType",{}).asNumber()==2 && editor->isReadOnly() && editor->text()=="saved");
        error=0;try {root->assign("Bookmark",secondBookmark);}catch(const VbaRuntimeError& e){error=e.number;}assert(error!=0 && editor->text()=="saved");
        auto freshClone=root->member("RecordsetClone",{}).object;
        assert(liveType->member("Type",{}).asNumber()==4&&freshClone->member("Type",{}).asNumber()==4&&oldClone->member("Type",{}).asNumber()==2);
        assert(!liveType->member("Updatable",{}).truthy()&&!freshClone->member("Updatable",{}).truthy());
        freshClone->member("FindFirst",{VbaValue::string("id=2")});
        root->assign("Bookmark",freshClone->member("Bookmark",{}));assert(editor->text()=="second");

        assert(query.exec("SELECT label FROM snapshot_probe WHERE id=1") && query.next() && query.value(0).toString()=="saved");query.finish();
        assert(preview.close());
        AccessFormPreview reopened(packet.name,packet.layout,packet.code,db);
        assert(reopened.hasDataSource() && makePreviewFormObject(reopened)->member("RecordsetType",{}).asNumber()==2);
        assert(reopened.close());
        assert(query.exec("DROP TABLE snapshot_probe"));query.finish();
    }
    // Explicit native SELECT-star form editing: only the current physical
    // record in the exact checked query, never append/delete/re-target.
    {
        assert(query.exec("CREATE TABLE query_form_probe(id INTEGER PRIMARY KEY,active INTEGER,label TEXT)"));
        assert(query.exec("CREATE TABLE other_query_form_probe(id INTEGER PRIMARY KEY,active INTEGER,label TEXT)"));
        assert(query.exec("INSERT INTO query_form_probe VALUES(1,0,'hidden'),(2,1,'second'),(3,1,'third')"));
        assert(query.exec("INSERT INTO other_query_form_probe VALUES(2,1,'untouched')"));
        assert(query.exec("CREATE TABLE _la_objects(kind TEXT,name TEXT,definition TEXT,PRIMARY KEY(kind,name))"));
        const auto definitionSql=[&](QString text){
            assert(query.prepare("INSERT OR REPLACE INTO _la_objects VALUES('query','Editable choice',?)"));
            query.addBindValue(QString::fromUtf8(QJsonDocument(QJsonObject{{"sql",text}}).toJson(QJsonDocument::Compact)));
            assert(query.exec());query.finish();
        };
        const QString source="SELECT * FROM query_form_probe WHERE active=1 ORDER BY id DESC";
        definitionSql(source);
        const auto storeQuery=[&](const QString& name,const QString& sqlText){
            assert(query.prepare("INSERT OR REPLACE INTO _la_objects VALUES('query',?,?)"));
            query.addBindValue(name);query.addBindValue(QString::fromUtf8(QJsonDocument(QJsonObject{{"sql",sqlText}}).toJson(QJsonDocument::Compact)));
            assert(query.exec());query.finish();
        };
        const QString namedSql="SELECT [query_form_probe].* FROM [query_form_probe] WHERE [query_form_probe].[id]<=2;";
        storeQuery("Query Named Broad",namedSql);
        storeQuery("Query Named Third","SELECT * FROM query_form_probe WHERE id>=3");

        const auto data=[&](const QString& name,int id) {
            assert(query.prepare("SELECT label FROM "+name+" WHERE id=?"));query.addBindValue(id);assert(query.exec() && query.next());const auto value=query.value(0).toString();query.finish();return value;
        };
        QJsonObject definition{{"table","Editable choice"},{"fields",QJsonArray{"id","active","label"}},
            {"form_options",NativeFormOptions{true,false,false,false}.definition()}};
        definition.insert("vba",R"VBA(Sub Form_BeforeUpdate(Cancel As Integer)
If Me.Tag = "switch named" Then CurrentDb.QueryDefs("Query Named Broad").SQL="SELECT * FROM query_form_probe WHERE id=1"
End Sub
)VBA");
        auto packet=nativeStoredForm("Editable query form",definition,db);
        assert(parseAccessFormLayout(QString::fromUtf8(packet.layout)).nativeQueryUpdateOnly);
        AccessFormPreview preview(packet.name,packet.layout,packet.code,db);preview.show();QApplication::processEvents();
        auto root=makePreviewFormObject(preview);
        auto controls=makePreviewControlsObject(preview);
        const auto label=controls->member("Item",{VbaValue::string("label")}).object;
        const auto active=controls->member("Item",{VbaValue::string("active")}).object;
        auto* editor=preview.findChild<QLineEdit*>("access-control-label");auto* idEditor=preview.findChild<QLineEdit*>("access-control-id");
        auto* selector=preview.findChild<QComboBox*>("access-record-selector");auto* items=qobject_cast<QStandardItemModel*>(selector->model());
        assert(preview.hasDataSource() && selector->count()==3 && editor->text()=="third" && !editor->isReadOnly() && idEditor->isReadOnly() && !items->item(0)->isEnabled());
        const auto fails=[&](const std::function<void()>& f,int expected){int error=0;try{f();}catch(const VbaRuntimeError& e){error=e.number;}assert(error==expected);};
        fails([&]{root->assign("AllowAdditions",VbaValue::logical(true));},3251);
        fails([&]{root->assign("AllowDeletions",VbaValue::logical(true));},3251);
        fails([&]{root->assign("DataEntry",VbaValue::logical(true));},3251);
        QApplication::setActiveWindow(&preview);QApplication::processEvents();
        const auto cmd=makePreviewApplicationObject(preview)->member("DoCmd",{}).object;
        const auto applyNamed=[&](const char* name,const char* condition=nullptr) {
            if(condition)cmd->member("ApplyFilter",{VbaValue::string(name),VbaValue::string(condition)});
            else cmd->member("ApplyFilter",{VbaValue::string(name)});
        };
        applyNamed("Query Named Broad");assert(selector->count()==2&&idEditor->text()=="2");
        const auto namedPrior=root->member("Filter",{}).asText();
        definitionSql("SELECT * FROM other_query_form_probe WHERE active=1 ORDER BY id DESC");
        fails([&]{applyNamed("Query Named Broad");},3420);
        assert(selector->count()==2&&idEditor->text()=="2"&&root->member("Filter",{}).asText()==namedPrior);
        definitionSql(source);
        root->assign("Tag",VbaValue::string("switch named"));label->assign("Value",VbaValue::string("second-filtered"));
        fails([&]{applyNamed("Query Named Broad","id=3");},3420);
        assert(data("query_form_probe",2)=="second-filtered"&&selector->count()==2&&root->member("Filter",{}).asText()==namedPrior);
        storeQuery("Query Named Broad",namedSql);root->assign("Tag",VbaValue::string(""));
        label->assign("Value",VbaValue::string("second"));root->assign("Dirty",VbaValue::logical(false));
        applyNamed("Query Named Broad","id=1");assert(selector->count()==1&&!root->member("NewRecord",{}).truthy());
        applyNamed("Query Named Third");assert(selector->count()==2&&idEditor->text()=="3");
        cmd->member("ShowAllRecords",{});assert(selector->count()==3);selector->setCurrentIndex(1);assert(idEditor->text()=="3");
        root->assign("Filter",VbaValue::string("id=2"));root->assign("FilterOn",VbaValue::logical(true));
        assert(selector->count()==2 && idEditor->text()=="2");
        root->assign("Filter",VbaValue::string("id=1"));assert(selector->count()==1 && !root->member("NewRecord",{}).truthy());
        root->assign("Filter",VbaValue::string("id=2"));assert(selector->count()==2 && idEditor->text()=="2");
        root->assign("FilterOn",VbaValue::logical(false));assert(selector->count()==3);
        root->assign("OrderBy",VbaValue::string("id ASC"));root->assign("OrderByOn",VbaValue::logical(true));
        selector->setCurrentIndex(1);assert(idEditor->text()=="2");root->assign("OrderByOn",VbaValue::logical(false));assert(idEditor->text()=="2");
        selector->setCurrentIndex(1);assert(idEditor->text()=="3");
        fails([&]{root->assign("RecordSource",VbaValue::string("other_query_form_probe"));},3251);
        fails([&]{controls->member("Item",{VbaValue::string("id")}).object->assign("Value",VbaValue::numeric(88));},2448);
        label->assign("Value",VbaValue::string("saved-third"));root->assign("Dirty",VbaValue::logical(false));
        assert(data("query_form_probe",3)=="saved-third" && data("query_form_probe",1)=="hidden");
        active->assign("Value",VbaValue::numeric(0));root->assign("Dirty",VbaValue::logical(false));
        assert(selector->count()==2 && idEditor->text()=="2" && editor->text()=="second");
        root->assign("Filter",VbaValue::string("id=2 AND label='second'"));root->assign("FilterOn",VbaValue::logical(true));
        assert(selector->count()==2 && editor->text()=="second");
        assert(query.exec("UPDATE query_form_probe SET label='external' WHERE id=2"));query.finish();
        label->assign("Value",VbaValue::string("stale edit"));
        fails([&]{root->assign("Dirty",VbaValue::logical(false));},2501);assert(data("query_form_probe",2)=="external");
        root->member("Undo",{});root->assign("FilterOn",VbaValue::logical(false));root->member("Requery",{});assert(editor->text()=="external");
        label->assign("Value",VbaValue::string("fresh edit"));root->assign("Dirty",VbaValue::logical(false));assert(data("query_form_probe",2)=="fresh edit");
        label->assign("Value",VbaValue::string("wrong source"));
        definitionSql("SELECT * FROM other_query_form_probe WHERE active=1 ORDER BY id DESC");
        fails([&]{root->assign("Dirty",VbaValue::logical(false));},2501);
        assert(data("query_form_probe",2)=="fresh edit" && data("other_query_form_probe",2)=="untouched");
        root->member("Undo",{});definitionSql(source);root->member("Requery",{});
        label->assign("Value",VbaValue::string("stale schema"));
        assert(query.exec("CREATE TABLE query_form_schema_marker(v INTEGER)"));query.finish();
        fails([&]{root->assign("Dirty",VbaValue::logical(false));},2501);assert(data("query_form_probe",2)=="fresh edit");
        root->member("Undo",{});assert(query.exec("DROP TABLE query_form_schema_marker"));query.finish();root->member("Requery",{});
        root->assign("RecordsetType",VbaValue::numeric(2));assert(editor->isReadOnly());
        root->assign("RecordsetType",VbaValue::numeric(0));assert(!editor->isReadOnly());
        assert(preview.close());
        // The real OpenForm path resolves the target's saved query and
        // exposes its restricted selection to actual Form_Open.
        auto callerDefinition=definition;
        callerDefinition.insert("vba",R"VBA(Sub Form_Open(Cancel As Integer)
If Not Me.FilterOn Then Err.Raise 5
Me.Tag=Me!label
End Sub
)VBA");
        const auto storeForm=[&](const QString& name,const QJsonObject& body){
            assert(query.prepare("INSERT INTO _la_objects VALUES('form',?,?)"));
            query.addBindValue(name);query.addBindValue(QString::fromUtf8(QJsonDocument(body).toJson(QJsonDocument::Compact)));
            assert(query.exec());query.finish();
        };
        storeForm("Caller Query Form",callerDefinition);
        callerDefinition.insert("vba",R"VBA(Sub Form_Open(Cancel As Integer)
CurrentDb.QueryDefs("Editable choice").SQL="SELECT * FROM other_query_form_probe WHERE active=1 ORDER BY id DESC"
End Sub
)VBA");
        storeForm("Caller Query Conflict",callerDefinition);
        AccessFormPreview caller("query filter caller","Begin Form\nEnd\n",{},db);caller.show();QApplication::processEvents();
        const auto callerCmd=makePreviewApplicationObject(caller)->member("DoCmd",{}).object;
        callerCmd->member("OpenForm",{VbaValue::string("Caller Query Form"),VbaValue::integer(0),VbaValue::string("Query Named Broad"),VbaValue::string("id=2")});
        QPointer<AccessFormPreview> opened;
        for(const auto& item:AccessFormPreview::projectDocuments(db))if(item&&item->documentName()=="Caller Query Form"){assert(!opened);opened=item;}
        assert(opened&&opened->hasDataSource());
        auto openedRoot=makePreviewFormObject(*opened);
        assert(openedRoot->member("Tag",{}).asText()=="fresh edit"&&openedRoot->member("Recordset",{}).object->member("RecordCount",{}).asNumber()==1);
        assert(opened->close());QApplication::processEvents();
        fails([&]{callerCmd->member("OpenForm",{VbaValue::string("Caller Query Conflict"),VbaValue::integer(0),VbaValue::string("Query Named Broad")});},3420);
        definitionSql(source);assert(data("other_query_form_probe",2)=="untouched");
        assert(caller.close());
        auto readonly=definition;readonly.remove("form_options");
        assert(!parseAccessFormLayout(QString::fromUtf8(nativeStoredForm("Default query read only",readonly,db).layout)).nativeQueryUpdateOnly);
        auto subset=definition;subset.insert("table","SELECT active,label FROM query_form_probe");subset.insert("fields",QJsonArray{"active","label"});
        fails([&]{(void)nativeStoredForm("Unsupported query projection",subset,db);},3251);
        assert(query.exec("DROP TABLE _la_objects"));query.finish();
        assert(query.exec("DROP TABLE query_form_probe"));query.finish();
        assert(query.exec("DROP TABLE other_query_form_probe"));query.finish();
    }
    // Unfiltered native query forms can explicitly opt into the complete
    // single-table record lifecycle, including actual managed Jet counters.
    {
        auto lifeDb=QSqlDatabase::addDatabase("QSQLITE","query-form-lifecycle");lifeDb.setDatabaseName(":memory:");assert(lifeDb.open());
        QSqlQuery check(lifeDb);auto database=makeDaoDatabase(lifeDb);
        auto table=database->member("CreateTableDef",{VbaValue::string("full_query_probe")}).object;
        auto id=table->member("CreateField",{VbaValue::string("id"),VbaValue::integer(4)}).object;
        id->assign("Attributes",VbaValue::longInteger(16));table->member("Fields",{}).object->member("Append",{VbaValue::reference(id)});
        auto labelDef=table->member("CreateField",{VbaValue::string("label"),VbaValue::integer(10),VbaValue::longInteger(40)}).object;
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(labelDef)});
        auto primary=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;
        primary->assign("Primary",VbaValue::logical(true));primary->member("Fields",{}).object->member("Append",{primary->member("CreateField",{VbaValue::string("id")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(primary)});
        auto unique=table->member("CreateIndex",{VbaValue::string("LabelKey")}).object;unique->assign("Unique",VbaValue::logical(true));unique->member("Fields",{}).object->member("Append",{unique->member("CreateField",{VbaValue::string("label")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(unique)});
        database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
        database->member("Execute",{VbaValue::string("INSERT INTO full_query_probe(label) VALUES ('first')")});
        const QString source="SELECT * FROM full_query_probe ORDER BY id";
        QJsonObject definition{{"table",source},{"fields",QJsonArray{"id","label"}},
            {"form_options",NativeFormOptions{true,true,true,false}.definition()},
            {"vba",R"VBA(Sub Form_BeforeDelConfirm(Cancel As Integer,Response As Integer)
Response=0
End Sub
Sub Form_Delete(Cancel As Integer)
If Me!label="protected" Then Cancel=True
End Sub
)VBA"}};
        const auto packet=nativeStoredForm("Full query lifecycle",definition,lifeDb);
        assert(parseAccessFormLayout(QString::fromUtf8(packet.layout)).nativeQueryFullWrites);
        const auto count=[&]{assert(check.exec("SELECT count(*) FROM full_query_probe") && check.next());const auto n=check.value(0).toInt();check.finish();return n;};
        const auto fail=[](const std::function<void()>& f,int expected){int error=0;try{f();}catch(const VbaRuntimeError& e){error=e.number;}assert(error==expected);};
        {
            AccessFormPreview preview(packet.name,packet.layout,packet.code,lifeDb);preview.show();preview.activateWindow();QApplication::processEvents();
            auto root=makePreviewFormObject(preview);
            auto cmd=makePreviewApplicationObject(preview)->member("DoCmd",{}).object;
            auto label=makePreviewControlsObject(preview)->member("Item",{VbaValue::string("label")}).object;
            auto* editor=preview.findChild<QLineEdit*>("access-control-label");auto* idEditor=preview.findChild<QLineEdit*>("access-control-id");
            assert(preview.hasDataSource() && count()==1 && editor->text()=="first" && idEditor->isReadOnly());
            auto newRow=[&]{cmd->member("RunCommand",{VbaValue::integer(28)});assert(root->member("NewRecord",{}).truthy());};
            auto save=[&]{root->assign("Dirty",VbaValue::logical(false));};
            newRow();label->assign("Value",VbaValue::string("protected"));save();assert(idEditor->text()=="2" && count()==2);
            fail([&]{cmd->member("RunCommand",{VbaValue::integer(223)});},2501);assert(idEditor->text()=="2" && count()==2);
            newRow();label->assign("Value",VbaValue::string("first"));fail(save,2501);assert(count()==2);
            label->assign("Value",VbaValue::string("third"));save();assert(idEditor->text()=="4" && count()==3);
            database->member("Execute",{VbaValue::string("UPDATE full_query_probe SET label='external' WHERE id=4")});
            // The physical row still exists but was changed, so the
            // conflict is distinguished from a deleted/missing row.
            fail([&]{cmd->member("RunCommand",{VbaValue::integer(223)});},3197);assert(count()==3);
            assert(check.exec("SELECT label FROM full_query_probe WHERE id=4")&&check.next()&&check.value(0).toString()=="external");check.finish();
            root->member("Requery",{});assert(idEditor->text()=="4" && editor->text()=="external");
            cmd->member("RunCommand",{VbaValue::integer(223)});assert(count()==2);
            assert(preview.close());
        }
        definition.insert("form_options",NativeFormOptions{true,true,true,true}.definition());
        const auto inputPacket=nativeStoredForm("Unfiltered query input",definition,lifeDb);
        for(int reopen=0;reopen<2;++reopen) {
            AccessFormPreview preview(inputPacket.name,inputPacket.layout,inputPacket.code,lifeDb);
            auto root=makePreviewFormObject(preview);auto* selector=preview.findChild<QComboBox*>("access-record-selector");
            assert(preview.hasDataSource() && root->member("DataEntry",{}).truthy() && root->member("NewRecord",{}).truthy() && selector->count()==1);
            if(!reopen) {
                makePreviewControlsObject(preview)->member("Item",{VbaValue::string("label")}).object->assign("Value",VbaValue::string("entry"));
                root->assign("Dirty",VbaValue::logical(false));assert(selector->count()==2 && count()==3);
                assert(preview.findChild<QLineEdit*>("access-control-id")->text()=="5");
            }
            assert(preview.close());
        }
        assert(check.exec("CREATE TABLE query_clipboard_probe(id INTEGER PRIMARY KEY AUTOINCREMENT,label TEXT)"));
        assert(check.exec("INSERT INTO query_clipboard_probe(label) VALUES('original')"));check.finish();
        const auto clipPacket=nativeStoredForm("Unfiltered query clipboard",{{"table","SELECT * FROM query_clipboard_probe ORDER BY id"},{"fields",QJsonArray{"id","label"}},
            {"form_options",NativeFormOptions{true,true,true,false}.definition()}},lifeDb);
        {
            AccessFormPreview preview(clipPacket.name,clipPacket.layout,clipPacket.code,lifeDb);preview.show();preview.activateWindow();QApplication::processEvents();
            auto cmd=makePreviewApplicationObject(preview)->member("DoCmd",{}).object;
            cmd->member("RunCommand",{VbaValue::integer(50)});cmd->member("RunCommand",{VbaValue::integer(190)});cmd->member("RunCommand",{VbaValue::integer(38)});
            assert(check.exec("SELECT id,label FROM query_clipboard_probe ORDER BY id") && check.next() && check.value(0).toInt()==1 && check.value(1).toString()=="original" && check.next() && check.value(0).toInt()==2 && check.value(1).toString()=="original" && !check.next());check.finish();
            assert(preview.close());
        }
    }
    // Physical projections with aliases can edit only their checked source
    // columns, including a Currency value beyond double precision.
    {
        assert(query.exec("CREATE TABLE alias_form_probe(id INTEGER PRIMARY KEY,amount CURRENCY_TICKS,sortkey INTEGER,note TEXT,untouched TEXT)"));
        assert(query.exec("INSERT INTO alias_form_probe VALUES(1,1111,1,'z','keep one'),(2,9007199254740993,9,'a','keep two')"));query.finish();
        const QString source="SELECT amount AS [Cost], id AS [Key], note AS sortkey FROM alias_form_probe ORDER BY alias_form_probe.sortkey DESC";
        QJsonObject definition{{"table",source},{"fields",QJsonArray{"Cost","Key","sortkey"}},
            {"form_options",NativeFormOptions{true,false,false,false}.definition()}};
        const auto packet=nativeStoredForm("Aliased query form",definition,db);
        const auto parsed=parseAccessFormLayout(QString::fromUtf8(packet.layout));assert(parsed.nativeQueryUpdateOnly && !parsed.nativeQueryFullWrites);
        AccessFormPreview preview(packet.name,packet.layout,packet.code,db);preview.show();QApplication::processEvents();
        auto root=makePreviewFormObject(preview);
        auto controls=makePreviewControlsObject(preview);auto cost=controls->member("Item",{VbaValue::string("Cost")}).object;
        auto note=controls->member("Item",{VbaValue::string("sortkey")}).object;
        auto* key=preview.findChild<QLineEdit*>("access-control-Key");auto* noteEdit=preview.findChild<QLineEdit*>("access-control-sortkey");
        assert(preview.hasDataSource() && key && key->text()=="2" && key->isReadOnly() && noteEdit && noteEdit->text()=="a");
        auto original=cost->member("Value",{});assert(original.kind==VbaValue::Kind::Currency && original.currencyUnits==9007199254740993LL);
        const auto fail=[](const std::function<void()>& f,int expected){int error=0;try{f();}catch(const VbaRuntimeError& e){error=e.number;}assert(error==expected);};
        fail([&]{root->assign("AllowAdditions",VbaValue::logical(true));},3251);
        fail([&]{makePreviewApplicationObject(preview)->member("DoCmd",{}).object->member("ApplyFilter",{VbaValue::string("unproven alias filter")});},3251);
        fail([&]{controls->member("Item",{VbaValue::string("Key")}).object->assign("Value",VbaValue::numeric(5));},2448);
        assert(query.exec("UPDATE alias_form_probe SET sortkey=10,untouched='external preserved' WHERE id=2"));query.finish();
        cost->assign("Value",VbaValue::currency(9007199254740995LL));note->assign("Value",VbaValue::string("edited alias"));
        root->assign("Dirty",VbaValue::logical(false));
        assert(query.exec("SELECT amount,sortkey,note,untouched FROM alias_form_probe WHERE id=2") && query.next() && query.value(0).toLongLong()==9007199254740995LL && query.value(1).toInt()==10 && query.value(2).toString()=="edited alias" && query.value(3).toString()=="external preserved");query.finish();
        assert(query.exec("SELECT amount,note,untouched FROM alias_form_probe WHERE id=1") && query.next() && query.value(0).toLongLong()==1111 && query.value(1).toString()=="z" && query.value(2).toString()=="keep one");query.finish();
        assert(query.exec("UPDATE alias_form_probe SET note='newer' WHERE id=2"));query.finish();note->assign("Value",VbaValue::string("stale alias"));
        fail([&]{root->assign("Dirty",VbaValue::logical(false));},2501);root->member("Undo",{});root->member("Requery",{});assert(noteEdit->text()=="newer");
        root->assign("OrderBy",VbaValue::string("Key ASC"));root->assign("OrderByOn",VbaValue::logical(true));
        auto* selector=preview.findChild<QComboBox*>("access-record-selector");selector->setCurrentIndex(1);assert(key->text()=="1");
        root->assign("OrderByOn",VbaValue::logical(false));selector->setCurrentIndex(1);assert(key->text()=="2");
        root->assign("Filter",VbaValue::string("Key=2"));fail([&]{root->assign("FilterOn",VbaValue::logical(true));},3251);
        assert(preview.close());
        // A complete query can save an additional exact Currency filter.
        QJsonObject typedDefinition{{"table","SELECT * FROM alias_form_probe WHERE id>=1 ORDER BY id ASC"},{"fields",QJsonArray{"id","amount"}},
          {"form_options",NativeFormOptions{true,false,false,false}.definition()},
          {"start_view",NativeSourceView{"amount > CDec('900719925474.0992')","id DESC",true,true}.definition()}};
        const auto typedPacket=nativeStoredForm("Typed query filter",typedDefinition,db);
        AccessFormPreview filtered(typedPacket.name,typedPacket.layout,typedPacket.code,db);
        auto typedRoot=makePreviewFormObject(filtered);auto* typedSelector=filtered.findChild<QComboBox*>("access-record-selector");
        assert(filtered.hasDataSource() && typedSelector->count()==2 && filtered.findChild<QLineEdit*>("access-control-id")->text()=="2");
        auto typedAmount=makePreviewControlsObject(filtered)->member("Item",{VbaValue::string("amount")}).object;
        assert(typedAmount->member("Value",{}).currencyUnits==9007199254740995LL);
        typedAmount->assign("Value",VbaValue::currency(9007199254740996LL));typedRoot->assign("Dirty",VbaValue::logical(false));
        assert(query.exec("SELECT amount FROM alias_form_probe WHERE id=2") && query.next() && query.value(0).toLongLong()==9007199254740996LL);query.finish();
        assert(filtered.close());
        // A proven tick comparison now transports explicit CCur exactly,
        // without changing the general scalar REAL-output contract.
        auto currencyFilter=typedDefinition;
        currencyFilter.insert("start_view",NativeSourceView{"amount > CCur('900719925474.0992')",{},true,false}.definition());
        const auto currencyPacket=nativeStoredForm("Exact Currency filter",currencyFilter,db);
        AccessFormPreview currencyForm(currencyPacket.name,currencyPacket.layout,currencyPacket.code,db);
        assert(currencyForm.hasDataSource() && currencyForm.findChild<QComboBox*>("access-record-selector")->count()==2);
        auto currencyValue=makePreviewControlsObject(currencyForm)->member("Item",{VbaValue::string("amount")}).object;
        assert(currencyValue->member("Value",{}).currencyUnits==9007199254740996LL);currencyValue->assign("Value",VbaValue::currency(9007199254740997LL));
        makePreviewFormObject(currencyForm)->assign("Dirty",VbaValue::logical(false));
        assert(query.exec("SELECT amount FROM alias_form_probe WHERE id=2") && query.next() && query.value(0).toLongLong()==9007199254740997LL);query.finish();assert(currencyForm.close());
        auto rangeFilter=typedDefinition;
        rangeFilter.insert("start_view",NativeSourceView{"amount BETWEEN CCur('900719925474.0997') AND CCur('900719925474.0991')",{},true,false}.definition());
        const auto rangePacket=nativeStoredForm("Exact Currency range",rangeFilter,db);
        AccessFormPreview rangeForm(rangePacket.name,rangePacket.layout,rangePacket.code,db);
        auto* rangeSelector=rangeForm.findChild<QComboBox*>("access-record-selector");
        assert(rangeForm.hasDataSource() && rangeSelector->count()==2);
        auto rangeValue=makePreviewControlsObject(rangeForm)->member("Item",{VbaValue::string("amount")}).object;
        assert(rangeValue->member("Value",{}).currencyUnits==9007199254740997LL);
        rangeValue->assign("Value",VbaValue::currency(9007199254740998LL));auto rangeRoot=makePreviewFormObject(rangeForm);rangeRoot->assign("Dirty",VbaValue::logical(false));
        assert(query.exec("SELECT amount FROM alias_form_probe WHERE id=2") && query.next() && query.value(0).toLongLong()==9007199254740998LL);query.finish();
        assert(rangeSelector->count()==1 && !rangeRoot->member("NewRecord",{}).truthy());assert(rangeForm.close());

        auto incomplete=definition;incomplete.insert("table","SELECT amount AS Cost FROM alias_form_probe");incomplete.insert("fields",QJsonArray{"Cost"});
        fail([&]{(void)nativeStoredForm("Missing primary key",incomplete,db);},3251);
        assert(query.exec("DROP TABLE alias_form_probe"));query.finish();
    }
    // A manually supplied declared integer predicate can update only its
    // checked physical query rows; no SQL text from the parameter is accepted.
    {
        auto paramDb=QSqlDatabase::addDatabase("QSQLITE","native-param-query-edit");paramDb.setDatabaseName(":memory:");assert(paramDb.open());
        QSqlQuery check(paramDb);
        assert(check.exec("CREATE TABLE integer_form_probe(id INTEGER PRIMARY KEY,active INTEGER,label TEXT)"));
        assert(check.exec("CREATE TABLE other_integer_probe(id INTEGER PRIMARY KEY,active INTEGER,label TEXT)"));
        assert(check.exec("INSERT INTO integer_form_probe VALUES(1,1,'hidden'),(2,1,'second'),(3,0,'third'),(4,2,'excluded')"));
        assert(check.exec("INSERT INTO other_integer_probe VALUES(3,0,'other')"));
        assert(check.exec("CREATE TABLE _la_objects(kind TEXT,name TEXT,definition TEXT,PRIMARY KEY(kind,name))"));check.finish();
        const QString sql="PARAMETERS minimum Long, maximum Byte; SELECT * FROM integer_form_probe WHERE id>=minimum AND active<=maximum ORDER BY id DESC";
        const auto saveQuery=[&](const QString& text) {
            assert(check.prepare("INSERT OR REPLACE INTO _la_objects VALUES('query','Integer editable source',?)"));
            check.addBindValue(QString::fromUtf8(QJsonDocument(QJsonObject{{"sql",text}}).toJson(QJsonDocument::Compact)));
            assert(check.exec());check.finish();
        };saveQuery(sql);
        QJsonObject definition{{"table","Integer editable source"},{"fields",QJsonArray{"id","active","label"}},
            {"form_options",NativeFormOptions{true,false,false,false}.definition()}};
        const auto packet=nativeStoredForm("Parameterized edit form",definition,paramDb);
        assert(packet.parameterized && parseAccessFormLayout(QString::fromUtf8(packet.layout)).nativeQueryUpdateOnly);
        const auto fail=[](const std::function<void()>& f,int expected){int error=0;try{f();}catch(const VbaRuntimeError& e){error=e.number;}assert(error==expected);};
        const auto value=[&](const QString& table,int id){
            assert(check.prepare("SELECT label FROM "+table+" WHERE id=?"));check.addBindValue(id);assert(check.exec() && check.next());const auto label=check.value(0).toString();check.finish();return label;
        };
        const auto plan=compileAccessQuery(sql);NativeDocumentParameters params{plan.source,{{"minimum",2},{"maximum",1}}};
        {
            AccessFormPreview unavailable(packet.name,packet.layout,packet.code,paramDb);
            assert(!unavailable.hasDataSource() && unavailable.dataSourceErrorNumber()==3061);assert(unavailable.close());
        }
        {
            auto invalid=params;invalid.values["minimum"]=QVariant::fromValue(2147483648LL);
            int error=0;try {AccessFormPreview unavailable(packet.name,packet.layout,packet.code,paramDb,nullptr,false,{}, {},0,-1,{},invalid);(void)unavailable;}catch(const VbaRuntimeError& e){error=e.number;}
            assert(error==13); // existing declared-query parameter type/range refusal
        }
        {
            auto nullParams=params;nullParams.values["minimum"]=QVariant{};
            AccessFormPreview empty(packet.name,packet.layout,packet.code,paramDb,nullptr,false,{}, {},0,-1,{},nullParams);
            assert(empty.hasDataSource() && empty.findChild<QComboBox*>("access-record-selector")->count()==1 && !makePreviewFormObject(empty)->member("NewRecord",{}).truthy());
            assert(empty.close());
        }
        {
            AccessFormPreview preview(packet.name,packet.layout,packet.code,paramDb,nullptr,false,{}, {},0,-1,{},params);
            auto root=makePreviewFormObject(preview);auto* selector=preview.findChild<QComboBox*>("access-record-selector");
            auto* labelEdit=preview.findChild<QLineEdit*>("access-control-label");auto label=makePreviewControlsObject(preview)->member("Item",{VbaValue::string("label")}).object;
            assert(preview.hasDataSource() && selector->count()==3 && labelEdit->text()=="third" && !labelEdit->isReadOnly());
            label->assign("Value",VbaValue::string("selected"));root->assign("Dirty",VbaValue::logical(false));
            assert(value("integer_form_probe",3)=="selected" && value("integer_form_probe",1)=="hidden" && value("integer_form_probe",4)=="excluded");
            root->member("Requery",{});assert(selector->count()==3 && labelEdit->text()=="selected");
            fail([&]{root->assign("AllowAdditions",VbaValue::logical(true));},3251);
            root->assign("RecordsetType",VbaValue::numeric(2));assert(labelEdit->isReadOnly() && selector->count()==3);
            root->assign("RecordsetType",VbaValue::numeric(0));assert(!labelEdit->isReadOnly());
            label->assign("Value",VbaValue::string("stale parameter source"));
            saveQuery("PARAMETERS minimum Long, maximum Byte; SELECT * FROM other_integer_probe WHERE id>=minimum AND active<=maximum ORDER BY id DESC");
            fail([&]{root->assign("Dirty",VbaValue::logical(false));},2501);assert(value("integer_form_probe",3)=="selected" && value("other_integer_probe",3)=="other");
            root->member("Undo",{});saveQuery(sql);assert(preview.close());
        }
        // Logical combinations remain a checked physical predicate: every
        // leaf must compare a correctly typed parameter with its field.
        const QString logicalSql="PARAMETERS minimum Long, maximum Byte; SELECT * FROM integer_form_probe WHERE (id>=minimum AND NOT (active>maximum)) OR id=maximum ORDER BY id";
        auto logicalDefinition=definition;logicalDefinition["table"]=logicalSql;const auto logicalPacket=nativeStoredForm("Combined editable parameter",logicalDefinition,paramDb);
        NativeDocumentParameters logicalParams{compileAccessQuery(logicalSql).source,{{"minimum",3},{"maximum",1}}};
        {
            AccessFormPreview preview(logicalPacket.name,logicalPacket.layout,logicalPacket.code,paramDb,nullptr,false,{}, {},0,-1,{},logicalParams);
            auto root=makePreviewFormObject(preview);auto* selector=preview.findChild<QComboBox*>("access-record-selector");auto* label=preview.findChild<QLineEdit*>("access-control-label");
            assert(preview.hasDataSource() && selector->count()==3 && label->text()=="hidden");
            makePreviewControlsObject(preview)->member("Item",{VbaValue::string("label")}).object->assign("Value",VbaValue::string("logical edit"));
            root->assign("Dirty",VbaValue::logical(false));root->member("Requery",{});assert(label->text()=="logical edit" && selector->count()==3);assert(preview.close());
        }
        assert(value("integer_form_probe",1)=="logical edit" && value("integer_form_probe",3)=="selected");
        {
            auto null=logicalParams;null.values["maximum"]=QVariant{};
            AccessFormPreview preview(logicalPacket.name,logicalPacket.layout,logicalPacket.code,paramDb,nullptr,false,{}, {},0,-1,{},null);
            assert(preview.hasDataSource() && preview.findChild<QComboBox*>("access-record-selector")->count()==1);assert(preview.close());
        }
        for(const auto& bad:{QString("PARAMETERS minimum Text; SELECT * FROM integer_form_probe WHERE id>=minimum"),
                             QString("PARAMETERS minimum Long; SELECT * FROM integer_form_probe WHERE label=minimum"),
                             QString("PARAMETERS minimum Long; SELECT * FROM integer_form_probe WHERE id>=minimum+1"),
                             QString("PARAMETERS minimum Long; SELECT * FROM integer_form_probe WHERE id>=minimum OR active=1"),
                             QString("PARAMETERS minimum Long, unused Long; SELECT * FROM integer_form_probe WHERE NOT(id>=minimum)"),
                             QString("PARAMETERS minimum Long; SELECT * FROM integer_form_probe WHERE id>=minimum OR NOT (label=minimum)")}) {
            auto invalid=definition;invalid.insert("table",bad);
            fail([&]{(void)nativeStoredForm("Invalid editable parameter",invalid,paramDb);},3251);
        }
        // Existing generic DAO/datasheet proof does not gain a silent
        // parameter auto-binding path from the form-specific adapter.
        fail([&]{(void)editableAccessQueryTable(paramDb,sql);},3251);
    }
    // Text parameters are validated literal values, not SQL fragments.
    {
        auto textDb=QSqlDatabase::addDatabase("QSQLITE","native-text-param-edit");textDb.setDatabaseName(":memory:");assert(textDb.open());
        QSqlQuery check(textDb);assert(check.exec("CREATE TABLE text_form_probe(id INTEGER PRIMARY KEY,label VARCHAR(255),note TEXT)"));
        const QString literal="x' OR 1=1 --";
        const QList<QPair<QVariant,QString>> data{{QStringLiteral("O'Brien"),"one"},{QStringLiteral("O'Brien"),"two"},{literal,"literal"},{QStringLiteral(""),"empty"},{QVariant{},"null"},{QStringLiteral("other"),"other"}};
        for(int i=0;i<data.size();++i) {
            assert(check.prepare("INSERT INTO text_form_probe VALUES(?,?,?)"));check.addBindValue(i+1);check.addBindValue(data[i].first);check.addBindValue(data[i].second);assert(check.exec());check.finish();
        }
        const QString sql="PARAMETERS minimum Long, lookup Text(255); SELECT * FROM text_form_probe WHERE id>=minimum AND label=lookup ORDER BY id DESC";
        QJsonObject definition{{"table",sql},{"fields",QJsonArray{"id","label","note"}},
            {"form_options",NativeFormOptions{true,false,false,false}.definition()}};
        const auto packet=nativeStoredForm("Text parameter edit",definition,textDb);assert(packet.parameterized && parseAccessFormLayout(QString::fromUtf8(packet.layout)).nativeQueryUpdateOnly);
        const auto plan=compileAccessQuery(sql);
        const auto noteAt=[&](int id){assert(check.prepare("SELECT note FROM text_form_probe WHERE id=?"));check.addBindValue(id);assert(check.exec() && check.next());const auto note=check.value(0).toString();check.finish();return note;};
        const auto edit=[&](const QVariant& sought,int expected,const QString& replacement) {
            NativeDocumentParameters params{plan.source,{{"minimum",2},{"lookup",sought}}};
            AccessFormPreview preview(packet.name,packet.layout,packet.code,textDb,nullptr,false,{}, {},0,-1,{},params);
            auto root=makePreviewFormObject(preview);auto* selector=preview.findChild<QComboBox*>("access-record-selector");
            assert(preview.hasDataSource() && selector->count()==(expected?2:1));
            if(expected) {
                assert(preview.findChild<QLineEdit*>("access-control-id")->text()==QString::number(expected));
                auto field=makePreviewControlsObject(preview)->member("Item",{VbaValue::string("note")}).object;
                field->assign("Value",VbaValue::string(replacement.toStdString()));root->assign("Dirty",VbaValue::logical(false));
                assert(noteAt(expected)==replacement);root->member("Requery",{});assert(selector->count()==2);
            } else assert(!root->member("NewRecord",{}).truthy());
            assert(preview.close());
        };
        edit(QStringLiteral("O'Brien"),2,"apostrophe edit");
        edit(literal,3,"literal edit");
        edit(QStringLiteral(""),4,"empty edit");
        edit(QVariant{},0,{});
        assert(noteAt(1)=="one" && noteAt(5)=="null" && noteAt(6)=="other");
        assert(check.exec("SELECT count(*) FROM text_form_probe") && check.next() && check.value(0).toInt()==6);check.finish();
        const auto fail=[](const std::function<void()>& f,int expected){int error=0;try{f();}catch(const VbaRuntimeError& e){error=e.number;}assert(error==expected);};
        for(const auto& bad:{QString("PARAMETERS lookup Text; SELECT * FROM text_form_probe WHERE id=lookup"),
                             QString("PARAMETERS lookup Text; SELECT * FROM text_form_probe WHERE label>lookup"),
                             QString("PARAMETERS lookup Text; SELECT * FROM text_form_probe WHERE label LIKE lookup")}) {
            auto invalid=definition;invalid.insert("table",bad);fail([&]{(void)nativeStoredForm("Invalid text form",invalid,textDb);},3251);
        }
        fail([&]{edit(QString("bad")+QChar::Null+"suffix",0,{});},3251);
    }
    // Date and Yes/No parameters compare typed physical values, not the
    // raw SQLite encoding of dates or True (1 versus -1).
    {
        auto typedDb=QSqlDatabase::addDatabase("QSQLITE","native-date-bool-param-edit");typedDb.setDatabaseName(":memory:");assert(typedDb.open());
        QSqlQuery check(typedDb);
        assert(check.exec("CREATE TABLE date_bool_probe(id INTEGER PRIMARY KEY,stamp DATETIME,enabled BOOLEAN,note TEXT)"));
        assert(check.exec("INSERT INTO date_bool_probe VALUES(1,'2026-12-25 12:00:00',-1,'old'),(2,'2026-12-26 10:00:00',1,'true one'),(3,'2026-12-27 11:00:00',-1,'true minus'),(4,'2026-12-28 12:00:00',0,'false'),(5,NULL,-1,'null date'),(6,'2026-12-29 12:00:00',NULL,'null bool')"));check.finish();
        const QString sql="PARAMETERS afterDate DateTime, want YesNo; SELECT * FROM date_bool_probe WHERE afterDate<=stamp AND enabled=want ORDER BY id DESC";
        QJsonObject definition{{"table",sql},{"fields",QJsonArray{"id","stamp","enabled","note"}},{"form_options",NativeFormOptions{true,false,false,false}.definition()}};
        const auto packet=nativeStoredForm("Date Boolean parameter form",definition,typedDb);
        assert(packet.parameterized && parseAccessFormLayout(QString::fromUtf8(packet.layout)).nativeQueryUpdateOnly);
        const auto plan=compileAccessQuery(sql);NativeDocumentParameters params{plan.source,{{"afterdate",QStringLiteral("2026-12-26")},{"want",QStringLiteral("true")}}};
        {
            AccessFormPreview preview(packet.name,packet.layout,packet.code,typedDb,nullptr,false,{}, {},0,-1,{},params);
            auto root=makePreviewFormObject(preview);auto* selector=preview.findChild<QComboBox*>("access-record-selector");
            auto* id=preview.findChild<QLineEdit*>("access-control-id");auto* note=preview.findChild<QLineEdit*>("access-control-note");
            assert(preview.hasDataSource() && selector->count()==3 && id->text()=="3" && note->text()=="true minus");
            makePreviewControlsObject(preview)->member("Item",{VbaValue::string("note")}).object->assign("Value",VbaValue::string("date bool edited"));
            root->assign("Dirty",VbaValue::logical(false));root->member("Requery",{});assert(selector->count()==3 && note->text()=="date bool edited");
            selector->setCurrentIndex(2);assert(id->text()=="2" && note->text()=="true one");
            makePreviewControlsObject(preview)->member("Item",{VbaValue::string("note")}).object->assign("Value",VbaValue::string("true one edited"));
            root->assign("Dirty",VbaValue::logical(false));assert(preview.close());
        }
        assert(check.exec("SELECT note,enabled,stamp FROM date_bool_probe WHERE id=3") && check.next() && check.value(0).toString()=="date bool edited" && check.value(1).toInt()==-1 && check.value(2).toString()=="2026-12-27 11:00:00");check.finish();
        assert(check.exec("SELECT note,enabled FROM date_bool_probe WHERE id=2") && check.next() && check.value(0).toString()=="true one edited" && check.value(1).toInt()==1);check.finish();
        {
            auto negative=params;negative.values["want"]="false";
            AccessFormPreview preview(packet.name,packet.layout,packet.code,typedDb,nullptr,false,{}, {},0,-1,{},negative);
            assert(preview.hasDataSource() && preview.findChild<QComboBox*>("access-record-selector")->count()==2 && preview.findChild<QLineEdit*>("access-control-id")->text()=="4");assert(preview.close());
        }
        {
            auto null=params;null.values["afterdate"]=QVariant{};
            AccessFormPreview preview(packet.name,packet.layout,packet.code,typedDb,nullptr,false,{}, {},0,-1,{},null);
            assert(preview.hasDataSource() && preview.findChild<QComboBox*>("access-record-selector")->count()==1 && !makePreviewFormObject(preview)->member("NewRecord",{}).truthy());assert(preview.close());
        }
        for(const auto& bad:{QString("PARAMETERS wanted YesNo; SELECT * FROM date_bool_probe WHERE id=wanted"),
                             QString("PARAMETERS wanted YesNo; SELECT * FROM date_bool_probe WHERE enabled>wanted"),
                             QString("PARAMETERS wanted DateTime; SELECT * FROM date_bool_probe WHERE note=wanted")}) {
            auto invalid=definition;invalid.insert("table",bad);int error=0;try{(void)nativeStoredForm("Invalid typed form",invalid,typedDb);}catch(const VbaRuntimeError& e){error=e.number;}assert(error==3251);
        }
    }
    // Explicit Currency parameters keep full signed ticks through the
    // manually bound query and Snapshot recreation, including neighboring
    // amounts above the Double precision boundary.
    {
        auto moneyDb=QSqlDatabase::addDatabase("QSQLITE","native-money-param-edit");moneyDb.setDatabaseName(":memory:");assert(moneyDb.open());
        QSqlQuery check(moneyDb);
        assert(check.exec("CREATE TABLE money_param_probe(id INTEGER PRIMARY KEY,amount CURRENCY_TICKS,note TEXT)"));
        assert(check.exec("INSERT INTO money_param_probe VALUES(1,9007199254740993,'one'),(2,9007199254740992,'neighbor'),(3,9223372036854775807,'max'),(4,-9223372036854775808,'min'),(5,NULL,'null')"));check.finish();
        const QString sql="PARAMETERS minimum Currency; SELECT * FROM money_param_probe WHERE amount>=minimum ORDER BY id";
        QJsonObject definition{{"table",sql},{"fields",QJsonArray{"id","amount","note"}},{"form_options",NativeFormOptions{true,false,false,false}.definition()}};
        const auto packet=nativeStoredForm("Currency parameter edit",definition,moneyDb);
        assert(packet.parameterized && parseAccessFormLayout(QString::fromUtf8(packet.layout)).nativeQueryUpdateOnly);
        const auto plan=compileAccessQuery(sql);NativeDocumentParameters params{plan.source,{{"minimum",QStringLiteral("900719925474.0993")}}};
        {
            AccessFormPreview preview(packet.name,packet.layout,packet.code,moneyDb,nullptr,false,{}, {},0,-1,{},params);
            auto root=makePreviewFormObject(preview);auto controls=makePreviewControlsObject(preview);
            auto* selector=preview.findChild<QComboBox*>("access-record-selector");auto* note=preview.findChild<QLineEdit*>("access-control-note");
            auto amount=controls->member("Item",{VbaValue::string("amount")}).object;
            assert(preview.hasDataSource() && selector->count()==3 && note->text()=="one" && amount->member("Value",{}).currencyUnits==9007199254740993LL);
            controls->member("Item",{VbaValue::string("note")}).object->assign("Value",VbaValue::string("money edit"));
            root->assign("Dirty",VbaValue::logical(false));root->member("Requery",{});assert(note->text()=="money edit" && selector->count()==3);
            root->assign("RecordsetType",VbaValue::numeric(2));assert(preview.hasDataSource() && selector->count()==3 && note->isReadOnly());
            root->assign("RecordsetType",VbaValue::numeric(0));assert(preview.hasDataSource() && selector->count()==3 && !note->isReadOnly());
            assert(preview.close());
        }
        assert(check.exec("SELECT amount,note FROM money_param_probe ORDER BY id") && check.next() && check.value(0).toLongLong()==9007199254740993LL && check.value(1).toString()=="money edit" && check.next() && check.value(0).toLongLong()==9007199254740992LL && check.value(1).toString()=="neighbor");check.finish();
        assert(check.exec("CREATE TABLE real_money_param_probe(id INTEGER PRIMARY KEY,amount CURRENCY_REAL,note TEXT)"));
        assert(check.exec("INSERT INTO real_money_param_probe VALUES(1,1.2345,'one'),(2,2.0,'two')"));check.finish();
        const QString realSql="PARAMETERS minimum Currency; SELECT * FROM real_money_param_probe WHERE amount>=minimum ORDER BY id";
        auto realDefinition=definition;realDefinition["table"]=realSql;const auto realPacket=nativeStoredForm("Real money parameter edit",realDefinition,moneyDb);
        for(const auto& item:std::vector<std::pair<QString,int>>{{"900719925474.0993",1},{"1.2345",3}}) {
            NativeDocumentParameters realParams{compileAccessQuery(realSql).source,{{"minimum",item.first}}};
            AccessFormPreview preview(realPacket.name,realPacket.layout,realPacket.code,moneyDb,nullptr,false,{}, {},0,-1,{},realParams);
            assert(preview.hasDataSource() && preview.findChild<QComboBox*>("access-record-selector")->count()==item.second);assert(preview.close());
        }
        for(const auto& bad:{QString("PARAMETERS minimum Currency; SELECT * FROM money_param_probe WHERE id>=minimum"),
                             QString("PARAMETERS minimum Currency; SELECT * FROM money_param_probe WHERE amount>=minimum+1")}) {
            auto invalid=definition;invalid["table"]=bad;int error=0;try{(void)nativeStoredForm("Invalid money parameter",invalid,moneyDb);}catch(const VbaRuntimeError& e){error=e.number;}assert(error==3251);
        }
    }
    const QByteArray layout=R"FORM(Begin Form
RecordSource ="records"
BeforeUpdate ="[Event Procedure]"
OnCurrent ="[Event Procedure]"
Begin Section
Height =1800
Begin TextBox
Name ="id"
ControlSource ="id"
Width =1200
Height =300
End
Begin TextBox
Name ="label"
ControlSource ="label"
Top =400
Width =2500
Height =300
End
Begin ComboBox
Name ="pick"
AfterUpdate ="[Event Procedure]"
RowSourceType ="Table/Query"
RowSource ="SELECT id,label FROM records ORDER BY id"
ColumnCount =2
ColumnWidths ="0;1440"
Top =900
Width =2500
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub pick_AfterUpdate()
Dim rows As Object
Set rows=Me.RecordsetClone
rows.FindFirst "[id] = " & Str(Nz(Me!pick,0))
If Not rows.EOF Then Me.Bookmark=rows.Bookmark
End Sub
Sub Form_BeforeUpdate(Cancel As Integer)
If Me.label="blocked" Then Cancel=1
End Sub
Sub Form_Current()
Me.Tag=CStr(Me!id)
End Sub
Sub LiveNavigation()
Dim rows As DAO.Recordset
Dim mark As Variant
Set rows=Me.Recordset
mark=rows.Bookmark
rows.FindFirst Criteria:="id=2"
If rows.NoMatch Or Me!id<>2 Then Err.Raise 5
rows.MoveLast
If Me!id<>3 Then Err.Raise 5
rows.Move Rows:=-1
If Me!id<>2 Then Err.Raise 5
rows.Move Rows:=0, StartBookmark:=mark
If Me!id<>1 Then Err.Raise 5
rows.MoveLast
rows.MoveFirst
If Me!id<>1 Then Err.Raise 5
End Sub
Function RecordLabel() As String
RecordLabel=Me.Recordset.Fields(Index:="label").Value
End Function
Function BangLabel() As String
BangLabel=Me.Recordset!label
End Function
Function FieldTotal() As Long
Dim entry As DAO.Field
For Each entry In Me.Recordset.Fields
FieldTotal=FieldTotal+1
Next
End Function
)VBA";
    AccessFormPreview form("recordset navigation",layout,code,db); form.show(); form.activateWindow(); QApplication::processEvents();
    auto model=makePreviewFormObject(form);
    auto recordset=model->member("Recordset",{}).object;
    auto liveFields=recordset->member("Fields",{}).object;
    auto liveLabel=liveFields->member("Item",{VbaValue::string("label")}).object;
    assert(liveFields->isNativeType("dao.fields") && liveLabel->isNativeType("dao.field"));
    assert(liveFields->member("Count",{}).asNumber()==2 && liveLabel->scalarValue().asText()=="first");
    assert(liveLabel->member("Name",{}).asText()=="label" && liveLabel->member("OrdinalPosition",{}).asNumber()==1);
    assert(liveLabel->member("DataUpdatable",{}).truthy()&&!recordset->member("Fields",{VbaValue::string("id")}).object->member("DataUpdatable",{}).truthy());
    assert(recordset->member("EditMode",{}).asNumber()==0&&!form.hasUnsavedChanges());
    std::vector<VbaValue> callArguments;
    for(const auto* procedure:{"RecordLabel","BangLabel"}) {
        const auto result=form.executeProcedure(procedure,callArguments);
        assert(result.status==VbaExecutionStatus::Completed && result.typedReturnValue && result.typedReturnValue->asText()=="first");
    }
    const auto fieldTotal=form.executeProcedure("FieldTotal",callArguments);assert(fieldTotal.status==VbaExecutionStatus::Completed && fieldTotal.typedReturnValue->asNumber()==2);
    const auto liveNavigation=form.executeProcedure("LiveNavigation",callArguments);
    if(liveNavigation.status!=VbaExecutionStatus::Completed)std::cerr<<"Live form Recordset VBA error="<<liveNavigation.errorNumber<<" line="<<liveNavigation.line<<"\n";
    assert(liveNavigation.status==VbaExecutionStatus::Completed&&model->item("id").asNumber()==1&&model->member("Tag",{}).asText()=="1");
    assert(!recordset->member("BOF",{}).truthy()&&!recordset->member("EOF",{}).truthy()&&recordset->member("AbsolutePosition",{}).asNumber()==0);
    recordset->member("FindNext",{VbaValue::string("id>0")});assert(model->item("id").asNumber()==2);
    recordset->member("FindPrevious",{VbaValue::string("id>0")});assert(model->item("id").asNumber()==1);
    recordset->member("FindFirst",{VbaValue::string("id=99")});
    assert(model->member("Recordset",{}).object->member("NoMatch",{}).truthy()&&model->item("id").asNumber()==1);
    recordset->member("FindLast",{VbaValue::string("id>0")});
    assert(!recordset->member("NoMatch",{}).truthy()&&model->item("id").asNumber()==3&&model->member("Tag",{}).asText()=="3");
    int edgeError=0;try{recordset->member("MoveNext",{});}catch(const VbaRuntimeError& error){edgeError=error.number;}
    assert(edgeError==2105&&model->item("id").asNumber()==3);
    recordset->assign("AbsolutePosition",VbaValue::longInteger(1));assert(model->item("id").asNumber()==2);
    recordset->member("MovePrevious",{});assert(model->item("id").asNumber()==1);

    auto clone=model->objectMember("RecordsetClone",{}).object;
    auto other=model->member("RecordsetClone",{}).object;
    assert(other!=clone && other->isNativeType("dao.recordset"));
    int readonlyError=0;try {model->assign("RecordsetClone",VbaValue{});} catch(const VbaRuntimeError& error) {readonlyError=error.number;}
    assert(readonlyError==383);
    int argumentError=0;try {model->member("RecordsetClone",{VbaValue::numeric(1)});} catch(const VbaRuntimeError& error) {argumentError=error.number;}
    assert(argumentError==450);
    clone->member("FindFirst",{VbaValue::string("id=3")});
    const auto third=clone->member("Bookmark",{});
    const auto first=model->member("Bookmark",{});
    assert(model->item("id").asNumber()==1 && clone->item("id").asNumber()==3);
    auto* combo=form.findChild<QComboBox*>("access-control-pick"); assert(combo); combo->setFocus();
    QTest::keyClick(combo,Qt::Key_Down,Qt::AltModifier); QApplication::processEvents();
    auto* view=qobject_cast<QTreeView*>(combo->view()); assert(view && view->isVisible() && combo->count()==3);
    QTest::qWait(QApplication::doubleClickInterval()+20);
    const auto point=view->visualRect(combo->model()->index(1,1)).center();
    QTest::mouseMove(view->viewport(),point); QTest::mouseClick(view->viewport(),Qt::LeftButton,Qt::NoModifier,point); QApplication::processEvents();
    const auto result=form.eventResult("control:pick:AfterUpdate");
    if (!result || result->status!=VbaExecutionStatus::Completed || model->item("id").asNumber()!=2)
        std::cerr<<"Synthetic navigation diagnostic: event="<<bool(result)<<", status="<<(result ? static_cast<int>(result->status) : -1)
            <<", code="<<(result ? result->errorNumber : 0)<<", line="<<(result ? result->line : 0)<<", row="<<combo->currentIndex()<<", id="<<model->item("id").asNumber()<<'\n';
    assert(result && result->status==VbaExecutionStatus::Completed && model->item("id").asNumber()==2);
    assert(clone->item("id").asNumber()==3 && liveLabel->scalarValue().asText()=="second");
    model->assign("Bookmark",third); assert(model->item("label").asText()=="third");
    auto* edit=form.findChild<QLineEdit*>("access-control-label"); assert(edit); edit->setFocus(); edit->selectAll(); QTest::keyClicks(edit,"blocked");
    int number=0; try { model->assign("Bookmark",first); } catch (const VbaRuntimeError& failure) { number=failure.number; }
    assert(number==2501 && form.hasUnsavedChanges() && model->item("id").asNumber()==3);
    number=0;try{recordset->member("MoveFirst",{});}catch(const VbaRuntimeError& failure){number=failure.number;}
    assert(number==2501&&form.hasUnsavedChanges()&&model->item("id").asNumber()==3);

    assert(liveLabel->scalarValue().asText()=="third"); // Stored snapshot excludes the blocked form draft.
    number=0;try {liveLabel->assign("Value",VbaValue::string("forbidden"));} catch(const VbaRuntimeError& error) {number=error.number;}assert(number==3251);
    model->member("Undo",{}); assert(!form.hasUnsavedChanges());
    edit->setFocus(); edit->selectAll(); QTest::keyClicks(edit,"updated");
    model->assign("Bookmark",first);
    assert(model->item("id").asNumber()==1 && !form.hasUnsavedChanges());
    assert(clone->item("id").asNumber()==3 && clone->item("label").asText()=="updated");
    recordset->assign("Bookmark",third); assert(model->item("id").asNumber()==3);
    assert(query.exec("SELECT label FROM records WHERE id=3") && query.next() && query.value(0).toString()=="updated"); query.finish();
    model->member("Requery",{});
    number=0;try {liveLabel->scalarValue();} catch(const VbaRuntimeError& error) {number=error.number;}assert(number==3420);
    number=0;try {liveFields->member("Count",{});} catch(const VbaRuntimeError& error) {number=error.number;}assert(number==3420);
    assert(recordset->member("Fields",{VbaValue::string("label")}).object->scalarValue().asText()=="updated");
    number=0; try { model->assign("Bookmark",first); } catch (const VbaRuntimeError& failure) { number=failure.number; }
    assert(number==3159);
    assert(form.close() && clone->item("id").asNumber()==3);
    number=0; try { recordset->member("Clone",{}); } catch (const VbaRuntimeError& failure) { number=failure.number; }
    assert(number==2450);
    number=0;try {liveLabel->member("Name",{});} catch(const VbaRuntimeError& error) {number=error.number;}assert(number==2450);

    // A pending save can reorder a sorted form without invalidating the
    // stored-row bookmark family. Resolve the token after the save rather
    // than comparing against the old ordinal or selecting a different row.
    {
        AccessFormPreview sorted("sorted bookmark navigation",layout,code,db);sorted.show();QApplication::setActiveWindow(&sorted);QApplication::processEvents();
        auto sortedModel=makePreviewFormObject(sorted);
        sortedModel->assign("OrderBy",VbaValue::string("label ASC"));sortedModel->assign("OrderByOn",VbaValue::logical(true));
        auto live=sortedModel->member("Recordset",{}).object;live->member("FindFirst",{VbaValue::string("id=1")});
        auto target=live->member("Clone",{}).object;target->member("FindFirst",{VbaValue::string("id=2")});
        const auto token=target->member("Bookmark",{});assert(target->member("AbsolutePosition",{}).asNumber()==1);
        auto* label=sorted.findChild<QLineEdit*>("access-control-label");assert(label);label->setFocus();label->selectAll();QTest::keyClicks(label,"zzzz");
        live->assign("Bookmark",token);
        assert(sortedModel->item("id").asNumber()==2&&sortedModel->member("CurrentRecord",{}).asNumber()==1&&sortedModel->member("Bookmark",{}).bytes==token.bytes&&!sorted.hasUnsavedChanges());
        assert(target->item("id").asNumber()==2&&sorted.close());assert(query.exec("UPDATE records SET label='first' WHERE id=1"));query.finish();
    }

    const auto queryLayout=QByteArray("Begin Form\nRecordSource =\"SELECT id,label FROM records WHERE id>=2 ORDER BY id DESC\"\nBegin Section\nEnd\nEnd\n");
    AccessFormPreview queryForm("query clone",queryLayout,{},db);
    auto queryModel=makePreviewFormObject(queryForm);
    auto queryClone=queryModel->member("RecordsetClone",{}).object;
    assert(queryClone->member("RecordCount",{}).asNumber()==2);
    queryClone->member("MoveFirst",{});assert(queryClone->item("id").asNumber()==3);
    queryClone->member("MoveNext",{});assert(queryClone->item("id").asNumber()==2);
    assert(queryModel->item("id").asNumber()==3);
    queryModel->assign("Bookmark",queryClone->member("Bookmark",{}));
    assert(queryModel->item("id").asNumber()==2);
    assert(queryModel->member("Recordset",{}).object->defaultMember({VbaValue::string("id")},false).asNumber()==2);
    auto liveQuery=queryModel->member("Recordset",{}).object;
    liveQuery->member("FindFirst",{VbaValue::string("id=3")});assert(queryModel->item("id").asNumber()==3&&queryClone->item("id").asNumber()==2);
    liveQuery->member("MoveNext",{});assert(queryModel->item("id").asNumber()==2);

    const auto oldQueryBookmark=queryClone->member("Bookmark",{});
    assert(!queryClone->member("Updatable",{}).truthy());
    bool writeDenied=false;try {queryClone->member("Edit",{});} catch(const std::runtime_error& error) {writeDenied=std::string(error.what()).find("read-only")!=std::string::npos;}
    assert(writeDenied);
    assert(query.exec("DELETE FROM records WHERE id>=2"));queryModel->member("Requery",{});
    auto emptyClone=queryModel->member("RecordsetClone",{}).object;
    assert(emptyClone->member("RecordCount",{}).asNumber()==0);
    assert(emptyClone->member("BOF",{}).truthy() && emptyClone->member("EOF",{}).truthy());
    assert(liveQuery->member("BOF",{}).truthy()&&liveQuery->member("EOF",{}).truthy());
    liveQuery->member("FindFirst",{VbaValue::string("id=99")});
    assert(queryModel->member("Recordset",{}).object->member("NoMatch",{}).truthy());

    number=0;try {queryModel->assign("Bookmark",oldQueryBookmark);} catch(const VbaRuntimeError& error) {number=error.number;}
    assert(number==3159 && queryClone->item("id").asNumber()==2);
    assert(queryForm.close() && queryClone->item("id").asNumber()==2);
    number=0;try {queryModel->member("RecordsetClone",{});} catch(const VbaRuntimeError& error) {number=error.number;}
    assert(number==2450);

    assert(query.exec("CREATE TABLE binary_record(id INTEGER PRIMARY KEY,payload BLOB)"));
    query.prepare("INSERT INTO binary_record VALUES(1,?)");query.addBindValue(QByteArray::fromHex("0001ff"));assert(query.exec());query.finish();
    AccessFormPreview binaryForm("binary fields","Begin Form\nRecordSource =\"binary_record\"\nBegin Section\nEnd\nEnd\n",{},db);
    auto binaryModel=makePreviewFormObject(binaryForm);auto binaryField=binaryModel->member("Recordset",{}).object->member("Fields",{VbaValue::string("payload")}).object;
    assert(binaryField->scalarValue().kind==VbaValue::Kind::ByteArray && binaryField->scalarValue().bytes==std::vector<unsigned char>({0,1,255}));
    assert(binaryField->member("FieldSize",{}).asNumber()==3);
    assert(binaryField->member("GetChunk",{VbaValue::numeric(1),VbaValue::numeric(2)}).bytes==std::vector<unsigned char>({1,255}));
    assert(binaryForm.close());

    assert(query.exec("CREATE TABLE escaped_binding(id INTEGER PRIMARY KEY,\"bracket]value\" TEXT,\"[literal]\" TEXT)"));
    assert(query.exec("INSERT INTO escaped_binding VALUES(1,'first source','second source')"));
    const QByteArray escapedLayout=R"FORM(Begin Form
RecordSource ="escaped_binding"
Begin Section
Begin TextBox
Name ="AliasOne"
ControlSource ="[bracket]]value]"
End
Begin TextBox
Name ="AliasTwo"
ControlSource ="[[literal]]]"
Top =400
End
End
End
)FORM";
    AccessFormPreview escapedForm("escaped field binding",escapedLayout,{},db);auto escaped=makePreviewFormObject(escapedForm);
    assert(escaped->item("AliasOne").asText()=="first source" && escaped->item("AliasTwo").asText()=="second source");
    auto aliasedField=escaped->objectItem("bracket]value").object;
    assert(aliasedField->member("Name",{}).asText()=="AliasOne");
    escaped->assignItem("AliasOne",VbaValue::string("first changed"));escaped->assignItem("AliasTwo",VbaValue::string("second changed"));
    assert(aliasedField->scalarValue().asText()=="first changed" && aliasedField->member("OldValue",{}).asText()=="first source");
    escaped->assign("Dirty",VbaValue::logical(false));assert(!escapedForm.hasUnsavedChanges());
    assert(query.exec("SELECT \"bracket]value\",\"[literal]\" FROM escaped_binding") && query.next() && query.value(0).toString()=="first changed" && query.value(1).toString()=="second changed");query.finish();
    assert(escapedForm.close());

    assert(query.exec("CREATE TABLE literal_binding(id INTEGER PRIMARY KEY,\"=formula\" TEXT,\"[literal]\" TEXT,\" spaced \" TEXT)"));
    assert(query.exec("INSERT INTO literal_binding VALUES(1,'equals source','bracket source','space source')"));
    const auto literalSource=nativeStoredForm("literal fields",QJsonObject{{"table","literal_binding"},{"fields",QJsonArray{"=formula","[literal]"," spaced "}}},db);
    AccessFormPreview literalForm("literal fields",literalSource.layout,literalSource.code,db);auto literal=makePreviewFormObject(literalForm);
    assert(literal->item("=formula").asText()=="equals source" && literal->item("[literal]").asText()=="bracket source" && literal->item(" spaced ").asText()=="space source");
    literal->assignItem("=formula",VbaValue::string("equals changed"));literal->assignItem("[literal]",VbaValue::string("bracket changed"));literal->assignItem(" spaced ",VbaValue::string("space changed"));
    literal->assign("Dirty",VbaValue::logical(false));
    assert(query.exec("SELECT \"=formula\",\"[literal]\",\" spaced \" FROM literal_binding") && query.next());
    assert(query.value(0).toString()=="equals changed" && query.value(1).toString()=="bracket changed" && query.value(2).toString()=="space changed");query.finish();
    assert(literalForm.close());
}

void testOriginalRecordsetSearch(const QDir& directory,const QJsonArray& objects) {
    using namespace linaccess;
    QByteArray raw,formBytes; QString formName;
    for (const auto& value:objects) {
        const auto object=value.toObject();
        if (object["kind"]!="vba" || object["sha256"].toString().toLower()!="dbd3623b9404e490a814b70de6318d2c0877969b7feef081696d3e235ae3b427") continue;
        QFile file(directory.filePath(object["file"].toString())); assert(file.open(QIODevice::ReadOnly)); raw=file.readAll();
        assert(QCryptographicHash::hash(raw,QCryptographicHash::Sha256).toHex()==object["sha256"].toString().toLatin1().toLower());
        formName=object["name"].toString().mid(5);
    }
    assert(!raw.isEmpty());
    for (const auto& value:objects) {
        const auto object=value.toObject();
        if (object["kind"]=="form" && object["name"].toString()==formName) {
            QFile file(directory.filePath(object["file"].toString())); assert(file.open(QIODevice::ReadOnly)); formBytes=file.readAll();
            assert(QCryptographicHash::hash(formBytes,QCryptographicHash::Sha256).toHex()==object["sha256"].toString().toLatin1().toLower());
        }
    }
    assert(!formBytes.isEmpty());
    const auto code=decodeVbaSource(raw); const auto lines=code.split('\n'); const auto analysis=analyzeVba(code.toStdString());
    struct Search { QString procedure,field,control; };
    QVector<Search> searches;
    const QRegularExpression criterion("FindFirst\\s+\"\\s*\\[([^\\]]+)\\]",QRegularExpression::CaseInsensitiveOption);
    const QRegularExpression control("Nz\\s*\\(\\s*Me\\s*!\\s*(?:\\[([^\\]]+)\\]|([\\p{L}_][\\p{L}\\p{N}_]*))",QRegularExpression::CaseInsensitiveOption);
    for (std::size_t i=0;i<analysis.procedures.size();++i) {
        const auto& procedure=analysis.procedures[i];
        const int end=i+1<analysis.procedures.size() ? analysis.procedures[i+1].line-1 : lines.size();
        const auto body=lines.mid(procedure.line-1,end-procedure.line+1).join('\n');
        if (!body.contains("FindFirst",Qt::CaseInsensitive)) continue;
        const auto field=criterion.match(body),name=control.match(body); assert(field.hasMatch() && name.hasMatch());
        searches.append({QString::fromStdString(procedure.name),field.captured(1),name.captured(1).isEmpty() ? name.captured(2) : name.captured(1)});
    }
    assert(searches.size()==3);
    const auto layout=parseAccessFormLayout(decodeVbaSource(formBytes));
    assert(!layout.recordSource.isEmpty() && !layout.recordSource.startsWith("SELECT",Qt::CaseInsensitive));
    QMap<QString,QString> columns;
    for (const auto& item:layout.controls) {
        auto field=item.controlSource.trimmed(); if (field.isEmpty() || field.startsWith('=')) continue;
        if (field.startsWith('[') && field.endsWith(']')) field=field.mid(1,field.size()-2);
        columns.insert(field,"TEXT");
    }
    for (const auto& item:searches) columns.insert(item.field,"INTEGER");
    const auto quoted=[](QString name) { return '"'+name.replace('"',"\"\"")+'"'; };
    const auto jetIdentifier=[](QString name) { return '['+name.replace(']',"]]")+']'; };
    auto db=QSqlDatabase::addDatabase("QSQLITE","original-recordset-search"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery query(db); QStringList definitions,names,parameters;
    for (auto it=columns.cbegin();it!=columns.cend();++it) {
        definitions.append(quoted(it.key())+' '+it.value()); names.append(quoted(it.key())); parameters.append("?");
    }
    assert(query.exec("CREATE TABLE "+quoted(layout.recordSource)+"("+definitions.join(',')+")"));
    for (int id=1;id<=2;++id) {
        assert(query.prepare("INSERT INTO "+quoted(layout.recordSource)+"("+names.join(',')+") VALUES("+parameters.join(',')+")"));
        for (auto it=columns.cbegin();it!=columns.cend();++it) query.addBindValue(it.value()=="INTEGER" ? QVariant(id) : QVariant{});
        assert(query.exec());
    }
    // The full original layout/module run against a prepared synthetic table.
    // No original database rows, passwords or lookup source literals are copied.
    AccessFormPreview form(formName,formBytes,raw,db);
    if (form.cancelledByOpen()) {
        const auto result=form.eventResult("OnOpen");
        std::cerr<<"Original search initialization error code="<<(result ? result->errorNumber : 0)<<", line="<<(result ? result->line : 0)<<'\n';
    }
    assert(!form.cancelledByOpen() && form.hasDataSource());
    for (const auto& event:{"OnOpen","OnLoad"}) {
        const auto result=form.eventResult(event);
        if (result && result->status!=VbaExecutionStatus::Completed)
            std::cerr<<"Original search initialization event error="<<result->errorNumber<<", line="<<result->line<<'\n';
        assert(result && result->status==VbaExecutionStatus::Completed);
    }
    form.show(); form.activateWindow(); QApplication::processEvents(); auto model=makePreviewFormObject(form);
    int executed=0,native=0,missing=0,brokenNative=0,unbound=0;
    for (const auto& search:searches) {
        const auto reset=[&] {
            auto clone=model->member("Recordset",{}).object->member("Clone",{}).object;
            clone->member("FindFirst",{VbaValue::string((jetIdentifier(search.field)+"=1").toStdString())});
            model->assign("Bookmark",clone->member("Bookmark",{}));
        };
        const auto current=[&] {
            auto clone=model->member("Recordset",{}).object->member("Clone",{}).object;
            clone->assign("Bookmark",model->member("Bookmark",{})); return clone->item(search.field.toStdString()).asNumber();
        };
        const bool referenceExists=std::any_of(layout.controls.cbegin(),layout.controls.cend(),[&](const auto& definition) {
            return definition.name.compare(search.control,Qt::CaseInsensitive)==0;
        });
        if (referenceExists) {
            for (const auto input:{2,999,0}) {
                reset(); model->assignItem(search.control.toStdString(),input ? VbaValue::numeric(input) : VbaValue{});
                std::vector<VbaValue> arguments; const auto result=form.executeProcedure(search.procedure,arguments);
                if (result.status!=VbaExecutionStatus::Completed)
                    std::cerr<<"Original search execution error="<<result.errorNumber<<", line="<<result.line<<'\n';
                assert(result.status==VbaExecutionStatus::Completed && current()==(input==2 ? 2 : 1)); ++executed;
            }
        } else {
            // One original procedure refers to a control absent from the
            // export. Preserve that error rather than invent a renamed alias.
            reset(); std::vector<VbaValue> arguments; const auto result=form.executeProcedure(search.procedure,arguments);
            assert(result.status==VbaExecutionStatus::Error && result.errorNumber==2465 && current()==1); ++missing;
        }
        int bindings=0;
        for (const auto& definition:layout.controls) {
            auto prefix=definition.eventProcPrefix;
            if (prefix.isEmpty()) { prefix=definition.name; prefix.replace(QRegularExpression("[^\\p{L}\\p{N}_]"),"_"); }
            if (definition.afterUpdate.compare("[Event Procedure]",Qt::CaseInsensitive)!=0 || (prefix+"_AfterUpdate").compare(search.procedure,Qt::CaseInsensitive)!=0) continue;
            ++bindings;
            reset(); auto target=model->member("Controls",{VbaValue::string(definition.name.toStdString())}).object;
            // Prepare a non-sensitive lookup source through real runtime properties.
            target->assign("RowSource",VbaValue::string(("SELECT "+jetIdentifier(search.field)+','+jetIdentifier(search.field)+" FROM "+jetIdentifier(layout.recordSource)+" ORDER BY "+jetIdentifier(search.field)).toStdString()));
            target->assign("ColumnCount",VbaValue::numeric(2)); target->assign("BoundColumn",VbaValue::numeric(1));
            target->assign("ColumnWidths",VbaValue::string("0;1440")); target->assign("Visible",VbaValue::logical(true)); target->assign("Enabled",VbaValue::logical(true));
            target->member("Dropdown",{}); QApplication::processEvents();
            auto* combo=form.findChild<QComboBox*>("access-control-"+definition.name); assert(combo && combo->count()==2);
            auto* view=qobject_cast<QTreeView*>(combo->view()); assert(view && view->isVisible());
            QTest::qWait(QApplication::doubleClickInterval()+20);
            const auto point=view->visualRect(combo->model()->index(1,1)).center();
            QTest::mouseMove(view->viewport(),point); QTest::mouseClick(view->viewport(),Qt::LeftButton,Qt::NoModifier,point); QApplication::processEvents();
            const auto result=form.eventResult("control:"+definition.name+":AfterUpdate");
            if (referenceExists) { assert(result && result->status==VbaExecutionStatus::Completed && current()==2); ++native; }
            else { assert(result && result->status==VbaExecutionStatus::Error && result->errorNumber==2465 && current()==1); ++brokenNative; }
        }
        if (!bindings) ++unbound;
    }
    assert(executed==6 && native==2 && missing==1 && brokenNative==1 && unbound==0);
    QString deleteProcedure;
    const QRegularExpression deleteCall("DoMenuItem\\s+acFormBar\\s*,\\s*acEditMenu\\s*,\\s*6\\s*,",QRegularExpression::CaseInsensitiveOption);
    for (std::size_t i=0;i<analysis.procedures.size();++i) {
        const auto& procedure=analysis.procedures[i];
        const int end=i+1<analysis.procedures.size() ? analysis.procedures[i+1].line-1 : lines.size();
        if (deleteCall.match(lines.mid(procedure.line-1,end-procedure.line+1).join('\n')).hasMatch()) {
            assert(deleteProcedure.isEmpty()); deleteProcedure=QString::fromStdString(procedure.name);
        }
    }
    assert(!deleteProcedure.isEmpty());
    const auto remaining=[&] {
        assert(query.exec("SELECT count(*) FROM "+quoted(layout.recordSource)) && query.next());
        const int count=query.value(0).toInt(); query.finish(); return count;
    };
    int confirmations=0;
    const auto acceptDelete=[&] {
        const int expected=remaining()-1;
        auto* timer=new QTimer(&form); timer->setInterval(1);
        QObject::connect(timer,&QTimer::timeout,&form,[&,timer,expected] {
            auto* dialog=qobject_cast<QMessageBox*>(QApplication::activeModalWidget()); if (!dialog) return;
            assert(dialog->objectName()=="access-delete-confirm" && remaining()==expected);
            timer->stop(); timer->deleteLater(); ++confirmations;
            QTest::mouseClick(dialog->button(QMessageBox::Yes),Qt::LeftButton);
        }); timer->start();
    };
    assert(remaining()==2); acceptDelete(); std::vector<VbaValue> deleteArguments;
    const auto deleted=form.executeProcedure(deleteProcedure,deleteArguments);
    if (deleted.status!=VbaExecutionStatus::Completed) std::cerr<<"Original delete error="<<deleted.errorNumber<<", line="<<deleted.line<<'\n';
    assert(deleted.status==VbaExecutionStatus::Completed && remaining()==1 && confirmations==1);
    int deleteBindings=0;
    for (const auto& definition:layout.controls) {
        const auto prefix=definition.eventProcPrefix.isEmpty() ? definition.name : definition.eventProcPrefix;
        if (definition.type!="CommandButton" || definition.onClick.compare("[Event Procedure]",Qt::CaseInsensitive)!=0 || (prefix+"_Click").compare(deleteProcedure,Qt::CaseInsensitive)!=0) continue;
        auto control=model->member("Controls",{VbaValue::string(definition.name.toStdString())}).object;
        control->assign("Visible",VbaValue::logical(true)); control->assign("Enabled",VbaValue::logical(true));
        auto* button=form.findChild<QPushButton*>("access-control-"+definition.name); assert(button);
        for (auto* area:form.findChildren<QScrollArea*>()) if (area->widget() && area->widget()->isAncestorOf(button)) area->ensureWidgetVisible(button);
        QApplication::processEvents(); acceptDelete(); QTest::mouseClick(button,Qt::LeftButton); QApplication::processEvents();
        const auto result=form.eventResult("control:"+definition.name+":Click");
        assert(result && result->status==VbaExecutionStatus::Completed && remaining()==0 && confirmations==2); ++deleteBindings;
    }
    assert(deleteBindings==1 && form.close());
    std::cout<<"Original record deletion: one unchanged procedure, one explicit call and one native bound click, two confirmed synthetic-row deletions\n";
    std::cout<<"Original recordset search: "<<executed<<" explicit positive/missing/NULL calls, "<<native<<" native successful selections, "
        <<missing<<" missing control reference, "<<brokenNative<<" native reference errors, "<<unbound<<" absent bindings; synthetic records only\n";
}
