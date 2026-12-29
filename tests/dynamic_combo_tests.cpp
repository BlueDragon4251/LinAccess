#include "access_form_preview.hpp"
#include "access_form_objects.hpp"
#include "access_list_box.hpp"
#include "dao_database.hpp"
#include "native_schema_editor.hpp"
#include <QApplication>
#include <QScreen>
#include <QComboBox>
#include <QLineEdit>
#include <QTreeView>
#include <QSqlQuery>
#include <QTest>
#include <QTimer>
#include <QStyle>
#include <QStyleOptionComboBox>
#include <QHeaderView>
#include <QScrollBar>
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>
#include <iostream>

void testComboAutoPopup();
void testCommandRequery();
void testComboKeyboardRefresh();
void testComboListProperties();
void testNativeListBox();
void testColumnHeads();
void testMultiSelectListBox();
void testComboListRows();
void testComboListWidth();
void testComboLimitToList();
void testComboNotInList();

void testDynamicCombos() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dynamic-combos"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE choices(id INTEGER,label TEXT,extra REAL)"));
    assert(query.exec("INSERT INTO choices VALUES(10,'first',NULL),(20,'second',2.5)"));
    assert(query.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,choice INTEGER)"));
    assert(query.exec("INSERT INTO records VALUES(1,10)"));
    const QByteArray layout="Begin Form\nRecordSource =\"records\"\nBegin Section\nBegin ComboBox\nName =\"pick\"\nControlSource =\"choice\"\nWidth =3000\nHeight =300\nEnd\nEnd\nEnd\n";
    const QByteArray code=R"VBA(Sub Configure()
Me.pick.ColumnCount=3
Me.pick.BoundColumn=1
Me.pick.RowSourceType="Table/Query"
Me.pick.ColumnWidths="0;2.54 cm;720"
Me.pick.RowSource="SELECT id,label,extra FROM choices ORDER BY id"
End Sub
)VBA";
    AccessFormPreview form("dynamic",layout,code,db); form.show(); QApplication::processEvents();
    std::vector<VbaValue> none; assert(form.executeProcedure("Configure",none).status==linaccess::VbaExecutionStatus::Completed);
    auto root=makePreviewFormObject(form); auto control=root->objectMember("pick",{}).object;
    auto* combo=form.findChild<QComboBox*>("access-control-pick"); assert(combo);
    auto* view=qobject_cast<QTreeView*>(combo->view()); assert(view);
    assert(combo->count()==2 && combo->model()->columnCount()==3 && combo->modelColumn()==1);
    assert(view->isColumnHidden(0) && !view->isColumnHidden(1) && view->columnWidth(1)==96);
    assert(combo->currentText()=="first" && control->member("Value",{}).asNumber()==10);
    assert(control->member("Column",{VbaValue::numeric(2),VbaValue::numeric(0)}).kind==VbaValue::Kind::Null);
    assert(control->member("Column",{VbaValue::numeric(2),VbaValue::numeric(1)}).asNumber()==2.5);
    assert(control->member("ColumnCount",{}).asNumber()==3 && control->member("BoundColumn",{}).asNumber()==1);
    assert(control->member("RowSourceType",{}).asText()=="Table/Query");
    assert(control->member("ColumnWidths",{}).asText()=="0;2.54 cm;720");
    control->member("Dropdown",{}); QApplication::processEvents();
    const auto second=combo->model()->index(1,1);
    QTest::mouseClick(view->viewport(),Qt::LeftButton,Qt::NoModifier,view->visualRect(second).center()); QApplication::processEvents();
    assert(control->member("Value",{}).asNumber()==20 && combo->currentText()=="second");
    root->assign("Dirty",VbaValue::logical(false));
    assert(query.exec("SELECT choice FROM records WHERE id=1") && query.next() && query.value(0).toInt()==20); query.finish();
    const auto originalSource=control->member("RowSource",{}).asText();
    for (const auto& [property,value]:std::vector<std::pair<std::string,VbaValue>>{
        {"ColumnCount",VbaValue::numeric(0)},{"ColumnCount",VbaValue::numeric(256)},
        {"BoundColumn",VbaValue::numeric(4)},{"RowSource",VbaValue::string("SELECT absent FROM choices")},
        {"RowSourceType",VbaValue::string("unsupported callback")},{"ColumnWidths",VbaValue::string("-1")},
        {"ColumnWidths",VbaValue{}},{"BoundColumn",VbaValue{}}}) {
        bool rejected=false; try { control->assign(property,value); } catch(const linaccess::VbaRuntimeError&) { rejected=true; } assert(rejected);
        assert(combo->count()==2 && combo->modelColumn()==1 && combo->currentText()=="second");
        assert(control->member("Value",{}).asNumber()==20 && control->member("RowSource",{}).asText()==originalSource);
    }
    control->assign("RowSource",VbaValue::string("SELECT id,label,extra FROM choices WHERE id=20"));
    assert(combo->count()==1 && combo->currentText()=="second" && control->member("Value",{}).asNumber()==20);
    control->assign("BoundColumn",VbaValue::numeric(0)); control->assign("Value",VbaValue::numeric(0));
    assert(combo->currentText()=="second" && control->member("Value",{}).asNumber()==0);
    QPointer<QAbstractItemModel> previousModel=combo->model();
    control->assign("ColumnWidths",VbaValue::string("1440;0;0"));
    assert(!previousModel);
    assert(combo->modelColumn()==0 && combo->currentText()=="20" && view->isColumnHidden(1));
    assert(form.close());
    testCommandRequery();
    testComboAutoPopup();
    testComboKeyboardRefresh();
    testComboListProperties();
    testNativeListBox();
    testColumnHeads();
    testMultiSelectListBox();
    testComboListRows();
    testComboListWidth();
    testComboLimitToList();
    testComboNotInList();
}

void testComboListRows() {
    using linaccess::VbaValue;
    const auto metadata=linaccess::parseAccessFormLayout(QStringLiteral("Begin Form\nBegin ComboBox\nListRows =4\nEnd\nBegin Section\nBegin ComboBox\nName =\"inherited\"\nEnd\nBegin ComboBox\nName =\"override\"\nListRows =2\nEnd\nEnd\nEnd"));
    assert(metadata.controls.size()==2 && metadata.controls[0].listRows==4 && metadata.controls[1].listRows==2);
    const auto defaults=linaccess::parseAccessFormLayout(QStringLiteral("Begin Form\nBegin Section\nBegin ComboBox\nName =\"default\"\nEnd\nEnd\nEnd")); assert(defaults.controls[0].listRows==16);
    for(const auto* invalid:{"0","256","bad"}) {
        bool rejected=false; try { (void)linaccess::parseAccessFormLayout(QStringLiteral("Begin Form\nBegin ComboBox\nListRows =")+invalid+"\nEnd\nEnd"); } catch(const std::exception&) { rejected=true; } assert(rejected);
    }
    auto db=QSqlDatabase::addDatabase("QSQLITE","popup-list-rows"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE choices(id INTEGER,label TEXT)"));
    sql.prepare("INSERT INTO choices VALUES(?,?)"); for(int row=1;row<=40;++row) { sql.bindValue(0,row); sql.bindValue(1,QStringLiteral("item%1").arg(row)); assert(sql.exec()); }
    assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,choice INTEGER)")); assert(sql.exec("INSERT INTO records VALUES(1,1)"));
    const QByteArray layout="Begin Form\nRecordSource =\"records\"\nBegin Section\nBegin ComboBox\nName =\"pick\"\nControlSource =\"choice\"\nRowSource =\"SELECT id,label FROM choices ORDER BY id\"\nColumnCount =2\nColumnWidths =\"0;1440\"\nListRows =3\nWidth =3000\nHeight =300\nEnd\nBegin TextBox\nName =\"plain\"\nTop =700\nEnd\nEnd\nEnd";
    AccessFormPreview form("popup rows",layout,"Sub ResizeRows()\nMe.pick.ListRows=5\nEnd Sub",db); form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents();
    auto root=makePreviewFormObject(form),pick=root->objectMember("pick",{}).object;
    auto* combo=form.findChild<QComboBox*>("access-control-pick"); assert(combo && combo->count()==0 && combo->maxVisibleItems()==3 && pick->member("ListRows",{}).asNumber()==3);
    const auto popup=[&](int maximum) {
        pick->member("Dropdown",{}); QApplication::processEvents(); auto* view=qobject_cast<QTreeView*>(combo->view()); assert(view && view->isVisible());
        assert(view->model()->rowCount()==40 && view->verticalScrollBar()->maximum()>view->verticalScrollBar()->minimum());
        assert(view->visualRect(view->model()->index(maximum-1,1)).bottom()<=view->viewport()->height()+1);
        assert(view->visualRect(view->model()->index(maximum,1)).top()>=view->viewport()->height()-1);
        return view;
    };
    auto* view=popup(3); const int heightThree=view->viewport()->height(); combo->hidePopup();
    QPointer<QAbstractItemModel> model=combo->model(); std::vector<VbaValue> none; assert(form.executeProcedure("ResizeRows",none).status==linaccess::VbaExecutionStatus::Completed);
    assert(combo->model()==model && combo->maxVisibleItems()==5 && !form.hasUnsavedChanges()); view=popup(5); assert(view->viewport()->height()>heightThree);
    const auto later=view->model()->index(20,1); view->scrollTo(later,QAbstractItemView::PositionAtCenter); QApplication::processEvents();
    QTest::qWait(QApplication::doubleClickInterval()+20);
    QTest::mouseClick(view->viewport(),Qt::LeftButton,Qt::NoModifier,view->visualRect(later).center()); QApplication::processEvents();
    assert(pick->member("Value",{}).asNumber()==21 && form.hasUnsavedChanges()); root->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT choice FROM records WHERE id=1") && sql.next() && sql.value(0).toInt()==21); sql.finish();
    combo->lineEdit()->setFocus(); combo->lineEdit()->selectAll(); QTest::keyClicks(combo->lineEdit(),"pending");
    pick->assign("ListRows",VbaValue::numeric(1.5)); assert(combo->maxVisibleItems()==2 && combo->model()==model && combo->currentText()=="pending" && combo->lineEdit()->isModified() && form.hasUnsavedChanges());
    for(const auto& invalid:std::vector<std::pair<VbaValue,int>>{{VbaValue{},94},{VbaValue::numeric(0),5},{VbaValue::numeric(-1),5},{VbaValue::numeric(256),5},{VbaValue::numeric(255.5),5},{VbaValue::numeric(32768),6},{VbaValue::string("bad"),13}}) {
        int actual=0; try { pick->assign("ListRows",invalid.first); } catch(const linaccess::VbaRuntimeError& failure) { actual=failure.number; }
        assert(actual==invalid.second && combo->maxVisibleItems()==2 && combo->model()==model && combo->currentText()=="pending");
    }
    QTest::keyClick(combo->lineEdit(),Qt::Key_Escape); assert(!form.hasUnsavedChanges() && pick->member("Value",{}).asNumber()==21);
    class Rows final:public linaccess::VbaObject {
    public:
        int reads{};
        VbaValue scalarValue() override { ++reads; return VbaValue::numeric(4); }
        VbaValue member(std::string_view,const std::vector<VbaValue>&) override { throw linaccess::VbaRuntimeError(438,"No members"); }
    };
    auto scalar=std::make_shared<Rows>(); pick->assign("ListRows",VbaValue::reference(scalar)); assert(scalar->reads==1 && combo->maxVisibleItems()==4 && combo->model()==model);
    int actual=0; try { pick->member("ListRows",{VbaValue::numeric(0)}); } catch(const linaccess::VbaRuntimeError& failure) { actual=failure.number; } assert(actual==450);
    actual=0; try { root->objectMember("plain",{}).object->member("ListRows",{}); } catch(const linaccess::VbaRuntimeError& failure) { actual=failure.number; } assert(actual==438);
    assert(form.close());
    auto reportSource=layout; reportSource.replace("Begin Form","Begin Report"); AccessFormPreview report("popup report",reportSource,{},db);
    auto reportPick=makePreviewFormObject(report)->objectMember("pick",{}).object; assert(reportPick->member("ListRows",{}).asNumber()==3);
    actual=0; try { reportPick->assign("ListRows",VbaValue::numeric(5)); } catch(const linaccess::VbaRuntimeError& failure) { actual=failure.number; } assert(actual==3251); assert(report.close());
}

void testComboListWidth() {
    using linaccess::VbaValue;
    const auto parsed=linaccess::parseAccessFormLayout(QStringLiteral("Begin Form\nBegin ComboBox\nListWidth =4500\nEnd\nBegin Section\nBegin ComboBox\nName =\"Inherited\"\nEnd\nBegin ComboBox\nName =\"Override\"\nListWidth =0\nEnd\nEnd\nEnd"));
    assert(parsed.controls.size()==2&&parsed.controls[0].listWidthTwips==4500&&parsed.controls[1].listWidthTwips==0);
    for(const auto* value:{"-1","32768","bad"}){
        bool failed=false;try{(void)linaccess::parseAccessFormLayout(QStringLiteral("Begin Form\nBegin ComboBox\nListWidth =")+value+"\nEnd\nEnd");}catch(const std::exception&){failed=true;}assert(failed);
    }
    auto db=QSqlDatabase::addDatabase("QSQLITE","popup-list-width");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE choices(id INTEGER,label TEXT)"));assert(sql.exec("INSERT INTO choices VALUES(1,'first'),(2,'second')"));
    assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,choice INTEGER)"));assert(sql.exec("INSERT INTO records VALUES(1,1)"));sql.finish();
    const QByteArray layout="Begin Form\nRecordSource =\"records\"\nBegin Section\nBegin ComboBox\nName =\"pick\"\nControlSource =\"choice\"\nRowSource =\"SELECT id,label FROM choices ORDER BY id\"\nColumnCount =2\nColumnWidths =\"1440;4000\"\nListWidth =4500\nWidth =3000\nHeight =300\nEnd\nEnd\nEnd";
    AccessFormPreview form("popup width",layout,"Sub ResizePopup()\nMe.pick.ListWidth=7200\nIf VarType(Me.pick.ListWidth)<>vbString Then Err.Raise 13\nEnd Sub",db);
    form.show();QApplication::setActiveWindow(&form);QApplication::processEvents();
    auto root=makePreviewFormObject(form),pick=root->objectMember("pick",{}).object;
    auto* combo=form.findChild<QComboBox*>("access-control-pick");assert(combo&&pick->member("ListWidth",{}).asText()=="4500");
    const auto popup=[&](int twips){
        pick->member("Dropdown",{});QApplication::processEvents();
        auto* view=qobject_cast<QTreeView*>(combo->view());assert(view&&view->isVisible());
        const int expected=qMin(combo->screen()->availableGeometry().width(),qMax(combo->width(),qRound(twips/15.0)));
        assert(view->window()->width()==expected);
        return view;
    };
    auto* view=popup(4500);assert(view->window()->width()>combo->width());
    int activeError=0;try{pick->assign("ListWidth",VbaValue::integer(1440));}catch(const linaccess::VbaRuntimeError& error){activeError=error.number;}assert(activeError==3251);combo->hidePopup();
    QPointer<QAbstractItemModel> model=combo->model();std::vector<VbaValue> none;assert(form.executeProcedure("ResizePopup",none).status==linaccess::VbaExecutionStatus::Completed);
    assert(pick->member("ListWidth",{}).asText()=="7200"&&combo->model()==model&&!form.hasUnsavedChanges());popup(7200);combo->hidePopup();
    pick->assign("ListWidth",VbaValue::string("5 cm"));assert(pick->member("ListWidth",{}).asText()=="2835");popup(2835);combo->hidePopup();
    pick->assign("ListWidth",VbaValue::string("Auto"));assert(pick->member("ListWidth",{}).asText()=="Auto");popup(0);combo->hidePopup();
    combo->lineEdit()->setFocus();combo->lineEdit()->selectAll();QTest::keyClicks(combo->lineEdit(),"draft");
    pick->assign("ListWidth",VbaValue::string("4 in"));assert(pick->member("ListWidth",{}).asText()=="5760"&&combo->model()==model&&combo->currentText()=="draft"&&combo->lineEdit()->isModified());
    for(const auto& failure:std::vector<std::pair<VbaValue,int>>{{VbaValue{},94},{VbaValue::integer(-1),5},{VbaValue::longInteger(32768),6},{VbaValue::string("bogus"),13}}){
        int code=0;try{pick->assign("ListWidth",failure.first);}catch(const linaccess::VbaRuntimeError& error){code=error.number;}assert(code==failure.second&&combo->model()==model&&combo->currentText()=="draft"&&pick->member("ListWidth",{}).asText()=="5760");
    }
    QTest::keyClick(combo->lineEdit(),Qt::Key_Escape);assert(!form.hasUnsavedChanges());
    assert(sql.exec("SELECT choice FROM records WHERE id=1")&&sql.next()&&sql.value(0).toInt()==1);sql.finish();assert(form.close());
}

void testComboLimitToList() {
    using linaccess::VbaValue;
    const auto parsed=linaccess::parseAccessFormLayout(QStringLiteral("Begin Form\nBegin ComboBox\nLimitToList =NotDefault\nEnd\nBegin Section\nBegin ComboBox\nName =\"Inherited\"\nEnd\nBegin ComboBox\nName =\"Override\"\nLimitToList =0\nEnd\nEnd\nEnd"));
    assert(parsed.controls.size()==2&&parsed.controls[0].limitToList&&!parsed.controls[1].limitToList);
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-limit-to-list");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE choices(id INTEGER,label TEXT)"));assert(sql.exec("INSERT INTO choices VALUES(1,'first'),(2,'second')"));
    assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,choice INTEGER,word TEXT)"));assert(sql.exec("INSERT INTO records VALUES(1,1,'first')"));
    assert(sql.exec("CREATE TABLE combo_limit_events(event TEXT)"));sql.finish();
    const QByteArray source="Begin Form\nRecordSource =\"records\"\nBegin Section\nBegin ComboBox\nName =\"pick\"\nControlSource =\"choice\"\nRowSource =\"SELECT id,label FROM choices ORDER BY id\"\nColumnCount =2\nColumnWidths =\"0;1440\"\nBeforeUpdate =\"[Event Procedure]\"\nAfterUpdate =\"[Event Procedure]\"\nWidth =3000\nHeight =300\nEnd\nEnd\nEnd";
    const QByteArray code=R"VBA(Private Sub pick_BeforeUpdate(Cancel As Integer)
CurrentDb.Execute "INSERT INTO combo_limit_events VALUES('before')"
End Sub
Private Sub pick_AfterUpdate()
CurrentDb.Execute "INSERT INTO combo_limit_events VALUES('after')"
End Sub
)VBA";
    AccessFormPreview form("required choice",source,code,db);form.show();QApplication::setActiveWindow(&form);QApplication::processEvents();
    auto root=makePreviewFormObject(form),pick=root->objectMember("pick",{}).object;auto* combo=form.findChild<QComboBox*>("access-control-pick");assert(combo);
    // Hidden bound column forces LimitToList without an explicit setting.
    assert(pick->member("LimitToList",{}).truthy());pick->assign("LimitToList",VbaValue::logical(false));assert(pick->member("LimitToList",{}).truthy());
    const auto type=[&](const QString& value){combo->lineEdit()->setFocus();combo->lineEdit()->selectAll();if(value.isEmpty())QTest::keyClick(combo->lineEdit(),Qt::Key_Backspace);else QTest::keyClicks(combo->lineEdit(),value);QApplication::processEvents();};
    const auto eventCount=[&](int count){assert(sql.exec("SELECT count(*) FROM combo_limit_events")&&sql.next()&&sql.value(0).toInt()==count);sql.finish();};
    type("999");QTest::keyClick(combo->lineEdit(),Qt::Key_Return);QApplication::processEvents();
    assert(pick->member("ListCount",{}).asNumber()==2);
    int refused=0;try{root->assign("Dirty",VbaValue::logical(false));}catch(const linaccess::VbaRuntimeError& error){refused=error.number;}assert(refused==2501&&form.hasUnsavedChanges()&&combo->currentText()=="999");
    eventCount(0);assert(sql.exec("SELECT choice FROM records WHERE id=1")&&sql.next()&&sql.value(0).toInt()==1);sql.finish();
    root->member("Undo",{});assert(!form.hasUnsavedChanges());
    type("second");root->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT choice FROM records WHERE id=1")&&sql.next()&&sql.value(0).toInt()==2);sql.finish();eventCount(2);
    type("");root->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT choice FROM records WHERE id=1")&&sql.next()&&sql.value(0).isNull());sql.finish();eventCount(4);assert(pick->member("ListCount",{}).asNumber()==2);assert(form.close());

    auto freeSource=source;freeSource.replace("ControlSource =\"choice\"","ControlSource =\"word\"");freeSource.replace("SELECT id,label FROM choices ORDER BY id","SELECT label FROM choices ORDER BY id");freeSource.replace("ColumnCount =2","ColumnCount =1");freeSource.replace("ColumnWidths =\"0;1440\"","ColumnWidths =\"1440\"");
    AccessFormPreview freeForm("free choice",freeSource,code,db);freeForm.show();QApplication::setActiveWindow(&freeForm);QApplication::processEvents();
    auto freeRoot=makePreviewFormObject(freeForm),freePick=freeRoot->objectMember("pick",{}).object;
    auto* freeCombo=freeForm.findChild<QComboBox*>("access-control-pick");assert(freeCombo&&!freePick->member("LimitToList",{}).truthy());
    freeCombo->lineEdit()->setFocus();freeCombo->lineEdit()->selectAll();QTest::keyClicks(freeCombo->lineEdit(),"new value");QTest::keyClick(freeCombo->lineEdit(),Qt::Key_Return);QApplication::processEvents();
    freeRoot->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT word FROM records WHERE id=1")&&sql.next()&&sql.value(0).toString()=="new value");sql.finish();
    assert(freePick->member("ListCount",{}).asNumber()==2);assert(sql.exec("SELECT count(*) FROM choices")&&sql.next()&&sql.value(0).toInt()==2);sql.finish();
    freePick->assign("LimitToList",VbaValue::logical(true));assert(freePick->member("LimitToList",{}).truthy());assert(freeForm.close());
}

void testComboNotInList() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-not-in-list");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE choices(id INTEGER PRIMARY KEY,label TEXT)"));assert(sql.exec("INSERT INTO choices VALUES(1,'first'),(2,'second')"));
    assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,choice INTEGER)"));assert(sql.exec("INSERT INTO records VALUES(1,1)"));
    assert(sql.exec("CREATE TABLE list_events(event TEXT,new_data TEXT)"));sql.finish();
    const QByteArray source="Begin Form\nRecordSource =\"records\"\nBegin Section\nBegin ComboBox\nName =\"pick\"\nControlSource =\"choice\"\nRowSource =\"SELECT id,label FROM choices ORDER BY id\"\nColumnCount =2\nColumnWidths =\"0;1440\"\nLimitToList =-1\nOnNotInList =\"[Event Procedure]\"\nBeforeUpdate =\"[Event Procedure]\"\nAfterUpdate =\"[Event Procedure]\"\nWidth =3000\nHeight =300\nEnd\nEnd\nEnd";
    const QByteArray code=R"VBA(Private Sub pick_NotInList(NewData As String, Response As Integer)
CurrentDb.Execute "INSERT INTO list_events VALUES ('notinlist','" & NewData & "')"
Select Case Me.Tag
Case "continue"
    Response=acDataErrContinue
Case "undo"
    Response=acDataErrContinue
    Me.pick.Undo
Case "missing"
    Response=acDataErrAdded
Case "partial"
    CurrentDb.Execute "INSERT INTO choices VALUES(4,'" & NewData & "')"
    Err.Raise 5
Case Else
    CurrentDb.Execute "INSERT INTO choices VALUES(3,'" & NewData & "')"
    Response=acDataErrAdded
End Select
End Sub
Private Sub pick_BeforeUpdate(Cancel As Integer)
CurrentDb.Execute "INSERT INTO list_events VALUES ('before','')"
End Sub
Private Sub pick_AfterUpdate()
CurrentDb.Execute "INSERT INTO list_events VALUES ('after','')"
End Sub
)VBA";
    AccessFormPreview form("not in list",source,code,db);form.show();QApplication::setActiveWindow(&form);QApplication::processEvents();
    auto root=makePreviewFormObject(form),pick=root->objectMember("pick",{}).object;auto* combo=form.findChild<QComboBox*>("access-control-pick");assert(combo&&pick->member("ListCount",{}).asNumber()==2);
    const auto type=[&](const QString& value){combo->lineEdit()->setFocus();combo->lineEdit()->selectAll();QTest::keyClicks(combo->lineEdit(),value);QApplication::processEvents();};
    const auto count=[&](const QString& event,int expected){sql.prepare("SELECT count(*) FROM list_events WHERE event=?");sql.addBindValue(event);assert(sql.exec()&&sql.next()&&sql.value(0).toInt()==expected);sql.finish();};
    const auto stored=[&](int value){assert(sql.exec("SELECT choice FROM records WHERE id=1")&&sql.next()&&sql.value(0).toInt()==value);sql.finish();};
    const auto reject=[&]{int error=0;try{root->assign("Dirty",VbaValue::logical(false));}catch(const linaccess::VbaRuntimeError& failure){error=failure.number;}assert(error==2501&&form.hasUnsavedChanges());};
    type("third");QTest::keyClick(combo->lineEdit(),Qt::Key_Return);QApplication::processEvents();root->assign("Dirty",VbaValue::logical(false));
    stored(3);count("notinlist",1);count("before",1);count("after",1);assert(pick->member("ListCount",{}).asNumber()==3);
    const auto completed=form.eventResult("control:pick:NotInList");assert(completed&&completed->status==linaccess::VbaExecutionStatus::Completed);
    assert(sql.exec("SELECT new_data FROM list_events ORDER BY rowid LIMIT 1")&&sql.next()&&sql.value(0).toString()=="third");sql.finish();
    root->assign("Tag",VbaValue::string("continue"));type("denied");QTest::keyClick(combo->lineEdit(),Qt::Key_Return);QApplication::processEvents();reject();reject();count("notinlist",2);count("before",1);count("after",1);stored(3);root->member("Undo",{});
    root->assign("Tag",VbaValue::string("missing"));type("absent");reject();reject();count("notinlist",3);count("before",1);stored(3);root->member("Undo",{});
    root->assign("Tag",VbaValue::string("undo"));type("discarded");root->assign("Dirty",VbaValue::logical(false));count("notinlist",4);count("before",1);count("after",1);stored(3);assert(!form.hasUnsavedChanges());
    root->assign("Tag",VbaValue::string("partial"));type("partial");reject();reject();count("notinlist",5);count("before",1);count("after",1);stored(3);
    assert(sql.exec("SELECT count(*) FROM choices WHERE id=4 AND label='partial'")&&sql.next()&&sql.value(0).toInt()==1);sql.finish();
    const auto failure=form.eventResult("control:pick:NotInList");assert(failure&&failure->status==linaccess::VbaExecutionStatus::Error&&failure->errorNumber==5);
    root->member("Undo",{});pick->member("Requery",{});type("partial");root->assign("Dirty",VbaValue::logical(false));stored(4);count("notinlist",5);count("before",2);count("after",2);assert(form.close());
}

void testMultiSelectListBox() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","multi-list-box"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE choices(id INTEGER,label TEXT)")); assert(sql.exec("INSERT INTO choices VALUES(10,'first'),(20,'second'),(30,'third'),(40,'fourth')"));
    assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,choice INTEGER,other TEXT)")); assert(sql.exec("INSERT INTO records VALUES(1,10,'old')"));
    assert(sql.exec("CREATE TABLE events(kind TEXT)"));
    const QByteArray layout="Begin Form\nRecordSource =\"records\"\nBegin Section\nBegin ListBox\nName =\"pick\"\nControlSource =\"choice\"\nMultiSelect =2\nRowSource =\"SELECT id,label FROM choices ORDER BY id\"\nColumnCount =2\nColumnHeads =NotDefault\nColumnWidths =\"0;1440\"\nWidth =4000\nHeight =2100\nBeforeUpdate =\"[Event Procedure]\"\nAfterUpdate =\"[Event Procedure]\"\nOnClick =\"[Event Procedure]\"\nEnd\nBegin TextBox\nName =\"other\"\nControlSource =\"other\"\nTop =2500\nEnd\nBegin TextBox\nName =\"choiceEditor\"\nControlSource =\"choice\"\nTop =3000\nEnd\nEnd\nEnd";
    const QByteArray code=R"VBA(Sub SelectRows()
Me.pick.Selected(CLng(0))=True
With Me.pick
.Selected(2)=True
End With
Me.Tag=CStr(Me.pick.ItemsSelected.Count)&":"&CStr(Me.pick.ItemData(Me.pick.ItemsSelected(1)))
End Sub
Sub SumSelected()
Dim row As Variant
Dim total As Long
For Each row In Me.pick.ItemsSelected
total=total+Me.pick.ItemData(row)
Next row
Me.Tag=CStr(total)
End Sub
Sub pick_BeforeUpdate(Cancel As Integer)
If Me.Tag="block" Then Cancel=True
End Sub
Sub pick_AfterUpdate()
CurrentDb.Execute "INSERT INTO events VALUES('after')"
End Sub
Sub pick_Click()
CurrentDb.Execute "INSERT INTO events VALUES('clicked')"
End Sub
)VBA";
    const auto eventCount=[&] { QSqlQuery query(db); assert(query.exec("SELECT COUNT(*) FROM events") && query.next()); return query.value(0).toInt(); };
    for(const int mode:{1,2}) {
        assert(sql.exec("DELETE FROM events"));
        auto source=layout; source.replace("MultiSelect =2",QByteArray("MultiSelect =")+QByteArray::number(mode));
        AccessFormPreview form("multi list",source,code,db); form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents();
        auto* list=dynamic_cast<AccessListBox*>(form.findChild<QTreeView*>("access-control-pick")); assert(list && list->multiSelectMode()==mode && list->rowCount()==4);
        auto root=makePreviewFormObject(form),pick=root->objectMember("pick",{}).object;
        auto collection=pick->member("ItemsSelected",{}).object;
        assert(collection->member("Count",{}).asNumber()==0 && pick->member("Value",{}).kind==VbaValue::Kind::Null && pick->member("OldValue",{}).kind==VbaValue::Kind::Null);
        assert(pick->member("MultiSelect",{}).asNumber()==mode && pick->member("ListCount",{}).asNumber()==5);
        std::vector<VbaValue> none; assert(form.executeProcedure("SelectRows",none).status==linaccess::VbaExecutionStatus::Completed);
        assert(root->member("Tag",{}).asText()=="2:30" && eventCount()==0 && !form.hasUnsavedChanges());
        assert(collection->member("Item",{VbaValue::numeric(0)}).asNumber()==0 && collection->member("Item",{VbaValue::numeric(1)}).asNumber()==2);
        const auto items=collection->enumerate(); assert(items.size()==2 && items[0].asNumber()==0 && items[1].asNumber()==2);
        assert(form.executeProcedure("SumSelected",none).status==linaccess::VbaExecutionStatus::Completed && root->member("Tag",{}).asText()=="40");
        const auto select=[&](int row,bool value) { pick->assignIndexedMember("Selected",{VbaValue::numeric(row)},VbaValue::logical(value)); };
        const auto clear=[&] { for(int row=0;row<list->rowCount();++row) select(row,false); };
        const auto click=[&](int row,Qt::KeyboardModifiers modifiers=Qt::NoModifier) { QTest::mouseClick(list->viewport(),Qt::LeftButton,modifiers,list->visualRect(list->model()->index(row,1)).center()); QApplication::processEvents(); };
        if(mode==1) {
            click(1); assert(list->selectedRows()==QVector<int>({0,1,2}));
            click(0); assert(list->selectedRows()==QVector<int>({1,2}));
            QTest::keyClick(list,Qt::Key_Down); assert(list->selectedRows()==QVector<int>({1,2}) && list->currentIndex().row()==1);
            QTest::keyClick(list,Qt::Key_Space); assert(list->selectedRows()==QVector<int>({2}));
        } else {
            click(1); assert(list->selectedRows()==QVector<int>({1}));
            click(3,Qt::ShiftModifier); assert(list->selectedRows()==QVector<int>({1,2,3}));
            click(2,Qt::ControlModifier); assert(list->selectedRows()==QVector<int>({1,3}));
            click(1); QTest::keyClick(list,Qt::Key_Down,Qt::ShiftModifier); assert(list->selectedRows()==QVector<int>({1,2}));
        }
        assert(eventCount()>0 && !form.hasUnsavedChanges() && pick->member("Value",{}).kind==VbaValue::Kind::Null);
        QPointer<QAbstractItemModel> previous=list->model(); int actual=0;
        try { pick->member("Requery",{}); } catch(const linaccess::VbaRuntimeError& failure) { actual=failure.number; }
        if(mode==1) { assert(actual==3251 && list->model()==previous && !list->selectedRows().isEmpty()); clear(); pick->member("Requery",{}); }
        else assert(actual==0 && list->selectedRows().isEmpty());
        assert(!previous && collection->member("Count",{}).asNumber()==0);
        root->assign("Tag",VbaValue::string("block")); click(0);
        actual=0; try { root->assign("Dirty",VbaValue::logical(false)); } catch(const linaccess::VbaRuntimeError& failure) { actual=failure.number; } assert(actual==2501);
        root->member("Undo",{}); root->assign("Tag",VbaValue::string("")); clear();
        for(const auto& bad:std::vector<std::pair<VbaValue,int>>{{VbaValue{},94},{VbaValue::numeric(-1),5},{VbaValue::numeric(4),5},{VbaValue::numeric(2147483648.0),6},{VbaValue::string("bad"),13}}) {
            actual=0; try { pick->member("Selected",{bad.first}); } catch(const linaccess::VbaRuntimeError& failure) { actual=failure.number; } assert(actual==bad.second);
        }
        actual=0; try { pick->assignIndexedMember("Selected",{VbaValue::numeric(0)},VbaValue{}); } catch(const linaccess::VbaRuntimeError& failure) { actual=failure.number; } assert(actual==94);
        actual=0; try { pick->assign("MultiSelect",VbaValue::numeric(0)); } catch(const linaccess::VbaRuntimeError& failure) { actual=failure.number; } assert(actual==3251);
        actual=0; try { pick->assign("Value",VbaValue::numeric(10)); } catch(const linaccess::VbaRuntimeError& failure) { actual=failure.number; } assert(actual==3251);
        actual=0; try { collection->assign("Count",VbaValue::numeric(0)); } catch(const linaccess::VbaRuntimeError& failure) { actual=failure.number; } assert(actual==383);
        class SelectionScalar final:public linaccess::VbaObject {
        public:
            int reads{}; VbaValue value;
            VbaValue scalarValue() override { ++reads; return value; }
            VbaValue member(std::string_view,const std::vector<VbaValue>&) override { throw linaccess::VbaRuntimeError(438,"No members"); }
        };
        auto scalarIndex=std::make_shared<SelectionScalar>(),scalarValue=std::make_shared<SelectionScalar>();
        scalarIndex->value=VbaValue::numeric(1); scalarValue->value=VbaValue::logical(true);
        pick->assignIndexedMember("Selected",{VbaValue::reference(scalarIndex)},VbaValue::reference(scalarValue));
        assert(scalarIndex->reads==1 && scalarValue->reads==1 && pick->member("Selected",{VbaValue::reference(scalarIndex)}).truthy() && scalarIndex->reads==2); clear();
        select(0,true); select(2,true);
        const auto changed="changed-"+std::to_string(mode);
        root->objectMember("other",{}).object->assign("Value",VbaValue::string(changed)); root->assign("Dirty",VbaValue::logical(false));
        assert(sql.exec("SELECT choice,other FROM records WHERE id=1") && sql.next() && sql.value(0).toInt()==10 && sql.value(1).toString()==QString::fromStdString(changed)); sql.finish();
        auto editor=root->objectMember("choiceEditor",{}).object; editor->assign("Value",VbaValue::numeric(99));
        assert(collection->member("Count",{}).asNumber()==2); root->assign("Dirty",VbaValue::logical(false));
        assert(sql.exec("SELECT choice FROM records WHERE id=1") && sql.next() && sql.value(0).toInt()==99); sql.finish();
        editor->assign("Value",VbaValue::numeric(10)); root->assign("Dirty",VbaValue::logical(false));
        assert(collection->member("Count",{}).asNumber()==2 && !form.hasUnsavedChanges());
        assert(form.close()); actual=0; try { collection->member("Count",{}); } catch(const linaccess::VbaRuntimeError& failure) { actual=failure.number; } assert(actual==2450);
    }
    assert(sql.exec("CREATE TABLE empty_records(id INTEGER PRIMARY KEY,choice INTEGER,other TEXT)"));
    auto empty=layout; empty.replace("RecordSource =\"records\"","RecordSource =\"empty_records\"");
    AccessFormPreview newRow("multi new row",empty,{},db); newRow.show(); QApplication::setActiveWindow(&newRow); QApplication::processEvents();
    auto* view=newRow.findChild<QTreeView*>("access-control-pick"); assert(view);
    QTest::mouseClick(view->viewport(),Qt::LeftButton,Qt::NoModifier,view->visualRect(view->model()->index(0,1)).center());
    assert(!newRow.hasUnsavedChanges() && sql.exec("SELECT COUNT(*) FROM empty_records") && sql.next() && sql.value(0).toInt()==0); sql.finish(); assert(newRow.close());
    auto reportSource=layout; reportSource.replace("Begin Form","Begin Report"); AccessFormPreview report("multi report",reportSource,{},db);
    auto reportPick=makePreviewFormObject(report)->objectMember("pick",{}).object;
    assert(reportPick->member("Value",{}).kind==VbaValue::Kind::Null && reportPick->member("ItemData",{VbaValue::numeric(0)}).asNumber()==10);
    int actual=0; try { reportPick->member("ItemsSelected",{}); } catch(const linaccess::VbaRuntimeError& failure) { actual=failure.number; } assert(actual==3251); assert(report.close());
}

void testColumnHeads() {
    using linaccess::VbaValue;
    const auto metadata=linaccess::parseAccessFormLayout(QStringLiteral("Begin Form\nBegin ListBox\nColumnHeads =NotDefault\nEnd\nBegin Section\nBegin ListBox\nName =\"inherited\"\nEnd\nBegin ListBox\nName =\"plain\"\nColumnHeads =0\nEnd\nEnd\nEnd"));
    assert(metadata.controls.size()==2 && metadata.controls[0].columnHeads && !metadata.controls[1].columnHeads);
    auto db=QSqlDatabase::addDatabase("QSQLITE","column-heads"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE choices(id INTEGER,label TEXT)")); assert(sql.exec("INSERT INTO choices VALUES(10,'first'),(20,'second')"));
    assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,choice INTEGER)")); assert(sql.exec("INSERT INTO records VALUES(1,10)"));
    const QByteArray layout="Begin Form\nRecordSource =\"records\"\nBegin Section\nBegin ListBox\nName =\"pick\"\nControlSource =\"choice\"\nRowSource =\"SELECT id,label AS [Display label] FROM choices ORDER BY id\"\nColumnCount =2\nColumnHeads =NotDefault\nColumnWidths =\"0;1440\"\nWidth =4000\nHeight =1800\nEnd\nEnd\nEnd";
    for(const auto* kind:{"ListBox","ComboBox"}) {
        auto source=layout; source.replace("Begin ListBox",QByteArray("Begin ")+kind);
        AccessFormPreview form(QString::fromUtf8(kind),source,"Sub ShowHeads()\nMe.pick.ColumnHeads=True\nEnd Sub",db);
        form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents();
        auto root=makePreviewFormObject(form),pick=root->objectMember("pick",{}).object;
        assert(pick->member("ColumnHeads",{}).truthy() && pick->member("ListCount",{}).asNumber()==3);
        auto* combo=form.findChild<QComboBox*>("access-control-pick");
        auto* view=combo ? qobject_cast<QTreeView*>(combo->view()) : form.findChild<QTreeView*>("access-control-pick");
        assert(view && view->model()->rowCount()==2 && !view->isHeaderHidden() && view->isColumnHidden(0));
        assert(view->model()->headerData(1,Qt::Horizontal).toString()=="Display label");
        if(combo) { pick->member("Dropdown",{}); QApplication::processEvents(); }
        assert(view->header()->isVisible());
        QTest::mouseClick(view->header()->viewport(),Qt::LeftButton,Qt::NoModifier,QPoint(view->header()->sectionViewportPosition(1)+10,view->header()->height()/2));
        assert(pick->member("Value",{}).asNumber()==10 && !form.hasUnsavedChanges()); if(combo) combo->hidePopup();
        pick->assign("Value",VbaValue::numeric(20)); QPointer<QAbstractItemModel> previous=view->model();
        pick->assign("ColumnHeads",VbaValue::logical(false));
        // The query-backed ListBox now changes only presentation; the
        // existing ComboBox path still replaces its popup model. Both
        // retain the same data, selected key and pending record state.
        assert((combo ? !previous : previous&&view->model()==previous) && view->isHeaderHidden() && pick->member("ListCount",{}).asNumber()==2 && pick->member("Value",{}).asNumber()==20 && form.hasUnsavedChanges());
        std::vector<VbaValue> none; assert(form.executeProcedure("ShowHeads",none).status==linaccess::VbaExecutionStatus::Completed);
        assert(!view->isHeaderHidden() && pick->member("ListCount",{}).asNumber()==3 && pick->member("Value",{}).asNumber()==20);
        for(const auto& invalid:std::vector<std::pair<VbaValue,int>>{{VbaValue{},94},{VbaValue::string("bad"),13}}) {
            previous=view->model(); int actual=0; try { pick->assign("ColumnHeads",invalid.first); } catch(const linaccess::VbaRuntimeError& failure) { actual=failure.number; }
            assert(actual==invalid.second && view->model()==previous && pick->member("ColumnHeads",{}).truthy());
        }
        previous=view->model(); int actual=0;
        try { pick->assign("RowSourceType",VbaValue::string("Field List")); } catch(const linaccess::VbaRuntimeError& failure) { actual=failure.number; }
        assert(actual==3251 && view->model()==previous && pick->member("RowSourceType",{}).asText().empty());
        class Heads final:public linaccess::VbaObject {
        public:
            int reads{};
            VbaValue scalarValue() override { ++reads; return VbaValue::logical(true); }
            VbaValue member(std::string_view,const std::vector<VbaValue>&) override { throw linaccess::VbaRuntimeError(438,"No members"); }
        };
        auto scalar=std::make_shared<Heads>(); pick->assign("ColumnHeads",VbaValue::reference(scalar)); assert(scalar->reads==1);
        root->member("Undo",{});
        pick->assign("RowSource",VbaValue::string("SELECT id,label FROM choices WHERE id<0"));
        assert(view->model()->rowCount()==0 && pick->member("ListCount",{}).asNumber()==1);
        pick->assign("BoundColumn",VbaValue::numeric(0)); pick->assign("RowSourceType",VbaValue::string("Value List"));
        pick->assign("RowSource",VbaValue::string("ID;Heading;10;first;20;second"));
        assert(view->model()->rowCount()==2 && pick->member("ListCount",{}).asNumber()==3 && view->model()->headerData(1,Qt::Horizontal).toString()=="Heading");
        pick->assign("Value",VbaValue::numeric(1)); assert(pick->member("Value",{}).asNumber()==1);
        assert(pick->member("Column",{VbaValue::numeric(1),VbaValue::numeric(0)}).asText()=="first");
        if(combo) assert(pick->member("ListIndex",{}).asNumber()==1 && pick->member("ItemData",{VbaValue::numeric(1)}).asNumber()==1);
        pick->assign("ColumnHeads",VbaValue::logical(false));
        assert(view->model()->rowCount()==3 && pick->member("ListCount",{}).asNumber()==3 && view->isHeaderHidden());
        assert(pick->member("Column",{VbaValue::numeric(1),VbaValue::numeric(0)}).asText()=="Heading");
        pick->assign("ColumnHeads",VbaValue::logical(true)); pick->assign("RowSource",VbaValue::string(""));
        assert(view->model()->rowCount()==0 && pick->member("ListCount",{}).asNumber()==0);
        root->member("Undo",{}); assert(form.close());
        assert(sql.exec("SELECT choice FROM records WHERE id=1") && sql.next() && sql.value(0).toInt()==10); sql.finish();
    }
    // Real native field properties must affect presentation only, including
    // a saved QueryDef, without changing selected rows or the record buffer.
    auto database=linaccess::makeDaoDatabase(db);
    auto native=database->member("CreateTableDef",{VbaValue::string("CaptionChoices")}).object;
    for(const auto* name:{"id","label"}) {
        auto args=std::vector<VbaValue>{VbaValue::string(name),VbaValue::integer(QString(name)=="id"?4:10)};
        if(QString(name)=="label")args.push_back(VbaValue::longInteger(20));
        auto field=native->member("CreateField",args).object;
        auto caption=database->member("CreateProperty",{VbaValue::string("Caption"),VbaValue::integer(10),VbaValue::string(QString(name)=="id"?"Schlüssel":"Beschreibung Ä")}).object;
        field->member("Properties",{}).object->member("Append",{VbaValue::reference(caption)});
        native->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
    }
    database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(native)});
    database->member("Execute",{VbaValue::string("INSERT INTO CaptionChoices VALUES(10,'first')")});
    database->member("Execute",{VbaValue::string("INSERT INTO CaptionChoices VALUES(20,'second')")});
    database->member("CreateQueryDef",{VbaValue::string("CaptionQuery"),VbaValue::string("SELECT id,label FROM CaptionChoices ORDER BY id")});
    for(const auto* kind:{"ListBox","ComboBox"}) {
        linaccess::updateNativeFieldProperties(db,"CaptionChoices","label",{{"caption",VbaValue::string("Beschreibung Ä")}});
        auto source=layout;source.replace("Begin ListBox",QByteArray("Begin ")+kind);
        source.replace("SELECT id,label AS [Display label] FROM choices ORDER BY id","CaptionQuery");
        AccessFormPreview form(QString::fromUtf8(kind),source,{},db);
        form.show();QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),pick=root->objectMember("pick",{}).object;
        // A ComboBox creates the real multi-column view lazily on the same
        // ListCount read or dropdown used by Access callers.
        assert(pick->member("ListCount",{}).asNumber()==3);
        auto* combo=form.findChild<QComboBox*>("access-control-pick");
        auto* view=combo?qobject_cast<QTreeView*>(combo->view()):form.findChild<QTreeView*>("access-control-pick");
        if(!view || view->model()->rowCount()!=2 || !view->isColumnHidden(0)) {
            const auto* widget=combo?static_cast<QWidget*>(combo):static_cast<QWidget*>(view);
            std::cerr<<"Native caption model: kind="<<(combo?"ComboBox":"ListBox")
                     <<" rows="<<(view?view->model()->rowCount():-1)
                     <<" hidden="<<(view&&view->isColumnHidden(0))
                     <<" error="<<(widget?widget->property("la_rows_error").toInt():-1)<<"\n";
        }
        assert(view&&view->model()->rowCount()==2&&view->isColumnHidden(0));
        const auto header=[&](int column){return view->model()->headerData(column,Qt::Horizontal).toString();};
        assert(header(0)=="Schlüssel"&&header(1)=="Beschreibung Ä"&&pick->member("ListCount",{}).asNumber()==3);
        assert(pick->member("Value",{}).asNumber()==10&&!form.hasUnsavedChanges());
        pick->assign("Value",VbaValue::numeric(20));
        linaccess::updateNativeFieldProperties(db,"CaptionChoices","label",{{"caption",VbaValue::string("Neuer Kopf")}});
        pick->member("Requery",{});
        assert(header(1)=="Neuer Kopf"&&pick->member("Value",{}).asNumber()==20&&form.hasUnsavedChanges());
        assert(pick->member("Column",{VbaValue::numeric(1),VbaValue::numeric(1)}).asText()=="second");
        pick->assign("ColumnHeads",VbaValue::logical(false));
        assert(view->isHeaderHidden()&&pick->member("ListCount",{}).asNumber()==2);
        pick->assign("ColumnHeads",VbaValue::logical(true));
        assert(header(1)=="Neuer Kopf"&&pick->member("Value",{}).asNumber()==20&&form.hasUnsavedChanges());
        root->member("Undo",{});
        pick->assign("RowSource",VbaValue::string("SELECT id,label AS [Explicit Alias] FROM CaptionChoices ORDER BY id"));
        assert(header(0)=="Schlüssel"&&header(1)=="Explicit Alias");
        pick->assign("RowSource",VbaValue::string("SELECT id,label & '!' AS label FROM CaptionChoices ORDER BY id"));
        assert(header(0)=="Schlüssel"&&header(1)=="label");
        pick->assign("RowSource",VbaValue::string("SELECT id,label FROM CaptionChoices WHERE id<0"));
        assert(header(1)=="Neuer Kopf"&&view->model()->rowCount()==0&&pick->member("ListCount",{}).asNumber()==1);
        linaccess::updateNativeFieldProperties(db,"CaptionChoices","label",{{"caption",VbaValue{}}});
        pick->member("Requery",{});assert(header(1)=="label");
        root->member("Undo",{});assert(form.close());
        assert(sql.exec("SELECT choice FROM records WHERE id=1")&&sql.next()&&sql.value(0).toInt()==10);sql.finish();
    }
    for(const auto* kind:{"ListBox","ComboBox"}) {
        const auto source=QByteArray("Begin Form\nBegin Section\nBegin ")+kind+
            "\nName =\"pick\"\nRowSourceType =\"Value List\"\nColumnCount =2\nColumnHeads =NotDefault\nWidth =4000\nHeight =1800\nEnd\nEnd\nEnd";
        const QByteArray code=R"VBA(Sub Populate()
Me.pick.AddItem "ID;""Display; label"""
Me.pick.AddItem "20;second"
Me.pick.AddItem Index:=0, Item:="10;first"
Me.pick.AddItem "30;third"
Me.pick.RemoveItem Index:=1
End Sub
)VBA";
        AccessFormPreview form(QString::fromUtf8(kind),source,code,db);
        auto pick=makePreviewFormObject(form)->objectMember("pick",{}).object;
        std::vector<VbaValue> none;
        assert(form.executeProcedure("Populate",none).status==linaccess::VbaExecutionStatus::Completed);
        auto* combo=form.findChild<QComboBox*>("access-control-pick");
        auto* view=combo ? qobject_cast<QTreeView*>(combo->view()) : form.findChild<QTreeView*>("access-control-pick");
        assert(view && view->model()->rowCount()==2 && pick->member("ListCount",{}).asNumber()==3);
        assert(view->model()->headerData(1,Qt::Horizontal).toString()=="Display; label");
        assert(pick->member("ItemData",{VbaValue::numeric(0)}).asText()=="10");
        assert(pick->member("Column",{VbaValue::numeric(1),VbaValue::numeric(1)}).asText()=="third");
        const auto rejectRemove=[&](int index,int expected) {
            const auto before=pick->member("RowSource",{}).asText();
            QPointer<QAbstractItemModel> previous=view->model();
            int actual=0;
            try { pick->member("RemoveItem",{VbaValue::numeric(index)}); }
            catch(const linaccess::VbaRuntimeError& error) { actual=error.number; }
            assert(actual==expected && previous==view->model() && before==pick->member("RowSource",{}).asText());
        };
        rejectRemove(2,5);
        if(combo) {
            pick->assign("Value",VbaValue::string("30"));
            rejectRemove(1,3251);
        }
        pick->member("RemoveItem",{VbaValue::numeric(0)});
        if(combo) {
            assert(pick->member("ListIndex",{}).asNumber()==0 && pick->member("Value",{}).asText()=="30");
            pick->assign("Value",VbaValue{});
        }
        pick->member("RemoveItem",{VbaValue::numeric(0)});
        assert(view->model()->rowCount()==0 && pick->member("ListCount",{}).asNumber()==1);
        assert(view->model()->headerData(1,Qt::Horizontal).toString()=="Display; label");
        rejectRemove(0,5);
        assert(!form.hasUnsavedChanges() && form.close());
    }
    auto reportSource=layout; reportSource.replace("Begin Form","Begin Report"); AccessFormPreview report("headed report",reportSource,{},db);
    auto reportPick=makePreviewFormObject(report)->objectMember("pick",{}).object;
    assert(reportPick->member("ColumnHeads",{}).truthy() && reportPick->member("ListCount",{}).asNumber()==3);
    int actual=0; try { reportPick->assign("ColumnHeads",VbaValue::logical(false)); } catch(const linaccess::VbaRuntimeError& failure) { actual=failure.number; } assert(actual==3251); assert(report.close());
}

void testNativeListBox() {
    using linaccess::VbaValue;
    const auto metadata=linaccess::parseAccessFormLayout(QStringLiteral("Begin Form\nBegin ListBox\nMultiSelect =2\nEnd\nBegin Section\nBegin ListBox\nName =\"inherited\"\nEnd\nBegin ListBox\nName =\"single\"\nMultiSelect =0\nEnd\nEnd\nEnd"));
    assert(metadata.controls.size()==2 && metadata.controls[0].multiSelect==2 && metadata.controls[1].multiSelect==0);
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-list-box"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE choices(id INTEGER,label TEXT,extra REAL)"));
    assert(sql.exec("INSERT INTO choices VALUES(10,'first',NULL),(20,'second',2.5)"));
    assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,choice INTEGER)")); assert(sql.exec("INSERT INTO records VALUES(1,10)"));
    assert(sql.exec("CREATE TABLE events(kind TEXT)"));
    const QByteArray layout="Begin Form\nRecordSource =\"records\"\nBegin Section\nBegin ListBox\nName =\"pick\"\nControlSource =\"choice\"\nRowSource =\"SELECT id,label,extra FROM choices ORDER BY id\"\nColumnCount =3\nColumnWidths =\"0;1440;720\"\nWidth =4000\nHeight =1800\nBeforeUpdate =\"[Event Procedure]\"\nAfterUpdate =\"[Event Procedure]\"\nOnClick =\"[Event Procedure]\"\nEnd\nEnd\nEnd";
    const QByteArray code="Sub pick_BeforeUpdate(Cancel As Integer)\nIf Me.Tag=\"block\" Then Cancel=True\nEnd Sub\nSub pick_AfterUpdate()\nCurrentDb.Execute \"INSERT INTO events VALUES('updated')\"\nEnd Sub\nSub pick_Click()\nCurrentDb.Execute \"INSERT INTO events VALUES('clicked')\"\nEnd Sub";
    AccessFormPreview form("native list",layout,code,db); form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents();
    auto* list=dynamic_cast<AccessListBox*>(form.findChild<QTreeView*>("access-control-pick"));
    assert(list && list->isVisible() && !list->isWindow() && !form.findChild<QComboBox*>("access-control-pick"));
    assert(list->rowCount()==2 && list->model()->columnCount()==3 && list->currentIndex().row()==0);
    assert(list->isColumnHidden(0) && list->columnWidth(1)==96 && !QApplication::activePopupWidget());
    auto root=makePreviewFormObject(form),pick=root->objectMember("pick",{}).object;
    assert(pick->member("ListCount",{}).asNumber()==2 && pick->member("Column",{VbaValue::numeric(2),VbaValue::numeric(0)}).kind==VbaValue::Kind::Null);
    const auto click=[&](int row) { QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,list->visualRect(list->model()->index(row,1)).center()); QApplication::processEvents(); };
    const auto count=[&](const char* kind) { QSqlQuery query(db); query.prepare("SELECT COUNT(*) FROM events WHERE kind=?"); query.addBindValue(kind); assert(query.exec() && query.next()); return query.value(0).toInt(); };
    click(1); assert(pick->member("Value",{}).asNumber()==20 && form.hasUnsavedChanges() && count("updated")==1 && count("clicked")==1);
    assert(sql.exec("SELECT choice FROM records WHERE id=1") && sql.next() && sql.value(0).toInt()==10); sql.finish();
    root->assign("Tag",VbaValue::string("block")); click(0);
    assert(count("updated")==1 && count("clicked")==1);
    int error=0; try { root->assign("Dirty",VbaValue::logical(false)); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==2501);
    root->member("Undo",{}); root->assign("Tag",VbaValue::string("")); click(1); root->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT choice FROM records WHERE id=1") && sql.next() && sql.value(0).toInt()==20); sql.finish();
    list->setFocus(); QTest::keyClick(list,Qt::Key_Up); assert(pick->member("Value",{}).asNumber()==10 && form.hasUnsavedChanges()); root->member("Undo",{});
    pick->assign("Locked",VbaValue::logical(true)); assert(pick->member("Locked",{}).truthy()); click(0); QTest::keyClick(list,Qt::Key_Up);
    assert(pick->member("Value",{}).asNumber()==20 && !form.hasUnsavedChanges()); pick->assign("Locked",VbaValue::logical(false));
    QPointer<QAbstractItemModel> previous=list->model(); assert(sql.exec("INSERT INTO choices VALUES(30,'third',3.5)"));
    list->setFocus(); QTest::keyClick(list,Qt::Key_F9);
    assert(!previous && list->rowCount()==3 && pick->member("Value",{}).asNumber()==20 && !form.hasUnsavedChanges());
    previous=list->model(); error=0; try { pick->assign("RowSource",VbaValue::string("SELECT absent FROM choices")); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
    assert(error && list->model()==previous && list->rowCount()==3);
    pick->assign("Value",VbaValue{}); assert(!list->currentIndex().isValid() && list->selectionModel()->selectedRows().isEmpty()); root->member("Undo",{});
    assert(list->currentIndex().row()==1 && !form.hasUnsavedChanges());
    const int beforeSelection=count("updated")+count("clicked");
    pick->assignIndexedMember("Selected",{VbaValue::numeric(0)},VbaValue::logical(true));
    assert(pick->member("Value",{}).asNumber()==10 && pick->member("Selected",{VbaValue::numeric(0)}).truthy());
    pick->assignIndexedMember("Selected",{VbaValue::numeric(0)},VbaValue::logical(false));
    assert(pick->member("Value",{}).kind==VbaValue::Kind::Null && count("updated")+count("clicked")==beforeSelection);
    root->member("Undo",{}); assert(pick->member("ItemsSelected",{}).object->member("Count",{}).asNumber()==1);
    assert(form.close());
    auto unbound=layout; unbound.replace("RecordSource =\"records\"\n",""); unbound.replace("ControlSource =\"choice\"\n","");
    auto failedSource=unbound; failedSource.replace("FROM choices ORDER BY id","FROM deferred_choices ORDER BY id");
    AccessFormPreview recovery("list recovery",failedSource,{},db); recovery.show(); QApplication::setActiveWindow(&recovery); QApplication::processEvents();
    auto* recovering=recovery.findChild<QTreeView*>("access-control-pick"); assert(recovering && recovering->property("la_rows_error").toInt()>0);
    assert(sql.exec("CREATE TABLE deferred_choices(id INTEGER,label TEXT,extra REAL)")); assert(sql.exec("INSERT INTO deferred_choices VALUES(10,'recovered',1)"));
    recovering->setFocus(); QTest::keyClick(recovering,Qt::Key_F9);
    assert(recovering->model()->rowCount()==1 && recovering->property("la_rows_error").toInt()==0 && recovering->toolTip().isEmpty()); assert(recovery.close());
    auto values=unbound; values.replace("SELECT id,label,extra FROM choices ORDER BY id","10;first;1;20;second;2");
    values.replace("Name =\"pick\"","Name =\"pick\"\nRowSourceType =\"Value List\"\nDefaultValue =\"10\"");
    AccessFormPreview valueForm("value list",values,{},db); valueForm.show(); QApplication::setActiveWindow(&valueForm); QApplication::processEvents();
    auto valuePick=makePreviewFormObject(valueForm)->objectMember("pick",{}).object;
    auto* valueList=valueForm.findChild<QTreeView*>("access-control-pick"); assert(valueList && valueList->model()->rowCount()==2 && valueList->currentIndex().row()==0);
    assert(valuePick->member("Column",{VbaValue::numeric(2),VbaValue::numeric(1)}).asText()=="2");
    QTest::mouseClick(valueList->viewport(),Qt::LeftButton,Qt::NoModifier,valueList->visualRect(valueList->model()->index(1,1)).center());
    assert(valuePick->member("Value",{}).asText()=="20" && !valueForm.hasUnsavedChanges()); assert(valueForm.close());
    auto fields=unbound; fields.replace("SELECT id,label,extra FROM choices ORDER BY id","choices");
    fields.replace("ColumnCount =3","RowSourceType =\"Field List\"\nColumnCount =1"); fields.replace("0;1440;720","1440");
    AccessFormPreview fieldForm("field list",fields,{},db); auto fieldPick=makePreviewFormObject(fieldForm)->objectMember("pick",{}).object;
    auto* fieldList=fieldForm.findChild<QTreeView*>("access-control-pick"); assert(fieldList && fieldList->model()->rowCount()==3);
    fieldPick->assign("Value",VbaValue::string("label")); assert(fieldList->currentIndex().row()==1 && fieldPick->member("Value",{}).asText()=="label"); assert(fieldForm.close());
    auto reportLayout=layout; reportLayout.replace("Begin Form","Begin Report");
    AccessFormPreview report("list report",reportLayout,{},db); report.show(); QApplication::setActiveWindow(&report); QApplication::processEvents();
    auto reportPick=makePreviewFormObject(report)->objectMember("pick",{}).object; auto* reportList=report.findChild<QTreeView*>("access-control-pick"); assert(reportList && reportList->currentIndex().row()==1);
    QTest::mouseClick(reportList->viewport(),Qt::LeftButton,Qt::NoModifier,reportList->visualRect(reportList->model()->index(0,1)).center());
    QTest::keyClick(reportList,Qt::Key_Up); assert(reportPick->member("Value",{}).asNumber()==20 && !report.hasUnsavedChanges()); assert(report.close());
    auto multiple=layout; multiple.replace("Begin ListBox\n","Begin ListBox\nMultiSelect =2\n");
    AccessFormPreview extended("multiple list",multiple,{},db);
    assert(extended.findChild<QTreeView*>("access-control-pick"));
    auto extendedPick=makePreviewFormObject(extended)->objectMember("pick",{}).object;
    assert(extendedPick->member("Value",{}).kind==VbaValue::Kind::Null && extendedPick->member("ItemsSelected",{}).object->member("Count",{}).asNumber()==0); assert(extended.close());
}

void testComboListProperties() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","combo-list-properties"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE choices(id INTEGER,label TEXT)"));
    assert(sql.exec("INSERT INTO choices VALUES(10,'first'),(20,'second'),(NULL,'none'),(30,'')"));
    assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,choice TEXT)")); assert(sql.exec("INSERT INTO records VALUES(1,10)"));
    const QByteArray layout="Begin Form\nRecordSource =\"records\"\nBegin Section\nBegin ComboBox\nName =\"pick\"\nControlSource =\"choice\"\nRowSource =\"SELECT id,label FROM choices ORDER BY rowid\"\nColumnCount =2\nColumnWidths =\"0;1440\"\nEnd\nBegin TextBox\nName =\"plain\"\nEnd\nEnd\nEnd";
    const QByteArray code="Sub Inspect()\nMe.Tag=CStr(Me.pick.ListIndex)&\":\"&CStr(Me.pick.ItemData(1))\nEnd Sub\nSub RejectWrite()\nMe.pick.ListIndex=1\nEnd Sub";
    AccessFormPreview form("list properties",layout,code,db); form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents();
    auto root=makePreviewFormObject(form),pick=root->objectMember("pick",{}).object;
    auto* combo=form.findChild<QComboBox*>("access-control-pick"); assert(combo && combo->count()==0);
    assert(pick->member("ListIndex",{}).asNumber()==0 && combo->count()==4 && !form.hasUnsavedChanges());
    std::vector<VbaValue> none; assert(form.executeProcedure("Inspect",none).status==linaccess::VbaExecutionStatus::Completed);
    assert(root->member("Tag",{}).asText()=="0:20");
    assert(pick->member("ItemData",{VbaValue::numeric(2)}).kind==VbaValue::Kind::Null);
    assert(pick->member("ItemData",{VbaValue::empty()}).asNumber()==10);
    assert(pick->member("ItemData",{VbaValue::numeric(0.5)}).asNumber()==10);
    assert(pick->member("ItemData",{VbaValue::numeric(1.5)}).kind==VbaValue::Kind::Null);
    assert(pick->member("ItemData",{VbaValue::string("1")}).asNumber()==20);
    class Index final:public linaccess::VbaObject {
    public:
        int reads{};
        VbaValue scalarValue() override { ++reads; return VbaValue::numeric(1); }
        VbaValue member(std::string_view,const std::vector<VbaValue>&) override { throw linaccess::VbaRuntimeError(438,"No members"); }
    };
    auto index=std::make_shared<Index>(); assert(pick->member("ItemData",{VbaValue::reference(index)}).asNumber()==20 && index->reads==1);
    const auto error=[&](const char* name,const std::vector<VbaValue>& args,int expected) {
        int actual=0; try { pick->member(name,args); } catch(const linaccess::VbaRuntimeError& failure) { actual=failure.number; } assert(actual==expected);
    };
    error("ListIndex",{VbaValue::numeric(0)},450); error("ItemData",{},450);
    error("ItemData",{VbaValue::numeric(0),VbaValue::numeric(1)},450);
    error("ItemData",{VbaValue{}},94); error("ItemData",{VbaValue::string("bad")},13);
    error("ItemData",{VbaValue::numeric(-1)},5); error("ItemData",{VbaValue::numeric(4)},5);
    error("ItemData",{VbaValue::numeric(2147483648.0)},6);
    for(const auto* name:{"ListIndex","ItemData"}) {
        int actual=0; try { pick->assign(name,VbaValue::numeric(1)); } catch(const linaccess::VbaRuntimeError& failure) { actual=failure.number; } assert(actual==383);
        actual=0; try { root->objectMember("plain",{}).object->member(name,{}); } catch(const linaccess::VbaRuntimeError& failure) { actual=failure.number; } assert(actual==438);
    }
    const auto rejected=form.executeProcedure("RejectWrite",none); assert(rejected.status==linaccess::VbaExecutionStatus::Error && rejected.errorNumber==383);
    pick->assign("Value",VbaValue::numeric(20)); assert(pick->member("ListIndex",{}).asNumber()==1);
    pick->assign("Value",VbaValue{}); assert(pick->member("ListIndex",{}).asNumber()==-1 && combo->currentText().isEmpty());
    pick->assign("Value",VbaValue::numeric(999)); assert(pick->member("ListIndex",{}).asNumber()==-1);
    pick->assign("Value",VbaValue::numeric(10)); root->member("Undo",{});
    combo->lineEdit()->setFocus(); combo->lineEdit()->selectAll(); QTest::keyClicks(combo->lineEdit(),"pending");
    error("ListIndex",{},3251); assert(pick->member("ItemData",{VbaValue::numeric(1)}).asNumber()==20 && combo->currentText()=="pending");
    QTest::keyClick(combo->lineEdit(),Qt::Key_Escape); assert(!form.hasUnsavedChanges());
    pick->assign("BoundColumn",VbaValue::numeric(2)); pick->assign("Value",VbaValue::string("second"));
    assert(pick->member("ListIndex",{}).asNumber()==1 && pick->member("ItemData",{VbaValue::numeric(1)}).asText()=="second");
    const auto empty=pick->member("ItemData",{VbaValue::numeric(3)}); assert(empty.kind==VbaValue::Kind::Text && empty.asText().empty());
    pick->assign("Value",VbaValue::string("")); assert(pick->member("ListIndex",{}).asNumber()==3 && combo->currentText().isEmpty());
    pick->assign("Value",VbaValue{}); assert(pick->member("ListIndex",{}).asNumber()==-1 && combo->currentText().isEmpty());
    pick->assign("BoundColumn",VbaValue::numeric(0)); pick->assign("Value",VbaValue::numeric(1));
    assert(pick->member("ListIndex",{}).asNumber()==1 && pick->member("ItemData",{VbaValue::numeric(1)}).asNumber()==1);
    pick->assign("BoundColumn",VbaValue::numeric(1)); root->member("Undo",{});
    assert(pick->member("ListIndex",{}).asNumber()==0 && !form.hasUnsavedChanges());
    assert(sql.exec("DELETE FROM choices WHERE id=10")); pick->member("Requery",{});
    assert(pick->member("ListIndex",{}).asNumber()==-1 && pick->member("ItemData",{VbaValue::numeric(0)}).asNumber()==20);
    assert(sql.exec("SELECT choice FROM records WHERE id=1") && sql.next() && sql.value(0).toInt()==10); sql.finish();
    assert(form.close());
    auto reportLayout=layout; reportLayout.replace("Begin Form","Begin Report");
    AccessFormPreview report("list report",reportLayout,{},db);
    auto reportPick=makePreviewFormObject(report)->objectMember("pick",{}).object;
    int actual=0; try { reportPick->member("ListIndex",{}); } catch(const linaccess::VbaRuntimeError& failure) { actual=failure.number; } assert(actual==3251);
    assert(reportPick->member("ItemData",{VbaValue::numeric(0)}).asNumber()==20); assert(report.close());
}

void testComboKeyboardRefresh() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","combo-keyboard-refresh"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE choices(id INTEGER,label TEXT)"));
    assert(sql.exec("INSERT INTO choices VALUES(10,'first'),(20,'second')"));
    assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,choice INTEGER)"));
    assert(sql.exec("INSERT INTO records VALUES(1,10)"));
    const QByteArray layout="Begin Form\nRecordSource =\"records\"\nKeyPreview =NotDefault\nOnKeyDown =\"[Event Procedure]\"\nBegin Section\nBegin ComboBox\nName =\"pick\"\nControlSource =\"choice\"\nRowSource =\"SELECT id,label FROM choices ORDER BY id\"\nColumnCount =2\nColumnWidths =\"0;1440\"\nEnd\nEnd\nEnd";
    const QByteArray code="Sub Form_KeyDown(KeyCode As Integer,Shift As Integer)\nIf Me.Tag=\"block\" And (KeyCode=vbKeyF9 Or KeyCode=vbKeyF4) Then KeyCode=0\nEnd Sub";
    AccessFormPreview form("keyboard refresh",layout,code,db); form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents();
    auto root=makePreviewFormObject(form); auto control=root->objectMember("pick",{}).object;
    assert(control->member("Column",{VbaValue::numeric(1),VbaValue::numeric(0)}).asText()=="first");
    auto* combo=form.findChild<QComboBox*>("access-control-pick"); assert(combo);
    auto* editor=combo->lineEdit(); editor->setFocus();
    root->assign("Tag",VbaValue::string("block"));
    QTest::keyClick(editor,Qt::Key_F4); assert(!combo->view()->isVisible());
    assert(sql.exec("UPDATE choices SET label='updated' WHERE id=10"));
    assert(sql.exec("INSERT INTO choices VALUES(30,'third')"));
    QPointer<QAbstractItemModel> previous=combo->model();
    QTest::keyClick(editor,Qt::Key_F9); assert(combo->model()==previous && combo->count()==2 && combo->currentText()=="first");
    root->assign("Tag",VbaValue::string(""));
    QTest::keyClick(editor,Qt::Key_F9);
    assert(!previous && combo->count()==3 && combo->currentText()=="updated" && editor->hasFocus());
    assert(!form.hasUnsavedChanges() && control->member("Value",{}).asNumber()==10);
    QTest::keyClick(editor,Qt::Key_F4); QApplication::processEvents(); assert(combo->view()->isVisible()); combo->hidePopup(); editor->setFocus();
    editor->selectAll(); QTest::keyClicks(editor,"pen");
    assert(editor->isModified() && form.hasUnsavedChanges());
    QTest::keyClick(editor,Qt::Key_F9);
    assert(combo->currentText()=="pen" && editor->isModified() && editor->hasFocus() && form.hasUnsavedChanges());
    previous=combo->model(); assert(sql.exec("DROP TABLE choices"));
    QTest::keyClick(editor,Qt::Key_F9);
    assert(combo->model()==previous && combo->count()==3 && combo->currentText()=="pen" && editor->isModified());
    assert(sql.exec("CREATE TABLE choices(id INTEGER,label TEXT)")); assert(sql.exec("INSERT INTO choices VALUES(10,'recovered')"));
    QTest::keyClick(editor,Qt::Key_F9);
    assert(!previous && combo->count()==1 && combo->currentText()=="pen" && editor->isModified());
    assert(sql.exec("SELECT choice FROM records WHERE id=1") && sql.next() && sql.value(0).toInt()==10); sql.finish();
    QTest::keyClick(editor,Qt::Key_Escape);
    assert(control->member("Value",{}).asNumber()==10 && combo->currentText()=="recovered" && !form.hasUnsavedChanges());
    assert(form.close());
}

void testComboAutoPopup() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","auto-combo-popup"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery query(db); assert(query.exec("CREATE TABLE choices(id INTEGER,label TEXT)"));
    assert(query.exec("INSERT INTO choices VALUES(1,'first'),(2,'second')"));
    assert(query.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,choice INTEGER)"));
    assert(query.exec("INSERT INTO records VALUES(1,1)"));
    const QByteArray layout="Begin Form\nRecordSource =\"records\"\nBegin Section\nBegin ComboBox\nName =\"pick\"\nControlSource =\"choice\"\nRowSource =\"SELECT id,label FROM choices ORDER BY id\"\nColumnCount =2\nColumnWidths =\"0;1440\"\nWidth =3000\nHeight =300\nEnd\nEnd\nEnd\n";
    const auto clickArrow=[](QComboBox* combo) {
        QStyleOptionComboBox option; option.initFrom(combo); option.editable=combo->isEditable();
        const auto arrow=combo->style()->subControlRect(QStyle::CC_ComboBox,&option,QStyle::SC_ComboBoxArrow,combo);
        QTest::mouseClick(combo,Qt::LeftButton,Qt::NoModifier,arrow.center()); QApplication::processEvents();
    };
    AccessFormPreview mouse("mouse popup",layout,{},db); mouse.show(); QApplication::setActiveWindow(&mouse); QApplication::processEvents();
    auto* combo=mouse.findChild<QComboBox*>("access-control-pick"); assert(combo && combo->count()==0);
    clickArrow(combo); assert(combo->count()==2 && combo->view()->isVisible() && combo->currentText()=="first");
    assert(!mouse.hasUnsavedChanges());
    auto* view=qobject_cast<QTreeView*>(combo->view()); assert(view);
    bool timerDelivered=false; QTimer popupTimer; popupTimer.setSingleShot(true);
    QObject::connect(&popupTimer,&QTimer::timeout,[&] { timerDelivered=true; }); popupTimer.start(20);
    QTest::qWait(QApplication::doubleClickInterval()+20); // Qt blocks the first release during its double-click interval.
    assert(timerDelivered);
    QTest::mouseMove(view->viewport(),view->visualRect(combo->model()->index(1,1)).center()); QApplication::processEvents();
    QTest::mouseClick(view->viewport(),Qt::LeftButton,Qt::NoModifier,view->visualRect(combo->model()->index(1,1)).center()); QApplication::processEvents();
    if (makePreviewFormObject(mouse)->item("pick").asNumber()!=2) {
        const auto rect=view->visualRect(combo->model()->index(1,1));
        std::cerr<<"Popup selection diagnostic: row="<<combo->currentIndex()<<", view row="<<view->currentIndex().row()
            <<", viewport="<<view->viewport()->width()<<"x"<<view->viewport()->height()<<", target="<<rect.x()<<","<<rect.y()<<","<<rect.width()<<","<<rect.height()
            <<", visible="<<view->isVisible()<<'\n';
    }
    assert(makePreviewFormObject(mouse)->item("pick").asNumber()==2);
    makePreviewFormObject(mouse)->assign("Dirty",VbaValue::logical(false));
    assert(query.exec("SELECT choice FROM records WHERE id=1") && query.next() && query.value(0).toInt()==2); query.finish();
    assert(mouse.close());
    AccessFormPreview keyboard("keyboard popup",layout,{},db); keyboard.show(); QApplication::setActiveWindow(&keyboard); QApplication::processEvents();
    auto* keys=keyboard.findChild<QComboBox*>("access-control-pick"); assert(keys && keys->count()==0); keys->setFocus();
    QTest::keyClick(keys,Qt::Key_Down,Qt::AltModifier); QApplication::processEvents();
    assert(keys->count()==2 && keys->view()->isVisible() && keys->currentText()=="second"); keys->hidePopup(); assert(keyboard.close());
    // This regression is specifically the literal pending-text case. With
    // Access 2003's default AutoExpand=Yes, "sec" completes to "second"
    // before the first popup; explicitly disable completion to exercise
    // preservation of a partial draft on lazy popup loading.
    auto literalLayout=layout;literalLayout.replace("Begin ComboBox\nName =\"pick\"","Begin ComboBox\nAutoExpand =0\nName =\"pick\"");
    assert(literalLayout!=layout);
    AccessFormPreview draft("typed popup",literalLayout,{},db); draft.show(); QApplication::setActiveWindow(&draft); QApplication::processEvents();
    auto* typed=draft.findChild<QComboBox*>("access-control-pick"); assert(typed && typed->count()==0);
    typed->setFocus(); typed->lineEdit()->selectAll(); QTest::keyClicks(typed->lineEdit(),"sec");
    QTest::keyClick(typed,Qt::Key_Down,Qt::AltModifier); QApplication::processEvents();
    assert(typed->count()==2 && typed->view()->isVisible() && typed->currentText()=="sec");
    auto* typedView=qobject_cast<QTreeView*>(typed->view()); assert(typedView);
    QTest::mouseClick(typedView->viewport(),Qt::LeftButton,Qt::NoModifier,typedView->visualRect(typed->model()->index(0,1)).center()); QApplication::processEvents();
    assert(makePreviewFormObject(draft)->item("pick").asNumber()==1 && draft.close());
    assert(query.exec("SELECT choice FROM records WHERE id=1") && query.next() && query.value(0).toInt()==1); query.finish();
    // Independently keep the default completion case: the list is lazily
    // loaded before typing, completed text survives opening the actual
    // popup, and the previous bound key does not change until selection.
    AccessFormPreview expanded("typed autoexpanded popup",layout,{},db);expanded.show();QApplication::setActiveWindow(&expanded);QApplication::processEvents();
    auto* autocomplete=expanded.findChild<QComboBox*>("access-control-pick");assert(autocomplete&&autocomplete->count()==0);
    autocomplete->setFocus();autocomplete->lineEdit()->selectAll();QTest::keyClicks(autocomplete->lineEdit(),"sec");
    assert(autocomplete->count()==2&&autocomplete->currentText()=="second"&&autocomplete->lineEdit()->selectedText()=="ond");
    assert(makePreviewFormObject(expanded)->item("pick").asNumber()==1);
    QTest::keyClick(autocomplete,Qt::Key_Down,Qt::AltModifier);QApplication::processEvents();
    assert(autocomplete->count()==2&&autocomplete->view()->isVisible()&&autocomplete->currentText()=="second");
    auto* autoView=qobject_cast<QTreeView*>(autocomplete->view());assert(autoView);
    QTest::qWait(QApplication::doubleClickInterval()+20);
    QTest::mouseClick(autoView->viewport(),Qt::LeftButton,Qt::NoModifier,autoView->visualRect(autocomplete->model()->index(0,1)).center());QApplication::processEvents();
    assert(makePreviewFormObject(expanded)->item("pick").asNumber()==1&&expanded.close());
    auto failedLayout=layout; failedLayout.replace("RecordSource =\"records\"",""); failedLayout.replace("ControlSource =\"choice\"","");
    failedLayout.replace("SELECT id,label FROM choices ORDER BY id","SELECT id,label FROM pending ORDER BY id");
    AccessFormPreview recovery("popup recovery",failedLayout,{},db); recovery.show(); QApplication::setActiveWindow(&recovery); QApplication::processEvents();
    auto* pending=recovery.findChild<QComboBox*>("access-control-pick"); assert(pending);
    auto model=makePreviewFormObject(recovery); model->assignItem("pick",VbaValue::numeric(42));
    clickArrow(pending);
    assert(pending->count()==0 && !pending->view()->isVisible() && pending->property("la_rows_error").toInt()>0);
    assert(model->item("pick").asNumber()==42);
    assert(query.exec("CREATE TABLE pending(id INTEGER,label TEXT)")); assert(query.exec("INSERT INTO pending VALUES(42,'recovered')"));
    QTest::keyClick(pending,Qt::Key_Down,Qt::AltModifier); QApplication::processEvents();
    assert(pending->count()==1 && pending->view()->isVisible() && pending->currentText()=="recovered");
    assert(model->item("pick").asNumber()==42 && pending->property("la_rows_error").toInt()==0);
    pending->hidePopup(); assert(recovery.close());
}

void testCommandRequery() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","command-requery"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,name TEXT)"));
    assert(sql.exec("INSERT INTO records VALUES(1,'old')"));
    assert(sql.exec("CREATE TABLE choices(id INTEGER,label TEXT)"));
    assert(sql.exec("INSERT INTO choices VALUES(1,'first')"));
    const QByteArray layout=R"FORM(Begin Form
RecordSource ="records"
BeforeUpdate ="[Event Procedure]"
Begin Section
Begin TextBox
Name ="name"
ControlSource ="name"
End
Begin ComboBox
Name ="pick"
RowSource ="SELECT id,label FROM choices ORDER BY id"
ColumnCount =2
ColumnWidths ="0;1440"
End
End
End
)FORM";
    const QByteArray targetCode=R"VBA(Sub Form_BeforeUpdate(Cancel As Integer)
If Me.Tag="block" Then Cancel=1
End Sub
)VBA";
    auto callerLayout=layout; callerLayout.replace("RecordSource =\"records\"",""); callerLayout.replace("ControlSource =\"name\"","");
    const QByteArray callerCode=R"VBA(Sub NamedControl()
DoCmd.Requery "PiCk"
Me.Tag=Screen.ActiveForm.Name
End Sub
Sub BoundControl()
Application.DoCmd.Requery "name"
End Sub
Sub ExplicitControl()
Me.pick.Requery
End Sub
)VBA";
    AccessFormPreview target("requery target",layout,targetCode,db);
    AccessFormPreview caller("requery caller",callerLayout,callerCode,db);
    auto targetRoot=makePreviewFormObject(target),callerRoot=makePreviewFormObject(caller);
    auto targetPick=targetRoot->objectMember("pick",{}).object,callerPick=callerRoot->objectMember("pick",{}).object;
    const auto label=[](const auto& pick) { return pick->member("Column",{VbaValue::numeric(1),VbaValue::numeric(0)}).asText(); };
    assert(label(targetPick)=="first" && label(callerPick)=="first");
    auto* targetCombo=target.findChild<QComboBox*>("access-control-pick");
    auto* callerCombo=caller.findChild<QComboBox*>("access-control-pick"); assert(targetCombo && callerCombo);
    assert(sql.exec("INSERT INTO choices VALUES(2,'second')"));
    assert(sql.exec("UPDATE choices SET label='updated' WHERE id=1"));
    assert(sql.exec("UPDATE records SET name='external' WHERE id=1"));
    assert(targetRoot->item("name").asText()=="old");
    caller.show(); target.show(); QApplication::setActiveWindow(&target); QApplication::processEvents();
    std::vector<VbaValue> none;
    assert(caller.executeProcedure("NamedControl",none).status==linaccess::VbaExecutionStatus::Completed);
    assert(targetCombo->count()==2 && label(targetPick)=="updated");
    assert(callerCombo->count()==1 && label(callerPick)=="first");
    assert(callerRoot->member("Tag",{}).asText()=="requery target");
    assert(caller.executeProcedure("BoundControl",none).status==linaccess::VbaExecutionStatus::Completed);
    assert(targetRoot->item("name").asText()=="external");
    targetRoot->assign("Tag",VbaValue::string("block"));
    targetRoot->assignItem("name",VbaValue::string("pending"));
    const auto cancelled=caller.executeProcedure("BoundControl",none);
    assert(cancelled.errorNumber==2501 && target.hasUnsavedChanges() && targetRoot->item("name").asText()=="pending");
    assert(sql.exec("SELECT name FROM records WHERE id=1") && sql.next() && sql.value(0).toString()=="external"); sql.finish();
    targetRoot->member("Undo",{});
    assert(caller.executeProcedure("ExplicitControl",none).status==linaccess::VbaExecutionStatus::Completed);
    assert(callerCombo->count()==2 && label(callerPick)=="updated");
    assert(caller.close() && target.close());
}
