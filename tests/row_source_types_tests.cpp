#include "access_list_box.hpp"
#include "access_form_preview.hpp"
#include "access_form_objects.hpp"
#include "access_value_list.hpp"
#include "dao_database.hpp"
#include "native_stored_form.hpp"
#include "execution_capabilities.hpp"
#include <QCryptographicHash>
#include <QApplication>
#include <QJsonObject>
#include <QJsonDocument>
#include <QComboBox>
#include <QPointer>
#include <QSqlQuery>
#include <QTest>
#include <QTreeView>
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>

namespace {
void testListDoubleClick(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery query(db);assert(query.exec("CREATE TABLE list_click_trace(event TEXT,selected INTEGER)"));query.finish();
    const QByteArray source=R"FORM(Begin Form
Begin Section
Begin ListBox
Name ="pick"
RowSourceType ="Value List"
RowSource ="11;first;22;second;33;third"
ColumnCount =2
ColumnWidths ="0;1440"
Width =3000
Height =2400
OnClick ="[Event Procedure]"
OnDblClick ="[Event Procedure]"
End
End
End
)FORM";
    const QByteArray code=R"VBA(Private Sub pick_Click()
CurrentDb.Execute "INSERT INTO list_click_trace VALUES('click'," & Me.pick.Value & ")"
End Sub
Private Sub pick_DblClick(Cancel As Integer)
CurrentDb.Execute "INSERT INTO list_click_trace VALUES('double'," & Me.pick.Value & ")"
If Me.Tag = "cancel" Then Cancel = True
End Sub
Private Sub Form_DblClick(Cancel As Integer)
CurrentDb.Execute "INSERT INTO list_click_trace VALUES('form',-1)"
Cancel=True
End Sub
Sub EnableFormDouble()
If Me.pick.OnDblClick <> "[Event Procedure]" Or Me.OnDblClick <> "" Then Err.Raise 5
Me.pick.OnDblClick=""
Me.OnDblClick="[Event Procedure]"
End Sub
Sub EnableListDouble()
Me.OnDblClick=""
Me.pick.OnDblClick="[Event Procedure]"
End Sub
)VBA";
    AccessFormPreview preview("List double-click",source,code,db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto pick=root->objectMember("pick",{}).object;
    auto* list=preview.findChild<QTreeView*>("access-control-pick");assert(list);
    assert(pick->member("ListCount",{}).asNumber()==3);
    const auto trace=[&]{
        QStringList result;assert(query.exec("SELECT event,selected FROM list_click_trace ORDER BY rowid"));
        while(query.next())result.append(query.value(0).toString()+":"+query.value(1).toString());query.finish();return result;
    };
    const auto point=[&](int row){return list->visualRect(list->model()->index(row,1)).center();};
    list->setFocus();QApplication::processEvents();
    QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,point(1));QApplication::processEvents();
    assert(pick->member("Value",{}).asNumber()==22&&trace()==QStringList{"click:22"});
    QTest::mouseDClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,point(1));QApplication::processEvents();
    assert(trace()==QStringList({"click:22","double:22"}));
    QTest::mouseDClick(list->viewport(),Qt::RightButton,Qt::NoModifier,point(1));QApplication::processEvents();
    assert(trace()==QStringList({"click:22","double:22"}));
    const QPoint blank(point(1).x(),list->viewport()->height()-5);
    assert(!list->indexAt(blank).isValid());
    QTest::mouseDClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,blank);QApplication::processEvents();
    QTest::mouseDClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,point(2));QApplication::processEvents();
    assert(trace()==QStringList({"click:22","double:22"})&&pick->member("Value",{}).asNumber()==22);
    root->assign("Tag",VbaValue::string("cancel"));
    QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,point(2));QApplication::processEvents();
    QTest::mouseDClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,point(2));QApplication::processEvents();
    assert(trace()==QStringList({"click:22","double:22","click:33","double:33"}));
    const auto event=preview.eventResult("control:pick:DblClick");
    assert(event&&event->cancelled&&pick->member("Value",{}).asNumber()==33&&!preview.hasUnsavedChanges());
    std::vector<VbaValue> args;const auto enabled=preview.executeProcedure("EnableFormDouble",args);
    assert(enabled.status==VbaExecutionStatus::Completed&&pick->member("OnDblClick",{}).asText().empty()&&root->member("OnDblClick",{}).asText()=="[Event Procedure]");
    auto* canvas=preview.findChild<QWidget*>("access-form-canvas");assert(canvas);
    const QPoint canvasBlank(canvas->width()-5,canvas->height()-5);assert(!canvas->childAt(canvasBlank));
    QTest::mouseDClick(canvas,Qt::RightButton,Qt::NoModifier,canvasBlank);
    QTest::mouseDClick(canvas,Qt::LeftButton,Qt::NoModifier,canvasBlank);QApplication::processEvents();
    assert(trace()==QStringList({"click:22","double:22","click:33","double:33","form:-1"}));
    assert(preview.eventResult("OnDblClick")&&preview.eventResult("OnDblClick")->cancelled);
    // Disabled field binding must not fall through to the form event.
    QTest::mouseDClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,point(2));QApplication::processEvents();
    assert(trace()==QStringList({"click:22","double:22","click:33","double:33","form:-1"}));
    assert(preview.executeProcedure("EnableListDouble",args).status==VbaExecutionStatus::Completed);
    assert(root->member("OnDblClick",{}).asText().empty()&&pick->member("OnDblClick",{}).asText()=="[Event Procedure]");
    int invalid=0;try{pick->assign("OnDblClick",VbaValue{});}catch(const VbaRuntimeError& error){invalid=error.number;}assert(invalid==94&&pick->member("OnDblClick",{}).asText()=="[Event Procedure]");
    QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,point(2));QTest::mouseDClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,point(2));QApplication::processEvents();
    assert(trace()==QStringList({"click:22","double:22","click:33","double:33","form:-1","click:33","double:33"})&&preview.close());

    // Native authoring generates and reopens the form event from its
    // recorded procedure, without patching the generated SaveAsText.
    const auto packet=nativeStoredForm("Native double form",{{"table",""},{"fields",QJsonArray{}},{"vba","Private Sub Form_DblClick(Cancel As Integer)\nMe.Tag=\"authored\"\nCancel=True\nEnd Sub"}},db);
    const auto parsed=parseAccessFormLayout(QString::fromUtf8(packet.layout));assert(parsed.events.value("ondblclick")=="[Event Procedure]");
    AccessFormPreview authored(packet.name,packet.layout,packet.code,db);authored.show();QApplication::setActiveWindow(&authored);QApplication::processEvents();
    auto* authoredCanvas=authored.findChild<QWidget*>("access-form-canvas");assert(authoredCanvas);
    QTest::mouseDClick(authoredCanvas,Qt::LeftButton,Qt::NoModifier,QPoint(authoredCanvas->width()-5,authoredCanvas->height()-5));
    assert(makePreviewFormObject(authored)->member("Tag",{}).asText()=="authored"&&authored.eventResult("OnDblClick")->cancelled&&authored.close());
}

void testComboActivation(QSqlDatabase db,QByteArray layout) {
    using namespace linaccess;
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE combo_events(event TEXT,selected INTEGER)"));
    layout.replace("Name =\"pick\"",R"FORM(Name ="pick"
EventProcPrefix ="Choice"
BeforeUpdate ="[Event Procedure]"
AfterUpdate ="[Event Procedure]"
OnClick ="[Event Procedure]")FORM");
    // Both rows have the same visible text. The bound key decides which
    // value the VBA procedure sees after selecting the second row.
    layout.replace("1;first;2;second","1;same;2;same");
    const QByteArray code=R"VBA(Sub Choice_BeforeUpdate(Cancel As Integer)
CurrentDb.Execute "INSERT INTO combo_events VALUES('before'," & Me!pick & ")"
If Me.Tag="block" Then Cancel=1
End Sub
Sub Choice_AfterUpdate()
CurrentDb.Execute "INSERT INTO combo_events VALUES('after'," & Me!pick & ")"
End Sub
Sub Choice_Click()
CurrentDb.Execute "INSERT INTO combo_events VALUES('click'," & Me!pick & ")"
End Sub
)VBA";
    AccessFormPreview preview("combo activation",layout,code,db);
    preview.show(); preview.activateWindow(); QApplication::processEvents();
    auto form=makePreviewFormObject(preview);
    auto* combo=preview.findChild<QComboBox*>("access-control-pick"); assert(combo);
    const auto selectRow=[&](int row) {
        combo->setFocus();
        QTest::keyClick(combo,Qt::Key_Down,Qt::AltModifier); QApplication::processEvents();
        auto* view=qobject_cast<QTreeView*>(combo->view()); assert(view && view->isVisible());
        QTest::qWait(QApplication::doubleClickInterval()+20);
        const auto point=view->visualRect(combo->model()->index(row,1)).center();
        QTest::mouseMove(view->viewport(),point);
        QTest::mouseClick(view->viewport(),Qt::LeftButton,Qt::NoModifier,point);
        QApplication::processEvents();
        assert(!view->isVisible() && combo->currentIndex()==row);
    };
    const auto events=[&] {
        QStringList observed;
        assert(query.exec("SELECT event,selected FROM combo_events ORDER BY rowid"));
        while(query.next()) observed.append(query.value(0).toString()+query.value(1).toString());
        query.finish();
        assert(query.exec("DELETE FROM combo_events"));
        return observed;
    };
    selectRow(0);
    assert(events()==QStringList{"click1"} && !preview.hasUnsavedChanges());
    selectRow(1);
    assert(events()==QStringList({"before2","after2","click2"}) && preview.hasUnsavedChanges());
    form->member("Undo",{});
    assert(form->item("pick").asNumber()==1 && events().isEmpty());
    form->assign("Tag",VbaValue::string("block"));
    selectRow(1);
    assert(events()==QStringList{"before2"});
    form->member("Undo",{});
    assert(!preview.hasUnsavedChanges() && preview.close());
}

void testCustomListCallbacks(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE list_callback_events(control TEXT,code INTEGER,r INTEGER,c INTEGER)"));
    assert(sql.exec("CREATE TABLE callback_records(id INTEGER PRIMARY KEY,choice INTEGER)"));assert(sql.exec("INSERT INTO callback_records VALUES(1,100),(2,200)"));
    assert(sql.exec("CREATE TABLE IF NOT EXISTS main._la_objects(kind TEXT,name TEXT,definition TEXT,UNIQUE(kind,name))"));sql.finish();
    const QString code=R"VBA(Public Function NativeChoiceCallback(fld As Control, id As Variant, row As Variant, col As Variant, code As Variant) As Variant
Static serial As Long
CurrentDb.Execute "INSERT INTO list_callback_events VALUES ('" & fld.Name & "'," & CLng(code) & "," & CLng(row) & "," & CLng(col) & ")"
Select Case code
Case acLBInitialize
    NativeChoiceCallback=True
Case acLBOpen
    serial=serial+1
    NativeChoiceCallback=serial
Case acLBGetRowCount
    NativeChoiceCallback=2
Case acLBGetColumnCount
    NativeChoiceCallback=3
Case acLBGetColumnWidth
    If col=1 Then NativeChoiceCallback=1440 Else NativeChoiceCallback=0
Case acLBGetValue
    If fld.Parent.Tag="fail-refresh" Then Err.Raise 5
    Select Case col
    Case 0
        NativeChoiceCallback=CLng(row+100)
    Case 1
        NativeChoiceCallback="value" & CStr(id) & ":" & CStr(row)
    Case 2
        If row=0 Then NativeChoiceCallback=CCur("922337203685477.5806") Else NativeChoiceCallback=Null
    End Select
Case acLBGetFormat
    NativeChoiceCallback=-1
Case acLBEnd
    NativeChoiceCallback=Null
End Select
End Function
Public Function FailingChoiceCallback(fld As Control, id As Variant, row As Variant, col As Variant, code As Variant) As Variant
Select Case code
Case acLBInitialize
    FailingChoiceCallback=True
Case acLBOpen
    FailingChoiceCallback=1
Case acLBGetRowCount, acLBGetColumnCount
    FailingChoiceCallback=1
Case acLBGetColumnWidth
    FailingChoiceCallback=-1
Case acLBGetValue
    Err.Raise 5
Case acLBEnd
    CurrentDb.Execute "INSERT INTO list_callback_events VALUES ('fail',9,0,0)"
End Select
End Function
Public Function RecursiveChoiceCallback(fld As Control, id As Variant, row As Variant, col As Variant, code As Variant) As Variant
Select Case code
Case acLBInitialize
    RecursiveChoiceCallback=True
Case acLBOpen
    RecursiveChoiceCallback=1
Case acLBGetRowCount, acLBGetColumnCount
    RecursiveChoiceCallback=1
Case acLBGetColumnWidth
    RecursiveChoiceCallback=-1
Case acLBGetValue
    fld.Requery
Case acLBEnd
    CurrentDb.Execute "INSERT INTO list_callback_events VALUES ('recursive',9,0,0)"
End Select
End Function
Public Function MovingChoiceCallback(fld As Control, id As Variant, row As Variant, col As Variant, code As Variant) As Variant
Select Case code
Case acLBInitialize
    MovingChoiceCallback=True
Case acLBOpen
    MovingChoiceCallback=1
Case acLBGetRowCount, acLBGetColumnCount
    MovingChoiceCallback=1
Case acLBGetColumnWidth
    MovingChoiceCallback=-1
Case acLBGetValue
    DoCmd.GoToRecord , , acNext
    MovingChoiceCallback=999
Case acLBEnd
    CurrentDb.Execute "INSERT INTO list_callback_events VALUES ('moving',9,0,0)"
End Select
End Function
)VBA";
    sql.prepare("INSERT INTO main._la_objects(kind,name,definition) VALUES('module','CustomListFixture',?)");sql.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"vba",code}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();
    const auto count=[&](const QString& name,int code,int total){sql.prepare("SELECT count(*) FROM list_callback_events WHERE control=? AND code=?");sql.addBindValue(name);sql.addBindValue(code);assert(sql.exec()&&sql.next()&&sql.value(0).toInt()==total);sql.finish();};
    const QByteArray source=R"FORM(Begin Form
RecordSource ="callback_records"
OnUnload ="[Event Procedure]"
Begin Section
Begin ListBox
Name ="DynamicList"
RowSourceType ="NativeChoiceCallback"
ColumnCount =3
ColumnWidths ="1440;0;0"
Width =3000
Height =1200
End
Begin ComboBox
Name ="DynamicCombo"
ControlSource ="choice"
RowSourceType ="NativeChoiceCallback"
ColumnCount =3
ColumnWidths ="1440;0;0"
Top =1500
Width =3000
Height =300
End
Begin ComboBox
Name ="FailureCombo"
RowSourceType ="FailingChoiceCallback"
ColumnCount =1
Top =1900
Width =3000
Height =300
End
Begin ComboBox
Name ="RecursiveCombo"
RowSourceType ="RecursiveChoiceCallback"
ColumnCount =1
Top =2300
Width =3000
Height =300
End
Begin ComboBox
Name ="MovingCombo"
RowSourceType ="MovingChoiceCallback"
ColumnCount =1
Top =2700
Width =3000
Height =300
End
End
End
)FORM";
    AccessFormPreview preview("public callback fixture",source,"Private Sub Form_Unload(Cancel As Integer)\nIf Me.Tag=\"hold\" Then Cancel=True\nEnd Sub",db);
    auto root=makePreviewFormObject(preview);
    auto list=root->objectMember("DynamicList",{}).object,combo=root->objectMember("DynamicCombo",{}).object;
    assert(list->member("ListCount",{}).asNumber()==2);
    assert(list->member("ItemData",{VbaValue::integer(0)}).asNumber()==100);
    assert(list->member("Column",{VbaValue::integer(1),VbaValue::integer(0)}).asText()=="value1:0");
    auto* listWidget=preview.findChild<QTreeView*>("access-control-DynamicList");assert(listWidget&&listWidget->isColumnHidden(0)&&!listWidget->isColumnHidden(1)&&listWidget->isColumnHidden(2));
    const auto exact=list->member("Column",{VbaValue::integer(2),VbaValue::integer(0)});assert(exact.kind==VbaValue::Kind::Currency&&exact.currencyUnits==9223372036854775806LL);
    assert(list->member("Column",{VbaValue::integer(2),VbaValue::integer(1)}).kind==VbaValue::Kind::Null);

    count("DynamicList",0,1);count("DynamicList",1,1);count("DynamicList",3,1);count("DynamicList",4,1);count("DynamicList",5,6);count("DynamicList",6,6);count("DynamicList",7,6);count("DynamicList",9,0);count("DynamicCombo",0,0);
    assert(combo->member("ListCount",{}).asNumber()==2&&combo->member("Column",{VbaValue::integer(1),VbaValue::integer(1)}).asText()=="value2:1");
    count("DynamicCombo",0,1);count("DynamicCombo",9,0);
    list->member("Requery",{});assert(list->member("Column",{VbaValue::integer(1),VbaValue::integer(0)}).asText()=="value3:0");
    count("DynamicList",0,2);count("DynamicList",9,1);
    auto failure=root->objectMember("FailureCombo",{}).object;int number=0;
    try{failure->member("ListCount",{});}catch(const VbaRuntimeError& error){number=error.number;}assert(number==5);count("fail",9,1);
    auto recursive=root->objectMember("RecursiveCombo",{}).object;number=0;
    try{recursive->member("ListCount",{});}catch(const VbaRuntimeError& error){number=error.number;}assert(number==3251);count("recursive",9,1);
    preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();auto* comboWidget=preview.findChild<QComboBox*>("access-control-DynamicCombo");assert(comboWidget);
    combo->member("Dropdown",{});QApplication::processEvents();auto* view=qobject_cast<QTreeView*>(comboWidget->view());assert(view&&view->isVisible());
    QTest::qWait(QApplication::doubleClickInterval()+20);QTest::mouseClick(view->viewport(),Qt::LeftButton,Qt::NoModifier,view->visualRect(view->model()->index(1,1)).center());QApplication::processEvents();
    assert(combo->member("Value",{}).asNumber()==101&&preview.hasUnsavedChanges());root->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT choice FROM callback_records WHERE id=1")&&sql.next()&&sql.value(0).toInt()==101);sql.finish();
    // A real selected caption differs from its stored numeric key. Requery
    // must keep the actual key, not try to convert that caption to a number.
    combo->member("Requery",{});
    assert(combo->member("Value",{}).asNumber()==101&&!preview.hasUnsavedChanges());
    count("DynamicCombo",0,2);count("DynamicCombo",9,1);
    root->assign("Tag",VbaValue::string("fail-refresh"));number=0;
    try{list->member("Requery",{});}catch(const VbaRuntimeError& error){number=error.number;}
    assert(number==5&&listWidget->model()->rowCount()==0&&!preview.hasUnsavedChanges());
    count("DynamicList",9,3);number=0;
    try{combo->member("Requery",{});}catch(const VbaRuntimeError& error){number=error.number;}
    assert(number==5&&comboWidget->count()==0&&combo->member("Value",{}).asNumber()==101&&!preview.hasUnsavedChanges());
    count("DynamicCombo",9,3);
    root->assign("Tag",VbaValue::string("release"));
    list->member("Requery",{});combo->member("Requery",{});
    assert(list->member("ListCount",{}).asNumber()==2&&combo->member("Value",{}).asNumber()==101&&!preview.hasUnsavedChanges());
    auto moving=root->objectMember("MovingCombo",{}).object;number=0;
    try{moving->member("ListCount",{});}catch(const VbaRuntimeError& error){number=error.number;}
    assert(number==3420);count("moving",9,1);
    assert(root->member("CurrentRecord",{}).asNumber()==2);
    assert(sql.exec("SELECT choice FROM callback_records WHERE id=2")&&sql.next()&&sql.value(0).toInt()==200);sql.finish();
    root->assign("Tag",VbaValue::string("hold"));assert(!preview.close());count("DynamicList",9,3);count("DynamicCombo",9,3);
    root->assign("Tag",VbaValue::string("release"));assert(!preview.hasUnsavedChanges()&&preview.close());
    count("DynamicList",9,4);count("DynamicCombo",9,4);count("fail",9,1);count("recursive",9,1);
    assert(sql.exec("DELETE FROM main._la_objects WHERE kind='module' AND name='CustomListFixture'"));sql.finish();
}

void testCurrencyRowSources(QSqlDatabase db) {
    using namespace linaccess;
    constexpr qint64 high=9223372036854775806LL;
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE [cash rates](amount CURRENCY_TICKS,label TEXT)"));
    assert(query.exec("INSERT INTO [cash rates] VALUES(9223372036854775806,'high'),(1,'low'),(NULL,'none')"));
    assert(query.exec("CREATE TABLE payments(id INTEGER PRIMARY KEY,amount CURRENCY_TICKS)"));
    assert(query.exec("INSERT INTO payments VALUES(1,9223372036854775806)"));
    assert(query.exec("CREATE VIEW cash_view AS SELECT amount,label FROM [cash rates] ORDER BY rowid"));
    query.finish();
    makeDaoDatabase(db)->member("CreateQueryDef",{VbaValue::string("cash_query"),
        VbaValue::string("SELECT amount FROM [cash rates] WHERE label='high'")});
    const auto exact=[](const VbaValue& value,qint64 expected) {
        assert(value.kind==VbaValue::Kind::Currency && value.currencyUnits==expected);
    };

    for(bool combo:{true,false}) {
        QByteArray layout=R"FORM(Begin Form
RecordSource ="cash_query"
Begin Section
Begin TextBox
Name ="balance"
ControlSource ="amount"
End
Begin ComboBox
Name ="pick"
RowSource ="cash rates"
ColumnCount =2
ColumnWidths ="2000;1000"
Top =400
Width =3200
Height =600
End
End
End
)FORM";
        if(!combo) layout.replace("Begin ComboBox","Begin ListBox");
        const QByteArray recordsetCode=R"VBA(Sub InspectChoices()
Dim rows As DAO.Recordset
Set rows=Me.pick.Recordset
If rows.RecordCount<>3 Then Err.Raise 5
If rows.Fields("amount").Type<>dbCurrency Then Err.Raise 13
If rows.Updatable Then Err.Raise 5
If VarType(Me.pick.ListCount)<>vbLong Then Err.Raise 13
If VarType(Me.pick.ListIndex)<>vbLong Then Err.Raise 13
If VarType(Me.pick.BoundColumn)<>vbLong Then Err.Raise 13
If VarType(Me.pick.ColumnCount)<>vbInteger Then Err.Raise 13
rows.Close
End Sub
)VBA";
        const auto typeProbe=combo ? QByteArray("Public Sub CheckListType()\nIf VarType(Me.pick.ListRows)<>vbInteger Then Err.Raise 13\nEnd Sub") :
            QByteArray("Public Sub CheckListType()\nIf VarType(Me.pick.MultiSelect)<>vbByte Then Err.Raise 13\nEnd Sub");
        AccessFormPreview preview("exact choices",layout,recordsetCode+"\n"+typeProbe,db);
        assert(preview.hasDataSource());
        auto form=makePreviewFormObject(preview);
        auto pick=form->member("Controls",{VbaValue::string("pick")}).object;
        exact(form->item("balance"),high);
        form->member("Requery",{});
        exact(form->item("balance"),high);
        assert(pick->member("ListCount",{}).asNumber()==3);
        auto* model=combo ? preview.findChild<QComboBox*>("access-control-pick")->model()
                          : preview.findChild<QTreeView*>("access-control-pick")->model();
        assert(model->index(0,0).data().toString()=="922337203685477.5806");
        const auto first=VbaValue::numeric(0),second=VbaValue::numeric(1);
        std::vector<VbaValue> noArguments;
        assert(preview.executeProcedure("InspectChoices",noArguments).status==VbaExecutionStatus::Completed);
        // All underlying projection columns remain present even if the
        // control displays only one. Read exact typed loaded rows, not display
        // strings or a newly executed query.
        pick->assign("ColumnCount",VbaValue::integer(1));
        auto snapshot=pick->member("Recordset",{}).object;
        assert(snapshot->member("RecordCount",{}).asNumber()==3&&!snapshot->member("Updatable",{}).truthy());
        auto amount=snapshot->member("Fields",{VbaValue::string("amount")}).object;
        auto label=snapshot->member("Fields",{VbaValue::string("label")}).object;
        assert(amount->member("Type",{}).asNumber()==5);snapshot->member("MoveFirst",{});
        exact(amount->member("Value",{}),high);assert(label->member("Value",{}).asText()=="high");
        snapshot->member("MoveNext",{});exact(amount->member("Value",{}),1);assert(label->member("Value",{}).asText()=="low");
        bool readonly=false;try{snapshot->member("Edit",{});}catch(const std::exception&){readonly=true;}assert(readonly);
        assert(query.exec("UPDATE [cash rates] SET label='changed' WHERE label='low'"));query.finish();
        auto cached=pick->member("Recordset",{}).object;cached->member("MoveFirst",{});cached->member("MoveNext",{});
        assert(cached->member("Fields",{VbaValue::string("label")}).object->member("Value",{}).asText()=="low");
        pick->member("Requery",{});
        auto refreshed=pick->member("Recordset",{}).object;refreshed->member("MoveFirst",{});refreshed->member("MoveNext",{});
        assert(refreshed->member("Fields",{VbaValue::string("label")}).object->member("Value",{}).asText()=="changed");
        assert(label->member("Value",{}).asText()=="low");snapshot->member("MoveNext",{});assert(amount->member("Value",{}).kind==VbaValue::Kind::Null);
        int assignment=0;try{pick->assign("Recordset",VbaValue::reference(refreshed));}catch(const VbaRuntimeError& error){assignment=error.number;}assert(assignment==3251);
        assert(query.exec("UPDATE [cash rates] SET label='low' WHERE label='changed'"));query.finish();
        pick->assign("ColumnCount",VbaValue::integer(2));
        pick->assign("RowSource",VbaValue::string("SELECT amount,label FROM [cash rates] WHERE 0"));
        auto emptyRows=pick->member("Recordset",{}).object;
        assert(emptyRows->member("RecordCount",{}).asNumber()==0&&emptyRows->member("BOF",{}).truthy()&&emptyRows->member("EOF",{}).truthy());
        assert(emptyRows->member("Fields",{VbaValue::string("amount")}).object->member("Type",{}).asNumber()==5);
        pick->assign("RowSource",VbaValue::string("cash rates"));
        exact(pick->member("Column",{first,first}),high);
        exact(pick->member("ItemData",{first}),high);
        assert(pick->member("ItemData",{VbaValue::numeric(2)}).kind==VbaValue::Kind::Null);
        pick->assign("Value",VbaValue::currency(high));
        exact(pick->member("Value",{}),high);
        pick->member("Requery",{});
        exact(pick->member("Column",{first}),high);
        exact(pick->member("Value",{}),high);
        pick->assign("RowSource",VbaValue::string("cash_view"));
        exact(pick->member("Column",{first}),high);
        pick->assign("RowSource",VbaValue::string("SELECT label,amount FROM [cash rates] ORDER BY label"));
        exact(pick->member("Column",{second,first}),high);
        pick->assign("BoundColumn",VbaValue::numeric(2));
        if(combo) pick->assign("Value",VbaValue::currency(1));
        else pick->assignIndexedMember("Selected",{second},VbaValue::logical(true));
        exact(pick->member("Value",{}),1);
        exact(pick->member("ItemData",{second}),1);
        assert(!preview.hasUnsavedChanges() && preview.close());

        layout.replace("RecordSource =\"cash_query\"","RecordSource =\"payments\"");
        layout.replace("Name =\"pick\"","Name =\"pick\"\nControlSource =\"amount\"");
        assert(query.exec("UPDATE payments SET amount=9223372036854775806"));
        query.finish();
        AccessFormPreview bound("bound exact choices",layout,{},db);
        auto boundForm=makePreviewFormObject(bound);
        auto boundPick=boundForm->member("Controls",{VbaValue::string("pick")}).object;
        exact(boundPick->member("Value",{}),high);
        boundPick->member("Requery",{});
        exact(boundPick->member("Column",{first}),high);
        boundPick->assign("Value",VbaValue::currency(1));
        exact(boundForm->item("balance"),1);
        boundForm->assign("Dirty",VbaValue::logical(false));
        assert(query.exec("SELECT amount FROM payments") && query.next() && query.value(0).toLongLong()==1);
        query.finish();
        assert(bound.close());
    }
}
}

void testRowSourceTypes() {
    using namespace linaccess;
    const auto parsed=parseAccessValueList(QString::fromUtf8(R"LIST(1;"alpha;beta";2;"say ""hi""";3;"Grüße")LIST"),2);
    assert(parsed.rows.size()==3 && parsed.rows[0][0].toString()=="1" && parsed.rows[0][1].toString()=="alpha;beta");
    assert(parsed.rows[1][1].toString()=="say \"hi\"" && parsed.rows[2][1].toString()==QString::fromUtf8("Grüße"));
    const auto blanks=parseAccessValueList(";\"\";last",2);
    assert(blanks.rows.size()==2 && blanks.rows[0][0].isNull() && !blanks.rows[0][1].isNull()
        && blanks.rows[0][1].toString().isEmpty() && blanks.rows[1][1].isNull());
    assert(parseAccessValueList("",2).rows.isEmpty());
    auto db=QSqlDatabase::addDatabase("QSQLITE","row-source-types"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery query(db); assert(query.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,choice INTEGER)"));
    assert(query.exec("INSERT INTO records VALUES(1,1),(2,2)"));
    const QByteArray layout=R"FORM(Begin Form
RecordSource ="records"
Begin Section
Begin ComboBox
Name ="pick"
ControlSource ="choice"
RowSourceType ="Wertliste"
RowSource ="1;first;2;second"
ColumnCount =2
ColumnWidths ="0;1440"
Width =3000
Height =300
End
End
End
)FORM";
    testComboActivation(db,layout);
    testListDoubleClick(db);
    AccessFormPreview form("value list",layout,{},db); form.show(); form.activateWindow(); QApplication::processEvents();
    auto root=makePreviewFormObject(form); auto control=root->member("Controls",{VbaValue::string("pick")}).object;
    auto* combo=form.findChild<QComboBox*>("access-control-pick"); assert(combo); combo->setFocus();
    assert(!combo->property("la_rows_loaded").toBool());
    assert(control->member("ListCount",{}).asNumber()==2);
    assert(combo->property("la_rows_loaded").toBool() && !combo->view()->isVisible());
    assert(control->member("Value",{}).asNumber()==1 && !root->member("Dirty",{}).truthy());
    QTest::keyClick(combo,Qt::Key_Down,Qt::AltModifier); QApplication::processEvents();
    auto* view=qobject_cast<QTreeView*>(combo->view()); assert(view && view->isVisible() && combo->count()==2 && combo->currentText()=="first");
    QTest::qWait(QApplication::doubleClickInterval()+20);
    const auto point=view->visualRect(combo->model()->index(1,1)).center();
    QTest::mouseMove(view->viewport(),point); QTest::mouseClick(view->viewport(),Qt::LeftButton,Qt::NoModifier,point); QApplication::processEvents();
    assert(control->member("Value",{}).asNumber()==2 && combo->currentText()=="second");
    assert(control->member("ListCount",{}).asNumber()==2 && root->member("Dirty",{}).truthy());
    root->assign("Dirty",VbaValue::logical(false));
    assert(query.exec("SELECT choice FROM records WHERE id=1") && query.next() && query.value(0).toInt()==2); query.finish();
    control->assign("RowSourceType",VbaValue::string("Value List"));
    control->assign("RowSource",VbaValue::string(R"LIST(1;"alpha;beta";2;"say ""hi""")LIST"));
    assert(combo->count()==2 && combo->currentText()=="say \"hi\"" && control->member("Value",{}).asNumber()==2);
    assert(control->member("Column",{VbaValue::numeric(1),VbaValue::numeric(0)}).asText()=="alpha;beta");
    control->member("AddItem",{VbaValue::string("3;third")});
    assert(combo->count()==3 && combo->currentText()=="say \"hi\"" && !root->member("Dirty",{}).truthy());
    control->member("AddItem",{VbaValue::string("4;\"four;quoted\""),VbaValue::numeric(0)});
    assert(combo->count()==4 && control->member("Column",{VbaValue::numeric(1),VbaValue::numeric(0)}).asText()=="four;quoted");
    assert(control->member("Value",{}).asNumber()==2 && !root->member("Dirty",{}).truthy());
    control->member("RemoveItem",{VbaValue::numeric(0)});
    control->member("RemoveItem",{VbaValue::numeric(2)});
    assert(combo->count()==2 && combo->currentText()=="say \"hi\"" && control->member("Value",{}).asNumber()==2);
    QPointer<QAbstractItemModel> before=combo->model(); const auto source=control->member("RowSource",{}).asText();
    int number=0; try { control->assign("RowSource",VbaValue::string("\"unterminated")); }
    catch (const VbaRuntimeError& failure) { number=failure.number; }
    assert(number==5 && combo->model()==before && combo->currentText()=="say \"hi\"" && control->member("RowSource",{}).asText()==source);
    control->assign("ColumnCount",VbaValue::numeric(1));
    number=0; try { control->assign("RowSource",VbaValue::string(QStringList(10001,"entry").join(';').toStdString())); }
    catch (const VbaRuntimeError& failure) { number=failure.number; }
    assert(number==3035 && combo->count()==4 && control->member("RowSource",{}).asText()==source);
    control->assign("ColumnCount",VbaValue::numeric(2)); assert(combo->count()==2 && form.close());

    auto listLayout=layout; listLayout.replace("Begin ComboBox","Begin ListBox");
    listLayout.replace("RecordSource =\"records\"",""); listLayout.replace("ControlSource =\"choice\"","");
    const QByteArray mutationCode=R"VBA(Sub MutateRows()
Me!pick.AddItem Index:=2, Item:="3;third"
Me!pick.RemoveItem Index:=1
End Sub
)VBA";
    AccessFormPreview listForm("mutable value list",listLayout,mutationCode,db); listForm.show(); QApplication::processEvents();
    auto listRoot=makePreviewFormObject(listForm);
    auto listControl=listRoot->member("Controls",{VbaValue::string("pick")}).object;
    std::vector<VbaValue> mutationArguments;
    assert(listForm.executeProcedure("MutateRows",mutationArguments).status==VbaExecutionStatus::Completed);
    assert(listControl->member("ListCount",{}).asNumber()==2);
    assert(listControl->member("Column",{VbaValue::numeric(1),VbaValue::numeric(1)}).asText()=="third");
    assert(!listRoot->member("Dirty",{}).truthy() && listForm.close());

    const auto dangerous=compileAccessQuery("SELECT IIf(True,7,abs(-9223372036854775808)) AS [danger],id AS [identifier] FROM records");
    assert(accessQueryColumns(db,dangerous)==QStringList({"danger","identifier"}));
    number=0; try { (void)executeAccessQueryPlan(db,dangerous,{}); }
    catch (const VbaRuntimeError& failure) { number=failure.number; }
    assert(number!=0); // Describing the query above must not evaluate its expressions.
    const auto parameters=compileAccessQuery("PARAMETERS [p] Long; SELECT [p] AS [argument],id AS [identifier] FROM records");
    assert(accessQueryColumns(db,parameters)==QStringList({"argument","identifier"}));
    assert(accessQueryColumns(db,compileAccessQuery("SELECT TOP 2 id+0 AS [computed] FROM records ORDER BY id"))==QStringList({"computed"}));
    number=0; try { (void)accessQueryColumns(db,compileAccessQuery("SELECT [absent_field] FROM records")); }
    catch (const VbaRuntimeError& failure) { number=failure.number; }
    assert(number!=0);
    auto fieldsLayout=layout; fieldsLayout.replace("RecordSource =\"records\"",""); fieldsLayout.replace("ControlSource =\"choice\"","");
    fieldsLayout.replace("RowSourceType =\"Wertliste\"","RowSourceType =\"Field List\"");
    fieldsLayout.replace("RowSource =\"1;first;2;second\"","RowSource =\"records\"");
    fieldsLayout.replace("ColumnCount =2","ColumnCount =1"); fieldsLayout.replace("ColumnWidths =\"0;1440\"","ColumnWidths =\"1440\"");
    AccessFormPreview fields("field list",fieldsLayout,{},db); fields.show(); fields.activateWindow(); QApplication::processEvents();
    auto fieldControl=makePreviewFormObject(fields)->member("Controls",{VbaValue::string("pick")}).object;
    fieldControl->member("Dropdown",{}); QApplication::processEvents();
    auto* picker=fields.findChild<QComboBox*>("access-control-pick"); assert(picker && picker->count()==2);
    assert(picker->model()->index(0,0).data().toString()=="id" && picker->model()->index(1,0).data().toString()=="choice"); picker->hidePopup();
    fieldControl->assign("RowSource",VbaValue::string("SELECT IIf(True,7,abs(-9223372036854775808)) AS [danger],id AS [identifier] FROM records"));
    assert(picker->count()==2 && picker->model()->index(0,0).data().toString()=="danger" && picker->model()->index(1,0).data().toString()=="identifier");
    fieldControl->assign("RowSourceType",VbaValue::string("Feldliste"));
    assert(picker->count()==2 && fields.close());

    assert(query.exec("CREATE TABLE choices(id INTEGER,name TEXT)"));
    assert(query.exec("INSERT INTO choices VALUES(1,'first'),(2,'second'),(3,NULL)"));
    assert(query.exec("CREATE TABLE counts(value INTEGER)"));
    auto tableLayout=layout;
    tableLayout.replace("RowSourceType =\"Wertliste\"","RowSourceType =\"Table/Query\"");
    tableLayout.replace("RowSource =\"1;first;2;second\"","RowSource =\"choices\"");
    const QByteArray countCode=R"VBA(Sub CountRows()
CurrentDb.Execute "INSERT INTO counts VALUES(" & Me.pick.ListCount & ")"
End Sub
)VBA";
    AccessFormPreview counted("counted combo",tableLayout,countCode,db);
    auto countedRoot=makePreviewFormObject(counted);
    auto countedControl=countedRoot->member("Controls",{VbaValue::string("pick")}).object;
    std::vector<VbaValue> arguments;
    assert(counted.executeProcedure("CountRows",arguments).status==VbaExecutionStatus::Completed);
    assert(query.exec("SELECT value FROM counts") && query.next() && query.value(0).toInt()==3 && !query.next()); query.finish();
    assert(!countedRoot->member("Dirty",{}).truthy() && countedControl->member("Value",{}).asNumber()==2);
    assert(query.exec("INSERT INTO choices VALUES(4,'fourth')"));
    assert(countedControl->member("ListCount",{}).asNumber()==3); // Loaded model until explicit Requery.
    countedControl->member("Requery",{});
    assert(countedControl->member("ListCount",{}).asNumber()==4);
    number=0; try { countedControl->member("ListCount",{VbaValue::numeric(0)}); }
    catch (const VbaRuntimeError& failure) { number=failure.number; } assert(number==450);
    number=0; try { countedControl->assign("ListCount",VbaValue::numeric(99)); }
    catch (const VbaRuntimeError& failure) { number=failure.number; } assert(number==438);
    countedControl->assign("RowSource",VbaValue::string(""));
    assert(countedControl->member("ListCount",{}).asNumber()==0 && counted.close());
    for(const auto* kind:{"ComboBox","ListBox"}){
        // Build the quoted Value List through the native property setter;
        // the actual VBA text selector is not a numeric index.
        const auto source=QByteArray("Begin Form\nBegin Section\nBegin ")+kind+
            "\nName =\"pick\"\nColumnCount =1\nColumnHeads =-1\nRowSourceType =\"Value List\"\nWidth =3000\nHeight =900\nEnd\nEnd\nEnd";
        AccessFormPreview controlForm(QString("text removal ")+kind,source,
            "Public Sub RemoveText()\nMe.pick.RemoveItem Index:=\"1\"\nEnd Sub",db);
        auto pick=makePreviewFormObject(controlForm)->member("Controls",{VbaValue::string("pick")}).object;
        pick->assign("RowSource",VbaValue::string("Title;zero;one;1;\"quoted;label\""));
        std::vector<VbaValue> args;assert(controlForm.executeProcedure("RemoveText",args).status==VbaExecutionStatus::Completed);
        assert(pick->member("ListCount",{}).asNumber()==4);
        assert(pick->member("ItemData",{VbaValue::integer(1)}).asText()=="one"&&pick->member("ItemData",{VbaValue::integer(2)}).asText()=="quoted;label");
        pick->member("RemoveItem",{VbaValue::integer(1)});
        assert(pick->member("ItemData",{VbaValue::integer(1)}).asText()=="quoted;label");
        pick->member("RemoveItem",{VbaValue::string("quoted;label")});
        assert(pick->member("ListCount",{}).asNumber()==2&&pick->member("ItemData",{VbaValue::integer(0)}).asText()=="zero");
        const auto reject=[&](const std::string& value,int expected){
            const auto prior=pick->member("RowSource",{}).asText();int code=0;
            try{pick->member("RemoveItem",{VbaValue::string(value)});}catch(const VbaRuntimeError& failure){code=failure.number;}
            assert(code==expected&&pick->member("RowSource",{}).asText()==prior);
        };
        reject("Title",5);reject("missing",5);reject("ZERO",3251);
        pick->assign("RowSource",VbaValue::string("Title;alpha;Alpha;other"));reject("alpha",3251);
        int recordsetError=0;try{pick->member("Recordset",{});}catch(const VbaRuntimeError& failure){recordsetError=failure.number;}assert(recordsetError==3251);
        assert(!controlForm.hasUnsavedChanges()&&controlForm.close());
    }
    for(int mode:{0,1,2,3}) {
        // Same bound key in two different rows: selection identity must be
        // remapped by the known insertion/deletion ordinal, not by value.
        const auto kind=mode==0?QByteArray("ComboBox"):QByteArray("ListBox");
        const auto source=QByteArray("Begin Form\nBegin Section\nBegin ")+kind+
            "\nName =\"pick\"\nColumnCount =2\nBoundColumn =1\nColumnWidths =\"0;2000\"\nRowSourceType =\"Value List\"\n"+
            (mode==1||mode==2?QByteArray("MultiSelect =")+QByteArray::number(mode)+"\n":QByteArray{})+
            "Width =3000\nHeight =900\nEnd\nEnd\nEnd";
        const QByteArray code=R"VBA(Sub ShiftRows()
Me.pick.AddItem Item:="new;inserted;ignored;also ignored", Index:=1
Me.pick.RemoveItem Index:=2
Me.pick.AddItem "tail"
End Sub
)VBA";
        AccessFormPreview controlForm(QString("selected mutation %1").arg(mode),source,code,db);controlForm.show();QApplication::processEvents();
        auto root=makePreviewFormObject(controlForm);auto pick=root->member("Controls",{VbaValue::string("pick")}).object;
        pick->assign("RowSource",VbaValue::string("same;first;middle;remove;same;second;last;end"));
        auto* combo=controlForm.findChild<QComboBox*>("access-control-pick");
        auto* list=dynamic_cast<AccessListBox*>(controlForm.findChild<QTreeView*>("access-control-pick"));
        if(mode==0){
            assert(combo);combo->setCurrentIndex(2);assert(combo->currentText()=="second");
        }else{
            assert(list);if(mode!=3)pick->assignIndexedMember("Selected",{VbaValue::integer(0)},VbaValue::logical(true));
            pick->assignIndexedMember("Selected",{VbaValue::integer(2)},VbaValue::logical(true));
            assert(list->selectedRows()==(mode==3?QVector<int>{2}:QVector<int>{0,2}));
        }
        std::vector<VbaValue> args;assert(controlForm.executeProcedure("ShiftRows",args).status==VbaExecutionStatus::Completed);
        assert(pick->member("ListCount",{}).asNumber()==5);
        assert(pick->member("Column",{VbaValue::integer(1),VbaValue::integer(1)}).asText()=="inserted");
        assert(pick->member("Column",{VbaValue::integer(1),VbaValue::integer(2)}).asText()=="second");
        assert(pick->member("Column",{VbaValue::integer(0),VbaValue::integer(4)}).asText()=="tail");
        assert(pick->member("Column",{VbaValue::integer(1),VbaValue::integer(4)}).kind==VbaValue::Kind::Null);
        if(mode==0)assert(combo->currentIndex()==2&&combo->currentText()=="second"&&pick->member("Value",{}).asText()=="same");
        else if(mode==3)assert(list->selectedRows()==QVector<int>{2}&&list->currentIndex().row()==2&&pick->member("Value",{}).asText()=="same");
        else assert(list->selectedRows()==QVector<int>({0,2})&&pick->member("ItemsSelected",{}).object->member("Count",{}).asNumber()==2);
        // Insert before every selected row, remove an unselected duplicate
        // or other row, and then refuse removal of the actual selected row.
        pick->member("AddItem",{VbaValue::string("prefix;first"),VbaValue::integer(0)});
        if(mode==0)assert(combo->currentIndex()==3&&combo->currentText()=="second");
        else assert(list->selectedRows()==(mode==3?QVector<int>{3}:QVector<int>{1,3}));
        const auto before=pick->member("RowSource",{}).asText();
        QPointer<QAbstractItemModel> previous=combo?combo->model():list->model();
        int problem=0;try{pick->member("RemoveItem",{VbaValue::integer(3)});}catch(const VbaRuntimeError& error){problem=error.number;}
        assert(problem==3251&&pick->member("RowSource",{}).asText()==before&&previous==(combo?combo->model():list->model()));
        if(mode==0)assert(combo->currentIndex()==3&&combo->currentText()=="second");
        else assert(list->selectedRows()==(mode==3?QVector<int>{3}:QVector<int>{1,3}));
        assert(!root->member("Dirty",{}).truthy()&&controlForm.close());
    }
    // Query-backed ListBox can represent a genuinely large result while
    // refusing either bounded resource limit before changing its live model.
    assert(query.exec("CREATE TABLE large_list_source(id INTEGER PRIMARY KEY,label TEXT)"));
    assert(query.exec("WITH RECURSIVE seq(id) AS (VALUES(1) UNION ALL SELECT id+1 FROM seq WHERE id<65535) INSERT INTO large_list_source SELECT id,'item' FROM seq"));query.finish();
    const QByteArray largeSource=R"FORM(Begin Form
Begin Section
Begin ListBox
Name ="large"
RowSourceType ="Table/Query"
RowSource ="SELECT id,label FROM large_list_source WHERE id<=15000 ORDER BY id"
ColumnCount =2
ColumnHeads =-1
Width =3000
Height =900
End
End
End
)FORM";
    AccessFormPreview large("large bounded ListBox",largeSource,{},db);
    auto largeControl=makePreviewFormObject(large)->objectMember("large",{}).object;
    auto* largeView=large.findChild<QTreeView*>("access-control-large");assert(largeView);
    assert(largeControl->member("ListCount",{}).asNumber()==15001&&largeView->model()->rowCount()==15000);
    assert(largeControl->member("ItemData",{VbaValue::longInteger(14999)}).asNumber()==15000);
    QPointer<QAbstractItemModel> priorModel=largeView->model();
    const auto priorSource=largeControl->member("RowSource",{}).asText();
    number=0;try{largeControl->assign("RowSource",VbaValue::string("SELECT id,label FROM large_list_source ORDER BY id"));}catch(const VbaRuntimeError& error){number=error.number;}
    assert(number==3035&&priorModel&&largeView->model()==priorModel&&largeControl->member("RowSource",{}).asText()==priorSource);
    number=0;try{largeControl->assign("ColumnCount",VbaValue::longInteger(40));}catch(const VbaRuntimeError& error){number=error.number;}
    assert(number==3035&&largeView->model()==priorModel&&largeControl->member("ColumnCount",{}).asNumber()==2&&largeControl->member("ListCount",{}).asNumber()==15001&&!large.hasUnsavedChanges());
    const auto plan=compileAccessQuery(QString::fromStdString(priorSource).trimmed());
    const auto digest=QString::fromLatin1(QCryptographicHash::hash((plan.source.isEmpty()?plan.sql:plan.source).toUtf8(),QCryptographicHash::Sha256).toHex());
    const auto executions=[&]{int n=0;for(const auto& item:executionObservations(db)){const auto row=item.toObject();if(row["kind"]=="query"&&row["source_sha256"].toString()==digest&&row["status"]=="completed")++n;}return n;};
    const int beforePresentation=executions();assert(beforePresentation>0);
    // Changing presentation must not rerun this large query. A later
    // external source modification is observed only by explicit Requery.
    assert(query.exec("DELETE FROM large_list_source WHERE id=1"));query.finish();
    largeControl->assign("ColumnCount",VbaValue::longInteger(3));
    assert(largeView->model()==priorModel&&largeView->model()->columnCount()==3&&largeControl->member("ListCount",{}).asNumber()==15001&&largeControl->member("ItemData",{VbaValue::longInteger(0)}).asNumber()==1);
    assert(largeView->model()->index(0,1).data().toString()=="item"&&largeView->model()->index(0,2).data().toString().isEmpty());
    largeControl->assign("ColumnCount",VbaValue::longInteger(1));
    assert(largeView->model()==priorModel&&largeView->model()->columnCount()==1&&largeControl->member("ListCount",{}).asNumber()==15001);
    largeControl->assign("ColumnCount",VbaValue::longInteger(2));
    assert(largeView->model()==priorModel&&largeView->model()->index(0,1).data().toString()=="item");
    largeControl->assign("ColumnWidths",VbaValue::string("0;3cm"));
    assert(largeView->model()==priorModel&&largeView->isColumnHidden(0)&&!largeView->isColumnHidden(1)&&largeControl->member("ListCount",{}).asNumber()==15001);
    assert(largeControl->member("ItemData",{VbaValue::longInteger(0)}).asNumber()==1);
    number=0;try{largeControl->assign("ColumnWidths",VbaValue::string("invalid"));}catch(const VbaRuntimeError& error){number=error.number;}
    assert(number==5&&largeView->model()==priorModel&&largeControl->member("ColumnWidths",{}).asText()=="0;3cm"&&largeView->isColumnHidden(0));
    largeControl->assign("ColumnHeads",VbaValue::logical(false));
    assert(largeView->model()==priorModel&&largeView->isHeaderHidden()&&largeControl->member("ListCount",{}).asNumber()==15000&&executions()==beforePresentation);
    largeControl->assign("ColumnHeads",VbaValue::logical(true));
    assert(largeView->model()==priorModel&&!largeView->isHeaderHidden()&&largeControl->member("ListCount",{}).asNumber()==15001&&executions()==beforePresentation);
    largeControl->member("Requery",{});
    assert(largeControl->member("ListCount",{}).asNumber()==15000&&largeControl->member("ItemData",{VbaValue::longInteger(0)}).asNumber()==2&&executions()==beforePresentation+1);
    assert(large.close());
    const QByteArray protectedSelection=R"FORM(Begin Form
RecordSource ="records"
Begin Section
Begin ListBox
Name ="unboundPick"
RowSourceType ="Table/Query"
RowSource ="SELECT id,name FROM choices ORDER BY id"
ColumnCount =2
Width =3000
Height =900
End
Begin ListBox
Name ="boundPick"
ControlSource ="choice"
RowSourceType ="Table/Query"
RowSource ="SELECT id,name FROM choices ORDER BY id"
ColumnCount =2
Top =1000
Width =3000
Height =900
End
End
End
)FORM";
    AccessFormPreview selection("List selection identity",protectedSelection,{},db);
    selection.show();QApplication::setActiveWindow(&selection);QApplication::processEvents();
    auto selectionRoot=makePreviewFormObject(selection);
    auto unbound=selectionRoot->objectMember("unboundPick",{}).object,bound=selectionRoot->objectMember("boundPick",{}).object;
    auto* unboundView=selection.findChild<QTreeView*>("access-control-unboundPick");auto* boundView=selection.findChild<QTreeView*>("access-control-boundPick");assert(unboundView&&boundView);
    assert(unbound->member("ListCount",{}).asNumber()==4&&bound->member("Value",{}).asNumber()==2);
    QTest::mouseClick(unboundView->viewport(),Qt::LeftButton,Qt::NoModifier,unboundView->visualRect(unboundView->model()->index(1,0)).center());
    assert(unbound->member("Value",{}).asNumber()==2&&!selection.hasUnsavedChanges());
    const QPointer<QAbstractItemModel> unboundModel=unboundView->model(),boundModel=boundView->model();
    unbound->assign("ColumnCount",VbaValue::longInteger(3));unbound->assign("ColumnWidths",VbaValue::string("0;3cm;0"));
    bound->assign("ColumnCount",VbaValue::longInteger(3));bound->assign("ColumnWidths",VbaValue::string("0;3cm;0"));
    assert(unboundView->model()==unboundModel&&boundView->model()==boundModel&&unboundView->currentIndex().row()==1&&boundView->currentIndex().row()==1);
    assert(unbound->member("Value",{}).asNumber()==2&&bound->member("Value",{}).asNumber()==2&&!selection.hasUnsavedChanges());
    const auto excludes=VbaValue::string("SELECT id,name FROM choices WHERE id<>2 ORDER BY id");
    unbound->assign("RowSource",excludes);bound->assign("RowSource",excludes);
    assert(!unboundView->currentIndex().isValid()&&unbound->member("Value",{}).kind==VbaValue::Kind::Null);
    assert(!boundView->currentIndex().isValid()&&bound->member("Value",{}).asNumber()==2&&!selection.hasUnsavedChanges());
    unbound->assign("RowSource",VbaValue::string("SELECT id,name FROM choices ORDER BY id"));
    assert(unbound->member("Value",{}).kind==VbaValue::Kind::Null&&!unboundView->currentIndex().isValid()&&selection.close());
    assert(query.exec("SELECT choice FROM records WHERE id=1")&&query.next()&&query.value(0).toInt()==2);query.finish();
    testCurrencyRowSources(db);
    testCustomListCallbacks(db);
}
