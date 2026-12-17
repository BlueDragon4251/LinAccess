#include "access_form_preview.hpp"
#include "access_form_objects.hpp"
#include "access_value_list.hpp"
#include "dao_database.hpp"
#include <QApplication>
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
        AccessFormPreview preview("exact choices",layout,{},db);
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
    testCurrencyRowSources(db);
}
