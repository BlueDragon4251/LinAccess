#include "access_form_preview.hpp"
#include "access_form_objects.hpp"
#include "access_query.hpp"
#include "dao_database.hpp"
#include <QApplication>
#include <QLineEdit>
#include <QCheckBox>
#include <QComboBox>
#include <QSqlQuery>
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>

void testAllowFiltersPolicy() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-allow-filters");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);assert(query.exec("CREATE TABLE policy_rows(id INTEGER PRIMARY KEY, label TEXT)"));
    assert(query.exec("INSERT INTO policy_rows VALUES(1,'first'),(2,'second'),(3,'third')"));
    const QByteArray source=R"FORM(Begin Form
RecordSource ="policy_rows"
Filter ="id=2"
FilterOnLoad =-1
AllowFilters =0
Begin Section
Begin TextBox
Name ="label"
ControlSource ="label"
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub CodeFilter()
If Me.AllowFilters Then Err.Raise 5
DoCmd.ApplyFilter WhereCondition:="id=1"
If Not Me.FilterOn Then Err.Raise 5
End Sub
Sub EnableUserFilter()
Me.AllowFilters=True
End Sub
Sub DisableAndClear()
Me.AllowFilters=False
DoCmd.ShowAllRecords
End Sub
)VBA";
    AccessFormPreview form("Filter policy",source,code,db);
    auto object=makePreviewFormObject(form);
    auto* editor=form.findChild<QLineEdit*>("access-filter");
    auto* toggle=form.findChild<QCheckBox*>("access-filter-on");
    auto* rows=form.findChild<QComboBox*>("access-record-selector");
    assert(editor&&toggle&&rows&&rows->count()==2);
    assert(!object->member("AllowFilters",{}).truthy()&&!editor->isEnabled()&&!toggle->isEnabled());
    assert(object->member("FilterOn",{}).truthy()&&editor->text()=="id=2"&&object->item("label").asText()=="second");
    // Disabled UI cannot remove or change the current programmatic filter.
    toggle->click();editor->setText("id=3");assert(QMetaObject::invokeMethod(editor,"editingFinished",Qt::DirectConnection));
    assert(editor->text()=="id=2"&&toggle->isChecked()&&object->item("label").asText()=="second");
    std::vector<VbaValue> none;
    form.show();QApplication::processEvents();QApplication::setActiveWindow(&form);
    const auto codeFilter=form.executeProcedure("CodeFilter",none);
    if(codeFilter.status!=VbaExecutionStatus::Completed)qWarning("AllowFilters code filter error %d, line %d: %s",codeFilter.errorNumber,codeFilter.line,codeFilter.explanation.c_str());
    assert(codeFilter.status==VbaExecutionStatus::Completed);
    assert(editor->text()=="id=1"&&toggle->isChecked()&&!editor->isEnabled()&&object->item("label").asText()=="first");
    assert(form.executeProcedure("EnableUserFilter",none).status==VbaExecutionStatus::Completed);
    assert(object->member("AllowFilters",{}).truthy()&&editor->isEnabled()&&toggle->isEnabled());
    editor->setText("id=3");assert(QMetaObject::invokeMethod(editor,"editingFinished",Qt::DirectConnection));
    assert(object->item("label").asText()=="third");
    editor->setText("id=2");object->assign("AllowFilters",VbaValue::logical(false));
    assert(editor->text()=="id=3"&&!editor->isEnabled()&&object->item("label").asText()=="third");
    assert(form.executeProcedure("DisableAndClear",none).status==VbaExecutionStatus::Completed);
    assert(!object->member("FilterOn",{}).truthy()&&!toggle->isChecked()&&!toggle->isEnabled()&&rows->count()==4);
    int error=0;try{object->assign("AllowFilters",VbaValue{});}catch(const VbaRuntimeError& result){error=result.number;}
    assert(error==94&&!object->member("AllowFilters",{}).truthy());
    assert(query.exec("SELECT COUNT(*) FROM policy_rows")&&query.next()&&query.value(0).toInt()==3);query.finish();
    assert(form.close());
}

void testFilters() {
    testAllowFiltersPolicy();
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-filter-tests"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE items(id INTEGER PRIMARY KEY,amount REAL,label TEXT,stamp TEXT)"));
    assert(query.exec("INSERT INTO items VALUES(1,1.5,'first','2003-01-01 00:00:00'),(2,3.5,'second','2004-01-01 00:00:00'),(3,NULL,'nullable','2005-01-01 00:00:00')"));
    assert(query.exec("CREATE TABLE events(name TEXT)"));
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB)"));
    const QByteArray definition=R"FORM(Begin Form
RecordSource ="items"
OnCurrent ="[Event Procedure]"
BeforeUpdate ="[Event Procedure]"
Begin Section
Begin TextBox
Name ="amount"
ControlSource ="amount"
End
Begin TextBox
Name ="total"
ControlSource ="=Sum([amount])"
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub Apply(criteria As String)
Me.Filter=criteria
Me.FilterOn=True
End Sub
Sub Refresh()
Me.Requery
End Sub
Sub Clear()
Me.FilterOn=False
End Sub
Sub Form_Current()
CurrentDb.Execute "INSERT INTO events VALUES('current')"
End Sub
Sub Form_BeforeUpdate(Cancel As Integer)
If Me.Tag = "stay" Then
Cancel=1
End If
End Sub
)VBA";
    AccessFormPreview form("native filter",definition,code,db);
    auto object=makePreviewFormObject(form);
    auto* selector=form.findChild<QComboBox*>("access-record-selector");
    auto* editor=form.findChild<QLineEdit*>("access-filter");
    auto* toggle=form.findChild<QCheckBox*>("access-filter-on");
    assert(selector && editor && toggle && selector->count()==4);
    assert(object->member("AllowFilters",{}).truthy()&&editor->isEnabled()&&toggle->isEnabled());
    std::vector<linaccess::VbaValue> args{linaccess::VbaValue::string("[amount]>2")};
    assert(form.executeProcedure("Apply",args).status==linaccess::VbaExecutionStatus::Completed);
    assert(selector->count()==2 && object->member("FilterOn",{}).truthy());
    assert(object->member("Filter",{}).asText()=="[amount]>2");
    assert(object->item("amount").asNumber()==3.5 && object->item("total").asNumber()==3.5);
    assert(toggle->isChecked() && editor->text()=="[amount]>2");
    assert(query.exec("SELECT COUNT(*) FROM events") && query.next() && query.value(0).toInt()==2); query.finish();
    assert(query.exec("UPDATE items SET amount=3.75 WHERE id=2")); query.finish();
    std::vector<linaccess::VbaValue> refreshArgs;
    assert(form.executeProcedure("Refresh",refreshArgs).status==linaccess::VbaExecutionStatus::Completed);
    assert(object->item("amount").asNumber()==3.75 && object->item("total").asNumber()==3.75);
    assert(query.exec("SELECT COUNT(*) FROM events") && query.next() && query.value(0).toInt()==3); query.finish();

    args.front()=linaccess::VbaValue::string("[amount]>");
    const auto invalid=form.executeProcedure("Apply",args);
    assert(invalid.status==linaccess::VbaExecutionStatus::Error && invalid.errorNumber==3075);
    assert(selector->count()==2 && object->item("amount").asNumber()==3.75 && object->member("Filter",{}).asText()=="[amount]>2");
    std::vector<linaccess::VbaValue> none;
    assert(form.executeProcedure("Clear",none).status==linaccess::VbaExecutionStatus::Completed && selector->count()==4);
    assert(!object->member("FilterOn",{}).truthy());
    editor->setText("[stamp]>=#2004-01-01# AND [label] Like 's*'"); toggle->click();
    assert(toggle->isChecked() && selector->count()==2 && object->item("amount").asNumber()==3.75);
    object->assign("Tag",linaccess::VbaValue::string("stay"));
    object->member("Controls",{linaccess::VbaValue::string("amount")}).object->assign("Value",linaccess::VbaValue::numeric(4));
    const auto cancelled=form.executeProcedure("Clear",none);
    assert(cancelled.status==linaccess::VbaExecutionStatus::Error && cancelled.errorNumber==2501);
    assert(form.hasUnsavedChanges() && toggle->isChecked() && selector->count()==2);
    object->assign("Tag",linaccess::VbaValue::string(""));
    assert(form.executeProcedure("Clear",none).status==linaccess::VbaExecutionStatus::Completed && selector->count()==4);
    assert(query.exec("SELECT amount FROM items WHERE id=2") && query.next() && query.value(0).toDouble()==4); query.finish();
    assert(form.close());

    const auto saved=QByteArray("Filter =\"[id]=2\"\nFilterOnLoad =-1\n");
    auto savedDefinition=definition; savedDefinition.replace("RecordSource =\"items\"\n","RecordSource =\"items\"\n"+saved);
    AccessFormPreview savedForm("saved filter",savedDefinition,{},db);
    assert(savedForm.findChild<QComboBox*>("access-record-selector")->count()==2);
    assert(makePreviewFormObject(savedForm)->item("amount").asNumber()==4);
    assert(savedForm.close());
    auto emptySaved=savedDefinition; emptySaved.replace("[id]=2","");
    AccessFormPreview emptySavedForm("empty saved filter",emptySaved,{},db);
    assert(!makePreviewFormObject(emptySavedForm)->member("FilterOn",{}).truthy());
    assert(emptySavedForm.findChild<QComboBox*>("access-record-selector")->count()==4);
    assert(emptySavedForm.close());

    // Access 11 keeps saved Filter text inactive on a form unless an
    // actual opening event applies it. OrderByOn is independent.
    auto originalView=definition;originalView.replace("OnCurrent =\"[Event Procedure]\"\nBeforeUpdate =\"[Event Procedure]\"\n","");
    originalView.replace("RecordSource =\"items\"\n","RecordSource =\"items\"\nFilter =\"[id]=2\"\nOrderBy =\"id DESC\"\nOrderByOn =-1\n");
    {
        AccessFormPreview original("Access 2003 saved filter",originalView,{},db);
        auto root=makePreviewFormObject(original),rows=root->member("Recordset",{}).object;
        assert(original.hasDataSource()&&root->member("Filter",{}).asText()=="[id]=2"&&!root->member("FilterOn",{}).truthy()&&root->member("OrderByOn",{}).truthy());
        assert(rows->member("RecordCount",{}).asNumber()==3&&rows->item("id").asNumber()==3);assert(original.close());
    }
    auto onOpenView=originalView;onOpenView.replace("Begin Form\n","Begin Form\nOnOpen =\"[Event Procedure]\"\nOnLoad =\"[Event Procedure]\"\nOnCurrent =\"[Event Procedure]\"\n");
    {
        const QByteArray startup=R"VBA(Private Sub Form_Open(Cancel As Integer)
DoCmd.ApplyFilter WhereCondition:=Me.Filter
CurrentDb.Execute "INSERT INTO events VALUES('open_filter')"
End Sub
Private Sub Form_Load()
If Me.Recordset.RecordCount<>1 Then Err.Raise 5
CurrentDb.Execute "INSERT INTO events VALUES('load_filter')"
End Sub
Private Sub Form_Current()
If Me.Recordset!id<>2 Then Err.Raise 5
CurrentDb.Execute "INSERT INTO events VALUES('current_filter')"
End Sub
)VBA";
        AccessFormPreview original("Access 2003 OnOpen filter",onOpenView,startup,db);auto root=makePreviewFormObject(original),rows=root->member("Recordset",{}).object;
        assert(original.hasDataSource()&&root->member("FilterOn",{}).truthy()&&root->member("OrderByOn",{}).truthy()&&rows->member("RecordCount",{}).asNumber()==1&&rows->item("id").asNumber()==2);
        for(const auto* phase:{"OnOpen","OnLoad","OnCurrent"})assert(original.eventResult(phase)&&original.eventResult(phase)->status==linaccess::VbaExecutionStatus::Completed);
        assert(query.exec("SELECT name FROM events WHERE name IN ('open_filter','load_filter','current_filter') ORDER BY rowid")&&query.next()&&query.value(0).toString()=="open_filter"&&query.next()&&query.value(0).toString()=="load_filter"&&query.next()&&query.value(0).toString()=="current_filter"&&!query.next());query.finish();assert(original.close());
    }
    const auto storeQuery=[&](const QString& name,const QByteArray& source){query.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('query',?,?)");query.addBindValue(name);query.addBindValue(source);assert(query.exec());query.finish();};
    storeQuery("NamedImportedFilter","SELECT [items].* FROM [items] WHERE (([items].[id]) >= 2);");
    storeQuery("NamedPartial","SELECT id FROM items WHERE id=2");
    storeQuery("NamedOrder","SELECT * FROM items WHERE id>=2 ORDER BY id DESC");
    storeQuery("NamedAction","DELETE FROM items WHERE id=2");
    assert(query.exec("CREATE TABLE unrelated(id INTEGER PRIMARY KEY,amount REAL,label TEXT,stamp TEXT)"));query.finish();
    storeQuery("NamedOther","SELECT * FROM unrelated WHERE id=2");
    auto dao=linaccess::makeDaoDatabase(db);
    const auto nativeQuery=dao->member("CreateQueryDef",{linaccess::VbaValue::string("Named Native Filter"),linaccess::VbaValue::string("SELECT * FROM items WHERE stamp>=#1/1/2004# AND label <> 'first'")}).object;
    auto namedView=originalView;namedView.replace("Begin Form\n","Begin Form\nOnOpen =\"[Event Procedure]\"\nBeforeUpdate =\"[Event Procedure]\"\n");
    const QByteArray namedCode=R"VBA(Private Sub Form_Open(Cancel As Integer)
DoCmd.ApplyFilter FilterName:="NamedImportedFilter", WhereCondition:="id=2"
End Sub
Sub NamedOnly()
DoCmd.ApplyFilter "Named Native Filter"
End Sub
Sub NamedInvalid(q As String)
DoCmd.ApplyFilter FilterName:=q
End Sub
Private Sub Form_BeforeUpdate(Cancel As Integer)
If Me.Tag = "switch" Then CurrentDb.QueryDefs("Named Native Filter").SQL="SELECT * FROM items WHERE id=1"
End Sub
)VBA";
    {
        AccessFormPreview namedForm("Named Access filter",namedView,namedCode,db);namedForm.show();QApplication::processEvents();
        auto root=makePreviewFormObject(namedForm),rows=root->member("Recordset",{}).object;
        assert(namedForm.eventResult("OnOpen")&&namedForm.eventResult("OnOpen")->status==linaccess::VbaExecutionStatus::Completed&&namedForm.hasDataSource()&&rows->member("RecordCount",{}).asNumber()==1&&rows->item("id").asNumber()==2);
        auto commands=makePreviewApplicationObject(namedForm)->member("DoCmd",{}).object;
        std::vector<linaccess::VbaValue> noneArgs;
        assert(namedForm.executeProcedure("NamedOnly",noneArgs).status==linaccess::VbaExecutionStatus::Completed);
        assert(rows->member("RecordCount",{}).asNumber()==2&&root->member("OrderByOn",{}).truthy());rows->member("MoveFirst",{});assert(rows->item("id").asNumber()==3);
        commands->member("ApplyFilter",{linaccess::VbaValue::string("NamedImportedFilter"),linaccess::VbaValue::string("id=2")});assert(rows->member("RecordCount",{}).asNumber()==1&&rows->item("id").asNumber()==2);
        const auto retained=root->member("Filter",{}).asText();
        for(const auto* name:{"NamedPartial","NamedOrder","NamedAction","NamedOther","NoSuchFilter"}){
            std::vector<linaccess::VbaValue> badArgs{linaccess::VbaValue::string(name)};const auto result=namedForm.executeProcedure("NamedInvalid",badArgs);
            assert(result.status==linaccess::VbaExecutionStatus::Error&&root->member("Filter",{}).asText()==retained&&rows->member("RecordCount",{}).asNumber()==1&&rows->item("id").asNumber()==2);
        }
        // BeforeUpdate is a real callback that changes the saved filter
        // during the pending filter action. Never commit a stale selection.
        root->assign("Tag",linaccess::VbaValue::string("switch"));root->member("Controls",{linaccess::VbaValue::string("amount")}).object->assign("Value",linaccess::VbaValue::numeric(5));
        const auto result=namedForm.executeProcedure("NamedOnly",noneArgs);
        assert(result.status==linaccess::VbaExecutionStatus::Error&&result.errorNumber==3420&&root->member("Filter",{}).asText()==retained&&rows->member("RecordCount",{}).asNumber()==1&&rows->item("id").asNumber()==2);
        assert(query.exec("SELECT amount FROM items WHERE id=2")&&query.next()&&query.value(0).toDouble()==5);query.finish();
        nativeQuery->assign("SQL",linaccess::VbaValue::string("SELECT * FROM items WHERE stamp>=#1/1/2004# AND label <> 'first'"));
        root->assign("Tag",linaccess::VbaValue::string(""));assert(namedForm.executeProcedure("NamedOnly",noneArgs).status==linaccess::VbaExecutionStatus::Completed&&rows->member("RecordCount",{}).asNumber()==2);
        assert(namedForm.close());
        // Restore the original synthetic value required by later tests.
        assert(query.exec("UPDATE items SET amount=4 WHERE id=2"));query.finish();
    }

    auto queryDefinition=definition; queryDefinition.replace("RecordSource =\"items\"","RecordSource =\"SELECT id,amount,label,stamp FROM items\"");
    AccessFormPreview readonly("query filter",queryDefinition,code,db);
    args.front()=linaccess::VbaValue::string("[amount] Is Null");
    assert(readonly.executeProcedure("Apply",args).status==linaccess::VbaExecutionStatus::Completed);
    assert(readonly.findChild<QComboBox*>("access-record-selector")->count()==2);
    assert(readonly.findChild<QLineEdit*>("access-control-amount")->isReadOnly());
    assert(readonly.close());

    auto brokenDefinition=savedDefinition; brokenDefinition.replace("[id]=2","[id]>");
    AccessFormPreview broken("invalid saved filter",brokenDefinition,{},db);
    assert(!broken.hasDataSource());
    makePreviewFormObject(broken)->assign("FilterOn",linaccess::VbaValue::logical(false));
    assert(broken.hasDataSource() && broken.findChild<QComboBox*>("access-record-selector")->count()==4);
    assert(broken.close());

    const auto top=linaccess::compileAccessQuery("SELECT TOP 1 id,amount FROM items ORDER BY id DESC");
    const auto filtered=linaccess::filterAccessQueryPlan(db,top,"id<3");
    assert(linaccess::executeAccessQueryPlan(db,filtered,{}).rows.empty());
    auto inlinePercent=definition;inlinePercent.replace("RecordSource =\"items\"","RecordSource =\"SELECT TOP 50 PERCENT id,amount,label,stamp FROM items ORDER BY id DESC\"");
    AccessFormPreview percentForm("inline percent filter",inlinePercent,code,db);auto percentRoot=makePreviewFormObject(percentForm);assert(percentForm.hasDataSource()&&percentRoot->member("Recordset",{}).object->member("RecordCount",{}).asNumber()==2);
    args.front()=linaccess::VbaValue::string("[id]=1");assert(percentForm.executeProcedure("Apply",args).status==linaccess::VbaExecutionStatus::Completed&&percentRoot->member("Recordset",{}).object->member("RecordCount",{}).asNumber()==0);
    percentRoot->assign("FilterOn",linaccess::VbaValue::logical(false));percentRoot->assign("OrderBy",linaccess::VbaValue::string("id ASC"));percentRoot->assign("OrderByOn",linaccess::VbaValue::logical(true));auto percentRows=percentRoot->member("Recordset",{}).object;assert(percentRows->member("RecordCount",{}).asNumber()==2);auto percentClone=percentRows->member("Clone",{}).object;percentClone->member("MoveFirst",{});assert(percentClone->item("id").asNumber()==2);assert(percentForm.close());
    query.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('query','saved_top',?)");
    query.addBindValue(QByteArray("SELECT TOP 2 id,amount FROM items ORDER BY id DESC")); assert(query.exec()); query.finish();
    auto topDefinition=definition; topDefinition.replace("RecordSource =\"items\"","RecordSource =\"saved_top\"");
    AccessFormPreview savedTop("saved top filter",topDefinition,code,db);
    args.front()=linaccess::VbaValue::string("[id]=1");
    assert(savedTop.executeProcedure("Apply",args).status==linaccess::VbaExecutionStatus::Completed);
    assert(savedTop.hasDataSource() && savedTop.findChild<QComboBox*>("access-record-selector")->count()==1);
    assert(savedTop.close());

    const QByteArray unboundDefinition=R"FORM(Begin Form
OnCurrent ="[Event Procedure]"
Begin Section
End
End
)FORM";
    const QByteArray unboundCode=R"VBA(Sub Form_Current()
CurrentDb.Execute "INSERT INTO events VALUES('unbound_current')"
DoCmd.Requery
DoCmd.Requery
End Sub
)VBA";
    AccessFormPreview unbound("unbound requery",unboundDefinition,unboundCode,db);
    assert(query.exec("SELECT COUNT(*) FROM events WHERE name='unbound_current'") && query.next() && query.value(0).toInt()==1); query.finish();
    assert(unbound.eventResult("OnCurrent") && unbound.eventResult("OnCurrent")->status==linaccess::VbaExecutionStatus::Completed);
    assert(unbound.close());

}
