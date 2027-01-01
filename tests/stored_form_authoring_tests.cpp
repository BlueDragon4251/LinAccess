#include <QStandardItemModel>
#include <QContextMenuEvent>
#include <QMenu>
#include <QHeaderView>
#include <algorithm>
#include "native_project_gui_extensions.hpp"
#include "native_macro_storage.hpp"
#include "native_access_cursor.hpp"
#include <QStatusBar>
#include <QProgressBar>
#include "native_standard_module_host.hpp"
#include <QTextBrowser>
#include "native_schema_editor.hpp"
#include "native_macro.hpp"
#include "native_module_definition.hpp"
#include "vba_module_context.hpp"
#include "vba_calendar.hpp"
#include "native_stored_form.hpp"
#include "native_form_controls.hpp"
#include "native_access_warnings.hpp"
#include "native_document_catalog.hpp"
#include "native_stored_report.hpp"
#include <QDateTime>
#include <QLocale>
#include <QScopeGuard>
#include <bit>
#include <limits>
#include "native_relation_designer.hpp"
#include "native_datasheet_page_store.hpp"
#include <QInputDialog>
#include "mainwindow.hpp"
#include "access_form_preview.hpp"
#include "access_form_objects.hpp"
#include "access_table_view.hpp"
#include "native_query_view.hpp"
#include "access_query.hpp"
#include "native_datasheet_print.hpp"
#include "access_table_import.hpp"
#include "access_autonumber.hpp"
#include "dao_database.hpp"
#include "native_relation_designer.hpp"
#include "access_catalog.hpp"
#include <QProcess>
#include <QPrintDialog>
#include <QPrintPreviewWidget>
#include <QPrinter>
#include <QRegularExpression>
#include <QAction>
#include <QApplication>
#include <QCryptographicHash>
#include <QClipboard>
#include <QCheckBox>
#include <QFontDialog>
#include <QFontInfo>
#include <QFontDatabase>
#include <QColorDialog>
#include <QStyleOptionButton>
#include <QStyleOptionComboBox>
#include <QStyleOptionViewItem>
#include <QComboBox>
#include <QDialog>
#include <QDialogButtonBox>
#include <QDoubleSpinBox>
#include <QFileDialog>
#include <QFile>
#include <QFileInfo>
#include <QLineEdit>
#include <QListWidget>
#include <QListView>
#include <QSpinBox>
#include <QSettings>
#include "native_classic_style.hpp"
#include <QToolBar>
#include <QJsonArray>
#include <QJsonDocument>
#include <QLabel>
#include <QPlainTextEdit>
#include <QTableView>
#include <QTableWidget>
#include <QTabWidget>
#include <QTabBar>
#include <QContextMenuEvent>
#include <QInputDialog>
#include <QMessageBox>
#include <QMouseEvent>
#include <QPointer>
#include <QMenu>
#include <QPushButton>
#include <QSqlQuery>
#include <QSqlDriver>
#include <QLibrary>
#include <QSplitter>
#include <QStandardPaths>
#include <QTemporaryDir>
#include <QTest>
#include <QPrintPreviewWidget>
#include <QTimer>
#include <QDateTime>
#include <QTreeWidget>
#include <QTreeWidgetItemIterator>
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>
#include "native_combo_popup_test.hpp"
#include <cstdlib>
#include <iostream>

struct sqlite3;
struct sqlite3_context;
struct sqlite3_value;

namespace {
void disposeStoredFormEvents() {QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete);QApplication::processEvents();}
void exerciseFormResize(QSqlDatabase db) {
    using linaccess::VbaExecutionStatus;
    const QString module=R"VBA(
Private Sub Form_Open(Cancel As Integer)
    Me.Tag = "open"
    If Me.Name = "Cancelled Resize" Then Cancel = True
End Sub
Private Sub Form_Load()
    Me.Tag = Me.Tag & "|load"
End Sub
Private Sub Form_Resize()
    Me.Tag = Me.Tag & "|resize"
End Sub
Private Sub Form_Activate()
    Me.Tag = Me.Tag & "|activate"
End Sub
Private Sub Form_Current()
    Me.Tag = Me.Tag & "|current"
End Sub
Public Function ResizeExpression()
    Me.Tag = Me.Tag & "|expression"
End Function
)VBA";
    QJsonObject definition{{"table",""},{"fields",QJsonArray{}},{"vba",module}};
    const auto stored=linaccess::nativeStoredForm("Resize Lifecycle",definition,db);
    const auto parsed=linaccess::parseAccessFormLayout(QString::fromUtf8(stored.layout));
    assert(parsed.events.value("onresize")=="[Event Procedure]");

    AccessFormPreview form(stored.name,stored.layout,stored.code,db);
    const auto trace=[&] { return form.property("la_access_tag").toString(); };
    assert(trace()=="open|load|resize");
    const auto outcome=form.eventResult("OnResize");
    assert(outcome && outcome->status==VbaExecutionStatus::Completed);

    form.show();
    QApplication::setActiveWindow(&form);
    QApplication::processEvents();
    assert(trace()=="open|load|resize|activate|current");
    form.resize(form.size()+QSize(24,16));
    QApplication::processEvents();
    assert(trace()=="open|load|resize|activate|current|resize");
    form.resize(form.size());
    form.move(form.pos()+QPoint(8,8));
    QApplication::processEvents();
    assert(trace()=="open|load|resize|activate|current|resize");
    assert(form.close());

    AccessFormPreview cancelled("Cancelled Resize",stored.layout,stored.code,db);
    assert(cancelled.cancelledByOpen() && !cancelled.eventResult("OnResize"));
    definition.insert("events",QJsonObject{{"onResize","=ResizeExpression()"}});
    const auto expression=linaccess::nativeStoredForm("Resize Expression",definition,db);
    AccessFormPreview expressionForm(expression.name,expression.layout,expression.code,db);
    assert(expressionForm.property("la_access_tag").toString()=="open|load|expression");
    assert(expressionForm.close());
}


void testReadOnlyContinuousLookup(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);
    assert(q.exec("CREATE TABLE native_continuous_lookup_rows(id INTEGER PRIMARY KEY,choice INTEGER4)"));
    assert(q.exec("INSERT INTO native_continuous_lookup_rows VALUES(1,10),(2,20),(3,NULL)"));
    assert(q.exec("CREATE TABLE native_continuous_lookup_choices(id INTEGER4,label TEXT)"));
    assert(q.exec("INSERT INTO native_continuous_lookup_choices VALUES(10,'First caption'),(20,'Second caption')"));q.finish();
    const QString name="Native continuous lookup";
    const QJsonObject control{{"type","ComboBox"},{"name","ChosenCaption"},{"control_source","choice"},
        {"row_source_type","Table/Query"},{"row_source","SELECT id,label FROM native_continuous_lookup_choices ORDER BY id"},
        {"column_count",2},{"bound_column",1},{"column_widths","0;1800"},{"left",4200},{"top",240},{"width",3300},{"height",420}};
    NativeFormOptions options;options.recordsetType=2;options.defaultView=1;
    const QJsonObject definition{{"table","native_continuous_lookup_rows"},{"title","Lookup rows"},{"fields",QJsonArray{"id"}},
        {"controls",QJsonArray{control}},{"form_options",options.definition()}};
    (void)nativeStoredForm(name,definition,db);(void)storeNativeDesign(db,"form",name,definition,std::nullopt);
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    {
        AccessFormPreview form(stored->name,stored->layout,stored->code,db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),pick=root->objectMember("ChosenCaption",{}).object;
        auto* list=form.findChild<QListView*>("access-form-continuous");auto* combo=form.findChild<QComboBox*>("access-control-ChosenCaption");
        assert(list&&list->isVisible()&&combo&&combo->property("la_rows_loaded").toBool()&&list->model()->rowCount()==3);
        assert(form.property("la_form_continuous_active").toBool()&&!form.property("la_form_continuous_editable").toBool());
        int projected=-1;for(int col=0;col<list->model()->columnCount();++col)if(list->model()->headerData(col,Qt::Horizontal).toString()=="choice")projected=col;
        assert(projected>=0);
        const auto caption=[&](int row){return list->model()->data(list->model()->index(row,projected),Qt::DisplayRole).toString();};
        assert(caption(0)=="First caption"&&caption(1)=="Second caption"&&caption(2).isEmpty());
        assert(!(list->model()->flags(list->model()->index(1,projected))&Qt::ItemIsEditable));
        const auto first=list->visualRect(list->model()->index(0,0));const auto second=list->visualRect(list->model()->index(1,0));
        assert(first.isValid()&&second.isValid()&&second.top()>first.top()&&list->viewport()->rect().contains(second.center()));
        assert(pick->member("Value",{}).asNumber()==10&&pick->member("Column",{VbaValue::integer(1)}).asText()=="First caption"&&combo->currentText()=="First caption");
        QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,second.center());QApplication::processEvents();
        assert(root->member("CurrentRecord",{}).asNumber()==2&&pick->member("Value",{}).asNumber()==20&&pick->member("Column",{VbaValue::integer(1)}).asText()=="Second caption");
        assert(combo->currentText()=="Second caption"&&!form.hasUnsavedChanges());
        // Ordinary control Requery updates the real lookup model; the
        // repeated records now show the same caption without editing IDs.
        assert(q.exec("UPDATE native_continuous_lookup_choices SET label='Updated second' WHERE id=20"));q.finish();
        pick->member("Requery",{});QApplication::processEvents();
        assert(list->isVisible()&&caption(1)=="Updated second"&&combo->currentText()=="Updated second"&&pick->member("Value",{}).asNumber()==20);
        list->setFocus();QTest::keyClick(list,Qt::Key_Down);QApplication::processEvents();
        assert(root->member("CurrentRecord",{}).asNumber()==3&&pick->member("Value",{}).kind==VbaValue::Kind::Null&&caption(2).isEmpty()&&!form.hasUnsavedChanges());
        assert(form.close());
    }
    const auto refused=[&]{
        int error=0;try {AccessFormPreview form(stored->name,stored->layout,stored->code,db);}catch(const VbaRuntimeError& failure){error=failure.number;}
        assert(error==3251);
    };
    assert(q.exec("INSERT INTO native_continuous_lookup_choices VALUES(20,'Ambiguous caption')"));q.finish();refused();
    assert(q.exec("DELETE FROM native_continuous_lookup_choices WHERE label='Ambiguous caption'"));q.finish();
    assert(q.exec("UPDATE native_continuous_lookup_rows SET choice=999 WHERE id=3"));q.finish();refused();
    assert(q.exec("UPDATE native_continuous_lookup_rows SET choice=NULL WHERE id=3"));q.finish();
    assert(q.exec("SELECT id,choice FROM native_continuous_lookup_rows ORDER BY id")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toInt()==10&&q.next()&&q.value(0).toInt()==2&&q.value(1).toInt()==20&&q.next()&&q.value(0).toInt()==3&&q.value(1).isNull()&&!q.next());q.finish();
    assert(q.exec("DELETE FROM main._la_objects WHERE kind='form' AND name='Native continuous lookup'"));
    assert(q.exec("DROP TABLE native_continuous_lookup_choices")&&q.exec("DROP TABLE native_continuous_lookup_rows"));q.finish();
}


void testEditableContinuousLookup(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);
    assert(q.exec("CREATE TABLE native_edit_continuous_lookup(id INTEGER PRIMARY KEY AUTOINCREMENT,choice INTEGER4,note TEXT DEFAULT 'untouched')"));
    assert(q.exec("INSERT INTO native_edit_continuous_lookup(choice,note) VALUES(10,'first'),(20,'second')"));
    assert(q.exec("CREATE TABLE native_edit_continuous_choices(id INTEGER4,label TEXT)"));
    assert(q.exec("INSERT INTO native_edit_continuous_choices VALUES(10,'First caption'),(20,'Second caption')"));q.finish();
    const QString name="Native editable continuous lookup";
    const QJsonObject control{{"type","ComboBox"},{"name","ChosenCaption"},{"control_source","choice"},
        {"row_source_type","Table/Query"},{"row_source","SELECT id,label FROM native_edit_continuous_choices ORDER BY id"},
        {"column_count",2},{"bound_column",1},{"column_widths","0;1800"},{"limit_to_list",true},{"left",4200},{"top",240},{"width",3300},{"height",420}};
    NativeFormOptions options;options.edits=true;options.additions=true;options.deletions=true;options.defaultView=1;
    const QJsonObject definition{{"table","native_edit_continuous_lookup"},{"title","Editable lookup rows"},{"fields",QJsonArray{"id"}},
        {"controls",QJsonArray{control}},{"form_options",options.definition()}};
    const auto rejectedDesign=[&](QJsonObject changed){auto candidate=definition;candidate.insert("controls",QJsonArray{changed});int error=0;try{(void)nativeStoredForm(name,candidate,db);}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);};
    auto changed=control;changed.insert("limit_to_list",false);
    auto automaticallyLimited=definition;automaticallyLimited.insert("controls",QJsonArray{changed});
    (void)nativeStoredForm(name,automaticallyLimited,db); // hidden bound column automatically limits to list
    changed.insert("column_widths","1800;0");rejectedDesign(changed);
    changed=control;changed.insert("row_source","SELECT id,label FROM native_edit_continuous_choices WHERE id=10");rejectedDesign(changed);
    (void)nativeStoredForm(name,definition,db);(void)storeNativeDesign(db,"form",name,definition,std::nullopt);
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    {
        AccessFormPreview form(stored->name,stored->layout,stored->code,db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),pick=root->objectMember("ChosenCaption",{}).object;
        auto* list=form.findChild<QListView*>("access-form-continuous");auto* combo=form.findChild<QComboBox*>("access-control-ChosenCaption");
        assert(list&&list->isVisible()&&combo&&combo->isVisible()&&combo->parentWidget()==list->viewport()&&list->model()->rowCount()==3);
        assert(form.property("la_form_continuous_editable").toBool()&&pick->member("Value",{}).asNumber()==10&&!form.hasUnsavedChanges());
        const auto rowRect=[&](int row){return list->visualRect(list->model()->index(row,0));};
        const auto arrow=[&]{
            QStyleOptionComboBox option;option.initFrom(combo);option.rect=combo->rect();option.editable=true;
            const auto rect=combo->style()->subControlRect(QStyle::CC_ComboBox,&option,QStyle::SC_ComboBoxArrow,combo);
            assert(rect.isValid());return rect.center();
        };
        const auto choose=[&](int row){linaccess_test::clickContinuousComboChoice(combo,row);};
        const auto dropdownForRow=[&](int row){
            const int current=root->member("CurrentRecord",{}).asNumber()-1;
            const auto base=rowRect(current);const auto target=rowRect(row);assert(base.isValid()&&target.isValid());
            const QPoint point=combo->mapTo(list->viewport(),arrow())+target.topLeft()-base.topLeft();
            assert(list->viewport()->rect().contains(point));
            QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,point);QApplication::processEvents();
            assert(combo->view()->isVisible());
        };
        dropdownForRow(1);assert(root->member("CurrentRecord",{}).asNumber()==2&&pick->member("Value",{}).asNumber()==20);
        choose(0);assert(pick->member("Value",{}).asNumber()==10&&form.hasUnsavedChanges());
        root->member("Undo",{});QApplication::processEvents();
        assert(pick->member("Value",{}).asNumber()==20&&combo->currentText()=="Second caption"&&!form.hasUnsavedChanges());
        QTest::mouseClick(combo,Qt::LeftButton,Qt::NoModifier,arrow());QApplication::processEvents();choose(0);
        assert(form.hasUnsavedChanges()&&pick->member("Value",{}).asNumber()==10);
        QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,rowRect(0).center());QApplication::processEvents();
        assert(root->member("CurrentRecord",{}).asNumber()==1&&!form.hasUnsavedChanges());
        assert(q.exec("SELECT choice,note FROM native_edit_continuous_lookup WHERE id=2")&&q.next()&&q.value(0).toInt()==10&&q.value(1).toString()=="second");q.finish();
        // Click the passive new-record slot's actual combo arrow.
        dropdownForRow(2);assert(root->member("NewRecord",{}).truthy());choose(1);
        assert(pick->member("Value",{}).asNumber()==20&&form.hasUnsavedChanges());
        root->assign("Dirty",VbaValue::logical(false));QApplication::processEvents();
        assert(!form.hasUnsavedChanges());
        assert(q.exec("SELECT id,choice,note FROM native_edit_continuous_lookup ORDER BY id")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toInt()==10&&q.value(2).toString()=="first"&&q.next()&&q.value(0).toInt()==2&&q.value(1).toInt()==10&&q.value(2).toString()=="second"&&q.next()&&q.value(0).toInt()==3&&q.value(1).toInt()==20&&q.value(2).toString()=="untouched"&&!q.next());q.finish();
        assert(form.close());
    }
    assert(q.exec("DELETE FROM main._la_objects WHERE kind='form' AND name='Native editable continuous lookup'"));
    assert(q.exec("DROP TABLE native_edit_continuous_choices")&&q.exec("DROP TABLE native_edit_continuous_lookup"));q.finish();
}

void testContinuousValueList(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);
    assert(q.exec("CREATE TABLE native_continuous_value_rows(id INTEGER PRIMARY KEY AUTOINCREMENT,choice TEXT,note TEXT DEFAULT 'kept')"));
    assert(q.exec("INSERT INTO native_continuous_value_rows(choice) VALUES('A'),('B'),(NULL),('')"));q.finish();
    const QJsonObject control{{"type","ComboBox"},{"name","ChosenCaption"},{"control_source","choice"},
        {"row_source_type","Value List"},{"row_source","A;Alpha;B;Beta;\"\";Empty key"},{"column_count",2},{"bound_column",1},
        {"column_widths","0;1800"},{"limit_to_list",false},{"left",4200},{"top",240},{"width",3300},{"height",420}};
    const auto definition=[&](QJsonObject picked,bool readonly){
        NativeFormOptions options;options.recordsetType=readonly?2:0;options.defaultView=1;
        options.edits=!readonly;options.additions=!readonly;options.deletions=!readonly;
        return QJsonObject{{"table","native_continuous_value_rows"},{"title","Value List rows"},{"fields",QJsonArray{"id"}},
            {"controls",QJsonArray{picked}},{"form_options",options.definition()}};
    };
    auto headings=control;headings.insert("column_heads",true);headings.insert("row_source","Key;Caption;A;Alpha;B;Beta;\"\";Empty key");
    const auto readOnly=nativeStoredForm("Value List browse",definition(headings,true),db);
    (void)storeNativeDesign(db,"form",readOnly.name,definition(headings,true),std::nullopt);
    {
        const auto opened=loadNativeStoredForm(db,readOnly.name);assert(opened);
        AccessFormPreview form(opened->name,opened->layout,opened->code,db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        const auto root=makePreviewFormObject(form),pick=root->objectMember("ChosenCaption",{}).object;
        auto* list=form.findChild<QListView*>("access-form-continuous");assert(list&&list->isVisible()&&list->model()->rowCount()==4);
        int column=-1;for(int i=0;i<list->model()->columnCount();++i)if(list->model()->headerData(i,Qt::Horizontal).toString()=="choice")column=i;assert(column>=0);
        const auto caption=[&](int row){return list->model()->data(list->model()->index(row,column),Qt::DisplayRole).toString();};
        assert(caption(0)=="Alpha"&&caption(1)=="Beta"&&caption(2).isEmpty()&&caption(3)=="Empty key");
        list->setFocus();QTest::keyClick(list,Qt::Key_End);QApplication::processEvents();
        assert(root->member("CurrentRecord",{}).asNumber()==4&&pick->member("Value",{}).kind==VbaValue::Kind::Text&&pick->member("Value",{}).asText().empty());
        assert(pick->member("Column",{VbaValue::integer(1)}).asText()=="Empty key");
        QTest::keyClick(list,Qt::Key_Up);QApplication::processEvents();
        assert(root->member("CurrentRecord",{}).asNumber()==3&&pick->member("Value",{}).kind==VbaValue::Kind::Null&&!form.hasUnsavedChanges());
        assert(form.close());
    }
    const auto edit=nativeStoredForm("Value List edit",definition(control,false),db);
    (void)storeNativeDesign(db,"form",edit.name,definition(control,false),std::nullopt);
    {
        const auto opened=loadNativeStoredForm(db,edit.name);assert(opened);
        AccessFormPreview form(opened->name,opened->layout,opened->code,db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),pick=root->objectMember("ChosenCaption",{}).object;
        auto* list=form.findChild<QListView*>("access-form-continuous");auto* combo=form.findChild<QComboBox*>("access-control-ChosenCaption");
        assert(list&&list->isVisible()&&combo&&combo->isVisible()&&form.property("la_form_continuous_editable").toBool()&&pick->member("LimitToList",{}).truthy());
        auto openPopup=[&] {
            QStyleOptionComboBox option;option.initFrom(combo);option.rect=combo->rect();option.editable=true;
            const auto arrow=combo->style()->subControlRect(QStyle::CC_ComboBox,&option,QStyle::SC_ComboBoxArrow,combo);
            assert(arrow.isValid());QTest::mouseClick(combo,Qt::LeftButton,Qt::NoModifier,arrow.center());QApplication::processEvents();
            assert(combo->view()->isVisible());
        };
        auto select=[&](int row){linaccess_test::clickContinuousComboChoice(combo,row);};
        openPopup();select(2);
        assert(form.hasUnsavedChanges()&&pick->member("Value",{}).kind==VbaValue::Kind::Text&&pick->member("Value",{}).asText().empty()&&combo->currentText()=="Empty key");
        root->member("Undo",{});QApplication::processEvents();assert(pick->member("Value",{}).asText()=="A"&&!form.hasUnsavedChanges());
        openPopup();select(1);assert(form.hasUnsavedChanges()&&pick->member("Value",{}).asText()=="B"&&combo->currentText()=="Beta");
        root->assign("Dirty",VbaValue::logical(false));QApplication::processEvents();assert(!form.hasUnsavedChanges());
        openPopup();select(2);root->assign("Dirty",VbaValue::logical(false));QApplication::processEvents();
        assert(q.exec("SELECT choice,typeof(choice),note FROM native_continuous_value_rows ORDER BY id")&&q.next()&&!q.value(0).isNull()&&q.value(0).toString().isEmpty()&&q.value(1).toString()=="text"&&q.value(2).toString()=="kept"&&q.next()&&q.value(0).toString()=="B"&&q.next()&&q.value(0).isNull()&&q.next()&&!q.value(0).isNull()&&q.value(0).toString().isEmpty()&&!q.next());q.finish();
        assert(form.close());
    }
    auto duplicate=control;duplicate.insert("row_source","A;Alpha;a;Ambiguous");
    int error=0;try{(void)nativeStoredForm("Bad Value List",definition(duplicate,false),db);}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);
    assert(q.exec("DELETE FROM main._la_objects WHERE kind='form' AND name IN ('Value List browse','Value List edit')"));
    assert(q.exec("DROP TABLE native_continuous_value_rows"));q.finish();
}

void testReadOnlyDatasheetLookup(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);
    assert(q.exec("CREATE TABLE native_sheet_lookup_rows(id INTEGER PRIMARY KEY,choice INTEGER4)"));
    assert(q.exec("INSERT INTO native_sheet_lookup_rows VALUES(1,10),(2,20),(3,NULL)"));
    assert(q.exec("CREATE TABLE native_sheet_lookup_choices(id INTEGER4,label TEXT)"));
    assert(q.exec("INSERT INTO native_sheet_lookup_choices VALUES(10,'First caption'),(20,'Second caption')"));q.finish();
    const QString name="Native datasheet lookup";
    const QJsonObject control{{"type","ComboBox"},{"name","ChosenCaption"},{"control_source","choice"},
        {"row_source_type","Table/Query"},{"row_source","SELECT id,label FROM native_sheet_lookup_choices ORDER BY id"},
        {"column_count",2},{"bound_column",1},{"column_widths","0;1800"},{"left",4200},{"top",240},{"width",3300},{"height",420}};
    NativeFormOptions options;options.recordsetType=2;options.defaultView=2;
    const QJsonObject definition{{"table","native_sheet_lookup_rows"},{"title","Lookup rows"},{"fields",QJsonArray{"id"}},
        {"controls",QJsonArray{control}},{"form_options",options.definition()}};
    (void)nativeStoredForm(name,definition,db);(void)storeNativeDesign(db,"form",name,definition,std::nullopt);
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    {
        AccessFormPreview form(stored->name,stored->layout,stored->code,db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),pick=root->objectMember("ChosenCaption",{}).object;
        auto* list=form.findChild<QTableView*>("access-form-datasheet");auto* combo=form.findChild<QComboBox*>("access-control-ChosenCaption");
        assert(list&&list->isVisible()&&combo&&combo->property("la_rows_loaded").toBool()&&list->model()->rowCount()==3);
        assert(form.property("la_form_datasheet_active").toBool()&&!form.property("la_form_datasheet_editable").toBool());
        int projected=-1;for(int col=0;col<list->model()->columnCount();++col)if(list->model()->headerData(col,Qt::Horizontal).toString()=="choice")projected=col;
        assert(projected>=0);
        const auto caption=[&](int row){return list->model()->data(list->model()->index(row,projected),Qt::DisplayRole).toString();};
        assert(caption(0)=="First caption"&&caption(1)=="Second caption"&&caption(2).isEmpty());
        assert(list->model()->data(list->model()->index(0,projected),Qt::TextAlignmentRole).toInt()&Qt::AlignLeft);
        assert(!(list->model()->flags(list->model()->index(1,projected))&Qt::ItemIsEditable));
        const auto first=list->visualRect(list->model()->index(0,projected));const auto second=list->visualRect(list->model()->index(1,projected));
        assert(first.isValid()&&second.isValid()&&second.top()>first.top()&&list->viewport()->rect().contains(second.center()));
        assert(pick->member("Value",{}).asNumber()==10&&pick->member("Column",{VbaValue::integer(1)}).asText()=="First caption"&&combo->currentText()=="First caption");
        QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,second.center());QApplication::processEvents();
        assert(root->member("CurrentRecord",{}).asNumber()==2&&pick->member("Value",{}).asNumber()==20&&pick->member("Column",{VbaValue::integer(1)}).asText()=="Second caption");
        assert(combo->currentText()=="Second caption"&&!form.hasUnsavedChanges());
        pick->assign("ColumnHidden",VbaValue::logical(true));assert(list->model()->columnCount()==1&&form.restorableFormDatasheetColumns().contains("ChosenCaption"));
        pick->assign("ColumnHidden",VbaValue::logical(false));assert(list->model()->columnCount()==2&&caption(1)=="Second caption");
        // Ordinary control Requery updates the real lookup model; the
        // repeated records now show the same caption without editing IDs.
        assert(q.exec("UPDATE native_sheet_lookup_choices SET label='Updated second' WHERE id=20"));q.finish();
        pick->member("Requery",{});QApplication::processEvents();
        assert(list->isVisible()&&caption(1)=="Updated second"&&combo->currentText()=="Updated second"&&pick->member("Value",{}).asNumber()==20);
        list->setFocus();QTest::keyClick(list,Qt::Key_Down);QApplication::processEvents();
        assert(root->member("CurrentRecord",{}).asNumber()==3&&pick->member("Value",{}).kind==VbaValue::Kind::Null&&caption(2).isEmpty()&&!form.hasUnsavedChanges());
        assert(form.close());
    }
    const auto refused=[&]{
        {AccessFormPreview fallback(stored->name,stored->layout,stored->code,db);assert(!fallback.property("la_form_datasheet_active").toBool()&&fallback.close());}
        int error=0;try {AccessFormPreview form(stored->name,stored->layout,stored->code,db,nullptr,false,{},{},0,-1,{},{},{},{},{},3);}catch(const VbaRuntimeError& failure){error=failure.number;}
        assert(error==3251);
    };
    assert(q.exec("INSERT INTO native_sheet_lookup_choices VALUES(20,'Ambiguous caption')"));q.finish();refused();
    assert(q.exec("DELETE FROM native_sheet_lookup_choices WHERE label='Ambiguous caption'"));q.finish();
    assert(q.exec("UPDATE native_sheet_lookup_rows SET choice=999 WHERE id=3"));q.finish();refused();
    assert(q.exec("UPDATE native_sheet_lookup_rows SET choice=NULL WHERE id=3"));q.finish();
    assert(q.exec("ALTER TABLE native_sheet_lookup_choices RENAME TO native_sheet_lookup_missing"));q.finish();refused();
    assert(q.exec("ALTER TABLE native_sheet_lookup_missing RENAME TO native_sheet_lookup_choices"));q.finish();
    assert(q.exec("SELECT id,choice FROM native_sheet_lookup_rows ORDER BY id")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toInt()==10&&q.next()&&q.value(0).toInt()==2&&q.value(1).toInt()==20&&q.next()&&q.value(0).toInt()==3&&q.value(1).isNull()&&!q.next());q.finish();
    assert(q.exec("DELETE FROM main._la_objects WHERE kind='form' AND name='Native datasheet lookup'"));
    assert(q.exec("DROP TABLE native_sheet_lookup_choices")&&q.exec("DROP TABLE native_sheet_lookup_rows"));q.finish();
}


void testDatasheetValueList(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);
    assert(q.exec("CREATE TABLE native_sheet_value_rows(id INTEGER PRIMARY KEY AUTOINCREMENT,choice TEXT,note TEXT DEFAULT 'kept')"));
    assert(q.exec("INSERT INTO native_sheet_value_rows(choice) VALUES('A'),('B'),(NULL),('')"));q.finish();
    const QJsonObject control{{"type","ComboBox"},{"name","ChosenCaption"},{"control_source","choice"},
        {"row_source_type","Value List"},{"row_source","A;Alpha;B;Beta;\"\";Empty key"},{"column_count",2},{"bound_column",1},
        {"column_widths","0;1800"},{"limit_to_list",false},{"left",4200},{"top",240},{"width",3300},{"height",420}};
    const auto definition=[&](QJsonObject picked,bool readonly){
        NativeFormOptions options;options.recordsetType=readonly?2:0;options.defaultView=2;
        options.edits=!readonly;options.additions=!readonly;options.deletions=!readonly;
        return QJsonObject{{"table","native_sheet_value_rows"},{"title","Value List rows"},{"fields",QJsonArray{"id"}},
            {"controls",QJsonArray{picked}},{"form_options",options.definition()}};
    };
    auto headings=control;headings.insert("column_heads",true);headings.insert("row_source","Key;Caption;A;Alpha;B;Beta;\"\";Empty key");
    const auto readOnly=nativeStoredForm("Datasheet Value List browse",definition(headings,true),db);
    (void)storeNativeDesign(db,"form",readOnly.name,definition(headings,true),std::nullopt);
    {
        const auto opened=loadNativeStoredForm(db,readOnly.name);assert(opened);
        AccessFormPreview form(opened->name,opened->layout,opened->code,db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        const auto root=makePreviewFormObject(form),pick=root->objectMember("ChosenCaption",{}).object;
        auto* list=form.findChild<QTableView*>("access-form-datasheet");assert(list&&list->isVisible()&&list->model()->rowCount()==4);
        int column=-1;for(int i=0;i<list->model()->columnCount();++i)if(list->model()->headerData(i,Qt::Horizontal).toString()=="choice")column=i;assert(column>=0);
        const auto caption=[&](int row){return list->model()->data(list->model()->index(row,column),Qt::DisplayRole).toString();};
        assert(caption(0)=="Alpha"&&caption(1)=="Beta"&&caption(2).isEmpty()&&caption(3)=="Empty key");
        list->setFocus();list->setCurrentIndex(list->model()->index(3,column));QApplication::processEvents();
        assert(root->member("CurrentRecord",{}).asNumber()==4&&pick->member("Value",{}).kind==VbaValue::Kind::Text&&pick->member("Value",{}).asText().empty());
        assert(pick->member("Column",{VbaValue::integer(1)}).asText()=="Empty key");
        QTest::keyClick(list,Qt::Key_Up);QApplication::processEvents();
        assert(root->member("CurrentRecord",{}).asNumber()==3&&pick->member("Value",{}).kind==VbaValue::Kind::Null&&!form.hasUnsavedChanges());
        assert(form.close());
    }
    assert(q.exec("DELETE FROM main._la_objects WHERE kind='form' AND name='Datasheet Value List browse'"));
    assert(q.exec("DROP TABLE native_sheet_value_rows"));q.finish();
}

void testLockedDatasheetLookup(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);
    assert(q.exec("CREATE TABLE native_sheet_locked_rows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT DEFAULT 'new', Choice INTEGER4 DEFAULT 10)"));
    assert(q.exec("INSERT INTO native_sheet_locked_rows(Note,Choice) VALUES('first',10),('second',20)"));
    assert(q.exec("CREATE TABLE native_sheet_locked_choices(ID INTEGER4, Label TEXT)"));
    assert(q.exec("INSERT INTO native_sheet_locked_choices VALUES(10,'First caption'),(20,'Second caption')"));q.finish();
    const QJsonObject control{{"type","ComboBox"},{"name","ChosenCaption"},{"control_source","Choice"},{"locked",true},
        {"row_source_type","Table/Query"},{"row_source","SELECT ID,Label FROM native_sheet_locked_choices ORDER BY ID"},
        {"column_count",2},{"bound_column",1},{"column_widths","0;1800"},{"left",4200},{"top",240},{"width",3300},{"height",420}};
    NativeFormOptions options;options.defaultView=2;options.edits=true;options.additions=true;options.deletions=true;
    const QString name="Native locked datasheet lookup";
    const QJsonObject def{{"table","native_sheet_locked_rows"},{"fields",QJsonArray{"ID","Note"}},
        {"controls",QJsonArray{control}},{"form_options",options.definition()}};
    (void)nativeStoredForm(name,def,db);(void)storeNativeDesign(db,"form",name,def,std::nullopt);
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    {
        AccessFormPreview form(stored->name,stored->layout,stored->code,db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),pick=root->objectMember("ChosenCaption",{}).object;
        auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&form.property("la_form_datasheet_editable").toBool());
        int choice=-1,note=-1;for(int col=0;col<grid->model()->columnCount();++col){const auto name=grid->model()->headerData(col,Qt::Horizontal).toString();if(name=="Choice")choice=col;else if(name=="Note")note=col;}
        assert(choice>=0&&note>=0&&grid->model()->rowCount()==3);
        const auto caption=[&](int row){return grid->model()->data(grid->model()->index(row,choice),Qt::DisplayRole).toString();};
        assert(caption(0)=="First caption"&&caption(1)=="Second caption"&&!(grid->model()->flags(grid->model()->index(0,choice))&Qt::ItemIsEditable));
        assert(!grid->model()->setData(grid->model()->index(0,choice),QString("Second caption"),Qt::EditRole));
        assert(grid->model()->setData(grid->model()->index(0,note),QString("edited note"),Qt::EditRole)&&form.hasUnsavedChanges());
        assert(caption(0)=="First caption"&&pick->member("Value",{}).asNumber()==10);
        grid->setCurrentIndex(grid->model()->index(1,choice));QApplication::processEvents();
        assert(root->member("CurrentRecord",{}).asNumber()==2&&caption(1)=="Second caption"&&pick->member("Value",{}).asNumber()==20&&!form.hasUnsavedChanges());
        assert(q.exec("SELECT Note,Choice FROM native_sheet_locked_rows WHERE ID=1")&&q.next()&&q.value(0).toString()=="edited note"&&q.value(1).toInt()==10);q.finish();
        grid->setCurrentIndex(grid->model()->index(2,note));QApplication::processEvents();
        assert(root->member("NewRecord",{}).truthy()&&caption(2)=="First caption"&&pick->member("Value",{}).asNumber()==10);
        assert(grid->model()->setData(grid->model()->index(2,note),QString("third"),Qt::EditRole)&&form.hasUnsavedChanges());
        root->assign("Dirty",VbaValue::logical(false));QApplication::processEvents();
        assert(q.exec("SELECT Note,Choice FROM native_sheet_locked_rows WHERE ID=3")&&q.next()&&q.value(0).toString()=="third"&&q.value(1).toInt()==10);q.finish();
        assert(form.close());
    }
    auto unlocked=control;unlocked.insert("locked",false);unlocked.insert("row_source","SELECT ID,Label FROM native_sheet_locked_choices WHERE ID>0");auto unsupported=def;unsupported.insert("controls",QJsonArray{unlocked});
    const auto edit=nativeStoredForm("Unsupported editable datasheet combo",unsupported,db);
    {AccessFormPreview fallback(edit.name,edit.layout,edit.code,db);assert(!fallback.property("la_form_datasheet_active").toBool()&&fallback.close());}
    int error=0;try{AccessFormPreview form(edit.name,edit.layout,edit.code,db,nullptr,false,{},{},0,-1,{},{},{},{},{},3);}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);
    assert(q.exec("DELETE FROM main._la_objects WHERE kind='form' AND name='Native locked datasheet lookup'"));
    assert(q.exec("DROP TABLE native_sheet_locked_choices")&&q.exec("DROP TABLE native_sheet_locked_rows"));q.finish();
}

void testEditableDatasheetLookup(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);
    assert(q.exec("CREATE TABLE native_sheet_edit_rows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT DEFAULT 'new' CHECK(Note <> 'blocked'), Choice INTEGER4 DEFAULT 10, Category TEXT DEFAULT 'A')"));
    assert(q.exec("INSERT INTO native_sheet_edit_rows(Note,Choice,Category) VALUES('first',10,'A'),('second',20,'B')"));
    assert(q.exec("CREATE TABLE native_sheet_edit_choices(ID INTEGER4, Label TEXT)"));
    assert(q.exec("INSERT INTO native_sheet_edit_choices VALUES(10,'First caption'),(20,'Second caption')"));q.finish();
    const QJsonObject control{{"type","ComboBox"},{"name","ChosenCaption"},{"control_source","Choice"},
        {"row_source_type","Table/Query"},{"row_source","SELECT ID,Label FROM native_sheet_edit_choices ORDER BY ID"},
        {"column_count",2},{"bound_column",1},{"column_widths","0;1800"},{"left",4200},{"top",240},{"width",3300},{"height",420}};
    const QJsonObject category{{"type","ComboBox"},{"name","ChosenCategory"},{"control_source","Category"},
        {"row_source_type","Value List"},{"row_source","A;Alpha;B;Beta;\"\";Empty key"},
        {"column_count",2},{"bound_column",1},{"column_widths","0;1800"},{"left",4200},{"top",800},{"width",3300},{"height",420}};
    NativeFormOptions options;options.defaultView=2;options.edits=true;options.additions=true;options.deletions=true;
    const QString name="Native editable datasheet lookup";
    const QJsonObject def{{"table","native_sheet_edit_rows"},{"fields",QJsonArray{"ID","Note"}},
        {"controls",QJsonArray{control,category}},{"form_options",options.definition()}};
    (void)nativeStoredForm(name,def,db);(void)storeNativeDesign(db,"form",name,def,std::nullopt);
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    {
        AccessFormPreview form(stored->name,stored->layout,stored->code,db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),pick=root->objectMember("ChosenCaption",{}).object,cat=root->objectMember("ChosenCategory",{}).object;
        auto* grid=form.findChild<QTableView*>("access-form-datasheet");auto* combo=form.findChild<QComboBox*>("access-control-ChosenCaption");auto* categoryCombo=form.findChild<QComboBox*>("access-control-ChosenCategory");
        assert(grid&&grid->isVisible()&&combo&&categoryCombo&&form.property("la_form_datasheet_editable").toBool());
        int choice=-1,note=-1,categoryColumn=-1;for(int col=0;col<grid->model()->columnCount();++col){const auto name=grid->model()->headerData(col,Qt::Horizontal).toString();if(name=="Choice")choice=col;else if(name=="Note")note=col;else if(name=="Category")categoryColumn=col;}
        assert(choice>=0&&note>=0&&categoryColumn>=0&&grid->model()->rowCount()==3);
        const auto caption=[&](int row,int column){return grid->model()->data(grid->model()->index(row,column),Qt::DisplayRole).toString();};
        const auto cell=[&](int row,int column) {const auto idx=grid->model()->index(row,column);grid->scrollTo(idx);QApplication::processEvents();const auto rect=grid->visualRect(idx);assert(rect.isValid()&&grid->viewport()->rect().contains(rect.center()));QTest::mouseClick(grid->viewport(),Qt::LeftButton,Qt::NoModifier,rect.center());QApplication::processEvents();};
        const auto choose=[&](QComboBox* editor,int row) {
            assert(editor->isVisible()&&editor->parentWidget()==grid->viewport());
            QStyleOptionComboBox option;option.initFrom(editor);option.rect=editor->rect();option.editable=editor->isEditable();
            const auto arrow=editor->style()->subControlRect(QStyle::CC_ComboBox,&option,QStyle::SC_ComboBoxArrow,editor);
            assert(arrow.isValid()&&editor->rect().contains(arrow.center()));
            QTest::mouseClick(editor,Qt::LeftButton,Qt::NoModifier,arrow.center());QApplication::processEvents();
            assert(editor->view()->isVisible());linaccess_test::clickContinuousComboChoice(editor,row);QApplication::processEvents();
        };
        assert(caption(0,choice)=="First caption"&&caption(1,choice)=="Second caption"&&caption(0,categoryColumn)=="Alpha");
        cell(0,choice);assert(root->member("CurrentRecord",{}).asNumber()==1&&combo->isVisible()&&!categoryCombo->isVisible());
        choose(combo,1);assert(caption(0,choice)=="Second caption"&&pick->member("Value",{}).asNumber()==20&&form.hasUnsavedChanges());
        root->member("Undo",{});QApplication::processEvents();assert(caption(0,choice)=="First caption"&&pick->member("Value",{}).asNumber()==10&&!form.hasUnsavedChanges());
        assert(form.canSwitchFormView(0));form.switchFormView(0);QApplication::processEvents();
        assert(!grid->isVisible()&&combo->isVisible()&&combo->parentWidget()!=grid->viewport()&&categoryCombo->isVisible());
        assert(form.canSwitchFormView(2));form.switchFormView(2);QApplication::processEvents();assert(grid->isVisible()&&root->member("CurrentRecord",{}).asNumber()==1);
        cell(0,note);assert(!combo->isVisible()&&grid->model()->setData(grid->model()->index(0,note),QString("blocked"),Qt::EditRole));
        cell(1,choice);assert(root->member("CurrentRecord",{}).asNumber()==1&&form.hasUnsavedChanges()&&!combo->view()->isVisible()&&caption(1,choice)=="Second caption");
        assert(q.exec("SELECT Note,Choice FROM native_sheet_edit_rows WHERE ID=1")&&q.next()&&q.value(0).toString()=="first"&&q.value(1).toInt()==10);q.finish();
        root->member("Undo",{});QApplication::processEvents();cell(1,choice);assert(root->member("CurrentRecord",{}).asNumber()==2&&combo->isVisible());
        choose(combo,0);assert(caption(1,choice)=="First caption"&&pick->member("Value",{}).asNumber()==10&&form.hasUnsavedChanges());
        cell(1,categoryColumn);assert(categoryCombo->isVisible()&&!combo->isVisible());choose(categoryCombo,2);
        assert(caption(1,categoryColumn)=="Empty key"&&cat->member("Value",{}).kind==VbaValue::Kind::Text&&cat->member("Value",{}).asText().empty());
        cell(2,choice);assert(root->member("NewRecord",{}).truthy()&&combo->isVisible()&&caption(2,choice)=="First caption"&&caption(2,categoryColumn)=="Alpha");
        assert(q.exec("SELECT Choice,Category FROM native_sheet_edit_rows WHERE ID=2")&&q.next()&&q.value(0).toInt()==10&&!q.value(1).isNull()&&q.value(1).toString().isEmpty());q.finish();
        choose(combo,1);assert(root->member("NewRecord",{}).truthy()&&form.hasUnsavedChanges()&&caption(2,choice)=="Second caption");
        root->assign("Dirty",VbaValue::logical(false));QApplication::processEvents();
        assert(q.exec("SELECT ID,Note,Choice,Category FROM native_sheet_edit_rows ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toString()=="first"&&q.value(2).toInt()==10&&q.value(3).toString()=="A"&&q.next()&&q.value(0).toInt()==2&&q.value(1).toString()=="second"&&q.value(2).toInt()==10&&!q.value(3).isNull()&&q.value(3).toString().isEmpty()&&q.next()&&q.value(0).toInt()==3&&q.value(1).toString()=="new"&&q.value(2).toInt()==20&&q.value(3).toString()=="A"&&!q.next());q.finish();
        assert(form.close());
    }
    assert(q.exec("DELETE FROM main._la_objects WHERE kind='form' AND name='Native editable datasheet lookup'"));
    assert(q.exec("DROP TABLE native_sheet_edit_choices")&&q.exec("DROP TABLE native_sheet_edit_rows"));q.finish();
}

void testDatasheetLookupKeyboard(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);
    assert(q.exec("CREATE TABLE native_sheet_key_rows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT DEFAULT 'new', Choice INTEGER4 DEFAULT 10, Category TEXT DEFAULT 'A')"));
    assert(q.exec("INSERT INTO native_sheet_key_rows(Note,Choice,Category) VALUES('first',10,'A'),('second',20,'B')"));
    assert(q.exec("CREATE TABLE native_sheet_key_choices(ID INTEGER4, Label TEXT)"));
    assert(q.exec("INSERT INTO native_sheet_key_choices VALUES(10,'First caption'),(20,'Second caption')"));q.finish();
    const QJsonObject control{{"type","ComboBox"},{"name","ChosenCaption"},{"control_source","Choice"},
        {"row_source_type","Table/Query"},{"row_source","SELECT ID,Label FROM native_sheet_key_choices ORDER BY ID"},
        {"column_count",2},{"bound_column",1},{"column_widths","0;1800"},{"left",4200},{"top",240},{"width",3300},{"height",420}};
    const QJsonObject category{{"type","ComboBox"},{"name","ChosenCategory"},{"control_source","Category"},
        {"row_source_type","Value List"},{"row_source","A;Alpha;B;Beta"},
        {"column_count",2},{"bound_column",1},{"column_widths","0;1800"},{"left",4200},{"top",800},{"width",3300},{"height",420}};
    NativeFormOptions options;options.defaultView=2;options.edits=true;options.additions=true;options.deletions=true;
    const QString name="Native keyboard datasheet lookup";
    const QJsonObject def{{"table","native_sheet_key_rows"},{"fields",QJsonArray{"ID","Note"}},
        {"controls",QJsonArray{control,category}},{"form_options",options.definition()}};
    (void)nativeStoredForm(name,def,db);(void)storeNativeDesign(db,"form",name,def,std::nullopt);
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    {
        AccessFormPreview form(stored->name,stored->layout,stored->code,db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),pick=root->objectMember("ChosenCaption",{}).object,cat=root->objectMember("ChosenCategory",{}).object;
        auto* grid=form.findChild<QTableView*>("access-form-datasheet");auto* combo=form.findChild<QComboBox*>("access-control-ChosenCaption");auto* categoryCombo=form.findChild<QComboBox*>("access-control-ChosenCategory");
        assert(grid&&grid->isVisible()&&combo&&categoryCombo&&form.property("la_form_datasheet_editable").toBool());
        int choice=-1,categoryColumn=-1;for(int col=0;col<grid->model()->columnCount();++col){const auto name=grid->model()->headerData(col,Qt::Horizontal).toString();if(name=="Choice")choice=col;else if(name=="Category")categoryColumn=col;}
        assert(choice>=0&&categoryColumn==choice+1);
        const auto caption=[&](int row,int column){return grid->model()->data(grid->model()->index(row,column),Qt::DisplayRole).toString();};
        const auto focusCell=[&](int row,int col){grid->setCurrentIndex(grid->model()->index(row,col));grid->setFocus();QApplication::processEvents();};
        focusCell(0,choice);assert(combo->isVisible()&&root->member("CurrentRecord",{}).asNumber()==1);
        QTest::keyClick(grid,Qt::Key_F4);QApplication::processEvents();assert(combo->view()->isVisible());
        QTest::keyClick(combo->view(),Qt::Key_Escape);QApplication::processEvents();assert(!combo->view()->isVisible()&&pick->member("Value",{}).asNumber()==10&&!form.hasUnsavedChanges());
        grid->setFocus();QTest::keyClick(grid,Qt::Key_Down,Qt::AltModifier);QApplication::processEvents();assert(combo->view()->isVisible());
        QTest::keyClick(combo->view(),Qt::Key_End);QTest::keyClick(combo->view(),Qt::Key_Return);QApplication::processEvents();
        assert(!combo->view()->isVisible()&&caption(0,choice)=="Second caption"&&pick->member("Value",{}).asNumber()==20&&form.hasUnsavedChanges());
        root->member("Undo",{});QApplication::processEvents();assert(caption(0,choice)=="First caption"&&!form.hasUnsavedChanges());
        focusCell(0,choice);combo->lineEdit()->setFocus();QTest::keyClick(combo->lineEdit(),Qt::Key_Tab);QApplication::processEvents();
        assert(root->member("CurrentRecord",{}).asNumber()==1&&grid->currentIndex().column()==categoryColumn&&categoryCombo->isVisible()&&!combo->isVisible()&&!form.hasUnsavedChanges());
        categoryCombo->lineEdit()->setFocus();QTest::keyClick(categoryCombo->lineEdit(),Qt::Key_Backtab,Qt::ShiftModifier);QApplication::processEvents();
        assert(root->member("CurrentRecord",{}).asNumber()==1&&grid->currentIndex().column()==choice&&combo->isVisible()&&!categoryCombo->isVisible()&&cat->member("Value",{}).asText()=="A");
        combo->lineEdit()->setFocus();combo->lineEdit()->selectAll();QTest::keyClicks(combo->lineEdit(),"not in list");QApplication::processEvents();
        assert(grid->isVisible()&&combo->isVisible()&&root->member("CurrentRecord",{}).asNumber()==1&&form.hasUnsavedChanges()&&combo->currentText()=="not in list");
        QTest::keyClick(combo->lineEdit(),Qt::Key_Tab);QApplication::processEvents();
        assert(grid->isVisible()&&combo->isVisible()&&grid->currentIndex().column()==choice&&root->member("CurrentRecord",{}).asNumber()==1&&form.hasUnsavedChanges());
        assert(q.exec("SELECT Choice FROM native_sheet_key_rows WHERE ID=1")&&q.next()&&q.value(0).toInt()==10);q.finish();
        root->member("Undo",{});QApplication::processEvents();assert(grid->isVisible()&&caption(0,choice)=="First caption"&&!form.hasUnsavedChanges());
        focusCell(0,choice);combo->lineEdit()->setFocus();combo->lineEdit()->selectAll();QTest::keyClicks(combo->lineEdit(),"Second caption");QTest::keyClick(combo->lineEdit(),Qt::Key_Tab);QApplication::processEvents();
        assert(grid->isVisible()&&grid->currentIndex().column()==categoryColumn&&categoryCombo->isVisible()&&pick->member("Value",{}).asNumber()==20&&caption(0,choice)=="Second caption"&&form.hasUnsavedChanges());
        root->member("Undo",{});QApplication::processEvents();assert(caption(0,choice)=="First caption"&&!form.hasUnsavedChanges());
        focusCell(0,choice);
        assert(q.exec("UPDATE native_sheet_key_choices SET Label='Updated first' WHERE ID=10"));q.finish();
        grid->setFocus();QTest::keyClick(grid,Qt::Key_F9);QApplication::processEvents();
        assert(root->member("CurrentRecord",{}).asNumber()==1&&grid->currentIndex().column()==choice&&caption(0,choice)=="Updated first"&&combo->currentText()=="Updated first"&&pick->member("Value",{}).asNumber()==10&&!form.hasUnsavedChanges());
        assert(q.exec("UPDATE native_sheet_key_choices SET Label='Updated again' WHERE ID=10"));q.finish();
        combo->lineEdit()->setFocus();QTest::keyClick(combo->lineEdit(),Qt::Key_F9);QApplication::processEvents();
        assert(root->member("CurrentRecord",{}).asNumber()==1&&grid->currentIndex().column()==choice&&combo->isVisible()&&caption(0,choice)=="Updated again"&&combo->currentText()=="Updated again"&&pick->member("Value",{}).asNumber()==10&&!form.hasUnsavedChanges());
        assert(q.exec("SELECT ID,Note,Choice,Category FROM native_sheet_key_rows ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toString()=="first"&&q.value(2).toInt()==10&&q.value(3).toString()=="A"&&q.next()&&q.value(0).toInt()==2&&q.value(1).toString()=="second"&&q.value(2).toInt()==20&&q.value(3).toString()=="B"&&!q.next());q.finish();
        assert(form.close());
    }
    assert(q.exec("DELETE FROM main._la_objects WHERE kind='form' AND name='Native keyboard datasheet lookup'"));
    assert(q.exec("DROP TABLE native_sheet_key_choices")&&q.exec("DROP TABLE native_sheet_key_rows"));q.finish();
}

void testDatasheetControlFocus(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);
    assert(q.exec("CREATE TABLE native_sheet_focus_rows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Hidden TEXT, Choice INTEGER4)"));
    assert(q.exec("INSERT INTO native_sheet_focus_rows VALUES(1,'first','secret',10),(2,'second','kept',20)"));
    assert(q.exec("CREATE TABLE native_sheet_focus_choices(ID INTEGER4, Label TEXT)"));
    assert(q.exec("INSERT INTO native_sheet_focus_choices VALUES(10,'First caption'),(20,'Second caption')"));q.finish();
    const QJsonObject control{{"type","ComboBox"},{"name","ChosenCaption"},{"control_source","Choice"},
        {"row_source_type","Table/Query"},{"row_source","SELECT ID,Label FROM native_sheet_focus_choices ORDER BY ID"},
        {"column_count",2},{"bound_column",1},{"column_widths","0;1800"},{"left",4200},{"top",240},{"width",3300},{"height",420}};
    NativeFormOptions options;options.defaultView=2;options.edits=true;options.additions=true;options.deletions=true;
    const QString name="Native focus datasheet lookup";
    const QJsonObject def{{"table","native_sheet_focus_rows"},{"fields",QJsonArray{"ID","Note","Hidden"}},
        {"controls",QJsonArray{control}},{"field_captions",QJsonObject{{"Note","Different caption"}}},{"form_options",options.definition()}};
    (void)nativeStoredForm(name,def,db);(void)storeNativeDesign(db,"form",name,def,std::nullopt);
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    {
        AccessFormPreview form(stored->name,stored->layout,stored->code,db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),note=root->objectMember("Note",{}).object,pick=root->objectMember("ChosenCaption",{}).object,hidden=root->objectMember("Hidden",{}).object;
        auto app=makePreviewApplicationObject(form),screen=app->member("Screen",{}).object,commands=app->member("DoCmd",{}).object;
        auto* grid=form.findChild<QTableView*>("access-form-datasheet");auto* combo=form.findChild<QComboBox*>("access-control-ChosenCaption");
        assert(grid&&grid->isVisible()&&combo&&form.property("la_form_datasheet_editable").toBool());
        const auto column=[&](QString field){for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()==field)return i;return -1;};
        const auto activeName=[&]{return screen->member("ActiveControl",{}).object->member("Name",{}).asText();};
        grid->setFocus();note->member("SetFocus",{});QApplication::processEvents();
        assert(grid->currentIndex().column()==column("Note")&&grid->model()->headerData(column("Note"),Qt::Horizontal).toString()=="Different caption"&&root->member("CurrentRecord",{}).asNumber()==1&&activeName()=="Note");
        assert(root->objectMember("ActiveControl",{}).object->member("Name",{}).asText()=="Note"&&screen->member("ActiveDatasheet",{}).object->member("Name",{}).asText()==name.toStdString());
        assert(screen->member("ActiveControl",{}).object->member("Value",{}).asText()=="first");
        commands->member("GoToControl",{VbaValue::string("ChosenCaption")});QApplication::processEvents();
        assert(grid->currentIndex().column()==column("ChosenCaption")&&combo->isVisible()&&combo->parentWidget()==grid->viewport()&&root->member("CurrentRecord",{}).asNumber()==1&&activeName()=="ChosenCaption"&&pick->member("Value",{}).asNumber()==10&&!form.hasUnsavedChanges());
        note->member("SetFocus",{});QApplication::processEvents();assert(activeName()=="Note"&&!combo->isVisible());
        hidden->assign("ColumnHidden",VbaValue::logical(true));QApplication::processEvents();assert(column("Hidden")==-1&&grid->isVisible());
        note->member("SetFocus",{});int error=0;try{hidden->member("SetFocus",{});}catch(const VbaRuntimeError& failure){error=failure.number;}
        assert(error==2110&&activeName()=="Note"&&root->member("CurrentRecord",{}).asNumber()==1);
        error=0;try{commands->member("GoToControl",{VbaValue::string("Different caption")});}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error!=0&&activeName()=="Note");
        assert(form.canSwitchFormView(0));form.switchFormView(0);QApplication::processEvents();note->member("SetFocus",{});QApplication::processEvents();
        assert(activeName()=="Note"&&!grid->isVisible());error=0;try{screen->member("ActiveDatasheet",{});}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error!=0);
        assert(q.exec("SELECT ID,Note,Hidden,Choice FROM native_sheet_focus_rows ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toString()=="first"&&q.value(2).toString()=="secret"&&q.value(3).toInt()==10&&q.next()&&q.value(0).toInt()==2&&q.value(1).toString()=="second"&&q.value(2).toString()=="kept"&&q.value(3).toInt()==20&&!q.next());q.finish();
        bool layoutPrompt=false;QTimer dismiss;dismiss.setSingleShot(true);
        QObject::connect(&dismiss,&QTimer::timeout,&form,[&] {auto* prompt=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(prompt&&prompt->objectName()=="native-form-layout-save-prompt"&&prompt->button(QMessageBox::No));layoutPrompt=true;prompt->button(QMessageBox::No)->click();});
        dismiss.start(0);assert(form.close());dismiss.stop();assert(layoutPrompt);
    }
    assert(q.exec("DELETE FROM main._la_objects WHERE kind='form' AND name='Native focus datasheet lookup'"));
    assert(q.exec("DROP TABLE native_sheet_focus_choices")&&q.exec("DROP TABLE native_sheet_focus_rows"));q.finish();
}

void testDatasheetSelectionProperties(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_sheet_rectangle_rows(ID INTEGER PRIMARY KEY, Note TEXT, Hidden TEXT)"));
    assert(q.exec("INSERT INTO native_sheet_rectangle_rows VALUES(1,'first','one'),(2,'second','two')"));q.finish();
    NativeFormOptions options;options.defaultView=2;options.recordsetType=2;
    const QString name="Native selection rectangle form";
    const QJsonObject def{{"table","native_sheet_rectangle_rows"},{"fields",QJsonArray{"ID","Note","Hidden"}},{"form_options",options.definition()}};
    (void)nativeStoredForm(name,def,db);(void)storeNativeDesign(db,"form",name,def,std::nullopt);
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    {
        AccessFormPreview form(stored->name,stored->layout,stored->code,db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),screen=makePreviewApplicationObject(form)->member("Screen",{}).object,hidden=root->objectMember("Hidden",{}).object;
        auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&grid->model()->columnCount()==3&&grid->model()->rowCount()==2);
        grid->setFocus();grid->setCurrentIndex(grid->model()->index(1,1));QApplication::processEvents();
        const auto read=[&](const char* property){return root->member(property,{}).asNumber();};
        assert(read("SelTop")==2&&read("SelLeft")==2&&read("SelHeight")==0&&read("SelWidth")==0);
        auto sheet=screen->member("ActiveDatasheet",{}).object;assert(sheet->member("SelTop",{}).asNumber()==2&&sheet->member("SelLeft",{}).asNumber()==2);
        auto* header=grid->verticalHeader();assert(header->isVisible());const auto pos=header->sectionViewportPosition(1)+header->sectionSize(1)/2;
        QTest::mouseClick(header->viewport(),Qt::LeftButton,Qt::NoModifier,QPoint(header->viewport()->width()/2,pos));QApplication::processEvents();
        assert(read("SelHeight")==1&&read("SelWidth")==3&&read("SelTop")==2&&read("SelLeft")==1);
        root->assign("SelHeight",VbaValue::longInteger(0));QApplication::processEvents();assert(read("SelHeight")==0&&read("SelWidth")==0&&read("SelTop")==2);
        hidden->assign("ColumnHidden",VbaValue::logical(true));QApplication::processEvents();assert(grid->model()->columnCount()==2);
        grid->setCurrentIndex(grid->model()->index(1,1));QApplication::processEvents();assert(read("SelTop")==2&&read("SelLeft")==2&&read("SelWidth")==0);
        hidden->assign("ColumnHidden",VbaValue::logical(false));QApplication::processEvents();assert(grid->model()->columnCount()==3);
        assert(root->member("CurrentRecord",{}).asNumber()==2&&!form.hasUnsavedChanges());
        bool layoutPrompt=false;QTimer dismiss;dismiss.setSingleShot(true);
        QObject::connect(&dismiss,&QTimer::timeout,&form,[&] {auto* prompt=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(prompt&&prompt->objectName()=="native-form-layout-save-prompt"&&prompt->button(QMessageBox::No));layoutPrompt=true;prompt->button(QMessageBox::No)->click();});
        dismiss.start(0);assert(form.close());dismiss.stop();
    }
    assert(q.exec("DELETE FROM main._la_objects WHERE kind='form' AND name='Native selection rectangle form'"));
    assert(q.exec("DROP TABLE native_sheet_rectangle_rows"));q.finish();
}

void testLongNativeFormDatasheetEditor(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_sheet_long_rows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Memo TEXT, Note TEXT)"));
    const QString original=QString("start-\r\n")+QString(40000,'x')+QString::fromUtf8("ö😀\n-tail");
    assert(q.prepare("INSERT INTO native_sheet_long_rows VALUES(1,?,'first')"));q.addBindValue(original);assert(q.exec());q.finish();
    assert(q.exec("INSERT INTO native_sheet_long_rows VALUES(2,'other memo','second')"));q.finish();
    NativeFormOptions options;options.defaultView=2;options.edits=true;options.additions=true;options.deletions=true;
    const QString name="Native long datasheet editor";
    const QJsonObject def{{"table","native_sheet_long_rows"},{"fields",QJsonArray{"ID","Memo","Note"}},{"form_options",options.definition()}};
    (void)nativeStoredForm(name,def,db);(void)storeNativeDesign(db,"form",name,def,std::nullopt);
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    {
        AccessFormPreview form(stored->name,stored->layout,stored->code,db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),memo=root->objectMember("Memo",{}).object;
        auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&form.property("la_form_datasheet_editable").toBool());
        const auto column=[&](QString field){for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()==field)return i;return -1;};
        assert(column("Memo")>=0&&column("Note")>=0);
        const auto cell=grid->model()->index(0,column("Memo"));assert(cell.data(Qt::EditRole).toString()==original);
        grid->setFocus();grid->setCurrentIndex(cell);QApplication::processEvents();
        grid->edit(cell);QApplication::processEvents();
        auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor));
        // Focused native editor must load the complete value before any edit.
        assert(editor->text()==original&&editor->maxLength()>=original.size());
        auto screen=makePreviewApplicationObject(form)->member("Screen",{}).object;
        auto active=screen->member("ActiveControl",{}).object;
        assert(active->member("Name",{}).asText()=="Memo"&&memo->member("Text",{}).asText()==original.toStdString());
        memo->assign("SelStart",VbaValue::integer(8));memo->assign("SelLength",VbaValue::integer(3));
        assert(editor->selectedText()=="xxx"&&memo->member("SelText",{}).asText()=="xxx");
        assert(memo->member("SelStart",{}).asNumber()==8&&memo->member("SelLength",{}).asNumber()==3);
        assert(memo->member("SelStart",{}).numericType==VbaValue::NumericType::Integer&&memo->member("SelLength",{}).numericType==VbaValue::NumericType::Integer);
        memo->assign("SelStart",VbaValue::integer(1));assert(memo->member("SelLength",{}).asNumber()==0&&memo->member("SelText",{}).kind==VbaValue::Kind::Null);
        int error=0;try{root->objectMember("Note",{}).object->member("SelStart",{});}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==2185);
        editor->setCursorPosition(editor->text().size());error=0;try{memo->member("SelStart",{});}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==6);
        editor->selectAll();error=0;try{memo->member("SelLength",{});}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==6&&memo->member("SelText",{}).asText()==original.toStdString());
        assert(!form.hasUnsavedChanges()&&memo->member("Value",{}).asText()==original.toStdString());
        for(const auto* property:{"Text","SelText"}){error=0;try{memo->assign(property,VbaValue::string("not committed"));}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251&&editor->text()==original);}
        QTest::keyClick(editor,Qt::Key_Escape);QApplication::processEvents();
        assert(memo->member("Value",{}).asText()==original.toStdString()&&!form.hasUnsavedChanges());
        assert(q.exec("SELECT Memo FROM native_sheet_long_rows WHERE ID=1")&&q.next()&&q.value(0).toString()==original);q.finish();
        grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,column("Memo")));grid->edit(grid->currentIndex());QApplication::processEvents();
        editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor)&&editor->text()==original);
        editor->setCursorPosition(editor->text().size());QTest::keyClicks(editor,"Z");assert(editor->text()==original+"Z");
        assert(memo->member("Text",{}).asText()==(original+"Z").toStdString()&&memo->member("Value",{}).asText()==original.toStdString());
        QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();
        assert(form.hasUnsavedChanges()&&memo->member("Value",{}).asText()==(original+"Z").toStdString());
        assert(q.exec("SELECT Memo FROM native_sheet_long_rows WHERE ID=1")&&q.next()&&q.value(0).toString()==original);q.finish();
        root->assign("Dirty",VbaValue::logical(false));QApplication::processEvents();
        assert(!form.hasUnsavedChanges()&&q.exec("SELECT Memo,Note FROM native_sheet_long_rows ORDER BY ID")&&q.next()&&q.value(0).toString()==original+"Z"&&q.value(1).toString()=="first"&&q.next()&&q.value(0).toString()=="other memo"&&q.value(1).toString()=="second"&&!q.next());q.finish();
        assert(form.close());
    }
    {
        AccessFormPreview reopened(stored->name,stored->layout,stored->code,db);reopened.show();reopened.resize(1000,700);QApplication::setActiveWindow(&reopened);QApplication::processEvents();
        auto* grid=reopened.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());
        int col=-1;for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()=="Memo")col=i;
        assert(col>=0&&grid->model()->index(0,col).data(Qt::EditRole).toString()==original+"Z");
        grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,col));grid->edit(grid->currentIndex());QApplication::processEvents();
        auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor)&&editor->text()==original+"Z");
        QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();assert(!reopened.hasUnsavedChanges()&&reopened.close());
        assert(q.exec("SELECT Memo,Note FROM native_sheet_long_rows ORDER BY ID")&&q.next()&&q.value(0).toString()==original+"Z"&&q.value(1).toString()=="first"&&q.next()&&q.value(0).toString()=="other memo"&&q.value(1).toString()=="second"&&!q.next());q.finish();
    }
    assert(q.exec("DELETE FROM main._la_objects WHERE kind='form' AND name='Native long datasheet editor'"));assert(q.exec("DROP TABLE native_sheet_long_rows"));q.finish();
}

void testNativeFormDatasheetZoom(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_sheet_zoom_rows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Memo TEXT, Note TEXT)"));
    const QString first=QString("head\r\n")+QString(40000,'x')+QString::fromUtf8("ö😀\nend");
    const QString second=QString("second\n")+QString(40000,'y')+QString::fromUtf8("ö😀-tail");
    assert(q.prepare("INSERT INTO native_sheet_zoom_rows VALUES(1,?,'one'),(2,?,'two')"));q.addBindValue(first);q.addBindValue(second);assert(q.exec());q.finish();
    const QString name="Native memo datasheet Zoom";
    NativeFormOptions options;options.defaultView=2;options.edits=true;options.additions=true;options.deletions=true;
    const auto definition=[&](const NativeFormOptions& o){return QJsonObject{{"table","native_sheet_zoom_rows"},{"fields",QJsonArray{"ID","Memo","Note"}},{"form_options",o.definition()}};};
    auto def=definition(options);(void)nativeStoredForm(name,def,db);(void)storeNativeDesign(db,"form",name,def,std::nullopt);
    auto stored=loadNativeStoredForm(db,name);assert(stored);
    const auto physical=[&](const QString& wanted){assert(q.exec("SELECT Memo,Note FROM native_sheet_zoom_rows ORDER BY ID")&&q.next()&&q.value(0).toString()==first&&q.value(1).toString()=="one"&&q.next()&&q.value(0).toString()==wanted&&q.value(1).toString()=="two"&&!q.next());q.finish();};
    {
        AccessFormPreview form(stored->name,stored->layout,stored->code,db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),memo=root->objectMember("Memo",{}).object,commands=makePreviewApplicationObject(form)->member("DoCmd",{}).object;
        auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&form.property("la_form_datasheet_editable").toBool());
        int col=-1;for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()=="Memo")col=i;assert(col>=0);
        const auto focusGrid=[&]{QApplication::setActiveWindow(&form);grid->setFocus();QApplication::processEvents();assert(grid->hasFocus());};
        const auto select=[&](int row){focusGrid();grid->setCurrentIndex(grid->model()->index(row,col));QApplication::processEvents();assert(root->member("CurrentRecord",{}).asNumber()==row+1);};
        const auto zoom=[&](bool keyboard,const QString& expected,bool accept,bool append){
            // Offscreen Qt may not restore the active top-level window
            // after a native modal; establish actual focus before each action.
            focusGrid();bool seen=false;QTimer timer;timer.setSingleShot(true);
            QObject::connect(&timer,&QTimer::timeout,&form,[&]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-cell-zoom");
                auto* editor=dialog->findChild<QPlainTextEdit*>("native-cell-zoom-text");assert(editor&&!editor->isReadOnly()&&editor->toPlainText()==expected);
                if(append){editor->moveCursor(QTextCursor::End);editor->insertPlainText("Z");}
                auto* buttons=dialog->findChild<QDialogButtonBox*>();assert(buttons);seen=true;buttons->button(accept?QDialogButtonBox::Ok:QDialogButtonBox::Cancel)->click();
            });
            timer.start(0);
            if(keyboard)QTest::keyClick(grid,Qt::Key_F2,Qt::ShiftModifier);
            else commands->member("RunCommand",{VbaValue::integer(179)});
            timer.stop();QApplication::processEvents();assert(seen);
        };
        select(0);QString normalized=first;normalized.replace("\r\n","\n");
        zoom(true,normalized,false,true);assert(!form.hasUnsavedChanges()&&memo->member("Value",{}).asText()==first.toStdString());physical(second);
        zoom(false,normalized,true,false);assert(!form.hasUnsavedChanges()&&memo->member("Value",{}).asText()==first.toStdString());physical(second);
        select(1);zoom(true,second,true,true);assert(form.hasUnsavedChanges()&&memo->member("Value",{}).asText()==(second+"Z").toStdString());physical(second);
        root->assign("Dirty",VbaValue::logical(false));QApplication::processEvents();assert(!form.hasUnsavedChanges());physical(second+"Z");
        // A programmatic selection change during the modal must never
        // cause the edited text to be stored in a different record.
        select(0);bool seen=false;QTimer timer;timer.setSingleShot(true);
        QObject::connect(&timer,&QTimer::timeout,&form,[&]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-cell-zoom");
            auto* editor=dialog->findChild<QPlainTextEdit*>("native-cell-zoom-text");assert(editor&&editor->toPlainText()==normalized);editor->moveCursor(QTextCursor::End);editor->insertPlainText("wrong row");
            grid->setCurrentIndex(grid->model()->index(1,col));seen=true;dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
        });
        timer.start(0);int error=0;try{commands->member("RunCommand",{VbaValue::integer(179)});}catch(const VbaRuntimeError& failure){error=failure.number;}timer.stop();QApplication::processEvents();
        assert(seen&&error==2501&&!form.hasUnsavedChanges());physical(second+"Z");assert(form.close());
    }
    options.recordsetType=2;const QString readOnlyName="Native memo snapshot Zoom";def=definition(options);(void)nativeStoredForm(readOnlyName,def,db);(void)storeNativeDesign(db,"form",readOnlyName,def,std::nullopt);stored=loadNativeStoredForm(db,readOnlyName);assert(stored);
    {
        AccessFormPreview snapshot(stored->name,stored->layout,stored->code,db);snapshot.show();snapshot.resize(1000,700);QApplication::setActiveWindow(&snapshot);QApplication::processEvents();
        auto* grid=snapshot.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&!snapshot.property("la_form_datasheet_editable").toBool());
        int col=-1;for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()=="Memo")col=i;assert(col>=0);
        grid->setCurrentIndex(grid->model()->index(1,col));grid->setFocus();QApplication::processEvents();
        bool seen=false;QTimer timer;timer.setSingleShot(true);
        QObject::connect(&timer,&QTimer::timeout,&snapshot,[&]{auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-cell-zoom");auto* editor=dialog->findChild<QPlainTextEdit*>("native-cell-zoom-text");assert(editor&&editor->isReadOnly()&&editor->toPlainText()==second+"Z");seen=true;dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Close)->click();});
        timer.start(0);QTest::keyClick(grid,Qt::Key_F2,Qt::ShiftModifier);timer.stop();QApplication::processEvents();assert(seen&&!snapshot.hasUnsavedChanges()&&snapshot.close());physical(second+"Z");
    }
    assert(q.exec("DELETE FROM main._la_objects WHERE kind='form' AND name IN ('Native memo datasheet Zoom','Native memo snapshot Zoom')"));assert(q.exec("DROP TABLE native_sheet_zoom_rows"));q.finish();
}

void testNativeFormDatasheetEditorZoom(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_sheet_editor_zoom_rows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Memo TEXT, Note TEXT)"));
    const QString original=QString("head\n")+QString(40000,'x')+QString::fromUtf8("ö😀-tail");
    assert(q.prepare("INSERT INTO native_sheet_editor_zoom_rows VALUES(1,?,'one')"));q.addBindValue(original);assert(q.exec());q.finish();
    assert(q.exec("INSERT INTO native_sheet_editor_zoom_rows VALUES(2,'other memo','two')"));q.finish();
    NativeFormOptions options;options.defaultView=2;options.edits=true;options.additions=true;options.deletions=true;
    const QString name="Native editor Memo Zoom";
    const QJsonObject def{{"table","native_sheet_editor_zoom_rows"},{"fields",QJsonArray{"ID","Memo","Note"}},{"form_options",options.definition()}};
    (void)nativeStoredForm(name,def,db);(void)storeNativeDesign(db,"form",name,def,std::nullopt);
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    const auto physical=[&](const QString& wanted){assert(q.exec("SELECT Memo,Note FROM native_sheet_editor_zoom_rows ORDER BY ID")&&q.next()&&q.value(0).toString()==wanted&&q.value(1).toString()=="one"&&q.next()&&q.value(0).toString()=="other memo"&&q.value(1).toString()=="two"&&!q.next());q.finish();};
    {
        AccessFormPreview form(stored->name,stored->layout,stored->code,db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),memo=root->objectMember("Memo",{}).object,commands=makePreviewApplicationObject(form)->member("DoCmd",{}).object;
        auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&form.property("la_form_datasheet_editable").toBool());
        int col=-1;for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()=="Memo")col=i;assert(col>=0);
        const auto open=[&]{
            QApplication::setActiveWindow(&form);grid->setCurrentIndex(grid->model()->index(0,col));grid->setFocus();grid->edit(grid->currentIndex());QApplication::processEvents();
            auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor)&&editor->text()==original);return QPointer<QLineEdit>(editor);
        };
        auto editor=open();editor->setCursorPosition(editor->text().size());QTest::keyClicks(editor,"A");assert(editor->text()==original+"A"&&memo->member("Text",{}).asText()==(original+"A").toStdString()&&memo->member("Value",{}).asText()==original.toStdString());physical(original);
        const auto zoom=[&](bool keyboard,const QString& expected,bool accept){
            QApplication::setActiveWindow(&form);assert(editor);editor->setFocus();QApplication::processEvents();assert(editor->hasFocus());
            const QPointer<QLineEdit> before=editor;const auto cell=grid->currentIndex();
            bool seen=false;QTimer timer;timer.setSingleShot(true);
            QObject::connect(&timer,&QTimer::timeout,&form,[&]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-cell-zoom");
                auto* large=dialog->findChild<QPlainTextEdit*>("native-cell-zoom-text");assert(large&&!large->isReadOnly()&&large->toPlainText()==expected);
                // Opening Zoom must not commit the underlying delegate's
                // previous editor draft into the bound form record.
                assert(before&&before->text()==expected&&memo->member("Value",{}).asText()==original.toStdString());physical(original);
                large->moveCursor(QTextCursor::End);large->insertPlainText("Z");
                seen=true;dialog->findChild<QDialogButtonBox*>()->button(accept?QDialogButtonBox::Ok:QDialogButtonBox::Cancel)->click();
            });
            timer.start(0);
            if(keyboard)QTest::keyClick(editor,Qt::Key_F2,Qt::ShiftModifier);
            else commands->member("RunCommand",{VbaValue::integer(179)});
            timer.stop();QApplication::processEvents();assert(seen&&editor&&editor==before&&editor->isVisible()&&grid->currentIndex()==cell);
            QApplication::setActiveWindow(&form);editor->setFocus();QApplication::processEvents();assert(editor->hasFocus());
            const auto draft=accept?expected+"Z":expected;
            assert(editor->text()==draft&&memo->member("Text",{}).asText()==draft.toStdString()&&memo->member("Value",{}).asText()==original.toStdString());physical(original);
        };
        zoom(true,original+"A",false);zoom(false,original+"A",true);
        QTest::keyClick(editor,Qt::Key_Escape);QApplication::processEvents();assert(memo->member("Value",{}).asText()==original.toStdString()&&!form.hasUnsavedChanges());physical(original);
        editor=open();editor->setCursorPosition(editor->text().size());QTest::keyClicks(editor,"B");zoom(true,original+"B",true);
        QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();
        assert(form.hasUnsavedChanges()&&memo->member("Value",{}).asText()==(original+"BZ").toStdString());physical(original);
        root->assign("Dirty",VbaValue::logical(false));QApplication::processEvents();assert(!form.hasUnsavedChanges());physical(original+"BZ");
        // Even while a real editor is open, a changed active record must
        // invalidate the Zoom result rather than write into another cell.
        QApplication::setActiveWindow(&form);grid->setCurrentIndex(grid->model()->index(0,col));grid->setFocus();grid->edit(grid->currentIndex());QApplication::processEvents();
        editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&editor->text()==original+"BZ");
        bool seen=false;QTimer timer;timer.setSingleShot(true);
        QObject::connect(&timer,&QTimer::timeout,&form,[&]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-cell-zoom");
            auto* large=dialog->findChild<QPlainTextEdit*>("native-cell-zoom-text");assert(large&&large->toPlainText()==original+"BZ");
            large->moveCursor(QTextCursor::End);large->insertPlainText("wrong");
            grid->setCurrentIndex(grid->model()->index(1,col));seen=true;dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
        });
        timer.start(0);int error=0;try{commands->member("RunCommand",{VbaValue::integer(179)});}catch(const VbaRuntimeError& failure){error=failure.number;}timer.stop();QApplication::processEvents();
        assert(seen&&error==2501&&!form.hasUnsavedChanges());physical(original+"BZ");assert(form.close());
    }
    assert(q.exec("DELETE FROM main._la_objects WHERE kind='form' AND name='Native editor Memo Zoom'"));assert(q.exec("DROP TABLE native_sheet_editor_zoom_rows"));q.finish();
}

void testNativeFormDatasheetF2(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_sheet_f2_rows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Other TEXT, Qty INTEGER4)"));
    assert(q.exec("INSERT INTO native_sheet_f2_rows VALUES(1,'first','one',1),(2,'second','two',2)"));q.finish();
    NativeFormOptions options;options.defaultView=2;options.edits=true;options.additions=true;options.deletions=true;
    const QString name="Native F2 datasheet editor";
    const QJsonObject def{{"table","native_sheet_f2_rows"},{"fields",QJsonArray{"ID","Note","Other","Qty"}},{"form_options",options.definition()}};
    (void)nativeStoredForm(name,def,db);(void)storeNativeDesign(db,"form",name,def,std::nullopt);
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    {
        AccessFormPreview form(stored->name,stored->layout,stored->code,db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),note=root->objectMember("Note",{}).object;
        auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&form.property("la_form_datasheet_editable").toBool());
        const auto column=[&](QString field){for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()==field)return i;return -1;};
        const int col=column("Note"),qtyCol=column("Qty");assert(col>=0&&qtyCol>=0);
        grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,col));QApplication::processEvents();assert(grid->hasFocus());
        QTest::keyClick(grid,Qt::Key_F2);QApplication::processEvents();
        auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor));
        assert(!editor->hasSelectedText()&&editor->cursorPosition()==editor->text().size());
        QTest::keyClicks(editor,"Z");assert(editor->text()=="firstZ"&&note->member("Value",{}).asText()=="first");
        QTest::keyClick(editor,Qt::Key_F2);QApplication::processEvents();
        assert(grid->hasFocus()&&grid->currentIndex()==grid->model()->index(0,col)&&form.hasUnsavedChanges()&&note->member("Value",{}).asText()=="firstZ");
        const auto physical=[&](const QString& wanted,int qty){assert(q.exec("SELECT Note,Qty FROM native_sheet_f2_rows ORDER BY ID")&&q.next()&&q.value(0).toString()==wanted&&q.value(1).toInt()==qty&&q.next()&&q.value(0).toString()=="second"&&q.value(1).toInt()==2&&!q.next());q.finish();};
        physical("first",1);
        // F2 on a typed invalid draft must not treat a repeated identical
        // raw value as valid or leave the active editor.
        grid->setCurrentIndex(grid->model()->index(0,qtyCol));QTest::keyClick(grid,Qt::Key_F2);QApplication::processEvents();
        editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor)&&!editor->hasSelectedText()&&editor->cursorPosition()==editor->text().size());
        editor->selectAll();QTest::keyClicks(editor,"bad");assert(editor->text()=="bad");
        const QPointer<QLineEdit> invalidEditor(editor);
        for(int i=0;i<2;++i){QTest::keyClick(editor,Qt::Key_F2);QApplication::processEvents();assert(invalidEditor&&invalidEditor->isVisible()&&invalidEditor->hasFocus()&&invalidEditor->text()=="bad"&&grid->currentIndex()==grid->model()->index(0,qtyCol));physical("first",1);}
        editor->selectAll();QTest::keyClicks(editor,"12");QTest::keyClick(editor,Qt::Key_F2);QApplication::processEvents();
        assert(grid->hasFocus()&&grid->currentIndex()==grid->model()->index(0,qtyCol)&&root->item("Qty").asNumber()==12&&note->member("Value",{}).asText()=="firstZ"&&form.hasUnsavedChanges());physical("first",1);
        root->assign("Dirty",VbaValue::logical(false));QApplication::processEvents();assert(!form.hasUnsavedChanges());physical("firstZ",12);
        grid->setCurrentIndex(grid->model()->index(0,column("ID")));QTest::keyClick(grid,Qt::Key_F2);QApplication::processEvents();assert(grid->hasFocus()&&!form.hasUnsavedChanges());
        assert(form.close());
    }
    assert(q.exec("DELETE FROM main._la_objects WHERE kind='form' AND name='Native F2 datasheet editor'"));assert(q.exec("DROP TABLE native_sheet_f2_rows"));q.finish();
}

void testNativeFormDatasheetEscape(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_sheet_escape_rows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Other TEXT, Qty INTEGER4)"));
    assert(q.exec("INSERT INTO native_sheet_escape_rows VALUES(1,'first','one',1),(2,'second','two',2)"));q.finish();
    NativeFormOptions options;options.defaultView=2;options.edits=true;options.additions=true;options.deletions=true;
    const QString name="Native Escape datasheet editor";
    const QJsonObject def{{"table","native_sheet_escape_rows"},{"fields",QJsonArray{"ID","Note","Other","Qty"}},{"form_options",options.definition()}};
    (void)nativeStoredForm(name,def,db);(void)storeNativeDesign(db,"form",name,def,std::nullopt);
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    {
        AccessFormPreview form(stored->name,stored->layout,stored->code,db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),note=root->objectMember("Note",{}).object;
        auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&form.property("la_form_datasheet_editable").toBool());
        const auto column=[&](QString field){for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()==field)return i;return -1;};
        const int col=column("Note"),qtyCol=column("Qty");assert(col>=0&&qtyCol>=0);
        grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,col));QApplication::processEvents();assert(grid->hasFocus());
        QTest::keyClick(grid,Qt::Key_F2);QApplication::processEvents();
        auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor));
        assert(!editor->hasSelectedText()&&editor->cursorPosition()==editor->text().size());
        QTest::keyClicks(editor,"Z");assert(editor->text()=="firstZ"&&note->member("Value",{}).asText()=="first");
        QTest::keyClick(editor,Qt::Key_F2);QApplication::processEvents();
        assert(grid->hasFocus()&&grid->currentIndex()==grid->model()->index(0,col)&&form.hasUnsavedChanges()&&note->member("Value",{}).asText()=="firstZ");
        const auto physical=[&](const QString& wanted,int qty){assert(q.exec("SELECT Note,Qty FROM native_sheet_escape_rows ORDER BY ID")&&q.next()&&q.value(0).toString()==wanted&&q.value(1).toInt()==qty&&q.next()&&q.value(0).toString()=="second"&&q.value(1).toInt()==2&&!q.next());q.finish();};
        physical("first",1);
        // F2 on a typed invalid draft must not treat a repeated identical
        // raw value as valid or leave the active editor.
        grid->setCurrentIndex(grid->model()->index(0,qtyCol));QTest::keyClick(grid,Qt::Key_F2);QApplication::processEvents();
        editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor)&&!editor->hasSelectedText()&&editor->cursorPosition()==editor->text().size());
        editor->selectAll();QTest::keyClicks(editor,"bad");assert(editor->text()=="bad");
        const QPointer<QLineEdit> invalidEditor(editor);
        for(int i=0;i<2;++i){QTest::keyClick(editor,Qt::Key_F2);QApplication::processEvents();assert(invalidEditor&&invalidEditor->isVisible()&&invalidEditor->hasFocus()&&invalidEditor->text()=="bad"&&grid->currentIndex()==grid->model()->index(0,qtyCol));physical("first",1);}
        QTest::keyClick(editor,Qt::Key_Escape);QApplication::processEvents();
        assert(grid->hasFocus()&&grid->model()->index(0,qtyCol).data(Qt::EditRole).toString()=="1"&&note->member("Value",{}).asText()=="firstZ"&&form.hasUnsavedChanges());physical("first",1);
        QTest::keyClick(grid,Qt::Key_Escape);QApplication::processEvents();
        assert(!form.hasUnsavedChanges()&&note->member("Value",{}).asText()=="first"&&root->item("Qty").asNumber()==1);physical("first",1);
        // Escape restores the field's prior accepted draft, not always
        // the database value. A second record-level undo would revert both.
        const auto openQty=[&](const QString& input){
            grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,qtyCol));QTest::keyClick(grid,Qt::Key_F2);QApplication::processEvents();
            auto* entry=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(entry&&grid->isAncestorOf(entry));entry->selectAll();QTest::keyClicks(entry,input);return QPointer<QLineEdit>(entry);
        };
        auto qtyEditor=openQty("7");QTest::keyClick(qtyEditor,Qt::Key_F2);QApplication::processEvents();assert(root->item("Qty").asNumber()==7&&form.hasUnsavedChanges());physical("first",1);
        qtyEditor=openQty("9");QTest::keyClick(qtyEditor,Qt::Key_Escape);QApplication::processEvents();assert(root->item("Qty").asNumber()==7&&form.hasUnsavedChanges());physical("first",1);
        qtyEditor=openQty("bad");QTest::keyClick(qtyEditor,Qt::Key_F2);QApplication::processEvents();assert(qtyEditor&&qtyEditor->hasFocus());
        QTest::keyClick(qtyEditor,Qt::Key_Escape);QApplication::processEvents();assert(grid->hasFocus()&&root->item("Qty").asNumber()==7&&form.hasUnsavedChanges());physical("first",1);
        root->assign("Dirty",VbaValue::logical(false));QApplication::processEvents();assert(!form.hasUnsavedChanges());physical("first",7);
        assert(form.close());
    }
    assert(q.exec("DELETE FROM main._la_objects WHERE kind='form' AND name='Native Escape datasheet editor'"));assert(q.exec("DROP TABLE native_sheet_escape_rows"));q.finish();
}


void testNativeFormDatasheetShiftEnter(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_sheet_shift_enter_rows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Other TEXT, Qty INTEGER4 CHECK(Qty<100))"));
    assert(q.exec("INSERT INTO native_sheet_shift_enter_rows VALUES(1,'first','one',1),(2,'second','two',2)"));q.finish();
    NativeFormOptions options;options.defaultView=2;options.edits=true;options.additions=true;options.deletions=true;
    const QString name="Native Shift Enter datasheet";
    const QJsonObject def{{"table","native_sheet_shift_enter_rows"},{"fields",QJsonArray{"ID","Note","Other","Qty"}},{"form_options",options.definition()}};
    (void)nativeStoredForm(name,def,db);(void)storeNativeDesign(db,"form",name,def,std::nullopt);
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    {
        AccessFormPreview form(stored->name,stored->layout,stored->code,db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),note=root->objectMember("Note",{}).object;
        auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&form.property("la_form_datasheet_editable").toBool());
        const auto column=[&](QString field){for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()==field)return i;return -1;};
        const int col=column("Note"),qtyCol=column("Qty");assert(col>=0&&qtyCol>=0);
        grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,col));QApplication::processEvents();assert(grid->hasFocus());
        QTest::keyClick(grid,Qt::Key_F2);QApplication::processEvents();
        auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor));
        assert(!editor->hasSelectedText()&&editor->cursorPosition()==editor->text().size());
        QTest::keyClicks(editor,"Z");assert(editor->text()=="firstZ"&&note->member("Value",{}).asText()=="first");
        QTest::keyClick(editor,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
        const auto physical=[&](const QString& wanted,int qty){assert(q.exec("SELECT Note,Qty FROM native_sheet_shift_enter_rows ORDER BY ID")&&q.next()&&q.value(0).toString()==wanted&&q.value(1).toInt()==qty&&q.next()&&q.value(0).toString()=="second"&&q.value(1).toInt()==2&&!q.next());q.finish();};
        assert(!form.hasUnsavedChanges()&&grid->hasFocus()&&grid->currentIndex()==grid->model()->index(0,col)&&root->member("CurrentRecord",{}).asNumber()==1);physical("firstZ",1);
        const auto open=[&](int column,const QString& input){
            grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,column));QTest::keyClick(grid,Qt::Key_F2);QApplication::processEvents();
            auto* entry=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(entry&&grid->isAncestorOf(entry));entry->selectAll();QTest::keyClicks(entry,input);return QPointer<QLineEdit>(entry);
        };
        auto entry=open(col,"second draft");QTest::keyClick(entry,Qt::Key_F2);QApplication::processEvents();assert(form.hasUnsavedChanges()&&grid->hasFocus());physical("firstZ",1);
        QTest::keyClick(grid,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();assert(!form.hasUnsavedChanges()&&grid->currentIndex()==grid->model()->index(0,col));physical("second draft",1);
        entry=open(col,"third draft");QTest::keyClick(entry,Qt::Key_F2);QApplication::processEvents();assert(note->member("Value",{}).asText()=="third draft"&&form.hasUnsavedChanges());
        entry=open(qtyCol,"bad");
        for(int i=0;i<2;++i){QTest::keyClick(entry,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
            assert(entry&&entry->isVisible()&&entry->hasFocus()&&entry->text()=="bad"&&root->member("CurrentRecord",{}).asNumber()==1);physical("second draft",1);}
        entry->selectAll();QTest::keyClicks(entry,"12");QTest::keyClick(entry,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
        assert(!form.hasUnsavedChanges()&&grid->hasFocus()&&grid->currentIndex()==grid->model()->index(0,qtyCol)&&root->member("CurrentRecord",{}).asNumber()==1);physical("third draft",12);
        // A valid typed number can still violate a physical record rule.
        // Shift+Enter must use the ordinary record boundary, not navigate.
        entry=open(qtyCol,"150");QTest::keyClick(entry,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
        assert(form.hasUnsavedChanges()&&root->item("Qty").asNumber()==150&&root->member("CurrentRecord",{}).asNumber()==1);physical("third draft",12);
        entry=open(qtyCol,"13");QTest::keyClick(entry,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
        assert(!form.hasUnsavedChanges()&&grid->currentIndex()==grid->model()->index(0,qtyCol));physical("third draft",13);
        // Existing normal insertion machinery owns the AutoNumber and
        // new-record state when the keyboard saves the new slot.
        assert(grid->model()->rowCount()==3);grid->setCurrentIndex(grid->model()->index(2,col));grid->setFocus();QApplication::processEvents();assert(root->member("NewRecord",{}).truthy());
        QTest::keyClick(grid,Qt::Key_F2);QApplication::processEvents();entry=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(entry&&grid->isAncestorOf(entry));QTest::keyClicks(entry,"new row");
        QTest::keyClick(entry,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
        assert(!form.hasUnsavedChanges()&&q.exec("SELECT ID,Note,Qty FROM native_sheet_shift_enter_rows ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toString()=="third draft"&&q.value(2).toInt()==13&&q.next()&&q.value(0).toInt()==2&&q.value(1).toString()=="second"&&q.value(2).toInt()==2&&q.next()&&q.value(0).toInt()==3&&q.value(1).toString()=="new row"&&q.value(2).isNull()&&!q.next());q.finish();
        assert(form.close());
    }
    assert(q.exec("DELETE FROM main._la_objects WHERE kind='form' AND name='Native Shift Enter datasheet'"));assert(q.exec("DROP TABLE native_sheet_shift_enter_rows"));q.finish();
}


void testNativeFormDatasheetRepeatPrevious(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_sheet_repeat_rows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Qty INTEGER4)"));
    const QString first=QString("head\r\n")+QString(40000,'x')+QString::fromUtf8("ö😀-tail");
    assert(q.prepare("INSERT INTO native_sheet_repeat_rows VALUES(1,?,7)"));q.addBindValue(first);assert(q.exec());q.finish();
    assert(q.exec("INSERT INTO native_sheet_repeat_rows VALUES(2,'second',2),(3,NULL,3),(4,'fourth',4),(5,'',5),(6,'sixth',6)"));q.finish();
    NativeFormOptions options;options.defaultView=2;options.edits=true;options.additions=true;options.deletions=true;
    const QString name="Native repeat field datasheet";
    const QJsonObject def{{"table","native_sheet_repeat_rows"},{"fields",QJsonArray{"ID","Note","Qty"}},{"form_options",options.definition()}};
    (void)nativeStoredForm(name,def,db);(void)storeNativeDesign(db,"form",name,def,std::nullopt);
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    {
        AccessFormPreview form(stored->name,stored->layout,stored->code,db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),note=root->objectMember("Note",{}).object;
        auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&form.property("la_form_datasheet_editable").toBool());
        const auto column=[&](QString field){for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()==field)return i;return -1;};
        const int col=column("Note"),qtyCol=column("Qty");assert(col>=0&&qtyCol>=0);
        const auto select=[&](int row,int field){grid->setFocus();grid->setCurrentIndex(grid->model()->index(row,field));QApplication::processEvents();assert(grid->hasFocus());};
        const auto repeat=[&]{QTest::keyClick(grid,Qt::Key_Apostrophe,Qt::ControlModifier);QApplication::processEvents();assert(grid->hasFocus());};
        const auto save=[&]{QTest::keyClick(grid,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();assert(!form.hasUnsavedChanges());};
        const auto storedNote=[&](int id){assert(q.prepare("SELECT Note FROM native_sheet_repeat_rows WHERE ID=?"));q.addBindValue(id);assert(q.exec()&&q.next());const auto value=q.value(0);assert(!q.next());q.finish();return value;};
        select(0,col);repeat();assert(!form.hasUnsavedChanges()&&root->member("CurrentRecord",{}).asNumber()==1&&note->member("Value",{}).asText()==first.toStdString());
        select(1,col);repeat();assert(note->member("Value",{}).asText()==first.toStdString()&&form.hasUnsavedChanges()&&root->member("CurrentRecord",{}).asNumber()==2);assert(storedNote(2).toString()=="second");
        select(1,qtyCol);repeat();assert(root->item("Qty").asNumber()==7&&note->member("Value",{}).asText()==first.toStdString());save();assert(storedNote(2).toString()==first);
        select(3,col);repeat();assert(note->member("Value",{}).kind==VbaValue::Kind::Null&&form.hasUnsavedChanges()&&storedNote(4).toString()=="fourth");save();assert(storedNote(4).isNull());
        select(5,col);repeat();assert(note->member("Value",{}).kind==VbaValue::Kind::Text&&note->member("Value",{}).asText().empty()&&form.hasUnsavedChanges());save();assert(!storedNote(6).isNull()&&storedNote(6).toString().isEmpty());
        select(6,col);assert(root->member("NewRecord",{}).truthy());repeat();assert(note->member("Value",{}).kind==VbaValue::Kind::Text&&note->member("Value",{}).asText().empty());save();assert(!storedNote(7).isNull()&&storedNote(7).toString().isEmpty());
        assert(q.exec("SELECT ID,Note,Qty FROM native_sheet_repeat_rows ORDER BY ID"));for(int id=1;id<=7;++id){
            assert(q.next()&&q.value(0).toInt()==id);
            if(id==1||id==2)assert(q.value(1).toString()==first&&q.value(2).toInt()==7);
            else if(id==3||id==4)assert(q.value(1).isNull()&&q.value(2).toInt()==id);
            else {assert(!q.value(1).isNull()&&q.value(1).toString().isEmpty());if(id==7)assert(q.value(2).isNull());else assert(q.value(2).toInt()==id);}
        }assert(!q.next());q.finish();
        assert(form.close());
    }
    assert(q.exec("DELETE FROM main._la_objects WHERE kind='form' AND name='Native repeat field datasheet'"));assert(q.exec("DROP TABLE native_sheet_repeat_rows"));q.finish();
}


void testNativeFormDatasheetClockKeys(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_sheet_clock_rows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Stamp DATETIME)"));
    assert(q.exec("INSERT INTO native_sheet_clock_rows VALUES(1,'first','2000-01-01 03:04:05'),(2,'second',NULL)"));q.finish();
    NativeFormOptions options;options.defaultView=2;options.edits=true;options.additions=true;options.deletions=true;
    const QString name="Native clock keys datasheet";
    const QJsonObject def{{"table","native_sheet_clock_rows"},{"fields",QJsonArray{"ID","Note","Stamp"}},{"form_options",options.definition()}};
    (void)nativeStoredForm(name,def,db);(void)storeNativeDesign(db,"form",name,def,std::nullopt);
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    {
        AccessFormPreview form(stored->name,stored->layout,stored->code,db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form);auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&form.property("la_form_datasheet_editable").toBool());
        const auto column=[&](QString name){for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()==name)return i;return -1;};
        const int col=column("Note"),stamp=column("Stamp"),id=column("ID");assert(col>=0&&stamp>=0&&id>=0);
        const auto select=[&](int row,int field){grid->setFocus();grid->setCurrentIndex(grid->model()->index(row,field));QApplication::processEvents();assert(grid->hasFocus());};
        const auto field=[&]{auto* e=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(e&&grid->isAncestorOf(e));return e;};
        const auto physical=[&](const QString& note,const QVariant& stampValue){assert(q.exec("SELECT ID,Note,Stamp FROM native_sheet_clock_rows ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toString()=="first"&&q.value(2).toString()=="2000-01-01 03:04:05"&&q.next()&&q.value(0).toInt()==2&&q.value(1).toString()==note);if(stampValue.isNull())assert(q.value(2).isNull());else assert(q.value(2).toString()==stampValue.toString());assert(!q.next());q.finish();};
        select(1,id);QTest::keyClick(grid,Qt::Key_Semicolon,Qt::ControlModifier);assert(grid->hasFocus()&&!form.hasUnsavedChanges());physical("second",{});
        select(1,col);assert(root->member("CurrentRecord",{}).asNumber()==2);
        auto before=QDate::currentDate();QTest::keyClick(grid,Qt::Key_Semicolon,Qt::ControlModifier);QApplication::processEvents();
        auto* editor=field();auto date=editor->text();assert((date==before.toString(Qt::ISODate)||date==QDate::currentDate().toString(Qt::ISODate))&&!form.hasUnsavedChanges());physical("second",{});
        QTest::keyClick(editor,Qt::Key_Escape);QApplication::processEvents();assert(!form.hasUnsavedChanges());physical("second",{});
        select(1,col);QTest::keyClick(grid,Qt::Key_Semicolon,Qt::ControlModifier);editor=field();date=editor->text();
        QTest::keyClick(editor,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();assert(!form.hasUnsavedChanges()&&root->member("CurrentRecord",{}).asNumber()==2);physical(date,{});
        select(1,col);QTest::keyClick(grid,Qt::Key_F2);editor=field();editor->setText("prefix-suffix");editor->setSelection(7,6);QTest::keyClick(editor,Qt::Key_Colon,Qt::ControlModifier|Qt::ShiftModifier);
        const auto timeText=editor->text();assert(timeText.startsWith("prefix-")&&QTime::fromString(timeText.mid(7),"HH:mm:ss").isValid()&&!form.hasUnsavedChanges());physical(date,{});
        QTest::keyClick(editor,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();assert(!form.hasUnsavedChanges());physical(timeText,{});
        select(1,stamp);QTest::keyClick(grid,Qt::Key_Semicolon,Qt::ControlModifier);editor=field();const auto date2=editor->text();assert(QDate::fromString(date2,Qt::ISODate).isValid());physical(timeText,{});
        QTest::keyClick(editor,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();assert(!form.hasUnsavedChanges());physical(timeText,date2+" 00:00:00");
        select(1,stamp);QTest::keyClick(grid,Qt::Key_F2);editor=field();editor->selectAll();QTest::keyClick(editor,Qt::Key_Semicolon,Qt::ControlModifier|Qt::ShiftModifier);auto time2=editor->text();assert(QTime::fromString(time2,"HH:mm:ss").isValid());physical(timeText,date2+" 00:00:00");
        QTest::keyClick(editor,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();assert(!form.hasUnsavedChanges());physical(timeText,"1899-12-30 "+time2);
        assert(form.close());
    }
    assert(q.exec("DELETE FROM main._la_objects WHERE kind='form' AND name='Native clock keys datasheet'"));assert(q.exec("DROP TABLE native_sheet_clock_rows"));q.finish();
}

void testNativeFormDatasheetNewlineKey(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_sheet_refresh_rows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Qty INTEGER4)"));
    assert(q.exec("INSERT INTO native_sheet_refresh_rows VALUES(1,'first',1),(2,'second',2)"));q.finish();
    NativeFormOptions options;options.defaultView=2;options.edits=true;options.additions=true;options.deletions=true;
    const QString name="Native refresh keys datasheet";
    const QJsonObject def{{"table","native_sheet_refresh_rows"},{"fields",QJsonArray{"ID","Note","Qty"}},{"form_options",options.definition()}};
    (void)nativeStoredForm(name,def,db);(void)storeNativeDesign(db,"form",name,def,std::nullopt);
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    {
        AccessFormPreview form(stored->name,stored->layout,stored->code,db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form);auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&form.property("la_form_datasheet_editable").toBool());
        int col=-1;for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()=="Note")col=i;assert(col>=0);
        grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,col));QApplication::processEvents();assert(grid->hasFocus()&&grid->model()->rowCount()==3);
        assert(q.exec("UPDATE native_sheet_refresh_rows SET Note='external' WHERE ID=1"));assert(q.exec("INSERT INTO native_sheet_refresh_rows VALUES(3,'third',3)"));q.finish();
        QTest::keyClick(grid,Qt::Key_F9,Qt::ShiftModifier);QApplication::processEvents();
        const auto initial=grid->model()->index(0,col).data().toString();assert(grid->model()->rowCount()==4&&initial=="external"&&!form.hasUnsavedChanges());
        grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,col));QApplication::processEvents();QTest::keyClick(grid,Qt::Key_F2);auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor));
        const auto physical=[&](const QString& wanted){assert(q.exec("SELECT ID,Note,Qty FROM native_sheet_refresh_rows ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toString()==wanted&&q.value(2).toInt()==1&&q.next()&&q.value(0).toInt()==2&&q.value(1).toString()=="second"&&q.value(2).toInt()==2&&q.next()&&q.value(0).toInt()==3&&q.value(1).toString()=="third"&&q.value(2).toInt()==3&&!q.next());q.finish();};
        QPointer<QLineEdit> guarded(editor);QTest::keyClick(editor,Qt::Key_Return,Qt::ControlModifier);QApplication::processEvents();assert(guarded&&guarded->hasFocus()&&guarded->text()==initial+"\r\n"&&!form.hasUnsavedChanges());physical(initial);
        QTest::keyClick(editor,Qt::Key_Escape);QApplication::processEvents();assert(!form.hasUnsavedChanges());physical(initial);
        grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,col));QApplication::processEvents();QTest::keyClick(grid,Qt::Key_F2);editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor));
        editor->setSelection(2,3);QTest::keyClick(editor,Qt::Key_Enter,Qt::ControlModifier);const auto wanted=initial.left(2)+"\r\n"+initial.mid(5);assert(editor->hasFocus()&&editor->text()==wanted&&!form.hasUnsavedChanges());physical(initial);
        QTest::keyClick(editor,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();assert(!form.hasUnsavedChanges()&&root->member("CurrentRecord",{}).asNumber()==1);physical(wanted);
        int qty=-1;for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()=="Qty")qty=i;assert(qty>=0);
        grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,qty));QApplication::processEvents();QTest::keyClick(grid,Qt::Key_F2);editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&editor->text()=="1");
        QTest::keyClick(editor,Qt::Key_Return,Qt::ControlModifier);QApplication::processEvents();assert(editor->hasFocus()&&editor->text()=="1"&&!form.hasUnsavedChanges());QTest::keyClick(editor,Qt::Key_Escape);physical(wanted);
        assert(form.close());
    }
    assert(q.exec("DELETE FROM main._la_objects WHERE kind='form' AND name='Native refresh keys datasheet'"));assert(q.exec("DROP TABLE native_sheet_refresh_rows"));q.finish();
}

void testNativeEnterKeyBehavior(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_enter_behavior_rows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Other TEXT)"));assert(q.exec("INSERT INTO native_enter_behavior_rows VALUES(1,'first','one'),(2,'second','two')"));q.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="native_enter_behavior_rows"
DefaultView =0
Begin TextBox
EnterKeyBehavior = NotDefault
End
Begin Section
Begin TextBox
Name ="Note"
ControlSource ="Note"
Width =3000
Height =500
TabIndex =0
End
Begin TextBox
Name ="Other"
ControlSource ="Other"
Top =600
Width =3000
Height =500
EnterKeyBehavior =0
TabIndex =1
End
End
End
)FORM";
    auto parsed=parseAccessFormLayout(QString::fromUtf8(source));assert(parsed.controls.size()==2&&parsed.controls[0].name=="Note"&&parsed.controls[0].enterKeyBehavior&&!parsed.controls[1].enterKeyBehavior);
    const auto physical=[&](const QString& wanted){assert(q.exec("SELECT ID,Note,Other FROM native_enter_behavior_rows ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toString()==wanted&&q.value(2).toString()=="one"&&q.next()&&q.value(0).toInt()==2&&q.value(1).toString()=="second"&&q.value(2).toString()=="two"&&!q.next());q.finish();};
    {
        AccessFormPreview form("Native Enter behavior form",source,{},db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),no=root->objectMember("Note",{}).object,other=root->objectMember("Other",{}).object;assert(no->member("EnterKeyBehavior",{}).truthy()&&!other->member("EnterKeyBehavior",{}).truthy());
        auto* note=form.findChild<QLineEdit*>("access-control-Note");assert(note);note->setFocus();QApplication::processEvents();note->setCursorPosition(note->text().size());
        QTest::keyClick(note,Qt::Key_Return);QApplication::processEvents();assert(note->hasFocus()&&note->text()=="first\r\n"&&form.hasUnsavedChanges());physical("first");
        QTest::keyClick(note,Qt::Key_Escape);assert(note->text()=="first"&&!form.hasUnsavedChanges());physical("first");
        no->assign("EnterKeyBehavior",VbaValue::logical(false));assert(!no->member("EnterKeyBehavior",{}).truthy());note->setFocus();QApplication::processEvents();QTest::keyClick(note,Qt::Key_Return);QApplication::processEvents();assert(note->text()=="first"&&!form.hasUnsavedChanges());physical("first");
        no->assign("EnterKeyBehavior",VbaValue::logical(true));note->setFocus();QApplication::processEvents();note->setCursorPosition(note->text().size());QTest::keyClick(note,Qt::Key_Enter);QTest::keyClick(note,Qt::Key_Return,Qt::ShiftModifier);assert(!form.hasUnsavedChanges());physical("first\r\n");
        assert(form.close());
    }
    {
        QByteArray sheetSource=source;sheetSource.replace("DefaultView =0","DefaultView =2");sheetSource.replace("ControlSource =\"Note\"","ControlSource =\"Note\"\nColumnOrder =1\nColumnWidth =2400");sheetSource.replace("ControlSource =\"Other\"","ControlSource =\"Other\"\nColumnOrder =2\nColumnWidth =2400");
        AccessFormPreview form("Native Enter behavior datasheet",sheetSource,{},db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),no=root->objectMember("Note",{}).object;assert(no->member("EnterKeyBehavior",{}).truthy());
        auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&form.property("la_form_datasheet_editable").toBool());
        int col=-1;for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()=="Note")col=i;assert(col>=0);
        const auto open=[&]{grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,col));QApplication::processEvents();QTest::keyClick(grid,Qt::Key_F2);auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor));return editor;};
        auto* editor=open();QTest::keyClick(editor,Qt::Key_Return);assert(editor->hasFocus()&&editor->text()=="first\r\n\r\n"&&!form.hasUnsavedChanges());physical("first\r\n");
        QTest::keyClick(editor,Qt::Key_Escape);assert(!form.hasUnsavedChanges());physical("first\r\n");
        no->assign("EnterKeyBehavior",VbaValue::logical(false));editor=open();QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();assert(!form.hasUnsavedChanges());physical("first\r\n");
        no->assign("EnterKeyBehavior",VbaValue::logical(true));editor=open();QTest::keyClick(editor,Qt::Key_Return);QTest::keyClick(editor,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();assert(!form.hasUnsavedChanges());physical("first\r\n\r\n");
        assert(form.close());
    }
    assert(q.exec("DROP TABLE native_enter_behavior_rows"));q.finish();
}

void testNativeEnterKeyBehaviorDesign(){
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-enter-design");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery q(db);
    assert(q.exec("CREATE TABLE EnterDesign(ID INTEGER PRIMARY KEY, Note TEXT, Qty INTEGER4)"));assert(q.exec("INSERT INTO EnterDesign VALUES(1,'first',1),(2,'second',2)"));
    assert(q.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY AUTOINCREMENT, source_sha256 TEXT NOT NULL, source_filename TEXT NOT NULL, kind TEXT NOT NULL, name TEXT NOT NULL, status TEXT NOT NULL, format TEXT NOT NULL, detail TEXT NOT NULL, source_bytes BLOB, UNIQUE(source_sha256,kind,name,format))"));q.finish();
    QJsonArray controls{QJsonObject{{"type","TextBox"},{"name","NoteBox"},{"control_source","Note"},{"left",300},{"top",1400},{"width",2200},{"height",450}},
                        QJsonObject{{"type","Label"},{"name","CaptionText"},{"caption","Note"},{"left",300},{"top",2100},{"width",2200},{"height",450}}};
    auto controller=[&](bool enabled,bool accept) {
        QTimer::singleShot(0,[&]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog);
            auto* grid=dialog->findChild<QTableWidget*>("native-form-controls-grid");auto* box=dialog->findChild<QCheckBox*>("native-form-control-enter-key-behavior");assert(grid&&box&&grid->rowCount()==2);
            grid->setCurrentCell(1,1);assert(!box->isEnabled());grid->setCurrentCell(0,1);assert(box->isEnabled()&&box->isChecked()!=enabled);box->setChecked(enabled);
            auto* buttons=dialog->findChild<QDialogButtonBox*>(QString(),Qt::FindDirectChildrenOnly);assert(buttons);buttons->button(accept?QDialogButtonBox::Ok:QDialogButtonBox::Cancel)->click();
        });
        return editNativeFormControls(nullptr,controls,{"ID"},{"ID","Note","Qty"},"Native Enter design",db,sqliteColumnTypes(db,"EnterDesign"));
    };
    assert(controller(true,true)&&controls[0].toObject().value("enter_key_behavior").toBool()&&!controls[1].toObject().contains("enter_key_behavior"));
    const auto verify=[&](bool expected){
        const QJsonObject def{{"table","EnterDesign"},{"fields",QJsonArray{"ID"}},{"controls",controls}};
        const auto stored=nativeStoredForm("Native Enter design",def,db);const auto revision=findNativeDocument(db,"form","Native Enter design");(void)storeNativeDesign(db,"form","Native Enter design",def,revision);
        const auto reopened=loadNativeStoredForm(db,"Native Enter design");assert(reopened&&reopened->layout==stored.layout);
        AccessFormPreview preview(reopened->name,reopened->layout,reopened->code,db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
        auto root=makePreviewFormObject(preview);auto obj=root->objectMember("NoteBox",{}).object;auto* field=preview.findChild<QLineEdit*>("access-control-NoteBox");assert(obj&&field&&obj->member("EnterKeyBehavior",{}).truthy()==expected);field->setFocus();QApplication::processEvents();field->setCursorPosition(field->text().size());
        QTest::keyClick(field,Qt::Key_Return);QApplication::processEvents();if(expected){assert(field->hasFocus()&&field->text()=="first\r\n"&&preview.hasUnsavedChanges());QTest::keyClick(field,Qt::Key_Escape);}else assert(field->text()=="first"&&!preview.hasUnsavedChanges());
        assert(!preview.hasUnsavedChanges()&&preview.close());assert(q.exec("SELECT ID,Note,Qty FROM EnterDesign ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toString()=="first"&&q.value(2).toInt()==1&&q.next()&&q.value(0).toInt()==2&&q.value(1).toString()=="second"&&q.value(2).toInt()==2&&!q.next());q.finish();
    };
    verify(true);const auto original=controls;assert(!controller(false,false)&&controls==original);
    assert(controller(false,true)&&controls[0].toObject().contains("enter_key_behavior")&&!controls[0].toObject().value("enter_key_behavior").toBool());verify(false);
    auto invalid=controls[1].toObject();invalid.insert("enter_key_behavior",true);auto invalidControls=controls;invalidControls[1]=invalid;
    int refused=0;try{(void)nativeFormControls(invalidControls,{"ID"},{"ID","Note","Qty"},{},"Invalid Enter",db,sqliteColumnTypes(db,"EnterDesign"));}catch(const VbaRuntimeError& error){refused=error.number;}assert(refused==3251);
    invalid=controls[0].toObject();invalid.insert("enter_key_behavior",true);invalid.insert("control_source","Qty");invalidControls=controls;invalidControls[0]=invalid;
    refused=0;try{(void)nativeFormControls(invalidControls,{"ID"},{"ID","Note","Qty"},{},"Invalid numeric Enter",db,sqliteColumnTypes(db,"EnterDesign"));}catch(const VbaRuntimeError& error){refused=error.number;}assert(refused==3251);
}

void testNativeInsertFieldDefault(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_default_key_rows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Qty INTEGER4)"));assert(q.exec("INSERT INTO native_default_key_rows VALUES(1,'first',1),(2,'second',2)"));q.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="native_default_key_rows"
DefaultView =0
Begin Section
Begin TextBox
Name ="Note"
ControlSource ="Note"
DefaultValue ="""preset"""
Width =3000
Height =500
TabIndex =0
End
Begin TextBox
Name ="Qty"
ControlSource ="Qty"
DefaultValue ="=2+5"
Top =600
Width =3000
Height =500
TabIndex =1
End
End
End
)FORM";
    const auto physical=[&](const QVariant& note,int qty){assert(q.exec("SELECT ID,Note,Qty FROM native_default_key_rows ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&(note.isNull()?q.value(1).isNull():!q.value(1).isNull()&&q.value(1).toString()==note.toString())&&q.value(2).toInt()==qty&&q.next()&&q.value(0).toInt()==2&&q.value(1).toString()=="second"&&q.value(2).toInt()==2&&!q.next());q.finish();};
    {
        AccessFormPreview form("Native default key form",source,{},db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),no=root->objectMember("Note",{}).object;auto* note=form.findChild<QLineEdit*>("access-control-Note");auto* qty=form.findChild<QLineEdit*>("access-control-Qty");assert(note&&qty);note->setFocus();QApplication::processEvents();
        const auto key=[&](QWidget* w){w->setFocus();QApplication::processEvents();QTest::keyClick(w,Qt::Key_Space,Qt::ControlModifier|Qt::AltModifier);QApplication::processEvents();};
        key(note);assert(note->hasFocus()&&note->text()=="preset"&&form.hasUnsavedChanges());physical(QString("first"),1);
        QTest::keyClick(note,Qt::Key_Escape);assert(note->text()=="first"&&!form.hasUnsavedChanges());physical(QString("first"),1);
        key(note);key(qty);assert(qty->text()=="7"&&note->text()=="preset"&&form.hasUnsavedChanges());physical(QString("first"),1);
        QTest::keyClick(qty,Qt::Key_Return,Qt::ShiftModifier);assert(!form.hasUnsavedChanges());physical(QString("preset"),7);
        no->assign("DefaultValue",VbaValue::string("Null"));key(note);assert(note->property("la_null").toBool());physical(QString("preset"),7);QTest::keyClick(note,Qt::Key_Return,Qt::ShiftModifier);assert(!form.hasUnsavedChanges());physical({},7);
        no->assign("DefaultValue",VbaValue::string("\"\""));key(note);assert(note->text().isEmpty()&&!note->property("la_null").toBool());QTest::keyClick(note,Qt::Key_Return,Qt::ShiftModifier);physical(QStringLiteral(""),7);
        assert(form.close());
    }
    {
        QByteArray sheetSource=source;sheetSource.replace("DefaultView =0","DefaultView =2");sheetSource.replace("ControlSource =\"Note\"","ControlSource =\"Note\"\nColumnOrder =1\nColumnWidth =2400");sheetSource.replace("ControlSource =\"Qty\"","ControlSource =\"Qty\"\nColumnOrder =2\nColumnWidth =2400");
        AccessFormPreview form("Native default key datasheet",sheetSource,{},db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form);auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&form.property("la_form_datasheet_editable").toBool());
        int col=-1;for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()=="Note")col=i;assert(col>=0);
        grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,col));QApplication::processEvents();QTest::keyClick(grid,Qt::Key_Space,Qt::ControlModifier|Qt::AltModifier);QApplication::processEvents();assert(grid->hasFocus()&&root->item("Note").asText()=="preset"&&form.hasUnsavedChanges());physical(QStringLiteral(""),7);
        QTest::keyClick(grid,Qt::Key_Return,Qt::ShiftModifier);assert(!form.hasUnsavedChanges());physical(QString("preset"),7);
        auto no=root->objectMember("Note",{}).object;no->assign("DefaultValue",VbaValue::string("[MissingControl]"));QTest::keyClick(grid,Qt::Key_Space,Qt::ControlModifier|Qt::AltModifier);QApplication::processEvents();assert(!form.hasUnsavedChanges()&&root->item("Note").asText()=="preset");physical(QString("preset"),7);
        assert(form.close());
    }
    assert(q.exec("DROP TABLE native_default_key_rows"));q.finish();
}

void testNativePhysicalFieldDefault(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_physical_default_rows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT DEFAULT 'preset', Qty INTEGER4 DEFAULT 7)"));assert(q.exec("INSERT INTO native_physical_default_rows VALUES(1,'first',1),(2,'second',2)"));q.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="native_physical_default_rows"
DefaultView =0
Begin Section
Begin TextBox
Name ="Note"
ControlSource ="Note"
Width =3000
Height =500
TabIndex =0
End
Begin TextBox
Name ="Qty"
ControlSource ="Qty"
Top =600
Width =3000
Height =500
TabIndex =1
End
End
End
)FORM";
    {
        AccessFormPreview form("Native default key form",source,{},db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form);auto* note=form.findChild<QLineEdit*>("access-control-Note");assert(note);note->setFocus();QApplication::processEvents();
        const auto physical=[&](const QString& text,int qty){assert(q.exec("SELECT ID,Note,Qty FROM native_physical_default_rows ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toString()==text&&q.value(2).toInt()==qty&&q.next()&&q.value(0).toInt()==2&&q.value(1).toString()=="second"&&q.value(2).toInt()==2&&!q.next());q.finish();};
        QTest::keyClick(note,Qt::Key_Space,Qt::ControlModifier|Qt::AltModifier);QApplication::processEvents();assert(note->hasFocus()&&note->text()=="preset"&&form.hasUnsavedChanges());physical("first",1);
        QTest::keyClick(note,Qt::Key_Escape);assert(!form.hasUnsavedChanges()&&note->text()=="first");physical("first",1);
        QTest::keyClick(note,Qt::Key_Space,Qt::ControlModifier|Qt::AltModifier);auto* qty=form.findChild<QLineEdit*>("access-control-Qty");qty->setFocus();QApplication::processEvents();QTest::keyClick(qty,Qt::Key_Space,Qt::ControlModifier|Qt::AltModifier);assert(qty->text()=="7"&&note->text()=="preset"&&form.hasUnsavedChanges());physical("first",1);
        QTest::keyClick(qty,Qt::Key_Return,Qt::ShiftModifier);assert(!form.hasUnsavedChanges());physical("preset",7);assert(form.close());
    }
    assert(q.exec("DROP TABLE native_physical_default_rows"));q.finish();
}

void testNativeActiveFormShortcuts(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_active_form_shortcut_rows(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Qty INTEGER4)"));assert(q.exec("INSERT INTO native_active_form_shortcut_rows VALUES(1,'first',1),(2,'second',2)"));q.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="native_active_form_shortcut_rows"
DefaultView =0
Begin Section
Begin TextBox
Name ="Note"
ControlSource ="Note"
DefaultValue ="""preset"""
Width =3000
Height =500
TabIndex =0
End
Begin TextBox
Name ="Qty"
ControlSource ="Qty"
DefaultValue ="=2+5"
Top =600
Width =3000
Height =500
TabIndex =1
End
End
End
)FORM";
    const auto physical=[&](const QVariant& note,int qty){assert(q.exec("SELECT ID,Note,Qty FROM native_active_form_shortcut_rows ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&(note.isNull()?q.value(1).isNull():!q.value(1).isNull()&&q.value(1).toString()==note.toString())&&q.value(2).toInt()==qty&&q.next()&&q.value(0).toInt()==2&&q.value(1).toString()=="second"&&q.value(2).toInt()==2&&!q.next());q.finish();};
    {
        QByteArray sheetSource=source;sheetSource.replace("DefaultView =0","DefaultView =2");sheetSource.replace("ControlSource =\"Note\"","ControlSource =\"Note\"\nColumnOrder =1\nColumnWidth =2400");sheetSource.replace("ControlSource =\"Qty\"","ControlSource =\"Qty\"\nColumnOrder =2\nColumnWidth =2400");
        AccessFormPreview form("Active form field shortcuts",sheetSource,{},db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form);auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&form.property("la_form_datasheet_editable").toBool());
        const auto column=[&](QString name){for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()==name)return i;return -1;};const int col=column("Note"),qty=column("Qty");assert(col>=0&&qty>=0);
        const auto open=[&](int row,int field){grid->setFocus();grid->setCurrentIndex(grid->model()->index(row,field));QApplication::processEvents();QTest::keyClick(grid,Qt::Key_F2);auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor));return editor;};
        const auto physical=[&](const QVariant& note,int quantity){assert(q.exec("SELECT ID,Note,Qty FROM native_active_form_shortcut_rows ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toString()=="first"&&q.value(2).toInt()==1&&q.next()&&q.value(0).toInt()==2&&(note.isNull()?q.value(1).isNull():!q.value(1).isNull()&&q.value(1).toString()==note.toString())&&q.value(2).toInt()==quantity&&!q.next());q.finish();};
        auto note=root->objectMember("Note",{}).object;auto qtyObject=root->objectMember("Qty",{}).object;
        auto* editor=open(1,col);editor->selectAll();QTest::keyClicks(editor,"unsaved");QTest::keyClick(editor,Qt::Key_Apostrophe,Qt::ControlModifier);QApplication::processEvents();assert(editor->hasFocus()&&editor->text()=="first"&&root->item("Note").asText()=="first"&&form.hasUnsavedChanges());physical(QString("second"),2);
        QTest::keyClick(editor,Qt::Key_Return,Qt::ShiftModifier);assert(!form.hasUnsavedChanges());physical(QString("first"),2);
        editor=open(1,qty);editor->selectAll();QTest::keyClicks(editor,"9");QTest::keyClick(editor,Qt::Key_F2);assert(form.hasUnsavedChanges()&&root->item("Qty").asNumber()==9);physical(QString("first"),2);
        editor=open(1,col);editor->selectAll();QTest::keyClicks(editor,"transient");QTest::keyClick(editor,Qt::Key_Space,Qt::ControlModifier|Qt::AltModifier);assert(editor->hasFocus()&&editor->text()=="preset"&&root->item("Note").asText()=="preset"&&root->item("Qty").asNumber()==9);physical(QString("first"),2);
        QTest::keyClick(editor,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();assert(!form.hasUnsavedChanges());physical(QString("preset"),9);
        note->assign("DefaultValue",VbaValue::string("Null"));editor=open(1,col);QTest::keyClick(editor,Qt::Key_Space,Qt::ControlModifier|Qt::AltModifier);assert(editor->hasFocus()&&editor->text().isEmpty()&&root->item("Note").kind==VbaValue::Kind::Null&&form.hasUnsavedChanges());physical(QString("preset"),9);
        QTest::keyClick(editor,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();assert(!form.hasUnsavedChanges());physical({},9);
        note->assign("DefaultValue",VbaValue::string("\"\""));editor=open(1,col);QTest::keyClick(editor,Qt::Key_Space,Qt::ControlModifier|Qt::AltModifier);assert(editor->hasFocus()&&editor->text().isEmpty()&&root->item("Note").kind==VbaValue::Kind::Text&&root->item("Note").asText().empty());physical({},9);
        QTest::keyClick(editor,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();assert(!form.hasUnsavedChanges());physical(QStringLiteral(""),9);
        note->assign("DefaultValue",VbaValue::string("[MissingControl]"));editor=open(1,col);QTest::keyClicks(editor,"keep draft");QTest::keyClick(editor,Qt::Key_Space,Qt::ControlModifier|Qt::AltModifier);assert(editor->hasFocus()&&editor->text()=="keep draft"&&!form.hasUnsavedChanges());QTest::keyClick(editor,Qt::Key_Escape);physical(QStringLiteral(""),9);
        qtyObject->assign("DefaultValue",VbaValue::string("\"bad\""));editor=open(1,qty);editor->selectAll();QTest::keyClicks(editor,"12");QTest::keyClick(editor,Qt::Key_Space,Qt::ControlModifier|Qt::AltModifier);assert(editor->hasFocus()&&editor->text()=="12"&&!form.hasUnsavedChanges());QTest::keyClick(editor,Qt::Key_Escape);physical(QStringLiteral(""),9);
        assert(form.close());
    }
    assert(q.exec("DROP TABLE native_active_form_shortcut_rows"));q.finish();
}

void testNativeFormFindGrid(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_find_grid(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Other TEXT)"));assert(q.exec("INSERT INTO native_find_grid VALUES(1,'first','one'),(2,'second','target'),(3,'third','another')"));q.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="native_find_grid"
DefaultView =2
Begin Section
Begin TextBox
Name ="Note"
ControlSource ="Note"
ColumnOrder =1
ColumnWidth =2400
Width =3000
Height =500
TabIndex =0
End
Begin TextBox
Name ="Other"
ControlSource ="Other"
ColumnOrder =2
ColumnWidth =2400
Top =600
Width =3000
Height =500
TabIndex =1
End
End
End
)FORM";
    AccessFormPreview form("Find form datasheet",source,{},db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
    auto root=makePreviewFormObject(form);auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());
    const auto column=[&](QString name){for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()==name)return i;return -1;};const int note=column("Note"),other=column("Other");assert(note>=0&&other>=0);
    grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,note));QApplication::processEvents();QTest::keyClick(grid,Qt::Key_F,Qt::ControlModifier);QApplication::processEvents();
    auto* dialog=form.findChild<QDialog*>("access-find-dialog");assert(dialog&&dialog->isVisible());auto* field=dialog->findChild<QComboBox*>("access-find-field");auto* query=dialog->findChild<QLineEdit*>("access-find-text");auto* next=dialog->findChild<QPushButton*>("access-find-next");assert(field&&query&&next);
    assert(field->currentData().toString()=="Note");
    field->setCurrentIndex(field->findData(QString("Other")));query->setText("target");query->setFocus();next->click();QApplication::processEvents();assert(query->hasFocus());
    assert(grid->currentIndex()==grid->model()->index(1,other)&&root->member("CurrentRecord",{}).asNumber()==2&&root->member("SelLeft",{}).asNumber()==other+1&&!form.hasUnsavedChanges());
    field->setCurrentIndex(field->findData(QString("Note")));query->setText("second");next->click();assert(grid->currentIndex()==grid->model()->index(1,note)&&!form.hasUnsavedChanges());
    query->setText("not present");next->click();assert(grid->currentIndex()==grid->model()->index(1,note)&&!form.hasUnsavedChanges());
    dialog->reject();assert(form.close());
    assert(q.exec("SELECT Note,Other FROM native_find_grid ORDER BY ID")&&q.next()&&q.value(0).toString()=="first"&&q.value(1).toString()=="one"&&q.next()&&q.value(0).toString()=="second"&&q.value(1).toString()=="target"&&q.next()&&q.value(0).toString()=="third"&&q.value(1).toString()=="another"&&!q.next());q.finish();assert(q.exec("DROP TABLE native_find_grid"));
}

void testNativeFormattedFormFindGrid(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_formatted_find_grid(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Other TEXT, Qty INTEGER4)"));assert(q.exec("INSERT INTO native_formatted_find_grid VALUES(1,'first','one',7),(2,'second','target',45),(3,'third','another',99)"));q.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="native_formatted_find_grid"
DefaultView =2
Begin Section
Begin TextBox
Name ="Note"
ControlSource ="Note"
ColumnOrder =1
ColumnWidth =2400
Width =3000
Height =500
TabIndex =0
End
Begin TextBox
Name ="Other"
ControlSource ="Other"
ColumnOrder =2
ColumnWidth =2400
Top =600
Width =3000
Height =500
TabIndex =1
End
Begin TextBox
Name ="Qty"
ControlSource ="Qty"
Locked =-1
Format ="0000"
ColumnOrder =3
ColumnWidth =2400
Top =1200
Width =3000
Height =500
TabIndex =2
End
End
End
)FORM";
    AccessFormPreview form("Find form datasheet",source,{},db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
    auto root=makePreviewFormObject(form);auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());
    const auto column=[&](QString name){for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()==name)return i;return -1;};const int note=column("Note"),other=column("Other"),qty=column("Qty");assert(note>=0&&other>=0&&qty>=0&&!(grid->model()->flags(grid->model()->index(0,qty))&Qt::ItemIsEditable)&&(grid->model()->flags(grid->model()->index(0,other))&Qt::ItemIsEditable));
    grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,note));QApplication::processEvents();QTest::keyClick(grid,Qt::Key_F,Qt::ControlModifier);QApplication::processEvents();
    auto* dialog=form.findChild<QDialog*>("access-find-dialog");assert(dialog&&dialog->isVisible());auto* field=dialog->findChild<QComboBox*>("access-find-field");auto* query=dialog->findChild<QLineEdit*>("access-find-text");auto* next=dialog->findChild<QPushButton*>("access-find-next");assert(field&&query&&next);
    assert(field->currentData().toString()=="Note");
    field->setCurrentIndex(field->findData(QString("Other")));query->setText("target");query->setFocus();next->click();QApplication::processEvents();assert(query->hasFocus());
    assert(grid->currentIndex()==grid->model()->index(1,other)&&root->member("CurrentRecord",{}).asNumber()==2&&root->member("SelLeft",{}).asNumber()==other+1&&!form.hasUnsavedChanges());
    field->setCurrentIndex(field->findData(QString("Note")));query->setText("second");next->click();assert(grid->currentIndex()==grid->model()->index(1,note)&&!form.hasUnsavedChanges());
    query->setText("not present");next->click();assert(grid->currentIndex()==grid->model()->index(1,note)&&!form.hasUnsavedChanges());
    dialog->reject();QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete);
    assert(grid->model()->data(grid->model()->index(1,qty),Qt::DisplayRole).toString()=="0045");
    QApplication::setActiveWindow(&form);grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,qty));QApplication::processEvents();QTest::keyClick(grid,Qt::Key_F,Qt::ControlModifier);QApplication::processEvents();
    auto* fdialog=form.findChild<QDialog*>("access-find-dialog");assert(fdialog&&fdialog->isVisible());
    auto* fscope=fdialog->findChild<QComboBox*>("access-find-field");auto* fmatch=fdialog->findChild<QComboBox*>("access-find-match");auto* fformat=fdialog->findChild<QCheckBox*>("access-find-formatted");auto* fquery=fdialog->findChild<QLineEdit*>("access-find-text");auto* fnext=fdialog->findChild<QPushButton*>("access-find-next");assert(fscope&&fmatch&&fformat&&fquery&&fnext&&fscope->currentData().toString()=="Qty");
    fformat->setChecked(true);fmatch->setCurrentIndex(1);fquery->setText("0045");fnext->click();assert(grid->currentIndex()==grid->model()->index(1,qty)&&root->member("CurrentRecord",{}).asNumber()==2&&!form.hasUnsavedChanges());
    fquery->setText("9999");fnext->click();assert(grid->currentIndex()==grid->model()->index(1,qty)&&!form.hasUnsavedChanges());
    fdialog->reject();assert(form.close());
    assert(q.exec("SELECT Note,Other,Qty FROM native_formatted_find_grid ORDER BY ID")&&q.next()&&q.value(0).toString()=="first"&&q.value(1).toString()=="one"&&q.value(2).toInt()==7&&q.next()&&q.value(0).toString()=="second"&&q.value(1).toString()=="target"&&q.value(2).toInt()==45&&q.next()&&q.value(0).toString()=="third"&&q.value(1).toString()=="another"&&q.value(2).toInt()==99&&!q.next());q.finish();assert(q.exec("DROP TABLE native_formatted_find_grid"));
}

void testNativeActiveFormFindGrid(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_active_find_grid(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Other TEXT, Qty INTEGER4)"));assert(q.exec("INSERT INTO native_active_find_grid VALUES(1,'first','one',7),(2,'second','target',45),(3,'third','another',99)"));q.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="native_active_find_grid"
DefaultView =2
Begin Section
Begin TextBox
Name ="Note"
ControlSource ="Note"
ColumnOrder =1
ColumnWidth =2400
Width =3000
Height =500
TabIndex =0
End
Begin TextBox
Name ="Other"
ControlSource ="Other"
ColumnOrder =2
ColumnWidth =2400
Top =600
Width =3000
Height =500
TabIndex =1
End
Begin TextBox
Name ="Qty"
ControlSource ="Qty"
ColumnOrder =3
ColumnWidth =2400
Top =1200
Width =3000
Height =500
TabIndex =2
End
End
End
)FORM";
    AccessFormPreview form("Find form datasheet",source,{},db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
    auto root=makePreviewFormObject(form);auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());
    const auto column=[&](QString name){for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()==name)return i;return -1;};const int note=column("Note"),other=column("Other"),qty=column("Qty");assert(note>=0&&other>=0&&qty>=0);
    grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,note));QApplication::processEvents();QTest::keyClick(grid,Qt::Key_F,Qt::ControlModifier);QApplication::processEvents();
    auto* dialog=form.findChild<QDialog*>("access-find-dialog");assert(dialog&&dialog->isVisible());auto* field=dialog->findChild<QComboBox*>("access-find-field");auto* query=dialog->findChild<QLineEdit*>("access-find-text");auto* next=dialog->findChild<QPushButton*>("access-find-next");assert(field&&query&&next);
    assert(field->currentData().toString()=="Note");
    field->setCurrentIndex(field->findData(QString("Other")));query->setText("target");query->setFocus();next->click();QApplication::processEvents();assert(query->hasFocus());
    assert(grid->currentIndex()==grid->model()->index(1,other)&&root->member("CurrentRecord",{}).asNumber()==2&&root->member("SelLeft",{}).asNumber()==other+1&&!form.hasUnsavedChanges());
    field->setCurrentIndex(field->findData(QString("Note")));query->setText("second");next->click();assert(grid->currentIndex()==grid->model()->index(1,note)&&!form.hasUnsavedChanges());
    query->setText("not present");next->click();assert(grid->currentIndex()==grid->model()->index(1,note)&&!form.hasUnsavedChanges());
    dialog->reject();QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete);
    QApplication::setActiveWindow(&form);grid->setFocus();grid->setCurrentIndex(grid->model()->index(1,note));QApplication::processEvents();QTest::keyClick(grid,Qt::Key_F2);
    auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->viewport()->isAncestorOf(editor)&&editor->text()=="second");
    editor->setSelection(1,3);assert(editor->selectedText()=="eco");
    QTest::keyClick(editor,Qt::Key_F,Qt::ControlModifier);QApplication::processEvents();
    auto* active=form.findChild<QDialog*>("access-find-dialog");assert(active&&active->isVisible());
    auto* activeField=active->findChild<QComboBox*>("access-find-field");auto* activeQuery=active->findChild<QLineEdit*>("access-find-text");
    assert(activeField&&activeQuery&&activeField->currentData().toString()=="Note"&&activeQuery->text()=="eco"&&!form.hasUnsavedChanges());
    active->reject();QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete);
    QApplication::setActiveWindow(&form);grid->setFocus();grid->setCurrentIndex(grid->model()->index(1,note));QApplication::processEvents();QTest::keyClick(grid,Qt::Key_F2);
    editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->viewport()->isAncestorOf(editor));
    editor->selectAll();QTest::keyClicks(editor,"changed");editor->setSelection(1,3);
    QTest::keyClick(editor,Qt::Key_F,Qt::ControlModifier);QApplication::processEvents();
    active=form.findChild<QDialog*>("access-find-dialog");assert(active&&active->isVisible());
    activeField=active->findChild<QComboBox*>("access-find-field");activeQuery=active->findChild<QLineEdit*>("access-find-text");
    assert(activeField&&activeQuery&&activeField->currentData().toString()=="Note"&&activeQuery->text()=="han"&&form.hasUnsavedChanges()&&root->item("Note").asText()=="changed");
    assert(q.exec("SELECT Note FROM native_active_find_grid WHERE ID=2")&&q.next()&&q.value(0).toString()=="second"&&!q.next());q.finish();
    active->reject();QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete);
    QApplication::setActiveWindow(&form);grid->setFocus();QApplication::processEvents();QTest::keyClick(grid,Qt::Key_Escape);
    assert(!form.hasUnsavedChanges()&&root->item("Note").asText()=="second");
    grid->setFocus();grid->setCurrentIndex(grid->model()->index(1,qty));QApplication::processEvents();QTest::keyClick(grid,Qt::Key_F2);
    editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->viewport()->isAncestorOf(editor));
    editor->selectAll();QTest::keyClicks(editor,"bad");assert(editor->text()=="bad");
    QTest::keyClick(editor,Qt::Key_F,Qt::ControlModifier);QApplication::processEvents();
    assert(editor->isVisible()&&editor->hasFocus()&&editor->text()=="bad"&&!form.findChild<QDialog*>("access-find-dialog"));
    assert(q.exec("SELECT Qty FROM native_active_find_grid WHERE ID=2")&&q.next()&&q.value(0).toInt()==45&&!q.next());q.finish();
    QTest::keyClick(editor,Qt::Key_Escape);QApplication::processEvents();
    assert(!form.hasUnsavedChanges()&&root->item("Qty").asNumber()==45);
    assert(form.close());
    assert(q.exec("SELECT Note,Other,Qty FROM native_active_find_grid ORDER BY ID")&&q.next()&&q.value(0).toString()=="first"&&q.value(1).toString()=="one"&&q.value(2).toInt()==7&&q.next()&&q.value(0).toString()=="second"&&q.value(1).toString()=="target"&&q.value(2).toInt()==45&&q.next()&&q.value(0).toString()=="third"&&q.value(1).toString()=="another"&&q.value(2).toInt()==99&&!q.next());q.finish();assert(q.exec("DROP TABLE native_active_find_grid"));
}

void testNativeFormReplaceGrid(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_form_replace_grid(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT CHECK(Note <> 'blocked'), Other TEXT)"));assert(q.exec("INSERT INTO native_form_replace_grid VALUES(1,'first','one'),(2,'second','target'),(3,'third','another')"));q.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="native_form_replace_grid"
DefaultView =2
Begin Section
Begin TextBox
Name ="Note"
ControlSource ="Note"
ColumnOrder =1
ColumnWidth =2400
Width =3000
Height =500
TabIndex =0
End
Begin TextBox
Name ="Other"
ControlSource ="Other"
ColumnOrder =2
ColumnWidth =2400
Top =600
Width =3000
Height =500
TabIndex =1
End
End
End
)FORM";
    AccessFormPreview form("Find form datasheet",source,{},db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
    auto root=makePreviewFormObject(form);auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());
    const auto column=[&](QString name){for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()==name)return i;return -1;};const int note=column("Note"),other=column("Other");assert(note>=0&&other>=0);
    grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,note));QApplication::processEvents();
    QTest::keyClick(grid,Qt::Key_H,Qt::ControlModifier);QApplication::processEvents();
    auto* dialog=form.findChild<QDialog*>("access-form-replace-dialog");assert(dialog&&dialog->isVisible());
    auto* field=dialog->findChild<QComboBox*>("native-table-find-field");auto* query=dialog->findChild<QLineEdit*>("native-table-find-text");
    auto* replacement=dialog->findChild<QLineEdit*>("native-table-replace-with");auto* next=dialog->findChild<QPushButton*>("native-table-find-next");
    auto* replace=dialog->findChild<QPushButton*>("native-table-replace-current");assert(field&&query&&replacement&&next&&replace&&field->currentData().toInt()==note&&field->count()==3&&field->findData(-1)>=0);
    query->setText("second");replacement->setText("updated");next->click();assert(grid->currentIndex()==grid->model()->index(1,note));replace->click();QApplication::processEvents();
    assert(root->item("Note").asText()=="updated"&&!form.hasUnsavedChanges());
    assert(q.exec("SELECT Note,Other FROM native_form_replace_grid WHERE ID=2")&&q.next()&&q.value(0).toString()=="updated"&&q.value(1).toString()=="target"&&!q.next());q.finish();
    query->setText("not present");replacement->setText("wrong");replace->click();assert(root->item("Note").asText()=="updated"&&!form.hasUnsavedChanges());
    query->setText("updated");replacement->setText("blocked");replace->click();
    assert(form.hasUnsavedChanges());
    assert(q.exec("SELECT Note FROM native_form_replace_grid WHERE ID=2")&&q.next()&&q.value(0).toString()=="updated"&&!q.next());q.finish();
    dialog->reject();QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete);
    QApplication::setActiveWindow(&form);grid->setFocus();QApplication::processEvents();QTest::keyClick(grid,Qt::Key_Escape);
    assert(!form.hasUnsavedChanges()&&root->item("Note").asText()=="updated");
    QApplication::setActiveWindow(&form);grid->setFocus();QApplication::processEvents();
    makePreviewApplicationObject(form)->member("DoCmd",{}).object->member("RunCommand",{VbaValue::integer(29)});
    auto* fromVba=form.findChild<QDialog*>("access-form-replace-dialog");assert(fromVba&&fromVba->isVisible());
    fromVba->reject();assert(form.close());
    QByteArray readonlySource=source;readonlySource.replace("DefaultView =2","DefaultView =2\nRecordsetType =2");
    AccessFormPreview readonly("Read-only form replacement",readonlySource,{},db);readonly.show();QApplication::setActiveWindow(&readonly);QApplication::processEvents();
    auto* readonlyGrid=readonly.findChild<QTableView*>("access-form-datasheet");assert(readonlyGrid&&readonlyGrid->isVisible());
    readonlyGrid->setFocus();QTest::keyClick(readonlyGrid,Qt::Key_H,Qt::ControlModifier);QApplication::processEvents();assert(!readonly.findChild<QDialog*>("access-form-replace-dialog")&&!readonly.hasUnsavedChanges());
    assert(readonly.close());
    assert(q.exec("SELECT Note,Other FROM native_form_replace_grid ORDER BY ID")&&q.next()&&q.value(0).toString()=="first"&&q.value(1).toString()=="one"&&q.next()&&q.value(0).toString()=="updated"&&q.value(1).toString()=="target"&&q.next()&&q.value(0).toString()=="third"&&q.value(1).toString()=="another"&&!q.next());q.finish();assert(q.exec("DROP TABLE native_form_replace_grid"));
}

void testNativeFormViewReplace(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_form_view_replace(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT CHECK(Note <> 'blocked'), Other TEXT)"));assert(q.exec("INSERT INTO native_form_view_replace VALUES(1,'first','one'),(2,'second','target'),(3,'third','another')"));q.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="native_form_view_replace"
DefaultView =0
Begin Section
Begin TextBox
Name ="Note"
ControlSource ="Note"
OnDirty ="[Event Procedure]"
OnChange ="[Event Procedure]"
BeforeUpdate ="[Event Procedure]"
AfterUpdate ="[Event Procedure]"
ColumnOrder =1
ColumnWidth =2400
Width =3000
Height =500
TabIndex =0
End
Begin TextBox
Name ="Other"
ControlSource ="Other"
ColumnOrder =2
ColumnWidth =2400
Top =600
Width =3000
Height =500
TabIndex =1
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
)VBA";
    AccessFormPreview form("Find and replace Form View",source,code,db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
    auto root=makePreviewFormObject(form);
    auto* note=form.findChild<QLineEdit*>("access-control-Note");auto* other=form.findChild<QLineEdit*>("access-control-Other");assert(note&&other&&note->isVisible()&&other->isVisible());
    note->setFocus();QApplication::processEvents();QTest::keyClick(note,Qt::Key_H,Qt::ControlModifier);QApplication::processEvents();
    auto* dialog=form.findChild<QDialog*>("access-form-replace-dialog");assert(dialog&&dialog->isVisible());
    auto* field=dialog->findChild<QComboBox*>("native-table-find-field");auto* query=dialog->findChild<QLineEdit*>("native-table-find-text");
    auto* replacement=dialog->findChild<QLineEdit*>("native-table-replace-with");auto* next=dialog->findChild<QPushButton*>("native-table-find-next");
    auto* replace=dialog->findChild<QPushButton*>("native-table-replace-current");assert(field&&query&&replacement&&next&&replace&&field->currentText()=="Note"&&field->count()==3&&field->findData(-1)>=0&&!dialog->findChild<QPushButton*>("native-table-replace-all"));
    query->setText("second");replacement->setText("updated");next->click();assert(root->member("CurrentRecord",{}).asNumber()==2);replace->click();QApplication::processEvents();
    assert(root->item("Note").asText()=="updated"&&!form.hasUnsavedChanges()&&root->member("Tag",{}).asText()=="DCBA");
    assert(q.exec("SELECT Note,Other FROM native_form_view_replace WHERE ID=2")&&q.next()&&q.value(0).toString()=="updated"&&q.value(1).toString()=="target"&&!q.next());q.finish();
    query->setText("not present");replacement->setText("wrong");replace->click();assert(root->item("Note").asText()=="updated"&&!form.hasUnsavedChanges());
    query->setText("updated");replacement->setText("blocked");replace->click();assert(form.hasUnsavedChanges());
    assert(q.exec("SELECT Note FROM native_form_view_replace WHERE ID=2")&&q.next()&&q.value(0).toString()=="updated"&&!q.next());q.finish();
    dialog->reject();QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete);
    QApplication::setActiveWindow(&form);note->setFocus();QApplication::processEvents();QTest::keyClick(note,Qt::Key_Escape);if(form.hasUnsavedChanges())QTest::keyClick(note,Qt::Key_Escape);
    assert(!form.hasUnsavedChanges()&&root->item("Note").asText()=="updated");
    assert(form.close());
    assert(q.exec("SELECT Note,Other FROM native_form_view_replace ORDER BY ID")&&q.next()&&q.value(0).toString()=="first"&&q.value(1).toString()=="one"&&q.next()&&q.value(0).toString()=="updated"&&q.value(1).toString()=="target"&&q.next()&&q.value(0).toString()=="third"&&q.value(1).toString()=="another"&&!q.next());q.finish();
    // Same eventful direct Form View source through an actual project-owned
    // window and its main Edit menu. Retain the prior keyboard test intact.
    auto* menuForm=AccessFormPreview::showDocument(AccessDocumentKind::Form,"Eventful normal form menu",source,code,db,&window);assert(menuForm);
    menuForm->show();QApplication::setActiveWindow(menuForm);QApplication::processEvents();auto menuRoot=makePreviewFormObject(*menuForm);
    auto* menuNote=menuForm->findChild<QLineEdit*>("access-control-Note");auto* menuOther=menuForm->findChild<QLineEdit*>("access-control-Other");assert(menuNote&&menuOther);
    auto* edit=window.findChild<QMenu*>("native-edit-menu");auto* findAction=edit->findChild<QAction*>("table-find");auto* replaceAction=edit->findChild<QAction*>("table-replace");assert(edit&&findAction&&replaceAction);
    const auto refresh=[&]{QApplication::setActiveWindow(menuForm);menuNote->setFocus();QApplication::processEvents();assert(menuNote->hasFocus()&&QMetaObject::invokeMethod(edit,"aboutToShow",Qt::DirectConnection));};
    refresh();menuNote->selectAll();assert(QMetaObject::invokeMethod(edit,"aboutToShow",Qt::DirectConnection)&&findAction->isEnabled()&&replaceAction->isEnabled());
    auto* records=window.findChild<QMenu*>("native-records-menu");assert(records&&QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection));assert(records->findChild<QAction*>("native-filter-selection")->isEnabled());
    refresh();menuNote->selectAll();findAction->trigger();QApplication::processEvents();auto* find=menuForm->findChild<QDialog*>("access-find-dialog");assert(find&&find->isVisible());
    auto* findText=find->findChild<QLineEdit*>("access-find-text");auto* findField=find->findChild<QComboBox*>("access-find-field");auto* findButton=find->findChild<QPushButton*>("access-find-next");assert(findText&&findField&&findButton&&findText->text()=="first"&&findField->currentData()=="Note");
    findText->setText("updated");findButton->click();assert(menuRoot->item("Note").asText()=="updated");find->reject();disposeStoredFormEvents();
    refresh();menuNote->selectAll();replaceAction->trigger();QApplication::processEvents();auto* replacementDialog=menuForm->findChild<QDialog*>("access-form-replace-dialog");assert(replacementDialog&&replacementDialog->isVisible());
    auto* replaceText=replacementDialog->findChild<QLineEdit*>("native-table-find-text");auto* replaceWith=replacementDialog->findChild<QLineEdit*>("native-table-replace-with");auto* current=replacementDialog->findChild<QPushButton*>("native-table-replace-current");assert(replaceText&&replaceWith&&current&&replaceText->text()=="updated");
    replaceWith->setText("menu-updated");current->click();QApplication::processEvents();assert(menuRoot->item("Note").asText()=="menu-updated"&&menuRoot->member("Tag",{}).asText()=="DCBA"&&!menuForm->hasUnsavedChanges());
    assert(q.exec("SELECT Note,Other FROM native_form_view_replace WHERE ID=2")&&q.next()&&q.value(0).toString()=="menu-updated"&&q.value(1).toString()=="target"&&!q.next());q.finish();
    replaceText->setText("menu-updated");replaceWith->setText("blocked");current->click();assert(menuForm->hasUnsavedChanges());assert(q.exec("SELECT Note FROM native_form_view_replace WHERE ID=2")&&q.next()&&q.value(0).toString()=="menu-updated"&&!q.next());q.finish();
    replacementDialog->reject();disposeStoredFormEvents();refresh();QTest::keyClick(menuNote,Qt::Key_Escape);if(menuForm->hasUnsavedChanges())QTest::keyClick(menuNote,Qt::Key_Escape);assert(!menuForm->hasUnsavedChanges()&&menuRoot->item("Note").asText()=="menu-updated");
    // Actual record menu navigation and Save use the same event controller.
    auto* navNext=records->findChild<QAction*>("native-record-next");auto* navPrevious=records->findChild<QAction*>("native-record-previous");auto* navSave=records->findChild<QAction*>("native-record-save");assert(navNext&&navPrevious&&navSave);
    const auto refreshRecords=[&]{refresh();assert(QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection));};
    menuRoot->assign("Tag",VbaValue::string(""));menuNote->setCursorPosition(menuNote->text().size());QTest::keyClicks(menuNote,"x");refreshRecords();assert(menuForm->hasUnsavedChanges()&&navNext->isEnabled()&&navSave->isEnabled());
    navNext->trigger();QApplication::processEvents();assert(menuRoot->item("ID").asNumber()==3&&menuRoot->member("Tag",{}).asText()=="DCBA"&&!menuForm->hasUnsavedChanges());
    assert(q.exec("SELECT Note FROM native_form_view_replace WHERE ID=2")&&q.next()&&q.value(0).toString()=="menu-updatedx"&&!q.next());q.finish();
    refreshRecords();assert(navPrevious->isEnabled());navPrevious->trigger();assert(menuRoot->item("ID").asNumber()==2);
    refreshRecords();menuRoot->assign("Tag",VbaValue::string(""));menuNote->setCursorPosition(menuNote->text().size());QTest::keyClick(menuNote,Qt::Key_Backspace);refreshRecords();assert(navSave->isEnabled());navSave->trigger();QApplication::processEvents();
    assert(menuRoot->item("Note").asText()=="menu-updated"&&menuRoot->member("Tag",{}).asText()=="DCBA"&&!menuForm->hasUnsavedChanges());
    assert(menuForm->close());disposeStoredFormEvents();assert(q.exec("SELECT Note,Other FROM native_form_view_replace ORDER BY ID")&&q.next()&&q.value(0).toString()=="first"&&q.value(1).toString()=="one"&&q.next()&&q.value(0).toString()=="menu-updated"&&q.value(1).toString()=="target"&&q.next()&&q.value(0).toString()=="third"&&q.value(1).toString()=="another"&&!q.next());q.finish();assert(q.exec("DROP TABLE native_form_view_replace"));
}

void testNativeFormUserFiltersWithCurrent(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE normal_event_filter_probe(ID INTEGER PRIMARY KEY, Note TEXT)"));assert(q.exec("INSERT INTO normal_event_filter_probe VALUES(1,'same'),(2,'other'),(3,'same')"));q.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="normal_event_filter_probe"
DefaultView =0
OnCurrent ="[Event Procedure]"
OnFilter ="[Event Procedure]"
Begin Section
Begin TextBox
Name ="Note"
ControlSource ="Note"
Width =3000
Height =500
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub Form_Current()
Me.Tag=Me.Tag & "C"
End Sub
Sub Form_Filter(Cancel As Integer, FilterType As Integer)
Me.Tag=Me.Tag & "F"
End Sub
)VBA";
    auto* form=AccessFormPreview::showDocument(AccessDocumentKind::Form,"Eventful selection filter",source,code,db,&window);assert(form);
    form->show();QApplication::setActiveWindow(form);QApplication::processEvents();auto root=makePreviewFormObject(*form);auto* note=form->findChild<QLineEdit*>("access-control-Note");auto* records=window.findChild<QMenu*>("native-records-menu");assert(note&&records);
    auto* select=records->findChild<QAction*>("native-filter-selection");auto* exclude=records->findChild<QAction*>("native-filter-exclude-selection");auto* remove=records->findChild<QAction*>("native-filter-remove");auto* apply=records->findChild<QAction*>("native-filter-apply");assert(select&&exclude&&remove&&apply);
    const auto refresh=[&]{QApplication::setActiveWindow(form);note->setFocus();note->deselect();QApplication::processEvents();assert(note->hasFocus()&&QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection));};
    const auto count=[&]{return root->member("RecordsetClone",{}).object->member("RecordCount",{}).asNumber();};
    assert(count()==3&&root->item("ID").asNumber()==1);root->assign("OrderBy",VbaValue::string("[ID] DESC"));root->assign("OrderByOn",VbaValue::logical(true));root->assign("Tag",VbaValue::string(""));
    refresh();assert(select->isEnabled());select->trigger();assert(count()==2&&root->item("ID").asNumber()==1&&root->member("OrderByOn",{}).truthy()&&root->member("Tag",{}).asText()=="C");
    refresh();assert(remove->isEnabled());remove->trigger();assert(count()==3&&!root->member("FilterOn",{}).truthy()&&!root->member("OrderByOn",{}).truthy()&&root->member("Tag",{}).asText()=="CC");
    refresh();assert(apply->isEnabled());apply->trigger();assert(count()==2&&root->member("FilterOn",{}).truthy()&&root->member("OrderByOn",{}).truthy()&&root->member("Tag",{}).asText()=="CCC");
    refresh();remove->trigger();assert(count()==3&&root->item("ID").asNumber()==1&&root->member("Tag",{}).asText()=="CCCC");
    refresh();assert(exclude->isEnabled());exclude->trigger();assert(count()==1&&root->item("ID").asNumber()==2&&root->member("Tag",{}).asText()=="CCCCC");
    assert(form->close());disposeStoredFormEvents();
    // An actual direct read-only datasheet may use the same verified
    // Current callback without pretending that Filter by Selection opens
    // an Access filter window.
    auto sheetSource=source;sheetSource.replace("DefaultView =0","DefaultView =2\nAllowEdits =NotDefault\nAllowAdditions =NotDefault\nAllowDeletions =NotDefault");sheetSource.replace("ControlSource =\"Note\"","ControlSource =\"Note\"\nColumnOrder =1\nColumnWidth =2000");
    auto* sheet=AccessFormPreview::showDocument(AccessDocumentKind::Form,"Eventful selection datasheet",sheetSource,code,db,&window);assert(sheet);sheet->show();QApplication::setActiveWindow(sheet);QApplication::processEvents();
    auto sheetRoot=makePreviewFormObject(*sheet);auto* grid=sheet->findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&grid->model()->rowCount()==3&&!grid->model()->flags(grid->model()->index(0,0)).testFlag(Qt::ItemIsEditable));
    grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,0));QApplication::processEvents();sheetRoot->assign("Tag",VbaValue::string(""));assert(QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection)&&select->isEnabled());select->trigger();QApplication::processEvents();assert(grid->model()->rowCount()==2&&sheetRoot->item("ID").asNumber()==1&&sheetRoot->member("Tag",{}).asText()=="C");
    grid->setFocus();assert(QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection)&&remove->isEnabled());remove->trigger();QApplication::processEvents();assert(grid->model()->rowCount()==3&&sheetRoot->item("ID").asNumber()==1&&sheetRoot->member("Tag",{}).asText()=="CC");
    assert(sheet->close());disposeStoredFormEvents();
    // A real ApplyFilter event sees the proposed Filter before the user
    // command reloads records; the programmatic methods bypass this event.
    auto boundSource=source;boundSource.replace("OnFilter =", "OnApplyFilter =\"[Event Procedure]\"\nOnFilter =");
    auto boundCode=code+QByteArray(R"VBA(
Sub Form_ApplyFilter(Cancel As Integer, ApplyType As Integer)
Me.Tag=Me.Tag & "A" & CStr(ApplyType) & "|" & Me.Filter & "|"
If Me.Caption = "deny" Then Cancel=True
If Me.Caption = "deny-method" Then DoCmd.CancelEvent
If Me.Caption = "adjust" And ApplyType = acApplyFilter Then Me.Filter="[ID]=3"
If Me.Caption = "clear" And ApplyType = acShowAllRecords Then Me.Filter=""
End Sub
)VBA");
    auto* bound=AccessFormPreview::showDocument(AccessDocumentKind::Form,"Selection with ApplyFilter event",boundSource,boundCode,db,&window);assert(bound);bound->show();QApplication::setActiveWindow(bound);QApplication::processEvents();
    auto boundRoot=makePreviewFormObject(*bound);auto* boundNote=bound->findChild<QLineEdit*>("access-control-Note");assert(boundNote);
    const auto refreshBound=[&]{QApplication::setActiveWindow(bound);boundNote->setFocus();boundNote->deselect();QApplication::processEvents();assert(boundNote->hasFocus()&&QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection));};
    const auto boundCount=[&]{return boundRoot->member("RecordsetClone",{}).object->member("RecordCount",{}).asNumber();};
    const auto tag=[&]{return QString::fromStdString(boundRoot->member("Tag",{}).asText());};
    const auto setCaption=[&](const char* caption){boundRoot->assign("Caption",VbaValue::string(caption));boundRoot->assign("Tag",VbaValue::string(""));};
    boundRoot->assign("Tag",VbaValue::string(""));auto commands=makePreviewApplicationObject(*bound)->member("DoCmd",{}).object;
    commands->member("ApplyFilter",{VbaValue::missing(),VbaValue::string("[Note] = 'same'")});assert(boundRoot->member("FilterOn",{}).truthy()&&tag()=="C");
    commands->member("ShowAllRecords",{});assert(!boundRoot->member("FilterOn",{}).truthy()&&tag()=="CC"&&boundCount()==3);
    for(const auto* deny:{"deny","deny-method"}) {
        setCaption(deny);refreshBound();assert(select->isEnabled());select->trigger();QApplication::processEvents();
        assert(!boundRoot->member("FilterOn",{}).truthy()&&boundCount()==3&&tag().startsWith("A1|")&&tag().contains("[Note]")&&tag().endsWith('|')&&!bound->property("la_user_filter_proposal").isValid());
    }
    setCaption("adjust");refreshBound();assert(select->isEnabled());select->trigger();QApplication::processEvents();
    assert(boundRoot->member("FilterOn",{}).truthy()&&boundCount()==1&&boundRoot->item("ID").asNumber()==3&&boundRoot->member("Filter",{}).asText()=="[ID]=3"&&tag().startsWith("A1|")&&tag().contains("[Note]")&&tag().endsWith("|C"));
    setCaption("deny");refreshBound();assert(remove->isEnabled());remove->trigger();QApplication::processEvents();assert(boundCount()==1&&boundRoot->member("FilterOn",{}).truthy()&&tag()=="A0|[ID]=3|");
    setCaption("allow");refreshBound();remove->trigger();QApplication::processEvents();assert(boundCount()==3&&!boundRoot->member("FilterOn",{}).truthy()&&tag()=="A0|[ID]=3|C");
    setCaption("allow");refreshBound();assert(apply->isEnabled());apply->trigger();QApplication::processEvents();assert(boundCount()==1&&boundRoot->item("ID").asNumber()==3&&tag()=="A1|[ID]=3|C");
    setCaption("clear");refreshBound();remove->trigger();assert(boundCount()==3&&boundRoot->item("ID").asNumber()==3&&boundRoot->member("Filter",{}).asText().empty());
    refreshBound();assert(!apply->isEnabled());
    setCaption("allow");refreshBound();assert(exclude->isEnabled());exclude->trigger();assert(boundCount()==1&&boundRoot->item("ID").asNumber()==2&&tag().startsWith("A1|")&&tag().endsWith("|C"));
    setCaption("allow");commands->member("ShowAllRecords",{});assert(boundCount()==3&&tag()=="C"&&!bound->property("la_user_filter_proposal").isValid());
    // A user filter can coexist with the actual active sort. The bound
    // event observes the proposed text; remove/reapply restore both flags.
    boundRoot->assign("OrderBy",VbaValue::string("[ID] DESC"));boundRoot->assign("OrderByOn",VbaValue::logical(true));commands->member("GoToRecord",{VbaValue::missing(),VbaValue::missing(),VbaValue::integer(2)});assert(boundRoot->item("ID").asNumber()==3);
    setCaption("deny");refreshBound();assert(select->isEnabled());select->trigger();assert(boundCount()==3&&!boundRoot->member("FilterOn",{}).truthy()&&boundRoot->member("OrderByOn",{}).truthy()&&boundRoot->item("ID").asNumber()==3&&tag().startsWith("A1|"));
    setCaption("allow");refreshBound();select->trigger();assert(boundCount()==2&&boundRoot->member("FilterOn",{}).truthy()&&boundRoot->member("OrderByOn",{}).truthy()&&boundRoot->item("ID").asNumber()==3);
    setCaption("deny");refreshBound();remove->trigger();assert(boundCount()==2&&boundRoot->member("FilterOn",{}).truthy()&&boundRoot->member("OrderByOn",{}).truthy()&&tag().startsWith("A0|"));
    setCaption("allow");refreshBound();remove->trigger();assert(boundCount()==3&&!boundRoot->member("FilterOn",{}).truthy()&&!boundRoot->member("OrderByOn",{}).truthy()&&boundRoot->item("ID").asNumber()==3);
    setCaption("allow");refreshBound();assert(apply->isEnabled());apply->trigger();assert(boundCount()==2&&boundRoot->member("FilterOn",{}).truthy()&&boundRoot->member("OrderByOn",{}).truthy());
    setCaption("allow");refreshBound();remove->trigger();assert(boundCount()==3&&!boundRoot->member("FilterOn",{}).truthy()&&!boundRoot->member("OrderByOn",{}).truthy());
    boundRoot->assign("OrderByOn",VbaValue::logical(true));setCaption("allow");refreshBound();remove->trigger();assert(boundCount()==3&&!boundRoot->member("OrderByOn",{}).truthy());
    setCaption("allow");refreshBound();assert(apply->isEnabled());apply->trigger();assert(boundCount()==3&&boundRoot->member("OrderByOn",{}).truthy()&&!boundRoot->member("FilterOn",{}).truthy());
    assert(bound->close());disposeStoredFormEvents();assert(q.exec("SELECT ID,Note FROM normal_event_filter_probe ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toString()=="same"&&q.next()&&q.value(0).toInt()==2&&q.value(1).toString()=="other"&&q.next()&&q.value(0).toInt()==3&&q.value(1).toString()=="same"&&!q.next());q.finish();assert(q.exec("DROP TABLE normal_event_filter_probe"));q.finish();
    // Distinguish prefix, interior/suffix and exclusion using real distinct
    // values; the callback sees the pending LIKE criterion before reload.
    assert(q.exec("CREATE TABLE normal_partial_filter_probe(ID INTEGER PRIMARY KEY, Note TEXT)"));
    assert(q.exec("INSERT INTO normal_partial_filter_probe VALUES(1,'Alpha tail'),(2,'alphabet'),(3,'tail Alpha'),(4,'Beta'),(5,NULL),(6,'A*literal')"));q.finish();
    auto partialSource=boundSource;partialSource.replace("normal_event_filter_probe","normal_partial_filter_probe");
    auto* partial=AccessFormPreview::showDocument(AccessDocumentKind::Form,"Partial selection with ApplyFilter",partialSource,boundCode,db,&window);assert(partial);partial->show();QApplication::setActiveWindow(partial);QApplication::processEvents();
    auto partialRoot=makePreviewFormObject(*partial);auto* partialNote=partial->findChild<QLineEdit*>("access-control-Note");assert(partialNote);auto partialCommands=makePreviewApplicationObject(*partial)->member("DoCmd",{}).object;
    const auto selectPart=[&](int start,int size){QApplication::setActiveWindow(partial);partialNote->setFocus();partialNote->setSelection(start,size);QApplication::processEvents();assert(partialNote->hasFocus()&&QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection));};
    const auto partialCount=[&]{return partialRoot->member("RecordsetClone",{}).object->member("RecordCount",{}).asNumber();};
    const auto partialTag=[&]{return QString::fromStdString(partialRoot->member("Tag",{}).asText());};
    assert(partialCount()==6&&partialRoot->item("ID").asNumber()==1);
    partialRoot->assign("Caption",VbaValue::string("deny"));partialRoot->assign("Tag",VbaValue::string(""));selectPart(0,2);assert(select->isEnabled());select->trigger();assert(partialCount()==6&&!partialRoot->member("FilterOn",{}).truthy()&&partialTag().contains("LIKE 'Al*'"));
    partialRoot->assign("Caption",VbaValue::string("allow"));selectPart(0,2);select->trigger();assert(partialCount()==2&&partialRoot->item("ID").asNumber()==1&&partialRoot->member("Filter",{}).asText()=="[Note] LIKE 'Al*'");
    partialCommands->member("ShowAllRecords",{});assert(partialCount()==6&&partialRoot->item("ID").asNumber()==1);
    selectPart(6,4);assert(select->isEnabled());select->trigger();assert(partialCount()==2&&partialRoot->member("Filter",{}).asText()=="[Note] LIKE '*tail*'");
    partialCommands->member("ShowAllRecords",{});selectPart(0,2);assert(exclude->isEnabled());exclude->trigger();assert(partialCount()==3&&partialRoot->member("Filter",{}).asText()=="[Note] NOT LIKE 'Al*'");
    partialCommands->member("ShowAllRecords",{});partialCommands->member("GoToRecord",{VbaValue::missing(),VbaValue::missing(),VbaValue::integer(3)});assert(partialRoot->item("ID").asNumber()==6);selectPart(0,2);assert(!select->isEnabled()&&!exclude->isEnabled());
    // The real bound field shortcut menu has the original Filter For lane:
    // Enter applies/closes, Tab applies and accepts another criterion.
    partialCommands->member("GoToRecord",{VbaValue::missing(),VbaValue::missing(),VbaValue::integer(2)});assert(partialRoot->item("ID").asNumber()==1);
    const auto contextMenu=[&]{QApplication::setActiveWindow(partial);partialNote->setFocus();partialNote->deselect();QApplication::processEvents();
        QContextMenuEvent event(QContextMenuEvent::Mouse,QPoint(3,3),partialNote->mapToGlobal(QPoint(3,3)));QApplication::sendEvent(partialNote,&event);QApplication::processEvents();
        auto* menu=partialNote->findChild<QMenu*>("access-form-filter-context");assert(menu&&menu->isVisible());return QPointer<QMenu>(menu);};
    const auto inputOf=[&](QMenu* menu){auto* input=menu->findChild<QLineEdit*>("access-form-filter-for-input");assert(input&&input->isVisible());QTest::mouseClick(input,Qt::LeftButton);QApplication::processEvents();assert(input->hasFocus());return QPointer<QLineEdit>(input);};
    partialRoot->assign("Caption",VbaValue::string("deny"));partialRoot->assign("Tag",VbaValue::string(""));auto popup=contextMenu();auto input=inputOf(popup);input->setText("Al*");QTest::keyClick(input,Qt::Key_Return);QApplication::processEvents();assert((!popup||!popup->isVisible())&&partialCount()==6&&!partialRoot->member("FilterOn",{}).truthy()&&partialTag().contains("LIKE 'Al*'"));disposeStoredFormEvents();
    partialRoot->assign("Caption",VbaValue::string("allow"));popup=contextMenu();input=inputOf(popup);input->setText("Al*");QTest::keyClick(input,Qt::Key_Tab);QApplication::processEvents();assert(popup&&popup->isVisible()&&input&&input->hasFocus()&&partialCount()==2&&partialRoot->member("FilterOn",{}).truthy());
    input->setText("<>alphabet");QTest::keyClick(input,Qt::Key_Return);QApplication::processEvents();assert((!popup||!popup->isVisible())&&partialCount()==1&&partialRoot->item("ID").asNumber()==1);disposeStoredFormEvents();
    partialCommands->member("ShowAllRecords",{});popup=contextMenu();input=inputOf(popup);input->setText("X; DELETE FROM normal_partial_filter_probe");QTest::keyClick(input,Qt::Key_Return);QApplication::processEvents();assert(popup&&popup->isVisible()&&partialCount()==6&&!partialRoot->member("FilterOn",{}).truthy());popup->close();QApplication::processEvents();disposeStoredFormEvents();
    assert(partial->close());disposeStoredFormEvents();assert(q.exec("SELECT COUNT(*) FROM normal_partial_filter_probe")&&q.next()&&q.value(0).toInt()==6);q.finish();assert(q.exec("DROP TABLE normal_partial_filter_probe"));q.finish();

    // Real initial Filter By Form view copies the form control positions
    // and edits independent criteria on Look For / Or tabs, not records.
    assert(q.exec("CREATE TABLE normal_filter_by_form_probe(ID INTEGER PRIMARY KEY, Note TEXT, Amount CURRENCY_TICKS)"));
    assert(q.exec("INSERT INTO normal_filter_by_form_probe VALUES(1,'Alpha',100000),(2,'Alpha',200000),(3,'Beta',100000),(4,'Gamma',300000),(5,'Beta',250000)"));q.finish();
    const QByteArray byFormSource=R"FORM(Begin Form
RecordSource ="normal_filter_by_form_probe"
DefaultView =0
Width =6000
Begin Section
Height =1800
Begin Label
Name ="NoteLabel"
Caption ="Note"
Left =0
Top =0
Width =1500
Height =400
End
Begin TextBox
Name ="Note"
ControlSource ="Note"
Left =1800
Top =0
Width =3500
Height =400
End
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
Left =1800
Top =650
Width =3500
Height =400
End
End
End
)FORM";
    auto* byForm=AccessFormPreview::showDocument(AccessDocumentKind::Form,"Filter by Form witness",byFormSource,{},db,&window);assert(byForm);byForm->show();QApplication::setActiveWindow(byForm);QApplication::processEvents();
    auto byRoot=makePreviewFormObject(*byForm);auto byCommands=makePreviewApplicationObject(*byForm)->member("DoCmd",{}).object;auto* byNote=byForm->findChild<QLineEdit*>("access-control-Note");auto* byAmount=byForm->findChild<QLineEdit*>("access-control-Amount");auto* byAction=records->findChild<QAction*>("native-filter-by-form");assert(byNote&&byAmount&&byAction);
    const auto byRefresh=[&]{QApplication::setActiveWindow(byForm);byNote->setFocus();QApplication::processEvents();assert(QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection));};
    const auto byCount=[&]{return byRoot->member("RecordsetClone",{}).object->member("RecordCount",{}).asNumber();};
    const auto interact=[&](bool initial,bool accept){QTimer::singleShot(0,&window,[&,initial,accept]{auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="access-filter-by-form");auto* tabs=dialog->findChild<QTabWidget*>("access-filter-by-form-tabs");assert(tabs&&tabs->count()>=2);
        auto* findNote=tabs->widget(0)->findChild<QLineEdit*>("access-filter-by-form-note");auto* findAmount=tabs->widget(0)->findChild<QLineEdit*>("access-filter-by-form-amount");auto* orNote=tabs->widget(1)->findChild<QLineEdit*>("access-filter-by-form-note");auto* orAmount=tabs->widget(1)->findChild<QLineEdit*>("access-filter-by-form-amount");assert(findNote&&findAmount&&orNote&&orAmount);
        assert(findAmount->geometry().topLeft()-findNote->geometry().topLeft()==byAmount->mapTo(byForm,QPoint{})-byNote->mapTo(byForm,QPoint{}));
        if(initial){assert(findNote->text().isEmpty()&&findAmount->text().isEmpty()&&orNote->text().isEmpty()&&orAmount->text().isEmpty());findNote->setText("Al*");findAmount->setText("<15");orNote->setText("Beta");orAmount->setText(">20");assert(tabs->count()==3);}
        else {assert(findNote->text()=="Al*"&&findAmount->text()=="<15"&&orNote->text()=="Beta"&&orAmount->text()==">20");orAmount->setText(">30");}
        if(accept)dialog->findChild<QPushButton*>("access-filter-by-form-apply")->click();else dialog->reject();});};
    byRefresh();assert(byAction->isEnabled()&&byCount()==5);interact(true,true);byAction->trigger();assert(byCount()==2&&byRoot->member("FilterOn",{}).truthy()&&byRoot->item("ID").asNumber()==1);
    byRefresh();assert(byAction->isEnabled());interact(false,false);byAction->trigger();assert(byCount()==2&&byRoot->member("FilterOn",{}).truthy());
    byRefresh();interact(false,true);byCommands->member("RunCommand",{VbaValue::integer(207)});assert(byCount()==1&&byRoot->item("ID").asNumber()==1);
    byCommands->member("ShowAllRecords",{});byRoot->assign("Filter",VbaValue::string("[Note]='Beta'"));byRefresh();assert(!byAction->isEnabled());
    assert(byForm->close());disposeStoredFormEvents();
    // Real Filter window events: a cancellation can prevent its creation;
    // permitted callbacks can disable one actual field, and user close
    // receives acCloseFilterWindow rather than applying the new criteria.
    auto eventFormSource=byFormSource;eventFormSource.replace("RecordSource =", "OnFilter =\"[Event Procedure]\"\nOnApplyFilter =\"[Event Procedure]\"\nRecordSource =");
    const QByteArray byEventCode=R"VBA(Sub Form_Filter(Cancel As Integer, FilterType As Integer)
Me.Tag="F" & CStr(FilterType)
If Me.Caption="deny-open" Then Cancel=True
If Me.Caption="hide-amount" Then Me.Amount.Enabled=False
If Me.Caption="clear" Then Me.Filter=""
End Sub
Sub Form_ApplyFilter(Cancel As Integer, ApplyType As Integer)
Me.Tag=Me.Tag & "A" & CStr(ApplyType) & "|" & Me.Filter
Me.Amount.Enabled=True
If Me.Caption="deny-apply" Then Cancel=True
End Sub
)VBA";
    auto* eventForm=AccessFormPreview::showDocument(AccessDocumentKind::Form,"Filter window events",eventFormSource,byEventCode,db,&window);assert(eventForm);eventForm->show();QApplication::setActiveWindow(eventForm);QApplication::processEvents();
    auto eventRoot=makePreviewFormObject(*eventForm);auto* eventNote=eventForm->findChild<QLineEdit*>("access-control-Note");auto* eventAmount=eventForm->findChild<QLineEdit*>("access-control-Amount");assert(eventNote&&eventAmount);
    const auto refreshEvent=[&]{QApplication::setActiveWindow(eventForm);eventNote->setFocus();QApplication::processEvents();assert(QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection)&&byAction->isEnabled());};
    const auto eventCount=[&]{return eventRoot->member("RecordsetClone",{}).object->member("RecordCount",{}).asNumber();};
    const auto eventTag=[&]{return QString::fromStdString(eventRoot->member("Tag",{}).asText());};
    eventRoot->assign("Caption",VbaValue::string("deny-open"));refreshEvent();byAction->trigger();assert(!QApplication::activeModalWidget()&&eventCount()==5&&eventTag()=="F0");
    const auto editEvent=[&](bool disabled,const QString& entry,bool apply){QTimer::singleShot(0,&window,[&,disabled,entry,apply]{auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="access-filter-by-form");auto* tabs=dialog->findChild<QTabWidget*>("access-filter-by-form-tabs");auto* note=tabs->widget(0)->findChild<QLineEdit*>("access-filter-by-form-note");auto* amount=tabs->widget(0)->findChild<QLineEdit*>("access-filter-by-form-amount");assert(note&&amount&&amount->isEnabled()!=disabled);note->setText(entry);if(apply)dialog->findChild<QPushButton*>("access-filter-by-form-apply")->click();else dialog->reject();});};
    eventRoot->assign("Caption",VbaValue::string("deny-apply"));refreshEvent();editEvent(false,"Al*",true);byAction->trigger();assert(eventCount()==5&&!eventRoot->member("FilterOn",{}).truthy()&&eventTag().startsWith("F0A1|")&&eventTag().contains("LIKE 'Al*'"));
    eventRoot->assign("Caption",VbaValue::string("hide-amount"));refreshEvent();editEvent(true,"Al*",true);byAction->trigger();assert(eventCount()==2&&eventAmount->isEnabled()&&eventTag().startsWith("F0A1|")&&eventRoot->member("FilterOn",{}).truthy());
    eventRoot->assign("Caption",VbaValue::string("clear"));refreshEvent();editEvent(false,"Beta",false);byAction->trigger();assert(eventCount()==2&&eventRoot->member("FilterOn",{}).truthy()&&eventTag().startsWith("F0A2|")&&eventTag().contains("Beta"));
    assert(eventForm->close());disposeStoredFormEvents();assert(q.exec("SELECT COUNT(*),SUM(Amount) FROM normal_filter_by_form_probe")&&q.next()&&q.value(0).toInt()==5&&q.value(1).toLongLong()==950000);q.finish();assert(q.exec("DROP TABLE normal_filter_by_form_probe"));q.finish();

}

void testNativeFormReplaceAllGrid(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_form_replace_all_grid(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT CHECK(Note <> 'blocked'), Other TEXT)"));assert(q.exec("INSERT INTO native_form_replace_all_grid VALUES(1,'alpha alpha','alpha'),(2,'alpha','alpha'),(3,'other','alpha')"));q.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="native_form_replace_all_grid"
DefaultView =2
Begin Section
Begin TextBox
Name ="Note"
ControlSource ="Note"
ColumnOrder =1
ColumnWidth =2400
Width =3000
Height =500
TabIndex =0
End
Begin TextBox
Name ="Other"
ControlSource ="Other"
ColumnOrder =2
ColumnWidth =2400
Top =600
Width =3000
Height =500
TabIndex =1
End
End
End
)FORM";
    AccessFormPreview form("Find form datasheet",source,{},db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
    auto root=makePreviewFormObject(form);auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());
    const auto column=[&](QString name){for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()==name)return i;return -1;};const int note=column("Note"),other=column("Other");assert(note>=0&&other>=0);
    grid->setFocus();grid->setCurrentIndex(grid->model()->index(1,note));QApplication::processEvents();
    QTest::keyClick(grid,Qt::Key_H,Qt::ControlModifier);QApplication::processEvents();
    auto* dialog=form.findChild<QDialog*>("access-form-replace-dialog");assert(dialog&&dialog->isVisible());
    auto* field=dialog->findChild<QComboBox*>("native-table-find-field");auto* match=dialog->findChild<QComboBox*>("native-table-find-match");
    auto* query=dialog->findChild<QLineEdit*>("native-table-find-text");auto* replacement=dialog->findChild<QLineEdit*>("native-table-replace-with");
    auto* all=dialog->findChild<QPushButton*>("native-table-replace-all");auto* result=dialog->findChild<QLabel*>("native-table-find-result");
    assert(field&&match&&query&&replacement&&all&&result&&field->currentData().toInt()==note);
    match->setCurrentIndex(0);query->setText("alpha");replacement->setText("beta");all->click();QApplication::processEvents();
    assert(!form.hasUnsavedChanges()&&grid->currentIndex()==grid->model()->index(1,note)&&result->text().contains("2"));
    assert(q.exec("SELECT Note,Other FROM native_form_replace_all_grid ORDER BY ID")&&q.next()&&q.value(0).toString()=="beta beta"&&q.value(1).toString()=="alpha"&&q.next()&&q.value(0).toString()=="beta"&&q.value(1).toString()=="alpha"&&q.next()&&q.value(0).toString()=="other"&&q.value(1).toString()=="alpha"&&!q.next());q.finish();
    query->setText("no match");replacement->setText("wrong");all->click();assert(!form.hasUnsavedChanges()&&grid->currentIndex()==grid->model()->index(1,note));
    query->setText("beta");replacement->setText("blocked");all->click();QApplication::processEvents();
    assert(form.hasUnsavedChanges()&&root->member("CurrentRecord",{}).asNumber()==2&&result->text().contains("1")&&result->text().contains("abgebrochen"));
    assert(q.exec("SELECT Note,Other FROM native_form_replace_all_grid ORDER BY ID")&&q.next()&&q.value(0).toString()=="blocked blocked"&&q.value(1).toString()=="alpha"&&q.next()&&q.value(0).toString()=="beta"&&q.value(1).toString()=="alpha"&&q.next()&&q.value(0).toString()=="other"&&q.value(1).toString()=="alpha"&&!q.next());q.finish();
    dialog->reject();QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete);QApplication::setActiveWindow(&form);grid->setFocus();QApplication::processEvents();QTest::keyClick(grid,Qt::Key_Escape);
    assert(!form.hasUnsavedChanges()&&root->item("Note").asText()=="beta");assert(form.close());
    assert(q.exec("SELECT Note,Other FROM native_form_replace_all_grid ORDER BY ID")&&q.next()&&q.value(0).toString()=="blocked blocked"&&q.value(1).toString()=="alpha"&&q.next()&&q.value(0).toString()=="beta"&&q.value(1).toString()=="alpha"&&q.next()&&q.value(0).toString()=="other"&&q.value(1).toString()=="alpha"&&!q.next());q.finish();assert(q.exec("DROP TABLE native_form_replace_all_grid"));
}

void testNativeFormViewReplaceAll(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_form_view_replace_all(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT CHECK(Note <> 'blocked'), Other TEXT)"));assert(q.exec("INSERT INTO native_form_view_replace_all VALUES(1,'alpha alpha','alpha'),(2,'alpha','alpha'),(3,'other','alpha')"));q.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="native_form_view_replace_all"
DefaultView =0
Begin Section
Begin TextBox
Name ="Note"
ControlSource ="Note"
ColumnOrder =1
ColumnWidth =2400
Width =3000
Height =500
TabIndex =0
End
Begin TextBox
Name ="Other"
ControlSource ="Other"
ColumnOrder =2
ColumnWidth =2400
Top =600
Width =3000
Height =500
TabIndex =1
End
End
End
)FORM";
    AccessFormPreview form("Find form datasheet",source,{},db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
    auto root=makePreviewFormObject(form);auto* note=form.findChild<QLineEdit*>("access-control-Note");assert(note&&note->isVisible());
    note->setFocus();QApplication::processEvents();QTest::keyClick(note,Qt::Key_H,Qt::ControlModifier);QApplication::processEvents();
    auto* dialog=form.findChild<QDialog*>("access-form-replace-dialog");assert(dialog&&dialog->isVisible());
    auto* field=dialog->findChild<QComboBox*>("native-table-find-field");auto* match=dialog->findChild<QComboBox*>("native-table-find-match");
    auto* query=dialog->findChild<QLineEdit*>("native-table-find-text");auto* replacement=dialog->findChild<QLineEdit*>("native-table-replace-with");
    auto* all=dialog->findChild<QPushButton*>("native-table-replace-all");auto* result=dialog->findChild<QLabel*>("native-table-find-result");
    assert(field&&match&&query&&replacement&&all&&result&&field->currentText()=="Note");
    match->setCurrentIndex(0);query->setText("alpha");replacement->setText("beta");all->click();QApplication::processEvents();
    assert(!form.hasUnsavedChanges()&&root->member("CurrentRecord",{}).asNumber()==1&&root->item("Note").asText()=="beta beta"&&result->text().contains("2"));
    assert(q.exec("SELECT Note,Other FROM native_form_view_replace_all ORDER BY ID")&&q.next()&&q.value(0).toString()=="beta beta"&&q.value(1).toString()=="alpha"&&q.next()&&q.value(0).toString()=="beta"&&q.value(1).toString()=="alpha"&&q.next()&&q.value(0).toString()=="other"&&q.value(1).toString()=="alpha"&&!q.next());q.finish();
    query->setText("no match");replacement->setText("wrong");all->click();assert(!form.hasUnsavedChanges()&&root->member("CurrentRecord",{}).asNumber()==1);
    query->setText("beta");replacement->setText("blocked");all->click();QApplication::processEvents();
    assert(form.hasUnsavedChanges()&&root->member("CurrentRecord",{}).asNumber()==2&&result->text().contains("1")&&result->text().contains("abgebrochen"));
    assert(q.exec("SELECT Note,Other FROM native_form_view_replace_all ORDER BY ID")&&q.next()&&q.value(0).toString()=="blocked blocked"&&q.value(1).toString()=="alpha"&&q.next()&&q.value(0).toString()=="beta"&&q.value(1).toString()=="alpha"&&q.next()&&q.value(0).toString()=="other"&&q.value(1).toString()=="alpha"&&!q.next());q.finish();
    dialog->reject();QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete);QApplication::setActiveWindow(&form);note->setFocus();QApplication::processEvents();QTest::keyClick(note,Qt::Key_Escape);if(form.hasUnsavedChanges())QTest::keyClick(note,Qt::Key_Escape);
    assert(!form.hasUnsavedChanges()&&root->item("Note").asText()=="beta");assert(form.close());
    assert(q.exec("SELECT Note,Other FROM native_form_view_replace_all ORDER BY ID")&&q.next()&&q.value(0).toString()=="blocked blocked"&&q.value(1).toString()=="alpha"&&q.next()&&q.value(0).toString()=="beta"&&q.value(1).toString()=="alpha"&&q.next()&&q.value(0).toString()=="other"&&q.value(1).toString()=="alpha"&&!q.next());q.finish();assert(q.exec("DROP TABLE native_form_view_replace_all"));
}

void testNativeFormReplaceScopeGrid(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_form_replace_scope(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Other TEXT, Hidden TEXT)"));assert(q.exec("INSERT INTO native_form_replace_scope VALUES(1,'alpha','alpha','alpha'),(2,'alpha','alpha','alpha'),(3,'third','another','alpha')"));q.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="native_form_replace_scope"
DefaultView =2
Begin Section
Begin TextBox
Name ="Note"
ControlSource ="Note"
ColumnOrder =1
ColumnWidth =2400
Width =3000
Height =500
TabIndex =0
End
Begin TextBox
Name ="Other"
ControlSource ="Other"
ColumnOrder =2
ColumnWidth =2400
Top =600
Width =3000
Height =500
TabIndex =1
End
End
End
)FORM";
    AccessFormPreview form("Find form datasheet",source,{},db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
    auto root=makePreviewFormObject(form);auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());
    const auto column=[&](QString name){for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()==name)return i;return -1;};const int note=column("Note"),other=column("Other");assert(note>=0&&other>=0);
    grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,note));QApplication::processEvents();
    QTest::keyClick(grid,Qt::Key_H,Qt::ControlModifier);QApplication::processEvents();
    auto* dialog=form.findChild<QDialog*>("access-form-replace-dialog");assert(dialog&&dialog->isVisible());
    auto* field=dialog->findChild<QComboBox*>("native-table-find-field");auto* match=dialog->findChild<QComboBox*>("native-table-find-match");
    auto* query=dialog->findChild<QLineEdit*>("native-table-find-text");auto* replacement=dialog->findChild<QLineEdit*>("native-table-replace-with");
    auto* next=dialog->findChild<QPushButton*>("native-table-find-next");auto* replace=dialog->findChild<QPushButton*>("native-table-replace-current");
    auto* all=dialog->findChild<QPushButton*>("native-table-replace-all");assert(field&&match&&query&&replacement&&next&&replace&&all&&field->count()==3&&field->findData(-1)>=0);
    field->setCurrentIndex(field->findData(-1));match->setCurrentIndex(1);query->setText("alpha");replacement->setText("chosen");
    next->click();assert(grid->currentIndex()==grid->model()->index(0,note));next->click();assert(grid->currentIndex()==grid->model()->index(0,other));
    replace->click();assert(root->item("Note").asText()=="alpha"&&root->item("Other").asText()=="chosen"&&!form.hasUnsavedChanges());
    dialog->reject();QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete);QApplication::setActiveWindow(&form);grid->setFocus();QApplication::processEvents();QTest::keyClick(grid,Qt::Key_F4,Qt::ShiftModifier);
    assert(grid->currentIndex()==grid->model()->index(1,note));
    QTest::keyClick(grid,Qt::Key_H,Qt::ControlModifier);QApplication::processEvents();dialog=form.findChild<QDialog*>("access-form-replace-dialog");assert(dialog&&dialog->isVisible());
    field=dialog->findChild<QComboBox*>("native-table-find-field");query=dialog->findChild<QLineEdit*>("native-table-find-text");
    match=dialog->findChild<QComboBox*>("native-table-find-match");replacement=dialog->findChild<QLineEdit*>("native-table-replace-with");all=dialog->findChild<QPushButton*>("native-table-replace-all");next=dialog->findChild<QPushButton*>("native-table-find-next");
    auto* result=dialog->findChild<QLabel*>("native-table-find-result");
    assert(field&&query&&match&&replacement&&all&&next&&result);
    field->setCurrentIndex(field->findData(-1));match->setCurrentIndex(1);query->setText("alpha");replacement->setText("beta");all->click();
    assert(!form.hasUnsavedChanges()&&grid->currentIndex()==grid->model()->index(1,note)&&result->text().contains("3"));
    next->click();assert(grid->currentIndex()==grid->model()->index(1,note)&&result->text().contains("Keine"));
    dialog->reject();assert(form.close());
    assert(q.exec("SELECT Note,Other,Hidden FROM native_form_replace_scope ORDER BY ID")&&q.next()&&q.value(0).toString()=="beta"&&q.value(1).toString()=="chosen"&&q.value(2).toString()=="alpha"&&q.next()&&q.value(0).toString()=="beta"&&q.value(1).toString()=="beta"&&q.value(2).toString()=="alpha"&&q.next()&&q.value(0).toString()=="third"&&q.value(1).toString()=="another"&&q.value(2).toString()=="alpha"&&!q.next());q.finish();assert(q.exec("DROP TABLE native_form_replace_scope"));
}

void testNativeFormReplaceScopeView(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_form_view_replace_scope(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Other TEXT, Hidden TEXT)"));assert(q.exec("INSERT INTO native_form_view_replace_scope VALUES(1,'alpha','alpha','alpha'),(2,'alpha','alpha','alpha'),(3,'third','another','alpha')"));q.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="native_form_view_replace_scope"
DefaultView =0
Begin Section
Begin TextBox
Name ="Note"
ControlSource ="Note"
ColumnOrder =1
ColumnWidth =2400
Width =3000
Height =500
TabIndex =0
End
Begin TextBox
Name ="Other"
ControlSource ="Other"
ColumnOrder =2
ColumnWidth =2400
Top =600
Width =3000
Height =500
TabIndex =1
End
End
End
)FORM";
    AccessFormPreview form("Find form datasheet",source,{},db);form.show();form.resize(1000,700);QApplication::setActiveWindow(&form);QApplication::processEvents();
    auto root=makePreviewFormObject(form);auto* note=form.findChild<QLineEdit*>("access-control-Note");auto* other=form.findChild<QLineEdit*>("access-control-Other");assert(note&&other&&note->isVisible()&&other->isVisible());
    note->setFocus();QApplication::processEvents();QTest::keyClick(note,Qt::Key_H,Qt::ControlModifier);QApplication::processEvents();
    auto* dialog=form.findChild<QDialog*>("access-form-replace-dialog");assert(dialog&&dialog->isVisible());
    auto* field=dialog->findChild<QComboBox*>("native-table-find-field");auto* match=dialog->findChild<QComboBox*>("native-table-find-match");
    auto* query=dialog->findChild<QLineEdit*>("native-table-find-text");auto* replacement=dialog->findChild<QLineEdit*>("native-table-replace-with");
    auto* next=dialog->findChild<QPushButton*>("native-table-find-next");auto* replace=dialog->findChild<QPushButton*>("native-table-replace-current");
    auto* all=dialog->findChild<QPushButton*>("native-table-replace-all");assert(field&&match&&query&&replacement&&next&&replace&&all&&field->count()==3&&field->findData(-1)>=0);
    field->setCurrentIndex(field->findData(-1));match->setCurrentIndex(1);query->setText("alpha");replacement->setText("chosen");
    next->click();assert(root->member("CurrentRecord",{}).asNumber()==1&&note->selectedText()=="alpha");
    next->click();assert(root->member("CurrentRecord",{}).asNumber()==1&&other->selectedText()=="alpha");
    replace->click();assert(root->item("Note").asText()=="alpha"&&root->item("Other").asText()=="chosen"&&!form.hasUnsavedChanges());
    dialog->reject();QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete);QApplication::setActiveWindow(&form);note->setFocus();QApplication::processEvents();QTest::keyClick(note,Qt::Key_F4,Qt::ShiftModifier);
    assert(root->member("CurrentRecord",{}).asNumber()==2&&note->selectedText()=="alpha");
    QTest::keyClick(note,Qt::Key_H,Qt::ControlModifier);QApplication::processEvents();dialog=form.findChild<QDialog*>("access-form-replace-dialog");assert(dialog&&dialog->isVisible());
    field=dialog->findChild<QComboBox*>("native-table-find-field");query=dialog->findChild<QLineEdit*>("native-table-find-text");
    match=dialog->findChild<QComboBox*>("native-table-find-match");replacement=dialog->findChild<QLineEdit*>("native-table-replace-with");all=dialog->findChild<QPushButton*>("native-table-replace-all");next=dialog->findChild<QPushButton*>("native-table-find-next");
    auto* result=dialog->findChild<QLabel*>("native-table-find-result");
    assert(field&&query&&match&&replacement&&all&&next&&result);
    field->setCurrentIndex(field->findData(-1));match->setCurrentIndex(1);query->setText("alpha");replacement->setText("beta");all->click();
    assert(!form.hasUnsavedChanges()&&root->member("CurrentRecord",{}).asNumber()==2&&root->item("Note").asText()=="beta"&&result->text().contains("3"));
    next->click();assert(root->member("CurrentRecord",{}).asNumber()==2&&result->text().contains("Keine"));
    dialog->reject();assert(form.close());
    assert(q.exec("SELECT Note,Other,Hidden FROM native_form_view_replace_scope ORDER BY ID")&&q.next()&&q.value(0).toString()=="beta"&&q.value(1).toString()=="chosen"&&q.value(2).toString()=="alpha"&&q.next()&&q.value(0).toString()=="beta"&&q.value(1).toString()=="beta"&&q.value(2).toString()=="alpha"&&q.next()&&q.value(0).toString()=="third"&&q.value(1).toString()=="another"&&q.value(2).toString()=="alpha"&&!q.next());q.finish();assert(q.exec("DROP TABLE native_form_view_replace_scope"));
}

void testNativeBlankFind(QSqlDatabase db,const QString& surface) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_blank_find(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Qty INTEGER4)"));
    assert(q.exec("INSERT INTO native_blank_find VALUES(1,'Null',7),(2,NULL,8),(3,'',NULL),(4,'\"\"',9)"));q.finish();
    const auto physical=[&] {
        assert(q.exec("SELECT Note,Qty FROM native_blank_find ORDER BY ID")&&q.next()&&q.value(0).toString()=="Null"&&q.value(1).toInt()==7&&
        q.next()&&q.value(0).isNull()&&q.value(1).toInt()==8&&q.next()&&!q.value(0).isNull()&&q.value(0).toString().isEmpty()&&q.value(1).isNull()&&
        q.next()&&q.value(0).toString()=="\"\""&&q.value(1).toInt()==9&&!q.next());q.finish();
    };
    if(surface=="form"||surface=="form-sheet") {
        QByteArray source=R"FORM(Begin Form
RecordSource ="native_blank_find"
DefaultView =0
Begin Section
Begin TextBox
Name ="Note"
ControlSource ="Note"
ColumnOrder =1
ColumnWidth =2400
Width =3000
Height =500
TabIndex =0
End
Begin TextBox
Name ="Qty"
ControlSource ="Qty"
ColumnOrder =2
ColumnWidth =2400
Top =600
Width =3000
Height =500
TabIndex =1
End
End
End
)FORM";
        if(surface=="form-sheet")source.replace("DefaultView =0","DefaultView =2");
        AccessFormPreview form("Find Null and zero-length",source,{},db);form.show();QApplication::setActiveWindow(&form);QApplication::processEvents();auto root=makePreviewFormObject(form);
        QWidget* focus=form.findChild<QLineEdit*>("access-control-Note");
        if(surface=="form-sheet"){auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());grid->setCurrentIndex(grid->model()->index(0,0));focus=grid;}
        assert(focus&&focus->isVisible());focus->setFocus();QApplication::processEvents();QTest::keyClick(focus,Qt::Key_F,Qt::ControlModifier);QApplication::processEvents();
        auto* dialog=form.findChild<QDialog*>("access-find-dialog");assert(dialog&&dialog->isVisible());auto* field=dialog->findChild<QComboBox*>("access-find-field");auto* match=dialog->findChild<QComboBox*>("access-find-match");auto* text=dialog->findChild<QLineEdit*>("access-find-text");auto* next=dialog->findChild<QPushButton*>("access-find-next");assert(field&&match&&text&&next);
        field->setCurrentIndex(field->findData(QString("Note")));match->setCurrentIndex(1);text->setText("Null");next->click();assert(root->member("CurrentRecord",{}).asNumber()==2&&root->item("Note").kind==VbaValue::Kind::Null);
        text->setText("Is Null");next->click();assert(root->member("CurrentRecord",{}).asNumber()==2);
        text->setText("\"\"");next->click();assert(root->member("CurrentRecord",{}).asNumber()==3&&root->item("Note").kind==VbaValue::Kind::Text&&root->item("Note").asText().empty());
        field->setCurrentIndex(field->findData(QString("Qty")));match->setCurrentIndex(1);text->setText("Null");next->click();assert(root->member("CurrentRecord",{}).asNumber()==3&&root->item("Qty").kind==VbaValue::Kind::Null);
        field->setCurrentIndex(field->findData(QString("Note")));match->setCurrentIndex(0);text->setText("Null");next->click();assert(root->member("CurrentRecord",{}).asNumber()==1&&root->item("Note").asText()=="Null");
        dialog->reject();assert(!form.hasUnsavedChanges()&&form.close());physical();
    } else {
        AccessTableModel records(nullptr,db);records.setTable("native_blank_find");records.setEditStrategy(QSqlTableModel::OnManualSubmit);assert(records.select());
        AccessQueryModel results;results.execute(db,"SELECT Note,Qty FROM native_blank_find ORDER BY ID");
        AccessTableView table;NativeQueryView query;
        QTableView* view=nullptr;int note=0,qty=1;
        if(surface=="table"){table.setModel(&records);view=&table;note=1;qty=2;table.setCurrentIndex(records.index(0,note));table.show();assert(table.openFindDialog());}
        else {query.setModel(&results);view=&query;query.setCurrentIndex(results.index(0,note));query.show();assert(query.openFindDialog());}
        auto* dialog=view->findChild<QDialog*>("native-table-find-dialog");assert(dialog&&dialog->isVisible());
        auto* field=dialog->findChild<QComboBox*>("native-table-find-field");auto* match=dialog->findChild<QComboBox*>("native-table-find-match");auto* text=dialog->findChild<QLineEdit*>("native-table-find-text");auto* next=dialog->findChild<QPushButton*>("native-table-find-next");assert(field&&match&&text&&next);
        field->setCurrentIndex(field->findData(note));match->setCurrentIndex(1);text->setText("Null");next->click();assert(view->currentIndex()==view->model()->index(1,note));
        text->setText("Is Null");next->click();assert(view->currentIndex()==view->model()->index(1,note));
        text->setText("\"\"");next->click();assert(view->currentIndex()==view->model()->index(2,note));
        field->setCurrentIndex(field->findData(qty));match->setCurrentIndex(1);text->setText("Null");next->click();assert(view->currentIndex()==view->model()->index(2,qty));
        field->setCurrentIndex(field->findData(note));match->setCurrentIndex(0);text->setText("Null");next->click();assert(view->currentIndex()==view->model()->index(0,note));
        dialog->reject();assert(!records.isDirty());physical();
    }
    assert(q.exec("DROP TABLE native_blank_find"));q.finish();
}

void testNativeFormattedNullFind(QSqlDatabase db,const QString& surface) {
    using namespace linaccess;
    auto dao=makeDaoDatabase(db);
    const auto execute=[&](const char* statement){dao->member("Execute",{VbaValue::string(statement)});};
    execute("CREATE TABLE NativeFormattedNullFind(ID LONG CONSTRAINT NativeFormattedNullFindPK PRIMARY KEY, Amount CURRENCY, Note TEXT(30))");
    execute("INSERT INTO NativeFormattedNullFind VALUES(1,1.25,'present')");
    execute("INSERT INTO NativeFormattedNullFind VALUES(2,Null,'missing')");
    execute("INSERT INTO NativeFormattedNullFind VALUES(3,0,'zero')");
    updateNativeFieldProperties(db,"NativeFormattedNullFind","Amount",{{"Format",VbaValue::string(R"MASK(0.00;(0.00);"zero";"N/A")MASK")}});
    QSqlQuery q(db);
    const auto physical=[&] {
        QVector<QVariantList> rows;
        assert(q.exec("SELECT ID,Amount,Note,typeof(Amount) FROM NativeFormattedNullFind ORDER BY ID"));
        while(q.next())rows.append({q.value(0),q.value(1),q.value(2),q.value(3)});q.finish();return rows;
    };
    const auto original=physical();
    assert(original.size()==3&&original[0][0].toInt()==1&&!original[0][1].isNull()&&original[0][2].toString()=="present"&&
      original[1][0].toInt()==2&&original[1][1].isNull()&&original[1][2].toString()=="missing"&&
      original[2][0].toInt()==3&&original[2][1].toDouble()==0&&original[2][2].toString()=="zero");
    if(surface=="form"||surface=="form-sheet") {
        QByteArray source=R"FORM(Begin Form
RecordSource ="NativeFormattedNullFind"
DefaultView =0
Begin Section
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
Locked =-1
Format ="0.00;(0.00);""zero"";""N/A"""
ColumnOrder =1
ColumnWidth =2400
Width =3000
Height =500
TabIndex =0
End
Begin TextBox
Name ="Note"
ControlSource ="Note"
ColumnOrder =2
ColumnWidth =2400
Top =600
Width =3000
Height =500
TabIndex =1
End
End
End
)FORM";
        if(surface=="form-sheet")source.replace("DefaultView =0","DefaultView =2");
        AccessFormPreview form("Find formatted Null",source,{},db);form.show();QApplication::setActiveWindow(&form);QApplication::processEvents();auto root=makePreviewFormObject(form);
        QWidget* focus=form.findChild<QLineEdit*>("access-control-Amount");
        QTableView* grid=nullptr;
        if(surface=="form-sheet"){grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());assert(grid->model()->data(grid->model()->index(1,0),Qt::DisplayRole).toString()=="N/A");grid->setCurrentIndex(grid->model()->index(0,0));focus=grid;}
        assert(focus&&focus->isVisible());
        if(!grid) {
            auto* selector=form.findChild<QComboBox*>("access-record-selector");assert(selector&&selector->count()>2);
            selector->setCurrentIndex(2);assert(root->member("CurrentRecord",{}).asNumber()==2&&form.findChild<QLineEdit*>("access-control-Amount")->text()=="N/A");
            selector->setCurrentIndex(1);assert(root->member("CurrentRecord",{}).asNumber()==1);
        }
        focus->setFocus();QApplication::processEvents();QTest::keyClick(focus,Qt::Key_F,Qt::ControlModifier);QApplication::processEvents();
        auto* dialog=form.findChild<QDialog*>("access-find-dialog");assert(dialog&&dialog->isVisible());auto* field=dialog->findChild<QComboBox*>("access-find-field");auto* match=dialog->findChild<QComboBox*>("access-find-match");auto* format=dialog->findChild<QCheckBox*>("access-find-formatted");auto* text=dialog->findChild<QLineEdit*>("access-find-text");auto* next=dialog->findChild<QPushButton*>("access-find-next");assert(field&&match&&format&&text&&next);
        field->setCurrentIndex(field->findData(QString("Amount")));format->setChecked(true);match->setCurrentIndex(1);text->setText("N/A");next->click();
        assert(root->member("CurrentRecord",{}).asNumber()==2&&root->item("Amount").kind==VbaValue::Kind::Null);
        if(!grid)assert(form.findChild<QLineEdit*>("access-control-Amount")->text()=="N/A");
        text->setText("not here");next->click();assert(root->member("CurrentRecord",{}).asNumber()==2&&!form.hasUnsavedChanges());
        format->setChecked(false);match->setCurrentIndex(1);text->setText("Null");next->click();assert(root->member("CurrentRecord",{}).asNumber()==2);
        dialog->reject();assert(form.close());
    } else {
        AccessTableModel records(nullptr,db);records.setTable("NativeFormattedNullFind");records.setSort(records.fieldIndex("ID"),Qt::AscendingOrder);records.setEditStrategy(QSqlTableModel::OnManualSubmit);assert(records.select());
        AccessTableView sheet;sheet.setModel(&records);const int col=records.fieldIndex("Amount");assert(col>=0&&records.index(1,col).data().toString()=="N/A"&&records.index(1,col).data(Qt::EditRole).isNull());sheet.setCurrentIndex(records.index(0,col));sheet.show();assert(sheet.openFindDialog());
        auto* dialog=sheet.findChild<QDialog*>("native-table-find-dialog");assert(dialog&&dialog->isVisible());auto* field=dialog->findChild<QComboBox*>("native-table-find-field");auto* match=dialog->findChild<QComboBox*>("native-table-find-match");auto* format=dialog->findChild<QCheckBox*>("native-table-find-formatted");auto* text=dialog->findChild<QLineEdit*>("native-table-find-text");auto* next=dialog->findChild<QPushButton*>("native-table-find-next");assert(field&&match&&format&&text&&next);
        field->setCurrentIndex(field->findData(col));format->setChecked(true);match->setCurrentIndex(1);text->setText("N/A");next->click();assert(sheet.currentIndex()==records.index(1,col)&&records.index(1,col).data(Qt::EditRole).isNull());
        text->setText("not here");next->click();assert(sheet.currentIndex()==records.index(1,col)&&!records.isDirty());
        format->setChecked(false);match->setCurrentIndex(1);text->setText("Null");next->click();assert(sheet.currentIndex()==records.index(1,col));
        dialog->reject();assert(!records.isDirty());
    }
    assert(physical()==original);execute("DROP TABLE NativeFormattedNullFind");
}

void testDatasheetCheckBoxes(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);
    assert(q.exec("CREATE TABLE native_sheet_checkbox(ID INTEGER PRIMARY KEY AUTOINCREMENT, Flag INTEGER4, Note TEXT DEFAULT 'kept' CHECK(Note <> 'blocked'))"));
    assert(q.exec("INSERT INTO native_sheet_checkbox(Flag,Note) VALUES(-1,'first'),(0,'second'),(NULL,'third')"));
    assert(q.exec("CREATE TABLE native_sheet_hidden_lookup(ID INTEGER PRIMARY KEY, Flag INTEGER4, LookupKey INTEGER4)"));
    assert(q.exec("INSERT INTO native_sheet_hidden_lookup VALUES(1,-1,10),(2,0,20),(3,NULL,30)"));q.finish();
    const QByteArray original=R"FORM(Begin Form
DefaultView =2
RecordsetType =2
RecordSource ="native_sheet_hidden_lookup"
Width =9000
Begin Section
Height =1200
Begin TextBox
Name ="ID"
ControlSource ="ID"
ColumnOrder =1
ColumnWidth =1500
Width =1500
Height =300
End
Begin CheckBox
Name ="Flag"
ControlSource ="Flag"
TripleState =-1
ColumnOrder =2
ColumnWidth =1500
Left =1800
Width =1500
Height =300
End
Begin ComboBox
Name ="HiddenLookup"
ControlSource ="LookupKey"
ColumnOrder =3
ColumnHidden =-1
ColumnWidth =1500
RowSourceType ="Table/Query"
RowSource ="SELECT ID FROM MissingSheetLookup"
ColumnCount =1
BoundColumn =1
Left =3600
Width =1500
Height =300
End
End
End)FORM";
    {
        AccessFormPreview form("Imported hidden lookup and checkbox",original,{},db);form.show();form.resize(900,600);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),flag=root->objectMember("Flag",{}).object,hidden=root->objectMember("HiddenLookup",{}).object;
        auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&grid->model()->columnCount()==2&&grid->model()->rowCount()==3);
        assert(grid->model()->data(grid->model()->index(0,1),Qt::CheckStateRole).toInt()==Qt::Checked);
        assert(grid->model()->data(grid->model()->index(1,1),Qt::CheckStateRole).toInt()==Qt::Unchecked);
        assert(grid->model()->data(grid->model()->index(2,1),Qt::CheckStateRole).toInt()==Qt::PartiallyChecked);
        assert(!(grid->model()->flags(grid->model()->index(0,1))&Qt::ItemIsUserCheckable)&&hidden->member("Value",{}).asNumber()==10);
        int error=0;try{(void)hidden->member("Column",{VbaValue::integer(0)});}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3078||error==3265);
        error=0;try{hidden->assign("ColumnHidden",VbaValue::logical(false));}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);
        assert(grid->isVisible()&&grid->model()->columnCount()==2);
        flag->assign("TripleState",VbaValue::logical(false));assert(grid->model()->data(grid->model()->index(2,1),Qt::CheckStateRole).toInt()==Qt::Unchecked);
        flag->assign("TripleState",VbaValue::logical(true));assert(grid->model()->data(grid->model()->index(2,1),Qt::CheckStateRole).toInt()==Qt::PartiallyChecked);
        grid->setFocus();grid->setCurrentIndex(grid->model()->index(2,1));QApplication::processEvents();assert(root->member("CurrentRecord",{}).asNumber()==3&&flag->member("Value",{}).kind==VbaValue::Kind::Null&&hidden->member("Value",{}).asNumber()==30&&!form.hasUnsavedChanges());
        assert(form.close());
    }
    const QJsonObject control{{"type","CheckBox"},{"name","FlagControl"},{"control_source","Flag"},{"triple_state",true},{"left",4200},{"top",240},{"width",1500},{"height",420}};
    NativeFormOptions options;options.edits=true;options.additions=true;options.deletions=true;options.defaultView=2;
    const QString name="Native sheet checkbox";
    const QJsonObject definition{{"table","native_sheet_checkbox"},{"fields",QJsonArray{"ID","Note"}},{"controls",QJsonArray{control}},{"form_options",options.definition()}};
    (void)nativeStoredForm(name,definition,db);(void)storeNativeDesign(db,"form",name,definition,std::nullopt);
    const auto stored=loadNativeStoredForm(db,name);assert(stored);
    {
        AccessFormPreview form(stored->name,stored->layout,stored->code,db);form.show();form.resize(900,600);QApplication::setActiveWindow(&form);QApplication::processEvents();
        auto root=makePreviewFormObject(form),flag=root->objectMember("FlagControl",{}).object;
        auto* grid=form.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&form.property("la_form_datasheet_editable").toBool()&&grid->model()->rowCount()==4);
        int column=-1;for(int col=0;col<grid->model()->columnCount();++col)if(grid->model()->headerData(col,Qt::Horizontal).toString()=="Flag")column=col;assert(column>=0);
        const auto check=[&](int row){return grid->model()->data(grid->model()->index(row,column),Qt::CheckStateRole).toInt();};
        assert(check(0)==Qt::Checked&&check(1)==Qt::Unchecked&&check(2)==Qt::PartiallyChecked);
        assert(grid->model()->flags(grid->model()->index(0,column))&Qt::ItemIsUserCheckable);
        const auto indicatorAt=[&](int row) {
            const auto idx=grid->model()->index(row,column);grid->scrollTo(idx);QApplication::processEvents();
            QStyleOptionViewItem option;option.initFrom(grid->viewport());option.rect=grid->visualRect(idx);option.features|=QStyleOptionViewItem::HasCheckIndicator;option.checkState=static_cast<Qt::CheckState>(check(row));option.widget=grid;
            const auto indicator=grid->style()->subElementRect(QStyle::SE_ItemViewItemCheckIndicator,&option,grid);
            assert(indicator.isValid()&&grid->viewport()->rect().contains(indicator.center()));return indicator.center();
        };
        const auto click=[&](int row){QTest::mouseClick(grid->viewport(),Qt::LeftButton,Qt::NoModifier,indicatorAt(row));QApplication::processEvents();};
        click(0);assert(check(0)==Qt::Unchecked&&form.hasUnsavedChanges()&&!flag->member("Value",{}).truthy());
        root->member("Undo",{});QApplication::processEvents();assert(check(0)==Qt::Checked&&!form.hasUnsavedChanges());
        // A refused prior row save must neither navigate nor toggle a
        // different physical row, even though its indicator was clicked.
        root->assignItem("Note",VbaValue::string("blocked"));assert(form.hasUnsavedChanges());
        click(1);assert(root->member("CurrentRecord",{}).asNumber()==1&&check(0)==Qt::Checked&&check(1)==Qt::Unchecked&&form.hasUnsavedChanges());
        assert(q.exec("SELECT Note FROM native_sheet_checkbox WHERE ID=1")&&q.next()&&q.value(0).toString()=="first");q.finish();
        root->member("Undo",{});QApplication::processEvents();assert(!form.hasUnsavedChanges());
        // A press navigates, but moving away before release does not toggle.
        const auto pressed=indicatorAt(1);QTest::mousePress(grid->viewport(),Qt::LeftButton,Qt::NoModifier,pressed);QApplication::processEvents();
        assert(root->member("CurrentRecord",{}).asNumber()==2&&check(1)==Qt::Unchecked&&!form.hasUnsavedChanges());
        QTest::mouseRelease(grid->viewport(),Qt::LeftButton,Qt::NoModifier,QPoint(grid->viewport()->width()-2,grid->viewport()->height()-2));QApplication::processEvents();
        assert(check(1)==Qt::Unchecked&&!form.hasUnsavedChanges());
        grid->setCurrentIndex(grid->model()->index(0,0));QApplication::processEvents();assert(root->member("CurrentRecord",{}).asNumber()==1);
        // Passive row click first switches to its record and then toggles only that row.
        click(1);assert(root->member("CurrentRecord",{}).asNumber()==2&&check(1)==Qt::PartiallyChecked&&flag->member("Value",{}).kind==VbaValue::Kind::Null&&form.hasUnsavedChanges());
        click(2);assert(root->member("CurrentRecord",{}).asNumber()==3&&check(2)==Qt::Checked&&flag->member("Value",{}).truthy()&&form.hasUnsavedChanges());
        root->assign("Dirty",VbaValue::logical(false));QApplication::processEvents();assert(!form.hasUnsavedChanges());
        assert(q.exec("SELECT ID,Flag,Note FROM native_sheet_checkbox ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toInt()==-1&&q.value(2).toString()=="first"&&q.next()&&q.value(0).toInt()==2&&q.value(1).isNull()&&q.value(2).toString()=="second"&&q.next()&&q.value(0).toInt()==3&&q.value(1).toInt()==-1&&q.value(2).toString()=="third"&&!q.next());q.finish();
        click(3);assert(root->member("NewRecord",{}).truthy()&&flag->member("Value",{}).truthy()&&form.hasUnsavedChanges());
        root->assign("Dirty",VbaValue::logical(false));QApplication::processEvents();assert(q.exec("SELECT ID,Flag,Note FROM native_sheet_checkbox WHERE ID=4")&&q.next()&&q.value(1).toInt()==-1&&q.value(2).toString()=="kept"&&!q.next());q.finish();
        assert(form.close());
    }
    assert(q.exec("DELETE FROM main._la_objects WHERE kind='form' AND name='Native sheet checkbox'"));
    assert(q.exec("DROP TABLE native_sheet_hidden_lookup")&&q.exec("DROP TABLE native_sheet_checkbox"));q.finish();
}

void testNativeBoundPrefixes(QSqlDatabase db) {
    QSqlQuery query(db);
    assert(query.exec(R"SQL(CREATE TABLE prefix_fields(
        "Customer Name" TEXT, "customer-name" TEXT, "1st" TEXT, "_1st" TEXT,
        "BTNneu" TEXT, "btnSpeichern" TEXT, "btnAktion" TEXT
    ))SQL"));
    const auto rejected=[&](const QJsonObject& definition) {
        try { (void)linaccess::nativeStoredForm("AmbiguousPrefixes",definition,db); }
        catch(const linaccess::VbaRuntimeError& error) {
            assert(error.number==5);
            return;
        }
        assert(false && "Expected native stored form to reject an event prefix collision");
    };
    rejected({{"table","prefix_fields"},{"fields",QJsonArray{"Customer Name","customer-name"}}});
    rejected({{"table","prefix_fields"},{"fields",QJsonArray{"1st","_1st"}},{"controls",QJsonArray{}}});
    for(const auto* name:{"BTNneu","btnSpeichern","btnAktion"})
        rejected({{"table","prefix_fields"},{"fields",QJsonArray{QString::fromLatin1(name)}}});
    rejected({{"table","prefix_fields"},{"fields",QJsonArray{"Customer Name"}},
              {"controls",QJsonArray{QJsonObject{{"name","customer_name"},{"type","TextBox"}}}}});

    const QJsonObject definition{{"table","prefix_fields"},{"fields",QJsonArray{"Customer Name","1st"}},
                                 {"vba","Private Sub Customer_Name_Change()\nEnd Sub\n"}};
    const auto native=linaccess::nativeStoredForm("DistinctPrefixes",definition,db);
    const auto parsed=linaccess::parseAccessFormLayout(QString::fromUtf8(native.layout));
    int boundControls=0;
    for(const auto& control:parsed.controls) {
        if(control.type!="TextBox") continue;
        ++boundControls;
        assert(control.name==control.controlSource);
        if(control.name=="Customer Name") {
            assert(control.eventProcPrefix=="Customer_Name");
            assert(control.onChange=="[Event Procedure]");
        } else {
            assert(control.name=="1st");
            assert(control.eventProcPrefix=="_1st");
        }
    }
    assert(boundControls==2);
    assert(query.exec("DROP TABLE prefix_fields"));
}

void exerciseTextBoxMouseMove(QSqlDatabase db) {
    using linaccess::AccessDocumentKind;
    using linaccess::VbaExecutionStatus;
    const QString code=R"VBA(Private Sub first_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
If VarType(Button)<>2 Or VarType(Shift)<>2 Or VarType(X)<>4 Or VarType(Y)<>4 Then Err.Raise 13
If X=75 Then Err.Raise 5
If X=90 Then
    DoCmd.Close acForm,Me.Name
Else
    Me.Tag=CStr(Button) & ":" & CStr(Shift) & ":" & CStr(X) & ":" & CStr(Y)
End If
End Sub
Private Function RememberMove()
Me.Tag="expression"
End Function
Private Sub Extra_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Me.Tag="extra"
End Sub
Private Sub Other_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
If VarType(Button)<>2 Or VarType(Shift)<>2 Or VarType(X)<>4 Or VarType(Y)<>4 Then Err.Raise 13
Me.Tag="button:" & CStr(Button) & ":" & CStr(Shift) & ":" & CStr(X) & ":" & CStr(Y)
End Sub
Private Sub btnSpeichern_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
If Button<>0 Or Shift<>1 Or X<>45 Or Y<>60 Then Err.Raise 5
Me.Tag="generated-save-move"
End Sub
)VBA";
    const auto stored=linaccess::nativeStoredForm("Mouse Move Form",{
        {"table","native_designed_records"},
        {"fields",QJsonArray{"first","second value"}},
        {"field_events",QJsonObject{{"second value",QJsonObject{{"onmousemove","=RememberMove()"}}}}},
        {"controls",QJsonArray{
            QJsonObject{{"type","TextBox"},{"name","Extra"}},
            QJsonObject{{"type","TextBox"},{"name","Silent"}},
            QJsonObject{{"type","CommandButton"},{"name","Other"}}
        }},
        {"vba",code}
    },db);
    const auto imported=linaccess::parseAccessFormLayout(QString::fromUtf8(stored.layout));
    QMap<QString,QString> bindings;
    for(const auto& control:imported.controls) bindings.insert(control.name,control.onMouseMove);
    assert(bindings.value("first")=="[Event Procedure]" && bindings.value("second value")=="=RememberMove()");
    assert(bindings.value("Extra")=="[Event Procedure]" && bindings.value("Silent").isEmpty() && bindings.value("Other")=="[Event Procedure]" && bindings.value("btnSpeichern")=="[Event Procedure]");

    QPointer<AccessFormPreview> form=AccessFormPreview::showDocument(AccessDocumentKind::Form,stored.name,stored.layout,stored.code,db);
    assert(form);
    auto* first=form->findChild<QLineEdit*>("access-control-first");
    auto* second=form->findChild<QLineEdit*>("access-control-second value");
    auto* extra=form->findChild<QLineEdit*>("access-control-Extra");
    auto* silent=form->findChild<QLineEdit*>("access-control-Silent");
    auto* other=form->findChild<QPushButton*>("access-control-Other");auto* save=form->findChild<QPushButton*>("access-control-btnSpeichern");
    assert(first && first->hasMouseTracking() && second && second->hasMouseTracking());
    assert(extra && extra->hasMouseTracking() && silent && other && other->hasMouseTracking() && save && save->hasMouseTracking());
    const auto move=[](QWidget* widget,QPointF position,Qt::MouseButtons buttons=Qt::NoButton,
        Qt::KeyboardModifiers modifiers=Qt::NoModifier) {
        QMouseEvent event(QEvent::MouseMove,position,QPointF(widget->mapToGlobal(position.toPoint())),Qt::NoButton,buttons,modifiers);
        QApplication::sendEvent(widget,&event);
    };
    const auto root=makePreviewFormObject(*form);
    const auto tag=[&] { return root->member("Tag",{}).asText(); };
    const QString firstEvent="control:first:MouseMove";
    assert(!form->eventResult(firstEvent));
    move(first,{3.5,4});
    assert(tag()=="0:0:52.5:60" && form->eventResult(firstEvent)->status==VbaExecutionStatus::Completed);
    move(first,{4,3},Qt::LeftButton|Qt::RightButton|Qt::MiddleButton,Qt::ShiftModifier|Qt::ControlModifier|Qt::AltModifier);
    assert(tag()=="7:7:60:45" && !form->hasUnsavedChanges() && first->text()=="before");
    move(silent,{3,4},Qt::LeftButton);
    assert(tag()=="7:7:60:45" && !form->eventResult("control:Silent:MouseMove"));
    move(other,{3,4},Qt::LeftButton,Qt::ControlModifier);
    assert(tag()=="button:1:2:45:60" && form->eventResult("control:Other:MouseMove")->status==VbaExecutionStatus::Completed);
    move(save,{3,4},Qt::NoButton,Qt::ShiftModifier);
    assert(tag()=="generated-save-move" && form->eventResult("control:btnSpeichern:MouseMove")->status==VbaExecutionStatus::Completed && !form->hasUnsavedChanges());
    move(first,{4,3},Qt::ExtraButton1);
    assert(form->eventResult(firstEvent)->status==VbaExecutionStatus::Unsupported && form->eventResult(firstEvent)->errorNumber==3251);
    move(first,{5,3});
    assert(form->eventResult(firstEvent)->status==VbaExecutionStatus::Error && form->eventResult(firstEvent)->errorNumber==5);
    move(second,{3,4});
    assert(tag()=="expression" && form->eventResult("control:second value:MouseMove")->status==VbaExecutionStatus::Completed);
    move(extra,{3,4});
    assert(tag()=="extra" && !form->hasUnsavedChanges());
    move(first,{6,3});
    assert(form && !form->isVisible() && form->eventResult(firstEvent)->status==VbaExecutionStatus::Completed);
    assert(!AccessFormPreview::projectObjectLoaded(db,AccessDocumentKind::Form,stored.name));
    disposeStoredFormEvents();
    assert(!form);
}

void exerciseAuthoredApplyFilter(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("CREATE TABLE native_authored_apply_filter(ID INTEGER PRIMARY KEY,Note TEXT)"));assert(q.exec("INSERT INTO native_authored_apply_filter VALUES(1,'same'),(2,'other'),(3,'same')"));q.finish();
    const QString name="Native authored ApplyFilter";
    const QString code=R"VBA(Private Sub Form_ApplyFilter(Cancel As Integer, ApplyType As Integer)
Me.Tag=CStr(ApplyType)
If Me.Caption="deny" Then Cancel=True
If Me.Caption="adjust" And ApplyType=acApplyFilter Then Me.Filter="[ID]=3"
End Sub
Private Sub Form_Filter(Cancel As Integer, FilterType As Integer)
Me.Tag="F" & CStr(FilterType)
Me.Filter=""
End Sub
)VBA";
    QAction* create=nullptr;for(auto* action:window.findChild<QToolBar*>()->actions())if(action->text()=="+ Formular")create=action;assert(create);
    QTimer::singleShot(0,&window,[&]{
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText(name);designer->findChild<QComboBox*>("native-form-source")->setCurrentText("native_authored_apply_filter");designer->findChild<QPlainTextEdit*>("native-form-vba")->setPlainText(code);
        QTimer::singleShot(0,designer,[&]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-form-event-editor");
            auto* event=dialog->findChild<QComboBox*>("native-form-event-event");auto* mode=dialog->findChild<QComboBox*>("native-form-event-mode");assert(event&&mode&&event->findText("OnApplyFilter")>=0);event->setCurrentText("OnApplyFilter");
            auto* model=qobject_cast<QStandardItemModel*>(mode->model());assert(model&&mode->currentIndex()==0&&!model->item(1)->isEnabled()&&!model->item(2)->isEnabled());mode->setCurrentIndex(3);
            event->setCurrentText("OnFilter");assert(mode->currentIndex()==0&&!model->item(1)->isEnabled()&&!model->item(2)->isEnabled());mode->setCurrentIndex(3);
            dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
        });designer->findChild<QPushButton*>("native-form-event-bindings")->click();designer->findChild<QPushButton*>("native-form-save")->click();
    });create->trigger();
    const auto definition=[&]{assert(q.prepare("SELECT definition FROM _la_objects WHERE kind='form' AND name=?"));q.addBindValue(name);assert(q.exec()&&q.next());const auto value=QJsonDocument::fromJson(q.value(0).toByteArray()).object();q.finish();return value;};
    const auto original=definition();assert(original.value("events").toObject().value("OnApplyFilter")=="[Event Procedure]"&&original.value("events").toObject().value("OnFilter")=="[Event Procedure]");
    auto automatic=original;automatic.remove("events");{const auto automaticLayout=parseAccessFormLayout(QString::fromUtf8(nativeStoredForm(name,automatic,db).layout));assert(automaticLayout.events.value("onapplyfilter")=="[Event Procedure]"&&automaticLayout.events.value("onfilter")=="[Event Procedure]");}
    for(const auto& bad:{QString("SomeMacro"),QString("=SomeFunction()")}) {auto invalid=original;invalid.insert("events",QJsonObject{{"OnApplyFilter",bad}});int error=0;try{(void)nativeStoredForm(name,invalid,db);}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);}
    auto stored=loadNativeStoredForm(db,name);assert(stored&&parseAccessFormLayout(QString::fromUtf8(stored->layout)).events.value("onapplyfilter")=="[Event Procedure]");
    auto* records=window.findChild<QMenu*>("native-records-menu");assert(records);auto* select=records->findChild<QAction*>("native-filter-selection");auto* remove=records->findChild<QAction*>("native-filter-remove");assert(select&&remove);
    const auto open=[&](const NativeStoredForm& value){auto* form=AccessFormPreview::showDocument(AccessDocumentKind::Form,value.name,value.layout,value.code,db,&window);assert(form);form->show();QApplication::setActiveWindow(form);QApplication::processEvents();return form;};
    const auto refresh=[&](AccessFormPreview* form){QApplication::setActiveWindow(form);auto* note=form->findChild<QLineEdit*>("access-control-Note");assert(note&&note->isVisible());note->setFocus();note->deselect();QApplication::processEvents();assert(note->hasFocus()&&QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection));};
    {auto* form=open(*stored);auto root=makePreviewFormObject(*form);const auto count=[&]{return root->member("RecordsetClone",{}).object->member("RecordCount",{}).asNumber();};
     root->assign("Caption",VbaValue::string("deny"));refresh(form);assert(select->isEnabled());select->trigger();assert(count()==3&&!root->member("FilterOn",{}).truthy()&&root->member("Tag",{}).asText()=="1");
     root->assign("Caption",VbaValue::string("allow"));refresh(form);select->trigger();assert(count()==2&&root->member("FilterOn",{}).truthy());refresh(form);remove->trigger();assert(count()==3&&root->member("Tag",{}).asText()=="0");assert(form->close());disposeStoredFormEvents();}
    // The identical native authored source also opens in explicit Datasheet
    // View and uses its actual selected grid cell and bound callback.
    NativeStandardModuleHost host(&window,db,[]{});auto commands=host.applicationObject()->member("DoCmd",{}).object;commands->member("OpenForm",{VbaValue::string(name.toStdString()),VbaValue::integer(3)});
    AccessFormPreview* sheet=nullptr;for(const auto& candidate:AccessFormPreview::projectDocuments(db))if(candidate&&candidate->documentName()==name)sheet=candidate;assert(sheet);
    auto sheetRoot=makePreviewFormObject(*sheet);auto* grid=sheet->findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&sheetRoot->member("CurrentView",{}).asNumber()==2);
    const auto count=[&]{return sheetRoot->member("RecordsetClone",{}).object->member("RecordCount",{}).asNumber();};
    const auto refreshSheet=[&]{QApplication::setActiveWindow(sheet);grid->setFocus();QApplication::processEvents();assert(grid->hasFocus()&&QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection));};
    int noteColumn=-1;for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()=="Note")noteColumn=i;assert(noteColumn>=0&&count()==3);grid->setCurrentIndex(grid->model()->index(0,noteColumn));
    sheetRoot->assign("Caption",VbaValue::string("deny"));refreshSheet();assert(select->isEnabled());select->trigger();assert(count()==3&&!sheetRoot->member("FilterOn",{}).truthy()&&sheetRoot->member("Tag",{}).asText()=="1");
    sheetRoot->assign("Caption",VbaValue::string("adjust"));refreshSheet();select->trigger();QApplication::processEvents();assert(count()==1&&sheetRoot->item("ID").asNumber()==3&&sheetRoot->member("Filter",{}).asText()=="[ID]=3"&&grid->currentIndex().column()==noteColumn);
    sheetRoot->assign("Caption",VbaValue::string("allow"));refreshSheet();assert(remove->isEnabled());remove->trigger();assert(count()==3&&sheetRoot->member("Tag",{}).asText()=="0");
    auto* reapply=records->findChild<QAction*>("native-filter-apply");assert(reapply);refreshSheet();assert(reapply->isEnabled());reapply->trigger();assert(count()==1&&sheetRoot->item("ID").asNumber()==3&&sheetRoot->member("Tag",{}).asText()=="1");
    refreshSheet();remove->trigger();assert(count()==3&&sheetRoot->item("ID").asNumber()==3);
    auto* exclude=records->findChild<QAction*>("native-filter-exclude-selection");assert(exclude);refreshSheet();assert(exclude->isEnabled());exclude->trigger();assert(count()==1&&sheetRoot->item("ID").asNumber()==2);
    sheetRoot->assign("Tag",VbaValue::string(""));commands->member("ShowAllRecords",{});assert(count()==3&&sheetRoot->member("Tag",{}).asText().empty());
    sheetRoot->assign("OrderBy",VbaValue::string("[ID] DESC"));sheetRoot->assign("OrderByOn",VbaValue::logical(true));commands->member("GoToRecord",{VbaValue::missing(),VbaValue::missing(),VbaValue::integer(2)});assert(sheetRoot->item("ID").asNumber()==3);
    grid->setCurrentIndex(grid->model()->index(0,noteColumn));sheetRoot->assign("Caption",VbaValue::string("allow"));refreshSheet();assert(select->isEnabled());select->trigger();assert(count()==2&&sheetRoot->member("OrderByOn",{}).truthy()&&sheetRoot->member("FilterOn",{}).truthy()&&sheetRoot->item("ID").asNumber()==3);
    sheetRoot->assign("Caption",VbaValue::string("deny"));refreshSheet();remove->trigger();assert(count()==2&&sheetRoot->member("OrderByOn",{}).truthy()&&sheetRoot->member("FilterOn",{}).truthy());
    sheetRoot->assign("Caption",VbaValue::string("allow"));refreshSheet();remove->trigger();assert(count()==3&&!sheetRoot->member("OrderByOn",{}).truthy()&&!sheetRoot->member("FilterOn",{}).truthy()&&sheetRoot->item("ID").asNumber()==3);
    refreshSheet();assert(reapply->isEnabled());reapply->trigger();assert(count()==2&&sheetRoot->member("OrderByOn",{}).truthy()&&sheetRoot->member("FilterOn",{}).truthy()&&grid->currentIndex().column()==noteColumn);
    // The same real selected grid field admits Filter For input. Keep the
    // selected column and bound procedure when the criterion reloads rows.
    sheetRoot->assign("Caption",VbaValue::string("allow"));refreshSheet();remove->trigger();assert(count()==3);
    const auto contextMenu=[&]{refreshSheet();grid->scrollTo(grid->currentIndex());QApplication::processEvents();const auto pos=grid->visualRect(grid->currentIndex()).center();QContextMenuEvent event(QContextMenuEvent::Mouse,pos,grid->viewport()->mapToGlobal(pos));QApplication::sendEvent(grid->viewport(),&event);QApplication::processEvents();auto* menu=sheet->findChild<QMenu*>("access-form-filter-context");assert(menu&&menu->isVisible());return QPointer<QMenu>(menu);};
    const auto inputOf=[&](QMenu* menu){auto* input=menu->findChild<QLineEdit*>("access-form-filter-for-input");assert(input&&input->isVisible());QTest::mouseClick(input,Qt::LeftButton);QApplication::processEvents();assert(input->hasFocus());return QPointer<QLineEdit>(input);};
    grid->setCurrentIndex(grid->model()->index(0,noteColumn));sheetRoot->assign("Caption",VbaValue::string("deny"));auto popup=contextMenu();auto input=inputOf(popup);input->setText("same");QTest::keyClick(input,Qt::Key_Return);QApplication::processEvents();assert((!popup||!popup->isVisible())&&count()==3&&!sheetRoot->member("FilterOn",{}).truthy()&&sheetRoot->member("Tag",{}).asText()=="1");disposeStoredFormEvents();
    sheetRoot->assign("Caption",VbaValue::string("allow"));popup=contextMenu();input=inputOf(popup);input->setText("same");QTest::keyClick(input,Qt::Key_Tab);QApplication::processEvents();assert(popup&&popup->isVisible()&&input&&input->hasFocus()&&count()==2&&grid->currentIndex().column()==noteColumn);
    input->setText("s*");QTest::keyClick(input,Qt::Key_Return);QApplication::processEvents();assert((!popup||!popup->isVisible())&&count()==2&&sheetRoot->member("FilterOn",{}).truthy()&&grid->currentIndex().column()==noteColumn);disposeStoredFormEvents();
    // The actual authored Filter event clears prior criteria before the
    // datasheet's blank criteria row opens with its real column geometry.
    auto* byForm=records->findChild<QAction*>("native-filter-by-form");assert(byForm);refreshSheet();assert(byForm->isEnabled());
    QTimer::singleShot(0,&window,[&]{auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="access-filter-by-form"&&sheetRoot->member("Tag",{}).asText()=="F0");auto* tabs=dialog->findChild<QTabWidget*>("access-filter-by-form-tabs");assert(tabs&&tabs->count()==2);auto* input=tabs->widget(0)->findChild<QLineEdit*>("access-filter-by-form-note");assert(input&&input->text().isEmpty()&&input->width()==qMax(20,grid->columnWidth(noteColumn)));input->setText("other");dialog->findChild<QPushButton*>("access-filter-by-form-apply")->click();});
    byForm->trigger();assert(count()==1&&sheetRoot->item("ID").asNumber()==2&&sheetRoot->member("Tag",{}).asText()=="1"&&grid->currentIndex().column()==noteColumn);
    assert(sheet->close());disposeStoredFormEvents();
    // Explicitly suppress the same saved procedure using the real designer.
    auto* explorer=window.findChild<QTreeWidget*>("database-explorer");assert(explorer);QTreeWidgetItem* entry=nullptr;
    for(auto* item:explorer->findItems(name,Qt::MatchExactly|Qt::MatchRecursive,0))if(item->data(0,Qt::UserRole).toString()=="form")entry=item;
    assert(entry);explorer->setCurrentItem(entry);auto* view=window.findChild<QMenu*>("native-view-menu");auto* edit=window.findChild<QAction*>("native-form-edit");assert(view&&edit&&QMetaObject::invokeMethod(view,"aboutToShow",Qt::DirectConnection)&&edit->isEnabled());
    QTimer::singleShot(0,&window,[&]{auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-form-designer");
        QTimer::singleShot(0,designer,[&]{auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-form-event-editor");auto* event=dialog->findChild<QComboBox*>("native-form-event-event");auto* mode=dialog->findChild<QComboBox*>("native-form-event-mode");assert(event->findText("OnFilter")>=0);event->setCurrentText("OnApplyFilter");assert(mode->currentIndex()==3);mode->setCurrentIndex(4);dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();});
        designer->findChild<QPushButton*>("native-form-event-bindings")->click();designer->findChild<QPushButton*>("native-form-save")->click();designer->reject();
    });edit->trigger();
    const auto disabled=definition();assert(disabled.value("events").toObject().contains("OnApplyFilter")&&disabled.value("events").toObject().value("OnApplyFilter").toString().isEmpty());
    stored=loadNativeStoredForm(db,name);assert(stored&&parseAccessFormLayout(QString::fromUtf8(stored->layout)).events.value("onapplyfilter").isEmpty());
    {auto* form=open(*stored);auto root=makePreviewFormObject(*form);root->assign("Caption",VbaValue::string("deny"));refresh(form);select->trigger();assert(root->member("RecordsetClone",{}).object->member("RecordCount",{}).asNumber()==2&&root->member("Tag",{}).asText().empty());assert(form->close());disposeStoredFormEvents();}
    assert(window.deleteDatabaseObject(2,name).value("error").toInt()==0);assert(q.exec("SELECT ID,Note FROM native_authored_apply_filter ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toString()=="same"&&q.next()&&q.value(0).toInt()==2&&q.value(1).toString()=="other"&&q.next()&&q.value(0).toInt()==3&&q.value(1).toString()=="same"&&!q.next());q.finish();assert(q.exec("DROP TABLE native_authored_apply_filter"));q.finish();
}

void exerciseAuthoredKeysAndDeletion(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE native_key_delete_probe(v TEXT)") && sql.exec("INSERT INTO native_key_delete_probe VALUES('first'),('second')"));sql.finish();
    assert(sql.exec("CREATE TABLE native_key_delete_trace(event TEXT)"));sql.finish();
    const QString code=R"VBA(Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
CurrentDb.Execute "INSERT INTO native_key_delete_trace VALUES('FD')"
End Sub
Private Sub Form_KeyPress(KeyAscii As Integer)
CurrentDb.Execute "INSERT INTO native_key_delete_trace VALUES('FP')"
If KeyAscii=97 Then KeyAscii=65
End Sub
Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
CurrentDb.Execute "INSERT INTO native_key_delete_trace VALUES('FU')"
End Sub
Private Sub v_KeyDown(KeyCode As Integer, Shift As Integer)
CurrentDb.Execute "INSERT INTO native_key_delete_trace VALUES('CD')"
End Sub
Private Sub v_KeyPress(KeyAscii As Integer)
CurrentDb.Execute "INSERT INTO native_key_delete_trace VALUES('CP')"
If KeyAscii=65 Then KeyAscii=66
End Sub
Private Sub v_KeyUp(KeyCode As Integer, Shift As Integer)
CurrentDb.Execute "INSERT INTO native_key_delete_trace VALUES('CU')"
End Sub
Private Sub Form_Delete(Cancel As Integer)
If Me.Tag="deny-delete" Then Cancel=True
End Sub
Private Sub Form_BeforeDelConfirm(Cancel As Integer, Response As Integer)
If Me.Tag="deny-confirm" Then Cancel=True
Response=0
End Sub
Private Sub Form_AfterDelConfirm(Status As Integer)
Me.Tag=CStr(Status)
End Sub
)VBA";
    QAction* create=nullptr;for(auto* action:window.findChild<QToolBar*>()->actions()) if(action->text()=="+ Formular") create=action;assert(create);
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText("Native key delete probe");
        designer->findChild<QComboBox*>("native-form-source")->setCurrentText("native_key_delete_probe");
        designer->findChild<QPlainTextEdit*>("native-form-vba")->setPlainText(code);
        QTimer::singleShot(0,designer,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-form-options-dialog");
            auto* center=dialog->findChild<QCheckBox*>("native-form-option-auto-center");assert(center&&!center->isChecked());
            auto* filters=dialog->findChild<QCheckBox*>("native-form-option-allow-filters");assert(filters&&filters->isChecked());
            auto* box=dialog->findChild<QCheckBox*>("native-form-option-control-box");auto* close=dialog->findChild<QCheckBox*>("native-form-option-close-button");
            auto* minmax=dialog->findChild<QComboBox*>("native-form-option-min-max-buttons");
            assert(box&&box->isChecked()&&close&&close->isChecked()&&minmax&&minmax->currentIndex()==3);
            center->setChecked(true);box->setChecked(false);close->setChecked(false);minmax->setCurrentIndex(1);filters->setChecked(false);
            dialog->findChild<QDialogButtonBox*>("native-form-options-buttons")->button(QDialogButtonBox::RestoreDefaults)->click();
            assert(!center->isChecked()&&box->isChecked()&&close->isChecked()&&minmax->currentIndex()==3&&filters->isChecked());
            center->setChecked(true);box->setChecked(false);close->setChecked(false);minmax->setCurrentIndex(1);filters->setChecked(false);
            dialog->findChild<QCheckBox*>("native-form-option-key-preview")->setChecked(true);
            dialog->findChild<QComboBox*>("native-form-option-cycle")->setCurrentIndex(1);
            dialog->findChild<QDialogButtonBox*>("native-form-options-buttons")->button(QDialogButtonBox::Ok)->click();
        });
        designer->findChild<QPushButton*>("native-form-options")->click();
        designer->findChild<QPushButton*>("native-form-save")->click();
    });create->trigger();
    const auto stored=loadNativeStoredForm(db,"Native key delete probe");assert(stored);
    const auto parsed=parseAccessFormLayout(QString::fromUtf8(stored->layout));
    assert(parsed.keyPreview && parsed.cycle==1 && parsed.autoCenter && !parsed.allowFilters && !parsed.controlBox && !parsed.closeButton && parsed.minMaxButtons==1 && parsed.events.value("ondelete")=="[Event Procedure]" && parsed.events.value("beforedelconfirm")=="[Event Procedure]" && parsed.events.value("afterdelconfirm")=="[Event Procedure]");
    // Reject macro bindings before any record command is allowed.
    int error=0;try {(void)nativeStoredForm("Wrong Binding",{{"table","native_key_delete_probe"},{"events",QJsonObject{{"OnDelete","SomeMacro"}}}},db);}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);
    {
        auto badLayout=stored->layout;badLayout.replace("OnDelete = \"[Event Procedure]\"","OnDelete = \"SomeMacro\"");
        AccessFormPreview bad("Bad Imported Delete",badLayout,stored->code,db);bad.show();QApplication::processEvents();
        error=0;try {makePreviewApplicationObject(bad)->member("DoCmd",{}).object->member("RunCommand",{VbaValue::integer(223)});}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);assert(bad.close());
    }
    for(int reopen=0;reopen<2;++reopen) {
        QPointer<AccessFormPreview> form=AccessFormPreview::showDocument(AccessDocumentKind::Form,stored->name,stored->layout,stored->code,db);assert(form && form->hasDataSource());
        auto root=makePreviewFormObject(*form);auto* field=form->findChild<QLineEdit*>("access-control-v");auto* selector=form->findChild<QComboBox*>("access-record-selector");
        assert(field && selector && root->member("KeyPreview",{}).truthy() && root->member("Cycle",{}).asNumber()==1 && root->member("AutoCenter",{}).truthy()&&!root->member("AllowFilters",{}).truthy());
        assert(!form->findChild<QLineEdit*>("access-filter")->isEnabled()&&!form->findChild<QCheckBox*>("access-filter-on")->isEnabled());
        assert(!root->member("ControlBox",{}).truthy()&&!root->member("CloseButton",{}).truthy()&&root->member("MinMaxButtons",{}).asNumber()==1);
        assert(!form->windowFlags().testFlag(Qt::WindowSystemMenuHint)&&!form->windowFlags().testFlag(Qt::WindowCloseButtonHint)&&!form->windowFlags().testFlag(Qt::WindowMinimizeButtonHint));
        assert(sql.exec("DELETE FROM native_key_delete_trace"));
        QApplication::setActiveWindow(form);field->setFocus();QApplication::processEvents();field->selectAll();QTest::keyClicks(field,"a");assert(field->text()=="B");
        assert(sql.exec("SELECT event FROM native_key_delete_trace ORDER BY rowid"));QStringList trace;while(sql.next())trace.append(sql.value(0).toString());sql.finish();assert(trace==QStringList({"FD","CD","FP","CP","FU","CU"}));
        root->member("Undo",{});
        auto* save=form->findChild<QPushButton*>("access-control-btnSpeichern");assert(save);save->setFocus();QApplication::processEvents();QTest::keyClick(save,Qt::Key_Tab);assert(field->hasFocus() && selector->currentIndex()==1);
        if(!reopen) {
            const auto count=[&] {assert(sql.exec("SELECT COUNT(*) FROM native_key_delete_probe") && sql.next());const auto n=sql.value(0).toInt();sql.finish();return n;};
            auto commands=makePreviewApplicationObject(*form)->member("DoCmd",{}).object;
            const auto remove=[&] {int result=0;try {commands->member("RunCommand",{VbaValue::integer(223)});}catch(const VbaRuntimeError& err){result=err.number;}return result;};
            root->assign("Tag",VbaValue::string("deny-delete"));assert(remove()==2501 && count()==2);
            root->assign("Tag",VbaValue::string("deny-confirm"));assert(remove()==2501 && count()==2 && root->member("Tag",{}).asText()=="1");
            root->assign("Tag",VbaValue::string("allow"));assert(remove()==0 && count()==1 && root->member("Tag",{}).asText()=="0");
        }
        assert(form->close());disposeStoredFormEvents();
    }
    assert(sql.exec("SELECT v FROM native_key_delete_probe") && sql.next() && sql.value(0).toString()=="second" && !sql.next());sql.finish();
    // Repeat the established cancellation sequence through the actual
    // native authored Form View Records menu on a disposable new row.
    assert(sql.exec("INSERT INTO native_key_delete_probe VALUES('menu-delete')"));sql.finish();
    auto* menuForm=AccessFormPreview::showDocument(AccessDocumentKind::Form,stored->name,stored->layout,stored->code,db,&window);assert(menuForm);menuForm->show();QApplication::setActiveWindow(menuForm);QApplication::processEvents();
    auto menuRoot=makePreviewFormObject(*menuForm);auto* field=menuForm->findChild<QLineEdit*>("access-control-v");auto* records=window.findChild<QMenu*>("native-records-menu");assert(field&&records);auto* last=records->findChild<QAction*>("native-record-last");auto* del=records->findChild<QAction*>("native-record-delete");assert(last&&del);
    const auto refresh=[&]{QApplication::setActiveWindow(menuForm);field->setFocus();QApplication::processEvents();assert(field->hasFocus()&&QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection));};
    const auto count=[&]{assert(sql.exec("SELECT count(*) FROM native_key_delete_probe")&&sql.next());const int n=sql.value(0).toInt();sql.finish();return n;};
    refresh();assert(last->isEnabled());last->trigger();assert(menuRoot->item("v").asText()=="menu-delete"&&count()==2);
    menuRoot->assign("Tag",VbaValue::string("deny-delete"));refresh();assert(del->isEnabled());del->trigger();assert(count()==2&&menuRoot->item("v").asText()=="menu-delete");
    menuRoot->assign("Tag",VbaValue::string("deny-confirm"));refresh();assert(del->isEnabled());del->trigger();assert(count()==2&&menuRoot->member("Tag",{}).asText()=="1");
    menuRoot->assign("Tag",VbaValue::string("allow"));refresh();assert(del->isEnabled());del->trigger();assert(count()==1&&menuRoot->member("Tag",{}).asText()=="0");
    assert(menuForm->close());disposeStoredFormEvents();assert(sql.exec("SELECT v FROM native_key_delete_probe")&&sql.next()&&sql.value(0).toString()=="second"&&!sql.next());sql.finish();
    assert(window.deleteDatabaseObject(2,"Native key delete probe").value("error").toInt()==0);
    assert(sql.exec("DROP TABLE native_key_delete_probe") && sql.exec("DROP TABLE native_key_delete_trace"));sql.finish();
}

void exerciseAuthoredCalendarDefaults(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE native_default_dates(id INTEGER PRIMARY KEY AUTOINCREMENT, fixed DATETIME, stamp DATETIME, note TEXT)"));sql.finish();
    QAction* create=nullptr;for(auto* action:window.findChild<QToolBar*>()->actions())if(action->text()=="+ Formular")create=action;assert(create);
    QTimer::singleShot(0,&window,[&]{
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText("Native Calendar Defaults");
        designer->findChild<QComboBox*>("native-form-source")->setCurrentText("native_default_dates");
        auto* fields=designer->findChild<QListWidget*>("native-form-fields");assert(fields&&fields->count()==4);
        for(int i=0;i<fields->count();++i)fields->item(i)->setCheckState(Qt::Unchecked);
        QTimer::singleShot(0,&window,[&]{
            auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-form-controls-editor");
            auto* grid=editor->findChild<QTableWidget*>("native-form-controls-grid");auto* add=editor->findChild<QPushButton*>("native-form-controls-add");assert(grid&&add);
            const QStringList names{"FixedDate","StampDate","ClockTime","NoteText","PureNumber","PureText","RefNumber","RefText","DigitCode","NextCode"},sources{"fixed","stamp","","note","","","","","",""},defaults{"=DateAdd(\"m\",1,DateSerial(2024,1,31))","Now()","Time()","","=(2+3)*4","=\"A\" & \"B\"","=Forms![Native Calendar Defaults]![PureNumber]+3","=UCase([PureText]) & \"!\"","\"1234\"",""};
            for(int i=0;i<names.size();++i){add->click();grid->item(i,1)->setText(names[i]);grid->item(i,3)->setText(sources[i]);grid->item(i,5)->setText(QString::number(240+420*i));grid->item(i,14)->setText(defaults[i]);}
            grid->item(0,14)->setText("=DLookup(\"fixed\",\"native_default_dates\")");
            editor->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
            assert(editor->isVisible()&&editor->findChild<QLabel*>("native-form-controls-status")->text().contains("(3251)"));
            grid->item(0,14)->setText(defaults[0]);
            grid->item(6,14)->setText("=Forms![Native Calendar Defaults]!RefText"); // later tab position
            editor->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
            assert(editor->isVisible()&&editor->findChild<QLabel*>("native-form-controls-status")->text().contains("(3251)"));
            grid->item(6,14)->setText("=Forms![Wrong form]!PureNumber");
            editor->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
            assert(editor->isVisible()&&editor->findChild<QLabel*>("native-form-controls-status")->text().contains("(3251)"));
            grid->item(6,14)->setText(defaults[6]);
            grid->item(8,16)->setText("00/00");
            editor->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
            assert(editor->isVisible()&&editor->findChild<QLabel*>("native-form-controls-status")->text().contains("(3251)"));
            grid->item(8,16)->setText("00009");
            grid->item(8,15)->setText("@");
            editor->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
            assert(editor->isVisible()&&editor->findChild<QLabel*>("native-form-controls-status")->text().contains("(3251)"));
            grid->item(8,15)->setText("");
            grid->setCurrentCell(8,1);
            auto* autoTab=editor->findChild<QCheckBox*>("native-form-control-auto-tab");
            assert(autoTab&&autoTab->isEnabled()&&!autoTab->isChecked());
            autoTab->setChecked(true);grid->item(8,16)->setText("");
            editor->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
            assert(editor->isVisible()&&editor->findChild<QLabel*>("native-form-controls-status")->text().contains("(3251)"));
            grid->item(8,16)->setText("00009");
            editor->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
        });
        designer->findChild<QPushButton*>("native-form-controls")->click();
        designer->findChild<QPushButton*>("native-form-save")->click();
    });create->trigger();
    const auto stored=loadNativeStoredForm(db,"Native Calendar Defaults");assert(stored);
    const auto layout=parseAccessFormLayout(QString::fromUtf8(stored->layout));
    QMap<QString,QString> expressions;for(const auto& control:layout.controls)expressions.insert(control.name,control.defaultValue);
    assert(expressions.value("FixedDate")=="=DateAdd(\"m\",1,DateSerial(2024,1,31))"&&expressions.value("StampDate")=="Now()"&&expressions.value("ClockTime")=="Time()"&&expressions.value("PureNumber")=="=(2+3)*4"&&expressions.value("PureText")=="=\"A\" & \"B\"");
    assert(expressions.value("RefNumber")=="=Forms![Native Calendar Defaults]![PureNumber]+3"&&expressions.value("RefText")=="=UCase([PureText]) & \"!\"");
    assert(std::any_of(layout.controls.cbegin(),layout.controls.cend(),[](const auto& control){return control.name=="DigitCode"&&control.inputMask=="00009"&&control.autoTab;}));
    const auto asDate=[](const QString& value){return vbaDateValue(VbaValue::string(value.toStdString())).asNumber();};
    double savedStamp=0;
    for(int reopen=0;reopen<2;++reopen){
        const auto before=QDateTime::currentDateTime();
        QPointer<AccessFormPreview> form=AccessFormPreview::showDocument(AccessDocumentKind::Form,stored->name,stored->layout,stored->code,db);assert(form&&form->hasDataSource());
        const auto after=QDateTime::currentDateTime();auto root=makePreviewFormObject(*form);
        const auto fixed=root->item("FixedDate"),stamp=root->item("StampDate"),clock=root->item("ClockTime");
        assert(fixed.kind==VbaValue::Kind::Date&&fixed.asNumber()==asDate("2024-02-29")&&stamp.kind==VbaValue::Kind::Date&&clock.kind==VbaValue::Kind::Date);
        const auto first=asDate(before.time().toString("HH:mm:ss")),last=asDate(after.time().toString("HH:mm:ss"));
        assert(first<=last?(clock.asNumber()>=first&&clock.asNumber()<=last):(clock.asNumber()>=first||clock.asNumber()<=last));
        assert(!form->hasUnsavedChanges()&&root->item("PureNumber").asNumber()==20&&root->item("PureText").asText()=="AB");
        assert(root->item("RefNumber").asNumber()==23&&root->item("RefText").asText()=="AB!");
        auto* digits=form->findChild<QLineEdit*>("access-control-DigitCode");
        assert(digits&&digits->validator()&&!digits->isReadOnly()&&digits->text()=="1234");
        QApplication::setActiveWindow(form);digits->setFocus();QApplication::processEvents();digits->selectAll();QTest::keyClicks(digits,"x");
        assert(digits->text()=="1234");
        auto* next=form->findChild<QLineEdit*>("access-control-NextCode");assert(next);
        assert(root->objectMember("DigitCode",{}).object->member("AutoTab",{}).truthy());
        digits->selectAll();QTest::keyClicks(digits,"67890");QApplication::processEvents();QTest::qWait(10);
        assert(digits->text()=="67890"&&next->hasFocus());
        root->objectMember("DigitCode",{}).object->assign("Value",VbaValue::string("1234"));
        assert(digits->text()=="1234"&&!form->hasUnsavedChanges());
        if(!reopen){
            savedStamp=stamp.asNumber();assert(savedStamp>=asDate(before.toString("yyyy-MM-dd HH:mm:ss"))&&savedStamp<=asDate(after.toString("yyyy-MM-dd HH:mm:ss")));
            assert(sql.exec("SELECT count(*) FROM native_default_dates")&&sql.next()&&sql.value(0).toInt()==0);sql.finish();
            root->objectMember("NoteText",{}).object->assign("Value",VbaValue::string("authored"));
            root->assign("Dirty",VbaValue::logical(false));
        }else assert(stamp.asNumber()==savedStamp&&root->item("NoteText").asText()=="authored");
        assert(form->close());disposeStoredFormEvents();
    }
    assert(sql.exec("SELECT fixed,stamp,note FROM native_default_dates")&&sql.next());
    assert(asDate(sql.value(0).toString())==asDate("2024-02-29")&&asDate(sql.value(1).toString())==savedStamp&&sql.value(2).toString()=="authored"&&!sql.next());sql.finish();
    assert(window.deleteDatabaseObject(2,"Native Calendar Defaults").value("error").toInt()==0);
    assert(sql.exec("DROP TABLE native_default_dates"));sql.finish();
}

void exerciseAuthoredDatasheet(MainWindow& window,QSqlDatabase db,const std::function<void(const char*)>& phase) {
    using namespace linaccess;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE native_sheet_author(ID INTEGER PRIMARY KEY AUTOINCREMENT, Note TEXT, Amount CURRENCY_TICKS)"));
    assert(sql.exec("INSERT INTO native_sheet_author(Note,Amount) VALUES('before',123456)"));sql.finish();
    QAction* create=nullptr;for(auto* action:window.findChild<QToolBar*>()->actions())if(action->text()=="+ Formular")create=action;assert(create);
    const auto name=QString("Native authored datasheet");
    QTimer::singleShot(0,&window,[&]{
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText(name);
        designer->findChild<QComboBox*>("native-form-source")->setCurrentText("native_sheet_author");
        auto* fields=designer->findChild<QListWidget*>("native-form-fields");assert(fields&&fields->count()==3);
        // The designer intentionally offers a conventional ID last and
        // unchecked. Explicitly select it and place it first for this test,
        // instead of assuming the native default field selection changed.
        int idRow=-1;
        for(int i=0;i<fields->count();++i) {
            auto* item=fields->item(i);const auto field=item->data(Qt::UserRole).toString();
            if(field=="ID")idRow=i;
            if(field=="Note")item->setText("Custom note");
            item->setCheckState(Qt::Checked);
        }
        assert(idRow>=0);auto* idItem=fields->takeItem(idRow);fields->insertItem(0,idItem);
        QTimer::singleShot(0,designer,[&]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-form-options-dialog");
            auto* opening=dialog->findChild<QComboBox*>("native-form-option-default-view");assert(opening&&opening->currentData().toInt()==0);
            opening->setCurrentIndex(opening->findData(2));
            auto* buttons=dialog->findChild<QDialogButtonBox*>("native-form-options-buttons");
            buttons->button(QDialogButtonBox::RestoreDefaults)->click();assert(opening->currentData().toInt()==0);
            opening->setCurrentIndex(opening->findData(2));
            buttons->button(QDialogButtonBox::Ok)->click();
        });
        designer->findChild<QPushButton*>("native-form-options")->click();
        designer->findChild<QPushButton*>("native-form-save")->click();
    });create->trigger();
    sql.prepare("SELECT definition FROM _la_objects WHERE kind='form' AND name=?");sql.addBindValue(name);assert(sql.exec()&&sql.next());
    const auto definition=QJsonDocument::fromJson(sql.value(0).toByteArray()).object();sql.finish();
    const auto options=nativeFormOptions(definition.value("form_options"),true);assert(options.defaultView==2&&options.edits&&options.additions&&options.deletions&&options.definition().value("version").toInt()==9);
    auto malformed=options.definition();malformed.insert("default_view",3);
    int error=0;try{(void)nativeFormOptions(malformed,true);}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==5);
    const auto read=[&]{assert(sql.exec("SELECT Note,Amount FROM native_sheet_author WHERE ID=1")&&sql.next());const auto result=qMakePair(sql.value(0).toString(),sql.value(1).toLongLong());sql.finish();return result;};
    const auto check=[&](const QString& savedName,QString editValue,bool query){
        const auto stored=loadNativeStoredForm(db,savedName);assert(stored);const auto layout=parseAccessFormLayout(QString::fromUtf8(stored->layout));
        assert(layout.defaultView==2&&layout.nativeAuthoredDatasheet&&layout.nativeQueryFullWrites==query);
        QPointer<AccessFormPreview> form=AccessFormPreview::showDocument(AccessDocumentKind::Form,stored->name,stored->layout,stored->code,db);assert(form&&form->hasDataSource());
        auto root=makePreviewFormObject(*form);auto* grid=form->findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&root->member("CurrentView",{}).asNumber()==2);
        auto* model=grid->model();assert(model->columnCount()==3&&model->rowCount()==2&&model->headerData(1,Qt::Horizontal).toString()=="Custom note");
        assert(!(model->flags(model->index(0,0))&Qt::ItemIsEditable)&&(model->flags(model->index(0,1))&Qt::ItemIsEditable)&&(model->flags(model->index(0,2))&Qt::ItemIsEditable));
        const auto initial=read();grid->setCurrentIndex(model->index(0,1));QApplication::processEvents();
        assert(model->setData(model->index(0,1),editValue,Qt::EditRole)&&form->hasUnsavedChanges()&&read()==initial);
        QTest::mouseClick(form->findChild<QPushButton*>("access-save-record"),Qt::LeftButton);QApplication::processEvents();
        assert(!form->hasUnsavedChanges()&&read()==qMakePair(editValue,123456LL)&&form->close());disposeStoredFormEvents();
    };
    check(name,"direct",false);
    auto qdefinition=definition;qdefinition.insert("table","SELECT ID,Note,Amount FROM native_sheet_author");
    const auto queryName=QString("Native authored query datasheet");
    sql.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('form',?,?)");sql.addBindValue(queryName);sql.addBindValue(QString::fromUtf8(QJsonDocument(qdefinition).toJson(QJsonDocument::Compact)));assert(sql.exec());sql.finish();
    check(queryName,"query",true);check(queryName,"reopened",true);
    phase("authored direct and query datasheet persistence");
    // The navigator chooses saved DefaultView; VBA OpenForm has its own
    // documented view argument, including omitted acNormal.
    linaccess::NativeStandardModuleHost host(&window,db,[]{});
    const auto commands=host.applicationObject()->member("DoCmd",{}).object;
    const auto current=[&] {
        QPointer<AccessFormPreview> result;
        for(const auto& form:AccessFormPreview::projectDocuments(db))
            if(form&&form->documentName()==name){assert(!result);result=form;}
        assert(result);return result;
    };
    const auto close=[&] {commands->member("Close",{VbaValue::integer(2),VbaValue::string(name.toStdString()),VbaValue::integer(2)});disposeStoredFormEvents();assert(!AccessFormPreview::projectObjectLoaded(db,AccessDocumentKind::Form,name));};
    const auto normal=executeVbaProcedure("Sub OpenNormal()\nDoCmd.OpenForm \"Native authored datasheet\"\nEnd Sub","OpenNormal",host);
    assert(normal.status==VbaExecutionStatus::Completed);
    {
        auto form=current();const auto root=makePreviewFormObject(*form);
        assert(root->member("DefaultView",{}).asNumber()==2&&root->member("CurrentView",{}).asNumber()==1&&!form->findChild<QTableView*>("access-form-datasheet"));
        // Actual top-level form text controls are not MainWindow descendants.
        // Capture their exact active ownership instead of routing elsewhere.
        auto* note=form->findChild<QLineEdit*>("access-control-Note");auto* amount=form->findChild<QLineEdit*>("access-control-Amount");
        auto* edit=window.findChild<QMenu*>("native-edit-menu");assert(note&&amount&&edit);
        auto* copy=edit->findChild<QAction*>("edit-copy");auto* cut=edit->findChild<QAction*>("edit-cut");auto* paste=edit->findChild<QAction*>("edit-paste");assert(copy&&cut&&paste);
        const auto refresh=[&]{assert(QMetaObject::invokeMethod(edit,"aboutToShow",Qt::DirectConnection));};
        const auto original=read();const auto text=note->text();assert(text==original.first&&text.size()>2);
        QApplication::setActiveWindow(form);note->setFocus();note->setSelection(0,2);QApplication::processEvents();assert(note->hasFocus());
        refresh();assert(copy->isEnabled()&&cut->isEnabled());copy->trigger();assert(QApplication::clipboard()->text()==text.left(2));
        refresh();amount->setFocus();QApplication::processEvents();assert(amount->hasFocus());cut->trigger();
        assert(note->text()==text&&read()==original&&!form->hasUnsavedChanges()&&QApplication::clipboard()->text()==text.left(2));
        note->setFocus();note->setSelection(0,2);QApplication::processEvents();note->setEchoMode(QLineEdit::Password);refresh();
        assert(!copy->isEnabled()&&!cut->isEnabled());note->setEchoMode(QLineEdit::Normal);
        note->setSelection(0,2);refresh();assert(cut->isEnabled());cut->trigger();
        assert(note->text()==text.mid(2)&&form->hasUnsavedChanges()&&read()==original&&QApplication::clipboard()->text()==text.left(2));
        refresh();assert(paste->isEnabled());paste->trigger();assert(note->text()==text&&read()==original);
        root->member("Undo",{});assert(!form->hasUnsavedChanges()&&read()==original);
        auto* records=window.findChild<QMenu*>("native-records-menu");assert(records);
        auto* selection=records->findChild<QAction*>("native-filter-selection");auto* remove=records->findChild<QAction*>("native-filter-remove");auto* apply=records->findChild<QAction*>("native-filter-apply");assert(selection&&remove&&apply);
        const auto refreshRecords=[&]{assert(QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection));};
        note->setFocus();note->setSelection(0,2);QApplication::processEvents();refreshRecords();assert(selection->isEnabled());
        note->setEchoMode(QLineEdit::Password);note->selectAll();refreshRecords();assert(!selection->isEnabled());note->setEchoMode(QLineEdit::Normal);
        note->selectAll();refreshRecords();assert(selection->isEnabled());amount->setFocus();QApplication::processEvents();selection->trigger();assert(!root->member("FilterOn",{}).truthy());
        note->setFocus();note->selectAll();QApplication::processEvents();refreshRecords();assert(selection->isEnabled());selection->trigger();QApplication::processEvents();
        assert(root->member("FilterOn",{}).truthy()&&root->item("ID").asNumber()==1&&root->member("RecordsetClone",{}).object->member("RecordCount",{}).asNumber()==1);
        note->setFocus();refreshRecords();assert(remove->isEnabled());remove->trigger();assert(!root->member("FilterOn",{}).truthy());
        note->setFocus();refreshRecords();assert(apply->isEnabled());apply->trigger();assert(root->member("FilterOn",{}).truthy()&&read()==original&&!form->hasUnsavedChanges());
        note->setFocus();refreshRecords();remove->trigger();root->assign("Filter",VbaValue::string(""));
        // Live view switching is a separate, not yet implemented command.
        int error=0;try{commands->member("OpenForm",{VbaValue::string(name.toStdString()),VbaValue::integer(3)});}catch(const VbaRuntimeError& failure){error=failure.number;}
        assert(error==3251&&current()==form&&root->member("CurrentView",{}).asNumber()==1);
    }
    close();
    const auto sheet=executeVbaProcedure("Sub OpenSheet()\nDoCmd.OpenForm \"Native authored datasheet\", acFormDS\nEnd Sub","OpenSheet",host);
    assert(sheet.status==VbaExecutionStatus::Completed);
    {
        auto form=current();const auto root=makePreviewFormObject(*form);
        assert(root->member("DefaultView",{}).asNumber()==2&&root->member("CurrentView",{}).asNumber()==2);
        auto* grid=form->findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());
        auto* model=grid->model();grid->setCurrentIndex(model->index(0,1));QApplication::processEvents();
        // The F2 editor lives in the grid, but it is not the selected
        // rectangular data range. Menu commands must use its actual draft.
        QApplication::setActiveWindow(form);grid->setFocus();QTest::keyClick(grid,Qt::Key_F2);QApplication::processEvents();
        auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor));
        auto* menu=window.findChild<QMenu*>("native-edit-menu");auto* copy=menu->findChild<QAction*>("edit-copy");auto* cut=menu->findChild<QAction*>("edit-cut");auto* paste=menu->findChild<QAction*>("edit-paste");assert(menu&&copy&&cut&&paste);
        const auto refresh=[&]{assert(QMetaObject::invokeMethod(menu,"aboutToShow",Qt::DirectConnection));};
        const auto old=read();const auto text=editor->text();assert(text==old.first&&text.size()>2);
        editor->setSelection(0,2);refresh();assert(copy->isEnabled()&&cut->isEnabled());copy->trigger();assert(QApplication::clipboard()->text()==text.left(2));cut->trigger();
        assert(editor->text()==text.mid(2)&&read()==old);
        refresh();assert(paste->isEnabled());paste->trigger();assert(editor->text()==text&&read()==old);
        QTest::keyClick(editor,Qt::Key_Escape);QApplication::processEvents();assert(grid->isVisible()&&!form->hasUnsavedChanges()&&read()==old);
        model=grid->model();grid->setCurrentIndex(model->index(0,1));QApplication::processEvents();
        assert(model->setData(model->index(0,1),QString("opened from VBA"),Qt::EditRole));
        QTest::mouseClick(form->findChild<QPushButton*>("access-save-record"),Qt::LeftButton);QApplication::processEvents();
        assert(!form->hasUnsavedChanges()&&read().first=="opened from VBA");
    }
    close();
    // A genuinely different saved DefaultView can be overridden without
    // rewriting the stored layout or inventing a new column order.
    const QByteArray legacy=R"FORM(Begin Form
DefaultView =0
RecordSource ="native_sheet_author"
AllowAdditions =NotDefault
AllowDeletions =NotDefault
Begin Section
Begin TextBox
Name ="ID"
ControlSource ="ID"
ColumnOrder =1
End
Begin TextBox
Name ="Note"
ControlSource ="Note"
ColumnOrder =2
End
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
ColumnOrder =3
End
End
End
)FORM";
    {
        const QByteArray viewCode=R"VBA(Option Explicit
Public Sub ExplicitProperties()
    Me.RowHeight = 600
    Me.Controls("Note").ColumnWidth = 900
    If Me.CurrentView <> 2 Then Err.Raise 5
    If Me.DefaultView <> 0 Then Err.Raise 5
    If Me.ViewsAllowed <> 0 Then Err.Raise 5
    If Me.RowHeight <> 600 Then Err.Raise 5
End Sub
Public Sub ImplicitProperties()
    RowHeight = 450
    If CurrentView <> 2 Then Err.Raise 5
    If DefaultView <> 0 Then Err.Raise 5
    If ViewsAllowed <> 0 Then Err.Raise 5
    If RowHeight <> 450 Then Err.Raise 5
End Sub
Public Sub ReadOnlyCurrentView()
    Me.CurrentView = 1
End Sub
Public Sub DesignOnlyDefaultView()
    DefaultView = 1
End Sub
Public Sub DesignOnlyViewsAllowed()
    Me.ViewsAllowed = 2
End Sub
)VBA";
        AccessFormPreview imported("Synthetic Access 2003 normal form",legacy,viewCode,db,&window,false,{},std::nullopt,0,-1,std::nullopt,std::nullopt,{},std::nullopt,{},3);
        imported.show();QApplication::processEvents();
        const auto root=makePreviewFormObject(imported);
        auto* grid=imported.findChild<QTableView*>("access-form-datasheet");
        assert(root->member("DefaultView",{}).asNumber()==0&&root->member("CurrentView",{}).asNumber()==2&&grid&&grid->isVisible());
        assert(grid->model()->columnCount()==3&&grid->model()->rowCount()==1&&grid->model()->data(grid->model()->index(0,1)).toString()=="opened from VBA");
        const auto note=root->member("Controls",{VbaValue::string("Note")}).object;
        std::vector<VbaValue> propertyArgs;
        assert(imported.executeProcedure("ExplicitProperties",propertyArgs).status==VbaExecutionStatus::Completed);
        assert(root->member("RowHeight",{}).asNumber()==600&&grid->rowHeight(0)==40&&note->member("ColumnWidth",{}).asNumber()==900&&grid->columnWidth(1)==60);
        assert(imported.executeProcedure("ImplicitProperties",propertyArgs).status==VbaExecutionStatus::Completed);
        assert(root->member("RowHeight",{}).asNumber()==450&&grid->rowHeight(0)==30&&root->member("CurrentRecord",{}).asNumber()==1&&!imported.hasUnsavedChanges());
        assert(imported.executeProcedure("ReadOnlyCurrentView",propertyArgs).errorNumber==383);
        assert(imported.executeProcedure("DesignOnlyDefaultView",propertyArgs).errorNumber==3251);
        assert(imported.executeProcedure("DesignOnlyViewsAllowed",propertyArgs).errorNumber==3251);
        assert(root->member("CurrentView",{}).asNumber()==2&&root->member("DefaultView",{}).asNumber()==0&&root->member("ViewsAllowed",{}).asNumber()==0&&!imported.hasUnsavedChanges());
        assert(grid->model()->data(grid->model()->index(0,1)).toString()=="opened from VBA"&&imported.close());disposeStoredFormEvents();
    }
    {
        // Explicit datasheet requests for unsupported layouts do not fall
        // through to a normal-form opening with a misleading success.
        auto unsupported=legacy;unsupported.replace("Begin TextBox\nName =\"Note\"","Begin ComboBox\nName =\"Note\"");
        int error=0;try {
            AccessFormPreview refused("Synthetic unsupported datasheet",unsupported,{},db,&window,false,{},std::nullopt,0,-1,std::nullopt,std::nullopt,{},std::nullopt,{},3);
        } catch(const VbaRuntimeError& failure){error=failure.number;}
        assert(error==3251);
    }
    check(name,"navigator retained",false);
    phase("authored form opening views and runtime properties");
    assert(sql.exec("INSERT INTO native_sheet_author(Note,Amount) VALUES('second',98765)"));sql.finish();
    commands->member("OpenForm",{VbaValue::string(name.toStdString()),VbaValue::integer(0)});
    {
        auto form=current();const auto root=makePreviewFormObject(*form);
        auto* menu=window.findChild<QMenu*>("native-view-menu");
        auto* normal=menu->findChild<QAction*>("native-form-view");auto* sheet=menu->findChild<QAction*>("native-form-datasheet-view");
        assert(menu&&normal&&sheet);
        const auto updateMenu=[&]{assert(QMetaObject::invokeMethod(menu,"aboutToShow",Qt::DirectConnection));};
        updateMenu();assert(!normal->isEnabled()&&sheet->isEnabled());
        sheet->trigger();QApplication::processEvents();
        assert(current()==form&&root->member("CurrentView",{}).asNumber()==2&&root->member("DefaultView",{}).asNumber()==2);
        auto* grid=form->findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());
        auto* gridModel=grid->model();assert(gridModel->rowCount()==3);
        grid->setCurrentIndex(gridModel->index(1,1));QApplication::processEvents();
        assert(root->member("CurrentRecord",{}).asNumber()==2&&root->item("Note").asText()=="second");
        auto* editMenu=window.findChild<QMenu*>("native-edit-menu");
        auto* pasteAction=editMenu->findChild<QAction*>("edit-paste");
        auto* copyAction=editMenu->findChild<QAction*>("edit-copy");
        auto* undoAction=editMenu->findChild<QAction*>("edit-undo");
        assert(editMenu&&pasteAction&&copyAction&&undoAction);
        QApplication::setActiveWindow(form);grid->setFocus();QApplication::processEvents();assert(grid->hasFocus());
        QApplication::clipboard()->setText("menu draft");
        assert(QMetaObject::invokeMethod(editMenu,"aboutToShow",Qt::DirectConnection));
        assert(pasteAction->isEnabled()&&!copyAction->isEnabled());
        pasteAction->trigger();QApplication::processEvents();
        assert(form->hasUnsavedChanges()&&root->item("Note").asText()=="menu draft");
        assert(sql.exec("SELECT Note FROM native_sheet_author WHERE ID=2")&&sql.next()&&sql.value(0).toString()=="second");sql.finish();
        assert(QMetaObject::invokeMethod(editMenu,"aboutToShow",Qt::DirectConnection)&&undoAction->isEnabled());
        undoAction->trigger();assert(!form->hasUnsavedChanges()&&root->item("Note").asText()=="second");
        QApplication::setActiveWindow(form);grid->setFocus();QApplication::processEvents();
        grid->setCurrentIndex(gridModel->index(1,1));QApplication::processEvents();
        QTest::keyClick(grid,Qt::Key_F8);QTest::keyClick(grid,Qt::Key_Right);
        root->assign("SelWidth",VbaValue::integer(1));assert(root->member("SelWidth",{}).asNumber()==1);
        assert(QMetaObject::invokeMethod(editMenu,"aboutToShow",Qt::DirectConnection));
        assert(copyAction->isEnabled());
        copyAction->trigger();assert(QApplication::clipboard()->text()=="second");
        QTest::keyClick(grid,Qt::Key_Escape);
        grid->setCurrentIndex(gridModel->index(1,1));QApplication::processEvents();
        QTest::keyClick(grid,Qt::Key_F8);QTest::keyClick(grid,Qt::Key_Right);
        assert(root->member("SelWidth",{}).asNumber()==2);
        QApplication::clipboard()->setText("menu range\t12");
        assert(QMetaObject::invokeMethod(editMenu,"aboutToShow",Qt::DirectConnection)&&pasteAction->isEnabled());
        pasteAction->trigger();assert(form->hasUnsavedChanges()&&root->item("Note").asText()=="menu range"&&root->item("Amount").kind==VbaValue::Kind::Currency&&root->item("Amount").currencyUnits==120000);
        assert(sql.exec("SELECT Note,Amount FROM native_sheet_author WHERE ID=2")&&sql.next()&&sql.value(0).toString()=="second"&&sql.value(1).toLongLong()==98765);sql.finish();
        commands->member("RunCommand",{VbaValue::integer(292)});assert(!form->hasUnsavedChanges());
        grid->setCurrentIndex(gridModel->index(1,1));QApplication::processEvents();
        // A whole visible field filters its actual bound value, rather
        // than the attached caption or selected display formatting.
        auto* filterRecords=window.findChild<QMenu*>("native-records-menu");assert(filterRecords);
        auto* selectionFilter=filterRecords->findChild<QAction*>("native-filter-selection");auto* applyFilter=filterRecords->findChild<QAction*>("native-filter-apply");auto* removeFilter=filterRecords->findChild<QAction*>("native-filter-remove");
        assert(selectionFilter&&applyFilter&&removeFilter);
        const auto updateFilter=[&]{assert(QMetaObject::invokeMethod(filterRecords,"aboutToShow",Qt::DirectConnection));};
        const auto physical=read();grid->setCurrentIndex(grid->model()->index(1,1));QApplication::processEvents();grid->setFocus();
        updateFilter();assert(selectionFilter->isEnabled()&&!applyFilter->isEnabled()&&!removeFilter->isEnabled());
        selectionFilter->trigger();QApplication::processEvents();
        assert(root->member("FilterOn",{}).truthy()&&grid->model()->rowCount()==2&&root->item("Note").asText()=="second"&&read()==physical&&!form->hasUnsavedChanges());
        grid->setCurrentIndex(grid->model()->index(0,2));grid->setFocus();QApplication::processEvents();
        assert(executeVbaProcedure("Sub FilterSelection()\nDoCmd.RunCommand acCmdFilterBySelection\nEnd Sub","FilterSelection",host).status==VbaExecutionStatus::Completed);
        assert(root->member("Filter",{}).asText().find(" AND ")!=std::string::npos&&root->item("Amount").currencyUnits==98765&&grid->model()->rowCount()==2);
        updateFilter();assert(removeFilter->isEnabled()&&!applyFilter->isEnabled());removeFilter->trigger();QApplication::processEvents();
        assert(!root->member("FilterOn",{}).truthy()&&grid->model()->rowCount()==3&&!root->member("Filter",{}).asText().empty()&&read()==physical);
        updateFilter();assert(applyFilter->isEnabled()&&!removeFilter->isEnabled());applyFilter->trigger();QApplication::processEvents();
        assert(root->member("FilterOn",{}).truthy()&&grid->model()->rowCount()==2&&root->item("Note").asText()=="second");
        assert(executeVbaProcedure("Sub UnfilterSelection()\nDoCmd.RunCommand acCmdRemoveFilterSort\nEnd Sub","UnfilterSelection",host).status==VbaExecutionStatus::Completed);
        assert(!root->member("FilterOn",{}).truthy()&&grid->model()->rowCount()==3&&read()==physical);
        root->assign("Filter",VbaValue::string(""));
        // Actual native authored Currency context filter: the captured
        // field/row must still match when the popup entry is submitted.
        grid->setCurrentIndex(grid->model()->index(1,2));grid->setFocus();QApplication::processEvents();
        const auto currencyPopup=[&]{grid->scrollTo(grid->currentIndex());QApplication::processEvents();const auto pos=grid->visualRect(grid->currentIndex()).center();QContextMenuEvent e(QContextMenuEvent::Mouse,pos,grid->viewport()->mapToGlobal(pos));QApplication::sendEvent(grid->viewport(),&e);QApplication::processEvents();auto* menu=form->findChild<QMenu*>("access-form-filter-context");assert(menu&&menu->isVisible());return QPointer<QMenu>(menu);};
        auto popup=currencyPopup();QPointer<QLineEdit> criterion=popup->findChild<QLineEdit*>("access-form-filter-for-input");assert(criterion);QTest::mouseClick(criterion,Qt::LeftButton);criterion->setText("9.8765");
        grid->setCurrentIndex(grid->model()->index(0,1));QApplication::processEvents();if(criterion&&popup&&popup->isVisible())QTest::keyClick(criterion,Qt::Key_Return);QApplication::processEvents();assert((!popup||!popup->isVisible())&&!root->member("FilterOn",{}).truthy()&&grid->model()->rowCount()==3);disposeStoredFormEvents();
        grid->setCurrentIndex(grid->model()->index(1,2));grid->setFocus();QApplication::processEvents();popup=currencyPopup();criterion=popup->findChild<QLineEdit*>("access-form-filter-for-input");assert(criterion);QTest::mouseClick(criterion,Qt::LeftButton);criterion->setText("9.8765");QTest::keyClick(criterion,Qt::Key_Return);QApplication::processEvents();assert((!popup||!popup->isVisible())&&root->member("FilterOn",{}).truthy()&&root->item("Amount").currencyUnits==98765&&root->item("ID").asNumber()==2&&grid->currentIndex().column()==2&&grid->model()->rowCount()==2&&read()==physical);disposeStoredFormEvents();
        grid->setFocus();updateFilter();assert(removeFilter->isEnabled());removeFilter->trigger();QApplication::processEvents();assert(grid->model()->rowCount()==3&&!root->member("FilterOn",{}).truthy());root->assign("Filter",VbaValue::string(""));
        grid->setCurrentIndex(grid->model()->index(1,1));grid->setFocus();QApplication::processEvents();
        // Exercise the real Bearbeiten search and replacement actions.
        auto* findAction=editMenu->findChild<QAction*>("table-find");
        auto* againAction=editMenu->findChild<QAction*>("table-find-next");
        auto* replaceAction=editMenu->findChild<QAction*>("table-replace");
        assert(findAction&&againAction&&replaceAction);
        assert(QMetaObject::invokeMethod(editMenu,"aboutToShow",Qt::DirectConnection)&&findAction->isEnabled()&&replaceAction->isEnabled());
        findAction->trigger();QApplication::processEvents();
        auto* search=form->findChild<QDialog*>("access-find-dialog");assert(search&&search->isVisible());
        auto* field=search->findChild<QComboBox*>("access-find-field");assert(field&&field->currentData().toString()=="Note");
        search->findChild<QLineEdit*>("access-find-text")->setText("e");
        search->findChild<QComboBox*>("access-find-match")->setCurrentIndex(0);
        search->findChild<QPushButton*>("access-find-next")->click();QApplication::processEvents();
        const auto matched=root->item("ID").asNumber();assert(matched==1||matched==2);
        search->reject();disposeStoredFormEvents();
        QApplication::setActiveWindow(form);grid->setFocus();QApplication::processEvents();
        assert(QMetaObject::invokeMethod(editMenu,"aboutToShow",Qt::DirectConnection)&&againAction->isEnabled());
        againAction->trigger();assert(root->item("ID").asNumber()!=matched&&!form->hasUnsavedChanges());
        grid->setCurrentIndex(grid->model()->index(1,1));QApplication::processEvents();
        assert(QMetaObject::invokeMethod(editMenu,"aboutToShow",Qt::DirectConnection)&&replaceAction->isEnabled());
        replaceAction->trigger();QApplication::processEvents();
        auto* replace=form->findChild<QDialog*>("access-form-replace-dialog");assert(replace&&replace->isVisible());
        auto* replaceField=replace->findChild<QComboBox*>("native-table-find-field");assert(replaceField&&replaceField->currentData().toInt()==1);
        replace->reject();disposeStoredFormEvents();
        QApplication::setActiveWindow(form);grid->setFocus();QApplication::processEvents();
        grid->setCurrentIndex(grid->model()->index(1,1));QApplication::processEvents();
        // Access 2003 Records > Sort targets the actual selected source
        // field, not the attached caption. Keep the physical current ID.
        auto* records=window.findChild<QMenu*>("native-records-menu");
        auto* desc=records->findChild<QAction*>("native-sort-descending");
        auto* asc=records->findChild<QAction*>("native-sort-ascending");assert(records&&asc&&desc);
        assert(QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection)&&desc->isEnabled());
        desc->trigger();QApplication::processEvents();gridModel=grid->model();
        assert(gridModel->data(gridModel->index(0,1)).toString()=="second"&&root->item("ID").asNumber()==2&&root->member("CurrentRecord",{}).asNumber()==1);
        // Combine the actual active sort with selection filtering, clear
        // both overlays in one reload, then reapply the same saved pair.
        QApplication::setActiveWindow(form);grid->setFocus();grid->setCurrentIndex(grid->model()->index(0,1));QApplication::processEvents();
        const auto sortedMenu=[&]{assert(QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection));};
        auto* selection=records->findChild<QAction*>("native-filter-selection");auto* removeBoth=records->findChild<QAction*>("native-filter-remove");auto* applyBoth=records->findChild<QAction*>("native-filter-apply");assert(selection&&removeBoth&&applyBoth);
        sortedMenu();assert(selection->isEnabled());selection->trigger();QApplication::processEvents();
        assert(root->member("FilterOn",{}).truthy()&&root->member("OrderByOn",{}).truthy()&&grid->model()->rowCount()==2&&root->item("ID").asNumber()==2);
        sortedMenu();assert(removeBoth->isEnabled());removeBoth->trigger();QApplication::processEvents();
        assert(!root->member("FilterOn",{}).truthy()&&!root->member("OrderByOn",{}).truthy()&&grid->model()->rowCount()==3&&root->item("ID").asNumber()==2);
        sortedMenu();assert(applyBoth->isEnabled());applyBoth->trigger();QApplication::processEvents();
        assert(root->member("FilterOn",{}).truthy()&&root->member("OrderByOn",{}).truthy()&&grid->model()->rowCount()==2&&root->item("ID").asNumber()==2);
        sortedMenu();removeBoth->trigger();assert(!root->member("FilterOn",{}).truthy()&&!root->member("OrderByOn",{}).truthy()&&grid->model()->rowCount()==3);
        root->assign("Filter",VbaValue::string(""));grid->setCurrentIndex(grid->model()->index(1,1));grid->setFocus();QApplication::processEvents();
        sortedMenu();assert(desc->isEnabled());desc->trigger();QApplication::processEvents();gridModel=grid->model();
        assert(root->item("ID").asNumber()==2&&root->member("OrderByOn",{}).truthy()&&gridModel->data(gridModel->index(0,1)).toString()=="second");
        QApplication::setActiveWindow(form);grid->setFocus();QApplication::processEvents();
        grid->setCurrentIndex(gridModel->index(0,1));QApplication::processEvents();
        commands->member("RunCommand",{VbaValue::integer(163)});gridModel=grid->model();
        assert(gridModel->data(gridModel->index(0,1)).toString()=="navigator retained"&&root->item("ID").asNumber()==2&&root->member("CurrentRecord",{}).asNumber()==2);
        root->assign("OrderByOn",VbaValue::logical(false));gridModel=grid->model();
        grid->setCurrentIndex(gridModel->index(1,1));QApplication::processEvents();
        assert(gridModel->setData(gridModel->index(1,1),QString("unsaved"),Qt::EditRole)&&form->hasUnsavedChanges());
        const auto dirtyNote=root->member("Controls",{VbaValue::string("Note")}).object;
        const auto originalWidth=dirtyNote->member("ColumnWidth",{}).asNumber();
        int columnError=0;try{dirtyNote->assign("ColumnWidth",VbaValue::integer(1500));}catch(const VbaRuntimeError& failure){columnError=failure.number;}
        assert(columnError==3251&&dirtyNote->member("ColumnWidth",{}).asNumber()==originalWidth&&form->hasUnsavedChanges());
        const auto priorHeight=root->member("RowHeight",{}).asNumber();
        int heightError=0;try{root->assign("RowHeight",VbaValue::integer(450));}catch(const VbaRuntimeError& failure){heightError=failure.number;}
        assert(heightError==3251&&root->member("RowHeight",{}).asNumber()==priorHeight&&form->hasUnsavedChanges());
        updateMenu();assert(!normal->isEnabled()&&!sheet->isEnabled());
        int error=0;try{commands->member("RunCommand",{VbaValue::integer(281)});}catch(const VbaRuntimeError& failure){error=failure.number;}
        assert(error==2046&&current()==form&&root->member("CurrentView",{}).asNumber()==2&&form->hasUnsavedChanges());
        assert(sql.exec("SELECT Note,Amount FROM native_sheet_author WHERE ID=2")&&sql.next()&&sql.value(0).toString()=="second"&&sql.value(1).toLongLong()==98765);sql.finish();
        root->member("Undo",{});assert(!form->hasUnsavedChanges());
        updateMenu();assert(normal->isEnabled()&&!sheet->isEnabled());
        const auto formMode=executeVbaProcedure("Sub NormalView()\nApplication.DoCmd.RunCommand acCmdFormView\nEnd Sub","NormalView",host);
        assert(formMode.status==VbaExecutionStatus::Completed&&current()==form&&root->member("CurrentView",{}).asNumber()==1&&grid->isHidden());
        assert(root->member("CurrentRecord",{}).asNumber()==2&&root->item("Note").asText()=="second");
        const auto sheetMode=executeVbaProcedure("Sub SheetView()\nApplication.DoCmd.RunCommand acCmdDatasheetView\nEnd Sub","SheetView",host);
        assert(sheetMode.status==VbaExecutionStatus::Completed&&current()==form&&grid->isVisible()&&root->member("CurrentView",{}).asNumber()==2);
        assert(root->member("CurrentRecord",{}).asNumber()==2&&grid->currentIndex().row()==1&&root->member("DefaultView",{}).asNumber()==2&&!form->hasUnsavedChanges());
        auto note=root->member("Controls",{VbaValue::string("Note")}).object;
        auto amount=root->member("Controls",{VbaValue::string("Amount")}).object;
        auto id=root->member("Controls",{VbaValue::string("ID")}).object;
        assert(note->member("ColumnOrder",{}).asNumber()==2&&amount->member("ColumnOrder",{}).asNumber()==3&&!note->member("ColumnHidden",{}).truthy());
        note->assign("ColumnWidth",VbaValue::integer(1500));
        assert(note->member("ColumnWidth",{}).asNumber()==1500&&grid->columnWidth(1)==100);
        note->assign("ColumnWidth",VbaValue::integer(0));
        assert(note->member("ColumnHidden",{}).truthy()&&note->member("Visible",{}).truthy()&&grid->model()->columnCount()==2&&root->member("CurrentRecord",{}).asNumber()==2);
        int widthError=0;try{(void)note->member("ColumnWidth",{});}catch(const VbaRuntimeError& failure){widthError=failure.number;}assert(widthError==3251);
        note->assign("ColumnHidden",VbaValue::logical(false));
        assert(!note->member("ColumnHidden",{}).truthy()&&note->member("ColumnWidth",{}).asNumber()==1500&&grid->columnWidth(1)==100);
        note->assign("ColumnWidth",VbaValue::integer(-1));assert(note->member("ColumnWidth",{}).asNumber()==-1);
        note->assign("ColumnHidden",VbaValue::logical(true));note->assign("ColumnHidden",VbaValue::logical(false));assert(note->member("ColumnWidth",{}).asNumber()==-1);
        note->assign("ColumnWidth",VbaValue::integer(-2));
        const int fitted=note->member("ColumnWidth",{}).asNumber();assert(fitted>0&&grid->columnWidth(1)==fitted/15);
        amount->assign("ColumnOrder",VbaValue::integer(1));
        assert(amount->member("ColumnOrder",{}).asNumber()==1&&id->member("ColumnOrder",{}).asNumber()==2&&note->member("ColumnOrder",{}).asNumber()==3);
        assert(grid->model()->headerData(0,Qt::Horizontal).toString()=="Amount"&&grid->model()->headerData(2,Qt::Horizontal).toString()=="Custom note"&&root->member("CurrentRecord",{}).asNumber()==2);
        amount->assign("ColumnOrder",VbaValue::integer(3));
        assert(note->member("ColumnOrder",{}).asNumber()==2&&grid->model()->headerData(1,Qt::Horizontal).toString()=="Custom note"&&root->member("CurrentRecord",{}).asNumber()==2&&!form->hasUnsavedChanges());
        // User-facing Format commands exercise the same live VBA property
        // path, with point inputs converted to documented twips.
        auto* formatMenu=window.findChild<QMenu*>("native-format-menu");
        auto* widthAction=window.findChild<QAction*>("native-form-column-width");
        auto* heightAction=window.findChild<QAction*>("native-form-row-height");
        auto* hideAction=window.findChild<QAction*>("native-form-column-hide");
        auto* unhideAction=window.findChild<QAction*>("native-form-column-unhide");
        assert(formatMenu&&widthAction&&heightAction&&hideAction&&unhideAction);
        grid->setCurrentIndex(grid->model()->index(1,1));QApplication::processEvents();
        const auto updateFormat=[&]{assert(QMetaObject::invokeMethod(formatMenu,"aboutToShow",Qt::DirectConnection));};
        updateFormat();assert(widthAction->isEnabled()&&heightAction->isEnabled()&&hideAction->isEnabled()&&unhideAction->isEnabled());
        QTimer::singleShot(0,&window,[]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-form-column-width-dialog");
            auto* points=dialog->findChild<QDoubleSpinBox*>("native-form-format-points");assert(points);points->setValue(80.0);
            dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
        });widthAction->trigger();
        assert(note->member("ColumnWidth",{}).asNumber()==1600&&grid->columnWidth(1)==107);
        // Access's actual RunCommand uses that same native format dialog.
        QTimer::singleShot(0,&window,[]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-form-column-width-dialog");
            dialog->findChild<QDoubleSpinBox*>("native-form-format-points")->setValue(90.0);
            dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
        });
        assert(executeVbaProcedure("Sub ChangeWidth()\nDoCmd.RunCommand acCmdColumnWidth\nEnd Sub","ChangeWidth",host).status==VbaExecutionStatus::Completed);
        assert(note->member("ColumnWidth",{}).asNumber()==1800&&grid->columnWidth(1)==120);
        note->assign("ColumnWidth",VbaValue::integer(1600));
        QTimer::singleShot(0,&window,[]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-form-column-width-dialog");
            dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Cancel)->click();
        });
        assert(executeVbaProcedure("Sub CancelWidth()\nDoCmd.RunCommand acCmdColumnWidth\nEnd Sub","CancelWidth",host).status==VbaExecutionStatus::Completed);
        assert(note->member("ColumnWidth",{}).asNumber()==1600&&grid->columnWidth(1)==107);
        const int standardRowHeight=grid->verticalHeader()->defaultSectionSize();
        assert(root->member("RowHeight",{}).asNumber()==-1);root->assign("RowHeight",VbaValue::integer(450));
        assert(root->member("RowHeight",{}).asNumber()==450&&grid->verticalHeader()->defaultSectionSize()==30);
        root->assign("RowHeight",VbaValue::logical(true));assert(root->member("RowHeight",{}).asNumber()==-1&&grid->verticalHeader()->defaultSectionSize()==standardRowHeight);
        QTimer::singleShot(0,&window,[]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-form-row-height-dialog");
            dialog->findChild<QDoubleSpinBox*>("native-form-format-points")->setValue(36.0);
            dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
        });heightAction->trigger();
        assert(root->member("RowHeight",{}).asNumber()==720&&grid->verticalHeader()->defaultSectionSize()==48);
        QTimer::singleShot(0,&window,[]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-form-row-height-dialog");
            dialog->findChild<QDoubleSpinBox*>("native-form-format-points")->setValue(30.0);
            dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
        });
        assert(executeVbaProcedure("Sub ChangeHeight()\nApplication.RunCommand acCmdRowHeight\nEnd Sub","ChangeHeight",host).status==VbaExecutionStatus::Completed);
        assert(root->member("RowHeight",{}).asNumber()==600&&grid->verticalHeader()->defaultSectionSize()==40);
        root->assign("RowHeight",VbaValue::integer(720));
        // Drag the lower edge of a different record selector. RowHeight
        // changes all rows, including the new-record row, without selecting
        // that record or leaving a per-row Qt override.
        auto* rowHeader=grid->verticalHeader();auto* rowSelector=rowHeader->viewport();
        grid->scrollTo(grid->model()->index(0,0),QAbstractItemView::EnsureVisible);QApplication::processEvents();
        const QPoint rowGrip(rowSelector->width()/2,rowHeader->sectionViewportPosition(0)+rowHeader->sectionSize(0)-1);
        const QPoint taller=rowGrip+QPoint(0,20);
        assert(rowSelector->rect().contains(rowGrip)&&rowSelector->rect().contains(taller));
        QTest::mousePress(rowSelector,Qt::LeftButton,Qt::NoModifier,rowGrip);
        QTest::mouseMove(rowSelector,taller,10);
        auto* guide=grid->viewport()->findChild<QWidget*>("access-form-row-height-guide");assert(guide&&guide->isVisible());
        QTest::mouseRelease(rowSelector,Qt::LeftButton,Qt::NoModifier,taller);QApplication::processEvents();
        assert(guide->isHidden());
        assert(root->member("RowHeight",{}).asNumber()==1020&&rowHeader->defaultSectionSize()==68);
        for(int row=0;row<grid->model()->rowCount();++row)assert(grid->rowHeight(row)==68);
        assert(root->member("CurrentRecord",{}).asNumber()==2&&!form->hasUnsavedChanges());
        // Ordinary selector clicks remain record selection, not formatting.
        const QPoint selectorCenter(rowSelector->width()/2,rowHeader->sectionViewportPosition(0)+grid->rowHeight(0)/2);
        QTest::mouseClick(rowSelector,Qt::LeftButton,Qt::NoModifier,selectorCenter);QApplication::processEvents();
        assert(root->member("CurrentRecord",{}).asNumber()==1&&root->member("RowHeight",{}).asNumber()==1020);
        grid->setCurrentIndex(grid->model()->index(1,1));QApplication::processEvents();
        assert(root->member("CurrentRecord",{}).asNumber()==2);
        root->assign("RowHeight",VbaValue::logical(true));
        for(int row=0;row<grid->model()->rowCount();++row)assert(grid->rowHeight(row)==standardRowHeight);
        assert(root->member("RowHeight",{}).asNumber()==-1);
        // An intervening VBA height change invalidates an in-flight drag.
        const QPoint staleGrip(rowSelector->width()/2,rowHeader->sectionViewportPosition(0)+rowHeader->sectionSize(0)-1);
        QTest::mousePress(rowSelector,Qt::LeftButton,Qt::NoModifier,staleGrip);
        root->assign("RowHeight",VbaValue::integer(600));
        QTest::mouseRelease(rowSelector,Qt::LeftButton,Qt::NoModifier,staleGrip+QPoint(0,12));QApplication::processEvents();
        assert(root->member("RowHeight",{}).asNumber()==600&&rowHeader->defaultSectionSize()==40);
        root->assign("RowHeight",VbaValue::logical(true));
        // A dirty record cannot be saved or navigated by grabbing the
        // resize border of a different record.
        assert(grid->model()->setData(grid->model()->index(1,1),QString("unsaved row drag"),Qt::EditRole)&&form->hasUnsavedChanges());
        const QPoint dirtyGrip(rowSelector->width()/2,rowHeader->sectionViewportPosition(0)+rowHeader->sectionSize(0)-1);
        QTest::mousePress(rowSelector,Qt::LeftButton,Qt::NoModifier,dirtyGrip);
        QTest::mouseMove(rowSelector,dirtyGrip+QPoint(0,12),10);
        QTest::mouseRelease(rowSelector,Qt::LeftButton,Qt::NoModifier,dirtyGrip+QPoint(0,12));QApplication::processEvents();
        assert(form->hasUnsavedChanges()&&root->member("CurrentRecord",{}).asNumber()==2&&root->member("RowHeight",{}).asNumber()==-1);
        assert(sql.exec("SELECT Note FROM native_sheet_author WHERE ID=2")&&sql.next()&&sql.value(0).toString()=="second");sql.finish();
        root->member("Undo",{});assert(!form->hasUnsavedChanges());
        updateFormat();hideAction->trigger();assert(note->member("ColumnHidden",{}).truthy()&&grid->model()->columnCount()==2);
        updateFormat();assert(unhideAction->isEnabled());
        auto setVisibility=[](QString show,QString hide) {
            auto* input=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(input&&input->objectName()=="native-form-column-unhide-dialog");
            auto* fields=input->findChild<QListWidget*>("native-form-column-visibility-list");assert(fields);
            auto* close=input->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Close);assert(close);
            QVector<Qt::CheckState> initial;for(int i=0;i<fields->count();++i){initial.append(fields->item(i)->checkState());fields->item(i)->setCheckState(Qt::Unchecked);}
            assert(!close->isEnabled());
            for(int i=0;i<fields->count();++i)fields->item(i)->setCheckState(initial[i]);
            bool shown=show.isEmpty(),hidden=hide.isEmpty();
            for(int i=0;i<fields->count();++i) {
                auto* item=fields->item(i);const auto name=item->data(Qt::UserRole).toString();
                if(name==show){assert(item->checkState()==Qt::Unchecked);item->setCheckState(Qt::Checked);shown=true;}
                if(name==hide){assert(item->checkState()==Qt::Checked);item->setCheckState(Qt::Unchecked);hidden=true;}
            }
            assert(shown&&hidden&&close->isEnabled());close->click();
        };
        QTimer::singleShot(0,&window,[&]{setVisibility("Note","Amount");});unhideAction->trigger();
        assert(!note->member("ColumnHidden",{}).truthy()&&amount->member("ColumnHidden",{}).truthy()&&grid->model()->columnCount()==2);
        QTimer::singleShot(0,&window,[&]{setVisibility("Amount",{});});
        assert(executeVbaProcedure("Sub RestoreAmount()\nDoCmd.RunCommand acCmdUnhideColumns\nEnd Sub","RestoreAmount",host).status==VbaExecutionStatus::Completed);
        assert(!amount->member("ColumnHidden",{}).truthy()&&grid->model()->columnCount()==3);
        grid->setCurrentIndex(grid->model()->index(1,1));QApplication::processEvents();
        assert(executeVbaProcedure("Sub HideNote()\nDoCmd.RunCommand acCmdHideColumns\nEnd Sub","HideNote",host).status==VbaExecutionStatus::Completed);
        assert(note->member("ColumnHidden",{}).truthy()&&grid->model()->columnCount()==2);
        QTimer::singleShot(0,&window,[&]{setVisibility("Note",{});});unhideAction->trigger();
        assert(!note->member("ColumnHidden",{}).truthy()&&note->member("ColumnWidth",{}).asNumber()==1600&&grid->model()->columnCount()==3&&root->member("CurrentRecord",{}).asNumber()==2);
        // A genuine horizontal header gesture follows the same checked
        // width/reordering property path once the mouse is released.
        auto* header=grid->horizontalHeader();assert(header->sectionsMovable()&&header->sectionResizeMode(1)==QHeaderView::Interactive);
        grid->scrollTo(grid->model()->index(1,1),QAbstractItemView::EnsureVisible);QApplication::processEvents();
        const int before=grid->columnWidth(1),top=header->viewport()->height()/2;
        const QPoint grip(header->sectionViewportPosition(1)+before-1,top);const QPoint wider=grip+QPoint(36,0);
        assert(header->viewport()->rect().contains(grip)&&header->viewport()->rect().contains(wider));
        QTest::mousePress(header->viewport(),Qt::LeftButton,Qt::NoModifier,grip);
        QTest::mouseMove(header->viewport(),wider,10);
        QTest::mouseRelease(header->viewport(),Qt::LeftButton,Qt::NoModifier,wider);
        QApplication::processEvents();
        assert(grid->columnWidth(1)>before&&note->member("ColumnWidth",{}).asNumber()==grid->columnWidth(1)*15);
        const QPoint fitGrip(header->sectionViewportPosition(1)+grid->columnWidth(1)-1,top);
        QTest::mouseDClick(header->viewport(),Qt::LeftButton,Qt::NoModifier,fitGrip);QApplication::processEvents();
        const int fittedWidth=note->member("ColumnWidth",{}).asNumber();assert(fittedWidth>0&&grid->columnWidth(1)==fittedWidth/15);
        const QPoint from(header->sectionViewportPosition(1)+grid->columnWidth(1)/2,top);
        const QPoint to(header->sectionViewportPosition(0)+qMax(3,grid->columnWidth(0)/4),top);
        assert(header->viewport()->rect().contains(from)&&header->viewport()->rect().contains(to));
        // Access moves a selected column on a subsequent drag.
        QTest::mouseClick(header->viewport(),Qt::LeftButton,Qt::NoModifier,from);QApplication::processEvents();
        assert(root->member("SelWidth",{}).asNumber()==1&&root->member("SelLeft",{}).asNumber()==2);
        QTest::mousePress(header->viewport(),Qt::LeftButton,Qt::NoModifier,from);
        QTest::mouseMove(header->viewport(),from-QPoint(16,0),10);
        QTest::mouseMove(header->viewport(),to,10);
        QTest::mouseRelease(header->viewport(),Qt::LeftButton,Qt::NoModifier,to);
        QApplication::processEvents();
        assert(note->member("ColumnOrder",{}).asNumber()==1&&grid->model()->headerData(0,Qt::Horizontal).toString()=="Custom note"&&root->member("CurrentRecord",{}).asNumber()==2);
        note->assign("ColumnOrder",VbaValue::integer(2));
        assert(grid->model()->headerData(1,Qt::Horizontal).toString()=="Custom note"&&!form->hasUnsavedChanges());
        updateMenu();normal->trigger();QApplication::processEvents();
        assert(current()==form&&root->member("CurrentView",{}).asNumber()==1&&root->member("CurrentRecord",{}).asNumber()==2);
    }
    close();
    sql.prepare("SELECT definition FROM _la_objects WHERE kind='form' AND name=?");sql.addBindValue(name);assert(sql.exec()&&sql.next()&&QJsonDocument::fromJson(sql.value(0).toByteArray()).object()==definition);sql.finish();
    phase("authored form sheet menus and selection/layout gestures");
    // Object-layout saving remains independent of the physical record
    // buffer. Use the actual native authored form and DoCmd.Close modes.
    const auto physicalBeforeLayout=read();
    const auto originalLayout=parseAccessFormLayout(QString::fromUtf8(loadNativeStoredForm(db,name)->layout));
    commands->member("OpenForm",{VbaValue::string(name.toStdString()),VbaValue::integer(3)});
    {
        auto form=current();const auto root=makePreviewFormObject(*form);
        const auto note=root->member("Controls",{VbaValue::string("Note")}).object;
        const auto amount=root->member("Controls",{VbaValue::string("Amount")}).object;
        root->assign("RowHeight",VbaValue::integer(600));note->assign("ColumnWidth",VbaValue::integer(1800));
        note->assign("ColumnOrder",VbaValue::integer(1));amount->assign("ColumnHidden",VbaValue::logical(true));
        assert(!form->hasUnsavedChanges()&&root->member("CurrentRecord",{}).asNumber()==1&&read()==physicalBeforeLayout);
    }
    commands->member("Close",{VbaValue::integer(2),VbaValue::string(name.toStdString()),VbaValue::integer(1)});
    disposeStoredFormEvents();assert(!AccessFormPreview::projectObjectLoaded(db,AccessDocumentKind::Form,name)&&read()==physicalBeforeLayout);
    sql.prepare("SELECT definition FROM _la_objects WHERE kind='form' AND name=?");sql.addBindValue(name);assert(sql.exec()&&sql.next());
    const auto savedLayoutDefinition=QJsonDocument::fromJson(sql.value(0).toByteArray()).object();sql.finish();
    auto withoutLayout=savedLayoutDefinition;const auto layoutSettings=withoutLayout.take("datasheet_layout").toObject();
    assert(withoutLayout==definition&&layoutSettings.value("row_height").toInt()==600&&layoutSettings.value("columns").toObject().value("Note").toObject().value("order").toInt()==1);
    auto invalidSavedDefinition=savedLayoutDefinition;auto invalidLayout=layoutSettings;auto invalidColumns=invalidLayout.value("columns").toObject();
    auto invalidAmount=invalidColumns.value("Amount").toObject();invalidAmount.insert("order",1);invalidColumns.insert("Amount",invalidAmount);
    invalidLayout.insert("columns",invalidColumns);invalidSavedDefinition.insert("datasheet_layout",invalidLayout);
    int layoutError=0;try{(void)nativeStoredForm(name,invalidSavedDefinition,db);}catch(const VbaRuntimeError& failure){layoutError=failure.number;}assert(layoutError==5);
    const auto savedShape=parseAccessFormLayout(QString::fromUtf8(loadNativeStoredForm(db,name)->layout));
    assert(savedShape.defaultView==originalLayout.defaultView&&savedShape.controls.size()==originalLayout.controls.size());
    for(int i=0;i<savedShape.controls.size();++i) {
        const auto& original=originalLayout.controls[i];const auto& saved=savedShape.controls[i];
        assert(saved.name==original.name&&saved.left==original.left&&saved.top==original.top&&saved.width==original.width&&saved.height==original.height);
    }
    commands->member("OpenForm",{VbaValue::string(name.toStdString()),VbaValue::integer(3)});
    {
        auto form=current();const auto root=makePreviewFormObject(*form);
        const auto note=root->member("Controls",{VbaValue::string("Note")}).object;
        const auto amount=root->member("Controls",{VbaValue::string("Amount")}).object;
        auto* grid=form->findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());
        assert(root->member("RowHeight",{}).asNumber()==600&&grid->rowHeight(0)==40&&note->member("ColumnWidth",{}).asNumber()==1800&&grid->columnWidth(0)==120);
        assert(note->member("ColumnOrder",{}).asNumber()==1&&grid->model()->columnCount()==2&&amount->member("ColumnHidden",{}).truthy());
        note->assign("ColumnWidth",VbaValue::integer(1200));root->assign("RowHeight",VbaValue::integer(900));
        assert(grid->model()->setData(grid->model()->index(0,0),QString("layout discard keeps record"),Qt::EditRole));
        QTest::mouseClick(form->findChild<QPushButton*>("access-save-record"),Qt::LeftButton);QApplication::processEvents();
        assert(!form->hasUnsavedChanges()&&read().first=="layout discard keeps record");
    }
    close(); // acSaveNo must discard the layout, not the committed record.
    sql.prepare("SELECT definition FROM _la_objects WHERE kind='form' AND name=?");sql.addBindValue(name);assert(sql.exec()&&sql.next()&&QJsonDocument::fromJson(sql.value(0).toByteArray()).object()==savedLayoutDefinition);sql.finish();
    assert(read().first=="layout discard keeps record"&&read().second==physicalBeforeLayout.second);
    commands->member("OpenForm",{VbaValue::string(name.toStdString()),VbaValue::integer(3)});
    {
        auto form=current();const auto root=makePreviewFormObject(*form);
        auto* grid=form->findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->model()->data(grid->model()->index(0,0)).toString()=="layout discard keeps record");
        assert(root->member("RowHeight",{}).asNumber()==600&&grid->columnWidth(0)==120);
        root->assign("RowHeight",VbaValue::integer(720));
        QTimer::singleShot(0,&window,[]{
            auto* prompt=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(prompt&&prompt->objectName()=="native-form-layout-save-prompt");prompt->button(QMessageBox::Cancel)->click();
        });
        assert(!form->close()&&current()==form&&root->member("RowHeight",{}).asNumber()==720);
        QTimer::singleShot(0,&window,[]{
            auto* prompt=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(prompt&&prompt->objectName()=="native-form-layout-save-prompt");prompt->button(QMessageBox::No)->click();
        });
        assert(form->close());disposeStoredFormEvents();
    }
    sql.prepare("SELECT definition FROM _la_objects WHERE kind='form' AND name=?");sql.addBindValue(name);assert(sql.exec()&&sql.next()&&QJsonDocument::fromJson(sql.value(0).toByteArray()).object()==savedLayoutDefinition);sql.finish();
    commands->member("OpenForm",{VbaValue::string(name.toStdString()),VbaValue::integer(3)});
    {
        auto form=current();const auto root=makePreviewFormObject(*form);root->assign("RowHeight",VbaValue::integer(750));
        QTimer::singleShot(0,&window,[]{
            auto* prompt=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(prompt&&prompt->objectName()=="native-form-layout-save-prompt");prompt->button(QMessageBox::Yes)->click();
        });
        assert(form->close());disposeStoredFormEvents();
    }
    sql.prepare("SELECT definition FROM _la_objects WHERE kind='form' AND name=?");sql.addBindValue(name);assert(sql.exec()&&sql.next());
    const auto promptedDefinition=QJsonDocument::fromJson(sql.value(0).toByteArray()).object();sql.finish();
    auto expectedPrompted=savedLayoutDefinition;auto expectedLayout=layoutSettings;expectedLayout.insert("row_height",750);expectedPrompted.insert("datasheet_layout",expectedLayout);
    assert(promptedDefinition==expectedPrompted);
    commands->member("OpenForm",{VbaValue::string(name.toStdString()),VbaValue::integer(3)});
    {
        auto form=current();const auto root=makePreviewFormObject(*form);root->assign("RowHeight",VbaValue::integer(900));
        // A concurrent design revision is not overwritten by an old view.
        auto concurrent=promptedDefinition;concurrent.insert("caption","Concurrent layout witness");
        sql.prepare("UPDATE _la_objects SET definition=? WHERE kind='form' AND name=?");sql.addBindValue(QString::fromUtf8(QJsonDocument(concurrent).toJson(QJsonDocument::Compact)));sql.addBindValue(name);assert(sql.exec()&&sql.numRowsAffected()==1);sql.finish();
        int conflict=0;try{commands->member("Close",{VbaValue::integer(2),VbaValue::string(name.toStdString()),VbaValue::integer(1)});}catch(const VbaRuntimeError& failure){conflict=failure.number;}
        assert(conflict==3420&&current()==form&&root->member("RowHeight",{}).asNumber()==900);
        close();
        sql.prepare("SELECT definition FROM _la_objects WHERE kind='form' AND name=?");sql.addBindValue(name);assert(sql.exec()&&sql.next()&&QJsonDocument::fromJson(sql.value(0).toByteArray()).object()==concurrent);sql.finish();
    }
    // Save Object without closing is not SaveRecord. A pending edit
    // remains dirty, and ordinary record Undo cannot undo the layout.
    commands->member("OpenForm",{VbaValue::string(name.toStdString()),VbaValue::integer(3)});
    {
        auto form=current();const auto root=makePreviewFormObject(*form);
        const auto note=root->member("Controls",{VbaValue::string("Note")}).object;
        auto* grid=form->findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());
        root->assign("RowHeight",VbaValue::integer(900));note->assign("ColumnWidth",VbaValue::integer(1500));
        assert(grid->model()->setData(grid->model()->index(0,0),QString("draft object save"),Qt::EditRole)&&form->hasUnsavedChanges());
        const auto saveResult=executeVbaProcedure("Sub SaveOpenForm()\nDoCmd.Save acForm, \"Native authored datasheet\"\nEnd Sub","SaveOpenForm",host);
        assert(saveResult.status==VbaExecutionStatus::Completed&&current()==form&&form->hasUnsavedChanges()&&read().first=="layout discard keeps record");
        const auto readSavedLayout=[&] {
            sql.prepare("SELECT definition FROM _la_objects WHERE kind='form' AND name=?");sql.addBindValue(name);assert(sql.exec()&&sql.next());
            const auto value=QJsonDocument::fromJson(sql.value(0).toByteArray()).object();sql.finish();return value.value("datasheet_layout").toObject();
        };
        assert(readSavedLayout().value("row_height").toInt()==900);
        assert(readSavedLayout().value("columns").toObject().value("Note").toObject().value("width").toInt()==1500);
        root->member("Undo",{});
        assert(!form->hasUnsavedChanges()&&root->member("RowHeight",{}).asNumber()==900&&note->member("ColumnWidth",{}).asNumber()==1500&&read().first=="layout discard keeps record");
        root->assign("RowHeight",VbaValue::integer(840));
        assert(executeVbaProcedure("Sub SaveActiveForm()\nDoCmd.Save\nEnd Sub","SaveActiveForm",host).status==VbaExecutionStatus::Completed);
        assert(readSavedLayout().value("row_height").toInt()==840);
        root->assign("RowHeight",VbaValue::integer(780));
        assert(executeVbaProcedure("Sub SaveCommand()\nDoCmd.RunCommand acCmdSave\nEnd Sub","SaveCommand",host).status==VbaExecutionStatus::Completed);
        assert(readSavedLayout().value("row_height").toInt()==780);
        root->assign("RowHeight",VbaValue::integer(720));
        auto* fileMenu=window.findChild<QMenu*>("project-file-menu");auto* saveLayout=window.findChild<QAction*>("native-form-layout-save");
        assert(fileMenu&&saveLayout&&QMetaObject::invokeMethod(fileMenu,"aboutToShow",Qt::DirectConnection)&&saveLayout->isEnabled());
        saveLayout->trigger();assert(readSavedLayout().value("row_height").toInt()==720);
        root->assign("RowHeight",VbaValue::integer(660));
        QApplication::setActiveWindow(form);grid->setFocus();QApplication::processEvents();QTest::keyClick(grid,Qt::Key_S,Qt::ControlModifier);QApplication::processEvents();
        assert(readSavedLayout().value("row_height").toInt()==660);
        int invalid=0;try{commands->member("Save",{VbaValue::integer(-1),VbaValue::string("A different name")});}catch(const VbaRuntimeError& error){invalid=error.number;}
        assert(invalid==3251&&current()==form&&readSavedLayout().value("row_height").toInt()==660);
        // A named Save targets the specified open form even when another
        // form was activated; it must not save that other form's layout.
        root->assign("RowHeight",VbaValue::integer(690));
        commands->member("OpenForm",{VbaValue::string(queryName.toStdString()),VbaValue::integer(3)});
        assert(activePreviewDocument()&&activePreviewDocument()->documentName()==queryName);
        commands->member("Save",{VbaValue::integer(2),VbaValue::string(name.toStdString())});
        assert(current()==form&&readSavedLayout().value("row_height").toInt()==690);
        commands->member("Close",{VbaValue::integer(2),VbaValue::string(queryName.toStdString()),VbaValue::integer(2)});disposeStoredFormEvents();
        assert(form->close());disposeStoredFormEvents(); // Already saved: no close prompt.
    }
    commands->member("OpenForm",{VbaValue::string(name.toStdString()),VbaValue::integer(3)});
    {
        auto form=current();const auto root=makePreviewFormObject(*form);
        auto* grid=form->findChild<QTableView*>("access-form-datasheet");
        assert(root->member("RowHeight",{}).asNumber()==690&&grid&&grid->rowHeight(0)==46&&grid->columnWidth(0)==100&&read().first=="layout discard keeps record");
        assert(form->close());disposeStoredFormEvents();
    }
    // An ordinary native designer edit retains the independent layout
    // when the source and selected field set are unchanged.
    sql.prepare("SELECT definition FROM _la_objects WHERE kind='form' AND name=?");sql.addBindValue(name);assert(sql.exec()&&sql.next());
    const auto beforeDesigner=QJsonDocument::fromJson(sql.value(0).toByteArray()).object();sql.finish();
    {
        auto* explorer=window.findChild<QTreeWidget*>("database-explorer");assert(explorer);
        QTreeWidgetItem* entry=nullptr;
        for(auto* item:explorer->findItems(name,Qt::MatchExactly|Qt::MatchRecursive,0))if(item->data(0,Qt::UserRole).toString()=="form")entry=item;
        assert(entry);explorer->setCurrentItem(entry);
        auto* menu=window.findChild<QMenu*>("native-view-menu");auto* edit=window.findChild<QAction*>("native-form-edit");
        assert(menu&&edit&&QMetaObject::invokeMethod(menu,"aboutToShow",Qt::DirectConnection)&&edit->isEnabled());
        QTimer::singleShot(0,&window,[]{
            auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-form-designer");
            designer->findChild<QLineEdit*>("native-form-caption")->setText("Saved layout with new caption");
            designer->findChild<QPushButton*>("native-form-save")->click();designer->reject();
        });edit->trigger();
    }
    sql.prepare("SELECT definition FROM _la_objects WHERE kind='form' AND name=?");sql.addBindValue(name);assert(sql.exec()&&sql.next());
    const auto afterDesigner=QJsonDocument::fromJson(sql.value(0).toByteArray()).object();sql.finish();
    assert(afterDesigner.value("caption")=="Saved layout with new caption"&&afterDesigner.value("datasheet_layout")==beforeDesigner.value("datasheet_layout"));
    commands->member("OpenForm",{VbaValue::string(name.toStdString()),VbaValue::integer(3)});
    {
        auto form=current();const auto root=makePreviewFormObject(*form);auto* grid=form->findChild<QTableView*>("access-form-datasheet");
        assert(root->member("Caption",{}).asText()=="Saved layout with new caption"&&grid&&grid->rowHeight(0)==46&&grid->columnWidth(0)==100&&read().first=="layout discard keeps record");
        // Access's two actual keyboard shortcuts save different things.
        // Ctrl+S keeps a pending record draft; Shift+Enter commits only
        // the record while a separate pending layout is still unsaved.
        const auto persistedHeight=[&] {
            sql.prepare("SELECT definition FROM _la_objects WHERE kind='form' AND name=?");sql.addBindValue(name);assert(sql.exec()&&sql.next());
            const auto v=QJsonDocument::fromJson(sql.value(0).toByteArray()).object();sql.finish();return v.value("datasheet_layout").toObject().value("row_height").toInt();
        };
        root->assign("RowHeight",VbaValue::integer(600));
        assert(grid->model()->setData(grid->model()->index(0,0),QString("draft object keyboard"),Qt::EditRole)&&form->hasUnsavedChanges());
        QApplication::setActiveWindow(form);grid->setFocus();QApplication::processEvents();QTest::keyClick(grid,Qt::Key_S,Qt::ControlModifier);QApplication::processEvents();
        assert(persistedHeight()==600&&form->hasUnsavedChanges()&&read().first=="layout discard keeps record");
        root->member("Undo",{});assert(!form->hasUnsavedChanges()&&root->member("RowHeight",{}).asNumber()==600);
        root->assign("RowHeight",VbaValue::integer(750));
        assert(grid->model()->setData(grid->model()->index(0,0),QString("keyboard record commit"),Qt::EditRole)&&form->hasUnsavedChanges());
        grid->setFocus();QApplication::processEvents();QTest::keyClick(grid,Qt::Key_Return,Qt::ShiftModifier);QApplication::processEvents();
        assert(persistedHeight()==600&&!form->hasUnsavedChanges()&&read().first=="keyboard record commit"&&root->member("RowHeight",{}).asNumber()==750);
        close();assert(persistedHeight()==600&&read().first=="keyboard record commit");
    }
    phase("authored form layout save, discard and record commit");
    // Independently stored ViewsAllowed applies to the destination view,
    // including the two asymmetric opening-view combinations.
    for(const int defaultView:{0,2})for(const int allowed:{0,1,2}) {
        auto source=legacy;source.replace("DefaultView =0",QByteArray("DefaultView =")+QByteArray::number(defaultView)+"\nViewsAllowed ="+QByteArray::number(allowed));
        AccessFormPreview imported("Synthetic Access 2003 allowed views",source,{},db,&window);
        imported.show();QApplication::setActiveWindow(&imported);QApplication::processEvents();
        const auto root=makePreviewFormObject(imported);
        assert(root->member("DefaultView",{}).asNumber()==defaultView&&root->member("ViewsAllowed",{}).asNumber()==allowed);
        assert(root->member("CurrentView",{}).asNumber()==(defaultView==2?2:1));
        const int target=defaultView==2?0:2;
        const bool permitted=allowed==0||(target==0?allowed==1:allowed==2);
        assert(imported.canSwitchFormView(target)==permitted);
        int error=0;try{imported.switchFormView(target);}catch(const VbaRuntimeError& failure){error=failure.number;}
        assert(error==(permitted?0:2046));
        assert(root->member("CurrentView",{}).asNumber()==((permitted?target:defaultView)==2?2:1));
        if(permitted) {
            assert(imported.canSwitchFormView(defaultView)==(allowed==0));
            error=0;try{imported.switchFormView(defaultView);}catch(const VbaRuntimeError& failure){error=failure.number;}
            assert(error==(allowed==0?0:2046));
            assert(root->member("CurrentView",{}).asNumber()==((allowed==0?defaultView:target)==2?2:1));
        }
        assert(root->member("DefaultView",{}).asNumber()==defaultView&&!imported.hasUnsavedChanges()&&imported.close());disposeStoredFormEvents();
    }
    {
        auto source=legacy;source.replace("DefaultView =0","DefaultView =0\nPopUp =NotDefault");
        AccessFormPreview popup("Synthetic Access 2003 popup form",source,{},db,&window);popup.show();QApplication::processEvents();
        const auto root=makePreviewFormObject(popup);assert(popup.isPopupDocument()&&root->member("CurrentView",{}).asNumber()==1&&!popup.canSwitchFormView(2));
        int error=0;try{popup.switchFormView(2);}catch(const VbaRuntimeError& failure){error=failure.number;}
        assert(error==2046&&root->member("CurrentView",{}).asNumber()==1&&popup.close());disposeStoredFormEvents();
    }
    {
        auto source=legacy;source.replace("DefaultView =0","DefaultView =2");source.replace("ColumnOrder =2\nEnd","ColumnOrder =2\nColumnWidth =0\nColumnHidden =NotDefault\nEnd");
        AccessFormPreview imported("Synthetic Access 2003 historical hidden column",source,{},db,&window);imported.show();QApplication::processEvents();
        const auto root=makePreviewFormObject(imported);
        auto* grid=imported.findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&grid->model()->columnCount()==2);
        auto note=root->member("Controls",{VbaValue::string("Note")}).object;
        auto id=root->member("Controls",{VbaValue::string("ID")}).object;
        auto amount=root->member("Controls",{VbaValue::string("Amount")}).object;
        assert(note->member("ColumnHidden",{}).truthy()&&note->member("Visible",{}).truthy());
        int error=0;try{note->assign("ColumnHidden",VbaValue::logical(false));}catch(const VbaRuntimeError& failure){error=failure.number;}
        assert(error==3251&&note->member("ColumnHidden",{}).truthy()&&grid->model()->columnCount()==2);
        error=0;try{amount->assign("ColumnOrder",VbaValue::integer(1));}catch(const VbaRuntimeError& failure){error=failure.number;}
        assert(error==3251&&grid->model()->columnCount()==2);
        id->assign("ColumnHidden",VbaValue::logical(true));assert(id->member("ColumnHidden",{}).truthy()&&grid->model()->columnCount()==1);
        error=0;try{amount->assign("ColumnHidden",VbaValue::logical(true));}catch(const VbaRuntimeError& failure){error=failure.number;}
        assert(error==3251&&!amount->member("ColumnHidden",{}).truthy()&&grid->model()->columnCount()==1&&imported.close());disposeStoredFormEvents();
    }
    assert(sql.exec("SELECT Note,Amount FROM native_sheet_author WHERE ID=2")&&sql.next()&&sql.value(0).toString()=="second"&&sql.value(1).toLongLong()==98765);sql.finish();
    // A native form authored in ordinary Form View still has independently
    // stored view permissions and exact datasheet column/label identity.
    const QString restrictedName="Native restricted view form";
    QTimer::singleShot(0,&window,[&]{
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText(restrictedName);
        designer->findChild<QComboBox*>("native-form-source")->setCurrentText("native_sheet_author");
        auto* fields=designer->findChild<QListWidget*>("native-form-fields");assert(fields&&fields->count()==3);
        int idRow=-1;
        for(int i=0;i<fields->count();++i){auto* item=fields->item(i);const auto field=item->data(Qt::UserRole).toString();if(field=="ID")idRow=i;if(field=="Note")item->setText("Restricted note");item->setCheckState(Qt::Checked);}
        assert(idRow>=0);auto* idItem=fields->takeItem(idRow);fields->insertItem(0,idItem);
        QTimer::singleShot(0,designer,[&]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-form-options-dialog");
            auto* opening=dialog->findChild<QComboBox*>("native-form-option-default-view");auto* allowed=dialog->findChild<QComboBox*>("native-form-option-views-allowed");
            assert(opening&&allowed&&opening->currentData().toInt()==0&&allowed->currentData().toInt()==0);
            allowed->setCurrentIndex(allowed->findData(2));
            auto* buttons=dialog->findChild<QDialogButtonBox*>("native-form-options-buttons");
            buttons->button(QDialogButtonBox::RestoreDefaults)->click();assert(opening->currentData().toInt()==0&&allowed->currentData().toInt()==0);
            allowed->setCurrentIndex(allowed->findData(2));buttons->button(QDialogButtonBox::Ok)->click();
        });
        designer->findChild<QPushButton*>("native-form-options")->click();designer->findChild<QPushButton*>("native-form-save")->click();
    });create->trigger();
    sql.prepare("SELECT definition FROM _la_objects WHERE kind='form' AND name=?");sql.addBindValue(restrictedName);assert(sql.exec()&&sql.next());
    const auto restrictedDefinition=QJsonDocument::fromJson(sql.value(0).toByteArray()).object();sql.finish();
    const auto restrictedOptions=nativeFormOptions(restrictedDefinition.value("form_options"),true);
    assert(restrictedOptions.defaultView==0&&restrictedOptions.viewsAllowed==2&&restrictedOptions.definition().value("version").toInt()==10);
    for(const int defaultView:{0,2})for(const int allowed:{0,1,2}) {
        auto checkOptions=restrictedOptions;checkOptions.defaultView=defaultView;checkOptions.viewsAllowed=allowed;const auto encoded=checkOptions.definition();
        const auto decoded=nativeFormOptions(encoded,true);assert(decoded.defaultView==defaultView&&decoded.viewsAllowed==allowed&&decoded.definition()==encoded);
        if(allowed!=0)assert(encoded.value("version").toInt()==10);else assert(encoded.value("version").toInt()!=10);
    }
    for(const int invalid:{0,3}) {auto malformed=restrictedOptions.definition();malformed.insert("views_allowed",invalid);int error=0;try{(void)nativeFormOptions(malformed,true);}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==5);}
    {
        const auto saved=loadNativeStoredForm(db,restrictedName);assert(saved);
        const auto shape=parseAccessFormLayout(QString::fromUtf8(saved->layout));assert(shape.defaultView==0&&shape.viewsAllowed==2&&shape.nativeAuthoredDatasheet);
        const auto note=std::find_if(shape.controls.begin(),shape.controls.end(),[](const auto& c){return c.name=="Note";});
        assert(note!=shape.controls.end()&&note->datasheetColumnOrder==2&&!note->nativeDatasheetLabel.isEmpty());
        const auto label=std::find_if(shape.controls.begin(),shape.controls.end(),[&](const auto& c){return c.name==note->nativeDatasheetLabel;});
        assert(label!=shape.controls.end()&&label->type=="Label"&&label->caption=="Restricted note"&&label<note&&label->attachedControlIndex<0);
        QPointer<AccessFormPreview> form=AccessFormPreview::showDocument(AccessDocumentKind::Form,saved->name,saved->layout,saved->code,db,&window);assert(form&&form->hasDataSource());
        const auto root=makePreviewFormObject(*form);assert(root->member("CurrentView",{}).asNumber()==1&&root->member("DefaultView",{}).asNumber()==0&&form->canSwitchFormView(2));
        form->switchFormView(2);
        auto* grid=form->findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible()&&grid->model()->columnCount()==3&&grid->model()->headerData(1,Qt::Horizontal).toString()=="Restricted note");
        assert(!form->canSwitchFormView(0)&&root->member("DefaultView",{}).asNumber()==0&&root->member("ViewsAllowed",{}).asNumber()==2);
        grid->setCurrentIndex(grid->model()->index(1,1));QApplication::processEvents();
        assert(grid->model()->setData(grid->model()->index(1,1),QString("restricted saved"),Qt::EditRole));
        QTest::mouseClick(form->findChild<QPushButton*>("access-save-record"),Qt::LeftButton);QApplication::processEvents();
        assert(!form->hasUnsavedChanges()&&form->close());disposeStoredFormEvents();
    }
    {
        auto* explorer=window.findChild<QTreeWidget*>("database-explorer");assert(explorer);
        QTreeWidgetItem* entry=nullptr;
        for(auto* item:explorer->findItems(restrictedName,Qt::MatchExactly|Qt::MatchRecursive,0))if(item->data(0,Qt::UserRole).toString()=="form")entry=item;
        assert(entry);explorer->setCurrentItem(entry);
        auto* menu=window.findChild<QMenu*>("native-view-menu");auto* edit=window.findChild<QAction*>("native-form-edit");
        assert(menu&&edit&&QMetaObject::invokeMethod(menu,"aboutToShow",Qt::DirectConnection)&&edit->isEnabled());
        QTimer::singleShot(0,&window,[&]{
            auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-form-designer");
            QTimer::singleShot(0,designer,[&]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-form-options-dialog");
                auto* opening=dialog->findChild<QComboBox*>("native-form-option-default-view");auto* allowed=dialog->findChild<QComboBox*>("native-form-option-views-allowed");
                assert(opening&&allowed&&opening->currentData().toInt()==0&&allowed->currentData().toInt()==2);
                allowed->setCurrentIndex(allowed->findData(1));dialog->findChild<QDialogButtonBox*>("native-form-options-buttons")->button(QDialogButtonBox::Ok)->click();
            });
            designer->findChild<QPushButton*>("native-form-options")->click();designer->findChild<QPushButton*>("native-form-save")->click();designer->reject();
        });edit->trigger();
        sql.prepare("SELECT definition FROM _la_objects WHERE kind='form' AND name=?");sql.addBindValue(restrictedName);assert(sql.exec()&&sql.next());
        const auto revised=nativeFormOptions(QJsonDocument::fromJson(sql.value(0).toByteArray()).object().value("form_options"),true);sql.finish();
        assert(revised.defaultView==0&&revised.viewsAllowed==1&&revised.definition().value("version").toInt()==10);
        const auto saved=loadNativeStoredForm(db,restrictedName);assert(saved);
        QPointer<AccessFormPreview> form=AccessFormPreview::showDocument(AccessDocumentKind::Form,saved->name,saved->layout,saved->code,db,&window);assert(form);
        const auto root=makePreviewFormObject(*form);assert(root->member("CurrentView",{}).asNumber()==1&&root->member("ViewsAllowed",{}).asNumber()==1&&!form->canSwitchFormView(2));
        assert(form->close());disposeStoredFormEvents();
    }
    // A pre-existing ordinary version 1–8/no-options form is not migrated
    // or rewritten on open. The generated bound fields now expose the
    // same internal datasheet projection without changing Form View order.
    {
        auto oldDefinition=restrictedDefinition;oldDefinition.remove("form_options");
        const QString oldName="Native older ordinary form";
        sql.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('form',?,?)");sql.addBindValue(oldName);sql.addBindValue(QString::fromUtf8(QJsonDocument(oldDefinition).toJson(QJsonDocument::Compact)));assert(sql.exec());sql.finish();
        const auto saved=loadNativeStoredForm(db,oldName);assert(saved);
        QPointer<AccessFormPreview> form=AccessFormPreview::showDocument(AccessDocumentKind::Form,saved->name,saved->layout,saved->code,db,&window);assert(form);
        const auto root=makePreviewFormObject(*form);assert(root->member("CurrentView",{}).asNumber()==1&&root->member("ViewsAllowed",{}).asNumber()==0&&form->canSwitchFormView(2));
        form->switchFormView(2);auto* grid=form->findChild<QTableView*>("access-form-datasheet");
        assert(grid&&grid->isVisible()&&grid->model()->headerData(1,Qt::Horizontal).toString()=="Restricted note");
        assert(form->canSwitchFormView(0));form->switchFormView(0);assert(root->member("CurrentView",{}).asNumber()==1&&form->close());disposeStoredFormEvents();
        sql.prepare("SELECT definition FROM _la_objects WHERE kind='form' AND name=?");sql.addBindValue(oldName);assert(sql.exec()&&sql.next()&&QJsonDocument::fromJson(sql.value(0).toByteArray()).object()==oldDefinition);sql.finish();
        assert(window.deleteDatabaseObject(2,oldName).value("error").toInt()==0);
    }
    assert(sql.exec("SELECT Note,Amount FROM native_sheet_author WHERE ID=2")&&sql.next()&&sql.value(0).toString()=="restricted saved"&&sql.value(1).toLongLong()==98765);sql.finish();
    // A real native authored read-only continuous form repeats the
    // designed detail section over the same physical records, not a
    // single form that merely reports a different DefaultView.
    const QString continuousName="Native authored continuous form";
    QTimer::singleShot(0,&window,[&]{
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText(continuousName);
        designer->findChild<QComboBox*>("native-form-source")->setCurrentText("native_sheet_author");
        auto* fields=designer->findChild<QListWidget*>("native-form-fields");assert(fields&&fields->count()==3);
        int idRow=-1;
        for(int i=0;i<fields->count();++i){auto* item=fields->item(i);const auto field=item->data(Qt::UserRole).toString();if(field=="ID")idRow=i;if(field=="Note")item->setText("Continuous note");item->setCheckState(Qt::Checked);}
        assert(idRow>=0);auto* idItem=fields->takeItem(idRow);fields->insertItem(0,idItem);
        QTimer::singleShot(0,designer,[&]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-form-options-dialog");
            auto* opening=dialog->findChild<QComboBox*>("native-form-option-default-view");assert(opening&&opening->findData(1)>=0);
            opening->setCurrentIndex(opening->findData(1));
            dialog->findChild<QCheckBox*>("native-form-option-snapshot")->setChecked(true);
            dialog->findChild<QDialogButtonBox*>("native-form-options-buttons")->button(QDialogButtonBox::Ok)->click();
        });
        designer->findChild<QPushButton*>("native-form-options")->click();designer->findChild<QPushButton*>("native-form-save")->click();designer->reject();
    });create->trigger();
    sql.prepare("SELECT definition FROM _la_objects WHERE kind='form' AND name=?");sql.addBindValue(continuousName);assert(sql.exec()&&sql.next());
    const auto continuousDefinition=QJsonDocument::fromJson(sql.value(0).toByteArray()).object();sql.finish();
    const auto continuousOptions=nativeFormOptions(continuousDefinition.value("form_options"),true);
    assert(continuousOptions.defaultView==1&&continuousOptions.recordsetType==2&&continuousOptions.definition().value("version").toInt()==9);
    auto writableContinuous=continuousOptions;writableContinuous.dataEntry=true;
    int unsupportedContinuous=0;try{validateNativeFormOptions(writableContinuous,true,NativeSourceView{});}catch(const VbaRuntimeError& failure){unsupportedContinuous=failure.number;}
    assert(unsupportedContinuous==3251);
    const auto savedContinuous=loadNativeStoredForm(db,continuousName);assert(savedContinuous);
    QPointer<AccessFormPreview> continuousForm=AccessFormPreview::showDocument(AccessDocumentKind::Form,savedContinuous->name,savedContinuous->layout,savedContinuous->code,db,&window);
    assert(continuousForm);continuousForm->resize(900,650);QApplication::processEvents();
    {
        const auto root=makePreviewFormObject(*continuousForm);
        auto* list=continuousForm->findChild<QListView*>("access-form-continuous");assert(list&&list->isVisible());
        assert(root->member("DefaultView",{}).asNumber()==1&&root->member("CurrentView",{}).asNumber()==1&&list->model()->rowCount()==2&&list->model()->columnCount()==3);
        assert(list->model()->data(list->model()->index(0,1)).toString()=="keyboard record commit"&&list->model()->data(list->model()->index(1,1)).toString()=="restricted saved");
        const auto first=list->visualRect(list->model()->index(0,0)),second=list->visualRect(list->model()->index(1,0));
        assert(first.isValid()&&second.isValid()&&second.top()>first.top()&&list->viewport()->rect().contains(first.center())&&list->viewport()->rect().contains(second.center()));
        assert(!(list->model()->flags(list->model()->index(1,1))&Qt::ItemIsEditable));
        QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,second.center());QApplication::processEvents();
        assert(root->member("CurrentRecord",{}).asNumber()==2&&root->item("Note").asText()=="restricted saved"&&!continuousForm->hasUnsavedChanges());
        list->setFocus();QTest::keyClick(list,Qt::Key_Up);QApplication::processEvents();
        assert(root->member("CurrentRecord",{}).asNumber()==1&&root->item("Note").asText()=="keyboard record commit");
        QTest::keyClick(list,Qt::Key_Down);QApplication::processEvents();assert(root->member("CurrentRecord",{}).asNumber()==2);
        const auto markedWidth=list->sizeHintForIndex(list->model()->index(1,0)).width();root->assign("RecordSelectors",VbaValue::logical(false));
        assert(list->sizeHintForIndex(list->model()->index(1,0)).width()==markedWidth-20&&root->member("CurrentRecord",{}).asNumber()==2);
        root->assign("RecordSelectors",VbaValue::logical(true));assert(list->sizeHintForIndex(list->model()->index(1,0)).width()==markedWidth);
        assert(continuousForm->canSwitchFormView(2));continuousForm->switchFormView(2);
        auto* sheet=continuousForm->findChild<QTableView*>("access-form-datasheet");assert(sheet&&sheet->isVisible()&&list->isHidden()&&root->member("CurrentView",{}).asNumber()==2&&root->member("CurrentRecord",{}).asNumber()==2);
        assert(continuousForm->canSwitchFormView(0));continuousForm->switchFormView(0);
        assert(list->isVisible()&&sheet->isHidden()&&root->member("CurrentView",{}).asNumber()==1&&root->member("CurrentRecord",{}).asNumber()==2);
        assert(!continuousForm->hasUnsavedChanges()&&continuousForm->close());disposeStoredFormEvents();
    }
    commands->member("OpenForm",{VbaValue::string(continuousName.toStdString())});
    for(const auto& form:AccessFormPreview::projectDocuments(db))if(form&&form->documentName()==continuousName)continuousForm=form;
    assert(continuousForm&&continuousForm->findChild<QListView*>("access-form-continuous")->isVisible());
    assert(continuousForm->close());disposeStoredFormEvents();
    sql.prepare("SELECT definition FROM _la_objects WHERE kind='form' AND name=?");sql.addBindValue(continuousName);assert(sql.exec()&&sql.next()&&QJsonDocument::fromJson(sql.value(0).toByteArray()).object()==continuousDefinition);sql.finish();
    assert(window.deleteDatabaseObject(2,continuousName).value("error").toInt()==0);
    assert(window.deleteDatabaseObject(2,restrictedName).value("error").toInt()==0);
    phase("authored continuous form and restricted view configurations");
    // Actual authored direct-table sheet, existing record menu paths for
    // new record, normal Save validation and the native deletion warning.
    commands->member("OpenForm",{VbaValue::string(name.toStdString()),VbaValue::integer(3)});
    {
        auto form=current();auto root=makePreviewFormObject(*form);auto* grid=form->findChild<QTableView*>("access-form-datasheet");assert(grid&&grid->isVisible());
        const auto noteColumn=[&](){for(int i=0;i<grid->model()->columnCount();++i)if(grid->model()->headerData(i,Qt::Horizontal,Qt::UserRole).toString()=="Note")return i;return -1;};
        assert(noteColumn()>=0);QApplication::setActiveWindow(form);grid->setCurrentIndex(grid->model()->index(0,noteColumn()));grid->setFocus();QApplication::processEvents();
        auto* records=window.findChild<QMenu*>("native-records-menu");
        auto* add=records->findChild<QAction*>("native-record-new");
        auto* save=records->findChild<QAction*>("native-record-save");
        auto* del=records->findChild<QAction*>("native-record-delete");assert(records&&add&&save&&del);
        assert(sql.exec("SELECT count(*) FROM native_sheet_author")&&sql.next());const int before=sql.value(0).toInt();sql.finish();
        assert(QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection)&&add->isEnabled()&&!save->isEnabled());
        add->trigger();QApplication::processEvents();assert(root->member("NewRecord",{}).truthy());
        auto cell=grid->model()->index(grid->model()->rowCount()-1,noteColumn());
        grid->setCurrentIndex(cell);grid->setFocus();QApplication::processEvents();
        assert(grid->model()->setData(cell,QString("menu-created-record"),Qt::EditRole)&&form->hasUnsavedChanges());
        assert(sql.exec("SELECT count(*) FROM native_sheet_author")&&sql.next()&&sql.value(0).toInt()==before);sql.finish();
        assert(QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection)&&save->isEnabled()&&!del->isEnabled());
        save->trigger();QApplication::processEvents();
        assert(!form->hasUnsavedChanges()&&!root->member("NewRecord",{}).truthy()&&root->item("Note").asText()=="menu-created-record");
        assert(sql.exec("SELECT ID FROM native_sheet_author WHERE Note='menu-created-record'")&&sql.next());
        const auto newId=sql.value(0).toLongLong();assert(newId==root->item("ID").asNumber()&&!sql.next());sql.finish();
        assert(QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection)&&del->isEnabled());
        const bool previousWarnings=nativeWarningsEnabled();setNativeWarningsEnabled(true);
        const auto restoreWarnings=qScopeGuard([&]{setNativeWarningsEnabled(previousWarnings);});
        bool confirmed=false;QTimer responder;QObject::connect(&responder,&QTimer::timeout,&window,[&]{
            if(auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());box&&box->objectName()=="access-delete-confirm"){
                confirmed=true;box->button(QMessageBox::Yes)->click();
            }
        });
        responder.start(1);del->trigger();responder.stop();QApplication::processEvents();
        assert(confirmed&&!form->hasUnsavedChanges());
        assert(sql.exec("SELECT count(*) FROM native_sheet_author")&&sql.next()&&sql.value(0).toInt()==before);sql.finish();
        assert(sql.prepare("SELECT count(*) FROM native_sheet_author WHERE ID=?"));sql.addBindValue(newId);assert(sql.exec()&&sql.next()&&sql.value(0).toInt()==0);sql.finish();
        // Copy an actual selected record (including the typed Currency)
        // and append it through the real Edit menu. Its counter is generated
        // independently; the existing physical record is not overwritten.
        QApplication::setActiveWindow(form);grid->setCurrentIndex(grid->model()->index(0,noteColumn()));grid->setFocus();QApplication::processEvents();
        const auto sourceId=root->item("ID").asNumber();const auto sourceNote=root->item("Note").asText();const auto sourceAmount=root->item("Amount").currencyUnits;
        auto* edit=window.findChild<QMenu*>("native-edit-menu");auto* append=edit->findChild<QAction*>("edit-paste-append");auto* copy=edit->findChild<QAction*>("edit-copy");assert(edit&&append&&copy);
        const auto updateEdit=[&]{assert(QMetaObject::invokeMethod(edit,"aboutToShow",Qt::DirectConnection));};
        QApplication::clipboard()->setText("ordinary text");updateEdit();assert(!append->isEnabled());
        commands->member("RunCommand",{VbaValue::integer(50)});updateEdit();assert(copy->isEnabled());copy->trigger();
        assert(QApplication::clipboard()->mimeData()->hasFormat(nativeRecordMime));updateEdit();assert(append->isEnabled());
        root->assign("AllowAdditions",VbaValue::logical(false));updateEdit();assert(!append->isEnabled());
        root->assign("AllowAdditions",VbaValue::logical(true));grid->setFocus();QApplication::processEvents();updateEdit();assert(append->isEnabled());
        append->trigger();QApplication::processEvents();
        const auto appendedId=root->item("ID").asNumber();assert(appendedId>newId&&appendedId!=sourceId&&!form->hasUnsavedChanges());
        assert(root->item("Note").asText()==sourceNote&&root->item("Amount").currencyUnits==sourceAmount);
        assert(sql.exec("SELECT count(*) FROM native_sheet_author")&&sql.next()&&sql.value(0).toInt()==before+1);sql.finish();
        assert(sql.prepare("SELECT Note,Amount FROM native_sheet_author WHERE ID=?"));sql.addBindValue(sourceId);assert(sql.exec()&&sql.next()&&sql.value(0).toString().toStdString()==sourceNote&&sql.value(1).toLongLong()==sourceAmount);sql.finish();
        assert(sql.prepare("SELECT Note,Amount FROM native_sheet_author WHERE ID=?"));sql.addBindValue(appendedId);assert(sql.exec()&&sql.next()&&sql.value(0).toString().toStdString()==sourceNote&&sql.value(1).toLongLong()==sourceAmount);sql.finish();
        assert(form->close());disposeStoredFormEvents();
        assert(sql.prepare("DELETE FROM native_sheet_author WHERE ID=?"));sql.addBindValue(appendedId);assert(sql.exec()&&sql.numRowsAffected()==1);sql.finish();
    }
    phase("authored datasheet record menu and append");
    // The same actually authored form explicitly opened in ordinary Form
    // View must expose the established record lifecycle through its menu.
    commands->member("OpenForm",{VbaValue::string(name.toStdString())});
    {
        auto form=current();auto root=makePreviewFormObject(*form);assert(root->member("CurrentView",{}).asNumber()==1);
        auto* note=form->findChild<QLineEdit*>("access-control-Note");auto* amount=form->findChild<QLineEdit*>("access-control-Amount");assert(note&&amount&&note->isVisible());
        auto* records=window.findChild<QMenu*>("native-records-menu");assert(records);
        auto* descending=records->findChild<QAction*>("native-sort-descending");auto* first=records->findChild<QAction*>("native-record-first");auto* next=records->findChild<QAction*>("native-record-next");auto* previous=records->findChild<QAction*>("native-record-previous");auto* last=records->findChild<QAction*>("native-record-last");auto* add=records->findChild<QAction*>("native-record-new");auto* save=records->findChild<QAction*>("native-record-save");auto* del=records->findChild<QAction*>("native-record-delete");assert(descending&&first&&next&&previous&&last&&add&&save&&del);
        const auto refresh=[&]{assert(QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection));};
        const auto focus=[&]{QApplication::setActiveWindow(form);note->setFocus();QApplication::processEvents();assert(note->hasFocus());refresh();};
        const auto physical=[&]{QVector<QVariantList> rows;assert(sql.exec("SELECT ID,Note,Amount FROM native_sheet_author ORDER BY ID"));while(sql.next())rows.append({sql.value(0),sql.value(1),sql.value(2)});sql.finish();return rows;};
        const auto before=physical();assert(before.size()==2);root->assign("OrderByOn",VbaValue::logical(false));
        focus();const auto anchor=root->item("ID").asNumber();assert(descending->isEnabled());amount->setFocus();QApplication::processEvents();descending->trigger();assert(!root->member("OrderByOn",{}).truthy());
        focus();descending->trigger();assert(root->member("OrderByOn",{}).truthy()&&root->item("ID").asNumber()==anchor);
        assert(sql.exec("SELECT ID FROM native_sheet_author ORDER BY Note DESC")&&sql.next());const auto firstId=sql.value(0).toLongLong();assert(sql.next());const auto lastId=sql.value(0).toLongLong();assert(!sql.next());sql.finish();
        focus();assert(first->isEnabled());first->trigger();assert(root->item("ID").asNumber()==firstId);
        focus();assert(next->isEnabled());next->trigger();assert(root->item("ID").asNumber()==lastId);
        focus();assert(previous->isEnabled());previous->trigger();assert(root->item("ID").asNumber()==firstId);
        focus();assert(last->isEnabled());last->trigger();assert(root->item("ID").asNumber()==lastId);
        auto* edit=window.findChild<QMenu*>("native-edit-menu");assert(edit);auto* find=edit->findChild<QAction*>("table-find");auto* again=edit->findChild<QAction*>("table-find-next");auto* replace=edit->findChild<QAction*>("table-replace");assert(find&&again&&replace);
        const auto editRefresh=[&]{assert(QMetaObject::invokeMethod(edit,"aboutToShow",Qt::DirectConnection));};
        focus();note->setSelection(0,2);editRefresh();assert(find->isEnabled()&&replace->isEnabled()&&!again->isEnabled());
        amount->setFocus();QApplication::processEvents();find->trigger();assert(!form->findChild<QDialog*>("access-find-dialog"));
        focus();note->setSelection(0,2);const auto selectedText=note->selectedText();assert(selectedText.size()==2);editRefresh();find->trigger();QApplication::processEvents();
        auto* findDialog=form->findChild<QDialog*>("access-find-dialog");assert(findDialog&&findDialog->isVisible());
        auto* search=findDialog->findChild<QLineEdit*>("access-find-text");auto* scope=findDialog->findChild<QComboBox*>("access-find-field");auto* searchNext=findDialog->findChild<QPushButton*>("access-find-next");assert(search&&scope&&searchNext&&search->text()==selectedText&&scope->currentData().toString()=="Note");
        search->setText("e");searchNext->click();const auto found=root->item("ID").asNumber();assert(found==firstId||found==lastId);
        findDialog->reject();disposeStoredFormEvents();focus();editRefresh();assert(again->isEnabled());again->trigger();assert(root->item("ID").asNumber()!=found&&physical()==before);
        root->assign("AllowAdditions",VbaValue::logical(false));focus();assert(!add->isEnabled());root->assign("AllowAdditions",VbaValue::logical(true));
        focus();assert(add->isEnabled()&&!save->isEnabled());add->trigger();assert(root->member("NewRecord",{}).truthy());
        focus();note->selectAll();QTest::keyClicks(note,"normal-menu-created");QApplication::processEvents();refresh();assert(form->hasUnsavedChanges()&&save->isEnabled()&&!del->isEnabled()&&physical()==before);
        save->trigger();QApplication::processEvents();assert(!form->hasUnsavedChanges()&&!root->member("NewRecord",{}).truthy()&&root->item("Note").asText()=="normal-menu-created");
        const auto newId=root->item("ID").asNumber();assert(newId!=firstId&&newId!=lastId&&physical().size()==before.size()+1);
        root->assign("AllowEdits",VbaValue::logical(false));focus();editRefresh();assert(find->isEnabled()&&!replace->isEnabled());root->assign("AllowEdits",VbaValue::logical(true));
        focus();note->setSelection(0,6);editRefresh();assert(replace->isEnabled());replace->trigger();QApplication::processEvents();
        auto* replaceDialog=form->findChild<QDialog*>("access-form-replace-dialog");assert(replaceDialog&&replaceDialog->isVisible());
        auto* replaceQuery=replaceDialog->findChild<QLineEdit*>("native-table-find-text");auto* replaceWith=replaceDialog->findChild<QLineEdit*>("native-table-replace-with");auto* replaceScope=replaceDialog->findChild<QComboBox*>("native-table-find-field");auto* replaceCurrent=replaceDialog->findChild<QPushButton*>("native-table-replace-current");assert(replaceQuery&&replaceWith&&replaceScope&&replaceCurrent&&replaceQuery->text()=="normal"&&replaceScope->currentText()=="Note");
        replaceQuery->setText("normal-menu-created");replaceWith->setText("normal-menu-replaced");replaceCurrent->click();QApplication::processEvents();
        assert(root->item("ID").asNumber()==newId&&root->item("Note").asText()=="normal-menu-replaced"&&!form->hasUnsavedChanges());
        assert(sql.prepare("SELECT Note FROM native_sheet_author WHERE ID=?"));sql.addBindValue(newId);assert(sql.exec()&&sql.next()&&sql.value(0).toString()=="normal-menu-replaced"&&!sql.next());sql.finish();
        replaceDialog->reject();disposeStoredFormEvents();
        root->assign("AllowDeletions",VbaValue::logical(false));focus();assert(!del->isEnabled());root->assign("AllowDeletions",VbaValue::logical(true));
        focus();assert(del->isEnabled());const bool previousWarnings=nativeWarningsEnabled();setNativeWarningsEnabled(true);const auto restoreWarnings=qScopeGuard([&]{setNativeWarningsEnabled(previousWarnings);});
        bool confirmed=false;QTimer responder;QObject::connect(&responder,&QTimer::timeout,&window,[&]{if(auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());box&&box->objectName()=="access-delete-confirm"){confirmed=true;box->button(QMessageBox::Yes)->click();}});
        responder.start(1);del->trigger();responder.stop();QApplication::processEvents();assert(confirmed&&physical()==before&&!form->hasUnsavedChanges());
        assert(form->close());disposeStoredFormEvents();
    }
    phase("authored normal form record menu lifecycle");
    assert(window.deleteDatabaseObject(2,name).value("error").toInt()==0);
    assert(window.deleteDatabaseObject(2,queryName).value("error").toInt()==0);
    assert(sql.exec("DROP TABLE native_sheet_author"));sql.finish();
}

void exerciseEmbeddedDatasheetMenus(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE native_embedded_menu_rows(ID INTEGER4 NOT NULL PRIMARY KEY,Note TEXT,Amount CURRENCY_TICKS)"));
    assert(sql.exec("INSERT INTO native_embedded_menu_rows VALUES(1,'first',10000),(2,'second',20000)"));sql.finish();
    const QByteArray childSource=R"FORM(Begin Form
DefaultView =2
RecordSource ="SELECT ID,Note,Amount FROM native_embedded_menu_rows ORDER BY ID"
AllowEdits =NotDefault
AllowAdditions =NotDefault
AllowDeletions =NotDefault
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
ColumnOrder =2
ColumnWidth =1800
End
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
ColumnOrder =3
ColumnWidth =1050
Format ="0.00"
End
End
End
)FORM";
    const auto digest=QString::fromLatin1(QCryptographicHash::hash(childSource,QCryptographicHash::Sha256).toHex());
    const QString childName="Embedded menu readonly fixture";
    assert(sql.prepare("INSERT INTO _la_access_artifacts(source_sha256,source_filename,kind,name,status,format,detail,source_bytes) VALUES(?, 'synthetic', 'form', ?, 'exported', 'access-saveastext', '', ?)"));
    sql.addBindValue(digest);sql.addBindValue(childName);sql.addBindValue(childSource);assert(sql.exec());sql.finish();
    const QByteArray parentSource=R"FORM(Begin Form
Width =9000
Begin Section
Height =5500
Begin TextBox
Name ="ParentFocus"
Left =200
Top =100
Width =2000
Height =350
End
Begin Subform
Name ="Journal"
SourceObject ="Form.Embedded menu readonly fixture"
Left =200
Top =600
Width =7800
Height =4200
End
End
End
)FORM";
    AccessFormPreview parent("Embedded menu parent",parentSource,{},db,&window);
    parent.show();QApplication::setActiveWindow(&parent);QApplication::processEvents();
    auto* grid=parent.findChild<QTableView*>("access-form-datasheet");
    auto* child=grid?dynamic_cast<AccessFormPreview*>(grid->parentWidget()):nullptr;
    assert(child&&grid->isVisible()&&grid->model()->rowCount()==2);
    auto childRoot=makePreviewFormObject(*child),parentRoot=makePreviewFormObject(parent);
    auto* edit=window.findChild<QMenu*>("native-edit-menu");
    auto* records=window.findChild<QMenu*>("native-records-menu");
    auto* descending=records->findChild<QAction*>("native-sort-descending");
    auto* search=edit->findChild<QAction*>("table-find");
    auto* copy=edit->findChild<QAction*>("edit-copy");
    auto* all=edit->findChild<QAction*>("edit-select-all");
    auto* paste=edit->findChild<QAction*>("edit-paste");
    auto* replace=edit->findChild<QAction*>("table-replace");
    assert(edit&&records&&descending&&search&&copy&&all&&paste&&replace);
    grid->setCurrentIndex(grid->model()->index(1,0));grid->setFocus();QApplication::processEvents();assert(grid->hasFocus());
    NativeStandardModuleHost navigationHost(&window,db,[]{});
    const auto navigation=navigationHost.applicationObject()->member("DoCmd",{}).object;
    navigation->member("GoToControl",{VbaValue::string("Amount")});assert(grid->currentIndex().column()==1&&childRoot->item("ID").asNumber()==2);
    navigation->member("GoToRecord",{VbaValue::integer(-1),VbaValue::string(""),VbaValue::integer(2)});
    assert(childRoot->item("ID").asNumber()==1&&childRoot->member("CurrentRecord",{}).asNumber()==1);
    navigation->member("GoToRecord",{VbaValue::integer(-1),VbaValue::string(""),VbaValue::integer(3)});
    assert(childRoot->item("ID").asNumber()==2&&childRoot->member("CurrentRecord",{}).asNumber()==2);
    navigation->member("GoToControl",{VbaValue::string("Note")});assert(grid->currentIndex().column()==0);
    assert(QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection)&&descending->isEnabled());
    descending->trigger();QApplication::processEvents();
    assert(childRoot->item("ID").asNumber()==2&&childRoot->member("CurrentRecord",{}).asNumber()==1&&
        grid->model()->data(grid->model()->index(0,0)).toString()=="second"&&!parentRoot->member("OrderByOn",{}).truthy());
    auto* last=records->findChild<QAction*>("native-record-last");
    auto* previous=records->findChild<QAction*>("native-record-previous");
    auto* next=records->findChild<QAction*>("native-record-next");
    auto* add=records->findChild<QAction*>("native-record-new");
    auto* save=records->findChild<QAction*>("native-record-save");
    auto* del=records->findChild<QAction*>("native-record-delete");
    assert(last&&previous&&next&&add&&save&&del);
    assert(QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection)&&last->isEnabled()&&next->isEnabled()&&
        !previous->isEnabled()&&!add->isEnabled()&&!save->isEnabled()&&!del->isEnabled());
    last->trigger();QApplication::processEvents();assert(childRoot->item("ID").asNumber()==1&&childRoot->member("CurrentRecord",{}).asNumber()==2);
    assert(QMetaObject::invokeMethod(records,"aboutToShow",Qt::DirectConnection)&&previous->isEnabled()&&!next->isEnabled());
    previous->trigger();assert(childRoot->item("ID").asNumber()==2&&childRoot->member("CurrentRecord",{}).asNumber()==1);
    assert(QMetaObject::invokeMethod(edit,"aboutToShow",Qt::DirectConnection)&&search->isEnabled()&&!paste->isEnabled()&&!replace->isEnabled());
    search->trigger();QApplication::processEvents();
    auto* dialog=child->findChild<QDialog*>("access-find-dialog");assert(dialog&&dialog->isVisible());
    assert(dialog->findChild<QComboBox*>("access-find-field")->currentData().toString()=="Note");
    dialog->reject();disposeStoredFormEvents();
    QApplication::setActiveWindow(&parent);grid->setFocus();QApplication::processEvents();
    QTest::keyClick(grid,Qt::Key_F8);QTest::keyClick(grid,Qt::Key_Right);
    assert(QMetaObject::invokeMethod(edit,"aboutToShow",Qt::DirectConnection)&&copy->isEnabled());
    copy->trigger();assert(QApplication::clipboard()->text()=="second\t"+grid->model()->data(grid->model()->index(0,1)).toString());
    assert(QMetaObject::invokeMethod(edit,"aboutToShow",Qt::DirectConnection)&&all->isEnabled());
    all->trigger();assert(childRoot->member("SelHeight",{}).asNumber()==2);
    QTest::keyClick(grid,Qt::Key_Escape);
    // Stale popup targeting must not search a different form/control.
    assert(QMetaObject::invokeMethod(edit,"aboutToShow",Qt::DirectConnection)&&search->isEnabled());
    auto* focus=parent.findChild<QLineEdit*>("access-control-ParentFocus");assert(focus&&focus->isVisible());
    focus->setFocus();QApplication::processEvents();assert(focus->hasFocus());search->trigger();
    assert(!child->findChild<QDialog*>("access-find-dialog")&&!parent.findChild<QDialog*>("access-find-dialog"));
    assert(!child->hasUnsavedChanges()&&!parent.hasUnsavedChanges()&&parent.close());disposeStoredFormEvents();
    assert(sql.prepare("DELETE FROM _la_access_artifacts WHERE source_sha256=? AND kind='form' AND name=?"));sql.addBindValue(digest);sql.addBindValue(childName);assert(sql.exec());sql.finish();
    assert(sql.exec("DROP TABLE native_embedded_menu_rows"));sql.finish();
}

}
void exerciseStoredForm(MainWindow& window,QSqlDatabase db,const std::function<void(const char*)>& phase) {
    exerciseAuthoredDatasheet(window,db,phase);phase("authored form record menu actions");
    exerciseEmbeddedDatasheetMenus(window,db);phase("embedded form menu actions and navigation");
    exerciseFormResize(db);
    exerciseAuthoredApplyFilter(window,db);phase("authored ApplyFilter event binding and runtime");
    exerciseAuthoredKeysAndDeletion(window,db);
    exerciseAuthoredCalendarDefaults(window,db);
    phase("authored form keys, deletion and calendar defaults");
    testNativeBoundPrefixes(db);
    testReadOnlyContinuousLookup(db);
    testEditableContinuousLookup(db);
    testContinuousValueList(db);
    testDatasheetCheckBoxes(db);
    testReadOnlyDatasheetLookup(db);
    testDatasheetValueList(db);
    testLockedDatasheetLookup(db);
    testEditableDatasheetLookup(db);
    testDatasheetLookupKeyboard(db);
    phase("stored form lookup and checkbox interactions");
    testDatasheetControlFocus(db);
    testDatasheetSelectionProperties(db);
    testLongNativeFormDatasheetEditor(db);
    testNativeFormDatasheetZoom(db);
    testNativeFormDatasheetEditorZoom(db);
    testNativeFormDatasheetF2(db);
    testNativeFormDatasheetEscape(db);
    testNativeFormDatasheetShiftEnter(db);
    testNativeFormDatasheetRepeatPrevious(db);
    testNativeFormDatasheetClockKeys(db);
    testNativeFormDatasheetNewlineKey(db);
    testNativeEnterKeyBehavior(db);
    testNativeEnterKeyBehaviorDesign();
    phase("stored form datasheet editor keyboard and focus");
    testNativeInsertFieldDefault(db);
    testNativePhysicalFieldDefault(db);
    testNativeActiveFormShortcuts(db);
    testNativeFormFindGrid(db);
    testNativeFormattedFormFindGrid(db);
    testNativeActiveFormFindGrid(db);
    testNativeFormReplaceGrid(db);
    testNativeFormViewReplace(window,db);
    testNativeFormUserFiltersWithCurrent(window,db);
    testNativeFormReplaceAllGrid(db);
    testNativeFormViewReplaceAll(db);
    testNativeFormReplaceScopeGrid(db);
    testNativeFormReplaceScopeView(db);
    for(const auto& surface:QStringList{"form","form-sheet","table","query"})testNativeBlankFind(db,surface);
    for(const auto& surface:QStringList{"form","form-sheet","table"})testNativeFormattedNullFind(db,surface);
    phase("stored form search and replace interactions");
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE native_designed_records(id INTEGER PRIMARY KEY,first TEXT,\"second value\" TEXT)"));
    assert(sql.exec("INSERT INTO native_designed_records VALUES(1,'before','initial')"));
    sql.finish();
    exerciseTextBoxMouseMove(db);
    const QString module=R"VBA(Private state As Long
Private mouseTrace As String
Private heldOwner As Access.Form
Private heldControl As Control
Function TypedSelf() As Form
Set TypedSelf=Me
End Function
Sub ClearForm(ByRef value As Access.Form)
Set value=Nothing
End Sub
Sub MarkControl(ByVal value As Access.Control)
value.Tag="typed-control"
End Sub
Function IsFirstControl(ByVal unused As Long, ByVal value As Control) As Boolean
IsFirstControl=value.Name="first"
End Function
Function Len(ByVal value As Control) As Long
Len=VBA.Len(value.Name)
End Function
Function EmptyControl(Optional ByVal value As Control=Nothing) As Boolean
EmptyControl=value Is Nothing
End Function
Sub EditTypedField()
Dim target As TextBox
Set target=Me!first
target="typed edit"
End Sub
Private Sub Form_Load()
state=1
Dim owner As Form, field As Access.TextBox, wrong As Object, slotError As Long, argumentError As Long
Set owner=TypedSelf()
Set heldOwner=owner
Set field=Me!first
Set heldControl=field
MarkControl Me!first
If Len(Me!first)<>5 Then Err.Raise 5
If Not IsFirstControl(value:=Me!first,unused:=1) Then Err.Raise 5
ClearForm owner
If Not owner Is Nothing Then Err.Raise 5
If Not EmptyControl() Then Err.Raise 5
Set wrong=CurrentDb
On Error Resume Next
Set heldOwner=wrong
slotError=Err.Number
Err.Clear
MarkControl wrong
argumentError=Err.Number
On Error GoTo 0
If slotError<>13 Or argumentError<>13 Then Err.Raise 5
If Not heldOwner Is Me Then Err.Raise 5
If field.Name<>"first" Then Err.Raise 5
If Not TypeOf Me Is Access.Form Then Err.Raise 5
If Not TypeOf Me!first Is TextBox Then Err.Raise 5
If Not TypeOf Me!btnSpeichern Is CommandButton Then Err.Raise 5
If Not TypeOf Me.Controls Is Access.Controls Then Err.Raise 5
If TypeOf Me Is Report Then Err.Raise 5
End Sub
Private Sub first_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
If Button=1 Then mouseTrace=CStr(Button) & ":" & CStr(Shift) & ":" & CStr(X) & ":" & CStr(Y)
End Sub
Private Sub first_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
If Button=1 Then mouseTrace=mouseTrace & "|up"
End Sub
Private Sub first_Click()
Me.Tag=mouseTrace & "|click"
Me!first.SelStart=0
Me!first.SelLength=0
End Sub
Private Sub first_DblClick(Cancel As Integer)
Me.Tag="text-double"
Cancel=True
End Sub
Private Sub btnSpeichern_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
Me.Tag="save-down"
End Sub
Private Sub btnSpeichern_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
If Me.Tag<>"save-down" Then Err.Raise 5
Me!first=Me!first & "|up"
End Sub
Private Sub btnAktion_Click()
state=state+1
Me![second value]=CStr(state)
DoCmd.RunCommand acCmdSaveRecord
End Sub
Sub OpenOwnedChild()
DoCmd.OpenForm "Owned Child"
DoCmd.Close acForm,"Owned Native Form"
End Sub
)VBA";
    auto* toolbar=window.findChild<QToolBar*>(); assert(toolbar);
    QAction* create=nullptr; for(auto* action:toolbar->actions()) if(action->text()=="+ Formular") create=action;
    assert(create);
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->objectName()=="native-form-designer");
        dialog->findChild<QLineEdit*>("native-form-name")->setText("Owned Native Form");
        dialog->findChild<QLineEdit*>("native-form-caption")->setText("Owned form caption");
        dialog->findChild<QComboBox*>("native-form-source")->setCurrentText("native_designed_records");
        auto* fields=dialog->findChild<QListWidget*>("native-form-fields"); assert(fields && fields->count()==3 && fields->item(2)->data(Qt::UserRole).toString()=="id" && fields->item(2)->checkState()==Qt::Unchecked);
        auto* moved=fields->takeItem(1); assert(moved->data(Qt::UserRole).toString()=="second value");
        moved->setText("Second \"caption\""); fields->insertItem(0,moved);
        fields->setCurrentItem(moved);
        dialog->findChild<QSpinBox*>("native-form-field-left")->setValue(2400);
        dialog->findChild<QSpinBox*>("native-form-field-width")->setValue(2400);
        auto* code=dialog->findChild<QPlainTextEdit*>("native-form-vba"); code->setPlainText(module);
        QApplication::setActiveWindow(dialog); code->setFocus(); QApplication::processEvents();
        QTest::keyClick(code,Qt::Key_S,Qt::ControlModifier);
        assert(!dialog->isWindowModified());
        assert(dialog->isVisible() && QApplication::activeModalWidget()==dialog);
        assert(sql.exec("SELECT definition FROM main._la_objects WHERE kind='form' AND name='Owned Native Form'") && sql.next());
        assert(QJsonDocument::fromJson(sql.value(0).toByteArray()).object().value("vba").toString()==module); sql.finish();
        auto* undo=dialog->findChild<QPushButton*>("native-designer-undo");auto* redo=dialog->findChild<QPushButton*>("native-designer-redo");assert(undo && redo);
        auto* caption=dialog->findChild<QLineEdit*>("native-form-caption");auto* source=dialog->findChild<QComboBox*>("native-form-source");
        caption->setText("Unsaved designer caption");source->setCurrentText("SELECT id FROM native_designed_records");
        fields=dialog->findChild<QListWidget*>("native-form-fields");assert(fields->count()==1);fields->setCurrentRow(0);
        fields->item(0)->setData(Qt::UserRole+2,QJsonObject{{"OnClick","[Event Procedure]"}});
        dialog->findChild<QSpinBox*>("native-form-field-left")->setValue(2700);code->setPlainText(module+"\n' unsaved authoring change\n");
        assert(undo->isEnabled() && dialog->isWindowModified());undo->click();
        assert(!dialog->isWindowModified() && caption->text()=="Owned form caption" && source->currentText()=="native_designed_records");
        assert(fields->count()==3 && fields->item(2)->checkState()==Qt::Unchecked && fields->item(0)->data(Qt::UserRole).toString()=="second value" && fields->item(0)->text()=="Second \"caption\"");
        assert(fields->item(0)->data(Qt::UserRole+2).toJsonObject().isEmpty());
        // The id column is now available in both sources, so undo retains
        // that selection. Check the restored geometry on its actual field.
        assert(fields->currentItem() && fields->currentItem()->data(Qt::UserRole).toString()=="id");
        fields->setCurrentRow(0);
        assert(dialog->findChild<QSpinBox*>("native-form-field-left")->value()==2400 && code->toPlainText()==module && redo->isEnabled());
        redo->click();assert(dialog->isWindowModified() && caption->text()=="Unsaved designer caption" && fields->count()==1);
        assert(fields->item(0)->data(Qt::UserRole+2).toJsonObject().value("OnClick").toString()=="[Event Procedure]");
        assert(dialog->findChild<QSpinBox*>("native-form-field-left")->value()==2700 && code->toPlainText()!=module);
        assert(sql.exec("SELECT definition FROM main._la_objects WHERE kind='form' AND name='Owned Native Form'") && sql.next());
        assert(QJsonDocument::fromJson(sql.value(0).toByteArray()).object().value("caption").toString()=="Owned form caption");sql.finish();
        undo->click();assert(!dialog->isWindowModified() && code->toPlainText()==module);
        dialog->findChild<QPushButton*>("native-form-save")->click();
    });
    create->trigger(); QApplication::processEvents();
    assert(sql.exec("SELECT definition FROM _la_objects WHERE kind='form' AND name='Owned Native Form'") && sql.next());
    const auto saved=QJsonDocument::fromJson(sql.value(0).toByteArray()).object(); sql.finish();
    assert(saved.value("fields").toArray().first().toString()=="second value" && saved.value("vba").toString()==module);
    assert(saved.value("field_layout").toObject().value("second value").toObject().value("width").toInt()==2400);
    auto child=saved; child.insert("vba",""); child.insert("caption","Owned child caption");
    sql.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('form','Owned Child',?)");
    sql.addBindValue(QString::fromUtf8(QJsonDocument(child).toJson(QJsonDocument::Compact))); assert(sql.exec()); sql.finish();
    auto* explorer=window.findChild<QTreeWidget*>(); assert(explorer);
    for(auto* action:toolbar->actions()) if(action->text()=="Aktualisieren") action->trigger();
    QTreeWidgetItem* selected=nullptr;
    for(QTreeWidgetItemIterator item(explorer);*item;++item)
        if((*item)->data(0,Qt::UserRole).toString()=="form" && (*item)->text(0)=="Owned Native Form") selected=*item;
    assert(selected); explorer->setCurrentItem(selected);
    const auto open=[&] { assert(QMetaObject::invokeMethod(explorer,"itemDoubleClicked",Qt::DirectConnection,Q_ARG(QTreeWidgetItem*,selected),Q_ARG(int,0))); QApplication::processEvents(); };
    const auto locate=[&](const QString& name) {
        QPointer<AccessFormPreview> result;
        for(const auto& document:AccessFormPreview::projectDocuments(db)) if(document && document->documentName()==name) result=document;
        return result;
    };
    assert(sql.exec("CREATE TEMP TABLE _la_objects(kind TEXT,name TEXT,definition TEXT)"));
    assert(sql.exec("INSERT INTO temp._la_objects VALUES('form','Owned Native Form','{}')"));
    open(); auto form=locate("Owned Native Form"); assert(form && form->hasDataSource() && form->windowTitle().contains("Owned form caption"));
    assert(sql.exec("DROP TABLE temp._la_objects"));
    auto* first=form->findChild<QLineEdit*>("access-control-first"); auto* second=form->findChild<QLineEdit*>("access-control-second value");
    assert(first && second && second->y()<first->y() && second->x()>first->x() && second->width()<first->width() && first->text()=="before");
    bool caption=false; for(auto* label:form->findChildren<QLabel*>()) if(label->text()=="Second \"caption\"") caption=true;
    assert(caption && AccessFormPreview::projectObjectLoaded(db,linaccess::AccessDocumentKind::Form,"Owned Native Form"));
    auto formObject=makePreviewFormObject(*form);
    const auto loadResult=form->eventResult("OnLoad");
    if(loadResult && loadResult->status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Typed Access load error="<<loadResult->errorNumber<<" line="<<loadResult->line<<" explanation="<<loadResult->explanation<<"\n";
    assert(loadResult && loadResult->status==linaccess::VbaExecutionStatus::Completed);
    assert(first->property("la_access_tag").toString()=="typed-control");
    std::vector<linaccess::VbaValue> typedArguments;
    assert(form->executeProcedure("EditTypedField",typedArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(first->text()=="typed edit" && form->hasUnsavedChanges());
    assert(sql.exec("SELECT first FROM native_designed_records WHERE id=1") && sql.next() && sql.value(0).toString()=="before"); sql.finish();
    (void)formObject->member("Undo",{}); assert(first->text()=="before" && !form->hasUnsavedChanges());
    QApplication::setActiveWindow(form); first->setFocus();
    QTest::mouseClick(first,Qt::LeftButton,Qt::ShiftModifier|Qt::ControlModifier,QPoint(3,4));
    assert(formObject->member("Tag",{}).asText()=="1:3:45:60|up|click" && !formObject->member("Dirty",{}).boolean && first->cursorPosition()==0);
    formObject->assign("Tag",linaccess::VbaValue::string("right-click"));
    QTest::mouseClick(first,Qt::RightButton);
    assert(formObject->member("Tag",{}).asText()=="right-click");
    QTest::mouseDClick(first,Qt::LeftButton);
    assert(formObject->member("Tag",{}).asText()=="text-double");
    first->setFocus(); first->selectAll(); QTest::keyClicks(first,"native save");
    auto* save=form->findChild<QPushButton*>("access-control-btnSpeichern"); auto* action=form->findChild<QPushButton*>("access-control-btnAktion"); assert(save && action);
    QTest::mouseClick(save,Qt::LeftButton); QApplication::processEvents();
    assert(sql.exec("SELECT first FROM native_designed_records WHERE id=1") && sql.next() && sql.value(0).toString()=="native save|up"); sql.finish();
    QTest::mouseClick(action,Qt::LeftButton); QTest::mouseClick(action,Qt::LeftButton); QApplication::processEvents();
    assert(sql.exec("SELECT \"second value\" FROM native_designed_records WHERE id=1") && sql.next() && sql.value(0).toString()=="3"); sql.finish();
    std::vector<linaccess::VbaValue> arguments;
    assert(form->executeProcedure("OpenOwnedChild",arguments).status==linaccess::VbaExecutionStatus::Completed); disposeStoredFormEvents();
    auto ownedChild=locate("Owned Child"); assert(ownedChild && ownedChild->isVisible() && !AccessFormPreview::projectObjectLoaded(db,linaccess::AccessDocumentKind::Form,"Owned Native Form"));
    assert(ownedChild->close()); disposeStoredFormEvents();
    {
        const QByteArray layout="Begin Form\nBegin Section\nBegin Subform\nName =\"child\"\nSourceObject =\"Form.Owned Child\"\nWidth =6000\nHeight =3000\nEnd\nEnd\nEnd\n";
        AccessFormPreview parent("Owned Parent",layout,{},db,&window);
        AccessFormPreview* embedded=nullptr;
        for(auto* dialog:parent.findChildren<QDialog*>()) if(auto* document=dynamic_cast<AccessFormPreview*>(dialog)) embedded=document;
        assert(embedded && embedded->documentName()=="Owned Child" && !embedded->isWindow() && embedded->hasDataSource());
        auto childObject=makePreviewFormObject(*embedded);
        childObject->assign("first",linaccess::VbaValue::string("embedded save"));
        assert(childObject->member("Dirty",{}).boolean);
        childObject->assign("Dirty",linaccess::VbaValue::logical(false));
        assert(sql.exec("SELECT first FROM native_designed_records WHERE id=1") && sql.next() && sql.value(0).toString()=="embedded save"); sql.finish();
        assert(AccessFormPreview::projectObjectLoaded(db,linaccess::AccessDocumentKind::Form,"Owned Child"));
        assert(parent.close() && !AccessFormPreview::projectObjectLoaded(db,linaccess::AccessDocumentKind::Form,"Owned Child"));
    }
    open(); form=locate("Owned Native Form"); assert(form);
    auto* edit=window.findChild<QAction*>("native-form-edit"); assert(edit);
    auto* viewMenu=window.findChild<QMenu*>("native-view-menu");assert(viewMenu&&QMetaObject::invokeMethod(viewMenu,"aboutToShow",Qt::DirectConnection)&&edit->isEnabled());
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->objectName()=="native-form-designer");
        assert(!AccessFormPreview::projectObjectLoaded(db,linaccess::AccessDocumentKind::Form,"Owned Native Form"));
        const auto* fields=dialog->findChild<QListWidget*>("native-form-fields");
        assert(fields->item(0)->data(Qt::UserRole).toString()=="second value" && fields->item(0)->text()=="Second \"caption\"");
        dialog->findChild<QListWidget*>("native-form-fields")->setCurrentRow(0);
        assert(dialog->findChild<QSpinBox*>("native-form-field-left")->value()==2400);
        assert(dialog->findChild<QSpinBox*>("native-form-field-width")->value()==2400);
        assert(dialog->findChild<QPlainTextEdit*>("native-form-vba")->toPlainText()==module);
        dialog->reject();
    });
    edit->trigger(); disposeStoredFormEvents();
    const QString totalsSql="SELECT COUNT(*) AS total FROM [Owned Form ZBase]";
    sql.prepare("INSERT INTO main._la_objects(kind,name,definition) VALUES('query','Owned Form ZBase',?)");
    sql.addBindValue(QString::fromUtf8(QJsonDocument(QJsonObject{{"sql","SELECT id FROM native_designed_records"}}).toJson(QJsonDocument::Compact)));
    assert(sql.exec()); sql.finish();
    sql.prepare("INSERT INTO main._la_objects(kind,name,definition) VALUES('query','Owned Form Totals',?)");
    sql.addBindValue(QString::fromUtf8(QJsonDocument(QJsonObject{{"sql",totalsSql}}).toJson(QJsonDocument::Compact)));
    assert(sql.exec()); sql.finish();
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog);
        dialog->findChild<QLineEdit*>("native-form-name")->setText("Owned Query Form");
        auto* source=dialog->findChild<QComboBox*>("native-form-source"); assert(source->isEditable());
        source->setCurrentText("SELECT 42 AS probe");
        auto* fields=dialog->findChild<QListWidget*>("native-form-fields");
        assert(fields->count()==1 && fields->item(0)->data(Qt::UserRole).toString()=="probe");
        source->setCurrentText("Owned Form Totals");
        assert(fields->count()==1 && fields->item(0)->data(Qt::UserRole).toString()=="total");
        dialog->findChild<QPushButton*>("native-form-save")->click();
    });
    create->trigger(); QApplication::processEvents();
    selected=nullptr;
    for(QTreeWidgetItemIterator item(explorer);*item;++item)
        if((*item)->data(0,Qt::UserRole).toString()=="form" && (*item)->text(0)=="Owned Query Form") selected=*item;
    assert(selected); explorer->setCurrentItem(selected); open();
    auto queryForm=locate("Owned Query Form"); assert(queryForm && queryForm->hasDataSource());
    auto* total=queryForm->findChild<QLineEdit*>("access-control-total"); assert(total && total->isReadOnly());
    assert(sql.exec(totalsSql) && sql.next()); const int beforeCount=sql.value(0).toInt(); sql.finish();
    assert(total->text().toInt()==beforeCount);
    assert(!makePreviewFormObject(*queryForm)->member("AllowAdditions",{}).boolean);
    assert(!queryForm->findChild<QPushButton*>("access-control-btnNeu"));
    assert(!queryForm->findChild<QPushButton*>("access-control-btnSpeichern"));
    assert(sql.exec("INSERT INTO native_designed_records(first) VALUES('query change')")); sql.finish();
    (void)makePreviewFormObject(*queryForm)->member("Requery",{});
    assert(total->text().toInt()==beforeCount+1);
    assert(makePreviewApplicationObject(*queryForm)->member("Eval",{linaccess::VbaValue::string(R"VBA(DLookup("id","Owned Form ZBase","id=1"))VBA")}).asNumber()==1);
    sql.prepare("UPDATE main._la_objects SET definition=? WHERE kind='query' AND name='Owned Form ZBase'");
    sql.addBindValue(QString::fromUtf8(QJsonDocument(QJsonObject{{"sql","SELECT id FROM native_designed_records WHERE id<0"}}).toJson(QJsonDocument::Compact)));
    assert(sql.exec()); sql.finish();
    (void)makePreviewFormObject(*queryForm)->member("Requery",{});
    assert(total->text()=="0");
    assert(queryForm->close()); disposeStoredFormEvents();
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog);
        assert(dialog->findChild<QComboBox*>("native-form-source")->currentText()=="Owned Form Totals");
        assert(dialog->findChild<QListWidget*>("native-form-fields")->count()==1);
        dialog->reject();
    });
    explorer->setCurrentItem(selected); edit->trigger(); disposeStoredFormEvents();
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->objectName()=="native-query-designer");
        dialog->findChild<QLineEdit*>("native-query-name")->setText("Shortcut Saved Query");
        auto* code=dialog->findChild<QPlainTextEdit*>("native-query-sql"); code->setPlainText("SELECT 42 AS value");
        assert(dialog->isWindowModified());
        QApplication::setActiveWindow(dialog); code->setFocus(); QApplication::processEvents();
        QTest::keyClick(code,Qt::Key_S,Qt::ControlModifier);
        assert(!dialog->isWindowModified());
        assert(dialog->isVisible() && QApplication::activeModalWidget()==dialog);
        assert(sql.exec("SELECT definition FROM main._la_objects WHERE kind='query' AND name='Shortcut Saved Query'") && sql.next());
        auto definition=QJsonDocument::fromJson(sql.value(0).toByteArray()).object(); sql.finish();
        assert(!dialog->isWindowModified() && !dialog->property("la_designer_new").toBool());
        assert(definition.value("sql").toString()=="SELECT 42 AS value"); definition.insert("archive","preserve");
        sql.prepare("UPDATE main._la_objects SET definition=? WHERE kind='query' AND name='Shortcut Saved Query'");
        sql.addBindValue(QString::fromUtf8(QJsonDocument(definition).toJson(QJsonDocument::Compact))); assert(sql.exec()); sql.finish();
        code->setPlainText("SELECT 43 AS value");
        assert(dialog->isWindowModified());
        assert(dialog->findChild<QLabel*>("native-designer-save-status")->text()=="Nicht gespeicherte Änderungen");
        QTest::keyClick(code,Qt::Key_S,Qt::ControlModifier);
        assert(!dialog->isWindowModified());
        assert(dialog->isVisible() && QApplication::activeModalWidget()==dialog);
        assert(sql.exec("SELECT definition FROM main._la_objects WHERE kind='query' AND name='Shortcut Saved Query'") && sql.next());
        definition=QJsonDocument::fromJson(sql.value(0).toByteArray()).object(); sql.finish();
        assert(definition.value("sql").toString()=="SELECT 43 AS value" && definition.value("archive").toString()=="preserve");
        dialog->findChild<QPushButton*>("native-query-run")->click();
        auto* results=dialog->findChild<QTableView*>(); assert(results && results->model()->rowCount()==1 && results->model()->index(0,0).data().toInt()==43);
        dialog->reject();
    });
    QAction* createQuery=nullptr;
    for(auto* candidate:toolbar->actions()) if(candidate->text()=="+ Abfrage") createQuery=candidate;
    assert(createQuery); createQuery->trigger(); disposeStoredFormEvents();
    assert(sql.exec("DELETE FROM main._la_objects WHERE kind='query' AND name='Shortcut Saved Query'")); sql.finish();

    assert(sql.exec("CREATE TABLE free_control_effects(value INTEGER)"));
    const QString freeCode=R"VBA(Sub Form_Load()
Me.Choice.Requery
End Sub
Sub ApplyValue_Click()
CurrentDb.Execute "INSERT INTO free_control_effects(value) VALUES (" & CLng(Me.EntryValue) & ")"
Me.ResultLabel.Caption=CStr(Me.EntryValue)
Me.Listing.Requery
End Sub
)VBA";
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText("Free Controls Form");
        designer->findChild<QLineEdit*>("native-form-caption")->setText("Freies Formular");
        assert(designer->findChild<QComboBox*>("native-form-source")->currentText().isEmpty());
        assert(designer->findChild<QListWidget*>("native-form-fields")->count()==0);
        designer->findChild<QPlainTextEdit*>("native-form-vba")->setPlainText(freeCode);
        QTimer::singleShot(0,&window,[&] {
            auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-form-controls-editor");
            auto* grid=editor->findChild<QTableWidget*>("native-form-controls-grid");auto* add=editor->findChild<QPushButton*>("native-form-controls-add");assert(grid && add);
            const QStringList types{"TextBox","TextBox","Label","CommandButton","CheckBox","ComboBox","ListBox","TextBox","Label"};
            const QStringList names{"EntryValue","ComputedValue","ResultLabel","ApplyValue","EnabledFlag","Choice","Listing","MaskedValue","HiddenLabel"};
            for(int row=0;row<names.size();++row) {add->click();qobject_cast<QComboBox*>(grid->cellWidget(row,0))->setCurrentText(types[row]);grid->item(row,1)->setText(names[row]);}
            grid->item(1,3)->setText("=[EntryValue]*2");grid->item(2,2)->setText("Bereit");grid->item(3,2)->setText("Übernehmen");grid->item(4,2)->setText("Aktiv");
            qobject_cast<QComboBox*>(grid->cellWidget(5,8))->setCurrentText("Value List");grid->item(5,9)->setText("alpha;1;beta;2");
            grid->item(5,11)->setText("2");grid->item(5,12)->setText("2");grid->item(5,13)->setText("1800;0");
            grid->item(6,9)->setText("SELECT value,value*2 AS doubled FROM free_control_effects");grid->item(6,7)->setText("700");
            grid->item(6,11)->setText("2");grid->item(6,12)->setText("2");grid->item(6,13)->setText("0;3cm");
            grid->item(0,14)->setText("3");grid->item(1,15)->setText("0000");grid->item(4,14)->setText("False");
            grid->item(7,14)->setText("\"mask-value\"");grid->item(7,16)->setText("Password");
            grid->item(7,5)->setText("3600");grid->item(8,2)->setText("Hidden metadata label");
            const auto stateRow=[&](int row) {grid->setCurrentCell(row,1);};
            stateRow(0);editor->findChild<QSpinBox*>("native-form-control-tab-index")->setValue(10);
            stateRow(1);editor->findChild<QCheckBox*>("native-form-control-tab-stop")->setChecked(false);
            for(const auto pair:{std::pair{5,11},std::pair{6,12},std::pair{3,13},std::pair{4,14}}) {stateRow(pair.first);editor->findChild<QSpinBox*>("native-form-control-tab-index")->setValue(pair.second);}
            stateRow(7);editor->findChild<QCheckBox*>("native-form-control-locked")->setChecked(true);editor->findChild<QCheckBox*>("native-form-control-tab-stop")->setChecked(false);
            stateRow(8);editor->findChild<QCheckBox*>("native-form-control-visible")->setChecked(false);editor->findChild<QCheckBox*>("native-form-control-enabled")->setChecked(false);
            assert(!editor->findChild<QCheckBox*>("native-form-control-tab-stop")->isEnabled());
            stateRow(0);grid->item(0,7)->setText("420");
            editor->findChild<QLineEdit*>("native-form-control-tag")->setText("entry metadata");
            auto* tipEditor=editor->findChild<QLineEdit*>("native-form-control-tip-text");assert(tipEditor&&tipEditor->isEnabled()&&tipEditor->maxLength()==255);
            tipEditor->setText("Wert eingeben");
            stateRow(3);assert(tipEditor->text().isEmpty());tipEditor->setText("Änderung übernehmen");
            stateRow(0);assert(tipEditor->text()=="Wert eingeben");
            editor->findChild<QComboBox*>("native-form-control-alignment")->setCurrentIndex(2);
            QTimer::singleShot(0,&window,[&] {auto* picker=qobject_cast<QFontDialog*>(QApplication::activeModalWidget());assert(picker);QFont font;bool found=false;for(const auto& family:QFontDatabase::families()) {for(const auto& style:QFontDatabase::styles(family)) if(QFontDatabase::bold(family,style) && QFontDatabase::italic(family,style)) {font=QFontDatabase::font(family,style,12);found=true;break;}if(found) break;}assert(found);font.setUnderline(true);picker->setCurrentFont(font);picker->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();});
            QTest::mouseClick(editor->findChild<QPushButton*>("native-form-control-font"),Qt::LeftButton);assert(grid->currentRow()==0);
            for(const auto& choice:QList<QPair<QString,QColor>>{{"native-form-control-fore-color",QColor(12,34,56)},{"native-form-control-back-color",QColor(230,220,210)}}) {
                const auto wanted=choice.second;QTimer::singleShot(0,&window,[wanted] {auto* picker=qobject_cast<QColorDialog*>(QApplication::activeModalWidget());assert(picker);picker->setCurrentColor(wanted);picker->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();});
                QTest::mouseClick(editor->findChild<QPushButton*>(choice.first),Qt::LeftButton);
                assert(grid->currentRow()==0);
            }
            stateRow(2);editor->findChild<QCheckBox*>("native-form-control-transparent")->setChecked(true);
            editor->findChild<QComboBox*>("native-form-control-alignment")->setCurrentIndex(3);
            stateRow(8);const QString longCaption(33000,'x');grid->item(8,2)->setText(longCaption);grid->setCurrentCell(8,2);grid->scrollToItem(grid->item(8,2));QApplication::setActiveWindow(editor);grid->setFocus();grid->editItem(grid->item(8,2));QApplication::processEvents();
            auto* propertyEditor=qobject_cast<QLineEdit*>(QApplication::focusWidget());
            if(!propertyEditor || !grid->isAncestorOf(propertyEditor)) {auto* focus=QApplication::focusWidget();std::cerr<<"Property editor focus diagnostic: "<<(focus ? focus->metaObject()->className() : "none")<<" row="<<grid->currentRow()<<" col="<<grid->currentColumn()<<" editors="<<grid->findChildren<QLineEdit*>().size()<<'\n';}
            assert(propertyEditor && grid->isAncestorOf(propertyEditor));
            assert(propertyEditor->maxLength()>=33001 && propertyEditor->text()==longCaption);propertyEditor->setCursorPosition(propertyEditor->text().size());QTest::keyClicks(propertyEditor,"z");
            editor->findChild<QPushButton*>("native-form-control-font")->setFocus();QApplication::processEvents();assert(grid->item(8,2)->text()==longCaption+"z");
            grid->item(1,1)->setText("EntryValue");editor->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
            assert(editor->isVisible() && editor->findChild<QLabel*>("native-form-controls-status")->text().contains("(5)"));
            grid->item(1,1)->setText("ComputedValue");editor->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
        });
        designer->findChild<QPushButton*>("native-form-controls")->click();
        auto* undo=designer->findChild<QPushButton*>("native-designer-undo");auto* redo=designer->findChild<QPushButton*>("native-designer-redo");assert(undo->isEnabled());undo->click();redo->click();
        designer->findChild<QPushButton*>("native-form-save")->click();
    });
    create->trigger();disposeStoredFormEvents();
    assert(sql.exec("SELECT definition FROM main._la_objects WHERE kind='form' AND name='Free Controls Form'") && sql.next());
    const auto freeDefinition=QJsonDocument::fromJson(sql.value(0).toByteArray()).object();sql.finish();
    assert(freeDefinition.value("table").toString().isEmpty() && freeDefinition.value("fields").toArray().isEmpty() && freeDefinition.value("controls").toArray().size()==9);
    assert(freeDefinition.value("controls").toArray()[0].toObject().value("control_tip_text").toString()=="Wert eingeben");
    assert(freeDefinition.value("controls").toArray()[3].toObject().value("control_tip_text").toString()=="Änderung übernehmen");
    selected=nullptr;for(QTreeWidgetItemIterator item(explorer);*item;++item) if((*item)->data(0,Qt::UserRole).toString()=="form" && (*item)->text(0)=="Free Controls Form") selected=*item;
    assert(selected);explorer->setCurrentItem(selected);open();auto freeForm=locate("Free Controls Form");assert(freeForm && !freeForm->hasDataSource());
    auto freeObject=makePreviewFormObject(*freeForm);
    auto* entry=freeForm->findChild<QLineEdit*>("access-control-EntryValue");auto* computed=freeForm->findChild<QLineEdit*>("access-control-ComputedValue");
    auto* button=freeForm->findChild<QPushButton*>("access-control-ApplyValue");auto* check=freeForm->findChild<QCheckBox*>("access-control-EnabledFlag");auto* choice=freeForm->findChild<QComboBox*>("access-control-Choice");
    assert(entry && computed && button && check && choice && !entry->isReadOnly() && computed->isReadOnly() && choice->count()==2);
    if(entry->font().pointSize()!=12 || entry->font().weight()!=QFont::Bold || !entry->font().italic() || !entry->font().underline()) {
        const auto metadata=freeDefinition.value("controls").toArray().first().toObject().value("font").toObject();
        std::cerr<<"Authored font diagnostic: widget="<<entry->font().pointSize()<<','<<entry->font().weight()<<','<<entry->font().italic()<<','<<entry->font().underline()<<" stored="<<metadata.value("size").toInt()<<','<<metadata.value("weight").toInt()<<','<<metadata.value("italic").toBool()<<','<<metadata.value("underline").toBool()<<'\n';
    }
    assert(entry->alignment()&Qt::AlignHCenter);
    assert(freeObject->member("Controls",{linaccess::VbaValue::string("EntryValue")}).object->member("Tag",{}).asText()=="entry metadata");
    assert(freeObject->member("Controls",{linaccess::VbaValue::string("EntryValue")}).object->member("ControlTipText",{}).asText()=="Wert eingeben"&&entry->toolTip()=="Wert eingeben");
    assert(freeObject->member("Controls",{linaccess::VbaValue::string("ApplyValue")}).object->member("ControlTipText",{}).asText()=="Änderung übernehmen"&&button->toolTip()=="Änderung übernehmen");
    assert(entry->font().pointSize()==12 && entry->font().weight()==QFont::Bold && entry->font().italic() && entry->font().underline());
    assert(QFontInfo(entry->font()).weight()>=QFont::Bold && QFontInfo(entry->font()).italic());
    if(entry->palette().color(QPalette::Active,QPalette::Text)!=QColor(12,34,56) || entry->palette().color(QPalette::Active,QPalette::Base)!=QColor(230,220,210)) {
        const auto metadata=freeDefinition.value("controls").toArray().first().toObject();
        std::cerr<<"Authored colors diagnostic: text="<<entry->palette().color(QPalette::Active,QPalette::Text).name().toStdString()<<" base="<<entry->palette().color(QPalette::Active,QPalette::Base).name().toStdString()<<" stored="<<metadata.value("fore_color").toInt(-1)<<','<<metadata.value("back_color").toInt(-1)<<'\n';
    }
    assert(entry->palette().color(QPalette::Active,QPalette::Text)==QColor(12,34,56) && entry->palette().color(QPalette::Active,QPalette::Base)==QColor(230,220,210));
    auto* resultLabel=freeForm->findChild<QLabel*>("access-control-ResultLabel");assert(resultLabel && !resultLabel->autoFillBackground() && resultLabel->palette().color(QPalette::Active,QPalette::Window).alpha()==0);
    assert(resultLabel->alignment()&Qt::AlignRight);
    auto* masked=freeForm->findChild<QLineEdit*>("access-control-MaskedValue");assert(masked && masked->isReadOnly() && masked->echoMode()==QLineEdit::Password && masked->text()=="mask-value" && masked->displayText()!=masked->text());
    auto* hiddenLabel=freeForm->findChild<QLabel*>("access-control-HiddenLabel");assert(hiddenLabel && hiddenLabel->isHidden() && !hiddenLabel->isEnabled());
    assert(hiddenLabel->text().size()==33001 && hiddenLabel->text().endsWith('z'));
    assert(!(computed->focusPolicy()&Qt::TabFocus) && !(masked->focusPolicy()&Qt::TabFocus));
    assert(freeObject->item("MaskedValue").asText()=="mask-value" && entry->text()=="3" && computed->text()=="0006");
    assert(!check->isChecked() && freeObject->item("EnabledFlag").kind==linaccess::VbaValue::Kind::Boolean);
    assert(sql.exec("SELECT COUNT(*) FROM free_control_effects") && sql.next() && sql.value(0).toInt()==0);sql.finish();
    QApplication::setActiveWindow(freeForm);entry->setFocus();entry->selectAll();QTest::keyClicks(entry,"17");entry->clearFocus();QApplication::processEvents();
    assert(computed->text()=="0034" && freeObject->item("ComputedValue").asNumber()==34);
    entry->setFocus();QTest::keyClick(entry,Qt::Key_Tab);auto* focused=QApplication::focusWidget();assert(focused==choice || (focused && choice->isAncestorOf(focused)));QStyleOptionButton checkboxStyle;checkboxStyle.initFrom(check);const auto indicator=check->style()->subElementRect(QStyle::SE_CheckBoxIndicator,&checkboxStyle,check);QTest::mouseClick(check,Qt::LeftButton,Qt::NoModifier,indicator.center());assert(check->isChecked() && freeObject->item("EnabledFlag").truthy());choice->setCurrentIndex(1);assert(choice->currentText()=="beta" && freeObject->item("Choice").asText()=="2");
    auto* choiceView=qobject_cast<QTreeView*>(choice->view());assert(choiceView && choiceView->isColumnHidden(1));
    QTest::mouseClick(button,Qt::LeftButton);QApplication::processEvents();
    const auto clicked=freeForm->eventResult("control:ApplyValue:Click");assert(clicked && clicked->status==linaccess::VbaExecutionStatus::Completed);
    assert(freeForm->findChild<QLabel*>("access-control-ResultLabel")->text()=="17");
    assert(freeObject->member("Controls",{linaccess::VbaValue::string("Listing")}).object->member("ListCount",{}).asNumber()==1);
    auto* listing=freeForm->findChild<QTreeView*>("access-control-Listing");assert(listing && listing->model()->columnCount()==2 && listing->isColumnHidden(0));
    QTest::mouseClick(listing->viewport(),Qt::LeftButton,Qt::NoModifier,listing->visualRect(listing->model()->index(0,1)).center());
    assert(freeObject->item("Listing").asNumber()==34);
    assert(sql.exec("SELECT COUNT(*),MIN(value),MAX(value) FROM free_control_effects") && sql.next() && sql.value(0).toInt()==1 && sql.value(1).toInt()==17 && sql.value(2).toInt()==17);sql.finish();
    assert(freeForm->close());disposeStoredFormEvents();
    // Author actual bound list controls and their policies with the real
    // native designer, save/reopen, then select and persist physical keys.
    assert(sql.exec("CREATE TABLE native_lookup_choices(id INTEGER PRIMARY KEY,label TEXT)"));
    assert(sql.exec("INSERT INTO native_lookup_choices VALUES(1,'first'),(2,'second')"));
    assert(sql.exec("CREATE TABLE native_lookup_records(id INTEGER PRIMARY KEY,choice INTEGER,category TEXT)"));
    assert(sql.exec("INSERT INTO native_lookup_records VALUES(1,1,'A')"));sql.finish();
    assert(sql.exec("CREATE TABLE native_lookup_callback_audit(n INTEGER)"));sql.finish();
    const QString callbackCode=R"VBA(Public Function AuthoredChoices(fld As Control, id As Variant, row As Variant, col As Variant, code As Variant) As Variant
Select Case code
Case acLBInitialize
    AuthoredChoices=True
Case acLBOpen
    AuthoredChoices=1
Case acLBGetRowCount
    AuthoredChoices=2
Case acLBGetColumnCount
    AuthoredChoices=1
Case acLBGetColumnWidth, acLBGetFormat
    AuthoredChoices=-1
Case acLBGetValue
    If row=0 Then AuthoredChoices="A" Else AuthoredChoices="B"
Case acLBEnd
    CurrentDb.Execute "INSERT INTO native_lookup_callback_audit VALUES(1)"
End Select
End Function
)VBA";
    sql.prepare("INSERT INTO main._la_objects(kind,name,definition) VALUES('module','AuthoredChoiceSource',?)");sql.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"vba",callbackCode}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();

    QTimer::singleShot(0,&window,[&]{
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText("Native Lookup Form");
        designer->findChild<QComboBox*>("native-form-source")->setCurrentText("native_lookup_records");
        designer->findChild<QPlainTextEdit*>("native-form-vba")->setPlainText(R"VBA(Private Sub ChosenKey_NotInList(NewData As String, Response As Integer)
If NewData = "third" Then
CurrentDb.Execute "INSERT INTO native_lookup_choices VALUES(3,'third')"
Response=acDataErrAdded
End If
End Sub
)VBA");
        auto* fields=designer->findChild<QListWidget*>("native-form-fields");assert(fields&&fields->count()==3);
        for(int i=0;i<fields->count();++i)fields->item(i)->setCheckState(Qt::Unchecked);
        QTimer::singleShot(0,&window,[&]{
            auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-form-controls-editor");
            auto* grid=editor->findChild<QTableWidget*>("native-form-controls-grid");auto* add=editor->findChild<QPushButton*>("native-form-controls-add");auto* properties=editor->findChild<QPushButton*>("native-form-list-options");assert(grid&&add&&properties);
            for(const auto* type:{"ComboBox","ListBox","ListBox","ComboBox"}){add->click();qobject_cast<QComboBox*>(grid->cellWidget(grid->rowCount()-1,0))->setCurrentText(type);}
            grid->item(0,1)->setText("ChosenKey");grid->item(0,3)->setText("choice");grid->item(0,4)->setText("240");grid->item(0,5)->setText("240");grid->item(0,6)->setText("3000");
            qobject_cast<QComboBox*>(grid->cellWidget(0,8))->setCurrentText("Table/Query");grid->item(0,9)->setText("SELECT id,label FROM native_lookup_choices ORDER BY id");grid->item(0,11)->setText("2");grid->item(0,12)->setText("1");grid->item(0,13)->setText("0;1440");
            grid->item(1,1)->setText("ChosenCategory");grid->item(1,3)->setText("category");grid->item(1,4)->setText("240");grid->item(1,5)->setText("780");grid->item(1,6)->setText("3000");grid->item(1,7)->setText("1500");
            qobject_cast<QComboBox*>(grid->cellWidget(1,8))->setCurrentText("Value List");grid->item(1,9)->setText("Category;A;B");grid->item(1,11)->setText("1");grid->item(1,12)->setText("1");
            grid->item(2,1)->setText("MultiPick");grid->item(2,4)->setText("3600");grid->item(2,5)->setText("240");grid->item(2,6)->setText("2500");grid->item(2,7)->setText("1500");
            qobject_cast<QComboBox*>(grid->cellWidget(2,8))->setCurrentText("Value List");grid->item(2,9)->setText("Options;x;y;z");
            grid->item(3,1)->setText("CallbackPick");grid->item(3,4)->setText("3600");grid->item(3,5)->setText("1900");grid->item(3,6)->setText("2500");
            auto* sourceType=qobject_cast<QComboBox*>(grid->cellWidget(3,8));assert(sourceType->isEditable());sourceType->setCurrentText("AuthoredChoices");grid->item(3,9)->setText("");
            grid->setCurrentCell(0,1);
            QTimer::singleShot(0,&window,[]{
                auto* settings=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(settings&&settings->objectName()=="native-form-list-options-dialog");
                settings->findChild<QCheckBox*>("native-form-list-headings")->setChecked(true);settings->findChild<QCheckBox*>("native-form-list-limit")->setChecked(true);
                settings->findChild<QSpinBox*>("native-form-list-rows")->setValue(3);settings->findChild<QSpinBox*>("native-form-list-width")->setValue(4500);
                settings->findChild<QDialogButtonBox*>("native-form-list-options-buttons")->button(QDialogButtonBox::Ok)->click();
            });properties->click();
            const auto priorPolicy=grid->item(0,1)->data(Qt::UserRole+3).toJsonObject();
            if(priorPolicy.value("list_rows").toInt()!=3)std::cerr<<"List options stored diagnostic: row="<<grid->currentRow()<<" policy="<<QJsonDocument(priorPolicy).toJson(QJsonDocument::Compact).toStdString()<<"\n";
            assert(priorPolicy.value("list_rows").toInt()==3);
            grid->setCurrentCell(0,1);
            QTimer::singleShot(0,&window,[]{auto* settings=qobject_cast<QDialog*>(QApplication::activeModalWidget());auto* rows=settings?settings->findChild<QSpinBox*>("native-form-list-rows"):nullptr;if(!rows||rows->value()!=3)std::cerr<<"List options reopen diagnostic: "<<(settings?settings->objectName().toStdString():"none")<<" value="<<(rows?rows->value():-1)<<"\n";assert(rows&&rows->value()==3);rows->setValue(9);settings->reject();});properties->click();
            grid->setCurrentCell(1,1);
            QTimer::singleShot(0,&window,[]{
                auto* settings=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(settings&&settings->objectName()=="native-form-list-options-dialog");
                settings->findChild<QCheckBox*>("native-form-list-headings")->setChecked(true);settings->findChild<QComboBox*>("native-form-list-multi")->setCurrentIndex(0);
                settings->findChild<QDialogButtonBox*>("native-form-list-options-buttons")->button(QDialogButtonBox::Ok)->click();
            });properties->click();
            grid->setCurrentCell(2,1);
            QTimer::singleShot(0,&window,[]{
                auto* settings=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(settings&&settings->objectName()=="native-form-list-options-dialog");
                settings->findChild<QCheckBox*>("native-form-list-headings")->setChecked(true);settings->findChild<QComboBox*>("native-form-list-multi")->setCurrentIndex(2);
                settings->findChild<QDialogButtonBox*>("native-form-list-options-buttons")->button(QDialogButtonBox::Ok)->click();
            });properties->click();
            editor->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
            assert(!editor->isVisible());
        });
        designer->findChild<QPushButton*>("native-form-controls")->click();
        designer->findChild<QPushButton*>("native-form-save")->click();
    });
    create->trigger();disposeStoredFormEvents();
    assert(sql.exec("SELECT definition FROM main._la_objects WHERE kind='form' AND name='Native Lookup Form'")&&sql.next());
    const auto lookup=QJsonDocument::fromJson(sql.value(0).toByteArray()).object();sql.finish();const auto controls=lookup.value("controls").toArray();
    assert(controls.size()==4&&controls[3].toObject().value("row_source_type").toString()=="AuthoredChoices"&&controls[2].toObject().value("multi_select").toInt()==2&&controls[0].toObject().value("list_rows").toInt()==3&&controls[0].toObject().value("list_width_twips").toInt()==4500&&controls[0].toObject().value("limit_to_list").toBool()&&controls[1].toObject().value("column_heads").toBool());
    QJsonObject callbackOnly{{"controls",QJsonArray{controls[3]}}};
    assert(linaccess::nativeFormHasAuthoredActions(callbackOnly));callbackOnly.insert("vba","Private Sub Form_Current()\nEnd Sub");
    assert(!linaccess::nativeFormLinkedCurrentOnly(callbackOnly));

    selected=nullptr;for(QTreeWidgetItemIterator item(explorer);*item;++item)if((*item)->data(0,Qt::UserRole).toString()=="form"&&(*item)->text(0)=="Native Lookup Form")selected=*item;
    assert(selected);explorer->setCurrentItem(selected);open();auto lookupForm=locate("Native Lookup Form");assert(lookupForm&&lookupForm->hasDataSource());
    auto lookupRoot=makePreviewFormObject(*lookupForm),lookupCombo=lookupRoot->objectMember("ChosenKey",{}).object,lookupList=lookupRoot->objectMember("ChosenCategory",{}).object;
    assert(lookupCombo->member("ListRows",{}).asNumber()==3&&lookupCombo->member("ListWidth",{}).asText()=="4500"&&lookupCombo->member("LimitToList",{}).truthy());
    assert(lookupList->member("ColumnHeads",{}).truthy()&&lookupList->member("ListCount",{}).asNumber()==3);
    auto callback=lookupRoot->objectMember("CallbackPick",{}).object;assert(callback->member("ListCount",{}).asNumber()==2&&callback->member("ItemData",{linaccess::VbaValue::integer(0)}).asText()=="A");

    auto* lookupWidget=lookupForm->findChild<QComboBox*>("access-control-ChosenKey");auto* categoryWidget=lookupForm->findChild<QTreeView*>("access-control-ChosenCategory");assert(lookupWidget&&categoryWidget);
    QApplication::setActiveWindow(lookupForm);QApplication::processEvents();lookupCombo->member("Dropdown",{});QApplication::processEvents();
    auto* popup=qobject_cast<QTreeView*>(lookupWidget->view());assert(popup&&popup->isVisible());QTest::qWait(QApplication::doubleClickInterval()+20);
    QTest::mouseClick(popup->viewport(),Qt::LeftButton,Qt::NoModifier,popup->visualRect(popup->model()->index(1,1)).center());QApplication::processEvents();
    assert(lookupCombo->member("Value",{}).asNumber()==2);
    QTest::mouseClick(categoryWidget->viewport(),Qt::LeftButton,Qt::NoModifier,categoryWidget->visualRect(categoryWidget->model()->index(1,0)).center());QApplication::processEvents();
    assert(lookupList->member("Value",{}).asText()=="B");
    lookupRoot->assign("Dirty",linaccess::VbaValue::logical(false));
    assert(sql.exec("SELECT choice,category FROM native_lookup_records")&&sql.next()&&sql.value(0).toInt()==2&&sql.value(1).toString()=="B");sql.finish();
    auto multi=lookupRoot->objectMember("MultiPick",{}).object;auto* multiWidget=lookupForm->findChild<QTreeView*>("access-control-MultiPick");assert(multiWidget&&multi->member("MultiSelect",{}).asNumber()==2&&multi->member("ListCount",{}).asNumber()==4);
    QTest::mouseClick(multiWidget->viewport(),Qt::LeftButton,Qt::NoModifier,multiWidget->visualRect(multiWidget->model()->index(0,0)).center());
    QTest::mouseClick(multiWidget->viewport(),Qt::LeftButton,Qt::ControlModifier,multiWidget->visualRect(multiWidget->model()->index(2,0)).center());
    assert(multi->member("ItemsSelected",{}).object->member("Count",{}).asNumber()==2&&multi->member("Value",{}).kind==linaccess::VbaValue::Kind::Null&&!lookupForm->hasUnsavedChanges());
    // The native authored procedure is emitted as OnNotInList and adds
    // the real lookup key before the bound record changes.
    lookupWidget->lineEdit()->setFocus();lookupWidget->lineEdit()->selectAll();QTest::keyClicks(lookupWidget->lineEdit(),"third");
    lookupRoot->assign("Dirty",linaccess::VbaValue::logical(false));
    const auto added=lookupForm->eventResult("control:ChosenKey:NotInList");assert(added&&added->status==linaccess::VbaExecutionStatus::Completed);
    assert(sql.exec("SELECT choice,category FROM native_lookup_records")&&sql.next()&&sql.value(0).toInt()==3&&sql.value(1).toString()=="B");sql.finish();
    assert(sql.exec("SELECT count(*) FROM native_lookup_choices WHERE id=3 AND label='third'")&&sql.next()&&sql.value(0).toInt()==1);sql.finish();
    assert(lookupForm->close());disposeStoredFormEvents();
    assert(sql.exec("SELECT count(*) FROM native_lookup_callback_audit")&&sql.next()&&sql.value(0).toInt()==1);sql.finish();
    open();lookupForm=locate("Native Lookup Form");assert(lookupForm);lookupRoot=makePreviewFormObject(*lookupForm);
    assert(lookupRoot->item("ChosenKey").asNumber()==3&&lookupRoot->item("ChosenCategory").asText()=="B");
    callback=lookupRoot->objectMember("CallbackPick",{}).object;assert(callback->member("ListCount",{}).asNumber()==2&&callback->member("ItemData",{linaccess::VbaValue::integer(1)}).asText()=="B");
    assert(lookupForm->close());disposeStoredFormEvents();
    assert(sql.exec("SELECT count(*) FROM native_lookup_callback_audit")&&sql.next()&&sql.value(0).toInt()==2);sql.finish();
    assert(sql.exec("DELETE FROM main._la_objects WHERE kind='module' AND name='AuthoredChoiceSource'"));sql.finish();
    const auto blank=linaccess::nativeStoredForm("Blank",QJsonObject{{"table",""},{"fields",QJsonArray{}}},db);
    assert(linaccess::parseAccessFormLayout(QString::fromUtf8(blank.layout)).controls.isEmpty());
}

