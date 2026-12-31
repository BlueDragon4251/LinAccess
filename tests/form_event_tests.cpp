#include "access_form_preview.hpp"
#include "access_form_objects.hpp"
#include "native_stored_form.hpp"
#include "native_stored_report.hpp"
#include "native_schema_editor.hpp"
#include "native_form_controls.hpp"
#include "dao_database.hpp"
#include <QApplication>
#include "vba_source_codec.hpp"
#include "vba_calendar.hpp"
#include <QDir>
#include <QJsonArray>
#include <QJsonObject>
#include <QJsonDocument>
#include <QFile>
#include <QCryptographicHash>
#include <QDateTime>
#include <QLocale>
#include <QRegularExpression>

#include <QComboBox>
#include <QCheckBox>
#include <QLineEdit>
#include <QDialog>
#include <QDialogButtonBox>
#include <QTableWidget>
#include <QPlainTextEdit>
#include <QLabel>
#include <QColor>
#include <QPalette>
#include <QImage>
#include <QFontMetricsF>
#include <QAbstractItemView>
#include <QRadioButton>
#include <QPushButton>
#include <QSqlQuery>
#include <QTest>
#include <QMouseEvent>
#include <QStyle>
#include <QStyleOptionButton>
#include <QTemporaryDir>
#include <QProcess>
#include <QStandardPaths>
#include <QMessageBox>
#include <QTimer>
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>
#include <algorithm>
#include <iostream>

void testInsertionEvents();
void testChangeEvents();
void testTimerEvents();
void testTextBuffering();
void testControlUndo();
void testFormUndoEvent();
void testWorkspaceEvents();
void testImportedControlStates();
void testPasswordMask();
void testFormCycle();
void testCycleClose();
void testControlFonts();
void testAllowEdits();
void testDynamicMouseBindings();
void testOptionMemberMouseEvents();
void testCheckboxClose();
void testControlDefaults();
void testCalendarControlDefaults();
void testRegionalDateTextDrafts();
void testRegionalDateMaskForm();
void testEmptyReadOnlyFormExpressions();
void testControlDefaultReferences();
void testControlDefaultInheritance();
void testTextAlignment();
void testForeColor();
void testControlBackgrounds();

void testInheritedTableLookupControls() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","inherited-table-lookup-form");db.setDatabaseName(":memory:");assert(db.open());
    auto dao=makeDaoDatabase(db);const auto run=[&](const char* statement){dao->member("Execute",{VbaValue::string(statement)});};
    run("CREATE TABLE LookupFormOptions (ID LONG NOT NULL CONSTRAINT OptionPK PRIMARY KEY, Label TEXT(20))");
    run("CREATE TABLE LookupFormRows (ID LONG NOT NULL CONSTRAINT RowPK PRIMARY KEY, Choice LONG)");
    run("INSERT INTO LookupFormOptions VALUES (1,'Alpha')");run("INSERT INTO LookupFormOptions VALUES (2,'Beta')");
    run("INSERT INTO LookupFormRows VALUES (1,1)");
    const QJsonObject lookup{{"displaycontrol",111},{"rowsourcetype","Table/Query"},{"rowsource","SELECT ID,Label FROM LookupFormOptions ORDER BY ID"},
                             {"boundcolumn",1},{"columncount",2},{"columnheads",false},{"columnwidths","0;1440"},{"limittolist",true}};
    updateNativeFieldLookup(db,"LookupFormRows","Choice",lookup);
    const QJsonArray fields{"ID","Choice"};
    const QJsonObject old{{"table","LookupFormRows"},{"fields",fields}};
    // Editing an existing form cannot silently replace its TextBox.
    assert(inheritedNativeFormLookups(db,"LookupFormRows",fields,old).isEmpty());
    const auto fresh=inheritedNativeFormLookups(db,"LookupFormRows",fields,{});
    assert(fresh.size()==1&&fresh.value("choice").toObject()==lookup);
    assert(inheritedNativeFormLookups(db,"LookupFormRows",fields,{{"table","LookupFormRows"},{"fields",QJsonArray{"ID"}}})==fresh);
    assert(inheritedNativeFormLookups(db,"LookupFormRows",fields,{},{{"choice",QJsonObject{{"input_mask","Password"}}}}).isEmpty());
    auto definition=old;definition.insert("field_lookups",fresh);
    const QJsonObject textOverride{{"choice","text"}},refreshOverride{{"choice","inherit"}};
    assert(inheritedNativeFormLookups(db,"LookupFormRows",fields,definition,{},textOverride).isEmpty());
    auto textDefinition=definition;textDefinition.remove("field_lookups");
    auto replacement=lookup;replacement.insert("rowsource","SELECT ID,Label FROM LookupFormOptions ORDER BY ID DESC");
    updateNativeFieldLookup(db,"LookupFormRows","Choice",replacement);
    assert(inheritedNativeFormLookups(db,"LookupFormRows",fields,definition)==fresh);
    assert(inheritedNativeFormLookups(db,"LookupFormRows",fields,textDefinition,{},refreshOverride).value("choice").toObject()==replacement);
    const auto refuse=[](const auto& operation,int expected){int error=0;try{operation();}catch(const VbaRuntimeError& e){error=e.number;}assert(error==expected);};
    refuse([&]{(void)inheritedNativeFormLookups(db,"LookupFormRows",fields,textDefinition,{},{{"missing","text"}});},5);
    refuse([&]{(void)inheritedNativeFormLookups(db,"LookupFormRows",fields,textDefinition,{{"choice",QJsonObject{{"input_mask","Password"}}}},refreshOverride);},3251);
    auto stored=nativeStoredForm("LookupFormNative",definition,db);
    const auto parsed=parseAccessFormLayout(QString::fromUtf8(stored.layout));bool found=false;
    for(const auto& item:parsed.controls)if(item.name=="Choice"){
        assert(item.type=="ComboBox"&&item.boundColumn==1&&item.columnCount==2&&item.rowSource==lookup.value("rowsource").toString()&&item.limitToList);found=true;
    }assert(found);
    updateNativeFieldLookup(db,"LookupFormRows","Choice",{});
    assert(inheritedNativeFormLookups(db,"LookupFormRows",fields,definition)==fresh);
    assert(inheritedNativeFormLookups(db,"LookupFormRows",fields,{}).isEmpty());
    refuse([&]{(void)inheritedNativeFormLookups(db,"LookupFormRows",fields,textDefinition,{},refreshOverride);},3251);
    const auto textStored=nativeStoredForm("LookupFormText",textDefinition,db);const auto textLayout=parseAccessFormLayout(QString::fromUtf8(textStored.layout));
    bool plain=false;for(const auto& item:textLayout.controls)if(item.name=="Choice"){assert(item.type=="TextBox");plain=true;}assert(plain);

    stored=nativeStoredForm("LookupFormNative",definition,db);
    AccessFormPreview preview("LookupFormNative",stored.layout,stored.code,db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto* combo=preview.findChild<QComboBox*>("access-control-Choice");auto* save=preview.findChild<QPushButton*>("access-save-record");
    assert(combo&&combo->lineEdit()&&save);
    auto root=makePreviewFormObject(preview);auto choice=root->objectMember("Choice",{}).object;
    assert(choice->member("Value",{}).asNumber()==1&&choice->member("RowSource",{}).asText()==lookup.value("rowsource").toString().toStdString());
    auto* line=combo->lineEdit();line->setFocus();line->selectAll();QTest::keyClicks(line,"B");
    assert(line->text()=="Beta"&&preview.hasUnsavedChanges()&&choice->member("Value",{}).asNumber()==1);
    save->click();assert(!preview.hasUnsavedChanges()&&choice->member("Value",{}).asNumber()==2);
    QSqlQuery q(db);assert(q.exec("SELECT Choice FROM LookupFormRows")&&q.next()&&q.value(0).toInt()==2);q.finish();assert(preview.close());
}

void testUnboundTextLinkedQuery(){using namespace linaccess;auto db=QSqlDatabase::addDatabase("QSQLITE","unbound-text-link-synthetic");db.setDatabaseName(":memory:");assert(db.open());auto dao=makeDaoDatabase(db);const auto run=[&](const char* q){dao->member("Execute",{VbaValue::string(q)});};run("CREATE TABLE LinkMaster (ID LONG NOT NULL CONSTRAINT LinkMasterPK PRIMARY KEY)");run("CREATE TABLE LinkTotals (ID LONG NOT NULL CONSTRAINT LinkTotalsPK PRIMARY KEY, DayLabel TEXT(30), Amount CURRENCY)");run("INSERT INTO LinkTotals VALUES(1,'01.02.2003',CCur('12.3456'))");run("INSERT INTO LinkTotals VALUES(2,'02.02.2003',CCur('23.4567'))");run("INSERT INTO LinkTotals VALUES(3,'X''Y',CCur('34.5678'))");run("INSERT INTO LinkTotals VALUES(4,'x''y',CCur('45.6789'))");QSqlQuery sql(db);assert(sql.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB)"));
const QByteArray child=R"FORM(Begin Form
RecordSource ="SELECT [DayLabel] & '' AS DayKey, Amount FROM LinkTotals ORDER BY ID"
Width =2500
Begin Section
Height =900
Begin TextBox
Name ="DayKey"
ControlSource ="DayKey"
Width =2000
Height =250
End
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
Top =350
Width =2000
Height =250
End
End
End
)FORM";
assert(sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('form','Unbound day child',?)"));sql.addBindValue(child);assert(sql.exec());sql.finish();
const QByteArray parent=R"FORM(Begin Form
RecordSource ="LinkMaster"
Width =5000
Begin Section
Height =2600
Begin TextBox
Name ="DayControl"
Width =2000
Height =300
End
Begin TextBox
Name ="Note"
Top =400
Width =2000
Height =300
End
Begin Subform
Name ="LinkedTotals"
SourceObject ="Form.Unbound day child"
LinkMasterFields ="DayControl"
LinkChildFields ="DayKey"
Top =800
Width =4000
Height =1600
End
End
End
)FORM";
AccessFormPreview form("Unbound master",parent,{},db);form.show();QApplication::setActiveWindow(&form);QApplication::processEvents();auto root=makePreviewFormObject(form);auto master=root->objectMember("DayControl",{}).object;auto linked=root->objectMember("LinkedTotals",{}).object;auto rows=linked->member("Form",{}).object;
const auto check=[&](QString expected,qint64 units){auto recordset=rows->member("Recordset",{}).object;if(expected.isEmpty()){assert(recordset->member("EOF",{}).truthy());return;}assert(!recordset->member("EOF",{}).truthy());assert(recordset->item("DayKey").asText()==expected.toStdString());assert(recordset->item("Amount").kind==VbaValue::Kind::Currency&&recordset->item("Amount").currencyUnits==units);};
assert(form.hasDataSource());check({},0);master->assign("Value",VbaValue::string("01.02.2003"));check("01.02.2003",123456);master->assign("Value",VbaValue::string("X'Y"));check("X'Y",345678);master->assign("Value",VbaValue::string("x'y"));check("x'y",456789);
master->assign("Value",VbaValue{});check({},0);master->assign("Value",VbaValue::string("missing"));check({},0);
// Actual committed user text (not each keystroke) changes the linked rowset.
auto* input=form.findChild<QLineEdit*>("access-control-DayControl");auto* note=form.findChild<QLineEdit*>("access-control-Note");assert(input&&note);input->setFocus();input->selectAll();QTest::keyClicks(input,"02.02.2003");note->setFocus();QApplication::processEvents();check("02.02.2003",234567);
run("UPDATE LinkTotals SET Amount=CCur('99.1234') WHERE ID=2");linked->member("Requery",{});check("02.02.2003",991234);
int error=0;try{rows->member("Recordset",{}).object->member("Edit",{});}catch(const VbaRuntimeError& e){error=e.number;}assert(error==3251||error==3027||error==383);assert(!root->member("Dirty",{}).truthy());assert(sql.exec("SELECT count(*) FROM LinkMaster")&&sql.next()&&sql.value(0).toInt()==0);sql.finish();assert(form.close());}


void testGeneratedDocumentPrecision() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","generated-document-precision");db.setDatabaseName(":memory:");assert(db.open());
    const auto locale=QLocale();QLocale::setDefault(QLocale::c());
    auto dao=makeDaoDatabase(db);const auto run=[&](const char* q){dao->member("Execute",{VbaValue::string(q)});};
    run("CREATE TABLE PrecisionSource (ID LONG NOT NULL CONSTRAINT PrecisionID PRIMARY KEY, Amount DOUBLE, Description TEXT(20))");
    run("INSERT INTO PrecisionSource VALUES(1,12.3456,'first')");run("INSERT INTO PrecisionSource VALUES(2,23.4567,'second')");
    updateNativeFieldProperties(db,"PrecisionSource","Amount",{{"DecimalPlaces",VbaValue::byte(3)},{"Format",VbaValue::string("Fixed")},{"Caption",VbaValue::string("Source amount")}});
    const auto direct=nativeDocumentInheritedDisplay(db,"PrecisionSource");assert(direct.value("amount").decimalPlaces==3&&direct.value("amount").format==QString("Fixed"));
    const auto projected=nativeDocumentInheritedDisplay(db,"SELECT ID, Amount AS DisplayAmount FROM PrecisionSource ORDER BY ID");
    assert(projected.value("displayamount").decimalPlaces==3&&projected.value("displayamount").format==QString("Fixed")&&!projected.value("displayamount").caption);
    assert(!nativeDocumentInheritedDisplay(db,"SELECT Amount+1 AS Amount FROM PrecisionSource").contains("amount"));
    const QJsonObject definition{{"table","PrecisionSource"},{"fields",QJsonArray{"Amount","Description"}},{"field_formats",QJsonObject{{"amount","Fixed"}}},{"field_decimal_places",QJsonObject{{"amount",3}}}};
    const QJsonObject reportDefinition{{"sql","SELECT ID, Amount AS DisplayAmount FROM PrecisionSource ORDER BY ID"},{"field_formats",QJsonObject{{"displayamount","Fixed"}}},{"field_decimal_places",QJsonObject{{"displayamount",3}}}};
    updateNativeFieldProperties(db,"PrecisionSource","Amount",{{"DecimalPlaces",VbaValue::byte(4)}});
    assert(nativeDocumentInheritedPrecision(db,"PrecisionSource").value("amount")==4);
    const auto refuse=[](const auto& operation,int expected){int error=0;try{operation();}catch(const VbaRuntimeError& e){error=e.number;}assert(error==expected);};
    auto invalid=definition;invalid.insert("field_decimal_places",QJsonObject{{"description",2}});refuse([&]{(void)nativeStoredForm("Invalid",invalid,db);},5);
    invalid.insert("field_decimal_places",QJsonObject{{"amount",16}});refuse([&]{(void)nativeStoredForm("Invalid",invalid,db);},5);
    auto missing=definition;missing.remove("field_decimal_places");const auto old=nativeStoredForm("Old",missing,db);auto oldLayout=parseAccessFormLayout(QString::fromUtf8(old.layout));bool oldSeen=false;for(const auto& item:oldLayout.controls)if(item.name=="Amount"){assert(item.decimalPlaces==255);oldSeen=true;}assert(oldSeen);
    const auto authored=nativeStoredForm("Precision snapshot",definition,db);AccessFormPreview form("Precision snapshot",authored.layout,authored.code,db);form.show();QApplication::setActiveWindow(&form);QApplication::processEvents();
    auto* note=form.findChild<QLineEdit*>("access-control-Description");auto* amount=form.findChild<QLineEdit*>("access-control-Amount");assert(note&&amount);note->setFocus();QApplication::processEvents();
    auto control=makePreviewFormObject(form)->objectMember("Amount",{}).object;assert(control->member("DecimalPlaces",{}).asNumber()==3&&control->scalarValue().asNumber()==12.3456&&amount->text()=="12.346");assert(form.close());
    const auto report=nativeStoredReport("Precision report snapshot",reportDefinition,db);AccessFormPreview preview("Precision report snapshot",report.layout,report.code,db,nullptr,false,{},std::nullopt,0,-1,report.recordSource);assert(preview.hasDataSource());
    const auto reportControl=makePreviewFormObject(preview)->objectMember("DisplayAmount",{}).object;assert(reportControl->member("DecimalPlaces",{}).asNumber()==3);
    QTemporaryDir output;assert(output.isValid());const auto pdf=output.filePath("generated-precision.pdf");assert(preview.exportReportPdf(pdf));
    if(const auto reader=QStandardPaths::findExecutable("pdftotext");!reader.isEmpty()){QProcess process;process.start(reader,{"-layout",pdf,"-"});assert(process.waitForFinished(10000)&&process.exitCode()==0);const auto text=process.readAllStandardOutput();assert(text.contains("12.346")&&text.contains("23.457"));}
    assert(preview.close());QLocale::setDefault(locale);
}

void testTextBoxDecimalPlaces() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","textbox-decimal-places");db.setDatabaseName(":memory:");assert(db.open());
    const auto oldLocale=QLocale();QLocale::setDefault(QLocale::c());
    auto dao=makeDaoDatabase(db);const auto run=[&](const char* statement){dao->member("Execute",{VbaValue::string(statement)});};
    run("CREATE TABLE FormPrecision (ID LONG NOT NULL CONSTRAINT PrecisionPK PRIMARY KEY, Amount DOUBLE, Note TEXT(20))");
    run("INSERT INTO FormPrecision VALUES(1,12.3456,'first')");run("INSERT INTO FormPrecision VALUES(2,23.4567,'second')");
    const QByteArray source=R"FORM(Begin Form
RecordSource ="FormPrecision"
Width =5000
Begin TextBox
DecimalPlaces =3
End
Begin Section
Height =1600
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
Format ="Fixed"
Width =2000
Height =300
End
Begin TextBox
Name ="Rounded"
ControlSource ="Amount"
Format ="Fixed"
DecimalPlaces =0
Top =400
Width =2000
Height =300
End
Begin TextBox
Name ="Note"
ControlSource ="Note"
Top =800
Width =2000
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub FindSecond()
Me!Rounded.SetFocus
DoCmd.FindRecord "23",1,False,2,True,-1,True
End Sub
)VBA";
    const auto parsed=parseAccessFormLayout(QString::fromUtf8(source));assert(parsed.controls.size()==3&&parsed.controls[0].decimalPlaces==3&&parsed.controls[1].decimalPlaces==0);
    AccessFormPreview preview("Precision form",source,code,db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);auto amount=root->objectMember("Amount",{}).object;auto rounded=root->objectMember("Rounded",{}).object;
    auto* a=preview.findChild<QLineEdit*>("access-control-Amount");auto* b=preview.findChild<QLineEdit*>("access-control-Rounded");auto* note=preview.findChild<QLineEdit*>("access-control-Note");assert(a&&b&&note);note->setFocus();QApplication::processEvents();
    assert(amount->member("DecimalPlaces",{}).numericType==VbaValue::NumericType::Byte&&amount->member("DecimalPlaces",{}).asNumber()==3);
    assert(rounded->member("DecimalPlaces",{}).asNumber()==0&&a->text()=="12.346"&&b->text()=="12"&&amount->scalarValue().asNumber()==12.3456);
    const auto refuse=[](const auto& operation,int expected){int error=0;try{operation();}catch(const VbaRuntimeError& e){error=e.number;}assert(error==expected);};
    refuse([&]{amount->assign("DecimalPlaces",VbaValue::integer(16));},5);assert(a->text()=="12.346");
    amount->assign("DecimalPlaces",VbaValue::byte(4));assert(a->text()=="12.3456"&&!root->member("Dirty",{}).truthy());
    amount->assign("Format",VbaValue::string("0.00"));assert(a->text()=="12.35"&&amount->member("DecimalPlaces",{}).asNumber()==4);
    amount->assign("Format",VbaValue::string("Fixed"));assert(a->text()=="12.3456");
    a->setFocus();QApplication::processEvents();assert(a->text().toDouble()==12.3456);
    std::vector<VbaValue> args;assert(preview.executeProcedure("FindSecond",args).status==VbaExecutionStatus::Completed&&root->member("CurrentRecord",{}).asNumber()==2);
    note->setFocus();QApplication::processEvents();assert(b->text()=="23"&&a->text()=="23.4567"&&rounded->scalarValue().asNumber()==23.4567);
    QSqlQuery check(db);assert(check.exec("SELECT Amount FROM FormPrecision ORDER BY ID")&&check.next()&&check.value(0).toDouble()==12.3456&&check.next()&&check.value(0).toDouble()==23.4567);check.finish();
    assert(!root->member("Dirty",{}).truthy()&&preview.close());
    const QByteArray reportSource=R"REPORT(Begin Report
Width =5000
RecordSource ="FormPrecision"
Begin Section
Height =900
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
Format ="Fixed"
DecimalPlaces =3
Width =3000
Height =300
End
End
End
)REPORT";
    AccessFormPreview report("Precision report",reportSource,{},db);assert(report.hasDataSource());
    QTemporaryDir output;assert(output.isValid());const auto pdf=output.filePath("precision.pdf");assert(report.exportReportPdf(pdf));
    auto reportModel=makePreviewFormObject(report);assert(reportModel->objectMember("Amount",{}).object->member("DecimalPlaces",{}).asNumber()==3);
    if(const auto reader=QStandardPaths::findExecutable("pdftotext");!reader.isEmpty()) {
        QProcess process;process.start(reader,{"-layout",pdf,"-"});assert(process.waitForFinished(10000)&&process.exitCode()==0);
        const auto text=process.readAllStandardOutput();assert(text.contains("12.346")&&text.contains("23.457")&&!text.contains("12.3456")&&!text.contains("23.4567"));
    }
    assert(report.close());QLocale::setDefault(oldLocale);
}

void testBoundTextDirty() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","bound-text-dirty");
    db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE dirty_rows(id INTEGER PRIMARY KEY, label TEXT)"));
    assert(sql.exec("INSERT INTO dirty_rows VALUES(1,'old')"));
    assert(sql.exec("CREATE TABLE dirty_trace(value TEXT, pending TEXT)"));
    assert(sql.exec("CREATE TABLE change_trace(id INTEGER)"));
    const QByteArray source=R"FORM(Begin Form
RecordSource ="dirty_rows"
Begin Section
Height =2000
Begin TextBox
Name ="label"
ControlSource ="label"
OnDirty ="[Event Procedure]"
OnChange ="[Event Procedure]"
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub label_Dirty(Cancel As Integer)
CurrentDb.Execute "INSERT INTO dirty_trace VALUES ('" & Me.label.Value & "','" & Me.label.Text & "')"
If Me.Tag = "deny" Then Cancel = 1
End Sub
Sub label_Change()
CurrentDb.Execute "INSERT INTO change_trace VALUES (1)"
End Sub
)VBA";
    const auto stored=linaccess::nativeStoredForm("Bound text Dirty",{{"table","dirty_rows"},{"fields",QJsonArray{"id","label"}},{"vba",QString::fromUtf8(code)}},db);
    const auto authored=linaccess::parseAccessFormLayout(QString::fromUtf8(stored.layout));
    bool authorBinding=false;for(const auto& item:authored.controls)if(item.name=="label")authorBinding=item.onDirty=="[Event Procedure]"&&item.onChange=="[Event Procedure]";
    assert(authorBinding);
    AccessFormPreview preview("Bound text Dirty",source,code,db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto label=root->objectMember("label",{}).object;assert(label&&label->member("OnDirty",{}).asText()=="[Event Procedure]");
    auto* line=preview.findChild<QLineEdit*>("access-control-label");auto* save=preview.findChild<QPushButton*>("access-save-record");assert(line&&save);
    const auto scalar=[&](const QString& statement){assert(sql.exec(statement)&&sql.next());const auto value=sql.value(0);sql.finish();return value;};
    label->assign("Value",VbaValue::string("programmatic"));assert(scalar("SELECT count(*) FROM dirty_trace").toInt()==0);
    root->member("Undo",{});assert(line->text()=="old");
    line->setFocus();line->selectAll();QTest::keyClicks(line,"new");
    assert(preview.eventResult("control:label:Dirty")&&preview.eventResult("control:label:Dirty")->status==VbaExecutionStatus::Completed);
    assert(scalar("SELECT count(*) FROM dirty_trace").toInt()==1&&scalar("SELECT value FROM dirty_trace").toString()=="old"&&scalar("SELECT pending FROM dirty_trace").toString()=="n");
    assert(preview.hasUnsavedChanges()&&scalar("SELECT label FROM dirty_rows").toString()=="old");
    save->click();assert(!preview.hasUnsavedChanges()&&scalar("SELECT label FROM dirty_rows").toString()=="new");
    const auto changes=scalar("SELECT count(*) FROM change_trace").toInt();
    line->setFocus();line->selectAll();root->assign("Tag",VbaValue::string("deny"));QTest::keyClicks(line,"x");
    assert(preview.eventResult("control:label:Dirty")->cancelled&&line->text()=="new"&&!preview.hasUnsavedChanges());
    assert(scalar("SELECT count(*) FROM dirty_trace").toInt()==2&&scalar("SELECT label FROM dirty_rows").toString()=="new"&&scalar("SELECT count(*) FROM change_trace").toInt()==changes);
    root->assign("Tag",VbaValue::string("allow"));line->selectAll();QTest::keyClicks(line,"retry");
    assert(scalar("SELECT count(*) FROM dirty_trace").toInt()==3);root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&line->text()=="new");
    label->assign("OnDirty",VbaValue::string(""));line->selectAll();QTest::keyClicks(line,"disabled");assert(scalar("SELECT count(*) FROM dirty_trace").toInt()==3);
    root->member("Undo",{});
    label->assign("OnDirty",VbaValue::string("[Event Procedure]"));
    line->setFocus();QApplication::processEvents();label->assign("Text",VbaValue::string("from VBA Text"));
    assert(preview.eventResult("control:label:Dirty")->status==VbaExecutionStatus::Completed);
    assert(scalar("SELECT count(*) FROM dirty_trace").toInt()==4&&scalar("SELECT value FROM dirty_trace ORDER BY rowid DESC LIMIT 1").toString()=="new"&&scalar("SELECT pending FROM dirty_trace ORDER BY rowid DESC LIMIT 1").toString()=="from VBA Text");
    assert(label->member("Value",{}).asText()=="new"&&label->member("Text",{}).asText()=="from VBA Text");
    root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&line->text()=="new");
    assert(sql.exec("INSERT INTO dirty_rows VALUES(2,'second')"));
    root->member("Requery",{});auto* selector=preview.findChild<QComboBox*>("access-record-selector");assert(selector);selector->setCurrentIndex(2);
    line->setFocus();QApplication::processEvents();assert(line->text()=="second");QTest::keyClick(line,Qt::Key_Apostrophe,Qt::ControlModifier);
    assert(preview.hasUnsavedChanges()&&line->text()=="new"&&label->member("Value",{}).asText()=="second");
    assert(scalar("SELECT count(*) FROM dirty_trace").toInt()==5&&scalar("SELECT value FROM dirty_trace ORDER BY rowid DESC LIMIT 1").toString()=="second"&&scalar("SELECT pending FROM dirty_trace ORDER BY rowid DESC LIMIT 1").toString()=="new");
    root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&line->text()=="second");
    line->setFocus();QApplication::processEvents();
    QTimer::singleShot(0,&preview,[&] {
        auto* zoom=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(zoom&&zoom->objectName()=="native-cell-zoom");
        auto* editor=zoom->findChild<QPlainTextEdit*>("native-cell-zoom-text");assert(editor&&editor->toPlainText()=="second");
        editor->setPlainText("from Zoom");editor->document()->setModified(true);zoom->accept();
    });
    QTest::keyClick(line,Qt::Key_F2,Qt::ShiftModifier);
    const auto zoomDirty=preview.eventResult("control:label:Dirty");assert(zoomDirty&&zoomDirty->status==VbaExecutionStatus::Completed);
    assert(preview.hasUnsavedChanges()&&line->text()=="from Zoom"&&label->member("Value",{}).asText()=="second");
    assert(scalar("SELECT count(*) FROM dirty_trace").toInt()==6&&scalar("SELECT value FROM dirty_trace ORDER BY rowid DESC LIMIT 1").toString()=="second"&&scalar("SELECT pending FROM dirty_trace ORDER BY rowid DESC LIMIT 1").toString()=="from Zoom");
    root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&line->text()=="second"&&preview.close());
}

void testBoundComboTextDirty() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","bound-combo-text-dirty");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE choice_rows(id INTEGER PRIMARY KEY, choice TEXT)"));
    assert(sql.exec("INSERT INTO choice_rows VALUES(1,'old')"));
    assert(sql.exec("CREATE TABLE combo_trace(value TEXT, pending TEXT)"));
    assert(sql.exec("CREATE TABLE combo_changes(id INTEGER)"));
    const QByteArray source=R"FORM(Begin Form
RecordSource ="choice_rows"
Begin Section
Height =2000
Begin ComboBox
Name ="choice"
ControlSource ="choice"
OnDirty ="[Event Procedure]"
OnChange ="[Event Procedure]"
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub choice_Dirty(Cancel As Integer)
CurrentDb.Execute "INSERT INTO combo_trace VALUES ('" & Me.choice.Value & "','" & Me.choice.Text & "')"
If Me.Tag = "deny" Then Cancel = 1
End Sub
Sub choice_Change()
CurrentDb.Execute "INSERT INTO combo_changes VALUES (1)"
End Sub
)VBA";
    const auto stored=linaccess::nativeStoredForm("Bound combo Dirty",{{"table","choice_rows"},{"fields",QJsonArray{"id"}},
        {"controls",QJsonArray{QJsonObject{{"type","ComboBox"},{"name","choice"},{"control_source","choice"},{"row_source_type","Value List"},{"row_source","old;new;other"}}}},
        {"vba",QString::fromUtf8(code)}},db);
    const auto authored=linaccess::parseAccessFormLayout(QString::fromUtf8(stored.layout));bool authorBinding=false;
    for(const auto& item:authored.controls)if(item.name=="choice")authorBinding=item.onDirty=="[Event Procedure]"&&item.onChange=="[Event Procedure]";
    assert(authorBinding);
    AccessFormPreview preview("Bound combo Dirty",source,code,db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);auto choice=root->objectMember("choice",{}).object;
    auto* combo=preview.findChild<QComboBox*>("access-control-choice");auto* save=preview.findChild<QPushButton*>("access-save-record");
    assert(choice&&combo&&combo->lineEdit()&&save&&choice->member("OnDirty",{}).asText()=="[Event Procedure]");auto* line=combo->lineEdit();
    const auto scalar=[&](const QString& statement){assert(sql.exec(statement)&&sql.next());const auto value=sql.value(0);sql.finish();return value;};
    choice->assign("Value",VbaValue::string("programmatic"));assert(scalar("SELECT count(*) FROM combo_trace").toInt()==0);root->member("Undo",{});
    line->setFocus();line->selectAll();QTest::keyClicks(line,"new");
    assert(preview.eventResult("control:choice:Dirty")&&preview.eventResult("control:choice:Dirty")->status==VbaExecutionStatus::Completed);
    assert(scalar("SELECT count(*) FROM combo_trace").toInt()==1&&scalar("SELECT value FROM combo_trace").toString()=="old"&&scalar("SELECT pending FROM combo_trace").toString()=="n");
    assert(choice->member("Value",{}).asText()=="old"&&preview.hasUnsavedChanges());save->click();assert(!preview.hasUnsavedChanges()&&scalar("SELECT choice FROM choice_rows").toString()=="new");
    const auto changes=scalar("SELECT count(*) FROM combo_changes").toInt();
    root->assign("Tag",VbaValue::string("deny"));line->setFocus();line->selectAll();QTest::keyClicks(line,"x");
    assert(preview.eventResult("control:choice:Dirty")->cancelled&&line->text()=="new"&&!preview.hasUnsavedChanges());
    assert(scalar("SELECT count(*) FROM combo_trace").toInt()==2&&scalar("SELECT count(*) FROM combo_changes").toInt()==changes);
    root->assign("Tag",VbaValue::string("allow"));line->setFocus();choice->assign("Text",VbaValue::string("other"));
    assert(scalar("SELECT count(*) FROM combo_trace").toInt()==3&&scalar("SELECT value FROM combo_trace ORDER BY rowid DESC LIMIT 1").toString()=="new"&&scalar("SELECT pending FROM combo_trace ORDER BY rowid DESC LIMIT 1").toString()=="other");
    assert(choice->member("Value",{}).asText()=="new");root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&line->text()=="new");
    choice->assign("OnDirty",VbaValue::string(""));line->setFocus();choice->assign("Text",VbaValue::string("disabled"));assert(scalar("SELECT count(*) FROM combo_trace").toInt()==3);
    root->member("Undo",{});assert(preview.close());
}

void testImplicitFormUndo() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","implicit-form-undo");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE undo_items(id INTEGER PRIMARY KEY, label TEXT, qty INTEGER)"));
    assert(sql.exec("INSERT INTO undo_items VALUES(1,'old',10)"));
    assert(sql.exec("CREATE TABLE undo_marker(id INTEGER)"));
    const QByteArray source=R"FORM(Begin Form
RecordSource ="undo_items"
Begin Section
Height =2000
Begin TextBox
Name ="label"
ControlSource ="label"
OnUndo ="[Event Procedure]"
End
Begin TextBox
Name ="qty"
ControlSource ="qty"
Top =400
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub UndoBare()
Undo
End Sub
Sub UndoCall()
Call Undo()
End Sub
Sub UndoBadArity()
Call Undo(1)
End Sub
Sub UndoShadow()
Dim Undo As Integer
Undo = 4
Undo
End Sub
Sub label_Undo(Cancel As Integer)
Undo
End Sub
)VBA";
    AccessFormPreview preview("Implicit form Undo",source,code,db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto label=root->objectMember("label",{}).object,qty=root->objectMember("qty",{}).object;
    auto* line=preview.findChild<QLineEdit*>("access-control-label");assert(label&&qty&&line);
    const auto unchanged=[&] {assert(sql.exec("SELECT label,qty FROM undo_items WHERE id=1")&&sql.next()&&sql.value(0).toString()=="old"&&sql.value(1).toInt()==10);sql.finish();};
    const auto draft=[&]{label->assign("Value",VbaValue::string("draft"));qty->assign("Value",VbaValue::integer(20));assert(preview.hasUnsavedChanges());};
    std::vector<VbaValue> args;
    for(const auto* procedure:{"UndoBare","UndoCall"}) {
        draft();const auto result=preview.executeProcedure(procedure,args);
        assert(result.status==VbaExecutionStatus::Completed&&!preview.hasUnsavedChanges()&&label->member("Value",{}).asText()=="old"&&qty->member("Value",{}).asNumber()==10);unchanged();
    }
    draft();const auto bad=preview.executeProcedure("UndoBadArity",args);assert(bad.status!=VbaExecutionStatus::Completed&&bad.errorNumber==450&&preview.hasUnsavedChanges());
    const auto shadow=preview.executeProcedure("UndoShadow",args);assert(shadow.status!=VbaExecutionStatus::Completed&&preview.hasUnsavedChanges());root->member("Undo",{});
    line->setFocus();line->selectAll();QTest::keyClicks(line,"draft");QTest::keyClick(line,Qt::Key_Escape);
    const auto event=preview.eventResult("control:label:Undo");assert(event&&event->status==VbaExecutionStatus::Completed&&!preview.hasUnsavedChanges()&&line->text()=="old");unchanged();assert(preview.close());
    // An actual declared procedure named Undo must still win name
    // resolution rather than invoking the implicit form method.
    const QByteArray shadowCode=R"VBA(Sub Undo()
CurrentDb.Execute "INSERT INTO undo_marker VALUES(1)"
End Sub
Sub RunUndo()
Undo
End Sub
)VBA";
    AccessFormPreview shadowPreview("Local Undo procedure",source,shadowCode,db);auto shadowRoot=makePreviewFormObject(shadowPreview);shadowRoot->assignItem("label",VbaValue::string("keep draft"));
    assert(shadowPreview.executeProcedure("RunUndo",args).status==VbaExecutionStatus::Completed&&shadowPreview.hasUnsavedChanges());
    assert(sql.exec("SELECT count(*) FROM undo_marker")&&sql.next()&&sql.value(0).toInt()==1);sql.finish();shadowRoot->member("Undo",{});assert(shadowPreview.close());unchanged();
}

void testNativeControlFocusEvents() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-control-focus");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE focus_rows(id INTEGER PRIMARY KEY, first TEXT, second TEXT)"));
    assert(sql.exec("INSERT INTO focus_rows VALUES(1,'old','second')"));
    assert(sql.exec("CREATE TABLE focus_trace(event TEXT)"));
    const QByteArray source=R"FORM(Begin Form
RecordSource ="focus_rows"
Begin Section
Height =2400
Begin TextBox
Name ="first"
ControlSource ="first"
TabIndex =0
OnLostFocus ="[Event Procedure]"
BeforeUpdate ="[Event Procedure]"
AfterUpdate ="[Event Procedure]"
End
Begin TextBox
Name ="second"
ControlSource ="second"
TabIndex =1
Top =400
OnGotFocus ="[Event Procedure]"
OnLostFocus ="[Event Procedure]"
End
Begin ComboBox
Name ="choice"
TabIndex =2
Top =800
OnGotFocus ="[Event Procedure]"
OnLostFocus ="[Event Procedure]"
End
Begin CommandButton
Name ="button"
Caption ="Button"
TabIndex =3
Top =1200
OnGotFocus ="[Event Procedure]"
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub first_BeforeUpdate(Cancel As Integer)
CurrentDb.Execute "INSERT INTO focus_trace VALUES('before')"
End Sub
Sub first_AfterUpdate()
CurrentDb.Execute "INSERT INTO focus_trace VALUES('after')"
End Sub
Sub first_LostFocus()
CurrentDb.Execute "INSERT INTO focus_trace VALUES('first lost')"
If Me.Tag = "redirect" Then Me.button.SetFocus
End Sub
Sub second_GotFocus()
CurrentDb.Execute "INSERT INTO focus_trace VALUES('second got')"
End Sub
Sub second_LostFocus()
CurrentDb.Execute "INSERT INTO focus_trace VALUES('second lost')"
End Sub
Sub choice_GotFocus()
CurrentDb.Execute "INSERT INTO focus_trace VALUES('choice got')"
End Sub
Sub choice_LostFocus()
CurrentDb.Execute "INSERT INTO focus_trace VALUES('choice lost')"
End Sub
Sub button_GotFocus()
CurrentDb.Execute "INSERT INTO focus_trace VALUES('button got')"
End Sub
)VBA";
    const auto authored=linaccess::nativeStoredForm("Focus events",{{"table","focus_rows"},{"fields",QJsonArray{"first","second"}},
        {"controls",QJsonArray{QJsonObject{{"type","ComboBox"},{"name","choice"},{"row_source_type","Value List"},{"row_source","one;two"}},QJsonObject{{"type","CommandButton"},{"name","button"},{"caption","Button"}}}},
        {"vba",QString::fromUtf8(code)}},db);
    const auto layout=linaccess::parseAccessFormLayout(QString::fromUtf8(authored.layout));int count=0;
    for(const auto& item:layout.controls)if(item.name=="first"||item.name=="second"||item.name=="choice"||item.name=="button"){
        assert(item.name=="first" ? item.onLostFocus=="[Event Procedure]" : item.onGotFocus=="[Event Procedure]");++count;
    }assert(count==4);
    AccessFormPreview preview("Focus events",source,code,db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto first=root->objectMember("first",{}).object,second=root->objectMember("second",{}).object,choice=root->objectMember("choice",{}).object;
    assert(first&&second&&choice&&first->member("OnLostFocus",{}).asText()=="[Event Procedure]"&&second->member("OnGotFocus",{}).asText()=="[Event Procedure]");
    auto* a=preview.findChild<QLineEdit*>("access-control-first");auto* b=preview.findChild<QLineEdit*>("access-control-second");auto* c=preview.findChild<QComboBox*>("access-control-choice");auto* button=preview.findChild<QPushButton*>("access-control-button");
    assert(a&&b&&c&&c->lineEdit()&&button);
    const auto trace=[&]{QStringList out;assert(sql.exec("SELECT event FROM focus_trace ORDER BY rowid"));while(sql.next())out<<sql.value(0).toString();sql.finish();return out;};
    const auto clear=[&]{assert(sql.exec("DELETE FROM focus_trace"));};
    a->setFocus();QApplication::processEvents();clear();a->selectAll();QTest::keyClicks(a,"changed");QTest::keyClick(a,Qt::Key_Tab);
    assert(QApplication::focusWidget()==b&&trace()==QStringList({"before","after","first lost","second got"}));
    assert(preview.hasUnsavedChanges()&&first->member("Value",{}).asText()=="changed");
    assert(sql.exec("SELECT first FROM focus_rows")&&sql.next()&&sql.value(0).toString()=="old");sql.finish();
    clear();second->member("SetFocus",{});assert(trace().isEmpty());
    choice->member("SetFocus",{});assert((QApplication::focusWidget()==c||QApplication::focusWidget()==c->lineEdit())&&trace()==QStringList({"second lost","choice got"}));
    clear();QTest::mouseClick(button,Qt::LeftButton);assert(button->hasFocus()&&trace()==QStringList({"choice lost","button got"}));
    root->member("Undo",{});assert(!preview.hasUnsavedChanges());a->setFocus();clear();
    first->assign("OnLostFocus",VbaValue::string(""));second->assign("OnGotFocus",VbaValue::string(""));
    QTest::keyClick(a,Qt::Key_Tab);assert(b->hasFocus()&&trace().isEmpty());a->setFocus();clear();
    first->assign("OnLostFocus",VbaValue::string("[Event Procedure]"));second->assign("OnGotFocus",VbaValue::string("[Event Procedure]"));
    root->assign("Tag",VbaValue::string("redirect"));b->setFocus();assert(button->hasFocus()&&trace()==QStringList({"first lost"})); // no stale second GotFocus
    assert(!preview.hasUnsavedChanges()&&preview.close());
}

void testNativeCancellableControlExit() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-control-exit");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE exit_rows(id INTEGER PRIMARY KEY, first TEXT, second TEXT)"));
    assert(sql.exec("INSERT INTO exit_rows VALUES(1,'old','second')"));
    assert(sql.exec("CREATE TABLE exit_trace(event TEXT)"));
    const QByteArray source=R"FORM(Begin Form
RecordSource ="exit_rows"
Cycle =1
Begin Section
Height =2400
Begin TextBox
Name ="first"
ControlSource ="first"
TabIndex =0
OnExit ="[Event Procedure]"
OnLostFocus ="[Event Procedure]"
BeforeUpdate ="[Event Procedure]"
AfterUpdate ="[Event Procedure]"
End
Begin TextBox
Name ="second"
ControlSource ="second"
TabIndex =1
Top =400
OnGotFocus ="[Event Procedure]"
OnEnter ="[Event Procedure]"
OnExit ="[Event Procedure]"
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub first_BeforeUpdate(Cancel As Integer)
CurrentDb.Execute "INSERT INTO exit_trace VALUES('before')"
End Sub
Sub first_AfterUpdate()
CurrentDb.Execute "INSERT INTO exit_trace VALUES('after')"
End Sub
Sub first_Exit(Cancel As Integer)
CurrentDb.Execute "INSERT INTO exit_trace VALUES('exit:" & Me.first.Text & "')"
If Me.Tag = "deny" Then Cancel = True
If Me.Tag = "macro" Then DoCmd.CancelEvent
If Me.Tag = "redirect" Then Me.second.SetFocus
End Sub
Sub first_LostFocus()
CurrentDb.Execute "INSERT INTO exit_trace VALUES('lost')"
End Sub
Sub second_Enter()
Dim s As String, n As Integer
Err.Clear
On Error Resume Next
s = Me.second.Text
n = Err.Number
On Error GoTo 0
If n <> 2185 Then Err.Raise 5
If Me.Tag = "enterfail" Then Err.Raise 5
CurrentDb.Execute "INSERT INTO exit_trace VALUES('enter')"
End Sub
Sub second_GotFocus()
If Me.second.Text <> "second" Then Err.Raise 5
CurrentDb.Execute "INSERT INTO exit_trace VALUES('got')"
End Sub
Sub second_Exit(Cancel As Integer)
CurrentDb.Execute "INSERT INTO exit_trace VALUES('second exit')"
If Me.Tag = "deny" Then Cancel = True
End Sub
)VBA";
    const auto stored=linaccess::nativeStoredForm("Control Exit",{{"table","exit_rows"},{"fields",QJsonArray{"first","second"}},{"vba",QString::fromUtf8(code)}},db);
    const auto layout=linaccess::parseAccessFormLayout(QString::fromUtf8(stored.layout));int count=0;
    for(const auto& item:layout.controls)if(item.name=="first"||item.name=="second"){assert(item.onExit=="[Event Procedure]");if(item.name=="second")assert(item.onEnter=="[Event Procedure]");++count;}assert(count==2);
    AccessFormPreview preview("Control Exit",source,code,db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto first=root->objectMember("first",{}).object,second=root->objectMember("second",{}).object;
    auto* a=preview.findChild<QLineEdit*>("access-control-first");auto* b=preview.findChild<QLineEdit*>("access-control-second");assert(first&&second&&a&&b&&first->member("OnExit",{}).asText()=="[Event Procedure]"&&second->member("OnEnter",{}).asText()=="[Event Procedure]");
    const auto trace=[&]{QStringList out;assert(sql.exec("SELECT event FROM exit_trace ORDER BY rowid"));while(sql.next())out<<sql.value(0).toString();sql.finish();return out;};
    const auto clear=[&]{assert(sql.exec("DELETE FROM exit_trace"));};
    // A real Tab updates the control draft, then the cancellable Exit
    // sees its actual focused Text before any LostFocus/GotFocus.
    a->setFocus();QApplication::processEvents();clear();root->assign("Tag",VbaValue::string("deny"));
    a->selectAll();QTest::keyClicks(a,"changed");QTest::keyClick(a,Qt::Key_Tab);
    assert(a->hasFocus()&&trace()==QStringList({"before","after","exit:changed"}));
    assert(preview.eventResult("control:first:Exit")&&preview.eventResult("control:first:Exit")->cancelled);
    assert(preview.hasUnsavedChanges()&&first->member("Value",{}).asText()=="changed");
    assert(sql.exec("SELECT first FROM exit_rows")&&sql.next()&&sql.value(0).toString()=="old");sql.finish();
    clear();root->assign("Tag",VbaValue::string("allow"));QTest::keyClick(a,Qt::Key_Tab);
    assert(b->hasFocus()&&trace()==QStringList({"exit:changed","lost","enter","got"}));
    root->assign("Tag",VbaValue::string("deny"));clear();QTest::keyClick(b,Qt::Key_Tab,Qt::ShiftModifier);
    assert(b->hasFocus()&&trace()==QStringList({"second exit"})&&preview.eventResult("control:second:Exit")->cancelled);
    root->assign("Tag",VbaValue::string("allow"));first->member("SetFocus",{});assert(a->hasFocus());root->member("Undo",{});assert(!preview.hasUnsavedChanges());
    // The VBA method uses the same pre-transition check. DoCmd.CancelEvent
    // cancels the bound Exit; the target's GotFocus must not run.
    root->assign("Tag",VbaValue::string("macro"));clear();
    int rejected=0;try{second->member("SetFocus",{});}catch(const VbaRuntimeError& error){rejected=error.number;}
    assert(rejected==2110&&a->hasFocus()&&trace()==QStringList({"exit:old"})&&preview.eventResult("control:first:Exit")->cancelled);
    root->assign("Tag",VbaValue::string("redirect"));clear();rejected=0;try{second->member("SetFocus",{});}catch(const VbaRuntimeError& error){rejected=error.number;}
    assert(rejected==2110&&a->hasFocus()&&trace()==QStringList({"exit:old"})); // nested transfer cannot bypass Cancel
    first->assign("OnExit",VbaValue::string(""));root->assign("Tag",VbaValue::string("deny"));clear();second->member("SetFocus",{});
    assert(b->hasFocus()&&trace()==QStringList({"lost","enter","got"}));
    assert(preview.eventResult("control:second:Enter")&&preview.eventResult("control:second:Enter")->status==VbaExecutionStatus::Completed);
    clear();second->member("SetFocus",{});assert(trace().isEmpty());
    root->assign("Tag",VbaValue::string("allow"));first->member("SetFocus",{});clear();
    second->assign("OnEnter",VbaValue::string(""));second->member("SetFocus",{});
    assert(b->hasFocus()&&trace()==QStringList({"lost","got"})&&!preview.hasUnsavedChanges());
    first->member("SetFocus",{});clear();second->assign("OnEnter",VbaValue::string("[Event Procedure]"));
    root->assign("Tag",VbaValue::string("enterfail"));rejected=0;
    try{second->member("SetFocus",{});}catch(const VbaRuntimeError& error){rejected=error.number;}
    assert(rejected==2110&&a->hasFocus()&&trace()==QStringList({"lost"})&&preview.eventResult("control:second:Enter")->errorNumber==5);
    clear();root->assign("Tag",VbaValue::string("allow"));second->member("SetFocus",{});
    assert(b->hasFocus()&&trace()==QStringList({"lost","enter","got"})&&!preview.hasUnsavedChanges()&&preview.close());
}

void testNativeComboAutoExpand() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-combo-autoexpand");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE choice_rows(id INTEGER PRIMARY KEY, selected INTEGER)"));
    assert(sql.exec("INSERT INTO choice_rows VALUES (1,2)"));
    assert(sql.exec("CREATE TABLE choices(id INTEGER PRIMARY KEY,label TEXT)"));
    assert(sql.exec("INSERT INTO choices VALUES (1,'Alpha'),(2,'Beta'),(3,'Alpine')"));
    const QByteArray source=R"FORM(Begin Form
RecordSource ="choice_rows"
Begin Section
Height =1200
Begin ComboBox
Name ="choice"
ControlSource ="selected"
RowSource ="SELECT id,label FROM choices ORDER BY id"
RowSourceType ="Table/Query"
BoundColumn =1
ColumnCount =2
ColumnWidths ="0;1440"
End
End
End
)FORM";
    QJsonArray controls{QJsonObject{{"type","ComboBox"},{"name","choice"},{"control_source","selected"},{"row_source","SELECT id,label FROM choices ORDER BY id"},{"bound_column",1},{"column_count",2},{"column_widths","0;1440"}}};
    QTimer::singleShot(0,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer);
        auto* grid=designer->findChild<QTableWidget*>("native-form-controls-grid");auto* properties=designer->findChild<QPushButton*>("native-form-list-options");assert(grid&&properties&&grid->rowCount()==1);
        grid->setCurrentCell(0,1);
        QTimer::singleShot(0,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-form-list-options-dialog");
            auto* expand=dialog->findChild<QCheckBox*>("native-form-list-auto-expand");auto* buttons=dialog->findChild<QDialogButtonBox*>("native-form-list-options-buttons");
            assert(expand&&expand->isVisible()&&expand->isChecked()&&buttons);expand->setChecked(false);buttons->button(QDialogButtonBox::Ok)->click();
        });
        properties->click();
        auto* buttons=designer->findChild<QDialogButtonBox*>(QString(),Qt::FindDirectChildrenOnly);assert(buttons&&buttons->button(QDialogButtonBox::Ok));buttons->button(QDialogButtonBox::Ok)->click();
    });
    assert(linaccess::editNativeFormControls(nullptr,controls,QStringList{"id"},QStringList{"id","selected"},"AutoExpand disabled"));
    assert(controls.size()==1&&controls[0].toObject().contains("auto_expand")&&!controls[0].toObject().value("auto_expand").toBool());
    const auto stored=linaccess::nativeStoredForm("AutoExpand disabled",{{"table","choice_rows"},{"fields",QJsonArray{"id"}},{"controls",controls}},db);
    const auto authored=linaccess::parseAccessFormLayout(QString::fromUtf8(stored.layout));bool found=false;
    for(const auto& item:authored.controls)if(item.name=="choice"){assert(!item.autoExpand);found=true;}assert(found);
    AccessFormPreview preview("AutoExpand",source,{},db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);auto choice=root->objectMember("choice",{}).object;
    auto* combo=preview.findChild<QComboBox*>("access-control-choice");auto* save=preview.findChild<QPushButton*>("access-save-record");
    assert(choice&&combo&&combo->lineEdit()&&save&&choice->member("AutoExpand",{}).truthy());
    auto* line=combo->lineEdit();
    const auto storedId=[&]{assert(sql.exec("SELECT selected FROM choice_rows")&&sql.next());const auto id=sql.value(0).toInt();sql.finish();return id;};
    assert(combo->count()==0&&choice->member("Value",{}).asNumber()==2);
    line->setFocus();line->selectAll();QTest::keyClicks(line,"A");
    assert(combo->count()==3&&line->text()=="Alpha"&&line->selectedText()=="lpha");
    assert(choice->member("Value",{}).asNumber()==2&&choice->member("Text",{}).asText()=="Alpha"&&storedId()==2&&preview.hasUnsavedChanges());
    save->click();assert(storedId()==1&&!preview.hasUnsavedChanges()&&choice->member("Value",{}).asNumber()==1);
    choice->assign("AutoExpand",VbaValue::logical(false));assert(!choice->member("AutoExpand",{}).truthy());
    line->setFocus();line->selectAll();QTest::keyClicks(line,"Al");
    assert(line->text()=="Al"&&line->selectedText().isEmpty()&&choice->member("Value",{}).asNumber()==1&&storedId()==1);
    root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&line->text()=="Alpha");
    choice->member("Requery",{});line->setFocus();line->selectAll();QTest::keyClicks(line,"Alp");
    assert(line->text()=="Alp"&&line->selectedText().isEmpty());root->member("Undo",{});
    choice->assign("AutoExpand",VbaValue::logical(true));line->setFocus();line->selectAll();QTest::keyClicks(line,"Alp");
    assert(line->text()=="Alpha"&&line->selectedText()=="ha");QTest::keyClicks(line,"i");
    assert(line->text()=="Alpine"&&line->selectedText()=="ne"&&choice->member("Value",{}).asNumber()==1&&storedId()==1);
    save->click();assert(storedId()==3&&!preview.hasUnsavedChanges()&&choice->member("Value",{}).asNumber()==3);
    int error=0;try{choice->assign("AutoExpand",VbaValue{});}catch(const VbaRuntimeError& e){error=e.number;}assert(error==94&&choice->member("AutoExpand",{}).truthy());
    assert(preview.close());
    // An explicitly disabled native authoring definition must retain the
    // literal typed draft even when its rows have already been loaded.
    AccessFormPreview noExpand(stored.name,stored.layout,stored.code,db);noExpand.show();QApplication::setActiveWindow(&noExpand);QApplication::processEvents();
    auto offRoot=makePreviewFormObject(noExpand),off=offRoot->objectMember("choice",{}).object;
    auto* offCombo=noExpand.findChild<QComboBox*>("access-control-choice");assert(off&&offCombo&&offCombo->lineEdit()&&!off->member("AutoExpand",{}).truthy());
    off->member("Requery",{});auto* offLine=offCombo->lineEdit();offLine->setFocus();offLine->selectAll();QTest::keyClicks(offLine,"A");
    assert(offLine->text()=="A"&&offLine->selectedText().isEmpty()&&storedId()==3);
    offRoot->member("Undo",{});assert(noExpand.close());
}

void testNativeLockedLists() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-locked-lists");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE choices(id INTEGER PRIMARY KEY,label TEXT)"));
    assert(sql.exec("INSERT INTO choices VALUES(1,'first'),(2,'second'),(3,'third')"));
    assert(sql.exec("CREATE TABLE locked_rows(id INTEGER PRIMARY KEY,pick INTEGER,listpick INTEGER)"));
    assert(sql.exec("INSERT INTO locked_rows VALUES(1,1,1),(2,2,2)"));sql.finish();
    QJsonArray controls{
        QJsonObject{{"type","ComboBox"},{"name","Chooser"},{"control_source","pick"},{"row_source","SELECT id,label FROM choices ORDER BY id"},{"column_count",2},{"column_widths","0;1440"},{"left",240},{"top",700},{"width",2200},{"height",300}},
        QJsonObject{{"type","ListBox"},{"name","Listing"},{"control_source","listpick"},{"row_source","SELECT id,label FROM choices ORDER BY id"},{"column_count",2},{"column_widths","0;1440"},{"left",240},{"top",1150},{"width",2200},{"height",1500}}
    };
    QTimer::singleShot(0,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor);
        auto* grid=editor->findChild<QTableWidget*>("native-form-controls-grid");
        auto* locked=editor->findChild<QCheckBox*>("native-form-control-locked");
        assert(grid&&locked&&grid->rowCount()==2);
        for(int row=0;row<2;++row){grid->setCurrentCell(row,1);assert(locked->isEnabled()&&!locked->isChecked());locked->setChecked(true);}
        auto* buttons=editor->findChild<QDialogButtonBox*>(QString(),Qt::FindDirectChildrenOnly);assert(buttons);buttons->button(QDialogButtonBox::Ok)->click();
    });
    assert(editNativeFormControls(nullptr,controls,QStringList{"id"},QStringList{"id","pick","listpick"},"Locked lists"));
    for(const auto& item:controls)assert(item.toObject().value("locked").toBool());
    const QJsonObject definition{{"table","locked_rows"},{"fields",QJsonArray{"id"}},{"controls",controls}};
    const auto stored=nativeStoredForm("Locked lists",definition,db);
    const auto layout=parseAccessFormLayout(QString::fromUtf8(stored.layout));
    int lockedCount=0;for(const auto& item:layout.controls)if(item.name=="Chooser"||item.name=="Listing"){assert(item.locked);++lockedCount;}assert(lockedCount==2);
    AccessFormPreview preview(stored.name,stored.layout,stored.code,db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview),choice=root->objectMember("Chooser",{}).object,listing=root->objectMember("Listing",{}).object;
    auto* combo=preview.findChild<QComboBox*>("access-control-Chooser");auto* list=preview.findChild<QAbstractItemView*>("access-control-Listing");
    assert(combo&&combo->lineEdit()&&list&&combo->isEnabled()&&list->isEnabled()&&combo->lineEdit()->isReadOnly());
    auto* line=combo->lineEdit();choice->member("Requery",{});listing->member("Requery",{});
    const auto physical=[&](int id,int a,int b){sql.prepare("SELECT pick,listpick FROM locked_rows WHERE id=?");sql.addBindValue(id);assert(sql.exec()&&sql.next()&&sql.value(0).toInt()==a&&sql.value(1).toInt()==b);sql.finish();};
    const auto rejected=[&](auto action,int expected){int result=0;try{action();}catch(const VbaRuntimeError& error){result=error.number;}assert(result==expected);};
    assert(choice->member("Locked",{}).truthy()&&listing->member("Locked",{}).truthy()&&combo->currentText()=="first");
    choice->member("SetFocus",{});assert(combo->hasFocus()||line->hasFocus());line->selectAll();QTest::keyClicks(line,"third");
    for(const auto key:{Qt::Key_Up,Qt::Key_Down,Qt::Key_PageUp,Qt::Key_PageDown,Qt::Key_Home,Qt::Key_End}) {
        QTest::keyClick(combo,key);assert(combo->currentText()=="first");
    }
    const auto middle=combo->rect().center();
    QWheelEvent wheel(QPointF(middle),QPointF(combo->mapToGlobal(middle)),QPoint(),QPoint(0,-120),Qt::NoButton,Qt::NoModifier,Qt::NoScrollPhase,false);
    QApplication::sendEvent(combo,&wheel);assert(combo->currentText()=="first");
    rejected([&]{choice->member("Dropdown",{});},2448);
    const auto hit=list->model()->index(1,1);QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,list->visualRect(hit).center());QTest::keyClick(list,Qt::Key_Down);
    assert(choice->member("Value",{}).asNumber()==1&&listing->member("Value",{}).asNumber()==1&&!preview.hasUnsavedChanges());physical(1,1,1);
    // Locked affects actual user interaction, not a permitted VBA Value assignment.
    choice->assign("Value",VbaValue::integer(3));listing->assign("Value",VbaValue::integer(3));
    assert(combo->currentText()=="third"&&preview.hasUnsavedChanges());physical(1,1,1);
    root->assign("Dirty",VbaValue::logical(false));physical(1,3,3);
    auto* selector=preview.findChild<QComboBox*>("access-record-selector");assert(selector);selector->setCurrentIndex(2);
    assert(choice->member("Locked",{}).truthy()&&listing->member("Locked",{}).truthy()&&combo->currentText()=="second"&&combo->lineEdit()->isReadOnly());
    choice->assign("Locked",VbaValue::logical(false));listing->assign("Locked",VbaValue::logical(false));
    assert(!combo->lineEdit()->isReadOnly()&&!choice->member("Locked",{}).truthy()&&!listing->member("Locked",{}).truthy());
    rejected([&]{choice->assign("Locked",VbaValue{});},94);
    line->setFocus();line->selectAll();QTest::keyClicks(line,"first");
    rejected([&]{choice->assign("Locked",VbaValue::logical(true));},3251);
    assert(!choice->member("Locked",{}).truthy()&&preview.hasUnsavedChanges());physical(2,2,2);
    root->member("Undo",{});assert(!preview.hasUnsavedChanges()&&combo->currentText()=="second");
    choice->member("Dropdown",{});QApplication::processEvents();assert(combo->view()->isVisible());
    rejected([&]{choice->assign("Locked",VbaValue::logical(true));},3251);
    assert(!choice->member("Locked",{}).truthy()&&!preview.hasUnsavedChanges());combo->hidePopup();QApplication::processEvents();
    choice->assign("Locked",VbaValue::logical(true));assert(combo->lineEdit()->isReadOnly());
    choice->assign("Locked",VbaValue::logical(false));line->setFocus();line->selectAll();QTest::keyClicks(line,"first");
    QTest::keyClick(line,Qt::Key_Return);QApplication::processEvents();
    QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,list->visualRect(list->model()->index(0,1)).center());
    root->assign("Dirty",VbaValue::logical(false));physical(2,1,1);assert(!preview.hasUnsavedChanges());
    assert(preview.close());
    // Reopen the authored definition; runtime property changes are not design edits.
    AccessFormPreview reopened(stored.name,stored.layout,stored.code,db);reopened.show();QApplication::setActiveWindow(&reopened);QApplication::processEvents();
    auto reopenedRoot=makePreviewFormObject(reopened);assert(reopenedRoot->objectMember("Chooser",{}).object->member("Locked",{}).truthy());
    assert(reopenedRoot->objectMember("Listing",{}).object->member("Locked",{}).truthy()&&reopenedRoot->item("Chooser").asNumber()==3);
    assert(reopened.close());
}

void testNativeLockedChoices() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-locked-choices");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE choice_lock_rows(id INTEGER PRIMARY KEY,flag BOOLEAN,category INTEGER)"));
    assert(sql.exec("INSERT INTO choice_lock_rows VALUES(1,0,1),(2,1,2)"));
    assert(sql.exec("CREATE TABLE lock_trace(event TEXT)"));sql.finish();
    QJsonArray controls{
        QJsonObject{{"type","CheckBox"},{"name","FlagChoice"},{"caption","Flag"},{"control_source","flag"},{"left",240},{"top",700},{"width",2200},{"height",300},{"default_value","True"}},
        QJsonObject{{"type","OptionGroup"},{"name","CategoryChoice"},{"control_source","category"},{"left",240},{"top",1150},{"width",2600},{"height",1200},{"default_value","2"},
            {"options",QJsonArray{QJsonObject{{"name","FirstOption"},{"caption","First"},{"value",1}},QJsonObject{{"name","SecondOption"},{"caption","Second"},{"value",2}}}}}
    };
    QTimer::singleShot(0,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor);
        auto* grid=editor->findChild<QTableWidget*>("native-form-controls-grid");auto* locked=editor->findChild<QCheckBox*>("native-form-control-locked");
        assert(grid&&locked&&grid->rowCount()==2);
        for(int row=0;row<2;++row){grid->setCurrentCell(row,1);assert(locked->isEnabled()&&!locked->isChecked());locked->setChecked(true);}
        auto* buttons=editor->findChild<QDialogButtonBox*>(QString(),Qt::FindDirectChildrenOnly);assert(buttons);buttons->button(QDialogButtonBox::Ok)->click();
    });
    assert(editNativeFormControls(nullptr,controls,QStringList{"id"},QStringList{"id","flag","category"},"Locked choices"));
    for(const auto& item:controls)assert(item.toObject().value("locked").toBool());
    const QString code=R"VBA(Private Sub FlagChoice_BeforeUpdate(Cancel As Integer)
CurrentDb.Execute "INSERT INTO lock_trace VALUES('flag-before')"
End Sub
Private Sub FlagChoice_AfterUpdate()
CurrentDb.Execute "INSERT INTO lock_trace VALUES('flag-after')"
End Sub
Private Sub CategoryChoice_BeforeUpdate(Cancel As Integer)
CurrentDb.Execute "INSERT INTO lock_trace VALUES('category-before')"
End Sub
Private Sub CategoryChoice_AfterUpdate()
CurrentDb.Execute "INSERT INTO lock_trace VALUES('category-after')"
End Sub
Sub EnableChoices()
Me.FlagChoice.Locked=False
Me.CategoryChoice.Locked=False
End Sub
Sub DisableChoices()
Me.FlagChoice.Locked=True
Me.CategoryChoice.Locked=True
End Sub
)VBA";
    const auto stored=nativeStoredForm("Locked choices",{{"table","choice_lock_rows"},{"fields",QJsonArray{"id"}},{"controls",controls},{"vba",code}},db);
    const auto layout=parseAccessFormLayout(QString::fromUtf8(stored.layout));int count=0;
    for(const auto& item:layout.controls)if(item.name=="FlagChoice"||item.name=="CategoryChoice"){assert(item.locked);++count;}assert(count==2);
    AccessFormPreview preview(stored.name,stored.layout,stored.code,db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview),flag=root->objectMember("FlagChoice",{}).object,group=root->objectMember("CategoryChoice",{}).object;
    auto* check=preview.findChild<QCheckBox*>("access-control-FlagChoice");auto* first=preview.findChild<QRadioButton*>("access-control-FirstOption");auto* second=preview.findChild<QRadioButton*>("access-control-SecondOption");
    assert(check&&first&&second&&check->isEnabled()&&first->isEnabled()&&second->isEnabled());
    const auto physical=[&](int id,bool selected,int option){sql.prepare("SELECT flag,category FROM choice_lock_rows WHERE id=?");sql.addBindValue(id);assert(sql.exec()&&sql.next()&&sql.value(0).toBool()==selected&&sql.value(1).toInt()==option);sql.finish();};
    const auto trace=[&](int expected){assert(sql.exec("SELECT count(*) FROM lock_trace")&&sql.next()&&sql.value(0).toInt()==expected);sql.finish();};
    const auto rejected=[&](auto action,int expected){int result=0;try{action();}catch(const VbaRuntimeError& error){result=error.number;}assert(result==expected);};
    const auto click=[&](QAbstractButton* b){QStyleOptionButton style;style.initFrom(b);auto rect=b->style()->subElementRect(qobject_cast<QRadioButton*>(b)?QStyle::SE_RadioButtonIndicator:QStyle::SE_CheckBoxIndicator,&style,b);QTest::mouseClick(b,Qt::LeftButton,Qt::NoModifier,rect.center());QApplication::processEvents();};
    assert(flag->member("Locked",{}).truthy()&&group->member("Locked",{}).truthy()&&!check->isChecked()&&first->isChecked()&&!second->isChecked());
    flag->member("SetFocus",{});assert(check->hasFocus());click(check);QTest::keyClick(check,Qt::Key_Space);
    click(second);QTest::keyClick(second,Qt::Key_Space);first->setFocus();
    for(auto key:{Qt::Key_Right,Qt::Key_Down,Qt::Key_Left,Qt::Key_Up})QTest::keyClick(first,key);
    assert(!check->isChecked()&&first->isChecked()&&!second->isChecked()&&!flag->member("Value",{}).truthy()&&group->member("Value",{}).asNumber()==1&&!preview.hasUnsavedChanges());physical(1,false,1);trace(0);
    rejected([&]{flag->assign("Locked",VbaValue{});},94);
    rejected([&]{root->objectMember("FirstOption",{}).object->assign("Locked",VbaValue::logical(true));},3251);
    // Programmatic writes are allowed through the regular writable-source path.
    flag->assign("Value",VbaValue::logical(true));group->assign("Value",VbaValue::integer(2));
    assert(check->isChecked()&&second->isChecked()&&!first->isChecked()&&preview.hasUnsavedChanges());physical(1,false,1);
    root->assign("Dirty",VbaValue::logical(false));physical(1,true,2);trace(0);
    auto* selector=preview.findChild<QComboBox*>("access-record-selector");assert(selector);selector->setCurrentIndex(0);
    assert(flag->member("Locked",{}).truthy()&&group->member("Locked",{}).truthy()&&check->isChecked()&&second->isChecked()&&!preview.hasUnsavedChanges());
    assert(sql.exec("SELECT count(*) FROM choice_lock_rows")&&sql.next()&&sql.value(0).toInt()==2);sql.finish();
    selector->setCurrentIndex(2);assert(check->isChecked()&&second->isChecked());
    std::vector<VbaValue> args;assert(preview.executeProcedure("EnableChoices",args).status==VbaExecutionStatus::Completed);
    assert(!flag->member("Locked",{}).truthy()&&!group->member("Locked",{}).truthy());
    click(check);click(first);assert(!check->isChecked()&&first->isChecked()&&!second->isChecked()&&preview.hasUnsavedChanges());
    root->assign("Dirty",VbaValue::logical(false));physical(2,false,1);trace(4);
    assert(preview.executeProcedure("DisableChoices",args).status==VbaExecutionStatus::Completed);
    click(check);click(second);assert(!check->isChecked()&&first->isChecked()&&!preview.hasUnsavedChanges());physical(2,false,1);trace(4);
    assert(preview.close());
    AccessFormPreview reopened(stored.name,stored.layout,stored.code,db);reopened.show();QApplication::setActiveWindow(&reopened);QApplication::processEvents();
    auto again=makePreviewFormObject(reopened);assert(again->objectMember("FlagChoice",{}).object->member("Locked",{}).truthy()&&again->objectMember("CategoryChoice",{}).object->member("Locked",{}).truthy());
    assert(again->item("FlagChoice").truthy()&&again->item("CategoryChoice").asNumber()==2);assert(reopened.close());
    // Default-control templates are not instantiated. Each supported
    // native input type inherits Locked, with an explicit instance override.
    for(const auto* type:{"TextBox","CheckBox","ComboBox","ListBox","OptionButton","OptionGroup"}) {
        const auto definition=QString("Begin Form\nBegin %1\nLocked =NotDefault\nEnd\nBegin Section\nBegin %1\nName =\"Inherited\"\nEnd\nBegin %1\nName =\"Override\"\nLocked =0\nEnd\nEnd\nEnd").arg(type);
        const auto parsed=parseAccessFormLayout(definition);
        assert(parsed.controls.size()==2&&parsed.controls[0].name=="Inherited"&&parsed.controls[0].locked&&!parsed.controls[1].locked);
    }
    const auto memberTemplate=parseAccessFormLayout(QStringLiteral(
        "Begin Form\nBegin OptionButton\nLocked =NotDefault\nEnd\nBegin OptionGroup\nLocked =NotDefault\nEnd\n"
        "Begin Section\nBegin OptionGroup\nName =\"Parent\"\nBegin\nBegin OptionButton\nName =\"Child\"\nOptionValue =1\nEnd\nEnd\nEnd\nEnd\nEnd"));
    assert(memberTemplate.controls.size()==2&&memberTemplate.controls[0].locked&&memberTemplate.controls[1].optionGroupIndex==0&&!memberTemplate.controls[1].locked);
    // An imported standalone option button is a Boolean choice, not a
    // radio group member. Inherit Locked from the original template.
    const QByteArray imported=R"FORM(Begin Form
RecordSource ="choice_lock_rows"
Begin OptionButton
Locked =NotDefault
End
Begin Section
Begin OptionButton
Name ="Standalone"
ControlSource ="flag"
Width =2200
Height =300
End
End
End
)FORM";
    AccessFormPreview importedForm("Imported standalone",imported,{},db);importedForm.show();QApplication::setActiveWindow(&importedForm);QApplication::processEvents();
    auto importedRoot=makePreviewFormObject(importedForm),option=importedRoot->objectMember("Standalone",{}).object;
    auto* optionWidget=importedForm.findChild<QCheckBox*>("access-control-Standalone");
    assert(optionWidget&&optionWidget->isChecked()&&option->member("Locked",{}).truthy());
    click(optionWidget);QTest::keyClick(optionWidget,Qt::Key_Space);assert(optionWidget->isChecked()&&!importedForm.hasUnsavedChanges());physical(1,true,2);
    option->assign("Locked",VbaValue::logical(false));click(optionWidget);assert(!optionWidget->isChecked()&&importedForm.hasUnsavedChanges());
    importedRoot->assign("Dirty",VbaValue::logical(false));physical(1,false,2);assert(importedForm.close());
}

void testFormEvents() {
    testNativeLockedChoices();
    testNativeLockedLists();
    testNativeComboAutoExpand();
    testNativeCancellableControlExit();
    testNativeControlFocusEvents();
    testImplicitFormUndo();
    testBoundTextDirty();
    testBoundComboTextDirty();
    testInheritedTableLookupControls();
    testTextBoxDecimalPlaces();
    testGeneratedDocumentPrecision();
    testUnboundTextLinkedQuery();
    testInsertionEvents();
    testChangeEvents();
    testTimerEvents();
    testTextBuffering();
    testControlUndo();
    testFormUndoEvent();
    testWorkspaceEvents();
    testImportedControlStates();
    testPasswordMask();
    testFormCycle();
    testCycleClose();
    testControlFonts();
    testAllowEdits();
    testDynamicMouseBindings();
    testOptionMemberMouseEvents();
    testCheckboxClose();
    testControlDefaults();
    testCalendarControlDefaults();
    testRegionalDateTextDrafts();
    testRegionalDateMaskForm();
    testEmptyReadOnlyFormExpressions();
    testControlDefaultReferences();
    testControlDefaultInheritance();
    testTextAlignment();
    testForeColor();
    testControlBackgrounds();
    auto db = QSqlDatabase::addDatabase("QSQLITE","form-events");
    db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,name TEXT)"));
    assert(query.exec("INSERT INTO records VALUES (1,'first'),(2,'second')"));
    assert(query.exec("CREATE TABLE events(id INTEGER PRIMARY KEY,name TEXT)"));
    const QByteArray form = R"FORM(Begin Form
RecordSource ="records"
OnOpen ="[Event Procedure]"
OnLoad ="[Event Procedure]"
OnCurrent ="[Event Procedure]"
OnDirty ="[Event Procedure]"
BeforeUpdate ="[Event Procedure]"
AfterUpdate ="[Event Procedure]"
OnUnload ="[Event Procedure]"
OnClose ="[Event Procedure]"
Begin Section
Height =2000
Begin TextBox
Name ="Name"
ControlSource ="name"
BeforeUpdate ="[Event Procedure]"
AfterUpdate ="[Event Procedure]"
End
Begin TextBox
Name ="Mirror"
ControlSource ="name"
Top =400
End
Begin CommandButton
Name ="Unused"
Top =800
End
End
End
)FORM";
    const QByteArray code = R"VBA(
Sub Form_Open(Cancel As Integer)
CurrentDb.Execute "INSERT INTO events(name) VALUES ('open')"
End Sub
Sub Form_Load()
CurrentDb.Execute "INSERT INTO events(name) VALUES ('load')"
End Sub
Sub Form_Current()
CurrentDb.Execute "INSERT INTO events(name) VALUES ('current')"
End Sub
Sub Form_Dirty(Cancel As Integer)
CurrentDb.Execute "INSERT INTO events(name) VALUES ('dirty')"
End Sub
Sub Name_BeforeUpdate(Cancel As Integer)
CurrentDb.Execute "INSERT INTO events(name) VALUES ('control_before')"
If Me!Name = "blocked" Then
Cancel = 1
End If
End Sub
Sub Name_AfterUpdate()
CurrentDb.Execute "INSERT INTO events(name) VALUES ('control_after')"
End Sub
Sub Form_BeforeUpdate(Cancel As Integer)
CurrentDb.Execute "INSERT INTO events(name) VALUES ('form_before')"
If Me!Name = "cancel" Then
Cancel = 1
End If
End Sub
Sub Form_AfterUpdate()
CurrentDb.Execute "INSERT INTO events(name) VALUES ('form_after')"
End Sub
Sub Form_Unload(Cancel As Integer)
CurrentDb.Execute "INSERT INTO events(name) VALUES ('unload')"
If Me!Name = "stay" Then
Cancel = 1
End If
End Sub
Sub Form_Close()
CurrentDb.Execute "INSERT INTO events(name) VALUES ('close')"
End Sub
Sub Unused_Click()
CurrentDb.Execute "INSERT INTO events(name) VALUES ('unbound_event_must_not_run')"
End Sub
)VBA";
    const auto events = [&] {
        QStringList result;
        assert(query.exec("SELECT name FROM events ORDER BY id"));
        while (query.next()) result << query.value(0).toString();
        return result;
    };
    const auto value = [&](int id) {
        query.prepare("SELECT name FROM records WHERE id=?"); query.addBindValue(id); assert(query.exec());
        assert(query.next()); const auto text = query.value(0).toString(); query.finish(); return text;
    };
    AccessFormPreview dialog("events",form,code,db);
    assert(events() == QStringList({"open","load","current"}));
    auto* edit = dialog.findChild<QLineEdit*>("access-control-Name");
    auto* mirror = dialog.findChild<QLineEdit*>("access-control-Mirror");
    auto* selector = dialog.findChild<QComboBox*>("access-record-selector");
    auto* save = dialog.findChild<QPushButton*>("access-save-record");
    assert(edit && mirror && selector && save && edit->text() == "first");
    dialog.show(); dialog.activateWindow(); QCoreApplication::processEvents();
    const auto type = [&](const char* text) {
        const auto previous=mirror->text();
        edit->setFocus(); edit->selectAll(); QTest::keyClicks(edit,text);
        assert(mirror->text()==previous);
    };
    const auto commit = [&] {
        edit->clearFocus(); QCoreApplication::processEvents();
    };
    type("updated");
    assert(dialog.hasUnsavedChanges());
    commit();
    assert(events().mid(3) == QStringList({"dirty","control_before","control_after"}));
    assert(mirror->text()=="updated");
    save->click(); assert(!dialog.hasUnsavedChanges() && value(1) == "updated");
    assert(events().mid(6) == QStringList({"form_before","form_after"}));
    auto* unused = dialog.findChild<QPushButton*>("access-control-Unused"); assert(unused);
    const int count = events().size(); unused->click(); assert(events().size() == count);

    selector->setCurrentIndex(2); assert(edit->text() == "second");
    type("cancel"); commit(); selector->setCurrentIndex(1);
    assert(selector->currentIndex() == 2 && dialog.hasUnsavedChanges() && value(2) == "second");
    assert(events().last() == "form_before");
    type("accepted"); commit(); selector->setCurrentIndex(1);
    assert(selector->currentIndex() == 1 && !dialog.hasUnsavedChanges() && value(2) == "accepted");
    assert(events().mid(events().size()-3) == QStringList({"form_before","form_after","current"}));

    type("blocked"); commit(); save->click();
    assert(dialog.hasUnsavedChanges() && value(1) == "updated");
    assert(events().last() == "control_before");
    type("final"); commit(); save->click(); assert(value(1) == "final");
    type("stay"); commit();
    assert(!dialog.close() && dialog.isVisible() && value(1) == "stay");
    assert(events().last() == "unload");
    type("leave"); commit();
    assert(dialog.close()); assert(events().mid(events().size()-2) == QStringList({"unload","close"}));

    assert(query.exec("DELETE FROM events"));
    const QByteArray cancelled = R"VBA(Sub Form_Open(Cancel As Integer)
CurrentDb.Execute "INSERT INTO events(name) VALUES ('cancelled_open')"
Cancel = 1
End Sub
Sub Form_Load()
CurrentDb.Execute "INSERT INTO events(name) VALUES ('unexpected_load')"
End Sub
)VBA";
    AccessFormPreview noOpen("cancelled",form,cancelled,db);
    assert(noOpen.cancelledByOpen() && events() == QStringList({"cancelled_open"}));
    AccessFormPreview insertion("new",form,code,db);
    auto* newSelector = insertion.findChild<QComboBox*>("access-record-selector");
    auto* newEdit = insertion.findChild<QLineEdit*>("access-control-Name");
    auto* newSave = insertion.findChild<QPushButton*>("access-save-record");
    assert(newSelector && newEdit && newSave);
    insertion.show(); insertion.activateWindow(); QCoreApplication::processEvents();
    newSelector->setCurrentIndex(0);
    newEdit->setFocus(); QTest::keyClicks(newEdit,"new record");
    newEdit->clearFocus(); QCoreApplication::processEvents(); newSave->click();
    assert(!insertion.hasUnsavedChanges() && newSelector->currentIndex() == 3);
    assert(value(3) == "new record"); assert(insertion.close());

    const QByteArray cancelledDirty = R"VBA(Sub Form_Dirty(Cancel As Integer)
CurrentDb.Execute "INSERT INTO events(name) VALUES ('cancelled_dirty')"
Cancel = 1
End Sub
)VBA";
    AccessFormPreview dirtyCancel("dirty_cancel",form,cancelledDirty,db);
    auto* cancelledEdit = dirtyCancel.findChild<QLineEdit*>("access-control-Name"); assert(cancelledEdit);
    dirtyCancel.show(); dirtyCancel.activateWindow(); QCoreApplication::processEvents();
    cancelledEdit->setFocus(); cancelledEdit->selectAll(); QTest::keyClicks(cancelledEdit,"ignored");
    assert(!dirtyCancel.hasUnsavedChanges() && cancelledEdit->text() == "leave" && value(1) == "leave");
    assert(dirtyCancel.close());

    assert(query.exec("CREATE TABLE typed_records(id INTEGER PRIMARY KEY,quantity INTEGER,price REAL,label TEXT,flag BOOLEAN)"));
    assert(query.exec("INSERT INTO typed_records VALUES (1,12,3.5,'',-1)"));
    const QByteArray typedForm = R"FORM(Begin Form
RecordSource ="typed_records"
Begin Section
Height =3000
Begin TextBox
Name ="Quantity"
ControlSource ="quantity"
End
Begin TextBox
Name ="Price"
ControlSource ="price"
Top =400
End
Begin TextBox
Name ="LabelValue"
ControlSource ="label"
Top =800
End
Begin CheckBox
Name ="Flag"
ControlSource ="flag"
Top =1200
End
Begin TextBox
Name ="Result"
Top =1600
End
Begin TextBox
Name ="Temporary"
End
Begin TextBox
Name ="BoolText"
End
Begin TextBox
Name ="NullText"
End
Begin CommandButton
Name ="Compute"
OnClick ="[Event Procedure]"
End
Begin CommandButton
Name ="Assign"
OnClick ="[Event Procedure]"
End
End
End
)FORM";
    const QByteArray typedCode = R"VBA(Sub Compute_Click()
Me!Result = Me!Quantity + Me!Price
Me!BoolText = CStr(Me!Flag)
If IsNull(Me!LabelValue) Then
Me!NullText = "null"
Else
Me!NullText = "text"
End If
End Sub
Sub Assign_Click()
Me!Quantity = 2.5
Me!Flag = False
Me!LabelValue = ""
Me!Temporary = 7
Me!Result = Me!Temporary + Me!Quantity
End Sub
)VBA";
    AccessFormPreview typed("typed",typedForm,typedCode,db);
    auto* compute = typed.findChild<QPushButton*>("access-control-Compute");
    auto* assign = typed.findChild<QPushButton*>("access-control-Assign");
    auto* result = typed.findChild<QLineEdit*>("access-control-Result");
    auto* boolean = typed.findChild<QLineEdit*>("access-control-BoolText");
    auto* null = typed.findChild<QLineEdit*>("access-control-NullText");
    auto* typedSave = typed.findChild<QPushButton*>("access-save-record");
    assert(compute && assign && result && boolean && null && typedSave);
    compute->click(); assert(result->text() == "15.5" && boolean->text() == "True" && null->text() == "text");
    assign->click(); assert(result->text() == "9"); typedSave->click();
    assert(query.exec("SELECT quantity,typeof(quantity),flag,label,label IS NULL FROM typed_records WHERE id=1"));
    assert(query.next() && query.value(0).toInt() == 2 && query.value(1).toString() == "integer");
    assert(query.value(2).toInt() == 0 && query.value(3).toString().isEmpty() && query.value(4).toInt() == 0);
    query.finish();
    compute->click(); assert(result->text() == "5.5" && boolean->text() == "False");
    typed.show(); typed.activateWindow(); QCoreApplication::processEvents();
    auto* quantity = typed.findChild<QLineEdit*>("access-control-Quantity"); assert(quantity);
    quantity->setFocus(); quantity->selectAll(); QTest::keyClicks(quantity,"bad"); quantity->clearFocus();
    typedSave->click(); assert(typed.hasUnsavedChanges());
    assert(query.exec("SELECT quantity FROM typed_records WHERE id=1")); assert(query.next() && query.value(0).toInt() == 2); query.finish();
    quantity->setFocus(); quantity->selectAll(); QTest::keyClicks(quantity,"3"); quantity->clearFocus(); typedSave->click();
    assert(!typed.hasUnsavedChanges()); assert(typed.close());

    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB)"));
    query.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('query','ranked',?)");
    query.addBindValue(QByteArray("SELECT TOP 1 id,name FROM records ORDER BY id")); assert(query.exec()); query.finish();
    const QByteArray queryForm = R"FORM(Begin Form
RecordSource ="ranked"
Begin Section
Height =1000
Begin TextBox
Name ="QueryName"
ControlSource ="name"
End
End
End
)FORM";
    AccessFormPreview queryPreview("query",queryForm,{},db);
    auto* queryName = queryPreview.findChild<QLineEdit*>("access-control-QueryName");
    auto* querySave = queryPreview.findChild<QPushButton*>("access-save-record");
    assert(queryName && queryName->isReadOnly() && !queryName->text().isEmpty());
    assert(querySave && !querySave->isEnabled());
    const auto selectors = queryPreview.findChildren<QComboBox*>();
    bool foundRows = false;
    for (auto* selector : selectors) if (selector->count() == 2) foundRows = true;
    assert(foundRows);

    assert(queryPreview.close());
    assert(query.exec("DELETE FROM events")); query.finish();
    const QByteArray activationForm=R"FORM(Begin Form
RecordSource ="records"
OnOpen ="[Event Procedure]"
OnLoad ="[Event Procedure]"
OnActivate ="[Event Procedure]"
OnDeactivate ="[Event Procedure]"
OnCurrent ="[Event Procedure]"
OnUnload ="[Event Procedure]"
OnClose ="[Event Procedure]"
Begin Section
Height =300
End
End
)FORM";
    const QByteArray activationCode=R"VBA(
Sub Form_Open(Cancel As Integer)
CurrentDb.Execute "INSERT INTO events(name) VALUES ('open')"
End Sub
Sub Form_Load()
CurrentDb.Execute "INSERT INTO events(name) VALUES ('load')"
End Sub
Sub Form_Activate()
CurrentDb.Execute "INSERT INTO events(name) VALUES ('activate')"
End Sub
Sub Form_Deactivate()
CurrentDb.Execute "INSERT INTO events(name) VALUES ('deactivate')"
End Sub
Sub Form_Current()
CurrentDb.Execute "INSERT INTO events(name) VALUES ('current')"
End Sub
Sub Form_Unload(Cancel As Integer)
CurrentDb.Execute "INSERT INTO events(name) VALUES ('unload')"
If Me.Tag = "stay" Then
Cancel = 1
End If
End Sub
Sub Form_Close()
CurrentDb.Execute "INSERT INTO events(name) VALUES ('close')"
End Sub
)VBA";
    AccessFormPreview firstWindow("first activation",activationForm,activationCode,db);
    assert(events()==QStringList({"open","load"}));
    firstWindow.findChild<QComboBox*>("access-record-selector")->setCurrentIndex(2);
    assert(events()==QStringList({"open","load"}));
    firstWindow.show(); QApplication::setActiveWindow(&firstWindow); QApplication::processEvents();
    assert(events()==QStringList({"open","load","activate","current"}));
    QWidget nonDocument;
    nonDocument.show(); QApplication::setActiveWindow(&nonDocument); QApplication::processEvents();
    assert(events().size()==4);
    QApplication::setActiveWindow(&firstWindow); QApplication::processEvents();
    assert(events().size()==4);
    AccessFormPreview secondWindow("second activation",activationForm,activationCode,db);
    assert(events().mid(4)==QStringList({"open","load"}));
    secondWindow.show(); QApplication::setActiveWindow(&secondWindow); QApplication::processEvents();
    assert(events().mid(6)==QStringList({"deactivate","activate","current"}));
    QApplication::setActiveWindow(&firstWindow); QApplication::processEvents();
    assert(events().mid(9)==QStringList({"deactivate","activate"}));
    firstWindow.setProperty("la_access_tag","stay");
    assert(!firstWindow.close());
    assert(events().mid(11)==QStringList({"unload"}));
    firstWindow.setProperty("la_access_tag","");
    assert(firstWindow.close());
    assert(events().mid(12)==QStringList({"unload","deactivate","close"}));
    QApplication::setActiveWindow(&secondWindow); QApplication::processEvents();
    assert(events().mid(15)==QStringList({"activate"}));
    assert(secondWindow.close());
    assert(events().mid(16)==QStringList({"unload","deactivate","close"}));
    assert(nonDocument.close());
    assert(query.exec("DELETE FROM events")); query.finish();
    QWidget container;
    AccessFormPreview embedded("embedded activation",activationForm,activationCode,db,&container,true);
    container.show(); embedded.show(); QApplication::setActiveWindow(&container); QApplication::processEvents();
    assert(events()==QStringList({"open","load","current"}));
    assert(!embedded.eventResult("OnActivate"));
    assert(embedded.close()); assert(container.close());


}

void testInsertionEvents() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","insertion-events"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,name TEXT UNIQUE,flag INTEGER)"));
    assert(sql.exec("CREATE TABLE trace(id INTEGER PRIMARY KEY,event TEXT)"));
    const QByteArray layout=R"FORM(Begin Form
RecordSource ="records"
BeforeInsert ="[Event Procedure]"
AfterInsert ="[Event Procedure]"
OnDirty ="[Event Procedure]"
BeforeUpdate ="[Event Procedure]"
AfterUpdate ="[Event Procedure]"
Begin Section
Begin TextBox
Name ="name"
ControlSource ="name"
End
Begin CheckBox
Name ="flag"
ControlSource ="flag"
Top =500
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub Form_BeforeInsert(Cancel As Integer)
CurrentDb.Execute "INSERT INTO trace(event) VALUES('before_insert')"
If Me.Tag="cancel_insert" Then Cancel=1
If Me.Tag="fail_insert" Then Err.Raise 5
If Me.Tag="undo_insert" Then Me.Undo
If Me.Tag="initialize" Then Me.flag=True
End Sub
Sub Form_Dirty(Cancel As Integer)
CurrentDb.Execute "INSERT INTO trace(event) VALUES('dirty')"
End Sub
Sub Form_BeforeUpdate(Cancel As Integer)
CurrentDb.Execute "INSERT INTO trace(event) VALUES('before_update')"
If Me.Tag="cancel_save" Then Cancel=1
End Sub
Sub Form_AfterUpdate()
CurrentDb.Execute "INSERT INTO trace(event) VALUES('after_update')"
End Sub
Sub Form_AfterInsert()
If DCount("*","records")<1 Then Err.Raise 5
CurrentDb.Execute "INSERT INTO trace(event) VALUES('after_insert')"
End Sub
)VBA";
    AccessFormPreview form("insertion",layout,code,db); form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents();
    auto root=makePreviewFormObject(form);
    auto* edit=form.findChild<QLineEdit*>("access-control-name");
    auto* selector=form.findChild<QComboBox*>("access-record-selector");
    auto* save=form.findChild<QPushButton*>("access-save-record"); assert(edit && selector && save);
    const auto events=[&] { QStringList out; assert(sql.exec("SELECT event FROM trace ORDER BY id")); while(sql.next()) out<<sql.value(0).toString(); sql.finish(); return out; };
    const auto clear=[&] { assert(sql.exec("DELETE FROM trace")); };
    root->assign("Tag",VbaValue::string("cancel_insert"));
    edit->setFocus(); QTest::keyClicks(edit,"a");
    assert(edit->text().isEmpty() && !form.hasUnsavedChanges());
    assert(events()==QStringList{"before_insert"}); clear();
    root->assign("Tag",VbaValue::string("initialize")); QTest::keyClicks(edit,"typed");
    assert(events()==QStringList({"before_insert","dirty"}) && form.hasUnsavedChanges());
    assert(root->item("flag").truthy());
    save->click();
    assert(events()==QStringList({"before_insert","dirty","before_update","after_update","after_insert"}));
    assert(!form.hasUnsavedChanges());
    assert(sql.exec("SELECT name,flag FROM records WHERE id=1") && sql.next() && sql.value(0).toString()=="typed" && sql.value(1).toInt()==-1); sql.finish();
    clear(); selector->setCurrentIndex(0);
    root->assign("Tag",VbaValue::string("allow")); root->assignItem("name",VbaValue::string("programmatic")); save->click();
    assert(events()==QStringList({"dirty","before_update","after_update"}));
    assert(sql.exec("SELECT name FROM records WHERE id=2") && sql.next() && sql.value(0).toString()=="programmatic"); sql.finish();
    clear(); selector->setCurrentIndex(0); edit->setFocus(); QTest::keyClicks(edit,"retry");
    root->assign("Tag",VbaValue::string("cancel_save")); save->click();
    assert(form.hasUnsavedChanges() && root->member("NewRecord",{}).truthy());
    assert(events()==QStringList({"before_insert","dirty","before_update"}));
    root->assign("Tag",VbaValue::string("allow")); save->click();
    assert(!form.hasUnsavedChanges());
    assert(events()==QStringList({"before_insert","dirty","before_update","before_update","after_update","after_insert"}));
    assert(sql.exec("SELECT name FROM records WHERE id=3") && sql.next() && sql.value(0).toString()=="retry"); sql.finish();
    clear(); selector->setCurrentIndex(0); edit->setFocus(); QTest::keyClicks(edit,"undo"); root->member("Undo",{});
    assert(!form.hasUnsavedChanges()); clear();
    QTest::keyClicks(edit,"again"); save->click();
    assert(events()==QStringList({"before_insert","dirty","before_update","after_update","after_insert"}));
    clear(); selector->setCurrentIndex(0);
    auto* checkbox=form.findChild<QCheckBox*>("access-control-flag"); assert(checkbox);
    root->assign("Tag",VbaValue::string("cancel_insert")); checkbox->click();
    assert(!form.hasUnsavedChanges() && events()==QStringList{"before_insert"}); clear();
    root->assign("Tag",VbaValue::string("allow")); checkbox->click();
    assert(form.hasUnsavedChanges() && events()==QStringList({"before_insert","dirty"}));
    save->click(); assert(events()==QStringList({"before_insert","dirty","before_update","after_update","after_insert"}));
    clear(); selector->setCurrentIndex(0); root->assign("Tag",VbaValue::string("allow"));
    edit->setFocus(); QTest::keyClicks(edit,"typed"); save->click();
    assert(form.hasUnsavedChanges() && root->member("NewRecord",{}).truthy());
    assert(events()==QStringList({"before_insert","dirty","before_update"}));
    edit->setFocus(); edit->selectAll(); QTest::keyClicks(edit,"constraint retry"); save->click();
    assert(!form.hasUnsavedChanges());
    assert(events()==QStringList({"before_insert","dirty","before_update","before_update","after_update","after_insert"}));
    clear(); selector->setCurrentIndex(0); root->assign("Tag",VbaValue::string("fail_insert"));
    edit->setFocus(); QTest::keyClicks(edit,"f");
    assert(!form.hasUnsavedChanges() && edit->text().isEmpty() && events()==QStringList{"before_insert"});
    clear(); root->assign("Tag",VbaValue::string("undo_insert")); QTest::keyClicks(edit,"u");
    assert(!form.hasUnsavedChanges() && edit->text().isEmpty() && events()==QStringList{"before_insert"});
    assert(form.close());
}

void testChangeEvents() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","control-change-events"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,name TEXT)"));
    assert(sql.exec("CREATE TABLE trace(id INTEGER PRIMARY KEY,event TEXT)"));
    const QByteArray layout=R"FORM(Begin Form
RecordSource ="records"
BeforeInsert ="[Event Procedure]"
Begin Section
Begin TextBox
Name ="input"
EventProcPrefix ="Editor"
ControlSource ="name"
OnChange ="[Event Procedure]"
OnKeyDown ="[Event Procedure]"
OnKeyPress ="[Event Procedure]"
OnKeyUp ="[Event Procedure]"
End
Begin TextBox
Name ="mirror"
OnChange ="[Event Procedure]"
Top =400
End
Begin ComboBox
Name ="combo"
ControlSource ="name"
OnChange ="[Event Procedure]"
Top =800
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub Form_BeforeInsert(Cancel As Integer)
CurrentDb.Execute "INSERT INTO trace(event) VALUES('insert')"
End Sub
Sub Editor_KeyDown(KeyCode As Integer,Shift As Integer)
CurrentDb.Execute "INSERT INTO trace(event) VALUES('down')"
End Sub
Sub Editor_KeyPress(KeyAscii As Integer)
CurrentDb.Execute "INSERT INTO trace(event) VALUES('press')"
If Me.Tag="block" Then KeyAscii=0
End Sub
Sub Editor_KeyUp(KeyCode As Integer,Shift As Integer)
CurrentDb.Execute "INSERT INTO trace(event) VALUES('up')"
End Sub
Sub Editor_Change()
CurrentDb.Execute "INSERT INTO trace(event) VALUES('change')"
Me!mirror=Me.input.Text
If Me.Tag="fail_change" Then Err.Raise 5
End Sub
Sub mirror_Change()
CurrentDb.Execute "INSERT INTO trace(event) VALUES('unexpected_programmatic_change')"
End Sub
Sub combo_Change()
CurrentDb.Execute "INSERT INTO trace(event) VALUES('combo_change')"
End Sub
)VBA";
    AccessFormPreview form("change",layout,code,db); form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents();
    auto root=makePreviewFormObject(form);
    auto* edit=form.findChild<QLineEdit*>("access-control-input");
    auto* selector=form.findChild<QComboBox*>("access-record-selector");
    auto* combo=form.findChild<QComboBox*>("access-control-combo");
    auto* save=form.findChild<QPushButton*>("access-save-record"); assert(edit && selector && combo && combo->lineEdit() && save);
    const auto events=[&] { QStringList out; assert(sql.exec("SELECT event FROM trace ORDER BY id")); while(sql.next()) out<<sql.value(0).toString(); sql.finish(); return out; };
    const auto clear=[&] { assert(sql.exec("DELETE FROM trace")); };
    edit->setFocus(); QTest::keyClicks(edit,"a");
    assert(events()==QStringList({"down","press","insert","change","up"}));
    assert(root->item("mirror").asText()=="a"); save->click();
    assert(sql.exec("SELECT name FROM records WHERE id=1") && sql.next() && sql.value(0).toString()=="a"); sql.finish();
    selector->setCurrentIndex(0); clear(); root->assignItem("input",VbaValue::string("programmatic"));
    assert(events().isEmpty() && root->item("mirror").asText()=="a"); save->click();
    selector->setCurrentIndex(0); root->assign("Tag",VbaValue::string("block")); clear(); edit->setFocus(); QTest::keyClicks(edit,"z");
    assert(events()==QStringList({"down","press","up"}) && !form.hasUnsavedChanges() && edit->text().isEmpty());
    root->assign("Tag",VbaValue::string("allow")); selector->setCurrentIndex(1); clear(); edit->setFocus(); edit->selectAll(); QTest::keyClicks(edit,"b");
    assert(events()==QStringList({"down","press","change","up"}) && root->item("mirror").asText()=="b"); save->click();
    clear(); combo->lineEdit()->setFocus(); combo->lineEdit()->selectAll(); QTest::keyClicks(combo->lineEdit(),"d");
    assert(events()==QStringList{"combo_change"} && root->item("input").asText()=="b"); save->click();
    assert(sql.exec("SELECT name FROM records WHERE id=1") && sql.next() && sql.value(0).toString()=="d"); sql.finish();
    root->assign("Tag",VbaValue::string("fail_change")); clear(); edit->setFocus(); edit->selectAll(); QTest::keyClicks(edit,"e");
    const auto failed=form.eventResult("control:input:Change"); assert(failed && failed->errorNumber==5);
    assert(form.hasUnsavedChanges() && root->item("input").asText()=="d");
    assert(root->objectMember("input",{}).object->member("Text",{}).asText()=="e");
    assert(sql.exec("SELECT name FROM records WHERE id=1") && sql.next() && sql.value(0).toString()=="d"); sql.finish();
    root->member("Undo",{}); assert(form.close());
}

void testTimerEvents() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","form-timer-events"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE ticks(value INTEGER)"));
    const QByteArray layout=R"FORM(Begin Form
Tag ="0"
TimerInterval =15
OnTimer ="[Event Procedure]"
OnLoad ="[Event Procedure]"
OnUnload ="[Event Procedure]"
Begin Section
Begin TextBox
Name ="closeGuard"
End
End
End
)FORM";
    assert(linaccess::parseAccessFormLayout(QString::fromUtf8(layout)).timerInterval==15);
    const QByteArray code=R"VBA(Sub Form_Load()
Me.TimerInterval=5
End Sub
Sub Form_Timer()
CurrentDb.Execute "INSERT INTO ticks VALUES(1)"
Me.Tag=CLng(Me.Tag)+1
If CLng(Me.Tag)=3 Then Me.TimerInterval=0
End Sub
Sub Form_Unload(Cancel As Integer)
If Me!closeGuard="stay" Then Cancel=1
End Sub
)VBA";
    AccessFormPreview form("timer",layout,code,db); form.show();
    auto root=makePreviewFormObject(form);
    assert(root->member("TimerInterval",{}).asNumber()==5);
    assert(QTest::qWaitFor([&] { return root->member("Tag",{}).asText()=="3"; },1500));
    assert(root->member("TimerInterval",{}).asNumber()==0);
    const auto count=[&] { assert(sql.exec("SELECT COUNT(*) FROM ticks") && sql.next()); const int n=sql.value(0).toInt(); sql.finish(); return n; };
    assert(count()==3); QTest::qWait(30); assert(count()==3);
    for (const auto& [value,expected]:std::vector<std::pair<VbaValue,int>>{{VbaValue::numeric(-1),5},{VbaValue::numeric(2147483648.0),6},{VbaValue{},94}}) {
        int error=0; try { root->assign("TimerInterval",value); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==expected);
        assert(root->member("TimerInterval",{}).asNumber()==0);
    }
    root->assign("Tag",VbaValue::string("0")); form.hide(); root->assign("TimerInterval",VbaValue::numeric(5));
    assert(QTest::qWaitFor([&] { return root->member("Tag",{}).asText()=="3"; },1500)); assert(count()==6 && !form.isVisible());
    root->assign("Tag",VbaValue::string("0")); root->assignItem("closeGuard",VbaValue::string("stay"));
    form.show(); root->assign("TimerInterval",VbaValue::numeric(5)); assert(!form.close());
    assert(QTest::qWaitFor([&] { return root->member("Tag",{}).asText()=="3"; },1500)); assert(count()==9);
    root->assignItem("closeGuard",VbaValue::string("allow")); root->assign("TimerInterval",VbaValue::numeric(5));
    assert(form.close()); QTest::qWait(30); assert(count()==9);
    const QByteArray selfCode=R"VBA(Sub Form_Timer()
CurrentDb.Execute "INSERT INTO ticks VALUES(2)"
DoCmd.Close acForm,Me.Name
End Sub
)VBA";
    auto selfLayout=layout; selfLayout.replace("OnLoad =\"[Event Procedure]\"",""); selfLayout.replace("OnUnload =\"[Event Procedure]\"","");
    AccessFormPreview self("self closing timer",selfLayout,selfCode,db); self.show();
    assert(QTest::qWaitFor([&] { return !self.isVisible(); },1500)); assert(count()==10); QTest::qWait(30); assert(count()==10);
    const QByteArray errorCode="Sub Form_Timer()\nErr.Raise 17\nEnd Sub\n";
    AccessFormPreview failure("failed timer",selfLayout,errorCode,db); auto failureRoot=makePreviewFormObject(failure);
    assert(QTest::qWaitFor([&] { return failure.eventResult("OnTimer").has_value(); },1500));
    assert(failure.eventResult("OnTimer")->errorNumber==17); failureRoot->assign("TimerInterval",VbaValue::numeric(0)); assert(failure.close());
    auto expressionLayout=selfLayout; expressionLayout.replace("OnTimer =\"[Event Procedure]\"","OnTimer =\"=Pulse()\"");
    const QByteArray expressionCode="Public Function Pulse()\nCurrentDb.Execute \"INSERT INTO ticks VALUES(3)\"\nMe.TimerInterval=0\nPulse=1\nEnd Function\n";
    AccessFormPreview expression("expression timer",expressionLayout,expressionCode,db);
    assert(QTest::qWaitFor([&] { return expression.eventResult("OnTimer").has_value(); },1500));
    assert(expression.eventResult("OnTimer")->status==linaccess::VbaExecutionStatus::Completed && count()==11); assert(expression.close());
    AccessFormPreview report("timer report","Begin Report\nEnd\n",{},db); auto reportRoot=makePreviewFormObject(report);
    int reportError=0; try { reportRoot->member("TimerInterval",{}); } catch(const linaccess::VbaRuntimeError& error) { reportError=error.number; } assert(reportError==438);
    reportError=0; try { reportRoot->assign("TimerInterval",VbaValue::numeric(5)); } catch(const linaccess::VbaRuntimeError& error) { reportError=error.number; } assert(reportError==438); assert(report.close());
    for (const auto* invalid:{"-1","2147483648","invalid"}) {
        bool rejected=false;
        try { (void)linaccess::parseAccessFormLayout("Begin Form\nTimerInterval ="+QString::fromLatin1(invalid)+"\nEnd\n"); }
        catch(const std::runtime_error&) { rejected=true; }
        assert(rejected);
    }

}

void testOriginalTimer(const QDir& directory,const QJsonArray& objects,QSqlDatabase db) {
    const QString expected="265db230b1d253b070d2a58047e7db80ccc1d4b9f4e7ff38739e195371bc7deb";
    int executions=0;
    for (const auto& entry:objects) {
        const auto module=entry.toObject(); if (module["kind"]!="vba" || module["sha256"].toString()!=expected) continue;
        QFile source(directory.filePath(module["file"].toString())); assert(source.open(QIODevice::ReadOnly));
        const auto code=source.readAll(); assert(QCryptographicHash::hash(code,QCryptographicHash::Sha256).toHex()==expected.toLatin1());
        const auto name=module["name"].toString().mid(5); QByteArray original;
        for (const auto& candidate:objects) {
            const auto metadata=candidate.toObject(); if (metadata["kind"]!="form" || metadata["name"].toString()!=name) continue;
            QFile layout(directory.filePath(metadata["file"].toString())); assert(layout.open(QIODevice::ReadOnly)); original=layout.readAll();
            assert(QCryptographicHash::hash(original,QCryptographicHash::Sha256).toHex()==metadata["sha256"].toString().toLatin1());
        }
        assert(!original.isEmpty());
        auto layout=linaccess::decodeVbaSource(original);
        const auto imported=linaccess::parseAccessFormLayout(layout);
        assert(imported.events.value("ontimer").compare("[Event Procedure]",Qt::CaseInsensitive)==0 && imported.timerInterval>0);
        // Isolate the original timer from unrelated startup/shutdown workflows.
        layout.remove(QRegularExpression("^\\s*(?:OnOpen|OnLoad|OnCurrent|OnActivate|OnDeactivate|OnUnload|OnClose|OnDirty|BeforeUpdate|AfterUpdate|BeforeInsert|AfterInsert)\\s*=.*(?:\\r?\\n|$)",QRegularExpression::MultilineOption));
        const auto decoded=linaccess::decodeVbaSource(code);
        const QRegularExpression procedure("^\\s*(?:(?:Private|Public)\\s+)?Sub\\s+Form_Timer\\s*\\([^\\n]*\\)([\\s\\S]*?)^\\s*End\\s+Sub",QRegularExpression::MultilineOption|QRegularExpression::CaseInsensitiveOption);
        const auto body=procedure.match(decoded); assert(body.hasMatch());
        const QRegularExpression assignment("^\\s*Me[.!](?:\\[([^\\]]+)\\]|([\\p{L}_][\\p{L}\\p{N}_]*))(?:\\.(Caption))?\\s*=\\s*Now\\s*(?:\\(\\))?\\s*$",QRegularExpression::MultilineOption|QRegularExpression::CaseInsensitiveOption);
        QVector<QPair<QString,bool>> targets; auto matches=assignment.globalMatch(body.captured(1));
        while(matches.hasNext()) { const auto match=matches.next(); targets.append({match.captured(1).isEmpty() ? match.captured(2) : match.captured(1),!match.captured(3).isEmpty()}); }
        assert(targets.size()==2);
        QSqlQuery guard(db); assert(guard.exec("SAVEPOINT original_timer"));
        {
            const auto before=QDateTime::currentDateTime().addSecs(-1);
            AccessFormPreview document(name,layout.toUtf8(),code,db); auto root=makePreviewFormObject(document);
            root->assign("TimerInterval",linaccess::VbaValue::numeric(0));
            const auto sentinel=linaccess::VbaValue::string("2000-01-01 00:00:00");
            for (const auto& target:targets) {
                if (target.second) root->objectMember(target.first.toStdString(),{}).object->assign("Caption",sentinel);
                else if (target.first.compare("Caption",Qt::CaseInsensitive)==0) root->assign("Caption",sentinel);
                else root->assignItem(target.first.toStdString(),sentinel);
            }
            root->assign("TimerInterval",linaccess::VbaValue::numeric(5));
            assert(QTest::qWaitFor([&] { return document.eventResult("OnTimer").has_value(); },1500));
            root->assign("TimerInterval",linaccess::VbaValue::numeric(0));
            assert(document.eventResult("OnTimer")->status==linaccess::VbaExecutionStatus::Completed);
            const auto after=QDateTime::currentDateTime().addSecs(1);
            for (const auto& target:targets) {
                const auto value=target.second ? root->objectMember(target.first.toStdString(),{}).object->member("Caption",{})
                    : target.first.compare("Caption",Qt::CaseInsensitive)==0 ? root->member("Caption",{}) : root->item(target.first.toStdString());
                const auto date=QDateTime::fromString(QString::fromStdString(value.asText()),"yyyy-MM-dd HH:mm:ss");
                assert(date.isValid() && date>=before && date<=after);
            }
            assert(document.close()); ++executions;
        }
        assert(guard.exec("ROLLBACK TO original_timer") && guard.exec("RELEASE original_timer"));
    }
    assert(executions==1);
}

void testTextBuffering() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","text-buffer-events"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,value TEXT)"));
    assert(sql.exec("INSERT INTO records VALUES(1,'old')"));
    assert(sql.exec("CREATE TABLE trace(event TEXT,edited TEXT,stored TEXT)"));
    const QByteArray layout=R"FORM(Begin Form
RecordSource ="records"
Begin Section
Begin TextBox
Name ="editor"
ControlSource ="value"
OnChange ="[Event Procedure]"
BeforeUpdate ="[Event Procedure]"
AfterUpdate ="[Event Procedure]"
End
Begin TextBox
Name ="mirror"
ControlSource ="value"
Top =400
End
Begin ComboBox
Name ="combo"
ControlSource ="value"
OnChange ="[Event Procedure]"
BeforeUpdate ="[Event Procedure]"
AfterUpdate ="[Event Procedure]"
Top =800
End
Begin TextBox
Name ="derived"
ControlSource ="=[editor]"
Top =1200
End
Begin CommandButton
Name ="button"
Top =1600
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub editor_Change()
CurrentDb.Execute "INSERT INTO trace VALUES('change','" & Me.editor.Text & "','" & Nz(Me.editor.Value,"NULL") & "')"
If Me.Tag="cascade" And Me.editor.Text="trigger" Then Me.editor.Text="done"
End Sub
Sub editor_BeforeUpdate(Cancel As Integer)
CurrentDb.Execute "INSERT INTO trace VALUES('before','" & Me.editor.Text & "','" & Nz(Me.editor.Value,"NULL") & "')"
If Me.Tag="block" Then Cancel=1
End Sub
Sub editor_AfterUpdate()
CurrentDb.Execute "INSERT INTO trace VALUES('after','" & Me.editor.Text & "','" & Nz(Me.editor.Value,"NULL") & "')"
End Sub
Sub ReplaceText()
Me.editor.Text="new"
End Sub
Sub combo_Change()
CurrentDb.Execute "INSERT INTO trace VALUES('combo_change','" & Me.combo.Text & "','" & Nz(Me.combo.Value,"NULL") & "')"
End Sub
Sub combo_BeforeUpdate(Cancel As Integer)
CurrentDb.Execute "INSERT INTO trace VALUES('combo_before','" & Me.combo.Text & "','" & Nz(Me.combo.Value,"NULL") & "')"
If Me.Tag="block" Then Cancel=1
End Sub
Sub combo_AfterUpdate()
CurrentDb.Execute "INSERT INTO trace VALUES('combo_after','" & Me.combo.Text & "','" & Nz(Me.combo.Value,"NULL") & "')"
End Sub
)VBA";
    AccessFormPreview form("text-buffer",layout,code,db); form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents();
    auto root=makePreviewFormObject(form),editor=root->objectMember("editor",{}).object;
    auto* line=form.findChild<QLineEdit*>("access-control-editor");
    auto* mirror=form.findChild<QLineEdit*>("access-control-mirror");
    auto* selector=form.findChild<QComboBox*>("access-record-selector"); assert(line && mirror && selector);
    const auto stored=[&] { assert(sql.exec("SELECT value FROM records WHERE id=1") && sql.next()); const auto out=sql.value(0).toString(); sql.finish(); return out; };
    const auto events=[&] { QStringList out; assert(sql.exec("SELECT event,edited,stored FROM trace ORDER BY rowid")); while(sql.next()) out<<sql.value(0).toString()+":"+sql.value(1).toString()+":"+sql.value(2).toString(); sql.finish(); return out; };
    const auto clear=[&] { assert(sql.exec("DELETE FROM trace")); };
    line->setFocus(); QApplication::processEvents(); std::vector<VbaValue> none;
    assert(form.executeProcedure("ReplaceText",none).status==linaccess::VbaExecutionStatus::Completed);
    assert(editor->member("Text",{}).asText()=="new" && editor->member("Value",{}).asText()=="old");
    assert(mirror->text()=="old" && root->item("derived").asText()=="old" && stored()=="old" && form.hasUnsavedChanges());
    assert(events()==QStringList{"change:new:old"});
    root->assign("Dirty",VbaValue::logical(false));
    assert(events()==QStringList({"change:new:old","before:new:new","after:new:new"}));
    assert(stored()=="new" && mirror->text()=="new" && editor->member("Value",{}).asText()=="new");
    clear(); root->assign("Tag",VbaValue::string("block")); editor->assign("Text",VbaValue::string("blocked"));
    int error=0; try { root->assign("Dirty",VbaValue::logical(false)); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
    assert(error==2501 && stored()=="new" && mirror->text()=="new");
    assert(editor->member("Text",{}).asText()=="blocked" && editor->member("Value",{}).asText()=="new");
    root->assign("Tag",VbaValue::string("allow")); root->assign("Dirty",VbaValue::logical(false));
    assert(stored()=="blocked" && mirror->text()=="blocked");
    clear(); editor->assign("Text",VbaValue::string("pending"));
    editor->assign("Value",VbaValue::string("assigned"));
    assert(events()==QStringList{"change:pending:blocked"});
    assert(editor->member("Text",{}).asText()=="assigned" && editor->member("Value",{}).asText()=="assigned");
    QTest::keyClicks(line,"x");
    assert(editor->member("Text",{}).asText()=="assignedx" && editor->member("Value",{}).asText()=="assigned");
    QTest::keyClick(line,Qt::Key_Escape);
    assert(editor->member("Text",{}).asText()=="assigned" && editor->member("Value",{}).asText()=="assigned");
    root->member("Undo",{}); assert(stored()=="blocked" && line->text()=="blocked");
    editor->assign("Value",VbaValue::string("unsaved")); editor->assign("Text",VbaValue::string("draft"));
    assert(root->item("derived").asText()=="unsaved");
    root->member("Undo",{}); assert(root->item("derived").asText()=="blocked");
    clear(); line->setFocus(); editor->assign("Text",VbaValue::string("focus")); mirror->setFocus(); QApplication::processEvents();
    assert(editor->member("Value",{}).asText()=="focus" && stored()=="blocked");
    error=0; try { editor->member("Text",{}); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==2185);
    line->setFocus(); QApplication::processEvents();
    error=0; try { editor->assign("Text",VbaValue{}); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==94);
    error=0; try { root->objectMember("button",{}).object->member("Text",{}); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==438);
    root->member("Undo",{}); selector->setCurrentIndex(0); line->setFocus(); clear();
    editor->assign("Text",VbaValue::string("fresh"));
    assert(editor->member("Value",{}).kind==VbaValue::Kind::Null && events()==QStringList{"change:fresh:NULL"});
    root->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT value FROM records WHERE id=2") && sql.next() && sql.value(0).toString()=="fresh"); sql.finish();
    auto combo=root->objectMember("combo",{}).object;
    auto* comboWidget=form.findChild<QComboBox*>("access-control-combo"); assert(comboWidget && comboWidget->lineEdit());
    comboWidget->lineEdit()->setFocus(); QApplication::processEvents(); clear();
    combo->assign("Text",VbaValue::string("combo"));
    assert(combo->member("Value",{}).asText()=="fresh" && line->text()=="fresh");
    assert(events()==QStringList{"combo_change:combo:fresh"});
    root->assign("Tag",VbaValue::string("block")); error=0;
    try { root->assign("Dirty",VbaValue::logical(false)); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
    assert(error==2501 && combo->member("Value",{}).asText()=="fresh");
    root->assign("Tag",VbaValue::string("allow")); clear();
    line->setFocus(); QApplication::processEvents();
    assert(events()==QStringList({"combo_before:combo:combo","combo_after:combo:combo"}));
    assert(combo->member("Value",{}).asText()=="combo" && line->text()=="combo");
    root->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT value FROM records WHERE id=2") && sql.next() && sql.value(0).toString()=="combo"); sql.finish();
    clear(); root->assign("Tag",VbaValue::string("cascade")); editor->assign("Text",VbaValue::string("trigger"));
    assert(events()==QStringList({"change:trigger:combo","change:done:combo"}));
    assert(editor->member("Text",{}).asText()=="done" && editor->member("Value",{}).asText()=="combo");
    root->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT value FROM records WHERE id=2") && sql.next() && sql.value(0).toString()=="done"); sql.finish();
    assert(form.close());
}

void testFormUndoEvent() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","form-undo-event");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE undo_rows(id INTEGER PRIMARY KEY AUTOINCREMENT,qty INTEGER)"));
    assert(sql.exec("INSERT INTO undo_rows(qty) VALUES(10)"));
    assert(sql.exec("CREATE TABLE undo_trace(event TEXT,qty INTEGER)"));sql.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="undo_rows"
OnUndo ="[Event Procedure]"
BeforeUpdate ="[Event Procedure]"
AfterUpdate ="[Event Procedure]"
Begin Section
Begin TextBox
Name ="qty"
ControlSource ="qty"
Width =1600
Height =300
End
Begin ComboBox
Name ="choice"
ControlSource ="qty"
OnUndo ="[Event Procedure]"
Top =400
Width =1600
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(Private Sub choice_Undo(Cancel As Integer)
If Me.Tag = "deny" Then Cancel = True
End Sub
Private Sub Form_Undo(Cancel As Integer)
CurrentDb.Execute "INSERT INTO undo_trace VALUES('undo'," & Me.qty & ")"
If Me.Tag = "deny" Then Cancel = True
End Sub
Private Sub Form_BeforeUpdate(Cancel As Integer)
If Me.Tag = "before" Then Me.Undo
End Sub
Private Sub Form_AfterUpdate()
CurrentDb.Execute "INSERT INTO undo_trace VALUES('saved'," & Me.qty & ")"
End Sub
Sub UndoNow()
Me.Undo
End Sub
Sub DisableUndo()
If Me.OnUndo <> "[Event Procedure]" Or Me.choice.OnUndo <> "[Event Procedure]" Then Err.Raise 5
Me.OnUndo = ""
Me.choice.OnUndo = ""
End Sub
Sub EnableUndo()
Me.OnUndo = "[Event Procedure]"
Me.choice.OnUndo = "[Event Procedure]"
End Sub
)VBA";
    AccessFormPreview preview("Undo form",source,code,db);preview.show();QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto qty=root->objectMember("qty",{}).object;
    const auto count=[&](const QString& query){assert(sql.exec(query)&&sql.next());const auto n=sql.value(0).toInt();sql.finish();return n;};
    std::vector<VbaValue> args;
    root->assign("Tag",VbaValue::string("deny"));qty->assign("Value",VbaValue::longInteger(20));
    assert(preview.executeProcedure("UndoNow",args).status==VbaExecutionStatus::Completed);
    assert(root->item("qty").asNumber()==20&&preview.hasUnsavedChanges()&&count("SELECT count(*) FROM undo_trace WHERE event='undo' AND qty=20")==1);
    root->assign("Tag",VbaValue::string("allow"));root->member("Undo",{});
    assert(root->item("qty").asNumber()==10&&!preview.hasUnsavedChanges()&&count("SELECT count(*) FROM undo_trace WHERE event='undo' AND qty=20")==2);
    root->member("Undo",{});assert(count("SELECT count(*) FROM undo_trace")==2);
    // BeforeUpdate may undo the form. No SQL record write or
    // AfterUpdate may follow, even on a formerly dirty new record.
    root->assign("Tag",VbaValue::string("before"));
    qty->assign("Value",VbaValue::longInteger(30));root->assign("Dirty",VbaValue::logical(false));
    assert(root->item("qty").asNumber()==10&&!preview.hasUnsavedChanges()&&count("SELECT qty FROM undo_rows WHERE id=1")==10);
    auto* selector=preview.findChild<QComboBox*>("access-record-selector");assert(selector);selector->setCurrentIndex(0);
    qty->assign("Value",VbaValue::longInteger(40));root->assign("Dirty",VbaValue::logical(false));
    assert(!preview.hasUnsavedChanges()&&root->item("qty").kind==VbaValue::Kind::Null&&count("SELECT count(*) FROM undo_rows")==1);
    assert(count("SELECT seq FROM sqlite_sequence WHERE name='undo_rows'")==1&&count("SELECT count(*) FROM undo_trace WHERE event='saved'")==0&&count("SELECT count(*) FROM undo_trace")==4);
    selector->setCurrentIndex(1);
    auto* choice=preview.findChild<QComboBox*>("access-control-choice");assert(choice&&choice->lineEdit());
    QApplication::setActiveWindow(&preview);choice->lineEdit()->setFocus();QApplication::processEvents();
    auto choiceObject=root->objectMember("choice",{}).object;
    root->assign("Tag",VbaValue::string("deny"));choiceObject->assign("Text",VbaValue::string("55"));
    choiceObject->member("Undo",{});assert(preview.eventResult("control:choice:Undo")&&preview.eventResult("control:choice:Undo")->cancelled&&choice->lineEdit()->text()=="55"&&preview.hasUnsavedChanges());
    root->assign("Tag",VbaValue::string("allow"));choiceObject->member("Undo",{});
    assert(!preview.eventResult("control:choice:Undo")->cancelled&&root->item("qty").asNumber()==10&&!preview.hasUnsavedChanges()&&count("SELECT qty FROM undo_rows WHERE id=1")==10);
    const auto disable=preview.executeProcedure("DisableUndo",args);if(disable.status!=VbaExecutionStatus::Completed)std::cerr<<"DisableUndo error="<<disable.errorNumber<<" line="<<disable.line<<" "<<disable.explanation<<"\n";
    assert(disable.status==VbaExecutionStatus::Completed);
    assert(root->member("OnUndo",{}).asText().empty()&&choiceObject->member("OnUndo",{}).asText().empty());
    root->assign("Tag",VbaValue::string("deny"));choiceObject->assign("Text",VbaValue::string("66"));choiceObject->member("Undo",{});
    assert(choice->lineEdit()->text()=="10"&&!preview.hasUnsavedChanges());
    qty->assign("Value",VbaValue::longInteger(70));root->member("Undo",{});
    assert(root->item("qty").asNumber()==10&&!preview.hasUnsavedChanges()&&count("SELECT count(*) FROM undo_trace")==4);
    assert(preview.executeProcedure("EnableUndo",args).status==VbaExecutionStatus::Completed);
    assert(root->member("OnUndo",{}).asText()=="[Event Procedure]"&&choiceObject->member("OnUndo",{}).asText()=="[Event Procedure]");
    int invalid=0;try{root->assign("OnUndo",VbaValue{});}catch(const VbaRuntimeError& error){invalid=error.number;}
    assert(invalid==94&&root->member("OnUndo",{}).asText()=="[Event Procedure]"&&!preview.hasUnsavedChanges());
    assert(preview.close());
}

void testControlUndo() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","control-undo-events"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,value TEXT,other TEXT,price REAL)"));
    assert(sql.exec("INSERT INTO records VALUES(1,'old','original',1.2345)"));
    assert(sql.exec("CREATE TABLE trace(event TEXT,oldvalue TEXT,newvalue TEXT)"));
    const QByteArray layout=R"FORM(Begin Form
RecordSource ="records"
AfterUpdate ="[Event Procedure]"
Begin Section
Begin TextBox
Name ="editor"
ControlSource ="value"
OnChange ="[Event Procedure]"
BeforeUpdate ="[Event Procedure]"
AfterUpdate ="[Event Procedure]"
End
Begin TextBox
Name ="other"
ControlSource ="other"
Top =400
End
Begin TextBox
Name ="price"
ControlSource ="price"
Top =800
End
Begin ComboBox
Name ="combo"
ControlSource ="value"
Top =1200
End
Begin TextBox
Name ="unbound"
Top =1600
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub editor_Change()
If Me.Tag="undo_change" Then Me.editor.Undo
End Sub
Sub editor_BeforeUpdate(Cancel As Integer)
CurrentDb.Execute "INSERT INTO trace VALUES('before','" & Nz(Me.editor.OldValue,"NULL") & "','" & Nz(Me.editor.Value,"NULL") & "')"
If Me.Tag="undo_before" Then Me.editor.Undo
If Me.Tag="set_value" Then Me.editor.Value="invalid"
If Me.Tag="set_text" Then Me.editor.Text="invalid"
If Me.Tag="set_selection" Then Me.editor.SelText="invalid"
End Sub
Sub editor_AfterUpdate()
CurrentDb.Execute "INSERT INTO trace VALUES('control_after','" & Nz(Me.editor.OldValue,"NULL") & "','" & Nz(Me.editor.Value,"NULL") & "')"
If Me.Tag="after_assign" Then Me.editor.Value="after"
If Me.Tag="after_text" Then
Me.Tag="allow"
Me.editor.Text="followup"
End If
End Sub
Sub Form_AfterUpdate()
CurrentDb.Execute "INSERT INTO trace VALUES('form_after','" & Nz(Me.editor.OldValue,"NULL") & "','" & Nz(Me.editor.Value,"NULL") & "')"
End Sub
)VBA";
    AccessFormPreview form("control undo",layout,code,db); form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents();
    auto root=makePreviewFormObject(form),editor=root->objectMember("editor",{}).object;
    auto price=root->objectMember("price",{}).object,combo=root->objectMember("combo",{}).object;
    auto* line=form.findChild<QLineEdit*>("access-control-editor");
    auto* comboWidget=form.findChild<QComboBox*>("access-control-combo");
    auto* selector=form.findChild<QComboBox*>("access-record-selector"); assert(line && comboWidget && selector);
    const auto stored=[&] { assert(sql.exec("SELECT value FROM records WHERE id=1") && sql.next()); const auto out=sql.value(0).toString(); sql.finish(); return out; };
    const auto events=[&] { QStringList out; assert(sql.exec("SELECT event,oldvalue,newvalue FROM trace ORDER BY rowid")); while(sql.next()) out<<sql.value(0).toString()+":"+sql.value(1).toString()+":"+sql.value(2).toString(); sql.finish(); return out; };
    const auto clear=[&] { assert(sql.exec("DELETE FROM trace")); };
    assert(editor->member("OldValue",{}).asText()=="old");
    assert(price->member("OldValue",{}).kind==VbaValue::Kind::Number && price->member("OldValue",{}).asNumber()==1.2345);
    editor->assign("Value",VbaValue::string("programmatic")); root->assignItem("other",VbaValue::string("changed"));
    assert(editor->member("OldValue",{}).asText()=="old");
    line->setFocus(); editor->assign("Text",VbaValue::string("draft")); editor->member("Undo",{});
    assert(line->text()=="programmatic" && root->item("other").asText()=="changed" && form.hasUnsavedChanges() && stored()=="old");
    root->assign("Tag",VbaValue::string("undo_change")); editor->assign("Text",VbaValue::string("discard"));
    assert(line->text()=="programmatic" && root->item("other").asText()=="changed");
    root->assign("Tag",VbaValue::string("allow")); clear(); root->assign("Dirty",VbaValue::logical(false));
    assert(stored()=="programmatic" && events()==QStringList{"form_after:old:programmatic"});
    assert(editor->member("OldValue",{}).asText()=="programmatic");
    clear(); root->assign("Tag",VbaValue::string("undo_before")); editor->assign("Text",VbaValue::string("discard"));
    root->assign("Dirty",VbaValue::logical(false));
    assert(!form.hasUnsavedChanges() && line->text()=="programmatic" && events()==QStringList{"before:programmatic:discard"});
    for (const auto* mode:{"set_value","set_text","set_selection"}) {
        clear(); root->assign("Tag",VbaValue::string(mode)); editor->assign("Text",VbaValue::string("draft"));
        if (QString::fromLatin1(mode)=="set_text") {
            auto* other=form.findChild<QLineEdit*>("access-control-other"); assert(other); other->setFocus(); QApplication::processEvents();
            const auto focusResult=form.eventResult("control:editor:BeforeUpdate"); assert(focusResult && focusResult->errorNumber==2115);
        }
        int error=0; try { root->assign("Dirty",VbaValue::logical(false)); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
        const auto result=form.eventResult("control:editor:BeforeUpdate");
        assert(error==2501 && result && result->errorNumber==2115 && line->text()=="draft" && stored()=="programmatic");
        root->member("Undo",{});
    }
    clear(); root->assign("Tag",VbaValue::string("after_assign")); editor->assign("Text",VbaValue::string("updated"));
    root->assign("Dirty",VbaValue::logical(false));
    assert(events()==QStringList({"before:programmatic:updated","control_after:programmatic:updated","form_after:programmatic:after"}));
    assert(stored()=="after" && editor->member("OldValue",{}).asText()=="after");
    comboWidget->lineEdit()->setFocus(); QApplication::processEvents(); combo->assign("Text",VbaValue::string("draft")); combo->member("Undo",{});
    assert(combo->member("Value",{}).asText()=="after" && combo->member("OldValue",{}).asText()=="after" && !form.hasUnsavedChanges());
    line->setFocus(); QApplication::processEvents(); root->assign("Tag",VbaValue::string("after_text"));
    editor->assign("Text",VbaValue::string("trigger"));
    int retryError=0; try { root->assign("Dirty",VbaValue::logical(false)); } catch(const linaccess::VbaRuntimeError& failure) { retryError=failure.number; }
    assert(retryError==2501 && stored()=="after" && editor->member("Value",{}).asText()=="trigger");
    assert(editor->member("Text",{}).asText()=="followup" && form.hasUnsavedChanges());
    root->assign("Dirty",VbaValue::logical(false));
    assert(stored()=="followup" && editor->member("OldValue",{}).asText()=="followup");
    int error=0; try { editor->assign("OldValue",VbaValue::string("bad")); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==383);
    error=0; try { root->objectMember("unbound",{}).object->member("OldValue",{}); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==3251);
    selector->setCurrentIndex(0); line->setFocus(); QApplication::processEvents(); clear(); root->assign("Tag",VbaValue::string("allow"));
    assert(editor->member("OldValue",{}).kind==VbaValue::Kind::Null && price->member("OldValue",{}).kind==VbaValue::Kind::Null);
    editor->assign("Text",VbaValue::string("fresh")); root->assign("Dirty",VbaValue::logical(false));
    assert(events()==QStringList({"before:NULL:fresh","control_after:NULL:fresh","form_after:NULL:fresh"}));
    assert(editor->member("OldValue",{}).asText()=="fresh");
    assert(sql.exec("SELECT value FROM records WHERE id=2") && sql.next() && sql.value(0).toString()=="fresh"); sql.finish();
    assert(form.close());
}

void testWorkspaceEvents() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","workspace-button-events"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE balances(id INTEGER PRIMARY KEY,amount INTEGER)"));
    assert(sql.exec("INSERT INTO balances VALUES(1,100),(2,200)"));
    const QByteArray layout=R"FORM(Begin Form
RecordSource ="balances"
Begin Section
Begin TextBox
Name ="amount"
ControlSource ="amount"
End
Begin TextBox
Name ="lastError"
Top =400
End
Begin TextBox
Name ="branch"
Top =800
End
Begin CommandButton
Name ="Transfer"
OnClick ="[Event Procedure]"
Top =1200
End
End
End
)FORM";
    const QByteArray code=R"VBA(Option Compare Text
Sub Transfer_Click()
Dim session As DAO.Workspace
Set session=DBEngine(0)
If Me.Tag="rollback" Then
Set session=Application.DBEngine.Workspaces(0)
Me!branch=1
ElseIf Me.Tag="fail" Then
Set session=DBEngine.Workspaces.Item(0)
Me!branch=2
Else
Me!branch=3
End If
If Not (Application.DBEngine Is DBEngine) Then Err.Raise 5
If Not (DBEngine(0)(0) Is DBEngine(0)(0)) Then Err.Raise 5
Me!lastError=0
On Error GoTo failed
session.BeginTrans
Dim movement As Long
movement=1
Do Until movement>2
Select Case movement
Case 1
CurrentDb.Execute "UPDATE balances SET amount=amount-10 WHERE id=1",dbFailOnError
Case Else
CurrentDb.Execute "UPDATE balances SET amount=amount+10 WHERE id=2",dbFailOnError
End Select
movement=movement+1
Loop
If Me.Tag="fail" Then CurrentDb.Execute "INSERT INTO balances VALUES(1,5)",dbFailOnError
Select Case Me.Tag
Case "rollback"
session.Rollback
Case Else
session.CommitTrans
End Select
Me.Requery
Exit Sub
failed:
Me!lastError=Err.Number
session.Rollback
Me.Requery
End Sub)VBA";
    AccessFormPreview form("workspace events",layout,code,db); form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents();
    auto root=makePreviewFormObject(form); auto* button=form.findChild<QPushButton*>("access-control-Transfer"); assert(button);
    const auto amount=[&](int id) { sql.prepare("SELECT amount FROM balances WHERE id=?"); sql.addBindValue(id); assert(sql.exec() && sql.next()); const auto value=sql.value(0).toInt(); sql.finish(); return value; };
    button->click(); assert(amount(1)==90 && amount(2)==210 && root->item("amount").asNumber()==90 && root->item("lastError").asNumber()==0 && root->item("branch").asNumber()==3);
    root->assign("Tag",VbaValue::string("ROLLBACK")); button->click();
    assert(amount(1)==90 && amount(2)==210 && root->item("amount").asNumber()==90 && root->item("branch").asNumber()==1);
    root->assign("Tag",VbaValue::string("fail")); button->click();
    assert(amount(1)==90 && amount(2)==210 && root->item("amount").asNumber()==90 && root->item("lastError").asNumber()==3022 && root->item("branch").asNumber()==2);
    assert(form.close());
}

void testImportedControlStates() {
    using linaccess::VbaValue;
    const auto defaults=linaccess::parseAccessFormLayout(R"FORM(Begin Form
AllowAdditions =NotDefault
AllowDeletions =NotDefault
Modal =NotDefault
KeyPreview =NotDefault
FilterOnLoad =NotDefault
Begin
Begin TextBox
Visible =NotDefault
Locked =NotDefault
End
End
Begin Section
Begin TextBox
Name ="actual"
End
End
End
)FORM");
    assert(!defaults.allowAdditions && !defaults.allowDeletions && defaults.modal && defaults.keyPreview && defaults.filterOnLoad);
    // The unnamed template still never creates an extra control. Locked
    // now inherits its supported template state; the unrelated Visible
    // template behavior is unchanged by this package.
    assert(defaults.controls.size()==1 && defaults.controls[0].visible && defaults.controls[0].locked);
    auto db=QSqlDatabase::addDatabase("QSQLITE","imported-control-states"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,value TEXT)")); assert(sql.exec("INSERT INTO records VALUES(1,'alpha'),(2,'beta')"));
    const QByteArray layout=R"FORM(Begin Form
RecordSource ="records"
Begin Section
Begin TextBox
Name ="last"
TabIndex =6
Top =2400
End
Begin TextBox
Name ="second"
TabIndex =2
Top =800
End
Begin TextBox
Name ="hidden"
Visible =NotDefault
TabIndex =4
Top =1600
End
Begin TextBox
Name ="first"
ControlSource ="value"
TabIndex =0
End
Begin TextBox
Name ="disabled"
Enabled =NotDefault
TabIndex =5
Top =2000
End
Begin TextBox
Name ="skip"
TabStop =NotDefault
TabIndex =1
Top =400
End
Begin TextBox
Name ="locked"
ControlSource ="value"
Locked =NotDefault
TabIndex =3
Top =1200
End
End
End
)FORM";
    const QByteArray code="Sub FocusHidden()\nMe.hidden.SetFocus\nEnd Sub\nSub FocusDisabled()\nMe.disabled.SetFocus\nEnd Sub\nSub InvalidVisible()\nMe.hidden.Visible=Null\nEnd Sub\nSub Reorder()\nMe.last.TabIndex=0\nEnd Sub\n";
    AccessFormPreview form("control states",layout,code,db); form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents();
    auto root=makePreviewFormObject(form);
    const auto object=[&](const char* name) { return root->objectMember(name,{}).object; };
    const auto editor=[&](const char* name) { auto* line=form.findChild<QLineEdit*>(QString("access-control-")+name); assert(line); return line; };
    auto* first=editor("first"); auto* second=editor("second"); auto* locked=editor("locked");
    auto* selector=form.findChild<QComboBox*>("access-record-selector"); assert(selector);
    assert(!editor("hidden")->isVisible() && !editor("disabled")->isEnabled() && locked->isEnabled() && locked->isReadOnly());
    assert(!object("skip")->member("TabStop",{}).truthy() && object("last")->member("TabIndex",{}).asNumber()==6);
    std::vector<VbaValue> noArguments;
    assert(form.executeProcedure("FocusHidden",noArguments).errorNumber==2110);
    assert(form.executeProcedure("FocusDisabled",noArguments).errorNumber==2110);
    assert(form.executeProcedure("InvalidVisible",noArguments).errorNumber==94 && !editor("hidden")->isVisible());
    first->setFocus(); QTest::keyClick(first,Qt::Key_Tab); assert(second->hasFocus());
    QTest::keyClick(second,Qt::Key_Backtab,Qt::ShiftModifier); assert(first->hasFocus());
    first->selectAll(); QTest::keyClicks(first,"changed"); QTest::keyClick(first,Qt::Key_Tab);
    assert(second->hasFocus() && locked->text()=="changed"); root->assign("Dirty",VbaValue::logical(false));
    locked->setFocus(); QTest::keyClicks(locked,"X"); assert(locked->text()=="changed" && !form.hasUnsavedChanges());
    object("locked")->assign("Value",VbaValue::string("programmatic")); root->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT value FROM records WHERE id=1") && sql.next() && sql.value(0).toString()=="programmatic"); sql.finish();
    object("first")->assign("Enabled",VbaValue::logical(false)); selector->setCurrentIndex(2);
    assert(!first->isEnabled() && first->text()=="beta");
    object("first")->assign("Enabled",VbaValue::logical(true)); object("first")->assign("Locked",VbaValue::logical(true)); selector->setCurrentIndex(1);
    assert(first->isEnabled() && first->isReadOnly() && object("first")->member("Locked",{}).truthy());
    object("first")->assign("Locked",VbaValue::logical(false)); object("hidden")->assign("Visible",VbaValue::logical(true)); selector->setCurrentIndex(2);
    assert(!first->isReadOnly() && editor("hidden")->isVisible());
    object("skip")->assign("TabStop",VbaValue::logical(true)); first->setFocus(); QTest::keyClick(first,Qt::Key_Tab); assert(editor("skip")->hasFocus());
    object("skip")->assign("TabStop",VbaValue::logical(false)); selector->setCurrentIndex(1);
    assert(!object("skip")->member("TabStop",{}).truthy());
    first->setFocus(); assert(form.executeProcedure("Reorder",noArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(object("last")->member("TabIndex",{}).asNumber()==0 && object("second")->member("TabIndex",{}).asNumber()==3 && first->hasFocus());
    QTest::keyClick(first,Qt::Key_Backtab,Qt::ShiftModifier); assert(editor("last")->hasFocus());
    QTest::keyClick(editor("last"),Qt::Key_Tab); assert(first->hasFocus());
    object("last")->assign("TabIndex",VbaValue::numeric(6)); QTest::keyClick(first,Qt::Key_Tab); assert(second->hasFocus());
    for(const auto& [value,expected]:std::vector<std::pair<VbaValue,int>>{{VbaValue::numeric(-1),5},{VbaValue::numeric(7),5},{VbaValue::numeric(32768),6},{VbaValue{},94}}) {
        int error=0; try { object("last")->assign("TabIndex",value); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
        assert(error==expected && object("last")->member("TabIndex",{}).asNumber()==6);
    }
    assert(!form.hasUnsavedChanges());
    assert(form.close());
    assert(sql.exec("CREATE TABLE readonly_records(id INTEGER PRIMARY KEY,flag INTEGER,pick INTEGER)"));
    assert(sql.exec("INSERT INTO readonly_records VALUES(1,0,1)"));
    const QByteArray readonlyLayout=R"FORM(Begin Form
RecordSource ="SELECT * FROM readonly_records"
Begin Section
Begin CheckBox
Name ="flag"
ControlSource ="flag"
End
Begin ComboBox
Name ="pick"
ControlSource ="pick"
Top =400
End
Begin OptionGroup
Name ="group"
ControlSource ="pick"
Top =800
Begin
Begin OptionButton
Name ="one"
OptionValue =1
Top =850
End
Begin OptionButton
Name ="two"
OptionValue =2
Top =1200
End
End
End
End
End
)FORM";
    AccessFormPreview readonlyForm("readonly states",readonlyLayout,{},db); readonlyForm.show(); QApplication::setActiveWindow(&readonlyForm); QApplication::processEvents();
    auto readonlyRoot=makePreviewFormObject(readonlyForm);
    auto* box=readonlyForm.findChild<QCheckBox*>("access-control-flag");
    auto* combo=readonlyForm.findChild<QComboBox*>("access-control-pick");
    auto* one=readonlyForm.findChild<QAbstractButton*>("access-control-one"); auto* two=readonlyForm.findChild<QAbstractButton*>("access-control-two");
    assert(box && combo && one && two && box->isEnabled() && combo->isEnabled() && combo->lineEdit()->isReadOnly());
    box->click(); two->click(); assert(!box->isChecked() && one->isChecked() && !two->isChecked());
    const auto previous=combo->currentText(); QTest::keyClick(combo,Qt::Key_Down); assert(combo->currentText()==previous);
    int error=0; try { readonlyRoot->objectMember("pick",{}).object->member("Dropdown",{}); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==2448);
    error=0; try { readonlyRoot->assignItem("flag",VbaValue::logical(true)); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==2448);
    assert(!readonlyForm.hasUnsavedChanges()); assert(readonlyForm.close());
}

void testOriginalTabOrder(const QDir& directory,const QJsonArray& objects,QSqlDatabase db) {
    int checked=0;
    for (const auto& item:objects) {
        const auto artifact=item.toObject(); if (artifact["kind"]!="form") continue;
        QFile input(directory.filePath(artifact["file"].toString())); assert(input.open(QIODevice::ReadOnly)); const auto bytes=input.readAll();
        assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1().toLower());
        const auto layout=linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(bytes));
        AccessFormPreview form(artifact["name"].toString(),bytes,{},db); form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents();
        struct Entry { QWidget* widget; QString section; int index; };
        QVector<Entry> entries; bool flat=true;
        for (const auto& control:layout.controls) {
            auto* widget=form.findChild<QWidget*>("access-control-"+control.name);
            if (!widget || !widget->isVisible() || !widget->isEnabled() || !(widget->focusPolicy()&Qt::TabFocus)) continue;
            if (!qobject_cast<QLineEdit*>(widget) && !qobject_cast<QComboBox*>(widget) && !qobject_cast<QPushButton*>(widget) && !qobject_cast<QCheckBox*>(widget)) { flat=false; break; }
            entries.append({widget,control.section,control.tabIndex});
        }
        if (!flat || entries.size()<3) { assert(form.close()); continue; }
        const auto section=[](const QString& name) { return name=="FormHeader" ? 0 : name=="FormFooter" ? 2 : 1; };
        std::stable_sort(entries.begin(),entries.end(),[&](const auto& a,const auto& b) { return section(a.section)!=section(b.section) ? section(a.section)<section(b.section) : a.index<b.index; });
        bool distinct=false; for(int i=1;i<entries.size();++i) if(entries[i].index!=entries[0].index) distinct=true;
        if (!distinct) { assert(form.close()); continue; }
        const auto focused=[](QWidget* widget) { if(auto* combo=qobject_cast<QComboBox*>(widget)) return combo->hasFocus() || (combo->lineEdit() && combo->lineEdit()->hasFocus()); return widget->hasFocus(); };
        entries[0].widget->setFocus(); QApplication::processEvents(); assert(focused(entries[0].widget));
        const int steps=std::min<int>(entries.size()-1,4);
        for(int index=1;index<=steps;++index) { assert(QApplication::focusWidget()); QTest::keyClick(QApplication::focusWidget(),Qt::Key_Tab); assert(focused(entries[index].widget)); }
        for(int index=steps-1;index>=0;--index) { QTest::keyClick(QApplication::focusWidget(),Qt::Key_Backtab,Qt::ShiftModifier); assert(focused(entries[index].widget)); }
        assert(form.close()); ++checked;
        std::cout<<"Original imported tab traversal: flat layouts="<<checked<<", forward/backward steps="<<steps*2<<"\n";
        break;
    }
    assert(checked==1);
}

void testPasswordMask() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","password-mask"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,value TEXT)")); assert(sql.exec("INSERT INTO records VALUES(1,'probe'),(2,NULL)"));
    const QByteArray layout=R"FORM(Begin Form
RecordSource ="records"
Begin Section
Begin TextBox
Name ="masked"
ControlSource ="value"
InputMask ="Password"
End
Begin TextBox
Name ="unsupported"
InputMask ="00/00"
Top =400
End
End
End
)FORM";
    const QByteArray code="Sub Reveal()\nMe.masked.InputMask=\"\"\nEnd Sub\nSub Mask()\nMe.masked.InputMask=\"Password\"\nEnd Sub\n";
    AccessFormPreview form("mask",layout,code,db); form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents();
    auto root=makePreviewFormObject(form),masked=root->objectMember("masked",{}).object;
    auto* editor=form.findChild<QLineEdit*>("access-control-masked"); auto* unsupported=form.findChild<QLineEdit*>("access-control-unsupported");
    auto* selector=form.findChild<QComboBox*>("access-record-selector"); assert(editor && unsupported && selector);
    assert(editor->echoMode()==QLineEdit::Password && editor->text()=="probe" && editor->displayText()=="*****");
    assert(masked->member("InputMask",{}).asText()=="Password" && root->item("masked").asText()=="probe");
    assert(unsupported->isReadOnly() && !unsupported->toolTip().isEmpty());
    editor->setFocus(); editor->selectAll(); QTest::keyClicks(editor,"sample");
    assert(editor->displayText()=="******" && masked->member("Text",{}).asText()=="sample" && masked->member("Value",{}).asText()=="probe");
    root->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT value FROM records WHERE id=1") && sql.next() && sql.value(0).toString()=="sample"); sql.finish();
    std::vector<VbaValue> none; assert(form.executeProcedure("Reveal",none).status==linaccess::VbaExecutionStatus::Completed);
    assert(editor->echoMode()==QLineEdit::Normal && editor->displayText()=="sample" && !form.hasUnsavedChanges());
    assert(form.executeProcedure("Mask",none).status==linaccess::VbaExecutionStatus::Completed);
    assert(editor->echoMode()==QLineEdit::Password && editor->displayText()=="******");
    QTemporaryDir output; assert(output.isValid()); const auto pdf=output.filePath("masked.pdf"); assert(form.exportLayoutPdf(pdf));
    QFile exported(pdf); assert(exported.open(QIODevice::ReadOnly) && exported.read(5)=="%PDF-");
    for (const auto& value:std::vector<VbaValue>{VbaValue{},VbaValue::string("00/00")}) {
        int error=0; try { masked->assign("InputMask",value); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
        assert(error==(value.kind==VbaValue::Kind::Null ? 94 : 3251) && editor->echoMode()==QLineEdit::Password && editor->displayText()=="******");
    }
    masked->assign("Value",VbaValue::string("A😀Z")); root->assign("Dirty",VbaValue::logical(false));
    assert(editor->text()==QString::fromUtf8("A😀Z") && !editor->displayText().contains(QString::fromUtf8("😀")));
    selector->setCurrentIndex(2); assert(editor->echoMode()==QLineEdit::Password && editor->displayText().isEmpty() && masked->member("Value",{}).kind==VbaValue::Kind::Null);
    selector->setCurrentIndex(1); assert(editor->echoMode()==QLineEdit::Password && root->item("masked").asText()=="A😀Z");
    assert(form.close());
}

void testOriginalPasswordMask(const QDir& directory,const QJsonArray& objects) {
    int checked=0;
    auto db=QSqlDatabase::addDatabase("QSQLITE","original-mask-rendering"); db.setDatabaseName(":memory:"); assert(db.open());
    for (const auto& entry:objects) {
        const auto artifact=entry.toObject(); if (artifact["kind"]!="form") continue;
        QFile input(directory.filePath(artifact["file"].toString())); assert(input.open(QIODevice::ReadOnly)); const auto bytes=input.readAll();
        assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1().toLower());
        const auto layout=linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(bytes));
        for (const auto& control:layout.controls) if (control.type=="TextBox" && control.inputMask.compare("Password",Qt::CaseInsensitive)==0) {
            // No original table data or credential is loaded; only synthetic echo input.
            AccessFormPreview form(artifact["name"].toString(),bytes,{},db);
            auto* editor=form.findChild<QLineEdit*>("access-control-"+control.name); assert(editor && editor->echoMode()==QLineEdit::Password);
            editor->setText("probe"); assert(editor->displayText()=="*****");
            assert(form.close()); ++checked;
        }
    }
    assert(checked==1);
}

void testFormCycle() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","form-tab-cycle"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,a TEXT,b TEXT)"));
    assert(sql.exec("INSERT INTO records VALUES(1,'a1','b1'),(2,'a2','b2')")); assert(sql.exec("CREATE TABLE trace(id INTEGER PRIMARY KEY,event TEXT)"));
    const QByteArray layout=R"FORM(Begin Form
RecordSource ="records"
Cycle =1
BeforeUpdate ="[Event Procedure]"
AfterUpdate ="[Event Procedure]"
OnCurrent ="[Event Procedure]"
Begin Section
Begin TextBox
Name ="a"
ControlSource ="a"
TabIndex =0
BeforeUpdate ="[Event Procedure]"
AfterUpdate ="[Event Procedure]"
End
Begin TextBox
Name ="b"
ControlSource ="b"
TabIndex =1
BeforeUpdate ="[Event Procedure]"
AfterUpdate ="[Event Procedure]"
Top =400
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub a_BeforeUpdate(Cancel As Integer)
CurrentDb.Execute "INSERT INTO trace(event) VALUES('a_before')"
If Me.Tag="control_cancel" Then Cancel=1
End Sub
Sub a_AfterUpdate()
CurrentDb.Execute "INSERT INTO trace(event) VALUES('a_after')"
End Sub
Sub b_BeforeUpdate(Cancel As Integer)
CurrentDb.Execute "INSERT INTO trace(event) VALUES('b_before')"
If Me.Tag="control_cancel" Then Cancel=1
End Sub
Sub b_AfterUpdate()
CurrentDb.Execute "INSERT INTO trace(event) VALUES('b_after')"
If Me.Tag="handler_focus" Then Me.a.SetFocus
End Sub
Sub Form_BeforeUpdate(Cancel As Integer)
CurrentDb.Execute "INSERT INTO trace(event) VALUES('form_before')"
If Me.Tag="record_cancel" Then Cancel=1
End Sub
Sub Form_AfterUpdate()
CurrentDb.Execute "INSERT INTO trace(event) VALUES('form_after')"
End Sub
Sub Form_Current()
CurrentDb.Execute "INSERT INTO trace(event) VALUES('current')"
End Sub
Sub AllRecords()
Me.Cycle=0
End Sub
)VBA";
    AccessFormPreview form("tab cycle",layout,code,db); form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents();
    auto root=makePreviewFormObject(form); auto* a=form.findChild<QLineEdit*>("access-control-a"); auto* b=form.findChild<QLineEdit*>("access-control-b");
    auto* selector=form.findChild<QComboBox*>("access-record-selector"); assert(a && b && selector && selector->currentIndex()==1);
    const auto value=[&](int id) { sql.prepare("SELECT b FROM records WHERE id=?"); sql.addBindValue(id); assert(sql.exec() && sql.next()); const auto result=sql.value(0).toString(); sql.finish(); return result; };
    const auto count=[&] { assert(sql.exec("SELECT COUNT(*) FROM records") && sql.next()); const auto result=sql.value(0).toInt(); sql.finish(); return result; };
    const auto events=[&] { QStringList result; assert(sql.exec("SELECT event FROM trace ORDER BY id")); while(sql.next()) result<<sql.value(0).toString(); sql.finish(); return result; };
    const auto clear=[&] { assert(sql.exec("DELETE FROM trace")); };
    assert(root->member("Cycle",{}).asNumber()==1); b->setFocus(); b->selectAll(); QTest::keyClicks(b,"changed"); clear();
    QTest::keyClick(b,Qt::Key_Tab);
    assert(a->hasFocus() && selector->currentIndex()==1 && value(1)=="b1" && form.hasUnsavedChanges());
    assert(events()==QStringList({"b_before","b_after"})); root->assign("Dirty",VbaValue::logical(false)); assert(value(1)=="changed");
    std::vector<VbaValue> none; assert(form.executeProcedure("AllRecords",none).status==linaccess::VbaExecutionStatus::Completed && root->member("Cycle",{}).asNumber()==0);
    b->setFocus(); b->selectAll(); QTest::keyClicks(b,"row1"); clear(); QTest::keyClick(b,Qt::Key_Tab);
    assert(a->hasFocus() && selector->currentIndex()==2 && value(1)=="row1");
    assert(events()==QStringList({"b_before","b_after","form_before","form_after","current"}));
    clear(); QTest::keyClick(a,Qt::Key_Backtab,Qt::ShiftModifier); assert(b->hasFocus() && selector->currentIndex()==1 && events()==QStringList{"current"});
    a->setFocus(); QTest::keyClick(a,Qt::Key_Backtab,Qt::ShiftModifier); assert(a->hasFocus() && selector->currentIndex()==1);
    b->setFocus(); b->selectAll(); QTest::keyClicks(b,"blocked"); root->assign("Tag",VbaValue::string("control_cancel")); clear();
    QTest::keyClick(b,Qt::Key_Tab); assert(b->hasFocus() && b->text()=="blocked" && selector->currentIndex()==1 && value(1)=="row1");
    assert(events()==QStringList{"b_before"});
    root->assign("Tag",VbaValue::string("allow")); QTest::keyClick(b,Qt::Key_Tab); assert(a->hasFocus() && selector->currentIndex()==2 && value(1)=="blocked");
    b->setFocus(); b->selectAll(); QTest::keyClicks(b,"pending"); root->assign("Tag",VbaValue::string("record_cancel")); clear();
    QTest::keyClick(b,Qt::Key_Tab); assert(b->hasFocus() && selector->currentIndex()==2 && value(2)=="b2" && form.hasUnsavedChanges());
    assert(events()==QStringList({"b_before","b_after","form_before"}));
    root->assign("Tag",VbaValue::string("allow")); clear(); QTest::keyClick(b,Qt::Key_Tab);
    assert(a->hasFocus() && selector->currentIndex()==0 && value(2)=="pending" && root->member("NewRecord",{}).truthy());
    assert(events()==QStringList({"form_before","form_after","current"}));
    QTest::keyClicks(a,"new_a"); QTest::keyClick(a,Qt::Key_Tab); assert(b->hasFocus()); QTest::keyClicks(b,"new_b"); QTest::keyClick(b,Qt::Key_Tab);
    assert(a->hasFocus() && selector->currentIndex()==0 && count()==3 && value(3)=="new_b");
    b->setFocus(); clear(); QTest::keyClick(b,Qt::Key_Tab); assert(a->hasFocus() && selector->currentIndex()==0 && count()==3 && events().isEmpty());
    QTest::keyClick(a,Qt::Key_Backtab,Qt::ShiftModifier); assert(b->hasFocus() && selector->currentIndex()==3 && count()==3);
    root->assign("AllowAdditions",VbaValue::logical(false)); QTest::keyClick(b,Qt::Key_Tab); assert(b->hasFocus() && selector->currentIndex()==3 && count()==3);
    root->assign("Tag",VbaValue::string("handler_focus")); b->selectAll(); QTest::keyClicks(b,"focus_b"); QTest::keyClick(b,Qt::Key_Tab);
    assert(a->hasFocus() && selector->currentIndex()==3 && value(3)=="new_b" && form.hasUnsavedChanges()); root->member("Undo",{});
    root->assign("Tag",VbaValue::string("allow"));
    b->setFocus(); b->selectAll(); QTest::keyClicks(b,"hide_probe");
    auto bObject=root->objectMember("b",{}).object; bObject->assign("Visible",VbaValue::logical(false));
    assert(selector->currentIndex()==3 && value(3)=="new_b");
    bObject->assign("Visible",VbaValue::logical(true)); root->member("Undo",{});
    b->setFocus(); b->selectAll(); QTest::keyClicks(b,"disable_probe"); bObject->assign("Enabled",VbaValue::logical(false));
    assert(selector->currentIndex()==3 && value(3)=="new_b");
    bObject->assign("Enabled",VbaValue::logical(true)); root->member("Undo",{});
    for(const auto& [mode,expected]:std::vector<std::pair<VbaValue,int>>{{VbaValue{},94},{VbaValue::numeric(-1),5},{VbaValue::numeric(3),5},{VbaValue::numeric(2),3251}}) {
        int error=0; try { root->assign("Cycle",mode); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==expected && root->member("Cycle",{}).asNumber()==0);
    }
    assert(form.close());
    auto unboundLayout=layout; unboundLayout.replace("RecordSource =\"records\"",""); unboundLayout.replace("ControlSource =\"a\"",""); unboundLayout.replace("ControlSource =\"b\"",""); unboundLayout.replace("Cycle =1","Cycle =0");
    AccessFormPreview unbound("unbound tab",unboundLayout,{},db); unbound.show(); QApplication::setActiveWindow(&unbound); QApplication::processEvents();
    auto* first=unbound.findChild<QLineEdit*>("access-control-a"); auto* last=unbound.findChild<QLineEdit*>("access-control-b"); assert(first && last);
    last->setFocus(); QTest::keyClicks(last,"unbound"); QTest::keyClick(last,Qt::Key_Tab); assert(first->hasFocus() && !unbound.hasUnsavedChanges() && count()==3);
    assert(makePreviewFormObject(unbound)->item("b").asText()=="unbound"); assert(unbound.close());
}

void testCycleClose() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","tab-cycle-close"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,value TEXT)")); assert(sql.exec("INSERT INTO records VALUES(1,'old')"));
    assert(sql.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB)"));
    const QByteArray child=R"FORM(Begin Form
RecordSource ="records"
Begin Section
Begin TextBox
Name ="entry"
ControlSource ="value"
AfterUpdate ="[Event Procedure]"
End
End
End
)FORM";
    const QByteArray childCode="Sub entry_AfterUpdate()\nDoCmd.Close acForm,Me.Name\nMsgBox \"close probe\"\nEnd Sub\n";
    sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('form','cycle child',?)"); sql.addBindValue(child); assert(sql.exec());
    sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('vba','Form_cycle child',?)"); sql.addBindValue(childCode); assert(sql.exec()); sql.finish();
    AccessFormPreview caller("cycle caller","Begin Form\nBegin Section\nEnd\nEnd","Sub OpenChild()\nDoCmd.OpenForm \"cycle child\"\nEnd Sub\n",db);
    caller.show(); QApplication::setActiveWindow(&caller); QApplication::processEvents(); std::vector<VbaValue> none;
    assert(caller.executeProcedure("OpenChild",none).status==linaccess::VbaExecutionStatus::Completed);
    QPointer<AccessFormPreview> target;
    for (auto* widget:QApplication::topLevelWidgets()) if(auto* form=dynamic_cast<AccessFormPreview*>(widget);form && form!=&caller && form->objectName()=="access-form-preview-cycle child") target=form;
    if(!target) for (auto* widget:QApplication::topLevelWidgets()) if(auto* form=dynamic_cast<AccessFormPreview*>(widget);form && form!=&caller && form->findChild<QLineEdit*>("access-control-entry")) target=form;
    assert(target); QApplication::setActiveWindow(target); QApplication::processEvents();
    auto* entry=target->findChild<QLineEdit*>("access-control-entry"); assert(entry); entry->setFocus(); entry->selectAll(); QTest::keyClicks(entry,"closing");
    bool dialogSeen=false;
    QTimer::singleShot(0,&caller,[&] {
        for(auto* widget:QApplication::topLevelWidgets()) if(auto* box=qobject_cast<QMessageBox*>(widget)) {
            assert(target && !target->isVisible()); dialogSeen=true; box->accept(); return;
        }
        assert(false);
    });
    QTest::keyPress(entry,Qt::Key_Tab);
    assert(dialogSeen && QTest::qWaitFor([&] { return target.isNull(); },1500));
    assert(sql.exec("SELECT value FROM records WHERE id=1") && sql.next() && sql.value(0).toString()=="closing"); sql.finish();
    assert(sql.exec("SELECT COUNT(*) FROM records") && sql.next() && sql.value(0).toInt()==1); sql.finish();
    assert(caller.close());
}

void testControlFonts() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","control-fonts"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,value TEXT)"));
    assert(sql.exec("INSERT INTO records VALUES(1,'one'),(2,'two')"));
    const QByteArray source=R"FORM(Begin Form
RecordSource ="records"
Begin
Begin TextBox
FontName ="DejaVu Sans"
FontSize =11
FontWeight =400
FontItalic =0
End
Begin Label
FontName ="DejaVu Sans"
FontSize =10
FontWeight =700
FontItalic =NotDefault
End
Begin CommandButton
FontSize =13
FontWeight =600
End
Begin ComboBox
FontSize =12
FontUnderline =NotDefault
End
End
Begin Section
Begin TextBox
Name ="editor"
ControlSource ="value"
InputMask ="Password"
FontSize =18
FontItalic =NotDefault
Height =600
End
Begin TextBox
Name ="sibling"
ControlSource ="value"
Top =700
End
Begin Label
Name ="small"
Caption ="<b>A &amp; B</b>"
FontWeight =400
FontItalic =0
FontUnderline =NotDefault
Top =1100
Height =300
Width =4000
End
Begin Label
Name ="large"
Caption ="Sample"
FontSize =24
FontItalic =0
Top =1600
Height =900
Width =4000
End
Begin CommandButton
Name ="button"
OnClick ="[Event Procedure]"
Top =2600
Height =600
End
Begin ComboBox
Name ="combo"
Top =3300
Height =600
RowSourceType ="Value List"
RowSource ="one;two"
End
Begin Rectangle
Name ="shape"
FontSize =18
Left =8000
End
End
End
)FORM";
    auto layout=linaccess::parseAccessFormLayout(QString::fromUtf8(source)); assert(layout.controls.size()==7);
    assert(layout.controls[0].font.size==18 && layout.controls[1].font.size==11);
    assert(layout.controls[0].font.italic==true && layout.controls[1].font.italic==false);
    assert(layout.controls[2].font.weight==400 && layout.controls[3].font.weight==700);
    const QByteArray code=R"VBA(Sub button_Click()
Me!editor.FontSize=22
Me!editor.FontName="DejaVu Sans Mono"
Me!editor.FontWeight=600
If Me!editor.FontBold Then Err.Raise 5
Me!editor.FontBold=True
Me!editor.FontItalic=False
Me!editor.FontUnderline=True
Me!combo.FontSize=16
Me!combo.FontWeight=300
Me!combo.FontItalic=True
Me!combo.FontUnderline=False
Me!large.FontSize=28
Me!button.FontBold=True
Me.Tag=Me!editor.FontName & ":" & CStr(Me!editor.FontSize) & ":" & CStr(Me!editor.FontBold) & ":" & CStr(Me!editor.FontItalic) & ":" & CStr(Me!editor.FontUnderline)
End Sub
Sub FontError()
On Error Resume Next
Me!editor.FontSize=128
Me.Tag=CStr(Err.Number)
End Sub
)VBA";
    AccessFormPreview form("font regression",source,code,db); form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents();
    auto root=makePreviewFormObject(form);
    auto* editor=form.findChild<QLineEdit*>("access-control-editor"); auto* sibling=form.findChild<QLineEdit*>("access-control-sibling");
    auto* small=form.findChild<QLabel*>("access-control-small"); auto* large=form.findChild<QLabel*>("access-control-large");
    auto* button=form.findChild<QPushButton*>("access-control-button"); auto* combo=form.findChild<QComboBox*>("access-control-combo");
    auto* selector=form.findChild<QComboBox*>("access-record-selector"); assert(editor && sibling && small && large && button && combo && selector);
    assert(small->textFormat()==Qt::PlainText && small->text()=="<b>A &amp; B</b>");
    root->objectMember("small",{}).object->assign("Caption",VbaValue::string("Sample"));
    assert(editor->font().family()=="DejaVu Sans" && editor->font().pointSize()==18 && editor->font().italic());
    assert(sibling->font().pointSize()==11 && !sibling->font().italic());
    assert(small->font().pointSize()==10 && small->font().weight()==400 && small->font().underline() && !small->font().italic());
    assert(large->font().pointSize()==24 && large->font().weight()==700 && !large->font().italic());
    assert(button->font().pointSize()==13 && button->font().weight()==600);
    if (!(combo->font().pointSize()==12 && combo->font().underline() && combo->lineEdit()->font().pointSize()==12))
        std::cerr<<"Synthetic combo font: control size="<<combo->font().pointSize()<<", underline="<<combo->font().underline()<<", editor size="<<combo->lineEdit()->font().pointSize()<<"\n";
    assert(combo->font().pointSize()==12 && combo->font().underline() && combo->lineEdit()->font().pointSize()==12);
    root->objectMember("combo",{}).object->member("Requery",{});
    assert(combo->count()==2 && combo->view()->font().pointSize()==12 && combo->view()->font().underline());
    assert(combo->lineEdit()->font().pointSize()==12 && combo->lineEdit()->font().underline());
    assert(QFontMetricsF(large->font()).horizontalAdvance("Sample")>QFontMetricsF(small->font()).horizontalAdvance("Sample")*2);
    // Access captions are literal even when Qt would recognize rich text.
    auto labelObject=root->objectMember("small",{}).object;
    const auto labelFont=small->font();
    labelObject->assign("Caption",VbaValue::string("<b>A &amp; B</b>\nnext"));
    assert(small->textFormat()==Qt::PlainText && small->text()=="<b>A &amp; B</b>\nnext");
    assert(labelObject->member("Caption",{}).asText()=="<b>A &amp; B</b>\nnext" && small->font()==labelFont && !form.hasUnsavedChanges());
    labelObject->assign("Caption",VbaValue::string("Sample"));
    auto editorObject=root->objectMember("editor",{}).object;
    assert(editorObject->member("FontName",{}).asText()=="DejaVu Sans" && editorObject->member("FontSize",{}).asNumber()==18);
    assert(editorObject->member("FontWeight",{}).asNumber()==400 && !editorObject->member("FontBold",{}).truthy());
    assert(editorObject->member("FontItalic",{}).truthy() && !editorObject->member("FontUnderline",{}).truthy());
    editorObject->assign("FontSize",VbaValue::numeric(19.5)); assert(editor->font().pointSize()==20);
    editorObject->assign("FontSize",VbaValue::numeric(18));
    assert(!form.hasUnsavedChanges()); editor->setFocus(); editor->selectAll(); QTest::keyClicks(editor,"fresh");
    editor->setSelection(1,3); assert(editor->hasFocus());
    button->click();
    const auto click=form.eventResult("control:button:Click"); assert(click && click->status==linaccess::VbaExecutionStatus::Completed);
    assert(root->member("Tag",{}).asText()=="DejaVu Sans Mono:22:True:False:True");
    assert(editor->hasFocus() && editor->selectionStart()==1 && editor->selectedText()=="res" && editor->displayText()=="*****");
    assert(editorObject->member("Text",{}).asText()=="fresh" && editorObject->member("Value",{}).asText()=="one" && form.hasUnsavedChanges());
    assert(sql.exec("SELECT value FROM records WHERE id=1") && sql.next() && sql.value(0).toString()=="one"); sql.finish();
    assert(editor->font().pointSize()==22 && editor->font().bold() && !editor->font().italic() && editor->font().underline());
    assert(editor->font().family()=="DejaVu Sans Mono" && sibling->font().pointSize()==11 && !sibling->font().bold());
    assert(combo->font().pointSize()==16 && combo->font().weight()==300 && combo->font().italic() && !combo->font().underline());
    assert(combo->lineEdit()->font().pointSize()==16 && combo->view()->font().pointSize()==16 && !combo->view()->font().underline());
    editorObject->assign("FontWeight",VbaValue::numeric(699)); assert(!editorObject->member("FontBold",{}).truthy());
    editorObject->assign("FontWeight",VbaValue::numeric(700)); assert(editorObject->member("FontBold",{}).truthy());
    root->objectMember("combo",{}).object->member("Requery",{});
    assert(combo->view()->font().pointSize()==16 && combo->view()->font().italic() && editor->hasFocus());
    const auto rejected=[&](const char* property,const VbaValue& value,int expected) {
        const auto before=editor->font(); int number=0;
        try { editorObject->assign(property,value); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; }
        assert(number==expected && editor->font()==before && editor->hasFocus() && editor->selectionStart()==1 && editor->selectedText()=="res");
    };
    for(const auto* property:{"FontName","FontSize","FontWeight","FontBold","FontItalic","FontUnderline"}) rejected(property,VbaValue{},94);
    rejected("FontName",VbaValue::string(""),5); rejected("FontSize",VbaValue::numeric(0),5);
    rejected("FontSize",VbaValue::numeric(128),5); rejected("FontSize",VbaValue::numeric(32768),6);
    rejected("FontWeight",VbaValue::numeric(1001),5); rejected("FontWeight",VbaValue::numeric(-1),5);
    rejected("FontSize",VbaValue::string("invalid"),13); rejected("FontBold",VbaValue::errorValue(5),13);
    int number=0; try { editorObject->member("FontSize",{VbaValue::numeric(1)}); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; } assert(number==450);
    auto shape=root->objectMember("shape",{}).object;
    number=0; try { shape->member("FontSize",{}); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; } assert(number==438);
    number=0; try { shape->assign("FontSize",VbaValue::numeric(12)); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; } assert(number==438);
    std::vector<VbaValue> noArgs; auto failure=form.executeProcedure("FontError",noArgs);
    assert(failure.status==linaccess::VbaExecutionStatus::Completed && root->member("Tag",{}).asText()=="5" && editor->font().pointSize()==22);
    class FontScalar final:public linaccess::VbaObject {
    public:
        int reads{};
        VbaValue scalarValue() override { ++reads; return VbaValue::numeric(22.5); }
        VbaValue member(std::string_view,const std::vector<VbaValue>&) override { throw linaccess::VbaRuntimeError(438,"No font scalar members"); }
    };
    auto scalar=std::make_shared<FontScalar>(); editorObject->assign("FontSize",VbaValue::reference(scalar));
    assert(scalar->reads==1 && editor->font().pointSize()==22 && editor->selectedText()=="res" && editor->displayText()=="*****");
    root->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT value FROM records WHERE id=1") && sql.next() && sql.value(0).toString()=="fresh"); sql.finish();
    assert(sibling->text()=="fresh" && editor->font().pointSize()==22 && sibling->font().pointSize()==11);
    selector->setCurrentIndex(2); assert(root->item("editor").asText()=="two" && !form.hasUnsavedChanges());
    assert(editor->font().pointSize()==22 && !editor->font().italic() && !combo->lineEdit()->font().underline());
    assert(form.close());
    number=0; try { editorObject->member("FontSize",{}); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; } assert(number==2450);
    assert(sql.exec("CREATE VIEW readonly_records AS SELECT * FROM records")); sql.finish();
    auto readonlySource=source; readonlySource.replace("RecordSource =\"records\"","RecordSource =\"readonly_records\"");
    AccessFormPreview readonlyForm("readonly font regression",readonlySource,{},db);
    auto readonlyRoot=makePreviewFormObject(readonlyForm); auto readonlyObject=readonlyRoot->objectMember("editor",{}).object;
    auto* readonlyEditor=readonlyForm.findChild<QLineEdit*>("access-control-editor"); assert(readonlyEditor && readonlyEditor->isReadOnly() && readonlyEditor->font().pointSize()==18);
    readonlyObject->assign("FontSize",VbaValue::numeric(24)); readonlyObject->assign("FontBold",VbaValue::logical(true));
    assert(readonlyEditor->font().pointSize()==24 && readonlyEditor->font().bold() && readonlyEditor->isReadOnly() && !readonlyForm.hasUnsavedChanges());
    assert(sql.exec("SELECT COUNT(*) FROM records") && sql.next() && sql.value(0).toInt()==2); sql.finish();
    assert(readonlyForm.close());
    const QByteArray defaults=R"FORM(Begin Form
Begin Section
Begin TextBox
Name ="defaultText"
End
Begin CommandButton
Name ="defaultButton"
Top =400
End
End
End
)FORM";
    AccessFormPreview defaultForm("default font regression",defaults,{},db);
    auto defaultRoot=makePreviewFormObject(defaultForm);
    assert(defaultForm.findChild<QLineEdit*>("access-control-defaultText")->font().pointSize()==8);
    assert(defaultForm.findChild<QPushButton*>("access-control-defaultButton")->font().pointSize()==10);
    assert(defaultRoot->objectMember("defaultText",{}).object->member("FontSize",{}).asNumber()==8);
    assert(defaultRoot->objectMember("defaultButton",{}).object->member("FontSize",{}).asNumber()==10);
    assert(defaultForm.close());
    for (const auto& property:QStringList{"FontSize =0","FontSize =128","FontWeight =-1","FontWeight =1001","FontItalic =invalid","FontName =\"\""}) {
        bool rejected=false;
        try { (void)linaccess::parseAccessFormLayout("Begin Form\nBegin Section\nBegin TextBox\nName =\"bad\"\n"+property+"\nEnd\nEnd\nEnd"); }
        catch(const std::runtime_error&) { rejected=true; }
        assert(rejected);
    }
}

void testOriginalControlFonts(const QDir& directory,const QJsonArray& objects) {
    auto db=QSqlDatabase::addDatabase("QSQLITE","original-control-fonts-empty"); db.setDatabaseName(":memory:"); assert(db.open());
    int forms=0,reports=0;
    for (const auto& entry:objects) {
        const auto artifact=entry.toObject(); const auto kind=artifact["kind"].toString();
        if ((kind!="form" && kind!="report") || (kind=="form" ? forms : reports)) continue;
        QFile input(directory.filePath(artifact["file"].toString())); assert(input.open(QIODevice::ReadOnly)); const auto bytes=input.readAll();
        assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1().toLower());
        const auto layout=linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(bytes));
        for (const auto& control:layout.controls) if (control.type=="Label" && control.font.size) {
            // Original layout only: no original VBA, table data or credentials.
            AccessFormPreview form(artifact["name"].toString(),bytes,{},db);
            auto* label=form.findChild<QLabel*>("access-control-"+control.name); assert(label && label->font().pointSize()==*control.font.size);
            if (control.font.weight) assert(label->font().weight()==(*control.font.weight ? *control.font.weight : 400));
            if (control.font.italic) assert(label->font().italic()==*control.font.italic);
            if (control.font.underline) assert(label->font().underline()==*control.font.underline);
            auto root=makePreviewFormObject(form); auto object=root->objectMember(control.name.toUtf8().toStdString(),{}).object;
            const auto changed=*control.font.size==127 ? 126 : *control.font.size+1;
            if (kind=="form") {
                object->assign("FontSize",linaccess::VbaValue::numeric(changed));
                assert(label->font().pointSize()==changed && object->member("FontSize",{}).asNumber()==changed && !form.hasUnsavedChanges());
            } else {
                int number=0; const auto before=label->font();
                try { object->assign("FontSize",linaccess::VbaValue::numeric(changed)); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; }
                assert(number==3251 && label->font()==before && !form.hasUnsavedChanges());
            }
            assert(form.close()); if (kind=="form") ++forms; else ++reports; break;
        }
        if (forms && reports) break;
    }
    assert(forms==1 && reports==1);
}

void testDynamicMouseBindings() {
    using linaccess::VbaValue;
    using linaccess::VbaExecutionStatus;
    auto db=QSqlDatabase::addDatabase("QSQLITE","dynamic-mouse-bindings");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY, value TEXT)"));
    assert(sql.exec("INSERT INTO records VALUES (1,'unchanged')"));assert(sql.exec("CREATE TABLE trace(event TEXT)"));sql.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="records"
Width =4000
Begin Section
Height =3000
Begin TextBox
Name ="editor"
ControlSource ="value"
Width =1500
Height =400
OnMouseDown ="[Event Procedure]"
End
Begin CommandButton
Name ="action"
Caption ="Action"
Top =500
Width =1500
Height =420
OnClick ="[Event Procedure]"
End
Begin TextBox
Name ="silent"
Top =1000
Width =1200
Height =400
End
Begin Label
Name ="caption"
Caption ="Label"
Left =2000
Width =1000
Height =400
End
Begin CheckBox
Name ="checkProbe"
Top =1500
Width =1000
Height =400
End
Begin OptionButton
Name ="radioProbe"
Top =2000
Width =1000
Height =400
End
Begin ToggleButton
Name ="toggleProbe"
Top =2500
Width =1000
Height =400
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub Configure()
If Me!editor.OnMouseDown<>"[Event Procedure]" Or Me!action.OnMouseMove<>"" Then Err.Raise 5
Me!editor.OnMouseDown=""
Me!editor.OnMouseUp="[Event Procedure]"
Me!action.OnMouseDown="[Event Procedure]"
Me!action.OnMouseUp="[Event Procedure]"
Me!action.OnMouseMove="[Event Procedure]"
Me!silent.OnMouseMove="=RememberSilent()"
If Me!editor.OnMouseDown<>"" Or Me!action.OnMouseMove<>"[Event Procedure]" Then Err.Raise 5
End Sub
Sub DisableBindings()
Me!editor.OnMouseUp=""
Me!action.OnMouseDown=""
Me!action.OnMouseUp=""
Me!action.OnMouseMove=""
Me!silent.OnMouseMove=""
End Sub
Sub editor_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
CurrentDb.Execute "INSERT INTO trace VALUES('editor-down')"
End Sub
Sub editor_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
CurrentDb.Execute "INSERT INTO trace VALUES('editor-up')"
End Sub
Sub action_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
If VarType(Button)<>2 Or VarType(Shift)<>2 Or VarType(X)<>4 Or VarType(Y)<>4 Then Err.Raise 13
CurrentDb.Execute "INSERT INTO trace VALUES('action-down')"
Me!action.OnMouseUp="=RememberUp()"
End Sub
Sub action_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
CurrentDb.Execute "INSERT INTO trace VALUES('old-up')"
End Sub
Function RememberUp()
CurrentDb.Execute "INSERT INTO trace VALUES('new-up')"
End Function
Function RememberSilent()
CurrentDb.Execute "INSERT INTO trace VALUES('silent-move')"
End Function
Sub action_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
If VarType(Button)<>2 Or VarType(Shift)<>2 Or VarType(X)<>4 Or VarType(Y)<>4 Then Err.Raise 13
CurrentDb.Execute "INSERT INTO trace VALUES('move:" & CStr(Button) & ":" & CStr(Shift) & ":" & CStr(X) & ":" & CStr(Y) & "')"
End Sub
Sub action_Click()
CurrentDb.Execute "INSERT INTO trace VALUES('click')"
End Sub
Sub ConfigureVariants()
Me!checkProbe.OnMouseMove="[Event Procedure]"
Me!radioProbe.OnMouseMove="[Event Procedure]"
Me!toggleProbe.OnMouseMove="[Event Procedure]"
End Sub
Sub checkProbe_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
If Button<>4 Or Shift<>4 Then Err.Raise 5
CurrentDb.Execute "INSERT INTO trace VALUES('check-move')"
End Sub
Sub radioProbe_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
If VarType(X)<>4 Or X<>45 Or Y<>60 Then Err.Raise 5
CurrentDb.Execute "INSERT INTO trace VALUES('radio-move')"
End Sub
Sub toggleProbe_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
CurrentDb.Execute "INSERT INTO trace VALUES('toggle-move')"
End Sub
)VBA";
    AccessFormPreview form("dynamic mouse",source,code,db);form.show();QApplication::setActiveWindow(&form);QApplication::processEvents();
    auto* editor=form.findChild<QLineEdit*>("access-control-editor");auto* action=form.findChild<QPushButton*>("access-control-action");auto* silent=form.findChild<QLineEdit*>("access-control-silent");assert(editor&&action&&silent);
    const auto root=makePreviewFormObject(form);const auto button=root->objectMember("action",{}).object;assert(button);
    const auto trace=[&] {assert(sql.exec("SELECT group_concat(event,'|') FROM (SELECT event FROM trace ORDER BY rowid)")&&sql.next());const auto value=sql.value(0).toString();sql.finish();return value;};
    const auto move=[](QWidget* target,QPointF position,Qt::MouseButtons buttons=Qt::NoButton,Qt::KeyboardModifiers modifiers=Qt::NoModifier) {
        QMouseEvent event(QEvent::MouseMove,position,QPointF(target->mapToGlobal(position.toPoint())),Qt::NoButton,buttons,modifiers);QApplication::sendEvent(target,&event);
    };
    QTest::mouseClick(editor,Qt::LeftButton);move(action,{4,3});assert(trace()=="editor-down");
    std::vector<VbaValue> args;auto result=form.executeProcedure("Configure",args);assert(result.status==VbaExecutionStatus::Completed&&action->hasMouseTracking()&&silent->hasMouseTracking());
    int failure=0;try{button->assign("OnMouseMove",VbaValue{});}catch(const linaccess::VbaRuntimeError& error){failure=error.number;}assert(failure==94&&button->member("OnMouseMove",{}).asText()=="[Event Procedure]");
    const auto label=root->objectItem("caption").object;assert(label);failure=0;try{label->assign("OnMouseMove",VbaValue::string("[Event Procedure]"));}catch(const linaccess::VbaRuntimeError& error){failure=error.number;}assert(failure==438);
    QTest::mouseClick(editor,Qt::LeftButton);move(action,{4,3},Qt::NoButton,Qt::ShiftModifier|Qt::ControlModifier);move(silent,{3,4});QTest::mouseClick(action,Qt::LeftButton,Qt::NoModifier,QPoint(4,3));
    assert(trace()=="editor-down|editor-up|move:0:3:60:45|silent-move|action-down|new-up|click");assert(button->member("OnMouseUp",{}).asText()=="=RememberUp()");
    result=form.executeProcedure("DisableBindings",args);assert(result.status==VbaExecutionStatus::Completed);
    move(action,{4,3});move(silent,{3,4});QTest::mouseClick(editor,Qt::LeftButton);QTest::mouseClick(action,Qt::LeftButton,Qt::NoModifier,QPoint(4,3));
    assert(trace()=="editor-down|editor-up|move:0:3:60:45|silent-move|action-down|new-up|click|click");assert(editor->text()=="unchanged"&&!form.hasUnsavedChanges());
    auto* check=form.findChild<QCheckBox*>("access-control-checkProbe");auto* radio=form.findChild<QCheckBox*>("access-control-radioProbe");auto* toggle=form.findChild<QPushButton*>("access-control-toggleProbe");assert(check&&radio&&toggle);
    const bool checkState=check->isChecked(),radioState=radio->isChecked(),toggleState=toggle->isChecked();
    result=form.executeProcedure("ConfigureVariants",args);assert(result.status==VbaExecutionStatus::Completed&&check->hasMouseTracking()&&radio->hasMouseTracking()&&toggle->hasMouseTracking());
    move(check,{3,4},Qt::MiddleButton,Qt::AltModifier);move(radio,{3,4});move(toggle,{3,4});
    assert(trace()=="editor-down|editor-up|move:0:3:60:45|silent-move|action-down|new-up|click|click|check-move|radio-move|toggle-move");
    assert(check->isChecked()==checkState&&radio->isChecked()==radioState&&toggle->isChecked()==toggleState&&!form.hasUnsavedChanges());
    assert(sql.exec("SELECT value FROM records")&&sql.next()&&sql.value(0).toString()=="unchanged");sql.finish();assert(form.close());
    AccessFormPreview reopened("dynamic mouse reopened",source,code,db);const auto reopenedRoot=makePreviewFormObject(reopened);
    assert(reopenedRoot->objectMember("editor",{}).object->member("OnMouseDown",{}).asText()=="[Event Procedure]");assert(reopenedRoot->objectMember("action",{}).object->member("OnMouseMove",{}).asText().empty());assert(reopened.close());
}

void testOptionMemberMouseEvents() {
    using linaccess::VbaValue;
    using linaccess::VbaExecutionStatus;
    auto db=QSqlDatabase::addDatabase("QSQLITE","option-member-mouse");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,choice INTEGER)"));assert(sql.exec("INSERT INTO records VALUES (1,1)"));assert(sql.exec("CREATE TABLE trace(event TEXT)"));sql.finish();
    const QString code=R"VBA(Private Sub secondOption_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
If VarType(Button)<>2 Or VarType(Shift)<>2 Or VarType(X)<>4 Or VarType(Y)<>4 Then Err.Raise 13
If Me!choiceGroup<>1 Then Err.Raise 5
CurrentDb.Execute "INSERT INTO trace VALUES('down:" & CStr(Button) & "')"
End Sub
Private Sub secondOption_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
If Me!choiceGroup<>1 Then Err.Raise 5
CurrentDb.Execute "INSERT INTO trace VALUES('up:" & CStr(Button) & "')"
End Sub
Private Sub firstOption_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
CurrentDb.Execute "INSERT INTO trace VALUES('first-down')"
End Sub
Private Sub firstOption_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
CurrentDb.Execute "INSERT INTO trace VALUES('first-up')"
End Sub
Private Sub secondOption_Click()
CurrentDb.Execute "INSERT INTO trace VALUES('forbidden-member-click')"
End Sub
Private Sub choiceGroup_BeforeUpdate(Cancel As Integer)
CurrentDb.Execute "INSERT INTO trace VALUES('before')"
If Me.Tag="cancel" Then Cancel=True
End Sub
Private Sub choiceGroup_AfterUpdate()
CurrentDb.Execute "INSERT INTO trace VALUES('after')"
End Sub
Private Sub choiceGroup_Click()
CurrentDb.Execute "INSERT INTO trace VALUES('group-click')"
End Sub
Sub DisableFirstMouse()
Me!firstOption.OnMouseDown=""
Me!firstOption.OnMouseUp=""
End Sub
)VBA";
    const auto stored=linaccess::nativeStoredForm("Option Member Mouse",{
        {"table","records"},{"fields",QJsonArray{"id"}},
        {"controls",QJsonArray{QJsonObject{{"type","OptionGroup"},{"name","choiceGroup"},{"control_source","choice"},{"width",2200},{"height",1200},
            {"options",QJsonArray{QJsonObject{{"name","firstOption"},{"caption","First"},{"value",1}},QJsonObject{{"name","secondOption"},{"caption","Second"},{"value",2}}}}}}},
        {"vba",code}},db);
    const auto layout=linaccess::parseAccessFormLayout(QString::fromUtf8(stored.layout));bool authoredFirst=false,authoredSecond=false;
    for(const auto& item:layout.controls)if(item.name=="firstOption"||item.name=="secondOption") {
        assert(item.optionGroupIndex>=0&&item.onMouseDown=="[Event Procedure]"&&item.onMouseUp=="[Event Procedure]"&&item.onClick.isEmpty());
        if(item.name=="firstOption")authoredFirst=true;else authoredSecond=true;
    }assert(authoredFirst&&authoredSecond);
    AccessFormPreview form(stored.name,stored.layout,stored.code,db);form.show();QApplication::setActiveWindow(&form);QApplication::processEvents();
    auto* first=form.findChild<QRadioButton*>("access-control-firstOption");auto* second=form.findChild<QRadioButton*>("access-control-secondOption");assert(first&&second);
    const auto root=makePreviewFormObject(form);const auto group=root->objectMember("choiceGroup",{}).object;assert(group);
    const auto val=[&]{return group->member("Value",{}).asNumber();};
    const auto disk=[&]{assert(sql.exec("SELECT choice FROM records WHERE id=1")&&sql.next());const auto value=sql.value(0).toInt();sql.finish();return value;};
    const auto trace=[&]{assert(sql.exec("SELECT group_concat(event,'|') FROM (SELECT event FROM trace ORDER BY rowid)")&&sql.next());const auto value=sql.value(0).toString();sql.finish();return value;};
    assert(first->isChecked()&&!second->isChecked()&&val()==1&&disk()==1&&!form.hasUnsavedChanges());
    const QPoint secondHit(6,second->height()/2),firstHit(6,first->height()/2);
    QTest::mousePress(second,Qt::RightButton,Qt::NoModifier,secondHit);
    assert(trace()=="down:2"&&first->isChecked()&&!second->isChecked()&&val()==1&&disk()==1&&!form.hasUnsavedChanges());
    QTest::mouseRelease(second,Qt::RightButton,Qt::NoModifier,secondHit);
    assert(trace()=="down:2|up:2"&&first->isChecked()&&!second->isChecked()&&val()==1&&disk()==1&&!form.hasUnsavedChanges());
    QTest::mousePress(second,Qt::LeftButton,Qt::NoModifier,secondHit);
    assert(trace()=="down:2|up:2|down:1"&&val()==1&&disk()==1&&!form.hasUnsavedChanges());
    QTest::mouseRelease(second,Qt::LeftButton,Qt::NoModifier,secondHit);
    assert(trace()=="down:2|up:2|down:1|up:1|before|after|group-click"&&second->isChecked()&&val()==2&&form.hasUnsavedChanges()&&disk()==1);
    root->assign("Dirty",VbaValue::logical(false));assert(disk()==2&&!form.hasUnsavedChanges());
    // Canceled changed group value may remain a native pending candidate;
    // the established validation path must never run AfterUpdate/Click or
    // write the physical record. Undo returns to the last accepted choice.
    root->assign("Tag",VbaValue::string("cancel"));QTest::mouseClick(first,Qt::LeftButton,Qt::NoModifier,firstHit);
    assert(trace()=="down:2|up:2|down:1|up:1|before|after|group-click|first-down|first-up|before"&&disk()==2);
    (void)root->member("Undo",{});assert(val()==2&&second->isChecked()&&!form.hasUnsavedChanges()&&disk()==2);
    // Existing same-choice group Click is deliberately preserved. Disable
    // the first member's hooks through actual VBA; group validation/Click
    // remain independent of member event configuration.
    std::vector<VbaValue> args;assert(form.executeProcedure("DisableFirstMouse",args).status==VbaExecutionStatus::Completed);
    const auto firstObject=root->objectMember("firstOption",{}).object;assert(firstObject&&firstObject->member("OnMouseDown",{}).asText().empty()&&firstObject->member("OnMouseUp",{}).asText().empty());
    QTest::mouseClick(first,Qt::RightButton,Qt::NoModifier,firstHit);assert(trace()=="down:2|up:2|down:1|up:1|before|after|group-click|first-down|first-up|before"&&val()==2&&disk()==2);
    assert(form.close());
}

void testAllowEdits() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","form-allow-edits"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,value TEXT,opt TEXT,flag INTEGER,choice INTEGER,locked TEXT)"));
    assert(sql.exec("INSERT INTO records VALUES(1,'one','a',0,1,'fixed1'),(2,'two','b',1,2,'fixed2')"));
    assert(sql.exec("CREATE TABLE trace(event TEXT)"));
    const QByteArray source=R"FORM(Begin Form
RecordSource ="records"
AllowEdits =NotDefault
BeforeUpdate ="[Event Procedure]"
Begin Section
Begin TextBox
Name ="editor"
ControlSource ="value"
Height =400
End
Begin ComboBox
Name ="combo"
ControlSource ="opt"
RowSourceType ="Value List"
RowSource ="a;b"
Top =500
Height =400
End
Begin TextBox
Name ="locked"
ControlSource ="locked"
Locked =NotDefault
Top =1000
Height =400
End
Begin CheckBox
Name ="flag"
Caption ="Flag"
ControlSource ="flag"
OnClick ="[Event Procedure]"
OnMouseDown ="[Event Procedure]"
OnMouseUp ="[Event Procedure]"
Top =1500
Width =1000
Height =400
End
Begin OptionGroup
Name ="choice"
ControlSource ="choice"
OnClick ="[Event Procedure]"
Top =2000
Width =3000
Height =1200
Begin OptionButton
Name ="first"
Caption ="First"
OptionValue =1
Top =2100
Width =1200
Height =400
End
Begin OptionButton
Name ="second"
Caption ="Second"
OptionValue =2
OnClick ="[Event Procedure]"
Top =2500
Width =1200
Height =400
End
End
Begin TextBox
Name ="search"
Top =3400
Height =400
End
Begin CheckBox
Name ="toggle"
Caption ="Edit"
OnClick ="[Event Procedure]"
Top =3900
Width =1000
Height =400
End
Begin CommandButton
Name ="code"
Caption ="Code"
OnClick ="[Event Procedure]"
Top =4400
Width =1200
Height =400
End
End
End
)FORM";
    const QByteArray module=R"VBA(Sub flag_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
CurrentDb.Execute "INSERT INTO trace VALUES('mouse-down')"
End Sub
Sub flag_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
CurrentDb.Execute "INSERT INTO trace VALUES('mouse-up')"
End Sub
Sub flag_Click()
CurrentDb.Execute "INSERT INTO trace VALUES('flag')"
If Me.Tag="override_flag" Then Me!flag=True
End Sub
Sub choice_Click()
CurrentDb.Execute "INSERT INTO trace VALUES('group')"
If Me.Tag="override_group" Then Me!choice=2
End Sub
Sub second_Click()
CurrentDb.Execute "INSERT INTO trace VALUES('forbidden_child')"
End Sub
Sub toggle_Click()
Me.AllowEdits=Me!toggle
End Sub
Sub code_Click()
Me!editor="programmatic"
End Sub
Sub Form_BeforeUpdate(Cancel As Integer)
If Me.Tag="cancel" Then Cancel=True
End Sub
)VBA";
    assert(!linaccess::parseAccessFormLayout(QString::fromUtf8(source)).allowEdits);
    assert(linaccess::parseAccessFormLayout("Begin Form\nEnd").allowEdits);
    AccessFormPreview form("allow edits",source,module,db); form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents();
    auto root=makePreviewFormObject(form);
    auto* editor=form.findChild<QLineEdit*>("access-control-editor"); auto* locked=form.findChild<QLineEdit*>("access-control-locked");
    auto* search=form.findChild<QLineEdit*>("access-control-search"); auto* combo=form.findChild<QComboBox*>("access-control-combo");
    auto* flag=form.findChild<QCheckBox*>("access-control-flag"); auto* toggle=form.findChild<QCheckBox*>("access-control-toggle");
    auto* first=form.findChild<QRadioButton*>("access-control-first"); auto* second=form.findChild<QRadioButton*>("access-control-second");
    auto* code=form.findChild<QPushButton*>("access-control-code"); auto* selector=form.findChild<QComboBox*>("access-record-selector");
    assert(editor && locked && search && combo && flag && toggle && first && second && code && selector);
    const auto stored=[&](const char* column) { assert(sql.exec("SELECT "+QString::fromLatin1(column)+" FROM records WHERE id=1") && sql.next()); const auto value=sql.value(0); sql.finish(); return value; };
    const auto count=[&] { assert(sql.exec("SELECT COUNT(*) FROM records") && sql.next()); const auto value=sql.value(0).toInt(); sql.finish(); return value; };
    const auto traceCount=[&](const char* event) { sql.prepare("SELECT COUNT(*) FROM trace WHERE event=?"); sql.addBindValue(event); assert(sql.exec() && sql.next()); const auto value=sql.value(0).toInt(); sql.finish(); return value; };
    assert(!root->member("AllowEdits",{}).truthy() && !root->member("NewRecord",{}).truthy());
    assert(editor->isReadOnly() && editor->isEnabled() && combo->lineEdit()->isReadOnly() && locked->isReadOnly() && !search->isReadOnly());
    editor->setFocus(); editor->selectAll(); QTest::keyClicks(editor,"blocked");
    assert(editor->text()=="one" && stored("value")=="one" && !form.hasUnsavedChanges());
    int number=0; try { root->objectMember("combo",{}).object->member("Dropdown",{}); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; } assert(number==2448);
    QTest::mouseClick(flag,Qt::LeftButton); assert(!flag->isChecked() && !stored("flag").toBool() && !form.hasUnsavedChanges() && traceCount("flag")==1);
    assert(sql.exec("SELECT group_concat(event,'|') FROM (SELECT event FROM trace ORDER BY rowid)") && sql.next());
    assert(sql.value(0).toString()=="mouse-down|mouse-up|flag"); sql.finish();
    QTest::mouseClick(second,Qt::LeftButton); assert(first->isChecked() && !second->isChecked() && root->item("choice").asNumber()==1);
    assert(!form.hasUnsavedChanges() && traceCount("group")==1 && traceCount("forbidden_child")==0);
    search->setFocus(); QTest::keyClicks(search,"query"); assert(search->text()=="query" && !form.hasUnsavedChanges());
    root->objectMember("editor",{}).object->assign("FontSize",VbaValue::numeric(12)); assert(editor->isReadOnly() && !form.hasUnsavedChanges());
    root->assign("Tag",VbaValue::string("override_flag")); QTest::mouseClick(flag,Qt::LeftButton);
    assert(flag->isChecked() && form.hasUnsavedChanges() && !editor->isReadOnly() && !stored("flag").toBool() && !root->member("AllowEdits",{}).truthy());
    root->assign("Dirty",VbaValue::logical(false)); assert(stored("flag").toBool() && editor->isReadOnly() && !form.hasUnsavedChanges());
    root->assign("Tag",VbaValue::string("override_group")); QTest::mouseClick(second,Qt::LeftButton);
    assert(root->item("choice").asNumber()==2 && form.hasUnsavedChanges() && !editor->isReadOnly() && stored("choice").toInt()==1);
    assert(traceCount("forbidden_child")==0); root->assign("Dirty",VbaValue::logical(false)); assert(stored("choice").toInt()==2 && editor->isReadOnly());
    root->assign("Tag",VbaValue::string("")); QTest::mouseClick(toggle,Qt::LeftButton);
    assert(root->member("AllowEdits",{}).truthy() && !editor->isReadOnly() && !combo->lineEdit()->isReadOnly() && !form.hasUnsavedChanges());
    editor->setFocus(); editor->selectAll(); QTest::keyClicks(editor,"draft"); QTest::mouseClick(toggle,Qt::LeftButton);
    assert(!root->member("AllowEdits",{}).truthy() && form.hasUnsavedChanges() && !editor->isReadOnly() && editor->text()=="draft" && stored("value")=="one");
    root->assign("Dirty",VbaValue::logical(false)); assert(stored("value")=="draft" && editor->isReadOnly() && locked->isReadOnly());
    QTest::mouseClick(code,Qt::LeftButton);
    assert(form.hasUnsavedChanges() && !editor->isReadOnly() && locked->isReadOnly() && root->item("editor").asText()=="programmatic" && stored("value")=="draft");
    root->assign("Tag",VbaValue::string("cancel")); number=0;
    try { root->assign("Dirty",VbaValue::logical(false)); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; }
    assert(number==2501 && form.hasUnsavedChanges() && !editor->isReadOnly() && stored("value")=="draft");
    root->assign("Tag",VbaValue::string("")); root->member("Undo",{});
    assert(!form.hasUnsavedChanges() && editor->isReadOnly() && editor->text()=="draft");
    selector->setCurrentIndex(2); assert(editor->isReadOnly() && editor->text()=="two"); selector->setCurrentIndex(1);
    dispatchPreviewDocumentCommand(form,"runcommand",{VbaValue::numeric(50)}); number=0;
    try { dispatchPreviewDocumentCommand(form,"runcommand",{VbaValue::numeric(223)}); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; }
    assert(number==2046 && count()==2);
    selector->setCurrentIndex(0); assert(root->member("NewRecord",{}).truthy() && !editor->isReadOnly() && locked->isReadOnly());
    editor->setFocus(); QTest::keyClicks(editor,"new"); root->assign("Dirty",VbaValue::logical(false));
    assert(count()==3 && !root->member("NewRecord",{}).truthy() && editor->isReadOnly() && !form.hasUnsavedChanges());
    selector->setCurrentIndex(0); root->assign("AllowAdditions",VbaValue::logical(false));
    assert(editor->isReadOnly()); editor->setFocus(); QTest::keyClicks(editor,"blocked"); assert(editor->text().isEmpty() && count()==3);
    number=0; try { root->assign("AllowEdits",VbaValue{}); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; }
    assert(number==94 && !root->member("AllowEdits",{}).truthy() && editor->isReadOnly());
    number=0; try { root->assign("AllowEdits",VbaValue::string("invalid")); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; }
    assert(number==13 && !root->member("AllowEdits",{}).truthy());
    class EditScalar final:public linaccess::VbaObject {
    public:
        int reads{};
        VbaValue scalarValue() override { ++reads; return VbaValue::logical(false); }
        VbaValue member(std::string_view,const std::vector<VbaValue>&) override { throw linaccess::VbaRuntimeError(438,"No edit scalar members"); }
    };
    auto scalar=std::make_shared<EditScalar>(); root->assign("AllowEdits",VbaValue::reference(scalar));
    assert(scalar->reads==1 && !root->member("AllowEdits",{}).truthy() && !form.hasUnsavedChanges());
    assert(form.close());
    const QByteArray deleting="Begin Form\nRecordSource =\"records\"\nOnDelete =\"[Event Procedure]\"\nBegin Section\nEnd\nEnd";
    AccessFormPreview deletion("delete policy preflight",deleting,"Sub Form_Delete(Cancel As Integer)\nMe.AllowEdits=False\nEnd Sub",db);
    QTimer::singleShot(0,[] { if(auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget())) box->reject(); });
    number=0; try { dispatchPreviewDocumentCommand(deletion,"runcommand",{VbaValue::numeric(223)}); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; }
    QApplication::processEvents();
    assert(number==3251 && makePreviewFormObject(deletion)->member("AllowEdits",{}).truthy() && count()==3);
    assert(deletion.close());
    const QByteArray report="Begin Report\nBegin Section\nBegin TextBox\nName =\"field\"\nEnd\nEnd\nEnd";
    AccessFormPreview preview("report edit policy",report,{},db); auto reportObject=makePreviewFormObject(preview);
    number=0; try { reportObject->member("AllowEdits",{}); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; } assert(number==438);
    number=0; try { reportObject->assign("AllowEdits",VbaValue::logical(true)); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; } assert(number==438);
    assert(preview.close());
}

void testOriginalAllowEdits(const QDir& directory,const QJsonArray& objects,QSqlDatabase db) {
    int disabled=0,transitions=0;
    for (const auto& entry:objects) {
        const auto artifact=entry.toObject(); if (artifact["kind"]!="form") continue;
        QFile input(directory.filePath(artifact["file"].toString())); assert(input.open(QIODevice::ReadOnly)); const auto bytes=input.readAll();
        assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1().toLower());
        const auto layout=linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(bytes)); if(layout.allowEdits) continue;
        ++disabled; AccessFormPreview form(artifact["name"].toString(),bytes,{},db); auto root=makePreviewFormObject(form);
        assert(!root->member("AllowEdits",{}).truthy() && !form.hasUnsavedChanges());
        if(form.hasDataSource() && !root->member("NewRecord",{}).truthy()) {
            root->assign("AllowEdits",linaccess::VbaValue::logical(true));
            for(const auto& control:layout.controls) if(control.type=="TextBox" && !control.locked && !control.controlSource.isEmpty() && !control.controlSource.startsWith('=')) {
                auto* editor=form.findChild<QLineEdit*>("access-control-"+control.name);
                if(editor && !editor->isReadOnly()) {
                    root->assign("AllowEdits",linaccess::VbaValue::logical(false)); assert(editor->isReadOnly() && !form.hasUnsavedChanges()); ++transitions; break;
                }
            }
        }
        assert(form.close());
    }
    assert(disabled==5);
    std::cout<<"Original AllowEdits-disabled form layouts: "<<disabled<<"; writable-source policy transitions: "<<transitions<<"\n";
}

void testCheckboxClose() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","checkbox-close-lifetime"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,flag INTEGER)")); assert(sql.exec("INSERT INTO records VALUES(1,0)"));
    assert(sql.exec("CREATE TABLE events(event TEXT)"));
    assert(sql.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB)"));
    const QByteArray child=R"FORM(Begin Form
RecordSource ="records"
Begin Section
Begin CheckBox
Name ="flag"
Caption ="Flag"
Width =1000
Height =400
ControlSource ="flag"
AfterUpdate ="[Event Procedure]"
OnClick ="[Event Procedure]"
End
End
End
)FORM";
    const QByteArray childCode="Sub flag_AfterUpdate()\nDoCmd.Close acForm,Me.Name\nMsgBox \"close probe\"\nEnd Sub\nSub flag_Click()\nCurrentDb.Execute \"INSERT INTO events VALUES('unexpected')\"\nEnd Sub\n";
    sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('form','checkbox child',?)"); sql.addBindValue(child); assert(sql.exec());
    sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('vba','Form_checkbox child',?)"); sql.addBindValue(childCode); assert(sql.exec()); sql.finish();
    AccessFormPreview caller("checkbox caller","Begin Form\nBegin Section\nEnd\nEnd","Sub OpenChild()\nDoCmd.OpenForm \"checkbox child\"\nEnd Sub",db);
    caller.show(); QApplication::setActiveWindow(&caller); QApplication::processEvents(); std::vector<VbaValue> none;
    assert(caller.executeProcedure("OpenChild",none).status==linaccess::VbaExecutionStatus::Completed);
    QPointer<AccessFormPreview> target;
    for(auto* widget:QApplication::topLevelWidgets()) if(auto* candidate=dynamic_cast<AccessFormPreview*>(widget);candidate && candidate!=&caller && candidate->findChild<QCheckBox*>("access-control-flag")) target=candidate;
    assert(target); QApplication::setActiveWindow(target); QApplication::processEvents(); auto* flag=target->findChild<QCheckBox*>("access-control-flag"); assert(flag);
    bool dialogSeen=false;
    QTimer::singleShot(0,&caller,[&] {
        for(auto* widget:QApplication::topLevelWidgets()) if(auto* box=qobject_cast<QMessageBox*>(widget)) {
            assert(target && !target->isVisible()); dialogSeen=true; box->accept(); return;
        }
        assert(false);
    });
    QTest::mouseClick(flag,Qt::LeftButton);
    assert(dialogSeen && QTest::qWaitFor([&] { return target.isNull(); },1500));
    assert(sql.exec("SELECT flag FROM records WHERE id=1") && sql.next() && sql.value(0).toBool()); sql.finish();
    assert(sql.exec("SELECT COUNT(*) FROM records") && sql.next() && sql.value(0).toInt()==1); sql.finish();
    assert(sql.exec("SELECT COUNT(*) FROM events") && sql.next() && sql.value(0).toInt()==0); sql.finish();
    assert(caller.close());
}

void testRegionalDateTextDrafts() {
    using namespace linaccess;
    const auto previousLocale=QLocale();QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    auto db=QSqlDatabase::addDatabase("QSQLITE","regional-date-text-drafts");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,stamp DATETIME)"));
    assert(sql.exec("INSERT INTO records VALUES(1,'2003-12-31 18:05:06')"));
    assert(sql.exec("CREATE TABLE trace(event TEXT,typed TEXT,day TEXT)"));sql.finish();
    const QByteArray layout=R"FORM(Begin Form
RecordSource ="records"
Begin Section
Begin TextBox
Name ="editor"
ControlSource ="stamp"
Format ="Short Date"
BeforeUpdate ="[Event Procedure]"
AfterUpdate ="[Event Procedure]"
Width =2500
Height =300
End
Begin TextBox
Name ="mirror"
ControlSource ="stamp"
Top =400
Width =2500
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub editor_BeforeUpdate(Cancel As Integer)
CurrentDb.Execute "INSERT INTO trace VALUES('before','" & Me.editor.Text & "','" & Nz(Format(Me.editor.Value,"yyyy-mm-dd"),"NULL") & "')"
If Me.Tag="block" Then Cancel=1
End Sub
Sub editor_AfterUpdate()
CurrentDb.Execute "INSERT INTO trace VALUES('after','','" & Nz(Format(Me.editor.Value,"yyyy-mm-dd"),"NULL") & "')"
End Sub
)VBA";
    AccessFormPreview preview("regional date text",layout,code,db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto* line=preview.findChild<QLineEdit*>("access-control-editor");assert(line);line->setFocus();QApplication::processEvents();
    const auto control=root->objectMember("editor",{}).object;
    const auto stored=[&]{assert(sql.exec("SELECT stamp FROM records WHERE id=1")&&sql.next());const auto value=sql.value(0);sql.finish();return value;};
    const auto traceCount=[&]{assert(sql.exec("SELECT count(*) FROM trace")&&sql.next());const auto n=sql.value(0).toInt();sql.finish();return n;};
    const auto type=[&](const QString& text){line->setFocus();line->selectAll();QTest::keyClicks(line,text);};
    const auto dateText=[&]{return vbaDateText(control->member("Value",{}).asNumber());};
    const auto save=[&]{try{root->assign("Dirty",VbaValue::logical(false));return true;}catch(const VbaRuntimeError& error){if(error.number!=2501)throw;return false;}};
    type("29.2.24");assert(line->text()=="29.2.24"&&dateText()=="2003-12-31 18:05:06");
    root->assign("Tag",VbaValue::string("block"));
    assert(!save()&&line->text()=="29.2.24"&&stored().toString()=="2003-12-31 18:05:06");
    assert(sql.exec("SELECT typed,day FROM trace WHERE event='before'")&&sql.next()&&sql.value(0).toString()=="29.2.24"&&sql.value(1).toString()=="2024-02-29"&&!sql.next());sql.finish();
    root->assign("Tag",VbaValue::string(""));
    assert(save()&&stored().toString()=="2024-02-29 00:00:00"&&dateText()=="2024-02-29");
    assert(vbaDateText(root->item("mirror").asNumber())=="2024-02-29");
    const auto count=traceCount();type("29.2.23");assert(!save()&&traceCount()==count&&stored().toString()=="2024-02-29 00:00:00"&&line->text()=="29.2.23");
    type("1.1.30");assert(save()&&stored().toString()=="1930-01-01 00:00:00");
    QLocale::setDefault(QLocale(QLocale::English,QLocale::UnitedStates));
    type("12/31/29");assert(save()&&stored().toString()=="2029-12-31 00:00:00");
    int error=0;try{control->assign("Value",VbaValue::string("12/31/26"));}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==13);
    assert(stored().toString()=="2029-12-31 00:00:00");
    line->setFocus();line->selectAll();QTest::keyClick(line,Qt::Key_Backspace);
    assert(save()&&stored().isNull()&&control->member("Value",{}).kind==VbaValue::Kind::Null);
    assert(preview.close());QLocale::setDefault(previousLocale);
}

void testRegionalDateMaskForm() {
    using namespace linaccess;
    const auto previousLocale=QLocale();QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    auto db=QSqlDatabase::addDatabase("QSQLITE","regional-date-mask-form");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,stamp DATETIME)"));
    assert(sql.exec("INSERT INTO records VALUES(1,'1901-01-02 12:34:56')"));
    assert(sql.exec("CREATE TABLE trace(event TEXT,typed TEXT,day TEXT)"));sql.finish();
    const QByteArray layout=R"FORM(Begin Form
RecordSource ="records"
Begin Section
Begin TextBox
Name ="editor"
ControlSource ="stamp"
InputMask ="99/99/00;0"
BeforeUpdate ="[Event Procedure]"
AfterUpdate ="[Event Procedure]"
Width =2500
Height =300
End
Begin TextBox
Name ="mirror"
ControlSource ="stamp"
Top =400
Width =2500
Height =300
End
Begin TextBox
Name ="unbound"
Top =800
Width =2500
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub editor_BeforeUpdate(Cancel As Integer)
CurrentDb.Execute "INSERT INTO trace VALUES('before','" & Me.editor.Text & "','" & Nz(Format(Me.editor.Value,"yyyy-mm-dd"),"NULL") & "')"
If Me.Tag="block" Then Cancel=1
End Sub
Sub editor_AfterUpdate()
CurrentDb.Execute "INSERT INTO trace VALUES('after','','" & Nz(Format(Me.editor.Value,"yyyy-mm-dd"),"NULL") & "')"
End Sub
)VBA";
    AccessFormPreview preview("regional date mask",layout,code,db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);
    auto* line=preview.findChild<QLineEdit*>("access-control-editor");assert(line);line->setFocus();QApplication::processEvents();
    const auto control=root->objectMember("editor",{}).object;
    const auto stored=[&]{assert(sql.exec("SELECT stamp FROM records WHERE id=1")&&sql.next());const auto value=sql.value(0);sql.finish();return value;};
    const auto dateText=[&]{return vbaDateText(control->member("Value",{}).asNumber());};
    const auto type=[&](const QString& text){line->setFocus();line->selectAll();QTest::keyClicks(line,text);};
    const auto save=[&]{try{root->assign("Dirty",VbaValue::logical(false));return true;}catch(const VbaRuntimeError& error){if(error.number!=2501)throw;return false;}};
    assert(!line->isReadOnly()&&line->validator()&&line->text()=="02.01.01"&&dateText()=="1901-01-02 12:34:56");
    assert(!preview.hasUnsavedChanges()&&save()&&stored().toString()=="1901-01-02 12:34:56");
    line->selectAll();line->insert("29.2.2024");
    assert(line->text()=="02.01.01"&&!preview.hasUnsavedChanges());
    type("29.2.24");assert(line->text()=="29.2.24"&&dateText()=="1901-01-02 12:34:56");
    root->assign("Tag",VbaValue::string("block"));
    assert(!save()&&line->text()=="29.2.24"&&stored().toString()=="1901-01-02 12:34:56");
    assert(sql.exec("SELECT typed,day FROM trace WHERE event='before'")&&sql.next()&&sql.value(0).toString()=="29.2.24"&&sql.value(1).toString()=="2024-02-29"&&!sql.next());sql.finish();
    root->assign("Tag",VbaValue::string(""));assert(save()&&stored().toString()=="2024-02-29 00:00:00"&&dateText()=="2024-02-29");
    assert(vbaDateText(root->item("mirror").asNumber())=="2024-02-29");
    type("29.2.23");assert(!save()&&stored().toString()=="2024-02-29 00:00:00"&&line->text()=="29.2.23");
    type("1.2.2");assert(!line->hasAcceptableInput()&&!save()&&stored().toString()=="2024-02-29 00:00:00");
    type("1.1.30");assert(save()&&stored().toString()=="1930-01-01 00:00:00");
    // Programmatic Text bypasses an input mask, but must not change the
    // old Value until control validation. Full century/time are retained.
    line->setFocus();control->assign("Text",VbaValue::string("1902-03-04 11:22:33"));
    assert(control->member("Text",{}).asText()=="1902-03-04 11:22:33"&&dateText()=="1930-01-01");
    assert(save()&&stored().toString()=="1902-03-04 11:22:33"&&dateText()=="1902-03-04 11:22:33");
    control->assign("InputMask",VbaValue::string(""));
    assert(!line->validator()&&line->text()=="1902-03-04 11:22:33"&&!preview.hasUnsavedChanges());
    control->assign("InputMask",VbaValue::string("99/99/00;0"));
    assert(line->validator()&&line->text()=="04.03.02"&&dateText()=="1902-03-04 11:22:33"&&!preview.hasUnsavedChanges());
    int error=0;try{root->objectMember("unbound",{}).object->assign("InputMask",VbaValue::string("99/99/00;0"));}
    catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);
    QLocale::setDefault(QLocale(QLocale::English,QLocale::UnitedStates));
    control->assign("InputMask",VbaValue::string("99/99/00;0"));
    assert(line->text()=="03/04/02"&&dateText()=="1902-03-04 11:22:33");
    type("2/29/24");assert(save()&&stored().toString()=="2024-02-29 00:00:00");
    line->setFocus();line->selectAll();QTest::keyClick(line,Qt::Key_Backspace);
    assert(save()&&stored().isNull()&&control->member("Value",{}).kind==VbaValue::Kind::Null);
    QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    control->assign("InputMask",VbaValue::string("99/99/00;0"));
    control->assign("AutoTab",VbaValue::logical(true));
    auto* mirror=preview.findChild<QLineEdit*>("access-control-mirror");assert(mirror);
    const auto waitTab=[] {QApplication::processEvents();QTest::qWait(10);};
    type("29.02.2");waitTab();assert(line->hasFocus()&&stored().isNull());
    QTest::keyClicks(line,"4");waitTab();assert(mirror->hasFocus()&&dateText()=="2024-02-29"&&stored().isNull());
    assert(save()&&stored().toString()=="2024-02-29 00:00:00");
    type("29.02.23");waitTab();assert(line->hasFocus()&&line->text()=="29.02.23"&&stored().toString()=="2024-02-29 00:00:00");
    type("1.3.24");waitTab();assert(line->hasFocus()); // optional slots not fully occupied
    assert(save()&&stored().toString()=="2024-03-01 00:00:00");
    root->assign("Tag",VbaValue::string("block"));
    type("02.03.24");waitTab();assert(line->hasFocus()&&line->text()=="02.03.24"&&stored().toString()=="2024-03-01 00:00:00");
    root->member("Undo",{});root->assign("Tag",VbaValue::string(""));
    line->setFocus();control->assign("Text",VbaValue::string("03.03.24"));waitTab();
    assert(line->hasFocus()&&line->text()=="03.03.24");
    root->member("Undo",{});assert(!preview.hasUnsavedChanges());
    control->assign("AutoTab",VbaValue::logical(false));
    type("04.03.24");waitTab();assert(line->hasFocus()&&save()&&stored().toString()=="2024-03-04 00:00:00");
    assert(preview.close());QLocale::setDefault(previousLocale);
}

void testEmptyReadOnlyFormExpressions() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","empty-read-only-form-expressions");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE lines(id INTEGER PRIMARY KEY,amount INTEGER)"));
    assert(sql.exec("INSERT INTO lines VALUES(1,17)"));
    assert(sql.exec("CREATE TABLE empty_editable(id INTEGER PRIMARY KEY,amount INTEGER)"));
    assert(sql.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB)"));
    const QByteArray readOnly=R"FORM(Begin Form
RecordSource ="lines"
AllowEdits = NotDefault
AllowAdditions = NotDefault
AllowDeletions = NotDefault
Begin Section
Begin TextBox
Name ="number"
ControlSource ="amount"
Width =1600
Height =300
End
End
End
)FORM";
    auto editable=readOnly;editable.replace(R"(RecordSource ="lines")",R"(RecordSource ="empty_editable")");
    editable.replace("AllowEdits = NotDefault\n","");editable.replace("AllowAdditions = NotDefault\n","");editable.replace("AllowDeletions = NotDefault\n","");
    for(const auto& entry:QList<QPair<QString,QByteArray>>{{"Closed lines",readOnly},{"Editable lines",editable}}) {
        assert(sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('form',?,?)"));
        sql.addBindValue(entry.first);sql.addBindValue(entry.second);assert(sql.exec());sql.finish();
    }
    const QByteArray parent=R"FORM(Begin Form
Begin Section
Begin Subform
Name ="child"
SourceObject ="Form.Closed lines"
Width =2400
Height =800
End
Begin Subform
Name ="editable"
SourceObject ="Form.Editable lines"
Top =900
Width =2400
Height =800
End
Begin TextBox
Name ="prior"
ControlSource ="=IIf(IsError([child].[Form]![number]),-1,[child].[Form]![number])"
Top =1800
End
Begin TextBox
Name ="flag"
ControlSource ="=IIf(IsError([child].[Form]![number]),0,1)"
Top =2100
End
Begin TextBox
Name ="editableValue"
ControlSource ="=IIf(IsError([editable].[Form]![number]),-1,[editable].[Form]![number])"
Top =2400
End
End
End
)FORM";
    AccessFormPreview preview("empty read-only form expression",parent,{},db);
    auto root=makePreviewFormObject(preview);
    auto child=root->objectMember("child",{}).object->member("Form",{}).object;
    assert(root->item("prior").asNumber()==17&&root->item("flag").asNumber()==1);
    assert(root->item("editableValue").kind==VbaValue::Kind::Null);
    // A real Null in a real row remains Null, not an unavailable control.
    assert(sql.exec("UPDATE lines SET amount=NULL WHERE id=1"));sql.finish();
    child->member("Requery",{});root->member("Recalc",{});
    assert(root->item("prior").kind==VbaValue::Kind::Null&&root->item("flag").asNumber()==1);
    assert(sql.exec("DELETE FROM lines"));sql.finish();child->member("Requery",{});root->member("Recalc",{});
    assert(root->item("prior").asNumber()==-1&&root->item("flag").asNumber()==0);
    // The expression-specific boundary is not a guessed direct VBA
    // control-property error or a change to an editable blank new record.
    assert(child->item("number").kind==VbaValue::Kind::Null&&root->item("editableValue").kind==VbaValue::Kind::Null);
    assert(sql.exec("INSERT INTO lines VALUES(2,29)"));sql.finish();child->member("Requery",{});root->member("Recalc",{});
    assert(root->item("prior").asNumber()==29&&root->item("flag").asNumber()==1);
    assert(preview.close());
}

void testCalendarControlDefaults() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","calendar-control-defaults");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE dates(id INTEGER PRIMARY KEY AUTOINCREMENT, morning DATETIME, moment DATETIME, fixed DATETIME, label TEXT)"));
    assert(sql.exec("INSERT INTO dates(morning,moment,fixed,label) VALUES('2001-01-01','2001-01-01 10:11:12','2001-01-02','existing')"));sql.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="dates"
Begin Section
Begin TextBox
Name ="morning"
ControlSource ="morning"
DefaultValue ="=DateAdd(\"d\",1,Date())"
Width =2500
Height =300
End
Begin TextBox
Name ="moment"
ControlSource ="moment"
DefaultValue ="Now()"
Top =400
Width =2500
Height =300
End
Begin TextBox
Name ="fixed"
ControlSource ="fixed"
DefaultValue ="=DateSerial(2024,2,29)"
Top =800
Width =2500
Height =300
End
Begin TextBox
Name ="unboundClock"
DefaultValue ="=TimeSerial(12,34,56)"
Top =1200
Width =2500
Height =300
End
Begin TextBox
Name ="label"
ControlSource ="label"
Top =1600
Width =2500
Height =300
End
End
End
)FORM";
    AccessFormPreview preview("calendar defaults",source,{},db);
    auto form=makePreviewFormObject(preview);
    assert(vbaDateText(form->item("morning").asNumber()).starts_with("2001-01-01"));
    assert(form->item("unboundClock").kind==VbaValue::Kind::Date);
    const auto expectedTime=vbaCalendarFunction("timeserial",{VbaValue::integer(12),VbaValue::integer(34),VbaValue::integer(56)});
    assert(form->item("unboundClock").asNumber()==expectedTime.asNumber());
    const auto before=QDateTime::currentDateTime();
    auto* selector=preview.findChild<QComboBox*>("access-record-selector");assert(selector);selector->setCurrentIndex(0);
    const auto after=QDateTime::currentDateTime();
    const auto asDate=[](const QString& value){return vbaDateValue(VbaValue::string(value.toStdString())).asNumber();};
    const auto morning=form->item("morning"),moment=form->item("moment"),fixed=form->item("fixed");
    assert(morning.kind==VbaValue::Kind::Date&&moment.kind==VbaValue::Kind::Date&&fixed.kind==VbaValue::Kind::Date);
    assert(morning.asNumber()>=asDate(before.date().addDays(1).toString(Qt::ISODate))&&morning.asNumber()<=asDate(after.date().addDays(1).toString(Qt::ISODate)));
    assert(moment.asNumber()>=asDate(before.toString("yyyy-MM-dd HH:mm:ss"))&&moment.asNumber()<=asDate(after.toString("yyyy-MM-dd HH:mm:ss")));
    assert(fixed.asNumber()==asDate("2024-02-29")&&!preview.hasUnsavedChanges());
    assert(sql.exec("SELECT count(*) FROM dates")&&sql.next()&&sql.value(0).toInt()==1);sql.finish();
    form->objectMember("label",{}).object->assign("Value",VbaValue::string("saved"));
    form->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT morning,moment,fixed FROM dates WHERE label='saved'")&&sql.next());
    assert(asDate(sql.value(0).toString())==morning.asNumber()&&asDate(sql.value(1).toString())==moment.asNumber()&&asDate(sql.value(2).toString())==fixed.asNumber());sql.finish();
    assert(preview.close());
}

void testControlDefaultReferences() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","control-default-references");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE refdefaults(id INTEGER PRIMARY KEY AUTOINCREMENT,base INTEGER,derived INTEGER,caption TEXT,label TEXT)"));
    assert(sql.exec("INSERT INTO refdefaults(base,derived,caption,label) VALUES(9,18,'existing','first')"));sql.finish();
    // Exported control order deliberately differs from actual tab order.
    const QByteArray source=R"FORM(Begin Form
RecordSource ="refdefaults"
Caption ="Different form caption"
Begin Section
Begin TextBox
Name ="Derived"
ControlSource ="derived"
DefaultValue ="=Forms![reference defaults]![BaseInput]*2"
TabIndex =2
Top =400
End
Begin TextBox
Name ="BaseInput"
ControlSource ="base"
DefaultValue ="=Round(3.5,0)"
TabIndex =1
End
Begin TextBox
Name ="CaptionValue"
ControlSource ="caption"
DefaultValue ="=UCase(\"mix\") & CStr([Derived])"
TabIndex =3
Top =800
End
Begin TextBox
Name ="LabelValue"
ControlSource ="label"
TabIndex =4
Top =1200
End
Begin TextBox
Name ="RefText"
DefaultValue ="=[SeedText] & \"!\""
TabIndex =20
Top =1600
End
Begin TextBox
Name ="SeedText"
DefaultValue ="=UCase(Trim(\" ab \"))"
TabIndex =19
Top =2000
End
Begin TextBox
Name ="InvalidForward"
DefaultValue ="=[LateText]"
TabIndex =21
Top =2400
End
Begin TextBox
Name ="LateText"
DefaultValue ="\"late\""
TabIndex =22
Top =2800
End
Begin TextBox
Name ="UnknownRef"
DefaultValue ="=[Unknown]"
TabIndex =23
Top =3200
End
Begin TextBox
Name ="QuotedText"
DefaultValue ="\"[not ref]\""
TabIndex =24
Top =3600
End
Begin TextBox
Name ="CrossBound"
DefaultValue ="=[BaseInput]"
TabIndex =25
Top =4000
End
Begin TextBox
Name ="QualifiedRef"
DefaultValue ="=Forms![reference defaults]!SeedText & \"?\""
TabIndex =26
Top =4400
End
Begin TextBox
Name ="WrongForm"
DefaultValue ="=Forms![Different form caption]!SeedText"
TabIndex =27
Top =4800
End
Begin TextBox
Name ="QualifiedForward"
DefaultValue ="=Forms![reference defaults]!SeedText"
TabIndex =18
Top =5200
End
End
End
)FORM";
    AccessFormPreview preview("reference defaults",source,{},db);
    auto root=makePreviewFormObject(preview);
    assert(preview.hasDataSource()&&root->item("BaseInput").asNumber()==9&&root->item("Derived").asNumber()==18&&root->item("CaptionValue").asText()=="existing");
    assert(root->item("SeedText").asText()=="AB"&&root->item("RefText").asText()=="AB!"&&root->item("QuotedText").asText()=="[not ref]"&&root->item("QualifiedRef").asText()=="AB?");
    for(const auto* name:{"InvalidForward","UnknownRef","CrossBound","WrongForm","QualifiedForward"}) {
        int error=0;try{(void)root->item(name);}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);
    }
    auto* selector=preview.findChild<QComboBox*>("access-record-selector");assert(selector);selector->setCurrentIndex(0);
    assert(root->item("BaseInput").asNumber()==4&&root->item("Derived").asNumber()==8&&root->item("CaptionValue").asText()=="MIX8"&&!preview.hasUnsavedChanges());
    assert(sql.exec("SELECT count(*) FROM refdefaults")&&sql.next()&&sql.value(0).toInt()==1);sql.finish();
    root->objectMember("LabelValue",{}).object->assign("Value",VbaValue::string("saved"));root->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT base,derived,caption FROM refdefaults WHERE label='saved'")&&sql.next()&&sql.value(0).toInt()==4&&sql.value(1).toInt()==8&&sql.value(2).toString()=="MIX8");sql.finish();
    assert(preview.close());

    // Native designer and real new-record buffers: a typed earlier check
    // box drives a group, that group drives a combo and a text field, whose
    // accepted bound key can be read by a later text control.
    assert(sql.exec("CREATE TABLE scalar_defaults(id INTEGER PRIMARY KEY AUTOINCREMENT,flag BOOLEAN,choice INTEGER,mirror INTEGER,picked TEXT,label TEXT,marker TEXT)"));
    assert(sql.exec("INSERT INTO scalar_defaults(flag,choice,mirror,picked,label,marker) VALUES(0,1,3,'1','existing','old')"));sql.finish();
    const QJsonArray options{QJsonObject{{"name","choiceOne"},{"caption","One"},{"value",1}},QJsonObject{{"name","choiceTwo"},{"caption","Two"},{"value",2}}};
    const QJsonArray controls{
        QJsonObject{{"type","CheckBox"},{"name","FlagInput"},{"control_source","flag"},{"default_value","True"},{"tab_index",1}},
        QJsonObject{{"type","OptionGroup"},{"name","ChoiceGroup"},{"control_source","choice"},{"default_value","=Abs([FlagInput])+1"},{"tab_index",2},{"width",2200},{"height",1200},{"options",options}},
        QJsonObject{{"type","TextBox"},{"name","MirrorValue"},{"control_source","mirror"},{"default_value","=[ChoiceGroup]*3"},{"tab_index",3}},
        QJsonObject{{"type","ComboBox"},{"name","KeyPicker"},{"control_source","picked"},{"row_source_type","Value List"},{"row_source","1;2"},{"default_value","=[ChoiceGroup]"},{"tab_index",4}},
        QJsonObject{{"type","TextBox"},{"name","LabelValue"},{"control_source","label"},{"default_value","=[KeyPicker] & \"!\""},{"tab_index",5}},
        QJsonObject{{"type","TextBox"},{"name","MarkerValue"},{"control_source","marker"},{"tab_index",6}}
    };
    const auto make=[&](const QJsonArray& definition,const QString& name){
        return linaccess::nativeStoredForm(name,{{"table","scalar_defaults"},{"fields",QJsonArray{"id"}},{"controls",definition}},db);
    };
    const auto authored=make(controls,"scalar reference defaults");
    AccessFormPreview scalar(authored.name,authored.layout,authored.code,db);
    auto scalarRoot=makePreviewFormObject(scalar);
    assert(scalarRoot->item("ChoiceGroup").asNumber()==1&&scalarRoot->item("LabelValue").asText()=="existing");
    auto* scalarSelector=scalar.findChild<QComboBox*>("access-record-selector");assert(scalarSelector);scalarSelector->setCurrentIndex(0);
    assert(scalarRoot->item("FlagInput").truthy()&&scalarRoot->item("ChoiceGroup").asNumber()==2);
    assert(scalarRoot->item("MirrorValue").asNumber()==6&&scalarRoot->item("KeyPicker").asText()=="2"&&scalarRoot->item("LabelValue").asText()=="2!");
    assert(!scalar.hasUnsavedChanges()&&sql.exec("SELECT COUNT(*) FROM scalar_defaults")&&sql.next()&&sql.value(0).toInt()==1);sql.finish();
    scalarRoot->objectMember("MarkerValue",{}).object->assign("Value",VbaValue::string("saved"));scalarRoot->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT flag,choice,mirror,picked,label FROM scalar_defaults WHERE marker='saved'")&&sql.next());
    assert(sql.value(0).toBool()&&sql.value(1).toInt()==2&&sql.value(2).toInt()==6&&sql.value(3).toString()=="2"&&sql.value(4).toString()=="2!");sql.finish();
    assert(scalar.close());
    auto invalid=controls;auto invalidGroup=invalid[1].toObject();invalidGroup["default_value"]="=Abs([FlagInput])+98";invalid[1]=invalidGroup;
    const auto invalidStored=make(invalid,"invalid scalar group default");
    AccessFormPreview badGroup(invalidStored.name,invalidStored.layout,invalidStored.code,db);
    auto badRoot=makePreviewFormObject(badGroup);
    auto* badSelector=badGroup.findChild<QComboBox*>("access-record-selector");assert(badSelector);badSelector->setCurrentIndex(0);
    int badValue=0;try{(void)badRoot->item("ChoiceGroup");}catch(const VbaRuntimeError& error){badValue=error.number;}assert(badValue==5&&!badGroup.hasUnsavedChanges());
    assert(badGroup.close()&&sql.exec("SELECT COUNT(*) FROM scalar_defaults")&&sql.next()&&sql.value(0).toInt()==2);sql.finish();
    auto forward=controls;auto forwardGroup=forward[1].toObject();forwardGroup["default_value"]="=[MirrorValue]";forward[1]=forwardGroup;
    int rejected=0;try{(void)make(forward,"forward scalar group default");}catch(const VbaRuntimeError& error){rejected=error.number;}assert(rejected==3251);

    // Saved source form identity, actual open same-project scalar values,
    // no cross-document commit or arbitrary form/object traversal.
    assert(sql.exec("CREATE TABLE source_defaults(id INTEGER PRIMARY KEY,seed TEXT,flag BOOLEAN)"));
    assert(sql.exec("INSERT INTO source_defaults VALUES(1,'alpha',-1)"));
    assert(sql.exec("CREATE TABLE target_defaults(id INTEGER PRIMARY KEY AUTOINCREMENT,label TEXT,choice INTEGER,marker TEXT)"));
    assert(sql.exec("INSERT INTO target_defaults(label,choice,marker) VALUES('existing',1,'old')"));
    assert(sql.exec("CREATE TABLE _la_objects(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,definition TEXT)"));
    const QJsonObject sourceDefinition{{"table","source_defaults"},{"fields",QJsonArray{"id","seed"}},
        {"controls",QJsonArray{QJsonObject{{"type","CheckBox"},{"name","SourceFlag"},{"control_source","flag"}}}}};
    const auto sourceStored=linaccess::nativeStoredForm("Source settings",sourceDefinition,db);
    assert(sql.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('form',?,?)"));
    sql.addBindValue(sourceStored.name);sql.addBindValue(QString::fromUtf8(QJsonDocument(sourceDefinition).toJson(QJsonDocument::Compact)));assert(sql.exec());sql.finish();
    const QJsonArray crossControls{
        QJsonObject{{"type","TextBox"},{"name","LabelInput"},{"control_source","label"},{"default_value","=[Forms]![Source settings]![seed] & \"!\""},{"tab_index",1}},
        QJsonObject{{"type","OptionGroup"},{"name","DefaultChoice"},{"control_source","choice"},{"default_value","=Abs(Formulare![Source settings]!SourceFlag)+1"},{"tab_index",2},{"width",2200},{"height",1200},{"options",options}},
        QJsonObject{{"type","TextBox"},{"name","MarkerInput"},{"control_source","marker"},{"tab_index",3}}
    };
    const auto target=[&](const QJsonArray& definition,const QString& name){
        return linaccess::nativeStoredForm(name,{{"table","target_defaults"},{"fields",QJsonArray{"id"}},{"controls",definition}},db);
    };
    const auto targetStored=target(crossControls,"Target settings");
    auto unknown=crossControls;auto wrong=unknown[0].toObject();wrong["default_value"]="=Forms![Not a saved form]![seed]";unknown[0]=wrong;
    rejected=0;try{(void)target(unknown,"unknown target");}catch(const VbaRuntimeError& error){rejected=error.number;}assert(rejected==3251);
    wrong["default_value"]="=Forms![Source settings]![Not a control]";unknown[0]=wrong;
    rejected=0;try{(void)target(unknown,"unknown control target");}catch(const VbaRuntimeError& error){rejected=error.number;}assert(rejected==3251);
    AccessFormPreview sourceForm(sourceStored.name,sourceStored.layout,sourceStored.code,db);sourceForm.show();QApplication::processEvents();
    auto sourceRoot=makePreviewFormObject(sourceForm);
    assert(sourceRoot->item("seed").asText()=="alpha"&&sourceRoot->item("SourceFlag").truthy());
    AccessFormPreview targetForm(targetStored.name,targetStored.layout,targetStored.code,db);
    auto targetRoot=makePreviewFormObject(targetForm);auto* targetSelector=targetForm.findChild<QComboBox*>("access-record-selector");assert(targetSelector);
    assert(targetRoot->item("LabelInput").asText()=="existing");
    targetSelector->setCurrentIndex(0);
    assert(targetRoot->item("LabelInput").asText()=="alpha!"&&targetRoot->item("DefaultChoice").asNumber()==2&&!targetForm.hasUnsavedChanges());
    targetRoot->objectMember("MarkerInput",{}).object->assign("Value",VbaValue::string("first"));targetRoot->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT label,choice FROM target_defaults WHERE marker='first'")&&sql.next()&&sql.value(0).toString()=="alpha!"&&sql.value(1).toInt()==2);sql.finish();
    sourceRoot->objectMember("seed",{}).object->assign("Value",VbaValue::string("beta"));assert(sourceForm.hasUnsavedChanges());
    targetSelector->setCurrentIndex(0);
    assert(targetRoot->item("LabelInput").asText()=="beta!"&&!targetForm.hasUnsavedChanges()&&sourceForm.hasUnsavedChanges());
    assert(sql.exec("SELECT seed FROM source_defaults WHERE id=1")&&sql.next()&&sql.value(0).toString()=="alpha");sql.finish();
    assert(targetForm.close());
    sourceRoot->assign("Dirty",VbaValue::logical(false));assert(sourceForm.close());
    // A same-named form in another project cannot supply the closed source.
    auto otherDb=QSqlDatabase::addDatabase("QSQLITE","external-default-other-project");otherDb.setDatabaseName(":memory:");assert(otherDb.open());
    QSqlQuery otherSql(otherDb);assert(otherSql.exec("CREATE TABLE source_defaults(id INTEGER PRIMARY KEY,seed TEXT,flag BOOLEAN)"));
    assert(otherSql.exec("INSERT INTO source_defaults VALUES(1,'wrong project',0)"));otherSql.finish();
    AccessFormPreview otherForm(sourceStored.name,sourceStored.layout,sourceStored.code,otherDb);otherForm.show();QApplication::processEvents();
    AccessFormPreview closedTarget(targetStored.name,targetStored.layout,targetStored.code,db);
    auto closedRoot=makePreviewFormObject(closedTarget);auto* closedSelector=closedTarget.findChild<QComboBox*>("access-record-selector");assert(closedSelector);closedSelector->setCurrentIndex(0);
    int missing=0;try{(void)closedRoot->item("LabelInput");}catch(const VbaRuntimeError& error){missing=error.number;}assert(missing==3251&&!closedTarget.hasUnsavedChanges());
    assert(closedTarget.close()&&otherForm.close());
    // Saved imported layout identity is also usable by native authoring,
    // without executing its original event code or evaluating its defaults.
    assert(sql.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB,status TEXT,format TEXT,source_sha256 TEXT)"));
    assert(sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes,status,format) VALUES('form','Imported source',?,'source_only','access-saveastext')"));
    sql.addBindValue(sourceStored.layout);assert(sql.exec());sql.finish();
    auto importedControls=crossControls;auto importedLabel=importedControls[0].toObject(),importedChoice=importedControls[1].toObject();
    importedLabel["default_value"]="=Forms![Imported source]!seed & \"!\"";
    importedChoice["default_value"]="=Abs(Forms![Imported source]!SourceFlag)+1";
    importedControls[0]=importedLabel;importedControls[1]=importedChoice;
    const auto importedTarget=target(importedControls,"Imported reference target");
    AccessFormPreview importedForm("Imported source",sourceStored.layout,{},db);importedForm.show();QApplication::processEvents();
    AccessFormPreview importedConsumer(importedTarget.name,importedTarget.layout,importedTarget.code,db);
    auto importedRoot=makePreviewFormObject(importedConsumer);auto* importedSelector=importedConsumer.findChild<QComboBox*>("access-record-selector");assert(importedSelector);importedSelector->setCurrentIndex(0);
    assert(importedRoot->item("LabelInput").asText()=="beta!"&&importedRoot->item("DefaultChoice").asNumber()==2);
    assert(importedConsumer.close()&&importedForm.close());
    AccessFormPreview duplicateOne(sourceStored.name,sourceStored.layout,sourceStored.code,db);
    AccessFormPreview duplicateTwo(sourceStored.name,sourceStored.layout,sourceStored.code,db);
    duplicateOne.show();duplicateTwo.show();QApplication::processEvents();
    AccessFormPreview ambiguousTarget(targetStored.name,targetStored.layout,targetStored.code,db);
    auto ambiguousRoot=makePreviewFormObject(ambiguousTarget);auto* ambiguousSelector=ambiguousTarget.findChild<QComboBox*>("access-record-selector");assert(ambiguousSelector);ambiguousSelector->setCurrentIndex(0);
    missing=0;try{(void)ambiguousRoot->item("LabelInput");}catch(const VbaRuntimeError& error){missing=error.number;}assert(missing==3251);
    assert(ambiguousTarget.close()&&duplicateOne.close()&&duplicateTwo.close());
    assert(sql.exec("SELECT COUNT(*) FROM target_defaults")&&sql.next()&&sql.value(0).toInt()==2);sql.finish();
}

void testControlDefaultInheritance() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","control-default-inheritance");db.setDatabaseName(":memory:");assert(db.open());
    auto dao=makeDaoDatabase(db),table=dao->member("CreateTableDef",{VbaValue::string("inherit_defaults")}).object;
    for(const auto& [name,type]:{std::pair{"id",4},std::pair{"inherited",4},std::pair{"override_value",4},std::pair{"label",10}}) {
        std::vector<VbaValue> args{VbaValue::string(name),VbaValue::integer(type)};if(type==10)args.push_back(VbaValue::longInteger(32));
        auto f=table->member("CreateField",args).object;
        if(std::string_view(name)=="id")f->assign("Attributes",VbaValue::longInteger(16));
        if(std::string_view(name)=="inherited")f->assign("DefaultValue",VbaValue::string("5"));
        if(std::string_view(name)=="override_value")f->assign("DefaultValue",VbaValue::string("7"));
        table->member("Fields",{}).object->member("Append",{VbaValue::reference(f)});
    }
    auto pk=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;pk->assign("Primary",VbaValue::logical(true));pk->member("Fields",{}).object->member("Append",{pk->member("CreateField",{VbaValue::string("id")})});
    table->member("Indexes",{}).object->member("Append",{VbaValue::reference(pk)});dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    dao->member("Execute",{VbaValue::string("INSERT INTO inherit_defaults(inherited,override_value,label) VALUES(40,50,'old')")});
    const QByteArray source=R"FORM(Begin Form
RecordSource ="inherit_defaults"
Begin Section
Begin TextBox
Name ="Inherited"
ControlSource ="inherited"
TabIndex =1
End
Begin TextBox
Name ="OverrideValue"
ControlSource ="override_value"
TabIndex =2
Top =400
End
Begin TextBox
Name ="LabelValue"
ControlSource ="label"
TabIndex =3
Top =800
End
End
End
)FORM";
    AccessFormPreview preview("precedence form",source,{},db);
    auto root=makePreviewFormObject(preview);
    auto inherited=root->objectMember("Inherited",{}).object,explicitDefault=root->objectMember("OverrideValue",{}).object;
    assert(inherited->member("DefaultValue",{}).asText().empty()&&explicitDefault->member("DefaultValue",{}).asText().empty());
    explicitDefault->assign("DefaultValue",VbaValue::string("=Forms![precedence form]!Inherited+4"));
    assert(root->item("Inherited").asNumber()==40&&root->item("OverrideValue").asNumber()==50&&!preview.hasUnsavedChanges());
    auto* selector=preview.findChild<QComboBox*>("access-record-selector");assert(selector);selector->setCurrentIndex(0);
    assert(root->item("Inherited").asNumber()==5&&root->item("OverrideValue").asNumber()==9&&!preview.hasUnsavedChanges());
    assert(inherited->member("DefaultValue",{}).asText().empty()&&explicitDefault->member("DefaultValue",{}).asText()=="=Forms![precedence form]!Inherited+4");
    QSqlQuery sql(db);assert(sql.exec("SELECT count(*) FROM inherit_defaults")&&sql.next()&&sql.value(0).toInt()==1);sql.finish();
    root->objectMember("LabelValue",{}).object->assign("Value",VbaValue::string("form default"));root->assign("Dirty",VbaValue::logical(false));
    dao->member("Execute",{VbaValue::string("INSERT INTO inherit_defaults(label) VALUES('dao default')")});
    assert(sql.exec("SELECT inherited,override_value,label FROM inherit_defaults ORDER BY id")&&sql.next()&&sql.value(0).toInt()==40&&sql.value(1).toInt()==50&&sql.value(2).toString()=="old");
    assert(sql.next()&&sql.value(0).toInt()==5&&sql.value(1).toInt()==9&&sql.value(2).toString()=="form default");
    assert(sql.next()&&sql.value(0).toInt()==5&&sql.value(1).toInt()==7&&sql.value(2).toString()=="dao default"&&!sql.next());sql.finish();
    assert(preview.close());
}

void testControlDefaults() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","control-default-values"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY AUTOINCREMENT,qty INTEGER DEFAULT 42,txt TEXT,empty TEXT,missing TEXT,flag INTEGER,opt TEXT,locked TEXT,server TEXT DEFAULT 'server')"));
    assert(sql.exec("INSERT INTO records(qty,txt,flag,opt,locked) VALUES(42,'existing',0,'a','persisted')"));
    assert(sql.exec("CREATE TABLE trace(event TEXT)"));
    const QByteArray source=R"FORM(Begin Form
RecordSource ="records"
AllowEdits =NotDefault
BeforeInsert ="[Event Procedure]"
OnDirty ="[Event Procedure]"
Begin
Begin TextBox
DefaultValue ="5"
End
End
Begin Section
Begin TextBox
Name ="id"
ControlSource ="id"
DefaultValue ="99"
Locked =NotDefault
End
Begin TextBox
Name ="qty"
ControlSource ="qty"
DefaultValue ="7"
OnChange ="[Event Procedure]"
Top =400
End
Begin TextBox
Name ="mirror"
ControlSource ="qty"
DefaultValue =""
Top =800
End
Begin TextBox
Name ="txt"
ControlSource ="txt"
DefaultValue ="\"A😀Z\""
Top =1200
End
Begin TextBox
Name ="empty"
ControlSource ="empty"
DefaultValue ="\"\""
Top =1600
End
Begin TextBox
Name ="missing"
ControlSource ="missing"
DefaultValue =""
Top =2000
End
Begin TextBox
Name ="locked"
ControlSource ="locked"
DefaultValue ="\"locked default\""
Locked =NotDefault
Top =2400
End
Begin CheckBox
Name ="flag"
Caption ="Flag"
ControlSource ="flag"
DefaultValue ="True"
Top =2800
End
Begin ComboBox
Name ="opt"
ControlSource ="opt"
RowSourceType ="Value List"
RowSource ="a;b"
DefaultValue ="\"b\""
Top =3200
End
Begin TextBox
Name ="unbound"
Top =3600
End
Begin TextBox
Name ="raw"
DefaultValue ="\"seed\""
InputMask ="Password"
Top =4000
End
Begin TextBox
Name ="null"
DefaultValue ="Null"
Top =4400
End
Begin CommandButton
Name ="remember"
Caption ="Remember"
OnClick ="[Event Procedure]"
Top =4800
End
End
End
)FORM";
    const QByteArray code=R"VBA(Sub remember_Click()
Me!qty.DefaultValue="11"
Me!txt.DefaultValue="""next"""
Me.Tag=Me!qty.DefaultValue & ":" & Me!txt.DefaultValue
End Sub
Sub Form_BeforeInsert(Cancel As Integer)
CurrentDb.Execute "INSERT INTO trace VALUES('before_insert')"
End Sub
Sub Form_Dirty(Cancel As Integer)
CurrentDb.Execute "INSERT INTO trace VALUES('dirty')"
End Sub
Sub qty_Change()
CurrentDb.Execute "INSERT INTO trace VALUES('change')"
End Sub
)VBA";
    const auto count=[&] { assert(sql.exec("SELECT COUNT(*) FROM records") && sql.next()); const auto value=sql.value(0).toInt(); sql.finish(); return value; };
    const auto events=[&](const char* event) { sql.prepare("SELECT COUNT(*) FROM trace WHERE event=?"); sql.addBindValue(event); assert(sql.exec() && sql.next()); const auto value=sql.value(0).toInt(); sql.finish(); return value; };
    const auto sequence=[&] { assert(sql.exec("SELECT seq FROM sqlite_sequence WHERE name='records'") && sql.next()); const auto value=sql.value(0).toInt(); sql.finish(); return value; };
    {
        AccessFormPreview untouched("untouched defaults",source,code,db); auto root=makePreviewFormObject(untouched);
        assert(root->item("qty").asNumber()==42 && root->item("txt").asText()=="existing");
        assert(root->item("unbound").asNumber()==5 && root->item("raw").asText()=="seed" && root->item("null").kind==VbaValue::Kind::Null);
        auto* selector=untouched.findChild<QComboBox*>("access-record-selector"); selector->setCurrentIndex(0);
        assert(root->item("qty").asNumber()==7 && root->item("mirror").asNumber()==7 && root->item("txt").asText()=="A😀Z");
        assert(root->item("empty").kind==VbaValue::Kind::Text && root->item("empty").asText().empty() && root->item("missing").kind==VbaValue::Kind::Null);
        assert(root->item("flag").truthy() && root->item("opt").asText()=="b" && root->item("locked").asText()=="locked default");
        assert(root->item("id").kind==VbaValue::Kind::Null && !untouched.hasUnsavedChanges() && count()==1 && sequence()==1);
        assert(events("before_insert")==0 && events("dirty")==0 && events("change")==0);
        assert(untouched.close() && count()==1 && sequence()==1);
    }
    AccessFormPreview form("control defaults",source,code,db); form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents();
    auto root=makePreviewFormObject(form); auto qty=root->objectMember("qty",{}).object; auto txt=root->objectMember("txt",{}).object;
    auto* selector=form.findChild<QComboBox*>("access-record-selector"); auto* editor=form.findChild<QLineEdit*>("access-control-qty");
    auto* raw=form.findChild<QLineEdit*>("access-control-raw"); auto* unbound=form.findChild<QLineEdit*>("access-control-unbound");
    auto* remember=form.findChild<QPushButton*>("access-control-remember"); assert(selector && editor && raw && unbound && remember);
    assert(qty->member("DefaultValue",{}).asText()=="7" && root->objectMember("mirror",{}).object->member("DefaultValue",{}).asText().empty());
    assert(raw->displayText()=="****" && !form.hasUnsavedChanges()); remember->click();
    assert(root->member("Tag",{}).asText()=="11:\"next\"" && qty->member("DefaultValue",{}).asText()=="11" && !form.hasUnsavedChanges());
    assert(root->item("qty").asNumber()==42 && root->item("txt").asText()=="existing");
    selector->setCurrentIndex(0); assert(root->item("qty").asNumber()==11 && root->item("mirror").asNumber()==11 && root->item("txt").asText()=="next");
    assert(!form.hasUnsavedChanges() && events("dirty")==0 && sequence()==1);
    qty->assign("DefaultValue",VbaValue::string("13")); assert(root->item("qty").asNumber()==11 && !form.hasUnsavedChanges());
    selector->setCurrentIndex(1); selector->setCurrentIndex(0); assert(root->item("qty").asNumber()==13 && root->item("mirror").asNumber()==13);
    unbound->setFocus(); unbound->selectAll(); QTest::keyClicks(unbound,"9"); selector->setCurrentIndex(1); selector->setCurrentIndex(0);
    assert(root->item("unbound").asText()=="9" && root->item("qty").asNumber()==13 && !form.hasUnsavedChanges());
    editor->setFocus(); editor->selectAll(); QTest::keyClicks(editor,"12");
    assert(events("before_insert")==1 && events("dirty")==1 && events("change")==2 && count()==1);
    root->assign("Dirty",VbaValue::logical(false));
    assert(count()==2 && sequence()==2 && !form.hasUnsavedChanges());
    assert(sql.exec("SELECT qty,txt,empty,missing,flag,opt,locked,server FROM records WHERE id=2") && sql.next());
    assert(sql.value(0).toInt()==12 && sql.value(1).toString()=="next" && !sql.value(2).isNull() && sql.value(2).toString().isEmpty() && sql.value(3).isNull());
    assert(sql.value(4).toBool() && sql.value(5).toString()=="b" && sql.value(6).toString()=="locked default" && sql.value(7).toString()=="server"); sql.finish();
    int number=0; try { qty->assign("DefaultValue",VbaValue{}); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; } assert(number==94 && qty->member("DefaultValue",{}).asText()=="13");
    number=0; try { qty->assign("DefaultValue",VbaValue::string(std::string(256,'x'))); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; } assert(number==5 && qty->member("DefaultValue",{}).asText()=="13");
    number=0; try { qty->member("DefaultValue",{VbaValue::numeric(1)}); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; } assert(number==450);
    number=0; try { root->objectMember("remember",{}).object->member("DefaultValue",{}); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; } assert(number==438);
    qty->assign("DefaultValue",VbaValue::numeric(17)); assert(qty->member("DefaultValue",{}).asText()=="17" && root->item("qty").asNumber()==12 && !form.hasUnsavedChanges());
    assert(form.close());
    auto bad=source; bad.replace("Name =\"txt\"\nControlSource =\"txt\"\nDefaultValue =\"\\\"A😀Z\\\"\"","Name =\"txt\"\nControlSource =\"txt\"\nDefaultValue =\"=DLookup(\\\"txt\\\",\\\"records\\\")\"");
    assert(bad!=source);
    AccessFormPreview unsupported("unsupported default expression",bad,code,db); auto failed=makePreviewFormObject(unsupported); auto field=failed->objectMember("txt",{}).object;
    auto* badSelector=unsupported.findChild<QComboBox*>("access-record-selector"); badSelector->setCurrentIndex(0);
    number=0; try { (void)field->member("Value",{}); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; }
    assert(number==3251 && !unsupported.hasUnsavedChanges() && count()==2);
    failed->objectMember("qty",{}).object->assign("Value",VbaValue::numeric(8)); number=0;
    try { failed->assign("Dirty",VbaValue::logical(false)); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; }
    assert(number==2501 && unsupported.hasUnsavedChanges() && count()==2 && sequence()==2);
    unsupported.show(); QApplication::setActiveWindow(&unsupported); QApplication::processEvents();
    auto* badEditor=unsupported.findChild<QLineEdit*>("access-control-txt"); assert(badEditor); badEditor->setFocus(); QTest::keyClicks(badEditor,"manual");
    failed->assign("Dirty",VbaValue::logical(false)); assert(count()==3 && field->member("Value",{}).asText()=="manual");
    assert(sql.exec("SELECT txt FROM records WHERE id=3") && sql.next() && sql.value(0).toString()=="manual"); sql.finish(); assert(unsupported.close());
    auto conflicting=source; conflicting.replace("Name =\"mirror\"\nControlSource =\"qty\"\nDefaultValue =\"\"","Name =\"mirror\"\nControlSource =\"qty\"\nDefaultValue =\"8\"");
    AccessFormPreview ambiguous("conflicting default expressions",conflicting,{},db); auto conflict=makePreviewFormObject(ambiguous); ambiguous.findChild<QComboBox*>("access-record-selector")->setCurrentIndex(0);
    for(const auto* name:{"qty","mirror"}) {
        number=0; try { (void)conflict->item(name); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; } assert(number==3251);
    }
    assert(!ambiguous.hasUnsavedChanges() && count()==3 && ambiguous.close());
    auto overflowing=source; overflowing.replace("Name =\"unbound\"\nTop =3600","Name =\"unbound\"\nDefaultValue =\"1e999\"\nTop =3600");
    AccessFormPreview overflow("overflow default literal",overflowing,{},db); auto overflowRoot=makePreviewFormObject(overflow); auto overflowField=overflowRoot->objectMember("unbound",{}).object;
    number=0; try { (void)overflowField->member("Value",{}); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; } assert(number==6);
    overflowField->assign("Value",VbaValue::errorValue(5)); assert(overflowField->member("Value",{}).kind==VbaValue::Kind::Error && overflowField->member("Value",{}).errorNumber==5);
    overflowField->assign("Value",VbaValue::string("fixed")); assert(overflowField->member("Value",{}).asText()=="fixed" && !overflow.hasUnsavedChanges());
    std::string emoji; for(int i=0;i<127;++i) emoji+="😀";
    number=0; try { overflowField->assign("DefaultValue",VbaValue::string("\""+emoji+"\"")); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; }
    assert(number==5 && overflowField->member("DefaultValue",{}).asText()=="1e999");
    class DefaultScalar final:public linaccess::VbaObject {
    public:
        int reads{};
        VbaValue scalarValue() override { ++reads; return VbaValue::string("3"); }
        VbaValue member(std::string_view,const std::vector<VbaValue>&) override { throw linaccess::VbaRuntimeError(438,"No default scalar members"); }
    };
    auto scalar=std::make_shared<DefaultScalar>(); overflowField->assign("DefaultValue",VbaValue::reference(scalar));
    assert(scalar->reads==1 && overflowField->member("DefaultValue",{}).asText()=="3" && overflowField->member("Value",{}).asText()=="fixed" && !overflow.hasUnsavedChanges());
    assert(overflow.close() && count()==3);
    AccessFormPreview report("report defaults","Begin Report\nBegin Section\nBegin TextBox\nName =\"field\"\nDefaultValue =\"5\"\nEnd\nEnd\nEnd",{},db);
    auto reportField=makePreviewFormObject(report)->objectMember("field",{}).object;
    number=0; try { reportField->member("DefaultValue",{}); } catch(const linaccess::VbaRuntimeError& failure) { number=failure.number; } assert(number==438);
    assert(report.close());
}

void testTextAlignment() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","text-alignment"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,n INTEGER,t TEXT,d DATETIME)"));
    assert(sql.exec("INSERT INTO records VALUES(1,12,'123','2026-01-02'),(2,34,'456','2026-03-04')"));
    const QByteArray layout=R"FORM(Begin Form
RecordSource ="records"
Begin
Begin TextBox
TextAlign =2
End
Begin Label
TextAlign =3
End
End
Begin Section
Begin TextBox
Name ="number"
ControlSource ="n"
TextAlign =0
End
Begin TextBox
Name ="text"
ControlSource ="t"
TextAlign =0
Top =400
End
Begin TextBox
Name ="date"
ControlSource ="d"
TextAlign =0
Top =800
End
Begin TextBox
Name ="center"
ControlSource ="t"
Top =1200
End
Begin TextBox
Name ="unbound"
DefaultValue ="7"
TextAlign =0
Top =1600
End
Begin TextBox
Name ="calculated"
ControlSource ="=[number]+1"
TextAlign =0
Top =2000
End
Begin Label
Name ="caption"
Caption ="123"
Top =2400
End
Begin CommandButton
Name ="style"
OnClick ="[Event Procedure]"
Top =2800
End
End
End
)FORM";
    const QByteArray code="Sub style_Click()\nMe!number.TextAlign=2\nMe!caption.TextAlign=1\nEnd Sub\n";
    const auto parsed=linaccess::parseAccessFormLayout(QString::fromUtf8(layout));
    assert(parsed.controls[0].textAlign==0 && parsed.controls[3].textAlign==2 && parsed.controls[6].textAlign==3);
    AccessFormPreview form("alignment",layout,code,db); form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents();
    auto root=makePreviewFormObject(form);
    const auto object=[&](const char* name) { return root->objectMember(name,{}).object; };
    const auto editor=[&](const char* name) { auto* value=form.findChild<QLineEdit*>(QString("access-control-")+name); assert(value); return value; };
    auto* number=editor("number"); auto* text=editor("text"); auto* date=editor("date"); auto* center=editor("center");
    auto* unbound=editor("unbound"); auto* calculated=editor("calculated");
    auto* caption=form.findChild<QLabel*>("access-control-caption"); auto* button=form.findChild<QPushButton*>("access-control-style");
    auto* selector=form.findChild<QComboBox*>("access-record-selector"); assert(caption && button && selector);
    const auto horizontal=[](Qt::Alignment alignment) { return alignment&Qt::AlignHorizontal_Mask; };
    const auto aligned=[&](QLineEdit* field,Qt::AlignmentFlag expected) { assert(horizontal(field->alignment())==(expected|Qt::AlignAbsolute)); };
    aligned(number,Qt::AlignRight); aligned(text,Qt::AlignLeft); aligned(date,Qt::AlignRight);
    aligned(center,Qt::AlignHCenter); aligned(unbound,Qt::AlignRight); aligned(calculated,Qt::AlignRight);
    assert(horizontal(caption->alignment())==(Qt::AlignRight|Qt::AlignAbsolute));
    object("unbound")->assign("Value",VbaValue::string("123")); aligned(unbound,Qt::AlignLeft);
    object("unbound")->assign("Value",VbaValue::currency(12500)); aligned(unbound,Qt::AlignRight);
    object("unbound")->assign("Value",VbaValue{}); aligned(unbound,Qt::AlignLeft);
    object("unbound")->assign("Value",VbaValue::numeric(9)); aligned(unbound,Qt::AlignRight);
    assert(!form.hasUnsavedChanges());
    number->setFocus(); number->selectAll(); QTest::keyClicks(number,"27"); number->setSelection(0,1);
    assert(number->hasFocus() && object("number")->member("Text",{}).asText()=="27" && object("number")->member("Value",{}).asNumber()==12);
    button->click();
    const auto click=form.eventResult("control:style:Click"); assert(click && click->status==linaccess::VbaExecutionStatus::Completed);
    aligned(number,Qt::AlignHCenter); assert(horizontal(caption->alignment())==(Qt::AlignLeft|Qt::AlignAbsolute));
    assert(number->hasFocus() && number->selectionStart()==0 && number->selectedText()=="2" && form.hasUnsavedChanges());
    assert(object("number")->member("Value",{}).asNumber()==12 && calculated->text()=="13");
    assert(sql.exec("SELECT n FROM records WHERE id=1") && sql.next() && sql.value(0).toInt()==12); sql.finish();
    for (const auto& item:std::vector<std::pair<VbaValue,int>>{{VbaValue{},94},{VbaValue::string("bad"),13},{VbaValue::numeric(-1),6},{VbaValue::numeric(256),6},{VbaValue::numeric(5),5},{VbaValue::numeric(4),3251}}) {
        int error=0; try { object("number")->assign("TextAlign",item.first); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
        assert(error==item.second && object("number")->member("TextAlign",{}).asNumber()==2); aligned(number,Qt::AlignHCenter);
    }
    int error=0; try { object("style")->assign("TextAlign",VbaValue::numeric(1)); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==438);
    error=0; try { object("number")->member("TextAlign",{VbaValue::numeric(1)}); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==450);
    class AlignmentScalar final:public linaccess::VbaObject {
    public:
        int reads{};
        VbaValue scalarValue() override { ++reads; return VbaValue::numeric(2.5); }
        VbaValue member(std::string_view,const std::vector<VbaValue>&) override { throw linaccess::VbaRuntimeError(438,"No members"); }
    };
    object("number")->assign("TextAlign",VbaValue::numeric(1));
    auto scalar=std::make_shared<AlignmentScalar>(); object("number")->assign("TextAlign",VbaValue::reference(scalar));
    assert(scalar->reads==1 && object("number")->member("TextAlign",{}).asNumber()==2); aligned(number,Qt::AlignHCenter);
    root->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT n,t FROM records WHERE id=1") && sql.next() && sql.value(0).toInt()==27 && sql.value(1).toString()=="123"); sql.finish();
    assert(calculated->text()=="28"); aligned(calculated,Qt::AlignRight);
    selector->setCurrentIndex(2); assert(number->text()=="34" && date->text().startsWith("2026-03-04")); aligned(number,Qt::AlignHCenter); aligned(date,Qt::AlignRight);
    object("number")->assign("TextAlign",VbaValue::numeric(1)); aligned(number,Qt::AlignLeft);
    object("number")->assign("TextAlign",VbaValue::numeric(3)); aligned(number,Qt::AlignRight);
    object("number")->assign("TextAlign",VbaValue::numeric(0)); aligned(number,Qt::AlignRight);
    root->member("Requery",{}); aligned(number,Qt::AlignRight); aligned(center,Qt::AlignHCenter);
    assert(!form.hasUnsavedChanges() && form.close());
    AccessFormPreview reopened("fresh alignment",layout,{},db); assert(makePreviewFormObject(reopened)->objectMember("number",{}).object->member("TextAlign",{}).asNumber()==0); assert(reopened.close());
    assert(sql.exec("CREATE VIEW read_only_source AS SELECT n,t FROM records"));
    auto readOnlyLayout=layout; readOnlyLayout.replace("RecordSource =\"records\"","RecordSource =\"read_only_source\"");
    AccessFormPreview readOnly("read-only alignment",readOnlyLayout,{},db);
    auto readOnlyObject=makePreviewFormObject(readOnly)->objectMember("number",{}).object;
    auto* readOnlyEditor=readOnly.findChild<QLineEdit*>("access-control-number"); assert(readOnlyEditor && readOnlyEditor->isReadOnly());
    aligned(readOnlyEditor,Qt::AlignRight); readOnlyObject->assign("TextAlign",VbaValue::numeric(1)); aligned(readOnlyEditor,Qt::AlignLeft);
    error=0; try { readOnlyObject->assign("Value",VbaValue::numeric(99)); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
    assert(error==2448 && readOnlyEditor->isReadOnly() && !readOnly.hasUnsavedChanges() && readOnly.close());
    AccessFormPreview report("alignment report","Begin Report\nBegin Section\nBegin Label\nName =\"label\"\nTextAlign =2\nCaption =\"Caption\"\nEnd\nEnd\nEnd",{},db);
    auto reportLabel=makePreviewFormObject(report)->objectMember("label",{}).object;
    assert(reportLabel->member("TextAlign",{}).asNumber()==2);
    error=0; try { reportLabel->assign("TextAlign",VbaValue::numeric(1)); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
    assert(error==3251 && reportLabel->member("TextAlign",{}).asNumber()==2 && report.close());
    for(const auto* setting:{"-1","5","bad"}) {
        bool rejected=false; try { linaccess::parseAccessFormLayout(QString("Begin Form\nBegin Section\nBegin TextBox\nName =\"field\"\nTextAlign =")+setting+"\nEnd\nEnd\nEnd"); } catch(const std::exception&) { rejected=true; } assert(rejected);
    }
    error=0; try { AccessFormPreview distributed("unsupported distribution","Begin Form\nBegin Section\nBegin TextBox\nName =\"field\"\nTextAlign =4\nEnd\nEnd\nEnd",{},db); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==3251);
}

void testForeColor() {
    using linaccess::VbaValue;
    auto native=QApplication::palette(); auto custom=native;
    custom.setColor(QPalette::Active,QPalette::Text,QColor(12,34,56));
    custom.setColor(QPalette::Active,QPalette::ButtonText,QColor(65,43,21));
    QApplication::setPalette(custom);
    auto db=QSqlDatabase::addDatabase("QSQLITE","forecolor"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,value TEXT)"));
    assert(sql.exec("INSERT INTO records VALUES(1,'one'),(2,'two')"));
    const QByteArray source=R"FORM(Begin Form
RecordSource ="records"
Begin
Begin TextBox
ForeColor =255
End
Begin Label
ForeColor =16711680
End
End
Begin Section
Begin TextBox
Name ="editor"
ControlSource ="value"
InputMask ="Password"
ForeColor =1193046
End
Begin TextBox
Name ="sibling"
ControlSource ="value"
Top =400
End
Begin Label
Name ="label"
Caption ="Literal"
Top =800
End
Begin CommandButton
Name ="paint"
ForeColor =-2147483630
OnClick ="[Event Procedure]"
Top =1200
End
Begin ComboBox
Name ="combo"
RowSourceType ="Value List"
RowSource ="one;two"
ForeColor =32768
Top =1600
End
Begin CheckBox
Name ="check"
ForeColor =65280
Top =2000
End
Begin Rectangle
Name ="shape"
ForeColor =255
Top =2400
End
Begin TextBox
Name ="black"
ForeColor =0
Top =2800
End
End
End
)FORM";
    const QByteArray code="Sub paint_Click()\nMe!editor.ForeColor=RGB(0,0,255)\nMe!combo.ForeColor=RGB(255,0,0)\nMe!label.ForeColor=RGB(0,255,0)\nMe!check.ForeColor=RGB(255,255,0)\nEnd Sub\nSub LegacyColor()\nMe!editor.ForeColor=QBColor(12)\nEnd Sub\n";
    const auto parsed=linaccess::parseAccessFormLayout(QString::fromUtf8(source));
    assert(parsed.controls[0].foreColor==1193046 && parsed.controls[1].foreColor==255 && parsed.controls[2].foreColor==16711680);
    AccessFormPreview form("colors",source,code,db); form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents();
    auto root=makePreviewFormObject(form);
    const auto object=[&](const char* name) { return root->objectMember(name,{}).object; };
    auto* editor=form.findChild<QLineEdit*>("access-control-editor"); auto* sibling=form.findChild<QLineEdit*>("access-control-sibling");
    auto* label=form.findChild<QLabel*>("access-control-label"); auto* button=form.findChild<QPushButton*>("access-control-paint");
    auto* combo=form.findChild<QComboBox*>("access-control-combo"); auto* check=form.findChild<QCheckBox*>("access-control-check");
    auto* selector=form.findChild<QComboBox*>("access-record-selector"); assert(editor && sibling && label && button && combo && check && selector);
    const auto color=[](QWidget* widget,QPalette::ColorRole role=QPalette::Text) { return widget->palette().color(QPalette::Active,role); };
    assert(color(editor)==QColor(86,52,18) && color(sibling)==QColor(255,0,0));
    assert(color(label,QPalette::WindowText)==QColor(0,0,255) && color(button,QPalette::ButtonText)==QColor(65,43,21));
    assert(object("paint")->member("ForeColor",{}).asNumber()==-2147483630.0);
    assert(color(form.findChild<QLineEdit*>("access-control-black"))==QColor(0,0,0) && object("black")->member("ForeColor",{}).asNumber()==0);
    if (!(color(combo)==QColor(0,128,0) && color(combo->lineEdit())==QColor(0,128,0) && color(combo->view())==QColor(0,128,0)))
        std::cerr<<"Synthetic combo color: control="<<color(combo).name().toStdString()<<", editor="<<color(combo->lineEdit()).name().toStdString()<<", popup="<<color(combo->view()).name().toStdString()<<"\n";
    assert(color(combo)==QColor(0,128,0) && color(combo->lineEdit())==QColor(0,128,0) && color(combo->view())==QColor(0,128,0));
    const auto font=editor->font(); const auto disabled=editor->palette().color(QPalette::Disabled,QPalette::Text);
    const auto selected=editor->palette().color(QPalette::Active,QPalette::HighlightedText);
    editor->setFocus(); editor->selectAll(); QTest::keyClicks(editor,"fresh"); editor->setSelection(1,3);
    button->click(); const auto click=form.eventResult("control:paint:Click"); assert(click && click->status==linaccess::VbaExecutionStatus::Completed);
    assert(color(editor)==QColor(0,0,255) && color(sibling)==QColor(255,0,0) && color(label,QPalette::WindowText)==QColor(0,255,0));
    assert(color(check,QPalette::WindowText)==QColor(255,255,0) && color(combo->lineEdit())==QColor(255,0,0) && color(combo->view())==QColor(255,0,0));
    const auto rendered=label->grab().toImage(); int greenPixels=0;
    for(int y=0;y<rendered.height();++y) for(int x=0;x<rendered.width();++x) {
        const auto pixel=rendered.pixelColor(x,y);
        if(pixel.green()>pixel.red()+80 && pixel.green()>pixel.blue()+80) ++greenPixels;
    }
    assert(greenPixels>0);
    auto* canvas=form.findChild<QWidget*>("access-form-canvas"); assert(canvas);
    const auto background=canvas->grab().toImage();
    assert(background.pixelColor(background.width()-1,background.height()-1)==QApplication::palette().color(QPalette::Window));
    std::vector<VbaValue> noColorArguments;
    assert(form.executeProcedure("LegacyColor",noColorArguments).status==linaccess::VbaExecutionStatus::Completed && color(editor)==QColor(255,0,0));
    object("editor")->assign("ForeColor",makePreviewApplicationObject(form)->member("Eval",{VbaValue::string("QBColor(9)")}));
    assert(color(editor)==QColor(0,0,255));
    assert(editor->font()==font && editor->hasFocus() && editor->selectionStart()==1 && editor->selectedText()=="res" && editor->displayText()=="*****");
    assert(object("editor")->member("Text",{}).asText()=="fresh" && object("editor")->member("Value",{}).asText()=="one" && form.hasUnsavedChanges());
    assert(sql.exec("SELECT value FROM records WHERE id=1") && sql.next() && sql.value(0).toString()=="one"); sql.finish();
    for(const auto& item:std::vector<std::pair<VbaValue,int>>{{VbaValue{},94},{VbaValue::string("bad"),13},{VbaValue::numeric(2147483648.0),6},{VbaValue::numeric(-2147483649.0),6},{VbaValue::numeric(-1),3251},{VbaValue::numeric(16777216),3251},{VbaValue::numeric(-2147483631.0),3251}}) {
        int error=0; try { object("editor")->assign("ForeColor",item.first); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
        assert(error==item.second && object("editor")->member("ForeColor",{}).asNumber()==16711680 && color(editor)==QColor(0,0,255));
    }
    object("editor")->assign("ForeColor",VbaValue::numeric(-2147483640.0)); assert(color(editor)==QColor(12,34,56));
    assert(object("editor")->member("ForeColor",{}).asNumber()==-2147483640.0);
    object("editor")->assign("ForeColor",VbaValue::numeric(-2147483630.0)); assert(color(editor)==QColor(65,43,21));
    class ColorScalar final:public linaccess::VbaObject {
    public:
        int reads{};
        VbaValue scalarValue() override { ++reads; return VbaValue::numeric(255.5); }
        VbaValue member(std::string_view,const std::vector<VbaValue>&) override { throw linaccess::VbaRuntimeError(438,"No members"); }
    };
    auto scalar=std::make_shared<ColorScalar>(); object("editor")->assign("ForeColor",VbaValue::reference(scalar));
    assert(scalar->reads==1 && object("editor")->member("ForeColor",{}).asNumber()==256 && color(editor)==QColor(0,1,0));
    assert(editor->palette().color(QPalette::Disabled,QPalette::Text)==disabled && editor->palette().color(QPalette::Active,QPalette::HighlightedText)==selected);
    int error=0; try { object("shape")->assign("ForeColor",VbaValue::numeric(255)); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==438);
    error=0; try { object("editor")->member("ForeColor",{VbaValue::numeric(1)}); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==450);
    root->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT value FROM records WHERE id=1") && sql.next() && sql.value(0).toString()=="fresh"); sql.finish();
    selector->setCurrentIndex(2); assert(editor->text()=="two" && color(editor)==QColor(0,1,0));
    object("combo")->member("Requery",{}); assert(combo->count()==2 && color(combo->view())==QColor(255,0,0) && color(combo->lineEdit())==QColor(255,0,0));
    assert(!form.hasUnsavedChanges() && form.close());
    error=0; try { object("editor")->member("ForeColor",{}); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==2450);
    AccessFormPreview fresh("fresh colors",source,{},db); assert(fresh.findChild<QLineEdit*>("access-control-editor")->palette().color(QPalette::Active,QPalette::Text)==QColor(86,52,18)); assert(fresh.close());
    assert(sql.exec("CREATE VIEW read_only_colors AS SELECT * FROM records")); auto readOnlySource=source; readOnlySource.replace("RecordSource =\"records\"","RecordSource =\"read_only_colors\"");
    AccessFormPreview readOnly("read-only colors",readOnlySource,{},db); auto readOnlyField=makePreviewFormObject(readOnly)->objectMember("editor",{}).object;
    readOnlyField->assign("ForeColor",VbaValue::numeric(255)); auto* locked=readOnly.findChild<QLineEdit*>("access-control-editor");
    assert(locked && locked->isReadOnly() && color(locked)==QColor(255,0,0));
    error=0; try { readOnlyField->assign("Value",VbaValue::string("blocked")); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
    assert(error==2448 && !readOnly.hasUnsavedChanges() && readOnly.close());
    AccessFormPreview report("report colors","Begin Report\nBegin Section\nBegin Label\nName =\"label\"\nForeColor =255\nCaption =\"Caption\"\nEnd\nEnd\nEnd",{},db);
    auto reportLabel=makePreviewFormObject(report)->objectMember("label",{}).object; assert(reportLabel->member("ForeColor",{}).asNumber()==255);
    error=0; try { reportLabel->assign("ForeColor",VbaValue::numeric(65280)); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
    assert(error==3251 && reportLabel->member("ForeColor",{}).asNumber()==255 && report.close());
    AccessFormPreview defaultColor("native color default","Begin Form\nBegin Section\nBegin TextBox\nName =\"field\"\nEnd\nEnd\nEnd",{},db);
    assert(makePreviewFormObject(defaultColor)->objectMember("field",{}).object->member("ForeColor",{}).asNumber()==(12|(34<<8)|(56<<16)));
    assert(!defaultColor.hasUnsavedChanges() && defaultColor.close());
    bool rejected=false; try { linaccess::parseAccessFormLayout("Begin Form\nBegin Section\nBegin TextBox\nName =\"field\"\nForeColor =2147483648\nEnd\nEnd\nEnd"); } catch(const std::exception&) { rejected=true; } assert(rejected);
    error=0; try { AccessFormPreview unsupported("unsupported color","Begin Form\nBegin Section\nBegin TextBox\nName =\"field\"\nForeColor =-2147483631\nEnd\nEnd\nEnd",{},db); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==3251);
    QApplication::setPalette(native);
}

void testControlBackgrounds() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","control-backgrounds"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,value TEXT)"));
    assert(sql.exec("INSERT INTO records VALUES(1,'one'),(2,'two')"));
    const QByteArray source=R"FORM(Begin Form
RecordSource ="records"
Begin
Begin TextBox
BackColor =65535
BackStyle =1
End
Begin Label
BackColor =255
BackStyle =0
End
End
Begin Section
Begin TextBox
Name ="editor"
ControlSource ="value"
InputMask ="Password"
ForeColor =16711680
BackColor =65280
End
Begin TextBox
Name ="sibling"
ControlSource ="value"
Top =400
End
Begin Label
Name ="label"
Caption ="Label"
Top =800
End
Begin Label
Name ="opaque"
Caption ="Opaque"
BackStyle =1
Top =1200
End
Begin CommandButton
Name ="paint"
OnClick ="[Event Procedure]"
Top =1600
End
Begin TextBox
Name ="black"
BackColor =0
Top =2000
End
End
End
)FORM";
    const QByteArray code="Sub paint_Click()\nMe!editor.BackStyle=0\nMe!label.BackStyle=1\nMe!label.BackColor=RGB(0,0,255)\nEnd Sub\n";
    const auto parsed=linaccess::parseAccessFormLayout(QString::fromUtf8(source));
    assert(parsed.controls[0].backColor==65280 && parsed.controls[1].backColor==65535);
    assert(parsed.controls[2].backStyle==0 && parsed.controls[3].backStyle==1 && parsed.controls[5].backColor==0);
    AccessFormPreview form("backgrounds",source,code,db); form.show(); QApplication::setActiveWindow(&form); QApplication::processEvents();
    auto root=makePreviewFormObject(form); const auto object=[&](const char* name) { return root->objectMember(name,{}).object; };
    auto* editor=form.findChild<QLineEdit*>("access-control-editor"); auto* sibling=form.findChild<QLineEdit*>("access-control-sibling");
    auto* label=form.findChild<QLabel*>("access-control-label"); auto* opaque=form.findChild<QLabel*>("access-control-opaque");
    auto* black=form.findChild<QLineEdit*>("access-control-black"); auto* button=form.findChild<QPushButton*>("access-control-paint");
    auto* canvas=form.findChild<QWidget*>("access-form-canvas"); auto* selector=form.findChild<QComboBox*>("access-record-selector");
    assert(editor && sibling && label && opaque && black && button && canvas && selector);
    const auto sample=[&](QWidget* widget) { const auto image=canvas->grab().toImage(); const auto point=widget->mapTo(canvas,QPoint(widget->width()-10,widget->height()/2)); return image.pixelColor(qRound(point.x()*image.devicePixelRatio()),qRound(point.y()*image.devicePixelRatio())); };
    assert(sample(editor)==QColor(0,255,0) && sample(sibling)==QColor(255,255,0));
    assert(sample(label)==QApplication::palette().color(QPalette::Window) && sample(opaque)==QColor(255,0,0) && sample(black)==QColor(0,0,0));
    assert(!label->autoFillBackground() && opaque->autoFillBackground());
    const auto font=editor->font(); const auto foreground=editor->palette().color(QPalette::Active,QPalette::Text);
    editor->setFocus(); editor->selectAll(); QTest::keyClicks(editor,"fresh"); editor->setSelection(1,3);
    button->click(); const auto click=form.eventResult("control:paint:Click"); assert(click && click->status==linaccess::VbaExecutionStatus::Completed);
    assert(sample(editor)==QApplication::palette().color(QPalette::Window) && sample(label)==QColor(0,0,255));
    assert(object("editor")->member("BackStyle",{}).asNumber()==0 && object("editor")->member("BackColor",{}).asNumber()==65280);
    assert(editor->hasFocus() && editor->selectionStart()==1 && editor->selectedText()=="res" && editor->displayText()=="*****");
    assert(editor->font()==font && editor->palette().color(QPalette::Active,QPalette::Text)==foreground && form.hasUnsavedChanges());
    assert(object("editor")->member("Value",{}).asText()=="one" && object("editor")->member("Text",{}).asText()=="fresh");
    assert(sql.exec("SELECT value FROM records WHERE id=1") && sql.next() && sql.value(0).toString()=="one"); sql.finish();
    object("editor")->assign("BackColor",VbaValue::numeric(255)); assert(sample(editor)==QApplication::palette().color(QPalette::Window));
    object("editor")->assign("BackStyle",VbaValue::numeric(1)); assert(sample(editor)==QColor(255,0,0));
    for(const auto& item:std::vector<std::pair<VbaValue,int>>{{VbaValue{},94},{VbaValue::string("bad"),13},{VbaValue::numeric(-1),6},{VbaValue::numeric(256),6},{VbaValue::numeric(2),5}}) {
        int error=0; try { object("editor")->assign("BackStyle",item.first); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
        assert(error==item.second && object("editor")->member("BackStyle",{}).asNumber()==1 && sample(editor)==QColor(255,0,0));
    }
    for(const auto& item:std::vector<std::pair<VbaValue,int>>{{VbaValue{},94},{VbaValue::string("bad"),13},{VbaValue::numeric(2147483648.0),6},{VbaValue::numeric(-2147483631.0),3251}}) {
        int error=0; try { object("editor")->assign("BackColor",item.first); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
        assert(error==item.second && object("editor")->member("BackColor",{}).asNumber()==255 && sample(editor)==QColor(255,0,0));
    }
    object("editor")->assign("BackColor",VbaValue::numeric(-2147483643.0)); assert(sample(editor)==QApplication::palette().color(QPalette::Active,QPalette::Base));
    object("editor")->assign("BackColor",VbaValue::numeric(-2147483633.0)); assert(sample(editor)==QApplication::palette().color(QPalette::Active,QPalette::Button));
    class BackgroundScalar final:public linaccess::VbaObject {
    public:
        int reads{};
        VbaValue scalarValue() override { ++reads; return VbaValue::numeric(0.5); }
        VbaValue member(std::string_view,const std::vector<VbaValue>&) override { throw linaccess::VbaRuntimeError(438,"No members"); }
    };
    auto scalar=std::make_shared<BackgroundScalar>(); object("editor")->assign("BackStyle",VbaValue::reference(scalar));
    assert(scalar->reads==1 && object("editor")->member("BackStyle",{}).asNumber()==0 && sample(editor)==QApplication::palette().color(QPalette::Window));
    object("editor")->assign("BackStyle",VbaValue::numeric(1));
    int error=0; try { object("paint")->assign("BackColor",VbaValue::numeric(255)); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==438);
    error=0; try { object("editor")->member("BackStyle",{VbaValue::numeric(1)}); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==450);
    root->assign("Dirty",VbaValue::logical(false));
    assert(sql.exec("SELECT value FROM records WHERE id=1") && sql.next() && sql.value(0).toString()=="fresh"); sql.finish();
    selector->setCurrentIndex(2); assert(editor->text()=="two" && sample(editor)==QApplication::palette().color(QPalette::Active,QPalette::Button));
    object("editor")->assign("BackStyle",VbaValue::numeric(0)); root->member("Requery",{}); assert(sample(editor)==QApplication::palette().color(QPalette::Window));
    assert(!form.hasUnsavedChanges() && form.close());
    AccessFormPreview fresh("fresh backgrounds",source,{},db); auto freshRoot=makePreviewFormObject(fresh);
    assert(freshRoot->objectMember("editor",{}).object->member("BackStyle",{}).asNumber()==1 && freshRoot->objectMember("editor",{}).object->member("BackColor",{}).asNumber()==65280); assert(fresh.close());
    assert(sql.exec("CREATE VIEW read_only_backgrounds AS SELECT * FROM records")); auto readOnlySource=source; readOnlySource.replace("RecordSource =\"records\"","RecordSource =\"read_only_backgrounds\"");
    AccessFormPreview readOnly("readonly backgrounds",readOnlySource,{},db); auto field=makePreviewFormObject(readOnly)->objectMember("editor",{}).object;
    field->assign("BackColor",VbaValue::numeric(255)); field->assign("BackStyle",VbaValue::numeric(0));
    assert(readOnly.findChild<QLineEdit*>("access-control-editor")->isReadOnly());
    error=0; try { field->assign("Value",VbaValue::string("blocked")); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==2448 && !readOnly.hasUnsavedChanges() && readOnly.close());
    AccessFormPreview report("report background","Begin Report\nBegin Section\nBegin Label\nName =\"label\"\nBackStyle =1\nBackColor =65280\nEnd\nEnd\nEnd",{},db);
    auto reportLabel=makePreviewFormObject(report)->objectMember("label",{}).object;
    for(const auto* property:{"BackColor","BackStyle"}) { error=0; try { reportLabel->assign(property,VbaValue::numeric(0)); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==3251); }
    assert(reportLabel->member("BackColor",{}).asNumber()==65280 && reportLabel->member("BackStyle",{}).asNumber()==1 && report.close());
    for(const auto* property:{"BackStyle =2","BackColor =2147483648"}) {
        bool rejected=false; try { linaccess::parseAccessFormLayout(QString("Begin Form\nBegin Section\nBegin TextBox\nName =\"field\"\n")+property+"\nEnd\nEnd\nEnd"); } catch(const std::exception&) { rejected=true; } assert(rejected);
    }
}

void testOriginalBackgrounds(const QDir& directory,const QJsonArray& objects) {
    auto db=QSqlDatabase::addDatabase("QSQLITE","original-background-empty"); db.setDatabaseName(":memory:"); assert(db.open());
    int documents=0,normal=0,transparent=0,colors=0;
    const auto supported=[](const auto& control) { return control.type=="TextBox" || (control.type=="Label" && !control.locked); };
    for(const auto& entry:objects) {
        const auto artifact=entry.toObject(); if(artifact["kind"]!="form" && artifact["kind"]!="report") continue;
        QFile input(directory.filePath(artifact["file"].toString())); assert(input.open(QIODevice::ReadOnly)); const auto bytes=input.readAll();
        assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1().toLower());
        const auto layout=linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(bytes));
        if(std::none_of(layout.controls.begin(),layout.controls.end(),supported)) continue;
        AccessFormPreview form(artifact["name"].toString(),bytes,{},db); auto root=makePreviewFormObject(form);
        for(const auto& control:layout.controls) {
            if(!supported(control)) continue;
            auto* widget=form.findChild<QWidget*>("access-control-"+control.name); assert(widget);
            const auto role=control.type=="TextBox" ? QPalette::Base : QPalette::Window;
            const auto actual=widget->palette().color(QPalette::Active,role);
            if(control.backStyle==0) { assert(actual.alpha()==0); ++transparent; } else { assert(actual.alpha()==255); ++normal; }
            if(auto* label=qobject_cast<QLabel*>(widget)) assert(label->autoFillBackground()==(control.backStyle==1));
            auto object=root->objectMember(control.name.toUtf8().toStdString(),{}).object;
            assert(object->member("BackStyle",{}).asNumber()==control.backStyle);
            if(control.backColor) {
                assert(object->member("BackColor",{}).asNumber()==*control.backColor); ++colors;
                const auto bits=static_cast<quint32>(*control.backColor); QColor expected;
                if(bits<=0xffffffU) expected=QColor(bits&255U,(bits>>8)&255U,(bits>>16)&255U);
                else { assert(bits==0x80000005U || bits==0x8000000fU); expected=QApplication::palette().color(QPalette::Active,bits==0x80000005U ? QPalette::Base : QPalette::Button); }
                if(control.backStyle==1) assert(actual==expected);
            }
        }
        assert(!form.hasUnsavedChanges() && form.close()); ++documents;
    }
    assert(documents>0 && normal>0 && transparent>0 && colors>0);
    std::cout<<"Original native backgrounds: documents="<<documents<<"; normal="<<normal<<"; transparent="<<transparent<<"; retained colors="<<colors<<"\n";
}

void testOriginalForeColor(const QDir& directory,const QJsonArray& objects) {
    auto db=QSqlDatabase::addDatabase("QSQLITE","original-forecolor-empty"); db.setDatabaseName(":memory:"); assert(db.open());
    int documents=0,rgb=0,system=0;
    const auto supported=[](const auto& control) {
        return !(control.locked && control.type!="TextBox") && control.foreColor &&
            (control.type=="TextBox" || control.type=="Label" || control.type=="CommandButton" || control.type=="ComboBox" || control.type=="ListBox" || control.type=="CheckBox" || control.type=="OptionButton" || control.type=="ToggleButton");
    };
    for(const auto& entry:objects) {
        const auto artifact=entry.toObject(); if(artifact["kind"]!="form" && artifact["kind"]!="report") continue;
        QFile input(directory.filePath(artifact["file"].toString())); assert(input.open(QIODevice::ReadOnly)); const auto bytes=input.readAll();
        assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1().toLower());
        const auto layout=linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(bytes));
        if(std::none_of(layout.controls.begin(),layout.controls.end(),supported)) continue;
        AccessFormPreview form(artifact["name"].toString(),bytes,{},db); auto root=makePreviewFormObject(form);
        for(const auto& control:layout.controls) {
            if(!supported(control)) continue;
            auto* widget=form.findChild<QWidget*>("access-control-"+control.name); assert(widget);
            const auto bits=static_cast<quint32>(*control.foreColor); QColor expected;
            if(bits<=0xffffffU) { expected=QColor(bits&255U,(bits>>8)&255U,(bits>>16)&255U); ++rgb; }
            else { assert(bits==0x80000008U || bits==0x80000012U); expected=QApplication::palette().color(QPalette::Active,bits==0x80000008U ? QPalette::Text : QPalette::ButtonText); ++system; }
            const auto role=qobject_cast<QLabel*>(widget) ? QPalette::WindowText : qobject_cast<QAbstractButton*>(widget) ? QPalette::ButtonText : QPalette::Text;
            assert(widget->palette().color(QPalette::Active,role)==expected);
            assert(root->objectMember(control.name.toUtf8().toStdString(),{}).object->member("ForeColor",{}).asNumber()==*control.foreColor);
            if(auto* combo=qobject_cast<QComboBox*>(widget)) {
                assert(combo->lineEdit() && combo->lineEdit()->palette().color(QPalette::Active,QPalette::Text)==expected);
                assert(combo->view()->palette().color(QPalette::Active,QPalette::Text)==expected);
            }
        }
        assert(!form.hasUnsavedChanges() && form.close()); ++documents;
    }
    assert(documents>0 && rgb>0 && system>0);
    std::cout<<"Original native ForeColor: documents="<<documents<<"; RGB controls="<<rgb<<"; system-color controls="<<system<<"\n";
}

void testOriginalTextAlignment(const QDir& directory,const QJsonArray& objects) {
    auto db=QSqlDatabase::addDatabase("QSQLITE","original-alignment-empty"); db.setDatabaseName(":memory:"); assert(db.open());
    int documents=0,labels=0,editors=0;
    for(const auto& entry:objects) {
        const auto artifact=entry.toObject(); if(artifact["kind"]!="form" && artifact["kind"]!="report") continue;
        QFile input(directory.filePath(artifact["file"].toString())); assert(input.open(QIODevice::ReadOnly)); const auto bytes=input.readAll();
        assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1().toLower());
        const auto layout=linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(bytes));
        if(std::none_of(layout.controls.begin(),layout.controls.end(),[](const auto& control) { return (control.type=="Label" || control.type=="TextBox") && control.textAlign>=1 && control.textAlign<=3; })) continue;
        // Empty database and no CodeBehind: only native layout rendering is
        // exercised, without original rows or business procedures.
        AccessFormPreview form(artifact["name"].toString(),bytes,{},db); auto root=makePreviewFormObject(form);
        for(const auto& control:layout.controls) {
            if((control.type!="Label" && control.type!="TextBox") || control.textAlign<1 || control.textAlign>3) continue;
            auto* widget=form.findChild<QWidget*>("access-control-"+control.name); assert(widget);
            Qt::Alignment actual;
            if(control.type=="Label") { auto* label=qobject_cast<QLabel*>(widget); assert(label); actual=label->alignment(); ++labels; }
            else { auto* editor=qobject_cast<QLineEdit*>(widget); assert(editor); actual=editor->alignment(); ++editors; }
            const auto expected=control.textAlign==1 ? Qt::AlignLeft : control.textAlign==2 ? Qt::AlignHCenter : Qt::AlignRight;
            assert((actual&Qt::AlignHorizontal_Mask)==(expected|Qt::AlignAbsolute));
            assert(root->objectMember(control.name.toUtf8().toStdString(),{}).object->member("TextAlign",{}).asNumber()==control.textAlign);
        }
        assert(!form.hasUnsavedChanges() && form.close()); ++documents;
    }
    assert(documents>0 && labels>0 && editors>0);
    std::cout<<"Original explicit native text alignment: documents="<<documents<<"; labels="<<labels<<"; textboxes="<<editors<<"\n";
}

void testOriginalControlDefaults(const QDir& directory,const QJsonArray& objects) {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","original-control-defaults-empty"); db.setDatabaseName(":memory:"); assert(db.open());
    int retained=0,unbound=0,unsupported=0,formCount=0,lockedText=0,lockedSubform=0,otherLocked=0;
    for(const auto& entry:objects) {
        const auto artifact=entry.toObject(); if(artifact["kind"]!="form") continue;
        QFile input(directory.filePath(artifact["file"].toString())); assert(input.open(QIODevice::ReadOnly)); const auto bytes=input.readAll();
        assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1().toLower());
        const auto layout=linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(bytes));
        ++formCount;
        for(const auto& control:layout.controls)if(control.locked) {
            if(control.type=="TextBox")++lockedText;
            else if(control.type=="Subform")++lockedSubform;
            else ++otherLocked;
        }
        if(std::none_of(layout.controls.begin(),layout.controls.end(),[](const auto& control) { return !control.defaultValue.isEmpty(); })) continue;
        AccessFormPreview form(artifact["name"].toString(),bytes,{},db); auto root=makePreviewFormObject(form);
        for(const auto& control:layout.controls) {
            if(control.defaultValue.isEmpty()) continue;
            auto object=root->objectMember(control.name.toUtf8().toStdString(),{}).object;
            try {
                assert(object->member("DefaultValue",{}).asText()==control.defaultValue.toUtf8().toStdString()); ++retained;
            } catch(const linaccess::VbaRuntimeError& failure) { assert(failure.number==438); ++unsupported; continue; }
            if(!control.controlSource.isEmpty()) continue;
            auto expression=control.defaultValue.trimmed(); if(expression.startsWith('=')) expression=expression.mid(1).trimmed();
            // Cross-check original literal metadata against the independent
            // native Access-expression parser, never executing original handlers.
            const auto expected=makePreviewApplicationObject(form)->member("Eval",{VbaValue::string(expression.toUtf8().toStdString())});
            const auto actual=object->member("Value",{});
            if(expected.kind==VbaValue::Kind::Null) assert(actual.kind==VbaValue::Kind::Null);
            else if(expected.kind==VbaValue::Kind::Text) assert(actual.asText()==expected.asText());
            else assert(actual.asNumber()==expected.asNumber());
            ++unbound;
        }
        assert(!form.hasUnsavedChanges() && form.close());
    }
    assert(retained>0 && unbound>0);
    // Exact Kassa source: 47 explicitly locked textboxes and one locked
    // subform; template inheritance must not manufacture additional locks.
    assert(formCount==47&&lockedText==47&&lockedSubform==1&&otherLocked==0);
    std::cout<<"Original Locked metadata retained: forms="<<formCount<<"; textboxes="<<lockedText<<"; subforms="<<lockedSubform<<"; other="<<otherLocked<<"\n";
    std::cout<<"Original DefaultValue metadata retained: "<<retained<<"; unbound literal initializations: "<<unbound<<"; unsupported control adapters: "<<unsupported<<"\n";
}
