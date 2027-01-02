#include "access_format.hpp"
#include "native_report_control_geometry.hpp"
#include "native_conditional_reference.hpp"
#include "native_imported_report_page_store.hpp"
#include "native_report_imported_page_layout.hpp"
#include "native_report_direct_output.hpp"
#include <QLocale>
#include "access_form_preview.hpp"
#include "native_stored_report.hpp"
#include "native_document_catalog.hpp"
#include "native_standard_module_host.hpp"
#include "native_macro_storage.hpp"
#include "native_report_grouping.hpp"
#include "native_report_metadata.hpp"
#include "native_report_embedded_raster.hpp"
#include "native_report_combo_lookup.hpp"
#include <QtEndian>
#include <QJsonDocument>
#include "native_report_group_designer.hpp"
#include <QTableWidget>
#include <QCheckBox>
#include "vba_calendar.hpp"
#include "original_bound_value.hpp"
#include "access_form_objects.hpp"
#include <QLineEdit>
#include <QLabel>
#include <QApplication>
#include <QDir>
#include <QFile>
#include <QImage>
#include <QFontInfo>
#include <QJsonArray>
#include <QJsonObject>
#include <QCryptographicHash>
#include <QRegularExpression>
#include <QPushButton>
#include "vba_source_codec.hpp"
#include "access_query.hpp"
#include "dao_database.hpp"
#include "native_datasheet_print.hpp"
#include "native_schema_editor.hpp"
#include <QSqlRecord>
#include <QMainWindow>
#include <QMenuBar>
#include <QMenu>
#include <iostream>
#include <cmath>
#include <limits>
#include <QToolBar>
#include <QComboBox>
#include <QSqlQuery>
#include <QTemporaryDir>
#include <QProcess>
#include <QStandardPaths>
#include <QPrintPreviewDialog>
#include <QPrintDialog>
#include <QMessageBox>
#include <QPageLayout>
#include <QDialogButtonBox>
#include <QPrinter>
#include <QGraphicsView>
#include <QTest>
#include <QPrintPreviewWidget>
#include <QTimer>
#include <QAction>
#include <QTabWidget>
#include <QSpinBox>
#include <QDoubleSpinBox>
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>

void testOpenReport();
void testImportedReportPageGeometry();
void testDirectPrintOutTarget();

void testUnicodePrintCase(QSqlDatabase db) {
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE native_print_case_rows(id INTEGER PRIMARY KEY,marker TEXT,label TEXT)"));
    assert(query.exec("INSERT INTO native_print_case_rows VALUES(1,'CASE_KEEP_FIRST','a'),(2,'CASE_SKIP_ACCENT','ä'),(3,'CASE_KEEP_LAST','ö')"));query.finish();
    const QByteArray layout=R"REPORT(Begin Report
RecordSource ="SELECT id,marker,label FROM native_print_case_rows ORDER BY id"
Width =5000
Begin Section
Name ="SalesDetail"
Height =900
OnPrint ="[Event Procedure]"
Begin TextBox
Name ="Marker"
ControlSource ="marker"
Width =3700
Height =300
End
Begin TextBox
Name ="CaseLabel"
ControlSource ="label"
Left =3800
Width =1000
Height =300
End
End
End
)REPORT";
    const QByteArray code=R"VBA(Option Explicit
Private Sub SalesDetail_Print(Cancel As Integer, PrintCount As Integer)
If UCase(Me!CaseLabel) = "Ä" Then Cancel = True
End Sub
)VBA";
    QTemporaryDir output;assert(output.isValid());const auto target=output.filePath("unicode-case-print.pdf");
    AccessFormPreview report("Unicode Print callback",layout,code,db);assert(report.hasDataSource());
    const auto generated=report.exportReportPdf(target);
    if(!generated)std::cerr<<"Unicode Print case error: "<<report.property("la_report_output_error").toString().toStdString()<<"\n";
    assert(generated);
    const auto textTool=QStandardPaths::findExecutable("pdftotext");
    if(!textTool.isEmpty()){
        QProcess reader;reader.start(textTool,{"-layout",target,"-"});assert(reader.waitForFinished(10000)&&reader.exitCode()==0);
        const auto text=QString::fromUtf8(reader.readAllStandardOutput());
        assert(text.contains("CASE_KEEP_FIRST")&&!text.contains("CASE_SKIP_ACCENT")&&text.contains("CASE_KEEP_LAST"));
    }
    assert(query.exec("SELECT marker,label FROM native_print_case_rows ORDER BY id")&&query.next()&&query.value(0).toString()=="CASE_KEEP_FIRST"&&query.value(1).toString()=="a");
    assert(query.next()&&query.value(0).toString()=="CASE_SKIP_ACCENT"&&query.value(1).toString()=="ä");
    assert(query.next()&&query.value(0).toString()=="CASE_KEEP_LAST"&&query.value(1).toString()=="ö"&&!query.next());query.finish();
    assert(report.close());
}

void testLocalizedExplicitPrintCasts(QSqlDatabase db) {
    const QLocale previous;
    QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE native_print_locale_rows(id INTEGER PRIMARY KEY,marker TEXT,smallText TEXT,preciseText TEXT)"));
    assert(query.exec("INSERT INTO native_print_locale_rows VALUES(1,'LOCALE_KEEP_FIRST','7,49','9007199254740993,0000'),(2,'LOCALE_SKIP_CURRENCY','7,5','9007199254740993,0000'),(3,'LOCALE_SKIP_DECIMAL','7,49','9007199254740993,0001'),(4,'LOCALE_KEEP_LAST','-1,5','9007199254740993,0002')"));query.finish();
    const QByteArray layout=R"REPORT(Begin Report
RecordSource ="SELECT id,marker,smallText,preciseText FROM native_print_locale_rows ORDER BY id"
Width =7000
Begin Section
Name ="SalesDetail"
Height =900
OnPrint ="[Event Procedure]"
Begin TextBox
Name ="Marker"
ControlSource ="marker"
Width =4800
Height =300
End
Begin TextBox
Name ="SmallValue"
ControlSource ="smallText"
Left =4900
Width =1000
Height =300
End
Begin TextBox
Name ="PreciseValue"
ControlSource ="preciseText"
Top =400
Width =3600
Height =300
End
End
End
)REPORT";
    const QByteArray code=R"VBA(Option Explicit
Private Sub SalesDetail_Print(Cancel As Integer, PrintCount As Integer)
If CCur(Me!SmallValue) >= CCur("7,5") Then Cancel = True
If CDec(Me!PreciseValue) = CDec("9007199254740993,0001") Then Cancel = True
End Sub
)VBA";
    QTemporaryDir output;assert(output.isValid());const auto target=output.filePath("locale-print.pdf");
    AccessFormPreview report("Localized explicit Print casts",layout,code,db);assert(report.hasDataSource());
    const auto generated=report.exportReportPdf(target);
    if(!generated)std::cerr<<"Localized Print cast error: "<<report.property("la_report_output_error").toString().toStdString()<<"\n";
    assert(generated);
    const auto textTool=QStandardPaths::findExecutable("pdftotext");
    if(!textTool.isEmpty()){
        QProcess reader;reader.start(textTool,{"-layout",target,"-"});assert(reader.waitForFinished(10000)&&reader.exitCode()==0);
        const auto text=QString::fromUtf8(reader.readAllStandardOutput());
        assert(text.contains("LOCALE_KEEP_FIRST")&&!text.contains("LOCALE_SKIP_CURRENCY")&&!text.contains("LOCALE_SKIP_DECIMAL")&&text.contains("LOCALE_KEEP_LAST"));
    }
    assert(query.exec("SELECT marker,smallText,preciseText FROM native_print_locale_rows ORDER BY id"));
    const QVector<QStringList> expected{{"LOCALE_KEEP_FIRST","7,49","9007199254740993,0000"},{"LOCALE_SKIP_CURRENCY","7,5","9007199254740993,0000"},{"LOCALE_SKIP_DECIMAL","7,49","9007199254740993,0001"},{"LOCALE_KEEP_LAST","-1,5","9007199254740993,0002"}};
    for(const auto& row:expected){assert(query.next());for(int i=0;i<3;++i)assert(query.value(i).toString()==row[i]);}
    assert(!query.next());query.finish();
    assert(report.close());
    QFile saved(target);assert(saved.open(QIODevice::ReadOnly));const auto before=saved.readAll();saved.close();assert(!before.isEmpty());
    QLocale::setDefault(QLocale::c());
    AccessFormPreview rejected("Nonlocalized explicit Print casts",layout,code,db);
    assert(rejected.hasDataSource()&&!rejected.exportReportPdf(target));
    assert(saved.open(QIODevice::ReadOnly)&&saved.readAll()==before);saved.close();
    assert(rejected.close());
    QLocale::setDefault(previous);
}

void testNullLiteralPrint() {
    using namespace linaccess;
    const auto previous=QLocale();QLocale::setDefault(QLocale(QLocale::English,QLocale::UnitedStates));
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-null-format-print");db.setDatabaseName(":memory:");assert(db.open());
    auto dao=makeDaoDatabase(db);
    const auto run=[&](const char* statement){dao->member("Execute",{VbaValue::string(statement)});};
    auto table=dao->member("CreateTableDef",{VbaValue::string("NullPrintRows")}).object;
    const auto fields=table->member("Fields",{}).object;
    const auto add=[&](const char* name,int type,int size=0) {
        auto field=table->member("CreateField",{VbaValue::string(name),VbaValue::integer(type),VbaValue::longInteger(size)});
        fields->member("Append",{field});
    };
    add("ID",4);add("Marker",10,20);add("Amount",5);add("Note",10,30);add("ScientificAmount",5);
    auto primary=table->member("CreateIndex",{VbaValue::string("NullPrintPK")}).object;
    primary->assign("Primary",VbaValue::logical(true));
    primary->member("Fields",{}).object->member("Append",{primary->member("CreateField",{VbaValue::string("ID")})});
    table->member("Indexes",{}).object->member("Append",{VbaValue::reference(primary)});
    dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    run("INSERT INTO NullPrintRows VALUES(1,'NULL_ROW',Null,Null,Null)");
    run("INSERT INTO NullPrintRows VALUES(2,'VALUE_ROW',2,'present',-12.5)");
    assert(table->member("Fields",{VbaValue::string("ScientificAmount")}).object->member("Type",{}).asNumber()==5);
    // DAO's bounded native Currency creation uses checked REAL storage,
    // whereas imported exact Jet Currency can use integer ticks. Observe
    // this actual representation before printing rather than assume ticks.
    QSqlQuery check(db);
    assert(check.exec("SELECT ScientificAmount,typeof(ScientificAmount) FROM NullPrintRows WHERE ID=2")&&check.next());
    const auto storedAmount=check.value(0),storedType=check.value(1);
    assert(storedType.toString()=="real"&&storedAmount.toDouble()==-12.5);check.finish();
    updateNativeFieldProperties(db,"NullPrintRows","Amount",{{"Format",VbaValue::string(R"MASK(0.00;(0.00);"zero";"NULL_AMOUNT")MASK")}});
    updateNativeFieldProperties(db,"NullPrintRows","Note",{{"Format",VbaValue::string(R"MASK(@;"NULL_NOTE")MASK")}});
    updateNativeFieldProperties(db,"NullPrintRows","ScientificAmount",{{"Format",VbaValue::string(R"MASK(0.00E+00" V";(0.00E+00" V");"zero";"SCI_NULL")MASK")}});
    const QByteArray reportSource=R"REPORT(Begin Report
RecordSource ="SELECT ID,Marker,Amount,Note,ScientificAmount FROM NullPrintRows ORDER BY ID"
Width =9000
Begin Section
Name ="Detail"
Height =600
Begin TextBox
Name ="Marker"
ControlSource ="Marker"
Width =1800
Height =300
End
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
Format ="0.00;(0.00);""zero"";""NULL_AMOUNT"""
Left =1900
Width =2300
Height =300
End
Begin TextBox
Name ="Note"
ControlSource ="Note"
Format ="@;""NULL_NOTE"""
Left =4300
Width =2000
Height =300
End
Begin TextBox
Name ="ScientificAmount"
ControlSource ="ScientificAmount"
Format ="0.00E+00"" V"";(0.00E+00"" V"");""zero"";""SCI_NULL"""
Left =6400
Width =2500
Height =300
End
End
End
)REPORT";
    QTemporaryDir output;assert(output.isValid());const auto reportPath=output.filePath("null-format-report.pdf"),sheetPath=output.filePath("null-format-datasheet.pdf");
    AccessFormPreview report("Native Null format report",reportSource,{},db);
    assert(report.hasDataSource());auto root=makePreviewFormObject(report);
    assert(root->item("Amount").kind==VbaValue::Kind::Null&&root->item("Note").kind==VbaValue::Kind::Null&&root->item("ScientificAmount").kind==VbaValue::Kind::Null);
    const bool generated=report.exportReportPdf(reportPath);
    if(!generated)std::cerr<<"Null format report failure: "<<report.property("la_report_output_error").toString().toStdString()<<'\n';
    assert(generated&&QFileInfo(reportPath).size()>0);
    assert(root->item("Amount").kind==VbaValue::Kind::Null&&root->item("Note").kind==VbaValue::Kind::Null&&root->item("ScientificAmount").kind==VbaValue::Kind::Null&&report.close());
    AccessTableModel model(nullptr,db);model.setTable("NullPrintRows");model.setSort(model.fieldIndex("ID"),Qt::AscendingOrder);assert(model.select());
    QTableView view;view.setModel(&model);const auto snapshot=nativeDatasheetSnapshot(view,"Native Null format datasheet");
    assert(snapshot.rows.size()==2);
    assert(snapshot.rows[0].contains("NULL_ROW")&&snapshot.rows[0].contains("NULL_AMOUNT")&&snapshot.rows[0].contains("NULL_NOTE")&&snapshot.rows[0].contains("SCI_NULL"));
    assert(snapshot.rows[1].contains("VALUE_ROW")&&snapshot.rows[1].contains("present")&&!snapshot.rows[1].contains("NULL_AMOUNT")&&snapshot.rows[1].contains("(1.25E+01 V)"));
    exportNativeDatasheetPdf(snapshot,sheetPath);assert(QFileInfo(sheetPath).size()>0);
    if(const auto reader=QStandardPaths::findExecutable("pdftotext");!reader.isEmpty())for(const auto& path:{reportPath,sheetPath}) {
        QProcess process;process.start(reader,{"-layout",path,"-"});assert(process.waitForFinished(10000)&&process.exitCode()==0);
        const auto text=QString::fromUtf8(process.readAllStandardOutput());
        assert(text.count("NULL_AMOUNT")==1&&text.count("NULL_NOTE")==1&&text.contains("NULL_ROW")&&text.contains("VALUE_ROW")&&text.contains("present"));
        bool nullRow=false,valueRow=false;
        for(const auto& line:text.split('\n')) {
            if(line.contains("NULL_ROW")){assert(line.contains("NULL_AMOUNT")&&line.contains("NULL_NOTE")&&line.contains("SCI_NULL"));nullRow=true;}
            if(line.contains("VALUE_ROW")){assert(line.contains("present")&&!line.contains("NULL_AMOUNT")&&!line.contains("NULL_NOTE")&&line.contains("(1.25E+01 V)"));valueRow=true;}
        }
        assert(nullRow&&valueRow);
    }
    assert(check.exec("SELECT Amount IS NULL,Note IS NULL,ScientificAmount IS NULL FROM NullPrintRows WHERE ID=1")&&check.next()&&check.value(0).toBool()&&check.value(1).toBool()&&check.value(2).toBool());check.finish();
    assert(!model.isDirty()&&model.clipboardText(model.index(0,model.fieldIndex("Amount"))).isEmpty());
    assert(model.clipboardText(model.index(1,model.fieldIndex("ScientificAmount")))=="-12.5");
    assert(check.exec("SELECT ScientificAmount,typeof(ScientificAmount) FROM NullPrintRows WHERE ID=2")&&check.next()&&check.value(0)==storedAmount&&check.value(1)==storedType);check.finish();
    QLocale::setDefault(previous);
}

void testScientificFloatingPrint() {
    using namespace linaccess;
    const auto previous=QLocale();QLocale::setDefault(QLocale(QLocale::English,QLocale::UnitedStates));
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-extreme-scientific-print");db.setDatabaseName(":memory:");assert(db.open());
    auto dao=makeDaoDatabase(db);
    dao->member("Execute",{VbaValue::string("CREATE TABLE ExtremePrintRows(ID LONG CONSTRAINT ExtremePK PRIMARY KEY, Marker TEXT(20), Amount DOUBLE)")});
    QSqlQuery sql(db);const double tiny=std::numeric_limits<double>::denorm_min();
    for(const auto& [id,marker,value]:std::vector<std::tuple<int,QString,double>>{{1,"HUGE_ROW",1e100},{2,"TINY_ROW",tiny}}) {
        sql.prepare("INSERT INTO ExtremePrintRows VALUES(?,?,?)");sql.addBindValue(id);sql.addBindValue(marker);sql.addBindValue(value);assert(sql.exec());sql.finish();
    }
    const auto mask=R"MASK(0.00E+00" V";(0.00E+00" V");"zero")MASK";
    updateNativeFieldProperties(db,"ExtremePrintRows","Amount",{{"Format",VbaValue::string(mask)}});
    const QByteArray source=R"REPORT(Begin Report
RecordSource ="SELECT ID,Marker,Amount FROM ExtremePrintRows ORDER BY ID"
Width =5100
Begin Section
Name ="Detail"
Height =600
Begin TextBox
Name ="Marker"
ControlSource ="Marker"
Width =2000
Height =300
End
Begin TextBox
Name ="Amount"
ControlSource ="Amount"
Format ="0.00E+00"" V"";(0.00E+00"" V"");""zero"""
Left =2100
Width =2800
Height =300
End
End
End
)REPORT";
    QTemporaryDir output;assert(output.isValid());const auto reportPath=output.filePath("extreme-report.pdf"),sheetPath=output.filePath("extreme-sheet.pdf");
    AccessFormPreview report("Extreme scientific report",source,{},db);
    assert(report.hasDataSource()&&makePreviewFormObject(report)->item("Amount").asNumber()==1e100);
    assert(report.exportReportPdf(reportPath)&&QFileInfo(reportPath).size()>0);
    assert(makePreviewFormObject(report)->item("Amount").asNumber()==1e100&&report.close());
    AccessTableModel model(nullptr,db);model.setTable("ExtremePrintRows");model.setSort(model.fieldIndex("ID"),Qt::AscendingOrder);assert(model.select());
    QTableView view;view.setModel(&model);const auto snapshot=nativeDatasheetSnapshot(view,"Extreme scientific datasheet");
    assert(snapshot.rows.size()==2&&snapshot.rows[0].contains("1.00E+100 V")&&snapshot.rows[1].contains("4.94E-324 V"));
    exportNativeDatasheetPdf(snapshot,sheetPath);assert(QFileInfo(sheetPath).size()>0);
    if(const auto reader=QStandardPaths::findExecutable("pdftotext");!reader.isEmpty())for(const auto& path:{reportPath,sheetPath}) {
        QProcess process;process.start(reader,{"-layout",path,"-"});assert(process.waitForFinished(10000)&&process.exitCode()==0);
        const auto text=QString::fromUtf8(process.readAllStandardOutput());bool huge=false,small=false;
        for(const auto& line:text.split('\n')){
            if(line.contains("HUGE_ROW")){assert(line.contains("1.00E+100 V"));huge=true;}
            if(line.contains("TINY_ROW")){assert(line.contains("4.94E-324 V"));small=true;}
        }
        assert(huge&&small);
    }
    assert(sql.exec("SELECT Amount,typeof(Amount) FROM ExtremePrintRows ORDER BY ID"));
    assert(sql.next()&&sql.value(0).toDouble()==1e100&&sql.value(1).toString()=="real");
    assert(sql.next()&&sql.value(0).toDouble()==tiny&&sql.value(1).toString()=="real"&&!sql.next());sql.finish();
    assert(!model.isDirty()&&model.clipboardText(model.index(1,model.fieldIndex("Amount"))).toDouble()==tiny);
    QLocale::setDefault(previous);
}

void testSortOnlyReportSource() {
    using namespace linaccess;
    QTemporaryDir output;assert(output.isValid());auto db=QSqlDatabase::addDatabase("QSQLITE","native-sort-only-report");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);assert(query.exec("CREATE TABLE native_sort_only(id INTEGER PRIMARY KEY,region TEXT,rank INTEGER4,marker TEXT)"));
    assert(query.exec("INSERT INTO native_sort_only VALUES(1,'A',2,'A_TWO'),(2,'B',2,'B_TWO_FIRST'),(3,'B',1,'B_ONE'),(4,'A',1,'A_ONE'),(5,'B',2,'B_TWO_SECOND')"));query.finish();
    const QByteArray source=R"REPORT(Begin Report
RecordSource ="SELECT id,region,rank,marker FROM native_sort_only ORDER BY id"
Width =5000
Begin BreakLevel
ControlSource ="region"
SortOrder =NotDefault
End
Begin BreakLevel
ControlSource ="rank"
SortOrder =0
End
Begin Section
Name ="DetailSection"
Height =400
Begin TextBox
Name ="MarkerText"
ControlSource ="marker"
Width =4900
Height =300
End
End
End
)REPORT";
    const auto layout=parseAccessFormLayout(QString::fromUtf8(source));
    assert(layout.reportGroups.size()==2&&layout.reportGroupSections.isEmpty()&&nativeReportSortOnlyLevel(layout,0)&&nativeReportSortOnlyLevel(layout,1));
    for(const auto& level:layout.reportGroups)assert(!level.groupHeader&&!level.groupFooter&&!level.groupOn&&!level.groupInterval&&!level.keepTogether);
    const auto data=executeAccessQueryPlan(db,compileAccessQuery("SELECT id,region,rank,marker FROM native_sort_only ORDER BY id"),{});
    const auto plan=nativeReportGrouping(layout,data.columns,data.types,data.rows,data.columnTypes);
    assert(plan&&plan->order==QVector<int>({2,1,4,3,0})&&plan->levels.size()==2);
    for(const auto& level:plan->levels)assert(level.header.isEmpty()&&level.footer.isEmpty()&&level.groupOn==0&&level.groupInterval==1&&level.keepTogether==0);
    AccessFormPreview report("Sort-only imported report",source,{},db);
    const auto target=output.filePath("sort-only.pdf");assert(report.hasDataSource()&&report.exportReportPdf(target));
    auto root=makePreviewFormObject(report);auto group=root->member("GroupLevel",{VbaValue::integer(0)}).object;
    assert(group->member("SortOrder",{}).truthy());int absent=0;try{(void)group->member("GroupOn",{});}catch(const VbaRuntimeError& error){absent=error.number;}assert(absent==3251);
    const auto tool=QStandardPaths::findExecutable("pdftotext");
    if(!tool.isEmpty()){
        QProcess reader;reader.start(tool,{"-layout",target,"-"});assert(reader.waitForFinished(10000)&&reader.exitCode()==0);
        const auto text=QString::fromUtf8(reader.readAllStandardOutput());qsizetype previous=-1;
        for(const auto* marker:{"B_ONE","B_TWO_FIRST","B_TWO_SECOND","A_ONE","A_TWO"}){const auto position=text.indexOf(marker);assert(position>previous);previous=position;}
    }
    assert(report.close());QFile previous(target);assert(previous.open(QIODevice::ReadOnly));const auto pdf=previous.readAll();previous.close();assert(!pdf.isEmpty());
    QList<QByteArray> unsupported;
    auto noSort=source;noSort.replace("SortOrder =NotDefault\n","");unsupported.append(noSort);
    auto interval=source;interval.replace("SortOrder =NotDefault\n","SortOrder =NotDefault\nGroupInterval =2\n");unsupported.append(interval);
    auto header=source;header.replace("SortOrder =NotDefault\n","SortOrder =NotDefault\nGroupHeader =-1\n");unsupported.append(header);
    auto unproven=source;unproven.replace("Begin Section\n","Begin BreakHeader\nName =\"UnknownBand\"\nHeight =100\nEnd\nBegin Section\n");unsupported.append(unproven);
    for(const auto& invalid:unsupported){
        AccessFormPreview rejected("Unsupported partial group",invalid,{},db);assert(rejected.hasDataSource()&&!rejected.exportReportPdf(target));
        QFile protectedOutput(target);assert(protectedOutput.open(QIODevice::ReadOnly)&&protectedOutput.readAll()==pdf);protectedOutput.close();assert(rejected.close());
    }
    assert(query.exec("SELECT id FROM native_sort_only ORDER BY id"));for(int id=1;id<=5;++id)assert(query.next()&&query.value(0).toInt()==id);assert(!query.next());query.finish();db.close();
    std::cout<<"Sort-only original metadata: native PDF ordering, absent runtime properties and guarded ambiguity verified\n";
}

void testZeroHeightReportFooterControls() {
    using namespace linaccess;
    QTemporaryDir output;assert(output.isValid());auto db=QSqlDatabase::addDatabase("QSQLITE","native-zero-report-footer");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);assert(query.exec("CREATE TABLE native_zero_footer(id INTEGER PRIMARY KEY,marker TEXT)"));assert(query.exec("INSERT INTO native_zero_footer VALUES(1,'KEEP_FIRST'),(2,'KEEP_SECOND')"));query.finish();
    const QByteArray source=R"REPORT(Begin Report
RecordSource ="SELECT id,marker FROM native_zero_footer ORDER BY id"
Width =5000
Begin Section
Name ="DetailSection"
Height =400
Begin TextBox
Name ="MarkerText"
ControlSource ="marker"
Width =4900
Height =300
End
End
Begin FormFooter
Name ="ReportFooter"
Height =0
Begin TextBox
Name ="TotalHiddenInZeroArea"
ControlSource ="=Sum([id])"
Left =2000
Width =2800
Height =0
End
Begin Label
Name ="LabelHiddenInZeroArea"
Caption ="ZERO_HEIGHT_FOOTER_MARKER"
Width =1800
Height =0
End
End
End
)REPORT";
    const auto layout=parseAccessFormLayout(QString::fromUtf8(source));assert(layout.sectionHeights.value("FormFooter")==0&&layout.controls.size()==3);
    int zero=0;for(const auto& control:layout.controls)if(nativeReportZeroHeightFooterControl(layout,control)){assert(control.visible&&control.height==0);++zero;}assert(zero==2);
    AccessFormPreview report("Zero-height original footer",source,{},db);
    auto* label=report.findChild<QLabel*>("access-control-LabelHiddenInZeroArea");
    auto* total=report.findChild<QLineEdit*>("access-control-TotalHiddenInZeroArea");
    assert(label&&total);const auto labelRect=label->geometry(),totalRect=total->geometry();const bool labelHidden=label->isHidden(),totalHidden=total->isHidden();
    const auto target=output.filePath("zero-footer.pdf");assert(report.hasDataSource()&&report.exportReportPdf(target));
    assert(label->geometry()==labelRect&&total->geometry()==totalRect&&label->isHidden()==labelHidden&&total->isHidden()==totalHidden);
    auto root=makePreviewFormObject(report);assert(root->objectMember("Controls",{}).object->member("Item",{VbaValue::string("TotalHiddenInZeroArea")}).object->member("Visible",{}).truthy());
    const auto tool=QStandardPaths::findExecutable("pdftotext");
    if(!tool.isEmpty()){
        QProcess reader;reader.start(tool,{"-layout",target,"-"});assert(reader.waitForFinished(10000)&&reader.exitCode()==0);
        const auto text=QString::fromUtf8(reader.readAllStandardOutput());assert(text.contains("KEEP_FIRST")&&text.contains("KEEP_SECOND")&&!text.contains("ZERO_HEIGHT_FOOTER_MARKER"));
    }
    assert(report.close());QFile previous(target);assert(previous.open(QIODevice::ReadOnly));const auto pdf=previous.readAll();previous.close();assert(!pdf.isEmpty());
    QList<QByteArray> unsupported;
    auto overrun=source;overrun.replace("Width =2800\nHeight =0","Width =2800\nHeight =100");unsupported.append(overrun);
    auto grow=source;grow.replace("Width =2800\nHeight =0","Width =2800\nHeight =0\nCanGrow =NotDefault");unsupported.append(grow);
    auto horizontal=source;horizontal.replace("Left =2000\nWidth =2800","Left =4900\nWidth =2800");unsupported.append(horizontal);
    for(const auto& invalid:unsupported){
        AccessFormPreview rejected("Unsupported zero-height context",invalid,{},db);assert(rejected.hasDataSource()&&!rejected.exportReportPdf(target));
        QFile protectedOutput(target);assert(protectedOutput.open(QIODevice::ReadOnly)&&protectedOutput.readAll()==pdf);protectedOutput.close();assert(rejected.close());
    }
    for(const auto& block:QList<QByteArray>{"ConditionalFormat = Begin\n0x0102aa ,\n0xff\nEnd","ConditionalFormat = Begin\n0x123\nEnd","ConditionalFormat = Begin\nEnd","ConditionalFormat = 1","ConditionalFormat = Begin\n0x01\nEnd\nConditionalFormat = Begin\n0x02\nEnd"}){
        auto conditional=source;conditional.replace("ControlSource =\"marker\"","ControlSource =\"marker\"\n"+block);
        const auto conditionalLayout=parseAccessFormLayout(QString::fromUtf8(conditional));assert(conditionalLayout.controls.size()==3);
        const auto& control=conditionalLayout.controls.front();assert(control.conditionalFormatSeen);
        const bool valid=block.contains("0x0102aa");
        assert(control.conditionalFormatInvalid!=valid);
        assert(control.conditionalFormatData==(valid?QByteArray::fromHex("0102aaff"):QByteArray{}));
        AccessFormPreview rejected("Opaque conditional format",conditional,{},db);
        assert(rejected.hasDataSource()&&!rejected.exportReportPdf(target));
        assert(rejected.property("la_report_output_error").toString().startsWith("ReportConditionalFormat:"));
        QFile protectedOutput(target);assert(protectedOutput.open(QIODevice::ReadOnly)&&protectedOutput.readAll()==pdf);protectedOutput.close();assert(rejected.close());
    }
    assert(query.exec("SELECT id FROM native_zero_footer ORDER BY id")&&query.next()&&query.value(0).toInt()==1&&query.next()&&query.value(0).toInt()==2&&!query.next());query.finish();db.close();
    std::cout<<"Visible zero-height report footer controls: actual PDF contains no fabricated footer and restores source widget geometry\n";
}

void testFooterBreakAfterSortOnlyLevels() {
    using namespace linaccess;
    QTemporaryDir output;assert(output.isValid());auto db=QSqlDatabase::addDatabase("QSQLITE","native-sort-footer-break");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);assert(query.exec("CREATE TABLE native_sort_break(yr INTEGER4,mon INTEGER4,daynum INTEGER4,date_key TEXT,marker TEXT,qty INTEGER4)"));
    assert(query.exec("INSERT INTO native_sort_break VALUES(2026,1,1,'DAY1','DAY_ONE_A',1),(2026,1,1,'DAY1','DAY_ONE_B',2),(2026,1,2,'DAY2','DAY_TWO_A',3),(2026,1,2,'DAY2','DAY_TWO_B',4)"));query.finish();
    QJsonObject definition{{"sql","SELECT yr,mon,daynum,date_key,marker,qty FROM native_sort_break ORDER BY qty"},{"title","DAY_REPORT"},
        {"groups",QJsonArray{QJsonObject{{"field","yr"},{"header",false},{"descending",true}},QJsonObject{{"field","mon"},{"header",false},{"descending",true}},QJsonObject{{"field","daynum"},{"header",false},{"descending",true}},QJsonObject{{"field","date_key"},{"header",true},{"footer_expression",R"EXPR(="DAY_TOTAL_" & CStr(Sum([qty])))EXPR"}}}}};
    const auto sourceWithMarker=[&](const QJsonObject& def){
        const auto packet=nativeStoredReport("Sort-only day footer break",def,db);
        const auto layout=parseAccessFormLayout(QString::fromUtf8(packet.layout));int count=0,height=0;
        for(const auto& band:layout.reportGroupSections)if(!band.header&&band.level==3){++count;height=layout.sectionHeights.value(band.section);}
        assert(count==1&&height>0);auto source=packet.layout;const auto start=source.indexOf("Begin BreakFooter\n");assert(start>=0);
        source.insert(start+QByteArray("Begin BreakFooter\n").size(),"Begin PageBreak\nName =\"DayHardBreak\"\nTop ="+QByteArray::number(height)+"\nEnd\n");return source;
    };
    const auto source=sourceWithMarker(definition);const auto layout=parseAccessFormLayout(QString::fromUtf8(source));
    assert(layout.reportPageBreaks.size()==1&&layout.reportGroupSections.size()==2);
    for(int i=0;i<3;++i)assert(nativeReportSortOnlyLevel(layout,i));
    assert(!nativeReportSortOnlyLevel(layout,3)&&layout.reportGroupSections[1].level==3);
    AccessFormPreview report("Sort-only day footer break",source,{},db,nullptr,false,{},std::nullopt,0,-1,definition.value("sql").toString());
    const auto target=output.filePath("day-hard-break.pdf");assert(report.hasDataSource()&&report.exportReportPdf(target));
    auto* preview=report.findChild<QPrintPreviewWidget*>("access-report-pages");assert(preview&&preview->pageCount()==2);
    const auto tool=QStandardPaths::findExecutable("pdftotext");
    if(!tool.isEmpty()){
        QProcess reader;reader.start(tool,{"-layout",target,"-"});assert(reader.waitForFinished(10000)&&reader.exitCode()==0);
        const auto text=QString::fromUtf8(reader.readAllStandardOutput());QStringList pages;for(auto page:text.split(QChar(12)))if(!page.trimmed().isEmpty())pages.append(page);
        assert(pages.size()==2&&pages[0].contains("DAY_TWO_A")&&pages[0].contains("DAY_TWO_B")&&pages[0].contains("DAY_TOTAL_7")&&!pages[0].contains("DAY_ONE_A")&&pages[1].contains("DAY_ONE_A")&&pages[1].contains("DAY_ONE_B")&&pages[1].contains("DAY_TOTAL_3"));
    }
    const auto owner=makePreviewFormObject(report);const auto footer=owner->member("Section",{VbaValue::integer(12)}).object;assert(footer->member("ForceNewPage",{}).asNumber()==0);
    assert(report.close());QFile previous(target);assert(previous.open(QIODevice::ReadOnly));const auto pdf=previous.readAll();previous.close();
    auto invalid=definition;auto groups=invalid.value("groups").toArray();auto outer=groups[0].toObject();outer.insert("header",true);groups[0]=outer;invalid.insert("groups",groups);
    AccessFormPreview rejected("Page break after an actual enclosing group",sourceWithMarker(invalid),{},db,nullptr,false,{},std::nullopt,0,-1,invalid.value("sql").toString());
    assert(rejected.hasDataSource()&&!rejected.exportReportPdf(target)&&rejected.property("la_report_output_error").toString().contains("ReportPageBreak"));
    QFile unchanged(target);assert(unchanged.open(QIODevice::ReadOnly)&&unchanged.readAll()==pdf);unchanged.close();assert(rejected.close());
    auto toolbarSource=source;toolbarSource.replace("Begin Report\n","Begin Report\nOnOpen =\"[Event Procedure]\"\n");
    const QByteArray toolbarCode=R"VBA(Option Explicit
Private Sub Report_Open(Cancel As Integer)
Dim cmdBar As Variant
Dim varCtl As Variant
Application.CommandBars("Print Preview").Enabled = True
Application.CommandBars("Print Preview").Visible = True
For Each cmdBar In Application.CommandBars
    If cmdBar.Name = "Print Preview" Then
        For Each varCtl In cmdBar.Controls
            If varCtl.Caption <> "&Close" Then
                varCtl.Visible = False
            End If
        Next varCtl
        Exit For
    End If
Next cmdBar
End Sub
)VBA";
    AccessFormPreview toolbar("Static break with native commandbar loop",toolbarSource,toolbarCode,db,nullptr,false,{},std::nullopt,0,-1,definition.value("sql").toString());
    assert(toolbar.hasDataSource()&&toolbar.eventResult("OnOpen")&&toolbar.eventResult("OnOpen")->status==VbaExecutionStatus::Completed);
    assert(toolbar.exportReportPdf(output.filePath("toolbar-break.pdf"))&&toolbar.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==2&&toolbar.close());
    auto ambiguousCode=toolbarCode;ambiguousCode.replace("End Sub\n","If False Then\nFor Each varCtl In Me.Controls\nNext varCtl\nEnd If\nEnd Sub\n");
    AccessFormPreview ambiguous("Unproven indirect report controls",toolbarSource,ambiguousCode,db,nullptr,false,{},std::nullopt,0,-1,definition.value("sql").toString());
    assert(ambiguous.hasDataSource()&&ambiguous.eventResult("OnOpen")&&ambiguous.eventResult("OnOpen")->status==VbaExecutionStatus::Completed);
    assert(!ambiguous.exportReportPdf(target)&&ambiguous.property("la_report_output_error").toString().contains("ReportPageBreak")&&ambiguous.close());
    assert(unchanged.open(QIODevice::ReadOnly)&&unchanged.readAll()==pdf);unchanged.close();db.close();
    std::cout<<"PageBreak after three proven sort-only levels: actual two-page report, closed commandbar loop and enclosing/indirect-control refusal verified\n";
}


void testNativeSavedReportConditionalDesign() {
    using namespace linaccess;
    QTemporaryDir output;assert(output.isValid());auto db=QSqlDatabase::addDatabase("QSQLITE","native-saved-report-conditional");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE SavedConditionalRows(ID INTEGER4 PRIMARY KEY, amount INTEGER4, marker TEXT)"));
    assert(q.exec("INSERT INTO SavedConditionalRows VALUES(1,99,'FIRST_ROW'),(2,100,'SECOND_ROW'),(3,NULL,'NULL_ROW')"));
    assert(q.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB,source_sha256 TEXT,status TEXT,format TEXT)"));q.finish();
    const QJsonObject yellow{{"type",0},{"operator",5},{"expression1","100"},{"font_bold",true},{"font_italic",false},{"font_underline",false},{"fore_color",0},{"back_color",65535}};
    auto green=yellow;green["operator"]=6;green["back_color"]=65280;
    auto blue=yellow;blue["type"]=1;blue.remove("operator");blue["expression1"]="[amount] = 100";blue["back_color"]=16711680;blue["fore_color"]=16777215;
    const QJsonObject def{{"sql","SELECT amount,marker FROM SavedConditionalRows ORDER BY ID"},{"title","Native conditions"},{"conditional_formats",QJsonObject{{"amount",QJsonArray{yellow,green}},{"marker",QJsonArray{blue}}}}};
    const QString draftName="Unsaved conditional report";const auto draft=nativeStoredReport(draftName,def,db);const auto proof=QJsonDocument(def).toJson(QJsonDocument::Compact);const auto guard=[](){};
    assert(!findNativeDocument(db,"report",draftName));
    {
        AccessFormPreview preview(draftName,draft.layout,draft.code,db,nullptr,false,{},std::nullopt,0,-1,draft.recordSource,{},guard,{}, {},-1,proof);
        assert(preview.hasDataSource()&&preview.exportReportPdf(output.filePath("native-draft-conditional.pdf"))&&preview.close());
    }
    assert(!findNativeDocument(db,"report",draftName));int draftError=0;
    try{AccessFormPreview invalid(draftName,draft.layout,draft.code,db,nullptr,false,{},std::nullopt,0,-1,draft.recordSource,{}, {},{}, {},-1,proof);}catch(const VbaRuntimeError& e){draftError=e.number;}assert(draftError==3251);
    auto wrong=def;wrong["title"]="Changed draft";draftError=0;
    try{AccessFormPreview invalid(draftName,draft.layout,draft.code,db,nullptr,false,{},std::nullopt,0,-1,draft.recordSource,{},guard,{}, {},-1,QJsonDocument(wrong).toJson(QJsonDocument::Compact));}catch(const VbaRuntimeError& e){draftError=e.number;}assert(draftError==3420&&!findNativeDocument(db,"report",draftName));
    const QString name="Saved conditional report";
    const auto revision=storeNativeDesign(db,"report",name,def,{});const auto stored=loadNativeStoredReport(db,name);assert(stored&&stored->layout.contains(nativeReportConditionalDesignMarker));
    const auto parsed=parseAccessFormLayout(QString::fromUtf8(stored->layout));assert(std::none_of(parsed.controls.cbegin(),parsed.controls.cend(),[](const auto& c){return c.conditionalFormatSeen;}));
    const auto file=output.filePath("native-conditional.pdf");QByteArray pdf;
    {
        AccessFormPreview preview(name,stored->layout,stored->code,db,nullptr,false,{},std::nullopt,0,-1,stored->recordSource);assert(preview.hasDataSource());
        assert(preview.exportReportPdf(file)&&preview.close());QFile content(file);assert(content.open(QIODevice::ReadOnly));pdf=content.readAll();assert(pdf.startsWith("%PDF"));
    }
    if(const auto tool=QStandardPaths::findExecutable("pdftoppm");!tool.isEmpty()){
        const auto prefix=output.filePath("native-condition-colors");QProcess raster;raster.start(tool,{"-r","96","-png",file,prefix});assert(raster.waitForFinished(20000)&&raster.exitCode()==0);
        const QImage page(prefix+"-1.png");assert(!page.isNull());
        const auto draftPrefix=output.filePath("native-draft-condition-colors");QProcess draftRaster;draftRaster.start(tool,{"-r","96","-png",output.filePath("native-draft-conditional.pdf"),draftPrefix});assert(draftRaster.waitForFinished(20000)&&draftRaster.exitCode()==0);
        const QImage draftPage(draftPrefix+"-1.png");assert(!draftPage.isNull()&&draftPage==page);
        auto rows=[&](QColor c){QList<int> ys;for(int y=0;y<page.height();++y){int pixels=0;for(int x=0;x<page.width();++x)if(page.pixelColor(x,y)==c)++pixels;if(pixels>=40)ys.append(y);}return ys;};
        const auto y=rows(Qt::yellow),g=rows(Qt::green),b=rows(Qt::blue);assert(!y.isEmpty()&&!g.isEmpty()&&!b.isEmpty()&&y.last()<g.first()&&g.first()==b.first());
    }
    int error=0;try{AccessFormPreview stale(name,stored->layout,stored->code,db,nullptr,false,{},std::nullopt,0,-1,QString("SELECT amount,marker FROM SavedConditionalRows WHERE 1=0"));}catch(const VbaRuntimeError& e){error=e.number;}assert(error==3420);
    auto changed=def;auto lower=yellow;lower["expression1"]="80";changed["conditional_formats"]=QJsonObject{{"amount",QJsonArray{lower,green}}};(void)storeNativeDesign(db,"report",name,changed,revision);
    error=0;try{AccessFormPreview stale(name,stored->layout,stored->code,db,nullptr,false,{},std::nullopt,0,-1,stored->recordSource);}catch(const VbaRuntimeError& e){error=e.number;}assert(error==3420);
    QFile unchanged(file);assert(unchanged.open(QIODevice::ReadOnly)&&unchanged.readAll()==pdf);unchanged.close();
    auto invalid=def;auto focus=yellow;focus["type"]=2;focus.remove("operator");focus.remove("expression1");invalid["conditional_formats"]=QJsonObject{{"amount",QJsonArray{focus}}};error=0;try{(void)nativeStoredReport(name,invalid,db);}catch(const VbaRuntimeError& e){error=e.number;}assert(error==3251);
    assert(q.exec("SELECT amount FROM SavedConditionalRows ORDER BY ID")&&q.next()&&q.value(0).toInt()==99&&q.next()&&q.value(0).toInt()==100&&q.next()&&q.value(0).isNull()&&!q.next());q.finish();
    std::cout<<"Native saved and unsaved draft conditional report: actual PDF, exact stored/draft proof and source refusal, unchanged data verified\n";
}

void testNativeSavedGroupConditionalDesign() {
    using namespace linaccess;
    QTemporaryDir output;assert(output.isValid());auto db=QSqlDatabase::addDatabase("QSQLITE","native-saved-group-conditional");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE GroupRuleRows(ID INTEGER4 PRIMARY KEY, grp INTEGER4, amount CURRENCY_TICKS, marker TEXT)"));
    assert(q.exec("INSERT INTO GroupRuleRows VALUES(1,1,60001,'A'),(2,1,40000,''),(3,2,-80000,NULL),(4,2,179999,'B'),(5,3,20000,'C'),(6,3,10000,NULL),(7,4,NULL,NULL)"));
    assert(q.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB,source_sha256 TEXT,status TEXT,format TEXT)"));q.finish();
    const QJsonObject yellow{{"type",0},{"operator",4},{"expression1","10"},{"font_bold",true},{"font_italic",false},{"font_underline",false},{"fore_color",0},{"back_color",65535}};
    auto green=yellow;green["operator"]=5;green["back_color"]=65280;
    auto blue=yellow;blue["type"]=1;blue.remove("operator");blue["expression1"]="[native_group_header_0] = 2";blue["back_color"]=16711680;blue["fore_color"]=16777215;
    auto magenta=yellow;magenta["operator"]=2;magenta["expression1"]="1";magenta["back_color"]=16711935;
    auto cyan=magenta;cyan["expression1"]="2";cyan["back_color"]=16776960;
    auto totalRule=yellow;totalRule["operator"]=2;totalRule["expression1"]="23";totalRule["back_color"]=255;
    const QJsonObject def{{"sql","SELECT id,grp,amount,marker FROM GroupRuleRows ORDER BY id"},{"title","GROUP_CONDITIONS"},{"groups",QJsonArray{QJsonObject{{"field","grp"},{"header",true},{"footer_expression","=Sum([amount])"},{"footer_format","0.0000"}}}},{"footer_expression","=Sum([amount])"},{"footer_format","0.0000"},{"conditional_formats",QJsonObject{{"native_group_header_0",QJsonArray{magenta,cyan}},{"native_group_footer_0",QJsonArray{blue,yellow,green}},{"native_report_summary",QJsonArray{totalRule}}}}};
    const QString name="Saved group conditions";const auto revision=storeNativeDesign(db,"report",name,def,{});const auto stored=loadNativeStoredReport(db,name);assert(stored);const auto layout=parseAccessFormLayout(QString::fromUtf8(stored->layout));
    assert(layout.reportGroupSections.size()==2);const auto footer=std::find_if(layout.controls.cbegin(),layout.controls.cend(),[](const auto& c){return c.name=="native_group_footer_0";});assert(footer!=layout.controls.cend()&&nativeConditionalReportTarget(layout,*footer));
    AccessFormPreview preview(name,stored->layout,stored->code,db,nullptr,false,{},std::nullopt,0,-1,stored->recordSource);const auto file=output.filePath("native-group-conditions.pdf");assert(preview.exportReportPdf(file)&&preview.close());
    if(const auto tool=QStandardPaths::findExecutable("pdftoppm");!tool.isEmpty()){
        const auto prefix=output.filePath("native-group-colors");QProcess raster;raster.start(tool,{"-r","96","-png",file,prefix});assert(raster.waitForFinished(20000)&&raster.exitCode()==0);
        const QImage page(prefix+"-1.png");assert(!page.isNull());auto rows=[&](QColor c){QList<int> ys;for(int y=0;y<page.height();++y){int pixels=0;for(int x=0;x<page.width();++x)if(page.pixelColor(x,y)==c)++pixels;if(pixels>=40)ys.append(y);}return ys;};
        const auto y=rows(Qt::yellow),b=rows(Qt::blue),g=rows(Qt::green),m=rows(Qt::magenta),c=rows(Qt::cyan),r=rows(Qt::red);assert(!y.isEmpty()&&!b.isEmpty()&&!g.isEmpty()&&!m.isEmpty()&&!c.isEmpty()&&!r.isEmpty()&&m.last()<y.first()&&y.last()<c.first()&&c.last()<b.first()&&b.last()<g.first()&&g.last()<r.first());
    }
    auto countTwo=magenta;countTwo["expression1"]="2";
    auto countOne=cyan;countOne["expression1"]="1";
    auto countZero=totalRule;countZero["expression1"]="0";
    auto countAll=green;countAll["operator"]=2;countAll["expression1"]="7";
    const QJsonObject counts{{"sql","SELECT grp,marker FROM GroupRuleRows ORDER BY id"},{"groups",QJsonArray{QJsonObject{{"field","grp"},{"header",true},{"footer_expression","=Count([marker])"}}}},{"footer_expression","=Count(*)"},{"conditional_formats",QJsonObject{{"native_group_footer_0",QJsonArray{countTwo,countOne,countZero}},{"native_report_summary",QJsonArray{countAll}}}}};
    const QString countName="Saved grouped counts";(void)storeNativeDesign(db,"report",countName,counts,{});const auto countSource=loadNativeStoredReport(db,countName);assert(countSource);
    AccessFormPreview countPreview(countName,countSource->layout,countSource->code,db,nullptr,false,{},std::nullopt,0,-1,countSource->recordSource);const auto countFile=output.filePath("report-count-conditions.pdf");assert(countPreview.exportReportPdf(countFile)&&countPreview.close());
    const auto rasterRows=[&](const QString& file,const QString& prefix,QColor color){
        QProcess raster;raster.start(QStandardPaths::findExecutable("pdftoppm"),{"-r","96","-png",file,prefix});assert(raster.waitForFinished(20000)&&raster.exitCode()==0);
        const QImage page(prefix+"-1.png");assert(!page.isNull());QList<int> ys;for(int y=0;y<page.height();++y){int pixels=0;for(int x=0;x<page.width();++x)if(page.pixelColor(x,y)==color)++pixels;if(pixels>=40)ys.append(y);}return ys;
    };
    if(!QStandardPaths::findExecutable("pdftoppm").isEmpty()){
        const auto m=rasterRows(countFile,output.filePath("counts-m"),Qt::magenta),c=rasterRows(countFile,output.filePath("counts-c"),Qt::cyan),r=rasterRows(countFile,output.filePath("counts-r"),Qt::red),g=rasterRows(countFile,output.filePath("counts-g"),Qt::green);
        assert(m.size()>=10&&c.size()>=2*m.size()-2&&r.size()>=10&&g.size()>=10&&m.last()<c.first()&&c.last()<r.first()&&r.last()<g.first());
    }
    for(const bool empty:{false,true}){
        auto exactCount=countAll;exactCount["expression1"]=empty?"0":"4";
        const QString countFieldName=empty?"Saved empty report count":"Saved nonnull report count";
        const QJsonObject countField{{"sql",empty?"SELECT marker FROM GroupRuleRows WHERE ID<0":"SELECT marker FROM GroupRuleRows ORDER BY id"},{"footer_expression",empty?"=Count(*)":"=Count([marker])"},{"conditional_formats",QJsonObject{{"native_report_summary",QJsonArray{exactCount}}}}};
        (void)storeNativeDesign(db,"report",countFieldName,countField,{});const auto source=loadNativeStoredReport(db,countFieldName);assert(source);
        AccessFormPreview p(countFieldName,source->layout,source->code,db,nullptr,false,{},std::nullopt,0,-1,source->recordSource);const auto pdf=output.filePath(empty?"empty-count.pdf":"field-count.pdf");assert(p.exportReportPdf(pdf)&&p.close());
        if(!QStandardPaths::findExecutable("pdftoppm").isEmpty())assert(rasterRows(pdf,output.filePath(empty?"empty-count":"field-count"),Qt::green).size()>=10);
    }
    auto invalid=def;auto wrong=blue;wrong["expression1"]="[amount] > 0";invalid["conditional_formats"]=QJsonObject{{"native_group_footer_0",QJsonArray{wrong}}};
    int error=0;try{(void)nativeStoredReport(name,invalid,db);}catch(const VbaRuntimeError& e){error=e.number;}assert(error==3251);
    assert(q.exec("SELECT amount FROM GroupRuleRows ORDER BY ID"));for(const auto v:{60001,40000,-80000,179999,20000,10000})assert(q.next()&&q.value(0).toLongLong()==v);assert(q.next()&&q.value(0).isNull()&&!q.next());q.finish();std::cout<<"Native saved group conditional report: exact Currency sum, fixed header colors, constant header precedence, real PDF colors and cross-band refusal verified\n";
}

void testNativeSavedTextGroupConditionalDesign() {
    using namespace linaccess;
    QTemporaryDir output;assert(output.isValid());auto db=QSqlDatabase::addDatabase("QSQLITE","native-saved-text-group-conditional");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery q(db);assert(q.exec("CREATE TABLE TextGroupRuleRows(id INTEGER4 PRIMARY KEY, grp TEXT, amount INTEGER4)"));
    assert(q.exec("INSERT INTO TextGroupRuleRows VALUES(1,'ALPHA',6),(2,'ALPHA',7),(3,'ALPHA',8),(4,'BETA',9),(5,'BETA',10),(6,NULL,3)"));
    assert(q.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB,source_sha256 TEXT,status TEXT,format TEXT)"));q.finish();
    const QJsonObject magenta{{"type",0},{"operator",2},{"expression1","\"alpha\""},{"font_bold",true},{"font_italic",false},{"font_underline",false},{"fore_color",0},{"back_color",16711935}};
    auto cyan=magenta;cyan["operator"]=3;cyan["back_color"]=16776960;
    auto yellow=magenta;yellow["type"]=1;yellow.remove("operator");yellow["expression1"]="[native_group_header_0] = \"beta\"";yellow["back_color"]=65535;
    auto red=magenta;red["type"]=1;red.remove("operator");red["expression1"]="IsNull([native_group_header_0])";red["back_color"]=255;
    const QString name="Saved text group conditions";
    const QJsonObject def{{"sql","SELECT grp,amount FROM TextGroupRuleRows ORDER BY id"},{"groups",QJsonArray{QJsonObject{{"field","grp"},{"header",true},{"footer_expression","=Sum([amount])"}}}},{"conditional_formats",QJsonObject{{"native_group_header_0",QJsonArray{magenta,cyan,red}},{"native_group_footer_0",QJsonArray{yellow}}}}};
    (void)storeNativeDesign(db,"report",name,def,{});const auto stored=loadNativeStoredReport(db,name);assert(stored);
    AccessFormPreview preview(name,stored->layout,stored->code,db,nullptr,false,{},std::nullopt,0,-1,stored->recordSource);const auto file=output.filePath("text-group.pdf");assert(preview.exportReportPdf(file)&&preview.close());
    const auto rasterTool=QStandardPaths::findExecutable("pdftoppm");
    const auto raster=[&](const QString& pdf,const QString& prefix){QProcess process;process.start(rasterTool,{"-r","96","-png",pdf,prefix});assert(process.waitForFinished(20000)&&process.exitCode()==0);};
    const auto rows=[](const QString& path,QColor color){const QImage page(path);assert(!page.isNull());QList<int> ys;for(int y=0;y<page.height();++y){int pixels=0;for(int x=0;x<page.width();++x)if(page.pixelColor(x,y)==color)++pixels;if(pixels>=40)ys.append(y);}return ys;};
    if(!rasterTool.isEmpty()){
        const auto prefix=output.filePath("text-group-colors");raster(file,prefix);const auto path=prefix+"-1.png";const auto m=rows(path,Qt::magenta),c=rows(path,Qt::cyan),y=rows(path,Qt::yellow);assert(m.size()>=10&&c.size()>=10&&y.size()>=10&&m.last()<c.first()&&c.last()<y.first());
        const auto n=rows(path,Qt::red);assert(n.size()>=10);for(const auto& band:{m,c,y,n})assert(band.last()-band.first()+1<=25);
    }
    auto invalid=def;invalid["conditional_formats"]=QJsonObject{{"native_group_footer_0",QJsonArray{magenta}}};int error=0;try{(void)nativeStoredReport(name,invalid,db);}catch(const VbaRuntimeError& e){error=e.number;}assert(error==3251);
    const QJsonObject repeatDef{{"sql","SELECT grp,amount FROM TextGroupRuleRows WHERE grp='ALPHA' ORDER BY id"},{"groups",QJsonArray{QJsonObject{{"field","grp"},{"header",true},{"repeat_header",true}}}},{"detail_force_new_page",2},{"conditional_formats",QJsonObject{{"native_group_header_0",QJsonArray{magenta}}}}};
    const QString repeatName="Saved repeated text group conditions";(void)storeNativeDesign(db,"report",repeatName,repeatDef,{});const auto repeat=loadNativeStoredReport(db,repeatName);assert(repeat);
    AccessFormPreview repeated(repeatName,repeat->layout,repeat->code,db,nullptr,false,{},std::nullopt,0,-1,repeat->recordSource);assert(repeated.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==3);
    const auto repeatFile=output.filePath("repeat-text-group.pdf");assert(repeated.exportReportPdf(repeatFile)&&repeated.close());
    if(!rasterTool.isEmpty()){
        const auto prefix=output.filePath("repeat-text-colors");raster(repeatFile,prefix);
        for(int page=1;page<=3;++page){const auto m=rows(prefix+"-"+QString::number(page)+".png",Qt::magenta);assert(m.size()>=10&&m.last()-m.first()+1<=25);}
    }
    assert(q.exec("CREATE TABLE TextNullRows(ID INTEGER4 PRIMARY KEY, marker TEXT)"));assert(q.exec("INSERT INTO TextNullRows VALUES(1,NULL),(2,''),(3,'Österreich')"));q.finish();
    const QString nullName="Saved text Null conditions";auto nullRule=red;nullRule["expression1"]="IsNull([marker])";auto nonnullRule=nullRule;nonnullRule["expression1"]="Not IsNull([marker])";nonnullRule["back_color"]=65280;
    const QJsonObject nullDef{{"sql","SELECT marker FROM TextNullRows ORDER BY id"},{"conditional_formats",QJsonObject{{"marker",QJsonArray{nullRule,nonnullRule}}}}};
    (void)storeNativeDesign(db,"report",nullName,nullDef,{});const auto nullReport=loadNativeStoredReport(db,nullName);assert(nullReport);
    AccessFormPreview nullPreview(nullName,nullReport->layout,nullReport->code,db,nullptr,false,{},std::nullopt,0,-1,nullReport->recordSource);const auto nullFile=output.filePath("text-null.pdf");assert(nullPreview.exportReportPdf(nullFile)&&nullPreview.close());
    if(!rasterTool.isEmpty()){
        const auto prefix=output.filePath("text-null-colors");raster(nullFile,prefix);const auto path=prefix+"-1.png";const auto n=rows(path,Qt::red),nonnull=rows(path,Qt::green);assert(n.size()>=10&&nonnull.size()>=2*n.size()-2&&n.last()<nonnull.first());
    }
    assert(q.exec("SELECT marker FROM TextNullRows ORDER BY id")&&q.next()&&q.value(0).isNull()&&q.next()&&!q.value(0).isNull()&&q.value(0).toString().isEmpty()&&q.next()&&q.value(0).toString()=="Österreich"&&!q.next());q.finish();
    assert(q.exec("CREATE TABLE ScalarNullRows(ID INTEGER4 PRIMARY KEY,stamp DATETIME,wide REAL)"));assert(q.exec("INSERT INTO ScalarNullRows VALUES(1,NULL,NULL),(2,'2026-12-31 13:45:00',-0.125),(3,'2027-01-02 09:00:00',0.0)"));q.finish();
    for(const QString field:{"stamp","wide"}){
        auto missing=nullRule;missing["expression1"]="IsNull(["+field+"])";auto present=nonnullRule;present["expression1"]="Not IsNull(["+field+"])";
        const QString scalarName="Saved scalar Null "+field;
        const QJsonObject scalarDef{{"sql","SELECT "+field+" FROM ScalarNullRows ORDER BY id"},{"conditional_formats",QJsonObject{{field,QJsonArray{missing,present}}}}};
        (void)storeNativeDesign(db,"report",scalarName,scalarDef,{});const auto scalarReport=loadNativeStoredReport(db,scalarName);assert(scalarReport);
        AccessFormPreview scalarPreview(scalarName,scalarReport->layout,scalarReport->code,db,nullptr,false,{},std::nullopt,0,-1,scalarReport->recordSource);const auto scalarPdf=output.filePath(field+"-null.pdf");assert(scalarPreview.exportReportPdf(scalarPdf)&&scalarPreview.close());
        if(!rasterTool.isEmpty()){
            const auto prefix=output.filePath(field+"-null-colors");raster(scalarPdf,prefix);const auto path=prefix+"-1.png";const auto n=rows(path,Qt::red),nonnull=rows(path,Qt::green);assert(n.size()>=10&&nonnull.size()>=2*n.size()-2&&n.last()<nonnull.first());
        }
    }
    assert(q.exec("SELECT stamp,wide FROM ScalarNullRows ORDER BY id")&&q.next()&&q.value(0).isNull()&&q.value(1).isNull()&&q.next()&&!q.value(0).isNull()&&q.value(1).toDouble()==-0.125&&q.next()&&!q.value(0).isNull()&&q.value(1).toDouble()==0&&!q.next());q.finish();
    assert(q.exec("SELECT grp,amount FROM TextGroupRuleRows ORDER BY id"));for(int i=0;i<6;++i){assert(q.next()&&q.value(1).toInt()==(i<5?i+6:3));if(i<5)assert(q.value(0).toString()==(i<3?"ALPHA":"BETA"));else assert(q.value(0).isNull());}assert(!q.next());q.finish();
    std::cout<<"Native saved text group conditional report: equality, inequality, constant header expression, Null, repeated header PDF and unchanged source verified\n";
}

void testReportConditionalReferenceDetail() {
    using namespace linaccess;
    QTemporaryDir output;assert(output.isValid());auto db=QSqlDatabase::addDatabase("QSQLITE","native-report-conditional-reference");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE native_report_conditional(id INTEGER4 PRIMARY KEY,amount INTEGER4,marker TEXT)"));
    assert(query.exec("INSERT INTO native_report_conditional VALUES(1,99,'FIRST_ROW'),(2,100,'SECOND_ROW'),(3,NULL,'NULL_ROW'),(4,200,'LAST_ROW'),(5,NULL,NULL)"));
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,source_sha256 TEXT,source_filename TEXT,kind TEXT,name TEXT,status TEXT,format TEXT,detail TEXT,source_bytes BLOB)"));
    const QByteArray source=R"REPORT(Begin Report
RecordSource ="SELECT id,amount,marker FROM native_report_conditional ORDER BY id"
Width =5000
Begin Section
Name ="DetailSection"
Height =600
Begin TextBox
Name ="Amount"
ControlSource ="amount"
ForeColor =0
BackColor =16777215
Width =2300
Height =450
ConditionalFormat = Begin
0x0102
End
End
Begin TextBox
Name ="Marker"
ControlSource ="marker"
Left =2400
ForeColor =0
BackColor =16777215
Width =2500
Height =450
ConditionalFormat = Begin
0x0304
End
End
End
End
)REPORT";
    const QString origin(64,'a'),archive(64,'b'),sourceHash=QString::fromLatin1(QCryptographicHash::hash(source,QCryptographicHash::Sha256).toHex());
    const QJsonObject yellow{{"index",0},{"type",0},{"operator",5},{"expression1",QJsonObject{{"managed_type","Int32"},{"value","100"}}},{"expression2",QJsonValue::Null},{"fore_color",0},{"back_color",65535},{"font_bold",true},{"font_italic",false},{"font_underline",false},{"enabled",true}};
    auto green=yellow;green["index"]=1;green["operator"]=4;green["expression1"]=QJsonObject{{"managed_type","Int32"},{"value","0"}};green["back_color"]=65280;
    auto blue=yellow;blue["type"]=1;blue["operator"]=QJsonValue::Null;blue["expression1"]=QJsonObject{{"managed_type","String"},{"value","[Amount] <= 100"}};blue["back_color"]=16711680;blue["fore_color"]=16777215;
    auto magenta=yellow;magenta["index"]=1;magenta["operator"]=2;magenta["expression1"]=QJsonObject{{"managed_type","String"},{"value",R"EXPR("null_row")EXPR"}};magenta["back_color"]=16711935;
    auto red=yellow;red["index"]=2;red["operator"]=3;red["expression1"]=QJsonObject{{"managed_type","String"},{"value",R"EXPR("FIRST_ROW")EXPR"}};red["back_color"]=255;
    QJsonObject obj{{"kind","report"},{"name","ConditionalDetail"},{"source_sha256",sourceHash},{"status","inspected"},{"controls",QJsonArray{
        QJsonObject{{"control","Amount"},{"status","read"},{"count",2},{"rules",QJsonArray{yellow,green}}},
        QJsonObject{{"control","Marker"},{"status","read"},{"count",3},{"rules",QJsonArray{blue,magenta,red}}}}}};
    const QByteArray packet=QJsonDocument(QJsonObject{{"format","linaccess-access11-conditional-reference-v1"},{"source_sha256",origin},{"handoff_sha256",archive},{"access_version","11.0"},{"view","design"},{"records_read",false},{"vba_requested",false},{"objects",QJsonArray{obj}}}).toJson();
    assert(query.prepare("INSERT INTO _la_access_artifacts(source_sha256,source_filename,kind,name,status,format,source_bytes) VALUES (?,'synthetic.mdb','report','ConditionalDetail','source_only','access-saveastext',?)"));
    query.addBindValue(origin);query.addBindValue(source);assert(query.exec());query.finish();
    assert(nativeImportConditionalReference(db,packet).inserted);
    const auto target=output.filePath("conditional-detail.pdf");
    {
        AccessFormPreview report("ConditionalDetail",source,{},db);
        const auto* amount=report.findChild<QLineEdit*>("access-control-Amount");const auto* marker=report.findChild<QLineEdit*>("access-control-Marker");assert(amount&&marker);
        const auto amountPalette=amount->palette(),markerPalette=marker->palette();const auto amountFont=amount->font(),markerFont=marker->font();
        assert(report.hasDataSource()&&report.exportReportPdf(target));
        assert(amount->palette()==amountPalette&&marker->palette()==markerPalette&&amount->font()==amountFont&&marker->font()==markerFont&&report.close());
    }
    QFile previous(target);assert(previous.open(QIODevice::ReadOnly));const auto pdf=previous.readAll();previous.close();assert(pdf.startsWith("%PDF"));
    if(const auto tool=QStandardPaths::findExecutable("pdftotext");!tool.isEmpty()){
        QProcess reader;reader.start(tool,{"-layout",target,"-"});assert(reader.waitForFinished(10000)&&reader.exitCode()==0);
        const auto text=QString::fromUtf8(reader.readAllStandardOutput());
        assert(text.contains("FIRST_ROW")&&text.contains("SECOND_ROW")&&text.contains("NULL_ROW")&&text.contains("LAST_ROW"));
    }
    if(const auto tool=QStandardPaths::findExecutable("pdftoppm");!tool.isEmpty()){
        const auto prefix=output.filePath("conditional-colors");QProcess raster;raster.start(tool,{"-r","96","-png",target,prefix});assert(raster.waitForFinished(20000)&&raster.exitCode()==0);
        const QImage page(prefix+"-1.png");assert(!page.isNull());
        const auto rows=[&](QColor c){QList<int> ys;for(int y=0;y<page.height();++y){int pixels=0;for(int x=0;x<page.width();++x)if(page.pixelColor(x,y)==c)++pixels;if(pixels>=40)ys.append(y);}return ys;};
        const auto y=rows(Qt::yellow),g=rows(Qt::green),b=rows(Qt::blue),m=rows(Qt::magenta),r=rows(Qt::red);
        assert(y.size()>=10&&g.size()>=20&&b.size()>=20&&y.last()<g.first()&&g.last()>b.last());
        assert(m.size()>=10&&r.size()>=10&&b.last()<m.first()&&m.last()<r.first());
        assert(m.last()-m.first()+1<=35&&r.last()-r.first()+1<=35); // Null text in fifth band does not match inequality.
    }
    {
        AccessFormPreview missing("ConditionalDetail",source+"\n",{},db);assert(missing.hasDataSource()&&!missing.exportReportPdf(target));
        assert(missing.property("la_report_output_error").toString().startsWith("ReportConditionalFormat:")&&missing.close());
    }
    assert(previous.open(QIODevice::ReadOnly)&&previous.readAll()==pdf);previous.close();
    assert(query.exec("SELECT amount FROM native_report_conditional ORDER BY id")&&query.next()&&query.value(0).toInt()==99&&query.next()&&query.value(0).toInt()==100&&query.next()&&query.value(0).isNull()&&query.next()&&query.value(0).toInt()==200&&query.next()&&query.value(0).isNull()&&!query.next());query.finish();
    assert(query.exec("SELECT source_bytes FROM _la_access_artifacts WHERE kind='report'")&&query.next()&&query.value(0).toByteArray()==source&&!query.next());query.finish();db.close();
    std::cout<<"Matched conditional report reference: detail band numeric/text first-match, row colors, restoration and missing-reference PDF refusal verified\n";
}


void testReportConditionalReferenceGroupSum(bool currency) {
    using namespace linaccess;
    QTemporaryDir output;assert(output.isValid());auto db=QSqlDatabase::addDatabase("QSQLITE",currency?"native-group-conditional-currency-reference":"native-group-conditional-reference");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);
    assert(query.exec(QString("CREATE TABLE native_group_conditional(id INTEGER4 PRIMARY KEY,grp TEXT,amount ")+(currency?"CURRENCY_TICKS":"INTEGER4")+")"));
    const QList<qlonglong> values=currency?QList<qlonglong>{60001,40000,-80000,179999}:QList<qlonglong>{6,7,-8,12};
    assert(query.exec(QString("INSERT INTO native_group_conditional VALUES(1,'A',%1),(2,'A',%2),(3,'B',%3),(4,'B',%4),(5,'C',NULL),(6,'C',NULL)").arg(values[0]).arg(values[1]).arg(values[2]).arg(values[3])));
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,source_sha256 TEXT,source_filename TEXT,kind TEXT,name TEXT,status TEXT,format TEXT,detail TEXT,source_bytes BLOB)"));query.finish();
    const QString sql="SELECT id,grp,amount FROM native_group_conditional ORDER BY id";
    const auto stored=nativeStoredReport("GroupSum",QJsonObject{{"sql",sql},{"title","GROUP_SUM"},{"groups",QJsonArray{QJsonObject{{"field","grp"},{"header",true},{"footer_expression","=Sum([amount])"},{"footer_format",currency?"0.0000":"0"}}}}},db);
    auto source=stored.layout;
    source.replace("Begin Report\n","Begin Report\nRecordSource =\""+sql.toUtf8()+"\"\n");
    const QByteArray footer="Name =\"native_group_footer_0\"\nControlSource =\"=Sum([amount])\"";
    assert(source.contains(footer));source.replace(footer,footer+"\nBackStyle =1\nBackColor =16777215\nForeColor =0\nConditionalFormat = Begin\n0x0102\nEnd");
    const auto layout=parseAccessFormLayout(QString::fromUtf8(source));assert(layout.reportGroupSections.size()==2);
    const auto total=std::find_if(layout.controls.cbegin(),layout.controls.cend(),[](const auto& c){return c.name=="native_group_footer_0";});
    assert(total!=layout.controls.cend()&&total->conditionalFormatSeen&&total->controlSource=="=Sum([amount])");
    const QJsonObject yellow{{"index",0},{"type",0},{"operator",4},{"expression1",QJsonObject{{"managed_type","Int32"},{"value","10"}}},{"expression2",QJsonValue::Null},{"fore_color",0},{"back_color",65535},{"font_bold",true},{"font_italic",false},{"font_underline",false},{"enabled",true}};
    auto green=yellow;green["index"]=1;green["operator"]=5;green["back_color"]=65280;
    const auto addReference=[&](const QString& name,const QByteArray& original,QChar fill) {
        const QString origin(64,fill),archive(64,'b'),hash=QString::fromLatin1(QCryptographicHash::hash(original,QCryptographicHash::Sha256).toHex());
        const QJsonObject obj{{"kind","report"},{"name",name},{"source_sha256",hash},{"status","inspected"},{"controls",QJsonArray{
            QJsonObject{{"control","native_group_footer_0"},{"status","read"},{"count",2},{"rules",QJsonArray{yellow,green}}}}}};
        const auto packet=QJsonDocument(QJsonObject{{"format","linaccess-access11-conditional-reference-v1"},{"source_sha256",origin},{"handoff_sha256",archive},{"access_version","11.0"},{"view","design"},{"records_read",false},{"vba_requested",false},{"objects",QJsonArray{obj}}}).toJson();
        assert(query.prepare("INSERT INTO _la_access_artifacts(source_sha256,source_filename,kind,name,status,format,source_bytes) VALUES (?,'synthetic.mdb','report',?,'source_only','access-saveastext',?)"));
        query.addBindValue(origin);query.addBindValue(name);query.addBindValue(original);assert(query.exec());query.finish();
        assert(nativeImportConditionalReference(db,packet).inserted);
    };
    addReference("GroupSum",source,'a');
    const auto target=output.filePath("conditional-group-sum.pdf");
    {
        AccessFormPreview report("GroupSum",source,{},db);
        const auto* sum=report.findChild<QLineEdit*>("access-control-native_group_footer_0");assert(sum);
        const auto palette=sum->palette();const auto font=sum->font();
        assert(report.hasDataSource()&&report.exportReportPdf(target));
        assert(sum->palette()==palette&&sum->font()==font&&report.close());
    }
    QFile previous(target);assert(previous.open(QIODevice::ReadOnly));const auto pdf=previous.readAll();previous.close();assert(pdf.startsWith("%PDF"));
    if(const auto tool=QStandardPaths::findExecutable("pdftotext");!tool.isEmpty()){
        QProcess reader;reader.start(tool,{"-layout",target,"-"});assert(reader.waitForFinished(10000)&&reader.exitCode()==0);
        const auto text=QString::fromUtf8(reader.readAllStandardOutput());
        if(currency)assert(text.contains("10.0001")&&text.contains("9.9999"));else assert(text.contains("13")&&text.contains("4"));
    }
    if(const auto tool=QStandardPaths::findExecutable("pdftoppm");!tool.isEmpty()){
        const auto prefix=output.filePath("conditional-group-colors");QProcess raster;raster.start(tool,{"-r","96","-png",target,prefix});assert(raster.waitForFinished(20000)&&raster.exitCode()==0);
        const QImage page(prefix+"-1.png");assert(!page.isNull());
        const auto rows=[&](QColor c){QList<int> ys;for(int y=0;y<page.height();++y){int pixels=0;for(int x=0;x<page.width();++x)if(page.pixelColor(x,y)==c)++pixels;if(pixels>=40)ys.append(y);}return ys;};
        const auto y=rows(Qt::yellow),g=rows(Qt::green);assert(y.size()>=10&&g.size()>=10&&y.last()<g.first());
        assert(y.last()-y.first()+1<=25&&g.last()-g.first()+1<=25); // exactly one footer of each colour, Null group uncoloured
    }
    auto unsupported=source;unsupported.replace("=Sum([amount])","=Sum([amount]*2)");
    addReference("UnsupportedSum",unsupported,'c');
    {
        AccessFormPreview rejected("UnsupportedSum",unsupported,{},db);
        assert(rejected.hasDataSource()&&!rejected.exportReportPdf(target));
        assert(rejected.property("la_report_output_error").toString().startsWith("ReportConditionalFormat:")&&rejected.close());
    }
    assert(previous.open(QIODevice::ReadOnly)&&previous.readAll()==pdf);previous.close();
    assert(query.exec("SELECT amount FROM native_group_conditional ORDER BY id"));for(auto value:values)assert(query.next()&&query.value(0).toLongLong()==value);assert(query.next()&&query.value(0).isNull()&&query.next()&&query.value(0).isNull()&&!query.next());query.finish();
    assert(query.prepare("SELECT source_bytes FROM _la_access_artifacts WHERE kind='report' AND name=?"));query.addBindValue("GroupSum");assert(query.exec()&&query.next()&&query.value(0).toByteArray()==source&&!query.next());query.finish();db.close();
    std::cout<<"Matched conditional group footer ("<<(currency?"Currency":"Long")<<"): exact cached Sum, group isolation, Null and guarded unsupported expression verified\n";
}


void testReportConditionalHeaderInvariant(bool text=false) {
    using namespace linaccess;
    QTemporaryDir output;assert(output.isValid());auto db=QSqlDatabase::addDatabase("QSQLITE",text?"native-group-conditional-text-invariant":"native-group-conditional-invariant");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);
    assert(query.exec(text?"CREATE TABLE native_header_conditional(id INTEGER4 PRIMARY KEY,grp TEXT,kind TEXT,amount INTEGER4)":"CREATE TABLE native_header_conditional(id INTEGER4 PRIMARY KEY,grp TEXT,kind INTEGER4,amount INTEGER4)"));
    assert(query.exec(text?"INSERT INTO native_header_conditional VALUES(1,'A','ALPHA',6),(2,'A','ALPHA',7),(3,'B','BETA',8),(4,'B','BETA',9),(5,'C',NULL,1),(6,'C',NULL,2)":"INSERT INTO native_header_conditional VALUES(1,'A',3,6),(2,'A',3,7),(3,'B',4,8),(4,'B',4,9),(5,'C',NULL,1),(6,'C',NULL,2)"));
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,source_sha256 TEXT,source_filename TEXT,kind TEXT,name TEXT,status TEXT,format TEXT,detail TEXT,source_bytes BLOB)"));query.finish();
    const QString sql="SELECT id,grp,kind,amount FROM native_header_conditional ORDER BY id";
    const auto stored=nativeStoredReport("GroupHeaderRule",QJsonObject{{"sql",sql},{"title","GROUP_HEADER_RULE"},{"groups",QJsonArray{QJsonObject{{"field","grp"},{"header",true},{"footer_expression","=Sum([amount])"}}}}},db);
    auto source=stored.layout;source.replace("Begin Report\n","Begin Report\nRecordSource =\""+sql.toUtf8()+"\"\n");
    const auto header=source.indexOf("Begin BreakHeader\n");assert(header>=0);
    const auto pos=source.indexOf("Begin TextBox\n",header);assert(pos>header);
    source.insert(pos,"Begin TextBox\nName =\"KindCode\"\nControlSource =\"kind\"\nVisible =0\nLeft =30\nTop =30\nWidth =1000\nHeight =300\nEnd\n");
    const QByteArray footer="Name =\"native_group_footer_0\"\nControlSource =\"=Sum([amount])\"";
    assert(source.contains(footer));source.replace(footer,footer+"\nBackStyle =1\nBackColor =16777215\nForeColor =0\nConditionalFormat = Begin\n0x0102\nEnd");
    const QString origin(64,'a'),archive(64,'b'),hash=QString::fromLatin1(QCryptographicHash::hash(source,QCryptographicHash::Sha256).toHex());
    const QJsonObject condition{{"index",0},{"type",1},{"operator",QJsonValue::Null},{"expression1",QJsonObject{{"managed_type","String"},{"value",text?"[KindCode]<>\"beta\"":"[KindCode]<>4"}}},{"expression2",QJsonValue::Null},{"fore_color",0},{"back_color",65535},{"font_bold",true},{"font_italic",false},{"font_underline",false},{"enabled",true}};
    const QJsonObject obj{{"kind","report"},{"name","GroupHeaderRule"},{"source_sha256",hash},{"status","inspected"},{"controls",QJsonArray{
        QJsonObject{{"control","native_group_footer_0"},{"status","read"},{"count",1},{"rules",QJsonArray{condition}}}}}};
    const auto packet=QJsonDocument(QJsonObject{{"format","linaccess-access11-conditional-reference-v1"},{"source_sha256",origin},{"handoff_sha256",archive},{"access_version","11.0"},{"view","design"},{"records_read",false},{"vba_requested",false},{"objects",QJsonArray{obj}}}).toJson();
    assert(query.prepare("INSERT INTO _la_access_artifacts(source_sha256,source_filename,kind,name,status,format,source_bytes) VALUES (?,'synthetic.mdb','report','GroupHeaderRule','source_only','access-saveastext',?)"));
    query.addBindValue(origin);query.addBindValue(source);assert(query.exec());query.finish();assert(nativeImportConditionalReference(db,packet).inserted);
    const auto target=output.filePath("conditional-header-invariant.pdf");
    {
        AccessFormPreview report("GroupHeaderRule",source,{},db);
        const auto* sum=report.findChild<QLineEdit*>("access-control-native_group_footer_0");assert(sum);
        const auto palette=sum->palette();const auto font=sum->font();
        assert(report.hasDataSource()&&report.exportReportPdf(target));
        assert(sum->palette()==palette&&sum->font()==font&&report.close());
    }
    QFile previous(target);assert(previous.open(QIODevice::ReadOnly));const auto pdf=previous.readAll();previous.close();assert(pdf.startsWith("%PDF"));
    if(const auto tool=QStandardPaths::findExecutable("pdftotext");!tool.isEmpty()){
        QProcess reader;reader.start(tool,{"-layout",target,"-"});assert(reader.waitForFinished(10000)&&reader.exitCode()==0);
        const auto text=QString::fromUtf8(reader.readAllStandardOutput());assert(text.contains("13")&&text.contains("17"));
    }
    if(const auto tool=QStandardPaths::findExecutable("pdftoppm");!tool.isEmpty()){
        const auto prefix=output.filePath("conditional-header-colors");QProcess raster;raster.start(tool,{"-r","96","-png",target,prefix});assert(raster.waitForFinished(20000)&&raster.exitCode()==0);
        const QImage page(prefix+"-1.png");assert(!page.isNull());QList<int> ys;
        for(int y=0;y<page.height();++y){int pixels=0;for(int x=0;x<page.width();++x)if(page.pixelColor(x,y)==QColor(Qt::yellow))++pixels;if(pixels>=40)ys.append(y);}
        assert(ys.size()>=10&&ys.last()-ys.first()+1<=25);
    }
    assert(query.exec(text?"UPDATE native_header_conditional SET kind='alpha' WHERE id=2":"UPDATE native_header_conditional SET kind=4 WHERE id=2"));query.finish();
    {
        AccessFormPreview rejected("GroupHeaderRule",source,{},db);
        assert(rejected.hasDataSource()&&!rejected.exportReportPdf(target));
        assert(rejected.property("la_report_output_error").toString().contains("nicht konstant")&&rejected.close());
    }
    assert(previous.open(QIODevice::ReadOnly)&&previous.readAll()==pdf);previous.close();
    assert(query.exec("SELECT amount FROM native_header_conditional ORDER BY id"));for(int value:{6,7,8,9,1,2})assert(query.next()&&query.value(0).toInt()==value);assert(!query.next());query.finish();db.close();
    std::cout<<"Matched header reference in group footer ("<<(text?"Text":"Long")<<"): constant typed group value, Null exclusion, mixed-group refusal and protected PDF verified\n";
}

void testReportTransparentConditionalReference() {
    using namespace linaccess;
    QTemporaryDir output;assert(output.isValid());auto db=QSqlDatabase::addDatabase("QSQLITE","native-report-transparent-conditional");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);assert(query.exec("CREATE TABLE transparent_condition(id INTEGER4 PRIMARY KEY,amount CURRENCY_TICKS)"));
    assert(query.exec("INSERT INTO transparent_condition VALUES(1,0),(2,10001),(3,-1)"));
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,source_sha256 TEXT,source_filename TEXT,kind TEXT,name TEXT,status TEXT,format TEXT,detail TEXT,source_bytes BLOB)"));
    const QByteArray source=R"REPORT(Begin Report
RecordSource ="SELECT id,amount FROM transparent_condition ORDER BY id"
Width =5100
Begin Section
Name ="DetailSection"
Height =600
BackColor =65535
Begin TextBox
Name ="Amount"
ControlSource ="amount"
ForeColor =0
BackColor =16777215
Width =2300
Height =450
End
Begin TextBox
Name ="StatusText"
ControlSource ="=IIf([Amount]=0,\"ZERO\",\"NONZERO\")"
Left =2400
ForeColor =0
BackColor =16777215
BackStyle =0
Width =2500
Height =450
ConditionalFormat = Begin
0x0102
End
End
End
End
)REPORT";
    const QString origin(64,'a'),archive(64,'b'),sourceHash=QString::fromLatin1(QCryptographicHash::hash(source,QCryptographicHash::Sha256).toHex());
    const QJsonObject rule{{"index",0},{"type",1},{"operator",QJsonValue::Null},{"expression1",QJsonObject{{"managed_type","String"},{"value","[Amount]<=0"}}},{"expression2",QJsonValue::Null},{"fore_color",255},{"back_color",16711935},{"font_bold",true},{"font_italic",false},{"font_underline",false},{"enabled",true}};
    const QJsonObject obj{{"kind","report"},{"name","TransparentConditional"},{"source_sha256",sourceHash},{"status","inspected"},{"controls",QJsonArray{QJsonObject{{"control","StatusText"},{"status","read"},{"count",1},{"rules",QJsonArray{rule}}}}}};
    const QByteArray packet=QJsonDocument(QJsonObject{{"format","linaccess-access11-conditional-reference-v1"},{"source_sha256",origin},{"handoff_sha256",archive},{"access_version","11.0"},{"view","design"},{"records_read",false},{"vba_requested",false},{"objects",QJsonArray{obj}}}).toJson();
    const auto parsed=parseAccessFormLayout(QString::fromUtf8(source));const auto c=std::find_if(parsed.controls.cbegin(),parsed.controls.cend(),[](const auto& c){return c.name=="StatusText";});assert(c!=parsed.controls.cend()&&c->backStyle==0&&c->controlSource.startsWith('='));
    assert(query.prepare("INSERT INTO _la_access_artifacts(source_sha256,source_filename,kind,name,status,format,source_bytes) VALUES (?,'synthetic.mdb','report','TransparentConditional','source_only','access-saveastext',?)"));query.addBindValue(origin);query.addBindValue(source);assert(query.exec());query.finish();assert(nativeImportConditionalReference(db,packet).inserted);
    AccessFormPreview preview("TransparentConditional",source,{},db);assert(preview.hasDataSource());
    auto* label=preview.findChild<QLineEdit*>("access-control-StatusText");assert(label&&label->palette().color(QPalette::Active,QPalette::Base).alpha()==0);const auto originalPalette=label->palette();const auto originalFont=label->font();
    const auto pdf=output.filePath("transparent.pdf");assert(preview.exportReportPdf(pdf));assert(label->palette()==originalPalette&&label->font()==originalFont&&preview.close());
    if(const auto tool=QStandardPaths::findExecutable("pdftoppm");!tool.isEmpty()){
        const auto prefix=output.filePath("transparent-colors");QProcess raster;raster.start(tool,{"-r","96","-png",pdf,prefix});assert(raster.waitForFinished(20000)&&raster.exitCode()==0);
        const QImage page(prefix+"-1.png");assert(!page.isNull());int red=0,magenta=0,yellow=0;QList<int> matched;
        for(int y=0;y<page.height();++y){int pixels=0;for(int x=0;x<page.width();++x){const auto color=page.pixelColor(x,y);if(color==Qt::red){++red;++pixels;}if(color==Qt::magenta)++magenta;if(color==Qt::yellow)++yellow;}if(pixels)matched.append(y);}
        assert(red>=8&&magenta==0&&yellow>=2000&&!matched.isEmpty()&&matched.last()-matched.first()>=60);
    }
    assert(query.exec("SELECT amount FROM transparent_condition ORDER BY id")&&query.next()&&query.value(0).toLongLong()==0&&query.next()&&query.value(0).toLongLong()==10001&&query.next()&&query.value(0).toLongLong()==-1&&!query.next());query.finish();
    assert(query.exec("SELECT source_bytes FROM _la_access_artifacts WHERE kind='report'")&&query.next()&&query.value(0).toByteArray()==source&&!query.next());query.finish();
    std::cout<<"Matched transparent conditional report detail: calculated text, first/last row foreground, no conditional background fill, original palette and rows preserved\n";
}

void testReportFormatRefusalDiagnostic() {
    QTemporaryDir output;assert(output.isValid());auto db=QSqlDatabase::addDatabase("QSQLITE","native-report-format-diagnostic");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);assert(query.exec("CREATE TABLE incompatible_report_text(id INTEGER4 PRIMARY KEY,marker TEXT)"));assert(query.exec("INSERT INTO incompatible_report_text VALUES(1,'NOT_A_NUMBER')"));query.finish();
    const QByteArray source=R"REPORT(Begin Report
RecordSource ="SELECT marker FROM incompatible_report_text"
Width =4000
Begin Section
Name ="DetailSection"
Height =600
Begin TextBox
Name ="FormatTarget"
ControlSource ="marker"
Format ="0.00"
Width =3000
Height =450
End
End
End
)REPORT";
    const auto target=output.filePath("existing.pdf");QFile f(target);assert(f.open(QIODevice::WriteOnly)&&f.write("prior verified bytes")==20);f.close();
    AccessFormPreview preview("Incompatible text format",source,{},db);assert(preview.hasDataSource());
    assert(!preview.exportReportPdf(target));const auto error=preview.property("la_report_output_error").toString();
    assert(error.startsWith("ReportControlFormat:")&&error.contains("FormatTarget")&&error.contains("(13)"));
    assert(f.open(QIODevice::ReadOnly)&&f.readAll()=="prior verified bytes");f.close();assert(preview.close());
    assert(query.exec("SELECT marker FROM incompatible_report_text")&&query.next()&&query.value(0).toString()=="NOT_A_NUMBER"&&!query.next());query.finish();
    std::cout<<"Report format refusal: exact control and error number, existing PDF and source data preserved\n";
}

void testObservedReportTextDisplay() {
    const auto priorLocale=QLocale();QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    QTemporaryDir output;assert(output.isValid());auto db=QSqlDatabase::addDatabase("QSQLITE","native-report-text-display-reference");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);assert(query.exec("CREATE TABLE observed_report_text(id INTEGER4 PRIMARY KEY,stamp TEXT,amount CURRENCY_TICKS)"));assert(query.exec("INSERT INTO observed_report_text VALUES(1,'Montag, 2. Januar 2017',-56700),(2,'Montag, 2. Januar 2017',0)"));query.finish();
    const QByteArray source=QString::fromUtf8(R"REPORT(Begin Report
RecordSource ="SELECT id,stamp,amount FROM observed_report_text ORDER BY id"
Width =6500
Begin Section
Name ="DetailSection"
Height =900
Begin TextBox
Name ="LabelIn"
ControlSource ="=IIf([id]=1,\"LottoEIN\",\"\")"
Format ="#,##0.00 €;-#,##0.00 €"
Width =2600
Height =450
End
Begin TextBox
Name ="LabelOut"
ControlSource ="=IIf([id]=1,\"LottoAus\",\"\")"
Format ="#,##0.00 €;-#,##0.00 €"
Left =3100
Width =2600
Height =450
End
Begin TextBox
Name ="DefaultCurrency"
ControlSource ="amount"
Top =470
Width =2200
Height =350
End
End
Begin PageFooter
Height =600
Begin TextBox
Name ="DayText"
ControlSource ="=[stamp]"
Format ="Short Date"
Width =3500
Height =450
End
Begin TextBox
Name ="PageText"
ControlSource ="=\"SEITE \" & [Page] & \" VON \" & [Pages]"
Left =3800
Width =2400
Height =450
End
End
End
)REPORT").toUtf8();
    AccessFormPreview preview("Observed report text display",source,{},db);assert(preview.hasDataSource());
    auto* label=preview.findChild<QLineEdit*>("access-control-LabelIn");assert(label&&label->text()=="LottoEIN"&&!label->property("la_format_error").toInt());
    auto* currency=preview.findChild<QLineEdit*>("access-control-DefaultCurrency");assert(currency&&currency->text()==QString::fromUtf8("-€ 5,67")&&!currency->property("la_format_error").toInt());
    const auto target=output.filePath("reference.pdf");assert(preview.exportReportPdf(target));
    if(const auto tool=QStandardPaths::findExecutable("pdftotext");!tool.isEmpty()){
        QProcess extract;extract.start(tool,{"-layout",target,"-"});assert(extract.waitForFinished(20000)&&extract.exitCode()==0);
        const auto text=QString::fromUtf8(extract.readAllStandardOutput()).simplified();
        assert(text.count("LottoEIN")==1&&text.count("LottoAus")==1&&text.contains("Montag, 2. Januar 2017")&&text.contains("SEITE 1 VON 1")&&text.contains(QString::fromUtf8("-€ 5,67"))&&text.contains(QString::fromUtf8("€ 0,00")));
    }
    assert(label->text()=="LottoEIN"&&preview.close());
    assert(query.exec("SELECT stamp,amount FROM observed_report_text ORDER BY id")&&query.next()&&query.value(0).toString()=="Montag, 2. Januar 2017"&&query.value(1).toLongLong()==-56700&&query.next()&&query.value(0).toString()=="Montag, 2. Januar 2017"&&query.value(1).toLongLong()==0&&!query.next());query.finish();
    // Explicit Format and other unobserved report masks are not relaxed.
    int failure=0;try{(void)linaccess::formatAccessValue(linaccess::VbaValue::string("LottoEIN"),"#,##0.00 €;-#,##0.00 €",true);}catch(const linaccess::VbaRuntimeError& error){failure=error.number;}assert(failure==13);
    QLocale::setDefault(priorLocale);
    std::cout<<"Access 11 synthetic RTF: report text, default bound Currency, empty labels and page footer verified\n";
}

void testReportEvents() {
    testImportedReportPageGeometry();
    testSortOnlyReportSource();
    testZeroHeightReportFooterControls();
    testNativeSavedGroupConditionalDesign();
    testNativeSavedTextGroupConditionalDesign();
    testNativeSavedReportConditionalDesign();
    testReportConditionalReferenceDetail();
    testReportTransparentConditionalReference();
    testReportFormatRefusalDiagnostic();
    testObservedReportTextDisplay();
    testReportConditionalReferenceGroupSum(false);
    testReportConditionalReferenceGroupSum(true);
    testReportConditionalHeaderInvariant();
    testReportConditionalHeaderInvariant(true);
    testFooterBreakAfterSortOnlyLevels();
    testDirectPrintOutTarget();
    testOpenReport();
    auto db = QSqlDatabase::addDatabase("QSQLITE","report-event-tests");
    db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,name TEXT)"));
    assert(query.exec("INSERT INTO records VALUES(1,'first'),(2,'second')"));
    assert(query.exec("CREATE TABLE events(id INTEGER PRIMARY KEY,name TEXT)"));
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB,source_sha256 TEXT,status TEXT,format TEXT)"));
    query.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('query','ranked',?)");
    query.addBindValue(QByteArray("SELECT TOP 1 id,name FROM records ORDER BY id")); assert(query.exec()); query.finish();
    testUnicodePrintCase(db);
    testLocalizedExplicitPrintCasts(db);
    testNullLiteralPrint();
    testScientificFloatingPrint();
    {
        // Real report edge geometry: the Access line begins exactly at the
        // end of a section; the line may not acquire the 14px form hitbox.
        const QByteArray edge=R"REPORT(Begin Report
Width =3993
RecordSource ="records"
Begin Section
Height =900
Begin Label
Name ="EdgeLabel"
Caption ="EDGE_PRINT"
Width =3993
Height =285
End
Begin Line
Name ="BottomLine"
Top =900
Width =3993
BorderColor =255
BorderWidth =2
End
End
End
)REPORT";
        auto layout=linaccess::parseAccessFormLayout(QString::fromUtf8(edge));assert(layout.controls.size()==2&&layout.controls[1].height==0&&layout.controls[1].lineBorderColor==255);
        AccessFormPreview report("Exact edge geometry",edge,{},db);
        auto* line=report.findChild<QWidget*>("access-control-BottomLine");auto* label=report.findChild<QWidget*>("access-control-EdgeLabel");
        assert(line&&label&&line->geometry()==QRect(0,57,266,3)&&label->geometry()==QRect(0,0,266,19));
        assert(line->grab().toImage().pixelColor(100,1)==QColor(Qt::red));
        QTemporaryDir output;assert(output.isValid());const auto pdf=output.filePath("edge.pdf");
        assert(report.exportReportPdf(pdf)&&QFileInfo(pdf).size()>0&&report.close());
        if(const auto rasterTool=QStandardPaths::findExecutable("pdftoppm");!rasterTool.isEmpty()) {
            QProcess raster;const auto prefix=output.filePath("edge-raster");raster.start(rasterTool,{"-r","96","-png",pdf,prefix});
            assert(raster.waitForFinished(20000)&&raster.exitCode()==0);QImage image(prefix+"-1.png");assert(!image.isNull());
            int red=0;for(int y=0;y<image.height();++y)for(int x=0;x<image.width();++x)if(image.pixelColor(x,y)==QColor(Qt::red))++red;
            assert(red>=800);
        }
        auto clipped=edge;clipped.replace("Name =\"EdgeLabel\"", "Name =\"EdgeLabel\"\nLeft =-15");
        AccessFormPreview clippedReport("Clipped edge label",clipped,{},db);const auto* clippedWidget=clippedReport.findChild<QWidget*>("access-control-EdgeLabel");
        assert(clippedWidget&&clippedWidget->x()==-1);const auto clippedPdf=output.filePath("clipped.pdf");assert(clippedReport.exportReportPdf(clippedPdf)&&clippedReport.close());
        auto outside=edge;outside.replace("Top =900","Top =901");AccessFormPreview invalid("Outside edge",outside,{},db);
        const auto invalidPdf=output.filePath("invalid.pdf");assert(!invalid.exportReportPdf(invalidPdf)&&!QFileInfo::exists(invalidPdf)&&invalid.close());
        auto pagebreak=edge;pagebreak.replace("Begin Line\n", "Begin PageBreak\nName =\"HardBreak\"\nTop =900\nEnd\nBegin Line\n");
        AccessFormPreview limited("Page break not implemented",pagebreak,{},db);
        assert(!limited.exportReportPdf(invalidPdf)&&limited.property("la_report_output_error").toString().contains("ReportPageBreak")&&limited.close());
    }
    {
        // Independent, tiny synthetic classic EMF raster: four distinct
        // colors with bottom-up 24-bit rows and two bytes of row padding.
        QByteArray emf(108,'\0');
        const auto put=[](QByteArray& data,int at,quint32 value){qToLittleEndian(value,reinterpret_cast<uchar*>(data.data()+at));};
        put(emf,0,1);put(emf,4,108);put(emf,16,1);put(emf,20,1);put(emf,40,0x464d4520);put(emf,44,0x10000);put(emf,52,8);
        const auto append=[&](quint32 type,std::initializer_list<quint32> values){QByteArray rec(8+4*values.size(),'\0');put(rec,0,type);put(rec,4,rec.size());int pos=8;for(const auto v:values){put(rec,pos,v);pos+=4;}emf+=rec;};
        append(17,{8});append(11,{2,2});append(9,{2,2});append(10,{0,0});append(21,{3});
        QByteArray transfer(136,'\0');put(transfer,0,81);put(transfer,4,136);put(transfer,16,1);put(transfer,20,1);put(transfer,40,2);put(transfer,44,2);put(transfer,48,80);put(transfer,52,40);put(transfer,56,120);put(transfer,60,16);put(transfer,68,0x00cc0020);put(transfer,72,2);put(transfer,76,2);put(transfer,80,40);put(transfer,84,2);put(transfer,88,2);put(transfer,92,0x00180001);put(transfer,100,16);
        transfer.replace(120,16,QByteArray::fromHex("ff000000ffff00000000ff00ff000000"));emf+=transfer;
        append(14,{0,16,20});put(emf,48,emf.size());QByteArray picture(8,'\0');put(picture,0,14);picture+=emf;
        const auto sourceFor=[](const QByteArray& picture){
            QByteArray source="Begin Report\nWidth =3000\nRecordSource =\"ranked\"\nBegin Section\nHeight =1500\nBegin Image\nName =\"RasterFixture\"\nWidth =1500\nHeight =1500\nSizeMode =1\nPictureData = Begin\n";
            for(int at=0;at<picture.size();at+=32)source+="0x"+picture.mid(at,32).toHex()+",\n";
            return source+"End\nEnd\nEnd\nEnd\n";
        };
        const auto imageSource=sourceFor(picture);const auto layout=linaccess::parseAccessFormLayout(QString::fromUtf8(imageSource));assert(layout.controls.size()==1&&layout.controls.front().embeddedPicture==picture);
        const auto raster=linaccess::decodeNativeReportEmbeddedRaster(layout.controls.front());assert(raster.size()==QSize(2,2));
        assert(raster.pixelColor(0,0)==QColor(Qt::red)&&raster.pixelColor(1,0)==QColor(Qt::green)&&raster.pixelColor(0,1)==QColor(Qt::blue)&&raster.pixelColor(1,1)==QColor(Qt::yellow));
        AccessFormPreview imageReport("Synthetic embedded raster",imageSource,{},db);auto* image=imageReport.findChild<QWidget*>("access-control-RasterFixture");assert(image&&image->property("la_report_raster_size").toSize()==QSize(2,2));
        QTemporaryDir output;assert(output.isValid());const auto pdf=output.filePath("image.pdf");assert(imageReport.exportReportPdf(pdf)&&QFileInfo(pdf).size()>0&&imageReport.close());
        if(const auto rasterTool=QStandardPaths::findExecutable("pdftoppm");!rasterTool.isEmpty()){
            QProcess reader;const auto prefix=output.filePath("image-raster");reader.start(rasterTool,{"-r","96","-png",pdf,prefix});assert(reader.waitForFinished(20000)&&reader.exitCode()==0);QImage page(prefix+"-1.png");assert(!page.isNull());
            std::array<int,4> count{};for(int y=0;y<page.height();++y)for(int x=0;x<page.width();++x){const auto c=page.pixelColor(x,y);if(c==QColor(Qt::red))++count[0];if(c==QColor(Qt::green))++count[1];if(c==QColor(Qt::blue))++count[2];if(c==QColor(Qt::yellow))++count[3];}for(const auto n:count)assert(n>25);
        }
        auto corrupted=picture;put(corrupted,8+108,70);auto broken=layout.controls.front();broken.embeddedPicture=corrupted;assert(linaccess::decodeNativeReportEmbeddedRaster(broken).isNull());broken.embeddedPicture=picture.chopped(1);assert(linaccess::decodeNativeReportEmbeddedRaster(broken).isNull());broken=layout.controls.front();broken.pictureType=1;assert(linaccess::decodeNativeReportEmbeddedRaster(broken).isNull());
        AccessFormPreview invalid("Invalid embedded raster",sourceFor(corrupted),{},db);const auto invalidPdf=output.filePath("invalid.pdf");assert(!invalid.exportReportPdf(invalidPdf)&&!QFileInfo::exists(invalidPdf)&&invalid.close());
    }
    {
        assert(query.exec("CREATE TABLE native_print_lookup(id INTEGER,label TEXT)"));
        assert(query.exec("INSERT INTO native_print_lookup VALUES(800123,'CAPTION_ALPHA'),(0,'CAPTION_ZERO')"));
        assert(query.exec("CREATE TABLE native_print_lookup_rows(seq INTEGER,key_id INTEGER,row_tag TEXT)"));
        assert(query.exec("INSERT INTO native_print_lookup_rows VALUES(1,800123,'ROW_ALPHA'),(2,0,'ROW_ZERO'),(3,NULL,'ROW_NULL')"));query.finish();
        const QByteArray lookupSource=R"REPORT(Begin Report
Width =6000
RecordSource ="SELECT key_id,row_tag FROM native_print_lookup_rows ORDER BY seq"
Begin Section
Height =600
Begin ComboBox
Name ="LookupKey"
ControlSource ="key_id"
RowSourceType ="Table/Query"
RowSource ="SELECT [native_print_lookup].[id], [native_print_lookup].[label] FROM [native_print_lookup] ORDER BY [native_print_lookup].[id];"
BoundColumn =1
ColumnCount =2
ColumnWidths ="0;1440"
Width =4200
Height =300
End
Begin TextBox
Name ="RowTag"
ControlSource ="row_tag"
Left =4300
Width =1500
Height =300
End
End
End
)REPORT";
        const auto parsed=linaccess::parseAccessFormLayout(QString::fromUtf8(lookupSource));assert(parsed.controls.size()==2);
        const auto lookup=linaccess::nativeReportComboLookup(db,parsed.controls[0],{"key_id"},{"INTEGER"},{{800123},{0},{QVariant{}}});assert(lookup.caption(800123).text=="CAPTION_ALPHA"&&lookup.caption(0).text=="CAPTION_ZERO"&&lookup.caption(QVariant{}).text.isEmpty());
        auto tableControl=parsed.controls[0];tableControl.rowSource="native_print_lookup";assert(linaccess::nativeReportComboLookup(db,tableControl,{"key_id"},{"INTEGER"},{{800123}}).caption(800123).text=="CAPTION_ALPHA");
        auto omitted=parsed.controls[0];omitted.columnWidths="0;";assert(linaccess::nativeReportComboLookup(db,omitted,{"key_id"},{"INTEGER"},{{800123}}).caption(800123).text=="CAPTION_ALPHA");
        auto dbObject=linaccess::makeDaoDatabase(db);
        dbObject->member("CreateQueryDef",{linaccess::VbaValue::string("NativePrintLookupQuery"),linaccess::VbaValue::string("SELECT id,label FROM native_print_lookup ORDER BY id")});
        tableControl.rowSource="NativePrintLookupQuery";assert(linaccess::nativeReportComboLookup(db,tableControl,{"key_id"},{"INTEGER"},{{800123}}).caption(800123).text=="CAPTION_ALPHA");
        AccessFormPreview lookupReport("Read-only report lookup",lookupSource,{},db);
        const auto owner=makePreviewFormObject(lookupReport);assert(owner->objectMember("LookupKey",{}).object->member("Value",{}).asNumber()==800123);
        QTemporaryDir output;assert(output.isValid());const auto pdf=output.filePath("lookup.pdf");assert(lookupReport.exportReportPdf(pdf));
        assert(owner->objectMember("LookupKey",{}).object->member("Value",{}).asNumber()==800123&&!lookupReport.hasUnsavedChanges());
        if(const auto reader=QStandardPaths::findExecutable("pdftotext");!reader.isEmpty()){
            QProcess read;read.start(reader,{"-layout",pdf,"-"});assert(read.waitForFinished(10000)&&read.exitCode()==0);const auto text=QString::fromUtf8(read.readAllStandardOutput());
            assert(text.count("CAPTION_ALPHA")==1&&text.count("CAPTION_ZERO")==1&&!text.contains("800123")&&text.contains("ROW_ALPHA")&&text.contains("ROW_ZERO")&&text.contains("ROW_NULL"));
        }
        QFile saved(pdf);assert(saved.open(QIODevice::ReadOnly));const auto before=saved.readAll();saved.close();
        const auto unchanged=[&]{assert(!lookupReport.exportReportPdf(pdf)&&saved.open(QIODevice::ReadOnly)&&saved.readAll()==before);saved.close();};
        assert(query.exec("INSERT INTO native_print_lookup VALUES(800123,'AMBIGUOUS')"));query.finish();unchanged();
        assert(query.exec("DELETE FROM native_print_lookup WHERE label='AMBIGUOUS'"));query.finish();assert(query.exec("DELETE FROM native_print_lookup WHERE id=800123"));query.finish();unchanged();
        assert(query.exec("INSERT INTO native_print_lookup VALUES(800123,'CAPTION_ALPHA')"));query.finish();assert(lookupReport.close());
        for(const auto& change:std::vector<std::pair<QByteArray,QByteArray>>{{"ColumnWidths =\"0;1440\"","ColumnWidths =\"0;0\""},{"ColumnWidths =\"0;1440\"","ColumnWidths =\"1;1440\""},{"BoundColumn =1","BoundColumn =0"},{"[native_print_lookup]","[native_print_lookup_absent]"},{"SELECT [native_print_lookup].[id]","SELECT [native_print_lookup].[id]+0"}}){
            auto invalidSource=lookupSource;invalidSource.replace(change.first,change.second);AccessFormPreview invalid("Refused report lookup",invalidSource,{},db);const auto target=output.filePath("invalid.pdf");assert(!invalid.exportReportPdf(target)&&!QFileInfo::exists(target)&&invalid.close());
        }
        auto mismatch=parsed.controls[0];bool rejected=false;try{(void)linaccess::nativeReportComboLookup(db,mismatch,{"key_id"},{"INTEGER"},{{QString("800123")}});}catch(const linaccess::VbaRuntimeError& error){rejected=error.number==3251;}assert(rejected);
        assert(query.exec("CREATE TABLE native_print_text_lookup(id TEXT,label TEXT)"));assert(query.exec("INSERT INTO native_print_text_lookup VALUES('ABC','FIRST'),('abc','SECOND')"));query.finish();mismatch.rowSource="native_print_text_lookup";rejected=false;try{(void)linaccess::nativeReportComboLookup(db,mismatch,{"key_id"},{"TEXT"},{{QString("ABC")}});}catch(const linaccess::VbaRuntimeError& error){rejected=error.number==3251;}assert(rejected);
    }
    const QByteArray source = R"REPORT(Begin Report
Caption ="Report title"
RecordSource ="ranked"
OnOpen ="[Event Procedure]"
OnClose ="[Event Procedure]"
OnNoData ="[Event Procedure]"
Begin Section
Height =1500
Begin TextBox
Name ="Name"
ControlSource ="name"
End
Begin TextBox
Name ="Info"
Top =400
End
End
End
)REPORT";
    const QByteArray code = R"VBA(
Private retainedReport As Report
Sub Report_Open(Cancel As Integer)
Dim typedReport As Access.Report
Set typedReport=Me
Set retainedReport=typedReport
If Not TypeOf Me Is Access.Report Then Err.Raise 5
If TypeOf Me Is Access.Form Then Err.Raise 5
If Not TypeOf Reports Is Access.Reports Then Err.Raise 5
CurrentDb.Execute "INSERT INTO events(name) VALUES('open')"
Me!Info = CStr(Reports.Count) & ":" & CStr(Forms.Count)
End Sub
Sub Report_NoData(Cancel As Integer)
CurrentDb.Execute "INSERT INTO events(name) VALUES('nodata')"
Cancel = 0
End Sub
Sub Report_Close()
CurrentDb.Execute "INSERT INTO events(name) VALUES('close')"
End Sub
)VBA";
    const auto trace = [&] {
        QStringList rows;
        assert(query.exec("SELECT name FROM events ORDER BY id"));
        while (query.next()) rows.append(query.value(0).toString());
        query.finish(); return rows;
    };
    const auto clear = [&] { assert(query.exec("DELETE FROM events")); query.finish(); };
    // Real detail Print event: Cancel suppresses drawing, not the
    // reserved section height. Repeated PDF output uses the same rows.
    {
        assert(query.exec("CREATE TABLE native_print_rows(id INTEGER PRIMARY KEY,name TEXT)"));
        assert(query.exec("INSERT INTO native_print_rows VALUES(1,'PRINT_KEEP_FIRST'),(2,'PRINT_SKIP'),(3,'PRINT_KEEP_LAST')"));query.finish();
        const QByteArray layout=R"REPORT(Begin Report
RecordSource ="SELECT id,name FROM native_print_rows ORDER BY id"
Width =5000
Begin Section
Name ="SalesDetail"
Height =900
OnPrint ="[Event Procedure]"
Begin TextBox
Name ="PrintName"
ControlSource ="name"
Width =4900
Height =300
End
End
End
)REPORT";
        const QByteArray code=R"VBA(Option Explicit
Private Sub SalesDetail_Print(Cancel As Integer, PrintCount As Integer)
If PrintCount = 1 And Me!PrintName = "PRINT_SKIP" Then Cancel = True
End Sub
)VBA";
        QTemporaryDir output;assert(output.isValid());const auto target=output.filePath("detail-print.pdf"),baseline=output.filePath("detail-baseline.pdf");
        auto noEvent=layout;noEvent.replace("OnPrint =\"[Event Procedure]\"","OnPrint =\"\"");
        AccessFormPreview normal("Print baseline",noEvent,{},db);assert(normal.hasDataSource()&&normal.exportReportPdf(baseline));
        AccessFormPreview report("Print callback",layout,code,db);assert(report.hasDataSource());
        auto* current=report.findChild<QLineEdit*>("access-control-PrintName");assert(current&&current->text()=="PRINT_KEEP_FIRST");
        const auto generated=report.exportReportPdf(target);if(!generated)std::cerr<<"Detail Print error: "<<report.property("la_report_output_error").toString().toStdString()<<"\n";assert(generated&&current->text()=="PRINT_KEEP_FIRST");
        const auto textTool=QStandardPaths::findExecutable("pdftotext");
        const auto textOf=[&](const QString& path,const char* mode){QProcess reader;reader.start(textTool,{mode,path,"-"});assert(reader.waitForFinished(10000)&&reader.exitCode()==0);return QString::fromUtf8(reader.readAllStandardOutput());};
        if(!textTool.isEmpty()){
            const auto text=textOf(target,"-layout");assert(text.contains("PRINT_KEEP_FIRST")&&!text.contains("PRINT_SKIP")&&text.contains("PRINT_KEEP_LAST"));
            const auto yOf=[](const QString& text,const QString& word){const QRegularExpression pattern("<word[^>]*yMin=\"([^\"]+)\"[^>]*>"+word+"</word>");const auto match=pattern.match(text);assert(match.hasMatch());return match.captured(1).toDouble();};
            const auto original=textOf(baseline,"-bbox"),actual=textOf(target,"-bbox");
            assert(std::abs(yOf(original,"PRINT_KEEP_FIRST")-yOf(actual,"PRINT_KEEP_FIRST"))<0.01);
            assert(std::abs(yOf(original,"PRINT_KEEP_LAST")-yOf(actual,"PRINT_KEEP_LAST"))<0.01);
        }
        assert(report.exportReportPdf(output.filePath("detail-repeat.pdf"))&&current->text()=="PRINT_KEEP_FIRST");
        assert(query.exec("SELECT count(*) FROM native_print_rows")&&query.next()&&query.value(0).toInt()==3);query.finish();
        QFile existing(target);assert(existing.open(QIODevice::ReadOnly));const auto previous=existing.readAll();existing.close();
        const auto refused=[&](const QByteArray& badLayout,const QByteArray& badCode){
            AccessFormPreview bad("Unsupported print callback",badLayout,badCode,db);
            assert(bad.hasDataSource()&&!bad.exportReportPdf(target));assert(existing.open(QIODevice::ReadOnly)&&existing.readAll()==previous);existing.close();assert(bad.close());
        };
        auto macro=layout;macro.replace("[Event Procedure]","NotAnEventProcedure");refused(macro,code);
        auto format=layout;format.replace("OnPrint =\"[Event Procedure]\"","OnPrint =\"[Event Procedure]\"\nOnFormat =\"[Event Procedure]\"");refused(format,code);
        auto retreat=layout;retreat.replace("OnPrint =\"[Event Procedure]\"","OnPrint =\"[Event Procedure]\"\nOnRetreat =\"[Event Procedure]\"");refused(retreat,code);
        auto split=layout;split.replace("Height =900","Height =20000");
        auto splitStyle=code;splitStyle.replace("If PrintCount = 1", "Me!PrintName.FontSize = 9\nIf PrintCount = 1");
        refused(split,splitStyle); // Appearance across continuation slices is still unproven.
        auto splitDup=split;splitDup.replace("Name =\"PrintName\"","Name =\"PrintName\"\nHideDuplicates =-1");refused(splitDup,code);
        auto badCode=code;badCode.replace("If PrintCount = 1 And Me!PrintName = \"PRINT_SKIP\" Then Cancel = True","DoCmd.RunSQL \"DELETE FROM native_print_rows\"");refused(layout,badCode);
        assert(query.exec("SELECT count(*) FROM native_print_rows")&&query.next()&&query.value(0).toInt()==3);query.finish();
        assert(report.close()&&normal.close());

        // The real record crosses a physical page boundary. PrintCount
        // advances per section slice and resets for the next source record.
        assert(query.exec("CREATE TABLE native_split_print(id INTEGER PRIMARY KEY, top_marker TEXT, bottom_marker TEXT)"));
        assert(query.exec("INSERT INTO native_split_print VALUES(1,'SPLIT_TOP_ONE','SPLIT_BOTTOM_ONE'),(2,'SPLIT_TOP_TWO','SPLIT_BOTTOM_TWO')"));query.finish();
        const auto splitLayout=QByteArray(R"REPORT(Begin Report
RecordSource ="SELECT id,top_marker,bottom_marker FROM native_split_print ORDER BY id"
Width =5000
Begin Section
Name ="SalesDetail"
Height =20000
OnPrint ="[Event Procedure]"
Begin TextBox
Name ="SplitTop"
ControlSource ="top_marker"
Width =4900
Height =300
End
Begin TextBox
Name ="SplitBottom"
ControlSource ="bottom_marker"
Top =19200
Width =4900
Height =300
End
End
End
)REPORT");
        const auto splitCallback=QByteArray(R"VBA(Option Explicit
Private Sub SalesDetail_Print(Cancel As Integer, PrintCount As Integer)
If PrintCount = 2 Then Cancel = True
End Sub
)VBA");
        auto splitBaseline=splitLayout;splitBaseline.replace("OnPrint =\"[Event Procedure]\"","OnPrint =\"\"");
        AccessFormPreview splitNormal("Split source baseline",splitBaseline,{},db);
        AccessFormPreview splitEvents("Split PrintCount callback",splitLayout,splitCallback,db);
        const auto splitBasePdf=output.filePath("split-base.pdf"),splitPdf=output.filePath("split-callback.pdf");
        assert(splitNormal.exportReportPdf(splitBasePdf));
        const auto splitGenerated=splitEvents.exportReportPdf(splitPdf);
        if(!splitGenerated)std::cerr<<"Split PrintCount error: "<<splitEvents.property("la_report_output_error").toString().toStdString()<<"\n";
        assert(splitGenerated);
        auto* topMarker=splitEvents.findChild<QLineEdit*>("access-control-SplitTop");
        assert(topMarker&&topMarker->text()=="SPLIT_TOP_ONE");
        if(!textTool.isEmpty()){
            const auto normalPages=textOf(splitBasePdf,"-layout").split(QChar('\f')),changedPages=textOf(splitPdf,"-layout").split(QChar('\f'));
            assert(normalPages.size()==4&&changedPages.size()==normalPages.size());
            assert(normalPages[0].contains("SPLIT_TOP_ONE")&&normalPages[1].contains("SPLIT_BOTTOM_ONE")&&normalPages[1].contains("SPLIT_TOP_TWO")&&normalPages[2].contains("SPLIT_BOTTOM_TWO"));
            assert(changedPages[0].contains("SPLIT_TOP_ONE")&&changedPages[1].contains("SPLIT_TOP_TWO")&&!changedPages.join("").contains("SPLIT_BOTTOM"));
            const auto baselineBox=textOf(splitBasePdf,"-bbox"),actualBox=textOf(splitPdf,"-bbox");
            const auto yOf=[](const QString& text,const QString& word){const QRegularExpression pattern("<word[^>]*yMin=\"([^\"]+)\"[^>]*>"+word+"</word>");const auto match=pattern.match(text);assert(match.hasMatch());return match.captured(1).toDouble();};
            for(const auto* word:{"SPLIT_TOP_ONE","SPLIT_TOP_TWO"})assert(std::abs(yOf(baselineBox,word)-yOf(actualBox,word))<0.01);
        }
        assert(splitEvents.exportReportPdf(output.filePath("split-repeat.pdf"))&&topMarker->text()=="SPLIT_TOP_ONE");
        QFile splitProtected(splitPdf);assert(splitProtected.open(QIODevice::ReadOnly));const auto splitBytes=splitProtected.readAll();splitProtected.close();
        splitEvents.show();QApplication::setActiveWindow(&splitEvents);QApplication::processEvents();
        bool rangeRejected=false;
        QTimer::singleShot(0,&splitEvents,[&]{
            auto* dialog=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->testOption(QAbstractPrintDialog::PrintPageRange));
            auto* printer=dialog->printer();printer->setOutputFormat(QPrinter::PdfFormat);printer->setOutputFileName(splitPdf);
            printer->setFromTo(2,2);printer->setPrintRange(QPrinter::PageRange);
            QTimer::singleShot(0,&splitEvents,[&]{auto* warning=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(warning&&warning->text().contains("PrintCount"));rangeRejected=true;warning->accept();});
            dialog->QDialog::done(QDialog::Accepted);
        });
        auto* printAction=splitEvents.findChild<QAction*>("access-report-print");assert(printAction);printAction->trigger();
        assert(rangeRejected&&splitProtected.open(QIODevice::ReadOnly)&&splitProtected.readAll()==splitBytes);splitProtected.close();
        const auto copiesPdf=output.filePath("split-copies.pdf");
        QApplication::setActiveWindow(&splitEvents);QApplication::processEvents();
        QTimer::singleShot(0,&splitEvents,[&]{
            auto* dialog=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget());assert(dialog);
            auto* printer=dialog->printer();printer->setOutputFormat(QPrinter::PdfFormat);printer->setOutputFileName(copiesPdf);
            printer->setPrintRange(QPrinter::AllPages);printer->setCopyCount(2);printer->setCollateCopies(true);
            dialog->QDialog::done(QDialog::Accepted);
        });
        printAction->trigger();assert(QFileInfo::exists(copiesPdf));
        if(!textTool.isEmpty()){
            const auto copies=textOf(copiesPdf,"-layout");assert(copies.split(QChar('\f')).size()==7&&copies.count("SPLIT_TOP_ONE")==2&&copies.count("SPLIT_TOP_TWO")==2&&!copies.contains("SPLIT_BOTTOM"));
        }
        assert(query.exec("SELECT count(*) FROM native_split_print")&&query.next()&&query.value(0).toInt()==2);query.finish();
        // Whole-page graphics are compiled from the original documented
        // parameterless Page callback. The final split band is cancelled,
        // but the existing third source page still gets exactly one border.
        auto pageLayout=splitLayout;pageLayout.replace("Begin Report\n","Begin Report\nOnPage =\"[Event Procedure]\"\nScaleMode =1\n");
        const auto pageCallback=QByteArray(R"VBA(Private Sub Report_Page()
Me.Line(0, 0)-(Me.ScaleWidth, Me.ScaleHeight), , B
End Sub
)VBA");
        const auto pageCode=splitCallback+pageCallback;
        const auto parsedPage=linaccess::parseAccessFormLayout(QString::fromUtf8(pageLayout));assert(parsedPage.reportPageBinding=="[Event Procedure]"&&parsedPage.reportPrintLimitations.isEmpty()&&!parsedPage.reportPageGraphicsCustomized);
        AccessFormPreview framed("Page graphics",pageLayout,pageCode,db);
        const auto framedPdf=output.filePath("framed.pdf");
        const bool pageGenerated=framed.exportReportPdf(framedPdf);
        if(!pageGenerated)std::cerr<<"Page event: "<<framed.property("la_report_output_error").toString().toStdString()<<"\n";
        assert(pageGenerated);
        if(!textTool.isEmpty())assert(textOf(framedPdf,"-layout")==textOf(splitPdf,"-layout"));
        const auto rasterTool=QStandardPaths::findExecutable("pdftoppm");
        const auto rasterize=[&](const QString& file,const QString& prefix,int count){
            QProcess raster;raster.start(rasterTool,{"-r","96","-png",file,prefix});assert(raster.waitForFinished(20000)&&raster.exitCode()==0);
            QVector<QImage> images;for(int page=1;page<=count;++page){QImage image(prefix+"-"+QString::number(page)+".png");assert(!image.isNull());images.append(image.convertToFormat(QImage::Format_RGB32));}
            assert(!QFileInfo::exists(prefix+"-"+QString::number(count+1)+".png"));return images;
        };
        QVector<QImage> framedPages;
        if(!rasterTool.isEmpty()){
            const auto plain=rasterize(splitPdf,output.filePath("plain-raster"),3);
            framedPages=rasterize(framedPdf,output.filePath("frame-raster"),3);
            QRect common;
            for(int index=0;index<plain.size();++index){
                const auto& original=plain[index];const auto& framedPage=framedPages[index];
                assert(original.size()==framedPage.size());
                QVector<int> rows(original.height()),columns(original.width());
                QRect bounds;
                for(int y=0;y<original.height();++y)for(int x=0;x<original.width();++x)
                    if(qGray(original.pixel(x,y))>220&&qGray(framedPage.pixel(x,y))<100){++rows[y];++columns[x];bounds=bounds.united(QRect(x,y,1,1));}
                // The four visible edges span the printable interior; the
                // original content is unchanged, and the interior isn't filled.
                if(bounds.width()<=original.width()*0.8||bounds.height()<=original.height()*0.8)
                    std::cerr<<"Page border bounds "<<bounds.x()<<","<<bounds.y()<<" "<<bounds.width()<<"x"<<bounds.height()<<" of "<<original.width()<<"x"<<original.height()<<"\n";
                assert(bounds.width()>original.width()*0.8&&bounds.height()>original.height()*0.8&&bounds.left()>0&&bounds.top()>0&&bounds.right()<original.width()-1&&bounds.bottom()<original.height()-1);
                int horizontal=0,vertical=0;for(int y=0;y<rows.size();++y)if(rows[y]>bounds.width()*0.8)++horizontal;
                for(int x=0;x<columns.size();++x)if(columns[x]>bounds.height()*0.8)++vertical;
                if(horizontal<2||horizontal>4||vertical<2||vertical>4)std::cerr<<"Page border count index="<<index<<" horizontal="<<horizontal<<" vertical="<<vertical<<" width="<<bounds.width()<<" height="<<bounds.height()<<"\n";
                assert(horizontal>=2&&horizontal<=4&&vertical>=2&&vertical<=4);
                if(index==0)common=bounds;else assert(bounds==common);
                assert(qGray(framedPage.pixel(bounds.center()))==qGray(original.pixel(bounds.center())));
            }
        }
        framed.show();QApplication::setActiveWindow(&framed);QApplication::processEvents();
        const auto reversedPdf=output.filePath("framed-copies.pdf");
        QTimer::singleShot(0,&framed,[&]{
            auto* dialog=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget());assert(dialog);
            auto* printer=dialog->printer();printer->setOutputFormat(QPrinter::PdfFormat);printer->setOutputFileName(reversedPdf);
            printer->setPrintRange(QPrinter::AllPages);printer->setCopyCount(2);printer->setCollateCopies(true);printer->setPageOrder(QPrinter::LastPageFirst);
            dialog->QDialog::done(QDialog::Accepted);
        });
        auto* framePrint=framed.findChild<QAction*>("access-report-print");assert(framePrint);framePrint->trigger();assert(QFileInfo::exists(reversedPdf));
        if(!textTool.isEmpty()){
            const auto pages=textOf(reversedPdf,"-layout").split(QChar('\f'));assert(pages.size()==7&&pages[0].trimmed().isEmpty()&&pages[1].contains("SPLIT_TOP_TWO")&&pages[2].contains("SPLIT_TOP_ONE")&&pages[3].trimmed().isEmpty());
        }
        if(!rasterTool.isEmpty()){const auto copies=rasterize(reversedPdf,output.filePath("reversed-raster"),6);for(int i=0;i<copies.size();++i)assert(copies[i]==framedPages[2-i%3]);}
        QFile frameProtected(framedPdf);assert(frameProtected.open(QIODevice::ReadOnly));const auto frameBytes=frameProtected.readAll();frameProtected.close();
        const auto refusedPage=[&](const QByteArray& badLayout,const QByteArray& badCode){
            AccessFormPreview bad("Unsupported Page",badLayout,badCode,db);assert(!bad.exportReportPdf(framedPdf));assert(frameProtected.open(QIODevice::ReadOnly)&&frameProtected.readAll()==frameBytes);frameProtected.close();assert(bad.close());
        };
        auto filled=pageCode;filled.replace(", , B",", , BF");refusedPage(pageLayout,filled);
        auto actionCode=pageCode;actionCode.replace("Me.Line","CurrentDb.Execute \"DELETE FROM native_split_print\"\nMe.Line");refusedPage(pageLayout,actionCode);
        auto custom=pageLayout;custom.replace("ScaleMode =1","ScaleMode =3");refusedPage(custom,pageCode);
        auto pageMacro=pageLayout;pageMacro.replace("OnPage =\"[Event Procedure]\"","OnPage =\"MacroBorder\"");refusedPage(pageMacro,pageCode);
        refusedPage(pageLayout,splitCallback);
        auto duplicate=pageLayout;duplicate.replace("ScaleMode =1","ScaleMode =1\nOnPage =\"[Event Procedure]\"");refusedPage(duplicate,pageCode);
        assert(query.exec("SELECT count(*) FROM native_split_print")&&query.next()&&query.value(0).toInt()==2);query.finish();
        auto pageOnlyLayout=splitBaseline;pageOnlyLayout.replace("Begin Report\n","Begin Report\nOnPage =\"[Event Procedure]\"\n");
        AccessFormPreview pageOnly("Page only",pageOnlyLayout,pageCallback,db);
        const auto pageOnlyPdf=output.filePath("page-only.pdf");assert(pageOnly.exportReportPdf(pageOnlyPdf));
        if(!textTool.isEmpty())assert(textOf(pageOnlyPdf,"-layout")==textOf(splitBasePdf,"-layout"));
        assert(pageOnly.close());
        // Multiple genuine absolute Line calls with a documented RGB color,
        // Access's packed numeric color order, an inset border and a solid
        // rectangle. Sample the blank cancelled page independent of text.
        const QByteArray graphicsCode=splitCallback+QByteArray(R"VBA(Private Sub Report_Page()
Me.Line(150,150)-(Me.ScaleWidth - 150,Me.ScaleHeight - 150), RGB(255,0,0), B
Me.Line(300,300)-(1800,300), 65280
Me.Line(300,450)-(300,1950), 16711680
Me.Line(600,600)-(1200,1200), RGB(16,32,64), BF
Me.Line(2250,600)-(3300,1650), RGB(128,0,128)
Me.PSet(3600,900), RGB(255,128,0)
Me.Circle(4350,1200), 450, RGB(0,128,128)
Me.PSet(4800,1800), RGB(255,0,255)
Me.Line -Step(600,0), RGB(0,128,255)
Me.Line Step(0,150)-Step(-300,450), RGB(0,128,255)
Me.PSet Step(300,0), RGB(128,0,255)
Me.Circle Step(600,300), 300, RGB(64,128,0)
Me.ScaleMode = 3
Me.PSet Step(50,0), RGB(255,64,0)
Me.Line -Step(30,0), RGB(160,0,80)
Me.ScaleMode = 2
Me.PSet Step(15,0), RGB(12,120,255)
Me.ScaleMode = 5
Me.PSet(1.5,2.5), 16711680
Me.ScaleMode = 6
Me.PSet(50.8,50.8), RGB(255,0,0)
Me.ScaleMode = 7
Me.PSet(7.62,5.08), RGB(0,255,0)
Me.ScaleMode = 4
Me.Line(60,12)-(65,12), RGB(128,0,128)
Me.PSet(65,13), RGB(0,0,255)
Me.ScaleMode = 1
Me.Circle Step(300,0), 150, RGB(0,128,128)
Me.Circle(6000,4500), 450, RGB(128,0,0), 0, 1.570796327
Me.Circle(7500,4500), 450, RGB(0,128,64), -0.00000001, -1.570796327
End Sub
)VBA");
        auto graphicsLayout=pageLayout;graphicsLayout.replace("ScaleMode =1","ScaleMode =1\nDrawWidth =1\nDrawStyle =0\nFillStyle =1\nForeColor =0");
        AccessFormPreview graphics("Page drawing",graphicsLayout,graphicsCode,db);
        const auto graphicsPdf=output.filePath("graphics.pdf");
        if(!graphics.exportReportPdf(graphicsPdf)){std::cerr<<"Page graphics: "<<graphics.property("la_report_output_error").toString().toStdString()<<"\n";assert(false);}
        if(!textTool.isEmpty())assert(textOf(graphicsPdf,"-layout")==textOf(splitPdf,"-layout"));
        if(!rasterTool.isEmpty()){
            const auto graphicsPages=rasterize(graphicsPdf,output.filePath("graphics-raster"),3);
            // The identical source page interior was verified by the full-page
            // border. Find its actual origin, then check exact twip geometry.
            const auto& baseFrame=framedPages[2];int originX=baseFrame.width(),originY=baseFrame.height();
            for(int y=0;y<baseFrame.height();++y)for(int x=0;x<baseFrame.width();++x)if(qGray(baseFrame.pixel(x,y))<100){originX=qMin(originX,x);originY=qMin(originY,y);}
            assert(originX>0&&originY>0&&originX<baseFrame.width()/5&&originY<baseFrame.height()/5);
            const auto& image=graphicsPages[2];const QPoint origin(originX,originY);
            const auto closeColor=[&](QPoint at,QColor expected){
                for(int dy=-1;dy<=1;++dy)for(int dx=-1;dx<=1;++dx){const auto actual=image.pixelColor(origin+at+QPoint(dx,dy));if(std::abs(actual.red()-expected.red())<25&&std::abs(actual.green()-expected.green())<25&&std::abs(actual.blue()-expected.blue())<25)return true;}
                return false;
            };
            assert(closeColor(QPoint(100,10),Qt::red)&&closeColor(QPoint(10,200),Qt::red));
            assert(closeColor(QPoint(70,20),Qt::green)&&closeColor(QPoint(20,65),Qt::blue));
            assert(closeColor(QPoint(50,50),QColor(16,32,64))&&closeColor(QPoint(65,65),QColor(16,32,64)));
            assert(closeColor(QPoint(30,40),Qt::white)&&closeColor(QPoint(90,90),Qt::white)&&closeColor(QPoint(150,180),Qt::white));
            assert(closeColor(QPoint(185,75),QColor(128,0,128))&&closeColor(QPoint(205,95),QColor(128,0,128)));
            assert(closeColor(QPoint(240,60),QColor(255,128,0)));
            assert(closeColor(QPoint(320,80),QColor(0,128,128))&&closeColor(QPoint(290,50),QColor(0,128,128)));
            assert(closeColor(QPoint(290,80),Qt::white)&&closeColor(QPoint(185,85),Qt::white)&&closeColor(QPoint(245,60),Qt::white));
            assert(closeColor(QPoint(340,120),QColor(0,128,255))&&closeColor(QPoint(350,145),QColor(0,128,255)));
            assert(closeColor(QPoint(360,160),QColor(128,0,255)));
            assert(closeColor(QPoint(420,180),QColor(64,128,0))&&closeColor(QPoint(400,160),QColor(64,128,0)));
            assert(closeColor(QPoint(400,180),Qt::white)&&closeColor(QPoint(350,135),Qt::white));
            assert(closeColor(QPoint(465,180),QColor(160,0,80))&&closeColor(QPoint(500,180),QColor(12,120,255)));
            assert(closeColor(QPoint(144,240),Qt::blue)&&closeColor(QPoint(192,192),Qt::red)&&closeColor(QPoint(288,192),Qt::green));
            assert(closeColor(QPoint(500,192),QColor(128,0,128))&&closeColor(QPoint(520,208),Qt::blue));
            assert(closeColor(QPoint(550,208),QColor(0,128,128))&&closeColor(QPoint(540,208),Qt::white));
            // The arc samples occupy a separate empty area; do not
            // overdraw the scale/cursor witnesses checked above.
            assert(closeColor(QPoint(430,300),QColor(128,0,0))&&closeColor(QPoint(400,270),QColor(128,0,0)));
            assert(closeColor(QPoint(421,279),QColor(128,0,0))&&!closeColor(QPoint(370,300),QColor(128,0,0))&&!closeColor(QPoint(400,330),QColor(128,0,0)));
            assert(closeColor(QPoint(515,300),QColor(0,128,64))&&closeColor(QPoint(500,285),QColor(0,128,64)));
            assert(closeColor(QPoint(521,279),QColor(0,128,64))&&closeColor(QPoint(515,285),Qt::white));
            // Every source page gets the same static drawing, not only page 3.
            for(const auto& rendered:graphicsPages)assert(rendered.pixelColor(origin+QPoint(50,50))==image.pixelColor(origin+QPoint(50,50)));
        }
        auto outside=graphicsCode;outside.replace("1800,300","999999,300");refusedPage(graphicsLayout,outside);
        auto degenerate=graphicsCode;degenerate.replace("1800,300","300,300");refusedPage(graphicsLayout,degenerate);
        auto outsidePoint=graphicsCode;outsidePoint.replace("3600,900","999999,900");refusedPage(graphicsLayout,outsidePoint);
        auto outsideCircle=graphicsCode;outsideCircle.replace("4350,1200","15,15");refusedPage(graphicsLayout,outsideCircle);
        auto zeroRadius=graphicsCode;zeroRadius.replace("), 450, RGB", "), 0, RGB");refusedPage(graphicsLayout,zeroRadius);
        auto relativeFirst=graphicsCode;relativeFirst.replace("Me.Line(150,150)","Me.Line Step(150,150)");refusedPage(graphicsLayout,relativeFirst);
        auto omittedFirst=graphicsCode;omittedFirst.replace("Me.Line(150,150)","Me.Line ");refusedPage(graphicsLayout,omittedFirst);
        auto relativeOutside=graphicsCode;relativeOutside.replace("Step(300,0)","Step(-999999,0)");refusedPage(graphicsLayout,relativeOutside);
        auto relativeEdge=graphicsCode;relativeEdge.replace("Step(300,0)","Step(Me.ScaleWidth,0)");refusedPage(graphicsLayout,relativeEdge);
        auto invalidAngle=graphicsCode;invalidAngle.replace("0, 1.570796327","0, 7");refusedPage(graphicsLayout,invalidAngle);
        auto unsupportedAspect=graphicsCode;unsupportedAspect.replace("0, 1.570796327","0, 1.570796327, 2");refusedPage(graphicsLayout,unsupportedAspect);
        auto emptyArc=graphicsCode;emptyArc.replace("0, 1.570796327","0, 0");refusedPage(graphicsLayout,emptyArc);
        auto trailingArc=graphicsCode;trailingArc.replace("0, 1.570796327","0, 1.570796327,");refusedPage(graphicsLayout,trailingArc);
        auto customScale=graphicsCode;customScale.replace("Me.ScaleMode = 3","Me.ScaleMode = 0");refusedPage(graphicsLayout,customScale);
        auto invalidScale=graphicsCode;invalidScale.replace("Me.ScaleMode = 3","Me.ScaleMode = 8");refusedPage(graphicsLayout,invalidScale);
        auto characterCircle=graphicsCode;characterCircle.replace("Me.ScaleMode = 1","Me.ScaleMode = 4");refusedPage(graphicsLayout,characterCircle);
        auto invalidRgb=graphicsCode;invalidRgb.replace("RGB(255,0,0)","RGB(256,0,0)");refusedPage(graphicsLayout,invalidRgb);
        auto invalidOle=graphicsCode;invalidOle.replace("16711680","16777216");refusedPage(graphicsLayout,invalidOle);
        auto unsupportedFill=graphicsLayout;unsupportedFill.replace("FillStyle =1","FillStyle =0");refusedPage(unsupportedFill,graphicsCode);
        // Page branching sees the original source page, not the physical
        // copy ordinal. No total-Pages TextBox is needed for Page alone.
        const QByteArray conditionalCode=splitCallback+QByteArray(R"VBA(Private Sub Report_Page()
If Me.Page Mod 2 = 0 Then
Me.Line(1500,1500)-(2100,2100), RGB(0,0,255), BF
Else
Me.Line(1500,1500)-(2100,2100), RGB(255,0,0), BF
End If
If Page >= 2 Then Me.Line(2400,1500)-(3000,2100), RGB(0,255,0), BF
Me.ScaleMode = 3
Me.CurrentX = 100
Me.CurrentY = 210
If Page Mod 2 = 0 Then Me.PSet(300,210), RGB(0,0,255)
Me.Line -Step(100,0), RGB(240,0,120)
Me.PSet Step(0,20), RGB(0,120,240)
End Sub
)VBA");
        AccessFormPreview conditionalPage("Conditional page drawings",pageLayout,conditionalCode,db);
        const auto conditionalPdf=output.filePath("conditional.pdf");assert(conditionalPage.exportReportPdf(conditionalPdf));
        if(!textTool.isEmpty())assert(textOf(conditionalPdf,"-layout")==textOf(splitPdf,"-layout"));
        QVector<QImage> conditionalPages;QPoint pageOrigin;
        if(!rasterTool.isEmpty()){
            const auto& baseFrame=framedPages[2];int x0=baseFrame.width(),y0=baseFrame.height();
            for(int y=0;y<baseFrame.height();++y)for(int x=0;x<baseFrame.width();++x)if(qGray(baseFrame.pixel(x,y))<100){x0=qMin(x0,x);y0=qMin(y0,y);}
            pageOrigin=QPoint(x0,y0);conditionalPages=rasterize(conditionalPdf,output.filePath("conditional-raster"),3);
            const auto sample=[&](int page,QPoint at){return conditionalPages[page].pixelColor(pageOrigin+at);};
            assert(sample(0,QPoint(120,120))==Qt::red&&sample(1,QPoint(120,120))==Qt::blue&&sample(2,QPoint(120,120))==Qt::red);
            assert(sample(0,QPoint(180,120))==Qt::white&&sample(1,QPoint(180,120))==Qt::green&&sample(2,QPoint(180,120))==Qt::green);
            const auto closeColor=[&](int page,QPoint at,QColor expected){
                for(int dy=-1;dy<=1;++dy)for(int dx=-1;dx<=1;++dx){const auto actual=sample(page,at+QPoint(dx,dy));if(std::abs(actual.red()-expected.red())<25&&std::abs(actual.green()-expected.green())<25&&std::abs(actual.blue()-expected.blue())<25)return true;}
                return false;
            };
            for(int i=0;i<conditionalPages.size();++i){
                const bool even=(i+1)%2==0;const int base=even?300:100,opposite=even?100:300;
                assert(closeColor(i,QPoint(base+50,210),QColor(240,0,120)));
                assert(!closeColor(i,QPoint(opposite+50,210),QColor(240,0,120)));
                assert(closeColor(i,QPoint(base+100,230),QColor(0,120,240)));
                assert(!closeColor(i,QPoint(opposite+100,230),QColor(0,120,240)));
            }
        }
        conditionalPage.show();QApplication::setActiveWindow(&conditionalPage);QApplication::processEvents();
        const auto conditionalCopies=output.filePath("conditional-copies.pdf");
        QTimer::singleShot(0,&conditionalPage,[&]{
            auto* dialog=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget());assert(dialog);
            auto* printer=dialog->printer();printer->setOutputFormat(QPrinter::PdfFormat);printer->setOutputFileName(conditionalCopies);
            printer->setPrintRange(QPrinter::AllPages);printer->setCopyCount(2);printer->setCollateCopies(true);printer->setPageOrder(QPrinter::LastPageFirst);
            dialog->QDialog::done(QDialog::Accepted);
        });
        conditionalPage.findChild<QAction*>("access-report-print")->trigger();assert(QFileInfo::exists(conditionalCopies));
        if(!rasterTool.isEmpty()){const auto copies=rasterize(conditionalCopies,output.filePath("conditional-copy-raster"),6);for(int i=0;i<copies.size();++i)assert(copies[i]==conditionalPages[2-i%3]);}
        const QByteArray partialCursor=splitCallback+QByteArray(R"VBA(Private Sub Report_Page()
Me.CurrentX = 1500
Me.Line -Step(1500,0), RGB(255,0,0)
End Sub
)VBA");
        refusedPage(pageLayout,partialCursor);
        auto invalidCursor=conditionalCode;invalidCursor.replace("Me.CurrentY = 210","Me.CurrentY = 999999");refusedPage(pageLayout,invalidCursor);
        // VBA total Pages requires a real Pages-using TextBox in Access
        // 2003. Exercise an actual visible PageFooter =Pages field.
        const QByteArray lastPageCode=splitCallback+QByteArray(R"VBA(Private Sub Report_Page()
If Page = Pages Then Me.Line(3300,1500)-(3900,2100), RGB(128,0,128), BF
End Sub
)VBA");
        refusedPage(pageLayout,lastPageCode);
        auto totalLayout=pageLayout;totalLayout.replace("End\nEnd\nEnd\n","End\nEnd\nBegin PageFooter\nHeight =450\nBegin TextBox\nName =\"FooterTotal\"\nControlSource =\"=Pages\"\nWidth =1200\nHeight =300\nEnd\nEnd\nEnd\n");
        const auto totalParsed=linaccess::parseAccessFormLayout(QString::fromUtf8(totalLayout));
        assert(totalParsed.sectionHeights.value("PageFooter")==450&&std::any_of(totalParsed.controls.cbegin(),totalParsed.controls.cend(),[](const auto& control){return control.name=="FooterTotal"&&control.controlSource=="=Pages";}));
        AccessFormPreview lastPage("Last page graphic",totalLayout,lastPageCode,db);
        const auto lastPagePdf=output.filePath("last-page.pdf");
        if(!lastPage.exportReportPdf(lastPagePdf)){std::cerr<<"Pages event: "<<lastPage.property("la_report_output_error").toString().toStdString()<<"\n";assert(false);}
        if(!textTool.isEmpty()){
            const auto pages=textOf(lastPagePdf,"-layout").split(QChar('\f'));assert(pages.size()==4);
            for(int i=0;i<3;++i)assert(QRegularExpression(R"((?:^|\n)\s*3\s*(?:\n|$))").match(pages[i]).hasMatch());
        }
        if(!rasterTool.isEmpty()){
            const auto pages=rasterize(lastPagePdf,output.filePath("last-page-raster"),3);
            assert(pages[0].pixelColor(pageOrigin+QPoint(240,120))==Qt::white&&pages[1].pixelColor(pageOrigin+QPoint(240,120))==Qt::white&&pages[2].pixelColor(pageOrigin+QPoint(240,120))==QColor(128,0,128));
        }
        auto badTotal=totalLayout;badTotal.replace("ControlSource =\"=Pages\"","ControlSource =\"=1\"");refusedPage(badTotal,lastPageCode);
        auto zeroMod=conditionalCode;zeroMod.replace("Mod 2","Mod 0");refusedPage(pageLayout,zeroMod);
        auto openBranch=conditionalCode;openBranch.replace("End If\n","");refusedPage(pageLayout,openBranch);
        auto badCondition=conditionalCode;badCondition.replace("Page >= 2","CurrentRecord >= 2");refusedPage(pageLayout,badCondition);
        auto invalidExecuted=conditionalCode;invalidExecuted.replace("2400,1500","999999,1500");refusedPage(pageLayout,invalidExecuted);
        assert(query.exec("SELECT count(*) FROM native_split_print")&&query.next()&&query.value(0).toInt()==2);query.finish();
        assert(lastPage.close()&&conditionalPage.close()&&graphics.close()&&framed.close());
        assert(splitEvents.close()&&splitNormal.close());

        // The group data is deliberately interleaved in the source query.
        // Header/foot events receive the actual first/last row of the sorted group.
        assert(query.exec("CREATE TABLE native_group_print(id INTEGER PRIMARY KEY, grp TEXT, row_marker TEXT, header_marker TEXT, footer_marker TEXT)"));
        assert(query.exec("INSERT INTO native_group_print VALUES(1,'B','GROUP_B_FIRST','HEADER_B_FIRST','FOOTER_B_FIRST'),(2,'A','GROUP_A_FIRST','HEADER_A_FIRST','FOOTER_A_FIRST'),(3,'B','GROUP_B_LAST','HEADER_B_LAST','FOOTER_B_LAST'),(4,'A','GROUP_A_LAST','HEADER_A_LAST','FOOTER_A_LAST')"));query.finish();
        const auto groupEventLayout=QByteArray(R"REPORT(Begin Report
RecordSource ="SELECT id,grp,row_marker,header_marker,footer_marker FROM native_group_print ORDER BY id"
Width =5000
Begin BreakLevel
ControlSource ="[grp]"
SortOrder =0
GroupHeader =-1
GroupFooter =-1
GroupOn =0
GroupInterval =1
KeepTogether =0
End
Begin BreakHeader
Name ="CustomerHeader"
BreakLevel =0
Height =900
OnPrint ="[Event Procedure]"
Begin TextBox
Name ="HeaderText"
ControlSource ="header_marker"
Width =4900
Height =300
End
End
Begin Section
Name ="CustomerDetail"
Height =900
Begin TextBox
Name ="RowText"
ControlSource ="row_marker"
Width =4900
Height =300
End
End
Begin BreakFooter
Name ="CustomerFooter"
BreakLevel =0
Height =900
OnPrint ="[Event Procedure]"
Begin TextBox
Name ="FooterText"
ControlSource ="footer_marker"
Width =4900
Height =300
End
End
End
)REPORT");
        const auto groupEventCode=QByteArray(R"VBA(Option Explicit
Private Sub CustomerHeader_Print(Cancel As Integer, PrintCount As Integer)
If PrintCount = 1 And Me!row_marker = "GROUP_A_FIRST" Then Cancel = True
End Sub
Private Sub CustomerFooter_Print(Cancel As Integer, PrintCount As Integer)
If PrintCount = 1 And Me!row_marker = "GROUP_B_LAST" Then Cancel = True
End Sub
)VBA");
        const auto groupParsed=linaccess::parseAccessFormLayout(QString::fromUtf8(groupEventLayout));
        assert(groupParsed.reportGroupPrintBindings.size()==2&&groupParsed.reportDetailPrintBinding.isEmpty());
        auto groupEventBaseline=groupEventLayout;groupEventBaseline.replace("OnPrint =\"[Event Procedure]\"","OnPrint =\"\"");
        AccessFormPreview groupNormal("Group print baseline",groupEventBaseline,{},db);
        AccessFormPreview groupEvents("Group print events",groupEventLayout,groupEventCode,db);
        const auto groupBasePath=output.filePath("group-event-baseline.pdf"),groupEventPath=output.filePath("group-event-actual.pdf");
        auto* groupCurrent=groupEvents.findChild<QLineEdit*>("access-control-RowText");
        assert(groupCurrent&&groupCurrent->text()=="GROUP_B_FIRST");
        assert(groupNormal.exportReportPdf(groupBasePath));
        const auto groupGenerated=groupEvents.exportReportPdf(groupEventPath);
        if(!groupGenerated)std::cerr<<"Group Print error: "<<groupEvents.property("la_report_output_error").toString().toStdString()<<"\n";
        assert(groupGenerated&&groupCurrent->text()=="GROUP_B_FIRST");
        if(!textTool.isEmpty()){
            const auto baselineText=textOf(groupBasePath,"-layout"),actualText=textOf(groupEventPath,"-layout");
            assert(baselineText.contains("HEADER_A_FIRST")&&baselineText.contains("FOOTER_A_LAST")&&baselineText.contains("HEADER_B_FIRST")&&baselineText.contains("FOOTER_B_LAST"));
            assert(!actualText.contains("HEADER_A_FIRST")&&actualText.contains("FOOTER_A_LAST")&&actualText.contains("HEADER_B_FIRST")&&!actualText.contains("FOOTER_B_LAST"));
            assert(actualText.indexOf("GROUP_A_FIRST")<actualText.indexOf("GROUP_A_LAST")&&actualText.indexOf("GROUP_A_LAST")<actualText.indexOf("GROUP_B_FIRST")&&actualText.indexOf("GROUP_B_FIRST")<actualText.indexOf("GROUP_B_LAST"));
            const auto baselineBox=textOf(groupBasePath,"-bbox"),actualBox=textOf(groupEventPath,"-bbox");
            const auto yOf=[](const QString& text,const QString& word){const QRegularExpression pattern("<word[^>]*yMin=\"([^\"]+)\"[^>]*>"+word+"</word>");const auto match=pattern.match(text);assert(match.hasMatch());return match.captured(1).toDouble();};
            for(const auto* word:{"GROUP_A_FIRST","GROUP_A_LAST","GROUP_B_FIRST","GROUP_B_LAST","HEADER_B_FIRST","FOOTER_A_LAST"})
                assert(std::abs(yOf(baselineBox,word)-yOf(actualBox,word))<0.01);
        }
        assert(groupEvents.exportReportPdf(output.filePath("group-event-repeat.pdf"))&&groupCurrent->text()=="GROUP_B_FIRST");
        auto missingGroup=groupEventLayout;missingGroup.replace("GroupInterval =1\n","");refused(missingGroup,groupEventCode);
        auto repeatedGroup=groupEventLayout;repeatedGroup.replace("Name =\"CustomerHeader\"","Name =\"CustomerHeader\"\nRepeatSection =-1");refused(repeatedGroup,groupEventCode);
        auto groupAppearance=groupEventCode;groupAppearance.replace("If PrintCount = 1","Me!HeaderText.FontSize = 9\nIf PrintCount = 1");refused(groupEventLayout,groupAppearance);
        auto groupAlias=groupEventCode;groupAlias.replace("Me!row_marker","Me!HeaderText");refused(groupEventLayout,groupAlias);
        auto unnamedGroup=groupEventLayout;unnamedGroup.replace("Name =\"CustomerFooter\"\n","");refused(unnamedGroup,groupEventCode);
        auto groupMacro=groupEventLayout;groupMacro.replace("[Event Procedure]","NotAnEventProcedure");refused(groupMacro,groupEventCode);
        assert(query.exec("SELECT count(*) FROM native_group_print")&&query.next()&&query.value(0).toInt()==4);query.finish();
        assert(groupEvents.close()&&groupNormal.close());

        // The three Print handlers use distinct fixed bands and the exact
        // physical field names. Formatting happens after the band fits and
        // must not leak into another group, another band, or the live preview.
        auto groupedFontLayout=groupEventLayout;
        groupedFontLayout.replace("Name =\"HeaderText\"","Name =\"header_marker\"");
        groupedFontLayout.replace("Name =\"RowText\"","Name =\"row_marker\"");
        groupedFontLayout.replace("Name =\"FooterText\"","Name =\"footer_marker\"");
        groupedFontLayout.replace("Height =900","Height =1500");
        groupedFontLayout.replace("Height =300\nEnd","Height =650\nFontName =\"DejaVu Sans\"\nFontSize =8\nEnd");
        groupedFontLayout.replace("FontSize =8\nEnd\nEnd\nBegin Section","FontSize =8\nEnd\nBegin Label\nName =\"HeaderStyle\"\nCaption =\"GROUP_STYLE\"\nTop =700\nWidth =4900\nHeight =650\nFontName =\"DejaVu Sans\"\nFontSize =8\nEnd\nEnd\nBegin Section");
        groupedFontLayout.replace("Name =\"CustomerDetail\"\nHeight =1500","Name =\"CustomerDetail\"\nHeight =1500\nOnPrint =\"[Event Procedure]\"");
        auto groupedFontBaseline=groupedFontLayout;
        groupedFontBaseline.replace("OnPrint =\"[Event Procedure]\"","OnPrint =\"\"");
        const auto groupedFontCode=QByteArray(R"VBA(Option Explicit
Private Sub CustomerHeader_Print(Cancel As Integer, PrintCount As Integer)
Me!header_marker.FontName = "DejaVu Sans"
Me!header_marker.FontSize = IIf(Me!grp = "A", 18, 8)
Me!header_marker.FontWeight = 400
Me!header_marker.FontBold = (Me!grp = "A")
Me!HeaderStyle.FontSize = IIf(Me!grp = "B", Me!HeaderStyle.FontSize * 2, Me!HeaderStyle.FontSize)
If Me!header_marker <> header_marker Then Cancel = True
If Me!header_marker.FontName <> "DejaVu Sans" Then Cancel = True
If Me!header_marker.FontSize <> IIf(Me!grp = "A", 18, 8) Then Cancel = True
If Me!header_marker.FontWeight <> IIf(Me!grp = "A", 700, 400) Then Cancel = True
If Me!header_marker.FontBold <> (Me!grp = "A") Then Cancel = True
If Me!HeaderStyle.FontSize <> IIf(Me!grp = "B", 16, 8) Then Cancel = True
End Sub
Private Sub CustomerDetail_Print(Cancel As Integer, PrintCount As Integer)
If Me!row_marker = "GROUP_B_LAST" Then
Me!row_marker.FontSize = 16
Else
Me!row_marker.FontSize = 8
End If
Me!row_marker.FontItalic = (Me!row_marker = "GROUP_B_LAST")
Me!row_marker.FontUnderline = (Me!row_marker = "GROUP_B_LAST")
If Me!row_marker <> row_marker Then Cancel = True
If Me!row_marker.FontSize <> IIf(Me!row_marker = "GROUP_B_LAST", 16, 8) Then Cancel = True
If Me!row_marker.FontItalic <> (Me!row_marker = "GROUP_B_LAST") Then Cancel = True
If Me!row_marker.FontUnderline <> (Me!row_marker = "GROUP_B_LAST") Then Cancel = True
End Sub
Private Sub CustomerFooter_Print(Cancel As Integer, PrintCount As Integer)
Me!footer_marker.FontSize = IIf(Me!grp = "B", 18, 8)
If Me!footer_marker <> footer_marker Then Cancel = True
End Sub
)VBA");
        AccessFormPreview groupedFontNormal("Grouped font baseline",groupedFontBaseline,{},db);
        AccessFormPreview groupedFontReport("Grouped Print fonts",groupedFontLayout,groupedFontCode,db);
        QMap<QString,QFont> groupedOriginalFonts;
        for(const auto* name:{"header_marker","row_marker","footer_marker","HeaderStyle"}){
            auto* control=groupedFontReport.findChild<QWidget*>(QString("access-control-")+name);assert(control);groupedOriginalFonts.insert(name,control->font());
        }
        const auto groupedFontBasePath=output.filePath("group-font-baseline.pdf"),groupedFontPath=output.filePath("group-font-actual.pdf");
        assert(groupedFontNormal.exportReportPdf(groupedFontBasePath));
        const auto groupedFontOk=groupedFontReport.exportReportPdf(groupedFontPath);
        if(!groupedFontOk)std::cerr<<"Grouped Print font error: "<<groupedFontReport.property("la_report_output_error").toString().toStdString()<<"\n";
        assert(groupedFontOk);
        const auto unchangedFonts=[&]{
            for(auto it=groupedOriginalFonts.cbegin();it!=groupedOriginalFonts.cend();++it)assert(groupedFontReport.findChild<QWidget*>("access-control-"+it.key())->font()==it.value());
            assert(groupedFontReport.findChild<QLineEdit*>("access-control-row_marker")->text()=="GROUP_B_FIRST");
        };
        unchangedFonts();
        if(!textTool.isEmpty()){
            const auto baseline=textOf(groupedFontBasePath,"-bbox"),actual=textOf(groupedFontPath,"-bbox");
            const auto widths=[](const QString& text,const QString& word){
                QVector<double> result;const QRegularExpression pattern("<word[^>]*xMin=\"([^\"]+)\"[^>]*xMax=\"([^\"]+)\"[^>]*>"+word+"</word>");
                auto matches=pattern.globalMatch(text);while(matches.hasNext()){const auto match=matches.next();result.append(match.captured(2).toDouble()-match.captured(1).toDouble());}return result;
            };
            for(const auto* word:{"HEADER_A_FIRST","GROUP_B_LAST","FOOTER_B_LAST"}){
                const auto before=widths(baseline,word),after=widths(actual,word);
                assert(before.size()==1&&after.size()==1&&after.first()>before.first()*1.5);
            }
            for(const auto* word:{"HEADER_B_FIRST","GROUP_A_FIRST","GROUP_A_LAST","GROUP_B_FIRST","FOOTER_A_LAST"}){
                const auto before=widths(baseline,word),after=widths(actual,word);
                assert(before.size()==1&&after.size()==1&&std::abs(after.first()-before.first())<0.02);
            }
            const auto before=widths(baseline,"GROUP_STYLE"),after=widths(actual,"GROUP_STYLE");
            assert(before.size()==2&&after.size()==2&&std::abs(after[0]-before[0])<0.02&&after[1]>before[1]*1.5);
        }
        assert(groupedFontReport.exportReportPdf(output.filePath("group-font-repeat.pdf")));unchangedFonts();
        auto crossBandFont=groupedFontCode;crossBandFont.replace("Me!header_marker.FontName","Me!footer_marker.FontName");refused(groupedFontLayout,crossBandFont);
        auto crossBandFontRead=groupedFontCode;crossBandFontRead.replace("Me!HeaderStyle.FontSize * 2","Me!footer_marker.FontSize * 2");refused(groupedFontLayout,crossBandFontRead);
        auto incompleteFont=groupedFontCode;incompleteFont.replace("Else\nMe!row_marker.FontSize = 8\nEnd If","End If");refused(groupedFontLayout,incompleteFont);
        auto invalidGroupedFont=groupedFontCode;invalidGroupedFont.replace("IIf(Me!grp = \"A\", 18, 8)","IIf(Me!grp = \"A\", 0, 8)");refused(groupedFontLayout,invalidGroupedFont);
        assert(query.exec("SELECT count(*) FROM native_group_print")&&query.next()&&query.value(0).toInt()==4);query.finish();
        assert(groupedFontReport.close()&&groupedFontNormal.close());

        // The entire unfiltered grouped layout fits one page; Format
        // cancellation removes its band before pagination, unlike Print.
        const auto addReportEnd=[](QByteArray layout){
            assert(layout.endsWith("End\n"));layout.chop(4);
            layout+=R"REPORT(Begin FormFooter
Height =900
Begin Label
Name ="ReportEnd"
Caption ="GROUP_REPORT_END"
Width =4900
Height =300
End
End
End
)REPORT";return layout;
        };
        const auto groupFormatBaseline=addReportEnd(groupEventBaseline);
        auto groupFormatLayout=addReportEnd(groupEventLayout);groupFormatLayout.replace("OnPrint =","OnFormat =");
        const auto groupFormatCode=QByteArray(R"VBA(Option Explicit
Private Sub CustomerHeader_Format(Cancel As Integer, FormatCount As Integer)
If FormatCount = 1 And Me!row_marker = "GROUP_A_FIRST" Then Cancel = True
End Sub
Private Sub CustomerFooter_Format(Cancel As Integer, FormatCount As Integer)
If FormatCount = 1 And Me!row_marker = "GROUP_B_LAST" Then Cancel = True
End Sub
)VBA");
        auto groupCombinedLayout=addReportEnd(groupEventLayout);
        groupCombinedLayout.replace("Name =\"CustomerHeader\"","Name =\"CustomerHeader\"\nOnFormat =\"[Event Procedure]\"");
        const auto groupCombinedCode=QByteArray(R"VBA(Option Explicit
Private Sub CustomerHeader_Format(Cancel As Integer, FormatCount As Integer)
If FormatCount = 1 And Me!row_marker = "GROUP_A_FIRST" Then Cancel = True
End Sub
Private Sub CustomerHeader_Print(Cancel As Integer, PrintCount As Integer)
If Me!row_marker = "GROUP_A_FIRST" Then Cancel = 1 / 0
End Sub
Private Sub CustomerFooter_Print(Cancel As Integer, PrintCount As Integer)
If PrintCount = 1 And Me!row_marker = "GROUP_B_LAST" Then Cancel = True
End Sub
)VBA");
        const auto groupFormatParsed=linaccess::parseAccessFormLayout(QString::fromUtf8(groupFormatLayout));
        assert(groupFormatParsed.reportGroupFormatBindings.size()==2&&groupFormatParsed.reportGroupPrintBindings.isEmpty());
        AccessFormPreview groupFormatNormal("Group Format baseline",groupFormatBaseline,{},db);
        AccessFormPreview groupFormatted("Group Format only",groupFormatLayout,groupFormatCode,db);
        AccessFormPreview groupCombined("Group Format and Print",groupCombinedLayout,groupCombinedCode,db);
        const auto formatGroupBasePath=output.filePath("group-format-baseline.pdf"),formatGroupPath=output.filePath("group-format.pdf"),combinedGroupPath=output.filePath("group-format-print.pdf");
        assert(groupFormatNormal.exportReportPdf(formatGroupBasePath));
        const auto formatGroupGenerated=groupFormatted.exportReportPdf(formatGroupPath),combinedGroupGenerated=groupCombined.exportReportPdf(combinedGroupPath);
        if(!formatGroupGenerated)std::cerr<<"Group Format error: "<<groupFormatted.property("la_report_output_error").toString().toStdString()<<"\n";
        if(!combinedGroupGenerated)std::cerr<<"Group combined error: "<<groupCombined.property("la_report_output_error").toString().toStdString()<<"\n";
        assert(formatGroupGenerated&&combinedGroupGenerated);
        auto* formatGroupCurrent=groupCombined.findChild<QLineEdit*>("access-control-RowText");
        assert(formatGroupCurrent&&formatGroupCurrent->text()=="GROUP_B_FIRST");
        if(!textTool.isEmpty()){
            const auto baseBox=textOf(formatGroupBasePath,"-bbox"),formatBox=textOf(formatGroupPath,"-bbox"),combinedBox=textOf(combinedGroupPath,"-bbox");
            const auto yOf=[](const QString& text,const QString& word){const QRegularExpression pattern("<word[^>]*yMin=\"([^\"]+)\"[^>]*>"+word+"</word>");const auto match=pattern.match(text);assert(match.hasMatch());return match.captured(1).toDouble();};
            // Equal 900-twip detail and group heights. Measure the same
            // control in two adjacent records; distinct text widgets can
            // have different native text origins within their bands.
            const auto delta=yOf(baseBox,"GROUP_A_LAST")-yOf(baseBox,"GROUP_A_FIRST");assert(delta>0);
            for(const auto& actual:{formatBox,combinedBox}){
                assert(!actual.contains("HEADER_A_FIRST")&&!actual.contains("FOOTER_B_LAST")&&actual.contains("HEADER_B_FIRST")&&actual.contains("FOOTER_A_LAST"));
                for(const auto* word:{"GROUP_A_FIRST","GROUP_A_LAST","GROUP_B_FIRST","GROUP_B_LAST","HEADER_B_FIRST","FOOTER_A_LAST"}){
                    const auto shift=yOf(baseBox,word)-yOf(actual,word);
                    if(std::abs(shift-delta)>=0.02)std::cerr<<"Group Format position "<<word<<" shift "<<shift<<" expected "<<delta<<"\n";
                    assert(std::abs(shift-delta)<0.02);
                }
            }
            assert(std::abs(yOf(baseBox,"GROUP_REPORT_END")-yOf(formatBox,"GROUP_REPORT_END")-2*delta)<0.03);
            assert(std::abs(yOf(baseBox,"GROUP_REPORT_END")-yOf(combinedBox,"GROUP_REPORT_END")-delta)<0.02);
        }
        assert(groupCombined.exportReportPdf(output.filePath("group-format-repeat.pdf"))&&formatGroupCurrent->text()=="GROUP_B_FIRST");
        auto multiGroup=groupCombinedLayout;multiGroup.replace("Name =\"CustomerDetail\"\nHeight =900","Name =\"CustomerDetail\"\nHeight =9000");refused(multiGroup,groupCombinedCode);
        auto breakGroup=groupFormatLayout;breakGroup.replace("Name =\"CustomerHeader\"","Name =\"CustomerHeader\"\nForceNewPage =1");refused(breakGroup,groupFormatCode);
        auto retreatGroup=groupFormatLayout;retreatGroup.replace("Name =\"CustomerHeader\"","Name =\"CustomerHeader\"\nOnRetreat =\"[Event Procedure]\"");refused(retreatGroup,groupFormatCode);
        auto pageFormatGroup=groupFormatCode;pageFormatGroup.replace("FormatCount = 1","Page = 1");refused(groupFormatLayout,pageFormatGroup);
        auto hiddenFormatGroup=groupFormatLayout;hiddenFormatGroup.replace("Name =\"CustomerHeader\"","Name =\"CustomerHeader\"\nVisible =0");refused(hiddenFormatGroup,groupFormatCode);
        assert(query.exec("SELECT count(*) FROM native_group_print")&&query.next()&&query.value(0).toInt()==4);query.finish();
        assert(groupCombined.close()&&groupFormatted.close()&&groupFormatNormal.close());

        // Combined group/detail event bindings use the same actual source
        // group membership, even when individual detail bands are canceled.
        const auto addDetailEvents=[](QByteArray layout){
            layout.replace("Name =\"CustomerDetail\"","Name =\"CustomerDetail\"\nOnFormat =\"[Event Procedure]\"\nOnPrint =\"[Event Procedure]\"");return layout;
        };
        const auto groupedDetailCode=QByteArray(R"VBA(Private Sub CustomerDetail_Format(Cancel As Integer, FormatCount As Integer)
If FormatCount = 1 And Me!row_marker = "GROUP_A_LAST" Then Cancel = True
End Sub
Private Sub CustomerDetail_Print(Cancel As Integer, PrintCount As Integer)
If Me!row_marker = "GROUP_A_LAST" Then Cancel = 1 / 0
If PrintCount = 1 And Me!row_marker = "GROUP_B_FIRST" Then Cancel = True
End Sub
)VBA");
        const auto mixedGroupLayout=addDetailEvents(groupCombinedLayout),detailOnlyGroupLayout=addDetailEvents(groupFormatBaseline);
        const auto mixedGroupCode=groupCombinedCode+groupedDetailCode;
        AccessFormPreview mixedGroup("Group and detail callbacks",mixedGroupLayout,mixedGroupCode,db);
        AccessFormPreview detailOnlyGroup("Grouped details only",detailOnlyGroupLayout,QByteArray("Option Explicit\n")+groupedDetailCode,db);
        const auto mixedGroupPath=output.filePath("group-detail-mixed.pdf"),detailOnlyGroupPath=output.filePath("group-detail-only.pdf");
        const auto mixedGenerated=mixedGroup.exportReportPdf(mixedGroupPath),onlyGenerated=detailOnlyGroup.exportReportPdf(detailOnlyGroupPath);
        if(!mixedGenerated)std::cerr<<"Mixed group/detail error: "<<mixedGroup.property("la_report_output_error").toString().toStdString()<<"\n";
        if(!onlyGenerated)std::cerr<<"Grouped detail error: "<<detailOnlyGroup.property("la_report_output_error").toString().toStdString()<<"\n";
        assert(mixedGenerated&&onlyGenerated);
        auto* mixedCurrent=mixedGroup.findChild<QLineEdit*>("access-control-RowText");assert(mixedCurrent&&mixedCurrent->text()=="GROUP_B_FIRST");
        if(!textTool.isEmpty()){
            const auto baseBox=textOf(formatGroupBasePath,"-bbox"),mixedBox=textOf(mixedGroupPath,"-bbox"),onlyBox=textOf(detailOnlyGroupPath,"-bbox");
            const auto yOf=[](const QString& text,const QString& word){const QRegularExpression pattern("<word[^>]*yMin=\"([^\"]+)\"[^>]*>"+word+"</word>");const auto match=pattern.match(text);assert(match.hasMatch());return match.captured(1).toDouble();};
            const auto delta=yOf(baseBox,"GROUP_A_LAST")-yOf(baseBox,"GROUP_A_FIRST");assert(delta>0);
            for(const auto& actual:{mixedBox,onlyBox}){
                assert(!actual.contains(">GROUP_A_LAST<")&&!actual.contains(">GROUP_B_FIRST<"));
                assert(actual.contains(">FOOTER_A_LAST<")&&actual.contains(">HEADER_B_FIRST<")&&actual.contains(">GROUP_A_FIRST<")&&actual.contains(">GROUP_B_LAST<"));
            }
            assert(!mixedBox.contains(">HEADER_A_FIRST<")&&!mixedBox.contains(">FOOTER_B_LAST<"));
            assert(onlyBox.contains(">HEADER_A_FIRST<")&&onlyBox.contains(">FOOTER_B_LAST<"));
            assert(std::abs(yOf(baseBox,"GROUP_A_FIRST")-yOf(mixedBox,"GROUP_A_FIRST")-delta)<0.02);
            assert(std::abs(yOf(baseBox,"GROUP_A_FIRST")-yOf(onlyBox,"GROUP_A_FIRST"))<0.01);
            for(const auto* word:{"FOOTER_A_LAST","HEADER_B_FIRST","GROUP_B_LAST","GROUP_REPORT_END"}){
                assert(std::abs(yOf(baseBox,word)-yOf(mixedBox,word)-2*delta)<0.03);
                assert(std::abs(yOf(baseBox,word)-yOf(onlyBox,word)-delta)<0.02);
            }
        }
        assert(mixedGroup.exportReportPdf(output.filePath("group-detail-repeat.pdf"))&&mixedCurrent->text()=="GROUP_B_FIRST");
        auto mixedMulti=mixedGroupLayout;mixedMulti.replace("Name =\"CustomerDetail\"\nOnFormat", "Name =\"CustomerDetail\"\nForceNewPage =1\nOnFormat");refused(mixedMulti,mixedGroupCode);
        auto mixedAppearance=mixedGroupCode;mixedAppearance.replace("If PrintCount = 1 And Me!row_marker = \"GROUP_B_FIRST\"","Me!RowText.FontSize = 9\nIf PrintCount = 1 And Me!row_marker = \"GROUP_B_FIRST\"");refused(mixedGroupLayout,mixedAppearance);
        auto mixedUnknown=mixedGroupCode;mixedUnknown.replace("CustomerDetail_Format", "Nonexistent_Format");refused(mixedGroupLayout,mixedUnknown);
        assert(query.exec("SELECT count(*) FROM native_group_print")&&query.next()&&query.value(0).toInt()==4);query.finish();
        assert(mixedGroup.close()&&detailOnlyGroup.close());

        // Format runs before pagination and removes the entire band; Print
        // runs only on retained bands, leaving space when it cancels.
        assert(query.exec("UPDATE native_print_rows SET name='FORMAT_SKIP' WHERE id=2"));
        assert(query.exec("UPDATE native_print_rows SET name='PRINT_SKIP' WHERE id=3"));
        assert(query.exec("INSERT INTO native_print_rows VALUES(4,'PRINT_KEEP_LAST')"));query.finish();
        const auto formatCode=QByteArray(R"VBA(Option Explicit
Private Sub SalesDetail_Format(Cancel As Integer, FormatCount As Integer)
If FormatCount = 1 And Me!PrintName = "FORMAT_SKIP" Then Cancel = True
End Sub
)VBA");
        const auto combinedCode=formatCode+QByteArray(R"VBA(Private Sub SalesDetail_Print(Cancel As Integer, PrintCount As Integer)
If Me!PrintName = "FORMAT_SKIP" Then Cancel = 1 / 0
If PrintCount = 1 And CurrentRecord = 3 And Me!PrintName = "PRINT_SKIP" Then Cancel = True
End Sub
)VBA");
        auto formatOnly=layout;formatOnly.replace("OnPrint =", "OnFormat =");
        const auto fullPath=output.filePath("all-four.pdf"),formatPath=output.filePath("format-only.pdf"),combinedPath=output.filePath("format-print.pdf");
        AccessFormPreview full("Four records",noEvent,{},db);
        AccessFormPreview formattedReport("Format only",formatOnly,formatCode,db);
        AccessFormPreview combined("Format and Print",format,combinedCode,db);
        assert(full.hasDataSource()&&full.exportReportPdf(fullPath));
        assert(formattedReport.hasDataSource()&&formattedReport.exportReportPdf(formatPath));
        assert(combined.hasDataSource()&&combined.exportReportPdf(combinedPath));
        auto* combinedCurrent=combined.findChild<QLineEdit*>("access-control-PrintName");
        assert(combinedCurrent&&combinedCurrent->text()=="PRINT_KEEP_FIRST");
        if(!textTool.isEmpty()){
            const auto only=textOf(formatPath,"-layout"),both=textOf(combinedPath,"-layout");
            assert(only.contains("PRINT_KEEP_FIRST")&&!only.contains("FORMAT_SKIP")&&only.contains("PRINT_SKIP")&&only.contains("PRINT_KEEP_LAST"));
            assert(both.contains("PRINT_KEEP_FIRST")&&!both.contains("FORMAT_SKIP")&&!both.contains("PRINT_SKIP")&&both.contains("PRINT_KEEP_LAST"));
            const auto yOf=[](const QString& text,const QString& word){const QRegularExpression pattern("<word[^>]*yMin=\"([^\"]+)\"[^>]*>"+word+"</word>");const auto match=pattern.match(text);assert(match.hasMatch());return match.captured(1).toDouble();};
            const auto all=textOf(fullPath,"-bbox"),actual=textOf(combinedPath,"-bbox"),onlyBox=textOf(formatPath,"-bbox");
            const auto delta=yOf(all,"FORMAT_SKIP")-yOf(all,"PRINT_KEEP_FIRST");assert(delta>0);
            assert(std::abs(yOf(actual,"PRINT_KEEP_FIRST")-yOf(all,"PRINT_KEEP_FIRST"))<0.01);
            assert(std::abs(yOf(actual,"PRINT_KEEP_LAST")-yOf(all,"PRINT_KEEP_LAST")+delta)<0.02);
            assert(std::abs(yOf(actual,"PRINT_KEEP_LAST")-yOf(onlyBox,"PRINT_KEEP_LAST"))<0.01);
        }
        auto multi=format;multi.replace("Height =900","Height =9000");refused(multi,combinedCode);
        auto wrongPhase=formatCode;wrongPhase.replace("FormatCount = 1","Page = 1");refused(formatOnly,wrongPhase);
        auto formatBreak=formatOnly;formatBreak.replace("Height =900","Height =900\nForceNewPage =1");refused(formatBreak,formatCode);
        auto formatRetreat=formatOnly;formatRetreat.replace("OnFormat =", "OnRetreat =\"[Event Procedure]\"\nOnFormat =");refused(formatRetreat,formatCode);
        assert(combined.exportReportPdf(output.filePath("format-repeat.pdf"))&&combinedCurrent->text()=="PRINT_KEEP_FIRST");
        assert(query.exec("SELECT count(*) FROM native_print_rows")&&query.next()&&query.value(0).toInt()==4);query.finish();
        assert(combined.close()&&formattedReport.close()&&full.close());

        auto fontLayout=layout;fontLayout.replace("Height =900","Height =1500");
        fontLayout.replace("Height =300\nEnd","Height =650\nFontName =\"DejaVu Sans\"\nFontSize =8\nEnd\nBegin Label\nName =\"StyleLabel\"\nCaption =\"FONT_LABEL\"\nTop =700\nWidth =4900\nHeight =650\nFontName =\"DejaVu Sans\"\nFontSize =8\nEnd");
        auto fontBaseline=fontLayout;fontBaseline.replace("OnPrint =\"[Event Procedure]\"","OnPrint =\"\"");
        const auto fontCode=QByteArray(R"VBA(Option Explicit
Private Sub SalesDetail_Print(Cancel As Integer, PrintCount As Integer)
Me!PrintName.FontName = "DejaVu Sans"
Me!PrintName.FontSize = IIf(CurrentRecord = 2, 18, 8)
Me!PrintName.FontWeight = 400
Me!PrintName.FontBold = (CurrentRecord = 2)
Me!PrintName.FontItalic = (CurrentRecord = 2)
Me!PrintName.FontUnderline = (CurrentRecord = 2)
Me!StyleLabel.FontSize = IIf(CurrentRecord = 2, 14, 8)
End Sub
)VBA");
        AccessFormPreview fontNormal("Font baseline",fontBaseline,{},db);
        AccessFormPreview fontReport("Font change during Print",fontLayout,fontCode,db);
        auto* fontControl=fontReport.findChild<QLineEdit*>("access-control-PrintName");
        auto* fontLabel=fontReport.findChild<QWidget*>("access-control-StyleLabel");
        assert(fontControl&&fontLabel);const auto originalFont=fontControl->font(),originalLabel=fontLabel->font();
        const auto fontBasePath=output.filePath("font-baseline.pdf"),fontPath=output.filePath("font-style.pdf");
        assert(fontNormal.exportReportPdf(fontBasePath));
        const auto styled=fontReport.exportReportPdf(fontPath);
        if(!styled)std::cerr<<"Detail Print font error: "<<fontReport.property("la_report_output_error").toString().toStdString()<<"\n";
        assert(styled&&fontControl->font()==originalFont&&fontLabel->font()==originalLabel&&fontControl->text()=="PRINT_KEEP_FIRST");
        if(!textTool.isEmpty()){
            const auto baselineBox=textOf(fontBasePath,"-bbox"),styleBox=textOf(fontPath,"-bbox");
            const auto wordWidth=[](const QString& text,const QString& word){
                const QRegularExpression pattern("<word[^>]*xMin=\"([^\"]+)\"[^>]*xMax=\"([^\"]+)\"[^>]*>"+word+"</word>");
                const auto match=pattern.match(text);assert(match.hasMatch());return match.captured(2).toDouble()-match.captured(1).toDouble();
            };
            assert(wordWidth(styleBox,"FORMAT_SKIP")>wordWidth(baselineBox,"FORMAT_SKIP")*1.5);
            for(const auto* word:{"PRINT_KEEP_FIRST","PRINT_SKIP","PRINT_KEEP_LAST"})
                assert(std::abs(wordWidth(styleBox,word)-wordWidth(baselineBox,word))<0.02);
            const auto labelWidths=[](const QString& text){
                QVector<double> widths;const QRegularExpression pattern("<word[^>]*xMin=\"([^\"]+)\"[^>]*xMax=\"([^\"]+)\"[^>]*>FONT_LABEL</word>");
                auto matches=pattern.globalMatch(text);while(matches.hasNext()){const auto match=matches.next();widths.append(match.captured(2).toDouble()-match.captured(1).toDouble());}return widths;
            };
            const auto baseLabels=labelWidths(baselineBox),styledLabels=labelWidths(styleBox);
            assert(baseLabels.size()==4&&styledLabels.size()==4&&styledLabels[1]>baseLabels[1]*1.3);
            for(const int row:{0,2,3})assert(std::abs(baseLabels[row]-styledLabels[row])<0.02);
        }
        assert(fontReport.exportReportPdf(output.filePath("font-repeat.pdf"))&&fontControl->font()==originalFont&&fontLabel->font()==originalLabel);
        auto invalidFont=fontCode;invalidFont.replace("IIf(CurrentRecord = 2, 18, 8)","IIf(CurrentRecord = 2, 0, 8)");refused(fontLayout,invalidFont);
        auto conditionalFont=fontCode;conditionalFont.replace("Me!PrintName.FontSize = IIf(CurrentRecord = 2, 18, 8)","If CurrentRecord = 2 Then Me!PrintName.FontSize = 18");refused(fontLayout,conditionalFont);
        auto formatFont=fontCode;formatFont.replace("SalesDetail_Print(Cancel As Integer, PrintCount As Integer)","SalesDetail_Format(Cancel As Integer, FormatCount As Integer)");
        auto fontFormatLayout=fontLayout;fontFormatLayout.replace("OnPrint =","OnFormat =");refused(fontFormatLayout,formatFont);
        assert(fontReport.close()&&fontNormal.close());

        assert(query.exec("CREATE TABLE native_visibility_rows(id INTEGER PRIMARY KEY, category TEXT, marker TEXT)"));
        assert(query.exec("INSERT INTO native_visibility_rows VALUES(1,'CAT_ALPHA','VIS_R1'),(2,'CAT_ALPHA','VIS_R2'),(3,'CAT_BETA','VIS_R3'),(4,'CAT_BETA','VIS_R4')"));query.finish();
        const auto visibilityLayout=QByteArray(R"REPORT(Begin Report
RecordSource ="SELECT id,category,marker FROM native_visibility_rows ORDER BY id"
Width =7500
Begin Section
Name ="SalesDetail"
Height =900
Begin TextBox
Name ="CategoryName"
ControlSource ="category"
Width =2400
Height =300
End
Begin TextBox
Name ="RowMarker"
ControlSource ="marker"
Left =2500
Width =2300
Height =300
End
Begin Label
Name ="Companion"
Caption ="COMPANION_ONE"
Left =4850
Width =2500
Height =300
End
End
End
)REPORT");
        auto visibilityFormat=visibilityLayout;visibilityFormat.replace("Name =\"SalesDetail\"","Name =\"SalesDetail\"\nOnFormat =\"[Event Procedure]\"");
        visibilityFormat.replace("Name =\"Companion\"","Name =\"Companion\"\nVisible =0");
        const auto visibilityFormatCode=QByteArray(R"VBA(Option Explicit
Private Sub SalesDetail_Format(Cancel As Integer, FormatCount As Integer)
If Me!RowMarker = "VIS_R2" Or Me!RowMarker = "VIS_R4" Then
Me!Companion.Visible = True
Else
Me!Companion.Visible = False
End If
If Me!Companion.Visible <> (Me!RowMarker = "VIS_R2" Or Me!RowMarker = "VIS_R4") Then Cancel = True
End Sub
)VBA");
        auto visibilityPrint=visibilityLayout;visibilityPrint.replace("Name =\"SalesDetail\"","Name =\"SalesDetail\"\nOnPrint =\"[Event Procedure]\"");
        visibilityPrint.replace("Name =\"CategoryName\"","Name =\"CategoryName\"\nHideDuplicates =-1");
        const auto visibilityPrintCode=QByteArray(R"VBA(Option Explicit
Private Sub SalesDetail_Print(Cancel As Integer, PrintCount As Integer)
If Me!CategoryName.IsVisible Then
Me!Companion.Visible = True
Else
Me!Companion.Visible = False
End If
If Not Me!CategoryName.Visible Then Cancel = True
If Me!Companion.Visible <> Me!CategoryName.IsVisible Then Cancel = True
If Me!Companion.IsVisible <> Me!CategoryName.IsVisible Then Cancel = True
End Sub
)VBA");
        AccessFormPreview visibleBaseline("Visibility baseline",visibilityLayout,{},db);
        AccessFormPreview visibleFormat("Format visibility",visibilityFormat,visibilityFormatCode,db);
        AccessFormPreview visiblePrint("Duplicate Print visibility",visibilityPrint,visibilityPrintCode,db);
        const auto visibleBasePath=output.filePath("visible-baseline.pdf"),visibleFormatPath=output.filePath("visible-format.pdf"),visiblePrintPath=output.filePath("visible-print.pdf");
        auto* hiddenLabel=visibleFormat.findChild<QWidget*>("access-control-Companion");
        auto* normalLabel=visiblePrint.findChild<QWidget*>("access-control-Companion");
        auto* visibleMarker=visiblePrint.findChild<QLineEdit*>("access-control-RowMarker");
        assert(hiddenLabel&&normalLabel&&visibleMarker&&hiddenLabel->isHidden()&&!normalLabel->isHidden());
        assert(visibleBaseline.exportReportPdf(visibleBasePath));
        const auto formatVisible=visibleFormat.exportReportPdf(visibleFormatPath),printVisible=visiblePrint.exportReportPdf(visiblePrintPath);
        if(!formatVisible)std::cerr<<"Format visibility error: "<<visibleFormat.property("la_report_output_error").toString().toStdString()<<"\n";
        if(!printVisible)std::cerr<<"Print visibility error: "<<visiblePrint.property("la_report_output_error").toString().toStdString()<<"\n";
        assert(formatVisible&&printVisible&&hiddenLabel->isHidden()&&!normalLabel->isHidden()&&visibleMarker->text()=="VIS_R1");
        if(!textTool.isEmpty()){
            const auto baseBox=textOf(visibleBasePath,"-bbox"),formatBox=textOf(visibleFormatPath,"-bbox"),printBox=textOf(visiblePrintPath,"-bbox");
            const auto positions=[](const QString& text,const QString& word){
                QVector<double> ys;const QRegularExpression pattern("<word[^>]*yMin=\"([^\"]+)\"[^>]*>"+word+"</word>");
                auto matches=pattern.globalMatch(text);while(matches.hasNext())ys.append(matches.next().captured(1).toDouble());return ys;
            };
            const auto all=positions(baseBox,"COMPANION_ONE"),formatPositions=positions(formatBox,"COMPANION_ONE"),printPositions=positions(printBox,"COMPANION_ONE");
            assert(all.size()==4&&formatPositions.size()==2&&printPositions.size()==2);
            assert(std::abs(all[1]-formatPositions[0])<0.01&&std::abs(all[3]-formatPositions[1])<0.01);
            assert(std::abs(all[0]-printPositions[0])<0.01&&std::abs(all[2]-printPositions[1])<0.01);
            assert(positions(printBox,"CAT_ALPHA").size()==1&&positions(printBox,"CAT_BETA").size()==1);
            for(const auto* word:{"VIS_R1","VIS_R2","VIS_R3","VIS_R4"}){
                const auto baseY=positions(baseBox,word),formatY=positions(formatBox,word),printY=positions(printBox,word);
                assert(baseY.size()==1&&formatY.size()==1&&printY.size()==1&&std::abs(baseY[0]-formatY[0])<0.01&&std::abs(baseY[0]-printY[0])<0.01);
            }
        }
        assert(visiblePrint.exportReportPdf(output.filePath("visible-repeat.pdf"))&&visibleMarker->text()=="VIS_R1"&&!normalLabel->isHidden());
        auto combinedVisibility=visibilityFormat;
        combinedVisibility.replace("OnFormat =\"[Event Procedure]\"","OnFormat =\"[Event Procedure]\"\nOnPrint =\"[Event Procedure]\"");
        const auto combinedVisibilityCode=visibilityFormatCode+QByteArray(R"VBA(Private Sub SalesDetail_Print(Cancel As Integer, PrintCount As Integer)
Me!Companion.Visible = (CurrentRecord = 3 And Me!CategoryName.IsVisible)
End Sub
)VBA");
        AccessFormPreview bothVisibility("Format then Print visibility",combinedVisibility,combinedVisibilityCode,db);
        const auto bothVisibilityPath=output.filePath("visible-combined.pdf");
        assert(bothVisibility.exportReportPdf(bothVisibilityPath));
        if(!textTool.isEmpty()){
            const auto both=textOf(bothVisibilityPath,"-bbox"),base=textOf(visibleBasePath,"-bbox");
            const QRegularExpression pattern("<word[^>]*yMin=\"([^\"]+)\"[^>]*>COMPANION_ONE</word>");
            auto matches=pattern.globalMatch(base);QVector<double> baselineY;
            while(matches.hasNext())baselineY.append(matches.next().captured(1).toDouble());
            const auto actual=pattern.match(both);assert(baselineY.size()==4&&actual.hasMatch()&&both.count("COMPANION_ONE")==1);
            assert(std::abs(actual.captured(1).toDouble()-baselineY[2])<0.01);
        }
        assert(bothVisibility.findChild<QWidget*>("access-control-Companion")->isHidden()&&bothVisibility.close());
        auto incomplete=visibilityFormatCode;incomplete.replace("Else\nMe!Companion.Visible = False\n","");
        refused(visibilityFormat,incomplete);
        auto wrongControl=visibilityPrintCode;wrongControl.replace("Me!Companion.Visible","Me!CategoryName.Visible");refused(visibilityPrint,wrongControl);
        auto screenOnly=visibilityFormat;screenOnly.replace("Name =\"Companion\"","Name =\"Companion\"\nDisplayWhen =2");refused(screenOnly,visibilityFormatCode);
        auto wrongVisibilityPhase=visibilityFormatCode;wrongVisibilityPhase.replace("Me!RowMarker = \"VIS_R2\" Or Me!RowMarker = \"VIS_R4\"","Me!CategoryName.IsVisible");refused(visibilityFormat,wrongVisibilityPhase);
        assert(query.exec("SELECT count(*) FROM native_visibility_rows")&&query.next()&&query.value(0).toInt()==4);query.finish();
        assert(visiblePrint.close()&&visibleFormat.close()&&visibleBaseline.close());
    }

    // RecordSource is set by the actual bound Open event before row loading.
    // Rejected mutations leave the selected source and the records unchanged.
    {
        const QByteArray dynamicLayout=R"REPORT(Begin Report
RecordSource ="records"
OnOpen ="[Event Procedure]"
Begin Section
Height =1500
Begin TextBox
Name ="DynamicName"
ControlSource ="name"
Width =3800
Height =300
End
End
End
)REPORT";
        const QByteArray dynamicCode=R"VBA(Sub Report_Open(Cancel As Integer)
RecordSource = "ranked"
If Me.RecordSource <> "ranked" Then Err.Raise 5
Me.RecordSource = "records"
If Me.RecordSource <> "records" Then Err.Raise 5
Me.RecordSource = "SELECT id,name FROM records WHERE id=2"
Dim missingError As Long, actionError As Long
On Error Resume Next
Me.RecordSource = "SELECT id FROM records"
missingError = Err.Number
Err.Clear
Me.RecordSource = "DELETE FROM records"
actionError = Err.Number
On Error GoTo 0
If missingError <> 3265 Or actionError = 0 Then Err.Raise 5
If Me.RecordSource <> "SELECT id,name FROM records WHERE id=2" Then Err.Raise 5
Me.Tag = "checked"
End Sub)VBA";
        AccessFormPreview dynamic("Dynamic report source",dynamicLayout,dynamicCode,db);
        assert(dynamic.hasDataSource() && dynamic.eventResult("OnOpen") && dynamic.eventResult("OnOpen")->status==linaccess::VbaExecutionStatus::Completed);
        auto model=makePreviewFormObject(dynamic);assert(model->member("Tag",{}).asText()=="checked" && model->member("RecordSource",{}).asText()=="SELECT id,name FROM records WHERE id=2");
        assert(dynamic.findChild<QLineEdit*>("access-control-DynamicName")->text()=="second");
        int error=0;try {model->assign("RecordSource",linaccess::VbaValue::string("records"));}catch(const linaccess::VbaRuntimeError& failure){error=failure.number;}assert(error==383);
        QTemporaryDir output;assert(output.isValid());const auto pdf=output.filePath("dynamic-source.pdf");assert(dynamic.exportReportPdf(pdf));
        const auto textTool=QStandardPaths::findExecutable("pdftotext");if(!textTool.isEmpty()) {QProcess reader;reader.start(textTool,{"-layout",pdf,"-"});assert(reader.waitForFinished(10000) && reader.exitCode()==0);const auto text=reader.readAllStandardOutput();assert(text.contains("second") && !text.contains("first"));}
        assert(query.exec("SELECT COUNT(*) FROM records") && query.next() && query.value(0).toInt()==2);query.finish();assert(dynamic.close());
        // The initial declared parameter must never be prompted or evaluated
        // when actual Report_Open chooses an unparameterized final source.
        auto noDataLayout=dynamicLayout;noDataLayout.replace("OnOpen =\"[Event Procedure]\"","OnOpen =\"[Event Procedure]\"\nOnNoData =\"[Event Procedure]\"");
        const QString initial="PARAMETERS obsolete Long; SELECT id,name FROM records WHERE CInt(name)=obsolete";
        const auto guard=[]{};
        const auto noUnexpectedPrompt=[] {QTimer::singleShot(0,[] {
            auto* dialog=QApplication::activeModalWidget();assert(!dialog || dialog->objectName()!="native-document-parameter-dialog");
        });};
        {
            noUnexpectedPrompt();
            AccessFormPreview noParams("Final nonparameter report",noDataLayout,"Sub Report_Open(Cancel As Integer)\nMe.RecordSource = \"SELECT id,name FROM records WHERE id=2\"\nEnd Sub",db,nullptr,false,{},std::nullopt,0,-1,initial,{},guard);
            QApplication::processEvents();assert(noParams.hasDataSource() && !noParams.cancelledByOpen() && noParams.findChild<QLineEdit*>("access-control-DynamicName")->text()=="second");assert(noParams.close());
        }
        {
            noUnexpectedPrompt();
            AccessFormPreview cancelled("Cancelled before parameters",noDataLayout,"Sub Report_Open(Cancel As Integer)\nCancel=True\nEnd Sub\nSub Report_NoData(Cancel As Integer)\nErr.Raise 5\nEnd Sub",db,nullptr,false,{},std::nullopt,0,-1,initial,{},guard);
            QApplication::processEvents();assert(cancelled.cancelledByOpen() && !cancelled.hasDataSource() && !cancelled.eventResult("OnNoData"));
        }
        {
            noUnexpectedPrompt();
            AccessFormPreview empty("Final successful empty query",noDataLayout,"Sub Report_Open(Cancel As Integer)\nMe.RecordSource = \"SELECT id,name FROM records WHERE id>200\"\nEnd Sub\nSub Report_NoData(Cancel As Integer)\nCancel=False\nMe.Tag=\"empty\"\nEnd Sub",db,nullptr,false,{},std::nullopt,0,-1,initial,{},guard);
            QApplication::processEvents();assert(empty.hasDataSource() && !empty.cancelledByOpen() && empty.eventResult("OnNoData") && empty.eventResult("OnNoData")->status==linaccess::VbaExecutionStatus::Completed);
            assert(makePreviewFormObject(empty)->member("Tag",{}).asText()=="empty" && empty.close());
        }
        {
            noUnexpectedPrompt();int failure=0;
            try {AccessFormPreview invalid("Final invalid source",noDataLayout,"Sub Report_Open(Cancel As Integer)\nMe.RecordSource = \"SELECT id FROM records\"\nEnd Sub",db,nullptr,false,{},std::nullopt,0,-1,initial,{},guard);}
            catch(const linaccess::VbaRuntimeError& err){failure=err.number;}
            QApplication::processEvents();assert(failure==3265);
        }

    }
    // Actual Report_Open FilterName on a direct physical table. Verify
    // persisted native/imported QueryDefs and the final PDF, not a mock.
    {
        using linaccess::VbaValue;
        assert(query.exec("CREATE TABLE named_report_rows(id INTEGER PRIMARY KEY,name TEXT,stamp DATETIME)"));
        assert(query.exec("INSERT INTO named_report_rows VALUES(1,'NAMED_FIRST','2003-01-01 00:00:00'),(2,'NAMED_SECOND','2004-01-01 00:00:00'),(3,'NAMED_THIRD','2005-01-01 00:00:00')"));
        assert(query.exec("CREATE TABLE named_report_other(id INTEGER PRIMARY KEY,name TEXT,stamp DATETIME)"));
        assert(query.exec("INSERT INTO named_report_other VALUES(2,'UNRELATED_ROW','2004-01-01 00:00:00')"));
        query.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('query','NamedReportImported',?)");
        query.addBindValue(QByteArray("SELECT [named_report_rows].* FROM [named_report_rows] WHERE [named_report_rows].[id]>=2;"));
        assert(query.exec());query.finish();
        auto dao=linaccess::makeDaoDatabase(db);
        auto native=dao->member("CreateQueryDef",{VbaValue::string("NamedReportNative"),VbaValue::string("SELECT * FROM named_report_rows WHERE stamp>=#1/1/2005#")}).object;
        auto namedLayout=QByteArray(R"REPORT(Begin Report
RecordSource ="named_report_rows"
Width =4200
OnOpen ="[Event Procedure]"
OnNoData ="[Event Procedure]"
Begin Section
Height =900
Begin TextBox
Name ="value"
ControlSource ="name"
Width =3800
Height =420
End
End
End
)REPORT");
        const auto guard=[]{};
        const auto openCode=[](const QByteArray& body) {
            return QByteArray("Private Sub Report_Open(Cancel As Integer)\n")+body+
                "\nEnd Sub\nPrivate Sub Report_NoData(Cancel As Integer)\nMe.Tag=\"named empty\"\nCancel=True\nEnd Sub";
        };
        QTemporaryDir output;assert(output.isValid());const auto target=output.filePath("named-filter.pdf");
        const auto textTool=QStandardPaths::findExecutable("pdftotext");
        const auto verifyPdf=[&](AccessFormPreview& doc,const QStringList& present,const QStringList& absent) {
            assert(doc.hasDataSource() && doc.eventResult("OnOpen")->status==linaccess::VbaExecutionStatus::Completed);
            assert(doc.exportReportPdf(target));
            if(!textTool.isEmpty()) {
                QProcess reader;reader.start(textTool,{"-layout",target,"-"});assert(reader.waitForFinished(10000)&&reader.exitCode()==0);
                const auto text=QString::fromUtf8(reader.readAllStandardOutput());
                for(const auto& marker:present)assert(text.contains(marker));
                for(const auto& marker:absent)assert(!text.contains(marker));
            }
        };
        {
            AccessFormPreview report("Named imported report",namedLayout,openCode("DoCmd.ApplyFilter FilterName:=\"NamedReportImported\""),db,nullptr,false,{},std::nullopt,0,-1,{},{},guard);
            assert(report.findChild<QComboBox*>("access-record-selector")->count()==3);
            verifyPdf(report,{"NAMED_SECOND","NAMED_THIRD"},{"NAMED_FIRST","UNRELATED_ROW"});
            int refusal=0;try{makePreviewApplicationObject(report)->member("DoCmd",{}).object->member("ApplyFilter",{VbaValue::string("NamedReportNative")});}catch(const linaccess::VbaRuntimeError& error){refusal=error.number;}assert(refusal==2046);
            assert(report.close());
        }
        {
            AccessFormPreview report("Named combined report",namedLayout,openCode("DoCmd.ApplyFilter FilterName:=\"NamedReportNative\", WhereCondition:=\"id=3\""),db,nullptr,false,{},std::nullopt,0,-1,{},{},guard);
            assert(report.findChild<QComboBox*>("access-record-selector")->count()==2);
            verifyPdf(report,{"NAMED_THIRD"},{"NAMED_FIRST","NAMED_SECOND","UNRELATED_ROW"});assert(report.close());
        }
        {
            AccessFormPreview report("Named empty report",namedLayout,openCode("DoCmd.ApplyFilter FilterName:=\"NamedReportImported\", WhereCondition:=\"id=99\""),db,nullptr,false,{},std::nullopt,0,-1,{},{},guard);
            assert(report.cancelledByOpen() && report.hasDataSource() && report.eventResult("OnNoData")->status==linaccess::VbaExecutionStatus::Completed);
        }
        QFile existing(target);assert(existing.open(QIODevice::ReadOnly));const auto lastPdf=existing.readAll();existing.close();
        const auto refused=[&](const QByteArray& body,int expected) {
            int number=0;try {
                AccessFormPreview report("Refused named report",namedLayout,openCode(body),db,nullptr,false,{},std::nullopt,0,-1,{},{},guard);
                (void)report.exportReportPdf(target);
            }catch(const linaccess::VbaRuntimeError& error){number=error.number;}
            if(number!=expected)std::cerr<<"Named Report_Open refusal expected="<<expected<<" actual="<<number<<"\n";
            assert(number==expected && existing.open(QIODevice::ReadOnly) && existing.readAll()==lastPdf);existing.close();
        };
        refused("DoCmd.ApplyFilter \"NamedReportImported\"\nMe.RecordSource=\"named_report_other\"",3420);
        refused("DoCmd.ApplyFilter \"NamedReportNative\"\nCurrentDb.QueryDefs(\"NamedReportNative\").SQL=\"SELECT * FROM named_report_rows WHERE id=1\"",3420);
        native->assign("SQL",VbaValue::string("SELECT * FROM named_report_rows WHERE stamp>=#1/1/2005#"));
        refused("DoCmd.ApplyFilter \"NamedReportImported\"\nMe.FilterOn=False\nMe.RecordSource=\"named_report_other\"\nMe.FilterOn=True",3420);
        refused("DoCmd.ApplyFilter \"NonexistentReportFilter\"",3265);
        {
            AccessFormPreview report("Explicit replacement report",namedLayout,openCode("DoCmd.ApplyFilter \"NamedReportImported\"\nMe.RecordSource=\"named_report_other\"\nDoCmd.ApplyFilter WhereCondition:=\"id=2\""),db,nullptr,false,{},std::nullopt,0,-1,{},{},guard);
            verifyPdf(report,{"UNRELATED_ROW"},{"NAMED_FIRST","NAMED_SECOND","NAMED_THIRD"});assert(report.close());
        }
        assert(query.exec("SELECT COUNT(*) FROM named_report_rows")&&query.next()&&query.value(0).toInt()==3);query.finish();
        assert(query.exec("SELECT COUNT(*) FROM named_report_other")&&query.next()&&query.value(0).toInt()==1);query.finish();
        assert(query.exec("DELETE FROM _la_access_artifacts WHERE kind='query' AND name='NamedReportImported'"));
        assert(query.exec("DELETE FROM _la_objects WHERE kind='query' AND name='NamedReportNative'"));
        assert(query.exec("DROP TABLE named_report_rows")&&query.exec("DROP TABLE named_report_other"));
    }
    auto bandedSource=source;
    bandedSource.replace("Begin Section\nHeight =1500",R"BANDS(Begin FormHeader
Height =300
BackColor =65280
End
Begin PageHeader
Height =600
BackColor =16711680
Begin TextBox
Name ="PageTitle"
Top =150
End
End
Begin PageFooter
Height =450
BackColor =255
Begin TextBox
Name ="PageNumber"
Top =150
End
End
Begin FormFooter
Height =300
Begin TextBox
Name ="ReportSummary"
Top =150
End
End
Begin Section
Height =1500)BANDS");
    const auto bandedLayout=linaccess::parseAccessFormLayout(QString::fromUtf8(bandedSource));
    assert(bandedLayout.sectionHeights.value("PageHeader")==600);
    assert(bandedLayout.sectionHeights.value("PageFooter")==450);
    assert(bandedLayout.sectionOffsets.value("Section")==900);
    assert(bandedLayout.sectionOffsets.value("FormFooter")==2400);
    assert(bandedLayout.sectionOffsets.value("PageFooter")==2700 && bandedLayout.height==3150);
    {
        AccessFormPreview banded("banded report",bandedSource,{},db);
        const auto field=[&](const char* name) {
            auto* widget=banded.findChild<QLineEdit*>(QString("access-control-")+name);
            assert(widget); return widget;
        };
        assert(field("Name")->text()=="first" && field("Name")->isReadOnly());
        assert(field("PageTitle")->y()==30 && field("Name")->y()==60);
        assert(field("ReportSummary")->y()==170 && field("PageNumber")->y()==190);
        auto* canvas=banded.findChild<QWidget*>("access-form-canvas"); assert(canvas);
        const auto colors=canvas->grab().toImage();
        assert(colors.pixelColor(200,10)==QColor(Qt::green));
        assert(colors.pixelColor(200,30)==QColor(Qt::blue));
        assert(colors.pixelColor(200,100)==QColor(Qt::white));
        assert(colors.pixelColor(200,200)==QColor(Qt::red));

        QTemporaryDir output; assert(output.isValid());
        const auto single=output.filePath("single.pdf");
        // The summary extends outside its short section: do not silently clip it.
        assert(!banded.exportReportPdf(single));
        assert(field("Name")->text()=="first");
        auto pagedSource=bandedSource;
        pagedSource.replace("RecordSource =\"ranked\"","RecordSource =\"records\"");
        // These print-order/range fixtures require one whole detail per page.
        pagedSource.replace("Begin Section\nHeight =1500","Begin Section\nHeight =9000\nKeepTogether =-1");
        pagedSource.replace("Height =300","Height =600");
        pagedSource.replace("Name =\"Info\"\nTop", "Name =\"Info\"\nControlSource =\"=[id] * 10\"\nTop");
        pagedSource.replace("Name =\"ReportSummary\"\nTop", "Name =\"ReportSummary\"\nControlSource =\"=Sum([id])\"\nTop");
        pagedSource.replace("Name =\"PageNumber\"\nTop", "Name =\"PageNumber\"\nControlSource =\"=CStr([Page]) & Chr(47) & CStr([Pages])\"\nTop");
        AccessFormPreview paged("paged report",pagedSource,{},db);
        // PageHeader/PageFooter masks suppress real bands and force a footer page.
        auto bandOptionsSource=pagedSource;
        bandOptionsSource.replace("Begin FormHeader\nHeight =600",R"BAND(Begin FormHeader
Height =600
Begin Label
Name ="ReportHeaderMarker"
Caption ="RPT_HEAD"
Width =3000
Height =300
End)BAND");
        bandOptionsSource.replace("Name =\"PageTitle\"\nTop", "Name =\"PageTitle\"\nControlSource =\"=\"\"PAGE_HEAD\"\"\"\nTop");
        bandOptionsSource.replace("ControlSource =\"=Sum([id])\"", "ControlSource =\"=\"\"RPT_FOOT\"\"\"");
        bandOptionsSource.replace("ControlSource =\"=CStr([Page]) & Chr(47) & CStr([Pages])\"", "ControlSource =\"=\"\"PAGE_FOOT\"\" & CStr([Page]) & Chr(47) & CStr([Pages])\"");
        for(const auto& modes:std::vector<std::pair<int,int>>{{0,0},{1,1},{2,2},{3,3},{1,2},{2,1}}) {
            auto configured=bandOptionsSource;configured.replace("Begin Report\n","Begin Report\nPageHeader ="+QByteArray::number(modes.first)+"\nPageFooter ="+QByteArray::number(modes.second)+"\n");
            const auto parsed=linaccess::parseAccessFormLayout(QString::fromUtf8(configured));assert(parsed.reportPageHeader==modes.first && parsed.reportPageFooter==modes.second);
            AccessFormPreview bands("page band options",configured,{},db);const int expectedPages=((modes.first|modes.second)&2) ? 3 : 2;
            assert(bands.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==expectedPages);
            const auto bandPdf=output.filePath("page-bands.pdf");assert(bands.exportReportPdf(bandPdf));
            const auto textTool=QStandardPaths::findExecutable("pdftotext");
            if(!textTool.isEmpty()) {QProcess textReader;textReader.start(textTool,{"-layout",bandPdf,"-"});assert(textReader.waitForFinished(10000) && textReader.exitCode()==0);const auto text=QString::fromUtf8(textReader.readAllStandardOutput()).normalized(QString::NormalizationForm_KC);QStringList pages;for(const auto& page:text.split(QChar(12))) if(!page.trimmed().isEmpty()) pages.append(page);assert(pages.size()==expectedPages && pages.front().contains("RPT_HEAD") && pages.back().contains("RPT_FOOT"));
                assert(pages.front().contains("PAGE_HEAD")==!(modes.first&1));assert(pages.front().contains("PAGE_FOOT")==!(modes.second&1));
                assert(pages.back().contains("PAGE_HEAD")==!(modes.first&2));assert(pages.back().contains("PAGE_FOOT")==!(modes.second&2));
                assert(text.count("first")==1 && text.count("second")==1 && text.count("RPT_HEAD")==1 && text.count("RPT_FOOT")==1);
            }
            assert(bands.findChild<QLineEdit*>("access-control-Name")->text()=="first" && bands.close());
        }
        for(const auto* mode:{"-1","4","1.5","invalid"}) {auto invalid=pagedSource;invalid.replace("Begin Report\n",QByteArray("Begin Report\nPageHeader =")+mode+"\n");bool refused=false;try {linaccess::parseAccessFormLayout(QString::fromUtf8(invalid));}catch(const std::exception&) {refused=true;}assert(refused);}
        assert(query.exec("CREATE TABLE native_group_rows(outer_key TEXT,inner_key INTEGER,id INTEGER,value REAL)"));
        assert(query.exec("INSERT INTO native_group_rows VALUES(NULL,1,11,0.0001),(NULL,1,12,0.0002),('A',1,21,0.1001),('A',1,22,0.2002),('A',2,23,0.3003),('B',1,31,0.4004),('B',2,32,0.5005),('B',2,33,0.6006)"));query.finish();
        QJsonObject groupedDefinition{{"sql","SELECT outer_key,inner_key,'ROW' & id AS row_marker,CCur(value) AS amount FROM native_group_rows ORDER BY id DESC"},
            {"groups",QJsonArray{QJsonObject{{"field","outer_key"},{"descending",true},{"header",true},{"footer_expression",R"EXPR(="OUTER:" & CStr(Sum([amount])) & ":" & CStr(Count(*)))EXPR"}},
                QJsonObject{{"field","inner_key"},{"descending",false},{"header",true},{"footer_expression",R"EXPR(="INNER:" & CStr(Sum([amount])) & ":" & CStr(Count(*)))EXPR"}}}},
            {"footer_expression",R"EXPR(="REPORT:" & CStr(Sum([amount])) & ":" & CStr(Count(*)) & ":" & CStr(First([row_marker])) & ":" & CStr(Last([row_marker])))EXPR"}};
        groupedDefinition.insert("running_sum_field","amount");groupedDefinition.insert("running_sum_mode",1);
        for(const auto mode:QJsonArray{0,3,1.5,"1"}) {auto invalid=groupedDefinition;invalid.insert("running_sum_mode",mode);int code=0;try{(void)linaccess::nativeStoredReport("Invalid running group",invalid,db);}catch(const linaccess::VbaRuntimeError& failure){code=failure.number;}assert(code==5);}
        {auto invalid=groupedDefinition;invalid.remove("groups");int code=0;try{(void)linaccess::nativeStoredReport("Missing running group",invalid,db);}catch(const linaccess::VbaRuntimeError& failure){code=failure.number;}assert(code==3251);}
        const auto earlyDate=linaccess::vbaDateValue(linaccess::VbaValue::string("1899-12-29 06:00:00")),lateDate=linaccess::vbaDateValue(linaccess::VbaValue::string("1899-12-29 18:00:00"));assert(linaccess::nativeReportGroupCompare(earlyDate,lateDate)<0);
        const auto groupedPacket=linaccess::nativeStoredReport("Native nested grouping",groupedDefinition,db);
        const auto groupedLayout=linaccess::parseAccessFormLayout(QString::fromUtf8(groupedPacket.layout));assert(groupedLayout.reportGroups.size()==2 && groupedLayout.reportGroupSections.size()==4);
        AccessFormPreview grouped("Native nested grouping",groupedPacket.layout,{},db,nullptr,false,{},std::nullopt,0,-1,groupedPacket.recordSource);assert(grouped.hasDataSource());assert(grouped.findChild<QWidget*>("access-report-page-view")->property("la_report_pages_valid").toBool());
        auto* originalRow=grouped.findChild<QLineEdit*>("access-control-row_marker");assert(originalRow && originalRow->text()=="ROW33");
        const auto groupedPdf=output.filePath("nested-groups.pdf");assert(grouped.exportReportPdf(groupedPdf) && originalRow->text()=="ROW33");
        QFile groupedBytes(groupedPdf);assert(groupedBytes.open(QIODevice::ReadOnly));const auto previousGrouped=groupedBytes.readAll();groupedBytes.close();
        const auto groupTextTool=QStandardPaths::findExecutable("pdftotext");
        if(!groupTextTool.isEmpty()) {QProcess textReader;textReader.start(groupTextTool,{"-layout",groupedPdf,"-"});assert(textReader.waitForFinished(10000) && textReader.exitCode()==0);const auto text=QString::fromUtf8(textReader.readAllStandardOutput()).normalized(QString::NormalizationForm_KC);
            for(const auto* total:{"INNER:0.0003:2","INNER:0.3003:2","INNER:0.3003:1","INNER:0.4004:1","INNER:1.1011:2","OUTER:1.5015:3","OUTER:0.6006:3","OUTER:0.0003:2","REPORT:2.1024:8:ROW31:ROW11"}) assert(text.contains(total));
            const QRegularExpression prefixes(R"PREFIX((ROW[0-9]+)[ \t]+([0-9]+(?:\.[0-9]+)?))PREFIX");auto prefixMatches=prefixes.globalMatch(text);QStringList printedPrefixes;while(prefixMatches.hasNext()) {const auto match=prefixMatches.next();printedPrefixes.append(match.captured(1)+":"+match.captured(2));}
            assert(printedPrefixes==QStringList({"ROW31:0.4004","ROW33:0.6006","ROW32:1.1011","ROW22:0.2002","ROW21:0.3003","ROW23:0.3003","ROW12:0.0002","ROW11:0.0003"}));
            const QRegularExpression marker("ROW[0-9]+");auto matches=marker.globalMatch(text);QStringList rows;while(matches.hasNext()) rows.append(matches.next().captured());assert(rows.mid(0,8)==QStringList({"ROW31","ROW33","ROW32","ROW22","ROW21","ROW23","ROW12","ROW11"}));
        }
        const auto groupOwner=makePreviewFormObject(grouped);
        for(int index:{5,6,7,8}) {const auto section=groupOwner->member("Section",{linaccess::VbaValue::integer(index)}).object;assert(groupOwner->member("Section",{section->member("Name",{})}).object==section && section->member("Parent",{}).object==groupOwner);}
        const auto restoredSummary=makePreviewControlsObject(grouped)->member("Item",{linaccess::VbaValue::string("native_report_summary")}).object->member("Value",{});assert(restoredSummary.asText()=="REPORT:2.1024:8:ROW33:ROW11");assert(grouped.close());
        // A report title, two genuine group scopes and distinct row/total
        // markers make each requested page boundary independently visible.
        assert(query.exec("CREATE TABLE native_group_page_rows(group_key TEXT,marker TEXT,qty INTEGER)"));
        assert(query.exec("INSERT INTO native_group_page_rows VALUES('GAHEADER','AROW1',1),('GAHEADER','AROW2',2),('GBHEADER','BROW1',4),('GBHEADER','BROW2',5)"));query.finish();
        QJsonObject breakDefinition{{"sql","SELECT group_key,marker,qty FROM native_group_page_rows ORDER BY qty"},{"title","GROUP_TITLE"},{"groups",QJsonArray{QJsonObject{{"field","group_key"},{"header",true},{"footer_expression","=\"TOTAL_\" & CStr(Sum([qty]))"}}}}};
        QTimer::singleShot(0,[] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-report-group-designer");
            auto* table=dialog->findChild<QTableWidget*>("native-report-groups-list");assert(table&&table->rowCount()==1);
            auto* header=qobject_cast<QComboBox*>(table->cellWidget(0,10));auto* footer=qobject_cast<QComboBox*>(table->cellWidget(0,11));auto* repeat=qobject_cast<QCheckBox*>(table->cellWidget(0,4));assert(header&&footer&&repeat);
            header->setCurrentIndex(header->findData(1));footer->setCurrentIndex(footer->findData(2));repeat->setChecked(true);
            auto* ok=dialog->findChild<QDialogButtonBox*>("native-report-group-buttons")->button(QDialogButtonBox::Ok);ok->click();assert(dialog->isVisible());
            repeat->setChecked(false);ok->click();
        });
        auto breakGroups=linaccess::editNativeReportGroups(nullptr,db,breakDefinition.value("sql").toString(),breakDefinition.value("groups").toArray(),[]{});
        assert(breakGroups&&breakGroups->size()==1&&(*breakGroups)[0].toObject().value("header_force_new_page").toInt()==1&&(*breakGroups)[0].toObject().value("footer_force_new_page").toInt()==2);
        breakDefinition.insert("groups",*breakGroups);
        struct BreakCase {int head,foot,pages,aRows,bRows,aTotal,bTotal;};
        for(const auto flags:std::vector<BreakCase>{{0,0,1,0,0,0,0},{1,0,3,1,2,1,2},{2,0,3,1,2,1,2},{3,0,5,2,4,2,4},{0,1,3,0,1,1,2},{0,2,2,0,1,0,1},{0,3,4,0,2,1,3},{1,2,3,1,2,1,2}}) {
            auto definition=breakDefinition;auto groups=definition.value("groups").toArray();auto group=groups[0].toObject();group.insert("header_force_new_page",flags.head);group.insert("footer_force_new_page",flags.foot);groups[0]=group;definition.insert("groups",groups);
            const auto packet=linaccess::nativeStoredReport("Group page breaks",definition,db);
            const auto layout=linaccess::parseAccessFormLayout(QString::fromUtf8(packet.layout));assert(layout.reportGroupSections.size()==2);
            assert(layout.reportGroupSections[0].header&&layout.reportGroupSections[0].forceNewPage==flags.head&&!layout.reportGroupSections[1].header&&layout.reportGroupSections[1].forceNewPage==flags.foot);
            AccessFormPreview report("Group page breaks",packet.layout,{},db,nullptr,false,{},std::nullopt,0,-1,packet.recordSource);
            auto* preview=report.findChild<QPrintPreviewWidget*>("access-report-pages");assert(preview);
            if(preview->pageCount()!=flags.pages)std::cerr<<"Group break "<<flags.head<<"/"<<flags.foot<<" expected "<<flags.pages<<" got "<<preview->pageCount()<<std::endl;
            assert(preview->pageCount()==flags.pages);
            const auto pdf=output.filePath("group-breaks.pdf");assert(report.exportReportPdf(pdf));
            if(!groupTextTool.isEmpty()) {
                QProcess read;read.start(groupTextTool,{"-layout",pdf,"-"});assert(read.waitForFinished(10000)&&read.exitCode()==0);
                const auto text=QString::fromUtf8(read.readAllStandardOutput()).normalized(QString::NormalizationForm_KC);const auto pages=text.split(QChar(12));
                for(const auto* marker:{"AROW1","AROW2","BROW1","BROW2","TOTAL_3","TOTAL_9"}) assert(text.count(marker)==1);
                assert(pages[flags.aRows].contains("AROW1")&&pages[flags.aRows].contains("AROW2")&&pages[flags.bRows].contains("BROW1")&&pages[flags.bRows].contains("BROW2"));
                assert(pages[flags.aTotal].contains("TOTAL_3")&&pages[flags.bTotal].contains("TOTAL_9")&&pages[0].contains("GROUP_TITLE"));
            }
            const auto owner=makePreviewFormObject(report);const auto head=owner->member("Section",{linaccess::VbaValue::integer(5)}).object,foot=owner->member("Section",{linaccess::VbaValue::integer(6)}).object;
            assert(head->member("ForceNewPage",{}).asNumber()==flags.head&&foot->member("ForceNewPage",{}).asNumber()==flags.foot);
            if(!flags.head&&!flags.foot){
                head->assign("ForceNewPage",linaccess::VbaValue::integer(1));assert(preview->pageCount()==3);
                foot->assign("ForceNewPage",linaccess::VbaValue::integer(2));assert(preview->pageCount()==3&&foot->member("ForceNewPage",{}).asNumber()==2);
                int rejected=0;try{head->assign("RepeatSection",linaccess::VbaValue::logical(true));}catch(const linaccess::VbaRuntimeError& error){rejected=error.number;}assert(rejected==3251&&!head->member("RepeatSection",{}).boolean);
                head->assign("ForceNewPage",linaccess::VbaValue::integer(0));foot->assign("ForceNewPage",linaccess::VbaValue::integer(0));assert(preview->pageCount()==1);
            }
            assert(report.close());
        }
        {
            auto definition=breakDefinition;auto groups=definition.value("groups").toArray();auto group=groups[0].toObject();group.remove("header_force_new_page");group.remove("footer_force_new_page");groups[0]=group;definition.insert("groups",groups);
            const auto packet=linaccess::nativeStoredReport("Outer footer control break",definition,db);
            const auto original=linaccess::parseAccessFormLayout(QString::fromUtf8(packet.layout));assert(original.reportGroupSections.size()==2);
            const int height=original.sectionHeights.value(original.reportGroupSections[1].section);assert(height>0);
            auto source=packet.layout;const auto start=source.indexOf("Begin BreakFooter\n");assert(start>=0);source.insert(start+QByteArray("Begin BreakFooter\n").size(),"Begin PageBreak\nName =\"OuterHardBreak\"\nTop ="+QByteArray::number(height)+"\nEnd\n");
            // Marker is placed before the section's explicit BreakLevel and
            // height properties; its own Top must never alter section height.
            const auto parsed=linaccess::parseAccessFormLayout(QString::fromUtf8(source));assert(parsed.reportPageBreaks.size()==1&&parsed.reportPageBreaks[0].top==height&&parsed.reportGroupSections[1].forceNewPage==0&&parsed.sectionHeights.value(parsed.reportGroupSections[1].section)==height);
            AccessFormPreview hard("Outer footer control break",source,{},db,nullptr,false,{},std::nullopt,0,-1,packet.recordSource);
            const auto* preview=hard.findChild<QPrintPreviewWidget*>("access-report-pages");assert(preview&&preview->pageCount()==2);
            const auto hardPdf=output.filePath("outer-hard-break.pdf");assert(hard.exportReportPdf(hardPdf));
            auto owner=makePreviewFormObject(hard);assert(owner->member("Section",{linaccess::VbaValue::integer(6)}).object->member("ForceNewPage",{}).asNumber()==0);
            if(!groupTextTool.isEmpty()) {QProcess read;read.start(groupTextTool,{"-layout",hardPdf,"-"});assert(read.waitForFinished(10000)&&read.exitCode()==0);const auto pages=QString::fromUtf8(read.readAllStandardOutput()).split(QChar(12));assert(pages[0].contains("AROW1")&&pages[0].contains("AROW2")&&pages[0].contains("TOTAL_3")&&!pages[0].contains("BROW1")&&pages[1].contains("BROW1")&&pages[1].contains("BROW2")&&pages[1].contains("TOTAL_9"));}
            assert(hard.close());
            // The marker can lie just before the literal end only if
            // both coordinates are the same native output pixel and all
            // actual controls end before it in twips.
            int extended=height+15;while(qRound((extended-1)/15.0)!=qRound(extended/15.0))++extended;
            auto near=source;const auto heightAt=near.indexOf("Height ="+QByteArray::number(height)+"\n",start);assert(heightAt>=0);
            near.replace(heightAt,QByteArray("Height ="+QByteArray::number(height)+"\n").size(),"Height ="+QByteArray::number(extended)+"\n");
            near.replace("Top ="+QByteArray::number(height)+"\nEnd\n","Top ="+QByteArray::number(extended-1)+"\nEnd\n");
            AccessFormPreview adjacent("Same output pixel footer break",near,{},db,nullptr,false,{},std::nullopt,0,-1,packet.recordSource);
            assert(adjacent.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==2&&adjacent.exportReportPdf(output.filePath("same-pixel-break.pdf"))&&adjacent.close());
            auto unsupported=source;unsupported.replace("Top ="+QByteArray::number(height)+"\nEnd\n","Top ="+QByteArray::number(height-30)+"\nEnd\n");
            AccessFormPreview invalid("Inside footer control break",unsupported,{},db,nullptr,false,{},std::nullopt,0,-1,packet.recordSource);const auto badPdf=output.filePath("inside-break.pdf");assert(!invalid.exportReportPdf(badPdf)&&!QFileInfo::exists(badPdf)&&invalid.close());
        }
        {
            auto definition=breakDefinition;auto groups=definition.value("groups").toArray();auto group=groups[0].toObject();group.remove("header_force_new_page");group.remove("footer_force_new_page");groups[0]=group;definition.insert("groups",groups);
            const auto packet=linaccess::nativeStoredReport("Open event group breaks",definition,db);
            auto source=packet.layout;source.replace("Begin Report\n","Begin Report\nOnOpen =\"[Event Procedure]\"\n");
            const QByteArray code=R"VBA(Sub Report_Open(Cancel As Integer)
Me.Section(5).ForceNewPage = 1
Me.Section(6).ForceNewPage = 2
End Sub)VBA";
            AccessFormPreview report("Open event group breaks",source,code,db,nullptr,false,{},std::nullopt,0,-1,packet.recordSource);
            assert(report.eventResult("OnOpen")&&report.eventResult("OnOpen")->status==linaccess::VbaExecutionStatus::Completed);
            assert(report.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==3);
            assert(report.exportReportPdf(output.filePath("open-group-breaks.pdf"))&&report.close());
        }
        // Unsupported combinations and malformed or non-existent sections
        // fail rather than losing a user's requested page break.
        for(int variant=0;variant<4;++variant){
            auto definition=breakDefinition;auto groups=definition.value("groups").toArray();auto group=groups[0].toObject();
            if(variant==0)group.insert("keep_together",1);if(variant==1)group.insert("repeat_header",true);
            if(variant==2)group.insert("header",false);if(variant==3)group.insert("footer_force_new_page",4);
            groups[0]=group;definition.insert("groups",groups);bool refused=false;try{(void)linaccess::nativeStoredReport("Invalid group break",definition,db);}catch(const linaccess::VbaRuntimeError&){refused=true;}assert(refused);
        }
        // A report's screen-only control and invisible section must not
        // disclose their contents in actual PDF output. Print-only controls
        // remain present, and hidden details still contribute to aggregates.
        const QByteArray visibilitySource=R"REPORT(Begin Report
RecordSource ="native_group_page_rows"
Width =6000
Begin FormHeader
Height =600
Begin Label
Name ="TitleVisible"
Caption ="VISIBLE_TITLE"
Width =3000
Height =300
End
End
Begin PageHeader
Height =450
Visible =0
Begin Label
Name ="InvisiblePage"
Caption ="PAGE_SECRET"
Width =3000
Height =300
End
End
Begin Section
Height =1200
Begin TextBox
Name ="RowMarker"
ControlSource ="marker"
Width =1800
Height =300
End
Begin Label
Name ="ScreenMarker"
Caption ="SCREEN_SECRET"
DisplayWhen =2
Left =2000
Width =2800
Height =300
End
Begin Label
Name ="PrintMarker"
Caption ="PRINT_MARKER"
DisplayWhen =1
Top =350
Width =3000
Height =300
End
Begin Label
Name ="InvisibleControl"
Caption ="CONTROL_SECRET"
Visible =0
Top =700
Width =3000
Height =300
End
End
Begin FormFooter
Height =600
DisplayWhen =1
Begin TextBox
Name ="TotalMarker"
ControlSource ="=""TOTAL_"" & CStr(Sum([qty]))"
Width =3000
Height =300
End
End
Begin PageFooter
Height =450
Begin Label
Name ="PageFooterMarker"
Caption ="FOOT_MARKER"
Width =3000
Height =300
End
End
End)REPORT";
        const auto visibilityLayout=linaccess::parseAccessFormLayout(QString::fromUtf8(visibilitySource));
        assert(!visibilityLayout.sectionVisible.value("PageHeader",true)&&visibilityLayout.sectionDisplayWhen.value("FormFooter")==1);
        for(const auto& item:visibilityLayout.controls){if(item.name=="ScreenMarker")assert(item.displayWhen==2);if(item.name=="PrintMarker")assert(item.displayWhen==1);}
        AccessFormPreview visibleReport("Report section visibility",visibilitySource,{},db);
        const auto readPdf=[&](AccessFormPreview& report,const QString& name){
            const auto path=output.filePath(name);assert(report.exportReportPdf(path));QString text;
            if(!groupTextTool.isEmpty()){QProcess read;read.start(groupTextTool,{"-layout",path,"-"});assert(read.waitForFinished(10000)&&read.exitCode()==0);text=QString::fromUtf8(read.readAllStandardOutput()).normalized(QString::NormalizationForm_KC);}
            return text;
        };
        auto* screenWidget=visibleReport.findChild<QWidget*>("access-control-ScreenMarker");assert(screenWidget);const bool originalHidden=screenWidget->isHidden();
        const auto first=readPdf(visibleReport,"report-visibility.pdf");assert(screenWidget->isHidden()==originalHidden);
        if(!groupTextTool.isEmpty()){
            assert(first.count("PRINT_MARKER")==4&&first.contains("TOTAL_12")&&first.contains("VISIBLE_TITLE")&&first.contains("FOOT_MARKER"));
            assert(!first.contains("SCREEN_SECRET")&&!first.contains("PAGE_SECRET")&&!first.contains("CONTROL_SECRET"));
            for(const auto* row:{"AROW1","AROW2","BROW1","BROW2"})assert(first.count(row)==1);
        }
        auto visibilityControls=makePreviewControlsObject(visibleReport);auto screenControl=visibilityControls->member("Item",{linaccess::VbaValue::string("ScreenMarker")}).object;
        auto printControl=visibilityControls->member("Item",{linaccess::VbaValue::string("PrintMarker")}).object;
        assert(screenControl->member("DisplayWhen",{}).asNumber()==2&&printControl->member("DisplayWhen",{}).asNumber()==1);
        screenControl->assign("DisplayWhen",linaccess::VbaValue::integer(1));printControl->assign("DisplayWhen",linaccess::VbaValue::integer(2));
        auto* reportView=visibleReport.findChild<QWidget*>("access-report-page-view");assert(reportView&&reportView->property("la_report_pages_valid").toBool());
        const auto swapped=readPdf(visibleReport,"report-control-print-mode.pdf");
        if(!groupTextTool.isEmpty())assert(swapped.count("SCREEN_SECRET")==4&&!swapped.contains("PRINT_MARKER")&&swapped.contains("TOTAL_12"));
        screenControl->assign("Visible",linaccess::VbaValue::logical(false));assert(reportView->property("la_report_pages_valid").toBool());
        const auto hiddenPrint=readPdf(visibleReport,"report-control-visible-false.pdf");
        if(!groupTextTool.isEmpty())assert(!hiddenPrint.contains("SCREEN_SECRET")&&!hiddenPrint.contains("PRINT_MARKER")&&hiddenPrint.contains("TOTAL_12"));
        assert(!screenControl->member("Visible",{}).boolean);
        int invalidMode=0;try{screenControl->assign("DisplayWhen",linaccess::VbaValue::integer(3));}catch(const linaccess::VbaRuntimeError& error){invalidMode=error.number;}assert(invalidMode==5&&screenControl->member("DisplayWhen",{}).asNumber()==1);
        screenControl->assign("Visible",linaccess::VbaValue::logical(true));screenControl->assign("DisplayWhen",linaccess::VbaValue::integer(2));printControl->assign("DisplayWhen",linaccess::VbaValue::integer(1));
        auto visibilityOwner=makePreviewFormObject(visibleReport);auto pageHeader=visibilityOwner->member("Section",{linaccess::VbaValue::integer(3)}).object,detail=visibilityOwner->member("Section",{linaccess::VbaValue::integer(0)}).object;
        auto reportFooter=visibilityOwner->member("Section",{linaccess::VbaValue::integer(2)}).object;
        assert(!pageHeader->member("Visible",{}).boolean&&detail->member("Visible",{}).boolean&&reportFooter->member("DisplayWhen",{}).asNumber()==1);
        pageHeader->assign("Visible",linaccess::VbaValue::logical(true));detail->assign("Visible",linaccess::VbaValue::logical(false));
        int visibilityError=0;try{detail->assign("ForceNewPage",linaccess::VbaValue::integer(1));}catch(const linaccess::VbaRuntimeError& error){visibilityError=error.number;}assert(visibilityError==3251);
        const auto summaryOnly=readPdf(visibleReport,"report-summary-visible.pdf");
        if(!groupTextTool.isEmpty()){assert(summaryOnly.contains("TOTAL_12")&&summaryOnly.contains("PAGE_SECRET")&&summaryOnly.contains("VISIBLE_TITLE")&&!summaryOnly.contains("PRINT_MARKER"));for(const auto* row:{"AROW1","AROW2","BROW1","BROW2"})assert(!summaryOnly.contains(row));}
        detail->assign("Visible",linaccess::VbaValue::logical(true));reportFooter->assign("DisplayWhen",linaccess::VbaValue::integer(2));
        const auto noSummary=readPdf(visibleReport,"report-no-summary.pdf");
        if(!groupTextTool.isEmpty()){assert(!noSummary.contains("TOTAL_12")&&noSummary.count("PRINT_MARKER")==4&&!noSummary.contains("SCREEN_SECRET"));}
        assert(visibleReport.close());
        auto openVisibility=visibilitySource;openVisibility.replace("Begin Report\n","Begin Report\nOnOpen =\"[Event Procedure]\"\n");
        const QByteArray visibilityCode=R"VBA(Sub Report_Open(Cancel As Integer)
Me.Section(0).Visible = False
Me.Section(3).Visible = True
End Sub)VBA";
        AccessFormPreview hiddenDetails("Open event visibility",openVisibility,visibilityCode,db);
        assert(hiddenDetails.eventResult("OnOpen")&&hiddenDetails.eventResult("OnOpen")->status==linaccess::VbaExecutionStatus::Completed);
        const auto openText=readPdf(hiddenDetails,"report-open-visibility.pdf");if(!groupTextTool.isEmpty())assert(openText.contains("TOTAL_12")&&openText.contains("PAGE_SECRET")&&!openText.contains("AROW1")&&!openText.contains("PRINT_MARKER"));
        assert(hiddenDetails.close());
        const QByteArray modeCode=R"VBA(Sub Report_Open(Cancel As Integer)
Me.Controls("ScreenMarker").DisplayWhen = 1
Me.Controls("PrintMarker").DisplayWhen = 2
End Sub)VBA";
        AccessFormPreview controlOpen("Open event control modes",openVisibility,modeCode,db);
        assert(controlOpen.eventResult("OnOpen")&&controlOpen.eventResult("OnOpen")->status==linaccess::VbaExecutionStatus::Completed);
        const auto modeText=readPdf(controlOpen,"report-open-control-modes.pdf");if(!groupTextTool.isEmpty())assert(modeText.count("SCREEN_SECRET")==4&&!modeText.contains("PRINT_MARKER")&&modeText.contains("TOTAL_12"));
        assert(controlOpen.close());
        auto invalidDisplay=visibilitySource;invalidDisplay.replace("DisplayWhen =2","DisplayWhen =3");bool invalidRefused=false;try{(void)linaccess::parseAccessFormLayout(QString::fromUtf8(invalidDisplay));}catch(const std::exception&){invalidRefused=true;}assert(invalidRefused);
        auto unsupportedGrouped=groupedPacket.layout;unsupportedGrouped.replace("GroupOn =0","GroupOn =1");AccessFormPreview intervalGroup("Unsupported group interval",unsupportedGrouped,{},db,nullptr,false,{},std::nullopt,0,-1,groupedPacket.recordSource);assert(intervalGroup.hasDataSource());assert(!intervalGroup.exportReportPdf(groupedPdf));assert(groupedBytes.open(QIODevice::ReadOnly) && groupedBytes.readAll()==previousGrouped);groupedBytes.close();assert(intervalGroup.close());
        auto unprovenGrouped=groupedPacket.layout;unprovenGrouped.replace("GroupOn =0\n","");AccessFormPreview unprovenGroup("Unproven group metadata",unprovenGrouped,{},db,nullptr,false,{},std::nullopt,0,-1,groupedPacket.recordSource);assert(unprovenGroup.hasDataSource());assert(!unprovenGroup.exportReportPdf(groupedPdf) && unprovenGroup.close());
        // A genuine Report_Open may explicitly configure existing group levels.
        // No guessed source defaults, and no mutations from later procedures.
        auto runtimeGroupSource=unprovenGrouped;
        runtimeGroupSource.replace("Begin Report\n","Begin Report\nOnOpen =\"[Event Procedure]\"\n");
        const QByteArray runtimeGroupCode=R"VBA(Sub Report_Open(Cancel As Integer)
Me.GroupLevel(0).ControlSource = "[outer_key]"
Me.GroupLevel(0).SortOrder = False
Me.GroupLevel(0).GroupOn = 1
Me.GroupLevel(0).GroupInterval = 1
Me.GroupLevel(0).KeepTogether = 2
Me.GroupLevel(1).GroupOn = 0
End Sub)VBA";
        AccessFormPreview runtimeGroup("Runtime report groups",runtimeGroupSource,runtimeGroupCode,db,nullptr,false,{},std::nullopt,0,-1,groupedPacket.recordSource);
        assert(runtimeGroup.eventResult("OnOpen") && runtimeGroup.eventResult("OnOpen")->status==linaccess::VbaExecutionStatus::Completed);
        auto runtimeLevel=makePreviewFormObject(runtimeGroup)->member("GroupLevel",{linaccess::VbaValue::integer(0)}).object;
        assert(runtimeLevel->member("ControlSource",{}).asText()=="[outer_key]" && !runtimeLevel->member("SortOrder",{}).truthy());
        assert(runtimeLevel->member("GroupOn",{}).asNumber()==1 && runtimeLevel->member("GroupInterval",{}).asNumber()==1 && runtimeLevel->member("KeepTogether",{}).asNumber()==2);
        int writeError=0;try{runtimeLevel->assign("SortOrder",linaccess::VbaValue::logical(true));}catch(const linaccess::VbaRuntimeError& error){writeError=error.number;}
        assert(writeError==383 && !runtimeLevel->member("SortOrder",{}).truthy());
        const auto runtimeGroupPdf=output.filePath("runtime-group-configuration.pdf");assert(runtimeGroup.exportReportPdf(runtimeGroupPdf));
        if(!groupTextTool.isEmpty()) {QProcess reader;reader.start(groupTextTool,{"-layout",runtimeGroupPdf,"-"});assert(reader.waitForFinished(10000) && reader.exitCode()==0);
            const auto text=QString::fromUtf8(reader.readAllStandardOutput()).normalized(QString::NormalizationForm_KC);
            assert(text.contains("REPORT:2.1024:8:ROW12:ROW32"));
            const QRegularExpression marker("ROW[0-9]+");auto matches=marker.globalMatch(text);QStringList rows;while(matches.hasNext()) rows.append(matches.next().captured());
            assert(rows.mid(0,8)==QStringList({"ROW12","ROW11","ROW22","ROW21","ROW23","ROW31","ROW33","ROW32"}));
        }
        assert(runtimeGroup.close());
        const auto unchangedRuntimeLayout=linaccess::parseAccessFormLayout(QString::fromUtf8(runtimeGroupSource));assert(!unchangedRuntimeLayout.reportGroups[0].groupOn && unchangedRuntimeLayout.reportGroups[0].sortOrder.value());
        auto invalidCode=runtimeGroupCode;invalidCode.replace("GroupInterval = 1","GroupInterval = 0");
        AccessFormPreview invalidGroup("Runtime invalid group",runtimeGroupSource,invalidCode,db,nullptr,false,{},std::nullopt,0,-1,groupedPacket.recordSource);
        assert(invalidGroup.eventResult("OnOpen") && invalidGroup.eventResult("OnOpen")->errorNumber==5 && !invalidGroup.exportReportPdf(runtimeGroupPdf) && invalidGroup.close());
        // A design-export sidecar may recover omitted properties only for the
        // exact original source and database identity. Exercise the real print
        // path, then prove conflicting evidence never partially changes it.
        auto recoverySource=unprovenGrouped;
        recoverySource.replace("BreakLevel =0\n","");
        recoverySource.replace("Begin Report\n",QByteArray("Begin Report\nRecordSource =\"")+groupedPacket.recordSource.toUtf8()+"\"\n");
        const QString recoveryName="Report metadata recovery",origin=QString(64,'a');
        const auto reportHash=QString::fromLatin1(QCryptographicHash::hash(recoverySource,QCryptographicHash::Sha256).toHex());
        QJsonArray recoveredLevels;
        for(int i=0;i<10;++i) {
            QJsonObject item{{"index",i},{"status",i<groupedLayout.reportGroups.size()?"read":"unavailable"}};
            if(i<groupedLayout.reportGroups.size()) {
                const auto& group=groupedLayout.reportGroups[i];
                item.insert("control_source",*group.controlSource);item.insert("sort_order",*group.sortOrder);
                item.insert("group_header",*group.groupHeader);item.insert("group_footer",*group.groupFooter);
                item.insert("group_on",*group.groupOn);item.insert("group_interval",*group.groupInterval);
                item.insert("keep_together",*group.keepTogether);
            }
            recoveredLevels.append(item);
        }
        QJsonObject receipt{{"format","linaccess-access-report-groups-v1"},{"source_sha256",origin},
            {"report_sha256",reportHash},{"report_name",recoveryName},{"view","design"},{"levels",recoveredLevels}};
        const auto insertArtifact=[&](const QString& kind,const QString& status,const QString& format,const QByteArray& data) {
            assert(query.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes,source_sha256,status,format) VALUES(?,?,?,?,?,?)"));
            query.addBindValue(kind);query.addBindValue(recoveryName);query.addBindValue(data);query.addBindValue(origin);
            query.addBindValue(status);query.addBindValue(format);assert(query.exec());query.finish();
        };
        insertArtifact("report","source_only","access-saveastext",recoverySource);
        insertArtifact("report_metadata","metadata_only","access-report-design-metadata",QJsonDocument(receipt).toJson(QJsonDocument::Compact));
        auto recovered=linaccess::parseAccessFormLayout(QString::fromUtf8(recoverySource));
        assert(!recovered.reportGroups[0].groupOn && linaccess::recoverReportGroupMetadata(recovered,db,recoveryName,recoverySource));
        assert(recovered.reportGroups[0].groupOn==0 && recovered.reportGroups[1].groupOn==0);
        for(const auto& band:recovered.reportGroupSections)assert(band.levelProven);
        auto invalidBand=linaccess::parseAccessFormLayout(QString::fromUtf8(recoverySource));
        assert(!invalidBand.reportGroupSections.isEmpty());
        invalidBand.reportGroupSections[0].level=9;invalidBand.reportGroupSections[0].levelProven=true;
        assert(!linaccess::recoverReportGroupMetadata(invalidBand,db,recoveryName,recoverySource)&&!invalidBand.reportGroups[0].groupOn);
        auto ambiguousBands=linaccess::parseAccessFormLayout(QString::fromUtf8(recoverySource));
        for(auto& band:ambiguousBands.reportGroupSections)if(band.header)band.levelProven=false;
        assert(linaccess::recoverReportGroupMetadata(ambiguousBands,db,recoveryName,recoverySource));
        for(const auto& band:ambiguousBands.reportGroupSections)if(band.header)assert(!band.levelProven);

        // Equal report bytes from different original databases are still
        // ambiguous, even if only one origin has a matching metadata artifact.
        assert(query.exec("INSERT INTO _la_access_artifacts(kind,name,source_bytes,source_sha256,status,format) "
                          "SELECT kind,name,source_bytes,'another origin',status,format FROM _la_access_artifacts "
                          "WHERE kind='report' AND name='Report metadata recovery'"));query.finish();
        auto ambiguous=linaccess::parseAccessFormLayout(QString::fromUtf8(recoverySource));
        assert(!linaccess::recoverReportGroupMetadata(ambiguous,db,recoveryName,recoverySource) && !ambiguous.reportGroups[0].groupOn);
        assert(query.exec("DELETE FROM _la_access_artifacts WHERE kind='report' AND source_sha256='another origin'"));query.finish();
        const auto recoveredPdf=output.filePath("recovered-groups.pdf");
        AccessFormPreview recoveredReport(recoveryName,recoverySource,{},db);
        assert(recoveredReport.hasDataSource() && recoveredReport.exportReportPdf(recoveredPdf) && recoveredReport.close());
        auto updateReceipt=[&](const QJsonObject& changed) {
            assert(query.prepare("UPDATE _la_access_artifacts SET source_bytes=? WHERE kind='report_metadata' AND name=?"));
            query.addBindValue(QJsonDocument(changed).toJson(QJsonDocument::Compact));query.addBindValue(recoveryName);assert(query.exec());query.finish();
        };
        for(const auto field:{QString("report_sha256"),QString("source_sha256"),QString("report_name")}) {
            auto invalid=receipt;invalid.insert(field,"mismatch");updateReceipt(invalid);
            auto absent=linaccess::parseAccessFormLayout(QString::fromUtf8(recoverySource));
            assert(!linaccess::recoverReportGroupMetadata(absent,db,recoveryName,recoverySource) && !absent.reportGroups[0].groupOn);
        }
        auto conflicting=receipt;auto changedLevels=recoveredLevels;auto last=changedLevels[1].toObject();
        last.insert("sort_order",!*groupedLayout.reportGroups[1].sortOrder);changedLevels[1]=last;conflicting.insert("levels",changedLevels);updateReceipt(conflicting);
        auto absent=linaccess::parseAccessFormLayout(QString::fromUtf8(recoverySource));
        assert(!linaccess::recoverReportGroupMetadata(absent,db,recoveryName,recoverySource) && !absent.reportGroups[0].groupOn && !absent.reportGroups[1].groupOn);
        QFile recoveredFile(recoveredPdf);assert(recoveredFile.open(QIODevice::ReadOnly));const auto recoveredBytes=recoveredFile.readAll();recoveredFile.close();
        AccessFormPreview mismatchedReport(recoveryName,recoverySource,{},db);
        assert(!mismatchedReport.exportReportPdf(recoveredPdf) && mismatchedReport.close());
        assert(recoveredFile.open(QIODevice::ReadOnly) && recoveredFile.readAll()==recoveredBytes);recoveredFile.close();
        assert(query.exec("DELETE FROM _la_access_artifacts WHERE kind IN ('report_metadata','report') AND name='Report metadata recovery'"));query.finish();
        // Group keys are bucketed independently of the raw display values.
        // Verify both the real renderer/PDF and the sorted nested scopes.
        assert(query.exec("CREATE TABLE native_interval_rows(label TEXT,stamp DATETIME,id INTEGER)"));
        assert(query.exec("INSERT INTO native_interval_rows VALUES('Alpha','2025-01-31 23:59:59',1),('alpine','2025-01-01 00:00:00',2),('Albatross','2026-01-01 12:00:00',3),('Beta','1899-12-29 06:00:00',4),('beacon','1899-12-29 18:00:00',5),(NULL,NULL,6)"));query.finish();
        QJsonObject intervalDefinition{{"sql","SELECT label,stamp,id FROM native_interval_rows ORDER BY id DESC"},
            {"groups",QJsonArray{QJsonObject{{"field","label"},{"group_on",1},{"group_interval",2},{"footer_expression",R"EXPR(="PREFIX:" & CStr(Sum([id])) & ":" & CStr(Count(*)))EXPR"}},
                QJsonObject{{"field","stamp"},{"group_on",4},{"footer_expression",R"EXPR(="MONTH:" & CStr(Sum([id])) & ":" & CStr(Count(*)))EXPR"}}}}};
        // Open the same modal designer used by the desktop and verify a
        // persisted advanced group can be edited. Invalid mode/type must not save.
        QTimer::singleShot(0,[] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-report-group-designer");
            auto* table=dialog->findChild<QTableWidget*>("native-report-groups-list");assert(table && table->rowCount()==2);
            auto* field=qobject_cast<QComboBox*>(table->cellWidget(0,0));auto* mode=qobject_cast<QComboBox*>(table->cellWidget(0,5));auto* interval=qobject_cast<QSpinBox*>(table->cellWidget(0,6));
            assert(field->currentText()=="label" && mode->currentData().toInt()==1 && interval->value()==2);
            assert(qobject_cast<QComboBox*>(table->cellWidget(1,5))->currentData().toInt()==4);
            auto* ok=dialog->findChild<QDialogButtonBox*>("native-report-group-buttons")->button(QDialogButtonBox::Ok);
            field->setCurrentText("id");ok->click();assert(dialog->isVisible());
            field->setCurrentText("label");
            auto* keep=qobject_cast<QComboBox*>(table->cellWidget(0,7));assert(keep && keep->currentData().toInt()==0);
            keep->setCurrentIndex(keep->findData(2));ok->click();
        });
        auto editedGroups=linaccess::editNativeReportGroups(nullptr,db,intervalDefinition.value("sql").toString(),intervalDefinition.value("groups").toArray(),[]{});
        assert(editedGroups && (*editedGroups)[0].toObject().value("group_interval").toInt()==2 && (*editedGroups)[0].toObject().value("keep_together").toInt()==2);
        intervalDefinition.insert("groups",*editedGroups);
        const auto intervalPacket=linaccess::nativeStoredReport("Interval groups",intervalDefinition,db);
        const auto intervalLayout=linaccess::parseAccessFormLayout(QString::fromUtf8(intervalPacket.layout));
        assert(intervalLayout.reportGroups[0].groupOn==1 && intervalLayout.reportGroups[0].groupInterval==2 && intervalLayout.reportGroups[0].keepTogether==2 && intervalLayout.reportGroups[1].groupOn==4);
        AccessFormPreview bucketed("Interval groups",intervalPacket.layout,{},db,nullptr,false,{},std::nullopt,0,-1,intervalPacket.recordSource);
        const auto bucketPdf=output.filePath("interval-groups.pdf");
        assert(bucketed.hasDataSource());
        const auto groupData=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(intervalPacket.recordSource),{});
        const auto groupPlan=linaccess::nativeReportGrouping(intervalLayout,groupData.columns,groupData.types,groupData.rows,groupData.columnTypes);
        assert(groupPlan && groupPlan->order==QVector<int>({0,4,5,3,1,2}));
        assert(bucketed.exportReportPdf(bucketPdf));
        const auto textTool=QStandardPaths::findExecutable("pdftotext");
        if(!textTool.isEmpty()) {QProcess reader;reader.start(textTool,{"-layout",bucketPdf,"-"});assert(reader.waitForFinished(10000) && reader.exitCode()==0);
            const auto text=QString::fromUtf8(reader.readAllStandardOutput()).normalized(QString::NormalizationForm_KC);
            for(const auto* total:{"PREFIX:6:1","PREFIX:6:3","PREFIX:9:2","MONTH:3:2","MONTH:3:1","MONTH:9:2","MONTH:6:1"}) assert(text.contains(total));
        }
        assert(bucketed.findChild<QLineEdit*>("access-control-id")->text()=="6" && bucketed.close());
        const auto date=[](std::string value){return linaccess::vbaDateValue(linaccess::VbaValue::string(value));};
        const auto key=[](const linaccess::VbaValue& value,int mode,int interval){return linaccess::nativeReportGroupKey(value,mode,interval);};
        const auto same=[&](const std::string& a,const std::string& b,int mode,int interval){return linaccess::nativeReportGroupCompare(key(date(a),mode,interval),key(date(b),mode,interval))==0;};
        assert(same("2025-01-01","2025-12-31",2,1) && !same("2025-01-01","2026-01-01",2,1));
        assert(same("2025-01-01","2025-03-31",3,1) && !same("2025-03-31","2025-04-01",3,1));
        assert(same("1899-12-29 06:00:00","1899-12-29 18:00:00",6,1));
        assert(same("1899-12-29 06:00:00","1899-12-29 11:59:59",7,12) && !same("1899-12-29 11:59:59","1899-12-29 12:00:00",7,12));
        assert(same("1899-12-30 00:00:00","1899-12-30 00:14:59",8,15) && !same("1899-12-30 00:14:59","1899-12-30 00:15:00",8,15));
        assert(linaccess::nativeReportGroupCompare(key(date("1899-12-29 18:00:00"),7,1),key(date("1899-12-30 00:00:00"),7,1))<0);
        assert(key(linaccess::VbaValue{},1,2).kind==linaccess::VbaValue::Kind::Null);
        assert(key(linaccess::VbaValue::string("Ärger"),1,2).asText()=="Är");
        for(const auto& mode:std::vector<std::pair<int,int>>{{7,5},{8,7},{5,1},{9,2},{1,0},{4,2}}) {
            assert(!linaccess::nativeReportGroupModeSupported("DATETIME",mode.first,mode.second));
        }
        assert(!linaccess::nativeReportGroupModeSupported("INTEGER",1,2));
        // Numeric intervals use exact, zero-based bucket keys. The native
        // positive scope is deliberately distinct from an Access oracle.
        using linaccess::VbaValue;
        const auto numericKey=[&](const VbaValue& value,int interval){return key(value,9,interval);};
        assert(numericKey(VbaValue::integer(9),10).asText()=="0" && numericKey(VbaValue::integer(10),10).asText()=="1");
        assert(numericKey(VbaValue::currency(99999),10).asText()=="0" && numericKey(VbaValue::currency(100000),10).asText()=="1");
        assert(numericKey(VbaValue::currency(std::numeric_limits<std::int64_t>::max()),1).asText()=="922337203685477");
        assert(numericKey(linaccess::decimalLiteral("9.999999999999999999999999999"),10).asText()=="0");
        assert(numericKey(linaccess::decimalLiteral("79228162514264337593543950335"),10).asText()=="7922816251426433759354395033");
        assert(numericKey(VbaValue::numeric(9007199254740992.0),2).asText()=="4503599627370496");
        assert(numericKey(VbaValue{},10).kind==VbaValue::Kind::Null);
        for(const auto& invalid:{VbaValue::currency(-1),linaccess::decimalLiteral("-0.001"),VbaValue::numeric(1.5),VbaValue::logical(true)}) {
            int error=0;try {(void)numericKey(invalid,10);}catch(const linaccess::VbaRuntimeError& failure){error=failure.number;}assert(error==3251);
        }
        assert(!linaccess::nativeReportGroupModeSupported("REAL",9,10) && !linaccess::nativeReportGroupModeSupported("TEXT",9,10));
        assert(query.exec("CREATE TABLE native_numeric_intervals(id INTEGER,n INTEGER,amount CURRENCY_TICKS,precise DECIMAL_EXACT)"));
        assert(query.exec("CREATE TABLE IF NOT EXISTS _la_table_schema(table_name TEXT PRIMARY KEY,definition BLOB NOT NULL)"));
        assert(query.prepare("INSERT INTO _la_table_schema(table_name,definition) VALUES(?,?)"));
        query.addBindValue("native_numeric_intervals");
        query.addBindValue(QJsonDocument(QJsonArray{QJsonObject{{"name","precise"},{"source_type","DECIMAL"},{"source_precision",28},{"source_scale",26}}}).toJson(QJsonDocument::Compact));
        assert(query.exec());query.finish();
        const QStringList decimals{"0","9.99999999999999999999999999","10","19.99999999999999999999999999","20"};
        const int integers[]{0,9,10,19,20};const qlonglong amounts[]{0,99999,100000,199999,200000};
        for(int i=0;i<5;++i) {
            const auto bytes=linaccess::decimalSqlKey(linaccess::decimalLiteral(decimals[i].toStdString()));
            assert(query.prepare("INSERT INTO native_numeric_intervals VALUES(?,?,?,?)"));query.addBindValue(1<<i);query.addBindValue(integers[i]);query.addBindValue(amounts[i]);query.addBindValue(QByteArray(reinterpret_cast<const char*>(bytes.data()),static_cast<qsizetype>(bytes.size())));assert(query.exec());query.finish();
        }
        assert(query.exec("INSERT INTO native_numeric_intervals VALUES(32,NULL,NULL,NULL)"));query.finish();
        for(const QString field:{"n","amount","precise"}) {
            QJsonObject definition{{"sql","SELECT id,["+field+"] FROM native_numeric_intervals ORDER BY id DESC"},
                {"groups",QJsonArray{QJsonObject{{"field",field},{"group_on",9},{"group_interval",10},{"footer_expression",R"EXPR(="RANGE:" & CStr(Sum([id])) & ":" & CStr(Count(*)))EXPR"}}}},
                {"vba","Private Sub Report_Open(Cancel As Integer)\nMe.GroupLevel(0).GroupOn = 9\nMe.GroupLevel(0).GroupInterval = 10\nEnd Sub"}};
            QVector<QString> numericTypes;(void)linaccess::accessQueryColumns(db,linaccess::compileAccessQuery(definition.value("sql").toString()),&numericTypes);
            if(!linaccess::nativeReportGroupModeSupported(numericTypes.value(1),9,10)) std::cerr<<"Numeric interval synthetic prepared field "<<field.toStdString()<<" type "<<numericTypes.value(1).toStdString()<<"\n";
            assert(linaccess::nativeReportGroupModeSupported(numericTypes.value(1),9,10));
            QTimer::singleShot(0,[] {
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-report-group-designer");
                auto* table=dialog->findChild<QTableWidget*>("native-report-groups-list");
                auto* mode=qobject_cast<QComboBox*>(table->cellWidget(0,5));assert(mode->currentData().toInt()==9 && mode->currentText().contains("Zahlenintervall"));
                assert(qobject_cast<QSpinBox*>(table->cellWidget(0,6))->value()==10);
                dialog->findChild<QDialogButtonBox*>("native-report-group-buttons")->button(QDialogButtonBox::Ok)->click();
                if(dialog->isVisible()) {for(auto* label:dialog->findChildren<QLabel*>()) std::cerr<<"Numeric interval synthetic designer label: "<<label->text().toStdString()<<"\n";}
                assert(!dialog->isVisible());
            });
            const auto groups=linaccess::editNativeReportGroups(nullptr,db,definition.value("sql").toString(),definition.value("groups").toArray(),[]{});
            assert(groups && groups->size()==1);definition.insert("groups",*groups);
            auto packet=linaccess::nativeStoredReport("Numeric "+field,definition,db);
            auto layout=linaccess::parseAccessFormLayout(QString::fromUtf8(packet.layout));assert(layout.reportGroups[0].groupOn==9);
            const auto data=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(packet.recordSource),{});
            const auto plan=linaccess::nativeReportGrouping(layout,data.columns,data.types,data.rows,data.columnTypes);
            assert(plan && plan->order==QVector<int>({0,4,5,2,3,1}));
            assert((plan->ranges[0]==QVector<QPair<int,int>>({{0,1},{1,3},{1,3},{3,5},{3,5},{5,6}})));
            AccessFormPreview report("Numeric "+field,packet.layout,packet.code,db,nullptr,false,{},std::nullopt,0,-1,packet.recordSource);
            assert(report.hasDataSource() && report.eventResult("OnOpen") && report.eventResult("OnOpen")->status==linaccess::VbaExecutionStatus::Completed);
            const auto pdf=output.filePath("numeric-"+field+".pdf");assert(report.exportReportPdf(pdf));
            if(!textTool.isEmpty()) {QProcess reader;reader.start(textTool,{"-layout",pdf,"-"});assert(reader.waitForFinished(10000) && reader.exitCode()==0);const auto text=QString::fromUtf8(reader.readAllStandardOutput());for(const auto* total:{"RANGE:32:1","RANGE:3:2","RANGE:12:2","RANGE:16:1"}) assert(text.contains(total));}
            assert(report.close());
            if(field=="n") {
                assert(query.exec("INSERT INTO native_numeric_intervals VALUES(64,-1,NULL,NULL)"));query.finish();
                QFile prior(pdf);assert(prior.open(QIODevice::ReadOnly));const auto bytes=prior.readAll();prior.close();
                AccessFormPreview negative("Negative numeric",packet.layout,packet.code,db,nullptr,false,{},std::nullopt,0,-1,packet.recordSource);
                assert(!negative.exportReportPdf(pdf));assert(prior.open(QIODevice::ReadOnly) && prior.readAll()==bytes);prior.close();assert(negative.close());
                assert(query.exec("DELETE FROM native_numeric_intervals WHERE id=64"));query.finish();
            }
        }
        // Preserve the full Decimal value through formatted Min and Last,
        // including a distinction below binary Double precision.
        for(const auto& expression:{QString("=Min([precise])"),QString("=Last([precise])")}) {
            QJsonObject definition{{"sql","SELECT id,precise FROM native_numeric_intervals WHERE id IN (2,4) ORDER BY id DESC"},
                {"footer_expression",expression},{"footer_format","0.00000000000000000000000000"}};
            const auto packet=linaccess::nativeStoredReport("Exact decimal footer",definition,db);
            AccessFormPreview report(packet.name,packet.layout,packet.code,db,nullptr,false,{}, {},0,-1,packet.recordSource);
            const auto value=makePreviewControlsObject(report)->member("Item",{VbaValue::string("native_report_summary")}).object->member("Value",{});
            assert(value.kind==VbaValue::Kind::Decimal&&value.asText()=="9.99999999999999999999999999");
            const auto pdf=output.filePath("exact-decimal-footer.pdf");assert(report.exportReportPdf(pdf));
            if(!textTool.isEmpty()){QProcess text;text.start(textTool,{"-layout",pdf,"-"});assert(text.waitForFinished(10000)&&text.exitCode()==0);assert(QString::fromUtf8(text.readAllStandardOutput()).contains("9.99999999999999999999999999"));}
            assert(report.close());
        }
        assert(query.exec("DELETE FROM _la_table_schema WHERE table_name='native_numeric_intervals'") && query.exec("DROP TABLE native_numeric_intervals"));query.finish();
        // Week grouping has an explicitly documented Sunday-Saturday origin
        // only with US DateGrouping. Locale/unproven and multiweek cases do
        // not become a guessed receipt layout.
        assert(linaccess::nativeReportGroupModeSupported("DATETIME",5,1,0));
        assert(!linaccess::nativeReportGroupModeSupported("DATETIME",5,1,1) && !linaccess::nativeReportGroupModeSupported("DATETIME",5,2,0));
        assert(query.exec("CREATE TABLE native_week_rows(stamp DATETIME,id INTEGER)"));
        assert(query.exec("INSERT INTO native_week_rows VALUES('2026-01-04 00:00:00',1),('2026-01-10 23:59:59',2),('2026-01-11 00:00:00',3),('2026-01-17 12:00:00',4),(NULL,5)"));query.finish();
        QJsonObject weekDefinition{{"sql","SELECT stamp,id FROM native_week_rows ORDER BY id DESC"},{"date_grouping",0},
            {"groups",QJsonArray{QJsonObject{{"field","stamp"},{"group_on",5},{"group_interval",1},{"footer_expression",R"EXPR(="WEEK:" & CStr(Sum([id])) & ":" & CStr(Count(*)))EXPR"}}}},
            {"vba","Private Sub Report_Open(Cancel As Integer)\nMe.DateGrouping = 0\nIf VarType(Me.DateGrouping) <> vbByte Then Err.Raise 5\nEnd Sub\n"}};
        QTimer::singleShot(0,[] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-report-group-designer");auto* table=dialog->findChild<QTableWidget*>("native-report-groups-list");auto* mode=qobject_cast<QComboBox*>(table->cellWidget(0,5));assert(mode->currentData().toInt()==5 && mode->currentText().contains("Woche"));dialog->findChild<QDialogButtonBox*>("native-report-group-buttons")->button(QDialogButtonBox::Ok)->click();});
        auto editedWeek=linaccess::editNativeReportGroups(nullptr,db,weekDefinition.value("sql").toString(),weekDefinition.value("groups").toArray(),[]{},0);assert(editedWeek && editedWeek->size()==1);weekDefinition.insert("groups",*editedWeek);
        const auto weekPacket=linaccess::nativeStoredReport("Week groups",weekDefinition,db);const auto weekLayout=linaccess::parseAccessFormLayout(QString::fromUtf8(weekPacket.layout));assert(weekLayout.reportDateGrouping==0 && weekLayout.reportGroups[0].groupOn==5);
        auto runtimeWeekLayout=weekPacket.layout;runtimeWeekLayout.replace("DateGrouping =0\n","");
        assert(!linaccess::parseAccessFormLayout(QString::fromUtf8(runtimeWeekLayout)).reportDateGrouping);
        AccessFormPreview week("Week groups",runtimeWeekLayout,weekPacket.code,db,nullptr,false,{},std::nullopt,0,-1,weekPacket.recordSource);assert(week.hasDataSource());
        if(!week.eventResult("OnOpen") || week.eventResult("OnOpen")->status!=linaccess::VbaExecutionStatus::Completed) {
            if(const auto result=week.eventResult("OnOpen")) std::cerr<<"Synthetic Week Report_Open error "<<result->errorNumber<<" line "<<result->line<<": "<<result->explanation<<"\n";
            else std::cerr<<"Synthetic Week Report_Open not bound\n";
        }
        assert(week.eventResult("OnOpen") && week.eventResult("OnOpen")->status==linaccess::VbaExecutionStatus::Completed);
        auto weekObject=makePreviewFormObject(week);assert(weekObject->member("DateGrouping",{}).asNumber()==0 && weekObject->member("DateGrouping",{}).numericType==linaccess::VbaValue::NumericType::Byte);
        int weekError=0;try {weekObject->assign("DateGrouping",linaccess::VbaValue::integer(1));}catch(const linaccess::VbaRuntimeError& error){weekError=error.number;}assert(weekError==383);
        const auto weekPdf=output.filePath("week-groups.pdf");assert(week.exportReportPdf(weekPdf));
        if(!textTool.isEmpty()) {QProcess reader;reader.start(textTool,{"-layout",weekPdf,"-"});assert(reader.waitForFinished(10000) && reader.exitCode()==0);const auto text=QString::fromUtf8(reader.readAllStandardOutput());for(const auto* total:{"WEEK:3:2","WEEK:7:2","WEEK:5:1"}) assert(text.contains(total));}
        assert(week.close());
        auto systemWeek=runtimeWeekLayout;systemWeek.replace("OnOpen =\"[Event Procedure]\"\n","");systemWeek.replace("Begin Report\n","Begin Report\nDateGrouping =1\n");
        AccessFormPreview unverifiedWeek("Unverified locale week",systemWeek,{},db,nullptr,false,{},std::nullopt,0,-1,weekPacket.recordSource);assert(unverifiedWeek.hasDataSource());QFile previousWeek(weekPdf);assert(previousWeek.open(QIODevice::ReadOnly));const auto weekBytes=previousWeek.readAll();previousWeek.close();assert(!unverifiedWeek.exportReportPdf(weekPdf));assert(previousWeek.open(QIODevice::ReadOnly) && previousWeek.readAll()==weekBytes);previousWeek.close();assert(unverifiedWeek.close());
        weekError=0;try {(void)linaccess::nativeReportGroupKey(date("2026-01-01"),5,1,0);}catch(const linaccess::VbaRuntimeError& error){weekError=error.number;}assert(weekError==3251);
        // Position a fixed-size group near a page boundary. Page dimensions
        // come from the same printer geometry as the renderer.
        QPrinter sizingPrinter(QPrinter::HighResolution);
        sizingPrinter.setOutputFormat(QPrinter::PdfFormat);
        const int pagePixels=qFloor(sizingPrinter.pageRect(QPrinter::DevicePixel).height()/(sizingPrinter.logicalDpiY()/96.0));
        assert(pagePixels>650);
        assert(query.exec("CREATE TABLE native_keep_group(id INTEGER,grp TEXT)"));
        assert(query.exec("INSERT INTO native_keep_group VALUES(1,'KEEP'),(2,'KEEP'),(3,'KEEP'),(4,'KEEP'),(5,'KEEP'),(6,'KEEP'),(7,'KEEP')"));query.finish();
        const auto groupPages=[&](int keep,int remaining,int records) {
            const QJsonObject definition{{"sql",QString("SELECT grp,'KEEP_ROW' & id AS row_marker FROM native_keep_group WHERE id<=%1 ORDER BY id").arg(records)},
                {"groups",QJsonArray{QJsonObject{{"field","grp"},{"keep_together",keep},{"footer_expression",R"EXPR(="KEEP_END:" & CStr(Count(*)))EXPR"}}}}};
            auto packet=linaccess::nativeStoredReport("Keep group",definition,db);
            packet.layout.replace("Begin FormHeader\nHeight =600","Begin FormHeader\nHeight ="+QByteArray::number((pagePixels-30-24-remaining)*15));
            // Isolate group-level keep behavior with the detail section explicitly kept together.
            packet.layout.replace("Begin Section\nHeight =360","Begin Section\nHeight =3000\nKeepTogether =-1");
            packet.layout.replace("Name =\"native_group_header_0\"\nControlSource =\"[grp]\"","Name =\"native_group_header_0\"\nControlSource =\"=\"\"KEEP_HEAD\"\"\"");
            const auto groupLayout=linaccess::parseAccessFormLayout(QString::fromUtf8(packet.layout));
            assert(groupLayout.reportGroups[0].keepTogether==keep);
            AccessFormPreview preview("Keep group",packet.layout,{},db,nullptr,false,{},std::nullopt,0,-1,packet.recordSource);
            const auto pdf=output.filePath("keep-group.pdf");assert(preview.hasDataSource() && preview.exportReportPdf(pdf));
            assert(preview.findChild<QLineEdit*>("access-control-row_marker")->text()=="KEEP_ROW1");
            assert(preview.close());
            QStringList result;
            if(!textTool.isEmpty()) {QProcess reader;reader.start(textTool,{"-layout",pdf,"-"});assert(reader.waitForFinished(10000) && reader.exitCode()==0);
                for(const auto& page:QString::fromUtf8(reader.readAllStandardOutput()).normalized(QString::NormalizationForm_KC).split(QChar(12)))
                    if(!page.trimmed().isEmpty()) result.append(page);
                assert(result.size()>=2);
                for(int id=1;id<=records;++id) assert(result.join(' ').count(QString("KEEP_ROW%1").arg(id))==1);
                assert(result.join(' ').count("KEEP_HEAD")==1 && result.join(' ').count("KEEP_END:")==1);
            }
            return result;
        };
        const auto loosePages=groupPages(0,100,2),firstPages=groupPages(2,100,2);
        const auto splitPages=groupPages(0,350,2),wholePages=groupPages(1,350,2);
        const auto oversizedPages=groupPages(1,350,7);
        if(!textTool.isEmpty()) {
            assert(loosePages[0].contains("KEEP_HEAD") && !loosePages[0].contains("KEEP_ROW1"));
            assert(!firstPages[0].contains("KEEP_HEAD") && firstPages[1].contains("KEEP_HEAD") && firstPages[1].contains("KEEP_ROW1"));
            assert(splitPages[0].contains("KEEP_ROW1") && !splitPages[0].contains("KEEP_ROW2"));
            assert(!wholePages[0].contains("KEEP_HEAD") && wholePages[1].contains("KEEP_ROW1") && wholePages[1].contains("KEEP_ROW2") && wholePages[1].contains("KEEP_END:2"));
            assert(oversizedPages[0].contains("KEEP_ROW1") && oversizedPages.join(' ').contains("KEEP_END:7"));
        }
        const QJsonObject nestedKeep{{"sql","SELECT grp,grp & ' INNER' AS nested,'KEEP_ROW' & id AS row_marker FROM native_keep_group WHERE id<=2 ORDER BY id"},
            {"groups",QJsonArray{QJsonObject{{"field","grp"}},QJsonObject{{"field","nested"},{"keep_together",2}}}}};
        auto nestedKeepPacket=linaccess::nativeStoredReport("Nested keep",nestedKeep,db);
        nestedKeepPacket.layout.replace("Begin FormHeader\nHeight =600","Begin FormHeader\nHeight ="+QByteArray::number((pagePixels-30-24-100)*15));
        nestedKeepPacket.layout.replace("Begin Section\nHeight =360","Begin Section\nHeight =3000");
        nestedKeepPacket.layout.replace("Name =\"native_group_header_0\"\nControlSource =\"[grp]\"","Name =\"native_group_header_0\"\nControlSource =\"=\"\"OUTER_HEAD\"\"\"");
        nestedKeepPacket.layout.replace("Name =\"native_group_header_1\"\nControlSource =\"[nested]\"","Name =\"native_group_header_1\"\nControlSource =\"=\"\"INNER_HEAD\"\"\"");
        AccessFormPreview nestedKeepPreview("Nested keep",nestedKeepPacket.layout,{},db,nullptr,false,{},std::nullopt,0,-1,nestedKeepPacket.recordSource);
        const auto nestedKeepPdf=output.filePath("nested-keep.pdf");assert(nestedKeepPreview.hasDataSource() && nestedKeepPreview.exportReportPdf(nestedKeepPdf));
        if(!textTool.isEmpty()) {QProcess reader;reader.start(textTool,{"-layout",nestedKeepPdf,"-"});assert(reader.waitForFinished(10000) && reader.exitCode()==0);
            const auto pages=QString::fromUtf8(reader.readAllStandardOutput()).normalized(QString::NormalizationForm_KC).split(QChar(12));
            assert(pages.size()>=2 && !pages[0].contains("OUTER_HEAD") && !pages[0].contains("INNER_HEAD"));
            assert(pages[1].contains("OUTER_HEAD") && pages[1].contains("INNER_HEAD") && pages[1].contains("KEEP_ROW1"));
        }
        assert(nestedKeepPreview.close());
        // Conflicting detail-level page-break precedence remains guarded.
        auto explicitBreak=nestedKeep;explicitBreak.insert("detail_force_new_page",2);
        const auto explicitPacket=linaccess::nativeStoredReport("Break and keep",explicitBreak,db);
        AccessFormPreview explicitPreview("Break and keep",explicitPacket.layout,{},db,nullptr,false,{},std::nullopt,0,-1,explicitPacket.recordSource);
        assert(explicitPreview.hasDataSource() && !explicitPreview.exportReportPdf(output.filePath("unproven-break.pdf")) && explicitPreview.close());
        const QByteArray repeatCode=R"VBA(Public Sub ToggleHeader()
If acGroupLevel1Header<>5 Or acGroupLevel1Footer<>6 Or acGroupLevel2Header<>7 Or acGroupLevel2Footer<>8 Then Err.Raise 5
Dim section As Access.Section
Set section=Me.Section(acGroupLevel1Header)
If Not TypeOf section Is Access.Section Then Err.Raise 5
section.RepeatSection=Not section.RepeatSection
End Sub
)VBA";
        for(const bool repeat:{false,true}) {
            const QJsonObject repeatDefinition{{"sql","SELECT 'GROUP_REPEAT_MARK' AS group_key,'ITEM' & id AS row_marker FROM native_group_rows WHERE outer_key='B' ORDER BY id"},
                {"groups",QJsonArray{QJsonObject{{"field","group_key"},{"header",true},{"repeat_header",repeat}}}}, {"detail_force_new_page",2}};
            const auto repeatPacket=linaccess::nativeStoredReport("Native repeating group",repeatDefinition,db);
            const auto repeatLayout=linaccess::parseAccessFormLayout(QString::fromUtf8(repeatPacket.layout));assert(repeatLayout.reportGroupSections.size()==1 && repeatLayout.reportGroupSections.front().repeatHeader==repeat);
            AccessFormPreview repeated("Native repeating group",repeatPacket.layout,repeatCode,db,nullptr,false,{},std::nullopt,0,-1,repeatPacket.recordSource);
            assert(repeated.hasDataSource() && repeated.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==3);
            const auto repeatPdf=output.filePath("repeat-groups.pdf");assert(repeated.exportReportPdf(repeatPdf));
            if(!groupTextTool.isEmpty()) {
                QProcess reader;reader.start(groupTextTool,{"-layout",repeatPdf,"-"});assert(reader.waitForFinished(10000) && reader.exitCode()==0);const auto text=QString::fromUtf8(reader.readAllStandardOutput());QStringList pages;
                for(const auto& page:text.split(QChar(12))) if(!page.trimmed().isEmpty()) pages.append(page);assert(pages.size()==3);
                for(int page=0;page<3;++page) {assert(pages[page].contains("ITEM"+QString::number(31+page)));assert(pages[page].count("GROUP_REPEAT_MARK")==((page==0 || repeat) ? 2 : 1));}
            }
            assert(repeated.findChild<QLineEdit*>("access-control-row_marker")->text()=="ITEM31");
            const auto owner=makePreviewFormObject(repeated);const auto section=owner->member("Section",{linaccess::VbaValue::integer(5)}).object;
            const auto sectionName=section->member("Name",{}).asText();assert(owner->member("Section",{linaccess::VbaValue::string(sectionName)}).object==section);
            assert(section->member("RepeatSection",{}).kind==linaccess::VbaValue::Kind::Boolean && section->member("RepeatSection",{}).boolean==repeat);
            std::vector<linaccess::VbaValue> toggleArguments;const auto toggled=repeated.executeProcedure("ToggleHeader",toggleArguments);assert(toggled.status==linaccess::VbaExecutionStatus::Completed && section->member("RepeatSection",{}).boolean==!repeat);
            section->assign("RepeatSection",linaccess::VbaValue::logical(repeat));int nullCode=0;try{section->assign("RepeatSection",linaccess::VbaValue{});}catch(const linaccess::VbaRuntimeError& failure){nullCode=failure.number;}assert(nullCode==94 && section->member("RepeatSection",{}).boolean==repeat);
            assert(repeated.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==3 && repeated.close());int closedCode=0;try{(void)section->member("RepeatSection",{});}catch(const linaccess::VbaRuntimeError& failure){closedCode=failure.number;}assert(closedCode==2450);

            if(repeat) {
                auto unsupported=repeatPacket.layout;const int begin=unsupported.indexOf("Begin BreakHeader"),end=unsupported.indexOf("Begin Section",begin);assert(begin>=0 && end>begin);auto header=unsupported.mid(begin,end-begin);header.replace("ControlSource =\"[group_key]\"","ControlSource =\"[row_marker]\"");unsupported.replace(begin,end-begin,header);assert(unsupported!=repeatPacket.layout);
                AccessFormPreview unproven("Unproven repeated header",unsupported,{},db,nullptr,false,{},std::nullopt,0,-1,repeatPacket.recordSource);
                QFile prior(repeatPdf);assert(prior.open(QIODevice::ReadOnly));const auto before=prior.readAll();prior.close();assert(!unproven.exportReportPdf(repeatPdf));assert(prior.open(QIODevice::ReadOnly) && prior.readAll()==before);prior.close();
                const auto badHeader=makePreviewFormObject(unproven)->member("Section",{linaccess::VbaValue::integer(5)}).object;badHeader->assign("RepeatSection",linaccess::VbaValue::logical(false));int unsupportedCode=0;try{badHeader->assign("RepeatSection",linaccess::VbaValue::logical(true));}catch(const linaccess::VbaRuntimeError& failure){unsupportedCode=failure.number;}assert(unsupportedCode==3251 && !badHeader->member("RepeatSection",{}).boolean);assert(unproven.close());
                auto invalid=repeatDefinition;auto groups=invalid["groups"].toArray();auto group=groups[0].toObject();group.insert("header",false);groups[0]=group;invalid.insert("groups",groups);int code=0;try{(void)linaccess::nativeStoredReport("Invalid repeat",invalid,db);}catch(const linaccess::VbaRuntimeError& failure){code=failure.number;}assert(code==5);
            }
        }
        auto* reportPages=paged.findChild<QPrintPreviewWidget*>("access-report-pages");
        auto* reportTabs=paged.findChild<QTabWidget*>("access-report-view-tabs");
        auto* pageNumber=paged.findChild<QSpinBox*>("access-report-page-number");
        assert(reportPages && reportPages->pageCount()==2 && reportTabs && reportTabs->currentIndex()==0 && pageNumber);
        pageNumber->setValue(2);
        assert(reportPages->currentPage()==2 && makePreviewFormObject(paged)->member("Page",{}).asNumber()==2);
        assert(makePreviewFormObject(paged)->member("Pages",{}).asNumber()==2);
        pageNumber->setValue(1);
        paged.show(); QApplication::setActiveWindow(&paged);
        auto* navigationSurface=reportPages->findChild<QGraphicsView*>(); assert(navigationSurface);
        navigationSurface->setFocus(); QApplication::processEvents();
        QTest::keyClick(navigationSurface,Qt::Key_F5);
        assert(pageNumber==QApplication::focusWidget() || pageNumber->isAncestorOf(QApplication::focusWidget()));
        auto* pageEditor=pageNumber->findChild<QLineEdit*>(); assert(pageEditor);
        QTest::keyClicks(pageEditor,"2"); assert(reportPages->currentPage()==1);
        QTest::keyClick(pageEditor,Qt::Key_Return); assert(reportPages->currentPage()==2);
        navigationSurface->setFocus(); QApplication::processEvents();
        QTest::keyClick(navigationSurface,Qt::Key_PageUp); assert(reportPages->currentPage()==1);
        QTest::keyClick(navigationSurface,Qt::Key_PageDown); assert(reportPages->currentPage()==2);
        QTest::keyClick(navigationSurface,Qt::Key_Up); assert(reportPages->currentPage()==1);
        QTest::keyClick(navigationSurface,Qt::Key_Down); assert(reportPages->currentPage()==2);
        QTest::keyClick(navigationSurface,Qt::Key_Z); QApplication::processEvents();
        assert(reportPages->zoomMode()==QPrintPreviewWidget::CustomZoom && qAbs(reportPages->zoomFactor()-1.0)<0.001);
        QTest::keyClick(navigationSurface,Qt::Key_Z); QApplication::processEvents();
        assert(reportPages->zoomMode()==QPrintPreviewWidget::FitInView);
        pageNumber->setValue(1); paged.hide();
        const auto document=output.filePath("records.pdf");
        assert(paged.exportReportPdf(document));
        QFile pdf(document); assert(pdf.open(QIODevice::ReadOnly));
        const auto bytes=pdf.readAll();
        const QRegularExpression pagePattern("/Type\\s*/Page(?:\\s|/|>)");
        auto pages=pagePattern.globalMatch(QString::fromLatin1(bytes));
        int pageCount=0; while(pages.hasNext()) { pages.next(); ++pageCount; }
        assert(pageCount==2);
        const auto reader=QStandardPaths::findExecutable("pdftotext");
        if (!reader.isEmpty()) {
            QProcess textReader; textReader.start(reader,{"-layout",document,"-"});
            assert(textReader.waitForFinished(10000) && textReader.exitCode()==0);
            const auto text=QString::fromUtf8(textReader.readAllStandardOutput())
                .normalized(QString::NormalizationForm_KC);
            assert(text.count("first")==1 && text.count("second")==1);
            assert(text.indexOf("first")<text.indexOf("second"));
            assert(text.contains("10") && text.contains("20") && text.contains("3"));
            assert(text.count("1/2")==1 && text.count("2/2")==1);
        }

        assert(paged.findChild<QLineEdit*>("access-control-Name")->text()=="first");
        auto* previewAction=paged.findChild<QAction*>("access-report-preview");
        assert(previewAction && paged.findChild<QAction*>("access-report-print"));
        bool previewChecked=false;
        QTimer::singleShot(0,[&] {
            auto* dialog=qobject_cast<QPrintPreviewDialog*>(QApplication::activeModalWidget());
            assert(dialog);
            auto* pages=dialog->findChild<QPrintPreviewWidget*>();
            assert(pages && pages->pageCount()==2);
            previewChecked=true; dialog->reject();
        });
        previewAction->trigger();
        assert(previewChecked && paged.findChild<QLineEdit*>("access-control-Name")->text()=="first");
        paged.show(); QApplication::setActiveWindow(&paged); reportPages->setFocus(); QApplication::processEvents();
        for(const auto modifiers:{Qt::ControlModifier,Qt::NoModifier}) {
            QApplication::setActiveWindow(&paged);
            auto* surface=reportPages->findChild<QGraphicsView*>(); assert(surface);
            surface->setFocus(); QApplication::processEvents();
            bool printChecked=false;
            QTimer::singleShot(0,&paged,[&] {
                auto* dialog=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget());
                assert(dialog && dialog->testOption(QAbstractPrintDialog::PrintPageRange));
                printChecked=true; dialog->reject();
            });
            QTest::keyClick(surface,Qt::Key_P,modifiers);
            assert(printChecked && paged.findChild<QLineEdit*>("access-control-Name")->text()=="first");
        }
        const auto activateReport=[&] {QApplication::setActiveWindow(&paged);QApplication::processEvents();assert(paged.isActiveWindow());};
        // The real print dialog drives ranges/reverse/copies into atomic PDF output.
        for(const bool collated:{true,false}) {
            const auto path=output.filePath(collated ? "report-collated.pdf" : "report-uncollated.pdf");
            activateReport();
            QTimer::singleShot(0,&paged,[&,path,collated] {
                auto* dialog=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->testOption(QAbstractPrintDialog::PrintPageRange));
                auto* printer=dialog->printer();printer->setOutputFormat(QPrinter::PdfFormat);printer->setOutputFileName(path);printer->setPrintRange(QPrinter::PageRange);printer->setFromTo(1,2);printer->setCopyCount(2);printer->setCollateCopies(collated);printer->setPageOrder(QPrinter::LastPageFirst);dialog->QDialog::done(QDialog::Accepted);
            });
            paged.findChild<QAction*>("access-report-print")->trigger();
            QFile printed(path);assert(printed.open(QIODevice::ReadOnly));auto matches=pagePattern.globalMatch(QString::fromLatin1(printed.readAll()));int count=0;while(matches.hasNext()) {matches.next();++count;}assert(count==4);
            if(!reader.isEmpty()) {QProcess textReader;textReader.start(reader,{"-layout",path,"-"});assert(textReader.waitForFinished(10000) && textReader.exitCode()==0);const auto text=QString::fromUtf8(textReader.readAllStandardOutput()).normalized(QString::NormalizationForm_KC);QStringList order;for(const auto& page:text.split(QChar(12))) {if(page.contains("first")) order.append("first");else if(page.contains("second")) order.append("second");}assert(order==(collated ? QStringList{"second","first","second","first"} : QStringList{"second","second","first","first"}));assert(text.count("1/2")==2 && text.count("2/2")==2);}
            assert(paged.findChild<QLineEdit*>("access-control-Name")->text()=="first");
        }
        const auto rangedPdf=output.filePath("report-second-only.pdf");
        activateReport();
        QTimer::singleShot(0,&paged,[&] {auto* dialog=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget());assert(dialog);auto* printer=dialog->printer();printer->setOutputFormat(QPrinter::PdfFormat);printer->setOutputFileName(rangedPdf);printer->setFromTo(2,2);printer->setPrintRange(QPrinter::PageRange);dialog->QDialog::done(QDialog::Accepted);});
        paged.findChild<QAction*>("access-report-print")->trigger();
        QFile ranged(rangedPdf);assert(ranged.open(QIODevice::ReadOnly));const auto retained=ranged.readAll();auto rangePages=pagePattern.globalMatch(QString::fromLatin1(retained));int rangeCount=0;while(rangePages.hasNext()) {rangePages.next();++rangeCount;}assert(rangeCount==1);ranged.close();
        if(!reader.isEmpty()) {QProcess textReader;textReader.start(reader,{"-layout",rangedPdf,"-"});assert(textReader.waitForFinished(10000) && textReader.exitCode()==0);const auto text=QString::fromUtf8(textReader.readAllStandardOutput()).normalized(QString::NormalizationForm_KC);assert(text.contains("second") && !text.contains("first") && text.contains("2/2"));}
        // A range beyond the actual source pages must not replace an earlier PDF.
        activateReport();
        QTimer::singleShot(0,&paged,[&] {auto* dialog=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget());assert(dialog);auto* printer=dialog->printer();printer->setOutputFormat(QPrinter::PdfFormat);printer->setOutputFileName(rangedPdf);printer->setFromTo(3,3);printer->setPrintRange(QPrinter::PageRange);QTimer::singleShot(0,&paged,[] {auto* warning=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(warning);warning->accept();});dialog->QDialog::done(QDialog::Accepted);});
        paged.findChild<QAction*>("access-report-print")->trigger();assert(ranged.open(QIODevice::ReadOnly) && ranged.readAll()==retained);ranged.close();
        // A genuine Access 2003 PrintOut procedure and classic macro act on
        // the current report, with direct selected-target output and no dialog.
        using linaccess::VbaValue;
        const auto reportCommands=makePreviewApplicationObject(paged)->member("DoCmd",{}).object;
        linaccess::NativeStandardModuleHost printHost(&paged,db,[]{});
        const auto macroSource=QByteArray("Version =131074\nColumnsShown =0\nBegin\nAction =\"PrintOut\"\nArgument =\"2\"\nArgument =\"2\"\nArgument =\"2\"\nArgument =\"0\"\nArgument =\"2\"\nArgument =\"-1\"\nEnd\n");
        assert(query.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes,status,format) VALUES('macro','ClassicPrintReport',?,'source_only','access-saveastext')"));query.addBindValue(macroSource);assert(query.exec());query.finish();
        for(const bool macro:{false,true}) {
            const auto path=output.filePath(macro?"classic-printout.pdf":"vba-printout.pdf");
            activateReport();bool seen=false;int prompts=0;QTimer unexpected;
            QObject::connect(&unexpected,&QTimer::timeout,&paged,[&]{if(auto* dialog=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget())){++prompts;dialog->reject();}});
            unexpected.start(1);
            linaccess::ScopedNativeReportOutputTestBackend target({"Test_Default",{"Test_Default"},[&](const QString& name,QPrinter& printer){
                assert(name=="Test_Default"&&!QApplication::activeModalWidget());
                printer.setOutputFormat(QPrinter::PdfFormat);printer.setOutputFileName(path);seen=true;
            }});
            if(macro)reportCommands->member("RunMacro",{VbaValue::string("ClassicPrintReport")});
            else {
                const auto result=linaccess::executeVbaProcedure("Public Sub PrintCurrent()\nDoCmd.PrintOut acPages, 2, 2, acHigh, Copies:=2, CollateCopies:=True\nEnd Sub","PrintCurrent",printHost);
                if(result.status!=linaccess::VbaExecutionStatus::Completed)std::cerr<<"PrintOut procedure: "<<result.explanation<<"\n";
                assert(result.status==linaccess::VbaExecutionStatus::Completed);
            }
            unexpected.stop();assert(seen&&prompts==0);QFile result(path);assert(result.open(QIODevice::ReadOnly));
            auto matches=pagePattern.globalMatch(QString::fromLatin1(result.readAll()));int pages=0;while(matches.hasNext()){matches.next();++pages;}assert(pages==2);
            if(!reader.isEmpty()){QProcess textReader;textReader.start(reader,{"-layout",path,"-"});assert(textReader.waitForFinished(10000)&&textReader.exitCode()==0);const auto text=QString::fromUtf8(textReader.readAllStandardOutput());assert(text.count("second")==2&&!text.contains("first"));}
        }
        assert(query.exec("DELETE FROM _la_access_artifacts WHERE name='ClassicPrintReport' AND kind='macro'"));query.finish();
        for(const auto& failure:std::vector<std::pair<std::vector<VbaValue>,int>>{
            {{VbaValue::integer(2),VbaValue::integer(3),VbaValue::integer(3)},5},
            {{VbaValue::integer(1)},3251},
            {{VbaValue::integer(2),VbaValue::integer(1)},450},
            {{VbaValue::integer(0),VbaValue::missing(),VbaValue::missing(),VbaValue::integer(3)},3251},
            {{VbaValue::integer(0),VbaValue::missing(),VbaValue::missing(),VbaValue::missing(),VbaValue::integer(101)},5}}){
            activateReport();int code=0;try{reportCommands->member("PrintOut",failure.first);}catch(const linaccess::VbaRuntimeError& error){code=error.number;}assert(code==failure.second);
        }
        activateReport();int printCancelled=0,configured=0;
        {
            linaccess::ScopedNativeReportOutputTestBackend target({"Test_Default",{"Test_Default"},[&](const QString& name,QPrinter&){
                assert(name=="Test_Default"&&!QApplication::activeModalWidget());++configured;
                throw linaccess::VbaRuntimeError(2501,"Simulated output cancellation");
            }});
            try{reportCommands->member("PrintOut",{});}catch(const linaccess::VbaRuntimeError& error){printCancelled=error.number;}
        }
        assert(printCancelled==2501&&configured==1);
        assert(paged.findChild<QLineEdit*>("access-control-Name")->text()=="first");
        auto* setupAction=paged.findChild<QAction*>("access-report-page-setup"); assert(setupAction);
        QApplication::setActiveWindow(&paged);
        auto* setupSurface=reportPages->findChild<QGraphicsView*>(); assert(setupSurface);
        setupSurface->setFocus(); QApplication::processEvents();
        bool pageSetupChecked=false;
        QTimer::singleShot(0,&paged,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());
            assert(dialog && dialog->objectName()=="access-report-page-setup-dialog");
            dialog->findChild<QComboBox*>("report-page-orientation")->setCurrentIndex(1);
            dialog->findChild<QDoubleSpinBox*>("report-page-left")->setValue(25);
            pageSetupChecked=true;
            dialog->findChild<QDialogButtonBox*>("report-page-buttons")->button(QDialogButtonBox::Ok)->click();
        });
        QTest::keyClick(setupSurface,Qt::Key_S); assert(pageSetupChecked);
        const auto landscapePdf=output.filePath("landscape.pdf"); assert(paged.exportReportPdf(landscapePdf));
        QFile landscapeFile(landscapePdf); assert(landscapeFile.open(QIODevice::ReadOnly));
        const auto landscapeBytes=QString::fromLatin1(landscapeFile.readAll());
        const QRegularExpression mediaBox(R"(/MediaBox\s*\[\s*0\s+0\s+([0-9.]+)\s+([0-9.]+)\s*\])");
        const auto box=mediaBox.match(landscapeBytes); assert(box.hasMatch() && box.captured(1).toDouble()>box.captured(2).toDouble());
        if(!reader.isEmpty()) {
            QProcess textReader; textReader.start(reader,{"-bbox",landscapePdf,"-"});
            assert(textReader.waitForFinished(10000) && textReader.exitCode()==0);
            const auto text=QString::fromUtf8(textReader.readAllStandardOutput()).normalized(QString::NormalizationForm_KC);
            const QRegularExpression firstPosition(R"PDF(<word xMin="([0-9.]+)"[^>]*>first</word>)PDF");
            const auto position=firstPosition.match(text);
            assert(position.hasMatch() && position.captured(1).toDouble()>70 && position.captured(1).toDouble()<85);
        }
        bool cancelledSetup=false;
        QTimer::singleShot(0,&paged,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());
            assert(dialog && dialog->objectName()=="access-report-page-setup-dialog");
            auto* orientation=dialog->findChild<QComboBox*>("report-page-orientation"); assert(orientation->currentIndex()==1);
            assert(dialog->findChild<QDoubleSpinBox*>("report-page-left")->value()==25);
            orientation->setCurrentIndex(0);
            cancelledSetup=true;
            dialog->findChild<QDialogButtonBox*>("report-page-buttons")->button(QDialogButtonBox::Cancel)->click();
        });
        setupAction->trigger(); assert(cancelledSetup);
        assert(paged.exportReportPdf(output.filePath("landscape-after-cancel.pdf")));
        QFile cancelledFile(output.filePath("landscape-after-cancel.pdf")); assert(cancelledFile.open(QIODevice::ReadOnly));
        const auto cancelledBox=mediaBox.match(QString::fromLatin1(cancelledFile.readAll()));
        assert(cancelledBox.hasMatch() && cancelledBox.captured(1).toDouble()>cancelledBox.captured(2).toDouble());
        assert(paged.findChild<QLineEdit*>("access-control-Name")->text()=="first");
        paged.hide();
        assert(paged.findChild<QLineEdit*>("access-control-Info")->text()=="10");
        assert(paged.findChild<QLineEdit*>("access-control-ReportSummary")->text()=="3");
        auto footerSource=pagedSource;
        footerSource.replace("=Sum([id])","=1 / ([id]-1)");
        AccessFormPreview finalFooter("final footer report",footerSource,{},db);
        assert(finalFooter.exportReportPdf(output.filePath("final-footer.pdf")));
        assert(finalFooter.findChild<QLineEdit*>("access-control-Name")->text()=="first");
        assert(finalFooter.close());
        auto compoundSource=pagedSource;
        compoundSource.replace("=Sum([id])","=Sum(IIf([id]=1,10,20)) + Count(IIf([id]=1,Null,1)) + Count(Null)");
        AccessFormPreview compound("compound report",compoundSource,{},db);
        assert(compound.findChild<QLineEdit*>("access-control-ReportSummary")->text()=="31");
        assert(compound.exportReportPdf(output.filePath("compound.pdf")));
        assert(compound.findChild<QLineEdit*>("access-control-Name")->text()=="first");
        assert(query.exec("INSERT INTO records VALUES(3,'third')")); query.finish();
        makePreviewFormObject(compound)->member("Requery",{});
        assert(compound.findChild<QLineEdit*>("access-control-ReportSummary")->text()=="52");
        assert(compound.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==3);
        assert(compound.exportReportPdf(output.filePath("compound.pdf")));
        assert(compound.findChild<QLineEdit*>("access-control-ReportSummary")->text()=="52");
        assert(compound.close());
        assert(query.exec("DELETE FROM records WHERE id=3")); query.finish();
        assert(query.exec("CREATE TABLE native_report_stats(id INTEGER PRIMARY KEY,value REAL,label TEXT)"));
        assert(query.exec("INSERT INTO native_report_stats VALUES(1,10,'A'),(2,20,'B'),(3,NULL,NULL),(4,30,'C')")); query.finish();
        QStringList statsLines{"Begin Report","Width =9000","RecordSource =\"SELECT * FROM native_report_stats ORDER BY id\"",
            "Begin Section","Height =450","Begin TextBox","Name =\"RowId\"","ControlSource =\"id\"","Width =900","Height =300","End","End",
            "Begin FormFooter","Height =4200"};
        const QStringList functions{"avg","min","max","sum","count","compound","first","last","firstcompound","lastcompound","var","stdev","varp","stdevp"};
        for(int index=0;index<functions.size();++index) {
            const auto& function=functions[index]; const auto top=QString::number(index*300);
            const auto expression=function=="compound" ? QString("Avg(IIf([value]>10,[value]*2,Null))")
                : function=="firstcompound" ? QString("First(IIf([id]=1,Null,[value]))")
                : function=="lastcompound" ? QString("Last(IIf([id]=5,Null,[label]))")
                : function+((function=="first" || function=="last") ? "([label])" : "([value])");
            statsLines<<"Begin Label"<<"Name =\"Label_"+function+"\""<<"Caption =\"STAT_"+function+"\""<<"Top ="+top<<"Width =2800"<<"Height =270"<<"End"
                <<"Begin TextBox"<<"Name =\"Stat_"+function+"\""<<"ControlSource =\"="+expression+"\""<<"Top ="+top<<"Left =3000"<<"Width =3000"<<"Height =270"<<"End";
        }
        statsLines<<"End"<<"End"; const auto statsSource=statsLines.join('\n').toUtf8();
        AccessFormPreview stats("numeric report aggregates",statsSource,{},db);
        const auto checkStats=[&] {
            QSqlQuery reference(db);
            assert(reference.exec("SELECT AVG(value),MIN(value),MAX(value),SUM(value),COUNT(value),AVG(CASE WHEN value>10 THEN value*2 END) FROM native_report_stats") && reference.next());
            for(int index=0;index<6;++index) {
                bool valid=false; const auto actual=stats.findChild<QLineEdit*>("access-control-Stat_"+functions[index])->text().toDouble(&valid);
                assert(valid && qAbs(actual-reference.value(index).toDouble())<1e-10);
            }
            reference.finish();
            for(const auto& function:{QString("first"),QString("last")}) {
                assert(reference.exec("SELECT label FROM native_report_stats ORDER BY id "+QString(function=="last" ? "DESC" : "ASC")+" LIMIT 1") && reference.next());
                assert(stats.findChild<QLineEdit*>("access-control-Stat_"+function)->text()==reference.value(0).toString()); reference.finish();
            }
            assert(reference.exec("SELECT COUNT(value),SUM(value),SUM(value*value) FROM native_report_stats") && reference.next());
            const double count=reference.value(0).toDouble(),sum=reference.value(1).toDouble();
            const double variance=(reference.value(2).toDouble()-sum*sum/count)/(count-1);
            assert(qAbs(stats.findChild<QLineEdit*>("access-control-Stat_var")->text().toDouble()-variance)<1e-8);
            assert(qAbs(stats.findChild<QLineEdit*>("access-control-Stat_stdev")->text().toDouble()-std::sqrt(variance))<1e-8);
            const double population=variance*(count-1)/count;
            assert(qAbs(stats.findChild<QLineEdit*>("access-control-Stat_varp")->text().toDouble()-population)<1e-8);
            assert(qAbs(stats.findChild<QLineEdit*>("access-control-Stat_stdevp")->text().toDouble()-std::sqrt(population))<1e-8);
            assert(stats.findChild<QLineEdit*>("access-control-Stat_firstcompound")->text().isEmpty());
        };
        checkStats(); const auto statsPdf=output.filePath("stats.pdf"); assert(stats.exportReportPdf(statsPdf));
        if(!reader.isEmpty()) {
            QProcess textReader; textReader.start(reader,{"-layout",statsPdf,"-"});
            assert(textReader.waitForFinished(10000) && textReader.exitCode()==0);
            const auto text=QString::fromUtf8(textReader.readAllStandardOutput()).normalized(QString::NormalizationForm_KC);
            assert(QRegularExpression("STAT_avg\\s+20\\b").match(text).hasMatch());
            assert(QRegularExpression("STAT_min\\s+10\\b").match(text).hasMatch());
            assert(QRegularExpression("STAT_max\\s+30\\b").match(text).hasMatch());
            assert(QRegularExpression("STAT_compound\\s+50\\b").match(text).hasMatch());
        }
        auto reversedSource=statsSource; reversedSource.replace("ORDER BY id","ORDER BY id DESC");
        AccessFormPreview reversed("reverse report selectors",reversedSource,{},db);
        assert(reversed.findChild<QLineEdit*>("access-control-Stat_first")->text()=="C");
        assert(reversed.findChild<QLineEdit*>("access-control-Stat_last")->text()=="A");
        assert(reversed.close());
        assert(query.exec("INSERT INTO native_report_stats VALUES(5,40,'D')")); query.finish();
        auto statsObject=makePreviewFormObject(stats); (void)statsObject->member("Requery",{}); checkStats();
        assert(stats.exportReportPdf(statsPdf));
        assert(stats.findChild<QLineEdit*>("access-control-Stat_lastcompound")->text().isEmpty());
        if(!reader.isEmpty()) {
            QProcess textReader; textReader.start(reader,{"-layout",statsPdf,"-"});
            assert(textReader.waitForFinished(10000) && textReader.exitCode()==0);
            const auto text=QString::fromUtf8(textReader.readAllStandardOutput()).normalized(QString::NormalizationForm_KC);
            assert(QRegularExpression("STAT_first\\s+A\\b").match(text).hasMatch());
            assert(QRegularExpression("STAT_last\\s+D\\b").match(text).hasMatch());
        }
        assert(query.exec("UPDATE native_report_stats SET label=NULL WHERE id IN (1,5)")); query.finish();
        (void)statsObject->member("Requery",{});
        for(const auto& function:{QString("first"),QString("last")}) {
            const auto control=makePreviewControlsObject(stats)->member("Item",{linaccess::VbaValue::string(("Stat_"+function).toStdString())});
            assert(control.object->member("Value",{}).kind==linaccess::VbaValue::Kind::Null);
        }
        assert(query.exec("ALTER TABLE native_report_stats ADD COLUMN date_serial REAL"));
        // December 29, 1899: midnight, 06:00, noon and 18:00 use decreasing serials.
        assert(query.exec("UPDATE native_report_stats SET date_serial=CASE id "
                          "WHEN 1 THEN -1.5 WHEN 2 THEN -1.75 WHEN 4 THEN -1.0 WHEN 5 THEN -1.25 END"));
        query.finish();
        // Use the same embedded face on each runner. With some default fonts
        // Poppler extracts the visible date separators as spaces.
        QStringList typedLines{"Begin Report","Width =9000",
            "RecordSource =\"SELECT * FROM native_report_stats WHERE value IS NOT NULL ORDER BY id\"",
            "Begin Section","Height =300","End","Begin FormFooter","Height =1800"};
        const QStringList typedNames{"mincash","maxcash","mindate","maxdate","minhistorical","maxhistorical"};
        const QStringList typedExpressions{
            "Min(CCur([value]))","Max(CCur([value]))",
            "Min(CDate([value]))","Max(CDate([value]))",
            "Min(CDate([date_serial]))","Max(CDate([date_serial]))"};
        const double expectedValues[]{10,40,10,40,-1.0,-1.75};
        for(int index=0;index<typedNames.size();++index) {
            typedLines<<"Begin TextBox"<<"Name =\""+typedNames[index]+"\""<<"ControlSource =\"="+typedExpressions[index]+"\""
                <<"FontName =\"DejaVu Sans\""<<"FontSize =8"
                <<"Top ="+QString::number(index*300)<<"Width =4000"<<"Height =270"<<"End";
        }
        typedLines<<"End"<<"End";
        AccessFormPreview typedStats("typed report extrema",typedLines.join('\n').toUtf8(),{},db);
        const auto* historical=typedStats.findChild<QLineEdit*>("access-control-minhistorical");
        assert(historical && QFontInfo(historical->font()).family()=="DejaVu Sans");
        for(int index=0;index<typedNames.size();++index) {
            const auto control=makePreviewControlsObject(typedStats)->member("Item",{linaccess::VbaValue::string(typedNames[index].toStdString())});
            const auto value=control.object->member("Value",{});
            const auto expected=expectedValues[index];
            if(index<2) assert(value.kind==linaccess::VbaValue::Kind::Currency && value.currencyUnits==expected*10000);
            else assert(value.kind==linaccess::VbaValue::Kind::Date && value.number==expected);
        }
        const auto typedPdf=output.filePath("typed-extrema.pdf");
        assert(typedStats.exportReportPdf(typedPdf));
        if(!reader.isEmpty()) {
            QProcess textReader; textReader.start(reader,{"-layout",typedPdf,"-"});
            assert(textReader.waitForFinished(10000) && textReader.exitCode()==0);
            const auto text=QString::fromUtf8(textReader.readAllStandardOutput());
            assert(QRegularExpression(R"(1899-12-29[^\S\n]*\n+\s*1899-12-29 18:00:00)").match(text).hasMatch());
        }
        assert(typedStats.close());
        assert(query.exec("CREATE TABLE native_currency_sums(id INTEGER PRIMARY KEY,amount TEXT)"));
        assert(query.exec("INSERT INTO native_currency_sums VALUES(1,'922337203685477.5806'),(2,'0.0001')")); query.finish();
        const QByteArray currencySource=R"FORM(Begin Report
Width =9000
RecordSource ="native_currency_sums"
Begin Section
Height =300
End
Begin FormFooter
Height =300
Begin TextBox
Name ="ExactTotal"
ControlSource ="=Sum(CCur([amount]))"
Width =6000
Height =270
End
End
End
)FORM";
        AccessFormPreview currencyStats("exact Currency sum",currencySource,{},db);
        const auto currencyControl=makePreviewControlsObject(currencyStats)->member("Item",{linaccess::VbaValue::string("ExactTotal")});
        const auto exactTotal=currencyControl.object->member("Value",{});
        assert(exactTotal.kind==linaccess::VbaValue::Kind::Currency && exactTotal.currencyUnits==INT64_MAX);
        const auto exactPdf=output.filePath("exact-currency-sum.pdf"); assert(currencyStats.exportReportPdf(exactPdf));
        QFile exactFile(exactPdf); assert(exactFile.open(QIODevice::ReadOnly)); const auto exactBytes=exactFile.readAll(); exactFile.close();
        assert(query.exec("INSERT INTO native_currency_sums VALUES(3,'0.0001')")); query.finish();
        (void)makePreviewFormObject(currencyStats)->member("Requery",{});
        assert(currencyStats.findChild<QLineEdit*>("access-control-ExactTotal")->property("la_calculation_error").toInt()==6);
        assert(!currencyStats.exportReportPdf(exactPdf));
        assert(exactFile.open(QIODevice::ReadOnly) && exactFile.readAll()==exactBytes); exactFile.close();
        assert(currencyStats.close());
        assert(query.exec("DROP TABLE native_currency_sums")); query.finish();
        assert(query.exec("UPDATE native_report_stats SET value=CASE WHEN id=1 THEN 10 ELSE NULL END")); query.finish();
        (void)statsObject->member("Requery",{});
        for(const auto& name:{"Stat_var","Stat_stdev"}) {
            const auto control=makePreviewControlsObject(stats)->member("Item",{linaccess::VbaValue::string(name)});
            assert(control.object->member("Value",{}).kind==linaccess::VbaValue::Kind::Null);
        }
        for(const auto& name:{"Stat_varp","Stat_stdevp"}) {
            const auto control=makePreviewControlsObject(stats)->member("Item",{linaccess::VbaValue::string(name)});
            const auto value=control.object->member("Value",{});
            assert(value.kind==linaccess::VbaValue::Kind::Number && value.asNumber()==0);
        }
        assert(query.exec("UPDATE native_report_stats SET value=NULL")); query.finish();
        (void)statsObject->member("Requery",{});
        for(const auto& function:functions) {
            const auto text=stats.findChild<QLineEdit*>("access-control-Stat_"+function)->text();
            assert(function=="count" ? text=="0" : text.isEmpty());
        }
        assert(stats.exportReportPdf(output.filePath("null-stats.pdf")));
        auto textStatsSource=statsSource; textStatsSource.replace("=min([value])","=min([label])");
        AccessFormPreview textStats("unsupported text minimum",textStatsSource,{},db);
        assert(textStats.findChild<QLineEdit*>("access-control-Stat_min")->property("la_calculation_error").toInt()==3251);
        QFile protectedStats(statsPdf); assert(protectedStats.open(QIODevice::ReadOnly)); const auto numericPdf=protectedStats.readAll(); protectedStats.close();
        assert(!textStats.exportReportPdf(statsPdf));
        assert(protectedStats.open(QIODevice::ReadOnly) && protectedStats.readAll()==numericPdf);
        assert(textStats.close() && stats.close());
        assert(query.exec("DROP TABLE native_report_stats")); query.finish();
        assert(paged.close());
        auto invalidSource=pagedSource;
        invalidSource.replace("=[id] * 10","=[missing]");
        AccessFormPreview invalid("invalid expression report",invalidSource,{},db);
        assert(!invalid.exportReportPdf(document));
        assert(invalid.close());
        assert(query.exec("CREATE TABLE native_running_values(id INTEGER PRIMARY KEY, amount CURRENCY_REAL)"));
        assert(query.exec("INSERT INTO native_running_values VALUES(1,10.0001),(2,20.0002),(3,40.0004)"));
        const QByteArray runningSource=R"RUNNING(Begin Report
RecordSource ="SELECT id,amount FROM native_running_values ORDER BY id"
Width =6000
Begin Section
Height =9000
Begin TextBox
Name ="RunningValue"
ControlSource ="amount"
RunningSum =2
Format ="0.0000"
Width =2000
Height =300
End
Begin TextBox
Name ="Ordinal"
ControlSource ="=1"
RunningSum =2
Left =2100
Width =1000
Height =300
End
Begin TextBox
Name ="Dependent"
ControlSource ="=[RunningValue]+1000"
Format ="0.0000"
Left =3200
Width =2000
Height =300
End
End
End)RUNNING";
        const auto runningLayout=linaccess::parseAccessFormLayout(QString::fromUtf8(runningSource));
        assert(runningLayout.reportPrintLimitations.isEmpty() && runningLayout.controls.front().runningSum==2);
        AccessFormPreview running("native running sum",runningSource,{},db);
        const auto runningObject=makePreviewControlsObject(running)->member("Item",{linaccess::VbaValue::string("RunningValue")}).object;
        assert(runningObject->member("RunningSum",{}).kind==linaccess::VbaValue::Kind::Number && runningObject->member("RunningSum",{}).asNumber()==2);
        auto* runningField=running.findChild<QLineEdit*>("access-control-RunningValue");assert(runningField);
        const auto savedRunning=runningField->text();
        auto* runningPages=running.findChild<QPrintPreviewWidget*>("access-report-pages");
        assert(runningPages && runningPages->pageCount()>=2);
        const auto runningPdf=output.filePath("running.pdf");assert(running.exportReportPdf(runningPdf));
        assert(runningField->text()==savedRunning);
        if(!reader.isEmpty()) {
            const auto readRunning=[&] {
                QProcess process;process.start(reader,{"-layout",runningPdf,"-"});assert(process.waitForFinished(10000) && process.exitCode()==0);
                return QString::fromUtf8(process.readAllStandardOutput()).normalized(QString::NormalizationForm_KC);
            };
            const auto extracted=readRunning();
            for(const auto& value:{"10.0001","30.0003","70.0007","1010.0001","1030.0003","1070.0007"}) assert(extracted.contains(value));
            for(const auto& pattern:{QString("10\\.0001\\s+1\\s+1010\\.0001"),QString("30\\.0003\\s+2\\s+1030\\.0003"),QString("70\\.0007\\s+3\\s+1070\\.0007")})
                assert(QRegularExpression(pattern).match(extracted).hasMatch());
            assert(running.exportReportPdf(runningPdf) && readRunning()==extracted);
        }
        // A running total is precomputed before height planning. Narrow
        // numeric text actually wraps, and markers below each grown control
        // must follow the correct prefix without duplication on later pages.
        const QByteArray growingSource=R"GROWING(Begin Report
RecordSource ="SELECT id,amount FROM native_running_values ORDER BY id"
Width =6000
Begin Section
Height =9000
Begin TextBox
Name ="GrowingValue"
ControlSource ="amount"
RunningSum =2
CanGrow =-1
Format ="0.0000"
FontName ="DejaVu Sans"
FontSize =8
Width =450
Height =300
End
Begin TextBox
Name ="RecordMarker"
ControlSource ="=[id]+1000"
Top =350
Width =1800
Height =300
End
End
End)GROWING";
        for(bool calculated:{false,true}) {
            auto input=growingSource;if(calculated)input.replace("ControlSource =\"amount\"","ControlSource =\"=CCur([amount])*2\"");
            AccessFormPreview grown("grown running amount",input,{},db);
            auto* field=grown.findChild<QLineEdit*>("access-control-GrowingValue");assert(field && field->sizeHint().height()>field->height());
            const auto before=field->geometry();const auto growingPdf=output.filePath(calculated?"running-calculated-grow.pdf":"running-grow.pdf");
            assert(grown.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()>=2 && grown.exportReportPdf(growingPdf));
            assert(field->geometry()==before);
            if(!reader.isEmpty()) {
                const auto readGrown=[&] {QProcess task;task.start(reader,{"-layout",growingPdf,"-"});assert(task.waitForFinished(10000) && task.exitCode()==0);return QString::fromUtf8(task.readAllStandardOutput()).remove(QRegularExpression("\\s+"));};
                const auto extracted=readGrown();const QString expected=calculated?"20.0002100160.00061002140.00141003":"10.0001100130.0003100270.00071003";
                assert(extracted==expected);assert(grown.exportReportPdf(growingPdf) && readGrown()==extracted);
            }
            assert(grown.close());
        }
        QFile runningProtected(runningPdf);assert(runningProtected.open(QIODevice::ReadOnly));const auto runningBytes=runningProtected.readAll();runningProtected.close();
        assert(query.exec("UPDATE native_running_values SET amount=NULL WHERE id=2"));
        (void)makePreviewFormObject(running)->member("Requery",{});
        assert(!running.exportReportPdf(runningPdf));
        assert(runningProtected.open(QIODevice::ReadOnly) && runningProtected.readAll()==runningBytes);runningProtected.close();
        assert(running.close());
        auto groupRunningSource=runningSource;groupRunningSource.replace("RunningSum =2","RunningSum =1");
        AccessFormPreview groupRunning("unsupported group running sum",groupRunningSource,{},db);
        assert(!groupRunning.exportReportPdf(runningPdf) && groupRunning.close());
        assert(query.exec("DROP TABLE native_running_values"));query.finish();
        // The first subtraction loses one tick if either operand uses Double.
        assert(query.exec("CREATE TABLE native_running_values(id INTEGER PRIMARY KEY, amount CURRENCY_TICKS, adjustment CURRENCY_TICKS)"));
        assert(query.exec("INSERT INTO native_running_values VALUES(1,9007199254840993,9007199254740992),(2,NULL,0),(3,400004,0)"));
        // A newly authored report can explicitly turn Null into typed zero;
        // raw unconverted Null continues to fail as tested above. Include a
        // leading Null, an interior Null and exact ticks beyond Double.
        assert(query.exec("INSERT INTO native_running_values VALUES(0,NULL,0)"));query.finish();
        QJsonObject zeroDefinition{{"sql","SELECT id,amount FROM native_running_values ORDER BY id"},{"running_sum_field","amount"},{"running_sum_null_as_zero",true},{"running_sum_can_grow",true},{"field_formats",QJsonObject{{"amount","0.0000"}}}};
        auto zeroPacket=linaccess::nativeStoredReport("Native nullable running sum",zeroDefinition,db);
        const auto zeroLayout=linaccess::parseAccessFormLayout(QString::fromUtf8(zeroPacket.layout));bool foundZero=false;for(const auto& control:zeroLayout.controls)if(control.name=="amount"){assert(control.controlSource=="=CCur(Nz([amount],0))" && control.runningSum==2 && control.canGrow);foundZero=true;}assert(foundZero);
        const auto zeroPdf=output.filePath("native-nullable-running.pdf");
        {
            AccessFormPreview zeroReport(zeroPacket.name,zeroPacket.layout,zeroPacket.code,db,nullptr,false,{}, {},0,-1,zeroPacket.recordSource);
            assert(zeroReport.hasDataSource());
            if(!zeroReport.exportReportPdf(zeroPdf)) {
                auto* field=zeroReport.findChild<QLineEdit*>("access-control-amount");
                std::cerr<<"nullable running diagnostic: pages="<<zeroReport.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()<<" calc="<<field->property("la_calculation_error").toInt()<<" format="<<field->property("la_format_error").toInt()<<" text="<<field->text().toStdString()<<" geometry="<<field->geometry().width()<<"x"<<field->geometry().height()<<" type="<<field->property("la_sql_type").toString().toStdString()<<"\n";
                assert(false);
            }
            if(!reader.isEmpty()) {
                QProcess process;process.start(reader,{"-layout",zeroPdf,"-"});assert(process.waitForFinished(10000) && process.exitCode()==0);
                const auto extracted=QString::fromUtf8(process.readAllStandardOutput());
                assert(extracted.contains("0.0000") && extracted.count("900719925484.0993")==2 && extracted.contains("900719925524.0997"));
            }
            assert(zeroReport.close());
        }
        {
            auto emptyDefinition=zeroDefinition;emptyDefinition["sql"]="SELECT id,amount FROM native_running_values WHERE id<0 ORDER BY id";
            const auto packet=linaccess::nativeStoredReport("Native empty nullable running sum",emptyDefinition,db);
            AccessFormPreview empty(packet.name,packet.layout,packet.code,db,nullptr,false,{}, {},0,-1,packet.recordSource);
            assert(empty.hasDataSource() && empty.exportReportPdf(output.filePath("native-empty-nullable-running.pdf")) && empty.close());
            auto bad=packet.layout;bad.replace("Nz([amount],0)","Nz([missing],0)");AccessFormPreview missing("Unknown empty running field",bad,{},db,nullptr,false,{}, {},0,-1,packet.recordSource);
            assert(!missing.exportReportPdf(zeroPdf) && missing.close());
        }
        assert(query.exec("DELETE FROM native_running_values WHERE id=0"));query.finish();
        auto calculatedSource=runningSource;
        calculatedSource.replace("SELECT id,amount FROM","SELECT id,amount,adjustment FROM");
        calculatedSource.replace("ControlSource =\"amount\"","ControlSource =\"=(CCur(Nz([amount],0))-[adjustment])*2\"");
        AccessFormPreview calculatedRunning("calculated running currency",calculatedSource,{},db);
        assert(calculatedRunning.exportReportPdf(runningPdf));
        if(!reader.isEmpty()) {
            QProcess process;process.start(reader,{"-layout",runningPdf,"-"});
            assert(process.waitForFinished(10000) && process.exitCode()==0);
            const auto extracted=QString::fromUtf8(process.readAllStandardOutput()).normalized(QString::NormalizationForm_KC);
            for(const auto& pattern:{QString("20\\.0002\\s+1\\s+1020\\.0002"),QString("20\\.0002\\s+2\\s+1020\\.0002"),QString("100\\.0010\\s+3\\s+1100\\.0010")})
                assert(QRegularExpression(pattern).match(extracted).hasMatch());
        }
        assert(runningProtected.open(QIODevice::ReadOnly));const auto calculatedBytes=runningProtected.readAll();runningProtected.close();
        auto nestedRunningSource=runningSource;
        nestedRunningSource.replace("ControlSource =\"amount\"","ControlSource =\"=Sum([amount])\"");
        AccessFormPreview nestedRunning("unsupported nested running sum",nestedRunningSource,{},db);
        assert(!nestedRunning.exportReportPdf(runningPdf) && nestedRunning.close());
        // The second row still fits Currency after multiplication. Adding the
        // first prefix would overflow its signed ticks and must abort export.
        assert(query.exec("UPDATE native_running_values SET amount=4611686018427387903 WHERE id=2"));
        (void)makePreviewFormObject(calculatedRunning)->member("Requery",{});
        assert(!calculatedRunning.exportReportPdf(runningPdf) && calculatedRunning.close());
        assert(runningProtected.open(QIODevice::ReadOnly) && runningProtected.readAll()==calculatedBytes);runningProtected.close();
        assert(query.exec("DROP TABLE native_running_values"));query.finish();
        // Accumulate each actual group subtotal exactly once, in sorted
        // group order, even when the underlying SELECT arrives reversed.
        assert(query.exec("CREATE TABLE native_footer_money(id INTEGER PRIMARY KEY,grp TEXT,amount CURRENCY_TICKS)"));
        assert(query.exec("INSERT INTO native_footer_money VALUES(1,'A',9007199254740993),(2,'A',1),(3,'B',10),(4,'B',NULL),(5,'C',-5),(6,'C',2)"));query.finish();
        QJsonObject footerDefinition{{"sql","SELECT grp,amount FROM native_footer_money ORDER BY id DESC"},{"groups",QJsonArray{QJsonObject{{"field","grp"},{"header",true},{"footer_expression","=Sum([amount])"},{"footer_running_sum",true},{"footer_format","0.000000"}}}}};
        auto footerPacket=linaccess::nativeStoredReport("Cumulative group footers",footerDefinition,db);const auto footerLayout=linaccess::parseAccessFormLayout(QString::fromUtf8(footerPacket.layout));bool foundFooter=false;for(const auto& control:footerLayout.controls)if(control.name=="native_group_footer_0"){assert(control.runningSum==2 && control.format=="0.000000");foundFooter=true;}assert(foundFooter);
        const auto footerPdf=output.filePath("cumulative-group-footers.pdf");
        {
            AccessFormPreview report(footerPacket.name,footerPacket.layout,footerPacket.code,db,nullptr,false,{}, {},0,-1,footerPacket.recordSource);
            assert(report.hasDataSource() && report.exportReportPdf(footerPdf));
            if(!reader.isEmpty()) {
                const auto read=[&]{QProcess process;process.start(reader,{"-layout",footerPdf,"-"});assert(process.waitForFinished(10000) && process.exitCode()==0);return QString::fromUtf8(process.readAllStandardOutput());};
                const auto text=read();int previous=-1;for(const QString amount:{QString("900719925474.099400"),QString("900719925474.100400"),QString("900719925474.100100")}) {assert(text.count(amount)==1 && text.indexOf(amount)>previous);previous=text.indexOf(amount);}
                assert(report.exportReportPdf(footerPdf) && read()==text);
            }
            assert(report.close());
        }
        QFile previousFooter(footerPdf);assert(previousFooter.open(QIODevice::ReadOnly));const auto footerBytes=previousFooter.readAll();previousFooter.close();
        assert(query.exec("INSERT INTO native_footer_money VALUES(7,'D',NULL)"));query.finish();
        {AccessFormPreview report(footerPacket.name,footerPacket.layout,footerPacket.code,db,nullptr,false,{}, {},0,-1,footerPacket.recordSource);assert(!report.exportReportPdf(footerPdf) && report.close());}
        assert(previousFooter.open(QIODevice::ReadOnly) && previousFooter.readAll()==footerBytes);previousFooter.close();
        for(const auto& expression:{QString("=Count(*)"),QString("=Sum([grp])")}) {auto invalid=footerDefinition;auto groups=invalid["groups"].toArray();auto group=groups[0].toObject();group["footer_expression"]=expression;groups[0]=group;invalid["groups"]=groups;int error=0;try{(void)linaccess::nativeStoredReport("Invalid cumulative footer",invalid,db);}catch(const linaccess::VbaRuntimeError& e){error=e.number;}assert(error==3251);}
        {auto invalid=footerDefinition;auto groups=invalid["groups"].toArray();auto group=groups[0].toObject();group["footer_format"]="[unsupported format]";groups[0]=group;invalid["groups"]=groups;int error=0;try{(void)linaccess::nativeStoredReport("Invalid footer format",invalid,db);}catch(const linaccess::VbaRuntimeError& e){error=e.number;}assert(error!=0);}
        assert(query.exec("DROP TABLE native_footer_money"));query.finish();

        // Direct-field aggregate formats through actual stored report source,
        // distinct result types, nullable observations and real PDF export.
        assert(query.exec("CREATE TABLE native_footer_values(id INTEGER,measure DOUBLE,amount CURRENCY_TICKS,stamp DATETIME,title TEXT,flag BOOLEAN)"));
        assert(query.exec("INSERT INTO native_footer_values VALUES(1,2,12345,'2026-01-02 12:00:00','alpha',-1),(2,4,-67890,'2026-02-03 15:00:00','beta',0),(3,NULL,NULL,NULL,NULL,NULL)"));query.finish();
        const QString typedSql="SELECT id,measure,amount,stamp,title,flag FROM native_footer_values ORDER BY id";
        struct FooterCase{QString expression,format,display;};
        const QVector<FooterCase> cases{{"=Count([title])","0000","0002"},{"=Avg([measure])","0.0000","3.0000"},
            {"=Var([measure])","0.0000","2.0000"},{"=VarP([measure])","0.0000","1.0000"},
            {"=StDev([measure])","0.0000","1.4142"},{"=StDevP([measure])","0.0000","1.0000"},
            {"=Min([amount])","0.000000","-6.789000"},{"=Max([stamp])","yyyy-mm-dd hh:nn","2026-02-03 15:00"},
            {"=First([title])",">","ALPHA"},{"=First([flag])","Yes/No","Yes"},{"=Last([id])","0000","0003"}};
        const auto oldLocale=QLocale();QLocale::setDefault(QLocale::c());
        for(int i=0;i<cases.size();++i) {
            const auto& item=cases[i];QJsonObject definition{{"sql",typedSql},{"footer_expression",item.expression},{"footer_format",item.format}};
            const auto packet=linaccess::nativeStoredReport("Formatted aggregate "+QString::number(i),definition,db);
            const auto layout=linaccess::parseAccessFormLayout(QString::fromUtf8(packet.layout));bool found=false;
            for(const auto& control:layout.controls)if(control.name=="native_report_summary"){assert(control.controlSource==item.expression&&control.format==item.format);found=true;}assert(found);
            AccessFormPreview formattedReport(packet.name,packet.layout,packet.code,db,nullptr,false,{}, {},0,-1,packet.recordSource);
            const auto file=output.filePath("footer-type-"+QString::number(i)+".pdf");assert(formattedReport.hasDataSource()&&formattedReport.exportReportPdf(file));
            if(!reader.isEmpty()){QProcess text;text.start(reader,{"-layout",file,"-"});assert(text.waitForFinished(10000)&&text.exitCode()==0);assert(QString::fromUtf8(text.readAllStandardOutput()).contains(item.display));}
            assert(formattedReport.close());
        }
        QLocale::setDefault(oldLocale);
        for(const auto& expression:{QString("=Avg([amount])"),QString("=Min([title])"),QString("=Count([missing])"),QString("=Sum(*)")}){
            QJsonObject invalid{{"sql",typedSql},{"footer_expression",expression},{"footer_format","0.0000"}};int error=0;
            try{(void)linaccess::nativeStoredReport("Unsupported aggregate format",invalid,db);}catch(const linaccess::VbaRuntimeError& e){error=e.number;}assert(error==3251);
        }
        assert(query.exec("DROP TABLE native_footer_values"));query.finish();

        for(const auto& type:{QByteArray("BreakLevel"),QByteArray("breaklevel"),QByteArray("GroupLevel"),QByteArray("BreakHeader"),QByteArray("BreakFooter")}) {
            auto groupedSource=pagedSource;groupedSource.replace("Begin Report\n","Begin Report\nBegin "+type+"\nControlSource =\"id\"\nEnd\n");
            const auto groupedLayout=linaccess::parseAccessFormLayout(QString::fromUtf8(groupedSource));assert(!groupedLayout.reportPrintLimitations.isEmpty());
            AccessFormPreview grouped("grouped source output boundary",groupedSource,{},db);assert(!grouped.exportReportPdf(document));
            QFile protectedOutput(document);assert(protectedOutput.open(QIODevice::ReadOnly) && protectedOutput.readAll()==bytes);assert(grouped.close());
        }
        auto inactiveBreakSource=pagedSource;inactiveBreakSource.replace("Begin Report\n","Begin Report\nBegin BreakLevel\nControlSource =\"\"\nEnd\n");assert(linaccess::parseAccessFormLayout(QString::fromUtf8(inactiveBreakSource)).reportPrintLimitations.isEmpty());
        auto groupMetadataSource=pagedSource;groupMetadataSource.replace("Begin Report\n","Begin Report\nBegin BreakLevel\nControlSource =\"id\"\nSortOrder =NotDefault\nGroupHeader =-1\nGroupFooter =0\nGroupOn =0\nGroupInterval =1\nKeepTogether =2\nEnd\nBegin BreakLevel\nControlSource =\"name\"\nEnd\n");
        const auto metadataLayout=linaccess::parseAccessFormLayout(QString::fromUtf8(groupMetadataSource));assert(metadataLayout.reportGroups.size()==2 && metadataLayout.reportGroups[0].controlSource.value()=="id" && metadataLayout.reportGroups[0].sortOrder.value());
        const QByteArray metadataCode=R"VBA(Function GetLevel() As Access.GroupLevel
Set GetLevel=Me.GroupLevel(Index:=0)
End Function
Function ReadLevel() As String
Dim level As Access.GroupLevel
Set level=GetLevel()
If Not (level Is Me.GroupLevel(0)) Then Err.Raise 5
If VarType(level.SortOrder)<>vbBoolean Or VarType(level.GroupOn)<>vbInteger Or VarType(level.GroupInterval)<>vbLong Or VarType(level.KeepTogether)<>vbByte Then Err.Raise 5
ReadLevel=level.ControlSource & ":" & CStr(level.SortOrder) & ":" & CStr(level.GroupHeader) & ":" & CStr(level.GroupFooter)
End Function)VBA";
        AccessFormPreview metadataReport("actual group metadata",groupMetadataSource,metadataCode,db);auto metadataObject=makePreviewFormObject(metadataReport);
        auto level=metadataObject->member("GroupLevel",{linaccess::VbaValue::integer(0)}).object;
        assert(level==metadataObject->member("GroupLevel",{linaccess::VbaValue::integer(0)}).object && level->isNativeType("access.grouplevel"));
        assert(level->member("ControlSource",{}).asText()=="id" && level->member("GroupHeader",{}).truthy() && !level->member("GroupFooter",{}).truthy());
        assert(level->member("GroupOn",{}).numericType==linaccess::VbaValue::NumericType::Integer && level->member("GroupInterval",{}).numericType==linaccess::VbaValue::NumericType::Long && level->member("KeepTogether",{}).numericType==linaccess::VbaValue::NumericType::Byte);
        const auto groupError=[](auto operation,int expected) {int actual=0;try {operation();}catch(const linaccess::VbaRuntimeError& error) {actual=error.number;}assert(actual==expected);};
        groupError([&] {metadataObject->member("GroupLevel",{});},450);groupError([&] {metadataObject->member("GroupLevel",{linaccess::VbaValue{}});},94);
        groupError([&] {metadataObject->member("GroupLevel",{linaccess::VbaValue::integer(2)});},5);
        groupError([&] {level->member("SortOrder",{linaccess::VbaValue::integer(0)});},450);groupError([&] {level->assign("SortOrder",linaccess::VbaValue::logical(false));},383);
        auto incomplete=metadataObject->member("GroupLevel",{linaccess::VbaValue::integer(1)}).object;groupError([&] {incomplete->member("SortOrder",{});},3251);
        std::vector<linaccess::VbaValue> groupArguments;const auto metadataResult=metadataReport.executeProcedure("ReadLevel",groupArguments);
        if(metadataResult.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Group metadata error="<<metadataResult.errorNumber<<" line="<<metadataResult.line<<'\n';
        assert(metadataResult.status==linaccess::VbaExecutionStatus::Completed && metadataResult.returnValue=="id:True:True:False");
        assert(!metadataReport.exportReportPdf(document));assert(metadataReport.close());groupError([&] {level->member("ControlSource",{});},2450);
        auto shrinkingSource=pagedSource; shrinkingSource.replace("Name =\"PageTitle\"","Name =\"PageTitle\"\nCanShrink =-1");
        AccessFormPreview shrinking("shrinking report",shrinkingSource,{},db);
        assert(shrinking.findChild<QTabWidget*>("access-report-view-tabs")->currentIndex()==1);
        assert(!shrinking.exportReportPdf(document));
        QFile unchanged(document); assert(unchanged.open(QIODevice::ReadOnly) && unchanged.readAll()==bytes);
        assert(shrinking.close());
        assert(query.exec("CREATE TABLE shrink_report(id INTEGER PRIMARY KEY,note TEXT)"));assert(query.exec("INSERT INTO shrink_report VALUES(1,'SHRINK_ALPHA'),(2,NULL),(3,'SHRINK_OMEGA')"));query.finish();
        const QByteArray shrinkBaseline=R"REPORT(Begin Report
RecordSource ="SELECT id,note FROM shrink_report ORDER BY id"
Width =4800
Begin Section
Height =9000
KeepTogether =-1
Begin TextBox
Name ="Note"
ControlSource ="note"
FontName ="DejaVu Sans"
FontSize =8
Width =3000
Height =8400
End
Begin TextBox
Name ="Marker"
ControlSource ="=CStr([id]) & Chr(32) & 'ROW_MARK'"
Top =8430
Width =2400
Height =300
End
End
End
)REPORT";
        auto shrinkSource=shrinkBaseline;shrinkSource.replace("Name =\"Note\"","Name =\"Note\"\nCanShrink =-1");auto shrinkSection=shrinkSource;shrinkSection.replace("Begin Section\nHeight","Begin Section\nCanShrink =-1\nHeight");
        AccessFormPreview baselineShrink("fixed shrink baseline",shrinkBaseline,{},db);const int pagesWithoutShrink=baselineShrink.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount();assert(pagesWithoutShrink>=2&&baselineShrink.close());
        AccessFormPreview onlyControlShrink("shrink control only",shrinkSource,{},db);assert(onlyControlShrink.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==pagesWithoutShrink&&onlyControlShrink.exportReportPdf(output.filePath("shrink-control-only.pdf"))&&onlyControlShrink.close());
        AccessFormPreview shrunk("detail shrink",shrinkSection,{},db);const auto* note=shrunk.findChild<QLineEdit*>("access-control-Note");const auto* marker=shrunk.findChild<QLineEdit*>("access-control-Marker");assert(note&&marker);const auto noteGeometry=note->geometry(),markerGeometry=marker->geometry();const auto shrinkLayout=linaccess::parseAccessFormLayout(QString::fromUtf8(shrinkSection));if(shrunk.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()!=1)std::cerr<<"CanShrink synthetic pages="<<shrunk.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()<<" section="<<shrinkLayout.sectionCanShrink.value("Section")<<" controls="<<shrinkLayout.controls.size()<<" note="<<noteGeometry.y()<<":"<<noteGeometry.height()<<" marker="<<markerGeometry.y()<<":"<<markerGeometry.height()<<" pref="<<note->sizeHint().height()<<" limitation="<<shrinkLayout.reportPrintLimitations.join(',').toStdString()<<" parsed="<<shrinkLayout.controls.front().canShrink<<"\n";assert(shrunk.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==1);auto shrinkObject=makePreviewFormObject(shrunk);assert(shrinkObject->member("Controls",{linaccess::VbaValue::string("Note")}).object->member("CanShrink",{}).truthy());assert(shrinkObject->member("Section",{linaccess::VbaValue::integer(0)}).object->member("CanShrink",{}).truthy());const auto shrunkPdf=output.filePath("shrink.pdf");assert(shrunk.exportReportPdf(shrunkPdf)&&note->geometry()==noteGeometry&&marker->geometry()==markerGeometry);
        if(!reader.isEmpty()){QProcess readShrink;readShrink.start(reader,{"-layout",shrunkPdf,"-"});assert(readShrink.waitForFinished(10000)&&readShrink.exitCode()==0);const auto text=QString::fromUtf8(readShrink.readAllStandardOutput());assert(text.count("ROW_MARK")==3&&text.count("SHRINK_ALPHA")==1&&text.count("SHRINK_OMEGA")==1&&text.indexOf("SHRINK_ALPHA")<text.indexOf("SHRINK_OMEGA"));}assert(shrunk.close());
        auto peerSource=shrinkSection;peerSource.replace("Begin TextBox\nName =\"Marker\"",R"PEER(Begin TextBox
Name ="Peer"
ControlSource ="id"
Left =3100
Width =1400
Height =8400
End
Begin TextBox
Name ="Marker")PEER");AccessFormPreview fixedPeer("fixed aligned peer",peerSource,{},db);assert(fixedPeer.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==pagesWithoutShrink&&fixedPeer.close());peerSource.replace("Name =\"Peer\"","Name =\"Peer\"\nCanShrink =-1");AccessFormPreview shrinkPeer("aligned shrinking peer",peerSource,{},db);assert(shrinkPeer.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==1&&shrinkPeer.exportReportPdf(output.filePath("shrink-aligned.pdf"))&&shrinkPeer.close());
        assert(query.exec("DROP TABLE shrink_report"));query.finish();
        assert(query.exec("CREATE TABLE duplicate_report(id INTEGER PRIMARY KEY,note TEXT)"));assert(query.exec("INSERT INTO duplicate_report VALUES(1,'REPEAT_A'),(2,'REPEAT_A'),(3,'REPEAT_B'),(4,'REPEAT_A')"));query.finish();
        auto duplicateSource=shrinkBaseline;duplicateSource.replace("shrink_report","duplicate_report");duplicateSource.replace("Height =9000","Height =900");duplicateSource.replace("Height =8400","Height =300");duplicateSource.replace("Top =8430","Top =420");duplicateSource.replace("Name =\"Note\"","Name =\"Note\"\nHideDuplicates =-1");
        AccessFormPreview duplicateReport("HideDuplicates report",duplicateSource,{},db);assert(duplicateReport.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==1);auto duplicateObject=makePreviewFormObject(duplicateReport);assert(duplicateObject->member("Controls",{linaccess::VbaValue::string("Note")}).object->member("HideDuplicates",{}).truthy());const auto duplicatePdf=output.filePath("duplicates.pdf");assert(duplicateReport.exportReportPdf(duplicatePdf));
        if(!reader.isEmpty()){QProcess readDup;readDup.start(reader,{"-layout",duplicatePdf,"-"});assert(readDup.waitForFinished(10000)&&readDup.exitCode()==0);const auto text=QString::fromUtf8(readDup.readAllStandardOutput());assert(text.count("REPEAT_A")==2&&text.count("REPEAT_B")==1&&text.count("ROW_MARK")==4);}assert(duplicateReport.close());
        auto pagedDuplicates=duplicateSource;pagedDuplicates.replace("Begin Section\nHeight","Begin Section\nForceNewPage =1\nHeight");AccessFormPreview pageDuplicates("HideDuplicates separate pages",pagedDuplicates,{},db);assert(pageDuplicates.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==4);const auto pagesPdf=output.filePath("duplicates-pages.pdf");assert(pageDuplicates.exportReportPdf(pagesPdf));if(!reader.isEmpty()){QProcess readDup;readDup.start(reader,{"-layout",pagesPdf,"-"});assert(readDup.waitForFinished(10000)&&readDup.exitCode()==0);const auto text=QString::fromUtf8(readDup.readAllStandardOutput());assert(text.count("REPEAT_A")==3&&text.count("REPEAT_B")==1&&text.count("ROW_MARK")==4);}assert(pageDuplicates.close());
        auto unsupportedDup=duplicateSource;unsupportedDup.replace("HideDuplicates =-1","HideDuplicates =-1\nCanGrow =-1");AccessFormPreview combinedDup("unsupported duplicate flow",unsupportedDup,{},db);assert(!combinedDup.exportReportPdf(duplicatePdf)&&combinedDup.close());
        assert(query.exec("ALTER TABLE duplicate_report ADD COLUMN grp TEXT"));assert(query.exec("UPDATE duplicate_report SET grp=CASE WHEN id=1 THEN 'G1' ELSE 'G2' END"));query.finish();const QJsonObject groupedDupDefinition{{"version",1},{"title","Duplicate group test"},{"sql","SELECT id,grp,note FROM duplicate_report ORDER BY id"},{"field_hide_duplicates",QJsonObject{{"note",true}}},{"groups",QJsonArray{QJsonObject{{"field","grp"},{"header",true}}}}};const auto groupedDupPacket=linaccess::nativeStoredReport("grouped duplicates",groupedDupDefinition,db);AccessFormPreview groupedDup(groupedDupPacket.name,groupedDupPacket.layout,groupedDupPacket.code,db,nullptr,false,{}, {},0,-1,groupedDupPacket.recordSource);const auto groupedDupPdf=output.filePath("duplicates-groups.pdf");assert(groupedDup.exportReportPdf(groupedDupPdf));if(!reader.isEmpty()){QProcess readDup;readDup.start(reader,{"-layout",groupedDupPdf,"-"});assert(readDup.waitForFinished(10000)&&readDup.exitCode()==0);const auto text=QString::fromUtf8(readDup.readAllStandardOutput());assert(text.count("REPEAT_A")==3&&text.count("REPEAT_B")==1);}assert(groupedDup.close());
        auto invalidDuplicate=groupedDupDefinition;invalidDuplicate.insert("can_grow",true);int duplicateError=0;try{(void)linaccess::nativeStoredReport("invalid duplicate flow",invalidDuplicate,db);}catch(const linaccess::VbaRuntimeError& error){duplicateError=error.number;}assert(duplicateError==3251);assert(query.exec("DROP TABLE duplicate_report"));query.finish();
        assert(query.exec("CREATE TABLE section_keep_report(id INTEGER PRIMARY KEY,top_tag TEXT,bottom_tag TEXT)"));assert(query.exec("INSERT INTO section_keep_report VALUES(1,'ROW1_TOP','ROW1_BOTTOM'),(2,'ROW2_TOP','ROW2_BOTTOM')"));query.finish();
        const QByteArray sectionKeepBase=R"REPORT(Begin Report
RecordSource ="SELECT id,top_tag,bottom_tag FROM section_keep_report ORDER BY id"
Width =4200
Begin Section
Height =9000
KeepTogether =0
Begin TextBox
Name ="TopTag"
ControlSource ="top_tag"
Width =3000
Height =300
End
Begin TextBox
Name ="BottomTag"
ControlSource ="bottom_tag"
Top =8400
Width =3000
Height =300
End
End
End
)REPORT";
        const auto keepProbePages=[&](const QString& name,const QByteArray& source,bool keep){AccessFormPreview report(name,source,{},db);auto object=makePreviewFormObject(report);assert(object->member("Section",{linaccess::VbaValue::integer(0)}).object->member("KeepTogether",{}).truthy()==keep);const auto pdf=output.filePath(name+".pdf");assert(report.exportReportPdf(pdf));QStringList pages;if(!reader.isEmpty()){QProcess read;read.start(reader,{"-layout",pdf,"-"});assert(read.waitForFinished(10000)&&read.exitCode()==0);pages=QString::fromUtf8(read.readAllStandardOutput()).split(QChar('\f'));}assert(report.close());return pages;};
        auto keepYes=sectionKeepBase;keepYes.replace("KeepTogether =0","KeepTogether =-1");const auto probeSplitPages=keepProbePages("section split",sectionKeepBase,false),probeWholePages=keepProbePages("section whole",keepYes,true);
        if(!reader.isEmpty()){assert(probeSplitPages.size()>=2&&probeWholePages.size()>=2);assert(probeSplitPages[0].contains("ROW1_TOP")&&probeSplitPages[0].contains("ROW1_BOTTOM")&&probeSplitPages[0].contains("ROW2_TOP")&&!probeSplitPages[0].contains("ROW2_BOTTOM")&&probeSplitPages[1].contains("ROW2_BOTTOM"));assert(probeWholePages[0].contains("ROW1_TOP")&&probeWholePages[0].contains("ROW1_BOTTOM")&&!probeWholePages[0].contains("ROW2_TOP")&&probeWholePages[1].contains("ROW2_TOP")&&probeWholePages[1].contains("ROW2_BOTTOM"));}
        auto defaultKeep=sectionKeepBase;defaultKeep.replace("KeepTogether =0\n","");const auto defaultPages=keepProbePages("section default split",defaultKeep,false);if(!reader.isEmpty())assert(defaultPages==probeSplitPages);
        auto tallSplit=sectionKeepBase;tallSplit.replace("Height =9000","Height =18000");tallSplit.replace("Top =8400","Top =17400");auto tallKeep=tallSplit;tallKeep.replace("KeepTogether =0","KeepTogether =-1");const auto tallSplitPages=keepProbePages("tall section split",tallSplit,false),tallWholePages=keepProbePages("tall section keep",tallKeep,true);if(!reader.isEmpty()){assert(tallSplitPages.size()>=3&&tallWholePages.size()>=4);assert(tallSplitPages[1].contains("ROW1_BOTTOM")&&tallSplitPages[1].contains("ROW2_TOP"));assert(tallWholePages[1].contains("ROW1_BOTTOM")&&!tallWholePages[1].contains("ROW2_TOP")&&tallWholePages[2].contains("ROW2_TOP")&&tallWholePages[3].contains("ROW2_BOTTOM"));}
        // A split detail and a HideDuplicates field have no proven common
        // Access 11.0 semantics. Do not silently force KeepTogether or hide
        // values on continuation pages. Preserve the previous output.
        assert(query.exec("ALTER TABLE section_keep_report ADD COLUMN repeated_value TEXT"));assert(query.exec("UPDATE section_keep_report SET repeated_value='DUPLICATE_MARK'"));query.finish();
        auto duplicateSplit=sectionKeepBase;duplicateSplit.replace("SELECT id,top_tag,bottom_tag FROM","SELECT id,top_tag,bottom_tag,repeated_value FROM");
        duplicateSplit.replace("Begin TextBox\nName =\"BottomTag\"",R"DUP(Begin TextBox
Name ="Repeated"
ControlSource ="repeated_value"
HideDuplicates =-1
Top =600
Width =3000
Height =300
End
Begin TextBox
Name ="BottomTag")DUP");
        auto duplicateWhole=duplicateSplit;duplicateWhole.replace("KeepTogether =0","KeepTogether =-1");
        const auto duplicatePages=keepProbePages("whole duplicate",duplicateWhole,true);
        if(!reader.isEmpty()){assert(duplicatePages[0].contains("DUPLICATE_MARK")&&duplicatePages[1].contains("DUPLICATE_MARK"));}
        const auto existing=output.filePath("whole duplicate.pdf");QFile retainedOutput(existing);assert(retainedOutput.open(QIODevice::ReadOnly));const auto retainedBytes=retainedOutput.readAll();retainedOutput.close();
        auto duplicateDefault=duplicateSplit;duplicateDefault.replace("KeepTogether =0\n","");
        for(const auto& source:{duplicateSplit,duplicateDefault}){
            AccessFormPreview report("split duplicate",source,{},db);
            auto* notice=report.findChild<QLabel*>("access-report-view-notice");assert(notice&&notice->text().contains("HideDuplicates")&&notice->text().contains("seitenübergreifenden"));
            assert(!report.exportReportPdf(existing));
            assert(report.property("la_report_output_error").toString().contains("HideDuplicates"));
            assert(retainedOutput.open(QIODevice::ReadOnly)&&retainedOutput.readAll()==retainedBytes);retainedOutput.close();
            assert(!makePreviewFormObject(report)->member("Section",{VbaValue::integer(0)}).object->member("KeepTogether",{}).truthy());assert(report.close());
        }
        assert(query.exec("SELECT count(*) FROM section_keep_report WHERE repeated_value='DUPLICATE_MARK'")&&query.next()&&query.value(0).toInt()==2);query.finish();
        assert(query.exec("DROP TABLE section_keep_report"));query.finish();
        query.prepare("UPDATE records SET name=? WHERE id=1");
        const QString paragraphs="ALPHA paragraph\nOMEGA paragraph with wrapped words";
        query.addBindValue(paragraphs); assert(query.exec()); query.finish();
        auto multilineSource=pagedSource;
        multilineSource.replace("Name =\"Name\"\nControlSource", "Name =\"Name\"\nHeight =1800\nControlSource");
        multilineSource.replace("Top =400","Top =2400");
        AccessFormPreview multiline("multiline report",multilineSource,{},db);
        assert(multiline.findChild<QLineEdit*>("access-control-Name")->text()==paragraphs);
        const auto multilinePdf=output.filePath("multiline.pdf"); assert(multiline.exportReportPdf(multilinePdf));
        if (!reader.isEmpty()) {
            QProcess textReader; textReader.start(reader,{"-layout",multilinePdf,"-"});
            assert(textReader.waitForFinished(10000) && textReader.exitCode()==0);
            const auto text=QString::fromUtf8(textReader.readAllStandardOutput()).normalized(QString::NormalizationForm_KC);
            assert(text.count("ALPHA paragraph")==1 && text.count("OMEGA paragraph")==1);
            assert(text.indexOf("ALPHA paragraph")<text.indexOf("OMEGA paragraph"));
            const auto omega=text.indexOf("OMEGA"),wrapped=text.indexOf("with",omega);
            assert(wrapped>omega && text.mid(omega,wrapped-omega).contains('\n'));
        }
        assert(multiline.close());
        auto maskedSource=multilineSource;
        maskedSource.replace("Name =\"Name\"\nHeight", "Name =\"Name\"\nInputMask =\"Password\"\nHeight");
        AccessFormPreview masked("masked multiline report",maskedSource,{},db);
        const auto maskedPdf=output.filePath("masked-multiline.pdf"); assert(masked.exportReportPdf(maskedPdf));
        if (!reader.isEmpty()) {
            QProcess textReader; textReader.start(reader,{"-layout",maskedPdf,"-"});
            assert(textReader.waitForFinished(10000) && textReader.exitCode()==0);
            const auto text=textReader.readAllStandardOutput();
            assert(!text.contains("ALPHA") && !text.contains("OMEGA"));
        }
        assert(masked.close());
        assert(query.exec("UPDATE records SET name='first' WHERE id=1")); query.finish();
        QStringList alphaLines,omegaLines;
        for(int line=0;line<44;++line) { alphaLines.append("ALPHA "+QString::number(line)); omegaLines.append("OMEGA "+QString::number(line)); }
        alphaLines.append("ALPHA_END"); omegaLines.append("OMEGA_END");
        for(int id=1;id<=2;++id) {
            query.prepare("UPDATE records SET name=? WHERE id=?");
            query.addBindValue((id==1 ? alphaLines : omegaLines).join('\n')); query.addBindValue(id); assert(query.exec()); query.finish();
        }
        for(int setting=1;setting<=3;++setting) {
            assert(query.exec("UPDATE records SET name=CASE id WHEN 1 THEN 'FIRST_BREAK' ELSE 'LAST_BREAK' END")); query.finish();
            auto forcedSource=pagedSource;
            forcedSource.replace("Height =9000","Height =900\nForceNewPage ="+QByteArray::number(setting));
            const auto forcedLayout=linaccess::parseAccessFormLayout(QString::fromUtf8(forcedSource));
            assert(forcedLayout.detailForceNewPage==setting && forcedLayout.reportPrintLimitations.isEmpty());
            AccessFormPreview forced("forced detail pages",forcedSource,{},db);
            const int expected=setting==3 ? 4 : 3;
            assert(forced.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==expected);
            const auto forcedPdf=output.filePath("forced.pdf"); assert(forced.exportReportPdf(forcedPdf));
            if(!reader.isEmpty()) {
                QProcess textReader; textReader.start(reader,{"-layout",forcedPdf,"-"});
                assert(textReader.waitForFinished(10000) && textReader.exitCode()==0);
                const auto text=QString::fromUtf8(textReader.readAllStandardOutput());
                const auto pages=text.split(QChar('\f'));
                const int firstPage=setting==2 ? 0 : 1;
                assert(pages[firstPage].count("FIRST_BREAK")==1 && pages[firstPage+1].count("LAST_BREAK")==1);
                assert(text.count("FIRST_BREAK")==1 && text.count("LAST_BREAK")==1);
            }
            assert(forced.close());
        }
        for(const auto flags:{QPair<int,int>{2,0},{0,1},{2,1}}) {
            auto separatedSource=pagedSource;
            separatedSource.replace("Height =9000","Height =900");
            separatedSource.replace("Begin FormHeader\nHeight =600","Begin FormHeader\nForceNewPage ="+QByteArray::number(flags.first)+"\nHeight =600");
            separatedSource.replace("Begin FormFooter\nHeight =600","Begin FormFooter\nForceNewPage ="+QByteArray::number(flags.second)+"\nHeight =600");
            separatedSource.replace("=Sum([id])","=Chr(83) & Chr(70) & CStr(Sum([id]))");
            AccessFormPreview separated("separated report bands",separatedSource,{},db);
            const int expected=1+(flags.first ? 1 : 0)+(flags.second ? 1 : 0);
            assert(separated.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==expected);
            const auto separatedPdf=output.filePath("separated.pdf"); assert(separated.exportReportPdf(separatedPdf));
            if(!reader.isEmpty()) {
                QProcess textReader; textReader.start(reader,{"-layout",separatedPdf,"-"});
                assert(textReader.waitForFinished(10000) && textReader.exitCode()==0);
                const auto text=QString::fromUtf8(textReader.readAllStandardOutput()); const auto pages=text.split(QChar('\f'));
                const int recordsPage=flags.first ? 1 : 0;
                assert(pages[recordsPage].contains("FIRST_BREAK") && pages[recordsPage].contains("LAST_BREAK"));
                assert(pages[expected-1].contains("SF3") && text.count("SF3")==1);
            }
            assert(separated.close());
        }
        for(int id=1;id<=2;++id) {
            query.prepare("UPDATE records SET name=? WHERE id=?");
            query.addBindValue((id==1 ? alphaLines : omegaLines).join('\n')); query.addBindValue(id); assert(query.exec()); query.finish();
        }
        auto sectionSource=pagedSource;
        sectionSource.replace("Height =9000","Height =900\nName =\"DetailFixture\"");
        const QByteArray sectionCode=R"VBA(Private retainedSection As Access.Section
Sub Report_Open(Cancel As Integer)
Set retainedSection=Me.Section(acDetail)
If Not TypeOf retainedSection Is Section Then Err.Raise 5
If retainedSection.Height<>900 Then Err.Raise 5
If retainedSection.Name<>"DetailFixture" Then Err.Raise 5
retainedSection.ForceNewPage=3
Me.Section(acHeader).ForceNewPage=2
Me.Section(acFooter).ForceNewPage=1
retainedSection.BackColor=255
End Sub
Sub ResetSections()
retainedSection.ForceNewPage=0
Me.Section(acHeader).ForceNewPage=0
Me.Section(acFooter).ForceNewPage=0
retainedSection.BackColor=65280
End Sub
)VBA";
        AccessFormPreview sectionReport("native sections",sectionSource,sectionCode,db);
        if(const auto result=sectionReport.eventResult("OnOpen"); result && result->status!=linaccess::VbaExecutionStatus::Completed)
            std::cerr<<"Synthetic Section Open: error="<<result->errorNumber<<", line="<<result->line<<", "<<result->explanation<<'\n';
        assert(sectionReport.eventResult("OnOpen") && sectionReport.eventResult("OnOpen")->status==linaccess::VbaExecutionStatus::Completed);
        auto sectionForm=makePreviewFormObject(sectionReport);
        auto section=sectionForm->member("Section",{linaccess::VbaValue::integer(0)}).object;
        assert(section==sectionForm->member("Section",{linaccess::VbaValue::string("detailfixture")}).object);
        assert(section->member("Parent",{}).object==sectionForm && section->member("ForceNewPage",{}).asNumber()==3);
        assert(sectionReport.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==4);
        auto* sectionCanvas=sectionReport.findChild<QWidget*>("access-form-canvas");
        const int sectionY=qRound(linaccess::parseAccessFormLayout(QString::fromUtf8(sectionSource)).sectionOffsets.value("Section")/15.0)+10;
        assert(section->member("BackColor",{}).asNumber()==255 && sectionCanvas->grab().toImage().pixelColor(200,sectionY)==QColor(Qt::red));
        std::vector<linaccess::VbaValue> sectionArgs;
        assert(sectionReport.executeProcedure("ResetSections",sectionArgs).status==linaccess::VbaExecutionStatus::Completed);
        assert(section->member("ForceNewPage",{}).asNumber()==0);
        assert(sectionReport.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==1);
        assert(section->member("BackColor",{}).asNumber()==65280 && sectionCanvas->grab().toImage().pixelColor(200,sectionY)==QColor(Qt::green));
        bool invalidSectionColor=false;
        try { section->assign("BackColor",linaccess::VbaValue::longInteger(-1)); }
        catch(const linaccess::VbaRuntimeError& error) { invalidSectionColor=error.number==3251; }
        assert(invalidSectionColor && section->member("BackColor",{}).asNumber()==65280);
        bool invalidSectionSetting=false;
        try { section->assign("ForceNewPage",linaccess::VbaValue::integer(4)); }
        catch(const linaccess::VbaRuntimeError& error) { invalidSectionSetting=error.number==5; }
        assert(invalidSectionSetting && section->member("ForceNewPage",{}).asNumber()==0);
        sectionReport.show(); QApplication::setActiveWindow(&sectionReport);
        auto* sectionPages=sectionReport.findChild<QPrintPreviewWidget*>("access-report-pages");
        auto* sectionSurface=sectionPages->findChild<QGraphicsView*>(); assert(sectionSurface);
        sectionSurface->setFocus(); QApplication::processEvents();
        QTest::keyClick(sectionSurface,Qt::Key_C);
        assert(!sectionReport.isVisible() && sectionReport.close());
        bool closedSection=false;
        try { (void)section->member("Height",{}); }
        catch(const linaccess::VbaRuntimeError& error) { closedSection=error.number==2450; }
        assert(closedSection);
        auto shortSource=pagedSource; shortSource.replace("Height =9000","Height =900"); shortSource.replace("KeepTogether =-1","KeepTogether =0");
        // Freeze the metrics of these synthetic controls, including the
        // underlined split case, without changing application font defaults.
        shortSource.replace("Begin TextBox\n","Begin TextBox\nFontName =\"DejaVu Sans\"\nFontSize =8\n");
        AccessFormPreview fixedGrowth("fixed growth baseline",shortSource,{},db);
        const auto originalName=fixedGrowth.findChild<QLineEdit*>("access-control-Name")->geometry();
        const auto originalInfo=fixedGrowth.findChild<QLineEdit*>("access-control-Info")->geometry();
        const auto originalCanvas=fixedGrowth.findChild<QWidget*>("access-form-canvas")->size();
        assert(fixedGrowth.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==1);
        assert(fixedGrowth.close());
        shortSource.replace("Name =\"Name\"","Name =\"Name\"\nCanGrow =-1");
        AccessFormPreview flowed("flowed report",shortSource,{},db);
        auto* flowedPages=flowed.findChild<QPrintPreviewWidget*>("access-report-pages");
        auto* flowedName=flowed.findChild<QLineEdit*>("access-control-Name");
        assert(flowedName && QFontInfo(flowedName->font()).family()=="DejaVu Sans");
        if(flowedPages->pageCount()!=2) std::cerr<<"CanGrow preview: pages="<<flowedPages->pageCount()<<", width="<<flowedName->width()<<", height="<<flowedName->height()<<", preferred="<<flowedName->sizeHint().height()<<", raw-breaks="<<flowedName->text().count('\n')<<", display-breaks="<<flowedName->displayText().count('\n')<<'\n';
        assert(flowedPages->pageCount()==2);
        assert(makePreviewControlsObject(flowed)->member("Item",{linaccess::VbaValue::string("Name")}).object->member("CanGrow",{}).truthy());
        const auto flowPdf=output.filePath("flowed.pdf"); assert(flowed.exportReportPdf(flowPdf));
        assert(flowed.findChild<QLineEdit*>("access-control-Name")->geometry()==originalName);
        assert(flowed.findChild<QLineEdit*>("access-control-Info")->geometry()==originalInfo);
        assert(flowed.findChild<QWidget*>("access-form-canvas")->size()==originalCanvas);
        assert(flowed.findChild<QLineEdit*>("access-control-Name")->text()==alphaLines.join('\n'));
        if (!reader.isEmpty()) {
            QProcess textReader; textReader.start(reader,{"-layout",flowPdf,"-"});
            assert(textReader.waitForFinished(10000) && textReader.exitCode()==0);
            const auto text=QString::fromUtf8(textReader.readAllStandardOutput()).normalized(QString::NormalizationForm_KC);
            const auto pages=text.split(QChar('\f')); assert(pages.size()>=2);
            assert(pages[0].count("ALPHA_END")==1 && pages[1].count("OMEGA_END")==1);
            assert(QRegularExpression("\\b10\\b").match(pages[0],pages[0].indexOf("ALPHA_END")+9).hasMatch());
            assert(QRegularExpression("\\b20\\b").match(pages[1],pages[1].indexOf("OMEGA_END")+9).hasMatch());
        }
        assert(flowed.close());
        auto parallelSource=shortSource;
        parallelSource.replace("Name =\"Info\"","Name =\"Info\"\nCanGrow =-1\nLeft =2000");
        parallelSource.replace("ControlSource =\"=[id] * 10\"","ControlSource =\"[name]\"");
        parallelSource.replace("Top =400","Top =0");
        AccessFormPreview parallel("parallel growth report",parallelSource,{},db);
        assert(parallel.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==2);
        const auto parallelPdf=output.filePath("parallel.pdf"); assert(parallel.exportReportPdf(parallelPdf));
        if (!reader.isEmpty()) {
            QProcess textReader; textReader.start(reader,{"-layout",parallelPdf,"-"});
            assert(textReader.waitForFinished(10000) && textReader.exitCode()==0);
            const auto text=QString::fromUtf8(textReader.readAllStandardOutput()).normalized(QString::NormalizationForm_KC);
            assert(text.count("ALPHA_END")==2 && text.count("OMEGA_END")==2);
        }
        assert(parallel.close());
        for(int id=1;id<=2;++id) {
            QStringList lines; for(int line=0;line<19;++line) lines.append((id==1 ? "ALPHA " : "OMEGA ")+QString::number(line));
            lines.append(id==1 ? "ALPHA_END" : "OMEGA_END");
            query.prepare("UPDATE records SET name=? WHERE id=?"); query.addBindValue(lines.join('\n')); query.addBindValue(id); assert(query.exec()); query.finish();
        }
        auto stackedSource=shortSource;stackedSource.replace("KeepTogether =0","KeepTogether =-1"); // This fixture isolates stacked growth while requiring a whole detail per page.
        stackedSource.replace("Name =\"Info\"","Name =\"Info\"\nCanGrow =-1");
        stackedSource.replace("ControlSource =\"=[id] * 10\"","ControlSource =\"[name]\"");
        AccessFormPreview stacked("stacked growth report",stackedSource,{},db);
        assert(stacked.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==2);
        const auto stackedPdf=output.filePath("stacked.pdf"); assert(stacked.exportReportPdf(stackedPdf));
        if (!reader.isEmpty()) {
            QProcess textReader; textReader.start(reader,{"-layout",stackedPdf,"-"});
            assert(textReader.waitForFinished(10000) && textReader.exitCode()==0);
            const auto text=QString::fromUtf8(textReader.readAllStandardOutput()).normalized(QString::NormalizationForm_KC);
            const auto pages=text.split(QChar('\f')); assert(pages.size()>=2);
            assert(pages[0].count("ALPHA_END")==2 && pages[1].count("OMEGA_END")==2);
        }
        assert(stacked.findChild<QLineEdit*>("access-control-Name")->geometry()==originalName);
        assert(stacked.findChild<QLineEdit*>("access-control-Info")->geometry()==originalInfo);
        assert(stacked.close());
        // One actual row spans multiple pages; every line must appear once.
        QStringList splitLines;
        for(int line=0;line<125;++line) splitLines.append("SPLIT_"+QString::number(line).rightJustified(3,'0'));
        for(const auto separator:{QChar('\n'),QChar(' ')}) {
            query.prepare("UPDATE records SET name=? WHERE id=1"); query.addBindValue(splitLines.join(separator)); assert(query.exec()); query.finish();
            auto splitSource=shortSource;
            splitSource.replace("RecordSource =\"records\"","RecordSource =\"SELECT * FROM records WHERE id=1\"");
            if(separator==' ') splitSource.replace("Name =\"Name\"","Name =\"Name\"\nFontUnderline =-1");
            AccessFormPreview splitReport("split detail report",splitSource,{},db);
            auto* splitPages=splitReport.findChild<QPrintPreviewWidget*>("access-report-pages");
            assert(splitPages->pageCount()>=2);
            const auto splitPdf=output.filePath("split.pdf"); assert(splitReport.exportReportPdf(splitPdf));
            if(!reader.isEmpty()) {
                QProcess textReader; textReader.start(reader,{"-layout",splitPdf,"-"});
                assert(textReader.waitForFinished(10000) && textReader.exitCode()==0);
                const auto text=QString::fromUtf8(textReader.readAllStandardOutput()).normalized(QString::NormalizationForm_KC);
                int last=-1;
                for(const auto& line:splitLines) { assert(text.count(line)==1); const int at=text.indexOf(line); assert(at>last); last=at; }
                const auto pages=text.split(QChar('\f'));
                assert(pages[0].contains("SPLIT_000") && !pages[0].contains("SPLIT_124"));
                assert(text.contains("1/"+QString::number(splitPages->pageCount())));
            }
            assert(splitReport.findChild<QLineEdit*>("access-control-Name")->geometry()==originalName);
            assert(splitReport.findChild<QLineEdit*>("access-control-Info")->geometry()==originalInfo);
            assert(splitReport.findChild<QWidget*>("access-form-canvas")->size()==originalCanvas);
            assert(splitReport.close());
        }
        QFile protectedFlow(flowPdf); assert(protectedFlow.open(QIODevice::ReadOnly)); const auto completeFlow=protectedFlow.readAll(); protectedFlow.close();
        query.prepare("UPDATE records SET name=? WHERE id=1"); query.addBindValue(QString("LONG\n").repeated(400)); assert(query.exec()); query.finish();
        AccessFormPreview tooLong("too long growing report",shortSource,{},db);
        assert(!tooLong.exportReportPdf(flowPdf));
        assert(tooLong.findChild<QLineEdit*>("access-control-Name")->geometry()==originalName);
        assert(tooLong.findChild<QLineEdit*>("access-control-Info")->geometry()==originalInfo);
        assert(protectedFlow.open(QIODevice::ReadOnly) && protectedFlow.readAll()==completeFlow);
        assert(tooLong.close());
        assert(query.exec("UPDATE records SET name=CASE id WHEN 1 THEN 'first' ELSE 'second' END")); query.finish();
        assert(banded.close());
    }
    AccessFormPreview report("report",source,code,db);
    assert(!report.cancelledByOpen() && report.hasDataSource());
    assert(report.eventResult("OnOpen") && report.eventResult("OnOpen")->status==linaccess::VbaExecutionStatus::Completed);
    assert(!report.eventResult("OnNoData"));
    auto* name = report.findChild<QLineEdit*>("access-control-Name");
    auto* info = report.findChild<QLineEdit*>("access-control-Info");
    auto* save = report.findChild<QPushButton*>("access-save-record");
    assert(name && name->text()=="first" && name->isReadOnly());
    assert(info && info->text()=="1:0"); assert(save && !save->isEnabled());
    assert(trace()==QStringList{"open"});
    auto reports = makePreviewReportsObject(report);
    assert(reports->member("Count",{}).asNumber()==1);
    assert(makePreviewFormsObject(report)->member("Count",{}).asNumber()==0);
    assert(reports->item("report").object->member("Name",{}).asText()=="report");
    bool readOnly = false;
    try { reports->item("report").object->assignItem("Name",linaccess::VbaValue::string("forbidden")); }
    catch(const linaccess::VbaRuntimeError& error) { readOnly=error.number==2448; }
    assert(readOnly && name->text()=="first");
    assert(query.exec("SELECT name FROM records WHERE id=1") && query.next() && query.value(0).toString()=="first"); query.finish();
    bool missing = false;
    try { (void)reports->item("missing"); } catch(const linaccess::VbaRuntimeError& error) { missing=error.number==2451; }
    assert(missing);
    assert(report.close());
    assert(report.eventResult("OnClose") && report.eventResult("OnClose")->status==linaccess::VbaExecutionStatus::Completed);
    assert(trace()==(QStringList{"open","close"}));
    clear();
    auto tableSource = source; tableSource.replace("RecordSource =\"ranked\"","RecordSource =\"records\"");
    AccessFormPreview tableReport("table report",tableSource,code,db);
    assert(tableReport.hasDataSource());
    assert(tableReport.findChild<QLineEdit*>("access-control-Name")->isReadOnly());
    assert(!tableReport.findChild<QPushButton*>("access-save-record")->isEnabled());
    assert(tableReport.close()); clear();
    auto cancelCode = code;
    cancelCode.replace("Sub Report_Open(Cancel As Integer)","Sub Report_Open(Cancel As Integer)\nCancel = -1");
    AccessFormPreview cancelled("cancelled",source,cancelCode,db);
    assert(cancelled.cancelledByOpen() && !cancelled.hasDataSource());
    assert(cancelled.eventResult("OnOpen")->cancelled && !cancelled.eventResult("OnNoData"));
    assert(trace()==QStringList{"open"}); clear();
    assert(query.exec("DELETE FROM records")); query.finish();
    AccessFormPreview empty("empty",source,code,db);
    assert(empty.hasDataSource() && !empty.cancelledByOpen());
    assert(empty.eventResult("OnNoData") && empty.eventResult("OnNoData")->status==linaccess::VbaExecutionStatus::Completed);
    assert(trace()==(QStringList{"open","nodata"}));
    assert(empty.close()); clear();
    auto noDataCancel = code; noDataCancel.replace("Cancel = 0","Cancel = -1");
    AccessFormPreview noRows("no rows",source,noDataCancel,db);
    assert(noRows.cancelledByOpen() && noRows.eventResult("OnNoData")->cancelled);
    assert(trace()==(QStringList{"open","nodata"})); clear();
    auto unavailable = source; unavailable.replace("RecordSource =\"ranked\"","RecordSource =\"missing\"");
    AccessFormPreview missingSource("missing source",unavailable,code,db);
    assert(!missingSource.hasDataSource() && !missingSource.eventResult("OnNoData"));
    assert(trace()==QStringList{"open"}); assert(missingSource.close());
}

void testDirectPrintOutTarget() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","direct-printout-target");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery q(db);
    assert(q.exec("CREATE TABLE DirectPrintRows(ID INTEGER PRIMARY KEY, Note TEXT)"));
    assert(q.exec("INSERT INTO DirectPrintRows VALUES(1,'DIRECT_PAGE_FIRST'),(2,'DIRECT_PAGE_SECOND')"));q.finish();
    const QJsonObject definition{{"sql","SELECT ID,Note FROM DirectPrintRows ORDER BY ID"},{"title","Direct output"},{"detail_force_new_page",2}};
    const auto packet=nativeStoredReport("Direct selected printer",definition,db);
    auto layout=packet.layout;
    QByteArray printerData(8,'\0');
    const auto word=[&](int at,unsigned value){printerData[at]=static_cast<char>(value&255);printerData[at+1]=static_cast<char>((value>>8)&255);};
    word(0,8);printerData.append("driver");printerData.append('\0');
    word(2,printerData.size());printerData.append("Direct_Receipt");printerData.append('\0');
    word(4,printerData.size());printerData.append("USB001");printerData.append('\0');word(6,0);
    layout.replace("Begin Report\n","Begin Report\nPrtDevNames = Begin\n0x"+printerData.toHex()+"\nEnd\n");
    QMainWindow parent;parent.show();
    AccessFormPreview report(packet.name,layout,{},db,&parent,false,{},std::nullopt,0,-1,packet.recordSource);
    report.show();QApplication::setActiveWindow(&report);QApplication::processEvents();assert(report.isActiveWindow());
    auto* pages=report.findChild<QPrintPreviewWidget*>("access-report-pages");assert(report.hasDataSource()&&pages&&pages->pageCount()==2);
    const auto commands=makePreviewApplicationObject(report)->member("DoCmd",{}).object;
    const auto reports=makePreviewReportsObject(report);assert(reports->member("Count",{}).asNumber()==1);
    const auto root=makePreviewFormObject(report);assert(root->item("Note").asText()=="DIRECT_PAGE_FIRST");
    QTemporaryDir output;assert(output.isValid());int calls=0,prompts=0;
    QTimer watchdog;QObject::connect(&watchdog,&QTimer::timeout,&report,[&]{if(auto* dialog=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget())){++prompts;dialog->reject();}});watchdog.start(1);
    const auto reject=[&](const QStringList& queues,const std::vector<VbaValue>& args,int expected){
        int error=0;
        ScopedNativeReportOutputTestBackend target({"Direct_Default",queues,[&](const QString&,QPrinter&){++calls;throw VbaRuntimeError(3251,"Unexpected printer selection");}});
        try{commands->member("PrintOut",args);}catch(const VbaRuntimeError& failure){error=failure.number;}
        assert(error==expected&&calls==0&&prompts==0&&report.isVisible());
    };
    reject({"Direct_Default"},{},3251);
    reject({"Direct_Default","direct_receipt"},{},3251);
    reject({"Direct_Default","Direct_Receipt"},{VbaValue::integer(2),VbaValue::integer(3),VbaValue::integer(3)},5);
    const auto rangePdf=output.filePath("range.pdf");
    {
        ScopedNativeReportOutputTestBackend target({"Direct_Default",{"Direct_Default","Direct_Receipt"},[&](const QString& name,QPrinter& printer){
            assert(name=="Direct_Receipt"&&!QApplication::activeModalWidget());++calls;
            printer.setOutputFormat(QPrinter::PdfFormat);printer.setOutputFileName(rangePdf);
        }});
        NativeStandardModuleHost host(&report,db,[]{});
        const auto result=executeVbaProcedure("Public Sub PrintSelected()\nDoCmd.PrintOut acPages, 2, 2, acHigh, Copies:=2, CollateCopies:=True\nEnd Sub","PrintSelected",host);
        assert(result.status==VbaExecutionStatus::Completed);
    }
    assert(calls==1&&prompts==0&&reports->member("Count",{}).asNumber()==1&&root->item("Note").asText()=="DIRECT_PAGE_FIRST");
    const auto markerCount=[&](const QString& path,const QString& wanted,const QString& absent,int count){
        QFile file(path);assert(file.open(QIODevice::ReadOnly)&&file.read(5)=="%PDF-");const auto bytes=file.readAll();
        const QRegularExpression pagePattern("/Type\\s*/Page(?:\\s|/|>)");auto matches=pagePattern.globalMatch(QString::fromLatin1(bytes));int total=0;while(matches.hasNext()){matches.next();++total;}assert(total==count);file.close();
        const auto reader=QStandardPaths::findExecutable("pdftotext");
        if(!reader.isEmpty()){QProcess text;text.start(reader,{"-layout",path,"-"});assert(text.waitForFinished(10000)&&text.exitCode()==0);const auto value=QString::fromUtf8(text.readAllStandardOutput());assert(value.count(wanted)==count&&!value.contains(absent));}
    };
    markerCount(rangePdf,"DIRECT_PAGE_SECOND","DIRECT_PAGE_FIRST",2);
    int failure=0;
    {
        ScopedNativeReportOutputTestBackend target({"Direct_Default",{"Direct_Default","Direct_Receipt"},[&](const QString& name,QPrinter&){assert(name=="Direct_Receipt");++calls;throw VbaRuntimeError(2501,"Simulated output cancellation");}});
        try{commands->member("PrintOut",{});}catch(const VbaRuntimeError& error){failure=error.number;}
    }
    assert(failure==2501&&calls==2&&prompts==0&&reports->member("Count",{}).asNumber()==1&&root->item("Note").asText()=="DIRECT_PAGE_FIRST");
    watchdog.stop();assert(report.close());
}


void testImportedReportPageGeometry() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","imported-portable-page");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery query(db);
    assert(query.exec("CREATE TABLE PortablePageRows(ID INTEGER PRIMARY KEY, Note TEXT)"));
    assert(query.exec("INSERT INTO PortablePageRows VALUES(1,'PORTABLE_PAGE_WITNESS')"));query.finish();
    QByteArray mip(56,'\0'),mode(156,'\0');
    const auto put32=[](QByteArray& bytes,int at,quint32 value){for(int j=0;j<4;++j)bytes[at+j]=static_cast<char>((value>>(j*8))&255);};
    const auto put16=[](QByteArray& bytes,int at,unsigned value){bytes[at]=static_cast<char>(value&255);bytes[at+1]=static_cast<char>((value>>8)&255);};
    const int words[]{1440,720,360,144,0,5000,900,1,1,360,0,1953,1,1};
    for(int i=0;i<14;++i)put32(mip,i*4,words[i]);
    put16(mode,36,156);put32(mode,40,0x1|0x2);put16(mode,44,1);put16(mode,46,9);
    const QByteArray source="Begin Report\nRecordSource =\"PortablePageRows\"\nWidth =5000\nPrtMip = Begin\n0x"+mip.toHex()+"\nEnd\nPrtDevMode = Begin\n0x"+mode.toHex()+"\nEnd\nBegin Section\nHeight =900\nBegin TextBox\nName =\"Note\"\nControlSource =\"Note\"\nLeft =0\nTop =0\nWidth =4200\nHeight =400\nEnd\nEnd\nEnd\n";
    const auto selection=parseAccessReportPrinterSelection(QString::fromUtf8(source));
    const auto layout=nativeImportedReportPageLayout(selection);
    const auto verify=[&](const QPageLayout& actual){
        const auto size=actual.pageSize().size(QPageSize::Millimeter);const auto margins=actual.margins(QPageLayout::Millimeter);
        const auto near=[](double a,double b){return std::abs(a-b)<0.25;};
        assert(actual.isValid()&&actual.orientation()==QPageLayout::Portrait&&near(size.width(),210)&&near(size.height(),297)&&near(margins.left(),25.4)&&near(margins.top(),12.7)&&near(margins.right(),6.35)&&near(margins.bottom(),2.54));
    };
    assert(layout);verify(*layout);
    auto unknown=selection;unknown.publicDevMode->paperSize=141;assert(!nativeImportedReportPageLayout(unknown));
    auto scaled=selection;scaled.publicDevMode->scale=90;assert(!nativeImportedReportPageLayout(scaled));
    auto columns=selection;columns.prtMip->itemsAcross=2;assert(!nativeImportedReportPageLayout(columns));
    auto dataOnly=selection;dataOnly.prtMip->dataOnly=true;assert(!nativeImportedReportPageLayout(dataOnly));
    auto customDetail=selection;customDetail.prtMip->defaultSize=false;assert(nativeImportedReportPageLayout(customDetail));
    customDetail.prtMip->itemHeight=0;assert(!nativeImportedReportPageLayout(customDetail));
    AccessFormPreview report("Portable imported page",source,{},db);
    report.show();QApplication::setActiveWindow(&report);QApplication::processEvents();
    auto* pages=report.findChild<QPrintPreviewWidget*>("access-report-pages");
    auto* pageView=report.findChild<QWidget*>("access-report-page-view");
    assert(pages&&pageView&&pageView->property("la_page_setup_origin").toString()=="imported_access");
    std::optional<QPageLayout> preview;
    const auto watched=QObject::connect(pages,&QPrintPreviewWidget::paintRequested,pages,[&](QPrinter* printer){preview=printer->pageLayout();});
    pages->updatePreview();QObject::disconnect(watched);assert(preview);verify(*preview);
    QTemporaryDir directory;assert(directory.isValid());const auto pdf=directory.filePath("portable-page.pdf");assert(report.exportReportPdf(pdf));
    const auto infoTool=QStandardPaths::findExecutable("pdfinfo"),textTool=QStandardPaths::findExecutable("pdftotext");
    if(!infoTool.isEmpty()){
        QProcess info;info.start(infoTool,{pdf});assert(info.waitForFinished(10000)&&info.exitCode()==0);
        const auto text=QString::fromUtf8(info.readAllStandardOutput());
        const auto dimensions=QRegularExpression(R"((?mi)^Page size:\s+([0-9.]+)\s*x\s*([0-9.]+)\s*pts)").match(text);
        assert(dimensions.hasMatch()&&std::abs(dimensions.captured(1).toDouble()-595.276)<1.2&&std::abs(dimensions.captured(2).toDouble()-841.890)<1.2);
    }
    if(!textTool.isEmpty()){
        QProcess reader;reader.start(textTool,{"-bbox",pdf,"-"});assert(reader.waitForFinished(10000)&&reader.exitCode()==0);
        const auto text=QString::fromUtf8(reader.readAllStandardOutput());
        const auto marker=QRegularExpression(R"re(<word xMin="([0-9.]+)" yMin="([0-9.]+)"[^>]*>PORTABLE_PAGE_WITNESS</word>)re").match(text);
        assert(marker.hasMatch());
        const double x=marker.captured(1).toDouble(),y=marker.captured(2).toDouble();
        assert(x>=71&&x<92&&y>=35&&y<66); // margins 72pt and 36pt, then field inset / font height
    }
    assert(report.close());
}



void testImportedReportPageStore() {
    using namespace linaccess;
    namespace store=linaccess::imported_report_page_store;
    auto db=QSqlDatabase::addDatabase("QSQLITE","imported-printer-design-store");
    db.setDatabaseName(":memory:");assert(db.open());QSqlQuery q(db);
    assert(q.exec("CREATE TABLE _la_objects(kind TEXT,name TEXT,definition TEXT,PRIMARY KEY(kind,name))"));
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,status TEXT,format TEXT,source_bytes BLOB,source_sha256 TEXT)"));
    const QString name="Gerätebericht",origin(64,'a'),otherOrigin(64,'b');
    const QByteArray source="Begin Report\nWidth =4000\nEnd\n",code="Option Compare Database\n";
    const auto add=[&](QString kind,QString name,QString status,QString format,QByteArray bytes,QString origin){
        assert(q.prepare("INSERT INTO _la_access_artifacts(kind,name,status,format,source_bytes,source_sha256) VALUES(?,?,?,?,?,?)"));
        q.addBindValue(kind);q.addBindValue(name);q.addBindValue(status);q.addBindValue(format);q.addBindValue(bytes);q.addBindValue(origin);
        assert(q.exec());q.finish();
    };
    add("report",name,"source_only","access-saveastext",source,origin);
    add("vba","Report_"+name,"source_only","vbide-export",code,origin);
    const auto identity=store::identify(db,name,source,code);assert(identity&&identity->origin==origin&&identity->layoutHash==store::hash(source)&&identity->codeHash==store::hash(code));
    assert(!store::identify(db,name.toUpper(),source,code));
    assert(!store::identify(db,name,source+" ",code)&&!store::identify(db,name,source,code+" "));
    assert(!store::load(db,*identity)&&!store::tableExists(db,"_la_imported_report_page_setup"));
    const QPageLayout paper(QPageSize(QSizeF(85,250),QPageSize::Millimeter,{},QPageSize::ExactMatch),QPageLayout::Portrait,QMarginsF(3,5,3,5),QPageLayout::Millimeter);
    const AccessReportPrinterSelection selected{AccessReportPrinterKind::Named,"Exact_Queue"};
    const auto refused=[&](auto action,int expected){int error=0;try{action();}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==expected);};
    store::save(db,*identity,source,code,paper,selected,std::nullopt);
    const auto saved=store::load(db,*identity);
    assert(saved&&saved->printer.kind==AccessReportPrinterKind::Named&&saved->printer.device=="Exact_Queue"&&saved->layout.isEquivalentTo(paper));
    refused([&]{store::save(db,*identity,source,code,paper,selected,std::nullopt);},3420);
    refused([&]{store::save(db,*identity,source,code,paper,{},saved->raw);},3251);
    assert(store::load(db,*identity)->raw==saved->raw);
    // Exact bytes are unchanged, and an ambiguous source/name cannot reuse the overlay.
    assert(q.exec("SELECT source_bytes,source_sha256 FROM _la_access_artifacts ORDER BY id")&&q.next()&&q.value(0).toByteArray()==source&&q.value(1).toString()==origin&&q.next()&&q.value(0).toByteArray()==code&&q.value(1).toString()==origin&&!q.next());q.finish();
    add("report",name,"source_only","access-saveastext",source,otherOrigin);
    assert(!store::identify(db,name,source,code));
    refused([&]{store::save(db,*identity,source,code,paper,selected,saved->raw);},3420);
    assert(q.exec("DELETE FROM _la_access_artifacts WHERE id=3"));q.finish();
    assert(q.prepare("UPDATE _la_access_artifacts SET source_bytes=? WHERE kind='report'"));q.addBindValue(source+" ");assert(q.exec());q.finish();
    assert(!store::identify(db,name,source,code));
    const auto changed=store::identify(db,name,source+" ",code);assert(changed&&*changed!=*identity&&!store::load(db,*changed));
    refused([&]{store::save(db,*identity,source,code,paper,selected,saved->raw);},3420);
    add("report",name.toUpper(),"source_only","access-saveastext",source+" ",origin);assert(!store::identify(db,name,source+" ",code));
    assert(q.exec("DELETE FROM _la_access_artifacts WHERE id=3"));q.finish();
    assert(q.prepare("INSERT INTO _la_objects VALUES('report',?,'{}')"));q.addBindValue(name);assert(q.exec());q.finish();
    assert(!store::identify(db,name,source+" ",code));
    assert(q.exec("DELETE FROM _la_objects"));q.finish();
    assert(q.prepare("UPDATE _la_access_artifacts SET source_sha256=? WHERE kind='vba'"));q.addBindValue(otherOrigin);assert(q.exec());q.finish();
    assert(!store::identify(db,name,source+" ",code));
    assert(q.exec("DELETE FROM _la_access_artifacts WHERE kind='vba'"));q.finish();
    assert(!store::identify(db,name,source+" ",code));
    const auto noCode=store::identify(db,name,source+" ",{});assert(noCode&&!store::load(db,*noCode));
    store::save(db,*noCode,source+" ",{},paper,{AccessReportPrinterKind::Default,{}},std::nullopt);
    assert(store::load(db,*noCode)->printer.kind==AccessReportPrinterKind::Default);
    // A corrupted exact row fails rather than falling back to default.
    assert(q.exec("UPDATE _la_imported_report_page_setup SET settings='{}'"));q.finish();
    refused([&]{(void)store::load(db,*noCode);},3251);
    refused([&]{store::save(db,*noCode,source+" ",{},paper,selected,std::nullopt);},3251);
    assert(q.exec("SELECT count(*) FROM _la_imported_report_page_setup")&&q.next()&&q.value(0).toInt()==2);q.finish();
}

void testNativeReportPrinterDesign() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-printer-design");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery q(db);
    assert(q.exec("CREATE TABLE PrinterDesignRows(ID INTEGER PRIMARY KEY, Note TEXT)"));
    assert(q.exec("INSERT INTO PrinterDesignRows VALUES(1,'NATIVE_PRINTER_FIRST'),(2,'NATIVE_PRINTER_SECOND')"));
    assert(q.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY AUTOINCREMENT, source_sha256 TEXT NOT NULL, source_filename TEXT NOT NULL, kind TEXT NOT NULL, name TEXT NOT NULL, status TEXT NOT NULL, format TEXT NOT NULL, detail TEXT NOT NULL, source_bytes BLOB, UNIQUE(source_sha256,kind,name,format))"));q.finish();
    const QString name="Native selected queue";
    const QJsonObject def{{"sql","SELECT ID,Note FROM PrinterDesignRows ORDER BY ID"},{"title","Selected output"},{"detail_force_new_page",2}};
    (void)nativeStoredReport(name,def,db);(void)storeNativeDesign(db,"report",name,def,std::nullopt);
    QTemporaryDir output;assert(output.isValid());const auto pdf=output.filePath("native-queue.pdf");
    const auto stored=loadNativeStoredReport(db,name);assert(stored);int calls=0;
    QMainWindow parent;parent.show();
    {
        ScopedNativeReportOutputTestBackend backend({"System_Default",{"System_Default","Explicit_Queue"},[&](const QString&,QPrinter&){++calls;assert(false);}});
        AccessFormPreview report(stored->name,stored->layout,stored->code,db,&parent,false,{},std::nullopt,0,-1,stored->recordSource);report.show();QApplication::setActiveWindow(&report);QApplication::processEvents();
        const auto configure=[&](bool accept){
            QTimer::singleShot(0,[&]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="access-report-page-setup-dialog");
                auto* save=dialog->findChild<QCheckBox*>("report-page-save");auto* printer=dialog->findChild<QComboBox*>("report-page-printer");auto* paper=dialog->findChild<QComboBox*>("report-page-paper");
                assert(save&&save->isEnabled()&&printer&&!printer->isEnabled()&&paper);save->setChecked(true);assert(printer->isEnabled());
                printer->setCurrentIndex(printer->findData(QStringLiteral("Explicit_Queue")));assert(printer->currentData().toString()=="Explicit_Queue");
                paper->setCurrentIndex(paper->findData(QPageSize::Custom));
                dialog->findChild<QDoubleSpinBox*>("report-page-width")->setValue(200);
                dialog->findChild<QDoubleSpinBox*>("report-page-height")->setValue(250);
                for(const auto* edge:{"left","right","top","bottom"})dialog->findChild<QDoubleSpinBox*>(QString("report-page-")+edge)->setValue(10);
                dialog->findChild<QDialogButtonBox*>("report-page-buttons")->button(accept?QDialogButtonBox::Ok:QDialogButtonBox::Cancel)->click();
            });
            report.findChild<QAction*>("access-report-page-setup")->trigger();
        };
        const auto before=findNativeDocument(db,"report",name);assert(before);
        configure(false);assert(findNativeDocument(db,"report",name)->definition==before->definition&&calls==0);
        configure(true);const auto saved=findNativeDocument(db,"report",name);assert(saved&&saved->definition!=before->definition&&calls==0);
        const auto settings=QJsonDocument::fromJson(saved->definition.toUtf8()).object().value("page_setup").toObject();
        assert(settings.value("printer").toObject().value("kind").toString()=="named"&&settings.value("printer").toObject().value("device").toString()=="Explicit_Queue");
        assert(settings.value("width_mm").toDouble()==200&&settings.value("height_mm").toDouble()==250);
        assert(report.close());
    }
    const auto reopened=loadNativeStoredReport(db,name);assert(reopened&&reopened->layout==stored->layout);
    AccessFormPreview report(reopened->name,reopened->layout,reopened->code,db,&parent,false,{},std::nullopt,0,-1,reopened->recordSource);report.show();QApplication::setActiveWindow(&report);QApplication::processEvents();
    const auto commands=makePreviewApplicationObject(report)->member("DoCmd",{}).object;
    assert(report.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==2);
    {
        ScopedNativeReportOutputTestBackend absent({"System_Default",{"System_Default","explicit_queue"},[&](const QString&,QPrinter&){++calls;assert(false);}});
        int error=0;try{commands->member("PrintOut",{});}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251&&calls==0);
    }
    {
        ScopedNativeReportOutputTestBackend available({"System_Default",{"System_Default","Explicit_Queue"},[&](const QString& queue,QPrinter& printer){assert(queue=="Explicit_Queue"&&!QApplication::activeModalWidget());++calls;printer.setOutputFormat(QPrinter::PdfFormat);printer.setOutputFileName(pdf);}});
        commands->member("PrintOut",{});
    }
    QFile file(pdf);assert(calls==1&&file.open(QIODevice::ReadOnly)&&file.read(5)=="%PDF-");const auto bytes=file.readAll();file.close();
    QRegularExpression pagePattern("/Type\\s*/Page(?:\\s|/|>)");auto matches=pagePattern.globalMatch(QString::fromLatin1(bytes));int total=0;while(matches.hasNext()){matches.next();++total;}assert(total==2);
    const auto info=QStandardPaths::findExecutable("pdfinfo");if(!info.isEmpty()) {QProcess tool;tool.start(info,{pdf});assert(tool.waitForFinished(10000)&&tool.exitCode()==0);QRegularExpression dimensions(R"((?mi)^Page size:\s+([0-9.]+)\s*x\s*([0-9.]+)\s*pts)");const auto size=dimensions.match(QString::fromUtf8(tool.readAllStandardOutput()));assert(size.hasMatch()&&std::abs(size.captured(1).toDouble()-566.9)<1.2&&std::abs(size.captured(2).toDouble()-708.7)<1.2);}
    assert(report.close());
}


void testImportedReportPrinterDesign() {
    using namespace linaccess;
    namespace store=linaccess::imported_report_page_store;
    auto db=QSqlDatabase::addDatabase("QSQLITE","imported-printer-design");
    db.setDatabaseName(":memory:");assert(db.open());QSqlQuery q(db);
    assert(q.exec("CREATE TABLE ReceiptRows(ID INTEGER PRIMARY KEY, Note TEXT)"));
    assert(q.exec("INSERT INTO ReceiptRows VALUES(1,'IMPORTED_QUEUE_FIRST'),(2,'IMPORTED_QUEUE_SECOND')"));
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,status TEXT,format TEXT,source_bytes BLOB,source_sha256 TEXT)"));q.finish();
    const QString name="Imported receipt",origin(64,'c');
    QByteArray mip(56,'\0'),mode(156,'\0');
    const auto put32=[](QByteArray& bytes,int at,quint32 value){for(int j=0;j<4;++j)bytes[at+j]=static_cast<char>((value>>(8*j))&255);};
    const auto put16=[](QByteArray& bytes,int at,unsigned value){bytes[at]=static_cast<char>(value&255);bytes[at+1]=static_cast<char>((value>>8)&255);};
    const int fields[]{170,170,170,170,0,4000,800,0,1,0,0,1953,1,1};
    for(int i=0;i<14;++i)put32(mip,i*4,fields[i]);put16(mode,36,156);put32(mode,40,0x1|0x2);put16(mode,44,1);put16(mode,46,141);
    const QByteArray source=QByteArray("Begin Report\nRecordSource =\"SELECT ID,Note FROM ReceiptRows ORDER BY ID\"\nWidth =4000\nPrtMip = Begin\n0x")+
        mip.toHex()+"\nEnd\nPrtDevMode = Begin\n0x"+mode.toHex()+"\nEnd\nBegin Section\nHeight =600\nBegin TextBox\nName =\"Note\"\nControlSource =\"Note\"\nLeft =100\nTop =100\nWidth =3700\nHeight =300\nEnd\nEnd\nEnd\n";
    assert(q.prepare("INSERT INTO _la_access_artifacts(kind,name,status,format,source_bytes,source_sha256) VALUES('report',?,'source_only','access-saveastext',?,?)"));
    q.addBindValue(name);q.addBindValue(source);q.addBindValue(origin);assert(q.exec());q.finish();
    const auto identity=store::identify(db,name,source,{});assert(identity);
    const auto original=parseAccessReportPrinterSelection(QString::fromUtf8(source));
    assert(original.prtMip&&original.publicDevMode&&original.publicDevMode->paperSize==141&&!nativeImportedReportPageLayout(original));
    assert(importedReportPageReplacementEligible(parseAccessFormLayout(QString::fromUtf8(source)),original));
    auto invalid=original;invalid.prtMip->itemWidth=3900;assert(!importedReportPageReplacementEligible(parseAccessFormLayout(QString::fromUtf8(source)),invalid));
    invalid=original;invalid.prtMip->itemHeight=200;assert(!importedReportPageReplacementEligible(parseAccessFormLayout(QString::fromUtf8(source)),invalid));
    invalid=original;invalid.publicDevMode->scale=90;assert(!importedReportPageReplacementEligible(parseAccessFormLayout(QString::fromUtf8(source)),invalid));
    QTemporaryDir output;assert(output.isValid());const auto pdf=output.filePath("imported-queue.pdf");
    int calls=0;
    QMainWindow parent;parent.show();
    const auto refused=[&](AccessFormPreview& report){int error=0;try{makePreviewApplicationObject(report)->member("DoCmd",{}).object->member("PrintOut",{});}catch(const VbaRuntimeError& failure){error=failure.number;}assert(error==3251);};
    {
        ScopedNativeReportOutputTestBackend backend({"System_Default",{"System_Default","Explicit_Receipt"},[&](const QString&,QPrinter&){++calls;assert(false);}});
        AccessFormPreview report(name,source,{},db,&parent);report.show();QApplication::setActiveWindow(&report);QApplication::processEvents();
        refused(report);assert(calls==0&&!store::load(db,*identity));
        const auto configure=[&](bool accept){
            QTimer::singleShot(0,[&]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="access-report-page-setup-dialog");
                auto* save=dialog->findChild<QCheckBox*>("report-page-save");auto* printer=dialog->findChild<QComboBox*>("report-page-printer");auto* paper=dialog->findChild<QComboBox*>("report-page-paper");
                assert(save&&save->isEnabled()&&printer&&!printer->isEnabled()&&paper&&paper->currentData().toInt()==-1);save->setChecked(true);assert(printer->isEnabled());
                printer->setCurrentIndex(printer->findData(QStringLiteral("Explicit_Receipt")));assert(printer->currentData().toString()=="Explicit_Receipt");
                paper->setCurrentIndex(paper->findData(QPageSize::Custom));
                dialog->findChild<QDoubleSpinBox*>("report-page-width")->setValue(85);
                dialog->findChild<QDoubleSpinBox*>("report-page-height")->setValue(150);
                for(const auto* edge:{"left","right","top","bottom"})dialog->findChild<QDoubleSpinBox*>(QString("report-page-")+edge)->setValue(3);
                dialog->findChild<QDialogButtonBox*>("report-page-buttons")->button(accept?QDialogButtonBox::Ok:QDialogButtonBox::Cancel)->click();
            });
            report.findChild<QAction*>("access-report-page-setup")->trigger();
        };
        configure(false);assert(!store::load(db,*identity)&&calls==0);refused(report);
        configure(true);const auto saved=store::load(db,*identity);assert(saved&&saved->printer.device=="Explicit_Receipt"&&calls==0);
        auto* view=report.findChild<QWidget*>("access-report-page-view");assert(view&&view->property("la_page_setup_origin").toString()=="imported_local_design");
        assert(report.close());
    }
    {
        AccessFormPreview report(name,source,{},db,&parent);report.show();QApplication::setActiveWindow(&report);QApplication::processEvents();
        assert(report.findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==1);
        {
            ScopedNativeReportOutputTestBackend absent({"System_Default",{"System_Default","explicit_receipt"},[&](const QString&,QPrinter&){++calls;assert(false);}});
            refused(report);assert(calls==0);
        }
        {
            ScopedNativeReportOutputTestBackend available({"System_Default",{"System_Default","Explicit_Receipt"},[&](const QString& queue,QPrinter& printer){assert(queue=="Explicit_Receipt"&&!QApplication::activeModalWidget());++calls;printer.setOutputFormat(QPrinter::PdfFormat);printer.setOutputFileName(pdf);}});
            makePreviewApplicationObject(report)->member("DoCmd",{}).object->member("PrintOut",{});
        }
        assert(report.close());
    }
    QFile file(pdf);assert(calls==1&&file.open(QIODevice::ReadOnly)&&file.read(5)=="%PDF-");file.close();
    const auto reader=QStandardPaths::findExecutable("pdftotext");
    if(!reader.isEmpty()) {QProcess tool;tool.start(reader,{pdf,"-"});assert(tool.waitForFinished(10000)&&tool.exitCode()==0);const auto text=tool.readAllStandardOutput();assert(text.contains("IMPORTED_QUEUE_FIRST")&&text.contains("IMPORTED_QUEUE_SECOND"));}
    const auto info=QStandardPaths::findExecutable("pdfinfo");
    if(!info.isEmpty()) {QProcess tool;tool.start(info,{pdf});assert(tool.waitForFinished(10000)&&tool.exitCode()==0);QRegularExpression dimensions(R"((?mi)^Page size:\s+([0-9.]+)\s*x\s*([0-9.]+)\s*pts)");const auto size=dimensions.match(QString::fromUtf8(tool.readAllStandardOutput()));assert(size.hasMatch()&&std::abs(size.captured(1).toDouble()-240.94)<1.2&&std::abs(size.captured(2).toDouble()-425.2)<1.2);}
    assert(q.exec("SELECT source_bytes,source_sha256 FROM _la_access_artifacts")&&q.next()&&q.value(0).toByteArray()==source&&q.value(1).toString()==origin&&!q.next());q.finish();
    const auto revised=source+"\n";
    assert(q.prepare("UPDATE _la_access_artifacts SET source_bytes=?"));q.addBindValue(revised);assert(q.exec());q.finish();
    const auto newIdentity=store::identify(db,name,revised,{});assert(newIdentity&&*newIdentity!=*identity&&!store::load(db,*newIdentity));
    {
        ScopedNativeReportOutputTestBackend backend({"System_Default",{"System_Default","Explicit_Receipt"},[&](const QString&,QPrinter&){++calls;assert(false);}});
        AccessFormPreview changed(name,revised,{},db,&parent);changed.show();QApplication::setActiveWindow(&changed);QApplication::processEvents();
        refused(changed);assert(calls==1&&changed.close());
    }
}

void testImportedReportFixedItemSize() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","fixed-imported-report-items");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery q(db);
    assert(q.exec("CREATE TABLE ItemSizeRows(ID INTEGER PRIMARY KEY, Note TEXT)"));
    assert(q.exec("INSERT INTO ItemSizeRows VALUES(1,'FIXED_ITEM_FIRST'),(2,'FIXED_ITEM_SECOND'),(3,'FIXED_ITEM_THIRD')"));q.finish();
    const auto source=[&](int detailWidth,int detailHeight,bool defaultSize) {
        QByteArray mip(56,'\0'),mode(156,'\0');
        const auto put32=[](QByteArray& bytes,int at,quint32 value){for(int j=0;j<4;++j)bytes[at+j]=static_cast<char>((value>>(8*j))&255);};
        const auto put16=[](QByteArray& bytes,int at,unsigned value){bytes[at]=static_cast<char>(value&255);bytes[at+1]=static_cast<char>((value>>8)&255);};
        const int fields[]{720,720,720,720,0,detailWidth,detailHeight,defaultSize?1:0,1,0,0,1953,1,1};
        for(int i=0;i<14;++i)put32(mip,i*4,fields[i]);put16(mode,36,156);put32(mode,40,0x1|0x2);put16(mode,44,1);put16(mode,46,9);
        return QByteArray("Begin Report\nRecordSource =\"SELECT ID,Note FROM ItemSizeRows ORDER BY ID\"\nWidth =5000\nPrtMip = Begin\n0x")+mip.toHex()+"\nEnd\nPrtDevMode = Begin\n0x"+mode.toHex()+"\nEnd\nBegin Section\nHeight =600\nBegin TextBox\nName =\"Note\"\nControlSource =\"Note\"\nLeft =100\nTop =100\nWidth =4000\nHeight =300\nEnd\nEnd\nEnd\n";
    };
    QTemporaryDir output;assert(output.isValid());
    const auto pdf=output.filePath("fixed-items.pdf"),defaultPdf=output.filePath("default-items.pdf");
    const auto valid=[&](const QString& name,const QByteArray& layout,const QString& path) {
        AccessFormPreview report(name,layout,{},db);report.show();QApplication::processEvents();
        auto* pages=report.findChild<QPrintPreviewWidget*>("access-report-pages");auto* view=report.findChild<QWidget*>("access-report-page-view");
        assert(pages&&view&&view->property("la_page_setup_origin").toString()=="imported_access"&&pages->pageCount()==1);
        auto* note=report.findChild<QLineEdit*>("access-control-Note");assert(note);const auto geometry=note->geometry();
        assert(report.exportReportPdf(path)&&note->geometry()==geometry&&report.close());
    };
    valid("Explicit fixed items",source(5000,2880,false),pdf);
    valid("Default design items",source(5000,2880,true),defaultPdf);
    const auto reader=QStandardPaths::findExecutable("pdftotext");
    if(!reader.isEmpty()) {
        const auto positions=[&](const QString& path) {
            QProcess read;read.start(reader,{"-bbox",path,"-"});assert(read.waitForFinished(10000)&&read.exitCode()==0);
            const auto text=QString::fromUtf8(read.readAllStandardOutput());
            QRegularExpression pattern(R"re(<word xMin="[0-9.]+" yMin="([0-9.]+)"[^>]*>FIXED_ITEM_(FIRST|SECOND|THIRD)</word>)re");
            QMap<QString,double> result;auto rows=pattern.globalMatch(text);while(rows.hasNext()){auto row=rows.next();result.insert(row.captured(2),row.captured(1).toDouble());}assert(result.size()==3);return result;
        };
        const auto fixed=positions(pdf),ordinary=positions(defaultPdf);
        assert(std::abs(fixed["SECOND"]-fixed["FIRST"]-144)<1.2&&std::abs(fixed["THIRD"]-fixed["SECOND"]-144)<1.2);
        assert(std::abs(ordinary["SECOND"]-ordinary["FIRST"]-30)<1.2&&std::abs(ordinary["THIRD"]-ordinary["SECOND"]-30)<1.2);
    }
    const auto failure=[&](const QString& name,const QByteArray& layout) {
        AccessFormPreview report(name,layout,{},db);const auto path=output.filePath(name+".pdf");
        assert(!report.exportReportPdf(path)&&!QFile::exists(path)&&report.close());
    };
    failure("Clipped detail item",source(5000,200,false));
    failure("Unproven detail width",source(4000,2880,false));
    assert(q.exec("SELECT ID,Note FROM ItemSizeRows ORDER BY ID")&&q.next()&&q.value(0).toInt()==1&&q.value(1).toString()=="FIXED_ITEM_FIRST"&&q.next()&&q.value(0).toInt()==2&&q.value(1).toString()=="FIXED_ITEM_SECOND"&&q.next()&&q.value(0).toInt()==3&&q.value(1).toString()=="FIXED_ITEM_THIRD"&&!q.next());q.finish();
}

void testOpenReport() {
    testImportedReportPageStore();
    testImportedReportPrinterDesign();
    testImportedReportFixedItemSize();
    testNativeReportPrinterDesign();
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","open-report-command"); db.setDatabaseName(":memory:"); assert(db.open());
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,name TEXT)"));
    assert(sql.exec("INSERT INTO records VALUES(1,'first'),(2,'second')"));
    assert(sql.exec("CREATE TABLE events(value TEXT)"));
    assert(sql.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB)"));
    const QByteArray layout=R"REPORT(Begin Report
RecordSource ="records"
OnOpen ="[Event Procedure]"
OnNoData ="[Event Procedure]"
OnClose ="[Event Procedure]"
Begin Section
Begin TextBox
Name ="value"
ControlSource ="name"
End
End
End
)REPORT";
    const QByteArray code=R"VBA(Sub Report_Open(Cancel As Integer)
CurrentDb.Execute "INSERT INTO events VALUES('open')"
If Me.Tag="cancel" Then Cancel=1
End Sub
Sub Report_NoData(Cancel As Integer)
CurrentDb.Execute "INSERT INTO events VALUES('nodata')"
Cancel=1
End Sub
Sub Report_Close()
CurrentDb.Execute "INSERT INTO events VALUES('close')"
End Sub
)VBA";
    const auto artifact=[&](const QString& kind,const QString& name,const QByteArray& bytes) {
        sql.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES(?,?,?)"); sql.addBindValue(kind); sql.addBindValue(name); sql.addBindValue(bytes); assert(sql.exec()); sql.finish();
    };
    for (const auto* name:{"summary","empty","cancelled"}) {
        auto definition=layout; if(QString::fromLatin1(name)=="cancelled") definition.replace("Begin Report\n","Begin Report\nTag =\"cancel\"\n");
        artifact("report",name,definition); artifact("vba","Report_"+QString::fromLatin1(name),code);
    }
    auto missingSource=layout; missingSource.replace("RecordSource =\"records\"","RecordSource =\"missing_table\"");
    artifact("report","missing_source",missingSource); artifact("vba","Report_missing_source",code);
    artifact("report","failed",layout); artifact("vba","Report_failed","Sub Report_Open(Cancel As Integer)\nErr.Raise 17\nEnd Sub\n");
    artifact("report","kind_mismatch","Begin Form\nEnd\n");
    const QByteArray controller=R"VBA(Sub ShowReport()
DoCmd.OpenReport "summary",acViewPreview,,"[id]=2"
Me.Tag="caller retained"
End Sub
Sub ShowAgain()
Application.DoCmd.OpenReport "SUMMARY",acViewPreview,,"[id]=2",acWindowNormal
End Sub
)VBA";
    QMainWindow project;
    AccessFormPreview caller("controller","Begin Form\nEnd\n",controller,db,&project); caller.show(); QApplication::setActiveWindow(&caller); QApplication::processEvents();
    auto callerRoot=makePreviewFormObject(caller); auto commands=makePreviewApplicationObject(caller)->member("DoCmd",{}).object;
    const auto eventCount=[&](const char* event) { sql.prepare("SELECT COUNT(*) FROM events WHERE value=?"); sql.addBindValue(event); assert(sql.exec() && sql.next()); const int n=sql.value(0).toInt(); sql.finish(); return n; };
    std::vector<VbaValue> none; assert(caller.executeProcedure("ShowReport",none).status==linaccess::VbaExecutionStatus::Completed);
    assert(callerRoot->member("Tag",{}).asText()=="caller retained" && eventCount("open")==1);
    assert(makePreviewReportsObject(caller)->member("Count",{}).asNumber()==1);
    AccessFormPreview* report=nullptr;
    for(auto* widget:QApplication::topLevelWidgets()) if(auto* candidate=dynamic_cast<AccessFormPreview*>(widget);candidate && candidate!=&caller && candidate->isVisible() && makePreviewFormObject(*candidate)->member("Name",{}).asText()=="summary") { assert(!report); report=candidate; }
    assert(report && report->parentWidget()==&project && report->findChild<QToolBar*>("access-print-preview-toolbar"));
    auto reportRoot=makePreviewFormObject(*report); auto* field=report->findChild<QLineEdit*>("access-control-value"); assert(field && field->text()=="second" && field->isReadOnly());
    assert(reportRoot->member("Filter",{}).asText()=="[id]=2");
    assert(caller.executeProcedure("ShowAgain",none).status==linaccess::VbaExecutionStatus::Completed && eventCount("open")==1);
    const auto invokeError=[&](std::vector<VbaValue> args,int expected) {
        int error=0; try { commands->member("OpenReport",args); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
        if(error!=expected) std::cerr<<"Report error contract: expected="<<expected<<", actual="<<error<<'\n';
        assert(error==expected);
    };
    invokeError({},450); invokeError({VbaValue{}},94);
    invokeError({VbaValue::string("summary")},3251);
    invokeError({VbaValue::string("summary"),VbaValue::numeric(1)},3251);
    invokeError({VbaValue::string("summary"),VbaValue::numeric(2147483648.0)},6);
    invokeError({VbaValue::string("summary"),VbaValue::numeric(2),VbaValue::string("filter")},3251);
    commands->member("OpenReport",{VbaValue::string("summary"),VbaValue::numeric(2),VbaValue::empty(),VbaValue::empty(),VbaValue::numeric(1)});
    assert(report->isHidden() && eventCount("open")==1);
    commands->member("OpenReport",{VbaValue::string("summary"),VbaValue::numeric(2),VbaValue::empty(),VbaValue::empty(),VbaValue::numeric(0)});
    assert(report->isVisible() && eventCount("open")==1);
    invokeError({VbaValue::string("missing"),VbaValue::numeric(2)},2103);
    assert(eventCount("open")==1);
    invokeError({VbaValue::string("cancelled"),VbaValue::numeric(2)},2501);
    invokeError({VbaValue::string("empty"),VbaValue::numeric(2),VbaValue::empty(),VbaValue::string("[id]=999")},2501);
    assert(eventCount("nodata")==1 && makePreviewReportsObject(caller)->member("Count",{}).asNumber()==1);
    invokeError({VbaValue::string("missing_source"),VbaValue::numeric(2)},3078);
    invokeError({VbaValue::string("failed"),VbaValue::numeric(2)},17);
    invokeError({VbaValue::string("kind_mismatch"),VbaValue::numeric(2)},2103);
    assert(eventCount("nodata")==1 && makePreviewReportsObject(caller)->member("Count",{}).asNumber()==1);

    assert(caller.close() && report->isVisible() && field->text()=="second");
    auto reportCommands=makePreviewApplicationObject(*report)->member("DoCmd",{}).object;
    reportCommands->member("Close",{VbaValue::numeric(3),VbaValue::string("summary")});
    assert(eventCount("close")==1);
    int closed=0; try { reportRoot->member("Name",{}); } catch(const linaccess::VbaRuntimeError& error) { closed=error.number; } assert(closed==2450);
    QApplication::processEvents();
    // Access 11 normal output goes directly to the saved/default target.
    // Tests inject only a synthetic inventory and explicit temporary PDF.
    auto printable=layout;
    printable.replace("Begin Report\n","Begin Report\nWidth =4200\n");
    printable.replace("Begin Section\n","Begin Section\nHeight =900\n");
    printable.replace("Name =\"value\"","Name =\"value\"\nWidth =3300\nHeight =450");
    artifact("report","PrintOnly",printable);
    artifact("vba","Report_PrintOnly",code);
    AccessFormPreview outputCaller("print caller","Begin Form\nEnd\n",
        "Sub ExportReport()\nDoCmd.OpenReport \"PrintOnly\",acNormal,,\"[id]=2\"\nMe.Tag=\"returned\"\nEnd Sub\nSub PrintTwice()\nDim X As Integer\nFor X=1 To 2\nDoCmd.OpenReport \"PrintNamed\",acNormal,,\"[id]=2\"\nNext X\nMe.Tag=\"twice\"\nEnd Sub\n",db,&project);
    outputCaller.show();
    QApplication::setActiveWindow(&outputCaller);
    QApplication::processEvents();
    const auto outputCommands=makePreviewApplicationObject(outputCaller)->member("DoCmd",{}).object;
    QTemporaryDir directory; assert(directory.isValid());
    const auto path=directory.filePath("report.pdf");
    int prompts=0,configured=0;
    QTimer unexpectedDialog;
    QObject::connect(&unexpectedDialog,&QTimer::timeout,&outputCaller,[&]{if(auto* dialog=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget())){++prompts;dialog->reject();}});
    unexpectedDialog.start(1);
    int cancelled=0;
    {
        linaccess::ScopedNativeReportOutputTestBackend target({"Test_Default",{"Test_Default"},[&](const QString& name,QPrinter&){
            assert(name=="Test_Default"&&!QApplication::activeModalWidget());++configured;
            // Deliberate test output failure, not a native dialog cancellation.
            throw linaccess::VbaRuntimeError(2501,"Simulated output cancellation");
        }});
        try {outputCommands->member("OpenReport",{VbaValue::string("PrintOnly")});}
        catch(const linaccess::VbaRuntimeError& error) {cancelled=error.number;}
    }
    assert(cancelled==2501 && prompts==0 && configured==1 && makePreviewReportsObject(outputCaller)->member("Count",{}).asNumber()==0);
    const auto outputCloseCount=eventCount("close");
    linaccess::VbaExecutionResult exported;
    {
        linaccess::ScopedNativeReportOutputTestBackend target({"Test_Default",{"Test_Default"},[&](const QString& name,QPrinter& printer){
            assert(name=="Test_Default"&&!QApplication::activeModalWidget());++configured;
            printer.setOutputFormat(QPrinter::PdfFormat);printer.setOutputFileName(path);
        }});
        exported=outputCaller.executeProcedure("ExportReport",none);
    }
    if(exported.status!=linaccess::VbaExecutionStatus::Completed)
        std::cerr<<"OpenReport output error "<<exported.errorNumber<<" "<<exported.explanation<<'\n';
    assert(exported.status==linaccess::VbaExecutionStatus::Completed && prompts==0 && configured==2);
    assert(eventCount("close")==outputCloseCount+1);
    assert(makePreviewFormObject(outputCaller)->member("Tag",{}).asText()=="returned");
    assert(makePreviewReportsObject(outputCaller)->member("Count",{}).asNumber()==0);
    QFile file(path);assert(file.open(QIODevice::ReadOnly) && file.read(5)=="%PDF-");file.close();
    const auto textReader=QStandardPaths::findExecutable("pdftotext");
    if(!textReader.isEmpty()) {
        QProcess reader;reader.start(textReader,{"-layout",path,"-"});
        assert(reader.waitForFinished(10000) && reader.exitCode()==0);
        const auto text=reader.readAllStandardOutput();
        assert(text.contains("second") && !text.contains("first"));
    }

    // A named report never falls back to the available default. The
    // real VBA loop emits two separate jobs to an exact matched queue.
    QByteArray printerData(8,'\0');
    const auto word=[&](int at,unsigned value){printerData[at]=static_cast<char>(value&255);printerData[at+1]=static_cast<char>((value>>8)&255);};
    word(0,8);printerData.append("driver");printerData.append('\0');
    word(2,printerData.size());printerData.append("Receipt_Test");printerData.append('\0');
    word(4,printerData.size());printerData.append("USB001");printerData.append('\0');word(6,0);
    auto namedPrintable=printable;
    namedPrintable.replace("Begin Report\n","Begin Report\nPrtDevNames = Begin\n0x"+printerData.toHex()+"\nEnd\n");
    artifact("report","PrintNamed",namedPrintable);artifact("vba","Report_PrintNamed",code);
    const auto refuseOutput=[&](const QString& reportName,const QStringList& queues) {
        const auto before=eventCount("close");int calls=0,error=0;
        linaccess::ScopedNativeReportOutputTestBackend target({"Test_Default",queues,[&](const QString&,QPrinter&){++calls;throw linaccess::VbaRuntimeError(3251,"Unexpected printer selection");}});
        try {outputCommands->member("OpenReport",{VbaValue::string(reportName.toStdString())});}
        catch(const linaccess::VbaRuntimeError& failure){error=failure.number;}
        assert(error==3251&&calls==0&&prompts==0&&eventCount("close")==before+1&&makePreviewReportsObject(outputCaller)->member("Count",{}).asNumber()==0);
    };
    refuseOutput("PrintNamed",{"Test_Default"});
    refuseOutput("PrintNamed",{"Test_Default","receipt_test"});
    auto legacyPrintable=namedPrintable;legacyPrintable.replace("Begin Report\n","Begin Report\nPrtDevMode = Begin\n0x1234\nEnd\nPrtMip = Begin\n0x5678\nEnd\n");
    artifact("report","PrintLegacy",legacyPrintable);artifact("vba","Report_PrintLegacy",code);
    refuseOutput("PrintLegacy",{"Test_Default","Receipt_Test"});
    int namedJobs=0;const auto beforeTwice=eventCount("close");
    {
        linaccess::ScopedNativeReportOutputTestBackend target({"Test_Default",{"Test_Default","Receipt_Test"},[&](const QString& name,QPrinter& printer){
            assert(name=="Receipt_Test"&&!QApplication::activeModalWidget());++namedJobs;
            printer.setOutputFormat(QPrinter::PdfFormat);printer.setOutputFileName(directory.filePath(QString("receipt-%1.pdf").arg(namedJobs)));
        }});
        const auto twice=outputCaller.executeProcedure("PrintTwice",none);
        assert(twice.status==linaccess::VbaExecutionStatus::Completed&&namedJobs==2&&prompts==0);
    }
    assert(eventCount("close")==beforeTwice+2&&makePreviewFormObject(outputCaller)->member("Tag",{}).asText()=="twice"&&makePreviewReportsObject(outputCaller)->member("Count",{}).asNumber()==0);
    for(int job=1;job<=2;++job){
        const auto receiptPath=directory.filePath(QString("receipt-%1.pdf").arg(job));QFile receipt(receiptPath);assert(receipt.open(QIODevice::ReadOnly)&&receipt.read(5)=="%PDF-");receipt.close();
        if(!textReader.isEmpty()){
            QProcess reader;reader.start(textReader,{"-layout",receiptPath,"-"});assert(reader.waitForFinished(10000)&&reader.exitCode()==0);
            const auto text=reader.readAllStandardOutput();assert(text.contains("second")&&!text.contains("first"));
        }
    }

    // Caller-supplied FilterName must select the target report's actual
    // source before its own Open event, not the unbound invoking form.
    {
        artifact("query","CallerImportedFilter","SELECT [records].* FROM [records] WHERE [records].[id]=2;");
        artifact("query","CallerPartialFilter","SELECT id FROM records WHERE id=2");
        artifact("query","CallerActionFilter","DELETE FROM records WHERE id=2");
        assert(sql.exec("CREATE TABLE caller_other(id INTEGER PRIMARY KEY,name TEXT)"));
        assert(sql.exec("INSERT INTO caller_other VALUES(2,'other marker')"));
        artifact("query","CallerOtherFilter","SELECT * FROM caller_other WHERE id=2");
        auto dao=linaccess::makeDaoDatabase(db);
        auto native=dao->member("CreateQueryDef",{VbaValue::string("CallerNativeFilter"),VbaValue::string("SELECT * FROM records WHERE id>=1")}).object;
        const QByteArray namedCode=R"VBA(Sub Report_Open(Cancel As Integer)
If Not Me.FilterOn Then Err.Raise 5
CurrentDb.Execute "INSERT INTO events VALUES('caller_named_open')"
End Sub
Sub Report_Close()
CurrentDb.Execute "INSERT INTO events VALUES('caller_named_close')"
End Sub
)VBA";
        artifact("report","CallerNamedReport",printable);artifact("vba","Report_CallerNamedReport",namedCode);
        auto badLayout=printable;badLayout.replace("RecordSource =\"records\"","RecordSource =\"SELECT name FROM records\"");
        artifact("report","CallerPartialSource",badLayout);artifact("vba","Report_CallerPartialSource",namedCode);
        artifact("report","CallerChangedSource",printable);
        artifact("vba","Report_CallerChangedSource","Sub Report_Open(Cancel As Integer)\nMe.RecordSource=\"caller_other\"\nEnd Sub");
        artifact("report","CallerChangedQuery",printable);
        artifact("vba","Report_CallerChangedQuery","Sub Report_Open(Cancel As Integer)\nCurrentDb.QueryDefs(\"CallerNativeFilter\").SQL=\"SELECT * FROM records WHERE id=1\"\nEnd Sub");
        artifact("report","CallerConflictingFilter",printable);
        artifact("vba","Report_CallerConflictingFilter","Sub Report_Open(Cancel As Integer)\nMe.FilterOn=False\nEnd Sub");
        artifact("report","CallerConflictingName",printable);
        artifact("vba","Report_CallerConflictingName","Sub Report_Open(Cancel As Integer)\nDoCmd.ApplyFilter FilterName:=\"CallerImportedFilter\"\nEnd Sub");
        // The native stored designer uses an inline SELECT rather than a
        // literal table name; prove its full physical column projection.
        const QJsonObject ownedDefinition{{"version",1},{"title","Caller owned report"},{"sql","SELECT * FROM records"},{"vba",QString::fromUtf8(namedCode)}};
        assert(sql.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('report','CallerOwnedReport',?)"));
        sql.addBindValue(QJsonDocument(ownedDefinition).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();
        const auto namedPdf=directory.filePath("named-openreport.pdf");
        int namedPdfPhase=0;
        const auto verifyNamedPdf=[&](bool first,bool second) {
            ++namedPdfPhase;
            QFile f(namedPdf);assert(f.open(QIODevice::ReadOnly)&&f.read(5)=="%PDF-");f.close();
            if(!textReader.isEmpty()) {
                QProcess r;r.start(textReader,{"-layout",namedPdf,"-"});assert(r.waitForFinished(10000)&&r.exitCode()==0);
                // Poppler/Qt can extract a typographic fi ligature as one
                // Unicode presentation-form code point. Normalize the text
                // exactly as the other report-output tests do; keep the same
                // positive and negative record-marker assertions.
                const auto raw=QString::fromUtf8(r.readAllStandardOutput());
                const auto text=raw.normalized(QString::NormalizationForm_KC);
                const bool actualFirst=text.contains("first"),actualSecond=text.contains("second"),other=text.contains("other marker");
                if(actualFirst!=first || actualSecond!=second || other)
                    std::cerr<<"Caller named PDF mismatch phase="<<namedPdfPhase<<" expected="<<first<<second<<" actual="<<actualFirst<<actualSecond<<" other="<<other<<" rawfirst="<<raw.contains("first")<<'\n';
                assert(actualFirst==first && actualSecond==second && !other);
            }
        };
        const auto reports=makePreviewReportsObject(outputCaller);
        const auto locate=[&](const QString& name) {
            QPointer<AccessFormPreview> result;
            for(const auto& item:AccessFormPreview::projectDocuments(db))if(item&&item->documentKind()==linaccess::AccessDocumentKind::Report&&item->documentName()==name){assert(!result);result=item;}
            assert(result);return result;
        };
        const auto refuse=[&](const QString& target,const QString& name,int expected) {
            int error=0;try{outputCommands->member("OpenReport",{VbaValue::string(target.toStdString()),VbaValue::integer(2),VbaValue::string(name.toStdString())});}
            catch(const linaccess::VbaRuntimeError& result){error=result.number;}
            if(error!=expected)std::cerr<<"Caller named report refusal expected="<<expected<<" actual="<<error<<"\n";
            assert(error==expected);
        };
        for(const auto& name:{"CallerPartialFilter","CallerActionFilter","CallerOtherFilter"})refuse("CallerNamedReport",name,3251);
        refuse("CallerNamedReport","AbsentCallerFilter",3265);
        refuse("CallerPartialSource","CallerImportedFilter",3251);
        assert(eventCount("caller_named_open")==0&&reports->member("Count",{}).asNumber()==0);
        outputCommands->member("OpenReport",{VbaValue::string("CallerNamedReport"),VbaValue::integer(2),VbaValue::string("CallerImportedFilter")});
        auto named=locate("CallerNamedReport");
        assert(eventCount("caller_named_open")==1&&named->findChild<QLineEdit*>("access-control-value")->text()=="second");
        assert(named->exportReportPdf(namedPdf));verifyNamedPdf(false,true);
        refuse("CallerNamedReport","CallerNativeFilter",3251);
        assert(eventCount("caller_named_open")==1&&named->findChild<QLineEdit*>("access-control-value")->text()=="second");
        assert(named->close());QApplication::processEvents();
        linaccess::NativeStandardModuleHost namedHost(&project,db,[]{});
        const auto result=linaccess::executeVbaProcedure("Public Sub OpenNamedReport()\nDoCmd.OpenReport ReportName:=\"CallerOwnedReport\", View:=acViewPreview, FilterName:=\"CallerNativeFilter\", WhereCondition:=\"id=2\"\nEnd Sub","OpenNamedReport",namedHost);
        if(result.status!=linaccess::VbaExecutionStatus::Completed)std::cerr<<"Caller owned report error "<<result.errorNumber<<" "<<result.explanation<<"\n";
        assert(result.status==linaccess::VbaExecutionStatus::Completed);
        auto owned=locate("CallerOwnedReport");assert(owned->findChild<QComboBox*>("access-record-selector")->count()==2);
        assert(owned->exportReportPdf(namedPdf));verifyNamedPdf(false,true);assert(owned->close());QApplication::processEvents();
        const auto beforeConflicts=eventCount("caller_named_open");
        refuse("CallerChangedSource","CallerImportedFilter",3420);
        refuse("CallerChangedQuery","CallerNativeFilter",3420);
        native->assign("SQL",VbaValue::string("SELECT * FROM records WHERE id>=1"));
        refuse("CallerConflictingFilter","CallerImportedFilter",3251);
        refuse("CallerConflictingName","CallerImportedFilter",3251);
        assert(eventCount("caller_named_open")==beforeConflicts&&reports->member("Count",{}).asNumber()==0);verifyNamedPdf(false,true);
        linaccess::storeNativeMacro(db,"CallerNamedPrintMacro",{{"version",1},{"actions",QJsonArray{QJsonObject{{"action","OpenReport"},{"arguments",QJsonArray{"CallerNamedReport",0,"CallerNativeFilter"}}}}}});
        bool namedConfigured=false;
        {
            linaccess::ScopedNativeReportOutputTestBackend target({"Test_Default",{"Test_Default"},[&](const QString& name,QPrinter& printer){
                assert(name=="Test_Default"&&!QApplication::activeModalWidget());namedConfigured=true;
                printer.setOutputFormat(QPrinter::PdfFormat);printer.setOutputFileName(namedPdf);
            }});
            outputCommands->member("RunMacro",{VbaValue::string("CallerNamedPrintMacro")});
        }
        assert(namedConfigured&&prompts==0&&reports->member("Count",{}).asNumber()==0&&eventCount("caller_named_open")==beforeConflicts+1);
        verifyNamedPdf(true,true);
        assert(sql.exec("SELECT COUNT(*) FROM records")&&sql.next()&&sql.value(0).toInt()==2);sql.finish();
        assert(sql.exec("SELECT COUNT(*) FROM caller_other")&&sql.next()&&sql.value(0).toInt()==1);sql.finish();
    }
    unexpectedDialog.stop();assert(prompts==0&&outputCaller.close());
    std::cout<<"OpenReport acNormal: failure, exact named target, two direct jobs, filtered PDF, close event and caller continuation verified.\n";
}

void testOriginalOpenReport(const QDir& directory,const QJsonArray& objects,QSqlDatabase db) {
    const QString moduleHash="6e8e0a0e41e1a1768cff4a0b79a07205c7b0f799eb8b465af5397843ce048ed8";
    QByteArray code,layout; QString formName;
    const auto read=[&](const QJsonObject& artifact) {
        QFile file(directory.filePath(artifact["file"].toString())); assert(file.open(QIODevice::ReadOnly)); const auto bytes=file.readAll();
        assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1()); return bytes;
    };
    for(const auto& entry:objects) { const auto item=entry.toObject(); if(item["kind"]=="vba" && item["sha256"].toString()==moduleHash) { code=read(item); formName=item["name"].toString().mid(5); } }
    assert(!code.isEmpty());
    for(const auto& entry:objects) { const auto item=entry.toObject(); if(item["kind"]=="form" && item["name"].toString()==formName) layout=read(item); }
    assert(!layout.isEmpty());
    const QRegularExpression procedures("^\\s*(?:(?:Private|Public)\\s+)?Sub\\s+([\\p{L}_][\\p{L}\\p{N}_]*)\\s*\\([^\\n]*\\)([\\s\\S]*?)^\\s*End\\s+Sub",QRegularExpression::MultilineOption|QRegularExpression::CaseInsensitiveOption);
    const QRegularExpression preview("DoCmd\\s*\\.\\s*OpenReport\\s+([^,\\r\\n]+),\\s*acPreview\\b",QRegularExpression::CaseInsensitiveOption);
    QString procedure,target; auto matches=procedures.globalMatch(linaccess::decodeVbaSource(code));
    while(matches.hasNext()) {
        const auto candidate=matches.next(); const auto call=preview.match(candidate.captured(2)); if(!call.hasMatch()) continue;
        assert(procedure.isEmpty()); procedure=candidate.captured(1); const auto argument=call.captured(1).trimmed();
        if(argument.startsWith('"') && argument.endsWith('"')) target=argument.mid(1,argument.size()-2);
        else { const QRegularExpression value("\\b"+QRegularExpression::escape(argument)+"\\s*=\\s*\"([^\"]+)\"",QRegularExpression::CaseInsensitiveOption); const auto literal=value.match(candidate.captured(2)); assert(literal.hasMatch()); target=literal.captured(1); }
    }
    assert(!procedure.isEmpty() && !target.isEmpty());
    QByteArray reportBytes;
    for(const auto& entry:objects) { const auto item=entry.toObject(); if(item["kind"]=="report" && item["name"].toString()==target) {
        assert(item["sha256"].toString()=="30f1ebe8559d44c1ca9f965948b55e556460d560286f669cac8f43a298741a6f"); reportBytes=read(item);
    } }
    assert(!reportBytes.isEmpty()); const auto reportLayout=linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(reportBytes));
    const auto callerLayout=linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(layout)); QString buttonName;
    for(const auto& control:callerLayout.controls) {
        const auto prefix=control.eventProcPrefix.isEmpty() ? control.name : control.eventProcPrefix;
        if(control.type=="CommandButton" && control.onClick.compare("[Event Procedure]",Qt::CaseInsensitive)==0 && (prefix+"_Click").compare(procedure,Qt::CaseInsensitive)==0) buttonName=control.name;
    }
    assert(!buttonName.isEmpty()); QSqlQuery guard(db); assert(guard.exec("SAVEPOINT original_open_report"));
    QMainWindow project; auto* toolbar=project.addToolBar("Project"); toolbar->addAction("Test command"); project.menuBar()->addMenu("Project")->addAction(toolbar->actions().first());
    AccessFormPreview caller(formName,layout,code,db,&project); caller.show(); QApplication::setActiveWindow(&caller); QApplication::processEvents();
    const auto verify=[&] {
        assert(makePreviewReportsObject(caller)->member("Count",{}).asNumber()==1);
        AccessFormPreview* opened=nullptr;
        for(auto* widget:QApplication::topLevelWidgets()) if(auto* candidate=dynamic_cast<AccessFormPreview*>(widget); candidate && candidate!=&caller && candidate->isVisible() && makePreviewFormObject(*candidate)->member("Name",{}).asText()==target.toStdString()) { assert(!opened); opened=candidate; }
        assert(opened && opened->hasDataSource() && opened->findChild<QToolBar*>("access-print-preview-toolbar"));
        if(const auto event=opened->eventResult("OnOpen")) assert(event->status==linaccess::VbaExecutionStatus::Completed);
        QString querySource;
        if(db.tables().contains(reportLayout.recordSource,Qt::CaseInsensitive)) { auto table=reportLayout.recordSource; table.replace('"',"\"\""); querySource="SELECT * FROM \""+table+"\""; }
        else if(reportLayout.recordSource.startsWith("SELECT",Qt::CaseInsensitive) || reportLayout.recordSource.startsWith("PARAMETERS",Qt::CaseInsensitive)) querySource=reportLayout.recordSource;
        else querySource=linaccess::accessQuerySource(db,reportLayout.recordSource);
        const auto plan=linaccess::compileAccessQuery(querySource); QSqlQuery reference(db); assert(reference.exec(plan.sql) && reference.next());
        QVector<QString> referenceTypes;(void)linaccess::accessQueryColumns(db,plan,&referenceTypes);
        const auto columns=reference.record(); int cells=0;
        for(const auto& control:reportLayout.controls) {
            if(control.type!="TextBox") continue; auto fieldName=control.controlSource.trimmed();
            if(fieldName.startsWith('[') && fieldName.endsWith(']')) fieldName=fieldName.mid(1,fieldName.size()-2);
            const auto index=columns.indexOf(fieldName); if(index<0) continue;
            auto* field=opened->findChild<QLineEdit*>("access-control-"+control.name); assert(field && field->isReadOnly());
            const auto value=reference.value(index); verifyOriginalBoundText(*opened,control,field,value,referenceTypes.value(index)); if(!value.isNull()) ++cells;
        }
        assert(cells>0); reference.finish();
        makePreviewApplicationObject(caller)->member("DoCmd",{}).object->member("Close",{linaccess::VbaValue::numeric(3),linaccess::VbaValue::string(target.toStdString())});
    };
    std::vector<linaccess::VbaValue> none;
    const auto outcome=caller.executeProcedure(procedure,none);
    std::cerr<<"Original report preview: status="<<static_cast<int>(outcome.status)<<", error="<<outcome.errorNumber<<", line="<<outcome.line<<'\n';
    assert(outcome.status==linaccess::VbaExecutionStatus::Completed); verify();
    auto* button=caller.findChild<QPushButton*>("access-control-"+buttonName); assert(button);
    button->setEnabled(true); button->show(); button->click(); verify();
    const auto clicked=caller.eventResult("control:"+buttonName+":Click"); assert(clicked && clicked->status==linaccess::VbaExecutionStatus::Completed);
    assert(caller.close()); assert(guard.exec("ROLLBACK TO original_open_report") && guard.exec("RELEASE original_open_report"));
}
