#include <functional>
#include "native_project_gui_extensions.hpp"
#include "native_macro_storage.hpp"
#include "execution_capabilities.hpp"
#include "native_access_cursor.hpp"
#include "native_access_warnings.hpp"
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
#include "native_bound_date_mask.hpp"
#include "access_table_delegate.hpp"
#include "native_stored_report.hpp"
#include <QDateTime>
#include <QLocale>
#include <QScopeGuard>
#include <bit>
#include <limits>
#include "native_relation_designer.hpp"
#include "native_field_designer.hpp"
#include "native_datasheet_page_store.hpp"
#include "native_document_catalog.hpp"
#include <QInputDialog>
#include "mainwindow.hpp"
#include "native_project_file.hpp"
#include "native_project_startup.hpp"
#include "access_catalog.hpp"
#include "access_form_preview.hpp"
#include "access_form_objects.hpp"
#include "access_table_view.hpp"
#include "native_query_view.hpp"
#include "access_query.hpp"
#include "native_datasheet_print.hpp"
#include "access_table_import.hpp"
#include "access_format.hpp"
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
#include <QStyleOptionButton>
#include <QComboBox>
#include <QDialog>
#include <QDialogButtonBox>
#include <QDoubleSpinBox>
#include <QFileDialog>
#include <QFile>
#include <QFileInfo>
#include <QLineEdit>
#include <QListWidget>
#include <QSpinBox>
#include <QSettings>
#include "native_classic_style.hpp"
#include <QToolBar>
#include <QJsonArray>
#include <QJsonDocument>
#include <QLabel>
#include <QScrollArea>
#include <QToolButton>
#include <QPlainTextEdit>
#include <QTableView>
#include <QTableWidget>
#include <QTabWidget>
#include <QTabBar>
#include <QGraphicsView>
#include <QGraphicsRectItem>
#include <QMouseEvent>
#include <QContextMenuEvent>
#include <QInputDialog>
#include <QMessageBox>
#include <QPointer>
#include <QMenu>
#include <QMenuBar>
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
#include <chrono>
#include <cstdlib>
#include <iostream>

struct sqlite3;
struct sqlite3_context;
struct sqlite3_value;

void exerciseStoredForm(MainWindow& window,QSqlDatabase db,const std::function<void(const char*)>& phase);
void exerciseVisualQueryDesigner(MainWindow& window,QSqlDatabase db);
void exerciseDesignerClose(MainWindow& window,QSqlDatabase db);
void exerciseNativeDebugOutput(MainWindow& window,QSqlDatabase db);
void exerciseNativeProperties(QSqlDatabase db);
void exerciseNativeStaticProcedures(QSqlDatabase db);
void exerciseNativeClasses(MainWindow& window,QSqlDatabase db);

namespace {
void discardDesignerDraft(QDialog* editor) {
    assert(editor->isWindowModified());
    QTimer::singleShot(0,editor,[] {
        auto* prompt=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());
        assert(prompt && prompt->button(QMessageBox::Discard));
        prompt->button(QMessageBox::Discard)->click();
    });
    assert(editor->close());
}

QAction* action(MainWindow& window,const QString& text) {
    for(auto* candidate:window.findChildren<QAction*>()) if(candidate->text()==text) return candidate;
    assert(false); return nullptr;
}
void openProject(MainWindow& window,const QString& path,QWidget* shortcutTarget=nullptr,bool holdShift=false) {
    bool selected=false;
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QFileDialog*>(QApplication::activeModalWidget()); assert(dialog);
        dialog->selectFile(path); selected=true;
        if(holdShift) QTest::keyPress(dialog,Qt::Key_Shift,Qt::ShiftModifier);
        static_cast<QDialog*>(dialog)->accept();
    });
    if(shortcutTarget) { QTest::keyPress(shortcutTarget,Qt::Key_O,Qt::ControlModifier); QTest::keyRelease(&window,Qt::Key_O,Qt::ControlModifier); }
    else action(window,"Öffnen")->trigger();
    assert(selected);
}
void cancelProjectShortcut(QWidget* target,Qt::Key key) {
    bool rejected=false;
    QTimer::singleShot(0,target,[&] { auto* dialog=qobject_cast<QFileDialog*>(QApplication::activeModalWidget()); assert(dialog); rejected=true; dialog->reject(); });
    QTest::keyClick(target,key,Qt::ControlModifier); assert(rejected);
}
int artifact(QSqlDatabase db,const QString& kind,const QString& name,const QByteArray& bytes) {
    QSqlQuery sql(db);
    sql.prepare("INSERT INTO _la_access_artifacts(source_sha256,source_filename,kind,name,status,format,detail,source_bytes) VALUES(?,'synthetic',?,?,'source_only','synthetic','',?)");
    sql.addBindValue(QString::fromLatin1(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()));
    sql.addBindValue(kind); sql.addBindValue(name); sql.addBindValue(bytes); assert(sql.exec()); return sql.lastInsertId().toInt();
}
void openArtifact(MainWindow& window,int id) {
    auto* explorer=window.findChild<QTreeWidget*>("database-explorer"); assert(explorer);
    QTreeWidgetItem* selected=nullptr;
    for(QTreeWidgetItemIterator item(explorer);*item;++item)
        if((*item)->data(0,Qt::UserRole).toString()=="access_artifact" && (*item)->data(0,Qt::UserRole+1).toInt()==id) { selected=*item; break; }
    assert(selected); bool opened=false;
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());
        assert(dialog && dialog->objectName()=="access-artifact-details");
        for(auto* button:dialog->findChildren<QPushButton*>())
            if(button->text().startsWith("Access-Formular öffnen") || button->text().startsWith("Access-Bericht öffnen")) { opened=true; button->click(); return; }
        assert(false);
    });
    assert(QMetaObject::invokeMethod(explorer,"itemDoubleClicked",Qt::DirectConnection,Q_ARG(QTreeWidgetItem*,selected),Q_ARG(int,0)));
    assert(opened);
}
AccessFormPreview* document(const std::string& name) {
    for(auto* widget:QApplication::topLevelWidgets()) if(auto* form=dynamic_cast<AccessFormPreview*>(widget);form && form->isVisible())
        if(makePreviewFormObject(*form)->member("Name",{}).asText()==name) return form;
    return nullptr;
}
void dispose();
void exerciseReferenceDatasheet() {
    const auto source=qEnvironmentVariable("LINACCESS_DATASHEET_REFERENCE");
    if(source.isEmpty()) return;
    const auto digest=[&] { QFile file(source); assert(file.open(QIODevice::ReadOnly)); return QCryptographicHash::hash(file.readAll(),QCryptographicHash::Sha256); };
    const auto before=digest();
    QTemporaryDir temporary; assert(temporary.isValid());
    {
        auto db=QSqlDatabase::addDatabase("QSQLITE","datasheet-reference"); db.setDatabaseName(temporary.filePath("copy.linaccess")); assert(db.open());
        QSqlQuery setup(db); assert(setup.exec("CREATE TABLE _la_import_log(source_file,kind,name,status,details)"));
        assert(linaccess::importAccessDatabase(db,source)==2);
        int tables=0,rows=0,texts=0;
        for(const auto& object:linaccess::AccessCatalog(source).objects()) {
            if(object.kind!="table" || object.internal) continue;
            QTableView view; linaccess::AccessTableModel model(nullptr,db);
            model.setTable(object.name); assert(model.select()); view.setModel(&model);
            const auto snapshot=linaccess::nativeDatasheetSnapshot(view,object.name);
            const auto quoted='"'+QString(object.name).replace('"',"\"\"")+'"';
            QSqlQuery actual(db); assert(actual.exec("SELECT * FROM "+quoted)); int row=0;
            while(actual.next()) {
                assert(row<snapshot.rows.size());
                for(int col=0;col<actual.record().count();++col) {
                    const auto value=actual.value(col);
                    if(value.isNull()) assert(snapshot.rows[row][col].isEmpty());
                    else if(value.metaType().id()==QMetaType::QString) { assert(snapshot.rows[row][col]==value.toString()); ++texts; }
                }
                ++row;
            }
            assert(row==snapshot.rows.size()); rows+=row;
            linaccess::exportNativeDatasheetPdf(snapshot,temporary.filePath(QString::number(tables++)+".pdf"));
        }
        assert(tables==2 && rows==39 && texts>0);
        db.close();
    }
    QSqlDatabase::removeDatabase("datasheet-reference"); assert(digest()==before);
    std::cout<<"Original recipe datasheet PDF: 2 tables, 39 rows, actual text/NULL values and unchanged original hash verified\n";
}

void exerciseDatasheetPageSetup(MainWindow& window,QSqlDatabase db) {
    QTemporaryDir directory; assert(directory.isValid()); QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE page_layout_rows(id INTEGER PRIMARY KEY,value TEXT)"));
    assert(sql.exec("INSERT INTO page_layout_rows VALUES(1,'geometry')")); sql.finish();
    const auto open=[&] { assert(window.openTableDocument("page_layout_rows",0,1)==0); window.activateWindow(); QApplication::processEvents(); };
    const auto close=[&] { assert(window.closeTableDocument(0,"page_layout_rows",2).value("error").toInt()==0); QApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete); };
    const auto accept=[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->objectName()=="native-datasheet-page-setup");
        assert(!window.allowProjectClose(db.connectionName()) && window.setupDatasheetPage().value("error").toInt()==2046);
        dialog->findChild<QComboBox*>("report-page-orientation")->setCurrentIndex(1);
        dialog->findChild<QDoubleSpinBox*>("report-page-left")->setValue(25);
        auto* save=dialog->findChild<QCheckBox*>("report-page-save"); assert(save && save->isEnabled()); save->setChecked(true);
        dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
    };
    open(); QTimer::singleShot(0,&window,accept); assert(window.setupDatasheetPage().value("error").toInt()==0);
    const auto path=directory.filePath("geometry.pdf");
    const auto read=[&] { QFile file(path); assert(file.open(QIODevice::ReadOnly)); return file.readAll(); };
    assert(window.outputDatasheet(true,path).value("error").toInt()==0);
    const QRegularExpression media("/MediaBox\\s*\\[\\s*0\\s+0\\s+([0-9.]+)\\s+([0-9.]+)");
    auto match=media.match(QString::fromLatin1(read())); assert(match.hasMatch() && match.captured(1).toDouble()>match.captured(2).toDouble());
    const auto reader=QStandardPaths::findExecutable("pdftotext");
    if(!reader.isEmpty()) {
        QProcess text; text.start(reader,{"-bbox",path,"-"}); assert(text.waitForFinished(10000) && text.exitCode()==0);
        const auto position=QRegularExpression("<word xMin=\"([0-9.]+)\"").match(QString::fromUtf8(text.readAllStandardOutput()));
        assert(position.hasMatch() && position.captured(1).toDouble()>70 && position.captured(1).toDouble()<90);
    }
    assert(db.transaction()); assert(sql.exec("UPDATE page_layout_rows SET value='pending'"));
    QTimer::singleShot(0,&window,accept); assert(window.setupDatasheetPage().value("error").toInt()==0);
    assert(db.rollback()); assert(sql.exec("SELECT value FROM page_layout_rows") && sql.next() && sql.value(0).toString()=="geometry"); sql.finish();
    close(); open();
    assert(sql.exec("CREATE TEMP TABLE _la_datasheet_page_setup(incorrect TEXT)"));
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog);
        assert(dialog->findChild<QComboBox*>("report-page-orientation")->currentIndex()==1);
        assert(dialog->findChild<QDoubleSpinBox*>("report-page-left")->value()==25);
        dialog->findChild<QComboBox*>("report-page-orientation")->setCurrentIndex(0); dialog->reject();
    });
    assert(window.setupDatasheetPage().value("error").toInt()==2501);
    assert(window.outputDatasheet(true,path).value("error").toInt()==0);
    match=media.match(QString::fromLatin1(read())); assert(match.hasMatch() && match.captured(1).toDouble()>match.captured(2).toDouble());
    assert(sql.exec("DROP TABLE temp._la_datasheet_page_setup"));
    assert(sql.exec("SELECT layout FROM main._la_datasheet_page_setup WHERE kind='table' AND name='page_layout_rows'") && sql.next());
    auto changed=QJsonDocument::fromJson(sql.value(0).toString().toUtf8()).object(); sql.finish();
    auto edges=changed.value("margins_mm").toArray(); edges[0]=30; changed.insert("margins_mm",edges);
    const auto external=QString::fromUtf8(QJsonDocument(changed).toJson(QJsonDocument::Compact));
    QTimer::singleShot(0,&window,[&] {
        sql.prepare("UPDATE main._la_datasheet_page_setup SET layout=? WHERE kind='table' AND name='page_layout_rows'"); sql.addBindValue(external); assert(sql.exec()); sql.finish(); accept();
    });
    assert(window.setupDatasheetPage().value("error").toInt()==3251);
    assert(sql.exec("SELECT layout FROM main._la_datasheet_page_setup WHERE kind='table' AND name='page_layout_rows'") && sql.next() && sql.value(0).toString()==external); sql.finish();
    close();
    assert(sql.exec("UPDATE main._la_datasheet_page_setup SET layout='{invalid' WHERE kind='table' AND name='page_layout_rows'"));
    open(); const auto prior=read(); assert(window.outputDatasheet(true,path).value("error").toInt()==3251 && read()==prior);
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->windowTitle().contains("reparieren")); accept();
    });
    assert(window.setupDatasheetPage().value("error").toInt()==0 && window.outputDatasheet(true,path).value("error").toInt()==0);
    assert(sql.exec("SELECT COUNT(*) FROM page_layout_rows") && sql.next() && sql.value(0).toInt()==1); sql.finish(); close();
}

void exerciseDatasheetOutput(MainWindow& window,QSqlDatabase db) {
    QTemporaryDir output; assert(output.isValid());
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE output_rows(id INTEGER PRIMARY KEY, value TEXT, hidden TEXT, bytes BLOB)"));
    assert(sql.exec("WITH RECURSIVE n(x) AS (VALUES(1) UNION ALL SELECT x+1 FROM n WHERE x<320) INSERT INTO output_rows SELECT x, 'row_'||printf('%03d',x), 'excluded', X'0102' FROM n"));
    assert(window.openTableDocument("output_rows",0,1)==0);
    auto* tabs=window.findChild<QTabWidget*>(); assert(tabs);
    const QPointer<QWidget> page=tabs->currentWidget();
    auto* view=page->findChild<QTableView*>(); assert(view);
    auto* model=qobject_cast<linaccess::AccessTableModel*>(view->model()); assert(model);
    view->hideColumn(2); view->hideColumn(3);
    model->setFilter("id>=10"); view->sortByColumn(0,Qt::DescendingOrder);
    view->horizontalHeader()->moveSection(view->horizontalHeader()->visualIndex(1),0);
    view->setFocus(); window.activateWindow(); QApplication::processEvents();
    const auto snapshot=linaccess::nativeDatasheetSnapshot(*view,"output_rows");
    assert(snapshot.rows.size()==311 && snapshot.headers==QStringList({"value","id"}));
    assert(snapshot.rows.front()==QStringList({"row_320","320"}) && snapshot.rows.back()==QStringList({"row_010","10"}));
    const auto path=output.filePath("data.pdf");
    assert(window.outputDatasheet(true,path).value("error").toInt()==0);
    const auto read=[&] { QFile file(path); assert(file.open(QIODevice::ReadOnly)); return file.readAll(); };
    const auto original=read(); assert(original.startsWith("%PDF-"));
    QRegularExpression pages("/Type\\s*/Page(?:\\s|/|>)");
    auto matches=pages.globalMatch(QString::fromLatin1(original)); int count=0;
    while(matches.hasNext()) { matches.next(); ++count; } assert(count>1);
    const auto reader=QStandardPaths::findExecutable("pdftotext");
    if(!reader.isEmpty()) {
        QProcess text; text.start(reader,{"-layout",path,"-"}); assert(text.waitForFinished(10000) && text.exitCode()==0);
        const auto content=QString::fromUtf8(text.readAllStandardOutput());
        assert(content.count("row_320")==1 && content.count("row_010")==1 && !content.contains("row_009") && !content.contains("excluded"));
        assert(content.indexOf("row_320")<content.indexOf("row_010") && content.count("value")==count);
        const auto lastPage=content.split(QChar(12),Qt::SkipEmptyParts).last(); assert(lastPage.contains("row_010"));
    }
    // A late rendering/range failure must preserve an existing destination too.
    bool rangeRejected=false;
    try { linaccess::exportNativeDatasheetPdf(snapshot,path,QPageLayout(QPageSize(QPageSize::A4),QPageLayout::Portrait,QMarginsF(15,15,15,15)),999999,999999); }
    catch(const linaccess::VbaRuntimeError& error) { rangeRejected=error.number==5; }
    assert(rangeRejected && read()==original);
    bool copiesRejected=false;
    try { linaccess::exportNativeDatasheetPdf(snapshot,path,QPageLayout(QPageSize(QPageSize::A4),QPageLayout::Portrait,QMarginsF(15,15,15,15)),1,2,false,101); }
    catch(const linaccess::VbaRuntimeError& error) { copiesRejected=error.number==3251; }
    assert(copiesRejected && read()==original);
    for(const bool collated:{true,false}) {
        const auto copiesPath=output.filePath(collated ? "collated.pdf" : "uncollated.pdf");
        QTimer::singleShot(0,&window,[&] {
            auto* dialog=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget()); assert(dialog);
            auto* printer=dialog->printer(); printer->setOutputFormat(QPrinter::PdfFormat); printer->setOutputFileName(copiesPath);
            printer->setPrintRange(QPrinter::PageRange); printer->setFromTo(1,2);
            printer->setCopyCount(2); printer->setCollateCopies(collated);
            printer->setPageOrder(collated ? QPrinter::FirstPageFirst : QPrinter::LastPageFirst); dialog->QDialog::done(QDialog::Accepted);
        });
        assert(window.outputDatasheet(false).value("error").toInt()==0);
        QFile file(copiesPath); assert(file.open(QIODevice::ReadOnly)); auto found=pages.globalMatch(QString::fromLatin1(file.readAll()));
        int actual=0; while(found.hasNext()) { found.next(); ++actual; } assert(actual==4);
        if(!reader.isEmpty()) {
            QProcess text; text.start(reader,{"-layout",copiesPath,"-"}); assert(text.waitForFinished(10000) && text.exitCode()==0);
            const auto leaves=QString::fromUtf8(text.readAllStandardOutput()).split(QChar(12),Qt::SkipEmptyParts); assert(leaves.size()==4);
            assert(leaves[0].contains("row_320")==collated && leaves[0]!=leaves[collated ? 1 : 2]);
            if(collated) assert(leaves[0]==leaves[2] && leaves[1]==leaves[3]);
            else assert(leaves[0]==leaves[1] && leaves[2]==leaves[3]);
        }
    }
    const auto selectedPdf=output.filePath("selection.pdf");
    view->selectionModel()->select(model->index(0,0),QItemSelectionModel::ClearAndSelect|QItemSelectionModel::Rows);
    view->selectionModel()->select(model->index(2,0),QItemSelectionModel::Select|QItemSelectionModel::Rows);
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->testOption(QAbstractPrintDialog::PrintSelection));
        auto* printer=dialog->printer(); printer->setOutputFormat(QPrinter::PdfFormat); printer->setOutputFileName(selectedPdf);
        printer->setCopyCount(1); printer->setPrintRange(QPrinter::Selection);
        view->clearSelection(); view->selectRow(1); dialog->QDialog::done(QDialog::Accepted);
    });
    assert(window.outputDatasheet(false).value("error").toInt()==0);
    if(!reader.isEmpty()) {
        QProcess text; text.start(reader,{"-layout",selectedPdf,"-"}); assert(text.waitForFinished(10000) && text.exitCode()==0);
        const auto content=text.readAllStandardOutput(); assert(content.contains("row_320") && content.contains("row_318") && !content.contains("row_319") && !content.contains("row_317"));
    }
    for(const bool partial:{false,true}) {
        view->clearSelection();
        if(partial) view->selectionModel()->select(model->index(1,0),QItemSelectionModel::ClearAndSelect);
        QTimer::singleShot(0,&window,[&] {
            auto* dialog=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget()); assert(dialog && !dialog->testOption(QAbstractPrintDialog::PrintSelection));
            auto* printer=dialog->printer(); printer->setOutputFormat(QPrinter::PdfFormat); printer->setOutputFileName(path);
            printer->setPrintRange(QPrinter::Selection); dialog->QDialog::done(QDialog::Accepted);
        });
        assert(window.outputDatasheet(false).value("error").toInt()==3251 && read()==original);
    }
    bool printPdf=false;
    const auto dialogPdf=output.filePath("dialog.pdf");
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget()); assert(dialog);
        auto* printer=dialog->printer(); printer->setOutputFormat(QPrinter::PdfFormat); printer->setOutputFileName(dialogPdf);
        printer->setPrintRange(QPrinter::PageRange); printer->setFromTo(2,2); printPdf=true;
        dialog->QDialog::done(QDialog::Accepted);
    });
    const auto printResult=window.outputDatasheet(false);
    if(printResult.value("error").toInt()) std::cerr<<"Datasheet print: "<<printResult.value("error").toInt()<<" "<<printResult.value("description").toString().toStdString()<<"\n";
    assert(printResult.value("error").toInt()==0 && printPdf);
    QFile dialogFile(dialogPdf); assert(dialogFile.open(QIODevice::ReadOnly));
    auto printedPages=pages.globalMatch(QString::fromLatin1(dialogFile.readAll())); int printedCount=0;
    while(printedPages.hasNext()) { printedPages.next(); ++printedCount; } assert(printedCount==1);
    bool previewed=false;
    const auto inspectPreview=[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->objectName()=="native-datasheet-preview");
        auto* pages=dialog->findChild<QPrintPreviewWidget*>("datasheet-preview-pages"); assert(pages); pages->updatePreview();
        assert(pages->property("la_datasheet_pages_valid").toBool() && pages->pageCount()>1);
        auto* number=dialog->findChild<QSpinBox*>("datasheet-preview-page"); assert(number && number->maximum()==pages->pageCount());
        number->setValue(pages->pageCount()); assert(pages->currentPage()==pages->pageCount());
        assert(!window.allowProjectClose(db.connectionName()) && window.previewDatasheet().value("error").toInt()==2046);
        previewed=true; dialog->reject();
    };
    QTimer::singleShot(0,&window,inspectPreview);
    window.findChild<QAction*>("datasheet-preview")->trigger(); assert(previewed);
    if(!reader.isEmpty()) {
        QProcess text; text.start(reader,{"-bbox",path,"-"}); assert(text.waitForFinished(10000) && text.exitCode()==0);
        QRegularExpression word("<word[^>]*yMin=\"([^\"]+)\"[^>]*yMax=\"([^\"]+)\"[^>]*>value</word>");
        const auto bounds=word.match(QString::fromUtf8(text.readAllStandardOutput())); assert(bounds.hasMatch());
        const double height=bounds.captured(2).toDouble()-bounds.captured(1).toDouble(); assert(height>6 && height<11);
    }
    assert(model->setData(model->index(0,1),"draft"));
    assert(window.outputDatasheet(true,path).value("error").toInt()==2501 && read()==original && model->isDirty()); model->revertAll();
    view->showColumn(3);
    assert(window.outputDatasheet(true,path).value("error").toInt()==3251 && read()==original); view->hideColumn(3);
    assert(QFile::link(path,output.filePath("alias.pdf")));
    assert(window.outputDatasheet(true,output.filePath("alias.pdf")).value("error").toInt()!=0 && read()==original);
    bool printed=false;
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget()); assert(dialog);
        printed=true; assert(!window.allowProjectClose(db.connectionName()));
        assert(window.outputDatasheet(true,path).value("error").toInt()==2046); dialog->reject();
    });
    QTest::keyClick(view,Qt::Key_P,Qt::ControlModifier); assert(printed && read()==original);
    // The modal dialog freezes actual values before another independent SQL write.
    bool selected=false;
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QFileDialog*>(QApplication::activeModalWidget()); assert(dialog);
        selected=true; assert(!window.allowProjectClose(db.connectionName()));
        assert(sql.exec("UPDATE output_rows SET value='changed_after_snapshot' WHERE id=320"));
        dialog->selectFile(output.filePath("frozen.pdf")); static_cast<QDialog*>(dialog)->accept();
    });
    assert(window.outputDatasheet(true).value("error").toInt()==0 && selected);
    if(!reader.isEmpty()) {
        QProcess text; text.start(reader,{"-layout",output.filePath("frozen.pdf"),"-"}); assert(text.waitForFinished(10000) && text.exitCode()==0);
        const auto content=text.readAllStandardOutput(); assert(content.contains("row_320") && !content.contains("changed_after_snapshot"));
    }
    {
        const QByteArray source="Begin Form\nEnd\n";
        const QByteArray code=R"vb(Sub PrintData()
DoCmd.SelectObject acTable, "output_rows", False
DoCmd.RunCommand acCmdPrint
Me.Tag = "printed"
End Sub
Sub PreviewData()
DoCmd.SelectObject acTable, "output_rows", False
Application.RunCommand Command:=acCmdPrintPreview
Me.Tag = "previewed"
End Sub
Sub SetupData()
DoCmd.SelectObject acTable, "output_rows", False
Application.RunCommand Command:=acCmdPageSetup
Me.Tag = "configured"
End Sub
)vb";
        AccessFormPreview caller("output-command-caller",source,code,db,&window);
        std::vector<linaccess::VbaValue> arguments;
        const auto nativePdf=output.filePath("vba.pdf");
        QTimer::singleShot(0,&window,[&] {
            auto* dialog=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget()); assert(dialog);
            auto* printer=dialog->printer(); printer->setOutputFormat(QPrinter::PdfFormat); printer->setOutputFileName(nativePdf);
            dialog->QDialog::done(QDialog::Accepted);
        });
        const auto printed=caller.executeProcedure("PrintData",arguments);
        if(printed.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Native VBA print: "<<printed.errorNumber<<" "<<printed.explanation<<"\n";
        assert(printed.status==linaccess::VbaExecutionStatus::Completed && QFileInfo::exists(nativePdf));
        assert(makePreviewFormObject(caller)->member("Tag",{}).asText()=="printed");
        previewed=false; QTimer::singleShot(0,&window,inspectPreview);
        const auto preview=caller.executeProcedure("PreviewData",arguments);
        assert(preview.status==linaccess::VbaExecutionStatus::Completed && previewed && makePreviewFormObject(caller)->member("Tag",{}).asText()=="previewed");
        QTimer::singleShot(0,&window,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->objectName()=="native-datasheet-page-setup");
            dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
        });
        const auto configured=caller.executeProcedure("SetupData",arguments);
        assert(configured.status==linaccess::VbaExecutionStatus::Completed && makePreviewFormObject(caller)->member("Tag",{}).asText()=="configured");
        assert(caller.close());
    }
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QFileDialog*>(QApplication::activeModalWidget()); assert(dialog);
        const int index=tabs->indexOf(page); assert(index>=0);
        emit tabs->tabCloseRequested(index); assert(tabs->indexOf(page)<0);
        dialog->selectFile(path); dialog->setOption(QFileDialog::DontConfirmOverwrite,true); static_cast<QDialog*>(dialog)->accept();
    });
    assert(window.outputDatasheet(true).value("error").toInt()==2501 && read()==original);
    assert(sql.exec("INSERT INTO _la_objects(kind,name,definition) VALUES('query','output_query','{\"sql\":\"SELECT value,id FROM output_rows WHERE id IN (10,20) ORDER BY id DESC\"}')"));
    assert(window.openQueryDocument("output_query",0,2).value("error").toInt()==0);
    auto* queryView=tabs->currentWidget()->findChild<QTableView*>(); assert(queryView);
    queryView->setFocus(); window.activateWindow(); QApplication::processEvents();
    const auto query=linaccess::nativeDatasheetSnapshot(*queryView,"output_query");
    assert(query.rows==QVector<QStringList>({{"row_020","20"},{"row_010","10"}}));
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->objectName()=="native-datasheet-page-setup");
        dialog->findChild<QComboBox*>("report-page-orientation")->setCurrentIndex(1);
        dialog->findChild<QCheckBox*>("report-page-save")->setChecked(true);
        dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
    });
    assert(window.setupDatasheetPage().value("error").toInt()==0);
    assert(window.outputDatasheet(true,output.filePath("query.pdf")).value("error").toInt()==0);
    queryView->selectRow(1);
    const auto querySelection=output.filePath("query-selection.pdf");
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->testOption(QAbstractPrintDialog::PrintSelection));
        auto* printer=dialog->printer(); printer->setOutputFormat(QPrinter::PdfFormat); printer->setOutputFileName(querySelection);
        printer->setPrintRange(QPrinter::Selection); dialog->QDialog::done(QDialog::Accepted);
    });
    assert(window.outputDatasheet(false).value("error").toInt()==0);
    if(!reader.isEmpty()) {
        QProcess text; text.start(reader,{"-layout",querySelection,"-"}); assert(text.waitForFinished(10000) && text.exitCode()==0);
        const auto content=text.readAllStandardOutput(); assert(content.contains("row_010") && !content.contains("row_020"));
    }
    assert(window.closeQueryDocument(1,"output_query",2).value("error").toInt()==0);
    assert(sql.exec("DELETE FROM _la_objects WHERE kind='query' AND name='output_query'"));
    assert(sql.exec("DROP TABLE output_rows"));
}

void exerciseTableReplace(MainWindow& window,QSqlDatabase db) {
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE command_replace(id INTEGER PRIMARY KEY,value TEXT UNIQUE)"));
    assert(sql.exec("INSERT INTO command_replace VALUES(1,'alpha'),(2,'beta')"));
    assert(window.openTableDocument("command_replace",0,1)==0);
    auto* tabs=window.findChild<QTabWidget*>(); assert(tabs && tabs->currentWidget());
    linaccess::AccessTableView* view=nullptr;
    for(auto* candidate:tabs->currentWidget()->findChildren<QTableView*>()) if(auto* typed=dynamic_cast<linaccess::AccessTableView*>(candidate)) view=typed;
    assert(view); auto* model=qobject_cast<linaccess::AccessTableModel*>(view->model()); assert(model);
    view->sortByColumn(0,Qt::AscendingOrder); assert(model->index(0,0).data().toInt()==1);
    view->setCurrentIndex(model->index(0,1)); QApplication::setActiveWindow(&window); view->setFocus(); QApplication::processEvents();
    QTest::keyClick(view,Qt::Key_H,Qt::ControlModifier); QApplication::processEvents();
    QPointer<QDialog> dialog=view->findChild<QDialog*>("native-table-replace-dialog"); assert(dialog && dialog->isVisible() && !dialog->isModal());
    auto* sought=dialog->findChild<QLineEdit*>("native-table-find-text");
    auto* replacement=dialog->findChild<QLineEdit*>("native-table-replace-with");
    auto* apply=dialog->findChild<QPushButton*>("native-table-replace-current");
    auto* next=dialog->findChild<QPushButton*>("native-table-find-next");
    auto* match=dialog->findChild<QComboBox*>("native-table-find-match");
    assert(sought && replacement && apply && next && match && match->currentIndex()==1 && match->isEnabled());
    sought->setText("alpha"); replacement->setText("gamma"); next->click(); apply->click();
    assert(model->isDirty() && model->index(0,1).data(Qt::EditRole).toString()=="gamma");
    assert(sql.exec("SELECT value FROM command_replace WHERE id=1") && sql.next() && sql.value(0).toString()=="alpha"); sql.finish();
    assert(window.dispatchTableCommand(97).value("error").toInt()==0 && !model->isDirty());
    assert(sql.exec("SELECT value FROM command_replace WHERE id=1") && sql.next() && sql.value(0).toString()=="gamma"); sql.finish();
    sought->setText("gamma"); replacement->setText("beta"); apply->click();
    assert(model->isDirty() && window.dispatchTableCommand(97).value("error").toInt()==3146);
    assert(model->isDirty() && model->index(0,1).data(Qt::EditRole).toString()=="beta");
    assert(sql.exec("SELECT value FROM command_replace WHERE id=1") && sql.next() && sql.value(0).toString()=="gamma"); sql.finish();
    model->revertAll(); view->setCurrentIndex(model->index(0,1)); assert(model->setReadOnly(true));
    assert(window.dispatchTableCommand(29).value("error").toInt()==2046);
    sought->setText("gamma"); replacement->setText("forbidden"); apply->click();
    assert(!model->isDirty() && model->index(0,1).data(Qt::EditRole).toString()=="gamma");
    dialog->reject(); dispose(); assert(!dialog);
    assert(model->setReadOnly(false));
    QApplication::setActiveWindow(&window); view->setFocus(); QApplication::processEvents();
    auto* edit=window.findChild<QMenu*>("native-edit-menu"); auto* menu=window.findChild<QAction*>("table-replace"); assert(edit && menu);
    assert(QMetaObject::invokeMethod(edit,"aboutToShow",Qt::DirectConnection) && menu->isEnabled()); menu->trigger();
    dialog=view->findChild<QDialog*>("native-table-replace-dialog"); assert(dialog && dialog->isVisible());
    view->setCurrentIndex(model->index(0,1));
    view->setRecordNavigationGuard([view,model] { view->setCurrentIndex(model->index(1,1)); return true; });
    assert(!view->replaceCurrentText({"beta",1,1},"unintended"));
    assert(!model->isDirty() && model->lastError().nativeErrorCode()=="2501" && model->index(1,1).data().toString()=="beta");
    assert(window.closeTableDocument(0,"command_replace",2).value("error").toInt()==0); dispose(); assert(!dialog);
    assert(sql.exec("CREATE TABLE command_replace_all(id INTEGER PRIMARY KEY,value TEXT CHECK(id<>2 OR value<>'blocked'))"));
    assert(sql.exec("INSERT INTO command_replace_all VALUES(1,'Äpfel'),(2,'äpfel'),(3,NULL),(4,'other')"));
    assert(window.openTableDocument("command_replace_all",0,1)==0);
    view=nullptr;
    for(auto* candidate:tabs->currentWidget()->findChildren<QTableView*>()) if(auto* typed=dynamic_cast<linaccess::AccessTableView*>(candidate)) view=typed;
    assert(view); model=qobject_cast<linaccess::AccessTableModel*>(view->model()); assert(model);
    view->sortByColumn(1,Qt::DescendingOrder);
    for(int row=0;row<model->rowCount();++row) if(model->record(row).value("id").toInt()==2) view->setCurrentIndex(model->index(row,1));
    assert(view->openReplaceDialog()); dialog=view->findChild<QDialog*>("native-table-replace-dialog"); assert(dialog);
    sought=dialog->findChild<QLineEdit*>("native-table-find-text"); replacement=dialog->findChild<QLineEdit*>("native-table-replace-with");
    auto* all=dialog->findChild<QPushButton*>("native-table-replace-all"); auto* direction=dialog->findChild<QComboBox*>("native-table-find-direction");
    assert(sought && replacement && all && direction);
    sought->setText("ÄPFEL"); replacement->setText("Obst");
    direction->setCurrentIndex(direction->findData(1)); assert(!all->isEnabled());
    direction->setCurrentIndex(direction->findData(2)); assert(all->isEnabled()); all->click();
    assert(!model->isDirty() && model->record(view->currentIndex().row()).value("id").toInt()==2);
    assert(sql.exec("SELECT COUNT(*) FROM command_replace_all WHERE value='Obst'") && sql.next() && sql.value(0).toInt()==2); sql.finish();
    assert(sql.exec("SELECT value FROM command_replace_all WHERE id=3") && sql.next() && sql.value(0).isNull()); sql.finish();
    sought->setText("Obst"); replacement->setText("blocked"); all->click();
    assert(!model->isDirty());
    assert(sql.exec("SELECT COUNT(*) FROM command_replace_all WHERE value='Obst'") && sql.next() && sql.value(0).toInt()==2); sql.finish();
    assert(sql.exec("SELECT COUNT(*) FROM command_replace_all WHERE value='blocked'") && sql.next() && sql.value(0).toInt()==0); sql.finish();
    int draft=-1;
    for(int row=0;row<model->rowCount();++row) if(model->record(row).value("id").toInt()==4) draft=row;
    assert(draft>=0 && model->setData(model->index(draft,1),"unsaved",Qt::EditRole));
    replacement->setText("unintended"); all->click(); assert(model->isDirty() && model->index(draft,1).data(Qt::EditRole).toString()=="unsaved");
    assert(sql.exec("SELECT COUNT(*) FROM command_replace_all WHERE value='Obst'") && sql.next() && sql.value(0).toInt()==2); sql.finish();
    model->revertAll(); assert(window.closeTableDocument(0,"command_replace_all",2).value("error").toInt()==0); dispose(); assert(!dialog);
    assert(sql.exec("CREATE TABLE command_replace_parts(id INTEGER PRIMARY KEY,value TEXT CHECK(id<>2 OR value<>'blocked2'))"));
    assert(sql.exec("INSERT INTO command_replace_parts VALUES(1,'prefix-aa-aa-aa'),(2,'prefix-AA'),(3,'other'),(4,NULL)"));
    assert(window.openTableDocument("command_replace_parts",0,1)==0);view=nullptr;
    for(auto* candidate:tabs->currentWidget()->findChildren<QTableView*>()) if(auto* typed=dynamic_cast<linaccess::AccessTableView*>(candidate)) view=typed;
    assert(view);model=qobject_cast<linaccess::AccessTableModel*>(view->model());assert(model);view->sortByColumn(0,Qt::AscendingOrder);view->setCurrentIndex(model->index(0,1));
    assert(view->openReplaceDialog());dialog=view->findChild<QDialog*>("native-table-replace-dialog");assert(dialog);
    sought=dialog->findChild<QLineEdit*>("native-table-find-text");replacement=dialog->findChild<QLineEdit*>("native-table-replace-with");match=dialog->findChild<QComboBox*>("native-table-find-match");all=dialog->findChild<QPushButton*>("native-table-replace-all");apply=dialog->findChild<QPushButton*>("native-table-replace-current");
    match->setCurrentIndex(0);sought->setText("aa");replacement->setText("X");all->click();assert(!model->isDirty());
    assert(sql.exec("SELECT value FROM command_replace_parts ORDER BY id") && sql.next() && sql.value(0).toString()=="prefix-X-X-X" && sql.next() && sql.value(0).toString()=="prefix-X");sql.finish();
    match->setCurrentIndex(2);sought->setText("prefix-");replacement->clear();apply->click();assert(model->isDirty() && model->index(0,1).data(Qt::EditRole).toString()=="X-X-X");
    assert(sql.exec("SELECT value FROM command_replace_parts WHERE id=1") && sql.next() && sql.value(0).toString()=="prefix-X-X-X");sql.finish();assert(window.dispatchTableCommand(97).value("error").toInt()==0);
    match->setCurrentIndex(0);sought->setText("-");replacement->setText(".");apply->click();assert(model->isDirty() && model->index(0,1).data(Qt::EditRole).toString()=="X.X-X");assert(window.dispatchTableCommand(97).value("error").toInt()==0);
    match->setCurrentIndex(2);sought->setText("prefix-");replacement->setText("start-");all->click();assert(!model->isDirty());
    assert(sql.exec("SELECT value FROM command_replace_parts WHERE id=2") && sql.next() && sql.value(0).toString()=="start-X");sql.finish();
    assert(view->replaceAllText({"other",1,0,false,0,2},QString{}));assert(sql.exec("SELECT value IS NULL,length(value) FROM command_replace_parts WHERE id=3") && sql.next() && !sql.value(0).toBool() && sql.value(1).toInt()==0);sql.finish();
    assert(sql.exec("UPDATE command_replace_parts SET value='seed'||id WHERE id IN(1,2)"));assert(model->select());view->setCurrentIndex(model->index(0,1));
    assert(!view->replaceAllText({"seed",1,0,false,0,2},"blocked") && !model->isDirty());
    assert(sql.exec("SELECT value FROM command_replace_parts WHERE id IN(1,2) ORDER BY id") && sql.next() && sql.value(0).toString()=="seed1" && sql.next() && sql.value(0).toString()=="seed2");sql.finish();
    assert(!view->replaceAllText({"seed",1,0,false,0,2},QString("x")+QChar(0)+"y") && model->lastError().nativeErrorCode()=="3251" && !model->isDirty());
    dialog->reject();dispose();assert(window.closeTableDocument(0,"command_replace_parts",2).value("error").toInt()==0);

    assert(sql.exec("CREATE TABLE command_replace_fields(id TEXT PRIMARY KEY,a TEXT,b TEXT CHECK(id<>'seed-two' OR b<>'blocked2'),hidden TEXT,n INTEGER,derived TEXT GENERATED ALWAYS AS(a||'-calculated'),raw BLOB)"));
    assert(sql.exec("INSERT INTO command_replace_fields(id,a,b,hidden,n,raw) VALUES('seed-one','seed1','SEED1','seed-hidden',7,X'0102'),('seed-two','seed2','SEED2','seed-hidden',8,X'0304'),('third',NULL,'other','seed-hidden',9,NULL)"));
    assert(window.openTableDocument("command_replace_fields",0,1)==0);view=nullptr;
    for(auto* candidate:tabs->currentWidget()->findChildren<QTableView*>()) if(auto* typed=dynamic_cast<linaccess::AccessTableView*>(candidate)) view=typed;
    assert(view);model=qobject_cast<linaccess::AccessTableModel*>(view->model());assert(model);view->hideColumn(3);view->sortByColumn(1,Qt::DescendingOrder);
    int selectedRow=-1;for(int row=0;row<model->rowCount();++row) if(model->record(row).value("id").toString()=="seed-two") selectedRow=row;assert(selectedRow>=0);view->setCurrentIndex(model->index(selectedRow,1));
    assert(view->openReplaceDialog());dialog=view->findChild<QDialog*>("native-table-replace-dialog");assert(dialog);
    auto* scope=dialog->findChild<QComboBox*>("native-table-find-field");assert(scope && scope->findData(-1)>=0);scope->setCurrentIndex(scope->findData(-1));
    sought=dialog->findChild<QLineEdit*>("native-table-find-text");replacement=dialog->findChild<QLineEdit*>("native-table-replace-with");match=dialog->findChild<QComboBox*>("native-table-find-match");all=dialog->findChild<QPushButton*>("native-table-replace-all");apply=dialog->findChild<QPushButton*>("native-table-replace-current");
    auto* feedback=dialog->findChild<QLabel*>("native-table-find-result");assert(feedback);
    sought->setText("seed");replacement->setText("done");match->setCurrentIndex(0);all->click();assert(!model->isDirty() && feedback->text().startsWith("4 Feldwerte"));assert(model->record(view->currentIndex().row()).value("id").toString()=="seed-two" && view->currentIndex().column()==1);
    assert(sql.exec("SELECT id,a,b,hidden,n,derived,hex(raw) FROM command_replace_fields WHERE id='seed-two'") && sql.next() && sql.value(1).toString()=="done2" && sql.value(2).toString()=="done2" && sql.value(3).toString()=="seed-hidden" && sql.value(4).toInt()==8 && sql.value(5).toString()=="done2-calculated" && sql.value(6).toString()=="0304");sql.finish();
    assert(sql.exec("SELECT a IS NULL,raw IS NULL FROM command_replace_fields WHERE id='third'") && sql.next() && sql.value(0).toBool() && sql.value(1).toBool());sql.finish();
    sought->setText("done");replacement->setText("draft");apply->click();assert(model->isDirty() && model->index(view->currentIndex().row(),1).data(Qt::EditRole).toString()=="draft2");model->revertAll();
    assert(sql.exec("UPDATE command_replace_fields SET a=CASE id WHEN 'seed-one' THEN 'seed1' ELSE 'seed2' END,b=CASE id WHEN 'seed-one' THEN 'seed1' ELSE 'seed2' END WHERE id IN('seed-one','seed-two')"));assert(model->select());view->setCurrentIndex(model->index(0,1));
    sought->setText("seed");replacement->setText("blocked");all->click();assert(!model->isDirty());
    assert(sql.exec("SELECT COUNT(*) FROM command_replace_fields WHERE a LIKE 'blocked%' OR b LIKE 'blocked%'") && sql.next() && sql.value(0).toInt()==0);sql.finish();
    assert(sql.exec("SELECT a,b FROM command_replace_fields WHERE id='seed-one'") && sql.next() && sql.value(0).toString()=="seed1" && sql.value(1).toString()=="seed1");sql.finish();
    assert(model->setData(model->index(1,4),99,Qt::EditRole));replacement->setText("unintended");all->click();assert(model->isDirty() && model->index(1,4).data(Qt::EditRole).toInt()==99);model->revertAll();
    view->setRecordNavigationGuard([view]{view->hideColumn(2);return true;});assert(!view->replaceAllText({"seed",-1,0,false,0,2},"unexpected") && model->lastError().nativeErrorCode()=="2501" && !model->isDirty());view->showColumn(2);view->setRecordNavigationGuard({});
    assert(sql.exec("SELECT COUNT(*) FROM command_replace_fields WHERE a LIKE 'unexpected%' OR b LIKE 'unexpected%' OR a LIKE 'unintended%' OR b LIKE 'unintended%'") && sql.next() && sql.value(0).toInt()==0);sql.finish();
    int untouchedCount=9;assert(!model->replaceAllLiteralTextColumns({1,1},"seed","x",0,Qt::CaseInsensitive,&untouchedCount) && untouchedCount==0 && !model->isDirty());
    dialog->reject();dispose();assert(window.closeTableDocument(0,"command_replace_fields",2).value("error").toInt()==0);

}
void exerciseTableMultiDelete(MainWindow& window,QSqlDatabase db) {
    QSqlQuery sql(db); assert(sql.exec("PRAGMA foreign_keys=ON"));
    assert(sql.exec("CREATE TABLE delete_many(id INTEGER PRIMARY KEY,value TEXT)"));
    assert(sql.exec("INSERT INTO delete_many VALUES(1,'one'),(2,'two'),(3,'three')"));
    assert(sql.exec("CREATE TABLE delete_many_child(parent INTEGER REFERENCES delete_many(id))"));
    assert(sql.exec("INSERT INTO delete_many_child VALUES(3)"));
    assert(window.openTableDocument("delete_many",0,1)==0);
    auto* tabs=window.findChild<QTabWidget*>(); linaccess::AccessTableView* view=nullptr;
    for(auto* candidate:tabs->currentWidget()->findChildren<QTableView*>()) if(auto* typed=dynamic_cast<linaccess::AccessTableView*>(candidate)) view=typed;
    assert(view); auto* model=qobject_cast<linaccess::AccessTableModel*>(view->model()); assert(model);
    view->sortByColumn(0,Qt::AscendingOrder); QApplication::setActiveWindow(&window); view->setFocus(); QApplication::processEvents();
    QItemSelection cells(model->index(0,1),model->index(2,1));
    view->selectionModel()->select(cells,QItemSelectionModel::ClearAndSelect);
    view->selectionModel()->setCurrentIndex(model->index(0,1),QItemSelectionModel::NoUpdate);
    QTest::keyClick(view,Qt::Key_Minus,Qt::ControlModifier); assert(!model->isDirty());
    assert(!model->stageRecordDeletions({0,0}) && !model->isDirty());
    assert(!model->stageRecordDeletions({0,3}) && !model->isDirty());
    assert(model->setReadOnly(true) && !model->stageRecordDeletions({1}) && !model->isDirty() && model->setReadOnly(false));
    view->clearSelection();view->setCurrentIndex(model->index(1,1));
    QTest::keyClick(view,Qt::Key_Minus,Qt::ControlModifier);
    assert(model->canUndoBlock() && model->hasPendingRecord(1) && !model->hasPendingRecord(0) && !model->hasPendingRecord(2));
    QTest::keyClick(view,Qt::Key_Z,Qt::ControlModifier);
    assert(!model->isDirty() && model->canRedoBlock() && model->index(1,1).data().toString()=="two");
    QTest::keyClick(view,Qt::Key_Y,Qt::ControlModifier);
    assert(model->hasPendingRecord(1) && model->undoBlock() && !model->isDirty());
    assert(model->setData(model->index(1,1),"changed") && !model->canRedoBlock() && !model->canUndoBlock());
    assert(model->undoPendingRecord(1) && !model->isDirty() && model->index(1,1).data().toString()=="two");
    assert(!model->canRedoBlock());
    const auto selectRecords=[&] {
        QItemSelection rows; rows.select(model->index(0,0),model->index(0,1)); rows.select(model->index(2,0),model->index(2,1));
        view->selectionModel()->select(rows,QItemSelectionModel::ClearAndSelect|QItemSelectionModel::Rows);
        view->selectionModel()->setCurrentIndex(model->index(0,1),QItemSelectionModel::NoUpdate);
    };
    selectRecords(); QTest::keyClick(view,Qt::Key_Minus,Qt::ControlModifier); assert(model->isDirty());
    assert(sql.exec("SELECT COUNT(*) FROM delete_many") && sql.next() && sql.value(0).toInt()==3); sql.finish();
    assert(model->canUndoBlock() && !model->canRedoBlock());
    QTest::keyClick(view,Qt::Key_Z,Qt::ControlModifier);
    assert(!model->isDirty() && !model->canUndoBlock() && model->canRedoBlock());
    assert(model->rowCount()==3 && model->index(0,0).data().toInt()==1 && model->index(2,0).data().toInt()==3);
    QTest::keyClick(view,Qt::Key_Y,Qt::ControlModifier);
    assert(model->isDirty() && model->hasPendingRecord(0) && !model->hasPendingRecord(1) && model->hasPendingRecord(2));
    assert(window.dispatchTableCommand(97).value("error").toInt()==3146);
    assert(sql.exec("SELECT COUNT(*) FROM delete_many") && sql.next() && sql.value(0).toInt()==3); sql.finish();
    assert(model->canUndoBlock() && model->undoBlock() && !model->isDirty());
    assert(model->redoBlock() && model->hasPendingRecord(0) && model->hasPendingRecord(2));
    model->revertAll(); assert(!model->isDirty());
    assert(sql.exec("DELETE FROM delete_many_child")); sql.finish();
    selectRecords(); QTest::keyClick(view,Qt::Key_Minus,Qt::ControlModifier);
    assert(window.dispatchTableCommand(97).value("error").toInt()==0 && !model->isDirty());
    assert(sql.exec("SELECT id FROM delete_many") && sql.next() && sql.value(0).toInt()==2 && !sql.next()); sql.finish();
    assert(window.closeTableDocument(0,"delete_many",2).value("error").toInt()==0); dispose();
}

void exerciseStoredReport(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE native_report_rows(id INTEGER PRIMARY KEY,name TEXT)"));
    assert(sql.exec("INSERT INTO native_report_rows VALUES(1,'first'),(2,'second'),(3,'third')"));
    assert(sql.exec("CREATE TABLE native_report_events(kind TEXT)"));
    const QString source="SELECT TOP 2 id,\n name AS [Display value]\n FROM native_report_rows ORDER BY id";
    const QString module=R"VBA(Private counter As Long
Sub Report_Open(Cancel As Integer)
Dim typed As Report
Set typed=Me
If Not TypeOf typed Is Access.Report Then Err.Raise 5
CurrentDb.Execute "INSERT INTO native_report_events VALUES('open')"
End Sub
Sub Report_Load()
counter=counter+1
Me.Tag=CStr(counter)
Me![Display value].Tag="bound"
If Not Me![Display value].CanGrow Then Err.Raise 5
If Not Me![Display value].CanShrink Then Err.Raise 5
If Not Me.Section(acDetail).CanShrink Then Err.Raise 5
If Not Me.Section(acDetail).KeepTogether Then Err.Raise 5
If Me.Section(acHeader).ForceNewPage<>2 Then Err.Raise 5
End Sub
Sub Increment()
counter=counter+1
Me.Tag=CStr(counter)
End Sub
Sub Report_Close()
CurrentDb.Execute "INSERT INTO native_report_events VALUES('close')"
End Sub
)VBA";
    auto* create=action(window,"+ Bericht"); assert(create);
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->objectName()=="native-report-designer");
        dialog->findChild<QLineEdit*>("native-report-name")->setText("Owned Native Report");
        dialog->findChild<QLineEdit*>("native-report-title")->setText("Owned report title");
        dialog->findChild<QPlainTextEdit*>("native-report-sql")->setPlainText(source);
        dialog->findChild<QPlainTextEdit*>("native-report-vba")->setPlainText(module);
        dialog->findChild<QCheckBox*>("native-report-cangrow")->setChecked(true);dialog->findChild<QCheckBox*>("native-report-canshrink")->setChecked(true);dialog->findChild<QCheckBox*>("native-report-detail-canshrink")->setChecked(true);dialog->findChild<QCheckBox*>("native-report-detail-keep")->setChecked(true);
        dialog->findChild<QLineEdit*>("native-report-running-field")->setText("id");
        dialog->findChild<QComboBox*>("native-report-page-break")->setCurrentIndex(3);
        dialog->findChild<QComboBox*>("native-report-header-break")->setCurrentIndex(2);
        auto* code=dialog->findChild<QPlainTextEdit*>("native-report-vba");
        QApplication::setActiveWindow(dialog); code->setFocus(); QApplication::processEvents();
        QTest::keyClick(code,Qt::Key_S,Qt::ControlModifier);
        assert(!dialog->isWindowModified());
        assert(dialog->isVisible() && QApplication::activeModalWidget()==dialog);
        assert(sql.exec("SELECT definition FROM main._la_objects WHERE kind='report' AND name='Owned Native Report'") && sql.next());
        assert(QJsonDocument::fromJson(sql.value(0).toByteArray()).object().value("sql").toString()==source); sql.finish();
        dialog->findChild<QPushButton*>("native-report-save")->click();
    });
    create->trigger(); QApplication::processEvents();
    assert(sql.exec("SELECT definition FROM main._la_objects WHERE kind='report' AND name='Owned Native Report'") && sql.next());
    const auto saved=QJsonDocument::fromJson(sql.value(0).toByteArray()).object(); sql.finish();
    assert(saved.value("sql").toString()==source && saved.value("vba").toString()==module);
    assert(saved.value("can_grow").toBool()&&saved.value("can_shrink").toBool()&&saved.value("detail_can_shrink").toBool()&&saved.value("detail_keep_together").toBool());
    assert(saved.value("running_sum_field").toString()=="id");
    {const auto packet=nativeStoredReport("validation",saved,db);const auto layout=parseAccessFormLayout(QString::fromUtf8(packet.layout));bool found=false;for(const auto& control:layout.controls) if(control.name=="id") {assert(control.runningSum==2 && !control.canGrow && control.canShrink);found=true;}assert(found);
        for(const auto& field:{QString("missing"),QString("Display value")}) {auto bad=saved;bad.insert("running_sum_field",field);int code=0;try {(void)nativeStoredReport("invalid",bad,db);}catch(const VbaRuntimeError& error){code=error.number;}assert(code==(field=="missing" ? 3265 : 3251));}}
    assert(saved.value("detail_force_new_page").toInt()==3 && saved.value("header_force_new_page").toInt()==2);
    assert(sql.exec("SELECT COUNT(*) FROM native_report_events") && sql.next() && sql.value(0).toInt()==0); sql.finish();
    auto* explorer=window.findChild<QTreeWidget*>("database-explorer"); assert(explorer);
    QTreeWidgetItem* selected=nullptr;
    for(QTreeWidgetItemIterator item(explorer);*item;++item)
        if((*item)->data(0,Qt::UserRole).toString()=="report" && (*item)->text(0)=="Owned Native Report") selected=*item;
    assert(selected); explorer->setCurrentItem(selected);
    assert(sql.exec("CREATE TEMP TABLE _la_objects(kind TEXT,name TEXT,definition TEXT)"));
    assert(sql.exec("INSERT INTO temp._la_objects VALUES('report','Owned Native Report','{}')"));
    assert(QMetaObject::invokeMethod(explorer,"itemDoubleClicked",Qt::DirectConnection,Q_ARG(QTreeWidgetItem*,selected),Q_ARG(int,0)));
    QApplication::processEvents();
    const auto locate=[&](const QString& name=QStringLiteral("Owned Native Report")) {
        QPointer<AccessFormPreview> found;
        for(const auto& document:AccessFormPreview::projectDocuments(db))
            if(document && document->documentKind()==AccessDocumentKind::Report && document->documentName()==name) found=document;
        return found;
    };
    auto report=locate(); assert(report && report->parentWidget()==&window && report->hasDataSource());
    assert(report->eventResult("OnLoad") && report->eventResult("OnLoad")->status==VbaExecutionStatus::Completed);
    auto object=makePreviewFormObject(*report);
    assert(object->member("RecordSource",{}).asText()==source.toStdString() && object->member("Tag",{}).asText()=="1");
    auto* value=report->findChild<QLineEdit*>("access-control-Display value"); assert(value && value->isReadOnly() && value->text()=="first" && value->property("la_access_tag").toString()=="bound");
    assert(report->findChild<QComboBox*>("access-record-selector")->count()==3);
    assert(report->findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==3);
    QTimer::singleShot(0,report,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->objectName()=="access-report-page-setup-dialog");
        auto* save=dialog->findChild<QCheckBox*>("report-page-save"); assert(save && save->isEnabled()); save->setChecked(true);
        dialog->findChild<QComboBox*>("report-page-orientation")->setCurrentIndex(1);
        dialog->findChild<QDoubleSpinBox*>("report-page-left")->setValue(25);
        dialog->findChild<QDialogButtonBox*>("report-page-buttons")->button(QDialogButtonBox::Ok)->click();
    });
    report->findChild<QAction*>("access-report-page-setup")->trigger();
    assert(sql.exec("SELECT definition FROM main._la_objects WHERE kind='report' AND name='Owned Native Report'") && sql.next());
    const auto withPage=QJsonDocument::fromJson(sql.value(0).toByteArray()).object(); sql.finish();
    assert(withPage.value("sql").toString()==source && withPage.value("vba").toString()==module);
    assert(withPage.value("page_setup").toObject().value("orientation").toInt()==1);
    assert(sql.exec("SELECT definition FROM temp._la_objects WHERE kind='report'") && sql.next() && sql.value(0).toString()=="{}"); sql.finish();
    std::vector<VbaValue> none;
    assert(report->executeProcedure("Increment",none).status==VbaExecutionStatus::Completed && object->member("Tag",{}).asText()=="2");
    QTemporaryDir output; assert(output.isValid() && report->exportReportPdf(output.filePath("owned.pdf")));
    assert(report->close()); dispose(); assert(!locate());
    auto filtered=saved; auto filteredSource=source; filteredSource.replace("TOP 2 ",""); filtered.insert("sql",filteredSource);
    sql.prepare("INSERT INTO main._la_objects(kind,name,definition) VALUES('report','Owned Filtered Report',?)");
    sql.addBindValue(QString::fromUtf8(QJsonDocument(filtered).toJson(QJsonDocument::Compact))); assert(sql.exec()); sql.finish();
    const QByteArray callerSource="Begin Form\nBegin Section\nHeight =300\nEnd\nEnd";
    const QByteArray callerCode="Sub OpenStored()\nDoCmd.OpenReport \"owned filtered report\", acViewPreview, , \"id=2\"\nEnd Sub";
    AccessFormPreview caller("Stored report caller",callerSource,callerCode,db,&window);
    caller.show(); QApplication::setActiveWindow(&caller); QApplication::processEvents();
    const auto opened=caller.executeProcedure("OpenStored",none);
    if (opened.status!=VbaExecutionStatus::Completed) std::cerr<<"Stored report OpenReport: error="<<opened.errorNumber<<", line="<<opened.line<<", "<<opened.explanation<<'\n';
    assert(opened.status==VbaExecutionStatus::Completed);
    report=locate("Owned Filtered Report"); assert(report && report->findChild<QLineEdit*>("access-control-Display value")->text()=="second");
    assert(caller.close() && AccessFormPreview::projectObjectLoaded(db,AccessDocumentKind::Report,"Owned Filtered Report"));
    assert(report->close()); dispose();
    assert(sql.exec("DROP TABLE temp._la_objects"));
    assert(QMetaObject::invokeMethod(explorer,"itemDoubleClicked",Qt::DirectConnection,Q_ARG(QTreeWidgetItem*,selected),Q_ARG(int,0)));
    assert(locate());
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->objectName()=="access-report-page-setup-dialog");
        assert(dialog->findChild<QComboBox*>("report-page-orientation")->currentIndex()==1);
        assert(dialog->findChild<QDoubleSpinBox*>("report-page-left")->value()==25);
        dialog->reject();
    });
    locate()->findChild<QAction*>("access-report-page-setup")->trigger();
    assert(locate()->close()); dispose();
    auto invalidDesign=withPage; auto invalidPage=invalidDesign.value("page_setup").toObject();
    invalidPage.insert("orientation",2); invalidDesign.insert("page_setup",invalidPage);
    sql.prepare("UPDATE main._la_objects SET definition=? WHERE kind='report' AND name='Owned Native Report'");
    sql.addBindValue(QString::fromUtf8(QJsonDocument(invalidDesign).toJson(QJsonDocument::Compact))); assert(sql.exec()); sql.finish();
    assert(QMetaObject::invokeMethod(explorer,"itemDoubleClicked",Qt::DirectConnection,Q_ARG(QTreeWidgetItem*,selected),Q_ARG(int,0)));
    auto invalidReport=locate(); assert(invalidReport && !invalidReport->findChild<QTabWidget*>("access-report-view-tabs")->isTabEnabled(0));
    QFile protectedPdf(output.filePath("owned.pdf")); assert(protectedPdf.open(QIODevice::ReadOnly));
    const auto previousPdf=protectedPdf.readAll(); protectedPdf.close();
    assert(!invalidReport->exportReportPdf(output.filePath("owned.pdf")));
    assert(protectedPdf.open(QIODevice::ReadOnly) && protectedPdf.readAll()==previousPdf); protectedPdf.close();
    QTimer::singleShot(0,invalidReport,[] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->objectName()=="access-report-page-setup-dialog");
        dialog->findChild<QComboBox*>("report-page-orientation")->setCurrentIndex(1);
        dialog->findChild<QDoubleSpinBox*>("report-page-left")->setValue(25);
        dialog->findChild<QCheckBox*>("report-page-save")->setChecked(true);
        dialog->findChild<QDialogButtonBox*>("report-page-buttons")->button(QDialogButtonBox::Ok)->click();
    });
    invalidReport->findChild<QAction*>("access-report-page-setup")->trigger();
    assert(invalidReport->findChild<QTabWidget*>("access-report-view-tabs")->isTabEnabled(0));
    assert(invalidReport->exportReportPdf(output.filePath("repaired.pdf")));
    auto* edit=window.findChild<QAction*>("native-report-edit"); assert(edit);
    auto* viewMenu=window.findChild<QMenu*>("native-view-menu");assert(viewMenu&&QMetaObject::invokeMethod(viewMenu,"aboutToShow",Qt::DirectConnection)&&edit->isEnabled());
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->objectName()=="native-report-designer");
        assert(!AccessFormPreview::projectObjectLoaded(db,AccessDocumentKind::Report,"Owned Native Report"));
        assert(dialog->findChild<QPlainTextEdit*>("native-report-sql")->toPlainText()==source);
        assert(dialog->findChild<QPlainTextEdit*>("native-report-vba")->toPlainText()==module);
        assert(dialog->findChild<QComboBox*>("native-report-page-break")->currentIndex()==3);
        assert(dialog->findChild<QComboBox*>("native-report-header-break")->currentIndex()==2);
        assert(dialog->findChild<QLineEdit*>("native-report-running-field")->text()=="id");
        bool previewed=false;
        QTimer::singleShot(0,dialog,[&] {
            auto* preview=dynamic_cast<AccessFormPreview*>(QApplication::activeModalWidget());
            assert(preview && preview->documentKind()==AccessDocumentKind::Report && preview->hasDataSource());
            assert(preview->findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==3);
            QTimer::singleShot(0,preview,[] {
                auto* setup=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(setup && setup->objectName()=="access-report-page-setup-dialog");
                setup->findChild<QDoubleSpinBox*>("report-page-left")->setValue(30);
                setup->findChild<QCheckBox*>("report-page-save")->setChecked(true);
                setup->findChild<QDialogButtonBox*>("report-page-buttons")->button(QDialogButtonBox::Ok)->click();
            });
            preview->findChild<QAction*>("access-report-page-setup")->trigger();
            previewed=true; preview->reject();
        });
        dialog->findChild<QPushButton*>("native-report-preview")->click();
        assert(previewed && QApplication::activeModalWidget()==dialog);
        assert(dialog->findChild<QPlainTextEdit*>("native-report-sql")->toPlainText()==source);
        dialog->findChild<QPushButton*>("native-report-save")->click();
    });
    explorer->setCurrentItem(selected); edit->trigger(); dispose();
    assert(sql.exec("SELECT definition FROM main._la_objects WHERE kind='report' AND name='Owned Native Report'") && sql.next());
    const auto finalDesign=QJsonDocument::fromJson(sql.value(0).toByteArray()).object(); sql.finish();
    assert(finalDesign.value("page_setup").toObject().value("margins_mm").toArray()[0].toDouble()==30);
    assert(finalDesign.value("sql").toString()==source && finalDesign.value("vba").toString()==module);
    assert(finalDesign.value("running_sum_field").toString()=="id");
    assert(sql.exec("SELECT COUNT(*) FROM native_report_events WHERE kind='open'") && sql.next() && sql.value(0).toInt()==5); sql.finish();
    assert(sql.exec("SELECT COUNT(*) FROM native_report_events WHERE kind='close'") && sql.next() && sql.value(0).toInt()==5); sql.finish();
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog);
        dialog->findChild<QLineEdit*>("native-report-name")->setText("Owned Summary Report");
        dialog->findChild<QPlainTextEdit*>("native-report-sql")->setPlainText("SELECT id FROM native_report_rows ORDER BY id");
        dialog->findChild<QLineEdit*>("native-report-footer-expression")->setText("=Sum([id])");
        QTimer::singleShot(0,dialog,[&] {auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-report-group-designer");auto* list=editor->findChild<QTableWidget*>("native-report-groups-list");assert(list && list->rowCount()==0);editor->findChild<QPushButton*>("native-report-group-add")->click();assert(list->rowCount()==1);qobject_cast<QComboBox*>(list->cellWidget(0,0))->setCurrentText("id");qobject_cast<QLineEdit*>(list->cellWidget(0,3))->setText("=Count(*)");qobject_cast<QCheckBox*>(list->cellWidget(0,4))->setChecked(true);editor->findChild<QDialogButtonBox*>("native-report-group-buttons")->button(QDialogButtonBox::Ok)->click();});
        dialog->findChild<QPushButton*>("native-report-group-design")->click();
        dialog->findChild<QLineEdit*>("native-report-running-field")->setText("id");
        auto* runningMode=dialog->findChild<QComboBox*>("native-report-running-mode");assert(runningMode);runningMode->setCurrentIndex(runningMode->findData(1));
        auto* runningGrow=dialog->findChild<QCheckBox*>("native-report-running-cangrow");assert(runningGrow && runningGrow->isEnabled() && !runningGrow->isChecked());runningGrow->setChecked(true);
        auto* runningNull=dialog->findChild<QCheckBox*>("native-report-running-null-as-zero");assert(runningNull && runningNull->isEnabled() && !runningNull->isChecked());runningNull->setChecked(true);

        dialog->findChild<QComboBox*>("native-report-footer-break")->setCurrentIndex(0);
        dialog->findChild<QComboBox*>("native-report-page-header-mode")->setCurrentIndex(3);
        dialog->findChild<QComboBox*>("native-report-page-footer-mode")->setCurrentIndex(2);
        dialog->findChild<QPushButton*>("native-report-save")->click();
    });
    create->trigger(); QApplication::processEvents();
    assert(sql.exec("SELECT definition FROM main._la_objects WHERE kind='report' AND name='Owned Summary Report'") && sql.next());
    const auto summaryDesign=QJsonDocument::fromJson(sql.value(0).toByteArray()).object(); sql.finish();
    assert(summaryDesign.value("groups").toArray()[0].toObject().value("repeat_header").toBool());
    assert(summaryDesign.value("running_sum_mode").toInt()==1 && summaryDesign.value("running_sum_field").toString()=="id" && summaryDesign.value("running_sum_can_grow").toBool() && summaryDesign.value("running_sum_null_as_zero").toBool());
    {const auto packet=nativeStoredReport("group growth validation",summaryDesign,db);const auto layout=parseAccessFormLayout(QString::fromUtf8(packet.layout));bool found=false;for(const auto& control:layout.controls)if(control.name=="id"){assert(control.runningSum==1 && control.canGrow && control.controlSource=="=Nz([id],0)");found=true;}assert(found);}
    assert(summaryDesign.value("groups").toArray().size()==1 && summaryDesign.value("groups").toArray()[0].toObject().value("footer_expression").toString()=="=Count(*)");
    assert(summaryDesign.value("footer_expression").toString()=="=Sum([id])" && summaryDesign.value("footer_force_new_page").toInt()==0 && summaryDesign.value("page_header").toInt()==3 && summaryDesign.value("page_footer").toInt()==2);
    selected=nullptr;
    for(QTreeWidgetItemIterator item(explorer);*item;++item)
        if((*item)->data(0,Qt::UserRole).toString()=="report" && (*item)->text(0)=="Owned Summary Report") selected=*item;
    assert(selected); explorer->setCurrentItem(selected);
    assert(QMetaObject::invokeMethod(explorer,"itemDoubleClicked",Qt::DirectConnection,Q_ARG(QTreeWidgetItem*,selected),Q_ARG(int,0)));
    QApplication::processEvents();
    auto summaryReport=locate("Owned Summary Report"); assert(summaryReport);
    const auto total=makePreviewControlsObject(*summaryReport)->member("Item",{VbaValue::string("native_report_summary")}).object->member("Value",{});
    assert(total.asNumber()==6);
    assert(summaryReport->findChild<QPrintPreviewWidget*>("access-report-pages")->pageCount()==2);
    assert(summaryReport->exportReportPdf(output.filePath("owned-summary.pdf")));
    assert(summaryReport->close()); dispose();
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog);
        assert(dialog->findChild<QLineEdit*>("native-report-footer-expression")->text()=="=Sum([id])");
        assert(dialog->findChild<QComboBox*>("native-report-running-mode")->currentData().toInt()==1 && dialog->findChild<QLineEdit*>("native-report-running-field")->text()=="id" && dialog->findChild<QCheckBox*>("native-report-running-cangrow")->isChecked() && dialog->findChild<QCheckBox*>("native-report-running-null-as-zero")->isChecked());
        QTimer::singleShot(0,dialog,[&] {auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-report-group-designer");auto* list=editor->findChild<QTableWidget*>("native-report-groups-list");assert(list && list->rowCount()==1 && qobject_cast<QComboBox*>(list->cellWidget(0,0))->currentText()=="id" && qobject_cast<QCheckBox*>(list->cellWidget(0,2))->isChecked() && qobject_cast<QLineEdit*>(list->cellWidget(0,3))->text()=="=Count(*)" && qobject_cast<QCheckBox*>(list->cellWidget(0,4))->isChecked());editor->reject();});
        dialog->findChild<QPushButton*>("native-report-group-design")->click();

        assert(dialog->findChild<QComboBox*>("native-report-footer-break")->currentIndex()==0 && dialog->findChild<QComboBox*>("native-report-page-header-mode")->currentIndex()==3 && dialog->findChild<QComboBox*>("native-report-page-footer-mode")->currentIndex()==2);
        dialog->reject();
    });
    explorer->setCurrentItem(selected); edit->trigger(); dispose();
}

void exerciseRecordEscape(MainWindow& window,QSqlDatabase db) {
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE command_record_undo(id INTEGER PRIMARY KEY AUTOINCREMENT,value TEXT UNIQUE)"));
    assert(sql.exec("INSERT INTO command_record_undo(value) VALUES('alpha'),('beta')"));
    assert(window.openTableDocument("command_record_undo",0,1)==0);
    auto* tabs=window.findChild<QTabWidget*>(); assert(tabs && tabs->currentWidget());
    linaccess::AccessTableView* view=nullptr;
    for(auto* candidate:tabs->currentWidget()->findChildren<QTableView*>()) if(auto* typed=dynamic_cast<linaccess::AccessTableView*>(candidate)) view=typed;
    assert(view); auto* model=qobject_cast<linaccess::AccessTableModel*>(view->model()); assert(model);
    view->sortByColumn(0,Qt::AscendingOrder); view->setCurrentIndex(model->index(0,1));
    assert(model->setData(model->index(0,1),"first-draft") && model->setData(model->index(1,1),"other-draft"));
    QApplication::setActiveWindow(&window); view->setFocus(); view->edit(view->currentIndex()); QApplication::processEvents();
    auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget()); assert(editor); editor->setText("uncommitted-editor");
    QTest::keyClick(editor,Qt::Key_Escape); QApplication::processEvents();
    assert(model->index(0,1).data().toString()=="first-draft" && model->index(1,1).data().toString()=="other-draft");
    view->setFocus(); QTest::keyClick(view,Qt::Key_Escape);
    assert(model->index(0,1).data().toString()=="alpha" && model->index(1,1).data().toString()=="other-draft" && model->isDirty());
    assert(!model->hasPendingRecord(0) && model->hasPendingRecord(1));
    assert(sql.exec("SELECT value FROM command_record_undo WHERE id=2") && sql.next() && sql.value(0).toString()=="beta"); sql.finish();
    assert(window.dispatchTableCommand(28).value("error").toInt()==0 && model->rowCount()==3 && model->hasPendingRecord(1));
    assert(sql.exec("SELECT COUNT(*) FROM command_record_undo") && sql.next() && sql.value(0).toInt()==2);sql.finish();
    assert(model->setData(model->index(2,1),"new-draft"));
    assert(window.dispatchTableCommand(28).value("error").toInt()==3251 && model->rowCount()==3 && model->hasPendingRecord(1) && model->hasPendingRecord(2));
    view->setFocus(); QTest::keyClick(view,Qt::Key_Escape);
    assert(model->rowCount()==2 && model->index(1,1).data().toString()=="other-draft" && model->hasPendingRecord(1));
    view->setCurrentIndex(model->index(1,1)); QTest::keyClick(view,Qt::Key_Escape); assert(!model->isDirty());
    view->setCurrentIndex(model->index(0,1)); assert(model->setData(model->index(0,1),"saved"));
    assert(window.dispatchTableCommand(97).value("error").toInt()==0 && !model->isDirty());
    view->setFocus(); QTest::keyClick(view,Qt::Key_Escape);
    assert(sql.exec("SELECT value FROM command_record_undo WHERE id=1") && sql.next() && sql.value(0).toString()=="saved"); sql.finish();
    assert(model->setData(model->index(0,1),"saved-by-down"));
    view->setCurrentIndex(model->index(0,1)); QTest::keyClick(view,Qt::Key_Down);
    assert(view->currentIndex().row()==1 && view->currentIndex().column()==1 && !model->isDirty());
    assert(sql.exec("SELECT value FROM command_record_undo WHERE id=1") && sql.next() && sql.value(0).toString()=="saved-by-down"); sql.finish();
    assert(model->setData(model->index(1,1),"saved-by-down"));
    QTest::keyClick(view,Qt::Key_Up);
    assert(view->currentIndex().row()==1 && model->isDirty() && model->lastError().nativeErrorCode()=="3146");
    assert(sql.exec("SELECT value FROM command_record_undo WHERE id=2") && sql.next() && sql.value(0).toString()=="beta"); sql.finish();
    QTest::keyClick(view,Qt::Key_Escape); assert(!model->isDirty());
    QTest::keyClick(view,Qt::Key_Up); assert(view->currentIndex().row()==0 && view->currentIndex().column()==1);
    assert(model->setData(model->index(0,1),"saved-by-tab"));
    view->setFocus(); QTest::keyClick(view,Qt::Key_Tab);
    assert(view->currentIndex().row()==1 && view->currentIndex().column()==0 && !model->isDirty());
    assert(sql.exec("SELECT value FROM command_record_undo WHERE id=1") && sql.next() && sql.value(0).toString()=="saved-by-tab"); sql.finish();
    QTest::keyClick(view,Qt::Key_Backtab,Qt::ShiftModifier);
    assert(view->currentIndex().row()==0 && view->currentIndex().column()==1);
    view->edit(view->currentIndex()); QApplication::processEvents();
    editor=qobject_cast<QLineEdit*>(QApplication::focusWidget()); assert(editor); editor->setText("saved-by-editor-tab");
    QTest::keyClick(editor,Qt::Key_Tab); QApplication::processEvents();
    assert(view->currentIndex().row()==1 && view->currentIndex().column()==0 && !model->isDirty());
    assert(sql.exec("SELECT value FROM command_record_undo WHERE id=1") && sql.next() && sql.value(0).toString()=="saved-by-editor-tab"); sql.finish();
    view->setCurrentIndex(model->index(0,1)); assert(model->setData(model->index(0,1),"beta"));
    view->setFocus(); QTest::keyClick(view,Qt::Key_Tab);
    assert(view->currentIndex().row()==0 && view->currentIndex().column()==1 && model->isDirty() && model->lastError().nativeErrorCode()=="3146");
    assert(sql.exec("SELECT value FROM command_record_undo WHERE id=1") && sql.next() && sql.value(0).toString()=="saved-by-editor-tab"); sql.finish();
    if(auto* live=qobject_cast<QLineEdit*>(QApplication::focusWidget());live && view->isAncestorOf(live)) QTest::keyClick(live,Qt::Key_Escape);
    view->setFocus(); QTest::keyClick(view,Qt::Key_Escape); assert(!model->isDirty());
    assert(model->setData(model->index(0,1),"saved-by-ctrl-end"));
    QTest::keyClick(view,Qt::Key_End,Qt::ControlModifier);
    assert(view->currentIndex().row()==1 && view->currentIndex().column()==1 && !model->isDirty());
    assert(sql.exec("SELECT value FROM command_record_undo WHERE id=1") && sql.next() && sql.value(0).toString()=="saved-by-ctrl-end"); sql.finish();
    assert(model->setData(model->index(1,1),"saved-by-ctrl-home"));
    QTest::keyClick(view,Qt::Key_Home,Qt::ControlModifier);
    assert(view->currentIndex().row()==0 && view->currentIndex().column()==0 && !model->isDirty());
    assert(sql.exec("SELECT value FROM command_record_undo WHERE id=2") && sql.next() && sql.value(0).toString()=="saved-by-ctrl-home"); sql.finish();
    assert(model->setData(model->index(0,1),"same-record-draft"));
    QTest::keyClick(view,Qt::Key_Home,Qt::ControlModifier); assert(model->isDirty() && view->currentIndex().row()==0);
    assert(sql.exec("SELECT value FROM command_record_undo WHERE id=1") && sql.next() && sql.value(0).toString()=="saved-by-ctrl-end"); sql.finish();
    QTest::keyClick(view,Qt::Key_Escape); QTest::keyClick(view,Qt::Key_End,Qt::ControlModifier);
    assert(model->setData(model->index(1,1),"saved-by-ctrl-end")); QTest::keyClick(view,Qt::Key_Home,Qt::ControlModifier);
    assert(view->currentIndex().row()==1 && model->isDirty() && model->lastError().nativeErrorCode()=="3146");
    QTest::keyClick(view,Qt::Key_Escape); assert(!model->isDirty());
    view->setCurrentIndex(model->index(0,1));
    assert(model->setData(model->index(0,1),"new-row-saved-current") && model->setData(model->index(1,1),"new-row-other-draft"));
    assert(window.dispatchTableCommand(28).value("error").toInt()==0 && model->rowCount()==3 && view->currentIndex().row()==2 && !model->hasPendingRecord(0) && model->hasPendingRecord(1));
    assert(model->index(1,1).data(Qt::EditRole).toString()=="new-row-other-draft");
    assert(sql.exec("SELECT value FROM command_record_undo WHERE id=1") && sql.next() && sql.value(0).toString()=="new-row-saved-current");sql.finish();
    assert(sql.exec("SELECT value FROM command_record_undo WHERE id=2") && sql.next() && sql.value(0).toString()=="saved-by-ctrl-home");sql.finish();
    view->setFocus();QTest::keyClick(view,Qt::Key_Escape);assert(model->rowCount()==2 && model->hasPendingRecord(1));
    view->setCurrentIndex(model->index(1,1));QTest::keyClick(view,Qt::Key_Escape);assert(!model->isDirty());
    assert(window.closeTableDocument(0,"command_record_undo",2).value("error").toInt()==0); dispose();
}
void exercisePageNavigation(MainWindow& window,QSqlDatabase db) {
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE command_page_navigation(id INTEGER PRIMARY KEY,value TEXT UNIQUE)"));
    assert(sql.exec("WITH RECURSIVE n(i) AS (VALUES(1) UNION ALL SELECT i+1 FROM n WHERE i<600) INSERT INTO command_page_navigation SELECT i,'page-row-'||i FROM n"));
    assert(window.openTableDocument("command_page_navigation",0,1)==0);
    auto* tabs=window.findChild<QTabWidget*>(); assert(tabs && tabs->currentWidget());
    linaccess::AccessTableView* view=nullptr;
    for(auto* candidate:tabs->currentWidget()->findChildren<QTableView*>()) if(auto* typed=dynamic_cast<linaccess::AccessTableView*>(candidate)) view=typed;
    assert(view); auto* model=qobject_cast<linaccess::AccessTableModel*>(view->model()); assert(model);
    window.resize(1100,700); QApplication::setActiveWindow(&window); QApplication::processEvents();
    view->sortByColumn(0,Qt::AscendingOrder); view->setCurrentIndex(model->index(0,1)); view->setFocus();
    assert(model->setData(model->index(0,1),"saved-by-page-down")); QTest::keyClick(view,Qt::Key_PageDown);
    const int destination=view->currentIndex().row(); assert(destination>1 && view->currentIndex().column()==1 && !model->isDirty());
    assert(sql.exec("SELECT value FROM command_page_navigation WHERE id=1") && sql.next() && sql.value(0).toString()=="saved-by-page-down"); sql.finish();
    const int destinationId=model->index(destination,0).data().toInt(); const auto original=model->index(destination,1).data().toString();
    assert(model->setData(model->index(destination,1),"saved-by-page-down")); QTest::keyClick(view,Qt::Key_PageUp);
    assert(view->currentIndex().row()==destination && model->isDirty() && model->lastError().nativeErrorCode()=="3146");
    sql.prepare("SELECT value FROM command_page_navigation WHERE id=?"); sql.addBindValue(destinationId);
    assert(sql.exec() && sql.next() && sql.value(0).toString()==original); sql.finish();
    QTest::keyClick(view,Qt::Key_Escape); QTest::keyClick(view,Qt::Key_PageUp);
    assert(!model->isDirty() && view->currentIndex().row()<destination && view->currentIndex().column()==1);
    view->setCurrentIndex(model->index(0,1)); assert(model->setData(model->index(0,1),"same-page-draft")); QTest::keyClick(view,Qt::Key_PageUp);
    assert(view->currentIndex().row()==0 && model->isDirty());
    assert(sql.exec("SELECT value FROM command_page_navigation WHERE id=1") && sql.next() && sql.value(0).toString()=="saved-by-page-down"); sql.finish();
    QTest::keyClick(view,Qt::Key_Escape); assert(!model->isDirty());
    assert(model->canFetchMore() && model->setData(model->index(0,1),"unrelated-page-draft"));
    const int loadedBoundary=model->rowCount();view->setCurrentIndex(model->index(loadedBoundary-2,1));
    QTest::keyClick(view,Qt::Key_PageDown);
    assert(view->currentIndex().row()>=loadedBoundary && model->rowCount()>loadedBoundary && model->hasPendingRecord(0));
    assert(model->index(0,1).data(Qt::EditRole).toString()=="unrelated-page-draft");
    assert(sql.exec("SELECT value FROM command_page_navigation WHERE id=1") && sql.next() && sql.value(0).toString()=="saved-by-page-down");sql.finish();
    assert(model->undoPendingRecord(0) && !model->isDirty());
    assert(window.closeTableDocument(0,"command_page_navigation",2).value("error").toInt()==0); dispose();
}
void exerciseTableSave(MainWindow& window,QSqlDatabase db) {
    auto* explorer=window.findChild<QTreeWidget*>("database-explorer"); assert(explorer); QTreeWidgetItem* selected=nullptr;
    for(QTreeWidgetItemIterator item(explorer);*item;++item) if((*item)->data(0,Qt::UserRole).toString()=="table" && (*item)->text(0)=="shortcut_records") { selected=*item; break; }
    assert(selected && QMetaObject::invokeMethod(explorer,"itemDoubleClicked",Qt::DirectConnection,Q_ARG(QTreeWidgetItem*,selected),Q_ARG(int,0)));
    linaccess::AccessTableView* table=nullptr;
    for(auto* candidate:window.findChildren<QTableView*>()) if(auto* typed=dynamic_cast<linaccess::AccessTableView*>(candidate)) table=typed;
    assert(table && table->model()->rowCount()>0); const auto id=table->model()->index(0,0).data().toInt();
    auto* documentTabs=window.findChild<QTabWidget*>(); assert(documentTabs && documentTabs->count()==1);
    const QPointer<QWidget> firstPage=documentTabs->currentWidget();
    auto* initialModel=qobject_cast<linaccess::AccessTableModel*>(table->model()); assert(initialModel && initialModel->setData(initialModel->index(0,1),"preserved draft"));
    assert(QMetaObject::invokeMethod(explorer,"itemDoubleClicked",Qt::DirectConnection,Q_ARG(QTreeWidgetItem*,selected),Q_ARG(int,0)));
    assert(documentTabs->count()==1 && documentTabs->currentWidget()==firstPage && table->model()==initialModel && initialModel->index(0,1).data().toString()=="preserved draft");
    QSqlQuery unchanged(db); assert(unchanged.exec("SELECT value FROM shortcut_records WHERE id=1") && unchanged.next() && unchanged.value(0).toString()=="before"); unchanged.finish(); initialModel->revertAll();
    QTreeWidgetItem* auditItem=nullptr;
    for(QTreeWidgetItemIterator item(explorer);*item;++item) if((*item)->data(0,Qt::UserRole).toString()=="table" && (*item)->text(0)=="sql_editor_audit") { auditItem=*item; break; }
    assert(auditItem && QMetaObject::invokeMethod(explorer,"itemDoubleClicked",Qt::DirectConnection,Q_ARG(QTreeWidgetItem*,auditItem),Q_ARG(int,0)));
    const QPointer<QWidget> secondPage=documentTabs->currentWidget(); assert(secondPage && secondPage!=firstPage && documentTabs->count()==2);
    linaccess::AccessTableView* auditView=nullptr;
    for(auto* candidate:secondPage->findChildren<QTableView*>()) if(auto* typed=dynamic_cast<linaccess::AccessTableView*>(candidate)) auditView=typed;
    assert(auditView); QApplication::setActiveWindow(&window); auditView->setFocus(); QApplication::processEvents();
    auto* documentsMenu=window.findChild<QMenu*>("window-menu"); assert(documentsMenu && QMetaObject::invokeMethod(documentsMenu,"aboutToShow",Qt::DirectConnection));
    QAction* firstEntry=nullptr; QAction* secondEntry=nullptr;
    for(auto* item:documentsMenu->actions()) {
        if(item->property("la_tab_title").toString()=="shortcut_records") firstEntry=item;
        if(item->property("la_tab_title").toString()=="sql_editor_audit") secondEntry=item;
    }
    assert(firstEntry && secondEntry && secondEntry->isChecked() && !firstEntry->isChecked());
    firstEntry->trigger(); QApplication::processEvents(); assert(documentTabs->currentWidget()==firstPage && table->hasFocus());
    QTest::keyClick(table,Qt::Key_F6,Qt::ControlModifier); QApplication::processEvents(); assert(documentTabs->currentWidget()==secondPage && auditView->hasFocus());
    QTest::keyClick(auditView,Qt::Key_F6,Qt::ControlModifier|Qt::ShiftModifier); QApplication::processEvents(); assert(documentTabs->currentWidget()==firstPage && table->hasFocus());
    QTest::keyClick(table,Qt::Key_F6,Qt::ControlModifier|Qt::ShiftModifier); QApplication::processEvents(); assert(explorer->hasFocus());
    QTest::keyClick(explorer,Qt::Key_F6,Qt::ControlModifier); QApplication::processEvents(); assert(documentTabs->currentWidget()==firstPage && table->hasFocus());
    secondEntry->trigger(); QApplication::processEvents(); assert(documentTabs->currentWidget()==secondPage && auditView->hasFocus());
    auditView->setCurrentIndex(auditView->model()->index(0,0)); auditView->edit(auditView->currentIndex()); QApplication::processEvents();
    auto* invalidDocumentEdit=qobject_cast<QLineEdit*>(QApplication::focusWidget()); assert(invalidDocumentEdit); invalidDocumentEdit->setText("invalid number");
    QTest::keyClick(invalidDocumentEdit,Qt::Key_F6,Qt::ControlModifier); QApplication::processEvents();
    assert(documentTabs->currentWidget()==secondPage && invalidDocumentEdit->hasFocus() && invalidDocumentEdit->text()=="invalid number");
    QTest::mouseClick(documentTabs->tabBar(),Qt::LeftButton,Qt::NoModifier,documentTabs->tabBar()->tabRect(0).center()); QApplication::processEvents();
    assert(documentTabs->currentWidget()==secondPage && invalidDocumentEdit->hasFocus());
    firstEntry->trigger(); QApplication::processEvents(); assert(documentTabs->currentWidget()==secondPage && invalidDocumentEdit->hasFocus());
    QApplication::clipboard()->setText("invalid-editor-sentinel");
    invalidDocumentEdit->deselect();
    assert(window.dispatchTableCommand(190).value("error").toInt()==2046 && QApplication::clipboard()->text()=="invalid-editor-sentinel");
    invalidDocumentEdit->selectAll();
    assert(window.dispatchTableCommand(190).value("error").toInt()==0 && QApplication::clipboard()->text()=="invalid number");
    QApplication::clipboard()->setText("invalid-editor-sentinel");
    assert(window.dispatchTableCommand(50).value("error").toInt()==13);
    assert(QApplication::clipboard()->text()=="invalid-editor-sentinel" && invalidDocumentEdit->text()=="invalid number");
    const QPointer<QLineEdit> hiddenEditor=invalidDocumentEdit;
    documentTabs->setCurrentWidget(firstPage); QApplication::processEvents();
    assert(hiddenEditor && auditView->hasPendingEditor() && hiddenEditor->text()=="invalid number");
    const auto hiddenClose=window.closeTableDocument(0,"sql_editor_audit",2);
    assert(hiddenClose.value("error").toInt()==13 && documentTabs->count()==2 && auditView->hasPendingEditor());
    documentTabs->setCurrentWidget(secondPage); QApplication::setActiveWindow(&window); hiddenEditor->setFocus(); QApplication::processEvents();
    QTest::keyClick(invalidDocumentEdit,Qt::Key_Escape); QApplication::processEvents();
    const auto mixedId=artifact(db,"form","tab_cycle_form","Begin Form\nBegin Section\nBegin TextBox\nName =\"focus\"\nEnd\nEnd\nEnd\n");
    artifact(db,"vba","Form_tab_cycle_form",R"VBA(Sub SelectOpenTable()
DoCmd.SelectObject acTable,"SHORTCUT_RECORDS",False
Me.Tag="table-selected"
End Sub
Sub OpenEditableQuery()
DoCmd.OpenQuery "command_edit_query"
Me.Tag="query-edit-opened"
End Sub
Sub EditableQueryAsReadonly()
DoCmd.OpenQuery "command_edit_query",,acReadOnly
End Sub
Sub CloseEditableQuery()
DoCmd.Close acQuery,"command_edit_query",acSaveNo
End Sub
Sub OpenReadQuery()
DoCmd.OpenQuery QueryName:="command_query_doc",DataMode:=acReadOnly
Me.Tag="query-opened"
End Sub
Sub QueryLastRecord()
DoCmd.GoToRecord , , acLast
Me.Tag="query-last"
End Sub
Sub QueryNamedRecord()
DoCmd.GoToRecord ObjectType:=acDataQuery,ObjectName:="COMMAND_QUERY_DOC",Record:=acGoTo,Offset:=2
Me.Tag="query-named"
End Sub
Sub QueryAbsentRecord()
DoCmd.GoToRecord acDataQuery,"absent_query",acFirst
End Sub
Sub QueryCopyRecord()
DoCmd.RunCommand acCmdSelectRecord
DoCmd.RunCommand acCmdCopy
End Sub
Sub QuerySelectAll()
DoCmd.RunCommand acCmdSelectAllRecords
End Sub
Sub QueryCopyByKeys()
DoCmd.SendKeys "^c",True
Me.Tag="query-keys"
End Sub
Sub QueryZoom()
DoCmd.RunCommand acCmdZoomBox
Me.Tag="query-zoomed"
End Sub
Sub QueryFindNumber()
DoCmd.FindRecord 1.25
Me.Tag="query-found"
End Sub
Sub QueryFindText()
DoCmd.FindRecord "needle",acStart
Me.Tag="query-text-found"
End Sub
Sub QueryFindCurrency()
DoCmd.FindRecord CCur("1.2346")
End Sub
Sub QueryFirstCommand()
DoCmd.RunCommand acCmdRecordsGoToFirst
End Sub
Sub QueryNextRecord()
DoCmd.GoToRecord
End Sub
Sub QueryNewRecord()
DoCmd.GoToRecord , , acNewRec
End Sub
Sub SelectReadQuery()
DoCmd.SelectObject acQuery,"COMMAND_QUERY_DOC",False
Me.Tag="query-selected"
End Sub
Sub SelectParameterQuery()
DoCmd.SelectObject acQuery,"command_parameter_doc",False
End Sub
Sub SelectAbsentQuery()
DoCmd.SelectObject acQuery,"absent_query",False
Me.Tag="unreachable-query"
End Sub
Sub OpenParameterQuery()
DoCmd.OpenQuery "command_parameter_doc",,acReadOnly
Me.Tag="parameter-opened"
End Sub
Sub OpenActionQuery()
DoCmd.OpenQuery "command_action_doc",,acReadOnly
Me.Tag="action-opened"
End Sub
Sub UnsupportedQueryEdit()
DoCmd.OpenQuery "command_query_doc"
Me.Tag="edit-opened"
End Sub
Sub MissingQuery()
DoCmd.OpenQuery "absent_query",,acReadOnly
End Sub
Sub NullQuery()
DoCmd.OpenQuery Null,,acReadOnly
End Sub
Sub CloseReadQuery()
DoCmd.Close acQuery,"command_query_doc",acSaveNo
Me.Tag="query-closed"
End Sub
Sub CloseActiveQuery()
DoCmd.Close
Me.Tag="active-query-closed"
End Sub
Sub CloseParameterQuery()
DoCmd.Close acQuery,"command_parameter_doc"
End Sub
Sub OpenReadonlyTable()
DoCmd.OpenTable TableName:="command_readonly",DataMode:=acReadOnly
Me.Tag="readonly-opened"
End Sub
Sub OpenEditableTable()
DoCmd.OpenTable "command_edit"
Me.Tag="edit-opened"
End Sub
Sub FindTableByKeys()
SendKeys "^f^ainitial{ENTER}",True
End Sub
Sub ZoomTableByKeys()
SendKeys "+{F2}{ESC}",True
End Sub
Sub CloseTableFindByKeys()
DoCmd.SendKeys "{ESC}",True
End Sub
Sub SendTableKeys()
SendKeys "{F2}^akey-typed{TAB}",True
Me.Tag="table-keys"
End Sub
Sub SendTableKeysDoCmd()
DoCmd.SendKeys Keys:="{F2}^amethod-keys{TAB}",Wait:=True
Me.Tag="docmd-table-keys"
End Sub
Sub QueueTableKeys()
DoCmd.SendKeys Keys:="{F2}^aqueued-keys{TAB}"
Me.Tag="queued-table-keys"
End Sub
Sub RejectTableKeySequence()
DoCmd.SendKeys "^a{UNSUPPORTED_KEY}",True
Me.Tag="must-not-run"
End Sub
Sub RejectNullTableKeys()
DoCmd.SendKeys Null,True
Me.Tag="must-not-run"
End Sub
Sub SaveActiveTable()
DoCmd.RunCommand acCmdSaveRecord
Me.Tag="table-saved"
End Sub
Sub SaveActiveTableViaApplication()
Application.RunCommand Command:=acCmdSaveRecord
Me.Tag="application-table-saved"
End Sub
Sub OpenTypedFindTable()
DoCmd.OpenTable "command_typed_find",DataMode:=acReadOnly
End Sub
Sub OpenTypedPasteTable()
DoCmd.OpenTable "command_typed_find",DataMode:=acEdit
End Sub
Sub CloseTypedFindTable()
DoCmd.Close acTable,"command_typed_find"
End Sub
Sub FindTypedNumber()
DoCmd.FindRecord 1.2345678901234567
End Sub
Sub FindTypedAdjacent()
DoCmd.FindRecord 1.2345678901234565
End Sub
Sub FindTypedNumberAbsent()
DoCmd.FindRecord 1.2345678901234563
End Sub
Sub FindTypedMoney()
DoCmd.FindRecord CCur("0.1001")
End Sub
Sub FindTypedMoneySmall()
DoCmd.FindRecord CCur("-0.0001")
End Sub
Sub FindTypedStamp()
DoCmd.FindRecord #2020-02-29 12:34:56#
End Sub
Sub FindTypedNegativeStamp()
DoCmd.FindRecord CDate(-0.25)
End Sub
Sub FindTypedFalse()
DoCmd.FindRecord False
End Sub
Sub FindTypedTrue()
DoCmd.FindRecord True
End Sub
Sub FindTypedPartial()
DoCmd.FindRecord 42,acAnywhere
End Sub
Sub FindTypedSubsecond()
DoCmd.FindRecord CDate(0.250001)
End Sub
Sub FindRecordDefault()
DoCmd.FindRecord FindWhat:="ROW-250",MatchCase:=False
Me.Tag="findrecord-default"
End Sub
Sub FindRecordNext()
DoCmd.FindRecord "row-2",acStart,,,,,False
End Sub
Sub FindRecordEmptyFirst()
DoCmd.FindRecord "row-2",acStart,,,,,Empty
End Sub
Sub FindRecordEmptyMatch()
DoCmd.FindRecord "ow-25",Empty
End Sub
Sub FindRecordNoMatch()
DoCmd.FindRecord "not-present"
Me.Tag="findrecord-nohit"
End Sub
Sub FindRecordReset()
DoCmd.FindRecord "row-280"
End Sub
Sub FindRecordAllFields()
DoCmd.FindRecord "row-250",OnlyCurrentField:=acAll
Me.Tag="findrecord-all-raw"
End Sub
Sub FindRecordAllNumber()
DoCmd.FindRecord 42,Match:=1,OnlyCurrentField:=acAll
Me.Tag="findrecord-all-number"
End Sub
Sub FindRecordFormatted()
DoCmd.FindRecord "row-250",SearchAsFormatted:=True
Me.Tag="findrecord-formatted"
End Sub
Sub FindRecordAllFormatted()
DoCmd.FindRecord "row-250",SearchAsFormatted:=True,OnlyCurrentField:=acAll
Me.Tag="findrecord-all-formatted"
End Sub
Sub FindRecordUp()
DoCmd.FindRecord "row-249",Search:=acUp,FindFirst:=False
Me.Tag="findrecord-up"
End Sub
Sub FindRecordUpNoWrap()
DoCmd.FindRecord "row-280",Search:=acUp,FindFirst:=False
End Sub
Sub FindRecordDown()
DoCmd.FindRecord "row-280",Search:=acDown,FindFirst:=False
End Sub
Sub FindRecordDownNoWrap()
DoCmd.FindRecord "row-249",Search:=acDown,FindFirst:=False
End Sub
Sub FindRecordInvalidDirection()
DoCmd.FindRecord "row-250",Search:=7
Me.Tag="must-not-run"
End Sub
Sub FindRecordNull()
DoCmd.FindRecord Null
Me.Tag="must-not-run"
End Sub
Sub FindRecordNumber()
DoCmd.FindRecord 42
Me.Tag="must-not-run"
End Sub
Sub FindRecordWildcard()
DoCmd.FindRecord "row-2[45]#",1,False,2,False,-1,True
Me.Tag="wildcard-found"
End Sub
Sub FindTableText()
DoCmd.RunCommand acCmdFind
End Sub
Sub RepeatTableFind()
Application.RunCommand Command:=acCmdFindNext
End Sub
Sub SortTableAscending()
DoCmd.RunCommand acCmdSortAscending
End Sub
Sub SortTableDescending()
Application.RunCommand Command:=acCmdSortDescending
End Sub
Sub OpenNavigationTable()
DoCmd.OpenTable "command_navigation"
End Sub
Sub FirstNamedTableRecord()
DoCmd.GoToRecord acTable,"command_navigation",acFirst
End Sub
Sub NamedTableRecord300()
DoCmd.GoToRecord acTable,"command_navigation",acGoTo,300
End Sub
Sub LastTableRecord()
Application.RunCommand Command:=acCmdRecordsGoToLast
End Sub
Sub PreviousTableRecord()
DoCmd.RunCommand acCmdRecordsGoToPrevious
End Sub
Sub NextTableRecord()
DoCmd.GoToRecord
End Sub
Sub CloseNavigationTable()
DoCmd.Close acTable,"command_navigation"
End Sub
Sub ZoomTableCell()
DoCmd.RunCommand acCmdZoomBox
End Sub
Sub SelectTableRecord()
DoCmd.RunCommand acCmdSelectRecord
End Sub
Sub SelectAllTableRecords()
Application.RunCommand Command:=acCmdSelectAllRecords
End Sub
Sub CopyTableSelection()
Application.RunCommand Command:=acCmdCopy
End Sub
Sub CutTableSelection()
DoCmd.RunCommand acCmdCut
End Sub
Sub UndoTableText()
DoCmd.RunCommand acCmdUndo
End Sub
Sub RedoTableText()
Application.RunCommand acCmdRedo
End Sub
Sub PasteTableSelection()
DoCmd.RunCommand acCmdPaste
End Sub
Sub AppendTableSelection()
DoCmd.RunCommand acCmdPasteAppend
End Sub
Sub RequeryActiveTable()
DoCmd.Requery
End Sub
Sub OpenRecordEditTable()
DoCmd.OpenTable "command_record_edits"
End Sub
Sub AddTableRecord()
DoCmd.RunCommand acCmdRecordsGoToNew
End Sub
Sub AddNamedTableRecord()
DoCmd.GoToRecord ObjectType:=acTable,ObjectName:="command_record_edits",Record:=acNewRec
End Sub
Sub AddActiveTableRecord()
DoCmd.GoToRecord , , acNewRec
End Sub
Sub AddNavigationTableRecord()
DoCmd.GoToRecord acTable,"command_navigation",acNewRec
End Sub
Sub DeleteTableRecord()
DoCmd.RunCommand acCmdDeleteRecord
End Sub
Sub CloseRecordEditTable()
DoCmd.Close acTable,"command_record_edits"
End Sub
Sub CloseEditableTable()
DoCmd.Close acTable,"command_edit",acSaveNo
Me.Tag="table-closed"
End Sub
Sub CloseActiveTable()
DoCmd.Close
Me.Tag="active-table-closed"
End Sub
Sub RejectAppendTable()
DoCmd.OpenTable "command_edit",,acAdd
Me.Tag="must-not-run"
End Sub
Sub RejectEmptyMode()
DoCmd.OpenTable TableName:="command_edit",DataMode:=Empty
Me.Tag="must-not-run"
End Sub
)VBA");
    assert(unchanged.exec("CREATE TABLE command_readonly(id INTEGER PRIMARY KEY AUTOINCREMENT,value REAL,flag BOOLEAN)"));
    assert(unchanged.exec("INSERT INTO command_readonly VALUES(1,1.25,-1),(2,NULL,NULL)"));
    assert(unchanged.exec("CREATE TABLE command_edit(id INTEGER PRIMARY KEY AUTOINCREMENT,value TEXT CHECK(value!='blocked'))"));
    assert(unchanged.exec("INSERT INTO command_edit VALUES(1,'initial')"));
    assert(unchanged.exec(R"SQL(INSERT INTO _la_objects(kind,name,definition) VALUES('query','command_query_doc','{"sql":"SELECT id,value,flag FROM command_readonly ORDER BY id"}'))SQL"));
    assert(unchanged.exec(R"SQL(INSERT INTO _la_objects(kind,name,definition) VALUES('query','command_edit_query','{"sql":"SELECT * FROM command_edit"}'))SQL"));
    artifact(db,"query","command_parameter_doc","PARAMETERS p Currency; SELECT p AS amount");
    artifact(db,"query","command_action_doc","DELETE FROM command_readonly");
    const int queryCallerId=artifact(db,"form","query_lifetime_caller","Begin Form\nEnd\n");
    artifact(db,"vba","Form_query_lifetime_caller","Sub OpenAndClose()\nDoCmd.OpenQuery \"command_query_doc\",,acReadOnly\nDoCmd.Close acForm,\"query_lifetime_caller\"\nEnd Sub\nSub OpenEditableAndClose()\nDoCmd.OpenQuery \"command_edit_query\"\nDoCmd.Close acForm,\"query_lifetime_caller\"\nEnd Sub\n");
    assert(unchanged.exec("CREATE TABLE command_typed_find(id INTEGER PRIMARY KEY,value REAL,money CURRENCY_REAL,stamp DATETIME,flag BOOLEAN,payload BLOB)"));
    assert(unchanged.exec("INSERT INTO command_typed_find VALUES(1,1.2345678901234567,0.1001,'2020-02-29 12:34:56',-1,x'0102'),(2,1.2345678901234565,0.1,'1899-12-30 06:00:00',NULL,x'0102'),(3,42,-0.0001,'2020-02-29 12:34:57',0,x'0102'),(4,NULL,NULL,NULL,0,x'0102')"));
    assert(unchanged.exec("CREATE TABLE command_record_edits(id INTEGER PRIMARY KEY,value TEXT)"));
    assert(unchanged.exec("INSERT INTO command_record_edits VALUES(1,'kept')"));
    assert(unchanged.exec("CREATE TABLE command_navigation(id INTEGER PRIMARY KEY,value TEXT CHECK(value!='blocked'),payload BLOB)"));
    assert(unchanged.exec("WITH RECURSIVE n(x) AS (VALUES(1) UNION ALL SELECT x+1 FROM n WHERE x<300) INSERT INTO command_navigation SELECT x,'row-'||x,x'0102' FROM n"));
    action(window,"Aktualisieren")->trigger(); openArtifact(window,mixedId); QPointer<AccessFormPreview> mixed=document("tab_cycle_form"); assert(mixed);
    auto* mixedEditor=mixed->findChild<QLineEdit*>("access-control-focus"); assert(mixedEditor); QApplication::setActiveWindow(mixed); mixedEditor->setFocus(); QApplication::processEvents();
    QTest::keyClick(mixedEditor,Qt::Key_F6,Qt::ControlModifier); QApplication::processEvents(); assert(explorer->hasFocus());
    QTest::keyClick(explorer,Qt::Key_F6,Qt::ControlModifier|Qt::ShiftModifier); QApplication::processEvents(); assert(activePreviewDocument()==mixed);
    std::vector<linaccess::VbaValue> selectArguments;
    assert(mixed->executeProcedure("SelectOpenTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    QApplication::processEvents(); assert(documentTabs->currentWidget()==firstPage && table->hasFocus() && !activePreviewDocument() && mixed->isVisible());
    assert(makePreviewFormObject(*mixed)->member("Tag",{}).asText()=="table-selected");
    const auto nativeTable=[&](QWidget* page) {
        linaccess::AccessTableView* result=nullptr;
        for(auto* candidate:page->findChildren<QTableView*>()) if(auto* typed=dynamic_cast<linaccess::AccessTableView*>(candidate)) result=typed;
        assert(result); return result;
    };
    const int beforeQueries=documentTabs->count();
    const auto callerBeforeQueries=mixedEditor->text();
    assert(mixed->executeProcedure("OpenEditableQuery",selectArguments).status==linaccess::VbaExecutionStatus::Completed && documentTabs->count()==beforeQueries+1);
    QPointer<QWidget> editableQueryPage=documentTabs->currentWidget();
    auto* editableQueryView=dynamic_cast<linaccess::AccessTableView*>(editableQueryPage->findChild<QTableView*>("native-editable-query-view")); assert(editableQueryView);
    auto* editableQueryModel=qobject_cast<linaccess::AccessTableModel*>(editableQueryView->model()); assert(editableQueryModel && !editableQueryModel->isReadOnly());
    const int queryValueColumn=editableQueryModel->fieldIndex("value"); assert(queryValueColumn>=0 && editableQueryView->currentIndex().isValid());
    auto editableDescriptor=makePreviewApplicationObject(*mixed)->member("CurrentData",{}).object->member("AllQueries",{}).object->member("Item",{linaccess::VbaValue::string("command_edit_query")}).object;
    auto sourceTableDescriptor=makePreviewApplicationObject(*mixed)->member("CurrentData",{}).object->member("AllTables",{}).object->member("Item",{linaccess::VbaValue::string("command_edit")}).object;
    assert(editableDescriptor->member("IsLoaded",{}).boolean && !sourceTableDescriptor->member("IsLoaded",{}).boolean && window.activateOpenTable("command_edit")==3251);
    assert(mixed->executeProcedure("EditableQueryAsReadonly",selectArguments).errorNumber==3251 && documentTabs->currentWidget()==editableQueryPage);
    assert(window.openTableDocument("command_edit",0,1)==3251);
    assert(editableQueryModel->setData(editableQueryModel->index(0,queryValueColumn),"query-updated"));
    assert(unchanged.exec("SELECT value FROM command_edit WHERE id=1") && unchanged.next() && unchanged.value(0).toString()=="initial"); unchanged.finish();
    QSqlQuery sourceShadow(editableQueryModel->database());
    assert(sourceShadow.exec("CREATE TEMP TABLE command_edit(id INTEGER PRIMARY KEY,value TEXT)"));
    assert(mixed->executeProcedure("SaveActiveTable",selectArguments).errorNumber==3251 && editableQueryModel->isDirty());
    assert(mixed->executeProcedure("RequeryActiveTable",selectArguments).errorNumber==3251 && editableQueryModel->isDirty());
    assert(sourceShadow.exec("DROP TABLE temp.command_edit"));
    assert(mixed->executeProcedure("SaveActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed && !editableQueryModel->isDirty());
    assert(unchanged.exec("SELECT value FROM command_edit WHERE id=1") && unchanged.next() && unchanged.value(0).toString()=="query-updated"); unchanged.finish();
    assert(unchanged.exec("UPDATE command_edit SET value='query-refreshed' WHERE id=1"));
    assert(mixed->executeProcedure("RequeryActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed && editableQueryModel->index(0,queryValueColumn).data().toString()=="query-refreshed");
    assert(unchanged.exec(R"SQL(UPDATE _la_objects SET definition='{"sql":"SELECT * FROM command_edit WHERE id=1"}' WHERE kind='query' AND name='command_edit_query')SQL"));
    assert(mixed->executeProcedure("RequeryActiveTable",selectArguments).errorNumber==3251 && documentTabs->currentWidget()==editableQueryPage);
    assert(unchanged.exec(R"SQL(UPDATE _la_objects SET definition='{"sql":"SELECT * FROM command_edit"}' WHERE kind='query' AND name='command_edit_query')SQL"));
    assert(editableQueryModel->setData(editableQueryModel->index(0,queryValueColumn),"blocked"));
    assert(mixed->executeProcedure("CloseEditableQuery",selectArguments).status==linaccess::VbaExecutionStatus::Error && editableDescriptor->member("IsLoaded",{}).boolean && editableQueryModel->isDirty());
    assert(makePreviewApplicationObject(*mixed)->member("SysCmd",{linaccess::VbaValue::integer(10),linaccess::VbaValue::integer(1),linaccess::VbaValue::string("command_edit_query")}).asNumber()==1);
    assert(unchanged.exec("SELECT value FROM command_edit WHERE id=1") && unchanged.next() && unchanged.value(0).toString()=="query-refreshed"); unchanged.finish();
    editableQueryModel->revertAll(); assert(editableQueryModel->setData(editableQueryModel->index(0,queryValueColumn),"query-closed"));
    assert(mixed->executeProcedure("CloseEditableQuery",selectArguments).status==linaccess::VbaExecutionStatus::Completed && !editableDescriptor->member("IsLoaded",{}).boolean);
    QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete); assert(!editableQueryPage && mixed->isVisible() && mixedEditor->text()==callerBeforeQueries);
    assert(unchanged.exec("SELECT value FROM command_edit WHERE id=1") && unchanged.next() && unchanged.value(0).toString()=="query-closed"); unchanged.finish();
    assert(unchanged.exec("INSERT INTO command_edit VALUES(2,'filtered-out')"));
    assert(unchanged.exec(R"SQL(INSERT INTO _la_objects(kind,name,definition) VALUES('query','command_filtered_query','{"sql":"SELECT * FROM command_edit WHERE value <> ''filtered-out''"}'))SQL"));
    assert(window.openQueryDocument("command_filtered_query",0,1).value("error").toInt()==0);
    auto* filteredView=documentTabs->currentWidget()->findChild<QTableView*>("native-editable-query-view"); assert(filteredView);
    auto* filteredModel=qobject_cast<linaccess::AccessTableModel*>(filteredView->model()); assert(filteredModel && filteredModel->rowCount()==1 && filteredModel->index(0,0).data().toInt()==1);
    assert(filteredModel->setData(filteredModel->index(0,filteredModel->fieldIndex("value")),"filtered-out"));
    assert(mixed->executeProcedure("SaveActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed && filteredModel->rowCount()==0 && !filteredModel->isDirty());
    assert(unchanged.exec("SELECT value FROM command_edit WHERE id=1") && unchanged.next() && unchanged.value(0).toString()=="filtered-out"); unchanged.finish();
    assert(window.closeQueryDocument(1,"command_filtered_query",0).value("error").toInt()==0);
    QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete);

    assert(unchanged.exec("CREATE TABLE command_alias_sort_rows(id INTEGER PRIMARY KEY,value TEXT,active INTEGER,priority INTEGER)"));assert(unchanged.exec("INSERT INTO command_alias_sort_rows VALUES(1,'alpha',1,1),(2,'zulu',1,2),(3,'excluded',0,9),(4,'beta',1,2)"));
    unchanged.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('query','command_alias_sort_query',?)");unchanged.addBindValue(QString::fromUtf8(QJsonDocument(QJsonObject{{"sql","SELECT sourceRow.* FROM command_alias_sort_rows AS sourceRow WHERE sourceRow.active=1 ORDER BY sourceRow.priority DESC,sourceRow.value ASC"}}).toJson(QJsonDocument::Compact)));assert(unchanged.exec());unchanged.finish();
    assert(window.openQueryDocument("command_alias_sort_query",0,1).value("error").toInt()==0);auto* aliasView=documentTabs->currentWidget()->findChild<QTableView*>("native-editable-query-view");assert(aliasView);auto* aliasModel=qobject_cast<linaccess::AccessTableModel*>(aliasView->model());assert(aliasModel && !aliasModel->isReadOnly() && aliasModel->rowCount()==3 && aliasModel->record(0).value("id").toInt()==4 && aliasModel->record(1).value("id").toInt()==2 && aliasView->horizontalHeader()->sortIndicatorSection()==3 && aliasView->horizontalHeader()->sortIndicatorOrder()==Qt::DescendingOrder);
    aliasView->setCurrentIndex(aliasModel->index(1,1));assert(aliasModel->setData(aliasModel->index(1,1),"aardvark"));assert(mixed->executeProcedure("SaveActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed && !aliasModel->isDirty());
    assert(aliasModel->record(0).value("id").toInt()==2 && aliasModel->record(1).value("id").toInt()==4 && aliasModel->record(aliasView->currentIndex().row()).value("id").toInt()==2);assert(unchanged.exec("SELECT value FROM command_alias_sort_rows WHERE id=2") && unchanged.next() && unchanged.value(0).toString()=="aardvark");unchanged.finish();
    assert(aliasModel->setData(aliasModel->index(aliasView->currentIndex().row(),2),0));assert(mixed->executeProcedure("SaveActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed && aliasModel->rowCount()==2 && aliasModel->record(0).value("id").toInt()==4 && !aliasModel->isDirty());
    aliasView->sortByColumn(1,Qt::AscendingOrder);assert(aliasModel->record(0).value("id").toInt()==1);assert(mixed->executeProcedure("RequeryActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed && aliasModel->rowCount()==2 && aliasModel->record(0).value("id").toInt()==1);assert(unchanged.exec("SELECT active FROM command_alias_sort_rows WHERE id=2") && unchanged.next() && unchanged.value(0).toInt()==0);unchanged.finish();assert(window.closeQueryDocument(1,"command_alias_sort_query",0).value("error").toInt()==0);QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete);
    assert(unchanged.exec("CREATE TABLE command_projection_rows(id INTEGER PRIMARY KEY,value TEXT,hidden TEXT,note TEXT,priority INTEGER)"));assert(unchanged.exec("INSERT INTO command_projection_rows VALUES(1,'match','keep1','match',2),(2,'alpha','keep2','second',1),(3,'excluded','keep3','third',0)"));
    unchanged.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('query','command_projection_query',?)");unchanged.addBindValue(QString::fromUtf8(QJsonDocument(QJsonObject{{"sql","SELECT p.note AS [Notiz],p.value AS [Bezeichnung] FROM command_projection_rows p WHERE p.priority>=1 ORDER BY Bezeichnung ASC"}}).toJson(QJsonDocument::Compact)));assert(unchanged.exec());unchanged.finish();
    assert(window.openQueryDocument("command_projection_query",0,1).value("error").toInt()==0);auto* projectionView=dynamic_cast<linaccess::AccessTableView*>(documentTabs->currentWidget()->findChild<QTableView*>("native-editable-query-view"));assert(projectionView);auto* projectionModel=qobject_cast<linaccess::AccessTableModel*>(projectionView->model());assert(projectionModel && projectionModel->rowCount()==2 && projectionView->currentIndex().column()==3 && projectionView->horizontalHeader()->logicalIndex(0)==3 && projectionView->horizontalHeader()->logicalIndex(1)==1 && projectionView->isColumnHidden(0) && projectionView->isColumnHidden(2) && projectionView->isColumnHidden(4));assert(projectionModel->headerData(3,Qt::Horizontal).toString()=="Notiz" && projectionModel->headerData(1,Qt::Horizontal).toString()=="Bezeichnung" && projectionModel->record(0).value("id").toInt()==2);
    linaccess::NativeTableFindArguments searchProjection;searchProjection.text="match";searchProjection.column=-1;searchProjection.origin=1;searchProjection.mode=1;assert(projectionView->findText(searchProjection)==1 && projectionView->currentIndex().column()==3);
    projectionView->setCurrentIndex(projectionModel->index(0,1));assert(projectionModel->setData(projectionModel->index(0,1),"updated"));assert(mixed->executeProcedure("SaveActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed && !projectionModel->isDirty());assert(unchanged.exec("SELECT value,hidden,note FROM command_projection_rows WHERE id=2") && unchanged.next() && unchanged.value(0).toString()=="updated" && unchanged.value(1).toString()=="keep2" && unchanged.value(2).toString()=="second");unchanged.finish();
    assert(mixed->executeProcedure("RequeryActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed && projectionModel->headerData(3,Qt::Horizontal).toString()=="Notiz" && projectionView->isColumnHidden(0) && projectionView->horizontalHeader()->logicalIndex(0)==3);
    projectionView->setCurrentIndex(projectionModel->index(0,3));QApplication::clipboard()->setText("one\ttwo");assert(projectionView->pasteSelection() && projectionModel->index(0,3).data().toString()=="one" && projectionModel->index(0,1).data().toString()=="two" && projectionModel->index(0,2).data().toString()=="keep1");assert(projectionModel->undoBlock() && !projectionModel->isDirty() && projectionModel->index(0,3).data().toString()=="match");assert(projectionModel->redoBlock() && projectionModel->index(0,3).data().toString()=="one" && projectionModel->index(0,1).data().toString()=="two");assert(mixed->executeProcedure("SaveActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed);assert(unchanged.exec("SELECT note,value,hidden FROM command_projection_rows WHERE id=1") && unchanged.next() && unchanged.value(0).toString()=="one" && unchanged.value(1).toString()=="two" && unchanged.value(2).toString()=="keep1");unchanged.finish();
    projectionView->selectionModel()->select(QItemSelection(projectionModel->index(0,0),projectionModel->index(0,4)),QItemSelectionModel::ClearAndSelect);assert(projectionView->copySelection() && QApplication::clipboard()->text()=="one\ttwo");const auto copiedProjection=QJsonDocument::fromJson(QApplication::clipboard()->mimeData()->data(linaccess::nativeGridMime)).object();assert(copiedProjection.value("fields").toArray()==QJsonArray({"note","value"}));assert(projectionView->canCutSelection() && projectionView->cutSelection() && projectionModel->index(0,3).data(Qt::EditRole).isNull() && projectionModel->index(0,1).data(Qt::EditRole).isNull() && projectionModel->index(0,2).data().toString()=="keep1");assert(projectionModel->undoBlock() && !projectionModel->isDirty() && projectionModel->index(0,3).data().toString()=="one" && projectionModel->index(0,1).data().toString()=="two");assert(window.closeQueryDocument(1,"command_projection_query",0).value("error").toInt()==0);QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete);
    assert(unchanged.exec("DELETE FROM command_edit WHERE id=2"));
    assert(unchanged.exec("UPDATE command_edit SET value='initial' WHERE id=1"));
    assert(mixed->executeProcedure("OpenReadQuery",selectArguments).status==linaccess::VbaExecutionStatus::Completed && documentTabs->count()==beforeQueries+1);
    QPointer<QWidget> queryPage=documentTabs->currentWidget();
    auto* queryView=queryPage->findChild<QTableView*>("native-query-view"); assert(queryView && dynamic_cast<linaccess::AccessQueryModel*>(queryView->model()));
    assert(queryView->model()->rowCount()==2 && queryView->model()->index(0,1).data().toDouble()==1.25 && !queryView->model()->index(0,1).flags().testFlag(Qt::ItemIsEditable));
    assert(mixedEditor->text()==callerBeforeQueries && makePreviewFormObject(*mixed)->member("Tag",{}).asText()=="query-opened");
    queryView->setCurrentIndex(queryView->model()->index(0,1));
    assert(mixed->executeProcedure("QueryLastRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed && queryView->currentIndex().row()==1 && queryView->currentIndex().column()==1);
    assert(mixed->executeProcedure("QueryNextRecord",selectArguments).errorNumber==2105 && queryView->currentIndex().row()==1);
    assert(mixed->executeProcedure("QueryFirstCommand",selectArguments).status==linaccess::VbaExecutionStatus::Completed && queryView->currentIndex().row()==0);
    assert(mixed->executeProcedure("QueryNextRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed && queryView->currentIndex().row()==1);
    assert(mixed->executeProcedure("QueryNewRecord",selectArguments).errorNumber==2448 && queryView->model()->rowCount()==2);
    queryView->setCurrentIndex(queryView->model()->index(0,1));
    QApplication::setActiveWindow(&window); queryView->setFocus(); QApplication::processEvents();
    QApplication::clipboard()->setText("query-copy-sentinel"); QTest::keyClick(queryView,Qt::Key_C,Qt::ControlModifier);
    assert(QApplication::clipboard()->text()=="1.25");
    QApplication::clipboard()->setText("query-copy-sentinel"); QTest::keyClick(queryView,Qt::Key_Insert,Qt::ControlModifier);
    assert(QApplication::clipboard()->text()=="1.25");
    queryView->setColumnHidden(1,true); QApplication::clipboard()->setText("query-copy-sentinel");
    assert(window.dispatchTableCommand(190).value("error").toInt()==3251 && QApplication::clipboard()->text()=="query-copy-sentinel");
    queryView->setColumnHidden(1,false);
    assert(mixed->executeProcedure("QueryCopyByKeys",selectArguments).status==linaccess::VbaExecutionStatus::Completed && QApplication::clipboard()->text()=="1.25");
    assert(makePreviewFormObject(*mixed)->member("Tag",{}).asText()=="query-keys");
    assert(mixed->executeProcedure("QueryCopyRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(queryView->selectionModel()->selectedIndexes().size()==3 && QApplication::clipboard()->text().startsWith("1\t1.25\t"));
    assert(mixed->executeProcedure("QuerySelectAll",selectArguments).status==linaccess::VbaExecutionStatus::Completed && queryView->selectionModel()->selectedIndexes().size()==6);
    queryView->setCurrentIndex(queryView->model()->index(0,1));


    assert(window.navigateTableDocument({},2,1,true).value("error").toInt()==3251);
    queryView->selectionModel()->select(queryView->currentIndex(),QItemSelectionModel::ClearAndSelect);
    auto* queryEditMenu=window.findChild<QMenu*>("native-edit-menu"); assert(queryEditMenu);
    assert(QMetaObject::invokeMethod(queryEditMenu,"aboutToShow",Qt::DirectConnection));
    auto* queryMenuCopy=queryEditMenu->findChild<QAction*>("edit-copy"); auto* queryMenuAll=queryEditMenu->findChild<QAction*>("edit-select-all");
    assert(queryMenuCopy && queryMenuCopy->isEnabled() && queryMenuAll && queryMenuAll->isEnabled());
    assert(!queryEditMenu->findChild<QAction*>("edit-paste")->isEnabled() && !queryEditMenu->findChild<QAction*>("edit-cut")->isEnabled() && !queryEditMenu->findChild<QAction*>("edit-paste-append")->isEnabled());
    QApplication::clipboard()->setText("query-menu-sentinel"); queryMenuCopy->trigger(); assert(QApplication::clipboard()->text()=="1.25");
    queryMenuAll->trigger(); assert(queryView->selectionModel()->selectedIndexes().size()==6);
    queryView->setCurrentIndex(queryView->model()->index(0,1));
    bool queryZoomSeen=false;
    const auto closeQueryZoom=[&] {
        auto* zoom=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(zoom && zoom->objectName()=="native-cell-zoom");
        auto* text=zoom->findChild<QPlainTextEdit*>("native-cell-zoom-text"); assert(text && text->isReadOnly() && text->toPlainText()=="1.25");
        queryZoomSeen=true; zoom->reject();
    };
    QTimer::singleShot(0,&window,closeQueryZoom);
    assert(mixed->executeProcedure("QueryZoom",selectArguments).status==linaccess::VbaExecutionStatus::Completed && queryZoomSeen);
    assert(makePreviewFormObject(*mixed)->member("Tag",{}).asText()=="query-zoomed" && queryView->currentIndex().data().toDouble()==1.25);
    queryZoomSeen=false; QApplication::setActiveWindow(&window); queryView->setFocus(); QApplication::processEvents();
    QTimer::singleShot(0,&window,closeQueryZoom); QTest::keyClick(queryView,Qt::Key_F2,Qt::ShiftModifier); assert(queryZoomSeen && queryView->currentIndex().data().toDouble()==1.25);

    queryView->setCurrentIndex(queryView->model()->index(1,1));
    assert(mixed->executeProcedure("QueryFindNumber",selectArguments).status==linaccess::VbaExecutionStatus::Completed && queryView->currentIndex().row()==0);
    QApplication::setActiveWindow(&window); queryView->setFocus(); QApplication::processEvents();
    QTest::keyClick(queryView,Qt::Key_F,Qt::ControlModifier); QApplication::processEvents();
    QPointer<QDialog> queryFind=queryView->findChild<QDialog*>("native-table-find-dialog"); assert(queryFind && queryFind->isVisible());
    auto* queryFindText=queryFind->findChild<QLineEdit*>("native-table-find-text"); assert(queryFindText);
    queryFindText->setText("invalid-number"); QTest::mouseClick(queryFind->findChild<QPushButton*>("native-table-find-next"),Qt::LeftButton);
    assert(queryView->currentIndex().row()==0 && queryFind->findChild<QLabel*>("native-table-find-result")->text().contains("13"));
    queryFindText->setFocus(); queryFindText->selectAll();
    assert(window.dispatchTableCommand(190).value("error").toInt()==0 && QApplication::clipboard()->text()=="invalid-number");
    QApplication::clipboard()->setText("1.25"); assert(window.dispatchTableCommand(191).value("error").toInt()==0 && queryFindText->text()=="1.25");
    assert(window.dispatchTableCommand(292).value("error").toInt()==0 && queryFindText->text()=="invalid-number");
    assert(window.dispatchTableCommand(199).value("error").toInt()==0 && queryFindText->text()=="1.25");
    QTest::mouseClick(queryFind->findChild<QPushButton*>("native-table-find-next"),Qt::LeftButton);
    assert(queryView->currentIndex().row()==0 && queryFind->findChild<QLabel*>("native-table-find-result")->text().contains("Datensatz 1"));
    queryFind->close(); QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete); assert(!queryFind);
    QApplication::setActiveWindow(&window); queryView->setFocus(); QApplication::processEvents(); QTest::keyClick(queryView,Qt::Key_F4,Qt::ShiftModifier);
    assert(queryView->currentIndex().row()==0);


    auto queryDescriptor=makePreviewApplicationObject(*mixed)->member("CurrentData",{}).object->member("AllQueries",{}).object->member("Item",{linaccess::VbaValue::string("command_query_doc")}).object;
    assert(queryDescriptor->member("IsLoaded",{}).boolean);
    assert(mixed->executeProcedure("OpenReadQuery",selectArguments).status==linaccess::VbaExecutionStatus::Completed && documentTabs->currentWidget()==queryPage && documentTabs->count()==beforeQueries+1);
    assert(unchanged.exec("UPDATE command_readonly SET value=2.5 WHERE id=1"));
    assert(queryView->model()->index(0,1).data().toDouble()==1.25);
    assert(mixed->executeProcedure("RequeryActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed && queryView->model()->index(0,1).data().toDouble()==2.5);
    assert(unchanged.exec("UPDATE command_readonly SET value=1.25 WHERE id=1"));
    QApplication::setActiveWindow(&window); queryView->setFocus(); QApplication::processEvents(); QTest::keyClick(queryView,Qt::Key_F9,Qt::ShiftModifier);
    assert(queryView->model()->index(0,1).data().toDouble()==1.25);
    QPointer<QAbstractItemModel> oldQueryResult=queryView->model();
    assert(unchanged.exec(R"SQL(UPDATE _la_objects SET definition='{"sql":"SELECT unavailable_column FROM command_readonly"}' WHERE kind='query' AND name='command_query_doc')SQL"));
    assert(mixed->executeProcedure("RequeryActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Error);
    assert(queryView->model()==oldQueryResult && queryView->model()->index(0,1).data().toDouble()==1.25 && queryDescriptor->member("IsLoaded",{}).boolean);
    assert(unchanged.exec(R"SQL(UPDATE _la_objects SET definition='{"sql":"SELECT id FROM command_readonly ORDER BY id DESC"}' WHERE kind='query' AND name='command_query_doc')SQL"));
    assert(mixed->executeProcedure("RequeryActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed && queryView->model()->columnCount()==1 && queryView->model()->index(0,0).data().toInt()==2);
    assert(unchanged.exec(R"SQL(UPDATE _la_objects SET definition='{"sql":"SELECT id,value,flag FROM command_readonly ORDER BY id"}' WHERE kind='query' AND name='command_query_doc')SQL"));
    assert(mixed->executeProcedure("RequeryActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed && queryView->model()->columnCount()==3);
    assert(unchanged.exec("INSERT INTO command_edit VALUES(2,'needle-value')"));
    assert(unchanged.exec(R"SQL(UPDATE _la_objects SET definition='{"sql":"SELECT value FROM command_edit ORDER BY id"}' WHERE kind='query' AND name='command_query_doc')SQL"));
    assert(mixed->executeProcedure("RequeryActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(mixed->executeProcedure("QueryFindText",selectArguments).status==linaccess::VbaExecutionStatus::Completed && queryView->currentIndex().row()==1 && queryView->currentIndex().data().toString()=="needle-value");
    QApplication::setActiveWindow(&window); queryView->setFocus(); QApplication::processEvents(); QTest::keyClick(queryView,Qt::Key_F,Qt::ControlModifier); QApplication::processEvents();
    QPointer<QDialog> refreshedFind=queryView->findChild<QDialog*>("native-table-find-dialog"); assert(refreshedFind && refreshedFind->isVisible());
    refreshedFind->reject(); QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete);
    assert(unchanged.exec("DELETE FROM command_edit WHERE id=2"));
    assert(unchanged.exec(R"SQL(UPDATE _la_objects SET definition='{"sql":"SELECT id,value,flag FROM command_readonly ORDER BY id"}' WHERE kind='query' AND name='command_query_doc')SQL"));
    QApplication::setActiveWindow(&window); queryView->setFocus(); QApplication::processEvents();
    assert(mixed->executeProcedure("RequeryActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed && queryView->model()->columnCount()==3);
    // Execute against the actual driver connection; the callback closes the old
    // page while its replacement is being materialized, exercising Qt lifetime.
    QLibrary sqliteLibrary("sqlite3",0); assert(sqliteLibrary.load());
    using Scalar=void (*)(sqlite3_context*,int,sqlite3_value**);
    using Create=int (*)(sqlite3*,const char*,int,int,void*,Scalar,Scalar,void (*)(sqlite3_context*),void (*)(void*));
    const auto createScalar=reinterpret_cast<Create>(sqliteLibrary.resolve("sqlite3_create_function_v2"));
    static auto callbackData=reinterpret_cast<void* (*)(sqlite3_context*)>(sqliteLibrary.resolve("sqlite3_user_data"));
    static auto callbackResult=reinterpret_cast<void (*)(sqlite3_context*,int)>(sqliteLibrary.resolve("sqlite3_result_int"));
    assert(createScalar && callbackData && callbackResult);
    struct QueryCloseState { MainWindow* window; QString connection; bool called{}; } closeState{&window,db.connectionName()};
    auto nativeHandle=db.driver()->handle(); assert(QByteArray(nativeHandle.typeName())=="sqlite3*");
    auto* sqliteConnection=*static_cast<sqlite3**>(nativeHandle.data());
    assert(createScalar(sqliteConnection,"la_test_close_query",0,1,&closeState,[](sqlite3_context* context,int,sqlite3_value**) {
        auto& state=*static_cast<QueryCloseState*>(callbackData(context)); state.called=true;
        assert(!state.window->allowProjectClose(state.connection));
        assert(state.window->requeryTableDocument().value("error").toInt()==3251);
        assert(state.window->closeQueryDocument(1,"command_query_doc",0).value("error").toInt()==0);
        QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete);
        callbackResult(context,1);
    },nullptr,nullptr,nullptr)==0);
    assert(unchanged.exec(R"SQL(UPDATE _la_objects SET definition='{"sql":"SELECT la_test_close_query() AS result"}' WHERE kind='query' AND name='command_query_doc')SQL"));
    assert(mixed->executeProcedure("RequeryActiveTable",selectArguments).errorNumber==2501);
    assert(closeState.called && !queryPage && !queryDescriptor->member("IsLoaded",{}).boolean);
    assert(createScalar(sqliteConnection,"la_test_close_query",0,1,nullptr,nullptr,nullptr,nullptr,nullptr)==0);
    assert(unchanged.exec(R"SQL(UPDATE _la_objects SET definition='{"sql":"SELECT id,value,flag FROM command_readonly ORDER BY id"}' WHERE kind='query' AND name='command_query_doc')SQL"));
    assert(mixed->executeProcedure("OpenReadQuery",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    queryPage=documentTabs->currentWidget();
    assert(mixed->executeProcedure("UnsupportedQueryEdit",selectArguments).errorNumber==3251);
    assert(mixed->executeProcedure("MissingQuery",selectArguments).errorNumber==7874 && mixed->executeProcedure("NullQuery",selectArguments).errorNumber==94);
    assert(mixed->executeProcedure("OpenActionQuery",selectArguments).errorNumber==3251);
    assert(unchanged.exec("SELECT count(*) FROM command_readonly") && unchanged.next() && unchanged.value(0).toInt()==2); unchanged.finish();
    assert(mixed->executeProcedure("CloseActiveQuery",selectArguments).status==linaccess::VbaExecutionStatus::Completed && !queryDescriptor->member("IsLoaded",{}).boolean && mixed->isVisible());
    QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete); assert(!queryPage && mixed->isVisible());
    QTimer::singleShot(0,&window,[] { auto* dialog=qobject_cast<QInputDialog*>(QApplication::activeModalWidget()); assert(dialog); dialog->reject(); });
    assert(mixed->executeProcedure("OpenParameterQuery",selectArguments).errorNumber==2501 && documentTabs->count()==beforeQueries);
    QTimer::singleShot(0,&window,[] { auto* dialog=qobject_cast<QInputDialog*>(QApplication::activeModalWidget()); assert(dialog); dialog->setTextValue("1.23455"); dialog->accept(); });
    assert(mixed->executeProcedure("OpenParameterQuery",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    auto* parameterView=documentTabs->currentWidget()->findChild<QTableView*>("native-query-view"); assert(parameterView && parameterView->model()->index(0,0).data().toString()=="1.2346");
    const auto queryCurrencyFind=mixed->executeProcedure("QueryFindCurrency",selectArguments);
    assert(queryCurrencyFind.status==linaccess::VbaExecutionStatus::Completed && parameterView->currentIndex().row()==0);
    QPointer<QAbstractItemModel> oldParameterResult=parameterView->model();
    QTimer::singleShot(0,&window,[] { auto* dialog=qobject_cast<QInputDialog*>(QApplication::activeModalWidget()); assert(dialog); dialog->reject(); });
    assert(mixed->executeProcedure("RequeryActiveTable",selectArguments).errorNumber==2501 && parameterView->model()==oldParameterResult && parameterView->model()->index(0,0).data().toString()=="1.2346");
    QTimer::singleShot(0,&window,[] { auto* dialog=qobject_cast<QInputDialog*>(QApplication::activeModalWidget()); assert(dialog); dialog->setTextValue("2.5"); dialog->accept(); });
    assert(mixed->executeProcedure("RequeryActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed && parameterView->model()->index(0,0).data().toDouble()==2.5);
    const QPointer<QWidget> parameterPage=documentTabs->currentWidget();
    assert(mixed->executeProcedure("OpenReadQuery",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    const QPointer<QWidget> selectQueryPage=documentTabs->currentWidget();
    assert(mixed->executeProcedure("SelectParameterQuery",selectArguments).status==linaccess::VbaExecutionStatus::Completed && documentTabs->currentWidget()==parameterPage);
    const int beforeSelect=documentTabs->count();
    assert(mixed->executeProcedure("QueryNamedRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed && documentTabs->currentWidget()==selectQueryPage);
    assert(selectQueryPage->findChild<QTableView*>("native-query-view")->currentIndex().row()==1);
    assert(mixed->executeProcedure("QueryAbsentRecord",selectArguments).errorNumber==3251 && documentTabs->currentWidget()==selectQueryPage);
    assert(mixed->executeProcedure("SelectParameterQuery",selectArguments).status==linaccess::VbaExecutionStatus::Completed && documentTabs->currentWidget()==parameterPage);

    assert(mixed->executeProcedure("SelectReadQuery",selectArguments).status==linaccess::VbaExecutionStatus::Completed && documentTabs->currentWidget()==selectQueryPage && documentTabs->count()==beforeSelect);
    assert(makePreviewFormObject(*mixed)->member("Tag",{}).asText()=="query-selected");
    assert(mixed->executeProcedure("SelectAbsentQuery",selectArguments).errorNumber==3251 && documentTabs->currentWidget()==selectQueryPage && documentTabs->count()==beforeSelect);
    assert(mixed->executeProcedure("CloseReadQuery",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(mixed->executeProcedure("SelectParameterQuery",selectArguments).status==linaccess::VbaExecutionStatus::Completed && documentTabs->currentWidget()==parameterPage);
    assert(mixed->executeProcedure("CloseParameterQuery",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    openArtifact(window,queryCallerId); QPointer<AccessFormPreview> editQueryCaller=document("query_lifetime_caller"); assert(editQueryCaller);
    assert(editQueryCaller->executeProcedure("OpenEditableAndClose",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete); QApplication::processEvents();
    assert(!editQueryCaller && editableDescriptor->member("IsLoaded",{}).boolean);
    assert(window.closeQueryDocument(1,"command_edit_query",0).value("error").toInt()==0 && !editableDescriptor->member("IsLoaded",{}).boolean);
    openArtifact(window,queryCallerId); QPointer<AccessFormPreview> queryCaller=document("query_lifetime_caller"); assert(queryCaller);
    assert(queryCaller->executeProcedure("OpenAndClose",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete); QApplication::processEvents();
    assert(!queryCaller && queryDescriptor->member("IsLoaded",{}).boolean && documentTabs->count()==beforeQueries+1);
    auto* independentQuery=documentTabs->currentWidget()->findChild<QTableView*>("native-query-view"); assert(independentQuery);
    QApplication::setActiveWindow(&window); independentQuery->setFocus(); QApplication::processEvents();
    QTest::keyClick(independentQuery,Qt::Key_F4,Qt::ControlModifier); QApplication::processEvents();
    assert(!queryDescriptor->member("IsLoaded",{}).boolean && documentTabs->count()==beforeQueries);
    assert(mixed->executeProcedure("OpenReadonlyTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed); QApplication::processEvents();
    const QPointer<QWidget> readonlyPage=documentTabs->currentWidget(); auto* readonlyView=nativeTable(readonlyPage);
    auto* readonlyModel=qobject_cast<linaccess::AccessTableModel*>(readonlyView->model()); assert(readonlyModel && readonlyModel->isReadOnly() && readonlyModel->rowCount()==2);
    const int readonlyRow=readonlyModel->index(0,0).data().toInt()==1 ? 0 : 1;
    auto nativeData=makePreviewApplicationObject(*mixed)->member("CurrentData",{}).object;
    auto readonlyDescriptor=nativeData->member("AllTables",{}).object->member("Item",{linaccess::VbaValue::string("command_readonly")}).object;
    assert(readonlyDescriptor->member("IsLoaded",{}).boolean);
    assert(!readonlyModel->flags(readonlyModel->index(readonlyRow,1)).testFlag(Qt::ItemIsEditable) && !readonlyModel->flags(readonlyModel->index(readonlyRow,2)).testFlag(Qt::ItemIsUserCheckable));
    assert(!readonlyModel->setData(readonlyModel->index(readonlyRow,1),9) && !readonlyModel->insertRow(2) && !readonlyModel->removeRow(0) && !readonlyModel->isDirty());
    readonlyView->setCurrentIndex(readonlyModel->index(readonlyRow,2)); QTest::keyClick(readonlyView,Qt::Key_Space); QTest::keyClick(readonlyView,Qt::Key_Minus,Qt::ControlModifier);
    assert(readonlyModel->rowCount()==2 && !readonlyModel->isDirty() && readonlyModel->index(readonlyRow,2).data(Qt::CheckStateRole).toInt()==Qt::Checked);
    for(auto* button:readonlyPage->findChildren<QPushButton*>()) if(button->text()=="Speichern" || button->text()=="Datensatz löschen") assert(!button->isEnabled());
    assert(window.openTableDocument("command_readonly",0,1)==3251 && readonlyModel->isReadOnly());
    assert(mixed->executeProcedure("SaveActiveTable",selectArguments).errorNumber==2046 && !readonlyModel->isDirty());
    assert(makePreviewFormObject(*mixed)->member("Tag",{}).asText()=="readonly-opened");
    readonlyView->setCurrentIndex(readonlyModel->index(readonlyRow,1));
    assert(mixed->executeProcedure("SelectTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(readonlyView->selectionModel()->selectedIndexes().size()==3 && readonlyView->currentIndex()==readonlyModel->index(readonlyRow,1));
    QApplication::clipboard()->setText("unchanged-sentinel");
    assert(mixed->executeProcedure("CopyTableSelection",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(QApplication::clipboard()->text()=="1\t1.25\tTrue" && !readonlyModel->isDirty());
    QApplication::setActiveWindow(&window); readonlyView->setFocus(); QApplication::processEvents();
    QApplication::clipboard()->setText("insert-copy-sentinel");
    QTest::keyClick(readonlyView,Qt::Key_Insert,Qt::ControlModifier);
    assert(QApplication::clipboard()->text()=="1\t1.25\tTrue" && !readonlyModel->isDirty());
    assert(mixed->executeProcedure("PasteTableSelection",selectArguments).errorNumber==2448 && !readonlyModel->isDirty());
    QTimer::singleShot(0,[] {
        auto* zoom=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(zoom && zoom->objectName()=="native-cell-zoom");
        auto* editor=zoom->findChild<QPlainTextEdit*>("native-cell-zoom-text"); assert(editor && editor->isReadOnly() && editor->toPlainText()=="1.25"); zoom->reject();
    });
    assert(mixed->executeProcedure("ZoomTableCell",selectArguments).status==linaccess::VbaExecutionStatus::Completed && !readonlyModel->isDirty());
    QApplication::setActiveWindow(&window); readonlyView->setFocus(); QApplication::processEvents();
    readonlyView->setCurrentIndex(readonlyModel->index(readonlyRow,0));
    assert(mixed->executeProcedure("SortTableAscending",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(readonlyModel->isReadOnly() && !readonlyModel->isDirty() && readonlyModel->index(0,0).data().toInt()==1 && readonlyView->currentIndex().row()==0);
    assert(mixed->executeProcedure("SortTableDescending",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(readonlyModel->index(0,0).data().toInt()==2 && readonlyView->currentIndex().row()==1);
    auto* readonlyRecords=window.findChild<QMenu*>("native-records-menu");
    auto* readonlyAsc=readonlyRecords->findChild<QAction*>("native-sort-ascending");
    auto* readonlyDesc=readonlyRecords->findChild<QAction*>("native-sort-descending");
    assert(readonlyRecords&&readonlyAsc&&readonlyDesc);
    assert(QMetaObject::invokeMethod(readonlyRecords,"aboutToShow",Qt::DirectConnection)&&readonlyAsc->isEnabled());
    readonlyAsc->trigger();assert(readonlyModel->index(0,0).data().toInt()==1&&readonlyView->currentIndex().row()==0&&!readonlyModel->isDirty());
    assert(QMetaObject::invokeMethod(readonlyRecords,"aboutToShow",Qt::DirectConnection)&&readonlyDesc->isEnabled());
    readonlyDesc->trigger();assert(readonlyModel->index(0,0).data().toInt()==2&&readonlyView->currentIndex().row()==1&&!readonlyModel->isDirty());
    auto* readonlyFirst=readonlyRecords->findChild<QAction*>("native-record-first");
    auto* readonlyNext=readonlyRecords->findChild<QAction*>("native-record-next");
    auto* readonlyPrevious=readonlyRecords->findChild<QAction*>("native-record-previous");
    auto* readonlyNew=readonlyRecords->findChild<QAction*>("native-record-new");
    auto* readonlySave=readonlyRecords->findChild<QAction*>("native-record-save");
    auto* readonlyDelete=readonlyRecords->findChild<QAction*>("native-record-delete");
    assert(readonlyFirst&&readonlyNext&&readonlyPrevious&&readonlyNew&&readonlySave&&readonlyDelete);
    assert(QMetaObject::invokeMethod(readonlyRecords,"aboutToShow",Qt::DirectConnection)&&readonlyFirst->isEnabled()&&readonlyPrevious->isEnabled()&&
        !readonlyNext->isEnabled()&&!readonlyNew->isEnabled()&&!readonlySave->isEnabled()&&!readonlyDelete->isEnabled());
    readonlyFirst->trigger();assert(readonlyView->currentIndex().row()==0);
    assert(QMetaObject::invokeMethod(readonlyRecords,"aboutToShow",Qt::DirectConnection)&&readonlyNext->isEnabled());
    readonlyNext->trigger();assert(readonlyView->currentIndex().row()==1&&!readonlyModel->isDirty());
    assert(unchanged.exec("SELECT value,flag FROM command_readonly WHERE id=1") && unchanged.next() && unchanged.value(0).toDouble()==1.25 && unchanged.value(1).toInt()==-1); unchanged.finish();
    assert(mixed->executeProcedure("AddTableRecord",selectArguments).errorNumber==2448 && !readonlyModel->isDirty());
    readonlyView->clearSelection();
    assert(mixed->executeProcedure("DeleteTableRecord",selectArguments).errorNumber==2448 && !readonlyModel->isDirty());
    assert(mixed->executeProcedure("AddActiveTableRecord",selectArguments).errorNumber==2448 && !readonlyModel->isDirty());
    assert(mixed->executeProcedure("OpenRecordEditTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    auto* recordEditView=nativeTable(documentTabs->currentWidget());
    auto* recordEditModel=qobject_cast<linaccess::AccessTableModel*>(recordEditView->model()); assert(recordEditModel);
    recordEditView->sortByColumn(0,Qt::AscendingOrder);
    assert(mixed->executeProcedure("AddTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed && recordEditModel->rowCount()==2);
    const int addedRow=recordEditView->currentIndex().row(); assert(addedRow==1);
    assert(mixed->executeProcedure("AddActiveTableRecord",selectArguments).errorNumber==3251 && recordEditModel->rowCount()==2);
    assert(mixed->executeProcedure("PreviousTableRecord",selectArguments).errorNumber==3251 && recordEditModel->rowCount()==2 && recordEditView->currentIndex().row()==1);
    assert(recordEditModel->setData(recordEditModel->index(addedRow,1),"new-record"));
    assert(mixed->executeProcedure("AddTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed && recordEditModel->rowCount()==3 && recordEditView->currentIndex().row()==2);
    assert(unchanged.exec("SELECT count(*) FROM command_record_edits") && unchanged.next() && unchanged.value(0).toInt()==2); unchanged.finish();
    assert(recordEditModel->undoPendingRecord(2) && recordEditModel->rowCount()==2 && !recordEditModel->isDirty());
    recordEditView->setCurrentIndex(recordEditModel->index(addedRow,1));
    assert(mixed->executeProcedure("PreviousTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed && recordEditView->currentIndex().row()==0 && !recordEditModel->isDirty());
    assert(mixed->executeProcedure("LastTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(mixed->executeProcedure("SaveActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(recordEditView->currentIndex().column()==1 && recordEditModel->index(recordEditView->currentIndex().row(),0).data().toInt()==2);
    assert(unchanged.exec("SELECT id FROM command_record_edits WHERE value='new-record'") && unchanged.next() && unchanged.value(0).toInt()==2); unchanged.finish();
    assert(mixed->executeProcedure("SelectAllTableRecords",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    recordEditView->selectionModel()->setCurrentIndex(recordEditModel->index(1,1),QItemSelectionModel::NoUpdate);
    assert(mixed->executeProcedure("DeleteTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed && recordEditModel->isDirty());
    assert(unchanged.exec("SELECT count(*) FROM command_record_edits") && unchanged.next() && unchanged.value(0).toInt()==2); unchanged.finish();
    recordEditModel->revertAll(); assert(!recordEditModel->isDirty());
    recordEditView->clearSelection();
    recordEditView->setCurrentIndex(recordEditModel->index(1,1));
    assert(mixed->executeProcedure("DeleteTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed && recordEditModel->isDirty());
    assert(unchanged.exec("SELECT count(*) FROM command_record_edits") && unchanged.next() && unchanged.value(0).toInt()==2); unchanged.finish();
    assert(mixed->executeProcedure("SaveActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed && !recordEditModel->isDirty());
    assert(unchanged.exec("SELECT id,value FROM command_record_edits") && unchanged.next() && unchanged.value(0).toInt()==1 && unchanged.value(1).toString()=="kept" && !unchanged.next()); unchanged.finish();
    assert(unchanged.exec("CREATE TRIGGER ignore_record_edit BEFORE INSERT ON command_record_edits WHEN NEW.value='ignored-insert' BEGIN SELECT RAISE(IGNORE); END"));
    assert(mixed->executeProcedure("AddTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    const int ignoredRow=recordEditView->currentIndex().row();
    assert(recordEditModel->setData(recordEditModel->index(ignoredRow,1),"ignored-insert"));
    assert(mixed->executeProcedure("SaveActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(recordEditModel->submittedPrimaryKey(ignoredRow).isEmpty());
    assert(unchanged.exec("SELECT count(*) FROM command_record_edits") && unchanged.next() && unchanged.value(0).toInt()==1); unchanged.finish();
    assert(unchanged.exec("DELETE FROM command_record_edits"));
    assert(mixed->executeProcedure("RequeryActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed && recordEditModel->rowCount()==0);
    assert(window.activateOpenTable("command_readonly")==0);
    assert(mixed->executeProcedure("AddNamedTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed && recordEditModel->rowCount()==1);
    recordEditView->setCurrentIndex(recordEditModel->index(0,1));
    assert(recordEditModel->setData(recordEditModel->index(0,1),"first-record"));
    assert(mixed->executeProcedure("SaveActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed && recordEditView->currentIndex()==recordEditModel->index(0,1));
    assert(unchanged.exec("SELECT value FROM command_record_edits") && unchanged.next() && unchanged.value(0).toString()=="first-record"); unchanged.finish();
    assert(mixed->executeProcedure("CloseRecordEditTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(mixed->executeProcedure("OpenNavigationTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed); QApplication::processEvents();
    auto* navigationView=nativeTable(documentTabs->currentWidget());
    assert(!readonlyPage->isVisible() && readonlyDescriptor->member("IsLoaded",{}).boolean);
    auto* navigationModel=qobject_cast<linaccess::AccessTableModel*>(navigationView->model()); assert(navigationModel);
    navigationView->sortByColumn(0,Qt::AscendingOrder);
    navigationView->setCurrentIndex(navigationModel->index(0,1));
    assert(navigationModel->rowCount()<300); // Native SQL model still has another fetch batch.
    assert(mixed->executeProcedure("SelectAllTableRecords",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(navigationModel->rowCount()==300 && navigationView->selectionModel()->selectedIndexes().size()==300*navigationModel->columnCount());
    assert(navigationView->currentIndex()==navigationModel->index(0,1) && !navigationModel->isDirty());
    navigationView->clearSelection();
    assert(mixed->executeProcedure("LastTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(navigationView->currentIndex().row()==299 && navigationView->currentIndex().column()==1 && navigationModel->rowCount()==300);
    assert(unchanged.exec("UPDATE command_navigation SET value='requeried' WHERE id=300"));
    assert(navigationModel->index(299,1).data().toString()=="row-300");
    assert(mixed->executeProcedure("RequeryActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(!navigationModel->isDirty() && navigationView->currentIndex()==navigationModel->index(0,1));
    assert(mixed->executeProcedure("LastTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationModel->index(299,1).data().toString()=="requeried");
    assert(unchanged.exec("UPDATE command_navigation SET value='row-300' WHERE id=300"));
    QApplication::setActiveWindow(&window); navigationView->setFocus(); QApplication::processEvents();
    QTest::keyClick(navigationView,Qt::Key_F9,Qt::ShiftModifier); QApplication::processEvents();
    assert(navigationView->currentIndex()==navigationModel->index(0,1));
    assert(mixed->executeProcedure("LastTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationModel->index(299,1).data().toString()=="row-300");
    assert(mixed->executeProcedure("PreviousTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==298);
    assert(mixed->executeProcedure("NextTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==299);
    assert(mixed->executeProcedure("NextTableRecord",selectArguments).errorNumber==2105 && navigationView->currentIndex().row()==299);
    assert(window.activateOpenTable("command_readonly")==0);
    assert(mixed->executeProcedure("FirstNamedTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed && documentTabs->currentWidget()==navigationView->parentWidget());
    assert(navigationView->currentIndex().row()==0);
    assert(mixed->executeProcedure("NamedTableRecord300",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==299);
    navigationView->setCurrentIndex(navigationModel->index(0,1));
    assert(navigationModel->setData(navigationModel->index(0,1),"navigation-saved"));
    assert(navigationModel->setData(navigationModel->index(1,1),"other-draft"));
    navigationView->setCurrentIndex(navigationModel->index(2,1));QTest::keyClick(navigationView,Qt::Key_Down);assert(navigationView->currentIndex().row()==3 && navigationModel->isDirty());
    assert(mixed->executeProcedure("LastTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==299 && navigationModel->isDirty());
    assert(navigationModel->index(0,1).data(Qt::EditRole).toString()=="navigation-saved" && navigationModel->index(1,1).data(Qt::EditRole).toString()=="other-draft");
    navigationView->setCurrentIndex(navigationModel->index(0,1));

    assert(mixed->executeProcedure("LastTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==299 && navigationModel->isDirty());
    assert(!navigationModel->hasPendingRecord(0) && navigationModel->hasPendingRecord(1) && navigationModel->index(1,1).data(Qt::EditRole).toString()=="other-draft");
    assert(unchanged.exec("SELECT value FROM command_navigation WHERE id=2") && unchanged.next() && unchanged.value(0).toString()=="row-2");unchanged.finish();
    navigationView->setCurrentIndex(navigationModel->index(0,1));
    assert(mixed->executeProcedure("SortTableDescending",selectArguments).errorNumber==3251 && navigationView->currentIndex().row()==0 && navigationModel->isDirty());
    assert(mixed->executeProcedure("RequeryActiveTable",selectArguments).errorNumber==3251 && navigationView->currentIndex().row()==0 && navigationModel->isDirty());
    assert(unchanged.exec("SELECT value FROM command_navigation WHERE id=1") && unchanged.next() && unchanged.value(0).toString()=="navigation-saved"); unchanged.finish();
    assert(mixed->executeProcedure("SaveActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(mixed->executeProcedure("LastTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==299);
    navigationView->setCurrentIndex(navigationModel->index(299,0));
    assert(mixed->executeProcedure("SortTableDescending",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(navigationModel->index(0,0).data().toInt()==300 && navigationView->currentIndex().row()==0 && navigationView->currentIndex().column()==0);
    assert(navigationModel->setData(navigationModel->index(0,1),"sort-saved"));
    assert(mixed->executeProcedure("SortTableAscending",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(navigationView->currentIndex().row()==299 && navigationModel->index(299,0).data().toInt()==300 && !navigationModel->isDirty());
    assert(unchanged.exec("SELECT value FROM command_navigation WHERE id=300") && unchanged.next() && unchanged.value(0).toString()=="sort-saved"); unchanged.finish();
    navigationView->setCurrentIndex(navigationModel->index(299,1));
    assert(navigationModel->setData(navigationModel->index(299,1),"shift-enter-saved"));
    QApplication::setActiveWindow(&window); navigationView->setFocus(); QApplication::processEvents();
    QTest::keyClick(navigationView,Qt::Key_Return,Qt::ShiftModifier);
    assert(!navigationModel->isDirty() && navigationView->currentIndex()==navigationModel->index(299,1));
    assert(unchanged.exec("SELECT value FROM command_navigation WHERE id=300") && unchanged.next() && unchanged.value(0).toString()=="shift-enter-saved"); unchanged.finish();
    navigationView->edit(navigationModel->index(299,1));
    auto* saveEditor=qobject_cast<QLineEdit*>(QApplication::focusWidget()); assert(saveEditor);
    saveEditor->setText("keypad-enter-saved");
    QTest::keyClick(saveEditor,Qt::Key_Enter,Qt::ShiftModifier|Qt::KeypadModifier);
    assert(!navigationModel->isDirty() && navigationView->currentIndex()==navigationModel->index(299,1));
    assert(unchanged.exec("SELECT value FROM command_navigation WHERE id=300") && unchanged.next() && unchanged.value(0).toString()=="keypad-enter-saved"); unchanged.finish();
    assert(navigationModel->setData(navigationModel->index(299,1),"automatic-navigation-save"));
    assert(mixed->executeProcedure("PreviousTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(navigationView->currentIndex().row()==298 && !navigationModel->isDirty());
    assert(unchanged.exec("SELECT value FROM command_navigation WHERE id=300") && unchanged.next() && unchanged.value(0).toString()=="automatic-navigation-save"); unchanged.finish();

    assert(navigationModel->setData(navigationModel->index(298,1),"blocked"));
    assert(mixed->executeProcedure("NextTableRecord",selectArguments).errorNumber==3146 && navigationView->currentIndex().row()==298 && navigationModel->isDirty());
    assert(unchanged.exec("SELECT value FROM command_navigation WHERE id=299") && unchanged.next() && unchanged.value(0).toString()=="row-299"); unchanged.finish();
    assert(navigationModel->setData(navigationModel->index(298,1),"navigation-retry"));
    assert(mixed->executeProcedure("NextTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==299 && !navigationModel->isDirty());
    navigationView->setCurrentIndex(navigationModel->index(299,2));
    QApplication::clipboard()->setText("binary-copy-sentinel");
    assert(mixed->executeProcedure("CopyTableSelection",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(QApplication::clipboard()->text()=="0x0102" && QApplication::clipboard()->mimeData()->hasFormat(linaccess::nativeGridMime) && !navigationModel->isDirty());
    assert(unchanged.exec("SELECT hex(payload) FROM command_navigation WHERE id=300") && unchanged.next() && unchanged.value(0).toString()=="0102"); unchanged.finish();
    assert(mixed->executeProcedure("RepeatTableFind",selectArguments).errorNumber==2046);
    assert(mixed->executeProcedure("FindTableText",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(window.activateOpenTable("command_readonly")==0);
    QPointer<QDialog> tableFind=navigationView->findChild<QDialog*>("native-table-find-dialog"); assert(tableFind && tableFind->isVisible() && !tableFind->isModal());
    auto* findText=tableFind->findChild<QLineEdit*>("native-table-find-text");
    auto* findMatch=tableFind->findChild<QComboBox*>("native-table-find-match");
    auto* findCase=tableFind->findChild<QCheckBox*>("native-table-find-case");
    auto* findNext=tableFind->findChild<QPushButton*>("native-table-find-next");
    auto* findResult=tableFind->findChild<QLabel*>("native-table-find-result"); assert(findText && findMatch && findCase && findNext && findResult);
    findText->setText("row-250"); findNext->click();
    assert(navigationView->currentIndex().row()==249 && navigationView->currentIndex().column()==1 && documentTabs->currentWidget()==navigationView->parentWidget());
    auto* findDirection=tableFind->findChild<QComboBox*>("native-table-find-direction"); assert(findDirection);
    findDirection->setCurrentIndex(findDirection->findData(0)); findMatch->setCurrentIndex(1); findText->setText("row-249"); findNext->click(); assert(navigationView->currentIndex().row()==248);
    findText->setText("row-280"); findNext->click(); assert(navigationView->currentIndex().row()==248 && findResult->text()=="Keine Übereinstimmung gefunden.");
    findDirection->setCurrentIndex(findDirection->findData(1)); findNext->click(); assert(navigationView->currentIndex().row()==279);
    findText->setText("row-249"); findNext->click(); assert(navigationView->currentIndex().row()==279);
    findDirection->setCurrentIndex(findDirection->findData(2)); findText->setText("row-250"); findNext->click(); assert(navigationView->currentIndex().row()==249);
    findMatch->setCurrentIndex(0);
    findText->setText("row-2"); findNext->click();
    assert(mixed->executeProcedure("RepeatTableFind",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==250);
    QTest::keyClick(navigationView,Qt::Key_F4,Qt::ShiftModifier); assert(navigationView->currentIndex().row()==251);
    auto* findEditMenu=window.findChild<QMenu*>("native-edit-menu"); auto* menuFindNext=window.findChild<QAction*>("table-find-next"); assert(findEditMenu && menuFindNext);
    QMetaObject::invokeMethod(findEditMenu,"aboutToShow",Qt::DirectConnection); assert(menuFindNext->isEnabled()); menuFindNext->trigger(); assert(navigationView->currentIndex().row()==252);
    findMatch->setCurrentIndex(1); findText->setText("ROW-250"); findNext->click(); assert(navigationView->currentIndex().row()==249);
    findCase->setChecked(true); findNext->click(); assert(navigationView->currentIndex().row()==249 && findResult->text()=="Keine Übereinstimmung gefunden.");
    findCase->setChecked(false); findMatch->setCurrentIndex(2); findText->setText("row-29"); findNext->click(); assert(navigationView->currentIndex().row()==289);
    assert(navigationModel->setData(navigationModel->index(289,1),"find-saved"));
    findText->setText("row-280"); findNext->click();
    assert(navigationView->currentIndex().row()==279 && !navigationModel->isDirty());
    assert(unchanged.exec("SELECT value FROM command_navigation WHERE id=290") && unchanged.next() && unchanged.value(0).toString()=="find-saved"); unchanged.finish();
    assert(navigationModel->setData(navigationModel->index(279,1),"pending-current") && navigationModel->setData(navigationModel->index(278,1),"pending-other"));
    findText->setText("row-270"); findNext->click();
    assert(navigationView->currentIndex().row()==269 && navigationModel->isDirty() && !navigationModel->hasPendingRecord(279) && navigationModel->hasPendingRecord(278));
    assert(unchanged.exec("SELECT value FROM command_navigation WHERE id=280") && unchanged.next() && unchanged.value(0).toString()=="pending-current");unchanged.finish();
    assert(unchanged.exec("SELECT value FROM command_navigation WHERE id=279") && unchanged.next() && unchanged.value(0).toString()=="row-279");unchanged.finish();
    assert(unchanged.exec("UPDATE command_navigation SET value='row-280' WHERE id=280"));
    navigationModel->revertAll();assert(navigationModel->select()); assert(navigationModel->setReadOnly(true));
    findText->setText("row-280"); findNext->click(); assert(navigationView->currentIndex().row()==279 && navigationModel->isReadOnly() && !navigationModel->isDirty());
    assert(navigationModel->setReadOnly(false));
    tableFind->reject(); QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete); QApplication::processEvents(); assert(!tableFind);
    assert(mixed->executeProcedure("FindRecordDefault",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==249);
    assert(makePreviewFormObject(*mixed)->member("Tag",{}).asText()=="findrecord-default");
    assert(mixed->executeProcedure("FindRecordUp",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==248);
    assert(mixed->executeProcedure("FindRecordUpNoWrap",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==248);
    assert(mixed->executeProcedure("FindRecordDown",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==279);
    assert(mixed->executeProcedure("FindRecordDownNoWrap",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==279);
    assert(mixed->executeProcedure("FindRecordDefault",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==249);
    assert(mixed->executeProcedure("FindRecordNext",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==250);
    assert(mixed->executeProcedure("FindRecordEmptyFirst",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==251);
    assert(mixed->executeProcedure("FindRecordEmptyMatch",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==24);
    assert(mixed->executeProcedure("FindRecordFormatted",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==249);
    navigationView->setCurrentIndex(navigationModel->index(24,0));
    assert(mixed->executeProcedure("FindRecordAllFormatted",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==249 && navigationView->currentIndex().column()==1);
    navigationView->setCurrentIndex(navigationModel->index(24,0));assert(mixed->executeProcedure("FindRecordAllFields",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==249 && navigationView->currentIndex().column()==1);
    assert(mixed->executeProcedure("FindRecordAllNumber",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==41 && navigationView->currentIndex().column()==0);
    navigationView->setCurrentIndex(navigationModel->index(24,1));

    assert(mixed->executeProcedure("FindRecordEmptyMatch",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==24);
    assert(mixed->executeProcedure("FindRecordNoMatch",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==24);
    for(const char* procedure:{"FindRecordNumber"})
        assert(mixed->executeProcedure(procedure,selectArguments).errorNumber==3251 && navigationView->currentIndex().row()==24);
    assert(mixed->executeProcedure("FindRecordWildcard",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==239 && makePreviewFormObject(*mixed)->member("Tag",{}).asText()=="wildcard-found");
    assert(mixed->executeProcedure("FindRecordInvalidDirection",selectArguments).errorNumber==5);
    assert(mixed->executeProcedure("FindRecordNull",selectArguments).errorNumber==94);
    assert(makePreviewFormObject(*mixed)->member("Tag",{}).asText()=="wildcard-found");
    navigationView->setCurrentIndex(navigationModel->index(24,0));
    assert(mixed->executeProcedure("FindRecordDefault",selectArguments).errorNumber==3251 && navigationView->currentIndex().row()==24);
    navigationView->setCurrentIndex(navigationModel->index(24,1));
    assert(mixed->executeProcedure("FindRecordReset",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationView->currentIndex().row()==279);
    window.activateWindow(); QApplication::processEvents(); QApplication::setActiveWindow(&window);
    navigationView->setCurrentIndex(navigationModel->index(279,1)); navigationView->setFocus();
    assert(navigationView->hasFocus());
    QTest::keyClick(navigationView,Qt::Key_F2);
    auto* findSourceEditor=qobject_cast<QLineEdit*>(QApplication::focusWidget()); assert(findSourceEditor); findSourceEditor->setText("keyboard-find-saved");
    QTest::keyClick(findSourceEditor,Qt::Key_F,Qt::ControlModifier); QApplication::processEvents();
    tableFind=navigationView->findChild<QDialog*>("native-table-find-dialog"); assert(tableFind && tableFind->isVisible() && navigationModel->isDirty());
    assert(unchanged.exec("SELECT value FROM command_navigation WHERE id=280") && unchanged.next() && unchanged.value(0).toString()=="row-280"); unchanged.finish();
    assert(mixed->executeProcedure("RequeryActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed && navigationModel->canFetchMore());
    assert(mixed->executeProcedure("AddNavigationTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(navigationModel->rowCount()==301 && navigationView->currentIndex().row()==300 && !navigationModel->canFetchMore());
    assert(unchanged.exec("SELECT count(*) FROM command_navigation") && unchanged.next() && unchanged.value(0).toInt()==300); unchanged.finish();
    navigationModel->revertAll();
    assert(mixed->executeProcedure("CloseNavigationTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed); QApplication::processEvents();
    QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete); assert(!tableFind);

    assert(mixed->executeProcedure("OpenTypedFindTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed); QApplication::processEvents();
    auto* typedView=nativeTable(documentTabs->currentWidget()); auto* typedModel=qobject_cast<linaccess::AccessTableModel*>(typedView->model()); assert(typedModel && typedModel->isReadOnly());
    typedView->sortByColumn(0,Qt::AscendingOrder); typedView->setCurrentIndex(typedModel->index(3,1));
    assert(mixed->executeProcedure("FindTypedNumber",selectArguments).status==linaccess::VbaExecutionStatus::Completed && typedView->currentIndex().row()==0);
    assert(mixed->executeProcedure("FindTypedAdjacent",selectArguments).status==linaccess::VbaExecutionStatus::Completed && typedView->currentIndex().row()==1);
    assert(mixed->executeProcedure("FindTypedNumberAbsent",selectArguments).status==linaccess::VbaExecutionStatus::Completed && typedView->currentIndex().row()==1);
    assert(mixed->executeProcedure("FindTypedPartial",selectArguments).errorNumber==3251);
    typedView->setCurrentIndex(typedModel->index(1,2));
    assert(mixed->executeProcedure("FindTypedMoney",selectArguments).status==linaccess::VbaExecutionStatus::Completed && typedView->currentIndex().row()==0);
    assert(mixed->executeProcedure("FindTypedMoneySmall",selectArguments).status==linaccess::VbaExecutionStatus::Completed && typedView->currentIndex().row()==2);
    assert(mixed->executeProcedure("FindTypedNumber",selectArguments).errorNumber==3251 && typedView->currentIndex().row()==2);
    typedView->setCurrentIndex(typedModel->index(2,3));
    assert(mixed->executeProcedure("FindTypedStamp",selectArguments).status==linaccess::VbaExecutionStatus::Completed && typedView->currentIndex().row()==0);
    assert(mixed->executeProcedure("FindTypedNegativeStamp",selectArguments).status==linaccess::VbaExecutionStatus::Completed && typedView->currentIndex().row()==1);
    assert(mixed->executeProcedure("FindTypedSubsecond",selectArguments).errorNumber==3251 && typedView->currentIndex().row()==1);
    typedView->setCurrentIndex(typedModel->index(1,4));
    assert(mixed->executeProcedure("FindTypedFalse",selectArguments).status==linaccess::VbaExecutionStatus::Completed && typedView->currentIndex().row()==2);
    QMetaObject::invokeMethod(findEditMenu,"aboutToShow",Qt::DirectConnection); assert(menuFindNext->isEnabled()); menuFindNext->trigger(); assert(typedView->currentIndex().row()==3);
    assert(mixed->executeProcedure("FindTypedTrue",selectArguments).status==linaccess::VbaExecutionStatus::Completed && typedView->currentIndex().row()==0);
    assert(mixed->executeProcedure("FindTableText",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    QPointer<QDialog> typedFind=typedView->findChild<QDialog*>("native-table-find-dialog"); assert(typedFind && typedFind->isVisible());
    auto* typedQuery=typedFind->findChild<QLineEdit*>("native-table-find-text"); auto* typedScope=typedFind->findChild<QComboBox*>("native-table-find-field");
    auto* typedMatch=typedFind->findChild<QComboBox*>("native-table-find-match"); auto* typedCase=typedFind->findChild<QCheckBox*>("native-table-find-case");
    auto* typedNext=typedFind->findChild<QPushButton*>("native-table-find-next"); assert(typedQuery && typedScope && typedMatch && typedCase && typedNext);
    assert(typedScope->findData(-1)<0 && typedScope->currentData().toInt()==4 && typedMatch->currentIndex()==1 && !typedMatch->isEnabled() && !typedCase->isEnabled());
    typedScope->setCurrentIndex(typedScope->findData(1)); typedQuery->setText("1.2345678901234565"); typedNext->click(); assert(typedView->currentIndex().row()==1);
    typedScope->setCurrentIndex(typedScope->findData(2)); typedQuery->setText("0.1001"); typedNext->click(); assert(typedView->currentIndex().row()==0);
    typedScope->setCurrentIndex(typedScope->findData(3)); typedQuery->setText("1899-12-30 06:00:00"); typedNext->click(); assert(typedView->currentIndex().row()==1);
    typedQuery->setText("not-a-date"); typedNext->click(); assert(typedView->currentIndex().row()==1 && typedModel->lastError().nativeErrorCode()=="13");
    typedScope->setCurrentIndex(typedScope->findData(4)); typedQuery->setText("False"); typedNext->click(); assert(typedView->currentIndex().row()==2);
    assert(mixed->executeProcedure("RepeatTableFind",selectArguments).status==linaccess::VbaExecutionStatus::Completed && typedView->currentIndex().row()==3);
    QApplication::setActiveWindow(typedFind); typedQuery->setFocus(); assert(typedQuery->hasFocus());
    typedQuery->selectAll(); QApplication::clipboard()->setText("True");
    assert(mixed->executeProcedure("PasteTableSelection",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(typedQuery->text()=="True" && !typedModel->isDirty());
    typedQuery->selectAll();
    assert(mixed->executeProcedure("CopyTableSelection",selectArguments).status==linaccess::VbaExecutionStatus::Completed && QApplication::clipboard()->text()=="True");
    assert(mixed->executeProcedure("CutTableSelection",selectArguments).status==linaccess::VbaExecutionStatus::Completed && typedQuery->text().isEmpty() && !typedModel->isDirty());

    typedFind->reject(); QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete); assert(!typedFind);
    assert(!typedModel->isDirty());
    assert(unchanged.exec("SELECT value,typeof(money),stamp,flag,hex(payload) FROM command_typed_find WHERE id=2") && unchanged.next() && unchanged.value(0).toDouble()==1.2345678901234565 && unchanged.value(1).toString()=="real" && unchanged.value(2).toString()=="1899-12-30 06:00:00" && unchanged.value(3).isNull() && unchanged.value(4).toString()=="0102"); unchanged.finish();
    assert(mixed->executeProcedure("CloseTypedFindTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(mixed->executeProcedure("OpenTypedPasteTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    typedView=nativeTable(documentTabs->currentWidget());
    typedModel=qobject_cast<linaccess::AccessTableModel*>(typedView->model()); assert(typedModel && !typedModel->isReadOnly());
    typedView->setCurrentIndex(typedModel->index(0,1));
    const auto originalFirstNumber=typedModel->index(0,1).data(Qt::EditRole).toString();
    QApplication::clipboard()->setText("2.5\nnot-a-number");
    const auto invalidPaste=mixed->executeProcedure("PasteTableSelection",selectArguments);
    assert(invalidPaste.errorNumber==13 && !typedModel->isDirty());
    assert(typedModel->index(0,1).data(Qt::EditRole).toString()==originalFirstNumber);
    QApplication::clipboard()->setText("2.5\n3.75");
    assert(mixed->executeProcedure("PasteTableSelection",selectArguments).status==linaccess::VbaExecutionStatus::Completed && typedModel->isDirty());
    assert(typedModel->index(0,1).data(Qt::EditRole).toDouble()==2.5 && typedModel->index(1,1).data(Qt::EditRole).toDouble()==3.75);
    assert(unchanged.exec("SELECT value FROM command_typed_find WHERE id=2") && unchanged.next() && unchanged.value(0).toDouble()==1.2345678901234565); unchanged.finish();
    QApplication::clipboard()->setText("9");
    assert(mixed->executeProcedure("PasteTableSelection",selectArguments).status==linaccess::VbaExecutionStatus::Completed && typedModel->index(0,1).data(Qt::EditRole).toDouble()==9 && typedModel->index(1,1).data(Qt::EditRole).toDouble()==3.75);
    assert(mixed->executeProcedure("UndoTableText",selectArguments).status==linaccess::VbaExecutionStatus::Completed && typedModel->isDirty() && typedModel->index(0,1).data(Qt::EditRole).toDouble()==2.5 && typedModel->index(1,1).data(Qt::EditRole).toDouble()==3.75);
    typedModel->revertAll();
    QApplication::setActiveWindow(&window); typedView->setCurrentIndex(typedModel->index(0,1)); typedView->setFocus(); QApplication::processEvents();
    QApplication::clipboard()->setText("4.5\n6.75"); QTest::keyClick(typedView,Qt::Key_Insert,Qt::ShiftModifier);
    assert(typedModel->isDirty() && typedModel->index(0,1).data(Qt::EditRole).toDouble()==4.5 && typedModel->index(1,1).data(Qt::EditRole).toDouble()==6.75);
    typedModel->revertAll();
    assert(mixed->executeProcedure("CloseTypedFindTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed); QApplication::processEvents();
    assert(mixed->executeProcedure("OpenEditableTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed); QApplication::processEvents();
    const QPointer<QWidget> editablePage=documentTabs->currentWidget(); auto* editableView=nativeTable(editablePage);
    auto* editableModel=qobject_cast<linaccess::AccessTableModel*>(editableView->model()); assert(editableModel && !editableModel->isReadOnly());
    const auto callerTextBeforeKeys=mixedEditor->text();
    const auto focusEditable=[&] {
        assert(editableView->finishEditing()); QApplication::processEvents(); QApplication::setActiveWindow(&window);
        editableView->setCurrentIndex(editableModel->index(0,1)); editableView->setFocus(); assert(editableView->hasFocus());
    };
    focusEditable();
    editableView->edit(editableModel->index(0,1));
    auto* pastedEditor=qobject_cast<QLineEdit*>(QApplication::focusWidget()); assert(pastedEditor);
    pastedEditor->deselect(); pastedEditor->setCursorPosition(pastedEditor->text().size());
    QApplication::clipboard()->setText("-pasted");
    assert(mixed->executeProcedure("PasteTableSelection",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(pastedEditor->text()=="initial-pasted" && editableModel->index(0,1).data(Qt::EditRole).toString()=="initial" && !editableModel->isDirty());
    pastedEditor->setSelection(0,7);
    assert(mixed->executeProcedure("CopyTableSelection",selectArguments).status==linaccess::VbaExecutionStatus::Completed && QApplication::clipboard()->text()=="initial" && pastedEditor->text()=="initial-pasted");
    assert(mixed->executeProcedure("CutTableSelection",selectArguments).status==linaccess::VbaExecutionStatus::Completed && pastedEditor->text()=="-pasted" && !editableModel->isDirty());
    assert(mixed->executeProcedure("PasteTableSelection",selectArguments).status==linaccess::VbaExecutionStatus::Completed && pastedEditor->text()=="initial-pasted");
    assert(mixed->executeProcedure("UndoTableText",selectArguments).status==linaccess::VbaExecutionStatus::Completed && pastedEditor->text()=="-pasted" && !editableModel->isDirty());
    assert(mixed->executeProcedure("RedoTableText",selectArguments).status==linaccess::VbaExecutionStatus::Completed && pastedEditor->text()=="initial-pasted" && !editableModel->isDirty());
    QApplication::clipboard()->setText("no-selection-sentinel"); pastedEditor->deselect();
    assert(mixed->executeProcedure("CopyTableSelection",selectArguments).errorNumber==2046 && QApplication::clipboard()->text()=="no-selection-sentinel");

    assert(editableView->finishEditing() && editableModel->index(0,1).data(Qt::EditRole).toString()=="initial-pasted" && editableModel->isDirty());
    editableModel->revertAll(); focusEditable();
    const auto keyFindResult=mixed->executeProcedure("FindTableByKeys",selectArguments);
    assert(keyFindResult.status==linaccess::VbaExecutionStatus::Completed);
    QPointer<QDialog> keysFind=editableView->findChild<QDialog*>("native-table-find-dialog"); assert(keysFind && keysFind->isVisible());
    assert(keysFind->findChild<QLineEdit*>("native-table-find-text")->text()=="initial" && keysFind->findChild<QLabel*>("native-table-find-result")->text().contains("Übereinstimmung"));
    assert(!editableModel->isDirty() && mixedEditor->text()==callerTextBeforeKeys);
    assert(mixed->executeProcedure("CloseTableFindByKeys",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete); assert(!keysFind);
    focusEditable();
    bool modalFallback=false; QTimer modalWatch; modalWatch.setSingleShot(true);
    QObject::connect(&modalWatch,&QTimer::timeout,[&] { modalFallback=true; if(auto* modal=qobject_cast<QDialog*>(QApplication::activeModalWidget())) modal->reject(); }); modalWatch.start(2000);
    assert(mixed->executeProcedure("ZoomTableByKeys",selectArguments).status==linaccess::VbaExecutionStatus::Completed); modalWatch.stop();
    assert(!modalFallback && !QApplication::activeModalWidget() && !editableModel->isDirty());
    focusEditable();
    assert(mixed->executeProcedure("SendTableKeys",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(editableModel->index(0,1).data(Qt::EditRole).toString()=="key-typed" && editableModel->isDirty() && mixedEditor->text()==callerTextBeforeKeys);
    focusEditable();
    assert(mixed->executeProcedure("SendTableKeysDoCmd",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(editableModel->index(0,1).data(Qt::EditRole).toString()=="method-keys" && mixedEditor->text()==callerTextBeforeKeys);
    assert(mixed->executeProcedure("RejectTableKeySequence",selectArguments).errorNumber==3251);
    assert(mixed->executeProcedure("RejectNullTableKeys",selectArguments).errorNumber==94);
    assert(editableModel->index(0,1).data(Qt::EditRole).toString()=="method-keys" && makePreviewFormObject(*mixed)->member("Tag",{}).asText()=="docmd-table-keys");
    focusEditable();
    assert(mixed->executeProcedure("QueueTableKeys",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    window.focusDatabaseWindow(); QApplication::processEvents();
    assert(editableModel->index(0,1).data(Qt::EditRole).toString()=="method-keys" && mixedEditor->text()==callerTextBeforeKeys);
    assert(QTest::qWaitFor([&] {
        for(const auto* label:mixed->findChildren<QLabel*>()) if(label->text().contains("SendKeys: Fehler 2110")) return true;
        return false;
    },2000));
    assert(window.activateOpenTable("command_edit")==0); focusEditable();
    assert(mixed->executeProcedure("QueueTableKeys",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(QTest::qWaitFor([&] { return editableModel->index(0,1).data(Qt::EditRole).toString()=="queued-keys"; },2000));
    assert(mixedEditor->text()==callerTextBeforeKeys);
    assert(unchanged.exec("SELECT value FROM command_edit") && unchanged.next() && unchanged.value(0).toString()=="initial"); unchanged.finish();
    assert(editableView->finishEditing() && editableModel->setData(editableModel->index(0,1),"changed"));
    makePreviewFormObject(*mixed)->assign("Tag",linaccess::VbaValue::string("edit-opened"));
    assert(!editableModel->setReadOnly(true) && !editableModel->isReadOnly() && editableModel->isDirty());
    editableView->setCurrentIndex(editableModel->index(0,1));
    assert(mixed->executeProcedure("SelectTableRecord",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(mixed->executeProcedure("CopyTableSelection",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(QApplication::clipboard()->text()=="1\tchanged" && editableModel->isDirty());
    QTimer::singleShot(0,[] {
        auto* zoom=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(zoom);
        auto* editor=zoom->findChild<QPlainTextEdit*>("native-cell-zoom-text"); assert(editor && !editor->isReadOnly() && editor->toPlainText()=="changed"); editor->setPlainText("zoom-draft"); zoom->accept();
    });
    assert(mixed->executeProcedure("ZoomTableCell",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(editableModel->index(0,1).data(Qt::EditRole).toString()=="zoom-draft" && editableModel->isDirty());
    QApplication::setActiveWindow(&window); editableView->setFocus(); QApplication::processEvents();
    QTimer::singleShot(0,[] {
        auto* zoom=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(zoom);
        zoom->findChild<QPlainTextEdit*>("native-cell-zoom-text")->setPlainText("discarded zoom"); zoom->reject();
    });
    assert(mixed->executeProcedure("ZoomTableCell",selectArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(editableModel->index(0,1).data(Qt::EditRole).toString()=="zoom-draft");
    QApplication::setActiveWindow(&window); editableView->setFocus(); QApplication::processEvents();
    assert(editableModel->setData(editableModel->index(0,1),"changed"));
    assert(unchanged.exec("SELECT value FROM command_edit") && unchanged.next() && unchanged.value(0).toString()=="initial"); unchanged.finish();
    {
        AccessFormPreview initializing("table-background-init","Begin Form\nRecordSource =\"sql_editor_audit\"\nOnCurrent =\"[Event Procedure]\"\nBegin Section\nBegin TextBox\nName =\"value\"\nControlSource =\"value\"\nEnd\nEnd\nEnd\n",
            "Sub Form_Current()\nDoCmd.RunCommand acCmdSaveRecord\nMe.Tag=\"initialized\"\nEnd Sub\n",db,&window);
        assert(makePreviewFormObject(initializing)->member("Tag",{}).asText()=="initialized" && editableModel->isDirty());
        assert(unchanged.exec("SELECT value FROM command_edit") && unchanged.next() && unchanged.value(0).toString()=="initial"); unchanged.finish();
        assert(initializing.close());
    }
    QPushButton* commitButton=nullptr; for(auto* button:editablePage->findChildren<QPushButton*>()) if(button->text()=="Speichern") commitButton=button;
    assert(commitButton && commitButton->isEnabled());
    const auto saveResult=mixed->executeProcedure("SaveActiveTable",selectArguments);
    assert(saveResult.status==linaccess::VbaExecutionStatus::Completed && !editableModel->isDirty());
    assert(unchanged.exec("SELECT value FROM command_edit") && unchanged.next() && unchanged.value(0).toString()=="changed"); unchanged.finish();
    assert(makePreviewFormObject(*mixed)->member("Tag",{}).asText()=="table-saved");
    assert(editableModel->setData(editableModel->index(0,1),"application-changed"));
    assert(mixed->executeProcedure("SaveActiveTableViaApplication",selectArguments).status==linaccess::VbaExecutionStatus::Completed && !editableModel->isDirty());
    assert(unchanged.exec("SELECT value FROM command_edit") && unchanged.next() && unchanged.value(0).toString()=="application-changed"); unchanged.finish();
    assert(editableModel->setData(editableModel->index(0,1),"blocked"));
    const auto beforeCloseFailure=documentTabs->count();
    assert(mixed->executeProcedure("CloseEditableTable",selectArguments).errorNumber==3146 && documentTabs->count()==beforeCloseFailure && editableModel->isDirty());
    assert(unchanged.exec("SELECT value FROM command_edit") && unchanged.next() && unchanged.value(0).toString()=="application-changed"); unchanged.finish();
    assert(editableModel->setData(editableModel->index(0,1),"closed-by-native"));
    assert(mixed->executeProcedure("CloseEditableTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed); QApplication::processEvents();
    assert(documentTabs->count()==beforeCloseFailure-1);
    assert(unchanged.exec("SELECT value FROM command_edit") && unchanged.next() && unchanged.value(0).toString()=="closed-by-native"); unchanged.finish();
    const auto beforeUnsupported=documentTabs->count();
    const auto rejectedAppend=mixed->executeProcedure("RejectAppendTable",selectArguments);
    assert(rejectedAppend.errorNumber==3251 && documentTabs->count()==beforeUnsupported);
    assert(mixed->executeProcedure("RejectEmptyMode",selectArguments).errorNumber==3251 && documentTabs->count()==beforeUnsupported);
    assert(makePreviewFormObject(*mixed)->member("Tag",{}).asText()=="table-closed");
    assert(window.activateOpenTable("command_readonly")==0); QApplication::processEvents();
    QTimer::singleShot(0,&window,[&] {
        auto* popup=qobject_cast<QMenu*>(QApplication::activePopupWidget()); assert(popup && popup->objectName()=="native-datasheet-context-menu");
        assert(mixed->executeProcedure("CloseActiveTable",selectArguments).status==linaccess::VbaExecutionStatus::Completed && mixed->isVisible());
    });
    const auto popupPoint=readonlyView->visualRect(readonlyView->currentIndex()).center();
    QContextMenuEvent closeContext(QContextMenuEvent::Mouse,popupPoint,readonlyView->viewport()->mapToGlobal(popupPoint));
    QApplication::sendEvent(readonlyView->viewport(),&closeContext); QApplication::processEvents();
    assert(!readonlyPage && documentTabs->count()==2 && makePreviewFormObject(*mixed)->member("Tag",{}).asText()=="active-table-closed");
    assert(!readonlyDescriptor->member("IsLoaded",{}).boolean);
    assert(mixed->close()); QApplication::processEvents(); window.focusDatabaseWindow(); QApplication::processEvents();
    QTest::keyClick(explorer,Qt::Key_F6,Qt::ControlModifier|Qt::ShiftModifier); QApplication::processEvents(); assert(documentTabs->currentWidget()==secondPage && auditView->hasFocus());
    QTest::keyClick(auditView,Qt::Key_W,Qt::ControlModifier); QApplication::processEvents(); assert(documentTabs->count()==1 && documentTabs->currentWidget()==firstPage);
    table->setCurrentIndex(table->model()->index(0,1)); QApplication::setActiveWindow(&window); table->setFocus(); table->edit(table->currentIndex()); QApplication::processEvents();
    auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget()); assert(editor && table->isAncestorOf(editor)); editor->setText("saved-through-shortcut");
    auto* editMenu=window.findChild<QMenu*>("native-edit-menu"); assert(editMenu);
    const auto editAction=[&](const char* name) { auto* result=editMenu->findChild<QAction*>(QString("edit-")+name); assert(result); return result; };
    const auto refreshEdit=[&] { assert(QMetaObject::invokeMethod(editMenu,"aboutToShow",Qt::DirectConnection)); };
    editor->selectAll(); refreshEdit(); editAction("copy")->trigger(); assert(QApplication::clipboard()->text()=="saved-through-shortcut");
    refreshEdit(); editAction("cut")->trigger(); assert(editor->text().isEmpty());
    refreshEdit(); editAction("paste")->trigger(); assert(editor->text()=="saved-through-shortcut");
    refreshEdit(); editAction("undo")->trigger(); assert(editor->text().isEmpty());
    refreshEdit(); editAction("redo")->trigger(); assert(editor->text()=="saved-through-shortcut");
    editor->selectAll(); editor->setReadOnly(true); refreshEdit(); assert(editAction("copy")->isEnabled() && !editAction("cut")->isEnabled() && !editAction("paste")->isEnabled()); editor->setReadOnly(false);
    editor->setEchoMode(QLineEdit::Password); refreshEdit(); assert(!editAction("copy")->isEnabled() && !editAction("cut")->isEnabled()); editor->setEchoMode(QLineEdit::Normal);
    QTest::keyPress(editor,Qt::Key_S,Qt::ControlModifier); QTest::keyRelease(table,Qt::Key_S,Qt::ControlModifier); QApplication::processEvents();
    QSqlQuery query(db); query.prepare("SELECT value FROM shortcut_records WHERE id=?"); query.addBindValue(id); assert(query.exec() && query.next() && query.value(0).toString()=="saved-through-shortcut");
    auto* model=qobject_cast<linaccess::AccessTableModel*>(table->model()); assert(!model->isDirty());
    assert(table->currentIndex().isValid() && model->index(table->currentIndex().row(),0).data().toInt()==id);
    assert(query.exec("INSERT INTO shortcut_records VALUES(999,'m-middle')")); query.finish(); assert(model->select());
    table->sortByColumn(1,Qt::AscendingOrder);
    int clockRow=-1; for(int row=0;row<model->rowCount();++row) if(model->index(row,0).data().toInt()==id) clockRow=row;
    assert(clockRow==1); table->setCurrentIndex(model->index(clockRow,1));
    QApplication::setActiveWindow(&window); table->setFocus();
    QTest::keyClick(table,Qt::Key_Space,Qt::ShiftModifier);
    assert(table->selectionModel()->selectedIndexes().size()==model->columnCount());
    QTest::keyClick(table,Qt::Key_C,Qt::ControlModifier); assert(QApplication::clipboard()->text()==QString::number(id)+"\tsaved-through-shortcut");
    QTest::keyClick(table,Qt::Key_Space,Qt::ControlModifier);
    assert(table->selectionModel()->selectedIndexes().size()==model->rowCount());
    refreshEdit(); assert(editAction("copy")->isEnabled()); editAction("copy")->trigger();
    assert(QApplication::clipboard()->text()=="m-middle\r\nsaved-through-shortcut" && !model->isDirty());
    refreshEdit();assert(editAction("cut")->isEnabled());editAction("cut")->trigger();assert(model->isDirty() && model->canUndoBlock());refreshEdit();assert(editAction("undo")->isEnabled());editAction("undo")->trigger();assert(!model->isDirty());
    table->setCurrentIndex(model->index(0,1));table->selectionModel()->select(model->index(0,1),QItemSelectionModel::ClearAndSelect);
    const auto cutRange=window.dispatchTableCommand(189);assert(cutRange.value("handled").toBool() && cutRange.value("error").toInt()==0 && model->isDirty());assert(window.dispatchTableCommand(292).value("error").toInt()==0 && !model->isDirty());

    table->setCurrentIndex(model->index(0,1)); QApplication::clipboard()->setText("first-range\r\nsecond-range");
    refreshEdit(); assert(editAction("paste")->isEnabled()); editAction("paste")->trigger();
    assert(model->isDirty() && model->index(0,1).data().toString()=="first-range" && model->index(1,1).data().toString()=="second-range");
    refreshEdit(); assert(editAction("paste")->isEnabled());
    query.prepare("SELECT value FROM shortcut_records WHERE id=?"); query.addBindValue(id); assert(query.exec() && query.next() && query.value(0).toString()=="saved-through-shortcut"); query.finish();
    QTest::keyClick(table,Qt::Key_S,Qt::ControlModifier); QApplication::processEvents(); assert(!model->isDirty());
    assert(query.exec("SELECT COUNT(*) FROM shortcut_records WHERE value IN ('first-range','second-range')") && query.next() && query.value(0).toInt()==2); query.finish();
    assert(table->pasteSelection()); if(model->isDirty()) model->revertAll();
    table->setCurrentIndex(model->index(0,1));QApplication::clipboard()->setText("appended-range");
    const int beforeAppend=model->rowCount();const auto appended=window.dispatchTableCommand(38);
    assert(appended.value("handled").toBool() && appended.value("error").toInt()==0 && model->rowCount()==beforeAppend+1 && model->data(model->index(beforeAppend,1),Qt::EditRole).toString()=="appended-range");
    assert(model->canUndoBlock());const auto undone=window.dispatchTableCommand(292);assert(undone.value("error").toInt()==0 && model->rowCount()==beforeAppend && model->canRedoBlock());
    const auto redone=window.dispatchTableCommand(199);assert(redone.value("error").toInt()==0 && model->rowCount()==beforeAppend+1 && model->canUndoBlock());
    model->revertAll();

    // The main Edit menu invokes the same bounded append buffer as VBA.
    table->setCurrentIndex(model->index(0,1));QApplication::clipboard()->setText("menu-appended-range");
    refreshEdit();assert(editAction("paste-append")->isEnabled());editAction("paste-append")->trigger();
    assert(model->isDirty()&&model->rowCount()==beforeAppend+1&&model->data(model->index(beforeAppend,1),Qt::EditRole).toString()=="menu-appended-range");
    assert(query.exec("SELECT count(*) FROM shortcut_records")&&query.next()&&query.value(0).toInt()==beforeAppend);query.finish();
    refreshEdit();assert(editAction("undo")->isEnabled());editAction("undo")->trigger();assert(model->rowCount()==beforeAppend&&!model->isDirty());
    model->revertAll();

    QTest::keyClick(table,Qt::Key_A,Qt::ControlModifier); assert(table->selectionModel()->selectedIndexes().size()==model->rowCount()*model->columnCount());
    table->setCurrentIndex(model->index(1,1));
    const auto previous=model->index(0,1).data().toString();
    QTest::keyClick(table,Qt::Key_Apostrophe,Qt::ControlModifier);
    assert(model->index(1,1).data().toString()==previous && model->isDirty());
    assert(query.exec("SELECT COUNT(DISTINCT value) FROM shortcut_records") && query.next() && query.value(0).toInt()==2); query.finish();
    model->revertAll(); table->setCurrentIndex(model->index(clockRow,1));
    QTimer::singleShot(0,&window,[&] { auto* zoom=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(zoom); zoom->accept(); });
    const auto unchangedZoom=linaccess::nativeCellZoom(table,"line one\r\nline two",false);
    assert(unchangedZoom && !unchangedZoom->modified && unchangedZoom->text=="line one\r\nline two");
    QApplication::setActiveWindow(&window); table->setFocus();
    const auto beforeZoom=model->index(clockRow,1).data().toString();
    QTimer::singleShot(0,&window,[&] {
        auto* zoom=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(zoom && zoom->objectName()=="native-cell-zoom");
        auto* text=zoom->findChild<QPlainTextEdit*>("native-cell-zoom-text"); assert(text && text->toPlainText()==beforeZoom); text->setPlainText("cancelled zoom"); zoom->reject();
    });
    QTest::keyClick(table,Qt::Key_F2,Qt::ShiftModifier); assert(!model->isDirty() && model->index(clockRow,1).data().toString()==beforeZoom);
    QTimer::singleShot(0,&window,[&] {
        auto* zoom=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(zoom);
        zoom->findChild<QPlainTextEdit*>("native-cell-zoom-text")->setPlainText("zoom line one\nzoom line two"); zoom->accept();
    });
    QTest::keyClick(table,Qt::Key_F2,Qt::ShiftModifier); assert(model->isDirty() && model->index(clockRow,1).data().toString()=="zoom line one\nzoom line two");
    model->revertAll(); table->setCurrentIndex(model->index(clockRow,1)); QApplication::setActiveWindow(&window); table->setFocus();
    QTest::keyClick(table,Qt::Key_F2); QApplication::processEvents();
    auto* modeEditor=qobject_cast<QLineEdit*>(QApplication::focusWidget());
    assert(modeEditor && table->isAncestorOf(modeEditor));
    assert(!modeEditor->hasSelectedText() && modeEditor->cursorPosition()==modeEditor->text().size());
    QTimer::singleShot(0,&window,[&] {
        auto* zoom=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(zoom);
        zoom->findChild<QPlainTextEdit*>("native-cell-zoom-text")->setPlainText("editor zoom"); zoom->accept();
    });
    QTest::keyClick(modeEditor,Qt::Key_F2,Qt::ShiftModifier); assert(modeEditor->text()=="editor zoom" && !model->isDirty());
    QApplication::setActiveWindow(&window); modeEditor->setFocus();
    QTest::keyClick(modeEditor,Qt::Key_F2); QApplication::processEvents(); assert(QApplication::focusWidget()==table && model->isDirty());
    model->revertAll(); table->setCurrentIndex(model->index(clockRow,1));
    QTest::keyClick(table,Qt::Key_Left); assert(table->currentIndex().column()==0);
    table->setCurrentIndex(model->index(clockRow,1));
    const auto beforeDate=QDate::currentDate(); QTest::keyClick(table,Qt::Key_Semicolon,Qt::ControlModifier);
    auto* clockEditor=qobject_cast<QLineEdit*>(QApplication::focusWidget()); assert(clockEditor && table->isAncestorOf(clockEditor));
    const auto clockDate=clockEditor->text(); assert(clockDate==beforeDate.toString(Qt::ISODate) || clockDate==QDate::currentDate().toString(Qt::ISODate));
    QTest::keyPress(clockEditor,Qt::Key_S,Qt::ControlModifier); QTest::keyRelease(table,Qt::Key_S,Qt::ControlModifier); QApplication::processEvents();
    query.prepare("SELECT value FROM shortcut_records WHERE id=?"); query.addBindValue(id); assert(query.exec() && query.next() && query.value(0).toString()==clockDate); query.finish();
    assert(table->currentIndex().row()==0 && model->index(table->currentIndex().row(),0).data().toInt()==id);
    table->edit(table->currentIndex()); QApplication::processEvents(); clockEditor=qobject_cast<QLineEdit*>(QApplication::focusWidget()); assert(clockEditor);
    clockEditor->setText("prefix-suffix"); clockEditor->setSelection(7,6); QTest::keyClick(clockEditor,Qt::Key_Colon,Qt::ControlModifier|Qt::ShiftModifier);
    const auto clockTime=clockEditor->text(); assert(clockTime.startsWith("prefix-") && QTime::fromString(clockTime.mid(7),"HH:mm:ss").isValid());
    QTest::keyPress(clockEditor,Qt::Key_S,Qt::ControlModifier); QTest::keyRelease(table,Qt::Key_S,Qt::ControlModifier); QApplication::processEvents();
    query.prepare("SELECT value FROM shortcut_records WHERE id=?"); query.addBindValue(id); assert(query.exec() && query.next() && query.value(0).toString()==clockTime); query.finish();
    assert(table->currentIndex().row()==1 && model->index(table->currentIndex().row(),0).data().toInt()==id);
    assert(query.exec("DELETE FROM shortcut_records WHERE id=999")); query.finish(); assert(model->select());
    table->sortByColumn(0,Qt::AscendingOrder); table->setCurrentIndex(model->index(0,1));
    QApplication::setActiveWindow(&window); table->setFocus(); const auto originalRows=model->rowCount();
    QTest::keyClick(table,Qt::Key_Plus,Qt::ControlModifier|Qt::ShiftModifier); QApplication::processEvents();
    assert(model->rowCount()==originalRows+1 && table->currentIndex().row()==originalRows);
    assert(model->setData(model->index(originalRows,1),"keyboard-insert"));
    QTest::keyClick(table,Qt::Key_S,Qt::ControlModifier); QApplication::processEvents();
    assert(query.exec("SELECT COUNT(*) FROM shortcut_records WHERE value='keyboard-insert'") && query.next() && query.value(0).toInt()==1);
    int added=-1; for(int row=0;row<model->rowCount();++row) if(model->index(row,1).data().toString()=="keyboard-insert") added=row;
    assert(added>=0); table->setCurrentIndex(model->index(added,1));
    QTest::keyClick(table,Qt::Key_Minus,Qt::ControlModifier); QApplication::processEvents();
    QTest::keyClick(table,Qt::Key_S,Qt::ControlModifier); QApplication::processEvents();
    assert(query.exec("SELECT COUNT(*) FROM shortcut_records WHERE value='keyboard-insert'") && query.next() && query.value(0).toInt()==0);
    assert(model->rowCount()==originalRows && !model->isDirty());
    table->setCurrentIndex(model->index(0,1)); table->edit(table->currentIndex()); QApplication::processEvents();
    auto* live=qobject_cast<QLineEdit*>(QApplication::focusWidget()); assert(live && window.allowProjectClose(db.connectionName())); live->setText("unsaved-live");
    assert(!window.close() && live->isVisible() && live->text()=="unsaved-live"); QTest::keyClick(live,Qt::Key_Escape); QApplication::processEvents();
    assert(model->setData(model->index(0,1),"pending-close")); auto* tabs=window.findChild<QTabWidget*>(); assert(tabs); const auto count=tabs->count();
    QApplication::setActiveWindow(&window); table->setFocus(); QTest::keyClick(table,Qt::Key_W,Qt::ControlModifier); QApplication::processEvents();
    assert(tabs->count()==count && model->isDirty());
    assert(!window.close() && model->isDirty());
    const auto original=db.databaseName(),alternate=original+".other.linaccess"; assert(QFile::copy(original,alternate));
    openProject(window,alternate); assert(db.databaseName()==original && model->isDirty());
    const QByteArray layout="Begin Form\nRecordSource =\"shortcut_records\"\nEnd\n",code="Sub RequestQuit()\nDoCmd.Quit\nEnd Sub\n";
    auto* preview=AccessFormPreview::showDocument(linaccess::AccessDocumentKind::Form,"pending_data_quit",layout,code,db,&window); assert(preview);
    std::vector<linaccess::VbaValue> arguments; const auto quit=preview->executeProcedure("RequestQuit",arguments);
    assert(quit.status==linaccess::VbaExecutionStatus::Error && quit.errorNumber==2501 && preview->isVisible() && model->isDirty()); assert(preview->close()); QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete); QApplication::processEvents();
    const auto guardedTabs=tabs->count(); action(window,"Alle schließen")->trigger();
    assert(model->isDirty() && tabs->count()==guardedTabs);
    model->revertAll(); assert(!model->isDirty());
    QApplication::setActiveWindow(&window); table->setFocus(); QTest::keyPress(table,Qt::Key_F4,Qt::ControlModifier); QTest::keyRelease(&window,Qt::Key_F4,Qt::ControlModifier); QApplication::processEvents();
    assert(tabs->count()==count-1);
}
void exerciseQueryEditor(MainWindow& window,QSqlDatabase db) {
    QSqlQuery sql(db); assert(sql.exec("CREATE TABLE sql_editor_audit(value REAL)")); bool saved=false;
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->objectName()=="native-query-designer");
        auto* source=dialog->findChild<QPlainTextEdit*>(); auto* table=dialog->findChild<QTableView*>(); assert(source && table);
        QPushButton* run=nullptr; QPushButton* save=nullptr;
        for(auto* button:dialog->findChildren<QPushButton*>()) { if(button->text()=="Ausführen") run=button; if(button->text()=="Speichern") save=button; } assert(run && save);
        source->setPlainText("SELECT CCur('1.23455') AS money,DateDiff('d',#2/28/2024#,#3/1/2024#) AS days"); run->click();
        assert(table->model()->rowCount()==1 && table->model()->index(0,0).data().toString()=="1.2346" && table->model()->index(0,1).data().toInt()==2);
        source->setPlainText("CREATE TABLE shortcut_records(id INTEGER PRIMARY KEY,value TEXT)"); run->click();
        bool zeroRows=false; for(auto* label:dialog->findChildren<QLabel*>()) zeroRows|=label->text()=="0 Datensätze geändert"; assert(zeroRows);
        source->setPlainText("INSERT INTO shortcut_records VALUES(1,'before')"); run->click();
        source->setPlainText("INSERT INTO sql_editor_audit VALUES(CCur('1.23455'))"); run->click(); assert(table->isHidden());
        assert(sql.exec("SELECT value FROM sql_editor_audit") && sql.next() && sql.value(0).toDouble()==1.2346); sql.finish();
        source->setPlainText("PARAMETERS p Currency; SELECT p AS amount");
        QTimer::singleShot(0,dialog,[] { auto* prompt=qobject_cast<QInputDialog*>(QApplication::activeModalWidget()); assert(prompt); prompt->setTextValue("0.1"); prompt->accept(); });
        run->click(); assert(!table->isHidden() && table->model()->index(0,0).data().toString()=="0.1");
        source->setPlainText("INSERT INTO sql_editor_audit VALUES(CCur('0.2'))"); auto* name=dialog->findChild<QLineEdit*>(); assert(name); name->setText("native_editor_action"); save->click(); saved=dialog->result()==QDialog::Accepted;
    });
    action(window,"+ Abfrage")->trigger(); assert(saved);
}
void dispose() { QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete); QApplication::processEvents(); }
}

void exerciseNativeRelationDesigner() {
    using linaccess::VbaValue;
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-relation-designer-test");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery query(db);assert(query.exec("PRAGMA foreign_keys=ON"));query.finish();
    const auto database=linaccess::makeDaoDatabase(db);
    for(const auto& name:{"GuiParent","GuiChild"}) {
        auto table=database->member("CreateTableDef",{VbaValue::string(name)}).object;
        table->member("Fields",{}).object->member("Append",{table->member("CreateField",{VbaValue::string("ID"),VbaValue::integer(4)})});
        if(std::string(name)=="GuiChild") table->member("Fields",{}).object->member("Append",{table->member("CreateField",{VbaValue::string("ParentID"),VbaValue::integer(4)})});
        auto key=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;key->assign("Primary",VbaValue::logical(true));key->member("Fields",{}).object->member("Append",{key->member("CreateField",{VbaValue::string("ID")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(key)});
        database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    }
    auto child=database->member("TableDefs",{VbaValue::string("GuiChild")}).object;auto unique=child->member("CreateIndex",{VbaValue::string("ParentUnique")}).object;unique->assign("Unique",VbaValue::logical(true));unique->member("Fields",{}).object->member("Append",{unique->member("CreateField",{VbaValue::string("ParentID")})});child->member("Indexes",{}).object->member("Append",{VbaValue::reference(unique)});
    database->member("Execute",{VbaValue::string("INSERT INTO GuiParent VALUES(7)")});database->member("Execute",{VbaValue::string("INSERT INTO GuiChild VALUES(1,7)")});
    QTimer::singleShot(0,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-relation-designer");
        auto* list=dialog->findChild<QTableWidget*>("native-relation-list");assert(list && list->rowCount()==0);
        dialog->findChild<QLineEdit*>("native-relation-name")->setText("GuiForeignKey");
        dialog->findChild<QComboBox*>("native-relation-parent")->setCurrentText("GuiParent");dialog->findChild<QComboBox*>("native-relation-child")->setCurrentText("GuiChild");
        auto* fields=dialog->findChild<QTableWidget*>("native-relation-fields");assert(fields && fields->rowCount()==1);
        qobject_cast<QComboBox*>(fields->cellWidget(0,0))->setCurrentText("ID");qobject_cast<QComboBox*>(fields->cellWidget(0,1))->setCurrentText("ParentID");
        dialog->findChild<QCheckBox*>("native-relation-unique")->setChecked(true);
        assert(dialog->findChild<QCheckBox*>("native-relation-integrity")->isChecked());dialog->findChild<QCheckBox*>("native-relation-update-cascade")->setChecked(true);dialog->findChild<QCheckBox*>("native-relation-delete-cascade")->setChecked(true);
        QTimer::singleShot(0,dialog,[] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());if(box && box->windowTitle()=="Beziehung konnte nicht geändert werden") {std::cerr<<"Relation GUI error: "<<box->text().toStdString()<<"\n";box->accept();}});
        dialog->findChild<QPushButton*>("native-relation-create")->click();assert(list->rowCount()==1 && list->item(0,4)->text()=="ja" && list->item(0,5)->text()=="ja" && list->item(0,6)->text()=="ja" && list->item(0,7)->text()=="ja");
        assert(query.exec("PRAGMA foreign_key_list(GuiChild)") && query.next() && query.value(2).toString()=="GuiParent" && query.value(5).toString()=="CASCADE" && query.value(6).toString()=="CASCADE");query.finish();
        assert(query.exec("SELECT ID,ParentID FROM GuiChild") && query.next() && query.value(0).toInt()==1 && query.value(1).toInt()==7);query.finish();
        QTimer::singleShot(0,dialog,[] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box);box->button(QMessageBox::Yes)->click();});
        dialog->findChild<QPushButton*>("native-relation-delete")->click();assert(list->rowCount()==0);dialog->reject();
    });
    linaccess::editNativeRelations(nullptr,db,"GuiParent");
    assert(query.exec("PRAGMA foreign_key_list(GuiChild)") && !query.next());query.finish();
    assert(query.exec("SELECT ID,ParentID FROM GuiChild") && query.next() && query.value(0).toInt()==1 && query.value(1).toInt()==7);query.finish();
    database->member("Execute",{VbaValue::string("INSERT INTO GuiChild VALUES(2,999)")});
    db.close();
}

void exerciseScalarRelationDesigner(QWidget& owner,int type) {
    using linaccess::VbaValue;auto db=QSqlDatabase::addDatabase("QSQLITE","scalar-relation-designer-"+QString::number(type));db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);assert(sql.exec("PRAGMA foreign_keys=ON"));auto database=linaccess::makeDaoDatabase(db);
    for(const auto* name:{"Scalar UI parent","Scalar UI child"}) {auto table=database->member("CreateTableDef",{VbaValue::string(name)}).object;if(type==20)linaccess::appendDesignerDecimalField(table,"KeyValue",28,4,true);else table->member("Fields",{}).object->member("Append",{table->member("CreateField",{VbaValue::string("KeyValue"),VbaValue::integer(type)})});if(QString(name).endsWith("parent")) {auto index=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;index->assign(type==20?"Unique":"Primary",VbaValue::logical(true));index->member("Fields",{}).object->member("Append",{index->member("CreateField",{VbaValue::string("KeyValue")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(index)});}database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});if(type==20){assert(sql.prepare(QString("INSERT INTO [")+name+"] VALUES(?)"));sql.addBindValue(linaccess::sqlDecimalFieldValue(linaccess::decimalLiteral("9007199254740993.0001"),28,4));assert(sql.exec());sql.finish();}else database->member("Execute",{VbaValue::string((QString("INSERT INTO [")+name+"] VALUES("+(type==5 ? QString("1.2345") : type==6 ? QString("0.1") : QString("'2026-11-08'"))+")").toStdString())});}
    QTimer::singleShot(0,&owner,[&] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-relation-designer");dialog->findChild<QComboBox*>("native-relation-parent")->setCurrentText("Scalar UI parent");dialog->findChild<QComboBox*>("native-relation-child")->setCurrentText("Scalar UI child");dialog->findChild<QLineEdit*>("native-relation-name")->setText("Scalar UI mapping");dialog->findChild<QCheckBox*>("native-relation-update-cascade")->setChecked(true);dialog->findChild<QCheckBox*>("native-relation-delete-cascade")->setChecked(true);auto* fields=dialog->findChild<QTableWidget*>("native-relation-fields");assert(fields && fields->rowCount()==1);for(int column=0;column<2;++column) qobject_cast<QComboBox*>(fields->cellWidget(0,column))->setCurrentText("KeyValue");
        QTimer::singleShot(0,dialog,[] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());if(box && box->windowTitle()=="Beziehung konnte nicht geändert werden") {std::cerr<<"Scalar relation GUI error: "<<box->text().toStdString()<<"\n";box->accept();}});dialog->findChild<QPushButton*>("native-relation-create")->click();assert(dialog->findChild<QTableWidget*>("native-relation-list")->rowCount()==1);dialog->reject();});
    linaccess::editNativeRelations(&owner,db,"Scalar UI parent");assert(sql.exec("PRAGMA foreign_key_list('Scalar UI child')") && sql.next() && sql.value(2).toString()=="Scalar UI parent");sql.finish();if(type==20){assert(sql.prepare("UPDATE [Scalar UI parent] SET KeyValue=?"));sql.addBindValue(linaccess::sqlDecimalFieldValue(linaccess::decimalLiteral("9007199254740993.0002"),28,4));assert(sql.exec());sql.finish();}else database->member("Execute",{VbaValue::string(type==5 ? "UPDATE [Scalar UI parent] SET KeyValue=-2.3456" : type==6 ? "UPDATE [Scalar UI parent] SET KeyValue=0.2" : "UPDATE [Scalar UI parent] SET KeyValue='2026-11-09'")});assert(sql.exec("SELECT KeyValue FROM [Scalar UI child]") && sql.next() && (type==5 ? sql.value(0).toDouble()==-2.3456 : type==6 ? sql.value(0).toDouble()==static_cast<double>(0.2f) : type==20 ? sql.value(0)==linaccess::sqlDecimalFieldValue(linaccess::decimalLiteral("9007199254740993.0002"),28,4) : sql.value(0).toString()=="2026-11-09 00:00:00"));sql.finish();database->member("Execute",{VbaValue::string("DELETE FROM [Scalar UI parent]")});assert(sql.exec("SELECT COUNT(*) FROM [Scalar UI child]") && sql.next() && sql.value(0).toInt()==0);sql.finish();
}

void exerciseCalculatedTableDefaultBuffers() {
    using linaccess::VbaValue;auto db=QSqlDatabase::addDatabase("QSQLITE","calculated-default-buffers");db.setDatabaseName(":memory:");assert(db.open());auto dao=linaccess::makeDaoDatabase(db);
    auto table=dao->member("CreateTableDef",{VbaValue::string("Calculated UI rows")}).object;
    auto id=table->member("CreateField",{VbaValue::string("ID"),VbaValue::integer(4)}).object;id->assign("Attributes",VbaValue::longInteger(16));table->member("Fields",{}).object->member("Append",{VbaValue::reference(id)});
    auto qty=table->member("CreateField",{VbaValue::string("Qty"),VbaValue::integer(4)}).object;qty->assign("DefaultValue",VbaValue::string("= 3 * 7"));table->member("Fields",{}).object->member("Append",{VbaValue::reference(qty)});
    auto label=table->member("CreateField",{VbaValue::string("Label"),VbaValue::integer(10),VbaValue::longInteger(20)}).object;label->assign("DefaultValue",VbaValue::string("\"N-\" & CStr(21)"));table->member("Fields",{}).object->member("Append",{VbaValue::reference(label)});
    auto primary=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;primary->assign("Primary",VbaValue::logical(true));primary->member("Fields",{}).object->member("Append",{primary->member("CreateField",{VbaValue::string("ID")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(primary)});dao->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    {linaccess::AccessTableModel model(nullptr,db);model.setTable("Calculated UI rows");model.setEditStrategy(QSqlTableModel::OnManualSubmit);assert(model.select()&&model.insertRow(0));assert(model.record(0).value(model.fieldIndex("Qty")).toInt()==21&&model.record(0).value(model.fieldIndex("Label")).toString()=="N-21");assert(model.setData(model.index(0,model.fieldIndex("Label")),"sheet"));assert(model.submitTransactionally());}
    QSqlQuery sql(db);assert(sql.exec("SELECT Qty,Label FROM [Calculated UI rows] WHERE ID=1")&&sql.next()&&sql.value(0).toInt()==21&&sql.value(1).toString()=="sheet");sql.finish();
    const QJsonObject definition{{"table","Calculated UI rows"},{"fields",QJsonArray{"Qty","Label"}},{"vba","Sub SaveDefault()\nIf Me!Qty<>21 Or Me!Label<>\"N-21\" Then Err.Raise 5\nMe!Label=\"form\"\nDoCmd.RunCommand acCmdSaveRecord\nEnd Sub\n"}};
    const auto stored=linaccess::nativeStoredForm("Calculated buffer form",definition,db);
    AccessFormPreview form(stored.name,stored.layout,stored.code,db,nullptr,false,{},std::nullopt,0,0);form.show();QApplication::processEvents();assert(form.hasDataSource());
    assert(form.findChild<QLineEdit*>("access-control-Qty")->text()=="21");assert(form.findChild<QLineEdit*>("access-control-Label")->text()=="N-21");
    std::vector<VbaValue> args;assert(form.executeProcedure("SaveDefault",args).status==linaccess::VbaExecutionStatus::Completed);
    assert(sql.exec("SELECT Qty,Label FROM [Calculated UI rows] WHERE ID=2")&&sql.next()&&sql.value(0).toInt()==21&&sql.value(1).toString()=="form");sql.finish();assert(form.close());
}
void exerciseDateDefaultBuffers() {
    using linaccess::VbaValue;auto db=QSqlDatabase::addDatabase("QSQLITE","date-default-buffers");db.setDatabaseName(":memory:");assert(db.open());auto database=linaccess::makeDaoDatabase(db);auto table=database->member("CreateTableDef",{VbaValue::string("Date UI rows")}).object;
    auto id=table->member("CreateField",{VbaValue::string("ID"),VbaValue::integer(4)}).object;id->assign("Attributes",VbaValue::longInteger(16));table->member("Fields",{}).object->member("Append",{VbaValue::reference(id)});auto stamp=table->member("CreateField",{VbaValue::string("Moment"),VbaValue::integer(8)}).object;stamp->assign("DefaultValue",VbaValue::string("Now()"));table->member("Fields",{}).object->member("Append",{VbaValue::reference(stamp)});auto due=table->member("CreateField",{VbaValue::string("Due"),VbaValue::integer(8)}).object;due->assign("DefaultValue",VbaValue::string(R"DEFAULT(DateAdd("d",7,Date()))DEFAULT"));table->member("Fields",{}).object->member("Append",{VbaValue::reference(due)});auto review=table->member("CreateField",{VbaValue::string("Review"),VbaValue::integer(8)}).object;review->assign("DefaultValue",VbaValue::string("= Date() - 3"));table->member("Fields",{}).object->member("Append",{VbaValue::reference(review)});table->member("Fields",{}).object->member("Append",{table->member("CreateField",{VbaValue::string("Label"),VbaValue::integer(10),VbaValue::longInteger(8)})});auto primary=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;primary->assign("Primary",VbaValue::logical(true));primary->member("Fields",{}).object->member("Append",{primary->member("CreateField",{VbaValue::string("ID")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(primary)});database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    QSqlQuery sql(db);QString frozen,frozenDue,frozenReview;
    {linaccess::AccessTableModel model(nullptr,db);model.setTable("Date UI rows");model.setEditStrategy(QSqlTableModel::OnManualSubmit);assert(model.select() && model.insertRow(0));const int moment=model.fieldIndex("Moment");frozen=model.record(0).value(moment).toString();frozenDue=model.record(0).value(model.fieldIndex("Due")).toString();assert(frozenDue==QDate::currentDate().addDays(7).toString(Qt::ISODate)+" 00:00:00");frozenReview=model.record(0).value(model.fieldIndex("Review")).toString();assert(frozenReview==QDate::currentDate().addDays(-3).toString(Qt::ISODate)+" 00:00:00");assert(QDateTime::fromString(frozen,"yyyy-MM-dd HH:mm:ss").isValid() && model.record(0).isGenerated(moment));assert(model.setData(model.index(0,model.fieldIndex("Label")),"sheet"));assert(model.submitTransactionally());}
    assert(sql.exec("SELECT Moment,Due,Review FROM [Date UI rows] WHERE ID=1") && sql.next() && sql.value(0).toString()==frozen && sql.value(1).toString()==frozenDue && sql.value(2).toString()==frozenReview);sql.finish();
    const QJsonObject definition{{"table","Date UI rows"},{"fields",QJsonArray{"Moment","Due","Review","Label"}},{"vba","Sub StoreDate()\nIf IsNull(Me!Moment) Then Err.Raise 5\nIf VarType(Me!Moment)<>vbDate Then Err.Raise 5\nMe!Label=\"form\"\nDoCmd.RunCommand acCmdSaveRecord\nEnd Sub\n"}};const auto stored=linaccess::nativeStoredForm("Date buffer form",definition,db);
    AccessFormPreview form(stored.name,stored.layout,stored.code,db,nullptr,false,{},std::nullopt,0,0);form.show();QApplication::processEvents();assert(form.hasDataSource());auto* moment=form.findChild<QLineEdit*>("access-control-Moment");assert(moment && !moment->text().isEmpty());const auto formDefault=moment->text();auto* dueEditor=form.findChild<QLineEdit*>("access-control-Due");assert(dueEditor&&dueEditor->text()==QDate::currentDate().addDays(7).toString(Qt::ISODate)+" 00:00:00");const auto formDue=dueEditor->text();auto* reviewEditor=form.findChild<QLineEdit*>("access-control-Review");assert(reviewEditor&&reviewEditor->text()==QDate::currentDate().addDays(-3).toString(Qt::ISODate)+" 00:00:00");const auto formReview=reviewEditor->text();std::vector<VbaValue> arguments;const auto result=form.executeProcedure("StoreDate",arguments);if(result.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Date form: "<<result.explanation<<"\n";assert(result.status==linaccess::VbaExecutionStatus::Completed);assert(sql.exec("SELECT Moment,Due,Review FROM [Date UI rows] WHERE ID=2") && sql.next() && sql.value(0).toString()==formDefault && sql.value(1).toString()==formDue && sql.value(2).toString()==formReview);sql.finish();assert(form.close());
}

void testNativeMacros(MainWindow& window,QSqlDatabase db) {
    const QString isolatedConnection="missing-native-macro-catalog";
    {auto isolated=QSqlDatabase::addDatabase("QSQLITE",isolatedConnection);isolated.setDatabaseName(":memory:");assert(isolated.open());QSqlQuery probe(isolated);
        const auto expect=[&](int wanted){int actual=0;try{(void)linaccess::loadNativeMacro(isolated,"MissingMacro");}catch(const linaccess::VbaRuntimeError& error){actual=error.number;}assert(actual==wanted);};
        expect(2485);assert(probe.exec("SELECT COUNT(*) FROM main.sqlite_schema WHERE name='_la_objects'") && probe.next() && probe.value(0).toInt()==0);probe.finish();
        assert(probe.exec("CREATE TEMP TABLE _la_objects(kind TEXT,name TEXT,definition TEXT)"));assert(probe.exec("INSERT INTO temp._la_objects VALUES('macro','MissingMacro','{}')"));expect(2485);
        assert(probe.exec("CREATE TABLE main._la_objects(name TEXT)"));expect(3146);assert(probe.exec("DROP TABLE main._la_objects"));assert(probe.exec("CREATE TABLE main._la_objects(kind TEXT,name TEXT,definition TEXT)"));expect(2485);probe.finish();isolated.close();}
    QSqlDatabase::removeDatabase(isolatedConnection);
    using linaccess::VbaValue;QSqlQuery sql(db);assert(sql.exec("CREATE TABLE native_macro_effects(n INTEGER)"));
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-macro-designer");
        dialog->findChild<QLineEdit*>("native-macro-name")->setText("Native Macro");auto* rows=dialog->findChild<QTableWidget*>("native-macro-actions");assert(rows && rows->rowCount()==1);
        rows->item(0,1)->setText("INSERT INTO native_macro_effects VALUES(1)");rows->item(0,2)->setText("Ja");rows->item(0,4)->setText("True");dialog->findChild<QPushButton*>("native-macro-save")->click();
    });action(window,"+ Makro")->trigger();
    assert(linaccess::loadNativeMacro(db,"native macro").size()==1 && linaccess::loadNativeMacro(db,"native macro").front().condition==QString("True"));
    auto* explorer=window.findChild<QTreeWidget*>("database-explorer");bool listed=false;QTreeWidgetItem* macroItem=nullptr;
    for(int group=0;group<explorer->topLevelItemCount();++group) for(int index=0;index<explorer->topLevelItem(group)->childCount();++index) {auto* item=explorer->topLevelItem(group)->child(index);if(item->data(0,Qt::UserRole).toString()=="macro" && item->text(0)=="Native Macro") {listed=true;macroItem=item;}}
    assert(listed && macroItem);QTimer::singleShot(0,&window,[&] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-macro-designer");auto* rows=dialog->findChild<QTableWidget*>("native-macro-actions");assert(rows && rows->item(0,1)->text()=="INSERT INTO native_macro_effects VALUES(1)");dialog->reject();});QMetaObject::invokeMethod(explorer,"itemDoubleClicked",Qt::DirectConnection,Q_ARG(QTreeWidgetItem*,macroItem),Q_ARG(int,0));
    const QByteArray code=R"VBA(Sub RepeatMacro()
DoCmd.RunMacro RepeatCount:=3,MacroName:="Native Macro"
End Sub
Sub FalseExpression()
DoCmd.RunMacro "Native Macro",1,False
End Sub
Sub MissingMacro()
DoCmd.RunMacro "No Such Macro"
End Sub)VBA";
    artifact(db,"vba","MacroConditions",R"VBA(Public Function ConditionOnce() As Boolean
CurrentDb.Execute "INSERT INTO native_macro_effects VALUES(4)"
ConditionOnce=True
End Function
Public Function Prüfen() As Boolean
CurrentDb.Execute "INSERT INTO saved_macro_audit VALUES(8)"
Prüfen=True
End Function)VBA");
    AccessFormPreview form("native_macro_context","Begin Form\nBegin Section\nEnd\nEnd",code,db,&window);form.show();QApplication::processEvents();std::vector<VbaValue> args;
    assert(form.executeProcedure("RepeatMacro",args).status==linaccess::VbaExecutionStatus::Completed);
    assert(sql.exec("SELECT COUNT(*),SUM(n) FROM native_macro_effects") && sql.next() && sql.value(0).toInt()==3 && sql.value(1).toInt()==3);sql.finish();
    assert(form.executeProcedure("FalseExpression",args).status==linaccess::VbaExecutionStatus::Completed && form.executeProcedure("MissingMacro",args).errorNumber==2485);
    auto application=makePreviewApplicationObject(form);auto macros=application->member("CurrentProject",{}).object->member("AllMacros",{}).object;
    assert(macros->member("Count",{}).number==1 && macros->enumerate().size()==1);
    auto descriptor=macros->member("Item",{VbaValue::string("native macro")}).object;
    assert(descriptor->member("Name",{}).asText()=="Native Macro" && !descriptor->member("IsLoaded",{}).truthy());
    assert(application->member("SysCmd",{VbaValue::integer(10),VbaValue::integer(4),VbaValue::string("Native Macro")}).number==0);
    auto commands=makePreviewApplicationObject(form)->member("DoCmd",{}).object;
    {
        // Classic Access SaveAsText grid grammar (including continuation lines,
        // group labels and typed positional arguments). Keep this test independent
        // of any business database or proprietary macro names.
        const QByteArray header="Version =131074\r\nPublishOption =1\r\nColumnsShown =3\r\n";
        const QByteArray first=R"GRID(Begin
    Comment ="standalone macro"
End
Begin
    MacroName ="Default"
    Action ="OpenForm"
    Argument ="Grid Form"
    Argument ="0"
    Argument =""
    Argument =""
    Argument ="-1"
    Argument ="0"
End
Begin
    Action ="MoveSize"
    Argument ="240"
    Argument ="360"
    Argument ="1800"
    Argument ="960"
End
Begin
    Action ="MsgBox"
    Argument ="\"Info\"\015\012"
        "Text"
    Argument ="-1"
    Argument ="0"
End
Begin
    Action ="RunCode"
    Argument ="Prüfen () "
End
)GRID";
        const QByteArray second=R"GRID(Begin
    MacroName ="Ausführen"
    Condition ="True"
    Action ="RunSQL"
    Argument ="INSERT INTO saved_macro_audit "
        "VALUES(7)"
    Argument ="-1"
End
Begin
    Condition ="..."
    Action ="RunCode"
    Argument ="Prüfen () "
End
Begin
    Condition ="..."
    Action ="StopMacro"
End
)GRID";
        const auto source=QString::fromUtf8(header+first+second);
        QByteArray utf16("\xff\xfe",2);
        for(const auto ch:source) {utf16.append(char(ch.unicode()&255));utf16.append(char(ch.unicode()>>8));}
        const auto archive=[&](const QString& name,const QByteArray& bytes) {
            const auto id=artifact(db,"macro",name,bytes);
            QSqlQuery update(db);
            update.prepare("UPDATE main._la_access_artifacts SET format='access-saveastext' WHERE id=?");
            update.addBindValue(id);assert(update.exec());
        };
        archive("SavedGrid",utf16);
        assert(linaccess::nativeMacroCatalogName(db,"SavedGrid").isEmpty());
        QByteArray revision;
        const auto decoded=linaccess::loadNativeMacro(db,"savedgrid",&revision);
        assert(revision==utf16 && decoded.size()==4 && decoded[0].name=="OpenForm");
        assert(decoded[0].arguments[2].kind==VbaValue::Kind::Missing && decoded[0].arguments[4].number==-1);
        assert(decoded[1].name=="MoveSize" && decoded[1].arguments[3].number==960);
        assert(decoded[2].name=="MessageBox" && decoded[2].arguments[0].asText()=="\"Info\"\r\nText");
        assert(decoded[2].arguments[1].boolean && decoded[2].arguments[2].asText()=="None");
        assert(decoded[3].name=="RunCode" && decoded[3].arguments[0].asText()=="Prüfen () ");
        const auto refuse=[&](const QString& name,int wanted) {
            int error=0;
            try {commands->member("RunMacro",{VbaValue::string(name.toStdString())});}
            catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}
            assert(error==wanted);
        };
        assert(sql.exec("CREATE TABLE saved_macro_audit(n INTEGER)"));
        archive("BlockedGrid",header+second+"Begin\n    Action =\"SendKeys\"\n    Argument =\"X\"\nEnd\n");
        refuse("BlockedGrid",3251);
        refuse("SavedGrid.Unknown",2485);
        db.driver()->setProperty("la_native_autoexec_active",true);
        refuse("SavedGrid.Ausführen",2485);
        db.driver()->setProperty("la_native_autoexec_active",QVariant{});
        db.driver()->setProperty("la_reviewed_macro_name",QString("SavedGrid"));
        db.driver()->setProperty("la_reviewed_macro_source",QByteArray("different"));
        refuse("SavedGrid.Ausführen",3420);
        db.driver()->setProperty("la_reviewed_macro_name",QVariant{});
        db.driver()->setProperty("la_reviewed_macro_source",QVariant{});
        assert(sql.exec("SELECT COUNT(*) FROM saved_macro_audit") && sql.next() && sql.value(0).toInt()==0);sql.finish();
        commands->member("RunMacro",{VbaValue::string("savedgrid.ausführen")});
        assert(sql.exec("SELECT COUNT(*),SUM(n) FROM saved_macro_audit") && sql.next() &&
               sql.value(0).toInt()==2 && sql.value(1).toInt()==15);sql.finish();
        bool observed=false,blocked=false;
        for(const auto& item:linaccess::projectCapabilityReport(db)["artifacts"].toArray()) {
            const auto entry=item.toObject();
            if(entry["name"]=="SavedGrid")
                observed=entry["capability"]=="macro_syntax_accepted_runtime_unproven" &&
                         entry["execution"]=="matching_source_observed" && entry["last_source_result"]=="stopped" &&
                         entry["source_sha256"].toString()==QString::fromLatin1(QCryptographicHash::hash(utf16,QCryptographicHash::Sha256).toHex());
            if(entry["name"]=="BlockedGrid")
                blocked=entry["capability"]=="macro_definition_failed" && entry["macro_error"]==3251;
        }
        assert(observed && blocked);
        archive("SAVEDGRID",header+second);
        refuse("SavedGrid.Ausführen",3251);
        assert(sql.exec("DELETE FROM main._la_access_artifacts WHERE kind='macro' AND name IN('SavedGrid','SAVEDGRID','BlockedGrid')"));
        assert(sql.exec("DROP TABLE saved_macro_audit"));
        for(const auto& bad:QList<QByteArray>{
            header+second+"Begin\nComment =\"_AXL:<xml/>\"\nEnd\n",
            header+"Begin\nAction =\"StopMacro\"\nAction =\"Maximize\"\nEnd\n",
            header+"Begin\nAction =\"RunSQL\"\nArgument =\"=GetSQL()\"\nEnd\n",
            header+"Begin\nAction =\"StopMacro\"\n",
            header+"Begin\nAction =\"StopMacro\" extra\nEnd\n",
            header+"Begin\nCondition =\"...\"\nAction =\"StopMacro\"\nEnd\n",
            header+"Begin\nAction =\"StopMacro\"\nUnknown =\"0\"\nEnd\n"}) {
            int error=0;
            try {(void)linaccess::parseNativeMacro(linaccess::decodeAccessMacroSource(bad));}
            catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}
            assert(error==3251);
        }
    }
    const auto store=[&](const QString& name,const QJsonArray& actions) {QSqlQuery insert(db);insert.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('macro',?,?)");insert.addBindValue(name);insert.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"actions",actions}}).toJson(QJsonDocument::Compact));assert(insert.exec());};
    const QJsonObject write{{"action","RunSQL"},{"arguments",QJsonArray{"INSERT INTO native_macro_effects VALUES(2)"}}};
    store("stopped",{write,QJsonObject{{"action","StopMacro"},{"arguments",QJsonArray{}}},write});commands->member("RunMacro",{VbaValue::string("stopped"),VbaValue::integer(3)});
    assert(sql.exec("SELECT COUNT(*),SUM(n) FROM native_macro_effects") && sql.next() && sql.value(0).toInt()==4 && sql.value(1).toInt()==5);sql.finish();
    store("invalid",{write,QJsonObject{{"action","UnsupportedAction"},{"arguments",QJsonArray{}}}});
    int error=0;try {commands->member("RunMacro",{VbaValue::string("invalid")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==3251);
    store("conditional",{write,QJsonObject{{"action","RunSQL"},{"arguments",QJsonArray{"INSERT INTO native_macro_effects VALUES(3)"}},{"condition",false}}});
    error=0;try {commands->member("RunMacro",{VbaValue::string("conditional")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==13);
    store("typed_invalid",{write,QJsonObject{{"action","RunCommand"},{"arguments",QJsonArray{1.5}}}});
    error=0;try {commands->member("RunMacro",{VbaValue::string("typed_invalid")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==13);
    assert(sql.exec("SELECT COUNT(*) FROM native_macro_effects") && sql.next() && sql.value(0).toInt()==4);sql.finish();
    store("sql_failure",{write,QJsonObject{{"action","RunSQL"},{"arguments",QJsonArray{"INSERT INTO native_macro_missing VALUES(1)"}}}});
    error=0;QString description;try {commands->member("RunMacro",{VbaValue::string("sql_failure")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;description=QString::fromUtf8(failure.what());}assert(error==3078 && description.contains("Aktion 2 (RunSQL)"));
    assert(sql.exec("SELECT COUNT(*),SUM(n) FROM native_macro_effects") && sql.next() && sql.value(0).toInt()==5 && sql.value(1).toInt()==7);sql.finish();
    error=0;try {commands->member("RunMacro",{VbaValue::string("Native Macro"),VbaValue::longInteger(1001)});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==3251);
    store(QString::fromUtf8("Änderung"),{QJsonObject{{"action","RunSQL"},{"arguments",QJsonArray{"INSERT INTO native_macro_effects VALUES(3)"}}}});
    commands->member("RunMacro",{VbaValue::string("änderung")});assert(linaccess::nativeMacroCatalogName(db,QString::fromUtf8("ÄNDERUNG"))==QString::fromUtf8("Änderung"));
    store(QString::fromUtf8("ÄNDERUNG"),{write});error=0;try {commands->member("RunMacro",{VbaValue::string("änderung")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==3251);
    assert(sql.exec("SELECT COUNT(*) FROM native_macro_effects WHERE n=3") && sql.next() && sql.value(0).toInt()==1);sql.finish();
    sql.prepare("DELETE FROM _la_objects WHERE kind='macro' AND name=? COLLATE BINARY");sql.addBindValue(QString::fromUtf8("ÄNDERUNG"));assert(sql.exec());sql.finish();
    const auto effect=[](int number,const QString& condition=QString{}) {QJsonObject value{{"action","RunSQL"},{"arguments",QJsonArray{QString("INSERT INTO native_macro_effects VALUES(%1)").arg(number)}}};if(!condition.isEmpty()) value.insert("condition",condition);return value;};
    store("condition_values",{effect(5,"True"),effect(6,"False"),effect(7,"Null")});commands->member("RunMacro",{VbaValue::string("condition_values")});
    assert(sql.exec("SELECT COUNT(*) FROM native_macro_effects WHERE n=5") && sql.next() && sql.value(0).toInt()==1);sql.finish();assert(sql.exec("SELECT COUNT(*) FROM native_macro_effects WHERE n IN (6,7)") && sql.next() && sql.value(0).toInt()==0);sql.finish();
    store("condition_once",{effect(8,"ConditionOnce()")});commands->member("RunMacro",{VbaValue::string("condition_once"),VbaValue::integer(3)});
    assert(sql.exec("SELECT COUNT(*) FROM native_macro_effects WHERE n=4") && sql.next() && sql.value(0).toInt()==3);sql.finish();assert(sql.exec("SELECT COUNT(*) FROM native_macro_effects WHERE n=8") && sql.next() && sql.value(0).toInt()==3);sql.finish();
    assert(sql.exec("SELECT COUNT(*) FROM native_macro_effects") && sql.next());const int beforeSyntax=sql.value(0).toInt();sql.finish();store("condition_syntax",{write,effect(9,"(")});error=0;try {commands->member("RunMacro",{VbaValue::string("condition_syntax")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==3251);
    assert(sql.exec("SELECT COUNT(*) FROM native_macro_effects") && sql.next() && sql.value(0).toInt()==beforeSyntax);sql.finish();
    store("nested_child",{effect(10)});store("nested_parent",{QJsonObject{{"action","RunMacro"},{"arguments",QJsonArray{"nested_child",2}}},effect(11)});commands->member("RunMacro",{VbaValue::string("nested_parent")});
    assert(sql.exec("SELECT COUNT(*) FROM native_macro_effects WHERE n=10") && sql.next() && sql.value(0).toInt()==2);sql.finish();assert(sql.exec("SELECT COUNT(*) FROM native_macro_effects WHERE n=11") && sql.next() && sql.value(0).toInt()==1);sql.finish();
    store("nested_stop",{effect(12),QJsonObject{{"action","StopMacro"},{"arguments",QJsonArray{}}},effect(14)});store("nested_continue",{QJsonObject{{"action","RunMacro"},{"arguments",QJsonArray{"nested_stop",3}}},effect(13)});commands->member("RunMacro",{VbaValue::string("nested_continue")});
    assert(sql.exec("SELECT COUNT(*) FROM native_macro_effects WHERE n IN (12,13)") && sql.next() && sql.value(0).toInt()==2);sql.finish();assert(sql.exec("SELECT COUNT(*) FROM native_macro_effects WHERE n=14") && sql.next() && sql.value(0).toInt()==0);sql.finish();
    store("recursive_macro",{QJsonObject{{"action","RunMacro"},{"arguments",QJsonArray{"recursive_macro"}}}});error=0;try {commands->member("RunMacro",{VbaValue::string("recursive_macro")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==3251);commands->member("RunMacro",{VbaValue::string("condition_values")});
    assert(form.close());
    assert(sql.exec("CREATE TABLE macro_event_rows(id INTEGER PRIMARY KEY,value TEXT)"));assert(sql.exec("INSERT INTO macro_event_rows VALUES(1,'before')"));assert(sql.exec("CREATE TABLE macro_event_audit(kind TEXT)"));
    for(const auto* kind:{"load","current","click","double","change","before","after","timer","close"}) store(QStringLiteral("event_")+kind,{QJsonObject{{"action","RunSQL"},{"arguments",QJsonArray{QStringLiteral("INSERT INTO macro_event_audit VALUES('")+kind+"')"}}}});
    const QByteArray layout=R"FORM(Begin Form
RecordSource ="macro_event_rows"
OnLoad ="event_load"
OnCurrent ="event_current"
OnTimer ="event_timer"
OnClose ="event_close"
Width =5000
Begin Section
Height =1800
Begin TextBox
Name ="Value"
ControlSource ="value"
OnChange ="event_change"
BeforeUpdate ="event_before"
AfterUpdate ="event_after"
OnDblClick ="event_double"
Width =2000
Height =400
End
Begin CommandButton
Name ="Run"
OnClick ="event_click"
Top =600
Width =1800
Height =400
End
Begin CommandButton
Name ="Missing"
OnClick ="No Such Macro"
Left =2200
Top =600
Width =1800
Height =400
End
End
End)FORM";
    AccessFormPreview bound("macro_event_form",layout,{},db,&window);bound.show();QApplication::processEvents();assert(bound.hasDataSource());
    const auto observed=[&](const QString& kind) {QSqlQuery audit(db);audit.prepare("SELECT COUNT(*) FROM macro_event_audit WHERE kind=?");audit.addBindValue(kind);assert(audit.exec() && audit.next());return audit.value(0).toInt();};
    assert(observed("load")==1 && observed("current")==1);
    auto* button=bound.findChild<QPushButton*>("access-control-Run");auto* missing=bound.findChild<QPushButton*>("access-control-Missing");auto* edit=bound.findChild<QLineEdit*>("access-control-Value");assert(button && missing && edit);
    QTest::mouseClick(button,Qt::LeftButton);assert(observed("click")==1 && bound.eventResult("control:Run:Click")->status==linaccess::VbaExecutionStatus::Completed);
    QTest::mouseClick(missing,Qt::LeftButton);assert(bound.eventResult("control:Missing:Click")->errorNumber==2485);
    QTest::mouseDClick(edit,Qt::LeftButton);assert(observed("double")==1);
    edit->setFocus();QTest::keyClick(edit,Qt::Key_A,Qt::ControlModifier);QTest::keyClicks(edit,"after");assert(observed("change")>0);
    assert(sql.exec("SELECT value FROM macro_event_rows WHERE id=1") && sql.next() && sql.value(0).toString()=="before");sql.finish();
    makePreviewFormObject(bound)->assign("Dirty",VbaValue::logical(false));assert(observed("before")==1 && observed("after")==1);
    assert(sql.exec("SELECT value FROM macro_event_rows WHERE id=1") && sql.next() && sql.value(0).toString()=="after");sql.finish();
    auto* timer=bound.findChild<QTimer*>("access-form-timer");assert(timer && QMetaObject::invokeMethod(timer,"timeout",Qt::DirectConnection));assert(observed("timer")==1);
    assert(bound.close() && observed("close")==1);
    auto refused=layout;refused.replace("BeforeUpdate =\"event_before\"","BeforeUpdate =\"No Such Macro\"");
    AccessFormPreview guarded("macro_event_guarded",refused,{},db,&window);guarded.show();QApplication::processEvents();edit=guarded.findChild<QLineEdit*>("access-control-Value");assert(edit);edit->setFocus();QTest::keyClick(edit,Qt::Key_A,Qt::ControlModifier);QTest::keyClicks(edit,"refused");
    error=0;try {makePreviewFormObject(guarded)->assign("Dirty",VbaValue::logical(false));}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error && guarded.eventResult("control:Value:BeforeUpdate")->errorNumber==2485);
    assert(sql.exec("SELECT value FROM macro_event_rows WHERE id=1") && sql.next() && sql.value(0).toString()=="after");sql.finish();makePreviewFormObject(guarded)->member("Undo",{});assert(guarded.close());
    store("event_cancel",{QJsonObject{{"action","CancelEvent"},{"arguments",QJsonArray{}}}});
    auto cancelLayout=layout;cancelLayout.replace("BeforeUpdate =\"event_before\"","BeforeUpdate =\"event_cancel\"");
    AccessFormPreview validation("macro_event_cancel",cancelLayout,{},db,&window);validation.show();QApplication::processEvents();edit=validation.findChild<QLineEdit*>("access-control-Value");assert(edit);edit->setFocus();QTest::keyClick(edit,Qt::Key_A,Qt::ControlModifier);QTest::keyClicks(edit,"cancelled");
    error=0;try {makePreviewFormObject(validation)->assign("Dirty",VbaValue::logical(false));}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==2501);
    const auto cancellation=validation.eventResult("control:Value:BeforeUpdate");assert(cancellation && cancellation->status==linaccess::VbaExecutionStatus::Completed && cancellation->cancelled && !cancellation->errorNumber);
    assert(sql.exec("SELECT value FROM macro_event_rows WHERE id=1") && sql.next() && sql.value(0).toString()=="after");sql.finish();
    auto outside=makePreviewApplicationObject(validation)->member("DoCmd",{}).object;error=0;try {outside->member("CancelEvent",{});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==3251);makePreviewFormObject(validation)->member("Undo",{});assert(validation.close());
    AccessFormPreview cancelledOpen("macro_cancel_open","Begin Form\nOnOpen =\"event_cancel\"\nBegin Section\nEnd\nEnd",{},db,&window);cancelledOpen.show();QApplication::processEvents();assert(cancelledOpen.cancelledByOpen());cancelledOpen.close();
    AccessFormPreview cancelledClose("macro_cancel_close","Begin Form\nOnUnload =\"event_cancel\"\nBegin Section\nEnd\nEnd",{},db,&window);cancelledClose.show();QApplication::processEvents();assert(!cancelledClose.close() && cancelledClose.isVisible());
    assert(cancelledClose.eventResult("OnUnload")->cancelled);cancelledClose.hide();
    store("event_validate",{QJsonObject{{"action","CancelEvent"},{"arguments",QJsonArray{}},{"condition","[Value]=\"blocked\""}}});auto conditionalLayout=layout;conditionalLayout.replace("BeforeUpdate =\"event_before\"","BeforeUpdate =\"event_validate\"");
    AccessFormPreview conditional("conditional_validation",conditionalLayout,{},db,&window);conditional.show();QApplication::processEvents();edit=conditional.findChild<QLineEdit*>("access-control-Value");assert(edit);edit->setFocus();QTest::keyClick(edit,Qt::Key_A,Qt::ControlModifier);QTest::keyClicks(edit,"blocked");error=0;try {makePreviewFormObject(conditional)->assign("Dirty",VbaValue::logical(false));}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==2501 && conditional.eventResult("control:Value:BeforeUpdate")->cancelled);
    assert(sql.exec("SELECT value FROM macro_event_rows WHERE id=1") && sql.next() && sql.value(0).toString()=="after");sql.finish();edit->setFocus();QTest::keyClick(edit,Qt::Key_A,Qt::ControlModifier);QTest::keyClicks(edit,"allowed");makePreviewFormObject(conditional)->assign("Dirty",VbaValue::logical(false));assert(!conditional.eventResult("control:Value:BeforeUpdate")->cancelled);
    assert(sql.exec("SELECT value FROM macro_event_rows WHERE id=1") && sql.next() && sql.value(0).toString()=="allowed");sql.finish();assert(conditional.close());assert(sql.exec("UPDATE macro_event_rows SET value='after' WHERE id=1"));
}

void testNativeMacroDesigner(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;
    // BeforeUpdate sees Value; Undo sees the focused uncommitted Text.
    // Use the respective Access property instead of pretending that the
    // pending editor has already been committed to the record.
    linaccess::storeNativeMacro(db,"event_undo_validate",{{"version",1},{"actions",QJsonArray{QJsonObject{{"action","CancelEvent"},{"arguments",QJsonArray{}},{"condition","Me.value.Text=\"blocked\""}}}}});
    QTimer::singleShot(0,&window,[&] {
        auto* parent=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(parent && parent->objectName()=="native-form-designer");parent->findChild<QLineEdit*>("native-form-name")->setText("Authored Macro Form");parent->findChild<QComboBox*>("native-form-source")->setCurrentText("macro_event_rows");
        auto* edit=parent->findChild<QPushButton*>("native-form-event-bindings");assert(edit);
        QTimer::singleShot(0,&window,[&] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-form-event-editor");dialog->findChild<QComboBox*>("native-form-event-event")->setCurrentText("OnLoad");dialog->findChild<QComboBox*>("native-form-event-mode")->setCurrentIndex(1);dialog->findChild<QComboBox*>("native-form-event-target")->setCurrentText("event_cancel");dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Cancel)->click();});edit->click();
        QTimer::singleShot(0,&window,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-form-event-editor");auto* event=dialog->findChild<QComboBox*>("native-form-event-event");event->setCurrentText("OnLoad");assert(dialog->findChild<QComboBox*>("native-form-event-mode")->currentIndex()==0);
            dialog->findChild<QComboBox*>("native-form-event-mode")->setCurrentIndex(1);dialog->findChild<QComboBox*>("native-form-event-target")->setCurrentText("event_load");
            event->setCurrentText("OnUndo");dialog->findChild<QComboBox*>("native-form-event-mode")->setCurrentIndex(1);dialog->findChild<QComboBox*>("native-form-event-target")->setCurrentText("event_undo_validate");
            event->setCurrentText("OnError");dialog->findChild<QComboBox*>("native-form-event-mode")->setCurrentIndex(1);dialog->findChild<QComboBox*>("native-form-event-target")->setCurrentText("event_load");
            auto* fieldEvent=dialog->findChild<QComboBox*>("native-field-event-event");
            dialog->findChild<QComboBox*>("native-field-event-field")->setCurrentText("value");fieldEvent->setCurrentText("BeforeUpdate");dialog->findChild<QComboBox*>("native-field-event-mode")->setCurrentIndex(1);dialog->findChild<QComboBox*>("native-field-event-target")->setCurrentText("event_cancel");
            fieldEvent->setCurrentText("OnUndo");dialog->findChild<QComboBox*>("native-field-event-mode")->setCurrentIndex(1);dialog->findChild<QComboBox*>("native-field-event-target")->setCurrentText("event_undo_validate");dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
        });edit->click();parent->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    QSqlQuery sql(db);assert(sql.exec("SELECT definition FROM _la_objects WHERE kind='form' AND name='Authored Macro Form'") && sql.next());const auto definition=QJsonDocument::fromJson(sql.value(0).toByteArray()).object();sql.finish();
    assert(definition.value("events").toObject().value("OnLoad")=="event_load" && definition.value("field_events").toObject().value("value").toObject().value("BeforeUpdate")=="event_cancel");
    assert(definition.value("events").toObject().value("OnUndo")=="event_undo_validate"&&definition.value("field_events").toObject().value("value").toObject().value("OnUndo")=="event_undo_validate");
    assert(definition.value("events").toObject().value("OnError")=="event_load");
    const auto stored=linaccess::loadNativeStoredForm(db,"Authored Macro Form");assert(stored);const auto parsed=linaccess::parseAccessFormLayout(QString::fromUtf8(stored->layout));assert(parsed.events.value("onload")=="event_load"&&parsed.events.value("onerror")=="event_load");
    assert(sql.exec("SELECT COUNT(*) FROM macro_event_audit WHERE kind='load'") && sql.next());const int before=sql.value(0).toInt();sql.finish();
    AccessFormPreview authored(stored->name,stored->layout,stored->code,db,&window);authored.show();QApplication::processEvents();assert(sql.exec("SELECT COUNT(*) FROM macro_event_audit WHERE kind='load'") && sql.next() && sql.value(0).toInt()==before+1);sql.finish();
    auto* editor=authored.findChild<QLineEdit*>("access-control-value");assert(editor);editor->setFocus();QTest::keyClick(editor,Qt::Key_A,Qt::ControlModifier);QTest::keyClicks(editor,"designer-cancel");int error=0;try {makePreviewFormObject(authored)->assign("Dirty",VbaValue::logical(false));}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==2501 && authored.eventResult("control:value:BeforeUpdate")->cancelled);
    assert(sql.exec("SELECT value FROM macro_event_rows WHERE id=1") && sql.next() && sql.value(0).toString()=="after");sql.finish();
    auto root=makePreviewFormObject(authored);root->member("Undo",{});
    assert(authored.eventResult("OnUndo")&&!authored.eventResult("OnUndo")->cancelled&&!authored.hasUnsavedChanges());
    QApplication::setActiveWindow(&authored);editor->setFocus();QApplication::processEvents();assert(editor->hasFocus());
    editor->selectAll();QTest::keyClicks(editor,"blocked");QTest::keyClick(editor,Qt::Key_Escape);
    const auto cancelledFieldUndo=authored.eventResult("control:value:Undo");
    if(!cancelledFieldUndo||!cancelledFieldUndo->cancelled)std::cerr<<"Native field Undo event available="<<bool(cancelledFieldUndo)<<" error="<<(cancelledFieldUndo?cancelledFieldUndo->errorNumber:0)<<" draft="<<authored.hasUnsavedChanges()<<" textMatches="<<(editor->text()=="blocked")<<" focus="<<editor->hasFocus()<<"\n";
    assert(cancelledFieldUndo&&cancelledFieldUndo->cancelled&&editor->text()=="blocked"&&authored.hasUnsavedChanges());
    root->member("Undo",{});
    assert(authored.eventResult("OnUndo")->cancelled&&editor->text()=="blocked"&&authored.hasUnsavedChanges());
    editor->selectAll();QTest::keyClicks(editor,"unblocked");QTest::keyClick(editor,Qt::Key_Escape);
    assert(!authored.eventResult("control:value:Undo")->cancelled&&editor->text()=="after"&&!authored.hasUnsavedChanges());
    assert(authored.close());
    auto disabled=definition;disabled.insert("events",QJsonObject{{"OnLoad",""}});disabled.insert("field_events",QJsonObject{});disabled.insert("vba","Private Sub Form_Load()\nCurrentDb.Execute \"INSERT INTO macro_event_audit VALUES('automatic')\"\nEnd Sub");
    const auto without=linaccess::nativeStoredForm("Disabled Auto Event",disabled,db);AccessFormPreview suppressed(without.name,without.layout,without.code,db,&window);suppressed.show();QApplication::processEvents();assert(sql.exec("SELECT COUNT(*) FROM macro_event_audit WHERE kind='automatic'") && sql.next() && sql.value(0).toInt()==0);sql.finish();assert(suppressed.close());
    auto unknown=definition;unknown.insert("events",QJsonObject{{"UnknownEvent","event_load"}});error=0;try {(void)linaccess::nativeStoredForm("Unknown event",unknown,db);}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==3251);
    unknown=definition;unknown.insert("field_events",QJsonObject{{"missing",QJsonObject{{"OnClick","event_load"}}}});error=0;try {(void)linaccess::nativeStoredForm("Unknown field event",unknown,db);}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==3251);
    unknown=definition;unknown.insert("timer_interval",-1);error=0;try {(void)linaccess::nativeStoredForm("Invalid timer",unknown,db);}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==5);
}


void testNativeMacroSetValue(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;QSqlQuery sql(db);assert(sql.exec("CREATE TABLE set_value_rows(id INTEGER PRIMARY KEY,n INTEGER CHECK(n>=0))"));assert(sql.exec("INSERT INTO set_value_rows VALUES(1,10)"));assert(sql.exec("CREATE TABLE set_value_audit(n INTEGER)"));sql.finish();const auto action=[](QString name,QJsonArray args) {return QJsonObject{{"action",name},{"arguments",args}};};const auto macro=[&](QString name,QJsonArray actions) {linaccess::storeNativeMacro(db,name,{{"version",1},{"actions",actions}});};
    macro("SetValueCurrent",{action("SetValue",{"Value","Forms!SetValueForm!Value+1"}),action("SetValue",{"Me.Tag","\"from macro\""})});macro("SetValueExplicit",{action("SetValue",{"Forms!SetValueForm!Value","25"}),action("SetValue",{"Forms!SetValueForm.Visible","True"})});macro("SetValueFailure",{action("SetValue",{"Value","1/0"})});macro("SetValueNull",{action("SetValue",{"Value","Null"})});macro("SetValueCalculated",{action("SetValue",{"Calc","9"})});
    const auto source=QByteArray("Begin Form\nRecordSource =\"set_value_rows\"\nWidth =2400\nBegin Section\nHeight =1000\nBegin TextBox\nName =\"Value\"\nControlSource =\"n\"\nWidth =1800\nHeight =300\nEnd\nBegin TextBox\nName =\"Calc\"\nControlSource =\"=[n]+1\"\nTop =400\nWidth =1800\nHeight =300\nEnd\nEnd\nEnd");AccessFormPreview form("SetValueForm",source,{},db,&window);form.show();QApplication::processEvents();auto root=makePreviewFormObject(form);auto value=root->member("Controls",{VbaValue::string("Value")}).object;linaccess::NativeStandardModuleHost host(&window,db,[] {});auto commands=host.applicationObject()->member("DoCmd",{}).object;const auto stored=[&] {QSqlQuery query(db);assert(query.exec("SELECT n FROM set_value_rows WHERE id=1") && query.next());return query.value(0);};
    commands->member("RunMacro",{VbaValue::string("SetValueCurrent")});assert(value->scalarValue().number==11 && root->member("Tag",{}).asText()=="from macro" && root->member("Dirty",{}).boolean && stored().toInt()==10);root->assign("Dirty",VbaValue::logical(false));assert(stored().toInt()==11);auto formCommands=makePreviewApplicationObject(form)->member("DoCmd",{}).object;formCommands->member("RunMacro",{VbaValue::string("SetValueCurrent")});assert(value->scalarValue().number==12);root->assign("Dirty",VbaValue::logical(false));assert(stored().toInt()==12);
    root->assign("Visible",VbaValue::logical(false));window.focusDatabaseWindow();commands->member("RunMacro",{VbaValue::string("SetValueExplicit")});assert(root->member("Visible",{}).boolean && value->scalarValue().number==25);root->assign("Dirty",VbaValue::logical(false));assert(stored().toInt()==25);commands->member("SelectObject",{VbaValue::integer(2),VbaValue::string("SetValueForm"),VbaValue::logical(false)});const auto failure=[&](const char* name,int expected) {int error=0;try {commands->member("RunMacro",{VbaValue::string(name)});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}if(error!=expected) qFatal("SetValue %s: expected=%d actual=%d",name,expected,error);};failure("SetValueFailure",11);assert(value->scalarValue().number==25 && !root->member("Dirty",{}).boolean);failure("SetValueCalculated",2448);assert(value->scalarValue().number==25);commands->member("RunMacro",{VbaValue::string("SetValueNull")});assert(value->scalarValue().kind==VbaValue::Kind::Null);root->assign("Dirty",VbaValue::logical(false));assert(stored().isNull());
    const auto invalid=QJsonObject{{"version",1},{"actions",QJsonArray{action("RunSQL",{"INSERT INTO set_value_audit VALUES(1)"}),action("SetValue",{"Value","=1+"})}}};sql.prepare("INSERT INTO _la_objects VALUES('macro','SetValueInvalidPrefix',?)");sql.addBindValue(QJsonDocument(invalid).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();failure("SetValueInvalidPrefix",3251);int error=0;assert(sql.exec("SELECT COUNT(*) FROM set_value_audit") && sql.next() && sql.value(0).toInt()==0);sql.finish();error=0;try {commands->member("SetValue",{VbaValue::string("Value"),VbaValue::integer(1)});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==438);
    sql.prepare("INSERT INTO _la_objects VALUES('module','SetValueRuntimeCode',?)");sql.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"vba","Public Function CloseSetValueTarget() As Long\nApplication.DoCmd.Close acForm,\"SetValueForm\"\nCloseSetValueTarget=99\nEnd Function"}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();macro("SetValueClosedDuringExpression",{action("SetValue",{"Value","CloseSetValueTarget()"})});failure("SetValueClosedDuringExpression",2450);assert(stored().isNull());assert(sql.exec("DELETE FROM _la_objects WHERE kind='module' AND name='SetValueRuntimeCode'"));
}

void testMacroArgumentPresence(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;QSqlQuery sql(db);assert(sql.exec("CREATE TABLE macro_argument_events(n INTEGER)"));sql.prepare("INSERT INTO _la_objects VALUES('module','MacroArgumentCode',?)");sql.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"vba",R"VBA(Public Function ObserveMacroOpening() As Long
If IsNull(Forms!StandaloneOpenForm.OpenArgs) Then Err.Raise 7101
If Forms!StandaloneOpenForm.OpenArgs<>"" Then Err.Raise 7102
If Forms!StandaloneOpenForm!n<>20 Then Err.Raise 7103
CurrentDb.Execute "INSERT INTO macro_argument_events VALUES(1)"
ObserveMacroOpening=1
End Function)VBA"}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();
    const auto press=[&](QDialog* dialog,const QString& text) {for(auto* button:dialog->findChildren<QPushButton*>()) if(button->text()==text) {button->click();return;}assert(false);};
    QTimer::singleShot(0,&window,[&] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-macro-designer");dialog->findChild<QLineEdit*>("native-macro-name")->setText("OpeningArguments");auto* list=dialog->findChild<QTableWidget*>("native-macro-actions");qobject_cast<QComboBox*>(list->cellWidget(0,0))->setCurrentText("OpenForm");QTimer::singleShot(0,dialog,[] {auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-macro-argument-dialog");editor->findChild<QPlainTextEdit*>("native-macro-argument-1")->setPlainText("StandaloneOpenForm");editor->findChild<QPlainTextEdit*>("native-macro-argument-4")->setPlainText("id=2");editor->findChild<QLineEdit*>("native-macro-argument-5")->setText("2");editor->findChild<QLineEdit*>("native-macro-argument-6")->setText("1");editor->findChild<QCheckBox*>("native-macro-argument-supplied-7")->setChecked(true);assert(editor->findChild<QPlainTextEdit*>("native-macro-argument-7")->toPlainText().isEmpty());editor->accept();});dialog->findChild<QPushButton*>("native-macro-arguments")->click();list->item(0,4)->setText("True");
        dialog->findChild<QPushButton*>("native-macro-add")->click();qobject_cast<QComboBox*>(list->cellWidget(1,0))->setCurrentText("RunCode");list->item(1,1)->setText("ObserveMacroOpening()");dialog->findChild<QPushButton*>("native-macro-add")->click();qobject_cast<QComboBox*>(list->cellWidget(2,0))->setCurrentText("Close");list->item(2,1)->setText("2");list->item(2,2)->setText("StandaloneOpenForm");list->item(2,3)->setText("2");list->setCurrentCell(0,1);press(dialog,"Nach unten");press(dialog,"Nach oben");dialog->findChild<QCheckBox*>("native-macro-group-mode")->setChecked(true);dialog->findChild<QLineEdit*>("native-macro-group-name")->setText("Open");dialog->findChild<QPushButton*>("native-macro-group-add")->click();dialog->findChild<QLineEdit*>("native-macro-group-name")->setText("Other");qobject_cast<QComboBox*>(list->cellWidget(0,0))->setCurrentText("StopMacro");dialog->findChild<QComboBox*>("native-macro-group")->setCurrentIndex(0);dialog->findChild<QPushButton*>("native-macro-save")->click();assert(!dialog->isWindowModified());dialog->reject();});action(window,"+ Makro")->trigger();
    const auto definition=[&] {auto revision=linaccess::readNativeMacroRevision(db,"OpeningArguments");assert(revision);return QJsonDocument::fromJson(revision->definition.toByteArray()).object();};auto original=definition();const auto arguments=original.value("groups").toArray()[0].toObject().value("actions").toArray()[0].toObject().value("arguments").toArray();assert(arguments.size()==7 && arguments[1].isNull() && arguments[2].isNull() && arguments[6].isString() && arguments[6].toString().isEmpty());auto* explorer=window.findChild<QTreeWidget*>("database-explorer");QTreeWidgetItem* item=nullptr;for(auto* candidate:explorer->findItems("OpeningArguments",Qt::MatchExactly|Qt::MatchRecursive,0)) if(candidate->data(0,Qt::UserRole).toString()=="macro") item=candidate;assert(item);QTimer::singleShot(0,&window,[&] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());auto* list=dialog->findChild<QTableWidget*>("native-macro-actions");list->setCurrentCell(0,1);QTimer::singleShot(0,dialog,[] {auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor->findChild<QCheckBox*>("native-macro-argument-supplied-7")->isChecked() && editor->findChild<QPlainTextEdit*>("native-macro-argument-7")->toPlainText().isEmpty());editor->accept();});dialog->findChild<QPushButton*>("native-macro-arguments")->click();dialog->findChild<QPushButton*>("native-macro-save")->click();assert(!dialog->isWindowModified());dialog->reject();});QMetaObject::invokeMethod(explorer,"itemDoubleClicked",Qt::DirectConnection,Q_ARG(QTreeWidgetItem*,item),Q_ARG(int,0));assert(definition()==original);
    linaccess::NativeStandardModuleHost host(&window,db,[] {});auto commands=host.applicationObject()->member("DoCmd",{}).object;commands->member("RunMacro",{VbaValue::string("OpeningArguments.Open")});{AccessFormPreview caller("macro_argument_caller","Begin Form\nBegin Section\nEnd\nEnd",{},db,&window);caller.show();QApplication::processEvents();makePreviewApplicationObject(caller)->member("DoCmd",{}).object->member("RunMacro",{VbaValue::string("OpeningArguments.Open")});assert(caller.close());}
    const auto row=[](QString action,QJsonArray args) {return QJsonObject{{"action",action},{"arguments",args}};};const auto missing=QJsonValue(QJsonValue::Null);linaccess::storeNativeMacro(db,"LegacyArgumentDefaults",{{"version",1},{"actions",QJsonArray{row("OpenTable",{"opening_rows",missing,2}),row("GoToRecord",{0,"opening_rows",4,2}),row("RunSQL",{"INSERT INTO macro_argument_events VALUES(3)",missing}),row("Requery",{missing}),row("SelectObject",{0,"opening_rows",missing}),row("MessageBox",{"optional defaults",false,missing,"omitted type"}),row("Close",{0,"opening_rows",missing})}}});int dialogs=0;QTimer close;QObject::connect(&close,&QTimer::timeout,&window,[&] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());if(!box) return;assert(box->objectName()=="native-macro-message-box" && box->windowTitle()=="omitted type" && box->icon()==QMessageBox::NoIcon);++dialogs;box->accept();});close.start(1);commands->member("RunMacro",{VbaValue::string("LegacyArgumentDefaults")});{AccessFormPreview caller("macro_default_caller","Begin Form\nBegin Section\nEnd\nEnd",{},db,&window);caller.show();QApplication::processEvents();makePreviewApplicationObject(caller)->member("DoCmd",{}).object->member("RunMacro",{VbaValue::string("LegacyArgumentDefaults")});assert(caller.close());}close.stop();assert(dialogs==2);assert(sql.exec("SELECT COUNT(*) FROM macro_argument_events") && sql.next() && sql.value(0).toInt()==4);sql.finish();assert(sql.exec("DELETE FROM _la_objects WHERE kind='module' AND name='MacroArgumentCode'"));
}

void testStandaloneDocumentOpening(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;QSqlQuery sql(db);assert(sql.exec("CREATE TABLE opening_rows(id INTEGER PRIMARY KEY,n INTEGER)"));assert(sql.exec("INSERT INTO opening_rows VALUES(1,10),(2,20),(3,30)"));sql.finish();const auto store=[&](QString kind,QString name,QJsonObject definition) {sql.prepare("INSERT INTO _la_objects VALUES(?,?,?)");sql.addBindValue(kind);sql.addBindValue(name);sql.addBindValue(QJsonDocument(definition).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();};
    auto definition=QJsonObject{{"table","opening_rows"},{"fields",QJsonArray{"n"}},{"vba","Private Sub Form_Load()\nMe.Tag=Nz(Me.OpenArgs,\"no args\")\nEnd Sub"}};store("form","StandaloneOpenForm",definition);store("report","StandaloneOpenReport",{{"sql","SELECT id,n FROM opening_rows"},{"title","Native opening reference"}});store("module","StandaloneOpeningCode",{{"version",1},{"vba",R"VBA(Public Sub OpenStandaloneFiltered()
Application.DoCmd.OpenForm FormName:="StandaloneOpenForm",WhereCondition:="id=2",DataMode:=acFormReadOnly,WindowMode:=acHidden,OpenArgs:="module argument"
End Sub)VBA"}});
    linaccess::NativeStandardModuleHost host(&window,db,[] {});auto application=host.applicationObject();auto commands=application->member("DoCmd",{}).object;auto forms=application->member("Forms",{}).object;const auto before=forms->member("Count",{}).number;application->member("Run",{VbaValue::string("OpenStandaloneFiltered")});auto root=forms->member("Item",{VbaValue::string("StandaloneOpenForm")}).object;auto field=root->member("Controls",{VbaValue::string("n")}).object;assert(!root->member("Visible",{}).boolean && !root->member("AllowEdits",{}).boolean && root->member("Tag",{}).asText()=="module argument" && field->scalarValue().number==20);
    commands->member("OpenForm",{VbaValue::string("StandaloneOpenForm"),VbaValue::missing(),VbaValue::missing(),VbaValue::string("id=3"),VbaValue::missing(),VbaValue::integer(1)});assert(field->scalarValue().number==30 && root->member("OpenArgs",{}).asText()=="module argument");int error=0;try {commands->member("OpenForm",{VbaValue::string("StandaloneOpenForm"),VbaValue::missing(),VbaValue::missing(),VbaValue::string("id=1"),VbaValue::integer(1)});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==3251 && field->scalarValue().number==30);commands->member("Close",{VbaValue::integer(2),VbaValue::string("StandaloneOpenForm"),VbaValue::integer(2)});
    commands->member("OpenForm",{VbaValue::string("StandaloneOpenForm"),VbaValue::missing(),VbaValue::missing(),VbaValue::empty(),VbaValue::integer(0),VbaValue::integer(1),VbaValue{}});root=forms->member("Item",{VbaValue::string("StandaloneOpenForm")}).object;assert(root->member("DataEntry",{}).boolean && root->member("NewRecord",{}).number==-1 && root->member("OpenArgs",{}).kind==VbaValue::Kind::Null);root->member("Controls",{VbaValue::string("n")}).object->assign("Value",VbaValue::integer(40));root->assign("Dirty",VbaValue::logical(false));assert(sql.exec("SELECT COUNT(*) FROM opening_rows WHERE n=40") && sql.next() && sql.value(0).toInt()==1);sql.finish();commands->member("Close",{VbaValue::integer(2),VbaValue::string("StandaloneOpenForm"),VbaValue::integer(2)});
    bool waited=false;QTimer::singleShot(0,&window,[&] {auto* form=dynamic_cast<AccessFormPreview*>(QApplication::activeModalWidget());assert(form && form->documentName()=="StandaloneOpenForm");assert(makePreviewFormObject(*form)->member("OpenArgs",{}).asText()=="modal argument");waited=true;assert(form->close());});commands->member("OpenForm",{VbaValue::string("StandaloneOpenForm"),VbaValue::missing(),VbaValue::missing(),VbaValue::string("id=1"),VbaValue::integer(2),VbaValue::integer(3),VbaValue::string("modal argument")});assert(waited && forms->member("Count",{}).number==before);
    commands->member("OpenReport",{VbaValue::string("StandaloneOpenReport"),VbaValue::integer(2),VbaValue::missing(),VbaValue::string("id=2"),VbaValue::integer(1),VbaValue::string("report argument")});auto report=application->member("Reports",{VbaValue::string("StandaloneOpenReport")}).object;assert(report->member("OpenArgs",{}).asText()=="report argument");commands->member("Close",{VbaValue::integer(3),VbaValue::string("StandaloneOpenReport"),VbaValue::integer(2)});
    definition.insert("vba","Private Sub Form_Load()\nErr.Raise 7006,\"OpenSurface\",\"init marker\",\"opening.chm\",9\nEnd Sub");store("form","StandaloneOpenError",definition);error=0;try {commands->member("OpenForm",{VbaValue::string("StandaloneOpenError")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;assert(failure.source=="OpenSurface" && failure.helpFile=="opening.chm" && failure.helpContext==9);}assert(error==7006 && forms->member("Count",{}).number==before);
    artifact(db,"form","StandaloneImportedOpen","Begin Form\nOnLoad =\"[Event Procedure]\"\nBegin Section\nEnd\nEnd");artifact(db,"vba","Form_StandaloneImportedOpen","Private Sub Form_Load()\nMe.Tag=\"imported native opening\"\nEnd Sub");commands->member("OpenForm",{VbaValue::string("StandaloneImportedOpen")});assert(forms->member("Item",{VbaValue::string("StandaloneImportedOpen")}).object->member("Tag",{}).asText()=="imported native opening");commands->member("Close",{VbaValue::integer(2),VbaValue::string("StandaloneImportedOpen"),VbaValue::integer(2)});assert(sql.exec("DELETE FROM _la_objects WHERE kind='module' AND name='StandaloneOpeningCode'"));assert(sql.exec("DELETE FROM opening_rows WHERE n=40"));
}

void testStandaloneApplicationServices(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;QSqlQuery sql(db);sql.prepare("INSERT INTO _la_objects VALUES('module','StandaloneServicesCode',?)");sql.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"vba",R"VBA(Public Sub StandaloneServices()
Dim database As DAO.Database
Set database=Application.CurrentDb()
If database.OpenRecordset("SELECT Count(*) AS n FROM module_nav_rows").Fields(0).Value<>3 Then Err.Raise 5
If Application.DSum(Expr:="id",Domain:="module_nav_rows")<>6 Then Err.Raise 5
If Application.DLookup(Expr:="id",Domain:="module_nav_rows",Criteria:="id=2")<>2 Then Err.Raise 5
If Application.DCount("*","module_nav_rows")<>3 Then Err.Raise 5
If Application.DMin("id","module_nav_rows")<>1 Then Err.Raise 5
If Application.DMax("id","module_nav_rows")<>3 Then Err.Raise 5
SysCmd Action:=acSysCmdSetStatus,Argument2:="native project status"
Application.SysCmd Action:=acSysCmdInitMeter,Argument2:="native project meter",Argument3:=4
Application.SysCmd acSysCmdUpdateMeter,3
End Sub)VBA"}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();linaccess::NativeStandardModuleHost host(&window,db,[] {});auto application=host.applicationObject();application->member("Run",{VbaValue::string("StandaloneServices")});auto* meter=window.statusBar()->findChild<QProgressBar*>("access-syscmd-meter",Qt::FindDirectChildrenOnly);assert(window.statusBar()->currentMessage()=="native project meter" && meter && meter->maximum()==4 && meter->value()==3);assert(!window.findChild<QStatusBar*>("access-status-bar",Qt::FindDirectChildrenOnly));
    application->member("SysCmd",{VbaValue::integer(3)});assert(window.statusBar()->currentMessage().isEmpty() && !window.statusBar()->findChild<QProgressBar*>("access-syscmd-meter"));assert(application->member("SysCmd",{VbaValue::integer(10),VbaValue::integer(0),VbaValue::string("module_nav_rows")}).number==0);auto commands=application->member("DoCmd",{}).object;commands->member("OpenTable",{VbaValue::string("module_nav_rows")});assert(static_cast<int>(application->member("SysCmd",{VbaValue::integer(10),VbaValue::integer(0),VbaValue::string("module_nav_rows")}).number)&1);commands->member("Close",{VbaValue::integer(0),VbaValue::string("module_nav_rows")});
    class Action final : public linaccess::VbaObject {public:int reads{};bool hasScalarDefault() const override {return true;}VbaValue scalarValue() override {++reads;return VbaValue::integer(4);}VbaValue member(std::string_view,const std::vector<VbaValue>&) override {throw linaccess::VbaRuntimeError(438,"No explicit member");}};auto action=std::make_shared<Action>();application->member("SysCmd",{VbaValue::reference(action),VbaValue::string("single evaluation")});assert(action->reads==1 && window.statusBar()->currentMessage()=="single evaluation");{AccessFormPreview context("StatusActionContext","Begin Form\nBegin Section\nEnd\nEnd",{},db,&window);action->reads=0;makePreviewApplicationObject(context)->member("SysCmd",{VbaValue::reference(action),VbaValue::string("form single evaluation")});assert(action->reads==1 && window.statusBar()->currentMessage()=="form single evaluation");assert(context.close());}application->member("Echo",{VbaValue::logical(true),VbaValue::string("actual project echo status")});assert(window.statusBar()->currentMessage()=="actual project echo status");application->member("SysCmd",{VbaValue::integer(5)});assert(window.statusBar()->currentMessage().isEmpty());assert(sql.exec("DELETE FROM _la_objects WHERE kind='module' AND name='StandaloneServicesCode'"));
}

void testStandaloneFileDialog(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("native-picker-reference.txt");{QFile file(path);assert(file.open(QIODevice::WriteOnly) && file.write("native picker reference\n")>0);}
    linaccess::NativeStandardModuleHost host(&window,db,[] {});auto application=host.applicationObject();auto picker=application->member("FileDialog",{VbaValue::integer(3)}).object;picker->assign("Title",VbaValue::string("Native module file selection"));picker->assign("InitialFileName",VbaValue::string(path.toStdString()));picker->assign("AllowMultiSelect",VbaValue::logical(false));auto filters=picker->member("Filters",{}).object;filters->member("Clear",{});filters->member("Add",{VbaValue::string("Technical reference"),VbaValue::string("*.txt")});auto selected=picker->member("SelectedItems",{}).object;
    const auto choose=[&](bool accept,bool folder) {QTimer::singleShot(0,&window,[&,accept,folder] {auto* dialog=qobject_cast<QFileDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="access-file-dialog");assert(dialog->fileMode()==(folder ? QFileDialog::Directory : QFileDialog::ExistingFile));if(!accept) {dialog->reject();return;}dialog->selectFile(folder ? directory.path() : path);QMetaObject::invokeMethod(dialog,"accept",Qt::DirectConnection);});};
    choose(true,false);assert(picker->member("Show",{}).number==-1 && selected->member("Count",{}).number==1 && selected->member("Item",{VbaValue::integer(1)}).asText()==path.toStdString());choose(false,false);assert(picker->member("Show",{}).number==0 && selected->member("Count",{}).number==0);assert(application->member("FileDialog",{VbaValue::integer(4)}).object==picker);picker->assign("InitialFileName",VbaValue::string(directory.path().toStdString()));choose(true,true);assert(picker->member("Show",{}).number==-1 && selected->member("Item",{VbaValue::integer(1)}).asText()==directory.path().toStdString());
    QSqlQuery sql(db);sql.prepare("INSERT INTO _la_objects VALUES('module','StandalonePickerCode',?)");sql.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"vba",R"VBA(Public Function StandalonePick(ByVal initial As String) As String
Dim picker As Office.FileDialog
Set picker=Application.FileDialog(DialogType:=msoFileDialogFilePicker)
picker.InitialFileName=initial
picker.AllowMultiSelect=False
If picker.Show=-1 Then
StandalonePick=picker.SelectedItems(1)
End If
End Function)VBA"}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();choose(true,false);assert(application->member("Run",{VbaValue::string("StandalonePick"),VbaValue::string(path.toStdString())}).asText()==path.toStdString());choose(false,false);assert(application->member("Run",{VbaValue::string("StandalonePick"),VbaValue::string(path.toStdString())}).asText().empty());
    int error=0;try {(void)application->member("FileDialog",{VbaValue::integer(1)});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==3251);error=0;try {(void)application->member("FileDialog",{VbaValue{}});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==94);assert(sql.exec("DELETE FROM _la_objects WHERE kind='module' AND name='StandalonePickerCode'"));
}

void testProjectDocumentLifetime(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;linaccess::NativeStandardModuleHost host(&window,db,[] {});auto application=host.applicationObject();auto forms=application->member("Forms",{}).object;auto reports=application->member("Reports",{}).object;auto screen=application->member("Screen",{}).object;const auto before=forms->member("Count",{}).number;
    application.reset();const auto result=linaccess::executeVbaProcedure(R"VBA(Public Function GlobalDocumentIdentity() As Boolean
Dim first As Object
Dim second As Object
Dim display As Object
Set first=Forms
Set second=Application.Forms
Set display=Screen
GlobalDocumentIdentity=(first Is second) And (display Is Application.Screen)
End Function)VBA","GlobalDocumentIdentity",host);assert(result.status==linaccess::VbaExecutionStatus::Completed && result.typedReturnValue && result.typedReturnValue->kind==VbaValue::Kind::Boolean && result.typedReturnValue->boolean);application=host.applicationObject();assert(application->member("Forms",{}).object==forms && application->member("Reports",{}).object==reports && application->member("Screen",{}).object==screen);
    AccessFormPreview pending("LoadedUnshownDocument","Begin Form\nBegin Section\nEnd\nEnd",{},db,&window);assert(pending.isHidden() && forms->member("Count",{}).number==before+1);assert(pending.close() && forms->member("Count",{}).number==before);AccessFormPreview hidden("HiddenNavigationDocument","Begin Form\nRecordSource =\"module_nav_rows\"\nBegin Section\nEnd\nEnd",{},db,&window);hidden.show();QApplication::processEvents();hidden.hide();window.focusDatabaseWindow();assert(hidden.isHidden() && hidden.hasDataSource() && forms->member("Count",{}).number==before+1);auto root=forms->member("Item",{VbaValue::string("HiddenNavigationDocument")}).object;auto commands=application->member("DoCmd",{}).object;commands->member("GoToRecord",{VbaValue::integer(2),VbaValue::string("hiddennavigationdocument"),VbaValue::integer(4),VbaValue::integer(2)});assert(root->member("CurrentRecord",{}).number==2 && hidden.isHidden());commands->member("Close",{VbaValue::integer(2),VbaValue::string("hiddennavigationdocument"),VbaValue::integer(2)});assert(forms->member("Count",{}).number==before);int error=0;try {(void)root->member("CurrentRecord",{});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==2450);
}

void testStandaloneDocuments(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;linaccess::NativeStandardModuleHost host(&window,db,[] {});auto application=host.applicationObject();auto forms=application->member("Forms",{}).object;auto reports=application->member("Reports",{}).object;auto screen=application->member("Screen",{}).object;const auto formCount=forms->member("Count",{}).number,reportCount=reports->member("Count",{}).number;
    AccessFormPreview first("StandaloneFirstForm","Begin Form\nWidth =2400\nBegin Section\nHeight =600\nBegin TextBox\nName =\"Value\"\nWidth =1800\nHeight =300\nEnd\nEnd\nEnd",{},db,&window);first.show();AccessFormPreview hidden("StandaloneHiddenForm","Begin Form\nBegin Section\nEnd\nEnd",{},db,&window);hidden.show();QApplication::processEvents();hidden.hide();AccessFormPreview report("StandaloneReport","Begin Report\nBegin Section\nEnd\nEnd",{},db,&window);report.show();QApplication::processEvents();assert(forms->member("Count",{}).number==formCount+2 && reports->member("Count",{}).number==reportCount+1);auto firstObject=makePreviewFormObject(first);assert(application->member("Forms",{VbaValue::string("standalonefirstform")}).object==firstObject && forms->member("Item",{VbaValue::string("StandaloneHiddenForm")}).object==makePreviewFormObject(hidden));assert(forms->member("Item",{VbaValue::numeric(formCount)}).object==firstObject);assert(reports->member("Item",{VbaValue::string("StandaloneReport")}).object==makePreviewFormObject(report));
    auto commands=application->member("DoCmd",{}).object;commands->member("SelectObject",{VbaValue::integer(2),VbaValue::string("StandaloneFirstForm"),VbaValue::logical(false)});commands->member("GoToControl",{VbaValue::string("Value")});assert(screen->member("ActiveForm",{}).object==firstObject && screen->member("ActiveControl",{}).object->member("Name",{}).asText()=="Value");
    QSqlQuery sql(db);sql.prepare("INSERT INTO _la_objects VALUES('module','StandaloneDocumentCode',?)");sql.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"vba",R"VBA(Public Function StandaloneDocumentsCount() As Long
Dim document As Object
Dim count As Long
For Each document In Forms
count=count+1
Next document
For Each document In Reports
count=count+1
Next document
StandaloneDocumentsCount=count
End Function
Public Function StandaloneScreenName() As String
StandaloneScreenName=Screen.ActiveForm.Name & ":" & Screen.ActiveControl.Name
End Function
Public Function StandaloneMousePointer() As Long
Screen.MousePointer=vbHourglass
StandaloneMousePointer=Screen.MousePointer
End Function)VBA"}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();assert(application->member("Run",{VbaValue::string("StandaloneDocumentsCount")}).number==formCount+reportCount+3);assert(application->member("Run",{VbaValue::string("StandaloneScreenName")}).asText()=="StandaloneFirstForm:Value");assert(application->member("Run",{VbaValue::string("StandaloneMousePointer")}).number==11 && !QApplication::overrideCursor());
    assert(first.close());int error=0;try {(void)firstObject->member("Name",{});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==2450 && forms->member("Count",{}).number==formCount+1);assert(hidden.close() && report.close());assert(forms->member("Count",{}).number==formCount && reports->member("Count",{}).number==reportCount);window.focusDatabaseWindow();error=0;try {(void)screen->member("ActiveForm",{});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==2450);assert(sql.exec("DELETE FROM _la_objects WHERE kind='module' AND name='StandaloneDocumentCode'"));
}

void testScreenActiveReport(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;
    const QByteArray reportSource="Begin Report\nBegin Section\nHeight =600\nEnd\nEnd";
    const QByteArray formSource="Begin Form\nBegin Section\nEnd\nEnd";
    linaccess::NativeStandardModuleHost host(&window,db,[] {});
    auto application=host.applicationObject();
    auto screen=application->member("Screen",{}).object;
    auto reports=application->member("Reports",{}).object;
    auto commands=application->member("DoCmd",{}).object;
    const auto expectError=[](int expected,const auto& action) {
        int error=0;
        try { action(); }
        catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; }
        assert(error==expected);
    };
    const auto expectUnavailable=[&] {
        expectError(2450,[&] { (void)screen->member("ActiveReport",{}); });
    };
    const auto select=[&](int type,const char* name) {
        commands->member("SelectObject",{VbaValue::integer(type),VbaValue::string(name),VbaValue::logical(false)});
    };

    auto unloadSource=reportSource;
    unloadSource.replace("Begin Report\n","Begin Report\nOnUnload =\"[Event Procedure]\"\n");
    const QByteArray unloadCode=R"VBA(Sub Report_Unload(Cancel As Integer)
Dim activeReportObject As Report
On Error Resume Next
Err.Clear
Set activeReportObject=Screen.ActiveReport
If Err.Number<>2450 Then Cancel=1
End Sub)VBA";
    AccessFormPreview first("ScreenFirstReport",unloadSource,unloadCode,db,&window);
    AccessFormPreview second("ScreenSecondReport",reportSource,{},db,&window);
    AccessFormPreview form("ScreenReportController",formSource,{},db,&window);
    window.focusDatabaseWindow();
    expectUnavailable();
    first.show();
    second.show();
    form.show();
    select(2,"ScreenReportController");
    expectUnavailable();

    select(3,"ScreenFirstReport");
    auto held=screen->member("ActiveReport",{}).object;
    assert(held==reports->item("ScreenFirstReport").object && held->isNativeType("access.report"));
    expectError(450,[&] { (void)screen->member("ActiveReport",{VbaValue::integer(0)}); });
    expectError(383,[&] { screen->assign("ActiveReport",VbaValue::reference(held)); });
    const auto result=linaccess::executeVbaProcedure(R"VBA(Public Function IsActiveReport() As Boolean
Dim activeReportObject As Report
Set activeReportObject=Screen.ActiveReport
IsActiveReport=(activeReportObject Is Application.Screen.ActiveReport) And (activeReportObject Is Reports("ScreenFirstReport"))
End Function)VBA","IsActiveReport",host);
    assert(result.status==linaccess::VbaExecutionStatus::Completed && result.typedReturnValue
        && result.typedReturnValue->kind==VbaValue::Kind::Boolean && result.typedReturnValue->boolean);
    auto formScreen=makePreviewApplicationObject(form)->member("Screen",{}).object;
    assert(formScreen->member("ActiveReport",{}).object==held);
    select(3,"ScreenSecondReport");
    assert(screen->member("ActiveReport",{}).object==reports->item("ScreenSecondReport").object);
    assert(held->member("Name",{}).asText()=="ScreenFirstReport");
    assert(form.close());
    select(3,"ScreenSecondReport");
    expectError(2450,[&] { (void)formScreen->member("ActiveReport",{}); });
    assert(screen->member("ActiveReport",{}).object==reports->item("ScreenSecondReport").object);

    window.focusDatabaseWindow();
    expectUnavailable();
    first.hide();
    select(3,"ScreenSecondReport");
    second.hide();
    // Inactive reports can remain loaded while there is no active document.
    expectUnavailable();
    assert(reports->item("ScreenSecondReport").object==makePreviewFormObject(second));

    auto foreignDb=QSqlDatabase::addDatabase("QSQLITE","screen-foreign-report");
    foreignDb.setDatabaseName(":memory:");
    assert(foreignDb.open());
    {
        AccessFormPreview foreign("ScreenFirstReport",reportSource,{},foreignDb);
        foreign.show();
        QApplication::setActiveWindow(&foreign);
        linaccess::NativeStandardModuleHost foreignHost(&foreign,foreignDb,[] {});
        auto foreignScreen=foreignHost.applicationObject()->member("Screen",{}).object;
        assert(foreignScreen->member("ActiveReport",{}).object==makePreviewFormObject(foreign));
        expectUnavailable();
        assert(foreign.close());
    }
    foreignDb=QSqlDatabase();
    QSqlDatabase::removeDatabase("screen-foreign-report");

    first.show();
    select(3,"ScreenFirstReport");
    assert(first.close());
    const auto unload=first.eventResult("OnUnload");
    assert(unload && unload->status==linaccess::VbaExecutionStatus::Completed);
    expectUnavailable();
    expectError(2450,[&] { (void)held->member("Name",{}); });
    assert(second.close());
    window.focusDatabaseWindow();
    expectUnavailable();
}

void testStandaloneProjectCatalog(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;QSqlQuery sql(db);sql.prepare("INSERT INTO _la_objects VALUES('module','StandaloneCatalogCode',?)");sql.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"vba","Public Function StandaloneCatalogProbe() As Long\nDim project As Object\nSet project=CurrentProject\nStandaloneCatalogProbe=CurrentData.AllTables.Count+project.AllModules.Count\nEnd Function"}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();linaccess::NativeStandardModuleHost host(&window,db,[] {});auto application=host.applicationObject();auto project=application->member("CurrentProject",{}).object;auto data=application->member("CurrentData",{}).object;assert(project && data && project==application->member("CurrentProject",{}).object && data==application->member("CurrentData",{}).object);auto modules=project->member("AllModules",{}).object;auto tables=data->member("AllTables",{}).object;const auto count=modules->member("Count",{}).number+tables->member("Count",{}).number;assert(count>0 && application->member("Run",{VbaValue::string("StandaloneCatalogProbe")}).number==count);auto descriptor=modules->member("Item",{VbaValue::string("standalonecatalogcode")}).object;assert(descriptor->member("Name",{}).asText()=="StandaloneCatalogCode");assert(tables->member("Item",{VbaValue::string("module_find_rows")}).object->member("Name",{}).asText()=="module_find_rows");
    {AccessFormPreview form("StandaloneCatalogIdentity","Begin Form\nBegin Section\nEnd\nEnd",{},db,&window);form.show();QApplication::processEvents();auto formApplication=makePreviewApplicationObject(form);assert(formApplication->member("CurrentProject",{}).object==project && formApplication->member("CurrentData",{}).object==data);assert(form.close());}assert(modules->member("Count",{}).number+tables->member("Count",{}).number==count);
    int error=0;try {(void)application->member("CurrentProject",{VbaValue::integer(1)});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==450);error=0;try {project->assign("Name",VbaValue::string("renamed"));}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==438);assert(sql.exec("DELETE FROM _la_objects WHERE kind='module' AND name='StandaloneCatalogCode'"));assert(modules->member("Count",{}).number+tables->member("Count",{}).number==count-1);
}

void testModuleUiCommands(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;QSqlQuery sql(db);sql.prepare("INSERT INTO _la_objects VALUES('module','UiExecutionModule',?)");sql.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"vba",R"VBA(Public Function UiCursorNested() As Long
UiCursorNested=MsgBox("module cursor",vbOKOnly)
End Function
Public Function UiCursor() As Long
Application.DoCmd.Hourglass HourglassOn:=True
UiCursor=Application.Run("UiCursorNested")
End Function
Public Function UiCursorFail() As Long
Application.DoCmd.Hourglass True
Err.Raise 7004,"UiExecutionModule","cursor failure"
End Function
Public Function UiCursorCheck() As Long
UiCursorCheck=MsgBox("macro cursor",vbOKOnly)
End Function
Public Sub UiSelectFocus()
Application.DoCmd.GoToControl ControlName:="[Value]"
End Sub)VBA"}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();
    linaccess::NativeStandardModuleHost host(&window,db,[] {});auto application=host.applicationObject();auto commands=application->member("DoCmd",{}).object;int seen=0;QTimer probe;QObject::connect(&probe,&QTimer::timeout,&window,[&] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());if(!box) return;assert((box->text()=="module cursor" || box->text()=="macro cursor" || box->text()=="macro cursor after") && linaccess::nativeBusyCursorOnTop());++seen;box->accept();});probe.start(1);
    assert(application->member("Run",{VbaValue::string("UiCursor")}).number==1 && !QApplication::overrideCursor());int error=0;try {application->member("Run",{VbaValue::string("UiCursorFail")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==7004 && !QApplication::overrideCursor());
    AccessFormPreview form("UiExecutionForm","Begin Form\nWidth =2400\nBegin Section\nHeight =600\nBegin TextBox\nName =\"Value\"\nWidth =1800\nHeight =300\nEnd\nEnd\nEnd",{},db,&window);form.show();QApplication::processEvents();auto* editor=form.findChild<QLineEdit*>("access-control-Value");assert(editor);editor->setText("focus text");application->member("Run",{VbaValue::string("UiSelectFocus")});assert(editor->hasFocus() && editor->selectedText()=="focus text");
    const auto action=[](QString name,QJsonArray arguments=QJsonArray{}) {return QJsonObject{{"action",name},{"arguments",arguments}};};linaccess::storeNativeMacro(db,"UiCursorMacro",{{"version",1},{"actions",QJsonArray{action("GoToControl",{"[Value]"}),action("Hourglass",{true}),action("RunCode",{"UiCursorCheck()"}),action("MessageBox",{"macro cursor after",false}),action("StopMacro")}}});commands->member("RunMacro",{VbaValue::string("UiCursorMacro")});assert(!QApplication::overrideCursor());makePreviewApplicationObject(form)->member("DoCmd",{}).object->member("RunMacro",{VbaValue::string("UiCursorMacro")});assert(!QApplication::overrideCursor());probe.stop();assert(seen==5);
    commands->member("Hourglass",{VbaValue::logical(true)});assert(linaccess::nativeBusyCursorOnTop());commands->member("Hourglass",{VbaValue::logical(false)});assert(!QApplication::overrideCursor());QApplication::setOverrideCursor(Qt::CrossCursor);error=0;try {commands->member("Hourglass",{VbaValue::logical(true)});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==3251 && QApplication::overrideCursor()->shape()==Qt::CrossCursor);QApplication::restoreOverrideCursor();assert(form.close());window.focusDatabaseWindow();error=0;try {commands->member("GoToControl",{VbaValue::string("Value")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==2046);assert(sql.exec("DELETE FROM _la_objects WHERE kind='module' AND name='UiExecutionModule'"));
}

void testModuleFindRecord(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;QSqlQuery sql(db);assert(sql.exec("CREATE TABLE module_find_rows(id INTEGER PRIMARY KEY,value TEXT,money CURRENCY_REAL)"));assert(sql.exec("INSERT INTO module_find_rows VALUES(1,'Alpha',1.2345),(2,'needle',2.0),(3,'needle',3.0)"));sql.finish();
    QTimer::singleShot(0,&window,[&] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-macro-designer");dialog->findChild<QLineEdit*>("native-macro-name")->setText("FindArguments");auto* list=dialog->findChild<QTableWidget*>("native-macro-actions");qobject_cast<QComboBox*>(list->cellWidget(0,0))->setCurrentText("FindRecord");QTimer::singleShot(0,dialog,[] {auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-macro-argument-dialog");editor->findChild<QPlainTextEdit*>("native-macro-argument-1")->setPlainText("needle");const QStringList options{"","Nein","2","Nein","0","Nein"};for(int index=0;index<options.size();++index) editor->findChild<QLineEdit*>("native-macro-argument-"+QString::number(index+2))->setText(options[index]);editor->accept();});dialog->findChild<QPushButton*>("native-macro-arguments")->click();dialog->findChild<QPushButton*>("native-macro-save")->click();assert(!dialog->isWindowModified());dialog->reject();});action(window,"+ Makro")->trigger();
    auto revision=linaccess::readNativeMacroRevision(db,"FindArguments");assert(revision);const auto args=QJsonDocument::fromJson(revision->definition.toByteArray()).object().value("actions").toArray()[0].toObject().value("arguments").toArray();assert(args.size()==7 && args[1].isNull() && args[6]==false);
    linaccess::NativeStandardModuleHost host(&window,db,[] {});auto application=host.applicationObject();auto commands=application->member("DoCmd",{}).object;commands->member("OpenTable",{VbaValue::string("module_find_rows")});auto* tabs=window.findChild<QTabWidget*>();const auto view=[&] {auto* table=tabs->currentWidget()->findChild<QTableView*>();assert(table);return table;};assert(view()->currentIndex().isValid());view()->sortByColumn(0,Qt::AscendingOrder);view()->setCurrentIndex(view()->model()->index(0,0));
    commands->member("FindRecord",{VbaValue::integer(3)});assert(view()->currentIndex().row()==2);view()->setCurrentIndex(view()->model()->index(0,1));commands->member("FindRecord",{VbaValue::string("need*")});assert(view()->currentIndex().row()==1);commands->member("FindRecord",{VbaValue::string("needle"),VbaValue::missing(),VbaValue::missing(),VbaValue::missing(),VbaValue::missing(),VbaValue::missing(),VbaValue::logical(false)});assert(view()->currentIndex().row()==2);
    view()->setCurrentIndex(view()->model()->index(2,2));commands->member("FindRecord",{VbaValue::currency(12345)});assert(view()->currentIndex().row()==0);view()->setCurrentIndex(view()->model()->index(0,0));commands->member("RunMacro",{VbaValue::string("FindArguments")});assert(view()->currentIndex().row()==1 && view()->currentIndex().column()==1);
    int error=0;try {commands->member("FindRecord",{VbaValue::string("[invalid")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==93 && view()->currentIndex().row()==1);error=0;try {commands->member("FindRecord",{VbaValue{}});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==94 && view()->currentIndex().row()==1);const auto findNextResult=linaccess::executeVbaProcedure("Sub FindAgain()\nDoCmd.FindNext\nEnd Sub","FindAgain",host);assert(findNextResult.status==linaccess::VbaExecutionStatus::Completed&&view()->currentIndex().row()==2&&view()->currentIndex().column()==1);error=0;try{commands->member("FindNext",{VbaValue::integer(1)});}catch(const linaccess::VbaRuntimeError& failure){error=failure.number;}assert(error==450&&view()->currentIndex().row()==2);
    auto database=linaccess::makeDaoDatabase(db);database->member("CreateQueryDef",{VbaValue::string("ModuleFindQuery"),VbaValue::string("SELECT id,value FROM module_find_rows ORDER BY id DESC")});commands->member("OpenQuery",{VbaValue::string("ModuleFindQuery"),VbaValue::integer(0),VbaValue::integer(2)});error=0;try{commands->member("FindNext",{});}catch(const linaccess::VbaRuntimeError& failure){error=failure.number;}assert(error==2046&&!QApplication::activeModalWidget());commands->member("FindRecord",{VbaValue::integer(1)});assert(view()->currentIndex().row()==2);
    sql.prepare("INSERT INTO _la_objects VALUES('module','ModuleFindProcedure',?)");sql.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"vba","Public Sub FindNamed()\nApplication.DoCmd.FindRecord FindWhat:=\"Alpha\",OnlyCurrentField:=acAll,FindFirst:=True\nEnd Sub"}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();application->member("Run",{VbaValue::string("FindNamed")});assert(view()->currentIndex().row()==2 && view()->currentIndex().column()==1);commands->member("FindRecord",{VbaValue::string("needle")});assert(view()->currentIndex().row()==0&&view()->currentIndex().column()==1);commands->member("FindNext",{});assert(view()->currentIndex().row()==1&&view()->currentIndex().column()==1);
    AccessFormPreview form("ModuleFindForm","Begin Form\nRecordSource =\"module_find_rows\"\nBeforeUpdate =\"[Event Procedure]\"\nBegin Section\nBegin TextBox\nName =\"Value\"\nControlSource =\"value\"\nWidth =1800\nHeight =300\nEnd\nEnd\nEnd","Private Sub Form_BeforeUpdate(Cancel As Integer)\nIf Me.Tag=\"deny\" Then Cancel=True\nEnd Sub",db,&window);form.show();QApplication::processEvents();auto root=makePreviewFormObject(form);assert(form.hasDataSource());commands->member("RunMacro",{VbaValue::string("FindArguments")});assert(root->member("CurrentRecord",{}).number==2);auto formCommands=makePreviewApplicationObject(form)->member("DoCmd",{}).object;root->assign("Tag",VbaValue::string("deny"));root->member("Controls",{VbaValue::string("Value")}).object->assign("Value",VbaValue::string("draft"));assert(root->member("Dirty",{}).truthy());error=0;try{formCommands->member("FindNext",{});}catch(const linaccess::VbaRuntimeError& failure){error=failure.number;}assert(error==2501&&root->member("CurrentRecord",{}).number==2&&root->member("Dirty",{}).truthy());assert(sql.exec("SELECT value FROM module_find_rows WHERE id=2")&&sql.next()&&sql.value(0).toString()=="needle");sql.finish();root->member("Undo",{});root->assign("Tag",VbaValue::string("allow"));linaccess::storeNativeMacro(db,"FindNextMacro",{{"version",1},{"actions",QJsonArray{QJsonObject{{"action","FindNext"},{"arguments",QJsonArray{}}}}}});makePreviewApplicationObject(form)->member("DoCmd",{}).object->member("RunMacro",{VbaValue::string("FindNextMacro")});assert(root->member("CurrentRecord",{}).number==3);assert(form.close());commands->member("Close",{VbaValue::integer(1),VbaValue::string("ModuleFindQuery")});commands->member("Close",{VbaValue::integer(0),VbaValue::string("module_find_rows")});assert(sql.exec("DELETE FROM _la_objects WHERE kind='module' AND name='ModuleFindProcedure'"));
}

void testClassicMacroDataActions(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;QSqlQuery sql(db);assert(sql.exec("CREATE TABLE classic_find_rows(id INTEGER PRIMARY KEY,left_value TEXT,right_value TEXT)"));assert(sql.exec("INSERT INTO classic_find_rows VALUES(1,'match','other'),(2,'match','not-match'),(3,'different','match')"));sql.finish();
    const QByteArray header="Version =131074\nColumnsShown =0\n";
    const auto archive=[&](const QString& name,const QByteArray& body){const int id=artifact(db,"macro",name,header+body);sql.prepare("UPDATE main._la_access_artifacts SET format='access-saveastext' WHERE id=?");sql.addBindValue(id);assert(sql.exec());sql.finish();return id;};
    const int nextId=archive("ClassicFindNextSample","Begin\nAction =\"FindNext\"\nEnd\n"),focusId=archive("ClassicFocusFindSample","Begin\nAction =\"GoToControl\"\nArgument =\"RightValue\"\nEnd\nBegin\nAction =\"FindNext\"\nEnd\n");
    const QByteArray layout=R"FORM(Begin Form
RecordSource ="classic_find_rows"
Width =4200
Begin Section
Height =900
Begin TextBox
Name ="LeftValue"
ControlSource ="left_value"
Width =1800
Height =300
End
Begin TextBox
Name ="RightValue"
ControlSource ="right_value"
Left =1900
Width =1800
Height =300
End
Begin CommandButton
Name ="FocusNext"
Caption ="Next"
OnClick ="ClassicFocusFindSample"
Top =400
Width =1500
Height =300
End
End
End
)FORM";
    {AccessFormPreview form("Classic FindNext",layout,{},db,&window);form.show();QApplication::setActiveWindow(&form);QApplication::processEvents();auto root=makePreviewFormObject(form),commands=makePreviewApplicationObject(form)->member("DoCmd",{}).object;auto* left=form.findChild<QLineEdit*>("access-control-LeftValue");auto* right=form.findChild<QLineEdit*>("access-control-RightValue");auto* button=form.findChild<QPushButton*>("access-control-FocusNext");assert(left&&right&&button);
    const auto start=[&]{left->setFocus();QApplication::processEvents();commands->member("FindRecord",{VbaValue::string("match")});assert(root->member("CurrentRecord",{}).asNumber()==1&&left->hasFocus());};
    start();commands->member("RunMacro",{VbaValue::string("ClassicFindNextSample")});assert(root->member("CurrentRecord",{}).asNumber()==2&&left->hasFocus());
    start();QTest::mouseClick(button,Qt::LeftButton);QApplication::processEvents();const auto result=form.eventResult("control:FocusNext:Click");assert(result&&result->status==VbaExecutionStatus::Completed);assert(root->member("CurrentRecord",{}).asNumber()==2&&right->hasFocus());assert(form.close());}
    auto database=makeDaoDatabase(db);for(const char* tableName:{"ClassicTransferSource","ClassicTransferTarget"}){auto table=database->member("CreateTableDef",{VbaValue::string(tableName)}).object;auto col=table->member("CreateField",{VbaValue::string("Number"),VbaValue::integer(4)}).object;table->member("Fields",{}).object->member("Append",{VbaValue::reference(col)});database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});}
    assert(sql.exec("INSERT INTO ClassicTransferSource VALUES(17),(42)"));sql.finish();QTemporaryDir tmp;assert(tmp.isValid());const auto path=tmp.filePath("classic.csv");const auto body=[&](int mode,const char* table){return QByteArray("Begin\nAction =\"TransferText\"\nArgument =\"")+QByteArray::number(mode)+"\"\nArgument =\"\"\nArgument =\""+table+"\"\nArgument =\""+path.toUtf8()+"\"\nArgument =\"-1\"\nArgument =\"\"\nArgument =\"65001\"\nEnd\n";};
    const auto exportId=archive("ClassicCsvExportSample",body(2,"ClassicTransferSource")),importId=archive("ClassicCsvImportSample",body(0,"ClassicTransferTarget"));NativeStandardModuleHost host(&window,db,[]{});auto cmd=host.applicationObject()->member("DoCmd",{}).object;cmd->member("RunMacro",{VbaValue::string("ClassicCsvExportSample")});assert(QFileInfo(path).size()>0);cmd->member("RunMacro",{VbaValue::string("ClassicCsvImportSample")});assert(sql.exec("SELECT count(*),sum(Number) FROM ClassicTransferTarget")&&sql.next()&&sql.value(0).toInt()==2&&sql.value(1).toInt()==59);sql.finish();
    for(int id:{nextId,focusId,exportId,importId}){sql.prepare("DELETE FROM main._la_access_artifacts WHERE id=?");sql.addBindValue(id);assert(sql.exec());sql.finish();}assert(sql.exec("DROP TABLE classic_find_rows"));sql.finish();
    for(const char* tableName:{"ClassicTransferSource","ClassicTransferTarget"})database->member("TableDefs",{}).object->member("Delete",{VbaValue::string(tableName)});
}

void testModuleRecordNavigation(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;QSqlQuery sql(db);assert(sql.exec("CREATE TABLE module_nav_rows(id INTEGER PRIMARY KEY)"));assert(sql.exec("INSERT INTO module_nav_rows VALUES(1),(2),(3)"));sql.finish();auto database=linaccess::makeDaoDatabase(db);database->member("CreateQueryDef",{VbaValue::string("ModuleNavigationQuery"),VbaValue::string("SELECT id FROM module_nav_rows ORDER BY id DESC")});
    linaccess::NativeStandardModuleHost host(&window,db,[] {});auto application=host.applicationObject();auto commands=application->member("DoCmd",{}).object;commands->member("OpenTable",{VbaValue::string("module_nav_rows")});auto* tabs=window.findChild<QTabWidget*>();const auto currentRow=[&] {auto* view=tabs->currentWidget()->findChild<QTableView*>();assert(view);return view->currentIndex().row();};
    commands->member("GoToRecord",{VbaValue::integer(0),VbaValue::string("MODULE_NAV_ROWS"),VbaValue::integer(4),VbaValue::integer(3)});assert(currentRow()==2);commands->member("GoToRecord",{VbaValue::missing(),VbaValue::missing(),VbaValue::integer(2)});assert(currentRow()==0);commands->member("GoToRecord",{});assert(currentRow()==1);
    int error=0;try {commands->member("GoToRecord",{VbaValue::integer(0),VbaValue::string("module_nav_rows"),VbaValue::integer(4),VbaValue::integer(0)});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==2105 && currentRow()==1);
    commands->member("OpenQuery",{VbaValue::string("ModuleNavigationQuery"),VbaValue::integer(0),VbaValue::integer(2)});commands->member("GoToRecord",{VbaValue::integer(1),VbaValue::string("modulenavigationquery"),VbaValue::integer(3)});assert(currentRow()==2);commands->member("GoToRecord",{VbaValue::missing(),VbaValue::missing(),VbaValue::integer(0)});assert(currentRow()==1);
    sql.prepare("INSERT INTO _la_objects VALUES('module','NavigationProcedure',?)");sql.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"vba","Public Sub NavigateNamed()\nApplication.DoCmd.GoToRecord ObjectType:=acDataTable,ObjectName:=\"module_nav_rows\",Record:=acGoTo,Offset:=3\nEnd Sub"}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();application->member("Run",{VbaValue::string("NavigateNamed")});assert(currentRow()==2);
    const auto definition=QJsonObject{{"version",1},{"actions",QJsonArray{QJsonObject{{"action","GoToRecord"},{"arguments",QJsonArray{QJsonValue::Null,QJsonValue::Null,4,2}}}}}};linaccess::storeNativeMacro(db,"NavigateMacro",definition);commands->member("RunMacro",{VbaValue::string("NavigateMacro")});assert(currentRow()==1);
    AccessFormPreview form("ModuleNavigationForm","Begin Form\nRecordSource =\"module_nav_rows\"\nBegin Section\nEnd\nEnd",{},db,&window);form.show();QApplication::processEvents();auto root=makePreviewFormObject(form);assert(form.hasDataSource());commands->member("GoToRecord",{VbaValue::integer(2),VbaValue::string("modulenavigationform"),VbaValue::integer(4),VbaValue::integer(3)});assert(root->member("CurrentRecord",{}).number==3);commands->member("GoToRecord",{VbaValue::missing(),VbaValue::missing(),VbaValue::integer(2)});assert(root->member("CurrentRecord",{}).number==1);commands->member("RunMacro",{VbaValue::string("NavigateMacro")});assert(root->member("CurrentRecord",{}).number==2);
    auto formCommands=makePreviewApplicationObject(form)->member("DoCmd",{}).object;
    formCommands->member("RunMacro",{VbaValue::string("NavigateMacro")});
    assert(root->member("CurrentRecord",{}).number==2);
    const auto rejectNavigation=[](const auto& command, const std::vector<VbaValue>& arguments,int expected) {
        int rejected=0;
        try { (void)command->member("GoToRecord",arguments); }
        catch(const linaccess::VbaRuntimeError& failure) { rejected=failure.number; }
        assert(rejected==expected);
    };
    const std::vector<VbaValue> queryFirst{VbaValue::integer(1),VbaValue::missing(),VbaValue::integer(2)};
    commands->member("SelectObject",{VbaValue::integer(1),VbaValue::string("ModuleNavigationQuery")});
    auto* queryView=tabs->currentWidget()->findChild<QTableView*>();
    assert(queryView && queryView->currentIndex().row()==1);
    const std::vector<VbaValue> formFirst{VbaValue::integer(2),VbaValue::missing(),VbaValue::integer(2)};
    rejectNavigation(formCommands,formFirst,2046);
    rejectNavigation(commands,formFirst,2046);
    rejectNavigation(formCommands,{VbaValue::integer(0),VbaValue::missing(),VbaValue::integer(2)},3251);
    assert(!activePreviewDocument() && queryView->currentIndex().row()==1 && root->member("CurrentRecord",{}).number==2);
    assert(AccessFormPreview::activateProjectDocument(db,&window,&form));
    rejectNavigation(formCommands,queryFirst,3251);
    rejectNavigation(commands,queryFirst,3251);
    assert(activePreviewDocument()==&form && queryView->currentIndex().row()==1);
    formCommands->member("GoToRecord",formFirst);
    assert(root->member("CurrentRecord",{}).number==1 && activePreviewDocument()==&form);
    formCommands->member("GoToRecord",{VbaValue::integer(1),VbaValue::string("modulenavigationquery"),VbaValue::integer(2)});
    assert(queryView->currentIndex().row()==0 && queryView->currentIndex().data().toInt()==3);
    commands->member("GoToRecord",{VbaValue::integer(1),VbaValue::missing(),VbaValue::integer(3)});
    assert(queryView->currentIndex().row()==2 && queryView->currentIndex().data().toInt()==1);
    rejectNavigation(formCommands,{VbaValue::integer(1),VbaValue::missing(),VbaValue::integer(5)},2448);

    {
        auto foreignDb=QSqlDatabase::addDatabase("QSQLITE","navigation-foreign-project");
        foreignDb.setDatabaseName(":memory:");
        assert(foreignDb.open());
        AccessFormPreview foreign("ForeignNavigationForm","Begin Form\nBegin Section\nEnd\nEnd",{},foreignDb,&window);
        auto foreignCommands=makePreviewApplicationObject(foreign)->member("DoCmd",{}).object;
        rejectNavigation(foreignCommands,{VbaValue::integer(0),VbaValue::string("module_nav_rows"),VbaValue::integer(2)},3420);
        rejectNavigation(foreignCommands,{VbaValue::integer(1),VbaValue::string("ModuleNavigationQuery"),VbaValue::integer(2)},3420);
        assert(!activePreviewDocument() && currentRow()==2 && queryView->currentIndex().row()==2 && foreign.close());
    }
    QSqlDatabase::removeDatabase("navigation-foreign-project");

    const QByteArray reportLayout="Begin Report\nRecordSource =\"module_nav_rows\"\nWidth =2400\n"
        "Begin Section\nHeight =600\nForceNewPage =3\n"
        "Begin TextBox\nName =\"rowNumber\"\nControlSource =\"id\"\nWidth =1800\nHeight =300\nEnd\nEnd\nEnd";
    AccessFormPreview report("NavigationReport",reportLayout,{},db,&window);
    report.show();
    assert(AccessFormPreview::activateProjectDocument(db,&window,&report));
    auto* reportPages=report.findChild<QPrintPreviewWidget*>("access-report-pages");
    assert(activePreviewDocument()==&report && report.hasDataSource() && reportPages && reportPages->pageCount()>1);
    reportPages->setCurrentPage(reportPages->pageCount());
    const int reportPage=reportPages->currentPage();
    const std::vector<VbaValue> reportFirst{VbaValue::integer(3),VbaValue::string("navigationreport"),VbaValue::integer(2)};
    rejectNavigation(formCommands,reportFirst,3251);
    rejectNavigation(commands,reportFirst,3251);
    rejectNavigation(formCommands,{},438);
    rejectNavigation(commands,{},438);
    assert(activePreviewDocument()==&report && reportPages->currentPage()==reportPage && queryView->currentIndex().row()==2);
    assert(report.close() && form.close());
    commands->member("Close",{VbaValue::integer(1),VbaValue::string("ModuleNavigationQuery")});commands->member("Close",{VbaValue::integer(0),VbaValue::string("module_nav_rows")});error=0;try {commands->member("GoToRecord",{VbaValue::integer(2),VbaValue::string("ModuleNavigationForm")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==2450);assert(sql.exec("DELETE FROM _la_objects WHERE kind='module' AND name='NavigationProcedure'"));
}

void testMacroMessageArguments(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-macro-designer");dialog->findChild<QLineEdit*>("native-macro-name")->setText("MessageArguments");auto* list=dialog->findChild<QTableWidget*>("native-macro-actions");qobject_cast<QComboBox*>(list->cellWidget(0,0))->setCurrentText("MessageBox");
        QTimer::singleShot(0,dialog,[] {auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-macro-argument-dialog");editor->findChild<QPlainTextEdit*>("native-macro-argument-1")->setPlainText("=\"<Heading>@Body@Tail\"");editor->findChild<QLineEdit*>("native-macro-argument-2")->setText("Nein");editor->findChild<QPlainTextEdit*>("native-macro-argument-3")->setPlainText("Information");editor->findChild<QPlainTextEdit*>("native-macro-argument-4")->setPlainText("Four arguments");editor->accept();});dialog->findChild<QPushButton*>("native-macro-arguments")->click();
        QTimer::singleShot(0,dialog,[] {auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor->findChild<QPlainTextEdit*>("native-macro-argument-4")->toPlainText()=="Four arguments");editor->findChild<QPlainTextEdit*>("native-macro-argument-4")->setPlainText("discarded");editor->reject();});dialog->findChild<QPushButton*>("native-macro-arguments")->click();
        auto* mode=dialog->findChild<QCheckBox*>("native-macro-group-mode");mode->setChecked(true);dialog->findChild<QLineEdit*>("native-macro-group-name")->setText("Message");dialog->findChild<QPushButton*>("native-macro-group-add")->click();dialog->findChild<QLineEdit*>("native-macro-group-name")->setText("Other");qobject_cast<QComboBox*>(list->cellWidget(0,0))->setCurrentText("RunSQL");list->item(0,1)->setText("DELETE FROM unused_reference\nWHERE 1=0");QTimer::singleShot(0,dialog,[] {auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor->findChild<QPlainTextEdit*>("native-macro-argument-1")->toPlainText()=="DELETE FROM unused_reference\nWHERE 1=0");editor->accept();});dialog->findChild<QPushButton*>("native-macro-arguments")->click();dialog->findChild<QComboBox*>("native-macro-group")->setCurrentIndex(0);dialog->findChild<QPushButton*>("native-macro-save")->click();assert(!dialog->isWindowModified());dialog->reject();
    });action(window,"+ Makro")->trigger();
    auto revision=linaccess::readNativeMacroRevision(db,"MessageArguments");assert(revision);auto definition=QJsonDocument::fromJson(revision->definition.toByteArray()).object();auto args=definition.value("groups").toArray()[0].toObject().value("actions").toArray()[0].toObject().value("arguments").toArray();assert(args.size()==4 && args[3]=="Four arguments" && args[1]==false);
    int shown=0;QTimer close;QObject::connect(&close,&QTimer::timeout,&window,[&] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());if(!box || box->objectName()!="native-macro-message-box") return;assert(box->windowTitle()=="Four arguments" && box->icon()==QMessageBox::Information && box->textFormat()==Qt::RichText && box->text().contains("&lt;Heading&gt;") && box->text().contains("<br><br>Tail"));++shown;box->accept();});close.start(1);
    linaccess::NativeStandardModuleHost host(&window,db,[] {});auto commands=host.applicationObject()->member("DoCmd",{}).object;commands->member("RunMacro",{VbaValue::string("MessageArguments")});
    {AccessFormPreview context("message_argument_context","Begin Form\nBegin Section\nEnd\nEnd",{},db,&window);makePreviewApplicationObject(context)->member("DoCmd",{}).object->member("RunMacro",{VbaValue::string("MessageArguments")});assert(context.close());}close.stop();assert(shown==2);
    int error=0;try {(void)commands->member("MessageBox",{});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==438);
    auto invalid=definition;auto groups=invalid.value("groups").toArray();auto group=groups[0].toObject();auto actions=group.value("actions").toArray();auto entry=actions[0].toObject();args[2]="Invented";entry.insert("arguments",args);actions[0]=entry;group.insert("actions",actions);groups[0]=group;invalid.insert("groups",groups);error=0;try {(void)linaccess::parseNativeMacro(invalid);}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==5);
}

void testStopAllMacros(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;QSqlQuery sql(db);assert(sql.exec("CREATE TABLE stop_all_effects(n INTEGER)"));const auto action=[](QString name,QJsonArray args=QJsonArray{}) {return QJsonObject{{"action",name},{"arguments",args}};};
    const auto macro=[&](QString name,QJsonArray actions) {(void)linaccess::storeNativeMacro(db,name,{{"version",1},{"actions",actions}});};
    sql.prepare("INSERT INTO _la_objects VALUES('module','StopAllFunctions',?)");sql.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"vba",R"VBA(Public Function StopThroughFunction() As Long
StopThroughFunction=MsgBox("Stop all echo probe",vbOKOnly)
Application.DoCmd.RunMacro "StopAllChild"
CurrentDb.Execute "INSERT INTO stop_all_effects VALUES(3)"
End Function
Public Function StopFromPredicate() As Boolean
Application.DoCmd.RunMacro "StopAllChild"
StopFromPredicate=True
End Function
Public Function EchoConditionalProbe() As Long
EchoConditionalProbe=MsgBox("Echo conditional probe",vbOKOnly)
End Function
Public Function NamedApplicationEcho() As Long
Application.Echo EchoOn:=False,bstrStatusBarText:="named echo"
Application.Echo EchoOn:=True
NamedApplicationEcho=1
End Function)VBA"}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();
    macro("StopAllChild",{action("RunSQL",{"INSERT INTO stop_all_effects VALUES(2)"}),action("StopAllMacros"),action("RunSQL",{"INSERT INTO stop_all_effects VALUES(99)"})});macro("StopAllParent",{action("Echo",{false,"echo suppressed"}),action("RunSQL",{"INSERT INTO stop_all_effects VALUES(1)"}),action("RunCode",{"StopThroughFunction()"}),action("RunSQL",{"INSERT INTO stop_all_effects VALUES(4)"}),action("Echo",{true})});
    linaccess::NativeStandardModuleHost host(&window,db,[] {});auto application=host.applicationObject();auto commands=application->member("DoCmd",{}).object;assert(window.centralWidget()->updatesEnabled());int observed=0;QTimer probe;probe.setInterval(1);QObject::connect(&probe,&QTimer::timeout,&window,[&] {if(auto* message=qobject_cast<QMessageBox*>(QApplication::activeModalWidget())) {assert(message->text()=="Stop all echo probe" || message->text()=="Echo conditional probe");assert(!window.centralWidget()->updatesEnabled());++observed;message->button(QMessageBox::Ok)->click();}});probe.start();commands->member("RunMacro",{VbaValue::string("StopAllParent"),VbaValue::integer(5)});assert(window.centralWidget()->updatesEnabled() && !linaccess::nativeMacroStopAllPending() && !linaccess::nativeProjectMacrosActive(db));
    {AccessFormPreview caller("stop_all_form","Begin Form\nBegin Section\nEnd\nEnd",{},db,&window);caller.show();QApplication::processEvents();makePreviewApplicationObject(caller)->member("DoCmd",{}).object->member("RunMacro",{VbaValue::string("StopAllParent"),VbaValue::integer(5)});assert(window.centralWidget()->updatesEnabled() && !linaccess::nativeMacroStopAllPending());assert(caller.close());}
    macro("AfterStopAll",{action("RunSQL",{"INSERT INTO stop_all_effects VALUES(5)"})});commands->member("RunMacro",{VbaValue::string("AfterStopAll")});macro("PredicateStopBody",{action("RunSQL",{"INSERT INTO stop_all_effects VALUES(7)"})});commands->member("RunMacro",{VbaValue::string("PredicateStopBody"),VbaValue::missing(),VbaValue::string("StopFromPredicate()")});
    auto conditional=action("StopAllMacros");conditional.insert("condition","False");macro("FalseStopAll",{action("Echo",{false}),conditional,action("RunCode",{"EchoConditionalProbe()"}),action("Echo",{true}),action("RunSQL",{"INSERT INTO stop_all_effects VALUES(6)"})});commands->member("RunMacro",{VbaValue::string("FalseStopAll")});probe.stop();assert(observed==3 && window.centralWidget()->updatesEnabled());
    assert(sql.exec("SELECT n FROM stop_all_effects"));QVector<int> effects;while(sql.next()) effects.push_back(sql.value(0).toInt());assert((effects==QVector<int>{1,2,3,1,2,3,5,2,6}));sql.finish();assert(application->member("Run",{VbaValue::string("NamedApplicationEcho")}).number==1 && window.centralWidget()->updatesEnabled());int error=0;try {(void)commands->member("Echo",{VbaValue::logical(false),VbaValue::string("invalid\nstatus")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==5 && window.centralWidget()->updatesEnabled());error=0;try {(void)commands->member("StopAllMacros",{});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==438 && !linaccess::nativeMacroStopAllPending());assert(sql.exec("DELETE FROM _la_objects WHERE kind='module' AND name='StopAllFunctions'"));
}

void testMacroSelectObject(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;auto database=linaccess::makeDaoDatabase(db);(void)database->member("CreateQueryDef",{VbaValue::string("SelectionQuery"),VbaValue::string("SELECT id,n FROM CommandKeep")});QSqlQuery sql(db);sql.prepare("INSERT INTO _la_objects VALUES('module','SelectionModule',?)");sql.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"vba","Public Function SelectionMarker() As Long\nSelectionMarker=1\nEnd Function"}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();(void)linaccess::storeNativeMacro(db,"SelectionTarget",{{"version",1},{"actions",QJsonArray{QJsonObject{{"action","StopMacro"},{"arguments",QJsonArray{}}}}}});action(window,"Aktualisieren")->trigger();
    const auto generation=window.property("la_project_generation");linaccess::NativeStandardModuleHost host(&window,db,[&] {if(window.property("la_project_generation")!=generation) throw linaccess::VbaRuntimeError(3420,"Project changed");});auto commands=host.applicationObject()->member("DoCmd",{}).object;const auto select=[&](int type,const QString& name,bool inDatabase) {commands->member("SelectObject",{VbaValue::integer(static_cast<std::int16_t>(type)),VbaValue::string(name.toStdString()),VbaValue::logical(inDatabase)});};
    commands->member("OpenTable",{VbaValue::string("CommandKeep"),VbaValue::integer(0),VbaValue::integer(1)});commands->member("OpenQuery",{VbaValue::string("SelectionQuery"),VbaValue::integer(0),VbaValue::integer(2)});select(0,"commandkeep",false);auto* tabs=window.findChild<QTabWidget*>();assert(tabs->currentWidget()->property("la_project_object_kind").toString()=="table" && tabs->currentWidget()->property("la_project_object_name").toString()=="CommandKeep");select(1,"selectionquery",false);assert(tabs->currentWidget()->property("la_project_object_kind").toString()=="query" && tabs->currentWidget()->property("la_project_object_name").toString()=="SelectionQuery");
    commands->member("OpenForm",{VbaValue::string("CommandForm"),VbaValue::integer(0)});commands->member("OpenReport",{VbaValue::string("CommandReport"),VbaValue::integer(2)});select(2,"commandform",false);assert(activePreviewDocument() && activePreviewDocument()->documentName()=="CommandForm");select(3,"commandreport",false);assert(activePreviewDocument() && activePreviewDocument()->documentName()=="CommandReport");commands->member("Close",{VbaValue::integer(2),VbaValue::string("CommandForm"),VbaValue::integer(2)});commands->member("Close",{VbaValue::integer(3),VbaValue::string("CommandReport"),VbaValue::integer(2)});
    auto* explorer=window.findChild<QTreeWidget*>("database-explorer");select(4,"SelectionTarget",true);assert(explorer->currentItem() && explorer->currentItem()->data(0,Qt::UserRole).toString()=="macro" && explorer->currentItem()->text(0)=="SelectionTarget");action(window,"Aktualisieren")->trigger();assert(explorer->currentItem() && explorer->currentItem()->text(0)=="SelectionTarget");select(5,"SelectionModule",true);assert(explorer->currentItem()->data(0,Qt::UserRole).toString()=="module" && explorer->currentItem()->text(0)=="SelectionModule");select(4,"",true);assert(explorer->currentItem()->data(0,Qt::UserRole+4).toBool() && explorer->currentItem()->data(0,Qt::UserRole+2).toString()=="macro");
    (void)linaccess::storeNativeMacro(db,"SelectionStarter",{{"version",1},{"actions",QJsonArray{QJsonObject{{"action","SelectObject"},{"arguments",QJsonArray{5,"SelectionModule",true}}}}}});action(window,"Aktualisieren")->trigger();QTreeWidgetItem* starter=nullptr;for(auto* item:explorer->findItems("SelectionStarter",Qt::MatchExactly|Qt::MatchRecursive,0)) if(item->data(0,Qt::UserRole).toString()=="macro") starter=item;assert(starter);explorer->setCurrentItem(starter);window.focusDatabaseWindow();auto* run=window.findChild<QAction*>("native-macro-run");assert(run && run->isEnabled());run->trigger();assert(window.statusBar()->currentMessage()=="Makro ausgeführt: SelectionStarter" && explorer->currentItem() && explorer->currentItem()->data(0,Qt::UserRole).toString()=="module" && explorer->currentItem()->text(0)=="SelectionModule");
    {AccessFormPreview caller("selection_real_caller","Begin Form\nBegin Section\nEnd\nEnd",{},db,&window);caller.show();QApplication::processEvents();auto formCommands=makePreviewApplicationObject(caller)->member("DoCmd",{}).object;formCommands->member("SelectObject",{VbaValue::integer(4),VbaValue::string("SelectionTarget"),VbaValue::logical(true)});assert(explorer->currentItem() && explorer->currentItem()->text(0)=="SelectionTarget");formCommands->member("SelectObject",{VbaValue::integer(5),VbaValue::string("SelectionModule"),VbaValue::logical(true)});assert(explorer->currentItem() && explorer->currentItem()->text(0)=="SelectionModule");assert(caller.close());}
    const auto expect=[&](int type,const QString& name,bool inDatabase,int wanted) {int actual=0;try {select(type,name,inDatabase);}catch(const linaccess::VbaRuntimeError& failure) {actual=failure.number;}assert(actual==wanted);};expect(4,"MissingSelection",true,7874);expect(0,"NotOpenSelection",false,3251);expect(4,"SelectionTarget",false,3251);expect(99,"SelectionTarget",true,3251);commands->member("Close",{VbaValue::integer(1),VbaValue::string("SelectionQuery"),VbaValue::integer(2)});commands->member("Close",{VbaValue::integer(0),VbaValue::string("CommandKeep"),VbaValue::integer(2)});assert(sql.exec("DELETE FROM _la_objects WHERE kind='module' AND name='SelectionModule'"));
}

void testMacroProjectCommands(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;auto database=linaccess::makeDaoDatabase(db);QSqlQuery sql(db);assert(sql.exec("CREATE TABLE command_events(n INTEGER)"));
    const auto createTable=[&](const QString& name) {auto table=database->member("CreateTableDef",{VbaValue::string(name.toStdString())}).object;for(const auto* field:{"id","n"}) table->member("Fields",{}).object->member("Append",{table->member("CreateField",{VbaValue::string(field),VbaValue::integer(4)})});auto primary=table->member("CreateIndex",{VbaValue::string("PrimaryKey")}).object;primary->assign("Primary",VbaValue::logical(true));primary->member("Fields",{}).object->member("Append",{primary->member("CreateField",{VbaValue::string("id")})});table->member("Indexes",{}).object->member("Append",{VbaValue::reference(primary)});database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});};createTable("CommandBefore");createTable("CommandKeep");database->member("Execute",{VbaValue::string("INSERT INTO CommandBefore VALUES(1,1)")});database->member("Execute",{VbaValue::string("INSERT INTO CommandKeep VALUES(1,5)")});
    (void)database->member("CreateQueryDef",{VbaValue::string("CommandQueryBefore"),VbaValue::string("SELECT id,n FROM CommandKeep")});
    const auto store=[&](QString kind,QString name,QJsonObject definition) {QSqlQuery save(db);save.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES(?,?,?)");save.addBindValue(kind);save.addBindValue(name);save.addBindValue(QJsonDocument(definition).toJson(QJsonDocument::Compact));assert(save.exec());};
    store("module","CommandCode",{{"version",1},{"vba",R"VBA(Public Function MacroCommandProbe() As Long
MacroCommandProbe=MsgBox("Macro command probe",vbOKOnly)
CurrentDb.Execute "INSERT INTO command_events VALUES(10)"
End Function)VBA"}});
    const auto formDefinition=QJsonObject{{"table","CommandKeep"},{"fields",QJsonArray{"n"}},{"vba","Private Sub Form_Unload(Cancel As Integer)\nCurrentDb.Execute \"INSERT INTO command_events VALUES(11)\"\nEnd Sub"}};
    store("form","CommandForm",formDefinition);store("report","CommandReport",{{"sql","SELECT n FROM CommandKeep"},{"title","Macro command output"},{"vba","Private Sub Report_Close()\nCurrentDb.Execute \"INSERT INTO command_events VALUES(12)\"\nEnd Sub"}});
    const auto macroAction=[](QString name,QJsonArray args=QJsonArray{}) {return QJsonObject{{"action",name},{"arguments",args}};};
    (void)linaccess::storeNativeMacro(db,"CommandDisposable",{{"version",1},{"actions",QJsonArray{macroAction("StopMacro")}}});
    const QJsonArray actions{macroAction("Rename",{"CommandAfter",0,"CommandBefore"}),macroAction("OpenTable",{"CommandAfter",0,1}),macroAction("Close",{0,"CommandAfter",2}),macroAction("DeleteObject",{0,"CommandAfter"}),macroAction("Rename",{"CommandQueryAfter",1,"CommandQueryBefore"}),macroAction("OpenQuery",{"CommandQueryAfter",0,2}),macroAction("Close"),macroAction("DeleteObject",{1,"CommandQueryAfter"}),macroAction("DeleteObject",{4,"CommandDisposable"}),macroAction("OpenTable",{"CommandKeep",0,1}),macroAction("RunCode",{"MacroCommandProbe()"}),macroAction("Close",{0,"CommandKeep",2}),macroAction("OpenForm",{"CommandForm",0}),macroAction("Close",{2,"CommandForm",2}),macroAction("OpenReport",{"CommandReport",2}),macroAction("Close",{3,"CommandReport",2}),macroAction("RunSQL",{"INSERT INTO command_events VALUES(13)"})};
    (void)linaccess::storeNativeMacro(db,"CommandProject",{{"version",1},{"actions",actions}});::action(window,"Aktualisieren")->trigger();auto* explorer=window.findChild<QTreeWidget*>("database-explorer");QTreeWidgetItem* item=nullptr;for(auto* candidate:explorer->findItems("CommandProject",Qt::MatchExactly|Qt::MatchRecursive,0)) if(candidate->data(0,Qt::UserRole).toString()=="macro") item=candidate;assert(item);explorer->setCurrentItem(item);window.focusDatabaseWindow();
    const auto generation=window.property("la_project_generation");bool protectedClose=false,edited=false;QTimer probe;probe.setInterval(1);QObject::connect(&probe,&QTimer::timeout,&window,[&] {auto* message=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());if(!message) return;assert(message->text()=="Macro command probe");assert(linaccess::nativeProjectMacrosActive(db));auto* page=window.findChild<QTabWidget*>()->currentWidget();assert(page && page->property("la_project_object_name").toString()=="CommandKeep");auto* view=page->findChild<QTableView*>();auto* model=qobject_cast<linaccess::AccessTableModel*>(view->model());assert(model && model->setData(model->index(0,model->fieldIndex("n")),43));edited=true;protectedClose=!window.close();assert(protectedClose && db.isOpen() && window.property("la_project_generation")==generation);message->button(QMessageBox::Ok)->click();});probe.start();auto* run=window.findChild<QAction*>("native-macro-run");assert(run && run->isEnabled());run->trigger();probe.stop();QApplication::processEvents();assert(protectedClose && edited && window.isVisible() && window.property("la_project_generation")==generation && window.statusBar()->currentMessage()=="Makro ausgeführt: CommandProject");
    assert(sql.exec("SELECT n FROM CommandKeep WHERE id=1") && sql.next() && sql.value(0).toInt()==43);sql.finish();assert(sql.exec("SELECT COUNT(*) FROM sqlite_schema WHERE type='table' AND name IN ('CommandBefore','CommandAfter')") && sql.next() && sql.value(0).toInt()==0);sql.finish();assert(sql.exec("SELECT COUNT(*) FROM _la_objects WHERE kind='query' AND name IN ('CommandQueryBefore','CommandQueryAfter')") && sql.next() && sql.value(0).toInt()==0);sql.finish();assert(!linaccess::readNativeMacroRevision(db,"CommandDisposable") && !linaccess::nativeProjectMacrosActive(db));
    assert(sql.exec("SELECT n FROM command_events"));QVector<int> events;while(sql.next()) events.push_back(sql.value(0).toInt());assert((events==QVector<int>{10,11,12,13}));sql.finish();for(const auto& document:AccessFormPreview::projectDocuments(db)) assert(document->documentName()!="CommandForm" && document->documentName()!="CommandReport");
    auto failing=formDefinition;failing.insert("vba","Private Sub Form_Load()\nErr.Raise 7003,\"CommandForm\",\"initialization marker\"\nEnd Sub");store("form","CommandHistorical",failing);store("form","CommandNewError",failing);const auto existing=linaccess::nativeStoredForm("CommandHistorical",failing,db);QPointer<AccessFormPreview> document=AccessFormPreview::showDocument(linaccess::AccessDocumentKind::Form,existing.name,existing.layout,existing.code,db,&window);assert(document && document->eventResult("OnLoad")->errorNumber==7003);
    linaccess::NativeStandardModuleHost host(&window,db,[] {});auto commands=host.applicationObject()->member("DoCmd",{}).object;commands->member("OpenForm",{VbaValue::string("CommandHistorical"),VbaValue::integer(0)});assert(document && document->eventResult("OnLoad")->errorNumber==7003);commands->member("Close",{VbaValue::integer(2),VbaValue::string("CommandHistorical"),VbaValue::integer(2)});int error=0;try {(void)commands->member("OpenForm",{VbaValue::string("CommandNewError"),VbaValue::integer(0)});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==7003);for(const auto& opened:AccessFormPreview::projectDocuments(db)) assert(opened->documentName()!="CommandHistorical" && opened->documentName()!="CommandNewError");assert(sql.exec("DELETE FROM _la_objects WHERE kind='module' AND name='CommandCode'"));
}

void testNativeMacroStorage(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;QSqlQuery sql(db);assert(sql.exec("CREATE TABLE managed_macro_effects(n INTEGER)"));
    const auto program=[](int value) {return QJsonObject{{"version",1},{"actions",QJsonArray{QJsonObject{{"action","RunSQL"},{"arguments",QJsonArray{QString("INSERT INTO managed_macro_effects VALUES(%1)").arg(value)}}}}}};};
    const auto archive=[&] {QSqlQuery query(db);assert(query.exec("SELECT id,name,source_bytes FROM _la_access_artifacts ORDER BY id"));QCryptographicHash hash(QCryptographicHash::Sha256);while(query.next()) {const auto name=query.value(1).toString().toUtf8(),bytes=query.value(2).toByteArray();hash.addData(QByteArray::number(query.value(0).toLongLong())+":"+QByteArray::number(name.size())+":"+name+":"+QByteArray::number(bytes.size())+":"+bytes);}return hash.result();};
    artifact(db,"macro","ArchivedManaged","archive_only_macro");const auto originalArchive=archive();
    auto external=QSqlDatabase::addDatabase("QSQLITE","macro-editor-concurrent");external.setDatabaseName(db.databaseName());assert(external.open());
    const auto revise=[&](int value) {QSqlQuery update(external);update.prepare("UPDATE _la_objects SET definition=? WHERE kind='macro' AND name='ManagedMacro'");update.addBindValue(QJsonDocument(program(value)).toJson(QJsonDocument::Compact));assert(update.exec() && update.numRowsAffected()==1);};
    QTimer::singleShot(0,&window,[&] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-macro-designer");auto* name=dialog->findChild<QLineEdit*>("native-macro-name");auto* list=dialog->findChild<QTableWidget*>("native-macro-actions");name->setText("ManagedMacro");list->item(0,1)->setText("INSERT INTO managed_macro_effects VALUES(1)");QApplication::setActiveWindow(dialog);dialog->activateWindow();list->setFocus();QApplication::processEvents();QTest::keyClick(list,Qt::Key_S,Qt::ControlModifier);QApplication::processEvents();assert(name->isReadOnly() && dialog->findChild<QPushButton*>("native-macro-delete")->isEnabled());
        revise(9);list->item(0,1)->setText("INSERT INTO managed_macro_effects VALUES(2)");QTimer::singleShot(0,dialog,[] {auto* message=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(message && message->text().contains("zwischenzeitlich"));message->accept();});dialog->findChild<QPushButton*>("native-macro-save")->click();assert(dialog->isVisible() && dialog->isWindowModified());discardDesignerDraft(dialog);});action(window,"+ Makro")->trigger();
    auto revision=linaccess::readNativeMacroRevision(db,"ManagedMacro");assert(revision && QJsonDocument::fromJson(revision->definition.toByteArray()).object()==program(9));
    const auto collision=[&](const QString& target) {QTimer::singleShot(0,&window,[&] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog);auto* name=dialog->findChild<QLineEdit*>("native-macro-name");name->setText(target);dialog->findChild<QTableWidget*>("native-macro-actions")->item(0,1)->setText("INSERT INTO managed_macro_effects VALUES(99)");QTimer::singleShot(0,dialog,[] {auto* message=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(message && message->text().contains("bereits vorhanden"));message->accept();});dialog->findChild<QPushButton*>("native-macro-save")->click();assert(dialog->isVisible() && !name->isReadOnly() && !dialog->findChild<QPushButton*>("native-macro-delete")->isEnabled());discardDesignerDraft(dialog);});action(window,"+ Makro")->trigger();};collision("managedmacro");collision("archivedmanaged");assert(archive()==originalArchive);
    auto* explorer=window.findChild<QTreeWidget*>("database-explorer");const auto macroItem=[&](const QString& name) {for(auto* item:explorer->findItems(name,Qt::MatchExactly|Qt::MatchRecursive,0)) if(item->data(0,Qt::UserRole).toString()=="macro") return item;return static_cast<QTreeWidgetItem*>(nullptr);};
    auto* item=macroItem("ManagedMacro");assert(item);QTimer::singleShot(0,&window,[&] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->findChild<QLineEdit*>("native-macro-name")->isReadOnly());auto* remove=dialog->findChild<QPushButton*>("native-macro-delete");QTimer::singleShot(0,dialog,[] {auto* message=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(message);message->button(QMessageBox::No)->click();});remove->click();assert(dialog->isVisible());
        QTimer::singleShot(0,dialog,[&] {auto* question=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(question);revise(10);QTimer::singleShot(0,dialog,[] {auto* message=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(message && message->text().contains("zwischenzeitlich"));message->accept();});question->button(QMessageBox::Yes)->click();});remove->click();assert(dialog->isVisible());dialog->reject();});QMetaObject::invokeMethod(explorer,"itemDoubleClicked",Qt::DirectConnection,Q_ARG(QTreeWidgetItem*,item),Q_ARG(int,0));revision=linaccess::readNativeMacroRevision(db,"ManagedMacro");assert(revision && QJsonDocument::fromJson(revision->definition.toByteArray()).object()==program(10));
    int error=0;assert(sql.exec("CREATE TEMP TABLE _la_objects(kind,name,definition)"));try {(void)linaccess::storeNativeMacro(db,"ShadowedMacro",program(1));}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==3251);assert(sql.exec("DROP TABLE temp._la_objects"));assert(!linaccess::readNativeMacroRevision(db,"ShadowedMacro"));
    assert(sql.exec("CREATE TRIGGER managed_catalog_guard AFTER DELETE ON _la_objects BEGIN SELECT 1; END"));error=0;try {linaccess::deleteNativeMacro(db,*revision);}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==3251);assert(sql.exec("DROP TRIGGER managed_catalog_guard"));assert(linaccess::readNativeMacroRevision(db,"ManagedMacro"));
    action(window,"Aktualisieren")->trigger();item=macroItem("ManagedMacro");assert(item);explorer->setCurrentItem(item);auto* remove=window.findChild<QAction*>("native-object-delete");assert(remove);QMetaObject::invokeMethod(remove->parent(),"aboutToShow",Qt::DirectConnection);assert(remove->isEnabled());QTimer::singleShot(0,&window,[] {auto* question=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(question);question->button(QMessageBox::No)->click();});remove->trigger();assert(linaccess::readNativeMacroRevision(db,"ManagedMacro"));QTimer::singleShot(0,&window,[] {auto* question=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(question);question->button(QMessageBox::Yes)->click();});remove->trigger();assert(!linaccess::readNativeMacroRevision(db,"ManagedMacro") && archive()==originalArchive);
    assert(sql.exec("INSERT INTO _la_objects VALUES('macro','InvalidManaged','not-json')"));action(window,"Aktualisieren")->trigger();item=macroItem("InvalidManaged");assert(item);explorer->setCurrentItem(item);QMetaObject::invokeMethod(remove->parent(),"aboutToShow",Qt::DirectConnection);assert(remove->isEnabled());QTimer::singleShot(0,&window,[] {auto* question=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(question);question->button(QMessageBox::Yes)->click();});remove->trigger();assert(!linaccess::readNativeMacroRevision(db,"InvalidManaged"));
    sql.prepare("INSERT INTO _la_objects VALUES('module','ManagedDeletionCode',?)");sql.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"vba",R"VBA(Public Function DeleteRunningMacro() As Long
Dim number As Long
On Error Resume Next
Application.DoCmd.DeleteObject 4,"ManagedRunning"
number=Err.Number
On Error GoTo 0
CurrentDb.Execute "INSERT INTO managed_macro_effects VALUES(" & number & ")"
DeleteRunningMacro=number
End Function)VBA"}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();
    const auto running=QJsonObject{{"version",1},{"actions",QJsonArray{QJsonObject{{"action","RunCode"},{"arguments",QJsonArray{"DeleteRunningMacro()"}}},QJsonObject{{"action","RunSQL"},{"arguments",QJsonArray{"INSERT INTO managed_macro_effects VALUES(3)"}}}}}};(void)linaccess::storeNativeMacro(db,"ManagedRunning",running);
    linaccess::NativeStandardModuleHost host(&window,db,[] {});auto commands=host.applicationObject()->member("DoCmd",{}).object;commands->member("RunMacro",{VbaValue::string("ManagedRunning")});assert(linaccess::readNativeMacroRevision(db,"ManagedRunning") && !linaccess::nativeMacroObjectActive(db,"ManagedRunning"));
    {AccessFormPreview context("managed_macro_context","Begin Form\nBegin Section\nEnd\nEnd",{},db,&window);makePreviewApplicationObject(context)->member("DoCmd",{}).object->member("RunMacro",{VbaValue::string("ManagedRunning")});assert(context.close());}
    assert(sql.exec("SELECT n FROM managed_macro_effects"));QVector<int> effects;while(sql.next()) effects.push_back(sql.value(0).toInt());assert((effects==QVector<int>{3251,3,3251,3}));sql.finish();commands->member("DeleteObject",{VbaValue::integer(4),VbaValue::string("ManagedRunning")});assert(!linaccess::readNativeMacroRevision(db,"ManagedRunning"));error=0;try {(void)commands->member("DeleteObject",{VbaValue::integer(4),VbaValue::string("ArchivedManaged")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==3251 && archive()==originalArchive);
    assert(sql.exec("DELETE FROM _la_objects WHERE kind='module' AND name='ManagedDeletionCode'"));external.close();external=QSqlDatabase{};QSqlDatabase::removeDatabase("macro-editor-concurrent");
}

void testNativeMacroGroups(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;QSqlQuery sql(db);assert(sql.exec("CREATE TABLE group_effects(id INTEGER PRIMARY KEY,n INTEGER)"));
    const auto execute=[&](QString name,int repeat=1) {linaccess::NativeStandardModuleHost host(&window,db,[] {});(void)host.applicationObject()->member("DoCmd",{}).object->member("RunMacro",{VbaValue::string(name.toStdString()),VbaValue::longInteger(repeat)});};
    const auto saveShortcut=[&](QDialog* dialog,QTableWidget* list) {QApplication::setActiveWindow(dialog);dialog->activateWindow();list->setFocus();QApplication::processEvents();QTest::keyClick(list,Qt::Key_S,Qt::ControlModifier);QApplication::processEvents();assert(dialog->isVisible() && !dialog->isWindowModified());};
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-macro-designer");dialog->findChild<QLineEdit*>("native-macro-name")->setText("Grouped");auto* mode=dialog->findChild<QCheckBox*>("native-macro-group-mode");auto* selector=dialog->findChild<QComboBox*>("native-macro-group");auto* label=dialog->findChild<QLineEdit*>("native-macro-group-name");auto* list=dialog->findChild<QTableWidget*>("native-macro-actions");assert(mode && selector && label && list);mode->setChecked(true);label->setText("z_First");list->item(0,1)->setText("INSERT INTO group_effects(n) VALUES(1)");
        dialog->findChild<QPushButton*>("native-macro-group-add")->click();label->setText(QString::fromUtf8("Änderung"));list->item(0,1)->setText("INSERT INTO group_effects(n) VALUES(2)");dialog->findChild<QPushButton*>("native-macro-add")->click();qobject_cast<QComboBox*>(list->cellWidget(1,0))->setCurrentText("StopMacro");dialog->findChild<QPushButton*>("native-macro-add")->click();list->item(2,1)->setText("INSERT INTO group_effects(n) VALUES(999)");
        dialog->findChild<QPushButton*>("native-macro-group-add")->click();label->setText("a_Last");list->item(0,1)->setText("INSERT INTO group_effects(n) VALUES(3)");saveShortcut(dialog,list);
        selector->setCurrentIndex(0);assert(!dialog->isWindowModified() && list->rowCount()==1 && list->item(0,1)->text().endsWith("VALUES(1)"));selector->setCurrentIndex(1);assert(!dialog->isWindowModified() && list->rowCount()==3 && qobject_cast<QComboBox*>(list->cellWidget(1,0))->currentText()=="StopMacro");selector->setCurrentIndex(2);assert(!dialog->isWindowModified() && list->item(0,1)->text().endsWith("VALUES(3)"));
        dialog->findChild<QPushButton*>("native-macro-group-up")->click();assert(selector->currentIndex()==1);dialog->findChild<QPushButton*>("native-macro-group-down")->click();assert(selector->currentIndex()==2);saveShortcut(dialog,list);
        QTimer::singleShot(0,dialog,[] {auto* message=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(message);message->accept();});mode->setChecked(false);assert(mode->isChecked() && selector->count()==3 && !dialog->isWindowModified());dialog->reject();
    });action(window,"+ Makro")->trigger();
    assert(sql.exec("SELECT definition FROM _la_objects WHERE kind='macro' AND name='Grouped'") && sql.next());const auto source=sql.value(0).toByteArray();const auto definition=QJsonDocument::fromJson(source).object();assert(definition.value("version")==QJsonValue(2) && definition.value("groups").toArray()[0].toObject().value("name").toString()=="z_First");sql.finish();
    execute("grouped");execute(QString::fromUtf8("GROUPED.änderung"));execute("Grouped.a_Last");execute(QString::fromUtf8("Grouped.Änderung"),2);
    const auto macroAction=[](QString name,QJsonArray arguments) {return QJsonObject{{"action",name},{"arguments",arguments}};};
    const auto store=[&](QString name,QJsonObject program) {QSqlQuery save(db);save.prepare("INSERT INTO _la_objects VALUES('macro',?,?)");save.addBindValue(name);save.addBindValue(QJsonDocument(program).toJson(QJsonDocument::Compact));assert(save.exec());};
    store("GroupParent",{{"version",1},{"actions",QJsonArray{macroAction("RunMacro",{QString::fromUtf8("Grouped.Änderung")}),macroAction("RunSQL",{"INSERT INTO group_effects(n) VALUES(4)"})}}});execute("GroupParent");
    assert(sql.exec("SELECT n FROM group_effects ORDER BY id"));QVector<int> effects;while(sql.next()) effects.push_back(sql.value(0).toInt());assert((effects==QVector<int>{1,2,3,2,2,4}));sql.finish();
    const auto stored=linaccess::nativeStoredForm("group_event",{{"table","group_effects"},{"fields",QJsonArray{"n"}},{"events",QJsonObject{{"OnLoad",QString::fromUtf8("Grouped.änderung")}}}},db);AccessFormPreview event(stored.name,stored.layout,stored.code,db,&window);event.show();QApplication::processEvents();assert(event.eventResult("OnLoad")->status==linaccess::VbaExecutionStatus::Completed);assert(sql.exec("SELECT COUNT(*) FROM group_effects") && sql.next() && sql.value(0).toInt()==7);sql.finish();auto macros=makePreviewApplicationObject(event)->member("CurrentProject",{}).object->member("AllMacros",{}).object;assert(macros->member("Item",{VbaValue::string("Grouped")}).object->member("Name",{}).asText()=="Grouped");assert(event.close());
    const auto expect=[&](QString name,int wanted) {int actual=0;try {execute(name);}catch(const linaccess::VbaRuntimeError& error) {actual=error.number;}if(actual!=wanted) qFatal("Macro group expected %d, received %d",wanted,actual);};expect("Grouped.Missing",2485);expect("Grouped.a_Last.extra",3251);
    store("GroupInvalid",{{"version",2},{"groups",QJsonArray{QJsonObject{{"name","First"},{"actions",QJsonArray{macroAction("RunSQL",{"INSERT INTO group_effects(n) VALUES(8)"})}}},QJsonObject{{"name","Bad"},{"actions",QJsonArray{macroAction("UnsupportedGroupAction",{})}}}}}});expect("GroupInvalid.First",3251);
    store("GroupDuplicate",{{"version",2},{"groups",QJsonArray{QJsonObject{{"name",QString::fromUtf8("Änderung")},{"actions",QJsonArray{macroAction("RunSQL",{"INSERT INTO group_effects(n) VALUES(8)"})}}},QJsonObject{{"name",QString::fromUtf8("änderung")},{"actions",QJsonArray{macroAction("StopMacro",{})}}}}}});expect("GroupDuplicate",3251);assert(sql.exec("SELECT COUNT(*) FROM group_effects") && sql.next() && sql.value(0).toInt()==7);sql.finish();
    auto* explorer=window.findChild<QTreeWidget*>("database-explorer");QTreeWidgetItem* item=nullptr;for(auto* candidate:explorer->findItems("Grouped",Qt::MatchExactly|Qt::MatchRecursive,0)) if(candidate->data(0,Qt::UserRole).toString()=="macro") item=candidate;assert(item);
    QTimer::singleShot(0,&window,[&] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-macro-designer");auto* selector=dialog->findChild<QComboBox*>("native-macro-group");auto* list=dialog->findChild<QTableWidget*>("native-macro-actions");assert(selector->count()==3 && !dialog->isWindowModified());selector->setCurrentIndex(2);dialog->findChild<QPushButton*>("native-macro-group-up")->click();dialog->findChild<QPushButton*>("native-macro-group-up")->click();saveShortcut(dialog,list);assert(selector->currentIndex()==0);dialog->reject();});QMetaObject::invokeMethod(explorer,"itemDoubleClicked",Qt::DirectConnection,Q_ARG(QTreeWidgetItem*,item),Q_ARG(int,0));execute("Grouped");assert(sql.exec("SELECT n FROM group_effects ORDER BY id DESC LIMIT 1") && sql.next() && sql.value(0).toInt()==3);sql.finish();
}

void testMacroRepeatExpressions(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;QSqlQuery sql(db);assert(sql.exec("CREATE TABLE repeat_effects(n INTEGER)"));assert(sql.exec("CREATE TABLE repeat_checks(n INTEGER)"));
    const auto store=[&](QString kind,QString name,QJsonObject definition) {QSqlQuery save(db);save.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES(?,?,?)");save.addBindValue(kind);save.addBindValue(name);save.addBindValue(QJsonDocument(definition).toJson(QJsonDocument::Compact));assert(save.exec());};
    const auto action=[](QString name,QJsonArray args=QJsonArray{}) {return QJsonObject{{"action",name},{"arguments",args}};};
    const auto macro=[&](QString name,QJsonArray actions) {store("macro",name,{{"version",1},{"actions",actions}});};
    store("module","RepeatPredicates",{{"version",1},{"vba",R"VBA(Public Function RepeatPredicate() As Boolean
CurrentDb.Execute "INSERT INTO repeat_checks VALUES(1)"
RepeatPredicate=(DCount("*","repeat_effects")<3)
End Function
Public Function RepeatFailure() As Boolean
Err.Raise 7002,"RepeatPredicate","deliberate repeat failure"
End Function)VBA"}});
    macro("RepeatBody",{action("RunSQL",{"INSERT INTO repeat_effects VALUES(1)"})});
    const auto generation=window.property("la_project_generation");linaccess::NativeStandardModuleHost host(&window,db,[&] {if(window.property("la_project_generation")!=generation) throw linaccess::VbaRuntimeError(3420,"Project changed");});auto commands=host.applicationObject()->member("DoCmd",{}).object;
    const auto count=[&](QString table) {QSqlQuery query(db);assert(query.exec("SELECT COUNT(*) FROM "+table) && query.next());return query.value(0).toInt();};
    commands->member("RunMacro",{VbaValue::string("RepeatBody"),VbaValue::missing(),VbaValue::logical(false)});assert(count("repeat_effects")==0);
    commands->member("RunMacro",{VbaValue::string("RepeatBody"),VbaValue::longInteger(2),VbaValue::logical(true)});assert(count("repeat_effects")==2);assert(sql.exec("DELETE FROM repeat_effects"));
    commands->member("RunMacro",{VbaValue::string("RepeatBody"),VbaValue::missing(),VbaValue::string("RepeatPredicate()")});assert(count("repeat_effects")==3 && count("repeat_checks")==4);
    commands->member("RunMacro",{VbaValue::string("RepeatBody"),VbaValue::longInteger(2),VbaValue::string("DCount(\"*\",\"repeat_effects\")<10")});assert(count("repeat_effects")==5);
    int error=0;try {(void)commands->member("RunMacro",{VbaValue::string("RepeatBody"),VbaValue::missing(),VbaValue::string("RepeatFailure()")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;assert(failure.source=="RepeatPredicate" && std::string(failure.what()).find("Wiederholung 1")!=std::string::npos);}assert(error==7002 && count("repeat_effects")==5);
    macro("RepeatInvalid",{action("RunSQL",{"INSERT INTO repeat_effects VALUES(999)"}),action("RunMacro",{"RepeatBody",QJsonValue(QJsonValue::Null),"("})});error=0;try {(void)commands->member("RunMacro",{VbaValue::string("RepeatInvalid")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==3251 && count("repeat_effects")==5);
    macro("RepeatChildStop",{action("StopMacro")});macro("RepeatUnbounded",{action("RunMacro",{"RepeatChildStop"})});error=0;try {(void)commands->member("RunMacro",{VbaValue::string("RepeatUnbounded"),VbaValue::missing(),VbaValue::logical(true)});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;assert(std::string(failure.what()).find("iteration budget")!=std::string::npos);}assert(error==3251 && count("repeat_effects")==5);
    assert(sql.exec("DELETE FROM repeat_effects") && sql.exec("DELETE FROM repeat_checks"));
    QTimer::singleShot(0,&window,[&] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-macro-designer");dialog->findChild<QLineEdit*>("native-macro-name")->setText("RepeatUi");auto* list=dialog->findChild<QTableWidget*>("native-macro-actions");qobject_cast<QComboBox*>(list->cellWidget(0,0))->setCurrentText("RunMacro");list->item(0,1)->setText("RepeatBody");list->item(0,2)->setText("");list->item(0,3)->setText("RepeatPredicate()");QApplication::setActiveWindow(dialog);dialog->activateWindow();list->setFocus();QApplication::processEvents();QTest::keyClick(list,Qt::Key_S,Qt::ControlModifier);QApplication::processEvents();assert(dialog->isVisible() && !dialog->isWindowModified());dialog->reject();});
    ::action(window,"+ Makro")->trigger();
    assert(sql.exec("SELECT definition FROM _la_objects WHERE kind='macro' AND name='RepeatUi'") && sql.next());const auto arguments=QJsonDocument::fromJson(sql.value(0).toByteArray()).object().value("actions").toArray()[0].toObject().value("arguments").toArray();assert(arguments.size()==3 && arguments[1].isNull() && arguments[2].toString()=="RepeatPredicate()");sql.finish();
    auto* explorer=window.findChild<QTreeWidget*>("database-explorer");QTreeWidgetItem* item=nullptr;for(auto* candidate:explorer->findItems("RepeatUi",Qt::MatchExactly|Qt::MatchRecursive,0)) if(candidate->data(0,Qt::UserRole).toString()=="macro") item=candidate;assert(item);
    QTimer::singleShot(0,&window,[&] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-macro-designer");auto* list=dialog->findChild<QTableWidget*>("native-macro-actions");assert(list->item(0,2)->text().isEmpty() && list->item(0,3)->text()=="RepeatPredicate()");dialog->reject();});QMetaObject::invokeMethod(explorer,"itemDoubleClicked",Qt::DirectConnection,Q_ARG(QTreeWidgetItem*,item),Q_ARG(int,0));
    commands->member("RunMacro",{VbaValue::string("RepeatUi")});assert(count("repeat_effects")==3 && count("repeat_checks")==4);
    assert(sql.exec("DELETE FROM _la_objects WHERE kind='module' AND name='RepeatPredicates'"));
}

// Author one independent native application through the real MainWindow
// dialogs, not by inserting object definitions directly into the catalog.
void exerciseAuthoredApplication(MainWindow& window,QSqlDatabase db,const std::function<void(const char*)>& phase) {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());
    const auto project=directory.filePath("Authored application.linaccess");
    const auto oldProject=db.databaseName();
    action(window,"Alle schließen")->trigger();dispose();
    QTimer::singleShot(0,&window,[&] {auto* picker=qobject_cast<QFileDialog*>(QApplication::activeModalWidget());assert(picker);picker->selectFile(project);static_cast<QDialog*>(picker)->accept();});
    action(window,"Neu")->trigger();
    assert(db.isOpen() && db.databaseName()==project);
    QSqlQuery check(db);
    auto* explorer=window.findChild<QTreeWidget*>("database-explorer");assert(explorer);
    const auto find=[&](const QString& kind,const QString& name) {
        QTreeWidgetItem* result=nullptr;
        for(QTreeWidgetItemIterator it(explorer);*it;++it) if((*it)->data(0,Qt::UserRole).toString()==kind && (*it)->text(0)==name) {assert(!result);result=*it;}
        assert(result);explorer->setCurrentItem(result);return result;
    };
    const auto open=[&](const QString& kind,const QString& name) {
        auto* item=find(kind,name);assert(QMetaObject::invokeMethod(explorer,"itemDoubleClicked",Qt::DirectConnection,Q_ARG(QTreeWidgetItem*,item),Q_ARG(int,0)));QApplication::processEvents();
    };
    const auto table=[&](const QString& title,const QList<QPair<QString,QString>>& fields) {
        QTimer::singleShot(0,&window,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-table-designer");
            dialog->findChild<QLineEdit*>("native-table-name")->setText(title);
            auto* grid=dialog->findChild<QTableWidget*>("native-table-fields");
            for(int i=0;i<fields.size();++i) {
                if(i) dialog->findChild<QPushButton*>("native-table-add-field")->click();
                grid->item(i,0)->setText(fields[i].first);
                qobject_cast<QComboBox*>(grid->cellWidget(i,1))->setCurrentText(fields[i].second);
            }
            dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Save)->click();
        });
        action(window,"+ Tabelle")->trigger();assert(db.tables().contains(title));
    };
    table("author_parent",{{"label","TEXT"}});
    table("author_detail",{{"parent_id","INTEGER"},{"amount","CURRENCY"},{"note","TEXT"}});
    find("table","author_parent");
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-relation-designer");
        dialog->findChild<QComboBox*>("native-relation-parent")->setCurrentText("author_parent");
        dialog->findChild<QComboBox*>("native-relation-child")->setCurrentText("author_detail");
        dialog->findChild<QLineEdit*>("native-relation-name")->setText("AuthorRelation");
        auto* grid=dialog->findChild<QTableWidget*>("native-relation-fields");assert(grid && grid->rowCount()==1);
        qobject_cast<QComboBox*>(grid->cellWidget(0,0))->setCurrentText("id");
        qobject_cast<QComboBox*>(grid->cellWidget(0,1))->setCurrentText("parent_id");
        assert(dialog->findChild<QCheckBox*>("native-relation-integrity")->isChecked());
        dialog->findChild<QPushButton*>("native-relation-create")->click();
        assert(dialog->findChild<QTableWidget*>("native-relation-list")->rowCount()==1);dialog->reject();
    });
    window.findChild<QAction*>("native-relations-edit")->trigger();
    assert(check.exec("PRAGMA foreign_key_list(author_detail)") && check.next() && check.value(2).toString()=="author_parent");check.finish();

    const QString query="PARAMETERS minimum Currency; SELECT d.id,d.amount,p.label FROM author_detail AS d INNER JOIN author_parent AS p ON d.parent_id=p.id WHERE d.amount>=minimum ORDER BY d.id";
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-query-designer");
        auto* editor=dialog->findChild<QPlainTextEdit*>("native-query-sql");
        auto* run=dialog->findChild<QPushButton*>("native-query-run");assert(editor && run);
        for(const auto* insert:{"INSERT INTO author_parent(label) VALUES('North')","INSERT INTO author_parent(label) VALUES('South')",
            "INSERT INTO author_detail(parent_id,amount,note) VALUES(1,CCur('0.1001'),'alpha')",
            "INSERT INTO author_detail(parent_id,amount,note) VALUES(1,CCur('0.2002'),NULL)",
            "INSERT INTO author_detail(parent_id,amount,note) VALUES(2,CCur('0.3003'),'beta')",
            "INSERT INTO author_detail(parent_id,amount,note) VALUES(2,NULL,'missing')"}) {
            editor->setPlainText(insert);run->click();
        }
        dialog->findChild<QLineEdit*>("native-query-name")->setText("Author amounts");editor->setPlainText(query);
        dialog->findChild<QPushButton*>("native-query-save")->click();
    });
    action(window,"+ Abfrage")->trigger();
    assert(check.exec("SELECT COUNT(*) FROM author_detail") && check.next() && check.value(0).toInt()==4);check.finish();
    assert(!check.exec("INSERT INTO author_detail(parent_id,amount) VALUES(999,0)"));check.finish();
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-form-designer");
        dialog->findChild<QLineEdit*>("native-form-name")->setText("Author entry");
        dialog->findChild<QComboBox*>("native-form-source")->setCurrentText("author_detail");
        auto* fields=dialog->findChild<QListWidget*>("native-form-fields");assert(fields && fields->count()==4 && fields->item(3)->data(Qt::UserRole).toString()=="id" && fields->item(3)->checkState()==Qt::Unchecked);
        fields->item(3)->setCheckState(Qt::Checked);
        dialog->findChild<QPlainTextEdit*>("native-form-vba")->setPlainText(
            "Private Sub Form_BeforeUpdate(Cancel As Integer)\nIf Me!amount < 0 Then Cancel = True\nEnd Sub\n"
            "Private Sub Form_AfterUpdate()\nMe.Tag = \"saved-entry\"\nEnd Sub\n");
        dialog->findChild<QPushButton*>("native-form-save")->click();
    });
    action(window,"+ Formular")->trigger();
    const auto locate=[&](const QString& name) {
        QPointer<AccessFormPreview> result;
        for(const auto& item:AccessFormPreview::projectDocuments(db)) if(item && item->documentName()==name) {assert(!result);result=item;}
        assert(result);return result;
    };
    open("form","Author entry");auto form=locate("Author entry");
    auto* amount=form->findChild<QLineEdit*>("access-control-amount");
    auto* id=form->findChild<QLineEdit*>("access-control-id");
    auto* save=form->findChild<QPushButton*>("access-save-record");
    assert(amount && id && id->isReadOnly() && save && id->text()=="1");
    amount->setFocus();amount->selectAll();QTest::keyClicks(amount,"-0.5005");QTest::mouseClick(save,Qt::LeftButton);
    assert(check.exec("SELECT amount FROM author_detail WHERE id=1") && check.next() && qtFieldValue(check.value(0),"CURRENCY_REAL").currencyUnits==1001);check.finish();
    assert(form->hasUnsavedChanges());(void)makePreviewFormObject(*form)->member("Undo",{});
    amount->setFocus();amount->selectAll();QTest::keyClicks(amount,"0.4004");QTest::mouseClick(save,Qt::LeftButton);
    assert(form->eventResult("AfterUpdate") && form->eventResult("AfterUpdate")->status==VbaExecutionStatus::Completed);
    assert(makePreviewFormObject(*form)->member("Tag",{}).asText()=="saved-entry");
    assert(check.exec("SELECT amount FROM author_detail WHERE id=1") && check.next() && qtFieldValue(check.value(0),"CURRENCY_REAL").currencyUnits==4004);check.finish();
    assert(form->close());dispose();
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-report-designer");
        dialog->findChild<QLineEdit*>("native-report-name")->setText("Author report");
        dialog->findChild<QPlainTextEdit*>("native-report-sql")->setPlainText("SELECT parent_id,amount,note FROM author_detail ORDER BY id");
        dialog->findChild<QLineEdit*>("native-report-footer-expression")->setText(R"EXPR(="TOTAL:" & CStr(Sum([amount])) & ":" & CStr(Count(*)))EXPR");
        QTimer::singleShot(0,dialog,[&] {
            auto* groups=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(groups && groups->objectName()=="native-report-group-designer");
            groups->findChild<QPushButton*>("native-report-group-add")->click();
            auto* grid=groups->findChild<QTableWidget*>("native-report-groups-list");
            qobject_cast<QComboBox*>(grid->cellWidget(0,0))->setCurrentText("parent_id");
            qobject_cast<QLineEdit*>(grid->cellWidget(0,3))->setText(R"EXPR(="GROUP:" & CStr(Sum([amount])))EXPR");
            groups->findChild<QDialogButtonBox*>("native-report-group-buttons")->button(QDialogButtonBox::Ok)->click();
        });
        dialog->findChild<QPushButton*>("native-report-group-design")->click();
        dialog->findChild<QPushButton*>("native-report-save")->click();
    });
    action(window,"+ Bericht")->trigger();
    phase("authored: initial form and report saved");
    // Close/reopen before evaluating the saved query and report. This ensures
    // the whole application runs from durable definitions rather than drafts.
    openProject(window,oldProject);
    assert(window.openNativeProjectFile(project) && db.databaseName()==project);
    assert(check.exec("SELECT id,amount,note FROM author_detail ORDER BY id"));
    const QList<qint64> expected{4004,2002,3003};
    for(int i=0;i<expected.size();++i) {assert(check.next() && check.value(0).toInt()==i+1 && qtFieldValue(check.value(1),"CURRENCY_REAL").currencyUnits==expected[i]);assert(check.isNull(2)==(i==1));}
    assert(check.next() && check.value(0).toInt()==4 && check.isNull(1) && !check.next());check.finish();
    find("query","Author amounts");
    auto* resultAction=window.findChild<QAction*>("native-query-open-readonly");assert(resultAction && resultAction->isEnabled());
    auto* tabs=window.findChild<QTabWidget*>();assert(tabs);const auto previousTabs=tabs->count();
    QTimer::singleShot(0,&window,[&] {auto* input=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(input);input->reject();});
    open("query","Author amounts");assert(tabs->count()==previousTabs);
    phase("authored: project reopened and scoped query checked");
    // A changed saved SQL definition while the parameter dialog is open
    // must not be evaluated through the previously compiled SELECT.
    QSqlQuery revision(db);assert(revision.exec("SELECT definition FROM main._la_objects WHERE kind='query' AND name='Author amounts'") && revision.next());
    const auto originalQueryDefinition=revision.value(0).toByteArray();revision.finish();
    bool stalePrompt=false;QTimer dismissPrompt;dismissPrompt.setInterval(1);QObject::connect(&dismissPrompt,&QTimer::timeout,&window,[&] {
        if(auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget())) {assert(box->text().contains("Parametereingabe"));stalePrompt=true;box->accept();}
    });
    QTimer::singleShot(0,&window,[&] {
        auto* input=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(input);
        auto changed=QJsonDocument::fromJson(originalQueryDefinition).object();changed.insert("sql","SELECT 99");
        assert(revision.prepare("UPDATE main._la_objects SET definition=? WHERE kind='query' AND name='Author amounts'"));revision.addBindValue(QJsonDocument(changed).toJson(QJsonDocument::Compact));assert(revision.exec());revision.finish();
        input->setTextValue("0.3");input->accept();
    });
    dismissPrompt.start();open("query","Author amounts");dismissPrompt.stop();assert(stalePrompt && tabs->count()==previousTabs);
    assert(revision.prepare("UPDATE main._la_objects SET definition=? WHERE kind='query' AND name='Author amounts'"));revision.addBindValue(originalQueryDefinition);assert(revision.exec());revision.finish();
    QTimer::singleShot(0,&window,[&] {
        auto* input=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(input);input->setTextValue("0.3");input->accept();
    });
    open("query","Author amounts");assert(tabs->count()==previousTabs+1 && tabs->currentWidget());
    resultAction->trigger();assert(tabs->count()==previousTabs+1); // explicit read-only action reuses same tab
    auto* out=tabs->currentWidget()->findChild<QTableView*>("native-query-view");assert(out && out->model()->rowCount()==2);
    assert(out->model()->index(0,0).data().toInt()==1 && out->model()->index(1,0).data().toInt()==3);
    assert(out->model()->index(0,2).data().toString()=="North" && out->model()->index(1,2).data().toString()=="South");
    phase("authored: parameter and query identity checked");
    // A new designer may not overwrite a saved query simply by typing
    // the same name. An action query opens its design, never runs on
    // activation in the navigator.
    QTimer::singleShot(0,&window,[&] {
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-query-designer");
        auto* name=editor->findChild<QLineEdit*>("native-query-name");auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");
        auto* saveQuery=editor->findChild<QPushButton*>("native-query-save");
        name->setText("Author amounts");source->setPlainText("SELECT 999");
        QTimer::singleShot(0,editor,[]{auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box && box->text().contains("existiert"));box->accept();});
        saveQuery->click();assert(editor->isVisible());
        assert(revision.exec("SELECT definition FROM main._la_objects WHERE kind='query' AND name='Author amounts'") && revision.next() && revision.value(0).toByteArray()==originalQueryDefinition);revision.finish();
        name->setText("Author action");source->setPlainText("UPDATE author_detail SET note='unsafe' WHERE id=1");saveQuery->click();
    }); action(window,"+ Abfrage")->trigger();
    QTimer::singleShot(0,&window,[&] {
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-query-designer");
        assert(editor->findChild<QPlainTextEdit*>("native-query-sql")->toPlainText().startsWith("UPDATE"));editor->reject();
    });open("query","Author action");
    assert(check.exec("SELECT note FROM author_detail WHERE id=1") && check.next() && check.value(0).toString()=="alpha");check.finish();
    assert(window.deleteDatabaseObject(1,"Author action").value("error").toInt()==0);
    // The simple keyed projection is opened as a real editable datasheet.
    QTimer::singleShot(0,&window,[&] {
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText("Author edit");
        editor->findChild<QPlainTextEdit*>("native-query-sql")->setPlainText("SELECT id,parent_id,amount,note FROM author_detail ORDER BY id");
        editor->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    auto* entry=find("query","Author edit");explorer->setFocus();QTest::keyClick(explorer,Qt::Key_Return);QApplication::processEvents();
    auto* editPage=tabs->currentWidget();assert(editPage && editPage->property("la_editable_query").toBool());
    auto* view=editPage->findChild<QTableView*>();auto* editable=qobject_cast<linaccess::AccessTableModel*>(view->model());assert(editable && !editable->isReadOnly());
    assert(editable->setData(editable->index(0,editable->fieldIndex("note")),"changed in datasheet"));
    // The actual context menu opens Design after the validated data page
    // closes. Saving a stale SQL draft is refused, while a later fresh save
    // can keep unrelated stored metadata (covered by existing designer test).
    explorer->setCurrentItem(entry);explorer->scrollToItem(entry);const auto position=explorer->visualItemRect(entry).center();
    bool inDesign=false;
    QTimer::singleShot(0,&window,[&] {
        auto* menu=qobject_cast<QMenu*>(QApplication::activePopupWidget());assert(menu && menu->objectName()=="native-explorer-context");
        auto* design=menu->findChild<QAction*>("navigator-design");assert(design);
        QTimer::singleShot(0,&window,[&] {
            auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-query-designer");
            assert(editor->findChild<QLineEdit*>("native-query-name")->isReadOnly());
            assert(check.exec("SELECT note FROM author_detail WHERE id=1") && check.next() && check.value(0).toString()=="changed in datasheet");check.finish();
            auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");auto* saveQuery=editor->findChild<QPushButton*>("native-query-save");
            assert(revision.exec("SELECT definition FROM main._la_objects WHERE kind='query' AND name='Author edit'") && revision.next());const auto prior=revision.value(0).toByteArray();revision.finish();
            auto changed=QJsonDocument::fromJson(prior).object();changed.insert("sql","SELECT id FROM author_detail");
            assert(revision.prepare("UPDATE main._la_objects SET definition=? WHERE kind='query' AND name='Author edit'"));revision.addBindValue(QJsonDocument(changed).toJson(QJsonDocument::Compact));assert(revision.exec());revision.finish();
            source->setPlainText("SELECT * FROM author_detail ORDER BY id");
            QTimer::singleShot(0,editor,[]{auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box && box->text().contains("SQL-Entwurf wurde geändert"));box->accept();});
            saveQuery->click();assert(editor->isVisible());
            assert(revision.prepare("UPDATE main._la_objects SET definition=? WHERE kind='query' AND name='Author edit'"));revision.addBindValue(prior);assert(revision.exec());revision.finish();
            inDesign=true;saveQuery->click();
        });
        menu->setActiveAction(design);QTest::keyClick(menu,Qt::Key_Return);
    });
    assert(QMetaObject::invokeMethod(explorer,"customContextMenuRequested",Qt::DirectConnection,Q_ARG(QPoint,position)) && inDesign);
    open("query","Author edit");editPage=tabs->currentWidget();assert(editPage && editPage->property("la_editable_query").toBool());
    view=editPage->findChild<QTableView*>();editable=qobject_cast<linaccess::AccessTableModel*>(view->model());assert(editable && editable->setData(editable->index(0,editable->fieldIndex("note")),"alpha"));
    find("query","Author edit");
    // As with opening the actual View menu, refresh action availability after
    // the modal designer has closed (selection may not have changed).
    auto* viewMenu=window.findChild<QMenu*>("native-view-menu");assert(viewMenu);
    assert(QMetaObject::invokeMethod(viewMenu,"aboutToShow",Qt::DirectConnection));assert(resultAction->isEnabled());resultAction->trigger();
    if(!tabs->currentWidget() || tabs->currentWidget()->property("la_query_data_mode").toInt()!=2) qWarning()<<"read-only switch:"<<window.statusBar()->currentMessage();
    assert(tabs->currentWidget() && tabs->currentWidget()->property("la_query_data_mode").toInt()==2);
    assert(check.exec("SELECT note FROM author_detail WHERE id=1") && check.next() && check.value(0).toString()=="alpha");check.finish();
    assert(window.closeQueryDocument(1,"Author edit",0).value("error").toInt()==0);
    assert(window.deleteDatabaseObject(1,"Author edit").value("error").toInt()==0);
    phase("authored: editable query and stale SQL checked");
    // Native form/report creation and later editing share strict catalog
    // revision semantics. A case-insensitive duplicate is not an implicit
    // overwrite, nor can a stale design replace an externally modified row.
    for(const auto& kind:{QString("form"),QString("report")}) {
        const bool isForm=kind=="form";const auto object=isForm ? QString("Author entry") : QString("Author report");
        const auto dialogName="native-"+kind+"-designer",nameId="native-"+kind+"-name",saveId="native-"+kind+"-save";
        const auto getDefinition=[&] {
            QSqlQuery q(db);assert(q.prepare("SELECT definition FROM main._la_objects WHERE kind=? AND name=?"));q.addBindValue(kind);q.addBindValue(object);
            assert(q.exec() && q.next());return q.value(0).toByteArray();
        };
        const auto original=getDefinition();
        const auto replaceDefinition=[&](const QByteArray& bytes) {
            QSqlQuery q(db);assert(q.prepare("UPDATE main._la_objects SET definition=? WHERE kind=? AND name=?"));q.addBindValue(bytes);q.addBindValue(kind);q.addBindValue(object);assert(q.exec() && q.numRowsAffected()==1);
        };
        const auto dismiss=[&](QDialog* editor,const QString& expected) {
            QTimer::singleShot(0,editor,[expected] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box && box->text().contains(expected));box->accept();});
        };
        QTimer::singleShot(0,&window,[&] {
            auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()==dialogName);
            editor->findChild<QLineEdit*>(nameId)->setText(object.toUpper());
            if(!isForm) editor->findChild<QPlainTextEdit*>("native-report-sql")->setPlainText("SELECT id FROM author_detail");
            dismiss(editor,"existiert");editor->findChild<QPushButton*>(saveId)->click();
            assert(editor->isVisible() && getDefinition()==original);
            QTimer::singleShot(0,editor,[] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box && box->objectName()=="native-designer-close");box->button(QMessageBox::Discard)->click();});
            editor->reject();
        });
        action(window,isForm ? "+ Formular" : "+ Bericht")->trigger();
        find(kind,object);auto* editAction=window.findChild<QAction*>("native-"+kind+"-edit");assert(editAction);
        assert(QMetaObject::invokeMethod(viewMenu,"aboutToShow",Qt::DirectConnection) && editAction->isEnabled());
        QTimer::singleShot(0,&window,[&] {
            auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()==dialogName);
            auto* name=editor->findChild<QLineEdit*>(nameId);assert(name->isReadOnly() && name->text()==object);
            const auto key=isForm ? QString("caption") : QString("title");auto* label=editor->findChild<QLineEdit*>(isForm ? "native-form-caption" : "native-report-title");assert(label);
            auto external=QJsonDocument::fromJson(original).object();external.insert(key,"EXTERNAL revision");const auto externalBytes=QJsonDocument(external).toJson(QJsonDocument::Compact);replaceDefinition(externalBytes);
            label->setText("LOCAL draft");dismiss(editor,"Entwurf wurde geändert");editor->findChild<QPushButton*>(saveId)->click();
            assert(editor->isVisible() && getDefinition()==externalBytes);
            // Restore the exact original BLOB-typed row to test storage
            // representation as well as a fresh edit of its native definition.
            replaceDefinition(original);label->setText(QJsonDocument::fromJson(original).object().value(key).toString());
            editor->findChild<QPushButton*>(saveId)->click();
        });
        editAction->trigger();
        assert(QJsonDocument::fromJson(getDefinition()).object().value(isForm ? "caption" : "title")==QJsonDocument::fromJson(original).object().value(isForm ? "caption" : "title"));
    }
    open("report","Author report");auto report=locate("Author report");
    const auto total=makePreviewControlsObject(*report)->member("Item",{VbaValue::string("native_report_summary")}).object->member("Value",{});
    assert(total.asText()=="TOTAL:0.9009:4");
    const auto pdf=directory.filePath("author.pdf");assert(report->exportReportPdf(pdf));
    const auto reader=QStandardPaths::findExecutable("pdftotext");
    if(!reader.isEmpty()) {
        QProcess text;text.start(reader,{"-layout",pdf,"-"});assert(text.waitForFinished(10000) && text.exitCode()==0);
        const auto output=QString::fromUtf8(text.readAllStandardOutput());
        assert(output.count("GROUP:0.6006")==1 && output.count("GROUP:0.3003")==1 && output.count("TOTAL:0.9009:4")==1);
    }
    assert(report->close());dispose();
    open("form","Author entry");form=locate("Author entry");assert(form->hasDataSource());
    assert(form->findChild<QLineEdit*>("access-control-amount")->text()=="0.4004");
    assert(form->close());dispose();
    // Manage the actual saved native objects without ever copying rows or
    // changing their definitions: GUI, VBA and native macros share the path.
    const auto definition=[&](const QString& kind,const QString& name) {
        QSqlQuery q(db);assert(q.prepare("SELECT definition FROM main._la_objects WHERE kind=? AND name=?"));q.addBindValue(kind);q.addBindValue(name);assert(q.exec());return q.next()?q.value(0).toByteArray():QByteArray{};
    };
    phase("authored: original native form/report edits and catalog checked");
    // Author a separate cumulative group footer without changing the existing
    // report's ordinary per-group totals. Save, reopen and export the result.
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-report-designer");
        dialog->findChild<QLineEdit*>("native-report-name")->setText("Author cumulative footer");
        dialog->findChild<QPlainTextEdit*>("native-report-sql")->setPlainText("SELECT parent_id,amount FROM author_detail ORDER BY id DESC");
        dialog->findChild<QLineEdit*>("native-report-footer-expression")->setText("=Count(*)");dialog->findChild<QLineEdit*>("native-report-footer-format")->setText("0000");
        QTimer::singleShot(0,dialog,[&] {
            auto* groups=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(groups && groups->objectName()=="native-report-group-designer");
            groups->findChild<QPushButton*>("native-report-group-add")->click();auto* grid=groups->findChild<QTableWidget*>("native-report-groups-list");
            qobject_cast<QComboBox*>(grid->cellWidget(0,0))->setCurrentText("parent_id");qobject_cast<QLineEdit*>(grid->cellWidget(0,3))->setText("=Sum([amount])");
            auto* running=qobject_cast<QCheckBox*>(grid->cellWidget(0,8));assert(running && !running->isChecked());running->setChecked(true);
            qobject_cast<QLineEdit*>(grid->cellWidget(0,9))->setText("0.000000");
            groups->findChild<QDialogButtonBox*>("native-report-group-buttons")->button(QDialogButtonBox::Ok)->click();
        });dialog->findChild<QPushButton*>("native-report-group-design")->click();dialog->findChild<QPushButton*>("native-report-save")->click();
    });action(window,"+ Bericht")->trigger();
    const auto formatted=QJsonDocument::fromJson(definition("report","Author cumulative footer")).object();
    assert(formatted.value("groups").toArray()[0].toObject().value("footer_running_sum").toBool() && formatted.value("groups").toArray()[0].toObject().value("footer_format").toString()=="0.000000" && formatted.value("footer_format").toString()=="0000");
    open("report","Author cumulative footer");auto cumulative=locate("Author cumulative footer");const auto cumulativePdf=directory.filePath("author-cumulative.pdf");assert(cumulative->hasDataSource() && cumulative->exportReportPdf(cumulativePdf));
    if(!reader.isEmpty()) {QProcess p;p.start(reader,{"-layout",cumulativePdf,"-"});assert(p.waitForFinished(10000) && p.exitCode()==0);const auto text=QString::fromUtf8(p.readAllStandardOutput());assert(text.count("0.600600")==1 && text.count("0.900900")==1 && text.indexOf("0.600600")<text.indexOf("0.900900") && text.contains("0004"));}
    assert(cumulative->close());dispose();assert(window.deleteDatabaseObject(3,"Author cumulative footer").value("error").toInt()==0);
    // Actual design/record-source/group/PDF route for non-Sum aggregate formats.
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-report-designer");
        dialog->findChild<QLineEdit*>("native-report-name")->setText("Author formatted aggregates");
        dialog->findChild<QPlainTextEdit*>("native-report-sql")->setPlainText("SELECT parent_id,amount,note FROM author_detail ORDER BY id");
        dialog->findChild<QLineEdit*>("native-report-footer-expression")->setText("=Count([note])");dialog->findChild<QLineEdit*>("native-report-footer-format")->setText("0000");
        QTimer::singleShot(0,dialog,[&] {
            auto* groups=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(groups&&groups->objectName()=="native-report-group-designer");
            groups->findChild<QPushButton*>("native-report-group-add")->click();auto* grid=groups->findChild<QTableWidget*>("native-report-groups-list");
            qobject_cast<QComboBox*>(grid->cellWidget(0,0))->setCurrentText("parent_id");qobject_cast<QLineEdit*>(grid->cellWidget(0,3))->setText("=Max([amount])");
            qobject_cast<QLineEdit*>(grid->cellWidget(0,9))->setText("0.000000");groups->findChild<QDialogButtonBox*>("native-report-group-buttons")->button(QDialogButtonBox::Ok)->click();
        });dialog->findChild<QPushButton*>("native-report-group-design")->click();dialog->findChild<QPushButton*>("native-report-save")->click();
    });action(window,"+ Bericht")->trigger();
    const auto aggregates=QJsonDocument::fromJson(definition("report","Author formatted aggregates")).object();
    assert(aggregates.value("footer_expression").toString()=="=Count([note])"&&aggregates.value("footer_format").toString()=="0000"&&aggregates.value("groups").toArray()[0].toObject().value("footer_format").toString()=="0.000000");
    open("report","Author formatted aggregates");auto aggregateReport=locate("Author formatted aggregates");
    assert(aggregateReport->hasDataSource()&&makePreviewControlsObject(*aggregateReport)->member("Item",{VbaValue::string("native_report_summary")}).object->member("Value",{}).asNumber()==3);
    const auto aggregatePdf=directory.filePath("author-aggregate-formats.pdf");assert(aggregateReport->exportReportPdf(aggregatePdf));
    if(!reader.isEmpty()) {QProcess p;p.start(reader,{"-layout",aggregatePdf,"-"});assert(p.waitForFinished(10000)&&p.exitCode()==0);const auto text=QString::fromUtf8(p.readAllStandardOutput());assert(text.count("0.400400")==1&&text.count("0.300300")==1&&text.contains("0003"));}
    assert(aggregateReport->close());dispose();assert(window.deleteDatabaseObject(3,"Author formatted aggregates").value("error").toInt()==0);
    phase("authored: formatted aggregate footers checked");
    const auto formDef=definition("form","Author entry"),reportDef=definition("report","Author report"),queryDef=definition("query","Author amounts");assert(!formDef.isEmpty() && !reportDef.isEmpty() && !queryDef.isEmpty());
    auto* copyAction=window.findChild<QAction*>("native-document-copy");
    find("form","Author entry");assert(copyAction && copyAction->isEnabled());
    QTimer::singleShot(0,&window,[&] {auto* input=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(input && input->objectName()=="native-document-copy-dialog");input->setTextValue("Entry copy");input->reject();});
    copyAction->trigger();assert(definition("form","Entry copy").isEmpty());
    QTimer::singleShot(0,&window,[&] {auto* input=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(input && input->objectName()=="native-document-copy-dialog");input->setTextValue("Entry copy");input->accept();});
    copyAction->trigger();assert(definition("form","Entry copy")==formDef);
    linaccess::NativeStandardModuleHost host(&window,db,[]{});
    auto commands=host.applicationObject()->member("DoCmd",{}).object;
    const auto invokeCopy=[&](const VbaValue& dest,const QString& target,int kind,const QString& source) {
        commands->member("CopyObject",{dest,VbaValue::string(target.toStdString()),VbaValue::integer(kind),VbaValue::string(source.toStdString())});
    };
    invokeCopy(VbaValue::missing(),"Report copy",3,"Author report");
    assert(definition("report","Report copy")==reportDef);
    auto queryPage=linaccess::datasheet_page_store::defaults();queryPage.setOrientation(QPageLayout::Landscape);
    linaccess::datasheet_page_store::save(db,"query","Author amounts",linaccess::datasheet_page_store::read(db,"query","Author amounts"),queryPage);
    const auto queryPageRaw=linaccess::datasheet_page_store::read(db,"query","Author amounts").raw;
    // Actual VBA method with omitted DestinationDatabase and named arguments.
    AccessFormPreview copier("Native copy caller",R"FORM(Begin Form
End
)FORM",R"VBA(Sub CopySaved()
DoCmd.CopyObject NewName:="Query copy", SourceObjectType:=acQuery, SourceObjectName:="Author amounts"
End Sub
)VBA",db,&window);
    std::vector<VbaValue> none;assert(copier.executeProcedure("CopySaved",none).status==VbaExecutionStatus::Completed);
    assert(definition("query","Query copy")==queryDef && linaccess::datasheet_page_store::read(db,"query","Query copy").raw==queryPageRaw && copier.close());dispose();
    phase("authored: cumulative footer and native object copy checked");
    // Import-format SQL source stays immutable while an explicitly independent
    // copy is edited in the real designer and executed from the saved catalog.
    const QString importedName="Archived SQL original",copiedName="Archived SQL editable",runtimeName="Archived SQL runtime";
    const QByteArray originalSql("SELECT id FROM author_detail\r\nORDER BY id;");
    const QString renderedOriginalSql=QString::fromUtf8(originalSql).replace("\r\n","\n");
    const auto importedId=artifact(db,"query",importedName,originalSql);
    assert(check.prepare("UPDATE main._la_access_artifacts SET format='access-query-sql' WHERE id=?"));
    check.addBindValue(importedId);assert(check.exec());check.finish();
    action(window,"Aktualisieren")->trigger();
    const auto importedRevision=linaccess::findImportedQueryCopy(db,importedName);
    assert(importedRevision && importedRevision->sql==QString::fromUtf8(originalSql));
    const auto setArchiveSql=[&](const QByteArray& source) {
        QSqlQuery write(db);assert(write.prepare("UPDATE main._la_access_artifacts SET source_bytes=? WHERE id=?"));
        write.addBindValue(source);write.addBindValue(importedId);assert(write.exec() && write.numRowsAffected()==1);
    };
    setArchiveSql("SELECT 999 AS id");
    int staleCode=0;try {(void)linaccess::copyImportedQuery(db,*importedRevision,"Stale SQL copy");}catch(const VbaRuntimeError& error){staleCode=error.number;}
    assert(staleCode==3420 && definition("query","Stale SQL copy").isEmpty());setArchiveSql(originalSql);
    QTreeWidgetItem* archivedQuery=nullptr;
    for(QTreeWidgetItemIterator it(explorer);*it;++it) if((*it)->data(0,Qt::UserRole).toString()=="access_artifact"
            && (*it)->data(0,Qt::UserRole+1).toInt()==importedId) {archivedQuery=*it;break;}
    assert(archivedQuery);explorer->setCurrentItem(archivedQuery);assert(copyAction->isEnabled());
    QTimer::singleShot(0,&window,[&] {auto* input=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(input && input->objectName()=="native-document-copy-dialog");input->setTextValue(copiedName);input->accept();});
    copyAction->trigger();
    auto copiedDefinition=QJsonDocument::fromJson(definition("query",copiedName)).object();
    const auto provenance=copiedDefinition.value("imported_query_origin").toObject();
    assert(copiedDefinition.value("sql").toString()==QString::fromUtf8(originalSql) && provenance.value("name").toString()==importedName
           && provenance.value("source_sha256").toString()==importedRevision->sourceSha
           && provenance.value("sql_sha256").toString()==QString::fromLatin1(importedRevision->bytesHash));
    invokeCopy(VbaValue::missing(),runtimeName,1,importedName);
    assert(definition("query",runtimeName)==definition("query",copiedName));
    assert(window.copyDatabaseObject("author_detail",1,importedName).value("error").toInt()==3010);
    assert(window.copyDatabaseObject(importedName,1,importedName).value("error").toInt()==3251);
    find("query",copiedName);auto* copiedEdit=window.findChild<QAction*>("native-query-edit");assert(copiedEdit);
    assert(QMetaObject::invokeMethod(viewMenu,"aboutToShow",Qt::DirectConnection) && copiedEdit->isEnabled());
    const QString updatedSql="SELECT id FROM author_detail WHERE 1=0";
    QTimer::singleShot(0,&window,[&] {
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-query-designer");
        auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");
        assert(source && source->toPlainText()==renderedOriginalSql);
        source->setPlainText(updatedSql);editor->findChild<QPushButton*>("native-query-save")->click();
    });copiedEdit->trigger();
    copiedDefinition=QJsonDocument::fromJson(definition("query",copiedName)).object();
    assert(copiedDefinition.value("sql").toString()==updatedSql && copiedDefinition.value("imported_query_origin").toObject()==provenance);
    assert(linaccess::findImportedQueryCopy(db,importedName)==importedRevision);
    auto importedDatabase=linaccess::makeDaoDatabase(db);
    for(const auto& name:{importedName,copiedName,runtimeName}) {
        auto def=importedDatabase->member("QueryDefs",{VbaValue::string(name.toStdString())}).object;
        auto rows=def->member("OpenRecordset",{VbaValue::numeric(4)}).object;
        if(!rows->member("EOF",{}).truthy()) rows->member("MoveLast",{});
        assert(rows->member("RecordCount",{}).asNumber()==(name==copiedName?0:4));rows->member("Close",{});
    }
    assert(window.deleteDatabaseObject(1,copiedName).value("error").toInt()==0 && window.deleteDatabaseObject(1,runtimeName).value("error").toInt()==0);
    assert(linaccess::findImportedQueryCopy(db,importedName)==importedRevision);
    // The logical name can also be explicitly edited as a reversible SELECT
    // overlay; the archived row is still inspectable and unchanged.
    action(window,"Alle schließen")->trigger();dispose();assert(tabs->count()==0);
    auto allQueries=host.applicationObject()->member("CurrentData",{}).object->member("AllQueries",{}).object;
    const auto originalQueryCount=allQueries->member("Count",{}).asNumber();
    archivedQuery=nullptr;for(QTreeWidgetItemIterator it(explorer);*it;++it)if((*it)->data(0,Qt::UserRole).toString()=="access_artifact"
        &&(*it)->data(0,Qt::UserRole+1).toInt()==importedId){archivedQuery=*it;break;}
    assert(archivedQuery);explorer->setCurrentItem(archivedQuery);
    auto* overlayAction=window.findChild<QAction*>("native-query-edit");
    auto* restoreAction=window.findChild<QAction*>("native-query-overlay-restore");
    assert(overlayAction&&restoreAction&&QMetaObject::invokeMethod(viewMenu,"aboutToShow",Qt::DirectConnection)&&overlayAction->isEnabled());
    {
        AccessFormPreview hidden("Overlay guard form",QByteArray("Begin Form\nEnd\n"),{},db,&window);
        hidden.show();QApplication::processEvents();hidden.hide();
        assert(AccessFormPreview::projectObjectLoaded(db,linaccess::AccessDocumentKind::Form,"Overlay guard form"));
        assert(QMetaObject::invokeMethod(viewMenu,"aboutToShow",Qt::DirectConnection)&&!overlayAction->isEnabled());
        assert(hidden.close());
    }
    assert(QMetaObject::invokeMethod(viewMenu,"aboutToShow",Qt::DirectConnection)&&overlayAction->isEnabled());
    phase("authored: imported query copy and overlay checked");
    // Import and native queries use the same SQL designer. Untouched close
    // and unchanged save (including CRLF normalized by Qt) keep only the
    // original archive definition and don't establish a logical override.
    const auto editorState=[&] {
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-query-designer");
        auto* name=editor->findChild<QLineEdit*>("native-query-name");auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");
        assert(name&&name->isReadOnly()&&name->text()==importedName&&source&&source->toPlainText()==renderedOriginalSql);
        return editor;
    };
    QTimer::singleShot(0,&window,[&]{editorState()->reject();});overlayAction->trigger();
    assert(definition("query",importedName).isEmpty()&&linaccess::findImportedQueryCopy(db,importedName)==importedRevision);
    QTimer::singleShot(0,&window,[&]{editorState()->findChild<QPushButton*>("native-query-save")->click();});overlayAction->trigger();
    assert(definition("query",importedName).isEmpty()&&linaccess::accessQuerySource(db,importedName)==QString::fromUtf8(originalSql));
    QTimer::singleShot(0,&window,[&]{
        auto* editor=editorState();auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");
        auto* save=editor->findChild<QPushButton*>("native-query-save");
        source->setPlainText("SELECT id FROM author_detail WHERE id=1");
        editor->setProperty("la_editor_keep_open",true);save->click();assert(editor->isVisible());
        assert(linaccess::accessQuerySource(db,importedName)=="SELECT id FROM author_detail WHERE id=1");
        source->setPlainText(updatedSql);editor->setProperty("la_editor_keep_open",false);save->click();
    });overlayAction->trigger();
    const auto activeOverlay=definition("query",importedName);assert(!activeOverlay.isEmpty()&&allQueries->member("Count",{}).asNumber()==originalQueryCount);
    assert(linaccess::importedQuerySourceRevision(db,importedName)==importedRevision);
    bool activeOwned=false;assert(linaccess::accessQuerySource(db,importedName,nullptr,&activeOwned)==updatedSql&&activeOwned);
    auto overlayDef=importedDatabase->member("QueryDefs",{VbaValue::string(importedName.toStdString())}).object;
    auto overlayRows=overlayDef->member("OpenRecordset",{VbaValue::integer(4)}).object;
    assert(overlayRows->member("EOF",{}).truthy());overlayRows->member("Close",{});
    invokeCopy(VbaValue::missing(),"Overlay SQL copy",1,importedName);
    assert(!QJsonDocument::fromJson(definition("query","Overlay SQL copy")).object().contains("imported_query_overlay"));
    assert(window.deleteDatabaseObject(1,"Overlay SQL copy").value("error").toInt()==0);
    find("query",importedName);assert(QMetaObject::invokeMethod(viewMenu,"aboutToShow",Qt::DirectConnection)&&restoreAction->isEnabled());
    QTimer::singleShot(0,&window,[&] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box&&box->objectName()=="native-query-overlay-restore-confirm");box->button(QMessageBox::No)->click();});
    restoreAction->trigger();assert(definition("query",importedName)==activeOverlay);
    QTimer::singleShot(0,&window,[&] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box&&box->objectName()=="native-query-overlay-restore-confirm");box->button(QMessageBox::Yes)->click();});
    restoreAction->trigger();
    assert(definition("query",importedName).isEmpty()&&allQueries->member("Count",{}).asNumber()==originalQueryCount);
    assert(linaccess::accessQuerySource(db,importedName,nullptr,&activeOwned)==QString::fromUtf8(originalSql)&&!activeOwned);
    overlayDef.reset();overlayRows.reset();
    assert(linaccess::findImportedQueryCopy(db,importedName)==importedRevision);
    check.prepare("DELETE FROM main._la_access_artifacts WHERE id=?");check.addBindValue(importedId);assert(check.exec());check.finish();
    action(window,"Aktualisieren")->trigger();
    const auto outside=directory.filePath("must-not-copy.linaccess");int code=0;
    try {invokeCopy(VbaValue::string(outside.toStdString()),"Outside copy",2,"Author entry");}catch(const VbaRuntimeError& error) {code=error.number;}
    assert(code==3251 && !QFileInfo::exists(outside) && definition("form","Outside copy").isEmpty());
    code=0;try {invokeCopy(VbaValue::missing(),"ENTRY COPY",2,"Author entry");}catch(const VbaRuntimeError& error) {code=error.number;}
    assert(code==3012 && definition("form","Entry copy")==formDef);
    const auto archived=artifact(db,"form","Archived collision",R"FORM(Begin Form
End
)FORM");
    code=0;try {invokeCopy(VbaValue::missing(),"Archived collision",2,"Author entry");}catch(const VbaRuntimeError& error) {code=error.number;}
    assert(code==3251 && definition("form","Archived collision").isEmpty());
    // A native macro copies the report without executing its events or query.
    linaccess::storeNativeMacro(db,"Copy report macro",{{"version",1},{"actions",QJsonArray{QJsonObject{{"action","CopyObject"},{"arguments",QJsonArray{QJsonValue::Null,"Macro report copy",3,"Author report"}}}}}});
    commands->member("RunMacro",{VbaValue::string("Copy report macro")});
    assert(definition("report","Macro report copy")==reportDef);
    assert(window.deleteDatabaseObject(4,"Copy report macro").value("error").toInt()==0);
    // Whole native macro groups can now be administered without running a
    // submacro. Both named runtime calls and the actual Navigator preserve
    // the original ordered definition; only an explicit RunMacro writes.
    assert(check.exec("CREATE TABLE macro_admin_rows(n INTEGER)"));check.finish();
    const auto macroAction=[](const QString& sql) {return QJsonObject{{"action","RunSQL"},{"arguments",QJsonArray{sql}}};};
    const QJsonObject group{{"version",2},{"groups",QJsonArray{
        QJsonObject{{"name","First"},{"actions",QJsonArray{macroAction("INSERT INTO macro_admin_rows VALUES(1)")}}},
        QJsonObject{{"name","Second"},{"actions",QJsonArray{macroAction("INSERT INTO macro_admin_rows VALUES(2)")}}}}}};
    linaccess::storeNativeMacro(db,"Author group",group);
    // Rebuild the displayed catalog via the normal refresh action.
    action(window,"Aktualisieren")->trigger();
    const auto macroDefinition=definition("macro","Author group");assert(!macroDefinition.isEmpty());
    auto* macroItem=find("macro","Author group");assert(copyAction->isEnabled());explorer->scrollToItem(macroItem);
    QTimer::singleShot(0,&window,[&] {
        auto* menu=qobject_cast<QMenu*>(QApplication::activePopupWidget());assert(menu && menu->objectName()=="native-explorer-context");
        auto* copy=menu->findChild<QAction*>("navigator-native-document-copy");assert(copy);
        QTimer::singleShot(0,&window,[&] {auto* input=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(input && input->objectName()=="native-document-copy-dialog");input->setTextValue("Group copy");input->accept();});
        menu->setActiveAction(copy);QTest::keyClick(menu,Qt::Key_Return);
    });
    assert(QMetaObject::invokeMethod(explorer,"customContextMenuRequested",Qt::DirectConnection,Q_ARG(QPoint,explorer->visualItemRect(macroItem).center())));
    assert(definition("macro","Group copy")==macroDefinition && definition("macro","Author group")==macroDefinition);
    find("macro","Group copy");explorer->setFocus();
    QTimer::singleShot(0,&window,[&] {auto* input=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(input && input->objectName()=="native-document-rename-dialog");input->setTextValue("Group renamed");input->accept();});
    QTest::keyClick(explorer,Qt::Key_F2);
    assert(definition("macro","Group copy").isEmpty() && definition("macro","Group renamed")==macroDefinition);
    assert(check.exec("SELECT COUNT(*) FROM macro_admin_rows") && check.next() && check.value(0).toInt()==0);check.finish();
    commands->member("RunMacro",{VbaValue::string("Group renamed.Second")});
    assert(check.exec("SELECT n FROM macro_admin_rows") && check.next() && check.value(0).toInt()==2 && !check.next());check.finish();
    invokeCopy(VbaValue::missing(),"Runtime group",4,"author GROUP");assert(definition("macro","Runtime group")==macroDefinition);
    commands->member("Rename",{VbaValue::string("RUNTIME group"),VbaValue::integer(4),VbaValue::string("Runtime group")});assert(definition("macro","Runtime group").isEmpty() && definition("macro","RUNTIME group")==macroDefinition);
    assert(window.copyDatabaseObject("AUTHOR GROUP",4,"Group renamed").value("error").toInt()==3010);
    const auto archivedMacro=artifact(db,"macro","Archive macro collision","Version = 1");
    assert(window.copyDatabaseObject("Archive macro collision",4,"Group renamed").value("error").toInt()==3251);
    assert(window.copyDatabaseObject("Never imported",4,"Archive macro collision").value("error").toInt()==3251);
    linaccess::storeNativeMacro(db,"Macro administrator",{{"version",1},{"actions",QJsonArray{
        QJsonObject{{"action","CopyObject"},{"arguments",QJsonArray{QJsonValue::Null,"Macro action copy",4,"Author group"}}},
        QJsonObject{{"action","Rename"},{"arguments",QJsonArray{"Macro action renamed",4,"Macro action copy"}}}}}});
    commands->member("RunMacro",{VbaValue::string("Macro administrator")});assert(definition("macro","Macro action renamed")==macroDefinition && definition("macro","Macro action copy").isEmpty());
    linaccess::storeNativeMacro(db,"Active macro",{{"version",1},{"actions",QJsonArray{QJsonObject{{"action","Rename"},{"arguments",QJsonArray{"Never active",4,"Active macro"}}}}}});
    code=0;try {commands->member("RunMacro",{VbaValue::string("Active macro")});}catch(const VbaRuntimeError& error) {code=error.number;}
    assert(code==3251 && definition("macro","Never active").isEmpty() && !definition("macro","Active macro").isEmpty());
    assert(check.exec("SELECT COUNT(*) FROM macro_admin_rows") && check.next() && check.value(0).toInt()==1);check.finish();
    for(const auto& name:{"Author group","Group renamed","RUNTIME group","Macro administrator","Macro action renamed","Active macro"}) assert(window.deleteDatabaseObject(4,name).value("error").toInt()==0);
    assert(check.prepare("DELETE FROM main._la_access_artifacts WHERE id=?"));check.addBindValue(archivedMacro);assert(check.exec());check.finish();
    assert(check.exec("DROP TABLE macro_admin_rows"));check.finish();
    phase("authored: macro groups and catalog checked");
    // Display observed native project dependencies without executing SQL,
    // rewriting caller code or treating unknown scopes as absent.
    assert(linaccess::nativeSelectSourceReferences("SELECT 'FROM fake' AS label FROM [author_detail] WHERE note='JOIN fake'")==std::optional<QStringList>{QStringList{"author_detail"}});
    assert(!linaccess::nativeSelectSourceReferences("SELECT * FROM (SELECT * FROM author_detail) AS x"));
    assert(!linaccess::nativeSelectSourceReferences("SELECT * FROM author_detail UNION SELECT * FROM author_detail"));
    assert(linaccess::nativeSelectSourceReferences("SELECT 1")==std::optional<QStringList>{QStringList{}});
    QTimer::singleShot(0,&window,[&] {auto* d=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(d && d->objectName()=="native-query-designer");d->findChild<QLineEdit*>("native-query-name")->setText("Dependency SELECT");d->findChild<QPlainTextEdit*>("native-query-sql")->setPlainText("SELECT id,note FROM author_detail ORDER BY id");d->findChild<QPushButton*>("native-query-save")->click();});
    action(window,"+ Abfrage")->trigger();
    QTimer::singleShot(0,&window,[&] {auto* d=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(d && d->objectName()=="native-form-designer");d->findChild<QLineEdit*>("native-form-name")->setText("Dependency form");d->findChild<QComboBox*>("native-form-source")->setCurrentText("Dependency SELECT");auto* fields=d->findChild<QListWidget*>("native-form-fields");assert(fields && fields->count()==2);for(int i=0;i<fields->count();++i) if(fields->item(i)->data(Qt::UserRole).toString()=="note") fields->item(i)->setCheckState(Qt::Checked);d->findChild<QPlainTextEdit*>("native-form-vba")->setPlainText("Private Sub Form_Load()\nMe.Tag = \"Dependency SELECT\"\nEnd Sub\n");d->findChild<QPushButton*>("native-form-save")->click();});
    action(window,"+ Formular")->trigger();
    QTimer::singleShot(0,&window,[&] {auto* d=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(d && d->objectName()=="native-report-designer");d->findChild<QLineEdit*>("native-report-name")->setText("Dependency report");d->findChild<QPlainTextEdit*>("native-report-sql")->setPlainText("SELECT id,note FROM [Dependency SELECT] ORDER BY id");d->findChild<QLineEdit*>("native-report-footer-expression")->setText("=Count(*)");d->findChild<QPushButton*>("native-report-save")->click();});
    action(window,"+ Bericht")->trigger();
    linaccess::storeNativeMacro(db,"Dependency macro",{{"version",1},{"actions",QJsonArray{QJsonObject{{"action","OpenQuery"},{"arguments",QJsonArray{"Dependency SELECT",0,2}}}}}});
    action(window,"Aktualisieren")->trigger();
    const auto boundForm=definition("form","Dependency form"),boundReport=definition("report","Dependency report"),boundMacro=definition("macro","Dependency macro");assert(!boundForm.isEmpty() && !boundReport.isEmpty() && !boundMacro.isEmpty());
    auto* dependencyAction=window.findChild<QAction*>("native-object-dependencies");assert(dependencyAction);
    const auto expectDependencies=[&](const QString& kind,const QString& name,const QSet<QString>& expected) {
        find(kind,name);assert(QMetaObject::invokeMethod(viewMenu,"aboutToShow",Qt::DirectConnection) && dependencyAction->isEnabled());
        QTimer::singleShot(0,&window,[&] {auto* d=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(d && d->objectName()=="native-dependency-dialog");auto* grid=d->findChild<QTableWidget*>("native-dependency-rows");assert(grid);QSet<QString> actual;for(int i=0;i<grid->rowCount();++i) actual.insert(grid->item(i,0)->text()+"|"+grid->item(i,2)->text()+"|"+grid->item(i,3)->text());assert(actual==expected);assert(d->findChild<QLabel*>("native-dependency-status")->text().contains("VBA, Makros"));d->reject();});
        dependencyAction->trigger();
    };
    expectDependencies("query","Dependency SELECT",QSet<QString>{"Verwendet|author_detail|Direkt","Verwendet von|Dependency form|Direkt","Verwendet von|Dependency report|Direkt"});
    // Default rename remains reference-preserving, not an implicit global
    // AutoCorrect. The graph honestly detects broken direct sources.
    commands->member("Rename",{VbaValue::string("Dependency renamed"),VbaValue::integer(1),VbaValue::string("Dependency SELECT")});
    assert(definition("form","Dependency form")==boundForm && definition("report","Dependency report")==boundReport && definition("macro","Dependency macro")==boundMacro);
    expectDependencies("form","Dependency form",QSet<QString>{"Verwendet|Dependency SELECT|Nicht gefunden"});
    expectDependencies("report","Dependency report",QSet<QString>{"Verwendet|Dependency SELECT|Nicht gefunden"});
    commands->member("Rename",{VbaValue::string("Dependency SELECT"),VbaValue::integer(1),VbaValue::string("Dependency renamed")});
    // Explicit direct repair is separate from the above plain Rename. It
    // changes only the bound source token, not a string literal, VBA body or
    // macro name. Qualified SELECT references remain unresolved, as warned.
    for(const auto& item:QVector<QPair<QString,QString>>{{"Dependency literal","SELECT note, 'Dependency SELECT' AS literal FROM [Dependency SELECT]"},{"Dependency qualified","SELECT [Dependency SELECT].id FROM [Dependency SELECT]"}}) {
        QTimer::singleShot(0,&window,[&] {auto* d=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(d && d->objectName()=="native-query-designer");d->findChild<QLineEdit*>("native-query-name")->setText(item.first);d->findChild<QPlainTextEdit*>("native-query-sql")->setPlainText(item.second);d->findChild<QPushButton*>("native-query-save")->click();});action(window,"+ Abfrage")->trigger();
    }
    const auto qualifiedBefore=definition("query","Dependency qualified");assert(!qualifiedBefore.isEmpty());
    QStringList openQueries;for(int page=0;page<tabs->count();++page) if(tabs->widget(page)->property("la_project_object_kind").toString()=="query") openQueries.append(tabs->widget(page)->property("la_project_object_name").toString());
    for(const auto& name:openQueries) assert(window.closeQueryDocument(1,name,0).value("error").toInt()==0);
    find("query","Dependency SELECT");auto* repair=window.findChild<QAction*>("native-query-rename-repair");assert(repair);
    assert(QMetaObject::invokeMethod(viewMenu,"aboutToShow",Qt::DirectConnection) && repair->isEnabled());
    QTimer::singleShot(0,&window,[&] {auto* input=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(input && input->objectName()=="native-query-rename-repair-dialog");input->setTextValue("Dependency repaired");input->accept();});
    repair->trigger();
    assert(definition("query","Dependency SELECT").isEmpty() && !definition("query","Dependency repaired").isEmpty());
    auto repairedForm=QJsonDocument::fromJson(definition("form","Dependency form")).object(),repairedReport=QJsonDocument::fromJson(definition("report","Dependency report")).object();
    const auto oldForm=QJsonDocument::fromJson(boundForm).object();assert(repairedForm.value("table").toString()=="Dependency repaired" && repairedForm.value("vba")==oldForm.value("vba"));
    assert(repairedReport.value("sql").toString()=="SELECT id,note FROM [Dependency repaired] ORDER BY id");
    assert(QJsonDocument::fromJson(definition("query","Dependency literal")).object().value("sql").toString()=="SELECT note, 'Dependency SELECT' AS literal FROM [Dependency repaired]");
    assert(definition("query","Dependency qualified")==qualifiedBefore && definition("macro","Dependency macro")==boundMacro);
    expectDependencies("query","Dependency repaired",QSet<QString>{"Verwendet|author_detail|Direkt","Verwendet von|Dependency form|Direkt","Verwendet von|Dependency report|Direkt","Verwendet von|Dependency literal|Direkt"});
    open("form","Dependency form");auto dependencyForm=locate("Dependency form");assert(dependencyForm->hasDataSource());auto* boundNote=dependencyForm->findChild<QLineEdit*>("access-control-note");assert(boundNote && boundNote->text()=="alpha" && makePreviewFormObject(*dependencyForm)->member("Tag",{}).asText()=="Dependency SELECT");assert(dependencyForm->close());dispose();
    open("report","Dependency report");auto dependencyReport=locate("Dependency report");assert(dependencyReport->hasDataSource() && makePreviewControlsObject(*dependencyReport)->member("Item",{VbaValue::string("native_report_summary")}).object->member("Value",{}).asNumber()==4);assert(dependencyReport->close());dispose();
    assert(window.deleteDatabaseObject(2,"Dependency form").value("error").toInt()==0 && window.deleteDatabaseObject(3,"Dependency report").value("error").toInt()==0 && window.deleteDatabaseObject(4,"Dependency macro").value("error").toInt()==0 && window.deleteDatabaseObject(1,"Dependency literal").value("error").toInt()==0 && window.deleteDatabaseObject(1,"Dependency qualified").value("error").toInt()==0 && window.deleteDatabaseObject(1,"Dependency repaired").value("error").toInt()==0);
    // Native designer startup view: validate the saved criteria through the
    // actual modal editor, then prove they are applied on each new document.
    const auto setStartView=[&](QDialog* designer,const QString& kind,const QString& predicate,const QString& ordering) {
        QTimer::singleShot(0,designer,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-source-view-dialog");
            auto* filter=dialog->findChild<QLineEdit*>("native-source-filter");auto* order=dialog->findChild<QLineEdit*>("native-source-order");auto* ok=dialog->findChild<QDialogButtonBox*>("native-source-view-buttons")->button(QDialogButtonBox::Ok);
            dialog->findChild<QCheckBox*>("native-source-filter-on")->setChecked(true);dialog->findChild<QCheckBox*>("native-source-order-on")->setChecked(true);
            filter->setText(predicate);order->setText("not_a_source_field DESC");ok->click();assert(dialog->isVisible() && !dialog->findChild<QLabel*>("native-source-view-status")->text().isEmpty());
            order->setText(ordering);ok->click();
        });
        designer->findChild<QPushButton*>("native-"+kind+"-source-view")->click();
    };
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText("Saved start view");designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_detail");
        auto* fields=designer->findChild<QListWidget*>("native-form-fields");for(int i=0;i<fields->count();++i) if(fields->item(i)->data(Qt::UserRole).toString()=="id") fields->item(i)->setCheckState(Qt::Checked);
        setStartView(designer,"form","id>=2","id DESC");designer->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    open("form","Saved start view");auto startForm=locate("Saved start view");auto startObject=makePreviewFormObject(*startForm);
    assert(startForm->hasDataSource() && startObject->member("FilterOn",{}).boolean && startObject->member("OrderByOn",{}).boolean);
    assert(startForm->findChild<QLineEdit*>("access-control-id")->text()=="4");
    startObject->assign("FilterOn",VbaValue::logical(false));startObject->assign("OrderByOn",VbaValue::logical(false));assert(!startObject->member("FilterOn",{}).boolean && !startObject->member("OrderByOn",{}).boolean);assert(startForm->close());dispose();
    open("form","Saved start view");startForm=locate("Saved start view");assert(startForm->findChild<QLineEdit*>("access-control-id")->text()=="4" && makePreviewFormObject(*startForm)->member("FilterOn",{}).boolean);assert(startForm->close());dispose();
    // Access 2003 stores an inactive Filter expression in Design View
    // without validating it against the current source. It is not executed
    // just because the form is saved or opened.
    const QString inactivePredicate="[not_a_source_field] = 2";
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText("Saved inactive filter");designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_detail");
        auto* fields=designer->findChild<QListWidget*>("native-form-fields");for(int i=0;i<fields->count();++i)if(fields->item(i)->data(Qt::UserRole).toString()=="id")fields->item(i)->setCheckState(Qt::Checked);
        QTimer::singleShot(0,designer,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-source-view-dialog");
            auto* filter=dialog->findChild<QLineEdit*>("native-source-filter");auto* active=dialog->findChild<QCheckBox*>("native-source-filter-on");
            auto* order=dialog->findChild<QLineEdit*>("native-source-order");auto* orderOn=dialog->findChild<QCheckBox*>("native-source-order-on");
            auto* ok=dialog->findChild<QDialogButtonBox*>("native-source-view-buttons")->button(QDialogButtonBox::Ok);
            filter->setText(inactivePredicate);active->setChecked(true);order->setText("id DESC");orderOn->setChecked(true);
            ok->click();assert(dialog->isVisible()&&!dialog->findChild<QLabel*>("native-source-view-status")->text().isEmpty());
            active->setChecked(false);ok->click();
        });designer->findChild<QPushButton*>("native-form-source-view")->click();designer->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    for(int reopen=0;reopen<2;++reopen) {
        open("form","Saved inactive filter");auto inactive=locate("Saved inactive filter");auto root=makePreviewFormObject(*inactive);
        const auto count=[&]{return root->member("RecordsetClone",{}).object->member("RecordCount",{}).asNumber();};
        assert(inactive->hasDataSource()&&count()==4&&!root->member("FilterOn",{}).truthy()&&root->member("OrderByOn",{}).truthy()&&
               root->member("Filter",{}).asText()==inactivePredicate.toStdString()&&inactive->findChild<QLineEdit*>("access-control-id")->text()=="4");
        int error=0;try{root->assign("FilterOn",VbaValue::logical(true));}catch(const linaccess::VbaRuntimeError& result){error=result.number;}
        assert(error!=0&&inactive->hasDataSource()&&count()==4&&!root->member("FilterOn",{}).truthy()&&root->member("OrderByOn",{}).truthy()&&root->member("Filter",{}).asText()==inactivePredicate.toStdString()&&inactive->findChild<QLineEdit*>("access-control-id")->text()=="4");
        root->assign("Filter",VbaValue::string("id>=3"));assert(count()==4&&!root->member("FilterOn",{}).truthy());
        root->assign("FilterOn",VbaValue::logical(true));assert(count()==2&&root->member("FilterOn",{}).truthy()&&root->member("OrderByOn",{}).truthy()&&inactive->findChild<QLineEdit*>("access-control-id")->text()=="4");
        root->assign("FilterOn",VbaValue::logical(false));assert(count()==4&&!root->member("FilterOn",{}).truthy());
        assert(inactive->close());dispose();
    }
    assert(window.deleteDatabaseObject(2,"Saved inactive filter").value("error").toInt()==0);
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-report-designer");
        designer->findChild<QLineEdit*>("native-report-name")->setText("Saved start report");designer->findChild<QPlainTextEdit*>("native-report-sql")->setPlainText("SELECT id,note FROM author_detail");designer->findChild<QLineEdit*>("native-report-footer-expression")->setText("=Count(*)");
        setStartView(designer,"report","id>=3","id DESC");designer->findChild<QPushButton*>("native-report-save")->click();
    });action(window,"+ Bericht")->trigger();
    open("report","Saved start report");auto startReport=locate("Saved start report");assert(startReport->hasDataSource());
    assert(startReport->findChild<QLineEdit*>("access-control-id")->text()=="4" && makePreviewControlsObject(*startReport)->member("Item",{VbaValue::string("native_report_summary")}).object->member("Value",{}).asNumber()==2);assert(startReport->close());dispose();
    assert(window.deleteDatabaseObject(2,"Saved start view").value("error").toInt()==0 && window.deleteDatabaseObject(3,"Saved start report").value("error").toInt()==0);
    // Parameterized authored forms/reports use the actual interactive opening
    // path. Cancellation and a stale source cannot construct a document.
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText("Parameterized author form");
        designer->findChild<QComboBox*>("native-form-source")->setCurrentText("Author amounts");
        auto* fields=designer->findChild<QListWidget*>("native-form-fields");assert(fields->count()==3);for(int i=0;i<fields->count();++i)fields->item(i)->setCheckState(Qt::Checked);
        setStartView(designer,"form","id>=1","id DESC");
        designer->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    const auto answerParameter=[&](const QString& name,const QString& answer,bool cancel=false) {
        QTimer::singleShot(0,&window,[=] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-document-parameter-dialog");
            auto* field=dialog->findChild<QLineEdit*>("native-document-parameter-value");assert(field && field->property("parameter_name").toString()==name);
            auto* buttons=dialog->findChild<QDialogButtonBox*>("native-document-parameter-buttons");
            if(cancel) {buttons->button(QDialogButtonBox::Cancel)->click();return;}
            field->setText("invalid-numeric");buttons->button(QDialogButtonBox::Ok)->click();
            assert(dialog->isVisible() && !dialog->findChild<QLabel*>("native-document-parameter-status")->text().isEmpty());
            field->setText(answer);buttons->button(QDialogButtonBox::Ok)->click();assert(!dialog->isVisible());
        });
    };
    int parameterStartupError=0;try {linaccess::saveNativeStartupForm(db,linaccess::readNativeStartupForm(db),"Parameterized author form");}catch(const VbaRuntimeError& error) {parameterStartupError=error.number;}assert(parameterStartupError==3251);
    int parameterOpenError=0;try {commands->member("OpenForm",{VbaValue::string("Parameterized author form")});}catch(const VbaRuntimeError& error) {parameterOpenError=error.number;}assert(parameterOpenError==3061);
    answerParameter("minimum","",true);open("form","Parameterized author form");
    assert(!AccessFormPreview::projectObjectLoaded(db,linaccess::AccessDocumentKind::Form,"Parameterized author form"));
    answerParameter("minimum","0.2500");open("form","Parameterized author form");
    auto parameterForm=locate("Parameterized author form");auto parameterRoot=makePreviewFormObject(*parameterForm);
    auto* parameterId=parameterForm->findChild<QLineEdit*>("access-control-id");
    assert(parameterForm->hasDataSource() && parameterId && parameterId->isReadOnly() && parameterId->text()=="3");
    assert(parameterRoot->member("Recordset",{}).object->member("RecordCount",{}).asNumber()==2);
    parameterRoot->member("Requery",{});assert(parameterForm->hasDataSource() && parameterId->text()=="3");
    assert(parameterForm->close());dispose();
    const auto originalParameterQuery=definition("query","Author amounts");assert(!originalParameterQuery.isEmpty());
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-document-parameter-dialog");
        auto changed=QJsonDocument::fromJson(originalParameterQuery).object();auto sql=changed.value("sql").toString();sql.replace("d.amount>=minimum","d.amount>minimum");changed.insert("sql",sql);
        check.prepare("UPDATE _la_objects SET definition=? WHERE kind='query' AND name='Author amounts'");check.addBindValue(QString::fromUtf8(QJsonDocument(changed).toJson(QJsonDocument::Compact)));assert(check.exec());check.finish();
        dialog->findChild<QLineEdit*>("native-document-parameter-value")->setText("0.2500");
        QTimer::singleShot(0,&window,[&] {auto* error=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(error && error->text().contains("geändert"));error->accept();});
        dialog->findChild<QDialogButtonBox*>("native-document-parameter-buttons")->button(QDialogButtonBox::Ok)->click();
    });open("form","Parameterized author form");
    assert(!AccessFormPreview::projectObjectLoaded(db,linaccess::AccessDocumentKind::Form,"Parameterized author form"));
    check.prepare("UPDATE _la_objects SET definition=? WHERE kind='query' AND name='Author amounts'");check.addBindValue(QString::fromUtf8(originalParameterQuery));assert(check.exec());check.finish();
    assert(window.deleteDatabaseObject(2,"Parameterized author form").value("error").toInt()==0);
    assert(check.exec("CREATE TABLE author_report_open_trace(event TEXT)"));check.finish();
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-report-designer");
        designer->findChild<QLineEdit*>("native-report-name")->setText("Parameterized author report");
        // The initial source would throw if evaluated on text rows. It is
        // metadata-only; the actual Open selects a different signature.
        designer->findChild<QPlainTextEdit*>("native-report-sql")->setPlainText("PARAMETERS obsolete Long; SELECT id,note FROM author_detail WHERE CInt(note)=obsolete ORDER BY id");
        designer->findChild<QPlainTextEdit*>("native-report-vba")->setPlainText(R"VBA(Private Sub Report_Open(Cancel As Integer)
CurrentDb.Execute "INSERT INTO author_report_open_trace VALUES('open')"
Me.RecordSource = "PARAMETERS required Long; SELECT id,note FROM author_detail WHERE id>=required ORDER BY id"
End Sub)VBA");
        designer->findChild<QLineEdit*>("native-report-footer-expression")->setText("=Count(*)");
        const auto draftSql=designer->findChild<QPlainTextEdit*>("native-report-sql")->toPlainText();
        const auto pdfPath=directory.filePath("parameterized-draft.pdf");
        auto* previewButton=designer->findChild<QPushButton*>("native-report-preview");
        auto* pdfButton=designer->findChild<QPushButton*>("native-report-export-pdf");assert(previewButton && pdfButton);
        bool seenPreview=false;
        QTimer::singleShot(0,designer,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-document-parameter-dialog");
            auto* value=dialog->findChild<QLineEdit*>("native-document-parameter-value");assert(value && value->property("parameter_name").toString()=="required");value->setText("3");
            QTimer::singleShot(0,designer,[&] {
                auto* preview=dynamic_cast<AccessFormPreview*>(QApplication::activeModalWidget());assert(preview && preview->hasDataSource());
                assert(preview->findChild<QLineEdit*>("access-control-id")->text()=="3");
                assert(makePreviewControlsObject(*preview)->member("Item",{VbaValue::string("native_report_summary")}).object->member("Value",{}).asNumber()==2);
                seenPreview=true;preview->reject();
            });
            dialog->findChild<QDialogButtonBox*>("native-document-parameter-buttons")->button(QDialogButtonBox::Ok)->click();
        });previewButton->click();assert(seenPreview && definition("report","Parameterized author report").isEmpty());
        QTimer::singleShot(0,designer,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-document-parameter-dialog");
            assert(dialog->findChild<QLineEdit*>("native-document-parameter-value")->property("parameter_name").toString()=="required");
            dialog->findChild<QDialogButtonBox*>("native-document-parameter-buttons")->button(QDialogButtonBox::Cancel)->click();
        });pdfButton->click();assert(QApplication::activeModalWidget()==designer && !QFile::exists(pdfPath));
        QTimer::singleShot(0,designer,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-document-parameter-dialog");
            auto changed=draftSql;changed.replace("obsolete Long","obsolete Double");
            designer->findChild<QPlainTextEdit*>("native-report-sql")->setPlainText(changed);
            auto* value=dialog->findChild<QLineEdit*>("native-document-parameter-value");assert(value && value->property("parameter_name").toString()=="required");value->setText("3");
            QTimer::singleShot(0,designer,[&] {auto* error=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(error && error->text().contains("geändert"));error->accept();});
            dialog->findChild<QDialogButtonBox*>("native-document-parameter-buttons")->button(QDialogButtonBox::Ok)->click();
        });previewButton->click();assert(!AccessFormPreview::projectObjectLoaded(db,linaccess::AccessDocumentKind::Report,"Parameterized author report"));
        designer->findChild<QPlainTextEdit*>("native-report-sql")->setPlainText(draftSql);
        QTimer::singleShot(0,designer,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-document-parameter-dialog");
            auto* value=dialog->findChild<QLineEdit*>("native-document-parameter-value");assert(value && value->property("parameter_name").toString()=="required");value->setText("3");
            QTimer::singleShot(0,designer,[&] {
                auto* picker=qobject_cast<QFileDialog*>(QApplication::activeModalWidget());assert(picker);
                picker->selectFile(pdfPath);static_cast<QDialog*>(picker)->accept();
            });
            dialog->findChild<QDialogButtonBox*>("native-document-parameter-buttons")->button(QDialogButtonBox::Ok)->click();
        });pdfButton->click();
        QFile draftPdf(pdfPath);assert(draftPdf.open(QIODevice::ReadOnly) && draftPdf.read(5)=="%PDF-");draftPdf.close();
        const auto textTool=QStandardPaths::findExecutable("pdftotext");
        if(!textTool.isEmpty()) {QProcess tool;tool.start(textTool,{"-layout",pdfPath,"-"});assert(tool.waitForFinished(10000) && tool.exitCode()==0);const auto text=tool.readAllStandardOutput();assert(text.contains("beta") && text.contains("missing") && !text.contains("alpha"));}
        assert(definition("report","Parameterized author report").isEmpty());
        assert(check.exec("SELECT COUNT(*) FROM author_report_open_trace") && check.next() && check.value(0).toInt()==4);check.finish();
        designer->findChild<QPushButton*>("native-report-save")->click();
    });action(window,"+ Bericht")->trigger();
    parameterOpenError=0;try {commands->member("OpenReport",{VbaValue::string("Parameterized author report")});}catch(const VbaRuntimeError& error) {parameterOpenError=error.number;}assert(parameterOpenError==3061);
    answerParameter("required","3");open("report","Parameterized author report");
    auto parameterReport=locate("Parameterized author report");assert(parameterReport->hasDataSource() && parameterReport->findChild<QLineEdit*>("access-control-id")->text()=="3");
    assert(makePreviewControlsObject(*parameterReport)->member("Item",{VbaValue::string("native_report_summary")}).object->member("Value",{}).asNumber()==2);
    assert(parameterReport->close());dispose();
    assert(check.exec("SELECT COUNT(*) FROM author_report_open_trace") && check.next() && check.value(0).toInt()==5);check.finish();
    assert(check.exec("DROP TABLE author_report_open_trace"));check.finish();
    assert(window.deleteDatabaseObject(3,"Parameterized author report").value("error").toInt()==0);
    phase("authored: dependency and report operations checked");
    // Actual design-time form data modes; the original composed project
    // remains untouched and the scratch table is removed before export.
    assert(check.exec("CREATE TABLE author_mode_probe(v TEXT)") && check.exec("INSERT INTO author_mode_probe VALUES('existing')"));check.finish();
    const auto setFormMode=[&](QDialog* designer,bool entry) {
        QTimer::singleShot(0,designer,[=] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-form-options-dialog");
            auto* navigation=dialog->findChild<QCheckBox*>("native-form-option-navigation-buttons");
            auto* marker=dialog->findChild<QCheckBox*>("native-form-option-record-selectors");
            auto* scroll=dialog->findChild<QComboBox*>("native-form-option-scroll-bars");
            assert(navigation&&navigation->isChecked()&&marker&&marker->isChecked()&&scroll&&scroll->currentIndex()==3);
            navigation->setChecked(false);marker->setChecked(false);scroll->setCurrentIndex(1);
            dialog->findChild<QDialogButtonBox*>("native-form-options-buttons")->button(QDialogButtonBox::RestoreDefaults)->click();
            assert(navigation->isChecked()&&marker->isChecked()&&scroll->currentIndex()==3);
            dialog->findChild<QCheckBox*>("native-form-option-edits")->setChecked(false);
            dialog->findChild<QCheckBox*>("native-form-option-additions")->setChecked(entry);
            dialog->findChild<QCheckBox*>("native-form-option-deletions")->setChecked(false);
            dialog->findChild<QCheckBox*>("native-form-option-data-entry")->setChecked(entry);
            navigation->setChecked(entry);marker->setChecked(!entry);scroll->setCurrentIndex(entry?0:2);
            dialog->findChild<QDialogButtonBox*>("native-form-options-buttons")->button(QDialogButtonBox::Ok)->click();
        });
        designer->findChild<QPushButton*>("native-form-options")->click();
    };
    for(const bool entry:{false,true}) {
        const QString name=entry?"Entry only mode":"Read only mode";
        QTimer::singleShot(0,&window,[&] {
            auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");
            designer->findChild<QLineEdit*>("native-form-name")->setText(name);
            designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_mode_probe");
            QTimer::singleShot(0,designer,[&] {
                auto* options=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(options&&options->objectName()=="native-form-options-dialog");
                options->findChild<QCheckBox*>("native-form-option-navigation-buttons")->setChecked(false);
                options->findChild<QCheckBox*>("native-form-option-record-selectors")->setChecked(false);
                options->findChild<QComboBox*>("native-form-option-scroll-bars")->setCurrentIndex(1);
                options->findChild<QDialogButtonBox*>("native-form-options-buttons")->button(QDialogButtonBox::Cancel)->click();
            });
            designer->findChild<QPushButton*>("native-form-options")->click();
            setFormMode(designer,entry);
            auto* undo=designer->findChild<QPushButton*>("native-designer-undo");auto* redo=designer->findChild<QPushButton*>("native-designer-redo");assert(undo->isEnabled());undo->click();assert(redo->isEnabled());redo->click();
            designer->findChild<QPushButton*>("native-form-save")->click();
        });action(window,"+ Formular")->trigger();
        const auto savedOptions=QJsonDocument::fromJson(definition("form",name)).object().value("form_options").toObject();
        assert(savedOptions.value("version")==QJsonValue(entry?5:4)&&savedOptions.value("navigation_buttons").toBool()==entry&&savedOptions.value("scroll_bars").toInt()==(entry?0:2));
        if(entry)assert(savedOptions.value("record_selectors")==QJsonValue(false));else assert(!savedOptions.contains("record_selectors"));
        for(int reopen=0;reopen<2;++reopen) {
            open("form",name);auto preview=locate(name);auto root=makePreviewFormObject(*preview);
            auto* field=preview->findChild<QLineEdit*>("access-control-v");auto* selector=preview->findChild<QComboBox*>("access-record-selector");
            assert(preview->hasDataSource() && field && selector);
            assert(!root->member("AllowEdits",{}).truthy() && root->member("AllowAdditions",{}).truthy()==entry && !root->member("AllowDeletions",{}).truthy() && root->member("DataEntry",{}).truthy()==entry);
            auto* scroll=preview->findChild<QScrollArea*>("access-form-scroll-area",Qt::FindDirectChildrenOnly);
            auto* marker=preview->findChild<QToolButton*>("access-current-record-marker",Qt::FindDirectChildrenOnly);
            assert(scroll&&marker&&marker->isHidden()==entry&&selector->isHidden()==!entry&&root->member("RecordSelectors",{}).truthy()==!entry&&root->member("NavigationButtons",{}).truthy()==entry&&root->member("ScrollBars",{}).asNumber()==(entry?0:2));
            assert(scroll->horizontalScrollBarPolicy()==Qt::ScrollBarAlwaysOff&&scroll->verticalScrollBarPolicy()==(entry?Qt::ScrollBarAlwaysOff:Qt::ScrollBarAsNeeded));
            if(!entry) {
                assert(field->isReadOnly() && field->text()=="existing" && selector->currentIndex()==1);
                selector->setCurrentIndex(0);assert(selector->currentIndex()==1);
                field->setFocus();field->selectAll();QTest::keyClicks(field,"blocked");assert(field->text()=="existing");
                int failure=0;try {makePreviewApplicationObject(*preview)->member("DoCmd",{}).object->member("RunCommand",{VbaValue::integer(223)});}catch(const VbaRuntimeError& error){failure=error.number;}assert(failure==2046);
            } else {
                assert(!field->isReadOnly() && field->text().isEmpty() && selector->count()==1 && root->member("NewRecord",{}).truthy());
                if(!reopen) {
                    field->setFocus();QTest::keyClicks(field,"new session row");QTest::mouseClick(preview->findChild<QPushButton*>("access-save-record"),Qt::LeftButton);
                    assert(root->member("Recordset",{}).object->member("RecordCount",{}).asNumber()==1 && field->text()=="new session row");
                }
            }
            assert(preview->close());dispose();
        }
        assert(window.deleteDatabaseObject(2,name).value("error").toInt()==0);
    }
    phase("authored: read-only and entry-only modes checked");
    // Author the actual Snapshot choice, rather than only manipulating
    // AllowEdits. Keep the saved setting through native history and reopen.
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText("Native author snapshot");
        designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_mode_probe");
        QTimer::singleShot(0,designer,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-form-options-dialog");
            auto* snapshot=dialog->findChild<QCheckBox*>("native-form-option-snapshot");assert(snapshot);snapshot->setChecked(true);
            auto* entry=dialog->findChild<QCheckBox*>("native-form-option-data-entry");assert(entry);entry->setChecked(true);
            auto* ok=dialog->findChild<QDialogButtonBox*>("native-form-options-buttons")->button(QDialogButtonBox::Ok);ok->click();
            assert(dialog->isVisible() && !dialog->findChild<QLabel*>("native-form-options-status")->text().isEmpty());
            entry->setChecked(false);ok->click();
        });
        designer->findChild<QPushButton*>("native-form-options")->click();
        auto* undo=designer->findChild<QPushButton*>("native-designer-undo");auto* redo=designer->findChild<QPushButton*>("native-designer-redo");assert(undo->isEnabled());undo->click();assert(redo->isEnabled());redo->click();
        designer->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    for(int reopen=0;reopen<2;++reopen) {
        open("form","Native author snapshot");auto preview=locate("Native author snapshot");auto root=makePreviewFormObject(*preview);
        auto* field=preview->findChild<QLineEdit*>("access-control-v");auto* selector=preview->findChild<QComboBox*>("access-record-selector");
        assert(preview->hasDataSource() && field && selector && field->isReadOnly() && selector->count()==3);
        assert(root->member("AllowEdits",{}).truthy() && root->member("AllowAdditions",{}).truthy() && root->member("AllowDeletions",{}).truthy() && root->member("RecordsetType",{}).asNumber()==2);
        assert(root->member("NavigationButtons",{}).truthy()&&root->member("RecordSelectors",{}).truthy()&&root->member("ScrollBars",{}).asNumber()==3&&!selector->isHidden());
        assert(QJsonDocument::fromJson(definition("form","Native author snapshot")).object().value("form_options").toObject().value("version")==3);
        selector->setCurrentIndex(0);assert(selector->currentIndex()==1);
        assert(preview->close());dispose();
    }
    assert(window.deleteDatabaseObject(2,"Native author snapshot").value("error").toInt()==0);
    assert(check.exec("SELECT v FROM author_mode_probe ORDER BY rowid") && check.next() && check.value(0).toString()=="existing" && check.next() && check.value(0).toString()=="new session row" && !check.next());check.finish();
    assert(check.exec("DROP TABLE author_mode_probe"));check.finish();
    assert(check.exec("CREATE TABLE author_query_edit_probe(id INTEGER PRIMARY KEY AUTOINCREMENT,active INTEGER,label TEXT)"));
    assert(check.exec("INSERT INTO author_query_edit_probe VALUES(1,0,'hidden'),(2,1,'second'),(3,1,'third')"));check.finish();
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-query-designer");
        designer->findChild<QLineEdit*>("native-query-name")->setText("Native author editable query");
        designer->findChild<QPlainTextEdit*>("native-query-sql")->setPlainText("SELECT * FROM author_query_edit_probe WHERE active=1 ORDER BY id DESC");
        designer->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText("Native author editable query form");
        designer->findChild<QComboBox*>("native-form-source")->setCurrentText("Native author editable query");
        QTimer::singleShot(0,designer,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-form-options-dialog");
            auto* edits=dialog->findChild<QCheckBox*>("native-form-option-edits");
            auto* additions=dialog->findChild<QCheckBox*>("native-form-option-additions");
            auto* deletions=dialog->findChild<QCheckBox*>("native-form-option-deletions");
            assert(edits && additions && deletions && !edits->isChecked() && !additions->isChecked() && !deletions->isChecked());
            edits->setChecked(true);additions->setChecked(true);
            auto* ok=dialog->findChild<QDialogButtonBox*>("native-form-options-buttons")->button(QDialogButtonBox::Ok);ok->click();
            assert(dialog->isVisible() && !dialog->findChild<QLabel*>("native-form-options-status")->text().isEmpty());
            additions->setChecked(false);ok->click();
        });
        designer->findChild<QPushButton*>("native-form-options")->click();
        designer->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    for(int reopen=0;reopen<2;++reopen) {
        open("form","Native author editable query form");auto preview=locate("Native author editable query form");auto root=makePreviewFormObject(*preview);
        auto* field=preview->findChild<QLineEdit*>("access-control-label");auto* selector=preview->findChild<QComboBox*>("access-record-selector");
        assert(preview->hasDataSource() && field && selector && !field->isReadOnly() && selector->count()==3 && field->text()==(reopen?"changed in GUI":"third"));
        assert(root->member("AllowEdits",{}).truthy() && !root->member("AllowAdditions",{}).truthy() && !root->member("AllowDeletions",{}).truthy());
        int error=0;try{makePreviewApplicationObject(*preview)->member("DoCmd",{}).object->member("RunCommand",{VbaValue::integer(223)});}catch(const VbaRuntimeError& e){error=e.number;}assert(error==2046);
        error=0;try{makePreviewApplicationObject(*preview)->member("DoCmd",{}).object->member("RunCommand",{VbaValue::integer(28)});}catch(const VbaRuntimeError& e){error=e.number;}assert(error==2046);
        if(!reopen) {
            field->setFocus();field->selectAll();QTest::keyClicks(field,"changed in GUI");
            QTest::mouseClick(preview->findChild<QPushButton*>("access-save-record"),Qt::LeftButton);
            assert(!preview->hasUnsavedChanges() && field->text()=="changed in GUI");
        }
        assert(preview->close());dispose();
    }
    assert(check.exec("SELECT label FROM author_query_edit_probe ORDER BY id") && check.next() && check.value(0).toString()=="hidden" && check.next() && check.value(0).toString()=="second" && check.next() && check.value(0).toString()=="changed in GUI" && !check.next());check.finish();
    assert(window.deleteDatabaseObject(2,"Native author editable query form").value("error").toInt()==0);
    assert(window.deleteDatabaseObject(1,"Native author editable query").value("error").toInt()==0);
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-query-designer");
        designer->findChild<QLineEdit*>("native-query-name")->setText("Native author unfiltered query");
        designer->findChild<QPlainTextEdit*>("native-query-sql")->setPlainText("SELECT * FROM author_query_edit_probe ORDER BY id DESC");
        designer->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText("Native author unfiltered form");
        designer->findChild<QComboBox*>("native-form-source")->setCurrentText("Native author unfiltered query");
        assert(designer->findChild<QLabel*>("native-form-source-status")->text().contains("aktivierbar"));
        designer->findChild<QPlainTextEdit*>("native-form-vba")->setPlainText("Sub Form_BeforeDelConfirm(Cancel As Integer,Response As Integer)\nResponse=0\nEnd Sub\n");
        QTimer::singleShot(0,designer,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-form-options-dialog");
            dialog->findChild<QCheckBox*>("native-form-option-edits")->setChecked(true);
            dialog->findChild<QCheckBox*>("native-form-option-additions")->setChecked(true);
            dialog->findChild<QCheckBox*>("native-form-option-deletions")->setChecked(true);
            dialog->findChild<QDialogButtonBox*>("native-form-options-buttons")->button(QDialogButtonBox::Ok)->click();
        });
        designer->findChild<QPushButton*>("native-form-options")->click();
        designer->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    open("form","Native author unfiltered form");{
        auto preview=locate("Native author unfiltered form");auto root=makePreviewFormObject(*preview);
        auto cmd=makePreviewApplicationObject(*preview)->member("DoCmd",{}).object;
        auto* field=preview->findChild<QLineEdit*>("access-control-label");assert(field && preview->hasDataSource());
        assert(root->member("AllowAdditions",{}).truthy() && root->member("AllowDeletions",{}).truthy());
        cmd->member("RunCommand",{VbaValue::integer(28)});assert(root->member("NewRecord",{}).truthy());
        field->setFocus();QTest::keyClicks(field,"GUI new query row");
        QTest::mouseClick(preview->findChild<QPushButton*>("access-save-record"),Qt::LeftButton);
        assert(!preview->hasUnsavedChanges() && field->text()=="GUI new query row" && root->member("Recordset",{}).object->member("RecordCount",{}).asNumber()==4);
        assert(check.exec("SELECT id FROM author_query_edit_probe WHERE label='GUI new query row'") && check.next() && check.value(0).toInt()==4);check.finish();
        cmd->member("RunCommand",{VbaValue::integer(223)});
        assert(root->member("Recordset",{}).object->member("RecordCount",{}).asNumber()==3);
        assert(preview->close());dispose();
    }
    assert(check.exec("SELECT label FROM author_query_edit_probe ORDER BY id") && check.next() && check.value(0).toString()=="hidden" && check.next() && check.value(0).toString()=="second" && check.next() && check.value(0).toString()=="changed in GUI" && !check.next());check.finish();
    assert(window.deleteDatabaseObject(2,"Native author unfiltered form").value("error").toInt()==0);
    phase("authored: saved snapshot and form options checked");
    // Author verified DataEntry start views through both actual dialogs,
    // persist a real saved query and reopen as a fresh entry session.
    QTimer::singleShot(0,&window,[&]{
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText("Native author entry start");
        designer->findChild<QComboBox*>("native-form-source")->setCurrentText("Native author unfiltered query");
        const auto entryOptions=[&]{
            QTimer::singleShot(0,designer,[&]{
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-form-options-dialog");
                for(const auto* option:{"edits","additions","deletions","data-entry"})dialog->findChild<QCheckBox*>(QString("native-form-option-")+option)->setChecked(true);
                dialog->findChild<QDialogButtonBox*>("native-form-options-buttons")->button(QDialogButtonBox::Ok)->click();
                assert(!dialog->isVisible());
            });designer->findChild<QPushButton*>("native-form-options")->click();
        };
        entryOptions();
        QTimer::singleShot(0,designer,[&]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-source-view-dialog");
            auto* filter=dialog->findChild<QLineEdit*>("native-source-filter");auto* order=dialog->findChild<QLineEdit*>("native-source-order");
            dialog->findChild<QCheckBox*>("native-source-filter-on")->setChecked(true);dialog->findChild<QCheckBox*>("native-source-order-on")->setChecked(true);
            filter->setText("Len([label])>0");order->setText("id ASC");
            auto* ok=dialog->findChild<QDialogButtonBox*>("native-source-view-buttons")->button(QDialogButtonBox::Ok);ok->click();
            assert(dialog->isVisible()&&!dialog->findChild<QLabel*>("native-source-view-status")->text().isEmpty());
            filter->setText("label <> 'excluded start'");ok->click();assert(!dialog->isVisible());
        });designer->findChild<QPushButton*>("native-form-source-view")->click();
        entryOptions(); // revalidate the already-active start view through the other dialog.
        designer->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    const auto entryDefinition=QJsonDocument::fromJson(definition("form","Native author entry start")).object();
    assert(entryDefinition.value("form_options").toObject().value("data_entry").toBool()&&entryDefinition.value("start_view").toObject().value("filter_on_load").toBool()&&entryDefinition.value("start_view").toObject().value("order_by_on_load").toBool());
    double entryId=0;
    for(int reopen=0;reopen<2;++reopen){
        open("form","Native author entry start");auto preview=locate("Native author entry start");auto root=makePreviewFormObject(*preview);auto rows=root->member("Recordset",{}).object;
        assert(preview->hasDataSource()&&root->member("DataEntry",{}).truthy()&&root->member("FilterOn",{}).truthy()&&root->member("OrderByOn",{}).truthy()&&rows->member("RecordCount",{}).asNumber()==0);
        if(!reopen){
            rows->member("AddNew",{});rows->assignItem("label",VbaValue::string("stored GUI entry"));rows->member("Update",{});entryId=rows->item("id").asNumber();assert(rows->member("RecordCount",{}).asNumber()==1);
            rows->member("AddNew",{});rows->assignItem("label",VbaValue::string("excluded start"));int rejected=0;try{rows->member("Update",{});}catch(const VbaRuntimeError& e){rejected=e.number;}assert(rejected==3251);rows->member("CancelUpdate",{});
            root->member("Requery",{});assert(rows->member("RecordCount",{}).asNumber()==1&&rows->item("id").asNumber()==entryId);
        }else{root->assign("DataEntry",VbaValue::logical(false));assert(rows->member("RecordCount",{}).asNumber()==4);}
        assert(preview->close());dispose();
    }
    assert(check.exec("DELETE FROM author_query_edit_probe WHERE id="+QString::number(entryId,'f',0)+" AND label='stored GUI entry'")&&check.numRowsAffected()==1);check.finish();
    assert(window.deleteDatabaseObject(2,"Native author entry start").value("error").toInt()==0);
    assert(window.deleteDatabaseObject(1,"Native author unfiltered query").value("error").toInt()==0);
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-query-designer");
        designer->findChild<QLineEdit*>("native-query-name")->setText("Native author alias query");
        designer->findChild<QPlainTextEdit*>("native-query-sql")->setPlainText("SELECT label AS DisplayText,id AS RowKey FROM author_query_edit_probe ORDER BY id DESC");
        designer->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText("Native author alias form");
        designer->findChild<QComboBox*>("native-form-source")->setCurrentText("Native author alias query");
        QTimer::singleShot(0,designer,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-form-options-dialog");
            dialog->findChild<QCheckBox*>("native-form-option-edits")->setChecked(true);
            auto* adds=dialog->findChild<QCheckBox*>("native-form-option-additions");adds->setChecked(true);
            auto* ok=dialog->findChild<QDialogButtonBox*>("native-form-options-buttons")->button(QDialogButtonBox::Ok);ok->click();
            assert(dialog->isVisible() && !dialog->findChild<QLabel*>("native-form-options-status")->text().isEmpty());adds->setChecked(false);ok->click();
        });
        designer->findChild<QPushButton*>("native-form-options")->click();
        designer->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    for(int reopen=0;reopen<2;++reopen) {
        open("form","Native author alias form");auto preview=locate("Native author alias form");
        auto* key=preview->findChild<QLineEdit*>("access-control-RowKey");auto* field=preview->findChild<QLineEdit*>("access-control-DisplayText");
        assert(preview->hasDataSource() && key && key->text()=="3" && key->isReadOnly() && field && !field->isReadOnly() && field->text()==(reopen?"aliased GUI edit":"changed in GUI"));
        if(!reopen) {
            field->setFocus();field->selectAll();QTest::keyClicks(field,"aliased GUI edit");
            QTest::mouseClick(preview->findChild<QPushButton*>("access-save-record"),Qt::LeftButton);
            assert(!preview->hasUnsavedChanges() && field->text()=="aliased GUI edit");
        }
        assert(preview->close());dispose();
    }
    assert(check.exec("SELECT label,active FROM author_query_edit_probe ORDER BY id") && check.next() && check.value(0).toString()=="hidden" && check.value(1).toInt()==0 && check.next() && check.value(0).toString()=="second" && check.value(1).toInt()==1 && check.next() && check.value(0).toString()=="aliased GUI edit" && check.value(1).toInt()==1 && !check.next());check.finish();
    assert(window.deleteDatabaseObject(2,"Native author alias form").value("error").toInt()==0);
    assert(window.deleteDatabaseObject(1,"Native author alias query").value("error").toInt()==0);
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-query-designer");
        designer->findChild<QLineEdit*>("native-query-name")->setText("Native author filtered query");
        designer->findChild<QPlainTextEdit*>("native-query-sql")->setPlainText("SELECT * FROM author_query_edit_probe WHERE active=1 ORDER BY id DESC");
        designer->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText("Native author filtered form");
        designer->findChild<QComboBox*>("native-form-source")->setCurrentText("Native author filtered query");
        QTimer::singleShot(0,designer,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-form-options-dialog");
            dialog->findChild<QCheckBox*>("native-form-option-edits")->setChecked(true);
            dialog->findChild<QDialogButtonBox*>("native-form-options-buttons")->button(QDialogButtonBox::Ok)->click();
        });
        designer->findChild<QPushButton*>("native-form-options")->click();
        QTimer::singleShot(0,designer,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-source-view-dialog");
            dialog->findChild<QLineEdit*>("native-source-filter")->setText("id=2");
            dialog->findChild<QCheckBox*>("native-source-filter-on")->setChecked(true);
            dialog->findChild<QLineEdit*>("native-source-order")->setText("id ASC");
            dialog->findChild<QCheckBox*>("native-source-order-on")->setChecked(true);
            dialog->findChild<QDialogButtonBox*>("native-source-view-buttons")->button(QDialogButtonBox::Ok)->click();
        });
        designer->findChild<QPushButton*>("native-form-source-view")->click();
        designer->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    for(int reopen=0;reopen<2;++reopen) {
        open("form","Native author filtered form");auto preview=locate("Native author filtered form");auto root=makePreviewFormObject(*preview);
        auto* field=preview->findChild<QLineEdit*>("access-control-label");auto* selector=preview->findChild<QComboBox*>("access-record-selector");
        assert(preview->hasDataSource() && field && !field->isReadOnly() && selector->count()==2 && field->text()==(reopen?"filtered GUI edit":"second"));
        assert(root->member("FilterOn",{}).truthy() && root->member("OrderByOn",{}).truthy());
        if(!reopen) {
            field->setFocus();field->selectAll();QTest::keyClicks(field,"filtered GUI edit");
            QTest::mouseClick(preview->findChild<QPushButton*>("access-save-record"),Qt::LeftButton);
            assert(!preview->hasUnsavedChanges() && field->text()=="filtered GUI edit");
        } else {
            root->assign("FilterOn",VbaValue::logical(false));assert(selector->count()==3);
            root->assign("OrderByOn",VbaValue::logical(false));selector->setCurrentIndex(1);assert(field->text()=="aliased GUI edit");
        }
        assert(preview->close());dispose();
    }
    assert(check.exec("SELECT label FROM author_query_edit_probe ORDER BY id") && check.next() && check.value(0).toString()=="hidden" && check.next() && check.value(0).toString()=="filtered GUI edit" && check.next() && check.value(0).toString()=="aliased GUI edit" && !check.next());check.finish();
    assert(window.deleteDatabaseObject(2,"Native author filtered form").value("error").toInt()==0);
    assert(window.deleteDatabaseObject(1,"Native author filtered query").value("error").toInt()==0);
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-query-designer");
        designer->findChild<QLineEdit*>("native-query-name")->setText("Native author integer parameter query");
        designer->findChild<QPlainTextEdit*>("native-query-sql")->setPlainText("PARAMETERS minimum Long; SELECT * FROM author_query_edit_probe WHERE id>=minimum ORDER BY id DESC");
        designer->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText("Native author parameter edit form");
        designer->findChild<QComboBox*>("native-form-source")->setCurrentText("Native author integer parameter query");
        QTimer::singleShot(0,designer,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-form-options-dialog");
            dialog->findChild<QCheckBox*>("native-form-option-edits")->setChecked(true);
            dialog->findChild<QDialogButtonBox*>("native-form-options-buttons")->button(QDialogButtonBox::Ok)->click();
        });
        designer->findChild<QPushButton*>("native-form-options")->click();
        designer->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    answerParameter("minimum","",true);open("form","Native author parameter edit form");
    assert(!AccessFormPreview::projectObjectLoaded(db,linaccess::AccessDocumentKind::Form,"Native author parameter edit form"));
    for(int reopen=0;reopen<2;++reopen) {
        QTimer::singleShot(0,&window,[&,reopen] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-document-parameter-dialog");
            auto* field=dialog->findChild<QLineEdit*>("native-document-parameter-value");assert(field && field->property("parameter_name").toString()=="minimum");
            auto* ok=dialog->findChild<QDialogButtonBox*>("native-document-parameter-buttons")->button(QDialogButtonBox::Ok);
            field->setText("2147483648");ok->click();
            assert(dialog->isVisible() && !dialog->findChild<QLabel*>("native-document-parameter-status")->text().isEmpty());
            field->setText(reopen?"3":"2");ok->click();
        });open("form","Native author parameter edit form");
        auto preview=locate("Native author parameter edit form");auto root=makePreviewFormObject(*preview);
        auto* field=preview->findChild<QLineEdit*>("access-control-label");auto* selector=preview->findChild<QComboBox*>("access-record-selector");
        assert(preview->hasDataSource() && field && !field->isReadOnly() && selector->count()==(reopen?2:3) && field->text()==(reopen?"parameter GUI edit":"aliased GUI edit"));
        if(!reopen) {
            field->setFocus();field->selectAll();QTest::keyClicks(field,"parameter GUI edit");
            QTest::mouseClick(preview->findChild<QPushButton*>("access-save-record"),Qt::LeftButton);
            assert(!preview->hasUnsavedChanges() && field->text()=="parameter GUI edit");
        }
        root->member("Requery",{});assert(selector->count()==(reopen?2:3) && field->text()=="parameter GUI edit");
        assert(preview->close());dispose();
    }
    assert(check.exec("SELECT label FROM author_query_edit_probe ORDER BY id") && check.next() && check.value(0).toString()=="hidden" && check.next() && check.value(0).toString()=="filtered GUI edit" && check.next() && check.value(0).toString()=="parameter GUI edit" && !check.next());check.finish();
    assert(window.deleteDatabaseObject(2,"Native author parameter edit form").value("error").toInt()==0);
    assert(window.deleteDatabaseObject(1,"Native author integer parameter query").value("error").toInt()==0);
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-query-designer");
        designer->findChild<QLineEdit*>("native-query-name")->setText("Native author text parameter query");
        designer->findChild<QPlainTextEdit*>("native-query-sql")->setPlainText("PARAMETERS lookup Text(255); SELECT * FROM author_query_edit_probe WHERE label=lookup ORDER BY id DESC");
        designer->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText("Native author text parameter form");
        designer->findChild<QComboBox*>("native-form-source")->setCurrentText("Native author text parameter query");
        QTimer::singleShot(0,designer,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-form-options-dialog");
            dialog->findChild<QCheckBox*>("native-form-option-edits")->setChecked(true);
            dialog->findChild<QDialogButtonBox*>("native-form-options-buttons")->button(QDialogButtonBox::Ok)->click();
        });
        designer->findChild<QPushButton*>("native-form-options")->click();
        designer->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    for(int reopen=0;reopen<2;++reopen) {
        QTimer::singleShot(0,&window,[&,reopen] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-document-parameter-dialog");
            auto* field=dialog->findChild<QLineEdit*>("native-document-parameter-value");assert(field && field->property("parameter_name").toString()=="lookup");
            field->setText(reopen?"text parameter GUI's":"parameter GUI edit");
            dialog->findChild<QDialogButtonBox*>("native-document-parameter-buttons")->button(QDialogButtonBox::Ok)->click();
        });open("form","Native author text parameter form");
        auto preview=locate("Native author text parameter form");auto root=makePreviewFormObject(*preview);
        auto* field=preview->findChild<QLineEdit*>("access-control-label");auto* selector=preview->findChild<QComboBox*>("access-record-selector");
        assert(preview->hasDataSource() && field && !field->isReadOnly() && selector->count()==2 && field->text()==(reopen?"text parameter GUI's":"parameter GUI edit"));
        if(!reopen) {
            field->setFocus();field->selectAll();QTest::keyClicks(field,"text parameter GUI's");
            QTest::mouseClick(preview->findChild<QPushButton*>("access-save-record"),Qt::LeftButton);
            assert(!preview->hasUnsavedChanges() && selector->count()==1 && !root->member("NewRecord",{}).truthy());
            root->member("Requery",{});assert(selector->count()==1);
        }
        assert(preview->close());dispose();
    }
    assert(check.exec("SELECT label FROM author_query_edit_probe ORDER BY id") && check.next() && check.value(0).toString()=="hidden" && check.next() && check.value(0).toString()=="filtered GUI edit" && check.next() && check.value(0).toString()=="text parameter GUI's" && !check.next());check.finish();
    assert(window.deleteDatabaseObject(2,"Native author text parameter form").value("error").toInt()==0);
    assert(window.deleteDatabaseObject(1,"Native author text parameter query").value("error").toInt()==0);
    assert(check.exec("DROP TABLE author_query_edit_probe"));check.finish();
    assert(check.exec("CREATE TABLE author_typed_parameter_probe(id INTEGER PRIMARY KEY,stamp DATETIME,enabled BOOLEAN,note TEXT)"));
    assert(check.exec("INSERT INTO author_typed_parameter_probe VALUES(1,'2026-12-25 12:00:00',-1,'old'),(2,'2026-12-26 10:00:00',1,'true one'),(3,'2026-12-27 11:00:00',-1,'true minus'),(4,'2026-12-28 12:00:00',0,'false')"));check.finish();
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-query-designer");
        designer->findChild<QLineEdit*>("native-query-name")->setText("Native author typed parameter query");
        designer->findChild<QPlainTextEdit*>("native-query-sql")->setPlainText("PARAMETERS firstDate DateTime, wanted YesNo; SELECT * FROM author_typed_parameter_probe WHERE firstDate<=stamp AND (enabled=wanted OR NOT (enabled<>wanted)) ORDER BY id");
        designer->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText("Native author typed parameter form");
        designer->findChild<QComboBox*>("native-form-source")->setCurrentText("Native author typed parameter query");
        QTimer::singleShot(0,designer,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-form-options-dialog");
            dialog->findChild<QCheckBox*>("native-form-option-edits")->setChecked(true);
            dialog->findChild<QDialogButtonBox*>("native-form-options-buttons")->button(QDialogButtonBox::Ok)->click();
        });
        designer->findChild<QPushButton*>("native-form-options")->click();
        designer->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    for(int reopen=0;reopen<2;++reopen) {
        QTimer::singleShot(0,&window,[&,reopen] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-document-parameter-dialog");
            QLineEdit* date=nullptr;QLineEdit* wanted=nullptr;
            for(auto* field:dialog->findChildren<QLineEdit*>("native-document-parameter-value")) {
                if(field->property("parameter_name").toString()=="firstDate")date=field;
                if(field->property("parameter_name").toString()=="wanted")wanted=field;
            }
            assert(date && wanted);
            auto* ok=dialog->findChild<QDialogButtonBox*>("native-document-parameter-buttons")->button(QDialogButtonBox::Ok);
            assert(date->placeholderText().contains("TT.MM.JJJJ") && wanted->placeholderText().contains("Ja / Nein"));
            auto* status=dialog->findChild<QLabel*>("native-document-parameter-status");
            date->setText("31.02.2026");wanted->setText(reopen?"Nein":"Ja");ok->click();
            assert(dialog->isVisible() && status->text().contains("firstDate") && wanted->text()==(reopen?"Nein":"Ja"));
            assert(dialog->focusWidget()==date && date->selectedText()==date->text());
            date->setText(reopen?"2026-12-26":"26.12.2026 10:00:00");wanted->setText("invalid-boolean");ok->click();
            assert(dialog->isVisible() && status->text().contains("wanted"));
            assert(dialog->focusWidget()==wanted && wanted->selectedText()==wanted->text());
            wanted->setText(reopen?"false":"Ja");ok->click();assert(!dialog->isVisible());
        });open("form","Native author typed parameter form");
        auto preview=locate("Native author typed parameter form");
        auto* note=preview->findChild<QLineEdit*>("access-control-note");auto* selector=preview->findChild<QComboBox*>("access-record-selector");
        assert(preview->hasDataSource() && note && !note->isReadOnly() && selector->count()==(reopen?2:3) && note->text()==(reopen?"false":"true one"));
        if(!reopen) {
            note->setFocus();note->selectAll();QTest::keyClicks(note,"typed date GUI");
            QTest::mouseClick(preview->findChild<QPushButton*>("access-save-record"),Qt::LeftButton);
            assert(!preview->hasUnsavedChanges() && note->text()=="typed date GUI");
        }
        assert(preview->close());dispose();
    }
    assert(check.exec("SELECT note,enabled FROM author_typed_parameter_probe ORDER BY id") && check.next() && check.value(0).toString()=="old" && check.value(1).toInt()==-1 && check.next() && check.value(0).toString()=="typed date GUI" && check.value(1).toInt()==1 && check.next() && check.value(0).toString()=="true minus" && check.value(1).toInt()==-1 && check.next() && check.value(0).toString()=="false" && check.value(1).toInt()==0 && !check.next());check.finish();
    assert(window.deleteDatabaseObject(2,"Native author typed parameter form").value("error").toInt()==0);
    assert(window.deleteDatabaseObject(1,"Native author typed parameter query").value("error").toInt()==0);
    assert(check.exec("DROP TABLE author_typed_parameter_probe"));check.finish();
    phase("authored: all saved entry view cases checked");
    // Author a checked Currency predicate and enter an amount beyond the
    // exact Double range through the actual manual parameter dialog.
    assert(check.exec("CREATE TABLE author_currency_parameter_probe(id INTEGER PRIMARY KEY,amount CURRENCY_TICKS,note TEXT)"));
    assert(check.exec("INSERT INTO author_currency_parameter_probe VALUES(1,9007199254740993,'high'),(2,9007199254740992,'neighbor'),(3,9223372036854775807,'max')"));check.finish();
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-query-designer");
        designer->findChild<QLineEdit*>("native-query-name")->setText("Native author currency parameter query");
        designer->findChild<QPlainTextEdit*>("native-query-sql")->setPlainText("PARAMETERS minimum Currency; SELECT * FROM author_currency_parameter_probe WHERE amount>=minimum ORDER BY id");
        designer->findChild<QPushButton*>("native-query-save")->click();
    });action(window,"+ Abfrage")->trigger();
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText("Native author currency parameter form");
        designer->findChild<QComboBox*>("native-form-source")->setCurrentText("Native author currency parameter query");
        QTimer::singleShot(0,designer,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-form-options-dialog");
            dialog->findChild<QCheckBox*>("native-form-option-edits")->setChecked(true);
            dialog->findChild<QDialogButtonBox*>("native-form-options-buttons")->button(QDialogButtonBox::Ok)->click();
        });
        designer->findChild<QPushButton*>("native-form-options")->click();
        designer->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    for(int reopen=0;reopen<2;++reopen) {
        answerParameter("minimum",reopen?"922337203685477.5807":"900719925474.0993");open("form","Native author currency parameter form");
        auto preview=locate("Native author currency parameter form");auto* note=preview->findChild<QLineEdit*>("access-control-note");auto* selector=preview->findChild<QComboBox*>("access-record-selector");
        assert(preview->hasDataSource() && note && !note->isReadOnly() && selector->count()==(reopen?2:3) && note->text()==(reopen?"max":"high"));
        if(!reopen) {
            note->setFocus();note->selectAll();QTest::keyClicks(note,"exact currency GUI");
            QTest::mouseClick(preview->findChild<QPushButton*>("access-save-record"),Qt::LeftButton);
            assert(!preview->hasUnsavedChanges() && note->text()=="exact currency GUI");
        }
        assert(preview->close());dispose();
    }
    assert(check.exec("SELECT amount,note FROM author_currency_parameter_probe ORDER BY id") && check.next() && check.value(0).toLongLong()==9007199254740993LL && check.value(1).toString()=="exact currency GUI" && check.next() && check.value(0).toLongLong()==9007199254740992LL && check.value(1).toString()=="neighbor" && check.next() && check.value(0).toLongLong()==9223372036854775807LL && check.value(1).toString()=="max" && !check.next());check.finish();
    assert(window.deleteDatabaseObject(2,"Native author currency parameter form").value("error").toInt()==0);
    assert(window.deleteDatabaseObject(1,"Native author currency parameter query").value("error").toInt()==0);
    assert(check.exec("DROP TABLE author_currency_parameter_probe"));check.finish();
    phase("authored: typed exact currency parameter checked");
    // Native authoring of a bound option group with independently named,
    // signed values. The user need not handwrite imported layout syntax.
    assert(check.exec("CREATE TABLE author_option_probe(id INTEGER PRIMARY KEY,choice INTEGER)"));assert(check.exec("INSERT INTO author_option_probe VALUES(1,1)"));check.finish();
    assert(check.exec("CREATE TABLE author_option_trace(mark TEXT)"));assert(check.exec("CREATE TRIGGER author_option_update AFTER UPDATE ON author_option_probe BEGIN INSERT INTO author_option_trace VALUES('W'); END"));check.finish();
    const auto optionTrace=[&] {assert(check.exec("SELECT mark FROM author_option_trace ORDER BY rowid"));QString result;while(check.next())result+=check.value(0).toString();check.finish();return result;};
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText("Native author options form");
        designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_option_probe");
        auto* fields=designer->findChild<QListWidget*>("native-form-fields");for(int i=0;i<fields->count();++i)fields->item(i)->setCheckState(fields->item(i)->data(Qt::UserRole).toString()=="choice"?Qt::Unchecked:Qt::Checked);
        designer->findChild<QPlainTextEdit*>("native-form-vba")->setPlainText(R"VBA(Sub Selection_BeforeUpdate(Cancel As Integer)
CurrentDb.Execute "INSERT INTO author_option_trace VALUES('B')"
If Me.Tag="block" Then Cancel=True
End Sub
Sub Selection_AfterUpdate()
CurrentDb.Execute "INSERT INTO author_option_trace VALUES('A')"
End Sub
Sub Selection_Click()
CurrentDb.Execute "INSERT INTO author_option_trace VALUES('C')"
Me.Tag=CStr(Me.Selection)
End Sub)VBA");
        QTimer::singleShot(0,designer,[&] {
            auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-form-controls-editor");
            auto* grid=editor->findChild<QTableWidget*>("native-form-controls-grid");editor->findChild<QPushButton*>("native-form-controls-add")->click();
            qobject_cast<QComboBox*>(grid->cellWidget(0,0))->setCurrentText("OptionGroup");grid->item(0,1)->setText("Selection");grid->item(0,3)->setText("choice");grid->item(0,14)->setText("2");
            QTimer::singleShot(0,editor,[&] {
                auto* options=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(options && options->objectName()=="native-form-option-members-dialog");auto* members=options->findChild<QTableWidget*>("native-form-option-members");assert(members->rowCount()==2);
                options->findChild<QPushButton*>("native-form-option-member-add")->click();
                const QStringList names{"ChoiceOne","ChoiceTwo","ChoiceNegative"},captions{"Eins","Zwei","Minus drei"},values{"1","2","-3"};
                for(int i=0;i<3;++i){members->item(i,0)->setText(names[i]);members->item(i,1)->setText(captions[i]);members->item(i,2)->setText(values[i]);}
                auto* ok=options->findChild<QDialogButtonBox*>("native-form-option-members-buttons")->button(QDialogButtonBox::Ok);members->item(2,2)->setText("2");ok->click();assert(options->isVisible());members->item(2,2)->setText("-3");ok->click();assert(!options->isVisible());
            });editor->findChild<QPushButton*>("native-form-control-options")->click();
            assert(grid->item(0,7)->text().toInt()>=1320);editor->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
        });designer->findChild<QPushButton*>("native-form-controls")->click();designer->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    const auto optionDefinition=QJsonDocument::fromJson(definition("form","Native author options form")).object();assert(optionDefinition.value("controls").toArray()[0].toObject().value("options").toArray().size()==3);
    open("form","Native author options form");auto optionForm=locate("Native author options form");auto optionRoot=makePreviewFormObject(*optionForm);
    auto* one=optionForm->findChild<QAbstractButton*>("access-control-ChoiceOne");auto* two=optionForm->findChild<QAbstractButton*>("access-control-ChoiceTwo");auto* negative=optionForm->findChild<QAbstractButton*>("access-control-ChoiceNegative");assert(optionForm->hasDataSource() && one && two && negative && one->isChecked() && !two->isChecked());
    two->setFocus();QTest::keyClick(two,Qt::Key_Space);assert(two->isChecked() && !one->isChecked() && optionRoot->member("Tag",{}).asText()=="2");
    assert(optionTrace()=="BAC" && optionForm->hasUnsavedChanges());
    assert(check.exec("SELECT choice FROM author_option_probe WHERE id=1") && check.next() && check.value(0).toInt()==1);check.finish();
    QTest::mouseClick(optionForm->findChild<QPushButton*>("access-save-record"),Qt::LeftButton);
    assert(check.exec("SELECT choice FROM author_option_probe WHERE id=1") && check.next() && check.value(0).toInt()==2);check.finish();
    assert(optionTrace()=="BACW" && !optionForm->hasUnsavedChanges());
    two->setFocus();QTest::keyClick(two,Qt::Key_Space);assert(two->isChecked() && optionTrace()=="BACWC" && !optionForm->hasUnsavedChanges());
    assert(check.exec("SELECT choice FROM author_option_probe WHERE id=1") && check.next() && check.value(0).toInt()==2);check.finish();
    auto* optionsSelector=optionForm->findChild<QComboBox*>("access-record-selector");optionsSelector->setCurrentIndex(0);assert(two->isChecked() && !one->isChecked());
    optionRoot->assign("Tag",VbaValue::string("block"));negative->setFocus();QTest::keyClick(negative,Qt::Key_Space);assert(negative->isChecked() && !two->isChecked() && optionTrace()=="BACWCB" && optionForm->hasUnsavedChanges());
    optionRoot->assign("Tag",VbaValue::string("allow"));negative->setFocus();QTest::keyClick(negative,Qt::Key_Space);assert(negative->isChecked() && !two->isChecked() && optionTrace()=="BACWCBBAC");
    QTest::mouseClick(optionForm->findChild<QPushButton*>("access-save-record"),Qt::LeftButton);
    assert(check.exec("SELECT id,choice FROM author_option_probe ORDER BY id") && check.next() && check.value(0).toInt()==1 && check.value(1).toInt()==2 && check.next() && check.value(0).toInt()==2 && check.value(1).toInt()==-3 && !check.next());check.finish();
    assert(optionForm->close());dispose();open("form","Native author options form");optionForm=locate("Native author options form");assert(optionForm->findChild<QAbstractButton*>("access-control-ChoiceTwo")->isChecked());assert(optionForm->close());dispose();
    assert(window.deleteDatabaseObject(2,"Native author options form").value("error").toInt()==0);assert(check.exec("DROP TABLE author_option_probe"));assert(check.exec("DROP TABLE author_option_trace"));check.finish();
    phase("authored: bound group and choices checked");
    // Build an actual native child and embed it by name in a newly authored
    // parent. Source validation never opens a form or runs its VBA.
    assert(check.exec("CREATE TABLE author_subform_probe(id INTEGER PRIMARY KEY,note TEXT)"));assert(check.exec("INSERT INTO author_subform_probe VALUES(1,'embedded original')"));check.finish();
    QTimer::singleShot(0,&window,[&] {auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");designer->findChild<QLineEdit*>("native-form-name")->setText("Native author child");designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_subform_probe");designer->findChild<QPushButton*>("native-form-save")->click();});action(window,"+ Formular")->trigger();
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");designer->findChild<QLineEdit*>("native-form-name")->setText("Native author parent");
        QTimer::singleShot(0,designer,[&] {
            auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-form-controls-editor");auto* grid=editor->findChild<QTableWidget*>("native-form-controls-grid");editor->findChild<QPushButton*>("native-form-controls-add")->click();
            qobject_cast<QComboBox*>(grid->cellWidget(0,0))->setCurrentText("Subform");grid->item(0,1)->setText("EmbeddedChild");grid->item(0,6)->setText("12000");grid->item(0,7)->setText("9000");grid->item(0,17)->setText("Native author child");editor->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
        });designer->findChild<QPushButton*>("native-form-controls")->click();designer->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    const auto parentDesign=QJsonDocument::fromJson(definition("form","Native author parent")).object();assert(parentDesign.value("controls").toArray()[0].toObject().value("source_object").toString()=="Native author child");
    int selfError=0;try {(void)linaccess::nativeStoredForm("Native author child",parentDesign,db);}catch(const VbaRuntimeError& error){selfError=error.number;}assert(selfError==3251);
    auto cycle=parentDesign;auto controls=cycle.value("controls").toArray();auto embedded=controls[0].toObject();embedded["source_object"]="Native author parent";controls[0]=embedded;cycle["controls"]=controls;
    int indirectError=0;try {(void)linaccess::nativeStoredForm("Native author child",cycle,db);}catch(const VbaRuntimeError& error){indirectError=error.number;}assert(indirectError==3251);
    embedded["source_object"]="Missing native child";controls[0]=embedded;cycle["controls"]=controls;int missingError=0;try{(void)linaccess::nativeStoredForm("Native author parent",cycle,db);}catch(const VbaRuntimeError& error){missingError=error.number;}assert(missingError==3265);
    open("form","Native author parent");auto parent=locate("Native author parent");auto* child=dynamic_cast<AccessFormPreview*>(parent->findChild<QWidget*>("access-control-EmbeddedChild"));assert(child && child->hasDataSource());
    auto* childEntry=child->findChild<QLineEdit*>("access-control-note");assert(childEntry && !childEntry->isReadOnly() && childEntry->text()=="embedded original");childEntry->setFocus();childEntry->selectAll();QTest::keyClicks(childEntry,"embedded saved");QTest::mouseClick(child->findChild<QPushButton*>("access-save-record"),Qt::LeftButton);
    assert(check.exec("SELECT note FROM author_subform_probe WHERE id=1") && check.next() && check.value(0).toString()=="embedded saved");check.finish();
    assert(parent->close());dispose();open("form","Native author parent");parent=locate("Native author parent");child=dynamic_cast<AccessFormPreview*>(parent->findChild<QWidget*>("access-control-EmbeddedChild"));assert(child && child->findChild<QLineEdit*>("access-control-note")->text()=="embedded saved");assert(parent->close());dispose();
    assert(window.deleteDatabaseObject(2,"Native author parent").value("error").toInt()==0);assert(window.deleteDatabaseObject(2,"Native author child").value("error").toInt()==0);assert(check.exec("DROP TABLE author_subform_probe"));check.finish();
    // Real linked native browsing: never load all child rows on construction,
    // and follow the current persisted master primary key on navigation.
    assert(check.exec("CREATE TABLE author_link_master(id INTEGER PRIMARY KEY,caption TEXT)"));assert(check.exec("INSERT INTO author_link_master VALUES(1,'A'),(2,'B'),(3,'empty')"));
    assert(check.exec("CREATE TABLE author_link_child(id INTEGER PRIMARY KEY,parent_id INTEGER,note TEXT)"));assert(check.exec("INSERT INTO author_link_child VALUES(1,1,'A1'),(2,1,'A2'),(3,2,'B1'),(4,NULL,'unlinked'),(5,99,'other')"));check.finish();
    QTimer::singleShot(0,&window,[&] {auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");designer->findChild<QLineEdit*>("native-form-name")->setText("Native linked child");designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_link_child");auto* fields=designer->findChild<QListWidget*>("native-form-fields");for(int i=0;i<fields->count();++i)fields->item(i)->setCheckState(Qt::Checked);designer->findChild<QPushButton*>("native-form-save")->click();});action(window,"+ Formular")->trigger();
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");designer->findChild<QLineEdit*>("native-form-name")->setText("Native linked parent");designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_link_master");
        QTimer::singleShot(0,designer,[&] {
            auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-form-controls-editor");auto* grid=editor->findChild<QTableWidget*>("native-form-controls-grid");editor->findChild<QPushButton*>("native-form-controls-add")->click();
            qobject_cast<QComboBox*>(grid->cellWidget(0,0))->setCurrentText("Subform");grid->item(0,1)->setText("LinkedChild");grid->item(0,6)->setText("12000");grid->item(0,7)->setText("9000");grid->item(0,17)->setText("Native linked child");grid->item(0,18)->setText("id");grid->item(0,19)->setText("parent_id");editor->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
        });designer->findChild<QPushButton*>("native-form-controls")->click();designer->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    const auto linkedDesign=QJsonDocument::fromJson(definition("form","Native linked parent")).object();assert(linkedDesign.value("controls").toArray()[0].toObject().value("link_child_field").toString()=="parent_id");
    auto wrong=linkedDesign;auto members=wrong.value("controls").toArray();auto member=members[0].toObject();member["link_master_field"]="caption";members[0]=member;wrong["controls"]=members;int rejectedLink=0;try{(void)linaccess::nativeStoredForm("Native linked parent",wrong,db);}catch(const VbaRuntimeError& error){rejectedLink=error.number;}assert(rejectedLink==3251);
    open("form","Native linked parent");auto linkedParent=locate("Native linked parent");auto* linkedChild=dynamic_cast<AccessFormPreview*>(linkedParent->findChild<QWidget*>("access-control-LinkedChild"));
    if(!linkedChild || !linkedChild->hasDataSource()) {auto* label=linkedParent->findChild<QLabel*>("access-control-LinkedChild");std::cerr<<"Linked child diagnostic: "<<(linkedChild?linkedChild->dataSourceErrorNumber():-1)<<" "<<(label?label->text().toStdString():std::string{})<<"\n";assert(false);}
    auto* masterSelector=linkedParent->findChild<QComboBox*>("access-record-selector");auto* childSelector=linkedChild->findChild<QComboBox*>("access-record-selector");auto* childNote=linkedChild->findChild<QLineEdit*>("access-control-note");
    assert(masterSelector && childSelector && childNote && childNote->isReadOnly() && childSelector->count()==3 && childNote->text()=="A1" && !linkedChild->findChild<QCheckBox*>("access-filter-on")->isEnabled());
    childSelector->setCurrentIndex(2);assert(childNote->text()=="A2");masterSelector->setCurrentIndex(2);assert(childSelector->count()==2 && childNote->text()=="B1");
    masterSelector->setCurrentIndex(3);assert(childSelector->count()==1 && childNote->text().isEmpty());masterSelector->setCurrentIndex(0);assert(childSelector->count()==1 && childNote->text().isEmpty());masterSelector->setCurrentIndex(1);assert(childSelector->count()==3 && childNote->text()=="A1");
    auto linkedRoot=makePreviewFormObject(*linkedChild);for(const auto& prop:{"AllowEdits","FilterOn","AllowAdditions","AllowDeletions"}) {int err=0;try{linkedRoot->assign(prop,VbaValue::logical(true));}catch(const VbaRuntimeError& error){err=error.number;}assert(err==3251);}
    assert(linkedChild->hasDataSource() && childSelector->count()==3 && childNote->isReadOnly());assert(linkedParent->close());dispose();
    assert(window.deleteDatabaseObject(2,"Native linked parent").value("error").toInt()==0);
    phase("authored: embedded child and master browsing checked");
    // Explicit existing-row opt-in uses the same native authoring surface;
    // navigation saves a child draft while the original master is current.

    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");designer->findChild<QLineEdit*>("native-form-name")->setText("Native linked editable parent");designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_link_master");
        QTimer::singleShot(0,designer,[&] {
            auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-form-controls-editor");auto* grid=editor->findChild<QTableWidget*>("native-form-controls-grid");editor->findChild<QPushButton*>("native-form-controls-add")->click();
            qobject_cast<QComboBox*>(grid->cellWidget(0,0))->setCurrentText("Subform");grid->item(0,1)->setText("LinkedEditable");grid->item(0,6)->setText("12000");grid->item(0,7)->setText("9000");grid->item(0,17)->setText("Native linked child");grid->item(0,18)->setText("id");grid->item(0,19)->setText("parent_id");auto* edit=qobject_cast<QCheckBox*>(grid->cellWidget(0,20));assert(edit && !edit->isChecked());edit->setChecked(true);editor->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
        });designer->findChild<QPushButton*>("native-form-controls")->click();designer->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    assert(QJsonDocument::fromJson(definition("form","Native linked editable parent")).object().value("controls").toArray()[0].toObject().value("link_edit_existing").toBool());
    assert(check.exec("CREATE TABLE author_partial_audit(child_id INTEGER)"));assert(check.exec("CREATE TRIGGER author_partial_child AFTER UPDATE OF note ON author_link_child WHEN NEW.note='partial child saved' BEGIN INSERT INTO author_partial_audit VALUES(NEW.id); END"));assert(check.exec("CREATE TRIGGER author_partial_parent BEFORE UPDATE OF caption ON author_link_master WHEN NEW.caption='blocked parent' BEGIN SELECT RAISE(ABORT,'parent validation failed'); END"));check.finish();
    open("form","Native linked editable parent");auto editableParent=locate("Native linked editable parent");assert(editableParent);auto* editableChild=dynamic_cast<AccessFormPreview*>(editableParent->findChild<QWidget*>("access-control-LinkedEditable"));if(!editableChild || !editableChild->hasDataSource()){auto* label=editableParent->findChild<QLabel*>("access-control-LinkedEditable");std::cerr<<"linked edit child data "<<(editableChild?editableChild->dataSourceErrorNumber():-1)<<" "<<(label?label->text().toStdString():std::string{})<<"\n";assert(false);}
    auto* editableSelector=editableParent->findChild<QComboBox*>("access-record-selector");auto* linkedNote=editableChild->findChild<QLineEdit*>("access-control-note");auto* linkedKey=editableChild->findChild<QLineEdit*>("access-control-parent_id");auto* childKey=editableChild->findChild<QLineEdit*>("access-control-id");
    assert(linkedNote && linkedKey && childKey && !linkedNote->isReadOnly() && linkedNote->text()=="A1" && linkedKey->isReadOnly() && childKey->isReadOnly());
    linkedNote->setFocus();linkedNote->selectAll();QTest::keyClicks(linkedNote,"A1 linked edit");editableSelector->setCurrentIndex(2);
    assert(editableSelector->currentIndex()==2 && linkedNote->text()=="B1" && !editableChild->hasUnsavedChanges());
    assert(check.exec("SELECT note,parent_id FROM author_link_child WHERE id=1") && check.next() && check.value(0).toString()=="A1 linked edit" && check.value(1).toInt()==1);check.finish();
    linkedNote->setFocus();linkedNote->selectAll();QTest::keyClicks(linkedNote,"local unsaved");assert(check.exec("UPDATE author_link_child SET note='external' WHERE id=3"));check.finish();
    editableSelector->setCurrentIndex(1);assert(editableSelector->currentIndex()==2 && editableChild->hasUnsavedChanges());assert(check.exec("SELECT note,parent_id FROM author_link_child WHERE id=3") && check.next() && check.value(0).toString()=="external" && check.value(1).toInt()==2);check.finish();
    makePreviewFormObject(*editableChild)->member("Undo",{});editableSelector->setCurrentIndex(1);assert(editableSelector->currentIndex()==1 && linkedNote->text()=="A1 linked edit");

    // Child and parent are separate save boundaries. A rejected parent
    // move must report the accepted child write and retain only the pending
    // parent draft; retry must not execute that child UPDATE again.
    makePreviewControlsObject(*editableParent)->member("Item",{VbaValue::string("caption")}).object->assign("Value",VbaValue::string("blocked parent"));makePreviewControlsObject(*editableChild)->member("Item",{VbaValue::string("note")}).object->assign("Value",VbaValue::string("partial child saved"));assert(editableParent->hasUnsavedChanges() && editableChild->hasUnsavedChanges());
    editableSelector->setCurrentIndex(2);auto* parentStatus=editableParent->findChild<QLabel*>("access-record-status",Qt::FindDirectChildrenOnly);if(!(parentStatus && parentStatus->text().contains("Teilweise gespeichert") && parentStatus->text().contains("Native linked child") && parentStatus->text().contains("Hauptdatensatz nicht gespeichert"))){std::cerr<<"Partial-save diagnostic: parent status="<<(parentStatus?parentStatus->text().toStdString():"missing")<<" parent index="<<editableSelector->currentIndex()<<" parent dirty="<<editableParent->hasUnsavedChanges()<<" child dirty="<<editableChild->hasUnsavedChanges()<<"\n";assert(false);}
    assert(editableSelector->currentIndex()==1 && editableParent->hasUnsavedChanges() && !editableChild->hasUnsavedChanges());assert(check.exec("SELECT note FROM author_link_child WHERE id=1") && check.next() && check.value(0).toString()=="partial child saved");check.finish();assert(check.exec("SELECT caption FROM author_link_master WHERE id=1") && check.next() && check.value(0).toString()=="A");check.finish();assert(check.exec("SELECT count(*) FROM author_partial_audit WHERE child_id=1") && check.next() && check.value(0).toInt()==1);check.finish();
    makePreviewControlsObject(*editableParent)->member("Item",{VbaValue::string("caption")}).object->assign("Value",VbaValue::string("A"));editableSelector->setCurrentIndex(2);assert(editableSelector->currentIndex()==2 && !editableParent->hasUnsavedChanges() && !editableChild->hasUnsavedChanges() && !parentStatus->text().contains("Teilweise gespeichert"));assert(check.exec("SELECT count(*) FROM author_partial_audit WHERE child_id=1") && check.next() && check.value(0).toInt()==1);check.finish();
    assert(check.exec("UPDATE author_link_child SET note='A1 linked edit' WHERE id=1"));check.finish();editableSelector->setCurrentIndex(1);assert(linkedNote->text()=="A1 linked edit");

    // An externally removed master cannot authorize a stale write.
    linkedNote->setFocus();linkedNote->selectAll();QTest::keyClicks(linkedNote,"stale master edit");assert(check.exec("DELETE FROM author_link_master WHERE id=1"));check.finish();QTest::mouseClick(editableChild->findChild<QPushButton*>("access-save-record"),Qt::LeftButton);
    assert(editableChild->hasUnsavedChanges() && check.exec("SELECT note FROM author_link_child WHERE id=1") && check.next() && check.value(0).toString()=="A1 linked edit");check.finish();
    assert(check.exec("INSERT INTO author_link_master VALUES(1,'A')"));check.finish();makePreviewFormObject(*editableChild)->member("Undo",{});
    assert(editableParent->close());dispose();assert(window.deleteDatabaseObject(2,"Native linked editable parent").value("error").toInt()==0);
    assert(check.exec("DROP TRIGGER author_partial_child"));assert(check.exec("DROP TRIGGER author_partial_parent"));assert(check.exec("DROP TABLE author_partial_audit"));check.finish();
    phase("authored: linked editing and master failure checked");
    // Explicit linked insert supplies the active master key itself, not
    // a writable field value or a default from a previous master.
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");designer->findChild<QLineEdit*>("native-form-name")->setText("Native linked inserting parent");designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_link_master");
        QTimer::singleShot(0,designer,[&] {
            auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-form-controls-editor");auto* grid=editor->findChild<QTableWidget*>("native-form-controls-grid");editor->findChild<QPushButton*>("native-form-controls-add")->click();
            qobject_cast<QComboBox*>(grid->cellWidget(0,0))->setCurrentText("Subform");grid->item(0,1)->setText("LinkedInsert");grid->item(0,6)->setText("12000");grid->item(0,7)->setText("9000");grid->item(0,17)->setText("Native linked child");grid->item(0,18)->setText("id");grid->item(0,19)->setText("parent_id");auto* edit=qobject_cast<QCheckBox*>(grid->cellWidget(0,20));auto* add=qobject_cast<QCheckBox*>(grid->cellWidget(0,21));auto* remove=qobject_cast<QCheckBox*>(grid->cellWidget(0,22));assert(edit && add && remove && !edit->isChecked() && !add->isChecked() && !remove->isChecked());edit->setChecked(true);add->setChecked(true);remove->setChecked(true);editor->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
        });designer->findChild<QPushButton*>("native-form-controls")->click();designer->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    const auto insertConfig=QJsonDocument::fromJson(definition("form","Native linked inserting parent")).object().value("controls").toArray()[0].toObject();assert(insertConfig.value("link_add_new").toBool() && insertConfig.value("link_delete_existing").toBool());
    assert(check.exec("CREATE TRIGGER author_link_redirect AFTER INSERT ON author_link_child WHEN NEW.note='relink attempt' BEGIN UPDATE author_link_child SET parent_id=99 WHERE id=NEW.id; END"));check.finish();
    open("form","Native linked inserting parent");auto insertingParent=locate("Native linked inserting parent");assert(insertingParent);auto* insertingChild=dynamic_cast<AccessFormPreview*>(insertingParent->findChild<QWidget*>("access-control-LinkedInsert"));assert(insertingChild && insertingChild->hasDataSource());
    auto* insertingMaster=insertingParent->findChild<QComboBox*>("access-record-selector");auto* insertingSelector=insertingChild->findChild<QComboBox*>("access-record-selector");auto* insertingNote=insertingChild->findChild<QLineEdit*>("access-control-note");auto* insertingKey=insertingChild->findChild<QLineEdit*>("access-control-parent_id");auto* insertingSave=insertingChild->findChild<QPushButton*>("access-save-record");assert(insertingMaster && insertingSelector && insertingNote && insertingKey && insertingSave);
    insertingSelector->setCurrentIndex(0);assert(insertingSelector->currentIndex()==0 && insertingKey->isReadOnly() && insertingKey->text()=="1");
    insertingNote->setFocus();QTest::keyClicks(insertingNote,"A new child");QTest::mouseClick(insertingSave,Qt::LeftButton);
    assert(!insertingChild->hasUnsavedChanges() && check.exec("SELECT parent_id FROM author_link_child WHERE note='A new child'") && check.next() && check.value(0).toInt()==1 && !check.next());check.finish();
    insertingMaster->setCurrentIndex(2);insertingSelector->setCurrentIndex(0);assert(insertingKey->text()=="2");
    insertingNote->setFocus();QTest::keyClicks(insertingNote,"relink attempt");QTest::mouseClick(insertingSave,Qt::LeftButton);assert(insertingChild->hasUnsavedChanges());
    assert(check.exec("SELECT count(*) FROM author_link_child WHERE note='relink attempt'") && check.next() && check.value(0).toInt()==0);check.finish();
    makePreviewFormObject(*insertingChild)->member("Undo",{});insertingSelector->setCurrentIndex(0);insertingNote->setFocus();insertingNote->selectAll();QTest::keyClicks(insertingNote,"B new child");QTest::mouseClick(insertingSave,Qt::LeftButton);
    assert(!insertingChild->hasUnsavedChanges() && check.exec("SELECT parent_id FROM author_link_child WHERE note='B new child'") && check.next() && check.value(0).toInt()==2 && !check.next());check.finish();
    auto* remove=insertingChild->findChild<QPushButton*>("access-linked-delete-record");assert(remove && remove->isEnabled() && insertingNote->text()=="B new child");
    const auto answerDelete=[&](QMessageBox::StandardButton answer){QTimer::singleShot(0,insertingChild,[answer]{auto* dialog=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="access-delete-confirm");dialog->button(answer)->click();});};
    answerDelete(QMessageBox::No);QTest::mouseClick(remove,Qt::LeftButton);
    assert(check.exec("SELECT count(*) FROM author_link_child WHERE note='B new child'") && check.next() && check.value(0).toInt()==1);check.finish();assert(insertingNote->text()=="B new child");
    assert(check.exec("UPDATE author_link_child SET parent_id=99 WHERE note='B new child'"));check.finish();QTest::mouseClick(remove,Qt::LeftButton);
    assert(check.exec("SELECT parent_id FROM author_link_child WHERE note='B new child'") && check.next() && check.value(0).toInt()==99);check.finish();
    assert(check.exec("UPDATE author_link_child SET parent_id=2 WHERE note='B new child'"));check.finish();insertingMaster->setCurrentIndex(1);insertingMaster->setCurrentIndex(2);insertingSelector->setCurrentIndex(2);assert(insertingNote->text()=="B new child");
    answerDelete(QMessageBox::Yes);QTest::mouseClick(remove,Qt::LeftButton);
    assert(check.exec("SELECT count(*) FROM author_link_child WHERE note='B new child'") && check.next() && check.value(0).toInt()==0);check.finish();
    insertingMaster->setCurrentIndex(0);assert(insertingSelector->count()==1 && !insertingSave->isEnabled() && !remove->isEnabled() && !makePreviewFormObject(*insertingChild)->member("AllowAdditions",{}).truthy());
    assert(insertingParent->close());dispose();assert(window.deleteDatabaseObject(2,"Native linked inserting parent").value("error").toInt()==0);assert(window.deleteDatabaseObject(2,"Native linked child").value("error").toInt()==0);
    // A linked child with a real Current procedure sees the accepted new
    // master row even at the same child list index, not a rejected switch.
    assert(check.exec("CREATE TABLE author_link_current_trace(note TEXT)"));check.finish();
    const auto linkTrace=[&] {assert(check.exec("SELECT note FROM author_link_current_trace ORDER BY rowid"));QStringList result;while(check.next())result.append(check.value(0).toString());check.finish();return result;};
    QTimer::singleShot(0,&window,[&] {auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");designer->findChild<QLineEdit*>("native-form-name")->setText("Native linked current child");designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_link_child");
        designer->findChild<QPlainTextEdit*>("native-form-vba")->setPlainText(R"VBA(Sub Form_Current()
Me.Tag=CStr(Me!note)
CurrentDb.Execute "INSERT INTO author_link_current_trace VALUES('" & CStr(Me!note) & "')"
End Sub)VBA");designer->findChild<QPushButton*>("native-form-save")->click();});action(window,"+ Formular")->trigger();
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");designer->findChild<QLineEdit*>("native-form-name")->setText("Native linked current parent");designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_link_master");
        QTimer::singleShot(0,designer,[&] {auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-form-controls-editor");auto* grid=editor->findChild<QTableWidget*>("native-form-controls-grid");editor->findChild<QPushButton*>("native-form-controls-add")->click();
            qobject_cast<QComboBox*>(grid->cellWidget(0,0))->setCurrentText("Subform");grid->item(0,1)->setText("LinkedCurrent");grid->item(0,6)->setText("12000");grid->item(0,7)->setText("9000");grid->item(0,17)->setText("Native linked current child");grid->item(0,18)->setText("id");grid->item(0,19)->setText("parent_id");qobject_cast<QCheckBox*>(grid->cellWidget(0,20))->setChecked(true);editor->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
        });designer->findChild<QPushButton*>("native-form-controls")->click();designer->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    assert(linkTrace().isEmpty());open("form","Native linked current parent");auto currentParent=locate("Native linked current parent");assert(currentParent);auto* currentChild=dynamic_cast<AccessFormPreview*>(currentParent->findChild<QWidget*>("access-control-LinkedCurrent"));assert(currentChild && currentChild->hasDataSource());
    auto currentRoot=makePreviewFormObject(*currentChild);auto* currentMaster=currentParent->findChild<QComboBox*>("access-record-selector");auto* currentSelector=currentChild->findChild<QComboBox*>("access-record-selector");auto* currentNote=currentChild->findChild<QLineEdit*>("access-control-note");
    assert(currentMaster && currentSelector && currentNote && currentSelector->currentIndex()==1 && currentNote->text()=="A1 linked edit" && currentRoot->member("Tag",{}).asText()=="A1 linked edit" && linkTrace()==QStringList{"A1 linked edit"});
    currentMaster->setCurrentIndex(2);assert(currentSelector->currentIndex()==1 && currentNote->text()=="external" && currentRoot->member("Tag",{}).asText()=="external" && linkTrace()==QStringList({"A1 linked edit","external"}));
    currentNote->setFocus();currentNote->selectAll();QTest::keyClicks(currentNote,"stale event edit");assert(check.exec("UPDATE author_link_child SET note='event external' WHERE id=3"));check.finish();
    currentMaster->setCurrentIndex(1);assert(currentMaster->currentIndex()==2 && currentChild->hasUnsavedChanges() && linkTrace()==QStringList({"A1 linked edit","external"}));
    currentRoot->member("Undo",{});currentMaster->setCurrentIndex(1);assert(currentMaster->currentIndex()==1 && currentRoot->member("Tag",{}).asText()=="A1 linked edit" && linkTrace()==QStringList({"A1 linked edit","external","A1 linked edit"}));
    currentSelector->setCurrentIndex(2);assert(currentNote->text()=="A2" && currentRoot->member("Tag",{}).asText()=="A2" && linkTrace()==QStringList({"A1 linked edit","external","A1 linked edit","A2"}));
    currentMaster->setCurrentIndex(3);assert(currentSelector->count()==1 && linkTrace()==QStringList({"A1 linked edit","external","A1 linked edit","A2"}));
    assert(currentParent->close());dispose();assert(window.deleteDatabaseObject(2,"Native linked current parent").value("error").toInt()==0);assert(window.deleteDatabaseObject(2,"Native linked current child").value("error").toInt()==0);assert(check.exec("DROP TABLE author_link_current_trace"));check.finish();
    phase("authored: linked insert and Current event checked");
    // Query-backed linked browsing uses a proven projected integer alias,
    // preserves joins, and refuses a changed saved query until reopening.
    const QString linkedQuery="SELECT d.id,d.parent_id AS linked_parent,p.caption AS master_caption,d.note FROM author_link_child AS d INNER JOIN author_link_master AS p ON d.parent_id=p.id ORDER BY d.id";
    QTimer::singleShot(0,&window,[&] {auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-query-designer");designer->findChild<QLineEdit*>("native-query-name")->setText("Native linked projection query");designer->findChild<QPlainTextEdit*>("native-query-sql")->setPlainText(linkedQuery);designer->findChild<QPushButton*>("native-query-save")->click();});action(window,"+ Abfrage")->trigger();
    QTimer::singleShot(0,&window,[&] {auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");designer->findChild<QLineEdit*>("native-form-name")->setText("Native linked query child");designer->findChild<QComboBox*>("native-form-source")->setCurrentText("Native linked projection query");designer->findChild<QPushButton*>("native-form-save")->click();});action(window,"+ Formular")->trigger();
    QTimer::singleShot(0,&window,[&] {auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");designer->findChild<QLineEdit*>("native-form-name")->setText("Native linked query parent");designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_link_master");
        QTimer::singleShot(0,designer,[&] {auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-form-controls-editor");auto* grid=editor->findChild<QTableWidget*>("native-form-controls-grid");editor->findChild<QPushButton*>("native-form-controls-add")->click();qobject_cast<QComboBox*>(grid->cellWidget(0,0))->setCurrentText("Subform");grid->item(0,1)->setText("LinkedQuery");grid->item(0,6)->setText("12000");grid->item(0,7)->setText("9000");grid->item(0,17)->setText("Native linked query child");grid->item(0,18)->setText("id");grid->item(0,19)->setText("linked_parent");editor->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();});designer->findChild<QPushButton*>("native-form-controls")->click();designer->findChild<QPushButton*>("native-form-save")->click();});action(window,"+ Formular")->trigger();
    open("form","Native linked query parent");auto queryParent=locate("Native linked query parent");assert(queryParent);auto* queryChild=dynamic_cast<AccessFormPreview*>(queryParent->findChild<QWidget*>("access-control-LinkedQuery"));assert(queryChild && queryChild->hasDataSource());
    auto* queryMaster=queryParent->findChild<QComboBox*>("access-record-selector");auto* querySelector=queryChild->findChild<QComboBox*>("access-record-selector");auto* queryNote=queryChild->findChild<QLineEdit*>("access-control-note");auto* queryLabel=queryChild->findChild<QLineEdit*>("access-control-master_caption");assert(queryMaster && querySelector && queryNote && queryLabel && queryNote->isReadOnly() && querySelector->count()==4 && queryNote->text()=="A1 linked edit" && queryLabel->text()=="A");
    queryMaster->setCurrentIndex(2);assert(querySelector->count()==2 && queryNote->text()=="event external" && queryLabel->text()=="B");
    const auto originalLinkedQuery=definition("query","Native linked projection query");auto changedQuery=QJsonDocument::fromJson(originalLinkedQuery).object();changedQuery["sql"]="SELECT d.id,d.parent_id AS linked_parent,d.note FROM author_link_child AS d WHERE d.parent_id=1";
    check.prepare("UPDATE main._la_objects SET definition=? WHERE kind='query' AND name='Native linked projection query'");check.addBindValue(QJsonDocument(changedQuery).toJson(QJsonDocument::Compact));assert(check.exec());check.finish();queryMaster->setCurrentIndex(1);assert(!queryChild->hasDataSource() && queryChild->dataSourceErrorNumber()==3420 && querySelector->count()==1);
    check.prepare("UPDATE main._la_objects SET definition=? WHERE kind='query' AND name='Native linked projection query'");check.addBindValue(originalLinkedQuery);assert(check.exec());check.finish();assert(queryParent->close());dispose();open("form","Native linked query parent");queryParent=locate("Native linked query parent");queryChild=dynamic_cast<AccessFormPreview*>(queryParent->findChild<QWidget*>("access-control-LinkedQuery"));assert(queryChild && queryChild->hasDataSource() && queryChild->findChild<QComboBox*>("access-record-selector")->count()==4 && queryParent->close());dispose();
    assert(window.deleteDatabaseObject(2,"Native linked query parent").value("error").toInt()==0);assert(window.deleteDatabaseObject(2,"Native linked query child").value("error").toInt()==0);assert(window.deleteDatabaseObject(1,"Native linked projection query").value("error").toInt()==0);


    assert(check.exec("SELECT count(*) FROM author_link_child") && check.next() && check.value(0).toInt()==6);check.finish();assert(check.exec("DROP TABLE author_link_child"));assert(check.exec("DROP TABLE author_link_master"));check.finish();
    // Real text-key master/detail links preserve spelling, apostrophes,
    // injection-looking text and empty string as distinct from Null.
    assert(check.exec("CREATE TABLE author_text_master(key TEXT NOT NULL PRIMARY KEY COLLATE BINARY,caption TEXT)"));assert(check.exec("CREATE TABLE author_text_child(id INTEGER PRIMARY KEY,owner TEXT COLLATE BINARY,note TEXT)"));check.finish();
    const QStringList masterKeys{"A' quoted","a' quoted",QStringLiteral(""),"x' OR 1=1 --"};
    for(int i=0;i<masterKeys.size();++i){check.prepare("INSERT INTO author_text_master VALUES(?,?)");check.addBindValue(masterKeys[i]);check.addBindValue(QString::number(i));assert(check.exec());check.finish();check.prepare("INSERT INTO author_text_child(owner,note) VALUES(?,?)");check.addBindValue(masterKeys[i]);check.addBindValue("child "+QString::number(i));assert(check.exec());check.finish();}
    assert(check.exec("INSERT INTO author_text_child(owner,note) VALUES(NULL,'unlinked'),('other','other')"));check.finish();
    assert(check.exec("CREATE TABLE author_text_bad_master(key TEXT NOT NULL PRIMARY KEY COLLATE NOCASE)"));check.finish();int badCollation=0;try{(void)linaccess::checkedNativeLinkedSubform(db,"author_text_bad_master","key","author_text_child","owner");}catch(const VbaRuntimeError& error){badCollation=error.number;}assert(badCollation==3251);assert(check.exec("DROP TABLE author_text_bad_master"));check.finish();
    QTimer::singleShot(0,&window,[&] {auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");designer->findChild<QLineEdit*>("native-form-name")->setText("Native text link child");designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_text_child");designer->findChild<QPushButton*>("native-form-save")->click();});action(window,"+ Formular")->trigger();
    for(bool editable:{false,true}) {
        const QString name=editable?"Native text link edit":"Native text link browse";
        QTimer::singleShot(0,&window,[&,name,editable] {auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");designer->findChild<QLineEdit*>("native-form-name")->setText(name);designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_text_master");
            QTimer::singleShot(0,designer,[&,editable] {auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-form-controls-editor");auto* grid=editor->findChild<QTableWidget*>("native-form-controls-grid");editor->findChild<QPushButton*>("native-form-controls-add")->click();qobject_cast<QComboBox*>(grid->cellWidget(0,0))->setCurrentText("Subform");grid->item(0,1)->setText("TextChild");grid->item(0,6)->setText("12000");grid->item(0,7)->setText("9000");grid->item(0,17)->setText("Native text link child");grid->item(0,18)->setText("key");grid->item(0,19)->setText("owner");qobject_cast<QCheckBox*>(grid->cellWidget(0,20))->setChecked(editable);qobject_cast<QCheckBox*>(grid->cellWidget(0,21))->setChecked(editable);editor->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();});designer->findChild<QPushButton*>("native-form-controls")->click();designer->findChild<QPushButton*>("native-form-save")->click();});action(window,"+ Formular")->trigger();
        open("form",name);auto textParent=locate(name);assert(textParent);auto* textChild=dynamic_cast<AccessFormPreview*>(textParent->findChild<QWidget*>("access-control-TextChild"));assert(textChild && textChild->hasDataSource());auto* textMaster=textParent->findChild<QComboBox*>("access-record-selector");auto* textSelector=textChild->findChild<QComboBox*>("access-record-selector");auto* textNote=textChild->findChild<QLineEdit*>("access-control-note");auto* textOwner=textChild->findChild<QLineEdit*>("access-control-owner");assert(textMaster && textSelector && textNote && textOwner && textNote->isReadOnly()!=editable && textOwner->isReadOnly());
        for(int i=0;i<masterKeys.size();++i){textMaster->setCurrentIndex(i+1);if(editable && textSelector->count()==2)textSelector->setCurrentIndex(1);if(!(textChild->hasDataSource() && textSelector->count()==2 && textNote->text()=="child "+QString::number(i) && textOwner->text()==masterKeys[i])){std::cerr<<"Text link diagnostic: edit="<<editable<<" i="<<i<<" code="<<textChild->dataSourceErrorNumber()<<" count="<<textSelector->count()<<" note="<<textNote->text().toStdString()<<" owner="<<textOwner->text().toStdString()<<"\n";assert(false);}}
        if(editable) {textMaster->setCurrentIndex(3);textSelector->setCurrentIndex(0);assert(textOwner->text().isEmpty() && textOwner->isReadOnly() && makePreviewFormObject(*textChild)->item("owner").kind!=VbaValue::Kind::Null);textNote->setFocus();QTest::keyClicks(textNote,"new empty key");QTest::mouseClick(textChild->findChild<QPushButton*>("access-save-record"),Qt::LeftButton);assert(!textChild->hasUnsavedChanges() && check.exec("SELECT owner IS NULL,owner FROM author_text_child WHERE note='new empty key'") && check.next() && !check.value(0).toBool() && check.value(1).toString().isEmpty());check.finish();}
        textMaster->setCurrentIndex(0);assert(textSelector->count()==1 && textNote->text().isEmpty());assert(textParent->close());dispose();assert(window.deleteDatabaseObject(2,name).value("error").toInt()==0);
    }
    assert(window.deleteDatabaseObject(2,"Native text link child").value("error").toInt()==0);assert(check.exec("DROP TABLE author_text_child"));assert(check.exec("DROP TABLE author_text_master"));check.finish();







    phase("authored: projected and text master keys checked");
    // Composite links match whole persisted tuples, not just the first
    // component, and use the same guarded native edits/additions/deletions.
    assert(check.exec("CREATE TABLE author_composite_master(region INTEGER NOT NULL,code TEXT NOT NULL COLLATE BINARY,caption TEXT,PRIMARY KEY(region,code))"));assert(check.exec("CREATE TABLE author_composite_child(id INTEGER PRIMARY KEY,parent_region INTEGER,parent_code TEXT COLLATE BINARY,note TEXT)"));
    assert(check.exec("INSERT INTO author_composite_master VALUES(1,'X','first'),(1,'x','second'),(2,'X','third'),(2,'x','empty')"));assert(check.exec("INSERT INTO author_composite_child VALUES(1,1,'X','first child'),(2,1,'x','second child'),(3,2,'X','third child'),(4,1,NULL,'partial'),(5,NULL,'X','partial again')"));check.finish();
    const auto rejectsLink=[&](const QString& master,const QString& keys,const QString& childKeys){int code=0;try{(void)linaccess::checkedNativeLinkedSubform(db,master,keys,"author_composite_child",childKeys,true);}catch(const VbaRuntimeError& error){code=error.number;}assert(code==3251);};
    rejectsLink("author_composite_master","region","parent_region");rejectsLink("author_composite_master","region;region","parent_region;parent_code");rejectsLink("author_composite_master","region;code","parent_region;parent_region");rejectsLink("author_composite_master","region;code","parent_code;parent_region");
    assert(check.exec("CREATE TABLE author_nullable_master(region INTEGER,code TEXT NOT NULL,PRIMARY KEY(region,code))"));check.finish();rejectsLink("author_nullable_master","region;code","parent_region;parent_code");assert(check.exec("DROP TABLE author_nullable_master"));check.finish();
    QTimer::singleShot(0,&window,[&] {auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");designer->findChild<QLineEdit*>("native-form-name")->setText("Composite child");designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_composite_child");designer->findChild<QPushButton*>("native-form-save")->click();});action(window,"+ Formular")->trigger();
    for(bool editable:{false,true}) {
        const QString name=editable?"Composite edit":"Composite browse";
        QTimer::singleShot(0,&window,[&,name,editable] {auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");designer->findChild<QLineEdit*>("native-form-name")->setText(name);designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_composite_master");
            QTimer::singleShot(0,designer,[&,editable] {auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-form-controls-editor");auto* grid=editor->findChild<QTableWidget*>("native-form-controls-grid");editor->findChild<QPushButton*>("native-form-controls-add")->click();qobject_cast<QComboBox*>(grid->cellWidget(0,0))->setCurrentText("Subform");grid->item(0,1)->setText("CompositeChild");grid->item(0,6)->setText("12000");grid->item(0,7)->setText("9000");grid->item(0,17)->setText("Composite child");grid->item(0,18)->setText("region; code");grid->item(0,19)->setText("parent_region; parent_code");for(int col:{20,21,22})qobject_cast<QCheckBox*>(grid->cellWidget(0,col))->setChecked(editable);editor->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();});designer->findChild<QPushButton*>("native-form-controls")->click();designer->findChild<QPushButton*>("native-form-save")->click();});action(window,"+ Formular")->trigger();
        open("form",name);auto parent=locate(name);assert(parent);auto* child=dynamic_cast<AccessFormPreview*>(parent->findChild<QWidget*>("access-control-CompositeChild"));assert(child && child->hasDataSource());auto* master=parent->findChild<QComboBox*>("access-record-selector");auto* selector=child->findChild<QComboBox*>("access-record-selector");auto* note=child->findChild<QLineEdit*>("access-control-note");auto* region=child->findChild<QLineEdit*>("access-control-parent_region");auto* code=child->findChild<QLineEdit*>("access-control-parent_code");assert(master && selector && note && region && code && region->isReadOnly() && code->isReadOnly());
        const QStringList expectedNotes{"first child","second child","third child"},expectedCodes{"X","x","X"};
        for(int i=0;i<3;++i){master->setCurrentIndex(i+1);assert(child->hasDataSource() && selector->count()==2);if(editable)selector->setCurrentIndex(1);assert(note->text()==expectedNotes[i] && region->text()==QString::number(i<2?1:2) && code->text()==expectedCodes[i]);}
        master->setCurrentIndex(4);assert(selector->count()==1 && note->text().isEmpty());
        if(editable) {
            assert(region->text()=="2" && code->text()=="x");note->setFocus();QTest::keyClicks(note,"composite added");QTest::mouseClick(child->findChild<QPushButton*>("access-save-record"),Qt::LeftButton);
            assert(!child->hasUnsavedChanges() && check.exec("SELECT parent_region,parent_code FROM author_composite_child WHERE note='composite added'") && check.next() && check.value(0).toInt()==2 && check.value(1).toString()=="x" && !check.next());check.finish();
            master->setCurrentIndex(1);selector->setCurrentIndex(1);assert(note->text()=="first child");assert(check.exec("UPDATE author_composite_child SET parent_code='x' WHERE id=1"));check.finish();note->setFocus();note->selectAll();QTest::keyClicks(note,"stale composite edit");QTest::mouseClick(child->findChild<QPushButton*>("access-save-record"),Qt::LeftButton);assert(child->hasUnsavedChanges() && check.exec("SELECT note FROM author_composite_child WHERE id=1") && check.next() && check.value(0).toString()=="first child");check.finish();
            assert(check.exec("UPDATE author_composite_child SET parent_code='X' WHERE id=1"));check.finish();makePreviewFormObject(*child)->member("Undo",{});master->setCurrentIndex(4);selector->setCurrentIndex(1);assert(note->text()=="composite added");
            auto* remove=child->findChild<QPushButton*>("access-linked-delete-record");assert(remove && remove->isEnabled());QTimer::singleShot(0,child,[&]{auto* dialog=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="access-delete-confirm");dialog->button(QMessageBox::Yes)->click();});QTest::mouseClick(remove,Qt::LeftButton);assert(check.exec("SELECT count(*) FROM author_composite_child") && check.next() && check.value(0).toInt()==5);check.finish();
        }
        master->setCurrentIndex(0);assert(selector->count()==1 && note->text().isEmpty());assert(parent->close());dispose();assert(window.deleteDatabaseObject(2,name).value("error").toInt()==0);
    }
    assert(window.deleteDatabaseObject(2,"Composite child").value("error").toInt()==0);assert(check.exec("DROP TABLE author_composite_child"));assert(check.exec("DROP TABLE author_composite_master"));check.finish();

    phase("authored: composite links checked");
    // Native authoring (not merely import) builds a real Tab/Page hierarchy
    // of bound controls; the saved JSON keeps explicit container names.
    assert(check.exec("CREATE TABLE author_tabs(id INTEGER PRIMARY KEY,title TEXT,score INTEGER)"));assert(check.exec("INSERT INTO author_tabs VALUES(1,'first',10),(2,'second',20)"));check.finish();
    QTimer::singleShot(0,&window,[&] {auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");designer->findChild<QLineEdit*>("native-form-name")->setText("Native tab form");designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_tabs");designer->findChild<QPlainTextEdit*>("native-form-vba")->setPlainText("Sub DetailsTabs_Change()\nMe.Tag = CStr(Me.Controls(\"DetailsTabs\").Value)\nEnd Sub\n");auto* fields=designer->findChild<QListWidget*>("native-form-fields");assert(fields);for(int i=0;i<fields->count();++i)fields->item(i)->setCheckState(Qt::Unchecked);
        QTimer::singleShot(0,designer,[&] {auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-form-controls-editor");auto* grid=editor->findChild<QTableWidget*>("native-form-controls-grid");auto* add=editor->findChild<QPushButton*>("native-form-controls-add");assert(grid && grid->columnCount()==25 && add);
            auto addRow=[&](const QString& type,const QString& name,const QString& caption,const QString& source,const QString& container,int left,int top,int width,int height){add->click();const int row=grid->rowCount()-1;qobject_cast<QComboBox*>(grid->cellWidget(row,0))->setCurrentText(type);grid->item(row,1)->setText(name);grid->item(row,2)->setText(caption);grid->item(row,3)->setText(source);grid->item(row,23)->setText(container);for(int col=4;col<8;++col)grid->item(row,col)->setText(QString::number(QList<int>{left,top,width,height}[col-4]));};
            addRow("Tab","DetailsTabs","","","",240,240,6000,3600);grid->item(0,24)->setText("1");addRow("Page","TitlePage","Title","","DetailsTabs",360,780,5700,2900);addRow("Page","ScorePage","Score","","DetailsTabs",360,780,5700,2900);addRow("TextBox","TitleText","","title","MissingPage",600,1000,2000,300);addRow("TextBox","ScoreText","","score","ScorePage",600,1000,2000,300);
            auto* ok=editor->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok);ok->click();assert(editor->isVisible() && editor->findChild<QLabel*>("native-form-controls-status")->text().contains("Nicht übernommen"));grid->item(3,23)->setText("TitlePage");ok->click();assert(!editor->isVisible());
        });designer->findChild<QPushButton*>("native-form-controls")->click();
        QTimer::singleShot(0,designer,[&]{auto* visual=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(visual && visual->objectName()=="native-form-layout-designer");auto* view=visual->findChild<QGraphicsView*>("native-form-layout-canvas");auto* scope=visual->findChild<QComboBox*>("native-form-layout-scope");assert(view && scope && scope->count()==3);QApplication::processEvents();
            const auto box=[&](const QString& name){for(auto* item:view->scene()->items())if(item->data(0).toString()==name)return dynamic_cast<QGraphicsRectItem*>(item);return static_cast<QGraphicsRectItem*>(nullptr);};
            const auto drag=[&](QPointF from,QPointF to){const auto start=view->mapFromScene(from),end=view->mapFromScene(to);auto* viewport=view->viewport();assert(viewport->rect().contains(start) && viewport->rect().contains(end));QTest::mousePress(viewport,Qt::LeftButton,Qt::NoModifier,start);QMouseEvent move(QEvent::MouseMove,QPointF(end),QPointF(viewport->mapToGlobal(end)),Qt::NoButton,Qt::LeftButton,Qt::NoModifier);QApplication::sendEvent(viewport,&move);QTest::mouseRelease(viewport,Qt::LeftButton,Qt::NoModifier,end);QApplication::processEvents();};
            auto* tabBox=box("DetailsTabs");assert(tabBox && tabBox->pos()==QPointF(240,240));drag(QPointF(1500,600),QPointF(1800,900));assert(tabBox->pos()==QPointF(540,540));scope->setCurrentIndex(1);QApplication::processEvents();auto* titleBox=box("TitleText");assert(titleBox && titleBox->pos()==QPointF(900,1300));drag(QPointF(1500,1420),QPointF(1800,1570));assert(titleBox->pos()==QPointF(1200,1450));const auto corner=titleBox->pos()+titleBox->rect().bottomRight()-QPointF(45,45);drag(corner,corner+QPointF(300,150));assert(titleBox->rect().width()==2300 && titleBox->rect().height()==450);visual->findChild<QDialogButtonBox*>("native-form-layout-buttons")->button(QDialogButtonBox::Ok)->click();assert(!visual->isVisible());
        });designer->findChild<QPushButton*>("native-form-visual-layout")->click();auto* undo=designer->findChild<QPushButton*>("native-designer-undo");auto* redo=designer->findChild<QPushButton*>("native-designer-redo");assert(undo->isEnabled());undo->click();assert(redo->isEnabled());redo->click();designer->findChild<QPushButton*>("native-form-save")->click();});action(window,"+ Formular")->trigger();
    auto nativeTabs=QJsonDocument::fromJson(definition("form","Native tab form")).object();assert(nativeTabs.value("controls").toArray().size()==5 && nativeTabs.value("controls").toArray()[3].toObject().value("container").toString()=="TitlePage");const auto arranged=nativeTabs.value("controls").toArray();assert(arranged[0].toObject().value("left").toInt()==540 && arranged[1].toObject().value("left").toInt()==660 && arranged[3].toObject().value("left").toInt()==1200 && arranged[3].toObject().value("width").toInt()==2300 && arranged[3].toObject().value("height").toInt()==450 && arranged[4].toObject().value("left").toInt()==900);
    for(int reopen=0;reopen<2;++reopen){open("form","Native tab form");auto tabForm=locate("Native tab form");assert(tabForm && tabForm->hasDataSource());auto* tabs=tabForm->findChild<QTabWidget*>("access-control-DetailsTabs");auto* title=tabForm->findChild<QLineEdit*>("access-control-TitleText");auto* score=tabForm->findChild<QLineEdit*>("access-control-ScoreText");auto* record=tabForm->findChild<QComboBox*>("access-record-selector");assert(tabs && title && score && record && tabs->count()==2 && tabs->currentIndex()==0 && tabs->property("la_tab_style").toInt()==1 && !tabs->tabBar()->styleSheet().isEmpty() && title->parentWidget()==tabs->widget(0) && score->parentWidget()==tabs->widget(1) && title->text()==(reopen?"updated title":"first"));
        if(!reopen){title->setFocus();title->selectAll();QTest::keyClicks(title,"updated title");QTest::mouseClick(tabs->tabBar(),Qt::LeftButton,Qt::NoModifier,tabs->tabBar()->tabRect(1).center());assert(tabs->currentIndex()==1 && score->text()=="10" && makePreviewFormObject(*tabForm)->member("Tag",{}).asText()=="1");score->setFocus();score->selectAll();QTest::keyClicks(score,"42");record->setCurrentIndex(2);assert(!tabForm->hasUnsavedChanges() && score->text()=="20");assert(check.exec("SELECT title,score FROM author_tabs WHERE id=1") && check.next() && check.value(0).toString()=="updated title" && check.value(1).toInt()==42);check.finish();}
        else {tabs->setCurrentIndex(1);assert(score->text()=="42");}assert(tabForm->close());dispose();}
    assert(window.deleteDatabaseObject(2,"Native tab form").value("error").toInt()==0);
    // Auto-generated bound fields use the same visual draft. Cancel must
    // discard a real drag; a later accepted move is persisted as field_layout.
    const auto visualDrag=[](QGraphicsView* view,QPointF from,QPointF to){const auto start=view->mapFromScene(from),end=view->mapFromScene(to);auto* viewport=view->viewport();assert(viewport->rect().contains(start) && viewport->rect().contains(end));QTest::mousePress(viewport,Qt::LeftButton,Qt::NoModifier,start);QMouseEvent move(QEvent::MouseMove,QPointF(end),QPointF(viewport->mapToGlobal(end)),Qt::NoButton,Qt::LeftButton,Qt::NoModifier);QApplication::sendEvent(viewport,&move);QTest::mouseRelease(viewport,Qt::LeftButton,Qt::NoModifier,end);QApplication::processEvents();};
    const auto visualBox=[](QGraphicsView* view,const QString& name){for(auto* item:view->scene()->items())if(item->data(0).toString()==name)return dynamic_cast<QGraphicsRectItem*>(item);return static_cast<QGraphicsRectItem*>(nullptr);};
    QTimer::singleShot(0,&window,[&] {auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");designer->findChild<QLineEdit*>("native-form-name")->setText("Visual flat form");designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_tabs");auto* fields=designer->findChild<QListWidget*>("native-form-fields");QListWidgetItem* titleItem=nullptr;for(int i=0;i<fields->count();++i){auto* item=fields->item(i);const bool title=item->data(Qt::UserRole).toString()=="title";item->setCheckState(title?Qt::Checked:Qt::Unchecked);if(title)titleItem=item;}assert(titleItem);const auto original=titleItem->data(Qt::UserRole+1);
        for(bool accept:{false,true}){QTimer::singleShot(0,designer,[&,accept]{auto* visual=qobject_cast<QDialog*>(QApplication::activeModalWidget());auto* view=visual->findChild<QGraphicsView*>("native-form-layout-canvas");QApplication::processEvents();auto* box=visualBox(view,"title");assert(box && box->pos()==QPointF(2160,240));visualDrag(view,QPointF(2505,360),QPointF(2805,660));assert(box->pos()==QPointF(2460,540));auto* buttons=visual->findChild<QDialogButtonBox*>("native-form-layout-buttons");buttons->button(accept?QDialogButtonBox::Ok:QDialogButtonBox::Cancel)->click();});designer->findChild<QPushButton*>("native-form-visual-layout")->click();if(!accept)assert(titleItem->data(Qt::UserRole+1)==original);}
        designer->findChild<QPushButton*>("native-form-save")->click();});action(window,"+ Formular")->trigger();
    const auto flat=QJsonDocument::fromJson(definition("form","Visual flat form")).object().value("field_layout").toObject().value("title").toObject();assert(flat.value("left").toInt()==2460 && flat.value("top").toInt()==540);open("form","Visual flat form");auto flatForm=locate("Visual flat form");assert(flatForm && flatForm->findChild<QLineEdit*>("access-control-title")->text()=="updated title" && flatForm->close());dispose();assert(window.deleteDatabaseObject(2,"Visual flat form").value("error").toInt()==0);
    // Report detail layout has independent persisted coordinates; header
    // width follows the field, detail section grows, actual PDF sees values.
    QTimer::singleShot(0,&window,[&] {auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-report-designer");designer->findChild<QLineEdit*>("native-report-name")->setText("Visual detail report");designer->findChild<QPlainTextEdit*>("native-report-sql")->setPlainText("SELECT title,score FROM author_tabs ORDER BY id");
        QTimer::singleShot(0,designer,[&]{auto* visual=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(visual && visual->objectName()=="native-form-layout-designer");auto* view=visual->findChild<QGraphicsView*>("native-form-layout-canvas");QApplication::processEvents();auto* box=visualBox(view,"score");assert(box && box->pos()==QPointF(4530,30));visualDrag(view,QPointF(5000,135),QPointF(5300,585));assert(box->pos()==QPointF(4830,480));const auto corner=box->pos()+box->rect().bottomRight()-QPointF(45,45);visualDrag(view,corner,corner+QPointF(0,150));assert(box->rect().height()==420);visual->findChild<QDialogButtonBox*>("native-form-layout-buttons")->button(QDialogButtonBox::Ok)->click();assert(!visual->isVisible());});designer->findChild<QPushButton*>("native-report-visual-layout")->click();designer->findChild<QPushButton*>("native-report-save")->click();});action(window,"+ Bericht")->trigger();
    const auto reportDefinition=QJsonDocument::fromJson(definition("report","Visual detail report")).object();const auto scoreGeometry=reportDefinition.value("field_layout").toObject().value("score").toObject();assert(scoreGeometry.value("left").toInt()==4830 && scoreGeometry.value("top").toInt()==480 && scoreGeometry.value("height").toInt()==420);
    const auto visualReport=linaccess::nativeStoredReport("Visual detail report",reportDefinition,db);const auto reportLayout=linaccess::parseAccessFormLayout(QString::fromUtf8(visualReport.layout));assert(reportLayout.width==9300 && reportLayout.sectionHeights.value("Section")==960);bool scoreLocated=false;for(const auto& item:reportLayout.controls)if(item.type=="TextBox" && item.name=="score"){scoreLocated=true;assert(item.left==4830 && item.top-reportLayout.sectionOffsets.value("Section")==480 && item.height==420);}assert(scoreLocated);
    open("report","Visual detail report");auto visualDoc=locate("Visual detail report");assert(visualDoc && visualDoc->hasDataSource());const auto visualPdf=directory.filePath("visual-detail.pdf");assert(visualDoc->exportReportPdf(visualPdf));const auto pdfReader=QStandardPaths::findExecutable("pdftotext");if(!pdfReader.isEmpty()){QProcess extract;extract.start(pdfReader,{"-layout",visualPdf,"-"});assert(extract.waitForFinished(10000) && extract.exitCode()==0);const auto plain=extract.readAllStandardOutput();assert(plain.contains("updated title") && plain.contains("42") && plain.contains("second") && plain.contains("20"));}assert(visualDoc->close());dispose();assert(window.deleteDatabaseObject(3,"Visual detail report").value("error").toInt()==0);
    assert(check.exec("DROP TABLE author_tabs"));check.finish();

    phase("authored: page hierarchy and form/report field geometry checked");
    // Bound field properties are now actual designer controls, not only
    // inherited table metadata. The tests use existing author data unchanged.
    const auto editFields=[&](QDialog* designer,bool form) {
        QTimer::singleShot(0,designer,[form] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-document-field-dialog");
            auto* grid=dialog->findChild<QTableWidget*>("native-document-fields-grid");assert(grid && grid->rowCount()>1);
            const auto rowOf=[&](const QString& name){for(int row=0;row<grid->rowCount();++row)if(grid->item(row,0)->text()==name)return row;return -1;};
            auto* ok=dialog->findChild<QDialogButtonBox*>("native-document-field-buttons")->button(QDialogButtonBox::Ok);
            const int amount=rowOf("amount"),noteRow=rowOf("note");assert(amount>=0 && noteRow>=0);
            grid->item(amount,2)->setText("Visible amount");
            if(form) {
                grid->item(amount,3)->setText("[unsupported format]");
                ok->click();assert(dialog->isVisible() && !dialog->findChild<QLabel*>("native-document-field-status")->text().isEmpty());
                grid->item(noteRow,2)->setText("Private note");
                qobject_cast<QCheckBox*>(grid->cellWidget(noteRow,4))->setChecked(true);
                qobject_cast<QCheckBox*>(grid->cellWidget(noteRow,6))->setChecked(false);
                qobject_cast<QCheckBox*>(grid->cellWidget(noteRow,7))->setChecked(true);
                assert(grid->columnCount()==12);
                auto* amountTip=qobject_cast<QLineEdit*>(grid->cellWidget(amount,10));auto* noteTip=qobject_cast<QLineEdit*>(grid->cellWidget(noteRow,10));
                assert(amountTip&&noteTip&&amountTip->maxLength()==255&&noteTip->maxLength()==255);
                amountTip->setText("Betrag inkl. \"Steuer\"");noteTip->setText("Vertraulicher Hinweis");
            }else {
                assert(grid->columnCount()==7);
                qobject_cast<QCheckBox*>(grid->cellWidget(noteRow,4))->setChecked(true);
                const int id=rowOf("id");assert(id>=0);grid->item(id,2)->setText("HIDDEN_ID_HEADER");
                auto* idMode=qobject_cast<QComboBox*>(grid->cellWidget(id,5));auto* amountMode=qobject_cast<QComboBox*>(grid->cellWidget(amount,5));assert(idMode&&amountMode);
                idMode->setCurrentIndex(idMode->findData(2));amountMode->setCurrentIndex(amountMode->findData(1));
            }
            grid->item(amount,3)->setText("0.00");auto* decimalPlaces=qobject_cast<QComboBox*>(grid->cellWidget(amount,form?9:6));assert(decimalPlaces&&decimalPlaces->isEnabled());decimalPlaces->setCurrentIndex(decimalPlaces->findData(4));ok->click();assert(!dialog->isVisible());
        });
        designer->findChild<QPushButton*>(form?"native-form-field-properties":"native-report-field-properties")->click();
    };
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-form-designer");
        designer->findChild<QLineEdit*>("native-form-name")->setText("Styled field form");designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_detail");
        editFields(designer,true);
        auto* undo=designer->findChild<QPushButton*>("native-designer-undo");auto* redo=designer->findChild<QPushButton*>("native-designer-redo");assert(undo->isEnabled());undo->click();assert(redo->isEnabled());redo->click();
        designer->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    for(int reopen=0;reopen<2;++reopen) {
        open("form","Styled field form");auto styled=locate("Styled field form");auto controls=makePreviewControlsObject(*styled);
        auto formatted=controls->member("Item",{VbaValue::string("amount")}).object;
        auto privateNote=controls->member("Item",{VbaValue::string("note")}).object;
        assert(styled->hasDataSource() && formatted->member("Format",{}).asText()=="0.00" && formatted->member("DecimalPlaces",{}).asNumber()==4 && formatted->scalarValue().currencyUnits==4004);
        auto* noteLine=styled->findChild<QLineEdit*>("access-control-note");
        assert(privateNote->member("Locked",{}).truthy() && !privateNote->member("TabStop",{}).truthy() && privateNote->member("InputMask",{}).asText()=="Password");
        assert(noteLine && noteLine->isReadOnly() && noteLine->echoMode()==QLineEdit::Password && !(noteLine->focusPolicy()&Qt::TabFocus));
        styled->findChild<QComboBox*>("access-record-selector")->setFocus();QApplication::processEvents();
        auto* amountLine=styled->findChild<QLineEdit*>("access-control-amount");
        assert(amountLine->text()==QString::fromStdString(linaccess::formatAccessValue(VbaValue::currency(4004),"0.00",true).asText()));
        assert(formatted->member("ControlTipText",{}).asText()=="Betrag inkl. \"Steuer\""&&amountLine->toolTip()=="Betrag inkl. \"Steuer\"");
        assert(privateNote->member("ControlTipText",{}).asText()=="Vertraulicher Hinweis"&&noteLine->toolTip()=="Vertraulicher Hinweis");
        bool captionSeen=false;for(auto* label:styled->findChildren<QLabel*>())captionSeen|=label->text()=="Visible amount";assert(captionSeen);
        assert(styled->close());dispose();
    }
    const auto styledDefinition=QJsonDocument::fromJson(definition("form","Styled field form")).object();
    assert(styledDefinition.value("field_formats").toObject().value("amount").toString()=="0.00" && styledDefinition.value("field_options").toObject().value("note").toObject().value("locked").toBool());
    assert(styledDefinition.value("field_options").toObject().value("amount").toObject().value("control_tip_text")=="Betrag inkl. \"Steuer\"");
    assert(styledDefinition.value("field_options").toObject().value("note").toObject().value("control_tip_text")=="Vertraulicher Hinweis");
    assert(window.deleteDatabaseObject(2,"Styled field form").value("error").toInt()==0);
    // A real design-mode selection for the already supported regional
    // DateTime mask. Keep the saved formatting separate from input editing.
    {
        const auto oldLocale=QLocale();QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
        assert(check.exec("CREATE TABLE author_date_mask (id INTEGER PRIMARY KEY,moment DATETIME,note TEXT)"));
        assert(check.exec("INSERT INTO author_date_mask VALUES(1,'1901-01-02 12:34:56','note')"));check.finish();
        QTimer::singleShot(0,&window,[&] {
            auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());
            assert(designer&&designer->objectName()=="native-form-designer");
            designer->findChild<QLineEdit*>("native-form-name")->setText("Native date mask design");
            designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_date_mask");
            QTimer::singleShot(0,designer,[&] {
                auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());
                assert(dialog&&dialog->objectName()=="native-document-field-dialog");
                auto* grid=dialog->findChild<QTableWidget*>("native-document-fields-grid");
                assert(grid&&grid->columnCount()==12);
                int moment=-1,note=-1;
                for(int row=0;row<grid->rowCount();++row) {
                    if(grid->item(row,0)->text()=="moment")moment=row;
                    if(grid->item(row,0)->text()=="note")note=row;
                }
                assert(moment>=0&&note>=0);
                auto* momentEnter=qobject_cast<QCheckBox*>(grid->cellWidget(moment,11));auto* noteEnter=qobject_cast<QCheckBox*>(grid->cellWidget(note,11));
                assert(momentEnter&&!momentEnter->isEnabled()&&noteEnter&&noteEnter->isEnabled()&&!noteEnter->isChecked());
                auto* choice=qobject_cast<QComboBox*>(grid->cellWidget(moment,7));
                assert(choice&&choice->objectName()=="native-bound-date-input-mask"&&choice->findData("99/99/00;0")>=0);
                assert(qobject_cast<QCheckBox*>(grid->cellWidget(note,7)));
                choice->setCurrentIndex(choice->findData("99/99/00;0"));
                grid->item(moment,3)->setText("yyyy-mm-dd");
                dialog->findChild<QDialogButtonBox*>("native-document-field-buttons")->button(QDialogButtonBox::Ok)->click();
                assert(!dialog->isVisible());
            });
            designer->findChild<QPushButton*>("native-form-field-properties")->click();
            designer->findChild<QPushButton*>("native-form-save")->click();assert(!designer->isVisible());
        });action(window,"+ Formular")->trigger();
        const auto dateDefinition=QJsonDocument::fromJson(definition("form","Native date mask design")).object();
        assert(dateDefinition.value("field_options").toObject().value("moment").toObject().value("input_mask")=="99/99/00;0");
        assert(dateDefinition.value("field_formats").toObject().value("moment")=="yyyy-mm-dd");
        auto invalid=dateDefinition;auto options=invalid.value("field_options").toObject();
        options.insert("note",QJsonObject{{"input_mask","99/99/00;0"}});invalid.insert("field_options",options);
        int rejected=0;try {(void)linaccess::nativeStoredForm("Wrong date mask",invalid,db);}
        catch(const linaccess::VbaRuntimeError& error){rejected=error.number;}assert(rejected==3251);
        for(int reopen=0;reopen<2;++reopen) {
            open("form","Native date mask design");auto preview=locate("Native date mask design");
            auto root=makePreviewFormObject(*preview);auto control=root->member("Controls",{VbaValue::string("moment")}).object;
            auto* moment=preview->findChild<QLineEdit*>("access-control-moment");
            auto* note=preview->findChild<QLineEdit*>("access-control-note");
            assert(moment&&note&&moment->validator()&&!moment->isReadOnly()&&control->member("InputMask",{}).asText()=="99/99/00;0");
            assert(control->member("Format",{}).asText()=="yyyy-mm-dd");
            note->setFocus();QApplication::processEvents();assert(moment->text()==(reopen?"2024-02-29":"1901-01-02"));
            moment->setFocus();QApplication::processEvents();
            assert(moment->text()==(reopen?"29.02.24":"02.01.01"));
            if(!reopen) {
                assert(linaccess::vbaDateText(control->member("Value",{}).asNumber())=="1901-01-02 12:34:56");
                assert(!preview->hasUnsavedChanges());
                moment->selectAll();QTest::keyClicks(moment,"29.2.24");
                root->assign("Dirty",VbaValue::logical(false));
                assert(!preview->hasUnsavedChanges());
                assert(check.exec("SELECT moment FROM author_date_mask WHERE id=1")&&check.next()&&check.value(0).toString()=="2024-02-29 00:00:00");check.finish();
            }
            assert(preview->close());dispose();
        }
        assert(window.deleteDatabaseObject(2,"Native date mask design").value("error").toInt()==0);
        // Synthetic imported field receipt, separate from the independently
        // hash-checked actual Kassa field in the original corpus test.
        assert(check.exec("CREATE TABLE IF NOT EXISTS _la_table_schema(table_name TEXT PRIMARY KEY,definition TEXT NOT NULL)"));
        const auto sourceMask=[&](bool exists) {
            const QJsonObject presentation=exists?QJsonObject{{"inputmask","99/99/00;0"}}:QJsonObject{};
            const QJsonArray fields{QJsonObject{{"name","moment"},{"source_type","DATE"},{"source_origin","MDBTOOLS_MYSQL"},
                {"source_size",0},{"source_display_properties_proven",true},{"source_input_mask_proven",true},{"source_presentation",presentation}}};
            assert(check.prepare("INSERT OR REPLACE INTO _la_table_schema(table_name,definition) VALUES(?,?)"));
            check.addBindValue("author_date_mask");check.addBindValue(QString::fromUtf8(QJsonDocument(fields).toJson(QJsonDocument::Compact)));
            assert(check.exec());check.finish();
            const auto masks=linaccess::nativeInheritedBoundDateMasks(db,"author_date_mask");
            assert(exists?(masks.size()==1&&masks.value("moment")=="99/99/00;0"):masks.isEmpty());
        };
        sourceMask(true);
        QTimer::singleShot(0,&window,[&]{
            auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-form-designer");
            designer->findChild<QLineEdit*>("native-form-name")->setText("Native inherited date mask");
            designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_date_mask");
            auto* fields=designer->findChild<QListWidget*>("native-form-fields");bool observed=false;
            for(int i=0;i<fields->count();++i)if(fields->item(i)->data(Qt::UserRole).toString()=="moment"){
                observed=fields->item(i)->data(Qt::UserRole+4).toJsonObject().value("input_mask")=="99/99/00;0";
            }
            assert(observed);designer->findChild<QPushButton*>("native-form-save")->click();
        });action(window,"+ Formular")->trigger();
        const auto savedMask=[&]{
            return QJsonDocument::fromJson(definition("form","Native inherited date mask")).object()
                .value("field_options").toObject().value("moment").toObject().value("input_mask").toString();
        };
        assert(savedMask()=="99/99/00;0");
        const auto reopenDesigner=[&](const QString& expected,bool clear) {
            auto* entry=find("form","Native inherited date mask");explorer->scrollToItem(entry);const auto position=explorer->visualItemRect(entry).center();
            QTimer::singleShot(0,&window,[&]{
                auto* menu=qobject_cast<QMenu*>(QApplication::activePopupWidget());assert(menu&&menu->objectName()=="native-explorer-context");
                auto* design=menu->findChild<QAction*>("navigator-design");assert(design);
                QTimer::singleShot(0,&window,[&]{
                    auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-form-designer");
                    QTimer::singleShot(0,editor,[&]{
                        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-document-field-dialog");
                        auto* grid=dialog->findChild<QTableWidget*>("native-document-fields-grid");int row=-1;
                        for(int i=0;i<grid->rowCount();++i)if(grid->item(i,0)->text()=="moment")row=i;
                        assert(row>=0);auto* mask=qobject_cast<QComboBox*>(grid->cellWidget(row,7));assert(mask&&mask->currentData().toString()==expected);
                        if(clear)mask->setCurrentIndex(mask->findData(QString{}));
                        dialog->findChild<QDialogButtonBox*>("native-document-field-buttons")->button(QDialogButtonBox::Ok)->click();
                    });editor->findChild<QPushButton*>("native-form-field-properties")->click();
                    editor->findChild<QPushButton*>("native-form-save")->click();
                });menu->setActiveAction(design);QTest::keyClick(menu,Qt::Key_Return);
            });
            assert(QMetaObject::invokeMethod(explorer,"customContextMenuRequested",Qt::DirectConnection,Q_ARG(QPoint,position)));
        };
        sourceMask(false);reopenDesigner("99/99/00;0",true);assert(savedMask().isEmpty());
        sourceMask(true);reopenDesigner("",false);assert(savedMask().isEmpty());
        assert(window.deleteDatabaseObject(2,"Native inherited date mask").value("error").toInt()==0);
        assert(check.exec("DELETE FROM _la_table_schema WHERE table_name='author_date_mask'"));check.finish();
        // Manual TextBox authoring must use the actual bound source type,
        // not an assumed date because the user's mask looks date-like.
        QTimer::singleShot(0,&window,[&]{
            auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-form-designer");
            designer->findChild<QLineEdit*>("native-form-name")->setText("Native extra date mask");
            designer->findChild<QComboBox*>("native-form-source")->setCurrentText("author_date_mask");
            auto* fields=designer->findChild<QListWidget*>("native-form-fields");
            for(int i=0;i<fields->count();++i)if(fields->item(i)->data(Qt::UserRole).toString()=="moment")fields->item(i)->setCheckState(Qt::Unchecked);
            QTimer::singleShot(0,designer,[&]{
                auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-form-controls-editor");
                auto* grid=editor->findChild<QTableWidget*>("native-form-controls-grid");editor->findChild<QPushButton*>("native-form-controls-add")->click();
                qobject_cast<QComboBox*>(grid->cellWidget(0,0))->setCurrentText("TextBox");
                grid->item(0,1)->setText("ExtraMoment");grid->item(0,2)->setText("");grid->item(0,3)->setText("note");
                grid->item(0,4)->setText("2160");grid->item(0,5)->setText("2100");
                grid->item(0,15)->setText("yyyy-mm-dd");grid->item(0,16)->setText("99/99/00;0");
                grid->setCurrentCell(0,1);editor->findChild<QCheckBox*>("native-form-control-auto-tab")->setChecked(true);
                auto* ok=editor->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok);
                ok->click();assert(editor->isVisible()&&!editor->findChild<QLabel*>("native-form-controls-status")->text().isEmpty());
                grid->item(0,3)->setText("moment");ok->click();assert(!editor->isVisible());
            });designer->findChild<QPushButton*>("native-form-controls")->click();
            designer->findChild<QPushButton*>("native-form-save")->click();assert(!designer->isVisible());
        });action(window,"+ Formular")->trigger();
        const auto extraDefinition=QJsonDocument::fromJson(definition("form","Native extra date mask")).object();
        const auto controls=extraDefinition.value("controls").toArray();
        assert(controls.size()==1&&controls[0].toObject().value("control_source")=="moment"&&controls[0].toObject().value("input_mask")=="99/99/00;0"&&controls[0].toObject().value("auto_tab").toBool());
        auto invalidExtra=extraDefinition;auto changed=controls[0].toObject();changed.remove("control_source");
        invalidExtra.insert("controls",QJsonArray{changed});int refusedExtra=0;
        try{(void)linaccess::nativeStoredForm("Wrong extra mask",invalidExtra,db);}
        catch(const linaccess::VbaRuntimeError& error){refusedExtra=error.number;}assert(refusedExtra==3251);
        for(int reopen=0;reopen<2;++reopen) {
            open("form","Native extra date mask");auto preview=locate("Native extra date mask");
            auto root=makePreviewFormObject(*preview);auto control=root->member("Controls",{VbaValue::string("ExtraMoment")}).object;
            auto* moment=preview->findChild<QLineEdit*>("access-control-ExtraMoment");auto* note=preview->findChild<QLineEdit*>("access-control-note");
            assert(moment&&note&&moment->validator()&&!moment->isReadOnly()&&control->member("InputMask",{}).asText()=="99/99/00;0"&&control->member("AutoTab",{}).truthy());
            note->setFocus();QApplication::processEvents();assert(moment->text()==(reopen?"2024-03-01":"2024-02-29"));
            moment->setFocus();QApplication::processEvents();assert(moment->text()==(reopen?"01.03.24":"29.02.24"));
            if(!reopen) {
                moment->selectAll();QTest::keyClicks(moment,"1.3.24");root->assign("Dirty",VbaValue::logical(false));
                assert(check.exec("SELECT moment FROM author_date_mask WHERE id=1")&&check.next()&&check.value(0).toString()=="2024-03-01 00:00:00");check.finish();
            }
            assert(preview->close());dispose();
        }
        assert(window.deleteDatabaseObject(2,"Native extra date mask").value("error").toInt()==0);
        assert(check.exec("DROP TABLE author_date_mask"));check.finish();QLocale::setDefault(oldLocale);
    }
    phase("authored: regional bound DateTime mask");
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer && designer->objectName()=="native-report-designer");
        designer->findChild<QLineEdit*>("native-report-name")->setText("Styled field report");
        designer->findChild<QPlainTextEdit*>("native-report-sql")->setPlainText("SELECT id,amount,note FROM author_detail ORDER BY id");
        editFields(designer,false);designer->findChild<QPushButton*>("native-report-save")->click();
    });action(window,"+ Bericht")->trigger();
    open("report","Styled field report");auto styledReport=locate("Styled field report");assert(styledReport->hasDataSource());
    auto reportAmount=makePreviewControlsObject(*styledReport)->member("Item",{VbaValue::string("amount")}).object;
    assert(reportAmount->member("Format",{}).asText()=="0.00" && reportAmount->member("DecimalPlaces",{}).asNumber()==4 && reportAmount->scalarValue().currencyUnits==4004);auto reportNote=makePreviewControlsObject(*styledReport)->member("Item",{VbaValue::string("note")}).object;assert(reportNote->member("HideDuplicates",{}).truthy());const auto hidePdf=directory.filePath("styled-hidedup.pdf");assert(styledReport->exportReportPdf(hidePdf));
    assert(reportAmount->member("DisplayWhen",{}).asNumber()==1 && makePreviewControlsObject(*styledReport)->member("Item",{VbaValue::string("id")}).object->member("DisplayWhen",{}).asNumber()==2);
    const auto styledReportDefinition=QJsonDocument::fromJson(definition("report","Styled field report")).object();
    assert(styledReportDefinition.value("field_display_when").toObject().value("id").toInt()==2&&styledReportDefinition.value("field_display_when").toObject().value("amount").toInt()==1);
    if(!reader.isEmpty()){QProcess read;read.start(reader,{"-layout",hidePdf,"-"});assert(read.waitForFinished(10000)&&read.exitCode()==0);const auto text=QString::fromUtf8(read.readAllStandardOutput());assert(!text.contains("HIDDEN_ID_HEADER")&&text.contains("Visible amount"));}
    assert(styledReport->findChild<QLineEdit*>("access-control-amount")->text()==QString::fromStdString(linaccess::formatAccessValue(VbaValue::currency(4004),"0.00",true).asText()));
    bool reportCaption=false;for(auto* label:styledReport->findChildren<QLabel*>())reportCaption|=label->text()=="Visible amount";assert(reportCaption);
    assert(styledReport->close());dispose();
    open("report","Styled field report");styledReport=locate("Styled field report");assert(styledReport&&styledReport->hasDataSource());
    assert(makePreviewControlsObject(*styledReport)->member("Item",{VbaValue::string("id")}).object->member("DisplayWhen",{}).asNumber()==2);
    assert(styledReport->close());dispose();
    assert(window.deleteDatabaseObject(3,"Styled field report").value("error").toInt()==0);
    phase("authored: bound field properties checked");
    // Generated group-header labels and details must all honour the field
    // mode across actual designer save/reopen, not only the column caption.
    assert(check.exec("CREATE TABLE author_print_groups(group_marker TEXT,row_marker TEXT,qty INTEGER)"));
    assert(check.exec("INSERT INTO author_print_groups VALUES('HIDDEN_GROUP_A','GROUP_ROW1',1),('HIDDEN_GROUP_A','GROUP_ROW2',2),('HIDDEN_GROUP_B','GROUP_ROW3',3),('HIDDEN_GROUP_B','GROUP_ROW4',4)"));check.finish();
    const auto editPrintGroupMode=[&](QDialog* designer,int mode,bool existing) {
        QTimer::singleShot(0,designer,[mode,existing] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-document-field-dialog");
            auto* grid=dialog->findChild<QTableWidget*>("native-document-fields-grid");int row=-1;for(int i=0;i<grid->rowCount();++i)if(grid->item(i,0)->text()=="group_marker")row=i;assert(row>=0);
            auto* display=qobject_cast<QComboBox*>(grid->cellWidget(row,5));assert(display);
            assert(display->currentData().toInt()==(existing?2:0));if(existing)assert(grid->item(row,2)->text()=="HIDDEN_GROUP_CAPTION");
            grid->item(row,2)->setText("HIDDEN_GROUP_CAPTION");display->setCurrentIndex(display->findData(mode));
            dialog->findChild<QDialogButtonBox*>("native-document-field-buttons")->button(QDialogButtonBox::Ok)->click();
        });designer->findChild<QPushButton*>("native-report-field-properties")->click();
    };
    QTimer::singleShot(0,&window,[&] {
        auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-report-designer");
        designer->findChild<QLineEdit*>("native-report-name")->setText("Grouped print visibility");
        designer->findChild<QPlainTextEdit*>("native-report-sql")->setPlainText("SELECT group_marker,row_marker,qty FROM author_print_groups ORDER BY qty");
        editPrintGroupMode(designer,2,false);
        QTimer::singleShot(0,designer,[] {
            auto* groups=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(groups&&groups->objectName()=="native-report-group-designer");
            groups->findChild<QPushButton*>("native-report-group-add")->click();auto* grid=groups->findChild<QTableWidget*>("native-report-groups-list");
            qobject_cast<QComboBox*>(grid->cellWidget(0,0))->setCurrentText("group_marker");
            qobject_cast<QLineEdit*>(grid->cellWidget(0,3))->setText("=\"SUM_\" & CStr(Sum([qty]))");
            groups->findChild<QDialogButtonBox*>("native-report-group-buttons")->button(QDialogButtonBox::Ok)->click();
        });designer->findChild<QPushButton*>("native-report-group-design")->click();
        designer->findChild<QPushButton*>("native-report-save")->click();
    });action(window,"+ Bericht")->trigger();
    for(int mode:{2,0}) {
        if(!mode){
            find("report","Grouped print visibility");auto* editAction=window.findChild<QAction*>("native-report-edit");assert(editAction);
            assert(QMetaObject::invokeMethod(viewMenu,"aboutToShow",Qt::DirectConnection)&&editAction->isEnabled());
            QTimer::singleShot(0,&window,[&] {auto* designer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(designer&&designer->objectName()=="native-report-designer");editPrintGroupMode(designer,0,true);designer->findChild<QPushButton*>("native-report-save")->click();});editAction->trigger();
        }
        const auto stored=QJsonDocument::fromJson(definition("report","Grouped print visibility")).object();assert(stored.value("field_display_when").toObject().value("group_marker").toInt()==mode);
        open("report","Grouped print visibility");auto report=locate("Grouped print visibility");assert(report&&report->hasDataSource());
        const auto controls=makePreviewControlsObject(*report);assert(controls->member("Item",{VbaValue::string("group_marker")}).object->member("DisplayWhen",{}).asNumber()==mode);
        assert(controls->member("Item",{VbaValue::string("native_group_header_0")}).object->member("DisplayWhen",{}).asNumber()==mode);
        const auto output=directory.filePath("authored-group-mode-"+QString::number(mode)+".pdf");assert(report->exportReportPdf(output));
        if(!reader.isEmpty()) {
            QProcess read;read.start(reader,{"-layout",output,"-"});assert(read.waitForFinished(10000)&&read.exitCode()==0);const auto text=QString::fromUtf8(read.readAllStandardOutput());
            for(const auto* neutral:{"GROUP_ROW1","GROUP_ROW2","GROUP_ROW3","GROUP_ROW4","SUM_3","SUM_7"})assert(text.count(neutral)==1);
            assert(text.count("HIDDEN_GROUP_A")==(!mode?3:0)&&text.count("HIDDEN_GROUP_B")==(!mode?3:0));
            assert(text.contains("HIDDEN_GROUP_CAPTION")==!mode);
        }
        assert(report->close());dispose();
    }
    assert(window.deleteDatabaseObject(3,"Grouped print visibility").value("error").toInt()==0);
    assert(check.exec("DROP TABLE author_print_groups"));check.finish();
    phase("authored: group header and detail output checked");
    // Rename a configured startup form and preserve that exact setting in the
    // same mutation. A running form cannot be renamed or deleted.
    linaccess::saveNativeStartupForm(db,{},"Entry copy");
    const auto startupIdentity=linaccess::readNativeStartupForm(db).identity;assert(!startupIdentity.isEmpty());
    commands->member("Rename",{VbaValue::string("Entry renamed"),VbaValue::integer(2),VbaValue::string("Entry copy")});
    assert(definition("form","Entry copy").isEmpty() && definition("form","Entry renamed")==formDef && linaccess::readNativeStartupForm(db).form=="Entry renamed" && linaccess::readNativeStartupForm(db).identity==startupIdentity);
    open("form","Entry renamed");auto live=locate("Entry renamed");
    assert(window.renameDatabaseObject("Blocked",2,"Entry renamed").value("error").toInt()==3251);
    assert(window.deleteDatabaseObject(2,"Entry renamed").value("error").toInt()==3251);
    assert(live->close());dispose();
    find("form","Entry renamed");auto* deleteAction=window.findChild<QAction*>("native-document-delete");assert(deleteAction && deleteAction->isEnabled());
    QTimer::singleShot(0,&window,[&] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box && box->objectName()=="native-document-delete-confirm");box->button(QMessageBox::No)->click();});
    deleteAction->trigger();assert(definition("form","Entry renamed")==formDef && linaccess::readNativeStartupForm(db).form=="Entry renamed");
    QTimer::singleShot(0,&window,[&] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box && box->objectName()=="native-document-delete-confirm");box->button(QMessageBox::Yes)->click();});
    deleteAction->trigger();assert(definition("form","Entry renamed").isEmpty() && linaccess::readNativeStartupForm(db).form.isEmpty());
    find("report","Report copy");auto* renameAction=window.findChild<QAction*>("native-document-rename");assert(renameAction && renameAction->isEnabled());
    QTimer::singleShot(0,&window,[&] {auto* input=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(input && input->objectName()=="native-document-rename-dialog");input->setTextValue("Report renamed");input->accept();});
    renameAction->trigger();assert(definition("report","Report copy").isEmpty() && definition("report","Report renamed")==reportDef);
    open("report","Report renamed");auto copiedReport=locate("Report renamed");
    assert(makePreviewControlsObject(*copiedReport)->member("Item",{VbaValue::string("native_report_summary")}).object->member("Value",{}).asText()=="TOTAL:0.9009:4");
    assert(copiedReport->close());dispose();commands->member("DeleteObject",{VbaValue::integer(3),VbaValue::string("Report renamed")});
    commands->member("DeleteObject",{VbaValue::integer(3),VbaValue::string("Macro report copy")});
    commands->member("DeleteObject",{VbaValue::integer(1),VbaValue::string("Query copy")});
    assert(definition("report","Report renamed").isEmpty() && definition("report","Macro report copy").isEmpty() && definition("query","Query copy").isEmpty());
    assert(!linaccess::datasheet_page_store::read(db,"query","Query copy").present && linaccess::datasheet_page_store::read(db,"query","Author amounts").raw==queryPageRaw);
    check.prepare("DELETE FROM main._la_access_artifacts WHERE id=?");check.addBindValue(archived);assert(check.exec());check.finish();
    assert(definition("form","Author entry")==formDef && definition("report","Author report")==reportDef && definition("query","Author amounts")==queryDef);
    assert(check.exec("SELECT COUNT(*) FROM author_detail") && check.next() && check.value(0).toInt()==4);check.finish();
    phase("authored: startup form rename checked");
    // Table copy is a physical data+schema operation, not SELECT INTO.
    // Refuse related/custom-trigger sources rather than silently dropping
    // behaviour; successfully clone an owned standalone native table.
    code=0;try {invokeCopy(VbaValue::missing(),"related_copy",0,"author_detail");}catch(const VbaRuntimeError& error) {code=error.number;}
    assert(code==3251 && !db.tables().contains("related_copy"));
    table("author_copy_source",{{"amount","CURRENCY"},{"label","TEXT"},{"moment","DATE"},{"payload","BLOB"}});
    auto database=linaccess::makeDaoDatabase(db);
    auto tableDef=database->member("TableDefs",{VbaValue::string("author_copy_source")}).object;
    auto unique=tableDef->member("CreateIndex",{VbaValue::string("LabelDesc")}).object;
    unique->assign("Unique",VbaValue::logical(true));auto field=unique->member("CreateField",{VbaValue::string("label")}).object;field->assign("Attributes",VbaValue::integer(1));
    unique->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});tableDef->member("Indexes",{}).object->member("Append",{VbaValue::reference(unique)});
    linaccess::updateNativeFieldProperties(db,"author_copy_source","label",{{"Caption",VbaValue::string("Label caption")}});
    linaccess::configureNewAccessCounterStep(db,"author_copy_source","id",10,2,true);
    assert(check.exec("INSERT INTO author_copy_source(amount,label,moment,payload) VALUES(1.2345,'alpha','2026-01-02 03:04:05',X'00FF10')"));
    assert(check.exec("INSERT INTO author_copy_source(amount,label,moment,payload) VALUES(NULL,'beta',NULL,X'')"));
    assert(check.exec("INSERT INTO author_copy_source(label) VALUES('deleted highest')"));
    assert(check.exec("DELETE FROM author_copy_source WHERE id=14") && check.numRowsAffected()==1);
    auto tablePage=linaccess::datasheet_page_store::defaults();tablePage.setOrientation(QPageLayout::Landscape);
    linaccess::datasheet_page_store::save(db,"table","author_copy_source",linaccess::datasheet_page_store::read(db,"table","author_copy_source"),tablePage);
    assert(check.exec("CREATE TRIGGER custom_copy_guard AFTER INSERT ON author_copy_source BEGIN SELECT 1; END"));
    code=0;try {invokeCopy(VbaValue::missing(),"trigger_copy",0,"author_copy_source");}catch(const VbaRuntimeError& error) {code=error.number;}
    assert(code==3251 && !db.tables().contains("trigger_copy") && check.exec("DROP TRIGGER custom_copy_guard"));
    assert(check.exec("INSERT INTO main._la_counter32_steps VALUES('orphan_copy','id',3)"));
    code=0;try {invokeCopy(VbaValue::missing(),"orphan_copy",0,"author_copy_source");}catch(const VbaRuntimeError& error) {code=error.number;}
    assert(code==3251 && !db.tables().contains("orphan_copy") && check.exec("DELETE FROM main._la_counter32_steps WHERE table_name='orphan_copy'"));
    find("table","author_copy_source");assert(copyAction->isEnabled());
    QTimer::singleShot(0,&window,[&] {auto* input=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(input && input->objectName()=="native-document-copy-dialog");input->setTextValue("author_copy_target");input->accept();});
    QTimer tableCopyError;tableCopyError.setInterval(1);QObject::connect(&tableCopyError,&QTimer::timeout,&window,[]{if(auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget())) {std::cerr<<"Native synthetic table copy: "<<box->text().toStdString()<<'\n';box->accept();}});
    tableCopyError.start();copyAction->trigger();tableCopyError.stop();assert(db.tables().contains("author_copy_target"));
    const auto tableRows=[&](const QString& name) {QSqlQuery q(db);assert(q.exec("SELECT rowid,id,amount,label,moment,payload FROM "+name+" ORDER BY id"));QList<QVariantList> rows;while(q.next()) {QVariantList row;for(int i=0;i<6;++i) row.append(q.value(i));rows.append(row);}return rows;};
    const auto copied=tableRows("author_copy_target"),sourceRows=tableRows("author_copy_source");assert(copied==sourceRows && copied.size()==2);
    assert(copied[0][1].toInt()==10 && copied[1][1].toInt()==12 && qtFieldValue(copied[0][2],"CURRENCY_REAL").currencyUnits==12345 && copied[1][2].isNull() && copied[0][5].toByteArray()==QByteArray::fromHex("00ff10") && copied[1][5].toByteArray().isEmpty());
    assert(check.exec("SELECT typeof(payload),length(payload) FROM author_copy_target WHERE id=12") && check.next() && check.value(0).toString()=="blob" && check.value(1).toInt()==0);check.finish();
    assert(linaccess::nativeTableFieldDisplayProperties(db,"author_copy_target").value("label").caption==QString("Label caption"));
    assert(linaccess::datasheet_page_store::read(db,"table","author_copy_target").raw==linaccess::datasheet_page_store::read(db,"table","author_copy_source").raw);
    auto clonedDef=database->member("TableDefs",{VbaValue::string("author_copy_target")}).object;
    auto clonedIndex=clonedDef->member("Indexes",{VbaValue::string("LabelDesc")}).object;
    assert(clonedIndex->member("Unique",{}).truthy() && clonedIndex->member("Fields",{VbaValue::string("label")}).object->member("Attributes",{}).asNumber()==1);
    // Compare the exact allocator frontier, then allocate on each table
    // independently: the previously deleted 14 must not be reused.
    for(const auto* name:{"author_copy_source","author_copy_target"}) assert(linaccess::currentAccessCounterReservation(db,{QString(name),"id",0,false,true}).value==14);
    assert(check.exec("INSERT INTO author_copy_target(label) VALUES('copy next')"));
    assert(linaccess::currentAccessCounterReservation(db,{"author_copy_source","id",0,false,true}).value==14);
    assert(tableRows("author_copy_target").back()[1].toInt()==16 && tableRows("author_copy_source")==sourceRows);
    assert(check.exec("INSERT INTO author_copy_source(label) VALUES('source next')") && tableRows("author_copy_source").back()[1].toInt()==16);
    assert(!check.exec("UPDATE author_copy_target SET id=17 WHERE id=16"));check.finish();
    assert(window.deleteDatabaseObject(0,"author_copy_target").value("error").toInt()==0 && window.deleteDatabaseObject(0,"author_copy_source").value("error").toInt()==0);
    assert(!db.tables().contains("author_copy_target") && !db.tables().contains("author_copy_source"));
    phase("authored: native table copy and allocator checked");
    // The usual Copy action also supports an independently proven imported
    // standalone table. Keep its exact physical Currency representation and
    // source field declarations, rather than relabelling it as DAO_NATIVE.
    const QString importedTable="imported_copy_source",importedTarget="imported_copy_target";
    assert(check.exec(R"SQL(CREATE TABLE "imported_copy_source" ("id" INTEGER NOT NULL,"label" TEXT CHECK (linaccess_jet_nonempty_text("label")) CHECK (linaccess_jet_text_capacity("label",12)),"amount" CURRENCY_TICKS DEFAULT 12500 CHECK (typeof("amount") IN ('integer','null')),PRIMARY KEY ("id" ASC)))SQL"));
    const auto sourceField=[](const QString& name,const QString& type,const QString& storage,const QString& origin,int size,bool required,int primary,const QString& defaultSql={}) {
        return QJsonObject{{"name",name},{"source_type",type},{"sqlite_type",storage},{"source_origin",origin},{"source_size",size},
            {"source_precision",0},{"source_scale",0},{"required",required},{"primary_key_order",primary},{"auto_number",false},{"auto_number_native",false},
            {"has_default",!defaultSql.isEmpty()},{"source_default",defaultSql},{"default_sql",defaultSql},{"default_native",!defaultSql.isEmpty()}};
    };
    auto labelField=sourceField("label","VARCHAR","TEXT","MDBTOOLS_MYSQL",12,false,0);
    labelField.insert("source_display_properties_proven",true);labelField.insert("source_allow_zero_length",false);
    const QJsonArray importFields{sourceField("id","INT","INTEGER","MDBTOOLS_ACCESS",0,true,1),labelField,
        sourceField("amount","CURRENCY","CURRENCY_TICKS","MDBTOOLS_ACCESS",0,false,0,"1.25")};
    const QJsonObject importIndex{{"version",1},{"source_table",importedTable},{"columns",QJsonArray{"id","label","amount"}},
        {"indexes",QJsonArray{QJsonObject{{"name","PrimaryKey"},{"kind",1},{"flags",1},{"fields",QJsonArray{QJsonObject{{"name","id"},{"descending",false}}}}}}}};
    for(const auto& item:QList<QPair<QString,QByteArray>>{{"_la_table_schema",QJsonDocument(importFields).toJson(QJsonDocument::Compact)},
                {"_la_access_indexes",QJsonDocument(importIndex).toJson(QJsonDocument::Compact)}}) {
        assert(check.prepare("INSERT INTO main."+item.first+"(table_name,definition) VALUES(?,?)"));
        check.addBindValue(importedTable);check.addBindValue(QString::fromUtf8(item.second));assert(check.exec());check.finish();
    }
    assert(check.exec("INSERT INTO imported_copy_source(id,label,amount) VALUES(1,'sample',12345),(2,'other',NULL)"));
    action(window,"Aktualisieren")->trigger();find("table",importedTable);assert(copyAction->isEnabled());
    QTimer::singleShot(0,&window,[&] {auto* input=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(input&&input->objectName()=="native-document-copy-dialog");input->setTextValue(importedTarget);input->accept();});
    tableCopyError.start();copyAction->trigger();tableCopyError.stop();assert(db.tables().contains(importedTarget));
    assert(check.exec("SELECT id,label,amount FROM imported_copy_target ORDER BY id")&&check.next()&&check.value(0).toInt()==1&&check.value(1).toString()=="sample"&&check.value(2).toLongLong()==12345
        &&check.next()&&check.value(0).toInt()==2&&check.value(2).isNull()&&!check.next());check.finish();
    auto importedDef=database->member("TableDefs",{VbaValue::string(importedTarget.toStdString())}).object;
    assert(importedDef->member("Fields",{VbaValue::string("amount")}).object->member("Type",{}).asNumber()==5);
    assert(importedDef->member("Fields",{VbaValue::string("label")}).object->member("Size",{}).asNumber()==12);
    auto copiedImportRows=database->member("OpenRecordset",{VbaValue::string(importedTarget.toStdString()),VbaValue::integer(2)}).object;
    copiedImportRows->member("Edit",{});copiedImportRows->assignItem("amount",VbaValue::currency(12346));copiedImportRows->member("Update",{});copiedImportRows->member("Close",{});
    assert(check.exec("SELECT amount FROM imported_copy_source WHERE id=1")&&check.next()&&check.value(0).toLongLong()==12345);check.finish();
    assert(check.exec("SELECT amount FROM imported_copy_target WHERE id=1")&&check.next()&&check.value(0).toLongLong()==12346);check.finish();
    phase("authored: imported table copy checked");
    // An unmodelled physical trigger must never disappear silently in a copy.
    assert(check.exec("CREATE TRIGGER imported_copy_guard AFTER INSERT ON imported_copy_source BEGIN SELECT 1; END"));
    assert(window.copyDatabaseObject("imported_trigger_copy",0,importedTable).value("error").toInt()==3251&&!db.tables().contains("imported_trigger_copy"));
    assert(check.exec("DROP TRIGGER imported_copy_guard"));
    copiedImportRows.reset();importedDef.reset();
    assert(window.renameDatabaseObject(importedTable,0,importedTarget).value("error").toInt()==3010);
    const QString renamedImported="imported_copy_renamed";
    find("table",importedTarget);auto* renameImported=window.findChild<QAction*>("native-table-rename");assert(renameImported);
    QMetaObject::invokeMethod(renameImported->parent(),"aboutToShow",Qt::DirectConnection);assert(renameImported->isEnabled());
    QTimer::singleShot(0,&window,[&] {auto* input=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(input&&input->objectName()=="native-table-rename");input->setTextValue(renamedImported);input->accept();});
    tableCopyError.start();renameImported->trigger();tableCopyError.stop();
    assert(!db.tables().contains(importedTarget)&&db.tables().contains(renamedImported));
    assert(check.exec("SELECT amount FROM imported_copy_renamed WHERE id=1")&&check.next()&&check.value(0).toLongLong()==12346);check.finish();
    find("table",renamedImported);auto* fieldsImported=window.findChild<QAction*>("native-table-fields-edit");assert(fieldsImported);
    QMetaObject::invokeMethod(fieldsImported->parent(),"aboutToShow",Qt::DirectConnection);assert(fieldsImported->isEnabled());
    QTimer::singleShot(0,&window,[] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-field-designer");
        auto* list=dialog->findChild<QTableWidget*>("native-field-list");assert(list);int selected=-1;
        for(int row=0;row<list->rowCount();++row)if(list->item(row,0)->text()=="label")selected=row;
        assert(selected>=0);list->setCurrentCell(selected,0);dialog->findChild<QTabWidget*>("native-field-editor-tabs")->setCurrentIndex(1);
        auto* rename=dialog->findChild<QPushButton*>("native-field-rename");assert(rename&&rename->isEnabled());
        dialog->findChild<QLineEdit*>("native-field-rename-name")->setText("label_changed");rename->click();
        bool found=false;for(int row=0;row<list->rowCount();++row)found|=list->item(row,0)->text()=="label_changed";assert(found);dialog->accept();
    });
    fieldsImported->trigger();
    assert(check.exec("SELECT label_changed,amount FROM imported_copy_renamed WHERE id=1")&&check.next()&&check.value(0).toString()=="sample"&&check.value(1).toLongLong()==12346);check.finish();
    auto renamedImportDef=database->member("TableDefs",{VbaValue::string(renamedImported.toStdString())}).object;
    assert(renamedImportDef->member("Fields",{VbaValue::string("label_changed")}).object->member("Size",{}).asNumber()==12);
    renamedImportDef.reset();
    find("table",renamedImported);auto* removeImported=window.findChild<QAction*>("native-object-delete");assert(removeImported);
    QMetaObject::invokeMethod(removeImported->parent(),"aboutToShow",Qt::DirectConnection);assert(removeImported->isEnabled());
    QTimer::singleShot(0,&window,[] {auto* confirm=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(confirm&&confirm->objectName()=="native-object-delete-confirm");confirm->done(QMessageBox::No);});
    removeImported->trigger();assert(db.tables().contains(renamedImported));
    QTimer::singleShot(0,&window,[] {auto* confirm=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(confirm&&confirm->objectName()=="native-object-delete-confirm");confirm->done(QMessageBox::Yes);});
    tableCopyError.start();removeImported->trigger();tableCopyError.stop();
    assert(!db.tables().contains(renamedImported)&&db.tables().contains(importedTable));
    assert(check.exec("SELECT amount FROM imported_copy_source WHERE id=1")&&check.next()&&check.value(0).toLongLong()==12345);check.finish();
    assert(window.deleteDatabaseObject(0,importedTable).value("error").toInt()==0&&!db.tables().contains(importedTable));
    action(window,"Alle schließen")->trigger();dispose();
    openProject(window,oldProject);
    const auto exported=qEnvironmentVariable("LINACCESS_AUTHORED_PROJECT_OUTPUT");
    if(!exported.isEmpty()) {
        // Only the synthetic project authored above, after its connection
        // has been closed. Never overwrite an existing destination.
        assert(QFileInfo(exported).isAbsolute() && QFile::copy(project,exported));
    }
}

void testNativeStartupForm(MainWindow& window,QSqlDatabase db) {
    using linaccess::AccessDocumentKind;
    const auto original=db.databaseName();QTemporaryDir temporary;assert(temporary.isValid());
    const auto path=temporary.filePath("native-startup-form.linaccess");
    QTimer::singleShot(0,&window,[&] {auto* picker=qobject_cast<QFileDialog*>(QApplication::activeModalWidget());assert(picker);picker->selectFile(path);static_cast<QDialog*>(picker)->accept();});
    action(window,"Neu")->trigger();assert(db.databaseName()==path);
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE startup_trace(n INTEGER)"));
    QTimer::singleShot(0,&window,[&] {
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-form-designer");
        editor->findChild<QLineEdit*>("native-form-name")->setText("Native start");
        editor->findChild<QPlainTextEdit*>("native-form-vba")->setPlainText("Private Sub Form_Load()\nCurrentDb.Execute \"INSERT INTO startup_trace VALUES(2)\"\nEnd Sub\n");
        editor->findChild<QPushButton*>("native-form-save")->click();
    });action(window,"+ Formular")->trigger();
    {
        using namespace linaccess;
        auto native=makeDaoDatabase(db);auto props=native->member("Properties",{}).object;
        const auto arg=[](const char* value){return VbaValue::string(value);};
        const auto get=[&](const char* name){return props->member("Item",{arg(name)}).object;};
        const auto error=[](const std::function<void()>& operation,int expected){int actual=0;try{operation();}catch(const VbaRuntimeError& e){actual=e.number;}assert(actual==expected);};
        assert(get("Name")->scalarValue().asText()==path.toStdString()&&get("Connect")->scalarValue().asText().empty());
        assert(get("Transactions")->scalarValue().truthy()&&get("Updatable")->scalarValue().truthy());
        assert(get("RecordsAffected")->member("Type",{}).asNumber()==4);
        error([&]{get("Name")->assign("Value",arg("other"));},383);
        error([&]{props->member("Count",{});},3251);
        error([&]{get("StartupForm");},3270);
        // Existing v1 configuration remains readable and is upgraded only
        // by a successful explicit property write. Blank is a real property.
        assert(sql.exec(R"SQL(INSERT INTO main._la_objects VALUES('project_settings','startup','{"version":1,"form":"Native start"}'))SQL"));sql.finish();
        auto legacy=get("StartupForm");assert(legacy->scalarValue().asText()=="Native start"&&readNativeStartupForm(db).identity.isEmpty());
        legacy->assign("Value",arg(""));assert(legacy->scalarValue().asText().empty()&&!readNativeStartupForm(db).identity.isEmpty());
        props->member("Delete",{arg("StartupForm")});error([&]{legacy->scalarValue();},3420);
        error([&]{get("StartupForm");},3270);
        // Actual Access 2003 style VBA: create, append, default indexed
        // assignment. This only changes future startup, never opens a form.
        NativeStandardModuleHost host(&window,db,[] {});
        const auto result=executeVbaProcedure(R"VBA(Sub ConfigureStartup()
Dim database As DAO.Database
Dim props As DAO.Properties
Dim entry As DAO.Property
Set database=CurrentDb
Set props=database.Properties
Set entry=database.CreateProperty(Name:="StartupForm",Type:=dbText,Value:="")
If entry.Name<>"StartupForm" Or entry.Type<>dbText Then Err.Raise 5
props.Append Object:=entry
If CStr(database.Properties("StartupForm"))<>"" Then Err.Raise 5
database.Properties("StartupForm")="Native start"
If entry.Value<>"Native start" Or CStr(props("StartupForm"))<>"Native start" Then Err.Raise 5
End Sub
)VBA","ConfigureStartup",host);
        if(result.status!=VbaExecutionStatus::Completed)std::cerr<<"DAO StartupForm VBA error "<<result.errorNumber<<" line "<<result.line<<" "<<result.explanation<<"\n";
        assert(result.status==VbaExecutionStatus::Completed);
        auto held=get("StartupForm");const auto initial=readNativeStartupForm(db);
        assert(initial.form=="Native start"&&!initial.identity.isEmpty()&&held->scalarValue().asText()=="Native start");
        assert(sql.exec("SELECT count(*) FROM startup_trace")&&sql.next()&&sql.value(0).toInt()==0);sql.finish();
        assert(!AccessFormPreview::projectObjectLoaded(db,AccessDocumentKind::Form,"Native start"));
        error([&]{held->assign("Value",arg("Missing native form"));},2102);
        assert(readNativeStartupForm(db).revision==initial.revision);
        error([&]{held->assign("Value",VbaValue{});},94);
        auto duplicate=native->member("CreateProperty",{arg("StartupForm"),VbaValue::integer(10),arg("Native start")}).object;
        error([&]{props->member("Append",{VbaValue::reference(duplicate)});},3367);
        // A failed append must leave the detached value usable.
        assert(duplicate->scalarValue().asText()=="Native start");
        auto workspace=makeDaoEngine(db)->defaultMember({VbaValue::integer(0)},true).object;
        workspace->member("BeginTrans",{});held->assign("Value",arg(""));assert(readNativeStartupForm(db).form.isEmpty()&&held->scalarValue().asText().empty());
        workspace->member("Rollback",{});assert(readNativeStartupForm(db).revision==initial.revision);error([&]{held->scalarValue();},3420);
        auto fresh=get("StartupForm");assert(fresh->scalarValue().asText()=="Native start");
        props->member("Delete",{arg("StartupForm")});error([&]{fresh->scalarValue();},3420);
        auto replacement=native->member("CreateProperty",{arg("startupform"),VbaValue::integer(10),arg("Native start")}).object;
        props->member("Append",{VbaValue::reference(replacement)});
        assert(readNativeStartupForm(db).identity!=initial.identity&&replacement->scalarValue().asText()=="Native start");
        error([&]{fresh->scalarValue();},3420);
        error([&]{props->member("Append",{VbaValue::reference(replacement)});},3219);
        {
            auto foreign=QSqlDatabase::addDatabase("QSQLITE","native-startup-foreign");foreign.setDatabaseName(path);
            foreign.setConnectOptions("QSQLITE_OPEN_READONLY");assert(foreign.open());
            auto other=makeDaoDatabase(foreign);auto foreignProps=other->member("Properties",{}).object;
            auto foreignSetting=foreignProps->member("Item",{arg("StartupForm")}).object;
            assert(!foreignProps->member("Item",{arg("Updatable")}).object->scalarValue().truthy()&&foreignSetting->scalarValue().asText()=="Native start");
            error([&]{foreignSetting->assign("Value",arg(""));},3027);
            auto detached=other->member("CreateProperty",{arg("StartupForm"),VbaValue::integer(10),arg("")}).object;
            error([&]{props->member("Append",{VbaValue::reference(detached)});},3219);
            assert(replacement->scalarValue().asText()=="Native start");detached.reset();foreignSetting.reset();foreignProps.reset();other.reset();foreign.close();
        }
        QSqlDatabase::removeDatabase("native-startup-foreign");
        props->member("Delete",{arg("StartupForm")});assert(!readNativeStartupForm(db).revision);
    }
    const auto options=[&](const QString& wanted,bool save,const QString& previous=QString{}) {
        auto* option=window.findChild<QAction*>("native-project-startup");assert(option);
        // Exercise the real Tools menu update, not an always-enabled command.
        for(auto* menu:window.menuBar()->findChildren<QMenu*>()) if(menu->actions().contains(option)) QMetaObject::invokeMethod(menu,"aboutToShow",Qt::DirectConnection);
        assert(option->isEnabled());
        QTimer::singleShot(0,&window,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-project-startup-dialog");
            auto* form=dialog->findChild<QComboBox*>("native-project-startup-form");assert(form && form->currentData().toString()==previous);
            assert(form->findData(wanted)>=0);form->setCurrentIndex(form->findData(wanted));
            dialog->findChild<QDialogButtonBox*>()->button(save?QDialogButtonBox::Save:QDialogButtonBox::Cancel)->click();
        });
        option->trigger();
    };
    options("Native start",true);
    {
        auto database=linaccess::makeDaoDatabase(db);
        auto property=database->member("Properties",{linaccess::VbaValue::string("StartupForm")}).object;
        assert(property->scalarValue().asText()=="Native start");
    }
    options("",false,"Native start");
    const auto setMacro=[&](const QJsonArray& actions) {
        QSqlQuery q(db);assert(q.prepare("INSERT INTO main._la_objects VALUES('macro','AutoExec',?) ON CONFLICT(kind,name) DO UPDATE SET definition=excluded.definition"));
        q.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"actions",actions}}).toJson(QJsonDocument::Compact));assert(q.exec());
    };
    setMacro({QJsonObject{{"action","RunSQL"},{"arguments",QJsonArray{"INSERT INTO startup_trace VALUES(1)"}}}});
    const auto sequence=[&] {
        QSqlQuery q(db);assert(q.exec("SELECT n FROM startup_trace ORDER BY rowid"));QList<int> values;while(q.next()) values.append(q.value(0).toInt());return values;
    };
    openProject(window,path);
    assert(window.property("la_startup_macro_status").toString()=="completed" && window.property("la_startup_form_status").toString()=="opened");
    assert(sequence()==QList<int>({1,2}) && AccessFormPreview::projectObjectLoaded(db,AccessDocumentKind::Form,"Native start"));
    assert(window.openNativeProjectFile(path) && window.property("la_startup_form_status").toString()=="bypassed" && sequence()==QList<int>({1,2}));
    assert(!AccessFormPreview::projectObjectLoaded(db,AccessDocumentKind::Form,"Native start"));
    openProject(window,path,nullptr,true);QTest::keyRelease(&window,Qt::Key_Shift);
    assert(window.property("la_startup_form_status").toString()=="bypassed" && sequence()==QList<int>({1,2}));
    setMacro({QJsonObject{{"action","RunSQL"},{"arguments",QJsonArray{"INSERT INTO startup_trace VALUES(3)"}}},
              QJsonObject{{"action","RunCode"},{"arguments",QJsonArray{"MissingStartupFunction()"}}}});
    bool error=false;QTimer dismiss;dismiss.setInterval(1);QObject::connect(&dismiss,&QTimer::timeout,&window,[&] {
        if(auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget())) {assert(box->text().contains("AutoExec"));error=true;box->accept();}
    });
    dismiss.start();openProject(window,path);dismiss.stop();
    assert(error && window.property("la_startup_macro_status").toString()=="failed" && window.property("la_startup_form_status").toString()=="not-run" && sequence()==QList<int>({1,2,3}));
    // A configured form can run without AutoExec. Explicitly clearing the
    // option is durable; cancelling the configuration earlier was not.
    assert(sql.exec("DELETE FROM main._la_objects WHERE kind='macro' AND name='AutoExec'"));
    openProject(window,path);assert(window.property("la_startup_form_status").toString()=="opened" && sequence()==QList<int>({1,2,3,2}));
    options("",true,"Native start");openProject(window,path);
    assert(window.property("la_startup_form_status").toString()=="none" && sequence()==QList<int>({1,2,3,2}));
    // Bad metadata must not trigger either startup lane on a trusted open;
    // an external file launch still bypasses both, without a modal error.
    assert(sql.exec(R"SQL(INSERT INTO main._la_objects VALUES('project_settings','startup','{"version":2,"form":"Native start"}'))SQL"));
    setMacro({QJsonObject{{"action","RunSQL"},{"arguments",QJsonArray{"INSERT INTO startup_trace VALUES(4)"}}}});
    assert(window.openNativeProjectFile(path) && window.property("la_startup_form_status").toString()=="bypassed" && sequence()==QList<int>({1,2,3,2}));
    bool badSetting=false;QTimer bad;bad.setInterval(1);QObject::connect(&bad,&QTimer::timeout,&window,[&] {
        if(auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget())) {assert(box->text().contains("Startoptionen"));badSetting=true;box->accept();}
    });
    bad.start();openProject(window,path);bad.stop();
    assert(badSetting && window.property("la_startup_form_status").toString()=="failed" && sequence()==QList<int>({1,2,3,2}));
    options("",false); // Invalid setting is retained unless explicitly repaired.
    assert(sql.exec("SELECT definition FROM main._la_objects WHERE kind='project_settings'") && sql.next());sql.finish();
    options("",true);openProject(window,path);
    assert(window.property("la_startup_form_status").toString()=="none" && sequence()==QList<int>({1,2,3,2,4}));
    // Startup code that removes the configured selector cannot silently
    // cause a different startup form to be opened halfway through.
    options("Native start",true);
    setMacro({QJsonObject{{"action","RunSQL"},{"arguments",QJsonArray{"DELETE FROM _la_objects WHERE kind='project_settings' AND name='startup'"}}}});
    bool stale=false;QTimer mismatch;mismatch.setInterval(1);QObject::connect(&mismatch,&QTimer::timeout,&window,[&] {
        if(auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget())) {assert(box->text().contains("Startoptionen wurden beim Öffnen geändert"));stale=true;box->accept();}
    });
    mismatch.start();openProject(window,path);mismatch.stop();
    assert(stale && window.property("la_startup_macro_status").toString()=="completed" && window.property("la_startup_form_status").toString()=="failed" &&
        sequence()==QList<int>({1,2,3,2,4}));
    // A genuine DAO-created property must drive the next trusted open
    // without an intervening GUI save, and its explicit blank must persist.
    assert(sql.exec("DELETE FROM main._la_objects WHERE kind='macro' AND name='AutoExec'"));sql.finish();
    {
        using namespace linaccess;
        NativeStandardModuleHost host(&window,db,[] {});
        const auto result=executeVbaProcedure(R"VBA(Sub SetStartup()
Dim database As DAO.Database
Dim prop As DAO.Property
Set database=CurrentDb
Set prop=database.CreateProperty("StartupForm",dbText,"Native start")
database.Properties.Append prop
End Sub
)VBA","SetStartup",host);
        assert(result.status==VbaExecutionStatus::Completed);
        assert(readNativeStartupForm(db).form=="Native start"&&sequence()==QList<int>({1,2,3,2,4}));
    }
    openProject(window,path);
    assert(window.property("la_startup_form_status").toString()=="opened"&&sequence()==QList<int>({1,2,3,2,4,2}));
    {
        auto database=linaccess::makeDaoDatabase(db);
        database->member("Properties",{linaccess::VbaValue::string("StartupForm")}).object->assign("Value",linaccess::VbaValue::string(""));
    }
    openProject(window,path);
    assert(window.property("la_startup_form_status").toString()=="none"&&sequence()==QList<int>({1,2,3,2,4,2}));
    assert(linaccess::readNativeStartupForm(db).revision&&linaccess::readNativeStartupForm(db).form.isEmpty());
    openProject(window,original);
}

void testNativeAutoExec(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;const auto original=db.databaseName();assert(original!=":memory:");QTemporaryDir temporary;assert(temporary.isValid());const auto path=temporary.filePath("startup.linaccess");
    {
        auto setup=QSqlDatabase::addDatabase("QSQLITE","native-autoexec-setup");setup.setDatabaseName(path);assert(setup.open());
        {QSqlQuery sql(setup);assert(sql.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));assert(sql.exec("CREATE TABLE startup_effects(id INTEGER PRIMARY KEY,n INTEGER)"));
        const auto store=[&](QString kind,QString name,QJsonObject definition) {sql.prepare("INSERT INTO _la_objects VALUES(?,?,?)");sql.addBindValue(kind);sql.addBindValue(name);sql.addBindValue(QJsonDocument(definition).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();};
        store("module","StartupCode",{{"version",1},{"vba",R"VBA(Public Function StartupFunction() As Long
CurrentDb.Execute "INSERT INTO startup_effects(n) VALUES(2)"
StartupFunction=2
End Function)VBA"}});
        store("macro","aUtOeXeC",{{"version",1},{"actions",QJsonArray{QJsonObject{{"action","RunSQL"},{"arguments",QJsonArray{"INSERT INTO startup_effects(n) VALUES(1)"}}},QJsonObject{{"action","RunCode"},{"arguments",QJsonArray{"StartupFunction()"}}},QJsonObject{{"action","OpenTable"},{"arguments",QJsonArray{"startup_effects",0,1}}}}}});}
        setup.close();
    }QSqlDatabase::removeDatabase("native-autoexec-setup");
    window.setProperty("la_native_module_applications",QVariant{});window.setProperty("la_native_file_dialog",QVariant{});linaccess::NativeStandardModuleHost host(&window,db,[] {});auto heldApplication=host.applicationObject();auto heldProject=heldApplication->member("CurrentProject",{}).object;auto heldForms=heldApplication->member("Forms",{}).object;auto heldScreen=heldApplication->member("Screen",{}).object;auto heldPicker=heldApplication->member("FileDialog",{VbaValue::integer(3)}).object;auto heldTables=heldApplication->member("CurrentData",{}).object->member("AllTables",{}).object;
    openProject(window,path);assert(window.property("la_startup_macro_status").toString()=="completed");
    const auto count=[&] {QSqlQuery query(db);assert(query.exec("SELECT COUNT(*) FROM startup_effects") && query.next());return query.value(0).toInt();};assert(count()==2);
    int stale=0;try {(void)heldApplication->member("Eval",{VbaValue::string("1")});}catch(const linaccess::VbaRuntimeError& error) {stale=error.number;}assert(stale==3420);stale=0;try {(void)heldProject->member("AllModules",{});}catch(const linaccess::VbaRuntimeError& error) {stale=error.number;}assert(stale==3420);stale=0;try {(void)heldTables->member("Count",{});}catch(const linaccess::VbaRuntimeError& error) {stale=error.number;}assert(stale==3420);
    stale=0;try {(void)heldForms->member("Count",{});}catch(const linaccess::VbaRuntimeError& error) {stale=error.number;}assert(stale==3420);stale=0;try {(void)heldScreen->member("MousePointer",{});}catch(const linaccess::VbaRuntimeError& error) {stale=error.number;}assert(stale==3420);
    stale=0;try {(void)heldScreen->member("ActiveReport",{});}catch(const linaccess::VbaRuntimeError& error) {stale=error.number;}assert(stale==3420);
    stale=0;try {(void)heldPicker->member("Title",{});}catch(const linaccess::VbaRuntimeError& error) {stale=error.number;}assert(stale==3420);{linaccess::NativeStandardModuleHost current(&window,db,[] {});auto fresh=current.applicationObject()->member("FileDialog",{VbaValue::integer(3)}).object;assert(fresh!=heldPicker && fresh->member("DialogType",{}).number==3);}
    openProject(window,path);assert(window.property("la_startup_macro_status").toString()=="completed" && count()==4);
    assert(window.openNativeProjectFile(path) && window.property("la_startup_macro_status").toString()=="bypassed" && count()==4);
    openProject(window,path,nullptr,true);QTest::keyRelease(&window,Qt::Key_Shift);assert(window.property("la_startup_macro_status").toString()=="bypassed" && count()==4);
    {QSqlQuery sql(db);assert(sql.exec("DELETE FROM _la_objects WHERE kind='macro'"));}
    const auto source=QByteArray("archived_macro_source_only");const int archived=artifact(db,"macro","AutoExec",source);openProject(window,path);assert(window.property("la_startup_macro_status").toString()=="none" && count()==4);
    {QSqlQuery sql(db);sql.prepare("SELECT source_bytes FROM _la_access_artifacts WHERE id=?");sql.addBindValue(archived);assert(sql.exec() && sql.next() && sql.value(0).toByteArray()==source);sql.finish();sql.prepare("INSERT INTO _la_objects VALUES('macro','AutoExec',?)");sql.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"actions",QJsonArray{QJsonObject{{"action","RunSQL"},{"arguments",QJsonArray{"INSERT INTO startup_effects(n) VALUES(7)"}}},QJsonObject{{"action","RunCode"},{"arguments",QJsonArray{"MissingStartupFunction()"}}}}}}).toJson(QJsonDocument::Compact));assert(sql.exec());}
    bool observedError=false;QTimer dismiss;dismiss.setInterval(1);QObject::connect(&dismiss,&QTimer::timeout,&window,[&] {if(auto* message=qobject_cast<QMessageBox*>(QApplication::activeModalWidget())) {assert(message->text().contains("AutoExec") && message->text().contains("2517"));observedError=true;message->accept();}});dismiss.start();openProject(window,path);dismiss.stop();assert(observedError && window.property("la_startup_macro_status").toString()=="failed" && db.isOpen() && count()==5);
    openProject(window,path,nullptr,true);QTest::keyRelease(&window,Qt::Key_Shift);assert(window.property("la_startup_macro_status").toString()=="bypassed" && count()==5);
    openProject(window,original);assert(db.databaseName()==original && window.property("la_startup_macro_status").toString()=="none");
}

void testImportedMacroReview(MainWindow& window,QSqlDatabase db) {
    QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE reviewed_effects(n INTEGER)"));
    const QByteArray source="Version =131074\nColumnsShown =0\nBegin\nAction =\"RunSQL\"\nArgument =\"INSERT INTO reviewed_effects VALUES(17)\"\nEnd\n";
    const auto save=[&](const QString& name,const QByteArray& bytes) {
        const auto id=artifact(db,"macro",name,bytes);
        sql.prepare("UPDATE _la_access_artifacts SET format='access-saveastext' WHERE id=?");
        sql.addBindValue(id);assert(sql.exec());sql.finish();
    };
    save("ReviewedMacro",source);
    save("ReviewUnsupported",source+"Begin\nAction =\"UnsupportedOperation\"\nEnd\n");
    const auto count=[&] {
        assert(sql.exec("SELECT COALESCE(SUM(n),0) FROM reviewed_effects") && sql.next());
        const int result=sql.value(0).toInt();sql.finish();return result;
    };
    action(window,"Aktualisieren")->trigger();
    auto* explorer=window.findChild<QTreeWidget*>("database-explorer");
    auto* run=window.findChild<QAction*>("native-macro-run");assert(explorer && run);
    const auto select=[&](const QString& name) {
        for(QTreeWidgetItemIterator it(explorer);*it;++it) {
            if((*it)->data(0,Qt::UserRole).toString()=="access_artifact" && (*it)->data(0,Qt::UserRole+3).toString()==name) {
                assert((*it)->parent()->text(0)=="Makros");explorer->setCurrentItem(*it);assert(run->isEnabled());return;
            }
        }
        assert(false);
    };
    select("ReviewUnsupported");
    QTimer::singleShot(0,&window,[] {
        auto* preview=qobject_cast<QDialog*>(QApplication::activeModalWidget());
        assert(preview && !preview->findChild<QPushButton*>("imported-macro-run")->isEnabled());
        assert(preview->findChild<QLabel*>("imported-macro-status")->text().contains("3251"));
        preview->reject();
    });
    run->trigger();assert(count()==0);
    const auto review=[&](bool approve,bool replace) {
        select("ReviewedMacro");
        bool confirmed=false,failed=false;
        QTimer errors;errors.setInterval(1);
        QObject::connect(&errors,&QTimer::timeout,&window,[&] {
            auto* message=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());
            if(!message || message->objectName()=="imported-macro-confirm") return;
            assert(replace && message->text().contains("3420"));
            failed=true;message->accept();
        });
        errors.start();
        QTimer::singleShot(0,&window,[&] {
            auto* preview=qobject_cast<QDialog*>(QApplication::activeModalWidget());
            assert(preview && preview->objectName()=="access-artifact-details");
            auto* code=preview->findChild<QPlainTextEdit*>();
            assert(code && code->isReadOnly() && code->toPlainText()==QString::fromUtf8(source));
            auto* start=preview->findChild<QPushButton*>("imported-macro-run");
            assert(start && start->isEnabled());
            QTimer::singleShot(0,preview,[&] {
                auto* question=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());
                assert(question && question->objectName()=="imported-macro-confirm" && question->text().contains("ReviewedMacro"));
                assert(question->defaultButton()==question->button(QMessageBox::No));
                if(replace) {
                    sql.prepare("UPDATE _la_access_artifacts SET source_bytes=? WHERE kind='macro' AND name='ReviewedMacro'");
                    sql.addBindValue(QByteArray(source).replace("(17)","(42)"));assert(sql.exec());sql.finish();
                }
                confirmed=true;
                question->button(approve ? QMessageBox::Yes : QMessageBox::No)->click();
            });
            start->click();
            if(!approve) {assert(preview->isVisible());preview->reject();}
        });
        run->trigger();
        assert(confirmed && failed==replace);
        assert(!db.driver()->property("la_reviewed_macro_name").isValid() && !db.driver()->property("la_reviewed_macro_source").isValid());
    };
    review(false,false);assert(count()==0);
    review(true,false);assert(count()==17 && window.statusBar()->currentMessage()=="Makro ausgeführt: ReviewedMacro");
    review(true,true);assert(count()==17);
    // The runner verifies the approved bytes again, after UI validation.
    db.driver()->setProperty("la_reviewed_macro_name","ReviewedMacro");
    db.driver()->setProperty("la_reviewed_macro_source",source);
    int refused=0;
    try {(void)linaccess::loadNativeMacro(db,"reviewedmacro");}
    catch(const linaccess::VbaRuntimeError& error) {refused=error.number;}
    assert(refused==3420);
    db.driver()->setProperty("la_reviewed_macro_name",QVariant{});
    db.driver()->setProperty("la_reviewed_macro_source",QVariant{});
    assert(sql.exec("DELETE FROM _la_access_artifacts WHERE kind='macro' AND name IN ('ReviewedMacro','ReviewUnsupported')"));
    assert(sql.exec("DROP TABLE reviewed_effects"));
    action(window,"Aktualisieren")->trigger();
}

void testStandaloneMacroExecution(MainWindow& window,QSqlDatabase db) {
    testImportedMacroReview(window,db);
    using linaccess::VbaValue;QSqlQuery sql(db);assert(sql.exec("CREATE TABLE standalone_macro_effects(id INTEGER PRIMARY KEY,n INTEGER)"));
    const auto store=[&](const QString& kind,const QString& name,const QJsonObject& definition) {QSqlQuery save(db);save.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES(?,?,?)");save.addBindValue(kind);save.addBindValue(name);save.addBindValue(QJsonDocument(definition).toJson(QJsonDocument::Compact));assert(save.exec());};
    const auto macroAction=[](QString name,QJsonArray arguments=QJsonArray{}) {return QJsonObject{{"action",name},{"arguments",arguments}};};
    const auto macro=[&](QString name,QJsonArray actions) {store("macro",name,{{"version",1},{"actions",actions}});};
    store("module","StandaloneCode",{{"version",1},{"vba",R"VBA(Public Function StandaloneMacroCode() As Long
CurrentDb.Execute "INSERT INTO standalone_macro_effects(n) VALUES(2)"
StandaloneMacroCode=2
End Function)VBA"}});
    macro("StandaloneChild",{macroAction("RunCode",{"StandaloneMacroCode()"}),macroAction("StopMacro"),macroAction("RunSQL",{"INSERT INTO standalone_macro_effects(n) VALUES(999)"})});
    macro("StandaloneLoad",{macroAction("RunSQL",{"INSERT INTO standalone_macro_effects(n) VALUES(4)"})});
    store("query","StandaloneQuery",{{"sql","SELECT id,n FROM standalone_macro_effects ORDER BY id"}});
    store("form","StandaloneForm",{{"table","standalone_macro_effects"},{"fields",QJsonArray{"n"}},{"events",QJsonObject{{"OnLoad","StandaloneLoad"}}}});
    store("report","StandaloneReport",{{"sql","SELECT n FROM standalone_macro_effects ORDER BY id"},{"title","Module macro output"}});
    auto first=macroAction("RunSQL",{"INSERT INTO standalone_macro_effects(n) VALUES(1)"});first.insert("condition","DCount(\"*\",\"standalone_macro_effects\")=0");
    auto skipped=macroAction("RunSQL",{"INSERT INTO standalone_macro_effects(n) VALUES(3)"});skipped.insert("condition","False");
    macro("StandaloneDispatch",{first,macroAction("RunMacro",{"StandaloneChild"}),skipped,macroAction("OpenTable",{"standalone_macro_effects",0,1}),macroAction("RunCommand",{97}),macroAction("Requery"),macroAction("OpenQuery",{"StandaloneQuery",0,2}),macroAction("Requery"),macroAction("OpenForm",{"StandaloneForm",0}),macroAction("Requery"),macroAction("OpenReport",{"StandaloneReport",2})});
    action(window,"Aktualisieren")->trigger();auto* explorer=window.findChild<QTreeWidget*>("database-explorer");QTreeWidgetItem* item=nullptr;for(auto* candidate:explorer->findItems("StandaloneDispatch",Qt::MatchExactly|Qt::MatchRecursive,0)) if(candidate->data(0,Qt::UserRole).toString()=="macro") item=candidate;assert(item);explorer->setCurrentItem(item);window.focusDatabaseWindow();
    auto* run=window.findChild<QAction*>("native-macro-run");assert(run && run->isEnabled());run->trigger();QApplication::processEvents();
    assert(window.statusBar()->currentMessage()=="Makro ausgeführt: StandaloneDispatch");
    assert(sql.exec("SELECT n FROM standalone_macro_effects ORDER BY id"));QVector<int> effects;while(sql.next()) effects.push_back(sql.value(0).toInt());assert((effects==QVector<int>{1,2,4}));sql.finish();
    QPointer<AccessFormPreview> openedForm,openedReport;for(const auto& document:AccessFormPreview::projectDocuments(db)) {if(document->documentName()=="StandaloneForm") openedForm=document;if(document->documentName()=="StandaloneReport") openedReport=document;}assert(openedForm && openedReport && openedForm->hasDataSource() && openedReport->hasDataSource());assert(makePreviewFormObject(*openedForm)->member("Recordset",{}).object->member("RecordCount",{}).number==3);
    assert(openedReport->close() && openedForm->close());QApplication::processEvents();window.focusDatabaseWindow();
    const auto generation=window.property("la_project_generation");linaccess::NativeStandardModuleHost host(&window,db,[&] {if(window.property("la_project_generation")!=generation) throw linaccess::VbaRuntimeError(3420,"Project changed");});auto commands=host.applicationObject()->member("DoCmd",{}).object;
    macro("StandaloneFailure",{macroAction("RunSQL",{"INSERT INTO standalone_macro_effects(n) VALUES(5)"}),macroAction("RunCode",{"MissingStandaloneFunction()"})});int error=0;try {(void)commands->member("RunMacro",{VbaValue::string("StandaloneFailure")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;assert(std::string(failure.what()).find("Aktion 2")!=std::string::npos);}assert(error==2517);
    assert(sql.exec("SELECT COUNT(*) FROM standalone_macro_effects WHERE n=5") && sql.next() && sql.value(0).toInt()==1);sql.finish();
    macro("StandaloneRecursive",{macroAction("RunMacro",{"StandaloneRecursive"})});error=0;try {(void)commands->member("RunMacro",{VbaValue::string("StandaloneRecursive")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==3251);
    macro("StandaloneAfterRecursion",{macroAction("RunSQL",{"INSERT INTO standalone_macro_effects(n) VALUES(6)",false})});commands->member("RunMacro",{VbaValue::string("StandaloneAfterRecursion")});
    error=0;try {(void)commands->member("RunSQL",{VbaValue::string("SELECT * FROM standalone_macro_effects")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==2342);
    macro("StandaloneCancel",{macroAction("CancelEvent")});error=0;try {(void)commands->member("RunMacro",{VbaValue::string("StandaloneCancel")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==3251);
    store("form","StandaloneCancelled",{{"table","standalone_macro_effects"},{"fields",QJsonArray{"n"}},{"events",QJsonObject{{"OnOpen","StandaloneCancel"}}}});error=0;try {(void)commands->member("OpenForm",{VbaValue::string("StandaloneCancelled")});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==2501);
    for(const auto& document:AccessFormPreview::projectDocuments(db)) assert(document->documentName()!="StandaloneCancelled");
    assert(sql.exec("SELECT COUNT(*) FROM standalone_macro_effects WHERE n=6") && sql.next() && sql.value(0).toInt()==1);sql.finish();
    assert(sql.exec("DELETE FROM _la_objects WHERE kind='module' AND name='StandaloneCode'"));
}

void testNativeModuleEditor(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;
    const auto archive=[&] {QSqlQuery query(db);assert(query.exec("SELECT id,name,source_bytes FROM _la_access_artifacts ORDER BY id"));QCryptographicHash hash(QCryptographicHash::Sha256);while(query.next()) {const auto name=query.value(1).toString().toUtf8(),bytes=query.value(2).toByteArray();hash.addData(QByteArray::number(query.value(0).toLongLong())+":"+QByteArray::number(name.size())+":"+name+":"+QByteArray::number(bytes.size())+":"+bytes);}return hash.result();};const auto originalArchive=archive();
    const QByteArray body=R"VBA(Public Counter As Long
Private Function NativeAdjust(value As Long) As Long
NativeAdjust=value+3
End Function
Public Function NativeAdd(value As Long) As Long
Counter=Counter+1
NativeAdd=NativeAdjust(value)
End Function
Public Function NativeCounter() As Long
NativeCounter=Counter
End Function
Public Sub NativeSetCounter(ByVal value As Long)
Counter=value
End Sub
Public Function NativeOptional(Optional value As Long=9) As Long
NativeOptional=value
End Function
Public Function NativeText(ByVal value As String) As String
Counter=Counter+1
NativeText=value
End Function
Public Function NativeFailure() As Long
Err.Raise 7001, "NativeRun", "deliberate failure"
End Function
Public Sub NativeHaltProbe()
Dim n As Long
n=17
Stop
Debug.Assert n=18
n=n+1
CurrentDb.Execute "INSERT INTO editor_module_effects VALUES(" & CStr(n) & ")"
End Sub
Public Sub NativeExecute()
CurrentDb.Execute "INSERT INTO editor_module_effects VALUES(" & Application.Run("NativeSupport",NativeAdd(1)) & ")"
End Sub
Public Function NativeUseField(ByVal value As DAO.Field) As Long
NativeUseField=value.Value
End Function
Public Function NativeApplicationObjectArg() As Long
Dim rs As DAO.Recordset
Set rs=CurrentDb.OpenRecordset("SELECT n FROM editor_module_effects")
NativeApplicationObjectArg=Application.Run("NativeUseField",rs.Fields(0))
rs.Close
End Function
Public Function NativeApplicationEval() As Long
NativeApplicationEval=Application.Eval("NativeOptional(6)")+Application.Eval("DCount(""*"",""editor_module_effects"")")
End Function
Public Sub NativeKeepApplication()
SaveModuleApplication
End Sub
Public Sub NativeInvalidContext()
Me.Tag=1
End Sub
Public Function NativePrompt() As Long
NativePrompt=MsgBox("Module execution",vbYesNo,"Module")
End Function
Public Sub NativePreflight()
CurrentDb.Execute "INSERT INTO editor_module_effects VALUES(999)"
GoSub MissingLabel
End Sub
Public Function NativeRecursive() As Long
NativeRecursive=Application.Run("NativeRecursive")
End Function)VBA";
    AccessFormPreview context("owned_module_context","Begin Form\nBegin Section\nEnd\nEnd",R"VBA(Sub UseOwnedModule()
Me.Tag=NativeAdd(4)
End Sub
Sub UseDynamicModule()
Me.Tag=Application.Run(Procedure:="NativeOptional",Arg1:=12)
End Sub
Sub OpenOwnedEditor()
DoCmd.OpenModule ProcedureName:="NativeHaltProbe"
Me.Tag="module-call-returned"
End Sub
Sub SelectOwnedEditor()
DoCmd.SelectObject ObjectType:=acModule,ObjectName:="nativemath",InDatabaseWindow:=False
DoCmd.RepaintObject acModule,"NativeMath"
Me.Tag="module-selected"
End Sub)VBA",db,&window);context.show();QApplication::processEvents();
    auto application=makePreviewApplicationObject(context);auto modules=application->member("CurrentProject",{}).object->member("AllModules",{}).object;const auto baseline=modules->member("Count",{}).number;
    std::shared_ptr<linaccess::VbaObject> descriptor;
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-module-editor");auto* name=dialog->findChild<QLineEdit*>("native-module-name");auto* editor=dialog->findChild<QPlainTextEdit*>("native-module-source");assert(name && editor);name->setText("NativeMath");editor->setPlainText(QString::fromUtf8(body));QApplication::setActiveWindow(dialog);dialog->activateWindow();editor->setFocus();QApplication::processEvents();QTest::keyClick(editor,Qt::Key_S,Qt::ControlModifier);QApplication::processEvents();
        assert(dialog->isVisible() && name->isReadOnly() && modules->member("Count",{}).number==baseline+1);descriptor=modules->member("Item",{VbaValue::string("nativemath")}).object;assert(descriptor->member("Name",{}).asText()=="NativeMath" && descriptor->member("IsLoaded",{}).truthy());assert(application->member("SysCmd",{VbaValue::integer(10),VbaValue::integer(5),VbaValue::string("NativeMath")}).number==1);dialog->reject();
    });action(window,"+ Modul")->trigger();assert(descriptor && !descriptor->member("IsLoaded",{}).truthy() && archive()==originalArchive);
    {
        std::vector<VbaValue> openArguments;const auto opened=context.executeProcedure("OpenOwnedEditor",openArguments);if(opened.status!=linaccess::VbaExecutionStatus::Completed) qFatal("OpenModule actual VBA error %d",opened.errorNumber);
        assert(opened.status==linaccess::VbaExecutionStatus::Completed && makePreviewFormObject(context)->member("Tag",{}).asText()=="module-call-returned");QApplication::processEvents();
        const auto editorFor=[&](const QString& name) -> QDialog* {QDialog* result=nullptr;for(auto* editor:window.findChildren<QDialog*>("native-module-editor")) if(editor->isVisible() && editor->property("la_project_object_name").toString()==name) {assert(!result);result=editor;}return result;};
        QPointer<QDialog> editor=editorFor("NativeMath");assert(editor && !editor->isModal() && !QApplication::activeModalWidget() && descriptor->member("IsLoaded",{}).truthy());
        auto* text=editor->findChild<QPlainTextEdit*>("native-module-source");assert(text && text->toPlainText()==QString::fromUtf8(body));
        int line=0;for(const auto& procedure:linaccess::analyzeVba(body.toStdString()).procedures) if(procedure.name=="NativeHaltProbe") line=procedure.line;assert(line>0 && text->textCursor().blockNumber()+1==line);
        editor->showMaximized();QApplication::processEvents();assert(editor->isMaximized());QApplication::setActiveWindow(&context);const auto selected=context.executeProcedure("SelectOwnedEditor",openArguments);assert(selected.status==linaccess::VbaExecutionStatus::Completed && editor->isMaximized() && QApplication::activeWindow()==editor && makePreviewFormObject(context)->member("Tag",{}).asText()=="module-selected");
        text->appendPlainText("' pending editor draft");assert(editor->isWindowModified());
        linaccess::NativeStandardModuleHost moduleHost(&window,db,[]{});auto moduleCommands=moduleHost.applicationObject()->member("DoCmd",{}).object;
        moduleCommands->member("OpenModule",{VbaValue::string("nativemath"),VbaValue::string("NativeCounter")});assert(editorFor("NativeMath")==editor && text->toPlainText().endsWith("' pending editor draft"));
        editor->showMinimized();QApplication::processEvents();assert(editor->isMinimized());QApplication::setActiveWindow(&context);moduleCommands->member("SelectObject",{VbaValue::integer(5),VbaValue::string("NativeMath"),VbaValue::logical(false)});assert(!editor->isMinimized() && editor->isMaximized() && QApplication::activeWindow()==editor);moduleCommands->member("RepaintObject",{});assert(text->toPlainText().endsWith("' pending editor draft") && editor->isWindowModified());

        QTimer::singleShot(0,&window,[] {auto* question=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(question);question->button(QMessageBox::Cancel)->click();});assert(!editor->close() && editor->isVisible() && editor->isWindowModified());
        QSqlQuery revision(db);assert(revision.exec("SELECT definition FROM main._la_objects WHERE kind='module' AND name='NativeMath'") && revision.next());const auto previous=revision.value(0);revision.finish();
        const auto external=QString::fromUtf8(QJsonDocument(QJsonObject{{"version",1},{"vba",QString::fromUtf8(body)+"\n' external revision"}}).toJson(QJsonDocument::Compact));
        revision.prepare("UPDATE main._la_objects SET definition=? WHERE kind='module' AND name='NativeMath'");revision.addBindValue(external);assert(revision.exec());revision.finish();
        QTimer::singleShot(0,&window,[] {auto* message=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(message);message->button(QMessageBox::Ok)->click();});editor->findChild<QPushButton*>("native-module-save")->click();
        assert(editor->isWindowModified() && revision.exec("SELECT definition FROM main._la_objects WHERE kind='module' AND name='NativeMath'") && revision.next() && revision.value(0).toString()==external);revision.finish();
        revision.prepare("UPDATE main._la_objects SET definition=? WHERE kind='module' AND name='NativeMath'");revision.addBindValue(previous);assert(revision.exec());revision.finish();
        moduleCommands->member("Close",{VbaValue::integer(5),VbaValue::string("NativeMath"),VbaValue::integer(1)});QApplication::processEvents();assert(!descriptor->member("IsLoaded",{}).truthy());
        assert(revision.exec("SELECT definition FROM main._la_objects WHERE kind='module' AND name='NativeMath'") && revision.next() && QJsonDocument::fromJson(revision.value(0).toByteArray()).object().value("vba").toString().endsWith("' pending editor draft"));revision.finish();
        revision.prepare("UPDATE main._la_objects SET definition=? WHERE kind='module' AND name='NativeMath'");revision.addBindValue(previous);assert(revision.exec());revision.finish();
        moduleCommands->member("OpenModule",{VbaValue::string("NativeMath")});auto* discard=editorFor("NativeMath");assert(discard);discard->findChild<QPlainTextEdit*>("native-module-source")->appendPlainText("' discard this draft");moduleCommands->member("Close",{VbaValue::integer(5),VbaValue::string("NativeMath"),VbaValue::integer(2)});QApplication::processEvents();assert(!descriptor->member("IsLoaded",{}).truthy());

        int closedSelection=0;try{moduleCommands->member("SelectObject",{VbaValue::integer(5),VbaValue::string("NativeMath"),VbaValue::logical(false)});}catch(const linaccess::VbaRuntimeError& error){closedSelection=error.number;}assert(closedSelection==3251 && !editorFor("NativeMath"));
        const auto failure=[&](std::vector<VbaValue> args,int expected) {int actual=0;try{moduleCommands->member("OpenModule",args);}catch(const linaccess::VbaRuntimeError& error){actual=error.number;}assert(actual==expected);};failure({},5);failure({VbaValue{}},94);failure({VbaValue::string("missing module")},3251);
        // A temporary technical import is viewed without modifying its archived source.
        const QByteArray imported="Public Sub ViewerOnly()\nErr.Raise 7099\nEnd Sub";const int id=artifact(db,"vba","ImportedModuleViewer",imported);const auto importedArchive=archive();
        moduleCommands->member("OpenModule",{VbaValue::string("ImportedModuleViewer"),VbaValue::string("ViewerOnly")});auto* viewer=editorFor("ImportedModuleViewer");assert(viewer && viewer->findChild<QPlainTextEdit*>("native-module-source")->isReadOnly() && !viewer->findChild<QPushButton*>("native-module-save")->isEnabled() && !viewer->findChild<QPushButton*>("native-module-run")->isEnabled());
        assert(archive()==importedArchive);moduleCommands->member("Close",{VbaValue::integer(5),VbaValue::string("ImportedModuleViewer"),VbaValue::integer(2)});QSqlQuery remove(db);remove.prepare("DELETE FROM main._la_access_artifacts WHERE id=?");remove.addBindValue(id);assert(remove.exec());remove.finish();assert(archive()==originalArchive);QApplication::processEvents();
    }
    std::vector<VbaValue> arguments;const auto initialOwned=context.executeProcedure("UseOwnedModule",arguments);
    if(initialOwned.status!=linaccess::VbaExecutionStatus::Completed) {
        std::cerr<<"Owned module status="<<static_cast<int>(initialOwned.status)<<" error="<<initialOwned.errorNumber<<" line="<<initialOwned.line<<"\n";
    }
    assert(initialOwned.status==linaccess::VbaExecutionStatus::Completed && makePreviewFormObject(context)->member("Tag",{}).asText()=="7");
    const auto first=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT NativeAdd(5) AS computed,NativeCounter() AS total"),{});assert(first.rows.size()==1 && first.rows[0][0].toInt()==8 && first.rows[0][1].toInt()==2);
    QSqlQuery sql(db);assert(!sql.exec("SELECT NativeAdjust(1)"));
    QSqlQuery prepared(db);assert(prepared.prepare("SELECT NativeAdd(5)"));
    const auto open=[&](const std::function<void(QDialog*)>& callback) {auto* explorer=window.findChild<QTreeWidget*>("database-explorer");QTreeWidgetItem* module=nullptr;for(int group=0;group<explorer->topLevelItemCount();++group) for(int row=0;row<explorer->topLevelItem(group)->childCount();++row) {auto* item=explorer->topLevelItem(group)->child(row);if(item->data(0,Qt::UserRole).toString()=="module" && item->text(0)=="NativeMath") module=item;}assert(module);QTimer::singleShot(0,&window,[&] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-module-editor");callback(dialog);});QMetaObject::invokeMethod(explorer,"itemDoubleClicked",Qt::DirectConnection,Q_ARG(QTreeWidgetItem*,module),Q_ARG(int,0));};
    auto changed=body;changed.replace("value+3","value+10");
    open([&](QDialog* dialog) {auto* editor=dialog->findChild<QPlainTextEdit*>("native-module-source");assert(editor && editor->toPlainText()==QString::fromUtf8(body));editor->setPlainText(QString::fromUtf8(changed));dialog->findChild<QPushButton*>("native-module-save")->click();});
    assert(prepared.exec() && prepared.next() && prepared.value(0).toInt()==15);prepared.finish();assert(context.executeProcedure("UseOwnedModule",arguments).status==linaccess::VbaExecutionStatus::Completed && makePreviewFormObject(context)->member("Tag",{}).asText()=="14");
    assert(sql.exec("SELECT NativeCounter()") && sql.next() && sql.value(0).toInt()==2);sql.finish();
    assert(sql.exec("SAVEPOINT owned_module_revision"));auto temporary=changed;temporary.replace("value+10","value+20");sql.prepare("UPDATE _la_objects SET definition=? WHERE kind='module' AND name='NativeMath'");sql.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"vba",QString::fromUtf8(temporary)}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();assert(prepared.exec() && prepared.next() && prepared.value(0).toInt()==25);prepared.finish();assert(sql.exec("ROLLBACK TO owned_module_revision") && sql.exec("RELEASE owned_module_revision"));assert(prepared.exec() && prepared.next() && prepared.value(0).toInt()==15);prepared.finish();
    assert(application->member("Run",{VbaValue::string("nativeadd"),VbaValue::longInteger(2)}).number==12);
    assert(application->member("Run",{VbaValue::string("NativeSetCounter"),VbaValue::longInteger(41)}).kind==VbaValue::Kind::Empty);
    assert(context.executeProcedure("UseDynamicModule",arguments).status==linaccess::VbaExecutionStatus::Completed && makePreviewFormObject(context)->member("Tag",{}).asText()=="12");
    assert(application->member("Run",{VbaValue::string("NativeCounter")}).number==41);
    assert(application->member("Run",{VbaValue::string("NativeOptional")}).number==9);
    assert(application->member("Run",{VbaValue::string("NativeOptional"),VbaValue::longInteger(6)}).number==6);
    const auto runError=[&](std::vector<VbaValue> args,int expected) {int actual=0;try {(void)application->member("Run",args);}catch(const linaccess::VbaRuntimeError& failure) {actual=failure.number;}if(actual!=expected) qFatal("Application.Run expected %d, received %d",expected,actual);};
    runError({VbaValue::string("NativeAdjust"),VbaValue::longInteger(1)},2517);
    runError({VbaValue::string("NoSuchNativeProcedure")},2517);
    runError({VbaValue::string("OtherProject.NativeAdd")},3251);
    runError({VbaValue::string("NativeAdd")},450);
    runError({VbaValue::string("NativeRecursive")},28);
    runError(std::vector<VbaValue>(32,VbaValue::longInteger(0)),450);
    int unsupportedRun=0;try {(void)application->member("DoCmd",{}).object->member("Run",{VbaValue::string("NativeCounter")});}catch(const linaccess::VbaRuntimeError& failure) {unsupportedRun=failure.number;}assert(unsupportedRun==438);
    try {(void)application->member("Run",{VbaValue::string("NativeFailure")});assert(false);}catch(const linaccess::VbaRuntimeError& failure) {assert(failure.number==7001 && failure.source=="NativeRun");}
    assert(application->member("Run",{VbaValue::string("NativeOptional")}).number==9);
    const auto storeRunCode=[&](QString name,QJsonArray actions) {QSqlQuery save(db);save.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('macro',?,?)");save.addBindValue(name);save.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"actions",actions}}).toJson(QJsonDocument::Compact));assert(save.exec());};
    const auto codeAction=[](QString expression) {return QJsonObject{{"action","RunCode"},{"arguments",QJsonArray{expression}}};};
    auto commands=application->member("DoCmd",{}).object;
    storeRunCode("native_run_code",{codeAction("NativeOptional(3)")});
    commands->member("RunMacro",{VbaValue::string("native_run_code")});
    storeRunCode("native_run_nested_code",{QJsonObject{{"action","RunMacro"},{"arguments",QJsonArray{"native_run_code"}}}});
    AccessFormPreview eventCode("run_code_event","Begin Form\nOnLoad =\"native_run_nested_code\"\nBegin Section\nEnd\nEnd",R"VBA(Private Function NativeOptional(value As Long) As Long
Me.Tag=value+70
NativeOptional=value
End Function)VBA",db,&window);eventCode.show();QApplication::processEvents();
    assert(makePreviewFormObject(eventCode)->member("Tag",{}).asText()=="73");
    assert(!eventCode.property("la_bound_event_active").toBool());
    commands->member("RunMacro",{VbaValue::string("native_run_code")});
    assert(makePreviewFormObject(context)->member("Tag",{}).asText()=="12");
    storeRunCode("native_run_text",{codeAction("NativeText(\"a)\"\"b(\")"),codeAction("NativeAdd(NativeOptional(2))")});
    commands->member("RunMacro",{VbaValue::string("native_run_text")});
    assert(application->member("Run",{VbaValue::string("NativeCounter")}).number==43);
    const auto macroFailure=[&](QString name,int expected) {int actual=0;try {(void)commands->member("RunMacro",{VbaValue::string(name.toStdString())});}catch(const linaccess::VbaRuntimeError& failure) {actual=failure.number;}if(actual!=expected) qFatal("RunCode expected %d, received %d",expected,actual);};
    storeRunCode("native_run_sub",{codeAction("NativeSetCounter(99)")});macroFailure("native_run_sub",3251);
    storeRunCode("native_run_private",{codeAction("NativeAdjust(2)")});macroFailure("native_run_private",2517);
    assert(sql.exec("CREATE TABLE run_code_effects(n INTEGER)"));
    storeRunCode("native_run_shape",{QJsonObject{{"action","RunSQL"},{"arguments",QJsonArray{"INSERT INTO run_code_effects VALUES(1)"}}},codeAction("NativeCounter()+NativeCounter()")});macroFailure("native_run_shape",3251);
    assert(sql.exec("SELECT COUNT(*) FROM run_code_effects") && sql.next() && sql.value(0).toInt()==0);sql.finish();
    storeRunCode("native_run_error",{codeAction("NativeFailure()")});
    try {(void)commands->member("RunMacro",{VbaValue::string("native_run_error")});assert(false);}catch(const linaccess::VbaRuntimeError& failure) {assert(failure.number==7001 && failure.source=="NativeRun" && std::string(failure.what()).find("RunCode")!=std::string::npos);}
    assert(application->member("Run",{VbaValue::string("NativeCounter")}).number==43);
    int directRunCode=0;try {(void)commands->member("RunCode",{VbaValue::string("NativeCounter()")});}catch(const linaccess::VbaRuntimeError& failure) {directRunCode=failure.number;}assert(directRunCode==438);
    assert(eventCode.close());
    assert(sql.exec("CREATE TEMP TABLE _la_objects(kind,name,definition)"));int error=0;try {(void)linaccess::standardVbaModuleSources(db);}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==3251 && !sql.exec("SELECT NativeAdd(5)"));assert(sql.exec("DROP TABLE temp._la_objects"));
    const int collision=artifact(db,"vba","NATIVEMATH",body);error=0;try {(void)linaccess::standardVbaModuleSources(db);}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==5 && !sql.exec("SELECT NativeAdd(5)"));sql.prepare("DELETE FROM _la_access_artifacts WHERE id=?");sql.addBindValue(collision);assert(sql.exec());sql.finish();assert(archive()==originalArchive);
    QTimer::singleShot(0,&window,[&] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-module-editor");dialog->findChild<QLineEdit*>("native-module-name")->setText("MacroConditions");dialog->findChild<QPlainTextEdit*>("native-module-source")->setPlainText(QString::fromUtf8(body));QTimer::singleShot(0,&window,[&] {auto* message=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(message);message->accept();});dialog->findChild<QPushButton*>("native-module-save")->click();assert(dialog->isVisible());discardDesignerDraft(dialog);});action(window,"+ Modul")->trigger();assert(archive()==originalArchive);
    error=0;try {(void)linaccess::nativeModuleSource(QJsonObject{{"version",1},{"vba","VERSION 1.0 CLASS\n"}});}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==3251);
    assert(sql.exec("CREATE TABLE editor_module_effects(n INTEGER)"));
    sql.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('module','NativeSupportModule',?)");sql.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"vba","Public Function NativeSupport(value As Long) As Long\nNativeSupport=value*2\nEnd Function"}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();
    sql.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('module','NativeApplicationHolder',?)");sql.addBindValue(QJsonDocument(QJsonObject{{"version",1},{"vba",R"VBA(Public SavedApp As Access.Application
Public Sub SaveModuleApplication()
Set SavedApp=Application
End Sub
Public Function SavedModuleApplication() As Access.Application
Set SavedModuleApplication=SavedApp
End Function
Public Function ModuleApplicationIdentity() As Boolean
ModuleApplicationIdentity=(SavedApp Is Application)
End Function)VBA"}}).toJson(QJsonDocument::Compact));assert(sql.exec());sql.finish();
    open([&](QDialog* dialog) {
        auto* choices=dialog->findChild<QComboBox*>("native-module-procedure");auto* run=dialog->findChild<QPushButton*>("native-module-run");auto* result=dialog->findChild<QTextBrowser*>("native-module-result");auto* editor=dialog->findChild<QPlainTextEdit*>("native-module-source");assert(choices && run && result && editor);
        const auto select=[&](const QString& name) {const int index=choices->findData(name);assert(index>=0);choices->setCurrentIndex(index);};
        bool sawStop=false,sawAssertion=false;
        QTimer debugErrors;debugErrors.setInterval(1);QObject::connect(&debugErrors,&QTimer::timeout,dialog,[&] {auto* debugger=dialog->findChild<QDialog*>("native-module-debugger");if(!debugger || !debugger->isVisible()) return;
            if(auto* status=debugger->findChild<QLabel*>("native-debugger-status")) {
                if(status->text().startsWith("Stop-Anweisung") || status->text().startsWith("Debug.Assert")) {
                    auto* locals=debugger->findChild<QTreeWidget*>("native-debugger-locals");assert(locals);bool found=false;
                    for(int i=0;i<locals->topLevelItemCount();++i) if(locals->topLevelItem(i)->text(0)=="n") {assert(locals->topLevelItem(i)->text(3)=="17");found=true;}assert(found);
                    sawStop|=status->text().startsWith("Stop-Anweisung");sawAssertion|=status->text().startsWith("Debug.Assert");
                }
            }
            if(auto* resume=debugger->findChild<QPushButton*>("native-debugger-continue");resume && resume->isEnabled()) resume->click();else if(auto* close=debugger->findChild<QPushButton*>("native-debugger-close");close && close->isEnabled()) close->click();});debugErrors.start();
        select("NativeExecute");QApplication::setActiveWindow(dialog);dialog->activateWindow();editor->setFocus();QApplication::processEvents();QTest::keyClick(editor,Qt::Key_F5);QApplication::processEvents();assert(result->toPlainText().startsWith("Prozedur ausgeführt."));
        assert(sql.exec("SELECT n FROM editor_module_effects") && sql.next() && sql.value(0).toInt()==22 && !sql.next());sql.finish();
        assert(sql.exec("SAVEPOINT native_halt_probe"));select("NativeHaltProbe");run->click();
        assert(sawStop && sawAssertion && result->toPlainText().startsWith("Prozedur ausgeführt."));
        assert(sql.exec("SELECT COUNT(*) FROM editor_module_effects WHERE n=18") && sql.next() && sql.value(0).toInt()==1);sql.finish();
        assert(sql.exec("ROLLBACK TO native_halt_probe") && sql.exec("RELEASE native_halt_probe"));
        assert(application->member("Run",{VbaValue::string("NativeCounter")}).number==44);
        select("NativeCounter");run->click();assert(result->toPlainText().contains("Rückgabewert: 44"));
        select("NativeApplicationEval");run->click();assert(result->toPlainText().contains("Rückgabewert: 7"));
        select("NativeApplicationObjectArg");run->click();assert(result->toPlainText().contains("Rückgabewert: 22"));
        select("NativeRecursive");run->click();assert(result->toPlainText().startsWith("Fehler 28"));
        select("NativeKeepApplication");run->click();assert(result->toPlainText().startsWith("Prozedur ausgeführt."));
        select("NativePrompt");QTimer promptAnswer;promptAnswer.setInterval(1);QObject::connect(&promptAnswer,&QTimer::timeout,dialog,[] {if(auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget())) box->button(QMessageBox::Yes)->click();});promptAnswer.start();run->click();promptAnswer.stop();assert(result->toPlainText().contains("Rückgabewert: 6"));
        select("NativeAdd");run->click();assert(result->toPlainText().startsWith("Fehler 450"));
        select("NativeInvalidContext");run->click();assert(result->toPlainText().startsWith("Fehler 438"));
        select("NativePreflight");run->click();assert(result->toPlainText().startsWith("Fehler 3251"));
        assert(sql.exec("SELECT COUNT(*) FROM editor_module_effects") && sql.next() && sql.value(0).toInt()==1);sql.finish();
        editor->appendPlainText("'unsaved");assert(!run->isEnabled());dialog->findChild<QPushButton*>("native-module-analyze")->click();select("NativeExecute");run->click();assert(result->toPlainText().startsWith("Fehler 3251"));
        assert(application->member("Run",{VbaValue::string("NativeCounter")}).number==44);debugErrors.stop();discardDesignerDraft(dialog);
    });
    const auto heldApplication=application->member("Run",{VbaValue::string("SavedModuleApplication")}).object;assert(heldApplication);
    assert(heldApplication->member("Run",{VbaValue::string("NativeOptional"),VbaValue::longInteger(8)}).number==8);
    assert(heldApplication->member("Run",{VbaValue::string("ModuleApplicationIdentity")}).truthy());
    try {(void)heldApplication->member("Run",{VbaValue::string("NativeFailure")});assert(false);}catch(const linaccess::VbaRuntimeError& failure) {assert(failure.number==7001 && failure.source=="NativeRun");}
    const auto generation=window.property("la_project_generation");window.setProperty("la_project_generation",generation.toULongLong()+1);int staleApplication=0;try {(void)heldApplication->member("Run",{VbaValue::string("NativeOptional")});}catch(const linaccess::VbaRuntimeError& failure) {staleApplication=failure.number;}assert(staleApplication==3420);window.setProperty("la_project_generation",generation);
    assert(sql.exec("DELETE FROM _la_objects WHERE kind='module' AND name='NativeApplicationHolder'"));
    assert(sql.exec("DELETE FROM _la_objects WHERE kind='module' AND name='NativeSupportModule'"));
    open([&](QDialog* dialog) {QTimer::singleShot(0,&window,[&] {auto* message=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(message);message->button(QMessageBox::Yes)->click();});dialog->findChild<QPushButton*>("native-module-delete")->click();});
    assert(modules->member("Count",{}).number==baseline && !descriptor->member("IsLoaded",{}).truthy() && archive()==originalArchive);assert(!prepared.exec());assert(context.close());
}

void testEditableControlFormats(MainWindow& window,QSqlDatabase db) {
    using linaccess::VbaValue;
    auto database=linaccess::makeDaoDatabase(db);auto table=database->member("CreateTableDef",{VbaValue::string("format_edit")}).object;
    for(const auto& [name,type]:std::vector<std::pair<const char*,int>>{{"id",4},{"amount",7},{"label",10},{"moment",8}}) table->member("Fields",{}).object->member("Append",{table->member("CreateField",{VbaValue::string(name),VbaValue::integer(type),VbaValue::longInteger(type==10 ? 255 : 0)})});
    database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
    database->member("Execute",{VbaValue::string("INSERT INTO format_edit VALUES(1,0.12345678901234567,'before',#2003-12-31 18:05:06#)")});
    database->member("Execute",{VbaValue::string("INSERT INTO format_edit VALUES(2,2.5,'second',#2004-02-29 00:00:00#)")});
    QSqlQuery sql(db);assert(sql.exec("CREATE TABLE format_events(kind TEXT)"));
    assert(sql.exec("SELECT amount FROM format_edit WHERE id=1") && sql.next());const double initial=sql.value(0).toDouble();sql.finish();
    const QByteArray source=R"FORM(Begin Form
RecordSource ="format_edit"
Width =7000
Begin Section
Height =2000
Begin TextBox
Name ="Amount"
ControlSource ="amount"
Format ="0.00"
OnChange ="[Event Procedure]"
BeforeUpdate ="[Event Procedure]"
AfterUpdate ="[Event Procedure]"
Width =3000
Height =300
End
Begin TextBox
Name ="Duplicate"
ControlSource ="amount"
Format ="0.0000"
Top =400
Width =3000
Height =300
End
Begin TextBox
Name ="Label"
ControlSource ="label"
Format =">"
Top =800
Width =3000
Height =300
End
Begin TextBox
Name ="Moment"
ControlSource ="moment"
Format ="yyyy-mm-dd"
Top =1200
Width =3000
Height =300
End
End
End
)FORM";
    const QByteArray code=R"VBA(Private Sub Amount_Change()
CurrentDb.Execute "INSERT INTO format_events VALUES('change')"
End Sub
Private Sub Amount_BeforeUpdate(Cancel As Integer)
If Me!Amount<0 Then Cancel=True
End Sub
Private Sub Amount_AfterUpdate()
Me!Amount.Format="0.00"
End Sub
Sub Store()
DoCmd.RunCommand acCmdSaveRecord
End Sub
Sub FindDateSecond()
Me!Moment.SetFocus
DoCmd.FindRecord FindWhat:="2004-02-29",Match:=1,Search:=2,SearchAsFormatted:=True,OnlyCurrentField:=-1,FindFirst:=True
End Sub
Sub FindAllFormatted()
DoCmd.FindRecord "MIXED",1,True,2,True,0,True
End Sub
Sub FindDuplicateFormatted()
Me!Duplicate.SetFocus
DoCmd.FindRecord "0.1235",1,False,2,True,-1,True
End Sub
Sub FindAllRawLabel()
Me!Amount.SetFocus
DoCmd.FindRecord "mixed",1,True,2,False,0,True
End Sub
Sub FindAllRawNumber()
Me!Label.SetFocus
DoCmd.FindRecord 2.5,1,False,2,False,0,True
End Sub
Sub FindAllRawDate()
Me!Label.SetFocus
DoCmd.FindRecord CDate("2003-12-31 18:05:06"),1,False,2,False,0,True
End Sub
Sub FindWildcardLabel()
Me!Label.SetFocus
DoCmd.FindRecord "m[!a]x??",1,False,2,False,-1,True
End Sub
Sub InvalidWildcardLabel()
Me!Label.SetFocus
DoCmd.FindRecord "[",1,False,2,False,-1,True
End Sub
Sub OpenSearch()
Me!Moment.SetFocus
DoCmd.RunCommand acCmdFind
End Sub
Sub FindLabelPlainWhenMasked()
Me!Label.SetFocus
DoCmd.FindRecord "mixed",1,False,2,True,-1,True
End Sub
Sub OpenLabelSearch()
Me!Label.SetFocus
DoCmd.RunCommand acCmdFind
End Sub


)VBA";
    AccessFormPreview form("editable formatted controls",source,code,db,&window);
    auto root=makePreviewFormObject(form);auto controls=root->member("Controls",{}).object;auto amount=controls->item("Amount").object;
    auto* input=form.findChild<QLineEdit*>("access-control-Amount");auto* duplicate=form.findChild<QLineEdit*>("access-control-Duplicate");auto* label=form.findChild<QLineEdit*>("access-control-Label");auto* moment=form.findChild<QLineEdit*>("access-control-Moment");assert(input && duplicate && label && moment);
    assert(input->text()==QLocale().toString(0.12,'f',2) && label->text()=="BEFORE" && moment->text()=="2003-12-31");
    assert(amount->scalarValue().number==initial && controls->item("Label").object->scalarValue().asText()=="before" && controls->item("Moment").object->scalarValue().kind==VbaValue::Kind::Date);
    form.show();QApplication::setActiveWindow(&form);input->setFocus();QApplication::processEvents();
    assert(input->hasFocus() && input->text()==QString::number(initial,'g',std::numeric_limits<double>::max_digits10));
    label->setFocus();QApplication::processEvents();assert(input->text()==QLocale().toString(0.12,'f',2) && label->text()=="before");
    moment->setFocus();QApplication::processEvents();assert(moment->text()=="2003-12-31 18:05:06");label->setFocus();QApplication::processEvents();
    assert(moment->text()=="2003-12-31" && !root->member("Dirty",{}).truthy());
    assert(sql.exec("SELECT COUNT(*) FROM format_events") && sql.next() && sql.value(0).toInt()==0);sql.finish();
    input->setFocus();input->selectAll();QTest::keyClicks(input,"-1");label->setFocus();QApplication::processEvents();
    assert(input->hasFocus() && input->text()=="-1" && amount->scalarValue().number==initial);
    int rejected=0;try {amount->assign("Format",VbaValue::string("0.000"));}catch(const linaccess::VbaRuntimeError& failure) {rejected=failure.number;}assert(rejected==3251 && input->text()=="-1");
    amount->member("Undo",{});assert(!root->member("Dirty",{}).truthy() && amount->scalarValue().number==initial);
    input->selectAll();QTest::keyClicks(input,"0.1234");label->setFocus();QApplication::processEvents();
    assert(!input->hasFocus() && input->text()==QLocale().toString(0.12,'f',2) && duplicate->text()==QLocale().toString(0.1234,'f',4) && amount->scalarValue().number==0.1234);
    assert(sql.exec("SELECT amount FROM format_edit WHERE id=1") && sql.next() && sql.value(0).toDouble()==initial);sql.finish();
    std::vector<VbaValue> arguments;auto stored=form.executeProcedure("Store",arguments);if(stored.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Formatted save "<<stored.errorNumber<<" "<<stored.explanation<<"\n";assert(stored.status==linaccess::VbaExecutionStatus::Completed);
    assert(sql.exec("SELECT amount,moment FROM format_edit WHERE id=1") && sql.next() && sql.value(0).toDouble()==0.1234 && sql.value(1).toString()=="2003-12-31 18:05:06");sql.finish();
    for(const double next:{0.12345,0.12346}) {
        amount->assign("Value",VbaValue::numeric(next));assert(root->member("Dirty",{}).truthy() && amount->scalarValue().number==next);
        assert(form.executeProcedure("Store",arguments).status==linaccess::VbaExecutionStatus::Completed);
        assert(sql.exec("SELECT amount FROM format_edit WHERE id=1") && sql.next() && sql.value(0).toDouble()==next);sql.finish();
    }
    label->setFocus();label->selectAll();QTest::keyClicks(label,"mixed");moment->setFocus();QApplication::processEvents();
    assert(label->text()=="MIXED" && controls->item("Label").object->scalarValue().asText()=="mixed");
    assert(form.executeProcedure("Store",arguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(sql.exec("SELECT label,moment FROM format_edit WHERE id=1") && sql.next() && sql.value(0).toString()=="mixed" && sql.value(1).toString()=="2003-12-31 18:05:06");sql.finish();
    assert(form.executeProcedure("FindDateSecond",arguments).status==linaccess::VbaExecutionStatus::Completed && root->member("CurrentRecord",{}).number==2);
    assert(form.executeProcedure("FindAllRawLabel",arguments).status==linaccess::VbaExecutionStatus::Completed && root->member("CurrentRecord",{}).number==1);
    assert(form.executeProcedure("FindAllRawNumber",arguments).status==linaccess::VbaExecutionStatus::Completed && root->member("CurrentRecord",{}).number==2);
    assert(form.executeProcedure("FindAllRawDate",arguments).status==linaccess::VbaExecutionStatus::Completed && root->member("CurrentRecord",{}).number==1);
    assert(form.executeProcedure("FindDateSecond",arguments).status==linaccess::VbaExecutionStatus::Completed && root->member("CurrentRecord",{}).number==2);
    assert(form.executeProcedure("FindWildcardLabel",arguments).status==linaccess::VbaExecutionStatus::Completed && root->member("CurrentRecord",{}).number==1);
    assert(form.executeProcedure("InvalidWildcardLabel",arguments).errorNumber==93 && root->member("CurrentRecord",{}).number==1);
    assert(form.executeProcedure("FindDateSecond",arguments).status==linaccess::VbaExecutionStatus::Completed && root->member("CurrentRecord",{}).number==2);
    assert(form.executeProcedure("FindAllFormatted",arguments).status==linaccess::VbaExecutionStatus::Completed && root->member("CurrentRecord",{}).number==1);
    assert(form.executeProcedure("FindDateSecond",arguments).status==linaccess::VbaExecutionStatus::Completed && root->member("CurrentRecord",{}).number==2);
    assert(form.executeProcedure("FindDuplicateFormatted",arguments).status==linaccess::VbaExecutionStatus::Completed && root->member("CurrentRecord",{}).number==1);
    assert(form.executeProcedure("FindDateSecond",arguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(form.executeProcedure("OpenSearch",arguments).status==linaccess::VbaExecutionStatus::Completed);auto* search=form.findChild<QDialog*>("access-find-dialog");assert(search);
    search->findChild<QCheckBox*>("access-find-formatted")->setChecked(true);search->findChild<QCheckBox*>("access-find-wildcards")->setChecked(true);search->findChild<QLineEdit*>("access-find-text")->setText("2003-##-##");search->findChild<QComboBox*>("access-find-match")->setCurrentIndex(1);search->findChild<QPushButton*>("access-find-next")->click();
    assert(root->member("CurrentRecord",{}).number==1 && search->findChild<QLabel*>("access-find-result")->text().contains("gefunden"));search->reject();
    assert(sql.exec("SELECT label,moment FROM format_edit WHERE id=1") && sql.next() && sql.value(0).toString()=="mixed" && sql.value(1).toString()=="2003-12-31 18:05:06");sql.finish();
    assert(form.executeProcedure("FindDateSecond",arguments).status==linaccess::VbaExecutionStatus::Completed && root->member("CurrentRecord",{}).number==2);
    controls->item("Label").object->assign("InputMask",VbaValue::string("Password"));
    assert(form.executeProcedure("FindLabelPlainWhenMasked",arguments).status==linaccess::VbaExecutionStatus::Completed && root->member("CurrentRecord",{}).number==2);
    assert(form.executeProcedure("OpenLabelSearch",arguments).status==linaccess::VbaExecutionStatus::Completed);search=nullptr;for(auto* candidate:form.findChildren<QDialog*>("access-find-dialog")) if(candidate->isVisible()) search=candidate;assert(search);
    search->findChild<QCheckBox*>("access-find-formatted")->setChecked(true);search->findChild<QLineEdit*>("access-find-text")->setText("*****");search->findChild<QComboBox*>("access-find-match")->setCurrentIndex(1);search->findChild<QPushButton*>("access-find-next")->click();
    assert(root->member("CurrentRecord",{}).number==1 && controls->item("Label").object->scalarValue().asText()=="mixed");search->reject();
    controls->item("Label").object->assign("InputMask",VbaValue::string(""));
    assert(form.close());
    linaccess::AccessTableModel records(nullptr,db);records.setTable("format_edit");records.setEditStrategy(QSqlTableModel::OnManualSubmit);assert(records.select());
    linaccess::AccessTableView sheet;sheet.setModel(&records);sheet.setCurrentIndex(records.index(1,2));
    linaccess::NativeTableFindArguments find{"m[!a]x??",2,1,false,1,2};find.wildcards=true;
    assert(sheet.findText(find)==1 && sheet.currentIndex().row()==0 && !records.isDirty());
    find.text="*";find.wildcards=false;assert(sheet.findText(find)==0);find.wildcards=true;assert(sheet.findText(find)==1);
    find.text="[";assert(sheet.findText(find)==-1 && records.lastError().nativeErrorCode()=="93");
    find.text="s*c?nd";assert(sheet.findText(find)==1 && sheet.currentIndex().row()==1);
    assert(sheet.openFindDialog());auto* dialog=sheet.findChild<QDialog*>("native-table-find-dialog");assert(dialog);dialog->findChild<QCheckBox*>("native-table-find-wildcards")->setChecked(true);dialog->findChild<QLineEdit*>("native-table-find-text")->setText("M?XED");dialog->findChild<QComboBox*>("native-table-find-match")->setCurrentIndex(1);dialog->findChild<QPushButton*>("native-table-find-next")->click();assert(sheet.currentIndex().row()==0);dialog->reject();
    linaccess::AccessQueryModel results;results.execute(db,"SELECT label FROM format_edit ORDER BY id");linaccess::NativeQueryView query;query.setModel(&results);query.setCurrentIndex(results.index(1,0));find.column=0;find.text="m[!a]x??";assert(query.findText(find)==1 && query.currentIndex().row()==0);
    find.text=QString(16385,'*');bool bounded=false;try{query.findText(find);}catch(const linaccess::VbaRuntimeError& error){bounded=error.number==3251;}assert(bounded);

}

static void exerciseExactCurrencyGrid() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","exact-currency-grid");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE exact_money(v CURRENCY_TICKS)"));assert(sql.exec("INSERT INTO exact_money VALUES(9223372036854775807),(-9223372036854775808)"));sql.finish();
    AccessTableModel source(nullptr,db);source.setEditStrategy(QSqlTableModel::OnManualSubmit);source.setTable("exact_money");assert(source.select());AccessTableView sheet;sheet.setModel(&source);sheet.setCurrentIndex(source.index(0,0));sheet.selectionModel()->select(source.index(0,0),QItemSelectionModel::ClearAndSelect);
    assert(source.index(0,0).data(Qt::EditRole).toString()=="922337203685477.5807" && sheet.copySelection() && QApplication::clipboard()->text()=="922337203685477.5807");
    sheet.setCurrentIndex(source.index(1,0));sheet.selectionModel()->select(source.index(1,0),QItemSelectionModel::ClearAndSelect);assert(sheet.pasteSelection() && source.index(1,0).data().toString()=="922337203685477.5807");assert(source.undoBlock() && source.index(1,0).data().toString()=="-922337203685477.5808");assert(source.redoBlock() && source.index(1,0).data().toString()=="922337203685477.5807");source.revertAll();
    sheet.resize(400,150);sheet.show();sheet.edit(source.index(0,0));QApplication::processEvents();auto* editor=sheet.findChild<QLineEdit*>();assert(editor && editor->text()=="922337203685477.5807");editor->setText("922337203685477.5806");QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();assert(source.index(0,0).data().toString()=="922337203685477.5806" && source.submitTransactionally());
    assert(sql.exec("SELECT v FROM exact_money WHERE v>0") && sql.next() && sql.value(0).toLongLong()==std::numeric_limits<qint64>::max()-1);sql.finish();
    assert(!source.setData(source.index(0,0),QString("922337203685477.5808")) && !source.isDirty());
    QApplication::clipboard()->setText("1.23455");sheet.setCurrentIndex(source.index(0,0));sheet.selectionModel()->select(source.index(0,0),QItemSelectionModel::ClearAndSelect);assert(sheet.pasteSelection() && source.index(0,0).data().toString()=="1.2346");assert(source.undoBlock() && source.redoBlock() && source.index(0,0).data().toString()=="1.2346" && source.submitTransactionally());
    sheet.setCurrentIndex(source.index(0,0));sheet.selectionModel()->select(source.index(0,0),QItemSelectionModel::ClearAndSelect);assert(sheet.clearSelectedCells() && source.submitTransactionally());assert(sql.exec("SELECT COUNT(*) FROM exact_money WHERE v IS NULL") && sql.next() && sql.value(0).toInt()==1);sql.finish();assert(sheet.close());
}

static void exerciseRegionalExactGridInput() {
    using namespace linaccess;
    const auto previousLocale=QLocale();QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    auto db=QSqlDatabase::addDatabase("QSQLITE","regional-exact-grid");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE regional_money(id INTEGER PRIMARY KEY, ticks CURRENCY_TICKS, real_value CURRENCY_REAL)"));
    assert(sql.exec("INSERT INTO regional_money VALUES(1,9007199254740993,1.25)"));sql.finish();
    {
        AccessTableModel model(nullptr,db);model.setTable("regional_money");model.setEditStrategy(QSqlTableModel::OnManualSubmit);assert(model.select());
        AccessTableView view;view.setModel(&model);view.setItemDelegate(new AccessTableDelegate(&view));view.resize(500,150);view.show();QApplication::setActiveWindow(&view);
        const int ticks=model.fieldIndex("ticks"),real=model.fieldIndex("real_value");
        const auto select=[&](int column){view.setCurrentIndex(model.index(0,column));view.selectionModel()->select(view.currentIndex(),QItemSelectionModel::ClearAndSelect);view.setFocus();QApplication::processEvents();};
        select(ticks);QTest::keyClick(&view,Qt::Key_F2);QApplication::processEvents();auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&view.isAncestorOf(editor));editor->selectAll();QTest::keyClicks(editor,"900719925474,0995");QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();
        assert(model.isDirty()&&model.submitTransactionally());assert(sql.exec("SELECT ticks FROM regional_money")&&sql.next()&&sql.value(0).toLongLong()==9007199254740995LL);sql.finish();
        select(ticks);assert(view.copySelection()&&QApplication::clipboard()->text()=="900719925474.0995");
        QApplication::clipboard()->setText("-922337203685477,5808");assert(view.pasteSelection()&&model.undoBlock()&&model.redoBlock()&&model.submitTransactionally());
        assert(sql.exec("SELECT ticks FROM regional_money")&&sql.next()&&sql.value(0).toLongLong()==std::numeric_limits<qint64>::min());sql.finish();
        assert(!model.setData(model.index(0,ticks),QString("922337203685477,5808"),Qt::EditRole)&&!model.isDirty());
        assert(!model.setData(model.index(0,ticks),QString("1.234,56"),Qt::EditRole)&&!model.isDirty());
        assert(model.setData(model.index(0,ticks),QString("1.2345"),Qt::EditRole)&&model.submitTransactionally());
        assert(model.setData(model.index(0,real),QString("12,3456"),Qt::EditRole)&&model.submitTransactionally());
        assert(sql.exec("SELECT ticks,real_value FROM regional_money")&&sql.next()&&sql.value(0).toLongLong()==12345&&qtFieldValue(sql.value(1),"CURRENCY_REAL").currencyUnits==123456);sql.finish();
        assert(view.close());
    }
    assert(sql.exec("CREATE TABLE _la_import_log(source_file,kind,name,status,details)"));sql.finish();
    const auto schema=parseMdbSchema("CREATE TABLE `regional_decimal`\n(\n`v` NUMERIC(28,4)\n);\n");
    importAccessTable(db,"technical-regional-decimal","regional_decimal",schema,parseCsvDetailed("v\n9007199254740993.0001\n"));
    {
        AccessTableModel model(nullptr,db);model.setTable("regional_decimal");model.setEditStrategy(QSqlTableModel::OnManualSubmit);assert(model.select());
        assert(model.setData(model.index(0,0),QString("9007199254740993,0002"),Qt::EditRole)&&model.submitTransactionally());
        assert(sql.exec("SELECT v FROM regional_decimal")&&sql.next()&&qtFieldValue(sql.value(0),"DECIMAL_EXACT").asText()=="9007199254740993.0002");sql.finish();
        assert(!model.setData(model.index(0,0),QString("9007199254740993,00021"),Qt::EditRole)&&!model.isDirty());
    }
    assert(sql.exec("CREATE TABLE regional_floats(id INTEGER PRIMARY KEY, s SINGLE_REAL, d DOUBLE, note TEXT)"));
    assert(sql.exec("INSERT INTO regional_floats VALUES(1,1.25,1.5,'original')"));sql.finish();
    {
        AccessTableModel model(nullptr,db);model.setTable("regional_floats");model.setEditStrategy(QSqlTableModel::OnManualSubmit);assert(model.select());
        AccessTableView view;view.setModel(&model);view.setItemDelegate(new AccessTableDelegate(&view));view.resize(600,150);view.show();QApplication::setActiveWindow(&view);
        const int small=model.fieldIndex("s"),wide=model.fieldIndex("d"),note=model.fieldIndex("note");
        const auto select=[&](int column){view.setCurrentIndex(model.index(0,column));view.selectionModel()->select(view.currentIndex(),QItemSelectionModel::ClearAndSelect);view.setFocus();QApplication::processEvents();};
        select(small);QTest::keyClick(&view,Qt::Key_F2);QApplication::processEvents();auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&view.isAncestorOf(editor));
        editor->selectAll();QTest::keyClicks(editor,"1,00000011920928955078125");QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();
        const double single=static_cast<double>(static_cast<float>(1.00000011920928955078125));
        assert(model.isDirty()&&model.submitTransactionally());
        assert(sql.exec("SELECT s FROM regional_floats")&&sql.next()&&sql.value(0).toDouble()==single);sql.finish();
        select(small);assert(view.copySelection());bool ok=false;assert(QApplication::clipboard()->text().toDouble(&ok)==single&&ok);
        select(wide);QApplication::clipboard()->setText("1234567890,1234567");assert(view.pasteSelection()&&model.undoBlock()&&model.redoBlock()&&model.submitTransactionally());
        assert(sql.exec("SELECT d FROM regional_floats")&&sql.next()&&sql.value(0).toDouble()==1234567890.1234567);sql.finish();
        assert(!model.setData(model.index(0,small),QString("3.5e38"),Qt::EditRole)&&!model.isDirty());
        assert(!model.setData(model.index(0,wide),QString("1e309"),Qt::EditRole)&&!model.isDirty());
        assert(!model.setData(model.index(0,wide),QString("1.234,56"),Qt::EditRole)&&!model.isDirty());
        assert(model.setData(model.index(0,note),QString("1,23"),Qt::EditRole)&&model.submitTransactionally());
        assert(model.setData(model.index(0,wide),QString(),Qt::EditRole)&&model.submitTransactionally());
        assert(sql.exec("SELECT s,d,note FROM regional_floats")&&sql.next()&&sql.value(0).toDouble()==single&&sql.value(1).isNull()&&sql.value(2).toString()=="1,23");sql.finish();
        QLocale::setDefault(QLocale(QLocale::English,QLocale::UnitedStates));
        assert(!model.setData(model.index(0,wide),QString("1,25"),Qt::EditRole)&&!model.isDirty());
        assert(model.setData(model.index(0,wide),QString("1.25"),Qt::EditRole)&&model.submitTransactionally());
        assert(sql.exec("SELECT d FROM regional_floats")&&sql.next()&&sql.value(0).toDouble()==1.25);sql.finish();
        assert(view.close());
    }
    QApplication::clipboard()->clear();db.close();QLocale::setDefault(previousLocale);
}

static void exerciseExactDecimalDefaultForm() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","decimal-default-form");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);assert(sql.exec("CREATE TABLE _la_import_log(source_file,kind,name,status,details)"));sql.finish();
    const auto schema=parseMdbSchema("CREATE TABLE `decimal_default_form`\n(\n`v` NUMERIC(28,4) DEFAULT 9007199254740993.0001\n);\n");importAccessTable(db,"technical-default-form","decimal_default_form",schema,parseCsvDetailed("v\n"));
    const QByteArray layout("Begin Form\nRecordSource =\"decimal_default_form\"\nBegin Section\nBegin TextBox\nName =\"Value\"\nControlSource =\"v\"\nWidth =2400\nHeight =300\nEnd\nEnd\nEnd");
    AccessFormPreview form("DecimalDefaultForm",layout,{},db);form.show();QApplication::processEvents();auto root=makePreviewFormObject(form);assert(root->member("NewRecord",{}).truthy() && !root->member("Dirty",{}).truthy() && root->member("Controls",{VbaValue::string("Value")}).object->scalarValue().asText()=="9007199254740993.0001");
    assert(sql.exec("SELECT COUNT(*) FROM decimal_default_form") && sql.next() && sql.value(0).toInt()==0);sql.finish();assert(form.close());
}

static void exerciseNativeDecimalClipboard() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","decimal-grid-clipboard");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);assert(sql.exec("CREATE TABLE _la_import_log(source_file,kind,name,status,details)"));sql.finish();
    const auto schema=parseMdbSchema("CREATE TABLE `decimal_copy_probe`\n(\n`v` NUMERIC(28,4)\n);\n");importAccessTable(db,"technical-decimal","decimal_copy_probe",schema,parseCsvDetailed("v\n9007199254740993.0001\n"));
    assert(sql.exec("CREATE TABLE decimal_text_destination(value TEXT)"));assert(sql.exec("INSERT INTO decimal_text_destination VALUES('')"));sql.finish();
    {
        AccessTableModel source(nullptr,db);source.setEditStrategy(QSqlTableModel::OnManualSubmit);source.setTable("decimal_copy_probe");assert(source.select());AccessTableView sourceView;sourceView.setModel(&source);sourceView.setCurrentIndex(source.index(0,0));sourceView.selectionModel()->select(source.index(0,0),QItemSelectionModel::ClearAndSelect);assert((source.flags(source.index(0,0))&Qt::ItemIsEditable) && sourceView.copySelection() && QApplication::clipboard()->text()=="9007199254740993.0001");
        NativeTableFindArguments exactFind;exactFind.text="9007199254740993.0001";exactFind.column=0;exactFind.origin=1;exactFind.mode=1;exactFind.value=decimalLiteral("9007199254740993.0001");
        assert(nativeFindEqual(nativeFindValueFromPayload(nativeFindValuePayload(*exactFind.value)),*exactFind.value));assert(sourceView.findText(exactFind)==1);exactFind.value=decimalLiteral("9007199254740993.0002");assert(sourceView.findText(exactFind)==0);
        AccessQueryModel decimalResults;decimalResults.execute(db,"SELECT v FROM decimal_copy_probe");NativeQueryView decimalQuery;decimalQuery.setModel(&decimalResults);exactFind.value=decimalLiteral("9007199254740993.0001");assert(decimalQuery.findText(exactFind)==1);exactFind.value.reset();exactFind.formatted=true;assert(decimalQuery.findText(exactFind)==1);
        AccessTableModel target(nullptr,db);target.setEditStrategy(QSqlTableModel::OnManualSubmit);target.setTable("decimal_text_destination");assert(target.select());AccessTableView targetView;targetView.setModel(&target);targetView.setCurrentIndex(target.index(0,0));assert(targetView.pasteSelection() && target.index(0,0).data().toString()=="9007199254740993.0001" && target.submitAll());
        assert(sql.exec("SELECT value,typeof(value) FROM decimal_text_destination") && sql.next() && sql.value(0).toString()=="9007199254740993.0001" && sql.value(1).toString()=="text");sql.finish();
        sourceView.resize(400,150);sourceView.show();sourceView.edit(source.index(0,0));QCoreApplication::processEvents();auto* decimalEditor=sourceView.findChild<QLineEdit*>();assert(decimalEditor && decimalEditor->text()=="9007199254740993.0001");decimalEditor->setText("9007199254740994.0001");QTest::keyClick(decimalEditor,Qt::Key_Return);QCoreApplication::processEvents();assert(source.index(0,0).data().toString()=="9007199254740994.0001" && source.isDirty());assert(source.undoPendingRecord(0) && !source.isDirty() && source.index(0,0).data().toString()=="9007199254740993.0001");
        QApplication::clipboard()->setText("9007199254740994.0001");assert(sourceView.pasteSelection() && source.canUndoBlock() && source.undoBlock() && source.index(0,0).data().toString()=="9007199254740993.0001");assert(source.redoBlock() && source.index(0,0).data().toString()=="9007199254740994.0001" && source.submitTransactionally());
        assert(!source.setData(source.index(0,0),QString("1.00001")) && !source.isDirty() && source.index(0,0).data().toString()=="9007199254740994.0001");
        sourceView.setCurrentIndex(source.index(0,0));sourceView.selectionModel()->select(source.index(0,0),QItemSelectionModel::ClearAndSelect);assert(sourceView.clearSelectedCells() && source.index(0,0).data(Qt::EditRole).isNull() && source.submitTransactionally());assert(sql.exec("SELECT v FROM decimal_copy_probe") && sql.next() && sql.value(0).isNull());sql.finish();sourceView.close();
    }
    {
        const QByteArray layout("Version =20\nBegin Form\nRecordSource =\"decimal_copy_probe\"\nWidth =3000\nBegin Section\nHeight =600\nBegin TextBox\nName =\"Value\"\nControlSource =\"v\"\nWidth =2400\nHeight =300\nEnd\nEnd\nEnd");
        AccessFormPreview form("DecimalForm",layout,{},db);form.show();QApplication::processEvents();auto root=makePreviewFormObject(form);auto value=root->member("Controls",{VbaValue::string("Value")}).object;
        value->assign("Value",VbaValue::string("9007199254740993.0001"));assert(value->scalarValue().asText()=="9007199254740993.0001");root->assign("Dirty",VbaValue::logical(false));
        assert(sql.exec("SELECT v FROM decimal_copy_probe") && sql.next() && qtFieldValue(sql.value(0),"DECIMAL_EXACT").asText()=="9007199254740993.0001");sql.finish();
        auto* field=form.findChild<QLineEdit*>("access-control-Value");assert(field);field->setFocus();QApplication::processEvents();makePreviewApplicationObject(form)->member("DoCmd",{}).object->member("FindRecord",{decimalLiteral("9007199254740993.0001")});
        const auto count=[&] {return root->member("Recordset",{}).object->member("RecordCount",{}).asNumber();};
        root->assign("Filter",VbaValue::string("[v] > CDec(\"9007199254740993.0002\")"));root->assign("FilterOn",VbaValue::logical(true));assert(count()==0);root->assign("FilterOn",VbaValue::logical(false));assert(count()==1);
        root->assign("Filter",VbaValue::string("[v] = CDec(\"9007199254740993.0001\")"));root->assign("FilterOn",VbaValue::logical(true));assert(count()==1);root->assign("FilterOn",VbaValue::logical(false));
        auto first=root->member("RecordsetClone",{}).object;first->member("MoveFirst",{});root->assign("Bookmark",first->member("Bookmark",{}));
        field->setFocus();QTest::keyClick(field,Qt::Key_A,Qt::ControlModifier);QTest::keyClicks(field,"9007199254740993.00010");root->assign("Dirty",VbaValue::logical(false));assert(value->scalarValue().asText()=="9007199254740993.0001" && nativeFindEqual(nativeFindInput("9007199254740993.00010","DECIMAL_EXACT"),value->scalarValue()));
        int error=0;try {value->assign("Value",VbaValue::string("1.00001"));}catch(const VbaRuntimeError& failure) {error=failure.number;}assert(error==6 && !root->member("Dirty",{}).boolean && value->scalarValue().asText()=="9007199254740993.0001");
        value->assign("Value",VbaValue{});root->assign("Dirty",VbaValue::logical(false));assert(sql.exec("SELECT v FROM decimal_copy_probe") && sql.next() && sql.value(0).isNull());sql.finish();assert(form.close());
    }
    QApplication::clipboard()->clear();sql.clear();db.close();
}

static void exercisePhysicalFormIdentity() {
    using namespace linaccess;
    auto db=QSqlDatabase::addDatabase("QSQLITE","physical-form-identity");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE form_identity_probe(rowid INTEGER,__la_rowid INTEGER,v TEXT)"));assert(sql.exec("INSERT INTO form_identity_probe VALUES(7,91,'first'),(7,91,'second')"));sql.finish();
    const QByteArray layout("Begin Form\nRecordSource =\"form_identity_probe\"\nWidth =3000\nBegin Section\nHeight =600\nBegin TextBox\nName =\"Value\"\nControlSource =\"v\"\nWidth =2400\nHeight =300\nEnd\nEnd\nEnd");
    {
        AccessFormPreview form("PhysicalIdentity",layout,{},db);form.show();QApplication::processEvents();assert(form.hasDataSource());auto root=makePreviewFormObject(form);auto value=root->member("Controls",{VbaValue::string("Value")}).object;
        value->assign("Value",VbaValue::string("changed"));root->assign("Dirty",VbaValue::logical(false));
        assert(sql.exec("SELECT v FROM form_identity_probe ORDER BY _rowid_") && sql.next() && sql.value(0).toString()=="changed" && sql.next() && sql.value(0).toString()=="second");sql.finish();
        QTimer::singleShot(0,[] {auto* dialog=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="access-delete-confirm");dialog->done(QMessageBox::Yes);});makePreviewApplicationObject(form)->member("DoCmd",{}).object->member("RunCommand",{VbaValue::integer(223)});
        assert(sql.exec("SELECT v FROM form_identity_probe") && sql.next() && sql.value(0).toString()=="second" && !sql.next());sql.finish();
        root->assign("DataEntry",VbaValue::logical(true));value->assign("Value",VbaValue::string("added"));root->assign("Dirty",VbaValue::logical(false));assert(root->member("Recordset",{}).object->member("RecordCount",{}).asNumber()==1 && value->scalarValue().asText()=="added");assert(form.close());
    }
    assert(sql.exec("CREATE TABLE identity_unavailable(rowid INTEGER,_rowid_ INTEGER,oid INTEGER,v TEXT)"));assert(sql.exec("INSERT INTO identity_unavailable VALUES(1,1,1,'unchanged')"));sql.finish();
    {
        auto blockedLayout=layout;blockedLayout.replace("form_identity_probe","identity_unavailable");AccessFormPreview blocked("IdentityUnavailable",blockedLayout,{},db);assert(!blocked.hasDataSource() && blocked.dataSourceErrorNumber()==3251);assert(blocked.close());
    }
    assert(sql.exec("SELECT COUNT(*) FROM form_identity_probe") && sql.next() && sql.value(0).toInt()==2);sql.finish();sql.clear();db.close();
}

static void exerciseTransferText() {
    using namespace linaccess;QTemporaryDir tmp;assert(tmp.isValid());auto db=QSqlDatabase::addDatabase("QSQLITE","gui-transfer-text");db.setDatabaseName(tmp.filePath("transfer.linaccess"));assert(db.open());QSqlQuery sql(db);assert(sql.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));auto database=makeDaoDatabase(db);
    for(const char* name:{"CsvSource","CsvTarget","XmlTarget"}) {auto table=database->member("CreateTableDef",{VbaValue::string(name)}).object;auto field=table->member("CreateField",{VbaValue::string("ID"),VbaValue::integer(4)}).object;table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});}
    assert(sql.exec("INSERT INTO CsvSource VALUES(42),(17)"));sql.finish();const auto path=tmp.filePath("test.csv");
    (void)database->member("CreateQueryDef",{VbaValue::string("ExportQuery"),VbaValue::string("SELECT ID AS [Chosen ID] FROM CsvSource WHERE ID=17")});
    const QByteArray layout("Begin Form\nRecordSource =\"CsvSource\"\nWidth =2400\nBegin Section\nHeight =600\nBegin TextBox\nName =\"IDField\"\nControlSource =\"ID\"\nWidth =1800\nHeight =300\nEnd\nEnd\nEnd");
    const auto formHtml=tmp.filePath("form.html"),moduleHtml=tmp.filePath("module.html"),transferHtml=tmp.filePath("transfer.html"),macroHtml=tmp.filePath("macro.html"),formRtf=tmp.filePath("form.rtf"),macroRtf=tmp.filePath("macro.rtf");
    const auto formXml=tmp.filePath("form.xml"),moduleXml=tmp.filePath("module.xml");
    const auto importXml=tmp.filePath("import.xml");{QFile file(importXml);assert(file.open(QIODevice::WriteOnly));const QByteArray bytes("<dataroot><XmlTarget><ID>42</ID></XmlTarget><XmlTarget><ID>17</ID></XmlTarget></dataroot>");assert(file.write(bytes)==bytes.size());}
    const auto formCode=QByteArray("Sub ExportFormHtml()\nDoCmd.OutputTo acOutputTable, \"CsvSource\", acFormatHTML, \"")+formHtml.toUtf8()+"\"\nDoCmd.OutputTo acOutputTable, \"CsvSource\", acFormatRTF, \""+formRtf.toUtf8()+"\"\nApplication.ExportXML acExportTable, \"CsvSource\", \""+formXml.toUtf8()+"\"\nEnd Sub\nSub ImportFormXml()\nApplication.ImportXML \""+importXml.toUtf8()+"\", acAppendData\nEnd Sub\n";
    {AccessFormPreview form("CsvForm",layout,formCode,db);form.show();QApplication::processEvents();NativeStandardModuleHost host(&form,db,[] {});const auto result=executeVbaProcedure("Sub SaveCsv()\nDoCmd.TransferText TransferType:=acExportDelim, TableName:=\"CsvSource\", FileName:=\""+path.toStdString()+"\", HasFieldNames:=True\nEnd Sub","SaveCsv",host);assert(result.status==VbaExecutionStatus::Completed);assert(QFileInfo(path).size()>0);auto formCommands=makePreviewApplicationObject(form)->member("DoCmd",{}).object;
    formCommands->member("TransferText",{VbaValue::integer(0),VbaValue::string(""),VbaValue::string("CsvTarget"),VbaValue::string(path.toStdString()),VbaValue::logical(true)});assert(sql.exec("SELECT count(*),sum(ID) FROM CsvTarget")&&sql.next()&&sql.value(0).toInt()==2&&sql.value(1).toInt()==59);sql.finish();
    const auto macro=QJsonObject{{"action","TransferText"},{"arguments",QJsonArray{2,"","CsvTarget",tmp.filePath("macro.csv"),true}}};(void)storeNativeMacro(db,"CsvExport",{{"version",1},{"actions",QJsonArray{macro}}});formCommands->member("RunMacro",{VbaValue::string("CsvExport")});assert(QFileInfo(tmp.filePath("macro.csv")).size()>0);
    std::vector<VbaValue> noArgs;assert(form.executeProcedure("ExportFormHtml",noArgs).status==VbaExecutionStatus::Completed);
    const auto htmlResult=executeVbaProcedure("Sub SaveHtml()\nDoCmd.OutputTo ObjectType:=acOutputTable, ObjectName:=\"CsvSource\", OutputFormat:=acFormatHTML, OutputFile:=\""+moduleHtml.toStdString()+"\"\nDoCmd.TransferText TransferType:=acExportHTML, TableName:=\"CsvSource\", FileName:=\""+transferHtml.toStdString()+"\", HasFieldNames:=True\nEnd Sub","SaveHtml",host);
    assert(htmlResult.status==VbaExecutionStatus::Completed);
    const auto xmlResult=executeVbaProcedure("Sub SaveXml()\nApplication.ExportXML ObjectType:=acExportTable, DataSource:=\"CsvSource\", DataTarget:=\""+moduleXml.toStdString()+"\", Encoding:=acUTF8\nEnd Sub","SaveXml",host);assert(xmlResult.status==VbaExecutionStatus::Completed);
    for(const auto& xmlPath:{formXml,moduleXml}){QFile file(xmlPath);assert(file.open(QIODevice::ReadOnly));const auto content=file.readAll();assert(content.contains("<dataroot>")&&content.contains("<CsvSource>")&&content.contains("<ID>42</ID>")&&content.contains("<ID>17</ID>"));}
    assert(form.executeProcedure("ImportFormXml",noArgs).status==VbaExecutionStatus::Completed);
    const auto importResult=executeVbaProcedure("Sub LoadXml()\nApplication.ImportXML DataSource:=\""+importXml.toStdString()+"\", ImportOptions:=acAppendData\nEnd Sub","LoadXml",host);assert(importResult.status==VbaExecutionStatus::Completed);
    assert(sql.exec("SELECT count(*),sum(ID) FROM XmlTarget")&&sql.next()&&sql.value(0).toInt()==4&&sql.value(1).toInt()==118);sql.finish();
    const auto htmlMacro=QJsonObject{{"action","OutputTo"},{"arguments",QJsonArray{0,"CsvTarget","HTML (*.html)",macroHtml}}};
    const auto rtfMacro=QJsonObject{{"action","OutputTo"},{"arguments",QJsonArray{0,"CsvTarget","Rich Text Format (*.rtf)",macroRtf}}};
    (void)storeNativeMacro(db,"HtmlExport",{{"version",1},{"actions",QJsonArray{htmlMacro,rtfMacro}}});
    formCommands->member("RunMacro",{VbaValue::string("HtmlExport")});
    for(const auto& htmlPath:{formHtml,moduleHtml,transferHtml,macroHtml}) {QFile file(htmlPath);assert(file.open(QIODevice::ReadOnly));const auto content=file.readAll();assert(content.contains("<th>ID</th>")&&content.contains("<td>42</td>")&&content.contains("<td>17</td>"));}
    for(const auto& rtfPath:{formRtf,macroRtf}){QFile file(rtfPath);assert(file.open(QIODevice::ReadOnly));const auto content=file.readAll();assert(content.startsWith("{\\rtf1")&&content.contains("ID")&&content.contains("42")&&content.contains("17"));}
    assert(form.close());}
    database.reset();db.close();
    MainWindow window;window.show();QApplication::processEvents();openProject(window,tmp.filePath("transfer.linaccess"));
    const auto guiPath=tmp.filePath("gui.csv");auto* exportAction=window.findChild<QAction*>("native-csv-export");auto* importAction=window.findChild<QAction*>("native-csv-import");assert(exportAction&&importAction);
    const auto runTransfer=[&](QAction* action,const QString& path){bool optionsSeen=false,fileSeen=false;QTimer::singleShot(0,&window,[&]{auto* options=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(options&&options->objectName()=="native-csv-options");optionsSeen=true;assert(options->findChild<QCheckBox*>("native-csv-headers")->isChecked());QTimer::singleShot(0,&window,[&]{auto* file=qobject_cast<QFileDialog*>(QApplication::activeModalWidget());assert(file&&file->objectName()=="native-csv-file");fileSeen=true;file->selectFile(path);static_cast<QDialog*>(file)->accept();});options->accept();});action->trigger();assert(optionsSeen&&fileSeen);};
    assert(window.selectDatabaseObject(0,"CsvSource",true)==0);runTransfer(exportAction,guiPath);assert(QFileInfo(guiPath).size()>0);assert(window.selectDatabaseObject(0,"CsvTarget",true)==0);runTransfer(importAction,guiPath);
    auto* formatted=window.findChild<QAction*>("native-formatted-export");auto* xmlImport=window.findChild<QAction*>("native-xml-import");assert(formatted&&xmlImport);
    const auto guiHtml=tmp.filePath("gui.html"),guiRtf=tmp.filePath("gui.rtf"),guiXml=tmp.filePath("gui.xml");
    const auto runFormatted=[&](QAction* action,const QString& path,int choice,bool importing,bool utf16=false){
        bool optionsSeen=false,fileSeen=false;
        QTimer::singleShot(0,&window,[&]{
            auto* options=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(options&&options->objectName()=="native-formatted-options");optionsSeen=true;
            auto* format=options->findChild<QComboBox*>("native-formatted-format");auto* encoding=options->findChild<QComboBox*>("native-formatted-encoding");assert(format&&encoding);
            assert(format->findData(choice)>=0);format->setCurrentIndex(format->findData(choice));
            if(!importing){assert(encoding->isEnabled()==(choice==2));if(utf16)encoding->setCurrentIndex(encoding->findData(1));}
            QTimer::singleShot(0,&window,[&]{
                auto* file=qobject_cast<QFileDialog*>(QApplication::activeModalWidget());assert(file&&file->objectName()=="native-formatted-file");fileSeen=true;
                file->selectFile(path);static_cast<QDialog*>(file)->accept();
            });options->accept();
        });action->trigger();assert(optionsSeen&&fileSeen);
    };
    assert(window.selectDatabaseObject(0,"CsvSource",true)==0);runFormatted(formatted,guiHtml,0,false);
    assert(window.selectDatabaseObject(1,"ExportQuery",true)==0);runFormatted(formatted,guiRtf,1,false);
    runFormatted(formatted,guiXml,2,false,true);
    const auto read=[](const QString& name){QFile file(name);assert(file.open(QIODevice::ReadOnly));return file.readAll();};
    const auto html=read(guiHtml),rtf=read(guiRtf),xml=read(guiXml);
    assert(html.contains("<td>42</td>")&&html.contains("<td>17</td>"));
    assert(rtf.startsWith("{\\rtf1")&&rtf.contains("Chosen ID")&&rtf.contains("17")&&!rtf.contains("\\intbl 42"));
    assert(xml.startsWith(QByteArray::fromHex("fffe")));
    // Prove the GUI will not append into a different existing table just
    // because that is the name encoded in a selected XML file.
    bool mismatch=false;QTimer errors;errors.setInterval(1);QObject::connect(&errors,&QTimer::timeout,&window,[&]{if(auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget())){mismatch=box->text().contains("selected table");box->accept();}});
    assert(window.selectDatabaseObject(0,"CsvTarget",true)==0);errors.start();runFormatted(xmlImport,importXml,2,true);errors.stop();assert(mismatch);
    assert(window.selectDatabaseObject(0,"XmlTarget",true)==0);runFormatted(xmlImport,importXml,2,true);
    assert(db.open());assert(sql.exec("SELECT count(*),sum(ID) FROM XmlTarget")&&sql.next()&&sql.value(0).toInt()==6&&sql.value(1).toInt()==177);sql.finish();
    assert(db.open());assert(sql.exec("SELECT count(*),sum(ID) FROM CsvTarget")&&sql.next()&&sql.value(0).toInt()==4&&sql.value(1).toInt()==118);sql.finish();db.close();assert(window.close());
}

static void exerciseNativeWarnings() {
    using namespace linaccess;assert(nativeWarningsEnabled());const auto restore=qScopeGuard([] {restoreNativeWarnings();});
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-warning-state");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery sql(db);
    assert(sql.exec("CREATE TABLE _la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    assert(sql.exec("CREATE TABLE warnings_rows(id INTEGER PRIMARY KEY,v TEXT)"));assert(sql.exec("INSERT INTO warnings_rows VALUES(1,'one'),(2,'two'),(3,'three')"));sql.finish();
    const QByteArray layout("Begin Form\nRecordSource =\"warnings_rows\"\nWidth =2400\nBegin Section\nHeight =600\nBegin TextBox\nName =\"Value\"\nControlSource =\"v\"\nWidth =1800\nHeight =300\nEnd\nEnd\nEnd");
    {
        AccessFormPreview form("WarningsForm",layout,{},db);form.show();QApplication::processEvents();assert(form.hasDataSource());NativeStandardModuleHost host(&form,db,[] {});auto commands=host.applicationObject()->member("DoCmd",{}).object;auto formCommands=makePreviewApplicationObject(form)->member("DoCmd",{}).object;
        const auto failure=executeVbaProcedure("Sub DisableWarningsAndFail()\nDoCmd.SetWarnings WarningsOn:=False\nErr.Raise 5\nEnd Sub","DisableWarningsAndFail",host);assert(failure.status==VbaExecutionStatus::Error && failure.errorNumber==5 && !nativeWarningsEnabled());
        for(const auto& rejected:std::vector<std::pair<std::vector<VbaValue>,int>>{{{},450},{{VbaValue{}},94}}) {int error=0;try {commands->member("SetWarnings",rejected.first);}catch(const VbaRuntimeError& failure) {error=failure.number;}assert(error==rejected.second && !nativeWarningsEnabled());}
        formCommands->member("RunCommand",{VbaValue::integer(223)});assert(sql.exec("SELECT COUNT(*) FROM warnings_rows WHERE id=1") && sql.next() && sql.value(0).toInt()==0);sql.finish();formCommands->member("SetWarnings",{VbaValue::logical(true)});assert(nativeWarningsEnabled());
        const auto action=[](QString name,QJsonArray arguments=QJsonArray{}) {return QJsonObject{{"action",name},{"arguments",arguments}};};const auto store=[&](QString name,QJsonArray actions) {(void)storeNativeMacro(db,name,{{"version",1},{"actions",actions}});};
        store("WarningsSilentDelete",{action("SetWarnings",{false}),action("RunCommand",{223})});commands->member("RunMacro",{VbaValue::string("WarningsSilentDelete")});assert(nativeWarningsEnabled() && sql.exec("SELECT COUNT(*) FROM warnings_rows") && sql.next() && sql.value(0).toInt()==1);sql.finish();
        store("WarningsStop",{action("SetWarnings",{false}),action("StopAllMacros")});formCommands->member("RunMacro",{VbaValue::string("WarningsStop")});assert(nativeWarningsEnabled() && !nativeMacroStopAllPending());
        store("WarningsError",{action("SetWarnings",{false}),action("RunSQL",{"UPDATE missing_warning_source SET n=1"})});int error=0;try {commands->member("RunMacro",{VbaValue::string("WarningsError")});}catch(const VbaRuntimeError& failure) {error=failure.number;}assert(error==3078 && nativeWarningsEnabled());
        commands->member("RunSQL",{VbaValue::string("UPDATE warnings_rows SET v='updated' WHERE id=3")});assert(sql.exec("SELECT v FROM warnings_rows WHERE id=3") && sql.next() && sql.value(0).toString()=="updated");sql.finish();
        commands->member("SetWarnings",{VbaValue::logical(false)});bool explicitMessage=false;QTimer::singleShot(0,[&] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box && box->text()=="Explicit warnings probe");explicitMessage=true;box->done(QMessageBox::Ok);});const auto message=executeVbaProcedure("Sub ExplicitMessage()\nMsgBox \"Explicit warnings probe\"\nEnd Sub","ExplicitMessage",host);assert(message.status==VbaExecutionStatus::Completed && explicitMessage && !nativeWarningsEnabled());formCommands->member("SetWarnings",{VbaValue::logical(true)});assert(form.close());
    }
    sql.clear();db.close();
}

void testNativeLookupDesigner() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());
    {auto db=QSqlDatabase::addDatabase("QSQLITE","native-lookup-designer");db.setDatabaseName(directory.filePath("lookup.linaccess"));assert(db.open());
    auto dao=makeDaoDatabase(db);
    const auto execute=[&](const char* statement){dao->member("Execute",{VbaValue::string(statement)});};
    execute("CREATE TABLE LookupGuiOptions (ID LONG NOT NULL CONSTRAINT OptionPK PRIMARY KEY, Label TEXT(20))");
    execute("CREATE TABLE LookupGuiRows (ID LONG NOT NULL CONSTRAINT RowPK PRIMARY KEY, Choice LONG, Amount DOUBLE)");
    execute("INSERT INTO LookupGuiOptions VALUES (10,'Alpha')");execute("INSERT INTO LookupGuiOptions VALUES (20,'Beta')");
    execute("INSERT INTO LookupGuiRows VALUES (1,10,12.3456)");
    QWidget parent;bool saved=false;
    QTimer::singleShot(0,&parent,[&]{
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog);
        auto* list=dialog->findChild<QTableWidget*>("native-field-list");assert(list);
        auto* tabs=dialog->findChild<QTabWidget*>("native-field-editor-tabs");assert(tabs&&tabs->tabText(3)=="Nachschlagen");tabs->setCurrentIndex(3);
        for(int row=0;row<list->rowCount();++row)if(list->item(row,0)->text()=="Choice")list->setCurrentCell(row,0);
        auto* mode=dialog->findChild<QComboBox*>("native-field-lookup-mode");
        auto* type=dialog->findChild<QComboBox*>("native-field-lookup-source-type");
        auto* source=dialog->findChild<QLineEdit*>("native-field-lookup-source");
        auto* cols=dialog->findChild<QSpinBox*>("native-field-lookup-columns");
        auto* widths=dialog->findChild<QLineEdit*>("native-field-lookup-widths");
        auto* limit=dialog->findChild<QCheckBox*>("native-field-lookup-limit");
        auto* save=dialog->findChild<QPushButton*>("native-field-lookup-save");
        assert(mode&&mode->isEnabled()&&type&&source&&cols&&widths&&limit&&save);
        mode->setCurrentIndex(mode->findData(111));type->setCurrentIndex(type->findData("Table/Query"));
        source->setText("SELECT ID,Label FROM LookupGuiOptions ORDER BY ID");cols->setValue(2);widths->setText("0;1440");limit->setChecked(true);assert(save->isEnabled());
        save->click();assert(nativeTableFieldDisplayProperties(db,"LookupGuiRows").value("choice").sourcePresentation.has_value());
        tabs->setCurrentIndex(1);for(int row=0;row<list->rowCount();++row)if(list->item(row,0)->text()=="Amount")list->setCurrentCell(row,0);
        auto* places=dialog->findChild<QComboBox*>("native-field-property-decimal-places");auto* format=dialog->findChild<QLineEdit*>("native-field-property-format");
        assert(places&&places->isEnabled()&&places->currentData()==255&&format&&format->isEnabled());
        places->setCurrentIndex(places->findData(3));format->setText("Fixed");dialog->findChild<QPushButton*>("native-field-display-save")->click();
        assert(nativeTableFieldDisplayProperties(db,"LookupGuiRows").value("amount").decimalPlaces==3&&places->currentData()==3);

        saved=true;dialog->accept();
    });
    editNativeFields(&parent,db,"LookupGuiRows");assert(saved);
    db.close();}
    QSqlDatabase::removeDatabase("native-lookup-designer");
    {auto db=QSqlDatabase::addDatabase("QSQLITE","native-lookup-designer-reopen");db.setDatabaseName(directory.filePath("lookup.linaccess"));assert(db.open());auto dao=makeDaoDatabase(db);
    AccessTableModel model(nullptr,db);model.setEditStrategy(QSqlTableModel::OnManualSubmit);model.setTable("LookupGuiRows");assert(model.select());const auto index=model.index(0,model.fieldIndex("Choice"));assert(index.data().toString()=="Alpha"&&model.lookupChoices(index)->choices.size()==2);
    const auto previousLocale=QLocale();QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));const auto amount=model.index(0,model.fieldIndex("Amount"));
    assert(nativeTableFieldDisplayProperties(db,"LookupGuiRows").value("amount").decimalPlaces==3&&amount.data().toString()=="12,346"&&amount.data(Qt::EditRole).toDouble()==12.3456);QLocale::setDefault(previousLocale);db.close();}
    QSqlDatabase::removeDatabase("native-lookup-designer-reopen");
}

void testNativeDateMaskFieldDesigner() {
    using namespace linaccess;
    QTemporaryDir directory;assert(directory.isValid());const auto path=directory.filePath("native-date-mask.linaccess");
    const auto previousLocale=QLocale();QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    {
        auto db=QSqlDatabase::addDatabase("QSQLITE","native-date-mask-designer");db.setDatabaseName(path);assert(db.open());auto dao=makeDaoDatabase(db);
        dao->member("Execute",{VbaValue::string("CREATE TABLE MaskGuiRows (ID LONG NOT NULL CONSTRAINT MaskPK PRIMARY KEY, Stamp DATETIME, Note TEXT(20))")});
        dao->member("Execute",{VbaValue::string("INSERT INTO MaskGuiRows VALUES (1,#1901-01-02 12:34:56#,'note')")});
        QWidget parent;bool saved=false;
        QTimer::singleShot(0,&parent,[&]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog);
            auto* list=dialog->findChild<QTableWidget*>("native-field-list");auto* tabs=dialog->findChild<QTabWidget*>("native-field-editor-tabs");assert(list&&tabs);tabs->setCurrentIndex(1);
            const auto select=[&](const QString& name){for(int row=0;row<list->rowCount();++row)if(list->item(row,0)->text()==name){list->setCurrentCell(row,0);return;}assert(false);};
            select("Note");auto* mask=dialog->findChild<QComboBox*>("native-field-property-input-mask");assert(mask&&!mask->isEnabled());
            select("Stamp");assert(mask->isEnabled()&&mask->currentData().toString().isEmpty());
            mask->setCurrentIndex(mask->findData("99/99/00;0"));
            auto* format=dialog->findChild<QLineEdit*>("native-field-property-format");assert(format);format->setText("yyyy-mm-dd");
            dialog->findChild<QPushButton*>("native-field-display-save")->click();
            assert(nativeTableFieldDisplayProperties(db,"MaskGuiRows").value("stamp").nativeInputMask==QString("99/99/00;0"));
            saved=true;dialog->accept();
        });editNativeFields(&parent,db,"MaskGuiRows");assert(saved);db.close();
    }
    QSqlDatabase::removeDatabase("native-date-mask-designer");
    {
        auto db=QSqlDatabase::addDatabase("QSQLITE","native-date-mask-designer-reopen");db.setDatabaseName(path);assert(db.open());auto dao=makeDaoDatabase(db);
        assert(nativeTableFieldDisplayProperties(db,"MaskGuiRows").value("stamp").nativeInputMask==QString("99/99/00;0"));
        assert(nativeInheritedBoundDateMasks(db,"MaskGuiRows").value("stamp")=="99/99/00;0");
        AccessTableModel model(nullptr,db);model.setEditStrategy(QSqlTableModel::OnManualSubmit);model.setTable("MaskGuiRows");assert(model.select());
        const auto index=model.index(0,model.fieldIndex("Stamp"));assert(model.hasOriginalShortDateMask(index)&&index.data(Qt::EditRole).toString()=="1901-01-02 12:34:56");
        QTableView view;view.setModel(&model);AccessTableDelegate delegate(&view);view.setItemDelegate(&delegate);
        QStyleOptionViewItem option;auto* editor=dynamic_cast<NativeShortDateMaskEditor*>(delegate.createEditor(&view,option,index));assert(editor);delegate.setEditorData(editor,index);
        assert(editor->text()=="02.01.01"&&!nativeCellEditorChanged(editor,index));
        assert(commitNativeCellEditor(editor,index)&&index.data(Qt::EditRole).toString()=="1901-01-02 12:34:56");
        editor->selectAll();QTest::keyClicks(editor,"29.2.23");assert(!commitNativeCellEditor(editor,index));
        editor->selectAll();QTest::keyClicks(editor,"29.2.24");assert(commitNativeCellEditor(editor,index));
        assert(index.data(Qt::EditRole).toString()=="2024-02-29 00:00:00");delete editor;
        QSqlQuery check(db);assert(check.exec("SELECT Stamp FROM MaskGuiRows WHERE ID=1")&&check.next()&&check.value(0).toString()=="1901-01-02 12:34:56");check.finish();
        model.revertRow(0);assert(index.data(Qt::EditRole).toString()=="1901-01-02 12:34:56");
        auto* savedEditor=dynamic_cast<NativeShortDateMaskEditor*>(delegate.createEditor(&view,option,index));assert(savedEditor);delegate.setEditorData(savedEditor,index);
        savedEditor->selectAll();QTest::keyClicks(savedEditor,"29.2.24");assert(commitNativeCellEditor(savedEditor,index));delete savedEditor;
        assert(model.submitAll());
        assert(check.exec("SELECT Stamp FROM MaskGuiRows WHERE ID=1")&&check.next()&&check.value(0).toString()=="2024-02-29 00:00:00");check.finish();
        updateNativeFieldProperties(db,"MaskGuiRows","Stamp",{{"InputMask",VbaValue{}}});
        const auto refreshed=model.index(0,model.fieldIndex("Stamp"));
        assert(!model.hasOriginalShortDateMask(refreshed)&&!nativeTableFieldDisplayProperties(db,"MaskGuiRows").value("stamp").nativeInputMask&&nativeInheritedBoundDateMasks(db,"MaskGuiRows").isEmpty());
        assert(check.exec("SELECT Stamp FROM MaskGuiRows WHERE ID=1")&&check.next()&&check.value(0).toString()=="2024-02-29 00:00:00");check.finish();
        db.close();
    }
    QSqlDatabase::removeDatabase("native-date-mask-designer-reopen");QLocale::setDefault(previousLocale);
}

void testInheritedLookupWizard(MainWindow& window,QSqlDatabase db) {
    using namespace linaccess;
    auto dao=makeDaoDatabase(db);const auto run=[&](const char* q){dao->member("Execute",{VbaValue::string(q)});};
    run("CREATE TABLE WizardLookupOptions (ID LONG NOT NULL CONSTRAINT OptionPK PRIMARY KEY, Label TEXT(20))");
    run("CREATE TABLE WizardLookupRows (ID LONG NOT NULL CONSTRAINT RowPK PRIMARY KEY, Choice LONG, Amount DOUBLE)");
    run("INSERT INTO WizardLookupOptions VALUES (1,'One')");run("INSERT INTO WizardLookupRows VALUES (1,1,12.3456)");
    const QJsonObject config{{"displaycontrol",111},{"rowsourcetype","Table/Query"},{"rowsource","SELECT ID,Label FROM WizardLookupOptions"},
                             {"boundcolumn",1},{"columncount",2},{"columnheads",false},{"columnwidths","0;1440"},{"limittolist",true}};
    updateNativeFieldLookup(db,"WizardLookupRows","Choice",config);
    updateNativeFieldProperties(db,"WizardLookupRows","Amount",{{"Format",VbaValue::string("Fixed")},{"DecimalPlaces",VbaValue::byte(3)}});
    action(window,"Aktualisieren")->trigger();
    QTimer::singleShot(0,&window,[&]{
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-form-designer");
        dialog->findChild<QLineEdit*>("native-form-name")->setText("Inherited lookup wizard");
        dialog->findChild<QComboBox*>("native-form-source")->setCurrentText("WizardLookupRows");
        auto* fields=dialog->findChild<QListWidget*>("native-form-fields");assert(fields&&fields->count()==3);
        for(int i=0;i<fields->count();++i)if(fields->item(i)->data(Qt::UserRole).toString()=="Choice")fields->item(i)->setCheckState(Qt::Checked);
        dialog->findChild<QPushButton*>("native-form-save")->click();
    });
    action(window,"+ Formular")->trigger();
    QSqlQuery q(db);assert(q.exec("SELECT definition FROM _la_objects WHERE kind='form' AND name='Inherited lookup wizard'")&&q.next());
    const auto definition=QJsonDocument::fromJson(q.value(0).toByteArray()).object();q.finish();
    assert(definition.value("field_lookups").toObject().value("choice").toObject()==config);
    assert(definition.value("field_decimal_places").toObject().value("amount")==3);
    updateNativeFieldProperties(db,"WizardLookupRows","Amount",{{"DecimalPlaces",VbaValue::byte(4)}});
    updateNativeFieldLookup(db,"WizardLookupRows","Choice",{});
    const auto stored=nativeStoredForm("Inherited lookup wizard",definition,db);
    const auto parsed=parseAccessFormLayout(QString::fromUtf8(stored.layout));bool found=false;
    for(const auto& item:parsed.controls)if(item.name=="Choice"){assert(item.type=="ComboBox"&&item.boundColumn==1);found=true;}assert(found);
    // Actual design context menu: replace that saved ComboBox with a
    // TextBox, then explicitly copy a changed table lookup once.
    const auto changeMode=[&](const QString& mode,int requested=-1) {
        auto* explorer=window.findChild<QTreeWidget*>("database-explorer");assert(explorer);
        QTreeWidgetItem* entry=nullptr;for(QTreeWidgetItemIterator it(explorer);*it;++it)if((*it)->data(0,Qt::UserRole).toString()=="form"&&(*it)->text(0)=="Inherited lookup wizard"){entry=*it;break;}
        assert(entry);explorer->setCurrentItem(entry);explorer->scrollToItem(entry);const auto position=explorer->visualItemRect(entry).center();
        QTimer::singleShot(0,&window,[&]{
            auto* menu=qobject_cast<QMenu*>(QApplication::activePopupWidget());assert(menu&&menu->objectName()=="native-explorer-context");
            auto* design=menu->findChild<QAction*>("navigator-design");assert(design);
            QTimer::singleShot(0,&window,[&]{
                auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor&&editor->objectName()=="native-form-designer");
                QTimer::singleShot(0,editor,[&]{
                    auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-document-field-dialog");
                    auto* grid=dialog->findChild<QTableWidget*>("native-document-fields-grid");int row=-1;
                    for(int i=0;i<grid->rowCount();++i)if(grid->item(i,0)->text()=="Choice")row=i;
                    assert(row>=0&&grid->columnCount()==12);auto* enter=qobject_cast<QCheckBox*>(grid->cellWidget(row,11));assert(enter&&!enter->isChecked());auto* fieldTip=qobject_cast<QLineEdit*>(grid->cellWidget(row,10));assert(fieldTip);if(mode=="text")fieldTip->setText("Auswahlhilfe");else assert(fieldTip->text()=="Auswahlhilfe");auto* lookup=qobject_cast<QComboBox*>(grid->cellWidget(row,8));assert(lookup&&lookup->findData(mode)>=0);
                    lookup->setCurrentIndex(lookup->findData(mode));int amountRow=-1;for(int i=0;i<grid->rowCount();++i)if(grid->item(i,0)->text()=="Amount")amountRow=i;assert(amountRow>=0);
                    auto* precision=qobject_cast<QComboBox*>(grid->cellWidget(amountRow,9));assert(precision&&precision->isEnabled()&&precision->currentData()==3);if(requested>=0)precision->setCurrentIndex(precision->findData(requested));
                    dialog->findChild<QDialogButtonBox*>("native-document-field-buttons")->button(QDialogButtonBox::Ok)->click();
                });editor->findChild<QPushButton*>("native-form-field-properties")->click();
                editor->findChild<QPushButton*>("native-form-save")->click();
            });menu->setActiveAction(design);QTest::keyClick(menu,Qt::Key_Return);
        });
        assert(QMetaObject::invokeMethod(explorer,"customContextMenuRequested",Qt::DirectConnection,Q_ARG(QPoint,position)));
        QSqlQuery read(db);assert(read.exec("SELECT definition FROM _la_objects WHERE kind='form' AND name='Inherited lookup wizard'")&&read.next());
        const auto result=QJsonDocument::fromJson(read.value(0).toByteArray()).object();read.finish();return result;
    };
    const auto plain=changeMode("text");assert(!plain.contains("field_lookups"));assert(plain.value("field_decimal_places").toObject().value("amount")==3);
    assert(plain.value("field_options").toObject().value("choice").toObject().value("control_tip_text")=="Auswahlhilfe");
    auto changed=config;changed.insert("rowsource","SELECT ID,Label FROM WizardLookupOptions ORDER BY ID DESC");
    updateNativeFieldLookup(db,"WizardLookupRows","Choice",changed);
    const auto refreshed=changeMode("inherit",2);assert(refreshed.value("field_lookups").toObject().value("choice").toObject()==changed&&refreshed.value("field_decimal_places").toObject().value("amount")==2);
    assert(refreshed.value("field_options").toObject().value("choice").toObject().value("control_tip_text")=="Auswahlhilfe");
    const auto withTip=nativeStoredForm("Inherited lookup wizard",refreshed,db);const auto tipLayout=parseAccessFormLayout(QString::fromUtf8(withTip.layout));bool foundTip=false;for(const auto& item:tipLayout.controls)if(item.name=="Choice"){assert(item.type=="ComboBox"&&item.controlTipText=="Auswahlhilfe");foundTip=true;}assert(foundTip);
    AccessFormPreview tipPreview("Inherited lookup tip preview",withTip.layout,{},db);
    auto tipRoot=makePreviewFormObject(tipPreview);auto* tipCombo=tipPreview.findChild<QComboBox*>("access-control-Choice");
    assert(tipCombo&&tipCombo->toolTip()=="Auswahlhilfe"&&tipRoot->objectMember("Choice",{}).object->member("ControlTipText",{}).asText()=="Auswahlhilfe");
    assert(tipPreview.close());
}

int main(int argc,char** argv) {
    QCoreApplication::setAttribute(Qt::AA_DontUseNativeDialogs);
    QApplication app(argc,argv); app.setQuitOnLastWindowClosed(false); app.setApplicationName("LinAccessSyntheticGuiTest"); app.setOrganizationName("LinAccessSyntheticTests");
    QStandardPaths::setTestModeEnabled(true);
    const auto profileStart=std::chrono::steady_clock::now();
    const char* lastCompletedPhase = "startup";
    QTimer watchdog;
    watchdog.setInterval(std::chrono::seconds(20));
    watchdog.setSingleShot(true);
    watchdog.setTimerType(Qt::PreciseTimer);
    QObject::connect(&watchdog,&QTimer::timeout,[&] {
        auto* modal=QApplication::activeModalWidget();
        std::cerr<<"Synthetic main-window document test timed out after "<<lastCompletedPhase
                 <<"; modal="<<(modal ? modal->metaObject()->className() : "none")
                 <<"; object="<<(modal?modal->objectName().toStdString():"none")<<'\n';
        std::abort();
    });
    // Refresh only after test sections complete so an unattended modal dialog still times out.
    const auto phase = [&](const char* name) {
        lastCompletedPhase = name;
        watchdog.start();
        if (qEnvironmentVariableIsSet("LINACCESS_GUI_PROFILE")) {
            const auto elapsed = std::chrono::steady_clock::now() - profileStart;
            std::cerr<<"GUI phase "<<name<<" ms="<<std::chrono::duration_cast<std::chrono::milliseconds>(elapsed).count()<<'\n';
        }
    };
    watchdog.start();
    QTemporaryDir temporary; assert(temporary.isValid());
    QSettings::setDefaultFormat(QSettings::IniFormat);
    QSettings::setPath(QSettings::IniFormat,QSettings::UserScope,temporary.path());
    exerciseNativeRelationDesigner();
    exerciseNativeDecimalClipboard();
    exerciseExactDecimalDefaultForm();
    phase("relation designer and Decimal controls");
    exerciseExactCurrencyGrid();
    exerciseRegionalExactGridInput();
    exercisePhysicalFormIdentity();
    exerciseNativeWarnings();
    exerciseTransferText();
    phase("Currency grid, form identity and warnings");
    const auto first=temporary.filePath("first.linaccess"),second=temporary.filePath("second.linaccess");
    auto seed=QSqlDatabase::addDatabase("QSQLITE","mainwindow-seed"); seed.setDatabaseName(first); assert(seed.open());
    QSqlQuery initial(seed); assert(initial.exec("CREATE TABLE records(id INTEGER PRIMARY KEY,value TEXT)"));
    assert(initial.exec("INSERT INTO records VALUES(1,'old')")); assert(initial.exec("CREATE TABLE events(id INTEGER PRIMARY KEY,kind TEXT)")); initial.finish(); seed.close();
    seed.setDatabaseName(second); assert(seed.open()); seed.close();
    MainWindow window; window.show(); QApplication::setActiveWindow(&window); QApplication::processEvents();
    {
        auto* files=window.findChild<QMenu*>("project-file-menu");
        auto* insert=window.findChild<QMenu*>("project-insert-menu");
        auto* toolbar=window.findChild<QToolBar*>();
        assert(files && insert && toolbar);
        for(const auto* label:{"Neu","Öffnen","Access untersuchen","Bridge-Export öffnen","Makros aus MDB ergänzen"}) {
            auto* command=action(window,label);
            assert(files->actions().contains(command) && toolbar->actions().contains(command));
        }
        QList<QAction*> expected;
        for(const auto* label:{"+ Tabelle","+ Abfrage","+ Formular","+ Bericht","+ Makro","+ Modul","+ Klasse"}) {
            auto* command=action(window,label);
            assert(toolbar->actions().contains(command));
            expected.append(command);
        }
        assert(insert->actions()==expected);
    }
    {
        const auto originalFont=app.font();
        auto* options=window.findChild<QAction*>("application-options"); assert(options);
        QTimer::singleShot(0,&window,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->objectName()=="application-options-dialog");
            auto* size=dialog->findChild<QSpinBox*>("options-font-size"); assert(size); size->setValue(13);
            dialog->reject();
        });
        options->trigger(); assert(app.font()==originalFont && !QSettings().contains("ui/applicationFont"));
        QTimer::singleShot(0,&window,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog);
            auto* size=dialog->findChild<QSpinBox*>("options-font-size"); assert(size); size->setValue(10);
            auto* buttons=dialog->findChild<QDialogButtonBox*>(); assert(buttons);
            buttons->button(QDialogButtonBox::Apply)->click();
            assert(app.font().pointSize()==10 && QSettings().value("ui/applicationFont").value<QFont>().pointSize()==10);
            size->setValue(13); dialog->reject();
        });
        options->trigger(); assert(app.font().pointSize()==10);
        app.setFont(originalFont); linaccess::initializeClassicStyle(); assert(app.font().pointSize()==10);
        QTimer::singleShot(0,&window,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog);
            auto* size=dialog->findChild<QSpinBox*>("options-font-size"); assert(size && size->value()==10); size->setValue(9);
            dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Ok)->click();
        });
        options->trigger(); assert(app.font().pointSize()==9);
        QSettings().remove("ui/applicationFont"); QSettings().remove("ui/classicStyle");
        app.setFont(originalFont);
    }
    openProject(window,first); auto db=QSqlDatabase::database("linaccess-main"); assert(db.isOpen() && db.databaseName()==first);
    exerciseDesignerClose(window,db);
    const QByteArray form="Begin Form\nRecordSource =\"records\"\nKeyPreview =NotDefault\nOnKeyDown =\"[Event Procedure]\"\nOnActivate =\"[Event Procedure]\"\nOnDeactivate =\"[Event Procedure]\"\nOnLoad =\"[Event Procedure]\"\nOnUnload =\"[Event Procedure]\"\nBegin Section\nBegin TextBox\nName =\"editor\"\nControlSource =\"value\"\nBeforeUpdate =\"[Event Procedure]\"\nEnd\nEnd\nEnd";
    const QByteArray code="Sub Form_Load()\nCurrentDb.Execute \"INSERT INTO events(kind) VALUES('load')\"\nEnd Sub\nSub Form_Unload(Cancel As Integer)\nIf Me.Tag=\"hold\" Then Cancel=True\nEnd Sub\nSub CloseSelf()\nDoCmd.Close\nMsgBox \"Synthetic retained document\"\nEnd Sub\n"
        "Sub Form_Activate()\nCurrentDb.Execute \"INSERT INTO events(kind) VALUES('activate')\"\nEnd Sub\nSub Form_Deactivate()\nCurrentDb.Execute \"INSERT INTO events(kind) VALUES('deactivate')\"\nEnd Sub\n"
        "Sub Form_KeyDown(KeyCode As Integer,Shift As Integer)\nIf KeyCode=vbKeyF11 And Me.Tag=\"block-f11\" Then KeyCode=0\nIf KeyCode=vbKeyF6 And Me.Tag=\"block-cycle\" Then KeyCode=0\nIf Me.Tag=\"block-project\" And (Shift And acCtrlMask)<>0 Then\nIf KeyCode=vbKeyO Or KeyCode=vbKeyN Then KeyCode=0\nEnd If\nEnd Sub\n"
        "Sub editor_BeforeUpdate(Cancel As Integer)\nIf Me.Tag=\"cancel-focus\" Then Cancel=True\nIf Me.Tag=\"close-cycle\" Then DoCmd.Close acReport,\"report\"\nEnd Sub\n"
        "Sub BackgroundSave()\nOn Error Resume Next\nDoCmd.RunCommand 97\nMe.Tag=CStr(Err.Number)\nEnd Sub\n"
        "Sub BackgroundKeys()\nOn Error Resume Next\nSendKeys \"x\",True\nMe.Tag=CStr(Err.Number)\nEnd Sub\n"
        "Sub BackgroundClose()\nOn Error Resume Next\nDoCmd.Close\nMe.Tag=CStr(Err.Number)\nEnd Sub\n"
        "Sub ExplicitSave()\nMe.Dirty=False\nEnd Sub\n"
        "Sub SelectTable()\nDoCmd.SelectObject acTable,\"records\",True\nEnd Sub\n"
        "Sub SelectTableGroup()\nDoCmd.SelectObject acTable,,True\nEnd Sub\n"
        "Sub SelectSourceForm()\nDoCmd.SelectObject acForm,\"ENTRY\",True\nEnd Sub\n"
        "Sub SelectQuery()\nDoCmd.SelectObject acQuery,\"source_query\",True\nEnd Sub\n"
        "Sub SelectEntry()\nDoCmd.SelectObject acForm,\"entry\",False\nEnd Sub\n"
        "Sub SelectReport()\nDoCmd.SelectObject acReport,\"report\",False\nEnd Sub\n"
        "Sub ProjectKeysWhileRunning()\nSendKeys \"^o\",True\nMe.Tag=\"returned\"\nEnd Sub\n"
        "Sub ReadProjectMetadata()\nMe.Tag=CurrentProject.FullName\nEnd Sub\n"
        "Sub ProjectIdentity()\nIf CurrentProject Is Application.CurrentProject Then Me.Tag=\"same-project\"\nEnd Sub\n"
        "Sub RenameProjectMetadata()\nCurrentProject.Name=\"renamed.linaccess\"\nMe.Tag=\"renamed\"\nEnd Sub\n"
        "Sub ShadowProjectMetadata()\nDim CurrentProject As String\nCurrentProject=\"local-project-name\"\nMe.Tag=CurrentProject\nEnd Sub\n"
        "Sub ReadProjectCatalog()\nDim item As Object\nDim found As Boolean\nFor Each item In CurrentProject.AllForms\nIf item.Name=\"entry\" Then found=True\nNext item\nIf found And CurrentProject.AllForms.Item(Index:=\"entry\").IsLoaded And Not CurrentProject.AllReports(Index:=\"report\").IsLoaded Then Me.Tag=\"catalog-ready\"\nEnd Sub\n"
        "Sub ReadDataCatalog()\nDim item As Object\nDim found As Boolean\nFor Each item In CurrentData.AllTables\nIf item.Name=\"records\" Then found=True\nNext item\nIf found And Application.CurrentData.AllQueries(Index:=\"source_query\").Name=\"source_query\" Then Me.Tag=\"data-catalog-ready\"\nEnd Sub\n";
    const int formId=artifact(db,"form","entry",form); artifact(db,"vba","Form_entry",code);
    const int queryId=artifact(db,"query","source_query","SELECT value FROM records");
    auto report=form; report.replace("Begin Form","Begin Report"); report.replace("OnLoad =\"[Event Procedure]\"\n",""); report.replace("OnUnload =\"[Event Procedure]\"\n","");
    const int reportId=artifact(db,"report","report",report);
    artifact(db,"vba","Report_report",QByteArray("Sub Report_Activate()\nCurrentDb.Execute \"INSERT INTO events(kind) VALUES('report-activate')\"\nEnd Sub\nSub Report_Deactivate()\nCurrentDb.Execute \"INSERT INTO events(kind) VALUES('report-deactivate')\"\nEnd Sub\nSub HideSelf()\nMe.Visible=False\nMe.Tag=\"hidden-report\"\nEnd Sub\nSub ShowSelf()\nMe.Visible=True\nMe.Tag=\"shown-report\"\nEnd Sub\n"));
    auto modal=form; modal.replace("Begin Form\n","Begin Form\nModal =NotDefault\n"); const int modalId=artifact(db,"form","modal",modal); artifact(db,"vba","Form_modal",code);
    auto cancel=form; cancel.replace("OnLoad =\"[Event Procedure]\"","OnOpen =\"[Event Procedure]\"");
    const int cancelId=artifact(db,"form","cancel",cancel); artifact(db,"vba","Form_cancel","Sub Form_Open(Cancel As Integer)\nCancel=True\nEnd Sub\n");
    const int initializationId=artifact(db,"form","initial_current","Begin Form\nRecordSource =\"records\"\nOnCurrent =\"[Event Procedure]\"\nBegin Section\nBegin TextBox\nName =\"editor\"\nControlSource =\"value\"\nEnd\nEnd\nEnd");
    artifact(db,"vba","Form_initial_current","Sub Form_Current()\nMe.Tag=\"before\"\nDoCmd.RunCommand 97\nMe.Tag=\"initialized\"\nEnd Sub\n");
    action(window,"Aktualisieren")->trigger();
    window.focusDatabaseWindow();
    openArtifact(window,initializationId); QPointer<AccessFormPreview> initializing=document("initial_current"); assert(initializing);
    assert(makePreviewFormObject(*initializing)->member("Tag",{}).asText()=="initialized"); assert(initializing->close()); dispose(); assert(!initializing);
    openArtifact(window,formId); assert(QTest::qWaitFor([&] { return document("entry")!=nullptr; },3000));
    QPointer<AccessFormPreview> entry=document("entry"); assert(entry->parentWidget()==&window && !entry->isModal() && QApplication::activeModalWidget()==nullptr);
    openArtifact(window,formId); assert(document("entry")==entry);
    QSqlQuery sql(db); assert(sql.exec("SELECT COUNT(*) FROM events WHERE kind='load'") && sql.next() && sql.value(0).toInt()==1); sql.finish();
    auto root=makePreviewFormObject(*entry); auto* editor=entry->findChild<QLineEdit*>("access-control-editor"); assert(editor);
    std::vector<linaccess::VbaValue> arguments;
    auto projectMetadata=makePreviewApplicationObject(*entry)->member("CurrentProject",{}).object; assert(projectMetadata);
    const auto statusApplication=makePreviewApplicationObject(*entry);
    const auto objectState=[&](int type,const std::string& name) {
        return statusApplication->member("SysCmd",{linaccess::VbaValue::integer(10),linaccess::VbaValue::integer(type),linaccess::VbaValue::string(name)}).asNumber();
    };
    assert(objectState(2,"ENTRY")==1 && objectState(3,"report")==0 && objectState(2,"missing state object")==0);
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->objectName()=="native-query-designer");
        dialog->findChild<QLineEdit*>("native-query-name")->setText("Native State Query");
        auto* code=dialog->findChild<QPlainTextEdit*>("native-query-sql"); code->setPlainText("SELECT 1 AS value");
        QApplication::setActiveWindow(dialog); code->setFocus(); QApplication::processEvents();
        QTest::keyClick(code,Qt::Key_S,Qt::ControlModifier);
        assert(objectState(1,"Native State Query")==1);
        code->setPlainText("SELECT 2 AS value"); assert(objectState(1,"Native State Query")==3);
        QTest::keyClick(code,Qt::Key_S,Qt::ControlModifier); assert(objectState(1,"Native State Query")==1);
        dialog->reject();
    });
    action(window,"+ Abfrage")->trigger(); assert(objectState(1,"Native State Query")==0);
    phase("application options and object state");

    assert(projectMetadata->member("Name",{}).asText()=="first.linaccess" && projectMetadata->member("Path",{}).asText()==temporary.path().toStdString());
    assert(entry->executeProcedure("ReadProjectMetadata",arguments).status==linaccess::VbaExecutionStatus::Completed && root->member("Tag",{}).asText()==first.toStdString());
    assert(entry->executeProcedure("RenameProjectMetadata",arguments).errorNumber==438 && root->member("Tag",{}).asText()==first.toStdString() && QFileInfo::exists(first));
    assert(entry->executeProcedure("ProjectIdentity",arguments).status==linaccess::VbaExecutionStatus::Completed && root->member("Tag",{}).asText()=="same-project");
    assert(entry->executeProcedure("ShadowProjectMetadata",arguments).status==linaccess::VbaExecutionStatus::Completed && root->member("Tag",{}).asText()=="local-project-name");
    auto allForms=projectMetadata->member("AllForms",{}).object;
    auto allReports=projectMetadata->member("AllReports",{}).object;
    auto dataMetadata=makePreviewApplicationObject(*entry)->member("CurrentData",{}).object;
    auto allTables=dataMetadata->member("AllTables",{}).object;
    auto allQueries=dataMetadata->member("AllQueries",{}).object;
    auto catalogTable=allTables->member("Item",{linaccess::VbaValue::string("RECORDS")}).object;
    auto catalogQuery=allQueries->member("Item",{linaccess::VbaValue::string("source_query")}).object;
    assert(catalogTable->member("Name",{}).asText()=="records" && !catalogTable->member("IsLoaded",{}).boolean && !catalogQuery->member("IsLoaded",{}).boolean);
    assert(dataMetadata==makePreviewApplicationObject(*entry)->member("CurrentData",{}).object);
    assert(entry->executeProcedure("ReadDataCatalog",arguments).status==linaccess::VbaExecutionStatus::Completed && root->member("Tag",{}).asText()=="data-catalog-ready");
    int internalTable=0; try { (void)allTables->member("Item",{linaccess::VbaValue::string("_la_objects")}); } catch(const linaccess::VbaRuntimeError& error) { internalTable=error.number; } assert(internalTable==3265);
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->objectName()=="access-artifact-details");
        assert(catalogQuery->member("IsLoaded",{}).boolean); dialog->reject();
    });
    auto* catalogExplorer=window.findChild<QTreeWidget*>("database-explorer"); QTreeWidgetItem* catalogQueryItem=nullptr;
    for(QTreeWidgetItemIterator it(catalogExplorer);*it;++it)
        if((*it)->data(0,Qt::UserRole).toString()=="access_artifact" && (*it)->data(0,Qt::UserRole+1).toInt()==queryId) catalogQueryItem=*it;
    assert(catalogQueryItem && QMetaObject::invokeMethod(catalogExplorer,"itemDoubleClicked",Qt::DirectConnection,Q_ARG(QTreeWidgetItem*,catalogQueryItem),Q_ARG(int,0)));
    assert(!catalogQuery->member("IsLoaded",{}).boolean);
    catalogExplorer->setCurrentItem(catalogQueryItem);catalogExplorer->scrollToItem(catalogQueryItem);
    QTimer::singleShot(0,&window,[&] {
        auto* menu=qobject_cast<QMenu*>(QApplication::activePopupWidget());assert(menu && menu->objectName()=="native-explorer-context");
        auto* readonly=menu->findChild<QAction*>("navigator-readonly");assert(readonly);menu->setActiveAction(readonly);QTest::keyClick(menu,Qt::Key_Return);
    });
    assert(QMetaObject::invokeMethod(catalogExplorer,"customContextMenuRequested",Qt::DirectConnection,Q_ARG(QPoint,catalogExplorer->visualItemRect(catalogQueryItem).center())));
    if(!catalogQuery->member("IsLoaded",{}).boolean) std::cerr<<"Imported query navigator did not open: "<<window.statusBar()->currentMessage().toStdString()<<'\n';
    assert(catalogQuery->member("IsLoaded",{}).boolean);
    assert(window.closeQueryDocument(1,"source_query",0).value("error").toInt()==0 && !catalogQuery->member("IsLoaded",{}).boolean);
    auto catalogEntry=allForms->member("Item",{linaccess::VbaValue::string("ENTRY")}).object;
    auto catalogReport=allReports->member("Item",{linaccess::VbaValue::string("report")}).object;
    assert(catalogEntry->member("Name",{}).asText()=="entry" && catalogEntry->member("IsLoaded",{}).boolean && !catalogReport->member("IsLoaded",{}).boolean);
    assert(allForms->member("Count",{}).asNumber()>0 && allReports->member("Count",{}).asNumber()>0);
    assert(allForms->member("Item",{linaccess::VbaValue::string("entry")}).object==catalogEntry);
    const auto catalogCount=allForms->member("Count",{}).asNumber();
    assert(sql.exec("CREATE TEMP TABLE _la_objects(kind TEXT,name TEXT,definition TEXT)"));
    assert(sql.exec("INSERT INTO temp._la_objects VALUES('form','temporary_shadow','{}')"));
    assert(allForms->member("Count",{}).asNumber()==catalogCount);
    int shadowItem=0; try { (void)allForms->member("Item",{linaccess::VbaValue::string("temporary_shadow")}); } catch(const linaccess::VbaRuntimeError& error) { shadowItem=error.number; } assert(shadowItem==3265);
    assert(sql.exec("DROP TABLE temp._la_objects"));
    assert(entry->executeProcedure("ReadProjectCatalog",arguments).status==linaccess::VbaExecutionStatus::Completed && root->member("Tag",{}).asText()=="catalog-ready");
    artifact(db,"form","catalog_subform",QByteArray("Begin Form\nEnd\n"));
    auto catalogChild=allForms->member("Item",{linaccess::VbaValue::string("catalog_subform")}).object;
    {
        AccessFormPreview parent("catalog_parent",QByteArray("Begin Form\nBegin Section\nBegin Subform\nName =\"child\"\nSourceObject =\"Form.catalog_subform\"\nEnd\nEnd\nEnd\n"),{},db,&window);
        assert(catalogChild->member("IsLoaded",{}).boolean);
        assert(parent.close() && !catalogChild->member("IsLoaded",{}).boolean);
    }
    for(const auto& invalid:std::vector<std::pair<linaccess::VbaValue,int>>{{{},94},{linaccess::VbaValue::longInteger(-1),3265},{linaccess::VbaValue::string("absent"),3265}}) {
        int number=0; try { (void)allForms->member("Item",{invalid.first}); } catch(const linaccess::VbaRuntimeError& error) { number=error.number; } assert(number==invalid.second);
    }
    {
        const auto foreignFile=temporary.filePath("foreign.linaccess");
        auto foreignDb=QSqlDatabase::addDatabase("QSQLITE","mainwindow-project-metadata-foreign"); foreignDb.setDatabaseName(foreignFile); assert(foreignDb.open());
        std::shared_ptr<linaccess::VbaObject> foreignProject;
        {
            AccessFormPreview foreignPreview("foreign_metadata",QByteArray("Begin Form\nEnd\n"),{},foreignDb,&window);
            foreignProject=makePreviewApplicationObject(foreignPreview)->member("CurrentProject",{}).object;
            assert(foreignProject!=projectMetadata && foreignProject->member("FullName",{}).asText()==foreignFile.toStdString());
            assert(makePreviewApplicationObject(*entry)->member("CurrentProject",{}).object==projectMetadata);
        }
        assert(foreignProject->member("FullName",{}).asText()==foreignFile.toStdString());
        int noCatalog=0; try { (void)foreignProject->member("AllForms",{}).object->member("Count",{}); } catch(const linaccess::VbaRuntimeError& error) { noCatalog=error.number; } assert(noCatalog==3251);
        foreignDb.close(); bool closedProject=false;
        try { (void)foreignProject->member("Name",{}); } catch(const linaccess::VbaRuntimeError& error) { closedProject=error.number==3420; }
        assert(closedProject); foreignProject.reset(); foreignDb=QSqlDatabase{}; QSqlDatabase::removeDatabase("mainwindow-project-metadata-foreign");
    }
    assert(sql.exec(R"SQL(INSERT INTO _la_objects(kind,name,definition) VALUES('form','catalog_native_form','{"table":"records","fields":["value"]}'))SQL"));
    action(window,"Aktualisieren")->trigger();
    auto nativeCatalog=allForms->member("Item",{linaccess::VbaValue::string("catalog_native_form")}).object;
    QTreeWidgetItem* nativeFormItem=nullptr;
    for(QTreeWidgetItemIterator it(window.findChild<QTreeWidget*>("database-explorer"));*it;++it)
        if((*it)->data(0,Qt::UserRole).toString()=="form" && (*it)->text(0)=="catalog_native_form") nativeFormItem=*it;
    assert(nativeFormItem && !nativeCatalog->member("IsLoaded",{}).boolean);
    assert(QMetaObject::invokeMethod(window.findChild<QTreeWidget*>("database-explorer"),"itemDoubleClicked",Qt::DirectConnection,Q_ARG(QTreeWidgetItem*,nativeFormItem),Q_ARG(int,0)));
    assert(nativeCatalog->member("IsLoaded",{}).boolean && !QApplication::activeModalWidget());
    phase("project metadata and catalogs");
    QPointer<AccessFormPreview> nativeDocument;
    for(const auto& document:AccessFormPreview::projectDocuments(db))
        if(document && document->documentName()=="catalog_native_form") nativeDocument=document;
    assert(nativeDocument && nativeDocument->hasDataSource() && nativeDocument->close());
    dispose();
    assert(!nativeCatalog->member("IsLoaded",{}).boolean);
    QApplication::setActiveWindow(entry); editor->setFocus(); root->assign("Tag",linaccess::VbaValue::string("block-project"));
    QTest::keyClick(editor,Qt::Key_O,Qt::ControlModifier); QTest::keyClick(editor,Qt::Key_N,Qt::ControlModifier);
    assert(editor->hasFocus() && !QApplication::activeModalWidget() && db.databaseName()==first);
    root->assign("Tag",linaccess::VbaValue::string(""));
    for(const auto key:{Qt::Key_O,Qt::Key_N}) {
        QApplication::setActiveWindow(entry); editor->setFocus(); cancelProjectShortcut(editor,key);
        assert(entry && db.databaseName()==first && db.isOpen());
    }
    QApplication::setActiveWindow(entry); editor->setFocus(); QApplication::processEvents();
    assert(entry->executeProcedure("ProjectKeysWhileRunning",arguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(entry && db.databaseName()==first && root->member("Tag",{}).asText()=="returned" && !QApplication::activeModalWidget());
    root->assign("Tag",linaccess::VbaValue::string(""));
    QApplication::setActiveWindow(entry); editor->setFocus(); editor->selectAll(); QTest::keyClicks(editor,"fresh");
    assert(entry->hasUnsavedChanges());
    auto* explorer=window.findChild<QTreeWidget*>("database-explorer"); assert(explorer);
    for(const auto* tag:{"block-cycle","cancel-focus"}) {
        root->assign("Tag",linaccess::VbaValue::string(tag));
        for(const auto modifiers:{Qt::KeyboardModifiers(Qt::ControlModifier),Qt::ControlModifier|Qt::ShiftModifier}) {
            QTest::keyClick(editor,Qt::Key_F6,modifiers); QApplication::processEvents();
            assert(activePreviewDocument()==entry && editor->hasFocus() && !AccessFormPreview::databaseWindowActive());
        }
    }
    root->assign("Tag",linaccess::VbaValue::string("block-f11")); QTest::keyClick(editor,Qt::Key_F11); QApplication::processEvents();
    assert(editor->hasFocus() && !AccessFormPreview::databaseWindowActive());
    root->assign("Tag",linaccess::VbaValue::string("cancel-focus")); QTest::keyClick(editor,Qt::Key_F11); QApplication::processEvents();
    assert(editor->hasFocus() && !AccessFormPreview::databaseWindowActive() && root->objectMember("editor",{}).object->member("Text",{}).asText()=="fresh");
    root->assign("Tag",linaccess::VbaValue::string(""));
    auto* splitter=qobject_cast<QSplitter*>(explorer->parentWidget()); assert(splitter); splitter->setSizes({0,window.width()});
    assert(sql.exec("SELECT COUNT(*) FROM events WHERE kind='deactivate'") && sql.next()); const int beforeDatabase=sql.value(0).toInt(); sql.finish();
    QTest::keyClick(editor,Qt::Key_F11); assert(QTest::qWaitFor([&] { return explorer->hasFocus(); },3000));
    assert(AccessFormPreview::databaseWindowActive(&window) && QApplication::activeWindow()==&window && splitter->sizes()[0]>0);
    assert(root->objectMember("editor",{}).object->member("Value",{}).asText()=="fresh" && entry->hasUnsavedChanges());
    assert(sql.exec("SELECT value FROM records WHERE id=1") && sql.next() && sql.value(0).toString()=="old"); sql.finish();
    assert(sql.exec("SELECT COUNT(*) FROM events WHERE kind='deactivate'") && sql.next() && sql.value(0).toInt()==beforeDatabase+1); sql.finish();
    QTest::keyClick(explorer,Qt::Key_F11); assert(explorer->hasFocus() && explorer->isVisible() && splitter->sizes()[0]>0);
    assert(sql.exec("SELECT COUNT(*) FROM events WHERE kind='deactivate'") && sql.next() && sql.value(0).toInt()==beforeDatabase+1); sql.finish();
    auto screen=makePreviewApplicationObject(*entry)->member("Screen",{}).object;
    for(const auto& property:std::vector<std::pair<const char*,int>>{{"ActiveForm",2450},{"ActiveControl",2474}}) {
        int error=0; try { screen->member(property.first,{}); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==property.second);
    }
    for(const auto& procedure:std::vector<std::pair<const char*,const char*>>{{"BackgroundSave","2046"},{"BackgroundKeys","3251"},{"BackgroundClose","3251"}}) {
        assert(entry->executeProcedure(procedure.first,arguments).status==linaccess::VbaExecutionStatus::Completed);
        assert(root->member("Tag",{}).asText()==procedure.second && entry->isVisible());
    }
    assert(sql.exec("SELECT value FROM records WHERE id=1") && sql.next() && sql.value(0).toString()=="old"); sql.finish();
    assert(entry->executeProcedure("ExplicitSave",arguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(sql.exec("SELECT value FROM records WHERE id=1") && sql.next() && sql.value(0).toString()=="fresh"); sql.finish();
    QApplication::setActiveWindow(entry); editor->setFocus(); QApplication::processEvents();
    assert(!AccessFormPreview::databaseWindowActive() && screen->member("ActiveForm",{}).object->member("Name",{}).asText()=="entry");
    editor->selectAll(); QTest::keyClicks(editor,"second"); root->assign("Tag",linaccess::VbaValue::string("cancel-focus"));
    auto selection=entry->executeProcedure("SelectTable",arguments); assert(selection.status==linaccess::VbaExecutionStatus::Error && selection.errorNumber==2501 && editor->hasFocus());
    root->assign("Tag",linaccess::VbaValue::string("")); selection=entry->executeProcedure("SelectTable",arguments); assert(selection.status==linaccess::VbaExecutionStatus::Completed);
    assert(QTest::qWaitFor([&] { return explorer->hasFocus(); },3000));
    assert(explorer->currentItem()->data(0,Qt::UserRole+2).toString()=="table" && explorer->currentItem()->data(0,Qt::UserRole+3).toString()=="records");
    assert(entry->hasUnsavedChanges() && sql.exec("SELECT value FROM records WHERE id=1") && sql.next() && sql.value(0).toString()=="fresh"); sql.finish();
    assert(entry->executeProcedure("SelectTableGroup",arguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(explorer->currentItem()->data(0,Qt::UserRole+4).toBool() && explorer->currentItem()->data(0,Qt::UserRole+2).toString()=="table");
    assert(entry->executeProcedure("SelectSourceForm",arguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(explorer->currentItem()->data(0,Qt::UserRole+1).toInt()==formId && explorer->currentItem()->parent()->data(0,Qt::UserRole+2).toString()=="form");
    entry->hide(); assert(entry->executeProcedure("SelectEntry",arguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(entry->isVisible() && activePreviewDocument()==entry && !AccessFormPreview::databaseWindowActive());
    assert(entry->executeProcedure("SelectQuery",arguments).status==linaccess::VbaExecutionStatus::Completed && explorer->currentItem()->data(0,Qt::UserRole+1).toInt()==queryId);
    selection=entry->executeProcedure("SelectReport",arguments); assert(selection.status==linaccess::VbaExecutionStatus::Error && selection.errorNumber==2451 && AccessFormPreview::databaseWindowActive());
    openArtifact(window,reportId); QPointer<AccessFormPreview> selectedReport=document("report"); assert(selectedReport);
    assert(entry->executeProcedure("SelectEntry",arguments).status==linaccess::VbaExecutionStatus::Completed && activePreviewDocument()==entry);
    assert(entry->executeProcedure("SelectReport",arguments).status==linaccess::VbaExecutionStatus::Completed && activePreviewDocument()==selectedReport);
    assert(sql.exec("SELECT value FROM records WHERE id=1") && sql.next() && sql.value(0).toString()=="fresh" && entry->hasUnsavedChanges()); sql.finish();
    auto* windowMenu=window.findChild<QMenu*>("window-menu"); assert(windowMenu);
    assert(QMetaObject::invokeMethod(windowMenu,"aboutToShow",Qt::DirectConnection));
    QAction* entryItem=nullptr; QAction* reportItem=nullptr;
    for(auto* item:windowMenu->actions()) if(item->isCheckable() && item->property("la_document_entry").toBool()) {
        if(item->text().contains(entry->windowTitle())) entryItem=item;
        if(item->text().contains(selectedReport->windowTitle())) reportItem=item;
    }
    assert(entryItem && reportItem && reportItem->isChecked() && !entryItem->isChecked());
    entryItem->trigger(); QApplication::processEvents(); assert(activePreviewDocument()==entry);
    action(window,"Datenbankfenster\tF11")->trigger(); QApplication::processEvents();
    assert(AccessFormPreview::databaseWindowActive(&window) && explorer->hasFocus());
    reportItem->trigger(); QApplication::processEvents(); assert(activePreviewDocument()==selectedReport);
    const auto cycle=[&](QWidget* source,bool backwards,AccessFormPreview* expected) {
        QTest::keyClick(source,Qt::Key_F6,backwards ? Qt::ControlModifier|Qt::ShiftModifier : Qt::KeyboardModifiers(Qt::ControlModifier));
        assert(QTest::qWaitFor([&] { return expected ? activePreviewDocument()==expected && QApplication::activeWindow()==expected : AccessFormPreview::databaseWindowActive(&window) && explorer->hasFocus(); },3000));
    };
    auto* reportEditor=selectedReport->findChild<QLineEdit*>("access-control-editor"); assert(reportEditor);
    QApplication::setActiveWindow(selectedReport); reportEditor->setFocus(); QApplication::processEvents();
    cycle(reportEditor,false,nullptr);
    action(window,"Nächstes Fenster\tStrg+F6")->trigger(); QApplication::processEvents();
    assert(activePreviewDocument()==entry && editor->hasFocus());

    cycle(editor,false,selectedReport); assert(reportEditor->hasFocus());
    action(window,"Vorheriges Fenster\tStrg+Umschalt+F6")->trigger(); QApplication::processEvents();
    assert(activePreviewDocument()==entry && editor->hasFocus());

    cycle(editor,true,nullptr);
    cycle(explorer,true,selectedReport);
    {
        assert(seed.open());
        AccessFormPreview unrelated("unrelated","Begin Form\nBegin Section\nBegin TextBox\nName =\"other\"\nEnd\nEnd\nEnd",{},seed,&window);
        unrelated.show(); window.focusDatabaseWindow(); cycle(explorer,true,selectedReport);
        assert(unrelated.close()); seed.close();
    }
    selectedReport->hide(); window.focusDatabaseWindow();
    cycle(explorer,true,entry); assert(!selectedReport->isVisible());
    selectedReport->showMinimized(); window.focusDatabaseWindow();
    cycle(explorer,true,selectedReport); assert(!selectedReport->isMinimized());
    assert(sql.exec("SELECT value FROM records WHERE id=1") && sql.next() && sql.value(0).toString()=="fresh" && entry->hasUnsavedChanges()); sql.finish();
    assert(entry->executeProcedure("SelectEntry",arguments).status==linaccess::VbaExecutionStatus::Completed);
    phase("form focus and window cycling");
    QApplication::setActiveWindow(entry); editor->setFocus(); editor->selectAll(); QTest::keyClicks(editor,"temporary");
    root->assign("Tag",linaccess::VbaValue::string("close-cycle")); cycle(editor,false,entry);
    dispose(); assert(!selectedReport);
    reportItem->trigger(); QApplication::processEvents(); assert(activePreviewDocument()==entry);
    root->assign("Tag",linaccess::VbaValue::string("")); editor->selectAll(); QTest::keyClicks(editor,"second");
    window.focusDatabaseWindow(); cycle(explorer,true,entry); cycle(editor,false,nullptr); cycle(explorer,false,entry);
    assert(entry->executeProcedure("SelectEntry",arguments).status==linaccess::VbaExecutionStatus::Completed);
    auto command=makePreviewApplicationObject(*entry)->member("DoCmd",{}).object;
    using linaccess::VbaValue;
    const auto badSelection=[&](const std::vector<VbaValue>& values,int expected) {
        int error=0; try { command->member("SelectObject",values); } catch(const linaccess::VbaRuntimeError& failure) { error=failure.number; } assert(error==expected);
    };
    badSelection({},450); badSelection({VbaValue{}},94); badSelection({VbaValue::numeric(4)},3251);
    badSelection({VbaValue::numeric(0)},450);
    badSelection({VbaValue::numeric(0),VbaValue::string("records"),VbaValue::logical(false)},3251);
    badSelection({VbaValue::numeric(2),VbaValue::string("absent")},2450);
    badSelection({VbaValue::numeric(0),VbaValue::string("absent"),VbaValue::logical(true)},7874);
    badSelection({VbaValue::numeric(0),VbaValue::string("records"),VbaValue::string("bad")},13);
    badSelection({VbaValue::numeric(0),VbaValue::string("records"),VbaValue::logical(true),VbaValue::numeric(0)},450);
    class SelectionName final:public linaccess::VbaObject {
    public:
        int reads{};
        VbaValue scalarValue() override { ++reads; return VbaValue::string("records"); }
        VbaValue member(std::string_view,const std::vector<VbaValue>&) override { throw linaccess::VbaRuntimeError(438,"No members"); }
    };
    auto scalarName=std::make_shared<SelectionName>(); command->member("SelectObject",{VbaValue::numeric(0),VbaValue::reference(scalarName),VbaValue::logical(true)});
    assert(scalarName->reads==1 && explorer->currentItem()->data(0,Qt::UserRole+3).toString()=="records");
    assert(sql.exec("INSERT INTO _la_objects(kind,name,definition) VALUES('form','ENTRY','{}')")); action(window,"Aktualisieren")->trigger();
    int ambiguousCatalog=0; try { (void)allForms->member("Count",{}); } catch(const linaccess::VbaRuntimeError& error) { ambiguousCatalog=error.number; } assert(ambiguousCatalog==5);
    badSelection({VbaValue::numeric(2),VbaValue::string("entry"),VbaValue::logical(true)},5);
    assert(sql.exec("DELETE FROM _la_objects WHERE kind='form' AND name='ENTRY'")); action(window,"Aktualisieren")->trigger();
    assert(entry->executeProcedure("SelectEntry",arguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(entry->executeProcedure("ExplicitSave",arguments).status==linaccess::VbaExecutionStatus::Completed);
    root->assign("Tag",linaccess::VbaValue::string("hold"));
    action(window,"Alle schließen")->trigger(); dispose(); assert(entry && entry->isVisible());

    QApplication::setActiveWindow(entry); editor->setFocus(); openProject(window,second,editor); assert(db.databaseName()==first && db.isOpen() && entry && entry->isVisible());
    assert(projectMetadata->member("FullName",{}).asText()==first.toStdString());
    root->assign("Tag",linaccess::VbaValue::string(""));
    QApplication::setActiveWindow(entry); editor->setFocus(); QApplication::processEvents();
    bool retained=false;
    QTimer::singleShot(0,&window,[&] {
        auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget()); assert(box);
        dispose(); retained=entry!=nullptr; assert(retained); box->button(QMessageBox::Ok)->click();
    });
    const auto closed=entry->executeProcedure("CloseSelf",arguments); assert(closed.status==linaccess::VbaExecutionStatus::Completed && retained);
    dispose(); assert(!entry);
    assert(projectMetadata->member("FullName",{}).asText()==first.toStdString());
    assert(!catalogEntry->member("IsLoaded",{}).boolean);
    assert(catalogTable->member("Name",{}).asText()=="records" && !catalogTable->member("IsLoaded",{}).boolean);
    assert(sql.exec("SELECT value FROM records WHERE id=1") && sql.next() && sql.value(0).toString()=="second"); sql.finish();
    openArtifact(window,reportId); QPointer<AccessFormPreview> reportWindow=document("report"); assert(reportWindow && !reportWindow->isModal() && QApplication::activeModalWidget()==nullptr);
    assert(catalogReport->member("IsLoaded",{}).boolean);
    assert(reportWindow->executeProcedure("HideSelf",arguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(reportWindow->isHidden() && !makePreviewFormObject(*reportWindow)->member("Visible",{}).boolean && catalogReport->member("IsLoaded",{}).boolean);
    assert(makePreviewFormObject(*reportWindow)->member("Tag",{}).asText()=="hidden-report");
    assert(sql.exec("SELECT count(*) FROM events WHERE kind='report-deactivate'") && sql.next() && sql.value(0).toInt()>0); sql.finish();
    assert(reportWindow->executeProcedure("ShowSelf",arguments).status==linaccess::VbaExecutionStatus::Completed);
    QApplication::setActiveWindow(reportWindow); QApplication::processEvents();
    assert(makePreviewFormObject(*reportWindow)->member("Visible",{}).boolean && makePreviewFormObject(*reportWindow)->member("Tag",{}).asText()=="shown-report");
    assert(sql.exec("SELECT count(*) FROM events WHERE kind='report-activate'") && sql.next() && sql.value(0).toInt()>0); sql.finish();
    assert(reportWindow->findChild<QLineEdit*>("access-control-editor")->isReadOnly()); action(window,"Alle schließen")->trigger(); dispose(); assert(!reportWindow && window.findChild<QTabWidget*>()->count()==0);
    openArtifact(window,modalId); QPointer<AccessFormPreview> modalWindow=document("modal"); assert(modalWindow && modalWindow->isModal() && QApplication::activeModalWidget()==modalWindow);
    assert(allForms->member("Item",{linaccess::VbaValue::string("modal")}).object->member("IsLoaded",{}).boolean);
    auto* modalEditor=modalWindow->findChild<QLineEdit*>("access-control-editor"); assert(modalEditor); modalEditor->setFocus(); QTest::keyClick(modalEditor,Qt::Key_F11);
    assert(QApplication::activeModalWidget()==modalWindow && !AccessFormPreview::databaseWindowActive());
    QTest::keyClick(modalEditor,Qt::Key_O,Qt::ControlModifier); QTest::keyClick(modalEditor,Qt::Key_N,Qt::ControlModifier); assert(QApplication::activeModalWidget()==modalWindow);
    QTest::keyClick(modalEditor,Qt::Key_F6,Qt::ControlModifier); QTest::keyClick(modalEditor,Qt::Key_F6,Qt::ControlModifier|Qt::ShiftModifier);
    assert(QApplication::activeModalWidget()==modalWindow && !AccessFormPreview::databaseWindowActive());
    selection=modalWindow->executeProcedure("SelectTable",arguments); assert(selection.status==linaccess::VbaExecutionStatus::Error && selection.errorNumber==2046 && QApplication::activeModalWidget()==modalWindow);
    assert(modalWindow->close()); dispose(); assert(!modalWindow && QApplication::activeModalWidget()==nullptr);
    openArtifact(window,cancelId); assert(!document("cancel") && QApplication::activeModalWidget()==nullptr);
    phase("document selection and close");
    openProject(window,first,explorer); // Same filename still starts a new project generation.
    bool staleProject=false;
    try { (void)projectMetadata->member("FullName",{}); } catch(const linaccess::VbaRuntimeError& error) { staleProject=error.number==3420; }
    assert(staleProject);
    int staleData=0; try { (void)allTables->member("Count",{}); } catch(const linaccess::VbaRuntimeError& error) { staleData=error.number; } assert(staleData==3420);
    int staleCatalog=0; try { (void)catalogEntry->member("IsLoaded",{}); } catch(const linaccess::VbaRuntimeError& error) { staleCatalog=error.number; } assert(staleCatalog==3420);
    openArtifact(window,formId); auto* reopenedEntry=document("entry"); assert(reopenedEntry);
    auto reopenedProject=makePreviewApplicationObject(*reopenedEntry)->member("CurrentProject",{}).object;
    assert(reopenedProject!=projectMetadata && reopenedProject->member("FullName",{}).asText()==first.toStdString());
    assert(reopenedEntry->close()); dispose();
    openProject(window,second,explorer); assert(QSqlDatabase::database("linaccess-main").databaseName()==second);
    staleProject=false;
    try { (void)reopenedProject->member("FullName",{}); } catch(const linaccess::VbaRuntimeError& error) { staleProject=error.number==3420; }
    assert(staleProject);
    const auto third=temporary.filePath("third.linaccess"); bool created=false;
    QTimer::singleShot(0,&window,[&] { auto* dialog=qobject_cast<QFileDialog*>(QApplication::activeModalWidget()); assert(dialog); created=true; dialog->selectFile(third); static_cast<QDialog*>(dialog)->accept(); });
    QTest::keyClick(explorer,Qt::Key_N,Qt::ControlModifier);
    assert(created && QFileInfo::exists(third) && QSqlDatabase::database("linaccess-main").databaseName()==third);
    {
        AccessFormPreview probe("empty_catalog_probe",QByteArray("Begin Form\nEnd\n"),{},QSqlDatabase::database("linaccess-main"),&window);
        auto emptyProject=makePreviewApplicationObject(probe)->member("CurrentProject",{}).object;
        assert(emptyProject->member("AllForms",{}).object->member("Count",{}).asNumber()==0 && emptyProject->member("AllReports",{}).object->member("Count",{}).asNumber()==0);
        auto emptyData=makePreviewApplicationObject(probe)->member("CurrentData",{}).object;
        assert(emptyData->member("AllTables",{}).object->member("Count",{}).asNumber()==0 && emptyData->member("AllQueries",{}).object->member("Count",{}).asNumber()==0);
    }
    const auto hash=[&] { QFile input(first); assert(input.open(QIODevice::ReadOnly)); return QCryptographicHash::hash(input.readAll(),QCryptographicHash::Sha256); };
    const auto beforeRefusal=hash(); bool refused=false;
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=qobject_cast<QFileDialog*>(QApplication::activeModalWidget()); assert(dialog);
        dialog->setOption(QFileDialog::DontConfirmOverwrite,true); dialog->selectFile(first);
        QTimer::singleShot(0,&window,[&] { auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget()); assert(box); refused=true; box->accept(); });
        static_cast<QDialog*>(dialog)->accept();
    });
    QTest::keyClick(explorer,Qt::Key_N,Qt::ControlModifier);
    assert(refused && hash()==beforeRefusal && QSqlDatabase::database("linaccess-main").databaseName()==third);
    phase("project reopening and creation");
    {
        const auto active=db.databaseName(),title=window.windowTitle();
        const auto generation=window.property("la_project_generation");
        const auto missing=temporary.filePath("missing.linaccess");
        const auto plain=temporary.filePath("other SQLite.linaccess");
        const auto corrupt=temporary.filePath("conflicting catalog.linaccess");
        {
            auto probe=QSqlDatabase::addDatabase("QSQLITE","external-launch-probe");
            probe.setDatabaseName(plain);assert(probe.open());
            {QSqlQuery q(probe);assert(q.exec("CREATE TABLE ordinary(id INTEGER PRIMARY KEY)") && q.exec("INSERT INTO ordinary VALUES(1)"));}
            probe.close();probe.setDatabaseName(corrupt);assert(probe.open());
            {QSqlQuery q(probe);assert(q.exec("CREATE TABLE _la_objects(wrong TEXT)"));}
            probe.close();
            // The no-create URI boundary also refuses an absent path
            // independently of the earlier read-only preflight.
            assert(!linaccess::openExistingProjectConnection(probe,missing).isEmpty() && !QFileInfo::exists(missing));
        }
        QSqlDatabase::removeDatabase("external-launch-probe");
        const auto digest=[](const QString& path){QFile f(path);assert(f.open(QIODevice::ReadOnly));return QCryptographicHash::hash(f.readAll(),QCryptographicHash::Sha256);};
        const auto plainHash=digest(plain),corruptHash=digest(corrupt);
        for(const auto& path:{missing,plain,corrupt}) {
            bool refusedLaunch=false;QTimer::singleShot(0,&window,[&] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box);refusedLaunch=true;box->accept();});
            assert(!window.openNativeProjectFile(path) && refusedLaunch && db.databaseName()==active &&
                window.windowTitle()==title && window.property("la_project_generation")==generation && db.isOpen());
        }
        assert(!QFileInfo::exists(missing) && digest(plain)==plainHash && digest(corrupt)==corruptHash);
        assert(!linaccess::inspectProjectFile(plain,true).isEmpty() && linaccess::inspectProjectFile(plain,false).isEmpty());
        assert(!linaccess::inspectProjectFile(corrupt,false).isEmpty());
        const auto special=temporary.filePath("native # 100% ?.linaccess");
        assert(QFile::copy(third,special));const auto before=digest(special);
        assert(linaccess::inspectProjectFile(special,true).isEmpty());
        assert(window.openNativeProjectFile(special) && db.databaseName()==special && window.windowTitle().contains(QFileInfo(special).fileName()));
        QSqlQuery physical(db);assert(physical.exec("PRAGMA database_list") && physical.next() && physical.value(2).toString()==special);physical.finish();
        assert(digest(special)==before);openProject(window,third,explorer);assert(db.databaseName()==third);
    }
    phase("strict file launch, physical path and refusal without project replacement");
    exerciseQueryEditor(window,db);
    phase("query editor");
    exerciseVisualQueryDesigner(window,db);
    phase("visual query designer");
    exerciseNativeDebugOutput(window,db);
    exerciseNativeProperties(db);
    exerciseNativeStaticProcedures(db);
    phase("native module diagnostics, properties and static procedures");
    exerciseNativeClasses(window,db);
    phase("native classes");
    exerciseTableSave(window,db);
    exerciseReferenceDatasheet();
    phase("datasheet save and reference cases");
    exerciseDatasheetOutput(window,db);
    exerciseDatasheetPageSetup(window,db);
    phase("datasheet printing and page setup");
    exerciseTableReplace(window,db);
    exerciseTableMultiDelete(window,db);
    exerciseRecordEscape(window,db);
    exercisePageNavigation(window,db);
    phase("datasheet editing and navigation");
    exerciseDateDefaultBuffers();
    exerciseCalculatedTableDefaultBuffers();
    phase("date and calculated default buffers");
    exerciseScalarRelationDesigner(window,5);
    exerciseScalarRelationDesigner(window,6);
    exerciseScalarRelationDesigner(window,8);
    exerciseScalarRelationDesigner(window,20);
    phase("scalar relation designer cases");
    exerciseStoredForm(window,db,phase);
    phase("stored form layouts and controls");
    exerciseStoredReport(window,db);phase("before-table-wizard");
    {
        QTimer::singleShot(0,&window,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget()); assert(dialog && dialog->objectName()=="native-table-designer");
            dialog->findChild<QLineEdit*>("native-table-name")->setText("authored_defaults");
            auto* grid=dialog->findChild<QTableWidget*>("native-table-fields"); assert(grid && grid->columnCount()==8);
            grid->item(0,0)->setText("qty"); qobject_cast<QComboBox*>(grid->cellWidget(0,1))->setCurrentText("INTEGER");
            grid->item(0,2)->setText("ja"); grid->item(0,3)->setText("Now()");
            auto* buttons=dialog->findChild<QDialogButtonBox*>(); assert(buttons);
            QTimer::singleShot(0,dialog,[] { auto* error=qobject_cast<QMessageBox*>(QApplication::activeModalWidget()); assert(error); error->accept(); });
            buttons->button(QDialogButtonBox::Save)->click();
            assert(dialog->isVisible() && grid->item(0,0)->text()=="qty" && !db.tables().contains("authored_defaults"));
            grid->item(0,3)->setText("=7"); dialog->findChild<QPushButton*>("native-table-add-field")->click();
            grid->item(1,0)->setText("label"); grid->item(1,3)->setText("\"ui value\"");grid->item(1,4)->setText("12");
            dialog->findChild<QPushButton*>("native-table-add-field")->click();
            grid->item(2,0)->setText("enabled"); qobject_cast<QComboBox*>(grid->cellWidget(2,1))->setCurrentText("BOOLEAN"); grid->item(2,3)->setText("True");
            dialog->findChild<QPushButton*>("native-table-add-field")->click();grid->item(3,0)->setText("sample");qobject_cast<QComboBox*>(grid->cellWidget(3,1))->setCurrentText("SINGLE");grid->item(3,3)->setText("0.1");dialog->findChild<QPushButton*>("native-table-add-field")->click();grid->item(4,0)->setText("moment");qobject_cast<QComboBox*>(grid->cellWidget(4,1))->setCurrentText("DATE");grid->item(4,3)->setText("=#2026-11-08#");
            dialog->findChild<QPushButton*>("native-table-add-field")->click();grid->item(5,0)->setText("wizard_currency");auto* currencyType=qobject_cast<QComboBox*>(grid->cellWidget(5,1));currencyType->setCurrentText("CURRENCY");assert(currencyType->currentText()=="CURRENCY");grid->item(5,3)->setText("1.23455");
            grid->item(1,4)->setText("0");
            QTimer::singleShot(0,dialog,[] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box);box->accept();});
            buttons->button(QDialogButtonBox::Save)->click();
            assert(dialog->isVisible() && !db.tables().contains("authored_defaults") && grid->item(1,3)->text()=="\"ui value\"");
            grid->item(1,4)->setText("12");qobject_cast<QCheckBox*>(grid->cellWidget(1,5))->setChecked(false);
            QTimer::singleShot(0,dialog,[] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box);box->accept();});buttons->button(QDialogButtonBox::Save)->click();assert(dialog->isVisible() && !db.tables().contains("authored_defaults") && grid->item(5,3)->text()=="1.23455");
            grid->item(5,3)->setText("1.2345");buttons->button(QDialogButtonBox::Save)->click();
        });
        action(window,"+ Tabelle")->trigger();phase("after-table-wizard");
        QSqlQuery authored(db); assert(authored.exec("INSERT INTO authored_defaults DEFAULT VALUES"));
        QTimer::singleShot(0,&window,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-table-designer");dialog->findChild<QLineEdit*>("native-table-name")->setText("authored_manual_id");auto* grid=dialog->findChild<QTableWidget*>("native-table-fields");grid->item(0,0)->setText("id");grid->item(0,3)->setText("\"manual\"");auto* automatic=dialog->findChild<QCheckBox*>("native-table-automatic-key");assert(automatic && automatic->isChecked());auto* save=dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Save);
            QTimer::singleShot(0,dialog,[] {auto* error=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(error);error->accept();});save->click();assert(dialog->isVisible() && !db.tables().contains("authored_manual_id") && grid->item(0,0)->text()=="id");automatic->setChecked(false);save->click();
        });action(window,"+ Tabelle")->trigger();
        assert(authored.exec("PRAGMA table_info('authored_manual_id')") && authored.next() && authored.value(1).toString()=="id" && authored.value(5).toInt()==0 && !authored.next());authored.finish();assert(authored.exec("INSERT INTO authored_manual_id DEFAULT VALUES"));assert(authored.exec("SELECT id FROM authored_manual_id") && authored.next() && authored.value(0).toString()=="manual");authored.finish();assert(linaccess::jetLongAccessColumns(db,"authored_manual_id").isEmpty());

        QTimer::singleShot(0,&window,[&] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-table-designer");dialog->findChild<QLineEdit*>("native-table-name")->setText("authored_id_only");dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Save)->click();});action(window,"+ Tabelle")->trigger();assert(authored.exec("INSERT INTO authored_id_only DEFAULT VALUES"));assert(authored.exec("SELECT id FROM authored_id_only") && authored.next() && authored.value(0).toInt()==1);authored.finish();assert(linaccess::jetLongAccessColumns(db,"authored_id_only").contains("id"));
        QTimer::singleShot(0,&window,[&]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-table-designer");
            dialog->findChild<QLineEdit*>("native-table-name")->setText("authored_decimal");
            auto* grid=dialog->findChild<QTableWidget*>("native-table-fields");auto* save=dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Save);
            grid->item(0,0)->setText("precise");qobject_cast<QComboBox*>(grid->cellWidget(0,1))->setCurrentText("DECIMAL");
            assert(grid->item(0,6)->flags().testFlag(Qt::ItemIsEditable)&&grid->item(0,7)->flags().testFlag(Qt::ItemIsEditable));
            grid->item(0,6)->setText("28");grid->item(0,7)->setText("29");grid->item(0,3)->setText("=9007199254740993.0001");grid->item(0,2)->setText("ja");
            QTimer::singleShot(0,dialog,[]{auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box);box->accept();});save->click();assert(dialog->isVisible()&&!db.tables().contains("authored_decimal"));
            grid->item(0,7)->setText("3");
            QTimer::singleShot(0,dialog,[]{auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box);box->accept();});save->click();assert(dialog->isVisible()&&!db.tables().contains("authored_decimal"));
            grid->item(0,7)->setText("4");
            dialog->findChild<QPushButton*>("native-table-add-field")->click();grid->item(1,0)->setText("label");grid->item(1,3)->setText("\"text\"");save->click();
        });action(window,"+ Tabelle")->trigger();
        assert(authored.exec("INSERT INTO authored_decimal DEFAULT VALUES"));assert(authored.exec("SELECT id,precise,label FROM authored_decimal")&&authored.next()&&authored.value(0).toInt()==1&&linaccess::qtFieldText(authored.value(1),"DECIMAL_EXACT")=="9007199254740993.0001"&&authored.value(2).toString()=="text");authored.finish();
        {linaccess::AccessTableModel model(nullptr,db);model.setTable("authored_decimal");model.setEditStrategy(QSqlTableModel::OnManualSubmit);assert(model.select());
            const auto cell=model.index(0,model.fieldIndex("precise"));assert(model.setData(cell,"-9007199254740993.0001")&&!model.setData(cell,"0.00001"));assert(model.submitTransactionally());}
        assert(authored.exec("SELECT precise FROM authored_decimal")&&authored.next()&&linaccess::qtFieldText(authored.value(0),"DECIMAL_EXACT")=="-9007199254740993.0001");authored.finish();
        QTimer::singleShot(0,&window,[&]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-field-designer");
            auto* list=dialog->findChild<QTableWidget*>("native-field-list");assert(list&&list->rowCount()==3);
            auto* create=dialog->findChild<QPushButton*>("native-field-create");auto* type=dialog->findChild<QComboBox*>("native-field-type");
            auto* precision=dialog->findChild<QSpinBox*>("native-field-decimal-precision"),*scale=dialog->findChild<QSpinBox*>("native-field-decimal-scale");
            assert(type->findData(20)>=0&&!precision->isEnabled()&&!scale->isEnabled());type->setCurrentIndex(type->findData(20));assert(precision->isEnabled()&&scale->isEnabled()&&dialog->findChild<QLineEdit*>("native-field-validation")->isEnabled());
            dialog->findChild<QLineEdit*>("native-field-name")->setText("fraction");dialog->findChild<QLineEdit*>("native-field-default")->setText("-0.0000000000000000000000000001");
            const QString decimalRule="Between -0.0000000000000000000000000001 And 0.1234567890123456789012345678 Or Is Null";
            dialog->findChild<QLineEdit*>("native-field-validation")->setText(decimalRule);dialog->findChild<QLineEdit*>("native-field-validation-text")->setText("Exakt prüfen");

            precision->setValue(4);scale->setValue(5);
            QTimer::singleShot(0,dialog,[]{auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box);box->accept();});create->click();assert(list->rowCount()==3&&db.record("authored_decimal").count()==3);
            precision->setValue(28);scale->setValue(28);create->click();assert(list->rowCount()==4&&db.record("authored_decimal").count()==4);
            for(int row=0;row<list->rowCount();++row)if(list->item(row,0)->text()=="fraction")list->setCurrentCell(row,0);
            assert(list->item(list->currentRow(),1)->text().contains("Decimal")&&list->item(list->currentRow(),2)->text().contains("Präzision 28")&&list->item(list->currentRow(),2)->text().contains("Dezimalstellen 28"));
            dialog->findChild<QTabWidget*>("native-field-editor-tabs")->setCurrentIndex(1);
            auto* initial=dialog->findChild<QLineEdit*>("native-field-property-default");assert(initial->isEnabled()&&initial->text()=="-0.0000000000000000000000000001");
            auto* decimalRuleEditor=dialog->findChild<QLineEdit*>("native-field-property-validation");assert(decimalRuleEditor->isEnabled()&&decimalRuleEditor->text()==decimalRule);
            decimalRuleEditor->setText(">=0");
            QTimer::singleShot(0,dialog,[]{auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box);box->accept();});dialog->findChild<QPushButton*>("native-field-property-save")->click();
            auto actualField=linaccess::makeDaoDatabase(db)->member("TableDefs",{linaccess::VbaValue::string("authored_decimal")}).object->member("Fields",{linaccess::VbaValue::string("fraction")}).object;
            assert(actualField->member("ValidationRule",{}).asText()==decimalRule.toStdString());decimalRuleEditor->setText(decimalRule);

            initial->setText("0.1234567890123456789012345678");dialog->findChild<QCheckBox*>("native-field-property-required")->setChecked(true);dialog->findChild<QPushButton*>("native-field-property-save")->click();assert(initial->text()=="0.1234567890123456789012345678");
            auto* p=dialog->findChild<QSpinBox*>("native-field-property-decimal-precision"),*s=dialog->findChild<QSpinBox*>("native-field-property-decimal-scale");auto* changeShape=dialog->findChild<QPushButton*>("native-field-change-decimal-shape");
            assert(changeShape->isEnabled()&&p->value()==28&&s->value()==28);s->setValue(27);
            QTimer::singleShot(0,dialog,[]{auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box);box->accept();});changeShape->click();
            assert(linaccess::nativeTableDecimalTypes(db,"authored_decimal").value("fraction")==qMakePair(28,28));
            for(int row=0;row<list->rowCount();++row)if(list->item(row,0)->text()=="precise")list->setCurrentCell(row,0);
            assert(changeShape->isEnabled()&&p->value()==28&&s->value()==4);s->setValue(5);changeShape->click();
            assert(s->value()==5&&list->item(list->currentRow(),2)->text().contains("Dezimalstellen 5")&&linaccess::nativeTableDecimalTypes(db,"authored_decimal").value("precise")==qMakePair(28,5));
            s->setValue(3);QTimer::singleShot(0,dialog,[]{auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box);box->accept();});changeShape->click();
            assert(linaccess::nativeTableDecimalTypes(db,"authored_decimal").value("precise")==qMakePair(28,5));
            dialog->reject();
        });linaccess::editNativeFields(&window,db,"authored_decimal");
        assert(authored.exec("SELECT precise,fraction FROM authored_decimal WHERE id=1")&&authored.next()&&linaccess::qtFieldText(authored.value(0),"DECIMAL_EXACT")=="-9007199254740993.0001"&&linaccess::qtFieldText(authored.value(1),"DECIMAL_EXACT")=="-0.0000000000000000000000000001");authored.finish();
        assert(authored.exec("INSERT INTO authored_decimal DEFAULT VALUES"));assert(authored.exec("SELECT precise,fraction FROM authored_decimal WHERE id=2")&&authored.next()&&linaccess::qtFieldText(authored.value(0),"DECIMAL_EXACT")=="9007199254740993.0001"&&linaccess::qtFieldText(authored.value(1),"DECIMAL_EXACT")=="0.1234567890123456789012345678");authored.finish();
        assert(authored.prepare("UPDATE authored_decimal SET fraction=? WHERE id=2"));authored.addBindValue(linaccess::sqlDecimalFieldValue(linaccess::decimalLiteral("0.1234567890123456789012345679"),28,28));assert(!authored.exec());authored.finish();


        assert(authored.exec("SELECT qty,label,enabled FROM authored_defaults") && authored.next());
        assert(authored.value(0).toInt()==7 && authored.value(1).toString()=="ui value" && authored.value(2).toInt()==-1); authored.finish();
        auto wizardTable=linaccess::makeDaoDatabase(db)->member("TableDefs",{linaccess::VbaValue::string("authored_defaults")}).object;assert(wizardTable->member("Fields",{linaccess::VbaValue::string("moment")}).object->member("DefaultValue",{}).asText()=="=#2026-11-08#");auto wizardMoney=wizardTable->member("Fields",{linaccess::VbaValue::string("wizard_currency")}).object;assert(wizardMoney->member("Type",{}).asNumber()==5 && wizardMoney->member("Size",{}).asNumber()==8);
        assert(authored.exec("SELECT wizard_currency FROM authored_defaults") && authored.next() && linaccess::qtFieldValue(authored.value(0),"CURRENCY_REAL").currencyUnits==12345);authored.finish();
        phase("before made-table GUI field design");
        const auto makeDao=linaccess::makeDaoDatabase(db);
        makeDao->member("Execute",{linaccess::VbaValue::string("SELECT label,qty,wizard_currency,moment INTO authored_make_design FROM authored_defaults")});
        assert(linaccess::nativeFieldHasExactCurrencyStorage(db,"authored_make_design","wizard_currency")&&linaccess::nativeFieldHasCanonicalDateStorage(db,"authored_make_design","moment"));
        QTimer::singleShot(0,&window,[&]{
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-field-designer");
            auto* list=dialog->findChild<QTableWidget*>("native-field-list");assert(list&&list->rowCount()==4);
            auto select=[&](const QString& name){for(int row=0;row<list->rowCount();++row)if(list->item(row,0)->text()==name){list->setCurrentCell(row,0);return;}assert(false);};
            dialog->findChild<QTabWidget*>("native-field-editor-tabs")->setCurrentIndex(1);
            auto* def=dialog->findChild<QLineEdit*>("native-field-property-default");
            auto* save=dialog->findChild<QPushButton*>("native-field-property-save");
            select("label");auto* size=dialog->findChild<QSpinBox*>("native-field-property-size");
            assert(size->isEnabled()&&size->value()==12&&def->isEnabled()&&def->text().isEmpty());
            assert(!dialog->findChild<QCheckBox*>("native-field-property-required")->isChecked());
            size->setValue(16);def->setText("\"copy value\"");dialog->findChild<QCheckBox*>("native-field-property-required")->setChecked(true);save->click();
            assert(size->value()==16&&def->text()=="\"copy value\"");
            select("wizard_currency");assert(def->isEnabled()&&def->text().isEmpty()&&list->item(list->currentRow(),1)->text().contains("Währung"));
            def->setText("2.3456");save->click();assert(def->text()=="2.3456");
            select("moment");assert(def->isEnabled()&&def->text().isEmpty());
            def->setText("=#2026-12-29#");save->click();assert(def->text()=="=#2026-12-29#");
            dialog->reject();
        });linaccess::editNativeFields(&window,db,"authored_make_design");
        auto madeDesign=makeDao->member("TableDefs",{linaccess::VbaValue::string("authored_make_design")}).object;
        assert(madeDesign->member("Fields",{linaccess::VbaValue::string("label")}).object->member("Size",{}).asNumber()==16);
        makeDao->member("Execute",{linaccess::VbaValue::string("INSERT INTO authored_make_design DEFAULT VALUES")});
        assert(authored.exec("SELECT label,qty,wizard_currency,moment FROM authored_make_design ORDER BY rowid")&&authored.next()&&authored.value(0).toString()=="ui value"&&authored.value(1).toInt()==7&&linaccess::qtFieldValue(authored.value(2),"CURRENCY_REAL").currencyUnits==12345&&authored.value(3).toString()=="2026-11-08 00:00:00");
        assert(authored.next()&&authored.value(0).toString()=="copy value"&&authored.value(1).isNull()&&linaccess::qtFieldValue(authored.value(2),"CURRENCY_REAL").currencyUnits==23456&&authored.value(3).toString()=="2026-12-29 00:00:00"&&!authored.next());authored.finish();
        makeDao->member("Execute",{linaccess::VbaValue::string("DROP TABLE authored_make_design")});
        phase("made-table currency date design");
        wizardTable->member("Fields",{}).object->member("Delete",{linaccess::VbaValue::string("wizard_currency")});
        assert(linaccess::jetLongAccessColumns(db,"authored_defaults").contains("id"));
        assert(authored.exec("SELECT sample FROM authored_defaults") && authored.next() && authored.value(0).toDouble()==static_cast<double>(0.1f));authored.finish();assert(authored.exec("SELECT moment FROM authored_defaults") && authored.next() && authored.value(0).toString()=="2026-11-08 00:00:00");authored.finish();
        {linaccess::AccessTableModel model(nullptr,db);model.setTable("authored_defaults");model.setEditStrategy(QSqlTableModel::OnManualSubmit);assert(model.select());const auto cell=model.index(0,model.fieldIndex("sample"));assert(model.setData(cell,"0.2") && !model.setData(cell,"1e40"));assert(model.submitTransactionally());}
        assert(authored.exec("SELECT sample FROM authored_defaults") && authored.next() && authored.value(0).toDouble()==static_cast<double>(0.2f));authored.finish();
        auto definition=linaccess::makeDaoDatabase(db)->member("TableDefs",{linaccess::VbaValue::string("authored_defaults")}).object;
        auto labelField=definition->member("Fields",{linaccess::VbaValue::string("label")}).object;
        assert(labelField->member("Type",{}).asNumber()==10 && labelField->member("Size",{}).asNumber()==12);assert(!labelField->member("AllowZeroLength",{}).truthy());
        assert(definition->member("Fields",{linaccess::VbaValue::string("qty")}).object->member("Type",{}).asNumber()==4);
        auto primary=definition->member("Indexes",{linaccess::VbaValue::string("PrimaryKey")}).object;
        assert(primary->member("Primary",{}).truthy());
        auto extraIndex=definition->member("CreateIndex",{linaccess::VbaValue::string("LabelIndex")}).object;
        extraIndex->member("Fields",{}).object->member("Append",{extraIndex->member("CreateField",{linaccess::VbaValue::string("label")})});
        definition->member("Indexes",{}).object->member("Append",{linaccess::VbaValue::reference(extraIndex)});
        assert(definition->member("Indexes",{}).object->member("Count",{}).asNumber()==2);
        auto cursor=linaccess::makeDaoDatabase(db)->member("OpenRecordset",{linaccess::VbaValue::string("authored_defaults")}).object;
        cursor->member("AddNew",{});assert(cursor->item("id").asNumber()==2 && cursor->item("id").numericType==linaccess::VbaValue::NumericType::Long);cursor->member("CancelUpdate",{});
        cursor->member("AddNew",{});assert(cursor->item("id").asNumber()==3);cursor->member("Update",{});cursor->member("Close",{});
        assert(authored.exec("SELECT COUNT(*) FROM authored_defaults WHERE id=2") && authored.next() && authored.value(0).toInt()==0);authored.finish();
        phase("table defaults, keys and record insertion");
        const auto matching=explorer->findItems("authored_defaults",Qt::MatchExactly|Qt::MatchRecursive,0);assert(matching.size()==1);explorer->setCurrentItem(matching.front());
        QTimer::singleShot(0,&window,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-index-designer");
            auto* list=dialog->findChild<QListWidget*>("native-index-list");assert(list && list->count()==2);
            dialog->findChild<QLineEdit*>("native-index-name")->setText("QtyDescending");
            auto* grid=dialog->findChild<QTableWidget*>("native-index-fields");assert(grid && grid->rowCount()==1);
            qobject_cast<QComboBox*>(grid->cellWidget(0,0))->setCurrentText("qty");qobject_cast<QComboBox*>(grid->cellWidget(0,1))->setCurrentIndex(1);
            dialog->findChild<QPushButton*>("native-index-create")->click();assert(list->count()==3);
            for(int row=0;row<list->count();++row) if(list->item(row)->data(Qt::UserRole).toString()=="QtyDescending") list->setCurrentRow(row);
            QTimer::singleShot(0,dialog,[] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box);box->button(QMessageBox::Yes)->click();});
            dialog->findChild<QPushButton*>("native-index-delete")->click();assert(list->count()==2);
            phase("index creation and deletion");
            for(int row=0;row<list->count();++row) if(list->item(row)->data(Qt::UserRole).toString()=="PrimaryKey") list->setCurrentRow(row);
            QTimer::singleShot(0,dialog,[] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box);box->button(QMessageBox::Yes)->click();});dialog->findChild<QPushButton*>("native-index-delete")->click();assert(list->count()==1);
            dialog->findChild<QCheckBox*>("native-index-primary")->setChecked(true);dialog->findChild<QLineEdit*>("native-index-name")->setText("PrimaryKey");qobject_cast<QComboBox*>(grid->cellWidget(0,0))->setCurrentText("id");qobject_cast<QComboBox*>(grid->cellWidget(0,1))->setCurrentIndex(0);
            QTimer::singleShot(0,dialog,[] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());if(box && box->windowTitle()=="Index konnte nicht geändert werden") {std::cerr<<"Primary GUI error: "<<box->text().toStdString()<<"\n";box->accept();}});dialog->findChild<QPushButton*>("native-index-create")->click();assert(list->count()==2);
            dialog->findChild<QCheckBox*>("native-index-primary")->setChecked(false);dialog->findChild<QCheckBox*>("native-index-unique")->setChecked(false);dialog->findChild<QCheckBox*>("native-index-required")->setChecked(true);dialog->findChild<QLineEdit*>("native-index-name")->setText("LabelRequired");qobject_cast<QComboBox*>(grid->cellWidget(0,0))->setCurrentText("label");dialog->findChild<QPushButton*>("native-index-create")->click();assert(list->count()==3);
            QSqlQuery requiredState(db);assert(requiredState.exec("PRAGMA table_info(authored_defaults)"));bool labelRequired=false;while(requiredState.next()) if(requiredState.value(1).toString()=="label") labelRequired=requiredState.value(3).toBool();assert(labelRequired);requiredState.finish();
            for(int row=0;row<list->count();++row) if(list->item(row)->data(Qt::UserRole).toString()=="LabelRequired") list->setCurrentRow(row);QTimer::singleShot(0,dialog,[] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box);box->button(QMessageBox::Yes)->click();});dialog->findChild<QPushButton*>("native-index-delete")->click();assert(list->count()==2);
            assert(requiredState.exec("PRAGMA table_info(authored_defaults)"));labelRequired=false;while(requiredState.next()) if(requiredState.value(1).toString()=="label") labelRequired=requiredState.value(3).toBool();assert(!labelRequired);requiredState.finish();
            dialog->findChild<QCheckBox*>("native-index-required")->setChecked(false);
            auto* ignore=dialog->findChild<QCheckBox*>("native-index-ignore-nulls");assert(ignore&&ignore->isEnabled());ignore->setChecked(true);dialog->findChild<QLineEdit*>("native-index-name")->setText("LabelWithoutNull");
            QTimer::singleShot(0,dialog,[] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());if(box&&box->windowTitle()=="Index konnte nicht geändert werden") {std::cerr<<"IgnoreNulls GUI error: "<<box->text().toStdString()<<"\n";box->accept();}});
            dialog->findChild<QPushButton*>("native-index-create")->click();assert(list->count()==3);
            assert(requiredState.exec("PRAGMA index_list(authored_defaults)"));bool partial=false;while(requiredState.next())if(requiredState.value(1).toString()=="authored_defaults_LabelWithoutNull")partial=requiredState.value(4).toBool();assert(partial);requiredState.finish();
            for(int row=0;row<list->count();++row)if(list->item(row)->data(Qt::UserRole).toString()=="LabelWithoutNull"){assert(list->item(row)->text().contains("ohne Nullwerte"));list->setCurrentRow(row);}QTimer::singleShot(0,dialog,[] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box);box->button(QMessageBox::Yes)->click();});dialog->findChild<QPushButton*>("native-index-delete")->click();assert(list->count()==2);
            dialog->reject();
        });
        auto* editIndexes=window.findChild<QAction*>("native-table-indexes");assert(editIndexes);auto* refreshedMenu=window.findChild<QMenu*>("native-view-menu");assert(refreshedMenu&&QMetaObject::invokeMethod(refreshedMenu,"aboutToShow",Qt::DirectConnection)&&editIndexes->isEnabled());editIndexes->trigger();
        assert(authored.exec("SELECT COUNT(*) FROM authored_defaults") && authored.next() && authored.value(0).toInt()==2);authored.finish();
        phase("index design");
        QTimer::singleShot(0,&window,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-field-designer");
            auto* list=dialog->findChild<QTableWidget*>("native-field-list");assert(list && list->rowCount()==6);
            dialog->findChild<QLineEdit*>("native-field-name")->setText("ExtraNote");
            dialog->findChild<QSpinBox*>("native-field-size")->setValue(8);
            dialog->findChild<QLineEdit*>("native-field-default")->setText("\"note\"");
            auto* textRule=dialog->findChild<QLineEdit*>("native-field-validation");assert(textRule && textRule->isEnabled());textRule->setText(R"RULE(Like "n*")RULE");
            dialog->findChild<QLineEdit*>("native-field-validation-text")->setText("Text prüfen");
            dialog->findChild<QPushButton*>("native-field-create")->click();assert(list->rowCount()==7);
            QSqlQuery values(db);assert(!values.exec("UPDATE authored_defaults SET ExtraNote='bad'") && values.lastError().databaseText().contains("Text prüfen"));values.finish();assert(values.exec("SELECT COUNT(*) FROM authored_defaults WHERE ExtraNote='note'") && values.next() && values.value(0).toInt()==2);values.finish();
            for(int row=0;row<list->rowCount();++row) if(list->item(row,0)->text()=="ExtraNote") list->setCurrentCell(row,0);
            dialog->findChild<QTabWidget*>("native-field-editor-tabs")->setCurrentIndex(1);
            dialog->findChild<QCheckBox*>("native-field-property-allow-zero")->setChecked(false);dialog->findChild<QSpinBox*>("native-field-property-size")->setValue(12);dialog->findChild<QCheckBox*>("native-field-property-required")->setChecked(true);dialog->findChild<QLineEdit*>("native-field-property-default")->setText("\"future\"");
            auto* attachedTextRule=dialog->findChild<QLineEdit*>("native-field-property-validation");assert(attachedTextRule && attachedTextRule->isEnabled() && attachedTextRule->text()==R"RULE(Like "n*")RULE");
            attachedTextRule->setText(R"RULE(In ("note","future"))RULE");
            dialog->findChild<QLineEdit*>("native-field-property-validation-text")->setText("Notiz prüfen");
            QTimer::singleShot(0,dialog,[] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());if(box && box->windowTitle()=="Feld konnte nicht geändert werden") {std::cerr<<"Field property GUI error: "<<box->text().toStdString()<<"\n";box->accept();}});
            dialog->findChild<QPushButton*>("native-field-property-save")->click();
            auto propertyField=linaccess::makeDaoDatabase(db)->member("TableDefs",{linaccess::VbaValue::string("authored_defaults")}).object->member("Fields",{linaccess::VbaValue::string("ExtraNote")}).object;
            assert(propertyField->member("Size",{}).asNumber()==12 && propertyField->member("Required",{}).truthy());assert(!propertyField->member("AllowZeroLength",{}).truthy());
            assert(propertyField->member("ValidationRule",{}).asText()==R"RULE(In ("note","future"))RULE");
            assert(!values.exec("UPDATE authored_defaults SET ExtraNote='new'") && values.lastError().databaseText().contains("Notiz prüfen"));values.finish();
            assert(values.exec("SELECT COUNT(*) FROM authored_defaults WHERE ExtraNote='note'") && values.next() && values.value(0).toInt()==2);values.finish();
            phase("new-field properties");
            dialog->findChild<QLineEdit*>("native-field-rename-name")->setText("RenamedNote");
            QTimer::singleShot(0,dialog,[] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());if(box && box->windowTitle()=="Feld konnte nicht geändert werden") {std::cerr<<"Field rename GUI error: "<<box->text().toStdString()<<"\n";box->accept();}});
            dialog->findChild<QPushButton*>("native-field-rename")->click();assert(list->item(list->currentRow(),0)->text()=="RenamedNote");
            assert(values.exec("SELECT COUNT(*) FROM authored_defaults WHERE RenamedNote='note'") && values.next() && values.value(0).toInt()==2);values.finish();assert(!values.exec("INSERT INTO authored_defaults(RenamedNote) VALUES('')"));assert(!values.exec("UPDATE authored_defaults SET RenamedNote='bad'") && values.lastError().databaseText().contains("Notiz prüfen"));values.finish();
            QTimer::singleShot(0,dialog,[] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box);box->button(QMessageBox::Yes)->click();});
            dialog->findChild<QPushButton*>("native-field-delete")->click();assert(list->rowCount()==6);
            phase("field rename and deletion");
            for(int row=0;row<list->rowCount();++row) if(list->item(row,0)->text()=="qty") list->setCurrentCell(row,0);auto* rule=dialog->findChild<QLineEdit*>("native-field-property-validation");assert(rule && rule->isEnabled());rule->setText("Between 0 And 10");dialog->findChild<QLineEdit*>("native-field-property-validation-text")->setText("Bereich für Menge beachten");dialog->findChild<QPushButton*>("native-field-property-save")->click();assert(list->item(list->currentRow(),5)->text()=="Between 0 And 10");assert(!values.exec("UPDATE authored_defaults SET qty=11") && values.lastError().databaseText().contains("Bereich für Menge beachten"));assert(values.exec("SELECT SUM(qty) FROM authored_defaults") && values.next() && values.value(0).toInt()==14);values.finish();dialog->findChild<QSpinBox*>("native-field-property-position")->setValue(0);dialog->findChild<QPushButton*>("native-field-move")->click();assert(list->item(0,0)->text()=="qty");assert(values.exec("SELECT * FROM authored_defaults") && values.record().fieldName(0)=="qty");values.finish();auto* numericType=dialog->findChild<QComboBox*>("native-field-property-type");assert(numericType && numericType->isEnabled());numericType->setCurrentIndex(numericType->findData(7));dialog->findChild<QPushButton*>("native-field-change-type")->click();assert(list->item(0,1)->text().contains("Double"));for(int row=0;row<list->rowCount();++row) if(list->item(row,0)->text()=="moment") list->setCurrentCell(row,0);assert(rule->isEnabled());rule->setText(">=#2000-01-01# And <=Now()");dialog->findChild<QPushButton*>("native-field-property-save")->click();assert(!values.exec("UPDATE authored_defaults SET moment='1999-12-31 00:00:00'"));for(int row=0;row<list->rowCount();++row) if(list->item(row,0)->text()=="qty") list->setCurrentCell(row,0);auto* caption=dialog->findChild<QLineEdit*>("native-field-property-caption");assert(caption && caption->isEnabled());caption->setText("Anzahl Ä");dialog->findChild<QLineEdit*>("native-field-property-description")->setText("Technischer Hinweis");auto* format=dialog->findChild<QLineEdit*>("native-field-property-format");assert(format && format->isEnabled());format->setText("0.00\" units\"");dialog->findChild<QPushButton*>("native-field-display-save")->click();assert(caption->text()=="Anzahl Ä");
            dialog->findChild<QTabWidget*>("native-field-editor-tabs")->setCurrentIndex(0);dialog->findChild<QLineEdit*>("native-field-name")->setText("ui_currency");auto* newType=dialog->findChild<QComboBox*>("native-field-type");assert(newType->findData(5)>=0);newType->setCurrentIndex(newType->findData(5));dialog->findChild<QLineEdit*>("native-field-default")->setText("1.2500");dialog->findChild<QLineEdit*>("native-field-validation")->setText("Between 0.0001 And 2.0001");dialog->findChild<QLineEdit*>("native-field-validation-text")->clear();dialog->findChild<QPushButton*>("native-field-create")->click();assert(list->rowCount()==7);
            for(int row=0;row<list->rowCount();++row) if(list->item(row,0)->text()=="ui_currency") list->setCurrentCell(row,0);dialog->findChild<QTabWidget*>("native-field-editor-tabs")->setCurrentIndex(1);assert(list->item(list->currentRow(),1)->text().contains("Währung") && rule->isEnabled());
            numericType->setCurrentIndex(numericType->findData(7));dialog->findChild<QPushButton*>("native-field-change-type")->click();assert(list->item(list->currentRow(),1)->text().contains("Double"));numericType->setCurrentIndex(numericType->findData(5));dialog->findChild<QPushButton*>("native-field-change-type")->click();assert(list->item(list->currentRow(),1)->text().contains("Währung"));
            rule->setText(">=1.2500 And <=2.0001");dialog->findChild<QLineEdit*>("native-field-property-validation-text")->setText("Währungsgrenze");
            dialog->findChild<QLineEdit*>("native-field-property-default")->setText("2.0001");dialog->findChild<QPushButton*>("native-field-property-save")->click();assert(dialog->findChild<QLineEdit*>("native-field-property-default")->text()=="2.0001");assert(values.exec("SELECT COUNT(*) FROM authored_defaults WHERE ui_currency=1.25") && values.next() && values.value(0).toInt()==2);values.finish();
            assert(!values.exec("UPDATE authored_defaults SET ui_currency=2.0002") && values.lastError().databaseText().contains("Währungsgrenze"));values.finish();
            phase("Currency field validation");
            QTimer::singleShot(0,dialog,[] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box);box->button(QMessageBox::Yes)->click();});dialog->findChild<QPushButton*>("native-field-delete")->click();assert(list->rowCount()==6);
            auto* fieldTabs=dialog->findChild<QTabWidget*>("native-field-editor-tabs");assert(fieldTabs->count()==4 && fieldTabs->isTabEnabled(2) && fieldTabs->tabText(2)=="Tabellenregel" && fieldTabs->tabText(3)=="Nachschlagen");fieldTabs->setCurrentIndex(2);
            auto* recordRule=dialog->findChild<QLineEdit*>("native-table-validation");auto* recordMessage=dialog->findChild<QLineEdit*>("native-table-validation-text");auto* saveRecord=dialog->findChild<QPushButton*>("native-table-validation-save");assert(recordRule && recordMessage && saveRecord && saveRecord->isEnabled());
            recordRule->setText("qty>sample");recordMessage->setText("Menge und Probe prüfen");saveRecord->click();
            assert(recordRule->text()=="qty>sample" && !values.exec("UPDATE authored_defaults SET qty=0") && values.lastError().databaseText().contains("Menge und Probe prüfen"));values.finish();
            // The GUI applies both properties together; a failed tighter rule must not replace the message.
            recordRule->setText("qty<sample");recordMessage->setText("Nicht gespeichert");
            QTimer::singleShot(0,dialog,[] {auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(box);box->accept();});saveRecord->click();
            auto recordTable=linaccess::makeDaoDatabase(db)->member("TableDefs",{linaccess::VbaValue::string("authored_defaults")}).object;
            assert(recordTable->member("ValidationRule",{}).asText()=="qty>sample" && recordTable->member("ValidationText",{}).asText()=="Menge und Probe prüfen");
            recordRule->clear();recordMessage->clear();saveRecord->click();assert(recordTable->member("ValidationRule",{}).asText().empty());
            phase("record validation");dialog->reject();
        });
        auto* editFields=window.findChild<QAction*>("native-table-fields-edit");assert(editFields);auto* fieldsMenu=window.findChild<QMenu*>("native-view-menu");assert(fieldsMenu&&QMetaObject::invokeMethod(fieldsMenu,"aboutToShow",Qt::DirectConnection)&&editFields->isEnabled());editFields->trigger();phase("after-field-editor");
        assert(authored.exec("SELECT COUNT(*) FROM authored_defaults WHERE qty=7 AND label='ui value'") && authored.next() && authored.value(0).toInt()==2);authored.finish();
        {linaccess::AccessTableModel model(nullptr,db);model.setTable("authored_defaults");assert(model.select());const int column=model.fieldIndex("qty");assert(column==0 && model.headerData(column,Qt::Horizontal).toString()=="Anzahl Ä" && model.headerData(column,Qt::Horizontal,Qt::ToolTipRole).toString().contains("Technischer Hinweis") && model.record().fieldName(column)=="qty");}
        {
            linaccess::updateNativeFieldProperties(db,"authored_defaults","moment",{{"Format",linaccess::VbaValue::string("yyyy-mm-dd")}});
            linaccess::updateNativeFieldProperties(db,"authored_defaults","label",{{"Format",linaccess::VbaValue::string(">")}});
            linaccess::AccessTableModel model(nullptr,db);model.setTable("authored_defaults");assert(model.select());
            const int quantity=model.fieldIndex("qty"),moment=model.fieldIndex("moment");
            const auto expected=QLocale().toString(7.0,'f',2)+" units";
            assert(model.data(model.index(0,quantity)).toString()==expected);
            const int label=model.fieldIndex("label");assert(model.data(model.index(0,label)).toString()=="UI VALUE" && model.clipboardText(model.index(0,label))=="ui value");
            assert(model.data(model.index(0,quantity),Qt::EditRole).toDouble()==7 && model.clipboardText(model.index(0,quantity))=="7");
            QTableView grid;grid.setModel(&model);
            const auto snapshot=linaccess::nativeDatasheetSnapshot(grid,"Formatted fields");
            assert(snapshot.rows.size()==2 && snapshot.rows[0][quantity]==expected);
            linaccess::AccessTableView search;search.setModel(&model);search.setCurrentIndex(model.index(0,quantity));
            linaccess::NativeTableFindArguments find{expected,quantity,1,true,1,2};find.formatted=true;assert(search.findText(find)==1 && search.currentIndex().row()==0);
            assert(search.repeatFind() && search.currentIndex().row()==1);
            find={"ui value",label,1,false,1,2};find.formatted=true;assert(search.findText(find)==1 && search.currentIndex().row()==0);
            find.formatted=false;find.origin=0;assert(search.findText(find)==1 && search.currentIndex().row()==0);
            assert(search.openFindDialog());auto* dialog=search.findChild<QDialog*>("native-table-find-dialog");assert(dialog);
            dialog->findChild<QComboBox*>("native-table-find-field")->setCurrentIndex(dialog->findChild<QComboBox*>("native-table-find-field")->findData(quantity));
            dialog->findChild<QCheckBox*>("native-table-find-formatted")->setChecked(true);dialog->findChild<QLineEdit*>("native-table-find-text")->setText(expected);dialog->findChild<QComboBox*>("native-table-find-match")->setCurrentIndex(1);dialog->findChild<QPushButton*>("native-table-find-next")->click();
            assert(search.currentIndex().column()==quantity && dialog->findChild<QLabel*>("native-table-find-result")->text().contains("Übereinstimmung"));dialog->reject();
            linaccess::AccessQueryModel results;results.execute(db,"SELECT 1.2345 AS number, 'shown' AS label UNION ALL SELECT 2.5,'other'");linaccess::NativeQueryView queryView;queryView.setModel(&results);queryView.setCurrentIndex(results.index(0,0));
            linaccess::NativeTableFindArguments queryFind{"2.5",0,1,false,1,2};queryFind.formatted=true;assert(queryView.findText(queryFind)==1 && queryView.currentIndex().row()==1);

            assert(authored.exec("SELECT moment FROM authored_defaults LIMIT 1") && authored.next());const auto date=authored.value(0).toString().left(10);authored.finish();
            assert(snapshot.rows[0][moment]==date && model.data(model.index(0,moment)).toString()==date);
            QTemporaryDir output;assert(output.isValid());const auto path=output.filePath("formatted.pdf");linaccess::exportNativeDatasheetPdf(snapshot,path);
            const auto reader=QStandardPaths::findExecutable("pdftotext");if(!reader.isEmpty()) {QProcess text;text.start(reader,{"-layout",path,"-"});assert(text.waitForFinished(10000) && text.exitCode()==0);assert(QString::fromUtf8(text.readAllStandardOutput()).contains(expected));}
            linaccess::updateNativeFieldProperties(db,"authored_defaults","qty",{{"Format",linaccess::VbaValue::string("[Red]0.00")}});assert(model.select());
            assert(model.data(model.index(0,quantity)).toString()=="#Fehler (5)" && model.clipboardText(model.index(0,quantity))=="7");
            int error=0;try {(void)linaccess::nativeDatasheetSnapshot(grid,"Unsupported format");}catch(const linaccess::VbaRuntimeError& failure) {error=failure.number;}assert(error==5);
            linaccess::updateNativeFieldProperties(db,"authored_defaults","qty",{{"Format",linaccess::VbaValue::string("0.00\" units\"")}});
        }
        const auto pageBefore=linaccess::datasheet_page_store::read(db,"table","authored_defaults");linaccess::datasheet_page_store::save(db,"table","authored_defaults",pageBefore,linaccess::datasheet_page_store::defaults());
        assert(authored.exec("SELECT value FROM _la_counter32_sequences WHERE table_name='authored_defaults'") && authored.next());const auto beforeRenameCounter=authored.value(0).toInt();authored.finish();
        {auto* menu=window.findChild<QMenu*>("native-view-menu");auto* command=window.findChild<QAction*>("native-table-rename");assert(menu&&command&&QMetaObject::invokeMethod(menu,"aboutToShow",Qt::DirectConnection)&&command->isEnabled());}
        QTimer::singleShot(0,&window,[] {auto* input=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(input && input->objectName()=="native-table-rename");input->setTextValue("authored_renamed");input->accept();});window.findChild<QAction*>("native-table-rename")->trigger();
        assert(db.tables().contains("authored_renamed") && !db.tables().contains("authored_defaults"));assert(linaccess::datasheet_page_store::read(db,"table","authored_renamed").present && !linaccess::datasheet_page_store::read(db,"table","authored_defaults").present);
        assert(authored.exec("INSERT INTO authored_renamed DEFAULT VALUES"));assert(authored.exec("SELECT COUNT(*),MAX(id) FROM authored_renamed") && authored.next() && authored.value(0).toInt()==3 && authored.value(1).toInt()==beforeRenameCounter+1);authored.finish();
    }
    phase("table renaming");
    QTimer::singleShot(0,&window,[&] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-form-designer");dialog->findChild<QLineEdit*>("native-form-name")->setText("Caption form");dialog->findChild<QComboBox*>("native-form-source")->setCurrentText("authored_renamed");auto* fields=dialog->findChild<QListWidget*>("native-form-fields");bool caption=false;for(int row=0;row<fields->count();++row) if(fields->item(row)->data(Qt::UserRole).toString()=="qty") {caption=fields->item(row)->text()=="Anzahl Ä";}assert(caption);dialog->findChild<QPushButton*>("native-form-save")->click();dialog->reject();});action(window,"+ Formular")->trigger();
    {const auto stored=linaccess::loadNativeStoredForm(db,"Caption form");assert(stored && stored->layout.contains(QString("Anzahl Ä").toUtf8()) && stored->layout.contains("Format ="));}
    QTimer::singleShot(0,&window,[&] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-report-designer");dialog->findChild<QLineEdit*>("native-report-name")->setText("Caption report");dialog->findChild<QPlainTextEdit*>("native-report-sql")->setPlainText("SELECT * FROM authored_renamed");dialog->findChild<QPushButton*>("native-report-save")->click();dialog->reject();});action(window,"+ Bericht")->trigger();
    {
        const auto stored=linaccess::loadNativeStoredReport(db,"Caption report");assert(stored && stored->layout.contains(QString("Anzahl Ä").toUtf8()) && stored->layout.contains("Format ="));
        AccessFormPreview report(stored->name,stored->layout,stored->code,db,&window,false,{},std::nullopt,0,-1,stored->recordSource);
        assert(report.hasDataSource());auto controls=makePreviewFormObject(report)->member("Controls",{}).object;
        auto amount=controls->item("qty").object;assert(amount->scalarValue().kind==linaccess::VbaValue::Kind::Number && amount->scalarValue().number==7);
        assert(controls->item("moment").object->scalarValue().kind==linaccess::VbaValue::Kind::Date);
        const auto expected=QLocale().toString(7.0,'f',2)+" units";
        assert(report.findChild<QLineEdit*>("access-control-qty")->text()==expected);
        assert(report.findChild<QLineEdit*>("access-control-label")->text()=="UI VALUE" && controls->item("label").object->scalarValue().asText()=="ui value");
        QTemporaryDir output;assert(output.isValid());const auto path=output.filePath("formatted-report.pdf");assert(report.exportReportPdf(path));
        QFile pdf(path);assert(pdf.open(QIODevice::ReadOnly));const auto original=pdf.readAll();pdf.close();
        const auto reader=QStandardPaths::findExecutable("pdftotext");if(!reader.isEmpty()) {QProcess text;text.start(reader,{"-layout",path,"-"});assert(text.waitForFinished(10000) && text.exitCode()==0);assert(QString::fromUtf8(text.readAllStandardOutput()).contains(expected));}
        assert(amount->scalarValue().number==7);assert(report.close());
        const QByteArray variantSource="Begin Report\nWidth =3000\nBegin Section\nHeight =600\nBegin TextBox\nName =\"Typed\"\nFormat =\"0.00\"\nWidth =2500\nHeight =300\nEnd\nEnd\nEnd\n";
        AccessFormPreview variants("unbound formatted variants",variantSource,{},db,&window,false,{},std::nullopt,0,-1,stored->recordSource);
        auto typed=makePreviewFormObject(variants)->member("Controls",{linaccess::VbaValue::string("Typed")}).object;
        typed->assign("Value",linaccess::VbaValue::longInteger(7));assert(typed->scalarValue().numericType==linaccess::VbaValue::NumericType::Long);
        typed->assign("Format",linaccess::VbaValue::string(""));assert(typed->scalarValue().numericType==linaccess::VbaValue::NumericType::Long);
        typed->assign("Value",linaccess::VbaValue::currency(std::numeric_limits<std::int64_t>::max()));typed->assign("Format",linaccess::VbaValue::string("0.0000"));assert(typed->scalarValue().currencyUnits==std::numeric_limits<std::int64_t>::max());
        typed->assign("Format",linaccess::VbaValue::string(""));assert(typed->scalarValue().kind==linaccess::VbaValue::Kind::Currency && typed->scalarValue().currencyUnits==std::numeric_limits<std::int64_t>::max());assert(variants.close());

        auto invalid=linaccess::parseAccessFormLayout(QString::fromUtf8(stored->layout));assert(!invalid.controls.isEmpty());
        auto badSource=stored->layout;badSource.replace("Format =\"0.00\"\" units\"\"\"","Format =\"[Red]0.00\"");
        AccessFormPreview bad("Unsupported report format",badSource,{},db,&window,false,{},std::nullopt,0,-1,stored->recordSource);
        assert(bad.findChild<QLineEdit*>("access-control-qty")->property("la_format_error").toInt()==5 && !bad.exportReportPdf(path));
        assert(makePreviewFormObject(bad)->member("Controls",{linaccess::VbaValue::string("qty")}).object->scalarValue().number==7);
        assert(pdf.open(QIODevice::ReadOnly) && pdf.readAll()==original);assert(bad.close());
    }
    phase("native form and report design");
    QTimer::singleShot(0,&window,[&] {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-query-designer");dialog->findChild<QLineEdit*>("native-query-name")->setText("Owned rename query");dialog->findChild<QPlainTextEdit*>("native-query-sql")->setPlainText("SELECT qty FROM authored_renamed");dialog->findChild<QPushButton*>("native-query-save")->click();});action(window,"+ Abfrage")->trigger();
    {const auto before=linaccess::datasheet_page_store::read(db,"query","Owned rename query");linaccess::datasheet_page_store::save(db,"query","Owned rename query",before,linaccess::datasheet_page_store::defaults());}
    {auto* tree=window.findChild<QTreeWidget*>();bool selected=false;for(auto* item:tree->findItems("Owned rename query",Qt::MatchExactly|Qt::MatchRecursive,0)) if(item->data(0,Qt::UserRole).toString()=="query") {tree->setCurrentItem(item);selected=true;break;}assert(selected);}
    {auto* menu=window.findChild<QMenu*>("native-view-menu");auto* command=window.findChild<QAction*>("native-query-rename");assert(menu&&command&&QMetaObject::invokeMethod(menu,"aboutToShow",Qt::DirectConnection)&&command->isEnabled());}
    QTimer::singleShot(0,&window,[] {auto* input=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(input && input->objectName()=="native-query-rename");input->setTextValue("Renamed query Ä");input->accept();});window.findChild<QAction*>("native-query-rename")->trigger();
    {bool owned=false;assert(linaccess::accessQuerySource(db,"Renamed query Ä",nullptr,&owned)=="SELECT qty FROM authored_renamed" && owned);assert(linaccess::datasheet_page_store::read(db,"query","Renamed query Ä").present && !linaccess::datasheet_page_store::read(db,"query","Owned rename query").present);const auto result=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT qty FROM [Renamed query Ä]"),{});assert(result.rows.size()==3);}
    {
        using namespace linaccess;auto database=makeDaoDatabase(db);auto table=database->member("CreateTableDef",{VbaValue::string("rename_command_table")}).object;auto field=table->member("CreateField",{VbaValue::string("value"),VbaValue::integer(4)}).object;table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});database->member("TableDefs",{}).object->member("Append",{VbaValue::reference(table)});
        const QByteArray source="Begin Form\nBegin Section\nEnd\nEnd\n";const QByteArray code=R"VBA(Sub RenameQuery()
DoCmd.Rename OldName:="Renamed query Ä", NewName:="Command query", ObjectType:=acQuery
End Sub
Sub RenameTable()
DoCmd.Rename "renamed_command_table", acTable, "rename_command_table"
End Sub
Sub WrongType()
DoCmd.Rename "blocked", acModule, "Caption form"
End Sub
Sub MissingType()
DoCmd.Rename NewName:="blocked", OldName:="Command query"
End Sub
Sub OmittedType()
DoCmd.Rename "blocked", , "Command query"
End Sub
Sub NullName()
DoCmd.Rename Null, acQuery, "Command query"
End Sub
Sub DeleteQuery()
DoCmd.DeleteObject ObjectName:="Command query", ObjectType:=acQuery
End Sub
Sub MissingDeleteType()
DoCmd.DeleteObject ObjectName:="Command query"
End Sub
Sub NullDeleteName()
DoCmd.DeleteObject acQuery, Null
End Sub
)VBA";
        AccessFormPreview caller("rename-command-caller",source,code,db,&window);std::vector<VbaValue> arguments;
        const auto renamed=caller.executeProcedure("RenameQuery",arguments);if(renamed.status!=VbaExecutionStatus::Completed) std::cerr<<"DoCmd.Rename error="<<renamed.errorNumber<<" "<<renamed.explanation<<"\n";assert(renamed.status==VbaExecutionStatus::Completed);
        assert(caller.executeProcedure("RenameTable",arguments).status==VbaExecutionStatus::Completed);assert(db.tables().contains("renamed_command_table") && !db.tables().contains("rename_command_table"));
        assert(caller.executeProcedure("WrongType",arguments).errorNumber==3251);assert(caller.executeProcedure("MissingType",arguments).errorNumber==3251);assert(caller.executeProcedure("OmittedType",arguments).errorNumber==3251);assert(caller.executeProcedure("NullName",arguments).errorNumber==94);
        assert(accessQuerySource(db,"Command query")=="SELECT qty FROM authored_renamed" && datasheet_page_store::read(db,"query","Command query").present && !datasheet_page_store::read(db,"query","Renamed query Ä").present);
        QSqlQuery values(db);assert(values.exec("INSERT INTO renamed_command_table VALUES(7)"));assert(values.exec("SELECT value FROM renamed_command_table") && values.next() && values.value(0).toInt()==7);values.finish();
        assert(caller.executeProcedure("MissingDeleteType",arguments).errorNumber==3251 && caller.executeProcedure("NullDeleteName",arguments).errorNumber==94);
        assert(window.openQueryDocument("Command query",0,2).value("error").toInt()==0);assert(caller.executeProcedure("DeleteQuery",arguments).errorNumber==3251);assert(window.closeQueryDocument(1,"Command query",2).value("error").toInt()==0);
        assert(caller.executeProcedure("DeleteQuery",arguments).status==VbaExecutionStatus::Completed);assert(!db.tables(QSql::Views).contains("Command query",Qt::CaseInsensitive) && !datasheet_page_store::read(db,"query","Command query").present);assert(caller.close());
    }
    phase("query document commands");
    {const auto before=linaccess::datasheet_page_store::read(db,"table","renamed_command_table");linaccess::datasheet_page_store::save(db,"table","renamed_command_table",before,linaccess::datasheet_page_store::defaults());auto* tree=window.findChild<QTreeWidget*>();bool selected=false;for(auto* item:tree->findItems("renamed_command_table",Qt::MatchExactly|Qt::MatchRecursive,0)) if(item->data(0,Qt::UserRole).toString()=="table") {tree->setCurrentItem(item);selected=true;break;}assert(selected);}
    {auto* menu=window.findChild<QMenu*>("native-view-menu");auto* command=window.findChild<QAction*>("native-object-delete");assert(menu&&command&&QMetaObject::invokeMethod(menu,"aboutToShow",Qt::DirectConnection)&&command->isEnabled());}
    QTimer::singleShot(0,&window,[] {auto* question=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(question && question->objectName()=="native-object-delete-confirm");question->done(QMessageBox::No);});window.findChild<QAction*>("native-object-delete")->trigger();assert(db.tables().contains("renamed_command_table"));
    {auto* menu=window.findChild<QMenu*>("native-view-menu");auto* command=window.findChild<QAction*>("native-object-delete");assert(menu&&command&&QMetaObject::invokeMethod(menu,"aboutToShow",Qt::DirectConnection)&&command->isEnabled());}
    QTimer::singleShot(0,&window,[] {auto* question=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(question && question->objectName()=="native-object-delete-confirm");question->done(QMessageBox::Yes);});window.findChild<QAction*>("native-object-delete")->trigger();assert(!db.tables().contains("renamed_command_table") && !linaccess::datasheet_page_store::read(db,"table","renamed_command_table").present);
    {QSqlQuery unchanged(db);assert(unchanged.exec("SELECT COUNT(*) FROM authored_renamed") && unchanged.next() && unchanged.value(0).toInt()==3);}
    {
        const QByteArray source="Begin Form\nBegin Section\nBegin TextBox\nName =\"DecimalProbe\"\nEnd\nEnd\nEnd\n";
        const QByteArray code=R"VBA(Sub DecimalControl()
Me!DecimalProbe=Application.Eval("0.1+0.2")
If VarType(Me!DecimalProbe)<>vbDecimal Then Err.Raise 5
If CStr(Me!DecimalProbe)<>"0.3" Then Err.Raise 5
Me!DecimalProbe=CDec("79228162514264337593543950335")
If VarType(Me!DecimalProbe)<>vbDecimal Then Err.Raise 5
If CStr(Me!DecimalProbe)<>"79228162514264337593543950335" Then Err.Raise 5
End Sub
)VBA";
        AccessFormPreview caller("decimal-control-caller",source,code,db,&window);std::vector<linaccess::VbaValue> arguments;const auto result=caller.executeProcedure("DecimalControl",arguments);if(result.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Decimal control error="<<result.errorNumber<<" "<<result.explanation<<"\n";assert(result.status==linaccess::VbaExecutionStatus::Completed);assert(caller.findChild<QLineEdit*>("access-control-DecimalProbe")->text()=="79228162514264337593543950335");assert(caller.close());
    }
    {
        const auto original=QLocale();QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));const auto restore=qScopeGuard([original] {QLocale::setDefault(original);});
        const QByteArray source="Begin Form\nBegin Section\nEnd\nEnd\n";const QByteArray code=R"VBA(Sub NamedNumberFormat()
Me.Tag=FormatNumber(GroupDigits:=vbFalse,Expression:=CDec("1234.5"),NumDigitsAfterDecimal:=2)
If FormatPercent(Expression:=CCur("-0.00125"),NumDigitsAfterDecimal:=2,IncludeLeadingDigit:=vbFalse,UseParensForNegativeNumbers:=vbTrue,GroupDigits:=vbFalse)<>"(,12%)" Then Err.Raise 5
If VBA.FormatPercent(CCur("0.125"),,vbUseDefault)<>"12,50%" Then Err.Raise 5
If Format(CCur("0.125"),"Percent")<>"12,50%" Then Err.Raise 5
If Format$(FirstWeekOfYear:=vbFirstFullWeek,Expression:=#1/12/2004#,Format:="w/ww",FirstDayOfWeek:=vbMonday)<>"1/2" Then Err.Raise 5
If VBA.Format(#1/12/2004#,"ww",vbMonday,vbFirstFourDays)<>"3" Then Err.Raise 5
If Format(Expression:=CDec("9007199254740993.125"))<>"9007199254740993,125" Then Err.Raise 5
If Format$("001,25",)<>"001,25" Then Err.Raise 5
If Format$(CDate(0.75))<>"18:00:00" Then Err.Raise 5
If DatePart("ww",#1/12/2004#,vbMonday,vbFirstFullWeek)<>2 Then Err.Raise 5
If FormatDateTime(Date:=#12/31/2003 18:05:06#,NamedFormat:=vbLongTime)<>"18:05:06" Then Err.Raise 5
If VBA.FormatDateTime(CDate(0.75),)<>"18:00:00" Then Err.Raise 5
If FormatDateTime(#12/31/2003 18:05:06#,vbShortTime)<>"18:05" Then Err.Raise 5
If vbGeneralDate<>0 Or vbLongDate<>1 Or vbShortDate<>2 Then Err.Raise 5


End Sub
)VBA";AccessFormPreview caller("format-reference-caller",source,code,db,&window);const auto application=makePreviewApplicationObject(caller);const auto accessEval=[&](const QString& expression) {return application->member("Eval",{linaccess::VbaValue::string(expression.toStdString())});};
        QFile reference(QFileInfo(QString::fromUtf8(__FILE__)).absoluteDir().filePath("access2003_reference/expression-observations.json"));assert(reference.open(QIODevice::ReadOnly));const auto root=QJsonDocument::fromJson(reference.readAll()).object();int checked=0;
        for(const auto& entry:root.value("observations").toArray()) {
            const auto row=entry.toObject();if(row.value("verification_group").toString()!="desktop") continue;const auto expression=row.value("expression").toString();linaccess::VbaValue value;
            try {value=accessEval(expression);}catch(const linaccess::VbaRuntimeError& failure) {std::cerr<<"Desktop Eval oracle "<<row.value("case").toString().toStdString()<<": error="<<failure.number<<"\n";assert(false);}
            const auto type=accessEval("VarType("+expression+")").asNumber();if(type!=row.value("vartype").toInt()) std::cerr<<"Desktop Eval oracle "<<row.value("case").toString().toStdString()<<": type="<<type<<"\n";assert(type==row.value("vartype").toInt());const auto expected=row.value("result").toObject();
            if(type==8) {if(value.asText()!=expected.value("value").toString().toStdString()) std::cerr<<"Desktop Eval oracle "<<row.value("case").toString().toStdString()<<": string differs\n";assert(value.asText()==expected.value("value").toString().toStdString());}
            else if(type==1) assert(value.kind==linaccess::VbaValue::Kind::Null);
            else if(type==7) {auto text=expected.value("value").toString();text.replace('T',' ');const auto date=QDate::fromString(text.left(10),Qt::ISODate);const auto time=QTime::fromString(text.mid(11,8),"HH:mm:ss");assert(date.isValid() && time.isValid());const auto serial=QDate(1899,12,30).daysTo(date)+QTime(0,0).secsTo(time)/86400.0;assert(std::abs(value.number-serial)<1e-9);}
            else if(type==5) {const auto bytes=QByteArray::fromHex(expected.value("bits").toString().toLatin1());assert(bytes.size()==8);std::uint64_t bits=0;for(int i=0;i<8;++i) bits|=static_cast<std::uint64_t>(static_cast<unsigned char>(bytes[i]))<<(8*i);assert(value.asNumber()==std::bit_cast<double>(bits));}
            else assert(value.asNumber()==expected.value("value").toDouble());++checked;
        }
        assert(checked==48);std::vector<linaccess::VbaValue> arguments;const auto named=caller.executeProcedure("NamedNumberFormat",arguments);if(named.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Named format: "<<named.errorNumber<<" line="<<named.line<<" "<<named.explanation<<"\n";assert(named.status==linaccess::VbaExecutionStatus::Completed && makePreviewFormObject(caller)->member("Tag",{}).asText()=="1234,50");assert(caller.close());
    }
    {
        using linaccess::VbaValue;
        const QByteArray source=R"FORM(Begin Form
Width =6000
Begin Section
Height =1800
Begin TextBox
Name ="Amount"
ControlSource ="=CCur(""1.2345"")"
Format ="0.00"" units"""
Width =3000
Height =300
End
Begin TextBox
Name ="Invalid"
ControlSource ="=1"
Format ="[Red]0.00"
Top =400
Width =3000
Height =300
End
Begin TextBox
Name ="Writable"
DefaultValue ="1.25"
Format ="0.00"
Top =800
Width =3000
Height =300
End
End
End
)FORM";
        const QByteArray code=R"VBA(Sub ChangeMask()
If VarType(Me!Amount)<>vbCurrency Then Err.Raise 5
Me!Amount.Format="0.000"
If Me!Amount<>CCur("1.2345") Then Err.Raise 5
End Sub
)VBA";
        AccessFormPreview form("calculated format",source,code,db,&window);
        auto controls=makePreviewFormObject(form)->member("Controls",{}).object;auto amount=controls->item("Amount").object;
        auto* line=form.findChild<QLineEdit*>("access-control-Amount");
        assert(line && line->text()==QLocale().toString(1.23,'f',2)+" units" && amount->scalarValue().kind==VbaValue::Kind::Currency && amount->scalarValue().currencyUnits==12345);
        auto invalid=controls->item("Invalid").object;assert(invalid->scalarValue().asNumber()==1 && form.findChild<QLineEdit*>("access-control-Invalid")->text()=="#Fehler (5)");
        QTemporaryDir output;assert(output.isValid() && !form.exportLayoutPdf(output.filePath("invalid.pdf")));
        invalid->assign("Format",VbaValue::string("0.0"));assert(form.exportLayoutPdf(output.filePath("valid.pdf")));
        std::vector<VbaValue> arguments;assert(form.executeProcedure("ChangeMask",arguments).status==linaccess::VbaExecutionStatus::Completed);
        assert(line->text()==QLocale().toString(1.234,'f',3) && amount->scalarValue().currencyUnits==12345);
        const auto expect=[](auto action,int wanted) {int actual=0;try {action();}catch(const linaccess::VbaRuntimeError& failure) {actual=failure.number;}assert(actual==wanted);};
        expect([&] {amount->assign("Format",VbaValue::string("[Red]0.00"));},5);assert(amount->member("Format",{}).asText()=="0.000");
        expect([&] {amount->assign("Format",{});},94);controls->item("Writable").object->assign("Format",VbaValue::string("0.000"));
        assert(form.findChild<QLineEdit*>("access-control-Writable")->text()==QLocale().toString(1.25,'f',3));
        class ScalarFormatValue final:public linaccess::VbaObject {
        public:int reads{};std::function<void()> callback;VbaValue scalarValue() override {++reads;if(callback) callback();return VbaValue::currency(12345);}VbaValue member(std::string_view,const std::vector<VbaValue>&) override {throw linaccess::VbaRuntimeError(438,"No explicit member");}
        };
        const auto probe=std::make_shared<ScalarFormatValue>();auto writable=controls->item("Writable").object;writable->assign("Value",VbaValue::reference(probe));
        assert(probe->reads==1 && writable->scalarValue().kind==VbaValue::Kind::Currency && writable->scalarValue().currencyUnits==12345);

        amount->assign("Format",VbaValue::string(""));assert(line->text()=="1.2345" && amount->scalarValue().currencyUnits==12345);
        const auto closing=std::make_shared<ScalarFormatValue>();closing->callback=[&form] {assert(form.close());};expect([&] {writable->assign("Value",VbaValue::reference(closing));},2450);assert(closing->reads==1);
    }
    phase("bound field and control formats");
    testEditableControlFormats(window,db);
    phase("editable control formats");
    testNativeMacros(window,db);phase("testNativeMacros");
    testNativeMacroDesigner(window,db);phase("testNativeMacroDesigner");
    testNativeModuleEditor(window,db);phase("testNativeModuleEditor");
    testStandaloneMacroExecution(window,db);phase("testStandaloneMacroExecution");
    testMacroRepeatExpressions(window,db);phase("testMacroRepeatExpressions");
    testNativeMacroGroups(window,db);phase("testNativeMacroGroups");
    testNativeMacroStorage(window,db);phase("testNativeMacroStorage");
    testMacroProjectCommands(window,db);phase("testMacroProjectCommands");
    testMacroSelectObject(window,db);phase("testMacroSelectObject");
    testStopAllMacros(window,db);phase("testStopAllMacros");
    testMacroMessageArguments(window,db);phase("testMacroMessageArguments");
    testModuleRecordNavigation(window,db);phase("testModuleRecordNavigation");
    testModuleFindRecord(window,db);phase("testModuleFindRecord");
    testClassicMacroDataActions(window,db);phase("testClassicMacroDataActions");
    testModuleUiCommands(window,db);phase("testModuleUiCommands");
    testStandaloneProjectCatalog(window,db);phase("testStandaloneProjectCatalog");
    testStandaloneDocuments(window,db);phase("testStandaloneDocuments");
    testScreenActiveReport(window,db);phase("testScreenActiveReport");
    testProjectDocumentLifetime(window,db);phase("testProjectDocumentLifetime");
    testStandaloneFileDialog(window,db);phase("testStandaloneFileDialog");
    testStandaloneApplicationServices(window,db);phase("testStandaloneApplicationServices");
    testStandaloneDocumentOpening(window,db);phase("testStandaloneDocumentOpening");
    testMacroArgumentPresence(window,db);phase("testMacroArgumentPresence");
    testNativeMacroSetValue(window,db);phase("testNativeMacroSetValue");
    testNativeProjectGuiExtensions(window,db,phase);phase("testNativeProjectGuiExtensions");
    testNativeAutoExec(window,db);phase("testNativeAutoExec");
    testNativeStartupForm(window,db);phase("testNativeStartupForm");
    {
        const auto ace=qEnvironmentVariable("LINACCESS_ACE_ATTACHMENT_REFERENCE"),publicAce=qEnvironmentVariable("LINACCESS_ACE_PUBLIC_REFERENCE");
        if(!ace.isEmpty() || !publicAce.isEmpty()) {
            QTemporaryDir archiveTest;assert(archiveTest.isValid());
            const auto source=ace.isEmpty()?publicAce:QDir(ace).filePath("attachment-probe.accdb");const auto table=ace.isEmpty()?QString("Table1"):QString("attachment_probe");
            const auto copy=archiveTest.filePath("source.accdb"),destination=archiveTest.filePath("offline.bin");assert(QFile::copy(source,copy));
            const auto evidence=linaccess::AccessCatalog(copy).attachments(table);assert(!evidence.columns.isEmpty() && !evidence.columns.front().attachments.isEmpty());
            auto project=QSqlDatabase::database("linaccess-main");assert(project.isOpen());
            const auto archive=ace.isEmpty()?linaccess::storeAceAttachmentArchive(project,copy,table,evidence.sourceSha256):linaccess::importAceAttachmentTable(project,copy,table,evidence.sourceSha256);assert(archive>0 && QFile::remove(copy));
            action(window,"Aktualisieren")->trigger();auto* explorer=window.findChild<QTreeWidget*>("database-explorer");assert(explorer);QTreeWidgetItem* item=nullptr;
            for(QTreeWidgetItemIterator it(explorer);*it;++it) if((*it)->data(0,Qt::UserRole).toString()=="access_artifact" && (*it)->data(0,Qt::UserRole+1).toLongLong()==archive) {item=*it;break;}
            assert(item && item->text(0).startsWith("ACE-Anhangsarchiv:"));bool opened=false;
            QTimer::singleShot(0,&window,[&] {auto* viewer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(viewer && viewer->objectName()=="ace-attachment-viewer" && !viewer->findChild<QPushButton*>("ace-attachment-archive"));
                auto* grid=viewer->findChild<QTableWidget*>("ace-attachment-grid");auto* save=viewer->findChild<QPushButton*>("ace-attachment-save");assert(grid && grid->rowCount()>0 && save);grid->setCurrentCell(0,4);grid->selectRow(0);
                QTimer::singleShot(0,viewer,[&] {auto* picker=qobject_cast<QFileDialog*>(QApplication::activeModalWidget());assert(picker);picker->selectFile(destination);static_cast<QDialog*>(picker)->accept();});
                save->click();opened=true;viewer->accept();});
            assert(QMetaObject::invokeMethod(explorer,"itemDoubleClicked",Qt::DirectConnection,Q_ARG(QTreeWidgetItem*,item),Q_ARG(int,0)) && opened);
            QFile output(destination);assert(output.open(QIODevice::ReadOnly) && output.readAll()==evidence.columns.front().attachments.front().data.payload);
            phase("ACE attachment archive reopened in the actual Explorer after source removal");
            if(!ace.isEmpty()) {
                QTreeWidgetItem* parentTable=nullptr;
                for(QTreeWidgetItemIterator it(explorer);*it;++it) if((*it)->data(0,Qt::UserRole).toString()=="table" && (*it)->text(0)==table) {parentTable=*it;break;}
                assert(parentTable && QMetaObject::invokeMethod(explorer,"itemDoubleClicked",Qt::DirectConnection,Q_ARG(QTreeWidgetItem*,parentTable),Q_ARG(int,0)));
                auto* tabs=window.findChild<QTabWidget*>();assert(tabs);auto* page=tabs->currentWidget();assert(page);
                auto* grid=dynamic_cast<linaccess::AccessTableView*>(page->findChild<QTableView*>());auto* attachments=page->findChild<QPushButton*>("ace-project-row-attachments");
                assert(grid && attachments && grid->model()->rowCount()==3);
                auto* model=qobject_cast<linaccess::AccessTableModel*>(grid->model());assert(model && model->isReadOnly());
                grid->sortByColumn(0,Qt::DescendingOrder);
                int selected=-1;for(int row=0;row<model->rowCount();++row) if(model->record(row).value("id").toInt()==2) selected=row;
                assert(selected>=0);grid->setCurrentIndex(model->index(selected,0));
                const int attachmentField=model->fieldIndex("files");assert(attachmentField>=0);
                assert(model->data(model->index(selected,attachmentField),Qt::DisplayRole).toString()=="2 Anhang/Anhänge");
                const auto key=model->record(selected).value("files").toInt();
                bool checked=false;QTimer::singleShot(0,&window,[&] {
                    auto* viewer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(viewer && viewer->objectName()=="ace-attachment-viewer");
                    auto* entries=viewer->findChild<QTableWidget*>("ace-attachment-grid");assert(entries && entries->rowCount()==2);
                    for(int i=0;i<entries->rowCount();++i) assert(entries->item(i,2)->text().toInt()==key);
                    checked=true;viewer->accept();
                });
                attachments->click();assert(checked);
                phase("ACE parent table offline row viewer uses actual complex key after sorting");
            }
        }
    }

    testNativeLookupDesigner();phase("native lookup designer roundtrip");
    testNativeDateMaskFieldDesigner();phase("native date mask field designer roundtrip");
    testInheritedLookupWizard(window,db);phase("native lookup form wizard snapshot");
    exerciseAuthoredApplication(window,db,phase);phase("integrated authored application");
    assert(window.close()); dispose();phase("finished"); watchdog.stop();
    std::cout<<"Main window: native project/explorer opening, independent nonmodal form/report lifetime, deduplication, modal metadata, cancellation, SQL save and retained close/MsgBox passed\n";
}
