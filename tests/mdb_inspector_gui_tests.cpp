#include "access_inspector.hpp"
#include "ace_attachment_viewer.hpp"
#include "access_table_import.hpp"

#include <QApplication>
#include <QListWidget>
#include <QMessageBox>
#include <QPushButton>
#include <QSqlDatabase>
#include <QSqlQuery>
#include <QTemporaryDir>
#include <QTimer>
#include <QTableWidget>
#include <QFile>
#include <QFileDialog>
#include <QFileInfo>
#include <QLineEdit>
#include <QDir>
#include <QCryptographicHash>

#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>
#include <iostream>

namespace {

QByteArray readFile(const QString& path) {
    QFile file(path);
    assert(file.open(QIODevice::ReadOnly));
    return file.readAll();
}

void verifyOlePackageExtraction(const QString& reference, const QString& outputDirectory,
                                QSqlDatabase db) {
    const auto sourceHash = QCryptographicHash::hash(readFile(reference), QCryptographicHash::Sha256);
    AccessInspector inspector(reference, db);
    inspector.show();
    QApplication::processEvents();

    auto* grid = inspector.findChild<QTableWidget*>();
    QPushButton* preview = nullptr;
    QPushButton* extract = nullptr;
    for (auto* button : inspector.findChildren<QPushButton*>()) {
        if (button->text() == "Tabelle ansehen") preview = button;
        if (button->text().startsWith("OLE-Paket speichern")) extract = button;
    }
    assert(grid && preview && extract && !extract->isEnabled());
    for (auto* list : inspector.findChildren<QListWidget*>()) {
        const auto matches = list->findItems("ole_package_probe", Qt::MatchExactly);
        if (!matches.isEmpty()) list->setCurrentItem(matches.front());
    }
    preview->click();
    assert(grid->rowCount() == 3 && grid->columnCount() == 2);

    const auto chooseDestination = [&](const QString& destination, bool expectFailure = false) {
        bool sawDialog = false;
        bool sawWarning = false;
        QTimer::singleShot(0, &inspector, [&] {
            auto* picker = inspector.findChild<QFileDialog*>();
            assert(picker && picker->isVisible());
            const auto* nameEdit = picker->findChild<QLineEdit*>("fileNameEdit");
            assert(nameEdit && nameEdit->text().isEmpty());
            sawDialog = true;
            if (destination.isEmpty()) {
                picker->reject();
                return;
            }
            const QFileInfo target(destination);
            picker->setDirectory(target.absolutePath());
            picker->selectFile(target.fileName());
            static_cast<QDialog*>(picker)->accept();
            if (expectFailure) {
                QTimer::singleShot(0, &inspector, [&] {
                    auto* warning = inspector.findChild<QMessageBox*>();
                    if (warning && warning->isVisible()) {
                        sawWarning = warning->icon() == QMessageBox::Warning;
                        warning->button(QMessageBox::Ok)->click();
                    }
                });
            }
        });
        extract->click();
        assert(sawDialog && sawWarning == expectFailure);
    };

    grid->setCurrentCell(0, 0);
    assert(!extract->isEnabled());
    const QDir fixtureDirectory = QFileInfo(reference).dir();
    const QDir output(outputDirectory);
    int supportedRow = -1;
    int linkedRow = -1;
    for (int row = 0; row < grid->rowCount(); ++row) {
        const int id = grid->item(row, 0)->text().toInt();
        assert(id >= 1 && id <= 3);
        grid->setCurrentCell(row, 1);
        assert(extract->isEnabled() == (id != 3));
        if (id == 3) {
            linkedRow = row;
            continue;
        }
        supportedRow = row;
        const auto destination = output.filePath(QString("chosen-package-%1.bin").arg(id));
        chooseDestination({});
        assert(!QFileInfo::exists(destination));
        chooseDestination(destination);
        assert(readFile(destination) == readFile(fixtureDirectory.filePath(
            QString("ole-content-%1.bin").arg(id))));
        grid->clearSelection();
        assert(!extract->isEnabled());
    }

    assert(supportedRow >= 0 && linkedRow >= 0);
    grid->setCurrentCell(supportedRow, 1);
    assert(extract->isEnabled());
    chooseDestination(reference, true);
    assert(QCryptographicHash::hash(readFile(reference), QCryptographicHash::Sha256) == sourceHash);
    grid->setCurrentCell(linkedRow, 1);
    assert(!extract->isEnabled());
    grid->setCurrentCell(supportedRow, 1);
    assert(extract->isEnabled());
    preview->click();
    assert(!extract->isEnabled());
    std::cout << "Jet4 OLE inspector verified selection, cancel, exact bytes and overwrite refusal\n";
}


void verifyAceInspector(const QString& path,const QString& table,const QString& outputDirectory,const QString& independentDirectory) {
    const auto sourceHash=QCryptographicHash::hash(readFile(path),QCryptographicHash::Sha256);
    const auto evidence=linaccess::AccessCatalog(path).attachments(table);assert(evidence.columns.size()==1 && evidence.columns.front().attachments.size()==(independentDirectory.isEmpty()?3:4));
    const auto copy=QDir(outputDirectory).filePath("inspected.accdb");assert(QFile::copy(path,copy));
    auto project=QSqlDatabase::addDatabase("QSQLITE",outputDirectory);project.setDatabaseName(":memory:");assert(project.open());
    QSqlQuery sql(project);assert(sql.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY AUTOINCREMENT,source_sha256 TEXT NOT NULL,source_filename TEXT NOT NULL,kind TEXT NOT NULL,name TEXT NOT NULL,status TEXT NOT NULL,format TEXT NOT NULL,detail TEXT NOT NULL,source_bytes BLOB,UNIQUE(source_sha256,kind,name,format))"));sql.finish();
    AccessInspector inspector(copy,project);inspector.show();QApplication::processEvents();
    auto* launch=inspector.findChild<QPushButton*>("ace-attachment-inspect");assert(launch);
    for(auto* list:inspector.findChildren<QListWidget*>()) {const auto matches=list->findItems(table,Qt::MatchExactly);if(!matches.isEmpty()) list->setCurrentItem(matches.front());}
    assert(launch->isEnabled());
    auto* rowLaunch=inspector.findChild<QPushButton*>("ace-row-attachments");
    QPushButton* preview=nullptr;QPushButton* import=nullptr;
    for(auto* button:inspector.findChildren<QPushButton*>()) {
        if(button->text()=="Tabelle ansehen") preview=button;
        if(button->text().startsWith("Typisierte Kopie")) import=button;
    }
    assert(rowLaunch && !rowLaunch->isEnabled() && preview && import);
    const auto parent=linaccess::readAceAttachmentPreview(copy,table);
    assert(parent.evidence.sourceEvidence==evidence.sourceEvidence &&
        parent.rows.size()==static_cast<std::size_t>(evidence.columns.front().parents.size()+1));
    int attachmentPosition=-1;
    for(int col=0;col<parent.columns.size();++col)
        if(parent.columns[col].sourceType=="ACE_ATTACHMENT_KEY") attachmentPosition=col;
    assert(attachmentPosition>=0);
    preview->click();
    auto* parents=inspector.findChild<QTableWidget*>();
    assert(parents && parents->rowCount()==static_cast<int>(parent.rows.size()-1) && parents->columnCount()==parent.columns.size());
    assert(!import->isEnabled() && !rowLaunch->isEnabled());
    bool sawEmpty=false,sawNonempty=false;
    for(int row=0;row<parents->rowCount();++row) {
        const auto key=evidence.columns.front().parents[row].key;
        int expectedCount=0;for(const auto& record:evidence.columns.front().attachments) if(record.parentKey==key) ++expectedCount;
        const auto* cell=parents->item(row,attachmentPosition);
        assert(cell && !(cell->flags()&Qt::ItemIsEditable) &&
            cell->text()==(expectedCount==0 ? QString("Keine Anhänge") : QString("%1 Anhang/Anhänge").arg(expectedCount)));
        for(int col=0;col<parent.columns.size();++col) if(parent.columns[col].sourceType=="ACE_UNSUPPORTED_COMPLEX")
            assert(parents->item(row,col)->text()=="Nicht unterstütztes Komplexfeld");
        if(expectedCount==0 ? sawEmpty : sawNonempty) continue;
        parents->setCurrentCell(row,0);assert(rowLaunch->isEnabled());bool rowChecked=false;
        QTimer::singleShot(0,&inspector,[&] {
            auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="ace-attachment-viewer");
            auto* grid=dialog->findChild<QTableWidget*>("ace-attachment-grid");
            assert(grid && grid->rowCount()==expectedCount && !dialog->findChild<QPushButton*>("ace-attachment-archive"));
            for(int i=0;i<grid->rowCount();++i) assert(grid->item(i,1)->text().toInt()==row+1 && grid->item(i,2)->text().toInt()==key);
            rowChecked=true;dialog->accept();
        });
        rowLaunch->click();assert(rowChecked);
        if(expectedCount==0) sawEmpty=true;else sawNonempty=true;
    }
    assert(sawEmpty && sawNonempty);parents->clearSelection();assert(!rowLaunch->isEnabled());
    bool importRefused=false;
    try {linaccess::importAccessTable(project,copy,"complex_preview_not_importable",parent.columns,parent.rows,linaccess::AccessBinaryEncoding::MdbToolsHex);}
    catch(const std::exception& e) {importRefused=QString::fromUtf8(e.what()).contains("Spaltenname/-typ");}
    assert(importRefused && !project.tables().contains("complex_preview_not_importable"));
    const auto destination=QDir(outputDirectory).filePath("ace-chosen.bin");bool checked=false;qint64 archiveId=0;
    QTimer::singleShot(0,&inspector,[&] {
        auto* viewer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(viewer && viewer->objectName()=="ace-attachment-viewer");
        auto* grid=viewer->findChild<QTableWidget*>("ace-attachment-grid");auto* save=viewer->findChild<QPushButton*>("ace-attachment-save");assert(grid && grid->rowCount()==(independentDirectory.isEmpty()?3:4) && save && !save->isEnabled());
        grid->setCurrentCell(0,4);grid->selectRow(0);assert(save->isEnabled());
        const auto& attachment=evidence.columns.front().attachments.front();
        assert(grid->item(0,4)->text()==attachment.name && grid->item(0,6)->text().toLongLong()==attachment.data.payload.size());
        const auto expected=independentDirectory.isEmpty()?attachment.data.payload:readFile(QDir(independentDirectory).filePath(attachment.name+".payload"));
        QTimer::singleShot(0,viewer,[&] {auto* picker=qobject_cast<QFileDialog*>(QApplication::activeModalWidget());assert(picker);const auto* edit=picker->findChild<QLineEdit*>("fileNameEdit");assert(edit && edit->text().isEmpty());picker->selectFile(destination);static_cast<QDialog*>(picker)->accept();});
        save->click();assert(readFile(destination)==expected);
        QTimer::singleShot(0,viewer,[&] {auto* picker=qobject_cast<QFileDialog*>(QApplication::activeModalWidget());assert(picker);picker->selectFile(destination);static_cast<QDialog*>(picker)->accept();
            QTimer::singleShot(0,viewer,[&] {auto* warning=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());assert(warning && warning->icon()==QMessageBox::Warning);warning->accept();});});
                save->click();assert(readFile(destination)==expected);
        auto* archive=viewer->findChild<QPushButton*>("ace-attachment-archive");assert(archive && archive->isEnabled());archive->click();archive->click();
        assert(sql.exec("SELECT id,source_sha256 FROM _la_access_artifacts WHERE kind='ace_attachments'") && sql.next());archiveId=sql.value(0).toLongLong();
        assert(archiveId>0 && sql.value(1).toString()==QString::fromLatin1(sourceHash.toHex()) && !sql.next());sql.finish();checked=true;viewer->accept();
    });
    launch->click();assert(checked && QCryptographicHash::hash(readFile(path),QCryptographicHash::Sha256)==sourceHash);
    parents->setCurrentCell(0,0);assert(rowLaunch->isEnabled());
    // Change only the disposable original after preview. The selected row may
    // no longer be trusted, even if the altered database still parses.
    {QFile changed(copy);assert(changed.open(QIODevice::Append));assert(changed.write("x",1)==1);}
    bool staleWarning=false;
    QTimer::singleShot(0,&inspector,[&] {
        auto* warning=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());
        assert(warning && warning->icon()==QMessageBox::Warning && warning->windowTitle()=="ACE-Datensatz nicht verfügbar");
        staleWarning=true;warning->accept();
    });
    rowLaunch->click();assert(staleWarning && !rowLaunch->isEnabled() && parents->rowCount()==0);
    inspector.close();assert(QFile::remove(copy)); // Only the disposable test copy is deleted.
    const auto archived=linaccess::loadAceAttachmentArchive(project,archiveId);assert(archived.sourceEvidence==evidence.sourceEvidence && archived.columns.front().attachments.front().data.payload==evidence.columns.front().attachments.front().data.payload);
    const auto offlinePath=QDir(outputDirectory).filePath("ace-offline.bin");
    QTimer::singleShot(0,[&] {auto* viewer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(viewer && viewer->objectName()=="ace-attachment-viewer");
        assert(!viewer->findChild<QPushButton*>("ace-attachment-archive"));auto* grid=viewer->findChild<QTableWidget*>("ace-attachment-grid");auto* save=viewer->findChild<QPushButton*>("ace-attachment-save");assert(grid && save);grid->setCurrentCell(0,4);grid->selectRow(0);
        QTimer::singleShot(0,viewer,[&] {auto* picker=qobject_cast<QFileDialog*>(QApplication::activeModalWidget());assert(picker);picker->selectFile(offlinePath);static_cast<QDialog*>(picker)->accept();});
        save->click();viewer->accept();});
    linaccess::showAceAttachmentViewer(nullptr,archived);assert(readFile(offlinePath)==readFile(destination));
    assert(sql.exec("UPDATE _la_access_artifacts SET detail='invalid digest' WHERE kind='ace_attachments'"));
    bool refused=false;try {(void)linaccess::loadAceAttachmentArchive(project,archiveId);}catch(const std::exception&) {refused=true;}assert(refused);
    project.close();std::cout<<"ACE Inspector and offline project archive verified exact payload, overwrite and checksum guards\n";
}

}

int main(int argc, char** argv) {
    QApplication app(argc, argv);
    assert(argc == 2);
    QTemporaryDir temp;
    assert(temp.isValid());
    auto db = QSqlDatabase::addDatabase("QSQLITE", "mdb-gui-test");
    db.setDatabaseName(temp.filePath("project.linaccess"));
    assert(db.open());
    QSqlQuery init(db);
    assert(init.exec("CREATE TABLE _la_access_artifacts ("
        "id INTEGER PRIMARY KEY AUTOINCREMENT, "
        "source_sha256 TEXT NOT NULL, source_filename TEXT NOT NULL, "
        "kind TEXT NOT NULL, name TEXT NOT NULL, status TEXT NOT NULL, "
        "format TEXT NOT NULL, detail TEXT NOT NULL, source_bytes BLOB, "
        "UNIQUE(source_sha256,kind,name,format))"));
    assert(init.exec("CREATE TABLE _la_import_log ("
        "id INTEGER PRIMARY KEY AUTOINCREMENT, source_file TEXT, kind TEXT, "
        "name TEXT, status TEXT, details TEXT)"));

    AccessInspector dialog(QString::fromLocal8Bit(argv[1]), db);
    QPushButton* import = nullptr;
    for (auto* button : dialog.findChildren<QPushButton*>()) {
        if (button->text().contains("Objekt-Metadaten")) import = button;
    }
    assert(import && import->isEnabled());
    bool sawAllObjects = false;
    for (auto* list : dialog.findChildren<QListWidget*>()) {
        if (list->count() == 11) sawAllObjects = true;
    }
    assert(sawAllObjects);

    QTimer respond;
    QObject::connect(&respond, &QTimer::timeout, &dialog, [] {
        for (auto* widget : QApplication::topLevelWidgets()) {
            auto* msg = qobject_cast<QMessageBox*>(widget);
            if (!msg || !msg->isVisible()) continue;
            if (msg->standardButtons() & QMessageBox::Yes)
                msg->button(QMessageBox::Yes)->click();
            else if (msg->standardButtons() & QMessageBox::Ok)
                msg->button(QMessageBox::Ok)->click();
            else msg->accept();
        }
    });
    respond.start(20);
    QTimer::singleShot(0, import, &QPushButton::click);
    QTimer::singleShot(900, &dialog, &QDialog::reject);
    dialog.exec();

    QSqlQuery check(db);
    assert(check.exec("SELECT COUNT(*),COUNT(DISTINCT name) FROM _la_access_artifacts "
                      "WHERE status='metadata_only'"));
    assert(check.next() && check.value(0).toInt() == 11);
    assert(check.value(1).toInt() == 11);
    assert(check.exec("SELECT CAST(source_bytes AS TEXT) FROM _la_access_artifacts "
                      "WHERE name='3_qry_Rezepte'"));
    assert(check.next() && check.value(0).toString().contains("2_tbl_Nährwerte"));
    // Exercise the new 'all tables' path against a real Access 2003 MDB.
    AccessInspector bulk(QString::fromLocal8Bit(argv[1]), db);
    QPushButton* importAll = nullptr;
    for (auto* button : bulk.findChildren<QPushButton*>())
        if (button->text().contains("Alle Tabellen")) importAll = button;
    assert(importAll && importAll->isEnabled());
    QTimer::singleShot(0, importAll, &QPushButton::click);
    QTimer::singleShot(10000, &bulk, &QDialog::reject);
    bulk.exec();
    assert(check.exec("SELECT COUNT(*) FROM sqlite_master "
                      "WHERE type='table' AND name IN ('3_tbl_Rezepte','33_tbl_ZutatenRezept')"));
    assert(check.next() && check.value(0).toInt() == 2);
    check.finish();
    const auto reference=qEnvironmentVariable("LINACCESS_JET_BINARY_REFERENCE");
    if(!reference.isEmpty()) {
        const auto digest=[&] { QFile source(reference); assert(source.open(QIODevice::ReadOnly)); return QCryptographicHash::hash(source.readAll(),QCryptographicHash::Sha256); };
        const auto before=digest(); AccessInspector binary(reference,db); binary.show(); QApplication::processEvents();
        for(auto* list:binary.findChildren<QListWidget*>()) {
            const auto matches=list->findItems("binary_probe",Qt::MatchExactly); if(!matches.isEmpty()) list->setCurrentItem(matches.front());
        }
        QPushButton *preview=nullptr,*copy=nullptr,*extract=nullptr;
        for(auto* button:binary.findChildren<QPushButton*>()) {
            if(button->text()=="Tabelle ansehen") preview=button;
            if(button->text().contains("Typisierte Kopie")) copy=button;
            if(button->text().startsWith("OLE-Paket speichern")) extract=button;
        }
        assert(preview && copy && extract); preview->click();
        auto* grid=binary.findChild<QTableWidget*>(); assert(grid && grid->rowCount()==4 && grid->columnCount()==2);
        const QMap<int,int> sizes{{1,7},{3,4097},{4,65539}};
        for(int row=0;row<grid->rowCount();++row) {
            const int id=grid->item(row,0)->text().toInt();
            assert(grid->item(row,1)->text()==(id==2 ? QString("<NULL>") : QString("<Binärdaten: %1 Bytes>").arg(sizes.value(id))));
            grid->setCurrentCell(row, 1);
            assert(!extract->isEnabled());
        }
        assert(copy->isEnabled()); copy->click();
        assert(check.exec("SELECT id,payload,typeof(payload) FROM binary_probe ORDER BY id")); int copied=0;
        while(check.next()) {
            const int id=check.value(0).toInt();
            if(id==2) assert(check.value(1).isNull() && check.value(2).toString()=="null");
            else {
                QFile expected(QFileInfo(reference).dir().filePath("payload-"+QString::number(id)+".bin")); assert(expected.open(QIODevice::ReadOnly));
                assert(check.value(2).toString()=="blob" && check.value(1).toByteArray()==expected.readAll());
            }
            ++copied;
        }
        check.finish(); assert(copied==4 && digest()==before); binary.close();
    }
    const auto oleReference = qEnvironmentVariable("LINACCESS_JET_OLE_PACKAGE_REFERENCE");
    if (!oleReference.isEmpty()) verifyOlePackageExtraction(oleReference, temp.path(), db);
    std::cout << "Real MDB inspector GUI test passed (11 catalog objects)\n";
    const auto ace=qEnvironmentVariable("LINACCESS_ACE_ATTACHMENT_REFERENCE"),publicAce=qEnvironmentVariable("LINACCESS_ACE_PUBLIC_REFERENCE");
    if(!ace.isEmpty()) {QTemporaryDir output;assert(output.isValid());verifyAceInspector(QDir(ace).filePath("attachment-probe.accdb"),"attachment_probe",output.path(),ace);}
    if(!publicAce.isEmpty()) {QTemporaryDir output;assert(output.isValid());verifyAceInspector(publicAce,"Table1",output.path(),{});}

}
