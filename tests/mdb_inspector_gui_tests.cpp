#include "access_inspector.hpp"
#include "ace_attachment_viewer.hpp"
#include "access_table_import.hpp"
#include "access_table_model.hpp"
#include "access_autonumber.hpp"
#include "dao_database.hpp"
#include "native_stored_form.hpp"
#include "native_standard_module_host.hpp"
#include "native_macro.hpp"
#include "access_form_preview.hpp"
#include "access_form_objects.hpp"
#include <QComboBox>
#include <QStandardItemModel>
#include "vba_runtime.hpp"
#include <QJsonDocument>
#include <QJsonObject>
#include <QJsonArray>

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
    QSqlQuery sql(project);assert(sql.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY AUTOINCREMENT,source_sha256 TEXT NOT NULL,source_filename TEXT NOT NULL,kind TEXT NOT NULL,name TEXT NOT NULL,status TEXT NOT NULL,format TEXT NOT NULL,detail TEXT NOT NULL,source_bytes BLOB,UNIQUE(source_sha256,kind,name,format))"));assert(sql.exec("CREATE TABLE _la_import_log(source_file,kind,name,status,details)"));sql.finish();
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
    assert(import->isEnabled()==evidence.unsupportedColumns.isEmpty() && !rowLaunch->isEnabled());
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
    const auto schema=QJsonDocument::fromJson(linaccess::AccessCatalog::tool("linaccess-mdb-metadata",{"--complex-schema",copy,table})).object();
    assert(schema.value("attachment_columns").toArray().size()==1 && schema.value("unsupported_complex_columns").toArray().size()==evidence.unsupportedColumns.size());
    const auto counters=schema.value("counter_columns").toArray();
    if(independentDirectory.isEmpty()) assert(counters.isEmpty());
    else {assert(counters.size()==1 && counters.at(0).toObject().value("name").toString()=="id" &&
        counters.at(0).toObject().value("last_value").toInt(-1)==4);}

    const auto hash=QString::fromLatin1(sourceHash.toHex());
    bool rejected=false;try {(void)linaccess::importAceAttachmentTable(project,copy,table,QString(64,'0'));}catch(const std::exception&) {rejected=true;}
    assert(rejected && !project.tables().contains(table));
    qint64 importedArchive=0;
    if(!evidence.unsupportedColumns.isEmpty()) {
        rejected=false;try {(void)linaccess::importAceAttachmentTable(project,copy,table,hash);}catch(const std::exception&) {rejected=true;}
        assert(rejected && !project.tables().contains(table) && !project.tables().contains("_la_ace_attachment_tables"));
    } else {
        // Force a late archive conflict after the native table has been copied.
        // The entire parent table, index metadata, import log and manifest
        // must roll back, while the pre-existing conflicting evidence survives.
        assert(sql.prepare("INSERT INTO _la_access_artifacts(source_sha256,source_filename,kind,name,status,format,detail,source_bytes) VALUES(?,'synthetic.accdb','ace_attachments',?,'read_only_archive','linaccess-ace-attachments-v1','wrong',X'00')"));
        sql.addBindValue(hash);sql.addBindValue(table);assert(sql.exec());sql.finish();
        rejected=false;try {(void)linaccess::importAceAttachmentTable(project,copy,table,hash);}catch(const std::exception& error) {rejected=QString::fromUtf8(error.what()).contains("abweichendes");if(!rejected) std::cerr<<"ACE technical import conflict failed earlier: "<<error.what()<<"\n";}
        assert(rejected && !project.tables().contains(table) && !project.tables().contains("_la_ace_attachment_tables") && !project.tables().contains("_la_access_indexes"));
        assert(sql.exec("SELECT COUNT(*) FROM _la_import_log") && sql.next() && sql.value(0).toInt()==0);sql.finish();
        assert(sql.exec("SELECT COUNT(*) FROM _la_access_artifacts WHERE detail='wrong'") && sql.next() && sql.value(0).toInt()==1);sql.finish();
        assert(sql.exec("DELETE FROM _la_access_artifacts WHERE detail='wrong'"));sql.finish();
        // Actual native GUI import (generated independent fixture), including
        // typed physical parent values and the exact attached source archive.
        bool accepted=false,finished=false;
        QTimer::singleShot(0,&inspector,[&] {
            auto* confirmation=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());
            assert(confirmation && confirmation->windowTitle()=="Schreibgeschützte ACE-Tabellenkopie");
            accepted=true;confirmation->button(QMessageBox::Yes)->click();
            QTimer::singleShot(0,&inspector,[&] {
                auto* outcome=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());
                if(outcome && outcome->windowTitle()!="Importiert") std::cerr<<"ACE technical fixture import: "<<outcome->text().toStdString()<<"\n";
                assert(outcome && outcome->windowTitle()=="Importiert");finished=true;outcome->accept();
            });
        });
        import->click();assert(accepted && finished && !import->isEnabled());
        const auto archive=linaccess::aceAttachmentTableArchive(project,table);assert(archive && *archive>0);importedArchive=*archive;
        const auto stored=linaccess::loadAceAttachmentArchive(project,importedArchive);assert(stored.sourceEvidence==evidence.sourceEvidence);
        const auto expectedParents=readFile(QDir(independentDirectory).filePath("parents.tsv")).split('\n');QMap<int,int> expectedKeys;
        for(const auto& line:expectedParents) if(!line.isEmpty()) {const auto cells=line.split('\t');assert(cells.size()==2);expectedKeys.insert(cells[0].toInt(),cells[1].toInt());}
        assert(sql.exec("SELECT id,files,typeof(id),typeof(files) FROM attachment_probe ORDER BY id DESC"));int checkedRows=0;
        while(sql.next()) {const auto id=sql.value(0).toInt(),key=sql.value(1).toInt();assert(expectedKeys.value(id)==key && sql.value(2).toString()=="integer" && sql.value(3).toString()=="integer");
            const auto row=linaccess::aceAttachmentSourceRow(stored,{{"files",key}});assert(stored.columns.front().parents[row-1].key==key);++checkedRows;}
        assert(checkedRows==3);sql.finish();
        // Source AutoNumber metadata survives, but its allocator must never
        // be installed on a read-only snapshot. Three surviving IDs, last
        // allocated four, independently observed next ID five.
        const auto checkCounter=[&] {
            assert(linaccess::generatedAccessColumns(project,table).isEmpty());
            assert(sql.exec("SELECT definition FROM _la_table_schema WHERE table_name='attachment_probe'") && sql.next());
            const auto columns=QJsonDocument::fromJson(sql.value(0).toByteArray()).array();sql.finish();
            const auto id=columns.at(0).toObject();assert(id.value("name").toString()=="id" && id.value("auto_number").toBool() &&
                !id.value("auto_number_native").toBool() && id.value("source_counter_last_value").toInt(-1)==4);
            for(const auto& name:{QString("_la_counter_sequences"),QString("_la_counter32_sequences")}) if(project.tables().contains(name)) {
                assert(sql.exec("SELECT COUNT(*) FROM "+name+" WHERE table_name='attachment_probe'") && sql.next() && sql.value(0).toInt()==0);sql.finish();
            }
            assert(sql.exec("PRAGMA table_info(attachment_probe)") && sql.next() && sql.value(1).toString()=="id" &&
                sql.value(2).toString()=="INT" && sql.value(4).isNull());sql.finish();
        };
        checkCounter();
        assert(!sql.exec("INSERT INTO attachment_probe(files) VALUES(99)"));sql.finish();
        assert(!sql.exec("INSERT INTO attachment_probe DEFAULT VALUES"));sql.finish();
        checkCounter();
        for(const auto& command:{QString("INSERT INTO attachment_probe VALUES(99,99)"),QString("UPDATE attachment_probe SET files=99 WHERE id=1"),QString("DELETE FROM attachment_probe WHERE id=1")}) {assert(!sql.exec(command));sql.finish();}
        linaccess::AccessTableModel model(nullptr,project);model.setTable(table);assert(model.select() && model.isReadOnly() && !model.setReadOnly(false));
        assert(!(model.flags(model.index(0,0))&Qt::ItemIsEditable) && !model.removeRows(0,1));
        auto database=linaccess::makeDaoDatabase(project);const auto cursor=database->member("OpenRecordset",{linaccess::VbaValue::string(table.toStdString())}).object;
        using linaccess::VbaValue;using linaccess::VbaRuntimeError;
        assert(!cursor->member("Updatable",{}).truthy() && cursor->isNativeType("dao.recordset2"));
        const auto fails=[](const std::function<void()>& action,int expected) {int code=0;try {action();}catch(const VbaRuntimeError& error) {code=error.number;}assert(code==expected);};
        // The native form must not offer edits to a physical archive.
        {
            QJsonObject definition{{"table",table},{"fields",QJsonArray{"id","files"}}};
            auto packet=linaccess::nativeStoredForm("ACE parent form",definition,project);
            const auto layout=linaccess::parseAccessFormLayout(QString::fromUtf8(packet.layout));
            assert(!layout.allowEdits && !layout.allowAdditions && !layout.allowDeletions);
            packet.code+=R"VBA(
Sub NewRow()
DoCmd.GoToRecord , , acNewRec
End Sub
Sub DeleteRow()
DoCmd.RunCommand acCmdDeleteRecord
End Sub
)VBA";
            AccessFormPreview preview(packet.name,packet.layout,packet.code,project);
            preview.show();QApplication::processEvents();
            auto* selector=preview.findChild<QComboBox*>("access-record-selector");
            auto* idEdit=preview.findChild<QLineEdit*>("access-control-id");
            auto* keyEdit=preview.findChild<QLineEdit*>("access-control-files");
            assert(preview.hasDataSource() && selector && selector->count()==4 && idEdit && keyEdit);
            auto* items=qobject_cast<QStandardItemModel*>(selector->model());assert(items && !items->item(0)->isEnabled());
            auto root=makePreviewFormObject(preview);
            root->assign("AllowEdits",VbaValue::logical(true));root->assign("AllowAdditions",VbaValue::logical(true));root->assign("AllowDeletions",VbaValue::logical(true));
            assert(!items->item(0)->isEnabled() && idEdit->isReadOnly() && keyEdit->isReadOnly());
            for(int i=1;i<=3;++i) {
                selector->setCurrentIndex(i);
                assert(expectedKeys.contains(idEdit->text().toInt()) && expectedKeys.value(idEdit->text().toInt())==keyEdit->text().toInt());
            }
            auto controls=makePreviewControlsObject(preview);
            auto key=controls->member("Item",{VbaValue::string("files")}).object;
            fails([&] {key->assign("Value",VbaValue::numeric(99));},2448);
            std::vector<VbaValue> args;
            assert(preview.executeProcedure("NewRow",args).errorNumber==2046);
            assert(preview.executeProcedure("DeleteRow",args).errorNumber==2046);
            assert(preview.close());
            definition.insert("form_options",linaccess::NativeFormOptions{true,true,true,false}.definition());
            fails([&] {(void)linaccess::nativeStoredForm("ACE writable form",definition,project);},3251);
            assert(linaccess::aceAttachmentTableArchive(project,table)==importedArchive);
            assert(sql.exec("SELECT id,files FROM attachment_probe"));int rows=0;
            while(sql.next()){assert(expectedKeys.value(sql.value(0).toInt())==sql.value(1).toInt());++rows;}
            assert(rows==3);sql.finish();
        }
        const auto field=cursor->member("Fields",{VbaValue::string("files")}).object;
        assert(field->isNativeType("dao.field2") && field->member("Type",{}).asNumber()==101 && field->member("IsComplex",{}).truthy() && !field->member("DataUpdatable",{}).truthy());
        assert(!cursor->member("Fields",{VbaValue::string("id")}).object->member("IsComplex",{}).truthy());
        fails([&] {cursor->member("GetRows",{VbaValue::numeric(1)});},3251);
        cursor->member("MoveFirst",{});const auto first=field->member("Value",{}).object;
        const int firstId=cursor->member("id",{}).asNumber();
        assert(first->member("RecordCount",{}).asNumber()==(firstId<=2?2:0));
        cursor->member("MoveNext",{});const auto second=field->member("Value",{}).object;
        const int secondId=cursor->member("id",{}).asNumber();
        assert(firstId!=secondId && second->member("RecordCount",{}).asNumber()==(secondId<=2?2:0));
        // A retained child cannot silently switch to the next parent.
        assert(first->member("RecordCount",{}).asNumber()==(firstId<=2?2:0));
        if(firstId<=2) {
            const auto name=QString::fromStdString(first->member("FileName",{}).asText());
            const auto destination=QDir(outputDirectory).filePath("dao-attachment.bin");
            first->member("Fields",{VbaValue::string("FileData")}).object->member("SaveToFile",{VbaValue::string(destination.toStdString())});
            assert(readFile(destination)==readFile(QDir(independentDirectory).filePath(name+".payload")));
            const auto key=expectedKeys.value(firstId);bool matched=false;
            for(const auto& record:stored.columns.front().attachments) if(record.parentKey==key && record.name==name) matched=true;
            assert(matched);
        }
        cursor->member("Requery",{});fails([&] {first->member("RecordCount",{});},3420);
        const auto reopened=field->member("Value",{}).object;cursor->member("Close",{});fails([&] {reopened->member("EOF",{});},3420);
        const auto definition=database->member("TableDefs",{VbaValue::string(table.toStdString())}).object;
        assert(!definition->member("Updatable",{}).truthy());
        const auto schemaField=definition->member("Fields",{VbaValue::string("files")}).object;
        assert(schemaField->member("Type",{}).asNumber()==101 && schemaField->member("IsComplex",{}).truthy());
        // Direct physical field origin survives a query alias and sort; this
        // is not a guess based on an integer's value or a matching label.
        const auto projected=database->member("OpenRecordset",{VbaValue::string("SELECT id,files AS docs FROM attachment_probe ORDER BY id DESC"),VbaValue::numeric(4)}).object;
        assert(projected->member("id",{}).asNumber()==3);
        const auto docs=projected->member("Fields",{VbaValue::string("docs")}).object;
        assert(docs->member("IsComplex",{}).truthy() && docs->member("Value",{}).object->member("EOF",{}).truthy());
        projected->member("MoveNext",{});assert(projected->member("id",{}).asNumber()==2);
        assert(docs->member("Value",{}).object->member("RecordCount",{}).asNumber()==2);projected->member("Close",{});
        class ParentVbaHost final:public linaccess::VbaHost {
        public:
            explicit ParentVbaHost(QSqlDatabase project):project_(std::move(project)){}
            std::shared_ptr<linaccess::VbaObject> currentDatabase() override {return linaccess::makeDaoDatabase(project_);}
            std::optional<std::string> field(std::string_view) override {return {};}
            void setField(std::string_view,std::optional<std::string>) override {assert(false);}
            void message(std::string_view) override {assert(false);}
            void saveRecord() override {assert(false);}
        private:QSqlDatabase project_;
        } host(project);
        const auto executed=linaccess::executeVbaProcedure(R"VBA(
Public Function ReadOriginalAttachments() As Long
    Dim rs As DAO.Recordset2
    Dim child As DAO.Recordset2
    Dim f As DAO.Field2
    Dim total As Long
    Set rs = CurrentDb.OpenRecordset("attachment_probe")
    Do While Not rs.EOF
        Set f = rs.Fields("files")
        If Not f.IsComplex Then Err.Raise 5
        If f.Type <> dbAttachment Then Err.Raise 5
        Set child = f.Value
        Do While Not child.EOF
            If Len(child.Fields("FileName").Value) = 0 Then Err.Raise 5
            total = total + 1
            child.MoveNext
        Loop
        child.Close
        rs.MoveNext
    Loop
    rs.Close
    ReadOriginalAttachments = total
End Function
)VBA","ReadOriginalAttachments",host);
        if(executed.status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Attachment VBA parent failed: "<<executed.explanation<<" line "<<executed.line<<"\n";
        assert(executed.status==linaccess::VbaExecutionStatus::Completed && executed.typedReturnValue && executed.typedReturnValue->asNumber()==4);
        for(const auto* command:{"UPDATE attachment_probe SET files=99 WHERE id=1","DROP TABLE attachment_probe","ALTER TABLE attachment_probe ADD COLUMN bad INTEGER"}) {
            bool refused=false;try {database->member("Execute",{linaccess::VbaValue::string(command)});}catch(const std::exception&) {refused=true;}assert(refused);
        }
        assert(linaccess::aceAttachmentTableArchive(project,table)==importedArchive);
        assert(sql.exec("SELECT COUNT(*) FROM attachment_probe") && sql.next() && sql.value(0).toInt()==3);sql.finish();
        rejected=false;try {(void)linaccess::importAceAttachmentTable(project,copy,table,hash);}catch(const std::exception&) {rejected=true;}assert(rejected);
    }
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
    if(importedArchive) assert(importedArchive==archiveId && linaccess::aceAttachmentTableArchive(project,table)==archiveId);
    const auto archived=linaccess::loadAceAttachmentArchive(project,archiveId);assert(archived.sourceEvidence==evidence.sourceEvidence && archived.columns.front().attachments.front().data.payload==evidence.columns.front().attachments.front().data.payload);
    const auto offlinePath=QDir(outputDirectory).filePath("ace-offline.bin");
    QTimer::singleShot(0,[&] {auto* viewer=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(viewer && viewer->objectName()=="ace-attachment-viewer");
        assert(!viewer->findChild<QPushButton*>("ace-attachment-archive"));auto* grid=viewer->findChild<QTableWidget*>("ace-attachment-grid");auto* save=viewer->findChild<QPushButton*>("ace-attachment-save");assert(grid && save);grid->setCurrentCell(0,4);grid->selectRow(0);
        QTimer::singleShot(0,viewer,[&] {auto* picker=qobject_cast<QFileDialog*>(QApplication::activeModalWidget());assert(picker);picker->selectFile(offlinePath);static_cast<QDialog*>(picker)->accept();});
        save->click();viewer->accept();});
    linaccess::showAceAttachmentViewer(nullptr,archived);assert(readFile(offlinePath)==readFile(destination));
    const auto corrupter="UPDATE _la_access_artifacts SET detail='invalid digest' WHERE kind='ace_attachments'";
    if(importedArchive) {
        assert(!sql.exec(corrupter));sql.finish();
        assert(linaccess::loadAceAttachmentArchive(project,archiveId).sourceEvidence==evidence.sourceEvidence);
    } else {
        assert(sql.exec(corrupter));
        bool refused=false;try {(void)linaccess::loadAceAttachmentArchive(project,archiveId);}catch(const std::exception&) {refused=true;}assert(refused);
    }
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
    // Actual Jet 4 DoCmd.TransferDatabase from both VBA and a classic
    // SaveAsText macro, with different destination names and no source writes.
    using linaccess::VbaValue;
    const auto path=QFileInfo(QString::fromLocal8Bit(argv[1])).absoluteFilePath();
    const auto originalHash=QCryptographicHash::hash(readFile(path),QCryptographicHash::Sha256);
    linaccess::NativeStandardModuleHost transferHost(&dialog,db,[]{});
    const auto program=QString("Public Sub TransferOriginal()\nDoCmd.TransferDatabase acImport, \"Microsoft Access\", \"%1\", acTable, \"3_tbl_Rezepte\", \"TransferredRecipes\", False\nEnd Sub").arg(QString(path).replace("\"","\"\""));
    const auto transfer=linaccess::executeVbaProcedure(program.toStdString(),"TransferOriginal",transferHost);
    if(transfer.status!=linaccess::VbaExecutionStatus::Completed)std::cerr<<"TransferDatabase actual procedure: "<<transfer.explanation<<"\n";
    assert(transfer.status==linaccess::VbaExecutionStatus::Completed);
    assert(check.exec("SELECT count(*) FROM TransferredRecipes")&&check.next()&&check.value(0).toInt()==4);check.finish();
    assert(check.exec("SELECT count(*) FROM (SELECT * FROM TransferredRecipes EXCEPT SELECT * FROM [3_tbl_Rezepte])")&&check.next()&&check.value(0).toInt()==0);check.finish();
    assert(check.exec("SELECT definition FROM _la_access_indexes WHERE table_name='TransferredRecipes'")&&check.next());const auto transferMetadata=QJsonDocument::fromJson(check.value(0).toByteArray()).object();check.finish();
    assert(transferMetadata.value("source_table").toString()=="3_tbl_Rezepte"&&transferMetadata.value("source_sha256").toString().toLatin1()==originalHash.toHex());
    const auto macroSource=QByteArray("Version =131074\nColumnsShown =0\nBegin\nAction =\"TransferDatabase\"\nArgument =\"0\"\nArgument =\"Microsoft Access\"\nArgument =\"")+path.toUtf8()+"\"\nArgument =\"0\"\nArgument =\"33_tbl_ZutatenRezept\"\nArgument =\"TransferredIngredients\"\nArgument =\"0\"\nArgument =\"0\"\nEnd\n";
    assert(check.prepare("INSERT INTO _la_access_artifacts(source_sha256,source_filename,kind,name,status,format,detail,source_bytes) VALUES(?,'fixture','macro','ClassicTransferDatabase','source_only','access-saveastext','synthetic',?)"));check.addBindValue(originalHash.toHex());check.addBindValue(macroSource);assert(check.exec());check.finish();
    auto commands=transferHost.applicationObject()->member("DoCmd",{}).object;
    commands->member("RunMacro",{VbaValue::string("ClassicTransferDatabase")});
    assert(check.exec("SELECT count(*) FROM TransferredIngredients")&&check.next()&&check.value(0).toInt()==35);check.finish();
    assert(check.exec("SELECT count(*) FROM (SELECT * FROM TransferredIngredients EXCEPT SELECT * FROM [33_tbl_ZutatenRezept])")&&check.next()&&check.value(0).toInt()==0);check.finish();
    const auto args=[&](int mode,const std::string& dest,bool structureOnly=false){return std::vector<VbaValue>{VbaValue::integer(mode),VbaValue::string("Microsoft Access"),VbaValue::string(path.toStdString()),VbaValue::integer(0),VbaValue::string("3_tbl_Rezepte"),VbaValue::string(dest),VbaValue::logical(structureOnly)};};
    for(const auto& failure:{args(0,"transferredrecipes"),args(2,"NoLink"),args(0,"CounterStructure",true)}) {
        int error=0;try{commands->member("TransferDatabase",failure);}catch(const linaccess::VbaRuntimeError& failed){error=failed.number;}assert(error==3251);
    }
    bool stale=false;try{(void)linaccess::importJet4Table(db,path,"3_tbl_Rezepte","StaleImport",false,QByteArray(64,'0'));}catch(const std::exception&){stale=true;}assert(stale);
    assert(check.exec("CREATE TEMP TABLE ShadowTransfer(x)"));check.finish();int shadow=0;try{commands->member("TransferDatabase",args(0,"ShadowTransfer"));}catch(const linaccess::VbaRuntimeError& error){shadow=error.number;}assert(shadow==3251);
    assert(check.exec("SELECT count(*) FROM main.sqlite_schema WHERE name IN ('NoLink','CounterStructure','StaleImport','ShadowTransfer')")&&check.next()&&check.value(0).toInt()==0);check.finish();assert(check.exec("DROP TABLE temp.ShadowTransfer"));check.finish();
    assert(check.exec("SELECT count(*) FROM TransferredRecipes")&&check.next()&&check.value(0).toInt()==4);check.finish();
    assert(QCryptographicHash::hash(readFile(path),QCryptographicHash::Sha256)==originalHash);
    auto loginArgs=args(0,"NoStoreLogin");loginArgs.push_back(VbaValue::logical(true));int loginError=0;
    try{commands->member("TransferDatabase",loginArgs);}catch(const linaccess::VbaRuntimeError& error){loginError=error.number;}assert(loginError==3251);
    auto tooMany=macroSource;tooMany.replace("End\n","Argument =\"0\"\nEnd\n");int argumentError=0;
    try{(void)linaccess::decodeAccessMacroSource(tooMany);}catch(const linaccess::VbaRuntimeError& error){argumentError=error.number;}assert(argumentError==450);
    // A renamed full copy must keep the actual stored allocator. A late
    // physical-index failure must leave neither schema nor partial data.
    assert(check.exec("INSERT INTO TransferredRecipes(Rezeptname) VALUES('Transfer probe')"));check.finish();
    assert(check.exec("SELECT RezeptNr FROM TransferredRecipes WHERE Rezeptname='Transfer probe'")&&check.next()&&check.value(0).toInt()==5);check.finish();
    assert(check.exec("SELECT count(*) FROM [3_tbl_Rezepte]")&&check.next()&&check.value(0).toInt()==4);check.finish();
    assert(check.exec("CREATE INDEX Collision_Rezeptname ON TransferredRecipes(Rezeptname)"));check.finish();
    int lateError=0;try{commands->member("TransferDatabase",args(0,"Collision"));}catch(const linaccess::VbaRuntimeError& error){lateError=error.number;}assert(lateError==3251);
    for(const auto& statement:{"SELECT count(*) FROM main.sqlite_schema WHERE name='Collision'",
        "SELECT count(*) FROM _la_table_schema WHERE table_name='Collision'",
        "SELECT count(*) FROM _la_access_indexes WHERE table_name='Collision'",
        "SELECT count(*) FROM _la_import_log WHERE name='Collision'",
        "SELECT count(*) FROM sqlite_sequence WHERE name='Collision'"}){
        assert(check.exec(statement)&&check.next()&&check.value(0).toInt()==0);check.finish();
    }
    assert(check.exec("SELECT count(*) FROM main.sqlite_schema WHERE type='index' AND name='Collision_Rezeptname' AND tbl_name='TransferredRecipes'")&&check.next()&&check.value(0).toInt()==1);check.finish();
    // The Inspector uses the same immutable import path. A stale disposable
    // file after preview is refused, while the first imported table survives.
    const auto disposable=temp.filePath("inspector-source.mdb");assert(QFile::copy(path,disposable));
    auto singleDb=QSqlDatabase::addDatabase("QSQLITE","single-jet4-inspector-test");singleDb.setDatabaseName(temp.filePath("single-jet4.linaccess"));assert(singleDb.open());QSqlQuery singleQuery(singleDb);
    assert(singleQuery.exec("CREATE TABLE _la_import_log(source_file,kind,name,status,details)"));singleQuery.finish();
    {AccessInspector single(disposable,singleDb);single.show();QApplication::processEvents();
        QPushButton *preview=nullptr,*copy=nullptr;
        for(auto* button:single.findChildren<QPushButton*>()){
            if(button->text()=="Tabelle ansehen")preview=button;
            if(button->text()=="Typisierte Kopie ins Projekt importieren")copy=button;
        }assert(preview&&copy);
        const auto choose=[&](const QString& name){
            bool selected=false;for(auto* list:single.findChildren<QListWidget*>()){const auto matches=list->findItems(name,Qt::MatchExactly);if(!matches.isEmpty()){list->setCurrentItem(matches.front());selected=true;}}
            assert(selected);preview->click();assert(copy->isEnabled());
        };
        choose("3_tbl_Rezepte");copy->click();
        assert(singleQuery.exec("SELECT count(*) FROM [3_tbl_Rezepte]")&&singleQuery.next()&&singleQuery.value(0).toInt()==4);singleQuery.finish();
        choose("33_tbl_ZutatenRezept");
        QFile changed(disposable);assert(changed.open(QIODevice::Append)&&changed.write("stale-preview-probe")==19);changed.close();
        respond.stop();bool staleWarning=false;
        QTimer confirm;QObject::connect(&confirm,&QTimer::timeout,&single,[&]{
            for(auto* widget:QApplication::topLevelWidgets())if(auto* message=qobject_cast<QMessageBox*>(widget);message&&message->isVisible()){
                if(message->standardButtons()&QMessageBox::Yes)message->button(QMessageBox::Yes)->click();
                else {staleWarning|=message->text().contains("seit der Vorschau verändert");message->accept();}
            }
        });confirm.start(20);copy->click();confirm.stop();respond.start(20);
        assert(staleWarning);
        assert(singleQuery.exec("SELECT count(*) FROM main.sqlite_schema WHERE name='33_tbl_ZutatenRezept'")&&singleQuery.next()&&singleQuery.value(0).toInt()==0);singleQuery.finish();
        assert(singleQuery.exec("SELECT count(*) FROM [3_tbl_Rezepte]")&&singleQuery.next()&&singleQuery.value(0).toInt()==4);singleQuery.finish();
        assert(single.close());
    }
    singleDb.close();
    assert(QCryptographicHash::hash(readFile(path),QCryptographicHash::Sha256)==originalHash);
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
