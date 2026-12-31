#include "bridge_importer.hpp"
#include "access_form_import.hpp"
#include "vba_analyzer.hpp"
#include "vba_runtime.hpp"
#include "vba_source_codec.hpp"
#include "access_table_import.hpp"
#include "access_query.hpp"
#include "access_form_preview.hpp"
#include "access_form_objects.hpp"
#include "execution_capabilities.hpp"

#include <QApplication>
#include <QFile>
#include <QCryptographicHash>
#include <QDir>
#include <QMainWindow>
#include <QToolBar>
#include <QComboBox>
#include <QJsonDocument>
#include <QMessageBox>
#include <QPushButton>
#include <QSqlDatabase>
#include <QSqlQuery>
#include <QTemporaryDir>
#include <QTimer>
#include <QTableWidget>
#include <QTextBrowser>

#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>
#include <iostream>

namespace {
void verifyOriginalRecipeForm(const QString& input,const QJsonArray& objects,QSqlDatabase db,const QString& mdb) {
    // Bridge remains source-only until actual physical Jet 4 tables are
    // imported into this disposable test project.
    QSqlQuery q(db);assert(q.exec("CREATE TABLE IF NOT EXISTS _la_import_log(source_file,kind,name,status,details)"));
    QFile source(mdb);assert(source.open(QIODevice::ReadOnly));QCryptographicHash hash(QCryptographicHash::Sha256);
    assert(hash.addData(&source));const auto expected=hash.result().toHex();source.close();
    for(const auto* name:{"3_tbl_Rezepte","33_tbl_ZutatenRezept"})
        assert(linaccess::importJet4Table(db,mdb,name,name,false,expected)>0);
    const auto exactArtifact=[&](const QString& kind,const QString& name){
        QByteArray bytes;int found=0;
        for(const auto& item:objects){const auto a=item.toObject();if(a["kind"]!=kind||a["name"]!=name)continue;
            QFile file(QDir(input).filePath(a["file"].toString()));assert(file.open(QIODevice::ReadOnly));bytes=file.readAll();
            assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==a["sha256"].toString().toLatin1().toLower());++found;}
        assert(found==1&&!bytes.isEmpty());
        QSqlQuery stored(db);assert(stored.prepare("SELECT source_bytes FROM _la_access_artifacts WHERE kind=? AND name=?"));
        stored.addBindValue(kind);stored.addBindValue(name);assert(stored.exec()&&stored.next()&&stored.value(0).toByteArray()==bytes&&!stored.next());
        return bytes;
    };
    const auto layout=exactArtifact("form","3_frm_Rezepte"),code=exactArtifact("vba","Form_3_frm_Rezepte");
    const auto definition=linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(layout));
    const auto ingredientSource=exactArtifact("query","33_qry_ZutatenRezept");
    const auto countTable=[&](const QString& name){QSqlQuery count(db);assert(count.exec("SELECT count(*) FROM ["+name+"]")&&count.next());return count.value(0).toLongLong();};
    const auto recipes=countTable("3_tbl_Rezepte"),ingredients=countTable("33_tbl_ZutatenRezept");assert(recipes>0&&ingredients>0);
    assert(q.exec("SELECT RezeptNr,Rezeptname FROM [3_tbl_Rezepte] ORDER BY RezeptNr DESC LIMIT 1")&&q.next());
    const auto lastId=q.value(0).toLongLong();const auto lastName=q.value(1).toString();q.finish();
    // Prove the missing source independently of the visual placeholders.
    assert(!db.tables().contains("2_tbl_Nährwerte",Qt::CaseInsensitive));
    assert(q.prepare("SELECT count(*) FROM _la_access_artifacts WHERE kind='query' AND name=? COLLATE NOCASE"));
    q.addBindValue("333_qry_NährwerteProRezProPerson");assert(q.exec()&&q.next()&&q.value(0).toInt()==0);q.finish();
    int ingredientError=0;
    try{(void)linaccess::accessQueryColumns(db,linaccess::compileAccessQuery(linaccess::decodeVbaSource(ingredientSource)));}
    catch(const linaccess::VbaRuntimeError& error){ingredientError=error.number;}
    std::cerr<<"Original ingredient source error="<<ingredientError<<"\n";
    assert(ingredientError==3078);
    QMainWindow project;auto* toolbar=project.addToolBar("Project");toolbar->addAction("Test command");
    AccessFormPreview parent("3_frm_Rezepte",layout,code,db,&project);
    parent.show();QApplication::setActiveWindow(&parent);QApplication::processEvents();
    const auto opened=parent.eventResult("OnOpen");
    auto root=makePreviewFormObject(parent);
    auto* selector=parent.findChild<QComboBox*>("access-record-selector");
    std::cerr<<"Original recipes: rows="<<recipes<<", open="<<(opened?static_cast<int>(opened->status):-1)
             <<", error="<<(opened?opened->errorNumber:0)<<", maximize="<<parent.isMaximized()
             <<", record="<<root->member("CurrentRecord",{}).asNumber()<<", source error="<<ingredientError<<"\n";
    assert(opened&&opened->status==linaccess::VbaExecutionStatus::Completed&&!opened->cancelled&&parent.hasDataSource());
    assert(parent.isMaximized()&&selector&&selector->count()==recipes+1&&selector->currentIndex()==recipes);
    assert(root->member("CurrentRecord",{}).asNumber()==recipes);
    bool key=false,name=false;int childErrors=0;
    for(const auto& control:definition.controls) {
        if(control.controlSource=="RezeptNr") {assert(root->item(control.name.toStdString()).asNumber()==lastId);key=true;}
        if(control.controlSource=="Rezeptname") {assert(QString::fromStdString(root->item(control.name.toStdString()).asText())==lastName);name=true;}
        if(control.type=="Subform"){
            int unavailable=0;try{(void)root->member("Controls",{linaccess::VbaValue::string(control.name.toStdString())}).object->member("Form",{});}
            catch(const linaccess::VbaRuntimeError& error){unavailable=error.number;}
            std::cerr<<"Original recipe subform unavailable code="<<unavailable<<"\n";
            if(control.sourceObject=="Form.33_Ufo_frm_ZutatenRezept")assert(unavailable==3078);
            else {assert(control.sourceObject=="Form.333_Ufo_Rezept_NWProRezProPerson");assert(unavailable==3265);}
            ++childErrors;
        }
    }
    assert(key&&name&&childErrors==2&&!parent.hasUnsavedChanges());
    const auto decodedDigest=QString::fromLatin1(QCryptographicHash::hash(linaccess::decodeVbaSource(code).toUtf8(),QCryptographicHash::Sha256).toHex());
    int actualOpens=0;for(auto item:linaccess::executionObservations(db)){const auto row=item.toObject();
        if(row["kind"]=="vba"&&row["source_sha256"].toString()==decodedDigest&&row["procedure"]=="Form_Open"&&row["status"]=="completed")++actualOpens;}
    assert(actualOpens==1);
    if(expected=="04a0ce0a02ce410575aa4317f503964a35e522f24aa88bfe847b7fcbf7aeb01f") {
        QSet<QString> fields;QSqlQuery schema(db);assert(schema.exec("PRAGMA table_info([3_tbl_Rezepte])"));while(schema.next())fields.insert(schema.value(1).toString());schema.finish();
        assert(fields==QSet<QString>({"RezeptNr","Rezeptname","Rezeptbeschreibung","AnzahlPortionen"}));
        for(const auto* name:{"Anleitung","Anmerkungen","Anleitung1"}) {
            const auto control=root->objectMember(name,{}).object;assert(control&&control->member("EnterKeyBehavior",{}).truthy()&&!fields.contains(name));
        }
        assert(!parent.hasUnsavedChanges()&&root->member("CurrentRecord",{}).asNumber()==recipes);
        std::cout<<"Original Keks EnterKeyBehavior: 3 live control properties verified; bound source fields absent, no editing attempted\n";
    }
    assert(countTable("3_tbl_Rezepte")==recipes&&countTable("33_tbl_ZutatenRezept")==ingredients&&parent.close());
}
}
int main(int argc, char** argv) {
    QApplication app(argc, argv);
    assert(argc == 8);
    const QString input = QString::fromLocal8Bit(argv[1]);
    const int expectedTotal = QString::fromLocal8Bit(argv[2]).toInt();
    const int expectedForms = QString::fromLocal8Bit(argv[3]).toInt();
    const int expectedReports = QString::fromLocal8Bit(argv[4]).toInt();
    const int expectedQueries = QString::fromLocal8Bit(argv[5]).toInt();
    const int expectedVba = QString::fromLocal8Bit(argv[6]).toInt();
    const int expectedModules = QString::fromLocal8Bit(argv[7]).toInt();
    QFile manifest(input + "/manifest.json");
    assert(manifest.open(QIODevice::ReadOnly));
    const auto document = QJsonDocument::fromJson(manifest.readAll());
    assert(document.isObject());
    assert(document.object().value("objects").toArray().size() == expectedTotal);
    if(expectedTotal==28)assert(document.object()["access"].toObject()["version"].toString()=="11.0"&&document.object()["source"].toObject()["sha256"].toString()=="04a0ce0a02ce410575aa4317f503964a35e522f24aa88bfe847b7fcbf7aeb01f");
    int metadataOnly=0,sourceOnly=0;
    for (const auto& value : document.object().value("objects").toArray()) {
        assert(value.isObject());
        const auto entry=value.toObject();const auto status=entry.value("status").toString(),kind=entry.value("kind").toString();
        assert(status=="source_only"||(expectedTotal==28&&status=="metadata_only"&&(kind=="report_metadata"||kind=="query_metadata")));
        if(status=="source_only")++sourceOnly;else ++metadataOnly;
    }
    assert(expectedTotal==28?(sourceOnly==26&&metadataOnly==2):(sourceOnly==expectedTotal&&metadataOnly==0));

    QTemporaryDir tmp;
    assert(tmp.isValid());
    auto db = QSqlDatabase::addDatabase("QSQLITE", "real-bridge-test");
    db.setDatabaseName(tmp.filePath("source.linaccess"));
    assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE _la_access_artifacts ("
        "id INTEGER PRIMARY KEY AUTOINCREMENT, "
        "source_sha256 TEXT NOT NULL, source_filename TEXT NOT NULL, "
        "kind TEXT NOT NULL, name TEXT NOT NULL, status TEXT NOT NULL, "
        "format TEXT NOT NULL, detail TEXT NOT NULL, source_bytes BLOB, "
        "UNIQUE(source_sha256,kind,name,format))"));
    BridgeImporter importer(input, db);
    QPushButton* importButton = nullptr;
    for (auto* button : importer.findChildren<QPushButton*>()) {
        if (button->text().contains("Alle Artefakte")) importButton = button;
    }
    assert(importButton && importButton->isEnabled());
    QTimer answers;
    QObject::connect(&answers, &QTimer::timeout, &importer, [] {
        for (auto* top : QApplication::topLevelWidgets()) {
            auto* message = qobject_cast<QMessageBox*>(top);
            if (!message || !message->isVisible()) continue;
            if (auto* yes = message->button(QMessageBox::Yes)) yes->click();
            else if (auto* ok = message->button(QMessageBox::Ok)) ok->click();
        }
    });
    answers.start(15);
    QTimer::singleShot(0, importButton, &QPushButton::click);
    QTimer::singleShot(12000, &importer, &QDialog::reject);
    assert(importer.exec() == QDialog::Accepted);

    assert(query.exec("SELECT kind,COUNT(*) FROM _la_access_artifacts GROUP BY kind"));
    int total = 0, forms = 0, reports = 0, queries = 0, vba = 0, modules = 0;
    while (query.next()) {
        const auto kind = query.value(0).toString();
        const auto number = query.value(1).toInt();
        total += number;
        if (kind == "form") forms = number;
        if (kind == "report") reports = number;
        if (kind == "query") queries = number;
        if (kind == "vba") vba = number;
        if (kind == "module") modules = number;
    }
    assert(total == expectedTotal && forms == expectedForms && reports == expectedReports
        && queries == expectedQueries && vba == expectedVba && modules == expectedModules);
    assert(query.exec("SELECT name,source_bytes FROM _la_access_artifacts "
                      "WHERE kind='vba' AND status='source_only'"));
    int procedureCount = 0;
    int verifiedActions = 0;
    struct BridgeHost final : linaccess::VbaHost {
        int maximized = 0;
        int navigated = 0;
        void maximizeForm() override { ++maximized; }
        void gotoLastRecord() override { ++navigated; }
        void message(std::string_view) override {}
        void saveRecord() override {}
        std::optional<std::string> field(std::string_view) override { return {}; }
        void setField(std::string_view, std::optional<std::string>) override {}
    };
    while (query.next()) {
        const auto module = linaccess::decodeVbaSource(query.value(1).toByteArray());
        const auto analysis = linaccess::analyzeVba(module.toUtf8().toStdString());
        procedureCount += static_cast<int>(analysis.procedures.size());
        if (query.value(0).toString() == "Form_3_frm_Rezepte") {
            BridgeHost host;
            const auto executed = linaccess::executeVbaProcedure(
                module.toUtf8().toStdString(), "Form_Open", host);
            assert(executed.status == linaccess::VbaExecutionStatus::Completed);
            assert(!executed.cancelled);
            assert(host.maximized == 1 && host.navigated == 1);
            verifiedActions = 2;
        }
    }
    if (expectedTotal == 26 || expectedTotal == 28) {
        assert(procedureCount == 8 && verifiedActions == 2);
        assert(query.exec("SELECT source_bytes FROM _la_access_artifacts "
                          "WHERE kind='form' AND name='3_frm_Rezepte'"));
        assert(query.next());
        const auto form = linaccess::parseAccessFormText(
            linaccess::decodeVbaSource(query.value(0).toByteArray()));
        assert(form.recordSource == "3_tbl_Rezepte");
        assert(form.controlSources.contains("Rezeptname"));
        assert(form.eventNames.contains("OnOpen"));
        assert(query.exec("SELECT source_bytes FROM _la_access_artifacts "
                          "WHERE kind='form' AND name='33_Ufo_frm_ZutatenRezept'"));
        assert(query.next());
        const auto subform = linaccess::parseAccessFormText(
            linaccess::decodeVbaSource(query.value(0).toByteArray()));
        assert(subform.recordSource == "33_qry_ZutatenRezept");
        query.finish();answers.stop();
        const auto mdb=qEnvironmentVariable("LINACCESS_RECIPE_MDB");
        if(!mdb.isEmpty())verifyOriginalRecipeForm(input,document.object().value("objects").toArray(),db,mdb);

    } else if (expectedTotal == 192) {
        assert(procedureCount == 187);
        assert(verifiedActions == 0); // Untrusted complex VBA is never executed in this import test.
        assert(query.exec("SELECT source_bytes FROM _la_access_artifacts "
                          "WHERE kind='form' AND name='frmRegistrierkasse'"));
        assert(query.next());
        const auto registerForm = linaccess::parseAccessFormText(
            linaccess::decodeVbaSource(query.value(0).toByteArray()));
        assert(!registerForm.recordSource.isEmpty() || !registerForm.controlSources.isEmpty());
        query.finish();
        const auto mdb=qEnvironmentVariable("LINACCESS_MACRO_MDB");
        if(!mdb.isEmpty()) {
            // The real Bridge export lacks macro bodies. Preview the separate
            // MDB supplement, import twice and check that all original entries
            // survive and that no duplicate or executable startup is created.
            for(int pass=0;pass<2;++pass) {
                BridgeImporter supplement(mdb,db);
                auto* grid=supplement.findChild<QTableWidget*>();
                auto* source=supplement.findChild<QTextBrowser*>();
                assert(grid && grid->rowCount()==4 && source && source->toPlainText().contains("Action ="));
                QPushButton* accept=nullptr;
                for(auto* button:supplement.findChildren<QPushButton*>())
                    if(button->text().contains("Alle Artefakte")) accept=button;
                assert(accept && accept->isEnabled());
                QTimer::singleShot(0,accept,&QPushButton::click);
                QTimer::singleShot(12000,&supplement,&QDialog::reject);
                assert(supplement.exec()==QDialog::Accepted);
                assert(query.exec("SELECT COUNT(*),SUM(kind='macro' AND status='source_only' AND "
                                  "format='access-saveastext' AND length(source_bytes)>0), COUNT(DISTINCT source_sha256) "
                                  "FROM _la_access_artifacts") && query.next());
                assert(query.value(0).toInt()==expectedTotal+4 && query.value(1).toInt()==4 && query.value(2).toInt()==2);
                query.finish();
            }
        }
    }
    std::cout << "Real Access Bridge verified: " << total << (expectedTotal==28?" artifacts (26 source-only, 2 metadata-only), ":" source-only artifacts, ")
              << vba << " VBA files, " << procedureCount << " procedures; "
              << verifiedActions << " small, explicitly scoped host actions.\n";
}
