#include "bridge_importer.hpp"
#include "native_report_metadata.hpp"
#include "vba_runtime.hpp"
#include "vba_source_codec.hpp"

#include <QApplication>
#include <QCryptographicHash>
#include <QDir>
#include <QFile>
#include <QJsonDocument>
#include <QMessageBox>
#include <QPushButton>
#include <QSqlDatabase>
#include <QSqlError>
#include <QSqlQuery>
#include <QTemporaryDir>
#include <QTextBrowser>
#include <QTimer>

// Tests must stay active in Release builds (which normally define NDEBUG).
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>
#include <iostream>

namespace {
class TestModuleHost final : public linaccess::VbaHost {
public:
    std::string lastMessage;
    std::optional<std::string> field(std::string_view) override { return std::nullopt; }
    void setField(std::string_view, std::optional<std::string>) override { assert(false); }
    void message(std::string_view text) override { lastMessage = std::string(text); }
    void saveRecord() override { assert(false); }
};
}

namespace {
bool makeCatalog(QSqlDatabase& db) {
    QSqlQuery query(db);
    return query.exec("CREATE TABLE _la_access_artifacts ("
                      "id INTEGER PRIMARY KEY AUTOINCREMENT, "
                      "source_sha256 TEXT NOT NULL, source_filename TEXT NOT NULL, "
                      "kind TEXT NOT NULL, name TEXT NOT NULL, status TEXT NOT NULL, "
                      "format TEXT NOT NULL, detail TEXT NOT NULL, source_bytes BLOB, "
                      "UNIQUE(source_sha256,kind,name,format))");
}

int importWithAutomaticMessageAnswers(BridgeImporter& dialog, int timeoutMs, bool allowMismatch = false) {
    QPushButton* importButton = nullptr;
    for (auto* button : dialog.findChildren<QPushButton*>()) {
        if (button->text().contains("Alle Artefakte")) importButton = button;
    }
    assert(importButton != nullptr && importButton->isEnabled());
    QTimer answer;
    QObject::connect(&answer, &QTimer::timeout, &dialog, [&dialog, allowMismatch] {
        for (auto* widget : QApplication::topLevelWidgets()) {
            auto* box = qobject_cast<QMessageBox*>(widget);
            if (!box || !box->isVisible()) continue;
            if (box->icon() == QMessageBox::Critical) {
                box->accept();
                dialog.reject();
            } else if (box->icon() == QMessageBox::Warning && !allowMismatch) {
                assert(box->defaultButton() == box->button(QMessageBox::No));
                box->button(QMessageBox::No)->click();
                dialog.reject();
            } else if (box->standardButtons() & QMessageBox::Yes)
                box->button(QMessageBox::Yes)->click();
            else
                box->accept();
        }
    });
    answer.start(10);
    QTimer::singleShot(0, importButton, &QPushButton::click);
    QTimer::singleShot(timeoutMs, &dialog, &QDialog::reject);
    return dialog.exec();
}

int count(QSqlDatabase& db) {
    QSqlQuery query(db);
    assert(query.exec("SELECT COUNT(*) FROM _la_access_artifacts"));
    assert(query.next());
    return query.value(0).toInt();
}

void testMacroSupplement(QSqlDatabase& db, const QString& directory) {
    // Existing bridge sources plus an MDBTools name-only record from the same file.
    QSqlQuery query(db);
    assert(query.exec("INSERT INTO _la_access_artifacts "
                      "SELECT NULL,source_sha256,source_filename,'macro','Prüfen','metadata_only',"
                      "'mdbtools_catalog_v1','',NULL FROM _la_access_artifacts LIMIT 1"));
    const auto originalId = query.lastInsertId().toLongLong();
    assert(query.exec("INSERT INTO _la_access_artifacts "
                      "SELECT NULL,source_sha256,source_filename,'form','Bestand','source_only',"
                      "'access-saveastext','',x'4123' FROM _la_access_artifacts LIMIT 1"));
    assert(query.exec("CREATE TEMP TABLE saved AS SELECT * FROM _la_access_artifacts WHERE kind!='macro'"));
    assert(query.exec("CREATE TABLE _la_objects(kind TEXT,name TEXT,definition TEXT)"));
    assert(query.exec("INSERT INTO _la_objects VALUES('macro','Stück','{}')"));
    assert(count(db) == 4);

    const auto write = [&](const QString& name, const QByteArray& bytes) {
        QFile file(QDir(directory).filePath(name));
        assert(file.open(QIODevice::WriteOnly | QIODevice::Truncate));
        assert(file.write(bytes) == bytes.size());
        return QString::fromLatin1(QCryptographicHash::hash(bytes, QCryptographicHash::Sha256).toHex());
    };
    QByteArray bytes = QByteArray::fromHex("fffe");
    for (const char ch : QByteArray("Version =196611\r\nBegin\r\n    Action =\"StopMacro\"\r\nEnd\r\n")) {
        bytes.append(ch);
        bytes.append('\0');
    }
    const QJsonObject macro{{"kind","macro"}, {"name","PRÜFEN"}, {"format","access-saveastext"},
                            {"status","source_only"}, {"file","macro.txt"}, {"detail",""},
                            {"sha256",write("macro.txt", bytes)}};
    const QJsonObject metadata{{"kind","query_metadata"}, {"name","(DAO query fields)"},
                               {"format","access-dao-field-metadata"}, {"status","metadata_only"},
                               {"file","fields.json"}, {"sha256",write("fields.json","{}")}, {"detail",""}};
    const auto run = [&](QJsonArray objects, bool mismatch = false, bool accept = false, bool scoped = true) {
        QJsonObject manifest{{"format","linaccess-bridge-v1"},
            {"source",QJsonObject{{"filename","synthetic.mdb"},{"sha256",QString(64, mismatch ? 'a' : '0')}}},
            {"objects",objects}};
        if (scoped) manifest.insert("scope","macros_only");
        write("manifest.json", QJsonDocument(manifest).toJson());
        BridgeImporter dialog(directory, db);
        if (objects.at(0).toObject() == macro)
            assert(dialog.findChild<QTextBrowser*>()->toPlainText().contains("StopMacro"));
        return importWithAutomaticMessageAnswers(dialog, 1500, accept);
    };
    auto other = macro;
    other["name"] = "STÜCK";
    assert(run({macro, other}) == QDialog::Rejected); // native Unicode collision
    other["name"] = "prüfen";
    assert(run({macro, other}) == QDialog::Rejected); // duplicate in package
    other["name"] = "Neu";
    other["kind"] = "query";
    assert(run({macro, other}) == QDialog::Rejected); // declared macro scope cannot smuggle query SQL
    other["kind"] = "macro";
    assert(run({other}, true) == QDialog::Rejected); // different MDB, default No
    assert(count(db) == 4);
    assert(query.exec("CREATE TRIGGER reject_fields BEFORE INSERT ON _la_access_artifacts "
                      "WHEN NEW.kind='query_metadata' BEGIN SELECT RAISE(ABORT,'test rollback'); END"));
    assert(run({macro, metadata}) == QDialog::Rejected);
    assert(query.exec("SELECT status,source_bytes FROM _la_access_artifacts WHERE kind='macro'"));
    assert(query.next() && query.value(0).toString()=="metadata_only" && query.value(1).isNull());
    query.finish();
    assert(query.exec("DROP TRIGGER reject_fields"));
    assert(run({macro, metadata}) == QDialog::Accepted);
    assert(count(db) == 5);
    assert(run({macro, metadata}, false, false, false) == QDialog::Accepted); // legacy packet is idempotent
    assert(count(db) == 5);
    assert(query.exec("SELECT id,status,format,source_bytes FROM _la_access_artifacts WHERE kind='macro'"));
    assert(query.next() && query.value(0).toLongLong() == originalId);
    assert(query.value(1).toString() == "source_only" && query.value(2).toString() == "access-saveastext");
    assert(query.value(3).toByteArray() == bytes);
    query.finish();
    auto conflict = macro;
    conflict["file"] = "different.txt";
    conflict["sha256"] = write("different.txt", "different source");
    assert(run({other, conflict}) == QDialog::Rejected);
    assert(count(db) == 5);
    assert(run({other}, true, true) == QDialog::Accepted); // explicitly confirmed other source
    assert(count(db) == 6);
    assert(query.exec("SELECT * FROM saved EXCEPT SELECT * FROM _la_access_artifacts"));
    assert(!query.next() && !query.lastError().isValid());
}

void testReportSupplement(const QString& directory) {
    auto db=QSqlDatabase::addDatabase("QSQLITE","report-supplement");db.setDatabaseName(":memory:");assert(db.open() && makeCatalog(db));
    const QString origin(64,'a');const QByteArray text="Begin Report\nBegin BreakLevel\nControlSource =\"id\"\nEnd\nEnd\n";
    QSqlQuery query(db);
    auto insert=[&](QString kind,QString name,QString status,QString format,QByteArray bytes,QString hash) {
        assert(query.prepare("INSERT INTO _la_access_artifacts(source_sha256,source_filename,kind,name,status,format,detail,source_bytes) VALUES(?,'original.mdb',?,?,?,?,'',?)"));
        query.addBindValue(hash);query.addBindValue(kind);query.addBindValue(name);query.addBindValue(status);query.addBindValue(format);query.addBindValue(bytes);assert(query.exec());query.finish();
    };
    insert("report","A","source_only","access-saveastext",text,origin);
    insert("report","B","source_only","access-saveastext",text,origin);
    insert("report_metadata","A","failed","access-report-design-metadata",{},origin);
    assert(query.exec("CREATE TEMP TABLE saved_reports AS SELECT * FROM _la_access_artifacts WHERE kind='report'"));query.finish();
    auto write=[&](QString file,QByteArray bytes) {QFile out(QDir(directory).filePath(file));assert(out.open(QIODevice::WriteOnly|QIODevice::Truncate));assert(out.write(bytes)==bytes.size());return QString::fromLatin1(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex());};
    QJsonArray levels;levels.append(QJsonObject{{"index",0},{"status","read"},{"control_source","id"},
        {"sort_order",false},{"group_header",false},{"group_footer",false},{"group_on",0},{"group_interval",1},{"keep_together",0}});
    for(int i=1;i<10;++i) levels.append(QJsonObject{{"index",i},{"status","unavailable"}});
    const auto reportHash=write("report.txt",text);
    const auto packet=[&](QString name,QString hash,QString sourceDigest) {
        QJsonObject data{{"format","linaccess-access-report-groups-v1"},{"source_sha256",sourceDigest},{"report_sha256",hash},{"report_name",name},{"view","design"},{"levels",levels}};
        const auto file=name+".json";return QJsonObject{{"kind","report_metadata"},{"name",name},{"status","metadata_only"},{"format","access-report-design-metadata"},{"file",file},{"detail",""},{"sha256",write(file,QJsonDocument(data).toJson())}};
    };
    const auto report=[&](QString name) {return QJsonObject{{"kind","report"},{"name",name},{"status","source_only"},{"format","access-saveastext"},{"file","report.txt"},{"detail",""},{"sha256",reportHash}};};
    const auto run=[&](QJsonArray objects,QString hash) {
        const QJsonObject manifest{{"format","linaccess-bridge-v1"},{"scope","report_metadata_only"},{"source",QJsonObject{{"filename","original.mdb"},{"sha256",hash}}},{"objects",objects}};
        write("manifest.json",QJsonDocument(manifest).toJson());BridgeImporter dialog(directory,db);return importWithAutomaticMessageAnswers(dialog,1500);
    };
    auto a=packet("A",reportHash,origin),b=packet("B",reportHash,origin);
    assert(run({report("A"),a,report("B"),packet("B",QString(64,'b'),origin)},origin)==QDialog::Rejected);
    assert(count(db)==3);assert(query.exec("SELECT status FROM _la_access_artifacts WHERE kind='report_metadata'"));assert(query.next() && query.value(0).toString()=="failed");query.finish();
    b=packet("B",reportHash,origin);
    auto failedReport=report("C");failedReport["status"]="failed";failedReport["file"]="";failedReport["sha256"]="";
    auto failedMetadata=failedReport;failedMetadata["kind"]="report_metadata";failedMetadata["format"]="access-report-design-metadata";
    auto injected=report("Injected");injected["kind"]="query";
    assert(run({report("A"),a,injected},origin)==QDialog::Rejected);
    assert(run({report("A"),a},QString(64,'b'))==QDialog::Rejected);
    assert(query.exec("CREATE TRIGGER reject_report_metadata BEFORE INSERT ON _la_access_artifacts WHEN NEW.kind='report_metadata' BEGIN SELECT RAISE(ABORT,'test rollback'); END"));
    assert(run({report("A"),a,report("B"),b},origin)==QDialog::Rejected);
    assert(query.exec("SELECT status FROM _la_access_artifacts WHERE kind='report_metadata'"));assert(query.next() && query.value(0).toString()=="failed");query.finish();
    assert(query.exec("DROP TRIGGER reject_report_metadata"));
    assert(run({report("A"),a,report("B"),b,failedReport,failedMetadata},origin)==QDialog::Accepted);
    assert(count(db)==4);
    assert(run({report("A"),a,report("B"),b},origin)==QDialog::Accepted);assert(count(db)==4);
    auto recovered=linaccess::parseAccessFormLayout(QString::fromUtf8(text));
    assert(!recovered.reportGroups[0].groupOn && linaccess::recoverReportGroupMetadata(recovered,db,"A",text) && recovered.reportGroups[0].groupOn==0);
    auto changed=levels[0].toObject();changed.insert("sort_order",true);levels[0]=changed;
    auto conflict=packet("A",reportHash,origin);
    assert(run({report("A"),conflict},origin)==QDialog::Rejected);assert(count(db)==4);
    changed.insert("sort_order",false);levels[0]=changed;a=packet("A",reportHash,origin);
    assert(query.exec("SELECT * FROM saved_reports EXCEPT SELECT * FROM _la_access_artifacts"));assert(!query.next() && !query.lastError().isValid());query.finish();
    assert(query.exec("SELECT COUNT(*) FROM _la_access_artifacts WHERE kind='report_metadata' AND status='metadata_only'"));assert(query.next() && query.value(0).toInt()==2);query.finish();
    insert("report","A","source_only","access-saveastext",text,QString(64,'c'));
    assert(run({report("A"),a},origin)==QDialog::Rejected);assert(count(db)==5);

    // Real Access can return a metadata-only receipt containing ten failed
    // GroupLevel reads. A later exact-source successful receipt must be able
    // to repair that slot without changing the saved report or its origin.
    const auto successfulLevels=levels;
    for(int i=0;i<10;++i) levels[i]=QJsonObject{{"index",i},{"status","unavailable"},{"hresult",-2147024809}};
    (void)packet("D",reportHash,origin);
    QFile oldReceipt(QDir(directory).filePath("D.json"));assert(oldReceipt.open(QIODevice::ReadOnly));
    const auto priorBytes=oldReceipt.readAll();oldReceipt.close();
    insert("report","D","source_only","access-saveastext",text,origin);
    insert("report_metadata","D","metadata_only","access-report-design-metadata",priorBytes,origin);
    assert(count(db)==7);
    auto checkD=[&](const QByteArray& expected) {
        assert(query.exec("SELECT source_bytes FROM _la_access_artifacts WHERE name='D' AND kind='report_metadata'"));
        assert(query.next() && query.value(0).toByteArray()==expected && !query.next());query.finish();
        assert(query.exec("SELECT source_bytes FROM _la_access_artifacts WHERE name='D' AND kind='report'"));
        assert(query.next() && query.value(0).toByteArray()==text && !query.next());query.finish();
    };
    checkD(priorBytes);
    auto unresolved=linaccess::parseAccessFormLayout(QString::fromUtf8(text));
    assert(!linaccess::recoverReportGroupMetadata(unresolved,db,"D",text));
    levels=successfulLevels;
    auto retry=packet("D",reportHash,origin);
    QFile newReceipt(QDir(directory).filePath("D.json"));assert(newReceipt.open(QIODevice::ReadOnly));
    const auto nextBytes=newReceipt.readAll();newReceipt.close();
    assert(query.exec("CREATE TRIGGER reject_refined_group BEFORE UPDATE ON _la_access_artifacts WHEN NEW.name='D' BEGIN SELECT RAISE(ABORT,'test refinement rollback'); END"));
    assert(run({report("D"),retry},origin)==QDialog::Rejected);checkD(priorBytes);
    assert(query.exec("DROP TRIGGER reject_refined_group"));
    // Any other conflicting report in the same packet aborts the upgrade.
    changed.insert("sort_order",true);levels[0]=changed;
    const auto conflictB=packet("B",reportHash,origin);levels=successfulLevels;
    assert(run({report("D"),retry,report("B"),conflictB},origin)==QDialog::Rejected);checkD(priorBytes);
    assert(run({report("D"),retry},origin)==QDialog::Accepted);checkD(nextBytes);assert(count(db)==7);
    auto repaired=linaccess::parseAccessFormLayout(QString::fromUtf8(text));
    assert(linaccess::recoverReportGroupMetadata(repaired,db,"D",text) && repaired.reportGroups[0].groupOn==0);
    assert(run({report("D"),retry},origin)==QDialog::Accepted);checkD(nextBytes);
    // Diagnostics are not new evidence. A previously read slot cannot be
    // lost or contradicted, even when another previously failed slot reads.
    auto diagnostic=levels[0].toObject();diagnostic.insert("accessor","reflection");levels[0]=diagnostic;
    assert(run({report("D"),packet("D",reportHash,origin)},origin)==QDialog::Accepted);checkD(nextBytes);
    auto newLevel=levels[0].toObject();newLevel.insert("index",1);newLevel.insert("control_source","other");
    levels[1]=newLevel;levels[0]=QJsonObject{{"index",0},{"status","unavailable"}};
    assert(run({report("D"),packet("D",reportHash,origin)},origin)==QDialog::Rejected);checkD(nextBytes);
    levels=successfulLevels;
    db.close();
}

}

int main(int argc, char** argv) {
    QApplication application(argc, argv);
    QTemporaryDir temp;
    assert(temp.isValid());
    auto db = QSqlDatabase::addDatabase("QSQLITE", "bridge-test");
    db.setDatabaseName(temp.filePath("project.sqlite"));
    assert(db.open());
    assert(makeCatalog(db));

    const QString fixture = QStringLiteral(LINACCESS_FIXTURE_DIRECTORY);
    {
        BridgeImporter dialog(fixture, db);
        assert(importWithAutomaticMessageAnswers(dialog, 1500) == QDialog::Accepted);
        assert(count(db) == 2);
        QSqlQuery query(db);
        assert(query.exec("SELECT source_bytes, status FROM _la_access_artifacts WHERE kind='vba'"));
        assert(query.next() && !query.value(0).toByteArray().isEmpty());
        assert(query.value(1).toString() == "source_only");
        TestModuleHost host;
        const auto source = linaccess::decodeVbaSource(query.value(0).toByteArray());
        const auto result = linaccess::executeVbaProcedure(source.toUtf8().toStdString(),
                                                           "Form_Load", host);
        assert(result.status == linaccess::VbaExecutionStatus::Completed);
        assert(host.lastMessage == "Synthetic bridge fixture");
        const QByteArray legacy = QByteArray::fromHex("4d7367426f7820224be4736522");
        assert(linaccess::decodeVbaSource(legacy) == QString::fromUtf8("MsgBox \"Käse\""));
    }

    // Tampering with a fixture file must reject the entire import transaction.
    const auto modified = temp.filePath("tampered");
    assert(QDir().mkpath(modified + "/objects"));
    for (const auto& filename : {"manifest.json", "objects/000001_vba.bas", "objects/000002_query.sql"}) {
        assert(QFile::copy(QDir(fixture).filePath(filename), QDir(modified).filePath(filename)));
    }
    QFile changed(modified + "/objects/000002_query.sql");
    assert(changed.open(QIODevice::Append));
    assert(changed.write("TAMPERED") > 0);
    changed.close();
    {
        BridgeImporter dialog(modified, db);
        assert(importWithAutomaticMessageAnswers(dialog, 700) == QDialog::Rejected);
        assert(count(db) == 2);
    }
    testMacroSupplement(db, temp.path());
    QTemporaryDir reportTemp;assert(reportTemp.isValid());testReportSupplement(reportTemp.path());
    db.close();
    std::cout << "Bridge GUI integration tests passed\n";
}
