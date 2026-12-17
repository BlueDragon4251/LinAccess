#include "bridge_importer.hpp"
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
    db.close();
    std::cout << "Bridge GUI integration tests passed\n";
}
