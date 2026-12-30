#include "bridge_importer.hpp"
#include "access_query.hpp"
#include "jet_macro_source.hpp"
#include "vba_analyzer.hpp"
#include "vba_source_codec.hpp"
#include "access_form_import.hpp"

#include <QDir>
#include <QCryptographicHash>
#include <QFile>
#include <QFileInfo>
#include <QHeaderView>
#include <QHBoxLayout>
#include <QJsonDocument>
#include <QJsonParseError>
#include <QLabel>
#include <QMap>
#include <QMessageBox>
#include <QPushButton>
#include <QRegularExpression>
#include <QSqlError>
#include <QSqlQuery>
#include <QTableWidget>
#include <QTextBrowser>
#include <QVBoxLayout>

#include <algorithm>
#include <optional>
#include <stdexcept>

#include <utility>
#include <vector>

namespace {
struct Record {
    QString kind, name, status, format, detail;
    QByteArray bytes;
    std::optional<qint64> placeholder;
    bool unchanged = false;
    bool skipped = false;
    std::optional<QByteArray> previousReportMetadata;
};

void requireSql(bool success, const QSqlQuery& query) {
    if (!success) throw std::runtime_error(query.lastError().text().toStdString());
}

// Work inside the write transaction. SQLite NOCASE alone would miss e.g. Ä/ä.
void checkMacroSupplement(QSqlDatabase project, const QString& sourceHash, std::vector<Record>& records) {
    QMap<QPair<QString, QString>, Record*> incoming;
    for (auto& record : records) {
        const auto key = qMakePair(record.kind, record.name.toCaseFolded());
        if (incoming.contains(key)) throw std::runtime_error("Doppelter Name im Makropaket.");
        incoming.insert(key, &record);
    }

    QSqlQuery catalog(project);
    catalog.setForwardOnly(true);
    requireSql(catalog.exec("SELECT type FROM main.sqlite_schema WHERE name='_la_objects' COLLATE NOCASE"), catalog);
    if (catalog.next()) {
        if (catalog.value(0).toString() != "table") throw std::runtime_error("Ungültiger Projektkatalog.");
        catalog.finish();
        requireSql(catalog.exec("SELECT name FROM main._la_objects WHERE kind='macro'"), catalog);
        while (catalog.next()) {
            if (incoming.contains({QStringLiteral("macro"), catalog.value(0).toString().toCaseFolded()}))
                throw std::runtime_error("Ein gleichnamiges natives Makro ist bereits vorhanden.");
        }
    }
    requireSql(!catalog.lastError().isValid(), catalog);
    catalog.finish();

    requireSql(catalog.exec(
        "SELECT id,kind,name,source_sha256,status,format,length(CAST(source_bytes AS BLOB)) "
        "FROM main._la_access_artifacts WHERE kind IN ('macro','query_metadata')"), catalog);
    QSqlQuery identical(project);
    requireSql(identical.prepare("SELECT 1 FROM main._la_access_artifacts WHERE id=? AND source_bytes=?"), identical);
    while (catalog.next()) {
        auto* record = incoming.value({catalog.value(1).toString(), catalog.value(2).toString().toCaseFolded()});
        if (!record) continue;
        const bool sameSource = catalog.value(3).toString().compare(sourceHash, Qt::CaseInsensitive) == 0;
        const auto status = catalog.value(4).toString();
        const auto format = catalog.value(5).toString();
        const auto id = catalog.value(0).toLongLong();
        const bool empty = catalog.value(6).toLongLong() == 0;
        // A catalog-only entry from another file is not proof of this source.
        if (!sameSource && (record->kind == "query_metadata" || empty)) continue;
        if (record->placeholder || record->unchanged)
            throw std::runtime_error("Mehrdeutige Einträge im Importkatalog.");
        if (empty && ((status == "metadata_only" && format == "mdbtools_catalog_v1") ||
                      (status == "failed" && format == record->format))) {
            record->placeholder = id;
            continue;
        }
        if (sameSource && format == record->format && status == record->status) {
            identical.bindValue(0, id);
            identical.bindValue(1, record->bytes);
            requireSql(identical.exec(), identical);
            record->unchanged = identical.next();
            identical.finish();
            if (record->unchanged) continue;
        }
        throw std::runtime_error(("Vorhandene Quelle wird nicht überschrieben: " + record->name).toStdString());
    }
    requireSql(!catalog.lastError().isValid(), catalog);
}

// Both receipts must identify the exact same original report. Only known
// successful properties are evidence; diagnostic fields are not evidence.
QJsonArray checkedReportLevels(const QByteArray& bytes,const QString& name,const QString& reportHash,const QString& sourceHash) {
    QJsonParseError error;const auto json=QJsonDocument::fromJson(bytes,&error);const auto payload=json.object();
    if(bytes.size()>65536 || error.error!=QJsonParseError::NoError || !json.isObject() || payload.value("format").toString()!="linaccess-access-report-groups-v1" ||
       payload.value("report_name").toString()!=name || payload.value("report_sha256").toString()!=reportHash ||
       payload.value("source_sha256").toString()!=sourceHash.toLower() || payload.value("view").toString()!="design" ||
       !payload.value("levels").isArray() || payload.value("levels").toArray().size()!=10)
        throw std::runtime_error("Berichtsmetadaten haben keinen passenden Herkunftsnachweis.");
    const auto levels=payload.value("levels").toArray();
    for(int i=0;i<levels.size();++i) {
        const auto level=levels[i].toObject();const auto mode=level.value("status").toString();
        if(!levels[i].isObject() || !level.value("index").isDouble() || level.value("index").toDouble()!=i || (mode!="read" && mode!="unavailable"))
            throw std::runtime_error("Ungültige Gruppenstufe im Berichtsmetadatenpaket.");
        if(mode=="read") {
            auto integer=[&](const QString& prop,int low,int high) {const auto v=level.value(prop);const auto n=v.toInt(low);return v.isDouble() && v.toDouble()==n && n>=low && n<=high;};
            if(!level.value("control_source").isString() || !level.value("sort_order").isBool() || !level.value("group_header").isBool() || !level.value("group_footer").isBool() ||
               !integer("group_on",0,9) || !integer("group_interval",1,2147483647) || !integer("keep_together",0,2))
                throw std::runtime_error("Ungültige Gruppenmerkmale im Berichtsmetadatenpaket.");
        }
    }
    return levels;
}

// A retry may add previously unavailable active levels, never remove or
// reinterpret an already read slot. Keep the newly read complete receipt,
// rather than synthesizing a mixture of two independent COM observations.
bool extendsReportEvidence(const QJsonArray& previous,const QJsonArray& incoming) {
    bool added=false;
    for(int i=0;i<previous.size();++i) {
        const auto old=previous[i].toObject(),next=incoming[i].toObject();
        const bool oldRead=old.value("status").toString()=="read",newRead=next.value("status").toString()=="read";
        if(oldRead) {
            if(!newRead) throw std::runtime_error("Bereits gelesene Gruppenstufe fehlt im neuen Nachweis.");
            for(const auto* field:{"control_source","sort_order","group_header","group_footer","group_on","group_interval","keep_together"})
                if(old.value(QLatin1String(field))!=next.value(QLatin1String(field)))
                    throw std::runtime_error("Bereits gelesene Gruppenstufe widerspricht dem neuen Nachweis.");
        } else if(newRead && !next.value("control_source").toString().trimmed().isEmpty()) added=true;
    }
    return added;
}

// A report-only packet is a supplement: its original text is evidence, not
// replacement content. Validate the entire packet inside the write transaction.
void checkReportSupplement(QSqlDatabase project, const QString& sourceHash, std::vector<Record>& records) {
    QMap<QString,Record*> sources,metadata;
    for(auto& record:records) {
        if(record.name.trimmed().isEmpty() || record.name.contains(QChar::Null))
            throw std::runtime_error("Ungültiger Berichtsname im Metadatenpaket.");
        auto* map=record.kind=="report" ? &sources : record.kind=="report_metadata" ? &metadata : nullptr;
        if(!map || map->contains(record.name.toCaseFolded()))
            throw std::runtime_error("Unerwartetes oder doppeltes Objekt im Berichtsmetadatenpaket.");
        map->insert(record.name.toCaseFolded(),&record);
    }
    if(sources.size()!=metadata.size() || sources.isEmpty()) throw std::runtime_error("Berichtsquelle und Metadaten müssen paarweise vorliegen.");
    int valid=0;
    for(auto source=sources.cbegin();source!=sources.cend();++source) {
        auto& report=*source.value();auto* receipt=metadata.value(source.key());
        if(!receipt || receipt->name!=report.name || report.format!="access-saveastext" || receipt->format!="access-report-design-metadata")
            throw std::runtime_error("Berichtsmetadaten passen nicht zur mitgelieferten Quelle.");
        if(receipt->status=="failed" && receipt->bytes.isEmpty() &&
           ((report.status=="failed" && report.bytes.isEmpty()) || (report.status=="source_only" && !report.bytes.isEmpty()))) {
            report.skipped=receipt->skipped=true;continue;
        }
        if(report.status!="source_only" || report.bytes.isEmpty() || receipt->status!="metadata_only" || receipt->bytes.isEmpty() || receipt->bytes.size()>65536)
            throw std::runtime_error("Unvollständige Berichtsmetadaten.");
        if(linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(report.bytes)).kind!=linaccess::AccessDocumentKind::Report)
            throw std::runtime_error("Berichtsquelle hat einen falschen Dokumenttyp.");
        const auto reportHash=QString::fromLatin1(QCryptographicHash::hash(report.bytes,QCryptographicHash::Sha256).toHex());
        const auto levels=checkedReportLevels(receipt->bytes,report.name,reportHash,sourceHash);
        bool anyRead=false;
        for(const auto& item:levels) {
            const auto level=item.toObject();
            anyRead |= level.value("status").toString()=="read" && !level.value("control_source").toString().trimmed().isEmpty();
        }
        // A report with no successfully inspected active group has nothing
        // to supplement. Do not create an immutable empty metadata slot.
        if(!anyRead) {report.skipped=receipt->skipped=true;continue;}
        QSqlQuery query(project);
        requireSql(query.prepare("SELECT source_sha256,status,format FROM main._la_access_artifacts WHERE kind='report' AND name=? AND source_bytes=? LIMIT 2"),query);
        query.addBindValue(report.name);query.addBindValue(report.bytes);requireSql(query.exec(),query);
        if(!query.next() || query.value(0).toString().compare(sourceHash,Qt::CaseInsensitive)!=0 ||
           query.value(1).toString()!="source_only" || query.value(2).toString()!=report.format || query.next())
            throw std::runtime_error("Originalbericht fehlt, weicht ab oder ist mehrdeutig. Kein vorhandener Bericht wird ersetzt.");
        requireSql(!query.lastError().isValid(),query);query.finish();
        report.unchanged=true;
        requireSql(query.prepare("SELECT id,status,format,source_bytes FROM main._la_access_artifacts WHERE kind='report_metadata' AND name=? AND source_sha256=? COLLATE NOCASE LIMIT 2"),query);
        query.addBindValue(report.name);query.addBindValue(sourceHash);requireSql(query.exec(),query);
        if(query.next()) {
            const auto id=query.value(0).toLongLong();
            const auto status=query.value(1).toString(),format=query.value(2).toString();
            const auto bytes=query.value(3).toByteArray();
            if(query.next() || format!=receipt->format) throw std::runtime_error("Mehrdeutige vorhandene Berichtsmetadaten.");
            if(status==receipt->status && bytes==receipt->bytes) receipt->unchanged=true;
            else if(status=="failed" && bytes.isEmpty()) receipt->placeholder=id;
            else if(status=="metadata_only" && receipt->status==status && !bytes.isEmpty()) {
                const auto previous=checkedReportLevels(bytes,report.name,reportHash,sourceHash);
                if(extendsReportEvidence(previous,levels)) {
                    receipt->placeholder=id;
                    receipt->previousReportMetadata=bytes;
                } else receipt->unchanged=true;
            } else throw std::runtime_error("Vorhandene Berichtsmetadaten werden nicht überschrieben.");
        }
        requireSql(!query.lastError().isValid(),query);query.finish();++valid;
    }
    if(!valid) throw std::runtime_error("Keine erfolgreichen Berichtsmetadaten im Paket.");
}

}

BridgeImporter::BridgeImporter(QString directory, QSqlDatabase project, QWidget* parent)
    : QDialog(parent), directory_(std::move(directory)), project_(std::move(project)) {
    setWindowTitle("Access Bridge — Objektquellen prüfen und übernehmen");
    resize(1050, 760);
    auto* outer = new QVBoxLayout(this);
    status_ = new QLabel("Bridge-Paket wird geprüft…", this);
    outer->addWidget(status_);
    outer->addWidget(new QLabel(
        "Formulare, Berichte und VBA bleiben als Originalartefakte erhalten. "
        "Beim Import wird kein VBA ausgeführt; später ist nur die explizit "
        "eingeschränkte VBA-Teillaufzeit verfügbar.", this));
    catalog_ = new QTableWidget(this);
    catalog_->setColumnCount(4);
    catalog_->setHorizontalHeaderLabels({"Typ", "Name", "Status", "Fehler / Details"});
    catalog_->horizontalHeader()->setSectionResizeMode(QHeaderView::ResizeToContents);
    catalog_->horizontalHeader()->setStretchLastSection(true);
    catalog_->setSelectionBehavior(QAbstractItemView::SelectRows);
    catalog_->setEditTriggers(QAbstractItemView::NoEditTriggers);
    outer->addWidget(catalog_, 2);
    preview_ = new QTextBrowser(this);
    outer->addWidget(preview_, 1);
    auto* buttons = new QHBoxLayout();
    auto* importButton = new QPushButton("Alle Artefakte ins SQLite-Projekt übernehmen", this);
    auto* closeButton = new QPushButton("Schließen", this);
    buttons->addWidget(importButton);
    buttons->addWidget(closeButton);
    outer->addLayout(buttons);
    connect(catalog_, &QTableWidget::itemSelectionChanged, this, &BridgeImporter::previewSelected);
    connect(closeButton, &QPushButton::clicked, this, &QDialog::accept);
    connect(importButton, &QPushButton::clicked, this, &BridgeImporter::importAll);
    importButton->setEnabled(load() && project_.isOpen());
}

bool BridgeImporter::loadManifest() {
    QFile file(QDir(directory_).filePath("manifest.json"));
    if (!file.open(QIODevice::ReadOnly)) {
        status_->setText("manifest.json fehlt oder ist nicht lesbar.");
        return false;
    }
    if (file.size() > 5 * 1024 * 1024) {
        status_->setText("Manifest überschreitet 5 MB.");
        return false;
    }
    QJsonParseError problem;
    const auto doc = QJsonDocument::fromJson(file.readAll(), &problem);
    if (problem.error != QJsonParseError::NoError || !doc.isObject()) {
        status_->setText("Ungültiges JSON-Manifest: " + problem.errorString());
        return false;
    }
    manifest_ = doc.object();
    if (manifest_.value("format").toString() != "linaccess-bridge-v1" ||
        !manifest_.value("objects").isArray()) {
        status_->setText("Nicht unterstützte Bridge-Version oder Objektliste fehlt.");
        return false;
    }
    return true;
}

bool BridgeImporter::loadJetMacros() {
    setWindowTitle("Jet 4 — Makroquellen aus MDB prüfen");
    try {
        const auto digest = linaccess::jetMacroDetail::digest(directory_);
        reconstructedMacros_ = linaccess::jetMacroSources(directory_, digest);
        if (reconstructedMacros_.isEmpty()) {
            status_->setText("Keine unterstützten benannten Jet-4-Makros in dieser Datei.");
            return false;
        }
        QJsonArray rows;
        for (auto it = reconstructedMacros_.cbegin(); it != reconstructedMacros_.cend(); ++it) {
            const auto sha = QCryptographicHash::hash(it.value(), QCryptographicHash::Sha256).toHex();
            rows.append(QJsonObject{{"kind", "macro"}, {"name", it.key()}, {"status", "source_only"},
                {"format", "access-saveastext"}, {"sha256", QString::fromLatin1(sha)},
                {"detail", "Aus der Jet-4-Aktionstabelle rekonstruiert. Ausführbarkeit separat prüfen."}});
        }
        manifest_ = QJsonObject{{"scope", "macros_only"}, {"objects", rows},
            {"source", QJsonObject{{"filename", QFileInfo(directory_).fileName()},
                                  {"sha256", QString::fromLatin1(digest)}}}};
        return true;
    } catch (const std::exception& error) {
        status_->setText("Makroquellen nicht übernommen. " + QString::fromUtf8(error.what()));
        return false;
    }
}

bool BridgeImporter::load() {
    if (QFileInfo(directory_).isFile()) {
        if (!loadJetMacros()) return false;
    } else if (!loadManifest()) return false;
    objects_ = manifest_.value("objects").toArray();
    if (objects_.size() > 10000) {
        status_->setText("Mehr als 10.000 Objekte werden in diesem Prototyp nicht angenommen.");
        return false;
    }
    const auto sha = manifest_.value("source").toObject().value("sha256").toString();
    const QRegularExpression shaPattern("^[a-fA-F0-9]{64}$");
    if (!shaPattern.match(sha).hasMatch()) {
        status_->setText("Quellfingerabdruck fehlt oder ist ungültig.");
        return false;
    }
    catalog_->setRowCount(objects_.size());
    for (int i = 0; i < objects_.size(); ++i) {
        if (!objects_.at(i).isObject()) {
            status_->setText("Ungültiger Objektdatensatz.");
            return false;
        }
        const auto object = objects_.at(i).toObject();
        const auto strings = QStringList{
            object.value("kind").toString(), object.value("name").toString(),
            object.value("status").toString(), object.value("detail").toString()};
        for (int col = 0; col < strings.size(); ++col)
            catalog_->setItem(i, col, new QTableWidgetItem(strings[col]));
    }
    status_->setText("Quelle: " + manifest_.value("source").toObject().value("filename").toString()
                     + " — " + QString::number(objects_.size()) + " Objekteinträge. "
                     "Nur Text-/Binärquellen, keine Ausführung.");
    if (objects_.size()) catalog_->selectRow(0);
    return true;
}

QString BridgeImporter::artifactPath(const QJsonObject& object) const {
    const QString relative = object.value("file").toString();
    if (relative.isEmpty()) return {};
    if (QDir::isAbsolutePath(relative)) throw std::runtime_error("Absolute artifact path rejected");
    const QString root = QFileInfo(directory_).canonicalFilePath();
    const QString candidate = QFileInfo(QDir(directory_).filePath(relative)).canonicalFilePath();
    if (root.isEmpty() || candidate.isEmpty() ||
        !candidate.startsWith(root + QDir::separator()) ||
        !QFileInfo(candidate).isFile()) {
        throw std::runtime_error("Artifact path is outside bridge package or does not exist");
    }
    if (QFileInfo(candidate).size() > 16 * 1024 * 1024)
        throw std::runtime_error("Artifact exceeds 16-MB limit");
    return candidate;
}

void BridgeImporter::previewSelected() {
    const int row = catalog_->currentRow();
    if (row < 0 || row >= objects_.size()) return;
    const auto object = objects_.at(row).toObject();
    try {
        if (!reconstructedMacros_.isEmpty()) {
            preview_->setPlainText(linaccess::decodeVbaSource(reconstructedMacros_.value(object.value("name").toString())));
            return;
        }
        const auto path = artifactPath(object);
        if (path.isEmpty()) {
            preview_->setPlainText("Keine Quelldatei. " + object.value("detail").toString());
            return;
        }
        QFile file(path);
        if (!file.open(QIODevice::ReadOnly)) throw std::runtime_error("Cannot read artifact");
        const auto bytes = file.read(128 * 1024);
        preview_->setPlainText(linaccess::decodeVbaSource(bytes)
            + (file.atEnd() ? "" : "\n\n[Vorschau nach 128 KB abgeschnitten]"));
    } catch (const std::exception& exc) {
        preview_->setPlainText("Vorschaufehler: " + QString::fromUtf8(exc.what()));
    }
}

void BridgeImporter::importAll() {
    if (!project_.isOpen()) return;
    const auto source = manifest_.value("source").toObject();
    const auto sourceHash = source.value("sha256").toString();
    const auto sourceName = source.value("filename").toString();
    std::vector<Record> ready;
    qint64 total = 0;
    bool macroSupplement = false;
    const bool reportSupplement = manifest_.value("scope").toString()=="report_metadata_only";
    bool hasQueries = false;
    try {
        for (const auto& value : objects_) {
            const auto item = value.toObject();
            Record record{item.value("kind").toString(), item.value("name").toString(),
                          item.value("status").toString(), item.value("format").toString(),
                          item.value("detail").toString(), {}, std::nullopt};
            if (record.kind.isEmpty() || record.kind.size() > 64 || record.name.size() > 1024 ||
                record.status.isEmpty() || record.format.size() > 64)
                throw std::runtime_error("Invalid artifact metadata");
            const auto path = artifactPath(item); // canonical path + size checks
            if (!reconstructedMacros_.isEmpty()) {
                record.bytes = reconstructedMacros_.value(record.name);
            } else if (!path.isEmpty()) {
                QFile file(path);
                if (!file.open(QIODevice::ReadOnly)) throw std::runtime_error("Cannot open artifact");
                record.bytes = file.readAll();
            }
            if (!path.isEmpty() || !reconstructedMacros_.isEmpty()) {
                const auto actualHash = QString::fromLatin1(
                    QCryptographicHash::hash(record.bytes, QCryptographicHash::Sha256).toHex());
                const auto expectedHash = item.value("sha256").toString().toLower();
                if (expectedHash.size() != 64 || expectedHash != actualHash)
                    throw std::runtime_error("Artifact SHA-256 mismatch or missing digest");
                total += record.bytes.size();
                if (total > 100 * 1024 * 1024)
                    throw std::runtime_error("Bridge package exceeds 100-MB import limit");
            } else if (record.status == "source_only") {
                throw std::runtime_error("Source-only artifact has no source file");
            }
            hasQueries |= record.kind == "query";
            ready.push_back(std::move(record));
        }

        // Older -MacrosOnly exporters have no scope field. The optional DAO
        // metadata is a sidecar, never a replacement for existing query SQL.
        macroSupplement = !reportSupplement && (manifest_.value("scope").toString() == "macros_only" ||
            (std::any_of(ready.begin(), ready.end(), [](const Record& r) { return r.kind == "macro"; }) &&
             std::all_of(ready.begin(), ready.end(), [](const Record& r) {
                 return r.kind == "macro" || r.kind == "query_metadata";
             })));
        if (macroSupplement) {
            bool hasMacros = false;
            for (const auto& record : ready) {
                if (record.kind == "query_metadata" && record.format == "access-dao-field-metadata" &&
                    ((record.status == "metadata_only" && !record.bytes.isEmpty()) ||
                     (record.status == "failed" && record.bytes.isEmpty()))) continue;
                if (record.kind != "macro" || record.name.trimmed().isEmpty() || record.name.contains(QChar::Null) ||
                    record.status != "source_only" || record.format != "access-saveastext" ||
                    linaccess::decodeVbaSource(record.bytes).trimmed().isEmpty())
                    throw std::runtime_error("Unerwartetes Objekt oder unvollständige Makroquelle im Makropaket.");
                hasMacros = true;
            }
            if (!hasMacros) throw std::runtime_error("Das Makropaket enthält keine Makroquellen.");
            QSqlQuery origin(project_);
            requireSql(origin.prepare("SELECT 1 FROM main._la_access_artifacts "
                                      "WHERE source_sha256<>? COLLATE NOCASE LIMIT 1"), origin);
            origin.addBindValue(sourceHash);
            requireSql(origin.exec(), origin);
            const bool mismatch = origin.next();
            requireSql(!origin.lastError().isValid(), origin);
            origin.finish();
            if (mismatch && QMessageBox::warning(this, "Abweichende Access-Quelle",
                    "Das Projekt enthält Objekte mit einem anderen SHA-256-Fingerabdruck. "
                    "Die Makros können zu einer anderen Datenbankversion gehören. "
                    "Makropaket trotzdem ergänzen?\nSHA-256: " + sourceHash,
                    QMessageBox::Yes | QMessageBox::No, QMessageBox::No) != QMessageBox::Yes) return;
        }
    } catch (const std::exception& exc) {
        QMessageBox::critical(this, "Ungültiges Bridge-Paket", QString::fromUtf8(exc.what()));
        return;
    }

    if (QMessageBox::question(this, "Bridge-Import",
            reportSupplement
                ? "Berichtsmetadaten ausschließlich zu identischen vorhandenen Originalberichten ergänzen?"
                : macroSupplement
                ? "Makroquellen und mitgelieferte Abfragemetadaten ergänzen? Bestehende Formulare und Abfragen bleiben unverändert."
                : "Originaldefinitionen und Quellartefakte ohne Ausführung ins SQLite-Projekt kopieren?",
            QMessageBox::Yes | QMessageBox::No, QMessageBox::No) != QMessageBox::Yes) return;
    if (!project_.transaction()) {
        QMessageBox::critical(this, "Transaktion", project_.lastError().text());
        return;
    }
    int unchanged = 0, skipped = 0;
    try {
        if (macroSupplement) checkMacroSupplement(project_, sourceHash, ready);
        if (reportSupplement) checkReportSupplement(project_, sourceHash, ready);
        QSqlQuery insert(project_), upgrade(project_), refineReport(project_);
        requireSql(insert.prepare(
            "INSERT INTO main._la_access_artifacts "
            "(source_sha256, source_filename, kind, name, status, format, detail, source_bytes) "
            "VALUES (?,?,?,?,?,?,?,?)"), insert);
        if (macroSupplement || reportSupplement) requireSql(upgrade.prepare(
            "UPDATE main._la_access_artifacts SET source_sha256=?,source_filename=?,kind=?,name=?,"
            "status=?,format=?,detail=?,source_bytes=? WHERE id=? AND kind IN ('macro','query_metadata','report_metadata') "
            "AND coalesce(length(source_bytes),0)=0"), upgrade);
        if(reportSupplement) requireSql(refineReport.prepare(
            "UPDATE main._la_access_artifacts SET detail=?,source_bytes=? WHERE id=? AND kind='report_metadata' "
            "AND status='metadata_only' AND source_bytes=?"),refineReport);
        for (const auto& record : ready) {
            if (record.skipped) {
                ++skipped;
                continue;
            }
            if (record.unchanged) {
                ++unchanged;
                continue;
            }
            if(record.previousReportMetadata) {
                refineReport.bindValue(0,record.detail);
                refineReport.bindValue(1,record.bytes);
                refineReport.bindValue(2,*record.placeholder);
                refineReport.bindValue(3,*record.previousReportMetadata);
                requireSql(refineReport.exec(),refineReport);
                if(refineReport.numRowsAffected()!=1) throw std::runtime_error("Importkatalog wurde zwischenzeitlich geändert.");
                continue;
            }
            auto& query = record.placeholder ? upgrade : insert;
            query.bindValue(0, sourceHash);
            query.bindValue(1, sourceName);
            query.bindValue(2, record.kind);
            query.bindValue(3, record.name);
            query.bindValue(4, record.status);
            query.bindValue(5, record.format);
            query.bindValue(6, record.detail);
            query.bindValue(7, record.bytes);
            if (record.placeholder) query.bindValue(8, *record.placeholder);
            requireSql(query.exec(), query);
            if (query.numRowsAffected() != 1) throw std::runtime_error("Importkatalog wurde zwischenzeitlich geändert.");
        }
        if (!project_.commit()) throw std::runtime_error(project_.lastError().text().toStdString());
    } catch (const std::exception& exc) {
        project_.rollback();
        QMessageBox::critical(this, "Bridge-Import abgebrochen", QString::fromUtf8(exc.what()));
        return;
    }
    bool queryViewsReady = true;
    if (hasQueries) {
        try {
            queryViewsReady = linaccess::installAccessQueryViews(project_) >= 0;
        } catch (const std::exception&) {
            queryViewsReady = false;
        }
    }
    int detectedProcedures = 0;
    int vbaFiles = 0;
    QMap<QString, int> dependencies;
    for (const auto& record : ready) {
        if (record.kind != "vba" || record.status != "source_only") continue;
        ++vbaFiles;
        const auto source = linaccess::decodeVbaSource(record.bytes).toUtf8().toStdString();
        const auto report = linaccess::analyzeVba(source);
        detectedProcedures += static_cast<int>(report.procedures.size());
        for (const auto& item : report.compatibilityFlags)
            dependencies[QString::fromStdString(item)]++;
    }
    QString summary = QString::number(ready.size() - unchanged - skipped) + " geprüfte Quellobjekte gespeichert. "
        "Beim Import wurde kein Code ausgeführt.";
    if (skipped) summary += "\nNicht verfügbar, nicht übernommen: " + QString::number(skipped);
    if (unchanged) summary += "\nBereits identisch vorhanden: " + QString::number(unchanged);
    if (!queryViewsReady) summary += "\nAbfrageansichten konnten nicht aktualisiert werden. Projekt erneut öffnen.";
    if (vbaFiles) {
        summary += "\n\nStatische VBA-Analyse: " + QString::number(vbaFiles)
            + " Module, " + QString::number(detectedProcedures) + " Prozeduren erkannt.";
        if (!dependencies.empty()) {
            summary += "\nAccess-/Windows-Abhängigkeiten (Anzahl Module):";
            for (auto it = dependencies.cbegin(); it != dependencies.cend(); ++it)
                summary += "\n• " + it.key() + ": " + QString::number(it.value());
        }
        summary += "\n\nDas sind Warnhinweise, keine Ausführungsgarantien. "
                   "Insbesondere DAO, Access-Formobjekte und fremde COM-Objekte "
                   "sind noch nicht mit der Linux-VBA-Teillaufzeit kompatibel.";
    }
    QMessageBox::information(this, "Bridge-Import abgeschlossen", summary);
    accept();
}
