#include "access_inspector.hpp"
#include "ace_attachment_viewer.hpp"

#include "csv.hpp"
#include "access_table_import.hpp"
#include "access_floating_metadata.hpp"

#include <QApplication>
#include <QCryptographicHash>
#include <QFile>
#include <QFileDialog>
#include <QFileInfo>
#include <QHBoxLayout>
#include <QLabel>
#include <QListWidget>
#include <QMessageBox>
#include <QProcess>
#include <QProgressDialog>
#include <QPushButton>
#include <QPlainTextEdit>
#include <QSqlError>
#include <QSqlQuery>
#include <QStandardPaths>
#include <QTabWidget>
#include <QTableWidget>
#include <QHeaderView>
#include <QPointer>
#include <QTextBrowser>
#include <QVBoxLayout>

#include <algorithm>
#include <stdexcept>

namespace {
QString toQString(const std::string& value) {
    return QString::fromUtf8(value.data(), static_cast<qsizetype>(value.size()));
}
}

AccessInspector::AccessInspector(QString sourceFile, QSqlDatabase projectDb, QWidget* parent)
    : QDialog(parent), sourceFile_(std::move(sourceFile)), projectDb_(std::move(projectDb)) {
    setWindowTitle("Access-Datei untersuchen — read-only Quelle");
    resize(1000, 700);
    auto* outer = new QVBoxLayout(this);
    outer->addWidget(new QLabel("Quelle (wird niemals verändert): " + sourceFile_));
    outer->addWidget(new QLabel(
        "MDBTools liest Tabellen, SQL-Abfragen und den Jet-Objektkatalog. "
        "Formular-/Berichtlayout und eingebettetes VBA können noch nicht extrahiert werden."));
    auto* tabs = new QTabWidget(this);
    outer->addWidget(tabs, 1);
    auto* tableTab = new QWidget(tabs);
    auto* tableLayout = new QVBoxLayout(tableTab);
    auto* row = new QHBoxLayout();
    tables_ = new QListWidget(tableTab);
    tables_->setMinimumWidth(245);
    row->addWidget(tables_);
    preview_ = new QTableWidget(tableTab);
    preview_->setEditTriggers(QAbstractItemView::NoEditTriggers);
    preview_->setSelectionMode(QAbstractItemView::SingleSelection);
    row->addWidget(preview_, 1);
    tableLayout->addLayout(row, 1);
    auto* buttons = new QHBoxLayout();
    auto* previewButton = new QPushButton("Tabelle ansehen", tableTab);
    extractPackageButton_ = new QPushButton("OLE-Paket speichern …", tableTab);
    extractPackageButton_->setEnabled(false);
    extractPackageButton_->setToolTip("Wählen Sie eine Binärzelle mit einem eingebetteten OLE-Paket aus.");
    aceAttachmentsButton_ = new QPushButton("ACE-Anhänge ansehen …",tableTab);
    aceAttachmentsButton_->setObjectName("ace-attachment-inspect");
    aceAttachmentsButton_->setEnabled(false);
    aceRowAttachmentsButton_=new QPushButton("Anhänge zum Datensatz …",tableTab);
    aceRowAttachmentsButton_->setObjectName("ace-row-attachments");
    aceRowAttachmentsButton_->setEnabled(false);
    importButton_ = new QPushButton("Typisierte Kopie ins Projekt importieren", tableTab);
    auto* importAllButton = new QPushButton("Alle Tabellen in Projektkopie übernehmen", tableTab);
    importButton_->setEnabled(false);
    importAllButton->setEnabled(projectDb_.isOpen());
    buttons->addWidget(previewButton);
    buttons->addWidget(importButton_);
    buttons->addWidget(importAllButton);
    tableLayout->addLayout(buttons);
    auto* extraction=new QHBoxLayout;extraction->addWidget(extractPackageButton_);extraction->addWidget(aceAttachmentsButton_);extraction->addWidget(aceRowAttachmentsButton_);extraction->addStretch();tableLayout->addLayout(extraction);
    tabs->addTab(tableTab, "Tabellen / Daten");

    auto* catalogTab = new QWidget(tabs);
    auto* catalogLayout = new QVBoxLayout(catalogTab);
    auto* objectRow = new QHBoxLayout();
    objects_ = new QListWidget(catalogTab);
    objects_->setMinimumWidth(330);
    objectRow->addWidget(objects_);
    objectPreview_ = new QPlainTextEdit(catalogTab);
    objectPreview_->setReadOnly(true);
    objectRow->addWidget(objectPreview_, 1);
    catalogLayout->addLayout(objectRow, 1);
    catalogImportButton_ = new QPushButton("Objekt-Metadaten ins Projekt übernehmen", catalogTab);
    catalogImportButton_->setEnabled(projectDb_.isOpen());
    catalogLayout->addWidget(catalogImportButton_);
    tabs->addTab(catalogTab, "Abfragen / Formulare / Berichte");

    status_ = new QTextBrowser(this);
    status_->setMaximumHeight(150);
    status_->setHtml(
        "<b>Kompatibilität:</b> Datentypen und NULLs werden beim Tabellenimport nach Möglichkeit erhalten. "
        "Primärschlüssel, exportierte Indizes, literale Tabellen-Standardwerte und bestätigte Textlängen werden übernommen; der Gesamtimport erhält auch Beziehungen. Rohbinärbytes können begrenzt kopiert werden. Aus unterstützten eingebetteten OLE-Paketen und ACE2010-Anhängen lassen sich Dateien speichern. Vollständige Standardausdrücke, OLE-Anzeige und Originalformat-Schreiben fehlen. "
        "Der Katalog zeigt Objektnamen und SQL, <b>nicht</b> VBA-Code oder GUI-Layouts. "
        "Importierte Katalogeinträge sind <b>metadata_only</b> und nicht ausführbar. "
        "Die Access-Originaldatei bleibt unverändert.");
    outer->addWidget(status_);
    connect(previewButton, &QPushButton::clicked, this, &AccessInspector::previewTable);
    connect(tables_, &QListWidget::itemDoubleClicked, this, [this] { previewTable(); });
    connect(tables_, &QListWidget::currentItemChanged, this, &AccessInspector::clearTablePreview);
    connect(preview_, &QTableWidget::currentItemChanged, this, &AccessInspector::updatePackageSelection);
    connect(preview_, &QTableWidget::itemSelectionChanged, this, &AccessInspector::updatePackageSelection);
    connect(extractPackageButton_, &QPushButton::clicked, this, &AccessInspector::extractPackage);
    connect(aceAttachmentsButton_,&QPushButton::clicked,this,&AccessInspector::showAceAttachments);
    connect(aceRowAttachmentsButton_,&QPushButton::clicked,this,&AccessInspector::showAceRowAttachments);
    connect(tables_,&QListWidget::currentItemChanged,this,[this] {
        aceAttachmentsButton_->setEnabled(tables_->currentItem() && QFileInfo(sourceFile_).suffix().compare("accdb",Qt::CaseInsensitive)==0);
    });
    connect(importButton_, &QPushButton::clicked, this, &AccessInspector::importTable);
    connect(importAllButton, &QPushButton::clicked, this, &AccessInspector::importAllTables);
    connect(objects_, &QListWidget::currentRowChanged, this, [this] { previewObject(); });
    connect(catalogImportButton_, &QPushButton::clicked, this, &AccessInspector::importCatalog);
    loadTables();
    loadCatalog();
}

QByteArray AccessInspector::runMdbTool(const QString& name, const QStringList& arguments) {
    const auto tool = QStandardPaths::findExecutable(name);
    if (tool.isEmpty())
        throw std::runtime_error((name + " fehlt. Unter Debian/Ubuntu: sudo apt install mdbtools").toStdString());
    QProcess proc;
    proc.setProgram(tool);
    proc.setArguments(arguments); // No shell: table names and paths are never interpreted as commands.
    proc.start();
    if (!proc.waitForStarted(5000))
        throw std::runtime_error("MDBTools-Prozess konnte nicht gestartet werden");
    if (!proc.waitForFinished(30000)) {
        proc.kill();
        proc.waitForFinished(2000);
        throw std::runtime_error("MDBTools-Zeitlimit (30 Sekunden) überschritten");
    }
    if (proc.exitStatus() != QProcess::NormalExit || proc.exitCode() != 0)
        throw std::runtime_error("MDBTools-Fehler: " + proc.readAllStandardError().toStdString());
    auto output = proc.readAllStandardOutput();
    if (output.size() > 20 * 1024 * 1024)
        throw std::runtime_error("Export überschreitet das 20-MB-Prototyp-Limit");
    return output;
}

void AccessInspector::loadTables() {
    try {
        const auto output = runMdbTool("mdb-tables", {"-1", sourceFile_});
        for (auto table : QString::fromUtf8(output).split('\n', Qt::SkipEmptyParts)) {
            table = table.trimmed();
            if (!table.isEmpty() && !table.startsWith("MSys", Qt::CaseInsensitive))
                tables_->addItem(table);
        }
        if (tables_->count() == 0)
            status_->append("Keine lesbaren Benutzertabellen gefunden. ACCDB-Unterstützung variiert je nach MDBTools-Version.");
    } catch (const std::exception& exc) {
        status_->append("<b>Importpfad nicht verfügbar:</b> " + QString::fromUtf8(exc.what()).toHtmlEscaped());
    }
}

void AccessInspector::clearTablePreview() {
    acePreview_.reset();csvRows_.clear();selectedTable_.clear();jet4PreviewDigest_.clear();preview_->setRowCount(0);preview_->setColumnCount(0);
    importButton_->setText("Typisierte Kopie ins Projekt importieren");importButton_->setEnabled(false);updatePackageSelection();
}

void AccessInspector::previewTable() {
    if (!tables_->currentItem()) return;
    clearTablePreview();
    selectedTable_ = tables_->currentItem()->text();
    try {
        QVector<linaccess::AccessColumn> columns;
        try {
            linaccess::AccessCatalog catalog(sourceFile_);
            if(QFileInfo(sourceFile_).suffix().compare("mdb",Qt::CaseInsensitive)==0 && catalog.formatVersion()=="JET4")
                jet4PreviewDigest_=linaccess::accessSourceDigest(sourceFile_);
            columns=linaccess::parseMdbSchema(catalog.tableSchema(selectedTable_)).columns;
            if(columns.isEmpty()) throw std::runtime_error("Nicht unterstütztes Tabellenschema");
            const auto typedOutput=linaccess::AccessCatalog::exportTable(sourceFile_,selectedTable_,true);
            csvRows_=linaccess::parseCsvDetailed(std::string_view(typedOutput.constData(),typedOutput.size()));
            if(!jet4PreviewDigest_.isEmpty() && linaccess::accessSourceDigest(sourceFile_)!=jet4PreviewDigest_)
                throw std::runtime_error("MDB-Quelle wurde während der Vorschau verändert");
        } catch(const std::exception&) {
            // An attachment-bearing ACE table has a separate, read-only path.
            // Never make unknown complex types ordinary editable integers.
            if(QFileInfo(sourceFile_).suffix().compare("accdb",Qt::CaseInsensitive)!=0) throw;
            auto checked=linaccess::readAceAttachmentPreview(sourceFile_,selectedTable_);
            acePreview_=std::move(checked.evidence);columns=std::move(checked.columns);csvRows_=std::move(checked.rows);
        }
        if(csvRows_.empty() || csvRows_.front().empty() || columns.size()!=static_cast<int>(csvRows_.front().size()))
            throw std::runtime_error("Vorschau benötigt eindeutige Exportspalten");
        const auto& header=csvRows_.front();
        QStringList headers;
        for(int col=0;col<columns.size();++col) {
            if(toQString(header[col].value)!=columns[col].name) throw std::runtime_error("Exportspalten widersprechen dem Schema");
            headers<<columns[col].name;
        }
        for(const auto& row:csvRows_) if(row.size()!=header.size()) throw std::runtime_error("Exportzeile ist unvollständig");
        QMap<QString,QMap<int,int>> attachmentCounts;
        if(acePreview_) for(const auto& column:acePreview_->columns) {
            auto& counts=attachmentCounts[column.name];for(const auto& entry:column.attachments) ++counts[entry.parentKey];
        }
        preview_->setColumnCount(columns.size());preview_->setHorizontalHeaderLabels(headers);
        const auto shown=std::min<std::size_t>(200,csvRows_.size()-1);
        preview_->setRowCount(static_cast<int>(shown));
        for(std::size_t row=0;row<shown;++row) for(int col=0;col<columns.size();++col) {
            const auto& cell=csvRows_[row+1][col];
            const bool null=!cell.quoted && cell.value=="\x1e";
            const bool binary=!null && columns[col].sqliteType=="BLOB";
            QString text;
            if(columns[col].sourceType=="ACE_ATTACHMENT_KEY") {
                const auto key=toQString(cell.value).toInt();const auto count=attachmentCounts.value(columns[col].name).value(key);
                text=count==0 ? QString("Keine Anhänge") : QString("%1 Anhang/Anhänge").arg(count);
            } else if(columns[col].sourceType=="ACE_UNSUPPORTED_COMPLEX") text="Nicht unterstütztes Komplexfeld";
            else text=null ? QStringLiteral("<NULL>") : binary
                ? QString("<Binärdaten: %1 Bytes>").arg(linaccess::decodeMdbBinaryHex(cell.value).size()) : toQString(cell.value);
            auto* item=new QTableWidgetItem(text);item->setFlags(item->flags() & ~Qt::ItemIsEditable);
            if(binary) item->setData(Qt::UserRole,true);
            if(columns[col].sourceType=="ACE_ATTACHMENT_KEY") item->setToolTip("Zeigt die nachgewiesene Anzahl im ursprünglichen Anhangsfeld; zum Öffnen Datensatz auswählen.");
            preview_->setItem(static_cast<int>(row),col,item);
        }
        if(acePreview_) importButton_->setText("Schreibgeschützte ACE-Tabellenkopie importieren");
        importButton_->setEnabled(projectDb_.isOpen() && (!acePreview_ || acePreview_->unsupportedColumns.isEmpty()));
        status_->append("Vorschau: "+selectedTable_.toHtmlEscaped()+" — "+QString::number(csvRows_.size()-1)+" Datenzeilen im CSV-Export; bis zu 200 sichtbar.");
        if(acePreview_) status_->append("ACE2010: Anhangszahlen stammen aus dem verifizierten Original. "+
            (acePreview_->unsupportedColumns.isEmpty() ? QString("Schreibgeschützte Tabellenkopie mit Anhangsarchiv möglich.") : QString("Andere Komplexfelder sind nicht ausgewertet; die vollständige Tabellenkopie ist deaktiviert.")));
    } catch (const std::exception& exc) {
        clearTablePreview();
        QMessageBox::critical(this, "Access-Export fehlgeschlagen", QString::fromUtf8(exc.what()));
    }
}

void AccessInspector::updatePackageSelection() {
    selectedPackage_.reset();
    const auto* item = preview_->currentItem();
    const auto* table = tables_->currentItem();
    if (item && item->isSelected() && item->data(Qt::UserRole).toBool()
        && table && table->text() == selectedTable_) {
        const auto row = static_cast<std::size_t>(item->row()) + 1;
        const auto column = static_cast<std::size_t>(item->column());
        if (row < csvRows_.size() && column < csvRows_[row].size()) {
            selectedPackage_ = linaccess::extractAccessOlePackage(
                linaccess::decodeMdbBinaryHex(csvRows_[row][column].value));
        }
    }
    extractPackageButton_->setEnabled(selectedPackage_.has_value());
    aceRowAttachmentsButton_->setEnabled(acePreview_.has_value() && item && item->isSelected() &&
        table && table->text()==selectedTable_ && item->row()>=0 && static_cast<std::size_t>(item->row()+1)<csvRows_.size());
}

void AccessInspector::extractPackage() {
    if (!selectedPackage_) return;
    const auto payload = selectedPackage_->payload;
    const auto destination = QFileDialog::getSaveFileName(
        this, "OLE-Paket als neue Datei speichern", {}, "Alle Dateien (*)", nullptr,
        QFileDialog::DontConfirmOverwrite);
    if (destination.isEmpty()) return;

    QFile file(destination);
    if (!file.open(QIODevice::WriteOnly | QIODevice::NewOnly)) {
        QMessageBox::warning(this, "OLE-Paket konnte nicht gespeichert werden", file.errorString());
        return;
    }
    if (file.write(payload) != payload.size() || !file.flush()) {
        auto error = file.errorString();
        if (!file.remove())
            error += "\nDie unvollständige Datei konnte nicht entfernt werden.";
        QMessageBox::warning(this, "OLE-Paket konnte nicht gespeichert werden", error);
        return;
    }
    file.close();
    status_->append("OLE-Paket gespeichert: " + destination.toHtmlEscaped());
}

void AccessInspector::showAceAttachments() {
    if(!tables_->currentItem()) return;
    try {
        const auto name=tables_->currentItem()->text();const auto evidence=linaccess::AccessCatalog(sourceFile_).attachments(name);
        std::function<void()> archive;
        if(projectDb_.isOpen()) archive=[&] { (void)linaccess::storeAceAttachmentArchive(projectDb_,sourceFile_,name,evidence.sourceSha256); };
        linaccess::showAceAttachmentViewer(this,evidence,archive);
    } catch(const std::exception& error) {
        QMessageBox::warning(this,"ACE-Anhänge nicht verfügbar",QString::fromUtf8(error.what()));
    }
}

void AccessInspector::showAceRowAttachments() {
    const auto* item=preview_->currentItem();const auto* table=tables_->currentItem();
    if(!acePreview_ || !item || !item->isSelected() || !table || table->text()!=selectedTable_) return;
    const auto row=item->row()+1;
    if(row<=0 || static_cast<std::size_t>(row)>=csvRows_.size()) return;
    try {
        // A selected row is meaningful only in exactly the source snapshot
        // displayed. Re-read before opening, and refuse rather than retarget.
        const auto fresh=linaccess::AccessCatalog(sourceFile_).attachments(selectedTable_);
        if(fresh.sourceSha256!=acePreview_->sourceSha256 || fresh.sourceEvidence!=acePreview_->sourceEvidence)
            throw std::runtime_error("ACE-Quelle hat sich geändert. Bitte Tabelle erneut ansehen.");
        linaccess::showAceAttachmentViewer(this,fresh,{},row);
    } catch(const std::exception& error) {
        clearTablePreview();
        QMessageBox::warning(this,"ACE-Datensatz nicht verfügbar",QString::fromUtf8(error.what()));
    }
}

void AccessInspector::importTable() {
    if (!projectDb_.isOpen() || csvRows_.empty() || selectedTable_.isEmpty() ||
        !tables_->currentItem() || tables_->currentItem()->text()!=selectedTable_) return;
    if(acePreview_) {
        if(!acePreview_->unsupportedColumns.isEmpty()) return;
        if(QMessageBox::question(this,"Schreibgeschützte ACE-Tabellenkopie",
            "Datensätze und Anhangsarchiv werden gemeinsam übernommen. Die Kopie ist schreibgeschützt; das Original bleibt unverändert. Fortfahren?",
            QMessageBox::Yes|QMessageBox::No,QMessageBox::No)!=QMessageBox::Yes) return;
        try {
            (void)linaccess::importAceAttachmentTable(projectDb_,sourceFile_,selectedTable_,acePreview_->sourceSha256);
            importButton_->setEnabled(false);
            status_->append("Schreibgeschützte ACE-Tabellenkopie und Anhangsarchiv gespeichert.");
            QMessageBox::information(this,"Importiert","ACE-Tabellenkopie und Anhänge übernommen. Original unverändert.");
        } catch(const std::exception& error) {QMessageBox::warning(this,"ACE-Import zurückgerollt",QString::fromUtf8(error.what()));}
        return;
    }
    if (QMessageBox::warning(this, "Verlustbehafteter Import",
            "Die Tabelle wird als neue SQLite-Tabelle mit INTEGER/REAL/TEXT/BLOB und echten NULL-Werten importiert. "
            "Beziehungen, vollständige Access-Standardausdrücke, Formulare und VBA "
            "werden NICHT übernommen. "
            "Die Access-Quelldatei bleibt erhalten. Fortfahren?",
            QMessageBox::Yes | QMessageBox::No, QMessageBox::No) != QMessageBox::Yes) return;
    try {
        if(!jet4PreviewDigest_.isEmpty()) {
            (void)linaccess::importJet4Table(projectDb_,QFileInfo(sourceFile_).absoluteFilePath(),selectedTable_,selectedTable_,false,jet4PreviewDigest_);
        } else {
            // Preserve the established path for already implemented older/ACE
            // formats; the new TransferDatabase contract concerns Jet 4 only.
            linaccess::AccessCatalog catalog(sourceFile_);
            const auto columns = linaccess::parseMdbSchema(catalog.tableSchema(selectedTable_));
            linaccess::importAccessTable(projectDb_, sourceFile_, selectedTable_, columns, csvRows_,linaccess::AccessBinaryEncoding::MdbToolsHex,linaccess::AccessFloatingSource::NativeMdbBits);
        }
        importButton_->setEnabled(false);
        QMessageBox::information(this, "Importiert", "Tabelle mit Datentypen und NULLs kopiert. "
            "Primärschlüssel und Indizes erhalten. Beziehungen nur beim Gesamtimport. Original unverändert.");
    } catch (const std::exception& exc) {
        QMessageBox::critical(this, "Import abgebrochen", QString::fromUtf8(exc.what()));
    }
}

void AccessInspector::importAllTables() {
    if (!projectDb_.isOpen() || tables_->count() == 0) return;
    if (QMessageBox::question(this, "Tabellenkopie",
        "Alle Tabellen der MDB werden in das geöffnete LinAccess-Projekt importiert. "
        "Der gesamte Import ist atomar. Gleichnamige vorhandene Tabellen führen zum Abbruch ohne Änderungen. "
        "Fortfahren?", QMessageBox::Yes | QMessageBox::No, QMessageBox::Yes) != QMessageBox::Yes) return;
    QApplication::setOverrideCursor(Qt::WaitCursor);
    try {
        const int imported = linaccess::importAccessDatabase(projectDb_, sourceFile_);
        QApplication::restoreOverrideCursor();
        status_->append(QString::number(imported) + " Tabellen mit Schlüsseln, Indizes und Beziehungen übernommen.");
        QMessageBox::information(this, "Tabellenimport abgeschlossen",
            QString::number(imported) + " Tabellen erfolgreich übernommen. Original unverändert.");
    } catch (const std::exception& error) {
        QApplication::restoreOverrideCursor();
        QMessageBox::warning(this, "Import zurückgerollt", QString::fromUtf8(error.what()));
    }
}

void AccessInspector::loadCatalog() {
    try {
        linaccess::AccessCatalog inspect(sourceFile_);
        catalog_ = inspect.objects();
        int visible = 0;
        for (int i = 0; i < catalog_.size(); ++i) {
            const auto& object = catalog_[i];
            if (object.internal) continue;
            auto* item = new QListWidgetItem(object.kind + ": " + object.name, objects_);
            item->setData(Qt::UserRole, i);
            ++visible;
        }
        status_->append("MDB-Version: " + inspect.formatVersion().toHtmlEscaped()
                        + " | " + QString::number(visible)
                        + " sichtbare Objekte (inkl. Tabellen und Beziehungen). "
                        "Versteckte Access-Systemabfragen sind ausgeblendet.");
    } catch (const std::exception& exc) {
        status_->append("Katalog nicht lesbar: " + QString::fromUtf8(exc.what()).toHtmlEscaped());
    }
}

void AccessInspector::previewObject() {
    const auto* selected = objects_->currentItem();
    if (!selected) return;
    const int index = selected->data(Qt::UserRole).toInt();
    if (index < 0 || index >= catalog_.size()) return;
    const auto& object = catalog_[index];
    QString details = "Typ: " + object.kind + "\nName: " + object.name + "\n\n";
    try {
        linaccess::AccessCatalog inspect(sourceFile_);
        if (object.kind == "query") {
            details += "Access/Jet-SQL (nur Quelle; nicht direkt auf SQLite ausführbar):\n\n"
                       + inspect.querySql(object.name);
            const auto missing = inspect.missingQuerySources(inspect.querySql(object.name));
            if (!missing.isEmpty())
                details += "\n\nACHTUNG: Möglicherweise fehlende verknüpfte Tabellen/Abfragen "
                           "(Heuristik, nicht vollständig):\n - " + missing.join("\n - ");
        } else if (object.kind == "table") {
            details += "MDBTools-Tabellenschema:\n\n" + inspect.tableSchema(object.name);
        } else if (object.kind == "relationship") {
            for (const auto& relation : inspect.relationships())
                details += relation.childTable + '.' + relation.childColumn + " → "
                           + relation.parentTable + '.' + relation.parentColumn + '\n';
        } else {
            details += "Nur im Access-Jet-Katalog nachgewiesen.\n"
                       "Layout, eingebettete Ereignisprozeduren und VBA-Bytecode sind "
                       "NICHT extrahiert und NICHT ausführbar.\n"
                       "Für den Originalquelltext ist ein separater Export mit Access auf Windows nötig.";
        }
    } catch (const std::exception& exc) {
        details += "MDBTools-Fehler: " + QString::fromUtf8(exc.what());
    }
    objectPreview_->setPlainText(details);
}

void AccessInspector::importCatalog() {
    if (!projectDb_.isOpen()) return;
    if (QMessageBox::question(this, "Nur Metadaten",
          "Es werden ausschließlich die sichtbaren Objektnamen, Abfrage-SQL und Tabellenschemata "
          "in den Quellkatalog kopiert. Keine Formulare, Berichte oder VBA-Prozeduren werden "
          "dadurch ausführbar. Fortfahren?", QMessageBox::Yes | QMessageBox::No,
          QMessageBox::No) != QMessageBox::Yes) return;
    QFile file(sourceFile_);
    if (!file.open(QIODevice::ReadOnly)) {
        QMessageBox::critical(this, "Katalog", "MDB-Quelle kann nicht gelesen werden");
        return;
    }
    QCryptographicHash sourceHash(QCryptographicHash::Sha256);
    if (!sourceHash.addData(&file)) {
        QMessageBox::critical(this, "Katalog", "MDB-Datei konnte nicht vollständig gehasht werden");
        return;
    }
    const auto digest = QString::fromLatin1(sourceHash.result().toHex());
    file.close();
    if (!projectDb_.transaction()) {
        QMessageBox::critical(this, "Transaktion", projectDb_.lastError().text());
        return;
    }
    QString problem;
    try {
        linaccess::AccessCatalog inspect(sourceFile_);
        QSqlQuery insert(projectDb_);
        if (!insert.prepare("INSERT INTO _la_access_artifacts "
                            "(source_sha256,source_filename,kind,name,status,format,detail,source_bytes) "
                            "VALUES (?,?,?,?,?,?,?,?) "
                            "ON CONFLICT(source_sha256,kind,name,format) DO NOTHING"))
            throw std::runtime_error(insert.lastError().text().toStdString());
        for (const auto& item : catalog_) {
            if (item.internal) continue;
            QString source;
            if (item.kind == "query") source = inspect.querySql(item.name);
            if (item.kind == "table") source = inspect.tableSchema(item.name);
            if (item.kind == "relationship") {
                for (const auto& r : inspect.relationships())
                    source += r.childTable + '.' + r.childColumn + " -> "
                              + r.parentTable + '.' + r.parentColumn + '\n';
            }
            insert.bindValue(0, digest);
            insert.bindValue(1, QFileInfo(sourceFile_).fileName());
            insert.bindValue(2, item.kind);
            insert.bindValue(3, item.name);
            insert.bindValue(4, "metadata_only");
            insert.bindValue(5, "mdbtools_catalog_v1");
            insert.bindValue(6, "Objekt katalogisiert; SQL/Schema ggf. vorhanden. "
                                "Access-Formulare, Berichte und VBA nicht lauffähig.");
            insert.bindValue(7, source.toUtf8());
            if (!insert.exec()) throw std::runtime_error(insert.lastError().text().toStdString());
        }
        if (!projectDb_.commit())
            throw std::runtime_error(projectDb_.lastError().text().toStdString());
    } catch (const std::exception& exc) {
        problem = QString::fromUtf8(exc.what());
        projectDb_.rollback();
    }
    if (!problem.isEmpty()) {
        QMessageBox::critical(this, "Katalogimport abgebrochen", problem);
        return;
    }
    QMessageBox::information(this, "Katalog übernommen",
        "Objektnamen und SQL/Schema sind als nicht ausführbare Metadaten gespeichert.");
}
