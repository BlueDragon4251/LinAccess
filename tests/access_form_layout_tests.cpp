#include "access_form_import.hpp"
#include "native_report_printer.hpp"
#include "native_report_direct_output.hpp"
#include "access_catalog.hpp"
#include "access_table_import.hpp"
#include "access_form_preview.hpp"
#include "access_form_objects.hpp"
#include "vba_source_codec.hpp"

#include <QApplication>
#include <QDir>
#include <QFile>
#include <QJsonArray>
#include <QJsonDocument>
#include <QJsonObject>
#include <QLineEdit>
#include <QComboBox>
#include <QRegularExpression>
#include <QTemporaryDir>
#include <QMessageBox>
#include <QTimer>
#include <QPushButton>
#include <QSqlDatabase>
#include <QSqlQuery>

#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>
#include <iostream>

void testFormEvents();
void testEventPrefixes();
void testFilters();
void testMessageBoxes();
void testInputBoxes();
void testRecordsetNavigation();
void testRowSourceTypes();
void testRecordDelete();
void testRecordClipboard();
void testOriginalClipboard(const QDir&,const QJsonArray&,const QString&);
void testEval();
void testOriginalEval(const QDir&,const QJsonArray&);
void testOriginalRecordsetSearch(const QDir&,const QJsonArray&);
void testCalendarValues();
void testModuleStates(const QDir&,const QJsonArray&);
void testCloseCommands();
void testDocumentLifetimes();
void testDynamicCombos();
void testKeyboardCommands();
void testOpenFormCommands();
void testActiveDocumentCommands();
void testOptionGroups();
void testSendKeys();
void testCalculatedCaching();
void testComboDropdown();
void testOriginalMessageBox(const QDir&,const QJsonArray&);
void testSubforms();
void testFormObjects();
void testReportEvents();
void testReportCorpus(const QDir&,const QJsonArray&,const QString&);
void testReceiptSearchOnly(const QDir&,const QJsonArray&,const QString&);
void testReceiptMetadataOnly(const QDir&,const QJsonArray&,const QString&);
void testCashFloatOnly(const QDir&,const QJsonArray&,const QString&);
void testOriginalQueryTypeMetadataOnly(const QDir&,const QJsonArray&,const QString&);
void testOriginalControlDefaults(const QDir&,const QJsonArray&);
void testOriginalTableDefaultsOnly(const QString&);
void testOriginalControls(const QDir&,const QJsonArray&);
void testOriginalAsciiKeyPress(const QDir&,const QJsonArray&);

void testReportPrinterSelection() {
    using namespace linaccess;
    using Kind=AccessReportPrinterKind;
    const auto bytes=[](unsigned flags,const QByteArray& driver,const QByteArray& device,const QByteArray& output) {
        QByteArray result(8,'\0');
        const auto word=[&](int at,unsigned value){result[at]=static_cast<char>(value&255);result[at+1]=static_cast<char>((value>>8)&255);};
        word(0,8);result.append(driver);result.append('\0');result.append(char(0x7f)); // unused saved padding
        word(2,result.size());result.append(device);result.append('\0');
        word(4,result.size());result.append(output);result.append('\0');result.append(char(0x55));
        word(6,flags);return result;
    };
    const auto save=[](const QByteArray& value,const QString& flag=QString{}) {
        return QString("Begin Report\n")+flag+"\nPrtDevNames = Begin\n0x"+QString::fromLatin1(value.toHex())+"\nEnd\nBegin Section\nHeight = 600\nEnd\nEnd\n";
    };
    const auto defaultSaved=bytes(1,"","","LPT1:");
    const auto namedSaved=bytes(0,"driver","Receipt_Test","USB001");
    const auto defaultTarget=parseAccessReportPrinterSelection(save(defaultSaved));
    const auto namedTarget=parseAccessReportPrinterSelection(save(namedSaved));
    assert(defaultTarget.kind==Kind::Default&&defaultTarget.device.isEmpty());
    const auto legacy=parseAccessReportPrinterSelection(save(namedSaved,"PrtMip = Begin\n0x1234\nEnd\nPrtDevMode = Begin\n0x1234\nEnd"));
    assert(legacy.kind==Kind::Named&&legacy.legacyDriverSettings&&legacy.legacyPageSettings&&legacy.device=="Receipt_Test");
    assert(namedTarget.kind==Kind::Named&&namedTarget.device=="Receipt_Test");
    assert(parseAccessReportPrinterSelection("Begin Report\nBegin Section\nEnd\nEnd\n").kind==Kind::Default);
    assert(parseAccessReportPrinterSelection(save(namedSaved,"UseDefaultPrinter = -1")).kind==Kind::Unsupported);
    assert(parseAccessReportPrinterSelection(save(defaultSaved,"UseDefaultPrinter = 0")).kind==Kind::Unsupported);
    assert(parseAccessReportPrinterSelection("Begin Report\nUseDefaultPrinter = 0\nEnd\n").kind==Kind::Unsupported);
    assert(parseAccessReportPrinterSelection("Begin Form\nEnd\n").kind==Kind::Unsupported);
    assert(parseAccessReportPrinterSelection(save(bytes(2,"driver","Receipt_Test","USB001"))).kind==Kind::Unsupported);
    assert(parseAccessReportPrinterSelection(save(bytes(0,"driver","","USB001"))).kind==Kind::Unsupported);
    assert(parseAccessReportPrinterSelection(save(bytes(0,"driver",QByteArray::fromHex("ff"),"USB001"))).kind==Kind::Unsupported);
    auto malformed=namedSaved;malformed[2]=0;malformed[3]=0;assert(parseAccessReportPrinterSelection(save(malformed)).kind==Kind::Unsupported);
    malformed=namedSaved;malformed[malformed.indexOf("Receipt_Test")+QByteArray("Receipt_Test").size()]='X';assert(parseAccessReportPrinterSelection(save(malformed)).kind==Kind::Unsupported);
    assert(parseAccessReportPrinterSelection("Begin Report\nPrtDevNames = Begin\n0x123\nEnd\nEnd\n").kind==Kind::Unsupported);
    assert(parseAccessReportPrinterSelection("Begin Report\nPrtDevNames = Begin\n0x12\nEnd\nPrtDevNames = Begin\n0x34\nEnd\nEnd\n").kind==Kind::Unsupported);
    assert(parseAccessReportPrinterSelection("Begin Report\nPrtDevNames = Begin\n0x12\nEnd\n").kind==Kind::Unsupported);
    const QStringList queues{"Office","Receipt_Test"};
    assert(resolveAccessReportPrinter(defaultTarget,"Office",queues)==QString("Office"));
    assert(resolveAccessReportPrinter(namedTarget,"Office",queues)==QString("Receipt_Test"));
    assert(!resolveAccessReportPrinter(namedTarget,"Office",{"Office","receipt_test"}));
    assert(!resolveAccessReportPrinter(namedTarget,"Office",{"Office","Receipt_Test","Receipt_Test"}));
    assert(!resolveAccessReportPrinter(defaultTarget,{},queues));
    assert(!resolveAccessReportPrinter(defaultTarget,"Missing",queues));
    assert(!resolveAccessReportPrinter({}, "Office",queues));
    // A nested control property and a quoted caption are not report-root metadata.
    assert(parseAccessReportPrinterSelection("Begin Report\nCaption = \"PrtDevNames = Begin\"\nBegin Section\nBegin TextBox\nPrtDevNames = Begin\n0x1234\nEnd\nEnd\nEnd\nEnd\n").kind==Kind::Default);
}


void testLegacyReportPageMetadata() {
    using namespace linaccess;
    QByteArray mip(56,'\0');
    const auto put32=[](QByteArray& bytes,int at,quint32 value){for(int j=0;j<4;++j)bytes[at+j]=static_cast<char>((value>>(j*8))&255);};
    const auto put16=[](QByteArray& bytes,int at,unsigned value){bytes[at]=static_cast<char>(value&255);bytes[at+1]=static_cast<char>((value>>8)&255);};
    const int propertyWords[]{1440,720,360,144,0,5000,700,1,1,360,0,1953,1,1};
    for(int i=0;i<14;++i)put32(mip,i*4,propertyWords[i]);
    const auto margins=decodeAccessReportPrtMip(mip);
    assert(margins&&margins->left==1440&&margins->top==720&&margins->right==360&&margins->bottom==144&&margins->defaultSize&&!margins->dataOnly&&margins->itemsAcross==1&&margins->itemWidth==5000&&margins->itemHeight==700&&margins->itemLayout==1953);
    auto badMip=mip;put32(badMip,0,0xffffffffu);assert(!decodeAccessReportPrtMip(badMip));
    badMip=mip;put32(badMip,16,2);assert(!decodeAccessReportPrtMip(badMip));assert(!decodeAccessReportPrtMip(mip.left(28)));
    QByteArray mode(168,'\0');put16(mode,36,156);put16(mode,38,12);put32(mode,40,0x1|0x2|0x100|0x400);
    put16(mode,44,1);put16(mode,46,9);put16(mode,48,3500);put16(mode,50,900); // inactive: do not infer
    put16(mode,54,2);put16(mode,58,65533); // documented -3 quality
    auto standard=decodeAccessReportPublicDevMode(mode);
    assert(standard&&standard->driverExtraBytes==12&&standard->orientation==1&&standard->paperSize==9&&standard->copies==2&&standard->quality==-3&&!standard->paperLength&&!standard->paperWidth&&accessReportPortablePaperSize(*standard)==QSize(2100,2970));
    auto vendor=mode;put16(vendor,46,141);
    const auto receipt=decodeAccessReportPublicDevMode(vendor);assert(receipt&&receipt->paperSize==141&&!accessReportPortablePaperSize(*receipt));
    auto explicitMode=mode;put32(explicitMode,40,0x1|0x4|0x8);put16(explicitMode,48,2000);put16(explicitMode,50,800);
    const auto custom=decodeAccessReportPublicDevMode(explicitMode);assert(custom&&!custom->paperSize&&accessReportPortablePaperSize(*custom)==QSize(800,2000));
    put32(explicitMode,40,0x1|0x2|0x4|0x8);assert(!accessReportPortablePaperSize(*decodeAccessReportPublicDevMode(explicitMode)));
    auto malformed=mode;put16(malformed,38,13);assert(!decodeAccessReportPublicDevMode(malformed));assert(!decodeAccessReportPublicDevMode(mode.left(155)));
    const auto source=QString("Begin Report\nPrtMip = Begin\n0x")+QString::fromLatin1(mip.toHex())+"\nEnd\nPrtDevMode = Begin\n0x"+QString::fromLatin1(mode.toHex())+"\nEnd\nEnd\n";
    const auto saved=parseAccessReportPrinterSelection(source);
    assert(saved.kind==AccessReportPrinterKind::Default&&saved.legacyDriverSettings&&saved.legacyPageSettings&&saved.prtMip&&saved.publicDevMode&&saved.prtMip->left==1440&&saved.publicDevMode->copies==2);
    const auto invalid=parseAccessReportPrinterSelection("Begin Report\nPrtMip = Begin\n0x1234\nEnd\nPrtDevMode = Begin\n0x1234\nEnd\nEnd\n");
    assert(invalid.kind==AccessReportPrinterKind::Default&&invalid.legacyDriverSettings&&invalid.legacyPageSettings&&!invalid.prtMip&&!invalid.publicDevMode);
    auto duplicate=source;duplicate.replace("PrtDevMode = Begin","PrtMip = Begin\n0x1234\nEnd\nPrtDevMode = Begin");
    const auto duplicated=parseAccessReportPrinterSelection(duplicate);
    assert(duplicated.legacyPageSettings&&!duplicated.prtMip&&duplicated.publicDevMode);
}


int main(int argc, char** argv) {
    QApplication app(argc, argv);
    // Never submit real paper jobs from this test executable.
    linaccess::ScopedNativeReportOutputTestBackend blockPhysicalOutput({{}, {}, {}});
    testReportPrinterSelection();
    testLegacyReportPageMetadata();
    assert(argc >= 2);
    const QDir directory(QString::fromLocal8Bit(argv[1]));
    QFile manifest(directory.filePath("manifest.json"));
    assert(manifest.open(QIODevice::ReadOnly));
    const auto objects = QJsonDocument::fromJson(manifest.readAll()).object().value("objects").toArray();
    if(argc==4&&QString::fromLocal8Bit(argv[3])=="--table-defaults-only"){testOriginalTableDefaultsOnly(QString::fromLocal8Bit(argv[2]));return 0;}
    if(argc==4&&QString::fromLocal8Bit(argv[3])=="--original-defaults-only"){
        testOriginalControlDefaults(directory,objects);
        return 0;
    }
    if(argc==4&&QString::fromLocal8Bit(argv[3])=="--query-type-metadata-only"){
        testOriginalQueryTypeMetadataOnly(directory,objects,QString::fromLocal8Bit(argv[2]));
        return 0;
    }
    if(argc==4&&QString::fromLocal8Bit(argv[3])=="--cash-float-only"){
        testCashFloatOnly(directory,objects,QString::fromLocal8Bit(argv[2]));
        return 0;
    }
    if(argc==4&&QString::fromLocal8Bit(argv[3])=="--receipt-search-only"){
        testReceiptSearchOnly(directory,objects,QString::fromLocal8Bit(argv[2]));
        return 0;
    }
    if(argc==4&&QString::fromLocal8Bit(argv[3])=="--receipt-metadata-only"){
        testReceiptMetadataOnly(directory,objects,QString::fromLocal8Bit(argv[2]));
        return 0;
    }
    const auto unknownBinary = linaccess::parseAccessFormLayout(R"FORM(Begin Form
UnknownProp = {305 ,452 ,1 ,1 ,1 } Begin
    0x12345678
End
Caption ="Begin"
Begin Section
Height =1000
Begin TextBox
Name ="Preserved"
End
End
End
)FORM");
    assert(unknownBinary.caption == "Begin");
    assert(unknownBinary.controls.size() == 1 && unknownBinary.controls[0].name == "Preserved");
    int scanned = 0;
    int controlCount = 0;
    int buttons = 0;
    int prefixes = 0;
    for (const auto& item : objects) {
        const auto object = item.toObject();
        if (object.value("kind") != "form") continue;
        QFile file(directory.filePath(object.value("file").toString()));
        assert(file.open(QIODevice::ReadOnly));
        const auto bytes = file.readAll();
        const auto form = linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(bytes));
        assert(form.width > 0);
        assert(form.height > 0);
        for (const auto& control : form.controls) {
            if (!control.eventProcPrefix.isEmpty()) ++prefixes;
            if (!control.visible) continue;
            if (control.type == "CommandButton") ++buttons;
        }
        controlCount += static_cast<int>(form.controls.size());
        ++scanned;
        {
            // The actual Qt widgets must instantiate and inherit geometry.
            auto db = QSqlDatabase::addDatabase("QSQLITE", "layout-test-" + QString::number(scanned));
            db.setDatabaseName(":memory:");
            assert(db.open());
            AccessFormPreview dialog(object.value("name").toString(), bytes, {}, db);
            assert(dialog.renderedControls() > 0);
            auto objectModel = makePreviewFormObject(dialog);
            auto controlsModel = objectModel->member("Controls",{}).object;
            const auto items = controlsModel->enumerate();
            assert(items.size() == controlsModel->member("Count",{}).asNumber());
            assert(items.size() <= static_cast<std::size_t>(dialog.renderedControls()));
            for (const auto& item : items) {
                assert(!item.object->member("Name",{}).asText().empty());
                assert(item.object->member("ControlType",{}).asNumber() >= 100);
                const auto name=QString::fromStdString(item.object->member("Name",{}).asText());
                for (const auto& definition:form.controls)
                    if (definition.name==name && !definition.eventProcPrefix.isEmpty())
                        assert(item.object->member("EventProcPrefix",{}).asText()==definition.eventProcPrefix.toStdString());
            }
            assert(dialog.findChild<QWidget*>("access-form-canvas") != nullptr);
            db.close();
        }
    }
    assert(scanned == 47);
    assert(controlCount > 150);
    assert(buttons > 0);
    assert(prefixes > 0);
    {
        // Exercise real Qt click -> imported VBA -> SQLite mutation, with no
        // synthetic confirmation dialog and no access to the original MDB.
        auto db = QSqlDatabase::addDatabase("QSQLITE", "layout-execution-test");
        db.setDatabaseName(":memory:");
        assert(db.open());
        QSqlQuery query(db);
        assert(query.exec("CREATE TABLE recipes (id INTEGER PRIMARY KEY, name TEXT)"));
        const QByteArray form = R"FORM(Begin Form
    Width =4200
    RecordSource ="recipes"
    Caption ="Keksverwaltung"
    OnOpen ="[Event Procedure]"
    Begin Section
        Height =2000
        Begin
            Begin TextBox
                Name ="Name"
                ControlSource ="name"
                Left =100
                Top =100
                Width =2000
                Height =300
            End
            Begin CommandButton
                Name ="btnInsert"
                OnClick ="[Event Procedure]"
                Caption ="Speichern"
                Left =100
                Top =600
                Width =1700
                Height =400
            End
        End
    End
End
)FORM";
        const QByteArray vba = R"VBA(Private Sub Form_Open(Cancel As Integer)
Me!Name = "Nico"
End Sub
Private Sub btnInsert_Click()
CurrentDb.Execute "INSERT INTO recipes (name) VALUES ('Keks')"
DoCmd.Requery
End Sub
)VBA";
        AccessFormPreview dialog("frmRezepte", form, vba, db);
        assert(dialog.renderedControls() == 2);
        auto* name = dialog.findChild<QLineEdit*>("access-control-Name");
        assert(name && name->text() == "Nico");
        auto* action = dialog.findChild<QPushButton*>("access-control-btnInsert");
        assert(action);
        action->click();
        assert(query.exec("SELECT name FROM recipes"));
        assert(query.next() && query.value(0).toString() == "Keks");
        db.close();
    }
    {
        auto db = QSqlDatabase::addDatabase("QSQLITE", "original-keypad-events");
        db.setDatabaseName(":memory:"); assert(db.open());
        QTimer acknowledge;
        QObject::connect(&acknowledge, &QTimer::timeout, [] {
            for (auto* widget : QApplication::topLevelWidgets())
                if (auto* message = qobject_cast<QMessageBox*>(widget)) message->accept();
        });
        acknowledge.start(10);
        int executedKeys = 0;
        for (const auto& value : objects) {
            const auto module = value.toObject();
            if (module["kind"] != "vba") continue;
            QFile file(directory.filePath(module["file"].toString())); assert(file.open(QIODevice::ReadOnly));
            const auto bytes = file.readAll();
            const auto code = linaccess::decodeVbaSource(bytes);
            if (!code.contains("Me!gegeben = Me!gegeben & C")) continue;
            const auto formName = module["name"].toString().mid(5);
            QByteArray form;
            for (const auto& objectValue : objects) {
                const auto object = objectValue.toObject();
                if (object["kind"] != "form" || object["name"] != formName) continue;
                QFile formFile(directory.filePath(object["file"].toString()));
                assert(formFile.open(QIODevice::ReadOnly)); form = formFile.readAll();
            }
            assert(!form.isEmpty());
            AccessFormPreview preview(formName, form, bytes, db);
            QLineEdit* given = nullptr;
            for (auto* editor : preview.findChildren<QLineEdit*>())
                if (editor->objectName().compare("access-control-gegeben", Qt::CaseInsensitive) == 0) given = editor;
            assert(given);
            const auto layout = linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(form));
            for (const auto& control : layout.controls) {
                auto event = control.name;
                event.replace(QRegularExpression("[^\\p{L}\\p{N}_]"), "_");
                const QRegularExpression handler("(?im)^\\s*(?:Private\\s+|Public\\s+)?Sub\\s+"
                    + QRegularExpression::escape(event + "_Click")
                    + R"re(\(\)\s*\r?\n\s*KeyCapt\s+"([^"]*)"\s*\r?\n\s*End Sub)re");
                const auto match = handler.match(code);
                if (!match.hasMatch()) continue;
                auto* button = preview.findChild<QPushButton*>("access-control-" + control.name); assert(button);
                given->clear(); button->click();
                assert(given->text() == match.captured(1)); ++executedKeys;
            }
        }
        assert(executedKeys >= 10);
        std::cout << "Original keypad button/parameterized-handler executions: " << executedKeys << '\n';
    }
    testFormEvents();
    testEventPrefixes();
    testMessageBoxes();
    testInputBoxes();
    testRecordsetNavigation();
    testRowSourceTypes();
    testRecordDelete();
    testRecordClipboard();
    testEval();
    testOriginalEval(directory,objects);
    testOriginalRecordsetSearch(directory,objects);
    testCalendarValues();
    testModuleStates(directory,objects);
    testCloseCommands();
    testDocumentLifetimes();
    testDynamicCombos();
    testKeyboardCommands();
    testOriginalAsciiKeyPress(directory,objects);
    testOpenFormCommands();
    testActiveDocumentCommands();
    testOptionGroups();
    testSendKeys();
    testCalculatedCaching();
    testComboDropdown();
    testOriginalMessageBox(directory,objects);
    testFilters();
    testFormObjects();
    testSubforms();
    testReportEvents();
    testOriginalControls(directory,objects);
    if (argc >= 3) {
        testOriginalClipboard(directory,objects,QString::fromLocal8Bit(argv[2]));
        testReportCorpus(directory,objects,QString::fromLocal8Bit(argv[2]));
        QTemporaryDir temporary;
        assert(temporary.isValid());
        auto db = QSqlDatabase::addDatabase("QSQLITE", "original-kassa-dao-event");
        db.setDatabaseName(temporary.filePath("copy.linaccess"));
        assert(db.open());
        QSqlQuery query(db);
        assert(query.exec("CREATE TABLE _la_import_log(source_file,kind,name,status,details)"));
        assert(linaccess::importAccessDatabase(db, QString::fromLocal8Bit(argv[2])) == 29);
        QByteArray form, code;
        for (const auto& value : objects) {
            const auto object = value.toObject();
            if ((object.value("kind") == "form" && object.value("name") == "Tagesende oder Ende")
                || (object.value("kind") == "vba" && object.value("name") == "Form_Tagesende oder Ende")) {
                QFile file(directory.filePath(object.value("file").toString()));
                assert(file.open(QIODevice::ReadOnly));
                if (object.value("kind") == "form") form = file.readAll(); else code = file.readAll();
            }
        }
        assert(!form.isEmpty() && !code.isEmpty());
        // Extract only the source table identifier; execute the original whole
        // handler and original form definition, without changing their bytes.
        const auto source = linaccess::decodeVbaSource(code);
        const QRegularExpression tablePattern(R"re(SF_Ende_Kassa_Click\(\)[\s\S]*?OpenRecordset\("([^"]+)")re");
        const auto match = tablePattern.match(source);
        assert(match.hasMatch());
        auto table = match.captured(1); table.replace('"', "\"\"");
        const auto count = [&] {
            assert(query.exec("SELECT COUNT(*) FROM \"" + table + "\""));
            assert(query.next()); return query.value(0).toInt();
        };
        const int before = count();
        AccessFormPreview dialog("Tagesende oder Ende", form, code, db);
        for (const auto& name : {"BedienerTmp", "BedienerNameTmp"}) {
            auto* editor = dialog.findChild<QLineEdit*>("access-control-" + QString(name));
            assert(editor);
            editor->setText(QString(name) == "BedienerTmp" ? "1" : "LinAccess regression");
        }
        auto* button = dialog.findChild<QPushButton*>("access-control-SF Ende Kassa");
        assert(button);
        button->click();
        assert(count() == before + 1);
        assert(query.exec("SELECT PersonalNr,Bediener,Zeitpunkt FROM \"" + table + "\" ORDER BY rowid DESC LIMIT 1"));
        assert(query.next() && query.value(0).toInt() == 1);
        assert(query.value(1).toString() == "LinAccess regression");
        assert(!query.value(2).toString().isEmpty());
        std::cout << "Original Kassa form click executed DAO AddNew/Update on isolated database copy\n";
    }
    std::cout << "Access 2003 layout tests passed: " << scanned
              << " forms, " << controlCount << " controls, " << buttons << " declared-visible buttons, " << prefixes << " stored event prefixes\n";
}
