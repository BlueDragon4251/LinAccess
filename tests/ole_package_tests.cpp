#include "access_ole_package.hpp"
#include "access_attachment.hpp"
#include "access_catalog.hpp"
#include "dao_attachment_recordset.hpp"
#include "vba_runtime.hpp"
#include "access_table_import.hpp"
#include "access_table_view.hpp"
#include <QApplication>
#include <QTemporaryDir>
#include <QFileDialog>
#include <QTimer>
#include <QTest>

#include <QCoreApplication>
#include <QCryptographicHash>
#include <QDir>
#include <QDate>
#include <cmath>
#include <QFile>
#include <QFileInfo>
#include <QSqlQuery>
#include <QtEndian>
#include <array>
#include <iostream>

#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>

namespace {

using linaccess::extractAccessOlePackage;

// Captured from JetOlePackageReference with Jackcess 5.0.4. These small technical
// vectors exercise the parser in ordinary builds without Java or an MDB fixture.
const auto embedded = QByteArray::fromHex(
    "151c3200020000001600080014002a00ffffffff5061636b6167657220536865"
    "6c6c204f626a656374005061636b616765000105000002000000080000005061"
    "636b616765000000000000000000c20000000200726573756d652d3f2e62696e"
    "00433a5c6f6c655c726573756d652d3f2e62696e000000030014000000433a5c"
    "6f6c655c726573756d652d3f2e62696e000900000000ff2c220a0d0105001400"
    "000043003a005c006f006c0065005c007200e900730075006d00e9002d003dd8"
    "c4dc2e00620069006e000d0000007200e900730075006d00e9002d003dd8c4dc"
    "2e00620069006e001400000043003a005c006f006c0065005c007200e9007300"
    "75006d00e9002d003dd8c4dc2e00620069006e00010500000000000001ad05fe");
const auto empty = QByteArray::fromHex(
    "151c3200020000001600080014002a00ffffffff5061636b6167657220536865"
    "6c6c204f626a656374005061636b616765000105000002000000080000005061"
    "636b616765000000000000000000980000000200656d7074792e62696e00433a"
    "5c6f6c655c656d7074792e62696e000000030011000000433a5c6f6c655c656d"
    "7074792e62696e00000000001000000043003a005c006f006c0065005c006500"
    "6d007000740079002e00620069006e000900000065006d007000740079002e00"
    "620069006e001000000043003a005c006f006c0065005c0065006d0070007400"
    "79002e00620069006e00010500000000000001ad05fe");
const auto linked = QByteArray::fromHex(
    "151c3200020000001600080014002a00ffffffff5061636b6167657220536865"
    "6c6c204f626a656374005061636b616765000105000002000000080000005061"
    "636b6167650000000000000000003d000000020065787465726e616c2e62696e"
    "00433a5c6f6c655c65787465726e616c2e62696e00000001000100433a5c6f6c"
    "655c65787465726e616c2e62696e00010500000000000001ad05fe");
const auto embeddedName = QStringLiteral("r\u00e9sum\u00e9-\U0001f4c4.bin");
const auto embeddedBytes = QByteArray::fromHex("00ff2c220a0d010500");

void verifyParser() {
    auto original = embedded;
    const auto result = extractAccessOlePackage(original);
    assert(result && result->displayName == embeddedName && result->payload == embeddedBytes);
    assert(original == embedded);
    original.fill(0);
    assert(result->payload == embeddedBytes);

    const auto emptyResult = extractAccessOlePackage(empty);
    assert(emptyResult && emptyResult->displayName == "empty.bin" && emptyResult->payload.isEmpty());
    assert(!emptyResult->payload.isNull());
    assert(!extractAccessOlePackage(linked));
    assert(!extractAccessOlePackage(embeddedBytes));
    assert(!extractAccessOlePackage(QByteArray::fromHex("d0cf11e0a1b11ae1")));

    for (qsizetype size = 0; size < embedded.size(); ++size) {
        assert(!extractAccessOlePackage(QByteArrayView(embedded).first(size)));
    }
    assert(!extractAccessOlePackage(embedded + '\0'));
    assert(!extractAccessOlePackage(QByteArray(16 * 1024 * 1024 + 1, '\0')));

    // Oversized lengths for native data, local path, file data and Unicode filename.
    for (const auto offset : {78, 121, 145, 202}) {
        auto changed = embedded;
        qToLittleEndian<quint32>(0xffffffffu, changed.data() + offset);
        assert(!extractAccessOlePackage(changed));
    }
    // Header length, format class, sized path terminator, filename slash, invalid surrogate and footer.
    for (const auto offset : {2, 62, 144, 206, 223, 287}) {
        auto changed = embedded;
        changed[offset] = offset == 223 ? static_cast<char>(0xd8) : '/';
        assert(!extractAccessOlePackage(changed));
    }
}

QByteArray readFile(const QString& path) {
    QFile file(path);
    assert(file.open(QIODevice::ReadOnly));
    return file.readAll();
}

void verifyNativeOleCell() {
    using namespace linaccess;
    auto built=buildAccessOlePackage(embeddedName,embeddedBytes);assert(built);
    const auto decoded=extractAccessOlePackage(*built);assert(decoded && decoded->displayName==embeddedName && decoded->payload==embeddedBytes);
    const auto emptyPacket=buildAccessOlePackage("empty.bin",{});assert(emptyPacket && extractAccessOlePackage(*emptyPacket) && !extractAccessOlePackage(*emptyPacket)->payload.isNull() && extractAccessOlePackage(*emptyPacket)->payload.isEmpty());
    for(const auto& name:{QString("../file"),QString("CON.txt"),QString("bad:name"),QString("trailing."),QString(1,QChar(0xd800))}) assert(!buildAccessOlePackage(name,embeddedBytes));
    assert(!buildAccessOlePackage("large.bin",QByteArray(16*1024*1024,'x'))); // wrapper counts against the bound
    QTemporaryDir directory;assert(directory.isValid());
    const auto source=directory.filePath(embeddedName),destination=directory.filePath("saved.bin");
    QFile input(source);assert(input.open(QIODevice::WriteOnly|QIODevice::NewOnly));assert(input.write(embeddedBytes)==embeddedBytes.size());input.close();
    auto db=QSqlDatabase::addDatabase("QSQLITE","native-ole-cell");db.setDatabaseName(":memory:");assert(db.open());
    QSqlQuery query(db);assert(query.exec("CREATE TABLE objects(id INTEGER PRIMARY KEY,payload BLOB)"));assert(query.exec("INSERT INTO objects VALUES(1,NULL),(2,x'0102')"));query.finish();
    AccessTableModel model(nullptr,db);model.setTable("objects");model.setEditStrategy(QSqlTableModel::OnManualSubmit);assert(model.select());
    AccessTableView view;view.setModel(&model);view.show();view.activateWindow();QApplication::processEvents();
    auto select=[&](int row,int column) {view.selectionModel()->setCurrentIndex(model.index(row,column),QItemSelectionModel::ClearAndSelect);};
    select(0,1);assert(view.canInsertOlePackage() && !view.selectedOlePackage());
    // Select the real context action and answer the real file picker.
    auto menuAction=[&](QString action,QString path,bool enabled=true) {
        QTimer::singleShot(0,&view,[&,action,path,enabled] {
            auto* menu=qobject_cast<QMenu*>(QApplication::activePopupWidget());assert(menu);
            auto* item=menu->findChild<QAction*>(action);assert(item && item->isEnabled()==enabled);
            if(!enabled) {menu->close();return;}
            QTimer::singleShot(0,&view,[path] {auto* dialog=qobject_cast<QFileDialog*>(QApplication::activeModalWidget());assert(dialog);dialog->selectFile(path);assert(QMetaObject::invokeMethod(dialog,"accept",Qt::DirectConnection));});
            menu->setActiveAction(item);QTest::keyClick(menu,Qt::Key_Return);
        });
        const auto point=view.visualRect(view.currentIndex()).center();QContextMenuEvent event(QContextMenuEvent::Mouse,point,view.viewport()->mapToGlobal(point));QApplication::sendEvent(view.viewport(),&event);
    };
    menuAction("datasheet-ole-insert",source);assert(model.isDirty() && view.selectedOlePackage() && view.selectedOlePackage()->payload==embeddedBytes);
    assert(query.exec("SELECT payload FROM objects WHERE id=1") && query.next() && query.value(0).isNull());query.finish();
    assert(model.undoBlock() && !model.isDirty());select(0,1);assert(!view.selectedOlePackage());assert(model.redoBlock());select(0,1);assert(view.selectedOlePackage());
    assert(model.submitTransactionally());select(0,1);
    assert(query.exec("SELECT payload FROM objects WHERE id=1") && query.next() && query.value(0).toByteArray()==*built);query.finish();
    menuAction("datasheet-ole-extract",destination);assert(readFile(destination)==embeddedBytes);
    assert(!view.extractOlePackageToFile(destination) && readFile(destination)==embeddedBytes && !model.isDirty());
    select(1,1);assert(!view.selectedOlePackage());menuAction("datasheet-ole-extract",{},false);
    assert(model.setReadOnly(true));select(0,1);assert(!view.canInsertOlePackage() && view.selectedOlePackage());menuAction("datasheet-ole-insert",{},false);
    assert(model.setReadOnly(false));select(0,1);
    QTimer::singleShot(0,&view,[&] {auto* picker=qobject_cast<QFileDialog*>(QApplication::activeModalWidget());assert(picker);select(1,1);picker->selectFile(source);assert(QMetaObject::invokeMethod(picker,"accept",Qt::DirectConnection));});
    assert(!view.chooseOlePackage(true) && !model.isDirty());
    select(1,0);assert(!view.canInsertOlePackage() && !view.insertOlePackageFromFile(source));
    assert(readFile(source)==embeddedBytes);assert(query.exec("SELECT hex(payload) FROM objects WHERE id=2") && query.next() && query.value(0).toString()=="0102");query.finish();
    view.close();
}

void verifyDaoAttachmentChild(const linaccess::AccessAttachmentColumn& column,std::optional<double> expectedStamp={});
void verifyAceAttachmentWrappers() {
    using namespace linaccess;
    // Independent Python struct/zlib technical vectors, not our native encoder.
    const auto raw=QByteArray::fromHex("000000001900000014000000010000000400000070006e006700000000ff010d0a");
    const auto zipped=QByteArray::fromHex("01000000d4000000789c1361606060046216202e61a800620686c49292c4e48cdcd4bc1286ff43910d0028b453fa");
    const auto empty=QByteArray::fromHex("010000000e000000789ce363606060846206060000e20011");
    const auto r=decodeAccessAttachment(raw),z=decodeAccessAttachment(zipped),e=decodeAccessAttachment(empty);
    assert(r && !r->compressed && r->fileExtension=="png" && r->payload==QByteArray::fromHex("00ff010d0a"));
    assert(z && z->compressed && z->fileExtension=="txt" && z->payload==QByteArray("attachment\0\xff",12).repeated(16));
    assert(e && e->compressed && e->fileExtension.isEmpty() && e->payload.isEmpty() && !e->payload.isNull());
    for(const auto& item:{raw,zipped,empty}) {
        for(qsizetype i=0;i<item.size();++i) assert(!decodeAccessAttachment(QByteArrayView(item).first(i)));
        assert(!decodeAccessAttachment(item+'\0'));
    }
    for(int offset:{0,4,8,12,16,26}) {auto changed=raw;changed[offset]=static_cast<char>(0xff);assert(!decodeAccessAttachment(changed));}
    auto tooBig=zipped;qToLittleEndian<quint32>(0xffffffffu,tooBig.data()+4);assert(!decodeAccessAttachment(tooBig));
    auto falseLength=zipped;qToLittleEndian<quint32>(20,falseLength.data()+4);assert(!decodeAccessAttachment(falseLength));
    for(bool compress:{false,true}) {
        auto packet=encodeAccessAttachment("txt",r->payload,compress);assert(packet);
        auto out=decodeAccessAttachment(*packet);assert(out && out->payload==r->payload && out->compressed==compress && out->fileExtension=="txt");
        auto emptyPacket=encodeAccessAttachment("",{},compress);assert(emptyPacket);
        auto emptyData=decodeAccessAttachment(*emptyPacket);assert(emptyData && emptyData->payload.isEmpty() && !emptyData->payload.isNull());
    }
    assert(!encodeAccessAttachment("../bad",{},false));assert(!encodeAccessAttachment(QString(1,QChar(0xd800)),{},true));
    assert(!encodeAccessAttachment("txt",QByteArray(16*1024*1024,'x'),true));
    const auto reference=qEnvironmentVariable("LINACCESS_ACE_ATTACHMENT_REFERENCE");
    if(!reference.isEmpty()) {
        const QDir directory(reference);
        assert(QFileInfo(directory.filePath("attachment-probe.accdb")).isFile());
        for(const auto& name:{QString("raw.png"),QString("compressed.txt"),QString("empty.txt"),QString("large.png")}) {
            const auto wrapper=readFile(directory.filePath(name+".encoded"));
            const auto expected=readFile(directory.filePath(name+".payload"));
            const auto decoded=decodeAccessAttachment(wrapper);
            assert(decoded && decoded->payload==expected && decoded->fileExtension==name.section('.',-1) && decoded->compressed==(!name.endsWith(".png")));
        }
        const auto source=directory.filePath("attachment-probe.accdb");const auto digest=QCryptographicHash::hash(readFile(source),QCryptographicHash::Sha256);
        const auto catalog=AccessCatalog(source).attachments("attachment_probe");
        assert(catalog.sourceSha256==QString::fromLatin1(digest.toHex()) && catalog.columns.size()==1 && catalog.unsupportedColumns.isEmpty());
        const auto& column=catalog.columns.front();assert(column.name=="files" && column.parents.size()==3 && column.attachments.size()==4);
        QMap<int,int> expectedParents;for(const auto& line:readFile(directory.filePath("parents.tsv")).split('\n')) {
            if(line.isEmpty()) continue;const auto values=line.split('\t');assert(values.size()==2);expectedParents.insert(values[0].toInt(),values[1].toInt());
        }
        for(const auto& parent:column.parents) assert(expectedParents.value(parent.row)==parent.key);
        QMap<QString,QPair<int,int>> expectedAttachments;for(const auto& line:readFile(directory.filePath("attachment-keys.tsv")).split('\n')) {
            if(line.isEmpty()) continue;const auto values=line.split('\t');assert(values.size()==4);assert(expectedParents.value(values[0].toInt())==values[1].toInt());
            expectedAttachments.insert(QString::fromUtf8(values[3]),{values[1].toInt(),values[2].toInt()});
        }
        for(const auto& attachment:column.attachments) {
            assert(expectedAttachments.contains(attachment.name) && expectedAttachments.value(attachment.name)==qMakePair(attachment.parentKey,attachment.id));
            assert(attachment.encoded==readFile(directory.filePath(attachment.name+".encoded")) && attachment.data.payload==readFile(directory.filePath(attachment.name+".payload")));
            assert(attachment.flags==0 && attachment.timestampBits.size()==8 && !attachment.externalUrlPresent);
        }
        bool refused=false;try {(void)AccessCatalog(source).attachments("not an actual table");}catch(const std::exception&) {refused=true;}assert(refused);
        assert(QCryptographicHash::hash(readFile(source),QCryptographicHash::Sha256)==digest);
        verifyDaoAttachmentChild(column,QDate(1899,12,30).daysTo(QDate(2024,2,29))+(12*3600+34*60+56)/86400.0);
        std::cout<<"ACE attachment wrapper and parent-row association from independently reopened V2010 database matched native reader\n";
    }
}

class MovingAttachmentDestination final:public linaccess::VbaObject {
public:
    MovingAttachmentDestination(std::shared_ptr<linaccess::VbaObject> cursor,QString path):cursor_(std::move(cursor)),path_(std::move(path)){}
    bool hasScalarDefault() const override {return true;}
    linaccess::VbaValue scalarValue() override {cursor_->member("MoveNext",{});return linaccess::VbaValue::string(path_.toStdString());}
    linaccess::VbaValue member(std::string_view,const std::vector<linaccess::VbaValue>&) override {return scalarValue();}
private:std::shared_ptr<linaccess::VbaObject> cursor_;QString path_;
};
class AttachmentVbaHost final:public linaccess::VbaHost {
public:
    std::optional<std::string> field(std::string_view) override {return {};}
    void setField(std::string_view,std::optional<std::string>) override {assert(false);}
    void message(std::string_view) override {assert(false);}
    void saveRecord() override {assert(false);}
};
void verifyDaoAttachmentChild(const linaccess::AccessAttachmentColumn& column,std::optional<double> expectedStamp) {
    using namespace linaccess;
    QTemporaryDir output;assert(output.isValid());bool parentValid=true;
    const auto guard=[&] {if(!parentValid) throw VbaRuntimeError(3420,"Parent invalid");};
    const auto fails=[](const std::function<void()>& action,int number) {int got=0;try {action();}catch(const VbaRuntimeError& error) {got=error.number;}assert(got==number);};
    for(const auto& parent:column.parents) {
        QVector<AccessAttachmentRecord> expected;for(const auto& record:column.attachments) if(record.parentKey==parent.key) expected.append(record);
        const auto cursor=openReadOnlyAttachmentRecordset(column,parent.key,guard).object;
        assert(cursor && cursor->isNativeType("dao.recordset2") && !cursor->member("Updatable",{}).truthy());
        assert(cursor->member("RecordCount",{}).asNumber()==expected.size());
        assert(cursor->member("EOF",{}).truthy()==expected.isEmpty() && cursor->member("BOF",{}).truthy()==expected.isEmpty());
        const auto fileData=cursor->member("Fields",{VbaValue::string("FileData")}).object;
        assert(fileData->isNativeType("dao.field2") && fileData->member("Type",{}).asNumber()==11);
        fails([&] {cursor->member("Fields",{VbaValue::numeric(0)});},3251);
        fails([&] {cursor->member("AddNew",{});},3027);
        fails([&] {fileData->member("LoadFromFile",{VbaValue::string("bad")});},3027);
        if(expected.isEmpty()) {fails([&] {cursor->member("MoveFirst",{});},3021);fails([&] {fileData->member("Value",{});},3021);}
        for(int i=0;i<expected.size();++i) {
            assert(!cursor->member("EOF",{}).truthy());
            assert(cursor->member("FileName",{}).asText()==expected[i].name.toStdString());
            assert(cursor->item("FileType").asText()==expected[i].fileType.toStdString());
            const auto time=cursor->member("FileTimeStamp",{});
            assert(time.kind==(expected[i].timestampBits.isEmpty()?VbaValue::Kind::Null:VbaValue::Kind::Date));
            if(expectedStamp) assert(time.kind==VbaValue::Kind::Date && std::abs(time.number-*expectedStamp)<1e-8);
            fails([&] {fileData->member("Value",{});},3251);
            fails([&] {cursor->member("FileURL",{});},3251);
            const auto path=output.filePath(QString("key-%1-file-%2.bin").arg(parent.key).arg(i));
            fileData->member("SaveToFile",{VbaValue::string(path.toStdString())});assert(readFile(path)==expected[i].data.payload);
            fails([&] {fileData->member("SaveToFile",{VbaValue::string(path.toStdString())});},58);
            assert(readFile(path)==expected[i].data.payload);
            fails([&] {fileData->member("SaveToFile",{VbaValue::string("relative.bin")});},52);
            cursor->member("MoveNext",{});
        }
        assert(cursor->member("EOF",{}).truthy());
        if(!expected.isEmpty()) {
            cursor->member("MoveFirst",{});
            const auto movedPath=output.filePath(QString("retarget-%1.bin").arg(parent.key));
            fails([&] {fileData->member("SaveToFile",{VbaValue::reference(std::make_shared<MovingAttachmentDestination>(cursor,movedPath))});},3219);
            assert(!QFileInfo::exists(movedPath));cursor->member("MoveFirst",{});
            AttachmentVbaHost host;
            const auto viaVba=output.filePath(QString("vba-key-%1.bin").arg(parent.key));
            std::vector<VbaValue> args{VbaValue::reference(cursor),VbaValue::string(viaVba.toStdString())};
            const auto executed=executeVbaProcedureWithArguments(R"VBA(
Public Function ReadChild(ByVal rs As DAO.Recordset2, ByVal destination As String) As Long
    Dim f As DAO.Field2
    Set f = rs.Fields("FileData")
    If f.Type <> dbLongBinary Then Err.Raise 5
    rs("FileData").SaveToFile FileName:=destination
    Do While Not rs.EOF
        Set f = rs.Fields("FileName")
        If Len(f.Value) = 0 Then Err.Raise 5
        ReadChild = ReadChild + 1
        rs.MoveNext
    Loop
End Function
)VBA","ReadChild",host,args);
            if(executed.status!=VbaExecutionStatus::Completed) std::cerr<<"Attachment VBA child failed: "<<executed.explanation<<" line "<<executed.line<<"\n";
            assert(executed.status==VbaExecutionStatus::Completed && executed.typedReturnValue && executed.typedReturnValue->asNumber()==expected.size());
            assert(readFile(viaVba)==expected.front().data.payload);
        }
        cursor->member("Close",{});fails([&] {fileData->member("Name",{});},3420);
    }
    const auto stale=openReadOnlyAttachmentRecordset(column,column.parents.front().key,guard).object;
    parentValid=false;fails([&] {stale->member("RecordCount",{});},3420);
    fails([&] {openReadOnlyAttachmentRecordset(column,0,{});},3251);
}

void verifyPublicAceAttachmentFixture() {
    const auto path=qEnvironmentVariable("LINACCESS_ACE_PUBLIC_REFERENCE");if(path.isEmpty()) return;
    const auto hash=QCryptographicHash::hash(readFile(path),QCryptographicHash::Sha256);
    const auto result=linaccess::AccessCatalog(path).attachments("Table1");
    assert(result.columns.size()==1 && result.unsupportedColumns.size()==2);
    const auto& column=result.columns.front();assert(column.name=="attach-data" && column.parents.size()==4 && column.attachments.size()==3);
    // Independent published Jackcess ComplexColumnTest assertions; only the
    // expected payload/wrapper hashes are retained, not third-party fixture data.
    QMap<QString,QPair<QByteArray,QByteArray>> expected{
        {"test_data.txt",{"9f4bcdcc3535882deb26ec702bcef6a9af6f54ded8ba73b91b69d97230cec87a","c9ebf61b9960f16069a79915efd87a507d21d9144bcc317687f9323f1fc055b2"}},
        {"test_data2.txt",{"fde8bf5a17e3122df0bcfe2fe9d2617dd087e401d3e8a9eed33c1cb2ddfebf15","1d83095a80dc9910a6bdf99e6cbae4e392066a91f3a8089975d5957250079b0a"}}};
    QMap<int,int> count;for(const auto& attachment:column.attachments) {++count[attachment.parentKey];assert(expected.contains(attachment.name) && !attachment.data.payload.isNull());
        const auto hashes=expected.value(attachment.name);assert(QCryptographicHash::hash(attachment.encoded,QCryptographicHash::Sha256).toHex()==hashes.first && QCryptographicHash::hash(attachment.data.payload,QCryptographicHash::Sha256).toHex()==hashes.second);}
    assert(count.value(1)==0 && count.value(2)==2 && count.value(3)==0 && count.value(4)==1);
    verifyDaoAttachmentChild(column);
    assert(QCryptographicHash::hash(readFile(path),QCryptographicHash::Sha256)==hash);
    std::cout<<"Independent public ACE technical complex-column fixture verified\n";
}

void verifyImportedFixture(const QString& path) {
    const auto sourceHash = QCryptographicHash::hash(readFile(path), QCryptographicHash::Sha256);
    const auto directory = QFileInfo(path).dir();
    auto db = QSqlDatabase::addDatabase("QSQLITE", "jet-ole-package");
    db.setDatabaseName(":memory:");
    assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE _la_import_log(source_file,kind,name,status,details)"));
    query.finish();
    assert(linaccess::importAccessDatabase(db, path) == 1);
    assert(query.exec("SELECT id,payload,typeof(payload) FROM ole_package_probe ORDER BY id"));
    const std::array expectedWrappers{embedded, empty, linked};
    for (int id = 1; id <= 3; ++id) {
        assert(query.next() && query.value(0).toInt() == id && query.value(2).toString() == "blob");
        const auto wrapper = query.value(1).toByteArray();
        const auto expected = readFile(directory.filePath(QString("ole-wrapper-%1.bin").arg(id)));
        assert(wrapper == expected && wrapper == expectedWrappers[id - 1]);
        const auto result = extractAccessOlePackage(wrapper);
        if (id == 3) {
            assert(!result);
        } else {
            const auto payload = readFile(directory.filePath(QString("ole-content-%1.bin").arg(id)));
            assert(result && result->displayName == (id == 1 ? embeddedName : QStringLiteral("empty.bin")));
            assert(result->payload == payload);
        }
    }
    assert(!query.next());
    query.finish();
    assert(query.exec("SELECT payload FROM ole_package_probe WHERE id=1"));
    assert(query.next() && query.value(0).toByteArray() == embedded);
    assert(QCryptographicHash::hash(readFile(path), QCryptographicHash::Sha256) == sourceHash);
    std::cout << "Jet4 OLE Package: imported BLOBs, embedded contents and unchanged source independently verified\n";
}

}

int main(int argc, char** argv) {
    if(qEnvironmentVariableIsEmpty("QT_QPA_PLATFORM") && qEnvironmentVariableIsEmpty("DISPLAY") && qEnvironmentVariableIsEmpty("WAYLAND_DISPLAY")) qputenv("QT_QPA_PLATFORM","offscreen");
    QApplication app(argc, argv);
    verifyParser();verifyNativeOleCell();verifyAceAttachmentWrappers();verifyPublicAceAttachmentFixture();
    const auto fixture = qEnvironmentVariable("LINACCESS_JET_OLE_PACKAGE_REFERENCE");
    if (!fixture.isEmpty()) {
        verifyImportedFixture(fixture);
    } else {
        std::cout << "OLE Package parser vectors passed. Optional Jet4 fixture path was unset.\n";
    }
}
