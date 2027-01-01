#include "access_table_import.hpp"
#include "access_field_presentation.hpp"
#include "native_bound_date_mask.hpp"
#include "access_format.hpp"
#include "access_form_import.hpp"
#include "vba_source_codec.hpp"
#include <QLocale>
#include "access_table_delegate.hpp"
#include <QTableView>
#include <QTest>
#include "access_floating_metadata.hpp"
#include "dao_database.hpp"
#include "vba_qt_value.hpp"
#include <QCryptographicHash>
#include <QFile>
#include <QFileInfo>
#include <QDir>
#include <QJsonArray>
#include <QJsonDocument>
#include <QJsonObject>
#include <QSqlQuery>
#include <QTemporaryDir>
#include <iostream>
#include <memory>
#include <mdbtools.h>
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>
namespace {
using namespace linaccess;
QByteArray digest(const QString& path) {
    QFile input(path);assert(input.open(QIODevice::ReadOnly));QCryptographicHash hash(QCryptographicHash::Sha256);assert(hash.addData(&input));return hash.result().toHex();
}
VbaValue expectedDefault(QSqlDatabase db,const QString& source,int type) {
    const auto literal=accessLiteralDefaultSql(source);assert(literal);
    if(literal->compare("NULL",Qt::CaseInsensitive)==0)return {};
    if(type==5){const auto ticks=accessCurrencyLiteralTicks(*literal);assert(ticks);return VbaValue::currency(*ticks);}
    const QString storage=type==1?"BOOLEAN":type==4?"INTEGER4":type==7?"DOUBLE":type==10?"TEXT":QString{};
    assert(!storage.isEmpty());QSqlQuery q(db);assert(q.exec("SELECT "+*literal)&&q.next());
    return qtFieldValue(q.value(0),storage);
}
bool equalDefault(const VbaValue& a,const VbaValue& b) {
    if(a.kind!=b.kind)return false;
    if(a.kind==VbaValue::Kind::Null)return true;
    if(a.kind==VbaValue::Kind::Currency)return a.currencyUnits==b.currencyUnits;
    if(a.kind==VbaValue::Kind::Text)return a.text==b.text;
    return a.asNumber()==b.asNumber();
}
void verifyOmittedDefault(QSqlDatabase db,bool kassa) {
    auto dao=makeDaoDatabase(db);QSqlQuery q(db);
    const auto count=[&](const QString& name){assert(q.exec("SELECT count(*) FROM ["+name+"]")&&q.next());const auto value=q.value(0).toInt();q.finish();return value;};
    const QString table=kassa?"tblBuchungstyp":"33_tbl_ZutatenRezept";const auto original=count(table);
    const auto defaults=nativeTableLiteralDefaults(db,table);const QString primary=kassa?"BuTyp_ID":"ZutatenID";
    assert(db.transaction());auto rows=dao->member("OpenRecordset",{VbaValue::string(table.toStdString())}).object;
    rows->member("AddNew",{});
    const QStringList omitted=kassa?QStringList{"U_wirksam","Geldfluss","Warenfluss","EK","NegativBuchung","offen"}:QStringList{"Menge (g)"};
    const auto types=sqliteColumnTypes(db,table);
    for(const auto& name:omitted) {
        const auto key=name.toCaseFolded();assert(defaults.contains(key));
        if(kassa)assert(rows->member("Fields",{VbaValue::string(name.toStdString())}).object->member("DefaultValue",{}).asText().empty());
        const auto pending=rows->item(name.toStdString());assert(equalDefault(pending,qtFieldValue(defaults.value(key),types.value(key))));
        if(kassa)assert(!pending.truthy());
    }
    if(kassa) {
        assert(q.exec("SELECT count(*) FROM tblBuchungstyp WHERE Art='LA-TEST-308'")&&q.next()&&q.value(0).toInt()==0);q.finish();
        rows->assignItem("Art",VbaValue::string("LA-TEST-308"));
    }else{
        assert(q.exec("SELECT RezeptNr FROM [3_tbl_Rezepte] ORDER BY RezeptNr LIMIT 1")&&q.next());
        const auto recipe=q.value(0).toInt();q.finish();rows->assignItem("Rezept",VbaValue::longInteger(recipe));
    }
    rows->member("Update",{});rows->assign("Bookmark",rows->member("LastModified",{}));
    const auto key=rows->item(primary.toStdString()).asNumber();
    QStringList fields;for(const auto& name:omitted)fields.append("["+name+"]");
    assert(q.prepare("SELECT "+fields.join(',')+" FROM ["+table+"] WHERE ["+primary+"]=?"));q.addBindValue(static_cast<qlonglong>(key));assert(q.exec()&&q.next());
    for(int i=0;i<omitted.size();++i){const auto field=omitted[i].toCaseFolded();assert(equalDefault(qtFieldValue(q.value(i),types.value(field)),qtFieldValue(defaults.value(field),types.value(field))));}
    assert(!q.next());q.finish();rows->member("Close",{});assert(count(table)==original+1);assert(db.rollback());assert(count(table)==original);
    std::cout<<"Original omitted-field insert: source="<<(kassa?"Kassa":"Keks")<<"; verified defaults="<<omitted.size()<<"; rollback verified\n";
}
void verifyOriginalRecipeLookup(QSqlDatabase db) {
    AccessTableModel model(nullptr,db);model.setEditStrategy(QSqlTableModel::OnManualSubmit);
    model.setTable("33_tbl_ZutatenRezept");assert(model.select());
    const auto column=model.fieldIndex("Rezept");assert(column>=0);int row=-1;
    for(int r=0;r<model.rowCount();++r)if(!model.index(r,column).data(Qt::EditRole).isNull()){row=r;break;}assert(row>=0);
    const auto index=model.index(row,column);const auto lookup=model.lookupChoices(index);assert(lookup&&lookup->choices.size()>=2);
    // The source for the other original lookup is absent. Do not invent it.
    assert(!model.lookupChoices(model.index(row,model.fieldIndex("Zutat"))));
    const auto old=index.data(Qt::EditRole),pk=model.index(row,model.fieldIndex("ZutatenID")).data(Qt::EditRole);
    QSqlQuery q(db);assert(q.prepare("SELECT Rezeptname FROM [3_tbl_Rezepte] WHERE RezeptNr=?"));q.addBindValue(old);assert(q.exec()&&q.next());
    const auto originalCaption=q.value(0).toString();q.finish();assert(index.data().toString()==originalCaption);
    QTableView view;view.setModel(&model);AccessTableDelegate delegate(&view);view.setItemDelegate(&delegate);QStyleOptionViewItem option;
    auto* editor=dynamic_cast<NativeLookupCellEditor*>(delegate.createEditor(&view,option,index));assert(editor);delegate.setEditorData(editor,index);
    assert(!editor->changed()&&editor->currentIndex()>0&&editor->currentText()==originalCaption);
    int chosen=-1;for(int i=1;i<editor->count();++i)if(nativeReportLookupKey(editor->itemData(i))!=nativeReportLookupKey(old)){chosen=i;break;}assert(chosen>0);
    const auto newKey=editor->itemData(chosen);const auto caption=editor->itemText(chosen);editor->setCurrentIndex(chosen);assert(editor->changed());
    // Change the selected caption in the disposable native copy while the
    // old editor is open. The key must not be written from a stale choice.
    const auto rename=[&](const QString& name){QSqlQuery update(db);assert(update.prepare("UPDATE [3_tbl_Rezepte] SET Rezeptname=? WHERE RezeptNr=?"));update.addBindValue(name);update.addBindValue(newKey);assert(update.exec()&&update.numRowsAffected()==1);};
    rename("LA-TEST-311");
    assert(!commitNativeCellEditor(editor,index)&&editor->changed()&&nativeReportLookupKey(index.data(Qt::EditRole))==nativeReportLookupKey(old));
    rename(caption);
    assert(commitNativeCellEditor(editor,index)&&!editor->changed());
    assert(nativeReportLookupKey(index.data(Qt::EditRole))==nativeReportLookupKey(newKey)&&index.data().toString()==caption);
    assert(q.prepare("SELECT Rezept FROM [33_tbl_ZutatenRezept] WHERE ZutatenID=?"));q.addBindValue(pk);assert(q.exec()&&q.next()&&nativeReportLookupKey(q.value(0))==nativeReportLookupKey(old));q.finish();
    assert(model.submitTransactionally());assert(q.exec()&&q.next()&&nativeReportLookupKey(q.value(0))==nativeReportLookupKey(newKey));q.finish();
    delete editor;
    std::cout<<"Original Keks lookup: stored key, displayed caption, stale choice refusal and physical update verified\n";
}

void verifyOriginalArticleLookup(QSqlDatabase db) {
    AccessTableModel model(nullptr,db);model.setEditStrategy(QSqlTableModel::OnManualSubmit);
    model.setTable("tblSchaltflaecheArtikel");assert(model.select());
    const auto column=model.fieldIndex("ArtikelNr");assert(column>=0);int row=-1;
    for(int r=0;r<model.rowCount();++r)if(!model.index(r,column).data(Qt::EditRole).isNull()){row=r;break;}assert(row>=0);
    const auto index=model.index(row,column);const auto old=index.data(Qt::EditRole);
    const auto lookup=model.lookupChoices(index);assert(lookup&&lookup->visibleWidths.size()==2);
    // Compare every actual ordered source row through an independent physical
    // projection, not the lookup helper's translated SQL or display strings.
    QSqlQuery q(db);assert(q.exec("SELECT ArtikelNr,Bezeichnung,VKP FROM tblArtikel ORDER BY ArtikelNr"));int count=0;
    while(q.next()){
        assert(count<lookup->choices.size());const auto& choice=lookup->choices[count++];
        assert(nativeReportLookupKey(choice.key)==nativeReportLookupKey(q.value(0)));
        assert(choice.displayCells.size()==2&&choice.displayCells[0]==q.value(1).toString());
        if(q.value(2).isNull())assert(choice.displayCells[1].isEmpty()&&choice.witness[1]=="N:");
        else {const auto number=q.value(2).toDouble();assert(choice.displayCells[1]==QString::number(number,'g',15));
            assert(choice.witness[1]=="F:"+QString::number(std::bit_cast<quint64>(number),16));}
    }
    q.finish();assert(count==lookup->choices.size()&&count>1);
    const auto* original=lookup->choice(old);assert(original&&index.data().toString()==original->caption);
    QTableView view;view.setModel(&model);AccessTableDelegate delegate(&view);view.setItemDelegate(&delegate);QStyleOptionViewItem option;
    auto* editor=dynamic_cast<NativeLookupCellEditor*>(delegate.createEditor(&view,option,index));assert(editor);delegate.setEditorData(editor,index);
    assert(qobject_cast<QTableView*>(editor->view())&&editor->model()->columnCount()==2&&editor->count()==count+1);
    assert(!editor->changed()&&editor->currentIndex()>0&&editor->currentText()==original->caption);
    int selected=-1;for(int i=1;i<editor->count();++i)if(nativeReportLookupKey(editor->itemData(i))!=nativeReportLookupKey(old)&&lookup->choices[i-1].witness[1]!="N:"){selected=i;break;}assert(selected>0);
    const auto newKey=editor->itemData(selected);const auto choice=lookup->choices[selected-1];
    assert(editor->model()->index(selected,1).data().toString()==choice.displayCells[1]);
    editor->setCurrentIndex(selected);assert(editor->changed());
    assert(db.transaction());QSqlQuery change(db);assert(change.prepare("UPDATE tblArtikel SET VKP=VKP+1 WHERE ArtikelNr=?"));change.addBindValue(newKey);assert(change.exec()&&change.numRowsAffected()==1);change.finish();
    // The primary caption is unchanged; stale supplementary price must
    // nevertheless reject because the original raw numeric witness differs.
    assert(!commitNativeCellEditor(editor,index)&&editor->changed()&&nativeReportLookupKey(index.data(Qt::EditRole))==nativeReportLookupKey(old));
    assert(db.rollback());
    assert(commitNativeCellEditor(editor,index)&&!editor->changed());
    assert(nativeReportLookupKey(index.data(Qt::EditRole))==nativeReportLookupKey(newKey)&&index.data().toString()==choice.caption);
    model.revertRow(row);assert(nativeReportLookupKey(index.data(Qt::EditRole))==nativeReportLookupKey(old));
    delete editor;
    std::cout<<"Original Kassa article lookup: rows="<<count<<"; two visible columns; stale numeric witness refused; pending key reverted\n";
}

void verifyOriginalSalutationList(QSqlDatabase db,const QJsonObject& inventory) {
    QStringList expected;
    for(const auto& item:inventory.value("tables").toArray())if(item.toObject().value("name")=="tblAdressen") {
        for(const auto& field:item.toObject().value("fields").toArray())if(field.toObject().value("name")=="Anrede") {
            const auto source=field.toObject().value("properties").toObject().value("RowSource").toObject();
            assert(source.value("status")=="read");const auto raw=source.value("value").toString();
            // The observed original list has four simple unquoted entries.
            assert(!raw.contains('"'));for(const auto& value:raw.split(';')){assert(!value.trimmed().isEmpty());expected.append(value.trimmed());}
        }
    }
    assert(expected.size()==4);
    AccessTableModel model(nullptr,db);model.setEditStrategy(QSqlTableModel::OnManualSubmit);
    model.setTable("tblAdressen");assert(model.select()&&model.rowCount()>0);
    const auto index=model.index(0,model.fieldIndex("Anrede"));
    const auto old=index.data(Qt::EditRole),pk=model.index(0,model.fieldIndex("AdressenID_P")).data(Qt::EditRole);
    assert(!pk.isNull());
    const auto list=model.lookupChoices(index);assert(list&&list->allowFreeText&&list->choices.size()==expected.size());
    for(int row=0;row<expected.size();++row)assert(list->choices[row].key.toString()==expected[row]);
    QTableView view;view.setModel(&model);AccessTableDelegate delegate(&view);view.setItemDelegate(&delegate);QStyleOptionViewItem option;
    auto* editor=dynamic_cast<NativeLookupCellEditor*>(delegate.createEditor(&view,option,index));assert(editor&&editor->isEditable());
    delegate.setEditorData(editor,index);assert(!editor->changed()&&editor->count()==expected.size()+1);
    // Select a real listed key that differs from the original field value.
    int selected=1;while(selected<editor->count()&&nativeReportLookupKey(editor->itemData(selected))==nativeReportLookupKey(old))++selected;
    assert(selected<editor->count());editor->setCurrentIndex(selected);assert(commitNativeCellEditor(editor,index)&&!editor->changed());
    assert(index.data(Qt::EditRole).toString()==expected[selected-1]);
    // Free text must override any previous selected itemData; it is not
    // inserted into the value list or interpreted as a known selection.
    editor->lineEdit()->selectAll();QTest::keyClicks(editor->lineEdit(),"LA-TEST-313");
    assert(editor->changed()&&commitNativeCellEditor(editor,index)&&!editor->changed());
    assert(index.data(Qt::EditRole).toString()=="LA-TEST-313"&&index.data().toString()=="LA-TEST-313"&&editor->count()==expected.size()+1);
    // Explicit Null choice, then actual user typing/backspace yields an
    // explicitly empty string rather than accidentally restoring Null.
    editor->setCurrentIndex(0);assert(editor->changed()&&commitNativeCellEditor(editor,index));assert(index.data(Qt::EditRole).isNull());
    QTest::keyClicks(editor->lineEdit(),"x");QTest::keyClick(editor->lineEdit(),Qt::Key_Backspace);
    assert(editor->changed()&&commitNativeCellEditor(editor,index));
    assert(!index.data(Qt::EditRole).isNull()&&index.data(Qt::EditRole).toString().isEmpty());
    // Uncommitted changes do not alter the original physical native row.
    QSqlQuery q(db);assert(q.prepare("SELECT Anrede FROM tblAdressen WHERE AdressenID_P=?"));q.addBindValue(pk);assert(q.exec()&&q.next());
    assert(q.value(0).isNull()==old.isNull()&&q.value(0).toString()==old.toString());q.finish();
    model.revertRow(0);assert(index.data(Qt::EditRole).isNull()==old.isNull()&&index.data(Qt::EditRole).toString()==old.toString());
    delete editor;
    std::cout<<"Original Kassa Value List: four choices; free text; Null distinct from empty; pending changes reverted\n";
}

void verifyOriginalOpenNumericLookup(QSqlDatabase db) {
    // All invoice lookup keys are real physical keys, and the other original
    // A_R source still names the unavailable tblReKopf; never substitute it.
    {
        AccessTableModel invoices(nullptr,db);invoices.setEditStrategy(QSqlTableModel::OnManualSubmit);invoices.setTable("A_R");assert(invoices.select()&&invoices.rowCount()>0);
        const auto lookup=invoices.lookupChoices(invoices.index(0,invoices.fieldIndex("ReNr")));
        assert(lookup&&lookup->allowFreeText&&lookup->visibleWidths.size()==1);
        QSqlQuery q(db);assert(q.exec("SELECT ReNr FROM tblRechnungskopf"));QSet<QString> keys;
        while(q.next()){const auto k=nativeReportLookupKey(q.value(0));assert(k&&!keys.contains(*k));keys.insert(*k);}q.finish();
        assert(keys.size()==lookup->choices.size());for(const auto& choice:lookup->choices){const auto k=nativeReportLookupKey(choice.key);assert(k&&keys.contains(*k)&&choice.caption==choice.key.toString());}
        assert(!invoices.lookupChoices(invoices.index(0,invoices.fieldIndex("ArtikelNr"))));
        std::cout<<"Original Kassa invoice lookup: keys="<<keys.size()<<"; missing alternate source not substituted\n";
    }
    AccessTableModel model(nullptr,db);model.setEditStrategy(QSqlTableModel::OnManualSubmit);model.setTable("tblGeldeinlageGrund");assert(model.select()&&model.rowCount()>0);
    const auto index=model.index(0,model.fieldIndex("BuTyp"));const auto old=index.data(Qt::EditRole),pk=model.index(0,model.fieldIndex("ID")).data(Qt::EditRole);
    const auto lookup=model.lookupChoices(index);assert(lookup&&lookup->allowFreeText&&lookup->visibleWidths.size()==2);
    QSqlQuery q(db);assert(q.exec("SELECT BuTyp_ID,Art FROM tblBuchungstyp ORDER BY BuTyp_ID"));int count=0;
    while(q.next()){assert(count<lookup->choices.size());const auto& choice=lookup->choices[count++];
        assert(nativeReportLookupKey(choice.key)==nativeReportLookupKey(q.value(0))&&choice.displayCells==QStringList({q.value(0).toString(),q.value(1).toString()}));}
    q.finish();assert(count==15&&count==lookup->choices.size());
    QTableView view;view.setModel(&model);AccessTableDelegate delegate(&view);view.setItemDelegate(&delegate);QStyleOptionViewItem option;
    auto* editor=dynamic_cast<NativeLookupCellEditor*>(delegate.createEditor(&view,option,index));assert(editor&&editor->isEditable()&&editor->model()->columnCount()==2);
    delegate.setEditorData(editor,index);assert(!editor->changed());
    int selected=1;while(selected<editor->count()&&nativeReportLookupKey(editor->itemData(selected))==nativeReportLookupKey(old))++selected;assert(selected<editor->count());
    editor->setCurrentIndex(selected);const auto chosen=editor->currentData();assert(commitNativeCellEditor(editor,index)&&nativeReportLookupKey(index.data(Qt::EditRole))==nativeReportLookupKey(chosen));
    editor->lineEdit()->selectAll();QTest::keyClicks(editor->lineEdit(),"invalid");
    assert(editor->changed()&&!commitNativeCellEditor(editor,index)&&editor->lineEdit()->text()=="invalid"&&nativeReportLookupKey(index.data(Qt::EditRole))==nativeReportLookupKey(chosen));
    assert(!lookup->choice(QVariant(900001)));
    editor->lineEdit()->selectAll();QTest::keyClicks(editor->lineEdit(),"900001");
    assert(commitNativeCellEditor(editor,index)&&index.data(Qt::EditRole).toLongLong()==900001&&index.data().toString()=="900001");
    assert(editor->count()==16&&!editor->changed());
    assert(q.prepare("SELECT BuTyp FROM tblGeldeinlageGrund WHERE ID=?"));q.addBindValue(pk);assert(q.exec()&&q.next()&&q.value(0).isNull()==old.isNull()&&q.value(0).toString()==old.toString());q.finish();
    model.revertRow(0);assert(index.data(Qt::EditRole).isNull()==old.isNull()&&index.data(Qt::EditRole).toString()==old.toString());
    delete editor;std::cout<<"Original Kassa numeric lookup: 15 choices; invalid text refused; open numeric key buffered and reverted\n";
}

void verifyOriginalDecimalPlaces(QSqlDatabase db) {
    const auto oldLocale=QLocale();QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    AccessTableModel model(nullptr,db);model.setTable("tblTmpArtNrOP");assert(model.select());
    const auto c=model.fieldIndex("ArtNrOP");assert(c>=0);while(model.canFetchMore({}))model.fetchMore({});
    QSqlQuery q(db);assert(q.exec("SELECT count(*) FROM tblTmpArtNrOP")&&q.next());assert(model.rowCount()==q.value(0).toInt()&&model.rowCount()==1000);q.finish();
    int checked=0;for(int row=0;row<model.rowCount();++row) {
        const auto i=model.index(row,c);const auto raw=i.data(Qt::EditRole);if(raw.isNull())continue;
        bool ok=false;const auto number=raw.toLongLong(&ok);assert(ok);
        assert(i.data().toString()==QString::number(number));
        assert(model.formattedText(i)==QString::number(number));
        assert(model.clipboardText(i)==QString::number(number));++checked;
    }
    assert(checked>0);
    // General Number with original DecimalPlaces=0 must not inherit Fixed precision.
    AccessTableModel details(nullptr,db);details.setTable("tblRechnungenDetails");assert(details.select());
    const auto bon=details.fieldIndex("BonID");assert(bon>=0);int general=0;
    for(int row=0;row<details.rowCount();++row) {
        const auto i=details.index(row,bon);const auto raw=i.data(Qt::EditRole);if(raw.isNull())continue;
        bool ok=false;const auto value=raw.toDouble(&ok);assert(ok);
        assert(i.data().toString()==QString::fromStdString(formatAccessValue(VbaValue::numeric(value),"General Number",true).asText()));++general;
    }
    assert(general>0);QLocale::setDefault(oldLocale);
    std::cout<<"Original Kassa DecimalPlaces: Fixed verified on "<<checked<<" rows; General Number unchanged; edit/clipboard preserved\n";
}

}
void verifyOriginalTableDefaultInventory(QSqlDatabase db,const QString& mdb) {
    const auto sha=digest(mdb);const bool kassa=sha=="d9ff0f9d002b3ab59b3336a34e6c09d9c058d5b9b944b754259a78e277e77102";
    assert(kassa||sha=="04a0ce0a02ce410575aa4317f503964a35e522f24aa88bfe847b7fcbf7aeb01f");
    QFile inventory(QFileInfo(mdb).dir().filePath("access11-inventory.json"));assert(inventory.open(QIODevice::ReadOnly));
    const auto root=QJsonDocument::fromJson(inventory.readAll()).object();
    // These are actual declarations in the pinned handoff. The missing Keks
    // nutrient source is not reconstructed or executed.
    {
        QFile source(QFileInfo(mdb).dir().filePath(kassa?"bridge/objects/000025_form.txt":"bridge/objects/000001_form.txt"));assert(source.open(QIODevice::ReadOnly));
        const auto layout=parseAccessFormLayout(decodeVbaSource(source.readAll()));int found=0;
        for(const auto& item:layout.controls)if(item.type=="TextBox"&&item.format=="Fixed"&&item.decimalPlaces==(kassa?2:3)) {
            if(kassa)assert(item.name=="MengeInterim");else assert(item.name=="Eiweiß (g)"||item.name=="Fett (g)"||item.name=="Kohlenhydrate (g)"||item.name=="Kilokalorien (kcal)");++found;
        }
        assert(found==(kassa?1:4));std::cout<<"Original textbox precision: source="<<(kassa?"Kassa":"Keks")<<"; explicit Fixed controls="<<found<<"\n";
    }

    assert(root.value("access_version").toString().startsWith("11")&&root.value("format")=="linaccess-access11-inventory-v1"&&root.value("source_sha256").toString().toLatin1()==sha);
    {
        // Every original form is read from the exact selected Access 11
        // handoff, with its independent manifest byte hash. A missing
        // original nutrient table is not reconstructed by this metadata test.
        QDir bridge(QFileInfo(mdb).dir().filePath("bridge"));QFile manifest(bridge.filePath("manifest.json"));assert(manifest.open(QIODevice::ReadOnly));
        const auto info=QJsonDocument::fromJson(manifest.readAll()).object();
        assert(info["access"].toObject()["version"].toString()=="11.0"&&info["source"].toObject()["sha256"].toString().toLatin1().toLower()==sha);
        QMap<QString,QSet<QString>> expected,observed;
        if(kassa)expected.insert("ufrm_tblSF_GF",{"EAN","Bezeichnung"});
        else {expected.insert("2_frm_Nährwerte_Eingabe_Neu",{"Lebensmittel (100g)"});expected.insert("3_frm_Rezepte",{"Anleitung","Anmerkungen","Anleitung1"});}
        int forms=0,controls=0;
        for(const auto& item:info["objects"].toArray()) {
            const auto entry=item.toObject();if(entry["kind"].toString()!="form")continue;
            const QString name=entry["name"].toString();QFile file(bridge.filePath(entry["file"].toString()));assert(file.open(QIODevice::ReadOnly));const auto bytes=file.readAll();
            assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==entry["sha256"].toString().toLatin1().toLower());
            const auto layout=parseAccessFormLayout(decodeVbaSource(bytes));++forms;
            for(const auto& control:layout.controls)if(control.enterKeyBehavior){assert(control.type=="TextBox"&&!control.controlSource.isEmpty());observed[name].insert(control.name);++controls;}
        }
        assert(forms==(kassa?47:4)&&controls==(kassa?2:4)&&observed==expected);
        std::cout<<"Original EnterKeyBehavior: source="<<(kassa?"Kassa":"Keks")<<"; forms="<<forms<<"; enabled text controls="<<controls<<"\n";
    }
    // Access11 inventory does not include InputMask. Independently read the
    // physical Jet4 field property on the exact same pinned MDB, without
    // claiming a Windows DAO reference for its Type/Inherited semantics.
    const auto path=QFile::encodeName(mdb);
    std::unique_ptr<MdbHandle,decltype(&mdb_close)> raw(mdb_open(path.constData(),MDB_NOFLAGS),&mdb_close);
    assert(raw&&raw->f->jet_version==MDB_VER_JET4);
    int observedMasks=0,absentMasks=0;
    QSet<int> explicitKeyTypes,absentKeyTypes;bool implicitKeyRefused=false;
    auto dao=makeDaoDatabase(db);int tables=0,fields=0,explicitDefaults=0,empty=0,unavailableEmpty=0,implicitBoolean=0,requiredCount=0,zeroCount=0;QMap<QString,int> presentationCounts;
    for(const auto& item:root.value("tables").toArray()){
        const auto t=item.toObject();assert(!t.value("linked").toBool());++tables;const auto name=t.value("name").toString();
        auto table=dao->member("TableDefs",{VbaValue::string(name.toStdString())}).object;
        auto rawName=name.toUtf8();
        std::unique_ptr<MdbTableDef,decltype(&mdb_free_tabledef)> rawTable(
            mdb_read_table_by_name(raw.get(),rawName.data(),MDB_TABLE),&mdb_free_tabledef);
        assert(rawTable&&mdb_read_columns(rawTable.get())&&rawTable->columns);
        QMap<QString,QString> originalMasks;QSet<QString> rawNames;
        for(unsigned i=0;i<rawTable->columns->len;++i) {
            const auto* column=static_cast<MdbColumn*>(g_ptr_array_index(rawTable->columns,i));
            const auto rawField=QString::fromUtf8(column->name);
            assert(!rawNames.contains(rawField));rawNames.insert(rawField);
            if(const auto* mask=mdb_col_get_prop(column,"InputMask"))
                originalMasks.insert(rawField,QString::fromUtf8(mask));
        }
        assert(rawNames.size()==t.value("fields").toArray().size());
        const auto types=sqliteColumnTypes(db,name);const auto defaults=nativeTableLiteralDefaults(db,name);
        QStringList columns;for(const auto& fitem:t.value("fields").toArray())columns.append(fitem.toObject().value("name").toString());
        // Capture the declared metadata independently of a current row,
        // exactly as a physically bound, possibly empty form does.
        auto frozen=makeDaoSnapshot(db,columns,types,{}, {},name);
        auto clone=frozen->member("Clone",{}).object;
        for(const auto& fitem:t.value("fields").toArray()){
            const auto f=fitem.toObject();++fields;const auto fieldName=f.value("name").toString(),key=fieldName.toCaseFolded();const int type=f.value("type").toInt();
            const auto property=f.value("properties").toObject().value("DefaultValue").toObject();
            assert(property.value("status")=="read"&&property.value("value").isString());
            const auto source=property.value("value").toString();auto field=table->member("Fields",{VbaValue::string(fieldName.toStdString())}).object;
            auto held=frozen->member("Fields",{VbaValue::string(fieldName.toStdString())}).object;
            auto independent=clone->member("Fields",{VbaValue::string(fieldName.toStdString())}).object;
            assert(held->member("Name",{}).asText()==fieldName.toStdString()&&held->member("SourceField",{}).asText()==fieldName.toStdString()&&held->member("SourceTable",{}).asText()==name.toStdString());
            assert(held->member("Type",{}).asNumber()==type&&held->member("Size",{}).asNumber()==f.value("size").toInt()&&held->member("DefaultValue",{}).asText()==source.toStdString());
            assert(independent->member("SourceField",{}).asText()==fieldName.toStdString()&&independent->member("DefaultValue",{}).asText()==source.toStdString());
            assert(!held->member("DataUpdatable",{}).truthy());
            int unsupported=0;try{(void)held->member("ValidationRule",{});}catch(const VbaRuntimeError& error){unsupported=error.number;}assert(unsupported==3251);
            const auto checkedBoolean=[&](const char* propertyName) {
                const auto p=f.value("properties").toObject().value(propertyName).toObject();
                const auto value=p.value("value");assert(p.value("status")=="read" && (value.isBool() || value=="True" || value=="False"));
                const auto actual=field->member(propertyName,{});
                assert(actual.kind==VbaValue::Kind::Boolean && actual.truthy()==(value.isBool()?value.toBool():value=="True"));
                const auto snapshotProperty=held->member(propertyName,{});
                assert(snapshotProperty.kind==VbaValue::Kind::Boolean&&snapshotProperty.truthy()==actual.truthy());
            };
            checkedBoolean("Required");++requiredCount;
            if(type==10||type==12){checkedBoolean("AllowZeroLength");++zeroCount;}
            assert(rawNames.contains(fieldName));
            const auto maskName=VbaValue::string("InputMask");
            if(originalMasks.contains(fieldName)) {
                ++observedMasks;
                for(const auto& owner:{field,held,independent}) {
                    auto mask=owner->member("Properties",{maskName}).object;
                    assert(mask->member("Name",{}).asText()=="InputMask");
                    assert(mask->scalarValue().asText()==originalMasks.value(fieldName).toStdString());
                    int denied=0;try{mask->assign("Value",VbaValue::string("000"));}catch(const VbaRuntimeError& error){denied=error.number;}assert(denied==383);
                    denied=0;try{(void)mask->member("Type",{});}catch(const VbaRuntimeError& error){denied=error.number;}assert(denied==3251);
                }
            } else {
                ++absentMasks;
                for(const auto& owner:{field,held,independent}) {
                    int missing=0;try{(void)owner->member("Properties",{maskName});}catch(const VbaRuntimeError& error){missing=error.number;}assert(missing==3270);
                }
            }
            const auto inventoryFields=f.value("properties").toObject();
            for(auto it=accessFieldPresentationNames().cbegin();it!=accessFieldPresentationNames().cend();++it) {
                const auto p=inventoryFields.value(it.value()).toObject();
                if(p.value("status")!="read")continue;
                auto property=field->member("Properties",{VbaValue::string(it.value().toStdString())}).object;
                assert(property->member("Name",{}).asText()==it.value().toStdString());
                const auto value=property->member("Value",{});
                auto captured=held->member("Properties",{VbaValue::string(it.value().toStdString())}).object;
                auto cloned=independent->member("Properties",{VbaValue::string(it.value().toStdString())}).object;
                assert(captured->member("Name",{}).asText()==it.value().toStdString());
                assert(equalDefault(captured->scalarValue(),value)&&equalDefault(cloned->scalarValue(),value));
                int readonly=0;try{captured->assign("Value",value);}catch(const VbaRuntimeError& error){readonly=error.number;}assert(readonly==383);
                const auto expected=p.value("value");
                if(accessFieldPresentationText(it.key()))assert(value.kind==VbaValue::Kind::Text&&value.asText()==expected.toString().toStdString());
                else if(accessFieldPresentationBoolean(it.key()))assert(value.kind==VbaValue::Kind::Boolean&&value.truthy()==(expected.isBool()?expected.toBool():expected=="True"));
                else {bool ok=false;const auto n=expected.toVariant().toString().toInt(&ok);assert(ok&&value.kind==VbaValue::Kind::Number&&value.asNumber()==n);}
                ++presentationCounts[it.key()];
            }
            if(source.isEmpty()) {
                try{assert(field->member("DefaultValue",{}).asText().empty());++empty;}
                catch(const VbaRuntimeError& error){assert(error.number==3251);++unavailableEmpty;}
                if(type==1&&defaults.contains(key)){assert(!qtFieldValue(defaults.value(key),types.value(key)).truthy());++implicitBoolean;}
                if(!absentKeyTypes.contains(type)||(type==1&&defaults.contains(key)&&!implicitKeyRefused)) {
                    assert(!nativeTableExplicitFieldDefault(db,name,fieldName));absentKeyTypes.insert(type);
                    if(type==1&&defaults.contains(key))implicitKeyRefused=true;
                }
            } else {
                ++explicitDefaults;
                assert(QString::fromStdString(field->member("DefaultValue",{}).asText())==source);
                assert(defaults.contains(key));
                assert(equalDefault(expectedDefault(db,source,type),qtFieldValue(defaults.value(key),types.value(key))));
                if(!explicitKeyTypes.contains(type)) {
                    const auto value=nativeTableExplicitFieldDefault(db,name,fieldName);assert(value.has_value());
                    assert(equalDefault(expectedDefault(db,source,type),qtFieldValue(*value,types.value(key))));explicitKeyTypes.insert(type);
                }
            }
        }
    }
    assert(tables==(kassa?29:2)&&fields==(kassa?316:9)&&explicitDefaults==(kassa?81:1));
    assert(implicitBoolean==(kassa?15:0)&&unavailableEmpty==0&&empty==fields-explicitDefaults);
    assert(!explicitKeyTypes.isEmpty()&&!absentKeyTypes.isEmpty()&&implicitKeyRefused==kassa);
    std::cout<<"Original explicit field defaults: source="<<(kassa?"Kassa":"Keks")<<"; typed="<<explicitKeyTypes.size()<<"; absent="<<absentKeyTypes.size()<<"; implicit-boolean-refused="<<(implicitKeyRefused?1:0)<<"\n";
    std::cout<<"Original table defaults: source="<<(kassa?"Kassa":"Keks")<<"; tables="<<tables<<"; fields="<<fields<<"; explicit="<<explicitDefaults<<"; empty="<<empty<<"; empty-unavailable="<<unavailableEmpty<<"; implicit-boolean="<<implicitBoolean<<"\n";
    std::cout<<"Original form snapshot field metadata: source="<<(kassa?"Kassa":"Keks")<<"; verified fields="<<fields<<"; unsupported validation refused\n";
    assert(requiredCount==fields&&zeroCount==(kassa?60:3));
    assert(observedMasks==(kassa?1:0)&&absentMasks==fields-observedMasks);
    std::cout<<"Original physical Jet4 InputMask: source="<<(kassa?"Kassa":"Keks")<<"; present="<<observedMasks<<"; absent="<<absentMasks<<"\n";
    if(kassa) {
        const auto inherited=nativeInheritedBoundDateMasks(db,"tblPersonal");
        assert(inherited.size()==1&&inherited.value("geburtsdatum")=="99/99/00;0");
        const auto generated=nativeStoredForm("original date mask inherited design",QJsonObject{
            {"table","tblPersonal"},{"fields",QJsonArray{"Geburtsdatum"}},
            {"field_formats",QJsonObject{{"geburtsdatum","Short Date"}}},
            {"field_options",QJsonObject{{"geburtsdatum",QJsonObject{{"input_mask",inherited.value("geburtsdatum")}}}}}},db);
        const auto controlLayout=parseAccessFormLayout(decodeVbaSource(generated.layout));
        bool inheritedControl=false;
        for(const auto& control:controlLayout.controls)if(control.name=="Geburtsdatum") {
            assert(control.type=="TextBox"&&control.inputMask=="99/99/00;0"&&control.format=="Short Date");inheritedControl=true;
        }
        assert(inheritedControl);
        std::cout<<"Original Geburtsdatum: witnessed field InputMask copied into newly authored bound DateTime control\n";
        // This is the actual DateTime field with the observed InputMask.
        // Regional date entry is tested independently of mask enforcement;
        // the original value remains untouched after cancelling the edit.
        const auto previousLocale=QLocale();QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
        AccessTableModel model(nullptr,db);model.setEditStrategy(QSqlTableModel::OnManualSubmit);
        model.setTable("tblPersonal");assert(model.select()&&model.rowCount()==5);
        const auto index=model.index(0,model.fieldIndex("Geburtsdatum"));assert(index.isValid()&&index.flags().testFlag(Qt::ItemIsEditable));
        const auto original=index.data(Qt::EditRole);
        QSqlQuery check(db);assert(check.exec("SELECT count(*) FROM tblPersonal WHERE Geburtsdatum='2024-02-29 00:00:00'")&&check.next());const auto before=check.value(0);check.finish();
        assert(model.setData(index,"29.2.24",Qt::EditRole)&&index.data(Qt::EditRole).toString()=="2024-02-29 00:00:00");
        assert(!model.setData(index,"29.2.23",Qt::EditRole)&&index.data(Qt::EditRole).toString()=="2024-02-29 00:00:00");
        assert(check.exec("SELECT count(*) FROM tblPersonal WHERE Geburtsdatum='2024-02-29 00:00:00'")&&check.next()&&check.value(0)==before);check.finish();
        model.revertRow(0);assert(index.data(Qt::EditRole)==original);
        assert(model.hasOriginalShortDateMask(index));
        QTableView view;view.setModel(&model);AccessTableDelegate delegate(&view);view.setItemDelegate(&delegate);
        QStyleOptionViewItem option;
        const auto makeEditor=[&]{
            auto* editor=dynamic_cast<NativeShortDateMaskEditor*>(delegate.createEditor(&view,option,index));
            assert(editor);delegate.setEditorData(editor,index);return editor;
        };
        // Open a pending date outside the two-digit pivot, with nonzero time.
        // Simply displaying its two-digit date must not rewrite either part.
        assert(model.setData(index,"1901-01-02 12:34:56",Qt::EditRole));
        auto* editor=makeEditor();
        assert(editor->text()=="02.01.01"&&!nativeCellEditorChanged(editor,index));
        assert(commitNativeCellEditor(editor,index)&&index.data(Qt::EditRole).toString()=="1901-01-02 12:34:56");
        const auto type=[&](const QString& text){editor->selectAll();QTest::keyClicks(editor,text);};
        type("29.2.24");assert(editor->text()=="29.2.24"&&editor->hasAcceptableInput());
        assert(commitNativeCellEditor(editor,index)&&index.data(Qt::EditRole).toString()=="2024-02-29 00:00:00");
        const auto initial=editor->text();
        editor->selectAll();editor->insert("29.2.2024");assert(editor->text()==initial&&!nativeCellEditorChanged(editor,index));
        type("29.2.23");assert(editor->text()=="29.2.23"&&!commitNativeCellEditor(editor,index));
        assert(index.data(Qt::EditRole).toString()=="2024-02-29 00:00:00");
        type("1.2.2");assert(!editor->hasAcceptableInput()&&!commitNativeCellEditor(editor,index));
        assert(index.data(Qt::EditRole).toString()=="2024-02-29 00:00:00");
        editor->selectAll();QTest::keyClick(editor,Qt::Key_Backspace);
        assert(editor->text().isEmpty()&&editor->hasAcceptableInput()&&commitNativeCellEditor(editor,index)&&index.data(Qt::EditRole).isNull());
        delete editor;
        // The same declared mask uses the active numeric regional order.
        QLocale::setDefault(QLocale(QLocale::English,QLocale::UnitedStates));
        editor=makeEditor();type("2/29/24");assert(editor->text()=="2/29/24"&&commitNativeCellEditor(editor,index));
        assert(index.data(Qt::EditRole).toString()=="2024-02-29 00:00:00");
        type("29/2/24");assert(!commitNativeCellEditor(editor,index));
        // A metadata/row transition while the editor is open cannot
        // silently apply its old draft to a different edit value.
        type("1/1/30");assert(model.setData(index,"2000-01-01",Qt::EditRole));
        assert(!commitNativeCellEditor(editor,index)&&index.data(Qt::EditRole).toString()=="2000-01-01 00:00:00");
        delete editor;editor=makeEditor();
        const auto todayBefore=QDate::currentDate().toString(Qt::ISODate)+" 00:00:00";
        QKeyEvent dateKey(QEvent::KeyPress,Qt::Key_Semicolon,Qt::ControlModifier);
        assert(delegate.eventFilter(editor,&dateKey));
        const auto todayAfter=QDate::currentDate().toString(Qt::ISODate)+" 00:00:00";
        assert(index.data(Qt::EditRole).toString()==todayBefore||index.data(Qt::EditRole).toString()==todayAfter);
        assert(!nativeCellEditorChanged(editor,index));
        delete editor;model.revertRow(0);assert(index.data(Qt::EditRole)==original);
        assert(check.exec("SELECT count(*) FROM tblPersonal WHERE Geburtsdatum='2024-02-29 00:00:00'")&&check.next()&&check.value(0)==before);check.finish();
        QLocale::setDefault(previousLocale);
        std::cout<<"Original DateTime field numeric Short Date and bounded mask editor: unchanged time/century, keyboard input, partial/invalid and paste refusal, Null and cancelled edit verified\n";
    }
    assert(presentationCounts.value("displaycontrol")==(kassa?189:7)&&presentationCounts.value("decimalplaces")==(kassa?161:4));
    for(const auto& key:{QString("rowsourcetype"),QString("rowsource"),QString("boundcolumn"),QString("columncount"),QString("columnheads"),QString("limittolist")})
        assert(presentationCounts.value(key)==(kassa?14:2));
    assert(presentationCounts.value("columnwidths")==(kassa?13:2));
    int presentationTotal=0;for(auto n:presentationCounts)presentationTotal+=n;
    std::cout<<"Original field presentation: source="<<(kassa?"Kassa":"Keks")<<"; properties="<<presentationTotal<<"; lookup-fields="<<presentationCounts.value("rowsource")<<"\n";
    if(!kassa) {
        auto table=dao->member("TableDefs",{VbaValue::string("33_tbl_ZutatenRezept")}).object;
        auto fields=table->member("Fields",{}).object;
        auto missingField=table->member("Fields",{VbaValue::string("Menge (g)")}).object;
        const auto refuse=[](const auto& operation,int expected){int error=0;try{operation();}catch(const VbaRuntimeError& e){error=e.number;}assert(error==expected);};
        refuse([&]{missingField->member("Properties",{VbaValue::string("RowSource")});},3270);
        // Both actual Keks lookup fields expose their original values, also
        // via a direct Recordset field, without interpreting the SQL.
        auto records=dao->member("OpenRecordset",{VbaValue::string("33_tbl_ZutatenRezept")}).object;
        auto field=fields->member("Item",{VbaValue::string("Rezept")}).object;
        auto property=field->member("Properties",{VbaValue::string("RowSource")}).object;
        auto rf=records->member("Fields",{VbaValue::string("Rezept")}).object;
        auto rp=rf->member("Properties",{VbaValue::string("RowSource")}).object;
        assert(rp->scalarValue().asText()==property->scalarValue().asText());
        refuse([&]{property->assign("Value",VbaValue::string("SELECT 1"));},383);
        refuse([&]{field->member("Properties",{}).object->member("Delete",{VbaValue::string("RowSource")});},383);
        refuse([&]{property->member("Type",{});},3251);
        records->member("Close",{});
        refuse([&]{rp->scalarValue();},3420);
    }

    std::cout<<"Original field constraints: source="<<(kassa?"Kassa":"Keks")<<"; required="<<requiredCount<<"; allow-zero-length="<<zeroCount<<"\n";
    if(kassa) {
        QSqlQuery q(db);assert(q.exec("SELECT count(*) FROM Konvertierungsfehler")&&q.next());const auto before=q.value(0).toInt();q.finish();
        assert(db.transaction());
        const auto execute=[&](const char* statement,int want) {
            int error=0;try{dao->member("Execute",{VbaValue::string(statement)});}catch(const VbaRuntimeError& e){error=e.number;}assert(error==want);
        };
        execute("INSERT INTO Konvertierungsfehler (Objektname) VALUES ('')",3315);
        execute("INSERT INTO Konvertierungsfehler (Fehlerbeschreibung) VALUES ('')",3315);
        execute("INSERT INTO Konvertierungsfehler (Objektname,Fehlerbeschreibung) VALUES (NULL,'LA-TEST-309')",0);
        assert(q.exec("SELECT count(*) FROM Konvertierungsfehler")&&q.next()&&q.value(0).toInt()==before+1);q.finish();assert(db.rollback());
        assert(q.exec("SELECT count(*) FROM Konvertierungsfehler")&&q.next()&&q.value(0).toInt()==before);q.finish();
        std::cout<<"Original absent text constraints: two empty strings refused, Null accepted, rollback verified\n";
    }
    verifyOmittedDefault(db,kassa);
    if(kassa){verifyOriginalArticleLookup(db);verifyOriginalSalutationList(db,root);verifyOriginalOpenNumericLookup(db);verifyOriginalDecimalPlaces(db);}
    assert(digest(mdb)==sha);
}
void testOriginalTableDefaultsOnly(const QString& mdb) {
    QTemporaryDir temporary;assert(temporary.isValid());auto db=QSqlDatabase::addDatabase("QSQLITE","original-table-defaults");db.setDatabaseName(temporary.filePath("copy.linaccess"));assert(db.open());
    QSqlQuery query(db);assert(query.exec("CREATE TABLE _la_import_log(source_file,kind,name,status,details)"));
    const int count=importAccessDatabase(db,mdb);assert(count==2||count==29);
    verifyOriginalTableDefaultInventory(db,mdb);
    if(count==2) {
        // A claimed absence on a field with a real source literal must
        // reject before a new imported table or default can be fabricated.
        const auto sourceTable=QString("33_tbl_ZutatenRezept");
        auto schema=parseMdbSchema(AccessCatalog(mdb).tableSchema(sourceTable));
        auto root=QJsonDocument::fromJson(schema.sourceIndexMetadata).object();
        auto properties=root.value("field_properties").toArray();bool found=false;
        for(int i=0;i<properties.size();++i) {
            auto field=properties[i].toObject();
            if(field.value("name")=="Menge (g)") {
                assert(!field.contains("default_absent"));field.insert("default_absent",true);properties[i]=field;found=true;
            }
        }
        assert(found);root.insert("field_properties",properties);schema.sourceIndexMetadata=QJsonDocument(root).toJson(QJsonDocument::Compact);
        const auto csv=AccessCatalog::exportTable(mdb,sourceTable,true);
        const auto rows=parseCsvDetailed(std::string_view(csv.constData(),static_cast<size_t>(csv.size())));
        bool refused=false;try{importAccessTable(db,mdb,"TamperedDefault",schema,rows,AccessBinaryEncoding::MdbToolsHex,AccessFloatingSource::NativeMdbBits);}
        catch(const std::exception& error){refused=QString::fromUtf8(error.what()).contains("Jet4-Standardwert-Quellnachweis widerspricht");}
        assert(refused&&!db.tables().contains("TamperedDefault"));
        // Removing the actual explicit Required or AllowZeroLength flag
        // does not turn it into a verified absent source property.
        for(const auto& lane:{QString("required"),QString("allow_zero_length")}) {
            auto guardSchema=parseMdbSchema(AccessCatalog(mdb).tableSchema(sourceTable));
            auto guardRoot=QJsonDocument::fromJson(guardSchema.sourceIndexMetadata).object();
            auto guardFields=guardRoot.value("field_properties").toArray();bool changed=false;
            const auto absent=lane+"_absent";
            for(int i=0;i<guardFields.size();++i) {
                auto entry=guardFields[i].toObject();
                if(entry.value("name")=="Einheit") {
                    assert(entry.value(lane).isBool()&&!entry.contains(absent));
                    entry.remove(lane);entry.insert(absent,true);guardFields[i]=entry;changed=true;
                }
            }
            assert(changed);guardRoot.insert("field_properties",guardFields);guardSchema.sourceIndexMetadata=QJsonDocument(guardRoot).toJson(QJsonDocument::Compact);
            bool rejected=false;try{importAccessTable(db,mdb,"TamperedConstraint",guardSchema,rows,AccessBinaryEncoding::MdbToolsHex,AccessFloatingSource::NativeMdbBits);}
            catch(const std::exception& error){rejected=QString::fromUtf8(error.what()).contains("Jet4-Feldeigenschaft-Quellnachweis widerspricht");}
            assert(rejected&&!db.tables().contains("TamperedConstraint"));
        }
        auto lookupSchema=parseMdbSchema(AccessCatalog(mdb).tableSchema(sourceTable));
        auto lookupRoot=QJsonDocument::fromJson(lookupSchema.sourceIndexMetadata).object();
        auto lookupFields=lookupRoot.value("field_properties").toArray();bool lookupChanged=false;
        for(int i=0;i<lookupFields.size();++i) {
            auto entry=lookupFields[i].toObject();
            if(entry.value("name")=="Rezept") {
                auto p=entry.value("presentation").toObject();assert(p.value("rowsource").isString());
                p.insert("rowsource","SELECT 1");entry.insert("presentation",p);lookupFields[i]=entry;lookupChanged=true;
            }
        }
        assert(lookupChanged);lookupRoot.insert("field_properties",lookupFields);lookupSchema.sourceIndexMetadata=QJsonDocument(lookupRoot).toJson(QJsonDocument::Compact);
        bool rejected=false;try{importAccessTable(db,mdb,"TamperedLookup",lookupSchema,rows,AccessBinaryEncoding::MdbToolsHex,AccessFloatingSource::NativeMdbBits);}
        catch(const std::exception& error){rejected=QString::fromUtf8(error.what()).contains("Jet4-Feldanzeige-Quellnachweis widerspricht");}
        assert(rejected&&!db.tables().contains("TamperedLookup"));
        // Forging a physically absent InputMask on the real source must
        // fail, even if the caller supplies the new proof flag.
        auto maskSchema=parseMdbSchema(AccessCatalog(mdb).tableSchema(sourceTable));
        auto maskRoot=QJsonDocument::fromJson(maskSchema.sourceIndexMetadata).object();
        auto maskFields=maskRoot.value("field_properties").toArray();bool maskChanged=false;
        for(int i=0;i<maskFields.size();++i) {
            auto entry=maskFields[i].toObject();
            if(entry.value("name")=="Einheit") {
                auto p=entry.value("presentation").toObject();
                assert(entry.value("input_mask_proven")==true&&!p.contains("inputmask"));
                p.insert("inputmask","000");entry.insert("presentation",p);maskFields[i]=entry;maskChanged=true;
            }
        }
        assert(maskChanged);maskRoot.insert("field_properties",maskFields);maskSchema.sourceIndexMetadata=QJsonDocument(maskRoot).toJson(QJsonDocument::Compact);
        rejected=false;try{importAccessTable(db,mdb,"TamperedMask",maskSchema,rows,AccessBinaryEncoding::MdbToolsHex,AccessFloatingSource::NativeMdbBits);}
        catch(const std::exception& error){rejected=QString::fromUtf8(error.what()).contains("Jet4-Feldanzeige-Quellnachweis widerspricht");}
        assert(rejected&&!db.tables().contains("TamperedMask"));
        // An older native file cannot prove that a mask was absent.
        QSqlQuery metadata(db);
        assert(metadata.prepare("SELECT definition FROM _la_table_schema WHERE table_name=?"));metadata.addBindValue(sourceTable);assert(metadata.exec()&&metadata.next());
        const auto initial=QJsonDocument::fromJson(metadata.value(0).toByteArray()).array();assert(!metadata.next());metadata.finish();
        for(bool forged:{false,true}) {
            auto legacy=initial;bool edited=false;
            for(int i=0;i<legacy.size();++i) {
                auto entry=legacy[i].toObject();
                if(entry.value("name")!="Einheit")continue;
                assert(entry.value("source_input_mask_proven")==true);entry.remove("source_input_mask_proven");
                if(forged) {
                    auto p=entry.value("source_presentation").toObject();p.insert("inputmask","000");entry.insert("source_presentation",p);
                }
                legacy[i]=entry;edited=true;
            }
            assert(edited&&db.transaction());assert(metadata.prepare("UPDATE _la_table_schema SET definition=? WHERE table_name=?"));
            metadata.addBindValue(QJsonDocument(legacy).toJson(QJsonDocument::Compact));metadata.addBindValue(sourceTable);
            assert(metadata.exec()&&metadata.numRowsAffected()==1);metadata.finish();
            int errorNumber=0;try {
                auto dao=makeDaoDatabase(db);
                auto field=dao->member("TableDefs",{VbaValue::string(sourceTable.toStdString())}).object->member("Fields",{VbaValue::string("Einheit")}).object;
                // Other known properties remain available for an old file.
                if(!forged)assert(field->member("Name",{}).asText()=="Einheit");
                (void)field->member("Properties",{VbaValue::string("InputMask")});
            }catch(const VbaRuntimeError& error){errorNumber=error.number;}
            assert(errorNumber==3251&&db.rollback());
        }
        verifyOriginalRecipeLookup(db);

    }
}
