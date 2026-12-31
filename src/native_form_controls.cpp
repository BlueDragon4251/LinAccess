#include "native_control_lock.hpp"
#include "native_form_controls.hpp"
#include "access_form_import.hpp"
#include "native_form_control_metadata.hpp"
#include "native_form_events.hpp"
#include "native_column_widths.hpp"
#include "native_row_source_callback.hpp"
#include "native_control_default.hpp"
#include <QDialog>
#include <QDialogButtonBox>
#include <QComboBox>
#include <QCheckBox>
#include <QFontDialog>
#include <QColorDialog>
#include <QApplication>
#include <QPersistentModelIndex>
#include <QSpinBox>
#include <QLineEdit>
#include <QRect>
#include <QStyledItemDelegate>
#include <QGroupBox>
#include <QSignalBlocker>
#include <functional>
#include <memory>
#include <QTableWidget>
#include <QHeaderView>
#include <QPushButton>
#include <QLabel>
#include <QVBoxLayout>
#include <QHBoxLayout>
#include <QRegularExpression>
#include <cmath>
#include <limits>
namespace linaccess {
using namespace native_form_control_metadata;
namespace {
class ControlPropertyDelegate final:public QStyledItemDelegate {
public:
    using QStyledItemDelegate::QStyledItemDelegate;
    QWidget* createEditor(QWidget* parent,const QStyleOptionViewItem& options,const QModelIndex& index) const override {
        auto* editor=QStyledItemDelegate::createEditor(parent,options,index);
        if(auto* text=qobject_cast<QLineEdit*>(editor)) text->setMaxLength(65536);
        return editor;
    }
};
}
bool editNativeFormControls(QWidget* parent,QJsonArray& controls,const QStringList& fields,const QStringList& schema,const QString& formName,QSqlDatabase database,const QMap<QString,QString>& schemaTypes) {
    (void)nativeFormControls(controls,fields,schema,{},formName,database,schemaTypes);
    QDialog dialog(parent);dialog.setObjectName("native-form-controls-editor");dialog.setWindowTitle("Steuerelemente");dialog.resize(1080,620);
    auto* layout=new QVBoxLayout(&dialog);auto* help=new QLabel("Eigene Steuerelemente anlegen. Position und Größe in Twips. Beschriftungen für Label, Schaltfläche und Checkbox; andere Eingabefelder erhalten bei Bedarf ein separates Label. Spaltenbreiten: Twips oder cm/mm/in/pt, mit Semikolon getrennt; 0 blendet eine Spalte aus. Gebundene Spalte: 1-basiert, 0 für Zeilennummer. Standardwerte: Zahlen, Wahrheitswerte, Null, Text in doppelten Anführungszeichen, Date(), Now(), Time() sowie DateSerial/TimeSerial mit drei ganzen Zahlen und reine Ausdrücke wie =1+1 oder =[VorherigesFeld] (früherer Tabindex im selben Formular). Eingabemaske: leer, Password, Pflichtziffern 0 mit optionalen Endziffern 9 (z. B. 0000 oder 00099, unformatierte Textfelder) oder 99/99/00;0 auf einem gebundenen Datumsfeld. Registerkarten: Tab anlegen, Page mit Tab-Namen im Container, weitere Felder mit Page-Namen. Seiten und Felder müssen geometrisch im Container liegen. Tab-Stil: 0 Registerkarten, 1 Schaltflächen, 2 ohne Registerleiste. Leeres Klickereignis verwendet eine vorhandene VBA-Prozedur automatisch.",&dialog);help->setWordWrap(true);layout->addWidget(help);
    QObject stateConnections; // Disconnect before stack callbacks and child widgets are destroyed.
    auto refreshStates=std::make_shared<std::function<void()>>();
    auto refreshStyle=std::make_shared<std::function<void()>>();
    auto* grid=new QTableWidget(0,keys.size(),&dialog);grid->setObjectName("native-form-controls-grid");grid->setItemDelegate(new ControlPropertyDelegate(grid));grid->setHorizontalHeaderLabels({"Typ","Name","Beschriftung","Steuerelementinhalt","Links","Oben","Breite","Höhe","Herkunftsart","Datensatzherkunft","Beim Klicken","Spaltenanzahl","Gebundene Spalte","Spaltenbreiten","Standardwert","Format","Eingabemaske","Unterformular (Formularname)","Hauptfelder (; getrennt)","Kindfelder (; getrennt)","Verknüpfte Zeilen ändern","Verknüpfte Zeilen hinzufügen","Verknüpfte Zeilen löschen","Container (Tab/Seite)","Tab-Stil (0/1/2)"});grid->horizontalHeader()->setSectionResizeMode(QHeaderView::ResizeToContents);layout->addWidget(grid);
    const auto append=[&](const QJsonObject& object) {
        const int row=grid->rowCount();grid->insertRow(row);
        for(int column=0;column<keys.size();++column) {
            if(column==0 || column==8) {auto* combo=new QComboBox(grid);combo->addItems(column==0 ? types : QStringList{"Table/Query","Value List"});if(column==8)combo->setEditable(true);combo->setCurrentText(object.value(keys[column]).toString(column==0 ? "TextBox" : "Table/Query"));grid->setCellWidget(row,column,combo);
                if(column==0) QObject::connect(combo,&QComboBox::currentTextChanged,&stateConnections,[grid,combo,refreshStates,refreshStyle] {for(int index=0;index<grid->rowCount();++index) if(grid->cellWidget(index,0)==combo) {grid->setCurrentCell(index,0);break;}if(*refreshStates) (*refreshStates)();if(*refreshStyle) (*refreshStyle)();});
            }
            else if(column==20 || column==21 || column==22) {auto* edit=new QCheckBox(grid);edit->setChecked(object.value(keys[column]).toBool());edit->setToolTip(column==20?"Bestehende verknüpfte Kinddatensätze bearbeiten.":column==21?"Neue Kinddatensätze mit dem Hauptschlüssel hinzufügen. Erfordert Bearbeiten.":"Bestehende verknüpfte Kinddatensätze nach Bestätigung löschen. Erfordert Bearbeiten.");grid->setCellWidget(row,column,edit);}
            else {const int defaults[]{240,240+(static_cast<int>(fields.size())+row)*420,2200,300};const auto value=object.contains(keys[column]) ? object.value(keys[column]) : column>=4 && column<=7 ? QJsonValue(defaults[column-4]) : column==11 || column==12 ? QJsonValue(1) : QJsonValue(QString{});auto* item=new QTableWidgetItem(value.isDouble() ? QString::number(value.toInt()) : value.toString());grid->setItem(row,column,item);}
        }
        QJsonObject state;for(const auto& key:stateKeys) if(object.contains(key)) state.insert(key,object.value(key));grid->item(row,1)->setData(Qt::UserRole,state);
        QJsonObject style;for(const auto& key:styleKeys) if(object.contains(key)) style.insert(key,object.value(key));grid->item(row,1)->setData(Qt::UserRole+1,style);
        grid->item(row,1)->setData(Qt::UserRole+2,object.value("options").toArray());
        QJsonObject policy;for(const auto& key:listPolicyKeys)if(object.contains(key))policy.insert(key,object.value(key));grid->item(row,1)->setData(Qt::UserRole+3,policy);
    };
    for(const auto& value:controls) append(value.toObject());
    auto* states=new QGroupBox("Ausgewähltes Steuerelement",&dialog);auto* stateBody=new QVBoxLayout(states);auto* stateLayout=new QHBoxLayout;stateBody->addLayout(stateLayout);layout->addWidget(states);
    auto* visible=new QCheckBox("Sichtbar",states);visible->setObjectName("native-form-control-visible");stateLayout->addWidget(visible);
    auto* enabled=new QCheckBox("Aktiviert",states);enabled->setObjectName("native-form-control-enabled");stateLayout->addWidget(enabled);
    auto* locked=new QCheckBox("Gesperrt",states);locked->setObjectName("native-form-control-locked");stateLayout->addWidget(locked);
    auto* tabStop=new QCheckBox("Tabstopp",states);tabStop->setObjectName("native-form-control-tab-stop");stateLayout->addWidget(tabStop);
    stateLayout->addWidget(new QLabel("Tabreihenfolge",states));auto* tabIndex=new QSpinBox(states);tabIndex->setObjectName("native-form-control-tab-index");tabIndex->setRange(0,32767);stateLayout->addWidget(tabIndex);
    stateLayout->addWidget(new QLabel("Tag",states));auto* tag=new QLineEdit(states);tag->setObjectName("native-form-control-tag");tag->setMaxLength(2048);stateLayout->addWidget(tag);
    auto* tipRow=new QHBoxLayout;stateBody->addLayout(tipRow);
    auto* tipLabel=new QLabel("Hinweistext (ControlTipText)",states);tipRow->addWidget(tipLabel);
    auto* controlTip=new QLineEdit(states);controlTip->setObjectName("native-form-control-tip-text");controlTip->setMaxLength(255);
    tipLabel->setBuddy(controlTip);tipRow->addWidget(controlTip,1);
    auto* autoTab=new QCheckBox("AutoTab bei voller Eingabemaske",states);autoTab->setObjectName("native-form-control-auto-tab");tipRow->addWidget(autoTab);
    auto* tripleState=new QCheckBox("Dreifachstatus (Null)",states);tripleState->setObjectName("native-form-control-triple-state");tipRow->addWidget(tripleState);
    auto* enterKeyBehavior=new QCheckBox("Enter: Neue Zeile",states);enterKeyBehavior->setObjectName("native-form-control-enter-key-behavior");tipRow->addWidget(enterKeyBehavior);
    const int fieldCount=fields.size();
    *refreshStates=[grid,states,visible,enabled,locked,tabStop,tabIndex,tag,controlTip,autoTab,tripleState,enterKeyBehavior,fieldCount] {
        auto* item=grid->item(grid->currentRow(),1);auto* typeEditor=qobject_cast<QComboBox*>(grid->cellWidget(grid->currentRow(),0));states->setEnabled(item && typeEditor);if(!item || !typeEditor) return;
        const auto type=typeEditor->currentText();const auto data=item->data(Qt::UserRole).toJsonObject();
        const QSignalBlocker a(visible),b(enabled),c(locked),d(tabStop),e(tabIndex),f(tag),g(controlTip),h(autoTab),i(tripleState),j(enterKeyBehavior);tag->setText(data.value("tag").toString());
        const bool tipSupported=nativeFormControlTipSupported(type);
        controlTip->setEnabled(tipSupported);controlTip->setText(tipSupported?data.value("control_tip_text").toString():QString{});
        autoTab->setEnabled(type=="TextBox");autoTab->setChecked(type=="TextBox"&&data.value("auto_tab").toBool());
        enterKeyBehavior->setEnabled(type=="TextBox");enterKeyBehavior->setChecked(type=="TextBox"&&data.value("enter_key_behavior").toBool());
        tripleState->setEnabled(type=="CheckBox");tripleState->setChecked(type=="CheckBox"&&data.value("triple_state").toBool());
        visible->setChecked(data.value("visible").toBool(true));enabled->setChecked(data.value("enabled").toBool(true));
        const bool canLock=nativeFormLockableType(type) || type=="Subform";locked->setEnabled(canLock);locked->setChecked(canLock && data.value("locked").toBool());
        tabStop->setEnabled(type!="Label" && type!="Page");tabStop->setChecked(type!="Label" && type!="Page" && data.value("tab_stop").toBool(true));
        tabIndex->setEnabled(type!="Label" && type!="Page");tabIndex->setValue(type=="Label" || type=="Page" ? 0 : data.value("tab_index").toInt(fieldCount+grid->currentRow()));
    };
    const auto storeStates=[grid,visible,enabled,locked,tabStop,tabIndex,tag,controlTip,autoTab,tripleState,enterKeyBehavior] {
        if(auto* item=grid->item(grid->currentRow(),1)) {
            auto state=item->data(Qt::UserRole).toJsonObject();
            state.insert("visible",visible->isChecked());state.insert("enabled",enabled->isChecked());
            state.insert("locked",locked->isChecked());state.insert("tab_stop",tabStop->isChecked());
            state.insert("tab_index",tabIndex->value());state.insert("tag",tag->text());
            if(controlTip->isEnabled())state.insert("control_tip_text",controlTip->text());
            if(autoTab->isEnabled()&&autoTab->isChecked())state.insert("auto_tab",true);else state.remove("auto_tab");
            if(enterKeyBehavior->isEnabled())state.insert("enter_key_behavior",enterKeyBehavior->isChecked());else state.remove("enter_key_behavior");
            if(tripleState->isEnabled())state.insert("triple_state",tripleState->isChecked());else state.remove("triple_state");
            item->setData(Qt::UserRole,state);
        }
    };
    QObject::connect(grid,&QTableWidget::currentCellChanged,&stateConnections,[refreshStates,refreshStyle] {if(*refreshStates) (*refreshStates)();if(*refreshStyle) (*refreshStyle)();});
    for(auto* box:{visible,enabled,locked,tabStop,autoTab,tripleState,enterKeyBehavior}) QObject::connect(box,&QCheckBox::toggled,&stateConnections,storeStates);
    QObject::connect(tabIndex,&QSpinBox::valueChanged,&stateConnections,storeStates);
    QObject::connect(tag,&QLineEdit::textChanged,&stateConnections,storeStates);
    QObject::connect(controlTip,&QLineEdit::textChanged,&stateConnections,storeStates);
    if(grid->rowCount()) grid->setCurrentCell(0,1);(*refreshStates)();
    auto* buttons=new QHBoxLayout;auto* add=new QPushButton("Steuerelement hinzufügen",&dialog);add->setObjectName("native-form-controls-add");buttons->addWidget(add);auto* remove=new QPushButton("Ausgewähltes entfernen",&dialog);remove->setObjectName("native-form-controls-remove");buttons->addWidget(remove);auto* listOptions=new QPushButton("Listeneigenschaften…",&dialog);listOptions->setObjectName("native-form-list-options");buttons->addWidget(listOptions);layout->addLayout(buttons);
    QObject::connect(add,&QPushButton::clicked,&dialog,[&] {if(grid->rowCount()>=128) return;int ordinal=1;QString name;bool used;do {name="Control"+QString::number(ordinal++);used=fields.contains(name,Qt::CaseInsensitive);for(int row=0;row<grid->rowCount();++row) used|=grid->item(row,1)->text().compare(name,Qt::CaseInsensitive)==0;}while(used);append(QJsonObject{{"type","TextBox"},{"name",name},{"left",240},{"top",240+(fields.size()+grid->rowCount())*420},{"width",2200},{"height",300}});grid->setCurrentCell(grid->rowCount()-1,1);});
    QObject::connect(remove,&QPushButton::clicked,&dialog,[&] {if(grid->currentRow()>=0) grid->removeRow(grid->currentRow());});
    auto* status=new QLabel(&dialog);status->setObjectName("native-form-controls-status");status->setWordWrap(true);layout->addWidget(status);
    QObject::connect(listOptions,&QPushButton::clicked,&dialog,[&]{
        const int row=grid->currentRow();auto* type=qobject_cast<QComboBox*>(grid->cellWidget(row,0));auto* item=grid->item(row,1);
        if(!item||!type||(type->currentText()!="ComboBox"&&type->currentText()!="ListBox")){status->setText("Wähle zuerst ein Kombinations- oder Listenfeld aus.");return;}
        const bool combo=type->currentText()=="ComboBox";const auto initial=item->data(Qt::UserRole+3).toJsonObject();
        QDialog options(&dialog);options.setObjectName("native-form-list-options-dialog");options.setWindowTitle("Listeneigenschaften");auto* body=new QVBoxLayout(&options);
        auto* heads=new QCheckBox("Spaltenüberschriften", &options);heads->setObjectName("native-form-list-headings");heads->setChecked(initial.value("column_heads").toBool());body->addWidget(heads);
        auto* limit=new QCheckBox("Nur Werte aus der Liste zulassen",&options);limit->setObjectName("native-form-list-limit");limit->setChecked(initial.value("limit_to_list").toBool());limit->setEnabled(combo);limit->setVisible(combo);body->addWidget(limit);
        auto* expand=new QCheckBox("Eingabe automatisch vervollständigen",&options);expand->setObjectName("native-form-list-auto-expand");expand->setChecked(initial.value("auto_expand").toBool(true));expand->setEnabled(combo);expand->setVisible(combo);body->addWidget(expand);
        auto* rowLabel=new QLabel("Sichtbare Listeneinträge (Kombinationsfeld)",&options);auto* rows=new QSpinBox(&options);rows->setObjectName("native-form-list-rows");rows->setRange(1,255);rows->setValue(initial.value("list_rows").toInt(16));rowLabel->setVisible(combo);rows->setVisible(combo);body->addWidget(rowLabel);body->addWidget(rows);
        auto* widthLabel=new QLabel("Popup-Breite in Twips (0 = Auto)",&options);auto* width=new QSpinBox(&options);width->setObjectName("native-form-list-width");width->setRange(0,32767);width->setSpecialValueText("Auto");width->setValue(initial.value("list_width_twips").toInt());widthLabel->setVisible(combo);width->setVisible(combo);body->addWidget(widthLabel);body->addWidget(width);
        auto* multiLabel=new QLabel("Mehrfachauswahl (Listenfeld)",&options);auto* multi=new QComboBox(&options);multi->setObjectName("native-form-list-multi");multi->addItems({"Keine","Einfach","Erweitert"});multi->setCurrentIndex(initial.value("multi_select").toInt());multiLabel->setVisible(!combo);multi->setVisible(!combo);body->addWidget(multiLabel);body->addWidget(multi);
        auto* hint=new QLabel(combo?"Bei abweichender gebundener/angezeigter Spalte ist die Beschränkung automatisch aktiv.":"Mehrfachauswahl speichert keine einzelne Auswahl im gebundenen Feld.",&options);hint->setWordWrap(true);body->addWidget(hint);
        auto* done=new QDialogButtonBox(QDialogButtonBox::Ok|QDialogButtonBox::Cancel,&options);done->setObjectName("native-form-list-options-buttons");body->addWidget(done);
        QObject::connect(done,&QDialogButtonBox::rejected,&options,&QDialog::reject);QObject::connect(done,&QDialogButtonBox::accepted,&options,&QDialog::accept);
        if(options.exec()!=QDialog::Accepted)return;
        QJsonObject changed{{"column_heads",heads->isChecked()}};
        if(combo){changed.insert("limit_to_list",limit->isChecked());changed.insert("auto_expand",expand->isChecked());changed.insert("list_rows",rows->value());changed.insert("list_width_twips",width->value());}
        else changed.insert("multi_select",multi->currentIndex());
        item->setData(Qt::UserRole+3,changed);
    });
    auto* optionButton=new QPushButton("Auswahloptionen…",&dialog);optionButton->setObjectName("native-form-control-options");layout->addWidget(optionButton);
    QObject::connect(optionButton,&QPushButton::clicked,&dialog,[&] {
        const int row=grid->currentRow();auto* type=qobject_cast<QComboBox*>(grid->cellWidget(row,0));auto* name=grid->item(row,1);
        if(!type || type->currentText()!="OptionGroup" || !name){status->setText("Wähle zuerst eine Optionsgruppe aus.");return;}
        QDialog options(&dialog);options.setObjectName("native-form-option-members-dialog");options.setWindowTitle("Auswahloptionen");options.resize(600,380);auto* body=new QVBoxLayout(&options);
        auto* members=new QTableWidget(0,3,&options);members->setObjectName("native-form-option-members");members->setHorizontalHeaderLabels({"Name","Beschriftung","Wert"});members->horizontalHeader()->setSectionResizeMode(1,QHeaderView::Stretch);body->addWidget(members);
        auto appendMember=[&](const QJsonObject& value){const int index=members->rowCount();members->insertRow(index);members->setItem(index,0,new QTableWidgetItem(value.value("name").toString(name->text()+"_"+QString::number(index+1))));members->setItem(index,1,new QTableWidgetItem(value.value("caption").toString("Option "+QString::number(index+1))));members->setItem(index,2,new QTableWidgetItem(QString::number(value.value("value").toInt(index+1))));};
        const auto initial=name->data(Qt::UserRole+2).toJsonArray();for(const auto& value:initial)appendMember(value.toObject());if(initial.isEmpty()){appendMember({});appendMember({});}
        auto* actions=new QHBoxLayout;auto* add=new QPushButton("Hinzufügen",&options);add->setObjectName("native-form-option-member-add");auto* remove=new QPushButton("Entfernen",&options);actions->addWidget(add);actions->addWidget(remove);body->addLayout(actions);
        QObject::connect(add,&QPushButton::clicked,&options,[&]{if(members->rowCount()<16)appendMember({});});QObject::connect(remove,&QPushButton::clicked,&options,[&]{if(members->currentRow()>=0)members->removeRow(members->currentRow());});
        auto* message=new QLabel(&options);message->setWordWrap(true);body->addWidget(message);auto* done=new QDialogButtonBox(QDialogButtonBox::Ok|QDialogButtonBox::Cancel,&options);done->setObjectName("native-form-option-members-buttons");body->addWidget(done);
        QObject::connect(done,&QDialogButtonBox::rejected,&options,&QDialog::reject);QObject::connect(done,&QDialogButtonBox::accepted,&options,[&]{QJsonArray candidate;QSet<qint32> values;QSet<QString> names;
            if(members->rowCount()<2){message->setText("Mindestens zwei Optionen erforderlich.");return;}
            static const QRegularExpression identifier("^[\\p{L}_][\\p{L}\\p{N}_]*$");
            for(int index=0;index<members->rowCount();++index){bool ok=false;const auto value=members->item(index,2)->text().toInt(&ok);const auto child=members->item(index,0)->text(),caption=members->item(index,1)->text();if(!ok || values.contains(value) || child.size()>64 || !identifier.match(child).hasMatch() || names.contains(child.toCaseFolded()) || caption.trimmed().isEmpty()){message->setText("Eindeutige Namen, Beschriftungen und ganzzahlige Werte erforderlich.");return;}values.insert(value);names.insert(child.toCaseFolded());candidate.append(QJsonObject{{"name",child},{"caption",caption},{"value",value}});}
            name->setData(Qt::UserRole+2,candidate);grid->item(row,7)->setText(QString::number(qMax(grid->item(row,7)->text().toInt(),240+360*static_cast<int>(candidate.size()))));options.accept();});options.exec();
    });
    auto* styles=new QHBoxLayout;auto* fontButton=new QPushButton("Schrift...",&dialog);fontButton->setObjectName("native-form-control-font");styles->addWidget(fontButton);
    auto* foreButton=new QPushButton("Textfarbe...",&dialog);foreButton->setObjectName("native-form-control-fore-color");styles->addWidget(foreButton);
    auto* backButton=new QPushButton("Hintergrund...",&dialog);backButton->setObjectName("native-form-control-back-color");styles->addWidget(backButton);
    auto* transparent=new QCheckBox("Transparent",&dialog);transparent->setObjectName("native-form-control-transparent");styles->addWidget(transparent);
    styles->addWidget(new QLabel("Ausrichtung",&dialog));auto* alignment=new QComboBox(&dialog);alignment->setObjectName("native-form-control-alignment");alignment->addItems({"Allgemein","Links","Zentriert","Rechts"});styles->addWidget(alignment);
    auto* clearStyle=new QPushButton("Standarddarstellung",&dialog);clearStyle->setObjectName("native-form-control-style-clear");styles->addWidget(clearStyle);layout->addLayout(styles);
    *refreshStyle=[grid,fontButton,foreButton,backButton,transparent,alignment,clearStyle] {
        auto* item=grid->item(grid->currentRow(),1);auto* typeEditor=qobject_cast<QComboBox*>(grid->cellWidget(grid->currentRow(),0));const bool available=item && typeEditor;fontButton->setEnabled(available);foreButton->setEnabled(available);clearStyle->setEnabled(available);
        const auto type=available ? typeEditor->currentText() : QString{};
        const bool background=type=="TextBox" || type=="Label";backButton->setEnabled(background);transparent->setEnabled(background);
        const QSignalBlocker blocked(transparent),blockAlignment(alignment);transparent->setChecked(background && item->data(Qt::UserRole+1).toJsonObject().value("back_style").toInt(1)==0);
        alignment->setEnabled(background);alignment->setCurrentIndex(background ? item->data(Qt::UserRole+1).toJsonObject().value("text_align").toInt(0) : 0);
    };
    const auto target=[grid] {return QPersistentModelIndex(grid->model()->index(grid->currentRow(),1));};
    const auto restoreSelection=[grid](const QPersistentModelIndex& selected) {if(selected.isValid() && selected.model()==grid->model()) {grid->setCurrentCell(selected.row(),1);grid->setFocus(Qt::OtherFocusReason);}};
    const auto storeStyle=[grid,refreshStyle](const QPersistentModelIndex& target,const QJsonObject& style) {if(target.isValid() && target.model()==grid->model()) {if(auto* item=grid->item(target.row(),1)) item->setData(Qt::UserRole+1,style);if(*refreshStyle) (*refreshStyle)();}};
    QObject::connect(fontButton,&QPushButton::clicked,&stateConnections,[&,target,storeStyle,restoreSelection] {
        const auto selected=target();if(!selected.isValid()) return;auto style=selected.data(Qt::UserRole+1).toJsonObject();const auto settings=style.value("font").toObject();
        auto initial=dialog.font();initial.setStyleName(QString{});initial.setPointSize(settings.value("size").toInt(qobject_cast<QComboBox*>(grid->cellWidget(selected.row(),0))->currentText()=="CommandButton" ? 10 : 8));
        if(settings.contains("name")) initial.setFamily(settings.value("name").toString());if(settings.contains("weight")) initial.setWeight(static_cast<QFont::Weight>(settings.value("weight").toInt()));initial.setItalic(settings.value("italic").toBool());initial.setUnderline(settings.value("underline").toBool());
        bool accepted=false;const auto chosen=QFontDialog::getFont(&accepted,initial,&dialog,"Schrift wählen",QFontDialog::DontUseNativeDialog);restoreSelection(selected);if(!accepted || !selected.isValid()) return;
        if(chosen.pointSizeF()<1 || chosen.pointSizeF()>127 || std::floor(chosen.pointSizeF())!=chosen.pointSizeF()) {status->setText("Schriftgröße muss zwischen 1 und 127 ganzen Punkten liegen.");return;}
        style=selected.data(Qt::UserRole+1).toJsonObject();style.insert("font",QJsonObject{{"name",chosen.family()},{"size",chosen.pointSize()},{"weight",static_cast<int>(chosen.weight())},{"italic",chosen.italic()},{"underline",chosen.underline()}});storeStyle(selected,style);
    });
    const auto color=[&,target,storeStyle,restoreSelection](bool background) {
        const auto selected=target();if(!selected.isValid()) return;auto style=selected.data(Qt::UserRole+1).toJsonObject();const QString key=background ? "back_color" : "fore_color";
        const auto encoded=style.value(key).toInt(-1);const auto initial=encoded<0 ? dialog.palette().color(background ? QPalette::Base : QPalette::Text) : QColor(encoded&255,(encoded>>8)&255,(encoded>>16)&255);
        const auto chosen=QColorDialog::getColor(initial,&dialog,background ? "Hintergrundfarbe wählen" : "Textfarbe wählen",QColorDialog::DontUseNativeDialog);restoreSelection(selected);if(!chosen.isValid() || !selected.isValid()) return;
        style=selected.data(Qt::UserRole+1).toJsonObject();style.insert(key,chosen.red() | (chosen.green()<<8) | (chosen.blue()<<16));storeStyle(selected,style);
    };
    QObject::connect(foreButton,&QPushButton::clicked,&stateConnections,[color] {color(false);});QObject::connect(backButton,&QPushButton::clicked,&stateConnections,[color] {color(true);});
    QObject::connect(transparent,&QCheckBox::toggled,&stateConnections,[target,storeStyle](bool enabled) {const auto selected=target();if(!selected.isValid()) return;auto style=selected.data(Qt::UserRole+1).toJsonObject();style.insert("back_style",enabled ? 0 : 1);storeStyle(selected,style);});
    QObject::connect(alignment,&QComboBox::currentIndexChanged,&stateConnections,[target,storeStyle](int index) {const auto selected=target();if(!selected.isValid()) return;auto style=selected.data(Qt::UserRole+1).toJsonObject();style.insert("text_align",index);storeStyle(selected,style);});
    QObject::connect(clearStyle,&QPushButton::clicked,&stateConnections,[target,storeStyle] {storeStyle(target(),{});});(*refreshStyle)();
    auto* done=new QDialogButtonBox(QDialogButtonBox::Ok|QDialogButtonBox::Cancel,&dialog);layout->addWidget(done);QObject::connect(done,&QDialogButtonBox::rejected,&dialog,&QDialog::reject);
    QObject::connect(done,&QDialogButtonBox::accepted,&dialog,[&] {
        try {QJsonArray next;
            for(int row=0;row<grid->rowCount();++row) {QJsonObject object;
                for(int column=0;column<keys.size();++column) {
                    if(column==0 || column==8) object.insert(keys[column],qobject_cast<QComboBox*>(grid->cellWidget(row,column))->currentText());
                    else if((column>=4 && column<=7) || column==11 || column==12) {bool valid=false;const auto number=grid->item(row,column)->text().toInt(&valid);if(!valid) throw VbaRuntimeError(5,"Position, Größe und Spaltenangaben müssen ganze Werte sein.");object.insert(keys[column],number);}
                    else if(column==20 || column==21 || column==22) {if(qobject_cast<QCheckBox*>(grid->cellWidget(row,column))->isChecked())object.insert(keys[column],true);}
                    else if(column==24 && !grid->item(row,column)->text().trimmed().isEmpty()) {bool valid=false;const int style=grid->item(row,column)->text().toInt(&valid);if(!valid)throw VbaRuntimeError(5,"Tab-Stil muss ganzzahlig sein");object.insert(keys[column],style);}
                    else if(column<17 || !grid->item(row,column)->text().isEmpty())object.insert(keys[column],grid->item(row,column)->text());
                }
                const auto state=grid->item(row,1)->data(Qt::UserRole).toJsonObject();const auto type=object.value("type").toString();
                object.insert("visible",state.value("visible").toBool(true));object.insert("enabled",state.value("enabled").toBool(true));
                object.insert("locked",(nativeFormLockableType(type) || type=="Subform") && state.value("locked").toBool());
                object.insert("tab_stop",type!="Label" && type!="Page" && state.value("tab_stop").toBool(true));
                object.insert("tab_index",type=="Label" || type=="Page" ? 0 : state.value("tab_index").toInt(fieldCount+row));
                object.insert("tag",state.value("tag").toString());
                if(nativeFormControlTipSupported(type)&&state.contains("control_tip_text"))object.insert("control_tip_text",state.value("control_tip_text").toString());
                if(type=="TextBox"&&state.value("auto_tab").toBool())object.insert("auto_tab",true);
                if(type=="TextBox"&&state.contains("enter_key_behavior"))object.insert("enter_key_behavior",state.value("enter_key_behavior").toBool());
                if(type=="CheckBox"&&state.contains("triple_state"))object.insert("triple_state",state.value("triple_state").toBool());
                if(type=="OptionGroup")object.insert("options",grid->item(row,1)->data(Qt::UserRole+2).toJsonArray());
                if(type=="ComboBox"||type=="ListBox"){
                    const auto policy=grid->item(row,1)->data(Qt::UserRole+3).toJsonObject();
                    for(auto it=policy.begin();it!=policy.end();++it)if(it.key()=="column_heads"||
                        (type=="ComboBox"&&it.key()!="multi_select")||(type=="ListBox"&&it.key()=="multi_select"))object.insert(it.key(),it.value());
                }
                const auto style=grid->item(row,1)->data(Qt::UserRole+1).toJsonObject();
                for(auto it=style.begin();it!=style.end();++it) if(type=="TextBox" || type=="Label" || (it.key()!="back_color" && it.key()!="back_style" && it.key()!="text_align")) object.insert(it.key(),it.value());
                next.append(object);
            }
            (void)nativeFormControls(next,fields,schema,{},formName,database,schemaTypes);controls=next;dialog.accept();
        } catch(const VbaRuntimeError& error) {status->setText("Nicht übernommen ("+QString::number(error.number)+"): "+QString::fromUtf8(error.what()));}
    });
    return dialog.exec()==QDialog::Accepted;
}
}
