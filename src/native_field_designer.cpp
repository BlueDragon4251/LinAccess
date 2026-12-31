#include "native_field_designer.hpp"
#include "dao_database.hpp"
#include "dao_schema_change.hpp"
#include "native_schema_editor.hpp"
#include "access_autonumber.hpp"
#include "access_table_import.hpp"
#include <QCheckBox>
#include <QComboBox>
#include <QDialog>
#include <QDialogButtonBox>
#include <QFormLayout>
#include <QHeaderView>
#include <QHBoxLayout>
#include <QLabel>
#include <QLineEdit>
#include <QMessageBox>
#include <QPushButton>
#include <QSpinBox>
#include <QSqlQuery>
#include <QTabWidget>
#include <QTableWidget>
#include <QVBoxLayout>
namespace linaccess {
void editNativeFields(QWidget* parent,QSqlDatabase database,const QString& tableName) {
    QDialog dialog(parent);dialog.setObjectName("native-field-designer");dialog.setWindowTitle("Tabellenfelder: "+tableName);dialog.resize(800,650);
    auto* layout=new QVBoxLayout(&dialog);
    auto* list=new QTableWidget(0,6,&dialog);list->setObjectName("native-field-list");list->setHorizontalHeaderLabels({"Feld","Datentyp","Größe","Pflichtfeld","Standardwert","Gültigkeitsregel"});list->horizontalHeader()->setSectionResizeMode(QHeaderView::Stretch);list->setSelectionBehavior(QAbstractItemView::SelectRows);list->setSelectionMode(QAbstractItemView::SingleSelection);list->setEditTriggers(QAbstractItemView::NoEditTriggers);layout->addWidget(list);
    auto* remove=new QPushButton("Ausgewähltes Feld löschen",&dialog);remove->setObjectName("native-field-delete");layout->addWidget(remove);
    auto* tabs=new QTabWidget(&dialog);tabs->setObjectName("native-field-editor-tabs");layout->addWidget(tabs);
    auto* createPage=new QWidget(tabs);auto* createLayout=new QVBoxLayout(createPage);auto* form=new QFormLayout;
    auto* name=new QLineEdit(createPage);name->setObjectName("native-field-name");name->setMaxLength(64);form->addRow("Neues Feld",name);
    auto* type=new QComboBox(createPage);type->setObjectName("native-field-type");
    const QMap<int,QString> typeNames{{1,"Ja/Nein"},{2,"Byte"},{3,"Ganzzahl (16 Bit)"},{4,"Lange Ganzzahl (32 Bit)"},{5,"Währung (4 Dezimalstellen)"},{6,"Gleitkommazahl (Single)"},{7,"Gleitkommazahl (Double)"},{8,"Datum/Uhrzeit"},{10,"Text"},{11,"Binärdaten"},{12,"Langer Text (Memo)"},{20,"Decimal (exakt)"}};
    for(const int code:{10,12,2,3,4,5,6,7,8,1,11,20}) type->addItem(typeNames.value(code),code);form->addRow("Datentyp",type);
    const auto currencyRange=QString("Vier Nachkommastellen; unterstützte Beträge von −549.755.813.887,9999 bis +549.755.813.887,9999.");
    type->setItemData(type->findData(5),currencyRange,Qt::ToolTipRole);
    auto* size=new QSpinBox(createPage);size->setObjectName("native-field-size");size->setRange(1,255);size->setValue(255);form->addRow("Textgröße",size);
    auto* precision=new QSpinBox(createPage);precision->setObjectName("native-field-decimal-precision");precision->setRange(1,28);precision->setValue(18);precision->setEnabled(false);form->addRow("Decimal-Präzision",precision);
    auto* scale=new QSpinBox(createPage);scale->setObjectName("native-field-decimal-scale");scale->setRange(0,28);scale->setEnabled(false);form->addRow("Decimal-Nachkommastellen",scale);

    auto* required=new QCheckBox("Eingabe erforderlich",createPage);required->setObjectName("native-field-required");form->addRow(QString{},required);
    auto* allowZero=new QCheckBox("Leere Zeichenfolge zulassen",createPage);allowZero->setObjectName("native-field-allow-zero");allowZero->setChecked(true);form->addRow(QString{},allowZero);
    auto* defaultValue=new QLineEdit(createPage);defaultValue->setObjectName("native-field-default");defaultValue->setMaxLength(255);defaultValue->setPlaceholderText("Literal (auch mit =); Datum: #JJJJ-MM-TT# / #M/T/JJJJ# oder Date()/Now()/Time()");form->addRow("Standardwert",defaultValue);createLayout->addLayout(form);
    auto* validation=new QLineEdit(createPage);validation->setObjectName("native-field-validation");validation->setMaxLength(2048);validation->setPlaceholderText("Text: Like \"A*\"; Zahl: >=0; Datum: <=Date()");validation->setEnabled(true);form->addRow("Gültigkeitsregel",validation);
    auto* validationText=new QLineEdit(createPage);validationText->setObjectName("native-field-validation-text");validationText->setMaxLength(255);validationText->setEnabled(true);form->addRow("Fehlermeldung zur Gültigkeitsregel",validationText);
    auto* append=new QPushButton("Feld anlegen",createPage);append->setObjectName("native-field-create");createLayout->addWidget(append);tabs->addTab(createPage,"Neues Feld");
    auto* propertyPage=new QWidget(tabs);auto* propertyLayout=new QVBoxLayout(propertyPage);auto* propertyForm=new QFormLayout;
    auto* selectedName=new QLabel(propertyPage);propertyForm->addRow("Ausgewähltes Feld",selectedName);
    auto* propertySize=new QSpinBox(propertyPage);propertySize->setObjectName("native-field-property-size");propertySize->setRange(1,255);propertyForm->addRow("Textgröße",propertySize);
    auto* propertyRequired=new QCheckBox("Eingabe erforderlich",propertyPage);propertyRequired->setObjectName("native-field-property-required");propertyForm->addRow(QString{},propertyRequired);
    auto* propertyZero=new QCheckBox("Leere Zeichenfolge zulassen",propertyPage);propertyZero->setObjectName("native-field-property-allow-zero");propertyForm->addRow(QString{},propertyZero);
    auto* propertyDefault=new QLineEdit(propertyPage);propertyDefault->setObjectName("native-field-property-default");propertyDefault->setMaxLength(255);propertyForm->addRow("Standardwert",propertyDefault);propertyLayout->addLayout(propertyForm);
    auto* propertyValidation=new QLineEdit(propertyPage);propertyValidation->setObjectName("native-field-property-validation");propertyValidation->setMaxLength(2048);propertyValidation->setPlaceholderText("Text: Like \"A*\" oder In (...); Zahl/Datum: Vergleiche");propertyForm->addRow("Gültigkeitsregel",propertyValidation);
    auto* propertyValidationText=new QLineEdit(propertyPage);propertyValidationText->setObjectName("native-field-property-validation-text");propertyValidationText->setMaxLength(255);propertyForm->addRow("Fehlermeldung zur Gültigkeitsregel",propertyValidationText);
    auto* propertyCaption=new QLineEdit(propertyPage);propertyCaption->setObjectName("native-field-property-caption");propertyCaption->setMaxLength(255);propertyForm->addRow("Beschriftung (Caption)",propertyCaption);
    auto* propertyDescription=new QLineEdit(propertyPage);propertyDescription->setObjectName("native-field-property-description");propertyDescription->setMaxLength(255);propertyForm->addRow("Beschreibung",propertyDescription);
    auto* propertyFormat=new QLineEdit(propertyPage);propertyFormat->setObjectName("native-field-property-format");propertyFormat->setMaxLength(255);propertyFormat->setPlaceholderText("z.B. #,##0.00 oder yyyy-mm-dd");propertyForm->addRow("Anzeigeformat",propertyFormat);
    auto* propertyInputMask=new QComboBox(propertyPage);propertyInputMask->setObjectName("native-field-property-input-mask");propertyInputMask->addItem("Keine",QString{});propertyInputMask->addItem("99/99/00;0",QString("99/99/00;0"));propertyInputMask->setEnabled(false);propertyForm->addRow("Eingabemaske",propertyInputMask);
    auto* propertyDecimalPlaces=new QComboBox(propertyPage);propertyDecimalPlaces->setObjectName("native-field-property-decimal-places");propertyDecimalPlaces->addItem("Automatisch",255);for(int places=0;places<=15;++places)propertyDecimalPlaces->addItem(QString::number(places),places);propertyDecimalPlaces->setEnabled(false);propertyForm->addRow("Dezimalstellen",propertyDecimalPlaces);
    auto* saveDisplay=new QPushButton("Anzeigeeigenschaften speichern",propertyPage);saveDisplay->setObjectName("native-field-display-save");propertyLayout->addWidget(saveDisplay);
    auto* targetType=new QComboBox(propertyPage);targetType->setObjectName("native-field-property-type");for(const int code:{1,2,3,4,5,6,7}) targetType->addItem(typeNames.value(code),code);propertyForm->addRow("Numerischer Zieldatentyp",targetType);
    targetType->setItemData(targetType->findData(5),currencyRange,Qt::ToolTipRole);
    auto* changeType=new QPushButton("Datentyp verlustfrei ändern",propertyPage);changeType->setObjectName("native-field-change-type");propertyLayout->addWidget(changeType);
    auto* decimalShapeRow=new QWidget(propertyPage);auto* decimalShapeLayout=new QHBoxLayout(decimalShapeRow);decimalShapeLayout->setContentsMargins(0,0,0,0);
    auto* propertyPrecision=new QSpinBox(decimalShapeRow);propertyPrecision->setObjectName("native-field-property-decimal-precision");propertyPrecision->setRange(1,28);propertyPrecision->setPrefix("Präzision ");
    auto* propertyScale=new QSpinBox(decimalShapeRow);propertyScale->setObjectName("native-field-property-decimal-scale");propertyScale->setRange(0,28);propertyScale->setPrefix("Stellen ");
    auto* changeShape=new QPushButton("Verlustfrei ändern",decimalShapeRow);changeShape->setObjectName("native-field-change-decimal-shape");
    decimalShapeLayout->addWidget(propertyPrecision);decimalShapeLayout->addWidget(propertyScale);decimalShapeLayout->addWidget(changeShape);decimalShapeRow->setEnabled(false);propertyForm->addRow("Decimal-Größe",decimalShapeRow);

    auto* position=new QSpinBox(propertyPage);position->setObjectName("native-field-property-position");position->setRange(0,0);propertyForm->addRow("Feldposition (ab 0)",position);
    auto* move=new QPushButton("Feld verschieben",propertyPage);move->setObjectName("native-field-move");propertyLayout->addWidget(move);
    auto* renameName=new QLineEdit(propertyPage);renameName->setObjectName("native-field-rename-name");renameName->setMaxLength(64);propertyForm->addRow("Neuer Feldname",renameName);
    auto* renameButton=new QPushButton("Feld umbenennen",propertyPage);renameButton->setObjectName("native-field-rename");propertyLayout->addWidget(renameButton);
    propertyLayout->addWidget(new QLabel("Datum/Uhrzeit: Datumliteral, Date(), Now(), Time() oder konstantes DateSerial()/TimeSerial().",propertyPage));
    propertyLayout->addWidget(new QLabel("Neue Standardwerte gelten für neue Datensätze; vorhandene Werte werden nicht ersetzt.",propertyPage));
    auto* apply=new QPushButton("Eigenschaften speichern",propertyPage);apply->setObjectName("native-field-property-save");propertyLayout->addWidget(apply);tabs->addTab(propertyPage,"Eigenschaften");
    auto* lookupPage=new QWidget(tabs);auto* lookupLayout=new QVBoxLayout(lookupPage);auto* lookupForm=new QFormLayout;
    auto* lookupName=new QLabel(lookupPage);lookupForm->addRow("Ausgewähltes Feld",lookupName);
    auto* lookupMode=new QComboBox(lookupPage);lookupMode->setObjectName("native-field-lookup-mode");
    lookupMode->addItem("Textfeld (kein Nachschlagen)",109);lookupMode->addItem("Kombinationsfeld",111);lookupForm->addRow("Anzeige-Steuerelement",lookupMode);
    auto* lookupSourceType=new QComboBox(lookupPage);lookupSourceType->setObjectName("native-field-lookup-source-type");lookupSourceType->addItem("Tabelle/Abfrage","Table/Query");lookupSourceType->addItem("Wertliste","Value List");lookupForm->addRow("Herkunftsart",lookupSourceType);
    auto* lookupSource=new QLineEdit(lookupPage);lookupSource->setObjectName("native-field-lookup-source");lookupSource->setMaxLength(16384);
    lookupSource->setPlaceholderText("SELECT ID, Name FROM Kategorien ORDER BY ID; oder A;B;C");lookupForm->addRow("Datensatzherkunft",lookupSource);
    auto* lookupColumns=new QSpinBox(lookupPage);lookupColumns->setObjectName("native-field-lookup-columns");lookupColumns->setRange(1,3);lookupColumns->setValue(2);lookupForm->addRow("Spaltenanzahl",lookupColumns);
    auto* lookupWidths=new QLineEdit(lookupPage);lookupWidths->setObjectName("native-field-lookup-widths");lookupWidths->setText("0;1440");lookupForm->addRow("Spaltenbreiten (Twips)",lookupWidths);
    auto* lookupLimit=new QCheckBox("Nur Listeneinträge",lookupPage);lookupLimit->setObjectName("native-field-lookup-limit");lookupLimit->setChecked(true);lookupForm->addRow(QString{},lookupLimit);
    lookupLayout->addLayout(lookupForm);
    auto* lookupHelp=new QLabel("Die erste Spalte ist der gespeicherte Schlüssel (BoundColumn 1), höchstens zwei Spalten sichtbar. 0 blendet eine Spalte aus. Wertlisten unterstützen Text; freie Table/Query-Eingabe benötigt einen sichtbaren Schlüssel. Originalfelder bleiben schreibgeschützt.",lookupPage);lookupHelp->setWordWrap(true);lookupLayout->addWidget(lookupHelp);
    auto* saveLookup=new QPushButton("Nachschlageeigenschaften speichern",lookupPage);saveLookup->setObjectName("native-field-lookup-save");lookupLayout->addWidget(saveLookup);lookupLayout->addStretch();
    bool lookupEditable=false,loadingLookup=false;
    const auto refreshLookupControls=[&]{
        lookupMode->setEnabled(lookupEditable);saveLookup->setEnabled(lookupEditable);
        const bool active=lookupEditable&&lookupMode->currentData()==111;
        const bool valueList=lookupSourceType->currentData()=="Value List";
        lookupSourceType->setEnabled(active);lookupSource->setEnabled(active);lookupColumns->setEnabled(active&&!valueList);
        lookupWidths->setEnabled(active);lookupLimit->setEnabled(active);
    };
    QObject::connect(lookupMode,&QComboBox::currentIndexChanged,&dialog,[&]{if(!loadingLookup)refreshLookupControls();});
    QObject::connect(lookupSourceType,&QComboBox::currentIndexChanged,&dialog,[&]{
        if(loadingLookup)return;
        if(lookupSourceType->currentData()=="Value List"){lookupColumns->setValue(1);lookupWidths->clear();}
        else {lookupColumns->setValue(2);lookupWidths->setText("0;1440");}
        refreshLookupControls();
    });
    refreshLookupControls();
    auto* recordPage=new QWidget(tabs);auto* recordLayout=new QVBoxLayout(recordPage);auto* recordForm=new QFormLayout;
    auto* recordRule=new QLineEdit(recordPage);recordRule->setObjectName("native-table-validation");recordRule->setMaxLength(2048);recordRule->setPlaceholderText("EndDate > StartDate");recordForm->addRow("Datensatz-Gültigkeitsregel",recordRule);
    auto* recordMessage=new QLineEdit(recordPage);recordMessage->setObjectName("native-table-validation-text");recordMessage->setMaxLength(255);recordForm->addRow("Fehlermeldung",recordMessage);recordLayout->addLayout(recordForm);
    auto* recordHelp=new QLabel("Vergleiche von Feldern derselben Tabelle, auch Is Null und And/Or. Die Regel wird beim Speichern des Datensatzes geprüft.",recordPage);recordHelp->setWordWrap(true);recordLayout->addWidget(recordHelp);
    auto* recordSave=new QPushButton("Tabellenregel speichern",recordPage);recordSave->setObjectName("native-table-validation-save");recordLayout->addWidget(recordSave);recordLayout->addStretch();
    const int recordTab=tabs->addTab(recordPage,"Tabellenregel");tabs->setTabEnabled(recordTab,false);
    const int lookupTab=tabs->addTab(lookupPage,"Nachschlagen");
    auto* status=new QLabel(&dialog);status->setWordWrap(true);layout->addWidget(status);
    auto* close=new QDialogButtonBox(QDialogButtonBox::Close,&dialog);layout->addWidget(close);QObject::connect(close,&QDialogButtonBox::rejected,&dialog,&QDialog::reject);
    std::shared_ptr<VbaObject> table,selectedField;bool catalogValid=true,allNative=false;int selectedType=0;
    const auto error=[&](const std::exception& problem) {QMessageBox::warning(&dialog,"Feld konnte nicht geändert werden",QString::fromUtf8(problem.what()));};
    const auto disable=[&] {catalogValid=false;lookupEditable=false;refreshLookupControls();append->setEnabled(false);remove->setEnabled(false);apply->setEnabled(false);renameButton->setEnabled(false);move->setEnabled(false);position->setEnabled(false);changeType->setEnabled(false);targetType->setEnabled(false);decimalShapeRow->setEnabled(false);saveDisplay->setEnabled(false);propertyCaption->setEnabled(false);propertyDescription->setEnabled(false);propertyFormat->setEnabled(false);propertyFormat->clear();propertyDecimalPlaces->setEnabled(false);propertyInputMask->setEnabled(false);recordSave->setEnabled(false);tabs->setTabEnabled(recordTab,false);list->setEnabled(false);};
    const auto property=[](const std::shared_ptr<VbaObject>& field,const char* member) {try {return field->member(member,{});}catch(const VbaRuntimeError& problem) {if(problem.number!=3251) throw;return VbaValue::empty();}};
    const auto reload=[&] {
        const auto previous=list->currentRow()>=0 && list->item(list->currentRow(),0) ? list->item(list->currentRow(),0)->text() : QString{};
        auto quoted=tableName;quoted.replace('"',"\"\"");QSet<QString> protectedFields=generatedAccessColumns(database,tableName);
        QSqlQuery keys(database);if(!keys.exec("PRAGMA main.table_info(\""+quoted+"\")")) throw VbaRuntimeError(3146,"Feldeigenschaften konnten nicht gelesen werden");
        while(keys.next()) if(keys.value(5).toInt()>0) protectedFields.insert(keys.value(1).toString().toCaseFolded());keys.finish();
        struct Entry {QStringList values;bool protectedField;};QVector<Entry> entries;bool native=true;const auto fieldOwnership=nativeTableFieldDisplayProperties(database,tableName);const auto decimalShapes=nativeTableDecimalTypes(database,tableName);
        for(const auto& value:table->member("Fields",{}).object->enumerate()) {
            const auto field=value.object;const auto fieldName=QString::fromStdString(field->member("Name",{}).asText());
            const auto kind=property(field,"Type"),capacity=property(field,"Size"),mandatory=property(field,"Required"),initial=property(field,"DefaultValue"),attributes=property(field,"Attributes"),rule=property(field,"ValidationRule");
            native=native && fieldOwnership.value(fieldName.toCaseFolded()).nativeOwned;
            const auto code=kind.kind==VbaValue::Kind::Number ? static_cast<int>(kind.number) : 0;QString displayedSize="Nicht verfügbar";
            if(code==11 || code==12) displayedSize="Variabel";else if(capacity.kind==VbaValue::Kind::Number) displayedSize=QString::number(static_cast<int>(capacity.number))+(code==10 ? " Zeichen" : " Byte");
            else if(code==20&&decimalShapes.contains(fieldName.toCaseFolded())){const auto shape=decimalShapes.value(fieldName.toCaseFolded());displayedSize=QString("Präzision %1, Dezimalstellen %2").arg(shape.first).arg(shape.second);}

            entries.append({{fieldName,typeNames.value(code,"Nicht verfügbar"),displayedSize,mandatory.kind==VbaValue::Kind::Boolean ? (mandatory.boolean ? "ja" : "nein") : "Nicht verfügbar",initial.kind==VbaValue::Kind::Text ? QString::fromStdString(initial.text) : "Nicht verfügbar",rule.kind==VbaValue::Kind::Text ? QString::fromStdString(rule.text) : "Nicht verfügbar"},protectedFields.contains(fieldName.toCaseFolded())});
        }
        allNative=native;tabs->setTabEnabled(recordTab,allNative);append->setEnabled(allNative);list->setRowCount(0);int selection=0;
        for(const auto& entry:entries) {const int row=list->rowCount();list->insertRow(row);for(int column=0;column<entry.values.size();++column) list->setItem(row,column,new QTableWidgetItem(entry.values[column]));list->item(row,0)->setData(Qt::UserRole,entry.protectedField);if(entry.values[0]==previous) selection=row;}
        if(list->rowCount()) list->setCurrentCell(selection,0);
    };
    const auto updateDelete=[&] {const int row=list->currentRow();remove->setEnabled(catalogValid && allNative && row>=0 && row<list->rowCount() && list->rowCount()>1 && list->item(row,0) && !list->item(row,0)->data(Qt::UserRole).toBool());};
    const auto loadProperties=[&] {
        selectedField.reset();lookupEditable=false;refreshLookupControls();lookupName->clear();saveDisplay->setEnabled(false);propertyDecimalPlaces->setEnabled(false);propertyDecimalPlaces->setCurrentIndex(0);propertyInputMask->setEnabled(false);propertyInputMask->setCurrentIndex(0);propertyFormat->setEnabled(false);propertyFormat->clear();propertyCaption->setEnabled(false);propertyDescription->setEnabled(false);propertyCaption->clear();propertyDescription->clear();changeType->setEnabled(false);targetType->setEnabled(false);decimalShapeRow->setEnabled(false);move->setEnabled(false);position->setEnabled(false);apply->setEnabled(false);renameButton->setEnabled(false);propertySize->setEnabled(false);propertyRequired->setEnabled(false);propertyZero->setEnabled(false);propertyDefault->setEnabled(false);propertyValidation->setEnabled(false);propertyValidation->clear();propertyValidationText->setEnabled(false);propertyValidationText->clear();const int row=list->currentRow();
        if(!catalogValid || row<0 || !list->item(row,0)) {selectedName->clear();return;}
        selectedName->setText(list->item(row,0)->text());renameName->setText(selectedName->text());
        try {
            auto field=table->member("Fields",{VbaValue::string(selectedName->text().toStdString())}).object;
            const auto kind=property(field,"Type"),capacity=property(field,"Size"),mandatory=property(field,"Required"),initial=property(field,"DefaultValue"),attributes=property(field,"Attributes");
            selectedType=kind.kind==VbaValue::Kind::Number ? static_cast<int>(kind.number) : 0;
            const bool movable=allNative && mandatory.kind==VbaValue::Kind::Boolean && attributes.kind==VbaValue::Kind::Number && list->rowCount()>1;position->setRange(0,qMax(0,list->rowCount()-1));position->setValue(row);position->setEnabled(movable);move->setEnabled(movable);
            const auto shapes=selectedType==20?nativeTableDecimalTypes(database,tableName):QMap<QString,QPair<int,int>>{};
            const bool decimalProven=selectedType!=20||shapes.contains(selectedName->text().toCaseFolded());
            const bool eligible=decimalProven&&allNative && mandatory.kind==VbaValue::Kind::Boolean && attributes.kind==VbaValue::Kind::Number && !(static_cast<int>(attributes.number)&16) && (selectedType!=10 || capacity.kind==VbaValue::Kind::Number);
            const auto display=nativeTableFieldDisplayProperties(database,tableName).value(selectedName->text().toCaseFolded());propertyCaption->setText(display.caption.value_or(QString{}));propertyDescription->setText(display.description.value_or(QString{}));propertyFormat->setText(display.format.value_or(QString{}));const bool displayEditable=display.nativeOwned;propertyCaption->setEnabled(displayEditable);propertyDescription->setEnabled(displayEditable);propertyFormat->setEnabled(displayEditable);saveDisplay->setEnabled(displayEditable);const int places=propertyDecimalPlaces->findData(display.decimalPlaces.value_or(255));propertyDecimalPlaces->setCurrentIndex(places);propertyDecimalPlaces->setEnabled(displayEditable&&display.decimalPlaces.has_value()&&places>=0);
            const auto mask=display.nativeOwned?display.nativeInputMask.value_or(QString{}):display.sourcePresentation.value_or(QJsonObject{}).value("inputmask").toString();
            propertyInputMask->setCurrentIndex(qMax(0,propertyInputMask->findData(mask)));
            propertyInputMask->setEnabled(displayEditable&&selectedType==8&&nativeFieldHasCanonicalDateStorage(database,tableName,selectedName->text()));
            lookupName->setText(selectedName->text());
            lookupEditable=eligible&&display.nativeOwned&&(selectedType==2||selectedType==3||selectedType==4||selectedType==10);
            loadingLookup=true;
            const auto presentation=display.sourcePresentation.value_or(QJsonObject{});
            lookupMode->setCurrentIndex(presentation.value("displaycontrol")==111?1:0);
            const auto rowType=presentation.value("rowsourcetype").toString();
            lookupSourceType->setCurrentIndex(rowType=="Value List"?1:0);
            lookupSource->setText(presentation.value("rowsource").toString());
            lookupColumns->setValue(presentation.value("columncount").toInt(2));
            lookupWidths->setText(presentation.value("columnwidths").toString(rowType=="Value List"?QString{}:QString("0;1440")));
            lookupLimit->setChecked(presentation.value("limittolist").toBool(true));
            loadingLookup=false;refreshLookupControls();
            const int numeric=targetType->findData(selectedType);targetType->setCurrentIndex(numeric);targetType->setEnabled(eligible && numeric>=0);changeType->setEnabled(eligible && numeric>=0);
            if(eligible&&selectedType==20){
                const auto shape=shapes.value(selectedName->text().toCaseFolded());propertyPrecision->setValue(shape.first);propertyScale->setValue(shape.second);decimalShapeRow->setEnabled(true);
            }

            propertyRequired->setChecked(mandatory.kind==VbaValue::Kind::Boolean && mandatory.boolean);propertyRequired->setEnabled(eligible);
            if(selectedType==10 && capacity.kind==VbaValue::Kind::Number) propertySize->setValue(static_cast<int>(capacity.number));propertySize->setEnabled(eligible && selectedType==10);
            propertyDefault->setText(initial.kind==VbaValue::Kind::Text ? QString::fromStdString(initial.text) : QString{});propertyDefault->setEnabled(eligible && initial.kind==VbaValue::Kind::Text);
            const auto zero=property(field,"AllowZeroLength");propertyZero->setChecked(zero.kind==VbaValue::Kind::Boolean ? zero.boolean : true);propertyZero->setEnabled(eligible && (selectedType==10 || selectedType==12));
            const auto rule=property(field,"ValidationRule");propertyValidation->setText(rule.kind==VbaValue::Kind::Text ? QString::fromStdString(rule.text) : QString{});propertyValidation->setEnabled(eligible && rule.kind==VbaValue::Kind::Text && (selectedType==1 || selectedType==2 || selectedType==3 || selectedType==4 || selectedType==5 || selectedType==6 || selectedType==7 || selectedType==10 || selectedType==12 || selectedType==20 || (selectedType==8 && nativeFieldHasCanonicalDateStorage(database,tableName,selectedName->text()))));
            const auto message=property(field,"ValidationText");propertyValidationText->setText(message.kind==VbaValue::Kind::Text ? QString::fromStdString(message.text) : QString{});propertyValidationText->setEnabled(propertyValidation->isEnabled() && message.kind==VbaValue::Kind::Text);
            const bool importedRename=!allNative&&selectedType>0&&selectedType!=101&&decimalProven&&!aceAttachmentTableArchive(database,tableName)&&nativeTableFieldDisplayProperties(database,tableName).contains(selectedName->text().toCaseFolded());
            if(eligible||importedRename){selectedField=std::move(field);renameButton->setEnabled(true);}
            apply->setEnabled(eligible);
        } catch(const std::exception& problem) {disable();error(problem);}
    };
    try {table=makeDaoDatabase(database)->member("TableDefs",{VbaValue::string(tableName.toStdString())}).object;reload();}
    catch(const std::exception& problem) {error(problem);return;}
    QObject::connect(list,&QTableWidget::itemSelectionChanged,&dialog,[&] {updateDelete();loadProperties();});updateDelete();loadProperties();
    QObject::connect(type,&QComboBox::currentIndexChanged,&dialog,[&] {const int code=type->currentData().toInt();validation->setEnabled(code==1 || code==2 || code==3 || code==4 || code==5 || code==6 || code==7 || code==8 || code==10 || code==12 || code==20);validationText->setEnabled(validation->isEnabled());size->setEnabled(code==10);allowZero->setEnabled(type->currentData().toInt()==10 || type->currentData().toInt()==12);precision->setEnabled(code==20);scale->setEnabled(code==20);});
    const auto refreshAfterCommit=[&](const QString& message) {status->setText(message);try {reload();updateDelete();}catch(const std::exception& problem) {disable();QMessageBox::warning(&dialog,"Änderung gespeichert",message+"\nDie Feldliste konnte nicht neu geladen werden: "+QString::fromUtf8(problem.what()));}};
    const auto storedFailure=[&](const DaoStoredSchemaChange& problem) {disable();status->setText("Änderung gespeichert. Bitte das Projekt neu öffnen.");QMessageBox::warning(&dialog,"Änderung gespeichert",status->text()+"\n"+QString::fromUtf8(problem.what()));};
    const auto loadRecordRule=[&] {
        if(!catalogValid || !allNative)return;
        try {
            recordRule->setText(QString::fromStdString(table->member("ValidationRule",{}).asText()));
            recordMessage->setText(QString::fromStdString(table->member("ValidationText",{}).asText()));
            recordSave->setEnabled(true);
        } catch(const std::exception& problem) {recordSave->setEnabled(false);error(problem);}
    };
    QObject::connect(tabs,&QTabWidget::currentChanged,&dialog,[&](int index){if(index==recordTab)loadRecordRule();});
    QObject::connect(recordSave,&QPushButton::clicked,&dialog,[&] {
        if(!catalogValid || !allNative || !recordSave->isEnabled())return;
        try {updateNativeTableValidation(database,tableName,recordRule->text(),recordMessage->text());}
        catch(const DaoStoredSchemaChange& problem) {storedFailure(problem);return;}catch(const std::exception& problem) {error(problem);return;}
        refreshAfterCommit("Datensatz-Gültigkeitsregel gespeichert.");loadRecordRule();loadProperties();
    });
    QObject::connect(append,&QPushButton::clicked,&dialog,[&] {
        if(!catalogValid) return;const auto fieldName=name->text().trimmed();
        try {const auto code=type->currentData().toInt();
            if(code==20){
                appendDesignerDecimalFieldToExisting(database,tableName,fieldName,precision->value(),scale->value(),required->isChecked(),defaultValue->text().trimmed(),validation->text().trimmed(),validationText->text());
                refreshAfterCommit("Feld angelegt: "+fieldName);return;
            }
            auto field=table->member("CreateField",{VbaValue::string(fieldName.toStdString()),VbaValue::integer(static_cast<std::int16_t>(code)),VbaValue::longInteger(code==10 ? size->value() : 0)}).object;
            field->assign("Required",VbaValue::logical(required->isChecked()));if(code==10 || code==12) field->assign("AllowZeroLength",VbaValue::logical(allowZero->isChecked()));if(validationText->isEnabled() && !validationText->text().isEmpty()) field->assign("ValidationText",VbaValue::string(validationText->text().toStdString()));if(validation->isEnabled() && !validation->text().trimmed().isEmpty()) field->assign("ValidationRule",VbaValue::string(validation->text().trimmed().toStdString()));if(!defaultValue->text().trimmed().isEmpty()) field->assign("DefaultValue",VbaValue::string(defaultValue->text().trimmed().toStdString()));table->member("Fields",{}).object->member("Append",{VbaValue::reference(field)});
        } catch(const std::exception& problem) {error(problem);return;}refreshAfterCommit("Feld angelegt: "+fieldName);
    });
    QObject::connect(apply,&QPushButton::clicked,&dialog,[&] {
        if(!catalogValid || !selectedField) return;QString fieldName;
        try {fieldName=QString::fromStdString(selectedField->member("Name",{}).asText());QMap<QString,VbaValue> changes{{"Required",VbaValue::logical(propertyRequired->isChecked())}};
            if(propertyValidationText->isEnabled()) changes.insert("ValidationText",VbaValue::string(propertyValidationText->text().toStdString()));if(propertyValidation->isEnabled()) changes.insert("ValidationRule",VbaValue::string(propertyValidation->text().trimmed().toStdString()));if(propertyZero->isEnabled()) changes.insert("AllowZeroLength",VbaValue::logical(propertyZero->isChecked()));if(selectedType==10) changes.insert("Size",VbaValue::longInteger(propertySize->value()));if(propertyDefault->isEnabled()) changes.insert("DefaultValue",VbaValue::string(propertyDefault->text().trimmed().toStdString()));updateNativeFieldProperties(database,tableName,fieldName,changes);
        } catch(const DaoStoredSchemaChange& problem) {storedFailure(problem);return;}catch(const std::exception& problem) {error(problem);return;}refreshAfterCommit("Feldeigenschaften gespeichert: "+fieldName);
    });
    QObject::connect(saveDisplay,&QPushButton::clicked,&dialog,[&] {
        if(!catalogValid || !saveDisplay->isEnabled()) return;const auto fieldName=selectedName->text();
        try {const auto value=[](const QString& text) {return text.isEmpty() ? VbaValue{} : VbaValue::string(text.toStdString());};QMap<QString,VbaValue> changes{{"Caption",value(propertyCaption->text())},{"Description",value(propertyDescription->text())},{"Format",value(propertyFormat->text())}};if(propertyDecimalPlaces->isEnabled())changes.insert("DecimalPlaces",VbaValue::byte(static_cast<unsigned char>(propertyDecimalPlaces->currentData().toInt())));if(propertyInputMask->isEnabled())changes.insert("InputMask",value(propertyInputMask->currentData().toString()));updateNativeFieldProperties(database,tableName,fieldName,changes);}
        catch(const std::exception& problem) {error(problem);return;}refreshAfterCommit("Anzeigeeigenschaften gespeichert: "+fieldName);
    });
    QObject::connect(saveLookup,&QPushButton::clicked,&dialog,[&] {
        if(!catalogValid||!lookupEditable||selectedName->text().isEmpty())return;
        const auto fieldName=selectedName->text();
        try {
            std::optional<QJsonObject> configuration;
            if(lookupMode->currentData()==111){
                const auto type=lookupSourceType->currentData().toString();
                QJsonObject value{{"displaycontrol",111},{"rowsourcetype",type},{"rowsource",lookupSource->text()},
                                  {"boundcolumn",1},{"columncount",type=="Value List"?1:lookupColumns->value()},
                                  {"columnheads",false},{"limittolist",lookupLimit->isChecked()}};
                if(type=="Table/Query"||!lookupWidths->text().isEmpty())value.insert("columnwidths",lookupWidths->text());
                configuration=value;
            }
            updateNativeFieldLookup(database,tableName,fieldName,configuration);
        }catch(const std::exception& problem){error(problem);return;}
        refreshAfterCommit("Nachschlageeigenschaften gespeichert: "+fieldName);loadProperties();tabs->setCurrentIndex(lookupTab);
    });
    QObject::connect(changeType,&QPushButton::clicked,&dialog,[&] {
        if(!catalogValid || !changeType->isEnabled()) return;const auto fieldName=selectedName->text();
        try {changeNativeNumericFieldType(database,tableName,fieldName,targetType->currentData().toInt());}
        catch(const DaoStoredSchemaChange& problem) {storedFailure(problem);return;}catch(const std::exception& problem) {error(problem);return;}refreshAfterCommit("Datentyp verlustfrei geändert: "+fieldName);
    });
    QObject::connect(changeShape,&QPushButton::clicked,&dialog,[&] {
        if(!catalogValid||!changeShape->isEnabled()||selectedType!=20)return;
        const auto fieldName=selectedName->text();
        try {changeNativeDecimalFieldShape(database,tableName,fieldName,propertyPrecision->value(),propertyScale->value());}
        catch(const DaoStoredSchemaChange& problem) {storedFailure(problem);return;}catch(const std::exception& problem) {error(problem);return;}
        refreshAfterCommit("Decimal-Größe verlustfrei geändert: "+fieldName);
    });
    QObject::connect(move,&QPushButton::clicked,&dialog,[&] {
        if(!catalogValid || !move->isEnabled()) return;const auto fieldName=selectedName->text();
        try {updateNativeFieldProperties(database,tableName,fieldName,{{"OrdinalPosition",VbaValue::longInteger(position->value())}});}
        catch(const DaoStoredSchemaChange& problem) {storedFailure(problem);return;}catch(const std::exception& problem) {error(problem);return;}refreshAfterCommit("Feld verschoben: "+fieldName);
    });
    QObject::connect(renameButton,&QPushButton::clicked,&dialog,[&] {
        if(!catalogValid || !selectedField) return;const auto newName=renameName->text().trimmed();
        try {const auto oldName=QString::fromStdString(selectedField->member("Name",{}).asText());updateNativeFieldProperties(database,tableName,oldName,{{"Name",VbaValue::string(newName.toStdString())}});}
        catch(const DaoStoredSchemaChange& problem) {storedFailure(problem);return;}catch(const std::exception& problem) {error(problem);return;}
        refreshAfterCommit("Feld umbenannt: "+newName+". Gespeicherte Access-Abfragen und Formularbindungen bitte auf den neuen Feldnamen anpassen.");
        for(int row=0;row<list->rowCount();++row) if(list->item(row,0)->text()==newName) list->setCurrentCell(row,0);
    });
    QObject::connect(remove,&QPushButton::clicked,&dialog,[&] {
        if(!catalogValid) return;const int row=list->currentRow();if(row<0 || list->item(row,0)->data(Qt::UserRole).toBool()) return;const auto fieldName=list->item(row,0)->text();
        if(QMessageBox::question(&dialog,"Feld löschen","Feld „"+fieldName+"“ und alle darin gespeicherten Werte löschen? Verweise in Abfragen und Formularen werden nicht automatisch angepasst.",QMessageBox::Yes|QMessageBox::No,QMessageBox::No)!=QMessageBox::Yes) return;
        try {table->member("Fields",{}).object->member("Delete",{VbaValue::string(fieldName.toStdString())});}catch(const std::exception& problem) {error(problem);return;}refreshAfterCommit("Feld gelöscht: "+fieldName);
    });
    dialog.exec();
}
}
