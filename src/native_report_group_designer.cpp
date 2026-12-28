#include "native_report_group_designer.hpp"
#include "native_report_groups.hpp"
#include "access_query.hpp"
#include <QCheckBox>
#include <QComboBox>
#include <QDialog>
#include <QDialogButtonBox>
#include <QHeaderView>
#include <QLabel>
#include <QLineEdit>
#include <QPushButton>
#include <QTableWidget>
#include <QSpinBox>
#include <limits>
#include <QVBoxLayout>
#include <QHBoxLayout>
namespace linaccess {
std::optional<QJsonArray> editNativeReportGroups(QWidget* owner,QSqlDatabase database,const QString& source,
    const QJsonArray& initial,const std::function<void()>& guard,std::optional<int> dateGrouping) {
    guard();const auto plan=compileAccessQuery(source);
    if(!plan.makeTable.isEmpty() || !plan.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive)) throw VbaRuntimeError(3251,"Report grouping requires a read-only SELECT source");
    if(installAccessQueryViews(database)<0) throw VbaRuntimeError(3251,"Report source views are busy");
    QVector<QString> types;const auto sourceColumns=accessQueryColumns(database,plan,&types);QStringList columns;QVector<QString> groupTypes;
    for(int column=0;column<sourceColumns.size();++column) if(types.value(column).compare("BLOB",Qt::CaseInsensitive)!=0 && !types.value(column).contains("BINARY",Qt::CaseInsensitive)) {columns.append(sourceColumns[column]);groupTypes.append(types.value(column));}guard();
    if(columns.isEmpty() || columns.size()>32 || initial.size()>10) throw VbaRuntimeError(3251,"Report grouping source/level bound exceeded");
    QDialog dialog(owner);dialog.setObjectName("native-report-group-designer");dialog.setWindowTitle("Bericht gruppieren und sortieren");dialog.resize(1280,440);
    auto* layout=new QVBoxLayout(&dialog);layout->addWidget(new QLabel("Die Reihenfolge der Zeilen bestimmt die Gruppenstufen. Berechnungen im Gruppenfuß gelten jeweils für diese Gruppe.",&dialog));
    auto* table=new QTableWidget(0,12,&dialog);table->setObjectName("native-report-groups-list");table->setHorizontalHeaderLabels({"Feld","Sortierung","Gruppenkopf","Berechnung im Gruppenfuß (optional)","Kopf auf Folgeseiten","Gruppierung","Intervall","Zusammenhalten","Kumulierte Summe","Fußformat","Kopf: Neue Seite","Fuß: Neue Seite"});table->horizontalHeader()->setSectionResizeMode(3,QHeaderView::Stretch);table->horizontalHeader()->setSectionResizeMode(4,QHeaderView::ResizeToContents);table->horizontalHeader()->setSectionResizeMode(5,QHeaderView::ResizeToContents);table->horizontalHeader()->setSectionResizeMode(6,QHeaderView::ResizeToContents);table->horizontalHeader()->setSectionResizeMode(7,QHeaderView::ResizeToContents);table->horizontalHeader()->setSectionResizeMode(8,QHeaderView::ResizeToContents);table->horizontalHeader()->setSectionResizeMode(9,QHeaderView::ResizeToContents);table->horizontalHeader()->setSectionResizeMode(10,QHeaderView::ResizeToContents);table->horizontalHeader()->setSectionResizeMode(11,QHeaderView::ResizeToContents);table->setSelectionBehavior(QAbstractItemView::SelectRows);layout->addWidget(table,1);
    auto* actions=new QHBoxLayout;
    auto button=[&](const QString& title,const QString& name) {auto* item=new QPushButton(title,&dialog);item->setObjectName(name);actions->addWidget(item);return item;};
    auto* add=button("Hinzufügen","native-report-group-add");auto* remove=button("Entfernen","native-report-group-remove");auto* up=button("Nach oben","native-report-group-up");auto* down=button("Nach unten","native-report-group-down");actions->addStretch();layout->addLayout(actions);
    auto* status=new QLabel(&dialog);status->setWordWrap(true);layout->addWidget(status);
    const auto rowData=[&](int row) {QJsonObject result{{"field",qobject_cast<QComboBox*>(table->cellWidget(row,0))->currentText()},
        {"descending",qobject_cast<QComboBox*>(table->cellWidget(row,1))->currentIndex()==1},
        {"header",qobject_cast<QCheckBox*>(table->cellWidget(row,2))->isChecked()},
        {"footer_expression",qobject_cast<QLineEdit*>(table->cellWidget(row,3))->text().trimmed()},
        {"repeat_header",qobject_cast<QCheckBox*>(table->cellWidget(row,4))->isChecked()},
        {"group_on",qobject_cast<QComboBox*>(table->cellWidget(row,5))->currentData().toInt()},
        {"group_interval",qobject_cast<QSpinBox*>(table->cellWidget(row,6))->value()},
        {"keep_together",qobject_cast<QComboBox*>(table->cellWidget(row,7))->currentData().toInt()}};
        if(qobject_cast<QCheckBox*>(table->cellWidget(row,8))->isChecked())result.insert("footer_running_sum",true);
        const auto format=qobject_cast<QLineEdit*>(table->cellWidget(row,9))->text();if(!format.isEmpty())result.insert("footer_format",format);
        const auto headerBreak=qobject_cast<QComboBox*>(table->cellWidget(row,10))->currentData().toInt(),footerBreak=qobject_cast<QComboBox*>(table->cellWidget(row,11))->currentData().toInt();
        if(headerBreak)result.insert("header_force_new_page",headerBreak);if(footerBreak)result.insert("footer_force_new_page",footerBreak);return result;};
    const auto fill=[&](int row,const QJsonObject& item) {
        auto* field=new QComboBox(table);field->addItems(columns);const auto wanted=item.value("field").toString();int selected=-1;for(int index=0;index<columns.size();++index) if(columns[index].compare(wanted,Qt::CaseInsensitive)==0) selected=index;field->setCurrentIndex(wanted.isEmpty() ? 0 : selected);table->setCellWidget(row,0,field);
        auto* sort=new QComboBox(table);sort->addItems({"Aufsteigend","Absteigend"});sort->setCurrentIndex(item.value("descending").toBool() ? 1 : 0);table->setCellWidget(row,1,sort);
        auto* header=new QCheckBox(table);header->setAccessibleName("Gruppenkopf");header->setChecked(item.value("header").toBool(true));table->setCellWidget(row,2,header);
        auto* footer=new QLineEdit(item.value("footer_expression").toString(),table);footer->setPlaceholderText("=Count(*) oder =Sum([Feld])");table->setCellWidget(row,3,footer);
        auto* repeat=new QCheckBox(table);repeat->setAccessibleName("Gruppenkopf auf Folgeseiten wiederholen");repeat->setToolTip("Bei mehrseitigen Gruppen den Gruppenkopf auf jeder Folgeseite erneut anzeigen.");repeat->setChecked(item.value("repeat_header").toBool());table->setCellWidget(row,4,repeat);
        auto* mode=new QComboBox(table);mode->setAccessibleName("Gruppenbildung");
        mode->addItem("Jeder Wert",0);mode->addItem("Textanfang",1);mode->addItem("Jahr",2);
        mode->addItem("Quartal",3);mode->addItem("Monat",4);mode->addItem("Woche (US)",5);mode->addItem("Tag",6);
        mode->addItem("Stunde",7);mode->addItem("Minute",8);mode->addItem("Zahlenintervall (ab 0)",9);
        const int storedMode=item.value("group_on").toInt(0);
        if(mode->findData(storedMode)<0) mode->addItem("Nicht unterstützt",storedMode);
        mode->setCurrentIndex(mode->findData(storedMode));table->setCellWidget(row,5,mode);
        auto* interval=new QSpinBox(table);interval->setAccessibleName("Gruppenintervall");interval->setRange(1,std::numeric_limits<int>::max());
        interval->setValue(item.value("group_interval").toInt(1));interval->setToolTip("Text: Zeichenanzahl. Stunden/Minuten: Teiler von 24 bzw. 60. Zahlen: positive Intervallbreite (nichtnegative exakte Werte). Sonst 1.");
        table->setCellWidget(row,6,interval);
        auto* keep=new QComboBox(table);keep->setAccessibleName("Gruppe zusammenhalten");
        keep->addItem("Nein",0);keep->addItem("Ganze Gruppe",1);keep->addItem("Mit erstem Detail",2);
        const int storedKeep=item.value("keep_together").toInt(0);
        if(keep->findData(storedKeep)<0) keep->addItem("Nicht unterstützt",storedKeep);
        keep->setCurrentIndex(keep->findData(storedKeep));table->setCellWidget(row,7,keep);
        auto* running=new QCheckBox(table);running->setAccessibleName("Gruppenfuß kumuliert über alle Gruppen");running->setToolTip("Nur Sum([numerisches Feld]): addiert die Gruppensummen über alle Gruppen dieser Stufe.");running->setChecked(item.value("footer_running_sum").toBool());table->setCellWidget(row,8,running);
        auto* format=new QLineEdit(item.value("footer_format").toString(),table);format->setAccessibleName("Gruppenfuß-Zahlenformat");format->setPlaceholderText("0.0000");format->setMaxLength(1024);format->setToolTip("Optionales Format für Sum([numerisches Feld]) oder Count(*).");table->setCellWidget(row,9,format);
        const auto fillBreak=[&](int column,const char* key,const QString& name){
            auto* page=new QComboBox(table);page->setAccessibleName(name);
            page->addItem("Keine",0);page->addItem("Vor Abschnitt",1);page->addItem("Nach Abschnitt",2);page->addItem("Vor und nach",3);
            const auto stored=item.value(key).toInt(0);if(page->findData(stored)<0)page->addItem("Nicht unterstützt",stored);
            page->setCurrentIndex(page->findData(stored));page->setToolTip("Nur für vorhandene Gruppenabschnitte; nicht zusammen mit wiederholtem Kopf oder Gruppenzusammenhalt.");
            table->setCellWidget(row,column,page);
        };
        fillBreak(10,"header_force_new_page","Gruppenkopf: Seitenumbruch");fillBreak(11,"footer_force_new_page","Gruppenfuß: Seitenumbruch");
    };
    for(const auto& value:initial) {if(!value.isObject()) throw VbaRuntimeError(5,"Invalid stored report group");const int row=table->rowCount();table->insertRow(row);fill(row,value.toObject());}
    QObject::connect(add,&QPushButton::clicked,&dialog,[&] {if(table->rowCount()>=10) {status->setText("Höchstens zehn Gruppenstufen sind möglich.");return;}const int row=table->rowCount();table->insertRow(row);fill(row,{});table->setCurrentCell(row,0);});
    QObject::connect(remove,&QPushButton::clicked,&dialog,[&] {if(table->currentRow()>=0) table->removeRow(table->currentRow());});
    const auto move=[&](int direction) {const int row=table->currentRow(),target=row+direction;if(row<0 || target<0 || target>=table->rowCount()) return;const auto a=rowData(row),b=rowData(target);fill(row,b);fill(target,a);table->setCurrentCell(target,0);};
    QObject::connect(up,&QPushButton::clicked,&dialog,[&] {move(-1);});QObject::connect(down,&QPushButton::clicked,&dialog,[&] {move(1);});
    auto* buttons=new QDialogButtonBox(QDialogButtonBox::Ok|QDialogButtonBox::Cancel,&dialog);buttons->setObjectName("native-report-group-buttons");layout->addWidget(buttons);std::optional<QJsonArray> result;
    QObject::connect(buttons,&QDialogButtonBox::rejected,&dialog,&QDialog::reject);
    QObject::connect(buttons,&QDialogButtonBox::accepted,&dialog,[&] {try {guard();QJsonArray rows;for(int row=0;row<table->rowCount();++row) rows.append(rowData(row));(void)nativeReportGroups(rows,columns,groupTypes,dateGrouping);guard();result=rows;dialog.accept();}catch(const std::exception& error) {status->setText(QString::fromUtf8(error.what()));}});
    dialog.exec();guard();return result;
}
}
