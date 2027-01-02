#pragma once
#include "native_conditional_design.hpp"
#include <QCheckBox>
#include <QColorDialog>
#include <QComboBox>
#include <QDialog>
#include <QDialogButtonBox>
#include <QFormLayout>
#include <QGroupBox>
#include <QHBoxLayout>
#include <QScrollArea>
#include <QLabel>
#include <QLineEdit>
#include <QPushButton>
#include <QVBoxLayout>
#include <array>

namespace linaccess {
// Edit only the native design draft. Cancel never changes the saved document.
inline std::optional<QJsonObject> editNativeConditionalDesign(QWidget* parent,const AccessFormLayout& layout,const QJsonObject& original) {
    for(auto at=original.begin();at!=original.end();++at){
        if(!at.value().isArray()||at.value().toArray().isEmpty()||at.value().toArray().size()>3)throw VbaRuntimeError(3251,"Invalid existing conditional rule count");
        for(const auto& rule:at.value().toArray())if(!rule.isObject())throw VbaRuntimeError(5,"Invalid existing conditional rule");
    }
    const bool report=layout.kind==AccessDocumentKind::Report;
    QDialog dialog(parent);dialog.setObjectName("native-conditional-designer");dialog.setWindowTitle("Bedingte Formatierung");dialog.resize(720,580);
    auto* outer=new QVBoxLayout(&dialog);auto* target=new QComboBox(&dialog);target->setObjectName("conditional-target");
    QMap<QString,AccessVisualControl> choices;
    for(const auto& item:layout.controls)if((item.type=="TextBox"||(!report&&item.type=="ComboBox"&&!item.controlSource.trimmed().isEmpty()&&!item.controlSource.trimmed().startsWith('=')))&&(report?nativeConditionalReportTarget(layout,item):item.section=="Section")&&item.tabPageIndex<0&&item.optionGroupIndex<0&&item.backStyle==1&&!item.conditionalFormatSeen)choices.insert(item.name,item);
    for(auto at=choices.cbegin();at!=choices.cend();++at)target->addItem(at.key(),at.key());
    for(auto at=original.begin();at!=original.end();++at)if(!choices.contains(at.key()))target->addItem(at.key()+" (nicht mehr verfügbar)",at.key());
    outer->addWidget(new QLabel("Steuerelement:",&dialog));outer->addWidget(target);
    int ruleCount=0;auto* count=new QLabel(&dialog);count->setObjectName("conditional-count");
    auto* add=new QPushButton("Hinzufügen",&dialog);add->setObjectName("conditional-add");
    auto* remove=new QPushButton("Löschen…",&dialog);remove->setObjectName("conditional-delete");
    auto* countRow=new QHBoxLayout;countRow->addWidget(count);countRow->addStretch();countRow->addWidget(add);countRow->addWidget(remove);outer->addLayout(countRow);
    struct Row {QGroupBox *box;QComboBox *type,*op;QLineEdit *first,*second;QCheckBox *bold,*italic,*underline;QPushButton *fore,*back;};
    std::array<Row,3> rows{};
    auto* scroll=new QScrollArea(&dialog);scroll->setWidgetResizable(true);auto* page=new QWidget(scroll);auto* conditions=new QVBoxLayout(page);scroll->setWidget(page);outer->addWidget(scroll,1);
    const auto setColor=[](QPushButton* button,int color){
        button->setProperty("access_color",color);
        const QColor c(color&255,(color>>8)&255,(color>>16)&255);
        button->setStyleSheet("background-color:"+c.name()+";color:"+(c.lightness()<128?QString("white"):QString("black")));
    };
    for(int i=0;i<3;++i){
        auto& row=rows[i];const auto key=QString::number(i+1);
        row.box=new QGroupBox("Bedingung "+key,page);auto* grid=new QFormLayout(row.box);conditions->addWidget(row.box);
        row.type=new QComboBox(row.box);row.type->setObjectName("conditional-type-"+key);row.type->addItems({"Feldwert ist","Ausdruck ist"});if(!report)row.type->addItem("Feld hat Fokus");grid->addRow(row.type);
        row.op=new QComboBox(row.box);row.op->setObjectName("conditional-operator-"+key);row.op->addItems({"Zwischen","Nicht zwischen","Gleich","Ungleich","Größer als","Kleiner als","Größer oder gleich","Kleiner oder gleich"});grid->addRow(row.op);
        row.first=new QLineEdit(row.box);row.first->setObjectName("conditional-first-"+key);row.first->setMaxLength(512);grid->addRow("Wert / Ausdruck:",row.first);
        row.second=new QLineEdit(row.box);row.second->setObjectName("conditional-second-"+key);row.second->setMaxLength(512);grid->addRow("Zweiter Wert:",row.second);
        auto* style=new QHBoxLayout;row.bold=new QCheckBox("Fett",row.box);row.italic=new QCheckBox("Kursiv",row.box);row.underline=new QCheckBox("Unterstrichen",row.box);
        row.bold->setObjectName("conditional-bold-"+key);row.italic->setObjectName("conditional-italic-"+key);row.underline->setObjectName("conditional-underline-"+key);
        row.fore=new QPushButton("Schriftfarbe",row.box);row.back=new QPushButton("Hintergrund",row.box);row.fore->setObjectName("conditional-fore-"+key);row.back->setObjectName("conditional-back-"+key);
        for(auto* w:{static_cast<QWidget*>(row.bold),static_cast<QWidget*>(row.italic),static_cast<QWidget*>(row.underline),static_cast<QWidget*>(row.fore),static_cast<QWidget*>(row.back)})style->addWidget(w);grid->addRow(style);
        const auto update=[r=row]{r.first->setEnabled(r.type->currentIndex()!=2);r.op->setEnabled(r.type->currentIndex()==0);r.second->setEnabled(r.type->currentIndex()==0&&r.op->currentIndex()<2);};
        QObject::connect(row.type,&QComboBox::currentIndexChanged,&dialog,update);QObject::connect(row.op,&QComboBox::currentIndexChanged,&dialog,update);
        for(auto* button:{row.fore,row.back}) QObject::connect(button,&QPushButton::clicked,&dialog,[&,button]{const int v=button->property("access_color").toInt();auto c=QColorDialog::getColor(QColor(v&255,(v>>8)&255,(v>>16)&255),&dialog);if(c.isValid())setColor(button,c.red()|(c.green()<<8)|(c.blue()<<16));});
    }
    conditions->addStretch();
    auto* status=new QLabel(&dialog);status->setObjectName("conditional-status");status->setWordWrap(true);outer->addWidget(status);
    auto* buttons=new QDialogButtonBox(QDialogButtonBox::Ok|QDialogButtonBox::Cancel,&dialog);buttons->setObjectName("conditional-buttons");outer->addWidget(buttons);
    QJsonObject draft=original;QString active;
    const auto capture=[&]{if(active.isEmpty())return;QJsonArray rules;for(int i=0;i<ruleCount;++i){const auto& r=rows[i];QJsonObject rule{{"type",r.type->currentIndex()},{"font_bold",r.bold->isChecked()},{"font_italic",r.italic->isChecked()},{"font_underline",r.underline->isChecked()},{"fore_color",r.fore->property("access_color").toInt()},{"back_color",r.back->property("access_color").toInt()}};if(r.type->currentIndex()!=2)rule.insert("expression1",r.first->text());if(r.type->currentIndex()==0){rule.insert("operator",r.op->currentIndex());if(r.op->currentIndex()<2)rule.insert("expression2",r.second->text());}rules.append(rule);}if(rules.isEmpty())draft.remove(active);else draft.insert(active,rules);};
    const auto visibility=[&]{
        count->setText(QString("Bedingungen: %1 / 3").arg(ruleCount));
        add->setEnabled(!active.isEmpty()&&choices.contains(active)&&ruleCount<3);
        remove->setEnabled(ruleCount>0);
        for(int i=0;i<3;++i)rows[i].box->setVisible(i<ruleCount);
    };
    const auto load=[&]{active=target->currentData().toString();const auto rules=draft.value(active).toArray();const auto base=choices.value(active);ruleCount=static_cast<int>(rules.size());for(int i=0;i<3;++i){const auto r=(i<rules.size()?rules.at(i).toObject():QJsonObject{});auto& w=rows[i];w.type->setCurrentIndex(r.value("type").toInt());w.op->setCurrentIndex(r.value("operator").toInt(2));w.first->setText(r.value("expression1").toString());w.second->setText(r.value("expression2").toString());w.bold->setChecked(r.value("font_bold").toBool(base.font.weight.value_or(400)>=700));w.italic->setChecked(r.value("font_italic").toBool(base.font.italic.value_or(false)));w.underline->setChecked(r.value("font_underline").toBool(base.font.underline.value_or(false)));setColor(w.fore,r.value("fore_color").toInt(base.foreColor.value_or(0)&0xffffff));setColor(w.back,r.value("back_color").toInt(base.backColor.value_or(0xffffff)&0xffffff));w.first->setEnabled(w.type->currentIndex()!=2);w.op->setEnabled(w.type->currentIndex()==0);w.second->setEnabled(w.type->currentIndex()==0&&w.op->currentIndex()<2);}visibility();};
    QObject::connect(target,&QComboBox::currentIndexChanged,&dialog,[&]{capture();load();});
    QObject::connect(add,&QPushButton::clicked,&dialog,[&]{
        if(active.isEmpty()||!choices.contains(active)||ruleCount>=3)return;
        capture();auto rules=draft.value(active).toArray();rules.append(QJsonObject{});
        draft.insert(active,rules);load();rows[ruleCount-1].first->setFocus();
    });
    QObject::connect(remove,&QPushButton::clicked,&dialog,[&]{
        if(active.isEmpty()||ruleCount==0)return;
        capture();const auto rules=draft.value(active).toArray();
        QDialog deletion(&dialog);deletion.setObjectName("conditional-delete-dialog");deletion.setWindowTitle("Bedingungen löschen");
        auto* layout=new QVBoxLayout(&deletion);std::array<QCheckBox*,3> check{};
        for(int i=0;i<rules.size();++i){check[i]=new QCheckBox(QString("Bedingung %1").arg(i+1),&deletion);check[i]->setObjectName("conditional-delete-"+QString::number(i+1));layout->addWidget(check[i]);}
        auto* buttons=new QDialogButtonBox(QDialogButtonBox::Ok|QDialogButtonBox::Cancel,&deletion);buttons->setObjectName("conditional-delete-buttons");layout->addWidget(buttons);
        QObject::connect(buttons,&QDialogButtonBox::accepted,&deletion,&QDialog::accept);QObject::connect(buttons,&QDialogButtonBox::rejected,&deletion,&QDialog::reject);
        if(deletion.exec()!=QDialog::Accepted)return;QJsonArray retained;
        for(int i=0;i<rules.size();++i)if(!check[i]->isChecked())retained.append(rules.at(i));
        if(retained.isEmpty())draft.remove(active);else draft.insert(active,retained);load();
    });
    QObject::connect(buttons,&QDialogButtonBox::rejected,&dialog,&QDialog::reject);
    QObject::connect(buttons,&QDialogButtonBox::accepted,&dialog,[&]{capture();try{(void)nativeConditionalDesign(draft,layout,report);dialog.accept();}catch(const std::exception& e){status->setText(QString::fromUtf8(e.what()));}});
    if(target->count()==0){status->setText("Keine unterstützten Text- oder gebundenen Kombinationsfelder vorhanden.");}
    load();return dialog.exec()==QDialog::Accepted?std::optional<QJsonObject>(draft):std::nullopt;
}
}
