#pragma once
#include "native_build_criteria.hpp"
#include "native_find_value.hpp"
#include <QDialog>
#include <QDialogButtonBox>
#include <QFont>
#include <QLabel>
#include <QLineEdit>
#include <QPushButton>
#include <QScrollArea>
#include <QTabWidget>
#include <QVBoxLayout>
#include <functional>
#include <optional>

namespace linaccess {
inline int nativeCriteriaDaoType(const QString& type) {
    switch(nativeFindFieldKind(type)) {
        case NativeFindFieldKind::Text:return 10;
        case NativeFindFieldKind::Currency:return 5;
        case NativeFindFieldKind::Date:return 8;
        case NativeFindFieldKind::Boolean:return 1;
        case NativeFindFieldKind::Number:
            if(type=="INTEGER1"||type=="TINYINT")return 2;
            if(type=="INTEGER2"||type=="SMALLINT")return 3;
            if(type=="INTEGER4"||type=="INTEGER"||type=="INT"||type=="LONG")return 4;
            return 0;
        default:return 0;
    }
}
struct NativeCriteriaField {QString key,field;QRect rect;QFont font;int type;bool enabled;};
struct NativeCriteriaLabel {QString text;QRect rect;QFont font;Qt::Alignment alignment;bool wrap;};
struct NativeCriteriaWindowResult {bool applied{},valid{};QString filter;QVariantList rows;};
struct NativeCriteriaIO {
    std::function<bool(QWidget*,const NativeCriteriaWindowResult&)> save;
    std::function<std::optional<QVariantList>(QWidget*)> load;
};

// This is an independent criteria surface. It never writes the record or
// invokes form events. The caller provides and revalidates the concrete
// source/layout, and applies the returned typed predicate through its own
// existing filter controller.
inline NativeCriteriaWindowResult nativeFilterCriteriaWindow(QWidget* owner,const QString& title,QSize surfaceSize,
    const QVector<NativeCriteriaField>& fields,const QVector<NativeCriteriaLabel>& labels,const QVariantList& saved,bool compileOnClose=false,const NativeCriteriaIO& io={}) {
    if(!owner||surfaceSize.width()<1||surfaceSize.height()<1||surfaceSize.width()>16384||surfaceSize.height()>16384||fields.isEmpty()||fields.size()>128||
       std::none_of(fields.cbegin(),fields.cend(),[](const auto& field){return field.enabled;}))throw VbaRuntimeError(3251,"No supported fields for Filter By Form");
    if(saved.size()>16)throw VbaRuntimeError(3251,"Filter By Form criteria limit exceeded");
    const auto validateRows=[&](const QVariantList& state){
        if(state.size()>16)throw VbaRuntimeError(3251,"Filter By Form criteria limit exceeded");
        for(const auto& entry:state){const auto values=entry.toMap();for(auto it=values.cbegin();it!=values.cend();++it)
            if(!it.value().toString().isEmpty()&&std::none_of(fields.cbegin(),fields.cend(),[&](const auto& field){return field.key==it.key()&&field.enabled;}))
                throw VbaRuntimeError(3420,"Saved filter field is unavailable");}
    };validateRows(saved);
    QDialog dialog(owner);dialog.setObjectName("access-filter-by-form");dialog.setWindowTitle("Formularbasierter Filter - "+title);dialog.resize(qBound(420,surfaceSize.width()+40,900),qBound(260,surfaceSize.height()+100,700));
    auto* layout=new QVBoxLayout(&dialog);auto* tabs=new QTabWidget(&dialog);tabs->setObjectName("access-filter-by-form-tabs");layout->addWidget(tabs,1);
    auto* errorLabel=new QLabel(&dialog);errorLabel->setWordWrap(true);layout->addWidget(errorLabel);
    auto* buttons=new QDialogButtonBox(&dialog);auto* apply=buttons->addButton("Filter/Sortierung anwenden",QDialogButtonBox::AcceptRole);apply->setObjectName("access-filter-by-form-apply");auto* close=buttons->addButton("Schließen",QDialogButtonBox::RejectRole);layout->addWidget(buttons);
    QVector<QMap<QString,QLineEdit*>> rows;std::function<void(const QVariantMap&)> addTab;
    addTab=[&](const QVariantMap& values) {
        if(rows.size()>=16)return;const int index=rows.size();
        auto* scroll=new QScrollArea(tabs);auto* surface=new QWidget;surface->setMinimumSize(surfaceSize);surface->resize(surfaceSize);scroll->setWidget(surface);tabs->addTab(scroll,index==0?"Suchen nach":"Oder");
        for(const auto& label:labels) {auto* copy=new QLabel(label.text,surface);copy->setGeometry(label.rect);copy->setFont(label.font);copy->setAlignment(label.alignment);copy->setWordWrap(label.wrap);}
        QMap<QString,QLineEdit*> editors;
        for(const auto& field:fields) {auto* input=new QLineEdit(surface);input->setObjectName("access-filter-by-form-"+field.key);input->setAccessibleName(field.field);input->setGeometry(field.rect);input->setFont(field.font);input->setMaxLength(8192);input->setText(values.value(field.key).toString());input->setEnabled(field.enabled);editors.insert(field.key,input);}
        rows.append(editors);
        for(auto* input:editors)QObject::connect(input,&QLineEdit::textChanged,&dialog,[&,index](const QString& text){if(index==rows.size()-1&&!text.trimmed().isEmpty()&&rows.size()<16)addTab({});});
    };
    const auto setRows=[&](const QVariantList& state){
        validateRows(state);
        while(tabs->count()){auto* old=tabs->widget(0);tabs->removeTab(0);delete old;}
        rows.clear();for(const auto& value:state)addTab(value.toMap());if(rows.isEmpty())addTab({});if(rows.size()<16)addTab({});
    };setRows(saved);
    NativeCriteriaWindowResult result;
    QObject::connect(close,&QPushButton::clicked,&dialog,&QDialog::reject);
    const auto compileCriteria=[&] {
        QStringList alternatives;QVariantList criteria;
        for(const auto& row:rows) {QStringList terms;QVariantMap values;
            for(const auto& field:fields) {if(!field.enabled)continue;const auto text=row.value(field.key)->text().trimmed();if(text.isEmpty())continue;
                const auto term=QString::fromStdString(nativeBuildCriteria({VbaValue::string(field.field.toStdString()),VbaValue::integer(field.type),VbaValue::string(text.toStdString())}).asText());terms.append("("+term+")");values.insert(field.key,text);}
            if(!terms.isEmpty()){alternatives.append("("+terms.join(" AND ")+")");criteria.append(values);}
        }
        const auto filter=alternatives.join(" OR ");if(filter.size()>32768)throw VbaRuntimeError(3251,"Filter By Form criteria too large");
        result.filter=filter;result.rows=criteria;result.valid=true;
    };
    QObject::connect(apply,&QPushButton::clicked,&dialog,[&] {try{compileCriteria();dialog.accept();}catch(const VbaRuntimeError& error){errorLabel->setText("Kriterium nicht unterstützt ("+QString::number(error.number)+").");}});
    if(io.save) {
        auto* save=buttons->addButton("Als Abfrage speichern",QDialogButtonBox::ActionRole);save->setObjectName("filter-by-form-save-query");
        QObject::connect(save,&QPushButton::clicked,&dialog,[&]{try{compileCriteria();if(io.save(&dialog,result))errorLabel->setText("Abfrage gespeichert.");}
            catch(const VbaRuntimeError& error){errorLabel->setText("Abfrage nicht gespeichert ("+QString::number(error.number)+").");}
            catch(const std::exception&){errorLabel->setText("Abfrage nicht gespeichert.");}});
    }
    if(io.load) {
        auto* load=buttons->addButton("Aus Abfrage laden",QDialogButtonBox::ActionRole);load->setObjectName("filter-by-form-load-query");
        QObject::connect(load,&QPushButton::clicked,&dialog,[&]{try{if(const auto state=io.load(&dialog)){setRows(*state);errorLabel->setText("Abfrage geladen.");}}
            catch(const VbaRuntimeError& error){errorLabel->setText("Abfrage nicht geladen ("+QString::number(error.number)+").");}
            catch(const std::exception&){errorLabel->setText("Abfrage nicht geladen.");}});
    }
    result.applied=dialog.exec()==QDialog::Accepted;
    if(!result.applied&&compileOnClose)try{compileCriteria();}catch(const VbaRuntimeError&){result.valid=false;}
    return result;
}
}
