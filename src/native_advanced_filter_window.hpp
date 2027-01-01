#pragma once
#include "native_filter_criteria_window.hpp"
#include <QComboBox>
#include <QGridLayout>
#include <QHeaderView>
#include <QTableWidget>
#include <QSet>
#include <optional>

namespace linaccess {
struct NativeAdvancedFilterField {QString name;int column{},type{};bool sortable{};};
struct NativeAdvancedFilterResult {bool applied{},valid{};QString filter;QVector<QPair<int,Qt::SortOrder>> sort;QVariantList columns;};
struct NativeAdvancedFilterIO {
    std::function<bool(QWidget*,const NativeAdvancedFilterResult&)> save;
    std::function<std::optional<QVariantList>(QWidget*)> load;
};
inline NativeAdvancedFilterResult compileNativeAdvancedColumns(const QVector<NativeAdvancedFilterField>& fields,const QVariantList& columns) {
    constexpr int width=8,alternatives=8;
    if(columns.size()>width)throw VbaRuntimeError(3251,"Advanced design width unavailable");
    NativeAdvancedFilterResult next;QVector<QStringList> terms(alternatives);int last=-1;QVariantList state;QSet<int> sortKeys;
    for(int col=0;col<columns.size();++col) {
        const auto column=columns[col].toMap();bool colOk=false,sortOk=false;
        const int physicalColumn=column.value("column").toInt(&colOk),sort=column.value("sort").toInt(&sortOk);
        const auto fieldName=column.value("field").toString();
        if(!colOk||!sortOk||physicalColumn< -1||(sort!=-1&&sort!=int(Qt::AscendingOrder)&&sort!=int(Qt::DescendingOrder)))throw VbaRuntimeError(3420,"Invalid advanced grid field/sort");
        auto criteria=column.value("criteria").toStringList();if(criteria.size()>alternatives)throw VbaRuntimeError(3251,"Advanced criteria exceed bounds");
        while(criteria.size()<alternatives)criteria.append(QString{});
        bool hasCriterion=false;for(auto& text:criteria){text=text.trimmed();if(text.size()>8192)throw VbaRuntimeError(3251,"Advanced criterion too large");hasCriterion|=!text.isEmpty();}
        const auto found=std::find_if(fields.cbegin(),fields.cend(),[&](const auto& field){return field.column==physicalColumn;});
        if(physicalColumn<0) {
            if(!fieldName.isEmpty()||hasCriterion||sort>=0)throw VbaRuntimeError(5,"Choose a field for criteria or sort");
        }else {
            if(found==fields.cend()||found->name!=fieldName)throw VbaRuntimeError(3420,"Advanced filter field changed");
            last=col;
            if(sort>=0) {
                if(!found->sortable||sortKeys.contains(physicalColumn))throw VbaRuntimeError(3251,"Duplicate or unsupported sort field");
                sortKeys.insert(physicalColumn);next.sort.append({physicalColumn,static_cast<Qt::SortOrder>(sort)});
            }
            if(hasCriterion&&!found->type)throw VbaRuntimeError(3251,"Unsupported criteria field");
            for(int i=0;i<criteria.size();++i)if(!criteria[i].isEmpty()) {
                const auto criterion=QString::fromStdString(nativeBuildCriteria({VbaValue::string(found->name.toStdString()),VbaValue::integer(found->type),VbaValue::string(criteria[i].toStdString())}).asText());
                terms[i].append("("+criterion+")");
            }
        }
        state.append(QVariantMap{{"column",physicalColumn},{"field",fieldName},{"sort",sort},{"criteria",criteria}});
    }
    QStringList disjunction;for(const auto& row:terms)if(!row.isEmpty())disjunction.append("("+row.join(" AND ")+")");
    next.filter=disjunction.join(" OR ");if(next.filter.size()>32768)throw VbaRuntimeError(3251,"Advanced criteria exceed bounds");
    while(state.size()>last+1)state.removeLast();next.columns=state;next.valid=true;return next;
}

// A bounded Access-style QBE design grid for physical table datasheets.
// Each horizontal conjunction is an AND; successive criteria rows are OR.
// Sort is independent of predicates; distinct physical sort keys are
// ordered left to right and applied atomically with the typed filter.
inline NativeAdvancedFilterResult nativeAdvancedFilterWindow(QWidget* owner,const QString& title,
    const QVector<NativeAdvancedFilterField>& fields,const QVariantList& saved,bool compileOnClose=false,const NativeAdvancedFilterIO& io={}) {
    constexpr int width=8,alternatives=8,rows=2+alternatives;
    if(!owner||fields.isEmpty()||fields.size()>128||saved.size()>width)throw VbaRuntimeError(3251,"Advanced Filter/Sort scope unavailable");
    QSet<int> physical;QSet<QString> names;
    for(const auto& field:fields) {
        if(field.column<0||field.name.isEmpty()||physical.contains(field.column)||names.contains(field.name.toCaseFolded()))
            throw VbaRuntimeError(3251,"Advanced Filter/Sort field identity is ambiguous");
        physical.insert(field.column);names.insert(field.name.toCaseFolded());
    }
    QDialog dialog(owner);dialog.setObjectName("access-advanced-filter");dialog.setWindowTitle("Spezialfilter/Sortierung - "+title);dialog.resize(880,420);
    auto* layout=new QVBoxLayout(&dialog);
    auto* grid=new QTableWidget(rows,width,&dialog);grid->setObjectName("access-advanced-filter-grid");
    QStringList labels{"Feld","Sortierung","Kriterien"};for(int i=1;i<alternatives;++i)labels.append("Oder");
    grid->setVerticalHeaderLabels(labels);grid->horizontalHeader()->hide();grid->horizontalHeader()->setSectionResizeMode(QHeaderView::Interactive);grid->horizontalHeader()->setDefaultSectionSize(145);
    grid->verticalHeader()->setSectionResizeMode(QHeaderView::ResizeToContents);layout->addWidget(grid,1);
    struct Column {QComboBox* field{};QComboBox* sort{};QVector<QLineEdit*> criteria;};
    QVector<Column> columns;
    for(int col=0;col<width;++col) {
        Column column;
        column.field=new QComboBox(grid);column.field->setObjectName("advanced-field-"+QString::number(col));column.field->addItem("",-1);
        for(const auto& field:fields)column.field->addItem(field.name,field.column);
        column.sort=new QComboBox(grid);column.sort->setObjectName("advanced-sort-"+QString::number(col));column.sort->addItem("",-1);column.sort->addItem("Aufsteigend",int(Qt::AscendingOrder));column.sort->addItem("Absteigend",int(Qt::DescendingOrder));
        grid->setCellWidget(0,col,column.field);grid->setCellWidget(1,col,column.sort);
        for(int row=0;row<alternatives;++row) {
            auto* input=new QLineEdit(grid);input->setObjectName("advanced-criterion-"+QString::number(col)+"-"+QString::number(row));input->setMaxLength(8192);grid->setCellWidget(row+2,col,input);column.criteria.append(input);
        }
        columns.append(column);
    }
    const auto setColumns=[&](const QVariantList& state) {
        for(int col=0;col<columns.size();++col) {
            auto& column=columns[col];const auto prior=state.value(col).toMap();
            const int field=column.field->findData(prior.value("column",-1)),sort=column.sort->findData(prior.value("sort",-1));
            if(field<0||sort<0||column.field->itemText(field)!=prior.value("field").toString())throw VbaRuntimeError(3420,"Saved advanced filter field changed");
            column.field->setCurrentIndex(field);column.sort->setCurrentIndex(sort);
            const auto criteria=prior.value("criteria").toStringList();if(criteria.size()>alternatives)throw VbaRuntimeError(3251,"Saved advanced criteria exceed bounds");
            for(int i=0;i<alternatives;++i)column.criteria[i]->setText(criteria.value(i));
        }
    };
    setColumns(saved);
    auto* error=new QLabel(&dialog);error->setWordWrap(true);layout->addWidget(error);
    auto* buttons=new QDialogButtonBox(&dialog);auto* apply=buttons->addButton("Filter/Sortierung anwenden",QDialogButtonBox::AcceptRole);apply->setObjectName("access-advanced-filter-apply");auto* close=buttons->addButton("Schließen",QDialogButtonBox::RejectRole);layout->addWidget(buttons);
    NativeAdvancedFilterResult result;
    QObject::connect(close,&QPushButton::clicked,&dialog,&QDialog::reject);
    const auto compile=[&] {
        QVariantList state;
        for(const auto& column:columns){
            QStringList criteria;for(auto* input:column.criteria)criteria.append(input->text());
            state.append(QVariantMap{{"column",column.field->currentData()},{"field",column.field->currentText()},{"sort",column.sort->currentData()},{"criteria",criteria}});
        }
        return compileNativeAdvancedColumns(fields,state);
    };
    if(io.save) {
        auto* save=buttons->addButton("Als Abfrage speichern",QDialogButtonBox::ActionRole);save->setObjectName("advanced-save-query");
        QObject::connect(save,&QPushButton::clicked,&dialog,[&]{try{if(io.save(&dialog,compile()))error->setText("Abfrage gespeichert.");}
            catch(const VbaRuntimeError& problem){error->setText("Abfrage nicht gespeichert ("+QString::number(problem.number)+").");}
            catch(const std::exception&){error->setText("Abfrage nicht gespeichert.");}});
    }
    if(io.load) {
        auto* load=buttons->addButton("Aus Abfrage laden",QDialogButtonBox::ActionRole);load->setObjectName("advanced-load-query");
        QObject::connect(load,&QPushButton::clicked,&dialog,[&]{try{if(const auto state=io.load(&dialog)){const auto validated=compileNativeAdvancedColumns(fields,*state);setColumns(validated.columns);error->setText("Abfrage geladen.");}}
            catch(const VbaRuntimeError& problem){error->setText("Abfrage nicht geladen ("+QString::number(problem.number)+").");}
            catch(const std::exception&){error->setText("Abfrage nicht geladen.");}});
    }
    QObject::connect(apply,&QPushButton::clicked,&dialog,[&] {
        try{result=compile();dialog.accept();}
        catch(const VbaRuntimeError& problem){error->setText("Kriterien oder Sortierung nicht unterstützt ("+QString::number(problem.number)+").");}
    });
    result.applied=dialog.exec()==QDialog::Accepted;
    if(!result.applied&&compileOnClose)try{result=compile();}catch(const VbaRuntimeError&){result.valid=false;}
    return result;
}
}
