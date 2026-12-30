#pragma once
#include <QLineEdit>
#include <QComboBox>
#include <QSignalBlocker>
#include <QStandardItemModel>
#include <QTableView>
#include <QHeaderView>
#include <limits>
#include "access_table_model.hpp"
#include <QMetaProperty>
#include <QModelIndex>
#include <QAbstractItemModel>
namespace linaccess {
// This editor's user-visible text is never a stored key. The key stays in
// itemData, and the original selection index is tracked independently.
class NativeLookupCellEditor final : public QComboBox {
public:
    NativeLookupCellEditor(QWidget* parent,const NativeTableLookup& lookup):QComboBox(parent),freeText_(lookup.allowFreeText) {
        setObjectName("native-table-lookup-editor");setEditable(freeText_);
        if(freeText_){setInsertPolicy(QComboBox::NoInsert);setCompleter(nullptr);lineEdit()->setMaxLength(std::numeric_limits<int>::max());}
        auto* choices=new QStandardItemModel(this);choices->setColumnCount(lookup.visibleWidths.size());
        const auto add=[&](const QStringList& display,const QVariant& key,const QStringList& witness){
            QList<QStandardItem*> cells;
            for(int col=0;col<lookup.visibleWidths.size();++col){auto* cell=new QStandardItem(display.value(col));cell->setEditable(false);cells.append(cell);}
            cells[0]->setData(key,Qt::UserRole);cells[0]->setData(witness,Qt::UserRole+1);choices->appendRow(cells);
        };
        add({QStringLiteral("(Null)")},QVariant{},{});
        for(const auto& item:lookup.choices)add(item.displayCells,item.key,item.witness);
        setModel(choices);setModelColumn(0);
        if(lookup.visibleWidths.size()>1) {
            auto* popup=new QTableView(this);popup->setSelectionBehavior(QAbstractItemView::SelectRows);
            popup->setSelectionMode(QAbstractItemView::SingleSelection);popup->setEditTriggers(QAbstractItemView::NoEditTriggers);
            popup->verticalHeader()->hide();popup->horizontalHeader()->hide();popup->setShowGrid(false);popup->setWordWrap(true);
            setView(popup);int width=0;
            for(int col=0;col<lookup.visibleWidths.size();++col){const int pixels=qMax(24,lookup.visibleWidths[col]);popup->setColumnWidth(col,pixels);width+=pixels;}
            popup->setMinimumWidth(qMin(1200,width+24));
            for(int row=0;row<lookup.choices.size();++row) {
                int lines=1;for(auto text:lookup.choices[row].displayCells){text.replace("\r\n","\n");text.replace('\r','\n');lines=qMax(lines,static_cast<int>(text.count('\n'))+1);}
                if(lines>1)popup->setRowHeight(row+1,qMin(240,popup->verticalHeader()->defaultSectionSize()*lines));
            }
        }
        if(freeText_) {
            connect(lineEdit(),&QLineEdit::textEdited,this,[this](const QString& text){typed_=true;typedText_=text;});
            connect(view(),&QAbstractItemView::pressed,this,[this]{typed_=false;});
            connect(this,qOverload<int>(&QComboBox::activated),this,[this](int selected) {
                // Enter on a typed exact match can also emit activated.
                // Preserve deliberate text (including a literal "(Null)")
                // unless the user actually changed the selected item.
                if(typed_&&lineEdit()->text()==typedText_)return;
                typed_=false;if(selected==0)lineEdit()->clear();
            });
        }
    }
    void initialize(const QVariant& key) {
        const QSignalBlocker blocker(this);
        int selected=key.isNull()?0:-1;
        if(!key.isNull())for(int i=1;i<count();++i)if(nativeReportLookupKey(itemData(i))==nativeReportLookupKey(key)){selected=i;break;}
        setCurrentIndex(selected);initial_=selected;original_=key;typed_=false;
        if(freeText_ && (selected<0 || key.isNull()))lineEdit()->setText(key.isNull()?QString{}:key.toString());
    }
    bool changed() const {
        if(freeText_&&typed_)return original_.isNull()||lineEdit()->text()!=original_.toString();
        return currentIndex()>=0&&currentIndex()!=initial_;
    }
    bool commit(const QModelIndex& target) {
        if(!changed())return true;
        auto* model=qobject_cast<AccessTableModel*>(const_cast<QAbstractItemModel*>(target.model()));
        if(!model)return false;
        const bool accepted=freeText_&&typed_?model->commitLookupText(target,lineEdit()->text()):
            model->commitLookupChoice(target,currentData(),currentData(Qt::UserRole+1).toStringList());
        if(!accepted)return false;
        initialize(target.data(Qt::EditRole));return true;
    }
private:int initial_{-1};bool freeText_{},typed_{};QVariant original_;QString typedText_;
};
inline bool nativeCellEditorChanged(QWidget* editor,const QModelIndex& target) {
    if(!editor || !target.isValid()) return true;
    if(const auto* lookup=dynamic_cast<NativeLookupCellEditor*>(editor))return lookup->changed();
    const auto property=editor->metaObject()->userProperty();
    if(!property.isValid()) return true;
    const auto value=property.read(editor),original=target.data(Qt::EditRole);
    // An untouched empty editor must retain SQL NULL. Explicit user editing to
    // empty text can still request a distinct empty string for a text column.
    if(auto* line=qobject_cast<QLineEdit*>(editor);line && original.isNull() && line->isModified()) return true;
    return value!=original && value.toString()!=original.toString();
}
inline bool commitNativeCellEditor(QWidget* editor,const QModelIndex& target) {
    if(!editor || !target.isValid()) return false;
    if(auto* lookup=dynamic_cast<NativeLookupCellEditor*>(editor))return lookup->commit(target);
    const auto property=editor->metaObject()->userProperty();
    if(!property.isValid()) return false;
    return !nativeCellEditorChanged(editor,target)
        || const_cast<QAbstractItemModel*>(target.model())->setData(target,property.read(editor),Qt::EditRole);
}

}
