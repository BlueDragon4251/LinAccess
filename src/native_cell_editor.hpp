#pragma once
#include <QLineEdit>
#include <QComboBox>
#include <QSignalBlocker>
#include "access_table_model.hpp"
#include <QMetaProperty>
#include <QModelIndex>
#include <QAbstractItemModel>
namespace linaccess {
// This editor's user-visible text is never a stored key. The key stays in
// itemData, and the original selection index is tracked independently.
class NativeLookupCellEditor final : public QComboBox {
public:
    NativeLookupCellEditor(QWidget* parent,const NativeTableLookup& lookup):QComboBox(parent) {
        setObjectName("native-table-lookup-editor");setEditable(false);
        addItem(QStringLiteral("(Null)"),QVariant{});
        for(const auto& item:lookup.choices)addItem(item.caption,item.key);
    }
    void initialize(const QVariant& key) {
        const QSignalBlocker blocker(this);
        int selected=key.isNull()?0:-1;
        if(!key.isNull())for(int i=1;i<count();++i)if(nativeReportLookupKey(itemData(i))==nativeReportLookupKey(key)){selected=i;break;}
        setCurrentIndex(selected);initial_=selected;
    }
    bool changed() const {return currentIndex()>=0&&currentIndex()!=initial_;}
    bool commit(const QModelIndex& target) {
        if(!changed())return true;
        auto* model=qobject_cast<AccessTableModel*>(const_cast<QAbstractItemModel*>(target.model()));
        if(!model || !model->commitLookupChoice(target,currentData(),currentIndex()==0?QString{}:currentText()))return false;
        initial_=currentIndex();return true;
    }
private:int initial_{-1};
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
