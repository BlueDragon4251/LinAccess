#pragma once
#include <QStyledItemDelegate>
#include "native_clock_keys.hpp"
#include "native_cell_editor.hpp"
#include "native_cell_zoom.hpp"
#include "access_table_model.hpp"
#include "access_table_view.hpp"
#include <QTableView>
#include <QMainWindow>
#include <QPointer>
#include <QLineEdit>
#include <QPersistentModelIndex>
#include <QVariant>
#include <limits>
namespace linaccess {
// QString EditRole keeps Currency out of the default two-decimal spin editor.
class AccessTableDelegate final : public QStyledItemDelegate {
public:
    using QStyledItemDelegate::QStyledItemDelegate;
    bool eventFilter(QObject* watched,QEvent* event) override {
        if(event->type()==QEvent::KeyPress) {
            const auto* key=static_cast<QKeyEvent*>(event);
            const auto modifiers=key->modifiers() & ~Qt::KeypadModifier;
            if(key->key()==Qt::Key_F && modifiers==Qt::ControlModifier) {
                for(auto* parent=qobject_cast<QWidget*>(watched);parent;parent=parent->parentWidget())
                    if(auto* view=dynamic_cast<AccessTableView*>(parent)) { (void)view->openFindDialog(); return true; }
            }
            if(key->key()==Qt::Key_F4 && modifiers==Qt::ShiftModifier) {
                for(auto* parent=qobject_cast<QWidget*>(watched);parent;parent=parent->parentWidget())
                    if(auto* view=dynamic_cast<AccessTableView*>(parent)) { (void)view->repeatFind(); return true; }
            }
            if((key->key()==Qt::Key_Return||key->key()==Qt::Key_Enter)&&modifiers==Qt::ControlModifier) {
                auto* line=qobject_cast<QLineEdit*>(watched);
                const auto cell=watched->property("la_cell_index").value<QPersistentModelIndex>();
                const auto* model=cell.isValid()?qobject_cast<const AccessTableModel*>(cell.model()):nullptr;
                QTableView* view=nullptr;
                for(auto* parent=line?line->parentWidget():nullptr;parent;parent=parent->parentWidget())
                    if((view=qobject_cast<QTableView*>(parent)))break;
                if(line&&line->isVisible()&&line->isEnabled()&&!line->isReadOnly()&&view&&view->isVisible()&&
                   model&&cell==view->currentIndex()&&(cell.flags()&Qt::ItemIsEditable)&&model->isTextColumn(cell.column())&&
                   !dynamic_cast<NativeLookupCellEditor*>(line)&&!dynamic_cast<NativeShortDateMaskEditor*>(line)&&
                   line->text().size()-line->selectedText().size()+2<=line->maxLength())
                    line->insert(QStringLiteral("\r\n"));
                return true;
            }
            const bool advance=(modifiers==Qt::NoModifier && (key->key()==Qt::Key_Return || key->key()==Qt::Key_Enter))
                || ((key->key()==Qt::Key_Tab || key->key()==Qt::Key_Backtab) && (modifiers==Qt::NoModifier || modifiers==Qt::ShiftModifier));
            if(advance) {
                QPointer<QWidget> editor=qobject_cast<QWidget*>(watched);
                const auto target=watched->property("la_cell_index").value<QPersistentModelIndex>();
                if(editor && target.isValid() && qobject_cast<const AccessTableModel*>(target.model())) {
                    if(!commitNativeCellEditor(editor,target) || !editor) return true;
                }
            }
            if(key->key()==Qt::Key_F2 && key->modifiers()==Qt::ShiftModifier) {
                QPointer<QLineEdit> editor=qobject_cast<QLineEdit*>(watched);
                const auto target=watched->property("la_cell_index").value<QPersistentModelIndex>();
                if(editor && target.isValid()) {
                    const auto result=nativeCellZoom(editor,editor->text(),editor->isReadOnly() || !target.flags().testFlag(Qt::ItemIsEditable));
                    if(editor && target.isValid() && result && (result->modified || result->text!=editor->text())) {
                        editor->setText(result->text); editor->setModified(true);
                    }
                    return true;
                }
            }
            if(key->key()==Qt::Key_F2 && key->modifiers()==Qt::NoModifier) {
                QPointer<QWidget> editor=qobject_cast<QWidget*>(watched);
                const auto target=watched->property("la_cell_index").value<QPersistentModelIndex>();
                if(editor && target.isValid() && qobject_cast<const AccessTableModel*>(target.model())) {
                    if(commitNativeCellEditor(editor,target) && editor) emit closeEditor(editor,QAbstractItemDelegate::NoHint);
                    return true;
                }
            }
            if(key->key()==Qt::Key_Space&&modifiers==(Qt::ControlModifier|Qt::AltModifier)) {
                QPointer<QWidget> editor=qobject_cast<QLineEdit*>(watched);
                const auto target=watched->property("la_cell_index").value<QPersistentModelIndex>();
                auto* typed=target.isValid()?qobject_cast<AccessTableModel*>(const_cast<QAbstractItemModel*>(target.model())):nullptr;
                auto* line=qobject_cast<QLineEdit*>(editor.data());QPointer<QTableView> view;
                for(auto* parent=line?line->parentWidget():nullptr;parent;parent=parent->parentWidget())
                    if((view=qobject_cast<QTableView*>(parent)))break;
                if(line&&line->isVisible()&&line->isEnabled()&&!line->isReadOnly()&&typed&&view&&view->isVisible()&&
                   !dynamic_cast<NativeLookupCellEditor*>(line)&&!dynamic_cast<NativeShortDateMaskEditor*>(line)&&
                   view->currentIndex()==target&&!view->isRowHidden(target.row())&&!view->isColumnHidden(target.column())&&
                   typed->insertExplicitDefault(target)&&editor&&view&&target.isValid()&&view->currentIndex()==target)
                    setEditorData(editor,target);
                return true;
            }
            if(key->key()==Qt::Key_Apostrophe && (key->modifiers() & ~Qt::KeypadModifier)==Qt::ControlModifier) {
                QPointer<QWidget> editor=qobject_cast<QLineEdit*>(watched);
                const auto target=watched->property("la_cell_index").value<QPersistentModelIndex>();
                auto* typed=target.isValid() ? qobject_cast<AccessTableModel*>(const_cast<QAbstractItemModel*>(target.model())) : nullptr;
                auto* line=qobject_cast<QLineEdit*>(editor.data());
                QTableView* view=nullptr;
                for(auto* parent=editor ? editor->parentWidget() : nullptr;parent;parent=parent->parentWidget())
                    if((view=qobject_cast<QTableView*>(parent))) break;
                if(line && line->isEnabled() && !line->isReadOnly() && typed && view && target.row()>0
                    && !view->isRowHidden(target.row()-1) && !view->isColumnHidden(target.column())
                    && typed->repeatPreviousValue(target) && editor) setEditorData(editor,target);
                return true;
            }
        }
        if(event->type()==QEvent::KeyPress) if(const auto text=nativeClockKeyText(*static_cast<QKeyEvent*>(event))) {
            auto* editor=qobject_cast<QLineEdit*>(watched);
            const auto index=watched->property("la_cell_index").value<QPersistentModelIndex>();
            if(editor && editor->isEnabled() && !editor->isReadOnly() && index.isValid() && index.flags().testFlag(Qt::ItemIsEditable)) {
                if(auto* date=dynamic_cast<NativeShortDateMaskEditor*>(editor))(void)date->insertClockDate(index,*text);
                else if(editor->text().size()-editor->selectedText().size()+text->size()<=editor->maxLength())editor->insert(*text);
            }
            return true;
        }
        return QStyledItemDelegate::eventFilter(watched,event);
    }
    void setEditorData(QWidget* editor,const QModelIndex& index) const override {
        if(auto* lookup=dynamic_cast<NativeLookupCellEditor*>(editor)){lookup->initialize(index.data(Qt::EditRole));return;}
        if(auto* date=dynamic_cast<NativeShortDateMaskEditor*>(editor)){date->initialize(index.data(Qt::EditRole));return;}
        QStyledItemDelegate::setEditorData(editor,index);
    }
    void setModelData(QWidget* editor,QAbstractItemModel* model,const QModelIndex& index) const override {
        if(auto* lookup=dynamic_cast<NativeLookupCellEditor*>(editor)){(void)lookup->commit(index);return;}
        if(auto* date=dynamic_cast<NativeShortDateMaskEditor*>(editor)){(void)date->commit(index);return;}
        if(nativeCellEditorChanged(editor,index)) QStyledItemDelegate::setModelData(editor,model,index);
    }
    QWidget* createEditor(QWidget* parent,const QStyleOptionViewItem& option,const QModelIndex& index) const override {
        QWidget* editor=nullptr;
        if(const auto* model=qobject_cast<const AccessTableModel*>(index.model())) {
            if(const auto lookup=model->lookupChoices(index))editor=new NativeLookupCellEditor(parent,*lookup);
            else if(model->hasOriginalShortDateMask(index))editor=new NativeShortDateMaskEditor(parent);
        }
        if(!editor)editor=QStyledItemDelegate::createEditor(parent,option,index);
        if(editor) {
            editor->setProperty("la_cell_index",QVariant::fromValue(QPersistentModelIndex(index)));
            for(auto* ancestor=parent;ancestor;ancestor=ancestor->parentWidget())
                if(auto* owner=qobject_cast<QMainWindow*>(ancestor)) { editor->installEventFilter(owner); break; }
        }
        if(auto* text=qobject_cast<QLineEdit*>(editor)) text->setMaxLength(std::numeric_limits<int>::max());
        return editor;
    }
};
}
