#pragma once
#include <QAction>
#include "access_table_view.hpp"
#include "native_query_view.hpp"
#include "access_form_preview.hpp"
#include <functional>
#include <QMainWindow>
#include <QStatusBar>
#include <QApplication>
#include <QClipboard>
#include <QKeyEvent>
#include <QLineEdit>
#include <QMenuBar>
#include <QMenu>
#include <QMimeData>
#include <QPlainTextEdit>
#include <QPointer>
#include <QTextEdit>
#include <QTextDocument>
#include <memory>
namespace linaccess {
inline QTableView* nativeEditFocusedFormGrid(AccessFormPreview* form,QWidget* owner,QMenu* menu) {
    if(!form)return nullptr;
    auto* grid=form->findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    if(!grid||!grid->isVisible())return nullptr;
    auto* focus=QApplication::focusWidget();
    const auto* remembered=form->focusWidget();
    if(remembered!=grid&&remembered!=grid->viewport()&&form->window())remembered=form->window()->focusWidget();
    const auto* menuBar=qobject_cast<QMainWindow*>(owner);
    const bool menuFocus=!focus||focus==owner||focus==menu||
        (menuBar&&focus==menuBar->menuBar())||(focus&&menu->isAncestorOf(focus));
    return (focus==grid||focus==grid->viewport()||
        (menuFocus&&(remembered==grid||remembered==grid->viewport())))?grid:nullptr;
}
inline QLineEdit* nativeEditFocusedFormText(AccessFormPreview* form,QWidget* owner,QMenu* menu) {
    if(!form)return nullptr;
    auto* focus=QApplication::focusWidget();
    if(auto* editor=form->clipboardTextEditor(focus))return editor;
    const auto* main=qobject_cast<QMainWindow*>(owner);
    const bool menuFocus=!focus||focus==owner||focus==menu||
        (main&&focus==main->menuBar())||(focus&&menu->isAncestorOf(focus));
    if(!menuFocus)return nullptr;
    // A validated active form may be a separate top-level window.
    // MainWindow::isAncestorOf() intentionally cannot establish that scope.
    if(auto* editor=form->clipboardTextEditor(form->focusWidget()))return editor;
    return form->window()?form->clipboardTextEditor(form->window()->focusWidget()):nullptr;
}
inline QMenu* addNativeEditMenu(QMenuBar* bar,QWidget* owner,
    std::function<QPointer<AccessFormPreview>()> activeForm={}) {
    auto* menu=bar->addMenu("&Bearbeiten"); menu->setObjectName("native-edit-menu");
    auto target=std::make_shared<QPointer<QWidget>>();
    auto formTarget=std::make_shared<QPointer<AccessFormPreview>>();
    struct FormTextTarget {bool selected{};QPointer<QLineEdit> editor;};
    auto formText=std::make_shared<FormTextTarget>();
    struct Command { const char* id; const char* label; Qt::Key key; Qt::KeyboardModifiers modifiers; };
    const Command commands[]{
        {"undo","&Rückgängig\tStrg+Z",Qt::Key_Z,Qt::ControlModifier},
        {"redo","&Wiederholen\tStrg+Y",Qt::Key_Y,Qt::ControlModifier},
        {"cut","&Ausschneiden\tStrg+X",Qt::Key_X,Qt::ControlModifier},
        {"copy","&Kopieren\tStrg+C",Qt::Key_C,Qt::ControlModifier},
        {"paste","&Einfügen\tStrg+V",Qt::Key_V,Qt::ControlModifier},
        {"paste-append","Datensätze &anfügen",Qt::Key_unknown,Qt::NoModifier},
        {"delete","&Löschen\tEntf",Qt::Key_Delete,Qt::NoModifier},
        {"select-all","&Alles markieren\tStrg+A",Qt::Key_A,Qt::ControlModifier}
    };
    for(const auto& command:commands) {
        if(QByteArray(command.id)=="cut" || QByteArray(command.id)=="select-all") menu->addSeparator();
        auto* action=menu->addAction(QString::fromUtf8(command.label));
        action->setObjectName("edit-"+QString::fromLatin1(command.id)); action->setEnabled(false);
        // Display shortcuts without capturing the controls' actual key routing.
        QObject::connect(action,&QAction::triggered,menu,[owner,menu,target,formTarget,formText,activeForm,command] {
            if(formText->selected) {
                const auto form=activeForm?activeForm():QPointer<AccessFormPreview>{};
                auto* editor=formText->editor.data();
                if(!form||form!=*formTarget||!editor||nativeEditFocusedFormText(form,owner,menu)!=editor)return;
                const auto id=QByteArray(command.id);
                const int code=id=="cut"?189:id=="copy"?190:id=="paste"?191:0;
                if(!code||!form->canRunFormTextEditCommand(code,editor))return;
                try{form->runFormTextEditCommand(code,editor);}
                catch(const VbaRuntimeError& error) {
                    if(auto* main=qobject_cast<QMainWindow*>(owner))main->statusBar()->showMessage(
                        QString("Formularbefehl nicht durchgeführt (%1).").arg(error.number),10000);
                }
                return;
            }
            if(*formTarget) {
                const auto form=activeForm?activeForm():QPointer<AccessFormPreview>{};
                if(!form||form!=*formTarget)return;
                const auto id=QByteArray(command.id);
                const int code=id=="copy"?190:id=="paste"?191:id=="paste-append"?38:id=="select-all"?109:id=="undo"?292:0;
                if(!code||!form->canRunFormDatasheetEditCommand(code))return;
                try{form->runFormDatasheetEditCommand(code);}
                catch(const VbaRuntimeError& error) {
                    if(auto* main=qobject_cast<QMainWindow*>(owner))main->statusBar()->showMessage(
                        QString("Formularbefehl nicht durchgeführt (%1).").arg(error.number),10000);
                }
                return;
            }
            QPointer<QWidget> receiver=*target;
            if(!receiver || !owner->isAncestorOf(receiver) || !receiver->isEnabled()) return;
            if(QByteArray(command.id)=="paste-append") {
                if(auto* table=dynamic_cast<AccessTableView*>(receiver.data());table&&table->canAppendRecords())table->pasteSelection(true);
                return;
            }
            QKeyEvent press(QEvent::KeyPress,command.key,command.modifiers);
            QApplication::sendEvent(receiver,&press);
            if(receiver) { QKeyEvent release(QEvent::KeyRelease,command.key,command.modifiers); QApplication::sendEvent(receiver,&release); }
        });
    }
    QObject::connect(menu,&QMenu::aboutToShow,menu,[owner,menu,target,formTarget,formText,activeForm] {
        auto* focus=QApplication::focusWidget();
        *formTarget=nullptr;formText->selected=false;formText->editor=nullptr;
        if(const auto form=activeForm?activeForm():QPointer<AccessFormPreview>{}) {
            if(auto* editor=nativeEditFocusedFormText(form,owner,menu)) {
                *formTarget=form;*target=nullptr;formText->selected=true;formText->editor=editor;
                for(auto* action:menu->actions()) {
                    const auto id=action->objectName();
                    if(!id.startsWith("edit-"))continue;
                    const int code=id=="edit-cut"?189:id=="edit-copy"?190:id=="edit-paste"?191:0;
                    action->setEnabled(code&&form->canRunFormTextEditCommand(code,editor));
                }
                return;
            }
            if(nativeEditFocusedFormGrid(form,owner,menu)) {
                *formTarget=form;
                *target=nullptr;
                for(auto* action:menu->actions()) {
                    const auto id=action->objectName();
                    if(!id.startsWith("edit-"))continue;
                    const int code=id=="edit-copy"?190:id=="edit-paste"?191:id=="edit-paste-append"?38:id=="edit-select-all"?109:id=="edit-undo"?292:0;
                    action->setEnabled(code&&form->canRunFormDatasheetEditCommand(code));
                }
                return;
            }
        }
        if(!focus || !menu->isAncestorOf(focus)) *target=focus && owner->isAncestorOf(focus) ? focus : nullptr;
        auto* widget=target->data();
        bool readable=false,writable=false,selection=false,undo=false,redo=false,content=false,forward=false,tablePaste=false,tableAppend=false,tableCut=false,rangeUndo=false,rangeRedo=false;
        if(auto* line=qobject_cast<QLineEdit*>(widget)) {
            readable=line->echoMode()==QLineEdit::Normal; writable=!line->isReadOnly();
            selection=line->hasSelectedText(); undo=line->isUndoAvailable(); redo=line->isRedoAvailable();
            content=!line->text().isEmpty(); forward=line->cursorPosition()<line->text().size();
        } else if(auto* plain=qobject_cast<QPlainTextEdit*>(widget)) {
            readable=true; writable=!plain->isReadOnly(); selection=plain->textCursor().hasSelection();
            undo=plain->document()->isUndoAvailable(); redo=plain->document()->isRedoAvailable();
            content=!plain->document()->isEmpty(); forward=!plain->textCursor().atEnd();
        } else if(auto* rich=qobject_cast<QTextEdit*>(widget)) {
            readable=true; writable=!rich->isReadOnly(); selection=rich->textCursor().hasSelection();
            undo=rich->document()->isUndoAvailable(); redo=rich->document()->isRedoAvailable();
            content=!rich->document()->isEmpty(); forward=!rich->textCursor().atEnd();
        }
        if(auto* table=dynamic_cast<AccessTableView*>(widget);table && table->model()) {
            readable=true; selection=table->selectionModel() && table->selectionModel()->hasSelection();
            content=table->model()->rowCount()>0 && table->model()->columnCount()>0;
            tablePaste=table->canPasteSelection();tableAppend=table->canAppendRecords();tableCut=table->canCutSelection();
            if(auto* model=qobject_cast<AccessTableModel*>(table->model())) {rangeUndo=model->canUndoBlock();rangeRedo=model->canRedoBlock();}
        }
        if(auto* query=dynamic_cast<NativeQueryView*>(widget);query && query->model()) {
            readable=true; selection=query->selectionModel() && query->selectionModel()->hasSelection();
            content=query->model()->rowCount()>0 && query->model()->columnCount()>0;
        }
        const auto* clipboard=QApplication::clipboard()->mimeData();
        for(auto* action:menu->actions()) {
            const auto id=action->objectName();
            const bool enabled=id=="edit-undo" ? (writable && undo) || rangeUndo : id=="edit-redo" ? (writable && redo) || rangeRedo
                : id=="edit-copy" ? readable && selection : id=="edit-cut" ? (readable && writable && selection) || tableCut
                : id=="edit-paste" ? (writable || tablePaste) && clipboard && clipboard->hasText()
                : id=="edit-paste-append" ? tableAppend
                : id=="edit-delete" ? writable && (selection || forward) : id=="edit-select-all" && content;
            action->setEnabled(widget && widget->isEnabled() && enabled);
        }
    });
    return menu;
}
}
