#pragma once
#include <QLineEdit>
#include <QKeyEvent>
#include <functional>
namespace linaccess {
class NativeFilterForInput final : public QLineEdit {
public:
    using QLineEdit::QLineEdit;
    std::function<void(bool)> submit;
protected:
    bool event(QEvent* event) override {
        if(event->type()==QEvent::KeyPress) {
            auto* key=static_cast<QKeyEvent*>(event);
            const auto mods=key->modifiers()&~Qt::KeypadModifier;
            if(mods==Qt::NoModifier&&(key->key()==Qt::Key_Tab||key->key()==Qt::Key_Return||key->key()==Qt::Key_Enter)) {
                const bool close=key->key()!=Qt::Key_Tab;const auto apply=submit;event->accept();if(apply)apply(close);return true;
            }
        }
        return QLineEdit::event(event);
    }
};
}
