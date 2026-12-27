#pragma once
#include <QTabWidget>
#include <QTabBar>
#include <QKeyEvent>
#include <QVariant>
#include "vba_runtime.hpp"

namespace linaccess {
// Access 2003 exposes Tabs (0), Buttons (1), and None (2). The native
// button rendering follows the platform palette; it is not a pixel oracle.
inline void applyNativeTabStyle(QTabWidget& tabs,int style) {
    if(style<0 || style>2)throw VbaRuntimeError(5,"Invalid tab Style");
    tabs.setProperty("la_tab_style",style);
    auto* bar=tabs.tabBar();
    bar->setVisible(style!=2);
    bar->setStyleSheet(style==1?QStringLiteral("QTabBar::tab { background: palette(button); border: 1px solid palette(mid); padding: 4px 10px; margin: 2px; border-radius: 2px; } QTabBar::tab:selected { background: palette(highlight); color: palette(highlighted-text); }"):QString{});
}
class NativeTabWidget final : public QTabWidget {
public:
    using QTabWidget::QTabWidget;
protected:
    void keyPressEvent(QKeyEvent* event) override {
        if(property("la_tab_style").toInt()==2 && event->modifiers().testFlag(Qt::ControlModifier) && (event->key()==Qt::Key_Tab || event->key()==Qt::Key_Backtab)){event->accept();return;}
        QTabWidget::keyPressEvent(event);
    }
};
}
