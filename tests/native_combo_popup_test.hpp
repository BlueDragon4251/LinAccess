#pragma once
#include <QApplication>
#include <QComboBox>
#include <QTreeView>
#include <QTest>
#include <cassert>
namespace linaccess_test {
// A real mouse choice moves into the popup before pressing a row.
// Qt's QComboBox private popup deliberately suppresses opening-click
// releases until its double-click timer expires or the pointer moves.
// Test the actual move/press/release sequence, not an instantaneous
// second click at a synthetic position (Qt 6.8.2 qcombobox.cpp).
inline void clickContinuousComboChoice(QComboBox* combo,int row) {
    auto* popup=qobject_cast<QTreeView*>(combo->view());assert(popup&&popup->isVisible());
    const auto index=popup->model()->index(row,1);const auto cell=popup->visualRect(index);
    assert(cell.isValid()&&popup->viewport()->rect().contains(cell.center())&&popup->indexAt(cell.center())==index);
    QTest::mouseMove(popup->viewport(),QPoint(1,1));
    QTest::mouseMove(popup->viewport(),cell.center());
    QTest::qWait(QApplication::doubleClickInterval()+150);
    QApplication::processEvents();
    assert(popup->isVisible()&&popup->currentIndex().row()==row);
    QTest::mouseClick(popup->viewport(),Qt::LeftButton,Qt::NoModifier,cell.center());
    QApplication::processEvents();assert(!popup->isVisible());
}

}
