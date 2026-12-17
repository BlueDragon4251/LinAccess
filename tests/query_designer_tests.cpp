#include <cmath>
#include "mainwindow.hpp"
#include "native_query_builder.hpp"
#include "access_query.hpp"
#include "access_form_preview.hpp"
#include "access_form_objects.hpp"
#include "native_stored_form.hpp"
#include <QAction>
#include <QApplication>
#include <QComboBox>
#include <QCheckBox>
#include <QDialog>
#include <QJsonDocument>
#include <QJsonArray>
#include <QInputDialog>
#include <QLabel>
#include <QListWidget>
#include <QLineEdit>
#include <QMap>
#include <QMessageBox>
#include <QPlainTextEdit>
#include <QPushButton>
#include <QSqlDriver>
#include <QSqlQuery>
#include <QSpinBox>
#include <QTableWidget>
#include <QTableView>
#include <QTest>
#include <QTimer>
#include <QTreeWidget>
#include <sqlite3.h>
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>
#include <cstdio>
namespace {
QAction* createQuery(MainWindow& window) {for(auto* action:window.findChildren<QAction*>())if(action->text()=="+ Abfrage")return action;assert(false);return nullptr;}
QDialog* builder() {auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog && dialog->objectName()=="native-query-builder");return dialog;}
int fieldRow(QTableWidget* fields,const QString& name) {for(int row=0;row<fields->rowCount();++row)if(fields->item(row,1)->text()==name)return row;assert(false);return -1;}
}
void exerciseDesignerClose(MainWindow& window,QSqlDatabase database) {
    QSqlQuery sql(database);
    const auto answer=[](QMessageBox::StandardButton button) {
        auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());
        assert(box && box->button(button));
        assert(button==QMessageBox::Ok || box->objectName()=="native-designer-close");
        box->button(button)->click();
    };
    QTimer::singleShot(0,&window,[&] {
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());
        assert(editor && editor->objectName()=="native-query-designer");
        auto* name=editor->findChild<QLineEdit*>("native-query-name");
        auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");
        name->setText("ClosePromptQuery");
        source->setPlainText("SELECT 7 AS number_value");
        QTimer::singleShot(0,editor,[&] { answer(QMessageBox::Cancel); });
        QTest::keyClick(editor,Qt::Key_Escape);
        assert(editor->isVisible() && editor->isWindowModified() && source->toPlainText()=="SELECT 7 AS number_value");
        QTimer::singleShot(0,editor,[&] { answer(QMessageBox::Cancel); });
        assert(!window.close() && window.isVisible() && editor->isVisible() && editor->isEnabled());

        source->clear();
        QTimer::singleShot(0,editor,[&] {
            QTimer::singleShot(0,editor,[&] { answer(QMessageBox::Ok); });
            answer(QMessageBox::Save);
        });
        assert(!editor->close() && editor->isVisible() && editor->isWindowModified());
        QTimer::singleShot(0,editor,[&] { answer(QMessageBox::Discard); });
        assert(editor->close());
    });
    createQuery(window)->trigger();
    assert(sql.exec("SELECT definition FROM _la_objects WHERE kind='query' AND name='ClosePromptQuery'") && !sql.next());
    sql.finish();

    QTimer::singleShot(0,&window,[&] {
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());
        assert(editor && editor->objectName()=="native-query-designer");
        editor->findChild<QLineEdit*>("native-query-name")->setText("ClosePromptQuery");
        editor->findChild<QPlainTextEdit*>("native-query-sql")->setPlainText("SELECT 42 AS number_value");
        QTimer::singleShot(0,editor,[&] { answer(QMessageBox::Save); });
        assert(editor->close());
    });
    createQuery(window)->trigger();
    assert(sql.exec("SELECT definition FROM _la_objects WHERE kind='query' AND name='ClosePromptQuery'") && sql.next());
    assert(QJsonDocument::fromJson(sql.value(0).toByteArray()).object().value("sql").toString()=="SELECT 42 AS number_value");
    sql.finish();
    assert(sql.exec("DELETE FROM _la_objects WHERE kind='query' AND name='ClosePromptQuery'"));

    QAction* createMacro=nullptr;
    for(auto* action:window.findChildren<QAction*>())
        if(action->text()=="+ Makro") createMacro=action;
    assert(createMacro);
    const QString storedArgument="INSERT INTO records(value) VALUES('stored')";
    const QString liveArgument="INSERT INTO records(value) VALUES('live')";
    QTimer::singleShot(0,&window,[&] {
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());
        assert(editor && editor->objectName()=="native-macro-designer");
        editor->findChild<QLineEdit*>("native-macro-name")->setText("ClosePromptMacro");
        auto* grid=editor->findChild<QTableWidget*>("native-macro-actions");
        qobject_cast<QComboBox*>(grid->cellWidget(0,0))->setCurrentText("RunSQL");
        auto* item=grid->item(0,1);
        item->setText(storedArgument);
        QApplication::setActiveWindow(editor);
        grid->setFocus();
        QApplication::processEvents();
        QTest::keyClick(grid,Qt::Key_S,Qt::ControlModifier);
        assert(editor->isVisible() && !editor->isWindowModified());

        grid->setCurrentCell(0,1);
        grid->setFocus();
        grid->editItem(item);
        auto* cell=qobject_cast<QLineEdit*>(QApplication::focusWidget());
        assert(cell && grid->viewport()->isAncestorOf(cell));
        cell->setText(liveArgument);
        assert(item->text()==storedArgument && !editor->isWindowModified());
        QTimer::singleShot(0,editor,[&] { answer(QMessageBox::Cancel); });
        assert(!editor->close() && editor->isVisible() && item->text()==liveArgument);
        QTimer::singleShot(0,editor,[&] { answer(QMessageBox::Discard); });
        assert(editor->close());
    });
    createMacro->trigger();
    assert(sql.exec("SELECT definition FROM _la_objects WHERE kind='macro' AND name='ClosePromptMacro'") && sql.next());
    const auto actions=QJsonDocument::fromJson(sql.value(0).toByteArray()).object().value("actions").toArray();
    assert(actions.at(0).toObject().value("arguments").toArray().at(0).toString()==storedArgument);
    sql.finish();
    assert(sql.exec("DELETE FROM _la_objects WHERE kind='macro' AND name='ClosePromptMacro'"));

    const QString original="Public Sub Probe()\nEnd Sub";
    const auto definition=QJsonDocument(QJsonObject{{"version",1},{"vba",original}}).toJson(QJsonDocument::Compact);
    QVector<QPointer<QDialog>> editors;
    for(const QString name:{"FirstCloseModule","SecondCloseModule"}) {
        sql.prepare("INSERT INTO _la_objects(kind,name,definition) VALUES('module',?,?)");
        sql.addBindValue(name);
        sql.addBindValue(QString::fromUtf8(definition));
        assert(sql.exec());
        sql.finish();
        assert(window.openModuleDocument(name,{}).value("error").toInt()==0);
        QDialog* editor=nullptr;
        for(auto* candidate:window.findChildren<QDialog*>("native-module-editor"))
            if(candidate->property("la_project_object_name").toString()==name) editor=candidate;
        assert(editor && editor->isVisible() && !editor->isModal());
        editor->findChild<QPlainTextEdit*>("native-module-source")->appendPlainText("' pending close draft");
        editors.append(editor);
    }
    const auto assertDrafts=[&] {
        for(const auto& editor:editors) {
            assert(editor && editor->isVisible() && editor->isEnabled() && editor->isWindowModified());
            assert(editor->findChild<QPlainTextEdit*>("native-module-source")->toPlainText().endsWith("' pending close draft"));
        }
    };
    const auto answerBoth=[&](QMessageBox::StandardButton second) {
        QTimer::singleShot(0,&window,[&,second] {
            QTimer::singleShot(0,&window,[&,second] {
                for(const auto& editor:editors) assert(editor && editor->isVisible());
                answer(second);
            });
            answer(QMessageBox::Discard);
        });
    };
    const QByteArray layout="Begin Form\nOnUnload =\"[Event Procedure]\"\nBegin Section\nEnd\nEnd";
    const QByteArray code="Sub Form_Unload(Cancel As Integer)\nIf Me.Tag=\"hold\" Then Cancel=True\nEnd Sub";
    AccessFormPreview form("HoldDesignerClose",layout,code,database,&window);
    form.show();
    const auto formObject=makePreviewFormObject(form);
    formObject->assign("Tag",linaccess::VbaValue::string("hold"));

    answerBoth(QMessageBox::Cancel);
    assert(!AccessFormPreview::closeApplicationDocuments());
    assert(!form.eventResult("OnUnload").has_value());
    assertDrafts();

    answerBoth(QMessageBox::Discard);
    assert(!AccessFormPreview::closeProjectDocuments(database));
    const auto unload=form.eventResult("OnUnload");
    assert(form.isVisible() && unload && unload->cancelled);
    assertDrafts();

    formObject->assign("Tag",linaccess::VbaValue::string("release"));
    answerBoth(QMessageBox::Discard);
    assert(AccessFormPreview::closeProjectDocuments(database));
    assert(!form.isVisible());
    for(const auto& editor:editors) assert(!editor || !editor->isVisible());
    assert(sql.exec("SELECT definition FROM _la_objects WHERE kind='module' AND name IN ('FirstCloseModule','SecondCloseModule')"));
    assert(sql.next() && sql.value(0).toByteArray()==definition);
    assert(sql.next() && sql.value(0).toByteArray()==definition && !sql.next());
    sql.finish();
    assert(sql.exec("DELETE FROM _la_objects WHERE kind='module' AND name IN ('FirstCloseModule','SecondCloseModule')"));
}

void exerciseVisualQueryDesigner(MainWindow& window,QSqlDatabase database) {
    QSqlQuery sql(database);assert(sql.exec("CREATE TABLE builder_input(id INTEGER4,label TEXT,score REAL)"));
    assert(sql.exec("INSERT INTO builder_input VALUES(1,'rowA',2),(2,'rowB',4),(3,'rowC',6)"));sql.finish();
    const auto handle=database.driver()->handle();assert(handle.isValid() && QByteArray(handle.typeName())=="sqlite3*");auto* native=*static_cast<sqlite3* const*>(handle.constData());int reads=0;
    assert(sqlite3_create_function_v2(native,"BuilderProbe",0,SQLITE_UTF8,&reads,[](sqlite3_context* context,int,sqlite3_value**){++*static_cast<int*>(sqlite3_user_data(context));sqlite3_result_int(context,4);},nullptr,nullptr,nullptr)==SQLITE_OK);
    QString generated;
    QTimer::singleShot(0,&window,[&] {
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-query-designer");auto* source=editor->findChild<QPlainTextEdit*>("native-query-sql");auto* design=editor->findChild<QPushButton*>("native-query-design");assert(source && design);
        source->setPlainText("SELECT id FROM builder_input");const auto original=source->toPlainText();
        QTimer::singleShot(0,editor,[&]{auto* dialog=builder();dialog->findChild<QComboBox*>("native-query-builder-source")->setCurrentText("builder_input");assert(reads==0);dialog->reject();});design->click();assert(source->toPlainText()==original);
        QTimer::singleShot(0,editor,[&]{
            auto* dialog=builder();auto* tables=dialog->findChild<QComboBox*>("native-query-builder-source");auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(tables && fields && apply && !apply->isEnabled());
            tables->setCurrentText("builder_input");assert(fields->rowCount()==3 && apply->isEnabled());
            const auto label=fieldRow(fields,"label");fields->item(label,2)->setText("shown");fields->setCurrentCell(label,2);dialog->findChild<QPushButton*>("native-query-builder-up")->click();assert(fields->item(0,1)->text()=="label");
            const auto id=fieldRow(fields,"id"),score=fieldRow(fields,"score");qobject_cast<QComboBox*>(fields->cellWidget(id,3))->setCurrentIndex(2);fields->item(score,0)->setCheckState(Qt::Unchecked);
            fields->item(score,4)->setText(">= BuilderProbe()");assert(apply->isEnabled() && reads==0);
            fields->item(id,2)->setText("shown");assert(!apply->isEnabled());fields->item(id,2)->setText("");assert(apply->isEnabled());
            fields->item(score,4)->setText(">= 1; DELETE FROM builder_input");assert(!apply->isEnabled() && reads==0);fields->item(score,4)->setText(">= BuilderProbe()");assert(apply->isEnabled());
            dialog->findChild<QPushButton*>("native-query-builder-expression-add")->click();const auto calculated=fields->rowCount()-1;assert(!apply->isEnabled());
            fields->item(calculated,1)->setText("[score]*2");fields->item(calculated,2)->setText("double_score");assert(apply->isEnabled() && reads==0);
            fields->item(calculated,1)->setText("BuilderProbe()");assert(!apply->isEnabled() && reads==0);fields->item(calculated,1)->setText("[score]*2");qobject_cast<QComboBox*>(fields->cellWidget(calculated,3))->setCurrentIndex(2);assert(apply->isEnabled());
            apply->click();
        });design->click();generated=source->toPlainText();assert(generated.contains("BuilderProbe()") && generated.contains(" AS [shown]") && reads==0);
        auto* rows=editor->findChild<QTableView*>();assert(rows && rows->model()->rowCount()==0);editor->findChild<QPushButton*>("native-query-run")->click();assert(rows->model()->rowCount()==2 && reads==3 && rows->model()->headerData(0,Qt::Horizontal).toString()=="shown");
        QSqlQuery reference(database);assert(reference.exec("SELECT label,id,score*2 FROM builder_input WHERE score>=4 ORDER BY id DESC,score*2 DESC"));for(int row=0;row<2;++row){assert(reference.next());for(int column=0;column<3;++column)assert(rows->model()->index(row,column).data().toString()==reference.value(column).toString());}assert(!reference.next());reference.finish();
        editor->findChild<QLineEdit*>("native-query-name")->setText("visual_probe");editor->findChild<QPushButton*>("native-query-save")->click();assert(editor->result()==QDialog::Accepted);
    });createQuery(window)->trigger();
    sql.prepare("SELECT definition FROM _la_objects WHERE kind='query' AND name='visual_probe'");assert(sql.exec() && sql.next());const auto storedBytes=sql.value(0).toByteArray();const auto stored=QJsonDocument::fromJson(storedBytes).object();sql.finish();assert(stored.value("sql").toString()==generated && stored.value("visual_query").isObject());
    QTimer::singleShot(0,&window,[&]{auto* dialog=builder();assert(dialog->findChild<QComboBox*>("native-query-builder-source")->currentText()=="builder_input");auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(fields->item(0,1)->text()=="label" && fields->item(0,2)->text()=="shown" && fields->item(fieldRow(fields,"score"),0)->checkState()==Qt::Unchecked && fields->item(fieldRow(fields,"[score]*2"),2)->text()=="double_score");dialog->reject();});
    assert(!linaccess::editNativeQueryDesign(&window,database,stored.value("visual_query").toObject().value("design").toObject(),[]{}));assert(reads==3);
    QTimer::singleShot(0,&window,[&]{
        auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor);
        QTimer::singleShot(0,editor,[&]{
            auto* dialog=builder();dialog->findChild<QComboBox*>("native-query-builder-source")->setCurrentText("builder_input");
            QTimer::singleShot(0,dialog,[]{
                auto* params=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(params && params->objectName()=="native-query-parameters");auto* fields=params->findChild<QTableWidget*>("native-query-parameter-fields");auto* add=params->findChild<QPushButton*>("native-query-parameter-add");assert(fields && add);
                add->click();add->click();fields->item(0,0)->setText("floor");fields->item(1,0)->setText("ceiling");
                qobject_cast<QComboBox*>(fields->cellWidget(0,1))->setCurrentText("Long");qobject_cast<QComboBox*>(fields->cellWidget(1,1))->setCurrentText("Long");params->findChild<QPushButton*>("native-query-parameter-apply")->click();
            });dialog->findChild<QPushButton*>("native-query-builder-parameters")->click();
            dialog->findChild<QPushButton*>("native-query-builder-or-add")->click();auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(fields->columnCount()==6);
            fields->item(fieldRow(fields,"score"),4)->setText(">= [floor]");fields->item(fieldRow(fields,"score"),5)->setText("<= [ceiling]");qobject_cast<QComboBox*>(fields->cellWidget(fieldRow(fields,"id"),3))->setCurrentIndex(2);
            auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply->isEnabled() && reads==3);apply->click();
        });editor->findChild<QPushButton*>("native-query-design")->click();
        auto* text=editor->findChild<QPlainTextEdit*>("native-query-sql");assert(text->toPlainText().startsWith("PARAMETERS ") && text->toPlainText().contains(" OR "));
        QTimer::singleShot(0,editor,[&]{
            auto* dialog=builder();auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(fields->columnCount()==6 && fields->item(fieldRow(fields,"score"),5)->text()=="<= [ceiling]");
            QTimer::singleShot(0,dialog,[]{auto* params=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(params && params->objectName()=="native-query-parameters");auto* fields=params->findChild<QTableWidget*>("native-query-parameter-fields");assert(fields->rowCount()==2 && fields->item(0,0)->text()=="floor" && fields->item(1,0)->text()=="ceiling");params->reject();});dialog->findChild<QPushButton*>("native-query-builder-parameters")->click();dialog->reject();
        });editor->findChild<QPushButton*>("native-query-design")->click();assert(reads==3);
        QTimer::singleShot(0,editor,[&]{auto* prompt=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(prompt);prompt->setTextValue("6");QTimer::singleShot(0,editor,[]{auto* second=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(second);second->setTextValue("2");second->accept();});prompt->accept();});
        editor->findChild<QPushButton*>("native-query-run")->click();auto* result=editor->findChild<QTableView*>();assert(result && result->model()->rowCount()==2);
        QSqlQuery reference(database);assert(reference.exec("SELECT id,label,score FROM builder_input WHERE score>=6 OR score<=2 ORDER BY id DESC"));for(int row=0;row<2;++row){assert(reference.next());for(int column=0;column<3;++column)assert(reference.value(column).toString()==result->model()->index(row,column).data().toString());}assert(!reference.next());reference.finish();
        auto* feedback=editor->findChild<QLabel*>("native-query-feedback");
        assert(feedback && feedback->text()=="2 Datensätze" && result->accessibleName()=="Abfrageergebnis");
        assert(text->accessibleName()=="SQL-Abfrage");
        text->setPlainText("SELECT id FROM builder_input WHERE id=1");
        editor->findChild<QPushButton*>("native-query-run")->click();
        assert(feedback->text()=="1 Datensatz" && result->model()->rowCount()==1);
        editor->findChild<QLineEdit*>("native-query-name")->setText("visual_manual");editor->findChild<QPushButton*>("native-query-save")->click();
    });createQuery(window)->trigger();
    assert(sql.exec("SELECT definition FROM _la_objects WHERE kind='query' AND name='visual_manual'") && sql.next() && !QJsonDocument::fromJson(sql.value(0).toByteArray()).object().contains("visual_query"));sql.finish();
    const auto totalField=[](const QString& name,const QString& alias,bool visible,const QString& criterion){return QJsonObject{{"name",name},{"alias",alias},{"visible",visible},{"sort",0},{"criteria",criterion}};};
    auto bucket=totalField("","bucket",true,"");bucket.insert("expression","[score]>=4");bucket.insert("sort",2);
    QJsonObject grouped{{"version",1},{"table","builder_input"},{"groups",1},{"fields",QJsonArray{totalField("id","n",true,">= 2"),totalField("label","",false,"<> 'rowA'"),totalField("score","total",true,""),bucket}}};
    QTimer::singleShot(0,&window,[&]{auto* dialog=builder();QTimer::singleShot(0,dialog,[]{auto* totals=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(totals && totals->objectName()=="native-query-totals");totals->findChild<QCheckBox*>("native-query-totals-enabled")->setChecked(true);auto* grid=totals->findChild<QTableWidget*>("native-query-total-fields");const QStringList modes{"Count","Where","Sum","Group By"};assert(grid->rowCount()==4);for(int row=0;row<4;++row)qobject_cast<QComboBox*>(grid->cellWidget(row,1))->setCurrentText(modes[row]);totals->findChild<QPushButton*>("native-query-totals-apply")->click();});dialog->findChild<QPushButton*>("native-query-builder-totals")->click();auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply->isEnabled() && reads==3);apply->click();});
    const auto totals=linaccess::editNativeQueryDesign(&window,database,grouped,[]{});assert(totals && totals->sql.contains(" GROUP BY ") && totals->sql.contains(" HAVING ") && totals->sql.contains(" WHERE ") && reads==3);
    QSqlQuery actualTotals(database),expectedTotals(database);assert(actualTotals.exec(linaccess::compileAccessQuery(totals->sql).sql));assert(expectedTotals.exec("SELECT COUNT(id),SUM(score),CASE WHEN score>=4 THEN -1 ELSE 0 END FROM builder_input WHERE label<>'rowA' GROUP BY score>=4 HAVING COUNT(id)>=2 ORDER BY CASE WHEN score>=4 THEN -1 ELSE 0 END DESC"));assert(actualTotals.next() && expectedTotals.next());for(int column=0;column<3;++column)assert(actualTotals.value(column).toString()==expectedTotals.value(column).toString());assert(actualTotals.value(0).toInt()==2 && actualTotals.value(1).toDouble()==10 && !actualTotals.next() && !expectedTotals.next());actualTotals.finish();expectedTotals.finish();
    auto populationField=totalField("score","population",true,"");populationField.insert("total","VarP");
    auto deviationField=totalField("","deviation",true,"");deviationField.insert("expression","[score]");deviationField.insert("total","StDevP");
    const QJsonObject populationDesign{{"version",1},{"table","builder_input"},{"groups",1},{"totals",true},{"fields",QJsonArray{populationField,deviationField}}};
    QTimer::singleShot(0,&window,[&] {
        auto* dialog=builder();
        QTimer::singleShot(0,dialog,[] {
            auto* totals=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(totals && totals->objectName()=="native-query-totals");
            auto* fields=totals->findChild<QTableWidget*>("native-query-total-fields");assert(fields && fields->rowCount()==4);
            assert(qobject_cast<QComboBox*>(fields->cellWidget(0,1))->currentText()=="VarP");
            assert(qobject_cast<QComboBox*>(fields->cellWidget(1,1))->currentText()=="StDevP");
            totals->findChild<QPushButton*>("native-query-totals-apply")->click();
        });
        dialog->findChild<QPushButton*>("native-query-builder-totals")->click();
        assert(dialog->findChild<QPushButton*>("native-query-builder-apply")->isEnabled());
        dialog->findChild<QPushButton*>("native-query-builder-apply")->click();
    });
    const auto populationQuery=linaccess::editNativeQueryDesign(&window,database,populationDesign,[]{});
    assert(populationQuery && populationQuery->sql.contains("VarP(") && populationQuery->sql.contains("StDevP(") && reads==3);
    const auto populationPlan=linaccess::compileAccessQuery(populationQuery->sql);
    const auto populationResult=linaccess::executeAccessQueryPlan(database,populationPlan,linaccess::bindAccessQueryParameters(populationPlan,{}));
    assert(populationResult.rows.size()==1 && populationResult.rows[0].size()==2);
    assert(qAbs(populationResult.rows[0][0].toDouble()-8.0/3)<1e-10 && qAbs(populationResult.rows[0][1].toDouble()-std::sqrt(8.0/3))<1e-10);
    assert(populationQuery->state.value("fields").toArray()[0].toObject().value("total").toString()=="VarP");
    assert(sql.exec("ALTER TABLE builder_input ADD COLUMN extra INTEGER"));assert(sql.exec("UPDATE builder_input SET extra=id"));sql.finish();
    QTimer::singleShot(0,&window,[&]{auto* dialog=builder();QTimer::singleShot(0,dialog,[]{auto* totals=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(totals->findChild<QCheckBox*>("native-query-totals-enabled")->isChecked());auto* grid=totals->findChild<QTableWidget*>("native-query-total-fields");assert(qobject_cast<QComboBox*>(grid->cellWidget(0,1))->currentText()=="Count" && qobject_cast<QComboBox*>(grid->cellWidget(1,1))->currentText()=="Where");totals->reject();});dialog->findChild<QPushButton*>("native-query-builder-totals")->click();assert(dialog->findChild<QPushButton*>("native-query-builder-apply")->isEnabled());const auto preview=dialog->findChild<QPlainTextEdit*>("native-query-builder-sql")->toPlainText();assert(!preview.contains("extra"));dialog->reject();});assert(!linaccess::editNativeQueryDesign(&window,database,totals->state,[]{}));
    QAction* createReport=nullptr;for(auto* candidate:window.findChildren<QAction*>())if(candidate->text()=="+ Bericht")createReport=candidate;assert(createReport);QString reportSql;
    QTimer::singleShot(0,&window,[&]{auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-report-designer");auto* source=editor->findChild<QPlainTextEdit*>("native-report-sql");assert(source->toPlainText().isEmpty());
        QTimer::singleShot(0,editor,[&]{auto* dialog=builder();assert(!dialog->findChild<QPushButton*>("native-query-builder-parameters")->isVisible() && !dialog->findChild<QPushButton*>("native-query-builder-action")->isVisible());dialog->findChild<QComboBox*>("native-query-builder-source")->setCurrentText("builder_input");auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");fields->item(fieldRow(fields,"id"),0)->setCheckState(Qt::Unchecked);fields->item(fieldRow(fields,"extra"),0)->setCheckState(Qt::Unchecked);fields->item(fieldRow(fields,"label"),2)->setText("shown");fields->item(fieldRow(fields,"score"),4)->setText(">= BuilderProbe()");assert(reads==3);dialog->findChild<QPushButton*>("native-query-builder-apply")->click();});editor->findChild<QPushButton*>("native-report-source-design")->click();reportSql=source->toPlainText();assert(reportSql.contains("BuilderProbe()") && reads==3);source->undo();assert(source->toPlainText().isEmpty());source->redo();assert(source->toPlainText()==reportSql);
        QTimer::singleShot(0,editor,[]{builder()->reject();});editor->findChild<QPushButton*>("native-report-source-design")->click();assert(source->toPlainText()==reportSql);editor->findChild<QLineEdit*>("native-report-name")->setText("VisualSourceReport");editor->findChild<QPushButton*>("native-report-save")->click();});createReport->trigger();
    assert(sql.exec("SELECT definition FROM _la_objects WHERE kind='report' AND name='VisualSourceReport'") && sql.next());const auto report=QJsonDocument::fromJson(sql.value(0).toByteArray()).object();sql.finish();assert(report.value("visual_query").isObject() && report.value("sql").toString()==reportSql && reads==3);
    assert(sql.exec(linaccess::compileAccessQuery(reportSql).sql));assert(sql.next() && sql.value(0).toString()=="rowB" && sql.next() && sql.value(0).toString()=="rowC" && !sql.next());sql.finish();assert(reads==6);
    auto* explorer=window.findChild<QTreeWidget*>("database-explorer");assert(explorer);QTreeWidgetItem* reportItem=nullptr;for(auto* item:explorer->findItems("VisualSourceReport",Qt::MatchExactly|Qt::MatchRecursive,0))if(item->data(0,Qt::UserRole).toString()=="report")reportItem=item;assert(reportItem);explorer->setCurrentItem(reportItem);
    QTimer::singleShot(0,&window,[&]{auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-report-designer");QTimer::singleShot(0,editor,[]{auto* dialog=builder();auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(fields->item(fieldRow(fields,"label"),2)->text()=="shown" && fields->item(fieldRow(fields,"score"),4)->text()==">= BuilderProbe()");dialog->reject();});editor->findChild<QPushButton*>("native-report-source-design")->click();assert(reads==6);editor->findChild<QPlainTextEdit*>("native-report-sql")->setPlainText("SELECT id FROM builder_input");editor->findChild<QPushButton*>("native-report-save")->click();});window.findChild<QAction*>("native-report-edit")->trigger();
    assert(sql.exec("SELECT definition FROM _la_objects WHERE kind='report' AND name='VisualSourceReport'") && sql.next() && !QJsonDocument::fromJson(sql.value(0).toByteArray()).object().contains("visual_query"));sql.finish();assert(sql.exec("DELETE FROM _la_objects WHERE kind='report' AND name='VisualSourceReport'"));sql.finish();
    QTimer::singleShot(0,&window,[&]{auto* dialog=builder();auto* sources=dialog->findChild<QComboBox*>("native-query-builder-source");assert(sources->findText("visual_probe")>=0 && sources->findText("visual_manual")>=0);sources->setCurrentText("visual_probe");auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(fields->rowCount()==3);fields->item(fieldRow(fields,"id"),0)->setCheckState(Qt::Unchecked);fields->item(fieldRow(fields,"double_score"),4)->setText(">= 8");qobject_cast<QComboBox*>(fields->cellWidget(fieldRow(fields,"double_score"),3))->setCurrentIndex(2);assert(reads==6 && dialog->findChild<QPushButton*>("native-query-builder-apply")->isEnabled());dialog->findChild<QPushButton*>("native-query-builder-apply")->click();});
    const auto nested=linaccess::editNativeQueryDesign(&window,database,{},[]{});assert(nested && reads==6);assert(sql.exec(linaccess::compileAccessQuery(nested->sql).sql));assert(sql.next() && sql.value(0).toString()=="rowC" && sql.value(1).toDouble()==12 && sql.next() && sql.value(0).toString()=="rowB" && sql.value(1).toDouble()==8 && !sql.next());sql.finish();assert(reads==9);
    QTimer::singleShot(0,&window,[&]{auto* dialog=builder();assert(dialog->findChild<QComboBox*>("native-query-builder-source")->currentText()=="visual_probe");assert(reads==9);dialog->reject();});assert(!linaccess::editNativeQueryDesign(&window,database,nested->state,[]{}));
    assert(sql.exec("CREATE TABLE builder_right(parent INTEGER,id INTEGER,note TEXT)"));assert(sql.exec("INSERT INTO builder_right VALUES(2,20,'R2'),(3,30,'R3')"));assert(sql.exec("CREATE TABLE builder_leaf(owner INTEGER,tag TEXT)"));assert(sql.exec("INSERT INTO builder_leaf VALUES(20,'L2'),(30,'L3')"));sql.finish();
    QTimer::singleShot(0,&window,[&]{auto* dialog=builder();dialog->findChild<QComboBox*>("native-query-builder-source")->setCurrentText("builder_input");auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");for(int row=0;row<fields->rowCount();++row)fields->item(row,0)->setCheckState(Qt::Unchecked);fields->item(fieldRow(fields,"id"),0)->setCheckState(Qt::Checked);fields->item(fieldRow(fields,"id"),2)->setText("base_id");qobject_cast<QComboBox*>(fields->cellWidget(fieldRow(fields,"id"),3))->setCurrentIndex(1);
        QTimer::singleShot(0,dialog,[]{auto* joins=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(joins && joins->objectName()=="native-query-joins");joins->findChild<QComboBox*>("native-query-join-left-field")->setCurrentText("id");joins->findChild<QComboBox*>("native-query-join-right-table")->setCurrentText("builder_right");joins->findChild<QComboBox*>("native-query-join-right-field")->setCurrentText("parent");joins->findChild<QComboBox*>("native-query-join-kind")->setCurrentText("LEFT");joins->findChild<QPushButton*>("native-query-join-add")->click();assert(joins->findChild<QComboBox*>("native-query-join-right-table")->findText("builder_right")>=0);
            joins->findChild<QComboBox*>("native-query-join-left-table")->setCurrentText("builder_right");joins->findChild<QComboBox*>("native-query-join-left-field")->setCurrentText("id");joins->findChild<QComboBox*>("native-query-join-right-table")->setCurrentText("builder_leaf");joins->findChild<QComboBox*>("native-query-join-right-field")->setCurrentText("owner");joins->findChild<QPushButton*>("native-query-join-add")->click();assert(joins->findChild<QPlainTextEdit*>("native-query-join-sql")->toPlainText().count("LEFT JOIN")==2);joins->findChild<QPushButton*>("native-query-joins-apply")->click();});dialog->findChild<QPushButton*>("native-query-builder-joins")->click();assert(fields->rowCount()==9);
        fields->item(fieldRow(fields,"builder_right.id"),0)->setCheckState(Qt::Checked);fields->item(fieldRow(fields,"builder_right.id"),2)->setText("joined_id");fields->item(fieldRow(fields,"builder_right.note"),0)->setCheckState(Qt::Checked);fields->item(fieldRow(fields,"builder_leaf.tag"),0)->setCheckState(Qt::Checked);auto* apply=dialog->findChild<QPushButton*>("native-query-builder-apply");assert(apply->isEnabled() && reads==9);apply->click();});
    const auto joined=linaccess::editNativeQueryDesign(&window,database,{},[]{});assert(joined && joined->state.value("joins").toArray().size()==2 && reads==9);
    QSqlQuery joinedRows(database),joinReference(database);assert(joinedRows.exec(linaccess::compileAccessQuery(joined->sql).sql));assert(joinReference.exec("SELECT b.id,r.id,r.note,l.tag FROM builder_input AS b LEFT JOIN builder_right AS r ON b.id=r.parent LEFT JOIN builder_leaf AS l ON r.id=l.owner ORDER BY b.id"));for(int row=0;row<3;++row){assert(joinedRows.next() && joinReference.next());for(int column=0;column<4;++column){assert(joinedRows.value(column).isNull()==joinReference.value(column).isNull());assert(joinedRows.value(column).toString()==joinReference.value(column).toString());}}assert(!joinedRows.next() && !joinReference.next());joinedRows.finish();joinReference.finish();
    auto invalidJoined=joined->state;invalidJoined.insert("joins",QJsonObject{});QTimer::singleShot(0,&window,[]{auto* dialog=builder();assert(!dialog->findChild<QPushButton*>("native-query-builder-apply")->isEnabled() && dialog->findChild<QTableWidget*>("native-query-builder-fields")->rowCount()==0);dialog->reject();});assert(!linaccess::editNativeQueryDesign(&window,database,invalidJoined,[]{}));
    QTimer::singleShot(0,&window,[&]{auto* dialog=builder();auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(fields->item(fieldRow(fields,"builder_input.id"),2)->text()=="base_id");QTimer::singleShot(0,dialog,[]{auto* joins=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(joins->findChild<QPlainTextEdit*>("native-query-join-sql")->toPlainText().count("LEFT JOIN")==2);joins->findChild<QPushButton*>("native-query-join-remove")->click();joins->findChild<QPushButton*>("native-query-join-remove")->click();joins->findChild<QComboBox*>("native-query-join-left-field")->setCurrentText("id");joins->findChild<QComboBox*>("native-query-join-right-table")->setCurrentText("builder_right");joins->findChild<QComboBox*>("native-query-join-right-field")->setCurrentText("parent");joins->findChild<QComboBox*>("native-query-join-kind")->setCurrentText("INNER");joins->findChild<QPushButton*>("native-query-join-add")->click();joins->findChild<QPushButton*>("native-query-joins-apply")->click();});dialog->findChild<QPushButton*>("native-query-builder-joins")->click();assert(fields->rowCount()==7);dialog->findChild<QPushButton*>("native-query-builder-apply")->click();});
    const auto inner=linaccess::editNativeQueryDesign(&window,database,joined->state,[]{});assert(inner && inner->sql.contains("INNER JOIN") && !inner->sql.contains("builder_leaf") && reads==9);assert(sql.exec(linaccess::compileAccessQuery(inner->sql).sql));assert(sql.next() && sql.value(0).toInt()==2 && sql.next() && sql.value(0).toInt()==3 && !sql.next());sql.finish();assert(sql.exec("DROP TABLE builder_leaf"));assert(sql.exec("DROP TABLE builder_right"));sql.finish();
    QAction* createForm=nullptr;for(auto* candidate:window.findChildren<QAction*>())if(candidate->text()=="+ Formular")createForm=candidate;assert(createForm);QString formSql;
    QTimer::singleShot(0,&window,[&]{auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-form-designer");auto* source=editor->findChild<QComboBox*>("native-form-source");assert(source->currentText().isEmpty());
        QTimer::singleShot(0,editor,[]{auto* dialog=builder();assert(!dialog->findChild<QPushButton*>("native-query-builder-parameters")->isVisible() && !dialog->findChild<QPushButton*>("native-query-builder-action")->isVisible());dialog->findChild<QComboBox*>("native-query-builder-source")->setCurrentText("builder_input");auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");fields->item(fieldRow(fields,"id"),0)->setCheckState(Qt::Unchecked);fields->item(fieldRow(fields,"extra"),0)->setCheckState(Qt::Unchecked);fields->item(fieldRow(fields,"label"),2)->setText("shown");fields->item(fieldRow(fields,"score"),4)->setText(">= BuilderProbe()");dialog->findChild<QPushButton*>("native-query-builder-apply")->click();});editor->findChild<QPushButton*>("native-form-source-design")->click();formSql=source->currentText();auto* fields=editor->findChild<QListWidget*>("native-form-fields");assert(formSql.contains("BuilderProbe()") && fields->count()==2 && reads==9);
        auto* undo=editor->findChild<QPushButton*>("native-designer-undo");auto* redo=editor->findChild<QPushButton*>("native-designer-redo");assert(undo->isEnabled());undo->click();assert(source->currentText().isEmpty() && fields->count()==0);redo->click();assert(source->currentText()==formSql && fields->count()==2);
        QTimer::singleShot(0,editor,[]{auto* dialog=builder();auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(fields->item(fieldRow(fields,"label"),2)->text()=="shown");dialog->reject();});editor->findChild<QPushButton*>("native-form-source-design")->click();assert(reads==9 && source->currentText()==formSql);editor->findChild<QLineEdit*>("native-form-name")->setText("VisualSourceForm");editor->findChild<QPushButton*>("native-form-save")->click();});createForm->trigger();
    assert(sql.exec("SELECT definition FROM _la_objects WHERE kind='form' AND name='VisualSourceForm'") && sql.next());const auto form=QJsonDocument::fromJson(sql.value(0).toByteArray()).object();sql.finish();assert(form.value("visual_query").isObject() && form.value("table").toString()==formSql && reads==9);
    const auto storedForm=linaccess::loadNativeStoredForm(database,"VisualSourceForm");assert(storedForm);{AccessFormPreview document(storedForm->name,storedForm->layout,storedForm->code,database,&window,false);const auto object=makePreviewFormObject(document);assert(object->item("shown").asText()=="rowB" && !object->member("AllowEdits",{}).truthy() && object->member("RecordSource",{}).asText()==formSql.toStdString());assert(document.close());}assert(reads>9);const auto afterFormExecution=reads;
    QTreeWidgetItem* formItem=nullptr;for(auto* item:explorer->findItems("VisualSourceForm",Qt::MatchExactly|Qt::MatchRecursive,0))if(item->data(0,Qt::UserRole).toString()=="form")formItem=item;assert(formItem);explorer->setCurrentItem(formItem);
    QTimer::singleShot(0,&window,[&]{auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-form-designer");QTimer::singleShot(0,editor,[]{auto* dialog=builder();auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(fields->item(fieldRow(fields,"score"),4)->text()==">= BuilderProbe()");dialog->reject();});editor->findChild<QPushButton*>("native-form-source-design")->click();assert(reads==afterFormExecution);editor->findChild<QComboBox*>("native-form-source")->setCurrentText("builder_input");editor->findChild<QPushButton*>("native-form-save")->click();});window.findChild<QAction*>("native-form-edit")->trigger();
    assert(sql.exec("SELECT definition FROM _la_objects WHERE kind='form' AND name='VisualSourceForm'") && sql.next() && !QJsonDocument::fromJson(sql.value(0).toByteArray()).object().contains("visual_query"));sql.finish();assert(sql.exec("DELETE FROM _la_objects WHERE kind='form' AND name='VisualSourceForm'"));sql.finish();
    const auto beforeSelfJoin=reads;assert(sql.exec("CREATE TABLE builder_hierarchy(id INTEGER,parent INTEGER,label TEXT)"));assert(sql.exec("INSERT INTO builder_hierarchy VALUES(1,NULL,'root'),(2,1,'childA'),(3,1,'childB')"));sql.finish();
    QTimer::singleShot(0,&window,[&]{auto* dialog=builder();dialog->findChild<QComboBox*>("native-query-builder-source")->setCurrentText("builder_hierarchy");auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");fields->item(fieldRow(fields,"parent"),0)->setCheckState(Qt::Unchecked);fields->item(fieldRow(fields,"id"),2)->setText("node_id");fields->item(fieldRow(fields,"label"),2)->setText("node_name");qobject_cast<QComboBox*>(fields->cellWidget(fieldRow(fields,"id"),3))->setCurrentIndex(1);
        QTimer::singleShot(0,dialog,[]{auto* joins=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(joins && joins->objectName()=="native-query-joins");joins->findChild<QComboBox*>("native-query-join-left-field")->setCurrentText("parent");joins->findChild<QComboBox*>("native-query-join-right-table")->setCurrentText("builder_hierarchy");joins->findChild<QComboBox*>("native-query-join-right-field")->setCurrentText("id");joins->findChild<QComboBox*>("native-query-join-kind")->setCurrentText("LEFT");joins->findChild<QPushButton*>("native-query-join-add")->click();assert(!joins->findChild<QPlainTextEdit*>("native-query-join-sql")->toPlainText().contains(" JOIN "));joins->findChild<QLineEdit*>("native-query-join-alias")->setText("parent row");joins->findChild<QPushButton*>("native-query-join-add")->click();assert(joins->findChild<QPlainTextEdit*>("native-query-join-sql")->toPlainText().contains(" AS [parent row]"));joins->findChild<QPushButton*>("native-query-joins-apply")->click();});dialog->findChild<QPushButton*>("native-query-builder-joins")->click();assert(fields->rowCount()==6);fields->item(fieldRow(fields,"parent row.label"),0)->setCheckState(Qt::Checked);fields->item(fieldRow(fields,"parent row.label"),2)->setText("parent_name");assert(dialog->findChild<QPushButton*>("native-query-builder-apply")->isEnabled() && reads==beforeSelfJoin);dialog->findChild<QPushButton*>("native-query-builder-apply")->click();});
    const auto selfJoin=linaccess::editNativeQueryDesign(&window,database,{},[]{});assert(selfJoin && selfJoin->sql.contains(" AS [parent row]") && reads==beforeSelfJoin);QSqlQuery selfRows(database),selfReference(database);assert(selfRows.exec(linaccess::compileAccessQuery(selfJoin->sql).sql));assert(selfReference.exec("SELECT n.id,n.label,p.label FROM builder_hierarchy AS n LEFT JOIN builder_hierarchy AS p ON n.parent=p.id ORDER BY n.id"));for(int row=0;row<3;++row){assert(selfRows.next() && selfReference.next());for(int column=0;column<3;++column){assert(selfRows.value(column).isNull()==selfReference.value(column).isNull());assert(selfRows.value(column).toString()==selfReference.value(column).toString());}}assert(!selfRows.next() && !selfReference.next());selfRows.finish();selfReference.finish();
    QTimer::singleShot(0,&window,[&]{auto* dialog=builder();auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");assert(fields->item(fieldRow(fields,"parent row.label"),2)->text()=="parent_name");QTimer::singleShot(0,dialog,[]{auto* joins=qobject_cast<QDialog*>(QApplication::activeModalWidget());auto* left=joins->findChild<QComboBox*>("native-query-join-left-table");assert(left->findText("parent row")>=0);left->setCurrentText("parent row");assert(joins->findChild<QComboBox*>("native-query-join-left-field")->findText("id")>=0);joins->reject();});dialog->findChild<QPushButton*>("native-query-builder-joins")->click();assert(reads==beforeSelfJoin);dialog->reject();});assert(!linaccess::editNativeQueryDesign(&window,database,selfJoin->state,[]{}));assert(sql.exec("DROP TABLE builder_hierarchy"));sql.finish();
    assert(sql.exec("CREATE TABLE builder_compound_left(id INTEGER,tenant INTEGER,parent INTEGER,label TEXT)"));assert(sql.exec("INSERT INTO builder_compound_left VALUES(1,1,10,'L1'),(2,2,10,'L2'),(3,3,30,'L3')"));assert(sql.exec("CREATE TABLE builder_compound_right(code INTEGER,tenant INTEGER,note TEXT)"));assert(sql.exec("INSERT INTO builder_compound_right VALUES(10,1,'R1'),(10,2,'R2'),(40,4,'R4')"));sql.finish();
    QTimer::singleShot(0,&window,[&]{auto* dialog=builder();dialog->findChild<QComboBox*>("native-query-builder-source")->setCurrentText("builder_compound_left");auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");for(int row=0;row<fields->rowCount();++row)fields->item(row,0)->setCheckState(Qt::Unchecked);fields->item(fieldRow(fields,"id"),0)->setCheckState(Qt::Checked);fields->item(fieldRow(fields,"id"),2)->setText("left_id");
        QTimer::singleShot(0,dialog,[]{auto* joins=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(joins && joins->objectName()=="native-query-joins");joins->findChild<QComboBox*>("native-query-join-left-field")->setCurrentText("parent");joins->findChild<QComboBox*>("native-query-join-right-table")->setCurrentText("builder_compound_right");joins->findChild<QComboBox*>("native-query-join-right-field")->setCurrentText("code");joins->findChild<QPushButton*>("native-query-join-condition-add")->click();assert(joins->findChild<QTableWidget*>("native-query-join-comparisons")->rowCount()==1);joins->findChild<QComboBox*>("native-query-join-left-field")->setCurrentText("tenant");joins->findChild<QComboBox*>("native-query-join-right-field")->setCurrentText("tenant");joins->findChild<QComboBox*>("native-query-join-kind")->setCurrentText("RIGHT");joins->findChild<QPushButton*>("native-query-join-add")->click();assert(joins->findChild<QPlainTextEdit*>("native-query-join-sql")->toPlainText().contains(" AND "));joins->findChild<QPushButton*>("native-query-joins-apply")->click();});dialog->findChild<QPushButton*>("native-query-builder-joins")->click();fields->item(fieldRow(fields,"builder_compound_right.note"),0)->setCheckState(Qt::Checked);fields->item(fieldRow(fields,"builder_compound_right.note"),2)->setText("right_note");for(const auto& name:{"builder_compound_right.code","builder_compound_right.tenant"})qobject_cast<QComboBox*>(fields->cellWidget(fieldRow(fields,name),3))->setCurrentIndex(1);assert(dialog->findChild<QPushButton*>("native-query-builder-apply")->isEnabled());dialog->findChild<QPushButton*>("native-query-builder-apply")->click();});
    const auto compound=linaccess::editNativeQueryDesign(&window,database,{},[]{});assert(compound && compound->state.value("version").toInt()==4 && compound->state.value("joins").toArray().first().toObject().value("conditions").toArray().size()==2);const auto compoundRows=linaccess::executeAccessQueryPlan(database,linaccess::compileAccessQuery(compound->sql),{});assert(compoundRows.rows.size()==3 && compoundRows.columns==QStringList({"left_id","right_note"}));QSqlQuery compoundReference(database);assert(compoundReference.exec("SELECT l.id,r.note FROM builder_compound_right AS r LEFT JOIN builder_compound_left AS l ON l.parent=r.code AND l.tenant=r.tenant ORDER BY r.code,r.tenant"));for(const auto& row:compoundRows.rows){assert(compoundReference.next());for(int column=0;column<2;++column){assert(row[column].isNull()==compoundReference.value(column).isNull());assert(row[column].toString()==compoundReference.value(column).toString());}}assert(!compoundReference.next());compoundReference.finish();assert(reads==beforeSelfJoin);
    auto inequalityState=compound->state;auto inequalityJoins=inequalityState.value("joins").toArray();auto inequalityJoin=inequalityJoins.first().toObject();inequalityJoin.insert("kind","INNER");auto comparisons=inequalityJoin.value("conditions").toArray();auto secondComparison=comparisons.at(1).toObject();secondComparison.insert("operator","<=");comparisons[1]=secondComparison;inequalityJoin.insert("conditions",comparisons);inequalityJoins[0]=inequalityJoin;inequalityState.insert("joins",inequalityJoins);auto inequalityFields=inequalityState.value("fields").toArray();auto firstField=inequalityFields.first().toObject();firstField.insert("sort",1);inequalityFields[0]=firstField;inequalityState.insert("fields",inequalityFields);
    QTimer::singleShot(0,&window,[&]{auto* dialog=builder();QTimer::singleShot(0,dialog,[]{auto* joins=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(joins->findChild<QPlainTextEdit*>("native-query-join-sql")->toPlainText().contains(" <= "));joins->reject();});dialog->findChild<QPushButton*>("native-query-builder-joins")->click();assert(dialog->findChild<QPushButton*>("native-query-builder-apply")->isEnabled());dialog->findChild<QPushButton*>("native-query-builder-apply")->click();});const auto inequality=linaccess::editNativeQueryDesign(&window,database,inequalityState,[]{});assert(inequality);const auto inequalityRows=linaccess::executeAccessQueryPlan(database,linaccess::compileAccessQuery(inequality->sql),{});assert(inequalityRows.rows.size()==3);assert(compoundReference.exec("SELECT l.id,r.note FROM builder_compound_left AS l INNER JOIN builder_compound_right AS r ON l.parent=r.code AND l.tenant<=r.tenant ORDER BY l.id,r.code,r.tenant"));for(const auto& row:inequalityRows.rows){assert(compoundReference.next());for(int column=0;column<2;++column)assert(row[column].toString()==compoundReference.value(column).toString());}assert(!compoundReference.next());compoundReference.finish();assert(sql.exec("DROP TABLE builder_compound_left"));assert(sql.exec("DROP TABLE builder_compound_right"));sql.finish();
    const auto beforeActions=reads;assert(sql.exec("CREATE TABLE builder_append_target(id INTEGER PRIMARY KEY,label TEXT,score REAL,origin TEXT DEFAULT 'native')"));sql.finish();QString makeSql,appendSql;
    const auto selectActionSource=[&](QDialog* dialog){dialog->findChild<QComboBox*>("native-query-builder-source")->setCurrentText("builder_input");auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");fields->item(fieldRow(fields,"id"),0)->setCheckState(Qt::Unchecked);fields->item(fieldRow(fields,"extra"),0)->setCheckState(Qt::Unchecked);fields->item(fieldRow(fields,"label"),2)->setText("shown");fields->item(fieldRow(fields,"score"),4)->setText(">= BuilderProbe()");};
    QTimer::singleShot(0,&window,[&]{auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-query-designer");QTimer::singleShot(0,editor,[&]{auto* dialog=builder();selectActionSource(dialog);QTimer::singleShot(0,dialog,[]{auto* action=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(action && action->objectName()=="native-query-action");auto* type=action->findChild<QComboBox*>("native-query-action-type");type->setCurrentIndex(type->findData("make_table"));action->findChild<QLineEdit*>("native-query-action-name")->setText("builder_created");action->findChild<QPushButton*>("native-query-action-apply")->click();});dialog->findChild<QPushButton*>("native-query-builder-action")->click();assert(reads==beforeActions && dialog->findChild<QPushButton*>("native-query-builder-apply")->isEnabled());dialog->findChild<QPushButton*>("native-query-builder-apply")->click();});editor->findChild<QPushButton*>("native-query-design")->click();makeSql=editor->findChild<QPlainTextEdit*>("native-query-sql")->toPlainText();assert(linaccess::compileAccessQuery(makeSql).daoQueryType==80 && reads==beforeActions);assert(sql.exec("SELECT COUNT(*) FROM main.sqlite_schema WHERE name='builder_created'") && sql.next() && sql.value(0).toInt()==0);sql.finish();editor->findChild<QPushButton*>("native-query-run")->click();assert(reads>beforeActions);assert(sql.exec("SELECT shown,score FROM builder_created ORDER BY score"));assert(sql.next() && sql.value(0).toString()=="rowB" && sql.value(1).toDouble()==4 && sql.next() && sql.value(0).toString()=="rowC" && sql.value(1).toDouble()==6 && !sql.next());sql.finish();editor->findChild<QLineEdit*>("native-query-name")->setText("visual_make");editor->findChild<QPushButton*>("native-query-save")->click();});createQuery(window)->trigger();
    assert(sql.exec("SELECT definition FROM _la_objects WHERE kind='query' AND name='visual_make'") && sql.next());const auto makeDefinition=QJsonDocument::fromJson(sql.value(0).toByteArray()).object();sql.finish();assert(makeDefinition.value("sql").toString()==makeSql);const auto afterMake=reads;
    QTimer::singleShot(0,&window,[&]{auto* dialog=builder();assert(!dialog->findChild<QPushButton*>("native-query-builder-apply")->isEnabled());QTimer::singleShot(0,dialog,[]{auto* action=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(action->findChild<QComboBox*>("native-query-action-type")->currentData().toString()=="make_table" && action->findChild<QLineEdit*>("native-query-action-name")->text()=="builder_created");action->reject();});dialog->findChild<QPushButton*>("native-query-builder-action")->click();assert(reads==afterMake);dialog->reject();});assert(!linaccess::editNativeQueryDesign(&window,database,makeDefinition.value("visual_query").toObject().value("design").toObject(),[]{}));
    QTimer::singleShot(0,&window,[&]{auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-query-designer");QTimer::singleShot(0,editor,[&]{auto* dialog=builder();selectActionSource(dialog);QTimer::singleShot(0,dialog,[]{auto* action=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(action && action->objectName()=="native-query-action");auto* type=action->findChild<QComboBox*>("native-query-action-type");type->setCurrentIndex(type->findData("append"));action->findChild<QComboBox*>("native-query-action-target")->setCurrentText("builder_append_target");auto* mapping=action->findChild<QTableWidget*>("native-query-action-mapping");assert(mapping->rowCount()==2 && mapping->item(0,0)->text()=="shown" && mapping->item(1,0)->text()=="score");qobject_cast<QComboBox*>(mapping->cellWidget(0,1))->setCurrentText("label");qobject_cast<QComboBox*>(mapping->cellWidget(1,1))->setCurrentText("label");action->findChild<QPushButton*>("native-query-action-apply")->click();assert(QApplication::activeModalWidget()==action);qobject_cast<QComboBox*>(mapping->cellWidget(1,1))->setCurrentText("score");action->findChild<QPushButton*>("native-query-action-apply")->click();});dialog->findChild<QPushButton*>("native-query-builder-action")->click();assert(reads==afterMake && dialog->findChild<QPushButton*>("native-query-builder-apply")->isEnabled());dialog->findChild<QPushButton*>("native-query-builder-apply")->click();});editor->findChild<QPushButton*>("native-query-design")->click();appendSql=editor->findChild<QPlainTextEdit*>("native-query-sql")->toPlainText();assert(linaccess::compileAccessQuery(appendSql).daoQueryType==64 && reads==afterMake);assert(sql.exec("SELECT COUNT(*) FROM builder_append_target") && sql.next() && sql.value(0).toInt()==0);sql.finish();editor->findChild<QPushButton*>("native-query-run")->click();assert(reads>afterMake);assert(sql.exec("SELECT label,score,origin FROM builder_append_target ORDER BY score"));assert(sql.next() && sql.value(0).toString()=="rowB" && sql.value(1).toDouble()==4 && sql.value(2).toString()=="native" && sql.next() && sql.value(0).toString()=="rowC" && sql.value(1).toDouble()==6 && sql.value(2).toString()=="native" && !sql.next());sql.finish();editor->findChild<QLineEdit*>("native-query-name")->setText("visual_append");editor->findChild<QPushButton*>("native-query-save")->click();});createQuery(window)->trigger();
    assert(sql.exec("SELECT definition FROM _la_objects WHERE kind='query' AND name='visual_append'") && sql.next());const auto appendDefinition=QJsonDocument::fromJson(sql.value(0).toByteArray()).object();sql.finish();assert(appendDefinition.value("sql").toString()==appendSql);const auto afterAppend=reads;
    QTimer::singleShot(0,&window,[&]{auto* dialog=builder();QTimer::singleShot(0,dialog,[]{auto* action=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(action->findChild<QComboBox*>("native-query-action-type")->currentData().toString()=="append" && action->findChild<QComboBox*>("native-query-action-target")->currentText()=="builder_append_target");auto* mapping=action->findChild<QTableWidget*>("native-query-action-mapping");assert(qobject_cast<QComboBox*>(mapping->cellWidget(0,1))->currentText()=="label" && qobject_cast<QComboBox*>(mapping->cellWidget(1,1))->currentText()=="score");action->reject();});dialog->findChild<QPushButton*>("native-query-builder-action")->click();assert(reads==afterAppend);dialog->reject();});assert(!linaccess::editNativeQueryDesign(&window,database,appendDefinition.value("visual_query").toObject().value("design").toObject(),[]{}));assert(sql.exec("DELETE FROM _la_objects WHERE kind='query' AND name IN ('visual_make','visual_append')"));assert(sql.exec("DROP TABLE builder_created"));assert(sql.exec("DROP TABLE builder_append_target"));sql.finish();
    assert(sql.exec("CREATE TABLE builder_modify(id INTEGER PRIMARY KEY,n INTEGER,label TEXT)"));assert(sql.exec("INSERT INTO builder_modify VALUES(1,10,'A'),(2,20,'B'),(3,30,'C')"));sql.finish();
    QTimer::singleShot(0,&window,[&]{auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-query-designer");QTimer::singleShot(0,editor,[&]{auto* dialog=builder();dialog->findChild<QComboBox*>("native-query-builder-source")->setCurrentText("builder_modify");auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");fields->item(fieldRow(fields,"id"),4)->setText(">= 2");
        QTimer::singleShot(0,dialog,[]{auto* params=qobject_cast<QDialog*>(QApplication::activeModalWidget());params->findChild<QPushButton*>("native-query-parameter-add")->click();auto* values=params->findChild<QTableWidget*>("native-query-parameter-fields");values->item(0,0)->setText("delta");qobject_cast<QComboBox*>(values->cellWidget(0,1))->setCurrentText("Long");params->findChild<QPushButton*>("native-query-parameter-apply")->click();});dialog->findChild<QPushButton*>("native-query-builder-parameters")->click();
        QTimer::singleShot(0,dialog,[]{auto* action=qobject_cast<QDialog*>(QApplication::activeModalWidget());auto* type=action->findChild<QComboBox*>("native-query-action-type");type->setCurrentIndex(type->findData("update"));auto* values=action->findChild<QTableWidget*>("native-query-action-updates");assert(values && values->rowCount()==3);int field=-1;for(int row=0;row<values->rowCount();++row)if(values->item(row,0)->text()=="n")field=row;assert(field>=0);values->item(field,0)->setCheckState(Qt::Checked);qobject_cast<QLineEdit*>(values->cellWidget(field,1))->setText("[n]+[delta]");action->findChild<QPushButton*>("native-query-action-apply")->click();});dialog->findChild<QPushButton*>("native-query-builder-action")->click();if(!dialog->findChild<QPushButton*>("native-query-builder-apply")->isEnabled())std::fprintf(stderr,"Update design: %s\n",dialog->findChild<QLabel*>("native-query-builder-status")->text().toUtf8().constData());assert(dialog->findChild<QPushButton*>("native-query-builder-apply")->isEnabled());dialog->findChild<QPushButton*>("native-query-builder-apply")->click();});editor->findChild<QPushButton*>("native-query-design")->click();const auto statement=editor->findChild<QPlainTextEdit*>("native-query-sql")->toPlainText();assert(linaccess::compileAccessQuery(statement).daoQueryType==48 && statement.contains("[delta]"));assert(sql.exec("SELECT SUM(n) FROM builder_modify") && sql.next() && sql.value(0).toInt()==60);sql.finish();QTimer::singleShot(0,editor,[]{auto* prompt=qobject_cast<QInputDialog*>(QApplication::activeModalWidget());assert(prompt);prompt->setTextValue("2");prompt->accept();});editor->findChild<QPushButton*>("native-query-run")->click();assert(sql.exec("SELECT n FROM builder_modify ORDER BY id"));assert(sql.next() && sql.value(0).toInt()==10 && sql.next() && sql.value(0).toInt()==22 && sql.next() && sql.value(0).toInt()==32 && !sql.next());sql.finish();editor->findChild<QLineEdit*>("native-query-name")->setText("visual_update");editor->findChild<QPushButton*>("native-query-save")->click();});createQuery(window)->trigger();
    assert(sql.exec("SELECT definition FROM _la_objects WHERE kind='query' AND name='visual_update'") && sql.next());const auto updateDefinition=QJsonDocument::fromJson(sql.value(0).toByteArray()).object();sql.finish();const auto updateDesign=updateDefinition.value("visual_query").toObject().value("design").toObject();assert(updateDesign.value("action").toObject().value("updates").toObject().value("n").toString()=="[n]+[delta]");
    QTimer::singleShot(0,&window,[&]{auto* dialog=builder();QTimer::singleShot(0,dialog,[]{auto* action=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(action->findChild<QComboBox*>("native-query-action-type")->currentData().toString()=="update");auto* values=action->findChild<QTableWidget*>("native-query-action-updates");int field=-1;for(int row=0;row<values->rowCount();++row)if(values->item(row,0)->text()=="n")field=row;assert(field>=0 && values->item(field,0)->checkState()==Qt::Checked && qobject_cast<QLineEdit*>(values->cellWidget(field,1))->text()=="[n]+[delta]");action->reject();});dialog->findChild<QPushButton*>("native-query-builder-action")->click();dialog->reject();});assert(!linaccess::editNativeQueryDesign(&window,database,updateDesign,[]{}));
    QTimer::singleShot(0,&window,[&]{auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-query-designer");QTimer::singleShot(0,editor,[]{auto* dialog=builder();dialog->findChild<QComboBox*>("native-query-builder-source")->setCurrentText("builder_modify");auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");fields->item(fieldRow(fields,"id"),4)->setText("= 3");QTimer::singleShot(0,dialog,[]{auto* action=qobject_cast<QDialog*>(QApplication::activeModalWidget());auto* type=action->findChild<QComboBox*>("native-query-action-type");type->setCurrentIndex(type->findData("delete"));action->findChild<QPushButton*>("native-query-action-apply")->click();});dialog->findChild<QPushButton*>("native-query-builder-action")->click();if(!dialog->findChild<QPushButton*>("native-query-builder-apply")->isEnabled())std::fprintf(stderr,"Delete design: %s\n",dialog->findChild<QLabel*>("native-query-builder-status")->text().toUtf8().constData());assert(dialog->findChild<QPushButton*>("native-query-builder-apply")->isEnabled());dialog->findChild<QPushButton*>("native-query-builder-apply")->click();});editor->findChild<QPushButton*>("native-query-design")->click();assert(linaccess::compileAccessQuery(editor->findChild<QPlainTextEdit*>("native-query-sql")->toPlainText()).daoQueryType==32);assert(sql.exec("SELECT COUNT(*) FROM builder_modify") && sql.next() && sql.value(0).toInt()==3);sql.finish();editor->findChild<QPushButton*>("native-query-run")->click();assert(sql.exec("SELECT id,n FROM builder_modify ORDER BY id"));assert(sql.next() && sql.value(0).toInt()==1 && sql.value(1).toInt()==10 && sql.next() && sql.value(0).toInt()==2 && sql.value(1).toInt()==22 && !sql.next());sql.finish();editor->findChild<QLineEdit*>("native-query-name")->setText("visual_delete");editor->findChild<QPushButton*>("native-query-save")->click();});createQuery(window)->trigger();
    assert(sql.exec("DELETE FROM _la_objects WHERE kind='query' AND name IN ('visual_update','visual_delete')"));assert(sql.exec("DROP TABLE builder_modify"));sql.finish();
    assert(sql.exec("CREATE TABLE builder_top(id INTEGER,rankValue INTEGER,label TEXT)"));assert(sql.exec("INSERT INTO builder_top VALUES(1,10,'A'),(2,20,'B'),(3,20,'C'),(4,30,'D')"));sql.finish();const auto beforeTop=reads;QString topSql;
    QTimer::singleShot(0,&window,[&]{auto* editor=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(editor && editor->objectName()=="native-query-designer");QTimer::singleShot(0,editor,[&]{auto* dialog=builder();dialog->findChild<QComboBox*>("native-query-builder-source")->setCurrentText("builder_top");auto* fields=dialog->findChild<QTableWidget*>("native-query-builder-fields");fields->item(fieldRow(fields,"rankValue"),0)->setCheckState(Qt::Unchecked);fields->item(fieldRow(fields,"rankValue"),4)->setText(">= BuilderProbe()");qobject_cast<QComboBox*>(fields->cellWidget(fieldRow(fields,"rankValue"),3))->setCurrentIndex(1);dialog->findChild<QSpinBox*>("native-query-builder-top")->setValue(2);assert(reads==beforeTop && !dialog->findChild<QPushButton*>("native-query-builder-action")->isEnabled());assert(dialog->findChild<QPushButton*>("native-query-builder-apply")->isEnabled());dialog->findChild<QPushButton*>("native-query-builder-apply")->click();});editor->findChild<QPushButton*>("native-query-design")->click();topSql=editor->findChild<QPlainTextEdit*>("native-query-sql")->toPlainText();assert(linaccess::compileAccessQuery(topSql).topLimit==2 && reads==beforeTop);editor->findChild<QPushButton*>("native-query-run")->click();auto* table=editor->findChild<QTableView*>();assert(table && table->model()->rowCount()==3 && table->model()->columnCount()==2 && table->model()->headerData(0,Qt::Horizontal).toString()=="id" && table->model()->headerData(1,Qt::Horizontal).toString()=="label" && reads>beforeTop);QMap<int,QString> actual;for(int row=0;row<table->model()->rowCount();++row)actual.insert(table->model()->index(row,0).data().toInt(),table->model()->index(row,1).data().toString());QSqlQuery reference(database);assert(reference.exec("SELECT id,label FROM builder_top WHERE rankValue>=4 AND rankValue<=(SELECT rankValue FROM builder_top WHERE rankValue>=4 ORDER BY rankValue LIMIT 1 OFFSET 1) ORDER BY id"));QMap<int,QString> expected;while(reference.next())expected.insert(reference.value(0).toInt(),reference.value(1).toString());assert(actual==expected && actual.size()==3);reference.finish();editor->findChild<QLineEdit*>("native-query-name")->setText("visual_top");editor->findChild<QPushButton*>("native-query-save")->click();});createQuery(window)->trigger();
    assert(sql.exec("SELECT definition FROM _la_objects WHERE kind='query' AND name='visual_top'") && sql.next());const auto topDefinition=QJsonDocument::fromJson(sql.value(0).toByteArray()).object();sql.finish();const auto topDesign=topDefinition.value("visual_query").toObject().value("design").toObject();assert(topDesign.value("version").toInt()==4 && topDesign.value("top").toInt()==2 && topDefinition.value("sql").toString()==topSql);const auto afterTop=reads;
    QTimer::singleShot(0,&window,[&]{auto* dialog=builder();auto* sources=dialog->findChild<QComboBox*>("native-query-builder-source");assert(sources->findText("visual_top")>=0);for(int row=0;row<sources->count();++row)assert(!sources->itemText(row).startsWith("__la_top_",Qt::CaseInsensitive));auto* top=dialog->findChild<QSpinBox*>("native-query-builder-top");assert(top->value()==2 && reads==afterTop);top->setValue(0);assert(dialog->findChild<QPushButton*>("native-query-builder-action")->isEnabled());dialog->findChild<QPushButton*>("native-query-builder-apply")->click();});const auto allRows=linaccess::editNativeQueryDesign(&window,database,topDesign,[]{});assert(allRows && linaccess::compileAccessQuery(allRows->sql).topLimit==0 && reads==afterTop);assert(linaccess::executeAccessQueryPlan(database,linaccess::compileAccessQuery(allRows->sql),{}).rows.size()==4 && reads>afterTop);
    auto invalidTop=topDesign;invalidTop.insert("top",1.5);const auto afterTopClear=reads;QTimer::singleShot(0,&window,[]{auto* dialog=builder();assert(!dialog->findChild<QPushButton*>("native-query-builder-apply")->isEnabled());dialog->reject();});assert(!linaccess::editNativeQueryDesign(&window,database,invalidTop,[]{}));assert(reads==afterTopClear);assert(sql.exec("DELETE FROM _la_objects WHERE kind='query' AND name='visual_top'"));assert(linaccess::installAccessQueryViews(database)>=0);assert(sql.exec("DROP TABLE builder_top"));sql.finish();
    assert(sql.exec("SELECT COUNT(*) FROM builder_input") && sql.next() && sql.value(0).toInt()==3);sql.finish();
    assert(sql.exec("DELETE FROM _la_objects WHERE kind='query' AND name IN ('visual_probe','visual_manual')"));assert(linaccess::installAccessQueryViews(database)>=0);assert(sql.exec("DROP TABLE builder_input"));sql.finish();
    assert(sqlite3_create_function_v2(native,"BuilderProbe",0,SQLITE_UTF8,nullptr,nullptr,nullptr,nullptr,nullptr)==SQLITE_OK);
}
