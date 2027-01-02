#include "native_report_control_geometry.hpp"
#include "native_report_grouping.hpp"
#include <QCheckBox>
#include <QPrintPreviewWidget>
#include "native_report_printer.hpp"
#include "native_report_direct_output.hpp"
#include <algorithm>
#include "native_report_embedded_raster.hpp"
#include "vba_debugger.hpp"
#include "access_form_preview.hpp"
#include "access_list_box.hpp"
#include "execution_capabilities.hpp"
#include "original_bound_value.hpp"
#include "access_format.hpp"
#include "access_form_objects.hpp"
#include "access_form_import.hpp"
#include "access_table_import.hpp"
#include "access_autonumber.hpp"
#include "access_query.hpp"
#include "native_query_builder.hpp"
#include "dao_database.hpp"
#include "sqlite_execution.hpp"
#include "jet_sql_functions.hpp"
#include "jet_macro_source.hpp"
#include "native_macro.hpp"
#include "vba_source_codec.hpp"
#include "vba_analyzer.hpp"
#include "vba_qt_value.hpp"
#include "vba_currency.hpp"
#include "native_send_keys.hpp"
#include "native_report_metadata.hpp"
#include "native_document_catalog.hpp"
#include "native_access_warnings.hpp"
#include <QAction>
#include <QDialogButtonBox>
#include <QPlainTextEdit>
#include <QDoubleSpinBox>
#include <QPageSize>
#include <QProcess>
#include <QCoreApplication>
#include <QCryptographicHash>
#include <QDir>
#include <QDataStream>
#include <QFile>
#include <QFileInfo>
#include <QJsonArray>
#include <QJsonDocument>
#include <QJsonObject>
#include <QLineEdit>
#include <QLocale>
#include <QLabel>
#include <QKeyEvent>
#include <QComboBox>
#include <QAbstractItemView>
#include <QScrollArea>
#include <QTableView>
#include <QHeaderView>
#include <QToolButton>
#include <QPushButton>
#include <QRadioButton>
#include <QMouseEvent>
#include <QMainWindow>
#include <QMenuBar>
#include <QMenu>
#include <QToolBar>
#include <QTimer>
#include <QTest>
#include <QApplication>
#include <QClipboard>
#include <QMessageBox>
#include <QPrintDialog>
#include <QRegularExpression>
#include <QSqlQuery>
#include <QSqlDriver>
#include <QSqlRecord>
#include <QSqlError>
#include <QTemporaryDir>
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <array>
#include <cassert>
#include <iostream>
#include <limits>
#include <memory>
#include <set>
#include <cmath>
namespace {
// Independent row binding for expected sums; never calls report aggregates,
// control caches or group scopes and never executes original source modules.
class ReportSourceRowHost final : public linaccess::VbaHost {
public:
    ReportSourceRowHost(const linaccess::AccessQueryResult& source,const QVariantList& row):source_(source),row_(row) {}
    linaccess::VbaValue expressionValue(std::string_view name,bool reference) override {
        if(reference) throw linaccess::VbaRuntimeError(3251,"Reference in source-row sum unsupported");
        const auto key=QString::fromUtf8(name.data(),static_cast<qsizetype>(name.size()));
        int found=-1;
        for(int column=0;column<source_.columns.size();++column) if(source_.columns[column].compare(key,Qt::CaseInsensitive)==0) {assert(found<0);found=column;}
        if(found<0) throw linaccess::VbaRuntimeError(2465,"Source-row field unavailable");
        return linaccess::qtFieldValue(row_[found],source_.columnTypes.value(found));
    }
    std::optional<std::string> field(std::string_view name) override {return expressionValue(name,false).asField();}
    void setField(std::string_view,std::optional<std::string>) override {throw linaccess::VbaRuntimeError(3251,"Read-only source row");}
    void message(std::string_view) override {throw linaccess::VbaRuntimeError(3251,"Source row has no UI");}
    void saveRecord() override {throw linaccess::VbaRuntimeError(3251,"Read-only source row");}
private:
    const linaccess::AccessQueryResult& source_;const QVariantList& row_;
};
class ReportSourceAggregateHost final : public linaccess::VbaHost {
public:
    explicit ReportSourceAggregateHost(const linaccess::AccessQueryResult& source):source_(source) {}
    std::optional<std::string> field(std::string_view) override {throw linaccess::VbaRuntimeError(3251,"Scalar field outside source aggregate");}
    void setField(std::string_view,std::optional<std::string>) override {throw linaccess::VbaRuntimeError(3251,"Read-only source aggregate");}
    void message(std::string_view) override {throw linaccess::VbaRuntimeError(3251,"Source aggregate has no UI");}
    void saveRecord() override {throw linaccess::VbaRuntimeError(3251,"Read-only source aggregate");}
    linaccess::VbaValue expressionAggregate(std::string_view function,std::string_view field,bool all) override {
        if(all) {assert(function=="count");return linaccess::VbaValue::numeric(source_.rows.size());}
        return accumulate(function,[&](ReportSourceRowHost& row) {return row.expressionValue(field,false);});
    }
    linaccess::VbaValue expressionAggregateExpression(std::string_view function,std::string_view expression) override {
        return accumulate(function,[&](ReportSourceRowHost& row) {return linaccess::evaluateAccessExpression(expression,row);});
    }
private:
    template<class Read> linaccess::VbaValue accumulate(std::string_view function,Read read) {
        assert(function=="sum" || function=="count");
        long double total=0,units=0;int count=0;bool currency=false;
        for(const auto& values:source_.rows) {
            ReportSourceRowHost row(source_,values);const auto item=read(row);
            assert(item.kind!=linaccess::VbaValue::Kind::Error);
            if(item.kind==linaccess::VbaValue::Kind::Null) continue;
            if(function=="count") {++count;continue;}
            if(!count) currency=item.kind==linaccess::VbaValue::Kind::Currency;
            assert(currency==(item.kind==linaccess::VbaValue::Kind::Currency));
            if(currency) units+=item.currencyUnits;else total+=item.asNumber();++count;
        }
        if(function=="count") return linaccess::VbaValue::numeric(count);
        if(!count) return {};
        if(currency) {
            assert(units>=std::numeric_limits<std::int64_t>::min() && units<=std::numeric_limits<std::int64_t>::max());
            return linaccess::VbaValue::currency(static_cast<std::int64_t>(units));
        }
        return linaccess::VbaValue::numeric(static_cast<double>(total));
    }
    const linaccess::AccessQueryResult& source_;
};
struct CashSnapshot {
    qint64 journal{},details{},headers{};
    bool operator==(const CashSnapshot&) const = default;
};
CashSnapshot cashSnapshot(QSqlDatabase db) {
    QSqlQuery check(db);
    assert(check.exec("SELECT (SELECT COUNT(*) FROM tblJournal),"
                      "(SELECT COUNT(*) FROM tblRechnungenDetails),(SELECT COUNT(*) FROM tblRechnungskopf)") && check.next());
    return {check.value(0).toLongLong(),check.value(1).toLongLong(),check.value(2).toLongLong()};
}

QByteArray cashRowDigest(QSqlDatabase db) {
    QCryptographicHash hash(QCryptographicHash::Sha256);
    for(const auto* name:{"tblJournal","tblRechnungenDetails","tblRechnungskopf","tblBon"}) {
        QSqlQuery values(db);assert(values.exec("SELECT rowid,* FROM ["+QString(name)+"] ORDER BY rowid"));
        while(values.next()) {QByteArray bytes;QDataStream stream(&bytes,QIODevice::WriteOnly);stream<<qint32(values.record().count());for(int i=0;i<values.record().count();++i)stream<<values.value(i);assert(stream.status()==QDataStream::Ok);hash.addData(bytes);}
        assert(!values.lastError().isValid());hash.addData(QByteArray(name));
    }
    return hash.result();
}
void verifyOriginalCashFloatCancel(QSqlDatabase db,AccessFormPreview& initialized,const QByteArray& code) {
    const auto sourceText=linaccess::decodeVbaSource(code);
    const QRegularExpression guarded(R"re(Private\s+Sub\s+Vorgabe_Click\(\)[\s\S]*?If\s+InputBox\("[^"]*"\)\s*=\s*"[^"]+"\s+Then)re",QRegularExpression::CaseInsensitiveOption);
    assert(guarded.match(sourceText).hasMatch());
    const auto before=cashRowDigest(db);int dialogs=0;bool unexpected=false;
    QTimer cancel;QObject::connect(&cancel,&QTimer::timeout,&initialized,[&] {
        auto* modal=qobject_cast<QDialog*>(QApplication::activeModalWidget());if(!modal||modal==&initialized)return;
        if(modal->objectName()!="access-input-box"){unexpected=true;modal->reject();return;}
        ++dialogs;auto* button=modal->findChild<QPushButton*>("access-input-box-cancel");assert(button);button->click();
    });
    QApplication::setActiveWindow(&initialized);cancel.start(1);std::vector<linaccess::VbaValue> args;
    const auto canceled=initialized.executeProcedure("Vorgabe_Click",args);cancel.stop();
    if(canceled.status!=linaccess::VbaExecutionStatus::Completed||dialogs!=1||unexpected)
        std::cerr<<"Original InputBox cancel: status="<<static_cast<int>(canceled.status)<<", error="<<canceled.errorNumber<<", line="<<canceled.line<<", dialogs="<<dialogs<<", unexpected="<<unexpected<<'\n';
    assert(canceled.status==linaccess::VbaExecutionStatus::Completed&&dialogs==1&&!unexpected&&cashRowDigest(db)==before);
    auto* target=initialized.findChild<QLineEdit*>("access-control-Andere");assert(target&&initialized.focusWidget()==target);
    std::cout<<"Original cash-float InputBox: actual cancellation, unchanged cash/invoice/basket rows and restored focus verified.\n";
}
void verifySyntheticCashFloat(QSqlDatabase db,const QString& formName,const QByteArray& definition,const QByteArray& code) {
    // Replace only the original authentication comparison in an in-memory
    // test variant. Never read or copy the original credential into a test
    // input; the hash-checked original source file and its cancel test stay intact.
    auto synthetic=linaccess::decodeVbaSource(code);
    const QRegularExpression gate(R"re(Private\s+Sub\s+Vorgabe_Click\(\)[\s\S]*?If\s+InputBox\("[^"]*"\)\s*=\s*("[^"]+")\s+Then)re",QRegularExpression::CaseInsensitiveOption);
    const auto match=gate.match(synthetic);assert(match.hasMatch()&&match.capturedLength(1)>2);
    const QString token="LinAccess-float-test-only";synthetic.replace(match.capturedStart(1),match.capturedLength(1),'"'+token+'"');
    for(const qint64 delta:{12345LL,-23456LL}) {
        const auto initial=cashRowDigest(db);QSqlQuery guard(db);assert(guard.exec("SAVEPOINT synthetic_cash_float"));guard.finish();
        {
            QMainWindow window;auto* toolbar=window.addToolBar("Project");toolbar->addAction("Test command");toolbar->setEnabled(false);auto* menu=window.menuBar();menu->addMenu("Project")->addAction(toolbar->actions().first());menu->setEnabled(false);
            AccessFormPreview form(formName,definition,synthetic.toUtf8(),db,&window);form.show();QApplication::setActiveWindow(&form);QApplication::processEvents();
            const auto open=form.eventResult("OnOpen"),load=form.eventResult("OnLoad");assert(open&&open->status==linaccess::VbaExecutionStatus::Completed&&load&&load->status==linaccess::VbaExecutionStatus::Completed);
            const auto model=makePreviewFormObject(form);const auto cash=model->item("Kasse");assert(cash.kind!=linaccess::VbaValue::Kind::Error);
            const auto base=cash.kind==linaccess::VbaValue::Kind::Null?0:linaccess::convertCurrency(cash).currencyUnits;
            const auto requested=linaccess::currencyBinary("+",linaccess::VbaValue::currency(base),linaccess::VbaValue::currency(delta));
            const auto next=model->item("nextReNr");assert(next.kind!=linaccess::VbaValue::Kind::Null&&next.kind!=linaccess::VbaValue::Kind::Error);const auto number=next.asNumber();
            const auto before=cashSnapshot(db);QSqlQuery check(db);assert(check.exec("SELECT COUNT(*) FROM tblBon")&&check.next());const auto basket=check.value(0).toLongLong();check.finish();
            int dialogs=0;bool unexpected=false;QTimer respond;QObject::connect(&respond,&QTimer::timeout,&form,[&] {
                auto* modal=qobject_cast<QDialog*>(QApplication::activeModalWidget());if(!modal||modal==&form)return;
                if(modal->objectName()!="access-input-box"||dialogs>=2){unexpected=true;modal->reject();return;}
                auto* input=modal->findChild<QLineEdit*>("access-input-box-editor");auto* button=modal->findChild<QPushButton*>("access-input-box-ok");assert(input&&button);
                input->setText(dialogs++==0?token:QString::fromStdString(requested.asText()));button->click();
            });
            respond.start(1);std::vector<linaccess::VbaValue> args;const auto result=form.executeProcedure("Vorgabe_Click",args);respond.stop();
            if(result.status!=linaccess::VbaExecutionStatus::Completed||dialogs!=2||unexpected)std::cerr<<"Synthetic cash-float path: status="<<static_cast<int>(result.status)<<", error="<<result.errorNumber<<", line="<<result.line<<", dialogs="<<dialogs<<", unexpected="<<unexpected<<'\n';
            assert(result.status==linaccess::VbaExecutionStatus::Completed&&dialogs==2&&!unexpected);
            const auto after=cashSnapshot(db);assert(after.journal==before.journal+2&&after.details==before.details+1&&after.headers==before.headers+1);
            const auto ticks=[&](int column){const auto value=check.value(column);assert(value.userType()==QMetaType::LongLong&&value.toLongLong()==delta);};
            const int address=delta>0?4:3;const qint64 article=delta>0?99999999:99999998;
            assert(check.exec("SELECT Preis,Summe,Menge,ReNr,ArtikelNr,Adressen_ID,Bezeichnung FROM tblRechnungenDetails ORDER BY rowid DESC LIMIT 1")&&check.next());ticks(0);ticks(1);assert(check.value(2).toDouble()==1&&check.value(3).toDouble()==number&&check.value(4).toLongLong()==article&&check.value(5).toInt()==address&&check.value(6).toString()=="Geldentnahme/Geldeinlage");check.finish();
            assert(check.exec("SELECT Preis,Summe,Menge,ReNr,ArtikelNr,Adressen_ID,BuTyp,Bezeichnung,Datum FROM (SELECT rowid,* FROM tblJournal ORDER BY rowid DESC LIMIT 2) ORDER BY rowid")&&check.next());ticks(0);ticks(1);assert(check.value(2).toDouble()==1&&check.value(3).toDouble()==number&&check.value(4).toLongLong()==article&&check.value(5).toInt()==address&&check.value(6).toInt()==7&&check.value(7).toString()=="Geldentnahme/Geldeinlage"&&!check.value(8).isNull());
            assert(check.next()&&check.value(7).toString()=="-----");for(int i:{0,1,2,3,4,5,6,8})assert(check.value(i).isNull());assert(!check.next());check.finish();
            assert(check.exec("SELECT Summe,gegeben,[zurück],Adressen_ID,BuTyp,ReNr,Datum FROM tblRechnungskopf ORDER BY rowid DESC LIMIT 1")&&check.next());ticks(0);assert(check.value(1).toDouble()==0&&std::abs(check.value(2).toDouble()-delta/10000.0)<1e-12&&check.value(3).toInt()==address&&check.value(4).toInt()==10&&check.value(5).toDouble()==number&&!check.value(6).isNull());check.finish();
            assert(check.exec("SELECT COUNT(*) FROM tblBon")&&check.next()&&check.value(0).toLongLong()==basket);check.finish();
            auto* target=form.findChild<QLineEdit*>("access-control-Andere");assert(target&&form.focusWidget()==target);assert(form.close());
        }
        assert(guard.exec("ROLLBACK TO synthetic_cash_float")&&guard.exec("RELEASE synthetic_cash_float"));guard.finish();assert(cashRowDigest(db)==initial);
    }
    std::cout<<"Synthetic-authentication cash-float test: positive and negative exact Currency bookings, actual two dialogs, journal/invoice/header writes and rollback verified.\n";
}

void verifyOriginalCashPayment(QSqlDatabase db,AccessFormPreview& form,const CashSnapshot& before) {
    // The form defines change as amount minus tender. Keep that sign,
    // including the fourth decimal place, when checking the original code.
    const auto model=makePreviewFormObject(form);
    model->assignItem("gegeben",linaccess::VbaValue::currency(20000));
    const auto change=model->item("Rueckgeld");
    assert(change.kind==linaccess::VbaValue::Kind::Currency && change.currencyUnits==-7655);
    const auto number=model->item("nextReNr").asNumber();
    auto* button=form.findChild<QPushButton*>("access-control-BAR");
    assert(button && button->isVisible() && button->isEnabled());
    button->click();
    const auto event=form.eventResult("control:BAR:Click");
    assert(event && event->status==linaccess::VbaExecutionStatus::Completed);
    const auto after=cashSnapshot(db);
    assert(after.journal==before.journal+6 && after.details==before.details+1 && after.headers==before.headers+1);
    QSqlQuery check(db);
    assert(check.exec("SELECT COUNT(*) FROM tblBon") && check.next() && !check.value(0).toLongLong());
    const auto ticks=[&](int column,qint64 expected) {
        const auto value=check.value(column);
        assert(!value.isNull() && value.userType()==QMetaType::LongLong && value.toLongLong()==expected);
    };
    assert(check.exec("SELECT Preis,Summe,Menge,ReNr FROM tblRechnungenDetails ORDER BY rowid DESC LIMIT 1") && check.next());
    ticks(0,12345); ticks(1,12345);
    assert(check.value(2).toInt()==1 && check.value(3).toDouble()==number);
    assert(check.exec("SELECT Summe,gegeben,[zurück],ReNr FROM tblRechnungskopf ORDER BY rowid DESC LIMIT 1") && check.next());
    ticks(0,12345);
    // Tender and change are declared Double in this source table.
    assert(check.value(1).toDouble()==2.0 && std::abs(check.value(2).toDouble()+0.7655)<1e-12 && check.value(3).toDouble()==number);
    assert(check.exec("SELECT Preis,Summe,ReNr FROM (SELECT rowid,Preis,Summe,ReNr FROM tblJournal ORDER BY rowid DESC LIMIT 6) ORDER BY rowid"));
    for(const qint64 amount:{12345,12345,20000,-7655}) {
        assert(check.next() && check.value(2).toDouble()==number);
        ticks(1,amount);
    }
    for(int i=0;i<2;++i) assert(check.next() && check.value(0).isNull() && check.value(1).isNull());
    assert(!check.next() && !check.lastError().isValid());
}

void verifyOriginalReceiptBoundary(QSqlDatabase db,AccessFormPreview& form,const CashSnapshot& before) {
    // A second sale exercises the original invoice path. The source performs
    // writes before printing. Keep the entire sequence in the caller's savepoint.
    auto model=makePreviewFormObject(form);
    model->assignItem("cmboBuTyp",linaccess::VbaValue::numeric(2));
    std::vector<linaccess::VbaValue> none;
    const auto changed=form.executeProcedure("cmboBuTyp_AfterUpdate",none);
    assert(changed.status==linaccess::VbaExecutionStatus::Completed);
    auto* button=form.findChild<QPushButton*>("access-control-TB");
    assert(button && button->isVisible() && button->isEnabled());
    int dialogs=0;
    QTimer reject;
    reject.setInterval(5);
    QObject::connect(&reject,&QTimer::timeout,[&] {
        if(auto* modal=qobject_cast<QDialog*>(QApplication::activeModalWidget());modal && modal!=&form) {
            ++dialogs;
            modal->reject();
        }
    });
    reject.start();
    button->click();
    reject.stop();
    const auto event=form.eventResult("control:TB:Click");
    assert(event && event->status==linaccess::VbaExecutionStatus::Error && event->errorNumber==3251 && event->line==2152);
    assert(event->explanation.find("GroupInterval")!=std::string::npos && dialogs==0);
    const auto after=cashSnapshot(db);
    assert(after.details==before.details+1 && after.headers==before.headers+1);
    const auto source=linaccess::accessQuerySource(db,"qryltzteRe");
    const auto direct=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(source),{});
    const auto saved=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery("SELECT * FROM [qryltzteRe]"),{});
    assert(saved.rows.size()==1 && saved.rows==direct.rows);
    const auto column=saved.columns.indexOf("ArtSumme");
    assert(column>=0 && saved.columnTypes.value(column)=="CURRENCY_TICKS" && saved.rows[0][column].toLongLong()==12345);
    linaccess::drainNativeKeys();
    std::cout<<"Original invoice: matching ranked receipt totals, incomplete grouping refused before output.\n";
}

class OriginalKeyDelivery final : public QObject {
public:
    explicit OriginalKeyDelivery(QWidget& scope):scope_(scope) { QApplication::instance()->installEventFilter(this); }
    ~OriginalKeyDelivery() override { QApplication::instance()->removeEventFilter(this); }
    int presses{},dialogs{};
    QString deliveredText,beforeReturn;
    bool sawReturn{};
    QPointer<QWidget> firstReceiver;
    bool initialWholeSelection{};
protected:
    bool eventFilter(QObject* object,QEvent* event) override {
        if (event->type()==QEvent::Show && qobject_cast<QMessageBox*>(object)) ++dialogs;
        if (event->type()==QEvent::KeyPress)
            if (auto* widget=qobject_cast<QWidget*>(object);widget && (widget==&scope_ || scope_.isAncestorOf(widget))) {
                ++presses;
                if (!firstReceiver) {
                    firstReceiver=widget;
                    if (auto* editor=qobject_cast<QLineEdit*>(widget)) initialWholeSelection=editor->selectedText()==editor->text();
                }
                const auto* key=static_cast<QKeyEvent*>(event);
                if (!sawReturn && (key->key()==Qt::Key_Return || key->key()==Qt::Key_Enter))
                    if (auto* editor=qobject_cast<QLineEdit*>(widget)) { beforeReturn=editor->text(); sawReturn=true; }
                deliveredText+=key->text();
            }
        return false;
    }
private:
    QWidget& scope_;
};
QWidget* controlInDocument(AccessFormPreview& document,const QString& canonical) {
    QWidget* found=nullptr;
    for (auto* widget:document.findChildren<QWidget*>("access-control-"+canonical)) {
        auto* owner=widget->parentWidget();
        while (owner && !dynamic_cast<AccessFormPreview*>(owner)) owner=owner->parentWidget();
        if (owner==&document) { assert(!found); found=widget; }
    }
    assert(found); return found;
}
int primeOriginalSearchInputs(const QString& source,QSqlDatabase db,AccessFormPreview& form,const linaccess::AccessFormLayout& layout) {
    const auto name=QString::fromStdString(makePreviewFormObject(form)->member("Name",{}).asText());
    const QRegularExpression references(R"((?:\[Formulare\]|Formulare|\[Forms\]|Forms)\s*!\s*(?:\[([^\]]+)\]|([\p{L}\p{N}_]+))\s*!\s*(?:\[([^\]]+)\]|([\p{L}\p{N}_]+)))",QRegularExpression::CaseInsensitiveOption);
    const QRegularExpression likeOperand(R"rx(\bLIKE\s*\(*\s*(?:(?:'(?:[^']|'')*'|"(?:[^"]|"")*")\s*&\s*)?$)rx",QRegularExpression::CaseInsensitiveOption);
    const QRegularExpression equalsOperand(R"((?:\[([^\]]+)\]|([\p{L}\p{N}_]+))\s*\.\s*(?:\[([^\]]+)\]|([\p{L}\p{N}_]+))\s*\)*\s*=\s*\(*\s*$)",QRegularExpression::CaseInsensitiveOption);
    QStringList queryNames;
    QSqlQuery catalog(db); assert(catalog.exec("SELECT DISTINCT name FROM _la_access_artifacts WHERE kind='query'"));
    while (catalog.next()) queryNames.append(catalog.value(0).toString()); catalog.finish();
    QSet<QString> visited; int inputs=0;
    std::function<void(const QString&,int)> visit=[&](const QString& sql,int depth) {
        assert(depth<24);
        auto matches=references.globalMatch(sql);
        while (matches.hasNext()) {
            const auto reference=matches.next();
            const auto owner=reference.captured(1).isEmpty() ? reference.captured(2) : reference.captured(1);
            const auto field=reference.captured(3).isEmpty() ? reference.captured(4) : reference.captured(3);
            if (owner.compare(name,Qt::CaseInsensitive)!=0) continue;
            const auto prefix=sql.left(reference.capturedStart());
            const bool like=likeOperand.match(prefix).hasMatch(); const auto equals=equalsOperand.match(prefix);
            if (!like && !equals.hasMatch()) continue;
            for (const auto& control:layout.controls) if (control.name.compare(field,Qt::CaseInsensitive)==0 && control.controlSource.isEmpty() && (control.type=="TextBox" || control.type=="ComboBox")) {
                auto value=linaccess::VbaValue::string("*");
                if (!like) {
                    const auto source=equals.captured(1).isEmpty() ? equals.captured(2) : equals.captured(1);
                    const auto column=equals.captured(3).isEmpty() ? equals.captured(4) : equals.captured(3);
                    QSqlQuery actual(db);
                    const auto identifier=db.driver()->escapeIdentifier(column,QSqlDriver::FieldName);
                    assert(actual.exec("SELECT "+identifier+" FROM "+db.driver()->escapeIdentifier(source,QSqlDriver::TableName)+" WHERE "+identifier+" IS NOT NULL LIMIT 1") && actual.next());
                    value=linaccess::qtFieldValue(actual.value(0)); actual.finish();
                }
                makePreviewFormObject(form)->assignItem(control.name.toStdString(),value); ++inputs; break;
            }
        }
        for (const auto& view:queryNames) {
            if (visited.contains(view.toCaseFolded())) continue;
            if (!sql.contains("["+view+"]",Qt::CaseInsensitive) && !sql.contains(QRegularExpression("\\b"+QRegularExpression::escape(view)+"\\b",QRegularExpression::CaseInsensitiveOption))) continue;
            visited.insert(view.toCaseFolded());
            QSqlQuery artifact(db); artifact.prepare("SELECT 1 FROM _la_access_artifacts WHERE kind='query' AND name=? COLLATE NOCASE LIMIT 1"); artifact.addBindValue(view);
            if (artifact.exec() && artifact.next()) visit(linaccess::accessQuerySource(db,view),depth+1);
        }
    };
    visit(source,0); return inputs;
}
QString adapterCategory(const linaccess::VbaRuntimeError& error) {
    const auto reason=QString::fromUtf8(error.what()).toCaseFolded();
    if (reason.contains("concatenation")) return "unsupported_concat";
    if (reason.contains("distinctrow")) return "unsupported_distinctrow";
    if (reason.contains("like character")) return "unsupported_like_class";
    return "adapter_error_"+QString::number(error.number);
}
QString failureCategory(const QString& error,const QJsonArray& definitions,const QDir& directory) {
    const auto text=error.toCaseFolded();
    if (const auto number=linaccess::jetSqlFunctionErrorNumber(text.toUtf8().toStdString()))
        return "adapter_error_"+QString::number(*number);
    if (text.contains("no such column")) return "unresolved_column";
    if (text.contains("no such table")) {
        auto name=error.mid(error.toCaseFolded().indexOf("no such table:")+14).trimmed();
        if (name.startsWith("temp.") || name.startsWith("main.")) name=name.mid(5);
        for (const auto& value : definitions) {
            const auto object=value.toObject();
            if (object["kind"]=="query" && object["name"].toString().compare(name,Qt::CaseInsensitive)==0) {
                QFile source(directory.filePath(object["file"].toString())); assert(source.open(QIODevice::ReadOnly));
                try {
                    const auto plan=linaccess::compileAccessQuery(linaccess::decodeVbaSource(source.readAll()));
                    if (!plan.parameters.empty()) return "parameterized_query_dependency";
                    if (plan.hiddenRank) return "ranked_top_query_dependency";
                } catch (const linaccess::VbaRuntimeError& dependency) { return "query_dependency_"+adapterCategory(dependency); }
                return "unsupported_saved_query_dependency";
            }
        }
        return "absent_dependency";
    }
    if (text.contains("no such function")) return "unsupported_function";
    if (text.contains("ambiguous")) return "ambiguous_name";
    if (text.contains("aggregate")) return "aggregate_usage";
    if (text.contains("interrupted")) return "execution_budget";
    if (text.contains("unrecognized token")) {
        const auto match=QRegularExpression("unrecognized token: \"([^\"]*)\"").match(error);
        const auto token=match.captured(1);
        if (token.size()==1 && !token[0].isLetterOrNumber())
            return "unrecognized_token_u"+QString::number(token[0].unicode(),16).rightJustified(4,'0');
        return "unrecognized_token_length_"+QString::number(token.size());
    }
    if (text.contains("syntax")) return "unsupported_grammar";
    return "other_sql_failure";
}

int verifyOriginalFilter(const QDir& directory,const QJsonArray& objects,QSqlDatabase db) {
    // This regression measures original layout/data binding. CodeBehind is
    // deliberately absent; native VBA property dispatch is tested separately.
    for (const auto& value : objects) {
        const auto object=value.toObject(); if (object["kind"]!="form") continue;
        QFile file(directory.filePath(object["file"].toString())); assert(file.open(QIODevice::ReadOnly));
        const auto bytes=file.readAll();
        assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==object["sha256"].toString().toLatin1().toLower());
        const auto layout=linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(bytes));
        if (layout.filterOnLoad || !db.tables().contains(layout.recordSource,Qt::CaseInsensitive)) continue;
        QSqlQuery source(db); assert(source.exec("SELECT * FROM "+db.driver()->escapeIdentifier(layout.recordSource,QSqlDriver::TableName)));
        const auto record=source.record(); if (record.isEmpty()) continue;
        const auto fieldTypes=linaccess::sqliteColumnTypes(db,layout.recordSource);
        QVector<QVariantList> rows;
        while (source.next()) {
            QVariantList row;
            for (int i=0;i<record.count();++i) row.append(source.value(i));
            rows.append(row);
        }
        source.finish();
        if (rows.size()<2 || rows.size()>10000 || rows.front().front().isNull()) continue;
        const auto type=rows.front().front().metaType().id();
        if (type!=QMetaType::Int && type!=QMetaType::LongLong) continue;
        const auto input=rows.front().front().toLongLong();
        int expected=0;
        for (const auto& row : rows) if (row.front().toLongLong()==input) ++expected;
        if (expected==rows.size()) continue;
        AccessFormPreview form(object["name"].toString(),bytes,{},db);
        assert(form.hasDataSource());
        auto* selector=form.findChild<QComboBox*>("access-record-selector"); assert(selector && selector->count()==rows.size()+1);
        auto field=record.fieldName(0); field.replace(']',"]]");
        auto native=makePreviewFormObject(form);
        native->assign("Filter",linaccess::VbaValue::string(("["+field+"]="+QString::number(input)).toStdString()));
        native->assign("FilterOn",linaccess::VbaValue::logical(true));
        assert(selector->count()==expected+1 && selector->currentIndex()>0);
        int checked=0;
        for (const auto& control : layout.controls) {
            auto name=control.controlSource.trimmed();
            if (name.startsWith('[') && name.endsWith(']')) name=name.mid(1,name.size()-2);
            const int column=record.indexOf(name);
            if (column<0 || control.type!="TextBox") continue;
            auto* widget=form.findChild<QLineEdit*>("access-control-"+control.name); if (!widget) continue;
            assert(widget->property("la_null").toBool()==rows.front()[column].isNull());
            verifyOriginalBoundText(form,control,widget,rows.front()[column],fieldTypes.value(record.fieldName(column).toCaseFolded())); ++checked;
        }
        QString focusControl;
        for (const auto& control:layout.controls) {
            auto name=control.controlSource.trimmed(); if (name.startsWith('[') && name.endsWith(']')) name=name.mid(1,name.size()-2);
            if (control.type=="TextBox" && control.visible && record.indexOf(name)>=0) { focusControl=control.name; break; }
        }
        if (!checked || focusControl.isEmpty()) { assert(form.close()); continue; }
        native->assign("FilterOn",linaccess::VbaValue::logical(false));
        assert(selector->count()==rows.size()+1 && !makePreviewFormObject(form)->member("FilterOn",{}).truthy());
        assert(form.close());
        // The same original layout and records are opened through real VBA
        // with WhereCondition; CodeBehind stays outside this binding test.
        const auto formName=object["name"].toString();
        QSqlQuery latest(db);
        latest.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('vba',?,?)");
        latest.addBindValue("Form_"+formName); latest.addBindValue(QByteArray{}); assert(latest.exec()); latest.finish();
        const QByteArray callerCode=R"VBA(Sub OpenOriginal(target As String,criteria As String,controlName As String)
DoCmd.OpenForm target,acNormal,,criteria
If Forms(target).Filter<>criteria Then Err.Raise 5
DoCmd.GoToControl controlName
Me.Tag=Screen.ActiveControl.Name
End Sub
Sub LastOriginal(target As String)
Forms(target).FilterOn=False
DoCmd.GoToRecord , , acLast
DoCmd.Requery
End Sub
)VBA";
        AccessFormPreview caller("original binding caller","Begin Form\nEnd\n",callerCode,db);
        std::vector<linaccess::VbaValue> arguments{linaccess::VbaValue::string(formName.toStdString()),linaccess::VbaValue::string(("["+field+"]="+QString::number(input)).toStdString()),linaccess::VbaValue::string(focusControl.toStdString())};
        assert(caller.executeProcedure("OpenOriginal",arguments).status==linaccess::VbaExecutionStatus::Completed);
        AccessFormPreview* opened=nullptr;
        for (auto* widget:QApplication::topLevelWidgets()) if (auto* candidate=dynamic_cast<AccessFormPreview*>(widget);candidate && candidate!=&caller && candidate->isVisible() && makePreviewFormObject(*candidate)->member("Name",{}).asText()==formName.toStdString()) { assert(!opened); opened=candidate; }
        assert(opened);
        auto* records=opened->findChild<QComboBox*>("access-record-selector"); assert(records && records->count()==expected+1);
        int cells=0;
        for (const auto& control:layout.controls) {
            auto name=control.controlSource.trimmed();
            if (name.startsWith('[') && name.endsWith(']')) name=name.mid(1,name.size()-2);
            const auto column=record.indexOf(name); if (column<0 || control.type!="TextBox") continue;
            auto* widget=opened->findChild<QLineEdit*>("access-control-"+control.name); if (!widget) continue;
            assert(widget->property("la_null").toBool()==rows.front()[column].isNull());
            verifyOriginalBoundText(*opened,control,widget,rows.front()[column],fieldTypes.value(record.fieldName(column).toCaseFolded())); ++cells;
        }
        assert(cells==checked);
        assert(makePreviewFormObject(caller)->member("Tag",{}).asText()==focusControl.toStdString());
        std::vector<linaccess::VbaValue> last{linaccess::VbaValue::string(formName.toStdString())};
        assert(caller.executeProcedure("LastOriginal",last).status==linaccess::VbaExecutionStatus::Completed);
        assert(records->count()==rows.size()+1 && records->currentIndex()==rows.size());
        int lastCells=0;
        for (const auto& control:layout.controls) {
            auto name=control.controlSource.trimmed(); if (name.startsWith('[') && name.endsWith(']')) name=name.mid(1,name.size()-2);
            const auto column=record.indexOf(name); if (column<0 || control.type!="TextBox") continue;
            auto* widget=opened->findChild<QLineEdit*>("access-control-"+control.name); if (!widget) continue;
            assert(widget->property("la_null").toBool()==rows.back()[column].isNull());
            verifyOriginalBoundText(*opened,control,widget,rows.back()[column],fieldTypes.value(record.fieldName(column).toCaseFolded())); ++lastCells;
        }
        assert(lastCells==checked);
        std::cout<<"Original active-document GoToControl/Last/Requery: independent bound-cell checks="<<lastCells<<'\n';
        assert(opened->close());
        assert(caller.close()); return checked;
    }
    return 0;
}
int verifyOriginalTags(AccessFormPreview& preview,const QString& code,QSqlDatabase db) {
    const auto options=QRegularExpression::CaseInsensitiveOption|QRegularExpression::DotMatchesEverythingOption;
    const auto body=QRegularExpression("Sub\\s+Form_Load\\s*\\(\\s*\\)(.*?)End Sub",options).match(code).captured(1);
    const auto loop=QRegularExpression(R"tag(Me\s*\(\s*"((?:[^"]|"")*)"\s*&\s*(\w+)\s*\)\s*\.Tag\s*=\s*(\w+)\s*!\s*(\w+))tag",QRegularExpression::CaseInsensitiveOption).match(body);
    assert(loop.hasMatch());
    const auto key=QRegularExpression("\\b"+QRegularExpression::escape(loop.captured(2))+"\\s*=\\s*"+QRegularExpression::escape(loop.captured(3))+"!\\s*(\\w+)",QRegularExpression::CaseInsensitiveOption).match(body);
    const auto source=QRegularExpression("Set\\s+"+QRegularExpression::escape(loop.captured(3))+R"sql(\s*=\s*CurrentDb\.OpenRecordset\s*\(\s*"((?:[^"]|"")*)")sql",QRegularExpression::CaseInsensitiveOption).match(body);
    assert(key.hasMatch() && source.hasMatch());
    auto name=source.captured(1); name.replace("\"\"","\"");
    auto prefix=loop.captured(1); prefix.replace("\"\"","\"");
    linaccess::AccessQueryPlan plan;
    QMap<QString,QString> types;
    if (db.tables().contains(name,Qt::CaseInsensitive)) {
        plan.sql="SELECT * FROM "+db.driver()->escapeIdentifier(name,QSqlDriver::TableName);
        types=linaccess::sqliteColumnTypes(db,name);
    } else plan=linaccess::compileAccessQuery(name.startsWith("SELECT",Qt::CaseInsensitive) ? name : linaccess::accessQuerySource(db,name));
    const auto bindings=linaccess::bindAccessQueryParameters(plan,{});
    linaccess::SqliteExecutionBudget budget(db);
    QSqlQuery reference(db); assert(reference.prepare(plan.sql));
    for (auto it=bindings.cbegin();it!=bindings.cend();++it) reference.bindValue(it.key(),it.value());
    assert(reference.exec());
    const auto idColumn=reference.record().indexOf(key.captured(1));
    const auto tagColumn=reference.record().indexOf(loop.captured(4));
    assert(idColumn>=0 && tagColumn>=0);
    auto controls=makePreviewFormObject(preview)->member("Controls",{}).object;
    int count=0;
    while (reference.next()) {
        if (plan.hiddenRank && reference.value(reference.record().count()-1).toLongLong()>plan.topLimit) break;
        const auto id=linaccess::qtFieldValue(reference.value(idColumn),types.value(key.captured(1).toCaseFolded())).asText();
        const auto expected=linaccess::qtFieldValue(reference.value(tagColumn),types.value(loop.captured(4).toCaseFolded())).asText();
        auto control=controls->member("Item",{linaccess::VbaValue::string(prefix.toUtf8().toStdString()+id)}).object;
        assert(control->member("Tag",{}).asText()==expected); ++count;
    }
    assert(!reference.lastError().isValid() && count>0);
    return count;
}

// Keep the original Bridge-only workflow independent of the separately
// recovered MDB sources. Only inspect the macro grid and event bindings.
// Neither the form event nor any recovered action is dispatched here.
void verifyRecoveredMacroBindings(const QString& mdb,QSqlDatabase original,const QString& targetForm) {
    const auto sources=linaccess::jetMacroSources(mdb);
    assert(sources.size()==4 && !targetForm.isEmpty());
    const QString connection="report-corpus-macro-sources";
    assert(!QSqlDatabase::contains(connection));
    {
        auto catalog=QSqlDatabase::addDatabase("QSQLITE",connection);
        catalog.setDatabaseName(":memory:");
        assert(catalog.open());
        QSqlQuery insert(catalog);
        assert(insert.exec("CREATE TABLE _la_access_artifacts(kind TEXT,name TEXT,status TEXT,format TEXT,source_bytes BLOB)"));
        assert(insert.prepare("INSERT INTO _la_access_artifacts VALUES('macro',?,'source_only','access-saveastext',?)"));
        for(auto it=sources.cbegin();it!=sources.cend();++it) {
            insert.bindValue(0,it.key());
            insert.bindValue(1,it.value());
            assert(insert.exec());
        }
        assert(insert.exec("PRAGMA query_only=ON"));
        QStringList moveNames;
        QString function,runName;
        int keyGrids=0;
        for(auto it=sources.cbegin();it!=sources.cend();++it) {
            assert(linaccess::nativeMacroCatalogName(catalog,it.key()).isEmpty());
            QByteArray revision;
            const auto actions=linaccess::loadNativeMacro(catalog,it.key(),&revision);
            assert(revision==it.value());
            for(const auto& step:actions) assert(!step.condition);
            if(actions.size()==5) {
                assert(actions[0].name=="GoToControl" && actions[1].name=="SendKeys");
                assert(actions[1].arguments.size()==2 && actions[1].arguments[0].asText()=="{1}");
                assert(actions[1].arguments[1].kind==linaccess::VbaValue::Kind::Boolean && !actions[1].arguments[1].boolean);
                assert(actions[2].name=="GoToControl" && actions[3].name=="SetValue" && actions[4].name=="StopMacro");
                assert(actions[3].arguments[0].asText().ends_with("!"+actions[2].arguments[0].asText()));
                assert(actions[3].arguments[1].asText().ends_with("!"+actions[0].arguments[0].asText()));
                ++keyGrids;
                continue;
            }
            assert(actions.size()==1);
            const auto& action=actions.front();
            if(action.name=="MoveSize") {
                const auto dimensions=linaccess::nativeMacroMoveSizeArguments(action.arguments);
                for(const auto& twips:dimensions) assert(twips && *twips>0);
                moveNames.append(it.key());
            } else {
                assert(action.name=="RunCode" && action.arguments.size()==1 && function.isEmpty());
                function=linaccess::nativeMacroFunctionName(QString::fromStdString(action.arguments.front().asText()));
                runName=it.key();
            }
        }
        assert(moveNames.size()==2 && !function.isEmpty() && keyGrids==1);
        QSqlQuery artifacts(original);
        assert(artifacts.exec("SELECT kind,name,source_bytes FROM _la_access_artifacts WHERE kind IN ('form','vba')"));
        int targetMatches=0,callbacks=0,afterUpdates=0;
        while(artifacts.next()) {
            const auto source=linaccess::decodeVbaSource(artifacts.value(2).toByteArray());
            if(artifacts.value(0).toString()=="vba") {
                const auto analysis=linaccess::analyzeVba(source.toStdString());
                for(const auto& procedure:analysis.procedures)
                    if(QString::fromStdString(procedure.kind).compare("Function",Qt::CaseInsensitive)==0 &&
                       QString::fromStdString(procedure.name).compare(function,Qt::CaseInsensitive)==0) ++callbacks;
                continue;
            }
            const bool target=artifacts.value(1).toString().compare(targetForm,Qt::CaseInsensitive)==0;
            if(!target && !source.contains(runName,Qt::CaseInsensitive)) continue;
            const auto layout=linaccess::parseAccessFormLayout(source);
            if(target) {
                const auto binding=layout.events.value("oncurrent");
                assert(moveNames.contains(binding,Qt::CaseInsensitive));
                const auto actions=linaccess::loadNativeMacro(catalog,binding);
                assert(actions.size()==1 && actions.front().name=="MoveSize");
                ++targetMatches;
            }
            for(const auto& control:layout.controls)
                if(control.afterUpdate.compare(runName,Qt::CaseInsensitive)==0) ++afterUpdates;
        }
        assert(!artifacts.lastError().isValid() && targetMatches==1 && callbacks==1 && afterUpdates>0);
        std::cout<<"Recovered Jet4 macro grid: two MoveSize, one RunCode, one five-action SendKeys grid. "
                    "Original OpenForm target OnCurrent resolved, RunCode control bindings="<<afterUpdates
                 <<". This independent grid check executes no actions.\n";
    }
    QSqlDatabase::removeDatabase(connection);
}
}
void testOriginalCalendar(const QDir&,const QJsonArray&,QSqlDatabase);

void testOriginalKeyboardEvents(const QDir&,const QJsonArray&,QSqlDatabase);
void testOriginalTimer(const QDir&,const QJsonArray&,QSqlDatabase);
void testOriginalTabOrder(const QDir&,const QJsonArray&,QSqlDatabase);
void testOriginalPasswordMask(const QDir&,const QJsonArray&);
void testOriginalControlFonts(const QDir&,const QJsonArray&);
void testOriginalAllowEdits(const QDir&,const QJsonArray&,QSqlDatabase);
void testOriginalControlDefaults(const QDir&,const QJsonArray&);
void testOriginalTextAlignment(const QDir&,const QJsonArray&);
void testOriginalForeColor(const QDir&,const QJsonArray&);
void testOriginalBackgrounds(const QDir&,const QJsonArray&);
void testOriginalOpenReport(const QDir&,const QJsonArray&,QSqlDatabase);

// This is an explicit Linux test page profile, not recovered Access printer
// settings. Keep the output only in the temporary directory and never print
// original record text or an arbitrary error message in CI.
void observeRecoveredReceiptPdf(AccessFormPreview& report,const QString& pdf,const char* label) {
    auto* setup=report.findChild<QAction*>("access-report-page-setup");assert(setup);
    bool configured=false;
    QTimer::singleShot(0,[&]{
        auto* dialog=QApplication::activeModalWidget();assert(dialog&&dialog->objectName()=="access-report-page-setup-dialog");
        auto* paper=dialog->findChild<QComboBox*>("report-page-paper");assert(paper);
        const auto a4=paper->findData(QPageSize::A4);assert(a4>=0);paper->setCurrentIndex(a4);
        dialog->findChild<QComboBox*>("report-page-orientation")->setCurrentIndex(0);
        for(const auto* edge:{"left","top","right","bottom"}) {
            auto* field=dialog->findChild<QDoubleSpinBox*>(QString("report-page-")+edge);assert(field);field->setValue(10);
            assert(field->value()==10);
        }
        configured=true;
        dialog->findChild<QDialogButtonBox*>("report-page-buttons")->button(QDialogButtonBox::Ok)->click();
    });
    setup->trigger();assert(configured);
    const auto rendered=report.exportReportPdf(pdf);
    if(rendered) {
        assert(QFileInfo(pdf).size()>0);
        QProcess info;info.start("pdfinfo",{pdf});assert(info.waitForFinished(15000)&&info.exitStatus()==QProcess::NormalExit&&info.exitCode()==0);
        const auto details=QString::fromUtf8(info.readAllStandardOutput());
        const auto pages=QRegularExpression("(?m)^Pages:\\s*([0-9]+)").match(details);
        const auto bounds=QRegularExpression("(?m)^Page size:\\s*([0-9.]+) x ([0-9.]+) pts").match(details);
        assert(pages.hasMatch()&&bounds.hasMatch()&&pages.captured(1).toInt()>0);
        assert(qAbs(bounds.captured(1).toDouble()-595)<2&&qAbs(bounds.captured(2).toDouble()-842)<2);
        std::cerr<<"Recovered receipt "<<label<<" output=pdf pages="<<pages.captured(1).toInt()<<" bounds=A4 profile=A4-portrait-10mm\n";
    } else {
        const auto error=report.property("la_report_output_error").toString();
        assert(!QFileInfo::exists(pdf)&&!error.isEmpty());
        // Diagnostic coverage only: the genuine group recovery must work,
        // but the next independent output guard may still refuse the report.
        const auto classify=[&]{
            for(const auto* item:{"ReportGroupPlan","ReportControlType","ReportLookupSource","ReportLookupValue","ReportLookupLayout","ReportEmbeddedRaster","ReportControlSource","ReportControlSection","ReportControlBounds","ReportControlWidget","ReportPageBounds","ReportPageBreak","ReportUnsupported","GroupInterval","GroupOn","SortOrder","BreakLevel","KeepTogether","GroupHeader","GroupFooter","ForceNewPage","CanGrow","CanShrink","HideDuplicates","Format","Retreat","Print","VBA","Abschnitt","Gruppe","Seite","Ausdruck","Steuerelement","Feld","Summen","Summe","Aggregat","Layout"})
                if(error.contains(item,Qt::CaseInsensitive))return item;
            return "other";
        };
        const auto category=classify();
        const auto boundsCode=report.property("la_report_bounds_code").toString();
        if(QRegularExpression("^(source|widget)-(Label|TextBox|Rectangle|Line|Image)(--?[0-9]+){6}$").match(boundsCode).hasMatch())std::cerr<<"Recovered receipt "<<label<<" bounds="<<boundsCode.toStdString()<<"\n";
        std::cerr<<"Recovered receipt "<<label<<" output=refused guard="<<category<<" profile=A4-portrait-10mm\n";
        // Still reject regression to the originally missing group metadata.
        assert(!error.contains("GroupInterval"));
    }
}
void testOriginalReceiptSearch(const QDir& directory,const QJsonArray& objects,QSqlDatabase db,bool recovered=false) {
    const auto readArtifact=[&](const QString& kind,const QString& name){
        QByteArray bytes;for(const auto& item:objects){
            const auto artifact=item.toObject();
            if(artifact["kind"].toString()!=kind||artifact["name"].toString()!=name)continue;
            assert(bytes.isEmpty());QFile source(directory.filePath(artifact["file"].toString()));
            assert(source.open(QIODevice::ReadOnly));bytes=source.readAll();
            assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1().toLower());
        }
        assert(!bytes.isEmpty());return bytes;
    };
    std::vector<linaccess::VbaValue> noArguments;
    // The original receipt-search form lists actual invoice detail
    // records, exceeding the earlier arbitrary 10,000-row list limit.
    // Compare its unmodified DataSearch SQL and native widget against
    // an independent physical grouped join count, without printing row contents.
    const auto searchLayout=readArtifact("form","frm_mehrereKriterienReDruck");
    const auto searchCode=readArtifact("vba","Form_frm_mehrereKriterienReDruck");
    const QString physicalJoin=" FROM tblRechnungskopf h LEFT JOIN tblBuchungstyp b ON b.BuTyp_ID=h.BuTyp LEFT JOIN tblAdressen a ON a.AdressenID_P=h.Adressen_ID INNER JOIN tblRechnungenDetails d ON d.ReNr=h.ReNr INNER JOIN tblArtikel i ON i.ArtikelNr=d.ArtikelNr";
    // The original saved query GROUP BY collapses equal detail tuples.
    // The customer's displayed name is determined by its unique address ID;
    // check that dependency rather than relying on the translated IIf.
    QSqlQuery addressProof(db);
    assert(addressProof.exec("SELECT count(*) FROM (SELECT AdressenID_P FROM tblAdressen GROUP BY AdressenID_P HAVING count(*)>1)")&&addressProof.next()&&addressProof.value(0).toInt()==0);addressProof.finish();
    const QString groups=" GROUP BY h.Datum,h.Adressen_ID,h.ReNr,h.BuTyp,b.Art,h.Summe,h.gegeben,h.[zurück],d.ArtikelNr,d.Bezeichnung,d.Preis,d.Menge,i.STGNr";
    const auto invoiceCount=[&](const QString& filter=QString{},const QString& value=QString{}){
        QSqlQuery check(db);assert(check.prepare("SELECT count(*) FROM (SELECT 1"+physicalJoin+filter+groups+")"));
        if(!filter.isEmpty())check.addBindValue(value);assert(check.exec()&&check.next());return check.value(0).toLongLong();
    };
    const auto initialRows=invoiceCount();assert(initialRows>10000&&initialRows<=65534);
    int searchDialogs=0,printDiagnostics=0,groupDiagnostics=0,printerDialogs=0;
    bool printingExpected=false;
    QTimer dismissSearch;dismissSearch.setInterval(1);
    QObject::connect(&dismissSearch,&QTimer::timeout,[&]{
        if(auto* printer=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget())) {
            ++printerDialogs;printer->reject();
        } else if(auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget())) {
            if(printingExpected) {++printDiagnostics;if(box->text().contains("GroupInterval"))++groupDiagnostics;}
            else {++searchDialogs;const auto code=QRegularExpression("^[ ]*([0-9]{1,6})\\b").match(box->text());std::cerr<<"Receipt search dialog numeric code="<<(code.hasMatch()?code.captured(1).toInt():0)<<", query budget="<<box->text().contains("Query execution budget exceeded")<<", list limit="<<box->text().contains("ListBox row/cell limit")<<"\n";}
            box->accept();
        }
    });
    dismissSearch.start();
    const auto observationsBeforeSearch=linaccess::executionObservations(db);
    QMainWindow project;auto* toolbar=project.addToolBar("Project");toolbar->addAction("Test command");
    AccessFormPreview search("frm_mehrereKriterienReDruck",searchLayout,searchCode,db,&project);
    search.show();QApplication::setActiveWindow(&search);QApplication::processEvents();
    auto searchRoot=makePreviewFormObject(search);
    auto searchList=searchRoot->objectMember("lst_search",{}).object;
    auto* list=dynamic_cast<AccessListBox*>(search.findChild<QTreeView*>("access-control-lst_search"));
    const auto openedSearch=search.eventResult("OnOpen");
    std::cerr<<"Original receipt search: source rows="<<initialRows<<", displayed="<<(list?list->rowCount():-1)<<", dialogs="<<searchDialogs<<", open status="<<(openedSearch?static_cast<int>(openedSearch->status):-1)<<", open error="<<(openedSearch?openedSearch->errorNumber:0)<<", open line="<<(openedSearch?openedSearch->line:0)<<", list error="<<(list?list->property("la_rows_error").toInt():0)<<"\n";
    assert(openedSearch&&openedSearch->status==linaccess::VbaExecutionStatus::Completed&&searchDialogs==0&&list&&list->rowCount()==initialRows);
    assert(searchList->member("ColumnCount",{}).asNumber()==4&&searchList->member("ListCount",{}).asNumber()==initialRows+1);
    assert(searchList->member("ColumnWidths",{}).asText()=="3cm; 6cm; 6cm; 10cm"&&list->model()->columnCount()==4);
    const auto listPlan=linaccess::compileAccessQuery(QString::fromStdString(searchList->member("RowSource",{}).asText()).trimmed());
    const auto listDigest=QString::fromLatin1(QCryptographicHash::hash((listPlan.source.isEmpty()?listPlan.sql:listPlan.source).toUtf8(),QCryptographicHash::Sha256).toHex());
    const auto observedListQueries=[&](const QJsonArray& observations){
        int count=0;for(const auto& item:observations){const auto row=item.toObject();if(row["kind"]=="query"&&row["source_sha256"].toString()==listDigest&&row["status"]=="completed")++count;}return count;
    };
    const int executions=observedListQueries(linaccess::executionObservations(db))-observedListQueries(observationsBeforeSearch);
    std::cerr<<"Original receipt search: observed initial query executions="<<executions<<"\n";
    assert(executions==1); // RowSource only; count and width are presentation.
    auto* bon=search.findChild<QPushButton*>("access-control-SF_ReNrSearchPrintout");
    auto* a4=search.findChild<QPushButton*>("access-control-SF_ReNrSearchPrintout2");
    assert(bon&&a4&&!bon->isHidden()&&a4->isHidden());
    auto option=searchRoot->objectMember("Rahmen31",{}).object;
    option->assign("Value",linaccess::VbaValue::integer(2));
    const auto printChoice=search.executeProcedure("Form_Current",noArguments);
    assert(printChoice.status==linaccess::VbaExecutionStatus::Completed&&bon->isHidden()&&!a4->isHidden());
    QString invoice;
    for(int row=0;row<list->rowCount();++row){
        const auto candidate=list->rowValues(row).value(0).toString();
        if(QRegularExpression("^[0-9]+$").match(candidate).hasMatch()){invoice=candidate;break;}
    }
    assert(!invoice.isEmpty());
    const auto filteredRows=invoiceCount(" WHERE CAST(h.ReNr AS TEXT) LIKE ?","%"+invoice+"%");
    assert(filteredRows>0&&filteredRows<initialRows);
    // The current original layout has no btn_Search control. Use its
    // real bound Feld3 AfterUpdate event rather than inventing a button.
    auto* filterEdit=search.findChild<QLineEdit*>("access-control-Feld3");
    auto* nextEdit=search.findChild<QLineEdit*>("access-control-Feld4");assert(filterEdit&&nextEdit);
    filterEdit->setFocus();QApplication::processEvents();filterEdit->selectAll();QTest::keyClicks(filterEdit,invoice);
    nextEdit->setFocus();QApplication::processEvents();
    const auto searchUpdate=search.eventResult("control:Feld3:AfterUpdate");
    assert(searchUpdate&&searchUpdate->status==linaccess::VbaExecutionStatus::Completed);
    std::cerr<<"Original receipt search filter: expected="<<filteredRows<<", displayed="<<list->rowCount()<<", dialogs="<<searchDialogs<<"\n";
    assert(searchDialogs==0&&list->rowCount()==filteredRows&&searchList->member("ListCount",{}).asNumber()==filteredRows+1);
    for(int row=0;row<list->rowCount();++row)assert(list->rowValues(row).value(0).toString().contains(invoice));
    // A real selection is the value the original print and drill-down
    // handlers would read. A new search with no matching row must clear it.
    list->scrollTo(list->model()->index(0,0));list->setFocus();QApplication::processEvents();
    QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,list->visualRect(list->model()->index(0,0)).center());QApplication::processEvents();
    const auto selectedInvoice=list->rowValues(0).value(0).toString();
    assert(searchList->member("Value",{}).asText()==selectedInvoice.toStdString());
    // The genuine receipt query reads the hidden calculated ReNr control:
    // =lst_search.column(0). Exercise the source query on the real selection,
    // not merely the empty/synthetic form-reference lookup.
    auto calculatedNumber=searchRoot->objectMember("ReNr",{}).object;
    assert(calculatedNumber->member("Value",{}).asText()==selectedInvoice.toStdString());
    const auto receiptPlan=linaccess::compileAccessQuery(linaccess::decodeVbaSource(readArtifact("query","qryReNrSearchPrint")));
    const QString receiptJoin=" FROM tblRechnungskopf h LEFT JOIN tblRechnungenDetails d ON d.ReNr=h.ReNr LEFT JOIN tblAdressen a ON a.AdressenID_P=h.Adressen_ID LEFT JOIN tblPersonal p ON p.PersonalNr=h.PersonalNr LEFT JOIN tblBuchungstyp b ON b.BuTyp_ID=h.BuTyp LEFT JOIN tblArtikel i ON i.ArtikelNr=d.ArtikelNr";
    QSqlQuery receiptCount(db);assert(receiptCount.prepare("SELECT count(*)"+receiptJoin+" WHERE h.ReNr=?"));receiptCount.addBindValue(selectedInvoice);
    assert(receiptCount.exec()&&receiptCount.next());const auto expectedReceiptRows=receiptCount.value(0).toLongLong();receiptCount.finish();assert(expectedReceiptRows>0);
    const auto receipt=linaccess::executeAccessQueryPlan(db,receiptPlan,{});
    const int receiptKey=receipt.columns.indexOf("ReNr");
    assert(receiptKey>=0&&receipt.rows.size()==expectedReceiptRows);
    for(const auto& row:receipt.rows)assert(row.value(receiptKey).toString()==selectedInvoice);
    if(recovered){
        // The real selected receipt, not a synthetic form context or an
        // empty query, must survive visual SQL reconstruction unchanged.
        const auto visual=linaccess::nativeQueryDesignFromSql(db,linaccess::decodeVbaSource(readArtifact("query","qryReNrSearchPrint")));
        assert(visual);
        const auto reconstructed=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(visual->sql),{});
        assert(receipt.columns==reconstructed.columns&&receipt.columnTypes==reconstructed.columnTypes&&reconstructed.rows.size()==expectedReceiptRows);
        const auto typedDigest=[](const auto& rows){
            QList<QByteArray> values;for(const auto& row:rows){QByteArray bytes;QDataStream stream(&bytes,QIODevice::WriteOnly);stream<<row;assert(stream.status()==QDataStream::Ok);values.append(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256));}std::sort(values.begin(),values.end());return values;
        };
        assert(typedDigest(receipt.rows)==typedDigest(reconstructed.rows));
        std::cout<<"Original selected receipt recovered: "<<expectedReceiptRows<<" exact typed rows matched\n";
        const auto amount=receipt.columns.indexOf("ArtSumme");assert(amount>=0&&receipt.columnTypes.value(amount)=="CURRENCY_TICKS");
        qint64 actual=0;for(const auto& row:receipt.rows)actual+=row.value(amount).toLongLong();
        QSqlQuery total(db);assert(total.prepare("SELECT sum(d.Summe)"+receiptJoin+" WHERE h.ReNr=?"));
        total.addBindValue(selectedInvoice);assert(total.exec()&&total.next()&&total.value(0).toLongLong()==actual);total.finish();
    }
    std::cerr<<"Original selected receipt query: independently expected="<<expectedReceiptRows<<", actual="<<receipt.rows.size()<<"\n";
    // Bind the genuine selected-receipt report in preview, with its original
    // Open/Activate code. Render only to a disposable PDF destination, and
    // require explicit refusal while the original group data is incomplete.
    const auto reportLayout=readArtifact("report","DruckBonReSearch");
    const auto reportCode=readArtifact("vba","Report_DruckBonReSearch");
    const auto reportDefinition=linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(reportLayout));
    assert(std::any_of(reportDefinition.reportGroups.cbegin(),reportDefinition.reportGroups.cend(),[](const auto& group){return !group.groupInterval.has_value();}));
    if(recovered) {
        auto matched=reportDefinition;assert(linaccess::recoverReportGroupMetadata(matched,db,"DruckBonReSearch",reportLayout));
        int groups=0;for(const auto& group:matched.reportGroups)if(group.controlSource&&!group.controlSource->trimmed().isEmpty()){
            assert(group.groupOn==0&&group.groupInterval==1&&group.keepTogether==0);++groups;
        }assert(groups==3);
        assert(matched.reportGroupSections.size()==6);
        assert(matched.reportPageBreaks.size()==1&&matched.reportPageBreaks.front().top==3242&&matched.reportPageBreaks.front().topKnown);
        {const auto marker=matched.reportPageBreaks.front();assert(matched.sectionHeights.value(marker.section)==marker.top);const auto band=std::find_if(matched.reportGroupSections.cbegin(),matched.reportGroupSections.cend(),[&](const auto& b){return b.section==marker.section;});assert(band!=matched.reportGroupSections.cend()&&!band->header&&band->level==0); }
        for(const auto& band:matched.reportGroupSections)assert(band.levelProven);
        std::cerr<<"Recovered receipt BON verified-groups=3\n";
    }
    {
        AccessFormPreview report("DruckBonReSearch",reportLayout,reportCode,db);
        report.show();QApplication::setActiveWindow(&report);QApplication::processEvents();
        const auto openedReport=report.eventResult("OnOpen");
        assert(report.hasDataSource()&&openedReport&&openedReport->status==linaccess::VbaExecutionStatus::Completed);
        auto* reportRecords=report.findChild<QComboBox*>("access-record-selector");assert(reportRecords&&reportRecords->count()==expectedReceiptRows+1);
        auto reportRoot=makePreviewFormObject(report);int boundCells=0;bool boundKey=false,boundAmount=false;
        for(const auto& control:reportDefinition.controls){
            const auto field=control.controlSource.trimmed();
            if(field.isEmpty()||field.startsWith('='))continue;
            const auto at=receipt.columns.indexOf(field);auto* line=report.findChild<QLineEdit*>("access-control-"+control.name);
            if(at<0||!line)continue;
            assert(line->isReadOnly());verifyOriginalBoundText(report,control,line,receipt.rows.front().value(at),receipt.columnTypes.value(at));
            ++boundCells;
            if(field=="ReNr"){assert(reportRoot->item(control.name.toStdString()).asText()==selectedInvoice.toStdString());boundKey=true;}
            if(field=="ArtSumme"&&receipt.columnTypes.value(at)=="CURRENCY_TICKS"){
                const auto amount=reportRoot->item(control.name.toStdString());
                assert(amount.kind==linaccess::VbaValue::Kind::Currency&&amount.currencyUnits==receipt.rows.front().value(at).toLongLong());
                boundAmount=true;
            }
        }
        assert(boundKey&&boundAmount&&boundCells>8);
        const auto activated=report.eventResult("OnActivate");
        assert(activated&&activated->status==linaccess::VbaExecutionStatus::Completed);
        QTemporaryDir output;assert(output.isValid());const auto pdf=output.filePath("selected-receipt.pdf");
        if(recovered){observeRecoveredReceiptPdf(report,pdf,"BON");assert(!QFileInfo::exists(pdf)&&report.property("la_report_output_error").toString().contains("ReportLookupSource"));}
        else {
            assert(!report.exportReportPdf(pdf)&&!QFileInfo::exists(pdf)&&report.property("la_report_output_error").toString().contains("GroupInterval"));
            std::cerr<<"Original selected receipt report: bound cells="<<boundCells<<", output refused for missing group metadata\n";
        }
        assert(report.close());
    }
    QApplication::setActiveWindow(&search);QApplication::processEvents();
    // Exercise the real acNormal button, not a direct preview or fabricated
    // event. The original handler catches the output error. No printer
    // dialog may open when grouping metadata is incomplete.
    option->assign("Value",linaccess::VbaValue::integer(1));
    assert(search.executeProcedure("Form_Current",noArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(bon->isVisible()&&bon->isEnabled()&&a4->isHidden());
    const auto reportDigest=QString::fromLatin1(QCryptographicHash::hash(linaccess::decodeVbaSource(reportCode).toUtf8(),QCryptographicHash::Sha256).toHex());
    const auto observedReportOpens=[&]{
        int count=0;for(const auto& item:linaccess::executionObservations(db)){
            const auto row=item.toObject();
            if(row["kind"]=="vba"&&row["source_sha256"].toString()==reportDigest&&row["procedure"]=="Report_Open"&&row["status"]=="completed")++count;
        }return count;
    };
    const auto physicalCount=[&](const QString& name){
        QSqlQuery q(db);assert(q.exec("SELECT count(*) FROM "+name)&&q.next());return q.value(0).toLongLong();
    };
    const auto headers=physicalCount("tblRechnungskopf"),details=physicalCount("tblRechnungenDetails");
    const auto clickBon=[&]{
        const int before=observedReportOpens(),diagnostics=printDiagnostics,groups=groupDiagnostics;
        printingExpected=true;
        QTest::mouseClick(bon,Qt::LeftButton);QApplication::processEvents();
        printingExpected=false;
        QApplication::setActiveWindow(&search);QApplication::processEvents();
        const auto result=search.eventResult("control:SF_ReNrSearchPrintout:Click");
        std::cerr<<"Original BON button: status="<<(result?static_cast<int>(result->status):-1)<<", report opens="<<observedReportOpens()-before<<", diagnostics="<<printDiagnostics-diagnostics<<", group diagnostics="<<groupDiagnostics-groups<<", printer dialogs="<<printerDialogs<<"\n";
        assert(result&&result->status==linaccess::VbaExecutionStatus::Completed);
        assert(observedReportOpens()==before+1&&printDiagnostics==diagnostics+1&&groupDiagnostics==groups+1&&printerDialogs==0);
        assert(physicalCount("tblRechnungskopf")==headers&&physicalCount("tblRechnungenDetails")==details);
    };
    if(!recovered)clickBon();
    assert(calculatedNumber->member("Value",{}).asText()==selectedInvoice.toStdString());
    auto* textFilter=search.findChild<QLineEdit*>("access-control-Feld1");assert(textFilter);
    const QString unmatched="LinAccessReceiptNoMatch7A9";
    QSqlQuery noMatch(db);assert(noMatch.prepare("SELECT count(*)"+physicalJoin+" WHERE CAST(h.ReNr AS TEXT) LIKE ? AND d.Bezeichnung LIKE ?"));
    noMatch.addBindValue("%"+invoice+"%");noMatch.addBindValue("%"+unmatched+"%");
    assert(noMatch.exec()&&noMatch.next()&&noMatch.value(0).toInt()==0);noMatch.finish();
    textFilter->setFocus();QApplication::processEvents();textFilter->selectAll();QTest::keyClicks(textFilter,unmatched);nextEdit->setFocus();QApplication::processEvents();
    const auto textUpdate=search.eventResult("control:Feld1:AfterUpdate");
    std::cerr<<"Original receipt text filter: status="<<(textUpdate?static_cast<int>(textUpdate->status):-1)<<", error="<<(textUpdate?textUpdate->errorNumber:0)<<", dialogs="<<searchDialogs<<"\n";
    assert(textUpdate&&textUpdate->status==linaccess::VbaExecutionStatus::Completed);
    assert(searchDialogs==0&&list->rowCount()==0&&searchList->member("Value",{}).kind==linaccess::VbaValue::Kind::Null&&!list->currentIndex().isValid());
    assert(calculatedNumber->member("Value",{}).kind==linaccess::VbaValue::Kind::Null);
    assert(linaccess::executeAccessQueryPlan(db,receiptPlan,{}).rows.isEmpty());
    if(!recovered)clickBon();
    assert(calculatedNumber->member("Value",{}).kind==linaccess::VbaValue::Kind::Null);
    // Clearing that criterion via the native edit path restores the
    // previous number filter, without silently restoring the old selection.
    textFilter->setFocus();QApplication::processEvents();textFilter->selectAll();QTest::keyClick(textFilter,Qt::Key_Backspace);nextEdit->setFocus();QApplication::processEvents();
    assert(searchDialogs==0&&list->rowCount()==filteredRows&&searchList->member("Value",{}).kind==linaccess::VbaValue::Kind::Null);
    assert(calculatedNumber->member("Value",{}).kind==linaccess::VbaValue::Kind::Null&&linaccess::executeAccessQueryPlan(db,receiptPlan,{}).rows.isEmpty());
    std::cerr<<"Original receipt search: actual selection and calculated receipt query clear on no-match and remain clear after filter reset\n";

    // The A4 button uses a separate genuine saved query and report. It
    // requires an invoice whose address, operator and booking type satisfy
    // the original INNER JOINs. Choose from the actual physical intersection,
    // not from fabricated invoice data or a replacement SQL definition.
    const auto a4Plan=linaccess::compileAccessQuery(linaccess::decodeVbaSource(readArtifact("query","qryReAuswahl")));
    const QString a4Join=" FROM tblRechnungskopf h INNER JOIN tblAdressen a ON a.AdressenID_P=h.Adressen_ID INNER JOIN tblPersonal p ON p.PersonalNr=h.PersonalNr INNER JOIN tblBuchungstyp b ON b.BuTyp_ID=h.BuTyp INNER JOIN tblRechnungenDetails d ON d.ReNr=h.ReNr INNER JOIN tblArtikel i ON i.ArtikelNr=d.ArtikelNr";
    QSqlQuery personalProof(db);assert(personalProof.exec("SELECT count(*) FROM (SELECT PersonalNr FROM tblPersonal GROUP BY PersonalNr HAVING count(*)>1)")&&personalProof.next()&&personalProof.value(0).toInt()==0);personalProof.finish();
    const QString a4Groups=" GROUP BY h.ReNr,h.Adressen_ID,h.PersonalNr,h.BuTyp,b.Art,h.Datum,h.Summe,h.gegeben,h.[zurück],h.offen,d.ArtikelNr,d.Bezeichnung,d.Preis,d.Menge,d.Summe,i.STGNr";
    QSqlQuery candidate(db);assert(candidate.exec("SELECT h.ReNr"+a4Join+" WHERE h.ReNr IS NOT NULL ORDER BY CASE WHEN h.BuTyp<>4 THEN 0 ELSE 1 END,h.ReNr DESC LIMIT 1")&&candidate.next());
    const auto a4Invoice=candidate.value(0).toString();candidate.finish();assert(QRegularExpression("^[0-9]+$").match(a4Invoice).hasMatch());
    QSqlQuery a4Count(db);assert(a4Count.prepare("SELECT count(*) FROM (SELECT 1"+a4Join+" WHERE h.ReNr=?"+a4Groups+")"));
    a4Count.addBindValue(a4Invoice);assert(a4Count.exec()&&a4Count.next());const auto expectedA4Rows=a4Count.value(0).toLongLong();a4Count.finish();assert(expectedA4Rows>0);
    option->assign("Value",linaccess::VbaValue::integer(2));assert(search.executeProcedure("Form_Current",noArguments).status==linaccess::VbaExecutionStatus::Completed);
    assert(a4->isVisible()&&a4->isEnabled()&&bon->isHidden());
    filterEdit->setFocus();QApplication::processEvents();filterEdit->selectAll();QTest::keyClicks(filterEdit,a4Invoice);
    nextEdit->setFocus();QApplication::processEvents();
    assert(search.eventResult("control:Feld3:AfterUpdate")->status==linaccess::VbaExecutionStatus::Completed&&searchDialogs==0);
    int a4Index=-1;for(int row=0;row<list->rowCount();++row)if(list->rowValues(row).value(0).toString()==a4Invoice){a4Index=row;break;}
    assert(a4Index>=0);list->scrollTo(list->model()->index(a4Index,0));list->setFocus();QApplication::processEvents();
    QTest::mouseClick(list->viewport(),Qt::LeftButton,Qt::NoModifier,list->visualRect(list->model()->index(a4Index,0)).center());QApplication::processEvents();
    assert(searchList->member("Value",{}).asText()==a4Invoice.toStdString());
    const auto a4Rows=linaccess::executeAccessQueryPlan(db,a4Plan,{});
    const auto a4Key=a4Rows.columns.indexOf("ReNr"),a4Amount=a4Rows.columns.indexOf("ArtSumme"),a4Booking=a4Rows.columns.indexOf("BuTyp");
    std::cerr<<"Original A4 query: independently expected="<<expectedA4Rows<<", actual="<<a4Rows.rows.size()<<"\n";
    assert(a4Key>=0&&a4Amount>=0&&a4Booking>=0&&a4Rows.rows.size()==expectedA4Rows);
    if(recovered){
        const auto visual=linaccess::nativeQueryDesignFromSql(db,linaccess::decodeVbaSource(readArtifact("query","qryReAuswahl")));
        assert(visual);
        const auto rebuilt=linaccess::executeAccessQueryPlan(db,linaccess::compileAccessQuery(visual->sql),{});
        assert(a4Rows.columns==rebuilt.columns&&a4Rows.columnTypes==rebuilt.columnTypes&&rebuilt.rows.size()==expectedA4Rows);
        const auto digest=[](const auto& rows){QList<QByteArray> values;for(const auto& row:rows){QByteArray bytes;QDataStream stream(&bytes,QIODevice::WriteOnly);stream<<row;assert(stream.status()==QDataStream::Ok);values.append(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256));}std::sort(values.begin(),values.end());return values;};
        assert(digest(a4Rows.rows)==digest(rebuilt.rows));
        std::cout<<"Original selected A4 query recovered: "<<expectedA4Rows<<" exact typed rows matched\n";
    }
    long long actualA4Total=0;assert(a4Rows.columnTypes.value(a4Amount)=="CURRENCY_TICKS");
    for(const auto& row:a4Rows.rows){assert(row.value(a4Key).toString()==a4Invoice);actualA4Total+=row.value(a4Amount).toLongLong();}
    QSqlQuery a4Total(db);assert(a4Total.prepare("SELECT sum(amount) FROM (SELECT d.Summe AS amount"+a4Join+" WHERE h.ReNr=?"+a4Groups+")"));
    a4Total.addBindValue(a4Invoice);assert(a4Total.exec()&&a4Total.next()&&a4Total.value(0).toLongLong()==actualA4Total);a4Total.finish();
    const auto a4ReportLayout=readArtifact("report","Druck A4 Auswahl"),a4ReportCode=readArtifact("vba","Report_Druck A4 Auswahl");
    const auto a4Definition=linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(a4ReportLayout));
    assert(std::any_of(a4Definition.reportGroups.cbegin(),a4Definition.reportGroups.cend(),[](const auto& group){return !group.groupInterval.has_value();}));
    if(recovered) {
        auto matched=a4Definition;assert(linaccess::recoverReportGroupMetadata(matched,db,"Druck A4 Auswahl",a4ReportLayout));
        int groups=0;for(const auto& group:matched.reportGroups)if(group.controlSource&&!group.controlSource->trimmed().isEmpty()){
            assert(group.groupOn==0&&group.groupInterval==1&&group.keepTogether==0);++groups;
        }assert(groups==5);
        assert(matched.reportGroupSections.size()==8);
        assert(matched.reportPageBreaks.size()==1&&matched.reportPageBreaks.front().top==3003&&matched.reportPageBreaks.front().topKnown);
        {const auto marker=matched.reportPageBreaks.front();assert(matched.sectionHeights.value(marker.section)==marker.top);const auto band=std::find_if(matched.reportGroupSections.cbegin(),matched.reportGroupSections.cend(),[&](const auto& b){return b.section==marker.section;});assert(band!=matched.reportGroupSections.cend()&&!band->header&&band->level==0); }
        for(const auto& band:matched.reportGroupSections)assert(band.levelProven);
        std::cerr<<"Recovered receipt A4 verified-groups=5\n";
    }
    {
        AccessFormPreview report("Druck A4 Auswahl",a4ReportLayout,a4ReportCode,db);
        report.show();QApplication::setActiveWindow(&report);QApplication::processEvents();
        if(recovered){
            int images=0;for(const auto& control:a4Definition.controls)if(control.type=="Image"){
                ++images;const auto raster=linaccess::decodeNativeReportEmbeddedRaster(control).convertToFormat(QImage::Format_RGB888);
                assert(raster.size()==QSize(946,396));QCryptographicHash sha(QCryptographicHash::Sha256);
                for(int y=0;y<raster.height();++y)sha.addData(QByteArrayView(reinterpret_cast<const char*>(raster.constScanLine(y)),raster.width()*3));
                assert(sha.result().toHex()=="39ca71da84156d72aa593f17b1065bdacbb6c079d8f72d188a50ad0aacc46133");
                const auto* widget=report.findChild<QWidget*>("access-control-"+control.name);assert(widget&&widget->property("la_report_raster_verified").toBool()&&widget->property("la_report_raster_size").toSize()==raster.size());
            }assert(images==1);std::cerr<<"Recovered receipt A4 embedded-raster=946x396\n";
        }
        const auto activated=report.eventResult("OnActivate");
        std::cerr<<"Original A4 report: data="<<report.hasDataSource()<<", activate="<<(activated?static_cast<int>(activated->status):-1)<<", error="<<(activated?activated->errorNumber:0)<<"\n";
        assert(report.hasDataSource()&&activated&&activated->status==linaccess::VbaExecutionStatus::Completed);
        auto reportRoot=makePreviewFormObject(report);int bound=0;bool boundKey=false,boundAmount=false;
        for(const auto& control:a4Definition.controls){
            const auto field=control.controlSource.trimmed();if(field.isEmpty()||field.startsWith('='))continue;
            const auto at=a4Rows.columns.indexOf(field);auto* line=report.findChild<QLineEdit*>("access-control-"+control.name);
            if(at<0||!line)continue;
            assert(line->isReadOnly());verifyOriginalBoundText(report,control,line,a4Rows.rows.front().value(at),a4Rows.columnTypes.value(at));++bound;
            if(field=="ReNr"){assert(reportRoot->item(control.name.toStdString()).asText()==a4Invoice.toStdString());boundKey=true;}
            if(field=="ArtSumme"&&a4Rows.columnTypes.value(at)=="CURRENCY_TICKS"){const auto amount=reportRoot->item(control.name.toStdString());assert(amount.kind==linaccess::VbaValue::Kind::Currency&&amount.currencyUnits==a4Rows.rows.front().value(at).toLongLong());boundAmount=true;}
        }
        const bool bookingFour=a4Rows.rows.front().value(a4Booking).toInt()==4;
        assert(reportRoot->item("BuTypOpt").asText()==(bookingFour?"J":"N"));
        if(!bookingFour) {
            assert(!reportRoot->objectMember("SumReBezfeld",{}).object->member("Visible",{}).truthy());
            assert(!reportRoot->objectMember("Summe von Summe1",{}).object->member("Visible",{}).truthy());
        }
        assert(boundKey&&boundAmount&&bound>8);
        QTemporaryDir output;assert(output.isValid());const auto pdf=output.filePath("selected-a4.pdf");
        if(recovered){observeRecoveredReceiptPdf(report,pdf,"A4");assert(!QFileInfo::exists(pdf)&&report.property("la_report_output_error").toString().contains("ReportLookupSource"));}
        else {
            assert(!report.exportReportPdf(pdf)&&!QFileInfo::exists(pdf)&&report.property("la_report_output_error").toString().contains("GroupInterval"));
            std::cerr<<"Original selected A4 report: bound cells="<<bound<<", booking condition hides totals="<<!bookingFour<<", output refused for missing group metadata\n";
        }
        assert(report.close());
    }
    QApplication::setActiveWindow(&search);QApplication::processEvents();
    const auto a4Digest=QString::fromLatin1(QCryptographicHash::hash((a4Plan.source.isEmpty()?a4Plan.sql:a4Plan.source).toUtf8(),QCryptographicHash::Sha256).toHex());
    const auto namedA4Plan=linaccess::compileAccessQuery("SELECT * FROM [qryReAuswahl]");
    const auto namedA4Digest=QString::fromLatin1(QCryptographicHash::hash((namedA4Plan.source.isEmpty()?namedA4Plan.sql:namedA4Plan.source).toUtf8(),QCryptographicHash::Sha256).toHex());
    const auto observedA4Queries=[&]{int count=0;for(const auto& item:linaccess::executionObservations(db)){const auto row=item.toObject();const auto digest=row["source_sha256"].toString();if(row["kind"]=="query"&&(digest==a4Digest||digest==namedA4Digest)&&row["status"]=="completed")++count;}return count;};
    const auto clickA4=[&]{
        const int before=observedA4Queries(),diagnostics=printDiagnostics,groups=groupDiagnostics;
        printingExpected=true;QTest::mouseClick(a4,Qt::LeftButton);QApplication::processEvents();printingExpected=false;
        QApplication::setActiveWindow(&search);QApplication::processEvents();
        const auto result=search.eventResult("control:SF_ReNrSearchPrintout2:Click");
        std::cerr<<"Original A4 button: status="<<(result?static_cast<int>(result->status):-1)<<", error="<<(result?result->errorNumber:0)<<", source queries="<<observedA4Queries()-before<<", diagnostics="<<printDiagnostics-diagnostics<<", group diagnostics="<<groupDiagnostics-groups<<", printer dialogs="<<printerDialogs<<"\n";
        assert(result&&result->status==linaccess::VbaExecutionStatus::Error&&result->errorNumber==3251&&result->explanation.find("GroupInterval")!=std::string::npos);
        const auto* status=search.findChild<QLabel*>("access-record-status");
        assert(status&&status->text().contains("GroupInterval")); // Unhandled original VBA error is shown in native form status, unlike BON MsgBox.
        assert(observedA4Queries()>before&&printDiagnostics==diagnostics&&groupDiagnostics==groups&&printerDialogs==0);
        assert(physicalCount("tblRechnungskopf")==headers&&physicalCount("tblRechnungenDetails")==details);
    };
    if(!recovered)clickA4();
    // The exact original source must be empty after a genuine no-match,
    // and the unhandled original print error still must not print.
    QSqlQuery emptyA4(db);assert(emptyA4.prepare("SELECT count(*)"+physicalJoin+" WHERE CAST(h.ReNr AS TEXT) LIKE ? AND d.Bezeichnung LIKE ?"));
    emptyA4.addBindValue("%"+a4Invoice+"%");emptyA4.addBindValue("%"+unmatched+"%");assert(emptyA4.exec()&&emptyA4.next()&&emptyA4.value(0).toInt()==0);emptyA4.finish();
    textFilter->setFocus();QApplication::processEvents();textFilter->selectAll();QTest::keyClicks(textFilter,unmatched);nextEdit->setFocus();QApplication::processEvents();
    assert(searchDialogs==0&&list->rowCount()==0&&searchList->member("Value",{}).kind==linaccess::VbaValue::Kind::Null);
    assert(linaccess::executeAccessQueryPlan(db,a4Plan,{}).rows.isEmpty());
    if(!recovered)clickA4();
    assert(searchList->member("Value",{}).kind==linaccess::VbaValue::Kind::Null);
    assert(physicalCount("tblRechnungskopf")==headers&&physicalCount("tblRechnungenDetails")==details);
    assert(!search.hasUnsavedChanges()&&invoiceCount()==initialRows&&search.close());dismissSearch.stop();
}

void testReceiptSearchOnly(const QDir& directory,const QJsonArray& objects,const QString& mdb) {
    QTemporaryDir temporary;assert(temporary.isValid());
    auto db=QSqlDatabase::addDatabase("QSQLITE","original-receipt-search-focused");db.setDatabaseName(temporary.filePath("copy.linaccess"));assert(db.open());
    QSqlQuery query(db);assert(query.exec("CREATE TABLE _la_import_log(source_file,kind,name,status,details)"));
    QFile source(mdb);assert(source.open(QIODevice::ReadOnly));QCryptographicHash hash(QCryptographicHash::Sha256);assert(hash.addData(&source));const auto expected=hash.result().toHex();source.close();
    for(const auto* name:{"tblRechnungskopf","tblBuchungstyp","tblAdressen","tblRechnungenDetails","tblArtikel","tblPersonal"})
        assert(linaccess::importJet4Table(db,mdb,name,name,false,expected)>0);
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB,status TEXT,format TEXT)"));
    for(const auto& item:objects){const auto artifact=item.toObject();
        if(!((artifact["kind"]=="query"&&(artifact["name"]=="qryRechnungenSearchPrint"||artifact["name"]=="qryReNrSearchPrint"||artifact["name"]=="qryReAuswahl"))
            ||(artifact["kind"]=="report"&&(artifact["name"]=="DruckBonReSearch"||artifact["name"]=="Druck A4 Auswahl"))
            ||(artifact["kind"]=="vba"&&(artifact["name"]=="Report_DruckBonReSearch"||artifact["name"]=="Report_Druck A4 Auswahl"))))continue;
        QFile file(directory.filePath(artifact["file"].toString()));assert(file.open(QIODevice::ReadOnly));const auto bytes=file.readAll();
        assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1().toLower());
        assert(query.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES(?,?,?)"));
        query.addBindValue(artifact["kind"].toString());query.addBindValue(artifact["name"].toString());query.addBindValue(bytes);assert(query.exec());query.finish();
    }
    testOriginalReceiptSearch(directory,objects,db);
    db.close();
}

void testReceiptMetadataOnly(const QDir& directory,const QJsonArray& objects,const QString& mdb) {
    QTemporaryDir temporary;assert(temporary.isValid());
    auto db=QSqlDatabase::addDatabase("QSQLITE","original-receipt-metadata-focused");
    db.setDatabaseName(temporary.filePath("copy.linaccess"));assert(db.open());
    QFile source(mdb);assert(source.open(QIODevice::ReadOnly));QCryptographicHash hash(QCryptographicHash::Sha256);assert(hash.addData(&source));
    const auto expected=hash.result().toHex();source.close();
    assert(expected=="d9ff0f9d002b3ab59b3336a34e6c09d9c058d5b9b944b754259a78e277e77102");
    QFile manifest(directory.filePath("manifest.json"));assert(manifest.open(QIODevice::ReadOnly));
    const auto metadata=QJsonDocument::fromJson(manifest.readAll()).object();
    assert(metadata["source"].toObject()["sha256"].toString().toLatin1()==expected&&metadata["access"].toObject()["version"].toString().startsWith("11."));
    QSqlQuery query(db);assert(query.exec("CREATE TABLE _la_import_log(source_file,kind,name,status,details)"));
    for(const auto* name:{"tblRechnungskopf","tblBuchungstyp","tblAdressen","tblRechnungenDetails","tblArtikel","tblPersonal"})
        assert(linaccess::importJet4Table(db,mdb,name,name,false,expected)>0);
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB,status TEXT,format TEXT,source_sha256 TEXT)"));
    int imported=0;
    for(const auto& item:objects){
        const auto artifact=item.toObject();const auto kind=artifact["kind"].toString(),name=artifact["name"].toString();
        if(!((kind=="query"&&(name=="qryRechnungenSearchPrint"||name=="qryReNrSearchPrint"||name=="qryReAuswahl"))||
             ((kind=="report"||kind=="report_metadata")&&(name=="DruckBonReSearch"||name=="Druck A4 Auswahl"))||
             (kind=="vba"&&(name=="Report_DruckBonReSearch"||name=="Report_Druck A4 Auswahl"))))continue;
        QFile file(directory.filePath(artifact["file"].toString()));assert(file.open(QIODevice::ReadOnly));const auto bytes=file.readAll();
        assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1());
        assert(query.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes,status,format,source_sha256) VALUES(?,?,?,?,?,?)"));
        query.addBindValue(kind);query.addBindValue(name);query.addBindValue(bytes);query.addBindValue(artifact["status"].toString());
        query.addBindValue(artifact["format"].toString());query.addBindValue(QString::fromLatin1(expected));assert(query.exec());query.finish();++imported;
    }
    assert(imported==9);
    testOriginalReceiptSearch(directory,objects,db,true);
    db.close();
}

// Exercise the exact original article search controls on an imported copy.
// A member's MouseDown must change the visible search field *before* native
// release selects its group value. No original source or data is changed.
void testOriginalArticleMouseSearch(const QDir& directory,const QJsonArray& objects,QSqlDatabase db) {
    using namespace linaccess;
    const auto readArtifact=[&](const QString& kind,const QString& name,const QByteArray& expected){
        QByteArray bytes;
        for(const auto& item:objects){
            const auto artifact=item.toObject();
            if(artifact["kind"].toString()!=kind||artifact["name"].toString()!=name)continue;
            assert(bytes.isEmpty());QFile source(directory.filePath(artifact["file"].toString()));
            assert(source.open(QIODevice::ReadOnly));bytes=source.readAll();
            assert(artifact["sha256"].toString().toLatin1().toLower()==expected&&QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==expected);
        }
        assert(!bytes.isEmpty());return bytes;
    };
    const auto articleLayout=readArtifact("form","frmArtikel","cc6cffc97f8caf29b311525eac80b7300f81f5ef0ddac9adc81186d8d020e869");
    const auto articleCode=readArtifact("vba","Form_frmArtikel","dbd3623b9404e490a814b70de6318d2c0877969b7feef081696d3e235ae3b427");
    const auto articleRows=[&](std::optional<qlonglong> exclude={}) {
        QCryptographicHash hash(QCryptographicHash::Sha256);qint64 count=0;
        QSqlQuery rows(db);assert(rows.prepare(exclude ? "SELECT rowid,* FROM tblArtikel WHERE ArtikelNr<>? ORDER BY rowid" : "SELECT rowid,* FROM tblArtikel ORDER BY rowid"));
        if(exclude) rows.addBindValue(*exclude);assert(rows.exec());
        while(rows.next()){++count;QByteArray bytes;QDataStream stream(&bytes,QIODevice::WriteOnly);stream<<qint32(rows.record().count());for(int i=0;i<rows.record().count();++i)stream<<rows.value(i);assert(stream.status()==QDataStream::Ok);hash.addData(bytes);}
        assert(!rows.lastError().isValid()&&count>0);return std::make_pair(count,hash.result());
    };
    const auto before=articleRows();int unexpectedDialogs=0;
    QTimer dismiss;QObject::connect(&dismiss,&QTimer::timeout,[&] {if(auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget())){++unexpectedDialogs;box->reject();}});dismiss.start(10);
    AccessFormPreview article("frmArtikel",articleLayout,articleCode,db);
    assert(article.hasDataSource());article.show();QApplication::setActiveWindow(&article);QApplication::processEvents();
    const auto root=makePreviewFormObject(article);auto group=root->objectMember("optfArtikelsuche",{}).object;assert(group);
    assert(group->member("Value",{}).asNumber()==1);
    // Preserve the established original Form_Current/requery coverage.
    group->assign("Value",linaccess::VbaValue::integer(2));
    std::vector<linaccess::VbaValue> noArguments;
    const auto current=article.executeProcedure("Form_Current",noArguments);
    std::cout<<"Original frmArtikel Form_Current status="<<static_cast<int>(current.status)<<" error="<<current.errorNumber<<" line="<<current.line<<'\n';
    assert(current.status==linaccess::VbaExecutionStatus::Completed&&group->member("Value",{}).asNumber()==2&&!article.hasUnsavedChanges());
    const auto checkSearchFields=[&](const QString& expectedField){
        for(const auto* name:{"cmboArtikelname","cmboEAN","cmboLieferant"}){
            auto control=root->objectMember(name,{}).object;
            const bool expected=QString(name)==expectedField;
            assert(control&&control->member("Enabled",{}).truthy()==expected&&control->member("Visible",{}).truthy()==expected);
            auto* widget=article.findChild<QComboBox*>("access-control-"+QString(name));
            assert(widget&&widget->isEnabled()==expected&&widget->isHidden()!=expected);
        }
    };
    checkSearchFields("cmboArtikelname");
    struct SearchMode {QString control,field;int value;};
    for(const SearchMode& mode:std::vector<SearchMode>{{"Option56","cmboLieferant",3},{"Option54","cmboEAN",2},{"Option52","cmboArtikelname",1}}){
        auto* button=article.findChild<QRadioButton*>("access-control-"+mode.control);assert(button&&button->isEnabled()&&!button->isHidden());
        const auto control=root->objectMember(mode.control.toStdString(),{}).object;
        assert(control&&control->member("OnMouseDown",{}).asText()=="[Event Procedure]"&&button->property("la_option_value").toInt()==mode.value);
        const auto previous=group->member("Value",{}).asNumber();assert(previous!=mode.value&&!button->isChecked());
        const QPoint hit(qMin(6,button->width()-1),button->height()/2);
        QTest::mousePress(button,Qt::LeftButton,Qt::NoModifier,hit);
        const auto outcome=article.eventResult("control:"+mode.control+":MouseDown");
        std::cout<<"Original article mouse: status="<<(outcome?static_cast<int>(outcome->status):-1)<<", error="<<(outcome?outcome->errorNumber:-1)<<", line="<<(outcome?outcome->line:-1)<<'\n';
        assert(outcome&&outcome->status==linaccess::VbaExecutionStatus::Completed&&group->member("Value",{}).asNumber()==previous&&!article.hasUnsavedChanges());
        checkSearchFields(mode.field); // Before release, independent of Click.
        QTest::mouseRelease(button,Qt::LeftButton,Qt::NoModifier,hit);
        assert(group->member("Value",{}).asNumber()==mode.value&&button->isChecked()&&!article.hasUnsavedChanges());
        checkSearchFields(mode.field);
    }
    // Exercise the real original unbound search combos, not just their
    // visibility. Bound keys come from the actual displayed row source and
    // are independently verified against the imported tblArtikel. Selection
    // must use the native popup path, triggering the unchanged AfterUpdate.
    const auto currentKey=[&] {
        const auto rs=root->member("Recordset",{}).object;assert(rs);
        const auto id=rs->item("ArtikelNr").asNumber();
        assert(root->item("ArtikelNr").asNumber()==id);return id;
    };
    const auto switchMode=[&](const QString& name,const QString& field,int value) {
        auto* button=article.findChild<QRadioButton*>("access-control-"+name);assert(button&&button->isEnabled()&&!button->isHidden());
        QTest::mouseClick(button,Qt::LeftButton,Qt::NoModifier,QPoint(qMin(6,button->width()-1),button->height()/2));
        assert(group->member("Value",{}).asNumber()==value);checkSearchFields(field);
    };
    const auto chooseArticle=[&](const QString& field,bool missingSource) {
        using linaccess::VbaExecutionStatus;
        auto* combo=article.findChild<QComboBox*>("access-control-"+field);assert(combo&&combo->isEnabled()&&!combo->isHidden());
        const auto control=root->objectMember(field.toStdString(),{}).object;assert(control);
        const auto previous=currentKey();const auto previousBookmark=root->member("Bookmark",{}).bytes;
        control->member("Dropdown",{});QApplication::processEvents();
        auto* view=combo->view();assert(view&&view->isVisible()&&view->model()->columnCount()>=2&&combo->count()>1);
        auto target=-1;qlonglong wanted=0;
        for(int row=0;row<combo->count();++row) {
            bool valid=false;const auto key=combo->itemData(row).toLongLong(&valid);
            if(!valid||key<=0||key==previous||combo->currentIndex()==row||view->model()->index(row,1).data().toString().isEmpty())continue;
            QSqlQuery check(db);assert(check.prepare("SELECT count(*) FROM tblArtikel WHERE ArtikelNr=?"));check.addBindValue(key);
            assert(check.exec()&&check.next());const bool unique=check.value(0).toInt()==1;check.finish();
            if(unique){target=row;wanted=key;break;}
        }
        assert(target>=0&&wanted!=previous);
        const auto index=view->model()->index(target,1);view->scrollTo(index,QAbstractItemView::PositionAtCenter);QApplication::processEvents();
        const QRect hit=view->visualRect(index);assert(hit.isValid()&&view->viewport()->rect().contains(hit.center()));
        QTest::qWait(QApplication::doubleClickInterval()+20);
        QTest::mouseClick(view->viewport(),Qt::LeftButton,Qt::NoModifier,hit.center());QApplication::processEvents();
        const auto result=article.eventResult("control:"+field+":AfterUpdate");
        std::cout<<"Original article selection: mode="<<(missingSource?"supplier":field=="cmboEAN"?"EAN":"name")<<", status="<<(result?static_cast<int>(result->status):-1)<<", error="<<(result?result->errorNumber:-1)<<", line="<<(result?result->line:-1)<<'\n';
        assert(result&&!article.hasUnsavedChanges());
        if(missingSource) {
            // The original supplier handler references Kombinationsfeld34,
            // which is absent from both form and record source. Do not repair
            // the archived VBA by silently substituting cmboLieferant.
            assert(result->status==VbaExecutionStatus::Error&&result->errorNumber==2465);
            assert(currentKey()==previous&&root->member("Bookmark",{}).bytes==previousBookmark);
        } else {
            assert(result->status==VbaExecutionStatus::Completed&&currentKey()==wanted);
            const auto rs=root->member("Recordset",{}).object;assert(rs&&root->member("Bookmark",{}).bytes==rs->member("Bookmark",{}).bytes&&root->member("Bookmark",{}).bytes!=previousBookmark);
        }
    };
    chooseArticle("cmboArtikelname",false);
    // The original Dirty procedure copies the accepted value, not pending
    // user text, into the original unbound temporary control.
    auto descriptionControl=root->objectMember("Bezeichnung",{}).object;
    auto temporary=root->objectMember("BezeichnungTmp",{}).object;
    auto* descriptionLine=article.findChild<QLineEdit*>("access-control-Bezeichnung");
    assert(descriptionControl&&temporary&&descriptionLine&&descriptionLine->isEnabled()&&!descriptionLine->isReadOnly());
    const auto accepted=descriptionControl->member("Value",{});
    std::cerr<<"Original article Dirty input: kind="<<static_cast<int>(accepted.kind)<<", binding="<<(descriptionControl->member("OnDirty",{}).asText()=="[Event Procedure]")<<"\n";
    assert(accepted.kind!=VbaValue::Kind::Null&&descriptionControl->member("OnDirty",{}).asText()=="[Event Procedure]");
    descriptionLine->setFocus();descriptionLine->selectAll();QTest::keyClicks(descriptionLine,"LinAccess test draft");
    const auto descriptionDirty=article.eventResult("control:Bezeichnung:Dirty");
    std::cout<<"Original article description Dirty: status="<<(descriptionDirty?static_cast<int>(descriptionDirty->status):-1)<<", error="<<(descriptionDirty?descriptionDirty->errorNumber:-1)<<", line="<<(descriptionDirty?descriptionDirty->line:-1)<<'\n';
    assert(descriptionDirty&&descriptionDirty->status==VbaExecutionStatus::Completed&&temporary->member("Value",{}).asText()==accepted.asText());
    assert(article.hasUnsavedChanges()&&descriptionLine->text()=="LinAccess test draft"&&articleRows()==before);
    root->member("Undo",{});assert(!article.hasUnsavedChanges()&&descriptionControl->member("Value",{}).asText()==accepted.asText()&&articleRows()==before);
    std::cout<<"Original article description Dirty: prior value preserved, draft undone; rows unchanged\n";
    // Access 2003 defines changing the focused control's Text property
    // as another Dirty trigger (unlike writing Value).
    temporary->assign("Value",VbaValue::string("LinAccess synthetic Dirty sentinel"));
    assert(temporary->member("Value",{}).asText()!=accepted.asText());
    descriptionLine->setFocus();QApplication::processEvents();descriptionControl->assign("Text",VbaValue::string("LinAccess VBA Text draft"));
    const auto descriptionTextDirty=article.eventResult("control:Bezeichnung:Dirty");
    assert(descriptionTextDirty&&descriptionTextDirty->status==VbaExecutionStatus::Completed&&temporary->member("Value",{}).asText()==accepted.asText());
    assert(article.hasUnsavedChanges()&&descriptionLine->text()=="LinAccess VBA Text draft"&&articleRows()==before);
    root->member("Undo",{});assert(!article.hasUnsavedChanges()&&descriptionControl->member("Value",{}).asText()==accepted.asText()&&articleRows()==before);
    std::cout<<"Original article VBA Text Dirty: accepted value preserved, draft undone; rows unchanged\n";
    // Prove the other unchanged article-field procedures against the actual
    // selected original record, including exact Currency where available.
    const auto sameValue=[](const VbaValue& a,const VbaValue& b) {
        if(a.kind!=b.kind)return false;
        if(a.kind==VbaValue::Kind::Currency)return a.currencyUnits==b.currencyUnits;
        if(a.kind==VbaValue::Kind::Number)return a.number==b.number;
        if(a.kind==VbaValue::Kind::Null || a.kind==VbaValue::Kind::Empty)return true;
        return a.asText()==b.asText();
    };
    struct DirtyCase { const char* field;const char* temporary;bool undoEvent; };
    for(const DirtyCase item:std::vector<DirtyCase>{{"EAN","EANTmp",false},{"GebEAN","GebEANTmp",false},{"EKP","EKPTmp",true},{"VKP","VKPTmp",true},{"Adressen_ID","LieferantTmp",false}}) {
        const QString name=QString::fromLatin1(item.field);
        auto field=root->objectMember(item.field,{}).object,buffer=root->objectMember(item.temporary,{}).object;
        auto* editor=article.findChild<QLineEdit*>("access-control-"+name);
        assert(field&&buffer&&editor&&editor->isEnabled()&&!editor->isReadOnly());
        const auto prior=field->member("Value",{});
        buffer->assign("Value",VbaValue::string("LinAccess synthetic typed sentinel"));
        assert(!sameValue(prior,buffer->member("Value",{})));
        const auto originalText=editor->text();const QString draft=originalText=="12345"?"23456":"12345";
        editor->setFocus();QApplication::processEvents();editor->selectAll();QTest::keyClicks(editor,draft);
        const auto outcome=article.eventResult("control:"+name+":Dirty");
        std::cerr<<"Original article typed Dirty: field="<<item.field<<", kind="<<static_cast<int>(prior.kind)<<", result-kind="<<static_cast<int>(buffer->member("Value",{}).kind)<<", status="<<(outcome?static_cast<int>(outcome->status):-1)<<", error="<<(outcome?outcome->errorNumber:-1)<<'\n';
        assert(outcome&&outcome->status==VbaExecutionStatus::Completed&&sameValue(prior,buffer->member("Value",{})));
        assert(article.hasUnsavedChanges()&&sameValue(prior,field->member("Value",{}))&&articleRows()==before);
        if(item.undoEvent) {
            assert(field->member("OnUndo",{}).asText()=="[Event Procedure]");
            QTest::keyClick(editor,Qt::Key_Escape);
            const auto undo=article.eventResult("control:"+name+":Undo");
            std::cerr<<"Original article field Undo: field="<<item.field<<", status="<<(undo?static_cast<int>(undo->status):-1)<<", error="<<(undo?undo->errorNumber:-1)<<", line="<<(undo?undo->line:-1)<<'\n';
            assert(undo&&undo->status==VbaExecutionStatus::Completed);
        } else {
            // Access exported procedures may exist but are not bound in
            // this original layout. Native Escape must restore the field
            // without implicitly binding those dormant procedures.
            assert(field->member("OnUndo",{}).asText().empty());
            QTest::keyClick(editor,Qt::Key_Escape);
            assert(!article.eventResult("control:"+name+":Undo"));
        }
        assert(!article.hasUnsavedChanges()&&sameValue(prior,field->member("Value",{}))&&articleRows()==before);
    }
    std::cout<<"Original article typed fields Dirty and Undo: prior typed values restored; rows unchanged\n";
    // Reuse the populated actual name-selection list. Select a unique
    // ASCII prefix of another real label without recording its contents.
    auto nameCombo=root->objectMember("cmboArtikelname",{}).object;
    auto* nameWidget=article.findChild<QComboBox*>("access-control-cmboArtikelname");
    assert(nameCombo&&nameWidget&&nameWidget->lineEdit()&&nameCombo->member("AutoExpand",{}).truthy());
    const auto previousAuto=currentKey();QString chosenLabel,prefix;qlonglong chosenKey=0;
    for(int row=0;row<nameWidget->count()&&prefix.isEmpty();++row) {
        const auto candidate=nameWidget->itemText(row);bool numeric=false;const auto key=nameWidget->itemData(row).toLongLong(&numeric);
        if(!numeric||key==previousAuto||candidate.size()<2)continue;
        for(int length=1;length<qMin<qsizetype>(candidate.size(),14);++length) {
            const auto part=candidate.left(length);bool ascii=true;
            for(const auto ch:part)if(!(ch.unicode()<128&&(ch.isLetterOrNumber()||ch==' '))){ascii=false;break;}
            if(!ascii)break;
            int matches=0;for(int other=0;other<nameWidget->count();++other)if(nameWidget->itemText(other).startsWith(part,Qt::CaseInsensitive))++matches;
            if(matches==1){chosenLabel=candidate;prefix=part;chosenKey=key;break;}
        }
    }
    assert(!prefix.isEmpty()&&chosenKey!=previousAuto&&chosenLabel.size()>prefix.size());
    auto* nameEditor=nameWidget->lineEdit();nameEditor->setFocus();QApplication::processEvents();nameEditor->selectAll();QTest::keyClicks(nameEditor,prefix);
    assert(nameEditor->text()==chosenLabel&&nameEditor->selectedText()==chosenLabel.mid(prefix.size()));
    assert(currentKey()==previousAuto&&articleRows()==before);
    QTest::keyClick(nameEditor,Qt::Key_Return);QApplication::processEvents();
    const auto expanded=article.eventResult("control:cmboArtikelname:AfterUpdate");
    assert(expanded&&expanded->status==VbaExecutionStatus::Completed&&currentKey()==chosenKey&&!article.hasUnsavedChanges()&&articleRows()==before);
    std::cout<<"Original article AutoExpand: unique typed prefix completed and navigated to actual key; rows unchanged\n";





    switchMode("Option54","cmboEAN",2);chooseArticle("cmboEAN",false);
    switchMode("Option56","cmboLieferant",3);
    const auto parsed=linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(articleLayout));for(const auto& item:parsed.controls)assert(item.name.compare("Kombinationsfeld34",Qt::CaseInsensitive)!=0);
    {QSqlQuery fields(db);assert(fields.exec("PRAGMA table_info(tblArtikel)"));while(fields.next())assert(fields.value(1).toString().compare("Kombinationsfeld34",Qt::CaseInsensitive)!=0);fields.finish();}
    chooseArticle("cmboLieferant",true);
    assert(articleRows()==before);
    // The original article-number helper is a genuine unlinked query form:
    // TOP 1 of the IDs below 500000 in descending order, plus one in the
    // parent's unchanged calculated control. Do not use the unrestricted
    // table maximum or substitute a synthetic subform.
    (void)readArtifact("form","ufrmMaxArtNr","02ae9015cb22ef8b3463d56eeabfb4c4c8ea52570fd70de868bf95611b746f20");
    (void)readArtifact("query","qryArtikelMaxArtNr","e23717cac6a6eebb4bad183c8b30e16f260ac61c828c5f95de2d9fc52224b2d3");
    const auto maxBelowLimit=[&] {
        QSqlQuery maximum(db);assert(maximum.exec("SELECT MAX(ArtikelNr) FROM tblArtikel WHERE ArtikelNr<500000")&&maximum.next()&&!maximum.value(0).isNull());
        const auto value=maximum.value(0).toLongLong();maximum.finish();return value;
    };
    const auto maximum=maxBelowLimit();assert(maximum>0&&maximum+1<500000);
    const auto next=maximum+1;
    const auto maxFormControl=root->objectMember("ufrmMaxArtNr",{}).object;assert(maxFormControl);
    const auto nextControl=root->objectMember("nextArtNr",{}).object;assert(nextControl);
    const auto checkNumber=[&](qlonglong expected){
        const auto child=maxFormControl->member("Form",{}).object;assert(child);
        const auto childValue=child->item("ArtikelNr"),nextValue=nextControl->member("Value",{});
        std::cout<<"Original article number: child-kind="<<static_cast<int>(childValue.kind)<<", next-kind="<<static_cast<int>(nextValue.kind)<<", next-error="<<(nextValue.kind==linaccess::VbaValue::Kind::Error?nextValue.errorNumber:0)<<'\n';
        assert(childValue.asNumber()==expected&&nextValue.asNumber()==expected+1);
    };
    checkNumber(maximum);
    // Run the original option-member MouseDown route to ArtikelNEU_Click,
    // separate from the member release. No row may be inserted by navigation.
    QSqlQuery savepoint(db);assert(savepoint.exec("SAVEPOINT original_article_new"));
    {QSqlQuery absent(db);assert(absent.prepare("SELECT count(*) FROM tblArtikel WHERE ArtikelNr=?"));absent.addBindValue(next);assert(absent.exec()&&absent.next()&&absent.value(0).toInt()==0);absent.finish();}
    auto* newMember=article.findChild<QPushButton*>("access-control-umsflArtikelneu");assert(newMember&&newMember->isEnabled()&&!newMember->isHidden());
    for(auto* area:article.findChildren<QScrollArea*>())if(area->widget()&&area->widget()->isAncestorOf(newMember))area->ensureWidgetVisible(newMember);
    QApplication::processEvents();QTest::mousePress(newMember,Qt::LeftButton,Qt::NoModifier,QPoint(5,newMember->height()/2));
    const auto openedDraft=article.eventResult("control:umsflArtikelneu:MouseDown");
    std::cout<<"Original article new: status="<<(openedDraft?static_cast<int>(openedDraft->status):-1)<<", error="<<(openedDraft?openedDraft->errorNumber:-1)<<", new="<<(root->member("NewRecord",{}).truthy()?1:0)<<'\n';
    assert(openedDraft&&openedDraft->status==linaccess::VbaExecutionStatus::Completed&&root->member("NewRecord",{}).truthy()&&!article.hasUnsavedChanges()&&unexpectedDialogs==0);
    QTest::mouseRelease(newMember,Qt::LeftButton,Qt::NoModifier,QPoint(5,newMember->height()/2));
    assert(root->member("NewRecord",{}).truthy()&&!article.hasUnsavedChanges()&&articleRows()==before);checkNumber(maximum);
    // The original primary-key TextBox is Locked, and ArtikelNEU_Click
    // does not assign a key. Preserve the original UI and use an explicit
    // synthetic programmatic assignment (as the original copy procedure
    // would do) with the actual calculated key, not fabricated source VBA.
    // The description is entered through genuine native text editing.
    auto* idEdit=article.findChild<QLineEdit*>("access-control-ArtikelNr");auto* descEdit=article.findChild<QLineEdit*>("access-control-Bezeichnung");
    assert(idEdit&&descEdit&&idEdit->isReadOnly()&&descEdit->isEnabled()&&!descEdit->isReadOnly());
    const auto originalDraftKey=root->item("ArtikelNr");
    std::cout<<"Original article draft: locked-key=1, key-kind="<<static_cast<int>(originalDraftKey.kind)<<'\n';
    assert(originalDraftKey.kind==linaccess::VbaValue::Kind::Null);
    root->assign("ArtikelNr",linaccess::VbaValue::longInteger(static_cast<qint32>(next)));
    const QString description="LinAccess synthetic article";
    descEdit->setFocus();descEdit->selectAll();QTest::keyClicks(descEdit,description);
    root->assign("NegBuch",linaccess::VbaValue::logical(false));
    assert(root->member("NewRecord",{}).truthy()&&article.hasUnsavedChanges()&&articleRows()==before);
    auto* save=article.findChild<QPushButton*>("access-save-record");assert(save&&save->isEnabled());QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();
    std::cout<<"Original article saved: new="<<(root->member("NewRecord",{}).truthy()?1:0)<<", dirty="<<(article.hasUnsavedChanges()?1:0)<<'\n';
    assert(!root->member("NewRecord",{}).truthy()&&!article.hasUnsavedChanges()&&currentKey()==next);
    {QSqlQuery stored(db);assert(stored.prepare("SELECT Bezeichnung,NegBuch FROM tblArtikel WHERE ArtikelNr=?"));stored.addBindValue(next);assert(stored.exec()&&stored.next()&&stored.value(0).toString()==description&&!stored.value(1).toBool()&&!stored.next());stored.finish();}
    assert(articleRows().first==before.first+1&&articleRows(next)==before);
    // Requery both actual controls exactly as the original duplication
    // routine does, independently of its unresolved duplicate-PK append.
    maxFormControl->member("Requery",{});nextControl->member("Requery",{});checkNumber(next);
    assert(article.close()&&unexpectedDialogs==0);dismiss.stop();
    assert(savepoint.exec("ROLLBACK TO original_article_new")&&savepoint.exec("RELEASE original_article_new"));savepoint.finish();assert(articleRows()==before);
    std::cout<<"Original article new: original MouseDown opens an unsaved draft, synthetic assigned key and saved article, helper requery and exact rollback verified.\n";
    std::cout<<"Original article search: name, EAN and supplier fields switch on MouseDown before group selection; article row digest unchanged.\n";
    std::cout<<"Original article selection: name and EAN navigate to actual selected records; supplier missing control refuses without changing record; row digest unchanged.\n";
}

void testOriginalQueryTypeMetadataOnly(const QDir& directory,const QJsonArray& objects,const QString& mdb) {
    using namespace linaccess;
    // The pinned Access-11 handoff contains the exact SQL and independent
    // DAO QueryDef metadata for each selected original database. No query or
    // VBA is executed merely to read its metadata.
    const auto basename=QFileInfo(mdb).fileName();
    const bool kassa=basename=="Kassa_CSE_V2.0.mdb";
    const bool keks=basename=="Keksrezepte.mdb";assert(kassa||keks);
    const QByteArray expected=kassa?"d9ff0f9d002b3ab59b3336a34e6c09d9c058d5b9b944b754259a78e277e77102":"04a0ce0a02ce410575aa4317f503964a35e522f24aa88bfe847b7fcbf7aeb01f";
    QFile input(mdb);assert(input.open(QIODevice::ReadOnly));QCryptographicHash sourceHash(QCryptographicHash::Sha256);assert(sourceHash.addData(&input)&&sourceHash.result().toHex()==expected);input.close();
    QFile manifest(directory.filePath("manifest.json"));assert(manifest.open(QIODevice::ReadOnly));const auto info=QJsonDocument::fromJson(manifest.readAll()).object();
    assert(info["access"].toObject()["version"].toString()=="11.0"&&info["source"].toObject()["sha256"].toString().toLatin1().toLower()==expected);
    auto db=QSqlDatabase::addDatabase("QSQLITE",kassa?"exact-kassa-querytype":"exact-keks-querytype");db.setDatabaseName(":memory:");assert(db.open());QSqlQuery q(db);
    assert(q.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,status TEXT,format TEXT,source_bytes BLOB,source_sha256 TEXT)"));
    QMap<QString,QByteArray> sqlHashes;QJsonArray metadata;
    for(const auto& item:objects) {
        const auto artifact=item.toObject();const auto kind=artifact["kind"].toString(),name=artifact["name"].toString();
        if(kind!="query"&&kind!="query_metadata")continue;
        QFile blob(directory.filePath(artifact["file"].toString()));assert(blob.open(QIODevice::ReadOnly));const auto bytes=blob.readAll();
        assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1().toLower());
        if(kind=="query"){assert(!sqlHashes.contains(name));sqlHashes.insert(name,QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex());}
        else {assert(metadata.isEmpty());const auto payload=QJsonDocument::fromJson(bytes).object();assert(payload["format"].toString()=="linaccess-access-query-fields-v1"&&payload["records_executed"].isBool()&&!payload["records_executed"].toBool());metadata=payload["queries"].toArray();}
        assert(q.prepare("INSERT INTO _la_access_artifacts(kind,name,status,format,source_bytes,source_sha256) VALUES(?,?,?,?,?,?)"));
        q.addBindValue(kind);q.addBindValue(name);q.addBindValue(artifact["status"].toString());q.addBindValue(artifact["format"].toString());q.addBindValue(bytes);q.addBindValue(QString::fromLatin1(expected));assert(q.exec());q.finish();
    }
    const int expectedCount=kassa?98:19;assert(sqlHashes.size()==expectedCount&&metadata.size()==expectedCount);
    auto database=makeDaoDatabase(db);int selects=0,updates=0,fieldCount=0,fieldQueries=0,parameterCount=0,parameterQueries=0,boundParameters=0;QSet<QString> seen;
    for(const auto& item:metadata) {
        const auto entry=item.toObject();const auto name=entry["name"].toString();assert(sqlHashes.contains(name)&&!seen.contains(name));
        seen.insert(name);assert(sqlHashes.value(name)==entry["sql_sha256"].toString().toLatin1().toLower());
        const int expectedType=entry["query_type"].toInt(-1);assert(expectedType==0||expectedType==48);
        auto def=database->member("QueryDefs",{VbaValue::string(name.toStdString())}).object;
        const auto type=def->member("Type",{});assert(type.numericType==VbaValue::NumericType::Integer&&type.asNumber()==expectedType);
        if(expectedType==0)++selects;else ++updates;
        const auto expectedFields=entry["fields"].toArray();
        if(!expectedFields.isEmpty()) {
            ++fieldQueries;
            const auto fields=def->member("Fields",{}).object;
            assert(fields->member("Count",{}).asNumber()==expectedFields.size());
            for(int i=0;i<expectedFields.size();++i) {
                const auto expected=expectedFields[i].toObject();
                auto field=fields->member("Item",{VbaValue::integer(i)}).object;
                assert(field->member("Name",{}).asText()==expected["name"].toString().toStdString());
                assert(field->member("Type",{}).asNumber()==expected["dao_type"].toInt(-1));
                assert(field->member("Size",{}).asNumber()==expected["size"].toInt(-1));
                assert(field->member("SourceTable",{}).asText()==expected["source_table"].toString().toStdString());
                assert(field->member("SourceField",{}).asText()==expected["source_field"].toString().toStdString());
                ++fieldCount;
            }
        }
        const auto expectedParameters=entry["parameters"].toArray();
        if(!expectedParameters.isEmpty()) {
            ++parameterQueries;
            const auto parameters=def->member("Parameters",{}).object;
            assert(parameters->member("Count",{}).asNumber()==expectedParameters.size());
            for(int i=0;i<expectedParameters.size();++i) {
                const auto expected=expectedParameters[i].toObject();
                auto parameter=parameters->member("Item",{VbaValue::integer(i)}).object;
                assert(parameter->member("Name",{}).asText()==expected["name"].toString().toStdString());
                assert(parameter->member("Type",{}).asNumber()==expected["dao_type"].toInt(-1));
                assert(parameters->item(expected["name"].toString().toStdString()).object==parameter);
                // Probe assignment/read without executing the original query.
                // Direct verified form references and the explicit VALUE
                // declaration may now bind; inherited/unsupported references
                // are still refused.
                bool assigned=false;
                try{parameter->assign("Value",VbaValue::string("synthetic-value"));assigned=true;}
                catch(const VbaRuntimeError& error){assert(error.number==3251);}
                if(assigned) {
                    assert(parameter->member("Value",{}).asText()=="synthetic-value");
                    ++boundParameters;
                }
                if(name=="qry tblArtikel fuer Kassa"||expected["name"].toString()=="__AnmeldeID")assert(assigned);
                const bool inherited=name=="~sq_cfrmOPEAN~sq_cKombinationsfeld20"||name=="~sq_fufrm_qry tblArtikel fuer Kassa"||name=="~sq_fufrm_tblSF_GF";
                if(inherited)assert(assigned);
                else if(name.startsWith("~sq_")&&expected["name"].toString()!="__AnmeldeID")assert(!assigned);
                ++parameterCount;
            }
        }
        def->member("Close",{});
    }
    assert(parameterCount==(kassa?12:0)&&parameterQueries==(kassa?11:0)&&boundParameters==(kassa?9:0));
    std::cout<<"Exact original QueryDef.Parameters: source="<<(kassa?"Kassa":"Keks")<<", queries="<<parameterQueries<<", parameters="<<parameterCount<<", bound="<<boundParameters<<"; names and types verified, unbound values refused\n";
    assert(selects==(kassa?96:19)&&updates==(kassa?2:0));
    assert(fieldCount==(kassa?553:4)&&fieldQueries==(kassa?63:1));
    std::cout<<"Exact original QueryDef.Fields: source="<<(kassa?"Kassa":"Keks")<<", queries="<<fieldQueries<<", fields="<<fieldCount<<"; names, types, sizes and origins verified\n";
    // Metadata inspection needs no physical original tables and performs no
    // action query. The only persisted table is the disposable artifact catalog.
    assert(db.tables(QSql::Tables)==QStringList{"_la_access_artifacts"});
    std::cout<<"Exact original QueryDef.Type: source="<<(kassa?"Kassa":"Keks")<<", queries="<<expectedCount<<", select="<<selects<<", update="<<updates<<"; matching SQL provenance, no query executed\n";
    db.close();
}

void verifyOriginalQualifiedMissingProjection(QSqlDatabase db) {
    using namespace linaccess;
    auto database=makeDaoDatabase(db);
    auto def=database->member("QueryDefs",{VbaValue::string("qryArtikel")}).object;
    const auto source=def->member("SQL",{}).asText();
    const QStringList labels{"ArtikelNr","EAN","GebEAN","EANOP","Bezeichnung","STGNr","EinhVKGeb","Menge","EKP","VKP","NegBuch"};
    auto param=def->member("Parameters",{VbaValue::string("tblArtikel.EANOP")}).object;
    assert(param->member("Type",{}).asNumber()==10);
    auto field=def->member("Fields",{VbaValue::string("EANOP")}).object;
    const auto verifyMetadata=[&]{
        assert(field->member("Type",{}).asNumber()==9&&field->member("Size",{}).asNumber()==115);
        assert(field->member("SourceField",{}).asText().empty()&&field->member("SourceTable",{}).asText().empty());
        assert(def->member("SQL",{}).asText()==source);
    };
    verifyMetadata();
    int missing=0;try{(void)def->member("OpenRecordset",{VbaValue::integer(4)});}catch(const VbaRuntimeError& error){missing=error.number;}
    assert(missing==3061);
    QSqlQuery check(db);
    QMap<qlonglong,QVariantList> expected;
    assert(check.exec("SELECT ArtikelNr,EAN,GebEAN,Bezeichnung,STGNr,EinhVKGeb,Menge,EKP,VKP,NegBuch FROM tblArtikel"));
    while(check.next()) {
        QVariantList row;for(int i=0;i<10;++i)row.append(check.value(i));
        const auto key=row.front().toLongLong();assert(!expected.contains(key));expected.insert(key,row);
    }
    assert(!check.lastError().isValid()&&expected.size()==5786);check.finish();
    const auto value=VbaValue::string("LA_Test 'ä'");
    param->assign("Value",value);
    assert(param->member("Value",{}).asText()==value.asText());
    auto first=def->member("OpenRecordset",{VbaValue::integer(2)}).object;
    assert(!first->member("Updatable",{}).truthy());
    const auto fields=first->member("Fields",{}).object;
    assert(fields->member("Count",{}).asNumber()==labels.size());
    for(int i=0;i<labels.size();++i)
        assert(fields->member("Item",{VbaValue::integer(i)}).object->member("Name",{}).asText()==labels[i].toStdString());
    QSet<qlonglong> seen;
    while(!first->member("EOF",{}).truthy()) {
        const auto key=static_cast<qlonglong>(first->item("ArtikelNr").asNumber());
        assert(expected.contains(key)&&!seen.contains(key));seen.insert(key);
        const auto& row=expected[key];
        for(int i=0;i<labels.size();++i) {
            const auto v=first->item(labels[i].toStdString());
            if(i==3){assert(v.kind==VbaValue::Kind::Text&&v.asText()==value.asText());continue;}
            const auto& ref=row[i<3?i:i-1];
            if(ref.isNull())assert(v.kind==VbaValue::Kind::Null);
            else if(i==1||i==2||i==4)assert(v.asText()==ref.toString().toStdString());
            else if(i==10)assert(v.truthy()==ref.toBool());
            else assert(v.asNumber()==ref.toDouble());
        }
        first->member("MoveNext",{});
    }
    assert(seen.size()==expected.size());first->member("MoveFirst",{});
    param->assign("Value",VbaValue{});
    auto second=def->member("OpenRecordset",{VbaValue::integer(4)}).object;
    assert(!second->member("EOF",{}).truthy()&&second->item("EANOP").kind==VbaValue::Kind::Null);
    assert(first->item("EANOP").asText()==value.asText()); // independent open result
    second->member("Close",{});first->member("Close",{});verifyMetadata();
    assert(check.exec("PRAGMA main.table_info(tblArtikel)"));bool original=false;
    while(check.next()){assert(check.value(1).toString()!="EANOP");original|=check.value(1).toString()=="OPEAN";}
    assert(original);check.finish();
    // Alter only the disposable native copy, then restore it. A new physical
    // column with the former missing name invalidates the parameter evidence.
    assert(check.exec("SAVEPOINT missing_projection_evidence"));
    assert(check.exec("ALTER TABLE tblArtikel ADD COLUMN EANOP TEXT"));
    int stale=0,staleExecution=0;
    try{(void)param->member("Value",{});}catch(const VbaRuntimeError& error){stale=error.number;}
    try{(void)def->member("OpenRecordset",{VbaValue::integer(4)});}catch(const VbaRuntimeError& error){staleExecution=error.number;}
    assert(stale==3420&&staleExecution==3251);
    assert(check.exec("ROLLBACK TO missing_projection_evidence")&&check.exec("RELEASE missing_projection_evidence"));
    verifyMetadata();
    std::cout<<"Original qryArtikel: explicit Text parameter, all "<<seen.size()<<" physical rows, Null and independent read-only results; original DAO metadata retained, stale evidence refused\n";
}
void verifyOriginalMissingSavedProjection(QSqlDatabase db) {
    using namespace linaccess;
    auto database=makeDaoDatabase(db);
    auto def=database->member("QueryDefs",{VbaValue::string("~sq_fufrm_qry_AbmeldeJournal")}).object;
    auto inner=database->member("QueryDefs",{VbaValue::string("qry_tblAbmeldeJournal")}).object;
    const auto source=def->member("SQL",{}).asText(),innerSource=inner->member("SQL",{}).asText();
    auto parameter=def->member("Parameters",{VbaValue::string("[qry_tblAbmeldeJournal].[AnmeldeID]")}).object;
    assert(parameter->member("Type",{}).asNumber()==10);
    auto field=def->member("Fields",{VbaValue::string("AnmeldeID")}).object;
    assert(field->member("Type",{}).asNumber()==9&&field->member("SourceField",{}).asText().empty()&&
           field->member("SourceTable",{}).asText().empty());
    int missing=0;try{(void)def->member("OpenRecordset",{VbaValue::integer(4)});}catch(const VbaRuntimeError& error){missing=error.number;}
    assert(missing==3061);
    const QStringList labels{"JournalID","AnmeldeID","PersonalNr","Bediener","Zeitpunkt","Zeit","Status"};
    QSqlQuery check(db);QMap<qlonglong,QVariantList> expected;
    assert(check.exec("SELECT JournalID,PersonalNr,Bediener,Zeitpunkt,Zeit,Status FROM tblAnmeldeJournal WHERE Status='abgemeldet'"));
    while(check.next()) {
        QVariantList row;for(int i=0;i<6;++i)row.append(check.value(i));
        const auto key=row.front().toLongLong();assert(!expected.contains(key));expected.insert(key,row);
    }
    assert(!check.lastError().isValid()&&expected.size()==65);check.finish();
    const auto value=VbaValue::string("LA_Test 'Ö'");
    parameter->assign("Value",value);
    auto cursor=def->member("OpenRecordset",{VbaValue::integer(2)}).object;
    assert(!cursor->member("Updatable",{}).truthy());
    const auto fields=cursor->member("Fields",{}).object;
    assert(fields->member("Count",{}).asNumber()==labels.size());
    for(int i=0;i<labels.size();++i)
        assert(fields->member("Item",{VbaValue::integer(i)}).object->member("Name",{}).asText()==labels[i].toStdString());
    QSet<qlonglong> seen;
    while(!cursor->member("EOF",{}).truthy()) {
        const auto key=static_cast<qlonglong>(cursor->item("JournalID").asNumber());
        assert(expected.contains(key)&&!seen.contains(key));seen.insert(key);
        for(int i=0;i<labels.size();++i) {
            const auto v=cursor->item(labels[i].toStdString());
            if(i==1){assert(v.kind==VbaValue::Kind::Text&&v.asText()==value.asText());continue;}
            const auto& ref=expected[key][i==0?0:i-1];
            if(ref.isNull())assert(v.kind==VbaValue::Kind::Null);
            else if(i==0||i==2)assert(v.asNumber()==ref.toDouble());
            else if(i==4) {
                const auto date=qtFieldValue(ref,"DATETIME");
                assert(v.kind==date.kind&&v.kind==VbaValue::Kind::Date&&v.asNumber()==date.asNumber());
            }else assert(v.asText()==ref.toString().toStdString());
        }
        cursor->member("MoveNext",{});
    }
    assert(seen.size()==expected.size());cursor->member("MoveFirst",{});
    parameter->assign("Value",VbaValue{});
    auto second=def->member("OpenRecordset",{VbaValue::integer(4)}).object;
    assert(!second->member("EOF",{}).truthy()&&second->item("AnmeldeID").kind==VbaValue::Kind::Null);
    assert(cursor->item("AnmeldeID").asText()==value.asText());
    second->member("Close",{});cursor->member("Close",{});
    assert(def->member("SQL",{}).asText()==source&&inner->member("SQL",{}).asText()==innerSource);
    assert(field->member("Type",{}).asNumber()==9);
    // A native relation with the inner query's name is not an allowed
    // substitute, even if a registered TEMP query view still exists.
    assert(check.exec("SAVEPOINT missing_saved_projection_shadow"));
    assert(check.exec("CREATE TABLE main.[qry_tblAbmeldeJournal](JournalID INTEGER,AnmeldeID TEXT)"));
    int stale=0,staleExecution=0;
    try{(void)parameter->member("Value",{});}catch(const VbaRuntimeError& error){stale=error.number;}
    try{(void)def->member("OpenRecordset",{VbaValue::integer(4)});}catch(const VbaRuntimeError& error){staleExecution=error.number;}
    assert(stale==3420&&staleExecution==3251);
    assert(check.exec("ROLLBACK TO missing_saved_projection_shadow")&&check.exec("RELEASE missing_saved_projection_shadow"));
    assert(def->member("SQL",{}).asText()==source&&inner->member("SQL",{}).asText()==innerSource);
    std::cout<<"Original saved logout projection: explicit Text parameter, all "<<seen.size()<<" matching rows, dates and source predicate retained; stale shadow refused\n";
}
void verifyOriginalCompoundMissingProjection(QSqlDatabase db) {
    using namespace linaccess;
    auto database=makeDaoDatabase(db);
    const auto name=VbaValue::string("~sq_cfrm_Arbeitszeiterfassung~sq_cufrm_qry_AbmeldeJournal");
    auto def=database->member("QueryDefs",{name}).object;
    const auto source=def->member("SQL",{}).asText();
    const auto shape=directMissingProjectionFilter(QString::fromStdString(source));
    assert(shape&&shape->parameter=="__AnmeldeID"&&shape->missing=="AnmeldeID"&&
           shape->projection.relation=="qry_tblAbmeldeJournal"&&shape->projection.columns.size()==7);
    auto changed=QString::fromStdString(source);changed.replace("DISTINCTROW","DISTINCT");
    assert(!directMissingProjectionFilter(changed));
    changed=QString::fromStdString(source);changed.replace("WHERE (","WHERE NOT (");
    assert(!directMissingProjectionFilter(changed));
    auto parameters=def->member("Parameters",{}).object;
    assert(parameters->member("Count",{}).asNumber()==2);
    auto explicitParam=parameters->item("__AnmeldeID").object;
    auto missingParam=parameters->item("[qry_tblAbmeldeJournal].[AnmeldeID]").object;
    assert(explicitParam->member("Type",{}).asNumber()==10&&missingParam->member("Type",{}).asNumber()==10);
    auto field=def->member("Fields",{VbaValue::string("AnmeldeID")}).object;
    const auto fieldSize=field->member("Size",{}).asNumber();
    assert(fieldSize==101&&field->member("Type",{}).asNumber()==9&&field->member("SourceField",{}).asText().empty()&&
           field->member("SourceTable",{}).asText().empty());
    const auto refusal=[&](const std::shared_ptr<VbaObject>& query){
        int error=0;try{(void)query->member("OpenRecordset",{VbaValue::integer(4)});}catch(const VbaRuntimeError& failure){error=failure.number;}
        return error;
    };
    const auto value=VbaValue::string("LA_Test 'Ö'");
    explicitParam->assign("Value",value);
    assert(refusal(def)==3061); // the independently missing field is not inferred
    auto independentDatabase=makeDaoDatabase(db);
    auto onlyMissing=independentDatabase->member("QueryDefs",{name}).object;
    assert(onlyMissing!=def);
    onlyMissing->member("Parameters",{VbaValue::string("[qry_tblAbmeldeJournal].[AnmeldeID]")}).object->assign("Value",value);
    assert(refusal(onlyMissing)==3061);onlyMissing->member("Close",{});
    missingParam->assign("Value",value);
    QSqlQuery check(db);QMap<qlonglong,QVariantList> expected;
    assert(check.exec("SELECT JournalID,PersonalNr,Bediener,Zeitpunkt,Zeit,Status FROM tblAnmeldeJournal WHERE Status='abgemeldet'"));
    while(check.next()) {
        QVariantList row;for(int i=0;i<6;++i)row.append(check.value(i));
        const auto key=row.front().toLongLong();assert(!expected.contains(key));expected.insert(key,row);
    }
    assert(!check.lastError().isValid()&&expected.size()==65);check.finish();
    const QStringList labels{"JournalID","AnmeldeID","PersonalNr","Bediener","Zeitpunkt","Zeit","Status"};
    auto cursor=def->member("OpenRecordset",{VbaValue::integer(2)}).object;
    assert(!cursor->member("Updatable",{}).truthy());
    const auto fields=cursor->member("Fields",{}).object;
    assert(fields->member("Count",{}).asNumber()==labels.size());
    for(int i=0;i<labels.size();++i)
        assert(fields->member("Item",{VbaValue::integer(i)}).object->member("Name",{}).asText()==labels[i].toStdString());
    QSet<qlonglong> seen;
    while(!cursor->member("EOF",{}).truthy()) {
        const auto key=static_cast<qlonglong>(cursor->item("JournalID").asNumber());
        assert(expected.contains(key)&&!seen.contains(key));seen.insert(key);
        for(int i=0;i<labels.size();++i) {
            const auto v=cursor->item(labels[i].toStdString());
            if(i==1){assert(v.kind==VbaValue::Kind::Text&&v.asText()==value.asText());continue;}
            const auto& ref=expected[key][i==0?0:i-1];
            if(ref.isNull())assert(v.kind==VbaValue::Kind::Null);
            else if(i==0||i==2)assert(v.asNumber()==ref.toDouble());
            else if(i==4) {
                const auto date=qtFieldValue(ref,"DATETIME");
                assert(v.kind==date.kind&&v.kind==VbaValue::Kind::Date&&v.asNumber()==date.asNumber());
            }else assert(v.asText()==ref.toString().toStdString());
        }
        cursor->member("MoveNext",{});
    }
    assert(seen.size()==expected.size());cursor->member("MoveFirst",{});
    const auto empty=[&]{
        auto other=def->member("OpenRecordset",{VbaValue::integer(4)}).object;
        assert(other->member("EOF",{}).truthy());other->member("Close",{});
    };
    explicitParam->assign("Value",VbaValue::string("LA_no_match"));empty();
    explicitParam->assign("Value",VbaValue{});empty();
    missingParam->assign("Value",VbaValue{});empty();
    assert(cursor->item("AnmeldeID").asText()==value.asText());
    cursor->member("Close",{});
    assert(def->member("SQL",{}).asText()==source&&field->member("Type",{}).asNumber()==9&&
           field->member("Size",{}).asNumber()==fieldSize);
    assert(check.exec("SAVEPOINT compound_missing_projection_shadow"));
    assert(check.exec("CREATE TABLE main.[qry_tblAbmeldeJournal](JournalID INTEGER,AnmeldeID TEXT)"));
    int stale=0;try{(void)missingParam->member("Value",{});}catch(const VbaRuntimeError& error){stale=error.number;}
    assert(stale==3420&&refusal(def)==3251&&explicitParam->member("Value",{}).kind==VbaValue::Kind::Null);
    assert(check.exec("ROLLBACK TO compound_missing_projection_shadow")&&check.exec("RELEASE compound_missing_projection_shadow"));
    std::cout<<"Original compound logout projection: explicit VALUE and missing Text bound independently, all "<<seen.size()<<" matching rows, mismatch and Null produce no rows; stale shadow refused\n";
}
void verifyOriginalDirectFormParameter(QSqlDatabase db,AccessFormPreview* liveForm=nullptr) {
    using namespace linaccess;
    // QueryDef uses the exact original SQL and exported parameter identity;
    // independently compare its result against the physical original rows.
    const auto articleDigest=[&] {
        QCryptographicHash hash(QCryptographicHash::Sha256);QSqlQuery check(db);
        assert(check.exec("SELECT rowid,* FROM tblArtikel ORDER BY rowid"));
        while(check.next()) {QByteArray bytes;QDataStream stream(&bytes,QIODevice::WriteOnly);stream<<qint32(check.record().count());for(int i=0;i<check.record().count();++i)stream<<check.value(i);assert(stream.status()==QDataStream::Ok);hash.addData(bytes);}
        assert(!check.lastError().isValid());return hash.result();
    };
    const auto before=articleDigest();
    // In addition to explicit DAO parameter overrides, bind the exact live
    // original unbound controls and let saved QueryDefs resolve Forms! values.
    std::shared_ptr<VbaObject> controls;
    QMap<QString,std::pair<std::shared_ptr<VbaObject>,VbaValue>> previous;
    if(liveForm)controls=makePreviewFormObject(*liveForm)->member("Controls",{}).object;
    const auto supply=[&](const std::shared_ptr<VbaObject>& parameter,const QString& controlName,const QString& value) {
        if(!liveForm){parameter->assign("Value",VbaValue::string(value.toStdString()));return;}
        auto control=controls->member("Item",{VbaValue::string(controlName.toStdString())}).object;
        assert(control->member("ControlSource",{}).asText().empty());
        if(!previous.contains(controlName))previous.insert(controlName,{control,control->member("Value",{})});
        // Use the ordinary live form Value assignment, never an explicit
        // DAO value override or the SQL text of a replacement query.
        control->assign("Value",VbaValue::string(value.toStdString()));
        assert(control->member("Value",{}).asText()==value.toStdString());
    };
    const auto compareRecoveredLive=[&](const std::string& sql,int expectedCount){
        if(!liveForm)return;
        const auto source=QString::fromStdString(sql);const auto visual=nativeQueryDesignFromSql(db,source);assert(visual);
        const auto original=executeAccessQueryPlan(db,compileAccessQuery(source),{}),recovered=executeAccessQueryPlan(db,compileAccessQuery(visual->sql),{});
        assert(expectedCount>0&&original.rows.size()==expectedCount&&original.columns==recovered.columns&&original.columnTypes==recovered.columnTypes&&original.rows.size()==recovered.rows.size());
        const auto digest=[](const auto& rows){QList<QByteArray> values;for(const auto& row:rows){QByteArray bytes;QDataStream stream(&bytes,QIODevice::WriteOnly);stream<<row;values.append(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256));}std::sort(values.begin(),values.end());return values;};
        assert(digest(original.rows)==digest(recovered.rows));
        std::cout<<"Original live form query recovered: "<<expectedCount<<" exact typed rows matched\n";
    };
    auto database=makeDaoDatabase(db);
    auto def=database->member("QueryDefs",{VbaValue::string("qry tblArtikel fuer Kassa")}).object;
    const auto originalSql=def->member("SQL",{}).asText();
    auto parameter=def->member("Parameters",{VbaValue::string("[formulare]![frmRegistrierkasse]![Andere]")}).object;
    assert(parameter->member("Type",{}).asNumber()==10);
    auto inherited=database->member("QueryDefs",{VbaValue::string("~sq_fufrm_qry tblArtikel fuer Kassa")}).object;
    const auto inheritedSql=inherited->member("SQL",{}).asText();
    auto inheritedParameter=inherited->member("Parameters",{VbaValue::string("[formulare]![frmRegistrierkasse]![Andere]")}).object;
    const QStringList projected{"ArtikelNr","EinhVKGeb","GebOpt","NegBuch"};
    QSqlQuery q(db);QStringList values;
    for(const auto& column:QStringList{"EAN","GebEAN"}) {
        assert(q.exec("SELECT ["+column+"] FROM tblArtikel WHERE ["+column+"] IS NOT NULL AND ["+column+"]<>'' ORDER BY ArtikelNr LIMIT 1")&&q.next());
        values.append(q.value(0).toString());q.finish();
    }
    int tested=0;
    for(const auto& value:values) {
        QMap<qlonglong,int> expected,actual;
        QMap<qlonglong,QStringList> directRows,inheritedRows;
        assert(q.prepare("SELECT ArtikelNr,CASE WHEN :v=EAN THEN 0 WHEN :v=GebEAN THEN -1 ELSE 0 END FROM tblArtikel WHERE EAN=:v OR GebEAN=:v OR OPEAN=:v"));
        q.bindValue(":v",value);assert(q.exec());while(q.next())expected.insert(q.value(0).toLongLong(),q.value(1).toInt());q.finish();
        assert(!expected.isEmpty());
        supply(parameter,"Andere",value);
        compareRecoveredLive(originalSql,expected.size());
        auto rs=def->member("OpenRecordset",{VbaValue::integer(4)}).object;
        while(!rs->member("EOF",{}).truthy()) {
            const auto key=static_cast<qlonglong>(rs->item("ArtikelNr").asNumber());
            actual.insert(key,static_cast<int>(rs->item("GebOpt").asNumber()));
            QStringList row;for(const auto& field:projected) {const auto v=rs->item(field.toStdString());row.append(QString::number(static_cast<int>(v.kind))+":"+(v.kind==VbaValue::Kind::Null?QString{}:QString::fromStdString(v.asText())));}
            directRows.insert(key,row);
            rs->member("MoveNext",{});
        }
        rs->member("Close",{});assert(actual==expected);
        supply(inheritedParameter,"Andere",value);
        auto projectedRs=inherited->member("OpenRecordset",{VbaValue::integer(4)}).object;
        auto fields=projectedRs->member("Fields",{}).object;
        assert(fields->member("Count",{}).asNumber()==projected.size());
        for(int i=0;i<projected.size();++i)assert(fields->member("Item",{VbaValue::integer(i)}).object->member("Name",{}).asText()==projected[i].toStdString());
        while(!projectedRs->member("EOF",{}).truthy()) {
            const auto key=static_cast<qlonglong>(projectedRs->item("ArtikelNr").asNumber());
            QStringList row;for(const auto& field:projected) {const auto v=projectedRs->item(field.toStdString());row.append(QString::number(static_cast<int>(v.kind))+":"+(v.kind==VbaValue::Kind::Null?QString{}:QString::fromStdString(v.asText())));}
            inheritedRows.insert(key,row);projectedRs->member("MoveNext",{});
        }
        projectedRs->member("Close",{});assert(inheritedRows==directRows);++tested;
    }
    assert(def->member("SQL",{}).asText()==originalSql&&inherited->member("SQL",{}).asText()==inheritedSql&&articleDigest()==before);def->member("Close",{});inherited->member("Close",{});
    if(!liveForm)std::cout<<"Original direct DAO form parameter: "<<tested<<" actual article result sets and GebOpt matched; original SQL unchanged\n";
    if(!liveForm)std::cout<<"Original inherited DAO form parameter: "<<tested<<" actual projected article result sets, four typed fields and original SQL matched\n";

    // Original grouped cash-flow button query and grouped saved projection.
    // Compare both to physical join/group output, without inventing button
    // values or altering the original query definitions.
    auto button=database->member("QueryDefs",{VbaValue::string("tblSchaltflaecheGeldflussBuchung")}).object;
    auto buttonChild=database->member("QueryDefs",{VbaValue::string("~sq_fufrm_tblSF_GF")}).object;
    const auto buttonSql=button->member("SQL",{}).asText(),buttonChildSql=buttonChild->member("SQL",{}).asText();
    auto buttonParam=button->member("Parameters",{VbaValue::string("[formulare]![frmRegistrierkasse]![SFGF]")}).object;
    auto buttonChildParam=buttonChild->member("Parameters",{VbaValue::string("[formulare]![frmRegistrierkasse]![SFGF]")}).object;
    const QStringList buttonFields{"SchaltflaecheNr","ArtikelNr","EAN","Bezeichnung","NegBuch"};
    QStringList buttonValues;
    assert(q.exec("SELECT DISTINCT s.SchaltflaecheNr FROM tblSchaltflaecheArtikel s INNER JOIN tblArtikel a ON a.ArtikelNr=s.ArtikelNr WHERE s.SchaltflaecheNr IS NOT NULL ORDER BY s.SchaltflaecheNr LIMIT 2"));
    while(q.next())buttonValues.append(q.value(0).toString());q.finish();assert(buttonValues.size()==2);
    int groupedSets=0;
    for(const auto& value:buttonValues) {
        QSet<QStringList> physical;
        assert(q.prepare("SELECT s.SchaltflaecheNr,a.ArtikelNr,a.EAN,a.Bezeichnung,a.NegBuch FROM tblSchaltflaecheArtikel s INNER JOIN tblArtikel a ON a.ArtikelNr=s.ArtikelNr WHERE s.SchaltflaecheNr=:v GROUP BY s.SchaltflaecheNr,a.ArtikelNr,a.EAN,a.Bezeichnung,a.NegBuch"));
        q.bindValue(":v",value);assert(q.exec());
        while(q.next()) {
            QStringList row;
            for(int i=0;i<5;++i) {
                const auto v=q.value(i);
                row.append(v.isNull()?"N":i==4?"B:"+QString::number(v.toBool()?1:0):"V:"+v.toString());
            }
            physical.insert(row);
        }
        q.finish();assert(!physical.isEmpty());
        for(const auto& pair:std::array<std::pair<std::shared_ptr<VbaObject>,std::shared_ptr<VbaObject>>,2>{{{button,buttonParam},{buttonChild,buttonChildParam}}}) {
            supply(pair.second,"SFGF",value);
            if(pair.first==button)compareRecoveredLive(buttonSql,physical.size());
            auto rs=pair.first->member("OpenRecordset",{VbaValue::integer(4)}).object;
            auto fields=rs->member("Fields",{}).object;assert(fields->member("Count",{}).asNumber()==buttonFields.size());
            for(int i=0;i<buttonFields.size();++i)assert(fields->member("Item",{VbaValue::integer(i)}).object->member("Name",{}).asText()==buttonFields[i].toStdString());
            QSet<QStringList> actual;int actualCount=0;
            while(!rs->member("EOF",{}).truthy()) {
                QStringList row;
                for(int i=0;i<5;++i) {
                    const auto v=rs->item(buttonFields[i].toStdString());
                    row.append(v.kind==VbaValue::Kind::Null?"N":i==4?"B:"+QString::number(v.truthy()?1:0):"V:"+QString::fromStdString(v.asText()));
                }
                actual.insert(row);++actualCount;rs->member("MoveNext",{});
            }
            rs->member("Close",{});assert(actual==physical&&actualCount==physical.size());
        }
        ++groupedSets;
    }
    assert(button->member("SQL",{}).asText()==buttonSql&&buttonChild->member("SQL",{}).asText()==buttonChildSql&&articleDigest()==before);
    button->member("Close",{});buttonChild->member("Close",{});
    if(!liveForm)std::cout<<"Original grouped DAO form parameter: "<<groupedSets<<" actual button group result sets, five fields and original SQL matched\n";

    // Original open-item/EAN lookup. An independent physical join proves
    // the set of invoice identifiers; retain multiplicity when comparing the
    // original detailed parent with its two-field child projection.
    auto op=database->member("QueryDefs",{VbaValue::string("qryOPEAN")}).object;
    auto opChild=database->member("QueryDefs",{VbaValue::string("~sq_cfrmOPEAN~sq_cKombinationsfeld20")}).object;
    const auto opSql=op->member("SQL",{}).asText(),opChildSql=opChild->member("SQL",{}).asText();
    auto opParam=op->member("Parameters",{VbaValue::string("[formulare]![frmRegistrierkasse]![OPEANTmp]")}).object;
    auto opChildParam=opChild->member("Parameters",{VbaValue::string("[formulare]![frmRegistrierkasse]![OPEANTmp]")}).object;
    const QString joins=" FROM tblOP o INNER JOIN tblRechnungenDetails d ON d.ReNr=o.ReNr INNER JOIN tblPersonal p ON p.PersonalNr=o.PersonalNr INNER JOIN tblBuchungstyp b ON b.BuTyp_ID=o.BuTyp INNER JOIN tblAdressen a ON a.AdressenID_P=o.Adressen_ID INNER JOIN tblArtikel t ON t.ArtikelNr=d.ArtikelNr";
    QStringList opValues;
    assert(q.exec("SELECT DISTINCT o.OPgenEAN"+joins+" WHERE o.offen=-1 AND o.OPgenEAN IS NOT NULL AND o.OPgenEAN<>'' ORDER BY o.OPgenEAN LIMIT 2"));
    while(q.next())opValues.append(q.value(0).toString());q.finish();assert(opValues.size()==2);
    int opSets=0;
    for(const auto& value:opValues) {
        QSet<QStringList> physical;
        assert(q.prepare("SELECT DISTINCT o.OP_ID,o.OPgenEAN"+joins+" WHERE o.offen=-1 AND o.OPgenEAN=:v"));q.bindValue(":v",value);assert(q.exec());
        while(q.next())physical.insert({q.value(0).toString(),q.value(1).toString()});q.finish();assert(!physical.isEmpty());
        QMap<QStringList,int> parentRows,childRows;
        for(const auto& pair:std::array<std::pair<std::shared_ptr<VbaObject>,std::shared_ptr<VbaObject>>,2>{{{op,opParam},{opChild,opChildParam}}}) {
            supply(pair.second,"OPEANTmp",value);
            if(liveForm&&pair.first==op){
                // The original computed name/address groups are functions
                // of their explicitly grouped physical inputs. Count the
                // entire physical grouping independently before comparing
                // the visual reconstruction under the genuine live input.
                QSqlQuery count(db);
                const QString groups=" GROUP BY o.OP_ID,o.OPgenEAN,o.PersonalNr,o.Datum,o.Adressen_ID,a.Anrede,a.Titel,a.StraßeNr,a.Land,o.BuTyp,b.Art,o.ReNr,d.ArtikelNr,d.Bezeichnung,d.Preis,d.Menge,d.Summe,o.Summe,o.offen,t.STGNr,a.Vorname,a.NachName,a.PLZ,a.Ort,p.Vorname,p.Nachname";
                assert(count.prepare("SELECT count(*) FROM (SELECT 1"+joins+" WHERE o.offen=-1 AND o.OPgenEAN=:v"+groups+")"));
                count.bindValue(":v",value);assert(count.exec()&&count.next());const auto expected=count.value(0).toInt();count.finish();assert(expected>0);
                compareRecoveredLive(opSql,expected);
                std::cout<<"Original open-item query recovered: "<<expected<<" exact typed rows matched\n";
            }
            auto rs=pair.first->member("OpenRecordset",{VbaValue::integer(4)}).object;
            auto& destination=pair.first==op?parentRows:childRows;
            if(pair.first==opChild) {
                auto fields=rs->member("Fields",{}).object;assert(fields->member("Count",{}).asNumber()==2);
                assert(fields->member("Item",{VbaValue::integer(0)}).object->member("Name",{}).asText()=="OP_ID");
                assert(fields->member("Item",{VbaValue::integer(1)}).object->member("Name",{}).asText()=="OPgenEAN");
            }
            while(!rs->member("EOF",{}).truthy()) {
                const QStringList row{QString::fromStdString(rs->item("OP_ID").asText()),QString::fromStdString(rs->item("OPgenEAN").asText())};
                assert(physical.contains(row));++destination[row];rs->member("MoveNext",{});
            }
            rs->member("Close",{});
        }
        assert(parentRows==childRows&&parentRows.size()==physical.size());++opSets;
    }
    assert(op->member("SQL",{}).asText()==opSql&&opChild->member("SQL",{}).asText()==opChildSql&&articleDigest()==before);
    op->member("Close",{});opChild->member("Close",{});
    if(!liveForm)std::cout<<"Original open-item DAO form parameter: "<<opSets<<" actual EAN result sets, projected multiplicity and original SQL matched\n";
    if(liveForm) {
        assert(previous.size()==3);
        for(auto it=previous.cbegin();it!=previous.cend();++it)it.value().first->assign("Value",it.value().second);
        assert(articleDigest()==before);
        std::cout<<"Original live Kassa form inputs: article="<<tested<<", button="<<groupedSets<<", open-item="<<opSets<<" actual parent/child witness sets; six saved queries and original SQL verified\n";
    }

}

void verifyOriginalTableDefaultInventory(QSqlDatabase,const QString&);
// Exact original Kassa closeout opening, linked sums and coin normalization.
// This does not execute the final posting/receipt handler.
void verifyOriginalCoinList(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);const auto bytes=[&](const QString& kind,const QString& name){assert(q.prepare("SELECT source_bytes FROM _la_access_artifacts WHERE kind=? AND name=?"));q.addBindValue(kind);q.addBindValue(name);assert(q.exec()&&q.next());const auto source=q.value(0).toByteArray();assert(!q.next());q.finish();return source;};
    const auto countCoins=[&]{assert(q.exec("SELECT count(*) FROM [tblMünzliste]")&&q.next());const auto rows=q.value(0).toInt();q.finish();return rows;};
    const auto coinJournalDigest=[&]{QCryptographicHash hash(QCryptographicHash::Sha256);assert(q.exec("SELECT rowid,* FROM [tblMünzlisteJournal] ORDER BY rowid"));while(q.next()){QByteArray data;QDataStream stream(&data,QIODevice::WriteOnly);for(int i=0;i<q.record().count();++i)stream<<q.value(i);assert(stream.status()==QDataStream::Ok);hash.addData(data);}assert(!q.lastError().isValid());q.finish();return hash.result();};
    const auto cashBefore=cashRowDigest(db),journalBefore=coinJournalDigest();assert(countCoins()==0);assert(db.transaction());
    {
        QMainWindow window;auto* toolbar=window.addToolBar("Project");toolbar->addAction("Test command");window.show();
        QPointer<AccessFormPreview> parent=new AccessFormPreview("Tagesende oder Ende",bytes("form","Tagesende oder Ende"),bytes("vba","Form_Tagesende oder Ende"),db,&window);
        parent->show();QApplication::setActiveWindow(parent);QApplication::processEvents();auto root=makePreviewFormObject(*parent);
        // Supply synthetic session context to the original unbound preceding
        // dialog without entering a credential or modifying original source.
        root->assignItem("BedienerTmp",VbaValue::longInteger(1));root->assignItem("BedienerNameTmp",VbaValue::string("LA-TEST-322"));root->assignItem("AdressenNr",VbaValue::longInteger(99));root->assignItem("BuTypTmp",VbaValue::longInteger(15));root->assignItem("nextReNr",VbaValue::longInteger(900001));root->assignItem("AnmeldeIDTMP",VbaValue::longInteger(1));
        std::vector<VbaValue> args;const auto opened=parent->executeProcedure("SF_Tagesabschluss_Münzliste_öffnen_Click",args);assert(opened.status==VbaExecutionStatus::Completed);
        QPointer<AccessFormPreview> actual;for(auto* top:QApplication::topLevelWidgets())if(auto* f=dynamic_cast<AccessFormPreview*>(top);f&&f->documentName()=="Münzliste"){assert(!actual);actual=f;}
        assert(actual&&actual->hasDataSource());root.reset();for(const auto* event:{"OnOpen","OnCurrent"}){const auto status=actual->eventResult(event);assert(status&&status->status==VbaExecutionStatus::Completed);}
        const QStringList children{"ufrm_qryRechnungen_Bar","ufrm_qryRechnungen_nurGeldfluss","ufrm_qryRechnungen_U_EK","ufrm_qryRechnungen_U_oGeldfl","ufrmqryRechnungenUmsatzohneGflTAbschl"};
        QString label;QVector<AccessQueryResult> sourceRows;
        for(const auto& child:children) {const auto layout=parseAccessFormLayout(decodeVbaSource(bytes("form",child)));auto result=executeAccessQueryPlan(db,compileAccessQuery(layout.recordSource),{});if(label.isEmpty()){const auto index=result.columns.indexOf("Datum");assert(index>=0&&!result.rows.isEmpty());label=result.rows.first()[index].toString();}sourceRows.append(std::move(result));}
        assert(QRegularExpression("^[0-9]{2}\\.[0-9]{2}\\.[0-9]{4}$").match(label).hasMatch());
        auto coinRoot=makePreviewFormObject(*actual);
        // Original form is empty, but its physical DAO field declarations
        // still have their exact source identity and metadata.
        auto liveFields=coinRoot->member("Recordset",{}).object->member("Fields",{}).object;
        auto coinClone=coinRoot->member("RecordsetClone",{}).object;
        auto schema=makeDaoDatabase(db)->member("TableDefs",{VbaValue::string("tblMünzliste")}).object->member("Fields",{}).object;
        assert(liveFields->member("Count",{}).asNumber()==schema->member("Count",{}).asNumber());
        for(const char* name:{"ISTGeld","Bediener","MüLiID"}) {
            auto field=liveFields->member("Item",{VbaValue::string(name)}).object;
            auto independent=coinClone->member("Fields",{VbaValue::string(name)}).object;
            auto expected=schema->member("Item",{VbaValue::string(name)}).object;
            assert(field->member("SourceTable",{}).asText()=="tblMünzliste"&&field->member("SourceField",{}).asText()==name);
            for(const char* property:{"Type","Size","Required"})assert(field->member(property,{}).asNumber()==expected->member(property,{}).asNumber());
            assert(field->member("DefaultValue",{}).asText()==expected->member("DefaultValue",{}).asText());
            assert(independent->member("SourceField",{}).asText()==name&&!field->member("DataUpdatable",{}).truthy());
        }
        liveFields.reset();coinClone.reset();schema.reset();
        QApplication::setActiveWindow(actual);auto* date=actual->findChild<QLineEdit*>("access-control-Tagesdatum");auto* next=actual->findChild<QLineEdit*>("access-control-1 Euro");assert(date&&next);
        date->setFocus();date->selectAll();QTest::keyClicks(date,label);next->setFocus();QApplication::processEvents();const auto after=actual->eventResult("control:Tagesdatum:AfterUpdate");assert(after&&after->status==VbaExecutionStatus::Completed);
        int exact=0;for(int j=0;j<children.size();++j){const auto& data=sourceRows[j];const int i=data.columns.indexOf("Datum");assert(i>=0);int match=-1;for(int n=0;n<data.rows.size();++n)if(data.rows[n][i].toString()==label){assert(match<0);match=n;}assert(match>=0);
            auto control=coinRoot->objectMember(children[j].toStdString(),{}).object;auto childForm=control->member("Form",{}).object;auto record=childForm->member("Recordset",{}).object;
            assert(record->item("Datum").asText()==label.toStdString());for(int c=0;c<data.columns.size();++c)if(c!=i){const auto expected=qtFieldValue(data.rows[match][c],data.columnTypes.value(c));const auto got=record->item(data.columns[c].toStdString());assert(got.kind==expected.kind&&got.kind==VbaValue::Kind::Currency&&got.currencyUnits==expected.currencyUnits);}++exact;}
        assert(exact==5);coinRoot->assignItem("Tagesdatum",VbaValue{});for(const auto& child:children)assert(coinRoot->objectMember(child.toStdString(),{}).object->member("Form",{}).object->member("Recordset",{}).object->member("EOF",{}).truthy());
        const QStringList coins{"1 cent","2 cent","5 cent","10 cent","20 cent","50 cent","1 Euro","2 Euro","5 Euro","10 Euro","20 Euro","50 Euro","100 Euro","200 Euro","500 Euro"};
        for(const auto& coin:coins)coinRoot->assignItem(coin.toStdString(),VbaValue{});coinRoot->assignItem("2 Euro",VbaValue::longInteger(3));coinRoot->assignItem("50 cent",VbaValue::longInteger(2));
        auto app=makePreviewApplicationObject(*actual);(void)app->member("Eval",{VbaValue::string("set_Stk_Münzliste_zwingend_auf_Null_wenn_leer()")});
        for(const auto& coin:coins)assert(coinRoot->item(coin.toStdString()).asNumber()==(coin=="2 Euro"?3:coin=="50 cent"?2:0));
        assert(coinRoot->item("ISTTmp").asNumber()==7&&countCoins()==0);coinRoot->member("Undo",{});app.reset();coinRoot.reset();assert(actual->close());if(parent)parent->close();QApplication::processEvents();
    }
    assert(db.rollback()&&countCoins()==0&&cashRowDigest(db)==cashBefore&&coinJournalDigest()==journalBefore);
    std::cout<<"Original Kassa closeout: opening, five date-linked sums, cleared date, original coin normalization and total verified; rollback unchanged\n";
}

// Real original report with complete group sidecar and a physical source.
// No printer or original database writes; verify native preview and PDF.
void verifyOriginalCoinReport(QSqlDatabase db) {
    using namespace linaccess;
    QSqlQuery q(db);assert(q.exec("SELECT source_bytes FROM _la_access_artifacts WHERE kind='report' AND name='Münzliste'")&&q.next());const auto bytes=q.value(0).toByteArray();assert(!q.next());q.finish();
    auto layout=parseAccessFormLayout(decodeVbaSource(bytes));assert(layout.recordSource=="tblMünzlisteJournal"&&layout.orderByOnLoad&&layout.orderBy=="tblMünzlisteJournal.MüLiID DESC");
    assert(recoverReportGroupMetadata(layout,db,"Münzliste",bytes));assert(layout.reportGroups.size()==2&&layout.reportGroupSections.size()==4&&layout.reportPageBreaks.size()==1);
    const auto marker=layout.reportPageBreaks.front();const auto bandHeight=layout.sectionHeights.value(marker.section);assert(marker.top==893&&bandHeight==907&&qRound(marker.top/15.0)==qRound(bandHeight/15.0));
    const QString sumFormat="#,##0.00 €;-#,##0.00 €";int sumControls=0;
    for(const auto& control:layout.controls)if(control.controlSource.startsWith("=Sum(")) {assert(control.format==sumFormat);++sumControls;}assert(sumControls==6);
    const auto tableDigest=[&]{QCryptographicHash hash(QCryptographicHash::Sha256);assert(q.exec("SELECT rowid,* FROM [tblMünzlisteJournal] ORDER BY rowid"));while(q.next()){QByteArray data;QDataStream stream(&data,QIODevice::WriteOnly);for(int i=0;i<q.record().count();++i)stream<<q.value(i);assert(stream.status()==QDataStream::Ok);hash.addData(data);}assert(!q.lastError().isValid());q.finish();return hash.result();};
    const auto fullBefore=tableDigest();
    const auto witness=[](const QVariantList& row){QByteArray result;QDataStream data(&result,QIODevice::WriteOnly);for(const auto& v:row)data<<(v.isNull()?QStringLiteral("<Null>"):v.toString());assert(data.status()==QDataStream::Ok);return result;};
    assert(q.exec("SELECT [MüLiID],Tagesdatum,ISTGeld,SOLLGeld,KassaDifferenz FROM [tblMünzlisteJournal] ORDER BY [MüLiID] DESC"));
    QMap<QByteArray,int> expected;QSet<QString> dates;QMap<QString,int> amountTextCount;int rows=0;
    while(q.next()){QVariantList row;for(int i=0;i<5;++i)row.append(q.value(i));++expected[witness(row)];++rows;dates.insert(row[1].toString());for(int i=2;i<5;++i)if(!row[i].isNull())++amountTextCount[qtFieldText(row[i],"CURRENCY_TICKS")];}
    assert(!q.lastError().isValid()&&rows==7&&dates.size()==6);q.finish();const auto before=expected;
    // Independently sum the actual integer ticks in every original inner
    // and outer group, then apply the saved footer display mask.
    for(const auto* groups:{"[MüLiID]","[MüLiID],Tagesdatum"}) {
        assert(q.exec(QString("SELECT SUM(ISTGeld),SUM(SOLLGeld),SUM(KassaDifferenz) FROM [tblMünzlisteJournal] GROUP BY ")+groups));
        while(q.next())for(int i=0;i<3;++i)if(!q.value(i).isNull())++amountTextCount[QString::fromStdString(formatAccessValue(qtFieldValue(q.value(i),"CURRENCY_TICKS"),sumFormat.toStdString(),true).asText()).normalized(QString::NormalizationForm_KC)];
        assert(!q.lastError().isValid());q.finish();
    }
    AccessFormPreview report("Münzliste",bytes,{},db);report.show();QApplication::setActiveWindow(&report);QApplication::processEvents();
    auto* previewPages=report.findChild<QPrintPreviewWidget*>("access-report-pages");
    auto* previewView=report.findChild<QWidget*>("access-report-page-view");
    assert(previewPages&&previewView&&previewView->property("la_page_setup_origin").toString()=="imported_access");
    std::optional<QPageLayout> actualPage;
    const auto observePage=QObject::connect(previewPages,&QPrintPreviewWidget::paintRequested,previewPages,[&](QPrinter* printer){actualPage=printer->pageLayout();});
    previewPages->updatePreview();QObject::disconnect(observePage);assert(actualPage);
    const auto media=actualPage->pageSize().size(QPageSize::Millimeter);const auto margins=actualPage->margins(QPageLayout::Millimeter);
    const auto near=[](double left,double right){return std::abs(left-right)<0.25;};
    assert(actualPage->orientation()==QPageLayout::Portrait&&near(media.width(),210)&&near(media.height(),297)&&near(margins.left(),2552*25.4/1440)&&near(margins.top(),1444*25.4/1440)&&near(margins.right(),1444*25.4/1440)&&near(margins.bottom(),1444*25.4/1440));

    auto root=makePreviewFormObject(report);auto* selector=report.findChild<QComboBox*>("access-record-selector");assert(report.hasDataSource()&&selector&&selector->count()==rows+1);
    qlonglong previous=std::numeric_limits<qlonglong>::max();
    for(int i=1;i<=rows;++i) {
        selector->setCurrentIndex(i);QApplication::processEvents();
        const auto id=root->item("MüLiID").asNumber();assert(id<=previous);previous=static_cast<qlonglong>(id);QVariantList actual{QVariant::fromValue(previous),QString::fromStdString(root->item("Tagesdatum").asText())};
        for(const auto* name:{"ISTGeld","SOLLGeld","KassaDifferenz"}){const auto value=root->item(name);assert(value.kind==VbaValue::Kind::Currency||value.kind==VbaValue::Kind::Null);actual.append(value.kind==VbaValue::Kind::Null?QVariant{}:QVariant::fromValue(static_cast<qlonglong>(value.currencyUnits)));}
        const auto key=witness(actual);assert(expected.value(key)>0);--expected[key];
    }
    for(const auto count:expected)assert(!count);
    QTemporaryDir output;assert(output.isValid());const auto pdf=output.filePath("original-coin-journal.pdf");assert(report.exportReportPdf(pdf)&&QFileInfo(pdf).size()>0);
    QProcess info;info.start("pdfinfo",{pdf});assert(info.waitForFinished(15000)&&info.exitCode()==0);const auto pdfInfo=QString::fromUtf8(info.readAllStandardOutput());assert(QRegularExpression(R"((?m)^Pages:\s+7\s*$)").match(pdfInfo).hasMatch());
    QProcess extract;extract.start("pdftotext",{"-layout",pdf,"-"});assert(extract.waitForFinished(15000)&&extract.exitCode()==0);const auto text=QString::fromUtf8(extract.readAllStandardOutput()).normalized(QString::NormalizationForm_KC);
    int pages=0;for(const auto& page:text.split(QChar(12)))if(!page.trimmed().isEmpty())++pages;assert(pages==7);
    for(const auto& date:dates)assert(text.contains(date));
    int occurrences=0;for(auto it=amountTextCount.cbegin();it!=amountTextCount.cend();++it) {
        const QRegularExpression token("(?<![0-9.,+-])"+QRegularExpression::escape(it.key())+"(?![0-9.,])");
        auto matches=token.globalMatch(text);int actual=0;while(matches.hasNext()){matches.next();++actual;}
        assert(actual>=it.value());occurrences+=it.value();
    }
    assert(amountTextCount.size()==44&&occurrences==51);
    // The global token check alone would miss misplaced or repeated sums.
    // The exact BreakLevel metadata sorts both physical fields descending;
    // each inner group is a single row, the page break is on the outer footer.
    // Independently calculate both group levels in physical SQLite ticks
    // and match each summary band on its expected PDF page.
    QMap<qlonglong,QVariantList> outerTotals;
    QMap<QPair<qlonglong,QString>,QVariantList> innerTotals;
    assert(q.exec("SELECT [MüLiID],SUM(ISTGeld),SUM(SOLLGeld),SUM(KassaDifferenz) FROM [tblMünzlisteJournal] GROUP BY [MüLiID]"));
    while(q.next())outerTotals.insert(q.value(0).toLongLong(),{q.value(1),q.value(2),q.value(3)});
    assert(!q.lastError().isValid());q.finish();
    assert(q.exec("SELECT [MüLiID],Tagesdatum,SUM(ISTGeld),SUM(SOLLGeld),SUM(KassaDifferenz) FROM [tblMünzlisteJournal] GROUP BY [MüLiID],Tagesdatum"));
    while(q.next())innerTotals.insert({q.value(0).toLongLong(),q.value(1).toString()},{q.value(2),q.value(3),q.value(4)});
    assert(!q.lastError().isValid());q.finish();
    struct JournalPage {qlonglong id;QString date;QVariantList amounts;};
    QVector<JournalPage> journal;
    assert(q.exec("SELECT [MüLiID],Tagesdatum,ISTGeld,SOLLGeld,KassaDifferenz FROM [tblMünzlisteJournal] ORDER BY [MüLiID] DESC,Tagesdatum DESC"));
    while(q.next())journal.append({q.value(0).toLongLong(),q.value(1).toString(),{q.value(2),q.value(3),q.value(4)}});
    assert(!q.lastError().isValid());q.finish();
    QStringList pageText;for(const auto& page:text.split(QChar(12)))if(!page.trimmed().isEmpty())pageText.append(page);
    assert(journal.size()==7&&innerTotals.size()==7&&outerTotals.size()==5&&pageText.size()==journal.size());
    const auto formattedSum=[&](const QVariant& value){return QString::fromStdString(formatAccessValue(qtFieldValue(value,"CURRENCY_TICKS"),sumFormat.toStdString(),true).asText()).normalized(QString::NormalizationForm_KC).simplified();};
    int innerBands=0,outerBands=0,bandAmounts=0,detailAmounts=0;
    for(int i=0;i<journal.size();++i) {
        const auto row=journal[i];const auto page=pageText[i];const auto lines=page.split(QChar(10));
        const bool closesOuter=i+1==journal.size()||journal[i+1].id!=row.id;
        QVector<int> anchors;for(int j=0;j<lines.size();++j)if(lines[j].contains("Zusammenfassung für"))anchors.append(j);
        assert(anchors.size()==(closesOuter?2:1));
        assert(lines[anchors[0]].simplified().contains("'Tagesdatum' = "+row.date+" ("));
        if(closesOuter)assert(lines[anchors[1]].simplified().contains("'MüLiID' = "+QString::number(row.id)+" ("));
        const auto verifyBand=[&](int anchor,int stop,const QVariantList& values) {
            assert(values.size()==3);QMap<QString,int> wanted;int amountCount=0;
            for(const auto& value:values)if(!value.isNull()){++wanted[formattedSum(value)];++amountCount;}
            // Poppler can emit the caption and independently positioned
            // currency controls on different text lines for the same footer.
            // Restrict evidence to the exact interval between summary anchors,
            // not a platform-dependent single reconstructed line.
            const auto band=lines.mid(anchor+1,stop-anchor-1).join(QChar(10)).simplified();
            static const QRegularExpression sumCaption(R"((?<![\p{L}\p{N}_])Summe(?![\p{L}\p{N}_]))");
            auto captions=sumCaption.globalMatch(band);int captionCount=0;while(captions.hasNext()){captions.next();++captionCount;}
            const auto currencyCount=band.count(QChar(0x20ac));
            if(captionCount!=1||currencyCount!=amountCount)
                std::cerr<<"Coin report footer structure: page "<<i+1<<", ordinal "<<(anchor==anchors[0]?1:2)<<", captions "<<captionCount<<", currency symbols "<<currencyCount<<", expected "<<amountCount<<"\n";
            assert(captionCount==1&&currencyCount==amountCount);
            for(auto it=wanted.cbegin();it!=wanted.cend();++it) {
                const QRegularExpression token("(?<![0-9.,+-])"+QRegularExpression::escape(it.key())+"(?![0-9.,])");
                auto matches=token.globalMatch(band);int seen=0;while(matches.hasNext()){matches.next();++seen;}
                if(seen!=it.value())std::cerr<<"Coin report footer amount multiplicity: page "<<i+1<<", ordinal "<<(anchor==anchors[0]?1:2)<<", occurrences "<<seen<<", expected "<<it.value()<<"\n";
                assert(seen==it.value());
            }
            bandAmounts+=amountCount;
        };
        verifyBand(anchors[0],closesOuter?anchors[1]:lines.size(),innerTotals.value({row.id,row.date}));++innerBands;
        if(closesOuter){verifyBand(anchors[1],lines.size(),outerTotals.value(row.id));++outerBands;}
        const auto details=lines.mid(0,anchors[0]).join(QChar(10));
        assert(details.contains(row.date));
        QMap<QString,int> detailExpected;
        for(const auto& value:row.amounts)if(!value.isNull())++detailExpected[qtFieldText(value,"CURRENCY_TICKS")];
        for(auto it=detailExpected.cbegin();it!=detailExpected.cend();++it) {
            const QRegularExpression token("(?<![0-9.,+-])"+QRegularExpression::escape(it.key())+"(?![0-9.,])");
            auto matches=token.globalMatch(details);int seen=0;while(matches.hasNext()){matches.next();++seen;}assert(seen>=it.value());detailAmounts+=it.value();
        }
    }
    assert(innerBands==7&&outerBands==5&&detailAmounts==19&&bandAmounts==32);
    std::cout<<"Original Kassa coin journal report: 12 exact footer bands and 32 group amounts on their expected pages; 19 detail amount occurrences verified\n";
    assert(report.close());assert(q.exec("SELECT [MüLiID],Tagesdatum,ISTGeld,SOLLGeld,KassaDifferenz FROM [tblMünzlisteJournal]"));QMap<QByteArray,int> after;while(q.next()){QVariantList row;for(int i=0;i<5;++i)row.append(q.value(i));++after[witness(row)];}assert(!q.lastError().isValid()&&before==after);q.finish();assert(tableDigest()==fullBefore);
    std::cout<<"Original Kassa coin journal report: 7 source rows, 7 PDF pages, 6 date strings and 51 detail/group amount occurrences verified; source unchanged\n";
}

void verifyOriginalImportedTableCopy(QSqlDatabase db) {
    using namespace linaccess;
    // The pinned original Jet4 journal is standalone and has no AutoNumber.
    // The copied table retains exact integer Currency ticks, floating values,
    // short Text capacity, original default and native index identity.
    const QString source="tblMünzlisteJournal",target="LA test coin journal copy";
    QSqlQuery q(db);
    const auto totals=[&](const QString& name){
        assert(q.exec("SELECT COUNT(*),SUM(ISTGeld) FROM ["+name+"]")&&q.next());
        const auto result=qMakePair(q.value(0).toLongLong(),q.value(1).toLongLong());q.finish();return result;
    };
    const auto original=totals(source);assert(original.first==7&&db.transaction());
    assert(copyNativeTable(db,source,target)==target&&totals(target)==original);
    auto database=makeDaoDatabase(db);
    auto originalTable=database->member("TableDefs",{VbaValue::string(source.toStdString())}).object;
    auto copiedTable=database->member("TableDefs",{VbaValue::string(target.toStdString())}).object;
    auto sourceFields=originalTable->member("Fields",{}).object,copyFields=copiedTable->member("Fields",{}).object;
    assert(sourceFields->member("Count",{}).asNumber()==27&&copyFields->member("Count",{}).asNumber()==27);
    for(const auto* name:{"MüLiID","Tagesdatum","ISTGeld","SOLLGeld","KassaDifferenz"}) {
        const auto before=sourceFields->item(name).object,after=copyFields->item(name).object;
        for(const auto* property:{"Name","Type","Size"})assert(before->member(property,{}).asText()==after->member(property,{}).asText());
    }
    assert(copyFields->item("ISTGeld").object->member("Type",{}).asNumber()==5&&copyFields->item("Tagesdatum").object->member("Size",{}).asNumber()==255);
    assert(copyFields->item("MüLiID").object->member("DefaultValue",{}).asText()==sourceFields->item("MüLiID").object->member("DefaultValue",{}).asText());
    assert(copiedTable->member("Indexes",{}).object->member("Count",{}).asNumber()==originalTable->member("Indexes",{}).object->member("Count",{}).asNumber());
    auto copiedRows=database->member("OpenRecordset",{VbaValue::string(target.toStdString()),VbaValue::integer(2)}).object;
    assert(copiedRows->member("Updatable",{}).truthy());
    while(!copiedRows->member("EOF",{}).truthy()&&copiedRows->item("ISTGeld").kind==VbaValue::Kind::Null)copiedRows->member("MoveNext",{});
    assert(!copiedRows->member("EOF",{}).truthy());const auto amount=copiedRows->item("ISTGeld");assert(amount.kind==VbaValue::Kind::Currency&&amount.currencyUnits<std::numeric_limits<qlonglong>::max());
    copiedRows->member("Edit",{});copiedRows->assignItem("ISTGeld",VbaValue::currency(amount.currencyUnits+1));copiedRows->member("Update",{});copiedRows->member("Close",{});
    const auto edited=totals(target);assert(edited.first==original.first&&edited.second==original.second+1&&totals(source)==original);
    // The pinned article-number table has one real managed Long counter,
    // a legacy observer pair and 1000 actual rows. Copy and allocate only
    // on the target, comparing both original allocator witnesses.
    const QString counterSource="tblTmpArtNrOP",counterTarget="LA test managed counter copy";
    const auto frontier=[&](const QString& name,bool jet){return currentAccessCounterReservation(db,{name,"ID",0,false,jet}).value;};
    const auto sourceFrontier=frontier(counterSource,true),sourceLegacy=frontier(counterSource,false);
    assert(sourceFrontier<std::numeric_limits<qint32>::max()-2);
    assert(q.exec("SELECT COUNT(*) FROM [tblTmpArtNrOP]")&&q.next()&&q.value(0).toInt()==1000);q.finish();
    assert(copyNativeTable(db,counterSource,counterTarget)==counterTarget);
    assert(frontier(counterTarget,true)==sourceFrontier&&frontier(counterTarget,false)==sourceLegacy);
    assert(q.exec("SELECT COUNT(*) FROM (SELECT ID,ArtNrOP,vergeben FROM [tblTmpArtNrOP] EXCEPT SELECT ID,ArtNrOP,vergeben FROM [LA test managed counter copy])")&&q.next()&&q.value(0).toInt()==0);q.finish();
    assert(q.exec("SELECT COUNT(*) FROM [LA test managed counter copy]")&&q.next()&&q.value(0).toInt()==1000);q.finish();
    auto counterDef=database->member("TableDefs",{VbaValue::string(counterTarget.toStdString())}).object;
    assert(counterDef->member("Fields",{VbaValue::string("ID")}).object->member("Attributes",{}).asNumber()==17);
    auto counterRows=database->member("OpenRecordset",{VbaValue::string(counterTarget.toStdString()),VbaValue::integer(2)}).object;
    assert(counterRows->member("Updatable",{}).truthy());counterRows->member("AddNew",{});
    const auto allocated=counterRows->item("ID").asNumber();assert(allocated==sourceFrontier+1);
    counterRows->assignItem("ArtNrOP",VbaValue{});counterRows->assignItem("vergeben",VbaValue::longInteger(0));counterRows->member("Update",{});
    counterRows->member("Close",{});counterRows.reset();counterDef.reset();
    assert(frontier(counterTarget,true)==sourceFrontier+1&&frontier(counterSource,true)==sourceFrontier&&frontier(counterSource,false)==sourceLegacy);
    assert(q.exec("SELECT COUNT(*) FROM [LA test managed counter copy]")&&q.next()&&q.value(0).toInt()==1001);q.finish();
    assert(q.exec("SELECT COUNT(*) FROM [tblTmpArtNrOP]")&&q.next()&&q.value(0).toInt()==1000);q.finish();
    // Reject even an otherwise harmless unmanaged trigger instead of dropping
    // it from the copied table. The original source itself is never changed.
    assert(q.exec("CREATE TRIGGER la_test_counter_guard AFTER INSERT ON [LA test managed counter copy] BEGIN SELECT 1; END"));
    int counterRefused=0;try{(void)copyNativeTable(db,counterTarget,"LA unsupported trigger copy");}catch(const VbaRuntimeError& error){counterRefused=error.number;}
    assert(counterRefused==3251&&!db.tables().contains("LA unsupported trigger copy"));
    copiedRows.reset();sourceFields.reset();copyFields.reset();originalTable.reset();copiedTable.reset();database.reset();
    assert(db.rollback()&&!db.tables().contains(target)&&!db.tables().contains(counterTarget)&&totals(source)==original);
    assert(frontier(counterSource,true)==sourceFrontier&&frontier(counterSource,false)==sourceLegacy);
    std::cout<<"Original Kassa imported counter copy: 1000 source rows, independent allocation, both source frontiers unchanged and rollback verified\n";
    std::cout<<"Original Kassa imported table copy: 27 fields, 7 rows, exact Currency edit, default/index metadata and source rollback verified\n";

    // Normal table rename needs the existing native schema settings boundary,
    // not an already active transaction. Work on another disposable copy and
    // remove it afterwards; the original MDB and its project table stay intact.
    const QString beforeName="LA imported before rename",afterName="LA imported after rename";
    assert(copyNativeTable(db,source,beforeName)==beforeName&&totals(beforeName)==original);
    const auto meta=[&](const QString& name){assert(q.prepare("SELECT definition FROM _la_table_schema WHERE table_name=?"));q.addBindValue(name);assert(q.exec()&&q.next());const auto value=q.value(0).toByteArray();assert(!q.next());q.finish();return value;};
    const auto originalMeta=meta(source),beforeMeta=meta(beforeName);
    auto renamedDb=makeDaoDatabase(db),independentDb=makeDaoDatabase(db);
    auto renameDef=renamedDb->member("TableDefs",{VbaValue::string(beforeName.toStdString())}).object;
    auto staleFields=renameDef->member("Fields",{}).object;
    renameDef->assign("Name",VbaValue::string(afterName.toStdString()));
    assert(renameDef->member("Name",{}).asText()==afterName.toStdString()&&!db.tables().contains(beforeName)&&totals(afterName)==original);
    assert(meta(afterName)==beforeMeta&&meta(source)==originalMeta&&totals(source)==original);
    int staleCode=0;try{(void)staleFields->member("Count",{});}catch(const VbaRuntimeError& error){staleCode=error.number;}
    assert(staleCode==3420);
    assert(renameDef->member("Fields",{VbaValue::string("ISTGeld")}).object->member("Type",{}).asNumber()==5);
    assert(renameDef->member("Indexes",{}).object->member("Count",{}).asNumber()==1);
    const auto copiedDeclaration=QJsonDocument::fromJson(meta(afterName)).array();
    auto oldFields=renameDef->member("Fields",{}).object;
    auto moneyField=oldFields->member("Item",{VbaValue::string("ISTGeld")}).object;
    int duplicateField=0;try{moneyField->assign("Name",VbaValue::string("SOLLGeld"));}catch(const VbaRuntimeError& error){duplicateField=error.number;}
    assert(duplicateField==3191);
    moneyField->assign("Name",VbaValue::string("ISTGeld Kopie"));
    assert(moneyField->member("Name",{}).asText()=="ISTGeld Kopie"&&moneyField->member("Type",{}).asNumber()==5);
    int oldFieldCode=0;try{(void)oldFields->member("Count",{});}catch(const VbaRuntimeError& error){oldFieldCode=error.number;}assert(oldFieldCode==3420);
    auto expectedDeclarations=copiedDeclaration;int renamedFields=0;
    for(int i=0;i<expectedDeclarations.size();++i){auto field=expectedDeclarations[i].toObject();if(field.value("name").toString()=="ISTGeld"){field.insert("name","ISTGeld Kopie");expectedDeclarations[i]=field;++renamedFields;}}
    assert(renamedFields==1&&QJsonDocument::fromJson(meta(afterName)).array()==expectedDeclarations);
    assert(q.exec("SELECT COUNT(*),SUM([ISTGeld Kopie]) FROM [LA imported after rename]")&&q.next()&&q.value(0).toLongLong()==original.first&&q.value(1).toLongLong()==original.second);q.finish();
    assert(meta(source)==originalMeta&&totals(source)==original);
    std::cout<<"Original Kassa imported field rename: one changed field name, 27 declarations, seven rows and exact Currency preserved; source unchanged\n";
    moneyField.reset();oldFields.reset();staleFields.reset();renameDef.reset();
    independentDb->member("TableDefs",{}).object->member("Delete",{VbaValue::string(afterName.toStdString())});
    assert(!db.tables().contains(afterName)&&totals(source)==original&&meta(source)==originalMeta);
    std::cout<<"Original Kassa imported table rename: exact 27 field declarations, index, 7 rows and Currency preserved; old field handle invalidated; source unchanged\n";

    // Also rename a second independent copy of the real managed counter table.
    // The old generated default and both observer identities must disappear,
    // with the allocator frontiers carried across without consuming an ID.
    const QString counterBefore="LA imported counter before rename",counterAfter="LA imported counter after rename";
    assert(copyNativeTable(db,counterSource,counterBefore)==counterBefore);
    const auto counterMeta=meta(counterBefore);
    auto counterRenameDb=makeDaoDatabase(db),counterRenameDef=counterRenameDb->member("TableDefs",{VbaValue::string(counterBefore.toStdString())}).object;
    assert(q.exec("CREATE TRIGGER la_test_counter_rename_guard AFTER INSERT ON [LA imported counter before rename] BEGIN SELECT 1; END"));
    int renameRefused=0;try{counterRenameDef->assign("Name",VbaValue::string(counterAfter.toStdString()));}catch(const VbaRuntimeError& error){renameRefused=error.number;}
    assert(renameRefused==3251&&db.tables().contains(counterBefore)&&!db.tables().contains(counterAfter));
    assert(q.exec("DROP TRIGGER la_test_counter_rename_guard"));q.finish();
    counterRenameDef->assign("Name",VbaValue::string(counterAfter.toStdString()));
    assert(counterRenameDef->member("Name",{}).asText()==counterAfter.toStdString()&&!db.tables().contains(counterBefore));
    assert(meta(counterAfter)==counterMeta&&frontier(counterAfter,true)==sourceFrontier&&frontier(counterAfter,false)==sourceLegacy);
    assert(q.exec("SELECT COUNT(*) FROM [LA imported counter after rename]")&&q.next()&&q.value(0).toInt()==1000);q.finish();
    for(const auto* storage:{"_la_counter32_sequences","_la_counter_sequences"}) {
        assert(q.prepare("SELECT COUNT(*) FROM "+QString(storage)+" WHERE table_name=?"));q.addBindValue(counterBefore);assert(q.exec()&&q.next()&&q.value(0).toInt()==0);q.finish();
    }
    auto nonCounterField=counterRenameDef->member("Fields",{VbaValue::string("ArtNrOP")}).object;
    auto generatedField=counterRenameDef->member("Fields",{VbaValue::string("ID")}).object;
    int generatedRefused=0;try{generatedField->assign("Name",VbaValue::string("ArtNrOP"));}catch(const VbaRuntimeError& error){generatedRefused=error.number;}assert(generatedRefused==3191);
    nonCounterField->assign("Name",VbaValue::string("ArtNrOP Kopie"));
    assert(nonCounterField->member("Name",{}).asText()=="ArtNrOP Kopie"&&nonCounterField->member("Type",{}).asNumber()==4);
    assert(frontier(counterAfter,true)==sourceFrontier&&frontier(counterAfter,false)==sourceLegacy);
    assert(q.exec("SELECT COUNT(*) FROM (SELECT ID,ArtNrOP,vergeben FROM [tblTmpArtNrOP] EXCEPT SELECT ID,[ArtNrOP Kopie],vergeben FROM [LA imported counter after rename])")&&q.next()&&q.value(0).toInt()==0);q.finish();
    nonCounterField.reset();generatedField.reset();
    auto staleCounterFields=counterRenameDef->member("Fields",{}).object;
    generatedField=staleCounterFields->member("Item",{VbaValue::string("ID")}).object;
    generatedField->assign("Name",VbaValue::string("ID Kopie"));
    assert(generatedField->member("Name",{}).asText()=="ID Kopie"&&generatedField->member("Type",{}).asNumber()==4&&generatedField->member("Attributes",{}).asNumber()==17);
    int staleAfterCounterRename=0;try{(void)staleCounterFields->member("Count",{});}catch(const VbaRuntimeError& error){staleAfterCounterRename=error.number;}assert(staleAfterCounterRename==3420);
    staleCounterFields.reset();generatedField.reset();
    const auto renamedFrontier=[&](bool jet){return currentAccessCounterReservation(db,{counterAfter,"ID Kopie",0,false,jet}).value;};
    assert(renamedFrontier(true)==sourceFrontier&&renamedFrontier(false)==sourceLegacy);
    for(const auto* storage:{"_la_counter32_sequences","_la_counter_sequences"}) {
        assert(q.prepare("SELECT COUNT(*) FROM "+QString(storage)+" WHERE table_name=? AND column_name='ID'"));q.addBindValue(counterAfter);assert(q.exec()&&q.next()&&q.value(0).toInt()==0);q.finish();
    }
    auto expectedCounterMeta=QJsonDocument::fromJson(counterMeta).array();
    for(int i=0;i<expectedCounterMeta.size();++i){auto field=expectedCounterMeta[i].toObject();const auto name=field.value("name").toString();if(name=="ID"||name=="ArtNrOP"){field.insert("name",name+" Kopie");expectedCounterMeta[i]=field;}}
    assert(QJsonDocument::fromJson(meta(counterAfter)).array()==expectedCounterMeta);
    assert(q.exec("SELECT COUNT(*) FROM (SELECT ID,ArtNrOP,vergeben FROM [tblTmpArtNrOP] EXCEPT SELECT [ID Kopie],[ArtNrOP Kopie],vergeben FROM [LA imported counter after rename])")&&q.next()&&q.value(0).toInt()==0);q.finish();
    auto renamedCounterRows=counterRenameDb->member("OpenRecordset",{VbaValue::string(counterAfter.toStdString()),VbaValue::integer(2)}).object;
    renamedCounterRows->member("AddNew",{});assert(renamedCounterRows->item("ID Kopie").asNumber()==sourceFrontier+1);
    renamedCounterRows->assignItem("ArtNrOP Kopie",VbaValue{});renamedCounterRows->assignItem("vergeben",VbaValue::longInteger(0));renamedCounterRows->member("Update",{});
    renamedCounterRows->member("Close",{});renamedCounterRows.reset();counterRenameDef.reset();
    assert(renamedFrontier(true)==sourceFrontier+1&&frontier(counterSource,true)==sourceFrontier&&frontier(counterSource,false)==sourceLegacy);
    assert(q.exec("SELECT COUNT(*) FROM [LA imported counter after rename]")&&q.next()&&q.value(0).toInt()==1001);q.finish();
    assert(q.exec("SELECT COUNT(*) FROM [tblTmpArtNrOP]")&&q.next()&&q.value(0).toInt()==1000);q.finish();
    counterRenameDb->member("TableDefs",{}).object->member("Delete",{VbaValue::string(counterAfter.toStdString())});
    assert(!db.tables().contains(counterAfter)&&frontier(counterSource,true)==sourceFrontier&&frontier(counterSource,false)==sourceLegacy);
    std::cout<<"Original Kassa imported counter rename: 1000 rows and both frontiers preserved; new allocation and old identity removal verified\n";
    std::cout<<"Original Kassa counter table field rename: ordinary Long field and generated ID renamed; 1000 original rows, both frontiers and independent next ID verified\n";
}

void verifyOriginalImportedQueryCopy(QSqlDatabase db) {
    using namespace linaccess;
    // The pinned Access 11 export has a real saved max-receipt QueryDef.
    // Copy and edit only its separate native SQL definition on the disposable
    // project. Compare both queries against independent physical-table SQL.
    const QString name="qryMaxReNr",target="LA test independent query";
    QSqlQuery query(db);assert(query.exec("SAVEPOINT original_query_copy"));
    assert(query.exec("CREATE TABLE IF NOT EXISTS main._la_objects(kind TEXT NOT NULL,name TEXT NOT NULL,definition TEXT NOT NULL,PRIMARY KEY(kind,name))"));
    const auto revision=findImportedQueryCopy(db,name);assert(revision);
    assert(revision->sourceSha=="d9ff0f9d002b3ab59b3336a34e6c09d9c058d5b9b944b754259a78e277e77102");
    assert(copyImportedQuery(db,*revision,target)==target);
    QString canonical;bool owned=false;
    assert(accessQuerySource(db,target,&canonical,&owned)==revision->sql && owned && canonical==target);
    assert(query.exec("SELECT MAX(ReNr),COUNT(*) FROM main.tblRechnungskopf") && query.next());
    const auto max=query.value(0);const auto count=query.value(1).toLongLong();query.finish();assert(count>0&&!max.isNull());
    const auto execute=[&](const QString& saved) {return executeAccessQueryPlan(db,compileAccessQuery(accessQuerySource(db,saved)),{});};
    const auto original=execute(name),copy=execute(target);
    assert(original.columns==copy.columns && original.rows==copy.rows && original.rows.size()==1 && original.rows[0][0].toLongLong()==max.toLongLong());
    auto database=makeDaoDatabase(db);
    auto copied=database->member("QueryDefs",{VbaValue::string(target.toStdString())}).object;
    auto originalDef=database->member("QueryDefs",{VbaValue::string(name.toStdString())}).object;
    assert(copied->member("Type",{}).asNumber()==originalDef->member("Type",{}).asNumber());
    auto copiedFields=copied->member("Fields",{}).object,originalFields=originalDef->member("Fields",{}).object;
    assert(copiedFields->member("Count",{}).asNumber()==1&&originalFields->member("Count",{}).asNumber()==1);
    auto copiedField=copiedFields->member("Item",{VbaValue::integer(0)}).object;
    auto originalField=originalFields->member("Item",{VbaValue::integer(0)}).object;
    for(const auto* property:{"Name","Type","Size","SourceTable","SourceField"})
        assert(copiedField->member(property,{}).asText()==originalField->member(property,{}).asText());
    copied->assign("SQL",VbaValue::string("SELECT Count(*) AS Total FROM tblRechnungskopf"));
    int staleField=0;try{(void)copiedField->member("Name",{});}catch(const VbaRuntimeError& error){staleField=error.number;}
    assert(staleField==3420&&copied->member("Fields",{VbaValue::integer(0)}).object->member("Name",{}).asText()=="Total");
    const auto changed=execute(target);
    assert(changed.rows.size()==1 && changed.rows[0][0].toLongLong()==count);
    assert(execute(name).rows==original.rows && findImportedQueryCopy(db,name)==revision);
    const auto definition=QJsonDocument::fromJson(findNativeDocument(db,"query",target)->definition.toUtf8()).object();
    const auto provenance=definition.value("imported_query_origin").toObject();
    assert(provenance.value("name").toString()==name && provenance.value("source_sha256").toString()==revision->sourceSha
        && provenance.value("sql_sha256").toString()==QString::fromLatin1(revision->bytesHash));
    // The second genuine query has an original implicit form parameter.
    // Its exact metadata remains inspectable in an unchanged independent copy,
    // but that does not make the original form binding a writable parameter.
    const QString paramName="qry tblArtikel fuer Kassa",paramTarget="LA test copied parameter metadata";
    const auto paramRevision=findImportedQueryCopy(db,paramName);assert(paramRevision);
    assert(copyImportedQuery(db,*paramRevision,paramTarget)==paramTarget);
    auto initial=database->member("QueryDefs",{VbaValue::string(paramName.toStdString())}).object;
    auto paramCopy=database->member("QueryDefs",{VbaValue::string(paramTarget.toStdString())}).object;
    auto initialParams=initial->member("Parameters",{}).object,copyParams=paramCopy->member("Parameters",{}).object;
    assert(initialParams->member("Count",{}).asNumber()==1&&copyParams->member("Count",{}).asNumber()==1);
    auto initialParam=initialParams->member("Item",{VbaValue::integer(0)}).object;
    auto clonedParam=copyParams->member("Item",{VbaValue::integer(0)}).object;
    assert(clonedParam->member("Name",{}).asText()==initialParam->member("Name",{}).asText()&&clonedParam->member("Type",{}).asNumber()==10);
    int unbound=0;try{clonedParam->assign("Value",VbaValue::string("LA-test"));}catch(const VbaRuntimeError& error){unbound=error.number;}assert(unbound==3251);
    assert(findImportedQueryCopy(db,paramName)==paramRevision);
    // All copy handles are local to the disposable rollback project.
    copiedField.reset();originalField.reset();copiedFields.reset();originalFields.reset();originalDef.reset();copied.reset();
    clonedParam.reset();initialParam.reset();copyParams.reset();initialParams.reset();paramCopy.reset();initial.reset();database.reset();
    assert(query.exec("ROLLBACK TO original_query_copy") && query.exec("RELEASE original_query_copy"));
    assert(findImportedQueryCopy(db,paramName)==paramRevision);
    std::cout<<"Original Kassa copied QueryDef metadata: type, field declarations and implicit parameter verified; edited metadata invalidated\n";
    assert(findImportedQueryCopy(db,name)==revision && execute(name).rows==original.rows);
    std::cout<<"Original Kassa saved query copy: exact SQL source, independent native edit, physical result and unchanged archive verified\n";
    // A logical-name override is a separate explicit operation on this disposable
    // copy. No missing table is synthesized; verify the original query returns
    // the same real aggregate again after restoring the archived SQL.
    const auto logical=importedQuerySourceRevision(db,name);assert(logical&&*logical==*revision);
    const auto edited=storeImportedQueryOverlay(db,*logical,"SELECT Count(*) AS MaxvonReNr FROM tblRechnungskopf");
    bool currentOwned=false;assert(accessQuerySource(db,name,nullptr,&currentOwned)=="SELECT Count(*) AS MaxvonReNr FROM tblRechnungskopf"&&currentOwned);
    const auto overlayResult=execute(name);assert(overlayResult.rows.size()==1&&overlayResult.rows[0][0].toLongLong()==count);
    assert(importedQuerySourceRevision(db,name)==logical);
    restoreImportedQueryOverlay(db,name,edited);
    assert(accessQuerySource(db,name,nullptr,&currentOwned)==logical->sql&&!currentOwned&&execute(name).rows==original.rows);
    assert(importedQuerySourceRevision(db,name)==logical);
    std::cout<<"Original Kassa logical query overlay: edited aggregate and restored source results verified; archive unchanged\n";
}

// Real original form and barcode keyboard event on the matching Access 11
// test data. The historical operator is verified from the physical journal;
// this is not authentication. Each sale runs on a disposable rollback scope.
void verifyOriginalBarcodeSales(QSqlDatabase db,const QString& formName,const QByteArray& definition,const QByteArray& code) {
    using namespace linaccess;
    // This exact source has legacy driver/page settings. No attempted
    // native printer fallback, and certainly no paper output, is allowed.
    int outputConfigured=0;
    ScopedNativeReportOutputTestBackend blockOutput({"Test_Default",{"Test_Default"},[&](const QString&,QPrinter&){++outputConfigured;throw VbaRuntimeError(3251,"Unexpected printer setup in original fixture");}});
    const auto original=cashRowDigest(db);
    const auto tableDigest=[&](const QString& name) {
        QCryptographicHash hash(QCryptographicHash::Sha256);QSqlQuery q(db);
        assert(q.exec("SELECT sql FROM sqlite_schema WHERE name='"+name+"' COLLATE NOCASE AND type='table'")&&q.next());hash.addData(q.value(0).toByteArray());q.finish();
        assert(q.exec("SELECT rowid,* FROM ["+name+"] ORDER BY rowid"));
        while(q.next()){QByteArray bytes;QDataStream stream(&bytes,QIODevice::WriteOnly);stream<<qint32(q.record().count());for(int i=0;i<q.record().count();++i)stream<<q.value(i);assert(stream.status()==QDataStream::Ok);hash.addData(bytes);}q.finish();return hash.result();
    };
    const auto extraDigest=[&] {
        QCryptographicHash hash(QCryptographicHash::Sha256);
        for(const auto* name:{"tblArtikel","tblOP","tblTmpArtNrOP","tblLtztRe"})hash.addData(tableDigest(name));
        return hash.result();
    };
    const auto beforeExtra=extraDigest();
    for(const int scenario:{0,1,2}) {
    const bool package=scenario==1,invoice=scenario==2;
    assert(db.transaction());
    {
        QMainWindow window;auto* toolbar=window.addToolBar("Project");toolbar->addAction("Test command");toolbar->setEnabled(false);auto* menu=window.menuBar();menu->addMenu("Project")->addAction(toolbar->actions().first());menu->setEnabled(false);
        AccessFormPreview form(formName,definition,code,db,&window);form.show();QApplication::setActiveWindow(&form);QApplication::processEvents();
        const auto opened=form.eventResult("OnOpen"),loaded=form.eventResult("OnLoad");assert(opened&&opened->status==VbaExecutionStatus::Completed&&loaded&&loaded->status==VbaExecutionStatus::Completed);
        auto root=makePreviewFormObject(form);QSqlQuery q(db);
        assert(q.exec("SELECT COUNT(*) FROM tblBon")&&q.next()&&q.value(0).toInt()==0);q.finish();
        auto* basket=dynamic_cast<AccessFormPreview*>(form.findChild<QWidget*>("access-control-ufrmBon"));
        assert(basket&&basket->hasDataSource());
        auto basketRoot=makePreviewFormObject(*basket);
        auto* basketGrid=basket->findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
        assert(basketGrid&&basketGrid->isVisible()&&basketRoot->member("CurrentView",{}).asNumber()==2);
        auto* basketModel=basketGrid->model();
        assert(basketModel->columnCount()==4&&basketModel->rowCount()==0);
        const QStringList basketHeadings{"Bezeichnung","Preis","Menge","Summe"};
        for(int i=0;i<basketHeadings.size();++i)assert(basketModel->headerData(i,Qt::Horizontal).toString()==basketHeadings[i]);

        assert(q.exec("SELECT PersonalNr FROM tblAnmeldeJournal WHERE Status='angemeldet' ORDER BY Zeitpunkt DESC LIMIT 1")&&q.next());const auto expectedOperator=q.value(0).toLongLong();q.finish();
        const auto observedOperator=root->item("BedienerTmp");assert(observedOperator.kind!=VbaValue::Kind::Null&&observedOperator.kind!=VbaValue::Kind::Error&&observedOperator.asNumber()==expectedOperator);
        auto address=root->member("Controls",{VbaValue::string("cmboAdressen")}).object;
        auto addressValue=address->member("Value",{});if(addressValue.kind==VbaValue::Kind::Null||addressValue.kind==VbaValue::Kind::Empty) {
            assert(q.exec("SELECT AdressenID_P FROM tblAdressen ORDER BY AdressenID_P LIMIT 1")&&q.next());const auto key=q.value(0).toLongLong();q.finish();address->assign("Value",VbaValue::longInteger(key));addressValue=address->member("Value",{});
        }
        assert(addressValue.kind!=VbaValue::Kind::Null&&addressValue.kind!=VbaValue::Kind::Error);const auto expectedAddress=addressValue.asNumber();
        assert(q.exec("SELECT BuTyp_ID FROM tblBuchungstyp WHERE Art='Barverkauf' AND Geldfluss=-1 AND Warenfluss=-1 AND EK=0 AND NegativBuchung=0 AND offen=0")&&q.next());const auto cashType=q.value(0).toLongLong();assert(!q.next());q.finish();
        root->assignItem("cmboBuTyp",VbaValue::longInteger(cashType));
        const auto barcodeColumn=package?QString("a.GebEAN"):QString("a.EAN");
        const auto candidate="SELECT a.ArtikelNr,"+barcodeColumn+",a.VKP,a.EinhVKGeb FROM tblArtikel a WHERE "+barcodeColumn+" IS NOT NULL AND "+barcodeColumn+"<>'' AND "+barcodeColumn+" NOT GLOB '*[^0-9]*' AND length("+barcodeColumn+")<32 AND a.VKP>0 AND a.NegBuch=0 AND coalesce(a.ReNrOP,0)=0 AND a.Adressen_ID IS NULL AND (SELECT count(*) FROM tblArtikel x WHERE x.EAN="+barcodeColumn+" OR x.GebEAN="+barcodeColumn+" OR x.OPEAN="+barcodeColumn+")=1"+(package?" AND a.EinhVKGeb>1 AND a.EinhVKGeb=CAST(a.EinhVKGeb AS INTEGER) AND a.EAN<>a.GebEAN":"")+" ORDER BY a.ArtikelNr";
        assert(q.exec(candidate));qint64 article=0,price=0,quantity=0;QString barcode;
        while(q.next()){const double sourcePrice=q.value(2).toDouble();const auto cents=std::llround(sourcePrice*100);const auto units=package?q.value(3).toLongLong():1;if(cents>0&&cents<100000000&&std::abs(sourcePrice*100-cents)<1e-7&&units>0&&units<=1000){article=q.value(0).toLongLong();price=cents*100;quantity=units;barcode=q.value(1).toString();break;}}
        q.finish();assert(!barcode.isEmpty()&&price>0&&quantity>0);const auto total=price*quantity;
        auto* editor=form.findChild<QLineEdit*>("access-control-Andere");assert(editor&&editor->isVisible()&&editor->isEnabled());QApplication::setActiveWindow(&form);editor->setFocus();QApplication::processEvents();assert(editor->hasFocus());editor->selectAll();
        int unexpected=0,printerDialogs=0;bool expectPrinter=false;QTimer dismiss;
        QObject::connect(&dismiss,&QTimer::timeout,&form,[&]{
            if(auto* printer=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget());printer&&expectPrinter){++printerDialogs;printer->reject();}
            else if(auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());dialog&&dialog!=&form){++unexpected;dialog->reject();}
        });dismiss.start(1);
        QTest::keyClicks(editor,barcode);assert(editor->text()==barcode);QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();drainNativeKeys();dismiss.stop();
        const auto event=form.eventResult("control:Andere:AfterUpdate");if(!event||event->status!=VbaExecutionStatus::Completed||unexpected)std::cerr<<"Original barcode event status="<<(event?static_cast<int>(event->status):-1)<<" error="<<(event?event->errorNumber:0)<<" line="<<(event?event->line:0)<<" dialogs="<<unexpected<<'\n';
        assert(event&&event->status==VbaExecutionStatus::Completed&&!unexpected);
        assert(q.exec("SELECT ArtikelNr,PersonalNr,Adressen_ID,Menge,Preis,Summe FROM tblBon ORDER BY BonID")&&q.next());
        assert(q.value(0).toLongLong()==article&&q.value(1).toLongLong()==expectedOperator&&q.value(2).toDouble()==expectedAddress&&q.value(3).toDouble()==quantity&&q.value(4).userType()==QMetaType::LongLong&&q.value(4).toLongLong()==price&&q.value(5).userType()==QMetaType::LongLong&&q.value(5).toLongLong()==total&&!q.next());q.finish();
        assert(basketRoot->member("CurrentView",{}).asNumber()==2&&basketGrid->isVisible()&&basketModel->rowCount()==1);
        assert(q.exec("SELECT Bezeichnung FROM tblArtikel WHERE ArtikelNr="+QString::number(article))&&q.next());
        assert(basketModel->data(basketModel->index(0,0)).toString()==q.value(0).toString()&&!q.next());q.finish();
        const auto displayAmount=[&](const char* name,qint64 amount) {
            const auto control=basketRoot->objectMember(name,{}).object;
            const auto format=control->member("Format",{}).asText();
            const auto decimals=static_cast<int>(control->member("DecimalPlaces",{}).asNumber());
            return QString::fromStdString(formatAccessTableNumber(VbaValue::currency(amount),format,decimals).asText());
        };
        assert(basketModel->data(basketModel->index(0,1)).toString()==displayAmount("Preis",price));
        assert(basketModel->data(basketModel->index(0,2)).toString()==QString::number(quantity));
        assert(basketModel->data(basketModel->index(0,3)).toString()==displayAmount("Summe",total));
        assert(basketRoot->item("ArtikelNr").asNumber()==article&&!basket->hasUnsavedChanges());

        // Original sale type selection, followed by the actual form button.
        qint64 saleType=cashType;
        if(invoice){assert(q.exec("SELECT BuTyp_ID FROM tblBuchungstyp WHERE BuTyp_ID=2")&&q.next());saleType=q.value(0).toLongLong();q.finish();}
        root->assignItem("cmboBuTyp",VbaValue::longInteger(saleType));std::vector<VbaValue> args;
        const auto selected=form.executeProcedure("cmboBuTyp_AfterUpdate",args);assert(selected.status==VbaExecutionStatus::Completed);
        assert(q.exec("SELECT (SELECT count(*) FROM tblJournal),(SELECT count(*) FROM tblRechnungenDetails),(SELECT count(*) FROM tblRechnungskopf),(SELECT max(ReNr) FROM tblRechnungskopf)")&&q.next());
        const auto journal=q.value(0).toLongLong(),details=q.value(1).toLongLong(),headers=q.value(2).toLongLong(),number=q.value(3).toLongLong()+1;q.finish();
        assert(root->item("nextReNr").asNumber()==number);const qint64 tender=total+10000,change=total-tender;
        const auto counts=[&] {QVariantList result;assert(q.exec("SELECT (SELECT count(*) FROM tblJournal),(SELECT count(*) FROM tblRechnungenDetails),(SELECT count(*) FROM tblRechnungskopf),(SELECT count(*) FROM tblBon),(SELECT count(*) FROM tblOP),(SELECT count(*) FROM tblArtikel),(SELECT count(*) FROM tblLtztRe)")&&q.next());for(int i=0;i<q.record().count();++i)result.append(q.value(i));q.finish();return result;};
        const auto before=counts();
        const auto firstOpenKey=invoice ? root->item("ArtNrOPTmp").asNumber() : 0.0;

        if(invoice) {
            // The acNormal call now refuses the legacy driver/page settings
            // without a dialog or a default-printer fallback. Original writes
            // preceding that print request are observable on this copy.
            auto* button=form.findChild<QPushButton*>("access-control-TB");assert(button&&button->isVisible()&&button->isEnabled());
            expectPrinter=true;dismiss.start(1);button->click();dismiss.stop();expectPrinter=false;
            const auto outcome=form.eventResult("control:TB:Click");
            if(!outcome||outcome->status!=VbaExecutionStatus::Error||outcome->errorNumber!=3251||printerDialogs!=0||outputConfigured||unexpected)
                std::cerr<<"Original invoice boundary status="<<(outcome?static_cast<int>(outcome->status):-1)<<" error="<<(outcome?outcome->errorNumber:0)<<" printer dialogs="<<printerDialogs<<" other dialogs="<<unexpected<<'\n';
            assert(outcome&&outcome->status==VbaExecutionStatus::Error&&outcome->errorNumber==3251&&outcome->line==2152&&printerDialogs==0&&!outputConfigured&&!unexpected);
        } else {
            root->assignItem("gegeben",VbaValue::currency(tender));const auto changeValue=root->item("Rueckgeld");assert(changeValue.kind==VbaValue::Kind::Currency&&changeValue.currencyUnits==change);
            auto* bar=form.findChild<QPushButton*>("access-control-BAR");assert(bar&&bar->isVisible()&&bar->isEnabled());
            dismiss.start(1);bar->click();dismiss.stop();const auto payment=form.eventResult("control:BAR:Click");
            if(!payment||payment->status!=VbaExecutionStatus::Completed||unexpected)
                std::cerr<<"Original cash payment status="<<(payment?static_cast<int>(payment->status):-1)<<" error="<<(payment?payment->errorNumber:0)<<" dialogs="<<unexpected<<'\n';
            assert(payment&&payment->status==VbaExecutionStatus::Completed&&!unexpected);
        }
        assert(q.exec("SELECT (SELECT count(*) FROM tblJournal),(SELECT count(*) FROM tblRechnungenDetails),(SELECT count(*) FROM tblRechnungskopf),(SELECT count(*) FROM tblBon)")&&q.next());
        assert(q.value(0).toLongLong()==journal+6&&q.value(1).toLongLong()==details+1&&q.value(2).toLongLong()==headers+1&&q.value(3).toLongLong()==(invoice?1:0));q.finish();
        assert(basketRoot->member("CurrentView",{}).asNumber()==2&&basketModel->rowCount()==(invoice?1:0)&&!basket->hasUnsavedChanges());
        std::cout<<"Original basket datasheet: four bound display columns, actual barcode amounts and post-payment membership verified\n";

        const auto ticks=[&](int i,qint64 expected){assert(q.value(i).userType()==QMetaType::LongLong&&q.value(i).toLongLong()==expected);};
        assert(q.exec("SELECT ArtikelNr,Adressen_ID,Preis,Summe,Menge,ReNr FROM tblRechnungenDetails ORDER BY rowid DESC LIMIT 1")&&q.next());
        assert(q.value(0).toLongLong()==article&&q.value(1).toDouble()==expectedAddress&&q.value(4).toDouble()==quantity&&q.value(5).toLongLong()==number);ticks(2,price);ticks(3,total);q.finish();
        assert(q.exec("SELECT Summe,gegeben,[zurück],ReNr,Adressen_ID,PersonalNr,BuTyp FROM tblRechnungskopf ORDER BY rowid DESC LIMIT 1")&&q.next());
        ticks(0,total);assert(q.value(3).toLongLong()==number&&q.value(4).toDouble()==expectedAddress&&q.value(5).toLongLong()==expectedOperator&&q.value(6).toLongLong()==saleType);
        if(!invoice)assert(std::abs(q.value(1).toDouble()-tender/10000.0)<1e-12&&std::abs(q.value(2).toDouble()-change/10000.0)<1e-12);q.finish();
        if(invoice) {
            const auto source=accessQuerySource(db,"qryltzteRe");const auto direct=executeAccessQueryPlan(db,compileAccessQuery(source),{}),saved=executeAccessQueryPlan(db,compileAccessQuery("SELECT * FROM [qryltzteRe]"),{});
            assert(saved.rows.size()==1&&saved.rows==direct.rows);const auto column=saved.columns.indexOf("ArtSumme");
            assert(column>=0&&saved.columnTypes.value(column)=="CURRENCY_TICKS"&&saved.rows[0][column].toLongLong()==total);
            const auto visual=nativeQueryDesignFromSql(db,source);assert(visual);
            const auto rebuilt=executeAccessQueryPlan(db,compileAccessQuery(visual->sql),{});
            const auto digest=[](const QVariantList& row){QByteArray bytes;QDataStream stream(&bytes,QIODevice::WriteOnly);stream<<row;assert(stream.status()==QDataStream::Ok);return QCryptographicHash::hash(bytes,QCryptographicHash::Sha256);};
            assert(rebuilt.rows.size()==1&&rebuilt.columns==direct.columns&&rebuilt.columnTypes==direct.columnTypes&&digest(rebuilt.rows[0])==digest(direct.rows[0]));
            std::cout<<"Original freshly posted ranked receipt recovered: one exact typed row verified\n";

            const auto first=counts();
            assert(first[4].toLongLong()==before[4].toLongLong()+1&&first[5].toLongLong()==before[5].toLongLong()+1);
            // Inspect the exact first open item and its generated article.
            assert(q.exec("SELECT OPgenEAN,Adressen_ID,PersonalNr,BuTyp,Summe FROM tblOP WHERE ReNr="+QString::number(number))&&q.next());
            const auto openBarcode=q.value(0).toString();assert(!openBarcode.isEmpty()&&q.value(1).toDouble()==expectedAddress&&q.value(2).toDouble()==expectedOperator&&q.value(3).toDouble()==saleType&&q.value(4).toLongLong()==total&&!q.next());q.finish();
            assert(q.exec("SELECT ArtikelNr,Adressen_ID,OPEAN,EAN,ReNrOP,VKP FROM tblArtikel WHERE ReNrOP="+QString::number(number)+" AND OPEAN IS NOT NULL")&&q.next());
            const auto openArticle=q.value(0).toLongLong();
            assert(q.value(0).toDouble()==firstOpenKey&&q.value(1).toDouble()==expectedAddress&&q.value(2).toString()==openBarcode&&q.value(3).toString()==openBarcode&&q.value(4).toLongLong()==number&&std::abs(q.value(5).toDouble()-total/10000.0)<1e-10&&!q.next());q.finish();
            const auto stableHeader=tableDigest("tblRechnungskopf"),stableArticle=tableDigest("tblArtikel"),stableBasket=tableDigest("tblBon"),stableLastReceipt=tableDigest("tblLtztRe"),stablePool=tableDigest("tblTmpArtNrOP");
            const auto tailRows=[&](const QString& table,const QString& columns,int rows) {
                QVector<QVariantList> result;
                assert(q.exec("SELECT "+columns+" FROM ["+table+"] ORDER BY rowid DESC LIMIT "+QString::number(rows)));
                while(q.next()){QVariantList row;for(int i=0;i<q.record().count();++i)row.append(q.value(i));result.append(row);}
                assert(result.size()==rows);q.finish();return result;
            };
            const QString journalColumns="Adressen_ID,BonID,PersonalNr,ReNr,ArtikelNr,Preis,Bezeichnung,Menge,Summe,BuTyp,offen,bez_am";
            const QString detailColumns="BonID,ReNr,ArtikelNr,Bezeichnung,Preis,Menge,Summe,Adressen_ID";
            const auto firstJournal=tailRows("tblJournal",journalColumns,6),firstDetail=tailRows("tblRechnungenDetails",detailColumns,1);
            auto* retry=form.findChild<QPushButton*>("access-control-TB");
            std::cerr<<"Retry UI visible="<<retry->isVisible()<<" enabled="<<retry->isEnabled()<<" next receipt matches first="<<(root->item("nextReNr").asNumber()==number)<<"\n";
            assert(retry&&retry->isVisible()&&retry->isEnabled());
            expectPrinter=true;dismiss.start(1);retry->click();dismiss.stop();expectPrinter=false;
            const auto secondOutcome=form.eventResult("control:TB:Click");const auto second=counts();
            std::cerr<<"Retry status="<<(secondOutcome?static_cast<int>(secondOutcome->status):-1)<<" error="<<(secondOutcome?secondOutcome->errorNumber:0)<<" line="<<(secondOutcome?secondOutcome->line:0)<<" printer dialogs="<<printerDialogs<<" other dialogs="<<unexpected<<" deltas:";
            for(int i=0;i<second.size();++i)std::cerr<<" "<<second[i].toLongLong()-first[i].toLongLong();
            std::cerr<<"\n";
            assert(secondOutcome&&secondOutcome->status==VbaExecutionStatus::Error&&secondOutcome->errorNumber==3022&&secondOutcome->line==2094&&printerDialogs==0&&!outputConfigured&&!unexpected);
            const QVariantList expectedDeltas{6,1,0,0,1,0,0};for(int i=0;i<second.size();++i)assert(second[i].toLongLong()-first[i].toLongLong()==expectedDeltas[i].toLongLong());
            assert(tableDigest("tblRechnungskopf")==stableHeader&&tableDigest("tblArtikel")==stableArticle&&tableDigest("tblBon")==stableBasket&&tableDigest("tblLtztRe")==stableLastReceipt);
            assert(tailRows("tblJournal",journalColumns,6)==firstJournal&&tailRows("tblRechnungenDetails",detailColumns,1)==firstDetail);
            assert(q.exec("SELECT OPgenEAN,Adressen_ID,PersonalNr,BuTyp,ReNr,Summe FROM tblOP ORDER BY rowid DESC LIMIT 1")&&q.next());
            const auto secondBarcode=q.value(0).toString();assert(!secondBarcode.isEmpty()&&q.value(1).toDouble()==expectedAddress&&q.value(2).toDouble()==expectedOperator&&q.value(3).toDouble()==saleType&&q.value(4).toLongLong()==number&&q.value(5).toLongLong()==total);q.finish();
            assert(q.prepare("SELECT count(*) FROM tblArtikel WHERE OPEAN=?"));q.addBindValue(secondBarcode);assert(q.exec()&&q.next());const auto matches=q.value(0).toInt();q.finish();
            assert(secondBarcode==openBarcode&&matches==1&&tableDigest("tblTmpArtNrOP")==stablePool);
            assert(q.exec("SELECT count(*),count(DISTINCT OP_ID) FROM tblOP WHERE ReNr="+QString::number(number))&&q.next()&&q.value(0).toInt()==2&&q.value(1).toInt()==2);q.finish();
            assert(q.exec("SELECT count(*) FROM tblRechnungskopf WHERE ReNr="+QString::number(number))&&q.next()&&q.value(0).toInt()==1);q.finish();
            assert(q.exec("SELECT count(*) FROM tblArtikel WHERE ArtikelNr="+QString::number(openArticle))&&q.next()&&q.value(0).toInt()==1);q.finish();

        } else {
            assert(q.exec("SELECT Preis,Summe,ReNr FROM (SELECT rowid,Preis,Summe,ReNr FROM tblJournal ORDER BY rowid DESC LIMIT 6) ORDER BY rowid"));
            for(const auto amount:{total,total,tender,change}){assert(q.next()&&q.value(2).toLongLong()==number);ticks(1,amount);}
            for(int i=0;i<2;++i)assert(q.next()&&q.value(0).isNull()&&q.value(1).isNull());assert(!q.next()&&!q.lastError().isValid());q.finish();
        }
        assert(form.close());
    }
    assert(db.rollback()&&cashRowDigest(db)==original&&extraDigest()==beforeExtra);
    if(invoice) {
        std::cout<<"Original exact barcode invoice: posting verified, direct legacy printer refused without dialog, basket retained and rollback verified\n";
        std::cout<<"Original invoice retry after direct printer refusal: duplicate six journal rows, one detail and one open item; header rejected, one generated article retained; rollback verified\n";
    }
    else std::cout<<"Original exact barcode cash sale: "<<(package?"package":"unit")<<" EAN, independent price/quantity, six journal rows, invoice and empty basket verified; rollback verified\n";
    }
}


void verifyOriginalParkingWorkflow(QSqlDatabase db,const QString& formName,const QByteArray& definition,const QByteArray& code) {
    using namespace linaccess;
    const auto original=cashRowDigest(db);
    const auto tableDigest=[&](const QString& name) {
        QCryptographicHash hash(QCryptographicHash::Sha256);QSqlQuery q(db);
        assert(q.exec("SELECT sql FROM sqlite_schema WHERE name='"+name+"' AND type='table'")&&q.next());hash.addData(q.value(0).toByteArray());q.finish();
        assert(q.exec("SELECT rowid,* FROM ["+name+"] ORDER BY rowid"));
        while(q.next()){QByteArray bytes;QDataStream stream(&bytes,QIODevice::WriteOnly);stream<<qint32(q.record().count());for(int i=0;i<q.record().count();++i)stream<<q.value(i);assert(stream.status()==QDataStream::Ok);hash.addData(bytes);}q.finish();return hash.result();
    };
    const auto parkingBefore=tableDigest("tblBonParkplatz"),tempBefore=tableDigest("tblBonParken");
    const auto journalBefore=tableDigest("tblJournal"),detailsBefore=tableDigest("tblRechnungenDetails"),headersBefore=tableDigest("tblRechnungskopf");
    assert(db.transaction());
    {
        QMainWindow window;auto* toolbar=window.addToolBar("Project");toolbar->addAction("Test command");toolbar->setEnabled(false);auto* menu=window.menuBar();menu->addMenu("Project")->addAction(toolbar->actions().first());menu->setEnabled(false);
        AccessFormPreview form(formName,definition,code,db,&window);form.show();QApplication::setActiveWindow(&form);QApplication::processEvents();
        const auto opened=form.eventResult("OnOpen"),loaded=form.eventResult("OnLoad");assert(opened&&opened->status==VbaExecutionStatus::Completed&&loaded&&loaded->status==VbaExecutionStatus::Completed);
        auto root=makePreviewFormObject(form);QSqlQuery q(db);
        assert(q.exec("SELECT COUNT(*) FROM tblBon")&&q.next()&&q.value(0).toInt()==0);q.finish();
        assert(q.exec("SELECT PersonalNr FROM tblAnmeldeJournal WHERE Status='angemeldet' ORDER BY Zeitpunkt DESC LIMIT 1")&&q.next());const auto expectedOperator=q.value(0).toLongLong();q.finish();
        const auto observedOperator=root->item("BedienerTmp");assert(observedOperator.kind!=VbaValue::Kind::Null&&observedOperator.kind!=VbaValue::Kind::Error&&observedOperator.asNumber()==expectedOperator);
        auto address=root->member("Controls",{VbaValue::string("cmboAdressen")}).object;
        auto addressValue=address->member("Value",{});if(addressValue.kind==VbaValue::Kind::Null||addressValue.kind==VbaValue::Kind::Empty) {
            assert(q.exec("SELECT AdressenID_P FROM tblAdressen ORDER BY AdressenID_P LIMIT 1")&&q.next());const auto key=q.value(0).toLongLong();q.finish();address->assign("Value",VbaValue::longInteger(key));addressValue=address->member("Value",{});
        }
        assert(addressValue.kind!=VbaValue::Kind::Null&&addressValue.kind!=VbaValue::Kind::Error);const auto expectedAddress=addressValue.asNumber();
        assert(q.exec("SELECT BuTyp_ID FROM tblBuchungstyp WHERE Art='Barverkauf' AND Geldfluss=-1 AND Warenfluss=-1 AND EK=0 AND NegativBuchung=0 AND offen=0")&&q.next());const auto cashType=q.value(0).toLongLong();assert(!q.next());q.finish();
        root->assignItem("cmboBuTyp",VbaValue::longInteger(cashType));
        const bool package=false;const auto barcodeColumn=QString("a.EAN");
        const auto candidate="SELECT a.ArtikelNr,"+barcodeColumn+",a.VKP,a.EinhVKGeb FROM tblArtikel a WHERE "+barcodeColumn+" IS NOT NULL AND "+barcodeColumn+"<>'' AND "+barcodeColumn+" NOT GLOB '*[^0-9]*' AND length("+barcodeColumn+")<32 AND a.VKP>0 AND a.NegBuch=0 AND coalesce(a.ReNrOP,0)=0 AND a.Adressen_ID IS NULL AND (SELECT count(*) FROM tblArtikel x WHERE x.EAN="+barcodeColumn+" OR x.GebEAN="+barcodeColumn+" OR x.OPEAN="+barcodeColumn+")=1"+(package?" AND a.EinhVKGeb>1 AND a.EinhVKGeb=CAST(a.EinhVKGeb AS INTEGER) AND a.EAN<>a.GebEAN":"")+" ORDER BY a.ArtikelNr";
        assert(q.exec(candidate));qint64 article=0,price=0,quantity=0;QString barcode;
        while(q.next()){const double sourcePrice=q.value(2).toDouble();const auto cents=std::llround(sourcePrice*100);const auto units=package?q.value(3).toLongLong():1;if(cents>0&&cents<100000000&&std::abs(sourcePrice*100-cents)<1e-7&&units>0&&units<=1000){article=q.value(0).toLongLong();price=cents*100;quantity=units;barcode=q.value(1).toString();break;}}
        q.finish();assert(!barcode.isEmpty()&&price>0&&quantity>0);const auto total=price*quantity;
        auto* editor=form.findChild<QLineEdit*>("access-control-Andere");assert(editor&&editor->isVisible()&&editor->isEnabled());QApplication::setActiveWindow(&form);editor->setFocus();QApplication::processEvents();assert(editor->hasFocus());editor->selectAll();
        int unexpected=0,printerDialogs=0;bool expectPrinter=false;QTimer dismiss;
        QObject::connect(&dismiss,&QTimer::timeout,&form,[&]{
            if(auto* printer=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget());printer&&expectPrinter){++printerDialogs;printer->reject();}
            else if(auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());dialog&&dialog!=&form){++unexpected;dialog->reject();}
        });dismiss.start(1);
        QTest::keyClicks(editor,barcode);assert(editor->text()==barcode);QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();drainNativeKeys();dismiss.stop();
        const auto event=form.eventResult("control:Andere:AfterUpdate");if(!event||event->status!=VbaExecutionStatus::Completed||unexpected)std::cerr<<"Original barcode event status="<<(event?static_cast<int>(event->status):-1)<<" error="<<(event?event->errorNumber:0)<<" line="<<(event?event->line:0)<<" dialogs="<<unexpected<<'\n';
        assert(event&&event->status==VbaExecutionStatus::Completed&&!unexpected);
        assert(q.exec("SELECT ArtikelNr,PersonalNr,Adressen_ID,Menge,Preis,Summe FROM tblBon ORDER BY BonID")&&q.next());
        assert(q.value(0).toLongLong()==article&&q.value(1).toLongLong()==expectedOperator&&q.value(2).toDouble()==expectedAddress&&q.value(3).toDouble()==quantity&&q.value(4).userType()==QMetaType::LongLong&&q.value(4).toLongLong()==price&&q.value(5).userType()==QMetaType::LongLong&&q.value(5).toLongLong()==total&&!q.next());q.finish();

        auto* park=form.findChild<QPushButton*>("access-control-BelParken");
        auto* retrieve=form.findChild<QPushButton*>("access-control-GepBelhol");assert(park&&retrieve);
        const auto initialGroup=root->item("ZahlTmpWeiter").asNumber();const auto group=static_cast<qint64>(initialGroup-1);
        assert(initialGroup==-1);
        assert(q.exec("SELECT count(*) FROM tblBonParkplatz WHERE ZahlTmp="+QString::number(group))&&q.next()&&q.value(0).toInt()==0);q.finish();
        const auto columns=QString("ArtikelNr,PersonalNr,Adressen_ID,Menge,Preis,Summe,BuTyp,NegBuch,EKOpt,EKP,offen");
        const auto rowValues=[&](const QString& table,const QString& where) {
            assert(q.exec("SELECT "+columns+" FROM ["+table+"] "+where)&&q.next());QVariantList values;for(int i=0;i<q.record().count();++i)values.append(q.value(i));assert(!q.next());q.finish();return values;
        };
        const auto expectedRow=rowValues("tblBon","");
        const auto checkedSourceRow=[&](const QString& table,const QString& where) {
            assert(q.exec("SELECT ArtikelNr,PersonalNr,Adressen_ID,Menge,Preis,Summe FROM ["+table+"] "+where)&&q.next());
            assert(q.value(0).toLongLong()==article&&q.value(1).toLongLong()==expectedOperator&&q.value(2).toDouble()==expectedAddress&&q.value(3).toDouble()==quantity);
            assert(q.value(4).toLongLong()==price&&q.value(5).toLongLong()==total&&q.value(4).userType()==QMetaType::LongLong&&q.value(5).userType()==QMetaType::LongLong);
            assert(!q.next());q.finish();assert(rowValues(table,where)==expectedRow);
        };
        // Parking uses the unchanged original button handler and actual DAO
        // AddNew/Update, followed by its original basket-deletion handler.
        std::cerr<<"Parking start visible="<<park->isVisible()<<" enabled="<<park->isEnabled()<<"\n";
        assert(park->isVisible()&&park->isEnabled());
        dismiss.start(1);park->click();dismiss.stop();
        auto parked=form.eventResult("control:BelParken:Click");
        std::cerr<<"Parking result status="<<(parked?static_cast<int>(parked->status):-1)<<" error="<<(parked?parked->errorNumber:0)<<" line="<<(parked?parked->line:0)<<" dialogs="<<unexpected<<'\n';
        assert(parked&&parked->status==VbaExecutionStatus::Completed&&!unexpected);
        assert(root->item("ZahlTmpWeiter").asNumber()==group);
        assert(cashRowDigest(db)==original);
        checkedSourceRow("tblBonParkplatz","WHERE ZahlTmp="+QString::number(group));
        assert(q.exec("SELECT count(*) FROM tblBonParkplatz")&&q.next()&&q.value(0).toInt()==2);q.finish();
        // Open the actual parking document via the existing form's button.
        assert(retrieve->isVisible()&&retrieve->isEnabled());
        // This is a legitimate modeless document, not an unexpected modal.
        retrieve->click();QApplication::processEvents();
        auto openedParking=form.eventResult("control:GepBelhol:Click");
        std::cerr<<"Parking open status="<<(openedParking?static_cast<int>(openedParking->status):-1)<<" error="<<(openedParking?openedParking->errorNumber:0)<<" line="<<(openedParking?openedParking->line:0)<<'\n';
        assert(openedParking&&openedParking->status==VbaExecutionStatus::Completed);
        QPointer<AccessFormPreview> parking;
        for(auto* widget:QApplication::topLevelWidgets())if(auto* candidate=dynamic_cast<AccessFormPreview*>(widget);candidate&&candidate!=&form&&candidate->isVisible()) {
            if(makePreviewFormObject(*candidate)->member("Name",{}).asText()=="frmBonParkplatz"){assert(!parking);parking=candidate;}
        }
        assert(parking);auto parkingRoot=makePreviewFormObject(*parking);
        auto* selector=parking->findChild<QComboBox*>("access-record-selector");assert(selector);
        bool found=false;for(int i=1;i<selector->count();++i){selector->setCurrentIndex(i);const auto value=parkingRoot->item("ZahlTmp");if(value.kind!=VbaValue::Kind::Null&&value.kind!=VbaValue::Kind::Error&&value.asNumber()==group){found=true;break;}}
        assert(found);
        // Original saved layout hides the group-key control. Exercise its
        // unchanged selection procedure explicitly, then the actual restore button.
        std::vector<VbaValue> none;const auto selection=parking->executeProcedure("ZahlTmp_Click",none);assert(selection.status==VbaExecutionStatus::Completed&&parkingRoot->item("Auswahl").asNumber()==group);
        const auto number=root->item("nextReNr").asNumber();assert(parkingRoot->item("nextReNr").asNumber()==number);
        auto* restore=parking->findChild<QPushButton*>(QString::fromUtf8("access-control-übernehmen"));assert(restore&&restore->isVisible()&&restore->isEnabled());
        // Click the actual visible button. Native execution keeps the
        // closed document alive until the handler has finished.
        dismiss.start(1);restore->click();dismiss.stop();
        const auto restored=parking ? parking->eventResult(QString::fromUtf8("control:übernehmen:Click")) : std::nullopt;
        std::cerr<<"Parking restore status="<<(restored?static_cast<int>(restored->status):-1)<<" error="<<(restored?restored->errorNumber:0)<<" line="<<(restored?restored->line:0)<<'\n';
        assert(restored&&restored->status==VbaExecutionStatus::Completed&&!unexpected);
        QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete);assert(!parking || !parking->isVisible());
        checkedSourceRow("tblBonParken","WHERE ZahlTmp="+QString::number(group));
        checkedSourceRow("tblBon","");
        // Compare both exact original saved basket QueryDefs against their
        // actual reconstructed visual SQL while the unchanged original
        // barcode/parking handlers have populated the basket. No physical
        // source edits or synthetic SQL rows are introduced by this check.
        const auto typedDigest=[](const QVariantList& row){
            QByteArray bytes;QDataStream stream(&bytes,QIODevice::WriteOnly);stream<<row;
            return QCryptographicHash::hash(bytes,QCryptographicHash::Sha256);
        };
        for(const auto& name:QStringList{"qryBon2","qryBon"}){
            const auto source=accessQuerySource(db,name);const auto visual=nativeQueryDesignFromSql(db,source);assert(visual);
            const auto left=executeAccessQueryPlan(db,compileAccessQuery(source),{}),right=executeAccessQueryPlan(db,compileAccessQuery(visual->sql),{});
            assert(left.columns==right.columns&&left.columnTypes==right.columnTypes&&left.rows.size()==1&&right.rows.size()==1);
            assert(typedDigest(left.rows[0])==typedDigest(right.rows[0]));
            std::cout<<"Original restored basket query "<<name.toStdString()<<": one populated exact typed row verified\n";
        }
        assert(q.exec("SELECT ReNr FROM tblBon")&&q.next()&&q.value(0).toDouble()==number&&!q.next());q.finish();
        assert(tableDigest("tblBonParkplatz")==parkingBefore);
        assert(tableDigest("tblJournal")==journalBefore&&tableDigest("tblRechnungenDetails")==detailsBefore&&tableDigest("tblRechnungskopf")==headersBefore);
        assert(form.close());
    }
    assert(db.rollback()&&cashRowDigest(db)==original&&tableDigest("tblBonParkplatz")==parkingBefore&&tableDigest("tblBonParken")==tempBefore);
    std::cout<<"Original parking workflow: native barcode, park, restore, and rollback verified\n";
}

void verifyOriginalOpenItemSettlement(QSqlDatabase db,const QString& formName,const QByteArray& definition,const QByteArray& code) {
    using namespace linaccess;
    const auto original=cashRowDigest(db);
    const auto tableDigest=[&](const QString& name){
        QCryptographicHash hash(QCryptographicHash::Sha256);QSqlQuery q(db);
        assert(q.exec("SELECT sql FROM sqlite_schema WHERE name='"+name+"' COLLATE NOCASE AND type='table'")&&q.next());hash.addData(q.value(0).toByteArray());q.finish();
        assert(q.exec("SELECT rowid,* FROM ["+name+"] ORDER BY rowid"));
        while(q.next()){QByteArray bytes;QDataStream stream(&bytes,QIODevice::WriteOnly);stream<<qint32(q.record().count());for(int i=0;i<q.record().count();++i)stream<<q.value(i);assert(stream.status()==QDataStream::Ok);hash.addData(bytes);}q.finish();return hash.result();
    };
    const auto beforeArticle=tableDigest("tblArtikel"),beforeOP=tableDigest("tblOP"),beforePool=tableDigest("tblTmpArtNrOP"),beforeLast=tableDigest("tblLtztRe"),beforeBonOP=tableDigest("tblBonOP");
    assert(db.transaction());
    {
        QMainWindow window;auto* toolbar=window.addToolBar("Project");toolbar->addAction("Test command");toolbar->setEnabled(false);auto* menu=window.menuBar();menu->addMenu("Project")->addAction(toolbar->actions().first());menu->setEnabled(false);
        AccessFormPreview form(formName,definition,code,db,&window);form.show();QApplication::setActiveWindow(&form);QApplication::processEvents();
        const auto opened=form.eventResult("OnOpen"),loaded=form.eventResult("OnLoad");assert(opened&&opened->status==VbaExecutionStatus::Completed&&loaded&&loaded->status==VbaExecutionStatus::Completed);
        auto root=makePreviewFormObject(form);QSqlQuery q(db);
        assert(q.exec("SELECT count(*) FROM tblBon")&&q.next()&&q.value(0).toInt()==0);q.finish();
        assert(q.exec("SELECT PersonalNr FROM tblAnmeldeJournal WHERE Status='angemeldet' ORDER BY Zeitpunkt DESC LIMIT 1")&&q.next());const auto expectedOperator=q.value(0).toLongLong();q.finish();
        assert(root->item("BedienerTmp").asNumber()==expectedOperator);
        // Existing original open invoice and generated article, linked by
        // actual physical identifiers and matching exact amounts. Do not
        // create a fabricated open item or copy a credential.
        assert(q.exec("SELECT a.ArtikelNr,a.OPEAN,a.VKP,a.Adressen_ID,a.ReNrOP,h.Summe,p.vergeben FROM tblArtikel a JOIN tblRechnungskopf h ON h.ReNr=a.ReNrOP JOIN tblOP o ON o.ReNr=h.ReNr JOIN tblTmpArtNrOP p ON p.ArtNrOP=a.ArtikelNr WHERE a.ReNrOP>0 AND h.offen<>0 AND a.OPEAN IS NOT NULL AND a.OPEAN<>'' AND a.OPEAN NOT GLOB '*[^0-9]*' AND a.EAN=a.OPEAN AND length(a.OPEAN)<32 AND a.VKP>0 AND a.Adressen_ID=h.Adressen_ID AND o.Adressen_ID=h.Adressen_ID AND o.Summe=h.Summe AND abs(a.VKP*10000-h.Summe)<0.001 AND (SELECT count(*) FROM tblArtikel x WHERE x.EAN=a.OPEAN OR x.GebEAN=a.OPEAN OR x.OPEAN=a.OPEAN)=1 AND (SELECT count(*) FROM tblOP x WHERE x.ReNr=h.ReNr)=1 AND a.NegBuch=0 AND a.Menge=1 AND a.EinhVKGeb=1 AND EXISTS(SELECT 1 FROM tblAdressen d WHERE d.AdressenID_P=a.Adressen_ID) AND EXISTS(SELECT 1 FROM tblJournal j WHERE j.ReNr=h.ReNr AND j.bez_am IS NULL) ORDER BY a.ArtikelNr"));
        qint64 article=0,oldReceipt=0,amount=0,address=0;QString barcode;bool poolAlreadyZero=false;
        while(q.next()){const auto cents=std::llround(q.value(2).toDouble()*100);if(cents>0&&cents<100000000&&std::abs(q.value(2).toDouble()*100-cents)<1e-7&&q.value(5).toLongLong()==cents*100) {
            article=q.value(0).toLongLong();barcode=q.value(1).toString();address=q.value(3).toLongLong();oldReceipt=q.value(4).toLongLong();amount=q.value(5).toLongLong();poolAlreadyZero=q.value(6).toInt()==0;break;}}
        q.finish();assert(!barcode.isEmpty()&&amount>0);
        const auto oldRows=[&](const QString& table,const QString& where) {
            QVector<QVariantList> result;
            assert(q.exec("SELECT rowid,* FROM ["+table+"] "+where+" ORDER BY rowid"));
            while(q.next()){QVariantList row;for(int i=0;i<q.record().count();++i)row.append(q.value(i));result.append(row);}
            q.finish();return result;
        };
        const auto oldHeader=oldRows("tblRechnungskopf","WHERE ReNr="+QString::number(oldReceipt)),oldJournal=oldRows("tblJournal","WHERE ReNr="+QString::number(oldReceipt));
        assert(oldHeader.size()==1&&!oldJournal.isEmpty());
        assert(q.exec("SELECT (SELECT count(*) FROM tblJournal),(SELECT count(*) FROM tblRechnungenDetails),(SELECT count(*) FROM tblRechnungskopf),(SELECT count(*) FROM tblArtikel),(SELECT max(ReNr) FROM tblRechnungskopf)")&&q.next());
        const auto journalCount=q.value(0).toLongLong(),detailCount=q.value(1).toLongLong(),headerCount=q.value(2).toLongLong(),articleCount=q.value(3).toLongLong(),number=q.value(4).toLongLong()+1;q.finish();
        assert(q.exec("SELECT BuTyp_ID FROM tblBuchungstyp WHERE BuTyp_ID=4 AND Geldfluss=-1")&&q.next()&&!q.next());q.finish();
        // Begin with the original invoice's real customer already selected;
        // the unchanged barcode handler still chooses the OP payment type.
        root->assignItem("cmboAdressen",VbaValue::longInteger(address));
        auto* editor=form.findChild<QLineEdit*>("access-control-Andere");assert(editor&&editor->isVisible()&&editor->isEnabled());QApplication::setActiveWindow(&form);editor->setFocus();QApplication::processEvents();assert(editor->hasFocus());editor->selectAll();
        int unexpected=0;QTimer dismiss;QObject::connect(&dismiss,&QTimer::timeout,&form,[&] {if(auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());dialog&&dialog!=&form){++unexpected;dialog->reject();}});
        dismiss.start(1);QTest::keyClicks(editor,barcode);assert(editor->text()==barcode);QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();drainNativeKeys();dismiss.stop();
        auto event=form.eventResult("control:Andere:AfterUpdate");
        std::cerr<<"Open-item barcode status="<<(event?static_cast<int>(event->status):-1)<<" error="<<(event?event->errorNumber:0)<<" line="<<(event?event->line:0)<<" dialogs="<<unexpected<<'\n';
        assert(event&&event->status==VbaExecutionStatus::Completed&&!unexpected);
        assert(root->item("cmboBuTyp").asNumber()==4&&root->item("cmboAdressen").asNumber()==address&&root->item("ReNrOP").asNumber()==oldReceipt);
        assert(q.exec("SELECT ArtikelNr,Adressen_ID,PersonalNr,Menge,Preis,Summe FROM tblBon")&&q.next());
        assert(q.value(0).toLongLong()==article&&q.value(1).toLongLong()==address&&q.value(2).toLongLong()==expectedOperator&&q.value(3).toDouble()==1&&q.value(4).toLongLong()==amount&&q.value(5).toLongLong()==amount&&!q.next());q.finish();
        assert(root->item("nextReNr").asNumber()==number);
        const auto tender=amount+10000;root->assignItem("gegeben",VbaValue::currency(tender));
        const auto change=root->item("Rueckgeld");assert(change.kind==VbaValue::Kind::Currency&&change.currencyUnits==amount-tender);
        auto* bar=form.findChild<QPushButton*>("access-control-BAR");assert(bar&&bar->isVisible()&&bar->isEnabled());
        // Observe the existing UI/cursor snapshot at original source
        // checkpoints, without re-evaluating the calculated value or adding
        // SQL/VBA calls inside the handler.
        const auto owning=[](QWidget* widget)->AccessFormPreview* {
            for(;widget;widget=widget->parentWidget())if(auto* doc=dynamic_cast<AccessFormPreview*>(widget))return doc;
            return nullptr;
        };
        QWidget* parentValue=nullptr;AccessFormPreview* child=nullptr;
        for(auto* widget:form.findChildren<QWidget*>()) {
            if(widget->objectName()=="access-control-ReNrOP"&&owning(widget)==&form)parentValue=widget;
            if(auto* doc=dynamic_cast<AccessFormPreview*>(widget);doc&&doc->documentName().compare("ufrmBon",Qt::CaseInsensitive)==0)child=doc;
        }
        assert(parentValue&&child);
        QComboBox* selector=nullptr;
        for(auto* combo:child->findChildren<QComboBox*>())if(combo->objectName()=="access-record-selector"&&owning(combo)==child)selector=combo;
        assert(selector);
        auto childObject=makePreviewFormObject(*child);
        auto beforeCursor=childObject->member("Recordset",{}).object;
        assert(!beforeCursor->member("BOF",{}).truthy()&&!beforeCursor->member("EOF",{}).truthy());
        struct DisplayState {int index,slotCount,kind,error;bool null;};
        QMap<int,DisplayState> display;
        {
            VbaDebuggerSession observer([&](const VbaDebugPause& pause){
                if(pause.reason==VbaDebugReason::Breakpoint&&!pause.frames.empty()) {
                    display.insert(pause.frames.back().line,{selector->currentIndex(),selector->count(),
                        parentValue->property("la_vba_kind").toInt(),parentValue->property("la_calculation_error").toInt(),
                        parentValue->property("la_null").toBool()});
                }
                return VbaDebugAction::Continue;
            });
            const auto source=decodeVbaSource(code).toStdString();
            for(int line:{450,454,494,652,654,656,657,496,503,507})observer.setBreakpoint(source,line);
            dismiss.start(1);bar->click();dismiss.stop();
        }
        for(int line:{450,454,494,652,654,656}) {
            assert(display.contains(line));const auto state=display.value(line);
            assert(state.index==1&&state.slotCount==2&&!state.null&&state.error==0&&state.kind!=static_cast<int>(VbaValue::Kind::Null));
        }
        for(int line:{657,496,503,507}) {
            assert(display.contains(line));const auto state=display.value(line);
            assert(state.index==0&&state.slotCount==1&&!state.null&&state.error==0&&state.kind==static_cast<int>(VbaValue::Kind::Number));
        }
        auto afterCursor=childObject->member("Recordset",{}).object;
        assert(afterCursor->member("BOF",{}).truthy()&&afterCursor->member("EOF",{}).truthy());
        event=form.eventResult("control:BAR:Click");
        std::cerr<<"Open-item payment status="<<(event?static_cast<int>(event->status):-1)<<" error="<<(event?event->errorNumber:0)<<" line="<<(event?event->line:0)<<" dialogs="<<unexpected<<'\n';
        // The source deletes/requeries a read-only basket before building
        // the earlier-receipt UPDATE. Access 2002+ conversion guidance
        // distinguishes this unavailable control from a real Null.
        // The original IIf(IsError(...),-1,...) now supplies its own -1,
        // not an invented cached receipt. The next native error is the
        // later journal UPDATE; this is still not a settlement.
        assert(event&&event->status==VbaExecutionStatus::Error&&event->errorNumber==3146&&event->line==515&&!unexpected);
        const auto missingOldReceipt=root->item("ReNrOP");
        std::cerr<<"Open-item prior receipt kind="<<static_cast<int>(missingOldReceipt.kind)<<'\n';
        assert(missingOldReceipt.kind==VbaValue::Kind::Number&&missingOldReceipt.asNumber()==-1);
        assert(root->item("AnzDSufrmBon").asNumber()==0);
        assert(q.exec("SELECT (SELECT count(*) FROM tblJournal),(SELECT count(*) FROM tblRechnungenDetails),(SELECT count(*) FROM tblRechnungskopf),(SELECT count(*) FROM tblArtikel),(SELECT count(*) FROM tblBon)")&&q.next());
        assert(q.value(0).toLongLong()==journalCount+6&&q.value(1).toLongLong()==detailCount+1&&q.value(2).toLongLong()==headerCount+1&&q.value(3).toLongLong()==articleCount&&q.value(4).toInt()==0);q.finish();
        assert(q.exec("SELECT Summe,gegeben,[zurück],Adressen_ID,PersonalNr,BuTyp FROM tblRechnungskopf WHERE ReNr="+QString::number(number))&&q.next());
        assert(q.value(0).userType()==QMetaType::LongLong&&q.value(0).toLongLong()==amount&&std::abs(q.value(1).toDouble()-tender/10000.0)<1e-12&&std::abs(q.value(2).toDouble()-(amount-tender)/10000.0)<1e-12&&q.value(3).toLongLong()==address&&q.value(4).toLongLong()==expectedOperator&&q.value(5).toLongLong()==4&&!q.next());q.finish();
        assert(q.exec("SELECT ArtikelNr,Adressen_ID,Preis,Summe,Menge FROM tblRechnungenDetails WHERE ReNr="+QString::number(number))&&q.next());
        assert(q.value(0).toLongLong()==article&&q.value(1).toLongLong()==address&&q.value(2).toLongLong()==amount&&q.value(3).toLongLong()==amount&&q.value(4).toLongLong()==1&&!q.next());q.finish();
        // A new payment receipt has already been written, but the prior
        // open invoice, old journal, generated article and allocator are
        // untouched. The failure is an original-source boundary, not a
        // successful settlement.
        assert(oldRows("tblRechnungskopf","WHERE ReNr="+QString::number(oldReceipt))==oldHeader);
        assert(oldRows("tblJournal","WHERE ReNr="+QString::number(oldReceipt))==oldJournal);
        assert(tableDigest("tblArtikel")==beforeArticle&&tableDigest("tblTmpArtNrOP")==beforePool&&tableDigest("tblOP")==beforeOP);
        const auto verifyTemporary=[&](const QString& name,bool closedLine) {
            QSqlQuery declaration(db);assert(declaration.prepare("SELECT name,type FROM pragma_table_info(?) WHERE name IN ('Preis','Summe','Adressen_ID','Bezeichnung','ArtikelNr','Menge') ORDER BY name"));declaration.addBindValue(name);assert(declaration.exec());
            QMap<QString,QString> types;while(declaration.next())types.insert(declaration.value(0).toString(),declaration.value(1).toString().toUpper());declaration.finish();assert(types.size()==6);
            assert(q.exec("SELECT ArtikelNr,Adressen_ID,Preis,Summe"+QString(closedLine?",offen":"")+" FROM ["+name+"]")&&q.next());
            assert(types["Preis"]=="CURRENCY_TICKS"&&types["Summe"]=="DOUBLE");
            assert(types["Adressen_ID"]=="INTEGER4");
            assert(types["Bezeichnung"]=="VARCHAR(255)"&&types["ArtikelNr"]=="INTEGER4"&&types["Menge"]=="DOUBLE");
            assert(q.value(0).toLongLong()==article&&q.value(1).toLongLong()==address&&q.value(2).userType()==QMetaType::LongLong&&q.value(2).toLongLong()==amount&&q.value(3).userType()==QMetaType::Double&&std::abs(q.value(3).toDouble()-amount/10000.0)<1e-10);
            if(closedLine)assert(!q.value(4).isNull()&&q.value(4).toLongLong()==0);assert(!q.next());q.finish();
            auto dao=makeDaoDatabase(db);auto table=dao->member("TableDefs",{VbaValue::string(name.toStdString())}).object;
            assert(table->member("Fields",{VbaValue::string("Preis")}).object->member("Type",{}).asNumber()==5&&table->member("Fields",{VbaValue::string("Summe")}).object->member("Type",{}).asNumber()==7);
            const auto customerField=table->member("Fields",{VbaValue::string("Adressen_ID")}).object;
            assert(customerField->member("Type",{}).asNumber()==4&&customerField->member("Size",{}).asNumber()==4);
            const auto labelField=table->member("Fields",{VbaValue::string("Bezeichnung")}).object;
            assert(labelField->member("Type",{}).asNumber()==10&&labelField->member("Size",{}).asNumber()==255);
            assert(table->member("Fields",{VbaValue::string("ArtikelNr")}).object->member("Type",{}).asNumber()==4&&table->member("Fields",{VbaValue::string("Menge")}).object->member("Type",{}).asNumber()==7);
            QSqlQuery originalLabel(db);assert(originalLabel.prepare("SELECT Bezeichnung FROM tblArtikel WHERE ArtikelNr=?"));originalLabel.addBindValue(article);assert(originalLabel.exec()&&originalLabel.next());const auto expectedLabel=originalLabel.value(0).toString();assert(!originalLabel.next());originalLabel.finish();

            auto rows=dao->member("OpenRecordset",{VbaValue::string(name.toStdString())}).object;
            const auto money=rows->item("Preis"),total=rows->item("Summe");
            const auto customer=rows->item("Adressen_ID");
            assert(customer.kind==VbaValue::Kind::Number&&customer.numericType==VbaValue::NumericType::Long&&customer.asNumber()==address);
            assert(QString::fromStdString(rows->item("Bezeichnung").asText())==expectedLabel&&rows->item("ArtikelNr").numericType==VbaValue::NumericType::Long&&rows->item("ArtikelNr").asNumber()==article&&rows->item("Menge").numericType==VbaValue::NumericType::Double);

            assert(money.kind==VbaValue::Kind::Currency&&money.currencyUnits==amount&&total.kind==VbaValue::Kind::Number&&total.numericType==VbaValue::NumericType::Double&&std::abs(total.asNumber()-amount/10000.0)<1e-10);
            rows->member("Close",{});

        };
        verifyTemporary("tblBonOP",false);verifyTemporary("tblLtztRe",true);
        std::cout<<"Original make-table stored Currency, Double, Long and exact Text field size verified\n";
        assert(form.close());
    }
    assert(db.rollback()&&cashRowDigest(db)==original&&tableDigest("tblArtikel")==beforeArticle&&tableDigest("tblOP")==beforeOP&&tableDigest("tblTmpArtNrOP")==beforePool&&tableDigest("tblLtztRe")==beforeLast&&tableDigest("tblBonOP")==beforeBonOP);
    std::cout<<"Original open-item settlement boundary: barcode and type 4 verified, new payment posted, source fallback -1 after basket clear, old invoice still open; rollback verified\n";
}

void verifyOriginalQuickKeyBoundary(QSqlDatabase db,const QString& formName,const QByteArray& definition,const QByteArray& code) {
    using namespace linaccess;
    const auto original=cashRowDigest(db);
    assert(db.transaction());
    {
        QMainWindow window;auto* toolbar=window.addToolBar("Project");toolbar->addAction("Test command");toolbar->setEnabled(false);auto* menu=window.menuBar();menu->addMenu("Project")->addAction(toolbar->actions().first());menu->setEnabled(false);
        AccessFormPreview form(formName,definition,code,db,&window);form.show();QApplication::setActiveWindow(&form);QApplication::processEvents();
        const auto opened=form.eventResult("OnOpen"),loaded=form.eventResult("OnLoad");assert(opened&&opened->status==VbaExecutionStatus::Completed&&loaded&&loaded->status==VbaExecutionStatus::Completed);
        auto root=makePreviewFormObject(form);QSqlQuery q(db);
        assert(q.exec("SELECT COUNT(*) FROM tblBon")&&q.next()&&q.value(0).toInt()==0);q.finish();
        assert(q.exec("SELECT PersonalNr FROM tblAnmeldeJournal WHERE Status='angemeldet' ORDER BY Zeitpunkt DESC LIMIT 1")&&q.next());const auto expectedOperator=q.value(0).toLongLong();q.finish();
        const auto observedOperator=root->item("BedienerTmp");assert(observedOperator.kind!=VbaValue::Kind::Null&&observedOperator.kind!=VbaValue::Kind::Error&&observedOperator.asNumber()==expectedOperator);
        auto address=root->member("Controls",{VbaValue::string("cmboAdressen")}).object;
        auto addressValue=address->member("Value",{});if(addressValue.kind==VbaValue::Kind::Null||addressValue.kind==VbaValue::Kind::Empty) {
            assert(q.exec("SELECT AdressenID_P FROM tblAdressen ORDER BY AdressenID_P LIMIT 1")&&q.next());const auto key=q.value(0).toLongLong();q.finish();address->assign("Value",VbaValue::longInteger(key));addressValue=address->member("Value",{});
        }
        assert(addressValue.kind!=VbaValue::Kind::Null&&addressValue.kind!=VbaValue::Kind::Error);const auto expectedAddress=addressValue.asNumber();
        assert(q.exec("SELECT BuTyp_ID FROM tblBuchungstyp WHERE Art='Barverkauf' AND Geldfluss=-1 AND Warenfluss=-1 AND EK=0 AND NegativBuchung=0 AND offen=0")&&q.next());const auto cashType=q.value(0).toLongLong();assert(!q.next());q.finish();
        root->assignItem("cmboBuTyp",VbaValue::longInteger(cashType));

        // The original Form_Load sets button tags from the real article table.
        QPushButton* button=nullptr;QString key; qint64 expectedArticle=0,expectedPrice=0;
        for(int i=1;i<=14;++i){
            auto name="B"+QString::number(i);auto* candidate=form.findChild<QPushButton*>("access-control-"+name);
            if(!candidate||!candidate->isVisible()||!candidate->isEnabled())continue;
            auto tag=root->member("Controls",{VbaValue::string(name.toStdString())}).object->member("Tag",{}).asText();
            bool valid=false;const auto article=QString::fromStdString(tag).toLongLong(&valid);if(!valid||article<=0)continue;
            q.prepare("SELECT VKP FROM tblArtikel WHERE ArtikelNr=? AND VKP>0 AND NegBuch=0 AND coalesce(ReNrOP,0)=0 AND Adressen_ID IS NULL");q.addBindValue(article);assert(q.exec());
            if(q.next()){const auto euros=q.value(0).toDouble();const auto cents=std::llround(euros*100);if(cents>0&&cents<100000000&&std::abs(euros*100-cents)<1e-7){button=candidate;key=name;expectedArticle=article;expectedPrice=cents*100;}}
            q.finish();if(button)break;
        }
        assert(button);
        q.prepare("SELECT source_bytes FROM main._la_access_artifacts WHERE kind='vba' AND name='Form_frmBon'");assert(q.exec()&&q.next());
        const auto closeHash=QCryptographicHash::hash(decodeVbaSource(q.value(0).toByteArray()).toUtf8(),QCryptographicHash::Sha256).toHex();assert(!q.next());q.finish();
        int dialogs=0;QTimer dismiss;QObject::connect(&dismiss,&QTimer::timeout,&form,[&]{
            if(auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget())){++dialogs;box->done(QMessageBox::Ok);}
            else if(auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());dialog&&dialog!=&form){++dialogs;dialog->reject();}
        });
        QApplication::setActiveWindow(&form);button->setFocus();QApplication::processEvents();assert(button->hasFocus());
        clearExecutionObservations(db);dismiss.start(1);QTest::mouseClick(button,Qt::LeftButton);QApplication::processEvents();drainNativeKeys();dismiss.stop();
        auto event=form.eventResult("control:"+key+":Click");
        assert(event&&event->status==VbaExecutionStatus::Completed&&!dialogs);
        // The parent handler completes although its genuine child Close
        // handler aborts before the price assignment. Observe the exact
        // child's decoded source hash, not another form with same event name.
        int closeErrors=0;
        for(const auto& item:executionObservations(db)) {
            const auto x=item.toObject();
            if(x["procedure"]=="Form_Close"&&x["source_sha256"].toString().toLatin1()==closeHash){
                assert(x["status"]=="error"&&x["error"].toInt()==2110&&x["line"].toInt()==27);
                ++closeErrors;
            }
        }
        assert(closeErrors==1);
        assert(q.exec("SELECT ArtikelNr,PersonalNr,Adressen_ID,Menge,Preis,Summe FROM tblBon ORDER BY BonID")&&q.next());
        assert(q.value(0).toLongLong()==expectedArticle&&q.value(1).toLongLong()==expectedOperator&&q.value(2).toDouble()==expectedAddress&&q.value(3).toDouble()==1);
        assert(q.value(4).userType()==QMetaType::LongLong&&q.value(4).toLongLong()==0&&q.value(5).userType()==QMetaType::LongLong&&q.value(5).toLongLong()==expectedPrice&&!q.next());q.finish();
        for(auto* w:QApplication::topLevelWidgets())if(auto* other=dynamic_cast<AccessFormPreview*>(w);other&&other!=&form&&other->isVisible())assert(makePreviewFormObject(*other)->member("Name",{}).asText()!="frmBon");
    }
    assert(db.rollback()&&cashRowDigest(db)==original);
    std::cout<<"Original quick-key boundary: article and total match; child Close focus error leaves price zero; rollback verified\n";
}

void verifyOriginalBasketEditBoundary(QSqlDatabase db,const QString& formName,const QByteArray& definition,const QByteArray& code) {
    using namespace linaccess;
    const auto original=cashRowDigest(db);
    for(const bool quantityEdit:{true,false}) {
    assert(db.transaction());
    {
        QMainWindow window;auto* toolbar=window.addToolBar("Project");toolbar->addAction("Test command");toolbar->setEnabled(false);auto* menu=window.menuBar();menu->addMenu("Project")->addAction(toolbar->actions().first());menu->setEnabled(false);
        AccessFormPreview form(formName,definition,code,db,&window);form.show();QApplication::setActiveWindow(&form);QApplication::processEvents();
        const auto opened=form.eventResult("OnOpen"),loaded=form.eventResult("OnLoad");assert(opened&&opened->status==VbaExecutionStatus::Completed&&loaded&&loaded->status==VbaExecutionStatus::Completed);
        auto root=makePreviewFormObject(form);QSqlQuery q(db);
        assert(q.exec("SELECT COUNT(*) FROM tblBon")&&q.next()&&q.value(0).toInt()==0);q.finish();
        assert(q.exec("SELECT PersonalNr FROM tblAnmeldeJournal WHERE Status='angemeldet' ORDER BY Zeitpunkt DESC LIMIT 1")&&q.next());const auto expectedOperator=q.value(0).toLongLong();q.finish();
        const auto observedOperator=root->item("BedienerTmp");assert(observedOperator.kind!=VbaValue::Kind::Null&&observedOperator.kind!=VbaValue::Kind::Error&&observedOperator.asNumber()==expectedOperator);
        auto address=root->member("Controls",{VbaValue::string("cmboAdressen")}).object;
        auto addressValue=address->member("Value",{});if(addressValue.kind==VbaValue::Kind::Null||addressValue.kind==VbaValue::Kind::Empty) {
            assert(q.exec("SELECT AdressenID_P FROM tblAdressen ORDER BY AdressenID_P LIMIT 1")&&q.next());const auto key=q.value(0).toLongLong();q.finish();address->assign("Value",VbaValue::longInteger(key));addressValue=address->member("Value",{});
        }
        assert(addressValue.kind!=VbaValue::Kind::Null&&addressValue.kind!=VbaValue::Kind::Error);const auto expectedAddress=addressValue.asNumber();
        assert(q.exec("SELECT BuTyp_ID FROM tblBuchungstyp WHERE Art='Barverkauf' AND Geldfluss=-1 AND Warenfluss=-1 AND EK=0 AND NegativBuchung=0 AND offen=0")&&q.next());const auto cashType=q.value(0).toLongLong();assert(!q.next());q.finish();
        root->assignItem("cmboBuTyp",VbaValue::longInteger(cashType));
        const bool package=false;const auto barcodeColumn=QString("a.EAN");
        const auto candidate="SELECT a.ArtikelNr,"+barcodeColumn+",a.VKP,a.EinhVKGeb FROM tblArtikel a WHERE "+barcodeColumn+" IS NOT NULL AND "+barcodeColumn+"<>'' AND "+barcodeColumn+" NOT GLOB '*[^0-9]*' AND length("+barcodeColumn+")<32 AND a.VKP>0 AND a.NegBuch=0 AND coalesce(a.ReNrOP,0)=0 AND a.Adressen_ID IS NULL AND (SELECT count(*) FROM tblArtikel x WHERE x.EAN="+barcodeColumn+" OR x.GebEAN="+barcodeColumn+" OR x.OPEAN="+barcodeColumn+")=1"+(package?" AND a.EinhVKGeb>1 AND a.EinhVKGeb=CAST(a.EinhVKGeb AS INTEGER) AND a.EAN<>a.GebEAN":"")+" ORDER BY a.ArtikelNr";
        assert(q.exec(candidate));qint64 article=0,price=0,quantity=0;QString barcode;
        while(q.next()){const double sourcePrice=q.value(2).toDouble();const auto cents=std::llround(sourcePrice*100);const auto units=package?q.value(3).toLongLong():1;if(cents>0&&cents<100000000&&std::abs(sourcePrice*100-cents)<1e-7&&units>0&&units<=1000){article=q.value(0).toLongLong();price=cents*100;quantity=units;barcode=q.value(1).toString();break;}}
        q.finish();assert(!barcode.isEmpty()&&price>0&&quantity>0);const auto total=price*quantity;
        auto* editor=form.findChild<QLineEdit*>("access-control-Andere");assert(editor&&editor->isVisible()&&editor->isEnabled());QApplication::setActiveWindow(&form);editor->setFocus();QApplication::processEvents();assert(editor->hasFocus());editor->selectAll();
        int unexpected=0,printerDialogs=0;bool expectPrinter=false;QTimer dismiss;
        QObject::connect(&dismiss,&QTimer::timeout,&form,[&]{
            if(auto* printer=qobject_cast<QPrintDialog*>(QApplication::activeModalWidget());printer&&expectPrinter){++printerDialogs;printer->reject();}
            else if(auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());dialog&&dialog!=&form){++unexpected;dialog->reject();}
        });dismiss.start(1);
        QTest::keyClicks(editor,barcode);assert(editor->text()==barcode);QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();drainNativeKeys();dismiss.stop();
        const auto event=form.eventResult("control:Andere:AfterUpdate");if(!event||event->status!=VbaExecutionStatus::Completed||unexpected)std::cerr<<"Original barcode event status="<<(event?static_cast<int>(event->status):-1)<<" error="<<(event?event->errorNumber:0)<<" line="<<(event?event->line:0)<<" dialogs="<<unexpected<<'\n';
        assert(event&&event->status==VbaExecutionStatus::Completed&&!unexpected);
        assert(q.exec("SELECT ArtikelNr,PersonalNr,Adressen_ID,Menge,Preis,Summe FROM tblBon ORDER BY BonID")&&q.next());
        assert(q.value(0).toLongLong()==article&&q.value(1).toLongLong()==expectedOperator&&q.value(2).toDouble()==expectedAddress&&q.value(3).toDouble()==quantity&&q.value(4).userType()==QMetaType::LongLong&&q.value(4).toLongLong()==price&&q.value(5).userType()==QMetaType::LongLong&&q.value(5).toLongLong()==total&&!q.next());q.finish();



        auto* opener=form.findChild<QPushButton*>(QString::fromUtf8(quantityEdit?"access-control-Mengenänderung":"access-control-VKPÄnderung"));assert(opener&&opener->isVisible()&&opener->isEnabled());
        opener->click();QApplication::processEvents();
        const auto openedEdit=form.eventResult(QString::fromUtf8(quantityEdit?"control:Mengenänderung:Click":"control:VKPÄnderung:Click"));
        assert(openedEdit&&openedEdit->status==VbaExecutionStatus::Completed);
        QPointer<AccessFormPreview> item;
        for(auto* widget:QApplication::topLevelWidgets())if(auto* candidate=dynamic_cast<AccessFormPreview*>(widget);candidate&&candidate!=&form&&candidate->isVisible()&&makePreviewFormObject(*candidate)->member("Name",{}).asText()=="frmBon"){assert(!item);item=candidate;}
        assert(item);auto object=makePreviewFormObject(*item);
        assert(object->item("Opt Menge o Preis").asText()==(quantityEdit?"M":"V"));
        // The original keypad sends a literal comma. Test that path with
        // an explicitly selected German/Austrian locale, then restore it.
        const QLocale previousLocale;
        if(!quantityEdit)QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
        const QStringList keys=quantityEdit?QStringList{"T2"}:QStringList{"T7","TKomma","T5"};
        for(const auto& key:keys){
            auto* button=item->findChild<QPushButton*>("access-control-"+key);assert(button&&button->isVisible()&&button->isEnabled());button->click();
            auto result=item->eventResult("control:"+key+":Click");assert(result&&result->status==VbaExecutionStatus::Completed);
        }
        const auto entered=object->item(quantityEdit?"MengeInterim":"PreisInterim");
        const auto absent=object->item(quantityEdit?"PreisInterim":"MengeInterim"),sum=object->item("SummeTmp");
        std::cerr<<"Basket edit entered kind="<<static_cast<int>(entered.kind)<<" matches="<<(entered.kind==VbaValue::Kind::Currency&&entered.currencyUnits==(quantityEdit?20000:75000))<<" other kind="<<static_cast<int>(absent.kind)<<" other error="<<absent.errorNumber<<" sum kind="<<static_cast<int>(sum.kind)<<" sum error="<<sum.errorNumber<<'\n';
        assert(entered.kind==VbaValue::Kind::Currency&&entered.currencyUnits==(quantityEdit?20000:75000));
        if(!quantityEdit)assert(object->item("ZahlTmp2").asText()=="7,5");
        assert(absent.kind==VbaValue::Kind::Error&&absent.errorNumber==94&&sum.kind==VbaValue::Kind::Error&&sum.errorNumber==94);
        auto* close=item->findChild<QPushButton*>("access-control-SF_frmBon_Schliessen");assert(close&&close->isVisible()&&close->isEnabled());
        int errorDialogs=0;QTimer expectError;
        QObject::connect(&expectError,&QTimer::timeout,&form,[&]{
            if(auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget())) {
                if(box->text()=="Error Variant cannot be stored in a bound field")++errorDialogs;else ++unexpected;
                box->done(QMessageBox::Ok);
            }else if(auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());dialog&&dialog!=&form){++unexpected;dialog->reject();}
        });
        expectError.start(1);close->click();expectError.stop();auto result=item ? item->eventResult("control:SF_frmBon_Schliessen:Click") : std::nullopt;
        std::cerr<<"Basket edit handler status="<<(result?static_cast<int>(result->status):-1)<<" error="<<(result?result->errorNumber:0)<<" expected dialog="<<errorDialogs<<" unexpected="<<unexpected<<'\n';
        assert(result&&result->status==VbaExecutionStatus::Completed&&errorDialogs==1&&!unexpected&&item&&item->isVisible());
        if(quantityEdit){assert(item->hasUnsavedChanges()&&object->item("Menge").asNumber()==2.0);}
        else {assert(item->hasUnsavedChanges()&&object->item("Preis").kind==VbaValue::Kind::Currency&&object->item("Preis").currencyUnits==75000);QLocale::setDefault(previousLocale);}
        assert(q.exec("SELECT Menge,Preis,Summe FROM tblBon")&&q.next());
        assert(q.value(0).toDouble()==quantity&&q.value(1).toLongLong()==price&&q.value(2).toLongLong()==total&&!q.next());q.finish();
        // Dispose the isolated failed editor without executing additional
        // business handlers and roll back all changes in the copied database.
        delete item.data();
    }
    assert(db.rollback()&&cashRowDigest(db)==original);
    }
    std::cout<<"Original basket edit boundaries: quantity and Austrian decimal price drafts verified; missing interim prevents save; rollback verified\n";
}

// The original saved parking form is tested independently of its business
// event code, with the original physical currency fields in a disposable copy.
void verifyOriginalFormNavigation(QSqlDatabase db,const QDir& directory,const QJsonArray& objects) {
    using namespace linaccess;
    int count=0,hidden=0,noSelectors=0,none=0,vertical=0,both=0,shown=0,centered=0,noBox=0,noClose=0,noMin=0,noMax=0,dialogBorder=0,thinBorder=0,savedSize=0,completeSavedSize=0,positiveSavedSize=0,observedSavedSize=0,allowedFilters=0,autoTabs=0;
    int datasheets=0,explicitColumnOrders=0,explicitColumnWidths=0,explicitHiddenColumns=0,explicitFontHeights=0;
    for(const auto& item:objects) {
        const auto artifact=item.toObject();if(artifact["kind"]!="form")continue;
        QFile file(directory.filePath(artifact["file"].toString()));assert(file.open(QIODevice::ReadOnly));const auto bytes=file.readAll();
        assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1());
        const auto source=decodeVbaSource(bytes);const auto layout=parseAccessFormLayout(source);
        const QRegularExpression nav(R"(^    NavigationButtons[ \t]*=[ \t]*(\w+)[ \t]*\r?$)",QRegularExpression::MultilineOption);
        const QRegularExpression bars(R"(^    ScrollBars[ \t]*=[ \t]*(\d+)[ \t]*\r?$)",QRegularExpression::MultilineOption);
        const QRegularExpression selectors(R"(^    RecordSelectors[ \t]*=[ \t]*(\w+)[ \t]*\r?$)",QRegularExpression::MultilineOption);
        const QRegularExpression center(R"(^    AutoCenter[ \t]*=[ \t]*(\w+)[ \t]*\r?$)",QRegularExpression::MultilineOption);
        const auto navMatch=nav.match(source),barsMatch=bars.match(source),selectorMatch=selectors.match(source),centerMatch=center.match(source);
        assert(!centerMatch.hasMatch()||centerMatch.captured(1)=="NotDefault");
        assert(layout.autoCenter==centerMatch.hasMatch());centered+=centerMatch.hasMatch();
        const auto hiddenWindowProperty=[&](const QString& name){
            const auto match=QRegularExpression("^    "+name+R"([ \t]*=[ \t]*(\w+)[ \t]*\r?$)",QRegularExpression::MultilineOption).match(source);
            assert(!match.hasMatch()||match.captured(1)=="NotDefault");return match.hasMatch();
        };
        const bool box=!hiddenWindowProperty("ControlBox"),close=!hiddenWindowProperty("CloseButton");
        const int minmax=(hiddenWindowProperty("MinButton")?0:1)|(hiddenWindowProperty("MaxButton")?0:2);
        const auto borderMatch=QRegularExpression(R"(^    BorderStyle[ \t]*=[ \t]*(\d+)[ \t]*\r?$)",QRegularExpression::MultilineOption).match(source);
        const int border=borderMatch.hasMatch()?borderMatch.captured(1).toInt():2;
        assert(layout.controlBox==box&&layout.closeButton==close&&layout.minMaxButtons==minmax&&layout.windowBorderStyle==border);
        noBox+=!box;noClose+=!close;noMin+=!(minmax&1);noMax+=!(minmax&2);dialogBorder+=border==3;thinBorder+=border==1;
        const bool automaticSize=!hiddenWindowProperty("AutoResize");assert(layout.autoResize==automaticSize);
        const bool expectedFilters=!hiddenWindowProperty("AllowFilters");
        assert(layout.allowFilters==expectedFilters);allowedFilters+=expectedFilters;
        const QRegularExpression autoTabPattern(R"(^[ \t]+AutoTab[ \t]*=[ \t]*NotDefault[ \t]*\r?$)",QRegularExpression::MultilineOption);
        int rawAutoTabs=0;auto matches=autoTabPattern.globalMatch(source);while(matches.hasNext()){matches.next();++rawAutoTabs;}
        int parsedAutoTabs=0;for(const auto& control:layout.controls)if(control.autoTab){++parsedAutoTabs;assert(control.type=="TextBox");}
        assert(parsedAutoTabs==rawAutoTabs);autoTabs+=parsedAutoTabs;
        const auto edge=[&](const QString& name)->std::optional<int>{
            const auto match=QRegularExpression("^    "+name+R"([ \t]*=[ \t]*(-?\d+)[ \t]*\r?$)",QRegularExpression::MultilineOption).match(source);
            return match.hasMatch()?std::optional<int>(match.captured(1).toInt()):std::nullopt;
        };
        assert(layout.defaultView==edge("DefaultView").value_or(0)&&layout.viewsAllowed==edge("ViewsAllowed").value_or(0));
        datasheets+=layout.defaultView==2;
        assert(layout.datasheetRowHeight==edge("RowHeight")&&layout.datasheetFont.size==edge("DatasheetFontHeight")&&layout.datasheetFont.weight==edge("DatasheetFontWeight"));
        assert(layout.datasheetGridlinesBehavior==edge("DatasheetGridlinesBehavior")&&layout.datasheetGridlinesColor==edge("DatasheetGridlinesColor"));
        explicitFontHeights+=layout.datasheetFont.size.has_value();
        const auto fontName=QRegularExpression(R"FONT(^    DatasheetFontName[ \t]*=[ \t]*"([^"]*)"[ \t]*\r?$)FONT",QRegularExpression::MultilineOption).match(source);
        assert(fontName.hasMatch()&&layout.datasheetFont.name==fontName.captured(1));
        const auto rawColumnValues=[&](const QString& name){
            QList<int> values;auto matches=QRegularExpression("^[ \t]+"+name+R"([ \t]*=[ \t]*(-?\d+)[ \t]*\r?$)",QRegularExpression::MultilineOption).globalMatch(source);
            while(matches.hasNext())values.append(matches.next().captured(1).toInt());std::sort(values.begin(),values.end());return values;
        };
        QList<int> orders,widths;int hiddenColumns=0;
        for(const auto& control:layout.controls) {
            if(control.datasheetColumnOrder)orders.append(*control.datasheetColumnOrder);
            if(control.datasheetColumnWidth)widths.append(*control.datasheetColumnWidth);
            if(control.datasheetColumnHidden){assert(*control.datasheetColumnHidden);++hiddenColumns;}
        }
        std::sort(orders.begin(),orders.end());std::sort(widths.begin(),widths.end());
        assert(orders==rawColumnValues("ColumnOrder")&&widths==rawColumnValues("ColumnWidth"));
        auto hiddenMatches=QRegularExpression(R"(^[ \t]+ColumnHidden[ \t]*=[ \t]*NotDefault[ \t]*\r?$)",QRegularExpression::MultilineOption).globalMatch(source);
        int hiddenClaims=0;while(hiddenMatches.hasNext()){hiddenMatches.next();++hiddenClaims;}assert(hiddenColumns==hiddenClaims);
        explicitColumnOrders+=orders.size();explicitColumnWidths+=widths.size();explicitHiddenColumns+=hiddenColumns;
        if(artifact["name"]=="ufrmJournal") {
            assert(layout.defaultView==2&&layout.datasheetFont.size==7&&!layout.allowEdits&&!layout.allowAdditions&&!layout.allowDeletions);
            int visibleColumns=0;for(const auto& field:layout.controls)if(field.type=="TextBox"&&!field.datasheetColumnHidden.value_or(false)&&field.datasheetColumnWidth.value_or(-1)!=0)++visibleColumns;
            assert(visibleColumns==2);
            for(const auto& field:layout.controls)if(field.name=="Bezeichnung")assert(field.datasheetColumnOrder==2&&field.datasheetColumnWidth==1875&&!field.datasheetColumnHidden);
        }
        const auto left=edge("Left"),top=edge("Top"),right=edge("Right"),bottom=edge("Bottom");
        assert(layout.windowLeft==left&&layout.windowTop==top&&layout.windowRight==right&&layout.windowBottom==bottom);
        if(!automaticSize) {
            ++savedSize;
            if(left&&top&&right&&bottom) {++completeSavedSize;if(*right>*left&&*bottom>*top)++positiveSavedSize;}
        }
        assert(!navMatch.hasMatch()||navMatch.captured(1)=="NotDefault");
        assert(!selectorMatch.hasMatch()||selectorMatch.captured(1)=="NotDefault");
        const auto expectedNav=!navMatch.hasMatch(),expectedSelectors=!selectorMatch.hasMatch();const auto mode=barsMatch.hasMatch()?barsMatch.captured(1).toInt():3;
        assert(layout.navigationButtons==expectedNav&&layout.recordSelectors==expectedSelectors&&layout.scrollBars==mode);
        ++count;hidden+=!expectedNav;noSelectors+=!expectedSelectors;none+=mode==0;vertical+=mode==2;both+=mode==3;
        const auto name=artifact["name"].toString();
        if(name=="ufrmqryMaxReNr") {
            assert(artifact["sha256"].toString()=="599125402ab6abb0b1a4c6bf2cef6c8c2c32393b92fc270a93de4bbd6b426c08");
            const auto inner=accessQuerySource(db,"qryMaxReNr");const auto sqlHash=QCryptographicHash::hash(inner.toUtf8(),QCryptographicHash::Sha256).toHex();
            assert(sqlHash=="73de897669a458ee070069b873186315284c0efbed51efc9dc08d9de424a3e32");
            int metadataMatches=0;
            for(const auto& item:objects) {
                const auto metadata=item.toObject();if(metadata["kind"]!="query_metadata")continue;
                QFile file(directory.filePath(metadata["file"].toString()));assert(file.open(QIODevice::ReadOnly));const auto bytes=file.readAll();
                assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()=="695e9aff28e3a3de5d567ff2d26e200f3dabb4541378e7265521d2400a6886f9");
                const auto document=QJsonDocument::fromJson(bytes).object();
                for(const auto& entry:document["queries"].toArray()) {
                    const auto query=entry.toObject();if(query["name"]!="qryMaxReNr")continue;
                    ++metadataMatches;const auto fields=query["fields"].toArray();assert(query["sql_sha256"].toString().toLatin1()==sqlHash&&fields.size()==1&&query["failures"].toArray().isEmpty());
                    const auto field=fields.at(0).toObject();assert(field["name"]=="MaxvonReNr"&&field["dao_type"].toInt()==4&&field["size"].toInt()==4);
                }
            }
            assert(metadataMatches==1);
            AccessFormPreview preview(name,bytes,{},db);preview.show();QApplication::processEvents();
            auto root=makePreviewFormObject(preview);auto* grid=preview.findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
            QSqlQuery independent(db);assert(independent.exec("SELECT MAX(ReNr) FROM tblRechnungskopf")&&independent.next()&&!independent.value(0).isNull());
            const auto maximum=independent.value(0).toLongLong();independent.finish();
            assert(preview.hasDataSource()&&grid&&grid->isVisible()&&root->member("CurrentView",{}).asNumber()==2);
            assert(root->member("AllowEdits",{}).truthy()&&root->member("AllowAdditions",{}).truthy()&&root->member("AllowDeletions",{}).truthy());
            auto* model=grid->model();assert(model->columnCount()==1&&model->rowCount()==1&&grid->columnWidth(0)==60);
            assert(model->data(model->index(0,0)).toString().toLongLong()==maximum&&root->item("MaxvonReNr").asNumber()==maximum);
            assert(!(model->flags(model->index(0,0))&Qt::ItemIsEditable)&&!preview.hasUnsavedChanges()&&preview.close());
            std::cout<<"Original receipt-number MAX form: Access 11 DAO Long metadata and native readonly display independently verified\n";
        }
        if(name==QString::fromUtf8("ufrmAnmeldeJournalfürAbmeldung")) {
            assert(artifact["sha256"].toString()=="e8b24268635c983eff5f07729a060bbed54334cec7b19c3c81be96166f9880d3");
            QSqlQuery q(db);
            const auto journalDigest=[&] {
                assert(q.exec("SELECT * FROM tblAnmeldeJournal ORDER BY JournalID"));
                QByteArray bytes;QDataStream stream(&bytes,QIODevice::WriteOnly);
                while(q.next())for(int i=0;i<q.record().count();++i)stream<<q.value(i);
                q.finish();return QCryptographicHash::hash(bytes,QCryptographicHash::Sha256);
            };
            const auto counterState=[&] {
                QVariantList result;
                for(const auto* table:{"_la_counter_sequences","_la_counter32_sequences"}) {
                    assert(q.exec("SELECT value FROM "+QString(table)+" WHERE table_name='tblAnmeldeJournal' AND column_name='JournalID'")&&q.next());
                    result.append(q.value(0));assert(!q.next());q.finish();
                }
                return result;
            };
            const auto original=journalDigest();const auto counters=counterState();
            assert(q.exec("SAVEPOINT partial_journal_test"));q.finish();
            const auto previousWarnings=nativeWarningsEnabled();setNativeWarningsEnabled(true);
            {
                AccessFormPreview preview(name,bytes,{},db);
                preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
                const auto root=makePreviewFormObject(preview);
                auto* grid=preview.findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
                assert(preview.hasDataSource()&&grid&&grid->isVisible()&&root->member("CurrentView",{}).asNumber()==2);
                assert(root->member("AllowEdits",{}).truthy()&&root->member("AllowAdditions",{}).truthy()&&root->member("AllowDeletions",{}).truthy());
                auto* model=grid->model();assert(model->columnCount()==3&&model->rowCount()==158);
                assert(!(model->flags(model->index(0,0))&Qt::ItemIsEditable)&&(model->flags(model->index(0,1))&Qt::ItemIsEditable)&&(model->flags(model->index(0,2))&Qt::ItemIsEditable));
                const auto row=[&](qlonglong id){
                    q.prepare("SELECT JournalID,PersonalNr,Bediener,Zeitpunkt,Zeit,Status FROM tblAnmeldeJournal WHERE JournalID=?");
                    q.addBindValue(id);assert(q.exec());QVariantList v;
                    if(q.next())for(int i=0;i<6;++i)v.append(q.value(i));assert(!q.next());q.finish();return v;
                };
                grid->setCurrentIndex(model->index(0,2));QApplication::processEvents();
                const auto id=static_cast<qlonglong>(root->item("JournalID").asNumber());
                const auto before=row(id);assert(before.size()==6);
                const auto edit=[&](int r,int c,const QString& text){
                    grid->setCurrentIndex(model->index(r,c));grid->setFocus();QApplication::processEvents();
                    QTest::keyClick(grid,Qt::Key_F2);QApplication::processEvents();
                    auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());assert(editor&&grid->isAncestorOf(editor));
                    editor->selectAll();QTest::keyClicks(editor,text);QTest::keyClick(editor,Qt::Key_Return);QApplication::processEvents();
                };
                auto* save=preview.findChild<QPushButton*>("access-save-record");assert(save);
                edit(0,2,"LinAccess test");assert(preview.hasUnsavedChanges()&&row(id)==before);
                edit(0,1,"2027-01-02 07:30:05");assert(preview.hasUnsavedChanges()&&row(id)==before);
                QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();
                auto expected=before;expected[3]="2027-01-02 07:30:05";expected[5]="LinAccess test";
                assert(!preview.hasUnsavedChanges()&&row(id)==expected);
                edit(model->rowCount()-1,1,"2027-01-03 14:15:16");
                assert(root->member("NewRecord",{}).truthy()&&preview.hasUnsavedChanges());
                edit(model->rowCount()-1,2,"New test row");
                QTest::mouseClick(save,Qt::LeftButton);QApplication::processEvents();
                assert(!preview.hasUnsavedChanges()&&model->rowCount()==159);
                const auto addedId=static_cast<qlonglong>(root->item("JournalID").asNumber());assert(addedId!=id);
                const auto added=row(addedId);
                assert(added.size()==6&&added[1].isNull()&&added[2].isNull()&&added[4].isNull()&&added[3].toString()=="2027-01-03 14:15:16"&&added[5].toString()=="New test row");
                const int addedRow=grid->currentIndex().row();assert(addedRow>=0&&addedRow<model->rowCount()-1);
                assert(grid->verticalHeader()->isVisible());grid->scrollTo(model->index(addedRow,0));QApplication::processEvents();
                auto* header=grid->verticalHeader();QTest::mouseClick(header->viewport(),Qt::LeftButton,Qt::NoModifier,QPoint(header->width()/2,header->sectionViewportPosition(addedRow)+header->sectionSize(addedRow)/2));QApplication::processEvents();
                assert(grid->selectionModel()->isRowSelected(addedRow,QModelIndex()));
                bool seen=false;QTimer reply;QObject::connect(&reply,&QTimer::timeout,[&]{
                    auto* message=qobject_cast<QMessageBox*>(QApplication::activeModalWidget());
                    if(!message)return;assert(message->objectName()=="access-delete-confirm");seen=true;message->button(QMessageBox::Yes)->click();
                });
                reply.start(1);grid->setFocus();QTest::keyClick(grid,Qt::Key_Delete);reply.stop();QApplication::processEvents();
                assert(seen&&row(addedId).isEmpty()&&row(id)==expected&&model->rowCount()==158&&preview.close());
            }
            setNativeWarningsEnabled(previousWarnings);
            assert(q.exec("ROLLBACK TO partial_journal_test")&&q.exec("RELEASE partial_journal_test"));q.finish();
            assert(journalDigest()==original&&counterState()==counters);
            std::cout<<"Original partial logon journal: 157 rows; actual edit, insertion, deletion and omitted-field preservation verified\n";
        }
        if(name=="ufrmMaxArtNr") {
            assert(artifact["sha256"].toString()=="02ae9015cb22ef8b3463d56eeabfb4c4c8ea52570fd70de868bf95611b746f20");
            const auto inner=accessQuerySource(db,"qryArtikelMaxArtNr");
            assert(QCryptographicHash::hash(inner.toUtf8(),QCryptographicHash::Sha256).toHex()=="e23717cac6a6eebb4bad183c8b30e16f260ac61c828c5f95de2d9fc52224b2d3");
            AccessFormPreview preview(name,bytes,{},db);preview.show();QApplication::processEvents();
            auto root=makePreviewFormObject(preview);auto* grid=preview.findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
            QSqlQuery independent(db);assert(independent.exec("SELECT MAX(ArtikelNr) FROM tblArtikel WHERE ArtikelNr<500000")&&independent.next()&&!independent.value(0).isNull());
            const auto maximum=independent.value(0).toLongLong();independent.finish();
            assert(preview.hasDataSource()&&grid&&grid->isVisible()&&root->member("CurrentView",{}).asNumber()==2);
            assert(root->member("AllowEdits",{}).truthy()&&root->member("AllowAdditions",{}).truthy()&&root->member("AllowDeletions",{}).truthy());
            auto* model=grid->model();assert(model->columnCount()==1&&model->rowCount()==1&&grid->columnWidth(0)==60);
            assert(model->data(model->index(0,0)).toString().toLongLong()==maximum&&root->item("ArtikelNr").asNumber()==maximum);
            assert(!(model->flags(model->index(0,0))&Qt::ItemIsEditable)&&!preview.hasUnsavedChanges()&&preview.close());
            std::cout<<"Original grouped TOP 1 article-number form: exact one-row readonly datasheet, independent maximum verified\n";
        }
        if(name=="ufrmJournal") {
            AccessFormPreview preview(name,bytes,{},db);
            preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
            auto root=makePreviewFormObject(preview);
            auto* grid=preview.findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
            auto* scroll=preview.findChild<QScrollArea*>("access-form-scroll-area",Qt::FindDirectChildrenOnly);
            assert(preview.hasDataSource()&&grid&&grid->isVisible()&&scroll&&scroll->isHidden()&&root->member("CurrentView",{}).asNumber()==2);
            auto* model=grid->model();assert(model->columnCount()==2&&model->headerData(0,Qt::Horizontal).toString()=="Artikel"&&model->headerData(1,Qt::Horizontal).toString()=="Summe");
            assert(grid->columnWidth(0)==125&&grid->columnWidth(1)==53&&grid->font().pointSize()==7&&grid->showGrid());
            QString amountFormat;for(const auto& control:layout.controls)if(control.name=="Summe")amountFormat=control.format;
            assert(!amountFormat.isEmpty());QSqlQuery independent(db);
            assert(independent.exec("SELECT ID,Bezeichnung,Summe FROM tblJournal ORDER BY ID DESC"));
            QVector<QVariant> ids;int rows=0;while(independent.next()) {
                ids.append(independent.value(0));assert(rows<model->rowCount());
                assert(model->data(model->index(rows,0)).toString()==independent.value(1).toString());
                const auto amount=independent.value(2);
                QString expected;if(!amount.isNull())expected=QString::fromStdString(formatAccessTableNumber(qtFieldValue(amount,"CURRENCY_TICKS"),amountFormat.toUtf8().toStdString(),255).asText());
                assert(model->data(model->index(rows,1)).toString()==expected);
                ++rows;
            }independent.finish();assert(rows==model->rowCount()&&rows==59960);
            auto clone=root->member("RecordsetClone",{}).object;assert(clone->member("RecordCount",{}).asNumber()==rows);
            grid->setCurrentIndex(model->index(rows-1,1));QApplication::processEvents();
            assert(root->member("CurrentRecord",{}).asNumber()==rows&&root->item("ID").asNumber()==ids.last().toLongLong()&&!preview.hasUnsavedChanges());
            root->assign("AllowEdits",VbaValue::logical(true));
            assert(root->member("AllowEdits",{}).truthy()&&root->member("CurrentView",{}).asNumber()==1&&grid->isHidden()&&scroll->isVisible());
            root->assign("AllowEdits",VbaValue::logical(false));
            assert(!root->member("AllowEdits",{}).truthy()&&root->member("CurrentView",{}).asNumber()==2&&grid->isVisible()&&model->rowCount()==rows);
            assert(root->member("CurrentRecord",{}).asNumber()==rows&&root->item("ID").asNumber()==ids.last().toLongLong()&&!preview.hasUnsavedChanges());

            assert(preview.close());std::cout<<"Original ufrmJournal datasheet: "<<rows<<" actual rows, two visible columns, hidden bound ID and record navigation verified\n";
        }
        if(name=="frmRegistrierkasse") {
            // The same original journal is embedded in the cash register;
            // exercise the actual SourceObject, not a substitute query grid.
            AccessFormPreview parent(name,bytes,{},db);
            parent.show();QApplication::processEvents();int matched=0;
            for(auto* grid:parent.findChildren<QTableView*>("access-form-datasheet")) {
                auto* child=dynamic_cast<AccessFormPreview*>(grid->parentWidget());if(!child)continue;
                auto root=makePreviewFormObject(*child);
                if(root->member("Name",{}).asText()!="ufrmJournal")continue;
                ++matched;assert(child->hasDataSource()&&grid->isVisible()&&grid->model()->columnCount()==2&&grid->model()->rowCount()==59960&&root->member("CurrentView",{}).asNumber()==2);
                grid->setCurrentIndex(grid->model()->index(1,1));QApplication::processEvents();
                assert(root->member("CurrentRecord",{}).asNumber()==2&&!child->hasUnsavedChanges());
            }
            assert(matched==1&&parent.close());
            std::cout<<"Original register embedded journal: native datasheet, 59960 rows, row navigation verified\n";
        }
        if(name=="frmArtikel") {
            assert(!automaticSize&&left&&top&&right&&bottom);
            QMainWindow project;project.setGeometry(120,80,1200,900);project.show();QApplication::processEvents();
            AccessFormPreview preview(name,bytes,{},db,&project);
            const QSize expected(qRound((*right-*left)/15.0),qRound((*bottom-*top)/15.0));
            assert(preview.size()==expected&&!makePreviewFormObject(preview)->member("AutoResize",{}).truthy());
            assert(preview.close());++observedSavedSize;
        }
        if(name=="frmBonParkplatz"||name=="Münzliste") {
            // The original layouts remain unmodified. No legacy event code
            // runs during this separate appearance and property check.
            QMainWindow project;project.setGeometry(120,80,1200,900);
            project.show();QApplication::processEvents();
            AccessFormPreview preview(name,bytes,{},db,&project);
            if(centerMatch.hasMatch()) {
                const auto expected=project.mapToGlobal(project.rect().center())-QPoint(preview.width()/2,preview.height()/2);
                assert((preview.pos()-expected).manhattanLength()<=4);
            }
            auto root=makePreviewFormObject(preview);
            auto* selector=preview.findChild<QComboBox*>("access-record-selector",Qt::FindDirectChildrenOnly);
            auto* scroll=preview.findChild<QScrollArea*>("access-form-scroll-area",Qt::FindDirectChildrenOnly);
            auto* marker=preview.findChild<QToolButton*>("access-current-record-marker",Qt::FindDirectChildrenOnly);
            assert(selector&&scroll&&marker&&selector->isHidden()==!expectedNav&&marker->isHidden()==!expectedSelectors);
            assert(root->objectMember("NavigationButtons",{}).truthy()==expectedNav&&root->member("RecordSelectors",{}).truthy()==expectedSelectors&&root->member("ScrollBars",{}).asNumber()==mode);
            assert(root->member("AutoCenter",{}).truthy()==centerMatch.hasMatch());
            assert(root->member("AllowFilters",{}).truthy()==expectedFilters);
            assert(preview.findChild<QLineEdit*>("access-filter")->isEnabled()==expectedFilters);
            assert(root->member("ControlBox",{}).truthy()==box&&root->member("CloseButton",{}).truthy()==close);
            assert(root->member("MinMaxButtons",{}).asNumber()==minmax&&root->member("BorderStyle",{}).asNumber()==border);
            const bool actualBox=border!=0&&box,actualMinMax=actualBox&&border!=3;
            const auto flags=preview.windowFlags();
            assert(flags.testFlag(Qt::WindowSystemMenuHint)==actualBox&&flags.testFlag(Qt::WindowCloseButtonHint)==(actualBox&&close));
            assert(flags.testFlag(Qt::WindowMinimizeButtonHint)==(actualMinMax&&static_cast<bool>(minmax&1)));
            assert(flags.testFlag(Qt::WindowMaximizeButtonHint)==(actualMinMax&&static_cast<bool>(minmax&2)));
            assert(scroll->horizontalScrollBarPolicy()==Qt::ScrollBarAlwaysOff);
            assert(scroll->verticalScrollBarPolicy()==(mode==2?Qt::ScrollBarAsNeeded:Qt::ScrollBarAlwaysOff));
            assert(preview.close());++shown;
        }
    }
    assert(count==47&&hidden==35&&noSelectors==30&&none==29&&vertical==7&&both==11&&shown==2&&centered==28&&noBox==24&&noClose==22&&noMin==31&&noMax==31&&dialogBorder==9&&thinBorder==3&&savedSize==22&&completeSavedSize==21&&positiveSavedSize==20&&observedSavedSize==1&&allowedFilters==47&&autoTabs==2);
    assert(datasheets==13&&explicitColumnOrders==33&&explicitColumnWidths==180&&explicitHiddenColumns==20&&explicitFontHeights==40);
    std::cout<<"Original datasheet metadata: 13 opening views, 33 column positions, 180 widths, 20 hidden columns, 40 font heights; all 47 layouts checked\n";
    std::cout<<"Original form navigation properties: 47 exact layouts, 35 hidden navigators, 30 hidden record selectors, 29 no scrollbars and 7 vertical-only; two native forms verified\n";
}

void verifyOriginalControlTips(QSqlDatabase db,const QDir& directory,const QJsonArray& objects) {
    using namespace linaccess;
    struct Expected {QString form;QByteArray hash;QMap<QString,QString> tips;};
    const QVector<Expected> expected{
        {"frmArtikel","cc6cffc97f8caf29b311525eac80b7300f81f5ef0ddac9adc81186d8d020e869",
            {{"SF_frmArtikel_schliessen","Formular schließen"},{"DSduplizieren","Datensatz duplizieren"},{"ArtikelNEU","Datensatz hinzufügen"},{"Artlöschen","Datensatz löschen"}}},
        {"frmKalender","c41791f3730a70a0b537b26054893d3561d7a12c764ff291d0d96051ba15fd9b",
            {{"Befehl2","Datensatz suchen"},{"Befehl3","Datensatz suchen"}}},
        {"VorfuehrFormular","b7a13cd0fb0bf009966c418ac5eaecaba184f4117c40777a8d3149b9f9d5f907",
            {{"Text0","Doppelklick zum Kalenderaufruf"}}},
        {"frmBon","c2777a44c38d83e4e67b7b987a7121979a389062bee1e1e424673d7d45ab796a",{{"SF_frmBon_Schliessen","Formular schließen"}}},
        {"frm_mehrereKriterienReDruck","4480943bd1372986a103cc2400deca5b3a0305df6dd7fd8b77f701199363b167",{{"btn_Close","Formular schließen"}}}
    };
    int parsed=0,displayed=0;
    for(const auto& item:expected) {
        QByteArray bytes;
        for(const auto& entry:objects) {
            const auto artifact=entry.toObject();
            if(artifact["kind"]!="form"||artifact["name"]!=item.form)continue;
            assert(bytes.isEmpty()&&artifact["sha256"].toString().toLatin1()==item.hash);
            QFile file(directory.filePath(artifact["file"].toString()));assert(file.open(QIODevice::ReadOnly));bytes=file.readAll();
            assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==item.hash);
        }
        assert(!bytes.isEmpty());
        const auto layout=parseAccessFormLayout(decodeVbaSource(bytes));
        QMap<QString,QString> found;
        for(const auto& definition:layout.controls)if(!definition.controlTipText.isEmpty())found.insert(definition.name,definition.controlTipText);
        assert(found==item.tips);parsed+=found.size();
        // These are actual original layouts, not reconstructed controls.
        // Leave the business event source unopened for this appearance check.
        if(item.form=="frmArtikel"||item.form=="frmKalender"||item.form=="VorfuehrFormular") {
            AccessFormPreview preview(item.form,bytes,{},db);
            auto root=makePreviewFormObject(preview);
            auto* selector=preview.findChild<QComboBox*>("access-record-selector",Qt::FindDirectChildrenOnly);
            auto* scroll=preview.findChild<QScrollArea*>("access-form-scroll-area",Qt::FindDirectChildrenOnly);
            assert(selector&&selector->isHidden()&&scroll&&scroll->horizontalScrollBarPolicy()==Qt::ScrollBarAlwaysOff&&scroll->verticalScrollBarPolicy()==Qt::ScrollBarAlwaysOff);
            assert(!root->member("NavigationButtons",{}).truthy()&&root->member("ScrollBars",{}).asNumber()==0);
            for(auto at=item.tips.cbegin();at!=item.tips.cend();++at) {
                auto control=root->objectMember(at.key().toStdString(),{}).object;
                auto* widget=preview.findChild<QWidget*>("access-control-"+at.key());
                assert(control&&widget&&control->member("ControlTipText",{}).asText()==at.value().toStdString()&&widget->toolTip()==at.value());++displayed;
            }
            assert(preview.close());
        }
    }
    assert(parsed==9&&displayed==7);
    std::cout<<"Original imported ControlTipText: nine source values, seven actual widgets verified\n";
}

void verifyOriginalParkingRebind(QSqlDatabase db,const QDir& directory,const QJsonArray& objects) {
    using namespace linaccess;
    QByteArray bytes;
    for(const auto& item:objects) {
        const auto artifact=item.toObject();
        if(artifact["kind"]!="form"||artifact["name"]!="frmBonParkplatz")continue;
        assert(bytes.isEmpty()&&artifact["sha256"]=="9dc40911eaef2b6225c7283dc1df90f196b9b252796aa28c8f871882a8d8a7c1");
        QFile input(directory.filePath(artifact["file"].toString()));assert(input.open(QIODevice::ReadOnly));bytes=input.readAll();
        assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1());
    }
    assert(!bytes.isEmpty());
    AccessCounterSqlScope scope(db);
    QSqlQuery q(db);
    int sumIndex=-1,priceIndex=-1;
    const auto physical=[&] {
        assert(q.exec("SELECT rowid,* FROM tblBonParkplatz")&&q.next());
        if(sumIndex<0) {sumIndex=q.record().indexOf("Summe");priceIndex=q.record().indexOf("Preis");}
        assert(sumIndex>=0&&priceIndex>=0);
        QVariantList row;for(int i=0;i<q.record().count();++i)row.append(q.value(i));
        assert(!q.next());q.finish();return row;
    };
    const auto before=physical();
    const auto price=qtFieldValue(before[priceIndex],"CURRENCY_TICKS"),sum=qtFieldValue(before[sumIndex],"CURRENCY_TICKS");
    assert(price.kind==VbaValue::Kind::Currency&&sum.kind==VbaValue::Kind::Currency);
    assert(db.transaction());
    {
        AccessFormPreview preview("frmBonParkplatz",bytes,{},db);
        assert(preview.hasDataSource());preview.show();QApplication::processEvents();
        auto root=makePreviewFormObject(preview);
        auto control=root->member("Controls",{VbaValue::string("Preis")}).object;
        auto second=root->member("Controls",{VbaValue::string("Summe")}).object;
        assert(control->member("Value",{}).kind==VbaValue::Kind::Currency&&control->member("Value",{}).currencyUnits==price.currencyUnits);
        assert(second->member("Value",{}).currencyUnits==sum.currencyUnits);
        control->assign("ControlSource",VbaValue::string("Summe"));
        assert(control->member("ControlSource",{}).asText()=="Summe");
        assert(control->member("Value",{}).kind==VbaValue::Kind::Currency&&control->member("Value",{}).currencyUnits==sum.currencyUnits);
        assert(!preview.hasUnsavedChanges()&&physical()==before);
        assert(sum.currencyUnits<=std::numeric_limits<std::int64_t>::max()-10000);
        control->assign("Value",VbaValue::currency(sum.currencyUnits+10000));
        assert(preview.hasUnsavedChanges()&&second->member("Value",{}).currencyUnits==sum.currencyUnits+10000);
        root->assign("Dirty",VbaValue::logical(false));
        auto expected=before;expected[sumIndex]=QVariant::fromValue<qlonglong>(sum.currencyUnits+10000);
        assert(physical()==expected&&!preview.hasUnsavedChanges());
        assert(preview.close());
    }
    assert(db.rollback()&&physical()==before);
    std::cout<<"Original parking form: runtime currency rebind, duplicate binding sync, isolated physical write and rollback verified\n";
}

void verifyOriginalConditionalRuleStreams(const QDir& directory,const QJsonArray& objects) {
    using namespace linaccess;
    // Independent source walk: count the actual serialized binary blocks and
    // compare exact bytes and order, not a guessed interpretation of a rule.
    static const QRegularExpression block(R"((?mi)^\s*ConditionalFormat\s*=\s*Begin\s*\n((?:\s*0x[0-9a-f]+\s*,?\s*\n)+)\s*End\s*$)");
    static const QRegularExpression hex(R"(0x([0-9a-fA-F]+))");
    int forms=0,reports=0;
    for(const auto& item:objects){
        const auto artifact=item.toObject();const auto kind=artifact["kind"].toString();
        if(kind!="form"&&kind!="report")continue;
        QFile file(directory.filePath(artifact["file"].toString()));assert(file.open(QIODevice::ReadOnly));
        const auto bytes=file.readAll();assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1().toLower());
        auto source=decodeVbaSource(bytes);source.replace("\r\n","\n");
        QList<QByteArray> expected,actual;auto matches=block.globalMatch(source);
        while(matches.hasNext()){auto match=matches.next();QByteArray data;auto parts=hex.globalMatch(match.captured(1));while(parts.hasNext())data+=QByteArray::fromHex(parts.next().captured(1).toLatin1());expected.append(data);}
        const auto layout=parseAccessFormLayout(source);
        for(const auto& control:layout.controls)if(control.conditionalFormatSeen){assert(!control.conditionalFormatInvalid&&!control.conditionalFormatData.isEmpty());actual.append(control.conditionalFormatData);}
        assert(actual==expected);if(kind=="form")forms+=actual.size();else reports+=actual.size();
    }
    assert(forms==16&&reports==16);
    std::cout<<"Original conditional-format streams: exact bytes in 16 form and 16 report controls verified; interpretation remains open\n";
}

void verifyOriginalReportPrinterSelection(const QDir& directory,const QJsonArray& objects) {
    using namespace linaccess;using Kind=AccessReportPrinterKind;
    int defaults=0,named=0,sortOnlyReports=0;
    for(const auto& item:objects) {
        const auto artifact=item.toObject();if(artifact["kind"].toString()!="report")continue;
        QFile input(directory.filePath(artifact["file"].toString()));assert(input.open(QIODevice::ReadOnly));
        const auto bytes=input.readAll();assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1().toLower());
        const auto result=parseAccessReportPrinterSelection(decodeVbaSource(bytes));
        const auto name=artifact["name"].toString();const bool bon=name=="Druck ltzte Re Bon"||name=="DruckBonReSearch";
        if(name=="Kassenbericht"||name=="Tagesbericht"||name=="Tagesberichte alle Tage gruppiert"){
            const auto layout=parseAccessFormLayout(decodeVbaSource(bytes));assert(layout.reportGroups.size()==6&&layout.reportGroupSections.size()==6);
            const QStringList sortFields{"Jahr","Monat","Tag"};
            for(int i=0;i<6;++i){
                assert(nativeReportSortOnlyLevel(layout,i)==(i<3));
                if(i<3){const auto& group=layout.reportGroups[i];assert(group.controlSource==sortFields[i]&&group.sortOrder==true&&!group.groupOn&&!group.groupInterval&&!group.keepTogether);}
            }
            for(const auto& band:layout.reportGroupSections)assert(band.levelProven&&band.level>=3&&band.level<=5);
            int zeroFooter=0;for(const auto& control:layout.controls){
                if(nativeReportZeroHeightFooterControl(layout,control)){assert(control.visible&&control.height==0);++zeroFooter;}
                else assert(nativeReportControlGeometry(layout,control));
            }
            assert(zeroFooter==2&&layout.reportPageBreaks.size()==1);
            const auto marker=layout.reportPageBreaks.first();assert(marker.supported&&marker.topKnown&&marker.visible&&marker.top==layout.sectionHeights.value(marker.section));
            int footerLevel=-1;for(const auto& band:layout.reportGroupSections)if(!band.header&&band.section==marker.section&&band.levelProven)footerLevel=band.level;
            assert(footerLevel==3);for(int outer=0;outer<footerLevel;++outer)assert(nativeReportSortOnlyLevel(layout,outer));
            ++sortOnlyReports;
        }

        assert(result.kind==(bon?Kind::Named:Kind::Default));
        assert(result.legacyDriverSettings&&result.legacyPageSettings&&result.prtMip&&result.publicDevMode);
        const auto& mip=*result.prtMip;const auto& mode=*result.publicDevMode;
        assert(mip.itemsAcross==1&&!mip.dataOnly&&mip.columnSpacing==360&&mip.rowSpacing==0&&mip.itemLayout==1953&&mode.orientation==1);
        if(bon){
            ++named;assert(!result.device.isEmpty()&&!mip.defaultSize&&mip.itemWidth==3990&&mode.driverExtraBytes==112&&mode.paperSize==141&&!mode.paperWidth&&!mode.paperLength&&!accessReportPortablePaperSize(mode));
            if(name=="Druck ltzte Re Bon")assert(mip.left==284&&mip.top==284&&mip.right==224&&mip.bottom==0&&mip.itemHeight==500);
            else assert(mip.left==216&&mip.top==284&&mip.right==224&&mip.bottom==113&&mip.itemHeight==501);
        } else {
            ++defaults;assert(result.device.isEmpty()&&mip.defaultSize&&mode.paperSize==9&&accessReportPortablePaperSize(mode)==QSize(2100,2970));
        }
    }
    assert(defaults==7&&named==2&&sortOnlyReports==3);
    std::cout<<"Original day reports: nine proven sort-only levels, six zero-height footer controls, three end-of-footer markers; nine actual grouped levels still require original group metadata\n";
    std::cout<<"Original report printer selection/page metadata: seven default A4 targets, two named receipts with unknown medium; no printer names emitted\n";
}

void verifyOriginalJournalFocus(QSqlDatabase db,const QDir& directory,const QJsonArray& objects) {
    using namespace linaccess;
    QByteArray bytes;
    for(const auto& item:objects) {
        const auto artifact=item.toObject();if(artifact["kind"]!="form"||artifact["name"]!="ufrmJournal")continue;
        assert(bytes.isEmpty()&&artifact["sha256"].toString()=="b4e35a47588a7b18a07b4cc31f01e537c25eca7341a955d4a7a2ffd5627e55d8");
        QFile source(directory.filePath(artifact["file"].toString()));assert(source.open(QIODevice::ReadOnly));bytes=source.readAll();
        assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1());
    }
    assert(!bytes.isEmpty());
    AccessFormPreview preview("ufrmJournal",bytes,{},db);preview.show();QApplication::setActiveWindow(&preview);QApplication::processEvents();
    auto root=makePreviewFormObject(preview);auto* grid=preview.findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    assert(preview.hasDataSource()&&grid&&grid->isVisible()&&root->member("CurrentView",{}).asNumber()==2);
    auto* model=grid->model();assert(model->rowCount()==59960&&model->columnCount()==2&&model->headerData(0,Qt::Horizontal).toString()=="Artikel"&&model->headerData(1,Qt::Horizontal).toString()=="Summe");
    assert(model->headerData(0,Qt::Horizontal,Qt::UserRole).toString()=="Bezeichnung"&&model->headerData(1,Qt::Horizontal,Qt::UserRole).toString()=="Summe");
    QSqlQuery check(db);assert(check.exec("SELECT ID FROM tblJournal ORDER BY ID DESC LIMIT 1 OFFSET 59959")&&check.next());const auto id=check.value(0).toLongLong();check.finish();
    grid->setCurrentIndex(model->index(59959,0));grid->setFocus();QApplication::processEvents();
    assert(root->member("CurrentRecord",{}).asNumber()==59960&&root->item("ID").asNumber()==id&&!preview.hasUnsavedChanges());
    const QByteArray code=R"VBA(Sub FocusJournal(controlName As String)
DoCmd.GoToControl controlName
Me.Tag=Screen.ActiveControl.Name
If Screen.ActiveDatasheet.SelTop <> 59960 Then Err.Raise 5
If Screen.ActiveDatasheet.SelHeight <> 0 Then Err.Raise 5
If Screen.ActiveDatasheet.SelWidth <> 0 Then Err.Raise 5
End Sub
Sub SelectJournal()
DoCmd.RunCommand acCmdSelectAllRecords
If Screen.ActiveDatasheet.SelTop <> 1 Then Err.Raise 5
If Screen.ActiveDatasheet.SelHeight <> 59960 Then Err.Raise 5
If Screen.ActiveDatasheet.SelWidth <> 2 Then Err.Raise 5
End Sub
)VBA";
    AccessFormPreview caller("original journal focus caller","Begin Form\nEnd\n",code,db);
    for(const auto& expected:QStringList{"Bezeichnung","Summe"}) {
        std::vector<VbaValue> args{VbaValue::string(expected.toStdString())};
        const auto result=caller.executeProcedure("FocusJournal",args);assert(result.status==VbaExecutionStatus::Completed);
        assert(makePreviewFormObject(caller)->member("Tag",{}).asText()==expected.toStdString());
        assert(model->headerData(grid->currentIndex().column(),Qt::Horizontal,Qt::UserRole).toString()==expected&&grid->currentIndex().row()==59959);
        assert(root->member("CurrentRecord",{}).asNumber()==59960&&root->item("ID").asNumber()==id&&!preview.hasUnsavedChanges());
        assert(root->member("SelTop",{}).asNumber()==59960&&root->member("SelLeft",{}).asNumber()==(expected=="Bezeichnung"?1:2)&&root->member("SelHeight",{}).asNumber()==0&&root->member("SelWidth",{}).asNumber()==0);
    }
    std::vector<VbaValue> rejected{VbaValue::string("ID")};const auto result=caller.executeProcedure("FocusJournal",rejected);
    assert(result.status==VbaExecutionStatus::Error&&result.errorNumber==2110&&grid->currentIndex().column()==1&&root->item("ID").asNumber()==id&&!preview.hasUnsavedChanges());
    // The exact original locked text field also opens the actual
    // read-only Zoom dialog on the same physical journal record.
    std::vector<VbaValue> zoomField{VbaValue::string("Bezeichnung")};
    assert(caller.executeProcedure("FocusJournal",zoomField).status==VbaExecutionStatus::Completed);
    assert(check.prepare("SELECT Bezeichnung FROM tblJournal WHERE ID=?"));check.addBindValue(id);assert(check.exec()&&check.next());auto expectedText=check.value(0).toString();assert(!check.next());check.finish();
    expectedText.replace("\r\n","\n").replace('\r','\n');
    bool zoomSeen=false;QTimer timer;timer.setSingleShot(true);
    QObject::connect(&timer,&QTimer::timeout,&preview,[&]{
        auto* dialog=qobject_cast<QDialog*>(QApplication::activeModalWidget());assert(dialog&&dialog->objectName()=="native-cell-zoom");
        auto* editor=dialog->findChild<QPlainTextEdit*>("native-cell-zoom-text");assert(editor&&editor->isReadOnly()&&editor->toPlainText()==expectedText);
        zoomSeen=true;dialog->findChild<QDialogButtonBox*>()->button(QDialogButtonBox::Close)->click();
    });
    timer.start(0);makePreviewApplicationObject(caller)->member("DoCmd",{}).object->member("RunCommand",{VbaValue::integer(179)});timer.stop();
    assert(zoomSeen&&root->item("ID").asNumber()==id&&root->member("CurrentRecord",{}).asNumber()==59960&&!preview.hasUnsavedChanges());
    // Find a genuinely existing journal label whose first exact occurrence
    // is far into the materialized recordset, not in the old 10,000 row cap.
    assert(check.exec("SELECT ID, Bezeichnung FROM tblJournal ORDER BY ID DESC"));
    QSet<QString> seen;QString sought;qlonglong targetId=0;int targetRow=-1;
    for(int row=0;check.next();++row) {
        const auto label=check.value(1).toString();
        if(!label.isEmpty()&&!seen.contains(label)) {
            seen.insert(label);
            if(row>=10000&&row<59959){sought=label;targetId=check.value(0).toLongLong();targetRow=row;break;}
        }
    }
    check.finish();assert(targetRow>=10000&&!sought.isEmpty());
    QApplication::setActiveWindow(&preview);grid->setFocus();grid->setCurrentIndex(model->index(0,0));QApplication::processEvents();assert(grid->hasFocus());
    QTest::keyClick(grid,Qt::Key_F,Qt::ControlModifier);QApplication::processEvents();
    auto* dialog=preview.findChild<QDialog*>("access-find-dialog");assert(dialog&&dialog->isVisible());
    auto* scope=dialog->findChild<QComboBox*>("access-find-field");auto* match=dialog->findChild<QComboBox*>("access-find-match");
    auto* sensitive=dialog->findChild<QCheckBox*>("access-find-case");auto* text=dialog->findChild<QLineEdit*>("access-find-text");
    auto* next=dialog->findChild<QPushButton*>("access-find-next");assert(scope&&match&&sensitive&&text&&next&&scope->currentData().toString()=="Bezeichnung");
    match->setCurrentIndex(1);sensitive->setChecked(true);text->setText(sought);next->click();QApplication::processEvents();
    assert(root->item("ID").asNumber()==targetId&&root->member("CurrentRecord",{}).asNumber()==targetRow+1&&grid->currentIndex()==model->index(targetRow,0)&&!preview.hasUnsavedChanges());
    text->setText("linaccess-original-journal-nonmatch-7dfab0f1");next->click();assert(root->item("ID").asNumber()==targetId&&grid->currentIndex()==model->index(targetRow,0)&&!preview.hasUnsavedChanges());
    dialog->reject();
    // Find a real rendered currency amount as it appears in the original
    // selected datasheet, with the independent raw ID/amount SQL as oracle.
    assert(check.exec("SELECT ID, Summe FROM tblJournal ORDER BY ID DESC"));
    QString wanted;qlonglong wantedId=0;int wantedRow=-1;
    const auto firstDisplay=model->data(model->index(0,1),Qt::DisplayRole).toString();
    for(int row=0;check.next();++row) {
        const auto display=model->data(model->index(row,1),Qt::DisplayRole).toString();
        if(row>0&&!check.value(1).isNull()&&!display.isEmpty()&&display!=firstDisplay) {
            assert(!display.contains(QChar(0)));
            wanted=display;wantedId=check.value(0).toLongLong();wantedRow=row;break;
        }
    }
    check.finish();assert(wantedRow>0);
    QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete);
    QApplication::setActiveWindow(&preview);grid->setFocus();grid->setCurrentIndex(model->index(0,1));QApplication::processEvents();assert(grid->hasFocus());
    QTest::keyClick(grid,Qt::Key_F,Qt::ControlModifier);QApplication::processEvents();
    auto* displayDialog=preview.findChild<QDialog*>("access-find-dialog");assert(displayDialog&&displayDialog->isVisible());
    auto* displayScope=displayDialog->findChild<QComboBox*>("access-find-field");
    auto* displayMatch=displayDialog->findChild<QComboBox*>("access-find-match");
    auto* displayFormat=displayDialog->findChild<QCheckBox*>("access-find-formatted");
    auto* displayQuery=displayDialog->findChild<QLineEdit*>("access-find-text");
    auto* displayNext=displayDialog->findChild<QPushButton*>("access-find-next");
    assert(displayScope&&displayMatch&&displayFormat&&displayQuery&&displayNext&&displayScope->currentData().toString()=="Summe");
    displayFormat->setChecked(true);displayMatch->setCurrentIndex(1);displayQuery->setText(wanted);displayNext->click();QApplication::processEvents();
    assert(root->item("ID").asNumber()==wantedId&&root->member("CurrentRecord",{}).asNumber()==wantedRow+1&&grid->currentIndex()==model->index(wantedRow,1)&&!preview.hasUnsavedChanges());
    displayDialog->reject();

    QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete);
    QApplication::setActiveWindow(&preview);grid->setFocus();grid->setCurrentIndex(model->index(59957,0));QApplication::processEvents();
    assert(grid->hasFocus()&&root->member("CurrentRecord",{}).asNumber()==59958);
    QTest::keyClick(grid,Qt::Key_Space,Qt::ShiftModifier);
    assert(root->member("SelTop",{}).asNumber()==59958&&root->member("SelHeight",{}).asNumber()==1&&root->member("SelWidth",{}).asNumber()==2);
    QTest::keyClick(grid,Qt::Key_Down,Qt::ShiftModifier);
    QTest::keyClick(grid,Qt::Key_Down,Qt::ShiftModifier);
    assert(root->member("SelTop",{}).asNumber()==59958&&root->member("SelHeight",{}).asNumber()==3&&root->member("SelWidth",{}).asNumber()==2);
    assert(grid->selectionModel()->selectedIndexes().size()==6);
    // Copy the actual three rendered records, not the hidden ID or only
    // the anchor. A multiple-record result must be plain external text.
    const auto quote=[](QString text) {
        if(text.contains('\t')||text.contains('\n')||text.contains('\r')||text.contains('"')){text.replace('"',"\"\"");text='"'+text+'"';}
        return text;
    };
    QString expectedCopy="Bezeichnung\tSumme";
    for(int row=59957;row<=59959;++row)
        expectedCopy+='\n'+quote(model->data(model->index(row,0),Qt::DisplayRole).toString())+'\t'+quote(model->data(model->index(row,1),Qt::DisplayRole).toString());
    QApplication::clipboard()->setText("old clipboard");
    QTest::keyClick(grid,Qt::Key_C,Qt::ControlModifier);
    assert(QApplication::clipboard()->text()==expectedCopy);
    assert(root->member("SelHeight",{}).asNumber()==3&&grid->selectionModel()->selectedIndexes().size()==6);
    QTest::keyClick(grid,Qt::Key_Down,Qt::ShiftModifier);
    assert(root->member("SelHeight",{}).asNumber()==3);
    QTest::keyClick(grid,Qt::Key_Up,Qt::ShiftModifier);
    assert(root->member("SelTop",{}).asNumber()==59958&&root->member("SelHeight",{}).asNumber()==2&&grid->selectionModel()->selectedIndexes().size()==4);
    QTest::keyClick(grid,Qt::Key_Up,Qt::ShiftModifier);
    assert(root->member("SelHeight",{}).asNumber()==1);
    QTest::keyClick(grid,Qt::Key_Up,Qt::ShiftModifier);
    assert(root->member("SelTop",{}).asNumber()==59957&&root->member("SelHeight",{}).asNumber()==2);
    QTest::keyClick(grid,Qt::Key_Space,Qt::ShiftModifier);
    assert(root->member("SelHeight",{}).asNumber()==0&&grid->currentIndex()==model->index(59957,0));
    QTest::keyClick(grid,Qt::Key_Space,Qt::ShiftModifier);
    QTest::keyClick(grid,Qt::Key_Up,Qt::ShiftModifier);
    QTest::keyClick(grid,Qt::Key_Escape);
    assert(root->member("SelHeight",{}).asNumber()==0&&root->member("SelWidth",{}).asNumber()==0&&!preview.hasUnsavedChanges());

    grid->setCurrentIndex(model->index(29999,1));QApplication::processEvents();
    assert(root->member("CurrentRecord",{}).asNumber()==30000);
    QTest::keyClick(grid,Qt::Key_A,Qt::ControlModifier);
    assert(root->member("SelTop",{}).asNumber()==1&&root->member("SelLeft",{}).asNumber()==1&&root->member("SelHeight",{}).asNumber()==59960&&root->member("SelWidth",{}).asNumber()==2);
    assert(grid->selectionModel()->isSelected(model->index(0,0))&&grid->selectionModel()->isSelected(model->index(59959,1)));
    assert(root->member("CurrentRecord",{}).asNumber()==30000);
    QString expectedAll="Bezeichnung\tSumme";
    for(int row=0;row<model->rowCount();++row)
        expectedAll+='\n'+quote(model->data(model->index(row,0),Qt::DisplayRole).toString())+'\t'+quote(model->data(model->index(row,1),Qt::DisplayRole).toString());
    QApplication::clipboard()->setText("old clipboard");
    QTest::keyClick(grid,Qt::Key_C,Qt::ControlModifier);
    assert(QApplication::clipboard()->text()==expectedAll&&root->member("SelHeight",{}).asNumber()==59960);
    QTest::keyClick(grid,Qt::Key_Escape);
    assert(root->member("SelHeight",{}).asNumber()==0);
    QTest::keyClick(grid,Qt::Key_Space,Qt::ControlModifier|Qt::ShiftModifier);
    assert(root->member("SelHeight",{}).asNumber()==59960&&grid->selectionModel()->isSelected(model->index(0,1)));
    QTest::keyClick(grid,Qt::Key_Escape);
    assert(root->member("SelHeight",{}).asNumber()==0&&!preview.hasUnsavedChanges());
    std::vector<VbaValue> noArguments;const auto selectedAll=caller.executeProcedure("SelectJournal",noArguments);
    assert(selectedAll.status==VbaExecutionStatus::Completed);
    assert(root->member("SelHeight",{}).asNumber()==59960);
    grid->setCurrentIndex(model->index(29998,1));QApplication::processEvents();
    assert(root->member("CurrentRecord",{}).asNumber()==29999&&root->member("SelHeight",{}).asNumber()==0&&!preview.hasUnsavedChanges());

    grid->scrollTo(model->index(29999,0),QAbstractItemView::PositionAtTop);QApplication::processEvents();
    auto* header=grid->verticalHeader();auto* selector=header->viewport();assert(header->isVisible());
    const auto point=[&](int row){return QPoint(selector->width()/2,header->sectionViewportPosition(row)+header->sectionSize(row)/2);};
    const auto start=point(29999),last=point(30001),middle=point(30000);
    assert(selector->rect().contains(start)&&selector->rect().contains(last)&&selector->rect().contains(middle));
    QTest::mousePress(selector,Qt::LeftButton,Qt::NoModifier,start);QApplication::processEvents();
    assert(root->member("SelTop",{}).asNumber()==30000&&root->member("SelHeight",{}).asNumber()==1);
    const auto move=[&](QPoint where,Qt::MouseButtons buttons){
        QMouseEvent moveEvent(QEvent::MouseMove,QPointF(where),QPointF(selector->mapToGlobal(where)),Qt::NoButton,buttons,Qt::NoModifier);QApplication::sendEvent(selector,&moveEvent);
    };
    move(last,Qt::LeftButton);
    assert(root->member("SelTop",{}).asNumber()==30000&&root->member("SelHeight",{}).asNumber()==3&&grid->selectionModel()->selectedIndexes().size()==6);
    move(middle,Qt::LeftButton);
    assert(root->member("SelHeight",{}).asNumber()==2);
    QTest::mouseRelease(selector,Qt::LeftButton,Qt::NoModifier,middle);QApplication::processEvents();
    assert(root->member("SelHeight",{}).asNumber()==2&&root->member("CurrentRecord",{}).asNumber()==30000);
    move(last,Qt::NoButton);assert(root->member("SelHeight",{}).asNumber()==2);
    grid->setFocus();QTest::keyClick(grid,Qt::Key_Escape);
    assert(root->member("SelHeight",{}).asNumber()==0&&!preview.hasUnsavedChanges());

    grid->setCurrentIndex(model->index(29999,1));QApplication::processEvents();grid->setFocus();
    QTest::keyClick(grid,Qt::Key_Space,Qt::ControlModifier);
    assert(root->member("SelTop",{}).asNumber()==1&&root->member("SelLeft",{}).asNumber()==2&&root->member("SelHeight",{}).asNumber()==59960&&root->member("SelWidth",{}).asNumber()==1);
    assert(grid->selectionModel()->isSelected(model->index(0,1))&&grid->selectionModel()->isSelected(model->index(59959,1))&&!grid->selectionModel()->isSelected(model->index(0,0)));
    QTest::keyClick(grid,Qt::Key_Left,Qt::ShiftModifier);
    assert(root->member("SelLeft",{}).asNumber()==1&&root->member("SelWidth",{}).asNumber()==2);
    QTest::keyClick(grid,Qt::Key_Right,Qt::ShiftModifier);
    assert(root->member("SelLeft",{}).asNumber()==2&&root->member("SelWidth",{}).asNumber()==1);
    QString expectedColumn="Summe";
    for(int row=0;row<model->rowCount();++row)expectedColumn+='\n'+quote(model->data(model->index(row,1),Qt::DisplayRole).toString());
    QApplication::clipboard()->setText("old clipboard");
    QTest::keyClick(grid,Qt::Key_C,Qt::ControlModifier);
    assert(QApplication::clipboard()->text()==expectedColumn&&root->member("SelHeight",{}).asNumber()==59960);
    assert(root->member("CurrentRecord",{}).asNumber()==30000);
    QTest::keyClick(grid,Qt::Key_Space,Qt::ControlModifier);
    assert(root->member("SelHeight",{}).asNumber()==0&&root->member("SelWidth",{}).asNumber()==0&&!preview.hasUnsavedChanges());
    QTest::keyClick(grid,Qt::Key_Space,Qt::ControlModifier);
    root->assign("SelWidth",VbaValue::longInteger(0));
    assert(root->member("SelHeight",{}).asNumber()==0);
    QTest::keyClick(grid,Qt::Key_Space,Qt::ControlModifier);
    QTest::keyClick(grid,Qt::Key_Escape);
    assert(root->member("SelHeight",{}).asNumber()==0);
    QTest::keyClick(grid,Qt::Key_Space,Qt::ControlModifier);
    grid->setCurrentIndex(model->index(29998,1));QApplication::processEvents();
    assert(root->member("CurrentRecord",{}).asNumber()==29999&&root->member("SelHeight",{}).asNumber()==0);

    // Actual original journal: mouse field-edge selection creates a
    // stored-cell rectangle, without selecting records or entering EXT.
    grid->scrollTo(model->index(29999,0),QAbstractItemView::PositionAtTop);QApplication::processEvents();
    auto* dataViewport=grid->viewport();
    const auto mouseCell=[&](int row,int column,bool edge){const auto rect=grid->visualRect(model->index(row,column));return QPoint(edge?rect.left()+2:rect.center().x(),rect.center().y());};
    const auto firstMouse=mouseCell(29999,0,true),lastMouse=mouseCell(30000,1,false);
    assert(dataViewport->rect().contains(firstMouse)&&dataViewport->rect().contains(lastMouse));
    QTest::mousePress(dataViewport,Qt::LeftButton,Qt::NoModifier,firstMouse);
    QMouseEvent cellMotion(QEvent::MouseMove,QPointF(lastMouse),QPointF(dataViewport->mapToGlobal(lastMouse)),Qt::NoButton,Qt::LeftButton,Qt::NoModifier);
    QApplication::sendEvent(dataViewport,&cellMotion);
    assert(root->member("SelTop",{}).asNumber()==30000&&root->member("SelHeight",{}).asNumber()==2&&root->member("SelLeft",{}).asNumber()==1&&root->member("SelWidth",{}).asNumber()==2);
    QTest::mouseRelease(dataViewport,Qt::LeftButton,Qt::NoModifier,lastMouse);QApplication::processEvents();
    QString mouseCells;
    for(int row=29999;row<=30000;++row) {
        if(row>29999)mouseCells+="\r\n";
        mouseCells+=quote(model->data(model->index(row,0),Qt::DisplayRole).toString())+'\t'+quote(model->data(model->index(row,1),Qt::DisplayRole).toString());
    }
    grid->setFocus();QTest::keyClick(grid,Qt::Key_C,Qt::ControlModifier);
    assert(QApplication::clipboard()->text()==mouseCells&&root->member("CurrentRecord",{}).asNumber()==30000&&!preview.hasUnsavedChanges());
    QTest::keyClick(grid,Qt::Key_Escape);assert(root->member("SelHeight",{}).asNumber()==0);
    grid->setCurrentIndex(model->index(29999,0));QApplication::processEvents();grid->setFocus();
    auto* extendStatus=preview.findChild<QLabel*>("access-record-status");assert(extendStatus);
    const auto previousStatus=extendStatus->text();
    QTest::keyClick(grid,Qt::Key_F8);assert(extendStatus->text()=="EXT");
    QTest::keyClick(grid,Qt::Key_Right);
    assert(root->member("SelTop",{}).asNumber()==30000&&root->member("SelLeft",{}).asNumber()==1&&root->member("SelHeight",{}).asNumber()==1&&root->member("SelWidth",{}).asNumber()==2);
    QTest::keyClick(grid,Qt::Key_Down);
    assert(root->member("SelTop",{}).asNumber()==30000&&root->member("SelHeight",{}).asNumber()==2&&root->member("SelWidth",{}).asNumber()==2&&grid->selectionModel()->selectedIndexes().size()==4);
    QString expectedCells;
    for(int row=29999;row<=30000;++row) {
        if(row>29999)expectedCells+="\r\n";
        expectedCells+=quote(model->data(model->index(row,0),Qt::DisplayRole).toString())+'\t'+quote(model->data(model->index(row,1),Qt::DisplayRole).toString());
    }
    QApplication::clipboard()->setText("old clipboard");QTest::keyClick(grid,Qt::Key_C,Qt::ControlModifier);
    assert(QApplication::clipboard()->text()==expectedCells&&root->member("SelHeight",{}).asNumber()==2);
    QTest::keyClick(grid,Qt::Key_F8,Qt::ShiftModifier);
    assert(root->member("SelHeight",{}).asNumber()==1&&root->member("SelWidth",{}).asNumber()==2);
    QTest::keyClick(grid,Qt::Key_F8,Qt::ShiftModifier);
    assert(root->member("SelHeight",{}).asNumber()==0&&extendStatus->text()=="EXT");
    QTest::keyClick(grid,Qt::Key_Right);
    assert(root->member("SelWidth",{}).asNumber()==2);
    QTest::keyClick(grid,Qt::Key_Escape);
    assert(root->member("CurrentRecord",{}).asNumber()==30000&&root->member("SelHeight",{}).asNumber()==0&&root->member("SelWidth",{}).asNumber()==0&&!preview.hasUnsavedChanges());
    assert(extendStatus->text()==previousStatus);
    QTest::keyClick(grid,Qt::Key_F8);QTest::keyClick(grid,Qt::Key_Down);
    assert(root->member("SelHeight",{}).asNumber()==2);
    grid->setCurrentIndex(model->index(29998,0));QApplication::processEvents();
    assert(root->member("CurrentRecord",{}).asNumber()==29999&&root->member("SelHeight",{}).asNumber()==0&&extendStatus->text()!="EXT");

    grid->setCurrentIndex(model->index(29999,0));QApplication::processEvents();grid->setFocus();
    QTest::keyClick(grid,Qt::Key_F8);QTest::keyClick(grid,Qt::Key_Right);
    assert(root->member("SelTop",{}).asNumber()==30000&&root->member("SelWidth",{}).asNumber()==2);
    root->assign("SelHeight",VbaValue::longInteger(2));
    assert(root->member("SelHeight",{}).asNumber()==2&&root->member("SelWidth",{}).asNumber()==2);
    root->assign("SelWidth",VbaValue::longInteger(1));
    root->assign("SelTop",VbaValue::longInteger(29999));
    root->assign("SelLeft",VbaValue::longInteger(2));
    assert(root->member("SelTop",{}).asNumber()==29999&&root->member("SelLeft",{}).asNumber()==2&&root->member("SelHeight",{}).asNumber()==2&&root->member("SelWidth",{}).asNumber()==1);
    assert(grid->selectionModel()->isSelected(model->index(29998,1))&&grid->selectionModel()->isSelected(model->index(29999,1))&&grid->selectionModel()->selectedIndexes().size()==2);
    assert(extendStatus->text()!="EXT");
    QApplication::clipboard()->setText("old clipboard");QTest::keyClick(grid,Qt::Key_C,Qt::ControlModifier);
    assert(QApplication::clipboard()->text()==quote(model->data(model->index(29998,1),Qt::DisplayRole).toString())+"\r\n"+quote(model->data(model->index(29999,1),Qt::DisplayRole).toString()));
    int selectionError=0;try{root->assign("SelTop",VbaValue::longInteger(59960));}catch(const VbaRuntimeError& failure){selectionError=failure.number;}
    assert(selectionError!=0&&root->member("SelTop",{}).asNumber()==29999&&root->member("SelHeight",{}).asNumber()==2&&root->member("CurrentRecord",{}).asNumber()==30000);
    root->assign("SelHeight",VbaValue::longInteger(0));
    assert(root->member("SelHeight",{}).asNumber()==0&&root->member("SelWidth",{}).asNumber()==0&&!preview.hasUnsavedChanges());
    QTest::keyClick(grid,Qt::Key_Space,Qt::ControlModifier);
    assert(root->member("SelHeight",{}).asNumber()==59960);
    selectionError=0;try{root->assign("SelHeight",VbaValue::longInteger(2));}catch(const VbaRuntimeError& failure){selectionError=failure.number;}
    assert(selectionError==3251&&root->member("SelHeight",{}).asNumber()==59960);
    root->assign("SelHeight",VbaValue::longInteger(0));
    QTest::keyClick(grid,Qt::Key_Space,Qt::ShiftModifier);
    assert(root->member("SelWidth",{}).asNumber()==2);
    selectionError=0;try{root->assign("SelLeft",VbaValue::longInteger(2));}catch(const VbaRuntimeError& failure){selectionError=failure.number;}
    assert(selectionError==3251&&root->member("SelWidth",{}).asNumber()==2);
    root->assign("SelWidth",VbaValue::longInteger(0));

    // The original journal is a read-only, six-field, keyed SQL projection.
    // Sort its actual bound Currency field, not a copied synthetic table or
    // displayed rounded strings. The hidden integral ID anchors the same row.
    QApplication::setActiveWindow(&preview);grid->setFocus();
    grid->setCurrentIndex(model->index(29999,1));QApplication::processEvents();
    const auto anchorId=root->item("ID").asNumber();const auto anchorAmount=root->item("Summe");
    const auto sameAmount=[](const VbaValue& left,const VbaValue& right) {
        return left.kind==right.kind&&(left.kind==VbaValue::Kind::Null||
            (left.kind==VbaValue::Kind::Currency&&left.currencyUnits==right.currencyUnits));
    };
    const auto layout=parseAccessFormLayout(decodeVbaSource(bytes));
    const auto sumControl=std::find_if(layout.controls.cbegin(),layout.controls.cend(),[](const auto& control){return control.name=="Summe";});
    assert(sumControl!=layout.controls.cend()&&sumControl->controlSource=="Summe");
    const auto displayAmount=[&](const QVariant& value) {
        if(sumControl->format.isEmpty())return qtFieldText(value,"CURRENCY_TICKS");
        if(value.isNull()) {
            const auto nullText=accessExplicitNullDisplay(sumControl->format.toUtf8().toStdString());
            return nullText?QString::fromStdString(*nullText):QString{};
        }
        return QString::fromStdString(formatAccessTableNumber(qtFieldValue(value,"CURRENCY_TICKS"),
            sumControl->format.toUtf8().toStdString(),sumControl->decimalPlaces).asText());
    };
    auto commands=makePreviewApplicationObject(caller)->member("DoCmd",{}).object;
    for(const bool descending:{true,false}) {
        commands->member("RunCommand",{VbaValue::integer(descending?164:163)});QApplication::processEvents();
        model=grid->model();
        assert(model->rowCount()==59960&&model->columnCount()==2&&grid->currentIndex().column()==1&&
            root->item("ID").asNumber()==anchorId&&sameAmount(root->item("Summe"),anchorAmount)&&
            root->member("OrderByOn",{}).truthy()&&!root->member("AllowEdits",{}).truthy()&&!preview.hasUnsavedChanges());
        const int position=static_cast<int>(root->member("CurrentRecord",{}).asNumber())-1;
        assert(position==grid->currentIndex().row()&&position>=0&&position<59960);
        assert(check.exec(QString("SELECT Summe FROM tblJournal ORDER BY Summe ")+(descending?"DESC":"ASC")));
        QVector<QVariant> sample;
        int row=0;
        while(check.next()) {
            assert(row<model->rowCount()&&!(model->flags(model->index(row,1))&Qt::ItemIsEditable));
            const auto value=check.value(0);
            assert(model->data(model->index(row,1),Qt::DisplayRole).toString()==displayAmount(value));
            if(row==0||row==29999||row==59959)sample.append(value);
            ++row;
        }
        assert(row==59960&&sample.size()==3&&!check.lastError().isValid());check.finish();
        const int positions[]{0,29999,59959};
        for(int i=0;i<3;++i) {
            grid->setCurrentIndex(model->index(positions[i],1));QApplication::processEvents();
            assert(sameAmount(root->item("Summe"),qtFieldValue(sample[i],"CURRENCY_TICKS")));
        }
        grid->setCurrentIndex(model->index(position,1));grid->setFocus();QApplication::processEvents();
        assert(root->item("ID").asNumber()==anchorId&&sameAmount(root->item("Summe"),anchorAmount)&&!preview.hasUnsavedChanges());
    }
    // A selected multi-field range is not silently interpreted as one sort key.
    grid->setCurrentIndex(model->index(grid->currentIndex().row(),0));QApplication::processEvents();
    QTest::keyClick(grid,Qt::Key_F8);QTest::keyClick(grid,Qt::Key_Right);
    const auto order=root->member("OrderBy",{}).asText();int sortError=0;
    try{commands->member("RunCommand",{VbaValue::integer(164)});}catch(const VbaRuntimeError& error){sortError=error.number;}
    assert(sortError==2046&&root->member("OrderBy",{}).asText()==order&&root->item("ID").asNumber()==anchorId&&!preview.hasUnsavedChanges());
    QTest::keyClick(grid,Qt::Key_Escape);
    assert(caller.close()&&preview.close());
    std::cout<<"Original ufrmJournal control focus: 59960 rows, separate VBA caller, exact visible fields and hidden ID refusal verified\n";
    std::cout<<"Original ufrmJournal sort: 59960 actual Currency values in both orders, hidden primary-key anchor and read-only state verified\n";
}

void verifyOriginalEmbeddedJournalFocus(QSqlDatabase db,const QDir& directory,const QJsonArray& objects) {
    using namespace linaccess;
    QByteArray parentBytes;
    for(const auto& item:objects) {
        const auto artifact=item.toObject();
        if(artifact["kind"]!="form"||artifact["name"]!="frmRegistrierkasse")continue;
        QFile file(directory.filePath(artifact["file"].toString()));assert(file.open(QIODevice::ReadOnly));
        parentBytes=file.readAll();assert(QCryptographicHash::hash(parentBytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1());
    }
    assert(!parentBytes.isEmpty());
    // Actual unchanged parent/SourceObject layouts. Parent VBA is isolated
    // here, not claimed executed; original sale handlers run separately.
    AccessFormPreview parent("frmRegistrierkasse",parentBytes,{},db);
    parent.show();QApplication::setActiveWindow(&parent);QApplication::processEvents();
    AccessFormPreview* child=nullptr;QTableView* grid=nullptr;
    for(auto* candidate:parent.findChildren<QTableView*>("access-form-datasheet")) {
        auto* form=dynamic_cast<AccessFormPreview*>(candidate->parentWidget());if(!form)continue;
        if(makePreviewFormObject(*form)->member("Name",{}).asText()=="ufrmJournal"){assert(!child);child=form;grid=candidate;}
    }
    assert(child&&grid&&grid->isVisible()&&grid->model()->rowCount()==59960);
    grid->setCurrentIndex(grid->model()->index(29999,1));grid->setFocus();QApplication::processEvents();assert(grid->hasFocus());
    const auto parentRoot=makePreviewFormObject(parent),childRoot=makePreviewFormObject(*child);
    const auto application=makePreviewApplicationObject(parent),commands=application->member("DoCmd",{}).object,screen=application->member("Screen",{}).object;
    const auto parentOrder=parentRoot->member("OrderBy",{}).asText();
    // The exact register parent is unbound. Retain its own runtime state
    // without pretending it exposes a parent record number.
    int parentRecordError=0;try{(void)parentRoot->member("CurrentRecord",{});}catch(const VbaRuntimeError& error){parentRecordError=error.number;}
    assert(parentRecordError!=0);
    parentRoot->assign("Tag",VbaValue::string("embedded journal parent witness"));
    const auto parentTag=parentRoot->member("Tag",{}).asText();
    const auto anchor=childRoot->item("ID").asNumber();
    assert(screen->member("ActiveForm",{}).object->member("Name",{}).asText()=="frmRegistrierkasse");
    auto active=screen->member("ActiveDatasheet",{}).object;
    assert(active->member("Name",{}).asText()=="ufrmJournal"&&active->member("SelTop",{}).asNumber()==30000);
    // Real original financial field selection, independent physical
    // counts for Null and exact Currency, no parent filter or record edit.
    QSqlQuery filterCheck(db);
    assert(filterCheck.prepare("SELECT Summe FROM tblJournal WHERE ID=?"));filterCheck.addBindValue(anchor);assert(filterCheck.exec()&&filterCheck.next()&&filterCheck.value(0).isNull());filterCheck.finish();
    assert(filterCheck.exec("SELECT count(*) FROM tblJournal WHERE Summe IS NULL")&&filterCheck.next());const auto nullCount=filterCheck.value(0).toInt();filterCheck.finish();
    commands->member("RunCommand",{VbaValue::integer(208)});QApplication::processEvents();
    assert(childRoot->member("FilterOn",{}).truthy()&&grid->model()->rowCount()==nullCount&&childRoot->item("Summe").kind==VbaValue::Kind::Null);
    commands->member("RunCommand",{VbaValue::integer(144)});QApplication::processEvents();
    assert(!childRoot->member("FilterOn",{}).truthy()&&grid->model()->rowCount()==59960);
    childRoot->assign("Filter",VbaValue::string(""));
    grid->setCurrentIndex(grid->model()->index(29999,1));grid->setFocus();QApplication::processEvents();
    assert(childRoot->item("ID").asNumber()==anchor&&childRoot->item("Summe").kind==VbaValue::Kind::Null);
    commands->member("RunCommand",{VbaValue::integer(277)});QApplication::processEvents();
    assert(childRoot->member("FilterOn",{}).truthy()&&grid->model()->rowCount()==59960-nullCount&&childRoot->item("Summe").kind==VbaValue::Kind::Currency);
    commands->member("RunCommand",{VbaValue::integer(144)});QApplication::processEvents();assert(grid->model()->rowCount()==59960);childRoot->assign("Filter",VbaValue::string(""));
    assert(filterCheck.exec("SELECT ID,Summe FROM tblJournal WHERE Summe IS NOT NULL ORDER BY ID DESC LIMIT 1")&&filterCheck.next());const auto currencyId=filterCheck.value(0).toLongLong(),currency=filterCheck.value(1).toLongLong();filterCheck.finish();
    assert(filterCheck.prepare("SELECT count(*) FROM tblJournal WHERE ID>?"));filterCheck.addBindValue(currencyId);assert(filterCheck.exec()&&filterCheck.next());const auto currencyIndex=filterCheck.value(0).toInt();filterCheck.finish();
    assert(filterCheck.prepare("SELECT count(*) FROM tblJournal WHERE Summe=?"));filterCheck.addBindValue(currency);assert(filterCheck.exec()&&filterCheck.next());const auto currencyCount=filterCheck.value(0).toInt();filterCheck.finish();
    assert(currencyCount>0&&currencyCount<59960);
    grid->setCurrentIndex(grid->model()->index(currencyIndex,1));grid->setFocus();QApplication::processEvents();
    assert(childRoot->item("ID").asNumber()==currencyId&&childRoot->item("Summe").kind==VbaValue::Kind::Currency&&childRoot->item("Summe").currencyUnits==currency);
    commands->member("RunCommand",{VbaValue::integer(208)});QApplication::processEvents();
    assert(childRoot->member("FilterOn",{}).truthy()&&grid->model()->rowCount()==currencyCount&&childRoot->item("Summe").currencyUnits==currency);
    commands->member("RunCommand",{VbaValue::integer(144)});QApplication::processEvents();
    assert(!childRoot->member("FilterOn",{}).truthy()&&grid->model()->rowCount()==59960);childRoot->assign("Filter",VbaValue::string(""));
    grid->setCurrentIndex(grid->model()->index(currencyIndex,1));grid->setFocus();QApplication::processEvents();
    assert(childRoot->item("ID").asNumber()==currencyId);
    commands->member("RunCommand",{VbaValue::integer(277)});QApplication::processEvents();
    assert(childRoot->member("FilterOn",{}).truthy()&&grid->model()->rowCount()==59960-nullCount-currencyCount&&childRoot->item("Summe").kind==VbaValue::Kind::Currency&&childRoot->item("Summe").currencyUnits!=currency);
    commands->member("RunCommand",{VbaValue::integer(144)});QApplication::processEvents();assert(grid->model()->rowCount()==59960);childRoot->assign("Filter",VbaValue::string(""));
    assert(!parentRoot->member("FilterOn",{}).truthy()&&parentRoot->member("Tag",{}).asText()==parentTag&&!parent.hasUnsavedChanges()&&!child->hasUnsavedChanges());
    grid->setCurrentIndex(grid->model()->index(29999,1));grid->setFocus();QApplication::processEvents();assert(childRoot->item("ID").asNumber()==anchor);
    // Default navigation follows the actual focused datasheet, while the
    // named unbound register remains the explicitly addressed main form.
    commands->member("GoToControl",{VbaValue::string("Bezeichnung")});
    assert(grid->currentIndex().column()==0&&grid->hasFocus()&&childRoot->item("ID").asNumber()==anchor);
    int controlError=0;try{commands->member("GoToControl",{VbaValue::string("ID")});}catch(const VbaRuntimeError& error){controlError=error.number;}
    assert(controlError==2110&&grid->currentIndex().column()==0&&childRoot->item("ID").asNumber()==anchor);
    QSqlQuery navigation(db);assert(navigation.exec("SELECT ID FROM tblJournal ORDER BY ID DESC LIMIT 1 OFFSET 59959")&&navigation.next());
    const auto lastId=navigation.value(0).toLongLong();navigation.finish();
    commands->member("GoToRecord",{VbaValue::integer(-1),VbaValue::string(""),VbaValue::integer(3)});
    assert(childRoot->member("CurrentRecord",{}).asNumber()==59960&&childRoot->item("ID").asNumber()==lastId&&grid->currentIndex().column()==0);
    commands->member("RunCommand",{VbaValue::integer(67)});
    assert(childRoot->member("CurrentRecord",{}).asNumber()==1&&grid->currentIndex().row()==0);
    commands->member("RunCommand",{VbaValue::integer(65)});
    assert(childRoot->member("CurrentRecord",{}).asNumber()==2);
    commands->member("RunCommand",{VbaValue::integer(66)});
    assert(childRoot->member("CurrentRecord",{}).asNumber()==1);
    commands->member("GoToRecord",{VbaValue::integer(-1),VbaValue::string(""),VbaValue::integer(4),VbaValue::longInteger(30000)});
    assert(childRoot->member("CurrentRecord",{}).asNumber()==30000&&childRoot->item("ID").asNumber()==anchor);
    int namedError=0,newError=0;
    try{commands->member("GoToRecord",{VbaValue::integer(2),VbaValue::string("frmRegistrierkasse"),VbaValue::integer(3)});}catch(const VbaRuntimeError& error){namedError=error.number;}
    try{commands->member("RunCommand",{VbaValue::integer(28)});}catch(const VbaRuntimeError& error){newError=error.number;}
    assert(namedError!=0&&newError==2046&&childRoot->item("ID").asNumber()==anchor&&
        parentRoot->member("Tag",{}).asText()==parentTag&&!parent.hasUnsavedChanges()&&!child->hasUnsavedChanges());
    commands->member("GoToControl",{VbaValue::string("Summe")});
    assert(grid->currentIndex().column()==1&&childRoot->item("ID").asNumber()==anchor);
    commands->member("RunCommand",{VbaValue::integer(164)});QApplication::processEvents();
    assert(childRoot->item("ID").asNumber()==anchor&&childRoot->member("OrderByOn",{}).truthy()&&grid->currentIndex().column()==1&&
        parentRoot->member("OrderBy",{}).asText()==parentOrder&&parentRoot->member("Tag",{}).asText()==parentTag);
    // Filtering the already sorted original field and sorting that
    // filtered sheet keep the actual selected physical key. Removing both
    // overlays restores the complete journal; reapply restores the pair.
    commands->member("RunCommand",{VbaValue::integer(208)});QApplication::processEvents();
    assert(childRoot->member("FilterOn",{}).truthy()&&childRoot->member("OrderByOn",{}).truthy()&&grid->model()->rowCount()==nullCount&&childRoot->item("ID").asNumber()==anchor&&grid->currentIndex().column()==1);
    grid->setFocus();QApplication::processEvents();
    commands->member("RunCommand",{VbaValue::integer(163)});QApplication::processEvents();
    assert(childRoot->item("ID").asNumber()==anchor&&childRoot->member("FilterOn",{}).truthy()&&childRoot->member("OrderByOn",{}).truthy()&&grid->model()->rowCount()==nullCount);
    commands->member("RunCommand",{VbaValue::integer(144)});QApplication::processEvents();
    assert(!childRoot->member("FilterOn",{}).truthy()&&!childRoot->member("OrderByOn",{}).truthy()&&grid->model()->rowCount()==59960&&childRoot->item("ID").asNumber()==anchor);
    commands->member("RunCommand",{VbaValue::integer(93)});QApplication::processEvents();
    assert(childRoot->member("FilterOn",{}).truthy()&&childRoot->member("OrderByOn",{}).truthy()&&grid->model()->rowCount()==nullCount);
    commands->member("RunCommand",{VbaValue::integer(144)});QApplication::processEvents();assert(grid->model()->rowCount()==59960&&!childRoot->member("FilterOn",{}).truthy()&&!childRoot->member("OrderByOn",{}).truthy());
    childRoot->assign("Filter",VbaValue::string(""));grid->setCurrentIndex(grid->model()->index(29999,1));grid->setFocus();QApplication::processEvents();
    assert(childRoot->item("ID").asNumber()==anchor);commands->member("RunCommand",{VbaValue::integer(164)});QApplication::processEvents();
    assert(childRoot->item("ID").asNumber()==anchor&&childRoot->member("OrderByOn",{}).truthy()&&parentRoot->member("OrderBy",{}).asText()==parentOrder&&parentRoot->member("Tag",{}).asText()==parentTag&&!parent.hasUnsavedChanges()&&!child->hasUnsavedChanges());
    // Find an actual unique, literal original journal label. No protected
    // contents are printed; compare with the independent physical ID.
    QSqlQuery check(db);
    assert(check.exec("SELECT min(ID),Bezeichnung FROM tblJournal WHERE Bezeichnung IS NOT NULL AND Bezeichnung<>'' AND instr(Bezeichnung,'*')=0 AND instr(Bezeichnung,'?')=0 AND instr(Bezeichnung,'[')=0 AND instr(Bezeichnung,']')=0 AND instr(Bezeichnung,'#')=0 GROUP BY Bezeichnung HAVING count(*)=1 ORDER BY min(ID) LIMIT 1")&&check.next());
    const auto target=check.value(0).toLongLong();const auto sought=check.value(1).toString();check.finish();
    grid->setCurrentIndex(grid->model()->index(grid->currentIndex().row(),0));grid->setFocus();QApplication::processEvents();
    commands->member("FindRecord",{VbaValue::string(sought.toStdString()),VbaValue::integer(1),VbaValue::logical(true),VbaValue::integer(2),VbaValue::logical(false),VbaValue::integer(-1),VbaValue::logical(true)});
    assert(childRoot->item("ID").asNumber()==target&&grid->currentIndex().column()==0&&!child->hasUnsavedChanges());
    const auto quote=[](QString text){if(text.contains('\t')||text.contains('\r')||text.contains('\n')||text.contains('"'))return '"'+text.replace('"',"\"\"")+'"';return text;};
    const auto row=grid->currentIndex().row();
    const auto expected=quote(grid->model()->data(grid->model()->index(row,0),Qt::DisplayRole).toString())+'\t'+quote(grid->model()->data(grid->model()->index(row,1),Qt::DisplayRole).toString());
    QTest::keyClick(grid,Qt::Key_F8);QTest::keyClick(grid,Qt::Key_Right);
    assert(active->member("SelWidth",{}).asNumber()==2);
    commands->member("RunCommand",{VbaValue::integer(190)});
    assert(QApplication::clipboard()->text()==expected);
    commands->member("RunCommand",{VbaValue::integer(109)});
    assert(active->member("SelHeight",{}).asNumber()==59960&&childRoot->item("ID").asNumber()==target);
    // A read-only child selection must never send a Delete or PasteAppend
    // to the editable main form behind it.
    for(const auto command:{223,38,191,292}) {
        int error=0;try{commands->member("RunCommand",{VbaValue::integer(command)});}catch(const VbaRuntimeError& failure){error=failure.number;}
        assert(error!=0&&grid->model()->rowCount()==59960&&childRoot->item("ID").asNumber()==target&&
            parentRoot->member("Tag",{}).asText()==parentTag&&!child->hasUnsavedChanges()&&!parent.hasUnsavedChanges());
    }
    QTest::keyClick(grid,Qt::Key_Escape);
    grid->setCurrentIndex(grid->model()->index(grid->currentIndex().row(),0));grid->setFocus();QApplication::processEvents();
    commands->member("RunCommand",{VbaValue::integer(30)});QApplication::processEvents();
    auto* dialog=child->findChild<QDialog*>("access-find-dialog");assert(dialog&&dialog->isVisible());
    assert(dialog->findChild<QComboBox*>("access-find-field")->currentData().toString()=="Bezeichnung");
    dialog->reject();QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete);QApplication::processEvents();
    assert(parentRoot->member("OrderBy",{}).asText()==parentOrder&&!child->hasUnsavedChanges()&&!parent.hasUnsavedChanges());
    assert(parent.close());
    std::cout<<"Original register embedded journal: focused ActiveDatasheet, sort, FindRecord, Copy, SelectAll and read-only action refusal verified without parent changes\n";
    std::cout<<"Original register embedded journal navigation: visible control, first/next/previous/last, record 30000 and named parent refusal verified\n";
}

void verifyOriginalQualifiedLogonProjection(QSqlDatabase db) {
    using namespace linaccess;
    const auto digest=[](const QVariantList& row){QByteArray bytes;QDataStream stream(&bytes,QIODevice::WriteOnly);stream<<row;assert(stream.status()==QDataStream::Ok);return QCryptographicHash::hash(bytes,QCryptographicHash::Sha256);};
    const auto compare=[&](const QString& name){
        const auto source=accessQuerySource(db,name);const auto visual=nativeQueryDesignFromSql(db,source);assert(visual);
        const auto direct=executeAccessQueryPlan(db,compileAccessQuery(source),{}),rebuilt=executeAccessQueryPlan(db,compileAccessQuery(visual->sql),{});
        assert(direct.rows.size()==1&&rebuilt.rows.size()==1&&direct.columns==rebuilt.columns&&direct.columnTypes==rebuilt.columnTypes&&digest(direct.rows[0])==digest(rebuilt.rows[0]));return direct;
    };
    const auto parent=compare("qry_tbl_dzt_angemeldet"),child=compare("~sq_fufrm_qry_tbl_dzt_angemeldet");
    const QStringList expectedFields{"JournalID","Bediener","Zeitpunkt","Zeit","Status"};
    assert(parent.columns.size()==12&&child.columns==expectedFields);
    QVariantList independentlyProjected;
    for(int col=0;col<expectedFields.size();++col){
        const int position=parent.columns.indexOf("qry_tblAnmeldeJournal."+expectedFields[col]);
        assert(position>=0&&parent.columnTypes[position]==child.columnTypes[col]);
        independentlyProjected.append(parent.rows[0][position]);
    }
    assert(digest(independentlyProjected)==digest(child.rows[0]));
    std::cout<<"Original qualified logon parent and child: two exact typed rows and independently matched projected columns verified\n";
}

void verifyOriginalJoinedUpdateDesign(QSqlDatabase db) {
    using namespace linaccess;
    // The pinned physical source has ambiguous timestamp matches. This
    // compares the existing native guard for original and reconstructed
    // SQL on a disposable copy, not a claimed Access 2003 conflict oracle.
    const auto before=cashRowDigest(db);QSqlQuery proof(db);
    assert(proof.exec("SELECT count(*) FROM (SELECT d.rowid FROM tblRechnungenDetails d JOIN tblRechnungskopf h ON d.Datum=h.Datum GROUP BY d.rowid HAVING count(DISTINCT h.ReNr)>1)")&&proof.next());
    const auto conflicts=proof.value(0).toInt();proof.finish();assert(conflicts==76);
    const auto source=accessQuerySource(db,"ReKopfReNrAKTUALReDetReNr");const auto visual=nativeQueryDesignFromSql(db,source);assert(visual&&cashRowDigest(db)==before);
    const auto test=[&](const QString& sql){
        assert(db.transaction());int error=0;std::string explanation;
        try{makeDaoDatabase(db)->member("Execute",{VbaValue::string(sql.toStdString()),VbaValue::integer(128)});}catch(const VbaRuntimeError& e){error=e.number;explanation=e.what();}
        assert(cashRowDigest(db)==before&&db.rollback()&&cashRowDigest(db)==before);
        return std::make_pair(error,explanation);
    };
    const auto a=test(source),b=test(visual->sql);assert(a==b&&a.first==3251&&a.second=="Joined UPDATE has conflicting source values for one target");
    std::cout<<"Original joined update reconstruction: "<<conflicts<<" conflicting targets independently counted; both native refusals and unchanged rows verified\n";
}

void testCashFloatOnly(const QDir& directory,const QJsonArray& objects,const QString& mdb) {
    // Exact user-selected Access 11 handoff. Keep this independent of the
    // historical corpus's snapshot-specific state and expected row counts.
    const QByteArray expected="d9ff0f9d002b3ab59b3336a34e6c09d9c058d5b9b944b754259a78e277e77102";
    {QFile input(mdb);assert(input.open(QIODevice::ReadOnly));QCryptographicHash hash(QCryptographicHash::Sha256);assert(hash.addData(&input)&&hash.result().toHex()==expected);}
    verifyOriginalReportPrinterSelection(directory,objects);
    verifyOriginalConditionalRuleStreams(directory,objects);
    QTemporaryDir temporary;assert(temporary.isValid());auto db=QSqlDatabase::addDatabase("QSQLITE","exact-cash-float");db.setDatabaseName(temporary.filePath("copy.linaccess"));assert(db.open());
    QSqlQuery query(db);assert(query.exec("CREATE TABLE _la_import_log(source_file,kind,name,status,details)"));assert(linaccess::importAccessDatabase(db,mdb)==29);
    verifyOriginalTableDefaultInventory(db,mdb);
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB,status TEXT,format TEXT,source_sha256 TEXT)"));
    QByteArray definition,code;const QString formName="frmRegistrierkasse";
    for(const auto& item:objects){const auto artifact=item.toObject();const auto kind=artifact["kind"].toString(),name=artifact["name"].toString();
        if(kind!="query"&&kind!="form"&&kind!="report"&&kind!="vba"&&kind!="macro"&&kind!="report_metadata"&&kind!="query_metadata")continue;
        QFile input(directory.filePath(artifact["file"].toString()));assert(input.open(QIODevice::ReadOnly));const auto bytes=input.readAll();assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1().toLower());
        if(kind=="form"&&name==formName)definition=bytes;
        if(kind=="vba"&&name=="Form_"+formName){assert(artifact["sha256"].toString()=="6e8e0a0e41e1a1768cff4a0b79a07205c7b0f799eb8b465af5397843ce048ed8");code=bytes;}
        assert(query.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes,status,format,source_sha256) VALUES(?,?,?,?,?,?)"));query.addBindValue(kind);query.addBindValue(name);query.addBindValue(bytes);query.addBindValue(artifact["status"].toString());query.addBindValue(artifact["format"].toString());query.addBindValue(QString::fromLatin1(expected));assert(query.exec());query.finish();
    }
    assert(!definition.isEmpty()&&!code.isEmpty()&&linaccess::installAccessQueryViews(db)>0);
    const auto original=cashRowDigest(db);verifyOriginalJoinedUpdateDesign(db);assert(cashRowDigest(db)==original);verifyOriginalQualifiedLogonProjection(db);assert(cashRowDigest(db)==original);verifyOriginalJournalFocus(db,directory,objects);assert(cashRowDigest(db)==original);verifyOriginalEmbeddedJournalFocus(db,directory,objects);assert(cashRowDigest(db)==original);verifyOriginalQualifiedMissingProjection(db);verifyOriginalMissingSavedProjection(db);verifyOriginalCompoundMissingProjection(db);verifyOriginalDirectFormParameter(db);assert(cashRowDigest(db)==original);assert(db.transaction());
    {
        QMainWindow window;auto* toolbar=window.addToolBar("Project");toolbar->addAction("Test command");toolbar->setEnabled(false);auto* menu=window.menuBar();menu->addMenu("Project")->addAction(toolbar->actions().first());menu->setEnabled(false);
        AccessFormPreview form(formName,definition,code,db,&window);form.show();QApplication::setActiveWindow(&form);QApplication::processEvents();
        const auto opened=form.eventResult("OnOpen"),loaded=form.eventResult("OnLoad");assert(opened&&opened->status==linaccess::VbaExecutionStatus::Completed&&loaded&&loaded->status==linaccess::VbaExecutionStatus::Completed);
        const auto liveQueryRows=cashRowDigest(db);verifyOriginalDirectFormParameter(db,&form);assert(cashRowDigest(db)==liveQueryRows);
        verifyOriginalCashFloatCancel(db,form,code);
        const auto originalFocusRows=cashRowDigest(db);
        auto model=makePreviewFormObject(form),given=model->objectMember("Gegeben",{}).object;
        auto display=model->objectMember("GegebenDisp",{}).object;
        auto* displayWidget=form.findChild<QLineEdit*>("access-control-GegebenDisp");auto* otherWidget=form.findChild<QLineEdit*>("access-control-Andere");
        assert(given&&display&&displayWidget&&otherWidget);
        // A modal dialog has just closed. Restore actual native focus
        // before testing a real within-document control transition.
        QApplication::setActiveWindow(&form);otherWidget->setFocus();QApplication::processEvents();
        assert(displayWidget->isVisible()&&displayWidget->isEnabled()&&otherWidget->hasFocus());
        assert(display->member("OnGotFocus",{}).asText()=="[Event Procedure]");
        given->assign("Value",linaccess::VbaValue::currency(12345));
        assert(given->member("Value",{}).kind==linaccess::VbaValue::Kind::Currency);
        display->member("SetFocus",{});QApplication::processEvents();
        const auto gotFocus=form.eventResult("control:GegebenDisp:GotFocus");
        std::cerr<<"Original cash focus: status="<<(gotFocus?static_cast<int>(gotFocus->status):-1)<<", error="<<(gotFocus?gotFocus->errorNumber:-1)<<", line="<<(gotFocus?gotFocus->line:-1)<<'\n';
        assert(displayWidget->hasFocus()&&gotFocus&&gotFocus->status==linaccess::VbaExecutionStatus::Completed);
        assert(given->member("Value",{}).kind==linaccess::VbaValue::Kind::Null&&cashRowDigest(db)==originalFocusRows);
        std::cout<<"Original cash GegebenDisp GotFocus: prior unbound amount cleared; rows unchanged\n";
        assert(form.close());
    }
    assert(db.rollback()&&cashRowDigest(db)==original);assert(db.transaction());
    verifySyntheticCashFloat(db,formName,definition,code);assert(db.rollback()&&cashRowDigest(db)==original);
    std::cout<<"Recovered cash float: exact-source original Cancel and synthetic-authentication positive/negative bookings; rollback verified.\n";
    verifyOriginalBarcodeSales(db,formName,definition,code);assert(cashRowDigest(db)==original);
    verifyOriginalControlTips(db,directory,objects);assert(cashRowDigest(db)==original);
    verifyOriginalFormNavigation(db,directory,objects);assert(cashRowDigest(db)==original);
    verifyOriginalParkingRebind(db,directory,objects);assert(cashRowDigest(db)==original);
    verifyOriginalParkingWorkflow(db,formName,definition,code);assert(cashRowDigest(db)==original);
    verifyOriginalOpenItemSettlement(db,formName,definition,code);assert(cashRowDigest(db)==original);
    verifyOriginalBasketEditBoundary(db,formName,definition,code);assert(cashRowDigest(db)==original);
    verifyOriginalQuickKeyBoundary(db,formName,definition,code);assert(cashRowDigest(db)==original);
    verifyOriginalCoinList(db);
    verifyOriginalCoinReport(db);
    verifyOriginalImportedTableCopy(db);
    verifyOriginalImportedQueryCopy(db);
    testOriginalArticleMouseSearch(directory,objects,db);
}

void testReportCorpus(const QDir& directory,const QJsonArray& objects,const QString& mdb) {
    QTimer acknowledge;
    QObject::connect(&acknowledge,&QTimer::timeout,[] {
        for (auto* widget : QApplication::topLevelWidgets())
            if (auto* message=qobject_cast<QMessageBox*>(widget)) message->accept();
    });
    acknowledge.start(10);
    QTemporaryDir temporary; assert(temporary.isValid());
    auto db=QSqlDatabase::addDatabase("QSQLITE","report-corpus");
    db.setDatabaseName(temporary.filePath("copy.linaccess")); assert(db.open());
    QSqlQuery query(db);
    assert(query.exec("CREATE TABLE _la_import_log(source_file,kind,name,status,details)"));
    assert(linaccess::importAccessDatabase(db,mdb)==29);
    assert(query.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB,status TEXT,format TEXT)"));
    for (const auto& value : objects) {
        const auto object=value.toObject();
        if (object["kind"]!="query" && object["kind"]!="form" && object["kind"]!="report" && object["kind"]!="vba") continue;
        QFile file(directory.filePath(object["file"].toString())); assert(file.open(QIODevice::ReadOnly));
        const auto bytes=file.readAll();
        assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==object["sha256"].toString().toLatin1().toLower());
        query.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES(?,?,?)");
        query.addBindValue(object["kind"].toString()); query.addBindValue(object["name"].toString()); query.addBindValue(bytes); assert(query.exec()); query.finish();
    }
    // Invoke the unchanged public standard-module function through the native
    // project resolver, over every original table and one absent name.
    bool originalTableExists=false;
    for (const auto& entry:objects) {
        const auto artifact=entry.toObject();
        if (artifact["sha256"]!="4be67ece759c7816795451ec075ca3fe4fd87cd5aab632fcaca6ecb534fea5ba") continue;
        QFile input(directory.filePath(artifact["file"].toString())); assert(input.open(QIODevice::ReadOnly));
        const auto bytes=input.readAll(); assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1());
        const auto analysis=linaccess::analyzeVba(linaccess::decodeVbaSource(bytes).toStdString()); assert(analysis.procedures.size()==1);
        const auto wrapper=QByteArray("Function CheckOriginal(target As String) As Boolean\nCheckOriginal=")+QByteArray::fromStdString(analysis.procedures.front().name)+"(target)\nEnd Function\n";
        AccessFormPreview caller("original TableDefs function","Begin Form\nEnd\n",wrapper,db);
        auto database=linaccess::makeDaoDatabase(db); auto definitions=database->member("TableDefs",{}).object;
        assert(definitions->member("Count",{}).asNumber()==29 && definitions->enumerate().size()==29);
        int checked=0;
        for (const auto& table:db.tables()) {
            if (table.startsWith("_la_") || table.startsWith("sqlite_")) continue;
            std::vector<linaccess::VbaValue> arguments{linaccess::VbaValue::string(table.toStdString())};
            const auto result=caller.executeProcedure("CheckOriginal",arguments);
            assert(result.status==linaccess::VbaExecutionStatus::Completed && result.typedReturnValue);
            assert(result.typedReturnValue->kind==linaccess::VbaValue::Kind::Boolean && result.typedReturnValue->boolean);
            auto definition=database->member("TableDefs",{arguments.front()}).object;
            assert(definition->member("Name",{}).asText()==table.toStdString());
            auto records=definition->member("OpenRecordset",{linaccess::VbaValue::numeric(4)}).object;
            QSqlQuery count(db); assert(count.exec("SELECT COUNT(*) FROM "+db.driver()->escapeIdentifier(table,QSqlDriver::TableName)) && count.next());
            if(!records->member("EOF",{}).truthy())records->member("MoveLast",{});
            assert(records->member("RecordCount",{}).asNumber()==count.value(0).toLongLong());
            const auto catalogCount=definition->member("RecordCount",{});
            assert(catalogCount.asNumber()==count.value(0).toLongLong() && catalogCount.numericType==linaccess::VbaValue::NumericType::Long);
            records->member("Close",{}); ++checked;
        }
        assert(checked==29);
        const QString absent="linaccess_missing_table_for_original_function"; assert(!db.tables().contains(absent));
        std::vector<linaccess::VbaValue> missing{linaccess::VbaValue::string(absent.toStdString())};
        const auto result=caller.executeProcedure("CheckOriginal",missing);
        assert(result.status==linaccess::VbaExecutionStatus::Completed && result.typedReturnValue && result.typedReturnValue->kind==linaccess::VbaValue::Kind::Boolean && !result.typedReturnValue->boolean);
        assert(caller.close()); originalTableExists=true;
    }
    assert(originalTableExists);
    std::cout<<"Original TableDefs function: 29 present and one absent name; record counts independently verified\n";
    // Preserve one originally rejected Unicode-field assignment verbatim,
    // with actual imported values and native DAO records on disposable clones.
    bool originalUnicodeAssignment=false;
    for (const auto& entry:objects) {
        const auto artifact=entry.toObject();
        if (!artifact["sha256"].toString().startsWith("824977e9d7c7")) continue;
        QFile input(directory.filePath(artifact["file"].toString())); assert(input.open(QIODevice::ReadOnly));
        const auto bytes=input.readAll();
        assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1());
        const auto lines=linaccess::decodeVbaSource(bytes).split('\n'); assert(lines.size()>136);
        const auto statement=lines[136].trimmed();
        const QRegularExpression shape(R"(^([\p{L}\p{N}_]+)!([\p{L}\p{N}_]+)\s*=\s*([\p{L}\p{N}_]+)!([\p{L}\p{N}_]+)$)");
        const auto assignment=shape.match(statement); assert(assignment.hasMatch());
        assert(assignment.captured(1)!=assignment.captured(3));
        const auto destinationField=assignment.captured(2),sourceField=assignment.captured(4);
        QVariant expected; QString fieldType;
        for (const auto& table:db.tables()) {
            if (table.startsWith("_la_") || table.startsWith("sqlite_")) continue;
            const auto types=linaccess::sqliteColumnTypes(db,table);
            if (!types.contains(sourceField.toCaseFolded())) continue;
            QSqlQuery source(db);
            const auto column=db.driver()->escapeIdentifier(sourceField,QSqlDriver::FieldName);
            if (!source.exec("SELECT "+column+" FROM "+db.driver()->escapeIdentifier(table,QSqlDriver::TableName)+" WHERE "+column+" IS NOT NULL LIMIT 1") || !source.next()) continue;
            expected=source.value(0); fieldType=types.value(sourceField.toCaseFolded()); break;
        }
        assert(expected.isValid() && !expected.isNull() && !fieldType.isEmpty());
        assert(db.transaction());
        const auto destinationColumn=db.driver()->escapeIdentifier(destinationField,QSqlDriver::FieldName);
        const auto sourceColumn=db.driver()->escapeIdentifier(sourceField,QSqlDriver::FieldName);
        assert(query.exec("CREATE TABLE _la_unicode_source("+sourceColumn+" "+fieldType+")"));
        assert(query.exec("CREATE TABLE _la_unicode_destination("+destinationColumn+" "+fieldType+")"));
        query.prepare("INSERT INTO _la_unicode_source VALUES(?)"); query.addBindValue(expected); assert(query.exec()); query.finish();
        assert(query.exec("INSERT INTO _la_unicode_destination VALUES(NULL)")); query.finish();
        const auto wrapper=("Sub OriginalAssignment("+assignment.captured(1)+" As DAO.Recordset,"+assignment.captured(3)+" As DAO.Recordset)\n"+statement+"\nEnd Sub\n").toUtf8();
        {
            AccessFormPreview caller("original Unicode assignment","Begin Form\nEnd\n",wrapper,db);
            auto database=linaccess::makeDaoDatabase(db);
            auto destination=database->member("OpenRecordset",{linaccess::VbaValue::string("_la_unicode_destination")});
            for (const bool nullSource:{false,true}) {
                if (nullSource) { assert(query.exec("UPDATE _la_unicode_source SET "+sourceColumn+"=NULL")); query.finish(); }
                auto source=database->member("OpenRecordset",{linaccess::VbaValue::string("_la_unicode_source")});
                destination.object->member("Edit",{});
                std::vector<linaccess::VbaValue> arguments{destination,source};
                assert(caller.executeProcedure("OriginalAssignment",arguments).status==linaccess::VbaExecutionStatus::Completed);
                destination.object->member("Update",{});
                assert(query.exec("SELECT "+destinationColumn+" FROM _la_unicode_destination") && query.next());
                assert(nullSource ? query.value(0).isNull() : query.value(0)==expected); query.finish();
                source.object->member("Close",{});
            }
            destination.object->member("Close",{}); assert(caller.close());
        }
        assert(db.rollback()); originalUnicodeAssignment=true;
    }
    assert(originalUnicodeAssignment);
    std::cout<<"Original Unicode DAO assignment: non-Null and Null values independently verified; full handler not executed\n";
    assert(linaccess::installAccessQueryViews(db)>0);
    assert(db.transaction());
    const auto originalFilterCells=verifyOriginalFilter(directory,objects,db);
    assert(originalFilterCells>0 && db.rollback());
    std::cout<<"Original native filter layout/data cells verified: "<<originalFilterCells<<'\n';
    assert(db.transaction());
    // Resolve references taken from the original SQL against original control
    // definitions. Synthetic inputs exercise lookup, not Access result parity.
    const QRegularExpression refs(R"((?:\[Formulare\]|Formulare|\[Forms\]|Forms)\s*!\s*(?:\[([^\]]+)\]|([\p{L}\p{N}_]+))\s*!\s*(?:\[([^\]]+)\]|([\p{L}\p{N}_]+)))",QRegularExpression::CaseInsensitiveOption);
    int referenceCount=0,referencingQueries=0,mutableReferences=0;
    std::vector<std::unique_ptr<AccessFormPreview>> referencedForms;
    QMap<QString,AccessFormPreview*> openForms;
    QMap<QString,linaccess::AccessFormLayout> referencedLayouts;
    std::vector<std::pair<QString,std::shared_ptr<linaccess::VbaObject>>> mutableControls;
    QStringList directQueries,dependentQueries;
    // The three indirect consumers in this corpus each have a single FROM
    // source, followed by either GROUP BY or the statement terminator.
    const QRegularExpression singleSource(R"(\bFROM\s+(?:\[([^\]]+)\]|([\p{L}\p{N}_]+))\s*(?:;|GROUP\s+BY\b))",QRegularExpression::CaseInsensitiveOption);
    QMap<QString,QString> singleSourceQueries;
    for (const auto& value : objects) {
        const auto object=value.toObject(); if (object["kind"]!="query") continue;
        QFile file(directory.filePath(object["file"].toString())); assert(file.open(QIODevice::ReadOnly));
        const auto source=linaccess::decodeVbaSource(file.readAll());
        auto matches=refs.globalMatch(source);
        bool referenced=false;
        while (matches.hasNext()) {
            const auto match=matches.next();
            const auto formName=match.captured(1).isEmpty() ? match.captured(2) : match.captured(1);
            const auto field=match.captured(3).isEmpty() ? match.captured(4) : match.captured(3);
            const auto key=formName.toCaseFolded();
            if (!openForms.contains(key)) {
                QByteArray definition;
                for (const auto& candidate : objects) {
                    const auto form=candidate.toObject();
                    if (form["kind"]!="form" || form["name"].toString().compare(formName,Qt::CaseInsensitive)!=0) continue;
                    QFile input(directory.filePath(form["file"].toString())); assert(input.open(QIODevice::ReadOnly));
                    definition=input.readAll();
                    assert(QCryptographicHash::hash(definition,QCryptographicHash::Sha256).toHex()==form["sha256"].toString().toLatin1().toLower());
                }
                assert(!definition.isEmpty());
                referencedLayouts.insert(key,linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(definition)));
                referencedForms.push_back(std::make_unique<AccessFormPreview>(formName,definition,QByteArray{},db));
                openForms.insert(key,referencedForms.back().get());
            }
            auto control=makePreviewFormObject(*openForms.value(key))->member("Controls",{}).object
                ->member("Item",{linaccess::VbaValue::string(field.toUtf8().toStdString())}).object;
            linaccess::AccessQueryModel lookup;
            const auto initial=control->member("Value",{});
            lookup.execute(db,"SELECT "+match.captured());
            assert(lookup.rowCount()==1);
            const auto expected=linaccess::sqlFieldValue(initial,"");
            const auto actual=lookup.data(lookup.index(0,0));
            assert(actual.isNull()==expected.isNull());
            if (!expected.isNull()) assert(actual.toString()==expected.toString());
            // Defer the synthetic lookup checks until after all original
            // queries run with the values supplied by the open forms.
            const auto& originalLayout=referencedLayouts.value(key);
            for (const auto& item : originalLayout.controls) if (item.name.compare(field,Qt::CaseInsensitive)==0 && item.controlSource.isEmpty())
                mutableControls.emplace_back(match.captured(),control);
            ++referenceCount; referenced=true;
        }
        if (referenced) {
            const auto plan=linaccess::compileAccessQuery(source);
            assert(plan.sql.contains("linaccess_jet_object_value"));
            directQueries.append(object["name"].toString());
            ++referencingQueries;
        } else {
            const auto from=singleSource.match(source);
            if (from.hasMatch()) singleSourceQueries.insert(object["name"].toString(),from.captured(1).isEmpty() ? from.captured(2) : from.captured(1));
        }
    }
    assert(referenceCount==9 && referencingQueries==5);
    for (auto it=singleSourceQueries.cbegin();it!=singleSourceQueries.cend();++it)
        if (directQueries.contains(it.value(),Qt::CaseInsensitive)) dependentQueries.append(it.key());
    assert(dependentQueries.size()==3);
    {
        // Compare DAO snapshots with the installed views, including empty
        // results. This checks native execution, not Access result parity.
        auto database=linaccess::makeDaoDatabase(db);
        for (const auto& name:directQueries+dependentQueries) {
            const auto plan=linaccess::compileAccessQuery(linaccess::accessQuerySource(db,name));
            assert(plan.daoQueryType==0 && plan.parameters.isEmpty());
            auto definition=database->member("QueryDefs",{linaccess::VbaValue::string(name.toUtf8().toStdString())}).object;
            auto rows=definition->member("OpenRecordset",{linaccess::VbaValue::numeric(4)}).object;
            linaccess::SqliteExecutionBudget budget(db);
            QSqlQuery view(db);
            assert(view.exec("SELECT * FROM temp."+db.driver()->escapeIdentifier(name,QSqlDriver::TableName)));
            assert(view.record().count()>0 && rows->member("Fields",{}).object->member("Count",{}).asNumber()==view.record().count());
            int count=0;
            while (view.next()) ++count;
            if(!rows->member("EOF",{}).truthy())rows->member("MoveLast",{});
            assert(!view.lastError().isValid() && rows->member("RecordCount",{}).asNumber()==count);
            rows->member("Close",{});
        }
        std::cout<<"Original saved queries executed with open forms: direct="<<directQueries.size()<<", dependent="<<dependentQueries.size()<<'\n';
    }
    for (const auto& [reference,control]:mutableControls) {
        control->assign("Value",linaccess::VbaValue::numeric(2004));
        linaccess::AccessQueryModel lookup;
        lookup.execute(db,"SELECT "+reference);
        assert(lookup.data(lookup.index(0,0)).toInt()==2004);
        ++mutableReferences;
    }
    mutableControls.clear();
    // Keep the report inventory independent of these synthetic filter inputs.
    for (auto& form : referencedForms) assert(form->close());
    referencedForms.clear();
    assert(db.rollback());
    std::cout<<"Original SQL object references: "<<referenceCount<<", query definitions: "<<referencingQueries<<", mutable input checks: "<<mutableReferences<<'\n';
    int completedInitializers=0;
    QString saleTarget;
    for (const auto& value : objects) {
        const auto module=value.toObject();
        if (module["kind"]!="vba" || module["sha256"].toString().toLatin1().toLower()!="6e8e0a0e41e1a1768cff4a0b79a07205c7b0f799eb8b465af5397843ce048ed8") continue;
        QFile source(directory.filePath(module["file"].toString())); assert(source.open(QIODevice::ReadOnly));
        const auto code=source.readAll();
        assert(QCryptographicHash::hash(code,QCryptographicHash::Sha256).toHex()==module["sha256"].toString().toLatin1().toLower());
        const auto formName=module["name"].toString().mid(5);
        QByteArray definition;
        for (const auto& candidate : objects) {
            const auto form=candidate.toObject(); if (form["kind"]!="form" || form["name"]!=formName) continue;
            QFile file(directory.filePath(form["file"].toString())); assert(file.open(QIODevice::ReadOnly)); definition=file.readAll();
            assert(QCryptographicHash::hash(definition,QCryptographicHash::Sha256).toHex()==form["sha256"].toString().toLatin1().toLower());
        }
        assert(!definition.isEmpty() && db.transaction());
        {
            QMainWindow window;
            auto* toolbar=window.addToolBar("Project"); toolbar->addAction("Test command"); toolbar->setEnabled(false);
            auto* menuBar=window.menuBar(); menuBar->addMenu("Project")->addAction(toolbar->actions().first()); menuBar->setEnabled(false);
            AccessFormPreview initialized(formName,definition,code,db,&window);
            initialized.show(); QApplication::setActiveWindow(&initialized); QApplication::processEvents();
            const auto activated=initialized.eventResult("OnActivate");
            if(!activated || activated->status!=linaccess::VbaExecutionStatus::Completed) std::cerr<<"Original activation failure: status="<<(activated ? static_cast<int>(activated->status) : -1)<<", error="<<(activated ? activated->errorNumber : 0)<<", line="<<(activated ? activated->line : 0)<<'\n';
            assert(activated && activated->status==linaccess::VbaExecutionStatus::Completed);
            const auto opened=initialized.eventResult("OnOpen");
            std::cerr<<"Original OnOpen menu adapter: status="<<(opened ? static_cast<int>(opened->status) : -1)<<", error="<<(opened ? opened->errorNumber : 0)<<", line="<<(opened ? opened->line : 0)<<", menu enabled="<<menuBar->isEnabled()<<'\n';
            assert(opened && opened->status==linaccess::VbaExecutionStatus::Completed && menuBar->isEnabled());
            const auto result=initialized.eventResult("OnLoad");
            if (!result || result->status!=linaccess::VbaExecutionStatus::Completed)
                std::cerr<<"Complex original initializer: bound="<<static_cast<bool>(result)<<", status="<<(result ? static_cast<int>(result->status) : -1)<<", error="<<(result ? result->errorNumber : 0)<<", line="<<(result ? result->line : 0)<<'\n';
            assert(result && result->status==linaccess::VbaExecutionStatus::Completed);
            assert(toolbar->isEnabled());
            const auto tags=verifyOriginalTags(initialized,linaccess::decodeVbaSource(code),db);
            int subforms=0,calculated=0,calculationErrors=0;
            QMap<QString,int> calculationErrorControls;
            QJsonArray calculations;
            const auto layout=linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(definition));
            for (qsizetype index=0;index<layout.controls.size();++index) {
                const auto& control=layout.controls[index];
                if (control.type=="Subform") {
                    auto* child=dynamic_cast<AccessFormPreview*>(initialized.findChild<QWidget*>("access-control-"+control.name));
                    if (child && child->hasDataSource()) ++subforms;
                }
                if (control.controlSource.trimmed().startsWith('=')) {
                    const auto value=makePreviewFormObject(initialized)->item(control.name.toUtf8().toStdString());
                    ++calculated; calculationErrors+=value.kind==linaccess::VbaValue::Kind::Error;
                    if (value.kind==linaccess::VbaValue::Kind::Error) {
                        calculationErrorControls.insert(control.name,value.errorNumber);
                        std::cerr<<"Calculated control position="<<index<<", error="<<value.errorNumber<<'\n';
                    }
                    calculations.append(QJsonObject{{"module_sha256",module["sha256"]},{"control_index",index},
                        {"value_kind",static_cast<int>(value.kind)},{"error_number",value.errorNumber}});
                }
            }
            int originalDomainSums=0;
            const QRegularExpression domainSum(R"domain(^=DSum\(\s*"([^"]+)"\s*[,;]\s*"([^"]+)"(?:\s*[,;]\s*"([^"]*)")?\s*\)$)domain",QRegularExpression::CaseInsensitiveOption);
            for (const auto& control : layout.controls) {
                const auto match=domainSum.match(control.controlSource.trimmed());
                if (!match.hasMatch()) continue;
                // Independently sum the actual projected records in C++; do
                // not reuse the domain adapter's SQLite aggregate result.
                auto domain=match.captured(2);
                domain.replace(']',"]]");
                const auto source="SELECT "+match.captured(1)+" FROM ["+domain+"]"+(match.captured(3).isEmpty() ? QString{} : " WHERE "+match.captured(3));
                const auto plan=linaccess::compileAccessQuery(source);
                const auto rows=linaccess::executeAccessQueryPlan(db,plan,linaccess::bindAccessQueryParameters(plan,{}));
                const bool exactCurrency=rows.columnTypes.value(0)=="CURRENCY_TICKS";
                __int128 expectedTicks=0;
                double expected=0;
                int nonnull=0;
                for (const auto& row : rows.rows) {
                    const auto& value=row.front();
                    if (value.isNull()) continue;
                    if (exactCurrency) {
                        assert(value.userType()==QMetaType::LongLong);
                        expectedTicks+=value.toLongLong();
                    } else expected+=value.toDouble();
                    ++nonnull;
                }
                const auto actual=makePreviewFormObject(initialized)->item(control.name.toUtf8().toStdString());
                if (!nonnull) assert(actual.kind==linaccess::VbaValue::Kind::Null);
                else if (exactCurrency) {
                    assert(expectedTicks>=std::numeric_limits<std::int64_t>::min() && expectedTicks<=std::numeric_limits<std::int64_t>::max());
                    assert(actual.kind==linaccess::VbaValue::Kind::Currency && actual.currencyUnits==expectedTicks);
                } else assert(std::abs(actual.asNumber()-expected)<=1e-8*std::max(1.0,std::abs(expected)));
                ++originalDomainSums;
            }
            assert(originalDomainSums==2);
            const auto current=initialized.eventResult("OnCurrent");
            assert(current && current->status==linaccess::VbaExecutionStatus::Completed);
            // The documented Access 2002+ empty-read-only expression boundary
            // changes two historical results. Preserve every individual error
            // identity, not merely a relaxed aggregate count. These nested
            // eager IIf comparisons are still native error 13; Access 11
            // timing/result parity for them has not been measured.
            auto* basket=dynamic_cast<AccessFormPreview*>(initialized.findChild<QWidget*>("access-control-ufrmBon"));
            assert(basket&&basket->hasDataSource());
            auto basketObject=makePreviewFormObject(*basket);
            assert(basketObject->member("RecordSource",{}).asText()=="qryBon");
            assert(!basketObject->member("AllowEdits",{}).truthy()&&!basketObject->member("AllowAdditions",{}).truthy()&&
                   !basketObject->member("AllowDeletions",{}).truthy());
            QSqlQuery basketRows(db);assert(basketRows.exec("SELECT COUNT(*) FROM tblBon")&&basketRows.next()&&basketRows.value(0).toInt()==0);basketRows.finish();
            const QMap<QString,int> expectedErrors{{"NegBuchOpt",13},{"GegebenDisp",94},{"EKPTmp",13}};
            assert(calculated==34&&calculationErrors==3&&calculationErrorControls==expectedErrors);
            int originalCurrencyChecks=0;
            const QRegularExpression currencyInput(R"currency(CCur\(\s*\[([^\]]+)\]\s*\))currency",QRegularExpression::CaseInsensitiveOption);
            for (const auto& control : layout.controls) {
                const auto input=currencyInput.match(control.controlSource);
                if (!input.hasMatch()) continue;
                auto originalForm=makePreviewFormObject(initialized);
                const auto initial=originalForm->item(control.name.toStdString());
                assert(initial.kind==linaccess::VbaValue::Kind::Error && initial.errorNumber==94);
                auto inputControl=originalForm->member("Controls",{linaccess::VbaValue::string(input.captured(1).toStdString())}).object;
                const auto before=inputControl->member("Value",{});
                assert(before.kind==linaccess::VbaValue::Kind::Null);
                inputControl->assign("Value",linaccess::VbaValue::numeric(1.25));
                const auto actual=originalForm->item(control.name.toStdString());
                assert(actual.kind==linaccess::VbaValue::Kind::Currency && actual.currencyUnits==12500);
                // Pass the original expression's actual typed result through
                // a separate native VBA helper; original code bytes stay intact.
                const QByteArray helperCode="Sub Adjust(ByRef amount As Variant)\nCall Increment(amount)\nEnd Sub\nSub Increment(ByRef amount As Variant)\namount=amount+CCur(\"0.0001\")\nEnd Sub\n";
                AccessFormPreview helper("currency value interop","Begin Form\nEnd\n",helperCode,db);
                std::vector<linaccess::VbaValue> currencyArgs{actual};
                assert(helper.executeProcedure("Adjust",currencyArgs).status==linaccess::VbaExecutionStatus::Completed);
                assert(currencyArgs.front().kind==linaccess::VbaValue::Kind::Currency && currencyArgs.front().currencyUnits==12501);
                assert(helper.close());
                inputControl->assign("Value",before);
                ++originalCurrencyChecks;
            }
            assert(originalCurrencyChecks==1);
            std::cout<<"Original domain sums independently verified: "<<originalDomainSums<<"; original Form_Current completed\n";
            assert(subforms>=2 && calculated>0);
            // Run the unchanged bracket condition from the original source
            // against controls from its unchanged layout. The surrounding
            // synthetic probe is deliberately not counted as its full handler.
            const QRegularExpression bracketCondition(R"(If\s+(\[([^\]]+)\]\s*=\s*-1)\s+Then)",QRegularExpression::CaseInsensitiveOption);
            const auto condition=bracketCondition.match(linaccess::decodeVbaSource(code)); assert(condition.hasMatch());
            const auto fieldName=condition.captured(2);
            const auto probeCode=("Sub BracketProbe()\nIf "+condition.captured(1)+" Then\nMe.Tag=\"selected\"\nElse\nMe.Tag=\"clear\"\nEnd If\nEnd Sub\n").toUtf8();
            AccessFormPreview bracketProbe("original bracket probe",definition,probeCode,db);
            auto probe=makePreviewFormObject(bracketProbe); std::vector<linaccess::VbaValue> probeArguments;
            const auto actualBracketValue=probe->item(fieldName.toStdString());
            assert(actualBracketValue.kind!=linaccess::VbaValue::Kind::Error);
            // This original control is calculated from a combo column. Preserve
            // its read-only semantics rather than manufacturing an assignment.
            try { probe->assignItem(fieldName.toStdString(),linaccess::VbaValue::logical(true)); assert(false); }
            catch(const linaccess::VbaRuntimeError& error) { assert(error.number==2448); }
            const bool selected=actualBracketValue.kind!=linaccess::VbaValue::Kind::Null && actualBracketValue.kind!=linaccess::VbaValue::Kind::Text && actualBracketValue.asNumber()==-1;
            assert(bracketProbe.executeProcedure("BracketProbe",probeArguments).status==linaccess::VbaExecutionStatus::Completed);
            assert(probe->member("Tag",{}).asText()==(selected ? "selected" : "clear"));
            assert(bracketProbe.close());
            std::cout<<"Original bracket condition: native calculated value executed; full handler not executed by this probe\n";
            // Original With/GoToControl/SendKeys paths: real native focus and
            // queued events, with actual calculated source values kept private.
            const auto originalLines=linaccess::decodeVbaSource(code).split('\n');
            // Read the target directly from the hash-checked procedure whose
            // OpenForm at line 1023 fails in the Bridge-only baseline below.
            const auto assignment=QRegularExpression(R"rx(^\s*(\w+)\s*=\s*"([^"]+)"\s*$)rx").match(originalLines.at(1021-1));
            const auto opening=QRegularExpression(R"(^\s*DoCmd\.OpenForm\s+(\w+)\s*,)",QRegularExpression::CaseInsensitiveOption).match(originalLines.at(1023-1));
            assert(assignment.hasMatch() && opening.hasMatch() && assignment.captured(1).compare(opening.captured(1),Qt::CaseInsensitive)==0);
            saleTarget=assignment.captured(2);
            const auto originalAnalysis=linaccess::analyzeVba(linaccess::decodeVbaSource(code).toStdString());
            {
                const auto statement=QRegularExpression(R"sql(\.\s*Execute\s+"((?:[^"]|"")*)"\s*$)sql",QRegularExpression::CaseInsensitiveOption).match(originalLines[2142]);
                assert(statement.hasMatch()); auto sql=statement.captured(1); sql.replace("\"\"","\"");
                const auto plan=linaccess::compileAccessQuery(sql); assert(!plan.makeTable.isEmpty());
                auto projected=sql;
                const QRegularExpression into(R"(\bINTO\s+\[[^\]]+\]\s+(?=FROM\b))",QRegularExpression::CaseInsensitiveOption);
                assert(into.match(projected).hasMatch()); projected.remove(into);
                QStringList projectedColumns;
                const auto rows=[&](const QString& source) {
                    QSqlQuery actual(db); assert(actual.exec(source));
                    assert(actual.record().count()==14);
                    QStringList names; for (int i=0;i<14;++i) names.append(actual.record().fieldName(i));
                    if (projectedColumns.isEmpty()) projectedColumns=names; else assert(names==projectedColumns);
                    std::multiset<QByteArray> result;
                    while (actual.next()) {
                        QJsonArray row;
                        for (int column=0;column<actual.record().count();++column) row.append(QJsonValue::fromVariant(actual.value(column)));
                        result.insert(QJsonDocument(row).toJson(QJsonDocument::Compact));
                    }
                    assert(!actual.lastError().isValid()); return result;
                };
                const auto expected=rows(projected);
                assert(expected.empty()); // No active sale in this unchanged fixture workflow.
                QSqlQuery guard(db); assert(guard.exec("SAVEPOINT original_make_table_probe"));
                const auto target=db.driver()->escapeIdentifier(plan.makeTable,QSqlDriver::TableName);
                assert(guard.exec("DROP TABLE "+target));
                auto database=linaccess::makeDaoDatabase(db);
                database->member("Execute",{linaccess::VbaValue::string(sql.toStdString())});
                assert(database->member("RecordsAffected",{}).asNumber()==expected.size());
                assert(rows("SELECT * FROM "+target)==expected);
                assert(guard.exec("ROLLBACK TO original_make_table_probe") && guard.exec("RELEASE original_make_table_probe"));
                std::cout<<"Original make-table statement: 14 columns, empty-workflow snapshot; "<<expected.size()<<" rows independently compared\n";
            }
            // The original Bridge and MDB have different source hashes. Keep
            // the unchanged Bridge-only path, then exercise a controlled
            // combination with only the target's single MoveSize grid.
            QSqlQuery targetSource(db);
            assert(targetSource.prepare("SELECT source_bytes FROM _la_access_artifacts WHERE kind='form' AND name=? COLLATE NOCASE"));
            targetSource.addBindValue(saleTarget);
            assert(targetSource.exec() && targetSource.next());
            const auto saleLayout=linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(targetSource.value(0).toByteArray()));
            assert(!targetSource.next());
            const auto currentMacro=saleLayout.events.value("oncurrent");
            const auto grid=linaccess::jetMacroSources(mdb).value(currentMacro);
            assert(!grid.isEmpty());
            const auto beforePayment=cashSnapshot(db);
            int keyboardHandlers=0,plainTextChecks=0,sourceWorkflowFailures=0,verifiedSales=0,cashPayments=0;
            struct Scenario {int line;bool supplement;bool invoice=false;};
            for (const auto [line,supplement,invoice]:std::array<Scenario,6>{{{229,false},{244,false},{229,true},{244,true},{1943,false},{244,true,true}}}) {
                QString procedure;
                for (const auto& candidate:originalAnalysis.procedures) if (candidate.line<=line) procedure=QString::fromStdString(candidate.name);
                assert(!procedure.isEmpty());
                const auto input=QRegularExpression(R"(^\s*SendKeys\s+\.([\p{L}\p{N}_]+),\s*False\s*$)",QRegularExpression::CaseInsensitiveOption).match(originalLines[line-1].trimmed());
                const auto target=QRegularExpression(R"rx(DoCmd\.GoToControl\s+"([^"]+)")rx",QRegularExpression::CaseInsensitiveOption).match(originalLines[line-2]);
                assert(input.hasMatch() && target.hasMatch());
                QSqlQuery keyboardScope(db);const auto keyboardSavepoint="original_keyboard_"+QString::number(line);assert(keyboardScope.exec("SAVEPOINT "+keyboardSavepoint));
                if(supplement) {
                    assert(keyboardScope.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes,status,format) "
                                                 "VALUES('macro',?,?,'source_only','access-saveastext')"));
                    keyboardScope.addBindValue(currentMacro);
                    keyboardScope.addBindValue(grid);
                    assert(keyboardScope.exec());
                    const auto actions=linaccess::loadNativeMacro(db,currentMacro);
                    assert(actions.size()==1 && actions.front().name=="MoveSize" && !actions.front().condition);
                    // Isolate both signs at four fractional places. No source
                    // form, VBA statement or saved query is rewritten.
                    assert(keyboardScope.exec("UPDATE tblArtikel SET VKP=1.2345"));
                }
                auto keyValue=makePreviewFormObject(initialized)->item(input.captured(1).toStdString());
                if (keyValue.kind==linaccess::VbaValue::Kind::Null) {
                    QString expression;
                    for (const auto& control:layout.controls) if (control.name.compare(input.captured(1),Qt::CaseInsensitive)==0) expression=control.controlSource;
                    const QRegularExpression reference(R"(=\s*\[([^\]]+)\]\s*\.\s*\[(?:Form|Formular)\]\s*!\s*\[([^\]]+)\])",QRegularExpression::CaseInsensitiveOption);
                    const auto source=reference.match(expression);
                    if (source.hasMatch()) {
                        const auto canonical=makePreviewFormObject(initialized)->member("Controls",{linaccess::VbaValue::string(source.captured(1).toStdString())}).object->member("Name",{}).asText();
                        auto* child=dynamic_cast<AccessFormPreview*>(controlInDocument(initialized,QString::fromStdString(canonical)));
                        assert(child && child->hasDataSource());
                        auto* records=child->findChild<QComboBox*>("access-record-selector",Qt::FindDirectChildrenOnly); assert(records);
                        if (records->count()==1) {
                            const auto sourceName=QString::fromStdString(makePreviewFormObject(*child)->member("RecordSource",{}).asText());
                            const auto sql=sourceName.trimmed().startsWith("SELECT",Qt::CaseInsensitive) || sourceName.trimmed().startsWith("PARAMETERS",Qt::CaseInsensitive) ? sourceName : linaccess::accessQuerySource(db,sourceName);
                            // Normal search input over unchanged query definitions;
                            // inspect transitive saved queries for LIKE inputs.
                            const auto prepared=primeOriginalSearchInputs(sql,db,initialized,layout);
                            if (prepared) (void)makePreviewFormObject(*child)->member("Requery",{});
                            std::cerr<<"Original keyboard search preconditions: inputs="<<prepared<<", records="<<records->count()-1<<'\n';
                        }
                        for (int index=1;index<records->count() && keyValue.kind==linaccess::VbaValue::Kind::Null;++index) {
                            records->setCurrentIndex(index); assert(records->currentIndex()==index);
                            keyValue=makePreviewFormObject(initialized)->item(input.captured(1).toStdString());
                        }

                    }
                }
                assert(keyValue.kind!=linaccess::VbaValue::Kind::Null && keyValue.kind!=linaccess::VbaValue::Kind::Error);
                const auto keyText=QString::fromStdString(keyValue.asText()); assert(!keyText.isEmpty());
                auto requested=target.captured(1);
                if (requested.startsWith('[') && requested.endsWith(']')) { requested=requested.mid(1,requested.size()-2); requested.replace("]]","]"); }
                const auto canonical=makePreviewFormObject(initialized)->member("Controls",{linaccess::VbaValue::string(requested.toStdString())}).object->member("Name",{}).asText();
                auto* targetWidget=controlInDocument(initialized,QString::fromStdString(canonical));
                auto* targetLine=qobject_cast<QLineEdit*>(targetWidget);
                if (auto* combo=qobject_cast<QComboBox*>(targetWidget);combo && combo->isEditable()) targetLine=combo->lineEdit();
                const bool plain=targetLine && !targetLine->isReadOnly() && !keyText.contains(QRegularExpression(R"([+^%~{}()\x00-\x1f])"));
                QApplication::setActiveWindow(&initialized); targetWidget->setFocus(); QApplication::processEvents();
                if (plain) targetLine->selectAll();
                QVector<QPair<QPointer<QLineEdit>,QString>> before;
                for (auto* editor:initialized.findChildren<QLineEdit*>()) if (editor->objectName().startsWith("access-control-")) before.append({editor,editor->text()});
                const QPointer<QWidget> previousFocus=QApplication::focusWidget();
                OriginalKeyDelivery delivery(initialized);std::vector<linaccess::VbaValue> args;
                // Requery may update the source control during this original
                // handler. Observe its actual value at SendKeys, before queued
                // keys are delivered, rather than using the earlier snapshot.
                std::optional<QString> sentText;linaccess::VbaExecutionResult result;
                {
                    linaccess::VbaDebuggerSession observer([&](const linaccess::VbaDebugPause& pause) {
                        if(pause.reason==linaccess::VbaDebugReason::Breakpoint && !pause.frames.empty() && pause.frames.back().line==line)
                            sentText=QString::fromStdString(makePreviewFormObject(initialized)->item(input.captured(1).toStdString()).asText());
                        return linaccess::VbaDebugAction::Continue;
                    });
                    observer.setBreakpoint(linaccess::decodeVbaSource(code).toStdString(),line);
                    result=initialized.executeProcedure(procedure,args);
                }
                assert(sentText && !sentText->isEmpty());
                if (result.status!=linaccess::VbaExecutionStatus::Completed)
                    std::cerr<<"Original keyboard handler: status="<<static_cast<int>(result.status)<<", error="<<result.errorNumber<<", line="<<result.line<<'\n';
                assert(result.status==linaccess::VbaExecutionStatus::Completed);
                assert(delivery.presses==0); // Wait=False has not delivered yet.
                const QPointer<QWidget> queuedFocus=QApplication::focusWidget();
                auto* queuedEditor=qobject_cast<QLineEdit*>(queuedFocus.data());
                if (auto* combo=qobject_cast<QComboBox*>(queuedFocus.data());combo && combo->isEditable()) queuedEditor=combo->lineEdit();
                QString expectedEntry;
                if (plain) {
                    assert(queuedEditor);
                    expectedEntry=queuedEditor->text();
                    const auto start=queuedEditor->hasSelectedText() ? queuedEditor->selectionStart() : queuedEditor->cursorPosition();
                    expectedEntry.replace(start,queuedEditor->selectedText().size(),*sentText);
                }
                QApplication::processEvents();
                // Wait=False queues the entire sequence. Yield as DoEvents
                // does, including continuations after native focus changes.
                linaccess::drainNativeKeys();
                int changed=0; for (const auto& entry:before) if (entry.first && entry.first->text()!=entry.second) ++changed;
                assert(delivery.presses>0 && delivery.dialogs==0);
                assert(changed>0 || QApplication::focusWidget()!=previousFocus || QApplication::activePopupWidget());
                if (plain) {
                    const auto entered=delivery.sawReturn ? delivery.beforeReturn : queuedEditor->text();
                    if (entered!=expectedEntry) std::cerr<<"Original keyboard entry boundary: receiver matches="<<(delivery.firstReceiver==targetLine)<<", whole selection="<<delivery.initialWholeSelection<<", Return observed="<<delivery.sawReturn<<", source line="<<line<<", expected length="<<expectedEntry.size()<<", entered length="<<entered.size()<<'\n';
                    assert(delivery.firstReceiver==queuedEditor && entered==expectedEntry); ++plainTextChecks;
                    for (const auto& control:layout.controls) if (control.name.compare(QString::fromStdString(canonical),Qt::CaseInsensitive)==0 && !control.afterUpdate.isEmpty()) {
                        const auto updated=initialized.eventResult("control:"+control.name+":AfterUpdate");
                        if (!updated || updated->status!=linaccess::VbaExecutionStatus::Completed)
                            std::cerr<<"Original keyboard AfterUpdate: status="<<(updated ? static_cast<int>(updated->status) : -1)<<", error="<<(updated ? updated->errorNumber : 0)<<", line="<<(updated ? updated->line : 0)<<", source-error="<<initialized.property("la_document_source_error").toInt()<<'\n';
                        assert(updated);
                        if(supplement) {
                            assert(updated->status==linaccess::VbaExecutionStatus::Completed);
                            QSqlQuery sale(db);
                            assert(sale.exec("SELECT Preis,Summe,Menge FROM tblBon") && sale.next());
                            const qint64 expected=line==229 ? -12345 : 12345;
                            assert(sale.value(0).userType()==QMetaType::LongLong && sale.value(0).toLongLong()==expected);
                            assert(sale.value(1).userType()==QMetaType::LongLong && sale.value(1).toLongLong()==expected);
                            assert(sale.value(2).toDouble()==1.0 && !sale.next());
                            if(invoice) verifyOriginalReceiptBoundary(db,initialized,beforePayment);
                            else if(line==244) {
                                verifyOriginalCashPayment(db,initialized,beforePayment);
                                ++cashPayments;
                            }
                            ++verifiedSales;
                        } else if (updated->status!=linaccess::VbaExecutionStatus::Completed) {
                            // The target opens with an available record source;
                            // initialization requests a macro whose source is absent.
                            // An artifact-only database has no owned macro catalog.
                            assert(updated->status==linaccess::VbaExecutionStatus::Error && updated->errorNumber==2485 && updated->line==1023);
                            ++sourceWorkflowFailures;
                        }
                    }
                }
                if (auto* popup=QApplication::activePopupWidget()) popup->close();
                assert(keyboardScope.exec("ROLLBACK TO "+keyboardSavepoint) && keyboardScope.exec("RELEASE "+keyboardSavepoint));
                assert(keyboardScope.exec("SELECT COUNT(*) FROM tblBon") && keyboardScope.next() && keyboardScope.value(0).toInt()==0);
                keyboardScope.finish();
                assert(keyboardScope.exec("SELECT COUNT(*) FROM _la_access_artifacts WHERE kind='macro'") && keyboardScope.next() && keyboardScope.value(0).toInt()==0);
                keyboardScope.finish();
                assert(cashSnapshot(db)==beforePayment);
                // Each unchanged handler starts from the original database state;
                // successful prefixes of a failed later event must not make the
                // next independent keyboard probe enter a checkout branch.
                for(auto* widget:initialized.findChildren<QWidget*>())
                    if(auto* child=dynamic_cast<AccessFormPreview*>(widget);child && child->hasDataSource()) (void)makePreviewFormObject(*child)->member("Requery",{});
                (void)makePreviewFormObject(initialized)->member("Recalc",{});
                ++keyboardHandlers;
            }
            assert(keyboardHandlers==6 && plainTextChecks==6 && sourceWorkflowFailures==2 && verifiedSales==3);
            assert(cashPayments==1);
            std::cout<<"Original cash payment: button click, six journal entries, one invoice line, one header, cleared basket and rollback verified.\n";
            std::cout<<"Three original keyboard sale scenarios verified with the recovered MoveSize macro and both signs, then rolled back.\n";
            std::cout<<"Original With/GoToControl/SendKeys handlers: "<<keyboardHandlers<<", independent plain-text checks: "<<plainTextChecks<<", subsequent unresolved SQL workflow errors: "<<sourceWorkflowFailures<<'\n';
            verifyOriginalCashFloatCancel(db,initialized,code);
            // Execute the unchanged four-position wizard handler, rather than
            // deriving execution success from syntax recognition.
            QString originalOpenProcedure,targetName; bool targetModal=false;
            const auto analysis=linaccess::analyzeVba(linaccess::decodeVbaSource(code).toStdString());
            for (const auto& procedure:analysis.procedures) if (procedure.line<=2409) originalOpenProcedure=QString::fromStdString(procedure.name);
            for (const auto& candidate:objects) {
                const auto artifact=candidate.toObject();
                if (artifact["sha256"]=="4480943bd1372986a103cc2400deca5b3a0305df6dd7fd8b77f701199363b167") {
                    targetName=artifact["name"].toString(); QFile file(directory.filePath(artifact["file"].toString())); assert(file.open(QIODevice::ReadOnly));
                    targetModal=linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(file.readAll())).modal;
                }
            }
            assert(!originalOpenProcedure.isEmpty() && !targetName.isEmpty());
            std::vector<linaccess::VbaValue> noArguments;
            const auto originalOpenResult=initialized.executeProcedure(originalOpenProcedure,noArguments);
            assert(originalOpenResult.status==linaccess::VbaExecutionStatus::Completed);
            AccessFormPreview* originalTarget=nullptr;
            for (auto* widget:QApplication::topLevelWidgets()) if (auto* target=dynamic_cast<AccessFormPreview*>(widget);target && target!=&initialized && target->isVisible() && makePreviewFormObject(*target)->member("Name",{}).asText()==targetName.toStdString()) { assert(!originalTarget); originalTarget=target; }
            assert(originalTarget);
            assert(originalTarget->isModal()==targetModal);
            assert(originalTarget->close());
            std::cout<<"Original four-position OpenForm handler: native target opened and execution completed\n";
            assert(initialized.close());
            QJsonArray events;
            for (auto event=layout.events.cbegin();event!=layout.events.cend();++event) {
                if (event.value().compare("[Event Procedure]",Qt::CaseInsensitive)!=0) continue;
                const auto outcome=initialized.eventResult(event.key());
                events.append(QJsonObject{{"module_sha256",module["sha256"]},{"event",event.key()},
                    {"dispatched",outcome.has_value()},{"status",outcome ? static_cast<int>(outcome->status) : -1},{"error_number",outcome ? outcome->errorNumber : 0},{"line",outcome ? outcome->line : 0}});
            }
            QFile eventInventory(QCoreApplication::applicationDirPath()+"/private-form-event-inventory.json"); assert(eventInventory.open(QIODevice::WriteOnly));
            assert(eventInventory.write(QJsonDocument(events).toJson())>0);
            QFile calculationInventory(QCoreApplication::applicationDirPath()+"/private-form-calculation-inventory.json"); assert(calculationInventory.open(QIODevice::WriteOnly));
            assert(calculationInventory.write(QJsonDocument(calculations).toJson())>0);
            std::cout<<"Complex original Form_Load completed; independently verified control Tags: "<<tags<<", available subforms: "<<subforms<<", calculated controls: "<<calculated<<", calculation error values: "<<calculationErrors<<'\n';
            ++completedInitializers;
        }
        verifySyntheticCashFloat(db,formName,definition,code);
        assert(db.rollback());
    }
    assert(completedInitializers==1);
    int scanned=0,available=0,cells=0,reportAggregateCells=0;
    QJsonArray inventory;
    QMap<QString,int> failures;
    for (const auto& value : objects) {
        const auto object=value.toObject(); if (object["kind"]!="report") continue;
        QFile file(directory.filePath(object["file"].toString())); assert(file.open(QIODevice::ReadOnly));
        const auto bytes=file.readAll();
        assert(QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()==object["sha256"].toString().toLatin1().toLower());
        const auto layout=linaccess::parseAccessFormLayout(linaccess::decodeVbaSource(bytes));
        assert(layout.kind==linaccess::AccessDocumentKind::Report);
        // Source modules are deliberately absent: measure actual record binding,
        // without confusing this structural/data test with VBA execution.
        AccessFormPreview report(object["name"].toString(),bytes,{},db);
        QString status;
        int reportCells=0;
        if (report.hasDataSource()) {
            ++available;
            const auto source=layout.recordSource.trimmed();
            linaccess::AccessQueryPlan plan;
            if (db.tables().contains(source,Qt::CaseInsensitive))
                plan.sql="SELECT * FROM "+db.driver()->escapeIdentifier(source,QSqlDriver::TableName);
            else plan=linaccess::compileAccessQuery(source.startsWith("SELECT",Qt::CaseInsensitive)
                ? source : linaccess::accessQuerySource(db,source));
            const auto bindings=linaccess::bindAccessQueryParameters(plan,{});
            QVector<QString> referenceTypes;(void)linaccess::accessQueryColumns(db,plan,&referenceTypes);
            linaccess::SqliteExecutionBudget budget(db);
            QSqlQuery reference(db); assert(reference.prepare(plan.sql));
            for (auto it=bindings.cbegin();it!=bindings.cend();++it) reference.bindValue(it.key(),it.value());
            assert(reference.exec()); const bool hasRow=reference.next();
            assert((report.findChild<QComboBox*>("access-record-selector")->count()>1)==hasRow);
            for (const auto& control : layout.controls) {
                if (control.controlSource.isEmpty() || control.controlSource.startsWith('=')) continue;
                if (auto* line=report.findChild<QLineEdit*>("access-control-"+control.name)) {
                    assert(line->isReadOnly());
                    auto field=control.controlSource.trimmed();
                    if (field.startsWith('[') && field.endsWith(']')) field=field.mid(1,field.size()-2);
                    const int column=reference.record().indexOf(field);
                    if (hasRow && column>=0) {
                        verifyOriginalBoundText(report,control,line,reference.value(column),referenceTypes.value(column));
                        assert(line->property("la_null").toBool()==reference.value(column).isNull());
                    }
                    if (!line->property("la_null").toBool()) ++reportCells;
                }
            }
            const auto checkedSource=linaccess::executeAccessQueryPlan(db,plan,bindings);
            const QRegularExpression rootSum(R"sum(^=Sum\((.*)\)$)sum",QRegularExpression::CaseInsensitiveOption);
            for (const auto& control:layout.controls) {
                const auto match=rootSum.match(control.controlSource.trimmed());
                if (!match.hasMatch()) continue;
                auto* line=report.findChild<QLineEdit*>("access-control-"+control.name);
                assert(line && line->property("la_calculation_error").toInt()==0);
                ReportSourceAggregateHost expectedHost(checkedSource);
                const auto expectedResult=linaccess::evaluateAccessExpression(control.controlSource.trimmed().mid(1).toUtf8().toStdString(),expectedHost);
                assert(expectedResult.kind!=linaccess::VbaValue::Kind::Error);
                const auto expectedValue=linaccess::sqlFieldValue(expectedResult,"");
                assert(line->property("la_null").toBool()==expectedValue.isNull());
                if (!expectedValue.isNull()) {
                    const auto value=makePreviewFormObject(report)->item(control.name.toStdString());
                    const auto native=value.asNumber(),expected=expectedValue.toDouble();
                    assert(std::abs(native-expected)<=qMax(1e-9,std::abs(expected)*1e-12));
                    if(control.format.isEmpty()) {bool valid=false;const auto displayed=line->text().toDouble(&valid);assert(valid && std::abs(displayed-expected)<=qMax(1e-9,std::abs(expected)*1e-12));}
                    else try {const auto display=linaccess::formatAccessValue(value,control.format.toUtf8().toStdString(),true);assert(line->text()==QString::fromStdString(display.asText()) && !line->property("la_format_error").toInt());}
                    catch(const linaccess::VbaRuntimeError& error) {assert(line->text()==QString("#Fehler (%1)").arg(error.number) && line->property("la_format_error").toInt()==error.number);}
                }
                ++reportAggregateCells;
            }
            cells+=reportCells;
            status=reportCells ? "bound_cells_no_access_reference_oracle" : "source_executed_no_bound_cells";
        } else {
            status="unbound_source";
            try {
                const auto source=layout.recordSource.trimmed();
                const auto sql=source.startsWith("SELECT",Qt::CaseInsensitive) || source.startsWith("PARAMETERS",Qt::CaseInsensitive)
                    ? source : linaccess::accessQuerySource(db,source);
                const auto plan=linaccess::compileAccessQuery(sql);
                if (!plan.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive)) throw linaccess::VbaRuntimeError(3065,"Report source must be SELECT");
                const auto bindings=linaccess::bindAccessQueryParameters(plan,{});
                linaccess::SqliteExecutionBudget budget(db);
                QSqlQuery diagnostic(db);
                bool ok=diagnostic.prepare(plan.sql);
                if (ok) {
                    for (auto it=bindings.cbegin();it!=bindings.cend();++it) diagnostic.bindValue(it.key(),it.value());
                    ok=diagnostic.exec();
                }
                if (!ok) status=failureCategory(diagnostic.lastError().databaseText(),objects,directory);
                else {
                    while (diagnostic.next()) {}
                    if (diagnostic.lastError().isValid()) status=failureCategory(diagnostic.lastError().databaseText(),objects,directory);
                }
            } catch (const linaccess::VbaRuntimeError& error) { status=adapterCategory(error); }
            ++failures[status];
        }
        auto* save=report.findChild<QPushButton*>("access-save-record"); assert(save && !save->isEnabled());
        inventory.append(QJsonObject{{"artifact_sha256",object["sha256"]},{"status",status},{"bound_cells",reportCells},{"vba_executed",false}});
        assert(report.close()); ++scanned;
    }
    assert(scanned==9);
    QFile output(QCoreApplication::applicationDirPath()+"/private-report-inventory.json"); assert(output.open(QIODevice::WriteOnly));
    assert(output.write(QJsonDocument(inventory).toJson())>0);
    std::cout<<"Original reports: "<<scanned<<", executed sources: "<<available<<", non-NULL bound controls: "<<cells<<'\n';
    for (auto it=failures.cbegin();it!=failures.cend();++it) std::cout<<"Report source category "<<it.key().toStdString()<<": "<<it.value()<<'\n';
    std::cout<<"Original report aggregate expressions independently source-row checked: "<<reportAggregateCells<<'\n';
    assert(reportAggregateCells>0);
    assert(available>0 && cells>0);
    acknowledge.stop();
    {
        assert(query.exec("SAVEPOINT original_document_opener"));
        QByteArray openerCode,openerLayout; QString openerName;
        for (const auto& entry:objects) {
            const auto artifact=entry.toObject();
            if (artifact["sha256"]!="8cde46e4573af8191abdbf9eb66d3993b640bbb249fee202872492d3457ad77b") continue;
            QFile input(directory.filePath(artifact["file"].toString())); assert(input.open(QIODevice::ReadOnly)); openerCode=input.readAll();
            assert(QCryptographicHash::hash(openerCode,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1());
            openerName=artifact["name"].toString().mid(5);
        }
        for (const auto& entry:objects) {
            const auto artifact=entry.toObject();
            if (artifact["kind"]!="form" || artifact["name"].toString()!=openerName) continue;
            QFile input(directory.filePath(artifact["file"].toString())); assert(input.open(QIODevice::ReadOnly)); openerLayout=input.readAll();
            assert(QCryptographicHash::hash(openerLayout,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1());
        }
        assert(!openerCode.isEmpty() && !openerLayout.isEmpty());
        const auto source=linaccess::decodeVbaSource(openerCode);
        const auto procedures=linaccess::analyzeVba(source.toStdString()).procedures;
        QString procedure; for (const auto& candidate:procedures) if (candidate.line<=16) procedure=QString::fromStdString(candidate.name);
        const QRegularExpression openCall(R"re(DoCmd\.OpenForm\s+"([^"]+)")re",QRegularExpression::CaseInsensitiveOption);
        const auto call=openCall.match(source); assert(call.hasMatch() && !procedure.isEmpty());
        int unexpectedDialogs=0;
        QTimer dismissUnexpected; dismissUnexpected.setInterval(1);
        QObject::connect(&dismissUnexpected,&QTimer::timeout,[&] {
            if (auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget())) { ++unexpectedDialogs; box->accept(); }
        }); dismissUnexpected.start();
        QTimer openerDeadline; openerDeadline.setSingleShot(true);
        QObject::connect(&openerDeadline,&QTimer::timeout,[] { assert(false && "Original document opener timed out"); }); openerDeadline.start(5000);
        QMainWindow projectWindow;
        auto* projectToolbar=projectWindow.addToolBar("Project"); projectToolbar->addAction("Test command");
        projectWindow.menuBar()->addMenu("Project")->addAction(projectToolbar->actions().first());
        QPointer<AccessFormPreview> target;
        {
            AccessFormPreview opener(openerName,openerLayout,openerCode,db,&projectWindow); opener.show();
            QApplication::setActiveWindow(&opener); QApplication::processEvents();
            std::vector<linaccess::VbaValue> none;
            const auto outcome=opener.executeProcedure(procedure,none);
            if (outcome.status!=linaccess::VbaExecutionStatus::Completed)
                std::cerr<<"Original document opener: status="<<static_cast<int>(outcome.status)<<", error="<<outcome.errorNumber<<", line="<<outcome.line<<'\n';
            assert(outcome.status==linaccess::VbaExecutionStatus::Completed && !opener.isVisible());
            for (auto* widget:QApplication::topLevelWidgets())
                if (auto* candidate=dynamic_cast<AccessFormPreview*>(widget);candidate && candidate!=&opener && candidate->isVisible()
                    && makePreviewFormObject(*candidate)->member("Name",{}).asText()==call.captured(1).toStdString()) { assert(!target); target=candidate; }
            assert(target && target->parentWidget()==&projectWindow);
            for (const auto* event:{"OnOpen","OnLoad","OnActivate","OnCurrent"})
                if (const auto result=target->eventResult(event)) assert(result->status==linaccess::VbaExecutionStatus::Completed);
        }
        QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete);
        assert(target && target->isVisible()); assert(target->close());
        QCoreApplication::sendPostedEvents(nullptr,QEvent::DeferredDelete); assert(!target);
        openerDeadline.stop(); dismissUnexpected.stop(); assert(unexpectedDialogs==0);
        assert(query.exec("ROLLBACK TO original_document_opener")); assert(query.exec("RELEASE original_document_opener"));
        std::cout<<"Original document opener: unchanged handler closes caller, target survives caller destruction\n";
    }
    {
        assert(query.exec("SAVEPOINT original_login_boundary"));
        // The archived MDB and this Access 11.0 bridge are separate source
        // snapshots. Do not copy any login row between them.
        QFile loginSource(mdb);assert(loginSource.open(QIODevice::ReadOnly));
        QCryptographicHash sourceHash(QCryptographicHash::Sha256);assert(sourceHash.addData(&loginSource));loginSource.close();
        const auto mdbFingerprint=sourceHash.result().toHex();
        QFile manifest(directory.filePath("manifest.json"));assert(manifest.open(QIODevice::ReadOnly));
        const auto declared=QJsonDocument::fromJson(manifest.readAll()).object().value("source").toObject().value("sha256").toString().toLatin1().toLower();
        assert(declared=="d9ff0f9d002b3ab59b3336a34e6c09d9c058d5b9b944b754259a78e277e77102");
        const auto countLogin=[&](const QString& table,const QString& where=QString{}) {
            QSqlQuery rows(db);assert(rows.exec("SELECT COUNT(*) FROM "+table+where) && rows.next());return rows.value(0).toInt();
        };
        const int loginBefore=countLogin("tblAnmeldung"),positiveBefore=countLogin("tblAnmeldung"," WHERE AnmeldeID>0"),journalBefore=countLogin("tblAnmeldejournal");
        if(mdbFingerprint=="fd3cc0c4613348152d6d8f694bcd51f0fe941129180dbbcffcb42fda4f2a3f5b") assert(loginBefore==1);
        else if(mdbFingerprint==declared) assert(loginBefore==0);
        QByteArray loginCode,loginLayout; QString loginName;
        for (const auto& entry:objects) {
            const auto artifact=entry.toObject();
            if (artifact["sha256"]!="fa72dad21f4875398da7de601750d963c1d5d1292a36f3db6fbc240ed66959ba") continue;
            QFile input(directory.filePath(artifact["file"].toString())); assert(input.open(QIODevice::ReadOnly)); loginCode=input.readAll();
            assert(QCryptographicHash::hash(loginCode,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1());
            loginName=artifact["name"].toString().mid(5);
        }
        for (const auto& entry:objects) {
            const auto artifact=entry.toObject();
            if (artifact["kind"]!="form" || artifact["name"].toString()!=loginName) continue;
            QFile input(directory.filePath(artifact["file"].toString())); assert(input.open(QIODevice::ReadOnly)); loginLayout=input.readAll();
            assert(QCryptographicHash::hash(loginLayout,QCryptographicHash::Sha256).toHex()==artifact["sha256"].toString().toLatin1());
        }
        assert(!loginCode.isEmpty() && !loginLayout.isEmpty());
        QMainWindow projectWindow;
        auto* toolbar=projectWindow.addToolBar("Project"); toolbar->addAction("Test command");
        projectWindow.menuBar()->addMenu("Project")->addAction(toolbar->actions().first());
        AccessFormPreview login(loginName,loginLayout,loginCode,db,&projectWindow); login.show();
        QApplication::setActiveWindow(&login); QApplication::processEvents();
        const auto opened=login.eventResult("OnOpen");
        assert(opened && opened->status==linaccess::VbaExecutionStatus::Completed);
        const int afterOpen=countLogin("tblAnmeldung");
        std::cout<<"Original login Form_Open status="<<static_cast<int>(opened->status)<<", error="<<opened->errorNumber<<", line="<<opened->line
                 <<", prior rows="<<loginBefore<<", after open="<<afterOpen<<", matching positive ids="<<positiveBefore<<'\n';
        assert(afterOpen==loginBefore-positiveBefore && countLogin("tblAnmeldejournal")==journalBefore);
        auto loginObject=makePreviewFormObject(login);
        auto user=loginObject->member("Controls",{linaccess::VbaValue::string("user")}).object;
        user->member("Requery",{});
        auto* choices=login.findChild<QComboBox*>("access-control-user"); assert(choices && choices->count()>0);
        // Exercise the unchanged original handler with a deliberately synthetic
        // password. It fails on its invalid sixth-column read before comparison;
        // this does not authenticate against or expose original credentials.
        user->assign("Value",linaccess::qtFieldValue(choices->itemData(0)));
        assert(user->member("ColumnCount",{}).asNumber()==5);
        loginObject->assignItem("Psw",linaccess::VbaValue::string("synthetic non-credential input"));
        QString handler;
        for (const auto& procedure:linaccess::analyzeVba(linaccess::decodeVbaSource(loginCode).toStdString()).procedures)
            if (procedure.line<=25) handler=QString::fromStdString(procedure.name);
        assert(!handler.isEmpty());
        int unexpected=0; QTimer dismiss; dismiss.setInterval(1);
        QObject::connect(&dismiss,&QTimer::timeout,[&] { if (auto* box=qobject_cast<QMessageBox*>(QApplication::activeModalWidget())) { ++unexpected; box->accept(); } }); dismiss.start();
        std::vector<linaccess::VbaValue> none;
        const auto outcome=login.executeProcedure(handler,none);
        std::cerr<<"Original login source-column boundary: status="<<static_cast<int>(outcome.status)<<", error="<<outcome.errorNumber<<", line="<<outcome.line<<", dialogs="<<unexpected<<'\n';
        assert(outcome.status==linaccess::VbaExecutionStatus::Error && outcome.errorNumber==5 && outcome.line==34);
        assert(login.isVisible() && unexpected==0);
        // The source-column error must precede both login writes. Do not
        // execute the valid-input branch by altering the original layout.
        assert(countLogin("tblAnmeldung")==afterOpen && countLogin("tblAnmeldejournal")==journalBefore);
        dismiss.stop();
        assert(AccessFormPreview::closeProjectDocuments(db));
        assert(query.exec("ROLLBACK TO original_login_boundary")); assert(query.exec("RELEASE original_login_boundary"));
        assert(countLogin("tblAnmeldung")==loginBefore && countLogin("tblAnmeldejournal")==journalBefore);
    }
    testOriginalKeyboardEvents(directory,objects,db);
    testOriginalTabOrder(directory,objects,db);
    testOriginalPasswordMask(directory,objects);
    testOriginalControlFonts(directory,objects);
    testOriginalAllowEdits(directory,objects,db);
    testOriginalControlDefaults(directory,objects);
    testOriginalArticleMouseSearch(directory,objects,db);
    testOriginalReceiptSearch(directory,objects,db);
    testOriginalTextAlignment(directory,objects);
    testOriginalForeColor(directory,objects);
    testOriginalBackgrounds(directory,objects);
    testOriginalTimer(directory,objects,db);
    testOriginalOpenReport(directory,objects,db);
    testOriginalCalendar(directory,objects,db);
    verifyRecoveredMacroBindings(mdb,db,saleTarget);
}
