#include "native_query_builder.hpp"
#include "native_query_sources.hpp"
#include "native_query_action.hpp"
#include <QSqlQuery>
#include <QSqlError>
#include <QSqlRecord>
#include <QSpinBox>
#include <limits>
#include <algorithm>
#include "access_query.hpp"
#include "vba_runtime.hpp"
#include <QCheckBox>
#include <QComboBox>
#include <QDialog>
#include <QDialogButtonBox>
#include <QHeaderView>
#include <QJsonArray>
#include <QLabel>
#include <QLineEdit>
#include <QPlainTextEdit>
#include <QPushButton>
#include <QRegularExpression>
#include <QSet>
#include <QSignalBlocker>
#include <QStyledItemDelegate>
#include <QTableWidget>
#include <QVBoxLayout>
namespace linaccess {
namespace {
QString quoted(QString name) {
    if(name.isEmpty() || name.size()>64 || !name.isValidUtf16() || name.contains(QChar(0))) throw VbaRuntimeError(5,"Ungültiger Tabellen-, Feld- oder Aliasname.");
    name.replace(']',"]]");return '['+name+']';
}
const QStringList parameterTypes{"Text","Long","Integer","Byte","Single","Double","Currency","DateTime","YesNo"};
QString parameterHeader(const QJsonArray& parameters) {
    if(parameters.size()>64) throw VbaRuntimeError(3251,"Abfrageentwurf unterstützt höchstens64 deklarierte Parameter.");
    QStringList declarations;QSet<QString> names;
    for(const auto& value:parameters) {
        if(!value.isObject())throw VbaRuntimeError(5,"Ungültiger Parameterentwurf.");const auto entry=value.toObject();
        const auto name=entry.value("name").toString().trimmed(),type=entry.value("type").toString();
        if(!parameterTypes.contains(type) || names.contains(name.toCaseFolded()))throw VbaRuntimeError(5,"Parameter benötigen eindeutige Namen und unterstützte Typen.");
        declarations.append(quoted(name)+' '+type);names.insert(name.toCaseFolded());
    }
    return declarations.isEmpty() ? QString{} : "PARAMETERS "+declarations.join(", ")+"; ";
}
std::optional<QJsonArray> editParameters(QWidget* parent,const QJsonArray& initial,const std::function<void()>& checkProject) {
    (void)parameterHeader(initial);QDialog dialog(parent);dialog.setObjectName("native-query-parameters");dialog.setWindowTitle("Abfrageparameter");auto* layout=new QVBoxLayout(&dialog);
    auto* grid=new QTableWidget(0,2,&dialog);grid->setObjectName("native-query-parameter-fields");grid->setHorizontalHeaderLabels({"Name","Typ"});grid->horizontalHeader()->setStretchLastSection(true);layout->addWidget(grid);
    auto* row=new QHBoxLayout;auto* add=new QPushButton("Hinzufügen",&dialog);auto* remove=new QPushButton("Entfernen",&dialog);add->setObjectName("native-query-parameter-add");remove->setObjectName("native-query-parameter-remove");row->addWidget(add);row->addWidget(remove);layout->addLayout(row);
    auto* status=new QLabel(&dialog);status->setTextFormat(Qt::PlainText);layout->addWidget(status);auto* buttons=new QDialogButtonBox(QDialogButtonBox::Ok|QDialogButtonBox::Cancel,&dialog);buttons->button(QDialogButtonBox::Ok)->setObjectName("native-query-parameter-apply");layout->addWidget(buttons);QObject connections;std::optional<QJsonArray> result;
    const auto capture=[&]{QJsonArray values;for(int i=0;i<grid->rowCount();++i)values.append(QJsonObject{{"name",grid->item(i,0)->text().trimmed()},{"type",qobject_cast<QComboBox*>(grid->cellWidget(i,1))->currentText()}});return values;};
    const auto append=[&](const QJsonObject& entry){const int i=grid->rowCount();if(i>=64)return;grid->insertRow(i);auto* name=new QTableWidgetItem(entry.value("name").toString());grid->setItem(i,0,name);auto* type=new QComboBox(grid);type->addItems(parameterTypes);type->setCurrentText(entry.value("type").toString("Text"));grid->setCellWidget(i,1,type);grid->setCurrentCell(i,0);};
    for(const auto& value:initial)append(value.toObject());
    QObject::connect(add,&QPushButton::clicked,&connections,[&]{append({});});QObject::connect(remove,&QPushButton::clicked,&connections,[&]{if(grid->currentRow()>=0)grid->removeRow(grid->currentRow());});
    QObject::connect(buttons,&QDialogButtonBox::rejected,&connections,[&]{dialog.reject();});QObject::connect(buttons,&QDialogButtonBox::accepted,&connections,[&]{try{checkProject();auto values=capture();(void)compileAccessQuery(parameterHeader(values)+"SELECT 1");result=values;dialog.accept();}catch(const std::exception& error){status->setText(QString::fromUtf8(error.what()));}});
    dialog.resize(480,360);if(dialog.exec()!=QDialog::Accepted)return {};return result;
}
const QStringList totalModes{"Group By","Where","Count","Sum","Avg","Min","Max","First","Last","Var","StDev","VarP","StDevP","Expression"};
struct TotalsDesign {bool enabled;QStringList modes;};
std::optional<TotalsDesign> editTotals(QWidget* parent,const QJsonObject& initial,const std::function<void()>& checkProject) {
    QDialog dialog(parent);dialog.setObjectName("native-query-totals");dialog.setWindowTitle("Gruppierung und Aggregate");auto* layout=new QVBoxLayout(&dialog);
    auto* enabled=new QCheckBox("Gruppierung / Aggregate verwenden",&dialog);enabled->setObjectName("native-query-totals-enabled");enabled->setChecked(initial.value("totals").toBool());layout->addWidget(enabled);
    auto* grid=new QTableWidget(0,2,&dialog);grid->setObjectName("native-query-total-fields");grid->setHorizontalHeaderLabels({"Feld / Ausdruck","Funktion"});grid->horizontalHeader()->setStretchLastSection(true);layout->addWidget(grid);
    for(const auto& value:initial.value("fields").toArray()){const auto field=value.toObject();const auto mode=field.value("total").toString("Group By");if(!totalModes.contains(mode))throw VbaRuntimeError(5,"Ungültige gespeicherte Aggregatfunktion.");const int row=grid->rowCount();grid->insertRow(row);auto display=field.value(field.contains("expression") ? "expression" : "name").toString();if(!field.contains("expression") && !initial.value("joins").toArray().isEmpty())display=field.value("table").toString(initial.value("table").toString())+'.'+display;auto* label=new QTableWidgetItem(display);label->setFlags(Qt::ItemIsEnabled|Qt::ItemIsSelectable);grid->setItem(row,0,label);auto* choice=new QComboBox(grid);choice->addItems(totalModes);choice->setCurrentText(mode);grid->setCellWidget(row,1,choice);}
    auto* status=new QLabel(&dialog);status->setTextFormat(Qt::PlainText);layout->addWidget(status);auto* buttons=new QDialogButtonBox(QDialogButtonBox::Ok|QDialogButtonBox::Cancel,&dialog);buttons->button(QDialogButtonBox::Ok)->setObjectName("native-query-totals-apply");layout->addWidget(buttons);std::optional<TotalsDesign> result;QObject connections;
    QObject::connect(buttons,&QDialogButtonBox::rejected,&connections,[&]{dialog.reject();});QObject::connect(buttons,&QDialogButtonBox::accepted,&connections,[&]{try{checkProject();TotalsDesign edited{enabled->isChecked(),{}};for(int row=0;row<grid->rowCount();++row)edited.modes.append(qobject_cast<QComboBox*>(grid->cellWidget(row,1))->currentText());result=edited;dialog.accept();}catch(const std::exception& error){status->setText(QString::fromUtf8(error.what()));}});
    dialog.resize(600,420);if(dialog.exec()!=QDialog::Accepted)return {};return result;
}
class BuilderDelegate final:public QStyledItemDelegate {
public:using QStyledItemDelegate::QStyledItemDelegate;
    QWidget* createEditor(QWidget* parent,const QStyleOptionViewItem& option,const QModelIndex& index) const override {
        auto* editor=QStyledItemDelegate::createEditor(parent,option,index);
        if(auto* text=qobject_cast<QLineEdit*>(editor)) text->setMaxLength(index.column()==2 ? 64 : 4096);
        return editor;
    }
};
// Allow only deterministic scalar expressions over already projected
// unique aliases or provably grouped, unambiguous physical fields. Never
// reinterpret an ungrouped source or a colliding output alias.
QSet<QString> independentlyGroupedNames(const QMap<QString,QStringList>& schemas,const QSet<QString>& groupKeys,const QSet<QString>& projectedAliases){
    QMap<QString,int> occurrences;QSet<QString> candidates;
    for(auto source=schemas.cbegin();source!=schemas.cend();++source)for(const auto& field:source.value()){
        const auto name=field.toCaseFolded();++occurrences[name];
        if(groupKeys.contains(source.key().toCaseFolded()+QChar(0)+name))candidates.insert(name);
    }
    for(auto it=candidates.begin();it!=candidates.end();){if(occurrences.value(*it)!=1||projectedAliases.contains(*it))it=candidates.erase(it);else ++it;}
    return candidates;
}
bool groupedScalar(const QString& expression,const QSet<QString>& previousAliases,const QSet<QString>& groupedNames){
    // The full scalar validator is applied separately; this token pass
    // enforces reference provenance, not another expression evaluator.
    static const QRegularExpression lex(R"alias(\G(?:\s+|(\[(?:[^\]]|\]\])+\])|'(?:[^']|'')*'|"(?:[^"]|"")*"|[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?|IIf(?=\s*\()|[(),+*/^&<>=-]|\\))alias",QRegularExpression::CaseInsensitiveOption);
    qsizetype at=0;
    while(at<expression.size()){
        const auto token=lex.match(expression,at);if(!token.hasMatch()||token.capturedStart()!=at||token.capturedEnd()<=at)return false;
        at=token.capturedEnd();
        if(!token.captured(1).isEmpty()){
            const auto name=token.captured(1).mid(1,token.captured(1).size()-2).replace("]]","]").toCaseFolded();
            if(!previousAliases.contains(name)&&!groupedNames.contains(name))return false;
        }
    }
    return !expression.trimmed().isEmpty();
}
struct JoinedUpdateContext {QString target,source,targetKey,sourceKey;};
std::optional<JoinedUpdateContext> joinedUpdateContext(QSqlDatabase db,const QJsonObject& design){
    if(design.value("totals").toBool()||design.value("distinct").toBool()||design.value("distinctRow").toBool()||design.value("top").toInt()!=0||design.value("topPercent").toBool()||!design.value("parameters").toArray().isEmpty())return {};
    const auto joins=design.value("joins").toArray();if(joins.size()!=1)return {};
    const auto join=joins.first().toObject();if(join.value("kind").toString()!="INNER"||!join.value("alias").toString().isEmpty())return {};
    const auto conditions=join.value("conditions").toArray();if(conditions.size()!=1)return {};
    const auto condition=conditions.first().toObject();const auto target=design.value("table").toString(),source=join.value("table").toString();
    if(target.isEmpty()||source.isEmpty()||target.compare(source,Qt::CaseInsensitive)==0||condition.value("left_table").toString()!=target||condition.value("operator").toString()!="=")return {};
    for(const auto& row:design.value("fields").toArray()){
        const auto item=row.toObject();if(item.value("sort").toInt()!=0||!item.value("criteria").toString().trimmed().isEmpty())return {};
        for(const auto& alt:item.value("or_criteria").toArray())if(!alt.toString().trimmed().isEmpty())return {};
    }
    const auto physical=[&](const QString& name){
        QSqlQuery q(db);q.prepare("SELECT sql FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE AND NOT EXISTS(SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE)");
        q.addBindValue(name);q.addBindValue(name);return q.exec()&&q.next()&&!q.value(0).toString().trimmed().startsWith("CREATE VIRTUAL",Qt::CaseInsensitive);
    };
    if(!physical(target)||!physical(source))return {};
    const auto targetKey=condition.value("left_field").toString(),sourceKey=condition.value("right_field").toString();
    return JoinedUpdateContext{target,source,targetKey,sourceKey};
}
QString joinedUpdateDirectType(QSqlDatabase db,const QString& table,const QString& field){
    const auto physical=db.record(table);int matches=0;for(int i=0;i<physical.count();++i)if(physical.fieldName(i).compare(field,Qt::CaseInsensitive)==0)++matches;
    if(matches!=1)throw VbaRuntimeError(3251,"Direktes physisches Aktualisierungsfeld fehlt.");
    QVector<QString> types;const auto columns=accessQueryColumns(db,compileAccessQuery("SELECT "+quoted(table)+'.'+quoted(field)+" FROM "+quoted(table)),&types);
    if(columns.size()!=1||types.size()!=1)throw VbaRuntimeError(3251,"Direktes Aktualisierungsfeld nicht nachweisbar.");
    return types[0];
}
QString joinedUpdateSql(QSqlDatabase db,const JoinedUpdateContext& context,const QJsonObject& action){
    const auto assignment=action.value("updates").toObject();if(assignment.size()!=1)throw VbaRuntimeError(3251,"Verknüpfte Aktualisierung benötigt genau ein direktes Zielfeld.");
    const auto targetField=assignment.constBegin().key(),expression=assignment.constBegin().value().toString().trimmed();
    // Exactly one qualified physical source field, no arbitrary expression
    // or operator. The existing DAO joined-update path remains responsible
    // for the actual atomic write and conflicting source values.
    static const QRegularExpression direct(R"field(^\s*(\[(?:[^\]]|\]\])+\]|[\p{L}_][\p{L}\p{M}\p{N}_]*)\s*\.\s*(\[(?:[^\]]|\]\])+\]|[\p{L}_][\p{L}\p{M}\p{N}_]*)\s*$)field");
    const auto match=direct.match(expression);if(!match.hasMatch())throw VbaRuntimeError(3251,"Verknüpfte Aktualisierung benötigt ein direktes Quellenfeld.");
    const auto unquote=[](QString text){return text.startsWith('[')?text.mid(1,text.size()-2).replace("]]","]"):text;};
    if(unquote(match.captured(1)).compare(context.source,Qt::CaseInsensitive)!=0)throw VbaRuntimeError(3251,"Aktualisierungsfeld muss aus der verknüpften Tabelle stammen.");
    const auto sourceField=unquote(match.captured(2));
    const auto targetKeyType=joinedUpdateDirectType(db,context.target,context.targetKey),sourceKeyType=joinedUpdateDirectType(db,context.source,context.sourceKey);
    static const QSet<QString> keys{"INTEGER","INT","INTEGER1","INTEGER2","INTEGER4","DATETIME"};
    if(!keys.contains(targetKeyType)||targetKeyType!=sourceKeyType)throw VbaRuntimeError(3251,"Verknüpfte Aktualisierung benötigt gleichartige Ganzzahl- oder Datumsvergleiche.");
    const auto targetType=joinedUpdateDirectType(db,context.target,targetField),sourceType=joinedUpdateDirectType(db,context.source,sourceField);
    if(!keys.contains(targetType)||targetType!=sourceType)throw VbaRuntimeError(3251,"Beide direkten Aktualisierungsfelder benötigen denselben unterstützten Datentyp.");
    const auto result="UPDATE "+quoted(context.target)+" INNER JOIN "+quoted(context.source)+" ON "+quoted(context.target)+'.'+quoted(context.targetKey)+" = "+quoted(context.source)+'.'+quoted(context.sourceKey)+" SET "+quoted(context.target)+'.'+quoted(targetField)+" = "+quoted(context.source)+'.'+quoted(sourceField);
    const auto plan=compileAccessQuery(result);
    if(plan.daoQueryType!=48||plan.updateTarget!=context.target||plan.updateSource.isEmpty()||plan.updateIdentity.isEmpty()||!plan.parameters.isEmpty())throw VbaRuntimeError(3251,"Verknüpfte Aktualisierung konnte nicht exakt vorbereitet werden.");
    // The compiled action uses a symbolic row identity until execution.
    // Prove the actual target table has a usable physical row identity,
    // prepare only the corresponding SELECT, and never step an action.
    const auto record=db.record(context.target);QString identity;
    for(const auto* candidate:{"rowid","_rowid_","oid"}){
        bool shadowed=false;for(int i=0;i<record.count();++i)shadowed|=record.fieldName(i).compare(candidate,Qt::CaseInsensitive)==0;
        if(!shadowed){QSqlQuery probe(db);if(probe.prepare("SELECT "+quoted(context.target)+'.'+quoted(candidate)+" FROM "+quoted(context.target)+" LIMIT 0")){identity=candidate;break;}}
    }
    if(identity.isEmpty())throw VbaRuntimeError(3251,"Zeilenidentität der Zieltabelle fehlt.");
    auto selection=plan.updateSource;const auto marker='"'+plan.updateIdentity+'"';if(!selection.contains(marker))throw VbaRuntimeError(3251,"Zeilenidentität der Aktualisierung fehlt.");
    selection.replace(marker,'"'+identity+'"');QSqlQuery readOnly(db);if(!readOnly.prepare(selection))throw VbaRuntimeError(3251,"Leseprüfung der verknüpften Aktualisierung fehlgeschlagen.");
    return result;
}
QString designSql(QSqlDatabase db,const QJsonObject& design) {
    const auto top=design.value("top").toInt();if(design.contains("top") && (!design.value("top").isDouble() || design.value("top").toDouble()!=top || top<0))throw VbaRuntimeError(5,"TOP benötigt eine nichtnegative ganze Zahl;0 bedeutet alle Datensätze.");
    if(design.contains("topPercent")&&!design.value("topPercent").isBool())throw VbaRuntimeError(5,"Ungültige TOP-Prozentangabe.");const bool topPercent=design.value("topPercent").toBool();if(topPercent&&(top<1||top>100))throw VbaRuntimeError(5,"TOP Prozent benötigt eine ganze Zahl von 1 bis 100.");
    if(top>0 && design.value("action").toObject().value("type").toString("select")!="select")throw VbaRuntimeError(3251,"TOP ist in diesem visuellen Entwurf nur für Auswahlabfragen verfügbar.");
    const auto table=design.value("table").toString();
    if(!db.tables(static_cast<QSql::TableType>(QSql::Tables|QSql::Views)).contains(table)) throw VbaRuntimeError(3078,"Tabelle oder gespeicherte Abfrage ist nicht verfügbar.");
    const auto sources=nativeQuerySources(db,table,design.value("joins").toArray());
    const auto rows=design.value("fields").toArray();if(rows.isEmpty() || rows.size()>255) throw VbaRuntimeError(3251,"Abfrageentwurf benötigt1..255 Felder.");
    const auto count=design.value("groups").toInt(1);if(count<1 || count>8)throw VbaRuntimeError(3251,"Abfrageentwurf unterstützt1..8 Kriteriengruppen.");
    const bool activeWildcard=std::any_of(rows.cbegin(),rows.cend(),[](const auto& value){const auto row=value.toObject();return row.contains("wildcard")&&row.value("visible").toBool();});
    QStringList projection,sort,grouping;QVector<QStringList> predicates(count),having(count);const bool totals=design.value("totals").toBool();QSet<QString> used,labels,previousAliases,physicalNames;for(const auto& names:sources.fields)for(const auto& name:names)physicalNames.insert(name.toCaseFolded());bool wildcardSeen=false,wildcardOutput=false;
    // Access exposes same-named fields from two different joined sources
    // using qualified field names. Keep the actual physical projection,
    // never synthesize aliases for these columns. Only accept this case if
    // the prepared native Access metadata proves every qualified name.
    QMap<QString,QList<QPair<int,QString>>> implicitLabels;
    QSet<QString> groupedPhysical,projectedAliases;
    for(const auto& value:rows){
        const auto row=value.toObject();const auto source=row.value("table").toString(table),name=row.value("name").toString();
        if(totals&&!row.contains("expression")&&!row.contains("wildcard")&&row.value("total").toString("Group By")=="Group By"&&sources.fields.value(source).contains(name))groupedPhysical.insert(source.toCaseFolded()+QChar(0)+name.toCaseFolded());
        const auto alias=row.value("alias").toString().trimmed().toCaseFolded();if(row.value("visible").toBool()&&!alias.isEmpty())projectedAliases.insert(alias);
    }
    const auto groupedNames=independentlyGroupedNames(sources.fields,groupedPhysical,projectedAliases);
    const bool distinct=design.value("distinct").toBool();
    if(design.contains("distinctRow")&&!design.value("distinctRow").isBool())throw VbaRuntimeError(5,"Ungültige DISTINCTROW-Eigenschaft.");const bool distinctRow=design.value("distinctRow").toBool();if(distinctRow&&(distinct||((top>0||totals)&&!design.value("joins").toArray().isEmpty())||design.value("action").toObject().value("type").toString("select")!="select"))throw VbaRuntimeError(3251,"DISTINCTROW mit TOP oder Gruppierung ist hier nur bei einer Auswahlquelle verfügbar.");
    static const QRegularExpression operatorPrefix("^(?:[=<>]|(?:Not\\s+)?Like\\b|Is\\s+(?:Not\\s+)?Null\\b|Between\\b|(?:Not\\s+)?In\\s*\\()",QRegularExpression::CaseInsensitiveOption);
    static const QRegularExpression literalPrefix("^(?:['\"#]|[+-]?(?:[0-9]|\\.[0-9])|True$|False$)",QRegularExpression::CaseInsensitiveOption);
    for(const auto& value:rows) {
        if(!value.isObject()) throw VbaRuntimeError(5,"Ungültiger Feldentwurf.");const auto row=value.toObject();
        const auto field=row.value("name").toString();const bool calculated=row.contains("expression");
        if(row.contains("wildcard")){
            const auto mode=row.value("wildcard").toString();
            if(wildcardSeen||calculated||field!="*"||row.value("table").toString(table)!=table||(mode!="all"&&mode!="source")||
               !design.value("joins").toArray().isEmpty()||totals||!row.value("alias").toString().isEmpty()||row.value("sort").toInt()!=0||
               !row.value("criteria").toString().isEmpty()||row.value("total").toString("Group By")!="Group By")throw VbaRuntimeError(3251,"Sternfeld benötigt eine einzelne Auswahlquelle ohne eigene Kriterien.");
            for(const auto& criterion:row.value("or_criteria").toArray())if(!criterion.toString().isEmpty())throw VbaRuntimeError(3251,"Sternfeld unterstützt keine eigenen Kriterien.");
            wildcardSeen=true;
            if(row.value("visible").toBool()){wildcardOutput=true;projection.append(mode=="all"?QString("*"):quoted(table)+".*");}
            continue;
        }
        QString reference;
        if(calculated) {const auto expression=row.value("expression").toString().trimmed();if(expression.size()>4096)throw VbaRuntimeError(5,"Berechneter Ausdruck ist zu lang.");reference='('+accessVisualQueryScalarExpression(expression)+')';}
        else {const auto source=row.value("table").toString(table);const auto key=source.toCaseFolded()+QChar(0)+field.toCaseFolded();if(!sources.fields.value(source).contains(field)||(used.contains(key)&&design.value("action").toObject().value("type").toString("select")!="select"))throw VbaRuntimeError(5,"Ein Feld fehlt oder wurde mehrfach in eine Aktionsabfrage aufgenommen.");used.insert(key);reference=quoted(source)+'.'+quoted(field);}
        const bool visible=row.value("visible").toBool();const auto alias=row.value("alias").toString().trimmed();
        if(calculated && visible && alias.isEmpty())throw VbaRuntimeError(5,"Sichtbares berechnetes Feld benötigt einen Alias.");
        const auto total=row.value("total").toString("Group By");if(!totalModes.contains(total))throw VbaRuntimeError(5,"Ungültige Aggregatfunktion.");
        const bool where=totals && total=="Where";
        const bool expressionTotal=total=="Expression";
        if(where && (visible || row.value("sort").toInt()!=0))throw VbaRuntimeError(5,"Where-Felder müssen ausgeblendet und unsortiert sein.");
        if(expressionTotal){
            if(!totals||!calculated||!visible||row.value("sort").toInt()!=0||!row.value("criteria").toString().isEmpty()||
               !groupedScalar(row.value("expression").toString(),previousAliases,groupedNames))throw VbaRuntimeError(3251,"Expression benötigt hier Literale, eindeutige gruppierte Felder oder zuvor ausgegebene Aliasnamen.");
            for(const auto& criterion:row.value("or_criteria").toArray())if(!criterion.toString().isEmpty())throw VbaRuntimeError(3251,"Expression unterstützt hier keine eigenen Kriterien.");
        }
        if(totals && total=="Group By")grouping.append(reference);
        if(totals && total!="Group By" && !where && !expressionTotal)reference=total+'('+reference+')';
        if(visible) {
            const auto label=alias.isEmpty()?field:alias,key=label.toCaseFolded();
            const auto qualified=row.value("table").toString(table)+'.'+field;
            if(labels.contains(key)){
                const auto previous=implicitLabels.value(key);
                if(calculated||!alias.isEmpty()||!implicitLabels.contains(key)||design.value("action").toObject().value("type").toString("select")!="select"||
                   std::any_of(previous.cbegin(),previous.cend(),[&](const auto& item){return item.second.compare(qualified,Qt::CaseInsensitive)==0;}))
                    throw VbaRuntimeError(5,"Ausgabefelder benötigen eindeutige Namen.");
            }else labels.insert(key);
            if(!calculated&&alias.isEmpty())implicitLabels[key].append({static_cast<int>(projection.size()),qualified});
            projection.append(reference+(alias.isEmpty() ? QString{} : " AS "+quoted(alias)));
            if(!alias.isEmpty()&&!physicalNames.contains(alias.toCaseFolded()))previousAliases.insert(alias.toCaseFolded());
        }
        const auto direction=row.value("sort").toInt();if(direction<0 || direction>2) throw VbaRuntimeError(5,"Ungültige Sortierung.");
        if(direction) {if(distinct && !visible && !activeWildcard) throw VbaRuntimeError(3251,"Bei eindeutigen Zeilen muss ein Sortierfeld auch ausgegeben werden.");sort.append(reference+(direction==1 ? " ASC" : " DESC"));}
        QStringList criteria{row.value("criteria").toString()};
        const auto alternatives=row.value("or_criteria").toArray();if(alternatives.size()>count-1)throw VbaRuntimeError(5,"Zu viele alternative Feldkriterien.");
        for(const auto& alternative:alternatives) {if(!alternative.isString())throw VbaRuntimeError(5,"Ungültiges ODER-Kriterium.");criteria.append(alternative.toString());}
        for(int group=0;group<criteria.size();++group) {
            auto criterion=criteria[group].trimmed();if(criterion.size()>4096)throw VbaRuntimeError(5,"Kriterium ist zu lang.");
            if(!criterion.isEmpty()) {
                if(!operatorPrefix.match(criterion).hasMatch()){if(!literalPrefix.match(criterion).hasMatch())throw VbaRuntimeError(5,"Kriterium benötigt einen Vergleich oder ein Literal.");criterion="= "+criterion;}
                const auto predicate=reference+' '+criterion;(void)accessWhereClause(predicate);(totals && !where ? having : predicates)[group].append('('+predicate+')');
            }
        }
    }
    if(projection.isEmpty()) throw VbaRuntimeError(5,"Mindestens ein Feld zur Ausgabe auswählen.");
    if(wildcardOutput&&(projection.size()!=1||design.value("action").toObject().value("type").toString("select")!="select"))throw VbaRuntimeError(3251,"Sternfeld ist hier die einzige sichtbare Ausgabe einer Auswahlabfrage.");
    const auto header=parameterHeader(design.value("parameters").toArray());const auto prefix=QString(distinct ? "SELECT DISTINCT " : distinctRow ? "SELECT DISTINCTROW " : "SELECT ")+(top>0 ? "TOP "+QString::number(top)+(topPercent?" PERCENT ":" ") : QString{})+projection.join(", ");auto sql=prefix+" FROM "+sources.sql;
    const auto combine=[](const QVector<QStringList>& alternatives){QStringList groups;for(const auto& group:alternatives)if(!group.isEmpty())groups.append('('+group.join(" AND ")+')');return groups.join(" OR ");};
    const auto predicate=combine(predicates);if(!predicate.isEmpty()){(void)accessWhereClause(predicate);sql+=" WHERE "+predicate;}
    if(!grouping.isEmpty())sql+=" GROUP BY "+grouping.join(", ");
    const auto aggregatePredicate=combine(having);if(!aggregatePredicate.isEmpty()){(void)accessWhereClause(aggregatePredicate);sql+=" HAVING "+aggregatePredicate;}
    if(!sort.isEmpty()) sql+=" ORDER BY "+sort.join(", ");
    const auto selection=compileAccessQuery(header+sql);if(selection.daoQueryType!=0 || !selection.makeTable.isEmpty())throw VbaRuntimeError(3251,"Entwurfsquelle muss eine Auswahlabfrage sein.");const auto projectedColumns=accessQueryColumns(db,selection);
    bool qualifiedCollision=false;
    for(const auto& entries:implicitLabels)if(entries.size()>1){
        qualifiedCollision=true;
        for(const auto& entry:entries)if(projectedColumns.value(entry.first)!=entry.second)throw VbaRuntimeError(5,"Doppelte Ausgabefeldnamen benötigen nachgewiesene qualifizierte Namen.");
    }
    if(qualifiedCollision){QSet<QString> actualNames;for(const auto& name:projectedColumns){const auto key=name.toCaseFolded();if(actualNames.contains(key))throw VbaRuntimeError(5,"Ausgabefelder benötigen eindeutige Namen.");actualNames.insert(key);}}

    if(design.contains("action") && !design.value("action").isObject())throw VbaRuntimeError(5,"Ungültige Aktionsmetadaten.");const auto action=design.value("action").toObject();const auto type=action.value("type").toString("select");QString into;
    if(type=="make_table")into=prefix+" INTO "+quoted(action.value("target").toString().trimmed())+sql.mid(prefix.size());
    if(type=="update"&&!design.value("joins").toArray().isEmpty()){
        const auto context=joinedUpdateContext(db,design);if(!context)throw VbaRuntimeError(3251,"Verknüpfte Aktualisierung benötigt eine einfache innere Ganzzahl- oder Datumsverknüpfung ohne Kriterien.");
        return joinedUpdateSql(db,*context,action);
    }
    const auto physicalSource=design.value("joins").toArray().isEmpty() && !totals && !distinct && !distinctRow && top==0 && sort.isEmpty() && db.tables(QSql::Tables).contains(table) ? table : QString{};const auto result=nativeQueryActionSql(db,action,header,sql,into,physicalSource,predicate);if(type!="select"){const auto plan=compileAccessQuery(result);if((type=="make_table" && plan.daoQueryType!=80) || (type=="append" && plan.daoQueryType!=64) || (type=="update" && plan.daoQueryType!=48) || (type=="delete" && plan.daoQueryType!=32))throw VbaRuntimeError(3251,"Aktionsabfrage konnte nicht als gewünschter Typ übersetzt werden.");QSqlQuery metadata(db);if(!metadata.prepare(plan.sql))throw VbaRuntimeError(3251,("Aktionsabfrage konnte nicht vorbereitet werden: "+metadata.lastError().databaseText()).toUtf8().toStdString());}
    return result;
}
// Closed reverse path for a left-deep selection grid. Citations:
// Access 2003 Help "View or edit the SQL statement of a query"; switching
// views need not preserve the historic arrangement, but must keep SQL meaning.
struct ReverseReject {};
struct ReverseToken { enum Kind{Word,Identifier,Literal,Number,Symbol} kind;QString text,raw;qsizetype start{},end{}; };
struct ReverseRef { QString table,field,nestedLeaf; };
struct ReverseExpression {ReverseRef ref;QString total{"Group By"},calculated;};
struct ReverseProjection { ReverseRef ref;QString alias,total{"Group By"},calculated,wildcard; };
struct ReverseCriterion { ReverseRef ref;QString tail,total{"Group By"},calculated; };
using ReverseGroups=QList<QList<ReverseCriterion>>;
struct ReverseOrder { ReverseRef ref;int direction{1};QString total{"Group By"},calculated; };
struct ReverseJoinCondition {ReverseRef left,right;QString op;};
struct ReverseJoin {QString table,alias,kind;QList<ReverseJoinCondition> conditions;};
struct ReverseResolved {QString table,field;QString key()const{return table.toCaseFolded()+QChar(0)+field.toCaseFolded();}};
class SimpleQueryReverse {
public:
    explicit SimpleQueryReverse(const QString& sql):sql_(sql){
        if(sql.isEmpty()||sql.size()>16384||sql.contains(QChar(0)))throw ReverseReject{};
        static const QRegularExpression lex(R"lex(\G(?:\s+|(\[(?:[^\]]|\]\])+\])|('(?:[^']|'')*'|"(?:[^"]|"")*"|#[^#\r\n]+#)|([\p{L}_][\p{L}\p{M}\p{N}_]*\$?)|([+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?)|(<>|<=|>=|[=<>.,;()+*/^&%!-]|\\)))lex");
        qsizetype at=0;
        while(at<sql.size()){
            const auto part=lex.match(sql,at);if(!part.hasMatch()||part.capturedStart()!=at||part.capturedEnd()<=at)throw ReverseReject{};
            at=part.capturedEnd();if(part.captured(0).trimmed().isEmpty())continue;
            if(tokens_.size()>=2048)throw ReverseReject{};
            if(!part.captured(1).isEmpty()){
                const auto raw=part.captured(1);const auto name=raw.mid(1,raw.size()-2).replace("]]","]");tokens_.append({ReverseToken::Identifier,name,raw});
            }else if(!part.captured(2).isEmpty())tokens_.append({ReverseToken::Literal,part.captured(2),part.captured(2)});
            else if(!part.captured(3).isEmpty())tokens_.append({ReverseToken::Word,part.captured(3),part.captured(3)});
            else if(!part.captured(4).isEmpty())tokens_.append({ReverseToken::Number,part.captured(4),part.captured(4)});
            else tokens_.append({ReverseToken::Symbol,part.captured(5),part.captured(5)});
            tokens_.last().start=part.capturedStart();tokens_.last().end=part.capturedEnd();
        }
    }
    void parse(){
        requireWord("SELECT");distinct=word("DISTINCT");if(!distinct)distinctRow=word("DISTINCTROW");
        if(word("TOP")){
            const auto t=take();static const QRegularExpression integer("^[0-9]+$");bool ok=false;
            top=t.raw.toInt(&ok);if(t.kind!=ReverseToken::Number||!integer.match(t.raw).hasMatch()||!ok||top<1)throw ReverseReject{};
            topPercent=word("PERCENT");if(topPercent&&top>100)throw ReverseReject{};
        }
        do{
            projection.append(projectionItem());if(projection.size()>255)throw ReverseReject{};
        }while(symbol(","));
        requireWord("FROM");sourceExpression(0);
        if(word("WHERE"))criteria=disjunction(0,false);
        if(word("GROUP")){requireWord("BY");do{grouping.append(groupingItem());if(grouping.size()>255)throw ReverseReject{};}while(symbol(","));}
        if(word("HAVING"))having=disjunction(0,true);
        if(word("ORDER")){
            requireWord("BY");
            do{
                const auto expr=orderExpression();ReverseOrder item{expr.ref,1,expr.total,expr.calculated};
                if(word("DESC"))item.direction=2;else (void)word("ASC");
                order.append(item);if(order.size()>255)throw ReverseReject{};
            }while(symbol(","));
        }
        (void)symbol(";");if(pos_!=tokens_.size())throw ReverseReject{};
    }
    void parseJoinedUpdate(){
        requireWord("UPDATE");if(pos_>=tokens_.size())throw ReverseReject{};const auto begin=tokens_[pos_].start;
        sourceExpression(0);if(pos_>=tokens_.size())throw ReverseReject{};const auto end=tokens_[pos_].start;
        updateFrom=sql_.mid(begin,end-begin).trimmed();requireWord("SET");updateField=reference(false);requireSymbol("=");updateValue=reference(false);
        (void)symbol(";");if(pos_!=tokens_.size()||joins.size()!=1||joins.first().kind!="INNER"||!joins.first().alias.isEmpty()||updateField.table.compare(table,Qt::CaseInsensitive)!=0||updateValue.table.compare(joins.first().table,Qt::CaseInsensitive)!=0||!updateField.nestedLeaf.isEmpty()||!updateValue.nestedLeaf.isEmpty())throw ReverseReject{};
    }
    QString updateFrom;ReverseRef updateField,updateValue;
    QString table;QList<ReverseJoin> joins;QList<ReverseProjection> projection;ReverseGroups criteria,having;QList<ReverseExpression> grouping;QList<ReverseOrder> order;
    bool distinct{},distinctRow{},topPercent{},reordered{},outerReversed{};int top{};
    static bool fullyWrapped(const QList<ReverseToken>& tokens,qsizetype first,qsizetype last){
        if(first>=last||tokens[first].kind!=ReverseToken::Symbol||tokens[last].kind!=ReverseToken::Symbol||tokens[first].raw!="("||tokens[last].raw!=")")return false;
        int depth=0;
        for(auto i=first;i<=last;++i){
            if(tokens[i].kind==ReverseToken::Symbol&&tokens[i].raw=="(")++depth;
            else if(tokens[i].kind==ReverseToken::Symbol&&tokens[i].raw==")")--depth;
            if(depth<=0&&i<last)return false;
        }
        return depth==0;
    }
    static QString scalarKey(const QString& scalar){
        // Keep token identity and literal spelling. Only remove complete
        // redundant wrappers around the whole scalar expression.
        SimpleQueryReverse parsed(scalar);QString key=QChar(0);
        qsizetype first=0,last=parsed.tokens_.size()-1;
        if(last<first)throw ReverseReject{};
        while(fullyWrapped(parsed.tokens_,first,last)){++first;--last;}
        for(auto i=first;i<=last;++i){
            const auto& token=parsed.tokens_[i];
            const auto part=(token.kind==ReverseToken::Word||token.kind==ReverseToken::Identifier)?token.text.toCaseFolded():token.raw;
            key+=QString::number(int(token.kind))+":"+QString::number(part.size())+":"+part;
        }
        return key;
    }
private:
    bool word(const QString& name){if(pos_>=tokens_.size()||tokens_[pos_].kind!=ReverseToken::Word||tokens_[pos_].text.compare(name,Qt::CaseInsensitive)!=0)return false;++pos_;return true;}
    bool symbol(const QString& value){if(pos_>=tokens_.size()||tokens_[pos_].kind!=ReverseToken::Symbol||tokens_[pos_].text!=value)return false;++pos_;return true;}
    void requireWord(const QString& name){if(!word(name))throw ReverseReject{};}
    void requireSymbol(const QString& value){if(!symbol(value))throw ReverseReject{};}
    ReverseToken take(){if(pos_>=tokens_.size())throw ReverseReject{};return tokens_[pos_++];}
    QString identifier(){
        const auto token=take();
        static const QSet<QString> reserved{"select","from","as","where","and","or","not","like","is","null","true","false","order","by","asc","desc","top","percent","distinct","distinctrow","group","having","union","into","join","inner","left","right","outer","on","between","in","parameters","update","delete","insert"};
        if(token.kind!=ReverseToken::Identifier&&(token.kind!=ReverseToken::Word||reserved.contains(token.text.toCaseFolded())))throw ReverseReject{};
        if(token.text.isEmpty()||token.text.size()>64||!token.text.isValidUtf16())throw ReverseReject{};
        return token.text;
    }
    ReverseRef reference(bool wrapped){
        int depth=0;if(wrapped)while(symbol("("))if(++depth>8)throw ReverseReject{};
        ReverseRef result{{},identifier()};if(symbol(".")){result.table=result.field;result.field=identifier();
            if(symbol(".")){result.nestedLeaf=identifier();result.field+='.'+result.nestedLeaf;if(result.field.size()>64)throw ReverseReject{};}
        }
        while(depth--)requireSymbol(")");return result;
    }
    ReverseExpression expression(bool allowAggregate){
        const auto before=pos_;
        if(allowAggregate){
            int wrappers=0;while(symbol("("))if(++wrappers>8)throw ReverseReject{};
            if(pos_<tokens_.size()&&tokens_[pos_].kind==ReverseToken::Word){
                const auto token=tokens_[pos_].text;QString total;
                for(const auto& mode:totalModes)if(mode!="Group By"&&mode!="Where"&&mode!="Expression"&&token.compare(mode,Qt::CaseInsensitive)==0){total=mode;break;}
                if(!total.isEmpty()){
                    ++pos_;
                    if(symbol("(")){
                        auto ref=reference(true);requireSymbol(")");
                        // Access-generated HAVING criteria often wrap the
                        // aggregate expression itself before the comparator.
                        while(wrappers--)requireSymbol(")");
                        return {ref,total,{}};
                    }
                }
            }
            pos_=before;
        }
        return {reference(true),"Group By",{}};
    }
    bool atWord(const QString& name)const{return pos_<tokens_.size()&&tokens_[pos_].kind==ReverseToken::Word&&tokens_[pos_].text.compare(name,Qt::CaseInsensitive)==0;}
    bool atSymbol(const QString& value)const{return pos_<tokens_.size()&&tokens_[pos_].kind==ReverseToken::Symbol&&tokens_[pos_].text==value;}
    ReverseProjection projectionItem(){
        const auto before=pos_;
        if(symbol("*"))return {{},{},"Group By",{},"all"};
        try{const auto qualifier=identifier();if(symbol(".")&&symbol("*"))return {{qualifier,{}},{},"Group By",{},"source"};}
        catch(const ReverseReject&){}
        pos_=before;
        // Preserve the existing field and aggregate path, including the
        // physical field identity. Only explicitly aliased scalar expressions
        // use the separate calculated row path.
        try{
            const auto expr=expression(true);ReverseProjection item{expr.ref,{},expr.total,{}};
            if(word("AS"))item.alias=identifier();
            if(!atSymbol(",")&&!atWord("FROM"))throw ReverseReject{};
            return item;
        }catch(const ReverseReject&){pos_=before;}
        int depth=0;
        while(pos_<tokens_.size()){
            if(atWord("AS")&&depth==0)break;
            if(depth==0&&(atSymbol(",")||atSymbol(";")||atWord("FROM")))throw ReverseReject{};
            if(atSymbol("(")){if(++depth>16)throw ReverseReject{};}
            else if(atSymbol(")")){if(--depth<0)throw ReverseReject{};}
            ++pos_;
        }
        if(depth||pos_==before||!atWord("AS"))throw ReverseReject{};
        const auto calculated=scalarSpan(before,true);
        requireWord("AS");const auto alias=identifier();
        if(!atSymbol(",")&&!atWord("FROM"))throw ReverseReject{};
        return {{},alias,calculated.total,calculated.calculated};
    }
    ReverseExpression scalarSpan(qsizetype before,bool allowAggregate){
        qsizetype first=before,last=pos_-1;while(fullyWrapped(tokens_,first,last)){++first;--last;}
        qsizetype scalarFirst=first,scalarLast=last;QString mode="Group By";
        if(allowAggregate&&tokens_[first].kind==ReverseToken::Word&&first+2<=last&&tokens_[first+1].raw=="("&&tokens_[last].raw==")"){
            for(const auto& candidate:totalModes){
                if(candidate=="Group By"||candidate=="Where"||candidate=="Expression"||tokens_[first].text.compare(candidate,Qt::CaseInsensitive)!=0)continue;
                int level=0;bool enclosed=true;
                for(qsizetype i=first+1;i<=last;++i){
                    if(tokens_[i].kind==ReverseToken::Symbol&&tokens_[i].raw=="(")++level;
                    else if(tokens_[i].kind==ReverseToken::Symbol&&tokens_[i].raw==")")--level;
                    if(level==0&&i<last){enclosed=false;break;}
                }
                if(enclosed&&level==0){mode=candidate;scalarFirst=first+2;scalarLast=last-1;}
                break;
            }
        }
        if(scalarFirst>scalarLast||(scalarFirst==scalarLast&&tokens_[scalarFirst].raw=="*"))throw ReverseReject{};
        const auto start=tokens_[scalarFirst].start,end=tokens_[scalarLast].end;
        const auto scalar=sql_.mid(start,end-start).trimmed();
        if(scalar.isEmpty()||scalar.size()>4096)throw ReverseReject{};
        // The same validator as manually authored calculated rows: bounded
        // scalar functions, Date() and direct form control values only.
        // No arbitrary object access, external values or nested aggregates.
        (void)accessVisualQueryScalarExpression(scalar);
        return {{},mode,scalar};
    }
    template<typename End> void scanScalar(const End& end){
        int depth=0;
        while(pos_<tokens_.size()){
            if(depth==0&&end())break;
            if(atSymbol("(")){if(++depth>16)throw ReverseReject{};}
            else if(atSymbol(")")){if(--depth<0)throw ReverseReject{};}
            ++pos_;
        }
        if(depth)throw ReverseReject{};
    }
    ReverseExpression groupingItem(){
        const auto before=pos_;
        const auto end=[&]{return pos_==tokens_.size()||atSymbol(",")||atSymbol(";")||atWord("HAVING")||atWord("ORDER");};
        try{const auto ref=reference(true);if(!end())throw ReverseReject{};return {ref,"Group By",{}};}
        catch(const ReverseReject&){pos_=before;}
        scanScalar(end);if(pos_==before||!end())throw ReverseReject{};return scalarSpan(before,false);
    }
    ReverseExpression orderExpression(){
        const auto before=pos_;
        const auto end=[&]{return pos_==tokens_.size()||atSymbol(",")||atSymbol(";")||atWord("ASC")||atWord("DESC");};
        try{const auto expr=expression(true);if(!end())throw ReverseReject{};return expr;}
        catch(const ReverseReject&){pos_=before;}
        scanScalar(end);if(pos_==before||!end())throw ReverseReject{};return scalarSpan(before,true);
    }
    QString literal(bool allowDirectForm=false){
        int depth=0;while(symbol("("))if(++depth>8)throw ReverseReject{};
        const auto before=pos_;
        if(allowDirectForm&&before<tokens_.size()&&(tokens_[before].kind==ReverseToken::Word||tokens_[before].kind==ReverseToken::Identifier)&&
           QSet<QString>{"forms","formulare"}.contains(tokens_[before].text.toCaseFolded())){
            ++pos_;requireSymbol("!");(void)identifier();requireSymbol("!");(void)identifier();
            if(atSymbol(".")||atSymbol("!")||atSymbol("("))throw ReverseReject{};
            const auto start=tokens_[before].start,end=tokens_[pos_-1].end;while(depth--)requireSymbol(")");
            return sql_.mid(start,end-start);
        }
        const auto token=take();
        if(token.kind!=ReverseToken::Number&&token.kind!=ReverseToken::Literal&&(token.kind!=ReverseToken::Word||(token.text.compare("True",Qt::CaseInsensitive)!=0&&token.text.compare("False",Qt::CaseInsensitive)!=0)))throw ReverseReject{};
        while(depth--)requireSymbol(")");return token.raw;
    }
    ReverseCriterion predicate(bool allowAggregate){
        const bool negate=word("NOT");
        const auto before=pos_;
        const auto startPredicate=[&]{
            if(pos_>=tokens_.size())return false;
            const auto& t=tokens_[pos_];
            return (t.kind==ReverseToken::Symbol&&QSet<QString>{"=","<>","<",">","<=",">="}.contains(t.raw))||
                atWord("IS")||atWord("BETWEEN")||atWord("IN")||atWord("NOT")||atWord("LIKE");
        };
        ReverseExpression expr;
        try{expr=expression(allowAggregate);if(!startPredicate())throw ReverseReject{};}
        catch(const ReverseReject&){
            pos_=before;int depth=0;
            while(pos_<tokens_.size()){
                if(depth==0){
                    if(startPredicate())break;
                    if(atWord("AND")||atWord("OR")||atWord("HAVING")||atWord("ORDER")||atWord("GROUP")||atWord("WHERE")||atSymbol(",")||atSymbol(";"))throw ReverseReject{};
                }
                if(atSymbol("(")){if(++depth>16)throw ReverseReject{};}
                else if(atSymbol(")")){if(--depth<0)throw ReverseReject{};}
                ++pos_;
            }
            if(depth||pos_==before||!startPredicate())throw ReverseReject{};expr=scalarSpan(before,allowAggregate);
        }
        ReverseCriterion criterion{expr.ref,{},expr.total,expr.calculated};
        if(negate){
            // Access-generated NOT (field)=literal is a negated comparison,
            // not a Boolean negation of the field before the comparison.
            const auto op=take();const QMap<QString,QString> complement{{"=","<>"},{"<>","="},{"<",">="},{">","<="},{"<=",">"},{">=","<"}};
            if(op.kind!=ReverseToken::Symbol||!complement.contains(op.text))throw ReverseReject{};
            criterion.tail=complement.value(op.text)+' '+literal(true);return criterion;
        }
        if(word("IS")){const bool negated=word("NOT");requireWord("NULL");criterion.tail=negated?"IS NOT NULL":"IS NULL";return criterion;}
        if(word("BETWEEN")){const auto low=literal();requireWord("AND");criterion.tail="BETWEEN "+low+" AND "+literal();return criterion;}
        const bool negative=word("NOT");
        if(word("IN")){
            requireSymbol("(");QStringList values;
            do{values.append(literal());if(values.size()>255)throw ReverseReject{};}while(symbol(","));
            requireSymbol(")");criterion.tail=(negative?"NOT IN (":"IN (")+values.join(", ")+")";return criterion;
        }
        if(negative){requireWord("LIKE");criterion.tail="NOT LIKE ";}
        else if(word("LIKE"))criterion.tail="LIKE ";
        else{const auto op=take();if(op.kind!=ReverseToken::Symbol||!QSet<QString>{"=","<>","<",">","<=",">="}.contains(op.text))throw ReverseReject{};criterion.tail=op.text+' ';}
        criterion.tail+=literal(true);return criterion;
    }
    ReverseGroups term(int depth,bool allowAggregate){
        if(depth>8)throw ReverseReject{};
        const auto before=pos_;
        if(symbol("(")){
            try{auto list=disjunction(depth+1,allowAggregate);requireSymbol(")");return list;}
            catch(const ReverseReject&){pos_=before;}
        }
        return {{predicate(allowAggregate)}};
    }
    ReverseGroups conjunction(int depth,bool allowAggregate){
        auto result=term(depth,allowAggregate);
        while(word("AND")){
            const auto next=term(depth,allowAggregate);
            // Do not distribute AND across OR groups or invent duplicate
            // grid cells. Only preserve an already representable conjunction.
            if(result.size()!=1||next.size()!=1)throw ReverseReject{};
            result[0].append(next[0]);if(result[0].size()>255)throw ReverseReject{};
        }
        return result;
    }
    ReverseGroups disjunction(int depth,bool allowAggregate){
        auto result=conjunction(depth,allowAggregate);
        while(word("OR")){result.append(conjunction(depth,allowAggregate));if(result.size()>8)throw ReverseReject{};}
        return result;
    }
    ReverseJoinCondition joinPredicate(){
        ReverseJoinCondition condition{reference(true),{},{}};
        const auto op=take();if(op.kind!=ReverseToken::Symbol||!QSet<QString>{"=","<>","<",">","<=",">="}.contains(op.text))throw ReverseReject{};
        condition.op=op.text;condition.right=reference(true);
        if(condition.left.table.isEmpty()||condition.right.table.isEmpty())throw ReverseReject{};
        return condition;
    }
    QList<ReverseJoinCondition> joinTerm(int depth){
        if(depth>8)throw ReverseReject{};const auto before=pos_;
        if(symbol("(")){
            try{auto list=joinConjunction(depth+1);requireSymbol(")");return list;}
            catch(const ReverseReject&){pos_=before;}
        }
        return {joinPredicate()};
    }
    QList<ReverseJoinCondition> joinConjunction(int depth){
        auto result=joinTerm(depth);while(word("AND")){result.append(joinTerm(depth));if(result.size()>16)throw ReverseReject{};}return result;
    }
    void flattenInnerTree(const QString& rightTable,const QList<ReverseJoin>& rightJoins,const QList<ReverseJoinCondition>& outer){
        QList<ReverseJoin> leaves{{table,{},"INNER",{}}};QList<ReverseJoinCondition> edges;
        const auto append=[&](const QList<ReverseJoin>& branch){
            for(const auto& item:branch){if(item.kind!="INNER")throw ReverseReject{};leaves.append({item.table,item.alias,item.kind,{}});edges.append(item.conditions);}
        };
        append(joins);leaves.append({rightTable,{},"INNER",{}});append(rightJoins);edges.append(outer);
        if(leaves.size()>9||edges.isEmpty()||edges.size()>128)throw ReverseReject{};
        const auto identity=[](const ReverseJoin& item){return (item.alias.isEmpty()?item.table:item.alias).toCaseFolded();};
        QSet<QString> identities;
        for(const auto& leaf:leaves){const auto name=identity(leaf);if(identities.contains(name))throw ReverseReject{};identities.insert(name);}
        for(const auto& edge:edges)if(edge.op!="="||!identities.contains(edge.left.table.toCaseFolded())||!identities.contains(edge.right.table.toCaseFolded())||edge.left.table.compare(edge.right.table,Qt::CaseInsensitive)==0)throw ReverseReject{};
        QSet<QString> selected{identity(leaves[0])};QSet<int> consumed;QList<ReverseJoin> flattened;
        while(selected.size()<leaves.size()){
            bool found=false;
            for(int leaf=1;leaf<leaves.size();++leaf){
                const auto name=identity(leaves[leaf]);if(selected.contains(name))continue;
                QList<ReverseJoinCondition> attached;QList<int> positions;
                for(int at=0;at<edges.size();++at){
                    if(consumed.contains(at))continue;
                    const auto left=edges[at].left.table.toCaseFolded(),right=edges[at].right.table.toCaseFolded();
                    if((left==name&&selected.contains(right))||(right==name&&selected.contains(left))){attached.append(edges[at]);positions.append(at);}
                }
                if(attached.isEmpty())continue;
                if(attached.size()>16)throw ReverseReject{};
                auto item=leaves[leaf];item.conditions=attached;flattened.append(item);selected.insert(name);for(const auto at:positions)consumed.insert(at);
                found=true;break;
            }
            if(!found)throw ReverseReject{};
        }
        if(consumed.size()!=edges.size())throw ReverseReject{};
        joins=flattened;reordered=true;
    }
    void sourceExpression(int depth){
        if(depth>8)throw ReverseReject{};
        if(symbol("(")){sourceExpression(depth+1);requireSymbol(")");}
        else {if(!table.isEmpty())throw ReverseReject{};table=identifier();}
        for(;;){
            QString kind;
            if(word("INNER"))kind="INNER";
            else if(word("LEFT")){kind="LEFT";(void)word("OUTER");}
            else if(word("RIGHT")){kind="RIGHT";(void)word("OUTER");}
            else break;
            if(reordered&&kind!="INNER")throw ReverseReject{};
            requireWord("JOIN");
            if(symbol("(")){
                const auto leftTable=table;const auto leftJoins=joins;const bool leftReordered=reordered,leftOuterReversed=outerReversed;
                table.clear();joins.clear();reordered=false;outerReversed=false;
                sourceExpression(depth+1);requireSymbol(")");
                const auto rightTable=table;const auto rightJoins=joins;const bool rightReordered=reordered,rightOuterReversed=outerReversed;
                requireWord("ON");const auto conditions=joinConjunction(0);
                if(kind=="INNER"){
                    // Only a connected pure INNER equijoin graph is
                    // associative. Never flatten a mixed outer subtree.
                    if(leftOuterReversed||rightOuterReversed)throw ReverseReject{};
                    table=leftTable;joins=leftJoins;reordered=leftReordered||rightReordered;outerReversed=false;
                    flattenInnerTree(rightTable,rightJoins,conditions);
                }else if(kind=="RIGHT"){
                    // Exact orientation identity: leaf RIGHT JOIN (tree)
                    // is (tree) LEFT JOIN leaf. This does not reassociate
                    // any outer joins or change the right subtree itself.
                    if(!leftJoins.isEmpty()||leftReordered||leftOuterReversed||rightReordered)throw ReverseReject{};
                    table=rightTable;joins=rightJoins;reordered=false;outerReversed=true;
                    joins.append({leftTable,{},"LEFT",conditions});
                }else throw ReverseReject{};
            }else{
                ReverseJoin join;join.kind=kind;join.table=identifier();if(word("AS"))join.alias=identifier();
                requireWord("ON");join.conditions=joinConjunction(0);joins.append(join);
            }
            if(joins.size()>8)throw ReverseReject{};
        }
    }
    QString sql_;QList<ReverseToken> tokens_;qsizetype pos_{};
};

std::optional<NativeQueryDesign> reverseSelection(QSqlDatabase database,const QString& sql){
    try{
        SimpleQueryReverse parsed(sql);parsed.parse();
        // A right-nested leaf orientation can leave a simple initial
        // physical RIGHT pair. Swap just that pair, not any subsequent
        // outer/inner join, under the same exact integer-equijoin proof
        // applied to the other reversed leaves. The normal two-table
        // design (including its original RIGHT orientation) is unchanged.
        if(parsed.outerReversed&&parsed.joins.size()>1&&parsed.joins.first().kind=="RIGHT"&&parsed.joins.first().alias.isEmpty()){
            std::swap(parsed.table,parsed.joins.first().table);parsed.joins.first().kind="LEFT";
        }
        // TOP with an explicit integer Max/Min order over a pure
        // equijoin grouping preserves the complete boundary tie set:
        // Access 2003 TOP does not choose between equal ordering values.
        // Leave unordered, percentage, outer-reversed, and other ranked
        // aggregate cases outside this proven associative normalization.
        const bool rankedInnerGroups=parsed.reordered&&!parsed.outerReversed&&parsed.top>0&&!parsed.topPercent&&!parsed.distinct&&!parsed.distinctRow&&!parsed.grouping.isEmpty()&&!parsed.order.isEmpty()&&
            std::all_of(parsed.order.cbegin(),parsed.order.cend(),[](const auto& item){return item.calculated.isEmpty()&&(item.total=="Max"||item.total=="Min");})&&
            std::all_of(parsed.projection.cbegin(),parsed.projection.cend(),[](const auto& item){return item.total=="Group By"||(item.calculated.isEmpty()&&(item.total=="Max"||item.total=="Min"));});
        if(parsed.reordered||parsed.outerReversed){
            if((parsed.top&&!rankedInnerGroups)||parsed.distinctRow)return {};
            const auto orderSensitive=[](const QString& mode){return mode=="First"||mode=="Last";};
            for(const auto& row:parsed.projection)if(orderSensitive(row.total)||!row.wildcard.isEmpty())return {};
            for(const auto& row:parsed.order)if(orderSensitive(row.total))return {};
            for(const auto& group:parsed.having)for(const auto& row:group)if(orderSensitive(row.total))return {};
        }
        if(!database.isOpen()||parsed.table.startsWith("_la_",Qt::CaseInsensitive)||parsed.table.startsWith("__la_top_",Qt::CaseInsensitive)||parsed.table.startsWith("sqlite_",Qt::CaseInsensitive))return {};
        const auto match=[](const QStringList& names,const QString& wanted){
            QString found;for(const auto& name:names)if(name.compare(wanted,Qt::CaseInsensitive)==0){if(!found.isEmpty())throw ReverseReject{};found=name;}
            if(found.isEmpty())throw ReverseReject{};return found;
        };
        auto available=database.tables(static_cast<QSql::TableType>(QSql::Tables|QSql::Views));available.removeDuplicates();
        const auto present=[&](const QString& name){return std::any_of(available.cbegin(),available.cend(),[&](const auto& candidate){return candidate.compare(name,Qt::CaseInsensitive)==0;});};
        bool missing=!present(parsed.table);for(const auto& join:parsed.joins)missing|=!present(join.table);
        if(missing){
            // The visual designer already installs supported saved selection
            // QueryDefs as temporary views. No value callbacks are stepped.
            if(installAccessQueryViews(database)<0)return {};
            available=database.tables(static_cast<QSql::TableType>(QSql::Tables|QSql::Views));available.removeDuplicates();
        }
        const auto physical=[&](const QString& name){
            const auto canonical=match(available,name);
            if(canonical.startsWith("_la_",Qt::CaseInsensitive)||canonical.startsWith("__la_top_",Qt::CaseInsensitive)||canonical.startsWith("sqlite_",Qt::CaseInsensitive))throw ReverseReject{};
            return canonical;
        };
        const auto table=physical(parsed.table);QMap<QString,QStringList> schemas;QMap<QString,QSet<QString>> integerFields;
        const auto verifyIntegerSource=[&](const QString& source,const QString& identity){
            if(!parsed.reordered&&!parsed.outerReversed)return;
            QSqlQuery schema(database);schema.prepare("SELECT sql FROM main.sqlite_master WHERE type='table' AND name=? COLLATE NOCASE");schema.addBindValue(source);
            if(!schema.exec()||!schema.next()||schema.value(0).toString().trimmed().startsWith("CREATE VIRTUAL",Qt::CaseInsensitive))throw ReverseReject{};
            schema.finish();if(!schema.exec("PRAGMA main.table_xinfo("+quoted(source)+")"))throw ReverseReject{};
            static const QRegularExpression integerType("^(?:INTEGER[1248]?|INT|SMALLINT|BIGINT)$");
            QSet<QString> fields;while(schema.next())if(integerType.match(schema.value(2).toString().trimmed().toUpper()).hasMatch())fields.insert(schema.value(1).toString());
            integerFields.insert(identity,fields);
        };
        verifyIntegerSource(table,table);schemas.insert(table,nativeQuerySources(database,table,{}).fields.value(table));QJsonArray joins;
        const auto resolve=[&](const ReverseRef& ref)->ReverseResolved{
            if(!ref.table.isEmpty()){
                const auto source=match(schemas.keys(),ref.table);
                if(!ref.nestedLeaf.isEmpty()){
                    // Access can address the qualified output of a saved
                    // query using query.source.field. Only resolve this
                    // against the actual temporary view's qualified
                    // metadata; never interpret an ordinary table as a
                    // navigation path or guess a missing field.
                    if(!parsed.joins.isEmpty()||source!=table||!parsed.grouping.isEmpty()||!parsed.having.isEmpty())throw ReverseReject{};
                    QSqlQuery saved(database);saved.prepare("SELECT 1 FROM temp.sqlite_master WHERE type='view' AND name=? COLLATE NOCASE");saved.addBindValue(source);
                    if(!saved.exec()||!saved.next()||accessQuerySource(database,source).trimmed().isEmpty())throw ReverseReject{};
                }
                return {source,match(schemas.value(source),ref.field)};
            }
            ReverseResolved found;
            for(auto it=schemas.cbegin();it!=schemas.cend();++it)for(const auto& field:it.value())if(field.compare(ref.field,Qt::CaseInsensitive)==0){
                if(!found.table.isEmpty())throw ReverseReject{};found={it.key(),field};
            }
            if(found.table.isEmpty())throw ReverseReject{};return found;
        };
        const auto reverseOperator=[](const QString& op){
            if(op=="<")return QString(">");
            if(op==">")return QString("<");
            if(op=="<=")return QString(">=");
            if(op==">=")return QString("<=");
            return op;
        };
        for(const auto& item:parsed.joins){
            const auto joinedTable=physical(item.table),identity=item.alias.isEmpty()?joinedTable:item.alias;
            for(const auto& existing:schemas.keys())if(existing.compare(identity,Qt::CaseInsensitive)==0)throw ReverseReject{};
            verifyIntegerSource(joinedTable,identity);schemas.insert(identity,nativeQuerySources(database,joinedTable,{}).fields.value(joinedTable));QJsonArray conditions;
            for(const auto& comparison:item.conditions){
                auto left=resolve(comparison.left),right=resolve(comparison.right);auto op=comparison.op;
                if((parsed.reordered||parsed.outerReversed)&&(op!="="||!integerFields.value(left.table).contains(left.field)||!integerFields.value(right.table).contains(right.field)))throw ReverseReject{};
                // Normalize only the field-comparison direction; preserve
                // the actual join order/type and all conjuncts.
                if(left.table==identity){std::swap(left,right);op=reverseOperator(op);}
                if(left.table==identity||right.table!=identity)throw ReverseReject{};
                const QJsonObject condition{{"left_table",left.table},{"left_field",left.field},{"right_field",right.field},{"operator",op}};
                if(conditions.contains(condition))throw ReverseReject{};conditions.append(condition);
            }
            if(conditions.isEmpty())throw ReverseReject{};const auto first=conditions.first().toObject();
            joins.append(QJsonObject{{"table",joinedTable},{"kind",item.kind},{"alias",item.alias},{"left_table",first.value("left_table")},{"left_field",first.value("left_field")},{"right_field",first.value("right_field")},{"conditions",conditions}});
        }
        // Reuse the native source validator rather than invent a second
        // join implementation.
        (void)nativeQuerySources(database,table,joins);
        bool totals=!parsed.grouping.isEmpty()||!parsed.having.isEmpty();
        for(const auto& item:parsed.projection)totals|=item.total!="Group By";
        for(const auto& item:parsed.order)totals|=item.total!="Group By";
        const auto fieldRow=[&](const ReverseResolved& ref,bool visible,const QString& alias={},const QString& total=QString("Group By")){
            return QJsonObject{{"name",ref.field},{"table",ref.table},{"visible",visible},{"alias",alias},{"sort",0},{"criteria",""},{"or_criteria",QJsonArray{}},{"total",total}};
        };
        QList<QJsonObject> output;QMap<QString,QList<int>> indices;QMap<QString,int> calculatedIndices;QSet<QString> aliases;
        const auto fieldModeKey=[](const ReverseResolved& field,const QString& mode){return field.key()+QChar(0)+mode;};
        const auto modeKey=[](const QString& expression,const QString& total){return SimpleQueryReverse::scalarKey(expression)+QChar(0)+total;};
        for(const auto& item:parsed.projection){
            if(!item.wildcard.isEmpty()){
                if(totals||!joins.isEmpty()||parsed.projection.size()!=1||(item.wildcard=="source"&&match(schemas.keys(),item.ref.table)!=table))throw ReverseReject{};
                auto row=fieldRow({table,"*"},true);row.insert("wildcard",item.wildcard);output.append(row);continue;
            }
            if(!item.calculated.isEmpty()){
                if(item.alias.isEmpty())throw ReverseReject{};
                const auto key=modeKey(item.calculated,item.total);if(calculatedIndices.contains(key))throw ReverseReject{};
                calculatedIndices.insert(key,output.size());
                aliases.insert(item.alias.toCaseFolded());
                auto row=fieldRow({table,{}},true,item.alias,item.total);row.insert("expression",item.calculated);output.append(row);continue;
            }
            const auto field=resolve(item.ref);const auto key=fieldModeKey(field,item.total);
            indices[key].append(output.size());
            if(!item.ref.nestedLeaf.isEmpty()&&item.total!="Group By")throw ReverseReject{};
            // The Access three-part form exposes its terminal name if
            // there is no explicit AS. Canonical two-part quoted field
            // access needs that exact output alias to preserve the same
            // prepared projection. The original SQL is retained on no-op.
            const auto alias=item.alias.isEmpty()?item.ref.nestedLeaf:item.alias;
            if(!alias.isEmpty()&&alias.compare(field.field,Qt::CaseInsensitive)!=0)aliases.insert(alias.toCaseFolded());
            output.append(fieldRow(field,true,alias,item.total));
        }
        const auto resolveExpression=[&](const ReverseRef& ref){
            if(ref.table.isEmpty()&&aliases.contains(ref.field.toCaseFolded()))throw ReverseReject{};
            return resolve(ref);
        };
        QSet<QString> groupKeys;QStringList expectedGroupOrder;
        for(const auto& item:parsed.grouping){
            if(!item.calculated.isEmpty()){
                const auto key=SimpleQueryReverse::scalarKey(item.calculated);
                if(groupKeys.contains(key))throw ReverseReject{};
                groupKeys.insert(key);expectedGroupOrder.append(key);
            }else{
                const auto field=resolveExpression(item.ref);groupKeys.insert(field.key());expectedGroupOrder.append(field.key());
            }
        }
        if(totals){
            QSet<QString> previousAliases,physicalNames;
            QSet<QString> projectedAliases;
            for(const auto& names:schemas)for(const auto& name:names)physicalNames.insert(name.toCaseFolded());
            for(const auto& row:output){const auto alias=row.value("alias").toString().toCaseFolded();if(!alias.isEmpty())projectedAliases.insert(alias);}
            const auto groupedNames=independentlyGroupedNames(schemas,groupKeys,projectedAliases);
            for(int i=0;i<output.size();++i){
                auto& row=output[i];const auto scalar=row.value("expression").toString();
                if(!scalar.isEmpty()&&row.value("total").toString()=="Group By"&&!groupKeys.contains(SimpleQueryReverse::scalarKey(scalar))){
                    if(!groupedScalar(scalar,previousAliases,groupedNames))throw ReverseReject{};
                    calculatedIndices.remove(modeKey(scalar,"Group By"));calculatedIndices.insert(modeKey(scalar,"Expression"),i);row.insert("total","Expression");
                }
                const auto alias=row.value("alias").toString().toCaseFolded();
                if(!alias.isEmpty()&&!physicalNames.contains(alias))previousAliases.insert(alias);
            }
        }
        const auto validMode=[&](const ReverseResolved& field,const QString& total){
            if(totals&&total=="Group By"&&!groupKeys.contains(field.key()))throw ReverseReject{};
        };
        const auto rowKey=[](const QJsonObject& row){if(row.contains("expression"))return SimpleQueryReverse::scalarKey(row.value("expression").toString());return ReverseResolved{row.value("table").toString(),row.value("name").toString()}.key();};
        for(const auto& item:parsed.projection)if(item.calculated.isEmpty()&&item.wildcard.isEmpty())validMode(resolve(item.ref),item.total);
        QList<QJsonObject> rows;QSet<QString> sortKeys;
        int nextVisible=0;
        // The single wildcard itself has no sort priority. Keep it first,
        // followed by hidden criterion/sort fields in their actual order.
        if(output.size()==1&&output[0].contains("wildcard")){rows.append(output[0]);nextVisible=1;}
        for(const auto& item:parsed.order){
            if(!item.calculated.isEmpty()){
                const auto key=modeKey(item.calculated,item.total);
                if(sortKeys.contains(key)||!calculatedIndices.contains(key))throw ReverseReject{};
                sortKeys.insert(key);
                const auto at=calculatedIndices.value(key);if(at<nextVisible)throw ReverseReject{};
                while(nextVisible<at)rows.append(output[nextVisible++]);
                auto row=output[nextVisible++];row.insert("sort",item.direction);rows.append(row);continue;
            }
            const auto field=resolveExpression(item.ref);const auto key=fieldModeKey(field,item.total);validMode(field,item.total);
            if(rankedInnerGroups&&!integerFields.value(field.table).contains(field.field))throw ReverseReject{};
            if(sortKeys.contains(key))throw ReverseReject{};sortKeys.insert(key);
            if(indices.contains(key)){
                int at=-1;for(const auto candidate:indices.value(key))if(candidate>=nextVisible){at=candidate;break;}
                if(at<0)throw ReverseReject{};
                while(nextVisible<at)rows.append(output[nextVisible++]);
                auto row=output[nextVisible++];row.insert("sort",item.direction);rows.append(row);
            }else{
                auto row=fieldRow(field,false,{},item.total);row.insert("sort",item.direction);rows.append(row);
            }
        }
        while(nextVisible<output.size())rows.append(output[nextVisible++]);
        const auto rowIndex=[&](const ReverseResolved& field,const QString& mode){for(int i=0;i<rows.size();++i)if(rowKey(rows[i])==field.key()&&rows[i].value("total").toString()==mode)return i;return -1;};
        QMap<QString,int> groupOccurrences;
        for(const auto& item:parsed.grouping){
            if(item.calculated.isEmpty()){
                const auto field=resolveExpression(item.ref);const int needed=++groupOccurrences[field.key()];
                int available=0;for(const auto& row:rows)if(rowKey(row)==field.key()&&row.value("total").toString()=="Group By")++available;
                if(available<needed)rows.append(fieldRow(field,false));
            }else{
                const auto key=SimpleQueryReverse::scalarKey(item.calculated);bool exists=false;
                for(const auto& row:rows)if(row.value("total").toString()=="Group By"&&row.contains("expression")&&rowKey(row)==key){exists=true;break;}
                if(!exists){auto row=fieldRow({table,{}},false);row.insert("expression",item.calculated);rows.append(row);}
            }
        }
        // Preserve the actual grouping priority; the native grid uses its
        // row order for both field projection and group list.
        QStringList groupOrder;
        for(const auto& row:rows)if(row.value("total").toString()=="Group By")groupOrder.append(rowKey(row));
        if(totals&&groupOrder!=expectedGroupOrder)throw ReverseReject{};
        const int groupCount=std::max({1,int(parsed.criteria.size()),int(parsed.having.size())});
        // Separate WHERE/HAVING alternatives are individually expressible,
        // but the shared grid is ambiguous when both clauses are populated.
        if(groupCount>1&&!parsed.criteria.isEmpty()&&!parsed.having.isEmpty())throw ReverseReject{};
        const auto addCriteria=[&](const ReverseGroups& groups,bool having){
            for(int group=0;group<groups.size();++group){
                QMap<QString,QString> criterionModes;QMap<QString,QStringList> exclusions;
                const auto integerExclusion=[](const QString& tail)->QString{
                    static const QRegularExpression integer("^[+-]?[0-9]+$");
                    if(!tail.startsWith("<> "))return {};
                    const auto value=tail.mid(3);bool ok=false;const auto number=value.toLongLong(&ok);
                    return ok&&number>=std::numeric_limits<qint32>::min()&&number<=std::numeric_limits<qint32>::max()&&integer.match(value).hasMatch()?value:QString{};
                };
                for(const auto& item:groups[group]){
                    const bool calculated=!item.calculated.isEmpty();
                    ReverseResolved field;QString key,mode;int at=-1;
                    if(calculated){
                        if(totals&&!having)throw ReverseReject{};
                        mode=item.total;if(mode=="Expression")throw ReverseReject{};
                        key=modeKey(item.calculated,mode);
                        for(int i=0;i<rows.size();++i)if(rows[i].contains("expression")&&modeKey(rows[i].value("expression").toString(),rows[i].value("total").toString())==key){if(at>=0)throw ReverseReject{};at=i;}
                        if(at<0)throw ReverseReject{};
                    }else{
                        field=resolveExpression(item.ref);mode=totals&&!having?QString("Where"):item.total;key=fieldModeKey(field,mode);
                        validMode(field,mode);
                    }
                    QString tail=item.tail;
                    const auto exclusion=calculated?QString{}:integerExclusion(tail);
                    if(criterionModes.contains(key)){
                        if(criterionModes.value(key)!=mode||exclusion.isEmpty()||!exclusions.contains(key)||exclusions.value(key).size()>=255)throw ReverseReject{};
                        exclusions[key].append(exclusion);tail="NOT IN ("+exclusions.value(key).join(", ")+")";
                    }else{
                        criterionModes.insert(key,mode);
                        if(!exclusion.isEmpty())exclusions.insert(key,{exclusion});
                    }
                    if(!calculated){at=rowIndex(field,mode);if(at<0){rows.append(fieldRow(field,false,{},mode));at=rows.size()-1;}}
                    if(rows[at].value("total").toString()!=mode)throw ReverseReject{};
                    if(group==0)rows[at].insert("criteria",tail);
                    else{
                        auto alternatives=rows[at].value("or_criteria").toArray();
                        while(alternatives.size()<group)alternatives.append(QString{});
                        alternatives.replace(group-1,tail);rows[at].insert("or_criteria",alternatives);
                    }
                }
            }
        };
        addCriteria(parsed.criteria,false);addCriteria(parsed.having,true);
        QJsonArray grid;for(const auto& row:rows)grid.append(row);
        const QJsonObject state{{"version",4},{"table",table},{"distinct",parsed.distinct},{"distinctRow",parsed.distinctRow},{"top",parsed.top},{"topPercent",parsed.topPercent},{"totals",totals},{"joins",joins},{"action",QJsonObject{}},{"groups",groupCount},{"parameters",QJsonArray{}},{"fields",grid}};
        const auto generated=designSql(database,state);const auto originalPlan=compileAccessQuery(sql),canonicalPlan=compileAccessQuery(generated);
        const bool calculatedRight=std::any_of(parsed.projection.cbegin(),parsed.projection.cend(),[](const auto& item){return !item.calculated.isEmpty();})&&
            std::any_of(parsed.joins.cbegin(),parsed.joins.cend(),[](const auto& item){return item.kind=="RIGHT";});
        if(calculatedRight){
            // Both the original and regenerated selection must reach the
            // existing bounded simple RIGHT-to-LEFT execution path. It
            // applies only to actual ordinary physical tables, not views.
            if(originalPlan.rightJoinSql.isEmpty()||canonicalPlan.rightJoinSql.isEmpty()||originalPlan.rightJoinSources.size()!=2||canonicalPlan.rightJoinSources.size()!=2)return {};
            const auto stablePhysical=[&](const QStringList& names){
                for(const auto& name:names){
                    if(!database.tables(QSql::Tables).contains(name,Qt::CaseInsensitive))return false;
                    QSqlQuery schema(database);schema.prepare("SELECT type,sql FROM temp.sqlite_master WHERE name=? COLLATE NOCASE UNION ALL SELECT type,sql FROM main.sqlite_master WHERE name=? COLLATE NOCASE LIMIT 1");
                    schema.addBindValue(name);schema.addBindValue(name);
                    if(!schema.exec()||!schema.next()||schema.value(0).toString()!="table"||schema.value(1).toString().trimmed().startsWith("CREATE VIRTUAL",Qt::CaseInsensitive))return false;
                }return true;
            };
            if(!stablePhysical(originalPlan.rightJoinSources)||!stablePhysical(canonicalPlan.rightJoinSources))return {};
        }
        if(originalPlan.daoQueryType!=0||!originalPlan.makeTable.isEmpty()||!originalPlan.parameters.isEmpty()||canonicalPlan.daoQueryType!=0||!canonicalPlan.parameters.isEmpty())return {};
        QVector<QString> originalTypes,canonicalTypes;
        const auto originalColumns=accessQueryColumns(database,originalPlan,&originalTypes),canonicalColumns=accessQueryColumns(database,canonicalPlan,&canonicalTypes);
        if(originalColumns!=canonicalColumns||originalTypes!=canonicalTypes)return {};
        return NativeQueryDesign{generated,state};
    }catch(const ReverseReject&){return {};}
    catch(const std::exception&){return {};}
}
 }
std::optional<NativeQueryDesign> nativeQueryDesignFromSql(QSqlDatabase database,const QString& sql){
    if(const auto select=reverseSelection(database,sql))return select;
    try{
        SimpleQueryReverse parsed(sql);parsed.parseJoinedUpdate();
        const auto original=compileAccessQuery(sql);if(original.daoQueryType!=48||original.updateTarget.isEmpty()||!original.parameters.isEmpty())return {};
        const auto selection=reverseSelection(database,"SELECT "+quoted(parsed.table)+'.'+quoted(parsed.updateField.field)+" FROM "+parsed.updateFrom);
        if(!selection)return {};auto state=selection->state;const auto rows=state.value("fields").toArray();
        if(rows.size()!=1)return {};
        state.insert("action",QJsonObject{{"type","update"},{"updates",QJsonObject{{rows.first().toObject().value("name").toString(),quoted(parsed.updateValue.table)+'.'+quoted(parsed.updateValue.field)}}}});
        const auto generated=designSql(database,state);const auto rebuilt=compileAccessQuery(generated);
        if(rebuilt.daoQueryType!=48||rebuilt.updateTarget.compare(original.updateTarget,Qt::CaseInsensitive)!=0||!rebuilt.parameters.isEmpty())return {};
        return NativeQueryDesign{generated,state};
    }catch(const ReverseReject&){return {};}catch(const std::exception&){return {};}
}
std::optional<NativeQueryDesign> editNativeQueryDesign(QWidget* parent,QSqlDatabase database,const QJsonObject& initial,const std::function<void()>& checkProject,bool allowParameters,bool allowActions,const QString& originalSql) {
    checkProject();if(installAccessQueryViews(database)<0)throw VbaRuntimeError(3251,"Gespeicherte Abfragequellen sind momentan nicht verfügbar.");if(initial.contains("action") && !initial.value("action").isObject())throw VbaRuntimeError(5,"Ungültige Aktionsmetadaten.");const auto initialAction=initial.value("action").toObject();if(!allowActions && initialAction.value("type").toString("select")!="select")throw VbaRuntimeError(3251,"Formular-/Berichtsquellen müssen Auswahlabfragen bleiben.");const auto initialParameters=initial.value("parameters").toArray();(void)parameterHeader(initialParameters);if(!allowParameters && !initialParameters.isEmpty())throw VbaRuntimeError(3251,"Diese Datenquelle unterstützt keine Abfrageparameter.");QDialog dialog(parent);dialog.setObjectName("native-query-builder");dialog.setWindowTitle("Abfrageentwurf");dialog.resize(900,650);auto* layout=new QVBoxLayout(&dialog);
    if(!originalSql.trimmed().isEmpty()&&initial.isEmpty()){
        auto* notice=new QLabel("Die vorhandene SQL-Abfrage liegt außerhalb des unterstützten visuellen Entwurfs. Übernehmen ersetzt sie durch einen neuen Entwurf.",&dialog);
        notice->setObjectName("native-query-builder-source-notice");notice->setWordWrap(true);layout->addWidget(notice);
    }
    auto* source=new QComboBox(&dialog);source->setObjectName("native-query-builder-source");source->setPlaceholderText("Tabelle oder gespeicherte Abfrage auswählen");source->setAccessibleName("Tabelle oder gespeicherte Abfrage");
    auto tables=database.tables(static_cast<QSql::TableType>(QSql::Tables|QSql::Views));tables.removeDuplicates();std::sort(tables.begin(),tables.end(),[](const auto& a,const auto& b){return a.compare(b,Qt::CaseInsensitive)<0;});
    for(const auto& table:tables) if(!table.startsWith("_la_",Qt::CaseInsensitive) && !table.startsWith("__la_top_",Qt::CaseInsensitive) && !table.startsWith("sqlite_",Qt::CaseInsensitive)) source->addItem(table);
    source->setCurrentIndex(-1);layout->addWidget(source);
    auto* distinct=new QCheckBox("Nur eindeutige Zeilen",&dialog);distinct->setObjectName("native-query-builder-distinct");layout->addWidget(distinct);auto* distinctRow=new QCheckBox("Eindeutige Datensätze (DISTINCTROW)",&dialog);distinctRow->setObjectName("native-query-builder-distinct-row");distinctRow->setToolTip("Verknüpfungen dürfen denselben Quelldatensatz nicht mehrfach ausgeben; gleiche sichtbare Werte verschiedener Datensätze bleiben erhalten.");layout->addWidget(distinctRow);
    auto* limitRow=new QHBoxLayout;limitRow->addWidget(new QLabel("Oberste Datensätze (TOP; Gleichstände bei Sortierung)",&dialog));auto* topRows=new QSpinBox(&dialog);topRows->setObjectName("native-query-builder-top");topRows->setRange(0,std::numeric_limits<int>::max());topRows->setSpecialValueText("Alle Datensätze");topRows->setAccessibleName("TOP-Anzahl oder alle Datensätze");limitRow->addWidget(topRows);auto* topPercent=new QCheckBox("Prozent",&dialog);topPercent->setObjectName("native-query-builder-top-percent");topPercent->setToolTip("1 bis 100 Prozent; Gleichstände eingeschlossen, wenn sortiert wird.");limitRow->addWidget(topPercent);limitRow->addStretch();layout->addLayout(limitRow);
    auto* grid=new QTableWidget(0,5,&dialog);grid->setObjectName("native-query-builder-fields");grid->setHorizontalHeaderLabels({"Ausgabe","Feld / Ausdruck","Alias","Sortierung","Kriterium"});grid->setItemDelegate(new BuilderDelegate(grid));grid->horizontalHeader()->setSectionResizeMode(QHeaderView::ResizeToContents);grid->horizontalHeader()->setStretchLastSection(true);layout->addWidget(grid,1);
    auto* rows=new QHBoxLayout;auto* up=new QPushButton("Feld nach oben",&dialog);auto* down=new QPushButton("Feld nach unten",&dialog);auto* addOr=new QPushButton("ODER-Gruppe hinzufügen",&dialog);auto* removeOr=new QPushButton("Letzte ODER-Gruppe entfernen",&dialog);auto* params=new QPushButton("Parameter…",&dialog);auto* reload=new QPushButton("Quelle neu einlesen",&dialog);
    up->setObjectName("native-query-builder-up");down->setObjectName("native-query-builder-down");addOr->setObjectName("native-query-builder-or-add");removeOr->setObjectName("native-query-builder-or-remove");params->setObjectName("native-query-builder-parameters");params->setVisible(allowParameters);reload->setObjectName("native-query-builder-reload");rows->addWidget(up);rows->addWidget(down);rows->addWidget(addOr);rows->addWidget(removeOr);rows->addWidget(params);rows->addWidget(reload);layout->addLayout(rows);
    auto* expressions=new QHBoxLayout;auto* addExpression=new QPushButton("Ausdruck hinzufügen",&dialog);auto* addDuplicate=new QPushButton("Feld erneut hinzufügen",&dialog);addDuplicate->setObjectName("native-query-builder-field-duplicate");auto* addWildcard=new QPushButton("Alle Felder (*)",&dialog);addWildcard->setObjectName("native-query-builder-wildcard-add");auto* removeField=new QPushButton("Feld entfernen",&dialog);addExpression->setObjectName("native-query-builder-expression-add");removeField->setObjectName("native-query-builder-field-remove");expressions->addWidget(addExpression);expressions->addWidget(addDuplicate);expressions->addWidget(addWildcard);expressions->addWidget(removeField);auto* totalsButton=new QPushButton("Gruppierung…",&dialog);totalsButton->setObjectName("native-query-builder-totals");expressions->addWidget(totalsButton);auto* joinsButton=new QPushButton("Quellen verknüpfen…",&dialog);joinsButton->setObjectName("native-query-builder-joins");expressions->addWidget(joinsButton);auto* actionButton=new QPushButton("Abfrageart…",&dialog);actionButton->setObjectName("native-query-builder-action");actionButton->setVisible(allowActions);expressions->addWidget(actionButton);expressions->addStretch();layout->addLayout(expressions);
    auto* preview=new QPlainTextEdit(&dialog);preview->setObjectName("native-query-builder-sql");preview->setReadOnly(true);preview->setMaximumHeight(130);layout->addWidget(preview);
    auto* status=new QLabel(&dialog);status->setObjectName("native-query-builder-status");status->setTextFormat(Qt::PlainText);status->setWordWrap(true);layout->addWidget(status);
    auto* buttons=new QDialogButtonBox(QDialogButtonBox::Ok|QDialogButtonBox::Cancel,&dialog);auto* apply=buttons->button(QDialogButtonBox::Ok);apply->setText("Übernehmen");apply->setObjectName("native-query-builder-apply");layout->addWidget(buttons);
    bool loading=false,totals=initial.value("totals").toBool();QJsonArray parameters=initialParameters,joins;QJsonObject action=initialAction;std::optional<NativeQueryDesign> result;QString initialCanonical;QObject connections;
    const auto capture=[&] {QJsonArray fields;for(int row=0;row<grid->rowCount();++row){QJsonArray alternatives;for(int column=5;column<grid->columnCount();++column)alternatives.append(grid->item(row,column)->text());const bool calculated=grid->item(row,1)->data(Qt::UserRole).toBool();QJsonObject field{{"name",calculated ? QString{} : grid->item(row,1)->data(Qt::UserRole+3).toString()},{"table",grid->item(row,1)->data(Qt::UserRole+2).toString()},{"visible",grid->item(row,0)->checkState()==Qt::Checked},{"alias",grid->item(row,2)->text()},{"sort",qobject_cast<QComboBox*>(grid->cellWidget(row,3))->currentIndex()},{"criteria",grid->item(row,4)->text()},{"or_criteria",alternatives}};field.insert("total",grid->item(row,1)->data(Qt::UserRole+1).toString());if(calculated)field.insert("expression",grid->item(row,1)->text());const auto wildcard=grid->item(row,1)->data(Qt::UserRole+4).toString();if(!wildcard.isEmpty())field.insert("wildcard",wildcard);fields.append(field);}return QJsonObject{{"version",4},{"table",source->currentText()},{"distinct",distinct->isChecked()},{"distinctRow",distinctRow->isChecked()},{"top",topRows->value()},{"topPercent",topPercent->isChecked()},{"totals",totals},{"joins",joins},{"action",action},{"groups",grid->columnCount()-4},{"parameters",parameters},{"fields",fields}};};
    const auto refresh=[&] {if(loading)return;totalsButton->setText(totals ? "Gruppierung aktiv…" : "Gruppierung…");joinsButton->setEnabled(source->currentIndex()>=0);actionButton->setEnabled(source->currentIndex()>=0 && topRows->value()==0 && !topPercent->isChecked() && !distinctRow->isChecked());actionButton->setToolTip(topRows->value()>0 ? "Aktionsentwürfe benötigen hier TOP: Alle Datensätze." : QString{});const auto actionType=action.value("type").toString("select");topRows->setEnabled(actionType=="select");topPercent->setEnabled(actionType=="select");actionButton->setText(actionType=="select" ? "Abfrageart: Auswahl…" : actionType=="make_table" ? "Abfrageart: Tabellenerstellung…" : actionType=="append" ? "Abfrageart: Anfügen…" : actionType=="update" ? "Abfrageart: Aktualisieren…" : "Abfrageart: Löschen…");addExpression->setEnabled(source->currentIndex()>=0 && grid->rowCount()<255);addDuplicate->setEnabled(source->currentIndex()>=0&&grid->rowCount()>0&&grid->rowCount()<255&&actionType=="select");addWildcard->setEnabled(source->currentIndex()>=0&&joins.isEmpty()&&!totals&&actionType=="select"&&grid->rowCount()<255);removeField->setEnabled(grid->rowCount()>0);addOr->setEnabled(grid->columnCount()<12);removeOr->setEnabled(grid->columnCount()>5);if(source->currentIndex()<0){preview->clear();status->setText("Bitte eine Tabelle oder gespeicherte Abfrage auswählen.");apply->setEnabled(false);return;}try{checkProject();const auto sql=designSql(database,capture());checkProject();preview->setPlainText(sql);status->setText(actionType=="select" ? "Entwurf gültig. Übernehmen aktualisiert den SQL-Editor." : "Aktionsentwurf gültig. Übernehmen ändert nur den SQL-Text; erst Ausführen verändert Datensätze oder erstellt die Tabelle.");apply->setEnabled(true);}catch(const std::exception& error){preview->clear();status->setText(QString::fromUtf8(error.what()));apply->setEnabled(false);}};
    const auto append=[&](const QJsonObject& field) {const int row=grid->rowCount();if(row>=255)throw VbaRuntimeError(3251,"Abfrageentwurf unterstützt höchstens255 Feldzeilen.");grid->insertRow(row);auto* output=new QTableWidgetItem;output->setFlags(Qt::ItemIsEnabled|Qt::ItemIsSelectable|Qt::ItemIsUserCheckable);output->setCheckState(field.value("visible").toBool(true) ? Qt::Checked : Qt::Unchecked);grid->setItem(row,0,output);const bool calculated=field.contains("expression");const auto wildcard=field.value("wildcard").toString();auto* name=new QTableWidgetItem(field.value(calculated ? "expression" : "name").toString());name->setData(Qt::UserRole,calculated);name->setData(Qt::UserRole+4,wildcard);const auto fieldSource=field.value("table").toString(source->currentText());name->setData(Qt::UserRole+2,fieldSource);name->setData(Qt::UserRole+3,field.value("name").toString());if(wildcard=="source")name->setText(fieldSource+".*");else if(!calculated && !joins.isEmpty())name->setText(fieldSource+"."+field.value("name").toString());const auto total=field.value("total").toString("Group By");if((field.contains("total") && !field.value("total").isString()) || !totalModes.contains(total))throw VbaRuntimeError(5,"Ungültige gespeicherte Aggregatfunktion.");name->setData(Qt::UserRole+1,total);name->setToolTip(total);name->setFlags(calculated ? Qt::ItemFlags(Qt::ItemIsEnabled|Qt::ItemIsSelectable|Qt::ItemIsEditable) : Qt::ItemFlags(Qt::ItemIsEnabled|Qt::ItemIsSelectable));grid->setItem(row,1,name);grid->setItem(row,2,new QTableWidgetItem(field.value("alias").toString()));auto* order=new QComboBox(grid);order->addItems({"(keine)","Aufsteigend","Absteigend"});order->setCurrentIndex(field.value("sort").toInt());grid->setCellWidget(row,3,order);grid->setItem(row,4,new QTableWidgetItem(field.value("criteria").toString()));const auto alternatives=field.value("or_criteria").toArray();for(int column=5;column<grid->columnCount();++column)grid->setItem(row,column,new QTableWidgetItem((column-5<alternatives.size() ? alternatives.at(column-5).toString() : QString{})));if(!wildcard.isEmpty()){order->setEnabled(false);grid->item(row,2)->setFlags(Qt::ItemIsEnabled|Qt::ItemIsSelectable);for(int column=4;column<grid->columnCount();++column)grid->item(row,column)->setFlags(Qt::ItemIsEnabled|Qt::ItemIsSelectable);}QObject::connect(order,&QComboBox::currentIndexChanged,&connections,refresh);};
    const auto populate=[&](const QJsonObject& state,bool restore) {
        loading=true;joins=restore ? state.value("joins").toArray() : QJsonArray{};totals=restore && state.value("totals").toBool();grid->setRowCount(0);
        const auto groups=restore ? state.value("groups").toInt(1) : 1;
        if(groups<1 || groups>8){loading=false;apply->setEnabled(false);status->setText("Ungültige Zahl gespeicherter Kriteriengruppen.");return;}
        grid->setColumnCount(groups+4);QStringList headers{"Ausgabe","Feld / Ausdruck","Alias","Sortierung","Kriterium"};for(int i=1;i<groups;++i)headers.append("oder "+QString::number(i));grid->setHorizontalHeaderLabels(headers);
        try {
            checkProject();if(restore && state.contains("top") && (!state.value("top").isDouble() || state.value("top").toDouble()!=state.value("top").toInt() || state.value("top").toInt()<0))throw VbaRuntimeError(5,"Ungültige gespeicherte TOP-Anzahl.");if(restore&&state.contains("topPercent")&&(!state.value("topPercent").isBool()||(state.value("topPercent").toBool()&&(state.value("top").toInt()<1||state.value("top").toInt()>100))))throw VbaRuntimeError(5,"Ungültige gespeicherte TOP-Prozentangabe.");topPercent->setChecked(restore&&state.value("topPercent").toBool());topRows->setSuffix(topPercent->isChecked()?" %":"");topRows->setValue(restore ? state.value("top").toInt() : 0);if(restore && ((state.contains("joins") && !state.value("joins").isArray()) || (state.contains("totals") && !state.value("totals").isBool())))throw VbaRuntimeError(5,"Ungültige gespeicherte Verknüpfungs- oder Gruppierungsmetadaten.");const auto table=source->currentText();const auto resolved=nativeQuerySources(database,table,joins);int fieldCount=0;for(const auto& fields:resolved.fields)fieldCount+=fields.size();
            if(fieldCount>255)throw VbaRuntimeError(3251,"Quelle hat mehr als255 Felder.");QSet<QString> added;
            if(restore && (!state.value("fields").isArray() || state.value("fields").toArray().size()>255))throw VbaRuntimeError(3251,"Gespeicherter Feldentwurf überschreitet den unterstützten Umfang.");
            if(restore) for(const auto& value:state.value("fields").toArray()) {if(!value.isObject())throw VbaRuntimeError(5,"Ungültiger gespeicherter Feldentwurf.");const auto field=value.toObject();if((field.contains("table") && !field.value("table").isString()) || !field.value("name").isString() || !field.value("visible").isBool() || !field.value("alias").isString() || !field.value("sort").isDouble() || field.value("sort").toDouble()!=field.value("sort").toInt() || !field.value("criteria").isString())throw VbaRuntimeError(5,"Ungültige gespeicherte Feldeigenschaften.");if(field.contains("or_criteria") && (!field.value("or_criteria").isArray() || field.value("or_criteria").toArray().size()>groups-1))throw VbaRuntimeError(5,"Ungültige gespeicherte ODER-Kriterien.");for(const auto& criterion:field.value("or_criteria").toArray())if(!criterion.isString() || criterion.toString().size()>4096)throw VbaRuntimeError(5,"Ungültiges gespeichertes ODER-Kriterium.");if(field.value("alias").toString().size()>64 || field.value("criteria").toString().size()>4096)throw VbaRuntimeError(5,"Gespeicherter Alias oder Vergleich ist zu lang.");const auto name=field.value("name").toString(),fieldSource=field.value("table").toString(table),key=fieldSource.toCaseFolded()+QChar(0)+name.toCaseFolded();if(field.contains("wildcard")){if(!field.value("wildcard").isString()||!QSet<QString>{"all","source"}.contains(field.value("wildcard").toString())||name!="*"||fieldSource!=table||field.contains("expression"))throw VbaRuntimeError(5,"Ungültiges gespeichertes Sternfeld.");append(field);}else if(field.contains("expression")){if(!field.value("expression").isString() || field.value("expression").toString().size()>4096)throw VbaRuntimeError(5,"Ungültiger gespeicherter Ausdruck.");append(field);}else{if(!resolved.fields.value(fieldSource).contains(name))throw VbaRuntimeError(5,"Gespeichertes Feld fehlt; Quelle neu einlesen.");append(field);added.insert(key);}}
            for(const auto& fieldSource:resolved.order)for(const auto& field:resolved.fields.value(fieldSource))if(!added.contains(fieldSource.toCaseFolded()+QChar(0)+field.toCaseFolded()) && grid->rowCount()<255)append({{"name",field},{"table",fieldSource},{"visible",!restore},{"total",restore ? "Where" : "Group By"}});
            if(restore&&state.contains("distinctRow")&&!state.value("distinctRow").isBool())throw VbaRuntimeError(5,"Ungültige gespeicherte DISTINCTROW-Eigenschaft.");distinct->setChecked(restore && state.value("distinct").toBool());distinctRow->setChecked(restore&&state.value("distinctRow").toBool());loading=false;refresh();
        } catch(const std::exception& error) {grid->setRowCount(0);loading=false;preview->clear();status->setText(QString::fromUtf8(error.what()));apply->setEnabled(false);}
    };
    QObject::connect(source,&QComboBox::currentIndexChanged,&connections,[&]{populate({},false);});QObject::connect(grid,&QTableWidget::itemChanged,&connections,refresh);QObject::connect(distinct,&QCheckBox::toggled,&connections,[&](bool checked){if(checked&&!loading)distinctRow->setChecked(false);refresh();});QObject::connect(distinctRow,&QCheckBox::toggled,&connections,[&](bool checked){if(checked&&!loading)distinct->setChecked(false);refresh();});QObject::connect(topRows,&QSpinBox::valueChanged,&connections,refresh);QObject::connect(topPercent,&QCheckBox::toggled,&connections,[&](bool checked){topRows->setSuffix(checked?" %":"");if(!loading&&checked&&topRows->value()==0)topRows->setValue(100);refresh();});QObject::connect(reload,&QPushButton::clicked,&connections,[&]{populate({},false);});
    QObject::connect(addExpression,&QPushButton::clicked,&connections,[&]{if(source->currentIndex()<0 || grid->rowCount()>=255)return;loading=true;append({{"name",QString{}},{"expression",QString{}},{"visible",true}});grid->setCurrentCell(grid->rowCount()-1,1);loading=false;refresh();grid->setFocus();grid->editItem(grid->item(grid->rowCount()-1,1));});
    QObject::connect(addDuplicate,&QPushButton::clicked,&connections,[&]{
        const int row=grid->currentRow();if(row<0||grid->rowCount()>=255||action.value("type").toString("select")!="select")return;
        auto* field=grid->item(row,1);if(!field||field->data(Qt::UserRole).toBool()||!field->data(Qt::UserRole+4).toString().isEmpty())return;
        loading=true;append({{"name",field->data(Qt::UserRole+3).toString()},{"table",field->data(Qt::UserRole+2).toString()},{"visible",true},{"total",field->data(Qt::UserRole+1).toString()}});
        grid->setCurrentCell(grid->rowCount()-1,2);loading=false;refresh();grid->setFocus();grid->editItem(grid->currentItem());
    });
    QObject::connect(addWildcard,&QPushButton::clicked,&connections,[&]{
        if(source->currentIndex()<0||!joins.isEmpty()||totals||action.value("type").toString("select")!="select")return;
        int star=-1;for(int row=0;row<grid->rowCount();++row)if(!grid->item(row,1)->data(Qt::UserRole+4).toString().isEmpty())star=row;
        if(star<0&&grid->rowCount()>=255)return;
        loading=true;for(int row=0;row<grid->rowCount();++row)grid->item(row,0)->setCheckState(Qt::Unchecked);
        if(star<0){append({{"name","*"},{"table",source->currentText()},{"wildcard","all"},{"visible",true}});star=grid->rowCount()-1;}
        else grid->item(star,0)->setCheckState(Qt::Checked);
        grid->setCurrentCell(star,1);loading=false;refresh();
    });
    QObject::connect(removeField,&QPushButton::clicked,&connections,[&]{const int row=grid->currentRow();if(row<0)return;loading=true;grid->removeRow(row);loading=false;refresh();});
    QObject::connect(addOr,&QPushButton::clicked,&connections,[&]{if(grid->columnCount()>=12)return;loading=true;const int column=grid->columnCount();grid->insertColumn(column);grid->setHorizontalHeaderItem(column,new QTableWidgetItem("oder "+QString::number(column-4)));for(int row=0;row<grid->rowCount();++row){auto* item=new QTableWidgetItem;if(!grid->item(row,1)->data(Qt::UserRole+4).toString().isEmpty())item->setFlags(Qt::ItemIsEnabled|Qt::ItemIsSelectable);grid->setItem(row,column,item);}loading=false;refresh();});
    QObject::connect(removeOr,&QPushButton::clicked,&connections,[&]{if(grid->columnCount()>5){loading=true;grid->removeColumn(grid->columnCount()-1);loading=false;refresh();}});
    QObject::connect(params,&QPushButton::clicked,&connections,[&]{try{checkProject();const auto edited=editParameters(&dialog,parameters,checkProject);if(edited)parameters=*edited;refresh();}catch(const std::exception& error){status->setText(QString::fromUtf8(error.what()));apply->setEnabled(false);}});
    QObject::connect(totalsButton,&QPushButton::clicked,&connections,[&]{try{checkProject();const auto edited=editTotals(&dialog,capture(),checkProject);if(edited){loading=true;totals=edited->enabled;for(int row=0;row<grid->rowCount();++row){auto* name=grid->item(row,1);name->setData(Qt::UserRole+1,edited->modes[row]);name->setToolTip(edited->modes[row]);}}loading=false;refresh();}catch(const std::exception& error){loading=false;status->setText(QString::fromUtf8(error.what()));apply->setEnabled(false);}});
    QObject::connect(joinsButton,&QPushButton::clicked,&connections,[&]{try{checkProject();auto state=capture();const auto edited=editNativeQueryJoins(&dialog,database,source->currentText(),joins,checkProject);if(!edited)return;state.insert("joins",*edited);const auto resolved=nativeQuerySources(database,source->currentText(),*edited);QJsonArray retained;for(const auto& value:state.value("fields").toArray()){const auto field=value.toObject();if(field.contains("expression") || resolved.fields.contains(field.value("table").toString(source->currentText())))retained.append(field);}state.insert("fields",retained);populate(state,true);}catch(const std::exception& error){status->setText(QString::fromUtf8(error.what()));apply->setEnabled(false);}});
    QObject::connect(actionButton,&QPushButton::clicked,&connections,[&]{try{checkProject();auto selection=capture();selection.insert("action",QJsonObject{{"type","select"}});const auto sql=designSql(database,selection);const auto outputs=accessQueryColumns(database,compileAccessQuery(sql));bool eligible=joins.isEmpty() && topRows->value()==0 && !totals && !distinct->isChecked() && !distinctRow->isChecked() && database.tables(QSql::Tables).contains(source->currentText());for(const auto& value:selection.value("fields").toArray())if(value.toObject().value("sort").toInt()!=0)eligible=false;const auto joined=joinedUpdateContext(database,selection);const auto edited=editNativeQueryAction(&dialog,database,outputs,eligible||joined ? source->currentText() : QString{},action,checkProject,joined.has_value());if(edited)action=*edited;refresh();}catch(const std::exception& error){status->setText(QString::fromUtf8(error.what()));apply->setEnabled(false);}});
    const auto move=[&](int delta){const int row=grid->currentRow(),target=row+delta;if(row<0 || target<0 || target>=grid->rowCount())return;auto fields=capture().value("fields").toArray();const QJsonValue first=fields[row];fields[row]=fields[target];fields[target]=first;loading=true;grid->setRowCount(0);for(const auto& field:fields)append(field.toObject());grid->setCurrentCell(target,2);loading=false;refresh();};QObject::connect(up,&QPushButton::clicked,&connections,[&]{move(-1);});QObject::connect(down,&QPushButton::clicked,&connections,[&]{move(1);});
    QObject::connect(buttons,&QDialogButtonBox::rejected,&connections,[&]{dialog.reject();});QObject::connect(buttons,&QDialogButtonBox::accepted,&connections,[&]{apply->setFocus();try{checkProject();auto state=capture();auto sql=designSql(database,state);checkProject();result=NativeQueryDesign{!originalSql.isEmpty()&&!initialCanonical.isEmpty()&&sql==initialCanonical?originalSql:sql,state};dialog.accept();}catch(const std::exception& error){status->setText(QString::fromUtf8(error.what()));apply->setEnabled(false);}});
    if((initial.value("version").toInt()==1 || initial.value("version").toInt()==2 || initial.value("version").toInt()==3 || initial.value("version").toInt()==4) && source->findText(initial.value("table").toString())>=0) {const QSignalBlocker blocked(source);source->setCurrentIndex(source->findText(initial.value("table").toString()));populate(initial,true);if(apply->isEnabled())initialCanonical=preview->toPlainText();}else refresh();
    if(dialog.exec()!=QDialog::Accepted)return {};return result;
}
}
