#pragma once
#include <QJsonArray>
#include <QJsonValue>
#include <QStringList>
#include <QSet>
#include <QSqlDatabase>
#include <QMap>
class QWidget;
namespace linaccess {
struct NativeFormControls {QStringList lines,names;int width{},bottom{};};
QString nativeFormEventPrefix(QString name);
QString nativeSubformName(QString source);
struct NativeLinkPair {QString master,child,parameter;bool text{};bool operator==(const NativeLinkPair&) const = default;};
struct NativeLinkedSubform {QString masterTable,masterField,childTable,childField;bool editExisting{},addNew{},deleteExisting{},currentEvent{};QList<NativeLinkPair> pairs;QString querySource;bool unboundTextMaster{};};
QStringList nativeLinkedSubformFields(const QString& fields);
NativeFormControls nativeFormControls(const QJsonValue& definition,const QStringList& fields,const QStringList& schema,const QSet<QString>& procedures,const QString& formName={},QSqlDatabase database={},const QMap<QString,QString>& schemaTypes={});
bool editNativeFormControls(QWidget* parent,QJsonArray& controls,const QStringList& fields,const QStringList& schema,const QString& formName={},QSqlDatabase database={},const QMap<QString,QString>& schemaTypes={});
}
