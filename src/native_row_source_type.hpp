#pragma once
#include <QString>
#include <QRegularExpression>
namespace linaccess {
inline bool nativeRowSourceCallbackType(const QString& source) {
    const auto type=source.trimmed().toCaseFolded();
    if(type.isEmpty()||type=="table/query"||type=="tabelle/abfrage"||type=="value list"||
        type=="wertliste"||type=="field list"||type=="feldliste")return false;
    static const QRegularExpression identifier("^[A-Za-z_][A-Za-z0-9_]{0,63}$");
    return identifier.match(type).hasMatch();
}
}
