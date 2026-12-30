#pragma once
#include <QJsonObject>
#include <QMap>
#include <QString>
#include <stdexcept>

namespace linaccess {
// Only physically observed Jet 4 presentation properties. A missing object
// means unproven; an empty object is a proven read of this bounded subset.
inline const QMap<QString,QString>& accessFieldPresentationNames() {
    static const QMap<QString,QString> names{
        {"displaycontrol","DisplayControl"},{"decimalplaces","DecimalPlaces"},
        {"rowsourcetype","RowSourceType"},{"rowsource","RowSource"},
        {"boundcolumn","BoundColumn"},{"columncount","ColumnCount"},
        {"columnheads","ColumnHeads"},{"columnwidths","ColumnWidths"},{"limittolist","LimitToList"}};
    return names;
}
inline bool accessFieldPresentationText(const QString& key) {
    return key=="rowsourcetype" || key=="rowsource" || key=="columnwidths";
}
inline bool accessFieldPresentationBoolean(const QString& key) {
    return key=="columnheads" || key=="limittolist";
}
inline QJsonObject checkedAccessFieldPresentation(const QJsonValue& value) {
    const auto fail=[] {throw std::runtime_error("Jet4-Feldanzeigeeigenschaften sind nicht eindeutig nachgewiesen");};
    if(!value.isObject())fail();
    const auto object=value.toObject();
    for(auto it=object.constBegin();it!=object.constEnd();++it) {
        const auto key=it.key();const auto property=it.value();
        if(!accessFieldPresentationNames().contains(key))fail();
        if(accessFieldPresentationText(key)) {
            const auto text=property.toString();
            if(!property.isString() || text.size()>16384 || !text.isValidUtf16() || text.contains(QChar(0)))fail();
        } else if(accessFieldPresentationBoolean(key)) {
            if(!property.isBool())fail();
        } else {
            const auto n=property.toInt(-1);
            if(!property.isDouble() || n<0 || n>(key=="decimalplaces"?255:32767) || property.toDouble()!=n)fail();
        }
    }
    return object;
}
}
