#pragma once
#include <QJsonObject>
#include <QMap>
#include <QSet>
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
        {"columnheads","ColumnHeads"},{"columnwidths","ColumnWidths"},{"limittolist","LimitToList"},{"inputmask","InputMask"}};
    return names;
}
inline bool accessFieldPresentationText(const QString& key) {
    return key=="rowsourcetype" || key=="rowsource" || key=="columnwidths" || key=="inputmask";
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
// Native authoring supports the same bounded lookup shape as the native
// editor. Unlike an observed original catalog, this is a complete declared
// configuration of the supported subset, not arbitrary field properties.
inline QJsonObject checkedNativeLookupPresentation(const QJsonValue& value) {
    const auto object=checkedAccessFieldPresentation(value);
    const QSet<QString> mandatory{"displaycontrol","rowsourcetype","rowsource","boundcolumn","columncount","columnheads","limittolist"};
    for(const auto& key:mandatory)if(!object.contains(key))throw std::runtime_error("Native lookup configuration incomplete");
    for(auto it=object.constBegin();it!=object.constEnd();++it)if(!mandatory.contains(it.key())&&it.key()!="columnwidths")
        throw std::runtime_error("Native lookup configuration unsupported");
    const auto sourceType=object.value("rowsourcetype").toString();
    const auto count=object.value("columncount").toInt();
    if(object.value("displaycontrol")!=111||object.value("boundcolumn")!=1||object.value("columnheads")!=false||
       count<1||count>3||object.value("rowsource").toString().trimmed().isEmpty()||
       (sourceType!="Table/Query"&&sourceType!="Value List")||
       (sourceType=="Table/Query"&&!object.contains("columnwidths"))||
       (sourceType=="Value List"&&count!=1))
        throw std::runtime_error("Native lookup configuration unsupported");
    return object;
}

}
