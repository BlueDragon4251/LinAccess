#pragma once
#include "native_stored_form.hpp"

namespace linaccess {
// Access 2003 copies field presentation onto newly generated controls.
// The DAO display reader validates the original Jet4 InputMask provenance
// independently of Format; no property is inferred merely from a date type.
inline QJsonObject nativeInheritedBoundDateMasks(QSqlDatabase db,const QString& table) {
    if(!nativeDocumentPhysicalSource(db,table))return {};
    const auto types=sqliteColumnTypes(db,table);
    const auto display=nativeTableFieldDisplayProperties(db,table);
    QJsonObject result;
    for(auto it=display.cbegin();it!=display.cend();++it) {
        const auto& property=it.value();
        if(!nativeFormDateMaskType(types.value(it.key())))continue;
        if(property.nativeOwned) {
            if(property.nativeInputMask==QString("99/99/00;0"))result.insert(it.key(),QString("99/99/00;0"));
            continue;
        }
        if(!property.sourcePresentation)continue;
        const auto& observed=*property.sourcePresentation;
        // A lookup is not silently replaced by a TextBox merely to inherit
        // a mask; native ComboBox mask editing remains outside this subset.
        if(observed.contains("displaycontrol")&&observed.value("displaycontrol")!=109)continue;
        if(observed.value("inputmask")=="99/99/00;0")result.insert(it.key(),QString("99/99/00;0"));
    }
    return result;
}
}
