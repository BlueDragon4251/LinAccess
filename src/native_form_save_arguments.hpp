#pragma once
#include "vba_qt_value.hpp"
#include <QString>

namespace linaccess {
struct NativeFormSaveArguments {
    bool namedForm{};
    QString name;
};
inline NativeFormSaveArguments nativeFormSaveArguments(const std::vector<VbaValue>& args) {
    if(args.size()>2)throw VbaRuntimeError(450,"Save accepts two optional arguments");
    const auto omitted=[](const VbaValue& value){return value.kind==VbaValue::Kind::Missing||value.kind==VbaValue::Kind::Empty;};
    for(const auto& item:args)if(item.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"Invalid Null Save argument");
    const auto kind=args.empty()||omitted(args[0])?-1:sqlFieldValue(args[0],"INTEGER4").toLongLong();
    if(kind!=-1&&kind!=2)throw VbaRuntimeError(3251,"Saving this object type is not implemented");
    const auto name=args.size()<2||omitted(args[1])?QString{}:QString::fromStdString(coerceVbaModuleValue(args[1],"string").asText());
    if(kind==2&&name.isEmpty())throw VbaRuntimeError(450,"Save with acForm requires an open form name");
    if(name.contains(QChar::Null))throw VbaRuntimeError(5,"Invalid Save object name");
    return {kind==2,name};
}
}
