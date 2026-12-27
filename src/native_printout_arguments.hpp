#pragma once
#include "vba_expression.hpp"
#include <cmath>

namespace linaccess {
struct NativePrintOutArguments {
    int from{},to{},copies{1};
    bool collate{true};
};

// Access 2003 PrintOut defaults. Only report all-pages and explicit ranges
// with high/default print quality are supported by this native output path.
inline NativePrintOutArguments nativePrintOutArguments(const std::vector<VbaValue>& args) {
    if(args.size()>6) throw VbaRuntimeError(450,"PrintOut accepts at most six arguments");
    for(const auto& arg:args) if(arg.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"Invalid Null PrintOut argument");
    const auto supplied=[&](std::size_t i){return i<args.size() && args[i].kind!=VbaValue::Kind::Missing;};
    const auto integer=[&](std::size_t i,int fallback){
        if(!supplied(i))return fallback;
        const auto n=args[i].asNumber();
        if(!std::isfinite(n)||std::trunc(n)!=n)throw VbaRuntimeError(5,"PrintOut requires whole-number options");
        if(n<-2147483648.0||n>2147483647.0)throw VbaRuntimeError(6,"PrintOut option overflow");
        return static_cast<int>(n);
    };
    NativePrintOutArguments result;
    const int range=integer(0,0),quality=integer(3,0);
    if(range<0||range>2||quality<0||quality>3)throw VbaRuntimeError(5,"Invalid PrintOut range or quality");
    if(range==1||quality!=0)throw VbaRuntimeError(3251,"PrintOut selection or non-default quality is not implemented");
    if(range==2) {
        if(!supplied(1)||!supplied(2))throw VbaRuntimeError(450,"PrintOut acPages requires PageFrom and PageTo");
        result.from=integer(1,0);result.to=integer(2,0);
        if(result.from<1||result.to<result.from)throw VbaRuntimeError(5,"Invalid PrintOut page range");
    } else if(supplied(1)||supplied(2))throw VbaRuntimeError(5,"PrintOut page numbers require acPages");
    result.copies=integer(4,1);
    if(result.copies<1||result.copies>100)throw VbaRuntimeError(5,"PrintOut copies require 1 to 100");
    if(supplied(5))result.collate=coerceVbaModuleValue(args[5],"boolean").boolean;
    return result;
}
}
