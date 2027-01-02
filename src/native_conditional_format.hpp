#pragma once
#include "vba_decimal.hpp"
#include <cmath>
#include <limits>
#include <memory>
#include <optional>
#include <vector>

namespace linaccess {
// Access 2003 acFieldValue comparisons, in the documented operator order.
// Keep actual typed numeric values separate from the text shown by Format.
inline VbaValue nativeConditionalNumber(const VbaValue& input,bool allowLiteral) {
    auto value=scalarVbaValue(input);
    if(value.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"Null conditional operand");
    if(value.kind==VbaValue::Kind::Currency||value.kind==VbaValue::Kind::Decimal)return convertDecimal(value);
    if(value.kind==VbaValue::Kind::Number&&std::isfinite(value.number)&&std::trunc(value.number)==value.number&&
       value.number>=std::numeric_limits<std::int32_t>::min()&&value.number<=std::numeric_limits<std::int32_t>::max())
        return convertDecimal(VbaValue::longInteger(static_cast<std::int32_t>(value.number)));
    if(allowLiteral&&value.kind==VbaValue::Kind::Text&&value.text.size()<=64&&!value.text.empty()){
        // Numeric literal only; never execute a user expression, infer a
        // field from a string, or reinterpret local separator characters.
        bool digit=false,dot=false;std::size_t at=0;
        if(value.text[0]=='+'||value.text[0]=='-')++at;
        for(;at<value.text.size();++at){const auto c=value.text[at];if(c>='0'&&c<='9')digit=true;else if(c=='.'&&!dot)dot=true;else throw VbaRuntimeError(3251,"Conditional expression needs a supported numeric literal");}
        if(digit)return decimalLiteral(value.text);
    }
    throw VbaRuntimeError(3251,"Conditional expression requires an exact numeric operand");
}
struct NativeConditionalStyle {
    bool bold{},italic{},underline{};
    std::int32_t foreColor{},backColor{};
};
struct NativeConditionalRule {
    int op{};
    VbaValue first,second,lower,upper;
    NativeConditionalStyle style;
    std::weak_ptr<VbaObject> object;
    bool matches(const VbaValue& input) const {
        if(input.kind==VbaValue::Kind::Null)return false;
        const auto value=nativeConditionalNumber(input,false);
        const auto comparison=decimalCompare(value,lower);
        switch(op){
        case 0:return comparison>=0&&decimalCompare(value,upper)<=0;
        case 1:return comparison<0||decimalCompare(value,upper)>0;
        case 2:return comparison==0;
        case 3:return comparison!=0;
        case 4:return comparison>0;
        case 5:return comparison<0;
        case 6:return comparison>=0;
        case 7:return comparison<=0;
        default:throw VbaRuntimeError(5,"Conditional operator out of range");
        }
    }
};
inline NativeConditionalRule nativeConditionalRule(int op,const VbaValue& first,
        const std::optional<VbaValue>& second,NativeConditionalStyle style) {
    if(op<0||op>7)throw VbaRuntimeError(5,"Conditional operator out of range");
    const bool two=op==0||op==1;
    if(two!=second.has_value())throw VbaRuntimeError(450,"Conditional comparison argument count");
    auto value=scalarVbaValue(first),lower=nativeConditionalNumber(value,true);
    auto upper=second?nativeConditionalNumber(*second,true):VbaValue{};
    // Keep the established order rather than inventing semantics for swapped bounds.
    if(two&&decimalCompare(lower,upper)>0)throw VbaRuntimeError(3251,"Reversed conditional range not supported");
    return {op,value,second?scalarVbaValue(*second):VbaValue{},lower,upper,style};
}
struct NativeConditionalCollection {
    std::vector<std::shared_ptr<NativeConditionalRule>> rules;
    NativeConditionalStyle original;
    bool applied{};
    std::weak_ptr<VbaObject> object;
    const NativeConditionalRule* firstMatch(const VbaValue& value) const {
        for(const auto& rule:rules)if(rule->matches(value))return rule.get();
        return nullptr;
    }
};
}
