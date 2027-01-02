#pragma once
#include "vba_decimal.hpp"
#include <cmath>
#include <functional>
#include <string_view>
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
    int type{}; // acFieldValue or bounded acExpression
    std::string expressionControl;
    enum class Predicate { Compare, IsNull, NotNull } predicate{Predicate::Compare};
    bool matches(const VbaValue& input) const {
        if(predicate!=Predicate::Compare) {
            if(input.kind!=VbaValue::Kind::Null)(void)nativeConditionalNumber(input,false);
            return predicate==Predicate::IsNull ? input.kind==VbaValue::Kind::Null : input.kind!=VbaValue::Kind::Null;
        }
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
inline std::string_view nativeConditionalTrim(std::string_view value) {
    constexpr std::string_view whitespace=" \t";
    const auto first=value.find_first_not_of(whitespace);
    if(first==std::string_view::npos)return {};
    return value.substr(first,value.find_last_not_of(whitespace)-first+1);
}
inline bool nativeConditionalStartsNoCase(std::string_view value,std::string_view prefix) {
    if(value.size()<prefix.size())return false;
    for(std::size_t i=0;i<prefix.size();++i){
        auto c=value[i];if(c>='A'&&c<='Z')c=static_cast<char>(c-'A'+'a');
        if(c!=prefix[i])return false;
    }
    return true;
}
inline NativeConditionalRule nativeConditionalExpression(const VbaValue& input,NativeConditionalStyle style) {
    auto value=scalarVbaValue(input);
    if(value.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"Null conditional expression");
    if(value.kind!=VbaValue::Kind::Text||value.text.size()>512)throw VbaRuntimeError(3251,"Conditional expression must be a bounded string");
    auto expression=nativeConditionalTrim(value.text);
    NativeConditionalRule::Predicate predicate=NativeConditionalRule::Predicate::Compare;
    bool negated=false;
    if(nativeConditionalStartsNoCase(expression,"not ")){negated=true;expression=nativeConditionalTrim(expression.substr(4));}
    if(nativeConditionalStartsNoCase(expression,"isnull")){
        expression=nativeConditionalTrim(expression.substr(6));
        if(expression.empty()||expression.front()!='('||expression.back()!=')')throw VbaRuntimeError(3251,"Unsupported conditional IsNull expression");
        expression=nativeConditionalTrim(expression.substr(1,expression.size()-2));
        predicate=negated?NativeConditionalRule::Predicate::NotNull:NativeConditionalRule::Predicate::IsNull;
    }else if(negated)throw VbaRuntimeError(3251,"Unsupported conditional Not expression");
    if(expression.empty()||expression.front()!='[')throw VbaRuntimeError(3251,"Conditional expression needs one explicit control reference");
    const auto close=expression.find(']');
    if(close==std::string_view::npos||close<2)throw VbaRuntimeError(3251,"Conditional control reference is incomplete");
    const auto control=expression.substr(1,close-1);
    if(control.find('[')!=std::string_view::npos||vbaStringCodeUnits(control)>64)
        throw VbaRuntimeError(3251,"Conditional control reference is unsupported");
    for(const unsigned char c:control)if(c<32||c==127)throw VbaRuntimeError(3251,"Invalid conditional control name");
    auto remainder=nativeConditionalTrim(expression.substr(close+1));
    NativeConditionalRule result;
    if(predicate!=NativeConditionalRule::Predicate::Compare){
        if(!remainder.empty())throw VbaRuntimeError(3251,"Only a direct IsNull control test is supported");
        result.style=style;
    }else{
        const std::pair<std::string_view,int> operators[]={{"<=",7},{">=",6},{"<>",3},{"=",2},{">",4},{"<",5}};
        int op=-1;
        for(const auto& [token,kind]:operators)if(remainder.starts_with(token)){op=kind;remainder=nativeConditionalTrim(remainder.substr(token.size()));break;}
        if(op<0||remainder.empty())throw VbaRuntimeError(3251,"Conditional expression requires a direct numeric comparison");
        result=nativeConditionalRule(op,VbaValue::string(std::string(remainder)),{},style);
    }
    result.expressionControl=std::string(control);result.first=std::move(value);result.type=1;result.predicate=predicate;
    return result;
}
struct NativeConditionalCollection {
    std::vector<std::shared_ptr<NativeConditionalRule>> rules;
    NativeConditionalStyle original;
    bool applied{};
    std::weak_ptr<VbaObject> object;
    const NativeConditionalRule* firstMatch(const std::function<VbaValue(const NativeConditionalRule&)>& resolver) const {
        for(const auto& rule:rules)if(rule->matches(resolver(*rule)))return rule.get();
        return nullptr;
    }
    const NativeConditionalRule* firstMatch(const VbaValue& value) const {
        return firstMatch([&](const NativeConditionalRule& rule){
            if(rule.type!=0)throw VbaRuntimeError(3251,"Conditional expression requires a proven reference");
            return value;
        });
    }
};
}
