#pragma once

#include "vba_runtime.hpp"

#include <optional>
#include <cstddef>
#include <cstdint>
#include <functional>
#include <type_traits>
#include <utility>
#include <string>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <vector>

namespace linaccess {

// UTF-16 code-unit count for valid UTF-8; rejects malformed text.
std::size_t vbaStringCodeUnits(std::string_view text);

struct VbaValue {
    enum class Kind { Null, Empty, Number, Text, Boolean, Object, Error, Currency, ByteArray, Array, Missing, Date, Decimal } kind{Kind::Null};
    enum class NumericType { Double, Integer, Long, Single, Byte } numericType{NumericType::Double};
    // Ephemeral declaration category for native arithmetic; distinct from subtype.
    // Unbound host values retain their existing guarded behavior.
    enum class ArithmeticBinding { Unbound, Static, Variant } arithmeticBinding{ArithmeticBinding::Unbound};
    double number{};
    std::int64_t currencyUnits{};
    std::string text;
    bool boolean{};
    int errorNumber{};
    std::shared_ptr<VbaObject> object;
    std::vector<unsigned char> bytes;

    static VbaValue empty();
    static VbaValue missing();
    static VbaValue numeric(double value);
    static VbaValue dateSerial(double value);
    static VbaValue single(float value);
    static VbaValue byte(unsigned char value);
    static VbaValue integer(std::int16_t value);
    static VbaValue longInteger(std::int32_t value);
    static VbaValue currency(std::int64_t scaledUnits);
    static VbaValue string(std::string value);
    static VbaValue byteArray(std::vector<unsigned char> value);
    static VbaValue logical(bool value);
    static VbaValue reference(std::shared_ptr<VbaObject> value);
    static VbaValue errorValue(int number);
    std::string asText() const;
    double asNumber() const;
    bool truthy() const;
    std::optional<std::string> asField() const;
};

inline VbaValue bindArithmeticValue(VbaValue value,VbaValue::ArithmeticBinding binding) {
    value.arithmeticBinding=binding;return value;
}

struct VbaArgumentSignature {
    std::vector<std::string> names;
    std::size_t required{};
    std::vector<bool> objectArguments{};
    bool localProcedure{};
    bool function{};
    std::string resultType{};
    bool variadic{};
    std::vector<bool> byReference{};
    std::vector<std::string> declaredTypes{};
    bool objectArgument(std::size_t position,std::string_view name={}) const;
};

// Declaration metadata with optional explicit Enum aliases; never executes a
// procedure or retains a host. Without aliases the API remains source-only.
std::optional<VbaArgumentSignature> nativeVbaProcedureSignature(std::string_view module,std::string_view procedure,const VbaEnumAliases* aliases=nullptr);
std::vector<std::string> nativeVbaProcedureClassTypes(std::string_view module,std::string_view procedure,const VbaEnumAliases* aliases=nullptr);

enum class VbaPropertyAccess { Get, Let, Set };
std::optional<VbaArgumentSignature> nativeVbaPropertySignature(std::string_view module,
    std::string_view name,VbaPropertyAccess access,bool publicOnly=true,const VbaEnumAliases* aliases=nullptr);
VbaExecutionResult executeVbaProperty(std::string_view module,std::string_view name,
    VbaPropertyAccess access,VbaHost& host,std::vector<VbaValue>& arguments,bool publicOnly=true);

// Late-bound Access/DAO members. Unknown properties and methods must throw.
class VbaObject {
public:
    virtual ~VbaObject() = default;
    virtual std::string_view className() const { return {}; }
    // Explicit native class/interface identity; never infer it from a scalar default.
    virtual bool isNativeType(std::string_view) const { return false; }
    virtual std::optional<VbaArgumentSignature> argumentSignature(std::string_view) const { return {}; }
    virtual std::optional<VbaArgumentSignature> assignmentSignature(std::string_view,bool) const {return {};}
    virtual std::optional<VbaArgumentSignature> defaultAssignmentSignature(bool reference) const {return assignmentSignature("Item",reference);}
    virtual VbaValue member(std::string_view name, const std::vector<VbaValue>& arguments) = 0;
    virtual VbaValue invokeMember(std::string_view name,const std::vector<VbaValue>& arguments,bool needsValue) { return member(name,arguments); }
    // Advertise a zero-argument scalar default explicitly; getter errors propagate.
    virtual bool hasScalarDefault() const { return false; }
    virtual VbaValue scalarValue() { throw VbaRuntimeError(13,"Object has no scalar default value"); }
    virtual std::optional<VbaArgumentSignature> defaultArgumentSignature() const {return argumentSignature("Item");}
    virtual VbaValue defaultMember(const std::vector<VbaValue>& arguments,bool reference) { return reference ? objectMember("Item",arguments) : member("Item",arguments); }
    virtual VbaValue item(std::string_view name) { return member(name,{}); }
    virtual VbaValue objectMember(std::string_view name,const std::vector<VbaValue>& arguments) { return member(name,arguments); }
    virtual VbaValue objectItem(std::string_view name) { return item(name); }
    virtual void assignItem(std::string_view name,const VbaValue& value) { assign(name,value); }
    virtual void assignObject(std::string_view name,const VbaValue& value) { assign(name,value); }
    virtual void assignIndexedObject(std::string_view name,const std::vector<VbaValue>& indices,const VbaValue& value) {
        assignIndexedMember(name,indices,value);
    }
    virtual void assignIndexedMember(std::string_view,const std::vector<VbaValue>&,const VbaValue&) {
        throw VbaRuntimeError(438,"Indexed property assignment is not supported by this object");
    }
    virtual void assignDefaultMember(const std::vector<VbaValue>& arguments,const VbaValue& value) {
        assignIndexedMember("Item",arguments,value);
    }
    virtual std::shared_ptr<void> enumerationGuard() { return {}; }
    virtual std::vector<VbaValue> enumerate() {
        throw VbaRuntimeError(438,"Object does not support enumeration");
    }
    virtual void assign(std::string_view, const VbaValue&) {
        throw std::runtime_error("Objekteigenschaft ist nicht schreibbar");
    }
};

// Shared relational semantics for expression operators and Select Case.
VbaValue compareVbaValues(std::string_view relation,const VbaValue& left,const VbaValue& right,
                         VbaHost& host,VbaCompareMode mode);

// Already-evaluated, unbound VBA arithmetic operands (no source parsing).
// Uses the same operator implementation and execution-stop semantics as the
// expression parser. Only the five binary arithmetic operators are accepted.
VbaValue evaluateVbaBoundArithmetic(std::string_view op,VbaValue left,VbaValue right,VbaHost& host);

// Resolve scalar defaults without erasing Null/Empty/Error subtype information.
VbaValue scalarVbaValue(VbaValue value);

using VbaVariables = std::unordered_map<std::string, VbaValue>;
struct VbaModuleState {
    VbaVariables values;
    std::unordered_map<std::string,VbaVariables> procedureStatics;
    std::unordered_map<std::string,std::string> types;
    std::unordered_set<std::string> publicVariables;
    std::unordered_set<std::string> automaticObjects;
    std::unordered_set<std::string> fixedArrays;
    std::unordered_set<std::string> constants;
    std::unordered_set<std::string> procedures;
    bool procedureInventoryComplete{};
};
VbaValue coerceVbaModuleValue(const VbaValue& value,std::string_view type);
void validateAutomaticVbaObjectType(std::string_view type,VbaHost& host);
VbaValue materializeAutomaticVbaObject(VbaValue& value,std::string_view type,VbaHost& host);

struct VbaArrayElementReference {
    std::string root,elementType;
    std::size_t offset{};
    std::shared_ptr<const void> allocation;
};
struct VbaEvaluatedArgument {
    VbaValue value;
    std::optional<VbaArrayElementReference> arrayElement;
};
// Metadata belongs to this synchronous invocation; legacy callbacks can still
// read the string references through the implicit vector view.
struct VbaArgumentReferences {
    std::vector<std::string> names;
    std::vector<std::optional<VbaArrayElementReference>> arrayElements;
    VbaArgumentReferences() = default;
    VbaArgumentReferences(std::vector<std::string> values) : names(std::move(values)) {}
    VbaArgumentReferences(std::vector<std::string> values,std::vector<std::optional<VbaArrayElementReference>> elements)
        : names(std::move(values)),arrayElements(std::move(elements)) {}
    operator const std::vector<std::string>&() const { return names; }
    auto begin() const { return names.begin(); }
    auto end() const { return names.end(); }
    auto size() const { return names.size(); }
    bool empty() const { return names.empty(); }
    const auto& operator[](std::size_t index) const { return names[index]; }
    const auto& at(std::size_t index) const { return names.at(index); }
    const auto& front() const { return names.front(); }
    const auto& back() const { return names.back(); }
};
// Native procedure calls encode named bindings as @named:parameter:reference.
class VbaFunctionResolver {
    using Callback=std::function<VbaValue(std::string_view,std::vector<VbaValue>&,const VbaArgumentReferences&)>;
    Callback callback_;
public:
    std::function<std::optional<VbaArgumentSignature>(std::string_view)> argumentSignature;
    // Used only by a real procedure frame, after normal name resolution.
    std::function<std::optional<VbaValue>(std::string_view)> undeclaredIdentifier;
    std::function<VbaValue(std::string_view,const VbaValue&)> variableValue;
    std::function<std::optional<std::string>(std::string_view)> typedIdentifier;
    // Declaration metadata only: never evaluate/materialize a variable or call.
    std::function<std::optional<std::string>(std::string_view)> variableDeclaredType;
    VbaFunctionResolver()=default;
    VbaFunctionResolver(std::nullptr_t) {}
    template<class Function> requires (!std::is_same_v<std::remove_cvref_t<Function>,VbaFunctionResolver>
        && std::is_constructible_v<Callback,Function>)
    VbaFunctionResolver(Function&& callback):callback_(std::forward<Function>(callback)) {}
    explicit operator bool() const noexcept { return bool(callback_); }
    VbaValue operator()(std::string_view name,std::vector<VbaValue>& arguments,const VbaArgumentReferences& references) const {
        return callback_(name,arguments,references);
    }
};
VbaEvaluatedArgument evaluateVbaArgumentExpression(std::string_view expression,VbaHost& host,
    const VbaVariables& variables,const VbaFunctionResolver& resolver={},const VbaValue* withContext=nullptr,
    VbaCompareMode compareMode=VbaCompareMode::Binary,int arrayBase=0,bool objectContext=false);
std::vector<std::string> vbaConstructedClasses(std::string_view expression);
std::vector<std::string> vbaExpressionClassTypes(std::string_view expression);
bool validVbaExpression(std::string_view expression,bool withContext=false,const VbaFunctionResolver& bindings={});
bool vbaNeedsSingleBangBinding(std::string_view expression);
// Side-effect-free scalar expression, with no runtime variables or function calls.
VbaValue evaluateVbaClosedConstantExpression(std::string_view expression);
VbaValue evaluateVbaClosedDefaultExpression(std::string_view expression);
VbaValue evaluateVbaExpression(std::string_view expression, VbaHost& host,
                               const VbaVariables& variables, const VbaFunctionResolver& resolver = {},const VbaValue* withContext=nullptr,VbaCompareMode compareMode=VbaCompareMode::Binary,int arrayBase=0,bool statementContext=false);
VbaValue evaluateVbaObjectExpression(std::string_view expression,VbaHost& host,
                                    const VbaVariables& variables,const VbaFunctionResolver& resolver = {},const VbaValue* withContext=nullptr,VbaCompareMode compareMode=VbaCompareMode::Binary,int arrayBase=0);
VbaValue evaluateAccessExpression(std::string_view expression,VbaHost& host);
}
