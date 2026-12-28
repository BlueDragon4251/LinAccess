#pragma once
#include "vba_expression.hpp"
namespace linaccess {
// Isolated scalar bindings for bounded native form default expressions.
VbaValue evaluateVbaTableDefaultExpression(std::string_view expression);
VbaValue evaluateVbaBoundDefaultExpression(std::string_view expression,const VbaVariables& values);
}
