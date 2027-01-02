#pragma once
#include "vba_expression.hpp"
#include <string_view>
namespace linaccess {
// Bounded date/numeric formatting shared by SQL and Qt VBA hosts.
// ISO date/timestamp text and numeric OLE Automation days are accepted.
VbaValue formatAccessValue(const VbaValue& value,std::string_view mask,bool stringResult,int firstDay=1,int firstWeek=1);
// Presentation-only explicit literal Null section, without changing the stored value.
std::optional<std::string> accessExplicitNullDisplay(std::string_view mask);
// Table field DecimalPlaces is presentation-only and only overrides named numeric formats.
VbaValue formatAccessTableNumber(const VbaValue& value,std::string_view mask,int decimalPlaces);
VbaValue formatAccessNumericValue(const VbaValue& value,bool currency,const VbaNumericFormatOptions& options={});
VbaValue accessCalendarName(bool month,int number,bool abbreviated,int firstDay);
std::string accessMappedCase(std::string_view text,bool upper);
bool isAccessNumericText(std::string_view text);
std::optional<double> accessLocalizedArithmeticNumber(std::string_view text);
std::optional<std::string> accessLocalizedExplicitNumber(std::string_view text);
std::optional<std::string> accessLocalizedExplicitDate(std::string_view text);
}
