#pragma once
#include "vba_expression.hpp"
#include <string_view>
namespace linaccess {
// Bounded date/numeric formatting shared by SQL and Qt VBA hosts.
// ISO date/timestamp text and numeric OLE Automation days are accepted.
VbaValue formatAccessValue(const VbaValue& value,std::string_view mask,bool stringResult,int firstDay=1,int firstWeek=1);
VbaValue formatAccessNumericValue(const VbaValue& value,bool currency,const VbaNumericFormatOptions& options={});
VbaValue accessCalendarName(bool month,int number,bool abbreviated,int firstDay);
bool isAccessNumericText(std::string_view text);
}
