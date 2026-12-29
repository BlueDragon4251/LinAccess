#pragma once
#include "vba_expression.hpp"
namespace linaccess {
// Gregorian ISO conversion and OLE Automation Date serials; locale parsing is not inferred.
VbaValue vbaDateValue(const VbaValue& value);
std::string vbaDateText(double serial);
// Compare valid Automation Date serials in chronological order.
int compareVbaDateSerials(double first,double second);
int vbaCalendarWeek(int year,int month,int day,int firstDay=1,int firstWeek=1);
VbaValue vbaCalendarFunction(std::string_view name,const std::vector<VbaValue>& arguments);
}
