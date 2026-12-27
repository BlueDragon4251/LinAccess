#pragma once
#include "access_catalog.hpp"
#include "vba_expression.hpp"
#include <functional>
namespace linaccess {
// Open a child for one verified complex key. The caller supplies the parent
// lifetime check. The child never changes its association after navigation.
VbaValue openReadOnlyAttachmentRecordset(const AccessAttachmentColumn& column,int key,
                                         std::function<void()> checkParent);
}
