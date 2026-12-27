#pragma once
#include "access_form_preview.hpp"

namespace linaccess {
struct NativeDocumentParameterPrompt {
    bool cancelled{};
    std::optional<NativeDocumentParameters> parameters;
};
// Manual, visible UI only. Validate the caller's document/draft revision
// and the resolved SQL again after the modal before any document is created.
NativeDocumentParameterPrompt promptNativeDocumentParameters(QSqlDatabase database,const QString& source,QWidget* owner,const std::function<void()>& guard,bool nativeEditableQuery=false);
void verifyNativeDocumentParameters(QSqlDatabase database,const QString& source,const std::optional<NativeDocumentParameters>& parameters,bool nativeEditableQuery=false);
}
