#pragma once
#include "vba_expression.hpp"
#include "vba_qt_value.hpp"
#include <QRegularExpression>
#include <QMap>
#include <QStringList>
#include <QVariant>

namespace linaccess {
// A running expression reads only the sorted source row. Looking up controls
// here could reuse another row's displayed value or a partially built prefix.
class RunningSumRow final : public VbaHost {
public:
    RunningSumRow(const QStringList& columns,const QMap<QString,QString>& types,const QVariantList& row)
        : columns_(columns),types_(types),row_(row) {}
    VbaValue expressionValue(std::string_view name,bool reference) override {
        if(reference) unsupported();
        const auto key=QString::fromUtf8(name.data(),name.size()).toCaseFolded();
        int column=-1;
        for(int i=0;i<columns_.size();++i) if(columns_[i].toCaseFolded()==key) {
            if(column>=0) unsupported();
            column=i;
        }
        if(column<0 || column>=row_.size()) unsupported();
        return qtFieldValue(row_[column],types_.value(key));
    }
    std::optional<std::string> field(std::string_view) override { unsupported(); }
    void setField(std::string_view,std::optional<std::string>) override { unsupported(); }
    void message(std::string_view) override { unsupported(); }
    void saveRecord() override { unsupported(); }
private:
    [[noreturn]] static void unsupported() {
        throw VbaRuntimeError(3251,"RunningSum requires unambiguous scalar source fields");
    }
    const QStringList& columns_;
    const QMap<QString,QString>& types_;
    const QVariantList& row_;
};

inline bool checkedRunningExpression(const QString& source) {
    if(source=="1")return true;
    static const QRegularExpression allowed(R"(\A(?:\[[^\[\]]+\]|(?:CCur|Nz)(?=\s*\()|[\s0-9+*,()-])+\z)",QRegularExpression::CaseInsensitiveOption);
    return source.size()<=512 && source.contains('[') && allowed.match(source).hasMatch();
}
inline VbaValue evaluateRunningExpression(const QString& source,const QStringList& columns,const QMap<QString,QString>& types,const QVariantList& row) {
    if(!checkedRunningExpression(source))throw VbaRuntimeError(3251,"Unsupported running sum expression");
    RunningSumRow host(columns,types,row);return evaluateAccessExpression(source.toUtf8().toStdString(),host);
}
}
