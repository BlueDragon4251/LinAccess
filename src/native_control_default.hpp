#pragma once
#include "vba_default_bindings.hpp"
#include "vba_calendar.hpp"
#include <QDateTime>
#include <QString>
#include <QRegularExpression>
#include <cmath>
#include <functional>
#include <optional>
namespace linaccess {
using NativeDefaultReferenceResolver=std::function<std::optional<VbaValue>(const QString&)>;
using NativeExternalDefaultReferenceResolver=std::function<std::optional<VbaValue>(const QString&,const QString&)>;
// These controls expose a single typed Value without evaluating arbitrary
// expressions or depending on multiple selection/child option state.
inline bool nativeScalarDefaultReferenceControl(const QString& type) {
    return type=="TextBox"||type=="CheckBox"||type=="ComboBox"||type=="OptionGroup";
}

inline VbaValue nativeControlDefaultLiteral(QString expression,const NativeDefaultReferenceResolver& resolve={},const QString& currentForm={},const NativeExternalDefaultReferenceResolver& external={}) {
    expression=expression.trimmed(); if(expression.startsWith('=')) expression=expression.mid(1).trimmed();
    if(expression.size()>255)throw VbaRuntimeError(5,"Default expression exceeds 255 characters");
    // Only explicit bracketed control names are substituted, never their
    // displayed text. The isolated evaluator receives typed scalar bindings,
    // with no live form, database, object or arbitrary function host.
    if(expression.contains('[')||expression.contains('!')) {
        QString translated;VbaVariables values;
        const auto word=[](QChar ch){return ch.isLetterOrNumber()||ch=='_';};
        const auto whitespace=[&](int& at){while(at<expression.size()&&expression.at(at).isSpace())++at;};
        const auto readName=[&](int& at)->QString{
            whitespace(at);
            if(at>=expression.size())throw VbaRuntimeError(3251,"Missing default control reference name");
            QString name;
            if(expression.at(at)=='['){
                const int end=expression.indexOf(']',at+1);
                if(end<0)throw VbaRuntimeError(3251,"Unclosed default reference name");
                name=expression.mid(at+1,end-at-1);at=end+1;
            }else{
                if(!expression.at(at).isLetter()&&expression.at(at)!='_')throw VbaRuntimeError(3251,"Invalid default reference identifier");
                const int start=at++;while(at<expression.size()&&word(expression.at(at)))++at;
                name=expression.mid(start,at-start);
            }
            if(name.isEmpty()||name.contains('[')||name.contains(QChar::Null)||name.contains('\n')||name.contains('\r'))
                throw VbaRuntimeError(3251,"Invalid default control reference");
            return name;
        };
        const auto bindValue=[&](const std::optional<VbaValue>& value){
            if(values.size()>=64||expression.contains("__la_default_ref_",Qt::CaseInsensitive))
                throw VbaRuntimeError(3251,"Unsupported default control reference");
            if(!value)throw VbaRuntimeError(3251,"Default reference control unavailable");
            const auto key="__la_default_ref_"+QString::number(int(values.size()));
            values.emplace(key.toStdString(),*value);translated+=key;
        };
        const auto bind=[&](const QString& name){bindValue(resolve?resolve(name):std::optional<VbaValue>{});};
        for(int i=0;i<expression.size();) {
            const auto ch=expression.at(i);
            if(ch=='"'||(ch=='#'&&(i==0||(!word(expression.at(i-1)))))) {
                const auto quote=ch;translated+=ch;++i;
                while(i<expression.size()){
                    const auto next=expression.at(i++);translated+=next;
                    if(next!=quote)continue;
                    if(quote=='"'&&i<expression.size()&&expression.at(i)=='"'){translated+=expression.at(i++);continue;}
                    break;
                }
                continue;
            }
            // Qualified Forms/Formulare references may use an explicitly
            // supplied external resolver. Substitution remains isolated:
            // no arbitrary object traversal, evaluation or live VBA host.
            if(i==0||!word(expression.at(i-1))) {
                int at=i;QString root;
                if(ch=='[') {
                    const int end=expression.indexOf(']',i+1);
                    if(end>=0){root=expression.mid(i+1,end-i-1);at=end+1;}
                } else if(ch.isLetter()||ch=='_') {
                    while(at<expression.size()&&word(expression.at(at)))++at;
                    root=expression.mid(i,at-i);
                }
                if(root.compare("Forms",Qt::CaseInsensitive)==0||root.compare("Formulare",Qt::CaseInsensitive)==0) {
                    whitespace(at);
                    if(at<expression.size()&&expression.at(at)=='!') {
                        ++at;const auto form=readName(at);whitespace(at);
                        if(currentForm.isEmpty()||at>=expression.size()||expression.at(at)!='!')
                            throw VbaRuntimeError(3251,"Default reference requires a form and control name");
                        ++at;const auto control=readName(at);
                        if(form.compare(currentForm,Qt::CaseInsensitive)==0)bind(control);
                        else bindValue(external?external(form,control):std::optional<VbaValue>{});
                        i=at;continue;
                    }
                }
            }
            if(ch=='['){bind(readName(i));continue;}
            translated+=ch;++i;
        }
        if(!values.empty())return evaluateVbaBoundDefaultExpression(translated.toUtf8().toStdString(),values);
    }
    if(expression.compare("Null",Qt::CaseInsensitive)==0) return {};
    if(expression.compare("True",Qt::CaseInsensitive)==0 || expression.compare("Yes",Qt::CaseInsensitive)==0) return linaccess::VbaValue::logical(true);
    if(expression.compare("False",Qt::CaseInsensitive)==0 || expression.compare("No",Qt::CaseInsensitive)==0) return linaccess::VbaValue::logical(false);
    static const QRegularExpression quoted(R"literal(^"(?:[^"]|"")*"$)literal");
    static const QRegularExpression number(R"(^[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?$)");
    if(quoted.match(expression).hasMatch()) return linaccess::VbaValue::string(expression.mid(1,expression.size()-2).replace("\"\"","\"").toUtf8().toStdString());
    if(number.match(expression).hasMatch()) {
        bool valid=false; const auto value=expression.toDouble(&valid);
        if(!valid || !std::isfinite(value)) throw linaccess::VbaRuntimeError(6,"Default numeric literal overflow");
        return linaccess::VbaValue::numeric(value);
    }
    // Evaluate only the closed, side-effect-free clock/calendar subset.
    // The expression itself remains persisted; sample at initialization.
    static const QRegularExpression clock(R"(^\s*(Date|Now|Time)\s*\(\s*\)$)",QRegularExpression::CaseInsensitiveOption);
    const auto clockMatch=clock.match(expression);
    if(clockMatch.hasMatch()){
        const auto token=clockMatch.captured(1).toCaseFolded();const auto now=QDateTime::currentDateTime();
        const auto canonical=token=="date"?now.date().toString(Qt::ISODate):token=="time"?now.time().toString("HH:mm:ss"):now.toString("yyyy-MM-dd HH:mm:ss");
        return vbaDateValue(VbaValue::string(canonical.toStdString()));
    }
    static const QRegularExpression calendar(R"(^(DateSerial|TimeSerial)\s*\(\s*([+-]?[0-9]{1,5})\s*,\s*([+-]?[0-9]{1,5})\s*,\s*([+-]?[0-9]{1,5})\s*\)$)",QRegularExpression::CaseInsensitiveOption);
    const auto calendarMatch=calendar.match(expression);
    if(calendarMatch.hasMatch()){
        std::vector<VbaValue> args;
        for(int i=2;i<=4;++i)args.emplace_back(VbaValue::longInteger(calendarMatch.captured(i).toInt()));
        return vbaCalendarFunction(calendarMatch.captured(1).toCaseFolded().toStdString(),args);
    }
    // Reuse the VBA constant scanner/isolated host. No form fields, user
    // functions, database access or other runtime services are available.
    return evaluateVbaClosedDefaultExpression(expression.toUtf8().toStdString());
}
}
