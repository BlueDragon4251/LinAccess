#pragma once
#include "vba_expression.hpp"
#include "access_date_entry.hpp"
#include <QRegularExpression>
#include <QDate>
#include <QStringList>
#include <QLocale>
#include <algorithm>

namespace linaccess {
// Bounded Access 2003 Application.BuildCriteria lane. This builds a Jet
// predicate, not an arbitrary SQL expression evaluator. Reject grammar
// that lacks a tested interpretation rather than embedding user input as SQL.
inline VbaValue nativeBuildCriteria(const std::vector<VbaValue>& args) {
    if(args.size()!=3)throw VbaRuntimeError(450,"BuildCriteria requires Field, FieldType and Expression");
    for(const auto& arg:args) {
        if(arg.kind==VbaValue::Kind::Missing)throw VbaRuntimeError(450,"Missing BuildCriteria argument");
        if(arg.kind==VbaValue::Kind::Null)throw VbaRuntimeError(94,"Invalid Null BuildCriteria argument");
    }
    auto field=QString::fromStdString(coerceVbaModuleValue(args[0],"string").asText());
    const auto type=static_cast<int>(coerceVbaModuleValue(args[1],"integer").number);
    const auto expression=QString::fromStdString(coerceVbaModuleValue(args[2],"string").asText()).trimmed();
    if(field.isEmpty()||field.size()>64||!field.isValidUtf16()||field.contains(QChar::Null)||field.contains('\n')||field.contains('\r')||
       expression.isEmpty()||expression.size()>8192||!expression.isValidUtf16()||expression.contains(QChar::Null)||expression.contains('\r')||expression.contains('\n'))
        throw VbaRuntimeError(5,"Invalid BuildCriteria field or expression");
    if(type!=1&&type!=2&&type!=3&&type!=4&&type!=5&&type!=8&&type!=10)
        throw VbaRuntimeError(3251,"BuildCriteria field type is not implemented");
    field.replace(']',"]]");field='['+field+']';
    const auto quoted=[](QString text){text.replace("'","''");return "'"+text+"'";};
    const auto atom=[&](QString input) -> QString {
        input=input.trimmed();
        if(input.compare("Is Null",Qt::CaseInsensitive)==0)return field+" Is Null";
        if(input.compare("Is Not Null",Qt::CaseInsensitive)==0)return field+" Is Not Null";
        static const QRegularExpression opPattern(R"(^(<=|>=|<>|=|<|>|Not\s+Like\b|Like\b)\s*(.*)$)",QRegularExpression::CaseInsensitiveOption);
        const auto match=opPattern.match(input);auto op=match.hasMatch()?match.captured(1).simplified().toUpper():QString("=");
        auto operand=match.hasMatch()?match.captured(2).trimmed():input;
        if(operand.isEmpty())throw VbaRuntimeError(5,"Empty BuildCriteria comparison");
        QString value;
        if(type==10) {
            // Single quoted value or a bounded bare value; raw composite
            // text expressions need their own grammar and reference tests.
            const bool explicitQuoted=operand.front()=='\''||operand.front()=='"';
            if(explicitQuoted) {
                const auto mark=operand.front();if(operand.size()<2||operand.back()!=mark)throw VbaRuntimeError(5,"Unterminated BuildCriteria text");
                QString decoded;for(int i=1;i<operand.size()-1;++i) {
                    const auto ch=operand[i];if(ch==mark){if(i+1>=operand.size()-1||operand[i+1]!=mark)throw VbaRuntimeError(3251,"Composite BuildCriteria text is unsupported");++i;}
                    decoded+=ch;
                }operand=decoded;
            } else {
                static const QRegularExpression unsupported(R"(\b(?:and|or|between|is|in|not)\b|[;()=<>"\x00])",QRegularExpression::CaseInsensitiveOption);
                if(unsupported.match(operand).hasMatch())throw VbaRuntimeError(3251,"Composite BuildCriteria text is unsupported");
            }
            const bool pattern=std::any_of(operand.cbegin(),operand.cend(),[](QChar c){return QStringView(u"*?#[]").contains(c);});
            if(!match.hasMatch()&&!explicitQuoted&&pattern)op="LIKE";
            value=quoted(operand);
        } else {
            if(op=="LIKE"||op=="NOT LIKE")throw VbaRuntimeError(3251,"Non-text BuildCriteria wildcard is unsupported");
            if(type==8) {
                const bool explicitDate=operand.startsWith('#');if(explicitDate){if(operand.size()<3||!operand.endsWith('#'))throw VbaRuntimeError(5,"Invalid BuildCriteria Date literal");operand=operand.mid(1,operand.size()-2);}
                QDate date=QDate::fromString(operand,"yyyy-MM-dd");
                if(!date.isValid()&&explicitDate) {
                    static const QRegularExpression jetDate(R"(^([0-9]{1,2})/([0-9]{1,2})/([0-9]{4})$)");
                    const auto m=jetDate.match(operand);if(m.hasMatch())date=QDate(m.captured(3).toInt(),m.captured(1).toInt(),m.captured(2).toInt());
                }
                if(!date.isValid()&&!explicitDate) {
                    const QLocale locale;auto normalized=operand;
                    // Access 2003's documented numeric criteria permit
                    // hyphens even with a slash-based short-date display.
                    static const QRegularExpression regional(R"(^([0-9]{1,4})([./-])([0-9]{1,4})([./-])([0-9]{1,4})$)");
                    const auto match=regional.match(operand);const auto layout=numericShortDateLayout(locale);
                    if(match.hasMatch()&&layout&&match.captured(2)==match.captured(4))
                        normalized=QStringList{match.captured(1),match.captured(3),match.captured(5)}.join(layout->separator);
                    if(const auto local=numericShortDateEntry(normalized,locale))date=QDate::fromString(*local,Qt::ISODate);
                }
                if(!date.isValid()||date.year()<100||date.year()>9999)throw VbaRuntimeError(3251,"BuildCriteria requires a proven date input");
                value="#"+date.toString(Qt::ISODate)+"#";
            } else if(type==1) {
                if(op!="="&&op!="<>")throw VbaRuntimeError(3251,"Boolean ordered comparison is unsupported");
                if(operand.compare("True",Qt::CaseInsensitive)==0||operand=="-1")value="True";
                else if(operand.compare("False",Qt::CaseInsensitive)==0||operand=="0")value="False";
                else throw VbaRuntimeError(13,"BuildCriteria Boolean requires True or False");
            } else if(type==5) {
                static const QRegularExpression decimal(R"(^[+-]?[0-9]+(?:\.[0-9]{1,4})?$)");
                if(!decimal.match(operand).hasMatch())throw VbaRuntimeError(3251,"BuildCriteria Currency requires canonical exact decimal input");
                const auto amount=coerceVbaModuleValue(VbaValue::string(operand.toStdString()),"currency");
                value="CCur("+quoted(QString::fromStdString(amount.asText()))+")";
            } else {
                static const QRegularExpression integer(R"(^[+-]?[0-9]+$)");
                if(!integer.match(operand).hasMatch())throw VbaRuntimeError(3251,"BuildCriteria integer requires a canonical integer");
                bool ok=false;const auto n=operand.toLongLong(&ok);
                const auto min=type==2?0LL:type==3?-32768LL:-2147483648LL;const auto max=type==2?255LL:type==3?32767LL:2147483647LL;
                if(!ok||n<min||n>max)throw VbaRuntimeError(6,"BuildCriteria integer overflow");
                value=QString::number(n);
            }
        }
        return field+' '+op+' '+value;
    };
    QString result;
    if(type==10)result=atom(expression);
    else {
        // Bounded same-field conjunction/disjunction, preserving Jet's
        // normal AND-before-OR precedence. No raw expression evaluation.
        static const QRegularExpression conjunction(R"(\s+(And|Or)\s+)",QRegularExpression::CaseInsensitiveOption);
        auto terms=conjunction.globalMatch(expression);int start=0,count=0;
        while(terms.hasNext()) {const auto t=terms.next();if(++count>31)throw VbaRuntimeError(3251,"Too many BuildCriteria terms");result+=atom(expression.mid(start,t.capturedStart()-start))+" "+t.captured(1).toUpper()+" ";start=t.capturedEnd();}
        result+=atom(expression.mid(start));
    }
    if(result.size()>32768)throw VbaRuntimeError(3251,"BuildCriteria predicate is too large");
    return VbaValue::string(result.toStdString());
}
}
