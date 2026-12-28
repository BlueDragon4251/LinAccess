#pragma once
#include "vba_expression.hpp"
#include "native_field_defaults.hpp"
#include "access_query.hpp"
#include "vba_qt_value.hpp"
#include "vba_currency.hpp"
#include <QRegularExpression>
#include <QString>
#include <QStringList>
#include <cmath>
namespace linaccess {
// Bounded numeric field rules: comparisons joined by And/Or, or Between.
// No identifiers, subqueries, calls, locale-dependent numbers or implicit SQL.
inline QString nativeNumericValidationPredicate(QString rule,const QString& column,bool currency=false) {
    if(rule.isEmpty()) return {};
    if(rule.size()>2048 || rule.contains(QChar(0))) throw VbaRuntimeError(3251,"Native numeric ValidationRule exceeds the supported shape");
    const QString number=QStringLiteral(R"([+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?)");
    const auto literal=[currency](const QString& token) {
        if(currency) {
            static const QRegularExpression decimal(R"(^[+-]?(?:[0-9]+(?:\.[0-9]{0,4})?|\.[0-9]{1,4})$)");
            if(!decimal.match(token).hasMatch()) throw VbaRuntimeError(3251,"Currency ValidationRule requires decimal bounds with at most four places");
            return QString::number(currencyToRealStorage(convertCurrency(VbaValue::string(token.toStdString()))),'g',17);
        }
        bool valid=false;const auto value=token.toDouble(&valid);if(!valid || !std::isfinite(value)) throw VbaRuntimeError(3251,"ValidationRule numeric literal is not representable");return QString::number(value,'g',17);};
    const QRegularExpression between("^\\s*Between\\s+("+number+")\\s+And\\s+("+number+")\\s*$",QRegularExpression::CaseInsensitiveOption);
    const auto bounds=between.match(rule);if(bounds.hasMatch()) return "("+column+">="+literal(bounds.captured(1))+" AND "+column+"<="+literal(bounds.captured(2))+")";
    const QRegularExpression term("\\G\\s*(?:(>=|<=|<>|=|>|<)\\s*("+number+")|Between\\s+("+number+")\\s+And\\s+("+number+")|(Is\\s+Not\\s+Null|Is\\s+Null))\\s*(?:(And|Or)\\s+|$)",QRegularExpression::CaseInsensitiveOption);
    QStringList parts;qsizetype offset=0;int terms=0;bool connector=false;
    while(offset<rule.size()) {
        const auto match=term.match(rule,offset);if(!match.hasMatch() || match.capturedStart()!=offset || ++terms>16)throw VbaRuntimeError(3251,"Native ValidationRule requires numeric comparisons, Between or Is Null joined by And/Or");
        if(!match.captured(1).isEmpty())parts.append(column+match.captured(1)+literal(match.captured(2)));
        else if(!match.captured(3).isEmpty())parts.append("("+column+">="+literal(match.captured(3))+" AND "+column+"<="+literal(match.captured(4))+")");
        else parts.append("("+column+" "+match.captured(5).simplified().toUpper()+")");
        connector=!match.captured(6).isEmpty();if(connector)parts.append(match.captured(6).toUpper());offset=match.capturedEnd();
    }
    if(parts.isEmpty() || connector) throw VbaRuntimeError(3251,"Native ValidationRule comparison is incomplete");return "("+parts.join(' ')+")";
}
inline QString nativeDateValidationPredicate(QString rule,const QString& column) {
    if(rule.isEmpty()) return {};
    if(rule.size()>2048 || rule.contains(QChar(0))) throw VbaRuntimeError(3251,"Native Date ValidationRule exceeds the supported shape");
    const QString atom=QStringLiteral(R"((?:#[^#]+#|(?:Date|Now|Time)\s*\(\s*\)))");
    const auto value=[](QString token) {
        if(const auto clock=nativeDateDefaultSql(token)) return *clock;
        if(const auto literal=nativeDateLiteralSql(token)) return *literal;
        throw VbaRuntimeError(3251,"Date ValidationRule requires an ISO Date literal or Date/Now/Time clock");
    };
    const QRegularExpression between("^\\s*Between\\s+("+atom+")\\s+And\\s+("+atom+")\\s*$",QRegularExpression::CaseInsensitiveOption);
    const auto bounds=between.match(rule);if(bounds.hasMatch()) return "("+column+">="+value(bounds.captured(1))+" AND "+column+"<="+value(bounds.captured(2))+")";
    const QRegularExpression term("\\G\\s*(?:(>=|<=|<>|=|>|<)\\s*("+atom+")|Between\\s+("+atom+")\\s+And\\s+("+atom+")|(Is\\s+Not\\s+Null|Is\\s+Null))\\s*(?:(And|Or)\\s+|$)",QRegularExpression::CaseInsensitiveOption);
    QStringList parts;qsizetype offset=0;int terms=0;bool connector=false;
    while(offset<rule.size()) {
        const auto match=term.match(rule,offset);if(!match.hasMatch() || match.capturedStart()!=offset || ++terms>16)throw VbaRuntimeError(3251,"Native Date ValidationRule requires Date comparisons, Between or Is Null joined by And/Or");
        if(!match.captured(1).isEmpty())parts.append(column+match.captured(1)+value(match.captured(2)));
        else if(!match.captured(3).isEmpty())parts.append("("+column+">="+value(match.captured(3))+" AND "+column+"<="+value(match.captured(4))+")");
        else parts.append("("+column+" "+match.captured(5).simplified().toUpper()+")");
        connector=!match.captured(6).isEmpty();if(connector)parts.append(match.captured(6).toUpper());offset=match.capturedEnd();
    }
    if(parts.isEmpty() || connector) throw VbaRuntimeError(3251,"Native Date ValidationRule comparison is incomplete");return "("+parts.join(' ')+")";
}
// Field-level Text/Memo validation uses an implied operand, not arbitrary
// SQL or VBA. Every quoted literal is decoded and re-escaped. The same
// bounded Access wildcard implementation used by queries handles Like.
inline QString nativeTextValidationPredicate(QString rule,const QString& column) {
    if(rule.isEmpty())return {};
    if(rule.size()>2048 || rule.contains(QChar(0)) || !rule.isValidUtf16())
        throw VbaRuntimeError(3251,"Native text ValidationRule exceeds the supported shape");
    const QString quoted=QStringLiteral(R"lit((?:"(?:[^"]|"")*"|'(?:[^']|'')*'))lit");
    const auto decode=[](QString token) {
        const auto delimiter=token.front();QString value=token.mid(1,token.size()-2);
        value.replace(QString(2,delimiter),QString(delimiter));return value;
    };
    const auto quoteLiteral=[](QString value){return "'"+value.replace("'","''")+"'";};
    const QRegularExpression term("\\G\\s*(?:(Not\\s+Like|Like|<>|=)\\s*("+quoted+")|((?:Not\\s+)?In)\\s*\\(\\s*("+quoted+"(?:\\s*,\\s*"+quoted+")*)\\s*\\)|(Is\\s+Not\\s+Null|Is\\s+Null))\\s*(?:(And|Or)\\s+|$)",QRegularExpression::CaseInsensitiveOption);
    const QRegularExpression literalToken(quoted);
    QStringList parts;qsizetype offset=0;int terms=0;bool connector=false;
    const auto equal=[&](const QString& value){return "linaccess_jet_text_rule_equal("+column+","+quoteLiteral(value)+")";};
    while(offset<rule.size()) {
        const auto match=term.match(rule,offset);
        if(!match.hasMatch() || match.capturedStart()!=offset || ++terms>16)
            throw VbaRuntimeError(3251,"Text ValidationRule requires literal equality, Like, In or Is Null comparisons joined by And/Or");
        if(!match.captured(1).isEmpty()) {
            const auto operation=match.captured(1).simplified().toUpper();
            const auto value=decode(match.captured(2));
            if(operation=="LIKE" || operation=="NOT LIKE") {
                const auto pattern=accessLikePattern(value);
                const auto call="linaccess_jet_text_rule_like("+column+","+quoteLiteral(pattern)+")";
                parts.append(operation=="NOT LIKE" ? "(NOT "+call+")" : call);
            } else {
                const auto call=equal(value);parts.append(operation=="<>" ? "(NOT "+call+")" : call);
            }
        } else if(!match.captured(3).isEmpty()) {
            QStringList calls;auto literals=literalToken.globalMatch(match.captured(4));
            while(literals.hasNext()) {if(calls.size()>=16)throw VbaRuntimeError(3251,"Text ValidationRule list exceeds 16 values");calls.append(equal(decode(literals.next().captured())));}
            const auto expression="("+calls.join(" OR ")+")";
            parts.append(match.captured(3).simplified().compare("NOT IN",Qt::CaseInsensitive)==0 ? "(NOT "+expression+")" : expression);
        } else {
            parts.append("("+column+" "+match.captured(5).simplified().toUpper()+")");
        }
        connector=!match.captured(6).isEmpty();if(connector)parts.append(match.captured(6).toUpper());offset=match.capturedEnd();
    }
    if(parts.isEmpty() || connector)throw VbaRuntimeError(3251,"Text ValidationRule comparison is incomplete");
    // Access 2003 text field rules require explicit permission for Null.
    // Unknown (SQL NULL) is therefore not a successful field validation.
    return "COALESCE(("+parts.join(' ')+"),0)";
}
inline bool nativeFieldValidationAllowed(int type,bool canonicalDate) {
    return (type>=1 && type<=7) || (type==8 && canonicalDate) || type==10 || type==12;
}
inline QString nativeFieldValidationPredicate(int type,const QString& rule,const QString& column,bool strictNull=false) {
    if(type==10 || type==12)return nativeTextValidationPredicate(rule,column);
    const auto predicate=type==8 ? nativeDateValidationPredicate(rule,column) : nativeNumericValidationPredicate(rule,column,type==5);
    // Previous native projects explicitly retain their historical CHECK
    // shape. Newly authored numeric/date rules follow Access 2003: UNKNOWN
    // is not a successful field validation unless the rule accepts Null.
    return strictNull&&!predicate.isEmpty() ? "COALESCE(("+predicate+"),0)" : predicate;
}

}
