#pragma once
#include "vba_expression.hpp"
#include "native_field_defaults.hpp"
#include "access_query.hpp"
#include "vba_qt_value.hpp"
#include "vba_currency.hpp"
#include "vba_decimal.hpp"
#include <QRegularExpression>
#include <QString>
#include <QStringList>
#include <cmath>
#include <optional>
namespace linaccess {
// Parse the small field-expression grammar without treating SQL or VBA
// as an executable input language. Preserve the existing generated shape
// for previously supported ungrouped expressions (schema rebuilds compare
// the physical CHECK). The leaf regex consumes whole literal/list/Between
// atoms, so parentheses and And/Or inside literals are not group tokens.
template<class Render>
inline QStringList nativeValidationTerms(const QString& rule,const QRegularExpression& leaf,Render render) {
    const QRegularExpression connector(R"(\G(And|Or)\b)",QRegularExpression::CaseInsensitiveOption);
    const QRegularExpression negate(R"(\GNot\s*(?=\())",QRegularExpression::CaseInsensitiveOption);
    QStringList parts;qsizetype offset=0;int depth=0,terms=0;bool operand=true;
    while(offset<rule.size()) {
        while(offset<rule.size()&&rule[offset].isSpace())++offset;
        if(offset==rule.size())break;
        if(operand) {
            if(rule[offset]=='(') {
                if(++depth>8)throw VbaRuntimeError(3251,"Native ValidationRule group nesting exceeds eight");
                parts.append("(");++offset;continue;
            }
            const auto negated=negate.match(rule,offset);
            if(negated.hasMatch()&&negated.capturedStart()==offset) {
                parts.append("NOT");offset=negated.capturedEnd();continue;
            }
            const auto match=leaf.match(rule,offset);
            if(!match.hasMatch()||match.capturedStart()!=offset||++terms>16)
                throw VbaRuntimeError(3251,"Native ValidationRule requires bounded field comparisons");
            parts.append(render(match));offset=match.capturedEnd();operand=false;
        } else if(rule[offset]==')') {
            if(depth<=0)throw VbaRuntimeError(3251,"Native ValidationRule group is unmatched");
            --depth;parts.append(")");++offset;
        } else {
            const auto match=connector.match(rule,offset);
            if(!match.hasMatch()||match.capturedStart()!=offset)throw VbaRuntimeError(3251,"Native ValidationRule connector unavailable");
            parts.append(match.captured(1).toUpper());offset=match.capturedEnd();operand=true;
        }
    }
    if(!terms||operand||depth)throw VbaRuntimeError(3251,"Native ValidationRule expression is incomplete");
    return parts;
}
template<class Literal>
inline QString nativeScalarValidationPredicate(const QString& rule,const QString& column,const QString& atom,Literal literal) {
    // Preserve the original compact single-Between CHECK expression exactly.
    const QRegularExpression between("^\\s*Between\\s+("+atom+")\\s+And\\s+("+atom+")\\s*$",QRegularExpression::CaseInsensitiveOption);
    const auto bounds=between.match(rule);
    if(bounds.hasMatch())return "("+column+">="+literal(bounds.captured(1))+" AND "+column+"<="+literal(bounds.captured(2))+")";
    const QRegularExpression term("\\G(?:(>=|<=|<>|=|>|<)\\s*("+atom+")|((?:Not\\s+)?Between)\\s+("+atom+")\\s+And\\s+("+atom+")|((?:Not\\s+)?In)\\s*\\(\\s*("+atom+"(?:\\s*,\\s*"+atom+")*)\\s*\\)|(Is\\s+Not\\s+Null|Is\\s+Null))(?=\\s*(?:And\\b|Or\\b|\\)|$))",QRegularExpression::CaseInsensitiveOption);
    const QRegularExpression literalToken(atom,QRegularExpression::CaseInsensitiveOption);
    const auto parts=nativeValidationTerms(rule,term,[&](const QRegularExpressionMatch& match)->QString {
        if(!match.captured(1).isEmpty())return column+match.captured(1)+literal(match.captured(2));
        if(!match.captured(3).isEmpty()) {
            const auto expression="("+column+">="+literal(match.captured(4))+" AND "+column+"<="+literal(match.captured(5))+")";
            return match.captured(3).simplified().compare("NOT BETWEEN",Qt::CaseInsensitive)==0?"(NOT "+expression+")":expression;
        }
        if(!match.captured(6).isEmpty()) {
            QStringList calls;auto literals=literalToken.globalMatch(match.captured(7));
            while(literals.hasNext()){if(calls.size()>=16)throw VbaRuntimeError(3251,"Native ValidationRule list exceeds 16 values");calls.append(column+"="+literal(literals.next().captured()));}
            const auto expression="("+calls.join(" OR ")+")";
            return match.captured(6).simplified().compare("NOT IN",Qt::CaseInsensitive)==0?"(NOT "+expression+")":expression;
        }
        return "("+column+" "+match.captured(8).simplified().toUpper()+")";
    });
    return "("+parts.join(' ')+")";
}
inline std::optional<QString> nativeBooleanValidationLiteral(const QString& token) {
    if(token.compare("True",Qt::CaseInsensitive)==0)return QString("-1");
    if(token.compare("False",Qt::CaseInsensitive)==0)return QString("0");
    return {};
}
inline QString nativeNumericValidationPredicate(QString rule,const QString& column,bool currency=false,bool boolean=false) {
    if(rule.isEmpty())return {};
    if(rule.size()>2048||rule.contains(QChar(0)))throw VbaRuntimeError(3251,"Native numeric ValidationRule exceeds the supported shape");
    const QString number=QStringLiteral(R"([+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?)");
    const auto literal=[currency,boolean](const QString& token) {
        if(boolean)if(const auto logical=nativeBooleanValidationLiteral(token))return *logical;
        if(currency) {
            static const QRegularExpression decimal(R"(^[+-]?(?:[0-9]+(?:\.[0-9]{0,4})?|\.[0-9]{1,4})$)");
            if(!decimal.match(token).hasMatch())throw VbaRuntimeError(3251,"Currency ValidationRule requires decimal bounds with at most four places");
            return QString::number(currencyToRealStorage(convertCurrency(VbaValue::string(token.toStdString()))),'g',17);
        }
        bool valid=false;const auto value=token.toDouble(&valid);if(!valid||!std::isfinite(value))throw VbaRuntimeError(3251,"ValidationRule numeric literal is not representable");return QString::number(value,'g',17);
    };
    // Owned native Boolean fields already enforce the canonical integer
    // storage -1/0. Keep old numeric rules' exact generated CHECK shape,
    // and add only the two actual VBA Boolean literals to this type.
    return nativeScalarValidationPredicate(rule,column,boolean?"(?:"+number+"|True|False)":number,literal);
}
inline QString nativeDateValidationPredicate(QString rule,const QString& column) {
    if(rule.isEmpty())return {};
    if(rule.size()>2048||rule.contains(QChar(0)))throw VbaRuntimeError(3251,"Native Date ValidationRule exceeds the supported shape");
    const QString atom=QStringLiteral(R"lit((?:#[^#]+#|(?:Date|Now)\s*\(\s*\)\s*[+-]\s*[0-9]{1,5}|(?:Date|Now|Time)\s*\(\s*\)|(?:DateSerial|TimeSerial)\s*\(\s*[+-]?[0-9]{1,5}\s*,\s*[+-]?[0-9]{1,5}\s*,\s*[+-]?[0-9]{1,5}\s*\)|DateAdd\s*\(\s*"(?:yyyy|q|m|y|d|ww|w|h|n|s)"\s*,\s*[+-]?[0-9]{1,5}\s*,\s*(?:Date|Now|Time)\s*\(\s*\)\s*\)))lit");
    const auto value=[](QString token) {
        if(const auto clock=nativeDateDefaultSql(token))return *clock;
        if(const auto literal=nativeDateLiteralSql(token))return *literal;
        throw VbaRuntimeError(3251,"Date ValidationRule requires a supported literal, clock, bounded offset or constant DateSerial/TimeSerial");
    };
    return nativeScalarValidationPredicate(rule,column,atom,value);
}
// Field-level Text/Memo validation uses an implied operand, not arbitrary
// SQL or VBA. Every quoted literal is decoded and re-escaped.
inline QString nativeTextValidationPredicate(QString rule,const QString& column) {
    if(rule.isEmpty())return {};
    if(rule.size()>2048||rule.contains(QChar(0))||!rule.isValidUtf16())throw VbaRuntimeError(3251,"Native text ValidationRule exceeds the supported shape");
    const QString quoted=QStringLiteral(R"lit((?:"(?:[^"]|"")*"|'(?:[^']|'')*'))lit");
    const auto decode=[](QString token) {
        const auto delimiter=token.front();QString value=token.mid(1,token.size()-2);
        value.replace(QString(2,delimiter),QString(delimiter));return value;
    };
    const auto quoteLiteral=[](QString value){return "'"+value.replace("'","''")+"'";};
    const QRegularExpression term("\\G(?:(Not\\s+Like|Like|<>|=)\\s*("+quoted+")|((?:Not\\s+)?In)\\s*\\(\\s*("+quoted+"(?:\\s*,\\s*"+quoted+")*)\\s*\\)|(Is\\s+Not\\s+Null|Is\\s+Null))(?=\\s*(?:And\\b|Or\\b|\\)|$))",QRegularExpression::CaseInsensitiveOption);
    const QRegularExpression literalToken(quoted);
    const auto equal=[&](const QString& value){return "linaccess_jet_text_rule_equal("+column+","+quoteLiteral(value)+")";};
    const auto parts=nativeValidationTerms(rule,term,[&](const QRegularExpressionMatch& match)->QString {
        if(!match.captured(1).isEmpty()) {
            const auto operation=match.captured(1).simplified().toUpper();const auto value=decode(match.captured(2));
            if(operation=="LIKE"||operation=="NOT LIKE") {
                const auto pattern=accessLikePattern(value);const auto call="linaccess_jet_text_rule_like("+column+","+quoteLiteral(pattern)+")";
                return operation=="NOT LIKE"?"(NOT "+call+")":call;
            }
            const auto call=equal(value);return operation=="<>"?"(NOT "+call+")":call;
        }
        if(!match.captured(3).isEmpty()) {
            QStringList calls;auto literals=literalToken.globalMatch(match.captured(4));
            while(literals.hasNext()){if(calls.size()>=16)throw VbaRuntimeError(3251,"Text ValidationRule list exceeds 16 values");calls.append(equal(decode(literals.next().captured())));}
            const auto expression="("+calls.join(" OR ")+")";
            return match.captured(3).simplified().compare("NOT IN",Qt::CaseInsensitive)==0?"(NOT "+expression+")":expression;
        }
        return "("+column+" "+match.captured(5).simplified().toUpper()+")";
    });
    // Preserve SQL NULL through the expression, including grouped NOT.
    // Only the final unknown result fails the field rule.
    return "COALESCE(("+parts.join(' ')+"),0)";
}
// Closed invariant Jet Decimal literal grammar. Normalize redundant
// zeroes first and bound the coefficient before DecimalLiteral, whose
// general VBA conversion can round an out-of-range value.
inline VbaValue exactNativeDecimalFixedPoint(const QString& value) {
    static const QRegularExpression fixed(R"(\A([+-]?)([0-9]+)(?:\.([0-9]+))?\z)");
    if(value.size()>512)throw VbaRuntimeError(6,"Decimal input exceeds its supported bound");
    const auto match=fixed.match(value);
    if(!match.hasMatch())throw VbaRuntimeError(13,"Decimal requires exact fixed-point text");
    auto whole=match.captured(2),fraction=match.captured(3);
    while(whole.size()>1&&whole.startsWith('0'))whole.remove(0,1);
    while(fraction.endsWith('0'))fraction.chop(1);
    if(fraction.size()>28||(whole=="0"?0:whole.size())+fraction.size()>28)
        throw VbaRuntimeError(6,"Decimal exceeds the exact Jet precision");
    return decimalLiteral((match.captured(1)+whole+(fraction.isEmpty()?QString{}:"."+fraction)).toStdString());
}
inline QString nativeDecimalValidationPredicate(const QString& rule,const QString& column) {
    if(rule.isEmpty())return {};
    if(rule.size()>2048||rule.contains(QChar(0)))throw VbaRuntimeError(3251,"Native Decimal ValidationRule exceeds the supported shape");
    const QString number=QStringLiteral(R"([+-]?[0-9]+(?:\.[0-9]+)?)");
    const auto literal=[](const QString& token) {
        const auto value=exactNativeDecimalFixedPoint(token);
        // Both the stored column and this generated literal are the
        // ordered 24-byte Decimal key. No binary floating conversion.
        return "linaccess_jet_rule_decimal_key('"+QString::fromStdString(value.asText())+"')";
    };
    return nativeScalarValidationPredicate(rule,column,number,literal);
}
inline bool nativeFieldValidationAllowed(int type,bool canonicalDate) {
    return (type>=1 && type<=7) || (type==8 && canonicalDate) || type==10 || type==12 || type==20;
}
inline QString nativeFieldValidationPredicate(int type,const QString& rule,const QString& column,bool strictNull=false) {
    if(type==10 || type==12)return nativeTextValidationPredicate(rule,column);
    const auto predicate=type==20 ? nativeDecimalValidationPredicate(rule,column) : type==8 ? nativeDateValidationPredicate(rule,column) : nativeNumericValidationPredicate(rule,column,type==5,type==1);
    // Previous native projects explicitly retain their historical CHECK
    // shape. Newly authored numeric/date rules follow Access 2003: UNKNOWN
    // is not a successful field validation unless the rule accepts Null.
    return strictNull&&!predicate.isEmpty() ? "COALESCE(("+predicate+"),0)" : predicate;
}

}
