#include <QJsonArray>
#include <QThread>
#include "artifact_execution_observer.hpp"
#include "access_query.hpp"
#include "native_joined_query.hpp"
#include "native_physical_table_filter.hpp"
#include "native_sql_class_like.hpp"
#include "access_autonumber.hpp"
#include "access_table_import.hpp"
#include <functional>
#include <algorithm>
#include "vba_qt_value.hpp"
#include "native_schema_editor.hpp"
#include "vba_currency.hpp"
#include "jet_sql_functions.hpp"
#include "sqlite_execution.hpp"
#include <QSqlError>
#include <QSqlRecord>
#include <QSqlIndex>
#include "vba_runtime.hpp"
#include "vba_source_codec.hpp"
#include <QSqlQuery>
#include <QSqlDriver>
#include <QSqlResult>
#include <QScopeGuard>
#include <sqlite3.h>
#include <QLibrary>
struct sqlite3;
struct sqlite3_stmt;
#include <QJsonDocument>
#include <QJsonObject>
#include <QCryptographicHash>
#include <QSet>
#include <QDateTime>
#include <cmath>
#include <limits>

namespace linaccess {
namespace {
struct Token { enum Kind { Word, Identifier, String, Other } kind; QString value; bool dateLiteral{}; bool likeParameter{}; };
static bool relationNameToken(const Token& token) {
    return token.kind==Token::Word || token.kind==Token::Identifier
        || (token.kind==Token::String && !token.dateLiteral);
}
// SQLite accepts quoted strings as relation names in these positions. Classify
// them before both Jet binding and native SQL emission. Keep literals in
// projections, VALUES, expressions and function argument lists untouched.
static void normalizeRelationNames(QVector<Token>& tokens) {
    QSet<int> lists;
    int depth=0;
    for(qsizetype i=0;i+1<tokens.size();++i) {
        const auto& token=tokens[i];
        if(token.kind==Token::Other && token.value=="(") { ++depth; continue; }
        if(token.kind==Token::Other && token.value==")") { lists.remove(depth--); continue; }
        const auto key=token.kind==Token::Word ? token.value.toCaseFolded() : QString{};
        static const QSet<QString> ends{"on","where","group","having","order","limit","set","values","union","intersect","except"};
        if(ends.contains(key) || (token.kind==Token::Other && token.value==";")) lists.remove(depth);
        if(key=="from") lists.insert(depth);
        if(key!="from" && key!="join" && key!="update" && key!="into"
            && !(lists.contains(depth) && token.kind==Token::Other && token.value==",")) continue;
        auto at=i+1;
        while(at<tokens.size() && tokens[at].kind==Token::Other && tokens[at].value=="(") ++at;
        if(at>=tokens.size()) continue;
        if(tokens[at].kind==Token::String && relationNameToken(tokens[at])) tokens[at].kind=Token::Identifier;
        if(at+2<tokens.size() && tokens[at+1].kind==Token::Other && tokens[at+1].value=="."
            && tokens[at+2].kind==Token::String && relationNameToken(tokens[at+2])) tokens[at+2].kind=Token::Identifier;
    }
}
QString renderJetTokens(const QVector<Token>& tokens);
QString nativeScalarSqlName(const QString& source) {
    const auto name=source.toCaseFolded();
    if(name=="format$") return "linaccess_jet_format_string";
    static const QMap<QString,QString> strings{{"cstr","cstr"},{"str","str"},{"str$","str"},{"left","left"},{"left$","left_string"},{"right","right"},{"right$","right_string"},{"mid","mid"},{"mid$","mid_string"},{"replace","replace"},{"instr","instr"},{"strcomp","strcomp"},{"trim","trim"},{"trim$","trim_string"},{"ltrim","ltrim"},{"ltrim$","ltrim_string"},{"rtrim","rtrim"},{"rtrim$","rtrim_string"},{"lcase","lcase"},{"lcase$","lcase_string"},{"ucase","ucase"},{"ucase$","ucase_string"},{"strreverse","strreverse"},{"strconv","strconv"},{"instrrev","instrrev"}};
    static const QMap<QString,QString> characterAliases{{"hex$","linaccess_jet_hex_string"},{"oct$","linaccess_jet_oct_string"},{"space$","linaccess_jet_space_string"},{"string$","linaccess_jet_string_string"},{"chr$","linaccess_jet_chr_string"},{"chrw$","linaccess_jet_chrw_string"}};
    if(characterAliases.contains(name)) return characterAliases.value(name);
    if(strings.contains(name)) return "linaccess_jet_"+strings.value(name);
    static const QSet<QString> names{"nz","isnull","isempty","iserror","isnumeric","vartype","typename","int","fix","sgn","pv","nper","rate","sln","syd","ddb","fv","pmt","ipmt","ppmt","partition","filelen","filedatetime","curdir","lenb","sqr","exp","log","sin","cos","tan","atn","lcase","ucase","datevalue","timevalue","dateadd","dateserial","timeserial","cdate","cvdate","cvar","cdec","datepart","choose","switch","val","hex","oct","space","string","asc","ascw","chr","chrw","instrrev","strreverse","datediff","year","month","day","hour","minute","second","monthname","weekdayname","weekday","format","formatnumber","formatcurrency","formatpercent","formatdatetime","len","rgb","qbcolor","round","ccur","cstr","cbool","cbyte","cint","clng","csng","cdbl","iif","first","last","var","stdev","varp","stdevp"};
    return names.contains(name) ? "linaccess_jet_"+name : QString{};
}

void require(bool value, const char* reason) { if (!value) throw VbaRuntimeError(3085, reason); }
QString canonicalDate(const QString& input, bool literalDate = false) {
    const QStringList formats = literalDate
        ? QStringList{"M/d/yyyy H:mm:ss","M/d/yyyy H:mm","M/d/yyyy h:mm:ss AP","yyyy-MM-dd HH:mm:ss","yyyy-MM-dd" ,"M/d/yyyy"}
        : QStringList{"yyyy-MM-dd HH:mm:ss","yyyy-MM-dd"};
    for (const auto& format : formats) {
        const auto date = QDateTime::fromString(input.trimmed(),format);
        if (date.isValid() && date.date().year() >= 100)
            return date.toString("yyyy-MM-dd HH:mm:ss");
    }
    throw VbaRuntimeError(13,"Jet SQL: unambiguous four-digit-year date required");
}
QString literal(QString value) { return '\'' + value.replace('\'', "''") + '\''; }
QString identifier(QString value) { return '"' + value.replace('"', "\"\"") + '"'; }
QVector<Token> tokenize(const QString& sql,bool nativeIdentifiers=false,bool expandDerived=false,QVector<qsizetype>* offsets=nullptr) {
    QVector<Token> result;
    if(offsets) offsets->clear();
    for (qsizetype i = 0; i < sql.size();) {
        const auto offset=i,previous=result.size();
        const auto track=qScopeGuard([&]{if(offsets) for(auto n=previous;n<result.size();++n) offsets->append(offset);});
        const auto ch = sql[i];
        if (ch.isSpace()) { ++i; continue; }
        if (ch == '-' && i + 1 < sql.size() && sql[i + 1] == '-') {
            while (i < sql.size() && sql[i] != '\n') ++i;
            continue;
        }
        if (ch == '/' && i + 1 < sql.size() && sql[i + 1] == '*') {
            const auto end = sql.indexOf("*/",i+2);
            require(end >= 0,"Jet SQL: unterminated comment"); i = end + 2; continue;
        }
        if (ch == '#') {
            const auto end = sql.indexOf('#',i+1);
            require(end >= 0,"Jet SQL: unterminated date literal");
            result.append({Token::String,canonicalDate(sql.mid(i+1,end-i-1),true),true});
            i = end + 1; continue;
        }
        if (nativeIdentifiers && ch==':') {
            const auto start=i++;
            while (i<sql.size() && (sql[i].isLetterOrNumber() || sql[i]=='_')) ++i;
            result.append({Token::Other,sql.mid(start,i-start)}); continue;
        }
        if (ch == '\'' || ch == '"' || ch == '[') {
            if (ch=='[') {
                auto begin=i+1;
                while (begin<sql.size() && sql[begin].isSpace()) ++begin;
                if (sql.mid(begin,6).compare("SELECT",Qt::CaseInsensitive)==0
                    && begin+6<sql.size() && sql[begin+6].isSpace()) {
                    // Jet exports derived tables as [SELECT ...]. AS alias.
                    // Nested identifier brackets belong to the inner query.
                    int depth=1; auto end=i+1; QChar quote;
                    for (;end<sql.size();++end) {
                        const auto current=sql[end];
                        if (!quote.isNull()) {
                            if (current==quote) {
                                if (end+1<sql.size() && sql[end+1]==quote) ++end;
                                else quote={};
                            }
                        } else if (current=='\'' || current=='"') quote=current;
                        else if (current=='[') ++depth;
                        else if (current==']' && --depth==0) break;
                    }
                    auto dot=end+1;
                    while (dot<sql.size() && sql[dot].isSpace()) ++dot;
                    auto as=dot+1;
                    while (as<sql.size() && sql[as].isSpace()) ++as;
                    if (depth==0 && dot<sql.size() && sql[dot]=='.'
                        && sql.mid(as,2).compare("AS",Qt::CaseInsensitive)==0
                        && as+2<sql.size() && sql[as+2].isSpace()) {
                        static thread_local int nesting=0;
                        require(nesting<16,"Jet SQL: bracketed subquery nesting limit");
                        struct Guard { int& depth; explicit Guard(int& value):depth(value) { ++depth; } ~Guard() { --depth; } } guard(nesting);
                        if(expandDerived) {
                            result.append({Token::Other,"("});
                            result+=tokenize(sql.mid(i+1,end-i-1),false,true);
                            result.append({Token::Other,")"});
                            i=dot+1;
                            continue;
                        }
                        const auto inner=compileAccessQuery(sql.mid(i+1,end-i-1));
                        require(inner.parameters.empty() && inner.topLimit==0,"Jet SQL: bracketed subquery parameter/TOP materialization unsupported");
                        require(inner.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive),"Jet SQL: bracketed subquery requires SELECT");
                        result.append({Token::Other,"("+inner.sql+")"});
                        i=dot+1;
                        continue;
                    }
                }
            }
            const auto close = ch == '[' ? QChar(']') : ch;
            QString value; bool closed = false; ++i;
            while (i < sql.size()) {
                if (sql[i] == close) {
                    ++i;
                    if (i < sql.size() && sql[i] == close) { value += close; ++i; }
                    else { closed = true; break; }
                } else value += sql[i++];
            }
            require(closed, "Jet SQL: unterminated string or identifier");
            result.append({ch == '[' || (nativeIdentifiers && ch=='"') ? Token::Identifier : Token::String, value});
        } else if (ch.isLetter() || ch == '_') {
            const auto start = i++;
            while (i < sql.size() && (sql[i].isLetterOrNumber() || sql[i] == '_')) ++i;
            if (i<sql.size() && sql[i]=='$') ++i;
            result.append({Token::Word,sql.mid(start,i-start)});
        } else if (ch.isDigit() || (ch=='.' && i+1<sql.size() && sql[i+1].isDigit())) {
            // Access 2003 may export unbracketed names such as 3_tbl_Rezepte
            // and 33_tbl_ZutatenRezept. Recognize this unambiguous contiguous
            // digit-underscore-letter form before numeric lexing. Quote it
            // as an identifier, not as a numeric token plus an alias.
            // Decimal/scientific literals and native SQLite numeric syntax
            // retain the existing tokenization.
            if(!nativeIdentifiers && ch.isDigit()) {
                auto split=i;
                while(split<sql.size()&&sql[split].isDigit())++split;
                if(split+1<sql.size()&&sql[split]=='_'&&sql[split+1].isLetter()) {
                    auto end=split+2;
                    while(end<sql.size()&&(sql[end].isLetterOrNumber()||sql[end]=='_'))++end;
                    result.append({Token::Identifier,sql.mid(i,end-i)});i=end;continue;
                }
            }
            const auto start = i++;
            while (i < sql.size() && (sql[i].isDigit() || sql[i] == '.')) ++i;
            if (i < sql.size() && (sql[i] == 'e' || sql[i] == 'E')) {
                ++i; if (i < sql.size() && (sql[i] == '+' || sql[i] == '-')) ++i;
                while (i < sql.size() && sql[i].isDigit()) ++i;
            }
            result.append({Token::Other,sql.mid(start,i-start)});
        } else {
            QString op(ch); ++i;
            if (i < sql.size() && ((ch == '<' && (sql[i] == '>' || sql[i] == '=')) || (ch == '>' && sql[i] == '='))) op += sql[i++];
            result.append({Token::Other,op});
        }
    }
    if(!nativeIdentifiers) normalizeRelationNames(result);
    return result;
}
// Wrap concatenation operands before SQL emission. Arithmetic stays inside each
// operand; comparison, Boolean and clause boundaries remain outside. Parentheses
// are scanned structurally, including nested function arguments and subqueries.
bool symbol(const Token& token,const char* value) { return token.kind==Token::Other && token.value==value; }
bool expressionBoundary(const QVector<Token>& tokens,qsizetype index) {
    const auto& token=tokens[index];
    if (token.kind==Token::Other) {
        static const QSet<QString> symbols{",",";","&","=","<",">","<=",">=","<>"};
        return symbols.contains(token.value);
    }
    if (token.kind!=Token::Word) return false;
    // Reserved words used as function names are atomic with their arguments.
    if ((token.value.compare("Left",Qt::CaseInsensitive)==0 || token.value.compare("Right",Qt::CaseInsensitive)==0)
        && index+1<tokens.size() && symbol(tokens[index+1],"(")) return false;
    static const QSet<QString> words{"select","from","where","group","order","having","by","as","on",
        "join","left","right","inner","outer","full","cross","union","except","intersect","limit","offset",
        "when","then","else","end","case","set","values","into","update","delete","insert","top","distinct",
        "distinctrow","parameters","pivot","transform","asc","desc","and","or","xor","eqv","imp","not","is","like","in","between"};
    return words.contains(token.value.toCaseFolded());
}
// Fixed headings have stable projection metadata. Extrema preserve a proven
// physical input type; numeric statistics return Double, and crosstabs reuse
// the existing checked exact Currency accumulator for money sums.
struct FixedCrosstab {int rowHeadings{},pivotHeadings{};QString type,table,alias,argument;bool extrema{},statistics{},summation{};};
const QSet<QString> fixedCrosstabSumInputs{"REAL","DOUBLE","CURRENCY_REAL","CURRENCY_TICKS"};
FixedCrosstab expandFixedCrosstab(QVector<Token>& tokens,qsizetype start,const QMap<QString,QString>& fields={}) {
    const auto word=[&](qsizetype i,const char* value) {return i>=0 && i<tokens.size() && tokens[i].kind==Token::Word && tokens[i].value.compare(value,Qt::CaseInsensitive)==0;};
    if(!word(start,"TRANSFORM")) return {};
    const auto fail=[] {throw VbaRuntimeError(3251,"Jet SQL: supported crosstabs require Count, typed aggregates, simple row fields and fixed literal headings");};
    const auto field=[](const QVector<Token>& part) {
        const auto name=[](const Token& token) {return token.kind==Token::Word || token.kind==Token::Identifier;};
        return (part.size()==1 && name(part[0])) || (part.size()==3 && name(part[0]) && symbol(part[1],".") && name(part[2]));
    };
    while(!tokens.isEmpty() && symbol(tokens.back(),";")) tokens.removeLast();
    qsizetype select=-1,from=-1,group=-1,pivot=-1;int depth=0;
    for(qsizetype i=start+1;i<tokens.size();++i) {
        if(symbol(tokens[i],"(")) ++depth;
        else if(symbol(tokens[i],")")) {if(--depth<0) fail();}
        if(word(i,"SELECT")) {if(depth || select>=0) fail();select=i;}
        if(word(i,"UNION") || word(i,"JOIN") || word(i,"INTO") || symbol(tokens[i],";")) fail();
        if(depth) continue;
        if(word(i,"FROM")) {if(from>=0) fail();from=i;}
        if(word(i,"GROUP") && word(i+1,"BY")) {if(group>=0) fail();group=i;}
        if(word(i,"PIVOT")) {if(pivot>=0) fail();pivot=i;}
    }
    if(depth || select<=start+4 || from<=select+1 || group<=from+1 || pivot<=group+2) fail();
    auto aggregate=tokens.mid(start+1,select-start-1);
    if(aggregate.size()>=2 && aggregate[aggregate.size()-2].kind==Token::Word && aggregate[aggregate.size()-2].value.compare("AS",Qt::CaseInsensitive)==0) {
        if(aggregate.back().kind!=Token::Word && aggregate.back().kind!=Token::Identifier) fail();aggregate.resize(aggregate.size()-2);
    }
    if(aggregate.size()<4 || aggregate[0].kind!=Token::Word || !QSet<QString>{"count","min","max","sum","avg","var","stdev","varp","stdevp","first","last"}.contains(aggregate[0].value.toCaseFolded()) || !symbol(aggregate[1],"(") || !symbol(aggregate.back(),")")) fail();
    const auto argument=aggregate.mid(2,aggregate.size()-3);
    const auto function=aggregate[0].value.toCaseFolded();const bool extrema=function!="count";
    const bool star=argument.size()==1 && symbol(argument[0],"*");if((star && extrema) || (!star && !field(argument))) fail();
    QString key;for(const auto& token:argument) key+=token.value.toCaseFolded();
    const bool statistics=QSet<QString>{"avg","var","stdev","varp","stdevp"}.contains(function);
    const auto inputType=extrema ? fields.value(key) : QString("INTEGER4");
    if(statistics && !inputType.isEmpty() && !QSet<QString>{"REAL","DOUBLE","SINGLE_REAL","INTEGER1","INTEGER2","INTEGER4"}.contains(inputType)) fail();
    const bool summation=function=="sum";
    if(summation && !inputType.isEmpty() && !fixedCrosstabSumInputs.contains(inputType)) fail();
    const bool currencySum=summation && (inputType=="CURRENCY_REAL" || inputType=="CURRENCY_TICKS");
    const bool tickSum=currencySum && inputType=="CURRENCY_TICKS";
    const auto valueType=statistics || (summation && !currencySum) ? QString("DOUBLE") : inputType;
    const auto aggregateFunction=tickSum ? QString("linaccess_jet_currency_sum_ticks")
        : currencySum ? QString("linaccess_jet_currency_sum") : function;
    const bool selector=function=="first" || function=="last";
    QVector<QVector<Token>> rowFields;QSet<QString> outputNames;
    qsizetype first=select+1;
    for(qsizetype i=first;i<=from;++i) if(i==from || symbol(tokens[i],",")) {
        auto part=tokens.mid(first,i-first);auto source=part;QString label;
        if(source.size()>=2 && source[source.size()-2].kind==Token::Word && source[source.size()-2].value.compare("AS",Qt::CaseInsensitive)==0) {
            if(source.back().kind!=Token::Word && source.back().kind!=Token::Identifier) fail();label=source.back().value;source.resize(source.size()-2);
        }
        if(!field(source)) fail();if(label.isEmpty()) label=source.back().value;
        if(label.isEmpty() || label.size()>64 || label.contains(QChar(0)) || !label.isValidUtf16() || outputNames.contains(label.toCaseFolded())) fail();outputNames.insert(label.toCaseFolded());rowFields.push_back(source);first=i+1;
    }
    // A single physical/saved source with optional alias; no implicit joins.
    qsizetype sourceEnd=from+1;while(sourceEnd<group && !word(sourceEnd,"WHERE")) ++sourceEnd;
    const auto source=tokens.mid(from+1,sourceEnd-from-1);
    if(!field(source.mid(0,1)) || (source.size()!=1 && source.size()!=2 && !(source.size()==3 && source[1].kind==Token::Word && source[1].value.compare("AS",Qt::CaseInsensitive)==0))) fail();
    for(const auto& token:source) if(token.kind!=Token::Word && token.kind!=Token::Identifier) fail();
    qsizetype groupEnd=group+2;while(groupEnd<pivot && !word(groupEnd,"HAVING") && !word(groupEnd,"ORDER")) ++groupEnd;
    QVector<QVector<Token>> grouped;first=group+2;
    for(qsizetype i=first;i<=groupEnd;++i) if(i==groupEnd || symbol(tokens[i],",")) {const auto part=tokens.mid(first,i-first);if(!field(part)) fail();grouped.push_back(part);first=i+1;}
    if(grouped.size()!=rowFields.size()) fail();
    for(int i=0;i<grouped.size();++i) {
        if(grouped[i].size()!=rowFields[i].size()) fail();
        for(int token=0;token<grouped[i].size();++token) if(grouped[i][token].value.compare(rowFields[i][token].value,Qt::CaseInsensitive)!=0) fail();
    }
    qsizetype in=pivot+1;while(in<tokens.size() && !word(in,"IN")) ++in;
    const auto pivotField=tokens.mid(pivot+1,in-pivot-1);
    const bool calendar=pivotField.size()>=4 && pivotField.front().kind==Token::Word && QSet<QString>{"year","month","day"}.contains(pivotField.front().value.toCaseFolded())
        && symbol(pivotField[1],"(") && symbol(pivotField.back(),")") && field(pivotField.mid(2,pivotField.size()-3));
    if((!field(pivotField) && !calendar) || in+3>=tokens.size() || !symbol(tokens[in+1],"(") || !symbol(tokens.back(),")")) fail();
    struct Heading {QString label;Token literal;};QVector<Heading> headings;
    qsizetype at=in+2;
    while(at<tokens.size()-1) {
        const auto token=tokens[at++];Heading heading;
        if(token.kind==Token::String) heading={token.value,token};
        else {
            bool negative=false;auto number=token;
            if(symbol(number,"-") || symbol(number,"+")) {negative=symbol(number,"-");if(at>=tokens.size()-1) fail();number=tokens[at++];}
            bool valid=false;const auto digits=number.kind==Token::Other ? number.value.toLongLong(&valid) : 0;
            if(!valid || digits<0 || digits>2147483648LL) fail();
            const auto value=negative ? -digits : digits;if(value<std::numeric_limits<qint32>::min() || value>std::numeric_limits<qint32>::max()) fail();
            heading={QString::number(value),{Token::Other,QString::number(value)}};
        }
        if(heading.label.isEmpty() || heading.label.size()>64 || heading.label.contains(QChar(0)) || !heading.label.isValidUtf16() || outputNames.contains(heading.label.toCaseFolded())) fail();
        outputNames.insert(heading.label.toCaseFolded());headings.push_back(heading);
        if(at==tokens.size()-1) break;
        if(!symbol(tokens[at++],",") || at>=tokens.size()-1) fail();
    }
    if(headings.isEmpty() || headings.size()+rowFields.size()>255) fail();
    auto output=tokens.mid(0,start);output.append({Token::Word,"SELECT"});output+=tokens.mid(select+1,from-select-1);
    for(const auto& heading:headings) {
        output.append({Token::Other,","});output.append({Token::Word,aggregateFunction});output.append({Token::Other,"("});
        if(!selector) {output.append({Token::Word,"CASE"});output.append({Token::Word,"WHEN"});output+=pivotField;output.append({Token::Other,"="});output.append(heading.literal);output.append({Token::Word,"THEN"});}
        if(star) output.append({Token::Other,"1"});
        else if(extrema && !inputType.isEmpty() && !tickSum) {
            output.append({Token::Word,inputType=="CURRENCY_REAL" ? "linaccess_jet_currency_store" : "linaccess_jet_field_store"});output.append({Token::Other,"("});
            if(inputType!="CURRENCY_REAL") {output.append({Token::String,inputType});output.append({Token::Other,","});}
            output+=argument;output.append({Token::Other,")"});
        } else output+=argument;
        if(!selector) {output.append({Token::Word,"ELSE"});output.append({Token::Word,"NULL"});output.append({Token::Word,"END"});}
        output.append({Token::Other,")"});
        if(selector) {output.append({Token::Word,"FILTER"});output.append({Token::Other,"("});output.append({Token::Word,"WHERE"});output+=pivotField;output.append({Token::Other,"="});output.append(heading.literal);output.append({Token::Other,")"});}
        output.append({Token::Word,"AS"});output.append({Token::Identifier,heading.label});
    }
    output+=tokens.mid(from,pivot-from);tokens=std::move(output);
    return {static_cast<int>(rowFields.size()),static_cast<int>(headings.size()),valueType,source.front().value,source.size()>1 ? source.back().value : QString{},key,extrema,statistics,summation};
}
qsizetype operandEnd(const QVector<Token>& tokens,qsizetype start) {
    int depth=0;
    auto end=start;
    while (end<tokens.size()) {
        if (symbol(tokens[end],"(")) ++depth;
        else if (symbol(tokens[end],")")) { if (depth==0) break; --depth; }
        else if (depth==0 && expressionBoundary(tokens,end)) break;
        ++end;
    }
    return end;
}
void replaceTokens(QVector<Token>& tokens,qsizetype first,qsizetype last,const QVector<Token>& replacement) {
    tokens.erase(tokens.begin()+first,tokens.begin()+last);
    for (qsizetype i=replacement.size();i>0;--i) tokens.insert(first,replacement[i-1]);
}
void adaptPower(QVector<Token>& tokens,qsizetype start) {
    const auto name=[](const Token& token) {return token.kind==Token::Word || token.kind==Token::Identifier;};
    const auto atom=[&](qsizetype at) {
        if(at<start || at>=tokens.size()) return false;const auto& token=tokens[at];
        if(name(token)) return !expressionBoundary(tokens,at);
        return token.kind==Token::String || (token.kind==Token::Other && !token.value.isEmpty() && (token.value.front().isDigit() || (token.value.startsWith('.') && token.value.size()>1 && token.value[1].isDigit())));
    };
    const auto fail=[] {throw VbaRuntimeError(3075,"Jet SQL: power operand missing or unsupported");};
    int count=0;
    for(;;) {
        qsizetype power=start;while(power<tokens.size() && !symbol(tokens[power],"^")) ++power;
        if(power==tokens.size()) return;
        if(++count>128) throw VbaRuntimeError(3251,"Jet SQL: power expression limit exceeded");
        qsizetype first=power-1;
        if(first<start) fail();
        if(symbol(tokens[first],")")) {
            int depth=1;while(first>start && depth) {--first;if(symbol(tokens[first],")")) ++depth;else if(symbol(tokens[first],"(")) --depth;}
            if(depth) fail();
            if(first>start && name(tokens[first-1]) && !expressionBoundary(tokens,first-1)) --first;
        } else if(!atom(first)) fail();
        while(first>=start+2 && symbol(tokens[first-1],".") && name(tokens[first-2])) first-=2;
        qsizetype argument=power+1;
        if(argument<tokens.size() && (symbol(tokens[argument],"+") || symbol(tokens[argument],"-"))) ++argument;
        if(argument>=tokens.size()) fail();
        qsizetype last=argument;
        if(name(tokens[last]) && atom(last)) {
            ++last;while(last+1<tokens.size() && symbol(tokens[last],".") && name(tokens[last+1])) last+=2;
        } else if(!symbol(tokens[last],"(")) {if(!atom(last)) fail();++last;}
        if(last<tokens.size() && symbol(tokens[last],"(")) {
            int depth=0;do {if(symbol(tokens[last],"(")) ++depth;else if(symbol(tokens[last],")")) --depth;++last;} while(last<tokens.size() && depth);
            if(depth) fail();
        }
        QVector<Token> code{{Token::Word,"linaccess_jet_power"},{Token::Other,"("}};
        code+=tokens.mid(first,power-first);code.append({Token::Other,","});code+=tokens.mid(power+1,last-power-1);code.append({Token::Other,")"});
        replaceTokens(tokens,first,last,code);
    }
}
void adaptConcatenation(QVector<Token>& tokens,qsizetype start) {
    int count=0;
    while (true) {
        qsizetype amp=start;
        while (amp<tokens.size() && !symbol(tokens[amp],"&")) ++amp;
        if (amp==tokens.size()) break;
        require(++count<=128,"Jet SQL: concatenation expression limit exceeded");
        qsizetype first=amp;
        int depth=0;
        for (qsizetype i=amp-1;i>=start;--i) {
            if (symbol(tokens[i],")")) ++depth;
            else if (symbol(tokens[i],"(")) { if (depth==0) break; --depth; }
            else if (depth==0 && expressionBoundary(tokens,i)) break;
            first=i;
        }
        const auto last=operandEnd(tokens,amp+1);
        require(first<amp && last>amp+1,"Jet SQL: concatenation operand missing");
        QVector<Token> replacement{{Token::Word,"linaccess_jet_concat"},{Token::Other,"("}};
        replacement+=tokens.mid(first,amp-first);
        replacement.append({Token::Other,","});
        replacement+=tokens.mid(amp+1,last-amp-1);
        replacement.append({Token::Other,")"});
        replaceTokens(tokens,first,last,replacement);
    }
}
void adaptDynamicLike(QVector<Token>& tokens,qsizetype start,const QMap<QString,int>& parameters) {
    for (qsizetype i=tokens.size()-1;i>=start;--i) {
        if (tokens[i].kind!=Token::Word || tokens[i].value.compare("LIKE",Qt::CaseInsensitive)!=0) continue;
        const auto last=operandEnd(tokens,i+1);
        require(last>i+1,"Jet SQL: LIKE operand missing");
        auto first=tokens[i+1];
        const bool literal=last==i+2 && first.kind==Token::String;
        const bool parameter=last==i+2 && (first.kind==Token::Identifier || first.kind==Token::Word) && parameters.contains(first.value.toCaseFolded());
        const bool extended=literal && (first.value.contains('[') || first.value.contains(']') || first.value.contains('#'));
        if(literal && !extended) continue; // Ordinary literal keeps native SQLite LIKE.
        if(extended) (void)nativeSqlClassLike(QString{},first.value);
        auto leftEnd=i;const bool negated=i>start && tokens[i-1].kind==Token::Word && tokens[i-1].value.compare("NOT",Qt::CaseInsensitive)==0;
        if(negated) --leftEnd;
        qsizetype left=leftEnd;int depth=0;
        for(auto at=leftEnd-1;at>=start;--at) {
            if(symbol(tokens[at],")")) ++depth;
            else if(symbol(tokens[at],"(")) {if(!depth) break;--depth;}
            else if(!depth && expressionBoundary(tokens,at)) break;
            left=at;
        }
        require(!depth && left<leftEnd,"Jet SQL: LIKE left operand missing");
        QVector<Token> replacement{{Token::Other,"("}};
        if(negated) replacement.append({Token::Word,"NOT"});
        replacement.append({Token::Word,extended ? "linaccess_jet_like_class" : "linaccess_jet_like_encoded"});replacement.append({Token::Other,"("});
        replacement+=tokens.mid(left,leftEnd-left);replacement.append({Token::Other,","});
        if(extended) replacement.append(first);
        else if(parameter) {first.likeParameter=true;replacement.append(first);}
        else {
            replacement.append({Token::Word,"linaccess_jet_like_pattern"});replacement.append({Token::Other,"("});replacement+=tokens.mid(i+1,last-i-1);replacement.append({Token::Other,")"});
        }
        replacement.append({Token::Other,")"});replacement.append({Token::Other,")"});
        replaceTokens(tokens,left,last,replacement);i=left;
    }
}
void adaptObjectReferences(QVector<Token>& tokens,qsizetype start) {
    const auto name=[](const Token& token) {return token.kind==Token::Word || token.kind==Token::Identifier;};
    for(qsizetype i=start;i+4<tokens.size();++i) {
        if(!name(tokens[i])) continue;const auto root=tokens[i].value.toCaseFolded();const bool forms=root=="forms" || root=="formulare",reports=root=="reports" || root=="berichte";
        if((!forms && !reports) || !symbol(tokens[i+1],"!") || !name(tokens[i+2])) continue;
        require(i==start || (!symbol(tokens[i-1],".") && !symbol(tokens[i-1],"!")),"Jet SQL: qualified object context unsupported");
        const bool field=symbol(tokens[i+3],"!");if(!field && !symbol(tokens[i+3],".")) continue;if(!name(tokens[i+4])) continue;
        qsizetype last=i+5;QString property=field ? QString{} : tokens[i+4].value;
        if(field && last+1<tokens.size() && symbol(tokens[last],".") && name(tokens[last+1])) {property=tokens[last+1].value;last+=2;}
        require(last==tokens.size() || (!symbol(tokens[last],".") && !symbol(tokens[last],"!") && !symbol(tokens[last],"(")),"Jet SQL: nested object reference unsupported");
        const bool value=field && (property.isEmpty() || property.compare("Value",Qt::CaseInsensitive)==0);
        QVector<Token> replacement{{Token::Word,value ? "linaccess_jet_object_value" : "linaccess_jet_object_property"},{Token::Other,"("},{Token::String,forms ? "forms" : "reports"},{Token::Other,","},{Token::String,tokens[i+2].value},{Token::Other,","},field ? Token{Token::String,tokens[i+4].value} : Token{Token::Word,"NULL"}};
        if(!value) {replacement.append({Token::Other,","});replacement.append({Token::String,property});}replacement.append({Token::Other,")"});replaceTokens(tokens,i,last,replacement);i+=replacement.size()-1;
    }
}
void preserveComputedProjectionNames(QVector<Token>& tokens,qsizetype start) {
    const auto word=[&](qsizetype i,const char* value) { return i<tokens.size() && tokens[i].kind==Token::Word && tokens[i].value.compare(value,Qt::CaseInsensitive)==0; };
    if(!word(start,"SELECT")) return;
    qsizetype first=start+1;
    if(word(first,"DISTINCT") || word(first,"DISTINCTROW") || word(first,"ALL")) ++first;
    if(word(first,"TOP")){first+=2;if(word(first,"PERCENT"))++first;}
    QVector<QPair<qsizetype,QString>> aliases; int depth=0;
    for(qsizetype i=first;i<=tokens.size();++i) {
        const bool end=i==tokens.size() || (depth==0 && (word(i,"FROM") || word(i,"INTO") || word(i,"WHERE") || word(i,"ORDER") || word(i,"GROUP") || word(i,"HAVING") || word(i,"UNION") || word(i,"INTERSECT") || word(i,"EXCEPT") || symbol(tokens[i],";")));
        if(end || (depth==0 && symbol(tokens[i],","))) {
            const auto expression=tokens.mid(first,i-first);
            bool rewritten=false; int inner=0; bool explicitAlias=false;
            for(qsizetype index=0;index<expression.size();++index) {
                const auto& token=expression[index];
                if(symbol(token,"(")) ++inner;
                else if(symbol(token,")")) --inner;
                else if(inner==0 && token.kind==Token::Word && token.value.compare("AS",Qt::CaseInsensitive)==0) explicitAlias=true;
                if(symbol(token,"&") || symbol(token,"^")) rewritten=true;
                if(token.kind==Token::Word && index+1<expression.size() && symbol(expression[index+1],"(") && !nativeScalarSqlName(token.value).isEmpty()) rewritten=true;
            }
            // Preserve an existing implicit alias after an expression operand.
            bool implicitAlias=false;
            if(expression.size()>1) {
                const auto& last=expression.back(); const auto& previous=expression[expression.size()-2];
                static const QSet<QString> operators{"and","or","xor","is","not","like","in","between","mod"};
                static const QSet<QString> terminals{"null","true","false","end"};
                const bool aliasName=last.kind==Token::Identifier || last.kind==Token::String || (last.kind==Token::Word && !terminals.contains(last.value.toCaseFolded()));
                const bool previousName=(previous.kind==Token::Identifier || previous.kind==Token::Word) && !operators.contains(previous.value.toCaseFolded());
                const bool previousNumber=previous.kind==Token::Other && !previous.value.isEmpty() && (previous.value.front().isDigit() || previous.value.front()=='.');
                implicitAlias=aliasName && (previousName || previousNumber || previous.kind==Token::String || symbol(previous,")"));
            }
            if(rewritten && !explicitAlias && !implicitAlias) aliases.append({i,renderJetTokens(expression)});
            first=i+1; if(end) break;
        } else if(symbol(tokens[i],"(")) ++depth;
        else if(symbol(tokens[i],")")) --depth;
    }
    for(auto it=aliases.crbegin();it!=aliases.crend();++it) {
        tokens.insert(it->first,{Token::Word,"AS"}); tokens.insert(it->first+1,{Token::Identifier,it->second});
    }
}
QVector<QString> typedProjectionExpressions(QVector<Token>& tokens,qsizetype start,const QVector<AccessQueryParameter>& parameters,const QMap<QString,QString>& fields,const QMap<QString,QString>& functions,bool numericOnly=false,bool predicateContext=false,bool strictActionDates=false,const FixedCrosstab& crosstab={}) {
    const auto word=[&](qsizetype i,const char* text) { return i<tokens.size() && tokens[i].kind==Token::Word && tokens[i].value.compare(text,Qt::CaseInsensitive)==0; };
    if(!word(start,"SELECT")) return {};
    int depth=0;
    for(qsizetype i=start+1;i<tokens.size();++i) {
        if(symbol(tokens[i],"(")) ++depth;
        else if(symbol(tokens[i],")")) --depth;
        else if(depth==0 && (word(i,"UNION") || word(i,"INTERSECT") || word(i,"EXCEPT"))) return {};
    }
    const auto name=[](const Token& value) { return value.kind==Token::Word || value.kind==Token::Identifier; };
    const auto precedence=[](const Token& token) {
        const auto value=token.value.toCaseFolded();
        if(token.kind!=Token::Other && token.kind!=Token::Word) return 0;
        if(value=="imp") return 1;
        if(value=="eqv") return 2;
        if(value=="xor") return 3;
        if(value=="or") return 4;
        if(value=="and") return 5;
        if(value=="=" || value=="<>" || value=="!=" || value=="<" || value==">" || value=="<=" || value==">=" || value=="like" || value=="is" || value=="in" || value=="between") return 7;
        if(value=="&" || value=="||") return 8;
        if(value=="+" || value=="-") return 9;
        if(value=="*" || value=="/" || value=="\\" || value=="%" || value=="mod") return 10;
        if(value=="^") return 11;
        return 0;
    };
    auto resolvedFields=fields;
    static const QSet<QString> nativeAliasTypes{"DECIMAL_EXACT","DATETIME","BOOL","BOOLEAN","SINGLE_REAL","CURRENCY_REAL","CURRENCY_TICKS","INTEGER1","INTEGER2","INTEGER4","DOUBLE"};
    QMap<QString,int> aliasCounts;int aliasDepth=0;
    for(qsizetype at=start+1;at<tokens.size();++at) {
        if(symbol(tokens[at],"(")) ++aliasDepth;else if(symbol(tokens[at],")")) --aliasDepth;
        else if(!aliasDepth && (word(at,"FROM") || word(at,"INTO") || word(at,"WHERE") || word(at,"GROUP") || word(at,"HAVING") || word(at,"ORDER"))) break;
        else if(!aliasDepth && word(at,"AS") && at+1<tokens.size() && name(tokens[at+1])) ++aliasCounts[tokens[at+1].value.toCaseFolded()];
    }
    struct Expression { QString type; QVector<Token> code; };
    const auto exactCurrencyConversion=[](Expression& operand) {
        if(operand.type!="CURRENCY_REAL" || operand.code.size()<3 || operand.code.front().kind!=Token::Word || !symbol(operand.code[1],"("))return;
        auto& function=operand.code.front().value;
        if(function.compare("linaccess_jet_ccur",Qt::CaseInsensitive)==0)function="linaccess_jet_ccur_exact";
        else if(function.compare("linaccess_jet_ccur_typed",Qt::CaseInsensitive)==0)function="linaccess_jet_ccur_exact_typed";
        else return;
        operand.type="CURRENCY_TICKS";
    };
    // Infer a Long only where an exact Currency operand needs it. In ordinary
    // SQLite expressions an untyped integer can legitimately exceed Long.
    const auto longLiteral=[](const Expression& value) {
        if(!value.type.isEmpty()) return false;
        const auto& code=value.code;
        qsizetype first=0,last=code.size();
        const auto unwrap=[&] {
            while(last-first>=3 && symbol(code[first],"(") && symbol(code[last-1],")")) {++first;--last;}
        };
        unwrap();
        const bool negative=first<last && symbol(code[first],"-");
        if(negative || (first<last && symbol(code[first],"+"))) {++first;unwrap();}
        if(last-first!=1 || code[first].kind!=Token::Other) return false;
        const auto& digits=code[first].value;
        if(digits.isEmpty() || !std::all_of(digits.cbegin(),digits.cend(),[](QChar c) { return c>='0' && c<='9'; })) return false;
        bool valid=false;
        const auto magnitude=digits.toLongLong(&valid);
        const auto number=negative ? -magnitude : magnitude;
        return valid && number>=std::numeric_limits<qint32>::min() && number<=std::numeric_limits<qint32>::max();
    };
    const auto commonValueType=[](QString left,QString right) -> QString {
        if(left=="BOOL") left="BOOLEAN";if(right=="BOOL") right="BOOLEAN";
        if(left==right) return left;
        const auto money=[](const QString& value) {return value=="CURRENCY_TICKS" || value=="CURRENCY_REAL";};
        return money(left) && money(right) ? QString("CURRENCY_TICKS") : QString{};
    };
    const auto call=[](const QString& function,const QVector<Token>& first,const QVector<Token>& second=QVector<Token>{}) {
        QVector<Token> code{{Token::Word,function},{Token::Other,"("}}; code+=first;
        if(!second.empty()) { code.append({Token::Other,","}); code+=second; }
        code.append({Token::Other,")"}); return code;
    };
    const auto asDouble=[&](Expression& value) {
        // Convert units before promotion. CDbl(Null) would raise error 94,
        // whereas an arithmetic operand or an IIf branch may be Null.
        if(value.type=="CURRENCY_TICKS")
            value.code=call("linaccess_jet_currency_ticks_double",value.code);
        else if(value.type!="DOUBLE")
            value.code=call("linaccess_jet_field_store",{{Token::String,"DOUBLE"}},value.code);
        value.type="DOUBLE";
    };
    std::function<Expression(QVector<Token>,int)> parse=[&](QVector<Token> expression,int recursion)->Expression {
        const auto decimalSyntax=[&](const QVector<Token>& code) {
            for(qsizetype at=0;at<code.size();++at) {
                const auto& token=code[at];if(token.kind!=Token::Word && token.kind!=Token::Identifier) continue;
                const auto key=token.value.toCaseFolded();
                if(at+1<code.size() && symbol(code[at+1],"(")) {
                    if(key=="cdec" || key=="linaccess_jet_cdec" || key=="linaccess_jet_cdec_typed" || key.startsWith("linaccess_jet_decimal_")) return true;
                    continue;
                }
                if(token.kind==Token::Word && (key=="null" || key=="true" || key=="false")) continue;
                if(resolvedFields.value(key)=="DECIMAL_EXACT" || resolvedFields.value(key)=="CURRENCY_TICKS") return true;
                if(at+2<code.size() && symbol(code[at+1],".") && QSet<QString>{"DECIMAL_EXACT","CURRENCY_TICKS"}.contains(resolvedFields.value(key+'.'+code[at+2].value.toCaseFolded()))) return true;
            }
            return false;
        };
        const auto unknown=[&]()->Expression {if(decimalSyntax(expression)) throw VbaRuntimeError(3251,"Decimal SQL expression context has no proven exact binding");return {{},expression};};
        if(recursion>64 || expression.isEmpty()) return unknown();
        if(expression.size()>=2 && symbol(expression.front(),"(")) {
            int nesting=0; qsizetype close=-1;
            for(qsizetype i=0;i<expression.size();++i) {
                if(symbol(expression[i],"(")) ++nesting;
                else if(symbol(expression[i],")") && --nesting==0) { close=i; break; }
            }
            if(close==expression.size()-1) {
                // A scalar SELECT has its own scope. Wrapping an inner predicate
                // with the outer expression would put SELECT inside a scalar function.
                if(expression[1].kind==Token::Word && expression[1].value.compare("SELECT",Qt::CaseInsensitive)==0)
                    return unknown();
                auto inner=parse(expression.mid(1,expression.size()-2),recursion+1);
                QVector<Token> code{{Token::Other,"("}}; code+=inner.code; code.append({Token::Other,")"}); return {inner.type,code};
            }
        }
        qsizetype operation=-1; int lowest=100,nesting=0,caseDepth=0;bool betweenBound=false;
        for(qsizetype i=0;i<expression.size();++i) {
            if(symbol(expression[i],"(")) { ++nesting; continue; }
            if(symbol(expression[i],")")) { --nesting; continue; }
            if(nesting) continue;
            // Generated crosstabs use CASE to select the aggregate input. Its
            // WHEN comparison does not determine the type of the whole CASE.
            if(expression[i].kind==Token::Word) {
                if(expression[i].value.compare("CASE",Qt::CaseInsensitive)==0) { ++caseDepth; continue; }
                if(caseDepth && expression[i].value.compare("END",Qt::CaseInsensitive)==0) { --caseDepth; continue; }
            }
            if(caseDepth) continue;
            if(expression[i].kind==Token::Word && expression[i].value.compare("Between",Qt::CaseInsensitive)==0) betweenBound=true;
            else if(betweenBound && expression[i].kind==Token::Word && expression[i].value.compare("And",Qt::CaseInsensitive)==0) {betweenBound=false;continue;}
            const auto rank=precedence(expression[i]); if(!rank) continue;
            if((symbol(expression[i],"+") || symbol(expression[i],"-")) && (i==0 || precedence(expression[i-1]) || symbol(expression[i-1],"(" ) || symbol(expression[i-1],","))) continue;
            if(rank<=lowest) { lowest=rank; operation=i; }
        }
        const auto boolean=[](const Expression& value) {return value.type=="BOOL" || value.type=="BOOLEAN";};
        const auto nullLiteral=[](const Expression& value) {auto code=value.code;while(code.size()>=3 && symbol(code.front(),"(") && symbol(code.back(),")")) code=code.mid(1,code.size()-2);return code.size()==1 && code.front().kind==Token::Word && code.front().value.compare("Null",Qt::CaseInsensitive)==0;};
        if(expression.size()>1 && expression.front().kind==Token::Word && expression.front().value.compare("Not",Qt::CaseInsensitive)==0 && (operation<0 || lowest>5)) {
            auto inner=parse(expression.mid(1),recursion+1);
            if(boolean(inner) || nullLiteral(inner)) {
                if(predicateContext) {QVector<Token> code{expression.front(),{Token::Other,"("}};code+=inner.code;code.append({Token::Other,")"});return {"BOOLEAN",code};}
                return {"BOOLEAN",call("linaccess_jet_bool_not",{{Token::String,boolean(inner) ? QString("BOOLEAN") : QString{}}},inner.code)};
            }
            return unknown();
        }
        if(operation>=0) {
            const auto primitive=expression[operation].value.toCaseFolded();
            if(QSet<QString>{"like","in","between","is"}.contains(primitive)) {
                if(primitive=="like" && decimalSyntax(expression)) throw VbaRuntimeError(3251,"Decimal LIKE coercion is not implemented");
                const bool negated=primitive!="is" && operation>0 && expression[operation-1].kind==Token::Word && expression[operation-1].value.compare("Not",Qt::CaseInsensitive)==0;
                auto left=parse(expression.mid(0,operation-(negated ? 1 : 0)),recursion+1);
                if(primitive=="like" && left.type=="DECIMAL_EXACT") throw VbaRuntimeError(3251,"Decimal LIKE requires an explicit text conversion");
                auto right=expression.mid(operation+1);
                if(primitive=="in" || primitive=="between") {
                    QVector<Expression> arguments{left};
                    if(primitive=="between") {
                        int depth=0;qsizetype separator=-1;
                        for(qsizetype at=0;at<right.size();++at) {
                            if(symbol(right[at],"(")) ++depth;else if(symbol(right[at],")")) --depth;
                            else if(!depth && right[at].kind==Token::Word && right[at].value.compare("And",Qt::CaseInsensitive)==0) {separator=at;break;}
                        }
                        if(separator<=0 || separator>=right.size()-1) return unknown();
                        arguments.append(parse(right.mid(0,separator),recursion+1));arguments.append(parse(right.mid(separator+1),recursion+1));
                    } else if(right.size()>=3 && symbol(right.front(),"(") && symbol(right.back(),")")) {
                        int depth=0;qsizetype first=1;
                        for(qsizetype at=1;at<right.size();++at) {
                            if((!depth && symbol(right[at],",")) || at==right.size()-1) {arguments.append(parse(right.mid(first,at-first),recursion+1));first=at+1;}
                            else if(symbol(right[at],"(")) ++depth;else if(symbol(right[at],")")) --depth;
                        }
                    } else return unknown();
                    bool decimal=false,native=false;
                    static const QSet<QString> special{"DECIMAL_EXACT","DATETIME","BOOL","BOOLEAN","SINGLE_REAL","CURRENCY_REAL","CURRENCY_TICKS"};
                    for(const auto& argument:arguments) {decimal=decimal || argument.type=="DECIMAL_EXACT";native=native || special.contains(argument.type);}
                    if(std::any_of(arguments.cbegin(),arguments.cend(),[](const auto& value) {return value.type=="CURRENCY_TICKS";})) {
                        for(auto& argument:arguments) {exactCurrencyConversion(argument);if(longLiteral(argument)) argument.type="INTEGER4";}
                        for(const auto& value:arguments) if(!QSet<QString>{"CURRENCY_TICKS","CURRENCY_REAL","DECIMAL_EXACT","INTEGER1","INTEGER2","INTEGER4","BOOL","BOOLEAN"}.contains(value.type) && !nullLiteral(value)) throw VbaRuntimeError(3251,"Exact Currency predicates require proven numeric conversion");
                    }
                    static const QSet<QString> numeric{"DATETIME","DECIMAL_EXACT","INTEGER1","INTEGER2","INTEGER4","SINGLE_REAL","DOUBLE","BOOL","BOOLEAN","CURRENCY_REAL","CURRENCY_TICKS"};
                    bool proven=true;for(const auto& argument:arguments) proven=proven && (numeric.contains(argument.type) || nullLiteral(argument));
                    // Initial compilation has no source schema. Defer native binding
                    // until source schema resolution supplies proven field kinds.
                    if(native && (decimal || proven)) {
                        if(arguments.size()>128) throw VbaRuntimeError(3251,"Typed predicate operand limit exceeded");
                        QStringList types;QVector<Token> values;
                        for(const auto& argument:arguments) {
                            if(!numeric.contains(argument.type) && !nullLiteral(argument)) throw VbaRuntimeError(3251,"Decimal predicates require proven numeric or Null operands");
                            types.append(argument.type);values.append({Token::Other,","});values+=argument.code;
                        }
                        QVector<Token> inputs{{Token::String,types.join(',')}};inputs+=values;
                        auto result=call((decimal ? "linaccess_jet_decimal_" : "linaccess_jet_bound_")+primitive,inputs);
                        if(negated) result=call("linaccess_jet_bool_not",{{Token::String,"BOOLEAN"}},result);
                        return {"BOOLEAN",result};
                    }
                }
                QVector<Token> code=left.code;
                if(negated) code.append(expression[operation-1]);code.append(expression[operation]);
                if(primitive=="is") {
                    // NOT NULL is SQL syntax, not the scalar expression Not(Null).
                    const bool isNull=right.size()==1 && right[0].kind==Token::Word && right[0].value.compare("Null",Qt::CaseInsensitive)==0;
                    const bool isNotNull=right.size()==2 && right[0].kind==Token::Word && right[0].value.compare("Not",Qt::CaseInsensitive)==0 && right[1].kind==Token::Word && right[1].value.compare("Null",Qt::CaseInsensitive)==0;
                    if(!isNull && !isNotNull) return unknown();
                    code+=right;
                } else if(primitive=="between") {
                    int depth=0;qsizetype separator=-1;
                    for(qsizetype at=0;at<right.size();++at) {
                        if(symbol(right[at],"(")) ++depth;else if(symbol(right[at],")")) --depth;
                        else if(!depth && right[at].kind==Token::Word && right[at].value.compare("And",Qt::CaseInsensitive)==0) {separator=at;break;}
                    }
                    if(separator<=0 || separator>=right.size()-1) return unknown();
                    code+=parse(right.mid(0,separator),recursion+1).code;code.append(right[separator]);code+=parse(right.mid(separator+1),recursion+1).code;
                } else if(primitive=="in" && right.size()>=2 && symbol(right.front(),"(") && symbol(right.back(),")")) {
                    int depth=0;qsizetype first=1;code.append(right.front());bool subquery=false;
                    for(const auto& token:right) if(token.kind==Token::Word && token.value.compare("Select",Qt::CaseInsensitive)==0) subquery=true;
                    if(subquery) {code+=right.mid(1);}
                    else for(qsizetype at=1;at<right.size();++at) {
                        if((!depth && symbol(right[at],",")) || at==right.size()-1) {
                            code+=parse(right.mid(first,at-first),recursion+1).code;code.append(right[at]);first=at+1;
                        } else if(symbol(right[at],"(")) ++depth;else if(symbol(right[at],")")) --depth;
                    }
                } else {const auto parsed=parse(right,recursion+1);if(primitive=="like" && parsed.type=="DECIMAL_EXACT") throw VbaRuntimeError(3251,"Decimal LIKE requires an explicit text conversion");code+=parsed.code;}
                return {"BOOLEAN",predicateContext ? code : call("linaccess_jet_boolean_result",code)};
            }
            auto left=parse(expression.mid(0,operation),recursion+1),right=parse(expression.mid(operation+1),recursion+1);
            const auto op=expression[operation].value;
            if(left.type=="DECIMAL_EXACT" || right.type=="DECIMAL_EXACT") {
                if(left.type=="DATETIME" || right.type=="DATETIME") throw VbaRuntimeError(3251,"Mixed Date/Decimal SQL operators require an explicit conversion");
                static const QMap<QString,QString> operations{{"+","add"},{"-","subtract"},{"*","multiply"},{"/","divide"},{"=","equal"},{"<>","not_equal"},{"!=","not_equal"},{"<","less"},{"<=","less_equal"},{">","greater"},{">=","greater_equal"}};
                if(!operations.contains(op)) throw VbaRuntimeError(3251,"Decimal SQL operator is not implemented");
                QVector<Token> code=left.code;code.append({Token::Other,","});code+=right.code;
                const auto descriptor=left.type+","+right.type;
                return {QSet<QString>{"+","-","*","/"}.contains(op) ? QString("DECIMAL_EXACT") : QString("BOOLEAN"),call("linaccess_jet_decimal_"+operations.value(op),{{Token::String,descriptor}},code)};
            }
            if(left.type=="CURRENCY_TICKS" || right.type=="CURRENCY_TICKS") {
                // In a proven tick-domain expression, do not transport an
                // explicit CCur operand through the legacy REAL result.
                // Keep generic scalar CCur and Double division unchanged.
                if(QSet<QString>{"=","<>","!=","<","<=",">",">=","+","-","*"}.contains(op)) {
                    if(left.type=="CURRENCY_TICKS")exactCurrencyConversion(right);
                    if(right.type=="CURRENCY_TICKS")exactCurrencyConversion(left);
                }
                if(longLiteral(left)) left.type="INTEGER4";
                if(longLiteral(right)) right.type="INTEGER4";
                static const QMap<QString,QString> comparisons{{"=","equal"},{"<>","not_equal"},{"!=","not_equal"},{"<","less"},{"<=","less_equal"},{">","greater"},{">=","greater_equal"}};
                const auto money=[](const Expression& value) {static const QSet<QString> types{"CURRENCY_TICKS","CURRENCY_REAL","INTEGER1","INTEGER2","INTEGER4","BOOL","BOOLEAN"};return types.contains(value.type);};
                static const QMap<QString,QString> arithmetic{{"+","add"},{"-","subtract"},{"*","multiply"}};
                const auto floating=[](const Expression& value) {return value.type=="DOUBLE" || value.type=="SINGLE_REAL";};
                if((op=="/" || (arithmetic.contains(op) && (floating(left) || floating(right))))
                   && (money(left) || floating(left) || nullLiteral(left))
                   && (money(right) || floating(right) || nullLiteral(right))) {
                    asDouble(left);
                    asDouble(right);
                    const auto function=op=="/" ? QStringLiteral("divide") : arithmetic.value(op);
                    return {"DOUBLE",call("linaccess_jet_double_"+function,left.code,right.code)};
                }
                if((!comparisons.contains(op) && !arithmetic.contains(op)) || (!money(left) && !nullLiteral(left)) || (!money(right) && !nullLiteral(right))) throw VbaRuntimeError(3251,"Exact Currency operators require proven Currency/integral operands or explicit conversion");
                auto code=left.code;code.append({Token::Other,","});code+=right.code;
                return {arithmetic.contains(op) ? QString("CURRENCY_TICKS") : QString("BOOLEAN"),call("linaccess_jet_currency_bound_"+(arithmetic.contains(op) ? arithmetic.value(op) : comparisons.value(op)),{{Token::String,left.type+","+right.type}},code)};
            }
            const auto logic=op.toCaseFolded();
            if(QSet<QString>{"and","or","xor","eqv","imp"}.contains(logic) && (boolean(left) || nullLiteral(left)) && (boolean(right) || nullLiteral(right))) {
                if(predicateContext && (logic=="and" || logic=="or")) {auto code=left.code;code.append(expression[operation]);code+=right.code;return {"BOOLEAN",code};}
                const auto descriptor=(boolean(left) ? QString("BOOLEAN") : QString{})+","+(boolean(right) ? QString("BOOLEAN") : QString{});
                QVector<Token> code=left.code;code.append({Token::Other,","});code+=right.code;
                return {"BOOLEAN",call("linaccess_jet_bool_"+logic,{{Token::String,descriptor}},code)};
            }
            static const QMap<QString,QString> dateComparisons{{"=","equal"},{"<>","not_equal"},{"!=","not_equal"},{"<","less"},{"<=","less_equal"},{">","greater"},{">=","greater_equal"}};
            if(left.type=="DATETIME" && right.type=="DATETIME" && dateComparisons.contains(op)) {
                QVector<Token> arguments=left.code;arguments.append({Token::Other,","});arguments+=right.code;
                return {"BOOLEAN",call("linaccess_jet_date_"+dateComparisons.value(op),{{Token::String,"DATETIME,DATETIME"}},arguments)};
            }
            if(dateComparisons.contains(op) && (boolean(left) || nullLiteral(left)) && (boolean(right) || nullLiteral(right)) && (boolean(left) || boolean(right))) {
                const auto descriptor=(boolean(left) ? QString("BOOLEAN") : QString{})+","+(boolean(right) ? QString("BOOLEAN") : QString{});
                QVector<Token> code=left.code;code.append({Token::Other,","});code+=right.code;
                return {"BOOLEAN",call("linaccess_jet_bool_"+dateComparisons.value(op),{{Token::String,descriptor}},code)};
            }
            if(strictActionDates && dateComparisons.contains(op) && (left.type=="DATETIME" || right.type=="DATETIME") && !nullLiteral(left) && !nullLiteral(right))
                throw VbaRuntimeError(3251,"Mixed Date SQL comparison requires an explicit Date conversion");
            if(dateComparisons.contains(op)) {
                auto code=left.code;code.append(expression[operation]);code+=right.code;
                return {"BOOLEAN",predicateContext ? code : call("linaccess_jet_boolean_result",code)};
            }
            if(numericOnly && (left.type=="DATETIME" || right.type=="DATETIME" || left.type=="CURRENCY_REAL" || right.type=="CURRENCY_REAL")) return unknown();
            if(left.type=="DATETIME" || right.type=="DATETIME") {
                if(op=="+" || op=="-") {
                    const auto mask=(left.type=="DATETIME" ? 1 : 0)+(right.type=="DATETIME" ? 2 : 0);
                    const auto function="linaccess_jet_date_"+QString(op=="+" ? "add_" : "subtract_")+QString::number(mask);
                    return {op=="-" && mask==3 ? "DOUBLE" : "DATETIME",call(function,left.code,right.code)};
                }
                if(QSet<QString>{"*","/","\\","%","mod","^"}.contains(op.toCaseFolded())) throw VbaRuntimeError(3251,"Date SQL operator is not implemented");
            }
            const auto literal=[](QVector<Token> code)->QPair<bool,bool> {
                while(code.size()>=3 && symbol(code.front(),"(") && symbol(code.back(),")")) {
                    int level=0;qsizetype close=-1;for(qsizetype token=0;token<code.size();++token) {if(symbol(code[token],"(")) ++level;else if(symbol(code[token],")") && --level==0) {close=token;break;}}
                    if(close!=code.size()-1) break;code=code.mid(1,code.size()-2);
                }
                if(code.size()==2 && (symbol(code.front(),"+") || symbol(code.front(),"-"))) code.removeFirst();
                if(code.size()!=1 || code.front().kind!=Token::Other) return {false,false};
                bool valid=false;const auto number=code.front().value.toDouble(&valid);if(!valid || !std::isfinite(number)) return {false,false};
                return {true,code.front().value.contains('.') || code.front().value.contains('e',Qt::CaseInsensitive)};
            };
            const auto leftLiteral=literal(left.code),rightLiteral=literal(right.code);
            static const QSet<QString> integral{"INTEGER1","INTEGER2","INTEGER4","BOOL","BOOLEAN"};
            const auto numeric=[&](const Expression& value,const QPair<bool,bool>& constant) {return value.type=="DOUBLE" || value.type=="SINGLE_REAL" || integral.contains(value.type) || constant.first;};
            const bool doubleOperand=left.type=="DOUBLE" || right.type=="DOUBLE" || leftLiteral.second || rightLiteral.second;
            const bool integerDivision=op=="/" && (integral.contains(left.type) || leftLiteral.first) && (integral.contains(right.type) || rightLiteral.first);
            static const QMap<QString,QString> arithmetic{{"+","add"},{"-","subtract"},{"*","multiply"},{"/","divide"}};
            if(arithmetic.contains(op) && numeric(left,leftLiteral) && numeric(right,rightLiteral) && (doubleOperand || integerDivision)) {
                const auto guarded=[&](const Expression& value) {return call("linaccess_jet_field_store",{{Token::String,value.type.isEmpty() ? QString("DOUBLE") : value.type}},value.code);};
                return {"DOUBLE",call("linaccess_jet_double_"+arithmetic.value(op),guarded(left),guarded(right))};
            }
            if(op=="+" && left.type=="TEXT" && right.type=="TEXT") {auto code=left.code;code.append({Token::Other,"||"});code+=right.code;return {"TEXT",code};}
            if(left.type!="CURRENCY_REAL" || right.type!="CURRENCY_REAL" || (op!="+" && op!="-" && op!="*")) {
                if(decimalSyntax(expression)) throw VbaRuntimeError(3251,"Decimal expression requires an explicit supported operator conversion");
                auto code=left.code; code.append(expression[operation]); code+=right.code;
                return {op=="^" ? QString("DOUBLE") : QString{},code};
            }
            return {"CURRENCY_REAL",call(op=="+" ? "linaccess_jet_currency_add" : op=="-" ? "linaccess_jet_currency_subtract" : "linaccess_jet_currency_multiply",left.code,right.code)};
        }
        if(expression.size()>1 && (symbol(expression.front(),"+") || symbol(expression.front(),"-"))) {
            auto inner=parse(expression.mid(1),recursion+1); if(inner.type.isEmpty()) return unknown();
            if(inner.type=="DECIMAL_EXACT") return symbol(expression.front(),"+") ? inner : Expression{"DECIMAL_EXACT",call("linaccess_jet_decimal_negate",{{Token::String,"DECIMAL_EXACT"}},inner.code)};
            if(inner.type=="CURRENCY_TICKS") return symbol(expression.front(),"+") ? inner : Expression{"CURRENCY_TICKS",call("linaccess_jet_currency_bound_negate",{{Token::String,"CURRENCY_TICKS"}},inner.code)};
            if(numericOnly && (inner.type=="DATETIME" || inner.type=="CURRENCY_REAL")) return unknown();
            if(inner.type=="DATETIME" && symbol(expression.front(),"-")) throw VbaRuntimeError(3251,"Date SQL negation is not validated");
            QVector<Token> code{expression.front(),{Token::Other,"("}}; code+=inner.code; code.append({Token::Other,")"});
            const bool unproven=inner.type=="INTEGER1" || inner.type=="INTEGER2" || inner.type=="INTEGER4" || inner.type=="SINGLE_REAL" || inner.type=="BOOL" || inner.type=="BOOLEAN";
            return {unproven ? QString{} : inner.type,code};
        }
        if(expression.size()==1 && expression.front().kind==Token::Word && (expression.front().value.compare("True",Qt::CaseInsensitive)==0 || expression.front().value.compare("False",Qt::CaseInsensitive)==0)) return {"BOOLEAN",expression};
        if(expression.size()==1 && expression.front().kind==Token::String && expression.front().dateLiteral) return {"DATETIME",expression};
        if(expression.size()==1 && name(expression.front())) {
            for(const auto& parameter:parameters) if(parameter.name.compare(expression.front().value,Qt::CaseInsensitive)==0) {
                if(parameter.type=="currency") return {"CURRENCY_REAL",expression};
                if(parameter.type=="date" || parameter.type=="datetime") return {"DATETIME",expression};
                static const QMap<QString,QString> declared{{"byte","INTEGER1"},{"short","INTEGER2"},{"integer","INTEGER4"},{"long","INTEGER4"},{"single","SINGLE_REAL"},{"double","DOUBLE"},{"boolean","BOOLEAN"},{"yesno","BOOLEAN"}};
                return {declared.value(parameter.type),expression};
            }
            const auto type=resolvedFields.value(expression.front().value.toCaseFolded());
            if(type=="CURRENCY_REAL" || type=="CURRENCY_TICKS") return {type,expression};
            if(type=="DATE" || type=="DATETIME") return {"DATETIME",expression};
            if(QSet<QString>{"DECIMAL_EXACT","DOUBLE","SINGLE_REAL","INTEGER1","INTEGER2","INTEGER4","BOOL","BOOLEAN"}.contains(type)) return {type,expression};
        }
        if(expression.size()==3 && name(expression.front()) && symbol(expression[1],".") && name(expression.back())) {
            const auto type=resolvedFields.value((expression.front().value+'.'+expression.back().value).toCaseFolded());
            if(type=="CURRENCY_REAL" || type=="CURRENCY_TICKS") return {type,expression};
            if(type=="DATE" || type=="DATETIME") return {"DATETIME",expression};
            if(QSet<QString>{"DECIMAL_EXACT","DOUBLE","SINGLE_REAL","INTEGER1","INTEGER2","INTEGER4","BOOL","BOOLEAN"}.contains(type)) return {type,expression};
        }
        if(expression.size()<3 || expression.front().kind!=Token::Word || !symbol(expression[1],"(") || !symbol(expression.back(),")")) return unknown();
        const auto function=expression.front().value.toCaseFolded();
        if(function=="linaccess_jet_like_class" || function=="linaccess_jet_like_encoded") {
            if(decimalSyntax(expression)) throw VbaRuntimeError(3251,"Exact numeric LIKE requires an explicit supported text conversion");
            int depth=0;qsizetype separator=-1;
            for(qsizetype at=2;at<expression.size()-1;++at) {
                if(symbol(expression[at],"(")) ++depth;
                else if(symbol(expression[at],")") && --depth<0) return unknown();
                else if(!depth && symbol(expression[at],",")) {if(separator>=0) return unknown();separator=at;}
            }
            if(depth || separator<=2 || separator>=expression.size()-2) return unknown();
            const auto left=parse(expression.mid(2,separator-2),recursion+1),right=parse(expression.mid(separator+1,expression.size()-separator-2),recursion+1);
            if(QSet<QString>{"DECIMAL_EXACT","CURRENCY_TICKS"}.contains(left.type) || QSet<QString>{"DECIMAL_EXACT","CURRENCY_TICKS"}.contains(right.type)) throw VbaRuntimeError(3251,"Exact numeric LIKE requires an explicit supported text conversion");
            auto code=left.code;code.append({Token::Other,","});code+=right.code;return {"BOOLEAN",call(function,code)};
        }
        if(function=="linaccess_jet_boolean_result") {
            int depth=0;for(qsizetype at=1;at<expression.size();++at) {
                if(symbol(expression[at],"(")) ++depth;
                else if(symbol(expression[at],")") && --depth==0 && at!=expression.size()-1) return unknown();
            }
            // This expression already contains a compiled Boolean result. Rebinding
            // its comparison again grows wrappers and can undo internal type binding.
            if(depth==0) return {"BOOLEAN",expression};return unknown();
        }

        if(function=="linaccess_jet_ccur_exact" || function=="linaccess_jet_ccur_exact_typed") return {"CURRENCY_TICKS",expression};
        if(function=="linaccess_jet_ccur_typed" && expression.size()>=6 && expression[2].kind==Token::String && expression[2].value=="CURRENCY_TICKS") return {"CURRENCY_TICKS",expression};
        if(function.startsWith("linaccess_jet_currency_bound_") && expression.size()>=6 && expression[2].kind==Token::String && expression[2].value.split(',').contains("CURRENCY_TICKS")) {
            const auto operation=function.mid(QString("linaccess_jet_currency_bound_").size());
            if(QSet<QString>{"equal","not_equal","less","less_equal","greater","greater_equal"}.contains(operation)) return {"BOOLEAN",expression};
            if(QSet<QString>{"add","subtract","multiply","negate"}.contains(operation)) return {"CURRENCY_TICKS",expression};
            return unknown();
        }
        if(function=="linaccess_jet_cvar_typed" && expression.size()>=6 && expression[2].kind==Token::String && symbol(expression[3],",")) {
            const auto type=expression[2].value;
            static const QSet<QString> supported{"DECIMAL_EXACT","DATETIME","CURRENCY_TICKS","CURRENCY_REAL","SINGLE_REAL","DOUBLE","INTEGER1","INTEGER2","INTEGER4","BOOL","BOOLEAN"};
            if(supported.contains(type)) return {type=="BOOL" ? QString("BOOLEAN") : type,expression};
        }
        if(function=="linaccess_jet_bound_in" || function=="linaccess_jet_bound_between") {
            if(expression.size()<6 || expression[2].kind!=Token::String) throw VbaRuntimeError(450,"Typed predicate requires proven operand types");
            return {"BOOLEAN",expression};
        }
        if(function=="linaccess_jet_decimal_in" || function=="linaccess_jet_decimal_between") {
            if(expression.size()<6 || expression[2].kind!=Token::String || !expression[2].value.split(',').contains("DECIMAL_EXACT")) throw VbaRuntimeError(450,"Decimal predicate requires proven operand types");
            return {"BOOLEAN",expression};
        }
        if(function=="linaccess_jet_decimal_sum" && expression.size()>=4) {
            const auto argument=parse(expression.mid(2,expression.size()-3),recursion+1);
            if(argument.type!="DECIMAL_EXACT") throw VbaRuntimeError(3251,"Decimal SUM requires its proven encoded input");
            return {"DECIMAL_EXACT",call("linaccess_jet_decimal_sum",argument.code)};
        }
        if(function.startsWith("linaccess_jet_decimal_") && expression.size()>=6 && expression[2].kind==Token::String && expression[2].value.split(',').contains("DECIMAL_EXACT")) {
            const auto operation=function.mid(QString("linaccess_jet_decimal_").size());
            const bool arithmetic=QSet<QString>{"add","subtract","multiply","divide","negate"}.contains(operation);
            return {arithmetic ? QString("DECIMAL_EXACT") : QString("BOOLEAN"),expression};
        }
        static const QSet<QString> selectorTypes{"DECIMAL_EXACT","DATETIME","CURRENCY_TICKS","CURRENCY_REAL","SINGLE_REAL","INTEGER1","INTEGER2","INTEGER4","DOUBLE","BOOL","BOOLEAN"};
        if(QSet<QString>{"linaccess_jet_min_typed","linaccess_jet_max_typed","linaccess_jet_first_typed","linaccess_jet_last_typed"}.contains(function)
            && expression.size()>=6 && expression[2].kind==Token::String && selectorTypes.contains(expression[2].value) && symbol(expression[3],","))
            return {expression[2].value=="BOOL" ? QString("BOOLEAN") : expression[2].value,expression};
        if(QSet<QString>{"min","max","first","last","linaccess_jet_first","linaccess_jet_last"}.contains(function)) {
            auto argument=expression.mid(2,expression.size()-3);QVector<Token> distinct;
            if(!argument.isEmpty() && argument.front().kind==Token::Word && argument.front().value.compare("DISTINCT",Qt::CaseInsensitive)==0) {
                if(function!="min" && function!="max") return unknown();
                distinct.append(argument.takeFirst());
            }
            if(argument.isEmpty()) return unknown();
            int level=0;bool multiple=false;
            for(const auto& token:argument) {
                if(symbol(token,"(")) ++level;
                else if(symbol(token,")") && --level<0) return unknown();
                else if(!level && symbol(token,",")) multiple=true; // Preserve generic scalar argument binding below.
            }
            if(level) return unknown();
            if(!multiple) {
                const auto selected=parse(argument,recursion+1);
                auto type=selected.type;if(type=="BOOL") type="BOOLEAN";
                if(selectorTypes.contains(type)) {
                    const auto selector=function.startsWith("linaccess_jet_") ? function : "linaccess_jet_"+function;
                    // DISTINCT cannot change an extremum; keep the typed aggregate's two-argument ABI.
                    return {type,call(selector+"_typed",{{Token::String,type}},selected.code)};
                }
                return {type,call(expression.front().value,distinct+selected.code)};
            }
        }

        auto scalarFunction=nativeScalarSqlName(function);
        if(function=="abs") scalarFunction="linaccess_jet_abs";
        if(scalarFunction.isEmpty() && function.startsWith("linaccess_jet_")) scalarFunction=function;
        static const QMap<QString,QPair<int,int>> scalarArities{{"linaccess_jet_cdec",{1,1}},{"linaccess_jet_cvar",{1,1}},{"linaccess_jet_val",{1,1}},{"linaccess_jet_cstr",{1,1}},{"linaccess_jet_str",{1,1}},{"linaccess_jet_left",{2,2}},{"linaccess_jet_left_string",{2,2}},{"linaccess_jet_right",{2,2}},{"linaccess_jet_right_string",{2,2}},{"linaccess_jet_mid",{2,3}},{"linaccess_jet_mid_string",{2,3}},{"linaccess_jet_replace",{3,6}},{"linaccess_jet_instr",{2,4}},{"linaccess_jet_strcomp",{2,3}},{"linaccess_jet_trim",{1,1}},{"linaccess_jet_trim_string",{1,1}},{"linaccess_jet_ltrim",{1,1}},{"linaccess_jet_ltrim_string",{1,1}},{"linaccess_jet_rtrim",{1,1}},{"linaccess_jet_rtrim_string",{1,1}},{"linaccess_jet_lcase",{1,1}},{"linaccess_jet_ucase",{1,1}},{"linaccess_jet_lcase_string",{1,1}},{"linaccess_jet_ucase_string",{1,1}},{"linaccess_jet_strreverse",{1,1}},{"linaccess_jet_strconv",{2,3}},{"linaccess_jet_instrrev",{2,4}},{"linaccess_jet_datevalue",{1,1}},{"linaccess_jet_timevalue",{1,1}},{"linaccess_jet_dateadd",{3,3}},{"linaccess_jet_dateserial",{3,3}},{"linaccess_jet_timeserial",{3,3}},{"linaccess_jet_cdate",{1,1}},{"linaccess_jet_cvdate",{1,1}},{"linaccess_jet_datepart",{2,4}},{"linaccess_jet_datediff",{3,5}},{"linaccess_jet_year",{1,1}},{"linaccess_jet_month",{1,1}},{"linaccess_jet_day",{1,1}},{"linaccess_jet_hour",{1,1}},{"linaccess_jet_minute",{1,1}},{"linaccess_jet_second",{1,1}},{"linaccess_jet_weekday",{1,2}},{"linaccess_jet_monthname",{1,2}},{"linaccess_jet_weekdayname",{1,3}},{"linaccess_jet_sqr",{1,1}},{"linaccess_jet_exp",{1,1}},{"linaccess_jet_log",{1,1}},{"linaccess_jet_sin",{1,1}},{"linaccess_jet_cos",{1,1}},{"linaccess_jet_tan",{1,1}},{"linaccess_jet_atn",{1,1}},{"linaccess_jet_cbool",{1,1}},{"linaccess_jet_cbyte",{1,1}},{"linaccess_jet_cint",{1,1}},{"linaccess_jet_clng",{1,1}},{"linaccess_jet_csng",{1,1}},{"linaccess_jet_cdbl",{1,1}},{"linaccess_jet_format",{1,4}},{"linaccess_jet_format_string",{1,4}},{"linaccess_jet_formatnumber",{1,5}},{"linaccess_jet_formatcurrency",{1,5}},{"linaccess_jet_formatpercent",{1,5}},{"linaccess_jet_formatdatetime",{1,2}},{"linaccess_jet_hex",{1,1}},{"linaccess_jet_oct",{1,1}},{"linaccess_jet_space",{1,1}},{"linaccess_jet_string",{2,2}},{"linaccess_jet_asc",{1,1}},{"linaccess_jet_ascw",{1,1}},{"linaccess_jet_chr",{1,1}},{"linaccess_jet_chrw",{1,1}},{"linaccess_jet_hex_string",{1,1}},{"linaccess_jet_oct_string",{1,1}},{"linaccess_jet_space_string",{1,1}},{"linaccess_jet_string_string",{2,2}},{"linaccess_jet_chr_string",{1,1}},{"linaccess_jet_chrw_string",{1,1}},{"linaccess_jet_len",{1,1}},{"linaccess_jet_lenb",{1,1}},{"linaccess_jet_fv",{3,5}},{"linaccess_jet_pv",{3,5}},{"linaccess_jet_pmt",{3,5}},{"linaccess_jet_nper",{3,5}},{"linaccess_jet_rate",{3,6}},{"linaccess_jet_sln",{3,3}},{"linaccess_jet_syd",{4,4}},{"linaccess_jet_ddb",{4,5}},{"linaccess_jet_ipmt",{4,6}},{"linaccess_jet_ppmt",{4,6}},{"linaccess_jet_rgb",{3,3}},{"linaccess_jet_qbcolor",{1,1}},{"linaccess_jet_partition",{4,4}},{"linaccess_jet_abs",{1,1}},{"linaccess_jet_int",{1,1}},{"linaccess_jet_fix",{1,1}},{"linaccess_jet_sgn",{1,1}},{"linaccess_jet_round",{1,2}},{"linaccess_jet_ccur",{1,1}},{"linaccess_jet_isnumeric",{1,1}},{"linaccess_jet_vartype",{1,1}},{"linaccess_jet_typename",{1,1}},{"linaccess_jet_isnull",{1,1}},{"linaccess_jet_isempty",{1,1}},{"linaccess_jet_iserror",{1,1}},{"linaccess_jet_nz",{1,2}},{"linaccess_jet_iif",{3,3}},{"linaccess_jet_choose",{2,1000}},{"linaccess_jet_switch",{2,1000}}};
        if(scalarArities.contains(scalarFunction)) {
            int level=0;qsizetype first=2;QVector<Expression> arguments;
            for(qsizetype index=2;index<expression.size();++index) {
                const bool end=index==expression.size()-1;
                if(end || (level==0 && symbol(expression[index],","))) {
                    if(level || first==index) {if(scalarFunction=="linaccess_jet_cdec") throw VbaRuntimeError(450,"CDec requires one argument");return unknown();}
                    arguments.append(parse(expression.mid(first,index-first),recursion+1));first=index+1;
                } else if(symbol(expression[index],"(")) ++level;
                else if(symbol(expression[index],")")) {if(--level<0) return unknown();}
            }
            const auto arity=scalarArities.value(scalarFunction);
            if(level || arguments.size()<arity.first || arguments.size()>arity.second) {if(scalarFunction=="linaccess_jet_cdec") throw VbaRuntimeError(450,"CDec requires one argument");return unknown();}
            if(scalarFunction=="linaccess_jet_nz" || scalarFunction=="linaccess_jet_iif" ||
               scalarFunction=="linaccess_jet_choose" || scalarFunction=="linaccess_jet_switch") {
                // A condition or index is not a value branch. Check the entire
                // set before converting any branch so raw int64 IIf stays raw.
                const int startValue=scalarFunction=="linaccess_jet_nz" ? 0 : 1;
                const int step=scalarFunction=="linaccess_jet_switch" ? 2 : 1;
                static const QSet<QString> integral{"INTEGER1","INTEGER2","INTEGER4","BOOL","BOOLEAN"};
                QString currency;
                bool compatible=true,floating=false,whole=false;
                for(qsizetype at=startValue;at<arguments.size();at+=step) {
                    const auto& branch=arguments[at];
                    if(branch.type=="CURRENCY_TICKS") currency=branch.type;
                    else if(branch.type=="CURRENCY_REAL") {if(currency.isEmpty()) currency=branch.type;}
                    else if(branch.type=="DOUBLE" || branch.type=="SINGLE_REAL") floating=true;
                    else if(integral.contains(branch.type) || longLiteral(branch)) whole=true;
                    else if(!nullLiteral(branch)) {compatible=false;break;}
                }
                if(compatible && floating && (whole || !currency.isEmpty())) {
                    for(qsizetype at=startValue;at<arguments.size();at+=step)
                        if(!nullLiteral(arguments[at])) asDouble(arguments[at]);
                } else if(compatible && !currency.isEmpty()) for(qsizetype at=startValue;at<arguments.size();at+=step) {
                    auto& branch=arguments[at];
                    if(!integral.contains(branch.type) && !longLiteral(branch)) continue;
                    const auto kind=branch.type.isEmpty() ? QString("INTEGER4") : branch.type;
                    branch.code=call("linaccess_jet_currency_field_store",{{Token::String,currency},{Token::Other,","},{Token::String,kind}},branch.code);
                    branch.type=currency;
                }
            }
            static const QSet<QString> typed{"DECIMAL_EXACT","CURRENCY_TICKS","CURRENCY_REAL","DATETIME","SINGLE_REAL","INTEGER1","INTEGER2","INTEGER4","BOOL","BOOLEAN","DOUBLE"};
            QVector<Token> code;QStringList types;bool proven=false;
            for(auto& argument:arguments) {
                if(argument.code.size()==1 && argument.code.front().kind==Token::Word &&
                    (argument.code.front().value.compare("true",Qt::CaseInsensitive)==0 || argument.code.front().value.compare("false",Qt::CaseInsensitive)==0)) argument.type="BOOLEAN";
                if(!code.isEmpty()) code.append({Token::Other,","});code+=argument.code;
                const auto type=typed.contains(argument.type) ? argument.type : QString{};types.append(type);proven|=!type.isEmpty();
            }
            static const QMap<QString,QString> calendarTypes{{"linaccess_jet_datevalue","DATETIME"},{"linaccess_jet_timevalue","DATETIME"},{"linaccess_jet_dateadd","DATETIME"},{"linaccess_jet_dateserial","DATETIME"},{"linaccess_jet_timeserial","DATETIME"},{"linaccess_jet_cdate","DATETIME"},{"linaccess_jet_cvdate","DATETIME"},{"linaccess_jet_datepart","INTEGER2"},{"linaccess_jet_datediff","INTEGER4"},{"linaccess_jet_year","INTEGER2"},{"linaccess_jet_month","INTEGER2"},{"linaccess_jet_day","INTEGER2"},{"linaccess_jet_hour","INTEGER2"},{"linaccess_jet_minute","INTEGER2"},{"linaccess_jet_second","INTEGER2"},{"linaccess_jet_weekday","INTEGER2"},{"linaccess_jet_monthname","TEXT"},{"linaccess_jet_weekdayname","TEXT"}};
            static const QSet<QString> doubleFunctions{"linaccess_jet_val","linaccess_jet_sqr","linaccess_jet_exp","linaccess_jet_log","linaccess_jet_sin","linaccess_jet_cos","linaccess_jet_tan","linaccess_jet_atn","linaccess_jet_fv","linaccess_jet_pv","linaccess_jet_pmt","linaccess_jet_nper","linaccess_jet_rate","linaccess_jet_sln","linaccess_jet_syd","linaccess_jet_ddb","linaccess_jet_ipmt","linaccess_jet_ppmt"};
            static const QMap<QString,QString> numericConversionTypes{{"linaccess_jet_cdec","DECIMAL_EXACT"},{"linaccess_jet_cbool","BOOLEAN"},{"linaccess_jet_cbyte","INTEGER1"},{"linaccess_jet_cint","INTEGER2"},{"linaccess_jet_clng","INTEGER4"},{"linaccess_jet_csng","SINGLE_REAL"},{"linaccess_jet_cdbl","DOUBLE"}};
            static const QMap<QString,QString> characterTypes{{"linaccess_jet_hex","TEXT"},{"linaccess_jet_oct","TEXT"},{"linaccess_jet_space","TEXT"},{"linaccess_jet_string","TEXT"},{"linaccess_jet_asc","INTEGER2"},{"linaccess_jet_ascw","INTEGER2"},{"linaccess_jet_chr","TEXT"},{"linaccess_jet_chrw","TEXT"},{"linaccess_jet_len","INTEGER4"},{"linaccess_jet_lenb","INTEGER4"},{"linaccess_jet_rgb","INTEGER4"},{"linaccess_jet_qbcolor","INTEGER4"},{"linaccess_jet_partition","TEXT"},{"linaccess_jet_isnumeric","BOOLEAN"},{"linaccess_jet_vartype","INTEGER2"},{"linaccess_jet_typename","TEXT"},{"linaccess_jet_isnull","BOOLEAN"},{"linaccess_jet_isempty","BOOLEAN"},{"linaccess_jet_iserror","BOOLEAN"}};
            auto resultType=characterTypes.contains(scalarFunction) ? characterTypes.value(scalarFunction) : numericConversionTypes.contains(scalarFunction) ? numericConversionTypes.value(scalarFunction) : doubleFunctions.contains(scalarFunction) ? QString("DOUBLE") : calendarTypes.contains(scalarFunction) ? calendarTypes.value(scalarFunction)
                : (scalarFunction=="linaccess_jet_instr" || scalarFunction=="linaccess_jet_instrrev") ? QString("INTEGER4") : scalarFunction=="linaccess_jet_strcomp" ? QString("INTEGER2") : QString("TEXT");
            if(scalarFunction=="linaccess_jet_cvar") resultType=arguments[0].type=="BOOL" ? QString("BOOLEAN") : arguments[0].type;
            if(QSet<QString>{"linaccess_jet_iif","linaccess_jet_choose","linaccess_jet_switch"}.contains(scalarFunction)) {
                resultType.clear();bool compatible=true,valueType=false;
                for(qsizetype at=1;at<arguments.size();at+=(scalarFunction=="linaccess_jet_switch" ? 2 : 1)) {
                    const auto& branch=arguments[at];if(nullLiteral(branch)) continue;
                    const auto kind=branch.type=="BOOL" ? QString("BOOLEAN") : !branch.type.isEmpty() ? branch.type : branch.code.size()==1 && branch.code.front().kind==Token::String && !branch.code.front().dateLiteral ? QString("TEXT") : QString{};
                    valueType|=typed.contains(kind);
                    if(kind.isEmpty()) compatible=false;
                    else if(resultType.isEmpty()) resultType=kind;
                    else {const auto common=commonValueType(resultType,kind);if(common.isEmpty()) compatible=false;else resultType=common;}
                }
                if(!compatible) resultType.clear();
                // Raw IIf already preserves arbitrary SQLite int64 branch values.
                // A Boolean condition alone does not require rebinding its values.
                if(scalarFunction=="linaccess_jet_iif" && !valueType && arguments[0].type!="DATETIME") proven=false;
            }
            else if(scalarFunction=="linaccess_jet_nz") {
                const auto kind=[](const Expression& value) {if(value.type=="BOOL") return QString("BOOLEAN");if(!value.type.isEmpty()) return value.type;return value.code.size()==1 && value.code.front().kind==Token::String && !value.code.front().dateLiteral ? QString("TEXT") : QString{};};
                const auto first=kind(arguments[0]);const auto fallback=arguments.size()==1 ? QString("TEXT") : kind(arguments[1]);
                const auto common=commonValueType(first,fallback);resultType=!common.isEmpty() ? common : nullLiteral(arguments[0]) ? fallback : arguments.size()==2 && nullLiteral(arguments[1]) ? first : QString{};
            }
            else if(scalarFunction=="linaccess_jet_ccur") resultType=types.value(0)=="CURRENCY_TICKS" ? "CURRENCY_TICKS" : "CURRENCY_REAL";
            else if(scalarFunction=="linaccess_jet_sgn") resultType="INTEGER2";
            else if(QSet<QString>{"linaccess_jet_abs","linaccess_jet_int","linaccess_jet_fix","linaccess_jet_round"}.contains(scalarFunction)) {
                const auto input=types.value(0);
                resultType=input=="BOOL" || input=="BOOLEAN" ? "INTEGER2" : input.isEmpty() || input=="DATETIME" ? "DOUBLE" : input;
                if(scalarFunction=="linaccess_jet_abs" && !proven) resultType.clear();
            }
            if(resultType.isEmpty()) for(const auto& argument:arguments) if(argument.type=="DECIMAL_EXACT" || argument.type=="CURRENCY_TICKS") throw VbaRuntimeError(3251,"Mixed Decimal SQL result has no uniform proven type");
            // Keep SQLite's exact untyped int64 ABS behavior; proven VBA inputs
            // instead retain checked Integer/Long overflow and native subtypes.
            const auto rawFunction=function=="abs" && !proven ? QString("abs") : scalarFunction;
            return {resultType,proven ? call(scalarFunction+"_typed",{{Token::String,types.join(',')}},code) : call(rawFunction,code)};
        }
        if(QSet<QString>{"linaccess_jet_iif_typed","linaccess_jet_choose_typed","linaccess_jet_switch_typed"}.contains(function)) {
            QVector<QVector<Token>> parts;qsizetype first=2;int depth=0;
            for(qsizetype at=2;at<expression.size();++at) {
                if((!depth && symbol(expression[at],",")) || at==expression.size()-1) {parts.append(expression.mid(first,at-first));first=at+1;}
                else if(symbol(expression[at],"(")) ++depth;else if(symbol(expression[at],")")) --depth;
            }
            if(parts.size()>=3 && parts[0].size()==1 && parts[0][0].kind==Token::String) {
                const auto descriptors=parts[0][0].value.split(',');QString result;bool compatible=descriptors.size()==parts.size()-1;
                for(qsizetype at=2;at<parts.size();at+=(function=="linaccess_jet_switch_typed" ? 2 : 1)) {
                    if(nullLiteral(Expression{{},parts[at]})) continue;
                    auto kind=descriptors.value(at-1);if(kind=="BOOL") kind="BOOLEAN";
                    if(kind.isEmpty()) {const auto branch=parse(parts[at],recursion+1);kind=branch.type;if(kind.isEmpty() && parts[at].size()==1 && parts[at][0].kind==Token::String && !parts[at][0].dateLiteral) kind="TEXT";}
                    if(kind.isEmpty()) compatible=false;
                    else if(result.isEmpty()) result=kind;
                    else {const auto common=commonValueType(result,kind);if(common.isEmpty()) compatible=false;else result=common;}
                }
                return {compatible ? result : QString{},expression};
            }
            return unknown();
        }
        if(function=="linaccess_jet_nz_typed") {
            QVector<QVector<Token>> parts;qsizetype first=2;int depth=0;
            for(qsizetype at=2;at<expression.size();++at) {
                if((!depth && symbol(expression[at],",")) || at==expression.size()-1) {parts.append(expression.mid(first,at-first));first=at+1;}
                else if(symbol(expression[at],"(")) ++depth;else if(symbol(expression[at],")")) --depth;
            }
            if((parts.size()==2 || parts.size()==3) && parts[0].size()==1 && parts[0][0].kind==Token::String) {
                const auto descriptors=parts[0][0].value.split(',');
                if(descriptors.size()==parts.size()-1) {
                    const auto canonical=[](QString type) {return type=="BOOL" ? QString("BOOLEAN") : type;};
                    const auto firstType=canonical(descriptors[0]),fallback=parts.size()==2 ? QString("TEXT") : canonical(descriptors[1]);
                    const bool firstNull=nullLiteral(Expression{{},parts[1]}),secondNull=parts.size()==3 && nullLiteral(Expression{{},parts[2]});
                    const auto common=commonValueType(firstType,fallback);return {!common.isEmpty() ? common : firstNull ? fallback : secondNull ? firstType : QString{},expression};
                }
            }
            return unknown();
        }
        if(function!="ccur" && function!="sum" && function!="cast") {
            QVector<Token> code{expression[0],expression[1]}; int level=0; qsizetype first=2;
            for(qsizetype index=2;index<expression.size();++index) {
                const bool end=index==expression.size()-1;
                if(end || (level==0 && symbol(expression[index],","))) {
                    auto argument=expression.mid(first,index-first);
                    if(!argument.isEmpty() && argument.front().kind==Token::Word && argument.front().value.compare("DISTINCT",Qt::CaseInsensitive)==0) {
                        code.append(argument.takeFirst());
                    }
                    const auto parsed=parse(argument,recursion+1);
                    if(functions.contains(function) && (parsed.type=="CURRENCY_TICKS" || parsed.type=="CURRENCY_REAL")) {
                        const auto ticks=parsed.type=="CURRENCY_TICKS" ? QStringLiteral("1") : QStringLiteral("0");
                        code+=call("linaccess_vba_arg_currency",{{Token::Other,ticks}},parsed.code);
                    } else {
                        if((parsed.type=="DECIMAL_EXACT" || parsed.type=="CURRENCY_TICKS") && function!="count" && !(function.endsWith("_typed") && scalarArities.contains(function.left(function.size()-6)))) throw VbaRuntimeError(3251,"Decimal SQL aggregate/function requires an exact native adapter");
                        code+=parsed.code;
                    }
                    code.append(expression[index]); first=index+1;
                } else if(symbol(expression[index],"(")) ++level;
                else if(symbol(expression[index],")")) --level;
            }
            expression=std::move(code);
        }
        if(functions.contains(function)) {
            static const QMap<QString,QString> nativeTypes{{"currency","CURRENCY_TICKS"},{"date","DATETIME"},
                {"string","TEXT"},{"boolean","BOOLEAN"},{"byte","INTEGER1"},{"integer","INTEGER2"},{"long","INTEGER4"},
                {"double","DOUBLE"}};
            const auto declared=functions.value(function),type=nativeTypes.value(declared);
            if(!type.isEmpty()) {
                if(declared=="currency") expression[0].value="linaccess_vba_currency_"+function;
                QVector<Token> guarded{{Token::Word,"linaccess_vba_result"},{Token::Other,"("},{Token::String,function},
                    {Token::Other,","},{Token::String,declared},{Token::Other,","}};
                guarded+=expression; guarded.append({Token::Other,")"}); return {type,guarded};
            }
        }
        const QSet<QString> dates{"linaccess_jet_date_add_1","linaccess_jet_date_add_2","linaccess_jet_date_add_3","linaccess_jet_date_subtract_1","linaccess_jet_date_subtract_2","linaccess_jet_date_subtract_3","dateserial","timeserial","cdate","cvdate","linaccess_jet_dateserial","linaccess_jet_timeserial","linaccess_jet_cdate","linaccess_jet_cvdate","datevalue","linaccess_jet_datevalue","timevalue","linaccess_jet_timevalue","dateadd","linaccess_jet_dateadd","datevalue","linaccess_jet_datevalue","timevalue","linaccess_jet_timevalue","date","time","now","linaccess_jet_datevalue_typed","linaccess_jet_timevalue_typed","linaccess_jet_dateadd_typed","linaccess_jet_dateserial_typed","linaccess_jet_timeserial_typed","linaccess_jet_cdate_typed","linaccess_jet_cvdate_typed"};
        static const QMap<QString,QString> conversionTypes{{"linaccess_jet_cdec","DECIMAL_EXACT"},{"linaccess_jet_cdec_typed","DECIMAL_EXACT"},{"val","DOUBLE"},{"linaccess_jet_val","DOUBLE"},{"linaccess_jet_val_typed","DOUBLE"},{"cbool","BOOLEAN"},{"linaccess_jet_cbool","BOOLEAN"},{"cbyte","INTEGER1"},{"linaccess_jet_cbyte","INTEGER1"},{"cint","INTEGER2"},{"linaccess_jet_cint","INTEGER2"},{"clng","INTEGER4"},{"linaccess_jet_clng","INTEGER4"},{"csng","SINGLE_REAL"},{"linaccess_jet_csng","SINGLE_REAL"},{"cdbl","DOUBLE"},{"linaccess_jet_cdbl","DOUBLE"},{"linaccess_jet_datepart_typed","INTEGER2"},{"linaccess_jet_datediff_typed","INTEGER4"},{"linaccess_jet_year_typed","INTEGER2"},{"linaccess_jet_month_typed","INTEGER2"},{"linaccess_jet_day_typed","INTEGER2"},{"linaccess_jet_hour_typed","INTEGER2"},{"linaccess_jet_minute_typed","INTEGER2"},{"linaccess_jet_second_typed","INTEGER2"},{"linaccess_jet_weekday_typed","INTEGER2"},{"linaccess_jet_date_equal","BOOLEAN"},{"linaccess_jet_date_not_equal","BOOLEAN"},{"linaccess_jet_date_less","BOOLEAN"},{"linaccess_jet_date_less_equal","BOOLEAN"},{"linaccess_jet_date_greater","BOOLEAN"},{"linaccess_jet_date_greater_equal","BOOLEAN"},{"linaccess_jet_sqr_typed","DOUBLE"},{"linaccess_jet_exp_typed","DOUBLE"},{"linaccess_jet_log_typed","DOUBLE"},{"linaccess_jet_sin_typed","DOUBLE"},{"linaccess_jet_cos_typed","DOUBLE"},{"linaccess_jet_tan_typed","DOUBLE"},{"linaccess_jet_atn_typed","DOUBLE"},{"linaccess_jet_cbool_typed","BOOLEAN"},{"linaccess_jet_cbyte_typed","INTEGER1"},{"linaccess_jet_cint_typed","INTEGER2"},{"linaccess_jet_clng_typed","INTEGER4"},{"linaccess_jet_csng_typed","SINGLE_REAL"},{"linaccess_jet_cdbl_typed","DOUBLE"},{"linaccess_jet_hex_typed","TEXT"},{"linaccess_jet_oct_typed","TEXT"},{"linaccess_jet_space_typed","TEXT"},{"linaccess_jet_string_typed","TEXT"},{"linaccess_jet_asc_typed","INTEGER2"},{"linaccess_jet_ascw_typed","INTEGER2"},{"linaccess_jet_chr_typed","TEXT"},{"linaccess_jet_chrw_typed","TEXT"},{"linaccess_jet_hex_string_typed","TEXT"},{"linaccess_jet_oct_string_typed","TEXT"},{"linaccess_jet_space_string_typed","TEXT"},{"linaccess_jet_string_string_typed","TEXT"},{"linaccess_jet_chr_string_typed","TEXT"},{"linaccess_jet_chrw_string_typed","TEXT"},{"linaccess_jet_len_typed","INTEGER4"},{"linaccess_jet_lenb_typed","INTEGER4"},{"linaccess_jet_fv_typed","DOUBLE"},{"linaccess_jet_pv_typed","DOUBLE"},{"linaccess_jet_pmt_typed","DOUBLE"},{"linaccess_jet_nper_typed","DOUBLE"},{"linaccess_jet_rate_typed","DOUBLE"},{"linaccess_jet_sln_typed","DOUBLE"},{"linaccess_jet_syd_typed","DOUBLE"},{"linaccess_jet_ddb_typed","DOUBLE"},{"linaccess_jet_ipmt_typed","DOUBLE"},{"linaccess_jet_ppmt_typed","DOUBLE"},{"linaccess_jet_rgb_typed","INTEGER4"},{"linaccess_jet_qbcolor_typed","INTEGER4"},{"linaccess_jet_partition_typed","TEXT"},{"linaccess_jet_ccur_typed","CURRENCY_REAL"},{"linaccess_jet_sgn_typed","INTEGER2"},{"linaccess_jet_isnumeric_typed","BOOLEAN"},{"linaccess_jet_vartype_typed","INTEGER2"},{"linaccess_jet_typename_typed","TEXT"},{"linaccess_jet_bool_and","BOOLEAN"},{"linaccess_jet_bool_or","BOOLEAN"},{"linaccess_jet_bool_xor","BOOLEAN"},{"linaccess_jet_bool_eqv","BOOLEAN"},{"linaccess_jet_bool_imp","BOOLEAN"},{"linaccess_jet_bool_not","BOOLEAN"},{"linaccess_jet_bool_equal","BOOLEAN"},{"linaccess_jet_bool_not_equal","BOOLEAN"},{"linaccess_jet_bool_less","BOOLEAN"},{"linaccess_jet_bool_less_equal","BOOLEAN"},{"linaccess_jet_bool_greater","BOOLEAN"},{"linaccess_jet_bool_greater_equal","BOOLEAN"},{"linaccess_jet_boolean_result","BOOLEAN"},{"linaccess_jet_isnull_typed","BOOLEAN"},{"linaccess_jet_isempty_typed","BOOLEAN"},{"linaccess_jet_iserror_typed","BOOLEAN"}};
        if(QSet<QString>{"linaccess_jet_abs_typed","linaccess_jet_int_typed","linaccess_jet_fix_typed","linaccess_jet_round_typed"}.contains(function) && expression.size()>=6 && expression[2].kind==Token::String) {
            const auto input=expression[2].value.section(',',0,0);
            static const QSet<QString> numeric{"DECIMAL_EXACT","CURRENCY_TICKS","INTEGER1","INTEGER2","INTEGER4","SINGLE_REAL","DOUBLE","CURRENCY_REAL"};
            const auto result=input=="BOOL" || input=="BOOLEAN" ? QString("INTEGER2") : numeric.contains(input) ? input : QString("DOUBLE");
            return {result,expression};
        }
        const auto conversionType=conversionTypes.value(function);
        const bool statistic=function=="var" || function=="stdev" || function=="varp" || function=="stdevp" || function=="linaccess_jet_var" || function=="linaccess_jet_stdev" || function=="linaccess_jet_varp" || function=="linaccess_jet_stdevp";
        const bool fileLength=function=="filelen" || function=="linaccess_jet_filelen";
        const bool countAggregate=function=="count";
        if(countAggregate || !conversionType.isEmpty() || statistic || dates.contains(expression.front().value.toCaseFolded()) || fileLength || function=="filedatetime" || function=="linaccess_jet_filedatetime") {
            if((function=="date" || function=="time" || function=="now") && expression.size()!=3) throw VbaRuntimeError(450,"Clock SQL function requires no arguments");
            int depth=0;
            for(qsizetype index=1;index<expression.size();++index) {
                if(symbol(expression[index],"(")) ++depth;
                else if(symbol(expression[index],")")) { if(--depth==0 && index!=expression.size()-1) return unknown(); }
            }
            if(depth==0) return {countAggregate ? "INTEGER4" : !conversionType.isEmpty() ? conversionType : statistic ? "DOUBLE" : fileLength ? "INTEGER4" : expression.front().value.compare("linaccess_jet_date_subtract_3",Qt::CaseInsensitive)==0 ? "DOUBLE" : "DATETIME",expression};
            return unknown();
        }
        const bool currency=expression.front().value.compare("CCur",Qt::CaseInsensitive)==0,sum=expression.front().value.compare("Sum",Qt::CaseInsensitive)==0;
        if(!currency && !sum) return unknown();
        nesting=0;
        for(qsizetype i=1;i<expression.size();++i) {
            if(symbol(expression[i],"(")) ++nesting;
            else if(symbol(expression[i],")")) { if(--nesting==0 && i!=expression.size()-1) return unknown(); }
            else if(nesting==1 && symbol(expression[i],",")) return unknown();
        }
        if(nesting) return unknown();
        auto argument=parse(expression.mid(2,expression.size()-3),recursion+1);
        if(sum && argument.type=="CURRENCY_TICKS") return {"CURRENCY_TICKS",call("linaccess_jet_currency_sum_ticks",argument.code)};
        if(sum && argument.type=="DECIMAL_EXACT") return {"DECIMAL_EXACT",call("linaccess_jet_decimal_sum",argument.code)};
        if(sum && argument.type!="CURRENCY_REAL") {
            if(argument.type=="DATETIME") return {{},call("linaccess_jet_date_sum",argument.code)};
            return {argument.type=="DOUBLE" ? "DOUBLE" : QString{},call(expression.front().value,argument.code)};
        }
        return {"CURRENCY_REAL",call(sum ? QString("linaccess_jet_currency_sum") : expression.front().value,argument.code)};
    };
    qsizetype first=start+1;
    if(word(first,"DISTINCT") || word(first,"DISTINCTROW") || word(first,"ALL")) ++first;
    if(word(first,"TOP")){first+=2;if(word(first,"PERCENT"))++first;}
    struct Rewrite { qsizetype first,last; QVector<Token> code; };
    QVector<Rewrite> rewrites; QVector<QString> result; depth=0;
    for(qsizetype i=first;i<=tokens.size();++i) {
        const bool end=i==tokens.size() || (depth==0 && (word(i,"FROM") || word(i,"INTO") || word(i,"WHERE") || word(i,"ORDER") || word(i,"GROUP") || word(i,"HAVING") || symbol(tokens[i],";")));
        if(end || (depth==0 && symbol(tokens[i],","))) {
            auto expression=tokens.mid(first,i-first); QVector<Token> alias;
            if(expression.size()>=3 && expression[expression.size()-2].kind==Token::Word && expression[expression.size()-2].value.compare("AS",Qt::CaseInsensitive)==0 && name(expression.back())) { alias=expression.mid(expression.size()-2); expression.resize(expression.size()-2); }
            if((expression.size()==1 && symbol(expression.front(),"*")) || (expression.size()>=3 && symbol(expression.back(),"*") && symbol(expression[expression.size()-2],"."))) return {};
            // Expansion already validated the exact input and selected the checked
            // aggregate. Keep its generated CASE intact and bind the output type.
            const bool generatedTickSum=crosstab.summation && crosstab.type=="CURRENCY_TICKS" && result.size()>=crosstab.rowHeadings;
            auto parsed=generatedTickSum ? Expression{crosstab.type,expression} : parse(expression,0);
            if(parsed.type=="DECIMAL_EXACT" && alias.size()==2) {
                const auto key=alias.back().value.toCaseFolded();if(resolvedFields.contains(key)) throw VbaRuntimeError(3251,"Decimal result alias collides with a source field or earlier alias");resolvedFields.insert(key,parsed.type);
            }
            else if(alias.size()==2 && nativeAliasTypes.contains(parsed.type)) {
                const auto key=alias.back().value.toCaseFolded();
                if(aliasCounts.value(key)==1 && !fields.contains(key)) resolvedFields.insert(key,parsed.type);
            }
            auto direct=expression;
            while(direct.size()>=3 && symbol(direct.front(),"(") && symbol(direct.back(),")")) {
                int level=0;qsizetype close=-1;
                for(qsizetype token=0;token<direct.size();++token) {if(symbol(direct[token],"(")) ++level;else if(symbol(direct[token],")") && --level==0) {close=token;break;}}
                if(close!=direct.size()-1) break;direct=direct.mid(1,direct.size()-2);
            }
            if(parsed.type.isEmpty() && direct.size()==1 && name(direct.front())) {
                static const QMap<QString,QString> numericParameters{{"byte","INTEGER1"},{"short","INTEGER2"},{"integer","INTEGER4"},{"long","INTEGER4"},{"single","SINGLE_REAL"},{"double","DOUBLE"},{"boolean","BOOLEAN"},{"yesno","BOOLEAN"}};
                for(const auto& parameter:parameters) if(parameter.name.compare(direct.front().value,Qt::CaseInsensitive)==0) {parsed.type=numericParameters.value(parameter.type);break;}
            }
            result.append(parsed.type);
            if(alias.isEmpty() && std::any_of(parsed.code.cbegin(),parsed.code.cend(),[](const Token& token) {
                return token.kind==Token::Word && token.value.startsWith("linaccess_");
            })) {
                const auto fieldLabel=expression.size()==1 && name(expression.front()) ? expression.front().value : expression.size()==3 && name(expression.front()) && symbol(expression[1],".") && name(expression.back()) ? expression.back().value : renderJetTokens(expression);
                alias={{Token::Word,"AS"},{Token::Identifier,fieldLabel}};
            }
            parsed.code+=alias; rewrites.append({first,i,parsed.code}); first=i+1;
            if(end) break;
        } else if(symbol(tokens[i],"(")) ++depth;
        else if(symbol(tokens[i],")")) --depth;
    }
    for(auto it=rewrites.crbegin();it!=rewrites.crend();++it) replaceTokens(tokens,it->first,it->last,it->code);
    return result;
}

void adaptTypedNumericPredicates(QVector<Token>& tokens,qsizetype start,const QVector<AccessQueryParameter>& parameters,const QMap<QString,QString>& fields,const QMap<QString,QString>& functions) {
    if(start>=tokens.size() || tokens[start].kind!=Token::Word || tokens[start].value.compare("SELECT",Qt::CaseInsensitive)!=0) return;
    const auto word=[&](qsizetype at,const char* name) {return at<tokens.size() && tokens[at].kind==Token::Word && tokens[at].value.compare(name,Qt::CaseInsensitive)==0;};
    QVector<QPair<qsizetype,qsizetype>> clauses;int depth=0;
    for(qsizetype at=start+1;at<tokens.size();++at) {
        if(symbol(tokens[at],"(")) {++depth;continue;}if(symbol(tokens[at],")")) {--depth;continue;}
        const bool join=word(at,"ON") && fields.values().contains("CURRENCY_TICKS");
        if(!join && (depth || (!word(at,"WHERE") && !word(at,"HAVING")))) continue;
        const auto first=at+1;qsizetype last=first;int inner=0;
        for(;last<tokens.size();++last) {
            if(symbol(tokens[last],"(")) ++inner;
            else if(symbol(tokens[last],")")) { if(join && !inner) break; --inner; }
            else if(!inner) {
                if(word(last,"GROUP") || word(last,"HAVING") || word(last,"ORDER") || word(last,"LIMIT")
                   || word(last,"UNION") || word(last,"INTERSECT") || word(last,"EXCEPT") || symbol(tokens[last],";")) break;
                if(join && (word(last,"WHERE") || symbol(tokens[last],",") || word(last,"JOIN")
                   || word(last,"INNER") || word(last,"CROSS") || word(last,"FULL")
                   || ((word(last,"LEFT") || word(last,"RIGHT")) && (word(last+1,"JOIN") || word(last+1,"OUTER"))))) break;
            }
        }
        if(last>first) clauses.append({first,last});at=last-1;
    }
    for(auto clause=clauses.crbegin();clause!=clauses.crend();++clause) {
        QVector<Token> projection{{Token::Word,"SELECT"}};projection+=tokens.mid(clause->first,clause->second-clause->first);
        const auto predicateTypes=typedProjectionExpressions(projection,0,parameters,fields,functions,true,true);
        if(predicateTypes.value(0)=="DECIMAL_EXACT") throw VbaRuntimeError(3251,"Decimal criteria require explicit Boolean conversion");
        if(projection.size()>=3 && projection[projection.size()-2].kind==Token::Word && projection[projection.size()-2].value=="AS") projection.resize(projection.size()-2);
        replaceTokens(tokens,clause->first,clause->second,projection.mid(1));
    }
    // Preserve proven string-argument kinds in actual grouping/sort keys too.
    // numericOnly retains the existing Date/Currency operator guards.
    clauses.clear();depth=0;
    for(qsizetype at=start+1;at<tokens.size();++at) {
        if(symbol(tokens[at],"(")) {++depth;continue;}if(symbol(tokens[at],")")) {--depth;continue;}
        if(depth || (!word(at,"GROUP") && !word(at,"ORDER")) || !word(at+1,"BY")) continue;
        const auto first=at+2;qsizetype last=first;int inner=0;
        for(;last<tokens.size();++last) {
            if(symbol(tokens[last],"(")) ++inner;else if(symbol(tokens[last],")")) --inner;
            else if(inner==0 && (word(last,"HAVING") || word(last,"ORDER") || word(last,"LIMIT") || word(last,"UNION") || word(last,"INTERSECT") || word(last,"EXCEPT") || symbol(tokens[last],";"))) break;
        }
        if(last>first) clauses.append({first,last});at=last-1;
    }
    for(auto clause=clauses.crbegin();clause!=clauses.crend();++clause) {
        QVector<QPair<qsizetype,qsizetype>> terms;qsizetype first=clause->first;int level=0;
        for(qsizetype at=first;at<=clause->second;++at) {
            if(at==clause->second || (level==0 && symbol(tokens[at],","))) {terms.append({first,at});first=at+1;}
            else if(symbol(tokens[at],"(")) ++level;else if(symbol(tokens[at],")")) --level;
        }
        for(auto term=terms.crbegin();term!=terms.crend();++term) {
            auto expression=tokens.mid(term->first,term->second-term->first);QVector<Token> direction;
            if(expression.size()>1 && expression.back().kind==Token::Word && (expression.back().value.compare("ASC",Qt::CaseInsensitive)==0 || expression.back().value.compare("DESC",Qt::CaseInsensitive)==0)) direction.append(expression.takeLast());
            QVector<Token> projection{{Token::Word,"SELECT"}};projection+=expression;
            (void)typedProjectionExpressions(projection,0,parameters,fields,functions,true);
            if(projection.size()>=3 && projection[projection.size()-2].kind==Token::Word && projection[projection.size()-2].value=="AS") projection.resize(projection.size()-2);
            auto code=projection.mid(1);code+=direction;replaceTokens(tokens,term->first,term->second,code);
        }
    }
}
void preserveQualifiedProjectionNames(QVector<Token>& tokens,qsizetype start,bool allowCollisions) {
    const auto word=[&](qsizetype i,const char* value) {
        return i<tokens.size() && tokens[i].kind==Token::Word && tokens[i].value.compare(value,Qt::CaseInsensitive)==0;
    };
    const auto name=[](const Token& token) { return token.kind==Token::Word || token.kind==Token::Identifier; };
    if (!word(start,"SELECT")) return;
    qsizetype first=start+1;
    allowCollisions &= !word(first,"DISTINCTROW");
    if (word(first,"DISTINCT") || word(first,"DISTINCTROW") || word(first,"ALL")) ++first;
    if (word(first,"TOP")){first+=2;if(word(first,"PERCENT"))++first;}
    struct Label {qsizetype end;QString label,owner;};
    QVector<Label> aliases;
    QSet<QString> otherLabels;
    bool unknownLabel=false;
    int depth=0;
    const auto projection=[&](qsizetype end) {
        const auto qualified=[&] {
            if(end-first!=3 && end-first!=5)return false;
            for(auto i=first;i<end;++i)if((i-first)%2==0 ? !name(tokens[i]) : !symbol(tokens[i],"."))return false;
            return true;
        };
        if(qualified()) {
            const auto field=tokens[end-1].value;
            // A two-part qualified field can acquire a checked Access label.
            // Three-part logical origins and identifiers containing a dot
            // retain the established last-component behavior.
            const auto owner=end-first==3&&!tokens[first].value.contains('.')&&!field.contains('.')?tokens[first].value:QString{};
            aliases.append({end,field,owner});return;
        }
        if(end-first==1&&name(tokens[first]))otherLabels.insert(tokens[first].value.toCaseFolded());
        else if(end-first>=3&&word(end-2,"AS")&&name(tokens[end-1]))otherLabels.insert(tokens[end-1].value.toCaseFolded());
        else unknownLabel=true; // wildcard, calculation or implicit alias
    };
    for (qsizetype i=first;i<=tokens.size();++i) {
        if (i==tokens.size() || (depth==0 && (word(i,"FROM") || word(i,"WHERE") || word(i,"ORDER") || word(i,"UNION") || symbol(tokens[i],";")))) {
            projection(i); break;
        }
        if (depth==0 && symbol(tokens[i],",")) { projection(i); first=i+1; }
        else if (symbol(tokens[i],"(")) ++depth;
        else if (symbol(tokens[i],")")) --depth;
    }
    // Access 2003 qualifies colliding unaliased direct fields from different
    // sources (e.g. Left.ID and Right.ID). Only qualify a group if every
    // participant has a known, distinct owner and all new labels are unique;
    // explicit duplicate aliases and unknown/wildcard labels stay guarded.
    if(allowCollisions&&!unknownLabel) {
        QMap<QString,QVector<qsizetype>> groups;QSet<QString> occupied=otherLabels;
        for(qsizetype i=0;i<aliases.size();++i){const auto key=aliases[i].label.toCaseFolded();groups[key].append(i);occupied.insert(key);}
        for(auto it=groups.cbegin();it!=groups.cend();++it) {
            if(it.value().size()<2||otherLabels.contains(it.key()))continue;
            QSet<QString> proposed;bool valid=true;
            for(const auto index:it.value()) {
                const auto& alias=aliases[index];const auto candidate=(alias.owner+'.'+alias.label).toCaseFolded();
                if(alias.owner.isEmpty()||occupied.contains(candidate)||proposed.contains(candidate)){valid=false;break;}
                proposed.insert(candidate);
            }
            if(!valid)continue;
            for(const auto index:it.value())aliases[index].label=aliases[index].owner+'.'+aliases[index].label;
            occupied.unite(proposed);
        }
    }
    // Explicit labels prevent SQLite's nested RIGHT JOIN rewrite from leaking
    // private duplicate-column suffixes (e.g. id:1) through saved-query views.
    for (auto i=aliases.size();i>0;--i) {
        const auto& alias=aliases[i-1];
        tokens.insert(alias.end,{Token::Word,"AS"});
        tokens.insert(alias.end+1,{Token::Identifier,alias.label});
    }
}
struct TopOneCandidate { QString source; QString table; QString column; };
QString renderJetTokens(const QVector<Token>& tokens) {
    QStringList text;
    for (const auto& token : tokens) {
        if (token.kind==Token::String) text.append(literal(token.value));
        else if (token.kind==Token::Identifier) { auto value=token.value; value.replace(']',"]]"); text.append('['+value+']'); }
        else text.append(token.value);
    }
    return text.join(' ');
}
struct ColumnOrigin { QString label,table,column; QVector<QPair<QString,QString>> logical; bool physicalProven{}; };
// Inspect stored view text before asking SQLite to expand it. SQLite 3.45 can
// crash while preparing nested outer joins with an unresolved dependency.
// This check does not prepare a view or evaluate any user expression.
bool missingSqlDependency(QSqlDatabase db,const QString& sql,QSet<QString> visiting={});
bool missingSourceDependency(QSqlDatabase db,const QString& source,QSet<QString> visiting={}) {
    const auto key=source.toCaseFolded();
    if (visiting.contains(key) || visiting.size()>=64) return false;
    visiting.insert(key);
    if (key=="sqlite_master" || key=="sqlite_schema" || key=="sqlite_temp_master" || key=="sqlite_temp_schema") return false;
    QSqlQuery schema(db);
    schema.prepare("SELECT type,sql FROM temp.sqlite_master WHERE name=? COLLATE NOCASE UNION ALL SELECT type,sql FROM main.sqlite_master WHERE name=? COLLATE NOCASE LIMIT 1");
    schema.addBindValue(source); schema.addBindValue(source);
    if (!schema.exec()) return false;
    if (!schema.next()) return true;
    const auto type=schema.value(0).toString(), text=schema.value(1).toString();
    schema.finish();
    return type=="view" && missingSqlDependency(db,text,visiting);
}
bool missingSqlDependency(QSqlDatabase db,const QString& sql,QSet<QString> visiting) {
    const auto tokens=tokenize(sql,true);
    // CTE names have lexical scope. Leave those statements to SQLite rather
    // than mistake a local relation for an absent persistent table.
    for (const auto& token:tokens)
        if (token.kind==Token::Word && token.value.compare("WITH",Qt::CaseInsensitive)==0) return false;
    for (qsizetype i=0;i<tokens.size();++i) {
        if (tokens[i].kind!=Token::Word || (tokens[i].value.compare("FROM",Qt::CaseInsensitive)!=0 && tokens[i].value.compare("JOIN",Qt::CaseInsensitive)!=0)) continue;
        auto next=i+1;
        while (next<tokens.size() && symbol(tokens[next],"(")) ++next;
        if (next>=tokens.size() || (tokens[next].kind!=Token::Word && tokens[next].kind!=Token::Identifier)) continue;
        if (tokens[next].kind==Token::Word && tokens[next].value.compare("SELECT",Qt::CaseInsensitive)==0) continue;
        // Qualified sources and table-valued functions require different
        // resolution rules; do not infer an absent relation for them.
        if (next+1<tokens.size() && (symbol(tokens[next+1],".") || symbol(tokens[next+1],"("))) continue;
        if (missingSourceDependency(db,tokens[next].value,visiting)) return true;
    }
    return false;
}
QVector<ColumnOrigin> columnOrigins(QSqlDatabase db,const QString& source,QSet<QString> visiting={}) {
    if(visiting.contains(source.toCaseFolded()) || visiting.size()>=16 || missingSourceDependency(db,source)) return {};
    visiting.insert(source.toCaseFolded());
    static QLibrary library("sqlite3",0);
    library.setLoadHints(QLibrary::PreventUnloadHint);
    const auto prepare=reinterpret_cast<int (*)(sqlite3*,const char*,int,sqlite3_stmt**,const char**)>(library.resolve("sqlite3_prepare_v2"));
    const auto finish=reinterpret_cast<int (*)(sqlite3_stmt*)>(library.resolve("sqlite3_finalize"));
    const auto count=reinterpret_cast<int (*)(sqlite3_stmt*)>(library.resolve("sqlite3_column_count"));
    const auto label=reinterpret_cast<const char* (*)(sqlite3_stmt*,int)>(library.resolve("sqlite3_column_name"));
    const auto table=reinterpret_cast<const char* (*)(sqlite3_stmt*,int)>(library.resolve("sqlite3_column_table_name"));
    const auto column=reinterpret_cast<const char* (*)(sqlite3_stmt*,int)>(library.resolve("sqlite3_column_origin_name"));
    const auto handle=db.driver()->handle();
    if (!prepare || !finish || !count || !label || !table || !column || !handle.isValid() || QByteArray(handle.typeName())!="sqlite3*") return {};
    const auto connection=*static_cast<sqlite3* const*>(handle.constData());
    if (!connection) return {};
    const auto sql=("SELECT * FROM "+identifier(source)+" LIMIT 0").toUtf8();
    sqlite3_stmt* statement=nullptr;
    const auto result=prepare(connection,sql.constData(),sql.size(),&statement,nullptr);
    struct Guard { sqlite3_stmt* statement; int (*finish)(sqlite3_stmt*); ~Guard() { if (statement) finish(statement); } } guard{statement,finish};
    if (result!=0 || !statement) return {};
    QVector<ColumnOrigin> origins;
    for (int i=0;i<count(statement);++i) origins.append({QString::fromUtf8(label(statement,i)),QString::fromUtf8(table(statement,i)),QString::fromUtf8(column(statement,i))});
    // SQLite reports physical origins through views, losing intermediate query
    // identities. Recover only direct projections from the actual stored view SQL.
    // No sqlite3_step: obtaining lineage must never evaluate user expressions.
    QSqlQuery schema(db);
    if(!schema.prepare("SELECT type,sql FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE UNION ALL SELECT type,sql FROM main.sqlite_schema WHERE name=? COLLATE NOCASE LIMIT 1")) return origins;
    schema.addBindValue(source); schema.addBindValue(source);
    if(!schema.exec() || !schema.next()) return origins;
    if(schema.value(0).toString()!="view") {
        if(schema.value(0).toString()=="table") for(auto& origin:origins)
            origin.physicalProven=!origin.column.isEmpty() && origin.table.compare(source,Qt::CaseInsensitive)==0;
        return origins;
    }
    const auto definition=schema.value(1).toString(); schema.finish();
    const auto tokens=tokenize(definition,true);
    const auto word=[&](qsizetype i,const char* text) { return i>=0 && i<tokens.size() && tokens[i].kind==Token::Word && tokens[i].value.compare(text,Qt::CaseInsensitive)==0; };
    const auto name=[](const Token& token) { return token.kind==Token::Word || token.kind==Token::Identifier; };
    qsizetype select=-1,from=-1,end=tokens.size(); int depth=0;
    for(qsizetype i=0;i<tokens.size();++i) {
        if(word(i,"WITH")) return origins;
        if(word(i,"SELECT")) { if(select>=0) return origins; select=i; }
        if(select<0) continue;
        if(symbol(tokens[i],"(")) ++depth;
        else if(symbol(tokens[i],")")) --depth;
        else if(depth==0 && word(i,"FROM") && from<0) from=i;
        else if(from>=0 && depth==0 && (word(i,"WHERE") || word(i,"GROUP") || word(i,"HAVING") || word(i,"ORDER") || word(i,"LIMIT") || symbol(tokens[i],";")) && end==tokens.size()) end=i;
        if(word(i,"UNION") || word(i,"INTERSECT") || word(i,"EXCEPT")) return origins;
    }
    if(select<0 || from<0) return origins;
    QVector<QVector<Token>> projections;
    qsizetype start=select+1;
    if(word(start,"DISTINCT") || word(start,"ALL")) ++start;
    depth=0;
    for(qsizetype i=start;i<=from;++i) {
        if(i<from && symbol(tokens[i],"(")) ++depth;
        else if(i<from && symbol(tokens[i],")")) --depth;
        if(i!=from && !(depth==0 && symbol(tokens[i],","))) continue;
        auto projection=tokens.mid(start,i-start);
        if(projection.size()>=3 && projection[projection.size()-2].kind==Token::Word
            && projection[projection.size()-2].value.compare("AS",Qt::CaseInsensitive)==0 && name(projection.last())) projection.resize(projection.size()-2);
        projections.append(projection); start=i+1;
    }
    if(projections.size()!=origins.size()) return origins; // Wildcards/unknown expansion are not inferred.
    QMap<QString,QStringList> relations;
    const QSet<QString> reserved{"inner","left","right","outer","full","cross","join","on","using"};
    for(auto i=from+1;i<end;++i) {
        if(i!=from+1 && !word(i-1,"JOIN")) continue;
        while(i<end && symbol(tokens[i],"(")) ++i;
        if(i>=end || !name(tokens[i]) || (i+1<end && symbol(tokens[i+1],"."))) return origins;
        const auto relation=tokens[i].value; auto alias=relation;
        if(i+2<end && word(i+1,"AS") && name(tokens[i+2])) alias=tokens[i+2].value;
        else if(i+1<end && name(tokens[i+1]) && !reserved.contains(tokens[i+1].value.toCaseFolded())) alias=tokens[i+1].value;
        relations[alias.toCaseFolded()].append(relation);
    }
    QMap<QString,QVector<ColumnOrigin>> inputs;
    for(int i=0;i<projections.size();++i) {
        const auto& projection=projections[i]; QString owner,field;
        if(projection.size()==3 && name(projection[0]) && symbol(projection[1],".") && name(projection[2])) {
            owner=projection[0].value; field=projection[2].value;
        } else if(projection.size()==1 && name(projection[0]) && relations.size()==1) {
            owner=relations.firstKey(); field=projection[0].value;
        } else continue;
        const auto candidates=relations.value(owner.toCaseFolded()); if(candidates.size()!=1) continue;
        const auto relation=candidates.front(); const auto key=relation.toCaseFolded();
        if(!inputs.contains(key)) inputs.insert(key,columnOrigins(db,relation,visiting));
        const ColumnOrigin* selected=nullptr; int matches=0;
        for(const auto& origin:inputs[key]) if(origin.label.compare(field,Qt::CaseInsensitive)==0) { selected=&origin; ++matches; }
        if(matches!=1) continue;
        origins[i].logical=selected->logical;
        origins[i].physicalProven=selected->physicalProven && origins[i].table.compare(selected->table,Qt::CaseInsensitive)==0
            && origins[i].column.compare(selected->column,Qt::CaseInsensitive)==0;
        if(projection.size()==3) origins[i].logical.append({owner,field});
    }
    return origins;
}
QString resolveQueryOrigins(QSqlDatabase db,const QString& sql,QSet<QString>* ambiguousReferences=nullptr) {
    auto tokens=tokenize(sql,true);
    const auto word=[&](qsizetype i,const char* text) { return i>=0 && i<tokens.size() && tokens[i].kind==Token::Word && tokens[i].value.compare(text,Qt::CaseInsensitive)==0; };
    const auto name=[](const Token& token) { return token.kind==Token::Word || token.kind==Token::Identifier; };
    if (!word(0,"SELECT")) return sql;
    int depth=0; qsizetype from=-1,end=tokens.size();
    for (qsizetype i=1;i<tokens.size();++i) {
        if (word(i,"SELECT")) return sql; // Nested scopes require independent lineage.
        if (symbol(tokens[i],"(")) ++depth;
        else if (symbol(tokens[i],")")) --depth;
        else if (depth==0 && word(i,"FROM")) { from=i; break; }
    }
    if (from<0 || from+1>=tokens.size()) return sql;
    for (auto i=from+2;i<tokens.size();++i) {
        if (word(i,"WHERE") || word(i,"GROUP") || word(i,"HAVING") || word(i,"ORDER") || word(i,"LIMIT") || symbol(tokens[i],";")) { end=i; break; }
    }
    for (auto i=from+1;i<end;++i) if (symbol(tokens[i],",")) return sql;
    struct Source { QString name,alias; QVector<ColumnOrigin> origins; bool view{}; };
    QVector<Source> sources;
    const QSet<QString> reserved{"inner","left","right","outer","full","cross","join","on","using"};
    for (auto i=from+1;i<end;++i) {
        if (i!=from+1 && !word(i-1,"JOIN")) continue;
        while (i<end && symbol(tokens[i],"(")) ++i;
        if (i>=end || !name(tokens[i]) || (i+1<end && symbol(tokens[i+1],"."))) return sql;
        Source source{tokens[i].value,tokens[i].value,{}};
        if (i+2<end && word(i+1,"AS") && name(tokens[i+2])) source.alias=tokens[i+2].value;
        else if (i+1<end && name(tokens[i+1]) && !reserved.contains(tokens[i+1].value.toCaseFolded())) source.alias=tokens[i+1].value;
        source.origins=columnOrigins(db,source.name);
        if (source.origins.empty()) return sql;
        QSqlQuery kind(db);
        if(!kind.prepare("SELECT type FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE UNION ALL SELECT type FROM main.sqlite_schema WHERE name=? COLLATE NOCASE LIMIT 1")) return sql;
        kind.addBindValue(source.name); kind.addBindValue(source.name);
        if(!kind.exec() || !kind.next()) return sql;
        source.view=kind.value(0).toString()=="view";
        sources.append(source);
    }
    if (sources.empty()) return sql;
    QSet<QString> fields,visibleOwners;
    for (const auto& source : sources) {
        visibleOwners.insert(source.alias.toCaseFolded());
        for (const auto& origin : source.origins) fields.insert(origin.label.toCaseFolded());
    }
    bool changed=false;
    for (qsizetype i=1;i+2<tokens.size();++i) {
        if (!name(tokens[i]) || !symbol(tokens[i+1],".") || !name(tokens[i+2])) continue;
        if(i>0 && symbol(tokens[i-1],".")) continue; // Never rewrite the tail of a longer qualified name.
        const auto owner=tokens[i].value;
        if(i+4<tokens.size() && symbol(tokens[i+3],".") && name(tokens[i+4])) {
            if(i+5<tokens.size() && symbol(tokens[i+5],".")) continue;
            const Source* selected=nullptr; int owners=0;
            for(const auto& source:sources) if(source.alias.compare(owner,Qt::CaseInsensitive)==0) { selected=&source; ++owners; }
            if(owners!=1 || !selected->view) continue;
            QVector<QString> matches;
            for(const auto& origin:selected->origins) {
                bool matchesOrigin=origin.physicalProven && !origin.table.isEmpty() && origin.table.compare(tokens[i+2].value,Qt::CaseInsensitive)==0
                    && origin.column.compare(tokens[i+4].value,Qt::CaseInsensitive)==0;
                for(const auto& logical:origin.logical) matchesOrigin|=logical.first.compare(tokens[i+2].value,Qt::CaseInsensitive)==0
                    && logical.second.compare(tokens[i+4].value,Qt::CaseInsensitive)==0;
                if(matchesOrigin) matches.append(origin.label);
            }
            if(matches.size()!=1) continue;
            // Access can qualify a saved query's field by its source relation.
            // Bind the exact SQLite output label, including duplicate-name suffixes.
            tokens[i]={Token::Identifier,selected->alias}; tokens[i+2]={Token::Identifier,matches.front()};
            tokens.remove(i+3,2); if(i<from) from-=2;
            changed=true; i+=2; continue;
        }
        if (visibleOwners.contains(owner.toCaseFolded())) continue;
        QVector<QPair<QString,QString>> matches;
        for (const auto& source : sources) for (const auto& origin : source.origins)
            if (!origin.table.isEmpty() && origin.table.compare(owner,Qt::CaseInsensitive)==0 && origin.column.compare(tokens[i+2].value,Qt::CaseInsensitive)==0) matches.append({source.alias,origin.label});
        if (matches.size()!=1) {
            if (ambiguousReferences && matches.size()>1)
                ambiguousReferences->insert(owner+'.'+tokens[i+2].value);
            continue;
        }
        tokens[i]={Token::Identifier,matches.front().first}; tokens[i+2]={Token::Identifier,matches.front().second}; changed=true;
    }
    // Jet permits referring to earlier computed projection aliases. Expand only
    // known pure expressions and only when no source column shadows the alias.
    QMap<QString,QVector<Token>> aliases;
    qsizetype first=(word(1,"DISTINCT") || word(1,"ALL")) ? 2 : 1;
    QVector<Token> output=tokens.mid(0,first);
    depth=0;
    for (qsizetype i=first;i<=from;++i) {
        if (i!=from && symbol(tokens[i],"(")) ++depth;
        else if (i!=from && symbol(tokens[i],")")) --depth;
        if (i!=from && !(depth==0 && symbol(tokens[i],","))) continue;
        auto projection=tokens.mid(first,i-first);
        const bool explicitAlias=projection.size()>=3 && projection[projection.size()-2].kind==Token::Word && projection[projection.size()-2].value.compare("AS",Qt::CaseInsensitive)==0 && name(projection.last());
        const auto expressionEnd=projection.size()-(explicitAlias ? 2 : 0);
        QVector<Token> expanded;
        for (qsizetype j=0;j<expressionEnd;++j) {
            const auto key=projection[j].value.toCaseFolded();
            const bool qualified=(j>0 && symbol(projection[j-1],".")) || (j+1<expressionEnd && symbol(projection[j+1],"."));
            if (name(projection[j]) && !qualified && !fields.contains(key) && aliases.contains(key) && !(j+1<expressionEnd && symbol(projection[j+1],"("))) {
                expanded.append({Token::Other,"("}); expanded+=aliases[key]; expanded.append({Token::Other,")"}); changed=true;
            } else expanded.append(projection[j]);
        }
        if (expanded.size()>4096 || output.size()+expanded.size()>16384) return sql;
        bool pure=true;
        static const QSet<QString> functions{
            "linaccess_jet_currency_bound_add","linaccess_jet_currency_bound_subtract",
            "linaccess_jet_currency_bound_multiply","linaccess_jet_currency_bound_negate",
            "linaccess_jet_currency_sum_ticks","linaccess_jet_currency_field_store","linaccess_jet_field_store",
            "linaccess_jet_ccur_exact","linaccess_jet_ccur_exact_typed","linaccess_jet_cdec","linaccess_jet_cdec_typed","linaccess_jet_decimal_add","linaccess_jet_decimal_subtract","linaccess_jet_decimal_multiply","linaccess_jet_decimal_divide","linaccess_jet_decimal_equal","linaccess_jet_decimal_not_equal","linaccess_jet_decimal_less","linaccess_jet_decimal_less_equal","linaccess_jet_decimal_greater","linaccess_jet_decimal_greater_equal","linaccess_jet_decimal_negate","linaccess_jet_decimal_sum","linaccess_jet_decimal_in","linaccess_jet_decimal_between","linaccess_jet_bound_in","linaccess_jet_bound_between","linaccess_jet_iif","linaccess_jet_format","linaccess_jet_format_string","linaccess_jet_formatnumber","linaccess_jet_formatcurrency","linaccess_jet_formatpercent","linaccess_jet_formatdatetime","linaccess_jet_concat","abs","round","linaccess_jet_round","linaccess_jet_power","linaccess_jet_double_add","linaccess_jet_double_subtract","linaccess_jet_double_multiply","linaccess_jet_currency_ticks_double","linaccess_jet_double_divide","ccur","linaccess_jet_ccur","cbool","linaccess_jet_cbool","cbyte","linaccess_jet_cbyte","cint","linaccess_jet_cint","clng","linaccess_jet_clng","csng","linaccess_jet_csng","cdbl","linaccess_jet_cdbl","cstr","linaccess_jet_cstr","linaccess_jet_cstr_typed","linaccess_jet_lcase_typed","linaccess_jet_ucase_typed","linaccess_jet_lcase_string","linaccess_jet_lcase_string_typed","linaccess_jet_ucase_string","linaccess_jet_ucase_string_typed","linaccess_jet_strreverse_typed","linaccess_jet_strconv_typed","linaccess_jet_instrrev_typed","linaccess_jet_instr","linaccess_jet_instr_typed","linaccess_jet_strcomp","linaccess_jet_strcomp_typed","linaccess_jet_trim","linaccess_jet_trim_typed","linaccess_jet_trim_string","linaccess_jet_trim_string_typed","linaccess_jet_ltrim","linaccess_jet_ltrim_typed","linaccess_jet_ltrim_string","linaccess_jet_ltrim_string_typed","linaccess_jet_rtrim","linaccess_jet_rtrim_typed","linaccess_jet_rtrim_string","linaccess_jet_rtrim_string_typed","linaccess_jet_str","linaccess_jet_str_typed","linaccess_jet_left","linaccess_jet_left_typed","linaccess_jet_left_string","linaccess_jet_left_string_typed","linaccess_jet_right","linaccess_jet_right_typed","linaccess_jet_right_string","linaccess_jet_right_string_typed","linaccess_jet_mid","linaccess_jet_mid_typed","linaccess_jet_mid_string","linaccess_jet_mid_string_typed","linaccess_jet_replace","linaccess_jet_replace_typed","linaccess_jet_currency_add","linaccess_jet_currency_subtract","linaccess_jet_currency_multiply","sqr","linaccess_jet_sqr","exp","linaccess_jet_exp","log","linaccess_jet_log","sin","linaccess_jet_sin","cos","linaccess_jet_cos","tan","linaccess_jet_tan","atn","linaccess_jet_atn","lcase","linaccess_jet_lcase","ucase","linaccess_jet_ucase","linaccess_jet_date_add_1","linaccess_jet_date_add_2","linaccess_jet_date_add_3","linaccess_jet_date_subtract_1","linaccess_jet_date_subtract_2","linaccess_jet_date_subtract_3","datevalue","linaccess_jet_datevalue","timevalue","linaccess_jet_timevalue","dateadd","linaccess_jet_dateadd","linaccess_jet_date_sum","dateserial","linaccess_jet_dateserial","timeserial","linaccess_jet_timeserial","cdate","cvdate","linaccess_jet_cdate","linaccess_jet_cvdate","linaccess_jet_cvar","linaccess_jet_cvar_typed","datepart","linaccess_jet_datepart","choose","linaccess_jet_choose","switch","linaccess_jet_switch","val","linaccess_jet_val","linaccess_jet_val_typed","hex","linaccess_jet_hex","oct","linaccess_jet_oct","space","linaccess_jet_space","string","linaccess_jet_string","asc","linaccess_jet_asc","ascw","linaccess_jet_ascw","chr","linaccess_jet_chr","chrw","linaccess_jet_chrw","instrrev","linaccess_jet_instrrev","strreverse","linaccess_jet_strreverse","strconv","linaccess_jet_strconv","datediff","linaccess_jet_datediff","year","linaccess_jet_year","month","linaccess_jet_month","day","linaccess_jet_day","hour","linaccess_jet_hour","minute","linaccess_jet_minute","second","linaccess_jet_second","monthname","weekdayname","weekday","linaccess_jet_monthname","linaccess_jet_weekdayname","linaccess_jet_weekday","len","linaccess_jet_len","lenb","linaccess_jet_lenb","rgb","linaccess_jet_rgb","qbcolor","linaccess_jet_qbcolor","partition","linaccess_jet_partition","fv","linaccess_jet_fv","pmt","linaccess_jet_pmt","ipmt","linaccess_jet_ipmt","ppmt","linaccess_jet_ppmt","pv","linaccess_jet_pv","nper","linaccess_jet_nper","rate","linaccess_jet_rate","sln","linaccess_jet_sln","syd","linaccess_jet_syd","ddb","linaccess_jet_ddb","length","lower","upper","coalesce","linaccess_jet_datevalue_typed","linaccess_jet_timevalue_typed","linaccess_jet_dateadd_typed","linaccess_jet_dateserial_typed","linaccess_jet_timeserial_typed","linaccess_jet_cdate_typed","linaccess_jet_cvdate_typed","linaccess_jet_datepart_typed","linaccess_jet_datediff_typed","linaccess_jet_year_typed","linaccess_jet_month_typed","linaccess_jet_day_typed","linaccess_jet_hour_typed","linaccess_jet_minute_typed","linaccess_jet_second_typed","linaccess_jet_weekday_typed","linaccess_jet_monthname_typed","linaccess_jet_weekdayname_typed","linaccess_jet_date_equal","linaccess_jet_date_not_equal","linaccess_jet_date_less","linaccess_jet_date_less_equal","linaccess_jet_date_greater","linaccess_jet_date_greater_equal","linaccess_jet_sqr_typed","linaccess_jet_exp_typed","linaccess_jet_log_typed","linaccess_jet_sin_typed","linaccess_jet_cos_typed","linaccess_jet_tan_typed","linaccess_jet_atn_typed","linaccess_jet_cbool_typed","linaccess_jet_cbyte_typed","linaccess_jet_cint_typed","linaccess_jet_clng_typed","linaccess_jet_csng_typed","linaccess_jet_cdbl_typed","linaccess_jet_format_typed","linaccess_jet_format_string_typed","linaccess_jet_formatnumber_typed","linaccess_jet_formatcurrency_typed","linaccess_jet_formatpercent_typed","linaccess_jet_formatdatetime_typed","linaccess_jet_hex_typed","linaccess_jet_oct_typed","linaccess_jet_space_typed","linaccess_jet_string_typed","linaccess_jet_asc_typed","linaccess_jet_ascw_typed","linaccess_jet_chr_typed","linaccess_jet_chrw_typed","linaccess_jet_hex_string","linaccess_jet_hex_string_typed","linaccess_jet_oct_string","linaccess_jet_oct_string_typed","linaccess_jet_space_string","linaccess_jet_space_string_typed","linaccess_jet_string_string","linaccess_jet_string_string_typed","linaccess_jet_chr_string","linaccess_jet_chr_string_typed","linaccess_jet_chrw_string","linaccess_jet_chrw_string_typed","linaccess_jet_len_typed","linaccess_jet_lenb_typed","linaccess_jet_fv_typed","linaccess_jet_pv_typed","linaccess_jet_pmt_typed","linaccess_jet_nper_typed","linaccess_jet_rate_typed","linaccess_jet_sln_typed","linaccess_jet_syd_typed","linaccess_jet_ddb_typed","linaccess_jet_ipmt_typed","linaccess_jet_ppmt_typed","linaccess_jet_rgb_typed","linaccess_jet_qbcolor_typed","linaccess_jet_partition_typed","linaccess_jet_abs","linaccess_jet_abs_typed","linaccess_jet_int","linaccess_jet_int_typed","linaccess_jet_fix","linaccess_jet_fix_typed","linaccess_jet_sgn","linaccess_jet_sgn_typed","linaccess_jet_round","linaccess_jet_round_typed","linaccess_jet_ccur","linaccess_jet_ccur_typed","linaccess_jet_isnumeric","linaccess_jet_isnumeric_typed","linaccess_jet_vartype","linaccess_jet_vartype_typed","linaccess_jet_typename","linaccess_jet_typename_typed","linaccess_jet_bool_and","linaccess_jet_bool_or","linaccess_jet_bool_xor","linaccess_jet_bool_eqv","linaccess_jet_bool_imp","linaccess_jet_bool_not","linaccess_jet_bool_equal","linaccess_jet_bool_not_equal","linaccess_jet_bool_less","linaccess_jet_bool_less_equal","linaccess_jet_bool_greater","linaccess_jet_bool_greater_equal","linaccess_jet_boolean_result","linaccess_jet_isnull","linaccess_jet_isnull_typed","linaccess_jet_isempty","linaccess_jet_isempty_typed","linaccess_jet_iserror","linaccess_jet_iserror_typed","linaccess_jet_nz","linaccess_jet_nz_typed","linaccess_jet_iif_typed","linaccess_jet_choose_typed","linaccess_jet_switch_typed"};
        for (qsizetype j=0;j+1<expanded.size();++j)
            if (name(expanded[j]) && symbol(expanded[j+1],"(") && !functions.contains(expanded[j].value.toCaseFolded())) pure=false;
        if (explicitAlias && pure) aliases.insert(projection.last().value.toCaseFolded(),expanded);
        output+=expanded;
        if (explicitAlias) output+=projection.mid(expressionEnd);
        if (i!=from) output.append(tokens[i]);
        first=i+1;
    }
    if (!changed) return sql;
    output+=tokens.mid(from);
    return renderJetTokens(output);
}
struct RightJoinCandidate { QString source; QStringList tables; };
RightJoinCandidate simpleRightJoin(const QVector<Token>& tokens,qsizetype start) {
    const auto name=[](const Token& token) { return token.kind==Token::Word || token.kind==Token::Identifier; };
    const auto word=[&](qsizetype i,const char* value) { return i<tokens.size() && tokens[i].kind==Token::Word && tokens[i].value.compare(value,Qt::CaseInsensitive)==0; };
    if (!word(start,"SELECT")) return {};
    const QSet<QString> scalar{"linaccess_jet_ccur_exact","linaccess_jet_ccur_exact_typed","linaccess_jet_cdec","linaccess_jet_cdec_typed","linaccess_jet_decimal_add","linaccess_jet_decimal_subtract","linaccess_jet_decimal_multiply","linaccess_jet_decimal_divide","linaccess_jet_decimal_equal","linaccess_jet_decimal_not_equal","linaccess_jet_decimal_less","linaccess_jet_decimal_less_equal","linaccess_jet_decimal_greater","linaccess_jet_decimal_greater_equal","linaccess_jet_decimal_negate","linaccess_jet_decimal_sum","linaccess_jet_decimal_in","linaccess_jet_decimal_between","linaccess_jet_bound_in","linaccess_jet_bound_between","iif","format","format$","formatnumber","formatcurrency","formatpercent","formatdatetime","abs","round","linaccess_jet_round","linaccess_jet_power","linaccess_jet_double_add","linaccess_jet_double_subtract","linaccess_jet_double_multiply","linaccess_jet_currency_ticks_double","linaccess_jet_double_divide","ccur","linaccess_jet_ccur","cbool","linaccess_jet_cbool","cbyte","linaccess_jet_cbyte","cint","linaccess_jet_cint","clng","linaccess_jet_clng","csng","linaccess_jet_csng","cdbl","linaccess_jet_cdbl","cstr","linaccess_jet_cstr","linaccess_jet_cstr_typed","linaccess_jet_lcase_typed","linaccess_jet_ucase_typed","linaccess_jet_lcase_string","linaccess_jet_lcase_string_typed","linaccess_jet_ucase_string","linaccess_jet_ucase_string_typed","linaccess_jet_strreverse_typed","linaccess_jet_strconv_typed","linaccess_jet_instrrev_typed","linaccess_jet_instr","linaccess_jet_instr_typed","linaccess_jet_strcomp","linaccess_jet_strcomp_typed","linaccess_jet_trim","linaccess_jet_trim_typed","linaccess_jet_trim_string","linaccess_jet_trim_string_typed","linaccess_jet_ltrim","linaccess_jet_ltrim_typed","linaccess_jet_ltrim_string","linaccess_jet_ltrim_string_typed","linaccess_jet_rtrim","linaccess_jet_rtrim_typed","linaccess_jet_rtrim_string","linaccess_jet_rtrim_string_typed","linaccess_jet_str","linaccess_jet_str_typed","linaccess_jet_left","linaccess_jet_left_typed","linaccess_jet_left_string","linaccess_jet_left_string_typed","linaccess_jet_right","linaccess_jet_right_typed","linaccess_jet_right_string","linaccess_jet_right_string_typed","linaccess_jet_mid","linaccess_jet_mid_typed","linaccess_jet_mid_string","linaccess_jet_mid_string_typed","linaccess_jet_replace","linaccess_jet_replace_typed","linaccess_jet_currency_add","linaccess_jet_currency_subtract","linaccess_jet_currency_multiply","coalesce","ifnull","nullif","sqr","linaccess_jet_sqr","exp","linaccess_jet_exp","log","linaccess_jet_log","sin","linaccess_jet_sin","cos","linaccess_jet_cos","tan","linaccess_jet_tan","atn","linaccess_jet_atn","lcase","linaccess_jet_lcase","ucase","linaccess_jet_ucase","linaccess_jet_date_add_1","linaccess_jet_date_add_2","linaccess_jet_date_add_3","linaccess_jet_date_subtract_1","linaccess_jet_date_subtract_2","linaccess_jet_date_subtract_3","datevalue","linaccess_jet_datevalue","timevalue","linaccess_jet_timevalue","dateadd","linaccess_jet_dateadd","linaccess_jet_date_sum","dateserial","linaccess_jet_dateserial","timeserial","linaccess_jet_timeserial","cdate","cvdate","linaccess_jet_cdate","linaccess_jet_cvdate","linaccess_jet_cvar","linaccess_jet_cvar_typed","linaccess_jet_cvdate_typed","datepart","linaccess_jet_datepart","choose","linaccess_jet_choose","switch","linaccess_jet_switch","val","linaccess_jet_val","linaccess_jet_val_typed","hex","linaccess_jet_hex","oct","linaccess_jet_oct","space","linaccess_jet_space","string","linaccess_jet_string","asc","linaccess_jet_asc","ascw","linaccess_jet_ascw","chr","linaccess_jet_chr","chrw","linaccess_jet_chrw","instrrev","linaccess_jet_instrrev","strreverse","linaccess_jet_strreverse","strconv","linaccess_jet_strconv","datediff","linaccess_jet_datediff","year","linaccess_jet_year","month","linaccess_jet_month","day","linaccess_jet_day","hour","linaccess_jet_hour","minute","linaccess_jet_minute","second","linaccess_jet_second","monthname","weekdayname","weekday","linaccess_jet_monthname","linaccess_jet_weekdayname","linaccess_jet_weekday","len","linaccess_jet_len","lenb","linaccess_jet_lenb","rgb","linaccess_jet_rgb","qbcolor","linaccess_jet_qbcolor","partition","linaccess_jet_partition","fv","linaccess_jet_fv","pmt","linaccess_jet_pmt","ipmt","linaccess_jet_ipmt","ppmt","linaccess_jet_ppmt","pv","linaccess_jet_pv","nper","linaccess_jet_nper","rate","linaccess_jet_rate","sln","linaccess_jet_sln","syd","linaccess_jet_syd","ddb","linaccess_jet_ddb","length","lower","upper","substr","trim","ltrim","rtrim","replace","linaccess_jet_iif","linaccess_jet_format","linaccess_jet_format_string","linaccess_jet_formatnumber","linaccess_jet_formatcurrency","linaccess_jet_formatpercent","linaccess_jet_formatdatetime","linaccess_jet_concat","linaccess_jet_boolean_result","linaccess_jet_iif_typed","linaccess_jet_choose_typed","linaccess_jet_switch_typed"};
    const QSet<QString> syntax{"where","on","and","or","not","in","is","by"};
    qsizetype from=-1,right=-1,join=-1,on=-1,end=-1; int selects=0,joins=0,depth=0;
    for (qsizetype i=start;i<tokens.size();++i) {
        if (word(i,"SELECT") && ++selects>1) return {};
        if (word(i,"JOIN")) ++joins;
        if (word(i,"GROUP") || word(i,"HAVING") || word(i,"UNION") || symbol(tokens[i],"*")) return {};
        if (i+1<tokens.size() && symbol(tokens[i+1],"(") && tokens[i].kind!=Token::Other && !scalar.contains(tokens[i].value.toCaseFolded()) && !(tokens[i].kind==Token::Word && syntax.contains(tokens[i].value.toCaseFolded()))) return {};
        if (depth==0) {
            if (word(i,"FROM")) from=i;
            if (word(i,"RIGHT")) right=i;
            if (word(i,"JOIN")) join=i;
            if (word(i,"ON")) on=i;
            if (on>=0 && end<0 && (word(i,"WHERE") || word(i,"ORDER") || symbol(tokens[i],";"))) end=i;
        }
        if (symbol(tokens[i],"(")) ++depth;
        else if (symbol(tokens[i],")")) --depth;
    }
    if (from<0 || right<=from || join!=right+1 || on<=join || joins!=1) return {};
    if (end<0) end=tokens.size();
    const auto left=tokens.mid(from+1,right-from-1),rhs=tokens.mid(join+1,on-join-1);
    const auto relation=[&](const QVector<Token>& values) {
        if (values.empty() || values.size()>3 || !name(values[0])) return false;
        if (values.size()==2) return name(values[1]);
        return values.size()==1 || (values[1].kind==Token::Word && values[1].value.compare("AS",Qt::CaseInsensitive)==0 && name(values[2]));
    };
    if (!relation(left) || !relation(rhs)) return {};
    auto condition=tokens.mid(on+1,end-on-1);
    while (condition.size()>2 && symbol(condition.first(),"(") && symbol(condition.last(),")")) {
        int level=0; bool enclosing=true;
        for (qsizetype i=0;i<condition.size()-1;++i) { if (symbol(condition[i],"(")) ++level; else if (symbol(condition[i],")")) --level; if (level==0) enclosing=false; }
        if (!enclosing) break;
        condition.removeFirst(); condition.removeLast();
    }
    if (condition.size()!=7 || !symbol(condition[3],"=")) return {};
    for (const auto index : {0,2,4,6}) if (!name(condition[index])) return {};
    if (!symbol(condition[1],".") || !symbol(condition[5],".")) return {};
    auto rewritten=tokens.mid(0,from+1); rewritten+=rhs;
    rewritten.append({Token::Word,"LEFT"}); rewritten.append({Token::Word,"JOIN"}); rewritten+=left; rewritten+=tokens.mid(on);
    return {renderJetTokens(rewritten),{left[0].value,rhs[0].value}};
}
bool stableTopSource(QSqlDatabase db,const QString& source,QSet<QString> visiting={}) {
    const auto key=source.toCaseFolded();
    if (visiting.contains(key) || visiting.size()>=32) return false;
    visiting.insert(key);
    QSqlQuery schema(db);
    schema.prepare("SELECT type,sql FROM temp.sqlite_master WHERE name=? COLLATE NOCASE UNION ALL SELECT type,sql FROM main.sqlite_master WHERE name=? COLLATE NOCASE LIMIT 1");
    schema.addBindValue(source); schema.addBindValue(source);
    if (!schema.exec() || !schema.next()) return false;
    const auto type=schema.value(0).toString(); const auto sql=schema.value(1).toString(); schema.finish();
    if (type=="table") return !sql.trimmed().startsWith("CREATE VIRTUAL",Qt::CaseInsensitive);
    if (type!="view") return false;
    const auto tokens=tokenize(sql);
    const QSet<QString> pure{"linaccess_jet_ccur_exact","linaccess_jet_ccur_exact_typed","linaccess_jet_cdec","linaccess_jet_cdec_typed","linaccess_jet_decimal_add","linaccess_jet_decimal_subtract","linaccess_jet_decimal_multiply","linaccess_jet_decimal_divide","linaccess_jet_decimal_equal","linaccess_jet_decimal_not_equal","linaccess_jet_decimal_less","linaccess_jet_decimal_less_equal","linaccess_jet_decimal_greater","linaccess_jet_decimal_greater_equal","linaccess_jet_decimal_negate","linaccess_jet_decimal_sum","linaccess_jet_decimal_in","linaccess_jet_decimal_between","linaccess_jet_bound_in","linaccess_jet_bound_between","abs","coalesce","ifnull","nullif","iif","sum","linaccess_jet_currency_sum","total","count","min","max","avg","round","linaccess_jet_round","linaccess_jet_power","linaccess_jet_double_add","linaccess_jet_double_subtract","linaccess_jet_double_multiply","linaccess_jet_currency_ticks_double","linaccess_jet_double_divide","ccur","linaccess_jet_ccur","cbool","linaccess_jet_cbool","cbyte","linaccess_jet_cbyte","cint","linaccess_jet_cint","clng","linaccess_jet_clng","csng","linaccess_jet_csng","cdbl","linaccess_jet_cdbl","cstr","linaccess_jet_cstr","linaccess_jet_cstr_typed","linaccess_jet_lcase_typed","linaccess_jet_ucase_typed","linaccess_jet_lcase_string","linaccess_jet_lcase_string_typed","linaccess_jet_ucase_string","linaccess_jet_ucase_string_typed","linaccess_jet_strreverse_typed","linaccess_jet_strconv_typed","linaccess_jet_instrrev_typed","linaccess_jet_instr","linaccess_jet_instr_typed","linaccess_jet_strcomp","linaccess_jet_strcomp_typed","linaccess_jet_trim","linaccess_jet_trim_typed","linaccess_jet_trim_string","linaccess_jet_trim_string_typed","linaccess_jet_ltrim","linaccess_jet_ltrim_typed","linaccess_jet_ltrim_string","linaccess_jet_ltrim_string_typed","linaccess_jet_rtrim","linaccess_jet_rtrim_typed","linaccess_jet_rtrim_string","linaccess_jet_rtrim_string_typed","linaccess_jet_str","linaccess_jet_str_typed","linaccess_jet_left","linaccess_jet_left_typed","linaccess_jet_left_string","linaccess_jet_left_string_typed","linaccess_jet_right","linaccess_jet_right_typed","linaccess_jet_right_string","linaccess_jet_right_string_typed","linaccess_jet_mid","linaccess_jet_mid_typed","linaccess_jet_mid_string","linaccess_jet_mid_string_typed","linaccess_jet_replace","linaccess_jet_replace_typed","linaccess_jet_currency_add","linaccess_jet_currency_subtract","linaccess_jet_currency_multiply","sqr","linaccess_jet_sqr","exp","linaccess_jet_exp","log","linaccess_jet_log","sin","linaccess_jet_sin","cos","linaccess_jet_cos","tan","linaccess_jet_tan","atn","linaccess_jet_atn","lcase","linaccess_jet_lcase","ucase","linaccess_jet_ucase","linaccess_jet_date_add_1","linaccess_jet_date_add_2","linaccess_jet_date_add_3","linaccess_jet_date_subtract_1","linaccess_jet_date_subtract_2","linaccess_jet_date_subtract_3","datevalue","linaccess_jet_datevalue","timevalue","linaccess_jet_timevalue","dateadd","linaccess_jet_dateadd","linaccess_jet_date_sum","dateserial","linaccess_jet_dateserial","timeserial","linaccess_jet_timeserial","cdate","cvdate","linaccess_jet_cdate","linaccess_jet_cvdate","linaccess_jet_cvar","linaccess_jet_cvar_typed","linaccess_jet_cvdate_typed","datepart","linaccess_jet_datepart","choose","linaccess_jet_choose","switch","linaccess_jet_switch","val","linaccess_jet_val","linaccess_jet_val_typed","hex","linaccess_jet_hex","oct","linaccess_jet_oct","space","linaccess_jet_space","string","linaccess_jet_string","asc","linaccess_jet_asc","ascw","linaccess_jet_ascw","chr","linaccess_jet_chr","chrw","linaccess_jet_chrw","instrrev","linaccess_jet_instrrev","strreverse","linaccess_jet_strreverse","strconv","linaccess_jet_strconv","datediff","linaccess_jet_datediff","year","linaccess_jet_year","month","linaccess_jet_month","day","linaccess_jet_day","hour","linaccess_jet_hour","minute","linaccess_jet_minute","second","linaccess_jet_second","monthname","weekdayname","weekday","linaccess_jet_monthname","linaccess_jet_weekdayname","linaccess_jet_weekday","len","linaccess_jet_len","lenb","linaccess_jet_lenb","rgb","linaccess_jet_rgb","qbcolor","linaccess_jet_qbcolor","partition","linaccess_jet_partition","fv","linaccess_jet_fv","pmt","linaccess_jet_pmt","ipmt","linaccess_jet_ipmt","ppmt","linaccess_jet_ppmt","pv","linaccess_jet_pv","nper","linaccess_jet_nper","rate","linaccess_jet_rate","sln","linaccess_jet_sln","syd","linaccess_jet_syd","ddb","linaccess_jet_ddb","length","lower","upper","substr","substring","trim","ltrim","rtrim","replace","cast","typeof","rank",
        "linaccess_jet_iif","linaccess_jet_min_typed","linaccess_jet_max_typed","linaccess_jet_first_typed","linaccess_jet_last_typed","linaccess_jet_first","linaccess_jet_last","linaccess_jet_format","linaccess_jet_format_string","linaccess_jet_formatnumber","linaccess_jet_formatcurrency","linaccess_jet_formatpercent","linaccess_jet_formatdatetime","linaccess_jet_concat","linaccess_jet_like_pattern"};
    const QSet<QString> syntax{"from","join","as","in","not","exists","over","by","and","or","on","where","having","is","when","then","else","case"};
    QSet<QString> dependencies; int selects=0; bool inFrom=false;
    for (qsizetype i=0;i<tokens.size();++i) {
        const auto word=tokens[i].value.toCaseFolded();
        if (tokens[i].kind==Token::Word && word=="select" && ++selects>1) return false;
        if (i+1<tokens.size() && symbol(tokens[i+1],"(") && tokens[i].kind!=Token::Other && !pure.contains(word) && !(tokens[i].kind==Token::Word && syntax.contains(word))) return false;
        if (tokens[i].kind==Token::Word && (word=="current_timestamp" || word=="current_date" || word=="current_time")) return false;
        if (tokens[i].kind==Token::Word && (word=="where" || word=="group" || word=="having" || word=="order" || word=="limit" || word=="union")) inFrom=false;
        if (inFrom && symbol(tokens[i],",")) return false;
        if (tokens[i].kind==Token::Word && (word=="from" || word=="join")) {
            inFrom=true;
            auto next=i+1;
            while (next<tokens.size() && symbol(tokens[next],"(")) ++next;
            if (next>=tokens.size() || tokens[next].kind==Token::Other) return false;
            auto name=tokens[next].value;
            if (next+2<tokens.size() && symbol(tokens[next+1],".")) {
                if (name.compare("main",Qt::CaseInsensitive)!=0 && name.compare("temp",Qt::CaseInsensitive)!=0) return false;
                name=tokens[next+2].value;
            }
            dependencies.insert(name);
        }
    }
    for (const auto& dependency : dependencies) if (!stableTopSource(db,dependency,visiting)) return false;
    return true;
}
bool useTopOneBoundary(QSqlDatabase db,const AccessQueryPlan& plan) {
    return !plan.topOneSql.isEmpty() && stableTopSource(db,plan.topOneTable) && db.record(plan.topOneTable).indexOf(plan.topOneColumn)>=0;
}
bool useLeftJoin(QSqlDatabase db,const AccessQueryPlan& plan) {
    if (plan.rightJoinSql.isEmpty() || plan.rightJoinSources.size()!=2) return false;
    const auto tables=db.tables(QSql::Tables);
    for (const auto& source : plan.rightJoinSources)
        if (!tables.contains(source,Qt::CaseInsensitive) || !stableTopSource(db,source)) return false;
    return true;
}
TopOneCandidate topOneCandidate(const QVector<Token>& tokens,qsizetype start,qsizetype from,qsizetype order,const QMap<QString,QVector<Token>>& aliases) {
    const auto name=[](const Token& token) { return token.kind==Token::Word || token.kind==Token::Identifier; };
    const auto word=[&](qsizetype i,const char* value) { return i<tokens.size() && tokens[i].kind==Token::Word && tokens[i].value.compare(value,Qt::CaseInsensitive)==0; };
    auto key=tokens.mid(order+2);
    if (!key.empty() && key.last().kind==Token::Word && (key.last().value.compare("ASC",Qt::CaseInsensitive)==0 || key.last().value.compare("DESC",Qt::CaseInsensitive)==0)) key.removeLast();
    if (key.size()==1 && name(key[0]) && aliases.contains(key[0].value.toCaseFolded())) key=aliases.value(key[0].value.toCaseFolded());
    if (key.empty() || key.size()>3 || key.size()%2==0) return {};
    for (qsizetype i=0;i<key.size();++i) if (i%2==0 ? !name(key[i]) : !symbol(key[i],".")) return {};
    qsizetype where=-1;
    for (auto i=from+1;i<order;++i) {
        if (word(i,"WHERE") && where<0) where=i;
        if (word(i,"GROUP") || word(i,"HAVING") || word(i,"SELECT")) return {};
        if (where>=0 && i>where && tokens[i].kind==Token::Word && i+1<order && symbol(tokens[i+1],"(") && !word(i,"AND") && !word(i,"OR") && !word(i,"NOT") && !word(i,"IN")) return {};
    }
    const auto relationEnd=where>=0 ? where : order;
    const auto relation=tokens.mid(from+1,relationEnd-from-1);
    if (relation.empty() || relation.size()>3 || !name(relation[0])) return {};
    if (relation.size()==2 && !name(relation[1])) return {};
    if (relation.size()==3 && (!word(from+2,"AS") || !name(relation[2]))) return {};
    // Only direct field/wildcard projections: evaluating user functions twice
    // would not preserve their behavior. Complex sorts/joins retain RANK.
    qsizetype first=start+1;
    for (auto i=first;i<=from;++i) if (i==from || symbol(tokens[i],",")) {
        auto projection=tokens.mid(first,i-first);
        if (projection.size()>=3 && projection[projection.size()-2].kind==Token::Word && projection[projection.size()-2].value.compare("AS",Qt::CaseInsensitive)==0) projection.resize(projection.size()-2);
        if (projection.empty() || projection.size()>3 || projection.size()%2==0) return {};
        for (qsizetype j=0;j<projection.size();++j)
            if (j%2==0 ? !(name(projection[j]) || (j==projection.size()-1 && symbol(projection[j],"*"))) : !symbol(projection[j],".")) return {};
        first=i+1;
    }
    const auto source=tokens.mid(from,order-from);
    QVector<Token> cutoff{{Token::Word,"SELECT"}}; cutoff+=key; cutoff+=source;
    cutoff.append({Token::Word,"ORDER"}); cutoff.append({Token::Word,"BY"}); cutoff+=key;
    if (tokens.last().kind==Token::Word && (tokens.last().value.compare("ASC",Qt::CaseInsensitive)==0 || tokens.last().value.compare("DESC",Qt::CaseInsensitive)==0)) cutoff.append(tokens.last());
    cutoff.append({Token::Word,"LIMIT"}); cutoff.append({Token::Other,"1"});
    QVector<Token> candidate=tokens.mid(0,where>=0 ? where : order);
    candidate.append({Token::Word,"WHERE"});
    if (where>=0) {
        candidate.append({Token::Other,"("}); candidate+=tokens.mid(where+1,order-where-1);
        candidate.append({Token::Other,")"}); candidate.append({Token::Word,"AND"});
    }
    candidate+=key; candidate.append({Token::Word,"IS"}); candidate.append({Token::Other,"("}); candidate+=cutoff;
    candidate.append({Token::Other,")"}); candidate+=tokens.mid(order);
    return {renderJetTokens(candidate),relation[0].value,key.last().value};
}
QString pattern(const QString& input) {
    if(input.contains('[') || input.contains(']') || input.contains('#')) (void)nativeSqlClassLike(QString{},input);
    QString result;
    for (const auto ch : input) {
        if (ch == '*') result += '%';
        else if (ch == '?') result += '_';
        else { if (ch == '%' || ch == '_' || ch == '\\') result += '\\'; result += ch; }
    }
    return result;
}
}
namespace {
QString updateSourceText(const QVector<Token>& tokens,qsizetype begin,qsizetype end) {
    QStringList parts;
    for (auto i=begin;i<end;++i) {
        const auto& token=tokens[i];
        if (token.kind==Token::Identifier) { auto name=token.value; parts.append('['+name.replace(']',"]]")+']'); }
        else if (token.kind==Token::String) { auto value=token.value; parts.append('"'+value.replace('"',"\"\"")+'"'); }
        else parts.append(token.value);
    }
    return parts.join(' ');
}
AccessQueryPlan compileJoinedUpdate(const QVector<Token>& tokens,qsizetype start,const QSqlDatabase* checkedDb=nullptr,QVector<qsizetype>* exactCurrencyAssignments=nullptr,const QVector<AccessQueryParameter>* checkedParameters=nullptr) {
    const auto word=[&](qsizetype index,const char* value) { return index<tokens.size() && tokens[index].kind==Token::Word && tokens[index].value.compare(value,Qt::CaseInsensitive)==0; };
    const auto name=[&](qsizetype index) { return index<tokens.size() && (tokens[index].kind==Token::Word || tokens[index].kind==Token::Identifier); };
    const auto check=[](bool valid) { if (!valid) throw VbaRuntimeError(3251,"Joined UPDATE shape unsupported"); };
    qsizetype set=start+1,end=tokens.size();
    if (end>start && symbol(tokens[end-1],";")) --end;
    while (set<end && !word(set,"SET")) ++set;
    check(set<end);
    qsizetype joins=0; for (auto i=start+1;i<set;++i) if (word(i,"JOIN")) ++joins;
    check(joins==1);
    struct Relation { QString table,alias; };
    auto position=start+1;
    while (position<set && symbol(tokens[position],"(")) ++position;
    const auto relation=[&]() {
        check(position<set && name(position)); Relation result{tokens[position].value,tokens[position].value}; ++position;
        if (word(position,"AS")) { ++position; check(name(position)); result.alias=tokens[position++].value; }
        return result;
    };
    const auto left=relation();
    enum class JoinSide { Inner,Left,Right };
    auto side=JoinSide::Inner;
    if (word(position,"INNER")) ++position;
    else if (word(position,"LEFT") || word(position,"RIGHT")) {
        side=word(position,"LEFT") ? JoinSide::Left : JoinSide::Right; ++position;
        if (word(position,"OUTER")) ++position;
    }
    check(word(position,"JOIN")); ++position;
    const auto right=relation(); check(word(position,"ON"));
    check(left.alias.compare(right.alias,Qt::CaseInsensitive)!=0);
    qsizetype where=set+1; int depth=0;
    for (;where<end;++where) {
        if (symbol(tokens[where],"(")) ++depth;
        else if (symbol(tokens[where],")")) --depth;
        if (!depth && word(where,"WHERE")) break;
    }
    // Recognize an exact qualified presence test, including the legacy
    // parentheses around its field/predicate.
    const auto notNullFieldIn=[&](qsizetype begin,qsizetype finish) -> qsizetype {
        auto i=begin;
        const auto skip=[&](const char* punctuation) {
            const auto first=i;
            while(i<finish && symbol(tokens[i],punctuation)) ++i;
            return i-first;
        };
        const auto opens=skip("(");
        const auto field=i;
        if(i+3>finish || !name(i) || !symbol(tokens[i+1],".") || !name(i+2)) return -1;
        i+=3;
        const auto closes=skip(")");
        if(closes>opens || i+3>finish || !word(i,"IS") || !word(i+1,"NOT") || !word(i+2,"NULL")) return -1;
        i+=3;
        const auto remaining=skip(")");
        return i==finish && closes+remaining==opens ? field : -1;
    };
    // A qualified presence test is also sufficient when it is a mandatory
    // conjunct of the entire predicate. Do not treat arbitrary mentions of
    // IS NOT NULL as proof: an OR branch, a negation, a BETWEEN separator
    // or a CASE body can change whether it must hold for selected rows.
    const auto mandatoryPresence=[&](auto&& self,qsizetype begin,qsizetype finish,
                                        const QString& alias,int nesting) -> bool {
        if(begin>=finish || nesting>32) return false;
        const auto simple=notNullFieldIn(begin,finish);
        if(simple>=0) return tokens[simple].value.compare(alias,Qt::CaseInsensitive)==0;
        int depth=0;qsizetype firstClose=-1;
        QVector<qsizetype> conjunctions;
        for(auto i=begin;i<finish;++i) {
            if(symbol(tokens[i],"(")) {++depth;continue;}
            if(symbol(tokens[i],")")) {
                if(--depth<0) return false;
                if(!depth && firstClose<0) firstClose=i;
                continue;
            }
            if(depth) continue;
            if(word(i,"OR") || word(i,"XOR") || word(i,"EQV") || word(i,"IMP")
                || word(i,"BETWEEN") || word(i,"CASE") || word(i,"WHEN") || word(i,"THEN") || word(i,"ELSE") || word(i,"END"))
                return false;
            if(word(i,"AND")) conjunctions.append(i);
        }
        if(depth) return false;
        if(symbol(tokens[begin],"(") && firstClose==finish-1)
            return self(self,begin+1,finish-1,alias,nesting+1);
        // Only split an actual top-level AND expression. The retained SQL
        // compiler still validates and executes every original term.
        if(conjunctions.isEmpty()) return false;
        auto first=begin;bool present=false;
        for(const auto split:conjunctions) {
            if(first>=split) return false;
            present|=self(self,first,split,alias,nesting+1);first=split+1;
        }
        return first<finish && (present || self(self,first,finish,alias,nesting+1));
    };
    struct Assignment { QString column; QString expression; };
    QVector<Assignment> assignments; QString targetAlias; QSet<QString> assigned;
    // When either relation stores Currency ticks, prove every operand against
    // both the physical column and the Access declaration. Views, generated
    // columns and expressions could hide Currency even under an integer alias.
    QMap<QString,QMap<QString,QString>> directTypes;
    const auto directType=[&](qsizetype at) {
        check(name(at) && symbol(tokens[at+1],".") && name(at+2));
        const auto type=directTypes.value(tokens[at].value.toCaseFolded()).value(tokens[at+2].value.toCaseFolded());
        check(!type.isEmpty());
        return type;
    };
    if(checkedDb) {
        check(word(start,"UPDATE") && (start==0 || (word(0,"PARAMETERS") && checkedParameters)));
        for(const auto& relation:{left,right}) {
            QSqlQuery query(*checkedDb);
            query.prepare("SELECT name FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE "
                          "AND NOT EXISTS(SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE)");
            query.addBindValue(relation.table);query.addBindValue(relation.table);
            check(query.exec() && query.next());
            const auto table=query.value(0).toString();query.finish();
            const auto types=sqliteColumnTypes(*checkedDb,table);
            check(query.exec("PRAGMA main.table_xinfo("+identifier(table)+")"));
            auto& fields=directTypes[relation.alias.toCaseFolded()];
            QSet<QString> seen;
            while(query.next()) {
                const auto field=query.value(1).toString().toCaseFolded();
                check(!seen.contains(field));seen.insert(field);
                if(query.value(6).toInt()!=0) continue;
                const auto storage=query.value(2).toString().trimmed().toUpper(),type=types.value(field);
                static const QSet<QString> integers{"INT","INTEGER","INTEGER1","INTEGER2","INTEGER4"};
                if(integers.contains(storage) && integers.contains(type)) fields.insert(field,type);
                if((storage=="TEXT" || storage=="DATETIME" || storage=="DATE") && (type=="DATETIME" || type=="DATE"))
                    fields.insert(field,"DATETIME");
                if(storage=="CURRENCY_TICKS" && type=="CURRENCY_TICKS") fields.insert(field,"CURRENCY_TICKS");
            }
            check(!query.lastError().isValid());
        }
        check(set-position==8 && symbol(tokens[position+4],"="));
        const auto joinType=directType(position+1);check(joinType!="CURRENCY_TICKS" && joinType==directType(position+5));
        // The checked money lane can now retain ordinary direct predicates
        // without ever exposing raw money ticks to SQL coercion. No computed
        // fields, arbitrary functions, subqueries, or Currency operands are
        // used as selection proof. The emitted predicate remains unchanged.
        const auto strip=[&](qsizetype first,qsizetype last) {
            while(first<last && symbol(tokens[first],"(")) {
                int depth=0;qsizetype close=-1;
                for(auto i=first;i<last;++i) {
                    if(symbol(tokens[i],"(")) ++depth;
                    else if(symbol(tokens[i],")") && --depth==0) {close=i;break;}
                }
                if(close!=last-1) break;++first;--last;
            }
            return qMakePair(first,last);
        };
        const auto typeOf=[&](qsizetype first,qsizetype last) {
            const auto part=strip(first,last);first=part.first;last=part.second;
            if(last-first!=3 || !name(first) || !symbol(tokens[first+1],".") || !name(first+2)) return QString{};
            const auto type=directTypes.value(tokens[first].value.toCaseFolded()).value(tokens[first+2].value.toCaseFolded());
            return type=="CURRENCY_TICKS" ? QString{} : type;
        };
        const auto integerConstant=[&](qsizetype first,qsizetype last) {
            const auto part=strip(first,last);first=part.first;last=part.second;bool negative=false;
            if(last-first==2 && (symbol(tokens[first],"-") || symbol(tokens[first],"+"))) {negative=symbol(tokens[first],"-");++first;}
            if(last-first!=1 || tokens[first].kind!=Token::Other || tokens[first].value.isEmpty()) return false;
            for(const auto ch:tokens[first].value) if(ch<'0' || ch>'9') return false;
            bool valid=false;const auto value=tokens[first].value.toLongLong(&valid);
            return valid && value>=0 && value<=(negative ? 2147483648LL : 2147483647LL);
        };
        const auto compatibleParameter=[&](qsizetype first,qsizetype last,const QString& fieldType) {
            if(!checkedParameters) return false;const auto part=strip(first,last);first=part.first;last=part.second;
            if(last-first!=1 || !name(first)) return false;
            for(const auto& parameter:*checkedParameters) if(parameter.name.compare(tokens[first].value,Qt::CaseInsensitive)==0) {
                if(!parameter.direct || parameter.likePattern || parameter.currencyTicks) return false;
                if(QSet<QString>{"long","integer","short","byte"}.contains(parameter.type)) return QSet<QString>{"INT","INTEGER","INTEGER1","INTEGER2","INTEGER4"}.contains(fieldType);
                return (parameter.type=="date" || parameter.type=="datetime") && fieldType=="DATETIME";
            }
            return false;
        };
        const auto checkedPredicate=[&](auto&& self,qsizetype first,qsizetype last,int nesting)->bool {
            if(first>=last || nesting>32) return false;
            const auto part=strip(first,last);first=part.first;last=part.second;if(first>=last) return false;
            int depth=0;QVector<qsizetype> ands,ors,operators;
            for(auto i=first;i<last;++i) {
                if(symbol(tokens[i],"(")) {++depth;continue;}
                if(symbol(tokens[i],")")) {if(--depth<0) return false;continue;}
                if(depth) continue;
                if(word(i,"OR")) ors.append(i);
                else if(word(i,"AND")) ands.append(i);
                else if(word(i,"IS") || (tokens[i].kind==Token::Other && QSet<QString>{"=","<>","<",">","<=",">="}.contains(tokens[i].value))) operators.append(i);
            }
            if(depth) return false;
            if(!ors.isEmpty() || !ands.isEmpty()) {
                const auto& splits=ors.isEmpty() ? ands : ors;auto begin=first;
                for(const auto separator:splits) {if(!self(self,begin,separator,nesting+1)) return false;begin=separator+1;}
                return self(self,begin,last,nesting+1);
            }
            if(operators.size()!=1) return false;
            const auto op=operators.front();const auto leftType=typeOf(first,op);if(leftType.isEmpty()) return false;
            if(word(op,"IS")) return (last==op+2 && word(op+1,"NULL")) || (last==op+3 && word(op+1,"NOT") && word(op+2,"NULL"));
            const auto rightType=typeOf(op+1,last);if(!rightType.isEmpty()) return rightType==leftType;
            if(compatibleParameter(op+1,last,leftType)) return true;
            return QSet<QString>{"INT","INTEGER","INTEGER1","INTEGER2","INTEGER4"}.contains(leftType) && integerConstant(op+1,last);
        };
        if(where<end) check(checkedPredicate(checkedPredicate,where+1,end,0));
    }
    auto first=set+1; depth=0;
    for (auto i=first;i<=where;++i) {
        if (i<where && symbol(tokens[i],"(")) ++depth;
        else if (i<where && symbol(tokens[i],")")) --depth;
        if (i!=where && (depth || !symbol(tokens[i],","))) continue;
        check(i-first>=5 && name(first) && symbol(tokens[first+1],".") && name(first+2) && symbol(tokens[first+3],"="));
        if(checkedDb) {
            check(i-first==7);const auto targetType=directType(first);check(targetType==directType(first+4));
            // Same-storage Currency fields can be copied without conversion.
            // Keep the original plan comparable, and check the actual selected
            // value as integer ticks in the final single atomic UPDATE.
            if(targetType=="CURRENCY_TICKS") {check(exactCurrencyAssignments);exactCurrencyAssignments->append(assignments.size());}
        }
        if (targetAlias.isEmpty()) targetAlias=tokens[first].value;
        check(targetAlias.compare(tokens[first].value,Qt::CaseInsensitive)==0);
        const auto column=tokens[first+2].value; check(!assigned.contains(column.toCaseFolded())); assigned.insert(column.toCaseFolded());
        assignments.append({column,updateSourceText(tokens,first+4,i)}); first=i+1;
    }
    check(!assignments.isEmpty());
    const auto* target=targetAlias.compare(left.alias,Qt::CaseInsensitive)==0 ? &left : targetAlias.compare(right.alias,Qt::CaseInsensitive)==0 ? &right : nullptr;
    check(target);
    const bool optionalTarget=(side==JoinSide::Left && target!=&left) || (side==JoinSide::Right && target!=&right);
    if(optionalTarget && !mandatoryPresence(mandatoryPresence,where+1,end,targetAlias,0))
        throw VbaRuntimeError(3251,"Joined UPDATE requires a non-null target predicate");
    const auto action=updateSourceText(tokens,0,end);
    const auto key=QString::fromLatin1(QCryptographicHash::hash(action.toUtf8(),QCryptographicHash::Sha256).toHex());
    const auto cte="__la_update_"+key,identity="__la_identity_"+key,row="__la_row_"+key;
    auto accessName=[](QString value) { return '['+value.replace(']',"]]")+']'; };
    QStringList projection; projection.append(accessName(targetAlias)+'.'+accessName(identity)+" AS "+accessName(row));
    for (qsizetype i=0;i<assignments.size();++i) projection.append(assignments[i].expression+" AS "+accessName("__la_value_"+QString::number(i)));
    const auto select=updateSourceText(tokens,0,start)+" SELECT "+projection.join(',')+" FROM "+updateSourceText(tokens,start+1,set)+(where<end ? " WHERE "+updateSourceText(tokens,where+1,end) : QString{});
    auto plan=compileAccessQuery(select);
    check(!plan.hiddenRank && !plan.topLimit && plan.makeTable.isEmpty());
    plan.updateTarget=target->table; plan.updateIdentity=identity; plan.updateSource=plan.sql;
    plan.daoQueryType=48;
    const auto prefix="WITH "+identifier(cte)+" AS MATERIALIZED ("; plan.updateSourceOffset=prefix.size();
    QStringList changes;
    const auto id=identifier(targetAlias)+'.'+identifier(identity);
    for (qsizetype i=0;i<assignments.size();++i)
        changes.append(identifier(assignments[i].column)+"=(SELECT linaccess_jet_update_value("+identifier("__la_value_"+QString::number(i))+") FROM "+identifier(cte)+" WHERE "+identifier(row)+'='+id+')');
    plan.sql=prefix+plan.updateSource+") UPDATE "+identifier(target->table)+" AS "+identifier(targetAlias)+" SET "+changes.join(',')+" WHERE "+id+" IN (SELECT "+identifier(row)+" FROM "+identifier(cte)+')';
    plan.source=action;plan.compiledSql=plan.sql;
    return plan;
}
}
bool nativeSchemaUsesIndexHints(const QString& sql) {
    const auto tokens=tokenize(sql,true);for(qsizetype i=0;i+1<tokens.size();++i) if(tokens[i].kind==Token::Word && tokens[i+1].kind==Token::Word && tokens[i].value.compare("INDEXED",Qt::CaseInsensitive)==0 && tokens[i+1].value.compare("BY",Qt::CaseInsensitive)==0) return true;return false;
}
bool equivalentNativeSchemaSql(const QString& left,const QString& right) {
    const auto canonical=[](QVector<Token> tokens) {
        // SQLite appends ADD COLUMN after existing table constraints. Preserve
        // every clause and column order while comparing that harmless placement.
        if(tokens.size()<5 || tokens[0].kind!=Token::Word || tokens[0].value.compare("CREATE",Qt::CaseInsensitive)!=0
            || tokens[1].kind!=Token::Word || tokens[1].value.compare("TABLE",Qt::CaseInsensitive)!=0 || !symbol(tokens[3],"(")) return tokens;
        QVector<QVector<Token>> columns,constraints;qsizetype start=4,close=-1;int depth=0;
        const auto append=[&](qsizetype end) {const auto part=tokens.mid(start,end-start);if(part.isEmpty()) return;const auto key=part.front().kind==Token::Word ? part.front().value.toUpper() : QString{};
            if(key=="PRIMARY" || key=="FOREIGN" || key=="UNIQUE" || key=="CHECK" || key=="CONSTRAINT") constraints.append(part);else columns.append(part);};
        for(qsizetype i=4;i<tokens.size();++i) {if(symbol(tokens[i],"(")) ++depth;else if(symbol(tokens[i],")")) {if(depth==0) {append(i);close=i;break;}--depth;}else if(depth==0 && symbol(tokens[i],",")) {append(i);start=i+1;}}
        if(close<0) return tokens;auto result=tokens.mid(0,4);bool first=true;
        for(const auto& group:{columns,constraints}) for(const auto& part:group) {if(!first) result.append({Token::Other,","});first=false;result+=part;}
        result+=tokens.mid(close);return result;
    };
    const auto first=canonical(tokenize(left,true)),second=canonical(tokenize(right,true));
    if(first.size()!=second.size()) return false;
    const auto asciiWord=[](QString value) {for(qsizetype i=0;i<value.size();++i) if(value[i].unicode()>='A' && value[i].unicode()<='Z') value[i]=QChar(value[i].unicode()+32);return value;};
    for(int i=0;i<first.size();++i) if(first[i].kind!=second[i].kind || (first[i].kind==Token::Word ? asciiWord(first[i].value)!=asciiWord(second[i].value) : first[i].value!=second[i].value)) return false;
    return true;
}
QString accessLikePattern(const QString& value) { return pattern(value); }
std::optional<QStringList> nativeSelectSourceReferences(const QString& source) {
    if(source.size()>65536 || source.contains(QChar::Null) || !source.isValidUtf16()) return {};
    try {
        auto tokens=tokenize(source,false,true);normalizeRelationNames(tokens);
        if(tokens.isEmpty() || tokens.size()>16384) return {};
        qsizetype start=0,end=tokens.size();const auto word=[&](qsizetype at,const char* text) {
            return at>=0 && at<tokens.size() && tokens[at].kind==Token::Word && tokens[at].value.compare(text,Qt::CaseInsensitive)==0;
        };
        if(word(0,"PARAMETERS")) {
            int nesting=0;for(start=1;start<end;++start) {
                if(symbol(tokens[start],"(")) ++nesting;else if(symbol(tokens[start],")") && --nesting<0) return {};
                else if(!nesting && symbol(tokens[start],";")) {++start;break;}
            }
        }
        if(!word(start,"SELECT")) return {};
        if(symbol(tokens[end-1],";")) --end;
        if(start+1>=end) return {};
        qsizetype from=-1,fromEnd=end;int depth=0;
        for(auto i=start+1;i<end;++i) {
            if(symbol(tokens[i],"(")) {++depth;if(depth>32) return {};continue;}
            if(symbol(tokens[i],")")) {if(--depth<0) return {};continue;}
            if(symbol(tokens[i],";") || word(i,"SELECT") || word(i,"UNION") || word(i,"INTERSECT") || word(i,"EXCEPT") || word(i,"INTO") || word(i,"PIVOT") || word(i,"TRANSFORM")) return {};
            if(!depth && word(i,"FROM")) {if(from>=0 || i==start+1) return {};from=i;continue;}
            if(!depth && from>=0 && fromEnd==end && (word(i,"WHERE") || word(i,"GROUP") || word(i,"HAVING") || word(i,"ORDER") || word(i,"LIMIT"))) fromEnd=i;
        }
        if(depth) return {};
        if(from<0) return QStringList{};
        if(from+1>=fromEnd) return {};
        QStringList result;
        const auto add=[&](qsizetype position) {
            while(position<fromEnd && symbol(tokens[position],"(")) ++position;
            if(position>=fromEnd || (tokens[position].kind!=Token::Word && tokens[position].kind!=Token::Identifier) || tokens[position].value.isEmpty()) return false;
            if(tokens[position].kind==Token::Word && expressionBoundary(tokens,position)) return false;
            if(position+1<fromEnd && (symbol(tokens[position+1],".") || symbol(tokens[position+1],"("))) return false;
            if(!result.contains(tokens[position].value,Qt::CaseInsensitive)) result.append(tokens[position].value);
            return result.size()<=128;
        };
        if(!add(from+1)) return {};
        // Explicit JOIN relations are visible even in a parenthesized Access
        // join group. Refuse comma-source lists, external IN clauses and
        // subqueries rather than guessing an incomplete dependency set.
        for(auto i=from+1;i<fromEnd;++i) {
            if(symbol(tokens[i],",") || word(i,"IN")) return {};
            if(word(i,"JOIN") && !add(i+1)) return {};
        }
        return result;
    } catch(const std::exception&) {return {};}
}

namespace {
void adaptCounterDdl(QVector<Token>& tokens,qsizetype pos,AccessQueryPlan& plan) {
    const auto word=[&](qsizetype at,const char* text){return at<tokens.size() && tokens[at].kind==Token::Word && tokens[at].value.compare(text,Qt::CaseInsensitive)==0;};
    if(word(pos,"ALTER") && word(pos+1,"TABLE")) {
        if(pos+6>=tokens.size() || !word(pos+3,"ALTER") || !word(pos+4,"COLUMN") || !word(pos+6,"COUNTER")) return;
        const auto fail=[] {throw VbaRuntimeError(3251,"Jet SQL: counter reseed requires a local table/column and literal signed-Long seed/positive increment");};
        if((tokens[pos+2].kind!=Token::Word && tokens[pos+2].kind!=Token::Identifier)
            || (tokens[pos+5].kind!=Token::Word && tokens[pos+5].kind!=Token::Identifier)) fail();
        auto at=pos+7;qint32 seed=1,increment=1;
        const auto integer=[&]() -> qint32 {
            bool negative=false;
            if(at<tokens.size() && (symbol(tokens[at],"-") || symbol(tokens[at],"+"))) {negative=symbol(tokens[at],"-");++at;}
            if(at>=tokens.size() || tokens[at].kind!=Token::Other) fail();
            bool valid=false;auto value=tokens[at++].value.toLongLong(&valid);if(!valid || value<0) fail();if(negative) value=-value;
            if(value<std::numeric_limits<qint32>::min() || value>std::numeric_limits<qint32>::max()) fail();return static_cast<qint32>(value);
        };
        if(at>=tokens.size() || !symbol(tokens[at++],"(")) fail();
        seed=integer();if(at>=tokens.size() || !symbol(tokens[at++],",")) fail();increment=integer();
        if(at>=tokens.size() || !symbol(tokens[at++],")") || increment<=0) fail();
        if(at<tokens.size() && symbol(tokens[at],";")) ++at;if(at!=tokens.size()) fail();
        plan.counters.append({tokens[pos+2].value,tokens[pos+5].value,seed,increment,true});
        // Physical storage and values stay intact; the executor changes only the
        // managed generator inside its DDL savepoint after capability checks.
        tokens.resize(pos);tokens.append({Token::Other,"UPDATE main._la_counter32_sequences SET value=value WHERE 0"});
        return;
    }
    if(!word(pos,"CREATE") || !word(pos+1,"TABLE")) return;
    const auto fail=[] {throw VbaRuntimeError(3251,"Jet SQL: COUNTER requires a local CREATE TABLE and literal signed-Long seed/positive increment");};
    if(pos+3>=tokens.size() || (tokens[pos+2].kind!=Token::Word && tokens[pos+2].kind!=Token::Identifier) || !symbol(tokens[pos+3],"(")) {
        for(auto i=pos+2;i<tokens.size();++i) if(word(i,"COUNTER")) fail();
        return;
    }
    const auto table=tokens[pos+2].value;
    struct Rewrite {qsizetype begin,length;QVector<Token> replacement;};
    QVector<Rewrite> rewrites;
    const auto part=[&](qsizetype begin,qsizetype end) {
        if(begin+1>=end || !word(begin+1,"COUNTER")) return;
        if(tokens[begin].kind!=Token::Word && tokens[begin].kind!=Token::Identifier) fail();
        if(word(begin,"CONSTRAINT") || word(begin,"PRIMARY") || word(begin,"UNIQUE") || word(begin,"FOREIGN") || word(begin,"CHECK")) return;
        const auto column=tokens[begin].value;auto at=begin+2;
        qint32 seed=1,increment=1;
        const auto integer=[&]() -> qint32 {
            bool negative=false;
            if(at<end && (symbol(tokens[at],"-") || symbol(tokens[at],"+"))) {negative=symbol(tokens[at],"-");++at;}
            if(at>=end || tokens[at].kind!=Token::Other) fail();
            bool valid=false;auto value=tokens[at++].value.toLongLong(&valid);
            if(!valid || value<0) fail();if(negative) value=-value;
            if(value<std::numeric_limits<qint32>::min() || value>std::numeric_limits<qint32>::max()) fail();
            return static_cast<qint32>(value);
        };
        if(at<end && symbol(tokens[at],"(")) {
            ++at;seed=integer();if(at>=end || !symbol(tokens[at++],",")) fail();increment=integer();
            if(at>=end || !symbol(tokens[at++],")") || increment<=0) fail();
        }
        for(auto i=at;i<end;++i) if(word(i,"DEFAULT") || word(i,"AUTOINCREMENT")) fail();
        if(table.isEmpty() || column.isEmpty() || !plan.counters.isEmpty()) fail();
        plan.counters.append({table,column,seed,increment});
        // Keep the trusted DEFAULT as one emitted token. In particular its
        // literal identifiers must not be rewritten as parameters/functions.
        rewrites.append({begin+1,at-begin-1,{{Token::Word,"INT"},{Token::Word,"NOT"},{Token::Word,"NULL"},
            {Token::Other,"DEFAULT ("+accessCounterDefault(table,column)+")"}}});
    };
    qsizetype begin=pos+4,closing=-1;int depth=0;
    for(auto i=begin;i<tokens.size();++i) {
        if(symbol(tokens[i],"(")) ++depth;
        else if(symbol(tokens[i],")")) {if(depth==0) {part(begin,i);closing=i;break;}--depth;}
        else if(depth==0 && symbol(tokens[i],",")) {part(begin,i);begin=i+1;}
    }
    if(rewrites.isEmpty()) return;
    if(closing<0 || (closing+1<tokens.size() && (closing+2!=tokens.size() || !symbol(tokens[closing+1],";")))) fail();
    for(auto it=rewrites.crbegin();it!=rewrites.crend();++it) {
        tokens.remove(it->begin,it->length);
        for(auto i=it->replacement.size();i>0;--i) tokens.insert(it->begin,it->replacement[i-1]);
    }
}
}
// Full-range ticks require a table-free projection of proven Currency parameter
// expressions. No raw literals, predicates, source fields or mixed types acquire
// this private representation. Explicit aliases retain computed result identity.
static int pureCurrencyParameterProjections(const QString& source,const QVector<AccessQueryParameter>& parameters,QString* sql=nullptr) {
    if(std::none_of(parameters.cbegin(),parameters.cend(),[](const auto& value) {return value.type=="currency";}))return 0;
    const auto tokens=tokenize(source);qsizetype position=0;int nodes=0;
    const auto word=[&](qsizetype index,const char* text){return index<tokens.size() && tokens[index].kind==Token::Word && tokens[index].value.compare(text,Qt::CaseInsensitive)==0;};
    const auto name=[&](qsizetype index){return index<tokens.size() && (tokens[index].kind==Token::Word || tokens[index].kind==Token::Identifier);};
    const auto at=[&](const char* text){return position<tokens.size() && symbol(tokens[position],text);};
    if(word(position,"PARAMETERS")){while(position<tokens.size() && !symbol(tokens[position],";"))++position;++position;}
    if(!word(position,"SELECT"))return 0;++position;
    const auto call=[](const char* operation,const QString& left,const QString& right){return "linaccess_jet_currency_ticks_"+QString::fromLatin1(operation)+'('+left+", "+right+')';};
    std::function<QString(int)> sum,product,unary;
    unary=[&](int depth)->QString{if(depth>64 || ++nodes>4096)return {};if(at("+") || at("-")){const bool negative=at("-");++position;const auto value=unary(depth+1);return value.isEmpty() ? QString{} : negative ? call("subtract","0",value) : value;}
        if(at("(")){++position;const auto value=sum(depth+1);if(value.isEmpty() || !at(")"))return {};++position;return value;}
        if(!name(position))return {};const auto requested=tokens[position++].value;for(const auto& parameter:parameters)if(parameter.type=="currency" && parameter.name.compare(requested,Qt::CaseInsensitive)==0)return parameter.binding;return {};};
    product=[&](int depth)->QString{auto value=unary(depth);if(value.isEmpty())return {};while(at("*")){if(++nodes>4096)return {};++position;const auto right=unary(depth);if(right.isEmpty())return {};value=call("multiply",value,right);}return value;};
    sum=[&](int depth)->QString{auto value=product(depth);if(value.isEmpty())return {};while(at("+") || at("-")){if(++nodes>4096)return {};const bool minus=at("-");++position;const auto right=product(depth);if(right.isEmpty())return {};value=call(minus ? "subtract" : "add",value,right);}return value;};
    QSet<QString> columns;QStringList projections;const auto finish=[&]{if(sql)*sql="SELECT "+projections.join(", ");return projections.size();};
    while(position<tokens.size()){const auto start=position;const auto value=sum(0);if(value.isEmpty())return 0;QString column;
        if(word(position,"AS")){++position;if(!name(position))return 0;column=tokens[position++].value;}
        else if(position==start+1 && name(start))column=tokens[start].value;else return 0;
        if(columns.contains(column.toCaseFolded()))return 0;columns.insert(column.toCaseFolded());projections.append(value+" AS "+identifier(column));
        if(position==tokens.size())return finish();if(at(";"))return position+1==tokens.size() ? finish() : 0;if(!at(","))return 0;++position;
    }
    return 0;
}
// Jet DISTINCTROW over one projected side of a two-relation INNER JOIN
// selects each matching outer record once. A correlated EXISTS is equivalent
// without using display-value DISTINCT or guessing SQLite row identities.
// This adapter intentionally requires qualified physical-field references and
// ordinary predicates; ambiguous/unproved shapes keep the explicit refusal.
static bool rewriteQualifiedDistinctRowJoin(QVector<Token>& tokens,qsizetype start,const QMap<QString,int>& parameters,QSqlDatabase database,bool& deferred,int enclosing=0) {
    const auto word=[&](qsizetype at,const char* value){return at>=0&&at<tokens.size()&&tokens[at].kind==Token::Word&&tokens[at].value.compare(value,Qt::CaseInsensitive)==0;};
    const auto name=[&](qsizetype at){return at>=0&&at<tokens.size()&&(tokens[at].kind==Token::Word||tokens[at].kind==Token::Identifier);};
    const auto sym=[&](qsizetype at,const char* value){return at>=0&&at<tokens.size()&&symbol(tokens[at],value);};
    qsizetype end=tokens.size();if(end>start&&sym(end-1,";"))--end;
    // Access SaveAsText commonly encloses an entire two-table join in
    // parentheses. Strip only complete FROM-tree wrappers, never predicates
    // or a partial/nested join; the same bounded parser validates the result.
    if(enclosing<4){for(qsizetype at=start+2;at<end;++at)if(word(at,"FROM")){
        if(sym(at+1,"(")){int depth=1;qsizetype close=at+2;for(;close<end;++close){if(sym(close,"("))++depth;else if(sym(close,")")&&--depth==0)break;}
            if(close>=end||(close+1<end&&!word(close+1,"WHERE")&&!word(close+1,"ORDER")))return false;
            auto flat=tokens;flat.removeAt(close);flat.removeAt(at+1);if(!rewriteQualifiedDistinctRowJoin(flat,start,parameters,database,deferred,enclosing+1))return false;tokens=std::move(flat);return true;
        }break;
    }}
    int depth=0;qsizetype from=-1,join=-1,on=-1,where=-1,order=-1;
    for(qsizetype at=start+2;at<end;++at){
        if(sym(at,"(")){++depth;continue;}if(sym(at,")")){if(--depth<0)return false;continue;}
        if(depth)continue;
        if(word(at,"GROUP")||word(at,"HAVING")||word(at,"UNION")||word(at,"INTERSECT")||word(at,"EXCEPT")||word(at,"LIMIT")||word(at,"INTO")||word(at,"TOP")||sym(at,";"))return false;
        if(word(at,"FROM")){if(from>=0)return false;from=at;}
        else if(word(at,"JOIN")){if(join>=0||from<0)return false;join=at;}
        else if(word(at,"ON")){if(on>=0||join<0)return false;on=at;}
        else if(word(at,"WHERE")){if(where>=0||on<0)return false;where=at;}
        else if(word(at,"ORDER")&&word(at+1,"BY")){if(order>=0||on<0)return false;order=at;}
    }
    if(depth||from<0||join<=from||on<=join||(where>=0&&order>=0&&where>order))return false;
    const auto leftEnd=word(join-1,"INNER")?join-1:join;
    if(word(join-1,"LEFT")||word(join-1,"RIGHT")||word(join-1,"OUTER")||word(join-1,"FULL")||word(join-1,"CROSS"))return false;
    struct Relation{QString table,qualifier;QVector<Token> declaration;};
    const auto relation=[&](qsizetype begin,qsizetype finish)->Relation{
        if(begin>=finish||!name(begin))return {};
        Relation out{tokens[begin].value,tokens[begin].value,tokens.mid(begin,finish-begin)};
        if(finish-begin==2&&name(begin+1))out.qualifier=tokens[begin+1].value;
        else if(finish-begin==3&&word(begin+1,"AS")&&name(begin+2))out.qualifier=tokens[begin+2].value;
        else if(finish-begin!=1)return {};
        return out;
    };
    const auto left=relation(from+1,leftEnd),right=relation(join+1,on);
    if(left.table.isEmpty()||right.table.isEmpty()||left.table.compare(right.table,Qt::CaseInsensitive)==0||left.qualifier.compare(right.qualifier,Qt::CaseInsensitive)==0)return false;
    const auto side=[&](const QString& qualifier){if(qualifier.compare(left.qualifier,Qt::CaseInsensitive)==0)return 1;if(qualifier.compare(right.qualifier,Qt::CaseInsensitive)==0)return 2;return 0;};
    int selected=0;QSet<QString> outputs;QVector<Token> projection;bool unresolved=false,ownedLoaded=false;QSet<QString> leftColumns,rightColumns;
    const auto physicalColumns=[&](const Relation& source,QSet<QString>& columns){
        QSqlQuery proof(database);proof.prepare("SELECT name FROM main.sqlite_schema WHERE name=? COLLATE NOCASE AND type='table' AND sql NOT LIKE 'CREATE VIRTUAL TABLE%' AND NOT EXISTS(SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE)");proof.addBindValue(source.table);proof.addBindValue(source.table);
        if(!proof.exec())throw VbaRuntimeError(3146,"DISTINCTROW source metadata unavailable");if(!proof.next())return false;const auto physical=proof.value(0).toString();proof.finish();
        if(!proof.exec("PRAGMA main.table_xinfo("+identifier(physical)+")"))throw VbaRuntimeError(3146,"DISTINCTROW field metadata unavailable");while(proof.next())if(proof.value(6).toInt()!=1)columns.insert(proof.value(1).toString().toCaseFolded());if(proof.lastError().isValid())throw VbaRuntimeError(3146,"DISTINCTROW field metadata read failed");return !columns.isEmpty();
    };
    const auto ownerOf=[&](const QString& field)->int{
        if(!database.isValid()){unresolved=true;return 1;}
        if(!ownedLoaded){if(!physicalColumns(left,leftColumns)||!physicalColumns(right,rightColumns))return 0;ownedLoaded=true;}
        const bool l=leftColumns.contains(field.toCaseFolded()),r=rightColumns.contains(field.toCaseFolded());return l==r?0:l?1:2;
    };
    const auto qualifiedField=[&](int owner,const QString& field){return QVector<Token>{{Token::Identifier,owner==1?left.qualifier:right.qualifier},{Token::Other,"."},{Token::Identifier,field}};};
    for(qsizetype field=start+2;field<from;){
        if(!name(field))return false;
        int chosen=0;QString label;QVector<Token> item;
        if(sym(field+1,".")&&(name(field+2)||sym(field+2,"*"))){chosen=side(tokens[field].value);if(!chosen)return false;label=tokens[field+2].value;item=tokens.mid(field,3);field+=3;}
        else {
            label=tokens[field++].value;if(parameters.contains(label.toCaseFolded())||label.isEmpty())return false;
            chosen=ownerOf(label);if(!chosen)return false;item=qualifiedField(chosen,label);
        }
        selected|=chosen;
        if(word(field,"AS")){if(!name(field+1)||label=="*")return false;label=tokens[field+1].value;item+=tokens.mid(field,2);field+=2;}
        if(label!="*"){if(outputs.contains(label.toCaseFolded()))return false;outputs.insert(label.toCaseFolded());}
        if(!projection.isEmpty())projection.append({Token::Other,","});projection+=item;
        if(field==from)break;if(!sym(field,",")||++field>=from)return false;
    }
    if(!selected)return false;
    // Both sides are projected, thus DISTINCTROW has no effect; the normal
    // JOIN below retains the original multiplicity (also for duplicate values).
    if(selected==3&&!unresolved){QVector<Token> ordinary=tokens.mid(0,start+1);ordinary+=projection;ordinary+=tokens.mid(from);tokens=std::move(ordinary);return true;}
    const auto endOn=where>=0?where:order>=0?order:end;
    const auto endWhere=order>=0?order:end;
    const auto predicate=[&](qsizetype begin,qsizetype finish,QVector<Token>& checked){
        if(begin>=finish)return false;int level=0;
        static const QSet<QString> keywords{"and","or","not","is","null","true","false","between","in"};
        static const QSet<QString> operators{"=","<",">","<=",">=","<>","!=","+","-","*","/","%",",","(",")"};
        static const QRegularExpression numeric("^(?:[0-9]+(?:\\.[0-9]*)?|\\.[0-9]+)(?:[eE][+-]?[0-9]+)?$");
        static const QRegularExpression parameter("^:la_parameter_[0-9]+$");
        for(qsizetype at=begin;at<finish;++at){const auto& token=tokens[at];
            if(name(at)&&at+2<finish&&sym(at+1,".")&&name(at+2)){if(!side(token.value))return false;checked+=tokens.mid(at,3);at+=2;continue;}
            if(token.kind==Token::String||(name(at)&&parameters.contains(token.value.toCaseFolded()))||(token.kind==Token::Word&&keywords.contains(token.value.toCaseFolded()))){checked.append(token);continue;}
            if(name(at)){if(sym(at+1,"(")||sym(at+1,"."))return false;const int owner=ownerOf(token.value);if(!owner)return false;checked+=qualifiedField(owner,token.value);continue;}
            if(token.kind!=Token::Other)return false;
            if(sym(at,"("))++level;else if(sym(at,")")){if(--level<0)return false;}
            else if(!operators.contains(token.value)&&!numeric.match(token.value).hasMatch()&&!parameter.match(token.value).hasMatch())return false;
            checked.append(token);
        }return level==0;
    };
    QVector<Token> joinPredicate,wherePredicate,ordering;
    if(!predicate(on+1,endOn,joinPredicate)||(where>=0&&!predicate(where+1,endWhere,wherePredicate)))return false;
    // Ordering can refer only to the retained relation or an output alias.
    if(order>=0)for(qsizetype at=order+2;at<end;){
        if(!ordering.isEmpty())ordering.append({Token::Other,","});
        if(name(at)&&at+2<end&&sym(at+1,".")&&name(at+2)){if(!side(tokens[at].value)||(!unresolved&&side(tokens[at].value)!=selected))return false;ordering+=tokens.mid(at,3);at+=3;}
        else if(name(at)&&outputs.contains(tokens[at].value.toCaseFolded()))ordering.append(tokens[at++]);
        else if(name(at)&&!parameters.contains(tokens[at].value.toCaseFolded())){const int owner=ownerOf(tokens[at].value);if(!owner||(!unresolved&&owner!=selected))return false;ordering+=qualifiedField(owner,tokens[at++].value);}
        else return false;
        if(word(at,"ASC")||word(at,"DESC"))ordering.append(tokens[at++]);
        if(at==end)break;if(!sym(at,",")||++at>=end)return false;
    }
    if(unresolved){deferred=true;return true;}
    const auto& outer=selected==1?left:right;const auto& inner=selected==1?right:left;
    QVector<Token> rewritten=tokens.mid(0,start+1);rewritten+=projection;rewritten.append({Token::Word,"FROM"});rewritten+=outer.declaration;
    rewritten+=QVector<Token>{{Token::Word,"WHERE"},{Token::Word,"EXISTS"},{Token::Other,"("},{Token::Word,"SELECT"},{Token::Other,"1"},{Token::Word,"FROM"}};rewritten+=inner.declaration;
    rewritten+=QVector<Token>{{Token::Word,"WHERE"},{Token::Other,"("}};rewritten+=joinPredicate;rewritten.append({Token::Other,")"});
    if(where>=0){rewritten+=QVector<Token>{{Token::Word,"AND"},{Token::Other,"("}};rewritten+=wherePredicate;rewritten.append({Token::Other,")"});}
    rewritten.append({Token::Other,")"});if(order>=0){rewritten+=QVector<Token>{{Token::Word,"ORDER"},{Token::Word,"BY"}};rewritten+=ordering;}tokens=std::move(rewritten);return true;
}

static AccessQueryPlan compileCurrencyQuery(const QString& source,const QMap<QString,QString>& fields,const QMap<QString,QString>& functions={},bool strictActionDates=false,const QVector<Token>* boundSource=nullptr,QSqlDatabase distinctRowDatabase={},bool physicalTableDefinition=false);
AccessQueryPlan compileAccessQuery(const QString& source) { return compileCurrencyQuery(source,{}); }
AccessQueryPlan compileNativePhysicalTableDefinition(const QString& source) {
    // Only the checked DAO schema builder calls this entry point with its
    // generated physical field declarations (including CHECK and DEFAULT).
    // Do not feed those declarations back into public managed Access DDL.
    const auto plan=compileCurrencyQuery(source,{},{},false,nullptr,{},true);
    if(plan.daoQueryType!=96||plan.managedTable||plan.managedColumn||plan.managedConstraint||plan.managedIndex||
       !plan.sql.startsWith("CREATE TABLE ",Qt::CaseInsensitive)||!plan.parameters.isEmpty()||!plan.makeTable.isEmpty())
        throw VbaRuntimeError(3251,"DAO: Invalid generated physical table definition");
    return plan;
}
std::optional<AccessQueryPlan> compileDirectFormParameter(const QString& source,const QString& parameterName) {
    // Only an exact direct Forms!form!control value token sequence may be
    // replaced. No text scanning, interpolation, indirect query dependency,
    // nested SELECT, property reference, action or parameter declaration.
    const QString bindName="__la_form_override_0";
    try {
        auto tokens=tokenize(source);const auto reference=tokenize(parameterName);
        const auto name=[](const Token& token){return token.kind==Token::Word||token.kind==Token::Identifier;};
        const auto word=[](const Token& token,const QString& expected){return token.kind==Token::Word&&token.value.compare(expected,Qt::CaseInsensitive)==0;};
        if(reference.size()!=5||!name(reference[0])||!name(reference[2])||!name(reference[4])||
           !symbol(reference[1],"!")||!symbol(reference[3],"!")||
           !QSet<QString>{"forms","formulare"}.contains(reference[0].value.toCaseFolded())||
           tokens.isEmpty()||!word(tokens[0],"select"))return {};
        for(qsizetype i=0;i<tokens.size();++i) {
            if(tokens[i].dateLiteral||(i&&word(tokens[i],"select"))||word(tokens[i],"into")||word(tokens[i],"union")||
               (name(tokens[i])&&tokens[i].value.compare(bindName,Qt::CaseInsensitive)==0))return {};
        }
        int replaced=0;
        for(qsizetype i=1;i+4<tokens.size();++i) {
            if(!name(tokens[i])||!name(tokens[i+2])||!name(tokens[i+4])||!symbol(tokens[i+1],"!")||!symbol(tokens[i+3],"!"))continue;
            if(tokens[i].value.compare(reference[0].value,Qt::CaseInsensitive)!=0||
               tokens[i+2].value.compare(reference[2].value,Qt::CaseInsensitive)!=0||
               tokens[i+4].value.compare(reference[4].value,Qt::CaseInsensitive)!=0)continue;
            if(symbol(tokens[i-1],".")||symbol(tokens[i-1],"!")||
               (i+5<tokens.size()&&(symbol(tokens[i+5],".")||symbol(tokens[i+5],"!")||symbol(tokens[i+5],"("))))return {};
            // A replacement in an unnamed projection could change its
            // Access field label. Require an explicit alias for such use.
            int depth=0;qsizetype first=1;bool inProjection=true;
            for(qsizetype j=1;j<i;++j) {
                if(symbol(tokens[j],"("))++depth;
                else if(symbol(tokens[j],")"))--depth;
                else if(!depth&&word(tokens[j],"from")){inProjection=false;break;}
                else if(!depth&&symbol(tokens[j],","))first=j+1;
            }
            if(inProjection) {
                depth=0;bool alias=false;
                for(qsizetype j=first;j<tokens.size();++j) {
                    if(symbol(tokens[j],"("))++depth;
                    else if(symbol(tokens[j],")"))--depth;
                    else if(!depth&&(symbol(tokens[j],",")||word(tokens[j],"from")))break;
                    else if(!depth&&word(tokens[j],"as")&&j+1<tokens.size()&&name(tokens[j+1]))alias=true;
                }
                if(!alias)return {};
            }
            replaceTokens(tokens,i,i+5,{{Token::Identifier,bindName}});++replaced;
        }
        if(!replaced)return {};
        auto plan=compileAccessQuery("PARAMETERS ["+bindName+"] Text; "+renderJetTokens(tokens));
        if(plan.daoQueryType!=0||!plan.makeTable.isEmpty()||plan.parameters.size()!=1||
           plan.parameters.front().name!=bindName||(!plan.parameters.front().direct&&!plan.parameters.front().likePattern))return {};
        return plan;
    } catch(const std::exception&) {return {};}
}

std::optional<AccessSavedProjection> directSavedProjection(const QString& source) {
    try {
        const auto tokens=tokenize(source);
        const auto name=[](const Token& token){return token.kind==Token::Word||token.kind==Token::Identifier;};
        const auto word=[](const Token& token,const QString& expected){return token.kind==Token::Word&&token.value.compare(expected,Qt::CaseInsensitive)==0;};
        const auto end=tokens.size()-(tokens.isEmpty()||!symbol(tokens.last(),";")?0:1);
        if(end<6||!word(tokens[0],"select"))return {};
        qsizetype from=-1;
        for(qsizetype i=1;i<end;++i)if(word(tokens[i],"from")){from=i;break;}
        if(from<0||from+1>=end||!name(tokens[from+1]))return {};
        AccessSavedProjection projection{tokens[from+1].value,{},false};
        const auto qualifiedList=[&](qsizetype first,qsizetype last)->std::optional<QStringList> {
            QStringList result;QSet<QString> seen;
            for(qsizetype i=first;i<last;) {
                if(i+2>=last||!name(tokens[i])||!symbol(tokens[i+1],".")||!name(tokens[i+2])||
                   tokens[i].value.compare(projection.relation,Qt::CaseInsensitive)!=0||
                   tokens[i+2].value.isEmpty()||seen.contains(tokens[i+2].value.toCaseFolded()))return {};
                result.append(tokens[i+2].value);seen.insert(tokens[i+2].value.toCaseFolded());i+=3;
                if(i<last) {if(!symbol(tokens[i],","))return {};++i;if(i>=last)return {};}
            }
            if(result.isEmpty())return {};
            return result;
        };
        const auto columns=qualifiedList(1,from);
        if(!columns)return {};
        projection.columns=*columns;
        if(from+2==end)return projection;
        // A grouped projection is permitted only when every selected
        // physical field is listed once, in the same order, in GROUP BY.
        // No aggregates, grouping expressions, HAVING or extra predicates.
        if(from+4>=end||!word(tokens[from+2],"group")||!word(tokens[from+3],"by"))return {};
        const auto group=qualifiedList(from+4,end);
        if(!group||group->size()!=columns->size())return {};
        for(int i=0;i<columns->size();++i)
            if(group->at(i).compare(columns->at(i),Qt::CaseInsensitive)!=0)return {};
        projection.groupAll=true;
        return projection;
    } catch(const std::exception&) {return {};}
}

static AccessQueryPlan compileCurrencyQuery(const QString& source,const QMap<QString,QString>& fields,const QMap<QString,QString>& functions,bool strictActionDates,const QVector<Token>* boundSource,QSqlDatabase distinctRowDatabase,bool physicalTableDefinition) {
    auto tokens = boundSource ? *boundSource : tokenize(source);
    require(!tokens.empty(), "Jet SQL: empty query");
    AccessQueryPlan plan;
    QMap<QString,int> parameters;
    qsizetype pos = 0;
    if (tokens[0].kind == Token::Word && tokens[0].value.compare("PARAMETERS",Qt::CaseInsensitive) == 0) {
        ++pos;
        while (pos < tokens.size()) {
            require(tokens[pos].kind == Token::Word || tokens[pos].kind == Token::Identifier, "Jet SQL: parameter name required");
            const auto name = tokens[pos++].value;
            require(pos < tokens.size() && tokens[pos].kind == Token::Word, "Jet SQL: parameter type required");
            auto type = tokens[pos++].value.toCaseFolded();
            static const QMap<QString,QString> aliases{
                {"money","currency"},
                {"bit","boolean"},{"logical","boolean"},{"logical1","boolean"},
                {"integer","long"},{"int","long"},{"integer4","long"},
                {"smallint","short"},{"integer2","short"},
                {"tinyint","byte"},{"integer1","byte"},
                {"real","single"},{"float4","single"},{"ieeesingle","single"},
                {"float","double"},{"float8","double"},{"ieeedouble","double"},{"number","double"}};
            type=aliases.value(type,type);
            const QSet<QString> types{"long","integer","short","byte","single","double","currency","text","varchar","char","boolean","yesno","datetime","date","value"};
            require(types.contains(type), "Jet SQL: parameter type unsupported");
            if (pos < tokens.size() && tokens[pos].value == "(") {
                require(type!="currency","Jet SQL: Currency parameter width unsupported");
                ++pos; require(pos < tokens.size() && tokens[pos].kind == Token::Other, "Jet SQL: type width required");
                bool valid = false; const auto width = tokens[pos++].value.toInt(&valid);
                require(valid && width > 0 && pos < tokens.size() && tokens[pos++].value == ")", "Jet SQL: invalid type width");
            }
            require(!parameters.contains(name.toCaseFolded()), "Jet SQL: duplicate parameter");
            const auto binding = ":la_parameter_" + QString::number(plan.parameters.size());
            parameters.insert(name.toCaseFolded(),plan.parameters.size());
            plan.parameters.append({name,type,binding,false});
            require(pos < tokens.size(), "Jet SQL: PARAMETERS terminator required");
            const auto separator = tokens[pos++].value;
            if (separator == ";") break;
            require(separator == ",", "Jet SQL: invalid parameter separator");
        }
    }
    require(pos < tokens.size(), "Jet SQL: query body required");
    {
        // Parse the documented Access 2003 CREATE INDEX options and DROP
        // INDEX ... ON table. Ordinary legacy tables can still use their
        // former checked direct SQLite grammar; owned tables need the catalog.
        using Mode=AccessManagedIndexDeclaration::Mode;
        const auto word=[&](qsizetype at,const char* expected){return at<tokens.size()&&tokens[at].kind==Token::Word&&tokens[at].value.compare(expected,Qt::CaseInsensitive)==0;};
        const auto name=[&](qsizetype at){return at<tokens.size()&&(tokens[at].kind==Token::Word||tokens[at].kind==Token::Identifier)&&!tokens[at].value.isEmpty()&&tokens[at].value.size()<=64&&tokens[at].value.trimmed()==tokens[at].value&&tokens[at].value.isValidUtf16()&&!tokens[at].value.contains(QChar(0));};
        const auto sym=[&](qsizetype at,const char* expected){return at<tokens.size()&&symbol(tokens[at],expected);};
        const bool unique=word(pos+1,"UNIQUE");
        const bool createIndex=word(pos,"CREATE")&&word(pos+(unique?2:1),"INDEX");
        const bool dropIndex=word(pos,"DROP")&&word(pos+1,"INDEX");
        bool special=false;
        if(createIndex)for(qsizetype at=pos+2;at<tokens.size();++at)special|=word(at,"WITH")&&(word(at+1,"PRIMARY")||((word(at+1,"IGNORE")||word(at+1,"DISALLOW"))&&word(at+2,"NULL")));
        if(dropIndex)for(qsizetype at=pos+2;at<tokens.size();++at)special|=word(at,"ON");
        const auto end=tokens.size()-(sym(tokens.size()-1,";")?1:0);
        const auto parse=[&]() -> std::optional<AccessManagedIndexDeclaration> {
            if(pos!=0||!plan.parameters.isEmpty()||boundSource)return {};
            AccessManagedIndexDeclaration result;
            if(dropIndex&&special) {
                if(end!=5||!name(2)||!word(3,"ON")||!name(4))return {};
                result.table=tokens[4].value;result.index=tokens[2].value;result.mode=Mode::Drop;return result;
            }
            if(!createIndex)return {};
            qsizetype at=unique?3:2;
            if(!name(at)||!word(at+1,"ON")||!name(at+2)||!sym(at+3,"("))return {};
            result.index=tokens[at].value;result.table=tokens[at+2].value;result.unique=unique;at+=4;
            while(at<end) {
                if(!name(at)||result.columns.size()>=10)return {};
                result.columns.append(tokens[at++].value);bool descending=false;
                if(word(at,"ASC")||word(at,"DESC")){descending=word(at,"DESC");++at;}
                result.descending.append(descending);
                if(sym(at,",")){++at;continue;}
                if(!sym(at,")"))return {};break;
            }
            if(result.columns.isEmpty()||!sym(at,")"))return {};++at;
            if(word(at,"WITH")) {
                ++at;if(word(at,"PRIMARY")){result.mode=Mode::Primary;++at;}
                else if(word(at,"IGNORE")&&word(at+1,"NULL")){result.mode=Mode::IgnoreNulls;at+=2;}
                else if(word(at,"DISALLOW")&&word(at+1,"NULL")){result.mode=Mode::DisallowNull;at+=2;}
                else return {};
            }
            if(at!=end)return {};
            if(result.mode==Mode::IgnoreNulls&&(result.columns.size()!=1||result.descending.front()||unique))return {};
            return result;
        };
        if(auto declaration=parse()) {
            plan.managedIndex=std::move(declaration);plan.daoQueryType=96;plan.source=source;
            plan.sql=plan.compiledSql=plan.managedIndex->mode==Mode::Drop?"DROP INDEX":"CREATE INDEX";
            return plan;
        }
        if(special)throw VbaRuntimeError(3251,"DAO: Access managed index DDL has an unsupported field list, option or statement shape");
    }
    {
        // Explicit Jet field declarations must not silently become SQLite
        // affinities (BYTE, MEMO, MONEY, etc.). Preserve the historical raw
        // grammar for statements with no unambiguous managed type witness.
        const auto word=[&](qsizetype at,const char* expected){return at<tokens.size()&&tokens[at].kind==Token::Word&&tokens[at].value.compare(expected,Qt::CaseInsensitive)==0;};
        const auto sym=[&](qsizetype at,const char* expected){return at<tokens.size()&&symbol(tokens[at],expected);};
        const auto validName=[&](qsizetype at){return at<tokens.size()&&(tokens[at].kind==Token::Word||tokens[at].kind==Token::Identifier)&&!tokens[at].value.isEmpty()&&tokens[at].value.size()<=64&&tokens[at].value.trimmed()==tokens[at].value&&tokens[at].value.isValidUtf16()&&!tokens[at].value.contains(QChar(0));};
        // A named Access constraint has an explicit catalog identity. The
        // relation route supports the documented NO INDEX shape rather than
        // inventing the identity/lifecycle of automatically generated indexes.
        if(word(pos,"ALTER")&&word(pos+1,"TABLE")&&(word(pos+3,"ADD")||word(pos+3,"DROP"))&&word(pos+4,"CONSTRAINT")) {
            using Mode=AccessManagedConstraintDeclaration::Mode;
            const auto fail=[] {throw VbaRuntimeError(3251,"DAO: Unsupported Access named constraint DDL statement shape");};
            if(pos||boundSource||!plan.parameters.isEmpty()||!validName(2)||!validName(5))fail();
            AccessManagedConstraintDeclaration declaration;declaration.table=tokens[2].value;declaration.name=tokens[5].value;qsizetype at=6;
            const auto list=[&](){QStringList fields;if(!sym(at,"("))fail();++at;for(;;){if(!validName(at)||fields.size()>=10||fields.contains(tokens[at].value,Qt::CaseInsensitive))fail();fields.append(tokens[at++].value);if(sym(at,",")){++at;continue;}if(!sym(at,")"))fail();++at;return fields;}};
            if(word(3,"DROP"))declaration.mode=Mode::Drop;
            else {
                if(word(at,"PRIMARY")&&word(at+1,"KEY")){declaration.mode=Mode::Primary;at+=2;}
                else if(word(at,"UNIQUE")){declaration.mode=Mode::Unique;++at;}
                else if(word(at,"NOT")&&word(at+1,"NULL")){declaration.mode=Mode::Required;at+=2;}
                else if(word(at,"FOREIGN")&&word(at+1,"KEY")&&word(at+2,"NO")&&word(at+3,"INDEX")){declaration.mode=Mode::Foreign;at+=4;}
                else fail();
                declaration.columns=list();
                if(declaration.mode==Mode::Foreign){
                    if(!word(at,"REFERENCES")||!validName(at+1))fail();declaration.parent=tokens[at+1].value;at+=2;
                    if(sym(at,"(")){declaration.parentColumns=list();if(declaration.parentColumns.size()!=declaration.columns.size())fail();}
                    if(word(at,"ON")&&word(at+1,"UPDATE")&&word(at+2,"CASCADE")){declaration.updateCascade=true;at+=3;}
                    if(word(at,"ON")&&word(at+1,"DELETE")&&word(at+2,"CASCADE")){declaration.deleteCascade=true;at+=3;}
                }
            }
            if(sym(at,";"))++at;if(at!=tokens.size())fail();
            plan.managedConstraint=std::move(declaration);plan.daoQueryType=96;plan.source=source;plan.sql=plan.compiledSql="ALTER TABLE";return plan;
        }
        // A public ALTER COLUMN statement is distinct from the physical
        // ALTER the native schema helper emits inside its savepoint.
        if(word(pos,"ALTER")&&word(pos+1,"TABLE")&&(word(pos+3,"ADD")||word(pos+3,"ALTER")||word(pos+3,"DROP"))&&word(pos+4,"COLUMN")) {
            using Mode=AccessManagedColumnDeclaration::Mode;
            const auto mode=word(pos+3,"DROP")?Mode::Drop:word(pos+3,"ALTER")?Mode::Alter:Mode::Add;
            const auto end=tokens.size()-(sym(tokens.size()-1,";")?1:0);
            static const QMap<QString,int> types{{"BYTE",2},{"TINYINT",2},{"INTEGER1",2},{"SHORT",3},{"SMALLINT",3},{"INTEGER2",3},{"LONG",4},{"INTEGER",4},{"INT",4},{"INTEGER4",4},{"MONEY",5},{"CURRENCY",5},{"SINGLE",6},{"REAL",6},{"DOUBLE",7},{"FLOAT",7},{"DATETIME",8},{"DATE",8},{"CHAR",10},{"VARCHAR",10},{"TEXT",10},{"LONGBINARY",11},{"OLEOBJECT",11},{"MEMO",12},{"LONGTEXT",12}};
            static const QSet<QString> explicitTypes{"BYTE","SHORT","LONG","TINYINT","SMALLINT","MEMO","LONGTEXT","LONGBINARY","OLEOBJECT","SINGLE","CURRENCY","MONEY"};
            const auto type=pos+6<end&&tokens[pos+6].kind==Token::Word?tokens[pos+6].value.toUpper():QString{};
            const bool explicitJet=explicitTypes.contains(type)||((type=="TEXT"||type=="CHAR")&&sym(pos+7,"("));
            const auto parse=[&]()->std::optional<AccessManagedColumnDeclaration>{
                if(pos||boundSource||!plan.parameters.isEmpty()||!validName(2)||!validName(5))return {};
                AccessManagedColumnDeclaration declaration;declaration.table=tokens[2].value;declaration.field.name=tokens[5].value;declaration.mode=mode;declaration.explicitJet=explicitJet;qsizetype at=6;
                if(mode==Mode::Drop)return at==end?std::optional{declaration}:std::nullopt;
                declaration.field.type=types.value(type);declaration.sqlType=type;if(!declaration.field.type)return {};++at;
                if(declaration.field.type==10){if(!sym(at,"(")||at+2>=end||tokens[at+1].kind!=Token::Other||!sym(at+2,")"))return {};bool ok=false;declaration.field.size=tokens[at+1].value.toInt(&ok);if(!ok||declaration.field.size<1||declaration.field.size>255)return {};at+=3;}
                if(word(at,"NOT")&&word(at+1,"NULL")){declaration.field.required=true;at+=2;}
                if(at!=end)return {};return declaration;
            };
            if(auto declaration=parse()){plan.managedColumn=std::move(declaration);plan.daoQueryType=96;plan.source=source;plan.sql=plan.compiledSql="ALTER TABLE";return plan;}
            // Existing backend-specific raw declarations (including the
            // builder's CHECK expressions and the existing COUNTER route)
            // are not reinterpreted as a managed operation.
            if(explicitJet||mode==Mode::Drop||(mode==Mode::Alter&&!word(pos+6,"COUNTER")))throw VbaRuntimeError(3251,"DAO: Unsupported Access column DDL statement shape");
        }
        if(!physicalTableDefinition&&word(pos,"CREATE")&&word(pos+1,"TABLE")&&sym(pos+3,"(")) {
            static const QSet<QString> explicitTypes{"BIT","BOOLEAN","LOGICAL","LOGICAL1","YESNO","BYTE","SHORT","LONG","TINYINT","SMALLINT","MEMO","LONGTEXT","LONGBINARY","OLEOBJECT","SINGLE","CURRENCY","MONEY"};
            bool managed=false;int depth=0;qsizetype start=pos+4;
            const auto part=[&](qsizetype at){if(at+1<tokens.size()&&validName(at)&&tokens[at+1].kind==Token::Word){const auto type=tokens[at+1].value.toUpper();managed|=explicitTypes.contains(type)||((type=="TEXT"||type=="CHAR")&&sym(at+2,"("));}};
            part(start);
            for(qsizetype at=start;at<tokens.size();++at){if(sym(at,"("))++depth;else if(sym(at,")")){if(depth==0)break;--depth;}else if(!depth&&sym(at,","))part(at+1);}
            if(managed){
                const auto fail=[] {throw VbaRuntimeError(3251,"DAO: Unsupported Access table DDL field, constraint or statement shape");};
                if(pos||boundSource||!plan.parameters.isEmpty()||!validName(2))fail();
                AccessManagedTableDeclaration declaration;declaration.table=tokens[2].value;
                static const QMap<QString,int> types{{"BIT",1},{"BOOLEAN",1},{"LOGICAL",1},{"LOGICAL1",1},{"YESNO",1},{"BYTE",2},{"TINYINT",2},{"INTEGER1",2},{"SHORT",3},{"SMALLINT",3},{"INTEGER2",3},{"LONG",4},{"INTEGER",4},{"INT",4},{"INTEGER4",4},{"MONEY",5},{"CURRENCY",5},{"SINGLE",6},{"REAL",6},{"DOUBLE",7},{"FLOAT",7},{"DATETIME",8},{"DATE",8},{"CHAR",10},{"VARCHAR",10},{"TEXT",10},{"LONGBINARY",11},{"OLEOBJECT",11},{"MEMO",12},{"LONGTEXT",12},{"COUNTER",4}};
                qsizetype at=4;bool constraints=false;
                const auto parseIndex=[&](QString column){
                    if(!word(at,"CONSTRAINT")||!validName(at+1))fail();
                    AccessManagedTableDeclaration::Index index;index.name=tokens[at+1].value;at+=2;
                    if(word(at,"PRIMARY")&&word(at+1,"KEY")){index.primary=true;at+=2;}else if(word(at,"UNIQUE"))++at;else if(word(at,"NOT")&&word(at+1,"NULL")){index.requiredOnly=true;at+=2;}else fail();
                    if(!column.isEmpty())index.columns.append(column);
                    else {if(!sym(at,"("))fail();++at;for(;;){if(!validName(at)||index.columns.size()>=10)fail();index.columns.append(tokens[at++].value);if(sym(at,",")){++at;continue;}if(!sym(at,")"))fail();++at;break;}}
                    if(declaration.indexes.size()>=32)fail();declaration.indexes.append(index);
                };
                for(;;){
                    if(word(at,"CONSTRAINT")){constraints=true;parseIndex({});}
                    else {
                        if(constraints||!validName(at)||at+1>=tokens.size()||tokens[at+1].kind!=Token::Word||declaration.fields.size()>=255)fail();
                        AccessManagedTableDeclaration::Field field;field.name=tokens[at].value;const auto type=tokens[at+1].value.toUpper();field.type=types.value(type);field.counter=type=="COUNTER";at+=2;
                        if(!field.type)fail();
                        if(field.type==10){if(!sym(at,"(")||at+2>=tokens.size()||tokens[at+1].kind!=Token::Other||!sym(at+2,")"))fail();bool ok=false;field.size=tokens[at+1].value.toInt(&ok);if(!ok||field.size<1||field.size>255)fail();at+=3;}
                        if(word(at,"NOT")&&word(at+1,"NULL")){field.required=true;at+=2;}
                        declaration.fields.append(field);if(word(at,"CONSTRAINT"))parseIndex(field.name);
                    }
                    if(sym(at,",")){++at;continue;}if(!sym(at,")"))fail();++at;break;
                }
                if(sym(at,";"))++at;if(at!=tokens.size()||declaration.fields.isEmpty())fail();
                plan.managedTable=std::move(declaration);plan.daoQueryType=96;plan.source=source;plan.sql=plan.compiledSql="CREATE TABLE";return plan;
            }
        }
    }
    const auto crosstab=expandFixedCrosstab(tokens,pos,fields);
    if(tokens[pos].kind==Token::Word) {
        const auto command=tokens[pos].value.toUpper();
        if(command=="SELECT") {
            plan.daoQueryType=0; int depth=0;
            for(auto i=pos+1;i<tokens.size();++i) {
                if(symbol(tokens[i],"(")) ++depth;
                else if(symbol(tokens[i],")")) --depth;
                else if(depth==0 && tokens[i].kind==Token::Word && tokens[i].value.compare("UNION",Qt::CaseInsensitive)==0)
                    plan.daoQueryType=128;
            }
        } else if(command=="INSERT") plan.daoQueryType=64;
        else if(command=="UPDATE") plan.daoQueryType=48;
        else if(command=="DELETE") plan.daoQueryType=32;
        else if(command=="CREATE" || command=="ALTER" || command=="DROP") plan.daoQueryType=96;
    }

    if(plan.daoQueryType==32 || plan.daoQueryType==48 || plan.daoQueryType==64) {
        int depth=0;for(qsizetype at=pos+1;at<tokens.size();++at) {
            if(symbol(tokens[at],"(")) ++depth;else if(symbol(tokens[at],")")) --depth;
            else if(!depth && tokens[at].kind==Token::Word && tokens[at].value.compare("RETURNING",Qt::CaseInsensitive)==0 && !(at>0 && symbol(tokens[at-1],"."))) throw VbaRuntimeError(3251,"SQL action RETURNING is not supported by the Access2003 adapter");
        }
    }
    if(crosstab.pivotHeadings) plan.daoQueryType=16;
    // Access's single-target DELETE * FROM means DELETE FROM in SQLite.
    if(plan.daoQueryType==32 && pos+2<tokens.size() && symbol(tokens[pos+1],"*") && tokens[pos+2].kind==Token::Word && tokens[pos+2].value.compare("FROM",Qt::CaseInsensitive)==0) tokens.remove(pos+1);
    if(plan.daoQueryType==96) adaptCounterDdl(tokens,pos,plan);
    bool decimalQuery=false;int selects=0;
    for(qsizetype at=pos;at<tokens.size();++at) if(tokens[at].kind==Token::Word) {
        const auto word=tokens[at].value.toCaseFolded();if(word=="select") ++selects;
        if(at+1<tokens.size() && symbol(tokens[at+1],"(") && (word=="cdec" || word=="linaccess_jet_cdec" || word=="linaccess_jet_cdec_typed" || word.startsWith("linaccess_jet_decimal_"))) decimalQuery=true;
    }
    if(decimalQuery && (plan.daoQueryType==32 || plan.daoQueryType==48 || plan.daoQueryType==64)) {
        if(selects>(plan.daoQueryType==64 ? 1 : 0)) throw VbaRuntimeError(3251,"Decimal action subqueries are not implemented");
        plan.deferredDecimalAction=true;
    }
    if(decimalQuery && !plan.deferredDecimalAction) {
        if(plan.daoQueryType!=0 || selects!=1 || crosstab.pivotHeadings) throw VbaRuntimeError(3251,"Exact Decimal queries require one ordinary SELECT source scope");
        static const QSet<QString> grammar{"select","from","where","having","and","or","not","in","between","distinct","all","top","on","exists"};
        for(qsizetype at=pos;at<tokens.size();++at) if(tokens[at].kind==Token::Word) {
            const auto word=tokens[at].value.toCaseFolded();if(word=="into") throw VbaRuntimeError(3251,"Exact Decimal make-table targets are not implemented");
            if(at+1<tokens.size() && symbol(tokens[at+1],"(") && !grammar.contains(word) && !QSet<QString>{"min","max","count","sum"}.contains(word) && nativeScalarSqlName(word).isEmpty() && !word.startsWith("linaccess_jet_")) throw VbaRuntimeError(3251,"Decimal queries require supported native scalar functions");
        }
    }
    preserveComputedProjectionNames(tokens,pos);
    plan.resultTypes=typedProjectionExpressions(tokens,pos,plan.parameters,fields,functions,false,false,strictActionDates,crosstab);
    auto clauseFields=fields;
    {
        static const QSet<QString> nativeAliasTypes{"DECIMAL_EXACT","DATETIME","BOOL","BOOLEAN","SINGLE_REAL","CURRENCY_REAL","CURRENCY_TICKS","INTEGER1","INTEGER2","INTEGER4","DOUBLE"};
        QMap<QString,int> counts;QMap<QString,QString> aliasTypes;int depth=0,output=0;
        for(qsizetype at=pos+1;at<tokens.size();++at) {
            if(symbol(tokens[at],"(")) ++depth;else if(symbol(tokens[at],")")) --depth;
            else if(!depth && symbol(tokens[at],",")) ++output;
            else if(!depth && tokens[at].kind==Token::Word && QSet<QString>{"from","into","where","group","having","order"}.contains(tokens[at].value.toCaseFolded())) break;
            else if(!depth && tokens[at].kind==Token::Word && tokens[at].value.compare("AS",Qt::CaseInsensitive)==0 && at+1<tokens.size()) {
                const auto name=tokens[at+1].value.toCaseFolded();++counts[name];aliasTypes.insert(name,plan.resultTypes.value(output));
            }
        }
        for(auto alias=aliasTypes.cbegin();alias!=aliasTypes.cend();++alias) if(nativeAliasTypes.contains(alias.value())) {
            if(alias.value()=="DECIMAL_EXACT" && fields.contains(alias.key())) throw VbaRuntimeError(3251,"Decimal result alias collides with a source field");
            if(counts.value(alias.key())==1 && !fields.contains(alias.key())) clauseFields.insert(alias.key(),alias.value());
        }
    }
    if(decimalQuery && !plan.deferredDecimalAction && plan.resultTypes.isEmpty()) throw VbaRuntimeError(3251,"Decimal queries require explicit typed output projections");
    adaptTypedNumericPredicates(tokens,pos,plan.parameters,clauseFields,functions);
    if(crosstab.pivotHeadings) {plan.resultTypes.resize(crosstab.rowHeadings+crosstab.pivotHeadings);for(int i=crosstab.rowHeadings;i<plan.resultTypes.size();++i) plan.resultTypes[i]=crosstab.type;}
    if (tokens[pos].kind==Token::Word && tokens[pos].value.compare("UPDATE",Qt::CaseInsensitive)==0) {
        for (auto i=pos+1;i<tokens.size();++i) {
            if (tokens[i].kind==Token::Word && tokens[i].value.compare("SET",Qt::CaseInsensitive)==0) break;
            if (tokens[i].kind==Token::Word && tokens[i].value.compare("JOIN",Qt::CaseInsensitive)==0) {
                if(plan.deferredDecimalAction) throw VbaRuntimeError(3251,"Joined Decimal actions are not implemented");
                return compileJoinedUpdate(tokens,pos);
            }
        }
    }
    // Jet make-table queries place INTO between the projection and FROM.
    // Inspect tokens at the outer query depth, never text inside a literal.
    if (tokens[pos].kind==Token::Word && tokens[pos].value.compare("SELECT",Qt::CaseInsensitive)==0) {
        int depth=0;
        for (qsizetype i=pos+1;i<tokens.size();++i) {
            if (symbol(tokens[i],"(")) { ++depth; continue; }
            if (symbol(tokens[i],")")) { --depth; continue; }
            if (depth!=0 || tokens[i].kind!=Token::Word) continue;
            if (tokens[i].value.compare("FROM",Qt::CaseInsensitive)==0) break;
            if (tokens[i].value.compare("INTO",Qt::CaseInsensitive)!=0) continue;
            if (i+2>=tokens.size() || (tokens[i+1].kind!=Token::Word && tokens[i+1].kind!=Token::Identifier)
                || tokens[i+1].value.isEmpty() || tokens[i+2].kind!=Token::Word
                || tokens[i+2].value.compare("FROM",Qt::CaseInsensitive)!=0)
                throw VbaRuntimeError(3251,"Make-table destination must be a local table followed by FROM");
            plan.makeTable=tokens[i+1].value;
            tokens.remove(i,2); break;
        }
    }
    adaptObjectReferences(tokens,pos);
    adaptPower(tokens,pos);
    adaptConcatenation(tokens,pos);
    adaptDynamicLike(tokens,pos,parameters);
    preserveQualifiedProjectionNames(tokens,pos,plan.makeTable.isEmpty()&&plan.daoQueryType==0);
    const auto word = [&](qsizetype index, const char* value) {
        return index >= 0 && index < tokens.size() && tokens[index].kind == Token::Word
            && tokens[index].value.compare(value,Qt::CaseInsensitive) == 0;
    };
    if (word(pos,"SELECT")) {
        auto modifier = pos + 1;
        const bool distinctProjection = word(modifier,"DISTINCT");
        if (word(modifier,"DISTINCTROW")) {
            int depth = 0; bool from = false; bool single = true;
            for (qsizetype i = modifier + 1; i < tokens.size(); ++i) {
                if (tokens[i].value == "(") { if (from && depth == 0) single = false; ++depth; }
                else if (tokens[i].value == ")") --depth;
                if (depth != 0) continue;
                if (word(i,"FROM")) { from = true; continue; }
                if (from && (word(i,"WHERE") || word(i,"GROUP") || word(i,"HAVING") || word(i,"ORDER"))) break;
                if (from && (word(i,"JOIN") || tokens[i].value == ",")) single = false;
            }
            const bool allColumns=modifier+2<tokens.size() && symbol(tokens[modifier+1],"*") && word(modifier+2,"FROM");
            // Jet ignores DISTINCTROW for one source or when all source-table
            // fields are output. SELECT DISTINCT would erase valid duplicates.
            if((from && single)||allColumns)tokens.removeAt(modifier);
            else require(plan.makeTable.isEmpty()&&rewriteQualifiedDistinctRowJoin(tokens,pos,parameters,distinctRowDatabase,plan.deferredDistinctRow),"Jet SQL: multitable DISTINCTROW requires record identity mapping");
        } else if (word(modifier,"DISTINCT")) ++modifier;
        if (word(modifier,"TOP")) {
            require(modifier + 1 < tokens.size(),"Jet SQL: TOP count required");
            bool valid = false; plan.topLimit = tokens[modifier+1].value.toInt(&valid);
            require(valid && plan.topLimit > 0,"Jet SQL: TOP requires a positive integer");
            if(word(modifier+2,"PERCENT")){
                require(plan.topLimit<=100,"Jet SQL: TOP PERCENT requires an integer from 1 to 100");
                plan.topPercent=plan.topLimit;plan.topLimit=1;tokens.removeAt(modifier+2);
            }
            tokens.removeAt(modifier); tokens.removeAt(modifier);
            while (!tokens.empty() && tokens.last().value == ";") tokens.removeLast();
            int depth = 0; qsizetype from = -1, order = -1;
            for (qsizetype i = pos; i < tokens.size(); ++i) {
                if (tokens[i].value == "(") ++depth;
                else if (tokens[i].value == ")") --depth;
                if (depth != 0) continue;
                require(!word(i,"UNION") && !word(i,"LIMIT"),"Jet SQL: TOP with UNION/LIMIT unsupported");
                if (from < 0 && word(i,"FROM")) from = i;
                if (word(i,"ORDER") && word(i+1,"BY")) order = i;
            }
            if (order >= 0 || plan.topPercent) {
                require(from >= 0,"Jet SQL: ranked TOP requires FROM");
                require(!distinctProjection,"Jet SQL: ordered TOP DISTINCT requires a deduplication stage");
                QMap<QString,QVector<Token>> aliases;
                int expressionDepth = 0; qsizetype expressionStart = pos + 1;
                for (qsizetype i = expressionStart; i <= from; ++i) {
                    const bool end = i == from || (tokens[i].value == "," && expressionDepth == 0);
                    if (end) {
                        for (qsizetype j = expressionStart; j + 1 < i; ++j) {
                            if (word(j,"AS") && j + 2 == i) {
                                QVector<Token> expression;
                                for (qsizetype k = expressionStart; k < j; ++k) expression.append(tokens[k]);
                                aliases.insert(tokens[j+1].value.toCaseFolded(),expression);
                            }
                        }
                        expressionStart = i + 1;
                    } else if (tokens[i].value == "(") ++expressionDepth;
                    else if (tokens[i].value == ")") --expressionDepth;
                }
                if (plan.topLimit==1 && !plan.topPercent) {
                    const auto candidate=topOneCandidate(tokens,pos,from,order,aliases);
                    if (!candidate.source.isEmpty()) {
                        plan.topOneSql=compileAccessQuery(candidate.source).sql;
                        plan.topOneTable=candidate.table; plan.topOneColumn=candidate.column;
                    }
                }
                QVector<Token> rank{{Token::Other,","}};
                if(plan.topPercent)rank.append({Token::Word,"CASE WHEN"});
                rank+=QVector<Token>{{Token::Word,order>=0?"RANK":"ROW_NUMBER"},{Token::Other,"("},{Token::Other,")"},{Token::Word,"OVER"},{Token::Other,"("}};
                if(order>=0)rank+=QVector<Token>{{Token::Word,"ORDER"},{Token::Word,"BY"}};
                bool termStart = true; int orderDepth = 0;
                for (qsizetype i = order<0?tokens.size():order + 2; i < tokens.size(); ++i) {
                    bool ordinal = false; tokens[i].value.toInt(&ordinal);
                    require(!(termStart && ordinal),"Jet SQL: TOP ORDER BY ordinals require expression binding");
                    const bool qualified = (i > order+2 && tokens[i-1].value == ".")
                        || (i+1 < tokens.size() && tokens[i+1].value == ".");
                    const auto alias = aliases.constFind(tokens[i].value.toCaseFolded());
                    if (!qualified && alias != aliases.cend() && tokens[i].kind != Token::String) {
                        rank.append({Token::Other,"("});
                        rank += alias.value(); rank.append({Token::Other,")"});
                    } else rank.append(tokens[i]);
                    if (tokens[i].value == "(") ++orderDepth;
                    else if (tokens[i].value == ")") --orderDepth;
                    termStart = orderDepth == 0 && tokens[i].value == ",";
                }
                rank.append({Token::Other,")"});
                if(plan.topPercent){const auto fraction=QString::number(plan.topPercent);rank.append({Token::Other,"<= ((COUNT(*) OVER () / 100) * "+fraction+" + (((COUNT(*) OVER () % 100) * "+fraction+" + 99) / 100)) THEN 1 ELSE 2 END"});}
                rank.append({Token::Word,"AS"}); rank.append({Token::Identifier,"__la_top_rank"});
                for (qsizetype i = rank.size(); i > 0; --i) tokens.insert(from,rank[i-1]);
                plan.hiddenRank = true;
            } else {
                tokens.append({Token::Word,"LIMIT"}); tokens.append({Token::Other,QString::number(plan.topLimit)});
            }
        }
    }
    QStringList output;
    for (qsizetype i = pos; i < tokens.size(); ++i) {
        const auto& token = tokens[i];
        if (token.kind == Token::Word && i + 2 < tokens.size() && tokens[i+1].value == "(" && tokens[i+2].value == ")") {
            const auto function = token.value.toCaseFolded();
            if (function == "date" || function == "now" || function == "time") {
                output << (function == "date" ? "datetime('now','localtime','start of day')"
                    : function == "now" ? "datetime('now','localtime')" : "strftime('1899-12-30 %H:%M:%S','now','localtime')");
                i += 2; continue;
            }
        }
        const bool legacyLike = i > pos && tokens[i-1].kind == Token::Word && tokens[i-1].value.compare("LIKE",Qt::CaseInsensitive) == 0;
        const bool like = legacyLike || token.likeParameter;
        const bool qualified = (i > pos && tokens[i-1].kind==Token::Word && tokens[i-1].value.compare("AS",Qt::CaseInsensitive)==0) || (i > pos && tokens[i-1].value == ".") || (i + 1 < tokens.size() && tokens[i+1].value == ".");
        const auto param = parameters.constFind(token.value.toCaseFolded());
        if ((token.kind == Token::Word || token.kind == Token::Identifier) && !qualified && param != parameters.cend()
            && !(i+1<tokens.size() && symbol(tokens[i+1],"("))) {
            plan.parameters[*param].likePattern |= like;
            plan.parameters[*param].direct |= !like;
            output << plan.parameters[*param].binding + (like ? "_like" : "");
            if (legacyLike) output << "ESCAPE '\\'";
        } else if (token.kind == Token::String) {
            output << literal(like ? pattern(token.value) : token.value);
            if (legacyLike) output << "ESCAPE '\\'";
        } else if (token.kind == Token::Identifier) output << identifier(token.value);
        else if(token.kind==Token::Word && i+1<tokens.size() && tokens[i+1].value=="(" && !nativeScalarSqlName(token.value).isEmpty())
            output << nativeScalarSqlName(token.value);
        else if (token.kind == Token::Word && token.value.compare("TRUE",Qt::CaseInsensitive) == 0) output << "-1";
        else if (token.kind == Token::Word && token.value.compare("FALSE",Qt::CaseInsensitive) == 0) output << "0";
        else output << token.value;
    }
    plan.sql = output.join(' ');
    if (plan.topLimit==0) {
        const auto candidate=simpleRightJoin(tokens,pos);
        if (!candidate.source.isEmpty()) {
            plan.rightJoinSql=compileAccessQuery(candidate.source).sql;
            plan.rightJoinSources=candidate.tables;
        }
    }
    if (!plan.makeTable.isEmpty()) {
        if (plan.topLimit || !plan.rightJoinSql.isEmpty()) throw VbaRuntimeError(3251,"Make-table TOP/RIGHT JOIN materialization unsupported");
        plan.sql="CREATE TABLE "+identifier(plan.makeTable)+" AS "+plan.sql;
        plan.daoQueryType=80;
    }
    QString exactProjectionSql;
    if(const int count=strictActionDates ? 0 : pureCurrencyParameterProjections(source,plan.parameters,&exactProjectionSql)) {for(auto& parameter:plan.parameters) if(parameter.type=="currency") parameter.currencyTicks=true;plan.sql=exactProjectionSql;plan.resultTypes=QVector<QString>(count,"CURRENCY_TICKS");}
    if(plan.deferredDistinctRow)plan.sql="SELECT FROM"; // Deliberately non-executable until physical field ownership is proven.
    plan.source=source; plan.compiledSql=plan.sql;
    return plan;
}
namespace {
class NumericFieldTypeCache final : public QObject {
public:
    using QObject::QObject;
    QString database;quint64 version{~quint64{0}};bool catalog{};
    struct Entry {QByteArray definition;QMap<QString,QString> physical,fields;};
    QMap<QString,Entry> entries;
};
QMap<QString,QString> numericSourceFields(QSqlDatabase db,const QString& table,const QMap<QString,QString>& physical) {
    if(!db.isOpen() || !db.driver() || db.driver()->thread()!=QThread::currentThread()) throw VbaRuntimeError(3420,"Numeric field metadata owner unavailable");
    NumericFieldTypeCache* cache=nullptr;for(auto* child:db.driver()->children()) if(auto* current=dynamic_cast<NumericFieldTypeCache*>(child)) {cache=current;break;}
    if(!cache) cache=new NumericFieldTypeCache(db.driver());
    QSqlQuery query(db);if(!query.exec("PRAGMA main.schema_version") || !query.next()) throw VbaRuntimeError(3146,"Numeric field schema version unavailable");
    const auto version=query.value(0).toULongLong();query.finish();
    if(!query.exec("SELECT 1 FROM main.sqlite_schema WHERE type='table' AND name='_la_table_schema' COLLATE NOCASE")) throw VbaRuntimeError(3146,"Numeric field catalog unavailable");
    const bool catalog=query.next();query.finish();
    if(cache->database!=db.databaseName() || cache->version!=version || cache->catalog!=catalog) {cache->entries.clear();cache->database=db.databaseName();cache->version=version;}
    cache->catalog=catalog;
    if(!cache->catalog) return {};
    query.prepare("SELECT definition,EXISTS(SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE),EXISTS(SELECT 1 FROM temp.sqlite_schema WHERE name='_la_table_schema' COLLATE NOCASE) FROM main._la_table_schema WHERE table_name=? COLLATE NOCASE");query.addBindValue(table);query.addBindValue(table);
    if(!query.exec()) throw VbaRuntimeError(3146,"Numeric field declaration unavailable");
    if(!query.next()) {if(query.lastError().isValid()) throw VbaRuntimeError(3146,"Numeric field declaration failed");return {};}
    const auto definition=query.value(0).toByteArray();const bool sourceShadow=query.value(1).toBool(),catalogShadow=query.value(2).toBool();
    if(query.next()) throw VbaRuntimeError(5,"Numeric field declaration ambiguous");query.finish();
    if(catalogShadow) throw VbaRuntimeError(3251,"Numeric field metadata has a TEMP shadow");if(sourceShadow) return {};
    const auto key=table.toCaseFolded();const auto previous=cache->entries.constFind(key);
    if(previous!=cache->entries.cend() && previous->definition==definition && previous->physical==physical) return previous->fields;
    if(definition.size()>4*1024*1024) throw VbaRuntimeError(3251,"Numeric field declaration exceeds supported size");
    const auto document=QJsonDocument::fromJson(definition);if(!document.isArray() || document.array().size()>255) throw VbaRuntimeError(3251,"Numeric field declaration invalid");
    static const QMap<QString,QString> types{{"DECIMAL","DECIMAL_EXACT"},{"NUMERIC","DECIMAL_EXACT"},{"BOOLEAN","BOOLEAN"},{"BIT","BOOLEAN"},{"TINYINT","INTEGER1"},{"SMALLINT","INTEGER2"},{"INT","INTEGER4"},{"SINGLE","SINGLE_REAL"},{"DOUBLE","DOUBLE"}};
    static const QSet<QString> storage{"DECIMAL_EXACT","INTEGER","INT","BIGINT","INTEGER1","INTEGER2","INTEGER4","BOOL","BOOLEAN","SINGLE_REAL","REAL","DOUBLE","FLOAT","FLOAT8"};
    QMap<QString,QString> result;QSet<QString> seen;
    for(const auto& entry:document.array()) {
        const auto value=entry.toObject();if(!value.value("name").isString() || (value.contains("source_type") && !value.value("source_type").isString())) throw VbaRuntimeError(3251,"Numeric field declaration invalid");
        const auto name=value.value("name").toString().toCaseFolded();if(seen.contains(name)) throw VbaRuntimeError(5,"Numeric field declaration ambiguous");seen.insert(name);
        const auto type=types.value(value.value("source_type").toString().toUpper()),stored=physical.value(name);
        if(type=="DECIMAL_EXACT") {
            const auto precision=value.value("source_precision"),scale=value.value("source_scale");const auto p=precision.toDouble(-1),s=scale.toDouble(-1);
            if(stored!="DECIMAL_EXACT" || !precision.isDouble() || !scale.isDouble() || p<1 || p>28 || std::floor(p)!=p || s<0 || s>p || std::floor(s)!=s) throw VbaRuntimeError(3251,"Exact Decimal source declaration/backing is not proven");
        }
        if(type.isEmpty() || !storage.contains(stored)) continue;
        const auto canonical=stored=="BOOL" ? QString("BOOLEAN") : stored;
        if(QSet<QString>{"DECIMAL_EXACT","INTEGER1","INTEGER2","INTEGER4","BOOLEAN","SINGLE_REAL","DOUBLE"}.contains(canonical) && canonical!=type) continue;
        result.insert(name,type);
    }
    if(cache->entries.size()>=128) cache->entries.clear();cache->entries.insert(key,{definition,physical,result});return result;
}
}
AccessQueryPlan compileAccessFindCriteria(const QString& criteria,const QMap<QString,QString>& fieldTypes) {
    return compileCurrencyQuery("SELECT IIf(("+criteria+"),1,0) FROM [__la_find_scope]",fieldTypes);
}

static bool sqlUsesExactCurrencyStorage(QSqlDatabase db,const QString& sql,QSet<QString>* dependencies=nullptr);
static QMap<QString,QString> installedViewTypes(QSqlDatabase db,const QString& name);
static bool verifiedQueryView(QSqlDatabase db,const QString& name);
static AccessQueryPlan resolveCurrencyQuery(QSqlDatabase db,const AccessQueryPlan& input) {
    if(input.deferredDistinctRow&&(input.source.isEmpty()||input.sql!=input.compiledSql))throw VbaRuntimeError(3251,"Deferred DISTINCTROW source was changed; recompile it");
    if(input.currencyParameterDerived) {
        if(input.source.isEmpty() || input.currencyParameterRootHash.size()!=32 || input.sql!=input.compiledSql || !std::any_of(input.parameters.cbegin(),input.parameters.cend(),[](const auto& p) {return p.currencyTicks;})) throw VbaRuntimeError(3251,"Exact Currency wrapper was modified; recompile it");
        return input;
    }
    if(input.source.isEmpty()) return input;
    if(input.sql!=input.compiledSql) { auto changed=input; changed.resultTypes.clear(); changed.source.clear(); return changed; }
    const auto functions=nativeVbaSqlFunctionResultTypes(db);
    auto source=input.currencyContextResolved ? compileAccessQuery(input.source) : input;
    if(source.deferredDistinctRow || !functions.isEmpty()) { source=compileCurrencyQuery(source.source,{},functions,false,nullptr,db); source.currencyContextResolved=true; }
    if(source.deferredDistinctRow)throw VbaRuntimeError(3251,"DISTINCTROW field ownership unavailable");
    if(!source.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive)) return source;
    const auto tokens=tokenize(source.source,false,true);
    const auto word=[&](qsizetype i,const char* value) { return i<tokens.size() && tokens[i].kind==Token::Word && tokens[i].value.compare(value,Qt::CaseInsensitive)==0; };
    const auto name=[&](qsizetype i) { return i<tokens.size() && (tokens[i].kind==Token::Word || tokens[i].kind==Token::Identifier); };
    qsizetype body=0;
    if(word(0,"PARAMETERS")) { while(body<tokens.size() && !symbol(tokens[body],";")) ++body; ++body; }
    if(word(body,"TRANSFORM")) {
        auto expanded=tokens;const auto shape=expandFixedCrosstab(expanded,body);
        if(!shape.extrema) return source;
        // Do not infer an aggregate type through saved views or temporary shadows.
        QSqlQuery physical(db);
        physical.prepare("SELECT 1 FROM main.sqlite_master WHERE type='table' AND name=? COLLATE NOCASE AND NOT EXISTS(SELECT 1 FROM temp.sqlite_master WHERE name=? COLLATE NOCASE)");
        physical.addBindValue(shape.table);physical.addBindValue(shape.table);
        if(!physical.exec() || !physical.next()) throw VbaRuntimeError(3251,"Typed crosstab aggregates require an unshadowed physical table");
        const QSet<QString> supported=shape.statistics ? QSet<QString>{"REAL","DOUBLE","SINGLE_REAL","INTEGER1","INTEGER2","INTEGER4"}
            : shape.summation ? fixedCrosstabSumInputs : QSet<QString>{"CURRENCY_REAL","SINGLE_REAL","INTEGER1","INTEGER2","INTEGER4","BOOL","BOOLEAN","DATE","DATETIME"};
        QMap<QString,QString> fields;
        const auto types=sqliteColumnTypes(db,shape.table);
        for(auto it=types.cbegin();it!=types.cend();++it) if(supported.contains(it.value())) {
            fields.insert(it.key(),it.value());fields.insert(shape.table.toCaseFolded()+'.'+it.key(),it.value());
            if(!shape.alias.isEmpty()) fields.insert(shape.alias.toCaseFolded()+'.'+it.key(),it.value());
        }
        if(!fields.contains(shape.argument)) throw VbaRuntimeError(3251,"Typed crosstab aggregate input type is unsupported or unavailable");
        auto resolved=compileCurrencyQuery(source.source,fields,functions);resolved.currencyContextResolved=true;return resolved;
    }
    if(!word(body,"SELECT") || source.daoQueryType==128) return source;
    // Bind each relation independently. An unqualified field can be inferred
    // only if a single input owns it, including inputs of non-numeric type.
    QMap<QString,QString> fields;
    QSet<QString> seen;
    struct Relation { QString qualifier,table; QStringList columns; };
    QVector<Relation> relations;
    QVector<Token> bound=tokens;
    bool exact=false,compound=false,unsupported=false;
    const auto declare=[&](const QString& name,const QString& type) {
        const auto key=name.toCaseFolded();
        if(seen.contains(key)) { fields.remove(key); return; }
        seen.insert(key);
        if(!type.isEmpty()) fields.insert(key,type);
    };
    static const QSet<QString> reserved{"where","group","having","order","limit","offset","left","right","full","inner","outer","natural","cross","join","on","using","union","except","intersect","indexed","not"};
    static const QSet<QString> declaredTypes{"INTEGER1","INTEGER2","INTEGER4","BOOL","BOOLEAN","SINGLE_REAL","DOUBLE","DATE","DATETIME","CURRENCY_REAL","CURRENCY_TICKS"};
    static thread_local int resolving=0;
    if(resolving>=16) throw VbaRuntimeError(3251,"Too many nested query sources");
    ++resolving;
    const auto release=qScopeGuard([&]{ --resolving; });
    qsizetype from=-1; int depth=0;
    for(qsizetype i=body+1;i<tokens.size();++i) {
        if(symbol(tokens[i],"(")) {++depth;continue;}
        if(symbol(tokens[i],")")) {--depth;continue;}
        if(word(i,"SELECT")) unsupported=true;
        if(depth) continue;
        if(word(i,"FROM")) { from=i;break; }
    }
    const auto unbound=[&]() {
        if(exact || sqlUsesExactCurrencyStorage(db,source.sql))
            throw VbaRuntimeError(3251,"Currency query source has no proven field binding");
        return source;
    };
    if(from<0) return unsupported ? unbound() : source;
    struct Derived { qsizetype begin,end; QString sql; };
    QVector<Derived> derived;
    bool first=true, inSources=true;
    // Jet nests JOIN trees in parentheses. Track the group level separately
    // from parentheses inside predicates and function argument lists.
    int groupLevel=0;
    depth=0;
    for(qsizetype i=from;i<tokens.size();++i) {
        if(word(i,"SELECT")) unsupported=true;
        if(symbol(tokens[i],"(")) {++depth; continue;}
        if(symbol(tokens[i],")")) {
            if(depth==groupLevel && groupLevel>0) --groupLevel;
            --depth;
            continue;
        }
        if(depth!=groupLevel) continue;
        if(word(i,"HAVING")) compound=true;
        if(inSources && (word(i,"NATURAL") || word(i,"USING"))) unsupported=true;
        if(word(i,"WHERE") || word(i,"GROUP") || word(i,"HAVING") || word(i,"ORDER") || word(i,"LIMIT"))
            inSources=false;
        if(!inSources || (i!=from && !word(i,"JOIN") && !symbol(tokens[i],","))) continue;
        qsizetype at=i+1;
        while(at<tokens.size() && symbol(tokens[at],"(") && !word(at+1,"SELECT")) {
            ++depth; ++groupLevel; ++at;
        }
        if(at>=tokens.size()) return unbound();
        QString table,alias;
        QStringList columns;
        QMap<QString,QString> types;
        if(symbol(tokens[at],"(") && word(at+1,"SELECT")) {
            int inner=1;qsizetype end=at+1;
            for(;end<tokens.size();++end) {
                if(symbol(tokens[end],"(")) ++inner;
                if(symbol(tokens[end],")") && --inner==0) break;
            }
            if(end>=tokens.size()) return unbound();
            const auto innerSql=renderJetTokens(tokens.mid(at+1,end-at-1));
            auto innerPlan=resolveCurrencyQuery(db,compileAccessQuery(innerSql));
            if(!innerPlan.parameters.isEmpty() || innerPlan.hiddenRank || innerPlan.daoQueryType!=0)
                return unbound();
            QVector<QString> columnTypes;
            // This local plan was just bound above. Inspect its actual SQL
            // once, without recursively rebinding the entire inner tree.
            innerPlan.source.clear();
            columns=accessQueryColumns(db,innerPlan,&columnTypes);
            for(int col=0;col<columns.size();++col) {
                const auto key=columns[col].toCaseFolded();
                if(types.contains(key)) return unbound();
                types.insert(key,columnTypes.value(col));
            }
            derived.append({at,end+1,innerPlan.sql});
            at=end+1;compound=true;
        } else {
            if(!name(at)) return unbound();
            const auto requested=tokens[at++].value;
            if(at<tokens.size() && symbol(tokens[at],".")) return unbound();
            QSqlQuery relation(db);
            relation.prepare("SELECT name,type FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE "
                             "UNION ALL SELECT name,type FROM main.sqlite_schema WHERE name=? COLLATE NOCASE LIMIT 1");
            relation.addBindValue(requested);relation.addBindValue(requested);
            if(!relation.exec()) throw VbaRuntimeError(3146,"Query source catalog unavailable");
            if(!relation.next()) { unsupported=true;continue; }
            table=relation.value(0).toString();
            const bool view=relation.value(1).toString()=="view";
            relation.finish();
            if(view && missingSqlDependency(db,"SELECT * FROM "+identifier(table))) return source;
            types=sqliteColumnTypes(db,table);
            const auto metadata=view ? installedViewTypes(db,table) : numericSourceFields(db,table,types);
            // SQLite supplies no declaration for a computed view field.
            // Raw SQL views have no verified Jet projection to recover its unit.
            if(view && metadata.isEmpty() && types.values().contains(QString{})
               && sqlUsesExactCurrencyStorage(db,"SELECT * FROM "+identifier(table))
               && !verifiedQueryView(db,table))
                throw VbaRuntimeError(3251,"Unproven Currency expression in SQL view");
            for(auto it=types.begin();it!=types.end();++it) {
                const auto physical=it.value();
                it.value()=metadata.value(it.key(),declaredTypes.contains(physical) ? physical : QString{});
            }
            compound|=view;
        }
        if(word(at,"AS")) ++at;
        if(at<tokens.size() && tokens[at].kind==Token::String && relationNameToken(tokens[at])) {
            bound[at].kind=Token::Identifier;
            alias=tokens[at++].value;
        } else if(name(at) && (tokens[at].kind==Token::Identifier || !reserved.contains(tokens[at].value.toCaseFolded())))
            alias=tokens[at++].value;
        const auto qualifier=alias.isEmpty() ? table : alias;
        relations.append({qualifier,table,columns});
        for(auto it=types.cbegin();it!=types.cend();++it) {
            exact|=it.value()=="CURRENCY_TICKS";
            declare(it.key(),it.value());
            if(!qualifier.isEmpty()) declare(qualifier+'.'+it.key(),it.value());
        }
        compound|=!first;first=false;
        i=at-1;
    }
    if(unsupported) return unbound();
    // Preserve the established non-Currency binding of complex sources.
    if(!exact && compound) return source;
    if(fields.isEmpty()) return source;
    for(auto it=derived.crbegin();it!=derived.crend();++it)
        replaceTokens(bound,it->begin,it->end,{{Token::Other,"("+it->sql+")"}});
    // A star used to skip type checking for every neighbouring expression.
    // Expand only top-level projection stars, in declaration order. Count(*)
    // and multiplication are ordinary expressions and must stay untouched.
    if(exact) {
        auto firstColumn=body+1;
        if(word(firstColumn,"DISTINCT") || word(firstColumn,"DISTINCTROW") || word(firstColumn,"ALL")) ++firstColumn;
        if(word(firstColumn,"TOP")){firstColumn+=2;if(word(firstColumn,"PERCENT"))++firstColumn;}
        QVector<Token> projection;
        int level=0;
        for(auto i=firstColumn,begin=firstColumn;i<=from;++i) {
            if(symbol(tokens[i],"(")) ++level;
            if(symbol(tokens[i],")")) --level;
            if(level || (i!=from && !symbol(tokens[i],","))) continue;
            const bool qualified=i==begin+3 && name(begin) && symbol(tokens[begin+1],".");
            if((qualified || i==begin+1) && symbol(tokens[i-1],"*")) {
                bool found=false;
                for(auto& relation:relations) {
                    if(qualified && relation.qualifier.compare(tokens[begin].value,Qt::CaseInsensitive)!=0) continue;
                    if(relation.columns.isEmpty() && !relation.table.isEmpty()) {
                        QSqlQuery schema(db);
                        if(!schema.exec("PRAGMA table_xinfo("+identifier(relation.table)+")")) return unbound();
                        while(schema.next()) if(schema.value(6).toInt()!=1) relation.columns.append(schema.value(1).toString());
                        if(schema.lastError().isValid()) return unbound();
                    }
                    if(relation.columns.isEmpty() || (relation.qualifier.isEmpty() && relations.size()>1)) return unbound();
                    for(const auto& column:relation.columns) {
                        if(found) projection.append({Token::Other,","});
                        if(!relation.qualifier.isEmpty()) {
                            projection.append({Token::Identifier,relation.qualifier});
                            projection.append({Token::Other,"."});
                        }
                        projection.append({Token::Identifier,column});
                        found=true;
                        if(projection.size()>65536) return unbound();
                    }
                }
                if(!found) return unbound();
            } else projection+=tokens.mid(begin,i-begin);
            if(i!=from) projection.append(tokens[i]);
            begin=i+1;
        }
        replaceTokens(bound,firstColumn,from,projection);
    }
    auto resolved=compileCurrencyQuery(source.source,fields,functions,false,&bound,db);
    resolved.currencyContextResolved=true;
    return resolved;
}
static bool checkedSqlStorageType(const QString& type) {
    static const QSet<QString> types{"DECIMAL_EXACT","CURRENCY_TICKS","CURRENCY_REAL","SINGLE_REAL","INTEGER1","INTEGER2","INTEGER4","BOOL","BOOLEAN","DATE","DATETIME"};
    return types.contains(type);
}
static QMap<QString,QPair<int,int>> decimalActionShapes(QSqlDatabase db,const QString& table,const QMap<QString,QString>& types) {
    if(!types.values().contains("DECIMAL_EXACT")) return {};
    QSqlQuery proof(db);proof.prepare("SELECT 1 FROM main.sqlite_schema WHERE name=? COLLATE NOCASE AND type='table' AND NOT EXISTS(SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE)");proof.addBindValue(table);proof.addBindValue(table);
    if(!proof.exec() || !proof.next()) throw VbaRuntimeError(3251,"Decimal action requires an unshadowed physical main table");
    return nativeTableDecimalTypes(db,table);
}
static QString checkedSqlStorageValue(const QString& type,const QString& value,const QString& inputKind={},QPair<int,int> decimalShape={0,0}) {
    if(type=="CURRENCY_TICKS" || type=="CURRENCY_REAL") return "linaccess_jet_currency_field_store("+literal(type)+','+literal(inputKind)+','+value+')';
    if(type=="DECIMAL_EXACT") {
        if(decimalShape.first<1 || decimalShape.first>28 || decimalShape.second<0 || decimalShape.second>decimalShape.first) throw VbaRuntimeError(3251,"Decimal action target precision/scale is not proven");
        return "linaccess_jet_decimal_store("+literal(inputKind)+','+value+','+QString::number(decimalShape.first)+','+QString::number(decimalShape.second)+')';
    }
    if(inputKind=="DECIMAL_EXACT" || inputKind=="CURRENCY_TICKS") throw VbaRuntimeError(3251,"Decimal action input requires a Decimal target or explicit conversion");
    if(checkedSqlStorageType(type)) return "linaccess_jet_field_store("+literal(type)+','+value+')';
    return value;
}
static QString currencyParameterHeader(const AccessQueryPlan& plan) {
    QStringList declarations;
    for(const auto& parameter:plan.parameters) declarations.append(renderJetTokens({{Token::Identifier,parameter.name}})+' '+parameter.type);
    return declarations.isEmpty()?QString{}:"PARAMETERS "+declarations.join(',')+"; ";
}
static bool wholeNamedCall(const QVector<Token>& code,const QString& function) {
    if(code.size()<4||code.front().kind!=Token::Word||code.front().value.compare(function,Qt::CaseInsensitive)!=0||
       !symbol(code[1],"(")||!symbol(code.back(),")"))return false;
    int depth=0;
    for(qsizetype at=1;at<code.size();++at) {
        if(symbol(code[at],"("))++depth;
        else if(symbol(code[at],")")) {if(--depth==0)return at==code.size()-1;if(depth<0)return false;}
    }
    return false;
}
static QString currencyActionExpression(QSqlDatabase db,const AccessQueryPlan& plan,const QVector<Token>& code,const QMap<QString,QString>& fields={},QString* inputKind=nullptr,const QString& targetType={}) {
    const auto expression=compileCurrencyQuery(currencyParameterHeader(plan)+"SELECT "+renderJetTokens(code)+" AS [__la_currency_expr]",fields,nativeVbaSqlFunctionResultTypes(db),true);
    if(inputKind) *inputKind=expression.resultTypes.value(0);
    const auto compiled=expression.sql;
    const QString prefix="SELECT ",suffix=" AS "+identifier("__la_currency_expr");
    if(!compiled.startsWith(prefix) || !compiled.endsWith(suffix)) throw VbaRuntimeError(3251,"Typed action expression shape unsupported");
    auto value=compiled.mid(prefix.size(),compiled.size()-prefix.size()-suffix.size());
    // Direct VALUES/SET assignment to a proven exact Currency column is an
    // exact result consumer, just like explicit exact Currency arithmetic.
    // Accept only a whole, original CCur call and its corresponding compiled
    // root callback. Do not rewrite inner conversions, arbitrary expressions
    // or a REAL/text target; their existing result contracts are unchanged.
    if(inputKind&&targetType=="CURRENCY_TICKS"&&*inputKind=="CURRENCY_REAL"&&wholeNamedCall(code,"CCur")) {
        const auto generated=tokenize(value,true);
        const auto raw=QString("linaccess_jet_ccur"),typed=QString("linaccess_jet_ccur_typed");
        const auto function=wholeNamedCall(generated,raw)?raw:wholeNamedCall(generated,typed)?typed:QString{};
        if(!function.isEmpty()&&value.startsWith(function,Qt::CaseInsensitive)) {
            value.replace(0,function.size(),function==raw?"linaccess_jet_ccur_exact":"linaccess_jet_ccur_exact_typed");
            *inputKind="CURRENCY_TICKS";
        }
    }
    return value;
}

// Only the checked positional append consumer may promote a whole explicit
// CCur projection. Do not change WHERE/ORDER/GROUP/DISTINCT/alias semantics,
// nested calls, wildcard expansion, or unrelated REAL consumers. Retain the
// exact generated SQL bytes outside the selected root function names.
static QVector<QPair<qsizetype,qsizetype>> plainAppendProjections(const QVector<Token>& code) {
    const auto word=[&](qsizetype i,const char* value){return i<code.size()&&code[i].kind==Token::Word&&code[i].value.compare(value,Qt::CaseInsensitive)==0;};
    if(!word(0,"SELECT")||word(1,"DISTINCT")||word(1,"DISTINCTROW")||word(1,"ALL")||word(1,"TOP"))return {};
    QVector<QPair<qsizetype,qsizetype>> spans;qsizetype begin=1;int depth=0;bool finished=false;
    for(qsizetype at=1;at<=code.size();++at) {
        const auto end=at==code.size();
        if(!end&&symbol(code[at],"("))++depth;
        else if(!end&&symbol(code[at],")")) {if(--depth<0)return {};}
        if(depth)continue;
        if(!end&&(word(at,"GROUP")||word(at,"ORDER")||word(at,"HAVING")||word(at,"UNION")||word(at,"INTERSECT")||word(at,"EXCEPT")||word(at,"LIMIT")))return {};
        if(finished)continue;
        const bool boundary=end||word(at,"FROM")||word(at,"WHERE")||symbol(code[at],";");
        if(boundary||symbol(code[at],",")) {
            if(begin==at)return {};
            if((at==begin+1&&symbol(code[begin],"*"))||(at==begin+3&&symbol(code[begin+1],".")&&symbol(code[begin+2],"*")))return {};
            spans.append({begin,at});begin=at+1;finished=boundary;
        }
    }
    return depth==0&&finished ? spans : QVector<QPair<qsizetype,qsizetype>>{};
}
static QSet<qsizetype> exactAppendCurrencyRoots(const QVector<Token>& original,const AccessQueryPlan& select,
        const QStringList& outputNames,const QStringList& targets,const QMap<QString,QString>& targetTypes,QString& sql) {
    QSet<qsizetype> exact;
    const auto count=targets.size();
    if(select.resultTypes.size()!=count||outputNames.size()!=count)return exact;
    const auto input=plainAppendProjections(original);
    if(input.size()!=count)return exact;
    QVector<qsizetype> offsets;
    const auto compiled=tokenize(sql,true,false,&offsets);
    const auto output=plainAppendProjections(compiled);
    if(output.size()!=count||offsets.size()!=compiled.size())return exact;
    const auto name=[](const Token& token){return token.kind==Token::Word||token.kind==Token::Identifier;};
    const auto as=[](const Token& token){return token.kind==Token::Word&&token.value.compare("AS",Qt::CaseInsensitive)==0;};
    const QString raw="linaccess_jet_ccur",typed="linaccess_jet_ccur_typed";
    for(qsizetype i=count;i-->0;) {
        if(targetTypes.value(targets[i].toCaseFolded())!="CURRENCY_TICKS"||select.resultTypes[i]!="CURRENCY_REAL")continue;
        auto [first,last]=input[i];
        if(last-first>=3&&as(original[last-2])&&name(original[last-1]))last-=2;
        if(!wholeNamedCall(original.mid(first,last-first),"CCur"))continue;
        auto [start,stop]=output[i];
        if(stop-start<3||!as(compiled[stop-2])||!name(compiled[stop-1]))continue;
        // SQLite can resolve same-SELECT aliases inside predicates. A promoted
        // result must not be referenced by any other token, including another
        // projection, a physical source name, or a duplicate alias.
        const auto alias=compiled[stop-1].value;
        if(alias!=outputNames[i])continue;
        bool referenced=false;
        for(qsizetype j=0;j<compiled.size();++j)
            if(j!=stop-1&&name(compiled[j])&&compiled[j].value.compare(alias,Qt::CaseInsensitive)==0){referenced=true;break;}
        if(referenced)continue;
        const auto expression=compiled.mid(start,stop-start-2);
        const auto function=wholeNamedCall(expression,raw)?raw:wholeNamedCall(expression,typed)?typed:QString{};
        if(function.isEmpty()||sql.mid(offsets[start],function.size()).compare(function,Qt::CaseInsensitive)!=0)continue;
        sql.replace(offsets[start],function.size(),function==raw?"linaccess_jet_ccur_exact":"linaccess_jet_ccur_exact_typed");
        exact.insert(i);
    }
    return exact;
}

static void requireMainActionTable(QSqlDatabase db,const QString& table) {
    QSqlQuery proof(db);
    proof.prepare("SELECT 1 FROM main.sqlite_schema WHERE name=? COLLATE NOCASE AND type='table' "
                  "AND NOT EXISTS(SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE)");
    proof.addBindValue(table);
    proof.addBindValue(table);
    if(!proof.exec() || !proof.next()) throw VbaRuntimeError(3251,"Typed action requires an unshadowed physical main table");
}

static QString checkedInsertSql(QSqlDatabase db,const AccessQueryPlan& plan,bool* acceptedInsert=nullptr) {
    if(acceptedInsert) *acceptedInsert=false;
    if(plan.source.isEmpty() || plan.sql!=plan.compiledSql) return plan.sql;
    const auto tokens=tokenize(plan.source);
    const auto word=[&](qsizetype i,const char* value) { return i<tokens.size() && tokens[i].kind==Token::Word && tokens[i].value.compare(value,Qt::CaseInsensitive)==0; };
    const auto name=[&](qsizetype i) { return i<tokens.size() && (tokens[i].kind==Token::Word || tokens[i].kind==Token::Identifier); };
    qsizetype pos=0;
    if(word(0,"PARAMETERS")) { while(pos<tokens.size() && !symbol(tokens[pos],";")) ++pos; ++pos; }
    if(!word(pos,"INSERT") || !word(pos+1,"INTO") || pos+2>=tokens.size() || !relationNameToken(tokens[pos+2])) return plan.sql;
    const auto requested=tokens[pos+2].value; pos+=3;
    QString table;
    for(const auto& candidate:db.tables(QSql::Tables)) if(candidate.compare(requested,Qt::CaseInsensitive)==0) { table=candidate; break; }
    if(table.isEmpty()) return plan.sql;
    QStringList columns;
    if(pos<tokens.size() && symbol(tokens[pos],"(")) {
        ++pos;
        while(true) {
            if(!name(pos)) return plan.sql;
            columns.append(tokens[pos++].value);
            if(pos>=tokens.size()) return plan.sql;
            if(symbol(tokens[pos],")")) { ++pos; break; }
            if(!symbol(tokens[pos++],",")) return plan.sql;
        }
    } else {
        const auto record=db.record(table);
        for(int i=0;i<record.count();++i) columns.append(record.fieldName(i));
    }
    const auto types=sqliteColumnTypes(db,table);const auto decimalShapes=decimalActionShapes(db,table,types);const bool defaultOnly=word(pos,"DEFAULT") && word(pos+1,"VALUES");QStringList defaultTargets,defaultValues;
    if(types.values().contains("CURRENCY_TICKS")) requireMainActionTable(db,table);
    for(const auto& column:columns) if(types.value(column.toCaseFolded())=="DECIMAL_EXACT" && !decimalShapes.contains(column.toCaseFolded())) throw VbaRuntimeError(3251,"Decimal action target precision/scale is not proven");
    if(types.values().contains("SINGLE_REAL")) {
        QSqlQuery defaults(db);if(!defaults.exec("PRAGMA table_info("+identifier(table)+")")) throw VbaRuntimeError(3146,"Single defaults unavailable");
        while(defaults.next()) if(types.value(defaults.value(1).toString().toCaseFolded())=="SINGLE_REAL" && !defaults.value(4).isNull() && (defaultOnly || !columns.contains(defaults.value(1).toString(),Qt::CaseInsensitive))) {
            auto declaration=defaults.value(4).toString().trimmed();if(declaration.startsWith('+') || declaration.startsWith('-')) declaration=declaration.left(1)+declaration.mid(1).trimmed();const auto literal=declaration.compare("TRUE",Qt::CaseInsensitive)==0 ? std::optional<QString>{"1"} : accessLiteralDefaultSql(declaration);if(!literal) throw VbaRuntimeError(3251,"Nonliteral Single defaults are unsupported");
            QSqlQuery value(db);if(!value.exec("SELECT "+*literal) || !value.next()) throw VbaRuntimeError(3146,"Single default unavailable");const auto raw=value.value(0);const auto stored=sqlFieldValue(qtFieldValue(raw,{}),"SINGLE_REAL");bool numeric=false;const auto number=raw.toDouble(&numeric);
            if((raw.isNull() && stored.isNull()) || (numeric && number==stored.toDouble())) continue;defaultTargets.append(identifier(defaults.value(1).toString()));defaultValues.append(checkedSqlStorageValue("SINGLE_REAL",*literal));
        }
        if(defaults.lastError().isValid()) throw VbaRuntimeError(3146,"Single defaults unavailable");
    }
    if(defaultOnly && !defaultTargets.isEmpty()) {installJetSqlFunctions(db);return "INSERT INTO "+identifier(table)+'('+defaultTargets.join(',')+") VALUES ("+defaultValues.join(',')+')';}
    if(defaultOnly) {auto end=pos+2;if(end<tokens.size() && symbol(tokens[end],";")) ++end;if(end!=tokens.size()) return plan.sql;installJetSqlFunctions(db);if(acceptedInsert) *acceptedInsert=true;return plan.sql;}
    bool checked=types.values().contains("CURRENCY_TICKS");
    for(const auto& column:columns) checked|=checkedSqlStorageType(types.value(column.toCaseFolded()));
    if(!checked) return plan.sql;
    if(word(pos,"SELECT")) {
        // Keep append inference bounded to one physical SELECT source. The CTE
        // fixes positional labels (including duplicate output names) and freezes
        // self-appends before conversion/insertion starts.
        qsizetype from=-1; int depth=0;
        for(qsizetype i=pos+1;i<tokens.size();++i) {
            if(word(i,"SELECT") || word(i,"TOP") || word(i,"JOIN") || word(i,"UNION") || word(i,"INTERSECT") || word(i,"EXCEPT") || word(i,"HAVING")) return plan.sql;
            if(symbol(tokens[i],"(")) ++depth;
            else if(symbol(tokens[i],")")) --depth;
            else if(depth==0 && word(i,"FROM")) { if(from>=0) return plan.sql; from=i; }
            if(depth<0 || (symbol(tokens[i],";") && i!=tokens.size()-1)) return plan.sql;
        }
        if(depth!=0) return plan.sql;
        if(from>=0) {
            if(from+1>=tokens.size() || !relationNameToken(tokens[from+1]) || !db.tables(QSql::Tables).contains(tokens[from+1].value,Qt::CaseInsensitive)) return plan.sql;
            requireMainActionTable(db,tokens[from+1].value);
            const auto boundary=[&](qsizetype i) { return i>=tokens.size() || word(i,"WHERE") || word(i,"GROUP") || word(i,"ORDER") || symbol(tokens[i],";"); };
            qsizetype next=from+2;
            if(word(next,"AS")) { ++next; if(!name(next)) return plan.sql; ++next; }
            else if(!boundary(next) && name(next)) ++next;
            if(!boundary(next)) return plan.sql;
        }
        auto select=resolveCurrencyQuery(db,compileAccessQuery(currencyParameterHeader(plan)+renderJetTokens(tokens.mid(pos))));
        QVector<QString> sourceTypes;
        const auto outputNames=accessQueryColumns(db,select,&sourceTypes);
        if(outputNames.size()!=columns.size()) return plan.sql;
        auto source=select.sql;
        const auto exactRoots=exactAppendCurrencyRoots(tokens.mid(pos),select,outputNames,columns,types,source);
        source=resolveQueryOrigins(db,source).trimmed(); if(source.endsWith(';')) source.chop(1);
        QString cte="__la_typed_append";
        while(std::any_of(tokens.cbegin(),tokens.cend(),[&](const Token& token) { return token.value.compare(cte,Qt::CaseInsensitive)==0; })) cte+='_';
        QStringList targets,labels,values;
        for(qsizetype i=0;i<columns.size();++i) {
            targets.append(identifier(columns[i])); const auto label=identifier("c"+QString::number(i)); labels.append(label);
            // A wildcard expands at prepare time. Keep its exact physical
            // storage, but do not treat arbitrary SQL declarations as VBA types.
            const auto input=exactRoots.contains(i) ? QString("CURRENCY_TICKS") :
                sourceTypes.value(i)=="CURRENCY_TICKS" ? sourceTypes[i] : select.resultTypes.value(i);
            values.append(checkedSqlStorageValue(types.value(columns[i].toCaseFolded()),label,input,decimalShapes.value(columns[i].toCaseFolded())));
        }
        installJetSqlFunctions(db);
        targets+=defaultTargets;values+=defaultValues;if(acceptedInsert) *acceptedInsert=true;
        return "WITH "+identifier(cte)+'('+labels.join(',')+") AS MATERIALIZED ("+source+") INSERT INTO "+identifier(table)+'('+targets.join(',')+") SELECT "+values.join(',')+" FROM "+identifier(cte);
    }
    if(!word(pos,"VALUES") || pos+1>=tokens.size() || !symbol(tokens[pos+1],"(")) return plan.sql;
    pos+=2; auto start=pos; int depth=0; bool closed=false; QVector<QVector<Token>> expressions;
    for(;pos<tokens.size();++pos) {
        if(word(pos,"SELECT")) return plan.sql;
        if(symbol(tokens[pos],"(")) ++depth;
        else if(symbol(tokens[pos],")")) {
            if(depth==0) { if(pos==start) return plan.sql; expressions.append(tokens.mid(start,pos-start)); ++pos; closed=true; break; }
            --depth;
        } else if(depth==0 && symbol(tokens[pos],",")) {
            if(pos==start) return plan.sql;
            expressions.append(tokens.mid(start,pos-start)); start=pos+1;
        }
    }
    if(pos<tokens.size() && symbol(tokens[pos],";")) ++pos;
    if(!closed || pos!=tokens.size() || expressions.size()!=columns.size()) return plan.sql;
    QStringList targets,values;
    for(qsizetype i=0;i<columns.size();++i) {
        targets.append(identifier(columns[i]));QString inputKind;auto value=currencyActionExpression(db,plan,expressions[i],{},&inputKind,types.value(columns[i].toCaseFolded()));
        value=checkedSqlStorageValue(types.value(columns[i].toCaseFolded()),value,inputKind,decimalShapes.value(columns[i].toCaseFolded()));
        values.append(value);
    }
    installJetSqlFunctions(db);
    targets+=defaultTargets;values+=defaultValues;if(acceptedInsert) *acceptedInsert=true;
    return "INSERT INTO "+identifier(table)+'('+targets.join(',')+") VALUES ("+values.join(',')+')';
}

// Proven native input kinds are shared by UPDATE expressions and DELETE criteria.
static QMap<QString,QString> nativeActionFieldTypes(QSqlDatabase db,const QString& table,const QString& alias,const QMap<QString,QString>& types) {
    static const QSet<QString> supported{"DECIMAL_EXACT","CURRENCY_TICKS","DATETIME","DATE","BOOL","BOOLEAN","SINGLE_REAL","CURRENCY_REAL","INTEGER1","INTEGER2","INTEGER4","DOUBLE"};
    QMap<QString,QString> fields;
    for(auto it=types.cbegin();it!=types.cend();++it) if(supported.contains(it.value())) {
        fields.insert(it.key(),it.value());fields.insert(table.toCaseFolded()+'.'+it.key(),it.value());
        if(!alias.isEmpty()) fields.insert(alias.toCaseFolded()+'.'+it.key(),it.value());
    }
    if(fields.isEmpty()) return fields;
    requireMainActionTable(db,table);
    return fields;
}
static QString checkedDeleteSql(QSqlDatabase db,const AccessQueryPlan& plan,bool& acceptedDelete) {
    acceptedDelete=false;
    if(plan.source.isEmpty() || plan.sql!=plan.compiledSql) return plan.sql;
    const auto tokens=tokenize(plan.source);
    const auto word=[&](qsizetype i,const char* value) {return i<tokens.size() && tokens[i].kind==Token::Word && tokens[i].value.compare(value,Qt::CaseInsensitive)==0;};
    const auto name=[&](qsizetype i) {return i<tokens.size() && (tokens[i].kind==Token::Word || tokens[i].kind==Token::Identifier);};
    qsizetype pos=0;if(word(pos,"PARAMETERS")) {while(pos<tokens.size() && !symbol(tokens[pos],";")) ++pos;++pos;}
    if(!word(pos,"DELETE")) return plan.sql;
    ++pos;if(pos<tokens.size() && symbol(tokens[pos],"*")) ++pos;
    if(!word(pos,"FROM") || pos+1>=tokens.size() || !relationNameToken(tokens[pos+1])) return plan.sql;
    const auto requested=tokens[pos+1].value;pos+=2;QString table,alias;
    for(const auto& candidate:db.tables(QSql::Tables)) if(candidate.compare(requested,Qt::CaseInsensitive)==0) {table=candidate;break;}
    if(table.isEmpty()) return plan.sql;
    if(word(pos,"AS")) {++pos;if(!name(pos)) return plan.sql;alias=tokens[pos++].value;}
    else if(!word(pos,"WHERE") && name(pos)) alias=tokens[pos++].value;
    if(pos==tokens.size() || (pos+1==tokens.size() && symbol(tokens[pos],";"))) {
        // A whole-table DELETE has no expressions which could consume ticks.
        acceptedDelete=true;
        return plan.sql;
    }
    if(!word(pos,"WHERE")) return plan.sql;
    const auto start=++pos;auto end=tokens.size();if(end>start && symbol(tokens[end-1],";")) --end;
    if(start>=end) return plan.sql;
    for(auto at=start;at<end;++at) if(word(at,"SELECT")) return plan.sql;
    const auto fields=nativeActionFieldTypes(db,table,alias,sqliteColumnTypes(db,table));if(fields.isEmpty()) return plan.sql;
    QString predicateKind;const auto predicate=currencyActionExpression(db,plan,tokens.mid(start,end-start),fields,&predicateKind);
    if(predicateKind=="DECIMAL_EXACT") throw VbaRuntimeError(3251,"Decimal action criteria require explicit Boolean conversion");
    installJetSqlFunctions(db);
    acceptedDelete=true;
    return "DELETE FROM "+identifier(table)+(alias.isEmpty()?QString{}:" AS "+identifier(alias))+" WHERE "+predicate;
}

// Only direct physical-table UPDATEs enter this path. Joined actions retain
// their existing materialized-source/identity handling.
static QString checkedUpdateSql(QSqlDatabase db,const AccessQueryPlan& plan,bool* acceptedUpdate=nullptr) {
    if(acceptedUpdate) *acceptedUpdate=false;
    if(plan.source.isEmpty() || plan.sql!=plan.compiledSql) return plan.sql;
    const auto tokens=tokenize(plan.source);
    const auto word=[&](qsizetype i,const char* value) { return i<tokens.size() && tokens[i].kind==Token::Word && tokens[i].value.compare(value,Qt::CaseInsensitive)==0; };
    const auto name=[&](qsizetype i) { return i<tokens.size() && (tokens[i].kind==Token::Word || tokens[i].kind==Token::Identifier); };
    qsizetype pos=0;
    if(word(0,"PARAMETERS")) { while(pos<tokens.size() && !symbol(tokens[pos],";")) ++pos; ++pos; }
    if(!word(pos,"UPDATE") || pos+1>=tokens.size() || !relationNameToken(tokens[pos+1])) return plan.sql;
    const auto requested=tokens[++pos].value; ++pos;
    QString alias;
    if(word(pos,"AS")) { ++pos; if(!name(pos)) return plan.sql; alias=tokens[pos++].value; }
    else if(!word(pos,"SET") && name(pos)) alias=tokens[pos++].value;
    if(!word(pos,"SET")) return plan.sql;
    const auto start=++pos;
    qsizetype end=tokens.size(),where=-1; int depth=0;
    QVector<qsizetype> separators;
    for(qsizetype i=start;i<tokens.size();++i) {
        if(word(i,"SELECT") || word(i,"FROM") || word(i,"RETURNING")) return plan.sql;
        if(symbol(tokens[i],"(")) ++depth;
        else if(symbol(tokens[i],")")) --depth;
        else if(depth==0 && word(i,"WHERE")) { if(where>=0) return plan.sql; where=i; }
        else if(depth==0 && symbol(tokens[i],",") && where<0) separators.append(i);
        else if(depth==0 && symbol(tokens[i],";")) { if(i!=tokens.size()-1) return plan.sql; end=i; }
        if(depth<0) return plan.sql;
    }
    if(depth!=0) return plan.sql;
    QString table;
    for(const auto& candidate:db.tables(QSql::Tables)) if(candidate.compare(requested,Qt::CaseInsensitive)==0) { table=candidate; break; }
    if(table.isEmpty()) return plan.sql;
    const auto types=sqliteColumnTypes(db,table);
    const auto fields=nativeActionFieldTypes(db,table,alias,types);
    const auto decimalShapes=decimalActionShapes(db,table,types);
    struct Assignment { QString column; QVector<Token> expression; QString targetType; };
    QVector<Assignment> assignments; bool checkedTarget=false;
    separators.append(where>=0 ? where : end);
    for(const auto stop:separators) {
        QString column;
        if(name(pos) && pos+1<stop && symbol(tokens[pos+1],"=")) { column=tokens[pos].value; pos+=2; }
        else if(name(pos) && pos+3<stop && symbol(tokens[pos+1],".") && name(pos+2) && symbol(tokens[pos+3],"=")) {
            const auto qualifier=tokens[pos].value;
            if(qualifier.compare(alias.isEmpty()?table:alias,Qt::CaseInsensitive)!=0) return plan.sql;
            column=tokens[pos+2].value; pos+=4;
        } else return plan.sql;
        if(pos>=stop) return plan.sql;
        const auto targetType=types.value(column.toCaseFolded());
        checkedTarget|=checkedSqlStorageType(targetType); assignments.append({column,tokens.mid(pos,stop-pos),targetType}); pos=stop+1;
    }
    if(!checkedTarget && fields.isEmpty()) return plan.sql;
    const auto expression=[&](const QVector<Token>& code) {QString kind;const auto value=currencyActionExpression(db,plan,code,fields,&kind);if(kind=="DECIMAL_EXACT") throw VbaRuntimeError(3251,"Decimal action criteria require explicit Boolean conversion");return value;};
    QStringList set;
    for(const auto& assignment:assignments) {
        QString inputKind;auto value=currencyActionExpression(db,plan,assignment.expression,fields,&inputKind,assignment.targetType);
        value=checkedSqlStorageValue(assignment.targetType,value,inputKind,decimalShapes.value(assignment.column.toCaseFolded()));
        set.append(identifier(assignment.column)+'='+value);
    }
    auto result="UPDATE "+identifier(table)+(alias.isEmpty()?QString{}:" AS "+identifier(alias))+" SET "+set.join(',');
    if(where>=0) result+=" WHERE "+expression(tokens.mid(where+1,end-where-1));
    installJetSqlFunctions(db);if(acceptedUpdate) *acceptedUpdate=true;
    return result;
}
// Follow the SQL that SQLite would actually execute, including installed view
// definitions. An expression in a view can hide all physical column metadata.
// Never prepare or run the view body to determine its dependencies.
static bool sqlUsesExactCurrencyStorage(QSqlDatabase db,const QString& sql,QSet<QString>* dependencies) {
    bool exact=false;
    QSet<QString> visited;
    QVector<QString> pending{sql};
    while(!pending.isEmpty()) {
        const auto tokens=tokenize(pending.takeLast(),true);
        const auto word=[&](qsizetype i,const char* value) {
            return i<tokens.size() && tokens[i].kind==Token::Word && tokens[i].value.compare(value,Qt::CaseInsensitive)==0;
        };
        QSet<int> fromScopes;
        int depth=0;
        for(qsizetype at=0;at+1<tokens.size();++at) {
            if(symbol(tokens[at],"(")) ++depth;
            else if(symbol(tokens[at],")")) fromScopes.remove(depth--);
            static const QSet<QString> boundaries{"where","group","having","order","limit","union","intersect","except","returning"};
            if(tokens[at].kind==Token::Word && boundaries.contains(tokens[at].value.toCaseFolded())) fromScopes.remove(depth);
            const bool update=word(at,"UPDATE");
            const bool from=word(at,"FROM");
            if(from) fromScopes.insert(depth);
            if(!update && !from && !word(at,"INTO") && !word(at,"JOIN") && !(symbol(tokens[at],",") && fromScopes.contains(depth))) continue;
            auto next=at+1;
            if(update && word(next,"OR")) next+=2; // SQLite conflict clause
            while(next<tokens.size() && symbol(tokens[next],"(")) {
                if(!word(next+1,"SELECT")) fromScopes.insert(depth+static_cast<int>(next-at));
                ++next;
            }
            if(next>=tokens.size() || word(next,"SELECT")) continue;
            if(!relationNameToken(tokens[next])) throw VbaRuntimeError(3251,"SQL relation cannot be checked for Currency storage");
            if(next+2<tokens.size() && symbol(tokens[next+1],".")) {
                const auto schema=tokens[next].value.toCaseFolded();
                if((schema!="main" && schema!="temp") || !relationNameToken(tokens[next+2]))
                    throw VbaRuntimeError(3251,"Unknown Currency source schema");
                next+=2;
            }
            const auto relation=tokens[next].value;
            if(visited.contains(relation)) continue;
            if(visited.size()>=128) throw VbaRuntimeError(3251,"Currency dependency limit exceeded");
            visited.insert(relation);
            if(dependencies) dependencies->insert(relation.toCaseFolded());
            // Check both schemas, even for an unqualified reference. A main
            // view always resolves its own tables in main despite temp shadows.
            QSqlQuery sources(db);
            sources.prepare("SELECT 'main',type,sql FROM main.sqlite_schema WHERE name=? COLLATE NOCASE "
                            "UNION ALL SELECT 'temp',type,sql FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE");
            sources.addBindValue(relation);
            sources.addBindValue(relation);
            if(!sources.exec()) throw VbaRuntimeError(3146,"Currency source catalog unavailable");
            while(sources.next()) {
                if(sources.value(1).toString()=="view") pending.append(sources.value(2).toString());
                if(sources.value(1).toString()!="table") continue;
                QSqlQuery columns(db);
                if(!columns.exec("PRAGMA "+sources.value(0).toString()+".table_xinfo("+identifier(relation)+")"))
                    throw VbaRuntimeError(3146,"Currency column metadata unavailable");
                while(columns.next()) if(columns.value(2).toString().trimmed().compare("CURRENCY_TICKS",Qt::CaseInsensitive)==0) {
                    if(!dependencies) return true;
                    exact=true;
                }
                if(columns.lastError().isValid()) throw VbaRuntimeError(3146,"Currency column metadata unreadable");
            }
            if(sources.lastError().isValid()) throw VbaRuntimeError(3146,"Currency source catalog unreadable");
        }
    }
    return exact;
}

QString accessActionSql(QSqlDatabase db,const AccessQueryPlan& plan) {
    if(plan.managedIndex||plan.managedTable||plan.managedColumn||plan.managedConstraint)throw VbaRuntimeError(3251,"DAO: Managed Access DDL requires the owned catalog executor");
    if(!plan.makeTable.isEmpty()) {
        const auto functions=nativeVbaSqlFunctionResultTypes(db); const auto tokens=tokenize(plan.source);
        for(qsizetype i=0;i+1<tokens.size();++i)
            if((tokens[i].kind==Token::Word || tokens[i].kind==Token::Identifier) && symbol(tokens[i+1],"(")) {
                const auto type=functions.value(tokens[i].value.toCaseFolded());
                if(type=="currency" || type=="date") throw VbaRuntimeError(3251,"Typed VBA function make-table metadata is not implemented");
            }
    }

    if (plan.updateTarget.isEmpty()) {
        bool acceptedInsert=false;const auto insert=checkedInsertSql(db,plan,&acceptedInsert);
        if(insert!=plan.sql || acceptedInsert) return insert;
        bool acceptedUpdate=false;const auto update=checkedUpdateSql(db,plan,&acceptedUpdate);
        if(update!=plan.sql || acceptedUpdate) return update;
        bool acceptedDelete=false;const auto erased=checkedDeleteSql(db,plan,acceptedDelete);
        if(acceptedDelete) return erased;
        if(plan.deferredDecimalAction) throw VbaRuntimeError(3251,"Decimal action has no proven physical conversion path");
        if((plan.daoQueryType==32 || plan.daoQueryType==48 || plan.daoQueryType==64 || plan.daoQueryType<0)
            && sqlUsesExactCurrencyStorage(db,plan.sql)) throw VbaRuntimeError(3251,"Exact Currency action requires a checked physical conversion path");
        return erased;
    }
    if(!db.tables(QSql::Tables).contains(plan.updateTarget,Qt::CaseInsensitive)) {
        if(missingSourceDependency(db,plan.updateTarget) && !db.tables(QSql::Views).contains(plan.updateTarget,Qt::CaseInsensitive)) {
            try { (void)accessQuerySource(db,plan.updateTarget); }
            catch(const VbaRuntimeError& error) {
                if(error.number!=3265) throw;
                throw VbaRuntimeError(3078,"Joined UPDATE target is missing");
            }
        }
        throw VbaRuntimeError(3251,"Joined UPDATE requires a writable table target");
    }
    if (installAccessQueryViews(db)<0) throw VbaRuntimeError(3251,"Joined UPDATE query dependencies unavailable");
    // The projected identity must resolve to the same physical main table
    // as the UPDATE target. An equally named TEMP table/view could otherwise
    // redirect the action and make a valid row identity belong to a different
    // relation. Saved query views are valid sources, not writable targets.
    QSqlQuery targetProof(db);
    if(!targetProof.prepare("SELECT 1 FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE "
                            "AND NOT EXISTS(SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE AND type IN ('table','view'))"))
        throw VbaRuntimeError(3146,"Joined UPDATE target metadata unavailable");
    targetProof.addBindValue(plan.updateTarget);targetProof.addBindValue(plan.updateTarget);
    if(!targetProof.exec()) throw VbaRuntimeError(3146,"Joined UPDATE target metadata unavailable");
    if(!targetProof.next()) throw VbaRuntimeError(3251,"Joined UPDATE requires an unshadowed physical main table");
    targetProof.finish();
    QVector<qsizetype> exactCurrencyAssignments;
    if(sqlUsesExactCurrencyStorage(db,plan.updateSource)) {
        const auto tokens=tokenize(plan.source);qsizetype actionStart=0;
        if(!tokens.isEmpty() && tokens[0].kind==Token::Word && tokens[0].value.compare("PARAMETERS",Qt::CaseInsensitive)==0) {
            while(actionStart<tokens.size() && !symbol(tokens[actionStart],";")) ++actionStart;
            if(actionStart>=tokens.size()) throw VbaRuntimeError(3251,"Invalid joined UPDATE parameter declaration");++actionStart;
        }
        const auto verified=compileJoinedUpdate(tokens,actionStart,&db,&exactCurrencyAssignments,&plan.parameters);
        if(verified.sql!=plan.sql || verified.updateSource!=plan.updateSource || verified.updateTarget!=plan.updateTarget
            || verified.updateIdentity!=plan.updateIdentity || verified.updateSourceOffset!=plan.updateSourceOffset || verified.parameters.size()!=plan.parameters.size())
            throw VbaRuntimeError(3251,"Invalid joined UPDATE plan");
        for(qsizetype i=0;i<verified.parameters.size();++i) {
            const auto& expected=verified.parameters[i];const auto& supplied=plan.parameters[i];
            if(expected.name!=supplied.name || expected.type!=supplied.type || expected.binding!=supplied.binding || expected.direct!=supplied.direct || expected.likePattern!=supplied.likePattern || expected.currencyTicks!=supplied.currencyTicks)
                throw VbaRuntimeError(3251,"Invalid joined UPDATE parameter plan");
        }
    }
    const auto record=db.record(plan.updateTarget); QString identity;
    for (const auto* candidate:{"rowid","_rowid_","oid"}) {
        bool shadowed=false; for (int i=0;i<record.count();++i) shadowed|=record.fieldName(i).compare(candidate,Qt::CaseInsensitive)==0;
        if (shadowed) continue;
        QSqlQuery probe(db); if (probe.prepare("SELECT "+identifier(plan.updateTarget)+'.'+identifier(candidate)+" FROM "+identifier(plan.updateTarget)+" LIMIT 0")) { identity=candidate; break; }
    }
    if (identity.isEmpty()) throw VbaRuntimeError(3251,"Joined UPDATE row identity unavailable");
    if (plan.updateSourceOffset<0 || plan.sql.mid(plan.updateSourceOffset,plan.updateSource.size())!=plan.updateSource) throw VbaRuntimeError(3251,"Invalid joined UPDATE plan");
    auto sql=plan.sql;
    sql.replace(plan.updateSourceOffset,plan.updateSource.size(),resolveQueryOrigins(db,plan.updateSource));
    for(const auto index:exactCurrencyAssignments) {
        const auto aggregate="linaccess_jet_update_value("+identifier("__la_value_"+QString::number(index))+")";
        // Wrapping the aggregate validates each chosen value before SQLite
        // can coerce it into the target column. NULL is preserved; integer
        // addition with zero retains even amounts beyond double precision.
        if(sql.count(aggregate)!=1) throw VbaRuntimeError(3251,"Invalid exact Currency joined UPDATE plan");
        sql.replace(aggregate,"linaccess_jet_currency_ticks_add("+aggregate+",0)");
    }
    sql.replace(identifier(plan.updateIdentity),identifier(identity));
    return sql;
}
AccessQueryPlan bindSavedProjection(QSqlDatabase db,const AccessSavedProjection& projection,const AccessQueryPlan& inner) {
    // The source is recompiled from the already token-checked direct binding.
    // Keep the actual physical projection types and refuse ambiguous labels.
    const auto resolved=resolveCurrencyQuery(db,inner);
    if(resolved.daoQueryType!=0||resolved.topLimit||resolved.hiddenRank||!resolved.makeTable.isEmpty()||
       resolved.parameters.size()!=1||resolved.parameters.front().type!="text")
        throw VbaRuntimeError(3251,"DAO: Inherited form parameter source shape unsupported");
    QVector<QString> types;const auto columns=accessQueryColumns(db,resolved,&types);
    if(columns.size()!=types.size())throw VbaRuntimeError(3251,"DAO: Inherited projection metadata unavailable");
    QStringList fields,groupFields;QSet<QString> seen;AccessQueryPlan wrapper;
    for(const auto& requested:projection.columns) {
        int position=-1;
        for(int i=0;i<columns.size();++i) if(columns[i].compare(requested,Qt::CaseInsensitive)==0) {
            if(position>=0)throw VbaRuntimeError(3251,"DAO: Inherited projection field ambiguous");
            position=i;
        }
        if(position<0||seen.contains(requested.toCaseFolded()))throw VbaRuntimeError(3251,"DAO: Inherited projection field unavailable");
        seen.insert(requested.toCaseFolded());
        const auto field=identifier(projection.relation)+"."+identifier(columns[position]);
        fields.append(field+" AS "+identifier(requested));groupFields.append(field);
        wrapper.resultTypes.append(types[position]);
    }
    auto sql=resolveQueryOrigins(db,useLeftJoin(db,resolved)?resolved.rightJoinSql:resolved.sql).trimmed();
    while(sql.endsWith(';'))sql.chop(1);
    wrapper.sql="SELECT "+fields.join(',')+" FROM ("+sql+") AS "+identifier(projection.relation);
    if(projection.groupAll)wrapper.sql+=" GROUP BY "+groupFields.join(',');
    wrapper.parameters=resolved.parameters;wrapper.daoQueryType=0;
    // Internal checked wrapper: no source recompile should discard the bind.
    return wrapper;
}
AccessQueryPlan bindMissingSavedProjection(QSqlDatabase db,const AccessSavedProjection& projection,const AccessQueryPlan& inner,const QString& missingField) {
    // All source/DAO identity checks are the caller's responsibility. The
    // generated wrapper uses the actual checked inner SELECT, not a mutable
    // same-name TEMP view, and retains its real filter and projection types.
    const auto resolved=resolveCurrencyQuery(db,inner);
    if(projection.groupAll||missingField.isEmpty()||resolved.daoQueryType!=0||resolved.topLimit||
       resolved.hiddenRank||!resolved.makeTable.isEmpty()||!resolved.parameters.isEmpty()||
       !resolved.rightJoinSql.isEmpty())
        throw VbaRuntimeError(3251,"DAO: Missing saved projection shape unsupported");
    QVector<QString> types;const auto columns=accessQueryColumns(db,resolved,&types);
    if(columns.size()!=types.size()||projection.columns.size()!=columns.size()+1)
        throw VbaRuntimeError(3251,"DAO: Missing saved projection metadata unavailable");
    const auto binding=compileAccessQuery("PARAMETERS [__la_missing_projection_0] Text; SELECT [__la_missing_projection_0] AS [__la_missing_value];");
    if(binding.parameters.size()!=1||binding.parameters.front().type!="text"||!binding.parameters.front().direct)
        throw VbaRuntimeError(3251,"DAO: Text projection binding unavailable");
    QStringList fields;QSet<QString> seen;bool found=false;AccessQueryPlan wrapper;
    for(const auto& requested:projection.columns) {
        const auto key=requested.toCaseFolded();
        if(seen.contains(key))throw VbaRuntimeError(3251,"DAO: Duplicate saved projection field");
        seen.insert(key);int position=-1;
        for(int i=0;i<columns.size();++i) if(columns[i].compare(requested,Qt::CaseInsensitive)==0) {
            if(position>=0)throw VbaRuntimeError(3251,"DAO: Ambiguous saved projection field");
            position=i;
        }
        if(requested==missingField&&position<0&&!found) {
            found=true;fields.append(binding.parameters.front().binding+" AS "+identifier(requested));wrapper.resultTypes.append("TEXT");continue;
        }
        if(position<0||requested==missingField)throw VbaRuntimeError(3251,"DAO: Unproven missing saved projection field");
        fields.append(identifier(projection.relation)+"."+identifier(columns[position])+" AS "+identifier(requested));
        wrapper.resultTypes.append(types[position]);
    }
    if(!found)throw VbaRuntimeError(3251,"DAO: Missing saved projection field unavailable");
    auto sql=resolveQueryOrigins(db,resolved.sql).trimmed();while(sql.endsWith(';'))sql.chop(1);
    wrapper.sql="SELECT "+fields.join(',')+" FROM ("+sql+") AS "+identifier(projection.relation);
    wrapper.parameters=binding.parameters;wrapper.daoQueryType=0;
    return wrapper;
}
std::optional<AccessMissingProjectionFilter> directMissingProjectionFilter(const QString& source) {
    try {
        // Expand only the existing Jet bracketed SELECT syntax into tokens,
        // not an arbitrary SQL expression grammar or a substring replacement.
        auto tokens=tokenize(source,false,true);
        if(!tokens.isEmpty()&&symbol(tokens.last(),";"))tokens.removeLast();
        qsizetype at=0;
        const auto word=[&](const QString& wanted){
            if(at>=tokens.size()||tokens[at].kind!=Token::Word||tokens[at].value.compare(wanted,Qt::CaseInsensitive)!=0)return false;
            ++at;return true;
        };
        const auto punctuation=[&](const char* wanted){
            if(at>=tokens.size()||!symbol(tokens[at],wanted))return false;
            ++at;return true;
        };
        const auto name=[&]()->QString{
            if(at>=tokens.size()||(tokens[at].kind!=Token::Word&&tokens[at].kind!=Token::Identifier))return {};
            return tokens[at++].value;
        };
        AccessMissingProjectionFilter result;
        if(!word("PARAMETERS"))return {};
        result.parameter=name();
        if(result.parameter.isEmpty()||!word("VALUE")||!punctuation(";")||!word("SELECT")||
           !word("DISTINCTROW")||!punctuation("*")||!word("FROM")||!punctuation("(")||!word("SELECT"))return {};
        QSet<QString> seen;
        for(;;) {
            const auto relation=name();if(relation.isEmpty()||!punctuation("."))return {};
            if(result.projection.relation.isEmpty())result.projection.relation=relation;
            if(relation!=result.projection.relation)return {};
            const auto column=name();if(column.isEmpty()||seen.contains(column.toCaseFolded()))return {};
            seen.insert(column.toCaseFolded());result.projection.columns.append(column);
            if(!punctuation(","))break;
        }
        if(!word("FROM")||name()!=result.projection.relation||!punctuation(")")||!word("AS"))return {};
        result.alias=name();
        if(result.alias.isEmpty()||!word("WHERE")||!punctuation("(")||name()!=result.parameter||!punctuation("="))return {};
        result.missing=name();
        if(result.missing.isEmpty()||!result.projection.columns.contains(result.missing)||
           !punctuation(")")||at!=tokens.size())return {};
        return result;
    }catch(const std::exception&){return {};}
}
AccessQueryPlan bindMissingProjectionFilter(const AccessMissingProjectionFilter& filter,const AccessQueryPlan& boundProjection,const AccessQueryPlan& original) {
    // The already witnessed inner plan carries exactly one new Text bind.
    // Retain the original explicit VALUE conversion and the compiled
    // single-source equality predicate, with independent parameter names.
    if(original.daoQueryType!=0||original.parameters.size()!=1||original.parameters.front().name!=filter.parameter||
       original.parameters.front().type!="value"||!original.parameters.front().direct||original.parameters.front().likePattern||
       boundProjection.daoQueryType!=0||boundProjection.parameters.size()!=1||
       boundProjection.parameters.front().type!="text"||boundProjection.parameters.front().name.compare(filter.parameter,Qt::CaseInsensitive)==0||
       boundProjection.resultTypes.size()!=filter.projection.columns.size())
        throw VbaRuntimeError(3251,"DAO: Compound original projection binding unsupported");
    auto result=boundProjection;
    auto explicitParameter=original.parameters.front();explicitParameter.binding=":la_projection_filter_1";
    if(explicitParameter.binding==result.parameters.front().binding)
        throw VbaRuntimeError(3251,"DAO: Compound projection binding collision");
    result.sql="SELECT * FROM ("+boundProjection.sql+") AS "+identifier(filter.alias)+
        " WHERE ("+explicitParameter.binding+" = "+identifier(filter.missing)+")";
    result.parameters.append(explicitParameter);
    return result;
}
AccessQueryPlan filterAccessQueryPlan(QSqlDatabase db,const AccessQueryPlan& untyped,const QString& criteria) {
    const auto source=resolveCurrencyQuery(db,untyped);
    if (criteria.trimmed().isEmpty()) return source;
    if (!source.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive)) throw VbaRuntimeError(3065,"Filter source requires SELECT");
    installJetSqlFunctions(db);
    const bool topOne=useTopOneBoundary(db,source);
    const bool ranked=source.hiddenRank && !topOne;
    auto sql=resolveQueryOrigins(db,topOne ? source.topOneSql : useLeftJoin(db,source) ? source.rightJoinSql : source.sql).trimmed();
    while (sql.endsWith(';')) sql.chop(1);
    QMap<QString,QString> outputTypes;QStringList projections;bool unique=true;
    const auto columns=accessQueryColumns(db,source);QSet<QString> outputNames;
    for(qsizetype column=0;column<columns.size();++column) {
        const auto key=columns[column].toCaseFolded();if(outputNames.contains(key)) unique=false;outputNames.insert(key);
        projections.append('['+QString(columns[column]).replace(']',"]]")+']');
        if(source.resultTypes.size()==columns.size() && !source.resultTypes[column].isEmpty()) outputTypes.insert(key,source.resultTypes[column]);
    }
    if(!unique && source.resultTypes.contains("DECIMAL_EXACT")) throw VbaRuntimeError(3251,"Exact Decimal derived snapshots require unique output names");
    if(ranked) {
        if(!unique || columns.isEmpty() || source.topLimit<1 || source.currencyParameterDerived || std::any_of(source.parameters.cbegin(),source.parameters.cend(),[](const auto& p){return p.currencyTicks;}))
            throw VbaRuntimeError(3251,"Derived ranked TOP requires unique outputs and supported bindings");
        // A wrapper can rename duplicate SQLite field names. Ask the actual
        // prepared statement for its complete shape, including our one hidden
        // rank/eligibility column; never guess its name when it collides.
        const auto rankedRelation="("+sql+") AS "+identifier("__la_ranked_source");
        AccessQueryPlan shape;shape.sql="SELECT * FROM "+rankedRelation;shape.parameters=source.parameters;
        const auto names=accessQueryColumns(db,shape);
        if(names.size()!=columns.size()+1 || names.mid(0,columns.size())!=columns || outputNames.contains(names.last().toCaseFolded()))
            throw VbaRuntimeError(3251,"Derived ranked TOP output identity is ambiguous");
        QStringList visible;for(const auto& name:columns)visible.append(identifier(name));
        sql="SELECT "+visible.join(',')+" FROM "+rankedRelation+" WHERE "+identifier(names.last())+" <= "+QString::number(source.topLimit);
    }
    auto filtered=unique && !outputTypes.isEmpty()
        ? compileCurrencyQuery("SELECT "+projections.join(',')+" FROM [__la_filter_source] WHERE "+criteria,outputTypes)
        : compileAccessQuery("SELECT * FROM [__la_filter_source] WHERE "+criteria);
    const auto marker="FROM "+identifier("__la_filter_source");
    filtered.sql.replace(filtered.sql.indexOf(marker),marker.size(),"FROM ("+sql+") AS "+identifier("__la_filter_source"));
    filtered.parameters=source.parameters;
    filtered.resultTypes=source.resultTypes;
    if(std::any_of(source.parameters.cbegin(),source.parameters.cend(),[](const auto& p) {return p.currencyTicks;})) {
        filtered.currencyParameterDerived=true;filtered.source=source.source;filtered.compiledSql=filtered.sql;
        filtered.currencyParameterRootHash=source.currencyParameterDerived ? source.currencyParameterRootHash : QCryptographicHash::hash(source.sql.toUtf8(),QCryptographicHash::Sha256);
    } else {filtered.source.clear();filtered.compiledSql.clear();}
    return filtered;
}
QString accessOrderByClause(const QString& orderBy,const QStringList& columns,const QString& tableQualifier,QStringList* selectedFields) {
    const auto tokens=tokenize(orderBy); if(tokens.isEmpty()) {if(selectedFields)selectedFields->clear();return {};}
    QStringList parts,fields; qsizetype pos=0;
    while(pos<tokens.size()) {
        const auto& token=tokens[pos++];
        if(token.kind!=Token::Word && token.kind!=Token::Identifier) throw VbaRuntimeError(3251,"OrderBy requires output field names");
        auto requested=token.value;
        if(pos<tokens.size() && symbol(tokens[pos],".")) {
            if(tableQualifier.isEmpty() || requested.compare(tableQualifier,Qt::CaseInsensitive)!=0 || pos+1>=tokens.size()
                || (tokens[pos+1].kind!=Token::Word && tokens[pos+1].kind!=Token::Identifier)) throw VbaRuntimeError(3251,"OrderBy qualifier unavailable");
            requested=tokens[pos+1].value; pos+=2;
        }
        QString column; int matches=0;
        for(const auto& candidate:columns) if(candidate.compare(requested,Qt::CaseInsensitive)==0) { column=candidate; ++matches; }
        if(matches!=1) throw VbaRuntimeError(3251,"OrderBy field unavailable or ambiguous");
        fields.append(column);auto part=identifier(column);
        if(pos<tokens.size() && tokens[pos].kind==Token::Word && (tokens[pos].value.compare("ASC",Qt::CaseInsensitive)==0 || tokens[pos].value.compare("DESC",Qt::CaseInsensitive)==0)) part+=' '+tokens[pos++].value.toUpper();
        parts.append(part);
        if(pos==tokens.size()) break;
        if(!symbol(tokens[pos++],",") || pos==tokens.size()) throw VbaRuntimeError(3251,"OrderBy field list unsupported");
    }
    if(selectedFields)*selectedFields=fields;
    return " ORDER BY "+parts.join(',');
}
QString accessDirectOrderQualifier(QSqlDatabase db,const QString& source,const QStringList& columns) {
    if(source.isEmpty()||columns.isEmpty()||source.startsWith("_la_",Qt::CaseInsensitive)||source.startsWith("sqlite_",Qt::CaseInsensitive))return {};
    QSqlQuery proof(db);
    if(!proof.prepare("SELECT name FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE AND NOT EXISTS(SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE AND type IN ('table','view'))"))return {};
    proof.addBindValue(source);proof.addBindValue(source);
    if(!proof.exec()||!proof.next())return {};
    const auto table=proof.value(0).toString();if(proof.next()||proof.lastError().isValid())return {};proof.finish();
    if(!proof.exec("PRAGMA main.table_info("+identifier(table)+")"))return {};
    QStringList fields;while(proof.next())fields.append(proof.value(1).toString());
    if(proof.lastError().isValid()||fields!=columns)return {};
    return table;
}
AccessQueryPlan sortAccessQueryPlan(QSqlDatabase db,const AccessQueryPlan& source,const QString& orderBy,const QString& directSource) {
    if(orderBy.trimmed().isEmpty()) return source;
    const auto columns=accessQueryColumns(db,source);
    const auto clause=accessOrderByClause(orderBy,columns,accessDirectOrderQualifier(db,directSource,columns));
    auto sorted=filterAccessQueryPlan(db,source,"True"); sorted.sql+=clause;if(sorted.currencyParameterDerived) sorted.compiledSql=sorted.sql;
    return sorted;
}
namespace {
std::optional<AccessQueryPlan> exactUnionPlan(QSqlDatabase db,const AccessQueryPlan& input);

// schema_version alone can be reused after a rollback. Include the DDL of
// actual inputs and temporary views, plus field metadata changed without DDL.
QVariantMap queryViewSchema(QSqlDatabase db) {
    // Separate stamps let an already compiled query survive unrelated DDL
    // such as dropping a SELECT INTO destination or rolling it back.
    QVariantMap stamps;
    const auto add=[&](const QString& name,std::initializer_list<QByteArray> values) {
        const auto key=name.toCaseFolded();
        QCryptographicHash hash(QCryptographicHash::Sha256);
        hash.addData(stamps.value(key).toByteArray());
        for(const auto& bytes:values) {
            hash.addData(QByteArray::number(bytes.size())+':');
            hash.addData(bytes);
        }
        stamps.insert(key,hash.result());
    };
    QSqlQuery query(db);
    bool catalog=false;
    for (const auto& schema:QStringList{"main","temp"}) {
        if (!query.exec("SELECT type,name,sql FROM "+schema+".sqlite_schema WHERE type IN ('table','view') ORDER BY type,name"))
            throw VbaRuntimeError(3146,"Query source schema unavailable");
        while (query.next()) {
            if (schema=="main" && query.value(0).toString()=="table"
                && query.value(1).toString().compare("_la_table_schema",Qt::CaseInsensitive)==0) catalog=true;
            add(query.value(1).toString(),{schema.toUtf8(),query.value(0).toByteArray(),
                query.value(1).toByteArray(),query.value(2).toByteArray()});
        }
        if(query.lastError().isValid()) throw VbaRuntimeError(3146,"Query source schema read failed");
        query.finish();
    }
    if(catalog) {
        if(!query.exec("SELECT table_name,definition FROM main._la_table_schema ORDER BY table_name"))
            throw VbaRuntimeError(3146,"Query source declarations unavailable");
        while(query.next()) add(query.value(0).toString(),{"declaration",query.value(0).toByteArray(),query.value(1).toByteArray()});
        if(query.lastError().isValid()) throw VbaRuntimeError(3146,"Query source declarations read failed");
        query.finish();
    }
    const auto functions=nativeVbaSqlFunctionResultTypes(db);
    for(auto it=functions.cbegin();it!=functions.cend();++it) add({},{"function",it.key().toUtf8(),it.value().toUtf8()});
    return stamps;
}
}

// A foreign computed view remains foreign while another query is being
// installed. Only trust names already compiled in this pass, or those
// belonging to an unchanged installation on this connection.
static bool verifiedQueryView(QSqlDatabase db,const QString& name) {
    const auto* driver=db.driver();
    const auto installing=driver->property("la_query_installing_types");
    if(installing.isValid()) return installing.toMap().contains(name.toCaseFolded());
    const auto revision=driver->property("la_query_revision").toMap();
    if(!revision.value("types").toMap().contains(name.toCaseFolded())
       || driver->property("la_query_database").toString()!=db.databaseName()) return false;
    const auto baseline=revision.value("schema").toMap();
    const auto current=queryViewSchema(db);
    if(baseline==current) return true;
    // Verify the exact view SQL, all of its transitive inputs including
    // temporary shadows, the declaration catalog and VBA return kinds.
    QSet<QString> dependencies{QString{},QStringLiteral("_la_table_schema")};
    (void)sqlUsesExactCurrencyStorage(db,"SELECT * FROM "+identifier(name),&dependencies);
    for(const auto& dependency:dependencies)
        if(baseline.value(dependency)!=current.value(dependency)) return false;
    return true;
}

static QMap<QString,QString> installedViewTypes(QSqlDatabase db,const QString& name) {
    const auto* driver=db.driver();
    const auto installing=driver->property("la_query_installing_types");
    const auto revision=driver->property("la_query_revision").toMap();
    const auto fields=installing.isValid() ? installing.toMap() : revision.value("types").toMap();
    const auto types=fields.value(name.toCaseFolded()).value<QMap<QString,QString>>();
    if(types.isEmpty() || installing.isValid()) return types;
    if(!verifiedQueryView(db,name))
        throw VbaRuntimeError(3251,"Saved query type proof changed; refresh the query views");
    return types;
}

std::optional<ImportedQuerySourceRevision> importedQuerySourceRevision(QSqlDatabase db,const QString& name) {
    QSqlQuery query(db);
    if(!query.exec("SELECT id,name,status,format,source_sha256,source_bytes FROM main._la_access_artifacts WHERE kind='query'"))
        throw VbaRuntimeError(3146,"Imported query catalog unavailable");
    std::optional<ImportedQuerySourceRevision> result;int rows=0;
    while(query.next()) {
        if(++rows>1000000) throw VbaRuntimeError(3251,"Imported query catalog limit exceeded");
        const auto actual=query.value(1).toString();
        if(actual.compare(name,Qt::CaseInsensitive)!=0)continue;
        if(result)throw VbaRuntimeError(5,"Imported query name is ambiguous");
        const auto hash=query.value(4).toString().toLower();
        const auto bytes=query.value(5).toByteArray();
        const auto decoded=QString::fromUtf8(bytes);
        if(query.value(2).toString()!="source_only"||query.value(3).toString()!="access-query-sql"
                || !QRegularExpression("^[0-9a-f]{64}$").match(hash).hasMatch()
                || bytes.size()>16*1024*1024||decoded.trimmed().isEmpty()||decoded.contains(QChar::Null)
                || decoded.toUtf8()!=bytes||decodeVbaSource(bytes)!=decoded)
            throw VbaRuntimeError(3251,"Imported query has no proven UTF-8 SQL source");
        result=ImportedQuerySourceRevision{query.value(0).toLongLong(),actual,hash,decoded,
            QCryptographicHash::hash(bytes,QCryptographicHash::Sha256).toHex()};
    }
    if(query.lastError().isValid())throw VbaRuntimeError(3146,"Imported query catalog read failed");
    return result;
}
bool matchesImportedQueryOverlay(QSqlDatabase db,const QString& name,const QJsonObject& definition) {
    const auto marker=definition.value("imported_query_overlay"),sql=definition.value("sql");
    if(!marker.isObject()||!sql.isString()||sql.toString().trimmed().isEmpty()||sql.toString().contains(QChar::Null))return false;
    const auto witness=marker.toObject();
    try {
        const auto plan=compileAccessQuery(sql.toString());
        if(plan.daoQueryType!=0||!plan.makeTable.isEmpty()||!plan.parameters.isEmpty()||!plan.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive))return false;
        const auto original=importedQuerySourceRevision(db,name);
        return original&&original->name==name&&witness.value("name").toString()==name
            && witness.value("source_sha256").toString()==original->sourceSha
            && witness.value("sql_sha256").toString().toLatin1()==original->bytesHash;
    } catch(const VbaRuntimeError& error) {
        if(error.number==3146)throw;
        return false;
    }
}
int installAccessQueryViews(QSqlDatabase db, bool freshConnection) {
    auto* driver = db.driver();
    if(driver->property("la_query_installing_types").isValid())
        throw VbaRuntimeError(3251,"Recursive query view installation");
    if (freshConnection) {
        driver->setProperty("la_query_views",QStringList{});
        driver->setProperty("la_query_internal_views",QStringList{});
        driver->setProperty("la_query_rank_pending",false);
        driver->setProperty("la_query_revision",QString{});
    }
    QSqlQuery query(db);
    QMap<QString,QPair<QString,QString>> definitions;
    QCryptographicHash revision(QCryptographicHash::Sha256);
    const bool imported=query.exec("SELECT name,source_bytes FROM main._la_access_artifacts WHERE kind='query' ORDER BY id");
    while (imported && query.next()) {
        const auto name = query.value(0).toString();
        const auto bytes = query.value(1).toByteArray();
        definitions.insert(name.toCaseFolded(),{name,decodeVbaSource(bytes)});
        const auto encodedName = name.toUtf8();
        revision.addData(QByteArray::number(encodedName.size()) + ':' + encodedName);
        revision.addData(QByteArray::number(bytes.size()) + ':' + bytes);
    }
    query.finish();
    QSet<QString> ownedNames,conflicts;
    if(query.exec("SELECT name,definition FROM main._la_objects WHERE kind='query' ORDER BY name")) {
        int rows=0;
        while(query.next()) {
            if(++rows>1000000) throw VbaRuntimeError(3251,"Owned query view catalog limit exceeded");
            const auto name=query.value(0).toString(),folded=name.toCaseFolded();
            const auto bytes=query.value(1).toByteArray(),encodedName=name.toUtf8();
            revision.addData("owned:"+QByteArray::number(encodedName.size())+':'+encodedName);
            revision.addData(QByteArray::number(bytes.size())+':'+bytes);
            const auto definition=QJsonDocument::fromJson(bytes);
            const auto object=definition.object();
            // The archive remains in the catalogue. Only an explicit native
            // overlay with a current exact source witness can replace its
            // logical executable view. A stale marker is not a native query.
            const bool marked=object.contains("imported_query_overlay");
            const bool overlay=marked&&matchesImportedQueryOverlay(db,name,object);
            if(marked)revision.addData(overlay ? "overlay:valid" : "overlay:invalid");
            if(ownedNames.contains(folded)||(definitions.contains(folded)&&!overlay)||(marked&&!overlay)) conflicts.insert(folded);
            ownedNames.insert(folded);
            definitions.insert(folded,{name,object.value("sql").toString()});
        }
        if(query.lastError().isValid()) throw VbaRuntimeError(3146,"Owned query view catalog read failed");
    }
    query.finish();
    // Ambiguous names receive no executable view; named lookup reports the conflict.
    for(const auto& conflict:conflicts) definitions.remove(conflict);
    const auto key = db.databaseName() + ':' + QString::fromLatin1(revision.result().toHex());
    auto owned = driver->property("la_query_views").toStringList();
    auto internal = driver->property("la_query_internal_views").toStringList();
    const auto previous=driver->property("la_query_revision").toMap();
    if (!driver->property("la_query_rank_pending").toBool() && previous.value("key").toString()==key
        && previous.value("schema").toMap()==queryViewSchema(db)) return owned.size();
    installJetSqlFunctions(db);
    if (!query.exec("SAVEPOINT la_query_views")) return -1;
    bool committed=false;
    const auto cleanup=qScopeGuard([&] {
        driver->setProperty("la_query_installing_types",QVariant{});
        if(!committed) {
            query.finish();
            query.exec("ROLLBACK TO la_query_views");
            query.exec("RELEASE la_query_views");
        }
    });
    QVariantMap installed;
    driver->setProperty("la_query_installing_types",installed);
    if (driver->property("la_query_database").toString() == db.databaseName())
        for (const auto& name : owned+internal)
            if (!query.exec("DROP VIEW IF EXISTS temp." + identifier(name))) return -1;
    owned.clear(); internal.clear();
    struct RankedView { QString name; QString raw; int limit; AccessQueryPlan plan; };
    QVector<RankedView> pending;
    QMap<QString,QString> ordinarySql;
    const auto tables = db.tables(QSql::Tables);
    const auto views = db.tables(QSql::Views);
    // Collect simple dependencies first. A SELECT over a later-named saved
    // expression must see that expression's installed storage type.
    QMap<QString,AccessQueryPlan> plans;
    QMap<QString,QStringList> consumers;
    QMap<QString,int> incoming;
    for (auto it = definitions.cbegin(); it != definitions.cend(); ++it) {
        const auto& name = it.value().first;
        if (tables.contains(name,Qt::CaseInsensitive) || views.contains(name,Qt::CaseInsensitive)) continue;
        try {
            auto plan = compileAccessQuery(it.value().second);
            if (!plan.parameters.empty() || !plan.sql.startsWith("SELECT ",Qt::CaseInsensitive)) continue;
            const auto code=tokenize(plan.sql,true);
            QSet<QString> dependencies;
            for(qsizetype i=0;i+1<code.size();++i) {
                if(code[i].kind!=Token::Word || (code[i].value.compare("FROM",Qt::CaseInsensitive)!=0
                    && code[i].value.compare("JOIN",Qt::CaseInsensitive)!=0)) continue;
                auto next=i+1;
                while(next<code.size() && symbol(code[next],"(")) ++next;
                if(next>=code.size() || !relationNameToken(code[next])) continue;
                const auto source=code[next].value.toCaseFolded();
                if(definitions.contains(source)) dependencies.insert(source);
            }
            plans.insert(it.key(),std::move(plan));
            incoming.insert(it.key(),dependencies.size());
            for(const auto& source:dependencies) consumers[source].append(it.key());
        } catch (const VbaRuntimeError&) { /* Source remains stored and explicitly unsupported. */ }
    }
    QStringList order;
    for(auto it=incoming.cbegin();it!=incoming.cend();++it) if(it.value()==0) order.append(it.key());
    for(qsizetype index=0;index<order.size();++index)
        for(const auto& consumer:consumers.value(order[index])) if(--incoming[consumer]==0) order.append(consumer);
    // Keep unavailable and cyclic references explicit, without recursively
    // expanding them or claiming any verified output types.
    for(auto it=incoming.cbegin();it!=incoming.cend();++it) if(it.value()>0) order.append(it.key());

    const auto publishTypes=[&](const QString& name,const AccessQueryPlan& plan) {
        if(!plan.resultTypes.contains("CURRENCY_TICKS") && !plan.resultTypes.contains("CURRENCY_REAL")
           && !plan.resultTypes.contains("DECIMAL_EXACT")) {
            installed.insert(name.toCaseFolded(),QVariant{});
            driver->setProperty("la_query_installing_types",installed);
            return;
        }
        // Inspect the exact wrapper we installed, including ranked views.
        // Recompiling the original Jet text here can bind different origins.
        QSqlQuery metadata(db);
        if(missingSourceDependency(db,name) || !metadata.exec("SELECT * FROM temp."+identifier(name)+" LIMIT 0")) return;
        const auto record=metadata.record();
        if(record.count()!=plan.resultTypes.size()) return;
        QMap<QString,QString> types;
        for(int i=0;i<record.count();++i) {
            const auto field=record.fieldName(i).toCaseFolded();
            if(field.isEmpty() || types.contains(field)) return;
            types.insert(field,plan.resultTypes[i]);
        }
        installed.insert(name.toCaseFolded(),QVariant::fromValue(types));
        driver->setProperty("la_query_installing_types",installed);
    };
    const auto installRanked=[&](const RankedView& item) {
        if(useTopOneBoundary(db,item.plan)) {
            if(!query.exec("CREATE TEMP VIEW "+identifier(item.name)+" AS "+resolveQueryOrigins(db,item.plan.topOneSql))
                || !query.exec("DROP VIEW temp."+identifier(item.raw))) return -1;
            internal.removeAll(item.raw);
        } else {
            QSqlQuery metadata(db);
            if(missingSourceDependency(db,item.raw) || !metadata.exec("SELECT * FROM "+identifier(item.raw)+" LIMIT 0")) return 0;
            const auto record=metadata.record(); metadata.finish();
            if(record.count()<2) return 0;
            QStringList columns;
            for(int column=0;column<record.count()-1;++column) columns.append(identifier(record.fieldName(column)));
            const auto sql="CREATE TEMP VIEW "+identifier(item.name)+" AS SELECT "+columns.join(',')+
                " FROM "+identifier(item.raw)+" WHERE "+identifier(record.fieldName(record.count()-1))+"<="+QString::number(item.limit);
            if(!query.exec(sql)) return -1;
        }
        owned.append(item.name);
        publishTypes(item.name,item.plan);
        return 1;
    };
    for(const auto& node:order) {
        const auto name=definitions.value(node).first;
        auto plan=plans.take(node);
        try {
            plan=resolveCurrencyQuery(db,plan);
            if(plan.daoQueryType==128) {
                if(const auto compound=exactUnionPlan(db,plan)) plan=*compound;
            }
            if(useLeftJoin(db,plan)) plan.sql=plan.rightJoinSql;
        } catch(const VbaRuntimeError& error) {
            if(error.number==3146 || error.number==3035) throw;
            continue; // An unsupported source never falls back to untyped SQL.
        }
        if(plan.hiddenRank) {
            const auto raw="__la_top_"+QString::fromLatin1(QCryptographicHash::hash(name.toUtf8(),QCryptographicHash::Sha256).toHex());
            if(tables.contains(raw,Qt::CaseInsensitive) || views.contains(raw,Qt::CaseInsensitive)) return -1;
            if(query.exec("CREATE TEMP VIEW "+identifier(raw)+" AS "+resolveQueryOrigins(db,plan.sql))) {
                internal.append(raw);
                const RankedView item{name,raw,plan.topLimit,plan};
                const auto result=installRanked(item);
                if(result<0) return -1;
                if(!result) pending.append(item);
            }
        } else {
            const auto sql=resolveQueryOrigins(db,plan.sql);
            if(query.exec("CREATE TEMP VIEW "+identifier(name)+" AS "+sql)) {
                owned.append(name);
                ordinarySql.insert(name,sql);
                if(!incoming.value(node)) publishTypes(name,plan);
            }
        }
    }
    // Ordinary views can forward-reference a ranked query. Resolve ranked
    // dependency chains after all raw/ordinary definitions exist. LIMIT 0 reads
    // schema only, without running expressions or leaking a hidden rank column.
    const auto repairOrdinary=[&]() {
        for (int pass=0;pass<ordinarySql.size();++pass) {
            bool changed=false;
            for (auto it=ordinarySql.begin();it!=ordinarySql.end();++it) {
                const auto resolved=resolveQueryOrigins(db,it.value());
                if (resolved==it.value()) continue;
                if (!query.exec("DROP VIEW temp."+identifier(it.key())) || !query.exec("CREATE TEMP VIEW "+identifier(it.key())+" AS "+resolved)) return false;
                it.value()=resolved; changed=true;
            }
            if (!changed) break;
        }
        return true;
    };
    if (!repairOrdinary()) return -1;
    bool progressed=true;
    while (progressed && !pending.empty()) {
        progressed=false;
        if (!repairOrdinary()) return -1;
        for (qsizetype i=0;i<pending.size();) {
            const auto result=installRanked(pending[i]);
            if(result<0) return -1;
            if(!result) {++i;continue;}
            pending.removeAt(i); progressed=true;
        }
    }
    const QVariantMap state{{"key",key},{"schema",queryViewSchema(db)},{"types",installed}};
    if (!query.exec("RELEASE la_query_views")) return -1;
    committed=true;
    driver->setProperty("la_query_database",db.databaseName());
    driver->setProperty("la_query_views",owned);
    driver->setProperty("la_query_internal_views",internal);
    driver->setProperty("la_query_rank_pending",!pending.empty());
    driver->setProperty("la_query_revision",state);
    return owned.size();
}
QString accessQuerySource(QSqlDatabase db, const QString& name,QString* canonical,bool* isOwned,bool allowEmpty) {
    QSqlQuery query(db); QString imported,owned,importedName,ownedName; QJsonObject ownedDefinition; bool hasImported=false,hasOwned=false;
    query.prepare("SELECT name,source_bytes FROM main._la_access_artifacts WHERE kind='query' AND name=? COLLATE NOCASE ORDER BY id DESC LIMIT 1");
    query.addBindValue(name);
    if(query.exec() && query.next()) { importedName=query.value(0).toString(); imported=decodeVbaSource(query.value(1).toByteArray()); hasImported=true; }
    query.finish();
    if(db.tables(QSql::Tables).contains("_la_objects",Qt::CaseInsensitive)) {
        if(!query.exec("SELECT name,definition FROM main._la_objects WHERE kind='query'"))
            throw VbaRuntimeError(3146,"Owned query catalog unavailable");
        int rows=0;
        while(query.next()) {
            if(++rows>1000000) throw VbaRuntimeError(3251,"Owned query catalog limit exceeded");
            if(query.value(0).toString().compare(name,Qt::CaseInsensitive)!=0) continue;
            if(hasOwned) throw VbaRuntimeError(5,"Owned query name ambiguous");
            QJsonParseError error; const auto definition=QJsonDocument::fromJson(query.value(1).toByteArray(),&error);
            if(error.error!=QJsonParseError::NoError || !definition.isObject() || !definition.object().value("sql").isString()
                || (!allowEmpty && definition.object().value("sql").toString().trimmed().isEmpty()))
                throw VbaRuntimeError(3251,"Owned query definition invalid");
            ownedDefinition=definition.object();owned=ownedDefinition.value("sql").toString(); ownedName=query.value(0).toString(); hasOwned=true;
        }
        if(query.lastError().isValid()) throw VbaRuntimeError(3146,"Owned query catalog read failed");
    }
    const bool marked=hasOwned&&ownedDefinition.contains("imported_query_overlay");
    if(marked&&!matchesImportedQueryOverlay(db,ownedName,ownedDefinition))
        throw VbaRuntimeError(3420,"Imported query overlay source is stale or unproven");
    if(hasOwned&&hasImported&&!marked)throw VbaRuntimeError(5,"Owned/imported query name conflict");
    if(hasOwned) { if(canonical) *canonical=ownedName; if(isOwned) *isOwned=true; return owned; }
    if(hasImported) { if(canonical) *canonical=importedName; if(isOwned) *isOwned=false; return imported; }
    throw VbaRuntimeError(3265,"DAO: QueryDef not found");
}
// A totals query over one real table cannot be edited in Access, even
// when the form's Allow* flags are all True. Do not infer this property
// from native missing write support, TOP by itself, or an arbitrary view.
std::optional<AccessReadOnlyTotals> readOnlyTotalsFormSource(QSqlDatabase db,const QString& source) {
    try {
        const auto physicalTable=[&](const QString& relation) {
            if(relation.startsWith("_la_",Qt::CaseInsensitive)||relation.startsWith("sqlite_",Qt::CaseInsensitive))return false;
            QSqlQuery table(db);
            table.prepare("SELECT name FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE "
                          "AND sql NOT LIKE 'CREATE VIRTUAL TABLE%' AND NOT EXISTS(SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE)");
            table.addBindValue(relation);table.addBindValue(relation);
            if(!table.exec()||!table.next()||table.next())return false;
            return true;
        };
        const auto totals=[&](const QString& sql)->std::optional<AccessReadOnlyTotals> {
            const auto refs=nativeSelectSourceReferences(sql);
            if(!refs||refs->size()!=1)return {};
            const auto raw=tokenize(sql);
            const auto word=[&](qsizetype i,const char* value){return i>=0&&i<raw.size()&&raw[i].kind==Token::Word&&raw[i].value.compare(value,Qt::CaseInsensitive)==0;};
            if(!word(0,"SELECT"))return {};
            const auto relation=refs->front();
            if(!physicalTable(relation))return {};
            const auto name=[&](qsizetype i){return i>=0&&i<raw.size()&&(raw[i].kind==Token::Word||raw[i].kind==Token::Identifier);};
            const auto executable=[&] {
                const auto plan=compileAccessQuery(sql);
                return plan.parameters.isEmpty()&&plan.daoQueryType==0&&plan.makeTable.isEmpty();
            };
            // Exactly one qualified MIN/MAX of a signed Access Long field,
            // named by an explicit alias. Other calculated expressions,
            // precision kinds, joins and mixed projections are unsupported.
            const auto end=raw.size()-(!raw.isEmpty()&&symbol(raw.last(),";")?1:0);
            if(end==11&&(word(1,"MAX")||word(1,"MIN"))&&symbol(raw[2],"(")&&name(3)&&symbol(raw[4],".")&&name(5)&&
               symbol(raw[6],")")&&word(7,"AS")&&name(8)&&word(9,"FROM")&&name(10)&&
               raw[3].value.compare(relation,Qt::CaseInsensitive)==0&&raw[10].value.compare(relation,Qt::CaseInsensitive)==0) {
                const auto physical=sqliteColumnTypes(db,relation);
                const auto field=raw[5].value.toCaseFolded();
                // The imported/managed source declaration supplies the Jet
                // numeric kind; a bare SQLite INTEGER is not proof of Long.
                if(numericSourceFields(db,relation,physical).value(field)!="INTEGER4"||!executable())return {};
                return AccessReadOnlyTotals{raw[8].value,"INTEGER4"};
            }
            int depth=0;qsizetype group=-1,tail=raw.size();
            for(qsizetype i=1;i<raw.size();++i) {
                if(word(i,"JOIN")||word(i,"SELECT"))return {};
                if(symbol(raw[i],"("))++depth;
                else if(symbol(raw[i],")"))--depth;
                else if(!depth&&word(i,"GROUP")&&word(i+1,"BY"))group=i;
                else if(!depth&&group>=0&&(word(i,"HAVING")||word(i,"ORDER")||symbol(raw[i],";"))) {tail=i;break;}
            }
            if(group<0||depth)return {};
            // No bare non-grouped fields that SQLite could accept but Jet
            // would reject. Prove a matching qualified SELECT/GROUP list,
            // optionally preceded by the simple numeric TOP modifier.
            auto projection=raw.mid(0,tail);
            if(word(1,"TOP")) {
                bool valid=false;
                if(raw.size()<4||raw[2].kind!=Token::Other||raw[2].value.toInt(&valid)<=0||!valid)return {};
                projection.remove(1,2);
            }
            const auto shape=directSavedProjection(renderJetTokens(projection));
            if(!shape||!shape->groupAll||shape->relation.compare(refs->front(),Qt::CaseInsensitive)!=0)return {};
            if(!executable())return {};
            return AccessReadOnlyTotals{};
        };
        if(const auto proof=totals(source))return proof;
        // Exact qualified projection of one saved totals query, as emitted
        // by Access form design. No nested, arbitrary or shadowed sources.
        const auto outer=directSavedProjection(source);
        if(!outer||outer->groupAll)return {};
        QString canonical;bool owned=false;
        const auto inner=accessQuerySource(db,outer->relation,&canonical,&owned);
        const auto* driver=db.driver();
        if(driver->property("la_query_database").toString()!=db.databaseName()||
           !driver->property("la_query_views").toStringList().contains(canonical)||
           driver->property("la_query_revision").toMap().value("schema").toMap()!=queryViewSchema(db))return {};
        QSqlQuery view(db);
        view.prepare("SELECT name FROM temp.sqlite_schema WHERE type='view' AND name=? COLLATE NOCASE "
                     "AND NOT EXISTS(SELECT 1 FROM main.sqlite_schema WHERE name=? COLLATE NOCASE AND type IN ('table','view'))");
        view.addBindValue(canonical);view.addBindValue(canonical);
        if(!view.exec()||!view.next()||view.next())return {};
        if(!owned) {
            // Refuse ambiguous imported identities even if the installer
            // selected one of the source records by its ordering.
            const auto revision=importedQuerySourceRevision(db,canonical);
            if(!revision||revision->name!=canonical||revision->sql!=inner)return {};
        }
        const auto proof=totals(inner);
        if(!proof||(!proof->column.isEmpty()&&(outer->columns.size()!=1||
            outer->columns.front().compare(proof->column,Qt::CaseInsensitive)!=0)))return {};
        return proof;
    } catch(const std::exception&) {return {};}
}
QMap<QString,QVariant> bindAccessQueryParameters(const AccessQueryPlan& plan, const QMap<QString,QVariant>& values) {
    QMap<QString,QVariant> result;
    const bool ticks=std::any_of(plan.parameters.cbegin(),plan.parameters.cend(),[](const auto& parameter) {return parameter.currencyTicks;});
    QString exactSql;const auto exactCount=ticks ? pureCurrencyParameterProjections(plan.source,plan.parameters,&exactSql) : 0;
    if(ticks && (plan.source.isEmpty() || plan.resultTypes.isEmpty() || plan.sql!=plan.compiledSql || exactCount!=plan.resultTypes.size() || (!plan.currencyParameterDerived && exactSql!=plan.sql) || (plan.currencyParameterDerived && plan.currencyParameterRootHash!=QCryptographicHash::hash(exactSql.toUtf8(),QCryptographicHash::Sha256)) || std::any_of(plan.resultTypes.cbegin(),plan.resultTypes.cend(),[](const auto& type) {return type!="CURRENCY_TICKS";}))) throw VbaRuntimeError(3251,"Exact Currency parameter projection was modified; recompile it");
    for (const auto& parameter : plan.parameters) {
        const auto found = values.constFind(parameter.name.toCaseFolded());
        if (found == values.cend()) throw VbaRuntimeError(3061,"DAO: required query parameter is unset");
        const auto& value = found.value();
        if (value.isNull()) {
            if (parameter.direct) result.insert(parameter.binding,{});
            if (parameter.likePattern) result.insert(parameter.binding + "_like",{});
            continue;
        }
        QVariant converted = value;
        const auto& type = parameter.type;
        if(type=="currency") {
            if(parameter.likePattern) throw VbaRuntimeError(3251,"Currency LIKE parameter conversion is not implemented");
            converted=parameter.currencyTicks ? QVariant::fromValue(static_cast<qlonglong>(convertCurrency(qtFieldValue(value,{})).currencyUnits)) : sqlFieldValue(qtFieldValue(value,{}),"CURRENCY_REAL");
        } else if (type=="value") {
            const auto kind=value.metaType().id();
            if (kind==QMetaType::Bool) converted=value.toBool() ? -1 : 0;
            else if (kind==QMetaType::QDateTime) {
                const auto date=value.toDateTime();
                if (!date.isValid()) throw VbaRuntimeError(13,"DAO: parameter date invalid");
                converted=date.toString("yyyy-MM-dd HH:mm:ss");
            } else if (kind==QMetaType::QDate) {
                const auto date=value.toDate();
                if (!date.isValid()) throw VbaRuntimeError(13,"DAO: parameter date invalid");
                converted=date.toString("yyyy-MM-dd");
            } else if (kind==QMetaType::QString || kind==QMetaType::QByteArray || kind==QMetaType::Int || kind==QMetaType::UInt || kind==QMetaType::LongLong) converted=value;
            else if (kind==QMetaType::ULongLong) {
                if (value.toULongLong()>static_cast<qulonglong>(std::numeric_limits<qlonglong>::max())) throw VbaRuntimeError(6,"DAO: parameter integer overflow");
                converted=static_cast<qlonglong>(value.toULongLong());
            } else if (kind==QMetaType::Float || kind==QMetaType::Double) {
                if (!std::isfinite(value.toDouble())) throw VbaRuntimeError(6,"DAO: parameter number overflow");
                converted=value;
            } else throw VbaRuntimeError(13,"DAO: parameter scalar type required");
        } else if (type == "long" || type == "integer" || type == "short" || type == "byte") {
            bool valid = false; const auto real = value.toDouble(&valid);
            const auto floor = std::floor(real); const auto fraction = real - floor;
            const auto rounded = fraction < 0.5 ? floor : fraction > 0.5 ? floor+1
                : std::fmod(std::abs(floor),2.0) == 0 ? floor : floor+1;
            const qlonglong minimum = type == "byte" ? 0 : (type == "long" || type == "integer") ? -2147483648LL : -32768;
            const qlonglong maximum = type == "byte" ? 255 : (type == "long" || type == "integer") ? 2147483647LL : 32767;
            if (!valid || !std::isfinite(rounded) || rounded < minimum || rounded > maximum) throw VbaRuntimeError(13,"DAO: parameter type mismatch");
            converted = static_cast<qlonglong>(rounded);
        } else if (type == "single" || type == "double") {
            bool valid = false; const auto number = value.toDouble(&valid);
            if (!valid || !std::isfinite(number)) throw VbaRuntimeError(13,"DAO: parameter type mismatch");
            if (type=="single") {
                if (std::abs(number)>std::numeric_limits<float>::max()) throw VbaRuntimeError(13,"DAO: Single parameter overflow");
                if (number!=0 && std::abs(number)<std::numeric_limits<float>::denorm_min()) throw VbaRuntimeError(3251,"Single parameter underflow is not validated");
                converted=static_cast<double>(static_cast<float>(number));
            } else converted=number;
        } else if (type == "datetime" || type == "date") converted = canonicalDate(value.toString());
        else if (type == "boolean" || type == "yesno") {
            const auto spelling = value.toString().trimmed();
            if (spelling.compare("true",Qt::CaseInsensitive)==0) converted=-1;
            else if (spelling.compare("false",Qt::CaseInsensitive)==0) converted=0;
            else {
                bool valid=false;
                const auto number=value.toDouble(&valid);
                if (!valid || !std::isfinite(number)) throw VbaRuntimeError(13,"DAO: parameter type mismatch");
                converted=number!=0 ? -1 : 0;
            }
        }
        else converted = value.toString();
        if (parameter.direct) result.insert(parameter.binding,converted);
        if (parameter.likePattern) result.insert(parameter.binding + "_like",pattern(converted.toString()));
    }
    return result;
}
[[noreturn]] static void failAccessQuery(const QSqlQuery& query) {
        const auto error = query.lastError().text().toCaseFolded();
        if (const auto code=jetSqlFunctionErrorNumber(error.toUtf8().toStdString()))
            throw VbaRuntimeError(*code,jetSqlFunctionErrorExplanation(query.lastError().databaseText().toUtf8().toStdString()));
        if (error.contains("no such function")) throw VbaRuntimeError(3085,"SQL function unsupported");
        if (error.contains("no such table")) throw VbaRuntimeError(3078,"SQL dependency unavailable");
        if (error.contains("interrupted")) throw VbaRuntimeError(3035,"Query execution budget exceeded");
        if ((error.contains("syntax error") || error.contains("incomplete input")) || error.contains("circularly defined"))
            throw VbaRuntimeError(3075,"SQL grammar unsupported");
        throw VbaRuntimeError(3146,"SQL operation failed");
}
namespace {
struct PreparedAccessQuery { QSqlQuery query; bool hiddenRank; QVector<QString> types; QVector<QString> columnTypes; QVector<QPair<QString,QString>> fieldOrigins; };
std::optional<AccessQueryPlan> exactUnionPlan(QSqlDatabase db,const AccessQueryPlan& input);
bool unresolvedQualifiedQueryField(const QString& sql,const QSqlError& error,const QSet<QString>& ambiguousReferences) {
    const QString prefix="no such column: ";
    const auto detail=error.databaseText();
    if (!detail.startsWith(prefix)) return false;
    const auto reference=detail.mid(prefix.size());
    if (ambiguousReferences.contains(reference)) return false;
    const auto tokens=tokenize(sql,true);
    const auto isName=[](const Token& token) { return token.kind==Token::Word || token.kind==Token::Identifier; };
    for (qsizetype i=0;i+2<tokens.size();++i) {
        if (isName(tokens[i]) && symbol(tokens[i+1],".") && isName(tokens[i+2])
            && reference==tokens[i].value+'.'+tokens[i+2].value) return true;
    }
    return false;
}
PreparedAccessQuery prepareAccessQuery(QSqlDatabase db,const AccessQueryPlan& untyped) {
    auto plan=resolveCurrencyQuery(db,untyped);
    if (!plan.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive))
        throw VbaRuntimeError(3065,"Query result requires SELECT");
    if(const auto compound=exactUnionPlan(db,plan)) plan=*compound;
    const bool topOne=useTopOneBoundary(db,plan);
    const auto source=topOne ? plan.topOneSql : useLeftJoin(db,plan) ? plan.rightJoinSql : plan.sql;
    if (missingSqlDependency(db,source)) throw VbaRuntimeError(3078,"SQL dependency unavailable");
    QSqlQuery query(db);
    QSet<QString> ambiguousReferences;
    const auto sql=resolveQueryOrigins(db,source,&ambiguousReferences);
    if (!query.prepare(sql)) {
        if (unresolvedQualifiedQueryField(sql,query.lastError(),ambiguousReferences))
            throw VbaRuntimeError(3061,"DAO: query field reference is unresolved");
        failAccessQuery(query);
    }
    auto types=plan.resultTypes;
    QVector<QString> columnTypes;
    QVector<QPair<QString,QString>> fieldOrigins;
    // Infer supported direct-column types from physical lineage, never cell text.
    const auto handle=query.result()->handle();
    if(handle.isValid() && QByteArray(handle.typeName())=="sqlite3_stmt*") {
        auto* statement=*static_cast<sqlite3_stmt* const*>(handle.constData());
        static QLibrary metadata("sqlite3",0);
        metadata.setLoadHints(QLibrary::PreventUnloadHint);
        const auto tableName=reinterpret_cast<const char* (*)(sqlite3_stmt*,int)>(metadata.resolve("sqlite3_column_table_name"));
        const auto columnName=reinterpret_cast<const char* (*)(sqlite3_stmt*,int)>(metadata.resolve("sqlite3_column_origin_name"));
        const auto databaseName=reinterpret_cast<const char* (*)(sqlite3_stmt*,int)>(metadata.resolve("sqlite3_column_database_name"));
        bool compound=false;
        for(const auto& token:tokenize(source,true)) if(token.kind==Token::Word && QSet<QString>{"union","intersect","except"}.contains(token.value.toCaseFolded())) compound=true;
        if(statement && tableName && columnName && databaseName && !compound) {
            const auto count=sqlite3_column_count(statement)-(plan.hiddenRank && !topOne ? 1 : 0);
            if(types.size()!=count) types=QVector<QString>(count);
            columnTypes.resize(count); fieldOrigins.resize(count);
            QMap<QString,QMap<QString,QString>> tables;
            QMap<QString,QMap<QString,QString>> numericTypes;
            QMap<QString,QSet<QString>> counter32;
            for(int index=0;index<count;++index) {
                const auto* database=databaseName(statement,index); const auto* table=tableName(statement,index); const auto* column=columnName(statement,index);
                if(!database || QByteArray(database)!="main" || !table || !column) continue;
                const auto physicalName=QString::fromUtf8(table);
                fieldOrigins[index]={physicalName,QString::fromUtf8(column)};
                if(!types[index].isEmpty()) continue;
                if(!numericTypes.contains(physicalName)) numericTypes.insert(physicalName,numericSourceFields(db,physicalName,sqliteColumnTypes(db,physicalName)));
                const auto declared=numericTypes.value(physicalName).value(QString::fromUtf8(column).toCaseFolded());
                if(!declared.isEmpty()) {types[index]=declared;continue;}
                const auto name=QString::fromUtf8(table);
                if(!tables.contains(name)) tables.insert(name,sqliteColumnTypes(db,name));
                const auto type=tables.value(name).value(QString::fromUtf8(column).toCaseFolded()).toUpper();
                if(type=="DATE" || type=="DATETIME" || type=="SINGLE_REAL" || type=="CURRENCY_TICKS") types[index]=type;
                if(type=="INTEGER4") {
                    if(!counter32.contains(name)) counter32.insert(name,jetLongAccessColumns(db,name));
                    if(counter32.value(name).contains(QString::fromUtf8(column).toCaseFolded())) types[index]=type;
                }
                if(type.contains("DATE") || type.contains("TEXT") || type.contains("CHAR") || type.contains("CLOB")
                    || type.contains("INT") || type.contains("REAL") || type.contains("FLOA") || type.contains("DOUB") || type.contains("BOOL")) columnTypes[index]=type;
            }
        }
    }
    return {std::move(query),plan.hiddenRank && !topOne,types,columnTypes,fieldOrigins};
}
std::optional<AccessQueryPlan> exactUnionPlan(QSqlDatabase db,const AccessQueryPlan& input) {
    if(input.source.isEmpty() || input.sql!=input.compiledSql) return {};
    auto tokens=tokenize(input.source);if(!tokens.isEmpty() && symbol(tokens.back(),";")) tokens.removeLast();
    const auto word=[&](qsizetype at,const char* text) {return at<tokens.size() && tokens[at].kind==Token::Word && tokens[at].value.compare(text,Qt::CaseInsensitive)==0;};
    QVector<qsizetype> splits;qsizetype order=-1;int depth=0;bool unsupported=false;
    for(qsizetype at=0;at<tokens.size();++at) {
        if(symbol(tokens[at],"(")) ++depth;else if(symbol(tokens[at],")")) --depth;
        else if(!depth) {if(word(at,"UNION")) splits.append(at);else if(word(at,"INTERSECT") || word(at,"EXCEPT")) unsupported=true;else if(word(at,"ORDER")) order=at;}
    }
    if(splits.isEmpty() && !unsupported) return {};
    const auto physicalExact=[&] {
        for(const auto& token:tokens) if(token.kind==Token::Word && (token.value.compare("CDec",Qt::CaseInsensitive)==0 || token.value.startsWith("linaccess_jet_decimal_",Qt::CaseInsensitive))) return true;
        for(qsizetype at=0;at+1<tokens.size();++at) if(word(at,"FROM") || word(at,"JOIN")) {
            auto table=tokens[at+1].value;if(at+3<tokens.size() && symbol(tokens[at+2],".")) table=tokens[at+3].value;
            const auto types=sqliteColumnTypes(db,table);
            if(types.values().contains("CURRENCY_TICKS") || types.values().contains("DECIMAL_EXACT")) return true;
        }
        return false;
    };
    if(unsupported || !input.parameters.isEmpty() || input.daoQueryType!=128 || !word(0,"SELECT") || splits.size()>31) {
        if(physicalExact()) throw VbaRuntimeError(3251,"Exact compound query shape is not implemented");return {};
    }
    struct Arm {QString sql;QStringList names;QVector<QString> types;};QVector<Arm> arms;QStringList operations;
    qsizetype first=0;bool exact=false;installJetSqlFunctions(db);
    for(qsizetype which=0;which<=splits.size();++which) {
        const auto end=which<splits.size() ? splits[which] : order>=0 ? order : tokens.size();
        if(first>=end || !word(first,"SELECT")) throw VbaRuntimeError(3251,"UNION requires SELECT arms");
        auto branch=compileAccessQuery(renderJetTokens(tokens.mid(first,end-first)));
        auto prepared=prepareAccessQuery(db,branch);
        if(prepared.hiddenRank || branch.topLimit || !branch.makeTable.isEmpty()) {if(physicalExact()) throw VbaRuntimeError(3251,"Exact UNION arm boundary unsupported");return {};}
        const auto handle=prepared.query.result()->handle();
        if(!handle.isValid() || QByteArray(handle.typeName())!="sqlite3_stmt*") throw VbaRuntimeError(3251,"UNION metadata is unavailable");
        auto* statement=*static_cast<sqlite3_stmt* const*>(handle.constData());if(!statement) throw VbaRuntimeError(3251,"UNION statement is unavailable");
        const auto count=sqlite3_column_count(statement);if(count<1 || count>256) throw VbaRuntimeError(3251,"UNION column bound exceeded");
        Arm arm{prepared.query.lastQuery(),{},prepared.types};arm.types.resize(count);
        for(int column=0;column<count;++column) {
            arm.names.append(QString::fromUtf8(sqlite3_column_name(statement,column)));
            if(arm.types[column].isEmpty()) arm.types[column]=prepared.columnTypes.value(column);
            const auto origin=prepared.fieldOrigins.value(column);
            if(!origin.first.isEmpty()) {const auto type=sqliteColumnTypes(db,origin.first).value(origin.second.toCaseFolded());if(type=="CURRENCY_TICKS" || type=="DECIMAL_EXACT") arm.types[column]=type;}
            exact|=arm.types[column]=="CURRENCY_TICKS" || arm.types[column]=="DECIMAL_EXACT";
        }
        arms.append(std::move(arm));
        if(which<splits.size()) {first=end+1;const bool all=word(first,"ALL");if(all) ++first;operations.append(all ? " UNION ALL " : " UNION ");}
    }
    if(!exact) {if(physicalExact()) throw VbaRuntimeError(3251,"Exact UNION requires proven output types");return {};}
    const auto count=arms.front().names.size();QVector<QString> common=arms.front().types;
    const auto money=[](const QString& kind) {return kind=="CURRENCY_REAL" || kind=="CURRENCY_TICKS";};
    for(const auto& arm:arms) {
        if(arm.names.size()!=count) throw VbaRuntimeError(3251,"Exact UNION column counts differ");
        QSet<QString> names;for(const auto& name:arm.names) {if(name.isEmpty() || names.contains(name.toCaseFolded())) throw VbaRuntimeError(3251,"Exact UNION requires distinct output names in each arm");names.insert(name.toCaseFolded());}
        for(int column=0;column<count;++column) if(common[column]!=arm.types[column]) {
            if(money(common[column]) && money(arm.types[column])) common[column]="CURRENCY_TICKS";
            else if(common[column]=="DECIMAL_EXACT" || arm.types[column]=="DECIMAL_EXACT" || common[column]=="CURRENCY_TICKS" || arm.types[column]=="CURRENCY_TICKS") throw VbaRuntimeError(3251,"Exact UNION output types are not compatible");
            else common[column].clear();
        }
    }
    QString sql;
    for(int at=0;at<arms.size();++at) {
        if(at) sql+=operations[at-1];const auto& arm=arms[at];QStringList selected;
        for(int column=0;column<count;++column) {
            auto value=identifier(arm.names[column]);const auto kind=common[column];
            if(kind=="CURRENCY_TICKS") value=checkedSqlStorageValue(kind,value,arm.types[column]);
            else if(QSet<QString>{"CURRENCY_REAL","INTEGER1","INTEGER2","INTEGER4","BOOL","BOOLEAN","SINGLE_REAL","DATETIME","DATE"}.contains(kind)) value=checkedSqlStorageValue(kind,value,arm.types[column]);
            selected.append(value+" AS "+identifier(arms.front().names[column]));
        }
        sql+="SELECT "+selected.join(',')+" FROM ("+arm.sql+") AS "+identifier("__la_union_arm_"+QString::number(at));
    }
    if(order>=0) {
        if(!word(order+1,"BY")) throw VbaRuntimeError(3251,"Exact UNION ORDER BY shape unsupported");
        qsizetype at=order+2;QStringList sorted;
        while(at<tokens.size()) {
            const auto key=tokens[at++];bool ordinal=false;const auto index=key.value.toInt(&ordinal);
            QString field;
            if(key.kind==Token::Other && ordinal && index>=1 && index<=count) field=QString::number(index);
            else if(key.kind==Token::Word || key.kind==Token::Identifier) {for(const auto& name:arms.front().names) if(name.compare(key.value,Qt::CaseInsensitive)==0) field=identifier(name);}
            if(field.isEmpty()) throw VbaRuntimeError(3251,"Exact UNION ORDER BY requires an output name or ordinal");
            if(word(at,"ASC") || word(at,"DESC")) field+=' '+tokens[at++].value.toUpper();sorted.append(field);
            if(at<tokens.size()) {if(!symbol(tokens[at++],",") || at==tokens.size()) throw VbaRuntimeError(3251,"Exact UNION ORDER BY separator invalid");}
        }
        if(sorted.isEmpty()) throw VbaRuntimeError(3251,"Exact UNION ORDER BY is empty");sql+=" ORDER BY "+sorted.join(',');
    }
    auto result=input;result.sql=sql;result.compiledSql=sql;result.resultTypes=common;result.currencyContextResolved=true;return result;
}
struct PreparedOutputStorage {
    QString sql;
    QVector<QString> declarations;
};
QStringList preparedQueryColumns(QSqlDatabase db,const AccessQueryPlan& plan,QVector<QString>* columnTypes,
                                 QVector<QPair<QString,QString>>* fieldOrigins,PreparedOutputStorage* storage=nullptr) {
    SqliteExecutionBudget budget(db);
    const auto databaseHandle=db.driver()->handle();
    if (!databaseHandle.isValid() || QByteArray(databaseHandle.typeName())!="sqlite3*")
        throw VbaRuntimeError(3251,"SQLite metadata connection unavailable");
    auto* connection=*static_cast<sqlite3* const*>(databaseHandle.constData());
    int previousDqs=0;
    if (!connection || sqlite3_db_config(connection,SQLITE_DBCONFIG_DQS_DML,-1,&previousDqs)!=SQLITE_OK
        || sqlite3_db_config(connection,SQLITE_DBCONFIG_DQS_DML,0,nullptr)!=SQLITE_OK)
        throw VbaRuntimeError(3251,"Strict query metadata unavailable");
    const auto restore=qScopeGuard([&] { sqlite3_db_config(connection,SQLITE_DBCONFIG_DQS_DML,previousDqs,nullptr); });
    auto prepared=prepareAccessQuery(db,plan);
    const auto handle=prepared.query.result()->handle();
    if (!handle.isValid() || QByteArray(handle.typeName())!="sqlite3_stmt*")
        throw VbaRuntimeError(3251,"SQLite statement metadata unavailable");
    auto* statement=*static_cast<sqlite3_stmt* const*>(handle.constData());
    if (!statement) throw VbaRuntimeError(3251,"SQLite statement unavailable");
    if(fieldOrigins) *fieldOrigins=prepared.fieldOrigins;
    QStringList columns;
    const int count=sqlite3_column_count(statement)-(prepared.hiddenRank ? 1 : 0);
    if(storage) storage->sql=prepared.query.lastQuery();
    for (int i=0;i<count;++i) {
        columns.append(QString::fromUtf8(sqlite3_column_name(statement,i)));
        if(storage) storage->declarations.append(QString::fromUtf8(sqlite3_column_decltype(statement,i)).trimmed().toUpper());
    }
    if(columnTypes) {
        *columnTypes=prepared.columnTypes; columnTypes->resize(count);
        for(int i=0;i<count && i<prepared.types.size();++i)
            if(!prepared.types[i].isEmpty()) (*columnTypes)[i]=prepared.types[i];
    }
    return columns;
}

bool makeTableWord(const QVector<Token>& tokens,qsizetype at,const char* word) {
    return at>=0 && at<tokens.size() && tokens[at].kind==Token::Word && tokens[at].value.compare(word,Qt::CaseInsensitive)==0;
}
bool makeTableIdentifier(const QVector<Token>& tokens,qsizetype at) {
    return at>=0 && at<tokens.size() && (tokens[at].kind==Token::Word || tokens[at].kind==Token::Identifier);
}
QString directMakeTableField(QVector<Token> expression,const QString& qualifier) {
    if((expression.size()==2 || expression.size()==4) && makeTableIdentifier(expression,expression.size()-1))
        expression.removeLast(); // SQLite also accepts a trailing bare alias.
    if(expression.size()==3 && makeTableIdentifier(expression,0) && symbol(expression[1],".")
        && expression[0].value.compare(qualifier,Qt::CaseInsensitive)==0)
        expression.remove(0,2);
    if(expression.size()!=1) return {};
    if(symbol(expression[0],"*")) return QStringLiteral("*");
    return makeTableIdentifier(expression,0) ? expression[0].value : QString{};
}
// Proven origins for a single flat two-table INNER/LEFT join. Require
// original projection tokens as well as SQLite's prepared physical origin;
// a view, subquery, NATURAL/USING join or ambiguous field is not evidence.
QVector<QPair<QString,QString>> joinedMakeTableOrigins(QSqlDatabase db,const QVector<Token>& tokens,
        qsizetype body,qsizetype from,const QVector<QPair<QString,QString>>& prepared,qsizetype outputCount) {
    const auto key=[](QString value){for(auto& ch:value)if(ch>=QChar('A')&&ch<=QChar('Z'))ch=QChar(ch.unicode()+('a'-'A'));return value;};
    const QSet<QString> reserved{"inner","left","right","outer","full","cross","join","on","using","natural","where","order","group","having","limit","offset","union","intersect","except"};
    const auto reservedWord=[&](qsizetype at){return at<tokens.size()&&tokens[at].kind==Token::Word&&reserved.contains(key(tokens[at].value));};
    struct Relation {QString table,alias;QMap<QString,QString> fields;};
    auto at=from+1;
    const auto parseRelation=[&]() -> std::optional<Relation> {
        if(!makeTableIdentifier(tokens,at)||reservedWord(at))return {};
        if(tokens[at].value.compare("main",Qt::CaseInsensitive)==0 && at+1<tokens.size()&&symbol(tokens[at+1],"."))at+=2;
        if(!makeTableIdentifier(tokens,at)||reservedWord(at))return {};
        const auto requested=tokens[at++].value;
        Relation result;result.alias=requested;
        if(makeTableWord(tokens,at,"AS")) {
            ++at;if(!makeTableIdentifier(tokens,at)||reservedWord(at))return {};
            result.alias=tokens[at++].value;
        }else if(makeTableIdentifier(tokens,at)&&!reservedWord(at))result.alias=tokens[at++].value;
        QSqlQuery query(db);
        query.prepare("SELECT name FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE "
                      "AND sql NOT LIKE 'CREATE VIRTUAL TABLE%' AND NOT EXISTS(SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE)");
        query.addBindValue(requested);query.addBindValue(requested);
        if(!query.exec())failAccessQuery(query);
        if(!query.next())return {};
        result.table=query.value(0).toString();if(query.next())return {};query.finish();
        if(result.table.startsWith("_la_",Qt::CaseInsensitive)||result.table.startsWith("sqlite_",Qt::CaseInsensitive))return {};
        if(!query.exec("PRAGMA main.table_info("+identifier(result.table)+")"))failAccessQuery(query);
        while(query.next()) {
            const auto field=query.value(1).toString();
            if(result.fields.contains(key(field)))return {};
            result.fields.insert(key(field),field);
        }
        if(query.lastError().isValid())failAccessQuery(query);
        if(result.fields.isEmpty())return {};
        return result;
    };
    const auto left=parseRelation();if(!left)return {};
    if(makeTableWord(tokens,at,"INNER"))++at;
    else if(makeTableWord(tokens,at,"LEFT")){++at;if(makeTableWord(tokens,at,"OUTER"))++at;}
    if(!makeTableWord(tokens,at,"JOIN"))return {};++at;
    const auto right=parseRelation();
    if(!right||key(left->alias)==key(right->alias)||!makeTableWord(tokens,at,"ON"))return {};
    const auto predicate=++at;int depth=0;
    for(;at<tokens.size();++at) {
        if(symbol(tokens[at],"(")){++depth;continue;}
        if(symbol(tokens[at],")")){if(--depth<0)return {};continue;}
        if(depth)continue;
        if(makeTableWord(tokens,at,"WHERE")||makeTableWord(tokens,at,"ORDER")||symbol(tokens[at],";"))break;
        if(reservedWord(at)||symbol(tokens[at],","))return {};
    }
    if(depth||at==predicate)return {};
    for(;at<tokens.size();++at)if(makeTableWord(tokens,at,"GROUP")||makeTableWord(tokens,at,"HAVING")||makeTableWord(tokens,at,"JOIN"))return {};
    auto first=body+1;
    if(makeTableWord(tokens,first,"DISTINCT")||makeTableWord(tokens,first,"DISTINCTROW")||makeTableWord(tokens,first,"ALL"))++first;
    QVector<QPair<QString,QString>> result;depth=0;
    for(auto end=first;end<=from;++end) {
        if(symbol(tokens[end],"("))++depth;
        else if(symbol(tokens[end],")"))--depth;
        if(end!=from&&(depth||!symbol(tokens[end],",")))continue;
        auto projection=tokens.mid(first,end-first);first=end+1;
        if(projection.size()>=3&&makeTableWord(projection,projection.size()-2,"AS")&&makeTableIdentifier(projection,projection.size()-1))
            projection.resize(projection.size()-2);
        else if((projection.size()==2||projection.size()==4)&&makeTableIdentifier(projection,projection.size()-1))
            projection.removeLast();
        QString owner,field;
        if(projection.size()==3&&makeTableIdentifier(projection,0)&&symbol(projection[1],".")&&makeTableIdentifier(projection,2)) {
            owner=key(projection[0].value);field=key(projection[2].value);
        }else if(projection.size()==1&&makeTableIdentifier(projection,0))field=key(projection[0].value);
        else if(std::any_of(projection.cbegin(),projection.cend(),[](const Token& token){return symbol(token,"*");}))return {};
        QPair<QString,QString> origin;
        if(!field.isEmpty()) {
            const Relation* chosen=nullptr;
            for(const auto* source:{&*left,&*right})if((owner.isEmpty()||owner==key(source->alias))&&source->fields.contains(field)) {
                if(chosen){chosen=nullptr;break;}chosen=source;
            }
            if(chosen) {
                const auto actual=prepared.value(result.size());
                if(actual.first==chosen->table&&actual.second==chosen->fields.value(field))origin=actual;
            }
        }
        result.append(origin);
    }
    return result.size()==outputCount?result:QVector<QPair<QString,QString>>{};
}
QVector<QString> makeTableDirectProjection(const QVector<Token>& tokens,qsizetype body,qsizetype from,const QString& qualifier) {
    QVector<QString> fields;auto first=body+1;int depth=0;
    if(makeTableWord(tokens,first,"DISTINCT")||makeTableWord(tokens,first,"DISTINCTROW")||makeTableWord(tokens,first,"ALL"))++first;
    for(auto at=first;at<=from;++at) {
        if(symbol(tokens[at],"("))++depth;
        else if(symbol(tokens[at],")"))--depth;
        if(at!=from&&(depth||!symbol(tokens[at],",")))continue;
        auto projection=tokens.mid(first,at-first);first=at+1;
        if(projection.size()>=3&&makeTableWord(projection,projection.size()-2,"AS")&&makeTableIdentifier(projection,projection.size()-1))
            projection.resize(projection.size()-2);
        fields.append(directMakeTableField(projection,qualifier));
    }
    return fields;
}
bool sameMakeTableSqlTokens(QVector<Token> left,QVector<Token> right) {
    if(!left.isEmpty()&&symbol(left.last(),";"))left.removeLast();
    if(!right.isEmpty()&&symbol(right.last(),";"))right.removeLast();
    if(left.size()!=right.size())return false;
    for(qsizetype at=0;at<left.size();++at)
        if(left[at].kind!=right[at].kind||left[at].value!=right[at].value)return false;
    return true;
}
// A saved QueryDef is not a physical table. Establish the exact current
// catalog source and installed TEMP view, then prove a single level of
// direct physical field projections independently of the outer SELECT.
QVector<QPair<QString,QString>> savedMakeTableOrigins(QSqlDatabase db,const QVector<Token>& outer,
        qsizetype body,qsizetype from,const QString& relation,const QString& qualifier,
        const QVector<QPair<QString,QString>>& prepared,qsizetype outputCount,QSet<QString> visiting={}) {
    if(relation.isEmpty())return {};
    bool owned=false;QString canonical,stored;
    try{stored=accessQuerySource(db,relation,&canonical,&owned);}
    catch(const VbaRuntimeError& error){if(error.number==3265)return {};throw;}
    const auto identity=canonical.toCaseFolded();
    if(visiting.contains(identity)||visiting.size()>=8)throw VbaRuntimeError(3251,"Saved make-table source chain is cyclic or exceeds its bound");
    visiting.insert(identity);
    if(!owned) {
        // Original imported QueryDefs receive the same field provenance
        // only for a uniquely identified, bounded single physical source.
        // Leave complex imported/foreign view behavior outside this path.
        const auto references=nativeSelectSourceReferences(stored);
        if(!references||references->size()!=1)return {};
        const auto raw=tokenize(stored);
        if(!makeTableWord(raw,0,"SELECT"))return {};
        for(qsizetype at=1;at<raw.size();++at)
            if(makeTableWord(raw,at,"SELECT")||makeTableWord(raw,at,"JOIN")||makeTableWord(raw,at,"GROUP")||makeTableWord(raw,at,"HAVING"))return {};
        QSqlQuery physical(db);
        physical.prepare("SELECT 1 FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE "
                         "AND sql NOT LIKE 'CREATE VIRTUAL TABLE%' AND NOT EXISTS(SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE)");
        physical.addBindValue(references->front());physical.addBindValue(references->front());
        if(!physical.exec())failAccessQuery(physical);if(!physical.next())return {};physical.finish();
        // View installation folds names; count using the same identity,
        // not SQLite NOCASE alone (which only covers ASCII).
        QSqlQuery catalog(db);if(!catalog.exec("SELECT name FROM main._la_access_artifacts WHERE kind='query'"))failAccessQuery(catalog);
        int matches=0,rows=0;
        while(catalog.next()) {
            if(++rows>1000000)throw VbaRuntimeError(3251,"Imported make-table query catalog bound exceeded");
            if(catalog.value(0).toString().toCaseFolded()==canonical.toCaseFolded())++matches;
        }
        if(catalog.lastError().isValid())failAccessQuery(catalog);
        if(matches!=1)throw VbaRuntimeError(3251,"Imported make-table source query identity is ambiguous");
    }
    const auto plan=compileAccessQuery(stored);
    if(!plan.parameters.isEmpty()||!plan.makeTable.isEmpty()||!plan.sql.startsWith("SELECT",Qt::CaseInsensitive))
        throw VbaRuntimeError(3251,"Saved make-table source no longer identifies an executable SELECT");
    if(plan.hiddenRank||plan.topLimit||plan.daoQueryType!=0||!plan.rightJoinSql.isEmpty())return {};
    QSqlQuery view(db);
    view.prepare("SELECT sql FROM temp.sqlite_schema WHERE type='view' AND name=? COLLATE NOCASE "
                 "AND NOT EXISTS(SELECT 1 FROM main.sqlite_schema WHERE name=? COLLATE NOCASE AND type IN ('table','view'))");
    view.addBindValue(canonical);view.addBindValue(canonical);
    if(!view.exec())failAccessQuery(view);
    if(!view.next()||db.driver()->property("la_query_database").toString()!=db.databaseName()
        ||!db.driver()->property("la_query_views").toStringList().contains(canonical))
        throw VbaRuntimeError(3251,"Saved make-table source view identity is unavailable");
    const auto actualSql=view.value(0).toString();if(view.next())throw VbaRuntimeError(3251,"Saved make-table view identity is ambiguous");
    view.finish();
    const auto actual=tokenize(actualSql,true);
    auto viewAt=1;if(makeTableWord(actual,viewAt,"TEMP")||makeTableWord(actual,viewAt,"TEMPORARY"))++viewAt;
    if(!makeTableWord(actual,0,"CREATE")||!makeTableWord(actual,viewAt,"VIEW")
        ||!makeTableIdentifier(actual,viewAt+1)||actual[viewAt+1].value!=canonical
        ||!makeTableWord(actual,viewAt+2,"AS"))
        throw VbaRuntimeError(3251,"Saved make-table source view declaration changed");
    const auto resolved=resolveCurrencyQuery(db,plan);
    if(!sameMakeTableSqlTokens(actual.mid(viewAt+3),tokenize(resolveQueryOrigins(db,resolved.sql),true)))
        throw VbaRuntimeError(3251,"Saved make-table source SQL changed; refresh the query");

    const auto inner=tokenize(stored);qsizetype innerFrom=-1;int depth=0;bool innerJoin=false;
    if(!makeTableWord(inner,0,"SELECT"))return {};
    for(qsizetype at=1;at<inner.size();++at) {
        if(makeTableWord(inner,at,"SELECT")||makeTableWord(inner,at,"UNION")
            ||makeTableWord(inner,at,"INTERSECT")||makeTableWord(inner,at,"EXCEPT")
            ||makeTableWord(inner,at,"GROUP")||makeTableWord(inner,at,"HAVING"))return {};
        innerJoin|=makeTableWord(inner,at,"JOIN");
        if(symbol(inner[at],"("))++depth;
        else if(symbol(inner[at],")"))--depth;
        else if(!depth&&innerFrom<0&&makeTableWord(inner,at,"FROM"))innerFrom=at;
    }
    if(innerFrom<0)return {};
    const auto viewFields=columnOrigins(db,canonical);
    if(viewFields.isEmpty())return {};
    QVector<QPair<QString,QString>> viewPrepared;for(const auto& field:viewFields)viewPrepared.append({field.table,field.column});
    QVector<QPair<QString,QString>> proven(viewFields.size());
    if(innerJoin) {
        if(!owned)return {};
        // The freshly witnessed saved SELECT itself may contain a flat
        // physical join. Reuse its original qualified projection witness.
        proven=joinedMakeTableOrigins(db,inner,0,innerFrom,viewPrepared,viewFields.size());
        if(proven.size()!=viewFields.size())return {};
    }else {
        if(!makeTableIdentifier(inner,innerFrom+1))return {};
        const auto innerTable=inner[innerFrom+1].value;
        if(innerTable.startsWith("_la_",Qt::CaseInsensitive)||innerTable.startsWith("sqlite_",Qt::CaseInsensitive))return {};
        const auto boundary=[&](qsizetype at){return at>=inner.size()||symbol(inner[at],";")||makeTableWord(inner,at,"WHERE")||makeTableWord(inner,at,"ORDER");};
        auto next=innerFrom+2;if(makeTableWord(inner,next,"AS"))++next;
        const auto innerQualifier=!boundary(next)&&makeTableIdentifier(inner,next)?inner[next++].value:innerTable;
        if(!boundary(next))return {};
        QSqlQuery physical(db);
        physical.prepare("SELECT name FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE "
                         "AND sql NOT LIKE 'CREATE VIRTUAL TABLE%' AND NOT EXISTS(SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE)");
        physical.addBindValue(innerTable);physical.addBindValue(innerTable);
        if(!physical.exec())failAccessQuery(physical);
        if(!physical.next()) {
            if(physical.lastError().isValid())failAccessQuery(physical);
            physical.finish();
            // The input can be another owned view or a uniquely proved
            // original single-table query. Verify its live SQL and field
            // origins separately; never trust its name or first row.
            if(!owned)return {};
            proven=savedMakeTableOrigins(db,inner,0,innerFrom,innerTable,innerQualifier,viewPrepared,viewFields.size(),visiting);
            if(proven.size()!=viewFields.size())return {};
        }else {
            const auto physicalName=physical.value(0).toString();physical.finish();
            const auto innerFields=makeTableDirectProjection(inner,0,innerFrom,innerQualifier);
            const bool innerWildcard=innerFields.size()==1&&innerFields.front()=="*";
            if(innerWildcard) {
                if(!physical.exec("PRAGMA main.table_info("+identifier(physicalName)+")"))failAccessQuery(physical);
                QStringList fields;while(physical.next())fields.append(physical.value(1).toString());
                if(physical.lastError().isValid())failAccessQuery(physical);physical.finish();
                if(fields.size()!=viewFields.size()||fields.isEmpty())return {};
                for(qsizetype at=0;at<viewFields.size();++at) {
                    const auto& field=viewFields[at];
                    if(field.table!=physicalName||field.column!=fields[at]||field.label!=fields[at])return {};
                    proven[at]={field.table,field.column};
                }
            }else {
                if(innerFields.contains("*")||innerFields.size()!=viewFields.size())return {};
                for(qsizetype at=0;at<viewFields.size();++at) {
                    const auto& field=viewFields[at];
                    if(field.physicalProven&&field.table==physicalName&&!innerFields[at].isEmpty()
                        &&field.column.compare(innerFields[at],Qt::CaseInsensitive)==0)
                        proven[at]={field.table,field.column};
                }
            }
        }
    }
    const auto fields=makeTableDirectProjection(outer,body,from,qualifier);
    const bool wildcard=fields.size()==1&&fields.front()=="*";
    if((wildcard&&viewFields.size()!=outputCount)||(!wildcard&&(fields.contains("*")||fields.size()!=outputCount)))return {};
    QVector<QPair<QString,QString>> result(outputCount);
    for(qsizetype at=0;at<outputCount;++at) {
        qsizetype chosen=-1;
        if(wildcard)chosen=at;
        else if(!fields[at].isEmpty())for(qsizetype column=0;column<viewFields.size();++column)
            if(viewFields[column].label.compare(fields[at],Qt::CaseInsensitive)==0){if(chosen>=0){chosen=-1;break;}chosen=column;}
        if(chosen>=0&&!proven[chosen].first.isEmpty()&&prepared.value(at)==proven[chosen])result[at]=proven[chosen];
    }
    return result;
}
// Prove the units of computed ordinary numeric outputs from the installed
// source, not from observed rows or an unverified DAO Type declaration.
// The original query must still match its compiled TEMP view and dependencies.
// A single level of simple arithmetic/IIf/Sum over a separately proven saved
// input is admitted for projects with a layered, already-installed query.
struct SavedNumericTypes {QString name,source,sourceHash;QStringList columns;QVector<QString> types;QVector<QPair<QString,QString>> origins;};
std::optional<SavedNumericTypes> savedNumericTypes(QSqlDatabase db,const QString& requested,bool allowLayer) {
    // Older Bridge/import fixtures have a source-only catalog without
    // status, format or origin hashes. The supplemental proof is optional;
    // these schemas must keep the existing executable SELECT INTO path.
    QSqlQuery catalog(db);
    if(!catalog.exec("PRAGMA main.table_info('_la_access_artifacts')"))failAccessQuery(catalog);
    QSet<QString> columns;
    while(catalog.next())columns.insert(catalog.value(1).toString().toCaseFolded());
    if(catalog.lastError().isValid())failAccessQuery(catalog);catalog.finish();
    for(const auto* required:{"id","name","kind","status","format","source_sha256","source_bytes"})
        if(!columns.contains(required))return {};
    QString canonical;bool owned=false;
    const auto source=accessQuerySource(db,requested,&canonical,&owned);
    if(owned||canonical.isEmpty()||!verifiedQueryView(db,canonical))return {};
    const auto identity=importedQuerySourceRevision(db,canonical);
    if(!identity||identity->name!=canonical||identity->sql!=source)return {};
    const auto plan=compileAccessQuery(source);
    if(!plan.parameters.isEmpty()||plan.hiddenRank||plan.topLimit||plan.daoQueryType!=0||!plan.makeTable.isEmpty())return {};
    QSqlQuery view(db);
    view.prepare("SELECT sql FROM temp.sqlite_schema WHERE type='view' AND name=? COLLATE NOCASE "
                 "AND NOT EXISTS(SELECT 1 FROM main.sqlite_schema WHERE name=? COLLATE NOCASE AND type IN ('table','view'))");
    view.addBindValue(canonical);view.addBindValue(canonical);
    if(!view.exec())failAccessQuery(view);
    if(!view.next()||!db.driver()->property("la_query_views").toStringList().contains(canonical))return {};
    const auto installed=tokenize(view.value(0).toString(),true);if(view.next())return {};
    view.finish();
    qsizetype at=1;
    if(makeTableWord(installed,at,"TEMP")||makeTableWord(installed,at,"TEMPORARY"))++at;
    if(!makeTableWord(installed,0,"CREATE")||!makeTableWord(installed,at,"VIEW")||
       !makeTableIdentifier(installed,at+1)||installed[at+1].value!=canonical||!makeTableWord(installed,at+2,"AS"))return {};
    auto live=installed.mid(at+3);
    SavedNumericTypes result{canonical,source,identity->sourceSha};
    PreparedOutputStorage storage;
    result.columns=preparedQueryColumns(db,plan,&result.types,&result.origins,&storage);
    if(result.columns.isEmpty()||result.columns.size()!=result.types.size()||result.columns.size()!=result.origins.size()||
       !sameMakeTableSqlTokens(live,tokenize(storage.sql,true)))return {};
    QSet<QString> seen;
    for(const auto& name:result.columns){const auto key=name.toCaseFolded();if(key.isEmpty()||seen.contains(key))return {};seen.insert(key);}
    if(!allowLayer||!result.types.contains(QString{}))return result;

    // Do not infer the output of a foreign or arbitrary SQL expression.
    // The following proof uses the actual installed SELECT tokens and only
    // ordinary numeric inputs whose storage has already been checked above.
    if(!makeTableWord(live,0,"SELECT"))return result;
    qsizetype from=-1;int depth=0;
    for(qsizetype i=1;i<live.size();++i) {
        if(makeTableWord(live,i,"SELECT")||makeTableWord(live,i,"UNION")||makeTableWord(live,i,"INTERSECT")||makeTableWord(live,i,"EXCEPT")||
           makeTableWord(live,i,"JOIN")||makeTableWord(live,i,"HAVING"))return result;
        if(symbol(live[i],"("))++depth;
        else if(symbol(live[i],")"))--depth;
        else if(!depth&&from<0&&makeTableWord(live,i,"FROM"))from=i;
    }
    if(from<0||!makeTableIdentifier(live,from+1))return result;
    const auto relation=live[from+1].value;
    if(relation.compare(canonical,Qt::CaseInsensitive)==0)return result;
    const auto boundary=[&](qsizetype i){return i>=live.size()||symbol(live[i],";")||makeTableWord(live,i,"WHERE")||makeTableWord(live,i,"ORDER")||makeTableWord(live,i,"GROUP");};
    auto next=from+2;if(makeTableWord(live,next,"AS"))++next;
    const auto qualifier=!boundary(next)&&makeTableIdentifier(live,next)?live[next++].value:relation;
    if(!boundary(next))return result;
    const auto input=savedNumericTypes(db,relation,false);
    if(!input||input->sourceHash!=result.sourceHash||input->types.contains("CURRENCY_TICKS")||input->types.contains("CURRENCY_REAL")||input->types.contains("DECIMAL_EXACT"))return result;
    QMap<QString,QString> fields;
    const QSet<QString> numeric{"BOOLEAN","BOOL","INTEGER1","INTEGER2","INTEGER4","SINGLE_REAL","DOUBLE"};
    for(qsizetype i=0;i<input->columns.size();++i)if(numeric.contains(input->types[i])) {
        const auto key=input->columns[i].toCaseFolded();
        fields.insert(key,input->types[i]);fields.insert(qualifier.toCaseFolded()+'.'+key,input->types[i]);
    }
    if(fields.isEmpty())return result;
    const QSet<QString> functions{"linaccess_jet_iif","linaccess_jet_boolean_result","sum"};
    // No calls to custom VBA, casting, storage-unit functions or unknown
    // computations are used when inferring these additional numeric types.
    // Unknown integral arithmetic or mixed branches stay untyped.
    for(qsizetype i=1;i+1<from;++i)if(live[i].kind==Token::Word&&symbol(live[i+1],"(")&&!functions.contains(live[i].value.toCaseFolded()))return result;
    auto analysis=live;
    const auto inferred=typedProjectionExpressions(analysis,0,{},fields,{});
    if(inferred.size()==result.columns.size())for(qsizetype i=0;i<inferred.size();++i)
        if(result.types[i].isEmpty()&&result.origins[i].first.isEmpty()&&numeric.contains(inferred[i]))result.types[i]=inferred[i];
    return result;
}
std::optional<AccessSavedNumericProjection> savedNumericMakeProjection(QSqlDatabase db,const QVector<Token>& outer,
        qsizetype body,qsizetype from,const QString& relation,const QString& qualifier,const QStringList& output,
        const QVector<QPair<QString,QString>>& outerOrigins) {
    try {
        const auto source=savedNumericTypes(db,relation,true);
        if(!source)return {};
        const auto fields=makeTableDirectProjection(outer,body,from,qualifier);
        const bool wildcard=fields.size()==1&&fields.front()=="*";
        if((wildcard&&source->columns.size()!=output.size())||
           (!wildcard&&(fields.size()!=output.size()||fields.contains("*")||fields.contains(QString{}))))return {};
        AccessSavedNumericProjection result{source->name,source->source,source->columns};
        // A grouped saved query can still project a physical field value
        // without changing its type/capacity. Require both the captured live
        // view's recursive lexical lineage and SQLite main origin on both
        // the inner and outer prepared SELECT. No row identity is inferred.
        const auto viewOrigins=columnOrigins(db,source->name);
        const bool originShape=viewOrigins.size()==source->columns.size()&&outerOrigins.size()==output.size();
        bool found=false;
        for(qsizetype i=0;i<output.size();++i){
            const auto field=wildcard?source->columns[i]:fields[i];
            const auto match=std::find_if(source->columns.cbegin(),source->columns.cend(),[&](const auto& name){return name.compare(field,Qt::CaseInsensitive)==0;});
            if(match==source->columns.cend()||(wildcard&&*match!=output[i]))return {};
            const auto column=std::distance(source->columns.cbegin(),match);
            result.fields.append(*match);
            // Only compiler-proven ordinary numeric inputs can receive
            // matching computed DAO storage. Direct physical fields use
            // their prior path; unknown units are never inferred from rows.
            static const QSet<QString> supported{"BOOLEAN","BOOL","INTEGER1","INTEGER2","INTEGER4","SINGLE_REAL","DOUBLE"};
            auto type=source->origins[column].first.isEmpty()&&supported.contains(source->types[column])?source->types[column]:QString{};
            if(type=="BOOL")type="BOOLEAN";
            result.storageTypes.append(type);found|=!type.isEmpty();
            QPair<QString,QString> physical;
            if(originShape) {
                const auto& view=viewOrigins[column];const QPair<QString,QString> candidate{view.table,view.column};
                if(view.physicalProven&&!candidate.first.isEmpty()&&!candidate.second.isEmpty()&&view.label==source->columns[column]&&
                   candidate==source->origins[column]&&candidate==outerOrigins[i])physical=candidate;
            }
            result.physicalOrigins.append(physical);found|=!physical.first.isEmpty();
        }
        if(found)return result;
    } catch(const VbaRuntimeError& error) {if(error.number==3146||error.number==3035)throw;}
    return {};
}
bool makeTableReadsDecimal(QSqlDatabase db,const QVector<Token>& tokens,QSet<QString>& seen) {
    QSet<int> relationScopes;
    int depth=0;
    for(qsizetype at=0;at<tokens.size();++at) {
        if(symbol(tokens[at],"(")) ++depth;
        else if(symbol(tokens[at],")")) relationScopes.remove(depth--);
        if(at+1<tokens.size() && symbol(tokens[at+1],"(") && makeTableIdentifier(tokens,at)) {
            const auto function=tokens[at].value.toCaseFolded();
            if(function=="cdec" || function.startsWith("linaccess_jet_cdec") || function.startsWith("linaccess_jet_decimal_")) return true;
        }
        static const QSet<QString> endsRelation{"where","group","having","order","limit","union","intersect","except"};
        if(tokens[at].kind==Token::Word && endsRelation.contains(tokens[at].value.toCaseFolded())) relationScopes.remove(depth);
        const bool from=makeTableWord(tokens,at,"FROM");
        if(from) relationScopes.insert(depth);
        if(!from && !makeTableWord(tokens,at,"JOIN") && !(symbol(tokens[at],",") && relationScopes.contains(depth))) continue;
        auto nameAt=at+1;
        while(nameAt<tokens.size() && symbol(tokens[nameAt],"(")) ++nameAt;
        if(!makeTableIdentifier(tokens,nameAt) || makeTableWord(tokens,nameAt,"SELECT")) continue;
        if(nameAt+2<tokens.size() && symbol(tokens[nameAt+1],".") && makeTableIdentifier(tokens,nameAt+2)) nameAt+=2;
        const auto relation=tokens[nameAt].value;
        const auto key=relation.toCaseFolded();
        if(seen.contains(key)) continue;
        if(seen.size()>=128) throw VbaRuntimeError(3251,"Make-table source dependency bound exceeded");
        seen.insert(key);
        if(sqliteColumnTypes(db,relation).values().contains("DECIMAL_EXACT")) return true;
        QSqlQuery view(db);
        view.prepare("SELECT sql FROM temp.sqlite_schema WHERE type='view' AND name=? COLLATE NOCASE "
                     "UNION ALL SELECT sql FROM main.sqlite_schema WHERE type='view' AND name=? COLLATE NOCASE");
        view.addBindValue(relation);
        view.addBindValue(relation);
        if(!view.exec()) failAccessQuery(view);
        while(view.next()) if(makeTableReadsDecimal(db,tokenize(view.value(0).toString(),true),seen)) return true;
        if(view.lastError().isValid()) failAccessQuery(view);
    }
    return false;
}
}
QStringList accessQueryColumns(QSqlDatabase db,const AccessQueryPlan& plan,QVector<QString>* columnTypes,QVector<QPair<QString,QString>>* fieldOrigins) {
    return preparedQueryColumns(db,plan,columnTypes,fieldOrigins);
}

namespace {
struct MakeTableSelectTokens {QVector<Token> tokens;qsizetype body{},from{};};
MakeTableSelectTokens checkedMakeTableSelectTokens(const AccessQueryPlan& plan) {
    if(plan.makeTable.isEmpty() || plan.source.isEmpty() || plan.sql!=plan.compiledSql)
        throw VbaRuntimeError(3251,"Make-table source metadata unavailable");
    auto tokens=tokenize(plan.source);
    int depth=0;
    qsizetype into=-1,body=0;
    if(makeTableWord(tokens,0,"PARAMETERS")) {
        while(body<tokens.size() && !symbol(tokens[body],";")) ++body;
        ++body;
    }
    for(qsizetype at=body+1;at+1<tokens.size();++at) {
        if(symbol(tokens[at],"(")) ++depth;
        else if(symbol(tokens[at],")")) --depth;
        else if(!depth && makeTableWord(tokens,at,"INTO")) {into=at;break;}
    }
    if(into<0 || tokens[into+1].value.compare(plan.makeTable,Qt::CaseInsensitive)!=0 || !makeTableWord(tokens,into+2,"FROM"))
        throw VbaRuntimeError(3251,"Make-table SELECT source unavailable");
    tokens.remove(into,2);
    return {std::move(tokens),body,into};
}
}
void refreshAccessMakeTableViews(QSqlDatabase db,const AccessQueryPlan& plan) {
    if(plan.makeTable.isEmpty())return;
    const auto source=checkedMakeTableSelectTokens(plan);
    const auto references=nativeSelectSourceReferences(renderJetTokens(source.tokens));
    if(!references)return; // Do not guess dependencies of an unsupported source shape.
    bool named=false;
    for(const auto& relation:*references) {
        QSqlQuery physical(db);
        physical.prepare("SELECT 1 FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE "
                         "AND NOT EXISTS(SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE)");
        physical.addBindValue(relation);physical.addBindValue(relation);
        if(!physical.exec())failAccessQuery(physical);
        const bool direct=physical.next();physical.finish();
        if(direct)continue; // Ordinary physical make-tables must not rebuild unrelated views.
        try{(void)accessQuerySource(db,relation);named=true;break;}
        catch(const VbaRuntimeError& error){if(error.number!=3265)throw;}
    }
    if(named&&installAccessQueryViews(db)<0)throw VbaRuntimeError(3251,"Saved make-table query views are busy");
}
AccessMakeTableSource accessMakeTableSource(QSqlDatabase db,const AccessQueryPlan& plan) {
    auto source=checkedMakeTableSelectTokens(plan);
    auto& tokens=source.tokens;const auto body=source.body,into=source.from;
    int depth=0;
    const auto select=resolveCurrencyQuery(db,compileAccessQuery(renderJetTokens(tokens)));
    if(!select.makeTable.isEmpty() || !select.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive))
        throw VbaRuntimeError(3251,"Complex typed make-table source unsupported");
    AccessMakeTableSource result;
    QVector<QPair<QString,QString>> origins;
    PreparedOutputStorage storage;
    result.columns=preparedQueryColumns(db,select,&result.types,&origins,&storage);
    result.sql=select.sql;

    const bool decimalOutput=result.types.contains("DECIMAL_EXACT") || storage.declarations.contains("DECIMAL_EXACT");
    const auto isBoundary=[&](qsizetype at) {
        return at>=tokens.size() || symbol(tokens[at],";") || makeTableWord(tokens,at,"WHERE")
            || makeTableWord(tokens,at,"ORDER") || makeTableWord(tokens,at,"GROUP") || makeTableWord(tokens,at,"HAVING");
    };
    auto relationAt=into+1;
    if(makeTableIdentifier(tokens,relationAt) && tokens[relationAt].value.compare("main",Qt::CaseInsensitive)==0
        && relationAt+1<tokens.size() && symbol(tokens[relationAt+1],".")) relationAt+=2;
    const auto relation=makeTableIdentifier(tokens,relationAt) ? tokens[relationAt].value : QString{};
    auto next=relationAt+1;
    if(makeTableWord(tokens,next,"AS")) ++next;
    const auto qualifier=!isBoundary(next) && makeTableIdentifier(tokens,next) ? tokens[next++].value : relation;
    const bool compound=std::any_of(tokens.cbegin()+body+1,tokens.cend(),[](const Token& token) {
        return token.kind==Token::Word && QSet<QString>{"select","union","intersect","except"}.contains(token.value.toCaseFolded());
    });
    const bool typed=result.types.contains("CURRENCY_REAL") || result.types.contains("CURRENCY_TICKS")
        || result.types.contains("DATETIME") || result.types.contains("DATE");
    if((typed || decimalOutput) && (select.hiddenRank || select.topLimit || select.daoQueryType!=0 || !select.rightJoinSql.isEmpty()))
        throw VbaRuntimeError(3251,"Complex typed make-table source unsupported");

    QSqlQuery physical(db);
    physical.prepare("SELECT 1 FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE "
                     "AND NOT EXISTS(SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE)");
    physical.addBindValue(relation);
    physical.addBindValue(relation);
    if(!physical.exec()) failAccessQuery(physical);
    const bool directSource=!compound && isBoundary(next) && physical.next();
    physical.finish();
    if(!directSource) {
        if(!compound && !select.hiddenRank && !select.topLimit && select.daoQueryType==0 && select.rightJoinSql.isEmpty()) {
            result.directOrigins=joinedMakeTableOrigins(db,tokens,body,into,origins,result.columns.size());
            if(result.directOrigins.isEmpty()&&isBoundary(next))
                result.directOrigins=savedMakeTableOrigins(db,tokens,body,into,relation,qualifier,origins,result.columns.size());
            if(std::any_of(result.directOrigins.cbegin(),result.directOrigins.cend(),[](const auto& origin){return !origin.first.isEmpty();}))
                result.sql=storage.sql; // Execute the same prepared source whose origins were witnessed.
        }
        const bool allDirect=result.directOrigins.size()==result.columns.size()&&
            std::all_of(result.directOrigins.cbegin(),result.directOrigins.cend(),[](const auto& origin){return !origin.first.isEmpty()&&!origin.second.isEmpty();});
        if(!allDirect && !compound && !select.hiddenRank && !select.topLimit && select.daoQueryType==0 && select.rightJoinSql.isEmpty() &&
           isBoundary(next) && !makeTableWord(tokens,next,"GROUP") && !makeTableWord(tokens,next,"HAVING") && !decimalOutput) {
            result.savedNumeric=savedNumericMakeProjection(db,tokens,body,into,relation,qualifier,result.columns,origins);
            if(result.savedNumeric)result.sql=storage.sql;
        }
        if(decimalOutput) {
            // The bounded joined or saved-query case is admitted only when EVERY projected
            // column has verified direct physical lineage. This does not
            // infer a precision or scale for computed or ambiguous outputs.
            if(result.directOrigins.isEmpty() || result.directOrigins.size()!=result.columns.size()
                || std::any_of(result.directOrigins.cbegin(),result.directOrigins.cend(),[](const auto& origin){return origin.first.isEmpty()||origin.second.isEmpty();}))
                throw VbaRuntimeError(3251,"Decimal indirect make-table requires all direct physical fields");
            QMap<QString,QMap<QString,QPair<int,int>>> shapes;
            QMap<QString,QMap<QString,QString>> sourceTypes;
            result.decimalShapes.resize(result.columns.size());
            bool provenDecimal=false;
            for(qsizetype at=0;at<result.columns.size();++at) {
                const auto origin=result.directOrigins[at];
                if(!sourceTypes.contains(origin.first))sourceTypes.insert(origin.first,sqliteColumnTypes(db,origin.first));
                const auto key=origin.second.toCaseFolded();
                const bool sourceDecimal=sourceTypes.value(origin.first).value(key)=="DECIMAL_EXACT";
                const bool outputDecimal=result.types.value(at)=="DECIMAL_EXACT" || storage.declarations.value(at)=="DECIMAL_EXACT";
                if(sourceDecimal!=outputDecimal)throw VbaRuntimeError(3251,"Decimal indirect make-table source/output type differs");
                if(!sourceDecimal)continue;
                if(!shapes.contains(origin.first))shapes.insert(origin.first,nativeTableDecimalTypes(db,origin.first));
                const auto& physicalShapes=shapes.constFind(origin.first).value();
                const auto shape=physicalShapes.constFind(key);
                if(shape==physicalShapes.cend())throw VbaRuntimeError(3251,"Decimal indirect make-table source precision/scale is not proven");
                provenDecimal=true;result.types[at]="DECIMAL_EXACT";result.decimalShapes[at]=*shape;
            }
            if(!provenDecimal)throw VbaRuntimeError(3251,"Decimal indirect make-table output is not proven");
            return result;
        }
        QSet<QString> seen;
        if(makeTableReadsDecimal(db,tokens,seen))
            throw VbaRuntimeError(3251,"Decimal make-table requires direct fields from an unshadowed physical table");
        return result;
    }

    const auto sourceTypes=sqliteColumnTypes(db,relation);
    const bool decimalSource=sourceTypes.values().contains("DECIMAL_EXACT");
    QVector<QString> directFields;
    auto first=body+1;
    if(makeTableWord(tokens,first,"DISTINCT") || makeTableWord(tokens,first,"DISTINCTROW") || makeTableWord(tokens,first,"ALL")) ++first;
    depth=0;
    for(qsizetype at=first;at<=into;++at) {
        if(symbol(tokens[at],"(")) ++depth;
        else if(symbol(tokens[at],")")) --depth;
        if(at!=into && (depth || !symbol(tokens[at],","))) continue;
        auto projection=tokens.mid(first,at-first);
        if(projection.size()>=3 && makeTableWord(projection,projection.size()-2,"AS") && makeTableIdentifier(projection,projection.size()-1))
            projection.resize(projection.size()-2);
        const bool untyped=result.types.value(directFields.size()).isEmpty();
        directFields.append(directMakeTableField(projection,qualifier));
        if(decimalSource && untyped && directFields.last().isEmpty()) for(const auto& token:projection) {
            if((token.kind==Token::Word || token.kind==Token::Identifier)
                && sourceTypes.value(token.value.toCaseFolded())=="DECIMAL_EXACT")
                throw VbaRuntimeError(3251,"Decimal make-table expression requires a direct physical field");
        }
        first=at+1;
    }
    const bool wildcard=directFields.size()==1 && directFields.front()=="*";
    // Do not infer direct field provenance from expression results, even
    // when SQLite happens to expose an origin for the expression.
    const bool simpleStorage=!select.hiddenRank && !select.topLimit && select.daoQueryType==0 && select.rightJoinSql.isEmpty();
    if(simpleStorage && (wildcard || directFields.size()==result.columns.size())) {
        result.directOrigins.resize(result.columns.size());
        for(qsizetype at=0;at<result.columns.size();++at) {
            const auto origin=origins.value(at);
            if(origin.first.compare(relation,Qt::CaseInsensitive)==0 && !origin.second.isEmpty()
                && (wildcard || origin.second.compare(directFields[at],Qt::CaseInsensitive)==0))
                result.directOrigins[at]=origin;
        }
    }
    if(!decimalOutput) {
        if(std::any_of(result.directOrigins.cbegin(),result.directOrigins.cend(),[](const auto& origin){return !origin.first.isEmpty();}))
            result.sql=storage.sql;
        return result;
    }
    if(!wildcard && directFields.size()!=result.columns.size())
        throw VbaRuntimeError(3251,"Decimal make-table output mapping is ambiguous");
    const auto shapes=nativeTableDecimalTypes(db,relation);
    result.sql=storage.sql;
    result.decimalShapes.resize(result.columns.size());
    for(qsizetype at=0;at<result.columns.size();++at) {
        if(result.types[at]!="DECIMAL_EXACT" && storage.declarations[at]!="DECIMAL_EXACT") continue;
        const auto origin=origins.value(at);
        if(origin.first.compare(relation,Qt::CaseInsensitive)!=0 || origin.second.isEmpty()
            || (!wildcard && origin.second.compare(directFields[at],Qt::CaseInsensitive)!=0))
            throw VbaRuntimeError(3251,"Decimal make-table output requires a direct physical field");
        const auto shape=shapes.constFind(origin.second.toCaseFolded());
        if(shape==shapes.cend()) throw VbaRuntimeError(3251,"Decimal make-table source precision/scale is not proven");
        result.types[at]="DECIMAL_EXACT";
        result.decimalShapes[at]=shape.value();
    }
    return result;
}
static AccessQueryResult executeAccessQueryPlanObserved(QSqlDatabase,const AccessQueryPlan&,const QMap<QString,QVariant>&);
AccessQueryResult executeAccessQueryPlan(QSqlDatabase db,const AccessQueryPlan& plan,const QMap<QString,QVariant>& bindings) {
    const auto source=(plan.source.isEmpty() ? plan.sql : plan.source).toUtf8();
    const auto observe=[&](const QString& status,int error) {try {recordArtifactExecution(db,"query",{},source,status,error);}catch(...) {}};
    try {auto result=executeAccessQueryPlanObserved(db,plan,bindings);observe("completed",0);return result;}
    catch(const VbaRuntimeError& failure) {observe("error",failure.number);throw;}
    catch(...) {observe("error",0);throw;}
}
static AccessQueryResult executeAccessQueryPlanObserved(QSqlDatabase db, const AccessQueryPlan& plan,
                                       const QMap<QString,QVariant>& bindings) {
    if (!plan.sql.trimmed().startsWith("SELECT", Qt::CaseInsensitive))
        throw VbaRuntimeError(3065,"Query result requires SELECT");
    SqliteExecutionBudget budget(db);
    auto prepared=prepareAccessQuery(db,plan);
    auto& query=prepared.query;
    for (auto it = bindings.cbegin(); it != bindings.cend(); ++it) query.bindValue(it.key(),it.value());
    if (!query.exec()) failAccessQuery(query);
    AccessQueryResult result;
    const int count = query.record().count() - (prepared.hiddenRank ? 1 : 0);
    for (int i = 0; i < count; ++i) result.columns.append(query.record().fieldName(i));
    result.fieldOrigins=std::move(prepared.fieldOrigins); result.fieldOrigins.resize(count);
    result.columnTypes=prepared.columnTypes; result.columnTypes.resize(count);
    for(int i=0;i<count && i<prepared.types.size();++i) if(!prepared.types[i].isEmpty()) result.columnTypes[i]=prepared.types[i];
    if(prepared.types.size()==count) {
        QMap<QString,int> names;
        for(const auto& column:result.columns) ++names[column.toCaseFolded()];
        for(int i=0;i<count;++i) if(!prepared.types[i].isEmpty() && names.value(result.columns[i].toCaseFolded())==1)
            result.types.insert(result.columns[i].toCaseFolded(),prepared.types[i]);
    }
    while (query.next()) {
        if (prepared.hiddenRank && query.value(count).toLongLong() > plan.topLimit) {if(plan.topPercent)continue;break;}
        if (result.rows.size() >= 100000) throw VbaRuntimeError(3035,"Query row limit exceeded");
        QVariantList row;
        for (int i = 0; i < count; ++i) {const auto value=query.value(i);row.append(result.columnTypes.value(i)=="DECIMAL_EXACT" && !value.isNull() ? QVariant(QString::fromStdString(qtFieldValue(value,"DECIMAL_EXACT").asText())) : value);}
        result.rows.append(row);
    }
    if (query.lastError().isValid()) failAccessQuery(query);
    return result;
}
static QString checkedAccessFilterText(const QString& criteria) {
    const auto value=criteria.trimmed();if(value.isEmpty()) return {};
    if(value.size()>32768 || !value.isValidUtf16() || value.contains(QChar(0))) throw VbaRuntimeError(5,"Invalid filter expression text");
    const QSet<QString> forbidden{"SELECT","FROM","JOIN","GROUP","HAVING","ORDER","LIMIT","OFFSET","UNION","INTERSECT","EXCEPT","WITH","RETURNING","INTO","PARAMETERS","PIVOT","TRANSFORM"};
    for(const auto& token:tokenize(value)) if(symbol(token,";") || (token.kind==Token::Word && forbidden.contains(token.value.toUpper()))) throw VbaRuntimeError(3251,"Filter subqueries and additional clauses are unsupported");
    return value;
}
void validateAccessFilterText(const QString& criteria) { (void)checkedAccessFilterText(criteria); }
static QString checkedFilterPredicate(const AccessQueryPlan& plan) {
    const auto tokens=tokenize(plan.sql,true);
    if(tokens.size()<6 || tokens[4].kind!=Token::Word || tokens[4].value.compare("WHERE",Qt::CaseInsensitive)!=0 || !plan.parameters.isEmpty() || !plan.makeTable.isEmpty()) throw VbaRuntimeError(3251,"Filter expression could not be compiled");
    return renderJetTokens(tokens.mid(5));
}
QString accessWhereClause(const QString& criteria) {
    const auto value=checkedAccessFilterText(criteria);if(value.isEmpty())return {};
    return checkedFilterPredicate(compileAccessQuery("SELECT * FROM [__la_filter_source] WHERE ("+value+")"));
}

QString accessPhysicalTableWhereClause(QSqlDatabase db,const QString& table,
    const QStringList& modelColumns,const QMap<QString,QString>& modelTypes,const QString& criteria) {
    const auto value=checkedAccessFilterText(criteria);if(value.isEmpty())return {};
    const auto canonical=accessDirectOrderQualifier(db,table,modelColumns);
    if(canonical.isEmpty())throw VbaRuntimeError(3420,"Physical table filter source unavailable or changed");
    const auto types=sqliteColumnTypes(db,canonical);
    if(types!=modelTypes||types.size()!=modelColumns.size())throw VbaRuntimeError(3420,"Physical table filter field types changed; reopen the table");
    QMap<QString,QString> fields=types;
    for(const auto& column:modelColumns) {
        const auto key=column.toCaseFolded();
        if(!types.contains(key))throw VbaRuntimeError(3420,"Physical table filter field unavailable");
        fields.insert(canonical.toCaseFolded()+'.'+key,types.value(key));
    }
    // A fixed scalar projection provides a verified prefix. Only the typed
    // WHERE expression is returned to the native table's filter controller.
    return checkedFilterPredicate(compileCurrencyQuery("SELECT 1 FROM [__la_filter_source] WHERE ("+value+")",fields));
}

static QString validatedScalarDomainExpression(const QString& expression,bool deterministicOnly,bool allowVisualContext) {
    const auto value=expression.trimmed();if(value.isEmpty()) throw VbaRuntimeError(5,"Empty domain expression");
    (void)accessWhereClause(value);
    const auto tokens=tokenize(value);int depth=0;
    const QSet<QString> scalar{"abs","nz","isnull","ltrim","rtrim","trim","left","right","mid","instr","replace"};
    const QSet<QString> predicates{"in","and","or","not"};
    const QSet<QString> aggregates{"sum","count","avg","min","max","first","last","var","stdev","varp","stdevp"};
    for(qsizetype i=0;i<tokens.size();++i) {
        const auto& token=tokens[i];
        const auto name=[](const Token& value){return value.kind==Token::Word||value.kind==Token::Identifier;};
        // Only a direct form control value is an allowed visual SQL
        // context reference. No properties, nested objects, methods,
        // reports, application/screen objects or implicit evaluation.
        if(allowVisualContext&&name(token)&&QSet<QString>{"forms","formulare"}.contains(token.value.toCaseFolded())&&
           i+4<tokens.size()&&symbol(tokens[i+1],"!")&&name(tokens[i+2])&&symbol(tokens[i+3],"!")&&name(tokens[i+4])){
            if((i>0&&(symbol(tokens[i-1],".")||symbol(tokens[i-1],"!")))||
               (i+5<tokens.size()&&(symbol(tokens[i+5],".")||symbol(tokens[i+5],"!")||symbol(tokens[i+5],"("))))throw VbaRuntimeError(3251,"Only direct form control values are supported in visual calculated fields");
            i+=4;continue;
        }
        // Date() remains the only visual clock function.
        const bool localDate=allowVisualContext&&token.kind==Token::Word&&token.value.compare("date",Qt::CaseInsensitive)==0&&
            i+2<tokens.size()&&symbol(tokens[i+1],"(")&&symbol(tokens[i+2],")");
        if(deterministicOnly) {
            const auto name=token.value.toCaseFolded();
            if(symbol(token,"!") || ((token.kind==Token::Word || token.kind==Token::Identifier) && QSet<QString>{"forms","reports","application","screen","me"}.contains(name) && i+1<tokens.size() && symbol(tokens[i+1],".")))
                throw VbaRuntimeError(3251,"Live object references are unavailable in visual calculated fields");
            if(!localDate && token.kind==Token::Word && QSet<QString>{"filelen","filedatetime","curdir","date","time","now","timer","rnd"}.contains(name))
                throw VbaRuntimeError(3251,"External or clock values are unavailable in visual calculated fields");
        }
        if(symbol(token,"(")) ++depth;
        else if(symbol(token,")")) {if(--depth<0) throw VbaRuntimeError(3251,"Unbalanced domain expression");}
        else if(symbol(token,",") && depth==0) throw VbaRuntimeError(3251,"Domain expression must be scalar");
        if(token.kind==Token::Word && QSet<QString>{"AS","OVER","FILTER","WINDOW"}.contains(token.value.toUpper())) throw VbaRuntimeError(3251,"Domain expression clauses are unsupported");
        if((token.kind==Token::Word || token.kind==Token::Identifier) && i+1<tokens.size() && symbol(tokens[i+1],"(")) {
            const auto function=token.value.toCaseFolded();
            if(token.kind!=Token::Word || aggregates.contains(function) || (!localDate && !scalar.contains(function) && !predicates.contains(function) && nativeScalarSqlName(function).isEmpty()))
                throw VbaRuntimeError(3251,"Domain expression function is unsupported");
        }
    }
    if(depth) throw VbaRuntimeError(3251,"Unbalanced domain expression");
    return value;
}


QString accessScalarDomainExpression(const QString& expression,bool deterministicOnly) {
    return validatedScalarDomainExpression(expression,deterministicOnly,false);
}
QString accessVisualQueryScalarExpression(const QString& expression) {
    return validatedScalarDomainExpression(expression,true,true);
}

QString editableAccessQueryTable(QSqlDatabase db,const QString& source,QString* filter,QVector<QPair<int,Qt::SortOrder>>* sort,QVector<AccessQueryColumn>* projection,const QMap<QString,QVariant>* formParameters) {
    // Match native SQLite identifier rules; full Jet identifier folding is not
    // inferred from Qt's broader Unicode case-insensitive comparison.
    const auto nativeName=[](QString text) {for(auto& ch:text) if(ch>=QChar('A') && ch<=QChar('Z')) ch=QChar(ch.unicode()+('a'-'A'));return text;};
    const auto plan=compileAccessQuery(source);
    QMap<QString,QVariant> formBindings;QMap<QString,QString> parameterKinds;
    if(!plan.parameters.isEmpty() && formParameters) {
        auto bindingPlan=plan;bindingPlan.parameters.clear();
        for(const auto& parameter:plan.parameters) {
            const bool integral=QSet<QString>{"long","integer","short","byte"}.contains(parameter.type);
            const bool textual=QSet<QString>{"text","varchar","char"}.contains(parameter.type);
            const bool logical=QSet<QString>{"boolean","yesno"}.contains(parameter.type);
            const bool date=QSet<QString>{"date","datetime"}.contains(parameter.type);
            const bool currency=parameter.type=="currency";
            if((!integral && !textual && !logical && !date && !currency) || !parameter.direct || parameter.likePattern || parameter.currencyTicks)
                throw VbaRuntimeError(3251,"Unsupported editable form parameter type");
            parameterKinds.insert(parameter.binding,integral?"integer":textual?"text":logical?"boolean":date?"date":"currency");
            // The generic binder's exact-tick flag is reserved for its own
            // proven projection grammar. Convert currency separately here;
            // only the physical predicate proof below can consume these ticks.
            if(currency) {
                const auto raw=formParameters->constFind(parameter.name.toCaseFolded());
                if(raw==formParameters->cend())throw VbaRuntimeError(3061,"DAO: required query parameter is unset");
                formBindings.insert(parameter.binding,raw->isNull()?QVariant{}:QVariant::fromValue(static_cast<qlonglong>(convertCurrency(qtFieldValue(*raw,{})).currencyUnits)));
            } else bindingPlan.parameters.append(parameter);
            if(textual) {
                const auto raw=formParameters->constFind(parameter.name.toCaseFolded());
                if(raw!=formParameters->cend() && !raw->isNull() && raw->metaType().id()!=QMetaType::QString)
                    throw VbaRuntimeError(13,"Editable text parameter requires text");
            }
        }
        formBindings.insert(bindAccessQueryParameters(bindingPlan,*formParameters));
        if(formBindings.size()!=plan.parameters.size())throw VbaRuntimeError(3251,"Editable form parameter binding is incomplete");
    }
    auto tokens=tokenize(plan.sql,true);
    if(!tokens.isEmpty() && symbol(tokens.last(),";")) tokens.removeLast();
    const auto word=[&](qsizetype at,const char* value) {return at<tokens.size() && tokens[at].kind==Token::Word && tokens[at].value.compare(QLatin1String(value),Qt::CaseInsensitive)==0;};
    const auto name=[&](qsizetype at) {return at<tokens.size() && (tokens[at].kind==Token::Word || tokens[at].kind==Token::Identifier);};
    if((!plan.parameters.isEmpty() && !formParameters) || !plan.makeTable.isEmpty() || plan.topLimit || plan.hiddenRank || tokens.size()<4 || !word(0,"SELECT"))
        throw VbaRuntimeError(3251,"Editable query requires a complete projection from one keyed table");
    const QSet<QString> clauses{"WHERE","ORDER","JOIN","INNER","LEFT","RIGHT","FULL","CROSS","GROUP","HAVING","UNION","INTERSECT","EXCEPT","LIMIT","OFFSET","WITH","RETURNING","SELECT","FROM","AS","ON","DISTINCT","DISTINCTROW","ALL","TOP"};
    struct ProjectedField {QString qualifier,name,alias;};QVector<ProjectedField> selected;
    qsizetype cursor=1;QString projectionQualifier;bool allColumns=false;
    if(name(cursor) && cursor+2<tokens.size() && symbol(tokens[cursor+1],".") && symbol(tokens[cursor+2],"*")) {projectionQualifier=tokens[cursor].value;cursor+=3;allColumns=true;}
    else if(symbol(tokens[cursor],"*")) {++cursor;allColumns=true;}
    else {
        if(!projection || word(cursor,"DISTINCT") || word(cursor,"DISTINCTROW") || word(cursor,"ALL")) throw VbaRuntimeError(3251,"Editable field projection requires an explicit mapping");
        do {
            if(!name(cursor)) throw VbaRuntimeError(3251,"Editable projection requires physical fields");
            ProjectedField field;field.name=tokens[cursor++].value;
            if(cursor<tokens.size() && symbol(tokens[cursor],".")) {field.qualifier=field.name;if(!name(++cursor)) throw VbaRuntimeError(3251,"Editable projected field is unavailable");field.name=tokens[cursor++].value;}
            if(word(cursor,"AS")) {++cursor;if(!name(cursor) || (tokens[cursor].kind==Token::Word && clauses.contains(tokens[cursor].value.toUpper()))) throw VbaRuntimeError(3251,"Editable field alias is missing or reserved");field.alias=tokens[cursor++].value;if(field.alias.isEmpty()) throw VbaRuntimeError(3251,"Editable field alias is empty");}
            else if(name(cursor) && !(tokens[cursor].kind==Token::Word && clauses.contains(tokens[cursor].value.toUpper()))) field.alias=tokens[cursor++].value;
            selected.push_back(std::move(field));if(selected.size()>2000) throw VbaRuntimeError(3251,"Editable projection is too wide");
            if(cursor>=tokens.size() || !symbol(tokens[cursor],",")) break;++cursor;
        } while(cursor<tokens.size());
    }
    if(!word(cursor++,"FROM") || !name(cursor)) throw VbaRuntimeError(3251,"Editable query requires a physical source table");
    const auto requested=tokens[cursor++].value;QString alias;
    if(word(cursor,"AS")) {++cursor;if(!name(cursor) || (tokens[cursor].kind==Token::Word && clauses.contains(tokens[cursor].value.toUpper()))) throw VbaRuntimeError(3251,"Editable table alias is missing or reserved");alias=tokens[cursor++].value;}
    else if(name(cursor) && !(tokens[cursor].kind==Token::Word && clauses.contains(tokens[cursor].value.toUpper()))) alias=tokens[cursor++].value;
    const auto qualifier=alias.isEmpty() ? requested : alias;
    if(!projectionQualifier.isEmpty() && projectionQualifier.compare(qualifier,Qt::CaseInsensitive)!=0)
        throw VbaRuntimeError(3251,"Editable projection qualifier does not identify its source");
    QVector<Token> predicateTokens;
    if(word(cursor,"WHERE")) {
        const auto begin=++cursor;int depth=0;
        for(;cursor<tokens.size();++cursor) {
            if(symbol(tokens[cursor],"(")) ++depth;
            else if(symbol(tokens[cursor],")")) --depth;
            else if(depth==0 && word(cursor,"ORDER")) break;
        }
        predicateTokens=tokens.mid(begin,cursor-begin);
        if(predicateTokens.isEmpty()) throw VbaRuntimeError(3251,"Editable WHERE predicate is empty");
        const QSet<QString> forbidden{"SELECT","FROM","JOIN","GROUP","HAVING","ORDER","LIMIT","OFFSET","UNION","INTERSECT","EXCEPT","WITH","RETURNING"};
        for(qsizetype i=0;i<predicateTokens.size();++i) {
            const auto& token=predicateTokens[i];
            if(symbol(token,";") || (token.kind==Token::Word && forbidden.contains(token.value.toUpper())))
                throw VbaRuntimeError(3251,"Editable query subqueries and additional clauses are not implemented");
            if((token.kind==Token::Word || token.kind==Token::Identifier) && i+1<predicateTokens.size() && symbol(predicateTokens[i+1],"(")
                && !(token.kind==Token::Word && QSet<QString>{"IN","NOT","AND","OR"}.contains(token.value.toUpper())))
                throw VbaRuntimeError(3251,"Editable query predicate functions are not implemented");
        }
    }
    struct SortField {QString name;Qt::SortOrder direction;bool qualified;};QVector<SortField> orderedFields;
    if(cursor<tokens.size()) {
        if(!word(cursor++,"ORDER") || !word(cursor++,"BY")) throw VbaRuntimeError(3251,"Editable source sorting requires physical fields");
        do {
            if(!name(cursor)) throw VbaRuntimeError(3251,"Editable sort field is missing");
            QString field=tokens[cursor++].value;Qt::SortOrder direction=Qt::AscendingOrder;bool qualified=false;
            if(cursor<tokens.size() && symbol(tokens[cursor],".")) {
                if(field.compare(qualifier,Qt::CaseInsensitive)!=0 || !name(++cursor)) throw VbaRuntimeError(3251,"Editable sort qualifier is unsupported");
                field=tokens[cursor++].value;qualified=true;
            }
            if(word(cursor,"DESC")) {direction=Qt::DescendingOrder;++cursor;}
            else if(word(cursor,"ASC")) ++cursor;
            if(orderedFields.size()>=10) throw VbaRuntimeError(3251,"Editable source supports at most ten sort fields");
            orderedFields.push_back({field,direction,qualified});
            if(cursor==tokens.size()) break;
            if(!symbol(tokens[cursor++],",") || cursor==tokens.size()) throw VbaRuntimeError(3251,"Editable source sort expressions are unsupported");
        } while(cursor<tokens.size());
    }
    if(db.driverName()!="QSQLITE" || requested.startsWith("_la_",Qt::CaseInsensitive) || requested.startsWith("sqlite_",Qt::CaseInsensitive))
        throw VbaRuntimeError(3251,"Editable query target is not a supported user table");
    QSqlQuery metadata(db);
    if(!metadata.prepare("SELECT 1 FROM temp.sqlite_schema WHERE name=? COLLATE NOCASE")) throw VbaRuntimeError(3146,"Editable target metadata unavailable");
    metadata.addBindValue(requested); if(!metadata.exec()) throw VbaRuntimeError(3146,"Editable target metadata unavailable");
    if(metadata.next()) throw VbaRuntimeError(3251,"Shadowed editable query targets are not implemented");
    if(!metadata.prepare("SELECT name FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE")) throw VbaRuntimeError(3146,"Editable target metadata unavailable");
    metadata.addBindValue(requested); if(!metadata.exec()) throw VbaRuntimeError(3146,"Editable target metadata unavailable");
    if(!metadata.next()) throw VbaRuntimeError(3251,"Editable query requires a physical main table");
    const auto table=metadata.value(0).toString(); metadata.finish();
    try {if(aceAttachmentTableArchive(db,table)) throw VbaRuntimeError(3251,"ACE attachment snapshot is read-only");}
    catch(const VbaRuntimeError&) {throw;}catch(const std::exception&) {throw VbaRuntimeError(3251,"ACE snapshot protection could not be verified");}
    if(db.primaryIndex(table).count()==0) throw VbaRuntimeError(3251,"Editable query requires a real primary key");
    if(!metadata.exec("PRAGMA main.table_xinfo("+identifier(table)+")")) throw VbaRuntimeError(3146,"Editable target columns unavailable");
    int columns=0,primaryColumns=0;
    bool nullablePrimary=false,integerPrimary=false;
    while(metadata.next()) {
        if(metadata.value(5).toInt()>0) {
            ++primaryColumns;
            nullablePrimary|=!metadata.value(3).toBool();
            integerPrimary=metadata.value(2).toString().trimmed().compare("INTEGER",Qt::CaseInsensitive)==0;
        }
        if(metadata.value(6).toInt()!=0) throw VbaRuntimeError(3251,"Editable queries over hidden/generated columns are not implemented");
        ++columns;
    }
    if(metadata.lastError().isValid()) throw VbaRuntimeError(3146,"Editable target columns could not be fully read");
    if(columns!=db.record(table).count()) throw VbaRuntimeError(3251,"Editable query projection does not match its table model");
    if(nullablePrimary) {
        // Ordinary SQLite PRIMARY KEY columns can contain duplicate NULLs.
        // Only a genuine INTEGER rowid alias is implicitly non-null here;
        // DESC/non-alias and composite keys have a separate primary-key index.
        if(primaryColumns!=1 || !integerPrimary) throw VbaRuntimeError(3251,"Editable query requires a non-null primary key");
        if(!metadata.exec("PRAGMA main.index_list("+identifier(table)+")")) throw VbaRuntimeError(3146,"Editable primary-key metadata unavailable");
        while(metadata.next()) if(metadata.value(3).toString()=="pk") throw VbaRuntimeError(3251,"Nullable indexed primary keys are not editable query targets");
        if(metadata.lastError().isValid()) throw VbaRuntimeError(3146,"Editable primary-key metadata could not be fully read");
    }

    const auto schema=db.record(table);QSet<QString> schemaNames;for(int i=0;i<schema.count();++i) {const auto key=schema.fieldName(i).toCaseFolded();if(schemaNames.contains(key)) throw VbaRuntimeError(3251,"Ambiguous native field metadata is not editable");schemaNames.insert(key);}
    QVector<AccessQueryColumn> mapped;QMap<QString,int> outputFields;QSet<int> projectedColumns;
    if(allColumns) {for(int i=0;i<schema.count();++i) mapped.push_back({i,{}});}
    else for(const auto& field:selected) {
        if(!field.qualifier.isEmpty() && field.qualifier.compare(qualifier,Qt::CaseInsensitive)!=0) throw VbaRuntimeError(3251,"Editable field qualifier is unavailable");
        int column=-1;for(int i=0;i<schema.count();++i) if(nativeName(schema.fieldName(i))==nativeName(field.name)) column=i;
        const auto output=nativeName(field.alias.isEmpty() ? field.name : field.alias);
        if(column<0 || projectedColumns.contains(column) || outputFields.contains(output)) throw VbaRuntimeError(3251,"Editable fields must resolve uniquely");
        projectedColumns.insert(column);outputFields.insert(output,column);const auto caption=field.alias==schema.fieldName(column) ? QString{} : field.alias;mapped.push_back({column,caption});
    }
    QSet<QString> visibleNames;
    for(const auto& field:mapped) {const auto output=(field.alias.isEmpty() ? schema.fieldName(field.column) : field.alias).toCaseFolded();if(visibleNames.contains(output)) throw VbaRuntimeError(3251,"Editable output fields are ambiguous for native lookup");visibleNames.insert(output);}
    QVector<QPair<int,Qt::SortOrder>> ordering;QSet<int> orderedColumns;
    for(const auto& field:orderedFields) {
        int column=field.qualified ? -1 : outputFields.value(nativeName(field.name),-1);
        if(column<0) for(int i=0;i<schema.count();++i) if(nativeName(schema.fieldName(i))==nativeName(field.name)) column=i;
        if(column<0 || orderedColumns.contains(column)) throw VbaRuntimeError(3251,"Editable sort field is unavailable or repeated");
        orderedColumns.insert(column);ordering.push_back({column,field.direction});
    }
    for(qsizetype i=0;i+1<predicateTokens.size();++i) if((predicateTokens[i].kind==Token::Word || predicateTokens[i].kind==Token::Identifier) && symbol(predicateTokens[i+1],".")) {
        if(predicateTokens[i].value.compare(qualifier,Qt::CaseInsensitive)!=0 || i+2>=predicateTokens.size()
            || (predicateTokens[i+2].kind!=Token::Word && predicateTokens[i+2].kind!=Token::Identifier)) throw VbaRuntimeError(3251,"Editable predicate qualifier is unsupported");
        bool known=false;for(int field=0;field<schema.count();++field) known|=schema.fieldName(field).compare(predicateTokens[i+2].value,Qt::CaseInsensitive)==0;
        if(!known) throw VbaRuntimeError(3251,"Editable qualified predicate field is unavailable");
        predicateTokens[i].value=table;predicateTokens[i].kind=Token::Identifier;i+=2;
    }
    if(!formBindings.isEmpty()) {
        // Only logical combinations of direct type-proven field comparisons may use the
        // form-local parameter adapter. Do not interpret a parameter as
        // an identifier, function, Currency/Date unit, or arbitrary SQL.
        const auto strip=[](QVector<Token> value) {
            for(;;) {
                if(value.size()<2 || !symbol(value.front(),"(") || !symbol(value.back(),")")) return value;
                int depth=0;bool wraps=true;
                for(int i=0;i<value.size();++i) {
                    if(symbol(value[i],"("))++depth;
                    else if(symbol(value[i],")"))--depth;
                    if(depth==0 && i!=value.size()-1){wraps=false;break;}
                    if(depth<0)throw VbaRuntimeError(3251,"Unbalanced editable form predicate");
                }
                if(!wraps || depth) return value;
                value=value.mid(1,value.size()-2);
            }
        };
        const auto types=sqliteColumnTypes(db,table);QSet<QString> seen;
        const auto field=[&](QVector<Token> part,const QString& binding,const QString& op,QString& matchedType) {
            part=strip(part);
            const auto isName=[](const Token& token){return token.kind==Token::Word || token.kind==Token::Identifier;};
            QString requestedField;
            if(part.size()==1 && isName(part[0]))requestedField=part[0].value;
            else if(part.size()==3 && isName(part[0]) && symbol(part[1],".") && isName(part[2]) && nativeName(part[0].value)==nativeName(table))requestedField=part[2].value;
            else return false;
            for(int i=0;i<schema.count();++i) if(nativeName(schema.fieldName(i))==nativeName(requestedField)) {
                const auto type=types.value(schema.fieldName(i).toCaseFolded()).trimmed().toUpper();matchedType=type;
                if(parameterKinds.value(binding)=="currency") return QSet<QString>{"CURRENCY_TICKS","CURRENCY_REAL"}.contains(type);
                if(parameterKinds.value(binding)=="integer") return QSet<QString>{"INTEGER","INT","INTEGER1","INTEGER2","INTEGER4","BIGINT"}.contains(type);
                if(parameterKinds.value(binding)=="date") return QSet<QString>{"DATE","DATETIME"}.contains(type);
                if(parameterKinds.value(binding)=="boolean") return QSet<QString>{"BOOL","BOOLEAN","BIT"}.contains(type) && QSet<QString>{"=","<>","!="}.contains(op);
                static const QRegularExpression textShape("^(TEXT|(?:VAR)?CHAR(?:\\s*\\(\\s*[0-9]+\\s*\\))?)$");
                return parameterKinds.value(binding)=="text" && QSet<QString>{"=","<>","!="}.contains(op) && textShape.match(type).hasMatch();
            }
            return false;
        };
        const auto parameter=[&](QVector<Token> part) {
            part=strip(part);
            if(part.size()==1 && part[0].kind==Token::Other && formBindings.contains(part[0].value))return part[0].value;
            return QString{};
        };
        if(predicateTokens.size()>4096)throw VbaRuntimeError(3251,"Editable parameter predicate exceeds the checked size");
        int nodes=0;
        std::function<QVector<Token>(QVector<Token>,int)> prove;
        prove=[&](QVector<Token> term,int level)->QVector<Token> {
            if(level>64 || ++nodes>256)throw VbaRuntimeError(3251,"Editable parameter predicate exceeds the checked nesting");
            term=strip(std::move(term));
            if(term.isEmpty())throw VbaRuntimeError(3251,"Empty editable parameter predicate");
            const auto isWord=[](const Token& token,const QString& word){return token.kind==Token::Word && token.value.compare(word,Qt::CaseInsensitive)==0;};
            // Split OR before AND, then prefix NOT, preserving comparison
            // precedence and NULL semantics in the rendered physical SQL.
            for(const QString op:{QString("OR"),QString("AND")}) {
                int depth=0,begin=0;QVector<QVector<Token>> pieces;
                for(int i=0;i<term.size();++i) {
                    if(symbol(term[i],"("))++depth;
                    else if(symbol(term[i],")"))--depth;
                    else if(!depth && isWord(term[i],op)) {pieces.append(term.mid(begin,i-begin));begin=i+1;}
                    if(depth<0)throw VbaRuntimeError(3251,"Unbalanced editable form predicate");
                }
                if(depth)throw VbaRuntimeError(3251,"Unbalanced editable form predicate");
                if(!pieces.isEmpty()) {
                    pieces.append(term.mid(begin));QVector<Token> result{{Token::Other,"("}};
                    for(int i=0;i<pieces.size();++i) {if(i)result.append({Token::Word,op});result+=prove(pieces[i],level+1);}
                    result.append({Token::Other,")"});return result;
                }
            }
            if(isWord(term.front(),"NOT")) {
                QVector<Token> result{{Token::Other,"("},{Token::Word,"NOT"}};
                result+=prove(term.mid(1),level+1);result.append({Token::Other,")"});return result;
            }
            QVector<Token> checkedPredicate;
            int comparison=-1,depth=0;
            for(int i=0;i<term.size();++i) {
                if(symbol(term[i],"("))++depth;
                else if(symbol(term[i],")"))--depth;
                else if(!depth && term[i].kind==Token::Other && QSet<QString>{"=","<>","!=","<",">","<=",">="}.contains(term[i].value)) {
                    if(comparison!=-1)throw VbaRuntimeError(3251,"Ambiguous editable form comparison");
                    comparison=i;
                }
            }
            if(comparison<=0 || comparison>=term.size()-1)throw VbaRuntimeError(3251,"Editable parameter form requires a direct field comparison");
            const auto left=term.mid(0,comparison),right=term.mid(comparison+1);
            const auto a=parameter(left),b=parameter(right);
            QString binding,matchedType;
            const bool parameterLeft=!a.isEmpty();
            if(parameterLeft && b.isEmpty() && field(right,a,term[comparison].value,matchedType))binding=a;
            else if(!parameterLeft && !b.isEmpty() && field(left,b,term[comparison].value,matchedType))binding=b;
            else throw VbaRuntimeError(3251,"Editable parameter must compare to a matching physical field and supported operator");
            seen.insert(binding);
            checkedPredicate.append({Token::Other,"("});
            const auto kind=parameterKinds.value(binding);
            if(kind=="date" || kind=="boolean" || kind=="currency") {
                // Equality/order of a native Date or Boolean must decode
                // the physical value (e.g. True stored as either 1 or -1),
                // not compare the underlying SQLite representation.
                static const QMap<QString,QString> operations{{"=","equal"},{"<>","not_equal"},{"!=","not_equal"},{"<","less"},{"<=","less_equal"},{">","greater"},{">=","greater_equal"}};
                const auto function=QString("linaccess_jet_")+(kind=="date"?"date_":kind=="boolean"?"bool_":"currency_bound_")+operations.value(term[comparison].value);
                checkedPredicate.append({Token::Word,function});checkedPredicate.append({Token::Other,"("});
                const auto descriptor=kind=="date"?QString("DATETIME,DATETIME"):kind=="boolean"?QString("BOOLEAN,BOOLEAN"):
                    parameterLeft?"CURRENCY_TICKS,"+matchedType:matchedType+",CURRENCY_TICKS";
                checkedPredicate.append({Token::String,descriptor});
                checkedPredicate.append({Token::Other,","});checkedPredicate+=left;
                checkedPredicate.append({Token::Other,","});checkedPredicate+=right;checkedPredicate.append({Token::Other,")"});
            } else checkedPredicate+=term;
            checkedPredicate.append({Token::Other,")"});return checkedPredicate;
        };
        auto checkedPredicate=prove(predicateTokens,0);
        if(seen.size()!=formBindings.size())throw VbaRuntimeError(3251,"Every editable form parameter must be used in a checked predicate");
        predicateTokens=std::move(checkedPredicate);
        installJetSqlFunctions(db);
        for(auto& token:predicateTokens) if(token.kind==Token::Other && formBindings.contains(token.value)) {
            const auto bound=formBindings.value(token.value);
            if(bound.isNull())token={Token::Word,"NULL"};
            else if(parameterKinds.value(token.value)=="text" || parameterKinds.value(token.value)=="date") {
                const auto value=bound.toString();
                if(value.contains(QChar::Null) || value.size()>32768)throw VbaRuntimeError(3251,"Editable text parameter exceeds the checked literal boundary");
                // renderJetTokens quotes this token as a single string,
                // including doubled apostrophes; never concatenate raw text.
                token={Token::String,value};
            } else if(parameterKinds.value(token.value)=="currency") {
                if(bound.metaType().id()!=QMetaType::LongLong)throw VbaRuntimeError(3251,"Editable Currency parameter lacks exact signed tick binding");
                token={Token::Other,QString::number(bound.toLongLong())};
            } else {
                bool exact=false;const auto value=bound.toLongLong(&exact);
                if(parameterKinds.value(token.value)=="boolean" && (!exact || (value!=0 && value!=-1)))throw VbaRuntimeError(13,"Editable Boolean parameter invalid");
                if(!exact || value<std::numeric_limits<qint32>::min() || value>std::numeric_limits<qint32>::max())throw VbaRuntimeError(6,"Editable integer parameter overflow");
                token={Token::Other,QString::number(value)};
            }
        }
    }
    const auto databaseHandle=db.driver()->handle();
    if(!databaseHandle.isValid() || QByteArray(databaseHandle.typeName())!="sqlite3*") throw VbaRuntimeError(3251,"Editable physical predicate connection unavailable");
    auto* connection=*static_cast<sqlite3* const*>(databaseHandle.constData());int previousDqs=0;
    if(!connection || sqlite3_db_config(connection,SQLITE_DBCONFIG_DQS_DML,-1,&previousDqs)!=SQLITE_OK || sqlite3_db_config(connection,SQLITE_DBCONFIG_DQS_DML,0,nullptr)!=SQLITE_OK)
        throw VbaRuntimeError(3251,"Strict editable predicate preparation unavailable");
    const auto restoreDqs=qScopeGuard([&] {sqlite3_db_config(connection,SQLITE_DBCONFIG_DQS_DML,previousDqs,nullptr);});
    QSqlQuery physicalPredicate(db);
    if(!physicalPredicate.prepare("SELECT 1 FROM main."+identifier(table)+(predicateTokens.isEmpty() ? QString{} : " WHERE ("+renderJetTokens(predicateTokens)+")")))
        throw VbaRuntimeError(3251,"Editable WHERE must resolve against physical source fields");
    QSqlQuery syntax(db);if(!syntax.prepare(plan.sql)) throw VbaRuntimeError(3251,"Editable query must resolve as the checked physical projection");
    if(filter) *filter=renderJetTokens(predicateTokens);
    if(sort) *sort=ordering;
    if(projection) *projection=mapped;
    return table;
}
// Separate physical target proof for DAO and explicitly authored normal
// form edits. The ordinary single-table datasheet editor is unchanged.
QString editableAccessJoinedQueryTable(QSqlDatabase db,const QString& source,QString* filter,QVector<QPair<int,Qt::SortOrder>>* sort,QVector<AccessQueryColumn>* projection,const QMap<QString,QVariant>* parameters) {
    if(!filter||!sort||!projection)throw VbaRuntimeError(3251,"Joined query requires an explicit physical mapping");
    const auto plan=compileAccessQuery(source);
    if((!plan.parameters.isEmpty()&&!parameters)||!plan.makeTable.isEmpty()||plan.topLimit||plan.topPercent||plan.hiddenRank||plan.deferredDistinctRow)
        throw VbaRuntimeError(3251,"Joined query source shape unsupported");
    QVector<qsizetype> offsets;auto tokens=tokenize(source,false,false,&offsets);normalizeRelationNames(tokens);auto bodyEnd=source.size();
    if(!tokens.isEmpty()&&symbol(tokens.last(),";")){bodyEnd=offsets.last();tokens.removeLast();offsets.removeLast();}
    if(offsets.size()!=tokens.size())throw VbaRuntimeError(3251,"Joined source token identity unavailable");
    if(tokens.size()>4096)throw VbaRuntimeError(3251,"Joined query proof exceeds its native bound");
    qsizetype at=0;
    const auto fold=[](QString value){for(auto& ch:value)if(ch>=QChar('A')&&ch<=QChar('Z'))ch=QChar(ch.unicode()+('a'-'A'));return value;};
    const auto word=[&](const char* value){return at<tokens.size()&&tokens[at].kind==Token::Word&&tokens[at].value.compare(QLatin1String(value),Qt::CaseInsensitive)==0;};
    const auto punct=[&](const char* value){return at<tokens.size()&&symbol(tokens[at],value);};
    const auto take=[&](const char* value){if(!word(value))throw VbaRuntimeError(3251,"Joined query grammar unsupported");++at;};
    const auto takePunct=[&](const char* value){if(!punct(value))throw VbaRuntimeError(3251,"Joined query qualifier or expression unsupported");++at;};
    const auto name=[&](){if(at>=tokens.size()||(tokens[at].kind!=Token::Word&&tokens[at].kind!=Token::Identifier))throw VbaRuntimeError(3251,"Joined query identifier unavailable");const auto value=tokens[at++].value;if(value.isEmpty()||value.contains(']')||value.contains(QChar::Null)||value.contains('\n')||value.contains('\r'))throw VbaRuntimeError(3251,"Joined query identifier unsupported");return value;};
    const auto bracket=[](const QString& value){return '['+value+']';};
    struct Field{QString relation,column,alias;bool star{};};
    const auto field=[&](bool allowStar){Field result;result.relation=name();takePunct(".");if(allowStar&&punct("*")){++at;result.star=true;}else result.column=name();return result;};
    QString preamble;
    if(word("PARAMETERS")) {
        if(plan.parameters.isEmpty())throw VbaRuntimeError(3251,"Joined parameter declarations unavailable");
        while(at<tokens.size()&&!punct(";"))++at;takePunct(";");if(!word("SELECT"))throw VbaRuntimeError(3251,"Joined parameter source unavailable");
        preamble=source.left(offsets[at]);
    } else if(!plan.parameters.isEmpty())throw VbaRuntimeError(3251,"Joined bound parameters require declared source");
    take("SELECT");QVector<Field> fields;
    do {
        if(fields.size()>=2000)throw VbaRuntimeError(3251,"Joined query projection exceeds native bound");
        auto item=field(true);if(word("AS")){if(item.star)throw VbaRuntimeError(3251,"Joined star alias unavailable");++at;item.alias=name();}fields.append(item);
        if(!punct(","))break;if(item.star)throw VbaRuntimeError(3251,"Joined star requires a single target projection");++at;
    }while(at<tokens.size());
    if(fields.isEmpty()||(fields.size()>1&&fields.last().star))throw VbaRuntimeError(3251,"Joined projection is unavailable");
    const auto targetQualifier=fields.first().relation;for(const auto& item:fields)if(fold(item.relation)!=fold(targetQualifier))throw VbaRuntimeError(3251,"Joined projection must select only one qualified target table");
    take("FROM");int sourceDepth=0;while(punct("(")){++at;if(++sourceDepth>8)throw VbaRuntimeError(3251,"Joined source nesting unsupported");}
    struct Relation{QString table,alias;QString qualifier()const{return alias.isEmpty()?table:alias;}};
    const auto relation=[&](){Relation result;result.table=name();if(word("AS")){++at;result.alias=name();}return result;};
    const auto left=relation();take("INNER");take("JOIN");const auto right=relation();
    if(fold(left.table)==fold(right.table)||fold(left.qualifier())==fold(right.qualifier()))throw VbaRuntimeError(3251,"Self or ambiguous joined projection unsupported");
    const bool targetLeft=fold(targetQualifier)==fold(left.qualifier());if(!targetLeft&&fold(targetQualifier)!=fold(right.qualifier()))throw VbaRuntimeError(3251,"Joined target qualifier unavailable");
    const auto targetRelation=targetLeft?left:right,lookupRelation=targetLeft?right:left;
    take("ON");int conditionDepth=0;while(punct("(")){++at;if(++conditionDepth>8)throw VbaRuntimeError(3251,"Joined condition nesting unsupported");}
    const auto a=field(false);takePunct("=");const auto b=field(false);
    while(conditionDepth>0){takePunct(")");--conditionDepth;}while(sourceDepth>0){takePunct(")");--sourceDepth;}
    const bool direct=fold(a.relation)==fold(targetRelation.qualifier())&&fold(b.relation)==fold(lookupRelation.qualifier());
    if(!direct&&!(fold(b.relation)==fold(targetRelation.qualifier())&&fold(a.relation)==fold(lookupRelation.qualifier())))throw VbaRuntimeError(3251,"Joined condition must compare the two qualified fields");
    const auto targetKey=direct?a.column:b.column,lookupKey=direct?b.column:a.column;
    QStringList projected;for(const auto& item:fields)projected.append(bracket(targetRelation.qualifier())+"."+(item.star?QString("*"):bracket(item.column))+(item.alias.isEmpty()?QString{}:" AS "+bracket(item.alias)));
    QString single="SELECT "+projected.join(',')+" FROM "+bracket(targetRelation.table)+(targetRelation.alias.isEmpty()?QString{}:" AS "+bracket(targetRelation.alias));
    QString lookupSelect="SELECT * FROM "+bracket(lookupRelation.table)+(lookupRelation.alias.isEmpty()?QString{}:" AS "+bracket(lookupRelation.alias));
    struct LiteralField {QString name;bool lookup{},text{};};QVector<LiteralField> literalFields;
    QStringList targetWhere,lookupWhere;QString targetPreamble,lookupPreamble;bool hasWhere=false,targetParameters=false,lookupParameters=false;
    const auto rawClause=[&](qsizetype begin,qsizetype finish){
        if(finish<=begin||begin>=offsets.size())throw VbaRuntimeError(3251,"Joined WHERE missing predicate");
        const auto end=finish<offsets.size()?offsets[finish]:bodyEnd;if(end<=offsets[begin])throw VbaRuntimeError(3251,"Joined WHERE source identity unavailable");
        return source.mid(offsets[begin],end-offsets[begin])+"\n";
    };
    if(word("WHERE")) {
        ++at;const auto begin=at;hasWhere=true;
        if(plan.parameters.isEmpty()) {
            // Conjunctions split exactly into outer target criteria and inner
            // lookup criteria. OR across either source is still unproven.
            do {
                const auto atom=at;const auto item=field(false);const bool onLookup=fold(item.relation)==fold(lookupRelation.qualifier());
                if(!onLookup&&fold(item.relation)!=fold(targetRelation.qualifier()))throw VbaRuntimeError(3251,"Joined WHERE requires a qualified source field");
                if(at>=tokens.size()||tokens[at].kind!=Token::Other||!QSet<QString>{"=","<>","<",">","<=",">="}.contains(tokens[at].value))throw VbaRuntimeError(3251,"Joined WHERE comparison unsupported");
                const auto op=tokens[at++].value;const bool textual=at<tokens.size()&&tokens[at].kind==Token::String&&!tokens[at].dateLiteral;
                if(textual){if(op!="="&&op!="<>")throw VbaRuntimeError(3251,"Joined text literal requires direct equality or inequality");++at;}
                else {
                    QString literal;if(punct("+")||punct("-"))literal=tokens[at++].value;
                    static const QRegularExpression digits("^[0-9]+$");if(at>=tokens.size()||tokens[at].kind!=Token::Other||!digits.match(tokens[at].value).hasMatch())throw VbaRuntimeError(3251,"Joined WHERE requires a signed Long or text literal");literal+=tokens[at++].value;
                    bool valid=false;const auto value=literal.toLongLong(&valid);if(!valid||value<std::numeric_limits<qint32>::min()||value>std::numeric_limits<qint32>::max())throw VbaRuntimeError(3251,"Joined WHERE literal exceeds Long range");
                }
                literalFields.append({item.column,onLookup,textual});(onLookup?lookupWhere:targetWhere).append(rawClause(atom,at));
                if(!word("AND"))break;++at;if(at>=tokens.size()||word("ORDER"))throw VbaRuntimeError(3251,"Joined WHERE missing conjunct");
            }while(at<tokens.size());
        } else {
            int depth=0;QSet<QString> relations;
            for(;at<tokens.size();++at){
                if(punct("("))++depth;else if(punct(")")){if(--depth<0)throw VbaRuntimeError(3251,"Joined WHERE parentheses invalid");}else if(depth==0&&word("ORDER"))break;
                if(at+2<tokens.size()&&(tokens[at].kind==Token::Word||tokens[at].kind==Token::Identifier)&&symbol(tokens[at+1],".")&&(tokens[at+2].kind==Token::Word||tokens[at+2].kind==Token::Identifier))relations.insert(fold(tokens[at].value));
            }
            if(depth||relations.isEmpty()||relations.size()>2)throw VbaRuntimeError(3251,"Joined parameter predicate requires qualified sources");
            if(relations.size()==1) {
                targetParameters=relations.contains(fold(targetRelation.qualifier()));lookupParameters=relations.contains(fold(lookupRelation.qualifier()));
                if(!targetParameters&&!lookupParameters)throw VbaRuntimeError(3251,"Joined parameter source is unavailable");
                (lookupParameters?lookupWhere:targetWhere).append(rawClause(begin,at));
                if(targetParameters)targetPreamble=preamble;else lookupPreamble=preamble;
            } else {
                // A conjunction of direct qualified field/parameter
                // comparisons can be partitioned without changing the
                // original INNER JOIN's truth/NULL semantics. Prove each
                // side separately using only its actual declared parameters.
                const auto end=at;at=begin;QSet<QString> targetNames,lookupNames;
                while(at<end) {
                    const auto atom=at;const auto item=field(false);const bool onLookup=fold(item.relation)==fold(lookupRelation.qualifier());
                    if(!onLookup&&fold(item.relation)!=fold(targetRelation.qualifier()))throw VbaRuntimeError(3251,"Joined parameter qualifier unavailable");
                    if(at>=end||tokens[at].kind!=Token::Other||!QSet<QString>{"=","<>","!=","<",">","<=",">="}.contains(tokens[at].value))throw VbaRuntimeError(3251,"Joined parameter comparison unsupported");
                    ++at;if(at>=end)throw VbaRuntimeError(3251,"Joined parameter operand missing");
                    const auto requested=name();const auto declared=std::find_if(plan.parameters.cbegin(),plan.parameters.cend(),[&](const auto& p){return fold(p.name)==fold(requested);});
                    if(declared==plan.parameters.cend()||!declared->direct||declared->likePattern||declared->currencyTicks)throw VbaRuntimeError(3251,"Joined parameter declaration is not proven");
                    (onLookup?lookupNames:targetNames).insert(fold(declared->name));
                    (onLookup?lookupWhere:targetWhere).append(rawClause(atom,at));
                    if(at==end)break;
                    take("AND");if(at>=end)throw VbaRuntimeError(3251,"Joined parameter conjunct missing");
                }
                QSet<QString> all=targetNames;all.unite(lookupNames);
                if(targetNames.isEmpty()||lookupNames.isEmpty()||all.size()!=plan.parameters.size())throw VbaRuntimeError(3251,"Joined parameter partition is incomplete");
                const auto declaration=[&](const QSet<QString>& selected){
                    QStringList terms;
                    for(const auto& parameter:plan.parameters)if(selected.contains(fold(parameter.name))) {
                        // Only the declaration type understood by the
                        // existing physical binder can reach this adapter.
                        if(!QSet<QString>{"long","integer","short","byte","text","varchar","char","boolean","yesno","date","datetime","currency"}.contains(parameter.type)||parameter.name.contains(']')||parameter.name.contains(QChar::Null))throw VbaRuntimeError(3251,"Joined parameter declaration unsupported");
                        terms.append(bracket(parameter.name)+" "+parameter.type);
                    }
                    return "PARAMETERS "+terms.join(',')+";";
                };
                targetPreamble=declaration(targetNames);lookupPreamble=declaration(lookupNames);targetParameters=true;lookupParameters=true;
            }
        }
        if(at==begin||(!targetParameters&&!lookupParameters&&literalFields.isEmpty()))throw VbaRuntimeError(3251,"Joined WHERE missing predicate");
    } else if(!plan.parameters.isEmpty())throw VbaRuntimeError(3251,"Joined parameters require a qualified WHERE predicate");
    if(targetParameters)single=targetPreamble+single;if(lookupParameters)lookupSelect=lookupPreamble+lookupSelect;
    if(!targetWhere.isEmpty())single+=" WHERE "+targetWhere.join(" AND ");
    if(!lookupWhere.isEmpty())lookupSelect+=" WHERE "+lookupWhere.join(" AND ");
    if(word("ORDER")){
        ++at;take("BY");QStringList terms;
        do {const auto item=field(false);if(fold(item.relation)!=fold(targetRelation.qualifier()))throw VbaRuntimeError(3251,"Joined ordering must identify target fields");QString term=bracket(targetRelation.qualifier())+"."+bracket(item.column);if(word("ASC")||word("DESC"))term+=" "+tokens[at++].value.toUpper();terms.append(term);if(!punct(","))break;++at;}while(at<tokens.size());
        if(terms.isEmpty())throw VbaRuntimeError(3251,"Joined ordering unavailable");single+=" ORDER BY "+terms.join(',');
    }
    if(at!=tokens.size())throw VbaRuntimeError(3251,"Additional joined predicates or relations are not supported");
    QString base,lookupBase;QVector<QPair<int,Qt::SortOrder>> ordering;QVector<AccessQueryColumn> mapping;
    const auto target=editableAccessQueryTable(db,single,&base,&ordering,&mapping,targetParameters?parameters:nullptr);
    const auto lookup=editableAccessQueryTable(db,lookupSelect,&lookupBase,nullptr,nullptr,lookupParameters?parameters:nullptr);
    if((base.isEmpty()&&lookupBase.isEmpty())==hasWhere||fold(target)==fold(lookup)||mapping.isEmpty())throw VbaRuntimeError(3251,"Joined physical source proof unavailable");
    const auto primary=db.primaryIndex(lookup);const auto targetSchema=db.record(target),lookupSchema=db.record(lookup);
    if(primary.count()!=1||fold(primary.fieldName(0))!=fold(lookupKey))throw VbaRuntimeError(3251,"Joined lookup key must be its unique single-field primary key");
    QString targetField,lookupField;for(int i=0;i<targetSchema.count();++i)if(fold(targetSchema.fieldName(i))==fold(targetKey))targetField=targetSchema.fieldName(i);
    for(int i=0;i<lookupSchema.count();++i)if(fold(lookupSchema.fieldName(i))==fold(lookupKey))lookupField=lookupSchema.fieldName(i);
    const auto targetTypes=sqliteColumnTypes(db,target),lookupTypes=sqliteColumnTypes(db,lookup);
    const auto targetType=targetTypes.value(targetField.toCaseFolded()),lookupType=lookupTypes.value(lookupField.toCaseFolded());
    static const QSet<QString> integers{"INTEGER","INT","INTEGER1","INTEGER2","INTEGER4","BIGINT"};
    if(targetField.isEmpty()||lookupField.isEmpty()||targetType!=lookupType||!integers.contains(targetType))throw VbaRuntimeError(3251,"Joined keys require the same native integer type");
    static const QRegularExpression textShape("^(TEXT|(?:VAR)?CHAR(?:\\s*\\(\\s*[0-9]+\\s*\\))?)$");
    for(const auto& item:literalFields){
        const auto& schema=item.lookup?lookupSchema:targetSchema;const auto& types=item.lookup?lookupTypes:targetTypes;QString actual;
        for(int i=0;i<schema.count();++i)if(fold(schema.fieldName(i))==fold(item.name))actual=schema.fieldName(i);
        const auto type=types.value(actual.toCaseFolded());if(actual.isEmpty()||(item.text?!textShape.match(type).hasMatch():!integers.contains(type)))throw VbaRuntimeError(3251,"Joined literal predicate field type unsupported");
    }
    QStringList expectedNames;QVector<QString> expectedTypes;QVector<QPair<QString,QString>> expectedOrigins;
    for(const auto& item:mapping){const auto physical=targetSchema.fieldName(item.column);expectedNames.append(item.alias.isEmpty()?physical:item.alias);expectedTypes.append(targetTypes.value(physical.toCaseFolded()));expectedOrigins.append({target,physical});}
    QVector<QString> preparedTypes;QVector<QPair<QString,QString>> origins;
    if(accessQueryColumns(db,plan,&preparedTypes,&origins)!=expectedNames||preparedTypes!=expectedTypes||origins!=expectedOrigins)
        throw VbaRuntimeError(3251,"Joined query output identity unavailable or changed");
    // Names are distinct and independently resolved main tables, so the
    // lookup predicate's canonical qualifier remains valid in this scope.
    const auto membership="EXISTS(SELECT 1 FROM main."+identifier(lookup)+" WHERE "+identifier(lookup)+"."+identifier(lookupField)+" = "+identifier(target)+"."+identifier(targetField)+(lookupBase.isEmpty()?QString{}:" AND ("+lookupBase+")")+")";
    const auto predicate=base.isEmpty()?membership:"("+base+") AND ("+membership+")";
    QSqlQuery check(db);if(!check.prepare("SELECT 1 FROM main."+identifier(target)+" WHERE ("+predicate+")"))throw VbaRuntimeError(3251,"Joined current-row membership unavailable");
    *filter=predicate;*sort=ordering;*projection=mapping;return target;
}

QString checkedAccessNamedFilter(QSqlDatabase db,const QString& source,const QString& expectedTable) {
    // A named filter is not a new RecordSource. Accept an exact direct
    // SELECT [table].* FROM table WHERE ... with an independently checked
    // unshadowed physical projection. Do not feed translated SQLite
    // predicates back into the Jet compiler (LIKE/date/Currency can differ).
    if(source.isEmpty()||source.size()>32768||expectedTable.isEmpty())
        throw VbaRuntimeError(3251,"Named filter requires a bounded same-table selection");
    auto tokens=tokenize(source);normalizeRelationNames(tokens);
    if(!tokens.isEmpty()&&symbol(tokens.last(),";"))tokens.removeLast();
    if(tokens.size()<6||tokens.size()>4096)throw VbaRuntimeError(3251,"Named filter query shape is unsupported");
    const auto word=[&](qsizetype i,const char* value){return i<tokens.size()&&tokens[i].kind==Token::Word&&tokens[i].value.compare(value,Qt::CaseInsensitive)==0;};
    const auto name=[](const Token& token){return token.kind==Token::Word||token.kind==Token::Identifier;};
    const auto ascii=[](QString text){for(auto& ch:text)if(ch>=QChar('A')&&ch<=QChar('Z'))ch=QChar(ch.unicode()+32);return text;};
    if(!word(0,"SELECT"))throw VbaRuntimeError(3251,"Named filter must be a SELECT query");
    qsizetype i=1;QString qualifier;
    if(i+2<tokens.size()&&name(tokens[i])&&symbol(tokens[i+1],".")&&symbol(tokens[i+2],"*")){qualifier=tokens[i].value;i+=3;}
    else if(symbol(tokens[i],"*"))++i;
    else throw VbaRuntimeError(3251,"Named filter requires the full physical projection");
    if(!word(i++,"FROM")||i>=tokens.size()||!name(tokens[i]))throw VbaRuntimeError(3251,"Named filter requires its original table");
    const auto requested=tokens[i++].value;
    if(ascii(requested)!=ascii(expectedTable)||(!qualifier.isEmpty()&&ascii(qualifier)!=ascii(requested))||!word(i++,"WHERE")||i>=tokens.size())
        throw VbaRuntimeError(3251,"Named filter must select the current physical table with a WHERE condition");
    QString originalPredicate;QVector<QPair<int,Qt::SortOrder>> originalOrder;QVector<AccessQueryColumn> originalProjection;
    const auto table=editableAccessQueryTable(db,source,&originalPredicate,&originalOrder,&originalProjection);
    const auto schema=db.record(table);
    const auto complete=[&](const QVector<AccessQueryColumn>& projection){if(projection.size()!=schema.count())return false;for(int at=0;at<projection.size();++at)if(projection[at].column!=at||!projection[at].alias.isEmpty())return false;return true;};
    if(ascii(table)!=ascii(expectedTable)||originalPredicate.isEmpty()||!originalOrder.isEmpty()||!complete(originalProjection))
        throw VbaRuntimeError(3251,"Named filter requires the verified complete unsorted projection");
    const auto unqualify=[&](QVector<Token> predicate){
        QVector<Token> result;
        for(qsizetype at=0;at<predicate.size();++at){
            if(name(predicate[at])&&at+2<predicate.size()&&symbol(predicate[at+1],".")){
                if(ascii(predicate[at].value)!=ascii(table)||!name(predicate[at+2]))throw VbaRuntimeError(3251,"Named filter field qualifier is unsupported");
                int column=-1;for(int field=0;field<schema.count();++field)if(ascii(schema.fieldName(field))==ascii(predicate[at+2].value))column=field;
                if(column<0)throw VbaRuntimeError(3251,"Named filter field qualifier is unavailable");
                // Retain the original token spelling/type where possible;
                // qualifiers are removed only for this proven actual field.
                result.append(predicate[at+2]);at+=2;
            }else result.append(predicate[at]);
        }
        return result;
    };
    auto predicate=unqualify(tokens.mid(i));QStringList text;
    for(const auto& token:predicate){
        if(symbol(token,";"))throw VbaRuntimeError(3251,"Named filter contains extra statements");
        text.append(token.dateLiteral?"#"+token.value+"#":renderJetTokens({token}));
    }
    const auto criteria=text.join(' ');if(criteria.isEmpty())throw VbaRuntimeError(3251,"Named filter condition unavailable");
    (void)accessWhereClause(criteria);
    auto quoted=table;quoted.replace(']',"]]");
    QString checkedPredicate;QVector<AccessQueryColumn> checkedProjection;QVector<QPair<int,Qt::SortOrder>> checkedOrder;
    const auto checkedTable=editableAccessQueryTable(db,"SELECT * FROM ["+quoted+"] WHERE "+criteria,&checkedPredicate,&checkedOrder,&checkedProjection);
    const auto canonicalPredicate=[&](const QString& sql){return renderJetTokens(unqualify(tokenize(sql,true)));};
    if(checkedTable!=table||!complete(checkedProjection)||!checkedOrder.isEmpty()||
       !equivalentNativeSchemaSql(canonicalPredicate(originalPredicate),canonicalPredicate(checkedPredicate)))
        throw VbaRuntimeError(3251,"Named filter predicate could not be preserved");
    return criteria;
}
void AccessQueryModel::executeFiltered(QSqlDatabase db,const QString& source,const QMap<QString,QVariant>& parameters,const QString& criteria) {
    const auto plan=filterAccessQueryPlan(db,compileAccessQuery(source),criteria);auto result=executeAccessQueryPlan(db,plan,bindAccessQueryParameters(plan,parameters));
    beginResetModel();result_=std::move(result);endResetModel();
}
void AccessQueryModel::executeFilteredSorted(QSqlDatabase db,const QString& source,const QMap<QString,QVariant>& parameters,const QString& criteria,const QString& orderBy) {
    auto plan=filterAccessQueryPlan(db,compileAccessQuery(source),criteria);
    if(!orderBy.trimmed().isEmpty())plan=sortAccessQueryPlan(db,plan,orderBy);
    auto result=executeAccessQueryPlan(db,plan,bindAccessQueryParameters(plan,parameters));
    beginResetModel();result_=std::move(result);endResetModel();
}


void AccessQueryModel::execute(QSqlDatabase db, const QString& source, const QMap<QString,QVariant>& parameters) {
    beginResetModel(); result_ = {}; endResetModel();
    const auto plan = compileAccessQuery(source);
    auto result = executeAccessQueryPlan(db,plan,bindAccessQueryParameters(plan,parameters));
    beginResetModel(); result_ = std::move(result); endResetModel();
}
QVariant AccessQueryModel::data(const QModelIndex& index, int role) const {
    if (!index.isValid() || index.row() < 0 || index.row() >= rowCount() ||
        index.column() < 0 || index.column() >= columnCount() ||
        (role != Qt::DisplayRole && role != Qt::EditRole)) return {};
    const auto value=result_.rows[index.row()][index.column()];
    const auto type=result_.types.value(result_.columns[index.column()].toCaseFolded());
    if(role==Qt::DisplayRole && (type=="CURRENCY_REAL" || type=="CURRENCY_TICKS")) {
        try { return qtFieldText(value,type); }
        catch(const VbaRuntimeError& error) { return QString("#Fehler (%1)").arg(error.number); }
    }
    return value;
}
QString AccessQueryModel::fieldSqlType(int column) const {
    if(column<0 || column>=columnCount()) throw VbaRuntimeError(5,"Invalid query column");
    return result_.columnTypes.value(column);
}
QString AccessQueryModel::clipboardText(const QModelIndex& index) const {
    if(!index.isValid() || index.model()!=this || index.row()<0 || index.row()>=rowCount() || index.column()<0 || index.column()>=columnCount())
        throw VbaRuntimeError(5,"Invalid query clipboard cell");
    const auto raw=result_.rows[index.row()][index.column()];
    if(raw.isNull()) return {};
    if(raw.metaType().id()==QMetaType::QByteArray) throw VbaRuntimeError(3251,"Binary query cells cannot be copied as text");
    const auto value=qtFieldValue(raw,result_.types.value(result_.columns[index.column()].toCaseFolded()));
    if(value.kind==VbaValue::Kind::Number) return QString::number(value.number,'g',std::numeric_limits<double>::max_digits10);
    return QString::fromStdString(value.asText());
}
QVariant AccessQueryModel::headerData(int section, Qt::Orientation orientation, int role) const {
    if(orientation==Qt::Horizontal&&role==Qt::UserRole)return section>=0&&section<columnCount()?QVariant(result_.columns[section]):QVariant{};
    if (role != Qt::DisplayRole || section < 0) return {};
    if (orientation == Qt::Vertical) return section < rowCount() ? QVariant(section+1) : QVariant{};
    return section < columnCount() ? QVariant(result_.columns[section]) : QVariant{};
}

}
