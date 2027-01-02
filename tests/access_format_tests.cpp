#include "access_format.hpp"
#include "vba_runtime.hpp"
#include "vba_decimal.hpp"
#include "access_query.hpp"
#include "access_table_model.hpp"
#include "vba_qt_value.hpp"
#include <QCoreApplication>
#include <QLocale>
#include <QSqlQuery>
#ifdef NDEBUG
#undef NDEBUG
#endif
#include <cassert>
#include <limits>
int main(int argc,char** argv) {
    QCoreApplication app(argc,argv);
    using namespace linaccess;
    const auto format=[](VbaValue value,const char* mask,bool strict=true) { return formatAccessValue(value,mask,strict); };
    const auto date=VbaValue::string("2003-12-31 18:05:06");
    assert(format(date,"yyyy").text=="2003" && format(date,"mm").text=="12" && format(date,"dd").text=="31");
    assert(format(VbaValue::string("2004-02-29"),"dd").text=="29");
    assert(format(VbaValue::string("2024-03-31 02:30:00"),"dd").text=="31");
    assert(format(VbaValue::numeric(0),"yyyy").text=="1899");
    assert(format(VbaValue::numeric(2),"yyyy").text=="1900");
    assert(format(VbaValue::numeric(-0.75),"dd").text=="30");
    assert(format(VbaValue::numeric(-1.75),"dd").text=="29");
    assert(format(VbaValue::empty(),"yyyy").text=="1899");
    assert(format(VbaValue{},"yyyy",false).kind==VbaValue::Kind::Null);
    const auto rejects=[&](VbaValue value,const char* mask,int expected) {
        bool rejected=false;
        try { (void)format(value,mask); } catch(const VbaRuntimeError& error) { rejected=error.number==expected; }
        assert(rejected);
    };
    rejects({},"yyyy",94);
    rejects(VbaValue::string("2003-02-29"),"yyyy",13);
    rejects(VbaValue::string("2003-12-31 25:00:00"),"yyyy",13);
    rejects(VbaValue::string("2003-12-31 suffix"),"yyyy",13);
    rejects(VbaValue::numeric(std::numeric_limits<double>::infinity()),"yyyy",6);
    rejects(VbaValue::numeric(1e100),"yyyy",6);
    rejects(VbaValue::numeric(1),"[Red]0.00",5);
    const auto original=QLocale();
    QLocale::setDefault(QLocale(QLocale::German,QLocale::Germany));
    const auto tableNumber=[](std::string_view value,std::string_view mask,int places){return formatAccessTableNumber(decimalLiteral(std::string(value)),mask,places).asText();};
    assert(tableNumber("12.3456","Fixed",0)=="12");
    assert(tableNumber("12.3456","Fixed",3)=="12,346");
    assert(tableNumber("1234.125","Standard",3)=="1.234,125");
    assert(tableNumber("0.125","Percent",1)=="12,5%");
    assert(tableNumber("1234.125","Scientific",3)=="1,234E+03");
    assert(tableNumber("12.3456","General Number",0)=="12,3456");
    assert(tableNumber("12.3456","",0)=="12,3456");
    assert(tableNumber("12.3456","0.00",4)=="12,35");
    assert(tableNumber("12.3456","Fixed",255)=="12,35");
    assert(tableNumber("12.3456","Currency",3)==formatAccessNumericValue(decimalLiteral("12.3456"),true,VbaNumericFormatOptions{.digits=3}).asText());
    bool invalidPlaces=false;try{(void)tableNumber("12","Fixed",16);}catch(const VbaRuntimeError& error){invalidPlaces=error.number==5;}assert(invalidPlaces);
    // Exercise the real expression binder against the shared native formatter,
    // independently of the SQL callback and the separate on-form test.
    class FormatHost final : public VbaHost {
    public:
        std::optional<std::string> field(std::string_view) override {throw VbaRuntimeError(3251,"No field in formatting test");}
        void setField(std::string_view,std::optional<std::string>) override {throw VbaRuntimeError(3251,"No field in formatting test");}
        void message(std::string_view) override {throw VbaRuntimeError(3251,"No dialog in formatting test");}
        void saveRecord() override {throw VbaRuntimeError(3251,"No record in formatting test");}
        std::string mapStringCase(std::string_view text,bool upper) override {return accessMappedCase(text,upper);}
        std::optional<double> localizedArithmeticNumber(std::string_view text) override {
            return accessLocalizedArithmeticNumber(text);
        }
        std::optional<std::string> localizedExplicitNumber(std::string_view text) override {
            return accessLocalizedExplicitNumber(text);
        }
        std::optional<std::string> localizedExplicitDate(std::string_view text) override {
            return accessLocalizedExplicitDate(text);
        }
        VbaValue formatValue(const VbaValue& value,std::string_view mask,bool stringResult,int firstDay,int firstWeek) override {
            return formatAccessValue(value,mask,stringResult,firstDay,firstWeek);
        }
    } host;
    const auto eval=[&](std::string_view expression){return evaluateVbaExpression(expression,host,{});};
    // Native decimal text arithmetic is locale-dependent, not a global comma
    // replacement. Keep invariant literals and string-only operators intact.
    QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    assert(eval(R"(CCur("7,5"*2))").currencyUnits==150000);
    assert(evaluateAccessExpression(R"(CCur("7,5"*2))",host).currencyUnits==150000);
    assert(eval(R"(CCur(2*"7,5"))").currencyUnits==150000);
    assert(eval(R"("7,5"+2)").asNumber()==9.5);
    assert(eval(R"(10-"7,5")").asNumber()==2.5);
    assert(eval(R"("7,5"/3)").asNumber()==2.5);
    assert(eval(R"("-7,5"*2)").asNumber()==-15);
    assert(eval(R"("7,5"* "2,0")").asNumber()==15);
    assert(eval(R"("7.5"*2)").asNumber()==15);
    assert(eval(R"("7,5"+"2,0")").asText()=="7,52,0");
    assert(eval(R"("7,5"&2)").asText()=="7,52");
    assert(!eval(R"("7,5"=7.5)").truthy());
    assert(eval(R"("7,5"*Null)").kind==VbaValue::Kind::Null);
    const auto invalidArithmetic=[&](const char* expression) {
        int failure=0;try {(void)eval(expression);}catch(const VbaRuntimeError& error){failure=error.number;}assert(failure==13);
    };
    for(const auto expression:{R"("1.234,5"*2)",R"("1,2,3"*2)",R"("7,5 EUR"*2)",R"("7,5e1"*2)",R"("7,"*2)"}) invalidArithmetic(expression);
    assert(!accessLocalizedArithmeticNumber(std::string("7,5\0",4)));
    assert(!accessLocalizedArithmeticNumber(std::string(4097,'9')+",5"));
    // Explicit native casts retain every digit until the target conversion.
    assert(eval(R"(CCur("922337203685477,5807"))").currencyUnits==std::numeric_limits<std::int64_t>::max());
    assert(eval(R"(CCur("-922337203685477,5808"))").currencyUnits==std::numeric_limits<std::int64_t>::min());
    assert(eval(R"(CCur("1,23445"))").currencyUnits==12344);
    assert(eval(R"(CCur("1,23455"))").currencyUnits==12346);
    const auto exactDecimal=eval(R"(CDec("9007199254740993,0001"))");
    assert(exactDecimal.kind==VbaValue::Kind::Decimal&&exactDecimal.text=="9007199254740993.0001");
    assert(eval(R"(CDbl("  -7,5 "))").asNumber()==-7.5);
    assert(eval(R"(CSng("7,5"))").numericType==VbaValue::NumericType::Single);
    assert(eval(R"(CInt("2,5"))").asNumber()==2&&eval(R"(CInt("3,5"))").asNumber()==4);
    assert(eval(R"(CLng("-3,5"))").asNumber()==-4);
    assert(eval(R"(CByte("254,5"))").asNumber()==254);
    assert(!eval(R"(CBool("0,0"))").truthy()&&eval(R"(CBool("-0,1"))").truthy());
    assert(eval(R"(Val("7,5"))").asNumber()==7);
    assert(eval(R"(CCur("7.5"))").currencyUnits==75000);
    assert(evaluateAccessExpression(R"(CCur("7,5"))",host).currencyUnits==75000);
    const auto invalidCast=[&](const char* expression,int expected) {
        int failure=0;try {(void)eval(expression);}catch(const VbaRuntimeError& error){failure=error.number;}assert(failure==expected);
    };
    invalidCast(R"(CCur("922337203685477,5808"))",6);
    invalidCast(R"(CByte("255,5"))",6);
    invalidCast("CCur(Null)",94);
    invalidCast(R"(CDbl("1.234,5"))",13);
    invalidCast(R"(CDec("1,2,3"))",13);
    invalidCast(R"(CCur("7,5 EUR"))",13);
    invalidCast(R"(CCur("7,5e1"))",13);
    assert(!accessLocalizedExplicitNumber(std::string("7,5\0",4)));
    assert(!accessLocalizedExplicitNumber(std::string(4097,'9')+",5"));

    // Explicit regional conversions, not implicit field or report-format
    // inference. A complete four-digit year removes the Windows pivot issue.
    assert(eval(R"(CDate("29.2.2024 18:05:06"))").asText()=="2024-02-29 18:05:06");
    assert(eval(R"(DateValue("29.2.2024 18:05:06"))").asText()=="2024-02-29");
    assert(eval(R"(CVDate("31.12.1899"))").kind==VbaValue::Kind::Date);
    assert(eval(R"(CDate("29.12.1899 18:00:00"))").number==-1.75);
    assert(evaluateAccessExpression(R"(CDate("2.1.2017"))",host).asText()=="2017-01-02");
    for(const auto input:{R"(CDate("29.2.2023"))",R"(CDate("29.2.24"))",R"(CDate("2.1.2017 25:00"))",R"(CDate("12/31/2026"))",R"(DateValue("Montag, 2. Januar 2017"))"})invalidCast(input,13);
    invalidCast("CDate(Null)",94);invalidCast("DateValue(Null)",94);
    assert(!accessLocalizedExplicitDate(std::string("1.1.2000\0",9)));
    assert(!accessLocalizedExplicitDate(std::string(129,'1')));
    rejects(VbaValue::string("Montag, 2. Januar 2017"),"Short Date",13);

    for(const auto locale:{QLocale::c(),QLocale(QLocale::English,QLocale::UnitedStates)}) {
        QLocale::setDefault(locale);invalidArithmetic(R"("7,5"*2)");invalidArithmetic(R"("1,234"*2)");
        invalidCast(R"(CCur("7,5"))",13);invalidCast(R"(CDec("7,5"))",13);invalidCast(R"(CDbl("7,5"))",13);
        assert(eval(R"(Val("7,5"))").asNumber()==7);
        assert(eval(R"("7.5"*2)").asNumber()==15);
    }
    QLocale::setDefault(QLocale(QLocale::German,QLocale::Germany));
    QLocale::setDefault(QLocale(QLocale::English,QLocale::UnitedStates));
    assert(eval(R"(CDate("2/1/2017"))").asText()=="2017-02-01");
    assert(eval(R"(DateValue("2/29/2024 18:05"))").asText()=="2024-02-29");
    invalidCast(R"(CDate("31/12/2026"))",13);
    QLocale::setDefault(QLocale(QLocale::German,QLocale::Germany));

    // The native provider admits reversible one-to-one mappings, while
    // keeping the documented proper-case separators and explicit LCID restrictions.
    assert(eval(R"(UCase$("äöü éñ 😀"))").asText()=="ÄÖÜ ÉÑ 😀");
    assert(eval(R"(LCase("ÄÖÜ ÉÑ ПРИВЕТ"))").asText()=="äöü éñ привет");
    assert(eval(R"(StrConv("äöü",vbUpperCase))").asText()=="ÄÖÜ");
    assert(eval(R"(StrConv("ÄÖÜ",vbLowerCase))").asText()=="äöü");
    assert(eval(R"(StrConv("äÖÜ ÖÖS éLÈVE ПРИВЕТ o'NEIL a-B weiß",vbProperCase))").asText()=="Äöü Öös Élève Привет O'neil A-b Weiß");
    assert(eval(R"(StrConv("😀ABC",vbProperCase))").asText()=="😀abc");
    assert(eval(R"(StrConv("äB" & Chr(0) & "öD",vbProperCase))").asText()==std::string("Äb\0Öd",7));
    assert(eval(R"(StrConv("äB" & Chr(9) & "öD",vbProperCase))").asText()=="Äb\tÖd");
    assert(eval(R"(StrConv("äB öD",vbProperCase))").asText()=="Äb öd");
    assert(eval(R"(LCase("ß"))").asText()=="ß");
    assert(eval(R"(UCase("ä" & Chr(0) & "ö"))").asText()==std::string("Ä\0Ö",5));
    assert(eval("UCase(Null)").kind==VbaValue::Kind::Null);
    for(const auto& [expression,wanted]:std::vector<std::pair<const char*,int>>{
        {R"(UCase("ß"))",3251},{R"(LCase("İ"))",3251},{R"(UCase("ς"))",3251},
        {R"(StrConv("ß",vbProperCase))",3251},{R"(StrConv("İ",vbProperCase))",3251},{R"(StrConv("ä",vbUpperCase,1031))",3251},{"LCase$(Null)",94}}) {
        int failure=0;try{(void)eval(expression);}catch(const VbaRuntimeError& error){failure=error.number;}assert(failure==wanted);
    }

    assert(eval(R"(Format$(FirstWeekOfYear:=vbFirstFullWeek,Expression:=#1/12/2004#,Format:="w/ww",FirstDayOfWeek:=vbMonday))").asText()=="1/2");
    assert(eval(R"(VBA.Format(#1/12/2004#,"ww",vbMonday,vbFirstFourDays))").asText()=="3");
    assert(eval(R"(Format(Expression:=CDec("9007199254740993.125")))").asText()=="9007199254740993,125");
    assert(eval(R"(Format$("001,25",))").asText()=="001,25");
    assert(eval(R"(Format$(CDate(0.75)))").asText()=="18:00:00");
    assert(eval(R"VBA(Format(Null,"0.00;(0.00);""zero"";""N/A"""))VBA").asText()=="N/A");
    assert(eval(R"VBA(Format(1.25,"0.00;(0.00);""zero"";""N/A"""))VBA").asText()=="1,25");
    assert(eval(R"VBA(Format(-1.25,"0.00;(0.00);""zero"";""N/A"""))VBA").asText()=="(1,25)");
    assert(eval(R"VBA(Format(0,"0.00;(0.00);""zero"";""N/A"""))VBA").asText()=="zero");
    assert(eval(R"VBA(Format(Null,"@;""not set"""))VBA").asText()=="not set");
    assert(eval(R"VBA(Format("","@;""not set"""))VBA").asText()=="not set");
    assert(eval(R"VBA(Format(Null,"0.00;;;""missing; value"""))VBA").asText()=="missing; value");
    assert(eval(R"VBA(Format(Null,"0.00;;;0"))VBA").kind==VbaValue::Kind::Null);
    assert(eval(R"VBA(Format(Null,"0.00;0.00"))VBA").kind==VbaValue::Kind::Null);
    assert(eval(R"VBA(Eval("Format(Null,""0.00;;;""""missing"""""")"))VBA").asText()=="missing");

    assert(eval(R"(Format$(#1/12/2004#,"ww",,vbFirstFullWeek))").asText()=="2");
    for(const auto& [expression,wanted]:std::vector<std::pair<const char*,int>>{{"Format()",450},{"Format(1,Null)",94},{"Format$(Null)",94},{"Format(1,\"0\",9)",5},{"Format(1,FirstWeekOfYear:=0)",3251},{"Format(Bad:=1)",448}}) {
        int actual=0;try {(void)eval(expression);}catch(const VbaRuntimeError& failure){actual=failure.number;}assert(actual==wanted);
    }

    assert(format(date,"Long Date").text=="Mittwoch, 31. Dezember 2003");
    // Access 2003 documents separate named formats, composite date/time
    // tokens and fixed versus system-defined meridiem markers.
    const auto morning=VbaValue::string("1993-04-03 05:34:23");
    const auto midnight=VbaValue::string("1993-04-03 00:00:00");
    const auto noon=VbaValue::string("1993-04-03 12:00:00");
    QLocale::setDefault(QLocale(QLocale::English,QLocale::UnitedStates));
    assert(format(morning,"Medium Date").text=="3-Apr-93");
    assert(format(morning,"Medium Time").text=="5:34 AM");
    assert(format(date,"Medium Time").text=="6:05 PM");
    assert(format(morning,"c").text==format(morning,"General Date").text);
    assert(format(midnight,"c").text==format(midnight,"Short Date").text);
    assert(format(VbaValue::dateSerial(0.75),"c").text==format(VbaValue::dateSerial(0.75),"Long Time").text);
    assert(format(morning,"ttttt").text==format(morning,"Long Time").text);
    assert(format(morning,R"("Time: "ttttt)").text=="Time: "+format(morning,"Long Time").text);
    assert(format(morning,"hh:nn:ss AM/PM").text=="05:34:23 AM");
    assert(format(date,"h:nn am/pm").text=="6:05 pm");
    assert(format(midnight,"h A/P").text=="12 A");
    assert(format(noon,"h a/p").text=="12 p");
    assert(eval(R"(Format$(#4/3/1993#,"Medium Date"))").asText()=="3-Apr-93");
    assert(eval(R"(Format$(#12/31/2003 18:05:06#,"Medium Time"))").asText()=="6:05 PM");
    QLocale::setDefault(QLocale(QLocale::Chinese,QLocale::China));
    assert(QLocale().pmText()!="PM");
    assert(format(date,"h AM/PM").text=="6 PM");
    assert(format(date,"h a/p").text=="6 p");
    assert(format(date,"h AMPM").text=="6 "+QLocale().pmText().toStdString());
    assert(format(date,"h ampm").text=="6 "+QLocale().pmText().toStdString());
    assert(format(morning,"h AMPM").text=="5 "+QLocale().amText().toStdString());
    QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    assert(format(date,"Medium Time").text=="6:05 PM");
    assert(format(date,"ttttt").text=="18:05:06");
    QLocale::setDefault(QLocale(QLocale::German,QLocale::Germany));
    rejects(VbaValue::string("invalid"),"ttttt",13);
    rejects(VbaValue{},"Medium Date",94);

    const auto january=VbaValue::string("2004-01-12");
    assert(formatAccessValue(january,"w/ww",true,2,1).text=="1/3");
    assert(formatAccessValue(january,"w/ww",true,2,2).text=="1/3");
    assert(formatAccessValue(january,"w/ww",true,2,3).text=="1/2");
    assert(formatAccessValue(january,"w/ww",true,1,3).text=="2/2");
    assert(format(decimalLiteral("9007199254740993.125"),"").text=="9007199254740993,125");
    assert(format(VbaValue::string("001,25"),"").text=="001,25");
    assert(format(VbaValue::empty(),"").text.empty());
    assert(format(VbaValue::dateSerial(0.75),"").text=="18:00:00");
    for(const auto& [d,w,e]:std::vector<std::tuple<int,int,int>>{{8,1,5},{1,4,5},{0,1,3251},{2,0,3251}}) {
        int actual=0;try {(void)formatAccessValue(january,"ww",true,d,w);}catch(const VbaRuntimeError& failure){actual=failure.number;}assert(actual==e);
    }
    for(const auto& edge:{"2004-01-01","2004-12-31"}) {
        int actual=0;try {(void)formatAccessValue(VbaValue::string(edge),"ww",true,2,2);}catch(const VbaRuntimeError& failure){actual=failure.number;}assert(actual==3251);
    }

    assert(format(date,"yyyy-mm-dd hh:nn:ss").asText()=="2003-12-31 18:05:06");assert(format(date,"hh:mm:ss").asText()=="18:05:06");assert(format(date,"yyyy \"Jahr\" q").asText()=="2003 Jahr 4");
    assert(format(decimalLiteral("1.245"),"0.00").asText()=="1,24");assert(format(decimalLiteral("0.25"),"0.##%").asText()=="25%");assert(format(decimalLiteral("1.2"),"0.00##").asText()=="1,20");assert(format(decimalLiteral("79228162514264337593543950335"),"0").asText()=="79228162514264337593543950335");
    assert(format(decimalLiteral("-1234.5"),"#,##0.00;(#,##0.00);\"zero\"").asText()=="(1.234,50)");
    assert(format(decimalLiteral("0"),"0.00;(0.00);\"zero\"").asText()=="zero");
    assert(format(decimalLiteral("-1.5"),"0.00;;\"zero\"").asText()=="-1,50");
    assert(format(decimalLiteral("12.5"),"\"EUR \"0.00\" net\"").asText()=="EUR 12,50 net");
    assert(format(decimalLiteral("12.5"),"0.00\\x").asText()=="12,50x");
    assert(format(decimalLiteral("1234500"),"0,.00\" k\"").asText()=="1234,50 k");
    assert(format(decimalLiteral("1234500000"),"0,,.00\" m\"").asText()=="1234,50 m");
    assert(format(decimalLiteral("-0.125"),"0.0%;(0.0%)").asText()=="(12,5%)");
    assert(format(decimalLiteral("1.2"),"\"0; \"0.00").asText()=="0; 1,20");
    assert(format(decimalLiteral("0.5"),".00").asText()==",50");
    assert(format(decimalLiteral("-12.5"),"\"EUR \"0.00").asText()=="-EUR 12,50");
    rejects(decimalLiteral("1"),"0.00;0.00;0.00;0.00",5);
    rejects(decimalLiteral("1"),"0.00[Red]",5);
    rejects(decimalLiteral("1e-28"),"0,.00",3251);
    assert(format(decimalLiteral("9.995"),"0.00E+00").asText()=="1,00E+01");
    assert(format(decimalLiteral("9.985"),"0.00E+00").asText()=="9,98E+00");
    assert(format(decimalLiteral("-0.00012345"),"0.000E-00").asText()=="-1,234E-04");
    assert(format(decimalLiteral("12.5"),"0.0e-000").asText()=="1,2e001");
    assert(format(decimalLiteral("0"),"Scientific").asText()=="0,00E+00");
    assert(format(decimalLiteral("12.5"),R"("reading="0.00E+00" V")").asText()=="reading=1,25E+01 V");
    assert(format(decimalLiteral("-12.5"),R"("reading="0.00E+00" V")").asText()=="-reading=1,25E+01 V");
    assert(format(decimalLiteral("-0.00012345"),R"(0.000E-00;(0.000E-00);"zero";"N/A")").asText()=="(1,234E-04)");
    assert(format(decimalLiteral("9.995"),R"(0.00E+00;(0.00E+00);"zero";"N/A")").asText()=="1,00E+01");
    assert(format(decimalLiteral("0"),R"(0.00E+00;(0.00E+00);"zero";"N/A")").asText()=="zero");
    assert(format(VbaValue{},R"(0.00E+00;(0.00E+00);"zero";"N/A")",false).asText()=="N/A");
    assert(format(decimalLiteral("-1.25"),R"(0.00E+00;;"zero")").asText()=="-1,25E+00");
    assert(format(decimalLiteral("1234"),R"(0.0e-000\x)").asText()=="1,2e003x");
    assert(format(VbaValue::currency(std::numeric_limits<std::int64_t>::max()),R"(0.000000000000000000E+00" USD")").asText()=="9,223372036854775807E+14 USD");
    assert(eval(R"VBA(Format(12.5,"""reading=""0.00E+00"" V"""))VBA").asText()=="reading=1,25E+01 V");
    rejects(decimalLiteral("12"),"0.00E+00%",5);
    rejects(decimalLiteral("12"),"0.00E+#",5);
    rejects(decimalLiteral("12"),"E0.00",5);
    rejects(decimalLiteral("12"),"0+0",5);

    assert(format(VbaValue::numeric(1e100),"Scientific").asText()=="1,00E+100");
    assert(format(VbaValue::numeric(std::numeric_limits<double>::denorm_min()),"0.00E+00").asText()=="4,94E-324");
    assert(format(VbaValue::numeric(1e100),R"("huge "0.00E+00)").asText()=="huge 1,00E+100");
    assert(format(VbaValue::numeric(-1e100),R"("huge "0.00E+00)").asText()=="-huge 1,00E+100");
    assert(format(VbaValue::numeric(-1e100),R"(0.00E+00;(0.00E+00);"zero")").asText()=="(1,00E+100)");
    const auto tiniest=VbaValue::numeric(std::numeric_limits<double>::denorm_min());
    assert(format(tiniest,R"(0.00E+00" V";(0.00E+00" V");"zero")").asText()=="4,94E-324 V");
    assert(format(VbaValue::numeric(-std::numeric_limits<double>::denorm_min()),R"(0.00E+00" V";(0.00E+00" V");"zero")").asText()=="(4,94E-324 V)");
    assert(format(VbaValue::numeric(0.0),R"(0.00E+00" V";(0.00E+00" V");"zero")").asText()=="zero");
    rejects(VbaValue::numeric(std::numeric_limits<double>::infinity()),R"(0.00E+00" V";(0.00E+00" V");"zero")",6);
    assert(eval(R"VBA(Format(1E100,"0.00E+00"" V"""))VBA").asText()=="1,00E+100 V");

    assert(format(VbaValue::currency(std::numeric_limits<std::int64_t>::max()),"0.000000000000000000E+00").asText()=="9,223372036854775807E+14");
    assert(format(decimalLiteral("79228162514264337593543950335"),"General Number").asText()=="79228162514264337593543950335");
    assert(format(decimalLiteral("1.2300"),"General Number").asText()=="1,23");
    assert(format(VbaValue::numeric(1e100),"General Number").asText()=="1E+100");
    assert(format(VbaValue::string("ab"),"@@@").asText()==" ab");
    assert(format(VbaValue::string("ab"),"!@@@").asText()=="ab ");
    assert(format(VbaValue::string("ABCDE"),"@@-@@").asText()=="ABC-DE");
    assert(format(VbaValue::string("ABCDE"),"!@@-@@").asText()=="AB-CDE");
    assert(format(VbaValue::string("ab"),">@@-@@").asText()=="  -AB");
    assert(format(VbaValue::string("äB"),"<@@").asText()=="äb");
    assert(format(VbaValue::string("xy"),"\"ID:\"@@").asText()=="ID:xy");
    assert(format(VbaValue::string(""),"@;\"EMPTY\"").asText()=="EMPTY" && format(VbaValue::empty(),"@;\"EMPTY\"").asText()=="EMPTY");
    assert(format(VbaValue::string("a"),"&&-&&").asText()=="-a");
    assert(format(VbaValue::string("😀"),"@").asText()=="😀");
    rejects(VbaValue::string("😀"),"@-@",3251);
    rejects(VbaValue::string("ß"),">@",3251);
    rejects(VbaValue::numeric(1),"@",13);
    rejects(VbaValue::string(std::string("a\0b",3)),"@",3251);
    rejects(VbaValue::string(std::string(1,char(255))),"@",13);
    const auto options=parseVbaNumericFormatOptions({decimalLiteral("-0.5"),VbaValue::integer(2),VbaValue::integer(0),VbaValue::integer(-1),VbaValue::integer(0)});assert(formatAccessNumericValue(decimalLiteral("-0.5"),false,options).asText()=="(,50)");

    auto db=QSqlDatabase::addDatabase("QSQLITE"); db.setDatabaseName(":memory:"); assert(db.open());
    AccessQueryModel model;
    QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
    model.execute(db,"SELECT Format(CDate('29.2.2024 18:05:06'),'yyyy-mm-dd hh:nn:ss'),Format(DateValue('29.2.2024 18:05:06'),'yyyy-mm-dd'),VarType(CVDate('2.1.2017'))");
    assert(model.data(model.index(0,0)).toString()=="2024-02-29 18:05:06"&&model.data(model.index(0,1)).toString()=="2024-02-29"&&model.data(model.index(0,2)).toInt()==7);
    QSqlQuery regionalRows(db);
    assert(regionalRows.exec("CREATE TABLE regional_date_sources(id INTEGER4 PRIMARY KEY, raw TEXT)"));
    assert(regionalRows.exec("INSERT INTO regional_date_sources VALUES(1,'29.2.2024 18:05:06'),(2,'2.1.2017')"));
    model.execute(db,"SELECT id, Format(CDate(raw),'yyyy-mm-dd hh:nn:ss'),VarType(raw),VarType(CDate(raw)) FROM regional_date_sources WHERE DateValue(raw)=#2/29/2024#");
    assert(model.rowCount()==1&&model.data(model.index(0,0)).toInt()==1&&model.data(model.index(0,1)).toString()=="2024-02-29 18:05:06"&&model.data(model.index(0,2)).toInt()==8&&model.data(model.index(0,3)).toInt()==7);
    assert(regionalRows.exec("SELECT raw FROM regional_date_sources ORDER BY id")&&regionalRows.next()&&regionalRows.value(0).toString()=="29.2.2024 18:05:06"&&regionalRows.next()&&regionalRows.value(0).toString()=="2.1.2017"&&!regionalRows.next());
    regionalRows.finish();
    QLocale::setDefault(QLocale(QLocale::English,QLocale::UnitedStates));
    model.execute(db,"SELECT Format(CDate('2/1/2017'),'yyyy-mm-dd'),Format(DateValue('2/29/2024 18:05'),'yyyy-mm-dd')");
    assert(model.data(model.index(0,0)).toString()=="2017-02-01"&&model.data(model.index(0,1)).toString()=="2024-02-29");
    int refusedLocaleDate=0;try{model.execute(db,"SELECT CDate('31/12/2026')");}catch(const VbaRuntimeError& error){refusedLocaleDate=error.number;}assert(refusedLocaleDate==13&&model.rowCount()==0);
    QLocale::setDefault(QLocale(QLocale::German,QLocale::Germany));
    model.execute(db,"SELECT MonthName(3),WeekdayName(1),WeekdayName(1,False,1),WeekdayName(7,False,2)");
    assert(model.data(model.index(0,0)).toString()=="März" && model.data(model.index(0,1)).toString()=="Montag" && model.data(model.index(0,2)).toString()=="Sonntag" && model.data(model.index(0,3)).toString()=="Sonntag");
    assert(accessCalendarName(true,3,true,0).asText()==QLocale().standaloneMonthName(3,QLocale::ShortFormat).toUtf8().toStdString());
    for(const auto& input:std::vector<std::pair<const char*,int>>{{"SELECT MonthName(0)",5},{"SELECT WeekdayName(8)",5},{"SELECT MonthName(Null)",94},{"SELECT WeekdayName(1,False,8)",5}}) {
        int number=0;try {model.execute(db,input.first);}catch(const VbaRuntimeError& error) {number=error.number;}assert(number==input.second);
    }

    model.execute(db,"SELECT Format(9007199254740993),Format(-1.25),Format('001.25'),Format$(#1/12/2004#,'w/ww',2,3),DatePart('ww',#1/12/2004#,2,2)");
    assert(model.data(model.index(0,0)).toString()=="9007199254740993" && model.data(model.index(0,1)).toString()=="-1,25" && model.data(model.index(0,2)).toString()=="001.25" && model.data(model.index(0,3)).toString()=="1/2" && model.data(model.index(0,4)).toInt()==3);
    QSqlQuery weekSource(db);
    assert(weekSource.exec("CREATE TABLE week_source(stamp DATETIME, exact INTEGER4)"));
    assert(weekSource.exec("INSERT INTO week_source VALUES('2004-01-12 00:00:00',1234)"));weekSource.finish();
    model.execute(db,"SELECT Format(stamp,'w/ww',2,3),Format(exact),DatePart('ww',stamp,2,3) FROM week_source");
    assert(model.rowCount()==1 && model.data(model.index(0,0)).toString()=="1/2" && model.data(model.index(0,1)).toString()=="1234" && model.data(model.index(0,2)).toInt()==2);
    for(const auto& [expression,wanted]:std::vector<std::pair<const char*,int>>{{"SELECT Format()",450},{"SELECT Format(1,'0',1,1,1)",450},{"SELECT Format(1,Null)",94},{"SELECT Format(1,2)",13},{"SELECT Format(1,'0',8)",5},{"SELECT Format(1,'0',2,0)",3251},{"SELECT Format(#1/1/2004#,'ww',2,2)",3251},{"SELECT Format$(Null)",94}}) {
        int actual=0;try {model.execute(db,expression);}catch(const VbaRuntimeError& failure){actual=failure.number;}assert(actual==wanted && model.rowCount()==0);
    }
    model.execute(db,"SELECT Format$(#12/31/2003#,\"yyyy\"),Format$(#12/31/2003#,\"mm\"),Format(#12/31/2003#,\"dd\")");
    assert(model.data(model.index(0,0)).toString()=="2003" && model.data(model.index(0,1)).toString()=="12" && model.data(model.index(0,2)).toString()=="31");
    assert(model.data(model.index(0,1)).metaType().id()==QMetaType::QString);
    assert(format(decimalLiteral("0.125"),"Percent").asText()=="12,50%");
    model.execute(db,"SELECT Format('ab','!@@@'),Format('xy','>@@'),Format('','@;\"EMPTY\"')");
    assert(model.data(model.index(0,0)).toString()=="ab " && model.data(model.index(0,1)).toString()=="XY" && model.data(model.index(0,2)).toString()=="EMPTY");
    model.execute(db,"SELECT Format(1e100,'Scientific'),Format(9007199254740993,'General Number')");
    assert(model.data(model.index(0,0)).toString()=="1,00E+100" && model.data(model.index(0,1)).toString()=="9007199254740993");
    model.execute(db,R"SQL(SELECT Format(1e100,'0.00E+00" V"'),Format(-1e100,'0.00E+00;(0.00E+00);"zero"'))SQL");
    assert(model.data(model.index(0,0)).toString()=="1,00E+100 V"&&model.data(model.index(0,1)).toString()=="(1,00E+100)");

    model.execute(db,R"SQL(SELECT Format(12.5,'"reading="0.00E+00" V"'),Format(-0.125,'0.000E-00;(0.000E-00);"zero";"N/A"'),Format(0,'0.00E+00;(0.00E+00);"zero";"N/A"'),Format(Null,'0.00E+00;(0.00E+00);"zero";"N/A"'))SQL");
    assert(model.data(model.index(0,0)).toString()=="reading=1,25E+01 V"&&model.data(model.index(0,1)).toString()=="(1,250E-01)"&&model.data(model.index(0,2)).toString()=="zero"&&model.data(model.index(0,3)).toString()=="N/A");


    assert(format(VbaValue::numeric(0.75),"General Date").asText()=="18:00:00");
    model.execute(db,"SELECT Format(stamp,'Medium Date'),Format(stamp,'Medium Time'),Format(stamp,'c'),Format(stamp,'ttttt'),Format(stamp,'h AM/PM') FROM week_source");
    assert(model.rowCount()==1);
    assert(model.data(model.index(0,0)).toString()==QString::fromStdString(format(january,"Medium Date").text));
    assert(model.data(model.index(0,1)).toString()=="12:00 AM");
    assert(model.data(model.index(0,2)).toString()==QString::fromStdString(format(january,"Short Date").text));
    assert(model.data(model.index(0,3)).toString()=="00:00:00");
    assert(model.data(model.index(0,4)).toString()=="12 AM");

    model.execute(db,"SELECT FormatDateTime('2003-12-31 18:05:06',1),FormatDateTime('2003-12-31 18:05:06',3),FormatDateTime('2003-12-31 18:05:06',4),FormatDateTime(0.75)");
    assert(model.data(model.index(0,0)).toString()=="Mittwoch, 31. Dezember 2003" && model.data(model.index(0,1)).toString()=="18:05:06" && model.data(model.index(0,2)).toString()=="18:05" && model.data(model.index(0,3)).toString()=="18:00:00");
    for(const auto& [expression,wanted]:std::vector<std::pair<const char*,int>>{{"SELECT FormatDateTime(Null)",94},{"SELECT FormatDateTime(1,5)",5},{"SELECT FormatDateTime(1,Null)",94},{"SELECT FormatDateTime()",450},{"SELECT FormatDateTime('invalid')",13}}) {
        int actual=0;try {model.execute(db,expression);}catch(const VbaRuntimeError& failure) {actual=failure.number;}assert(actual==wanted && model.rowCount()==0);
    }

    model.execute(db,"SELECT FormatPercent(0.125),FormatPercent(-0.00125,2,0,-1,0),FormatPercent(9007199254740993,0,-1,0,0)");
    assert(model.data(model.index(0,0)).toString()=="12,50%" && model.data(model.index(0,1)).toString()=="(,12%)" && model.data(model.index(0,2)).toString()=="900719925474099300%");
    for(const auto& [expression,wanted]:std::vector<std::pair<const char*,int>>{{"SELECT FormatPercent(Null)",94},{"SELECT FormatPercent(1,29)",5},{"SELECT FormatPercent(1,2,1)",5},{"SELECT FormatPercent()",450}}) {
        int actual=0;try {model.execute(db,expression);}catch(const VbaRuntimeError& failure) {actual=failure.number;}assert(actual==wanted && model.rowCount()==0);
    }
    model.execute(db,"SELECT FormatNumber(9007199254740993,0,-1,0,0),FormatCurrency(1.25,2),Format(1.245,\"0.00\")");assert(model.data(model.index(0,0)).toString()=="9007199254740993" && model.data(model.index(0,2)).toString()=="1,24");

    model.execute(db,"SELECT Format(-1234.5,'#,##0.00;(#,##0.00)'),Format(1234500,'0,.00'),Format(0,'0.00;(0.00);\"zero\"')");
    assert(model.data(model.index(0,0)).toString()=="(1.234,50)" && model.data(model.index(0,1)).toString()=="1234,50" && model.data(model.index(0,2)).toString()=="zero");
    model.execute(db,R"SQL(SELECT Format(Null,'0.00;(0.00);"zero";"N/A"'),Format(-1.25,'0.00;(0.00);"zero";"N/A"'),Format(0,'0.00;(0.00);"zero";"N/A"'),Format(Null,'@;"not set"'))SQL");
    assert(model.data(model.index(0,0)).toString()=="N/A"&&model.data(model.index(0,1)).toString()=="(1,25)"&&model.data(model.index(0,2)).toString()=="zero"&&model.data(model.index(0,3)).toString()=="not set");
    assert(weekSource.exec("CREATE TABLE null_section_probe(id INTEGER4,amount CURRENCY_TICKS)"));
    assert(weekSource.exec("INSERT INTO null_section_probe VALUES(1,NULL),(2,12500),(3,-12500),(4,0)"));weekSource.finish();
    model.execute(db,R"SQL(SELECT Format(amount,'0.00;(0.00);"zero";"N/A"') FROM null_section_probe ORDER BY id)SQL");
    assert(model.rowCount()==4&&model.data(model.index(0,0)).toString()=="N/A"&&model.data(model.index(1,0)).toString()=="1,25"&&model.data(model.index(2,0)).toString()=="(1,25)"&&model.data(model.index(3,0)).toString()=="zero");
    model.execute(db,"SELECT Format$(#12/31/2003#,\"Long Date\"),Format(Null,\"yyyy\")");
    assert(model.data(model.index(0,0)).toString()=="Mittwoch, 31. Dezember 2003");
    assert(model.data(model.index(0,1)).isNull());
    bool nullRejected=false;
    try { model.execute(db,"SELECT Format$(Null,\"yyyy\")"); } catch(const VbaRuntimeError& error) { nullRejected=error.number==94; }
    assert(nullRejected && model.rowCount()==0);
    QLocale::setDefault(QLocale(QLocale::English,QLocale::UnitedStates));
    model.execute(db,"SELECT MonthName(3),WeekdayName(1),WeekdayName(1,True,2)");
    assert(model.data(model.index(0,0)).toString()=="March" && model.data(model.index(0,1)).toString()=="Sunday" && model.data(model.index(0,2)).toString()=="Mon");
    model.execute(db,"SELECT FormatDateTime('2003-12-31 18:05:06',3),FormatDateTime(0.75),FormatDateTime('2003-12-31 18:05:06',4)");
    assert(model.data(model.index(0,0)).toString()=="6:05:06 PM" && model.data(model.index(0,1)).toString()=="6:00:00 PM" && model.data(model.index(0,2)).toString()=="18:05");

    model.execute(db,"SELECT Format$(#12/31/2003#,\"Long Date\")");
    assert(model.data(model.index(0,0)).toString()=="Wednesday, December 31, 2003");

    auto dependencies=QSqlDatabase::addDatabase("QSQLITE","format-dependencies");
    dependencies.setDatabaseName(":memory:"); assert(dependencies.open());
    QSqlQuery definition(dependencies);
    assert(definition.exec("CREATE TABLE _la_access_artifacts(id INTEGER PRIMARY KEY,kind TEXT,name TEXT,source_bytes BLOB)"));
    definition.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('query','child',?)");
    definition.addBindValue(QByteArray("SELECT Format$(#12/31/2003#,\"yyyy\") AS year")); assert(definition.exec()); definition.finish();
    definition.prepare("INSERT INTO _la_access_artifacts(kind,name,source_bytes) VALUES('query','parent',?)");
    definition.addBindValue(QByteArray("SELECT year FROM child")); assert(definition.exec()); definition.finish();
    assert(installAccessQueryViews(dependencies)==2);
    model.execute(dependencies,"SELECT year FROM parent");
    assert(model.rowCount()==1 && model.data(model.index(0,0)).toString()=="2003");
    // The real datasheet edit path recognizes a numeric regional Short Date.
    // The underlying SQL value remains canonical and physical reads remain strict.
    {
        QSqlQuery dates(db);assert(dates.exec("CREATE TABLE date_entry_probe(id INTEGER PRIMARY KEY,stamp DATETIME)"));
        assert(dates.exec("INSERT INTO date_entry_probe VALUES(1,'2003-12-31 18:05:06')"));dates.finish();
        AccessTableModel table(nullptr,db);table.setEditStrategy(QSqlTableModel::OnManualSubmit);
        table.setTable("date_entry_probe");assert(table.select());const auto stamp=table.index(0,table.fieldIndex("stamp"));
        const auto set=[&](const QString& text,const QString& expected){assert(table.setData(stamp,text,Qt::EditRole));assert(stamp.data(Qt::EditRole).toString()==expected);};
        const auto refuse=[&](const QString& text){const auto previous=stamp.data(Qt::EditRole);assert(!table.setData(stamp,text,Qt::EditRole)&&stamp.data(Qt::EditRole)==previous);};
        QLocale::setDefault(QLocale(QLocale::German,QLocale::Austria));
        set("31.12.29","2029-12-31 00:00:00");set("1.1.30","1930-01-01 00:00:00");
        set("29.2.2024","2024-02-29 00:00:00");refuse("29.2.2023");refuse("12/31/26");refuse("1.1.9");
        QLocale::setDefault(QLocale(QLocale::English,QLocale::UnitedStates));
        set("12/31/26","2026-12-31 00:00:00");refuse("31/12/26");
        set("2026-12-31 18:05:06","2026-12-31 18:05:06");
        set("1/1/00","2000-01-01 00:00:00");
        assert(table.submitAll());
        assert(dates.exec("SELECT stamp FROM date_entry_probe")&&dates.next()&&dates.value(0).toString()=="2000-01-01 00:00:00"&&!dates.next());dates.finish();
        int physicalError=0;try{(void)qtFieldValue("1/1/00","DATETIME");}catch(const VbaRuntimeError& error){physicalError=error.number;}assert(physicalError==13);
    }
    QLocale::setDefault(original);
}
