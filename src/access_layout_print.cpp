#include <algorithm>
#include "access_form_preview.hpp"
#include <QLineEdit>
#include <QJsonDocument>
#include "access_format.hpp"
#include "native_report_display_format.hpp"
#include "native_report_text_layout.hpp"
#include "native_printout_arguments.hpp"
#include "native_find_value.hpp"
#include "native_report_aggregate.hpp"
#include "native_report_running.hpp"
#include "native_report_grouping.hpp"
#include "native_report_control_geometry.hpp"
#include "native_report_combo_lookup.hpp"
#include "native_conditional_reference.hpp"
#include "native_conditional_design.hpp"
#include "vba_qt_value.hpp"
#include "vba_runtime.hpp"
#include "vba_expression.hpp"
#include <QAction>
#include <QFileDialog>
#include <QFile>
#include <QFileInfo>
#include <QMessageBox>
#include <QPainter>
#include <QPainterPath>
#include <QPainterPathStroker>
#include <QPolygonF>
#include <QPrintDialog>
#include "native_report_page_setup.hpp"
#include "native_report_page_store.hpp"
#include "native_imported_report_page_store.hpp"
#include <QPageLayout>
#include <QPrinter>
#include <QPrinterInfo>
#include "native_report_direct_output.hpp"
#include <QPrintPreviewDialog>
#include <QSaveFile>
#include <QTemporaryDir>
#include <QToolBar>
#include <QScopeGuard>
#include <QScopedValueRollback>
#include <QRegion>
#include <QRegularExpression>
#include <QPicture>
#include <cmath>
#include <QtMath>
#include <QVBoxLayout>
#include <QPrintPreviewWidget>
#include <QTabWidget>
#include <QHBoxLayout>
#include <QPushButton>
#include <QSpinBox>
#include <QLabel>
#include <QSignalBlocker>
#include <QShortcut>
#include <QGraphicsView>
#include <utility>

namespace {
// Format/Print callbacks execute the real VBA interpreter in a closed
// per-record context. Only cancellation and detached control appearance are
// admitted; no live objects, module state, database writes, dialogs or
// external calls can escape a preview render. The syntax gate is not an evaluator.
// Detached control appearance can only modify a recorded detail band. The
// native report, design definition and database are never exposed to VBA.
std::optional<QMap<QString,int>> fixedEventGeometry(const linaccess::AccessFormLayout& layout,const linaccess::AccessVisualControl& control,int section) {
    if(control.runningSum||control.canGrow||control.canShrink||!linaccess::nativeReportControlGeometry(layout,control))return {};
    const qint64 top=qint64(control.top)-layout.sectionOffsets.value(control.section);
    const auto integer=[](qint64 value){return value>=-32768&&value<=32767;};
    if(!integer(control.left)||!integer(top)||!integer(control.width)||!integer(control.height))return {};
    return QMap<QString,int>{{"left",control.left},{"top",static_cast<int>(top)},{"width",control.width},{"height",control.height},{"section",section}};
}
struct ReportEventAppearance {
    std::optional<QFont> font;
    std::optional<bool> isVisible,visible;
    bool printEligible{true};
    bool writableVisibility{},writableIsVisible{};
    QMap<QString,int> fixedGeometry;
    std::optional<linaccess::VbaValue> scalar;
    std::optional<QSize> writableGeometryBounds; // report/section extent in twips
};
struct ReportEventChanges {
    QMap<QString,QFont> fonts;
    QMap<QString,bool> visibility;
    QMap<QString,QMap<QString,int>> geometry;
};
class ReportPrintControlObject final : public linaccess::VbaObject {
public:
    explicit ReportPrintControlObject(ReportEventAppearance state):state_(std::move(state)){}
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        const auto key=QString::fromUtf8(name.data(),name.size()).toCaseFolded();
        if(args.empty()&&key=="isvisible"&&state_.isVisible)return linaccess::VbaValue::logical(*state_.isVisible);
        if(args.empty()&&key=="visible"&&state_.visible)return linaccess::VbaValue::logical(*state_.visible);
        if(args.empty()&&state_.font){
            const auto& font=*state_.font;
            if(key=="fontname")return linaccess::VbaValue::string(font.family().toStdString());
            if(key=="fontsize"&&font.pointSize()>0)return linaccess::VbaValue::integer(static_cast<std::int16_t>(font.pointSize()));
            if(key=="fontweight")return linaccess::VbaValue::integer(static_cast<std::int16_t>(font.weight()));
            if(key=="fontbold")return linaccess::VbaValue::logical(font.weight()>=700);
            if(key=="fontitalic")return linaccess::VbaValue::logical(font.italic());
            if(key=="fontunderline")return linaccess::VbaValue::logical(font.underline());
        }
        if(args.empty()&&state_.fixedGeometry.contains(key))return linaccess::VbaValue::integer(static_cast<std::int16_t>(state_.fixedGeometry.value(key)));
        throw linaccess::VbaRuntimeError(3251,"Unsupported report appearance read");
    }
    bool hasScalarDefault() const override{return state_.scalar.has_value();}
    linaccess::VbaValue scalarValue() override{
        if(!state_.scalar)throw linaccess::VbaRuntimeError(3251,"Detached report control has no bound value");
        return *state_.scalar;
    }
    void assign(std::string_view name,const linaccess::VbaValue& value) override{
        const auto key=QString::fromUtf8(name.data(),name.size()).toCaseFolded();
        const auto scalar=linaccess::scalarVbaValue(value);
        if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null report appearance property");
        if(key=="left"||key=="top"||key=="width"||key=="height") {
            if(!state_.writableGeometryBounds||!state_.fixedGeometry.contains(key))
                throw linaccess::VbaRuntimeError(3251,"Report geometry assignments require a fixed Detail Format event");
            auto proposed=state_.fixedGeometry;
            proposed.insert(key,static_cast<int>(linaccess::coerceVbaModuleValue(scalar,"integer").number));
            const int left=proposed.value("left"),top=proposed.value("top"),width=proposed.value("width"),height=proposed.value("height");
            if(left<0||top<0||width<=0||height<=0||qint64(left)+width>state_.writableGeometryBounds->width()||
                qint64(top)+height>state_.writableGeometryBounds->height())
                throw linaccess::VbaRuntimeError(3251,"Report Format geometry would exceed its fixed section");
            state_.fixedGeometry=std::move(proposed);geometryChanged_=true;return;
        }
        if(key=="isvisible") {
            if(!state_.writableIsVisible)throw linaccess::VbaRuntimeError(3251,"IsVisible assignment requires an owning Print decoration");
            const bool visible=linaccess::coerceVbaModuleValue(scalar,"boolean").boolean;
            visibility_=visible;state_.isVisible=visible;return;
        }
        if(key=="visible"&&state_.writableVisibility){
            const bool visible=linaccess::coerceVbaModuleValue(scalar,"boolean").boolean;
            visibility_=visible;state_.visible=visible;
            if(state_.isVisible)state_.isVisible=visible&&state_.printEligible;
            return;
        }
        if(!state_.font)throw linaccess::VbaRuntimeError(3251,"Unsupported report appearance assignment");
        auto next=*state_.font;next.setStyleName({});
        if(key=="fontname"){
            const auto family=QString::fromStdString(scalar.asText());
            if(family.isEmpty())throw linaccess::VbaRuntimeError(5,"Invalid empty font family");
            next.setFamily(family);
        }else if(key=="fontsize"||key=="fontweight"){
            const auto number=linaccess::sqlFieldValue(scalar,"INTEGER").toLongLong();
            if(number< -32768||number>32767)throw linaccess::VbaRuntimeError(6,"Font Integer overflow");
            if(key=="fontsize"?(number<1||number>127):(number<0||number>1000))throw linaccess::VbaRuntimeError(5,"Font property outside supported range");
            if(key=="fontsize")next.setPointSize(int(number));else next.setWeight(static_cast<QFont::Weight>(number?number:QFont::Normal));
        }else if(key=="fontbold"||key=="fontitalic"||key=="fontunderline"){
            const bool flag=linaccess::coerceVbaModuleValue(scalar,"boolean").boolean;
            if(key=="fontbold")next.setWeight(flag?QFont::Bold:QFont::Normal);
            else if(key=="fontitalic")next.setItalic(flag);else next.setUnderline(flag);
        }else throw linaccess::VbaRuntimeError(3251,"Unsupported Print font property");
        state_.font=std::move(next);fontChanged_=true;
    }
    const std::optional<QFont>& font()const{return state_.font;}
    bool fontChanged()const{return fontChanged_;}
    const std::optional<bool>& visibility()const{return visibility_;}
    const QMap<QString,int>& geometry()const{return state_.fixedGeometry;}
    bool geometryChanged()const{return geometryChanged_;}
private:ReportEventAppearance state_;bool fontChanged_{},geometryChanged_{};std::optional<bool> visibility_;
};
class ReportPrintReadObject final : public linaccess::VbaObject {
public:
    explicit ReportPrintReadObject(QMap<QString,linaccess::VbaValue> values,const QMap<QString,ReportEventAppearance>& controls):values_(std::move(values)){
        for(auto it=controls.cbegin();it!=controls.cend();++it)controls_.insert(it.key(),std::make_shared<ReportPrintControlObject>(it.value()));
    }
    linaccess::VbaValue objectItem(std::string_view name) override{
        const auto key=QString::fromUtf8(name.data(),name.size()).toCaseFolded();
        if(controls_.contains(key))return linaccess::VbaValue::reference(controls_.value(key));
        return member(name,{});
    }
    void setControlVisible(std::string_view name,bool visible){
        const auto key=QString::fromUtf8(name.data(),name.size()).toCaseFolded();
        if(!controls_.contains(key))throw linaccess::VbaRuntimeError(3251,"Report visibility target unavailable");
        controls_.value(key)->assign("visible",linaccess::VbaValue::logical(visible));
    }
    ReportEventChanges changes()const{
        ReportEventChanges result;
        for(auto it=controls_.cbegin();it!=controls_.cend();++it){
            if(it.value()->fontChanged())result.fonts.insert(it.key(),*it.value()->font());
            if(it.value()->visibility())result.visibility.insert(it.key(),*it.value()->visibility());
            if(it.value()->geometryChanged())result.geometry.insert(it.key(),it.value()->geometry());
        }
        return result;
    }
    std::string_view className() const override{return "Report";}
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        const auto key=QString::fromUtf8(name.data(),name.size()).toCaseFolded();
        if(!args.empty()||!values_.contains(key))throw linaccess::VbaRuntimeError(3251,"Print event member is outside the read-only row");
        return values_.value(key);
    }
    void assign(std::string_view,const linaccess::VbaValue&) override{throw linaccess::VbaRuntimeError(3251,"Print event cannot change the report context");}
private:QMap<QString,linaccess::VbaValue> values_;QMap<QString,std::shared_ptr<ReportPrintControlObject>> controls_;
};
class ReportPrintReadHost final : public linaccess::VbaHost {
public:
    explicit ReportPrintReadHost(QMap<QString,linaccess::VbaValue> values,const QMap<QString,ReportEventAppearance>& controls):row_(std::make_shared<ReportPrintReadObject>(values,controls)),values_(std::move(values)){}
    ReportEventChanges changes()const{return row_->changes();}
    bool hasClassInstance() const override{return true;}
    int compareStrings(std::string_view left,std::string_view right,linaccess::VbaCompareMode mode) override{
        if(mode==linaccess::VbaCompareMode::Binary)return linaccess::VbaHost::compareStrings(left,right,mode);
        return QString::compare(QString::fromUtf8(left.data(),left.size()),QString::fromUtf8(right.data(),right.size()),Qt::CaseInsensitive);
    }
    std::string mapStringCase(std::string_view text,bool upper) override {return linaccess::accessMappedCase(text,upper);}
    std::optional<std::string> localizedExplicitNumber(std::string_view text) override {return linaccess::accessLocalizedExplicitNumber(text);}
    std::optional<std::string> localizedExplicitDate(std::string_view text) override {return linaccess::accessLocalizedExplicitDate(text);}
    bool hasInstanceIdentifier(std::string_view name) override{return values_.contains(key(name));}
    std::shared_ptr<linaccess::VbaObject> currentForm() override{return row_;}
    std::optional<linaccess::VbaValue> resolveIdentifier(std::string_view name,bool) override {
        if(values_.contains(key(name)))return values_.value(key(name));return {};
    }
    linaccess::VbaValue bracketValue(std::string_view name,bool) override{return fieldValue(name);}
    linaccess::VbaValue expressionValue(std::string_view name,bool) override{return fieldValue(name);}
    linaccess::VbaValue fieldValue(std::string_view name) override{return row_->member(name,{});}
    std::optional<std::string> field(std::string_view name) override{return fieldValue(name).asField();}
    void setField(std::string_view,std::optional<std::string>) override{refuse();}
    void setControlVisible(std::string_view name,bool visible) override{row_->setControlVisible(name,visible);}
    void message(std::string_view) override{refuse();}
    void saveRecord() override{refuse();}
private:
    static QString key(std::string_view name){return QString::fromUtf8(name.data(),name.size()).toCaseFolded();}
    static void refuse(){throw linaccess::VbaRuntimeError(3251,"Print event cannot change the native report or database");}
    std::shared_ptr<ReportPrintReadObject> row_;
    QMap<QString,linaccess::VbaValue> values_;
};
bool closedPrintExpression(const QString& expression,const QSet<QString>& names,bool format,const QSet<QString>& visibilityReads,const QSet<QString>& visiblePropertyReads,const QSet<QString>& fontReads,const QSet<QString>& geometryReads,QSet<QString>& geometryTargets,QSet<QString>& fontTargets) {
    if(expression.trimmed().isEmpty()||expression.size()>2048)return false;
    static const QRegularExpression token(R"lex(\G(?:\s+|("(?:[^"]|"")*")|(\[(?:[^\]]|\]\])+\])|([A-Za-z_][A-Za-z0-9_]*)|(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?|<>|<=|>=|[=<>+*/\^&!.,()\-]) )lex",QRegularExpression::ExtendedPatternSyntaxOption);
    static const QSet<QString> keywords{"cancel","me","currentrecord","true","false","null","empty","and","or","not","xor","mod","isnull","isempty","nz","iif","abs","len","ucase","lcase","trim","cdec","ccur","cint","clng"};
    qsizetype at=0;int count=0;
    static const QRegularExpression isVisible(R"(\GMe!([A-Za-z_][A-Za-z0-9_]*)\.IsVisible\b)",QRegularExpression::CaseInsensitiveOption);
    static const QRegularExpression visibleProperty(R"(\GMe!([A-Za-z_][A-Za-z0-9_]*)\.Visible\b)",QRegularExpression::CaseInsensitiveOption);
    static const QRegularExpression fontProperty(R"(\GMe!([A-Za-z_][A-Za-z0-9_]*)\.(?:FontName|FontSize|FontWeight|FontBold|FontItalic|FontUnderline)\b)",QRegularExpression::CaseInsensitiveOption);
    static const QRegularExpression fixedGeometry(R"(\GMe!([A-Za-z_][A-Za-z0-9_]*)\.(?:Left|Top|Width|Height|Section)\b)",QRegularExpression::CaseInsensitiveOption);
    while(at<expression.size()){
        const auto geometry=fixedGeometry.match(expression,at);
        if(geometry.hasMatch()&&geometry.capturedStart()==at){
            const auto key=geometry.captured(1).toCaseFolded();
            if(!geometryReads.contains(key)||++count>512)return false;
            geometryTargets.insert(key);at=geometry.capturedEnd();continue;
        }
        const auto visible=isVisible.match(expression,at);
        if(visible.hasMatch()&&visible.capturedStart()==at){
            if(format||!visibilityReads.contains(visible.captured(1).toCaseFolded())||++count>512)return false;
            at=visible.capturedEnd();continue;
        }
        const auto layoutVisible=visibleProperty.match(expression,at);
        if(layoutVisible.hasMatch()&&layoutVisible.capturedStart()==at){
            if(!visiblePropertyReads.contains(layoutVisible.captured(1).toCaseFolded())||++count>512)return false;
            at=layoutVisible.capturedEnd();continue;
        }
        const auto font=fontProperty.match(expression,at);
        if(font.hasMatch()&&font.capturedStart()==at){
            const auto key=font.captured(1).toCaseFolded();
            if(format||!fontReads.contains(key)||++count>512)return false;
            fontTargets.insert(key);at=font.capturedEnd();continue;
        }
        const auto match=token.match(expression,at);if(!match.hasMatch()||match.capturedStart()!=at||match.capturedEnd()<=at||++count>512)return false;
        if(!match.captured(2).isEmpty()){
            auto field=match.captured(2);field=field.mid(1,field.size()-2).replace("]]","]").toCaseFolded();
            if(!names.contains(field))return false;auto after=match.capturedEnd();while(after<expression.size()&&expression[after].isSpace())++after;if(after<expression.size()&&expression[after]=='(')return false;
        }
        if(!match.captured(3).isEmpty()){
            const auto word=match.captured(3).toCaseFolded();const bool eventIdentifier=format?word=="formatcount":(word=="printcount"||word=="page"||word=="pages");
            if(!eventIdentifier&&!keywords.contains(word)&&!names.contains(word))return false;
            // Do not turn a field identifier into an arbitrary function call.
            static const QSet<QString> pureCalls{"isnull","isempty","nz","iif","abs","len","ucase","lcase","trim","cdec","ccur","cint","clng"};
            auto after=match.capturedEnd();while(after<expression.size()&&expression[after].isSpace())++after;
            if(after<expression.size()&&expression[after]=='('&&!pureCalls.contains(word)&&!QSet<QString>{"and","or","not","xor","mod"}.contains(word))return false;
        }
        at=match.capturedEnd();
    }
    return true;
}
// Closed Access 2003 Page graphics: each supported command contains
// complete absolute twip coordinates, no mutable graphics cursor, and an
// optional literal OLE RGB color. No arbitrary VBA expression is evaluated.
struct PageCoordinate {
    qreal units{};bool fromEdge{};
    qreal value(qreal size,qreal pixelsPerUnit)const{return fromEdge?size-units*pixelsPerUnit:units*pixelsPerUnit;}
};
struct PageCondition {
    int modulo{},literal{};bool total{};QString comparison;
    bool matches(int page,int pages)const{
        const int left=modulo?page%modulo:page,right=total?pages:literal;
        if(comparison=="=")return left==right;if(comparison=="<>")return left!=right;
        if(comparison=="<")return left<right;if(comparison=="<=")return left<=right;
        if(comparison==">")return left>right;return left>=right;
    }
};
std::optional<PageCondition> parsePageCondition(const QString& source) {
    static const QRegularExpression expression(R"(^(?:Me\.)?Page(?:\s+Mod\s+([0-9]{1,5}))?\s*(<>|<=|>=|=|<|>)\s*((?:Me\.)?Pages|[0-9]{1,5})$)",QRegularExpression::CaseInsensitiveOption);
    const auto match=expression.match(source.trimmed());if(!match.hasMatch())return {};
    PageCondition result;result.comparison=match.captured(2);
    if(!match.captured(1).isEmpty()){result.modulo=match.captured(1).toInt();if(result.modulo<1||result.modulo>32767)return {};}
    result.total=match.captured(3).endsWith("Pages",Qt::CaseInsensitive);
    if(!result.total){result.literal=match.captured(3).toInt();if(result.literal>32767)return {};}
    return result;
}
struct PageDrawing {
    enum class Kind {Line,Border,Filled,Point,Circle,ScaleMode,CurrentX,CurrentY};
    PageCoordinate x1,y1,x2,y2;QColor color{Qt::black};Kind kind{Kind::Line};
    std::optional<PageCondition> condition;bool whenTrue{true};qreal radiusUnits{};int scaleMode{1};
    bool relativeStart{},relativeEnd{},omittedStart{};
    qreal arcStart{},arcSweep{};bool radiusAtStart{},radiusAtEnd{},partialCircle{};
};
struct PageProgram {QString sectionModule;QVector<PageDrawing> drawings;bool usesPages{};};
std::optional<PageDrawing> parsePageDrawing(const QString& line) {
    const auto flags=QRegularExpression::CaseInsensitiveOption;
    // Keep literal and edge-relative coordinates separate, and permit only
    // an explicit RGB triple or an ordinary 24-bit Access color Long.
    static const auto magnitude=QString(R"((?:[0-9]{1,6}(?:\.[0-9]{1,4})?|\.[0-9]{1,4}))");
    static const auto x=QString("(?:[+-]?")+magnitude+R"(|Me\.ScaleWidth(?:\s*-\s*)"+magnitude+")?)";
    static const auto y=QString("(?:[+-]?")+magnitude+R"(|Me\.ScaleHeight(?:\s*-\s*)"+magnitude+")?)";
    static const QRegularExpression setScale(R"(^Me\.ScaleMode\s*=\s*([1-7])$)",flags);
    if(const auto scale=setScale.match(line);scale.hasMatch()){PageDrawing command;command.kind=PageDrawing::Kind::ScaleMode;command.scaleMode=scale.captured(1).toInt();return command;}
    const auto coordinate=[](QString source)->PageCoordinate{
        source=source.trimmed();if(!source.startsWith("Me.",Qt::CaseInsensitive))return {source.toDouble(),false};
        const auto minus=source.indexOf('-');return {minus<0?0.0:source.mid(minus+1).trimmed().toDouble(),true};
    };
    static const QRegularExpression setX(QString(R"(^Me\.CurrentX\s*=\s*(?<value>)")+x+R"()\s*$)",flags);
    static const QRegularExpression setY(QString(R"(^Me\.CurrentY\s*=\s*(?<value>)")+y+R"()\s*$)",flags);
    if(const auto position=setX.match(line);position.hasMatch()){PageDrawing command;command.kind=PageDrawing::Kind::CurrentX;command.x1=coordinate(position.captured("value"));return command;}
    if(const auto position=setY.match(line);position.hasMatch()){PageDrawing command;command.kind=PageDrawing::Kind::CurrentY;command.y1=coordinate(position.captured("value"));return command;}
    static const QString color=R"((?:[0-9]{1,8}|RGB\s*\(\s*[0-9]{1,3}\s*,\s*[0-9]{1,3}\s*,\s*[0-9]{1,3}\s*\)))";
    static const QRegularExpression statement(QString(R"(^Me\.Line\s*(?:(?:(?<startStep>Step)\s*)?\(\s*(?<x1>)")+x+R"()\s*,\s*(?<y1>)"+y+
        R"()\s*\)\s*)?-\s*(?:(?<endStep>Step)\s*)?\(\s*(?<x2>)"+x+R"()\s*,\s*(?<y2>)"+y+
        R"()\s*\)\s*(?:,\s*(?<color>)"+color+R"()?\s*(?:,\s*(?<style>BF|B))?)?\s*$)",flags);
    static const QRegularExpression point(QString(R"(^Me\.PSet\s*(?:(?<startStep>Step)\s*)?\(\s*(?<x1>)")+x+R"()\s*,\s*(?<y1>)"+y+R"()\s*\)\s*(?:,\s*(?<color>)"+color+R"())?\s*$)",flags);
    static const QString angle=R"([+-]?(?:[0-9]{1,2}(?:\.[0-9]{1,9})?|\.[0-9]{1,9}))";
    static const QRegularExpression circle(QString(R"(^Me\.Circle\s*(?:(?<startStep>Step)\s*)?\(\s*(?<x1>)")+x+R"()\s*,\s*(?<y1>)"+y+R"()\s*\)\s*,\s*(?<radius>)"+magnitude+
        R"()\s*(?:,\s*(?<color>)"+color+R"()?\s*(?:,\s*(?<arcStart>)"+angle+R"()?\s*(?:,\s*(?<arcEnd>)"+angle+R"()?\s*(?:,\s*(?<aspect>)"+magnitude+R"())?)?)?)?\s*$)",flags);
    auto match=statement.match(line);auto kind=PageDrawing::Kind::Line;
    if(!match.hasMatch()){match=point.match(line);kind=PageDrawing::Kind::Point;}
    if(!match.hasMatch()){match=circle.match(line);kind=PageDrawing::Kind::Circle;}
    if(!match.hasMatch())return {};

    const auto x1=coordinate(match.captured("x1")),y1=coordinate(match.captured("y1"));
    PageDrawing command{x1,y1,kind==PageDrawing::Kind::Line?coordinate(match.captured("x2")):x1,kind==PageDrawing::Kind::Line?coordinate(match.captured("y2")):y1};
    command.kind=kind;
    if(kind==PageDrawing::Kind::Circle){
        command.radiusUnits=match.captured("radius").toDouble();
        if(command.radiusUnits<=0||line.trimmed().endsWith(',')||(!match.captured("aspect").isEmpty()&&match.captured("aspect").toDouble()!=1.0))return {};
        const qreal tau=2*std::acos(-1.0);
        const auto start=match.captured("arcStart"),end=match.captured("arcEnd");
        const auto first=start.isEmpty()?0.0:start.toDouble(),last=end.isEmpty()?tau:end.toDouble();
        if(std::abs(first)>tau||std::abs(last)>tau)return {};
        command.radiusAtStart=first<0;command.radiusAtEnd=last<0;
        command.arcStart=std::abs(first);command.arcSweep=std::abs(last)-command.arcStart;
        if(command.arcSweep<0)command.arcSweep+=tau;
        if(command.arcSweep<=0)return {};
        command.partialCircle=command.arcSweep<tau||command.radiusAtStart||command.radiusAtEnd;
    }
    command.relativeStart=!match.captured("startStep").isEmpty();
    command.relativeEnd=kind==PageDrawing::Kind::Line&&!match.captured("endStep").isEmpty();
    command.omittedStart=kind==PageDrawing::Kind::Line&&match.captured("x1").isEmpty();
    if((command.relativeStart&&(command.x1.fromEdge||command.y1.fromEdge))||(command.relativeEnd&&(command.x2.fromEdge||command.y2.fromEdge)))return {};
    const auto literal=match.captured("color").trimmed();
    if(!literal.isEmpty()){
        if(literal.startsWith("RGB",Qt::CaseInsensitive)){
            const QRegularExpression rgb(R"(^RGB\s*\(\s*([0-9]{1,3})\s*,\s*([0-9]{1,3})\s*,\s*([0-9]{1,3})\s*\)$)",flags);
            const auto parts=rgb.match(literal);if(!parts.hasMatch())return {};
            const int red=parts.captured(1).toInt(),green=parts.captured(2).toInt(),blue=parts.captured(3).toInt();
            if(red>255||green>255||blue>255)return {};command.color=QColor(red,green,blue);
        }else{
            bool valid=false;const auto value=literal.toUInt(&valid);if(!valid||value>0xffffff)return {};
            command.color=QColor(value&255,(value>>8)&255,(value>>16)&255);
        }
    }
    const auto style=kind==PageDrawing::Kind::Line?match.captured("style").toUpper():QString{};
    if(style=="B")command.kind=PageDrawing::Kind::Border;
    else if(style=="BF"){if(literal.isEmpty())return {};command.kind=PageDrawing::Kind::Filled;}
    return command;
}
std::optional<PageProgram> closedPageGraphicsModule(const QString& module) {
    if(module.size()>16384||module.contains(QChar(0)))return {};
    const auto flags=QRegularExpression::CaseInsensitiveOption;
    const QRegularExpression header(R"(^(?:(?:Private|Public)\s+)?Sub\s+Report_Page\s*\(\s*\)\s*$)",flags);
    const QRegularExpression end(R"(^End\s+Sub$)",flags);
    QStringList rest;bool active=false,seen=false;PageProgram program;
    static const QRegularExpression conditional(R"(^If\s+(.+?)\s+Then(?:\s+(.*))?$)",flags);
    static const QRegularExpression elseLine(R"(^Else$)",flags),endIf(R"(^End\s+If$)",flags);
    std::optional<PageCondition> block;bool whenTrue=true;int branchCommands=0,conditions=0;
    const auto append=[&](const QString& line,const std::optional<PageCondition>& condition,bool polarity){
        if(program.drawings.size()>=32)return false;
        auto drawing=parsePageDrawing(line);if(!drawing)return false;
        drawing->condition=condition;drawing->whenTrue=polarity;program.drawings.append(*drawing);return true;
    };
    for(const auto& raw:module.split('\n')){
        const auto line=raw.trimmed();
        if(!active){
            if(header.match(line).hasMatch()){if(seen)return {};seen=true;active=true;}
            else rest.append(raw);
        }else if(!line.isEmpty()&&!line.startsWith(QChar(39))){
            if(end.match(line).hasMatch()){if(block||program.drawings.isEmpty())return {};active=false;continue;}
            if(elseLine.match(line).hasMatch()){
                if(!block||!whenTrue||!branchCommands)return {};whenTrue=false;branchCommands=0;continue;
            }
            if(endIf.match(line).hasMatch()){
                if(!block||!branchCommands)return {};block.reset();branchCommands=0;whenTrue=true;continue;
            }
            const auto part=conditional.match(line);
            if(part.hasMatch()){
                if(block||++conditions>16)return {};
                const auto condition=parsePageCondition(part.captured(1));if(!condition)return {};
                program.usesPages|=condition->total;
                const auto tail=part.captured(2).trimmed();
                if(tail.isEmpty()){block=condition;whenTrue=true;branchCommands=0;}
                else if(!append(tail,condition,true))return {};
                continue;
            }
            if(!append(line,block,whenTrue))return {};
            if(block)++branchCommands;
        }
    }
    if(!seen||active)return {};
    program.sectionModule=rest.join('\n');return program;
}
bool recordPageGraphics(QPicture& picture,const QVector<PageDrawing>& drawings,qreal width,qreal height,int sourcePage,int pages){
    if(sourcePage<1||sourcePage>pages||pages>32767)return false;
    if(!std::isfinite(width)||!std::isfinite(height)||width<=2||height<=2||width>10000||height>10000)return false;
    struct Paint {QRectF rectangle;QColor color;QPainterPath path;};
    QVector<Paint> paints;
    // Do not guess the incoming CurrentX/Y from section events. Once this
    // selected Page program has assigned both axes or drawn an absolute
    // point, its cursor is known. Access 2003 defines the Line ending point relative to the
    // resolved start, and PSet/Circle Step relative to the current point.
    std::optional<qreal> currentX,currentY;
    qreal scaleX=1.0/15.0,scaleY=scaleX;
    for(const auto& command:drawings){
        if(command.condition&&command.condition->matches(sourcePage,pages)!=command.whenTrue)continue;
        if(command.kind==PageDrawing::Kind::ScaleMode){
            // The Qt report coordinate canvas uses 96 logical pixels/inch.
            // Access 2003 defines the standard modes, including different
            // horizontal and vertical character units. The physical cursor
            // stays in place while the coordinate magnitudes change.
            switch(command.scaleMode){
                case 1:scaleX=scaleY=1.0/15.0;break;
                case 2:scaleX=scaleY=96.0/72.0;break;
                case 3:scaleX=scaleY=1;break;
                case 4:scaleX=8;scaleY=16;break;
                case 5:scaleX=scaleY=96;break;
                case 6:scaleX=scaleY=96.0/25.4;break;
                case 7:scaleX=scaleY=96.0/2.54;break;
                default:return false;
            }
            continue;
        }
        if(command.kind==PageDrawing::Kind::CurrentX||command.kind==PageDrawing::Kind::CurrentY){
            const bool x=command.kind==PageDrawing::Kind::CurrentX;
            const auto value=x?command.x1.value(width,scaleX):command.y1.value(height,scaleY);
            if(!std::isfinite(value)||value<0||value>(x?width:height))return false;
            if(x)currentX=value;else currentY=value;
            continue;
        }
        qreal x1=command.x1.value(width,scaleX),y1=command.y1.value(height,scaleY);
        if(command.relativeStart||command.omittedStart){
            if(!currentX||!currentY)return false;
            if(command.omittedStart){x1=*currentX;y1=*currentY;}
            else{x1+=*currentX;y1+=*currentY;}
        }
        const bool line=command.kind==PageDrawing::Kind::Line||command.kind==PageDrawing::Kind::Border||command.kind==PageDrawing::Kind::Filled;
        qreal x2=line?command.x2.value(width,scaleX):x1,y2=line?command.y2.value(height,scaleY):y1;
        if(command.relativeEnd){x2+=x1;y2+=y1;}
        if(qMin(x1,x2)<0||qMin(y1,y2)<0||qMax(x1,x2)>width||qMax(y1,y2)>height)return false;
        currentX=x2;currentY=y2;
        const qreal left=qMin(x1,x2),right=qMax(x1,x2),top=qMin(y1,y2),bottom=qMax(y1,y2);
        const auto add=[&](QRectF rectangle){paints.append({rectangle,command.color,{}});};
        const auto addPath=[&](QPainterPath path){paints.append({{},command.color,std::move(path)});};
        if(command.kind==PageDrawing::Kind::Point){
            add(QRectF(qBound(0.0,x1-0.5,width-1),qBound(0.0,y1-0.5,height-1),1,1));
        }else if(command.kind==PageDrawing::Kind::Circle){
            if(scaleX!=scaleY)return false; // Nonuniform character-mode circle radius is not established.
            const qreal radius=command.radiusUnits*scaleX;
            if(radius<=1||x1-radius-0.5<0||y1-radius-0.5<0||x1+radius+0.5>width||y1+radius+0.5>height)return false;
            if(command.partialCircle){
                // Positive Access angles advance counterclockwise from the
                // positive x axis. Negative endpoint denotes the same angle
                // plus its own radius; transparent FillStyle remains in force.
                const qreal degrees=180/std::acos(-1.0);
                const QPointF center(x1,y1),start(x1+radius*std::cos(command.arcStart),y1-radius*std::sin(command.arcStart));
                QPainterPath outline;
                if(command.radiusAtStart){outline.moveTo(center);outline.lineTo(start);}
                else outline.moveTo(start);
                outline.arcTo(QRectF(x1-radius,y1-radius,2*radius,2*radius),command.arcStart*degrees,command.arcSweep*degrees);
                if(command.radiusAtEnd)outline.lineTo(center);
                QPainterPathStroker stroker;stroker.setWidth(1);stroker.setCapStyle(Qt::FlatCap);stroker.setJoinStyle(Qt::MiterJoin);
                const auto shape=stroker.createStroke(outline);if(shape.isEmpty())return false;
                addPath(shape);
            }else{
                QPainterPath ring;ring.setFillRule(Qt::OddEvenFill);
                ring.addEllipse(QPointF(x1,y1),radius+0.5,radius+0.5);
                ring.addEllipse(QPointF(x1,y1),radius-0.5,radius-0.5);
                addPath(std::move(ring));
            }
        }else if(command.kind==PageDrawing::Kind::Line){
            if(left==right&&bottom>top)add(QRectF(qBound(0.0,left-0.5,width-1),top,1,bottom-top));
            else if(top==bottom&&right>left)add(QRectF(left,qBound(0.0,top-0.5,height-1),right-left,1));
            else if(left<right&&top<bottom){
                const auto dx=x2-x1,dy=y2-y1,length=std::hypot(dx,dy);
                if(!std::isfinite(length)||length<=0)return false;
                const QPointF offset(-dy/(2*length),dx/(2*length)),start(x1,y1),end(x2,y2);
                QPainterPath stroke;stroke.addPolygon(QPolygonF{start+offset,end+offset,end-offset,start-offset});stroke.closeSubpath();
                QPainterPath printable;printable.addRect(QRectF(0,0,width,height));
                auto clipped=stroke.intersected(printable);if(clipped.isEmpty())return false;
                addPath(std::move(clipped));
            }else return false; // Degenerate Line is not inferred as PSet.
        }else{
            if(right-left<=2||bottom-top<=2)return false;
            if(command.kind==PageDrawing::Kind::Filled)add(QRectF(left,top,right-left,bottom-top));
            else{
                add(QRectF(left,top,right-left,1));add(QRectF(left,bottom-1,right-left,1));
                add(QRectF(left,top+1,1,bottom-top-2));add(QRectF(right-1,top+1,1,bottom-top-2));
            }
        }
    }
    if(paints.isEmpty())return true;
    // Filled edge strips avoid cosmetic-pen state on a blank first PDF page.
    QPainter overlay(&picture);if(!overlay.isActive())return false;
    for(const auto& paint:paints)if(paint.path.isEmpty())overlay.fillRect(paint.rectangle,paint.color);else overlay.fillPath(paint.path,paint.color);
    return overlay.end();
}
bool closedPageOnlyRemainder(const QString& module) {
    const auto flags=QRegularExpression::CaseInsensitiveOption;
    const QRegularExpression option(R"(^Option\s+(?:Explicit|Compare\s+(?:Database|Binary|Text))$)",flags);
    const QRegularExpression attribute(R"attr(^Attribute\s+VB_Name\s*=\s*"[^"]*"$)attr",flags);
    for(const auto& raw:module.split('\n')){
        const auto line=raw.trimmed();
        if(!line.isEmpty()&&!line.startsWith(QChar(39))&&!option.match(line).hasMatch()&&!attribute.match(line).hasMatch())return false;
    }
    return true;
}
bool closedReportProcedures(const QString& module,const QStringList& printHandlers,const QStringList& formatHandlers,const QSet<QString>& names,const QSet<QString>& fontControls,const QMap<QString,QSet<QString>>& fontsByHandler,const QSet<QString>& visibilityControls,const QMap<QString,QSet<QString>>& visibilityWritesByHandler,const QSet<QString>& visibilityReads,const QMap<QString,QSet<QString>>& visibilityReadsByHandler,const QSet<QString>& visiblePropertyReads,const QMap<QString,QSet<QString>>& visiblePropertyReadsByHandler,const QSet<QString>& isVisibleWriteControls,const QMap<QString,QSet<QString>>& isVisibleWritesByHandler,const QSet<QString>& geometryReads,const QSet<QString>& geometryWriteControls,const QMap<QString,QSet<QString>>& geometryReadsByHandler,const QMap<QString,QSet<QString>>& geometryWritesByHandler,QSet<QString>& geometryTargets,QSet<QString>& geometryWriteTargets,QSet<QString>& isVisibleWriteTargets,QSet<QString>& fontTargets,QSet<QString>& formatVisibility,QSet<QString>& printVisibility) {
    if(module.size()>16384||module.contains(QChar(0)))return false;
    const auto flags=QRegularExpression::CaseInsensitiveOption;
    const auto header=[&](const QString& handler,const QString& countName){
        return QRegularExpression(QStringLiteral(R"(^(?:Private\s+|Public\s+)?Sub\s+)")+QRegularExpression::escape(handler)+
            QStringLiteral(R"(\s*\(\s*(?:ByRef\s+)?Cancel\s+As\s+Integer\s*,\s*(?:(?:ByRef|ByVal)\s+)?)")+countName+
            QStringLiteral(R"(\s+As\s+Integer\s*\)$)"),flags);
    };
    QMap<QString,QRegularExpression> printHeaders,formatHeaders;
    const QRegularExpression identifier("^[A-Za-z_][A-Za-z0-9_]*$");
    for(const auto& handler:printHandlers){
        if(!identifier.match(handler).hasMatch()||printHeaders.contains(handler.toCaseFolded()))return false;
        printHeaders.insert(handler.toCaseFolded(),header(handler,"PrintCount"));
    }
    for(const auto& handler:formatHandlers){
        if(!identifier.match(handler).hasMatch()||printHeaders.contains(handler.toCaseFolded())||formatHeaders.contains(handler.toCaseFolded()))return false;
        formatHeaders.insert(handler.toCaseFolded(),header(handler,"FormatCount"));
    }
    static const QRegularExpression option(R"( ^Option\s+(?:Explicit|Compare\s+(?:Database|Binary|Text))$ )",flags|QRegularExpression::ExtendedPatternSyntaxOption);
    static const QRegularExpression attribute(R"attr(^Attribute\s+VB_Name\s*=\s*"[^"]*"$)attr",flags);
    static const QRegularExpression assignment(R"(^Cancel\s*=\s*(.+)$)",flags);
    static const QRegularExpression conditional(R"(^(?:If|ElseIf)\s+(.+)\s+Then\s*(.*)$)",flags);
    static const QRegularExpression fontAssignment(R"(^Me!([A-Za-z_][A-Za-z0-9_]*)\.(FontName|FontSize|FontWeight|FontBold|FontItalic|FontUnderline)\s*=\s*(.+)$)",flags);
    static const QRegularExpression geometryAssignment(R"(^Me!([A-Za-z_][A-Za-z0-9_]*)\.(Left|Top|Width|Height)\s*=\s*(.+)$)",flags);
    static const QRegularExpression isVisibleAssignment(R"(^Me!([A-Za-z_][A-Za-z0-9_]*)\.IsVisible\s*=\s*(.+)$)",flags);
    static const QRegularExpression visibilityAssignment(R"(^Me!([A-Za-z_][A-Za-z0-9_]*)\.Visible\s*=\s*(.+)$)",flags);
    bool active=false,format=false,stylingPrefix=false;QString activePrint,activeFormat;QSet<QString> printed,formatted;
    QStringList lines;for(auto line:module.split('\n')){line=line.trimmed();if(!line.isEmpty()&&!line.startsWith(QChar(39)))lines.append(line);}
    if(lines.size()>128)return false;
    for(qsizetype index=0;index<lines.size();++index){
        const auto line=lines[index];
        if(!active){
            if(printed.isEmpty()&&formatted.isEmpty()&&(option.match(line).hasMatch()||attribute.match(line).hasMatch()))continue;
            for(auto it=printHeaders.cbegin();it!=printHeaders.cend();++it)if(!printed.contains(it.key())&&it.value().match(line).hasMatch()){
                active=true;format=false;stylingPrefix=true;activePrint=it.key();break;
            }
            if(active)continue;
            for(auto it=formatHeaders.cbegin();it!=formatHeaders.cend();++it)if(!formatted.contains(it.key())&&it.value().match(line).hasMatch()){
                active=true;format=true;stylingPrefix=true;activeFormat=it.key();break;
            }
            if(active)continue;
            return false;
        }
        const auto handler=format?activeFormat:activePrint;
        const auto allowedGeometryReads=geometryReadsByHandler.isEmpty()?geometryReads:geometryReadsByHandler.value(handler);
        const auto allowedVisibilityReads=visibilityReadsByHandler.isEmpty()?visibilityReads:visibilityReadsByHandler.value(handler);
        const auto allowedVisiblePropertyReads=visiblePropertyReadsByHandler.isEmpty()?visiblePropertyReads:visiblePropertyReadsByHandler.value(handler);
        const auto allowedFontReads=fontsByHandler.isEmpty()?fontControls:fontsByHandler.value(handler);
        const auto expressionAllowed=[&](const QString& expression){
            return closedPrintExpression(expression,names,format,allowedVisibilityReads,allowedVisiblePropertyReads,allowedFontReads,allowedGeometryReads,geometryTargets,fontTargets);
        };
        const auto acceptFont=[&](const QRegularExpressionMatch& styling){
            return styling.hasMatch()&&!format&&allowedFontReads.contains(styling.captured(1).toCaseFolded())&&expressionAllowed(styling.captured(3));
        };
        const auto styling=fontAssignment.match(line);
        if(styling.hasMatch()){
            if(!stylingPrefix||!acceptFont(styling))return false;
            fontTargets.insert(styling.captured(1).toCaseFolded());continue;
        }
        const auto acceptGeometry=[&](const QRegularExpressionMatch& match) {
            const auto control=match.captured(1).toCaseFolded();
            return match.hasMatch()&&format&&geometryWriteControls.contains(control)&&
                (geometryWritesByHandler.isEmpty()||geometryWritesByHandler.value(handler).contains(control))&&
                expressionAllowed(match.captured(3));
        };
        const auto geometry=geometryAssignment.match(line);
        if(geometry.hasMatch()) {
            if(!stylingPrefix||!acceptGeometry(geometry))return false;
            const auto control=geometry.captured(1).toCaseFolded();
            geometryTargets.insert(control);geometryWriteTargets.insert(control);continue;
        }
        const auto isVisible=isVisibleAssignment.match(line);
        if(isVisible.hasMatch()) {
            const auto control=isVisible.captured(1).toCaseFolded();
            if(format||!stylingPrefix||!isVisibleWriteControls.contains(control)||
                (!isVisibleWritesByHandler.isEmpty()&&!isVisibleWritesByHandler.value(handler).contains(control))||
                !expressionAllowed(isVisible.captured(2)))return false;
            isVisibleWriteTargets.insert(control);continue;
        }
        const auto visible=visibilityAssignment.match(line);
        const auto acceptVisibility=[&](const QRegularExpressionMatch& match){
            return match.hasMatch()&&visibilityControls.contains(match.captured(1).toCaseFolded())&&
                (visibilityWritesByHandler.isEmpty()||(format&&visibilityWritesByHandler.value(handler).contains(match.captured(1).toCaseFolded())))&&expressionAllowed(match.captured(2));
        };
        if(visible.hasMatch()){
            if(!stylingPrefix||!acceptVisibility(visible))return false;
            (format?formatVisibility:printVisibility).insert(visible.captured(1).toCaseFolded());continue;
        }
        // A complete If/Else assignment to the same control also proves
        // a per-record result, without carrying forward a prior row's state.
        const auto branch=conditional.match(line);
        if(stylingPrefix&&line.startsWith("If ",Qt::CaseInsensitive)&&branch.hasMatch()&&branch.captured(2).trimmed().isEmpty()&&index+4<lines.size()){
            const auto first=visibilityAssignment.match(lines[index+1]),second=visibilityAssignment.match(lines[index+3]);
            if(acceptVisibility(first)&&acceptVisibility(second)&&first.captured(1).compare(second.captured(1),Qt::CaseInsensitive)==0&&
               lines[index+2].compare("Else",Qt::CaseInsensitive)==0&&lines[index+4].compare("End If",Qt::CaseInsensitive)==0&&
               expressionAllowed(branch.captured(1))){
                (format?formatVisibility:printVisibility).insert(first.captured(1).toCaseFolded());index+=4;continue;
            }
            const auto firstFont=fontAssignment.match(lines[index+1]),secondFont=fontAssignment.match(lines[index+3]);
            if(acceptFont(firstFont)&&acceptFont(secondFont)&&
                firstFont.captured(1).compare(secondFont.captured(1),Qt::CaseInsensitive)==0&&
                firstFont.captured(2).compare(secondFont.captured(2),Qt::CaseInsensitive)==0&&
                lines[index+2].compare("Else",Qt::CaseInsensitive)==0&&lines[index+4].compare("End If",Qt::CaseInsensitive)==0&&expressionAllowed(branch.captured(1))) {
                fontTargets.insert(firstFont.captured(1).toCaseFolded());index+=4;continue;
            }
            const auto firstGeometry=geometryAssignment.match(lines[index+1]),secondGeometry=geometryAssignment.match(lines[index+3]);
            if(acceptGeometry(firstGeometry)&&acceptGeometry(secondGeometry)&&
                firstGeometry.captured(1).compare(secondGeometry.captured(1),Qt::CaseInsensitive)==0&&
                firstGeometry.captured(2).compare(secondGeometry.captured(2),Qt::CaseInsensitive)==0&&
                lines[index+2].compare("Else",Qt::CaseInsensitive)==0&&lines[index+4].compare("End If",Qt::CaseInsensitive)==0&&
                expressionAllowed(branch.captured(1))) {
                const auto control=firstGeometry.captured(1).toCaseFolded();
                geometryTargets.insert(control);geometryWriteTargets.insert(control);index+=4;continue;
            }

        }
        // Every style assignment is unconditional or proved complete in both branches,
        // before any exit; its value cannot inherit a previous record's style.
        stylingPrefix=false;
        if(line.compare("End Sub",Qt::CaseInsensitive)==0){active=false;if(format)formatted.insert(activeFormat);else printed.insert(activePrint);continue;}
        if(line.compare("Else",Qt::CaseInsensitive)==0||line.compare("End If",Qt::CaseInsensitive)==0||line.compare("Exit Sub",Qt::CaseInsensitive)==0)continue;
        const auto assign=assignment.match(line);if(assign.hasMatch()){if(!expressionAllowed(assign.captured(1)))return false;continue;}
        const auto condition=conditional.match(line);if(!condition.hasMatch()||!expressionAllowed(condition.captured(1)))return false;
        const auto action=condition.captured(2).trimmed();
        if(!action.isEmpty()){const auto local=assignment.match(action);if(!local.hasMatch()||!expressionAllowed(local.captured(1)))return false;}
    }
    for(const auto& key:isVisibleWriteTargets)if(printVisibility.contains(key)||formatVisibility.contains(key))return false;
    return !active&&printed.size()==printHeaders.size()&&formatted.size()==formatHeaders.size();
}

// The whole-report page-break guard must detect indirect report Controls
// access, but an explicitly bound traversal of Application.CommandBars
// is not such access. Accept only the closed native command-bar loop
// shape, with no assignments/rebinding inside it. All other Controls
// references continue to block the static page-break conversion.
bool reportUsesIndirectControls(const QString& source) {
    static const QRegularExpression controls(R"word(\bControls\b)word",QRegularExpression::CaseInsensitiveOption);
    if(!controls.match(source).hasMatch())return false;
    static const QRegularExpression commandBarLoop(R"cmd(^[ \t]*For[ \t]+Each[ \t]+(?<bar>[A-Za-z_][A-Za-z0-9_]*)[ \t]+In[ \t]+Application\.CommandBars[ \t]*\n[ \t]*If[ \t]+\k<bar>\.Name[ \t]*=[ \t]*"(?:[^"\n]|"")*"[ \t]+Then[ \t]*\n[ \t]*For[ \t]+Each[ \t]+(?<ctl>[A-Za-z_][A-Za-z0-9_]*)[ \t]+In[ \t]+\k<bar>\.Controls[ \t]*\n[ \t]*If[ \t]+\k<ctl>\.Caption[ \t]*<>[ \t]*"(?:[^"\n]|"")*"[ \t]+Then[ \t]*\n[ \t]*\k<ctl>\.Visible[ \t]*=[ \t]*False[ \t]*\n[ \t]*End[ \t]+If[ \t]*\n[ \t]*Next[ \t]+\k<ctl>[ \t]*\n[ \t]*Exit[ \t]+For[ \t]*\n[ \t]*End[ \t]+If[ \t]*\n[ \t]*Next[ \t]+\k<bar>[ \t]*$)cmd",QRegularExpression::CaseInsensitiveOption|QRegularExpression::MultilineOption);
    QString remaining=source;remaining.replace("\r\n","\n");remaining.replace('\r','\n');
    // Match only the entire closed block, and never modify the live VBA.
    remaining.remove(commandBarLoop);
    // A shadowed/rebound Application object is not proof of the real
    // command-bar collection. Permit only these exact native toolbar
    // visibility/enable statements elsewhere; any other mention of
    // Application or Controls retains the conservative guard.
    static const QRegularExpression toolbarSetting(R"cmd(^[ \t]*Application\.CommandBars\("(?:[^"\n]|"")*"\)\.(?:Visible|Enabled)[ \t]*=[ \t]*(?:True|False)[ \t]*$)cmd",QRegularExpression::CaseInsensitiveOption|QRegularExpression::MultilineOption);
    remaining.remove(toolbarSetting);
    static const QRegularExpression application(R"word(\bApplication\b)word",QRegularExpression::CaseInsensitiveOption);
    return controls.match(remaining).hasMatch()||application.match(remaining).hasMatch();
}

QString missingReportGroupSettings(const linaccess::AccessFormLayout& layout) {
    QStringList names;
    for(int index=0;index<layout.reportGroups.size();++index) {
        const auto& group=layout.reportGroups[index];
        if(group.controlSource.value_or(QString{}).trimmed().isEmpty())continue;
        if(linaccess::nativeReportSortOnlyLevel(layout,index))continue;
        if(!group.sortOrder) names.append("SortOrder");
        if(!group.groupOn) names.append("GroupOn");
        if(!group.groupInterval) names.append("GroupInterval");
        if(!group.keepTogether) names.append("KeepTogether");
        if(!group.groupHeader) names.append("GroupHeader");
        if(!group.groupFooter) names.append("GroupFooter");
    }
    for(const auto& band:layout.reportGroupSections) if(!band.levelProven) names.append("BreakLevel");
    names.removeDuplicates();
    if(names.isEmpty()) return {};
    return QString("Der Bericht kann nicht gedruckt werden. Im Layout fehlen Angaben zur Gruppierung (%1).").arg(names.join(", "));
}

class NativeReportPageView final : public QWidget {
public:
    NativeReportPageView(std::function<bool(QPrinter&)> render,std::function<void()> changed,
                         std::function<void()> refreshRequested,QWidget* parent)
        : QWidget(parent),printer_(QPrinter::HighResolution) {
        setObjectName("access-report-page-view");
        auto* layout=new QVBoxLayout(this);
        auto* navigation=new QHBoxLayout;
        auto* previous=new QPushButton("Zurück",this);
        auto* next=new QPushButton("Weiter",this);
        auto* number=new QSpinBox(this); number->setRange(1,32767); number->setKeyboardTracking(false);
        number->setObjectName("access-report-page-number");
        auto* total=new QLabel(this);
        auto* smaller=new QPushButton("−",this);
        auto* larger=new QPushButton("+",this);
        smaller->setAccessibleName("Verkleinern"); larger->setAccessibleName("Vergrößern");
        auto* refresh=new QPushButton("Aktualisieren",this);
        for (auto* button:{previous,next}) navigation->addWidget(button);
        navigation->addWidget(number); navigation->addWidget(total); navigation->addStretch();
        navigation->addWidget(smaller); navigation->addWidget(larger); navigation->addWidget(refresh);
        layout->addLayout(navigation);
        pages_=new QPrintPreviewWidget(&printer_,this);
        pages_->setObjectName("access-report-pages");
        layout->addWidget(pages_,1);
        auto* pageNumberKey=new QShortcut(QKeySequence(Qt::Key_F5),this);
        pageNumberKey->setContext(Qt::WidgetWithChildrenShortcut);
        connect(pageNumberKey,&QShortcut::activated,number,[number] { number->setFocus(); number->selectAll(); });
        auto* zoomKey=new QShortcut(QKeySequence(Qt::Key_Z),this);
        zoomKey->setContext(Qt::WidgetWithChildrenShortcut);
        connect(zoomKey,&QShortcut::activated,pages_,[this] {
            if(pages_->zoomMode()==QPrintPreviewWidget::CustomZoom) pages_->setZoomMode(QPrintPreviewWidget::FitInView);
            else pages_->setZoomFactor(1.0);
        });
        if(auto* surface=pages_->findChild<QGraphicsView*>()) {
            const std::pair<Qt::Key,int> commands[]{{Qt::Key_PageDown,1},{Qt::Key_Down,1},{Qt::Key_PageUp,-1},{Qt::Key_Up,-1}};
            for(const auto& [key,direction]:commands) {
                auto* shortcut=new QShortcut(QKeySequence(key),surface);
                shortcut->setContext(Qt::WidgetWithChildrenShortcut);
                shortcut->setEnabled(pages_->zoomMode()==QPrintPreviewWidget::FitInView);
                pageKeys_.append(shortcut);
                connect(shortcut,&QShortcut::activated,pages_,[this,direction] {
                    pages_->setCurrentPage(qBound(1,pages_->currentPage()+direction,qMax(1,pages_->pageCount())));
                });
            }
        }
        connect(pages_,&QPrintPreviewWidget::paintRequested,this,[this,render](QPrinter* printer) {
            setProperty("la_report_pages_valid",false);
            if(property("la_page_setup_error").toString().isEmpty()) setProperty("la_report_pages_valid",render(*printer));
        });
        connect(pages_,&QPrintPreviewWidget::previewChanged,this,[this,previous,next,number,total,changed] {
            const int count=pages_->pageCount(),page=pages_->currentPage();
            for(const auto& key:pageKeys_) if(key) key->setEnabled(pages_->zoomMode()==QPrintPreviewWidget::FitInView);
            const QSignalBlocker blocked(number);
            number->setMaximum(qMax(1,count)); number->setValue(qMax(1,page));
            total->setText("von "+QString::number(count));
            previous->setEnabled(page>1); next->setEnabled(page<count);
            changed();
        });
        connect(previous,&QPushButton::clicked,pages_,[this] { pages_->setCurrentPage(pages_->currentPage()-1); });
        connect(next,&QPushButton::clicked,pages_,[this] { pages_->setCurrentPage(pages_->currentPage()+1); });
        connect(number,&QSpinBox::valueChanged,pages_,&QPrintPreviewWidget::setCurrentPage);
        connect(smaller,&QPushButton::clicked,pages_,[this] { pages_->zoomOut(); });
        connect(larger,&QPushButton::clicked,pages_,[this] { pages_->zoomIn(); });
        connect(refresh,&QPushButton::clicked,this,[refreshRequested] { refreshRequested(); });
    }
    ~NativeReportPageView() override { delete pages_; } // printer outlives its preview.
    QPageLayout pageLayout() const { return printer_.pageLayout(); }
    bool setPageLayout(const QPageLayout& layout) { return printer_.setPageLayout(layout); }
    bool setupPage(bool canSave,const std::function<void(const QPageLayout&,std::optional<linaccess::AccessReportPrinterSelection>)>& save,
                   std::optional<linaccess::AccessReportPrinterSelection> selection={},QStringList available={},bool imported=false,
                   bool requirePaper=false,std::optional<QMarginsF> importedMargins={},std::optional<int> importedOrientation={}) {
        const auto previous=printer_.pageLayout();
        NativeReportPageSetupDialog dialog(previous,this,canSave,selection,available,requirePaper,importedMargins,importedOrientation);
        if(dialog.exec()!=QDialog::Accepted) return false;
        if(!printer_.setPageLayout(dialog.pageLayout())) {
            printer_.setPageLayout(previous);
            QMessageBox::warning(this,"Seite einrichten","Der Drucker kann diese Seiteneinrichtung nicht übernehmen."); return false;
        }
        try { if(dialog.saveToDesign()) save(dialog.pageLayout(),dialog.printerSelection()); }
        catch(...) { printer_.setPageLayout(previous); throw; }
        setProperty("la_page_setup_error",QString());
        setProperty("la_page_setup_origin",dialog.saveToDesign()?(imported?"imported_local_design":"native_design"):"manual");
        refreshPages(); return true;
    }
    bool refreshPages() {
        setProperty("la_report_pages_valid",false);
        pages_->updatePreview();
        return property("la_report_pages_valid").toBool() && pages_->pageCount()>0;
    }
private:
    QPrinter printer_;
    QPrintPreviewWidget* pages_{};
    QVector<QPointer<QShortcut>> pageKeys_;
};
bool applyReportPageLayout(QWidget* view,QPrinter& printer) {
    const auto* pages=dynamic_cast<NativeReportPageView*>(view);
    return !pages || (pages->property("la_page_setup_error").toString().isEmpty() && printer.setPageLayout(pages->pageLayout()));
}
QString reportOutputFailure(const QWidget* document,const QString& fallback) {
    const auto specific=document->property("la_report_output_error").toString();
    return specific.isEmpty()?fallback:specific;
}
void synchronizeReportView(QWidget* document,NativeReportPageView* pages) {
    auto* tabs=document->findChild<QTabWidget*>("access-report-view-tabs");
    auto* notice=document->findChild<QLabel*>("access-report-view-notice");
    auto* view=pages ? pages->findChild<QPrintPreviewWidget*>("access-report-pages") : nullptr;
    if (!tabs || !notice || !view) return;
    const bool valid=pages->property("la_report_pages_valid").toBool() && view->pageCount()>0;
    const auto pageError=pages->property("la_page_setup_error").toString();
    const auto groupingError=pages->property("la_grouping_error").toString();
    if(!pageError.isEmpty()) notice->setText(pageError+" Öffnen Sie Seite einrichten, um gültige Einstellungen zu wählen.");
    else if(!groupingError.isEmpty()) notice->setText(groupingError);
    else notice->setText(reportOutputFailure(document,"Nur Layoutansicht: Die vollständige Berichtsausgabe ist für dieses Layout noch nicht unterstützt."));
    tabs->setTabEnabled(0,valid); notice->setVisible(!valid);
    if (!valid) { tabs->setProperty("la_report_fallback",true); tabs->setCurrentIndex(1); }
    else if (tabs->property("la_report_fallback").toBool()) {
        tabs->setProperty("la_report_fallback",false); tabs->setCurrentIndex(0);
    }
}
}

void AccessFormPreview::buildReportPageView(QVBoxLayout* layout,QWidget* layoutView) {
    if (reportPageView_ || closed_ || openCancelled_ || layout_.kind!=linaccess::AccessDocumentKind::Report) return;
    auto* holder=new QWidget(this);
    auto* old=layout->replaceWidget(layoutView,holder); delete old;
    auto* content=new QVBoxLayout(holder); content->setContentsMargins(0,0,0,0);
    auto* notice=new QLabel("Nur Layoutansicht: Die vollständige Berichtsausgabe ist für dieses Layout noch nicht unterstützt.",holder);
    notice->setObjectName("access-report-view-notice"); notice->setWordWrap(true);
    content->addWidget(notice);
    auto* tabs=new QTabWidget(holder); tabs->setObjectName("access-report-view-tabs");
    content->addWidget(tabs,1);
    auto* pages=new NativeReportPageView([this](QPrinter& printer) { return renderReport(printer); },
        [this] {
            if (!reportAggregateCaching_ && !closed_) {
                synchronizeReportView(this,dynamic_cast<NativeReportPageView*>(reportPageView_.data()));
                refreshCalculatedControls();
            }
        },[this] { refreshReportPageView(); },tabs);
    reportPageView_=pages;
    pages->setProperty("la_grouping_error",missingReportGroupSettings(layout_));
    try {
        if(property("la_imported_report_page_error").toBool()) {
            pages->setProperty("la_page_setup_error","Die lokale Seiteneinrichtung des importierten Berichts ist ungültig.");
        } else if(const auto chosen=property("la_imported_report_chosen_layout");chosen.isValid()) {
            if(!pages->setPageLayout(chosen.value<QPageLayout>()))pages->setProperty("la_page_setup_error","Die gespeicherte Seiteneinrichtung kann nicht übernommen werden.");
            else pages->setProperty("la_page_setup_origin","imported_local_design");
        } else if(const auto saved=linaccess::report_page_store::load(db_,formName_);saved) {
            if(!pages->setPageLayout(*saved))pages->setProperty("la_page_setup_error","Die gespeicherte Seiteneinrichtung kann nicht übernommen werden.");
            else pages->setProperty("la_page_setup_origin","native_design");
        } else if(const auto imported=property("la_access_imported_page_layout");imported.isValid()) {
            const auto page=imported.value<QPageLayout>();
            if(!page.isValid()||!pages->setPageLayout(page))pages->setProperty("la_page_setup_error","Die ursprüngliche Seiteneinrichtung kann nicht übernommen werden.");
            else pages->setProperty("la_page_setup_origin","imported_access");
        }
    } catch(const std::exception&) {
        pages->setProperty("la_page_setup_error","Die gespeicherte Seiteneinrichtung konnte nicht geladen werden.");
    }
    auto* printKey=new QShortcut(QKeySequence(Qt::Key_P),pages);
    printKey->setContext(Qt::WidgetWithChildrenShortcut);
    connect(printKey,&QShortcut::activated,this,[this] {
        if(auto* action=findChild<QAction*>("access-report-print");action && action->isVisible() && action->isEnabled()) action->trigger();
    });
    auto* setupKey=new QShortcut(QKeySequence(Qt::Key_S),pages);
    setupKey->setContext(Qt::WidgetWithChildrenShortcut);
    connect(setupKey,&QShortcut::activated,this,[this] {
        if(auto* action=findChild<QAction*>("access-report-page-setup");action && action->isVisible() && action->isEnabled()) action->trigger();
    });
    auto* closeKey=new QShortcut(QKeySequence(Qt::Key_C),pages);
    closeKey->setContext(Qt::WidgetWithChildrenShortcut);
    connect(closeKey,&QShortcut::activated,this,&AccessFormPreview::reject);
    tabs->addTab(pages,"Bericht"); tabs->addTab(layoutView,"Aktuelles Layout");
    refreshReportPageView();
}
void AccessFormPreview::refreshReportPageView() {
    if (!reportPageView_ || reportAggregateCaching_ || closed_ || openCancelled_) return;
    auto* pages=dynamic_cast<NativeReportPageView*>(reportPageView_.data());
    if (!pages) return;
    pages->refreshPages(); synchronizeReportView(this,pages);
    refreshCalculatedControls();
}


void AccessFormPreview::buildPrintToolbar(QVBoxLayout* layout) {
    printToolbar_ = new QToolBar("Aktuelles Layout drucken",this);
    printToolbar_->setObjectName("access-print-preview-toolbar");
    layout->addWidget(printToolbar_);
    auto* preview = printToolbar_->addAction("Druckvorschau: aktuelles Layout");
    connect(preview,&QAction::triggered,this,[this] {
        QPrinter printer(QPrinter::HighResolution);
        QPrintPreviewDialog dialog(&printer,this);
        dialog.setWindowTitle("Aktuelles Layout — eine Seite");
        connect(&dialog,&QPrintPreviewDialog::paintRequested,this,[this](QPrinter* target) {
            if (!renderLayout(*target)) QMessageBox::warning(this,"Druckvorschau","Das aktuelle Layout konnte nicht ausgegeben werden.");
        });
        dialog.exec();
    });
    auto* print = printToolbar_->addAction("Drucken …");
    print->setObjectName("access-layout-print");
    print->setToolTip("Aktuelles Formularlayout drucken (Strg+P)");
    // The form key handler runs Access KeyDown/KeyPreview before this command.
    connect(print,&QAction::triggered,this,[this] { printCurrentDocument(); });
    auto* pdf = printToolbar_->addAction("Aktuelles Layout als PDF …");
    connect(pdf,&QAction::triggered,this,[this] {
        const auto path = QFileDialog::getSaveFileName(this,"Aktuelles Layout als PDF",{},"PDF (*.pdf)");
        if (!path.isEmpty() && !exportLayoutPdf(path))
            QMessageBox::warning(this,"PDF","Das aktuelle Layout konnte nicht gespeichert werden.");
    });
    auto* setup=printToolbar_->addAction("Seite einrichten …");
    setup->setObjectName("access-report-page-setup");
    connect(setup,&QAction::triggered,this,[this] {
        if(reportAggregateCaching_) return;
        auto* pages=dynamic_cast<NativeReportPageView*>(reportPageView_.data());
        try {
            namespace store=linaccess::imported_report_page_store;
            const auto importedIdentity=property("la_imported_report_identity");
            const bool imported=importedIdentity.metaType()==QMetaType::fromType<store::Identity>();
            const auto nativeRevision=property("la_native_report_printer_revision");
            const auto revision=imported?property("la_imported_report_page_revision"):nativeRevision;
            const bool canSave=imported?!property("la_imported_report_page_error").toBool():
                linaccess::report_page_store::definition(db_,formName_).has_value();
            const auto opened=property("la_access_opened_report_printer");
            std::optional<linaccess::AccessReportPrinterSelection> selection;
            if(canSave&&(imported||revision.isValid())&&opened.metaType()==QMetaType::fromType<linaccess::AccessReportPrinterSelection>())
                selection=opened.value<linaccess::AccessReportPrinterSelection>();
            const bool requiresPaper=imported&&!revision.isValid()&&!property("la_access_imported_page_layout").isValid();
            std::optional<QMarginsF> importedMargins;std::optional<int> importedOrientation;
            if(requiresPaper) {
                const auto source=property("la_access_source_report_printer").value<linaccess::AccessReportPrinterSelection>();
                if(source.prtMip&&source.publicDevMode) {
                    const auto& mip=*source.prtMip;const auto mm=[](int twips){return double(twips)*25.4/1440.0;};
                    importedMargins=QMarginsF(mm(mip.left),mm(mip.top),mm(mip.right),mm(mip.bottom));
                    importedOrientation=source.publicDevMode->orientation==2?1:0;
                }
            }
            const auto* backend=linaccess::nativeReportOutputTestBackend;
            const auto queues=backend?backend->availablePrinters:QPrinterInfo::availablePrinterNames();
            if(pages && pages->setupPage(canSave,[this,revision,imported,importedIdentity](const QPageLayout& layout,std::optional<linaccess::AccessReportPrinterSelection> printer) {
                if(imported) {
                    if(!printer)throw linaccess::VbaRuntimeError(3251,"Explicit imported report printer selection required");
                    const auto identity=importedIdentity.value<store::Identity>();
                    store::save(db_,identity,property("la_imported_report_layout_source").toByteArray(),
                        property("la_imported_report_code_source").toByteArray(),layout,*printer,
                        revision.isValid()?std::optional<QString>(revision.toString()):std::nullopt);
                    const auto setting=store::load(db_,identity);
                    if(!setting)throw linaccess::VbaRuntimeError(3251,"Imported report page setup unavailable after save");
                    setProperty("la_imported_report_page_revision",setting->raw);
                    setProperty("la_imported_report_chosen_layout",QVariant::fromValue(setting->layout));
                } else {
                    linaccess::report_page_store::save(db_,formName_,layout,printer,printer?std::optional<QString>(revision.toString()):std::nullopt);
                    const auto saved=linaccess::report_page_store::definition(db_,formName_);
                    if(saved&&printer)setProperty("la_native_report_printer_revision",saved->raw);
                }
                if(printer) {
                    setProperty("la_access_opened_report_printer",QVariant::fromValue(*printer));
                    setProperty("la_native_report_printer_configured",true);
                }
            },selection,queues,imported,requiresPaper,importedMargins,importedOrientation)) {
                synchronizeReportView(this,pages); refreshCalculatedControls();
            }
        } catch(const std::exception&) {
            QMessageBox::warning(this,"Seite einrichten","Die Seiteneinrichtung konnte nicht im Berichtsentwurf gespeichert werden.");
        }
    });
    auto* reportPreview=printToolbar_->addAction("Berichtsvorschau …");
    reportPreview->setObjectName("access-report-preview");
    connect(reportPreview,&QAction::triggered,this,[this] {
        QPrinter printer(QPrinter::HighResolution);
        if(!applyReportPageLayout(reportPageView_.data(),printer)) {
            QMessageBox::warning(this,"Berichtsvorschau","Die Seiteneinrichtung kann für diese Ausgabe nicht verwendet werden."); return;
        }
        QPrintPreviewDialog dialog(&printer,this);
        dialog.setWindowTitle("Berichtsvorschau");
        bool failed=false;
        connect(&dialog,&QPrintPreviewDialog::paintRequested,this,[this,&dialog,&failed](QPrinter* target) {
            if (!renderReport(*target)) {
                failed=true;
                QMetaObject::invokeMethod(&dialog,&QDialog::reject,Qt::QueuedConnection);
            }
        });
        dialog.exec();
        if (failed) QMessageBox::warning(this,"Berichtsvorschau",reportOutputFailure(this,
            "Dieser Bericht enthält noch nicht unterstützte Druckregeln oder konnte nicht vollständig dargestellt werden."));
    });
    auto* reportPrint=printToolbar_->addAction("Bericht drucken …");
    reportPrint->setObjectName("access-report-print");
    reportPrint->setShortcut(QKeySequence::Print);
    reportPrint->setShortcutContext(Qt::WindowShortcut);
    connect(reportPrint,&QAction::triggered,this,[this] { printCurrentDocument(); });
    auto* reportPdf=printToolbar_->addAction("Bericht als PDF …");
    connect(reportPdf,&QAction::triggered,this,[this] {
        const auto path=QFileDialog::getSaveFileName(this,"Bericht als PDF",{},"PDF (*.pdf)");
        if (!path.isEmpty() && !exportReportPdf(path))
            QMessageBox::warning(this,"Bericht als PDF",reportOutputFailure(this,
                "Dieser Bericht konnte nicht vollständig ausgegeben werden. "
                "Prüfen Sie die Druckregeln und die Datenquelle."));
    });
    auto* close = printToolbar_->addAction("&Schließen");
    connect(close,&QAction::triggered,this,&AccessFormPreview::reject);

}
void AccessFormPreview::showDocumentPrintDialog(bool asCommand,const linaccess::NativePrintOutArguments* options) {
    const bool report=layout_.kind==linaccess::AccessDocumentKind::Report;
    if(report) {
        const auto missing=missingReportGroupSettings(layout_);
        if(!missing.isEmpty()) {
            if(asCommand) throw linaccess::VbaRuntimeError(3251,missing.toStdString());
            setProperty("la_report_output_error",missing);
            QMessageBox::warning(this,"Bericht drucken",missing);
            return;
        }
    }
    QPrinter printer(QPrinter::HighResolution);
    if(report && !applyReportPageLayout(reportPageView_.data(),printer)) {
        if(asCommand) throw linaccess::VbaRuntimeError(3251,"Report page layout cannot be applied");
        QMessageBox::warning(this,"Bericht drucken","Die Seiteneinrichtung kann für diese Ausgabe nicht verwendet werden."); return;
    }
    if(options){printer.setCopyCount(options->copies);printer.setCollateCopies(options->collate);}
    QPrintDialog dialog(&printer,this);
    dialog.setObjectName(report ? "access-report-print-dialog" : "access-layout-print-dialog");
    dialog.setWindowTitle(report ? "Bericht drucken" : "Aktuelles Formularlayout drucken");
    dialog.setOption(QAbstractPrintDialog::PrintPageRange,report);
    dialog.setOption(QAbstractPrintDialog::PrintCurrentPage,false);
    if(report) if(const auto* pages=findChild<QPrintPreviewWidget*>("access-report-pages")) dialog.setMinMax(1,qMax(1,pages->pageCount()));
    dialog.setOption(QAbstractPrintDialog::PrintSelection,false);
    if(options) {
        const auto* pages=findChild<QPrintPreviewWidget*>("access-report-pages");
        if(!report || !pages || pages->pageCount()<1)throw linaccess::VbaRuntimeError(3251,"PrintOut requires a paginated report");
        if(options->to>pages->pageCount())throw linaccess::VbaRuntimeError(5,"PrintOut range exceeds the current report");
        dialog.setPrintRange(options->from ? QAbstractPrintDialog::PageRange : QAbstractPrintDialog::AllPages);
        if(options->from)dialog.setFromTo(options->from,options->to);
        printer.setCopyCount(options->copies);printer.setCollateCopies(options->collate);
    }
    if(dialog.exec()!=QDialog::Accepted || closed_ || openCancelled_) {
        if(asCommand) throw linaccess::VbaRuntimeError(2501,"Report output cancelled");
        return;
    }
    if(options && linaccess::vbaExecutionStopRequested())throw linaccess::VbaExecutionStopped{};
    const bool printed=printer.outputFormat()==QPrinter::PdfFormat
        ? writePdf(printer.outputFileName(),report,&printer)
        : (printer.outputFileName().isEmpty() && (report ? renderReport(printer) : renderLayout(printer)));
    if(!printed || printer.printerState()==QPrinter::Error) {
        if(asCommand) throw linaccess::VbaRuntimeError(3251,reportOutputFailure(this,"Report output failed or layout unsupported").toStdString());
        QMessageBox::warning(this,"Drucken",reportOutputFailure(this,"Dieses Dokument konnte nicht vollständig ausgegeben werden."));
    }
}
void AccessFormPreview::printReportDirect(const linaccess::NativePrintOutArguments* options) {
    using namespace linaccess;
    if(layout_.kind!=AccessDocumentKind::Report||closed_||openCancelled_)
        throw VbaRuntimeError(2501,"Report output unavailable");
    const auto missing=missingReportGroupSettings(layout_);
    if(!missing.isEmpty())throw VbaRuntimeError(3251,missing.toStdString());
    const auto saved=property("la_access_opened_report_printer");
    if(saved.metaType()!=QMetaType::fromType<AccessReportPrinterSelection>())
        throw VbaRuntimeError(3251,"Opened report printer selection unavailable");
    const auto selection=saved.value<AccessReportPrinterSelection>();
    if(selection.kind==AccessReportPrinterKind::Unsupported)
        throw VbaRuntimeError(3251,"Saved report printer selection cannot be established");
    // Selecting a queue is not proof of the old driver's page setup.
    // In particular a saved receipt driver may specify a nonstandard
    // paper roll. Do not silently use generic media and send a job.
    if(selection.legacyDriverSettings||selection.legacyPageSettings)
        throw VbaRuntimeError(3251,"Saved Access printer driver or page settings are not yet supported for direct output");

    if(const auto chosen=property("la_imported_report_chosen_layout");chosen.isValid()) {
        const auto* view=dynamic_cast<const NativeReportPageView*>(reportPageView_.data());
        if(!view||!view->pageLayout().isEquivalentTo(chosen.value<QPageLayout>()))
            throw VbaRuntimeError(3251,"Opened imported report page settings differ from the selected printer design");
    }

    if(options) {
        const auto* pages=findChild<QPrintPreviewWidget*>("access-report-pages");
        if(!pages||pages->pageCount()<1)throw VbaRuntimeError(3251,"PrintOut requires a paginated report");
        if(options->to>pages->pageCount())throw VbaRuntimeError(5,"PrintOut range exceeds the current report");
    }
    const auto* backend=nativeReportOutputTestBackend;
    const auto systemDefault=backend?backend->defaultPrinter:QPrinterInfo::defaultPrinterName();
    const auto available=backend?backend->availablePrinters:QPrinterInfo::availablePrinterNames();
    const auto target=resolveAccessReportPrinter(selection,systemDefault,available);
    if(!target)throw VbaRuntimeError(3251,selection.kind==AccessReportPrinterKind::Named?
        "Saved report printer is unavailable":"No default printer is available");
    QPrinter printer(QPrinter::HighResolution);
    if(backend) {
        if(!backend->configurePdf)throw VbaRuntimeError(3251,"No test output target");
        backend->configurePdf(*target,printer);
        if(printer.outputFormat()!=QPrinter::PdfFormat||printer.outputFileName().isEmpty())
            throw VbaRuntimeError(3251,"Test output must be an explicit PDF target");
    } else {
        const auto info=QPrinterInfo::printerInfo(*target);
        if(info.isNull()||info.printerName()!=*target)throw VbaRuntimeError(3251,"Selected printer is unavailable");
        printer.setOutputFormat(QPrinter::NativeFormat);
        printer.setPrinterName(*target);
        if(printer.outputFormat()!=QPrinter::NativeFormat||printer.printerName()!=*target||!printer.isValid()||!printer.outputFileName().isEmpty())
            throw VbaRuntimeError(3251,"Selected native printer could not be opened");
    }
    if(!applyReportPageLayout(reportPageView_.data(),printer))
        throw VbaRuntimeError(3251,"Report page layout cannot be applied");
    if(property("la_native_report_printer_configured").toBool()) {
        const auto* view=dynamic_cast<const NativeReportPageView*>(reportPageView_.data());
        if(!view||!printer.pageLayout().isEquivalentTo(view->pageLayout()))
            throw VbaRuntimeError(3251,"Selected printer cannot retain the saved page geometry");
    }
    if(options) {
        printer.setPrintRange(options->from?QPrinter::PageRange:QPrinter::AllPages);
        if(options->from)printer.setFromTo(options->from,options->to);
        printer.setCopyCount(options->copies);printer.setCollateCopies(options->collate);
    }
    if(vbaExecutionStopRequested())throw VbaExecutionStopped{};
    printer.setDocName(formName_);
    const bool printed=backend?writePdf(printer.outputFileName(),true,&printer):renderReport(printer);
    if(!printed||printer.printerState()==QPrinter::Error||printer.printerState()==QPrinter::Aborted)
        throw VbaRuntimeError(3251,reportOutputFailure(this,"Report output failed or layout unsupported").toStdString());
}

bool AccessFormPreview::renderLayout(QPrinter& printer) {
    for(const auto& widget:controls_) if(widget && widget->property("la_format_error").toInt()) return false;
    for(const auto& control:layout_.controls) if(control.type=="TextBox" && !control.format.isEmpty()) {
        try {
            const auto actual=getFieldValue(control.name.toStdString());
            if(actual.kind!=linaccess::VbaValue::Kind::Null&&actual.kind!=linaccess::VbaValue::Kind::Error) {
                if(layout_.kind==linaccess::AccessDocumentKind::Report)(void)linaccess::formatNativeReportControl(actual,control.format,control.decimalPlaces,control.controlSource,control.runningSum!=0);
                else (void)linaccess::formatAccessTableNumber(actual,control.format.toStdString(),control.decimalPlaces);
            }
        } catch(const std::exception&) {return false;}
    }
    auto* canvas = findChild<QWidget*>("access-form-canvas");
    if (!canvas || canvas->width()<=0 || canvas->height()<=0) return false;
    QPainter painter;
    if (!painter.begin(&printer)) return false;
    const auto page = printer.pageRect(QPrinter::DevicePixel);
    const auto scale = qMin(page.width()/canvas->width(),page.height()/canvas->height());
    painter.translate(page.topLeft());
    painter.scale(scale,scale);
    canvas->render(&painter);
    return painter.end();
}
bool AccessFormPreview::renderReport(QPrinter& printer) {
    setProperty("la_report_output_error",QString{});setProperty("la_report_bounds_code",QString{});
    for (const auto* event:{"OnOpen","OnLoad","OnActivate","OnCurrent","OnNoData"})
        if (const auto result=eventResult(event);result && (result->status==linaccess::VbaExecutionStatus::Error
            || result->status==linaccess::VbaExecutionStatus::Unsupported)) return false;
    if (reportAggregateCaching_ || layout_.kind!=linaccess::AccessDocumentKind::Report || !dataSourceAvailable_
        || dataTruncated_) return false;
    const auto missing=missingReportGroupSettings(layout_);
    if(!missing.isEmpty()) {setProperty("la_report_output_error",missing);return false;}
    auto printLayout=layout_;bool pageBreakSupported=true;QSet<QString> breakSections;
    for(const auto& marker:layout_.reportPageBreaks) {
        auto band=std::find_if(printLayout.reportGroupSections.begin(),printLayout.reportGroupSections.end(),[&](const auto& candidate){return candidate.section==marker.section;});
        const auto height=layout_.sectionHeights.value(marker.section);
        // The native renderer plans section heights in rounded 96-dpi
        // logical pixels. A marker just before the literal end is the
        // same boundary only if there is no remaining output pixel.
        // Control extents are still checked against the exact twip marker.
        const bool atNativeEnd=marker.top>0&&marker.top<=height&&qRound(marker.top/15.0)==qRound(height/15.0);
        // An outer sort-only level has no printable header or footer.
        // A marker can finish the first actual banded group after any
        // such proved sort levels, without skipping a real enclosing band.
        bool firstBandedGroup=band!=printLayout.reportGroupSections.end()&&band->levelProven&&band->level>=0&&band->level<layout_.reportGroups.size();
        if(firstBandedGroup)for(int outer=0;outer<band->level;++outer)if(!linaccess::nativeReportSortOnlyLevel(layout_,outer)){firstBandedGroup=false;break;}
        if(!marker.supported||!marker.topKnown||marker.name.isEmpty()||!marker.visible||marker.left<0||marker.left>=layout_.width||!atNativeEnd||height<=0||band==printLayout.reportGroupSections.end()||band->header||!firstBandedGroup||band->forceNewPage||breakSections.contains(marker.section)||!layout_.sectionVisible.value(marker.section,true)||layout_.sectionDisplayWhen.value(marker.section)==2||layout_.sectionCanGrow.value(marker.section)||layout_.sectionCanShrink.value(marker.section)||!layout_.reportGroupFormatBindings.isEmpty()||!layout_.reportGroupPrintBindings.isEmpty()||vba_.contains(marker.name,Qt::CaseInsensitive)||reportUsesIndirectControls(vba_)) {pageBreakSupported=false;break;}
        const auto offset=layout_.sectionOffsets.value(marker.section);
        if(std::any_of(layout_.controls.cbegin(),layout_.controls.cend(),[&](const auto& control){return control.section==marker.section&&(qint64(control.top)-offset+control.height>marker.top||!control.onClick.isEmpty()||!control.onChange.isEmpty());})){pageBreakSupported=false;break;}
        band->forceNewPage=2;breakSections.insert(marker.section);
    }
    if(!pageBreakSupported)printLayout=layout_;
    std::optional<linaccess::NativeReportGroupPlan> grouping;
    try {grouping=linaccess::nativeReportGrouping(printLayout,dataColumns_,dataTypes_,recordRows_,dataColumnTypes_);}catch(const std::exception&) {return false;}
    if(!grouping) {setProperty("la_report_output_error","ReportGroupPlan: Gruppierung kann nicht vollständig ausgewertet werden.");return false;}
    for(const auto& limitation:layout_.reportPrintLimitations)
        if(limitation!="PageBreak" && (grouping->levels.isEmpty() || (limitation!="GroupLevel" && limitation!="BreakLevel" && limitation!="BreakSection"))) return false;
    const bool pageBorder=!layout_.reportPageBinding.trimmed().isEmpty();
    QString sectionModule=vba_;QVector<PageDrawing> pageDrawings;bool pageUsesTotal=false;
    if(pageBorder){
        const auto pageFailure=[&]{setProperty("la_report_output_error","Bericht-Page-Ereignis: Nur begrenzte Linien, Rechtecke, Punkte und Kreise mit belegten Standardkoordinaten werden unterstützt.");return false;};
        if(layout_.reportPageGraphicsCustomized||layout_.reportPageBinding.trimmed().compare("[Event Procedure]",Qt::CaseInsensitive)!=0)return pageFailure();
        const auto section=closedPageGraphicsModule(vba_);
        if(!section)return pageFailure();
        sectionModule=section->sectionModule;pageDrawings=section->drawings;pageUsesTotal=section->usesPages;
        const bool sectionEvents=!layout_.reportDetailPrintBinding.trimmed().isEmpty()||!layout_.reportDetailFormatBinding.trimmed().isEmpty()||
            !layout_.reportGroupPrintBindings.isEmpty()||!layout_.reportGroupFormatBindings.isEmpty();
        if(!sectionEvents&&!closedPageOnlyRemainder(sectionModule))return pageFailure();
        for(auto event=layout_.events.cbegin();event!=layout_.events.cend();++event)
            if(event.key()!="onpage"&&!event.value().trimmed().isEmpty())return pageFailure();
    }
    const bool detailPrint=!layout_.reportDetailPrintBinding.trimmed().isEmpty();
    const bool detailFormat=!layout_.reportDetailFormatBinding.trimmed().isEmpty();
    QString printHandler,formatHandler;QMap<QString,QString> groupPrintHandlers,groupFormatHandlers;QMap<QString,int> groupEventLevels;QSet<QString> groupHeaderEvents;QMap<QString,int> printFields;QSet<QString> fontTargets,formatVisibility,printVisibility,visibilityReads,visiblePropertyReads;QMap<QString,bool> nativeVisibility;QSet<QString> geometryTargets,geometryWriteTargets,isVisibleWriteTargets;QMap<QString,QMap<QString,int>> geometryValues;QMap<QString,QString> geometryControlSections,visibilityControlSections,visibilityReadSections,isVisibleWriteSections,fontSections,visiblePropertySections;
    const auto printFailure=[&](const QString& detail){setProperty("la_report_output_error",QString("Bericht-Format/Print-Ereignis: ")+detail);return false;};
    const bool groupPrint=!layout_.reportGroupPrintBindings.isEmpty(),groupFormat=!layout_.reportGroupFormatBindings.isEmpty();
    const bool groupedEvents=!grouping->levels.isEmpty()&&(detailPrint||detailFormat||groupPrint||groupFormat);
    const bool groupedFormatting=groupedEvents&&(detailFormat||groupFormat);
    if((groupPrint||groupFormat)&&!groupedEvents)return printFailure("Gruppenereignisse benötigen belegte Gruppierung.");
    if((detailPrint||detailFormat)&&!groupedEvents){
        if((detailPrint&&layout_.reportDetailPrintBinding.trimmed().compare("[Event Procedure]",Qt::CaseInsensitive)!=0)||
           (detailFormat&&layout_.reportDetailFormatBinding.trimmed().compare("[Event Procedure]",Qt::CaseInsensitive)!=0)||
           !grouping->levels.isEmpty()||layout_.sectionCanGrow.value("Section")||layout_.sectionCanShrink.value("Section"))
            return printFailure("Nur eine feste, ungruppierte Detail-Ereignisprozedur wird unterstützt.");
        const auto sectionName=layout_.sectionNames.value("Section");
        if(sectionName.isEmpty())return printFailure("Der tatsächliche Abschnittsname fehlt.");
        if(detailPrint)printHandler=sectionName+"_Print";
        if(detailFormat)formatHandler=sectionName+"_Format";
        const QSet<QString> reserved{"cancel","printcount","formatcount","page","pages","currentrecord","me"};
        for(int i=0;i<dataColumns_.size();++i){
            const auto key=dataColumns_[i].toCaseFolded();
            if(key.isEmpty()||reserved.contains(key)||printFields.contains(key))return printFailure("Mehrdeutige Feldnamen.");
            printFields.insert(key,i);
        }
        for(const auto& control:layout_.controls){
            if(control.runningSum||control.canGrow||control.canShrink||(detailFormat&&control.hideDuplicates))return printFailure("Dynamische Detailabschnitte werden noch nicht unterstützt.");
            if(control.section!="Section"||control.type!="TextBox")continue;
            auto source=control.controlSource.trimmed();if(source.startsWith('[')&&source.endsWith(']'))source=source.mid(1,source.size()-2);
            const auto key=control.name.toCaseFolded(),field=source.toCaseFolded();
            if(!printFields.contains(field))continue;
            const auto position=printFields.value(field);
            if(reserved.contains(key)||(printFields.contains(key)&&printFields.value(key)!=position))return printFailure("Mehrdeutige gebundene Steuerelemente.");
            printFields.insert(key,position);
        }
        QSet<QString> names,fontControls,visibilityControls,geometryReads,geometryWriteControls,isVisibleWriteControls;for(auto it=printFields.cbegin();it!=printFields.cend();++it)names.insert(it.key());
        QMap<QString,int> controlCounts;for(const auto& control:layout_.controls)++controlCounts[control.name.toCaseFolded()];
        for(const auto& control:layout_.controls){
            const auto key=control.name.toCaseFolded();
            if(controlCounts.value(key)!=1||control.section!="Section"||reserved.contains(key))continue;
            auto source=control.controlSource.trimmed();if(source.startsWith('[')&&source.endsWith(']'))source=source.mid(1,source.size()-2);
            const auto field=source.toCaseFolded();
            const bool bound=control.type=="TextBox"&&printFields.contains(field)&&printFields.contains(key)&&printFields.value(field)==printFields.value(key);
            // The ungrouped detail adapter already rejects dynamic growth,
            // shrinkage and running totals. A fixed source rectangle can be
            // read without exposing live widgets to callback VBA.
            if(bound||control.type=="Label"||control.type=="Line"||control.type=="Rectangle")
                if(const auto geometry=fixedEventGeometry(layout_,control,0)) {geometryReads.insert(key);geometryValues.insert(key,*geometry);geometryControlSections.insert(key,control.section);
                    visiblePropertyReads.insert(key);nativeVisibility.insert(key,control.visible);
                    if(detailFormat&&(bound||control.type=="Label"))geometryWriteControls.insert(key);}
            if(supportsControlFont(control)&&(control.type=="Label"||bound))fontControls.insert(key);
            if(bound||((control.type=="Label"||control.type=="Line"||control.type=="Rectangle")&&linaccess::nativeReportControlGeometry(layout_,control)))visibilityReads.insert(key);
            if(control.displayWhen!=2&&(control.type=="Label"||control.type=="Line"||control.type=="Rectangle")) {
                visibilityControls.insert(key);
                if(detailPrint&&control.visible&&!control.hideDuplicates&&linaccess::nativeReportControlGeometry(layout_,control))
                    isVisibleWriteControls.insert(key);
            }
        }
        if(!closedReportProcedures(sectionModule,printHandler.isEmpty()?QStringList{}:QStringList{printHandler},formatHandler.isEmpty()?QStringList{}:QStringList{formatHandler},names,fontControls,{},visibilityControls,{},visibilityReads,{},visiblePropertyReads,{},isVisibleWriteControls,{},geometryReads,geometryWriteControls,{},{},geometryTargets,geometryWriteTargets,isVisibleWriteTargets,fontTargets,formatVisibility,printVisibility))return printFailure("Nur begrenzte Cancel-, Sichtbarkeits- und Print-Schriftzuweisungen werden unterstützt.");
    }

    if(groupedEvents){
        if(grouping->levels.isEmpty()||QRegularExpression(R"(\bCurrentRecord\b)",QRegularExpression::CaseInsensitiveOption).match(vba_).hasMatch())
            return printFailure("Gruppen-Print benötigt belegte Gruppierung und verwendet die gebundenen Datensatzfelder.");
        for(auto it=layout_.sectionCanGrow.cbegin();it!=layout_.sectionCanGrow.cend();++it)if(it.value())return printFailure("Dynamische Gruppenabschnitte werden noch nicht unterstützt.");
        for(auto it=layout_.sectionCanShrink.cbegin();it!=layout_.sectionCanShrink.cend();++it)if(it.value())return printFailure("Dynamische Gruppenabschnitte werden noch nicht unterstützt.");
        for(const auto& control:layout_.controls)
            if(control.runningSum||control.canGrow||control.canShrink||control.hideDuplicates)return printFailure("Dynamische Gruppenabschnitte werden noch nicht unterstützt.");
        for(int level=0;level<grouping->levels.size();++level){
            const auto& group=grouping->levels[level];
            if(group.repeatHeader)return printFailure("Wiederholte Gruppenköpfe benötigen eigene Ereigniszählung.");
            for(const auto& section:{group.header,group.footer}){
                if(section.isEmpty())continue;
                const bool onPrint=layout_.reportGroupPrintBindings.contains(section),onFormat=layout_.reportGroupFormatBindings.contains(section);
                if(!onPrint&&!onFormat)continue;
                const auto name=layout_.sectionNames.value(section);
                if(name.isEmpty()||(onPrint&&layout_.reportGroupPrintBindings.value(section).trimmed().compare("[Event Procedure]",Qt::CaseInsensitive)!=0)||
                   (onFormat&&layout_.reportGroupFormatBindings.value(section).trimmed().compare("[Event Procedure]",Qt::CaseInsensitive)!=0))
                    return printFailure("Gruppenabschnitt benötigt eine tatsächliche Ereignisprozedur.");
                if(onPrint)groupPrintHandlers.insert(section,name+"_Print");
                if(onFormat)groupFormatHandlers.insert(section,name+"_Format");
                groupEventLevels.insert(section,level);
                if(section==group.header)groupHeaderEvents.insert(section);
            }
        }
        if(groupPrintHandlers.size()!=layout_.reportGroupPrintBindings.size()||groupFormatHandlers.size()!=layout_.reportGroupFormatBindings.size())return printFailure("Nicht belegte Gruppenabschnittszuordnung.");
        if(detailPrint||detailFormat){
            const auto sectionName=layout_.sectionNames.value("Section");
            if(sectionName.isEmpty()||
               (detailPrint&&layout_.reportDetailPrintBinding.trimmed().compare("[Event Procedure]",Qt::CaseInsensitive)!=0)||
               (detailFormat&&layout_.reportDetailFormatBinding.trimmed().compare("[Event Procedure]",Qt::CaseInsensitive)!=0))
                return printFailure("Gruppiertes Detail benötigt eine tatsächliche Ereignisprozedur.");
            if(detailPrint)printHandler=sectionName+"_Print";
            if(detailFormat)formatHandler=sectionName+"_Format";
        }
        const QSet<QString> reserved{"cancel","printcount","formatcount","page","pages","currentrecord","me"};
        QSet<QString> names;
        for(int i=0;i<dataColumns_.size();++i){
            const auto key=dataColumns_[i].toCaseFolded();
            if(key.isEmpty()||reserved.contains(key)||names.contains(key))return printFailure("Mehrdeutige Gruppendatensatzfelder.");
            names.insert(key);printFields.insert(key,i);
        }
        // Only actual source-field names are exposed, not another section's
        // controls or calculated values. Refuse ambiguous same-name controls.
        for(const auto& control:layout_.controls){
            const auto key=control.name.toCaseFolded();
            if(!names.contains(key))continue;
            auto source=control.controlSource.trimmed();if(source.startsWith('[')&&source.endsWith(']'))source=source.mid(1,source.size()-2);
            if(control.type!="TextBox"||source.compare(dataColumns_[printFields.value(key)],Qt::CaseInsensitive)!=0)
                return printFailure("Mehrdeutiges Gruppenfeld und Steuerelement.");
        }
        QSet<QString> geometryReads,geometryWriteControls,groupVisibilityControls,isVisibleWriteControls,fontControls;QMap<QString,QSet<QString>> readsByHandler,writesByHandler,visibilityWritesByHandler,visibilityReadsByHandler,isVisibleWritesByHandler,fontsByHandler,visiblePropertyReadsByHandler;
        // Group callbacks keep their existing source-field-only scalar
        // namespace. Geometry writes are limited to the owning group Format handler
        // of a proved fixed source band; scalar aliases remain unavailable.
        bool fixedLayout=true;
        for(const auto& control:layout_.controls)if(control.runningSum||control.canGrow||control.canShrink)fixedLayout=false;
        for(bool grows:layout_.sectionCanGrow)if(grows)fixedLayout=false;
        for(bool shrinks:layout_.sectionCanShrink)if(shrinks)fixedLayout=false;
        if(fixedLayout) {
            QMap<QString,int> controlCounts;for(const auto& control:layout_.controls)++controlCounts[control.name.toCaseFolded()];
            for(const auto& control:layout_.controls) {
                const auto key=control.name.toCaseFolded();
                if(key.isEmpty()||controlCounts.value(key)!=1||reserved.contains(key)||
                    (control.type!="Label"&&control.type!="TextBox"&&control.type!="Line"&&control.type!="Rectangle"))continue;
                static const QStringList bands{"Section","FormHeader","FormFooter","PageHeader","PageFooter"};
                int section=bands.indexOf(control.section);
                if(section<0)for(const auto& group:layout_.reportGroupSections)if(group.section==control.section&&group.levelProven&&group.level>=0&&group.level<grouping->levels.size()) {
                    section=5+2*group.level+(group.header?0:1);break;
                }
                if(section<0)continue;
                if(const auto geometry=fixedEventGeometry(layout_,control,section)) {
                    geometryReads.insert(key);geometryValues.insert(key,*geometry);geometryControlSections.insert(key,control.section);
                    // The layout Visible property is independent of print
                    // suppression, including HideDuplicates and IsVisible.
                    const auto printOwner=section>=5?groupPrintHandlers.value(control.section):(section==0&&detailPrint?printHandler:QString{});
                    const auto formatOwner=section>=5?groupFormatHandlers.value(control.section):(section==0&&detailFormat?formatHandler:QString{});
                    if(!printOwner.isEmpty()||!formatOwner.isEmpty()){
                        visiblePropertyReads.insert(key);nativeVisibility.insert(key,control.visible);visiblePropertySections.insert(key,control.section);
                        for(const auto& owner:{printOwner,formatOwner})if(!owner.isEmpty())visiblePropertyReadsByHandler[owner.toCaseFolded()].insert(key);
                    }
                    // Apply Print styles only to a proved fixed, owning band.
                    // Preserve the group callback scalar namespace: a bound
                    // text box must use the exact same source field name.
                    auto source=control.controlSource.trimmed();
                    if(source.startsWith('[')&&source.endsWith(']'))source=source.mid(1,source.size()-2);
                    const bool bound=control.type=="TextBox"&&printFields.contains(key)&&source.toCaseFolded()==key;
                    if(supportsControlFont(control)&&control.visible&&control.displayWhen!=2&&(control.type=="Label"||bound)) {
                        if(!printOwner.isEmpty()){
                            fontControls.insert(key);fontsByHandler[printOwner.toCaseFolded()].insert(key);fontSections.insert(key,control.section);
                        }
                    }
                    if(!control.hideDuplicates) {
                        if(section>=5&&groupPrintHandlers.contains(control.section)) {
                            visibilityReads.insert(key);visibilityReadsByHandler[groupPrintHandlers.value(control.section).toCaseFolded()].insert(key);visibilityReadSections.insert(key,control.section);
                        }else if(section==0&&detailPrint) {
                            visibilityReads.insert(key);visibilityReadsByHandler[printHandler.toCaseFolded()].insert(key);visibilityReadSections.insert(key,control.section);
                        }
                    }
                    if(control.displayWhen!=2&&(control.type=="Label"||control.type=="Line"||control.type=="Rectangle")) {
                        if(control.visible&&!control.hideDuplicates) {
                            if(section>=5&&groupPrintHandlers.contains(control.section)) {
                                isVisibleWriteControls.insert(key);isVisibleWritesByHandler[groupPrintHandlers.value(control.section).toCaseFolded()].insert(key);isVisibleWriteSections.insert(key,control.section);
                            }else if(section==0&&detailPrint) {
                                isVisibleWriteControls.insert(key);isVisibleWritesByHandler[printHandler.toCaseFolded()].insert(key);isVisibleWriteSections.insert(key,control.section);
                            }
                        }
                        if(section>=5&&groupFormatHandlers.contains(control.section)) {
                            groupVisibilityControls.insert(key);visibilityWritesByHandler[groupFormatHandlers.value(control.section).toCaseFolded()].insert(key);visibilityControlSections.insert(key,control.section);
                        }else if(section==0&&detailFormat) {
                            groupVisibilityControls.insert(key);visibilityWritesByHandler[formatHandler.toCaseFolded()].insert(key);visibilityControlSections.insert(key,control.section);
                        }
                    }
                    if(control.type=="TextBox"||control.type=="Label") {
                        if(section>=5&&groupFormatHandlers.contains(control.section)) {
                            geometryWriteControls.insert(key);writesByHandler[groupFormatHandlers.value(control.section).toCaseFolded()].insert(key);
                        }else if(section==0&&detailFormat) {
                            geometryWriteControls.insert(key);writesByHandler[formatHandler.toCaseFolded()].insert(key);
                        }
                    }
                }
            }
        }
        // If a group mutates geometry, do not allow another band's
        // callback to read that control's transient per-group geometry.
        static const QRegularExpression mutation(R"(^\s*Me![A-Za-z_][A-Za-z0-9_]*\.(?:Left|Top|Width|Height)\s*=)",QRegularExpression::CaseInsensitiveOption|QRegularExpression::MultilineOption);
        if(mutation.match(sectionModule).hasMatch()) {
            for(auto it=groupFormatHandlers.cbegin();it!=groupFormatHandlers.cend();++it)readsByHandler.insert(it.value().toCaseFolded(),{});
            for(auto it=groupPrintHandlers.cbegin();it!=groupPrintHandlers.cend();++it)readsByHandler.insert(it.value().toCaseFolded(),{});
            if(detailFormat)readsByHandler.insert(formatHandler.toCaseFolded(),{});
            if(detailPrint)readsByHandler.insert(printHandler.toCaseFolded(),{});
            for(const auto& key:geometryReads) {
                const auto section=geometryControlSections.value(key);
                if(groupFormatHandlers.contains(section))readsByHandler[groupFormatHandlers.value(section).toCaseFolded()].insert(key);
                if(groupPrintHandlers.contains(section))readsByHandler[groupPrintHandlers.value(section).toCaseFolded()].insert(key);
                if(section=="Section"&&detailFormat)readsByHandler[formatHandler.toCaseFolded()].insert(key);
                if(section=="Section"&&detailPrint)readsByHandler[printHandler.toCaseFolded()].insert(key);
            }
        }
        QStringList prints=groupPrintHandlers.values(),formats=groupFormatHandlers.values();
        if(detailPrint)prints.append(printHandler);
        if(detailFormat)formats.append(formatHandler);
        if(!closedReportProcedures(sectionModule,prints,formats,names,fontControls,fontsByHandler,groupVisibilityControls,visibilityWritesByHandler,visibilityReads,visibilityReadsByHandler,visiblePropertyReads,visiblePropertyReadsByHandler,isVisibleWriteControls,isVisibleWritesByHandler,geometryReads,geometryWriteControls,readsByHandler,writesByHandler,geometryTargets,geometryWriteTargets,isVisibleWriteTargets,fontTargets,formatVisibility,printVisibility))
            return printFailure("Gruppen-Format/Print: Ereignisprozedur liegt außerhalb der unterstützten festen Eigenschaften.");
    }

    auto* canvas=findChild<QWidget*>("access-form-canvas");
    if (!canvas || layout_.width<=0 || layout_.height<=0
        || layout_.width/15.0>canvas->width() || layout_.height/15.0>canvas->height()) return false;
    int runningGroup=-1;
    for(int level=0;level<grouping->levels.size();++level)
        if(!grouping->levels[level].header.isEmpty() || !grouping->levels[level].footer.isEmpty()) runningGroup=level;
    QMap<QString,QStringList> calculated;
    const auto sectionOutput=[&](const QString& name){return layout_.sectionVisible.value(name,true)&&layout_.sectionDisplayWhen.value(name)!=2;};
    if(pageUsesTotal){
        // Access 2003 documents a Pages-using TextBox prerequisite. The
        // initial proven form is a real printable page-footer =Pages field.
        bool proven=false;
        for(const auto& control:layout_.controls)
            if(control.type=="TextBox"&&control.section=="PageFooter"&&control.visible&&control.displayWhen!=2&&
               sectionOutput(control.section)&&layout_.sectionHeights.value(control.section)>0&&layout_.reportPageFooter==0&&
               control.controlSource.trimmed().compare("=Pages",Qt::CaseInsensitive)==0)proven=true;
        if(!proven)return printFailure("Page-Ereignis mit Pages benötigt ein sichtbares =Pages-Textfeld im Seitenfuß.");
    }
    QStringList growers,shrinkers;QMap<QString,int> hideDupColumns;
    QMap<QString,QPair<int,int>> runningFooters; // control -> group level, physical source column
    auto runningColumnTypes=dataColumnTypes_;runningColumnTypes.resize(dataColumns_.size());
    for(int i=0;i<dataColumns_.size();++i)if(runningColumnTypes[i].isEmpty())runningColumnTypes[i]=dataTypes_.value(dataColumns_[i].toCaseFolded());
    const bool reportHasRaster=std::any_of(layout_.controls.cbegin(),layout_.controls.cend(),[](const auto& control){return control.type=="Image";});
    const auto controlFailure=[&](const char* reason){setProperty("la_report_output_error",QString::fromUtf8(reason));return false;};
    QMap<QString,linaccess::NativeReportLookup> reportLookups;
    QSet<QString> zeroHeightFooterControls;
    for (const auto& control:layout_.controls) {
        if (control.type!="Label" && control.type!="TextBox" && control.type!="Rectangle"
            && control.type!="Line" && control.type!="Image" && control.type!="ComboBox") return controlFailure("ReportControlType: Nicht unterstützter Steuerelementtyp.");
        if(control.type=="ComboBox") {
            if(detailPrint||detailFormat||groupedEvents||pageBorder)return controlFailure("ReportLookupLayout: Kombinationsfeld mit dynamischen Berichtsereignissen nicht unterstützt.");
            try{reportLookups.insert(control.name.toCaseFolded(),linaccess::nativeReportComboLookup(db_,control,dataColumns_,runningColumnTypes,recordRows_));}
            catch(const linaccess::VbaRuntimeError& error){if(error.number==3078||error.number==3265||error.number==3061)return controlFailure("ReportLookupSource: Datenquelle des Kombinationsfelds fehlt.");return controlFailure("ReportLookupValue: Kombinationsfeldquelle oder Schlüssel nicht eindeutig belegt.");}
            catch(const std::exception&){return controlFailure("ReportLookupValue: Kombinationsfeldquelle nicht vollständig verfügbar.");}
            const auto* combo=controls_.value(control.name.toCaseFolded()).data();if(!combo)return controlFailure("ReportLookupLayout: Steuerelement fehlt.");
            for(const auto& other:layout_.controls){if(other.name.compare(control.name,Qt::CaseInsensitive)==0||other.section!=control.section||!other.visible||other.displayWhen==2)continue;
                const auto* widget=controls_.value(other.name.toCaseFolded()).data();if(widget&&widget->geometry().intersects(combo->geometry()))return controlFailure("ReportLookupLayout: Überlappende Kombinationsfelder werden noch nicht gedruckt.");}
        }
        if(control.type=="Image") {
            const auto* image=controls_.value(control.name.toCaseFolded()).data();
            if(!image||!image->property("la_report_raster_verified").toBool())return controlFailure("ReportEmbeddedRaster: Nicht unterstütztes eingebettetes Bild.");
        }
        if(control.runningSum) {
            if(control.type!="TextBox" || (control.runningSum!=1 && control.runningSum!=2))return false;
            if(control.section=="Section") {if(control.runningSum==1 && runningGroup<0)return false;}
            else {
                int level=-1;for(int i=0;i<grouping->levels.size();++i)if(grouping->levels[i].footer==control.section)level=i;
                const int column=linaccess::nativeReportFooterSumColumn(control.controlSource,dataColumns_,runningColumnTypes);
                if(level<0 || control.runningSum!=2 || column<0 || control.canGrow || control.canShrink)return false;
                runningFooters.insert(control.name.toCaseFolded(),{level,column});
            }
        }
        if(control.hideDuplicates){
            if(control.type!="TextBox"||control.section!="Section"||control.runningSum||control.canGrow||control.canShrink)return false;
            auto field=control.controlSource.trimmed();if(field.startsWith('[')&&field.endsWith(']'))field=field.mid(1,field.size()-2);
            int column=-1;for(int i=0;i<dataColumns_.size();++i)if(dataColumns_[i].compare(field,Qt::CaseInsensitive)==0){if(column>=0)return false;column=i;}if(column<0)return false;
            hideDupColumns.insert(control.name.toCaseFolded(),column);
        }
        if (control.canGrow || control.canShrink) {
            // Running prefixes are completed before height planning. Unlike
            // general page-dependent expressions, their presentation is stable
            // during pagination, including a calculated running source.
            if(control.type!="TextBox" || control.section!="Section" || (!control.runningSum && control.controlSource.trimmed().startsWith('='))) return false;
            if(sectionOutput(control.section)&&control.displayWhen!=2) {
                if(control.canGrow)growers.append(control.name.toCaseFolded());
                if(control.canShrink)shrinkers.append(control.name.toCaseFolded());
            }
        }
        if (control.controlSource.trimmed().startsWith('=')) {
            calculated[control.section].append(control.name);
        } else if (!control.controlSource.isEmpty()) {
            auto field=control.controlSource.trimmed();
            if (field.startsWith('[') && field.endsWith(']')) field=field.mid(1,field.size()-2);
            bool found=false;
            for (const auto& column:dataColumns_)
                if (column.compare(field,Qt::CaseInsensitive)==0) { found=true; break; }
            if (!found) return controlFailure("ReportControlSource: Unbekannte Feldbindung.");
        }
        const auto section=layout_.sectionHeights.constFind(control.section);
        if (section==layout_.sectionHeights.cend()) return controlFailure("ReportControlSection: Fehlender Abschnitt.");
        if (const auto* widget=controls_.value(control.name.toCaseFolded()).data()) {
            const int top=qRound(layout_.sectionOffsets.value(control.section)/15.0);
            const int bottom=qRound((layout_.sectionOffsets.value(control.section)+section.value())/15.0);
            const bool hiddenZero=control.height==0&&control.type!="Line"&&!control.visible&&widget->isHidden()&&!detailPrint&&!detailFormat&&!groupedEvents;
            // Hidden zero-height fields can still supply logical calculations;
            // they never receive a fabricated printable minimum height.
            if(hiddenZero)continue;
            // Do not infer hidden source metadata. A contained visible
            // zero-height control in an actual zero-height report footer
            // is logically present but has no printable rectangle.
            if(!detailPrint&&!detailFormat&&!groupedEvents&&!pageBorder&&linaccess::nativeReportZeroHeightFooterControl(layout_,control)){
                zeroHeightFooterControls.insert(control.name.toCaseFolded());continue;
            }
            const auto boundsFailure=[&](const char* reason,const char* stage){
                setProperty("la_report_bounds_code",QString("%1-%2-%3-%4-%5-%6-%7-%8").arg(stage,control.type).arg(control.left).arg(control.top-layout_.sectionOffsets.value(control.section)).arg(control.width).arg(control.height).arg(section.value()).arg(layout_.width));
                return controlFailure(reason);
            };
            if(!linaccess::nativeReportControlGeometry(layout_,control))return boundsFailure("ReportControlBounds: Ungültige Originalkoordinaten oder Linienart.","source");
            if ((widget->x()<0 && !(control.type=="Label"&&control.left>=-15&&control.left<0&&widget->x()==qRound(control.left/15.0))) || widget->geometry().right()>=qRound(layout_.width/15.0)
                || widget->y()<top || widget->geometry().bottom()>=bottom) return boundsFailure("ReportControlBounds: Steuerelement ausserhalb des Abschnitts.","widget");
        } else return controlFailure("ReportControlWidget: Fehlendes Steuerelement.");
    }
    if(layout_.reportPrintLimitations.contains("PageBreak")&&(!pageBreakSupported||breakSections.isEmpty()))return controlFailure("ReportPageBreak: Diese Seitenumbruch-Steuerelemente werden noch nicht vollständig unterstützt.");
    // An opaque Access rule can affect font metrics, visibility or colour.
    // Only a complete exact design-reference and fixed textboxes can
    // be recorded: directly typed detail numeric/text fields or the
    // existing numeric Sum or Count in a proved group/report footer.
    struct ConditionalPaintRule {linaccess::NativeConditionalRule condition;int column;QString aggregateControl;bool groupConstantField{};};
    struct ConditionalPaintTarget {QString section;int groupLevel=-1;bool header{},reportFooter{};std::vector<ConditionalPaintRule> rules;};
    QMap<QString,ConditionalPaintTarget> conditionalPaint;
    const bool opaqueConditional=std::any_of(layout_.controls.cbegin(),layout_.controls.cend(),[](const auto& control){return control.conditionalFormatSeen;});
    const auto nativeConditional=property("la_native_report_conditional_rules");
    if(opaqueConditional||nativeConditional.isValid()){
        const auto failure=[&]{return controlFailure("ReportConditionalFormat: Bedingte Berichtsformatierung noch nicht vollständig ausgewertet.");};
        if(detailPrint||detailFormat||groupPrint||groupFormat||pageBorder||
           !growers.isEmpty()||!shrinkers.isEmpty()||!hideDupColumns.isEmpty()||layout_.sectionCanGrow.value("Section")||layout_.sectionCanShrink.value("Section"))return failure();
        try {
            linaccess::NativeConditionalDesign supported;
            if(opaqueConditional){
                if(nativeConditional.isValid())return failure();
                const auto source=property("la_conditional_report_source").toByteArray();
                const auto evidence=linaccess::nativeConditionalReferenceFromProject(db_,source,"report",formName_);
                if(source.isEmpty()||!evidence||!evidence->complete())return failure();supported=evidence->supported;
            }else{
                const auto decoded=QJsonDocument::fromJson(nativeConditional.toByteArray());
                if(!decoded.isObject())return failure();supported=linaccess::nativeConditionalDesign(decoded.object(),layout_,true);
                if(supported.isEmpty())return failure();
            }
            for(const auto& item:layout_.controls){
                const auto key=item.name.toCaseFolded();
                if(opaqueConditional?!item.conditionalFormatSeen:!supported.contains(key))continue;
                const auto rules=supported.constFind(key);
                if(item.conditionalFormatInvalid||item.type!="TextBox"||!item.visible||item.displayWhen==2||
                   (item.backStyle!=1&&!(item.backStyle==0&&item.section=="Section"))||item.runningSum||!qobject_cast<QLineEdit*>(controls_.value(key).data())||rules==supported.cend()||rules->empty()||
                   layout_.sectionCanGrow.value(item.section)||layout_.sectionCanShrink.value(item.section))return failure();
                ConditionalPaintTarget verified{item.section};
                verified.reportFooter=item.section=="FormFooter";
                if(item.section!="Section"&&!verified.reportFooter){
                    for(const auto& section:layout_.reportGroupSections)if(section.section==item.section&&section.levelProven){
                        if(verified.groupLevel>=0||section.level<0||section.level>=grouping->levels.size()||
                           (section.header?grouping->levels[section.level].header:grouping->levels[section.level].footer)!=item.section)return failure();
                        verified.groupLevel=section.level;verified.header=section.header;
                    }
                    if(verified.groupLevel<0)return failure();
                }
                for(const auto& rule:*rules){
                    const auto name=rule.type==1?QString::fromUtf8(rule.expressionControl).toCaseFolded():key;
                    const auto reference=std::find_if(layout_.controls.cbegin(),layout_.controls.cend(),[&](const auto& c){return c.name.toCaseFolded()==name;});
                    if(reference==layout_.controls.cend()||reference->type!="TextBox"||reference->runningSum)return failure();
                    // A footer may reference a textbox in its own proven
                    // group header only when every actual row of that
                    // precise group has the same typed field value.
                    const bool footerHeader=rule.type==1&&verified.groupLevel>=0&&!verified.header&&reference->section!=item.section&&
                        !grouping->levels[verified.groupLevel].header.isEmpty()&&reference->section==grouping->levels[verified.groupLevel].header;
                    if(reference->section!=item.section&&!footerHeader)return failure();
                    const bool groupHeader=verified.header||footerHeader;
                    auto field=reference->controlSource.trimmed();QString aggregateControl;
                    bool countAggregate=false;
                    if(verified.reportFooter||(verified.groupLevel>=0&&!groupHeader)){
                        if(rule.textComparison())return failure();
                        const auto aggregate=linaccess::nativeConditionalAggregate(field);
                        if(!aggregate)return failure();
                        field=aggregate->field;aggregateControl=name;countAggregate=aggregate->count;
                        if(aggregate->allRecords){
                            (void)resolveOleColor(rule.style.foreColor);(void)resolveOleColor(rule.style.backColor);
                            verified.rules.push_back({rule,-1,aggregateControl,false});
                            continue;
                        }
                    }else if(field.startsWith('[')&&field.endsWith(']'))field=field.mid(1,field.size()-2);
                    int column=-1;
                    for(int i=0;i<dataColumns_.size();++i)if(dataColumns_[i].compare(field,Qt::CaseInsensitive)==0){if(column>=0)return failure();column=i;}
                    if(column<0)return failure();
                    const auto type=runningColumnTypes[column].toUpper();
                    const bool textType=QSet<QString>{"TEXT","MEMO","LONGTEXT","CHAR","VARCHAR"}.contains(type);
                    if(countAggregate){
                        // Count only examines NULL presence, never coerces its field to a number.
                    }else if(rule.textComparison()||(rule.nullTest()&&textType)){
                        if(!textType||!aggregateControl.isEmpty())return failure();
                    }else if(!(rule.nullTest()&&verified.groupLevel<0&&QSet<QString>{"REAL","SINGLE_REAL","DOUBLE","DATETIME","DATE"}.contains(type))&&
                        !QSet<QString>{"INTEGER","INT","INTEGER1","INTEGER2","INTEGER4","CURRENCY_TICKS","DECIMAL_EXACT"}.contains(type))return failure();
                    if(!aggregateControl.isEmpty()&&!countAggregate&&dataTypes_.value(dataColumns_[column].toCaseFolded()).compare(runningColumnTypes[column],Qt::CaseInsensitive)!=0)return failure();
                    (void)resolveOleColor(rule.style.foreColor);(void)resolveOleColor(rule.style.backColor);
                    verified.rules.push_back({rule,column,aggregateControl,groupHeader});
                }
                conditionalPaint.insert(key,std::move(verified));
            }
        }catch(const std::exception&){return failure();}
    }
    std::optional<int> explicitDetailHeight;
    const auto savedSource=property("la_access_source_report_printer");
    if(savedSource.metaType()==QMetaType::fromType<linaccess::AccessReportPrinterSelection>()) {
        const auto sourcePrinter=savedSource.value<linaccess::AccessReportPrinterSelection>();
        if(sourcePrinter.prtMip&&!sourcePrinter.prtMip->defaultSize) {
            const auto& item=*sourcePrinter.prtMip;
            // Access 11 explicit Column Size applies to each printed detail,
            // not the original design or a page-size substitution. The
            // initial lane proves fixed, single-column, same-width items.
            if(item.dataOnly||item.itemsAcross!=1||item.rowSpacing!=0||item.itemWidth!=layout_.width||
               item.itemHeight<=0||item.itemHeight>52500||detailPrint||detailFormat||groupPrint||groupFormat||pageBorder||
               !growers.isEmpty()||!shrinkers.isEmpty()||layout_.sectionCanShrink.value("Section")||
               (sourcePrinter.publicDevMode&&sourcePrinter.publicDevMode->scale&&*sourcePrinter.publicDevMode->scale!=100))
                return controlFailure("ReportItemSize: Explizite Druck-Detailgröße ist in diesem Layout nicht vollständig unterstützt.");
            const int origin=layout_.sectionOffsets.value("Section");
            for(const auto& control:layout_.controls)
                if(control.section=="Section"&&control.visible&&control.displayWhen!=2&&
                   (control.left<0||qint64(control.left)+control.width>item.itemWidth||control.top<origin||
                    qint64(control.top)-origin+control.height>item.itemHeight))
                    return controlFailure("ReportItemSize: Steuerelement passt nicht in die explizite Druck-Detailgröße.");
            explicitDetailHeight=item.itemHeight;
        }
    }
    const auto height=[&](const QString& section) {
        const auto twips=section=="Section"&&explicitDetailHeight?*explicitDetailHeight:layout_.sectionHeights.value(section);
        return sectionOutput(section)?qRound(twips/15.0):0;
    };
    const bool outputDetail=sectionOutput("Section");
    const int detail=height("Section");
    const bool hasReportHeader=height("FormHeader")>0,hasReportFooter=height("FormFooter")>0;
    const bool separateFooter=hasReportFooter && ((layout_.reportPageHeader|layout_.reportPageFooter)&2);
    const bool footerOnlyFirst=separateFooter && !hasReportHeader && recordRows_.isEmpty();
    const auto pageBandHeight=[&](const QString& section,int setting,bool first,bool reportFooter) {
        return ((first && hasReportHeader && (setting&1)) || (reportFooter && (setting&2))) ? 0 : height(section);
    };
    int header=pageBandHeight("PageHeader",layout_.reportPageHeader,true,footerOnlyFirst);
    int footer=pageBandHeight("PageFooter",layout_.reportPageFooter,true,footerOnlyFirst);
    const double scaleX=printer.logicalDpiX()/96.0,scaleY=printer.logicalDpiY()/96.0;
    const auto page=printer.pageRect(QPrinter::DevicePixel);
    const int pageHeight=qFloor(page.height()/scaleY);
    if (layout_.width/15.0>page.width()/scaleX || pageHeight<=header+footer
        || (!recordRows_.isEmpty() && outputDetail && (detail<=0 || detail>3500))
        || height("FormHeader")>pageHeight-header-footer) return controlFailure("ReportPageBounds: Layout passt nicht in die Druckseite.");
    if((!outputDetail&&layout_.detailForceNewPage)||(layout_.reportHeaderForceNewPage && height("FormHeader")==0)
        || (layout_.reportFooterForceNewPage && height("FormFooter")==0)) return false;
    if (!growers.isEmpty() && layout_.sectionCanGrow.contains("Section") && !layout_.sectionCanGrow.value("Section")) return false;
    const bool sectionShrink=outputDetail&&layout_.sectionCanShrink.value("Section");
    if(sectionShrink && shrinkers.isEmpty())return false;
    if(!hideDupColumns.isEmpty()&&(!growers.isEmpty()||!shrinkers.isEmpty()))return false; // Combined duplicate hiding/dynamic flow needs separate Access reference. // Independent empty-section collapse is not yet supported.
    struct SavedControl { QPointer<QWidget> widget; QRect geometry; bool hidden,originalHidden; };
    QMap<QString,SavedControl> saved;
    for (const auto& control:layout_.controls) {
        auto* widget=controls_.value(control.name.toCaseFolded()).data();
        const bool originalHidden=widget->isHidden();
        saved.insert(control.name.toCaseFolded(),{widget,widget->geometry(),originalHidden||control.displayWhen==2||!sectionOutput(control.section)||zeroHeightFooterControls.contains(control.name.toCaseFolded()),originalHidden});
    }
    const auto resetControls=[&] {
        for (const auto& state:saved) if(state.widget) {
            state.widget->setGeometry(state.geometry); state.widget->setVisible(!state.hidden);
        }
    };
    QScopedValueRollback<bool> caching(reportAggregateCaching_,true);
    QScopedValueRollback<bool> loading(loading_,true);
    reportAggregateValues_.clear();
    const auto clearAggregates=qScopeGuard([&] { reportAggregateValues_.clear(); });
    const int savedRecord=currentRecordIndex_,savedPage=reportPrintPage_,savedPages=reportPrintPages_;
    const auto originalRows=recordRows_;const auto originalIds=rowIds_;const auto originalSnapshot=recordsetSnapshot_;
    const auto originalGroupRange=reportGroupRange_;reportGroupRange_.reset();
    const auto canvasSize=canvas->size();
    const auto oldBand=canvas->property("la_print_band_rect"),oldColor=canvas->property("la_print_band_color");
    const auto restore=qScopeGuard([&] {
        for(const auto& state:saved)if(state.widget){state.widget->setGeometry(state.geometry);state.widget->setVisible(!state.originalHidden);}
        canvas->setFixedSize(canvasSize);
        canvas->setProperty("la_print_band_rect",oldBand); canvas->setProperty("la_print_band_color",oldColor);
        reportRunningValues_.clear();
        if(!grouping->levels.isEmpty()) {recordRows_=originalRows;rowIds_=originalIds;recordsetSnapshot_=originalSnapshot;}
        reportGroupRange_=originalGroupRange;if(!grouping->levels.isEmpty()) reportAggregateValues_.clear();
        currentRecordIndex_=savedRecord; reportPrintPage_=savedPage; reportPrintPages_=savedPages;
        loadRecord();
    });
    if(!grouping->levels.isEmpty()) {
        if(!rowIds_.isEmpty() && rowIds_.size()!=recordRows_.size()) return false;
        QVector<QVariantList> sorted;QVector<QVariant> identities;sorted.reserve(recordRows_.size());identities.reserve(rowIds_.size());
        for(const int row:grouping->order) {sorted.append(recordRows_[row]);if(!rowIds_.isEmpty()) identities.append(rowIds_[row]);}
        recordRows_=std::move(sorted);rowIds_=std::move(identities);recordsetSnapshot_.reset();
    }
    // Build each record prefix once. Pagination and repeated preview paints only
    // read these values, so split sections never accumulate the same row twice.
    try {
        qsizetype prefixCells=0;
        for(const auto& control:layout_.controls) {
            if(!control.runningSum) continue;
            if(recordRows_.size()>1000000-prefixCells) return false;
            prefixCells+=recordRows_.size();
            if(const auto footer=runningFooters.constFind(control.name.toCaseFolded());footer!=runningFooters.cend()) {
                auto& values=reportRunningValues_[control.name.toCaseFolded()];
                values.resize(recordRows_.size());const auto null=std::make_shared<linaccess::VbaValue>();for(auto& cell:values)cell=null;
                linaccess::NativeReportAggregate cumulative("sum");const auto& ranges=grouping->ranges[footer->first];
                const auto type=runningColumnTypes[footer->second];
                for(int start=0;start<recordRows_.size();) {
                    const auto range=ranges[start];if(range.first!=start || range.second<=start || range.second>recordRows_.size())return false;
                    linaccess::NativeReportAggregate subtotal("sum");
                    for(int row=start;row<range.second;++row)subtotal.add(linaccess::qtFieldValue(recordRows_[row][footer->second],type));
                    const auto value=subtotal.result();if(value.kind!=linaccess::VbaValue::Kind::Number && value.kind!=linaccess::VbaValue::Kind::Currency && value.kind!=linaccess::VbaValue::Kind::Decimal)return false;
                    cumulative.add(value);values[range.second-1]=std::make_shared<linaccess::VbaValue>(cumulative.result());start=range.second;
                }
                continue;
            }
            auto field=control.controlSource.trimmed();
            const bool counter=field=="=1";
            std::string expression;
            int column=-1;
            if(!counter && field.startsWith('=')) {
                // Keep page state, nested aggregates and impure functions out of
                // the prefix pass. The Access parser handles syntax and types.
                const auto source=field.mid(1);
                if(!linaccess::checkedRunningExpression(source))return false;
                if(recordRows_.isEmpty()) {
                    // A simple explicit Nz of a proven numeric field needs no
                    // row to prove its source. Other calculated expressions
                    // still require actual numeric evaluation on a row.
                    static const QRegularExpression zero(R"(^Nz\(\[([^\[\]]+)\],0\)$)",QRegularExpression::CaseInsensitiveOption);
                    static const QRegularExpression moneyZero(R"(^CCur\(Nz\(\[([^\[\]]+)\],0\)\)$)",QRegularExpression::CaseInsensitiveOption);
                    const auto currency=moneyZero.match(source);const auto plain=zero.match(source);const auto matched=currency.hasMatch()?currency:plain;
                    if(!matched.hasMatch())return false;
                    int column=-1;for(int i=0;i<dataColumns_.size();++i)if(dataColumns_[i].compare(matched.captured(1),Qt::CaseInsensitive)==0){if(column>=0)return false;column=i;}
                    if(column<0)return false;
                    const auto type=dataTypes_.value(dataColumns_[column].toCaseFolded(),dataColumnTypes_.value(column)).trimmed().toUpper();
                    const bool money=type=="CURRENCY_TICKS" || type=="CURRENCY_REAL";
                    if(currency.hasMatch()!=money || !(money || QSet<QString>{"INTEGER","INT","INTEGER1","INTEGER2","INTEGER4","REAL","DOUBLE","SINGLE_REAL"}.contains(type)))return false;
                }
                expression=source.toStdString();
            } else if(!counter) {
                if(field.startsWith('[') && field.endsWith(']')) field=field.mid(1,field.size()-2);
                for(int i=0;i<dataColumns_.size();++i) if(dataColumns_[i].compare(field,Qt::CaseInsensitive)==0) {column=i;break;}
                if(column<0) return false;
            }
            auto& values=reportRunningValues_[control.name.toCaseFolded()];
            linaccess::NativeReportAggregate sum("sum");
            for(int position=0;position<recordRows_.size();++position) {
                if(control.runningSum==1 && position==grouping->ranges[runningGroup][position].first)
                    sum=linaccess::NativeReportAggregate("sum");
                const auto& row=recordRows_[position];
                linaccess::VbaValue value;
                if(counter) value=linaccess::VbaValue::integer(1);
                else if(column>=0) value=linaccess::qtFieldValue(row[column],dataTypes_.value(dataColumns_[column].toCaseFolded()));
                else {
                    value=linaccess::evaluateRunningExpression(QString::fromStdString(expression),dataColumns_,dataTypes_,row);
                }
                if(value.kind!=linaccess::VbaValue::Kind::Number && value.kind!=linaccess::VbaValue::Kind::Currency && value.kind!=linaccess::VbaValue::Kind::Decimal) return false;
                sum.add(value);values.append(std::make_shared<linaccess::VbaValue>(sum.result()));
            }
        }
    } catch(const std::exception&) { return false; }
    struct Growth { QString name; int delta; };
    struct GrowthGroup { int top,bottom,delta; };
    QVector<int> detailHeights(recordRows_.size(),detail);
    QVector<QVector<Growth>> growth(recordRows_.size());
    QVector<QVector<GrowthGroup>> growthGroups(recordRows_.size());
    if (!growers.isEmpty() || !shrinkers.isEmpty()) {
        reportPrintPage_=1; reportPrintPages_=1;
        for (int row=0;row<recordRows_.size();++row) {
            resetControls(); currentRecordIndex_=row+1; loadRecord();
            for (const auto& name:growers) {
                const auto state=saved.value(name); if(state.hidden) continue;
                const int wanted=state.widget->sizeHint().height();
                const int delta=qMax(0,wanted-state.geometry.height());
                if (!delta) continue;
                if (delta>3500-detail) return false;
                for (const auto& other:layout_.controls) {
                    const auto key=other.name.toCaseFolded(); const auto peer=saved.value(key);
                    if(other.section=="Section" && key!=name && !peer.hidden && peer.geometry.intersects(state.geometry)) return false;
                }
                bool grouped=false;
                for (auto& group:growthGroups[row]) {
                    if(group.top==state.geometry.top() && group.bottom==state.geometry.bottom()) {
                        group.delta=qMax(group.delta,delta); grouped=true; break;
                    }
                    // Aligned parallel columns or disjoint vertical groups
                    // have known flow rules; staggered spans remain explicit.
                    if(state.geometry.top()<=group.bottom && state.geometry.bottom()>=group.top) return false;
                }
                if(!grouped) growthGroups[row].append({state.geometry.top(),state.geometry.bottom(),delta});
                growth[row].append({name,delta});
            }
            // Shrink only an entire aligned, non-overlapping horizontal band.
            // A fixed/taller/staggered peer or a growing peer prevents shrink;
            // the maximum needed height across the band determines all of it.
            QSet<QString> processedShrink;
            for(const auto& name:shrinkers) {
                const auto state=saved.value(name);if(state.hidden||processedShrink.contains(name))continue;
                const auto rectangle=state.geometry;QStringList peers;bool blocked=false;
                for(const auto& group:growthGroups[row])if(rectangle.top()<=group.bottom&&rectangle.bottom()>=group.top){blocked=true;break;}
                for(const auto& control:layout_.controls){
                    if(control.section!="Section")continue;const auto key=control.name.toCaseFolded();const auto peer=saved.value(key);
                    if(peer.hidden||peer.geometry.top()>rectangle.bottom()||peer.geometry.bottom()<rectangle.top())continue;
                    if(peer.geometry.top()!=rectangle.top()||peer.geometry.bottom()!=rectangle.bottom()||!control.canShrink){blocked=true;continue;}
                    for(const auto& previous:peers)if(saved.value(previous).geometry.intersects(peer.geometry))blocked=true;
                    peers.append(key);processedShrink.insert(key);
                }
                if(blocked||peers.isEmpty())continue;
                int needed=0;
                for(const auto& key:peers){const auto peer=saved.value(key);const auto* edit=qobject_cast<const QLineEdit*>(peer.widget.data());if(!edit)return false;
                    const int wanted=edit->text().isEmpty()?0:qBound(1,peer.widget->sizeHint().height(),rectangle.height());needed=qMax(needed,wanted);}
                const int delta=needed-rectangle.height();if(delta>=0)continue;
                growthGroups[row].append({rectangle.top(),rectangle.bottom(),delta});for(const auto& key:peers)growth[row].append({key,delta});
            }
            int extra=0;
            for (const auto& group:growthGroups[row]) {
                if(group.delta<0&&!sectionShrink)continue;
                if(group.delta>3500-detail-extra) return false;
                extra+=group.delta;
            }
            if(detail+extra<0)return false;detailHeights[row]=detail+extra;
        }
    }
    QVector<QMap<QString,bool>> formattedVisibility(recordRows_.size());
    QVector<QMap<QString,QMap<QString,int>>> formattedGeometry(recordRows_.size());
    QMap<QString,QMap<int,QMap<QString,QMap<QString,int>>>> formattedGroupGeometry;
    QMap<QString,QMap<int,QMap<QString,bool>>> formattedGroupVisibility;
    const auto cancelDetail=[&](int row,bool format,int pageNumber,int pageCount,int eventCount,ReportEventChanges* changes=nullptr,const QSet<QString>& duplicates={},const QString& groupHandler={},const QString& groupSection={})->bool{
        QMap<QString,linaccess::VbaValue> values;
        for(auto it=printFields.cbegin();it!=printFields.cend();++it)
            values.insert(it.key(),linaccess::qtFieldValue(recordRows_.at(row).at(it.value()),runningColumnTypes.value(it.value())));
        if(!format){values.insert("page",linaccess::VbaValue::integer(pageNumber));values.insert("pages",linaccess::VbaValue::integer(pageCount));}
        values.insert("currentrecord",linaccess::VbaValue::longInteger(row+1));
        values.insert(format?"formatcount":"printcount",linaccess::VbaValue::integer(static_cast<std::int16_t>(eventCount)));
        QMap<QString,ReportEventAppearance> appearance;
        const auto section=groupSection.isEmpty()?QString("Section"):groupSection;
        const auto changedVisibility=groupSection.isEmpty()?formattedVisibility[row]:formattedGroupVisibility.value(groupSection).value(row);
        for(const auto& key:visiblePropertyReads)if(!groupedEvents||visiblePropertySections.value(key)==section) {
            appearance[key].visible=changedVisibility.value(key,nativeVisibility.value(key));
            if(values.contains(key))appearance[key].scalar=values.value(key);
        }
        if(!format){
            for(const auto& key:fontTargets)if(!groupedEvents||fontSections.value(key)==section) {
                appearance[key].font=saved.value(key).widget->font();
                if(values.contains(key))appearance[key].scalar=values.value(key);
            }
            for(const auto& key:visibilityReads)if(!groupedEvents||visibilityReadSections.value(key)==section) {
                appearance[key].printEligible=!duplicates.contains(key);
                appearance[key].isVisible=changedVisibility.value(key,!saved.value(key).hidden)&&appearance[key].printEligible;
                if(values.contains(key))appearance[key].scalar=values.value(key);
            }
        }
        if(!format)for(const auto& key:isVisibleWriteTargets)if(!groupedEvents||isVisibleWriteSections.value(key)==section)appearance[key].writableIsVisible=true;
        for(const auto& key:(format?formatVisibility:printVisibility))
            if(!groupedEvents||(format&&visibilityControlSections.value(key)==section))appearance[key].writableVisibility=true;
        const auto changedGeometry=groupSection.isEmpty()?formattedGeometry[row]:formattedGroupGeometry.value(groupSection).value(row);
        for(const auto& key:geometryTargets){
            appearance[key].fixedGeometry=!format&&changedGeometry.contains(key)?changedGeometry.value(key):geometryValues.value(key);
            if(format&&geometryWriteTargets.contains(key)&&geometryControlSections.value(key)==section)
                appearance[key].writableGeometryBounds=QSize(layout_.width,layout_.sectionHeights.value(section));
            if(values.contains(key))appearance[key].scalar=values.value(key);
        }
        ReportPrintReadHost host(std::move(values),appearance);
        std::vector<linaccess::VbaValue> args{linaccess::VbaValue::integer(0),linaccess::VbaValue::integer(static_cast<std::int16_t>(eventCount))};
        const auto result=linaccess::executeVbaProcedureWithArguments(sectionModule.toUtf8().toStdString(),(groupHandler.isEmpty()?(format?formatHandler:printHandler):groupHandler).toStdString(),host,args);
        if(result.status!=linaccess::VbaExecutionStatus::Completed)throw std::runtime_error(result.explanation);
        if(changes)*changes=host.changes();
        return args[0].truthy();
    };
    if(detailFormat&&!groupedEvents){
        // Prove no retreat or second formatting pass is needed even before
        // applying Cancel. Unlike Print, Format cancellation consumes no height.
        const qint64 originalHeight=qint64(detail)*recordRows_.size()+header+footer+height("FormHeader")+height("FormFooter");
        if(!outputDetail||detail<=0||originalHeight>pageHeight||separateFooter||
           layout_.detailForceNewPage||layout_.reportHeaderForceNewPage||layout_.reportFooterForceNewPage||!calculated.isEmpty())
            return printFailure("Format benötigt einen festen einseitigen Bericht ohne Seitenumbrüche oder berechnete Steuerelemente.");
        try{for(int row=0;row<recordRows_.size();++row){
            ReportEventChanges changes;
            if(cancelDetail(row,true,0,0,1,&changes))detailHeights[row]=0;
            else {formattedVisibility[row]=std::move(changes.visibility);formattedGeometry[row]=std::move(changes.geometry);}
        }}
        catch(const std::exception& error){return printFailure(QString::fromUtf8(error.what()));}
    }
    QMap<QString,QSet<int>> cancelledGroupFormats;
    if(groupedFormatting){
        qint64 originalHeight=qint64(detail)*recordRows_.size()+header+footer+height("FormHeader")+height("FormFooter");
        for(const auto& section:printLayout.reportGroupSections)if(section.forceNewPage)
            return printFailure("Gruppen-Format unterstützt noch keine erzwungenen Seitenwechsel.");
        if(!outputDetail||detail<=0||separateFooter||layout_.detailForceNewPage||layout_.reportHeaderForceNewPage||layout_.reportFooterForceNewPage||!calculated.isEmpty())
            return printFailure("Gruppen-Format benötigt einen festen einseitigen Bericht ohne Seitenumbrüche oder berechnete Steuerelemente.");
        for(int level=0;level<grouping->levels.size();++level){
            const auto& group=grouping->levels[level];
            for(int row=0;row<recordRows_.size();++row)if(grouping->ranges[level][row].first==row)
                originalHeight+=height(group.header)+height(group.footer);
        }
        // Prove the original (not yet filtered) report fits before any
        // callbacks, so FormatCount=1 and no Retreat are justified.
        if(originalHeight>pageHeight)return printFailure("Gruppen-Format benötigt einen vollständig einseitigen Ausgangsbericht.");
        for(auto it=groupFormatHandlers.cbegin();it!=groupFormatHandlers.cend();++it)if(height(it.key())<=0)
            return printFailure("Nicht sichtbare Gruppen-Format-Abschnitte benötigen einen eigenen Ereignisablauf.");
        const auto formatGroup=[&](const QString& section,int row,const QPair<int,int>& scope){
            if(!groupFormatHandlers.contains(section))return;
            ReportEventChanges changes;
            if(cancelDetail(row,true,0,0,1,&changes,{},groupFormatHandlers.value(section),section))
                cancelledGroupFormats[section].insert(scope.first);
            else {
                if(!changes.geometry.isEmpty())formattedGroupGeometry[section].insert(row,std::move(changes.geometry));
                if(!changes.visibility.isEmpty())formattedGroupVisibility[section].insert(row,std::move(changes.visibility));
            }
        };
        try{
            for(int row=0;row<recordRows_.size();++row){
                for(int level=0;level<grouping->levels.size();++level){
                    const auto scope=grouping->ranges[level][row];
                    if(scope.first==row)formatGroup(grouping->levels[level].header,row,scope);
                }
                if(detailFormat) {
                    ReportEventChanges changes;
                    if(cancelDetail(row,true,0,0,1,&changes))detailHeights[row]=0;
                    else {formattedGeometry[row]=std::move(changes.geometry);formattedVisibility[row]=std::move(changes.visibility);}
                }
                for(int level=grouping->levels.size()-1;level>=0;--level){
                    const auto scope=grouping->ranges[level][row];
                    if(scope.second==row+1)formatGroup(grouping->levels[level].footer,row,scope);
                }
            }
        }catch(const std::exception& error){return printFailure(QString::fromUtf8(error.what()));}
    }
    const auto applyGrowth=[&](int row) {
        for(const auto& control:layout_.controls) {
            if(control.section!="Section") continue;
            const auto key=control.name.toCaseFolded(); const auto state=saved.value(key);
            auto rectangle=state.geometry; int shift=0;
            for(const auto& group:growthGroups[row])
                if(state.geometry.top()>group.bottom) shift+=group.delta;
            rectangle.translate(0,shift);
            for(const auto& change:growth[row])
                if(change.name==key) rectangle.setHeight(rectangle.height()+change.delta);
            state.widget->setGeometry(rectangle);
        }
    };
    struct Band { QString section; int y,record,page,height,slice; QPicture commands;std::optional<QPair<int,int>> group;bool cancelled{};int printCount{1}; };
    QVector<Band> bands;
    int pageNumber=1;
    int record=recordRows_.isEmpty() ? 0 : 1;
    const auto append=[&](const QString& section,int y,int row,std::optional<QPair<int,int>> scope={}) {
        const int size=section=="Section" && row>0 ? detailHeights[row-1] : height(section);
        if (size) bands.append({section,y,row,pageNumber,size,0,{},scope});
    };
    append("FormHeader",0,record);
    if(header) append("PageHeader",height("FormHeader"),record);
    int y=height("FormHeader")+header;
    int bodyTop=header;QVector<std::optional<QPair<int,int>>> activeHeaders(grouping->levels.size());
    const auto finishPage=[&] {if(footer) append("PageFooter",pageHeight-footer,record);};
    const auto startPage=[&](int row,bool reportFooter=false) -> bool {
        ++pageNumber;record=row;
        header=pageBandHeight("PageHeader",layout_.reportPageHeader,false,reportFooter);
        footer=pageBandHeight("PageFooter",layout_.reportPageFooter,false,reportFooter);
        if(header) append("PageHeader",0,record);y=header;
        if(pageHeight<=header+footer) return false;
        if(!reportFooter) for(int level=0;level<grouping->levels.size();++level) {
            const auto& group=grouping->levels[level];const auto scope=activeHeaders[level];
            if(!group.repeatHeader || !scope || row<scope->first+1 || row>scope->second) continue;
            const int size=height(group.header);if(y+size>=pageHeight-footer) return false;
            append(group.header,y,scope->first+1,*scope);y+=size;
        }
        bodyTop=y;return true;
    };
    // Precalculate actual detail and nested band sizes. Whole groups need
    // both headers and footers; first-detail groups need every header that
    // opens at this row before the first detail can be printed.
    const bool keepGroups=std::any_of(grouping->levels.cbegin(),grouping->levels.cend(),[](const auto& level){return level.keepTogether!=0;});
    const bool explicitDetailKeep=layout_.sectionKeepTogether.contains("Section");
    const bool storedDetailKeep=layout_.sectionKeepTogether.value("Section");
    const bool keepSmallDetail=keepGroups || storedDetailKeep;
    QVector<qint64> detailPrefix;
    QVector<QVector<qint64>> groupBandPrefixes;
    if(keepGroups) {
        // Explicit detail breaks and group keep rules need an independent
        // precedence oracle rather than silently ignoring either setting.
        if(layout_.detailForceNewPage) return false;
        detailPrefix.resize(recordRows_.size()+1);
        for(int row=0;row<recordRows_.size();++row) detailPrefix[row+1]=detailPrefix[row]+detailHeights[row];
        groupBandPrefixes.resize(grouping->levels.size());
        for(int level=0;level<grouping->levels.size();++level) {
            auto& prefix=groupBandPrefixes[level];prefix.resize(recordRows_.size()+1);
            const auto& group=grouping->levels[level];
            for(int row=0;row<recordRows_.size();++row) {
                const auto scope=grouping->ranges[level][row];
                prefix[row+1]=prefix[row]+(scope.first==row?height(group.header):0)+(scope.second==row+1?height(group.footer):0);
            }
        }
    }
    const auto keepAtGroupStart=[&](int row)->bool {
        if(!keepGroups) return true;
        qint64 newPageCapacity=pageHeight-pageBandHeight("PageHeader",layout_.reportPageHeader,false,false)
            -pageBandHeight("PageFooter",layout_.reportPageFooter,false,false);
        for(int level=0;level<grouping->levels.size();++level) {
            const auto& group=grouping->levels[level];const auto scope=activeHeaders[level];
            if(group.repeatHeader && scope && row>=scope->first && row<scope->second) newPageCapacity-=height(group.header);
        }
        // Keep requirements are considered independently: an oversized
        // outer group must not suppress a smaller nested group's rule.
        qint64 openHeaders=0;
        for(int level=0;level<grouping->levels.size();++level)
            if(grouping->ranges[level][row].first==row) openHeaders+=height(grouping->levels[level].header);
        qint64 ancestorHeaders=0;bool move=false;
        for(int level=0;level<grouping->levels.size();++level) {
            const auto& group=grouping->levels[level];const auto scope=grouping->ranges[level][row];
            if(scope.first!=row) continue;
            qint64 needed=0;
            if(group.keepTogether==1) {
                needed=ancestorHeaders+detailPrefix[scope.second]-detailPrefix[row];
                for(int child=level;child<grouping->levels.size();++child)
                    needed+=groupBandPrefixes[child][scope.second]-groupBandPrefixes[child][row];
            } else if(group.keepTogether==2 && !group.header.isEmpty())
                needed=openHeaders+detailHeights[row];
            if(needed>pageHeight-footer-y && needed<=newPageCapacity && y>bodyTop) move=true;
            ancestorHeaders+=height(group.header);
        }
        if(move) {finishPage();return startPage(row+1);}
        return true;
    };
    bool pendingBodyBreak=(layout_.reportHeaderForceNewPage&2)!=0;
    QMap<QString,int> groupBreaks;for(const auto& band:printLayout.reportGroupSections)groupBreaks.insert(band.section,band.forceNewPage);
    const auto appendGroup=[&](const QString& section,int row,QPair<int,int> scope) {
        const int size=height(section);if(section.isEmpty() || size==0 || cancelledGroupFormats.value(section).contains(scope.first)) return true;
        const int force=groupBreaks.value(section);
        if((pendingBodyBreak||(force&1)) && y>bodyTop) {finishPage();if(!startPage(row)) return false;}pendingBodyBreak=false;
        if(size>pageHeight-bodyTop-footer) return false;
        if(y+size>pageHeight-footer) {finishPage();if(!startPage(row)) return false;}
        if(pageHeight<=header+footer || size>pageHeight-bodyTop-footer) return false;
        append(section,y,row,scope);y+=size;pendingBodyBreak=(force&2)!=0;return true;
    };
    const auto closeGroups=[&](int row) {
        for(int level=grouping->levels.size()-1;level>=0;--level) if(grouping->ranges[level][row].second==row+1) {
            if(!appendGroup(grouping->levels[level].footer,row+1,grouping->ranges[level][row])) return false;
            activeHeaders[level].reset();
        }
        return true;
    };
    for (int row=0;row<recordRows_.size();++row) {
        if(pendingBodyBreak && y>bodyTop) {finishPage();if(!startPage(row+1)) return false;}pendingBodyBreak=false;
        if(!keepAtGroupStart(row)) return false;
        for(int level=0;level<grouping->levels.size();++level) if(grouping->ranges[level][row].first==row) {
            if(!appendGroup(grouping->levels[level].header,row+1,grouping->ranges[level][row])) return false;
            if(!grouping->levels[level].header.isEmpty()) activeHeaders[level]=grouping->ranges[level][row];
        }
        if((pendingBodyBreak||(layout_.detailForceNewPage&1)) && y>bodyTop) {finishPage();if(!startPage(row+1)) return false;}
        pendingBodyBreak=false;
        const int size=detailHeights[row];
        if(pageHeight<=header+footer) return false;
        if(y+size>pageHeight-footer && y>bodyTop && ((keepSmallDetail && size<=pageHeight-bodyTop-footer) || (explicitDetailKeep && storedDetailKeep))) {finishPage();if(!startPage(row+1))return false;}
        record=row+1;
        if(pageHeight<=header+footer) return false;
        if(size<=pageHeight-footer-y) {
            append("Section",y,record); y+=size;
            pendingBodyBreak=(layout_.detailForceNewPage&2)!=0;if(!closeGroups(row)) return false;continue;
        }
        resetControls(); applyGrowth(row); currentRecordIndex_=record; loadRecord();
        QVector<QPair<int,int>> forbidden;
        const int origin=qRound(layout_.sectionOffsets.value("Section")/15.0);
        for(const auto& control:layout_.controls) {
            if(control.section!="Section") continue;
            const auto state=saved.value(control.name.toCaseFolded());
            if(state.hidden || state.widget->height()<=0) continue;
            if(const auto* text=(control.canGrow || control.canShrink) ? dynamic_cast<const NativeReportTextLayout*>(state.widget.data()) : nullptr) {
                for(const auto& line:text->reportTextLines()) {
                    const int top=qFloor(state.widget->y()-origin+line.top());
                    const int bottom=qCeil(state.widget->y()-origin+line.bottom());
                    // Fixed-height text remains clipped as designed.
                    const int limit=state.widget->geometry().bottom()+1-origin;
                    if(top<limit) forbidden.append({top,qMin(bottom,limit)});
                }
            } else forbidden.append({state.widget->y()-origin,state.widget->geometry().bottom()+1-origin});
        }
        int slice=0;
        while(slice<size) {
            if(pageHeight<=header+footer) return false;
            const int available=pageHeight-footer-y;
            int end=qMin(size,slice+available);
            // Moving a cut upward can enter another column's line. Iterate
            // until the boundary lies outside every native text line/control.
            bool moved=true;
            while(moved) {
                moved=false;
                for(const auto& span:forbidden) if(end>span.first && end<span.second) {
                    end=span.first; moved=true;
                }
            }
            if(end<=slice) {
                if(y>bodyTop) { finishPage(); if(!startPage(record)) return false; continue; }
                return false;
            }
            bands.append({"Section",y,record,pageNumber,end-slice,slice,{}});
            y+=end-slice; slice=end;
            if(slice<size) { finishPage(); if(!startPage(record)) return false; }
        }
        pendingBodyBreak=(layout_.detailForceNewPage&2)!=0;if(!closeGroups(row)) return false;
    }
    if((pendingBodyBreak || (layout_.reportFooterForceNewPage&1) || separateFooter) && hasReportFooter && y>bodyTop) {finishPage();if(!startPage(record,true)) return false;}
    if (y+height("FormFooter")>pageHeight-footer) {finishPage();if(!startPage(record,true)) return false;}
    if(pageHeight<=header+footer || y+height("FormFooter")>pageHeight-footer) return false;
    append("FormFooter",y,record);finishPage();
    if (pageNumber>32767) return false;
    QVector<QSet<QString>> hiddenDuplicates(recordRows_.size());
    if(!hideDupColumns.isEmpty()){
        QVector<int> rowPages(recordRows_.size());for(const auto& band:bands)if(band.section=="Section"&&band.record>0){if(band.slice||rowPages[band.record-1]){setProperty("la_report_output_error","HideDuplicates (Duplikate ausblenden) bei seitenübergreifenden Detailabschnitten wird noch nicht unterstützt. Die Ausgabe wurde abgebrochen, ohne die Berichtseinstellungen zu ändern.");return false;}rowPages[band.record-1]=band.page;}
        try{for(int row=1;row<recordRows_.size();++row){
            if(!rowPages[row]||rowPages[row]!=rowPages[row-1])continue;
            bool groupStart=false;for(const auto& ranges:grouping->ranges)if(ranges[row].first==row){groupStart=true;break;}if(groupStart)continue;
            for(auto item=hideDupColumns.cbegin();item!=hideDupColumns.cend();++item){const int column=item.value();const auto type=runningColumnTypes.value(column);const auto previous=linaccess::qtFieldValue(recordRows_[row-1][column],type),current=linaccess::qtFieldValue(recordRows_[row][column],type);bool same=false;
                if(previous.kind==current.kind){if(current.kind==linaccess::VbaValue::Kind::Null)same=true;else if(current.kind==linaccess::VbaValue::Kind::Text)same=current.text==previous.text;else same=linaccess::nativeFindEqual(previous,current);}if(same)hiddenDuplicates[row].insert(item.key());}
        }}catch(const std::exception&){return false;}
    }
    if(printer.printRange()!=QPrinter::AllPages && printer.printRange()!=QPrinter::PageRange) return false;
    const int first=printer.printRange()==QPrinter::PageRange ? printer.fromPage() : 1;
    const int requestedLast=printer.printRange()==QPrinter::PageRange ? printer.toPage() : pageNumber;
    const int last=qMin(pageNumber,requestedLast);
    const int requestedCopies=printer.copyCount();
    if(first<1 || requestedLast<first || first>last || requestedCopies<1 || requestedCopies>100) return false;
    if(detailPrint){
        // Count actual already-planned contiguous slices, not render calls
        // or copies. A record's first slice is 1 on whichever page it starts.
        struct DetailProgress{int end{},page{},count{};};
        QVector<DetailProgress> progress(detailHeights.size());
        bool splitDetail=false;
        for(auto& band:bands)if(band.section=="Section"&&band.record>0){
            if(band.record>detailHeights.size()||band.height<=0||band.page<1||band.page>pageNumber)
                return printFailure("Ungültige Detailabschnittsfolge.");
            auto& stage=progress[band.record-1];
            if(band.slice!=stage.end||band.height>detailHeights[band.record-1]-stage.end||
               (stage.count&&band.page!=stage.page+1)||stage.count>=32767)
                return printFailure("Ungültige PrintCount-Fortsetzungsfolge.");
            stage.end+=band.height;stage.page=band.page;band.printCount=++stage.count;
            splitDetail|=stage.count>1;
        }
        for(int row=0;row<progress.size();++row)if(progress[row].end!=detailHeights[row])
            return printFailure("Unvollständige Detailabschnittsfolge.");
        if(splitDetail&&(groupedEvents||detailFormat||!fontTargets.isEmpty()||!printVisibility.isEmpty()||!geometryTargets.isEmpty()||!hideDupColumns.isEmpty()||
           printer.printRange()!=QPrinter::AllPages||QRegularExpression(R"(\bIsVisible\b)",QRegularExpression::CaseInsensitiveOption).match(vba_).hasMatch()))
            return printFailure("PrintCount-Fortsetzungen unterstützen nur lesende Cancel-Prozeduren für alle Seiten.");
    }
    if(groupedEvents){
        if(groupedFormatting&&pageNumber!=1)return printFailure("Nicht belegte einseitige Gruppen-Format-Folge.");
        QMap<QString,QSet<int>> seen;QSet<int> seenDetails;
        for(const auto& band:bands){
            if(band.section=="Section"){
                if(band.slice||band.record<1||band.record>detailHeights.size()||band.height!=detailHeights[band.record-1]||seenDetails.contains(band.record))
                    return printFailure("Geteilte oder mehrdeutige Detailabschnitte mit Gruppenereignissen werden noch nicht unterstützt.");
                seenDetails.insert(band.record);
            }
            if(!groupEventLevels.contains(band.section))continue;
            const int level=groupEventLevels.value(band.section,-1);
            if(level<0||level>=grouping->ranges.size()||!band.group||band.record<1||band.record>recordRows_.size()||
               band.slice||band.height!=height(band.section)||band.group->first<0||band.group->second>recordRows_.size()||
               grouping->ranges[level][band.record-1]!=*band.group||
               band.record!=(groupHeaderEvents.contains(band.section)?band.group->first+1:band.group->second)||
               seen[band.section].contains(band.group->first))
                return printFailure("Nicht belegter erster/letzter Gruppendatensatz.");
            seen[band.section].insert(band.group->first);
        }
        for(int row=0;row<detailHeights.size();++row)
            if(seenDetails.contains(row+1)!=(detailHeights[row]>0))return printFailure("Unvollständige gruppierte Detailabschnittsfolge.");
        for(auto it=groupEventLevels.cbegin();it!=groupEventLevels.cend();++it){
            QSet<int> expected;
            if(height(it.key())>0)for(int row=0;row<grouping->ranges[it.value()].size();++row)
                if(grouping->ranges[it.value()][row].first==row&&!cancelledGroupFormats.value(it.key()).contains(row))expected.insert(row);
            if(seen.value(it.key())!=expected)return printFailure("Unvollständige Gruppenabschnittsfolge.");
        }
    }
    reportPrintPages_=pageNumber;
    QVector<QVector<int>> pageBands(pageNumber+1);
    for(int i=0;i<bands.size();++i)pageBands[bands[i].page].append(i);
    QVector<QPicture> pageOverlays(pageBorder?pageNumber+1:0);
    for(int sourcePage=1;sourcePage<=pageNumber;++sourcePage){
    for(const int bandIndex:pageBands[sourcePage]){
        auto& band=bands[bandIndex];
        resetControls();
        if(band.section=="Section" && band.record>0) applyGrowth(band.record-1);
        reportGroupRange_=band.group;
        currentRecordIndex_=band.record; reportPrintPage_=band.page; loadRecord();
        for (const auto& name:calculated.value(band.section)) {
            const auto* widget=controls_.value(name.toCaseFolded()).data();
            const auto error=widget?widget->property("la_calculation_error").toInt():438;
            if(error){setProperty("la_report_output_error",QString("ReportControlCalculation: Berechnung für %1 nicht verfügbar (%2).").arg(name).arg(error));return false;}
        }
        for(const auto& control:layout_.controls) if(control.section==band.section) {
            const auto widget=controls_.value(control.name.toCaseFolded());
            if(widget && widget->property("la_format_error").toInt()){
                setProperty("la_report_output_error",QString("ReportControlFormat: Anzeigeformat für %1 nicht verfügbar (%2).").arg(control.name).arg(widget->property("la_format_error").toInt()));
                return false;
            }
        }
        if(band.record>0) {
            const auto geometry=band.section=="Section"?formattedGeometry[band.record-1]:formattedGroupGeometry.value(band.section).value(band.record-1);
            for(auto it=geometry.cbegin();it!=geometry.cend();++it) {
                const auto definition=std::find_if(layout_.controls.cbegin(),layout_.controls.cend(),[&](const auto& control){return control.name.toCaseFolded()==it.key();});
                auto* widget=saved.value(it.key()).widget.data();
                if(definition==layout_.controls.cend()||!widget||definition->section!=band.section)return printFailure("Format-Steuerelement nicht verfügbar.");
                auto proposed=*definition;proposed.left=it.value().value("left");
                proposed.top=layout_.sectionOffsets.value(band.section)+it.value().value("top");
                proposed.width=it.value().value("width");proposed.height=it.value().value("height");
                const auto rectangle=linaccess::nativeReportControlGeometry(layout_,proposed);
                if(!rectangle)return printFailure("Format-Steuerelement außerhalb des belegten Abschnitts.");
                widget->setGeometry(*rectangle);
                if(widget->geometry()!=*rectangle)return printFailure("Format-Steuerelement kann nicht exakt dargestellt werden.");
            }
        }
        QMap<QString,bool> bandVisibility;
        if(band.record>0)bandVisibility=band.section=="Section"?formattedVisibility[band.record-1]:formattedGroupVisibility.value(band.section).value(band.record-1);
        QMap<QString,QFont> originalFonts;
        const auto restoreFonts=qScopeGuard([&]{for(auto it=originalFonts.cbegin();it!=originalFonts.cend();++it)if(saved.value(it.key()).widget)saved.value(it.key()).widget->setFont(it.value());});
        if(detailPrint&&band.section=="Section"&&band.record>0&&band.page>=first&&band.page<=last){
            try{
                ReportEventChanges changes;
                if(cancelDetail(band.record-1,false,band.page,pageNumber,band.printCount,&changes,hiddenDuplicates[band.record-1])){band.cancelled=true;continue;}
                for(auto it=changes.visibility.cbegin();it!=changes.visibility.cend();++it)bandVisibility.insert(it.key(),it.value());
                for(auto it=changes.fonts.cbegin();it!=changes.fonts.cend();++it){
                    auto* widget=saved.value(it.key()).widget.data();if(!widget)return false;
                    originalFonts.insert(it.key(),widget->font());widget->setFont(it.value());
                }
            }catch(const std::exception& error){return printFailure(QString::fromUtf8(error.what()));}
        }
        if(groupPrintHandlers.contains(band.section)&&band.page>=first&&band.page<=last){
            try{
                ReportEventChanges changes;
                if(cancelDetail(band.record-1,false,band.page,pageNumber,1,&changes,{},groupPrintHandlers.value(band.section),band.section)){band.cancelled=true;continue;}
                for(auto it=changes.visibility.cbegin();it!=changes.visibility.cend();++it)bandVisibility.insert(it.key(),it.value());
                for(auto it=changes.fonts.cbegin();it!=changes.fonts.cend();++it){
                    auto* widget=saved.value(it.key()).widget.data();if(!widget)return false;
                    originalFonts.insert(it.key(),widget->font());widget->setFont(it.value());
                }
            }catch(const std::exception& error){return printFailure(QString::fromUtf8(error.what()));}
        }
        // A recorded band uses its own actual row, not the current screen
        // text or previous group's style. Restore both font and palette
        // after every band, including early-return failures.
        QMap<QString,QPalette> originalConditionalPalettes;
        const auto restoreConditionalPalette=qScopeGuard([&]{for(auto it=originalConditionalPalettes.cbegin();it!=originalConditionalPalettes.cend();++it)if(saved.value(it.key()).widget)saved.value(it.key()).widget->setPalette(it.value());});
        if(!conditionalPaint.isEmpty()){
            try{
                for(auto it=conditionalPaint.cbegin();it!=conditionalPaint.cend();++it){
                    if(it->section!=band.section)continue;
                    if(it->reportFooter){
                        if(band.group||band.record!=recordRows_.size()||band.slice||band.height!=height(band.section))
                            return controlFailure("ReportConditionalFormat: Berichtsbereich nicht eindeutig belegt.");
                    }else if(band.record<=0||band.record>recordRows_.size())return controlFailure("ReportConditionalFormat: Datensatz fehlt.");
                    if(it->groupLevel>=0){
                        const auto level=it->groupLevel;
                        if(!band.group||band.record!=(it->header?band.group->first+1:band.group->second)||level>=grouping->ranges.size()||band.record>grouping->ranges[level].size()||
                           grouping->ranges[level][band.record-1]!=*band.group||band.slice)return controlFailure("ReportConditionalFormat: Gruppenbereich nicht eindeutig belegt.");
                    }
                    const auto definition=std::find_if(layout_.controls.cbegin(),layout_.controls.cend(),[&](const auto& c){return c.name.toCaseFolded()==it.key();});
                    auto* widget=saved.value(it.key()).widget.data();
                    if(definition==layout_.controls.cend()||!widget)return controlFailure("ReportConditionalFormat: Steuerelement fehlt.");
                    for(const auto& rule:it->rules){
                        linaccess::VbaValue operand;
                        if(!rule.aggregateControl.isEmpty()){
                            const auto* aggregateWidget=controls_.value(rule.aggregateControl).data();
                            const auto cached=calculatedValues_.value(rule.aggregateControl);
                            if(!aggregateWidget||!cached||aggregateWidget->property("la_calculation_error").toInt()||!calculatingControls_.isEmpty())
                                return controlFailure("ReportConditionalFormat: Berechneter Gruppenwert fehlt.");
                            // The ordinary report calculation just loaded
                            // this exact group or report range; no second aggregate or
                            // arbitrary expression execution during styling.
                            operand=*cached;
                        }else if(rule.groupConstantField){
                            if(!band.group||band.group->first<0||band.group->second<=band.group->first||band.group->second>recordRows_.size())
                                return controlFailure("ReportConditionalFormat: Gruppenbereich fehlt.");
                            const auto type=runningColumnTypes[rule.column];
                            operand=linaccess::qtFieldValue(recordRows_[band.group->first].value(rule.column),type);
                            const bool isNull=operand.kind==linaccess::VbaValue::Kind::Null;
                            const bool textOperand=rule.condition.textComparison()||(rule.condition.nullTest()&&QSet<QString>{"TEXT","MEMO","LONGTEXT","CHAR","VARCHAR"}.contains(type.toUpper()));
                            if(!isNull&&rule.condition.textComparison())(void)linaccess::nativeConditionalFoldText(operand);
                            const auto exact=isNull||textOperand?linaccess::VbaValue{}:linaccess::nativeConditionalNumber(operand,false);
                            for(int row=band.group->first+1;row<band.group->second;++row){
                                const auto value=linaccess::qtFieldValue(recordRows_[row].value(rule.column),type);
                                if((value.kind==linaccess::VbaValue::Kind::Null)!=isNull)
                                    return controlFailure("ReportConditionalFormat: Gruppen-Kopfwert ist nicht konstant.");
                                if(isNull)continue;
                                // The comparison itself follows the bounded text lane. Proving
                                // one actual header value is stricter: case or value variation
                                // across the group cannot establish which row Access would use.
                                const bool same=textOperand?(value.kind==operand.kind&&value.text==operand.text):
                                    linaccess::decimalCompare(linaccess::nativeConditionalNumber(value,false),exact)==0;
                                if(!same)return controlFailure("ReportConditionalFormat: Gruppen-Kopfwert ist nicht konstant.");
                            }
                        }else operand=linaccess::qtFieldValue(recordRows_[band.record-1].value(rule.column),runningColumnTypes[rule.column]);
                        if(!rule.condition.matches(operand))continue;
                        originalFonts.insert(it.key(),widget->font());originalConditionalPalettes.insert(it.key(),widget->palette());
                        auto effective=*definition;const auto& style=rule.condition.style;
                        effective.font.weight=style.bold?700:400;effective.font.italic=style.italic;effective.font.underline=style.underline;
                        effective.foreColor=style.foreColor;effective.backColor=style.backColor;
                        // BackColor does not override an original transparent
                        // BackStyle. The existing background painter keeps it
                        // transparent while applying the matched foreground.
                        applyControlFont(widget,effective);applyForeColor(widget,effective);applyControlBackground(widget,effective);
                        break;
                    }
                }
            }catch(const std::exception&){return controlFailure("ReportConditionalFormat: Regelwert nicht vollständig unterstützt.");}
        }
        const int offset=qRound(layout_.sectionOffsets.value(band.section)/15.0)+band.slice;
        const QRect fragment(0,offset,canvas->width(),band.height);
        struct LookupPaint {QRect rect;QFont font;QColor foreground,background;bool opaque;int alignment;QString text;};
        QVector<LookupPaint> lookupPaints;
        QVector<NativeReportTextLayout*> clipped;
        const auto clearClips=qScopeGuard([&] { for(auto* text:clipped) text->setReportTextClip({}); });
        for (const auto& control:layout_.controls) {
            const auto state=saved.value(control.name.toCaseFolded());
            const bool duplicate=band.section=="Section"&&band.record>0&&hiddenDuplicates[band.record-1].contains(control.name.toCaseFolded());
            const bool visible=bandVisibility.value(control.name.toCaseFolded(),!state.hidden) && !duplicate && control.section==band.section && state.widget->geometry().intersects(fragment);
            if(const auto lookup=reportLookups.constFind(control.name.toCaseFolded());lookup!=reportLookups.cend()) {
                state.widget->setVisible(false); // no editor border, arrows or raw key
                if(visible){
                    if(band.record<=0||band.record>recordRows_.size())return false;
                    try{
                        const auto caption=lookup->caption(recordRows_[band.record-1].value(lookup->recordColumn));
                        const int alignment=control.textAlign==2?Qt::AlignHCenter:control.textAlign==3||(control.textAlign==0&&caption.numeric)?Qt::AlignRight:Qt::AlignLeft;
                        const auto font=state.widget->font();const auto palette=state.widget->palette();
                        lookupPaints.append({state.widget->geometry().translated(0,-offset),font,control.foreColor?resolveOleColor(*control.foreColor):palette.color(QPalette::Text),control.backColor?resolveOleColor(*control.backColor):QColor(Qt::white),control.backStyle==1,alignment,caption.text});
                    }catch(const std::exception&){return controlFailure("ReportLookupValue: Berichtsschlüssel nicht verfügbar.");}
                }
                continue;
            }
            state.widget->setVisible(visible);
            if(visible) if(auto* text=dynamic_cast<NativeReportTextLayout*>(state.widget.data())) {
                text->setReportTextClip(fragment.translated(-state.widget->pos())); clipped.append(text);
            }
        }
        if(offset+band.height>3500) return false;
        canvas->setFixedHeight(qMax(canvasSize.height(),offset+band.height));
        canvas->setProperty("la_print_band_rect",QRect(0,offset,qRound(layout_.width/15.0),band.height));
        canvas->setProperty("la_print_band_color",layout_.sectionBackColors.contains(band.section)
            ? resolveOleColor(layout_.sectionBackColors.value(band.section)) : QColor(Qt::white));
        QPainter recording(&band.commands);
        if(reportHasRaster)recording.setRenderHint(QPainter::LosslessImageRendering);
        recording.setClipRect(QRect(0,0,canvas->width(),band.height));
        canvas->render(&recording,QPoint(),QRegion(0,offset,canvas->width(),band.height));
        for(const auto& paint:lookupPaints){recording.save();recording.setClipRect(paint.rect,Qt::IntersectClip);if(paint.opaque)recording.fillRect(paint.rect,paint.background);recording.setFont(paint.font);recording.setPen(paint.foreground);recording.drawText(paint.rect.adjusted(1,0,-1,0),paint.alignment|Qt::AlignVCenter|Qt::TextSingleLine,paint.text);recording.restore();}
        if (!recording.end()) return false;
    }
        // Every source page has now completed its section Print processing,
        // including a cancelled final band. Record its independent overlay
        // before opening the printer; replay never dispatches another event.
        if(pageBorder&&sourcePage>=first&&sourcePage<=last){
            const qreal width=page.width()/scaleX,height=page.height()/scaleY;
            if(!recordPageGraphics(pageOverlays[sourcePage],pageDrawings,width,height,sourcePage,pageNumber))
                return printFailure("Ungültige oder nicht unterstützte Page-Zeichnung.");
        }
    }

    const int copies=printer.outputFormat()==QPrinter::PdfFormat || !printer.supportsMultipleCopies() ? requestedCopies : 1;
    if(copies>1 && static_cast<qint64>(last-first+1)*copies>10000) return false;
    const bool collated=printer.collateCopies(),reverse=printer.pageOrder()==QPrinter::LastPageFirst;
    // Record each source page once; copies never rerun calculations or events.
    if(copies>1) printer.setCopyCount(1);
    const auto restoreCopies=qScopeGuard([&] {if(copies>1) printer.setCopyCount(requestedCopies);});
    QPainter painter;
    if (!painter.begin(&printer)) return false;
    painter.scale(scaleX,scaleY);
    if(reportHasRaster)painter.setRenderHint(QPainter::LosslessImageRendering);
    int printed=0;
    const auto draw=[&](int sourcePage) {
        if(printed++ && !printer.newPage()) return false;
        for(const int index:pageBands[sourcePage]) {
            auto& band=bands[index];if(band.cancelled)continue;
            painter.save(); painter.translate(0,band.y);
            painter.setClipRect(QRect(0,0,canvas->width(),band.height));
            painter.scale(double(band.commands.logicalDpiX())/printer.logicalDpiX(),
                          double(band.commands.logicalDpiY())/printer.logicalDpiY());
            const bool painted=band.commands.play(&painter);painter.restore();if(!painted) return false;
        }
        if(pageBorder&&!pageOverlays[sourcePage].isNull()){
            auto& overlay=pageOverlays[sourcePage];
            painter.save();painter.scale(double(overlay.logicalDpiX())/printer.logicalDpiX(),double(overlay.logicalDpiY())/printer.logicalDpiY());
            const bool painted=overlay.play(&painter);painter.restore();if(!painted)return false;
        }
        return true;
    };
    if(collated) {
        for(int copy=0;copy<copies;++copy) for(int offset=0;offset<=last-first;++offset)
            if(!draw(reverse ? last-offset : first+offset)) {painter.end();return false;}
    } else {
        for(int offset=0;offset<=last-first;++offset) for(int copy=0;copy<copies;++copy)
            if(!draw(reverse ? last-offset : first+offset)) {painter.end();return false;}
    }
    return painter.end();
}

bool AccessFormPreview::exportLayoutPdf(const QString& path) { return writePdf(path,false); }
bool AccessFormPreview::exportReportPdf(const QString& path) { return writePdf(path,true); }
bool AccessFormPreview::writePdf(const QString& path,bool report,const QPrinter* settings) {
    setProperty("la_report_output_error",QString{});
    if(openCancelled_ || closed_) return false;
    if(report) {
        const auto missing=missingReportGroupSettings(layout_);
        if(!missing.isEmpty()) {setProperty("la_report_output_error",missing);return false;}
    }
    if(path.contains(QChar(0)) || QFileInfo(path).isSymLink() || QFileInfo(path).suffix().compare("pdf",Qt::CaseInsensitive)!=0) return false;
    const auto destination=QFileInfo(path).canonicalFilePath(),database=QFileInfo(db_.databaseName()).canonicalFilePath();
    if(!destination.isEmpty() && !database.isEmpty() && destination==database) return false;
    QTemporaryDir temporary;
    if (!temporary.isValid()) return false;
    const auto generated = temporary.filePath("layout.pdf");
    {
        QPrinter printer(QPrinter::HighResolution);
        printer.setOutputFormat(QPrinter::PdfFormat);
        printer.setOutputFileName(generated);
        if(settings) {
            if(!printer.setPageLayout(settings->pageLayout())) return false;
            printer.setFromTo(settings->fromPage(),settings->toPage());printer.setPrintRange(settings->printRange());
            printer.setPageOrder(settings->pageOrder());printer.setCopyCount(settings->copyCount());printer.setCollateCopies(settings->collateCopies());
        } else if(report && !applyReportPageLayout(reportPageView_.data(),printer)) return false;
        if (!(report ? renderReport(printer) : renderLayout(printer))) {
            if(report && property("la_report_output_error").toString().isEmpty())setProperty("la_report_output_error","ReportUnsupported: Berichtsausgabe wird noch nicht vollständig unterstützt.");
            return false;
        }
        if(printer.printerState()==QPrinter::Error) return false;
    }
    QFile source(generated);
    QSaveFile target(path); target.setDirectWriteFallback(false);
    if (!source.open(QIODevice::ReadOnly) || !target.open(QIODevice::WriteOnly)) return false;
    while (!source.atEnd()) {
        const auto bytes = source.read(65536);
        if (bytes.isEmpty() && source.error()!=QFile::NoError) return false;
        if (target.write(bytes)!=bytes.size()) return false;
    }
    return target.commit();
}
