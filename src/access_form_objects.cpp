#include <cmath>
#include "native_control_lock.hpp"
#include "native_build_criteria.hpp"
#include "native_required_digit_mask.hpp"
#include "access_date_entry.hpp"
#include "access_form_objects.hpp"
#include "access_query.hpp"
#include "native_physical_table_filter.hpp"
#include "native_report_grouping.hpp"
#include "native_source_view.hpp"
#include "native_stored_form.hpp"
#include "native_macro.hpp"
#include "native_form_events.hpp"
#include "native_form_multi_delete_scope.hpp"
#include "native_printout_arguments.hpp"
#include <QScopedValueRollback>
#include "native_macro_runner.hpp"
#include "native_macro_message_box.hpp"
#include "native_application_run.hpp"
#include "native_project_context.hpp"
#include "native_project_documents.hpp"
#include "native_document_open.hpp"
#include "native_public_procedure_run.hpp"
#include "vba_module_context.hpp"
#include "vba_source_codec.hpp"
#include <QScopeGuard>
#include "access_list_box.hpp"
#include "access_value_list.hpp"
#include "native_combo_policy.hpp"
#include "native_column_widths.hpp"
#include <QHeaderView>
#include <QTableView>
#include "access_table_model.hpp"
#include "jet_sql_functions.hpp"
#include "dao_database.hpp"
#include "native_output_to.hpp"
#include <QThread>
#include "access_form_preview.hpp"
#include <QPrintPreviewWidget>
#include <QAbstractScrollArea>
#include <QScrollBar>
#include <QLayout>
#include <QMainWindow>
#include <QWindow>
#include "vba_qt_value.hpp"
#include "access_format.hpp"
#include <QSignalBlocker>
#include "native_domain_lookup.hpp"
#include "native_access_file_dialog.hpp"
#include "native_access_status.hpp"
#include "native_access_cursor.hpp"
#include "native_access_echo.hpp"
#include "native_access_warnings.hpp"
#include <QApplication>
#include <QAbstractButton>
#include <QCheckBox>
#include <QGroupBox>
#include <QPushButton>
#include <QAction>
#include <QLabel>
#include <QColor>
#include <QPalette>
#include <QLineEdit>
#include <QComboBox>
#include <QStandardItemModel>
#include <QCalendarWidget>
#include <QToolBar>
#include <QMainWindow>
#include <QMenuBar>
#include <QMenu>
#include <QWidgetAction>
#include <QPointer>
#include <QRegularExpression>
#include <QWidget>
#include <QFileInfo>
#include <QSqlQuery>
#include <QSqlIndex>
#include <QSqlError>
#include <QTabWidget>
#include <QTabBar>
#include "native_tab_style.hpp"
#include <algorithm>
#include <limits>

std::shared_ptr<linaccess::VbaObject> makePreviewControlsObject(AccessFormPreview&);
std::shared_ptr<linaccess::VbaObject> makePreviewScopedControlsObject(AccessFormPreview&,const QString&,bool);
std::shared_ptr<linaccess::VbaObject> makePreviewControlObject(AccessFormPreview&,const QString&);

std::shared_ptr<linaccess::VbaObject> makePreviewCommandBarObject(AccessFormPreview&,QWidget*);
std::shared_ptr<linaccess::VbaObject> makePreviewCommandControlsObject(AccessFormPreview&,QWidget*);

std::shared_ptr<linaccess::VbaObject> makePreviewCommandControlObject(AccessFormPreview&,QAction*);

namespace {
QList<QAction*> commandActions(QWidget* bar) {
    QList<QAction*> actions;
    for (auto* action : bar->actions())
        if (!action->isSeparator() && !qobject_cast<QWidgetAction*>(action)) actions.append(action);
    return actions;
}
QString text(std::string_view value) { return QString::fromUtf8(value.data(),value.size()); }
std::string bytes(const QString& value) { return value.toUtf8().toStdString(); }
QString eventBindingValue(const QString& property,const linaccess::VbaValue& value) {
    const auto scalar=linaccess::scalarVbaValue(value);
    if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null event binding");
    const auto binding=text(linaccess::coerceVbaModuleValue(scalar,"string").asText());
    return linaccess::nativeEventOverrides(QJsonObject{{property,binding}},QStringList{property}).value(property);
}
bool dynamicMouseBinding(const QString& key) {
    return key=="onmousedown" || key=="onmouseup" || key=="onmousemove";
}
QString mouseBindingProperty(const QString& key) {
    return key=="onmousedown" ? "OnMouseDown" : key=="onmouseup" ? "OnMouseUp" : "OnMouseMove";
}
const char* mouseWidgetProperty(const QString& key) {
    return key=="onmousedown" ? "la_access_mousedown" : key=="onmouseup" ? "la_access_mouseup" : "la_access_mousemove";
}
QString& mouseDefinitionBinding(linaccess::AccessVisualControl& definition,const QString& key) {
    return key=="onmousedown" ? definition.onMouseDown : key=="onmouseup" ? definition.onMouseUp : definition.onMouseMove;
}
bool dynamicDblClickControl(const linaccess::AccessVisualControl& definition) {
    return definition.optionGroupIndex<0&&(definition.type=="TextBox"||definition.type=="ListBox"||definition.type=="CommandButton"||definition.type=="Label");
}
qsizetype ordinal(const linaccess::VbaValue& value,qsizetype count) {
    const auto index = linaccess::sqlFieldValue(value,"INTEGER").toLongLong();
    if (index < 0 || index >= count) throw linaccess::VbaRuntimeError(2465,"Collection item unavailable");
    return index;
}
}
class PreviewObjectBase {
protected:
    PreviewObjectBase()=default;
    explicit PreviewObjectBase(AccessFormPreview& preview) : preview_(&preview) {}
    AccessFormPreview& checked() const {
        if (!preview_ || preview_->closed_ || preview_->openCancelled_)
            throw linaccess::VbaRuntimeError(2450,"Form is closed or unavailable");
        return *preview_;
    }
    QPointer<AccessFormPreview> preview_;
};
namespace {
int listRowIndex(const linaccess::VbaValue& argument,int count) {
    const auto scalar=linaccess::scalarVbaValue(argument);
    if(scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null list index");
    const auto index=linaccess::sqlFieldValue(scalar,"INTEGER").toLongLong();
    if(index<-2147483648LL || index>2147483647LL) throw linaccess::VbaRuntimeError(6,"List index Long overflow");
    if(index<0 || index>=count) throw linaccess::VbaRuntimeError(5,"List index out of range");
    return static_cast<int>(index);
}
}
class PreviewItemsSelectedObject final:public linaccess::VbaObject,private PreviewObjectBase {
public:
    PreviewItemsSelectedObject(AccessFormPreview& preview,QString name):PreviewObjectBase(preview),name_(std::move(name)) {}
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        const auto rows=list().selectedRows(); const auto key=text(name).toCaseFolded();
        if(key=="count") {
            if(!args.empty()) throw linaccess::VbaRuntimeError(450,"Count takes no arguments");
            return linaccess::VbaValue::numeric(rows.size());
        }
        if(key=="item") {
            if(args.size()!=1) throw linaccess::VbaRuntimeError(450,"Item requires one index");
            return linaccess::VbaValue::numeric(rows[listRowIndex(args[0],rows.size())]);
        }
        throw linaccess::VbaRuntimeError(438,"Unknown ItemsSelected member");
    }
    std::vector<linaccess::VbaValue> enumerate() override {
        std::vector<linaccess::VbaValue> values;
        for(const auto row:list().selectedRows()) values.push_back(linaccess::VbaValue::numeric(row));
        return values;
    }
    void assign(std::string_view,const linaccess::VbaValue&) override { (void)checked(); throw linaccess::VbaRuntimeError(383,"ItemsSelected is read-only"); }
    void assignIndexedMember(std::string_view,const std::vector<linaccess::VbaValue>&,const linaccess::VbaValue&) override { (void)checked(); throw linaccess::VbaRuntimeError(383,"ItemsSelected is read-only"); }
private:
    AccessListBox& list() const {
        auto* list=dynamic_cast<AccessListBox*>(checked().controls_.value(name_.toCaseFolded()).data());
        if(!list) throw linaccess::VbaRuntimeError(438,"ListBox unavailable"); return *list;
    }
    QString name_;
};
static QTableView* focusedNativeFormDatasheet(AccessFormPreview& form,QWidget* focus) {
    if(!focus||!form.property("la_form_datasheet_active").toBool())return nullptr;
    auto* grid=form.findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
    return grid&&grid->isVisible()&&(focus==grid||grid->isAncestorOf(focus))?grid:nullptr;
}
static QString focusedNativeFormDatasheetControl(AccessFormPreview& form,QWidget* focus) {
    auto* grid=focusedNativeFormDatasheet(form,focus);
    if(!grid||!grid->model()||!grid->currentIndex().isValid()||
       (focus!=grid&&focus!=grid->viewport()&&!grid->viewport()->isAncestorOf(focus)))return {};
    return grid->model()->headerData(grid->currentIndex().column(),Qt::Horizontal,Qt::UserRole).toString();
}

struct NativeSheetRectangle {int top{},left{},height{},width{};};
static QVector<int> nativeVisibleSheetColumns(const QTableView& grid) {
    QVector<int> visible;if(!grid.model())return visible;
    for(int visual=0;visual<grid.horizontalHeader()->count();++visual) {
        const int col=grid.horizontalHeader()->logicalIndex(visual);if(col>=0&&col<grid.model()->columnCount()&&!grid.isColumnHidden(col))visible.append(col);
    }
    return visible;
}
static NativeSheetRectangle nativeSheetRectangle(const QTableView& grid,std::optional<bool> formRecordSelection={}) {
    using linaccess::VbaRuntimeError;
    const auto visible=nativeVisibleSheetColumns(grid);const auto current=grid.currentIndex();const int visual=visible.indexOf(current.column());
    if(!current.isValid()||visual<0||!grid.selectionModel())throw VbaRuntimeError(2105,"Datasheet has no current visible cell");
    NativeSheetRectangle result{current.row()+1,visual+1,0,0};
    const bool explicitFormColumn=formRecordSelection.has_value()&&grid.property("la_form_column_anchor").isValid();
    const bool explicitFormExtend=formRecordSelection.has_value()&&grid.property("la_form_extend_selection").toMap().value("selected").toBool();
    if(formRecordSelection&&!*formRecordSelection&&!explicitFormColumn&&!explicitFormExtend)return result;
    // The native table selection can contain hidden cells when a row is
    // selected. Count only the actual visible rectangle, reject gaps.
    QSet<quint64> selected;int minRow=std::numeric_limits<int>::max(),maxRow=-1,minCol=std::numeric_limits<int>::max(),maxCol=-1;
    for(const auto& range:grid.selectionModel()->selection()) {
        if(!range.isValid()||range.model()!=grid.model())throw VbaRuntimeError(3251,"Unproven datasheet selection");
        QVector<int> columns;for(int col=0;col<visible.size();++col)if(visible[col]>=range.left()&&visible[col]<=range.right())columns.append(col);
        if(qint64(range.height())*columns.size()>1000000||selected.size()+qint64(range.height())*columns.size()>1000000)throw VbaRuntimeError(3251,"Datasheet selection exceeds supported size");
        for(int row=range.top();row<=range.bottom();++row)for(int col:columns) {
            selected.insert(quint64(row)*quint64(visible.size())+quint64(col));minRow=qMin(minRow,row);maxRow=qMax(maxRow,row);minCol=qMin(minCol,col);maxCol=qMax(maxCol,col);
        }
    }
    // A single focused cell is not an explicit selection rectangle in
    // Access. Qt's ordinary current-cell highlighting is not a range.
    if(selected.isEmpty()||(!formRecordSelection.value_or(false)&&!explicitFormColumn&&!explicitFormExtend&&selected.size()==1&&minRow==current.row()&&minCol==visual))return result;
    if(qint64(maxRow-minRow+1)*(maxCol-minCol+1)!=selected.size())throw VbaRuntimeError(3251,"Nonrectangular datasheet selection unsupported");
    return {minRow+1,minCol+1,maxRow-minRow+1,maxCol-minCol+1};
}
static linaccess::VbaValue nativeRectangleProperty(const NativeSheetRectangle& rectangle,const QString& key) {
    using linaccess::VbaValue;
    return VbaValue::longInteger(key=="seltop"?rectangle.top:key=="selleft"?rectangle.left:key=="selheight"?rectangle.height:rectangle.width);
}
static bool nativeRectanglePropertyName(const QString& key) {return key=="seltop"||key=="selleft"||key=="selheight"||key=="selwidth";}

namespace {
int conditionalLong(const linaccess::VbaValue& value) {
    using namespace linaccess;
    const auto exact=nativeConditionalNumber(value,false);
    const auto integer=decimalInteger(exact,std::numeric_limits<std::int32_t>::min(),std::numeric_limits<std::int32_t>::max());
    if(decimalCompare(exact,convertDecimal(VbaValue::longInteger(static_cast<std::int32_t>(integer))))!=0)
        throw VbaRuntimeError(5,"Conditional property requires a whole number");
    return static_cast<int>(integer);
}
linaccess::NativeConditionalRule conditionalRuleArguments(const std::vector<linaccess::VbaValue>& args,linaccess::NativeConditionalStyle style) {
    using namespace linaccess;
    if(args.empty()||args.size()>4)throw VbaRuntimeError(450,"Add/Modify requires Type");
    const auto type=conditionalLong(args[0]);
    if(type==2){
        for(size_t i=1;i<args.size();++i)if(args[i].kind!=VbaValue::Kind::Missing)throw VbaRuntimeError(3251,"Focus condition does not require operands");
        return nativeConditionalFocus(style);
    }
    if(args.size()<3||args[2].kind==VbaValue::Kind::Missing)throw VbaRuntimeError(450,"Add/Modify requires Expression1");
    if(type==1)return nativeConditionalExpression(args[2],style); // Operator/Expression2 are ignored.
    if(type!=0)throw VbaRuntimeError(3251,"Conditional format type is not supported");
    const auto op=args[1].kind==VbaValue::Kind::Missing?0:conditionalLong(args[1]);
    const bool two=op==0||op==1;
    return nativeConditionalRule(op,args[2],two&&args.size()==4&&args[3].kind!=VbaValue::Kind::Missing?std::optional<VbaValue>(args[3]):std::nullopt,style);
}
}
class PreviewFormatConditionObject final:public linaccess::VbaObject,private PreviewObjectBase {
    using Value=linaccess::VbaValue;
public:
    PreviewFormatConditionObject(AccessFormPreview& preview,QString name,std::shared_ptr<linaccess::NativeConditionalRule> rule)
        :PreviewObjectBase(preview),name_(std::move(name)),rule_(std::move(rule)){}
    bool isNativeType(std::string_view type) const override{return type=="access.formatcondition";}
    std::optional<linaccess::VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        if(text(name).compare("Modify",Qt::CaseInsensitive)==0)return linaccess::VbaArgumentSignature{{"Type","Operator","Expression1","Expression2"},1};
        return {};
    }
    Value member(std::string_view name,const std::vector<Value>& args) override {
        using namespace linaccess;
        auto& preview=checked();auto owner=collection();const auto key=text(name).toCaseFolded();
        if(key=="modify"){auto next=conditionalRuleArguments(args,rule_->style);(void)next.matches(preview.nativeConditionalOperand(name_,next));next.object=rule_->object;*rule_=std::move(next);preview.refreshConditionalFormats();return {};}
        if(key=="delete"){if(!args.empty())throw VbaRuntimeError(450,"Delete takes no arguments");auto& items=owner->rules;items.erase(std::find(items.begin(),items.end(),rule_));preview.refreshConditionalFormats();return {};}
        if(!args.empty())throw VbaRuntimeError(450,"FormatCondition property takes no arguments");
        if(key=="type")return Value::longInteger(rule_->type);
        if(key=="operator"){
            if(rule_->type!=0)throw VbaRuntimeError(3251,"The operator of a non-field-value condition is not used");
            return Value::longInteger(rule_->op);
        }
        if(key=="expression1"||key=="expression2"){if(rule_->type==2)throw VbaRuntimeError(3251,"Focus condition has no expression operands");return key=="expression1"?rule_->first:rule_->second;}
        if(key=="fontbold")return Value::logical(rule_->style.bold);
        if(key=="fontitalic")return Value::logical(rule_->style.italic);
        if(key=="fontunderline")return Value::logical(rule_->style.underline);
        if(key=="forecolor")return Value::longInteger(rule_->style.foreColor);
        if(key=="backcolor")return Value::longInteger(rule_->style.backColor);
        throw VbaRuntimeError(438,"FormatCondition property unsupported");
    }
    void assign(std::string_view name,const Value& input) override {
        using namespace linaccess;
        auto& preview=checked();(void)collection();const auto key=text(name).toCaseFolded();
        auto style=rule_->style;const auto value=scalarVbaValue(input);
        if(key=="fontbold"||key=="fontitalic"||key=="fontunderline"){
            if(value.kind==Value::Kind::Null)throw VbaRuntimeError(94,"Null conditional font flag");
            const auto enabled=value.kind==Value::Kind::Boolean?value.boolean:conditionalLong(value)!=0;
            if(key=="fontbold")style.bold=enabled;else if(key=="fontitalic")style.italic=enabled;else style.underline=enabled;
        }else if(key=="forecolor"||key=="backcolor"){
            const auto color=conditionalLong(value);(void)preview.resolveOleColor(color);
            if(key=="forecolor")style.foreColor=color;else style.backColor=color;
        }else throw VbaRuntimeError(438,"FormatCondition property not supported for assignment");
        rule_->style=style;preview.refreshConditionalFormats();
    }
private:
    std::shared_ptr<linaccess::NativeConditionalCollection> collection() const {
        auto owner=checked().nativeConditionalCollection(name_);
        if(std::find(owner->rules.begin(),owner->rules.end(),rule_)==owner->rules.end())throw linaccess::VbaRuntimeError(3420,"Conditional rule no longer belongs to the collection");
        return owner;
    }
    QString name_;std::shared_ptr<linaccess::NativeConditionalRule> rule_;
};
class PreviewFormatConditionsObject final:public linaccess::VbaObject,private PreviewObjectBase {
    using Value=linaccess::VbaValue;
public:
    PreviewFormatConditionsObject(AccessFormPreview& preview,QString name):PreviewObjectBase(preview),name_(std::move(name)){}
    bool isNativeType(std::string_view type) const override{return type=="access.formatconditions";}
    std::optional<linaccess::VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        const auto key=text(name).toCaseFolded();
        if(key=="add")return linaccess::VbaArgumentSignature{{"Type","Operator","Expression1","Expression2"},1};
        if(key=="item")return linaccess::VbaArgumentSignature{{"Index"},1};
        return {};
    }
    Value member(std::string_view name,const std::vector<Value>& args) override {
        using namespace linaccess;
        auto& preview=checked();auto owner=preview.nativeConditionalCollection(name_);const auto key=text(name).toCaseFolded();
        const auto reference=[&](const auto& rule){
            if(auto existing=rule->object.lock())return Value::reference(existing);
            auto object=std::make_shared<PreviewFormatConditionObject>(preview,name_,rule);rule->object=object;return Value::reference(object);
        };
        if(key=="count"){if(!args.empty())throw VbaRuntimeError(450,"Count takes no arguments");return Value::longInteger(static_cast<int>(owner->rules.size()));}
        if(key=="item"){
            if(args.size()!=1)throw VbaRuntimeError(450,"Item requires an index");
            const int index=conditionalLong(args[0]);if(index<0||index>=static_cast<int>(owner->rules.size()))throw VbaRuntimeError(5,"Conditional index out of range");
            return reference(owner->rules[index]);
        }
        if(key=="add"){
            if(owner->rules.size()>=3)throw VbaRuntimeError(3251,"Access 2003 conditional format limit is three");
            auto rule=std::make_shared<NativeConditionalRule>(conditionalRuleArguments(args,preview.nativeConditionalBaseStyle(name_)));
            (void)rule->matches(preview.nativeConditionalOperand(name_,*rule));
            owner->rules.push_back(rule);preview.refreshConditionalFormats();return reference(rule);
        }
        if(key=="delete"){if(!args.empty())throw VbaRuntimeError(450,"Delete takes no arguments");owner->rules.clear();preview.refreshConditionalFormats();return {};}
        throw VbaRuntimeError(438,"FormatConditions member unsupported");
    }
    std::vector<Value> enumerate() override {
        auto& preview=checked();std::vector<Value> values;
        for(const auto& rule:preview.nativeConditionalCollection(name_)->rules){
            auto object=rule->object.lock();
            if(!object){object=std::make_shared<PreviewFormatConditionObject>(preview,name_,rule);rule->object=object;}
            values.push_back(Value::reference(object));
        }
        return values;
    }
    void assign(std::string_view,const Value&) override{(void)checked();throw linaccess::VbaRuntimeError(383,"FormatConditions reference is read-only");}
private:QString name_;
};

class PreviewControlObject final : public linaccess::VbaObject, private PreviewObjectBase {
public:
    static QLineEdit* selectionEditor(QWidget* widget,bool duringUpdate=false) {
        auto* editor=qobject_cast<QLineEdit*>(widget);
        if (auto* combo=qobject_cast<QComboBox*>(widget);combo && combo->isEditable()) editor=combo->lineEdit();
        if (!editor) throw linaccess::VbaRuntimeError(438,"Control has no text selection");
        if (!editor->hasFocus() && !duringUpdate) throw linaccess::VbaRuntimeError(2185,"Text selection requires control focus");
        return editor;
    }
    QLineEdit* currentSelectionEditor(AccessFormPreview& preview,QWidget* widget,bool duringUpdate=false) const {
        if(!duringUpdate&&nativeType_=="access.textbox"&&!preview.recordSelected_&&!preview.loading_&&!preview.navigating_&&
           !preview.closed_&&!preview.closing_&&!preview.openCancelled_) {
            auto* editor=qobject_cast<QLineEdit*>(QApplication::focusWidget());
            auto* grid=focusedNativeFormDatasheet(preview,editor);
            if(grid&&editor&&grid->viewport()->isAncestorOf(editor)&&grid->model()) {
                const auto cell=editor->property("la_form_datasheet_cell_index").value<QPersistentModelIndex>();
                const int row=preview.currentRecordIndex_==0?static_cast<int>(preview.recordRows_.size()):preview.currentRecordIndex_-1;
                if(cell.isValid()&&cell.model()==grid->model()&&cell==grid->currentIndex()&&cell.row()==row&&
                   grid->model()->headerData(cell.column(),Qt::Horizontal,Qt::UserRole).toString().compare(name_,Qt::CaseInsensitive)==0)
                    return editor;
            }
        }
        // Form View and the real selected ComboBox keep their original
        // text editor. During form control validation, keep the bound
        // control's established Text path even after the delegate commit.
        return selectionEditor(widget,duringUpdate);
    }
    PreviewControlObject(AccessFormPreview& preview,QString name) : PreviewObjectBase(preview),name_(std::move(name)) {
        for(const auto& control:preview.layout_.controls) if(control.name.compare(name_,Qt::CaseInsensitive)==0) {
            nativeType_="access."+(control.type=="Tab" ? QString("tabcontrol") : control.type.toCaseFolded()).toStdString(); break;
        }
    }
    bool isNativeType(std::string_view type) const override { return type=="access.control" || type==nativeType_; }
    bool hasScalarDefault() const override { return true; }
    linaccess::VbaValue scalarValue() override { return member("Value",{}); }
    void assignDefaultMember(const std::vector<linaccess::VbaValue>& args,const linaccess::VbaValue& value) override {
        if(!args.empty()) throw linaccess::VbaRuntimeError(450,"Control default assignment takes no indices");
        assign("Value",value);
    }
    std::optional<linaccess::VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        const auto key=text(name).toCaseFolded();
        if(key=="additem") return linaccess::VbaArgumentSignature{{"Item","Index"},1};
        if(key=="removeitem") return linaccess::VbaArgumentSignature{{"Index"},1};
        return std::nullopt;
    }
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        auto& preview = checked();
        auto* widget = control();
        const auto key = text(name).toCaseFolded();
        if(key=="formatconditions") {
            const auto state=preview.nativeConditionalCollection(name_);
            auto collection=state->object.lock();
            if(!collection){collection=std::make_shared<PreviewFormatConditionsObject>(preview,name_);state->object=collection;}
            if(args.empty())return linaccess::VbaValue::reference(collection);
            return collection->member("Item",args);
        }
        if(key=="section") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"Control Section takes no arguments");
            for(const auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0) {
                static const QStringList sections{"Section","FormHeader","FormFooter","PageHeader","PageFooter"};
                const int index=sections.indexOf(definition.section);
                if(index>=0&&preview.layout_.sectionHeights.contains(definition.section))return linaccess::VbaValue::integer(index);
                for(const auto& band:preview.layout_.reportGroupSections)if(band.section==definition.section&&band.levelProven&&band.level>=0&&band.level<10)
                    return linaccess::VbaValue::integer(5+2*band.level+(band.header?0:1));
                throw linaccess::VbaRuntimeError(3251,"Control section identity is unavailable");
            }
            throw linaccess::VbaRuntimeError(2465,"Control definition unavailable");
        }
        if(controlGeometryProperty(key)) {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"Control geometry property takes no arguments");
            const auto& definition=preview.layout_.kind==linaccess::AccessDocumentKind::Report?reportGeometryDefinition(preview):geometryDefinition(preview,widget);
            const qint64 twips=key=="left"?definition.left:key=="top"?qint64(definition.top)-preview.layout_.sectionOffsets.value(definition.section):key=="width"?definition.width:definition.height;
            if(twips<std::numeric_limits<std::int16_t>::min()||twips>std::numeric_limits<std::int16_t>::max())
                throw linaccess::VbaRuntimeError(6,"Control geometry Integer overflow");
            return linaccess::VbaValue::integer(static_cast<std::int16_t>(twips));
        }
        if(key=="columnwidth"||key=="columnhidden"||key=="columnorder") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"Datasheet column property takes no arguments");
            return preview.formDatasheetColumnProperty(name_,key);
        }
        if(key=="controlsource") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"ControlSource takes no arguments");
            // Return the actual current form binding, including empty and
            // calculated sources; do not infer a column from a control name.
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form)throw linaccess::VbaRuntimeError(438,"Form control source required");
            static const QStringList supported{"TextBox","ComboBox","ListBox","OptionGroup","CheckBox","OptionButton","ToggleButton"};
            for(const auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0) {
                if(!supported.contains(definition.type)||definition.optionGroupIndex>=0)
                    throw linaccess::VbaRuntimeError(438,"ControlSource is unavailable for this control");
                return linaccess::VbaValue::string(bytes(definition.controlSource));
            }
            throw linaccess::VbaRuntimeError(2465,"Control unavailable");
        }
        if(key=="autoexpand") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"AutoExpand takes no arguments");
            (void)listCombo();
            for(const auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0)
                return linaccess::VbaValue::logical(definition.autoExpand);
            throw linaccess::VbaRuntimeError(2465,"ComboBox definition unavailable");
        }
        if(key=="limittolist") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"LimitToList takes no arguments");
            (void)listCombo();for(const auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0)
                return linaccess::VbaValue::logical(linaccess::nativeComboLimitToList(definition));
            throw linaccess::VbaRuntimeError(2465,"ComboBox definition unavailable");
        }
        if(key=="listwidth") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"ListWidth takes no arguments");
            const auto* combo=listCombo();
            const int width=combo->property("la_access_list_width_twips").toInt();
            return linaccess::VbaValue::string(width?std::to_string(width):"Auto");
        }
        if(key=="listrows") {
            if(!args.empty()) throw linaccess::VbaRuntimeError(450,"ListRows takes no arguments");
            return linaccess::VbaValue::integer(static_cast<std::int16_t>(listCombo()->maxVisibleItems()));
        }
        if(auto* list=dynamic_cast<AccessListBox*>(widget); list && (key=="selected" || key=="itemsselected" || key=="listindex" || key=="itemdata" || key=="multiselect")) {
            if(key=="multiselect") {
                if(!args.empty()) throw linaccess::VbaRuntimeError(450,"MultiSelect takes no arguments");
                return linaccess::VbaValue::byte(static_cast<unsigned char>(list->multiSelectMode()));
            }
            if(key!="itemdata" && preview.layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(3251,"List selection requires native Form view");
            if(!widget->property("la_rows_loaded").toBool()) preview.requeryControl(bytes(name_));
            if(key=="itemsselected") {
                auto collection=std::make_shared<PreviewItemsSelectedObject>(preview,name_);
                return args.empty() ? linaccess::VbaValue::reference(collection) : collection->member("Item",args);
            }
            if(key=="listindex") {
                if(!args.empty()) throw linaccess::VbaRuntimeError(450,"ListIndex takes no arguments");
                return linaccess::VbaValue::longInteger(list->currentIndex().row());
            }
            if(args.size()!=1) throw linaccess::VbaRuntimeError(450,"List property requires one row index");
            const auto row=listRowIndex(args[0],list->rowCount());
            if(key=="selected") return linaccess::VbaValue::logical(list->rowSelected(row));
            return linaccess::qtFieldValue(list->boundData(row),widget->property("la_row_bound_type").toString());
        }
        if(dynamicMouseBinding(key)) {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"Mouse event binding takes no arguments");
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form || !widget->property("la_access_mouse_supported").toBool())
                throw linaccess::VbaRuntimeError(438,"Mouse event binding requires a supported form control");
            return linaccess::VbaValue::string(bytes(widget->property(mouseWidgetProperty(key)).toString()));
        }
        if(key=="ondblclick") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"OnDblClick takes no arguments");
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form)throw linaccess::VbaRuntimeError(438,"OnDblClick requires a form control");
            for(const auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0&&dynamicDblClickControl(definition))
                return linaccess::VbaValue::string(bytes(definition.onDblClick));
            throw linaccess::VbaRuntimeError(438,"OnDblClick control unsupported");
        }
        if(key=="ongotfocus"||key=="onlostfocus") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"Focus event property takes no arguments");
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form)throw linaccess::VbaRuntimeError(438,"Focus event requires a form control");
            for(const auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0&&AccessFormPreview::supportsControlFocusEvents(definition))
                return linaccess::VbaValue::string(bytes(key=="ongotfocus"?definition.onGotFocus:definition.onLostFocus));
            throw linaccess::VbaRuntimeError(438,"Focus event control unsupported");
        }
        if(key=="onexit") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"OnExit takes no arguments");
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form)throw linaccess::VbaRuntimeError(438,"OnExit requires a form control");
            for(const auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0&&AccessFormPreview::supportsControlFocusEvents(definition))
                return linaccess::VbaValue::string(bytes(definition.onExit));
            throw linaccess::VbaRuntimeError(438,"OnExit control unsupported");
        }
        if(key=="onenter") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"OnEnter takes no arguments");
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form)throw linaccess::VbaRuntimeError(438,"OnEnter requires a form control");
            for(const auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0&&AccessFormPreview::supportsControlFocusEvents(definition))
                return linaccess::VbaValue::string(bytes(definition.onEnter));
            throw linaccess::VbaRuntimeError(438,"OnEnter control unsupported");
        }
        if(key=="ondirty") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"OnDirty takes no arguments");
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form)throw linaccess::VbaRuntimeError(438,"OnDirty requires a form control");
            for(const auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0&&(definition.type=="TextBox"||definition.type=="ComboBox"))
                return linaccess::VbaValue::string(bytes(definition.onDirty));
            throw linaccess::VbaRuntimeError(438,"OnDirty requires a TextBox or ComboBox");
        }
        if(key=="onundo") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"OnUndo takes no arguments");
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form)throw linaccess::VbaRuntimeError(438,"OnUndo requires a form control");
            for(const auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0&&(definition.type=="TextBox"||definition.type=="ComboBox"))
                return linaccess::VbaValue::string(bytes(definition.onUndo));
            throw linaccess::VbaRuntimeError(438,"OnUndo requires a TextBox or ComboBox");
        }
        if (key=="defaultvalue") {
            if (!args.empty()) throw linaccess::VbaRuntimeError(450,"Unexpected DefaultValue arguments");
            return linaccess::VbaValue::string(bytes(defaultDefinition().defaultValue));
        }
        if (key=="validationrule" || key=="validationtext") {
            if (!args.empty()) throw linaccess::VbaRuntimeError(450,"Validation properties take no arguments");
            const auto& definition=validationDefinition();
            return linaccess::VbaValue::string(bytes(key=="validationrule" ? definition.validationRule : definition.validationText));
        }
        if (fontProperty(key)) {
            if (!args.empty()) throw linaccess::VbaRuntimeError(450,"Unexpected font property arguments");
            (void)fontDefinition();
            const auto font=widget->font();
            if (key=="fontname") return linaccess::VbaValue::string(bytes(font.family()));
            if (key=="fontsize") {
                if (font.pointSizeF()<=0) throw linaccess::VbaRuntimeError(3251,"Pixel-sized native font has no point size");
                return linaccess::VbaValue::numeric(font.pointSizeF());
            }
            if (key=="fontweight") return linaccess::VbaValue::numeric(font.weight());
            return linaccess::VbaValue::logical(key=="fontbold" ? font.weight()>=700 : key=="fontitalic" ? font.italic() : font.underline());
        }

        if(key=="recordset" && (qobject_cast<QComboBox*>(widget)||dynamic_cast<AccessListBox*>(widget))) {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"Control Recordset takes no arguments");
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form)throw linaccess::VbaRuntimeError(3251,"Control Recordset requires native Form view");
            bool supported=false;
            for(const auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0){
                const auto type=definition.rowSourceType.toCaseFolded();supported=!definition.rowSource.trimmed().isEmpty()&&(type.isEmpty()||type=="table/query"||type=="tabelle/abfrage");break;
            }
            if(!supported)throw linaccess::VbaRuntimeError(3251,"Control Recordset requires a table/query row source");
            if(!widget->property("la_rows_loaded").toBool())preview.requeryControl(bytes(name_));
            if(const int error=widget->property("la_rows_error").toInt())throw linaccess::VbaRuntimeError(error,"Control row source failed");
            const auto columns=widget->property("la_row_columns").toStringList(),types=widget->property("la_row_types").toStringList();
            QSet<QString> seen;QMap<QString,QString> typed;
            for(int i=0;i<columns.size();++i){
                const auto name=columns[i].toCaseFolded();
                if(name.isEmpty()||seen.contains(name))throw linaccess::VbaRuntimeError(3251,"Control Recordset requires unique named projection columns");
                seen.insert(name);if(!types.value(i).isEmpty())typed.insert(name,types[i]);
            }
            const auto* model=qobject_cast<QComboBox*>(widget)?qobject_cast<QComboBox*>(widget)->model():dynamic_cast<AccessListBox*>(widget)->model();
            if(!model||columns.isEmpty()||model->rowCount()>10000)throw linaccess::VbaRuntimeError(3251,"Control Recordset source is not available");
            QVector<QVariantList> rows;QVector<QVariant> ids;
            for(int i=0;i<model->rowCount();++i){
                const auto row=model->index(i,0).data(Qt::UserRole+1).toList();
                if(row.size()!=columns.size())throw linaccess::VbaRuntimeError(3251,"Control Recordset row shape is inconsistent");
                rows.append(row);ids.append(i+1);
            }
            // Read the exact loaded model rather than re-running its query.
            // This bounded getter is an independent frozen DAO snapshot, not
            // an editable or shared Access control cursor.
            return linaccess::VbaValue::reference(linaccess::makeDaoSnapshot(preview.db_,columns,typed,rows,ids));
        }
        if(key=="additem" || key=="removeitem") {
            auto* combo=qobject_cast<QComboBox*>(widget); auto* list=dynamic_cast<AccessListBox*>(widget);
            if(!combo && !list) throw linaccess::VbaRuntimeError(438,"Control has no list mutation methods");
            const bool adding=key=="additem";
            if(args.empty() || args.size()>(adding ? 2u : 1u)) throw linaccess::VbaRuntimeError(450,"Invalid list mutation arguments");
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form || preview.updatingControl_.compare(name_,Qt::CaseInsensitive)==0)
                throw linaccess::VbaRuntimeError(3251,"List mutation requires a stable native Form context");
            if(combo && combo->view()->isVisible())
                throw linaccess::VbaRuntimeError(3251,"List mutation with active popup requires reference validation");
            if(preview.validatingControl_.compare(name_,Qt::CaseInsensitive)==0)
                throw linaccess::VbaRuntimeError(2115,"List source cannot change during BeforeUpdate");
            for(auto& definition:preview.layout_.controls) if(definition.name.compare(name_,Qt::CaseInsensitive)==0) {
                const auto type=definition.rowSourceType.toCaseFolded();
                if(type!="value list" && type!="wertliste") throw linaccess::VbaRuntimeError(3251,"List mutation requires Value List row source");
                if(definition.boundColumn==0)
                    throw linaccess::VbaRuntimeError(3251,"Ordinal-bound list mutation requires reference validation");
                auto rows=linaccess::parseAccessValueList(definition.rowSource.trimmed(),definition.columnCount).rows;
                // Value List stores headings in the source itself. The model
                // and Column/ItemData index selectable data rows from zero.
                // On an empty headed source the first AddItem supplies headings.
                const qsizetype headingRows=definition.columnHeads && !rows.isEmpty() ? 1 : 0;
                const auto dataRows=rows.size()-headingRows;
                qlonglong index=dataRows;
                if(!adding || args.size()==2) {
                    const auto value=linaccess::scalarVbaValue(args[adding ? 1 : 0]);
                    if(value.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null list index");
                    if(!adding && value.kind==linaccess::VbaValue::Kind::Text){
                        // Access 2003 accepts an item number or the item text.
                        // For single-column lists only, accept an unambiguous
                        // exact String; do not guess duplicate/collation or
                        // which field is the text in a multi-column list.
                        const auto search=text(value.text);
                        if(definition.columnCount!=1||search.isEmpty())throw linaccess::VbaRuntimeError(3251,"RemoveItem text requires an unambiguous single-column nonempty value");
                        int matches=0;index=-1;
                        for(qsizetype row=headingRows;row<rows.size();++row){
                            const auto& cell=rows[row].front();
                            if(cell.isNull()||cell.toString().compare(search,Qt::CaseInsensitive)!=0)continue;
                            ++matches;if(cell.toString()==search)index=row-headingRows;
                        }
                        if(matches>1||(matches==1&&index<0))throw linaccess::VbaRuntimeError(3251,"RemoveItem ambiguous text or locale comparison is not proven");
                        if(index<0)throw linaccess::VbaRuntimeError(5,"RemoveItem text not found");
                    } else index=linaccess::sqlFieldValue(value,"INTEGER").toLongLong();
                }
                if(index<0 || index>dataRows || (!adding && index==dataRows))
                    throw linaccess::VbaRuntimeError(5,"List mutation index out of range");
                if(adding) {
                    const auto value=linaccess::scalarVbaValue(args[0]);
                    const auto item=text(linaccess::coerceVbaModuleValue(value,"string").asText());
                    if(item.isEmpty()) throw linaccess::VbaRuntimeError(3251,"Empty AddItem semantics require reference validation");
                    const auto added=linaccess::parseAccessValueList(item,definition.columnCount).rows;
                    // Access 2003 AddItem uses the leftmost ColumnCount
                    // cells of its input; extra semicolon-delimited strings
                    // must not create additional selectable rows.
                    if(added.isEmpty()) throw linaccess::VbaRuntimeError(5,"AddItem requires one row");
                    if(rows.size()>=10000) throw linaccess::VbaRuntimeError(3035,"Control row limit exceeded");
                    rows.insert(headingRows+index,added.front());
                } else {
                    if(combo && combo->currentIndex()==index)
                        throw linaccess::VbaRuntimeError(3251,"Removing selected item requires reference validation");
                    rows.removeAt(headingRows+index);
                }
                QStringList cells;
                for(const auto& row:rows) for(const auto& value:row) {
                    if(value.isNull()) cells.append(QString{});
                    else { auto cell=value.toString(); cell.replace('"',"\"\""); cells.append('"'+cell+'"'); }
                }
                if(cells.size()==1 && cells.front().isEmpty())
                    throw linaccess::VbaRuntimeError(3251,"Single Null list-row serialization requires reference validation");
                const auto previous=definition.rowSource;
                definition.rowSource=cells.join(';');
                try { preview.requeryControl(bytes(name_),AccessFormPreview::ValueListMutation{static_cast<int>(index),adding,adding&&definition.columnHeads&&headingRows==0}); }
                catch(...) { definition.rowSource=previous; throw; }
                return {};
            }
            throw linaccess::VbaRuntimeError(2465,"Control definition unavailable");
        }
        if(key=="listindex" || key=="itemdata") {
            auto* combo=listCombo();
            if(key=="listindex") {
                if(!args.empty()) throw linaccess::VbaRuntimeError(450,"ListIndex takes no arguments");
                if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form)
                    throw linaccess::VbaRuntimeError(3251,"ListIndex requires native Form view");
                if(combo->lineEdit() && combo->lineEdit()->isModified())
                    throw linaccess::VbaRuntimeError(3251,"ListIndex during an uncommitted editable draft is not implemented");
                if(!combo->property("la_rows_loaded").toBool()) preview.requeryControl(bytes(name_));
                return linaccess::VbaValue::longInteger(combo->currentIndex());
            }
            if(args.size()!=1) throw linaccess::VbaRuntimeError(450,"ItemData requires one row index");
            const auto scalar=linaccess::scalarVbaValue(args[0]);
            if(scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null ItemData index");
            const auto index=linaccess::sqlFieldValue(scalar,"INTEGER").toLongLong();
            if(index<-2147483648LL || index>2147483647LL) throw linaccess::VbaRuntimeError(6,"ItemData index Long overflow");
            if(!combo->property("la_rows_loaded").toBool()) preview.requeryControl(bytes(name_));
            if(index<0 || index>=combo->count()) throw linaccess::VbaRuntimeError(5,"ItemData row index out of range");
            return linaccess::qtFieldValue(combo->itemData(static_cast<int>(index),Qt::UserRole),widget->property("la_row_bound_type").toString());
        }
        if ((qobject_cast<QComboBox*>(widget) || dynamic_cast<AccessListBox*>(widget)) && key=="listcount") {
            if (!args.empty()) throw linaccess::VbaRuntimeError(450,"Unexpected ListCount arguments");
            if (!widget->property("la_rows_loaded").toBool()) preview.requeryControl(bytes(name_));
            const int headers=widget->property("la_header_rows").toInt();
            if(auto* list=dynamic_cast<AccessListBox*>(widget)) return linaccess::VbaValue::longInteger(list->rowCount()+headers);
            return linaccess::VbaValue::longInteger(qobject_cast<QComboBox*>(widget)->count()+headers);
        }
        if ((qobject_cast<QComboBox*>(widget) || dynamic_cast<AccessListBox*>(widget)) && (key=="rowsource" || key=="rowsourcetype" || key=="boundcolumn" || key=="columncount" || key=="columnwidths" || key=="columnheads")) {
            if (!args.empty()) throw linaccess::VbaRuntimeError(450,"Unexpected combo property arguments");
            for (const auto& definition : preview.layout_.controls) if (definition.name.compare(name_,Qt::CaseInsensitive)==0) {
                if (key=="rowsource") return linaccess::VbaValue::string(bytes(definition.rowSource));
                if (key=="rowsourcetype") return linaccess::VbaValue::string(bytes(definition.rowSourceType));
                if (key=="boundcolumn") return linaccess::VbaValue::longInteger(definition.boundColumn);
                if (key=="columncount") {if(definition.columnCount<0||definition.columnCount>32767)throw linaccess::VbaRuntimeError(6,"ColumnCount Integer overflow");return linaccess::VbaValue::integer(static_cast<std::int16_t>(definition.columnCount));}
                if (key=="columnwidths") return linaccess::VbaValue::string(bytes(definition.columnWidths));
                if (key=="columnheads") return linaccess::VbaValue::logical(definition.columnHeads);
            }
        }
        if (key=="text") {
            if (!args.empty()) throw linaccess::VbaRuntimeError(450,"Unexpected Text arguments");
            const bool applyingZoom=widget->property("la_native_zoom_applying").toBool() && !QApplication::focusWidget() && !QApplication::activeModalWidget();
            return linaccess::VbaValue::string(bytes(currentSelectionEditor(preview,widget,preview.updatingControl_.compare(name_,Qt::CaseInsensitive)==0 || applyingZoom)->text()));
        }
        if (key=="selstart" || key=="sellength" || key=="seltext") {
            if (!args.empty()) throw linaccess::VbaRuntimeError(450,"Unexpected selection property arguments");
            auto* editor=currentSelectionEditor(preview,widget);
            if(key=="selstart"||key=="sellength") {
                const auto number=key=="selstart"?(editor->hasSelectedText()?editor->selectionStart():editor->cursorPosition()):editor->selectedText().size();
                if(number>32767)throw linaccess::VbaRuntimeError(6,"Text selection Integer overflow");
                return linaccess::VbaValue::integer(static_cast<std::int16_t>(number));
            }
            return editor->hasSelectedText() ? linaccess::VbaValue::string(bytes(editor->selectedText())) : linaccess::VbaValue{};
        }
        if (key=="column" || key=="spalte") return preview.controlColumnValue(name_,args);
        if(key=="style" && qobject_cast<QTabWidget*>(widget)) {if(!args.empty())throw linaccess::VbaRuntimeError(450,"Style takes no arguments");return linaccess::VbaValue::byte(static_cast<unsigned char>(widget->property("la_tab_style").toInt()));}
        if(key=="pages" || (key=="controls" && (nativeType_=="access.page"||nativeType_=="access.optiongroup"))) {
            if(key=="pages" && !qobject_cast<QTabWidget*>(widget))throw linaccess::VbaRuntimeError(438,"Pages requires a tab control");
            auto collection=makePreviewScopedControlsObject(preview,name_,key=="pages");return args.empty()?linaccess::VbaValue::reference(collection):collection->member("Item",args);
        }
        if (!args.empty() && key!="form" && key!="formular") throw linaccess::VbaRuntimeError(450,"Unexpected control arguments");
        if (key=="form" || key=="formular") {
            if (auto* child=preview.subforms_.value(name_.toCaseFolded()).data()) {
                if (args.empty()) return linaccess::VbaValue::reference(makePreviewFormObject(*child));
                return makePreviewFormObject(*child)->defaultMember(args,false);
            }
            if (preview.subformErrors_.contains(name_.toCaseFolded()))
                throw linaccess::VbaRuntimeError(preview.subformErrors_.value(name_.toCaseFolded()),"Subform unavailable");
            throw linaccess::VbaRuntimeError(438,"Control has no Form property");
        }
        if (key=="parent") return linaccess::VbaValue::reference(makePreviewFormObject(preview));
        if (auto* calendar=qobject_cast<QCalendarWidget*>(widget);calendar && (key=="nextmonth" || key=="previousmonth")) {
            if (!args.empty()) throw linaccess::VbaRuntimeError(450,"Calendar navigation takes no arguments");
            if (key=="nextmonth") calendar->showNextMonth(); else calendar->showPreviousMonth(); return {};
        }
        if(nativeType_=="access.page") {
            if(key=="pageindex") {if(!args.empty())throw linaccess::VbaRuntimeError(450,"PageIndex takes no arguments");return linaccess::VbaValue::integer(pageTab()->indexOf(widget));}
            if(key=="visible")return linaccess::VbaValue::logical(pageTab()->isTabVisible(pageTab()->indexOf(widget)));
            if(key=="enabled")return linaccess::VbaValue::logical(pageTab()->isTabEnabled(pageTab()->indexOf(widget)));
        }
        if (key == "name") return linaccess::VbaValue::string(bytes(name_));
        if (key == "eventprocprefix") return linaccess::VbaValue::string(bytes(preview.controlEventPrefix(name_)));
        if(key=="runningsum") {
            for(const auto& control:preview.layout_.controls)
                if(control.name.compare(name_,Qt::CaseInsensitive)==0 && control.type=="TextBox" && preview.layout_.kind==linaccess::AccessDocumentKind::Report)
                    return linaccess::VbaValue::byte(static_cast<unsigned char>(control.runningSum));
            throw linaccess::VbaRuntimeError(438,"RunningSum requires a report textbox");
        }
        if(key=="hideduplicates") {
            for(const auto& control:preview.layout_.controls)if(control.name.compare(name_,Qt::CaseInsensitive)==0&&control.type=="TextBox"&&preview.layout_.kind==linaccess::AccessDocumentKind::Report)return linaccess::VbaValue::logical(control.hideDuplicates);
            throw linaccess::VbaRuntimeError(438,"HideDuplicates requires a report textbox");
        }
        if (key=="cangrow" || key=="canshrink") {
            for (const auto& control:preview.layout_.controls)
                if(control.name.compare(name_,Qt::CaseInsensitive)==0 && control.type=="TextBox")
                    return linaccess::VbaValue::logical(key=="cangrow"?control.canGrow:control.canShrink);
            throw linaccess::VbaRuntimeError(438,"CanGrow/CanShrink requires a textbox");
        }
        if (key == "tag") return linaccess::VbaValue::string(bytes(widget->property("la_access_tag").toString()));
        if(key=="controltiptext") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"ControlTipText takes no arguments");
            if(preview.layout_.kind==linaccess::AccessDocumentKind::Form)
                for(const auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0&&linaccess::nativeFormControlTipSupported(definition.type))
                    return linaccess::VbaValue::string(bytes(definition.controlTipText));
            throw linaccess::VbaRuntimeError(438,"ControlTipText is unavailable for this native control");
        }

        if (key == "caption") return linaccess::VbaValue::string(bytes(caption()));
        if (key=="backcolor" || key=="backstyle") {
            const auto& definition=alignmentDefinition();
            if (key=="backstyle") return linaccess::VbaValue::numeric(definition.backStyle);
            if (definition.backColor) return linaccess::VbaValue::numeric(*definition.backColor);
            const auto color=QApplication::palette().color(QPalette::Active,definition.type=="TextBox" ? QPalette::Base : QPalette::Window);
            return linaccess::VbaValue::numeric(color.red()|(color.green()<<8)|(color.blue()<<16));
        }
        if (key=="forecolor") {
            const auto& definition=fontDefinition();
            if (definition.foreColor) return linaccess::VbaValue::numeric(*definition.foreColor);
            const auto color=widget->palette().color(QPalette::Active,qobject_cast<QLabel*>(widget) ? QPalette::WindowText : qobject_cast<QAbstractButton*>(widget) ? QPalette::ButtonText : QPalette::Text);
            return linaccess::VbaValue::numeric(color.red()|(color.green()<<8)|(color.blue()<<16));
        }
        if (key=="textalign") {
            if (!args.empty()) throw linaccess::VbaRuntimeError(450,"TextAlign takes no arguments");
            return linaccess::VbaValue::numeric(alignmentDefinition().textAlign);
        }
        if(key=="optionvalue") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"OptionValue takes no arguments");
            if(widget->property("la_option_group_name").toString().isEmpty())throw linaccess::VbaRuntimeError(438,"OptionValue requires a grouped option");
            bool valid=false;const auto choice=widget->property("la_option_value").toInt(&valid);
            if(!valid)throw linaccess::VbaRuntimeError(3251,"Grouped OptionValue is unavailable");
            return linaccess::VbaValue::longInteger(choice);
        }
        if (key == "value") { requireValue(); return preview.getFieldValue(bytes(name_)); }
        if (key=="oldvalue") {
            requireValue();
            if (preview.layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(438,"OldValue requires a form control");
            if(auto* list=dynamic_cast<AccessListBox*>(widget); list && list->multiSelectMode()) return {};
            for (const auto& definition:preview.layout_.controls) if (definition.name.compare(name_,Qt::CaseInsensitive)==0) {
                auto source=definition.controlSource.trimmed();
                if (source.isEmpty() || source.startsWith('=')) throw linaccess::VbaRuntimeError(3251,"OldValue requires a bound data field");
                if (source.startsWith('[') && source.endsWith(']')) source=source.mid(1,source.size()-2).replace("]]","]");
                for (int column=0;column<preview.dataColumns_.size();++column) if (preview.dataColumns_[column].compare(source,Qt::CaseInsensitive)==0) {
                    const auto previous=preview.property("la_after_update_old_values").toMap();
                    const auto field=preview.dataColumns_[column].toCaseFolded();
                    if (previous.contains(field)) return linaccess::qtFieldValue(previous.value(field),preview.dataTypes_.value(field));
                    const auto row=preview.currentRecordIndex_-1;
                    return row>=0 && row<preview.recordRows_.size()
                        ? linaccess::qtFieldValue(preview.recordRows_[row][column],preview.dataTypes_.value(preview.dataColumns_[column].toCaseFolded())) : linaccess::VbaValue{};
                }
                throw linaccess::VbaRuntimeError(2465,"OldValue field unavailable");
            }
        }
        if (key=="undo") {
            requireValue();
            if (preview.layout_.kind!=linaccess::AccessDocumentKind::Form || (!qobject_cast<QLineEdit*>(widget) && !qobject_cast<QComboBox*>(widget)))
                throw linaccess::VbaRuntimeError(3251,"Control Undo adapter requires a form text/combo editor");
            (void)preview.undoControlEdit(name_); return {};
        }
        if(key=="decimalplaces") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"DecimalPlaces takes no arguments");
            if(!qobject_cast<QLineEdit*>(widget))throw linaccess::VbaRuntimeError(3251,"DecimalPlaces adapter requires a TextBox");
            for(const auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0)return linaccess::VbaValue::byte(static_cast<unsigned char>(definition.decimalPlaces));
        }
        if(key=="format") {
            if(!args.empty()) throw linaccess::VbaRuntimeError(450,"Format takes no arguments");
            if(!qobject_cast<QLineEdit*>(widget)) throw linaccess::VbaRuntimeError(3251,"Format adapter requires a TextBox");
            for(const auto& definition:preview.layout_.controls) if(definition.name.compare(name_,Qt::CaseInsensitive)==0) return linaccess::VbaValue::string(bytes(definition.format));
        }
        if(key=="triplestate") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"TripleState takes no arguments");
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form||!qobject_cast<QCheckBox*>(widget))throw linaccess::VbaRuntimeError(438,"Standalone checkbox required");
            for(const auto& definition:preview.layout_.controls)
                if(definition.name.compare(name_,Qt::CaseInsensitive)==0&&definition.type=="CheckBox"&&definition.optionGroupIndex<0)
                    return linaccess::VbaValue::logical(definition.tripleState);
            throw linaccess::VbaRuntimeError(438,"Standalone checkbox required");
        }
        if(key=="enterkeybehavior") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"EnterKeyBehavior takes no arguments");
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form||!qobject_cast<QLineEdit*>(widget))throw linaccess::VbaRuntimeError(438,"Form TextBox required");
            for(const auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0&&definition.type=="TextBox")return linaccess::VbaValue::logical(definition.enterKeyBehavior);
            throw linaccess::VbaRuntimeError(438,"Form TextBox required");
        }
        if(key=="autotab") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"AutoTab takes no arguments");
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form||!qobject_cast<QLineEdit*>(widget))throw linaccess::VbaRuntimeError(3251,"AutoTab adapter requires a form TextBox");
            for(const auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0)return linaccess::VbaValue::logical(definition.autoTab);
        }
        if (key=="inputmask") {
            if (!qobject_cast<QLineEdit*>(widget)) throw linaccess::VbaRuntimeError(3251,"InputMask adapter requires a TextBox");
            for (const auto& definition:preview.layout_.controls) if (definition.name.compare(name_,Qt::CaseInsensitive)==0) return linaccess::VbaValue::string(bytes(definition.inputMask));
        }
        if (key=="locked" || key=="tabstop" || key=="tabindex") {
            for (const auto& definition:preview.layout_.controls) if (definition.name.compare(name_,Qt::CaseInsensitive)==0) {
                if (key=="locked") {
                    if(definition.type=="Subform" && dynamic_cast<AccessFormPreview*>(widget) &&
                       !definition.linkMasterFields.isEmpty() && !definition.linkChildFields.isEmpty())
                        return linaccess::VbaValue::logical(definition.locked);
                    if (definition.type!="TextBox" && !dynamic_cast<AccessListBox*>(widget) &&
                        !(preview.layout_.kind==linaccess::AccessDocumentKind::Form && linaccess::nativeFormLockableControl(definition.type,definition.optionGroupIndex) &&
                          (qobject_cast<QComboBox*>(widget) || qobject_cast<QAbstractButton*>(widget) || qobject_cast<QGroupBox*>(widget)))) throw linaccess::VbaRuntimeError(3251,"Locked adapter is not implemented for this control");
                    return linaccess::VbaValue::logical(definition.locked);
                }
                if (qobject_cast<QLabel*>(widget) || definition.type=="Page") throw linaccess::VbaRuntimeError(438,"Control has no tab properties");
                return key=="tabstop" ? linaccess::VbaValue::logical(definition.tabStop) : linaccess::VbaValue::numeric(definition.tabIndex);
            }
        }
        if (key=="default" || key=="cancel") {
            for (const auto& definition:preview.layout_.controls)
                if (definition.name.compare(name_,Qt::CaseInsensitive)==0 && definition.type=="CommandButton") {
                    auto* button=qobject_cast<QPushButton*>(widget);
                    if(!button) throw linaccess::VbaRuntimeError(3251,"Native command button unavailable");
                    return linaccess::VbaValue::logical(key=="default" ? button->isDefault() : button->property("la_access_cancel").toBool());
                }
            throw linaccess::VbaRuntimeError(438,"Default/Cancel requires a command button");
        }
        if(key=="displaywhen") {
            for(const auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0) {
                if(preview.layout_.kind!=linaccess::AccessDocumentKind::Report&&
                   !(definition.type=="Label"&&preview.canRenderContinuousForm()))
                    throw linaccess::VbaRuntimeError(3251,"Control DisplayWhen requires a report or static continuous-form label");
                return linaccess::VbaValue::byte(definition.displayWhen);
            }
            throw linaccess::VbaRuntimeError(438,"Control DisplayWhen metadata unavailable");
        }
        if (key == "visible") return linaccess::VbaValue::logical(!widget->isHidden());
        if (key == "enabled") return linaccess::VbaValue::logical(widget->isEnabled());
        if (key == "controltype") {
            static const QMap<QString,int> types{{"Label",100},{"Rectangle",101},{"Line",102},
                {"OptionGroup",103},{"CommandButton",104},{"OptionButton",105},{"CheckBox",106},{"TextBox",109},
                {"ListBox",110},{"ComboBox",111},{"Subform",112},{"ToggleButton",122},{"Tab",123},{"Page",124}};
            for (const auto& item : preview.layout_.controls)
                if (item.name.compare(name_,Qt::CaseInsensitive)==0 && types.contains(item.type))
                    return linaccess::VbaValue::numeric(types.value(item.type));
            if (qobject_cast<QCalendarWidget*>(widget)) return linaccess::VbaValue::numeric(119);
            throw linaccess::VbaRuntimeError(438,"Control type unsupported");
        }
        if (key=="dropdown") {
            auto* combo=qobject_cast<QComboBox*>(widget);
            const auto definition=std::find_if(preview.layout_.controls.cbegin(),preview.layout_.controls.cend(),[&](const auto& control) {
                return control.name.compare(name_,Qt::CaseInsensitive)==0 && control.type=="ComboBox";
            });
            if (!combo || definition==preview.layout_.controls.cend()) throw linaccess::VbaRuntimeError(438,"Dropdown requires a combo box");
            if (!combo->isVisible() || !combo->isEnabled()) throw linaccess::VbaRuntimeError(2110,"Combo box cannot open");
            if (combo->property("la_access_input_readonly").toBool()) throw linaccess::VbaRuntimeError(2448,"Combo source is read-only");
            if (!combo->property("la_rows_loaded").toBool()) preview.requeryControl(bytes(name_));
            combo->setFocus(); combo->showPopup(); return {};
        }
        if (key == "setfocus") {
            if(preview.property("la_form_datasheet_active").toBool()) {
                // The selected cell is a real native datasheet control even
                // though its Form View widget may be behind the hidden canvas.
                auto* grid=preview.findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
                const auto fieldIndex=[&] {
                    if(!grid||!grid->model())return -1;int found=-1;
                    for(int col=0;col<grid->model()->columnCount();++col)if(grid->model()->headerData(col,Qt::Horizontal,Qt::UserRole).toString().compare(name_,Qt::CaseInsensitive)==0) {
                        if(found>=0)return -1;found=col;
                    }
                    return found;
                };
                const QPointer<AccessFormPreview> active=activePreviewDocument();
                // A proved, already focused read-only child shares its
                // main form's active window, but not its current cell.
                const bool focusedChild=active&&active->focusedReadOnlyDatasheetChild(QApplication::focusWidget())==&preview;
                if(!grid||!grid->isVisible()||!widget->isEnabled()||fieldIndex()<0||preview.closed_||preview.closing_||preview.openCancelled_||
                   (active&&active!=&preview&&!focusedChild))
                    throw linaccess::VbaRuntimeError(2110,"Control cannot receive datasheet focus");
                const int record=preview.currentRecordIndex_;const auto identity=record>0&&preview.directTable_?preview.rowIds_.value(record-1):QVariant{};
                const QPointer<QWidget> guarded=widget;const QPointer<QTableView> sheet=grid;
                if(!preview.commitControls())throw linaccess::VbaRuntimeError(2110,"Control validation prevents datasheet focus change");
                if(!guarded||!sheet||preview.closed_||preview.openCancelled_||preview.closing_||!preview.property("la_form_datasheet_active").toBool()||
                   preview.currentRecordIndex_!=record||(record>0&&preview.directTable_&&(identity.isNull()||preview.rowIds_.value(record-1)!=identity))||
                   (focusedChild&&(!active||activePreviewDocument()!=active||active->focusedReadOnlyDatasheetChild(QApplication::focusWidget())!=&preview)))
                    throw linaccess::VbaRuntimeError(2110,"Datasheet record changed during focus validation");
                preview.clearRecordSelection();
                // Release the former real overlay focus before moving its
                // widget back to the hidden canvas. Otherwise Qt may move
                // focus/selection to a neighboring cell during reparenting.
                grid->setFocus(Qt::OtherFocusReason);
                const int row=record==0?static_cast<int>(preview.recordRows_.size()):record-1;
                const auto index=grid->model()->index(row,fieldIndex());
                if(!index.isValid())throw linaccess::VbaRuntimeError(2110,"Datasheet control has no current cell");
                // The record is already proven and unchanged. Select the
                // exact cell without re-entering the generic row-navigation
                // callback while the old lookup widget is being restored.
                {const QSignalBlocker blocked(grid->selectionModel());grid->selectionModel()->setCurrentIndex(index,QItemSelectionModel::ClearAndSelect);}
                grid->scrollTo(index);preview.syncFormDatasheetSelection();
                if(!sheet||!guarded||grid->currentIndex()!=index||!preview.property("la_form_datasheet_active").toBool())
                    throw linaccess::VbaRuntimeError(2110,"Datasheet control could not receive focus");
                if(widget->parentWidget()==grid->viewport()&&widget->isVisible())widget->setFocus(Qt::OtherFocusReason);
                else grid->setFocus(Qt::OtherFocusReason);
                auto* focus=QApplication::focusWidget();
                if(focusedNativeFormDatasheetControl(preview,focus).compare(name_,Qt::CaseInsensitive)!=0)
                    throw linaccess::VbaRuntimeError(2110,"Datasheet control did not receive focus");
                return {};
            }
            if (widget->isHidden() || !widget->isEnabled()) throw linaccess::VbaRuntimeError(2110,"Control cannot receive focus");
            const QPointer<QWidget> focus=QApplication::focusWidget();
            if(focus!=widget && (!focus || !widget->isAncestorOf(focus))) {
                const QPointer<QWidget> guarded=widget;
                if(!preview.commitControls()) throw linaccess::VbaRuntimeError(2110,"Control validation prevents focus change");
                if(!guarded || preview.closed_ || preview.openCancelled_) throw linaccess::VbaRuntimeError(2450,"Form closed during focus validation");
                if(!preview.focusControlWithEvents(focus,guarded,Qt::OtherFocusReason))throw linaccess::VbaRuntimeError(2110,"Control focus event prevents focus change");
                return {};
            }
            widget->setFocus(); return {};
        }
        if (key == "requery") { preview.requeryControl(bytes(name_)); return {}; }
        throw linaccess::VbaRuntimeError(438,"Control member unsupported");
    }
    linaccess::VbaValue objectMember(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        if ((text(name).compare("Form",Qt::CaseInsensitive)==0 || text(name).compare("Formular",Qt::CaseInsensitive)==0) && !args.empty()) {
            const auto child=member(name,{}); return child.object->defaultMember(args,true);
        }
        return member(name,args);
    }
    void assign(std::string_view name,const linaccess::VbaValue& value) override {
        auto& preview = checked(); auto* widget = control();
        const auto key = text(name).toCaseFolded();
        if(key=="formatconditions")throw linaccess::VbaRuntimeError(383,"FormatConditions reference is read-only");
        if(key=="section")throw linaccess::VbaRuntimeError(3251,"Runtime reassignment to another section is not supported");
        if(controlGeometryProperty(key)) {
            if(preview.layout_.kind==linaccess::AccessDocumentKind::Report)
                throw linaccess::VbaRuntimeError(3251,"Report control geometry mutation requires a verified Format event adapter");
            const QPointer<QWidget> initial(widget);
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null control geometry");
            const int twips=static_cast<int>(linaccess::coerceVbaModuleValue(scalar,"integer").number);
            auto& current=checked();if(control()!=initial.data())throw linaccess::VbaRuntimeError(3420,"Control changed during geometry evaluation");
            auto& definition=geometryDefinition(current,widget);
            auto proposed=definition;
            const int sectionTop=current.layout_.sectionOffsets.value(definition.section);
            if(twips<0||((key=="width"||key=="height")&&twips==0))throw linaccess::VbaRuntimeError(5,"Invalid control geometry");
            if(key=="left")proposed.left=twips;
            else if(key=="top"){
                if(qint64(sectionTop)+twips>std::numeric_limits<int>::max())throw linaccess::VbaRuntimeError(6,"Control position overflow");
                proposed.top=sectionTop+twips;
            } else if(key=="width")proposed.width=twips;
            else proposed.height=twips;
            // Do not guess auto-expansion of the form or its sections, or
            // change a control whose native geometry would be clamped.
            if(qint64(proposed.left)+proposed.width>current.layout_.width||
                qint64(proposed.top)-sectionTop+proposed.height>current.layout_.sectionHeights.value(definition.section)||
                proposed.width<180||proposed.height<210)
                throw linaccess::VbaRuntimeError(3251,"Control geometry is outside the verified section layout");
            const auto target=projectControlGeometry(proposed);
            if(target.width()<widget->minimumWidth()||target.height()<widget->minimumHeight()||
                target.width()>widget->maximumWidth()||target.height()>widget->maximumHeight())
                throw linaccess::VbaRuntimeError(3251,"Control geometry cannot be represented by the native widget");
            const auto old=widget->geometry();
            widget->setGeometry(target);
            if(widget->geometry()!=target){widget->setGeometry(old);throw linaccess::VbaRuntimeError(3251,"Control geometry was not accepted");}
            definition.left=proposed.left;definition.top=proposed.top;
            definition.width=proposed.width;definition.height=proposed.height;
            return;
        }
        if(key=="columnwidth"||key=="columnhidden"||key=="columnorder") {
            const QPointer<QWidget> initial(widget);const auto scalar=linaccess::scalarVbaValue(value);
            auto& current=checked();if(control()!=initial.data())throw linaccess::VbaRuntimeError(3420,"Control changed during datasheet property evaluation");
            current.setFormDatasheetColumnProperty(name_,key,scalar);return;
        }
        if(key=="controlsource") {
            const QPointer<QWidget> initial(widget);
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null ControlSource");
            const auto requested=text(linaccess::coerceVbaModuleValue(scalar,"string").asText());
            auto& current=checked();
            if(control()!=initial.data())throw linaccess::VbaRuntimeError(3420,"Control changed during source evaluation");
            current.setTextControlSourceState(name_,requested);return;
        }
        if(key=="optionvalue") {
            const auto groupName=widget->property("la_option_group_name").toString();
            if(groupName.isEmpty()||!qobject_cast<QAbstractButton*>(widget))throw linaccess::VbaRuntimeError(438,"OptionValue requires a grouped option");
            const QPointer<QWidget> initial(widget);
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null OptionValue");
            const auto choice=static_cast<int>(linaccess::coerceVbaModuleValue(scalar,"long").number);
            widget=control();
            if(widget!=initial.data()||widget->property("la_option_group_name").toString()!=groupName||preview.layout_.kind!=linaccess::AccessDocumentKind::Form)
                throw linaccess::VbaRuntimeError(3420,"Option group changed during property evaluation");
            auto* button=qobject_cast<QAbstractButton*>(widget);
            auto* group=qobject_cast<QGroupBox*>(preview.controls_.value(groupName.toCaseFolded()).data());
            bool oldValid=false;const auto old=widget->property("la_option_value").toInt(&oldValid);
            if(!button||!group||!oldValid)throw linaccess::VbaRuntimeError(3251,"Option group is unavailable");
            if(old==choice)return;
            const auto current=preview.getFieldValue(bytes(groupName));
            if(button->isChecked()||(current.kind!=linaccess::VbaValue::Kind::Null&&(current.asNumber()==old||current.asNumber()==choice)))
                throw linaccess::VbaRuntimeError(3251,"Changing the active option mapping requires an explicit group selection");
            int target=-1,owner=-1;
            for(int i=0;i<preview.layout_.controls.size();++i){
                const auto& item=preview.layout_.controls[i];
                if(item.name.compare(name_,Qt::CaseInsensitive)==0)target=i;
                if(item.name.compare(groupName,Qt::CaseInsensitive)==0&&item.type=="OptionGroup")owner=i;
            }
            if(target<0||owner<0||preview.layout_.controls[target].optionGroupIndex!=owner)throw linaccess::VbaRuntimeError(3420,"Option group identity unavailable");
            for(int i=0;i<preview.layout_.controls.size();++i){
                const auto& other=preview.layout_.controls[i];
                if(i==target||other.optionGroupIndex!=owner||!(other.type=="OptionButton"||other.type=="CheckBox"||other.type=="ToggleButton"))continue;
                if(other.optionValue==choice)throw linaccess::VbaRuntimeError(5,"Duplicate OptionValue is unsupported");
            }
            preview.layout_.controls[target].optionValue=choice;widget->setProperty("la_option_value",choice);
            return;
        }
        if (key=="default" || key=="cancel") {
            auto* button=qobject_cast<QPushButton*>(widget);
            bool command=false;
            for(const auto& definition:preview.layout_.controls)
                if(definition.name.compare(name_,Qt::CaseInsensitive)==0) command=definition.type=="CommandButton";
            if(!button || !command) throw linaccess::VbaRuntimeError(438,"Default/Cancel requires a command button");
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null button policy");
            const bool enabled=linaccess::sqlFieldValue(scalar,"BOOL").toBool();
            for(auto& definition:preview.layout_.controls) {
                auto& flag=key=="default" ? definition.defaultButton : definition.cancelButton;
                if(definition.name.compare(name_,Qt::CaseInsensitive)==0) flag=enabled;
                else if(enabled && definition.type=="CommandButton") flag=false;
                if(key=="cancel" && definition.type=="CommandButton")
                    if(auto* other=preview.controls_.value(definition.name.toCaseFolded()).data()) other->setProperty("la_access_cancel",flag);
            }
            if(key=="default") button->setDefault(enabled);
            return;
        }
        if(key=="autoexpand") {
            auto* combo=listCombo();
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form||combo->view()->isVisible())throw linaccess::VbaRuntimeError(3251,"AutoExpand requires a stable native Form combo");
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null AutoExpand");
            const bool enabled=linaccess::coerceVbaModuleValue(scalar,"boolean").boolean;
            for(auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0){
                definition.autoExpand=enabled;AccessFormPreview::configureComboAutoExpand(combo,enabled);return;
            }
            throw linaccess::VbaRuntimeError(2465,"ComboBox definition unavailable");
        }
        if(key=="limittolist") {
            (void)listCombo();
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form)throw linaccess::VbaRuntimeError(3251,"Runtime LimitToList requires native Form view");
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null LimitToList");
            const bool enabled=linaccess::coerceVbaModuleValue(scalar,"boolean").boolean;
            for(auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0){definition.limitToList=enabled;return;}
            throw linaccess::VbaRuntimeError(2465,"ComboBox definition unavailable");
        }
        if(key=="listwidth") {
            auto* combo=listCombo();
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form||combo->view()->isVisible())
                throw linaccess::VbaRuntimeError(3251,"ListWidth requires a stable native Form popup");
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null ListWidth");
            double twips=0;
            if(scalar.kind==linaccess::VbaValue::Kind::Text) {
                auto source=text(scalar.text).trimmed();
                if(source.compare("Auto",Qt::CaseInsensitive)!=0) {
                    static const QRegularExpression measure(R"(^(\d+(?:[.,]\d+)?)\s*(cm|in)?$)",QRegularExpression::CaseInsensitiveOption);
                    const auto match=measure.match(source);
                    if(!match.hasMatch())throw linaccess::VbaRuntimeError(13,"ListWidth requires twips, Auto or explicit cm/in");
                    bool valid=false;twips=QString(match.captured(1)).replace(',','.').toDouble(&valid);
                    if(!valid||!std::isfinite(twips))throw linaccess::VbaRuntimeError(13,"Invalid ListWidth");
                    const auto unit=match.captured(2).toCaseFolded();
                    if(unit=="cm")twips*=1440.0/2.54;
                    else if(unit=="in")twips*=1440.0;
                }
            }else twips=scalar.asNumber();
            if(!std::isfinite(twips)||twips>32767.0)throw linaccess::VbaRuntimeError(6,"ListWidth exceeds supported twips");
            if(twips<0)throw linaccess::VbaRuntimeError(5,"Invalid negative ListWidth");
            const auto width=static_cast<int>(std::nearbyint(twips));
            for(auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0)definition.listWidthTwips=width;
            combo->setProperty("la_access_list_width_twips",width);return;
        }
        if(key=="listrows") {
            auto* combo=listCombo();
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(3251,"Runtime ListRows requires native Form view");
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null ListRows");
            const auto rows=linaccess::sqlFieldValue(scalar,"INTEGER").toLongLong();
            if(rows<-32768 || rows>32767) throw linaccess::VbaRuntimeError(6,"ListRows Integer overflow");
            if(rows<1 || rows>255) throw linaccess::VbaRuntimeError(5,"ListRows must be from 1 to 255");
            for(auto& definition:preview.layout_.controls) if(definition.name.compare(name_,Qt::CaseInsensitive)==0) definition.listRows=static_cast<int>(rows);
            combo->setMaxVisibleItems(static_cast<int>(rows)); return;
        }
        if(key=="recordset" && (qobject_cast<QComboBox*>(widget)||dynamic_cast<AccessListBox*>(widget)))
            throw linaccess::VbaRuntimeError(3251,"Assigning a control Recordset is not implemented");
        if(dynamic_cast<AccessListBox*>(widget) && (key=="multiselect" || key=="listindex" || key=="selected" || key=="itemsselected" || key=="itemdata"))
            throw linaccess::VbaRuntimeError(key=="selected" ? 450 : key=="itemsselected" || key=="itemdata" ? 383 : 3251,"ListBox selection assignment requires its supported runtime API");
        if(key=="listindex" || key=="itemdata") {
            (void)listCombo();
            throw linaccess::VbaRuntimeError(383,"ComboBox list property is read-only");
        }
        if (key=="validationrule" || key=="validationtext") {
            (void)validationDefinition();
            throw linaccess::VbaRuntimeError(383,"Imported control validation properties are read-only");
        }
        if(dynamicMouseBinding(key)) {
            const QPointer<QWidget> initial(widget);
            const auto binding=eventBindingValue(mouseBindingProperty(key),value);
            auto& current=checked();widget=control();
            if(widget!=initial||current.layout_.kind!=linaccess::AccessDocumentKind::Form||!widget->property("la_access_mouse_supported").toBool())
                throw linaccess::VbaRuntimeError(438,"Mouse event binding requires an available supported form control");
            if(current.recordCommandRunning_||current.linkedSubform_||current.closing_)
                throw linaccess::VbaRuntimeError(3251,"Mouse event binding cannot change in the current record context");
            for(auto& definition:current.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0) {
                mouseDefinitionBinding(definition,key)=binding;
                widget->setProperty(mouseWidgetProperty(key),binding);
                if(key=="onmousemove")widget->setMouseTracking(!binding.isEmpty()||widget->property("la_access_mouse_tracking_default").toBool());
                return;
            }
            throw linaccess::VbaRuntimeError(438,"Mouse event definition unavailable");
        }
        if(key=="ondblclick") {
            const QPointer<QWidget> initial(widget);
            const auto binding=eventBindingValue("OnDblClick",value);auto& current=checked();widget=control();
            if(widget!=initial||current.layout_.kind!=linaccess::AccessDocumentKind::Form)throw linaccess::VbaRuntimeError(438,"OnDblClick requires an available form control");
            if(current.recordCommandRunning_||current.linkedSubform_||current.closing_)throw linaccess::VbaRuntimeError(3251,"OnDblClick cannot change in the current record context");
            for(auto& definition:current.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0&&dynamicDblClickControl(definition)){
                definition.onDblClick=binding;
                const auto update=[&](QWidget* target){target->setProperty("la_access_dblclick",binding);target->setProperty("la_access_control_name",name_);target->installEventFilter(&current);};
                update(widget);if(auto* list=dynamic_cast<AccessListBox*>(widget))update(list->viewport());return;
            }
            throw linaccess::VbaRuntimeError(438,"OnDblClick control unsupported");
        }
        if(key=="ongotfocus"||key=="onlostfocus") {
            const QPointer<QWidget> initial(widget);
            const auto binding=eventBindingValue(key=="ongotfocus"?"OnGotFocus":"OnLostFocus",value);
            auto& current=checked();widget=control();
            if(widget!=initial||current.layout_.kind!=linaccess::AccessDocumentKind::Form)
                throw linaccess::VbaRuntimeError(438,"Focus event requires an available form control");
            if(current.recordCommandRunning_||current.linkedSubform_||current.closing_)
                throw linaccess::VbaRuntimeError(3251,"Focus event binding cannot change in the current record context");
            for(auto& definition:current.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0&&AccessFormPreview::supportsControlFocusEvents(definition)){
                if(key=="ongotfocus")definition.onGotFocus=binding;else definition.onLostFocus=binding;return;
            }
            throw linaccess::VbaRuntimeError(438,"Focus event control unsupported");
        }
        if(key=="onexit") {
            const QPointer<QWidget> initial(widget);
            const auto binding=eventBindingValue("OnExit",value);
            auto& current=checked();widget=control();
            if(widget!=initial||current.layout_.kind!=linaccess::AccessDocumentKind::Form)
                throw linaccess::VbaRuntimeError(438,"OnExit requires an available form control");
            if(current.recordCommandRunning_||current.linkedSubform_||current.closing_)
                throw linaccess::VbaRuntimeError(3251,"OnExit binding cannot change in the current record context");
            for(auto& definition:current.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0&&AccessFormPreview::supportsControlFocusEvents(definition)){
                definition.onExit=binding;return;
            }
            throw linaccess::VbaRuntimeError(438,"OnExit control unsupported");
        }
        if(key=="onenter") {
            const QPointer<QWidget> initial(widget);
            const auto binding=eventBindingValue("OnEnter",value);
            auto& current=checked();widget=control();
            if(widget!=initial||current.layout_.kind!=linaccess::AccessDocumentKind::Form)
                throw linaccess::VbaRuntimeError(438,"OnEnter requires an available form control");
            if(current.recordCommandRunning_||current.linkedSubform_||current.closing_)
                throw linaccess::VbaRuntimeError(3251,"OnEnter binding cannot change in the current record context");
            for(auto& definition:current.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0&&AccessFormPreview::supportsControlFocusEvents(definition)){
                definition.onEnter=binding;return;
            }
            throw linaccess::VbaRuntimeError(438,"OnEnter control unsupported");
        }
        if(key=="ondirty") {
            const QPointer<QWidget> initial(widget);
            const auto binding=eventBindingValue("OnDirty",value);
            auto& current=checked();widget=control();
            if(widget!=initial||current.layout_.kind!=linaccess::AccessDocumentKind::Form)
                throw linaccess::VbaRuntimeError(438,"OnDirty requires an available form control");
            if(current.recordCommandRunning_||current.linkedSubform_||current.closing_)
                throw linaccess::VbaRuntimeError(3251,"OnDirty cannot change in the current record context");
            for(auto& definition:current.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0&&(definition.type=="TextBox"||definition.type=="ComboBox")){
                definition.onDirty=binding;return;
            }
            throw linaccess::VbaRuntimeError(438,"OnDirty requires a TextBox or ComboBox");
        }
        if(key=="onundo") {
            const QPointer<QWidget> initial(widget);
            const auto binding=eventBindingValue("OnUndo",value);
            auto& current=checked();widget=control();
            if(widget!=initial||current.layout_.kind!=linaccess::AccessDocumentKind::Form)
                throw linaccess::VbaRuntimeError(438,"OnUndo requires an available form control");
            if(current.recordCommandRunning_||current.linkedSubform_||current.closing_)
                throw linaccess::VbaRuntimeError(3251,"OnUndo cannot change in the current record context");
            for(auto& definition:current.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0&&(definition.type=="TextBox"||definition.type=="ComboBox")){
                definition.onUndo=binding;return;
            }
            throw linaccess::VbaRuntimeError(438,"OnUndo requires a TextBox or ComboBox");
        }
        if (key=="defaultvalue") {
            auto& definition=defaultDefinition();
            const auto scalar=linaccess::scalarVbaValue(value);
            if (scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null DefaultValue");
            const auto expression=scalar.asText();
            if (linaccess::vbaStringCodeUnits(expression)>255) throw linaccess::VbaRuntimeError(5,"DefaultValue expression exceeds 255 code units");
            definition.defaultValue=text(expression); return;
        }
        if (fontProperty(key)) {
            auto& definition=fontDefinition();
            if (preview.layout_.kind==linaccess::AccessDocumentKind::Report)
                throw linaccess::VbaRuntimeError(3251,"Report font assignment requires an implemented Print event context");
            const auto scalar=linaccess::scalarVbaValue(value);
            if (scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null font property");
            auto next=definition.font;
            if (key=="fontname") {
                const auto family=text(scalar.asText());
                if (family.isEmpty()) throw linaccess::VbaRuntimeError(5,"Invalid empty font family");
                next.name=family;
            } else if (key=="fontsize" || key=="fontweight") {
                const auto number=linaccess::sqlFieldValue(scalar,"INTEGER").toLongLong();
                if (number< -32768 || number>32767) throw linaccess::VbaRuntimeError(6,"Font Integer overflow");
                if (key=="fontsize" ? number<1 || number>127 : number<0 || number>1000)
                    throw linaccess::VbaRuntimeError(5,"Font property outside supported range");
                if (key=="fontsize") next.size=static_cast<int>(number); else next.weight=static_cast<int>(number);
            } else {
                const bool flag=linaccess::coerceVbaModuleValue(scalar,"boolean").boolean;
                if (key=="fontbold") next.weight=flag ? 700 : 400;
                else if (key=="fontitalic") next.italic=flag;
                else next.underline=flag;
            }
            definition.font=std::move(next); preview.applyControlFont(widget,definition); preview.refreshContinuousForm(); preview.refreshConditionalFormats(); return;
        }

        if (key=="forecolor") {
            auto& definition=fontDefinition();
            if (preview.layout_.kind==linaccess::AccessDocumentKind::Report)
                throw linaccess::VbaRuntimeError(3251,"Report runtime foreground color context is not implemented");
            const auto scalar=linaccess::scalarVbaValue(value);
            if (scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null ForeColor");
            const auto number=linaccess::sqlFieldValue(scalar,"INTEGER").toLongLong();
            if (number<std::numeric_limits<qint32>::min() || number>std::numeric_limits<qint32>::max()) throw linaccess::VbaRuntimeError(6,"ForeColor Long overflow");
            (void)preview.resolveOleColor(static_cast<qint32>(number));
            definition.foreColor=static_cast<qint32>(number); preview.applyForeColor(widget,definition); preview.refreshContinuousForm(); preview.refreshConditionalFormats(); return;
        }
        if (key=="backcolor" || key=="backstyle") {
            auto& definition=alignmentDefinition();
            if (preview.layout_.kind==linaccess::AccessDocumentKind::Report)
                throw linaccess::VbaRuntimeError(3251,"Report runtime background context is not implemented");
            const auto scalar=linaccess::scalarVbaValue(value);
            if (scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null background property");
            const auto number=linaccess::sqlFieldValue(scalar,"INTEGER").toLongLong();
            if (key=="backstyle") {
                if (number<0 || number>255) throw linaccess::VbaRuntimeError(6,"BackStyle Byte overflow");
                if (number>1) throw linaccess::VbaRuntimeError(5,"Invalid BackStyle setting");
                definition.backStyle=static_cast<int>(number);
            } else {
                if (number<std::numeric_limits<qint32>::min() || number>std::numeric_limits<qint32>::max()) throw linaccess::VbaRuntimeError(6,"BackColor Long overflow");
                (void)preview.resolveOleColor(static_cast<qint32>(number));
                definition.backColor=static_cast<qint32>(number);
            }
            preview.applyControlBackground(widget,definition); preview.refreshContinuousForm(); preview.refreshConditionalFormats(); return;
        }
        if (key=="textalign") {
            auto& definition=alignmentDefinition();
            if (preview.layout_.kind==linaccess::AccessDocumentKind::Report)
                throw linaccess::VbaRuntimeError(3251,"Report runtime alignment context is not implemented");
            const auto scalar=linaccess::scalarVbaValue(value);
            if (scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null TextAlign");
            const auto number=linaccess::sqlFieldValue(scalar,"INTEGER").toLongLong();
            if (number<0 || number>255) throw linaccess::VbaRuntimeError(6,"TextAlign Byte overflow");
            if (number>4) throw linaccess::VbaRuntimeError(5,"Invalid TextAlign setting");
            if (number==4) throw linaccess::VbaRuntimeError(3251,"Distributed text alignment is not implemented");
            definition.textAlign=static_cast<int>(number); preview.applyTextAlignment(widget,definition); preview.refreshFormDatasheet();preview.refreshContinuousForm();return;
        }
        if (key=="oldvalue") throw linaccess::VbaRuntimeError(383,"OldValue is read-only");
        if (key=="text") {
            preview.ensureWritableControl(bytes(name_));
            auto* editor=currentSelectionEditor(preview,widget,preview.updatingControl_.compare(name_,Qt::CaseInsensitive)==0);
            if(editor->property("la_form_datasheet_cell_index").isValid())throw linaccess::VbaRuntimeError(3251,"VBA Text assignment to a transient datasheet editor is unsupported");
            if (editor->isReadOnly()) throw linaccess::VbaRuntimeError(2046,"Editor is read-only");
            const auto scalar=linaccess::scalarVbaValue(value);
            if (scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null Text assignment");
            preview.rememberControlEdit(widget);
            const QPointer<QLineEdit> alive(editor);const auto previous=editor->property("la_digit_mask_programmatic");
            editor->setProperty("la_digit_mask_programmatic",true);
            const auto bypass=qScopeGuard([alive,previous] {if(alive)alive->setProperty("la_digit_mask_programmatic",previous);});
            editor->selectAll(); editor->insert(text(scalar.asText())); return;
        }
        if (key=="selstart" || key=="sellength" || key=="seltext") {
            if (key=="seltext") preview.ensureWritableControl(bytes(name_));
            auto* editor=currentSelectionEditor(preview,widget,preview.updatingControl_.compare(name_,Qt::CaseInsensitive)==0);
            if(key=="seltext"&&editor->property("la_form_datasheet_cell_index").isValid())throw linaccess::VbaRuntimeError(3251,"VBA SelText assignment to a transient datasheet editor is unsupported");
            if (value.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null selection property");
            if (key=="seltext") {
                preview.ensureWritableControl(bytes(name_));
                if (editor->isReadOnly()) throw linaccess::VbaRuntimeError(2046,"Editor is read-only");
                const QPointer<QLineEdit> alive(editor);const auto previous=editor->property("la_digit_mask_programmatic");
                editor->setProperty("la_digit_mask_programmatic",true);
                const auto bypass=qScopeGuard([alive,previous] {if(alive)alive->setProperty("la_digit_mask_programmatic",previous);});
                editor->insert(text(value.asText())); return;
            }
            const auto position=linaccess::sqlFieldValue(value,"INTEGER").toLongLong();
            if (position<0) throw linaccess::VbaRuntimeError(5,"Invalid text selection position");
            if (position>32767) throw linaccess::VbaRuntimeError(6,"Text selection Integer overflow");
            if (key=="selstart") editor->setCursorPosition(std::min<int>(position,editor->text().size()));
            else {
                const int start=editor->hasSelectedText() ? editor->selectionStart() : editor->cursorPosition();
                editor->setSelection(start,std::min<int>(position,editor->text().size()-start));
            }
            return;
        }
        if (key=="eventprocprefix") {
            if (value.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null event prefix");
            const auto prefix=text(value.asText());
            static const QRegularExpression identifier("^[\\p{L}_][\\p{L}\\p{N}_]{0,63}$");
            if (!identifier.match(prefix).hasMatch()) throw linaccess::VbaRuntimeError(5,"Invalid event procedure prefix");
            for (auto& definition:preview.layout_.controls) if (definition.name.compare(name_,Qt::CaseInsensitive)==0) {
                definition.eventProcPrefix=prefix; return;
            }
            throw linaccess::VbaRuntimeError(2465,"Control unavailable");
        }
        if ((qobject_cast<QComboBox*>(widget) || dynamic_cast<AccessListBox*>(widget)) && (key=="rowsource" || key=="rowsourcetype" || key=="boundcolumn" || key=="columncount" || key=="columnwidths" || key=="columnheads")) {
            if (value.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null combo property");
            for (auto& definition : preview.layout_.controls) if (definition.name.compare(name_,Qt::CaseInsensitive)==0) {
                const auto previous=definition;
                if(key=="columnwidths"||key=="columncount"||key=="columnheads"){
                    auto* list=dynamic_cast<AccessListBox*>(widget);
                    const auto sourceType=definition.rowSourceType.trimmed().toCaseFolded();
                    auto* model=list?qobject_cast<QStandardItemModel*>(list->model()):nullptr;
                    if(list&&preview.layout_.kind==linaccess::AccessDocumentKind::Form&&list->property("la_rows_loaded").toBool()&&model&&list->selectionModel()&&
                       (sourceType.isEmpty()||sourceType=="table/query"||sourceType=="tabelle/abfrage")&&model->columnCount()==definition.columnCount){
                        // A loaded query's row values and column metadata are
                        // independent of its presentation. Preserve the actual
                        // cached source, rather than evaluating it again when
                        // changing display count or widths.
                        const auto nextWidth=key=="columnwidths"?text(value.asText()):definition.columnWidths;
                        const auto widths=linaccess::nativeColumnWidths(nextWidth);
                        const bool nextHeads=key=="columnheads"?linaccess::coerceVbaModuleValue(linaccess::scalarVbaValue(value),"boolean").boolean:definition.columnHeads;
                        int nextCount=definition.columnCount;
                        if(key=="columncount"){
                            const auto number=linaccess::sqlFieldValue(value,"INTEGER").toLongLong();
                            if(number<1||number>255)throw linaccess::VbaRuntimeError(5,"Invalid ListBox column count");
                            nextCount=static_cast<int>(number);
                        }
                        const auto sourceColumns=list->property("la_row_columns").toStringList();
                        const auto types=list->property("la_row_types").toStringList();
                        const auto rows=list->rowCount();
                        constexpr qsizetype maxListRows=65534,maxListCells=500000;
                        if(rows>maxListRows||rows>maxListCells/qMax<qsizetype>(nextCount,sourceColumns.size()))
                            throw linaccess::VbaRuntimeError(3035,"Native query ListBox row/cell limit exceeded");
                        QVector<QVariantList> cached;QVector<QVariant> bound;
                        if(nextCount>definition.columnCount){
                            cached.reserve(rows);bound.reserve(rows);
                            for(int row=0;row<rows;++row){
                                const auto values=list->rowValues(row);
                                if(values.size()!=sourceColumns.size())throw linaccess::VbaRuntimeError(3251,"ListBox source row cache is incomplete");
                                cached.append(values);bound.append(list->boundData(row));
                            }
                        }
                        const auto selected=list->selectedRows();
                        const auto currentRow=list->currentIndex().row();
                        const QSignalBlocker blocked(list),selectionBlocked(list->selectionModel());
                        if(nextCount!=definition.columnCount){
                            model->setColumnCount(nextCount);
                            if(nextCount>definition.columnCount)
                                for(int row=0;row<rows;++row)for(int column=definition.columnCount;column<nextCount;++column){
                                    auto* item=new QStandardItem(linaccess::qtFieldText(cached[row].value(column),types.value(column)));
                                    item->setData(bound[row],Qt::UserRole);item->setData(cached[row],Qt::UserRole+1);model->setItem(row,column,item);
                                }
                            auto headings=sourceColumns;while(headings.size()<nextCount)headings.append(QString{});
                            model->setHorizontalHeaderLabels(headings.mid(0,nextCount));
                        }
                        int display=-1;
                        for(int column=0;column<nextCount;++column){
                            const auto width=widths.value(column,-1);
                            list->setColumnHidden(column,width==0);
                            if(width>0)list->setColumnWidth(column,width);
                            else if(width<0)list->setColumnWidth(column,list->header()->defaultSectionSize());
                            if(width!=0&&display<0)display=column;
                        }
                        display=qMax(0,display);list->setDisplayColumn(display);
                        // Column changes can adjust QModelIndex selection.
                        // Row identities have not changed: restore exactly the
                        // selected rows without invoking a data-edit event.
                        if(selected!=list->selectedRows()){
                            list->selectionModel()->clearSelection();
                            for(const auto row:selected)list->selectionModel()->select(model->index(row,display),QItemSelectionModel::Select|QItemSelectionModel::Rows);
                        }
                        if(currentRow>=0&&currentRow<rows)list->selectionModel()->setCurrentIndex(model->index(currentRow,display),QItemSelectionModel::NoUpdate);
                        else list->selectionModel()->setCurrentIndex({},QItemSelectionModel::NoUpdate);
                        list->setHeaderHidden(!nextHeads);list->setProperty("la_header_rows",nextHeads&&!sourceColumns.isEmpty()?1:0);
                        definition.columnCount=nextCount;definition.columnWidths=nextWidth;definition.columnHeads=nextHeads;return;
                    }
                }
                if (key=="rowsource") definition.rowSource=text(value.asText());
                if (key=="rowsourcetype") definition.rowSourceType=text(value.asText());
                if (key=="columnwidths") definition.columnWidths=text(value.asText());
                if(key=="columnheads") {
                    if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(3251,"Runtime ColumnHeads requires native Form view");
                    const auto scalar=linaccess::scalarVbaValue(value);
                    if(scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null ColumnHeads");
                    definition.columnHeads=linaccess::coerceVbaModuleValue(scalar,"boolean").boolean;
                }
                if (key=="boundcolumn" || key=="columncount") {
                    const auto number=linaccess::sqlFieldValue(value,"INTEGER").toLongLong();
                    if (number<(key=="columncount" ? 1 : 0) || number>255) throw linaccess::VbaRuntimeError(5,"Invalid combo column configuration");
                    if (key=="columncount") definition.columnCount=static_cast<int>(number); else definition.boundColumn=static_cast<int>(number);
                }
                try { preview.requeryControl(bytes(name_)); }
                catch (...) { definition=previous; throw; }
                return;
            }
        }
        if(key=="runningsum") throw linaccess::VbaRuntimeError(3251,"RunningSum mutation during runtime is unsupported");
        if(key=="hideduplicates")throw linaccess::VbaRuntimeError(3251,"HideDuplicates can only be changed in report design view");
        if (key=="cangrow"||key=="canshrink") throw linaccess::VbaRuntimeError(3251,"CanGrow/CanShrink can only be changed in design view");
        if(key=="controltiptext") {
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null ControlTipText");
            const auto raw=linaccess::coerceVbaModuleValue(scalar,"string").text;(void)linaccess::vbaStringCodeUnits(raw);const auto tip=text(raw);
            (void)checked();widget=control();
            if(tip.size()>255||tip.contains(QChar(0)))throw linaccess::VbaRuntimeError(5,"Invalid ControlTipText length or contents");
            if(preview.layout_.kind==linaccess::AccessDocumentKind::Form)
                for(auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0&&linaccess::nativeFormControlTipSupported(definition.type)) {
                    definition.controlTipText=tip;preview.applyControlTipText(widget,tip);return;
                }
            throw linaccess::VbaRuntimeError(438,"ControlTipText is unavailable for this native control");
        }
        if (key=="tag") {
            if (value.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null Tag");
            control()->setProperty("la_access_tag",text(value.asText())); return;
        }
        if (key == "value") { requireValue(); preview.setFieldValue(bytes(name_),value); return; }
        if(key=="style" && qobject_cast<QTabWidget*>(widget)) {
            const auto scalar=linaccess::scalarVbaValue(value);if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null Style");
            const int style=linaccess::sqlFieldValue(scalar,"INTEGER2").toInt();auto* tabs=qobject_cast<QTabWidget*>(widget);const QSignalBlocker blocked(tabs);linaccess::applyNativeTabStyle(*tabs,style);return;
        }
        if(key=="pageindex") {
            auto* tabs=pageTab();const auto scalar=linaccess::scalarVbaValue(value);if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null PageIndex");
            const int index=linaccess::sqlFieldValue(scalar,"INTEGER2").toInt();if(index<0 || index>=tabs->count())throw linaccess::VbaRuntimeError(5,"PageIndex is outside the collection");
            const int old=tabs->indexOf(widget);if(index!=old){const QSignalBlocker blocked(tabs);tabs->tabBar()->moveTab(old,index);tabs->setProperty("la_last_tab_index",tabs->currentIndex());}return;
        }
        if (key == "caption") {
            (void)caption();
            if (value.kind == linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null caption");
            const auto captionText = text(value.asText());
            if(nativeType_=="access.page") {auto* tabs=pageTab();tabs->setTabText(tabs->indexOf(widget),captionText);for(auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0)definition.caption=captionText;}
            else if (auto* label = qobject_cast<QLabel*>(widget)) {label->setText(captionText);preview.refreshContinuousForm();}
            else qobject_cast<QAbstractButton*>(widget)->setText(captionText);
            return;
        }
        if(key=="displaywhen") {
            if(preview.reportAggregateCaching_)throw linaccess::VbaRuntimeError(3251,"Control DisplayWhen mutation unavailable in this context");
            const auto scalar=linaccess::scalarVbaValue(value);auto& current=checked();(void)control();
            if(current.reportAggregateCaching_)throw linaccess::VbaRuntimeError(3251,"Control DisplayWhen mutation during rendering unsupported");
            if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null DisplayWhen");
            const int setting=linaccess::sqlFieldValue(scalar,"INTEGER1").toInt();if(setting>2)throw linaccess::VbaRuntimeError(5,"DisplayWhen setting out of range");
            for(auto& definition:current.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0) {
                if(current.layout_.kind==linaccess::AccessDocumentKind::Form) {
                    if(definition.type!="Label"||!current.canRenderContinuousForm())
                        throw linaccess::VbaRuntimeError(3251,"Control DisplayWhen requires a static continuous-form label");
                    if(definition.displayWhen==setting)return;
                    definition.displayWhen=setting;current.refreshContinuousForm();return;
                }
                if(definition.displayWhen==setting)return;definition.displayWhen=setting;
                if(current.reportPageView_)current.reportPageView_->setProperty("la_report_pages_valid",false);
                current.refreshReportPageView();return;
            }
            throw linaccess::VbaRuntimeError(438,"Control DisplayWhen metadata unavailable");
        }
        if ((key == "visible" || key == "enabled") && value.kind == linaccess::VbaValue::Kind::Null)
            throw linaccess::VbaRuntimeError(94,"Invalid Null property assignment");
        if (key=="visible" || key=="enabled" || key=="locked" || key=="tabstop") {
            const auto scalar=linaccess::scalarVbaValue(value);
            if (scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null control state");
            if(key=="visible"){(void)checked();widget=control();}
            const bool reportVisibility=key=="visible"&&preview.layout_.kind==linaccess::AccessDocumentKind::Report;
            if(reportVisibility&&preview.reportAggregateCaching_)throw linaccess::VbaRuntimeError(3251,"Control visibility mutation during rendering unsupported");
            for (auto& definition:preview.layout_.controls) if (definition.name.compare(name_,Qt::CaseInsensitive)==0) {
                if (key=="tabstop" && (qobject_cast<QLabel*>(widget) || definition.type=="Page")) throw linaccess::VbaRuntimeError(438,"Control has no tab properties");
                if (key=="locked" && definition.type!="TextBox" && !dynamic_cast<AccessListBox*>(widget) &&
                        !(preview.layout_.kind==linaccess::AccessDocumentKind::Form && linaccess::nativeFormLockableControl(definition.type,definition.optionGroupIndex) &&
                          (qobject_cast<QComboBox*>(widget) || qobject_cast<QAbstractButton*>(widget) || qobject_cast<QGroupBox*>(widget)))) throw linaccess::VbaRuntimeError(3251,"Locked adapter is not implemented for this control");
                if (key=="visible") definition.visible=scalar.truthy();
                if (key=="enabled") definition.enabled=scalar.truthy();
                if (key=="locked") {
                    if(auto* combo=qobject_cast<QComboBox*>(widget); combo && (combo->view()->isVisible() || preview.pendingControls_.contains(definition.name)))
                        throw linaccess::VbaRuntimeError(3251,"Changing Locked requires a stable combo without a pending edit");
                    if((definition.type=="CheckBox" || definition.type=="OptionButton" || definition.type=="OptionGroup") && preview.pendingControls_.contains(definition.name))
                        throw linaccess::VbaRuntimeError(3251,"Changing Locked requires a stable choice control without a pending edit");
                    definition.locked=scalar.truthy();
                }
                if (key=="tabstop") definition.tabStop=scalar.truthy();
                preview.applyControlStates();
                if(reportVisibility){if(preview.reportPageView_)preview.reportPageView_->setProperty("la_report_pages_valid",false);preview.refreshReportPageView();}
                return;
            }
        }
        if(key=="format" || key=="decimalplaces") {
            if(!qobject_cast<QLineEdit*>(widget) || preview.reportAggregateCaching_) throw linaccess::VbaRuntimeError(3251,"Format mutation is unavailable for this context");
            const auto scalar=linaccess::scalarVbaValue(value);
            (void)checked();widget=control();
            if(scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null display property");
            QString requestedMask;int requestedPlaces=255;
            if(key=="format") {
                if(scalar.kind!=linaccess::VbaValue::Kind::Text) throw linaccess::VbaRuntimeError(13,"Format requires a String");
                requestedMask=text(scalar.text);
                if(requestedMask.size()>1024 || requestedMask.contains(QChar(0)) || !requestedMask.isValidUtf16()) throw linaccess::VbaRuntimeError(5,"Invalid Format mask");
            }else {
                if(scalar.kind!=linaccess::VbaValue::Kind::Number)throw linaccess::VbaRuntimeError(13,"DecimalPlaces requires a numeric integer");
                const auto places=scalar.asNumber();if(!std::isfinite(places)||std::floor(places)!=places||places<0||(places>15&&places!=255))throw linaccess::VbaRuntimeError(5,"Invalid DecimalPlaces");
                requestedPlaces=static_cast<int>(places);
            }
            for(auto& definition:preview.layout_.controls) if(definition.name.compare(name_,Qt::CaseInsensitive)==0) {
                if(preview.pendingControls_.contains(definition.name) || preview.bufferedTextControls_.contains(definition.name) || preview.validatingControl_.compare(definition.name,Qt::CaseInsensitive)==0) throw linaccess::VbaRuntimeError(3251,"Changing Format during a pending control edit is not implemented");
                const auto actual=preview.getFieldValue(bytes(name_));
                (void)checked();widget=control();
                const auto mask=key=="format"?requestedMask:definition.format;const int places=key=="decimalplaces"?requestedPlaces:definition.decimalPlaces;
                if(!mask.isEmpty() && actual.kind!=linaccess::VbaValue::Kind::Null && actual.kind!=linaccess::VbaValue::Kind::Error) (void)linaccess::formatAccessTableNumber(actual,bytes(mask),places);
                const auto prior=preview.formattedControlValues_.value(name_.toCaseFolded());
                const auto raw=prior ? widget->property("la_format_raw_text").toString() : qobject_cast<QLineEdit*>(widget)->text();
                definition.format=mask;definition.decimalPlaces=places;
                {const QSignalBlocker blocked(widget);qobject_cast<QLineEdit*>(widget)->setText(raw);}
                preview.displayFormattedControl(widget,name_,actual,raw);
                if(linaccess::nativeRequiredDigitMask(definition.inputMask))preview.applyControlStates();else {preview.refreshFormDatasheet();preview.refreshContinuousForm();}
                if(preview.reportPageView_) preview.reportPageView_->setProperty("la_report_pages_valid",false);
                preview.refreshReportPageView();return;
            }
        }
        if(key=="triplestate") {
            const QPointer<QWidget> initial(widget);const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null TripleState");
            (void)checked();widget=control();
            auto* box=qobject_cast<QCheckBox*>(widget);
            if(widget!=initial.data()||!box||preview.layout_.kind!=linaccess::AccessDocumentKind::Form)throw linaccess::VbaRuntimeError(438,"Standalone checkbox required");
            for(auto& definition:preview.layout_.controls)
                if(definition.name.compare(name_,Qt::CaseInsensitive)==0&&definition.type=="CheckBox"&&definition.optionGroupIndex<0) {
                    const bool state=scalar.truthy();
                    if(definition.tripleState==state)return;
                    const bool isNull=widget->property("la_null").toBool(),checkedValue=box->isChecked();
                    const QSignalBlocker blocked(box);
                    definition.tripleState=state;box->setTristate(state);
                    box->setCheckState(isNull?(state?Qt::PartiallyChecked:Qt::Unchecked):checkedValue?Qt::Checked:Qt::Unchecked);
                    preview.refreshFormDatasheet();preview.refreshContinuousForm();
                    return;
                }
            throw linaccess::VbaRuntimeError(438,"Standalone checkbox required");
        }
        if(key=="enterkeybehavior") {
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form||!qobject_cast<QLineEdit*>(widget))throw linaccess::VbaRuntimeError(438,"Form TextBox required");
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null EnterKeyBehavior");
            const auto enabled=linaccess::coerceVbaModuleValue(scalar,"boolean").boolean;
            for(auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0&&definition.type=="TextBox") {definition.enterKeyBehavior=enabled;return;}
            throw linaccess::VbaRuntimeError(438,"Form TextBox required");
        }
        if(key=="autotab") {
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form||!qobject_cast<QLineEdit*>(widget))throw linaccess::VbaRuntimeError(3251,"AutoTab adapter requires a form TextBox");
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null AutoTab");
            const auto enabled=linaccess::coerceVbaModuleValue(scalar,"boolean").boolean;
            for(auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0){
                definition.autoTab=enabled;widget->setProperty("la_access_auto_tab",enabled);return;
            }
        }
        if (key=="inputmask") {
            if (!qobject_cast<QLineEdit*>(widget)) throw linaccess::VbaRuntimeError(3251,"InputMask adapter requires a TextBox");
            const auto scalar=linaccess::scalarVbaValue(value);
            if (scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null InputMask");
            const auto mask=text(scalar.asText());
            const auto dateLayout=linaccess::numericShortDateLayout(QLocale());
            const bool dateMask=mask=="99/99/00;0"&&preview.layout_.kind==linaccess::AccessDocumentKind::Form&&
                widget->property("la_sql_type").toString().contains("DATE",Qt::CaseInsensitive)&&
                !widget->property("la_sql_field").toString().isEmpty()&&dateLayout&&dateLayout->yearLast();
            if (!mask.isEmpty() && mask.compare("Password",Qt::CaseInsensitive)!=0 && !linaccess::nativeRequiredDigitMask(mask)&&!dateMask) throw linaccess::VbaRuntimeError(3251,"InputMask pattern unsupported");
            for (auto& definition:preview.layout_.controls) if (definition.name.compare(name_,Qt::CaseInsensitive)==0) { definition.inputMask=mask; preview.applyControlStates(); return; }
        }
        if (key=="tabindex") {
            if (preview.layout_.kind!=linaccess::AccessDocumentKind::Form || qobject_cast<QLabel*>(widget)) throw linaccess::VbaRuntimeError(438,"Control has no writable TabIndex");
            const auto scalar=linaccess::scalarVbaValue(value);
            if (scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null TabIndex");
            const auto position=linaccess::sqlFieldValue(scalar,"INTEGER").toLongLong();
            if (position<0) throw linaccess::VbaRuntimeError(5,"Invalid TabIndex");
            if (position>32767) throw linaccess::VbaRuntimeError(6,"TabIndex Integer overflow");
            int target=-1;
            for(int index=0;index<preview.layout_.controls.size();++index) if(preview.layout_.controls[index].name.compare(name_,Qt::CaseInsensitive)==0) target=index;
            if(target<0) throw linaccess::VbaRuntimeError(2465,"Control unavailable");
            const auto section=preview.layout_.controls[target].section; QVector<int> order;
            for(int index=0;index<preview.layout_.controls.size();++index) {
                const auto& definition=preview.layout_.controls[index]; if(definition.section!=section) continue;
                if(definition.optionGroupIndex>=0 || definition.type=="OptionGroup" || definition.type=="Subform" || definition.type=="CustomControl" || definition.type=="Tab")
                    throw linaccess::VbaRuntimeError(3251,"TabIndex adapter requires a flat section");
                auto* control=preview.controls_.value(definition.name.toCaseFolded()).data();
                if(control && !qobject_cast<QLabel*>(control) && control->focusPolicy()!=Qt::NoFocus) order.append(index);
            }
            if(position>=order.size()) throw linaccess::VbaRuntimeError(5,"TabIndex exceeds section controls");
            std::stable_sort(order.begin(),order.end(),[&](int a,int b) { return preview.layout_.controls[a].tabIndex<preview.layout_.controls[b].tabIndex; });
            const auto previous=order.indexOf(target); if(previous<0) throw linaccess::VbaRuntimeError(438,"Control has no tab position");
            order.removeAt(previous); order.insert(static_cast<int>(position),target);
            for(int index=0;index<order.size();++index) preview.layout_.controls[order[index]].tabIndex=index;
            preview.applyControlStates(); return;
        }
        throw linaccess::VbaRuntimeError(438,"Control property is unavailable or read-only");
    }
    void assignIndexedMember(std::string_view name,const std::vector<linaccess::VbaValue>& args,const linaccess::VbaValue& value) override {
        auto& preview=checked(); auto* widget=control(); const auto key=text(name).toCaseFolded();
        if(key=="itemdata" && (dynamic_cast<AccessListBox*>(widget) || qobject_cast<QComboBox*>(widget))) throw linaccess::VbaRuntimeError(383,"ItemData is read-only");
        auto* list=dynamic_cast<AccessListBox*>(widget);
        if(!list || key!="selected") { linaccess::VbaObject::assignIndexedMember(name,args,value); return; }
        if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(3251,"Selection assignment requires native Form view");
        if(args.size()!=1) throw linaccess::VbaRuntimeError(450,"Selected requires one row index");
        if(preview.validatingControl_.compare(name_,Qt::CaseInsensitive)==0) throw linaccess::VbaRuntimeError(2115,"Selection cannot change during BeforeUpdate");
        if(!widget->property("la_rows_loaded").toBool()) preview.requeryControl(bytes(name_));
        const auto row=listRowIndex(args[0],list->rowCount()); const auto scalar=linaccess::scalarVbaValue(value);
        if(scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null Selected setting");
        const auto selected=linaccess::coerceVbaModuleValue(scalar,"boolean").boolean;
        if(!list->multiSelectMode()) {
            if(selected) preview.setFieldValue(bytes(name_),linaccess::qtFieldValue(list->boundData(row),widget->property("la_row_bound_type").toString()));
            else if(list->rowSelected(row)) preview.setFieldValue(bytes(name_),{});
        }
        list->setRowSelected(row,selected); widget->setProperty("la_null",list->multiSelectMode()!=0 || list->selectedRows().isEmpty());
        preview.pendingControls_.remove(name_); preview.editOriginals_.remove(name_); preview.rememberControlEdit(widget);
    }
private:
    static bool controlGeometryProperty(const QString& key) {
        return key=="left"||key=="top"||key=="width"||key=="height";
    }
    static QRect projectControlGeometry(const linaccess::AccessVisualControl& definition) {
        const auto pixels=[](int value){return qMax(1,qRound(value/15.0));};
        return {pixels(definition.left),pixels(definition.top),qMax(12,pixels(definition.width)),qMax(14,pixels(definition.height))};
    }
    const linaccess::AccessVisualControl& reportGeometryDefinition(AccessFormPreview& preview) const {
        if(preview.reportAggregateCaching_||preview.reportPrintPage_>0)
            throw linaccess::VbaRuntimeError(3251,"Report band geometry requires the detached print context");
        for(const auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0) {
            static const QStringList staticTypes{"TextBox","Label","Line","Rectangle","Image"};
            if(!staticTypes.contains(definition.type)||definition.canGrow||definition.canShrink||
                !preview.layout_.sectionOffsets.contains(definition.section)||!preview.layout_.sectionHeights.contains(definition.section))
                throw linaccess::VbaRuntimeError(3251,"Report control geometry requires a fixed source section");
            return definition;
        }
        throw linaccess::VbaRuntimeError(2465,"Report control definition unavailable");
    }
    linaccess::AccessVisualControl& geometryDefinition(AccessFormPreview& preview,QWidget* widget) const {
        if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form||preview.layout_.defaultView!=0||
            preview.property("la_form_continuous_active").toBool()||preview.property("la_form_datasheet_active").toBool()||
            !widget->parentWidget()||widget->parentWidget()->objectName()!="access-form-canvas")
            throw linaccess::VbaRuntimeError(3251,"Control geometry requires an ordinary single-form canvas");
        for(int i=0;i<preview.layout_.controls.size();++i) {
            auto& definition=preview.layout_.controls[i];
            if(definition.name.compare(name_,Qt::CaseInsensitive)!=0)continue;
            static const QStringList plainTypes{"TextBox","Label","CommandButton","ComboBox","ListBox","CheckBox","ToggleButton","OptionButton"};
            if(!plainTypes.contains(definition.type)||
                definition.attachedControlIndex>=0||definition.optionGroupIndex>=0||definition.tabPageIndex>=0||
                !preview.layout_.sectionOffsets.contains(definition.section)||!preview.layout_.sectionHeights.contains(definition.section)||
                widget->geometry()!=projectControlGeometry(definition))
                throw linaccess::VbaRuntimeError(3251,"Control geometry requires a directly represented standalone control");
            for(const auto& peer:preview.layout_.controls)if(peer.attachedControlIndex==i)
                throw linaccess::VbaRuntimeError(3251,"Attached-label geometry is not supported");
            return definition;
        }
        throw linaccess::VbaRuntimeError(2465,"Control definition unavailable");
    }
    QComboBox* listCombo() const {
        auto& preview=checked();
        for(const auto& definition:preview.layout_.controls)
            if(definition.name.compare(name_,Qt::CaseInsensitive)==0 && definition.type=="ComboBox")
                if(auto* combo=qobject_cast<QComboBox*>(control())) return combo;
        throw linaccess::VbaRuntimeError(438,"Control has no native ComboBox list adapter");
    }
    linaccess::AccessVisualControl& defaultDefinition() const {
        if (checked().layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(438,"DefaultValue requires a form control");
        for(auto& definition:checked().layout_.controls) if(definition.name.compare(name_,Qt::CaseInsensitive)==0) {
            if (!AccessFormPreview::supportsControlDefault(definition)) throw linaccess::VbaRuntimeError(438,"Control has no native DefaultValue adapter");
            return definition;
        }
        throw linaccess::VbaRuntimeError(2465,"Control unavailable");
    }
    const linaccess::AccessVisualControl& validationDefinition() const {
        const auto& layout=checked().layout_;
        if (layout.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(438,"Validation properties require a form control");
        static const QStringList supportedTypes{"TextBox","ComboBox","ListBox","CheckBox","OptionButton","OptionGroup","ToggleButton"};
        for (const auto& definition:layout.controls) {
            if (definition.name.compare(name_,Qt::CaseInsensitive)!=0) continue;
            if (!supportedTypes.contains(definition.type)) throw linaccess::VbaRuntimeError(438,"Control has no validation properties");
            return definition;
        }
        throw linaccess::VbaRuntimeError(2465,"Control unavailable");
    }
    static bool fontProperty(const QString& key) {
        return key=="fontname" || key=="fontsize" || key=="fontweight" || key=="fontbold" || key=="fontitalic" || key=="fontunderline";
    }
    linaccess::AccessVisualControl& alignmentDefinition() const {
        for (auto& definition:checked().layout_.controls) if (definition.name.compare(name_,Qt::CaseInsensitive)==0) {
            if (!AccessFormPreview::supportsTextAlignment(definition)) throw linaccess::VbaRuntimeError(438,"Control has no native text adapter");
            return definition;
        }
        throw linaccess::VbaRuntimeError(2465,"Control unavailable");
    }
    linaccess::AccessVisualControl& fontDefinition() const {
        for (auto& definition:checked().layout_.controls) if (definition.name.compare(name_,Qt::CaseInsensitive)==0) {
            if (!AccessFormPreview::supportsControlFont(definition)) throw linaccess::VbaRuntimeError(438,"Control has no native font adapter");
            return definition;
        }
        throw linaccess::VbaRuntimeError(2465,"Control unavailable");
    }
    QTabWidget* pageTab() const {
        auto& preview=checked();for(const auto& definition:preview.layout_.controls)if(definition.name.compare(name_,Qt::CaseInsensitive)==0 && definition.type=="Page" && definition.tabOwnerIndex>=0) {
            auto* tabs=qobject_cast<QTabWidget*>(preview.controls_.value(preview.layout_.controls[definition.tabOwnerIndex].name.toCaseFolded()).data());if(tabs && tabs->indexOf(control())>=0)return tabs;
        }
        throw linaccess::VbaRuntimeError(438,"Page control unavailable");
    }
    QString caption() const {
        auto* widget = control();if(nativeType_=="access.page") {auto* tabs=pageTab();return tabs->tabText(tabs->indexOf(widget));}
        for (const auto& control : checked().layout_.controls) {
            if (control.name.compare(name_,Qt::CaseInsensitive)!=0) continue;
            if (control.type=="Label") return qobject_cast<QLabel*>(widget)->text();
            if (control.type=="CommandButton" || control.type=="CheckBox" || control.type=="OptionButton" || control.type=="ToggleButton")
                return qobject_cast<QAbstractButton*>(widget)->text();
        }
        throw linaccess::VbaRuntimeError(438,"Control has no supported Caption property");
    }
    void requireValue() const {
        if (qobject_cast<QCalendarWidget*>(control()) || qobject_cast<QTabWidget*>(control())) return;
        for (const auto& control : checked().layout_.controls)
            if (control.name.compare(name_,Qt::CaseInsensitive)==0 &&
                (control.type=="OptionGroup" || control.type=="TextBox" || control.type=="ComboBox" || control.type=="ListBox" ||
                 control.type=="CheckBox" || control.type=="OptionButton" || control.type=="ToggleButton")) return;
        throw linaccess::VbaRuntimeError(438,"Control has no supported Value property");
    }
    QWidget* control() const {
        auto* widget = checked().controls_.value(name_.toCaseFolded()).data();
        if (!widget) throw linaccess::VbaRuntimeError(2465,"Control unavailable");
        return widget;
    }
    QString name_;
    std::string nativeType_;
};
class PreviewControlsObject final : public linaccess::VbaObject, private PreviewObjectBase {
public:
    explicit PreviewControlsObject(AccessFormPreview& preview,QString owner={},bool pages=false) : PreviewObjectBase(preview),owner_(std::move(owner)),pages_(pages) {}
    bool isNativeType(std::string_view type) const override { return type==(pages_?"access.pages":"access.controls"); }
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        auto& preview = checked(); const auto names = controlNames(); const auto key = text(name).toCaseFolded();
        if (key == "count" && args.empty()) return linaccess::VbaValue::numeric(names.size());
        if(pages_ && (key=="add" || key=="remove"))throw linaccess::VbaRuntimeError(2046,"Page creation/removal requires design view");
        if(key=="parent" && args.empty() && !owner_.isEmpty())return linaccess::VbaValue::reference(makePreviewControlObject(preview,owner_));
        QString target;
        if (key == "item" && args.size()==1) {
            target = args[0].kind == linaccess::VbaValue::Kind::Number
                ? names[ordinal(args[0],names.size())] : text(args[0].asText());
        } else if (args.empty()) target = text(name);
        else throw linaccess::VbaRuntimeError(450,"Unexpected Controls arguments");
        for (const auto& item : names) if (item.compare(target,Qt::CaseInsensitive)==0)
            return linaccess::VbaValue::reference(makePreviewControlObject(preview,item));
        throw linaccess::VbaRuntimeError(2465,"Control unavailable");
    }
    linaccess::VbaValue item(std::string_view name) override { return member("Item",{linaccess::VbaValue::string(std::string(name))}); }
    std::vector<linaccess::VbaValue> enumerate() override {
        auto& preview = checked(); std::vector<linaccess::VbaValue> values;
        for (const auto& name : controlNames())
            values.push_back(linaccess::VbaValue::reference(makePreviewControlObject(preview,name)));
        return values;
    }
private:
    QStringList controlNames() const {
        const auto& preview = checked(); QStringList names;int owner=-1;
        if(!owner_.isEmpty()){for(int i=0;i<preview.layout_.controls.size();++i)if(preview.layout_.controls[i].name.compare(owner_,Qt::CaseInsensitive)==0){owner=i;break;}if(owner<0)throw linaccess::VbaRuntimeError(2465,"Container unavailable");}
        if(pages_) {
            auto* tabs=qobject_cast<QTabWidget*>(preview.controls_.value(owner_.toCaseFolded()).data());if(!tabs)throw linaccess::VbaRuntimeError(438,"Tab control unavailable");
            for(int index=0;index<tabs->count();++index) {
                QString name;for(const auto& control:preview.layout_.controls)if(control.type=="Page" && control.tabOwnerIndex==owner && preview.controls_.value(control.name.toCaseFolded()).data()==tabs->widget(index)){name=control.name;break;}
                if(name.isEmpty())throw linaccess::VbaRuntimeError(3420,"Page collection changed");names.append(name);
            }
        } else {
            const bool optionGroup=owner>=0&&preview.layout_.controls[owner].type=="OptionGroup";
            for(const auto& control:preview.layout_.controls)
                if((owner<0||(optionGroup?control.optionGroupIndex==owner:control.tabPageIndex==owner)) && !control.name.isEmpty() && preview.controls_.value(control.name.toCaseFolded()) && !names.contains(control.name,Qt::CaseInsensitive))names.append(control.name);
        }
        return names;
    }
    QString owner_;bool pages_{};
};
// Preserve the native snapshot cursor/bookmark family for reads and
// navigation. The optional writer belongs to this independent clone only;
// it never implements editing by moving the live form cursor.
class PreviewWritableCloneObject final : public linaccess::VbaObject {
    using Value=linaccess::VbaValue;
    using Object=linaccess::VbaObject;
    using Error=linaccess::VbaRuntimeError;
    static bool equalRow(const QVariantList& a,const QVariantList& b) {
        if(a.size()!=b.size())return false;
        for(int i=0;i<a.size();++i)if(a[i].isNull()!=b[i].isNull()||(!a[i].isNull()&&(a[i].metaType()!=b[i].metaType()||a[i]!=b[i])))return false;
        return true;
    }
    struct State {
        QPointer<AccessFormPreview> form;
        std::shared_ptr<Object> snapshot,cursor,editor;
        std::optional<Value> target,lastModified;
        QVariantList observed;
        qlonglong identity{};
        bool adding{};
        AccessFormPreview& checkedForm(bool add=false,bool deleting=false) const {
            auto* p=form.data();
            if(!p||p->closed_||p->closing_||p->openCancelled_||p->recordsetSnapshot()!=snapshot)
                throw Error(3420,"Form clone's writable source was replaced");
            if(!eligible(*p))throw Error(3251,"Form clone requires a proven clean flat writable form source");
            if(p->formRecordsetEditor_)throw Error(2501,"Complete the live form Recordset draft before writing its clone");
            if(deleting&&!p->layout_.allowDeletions)throw Error(2046,"Form clone deletion is disabled");
            p->checkLiveRecordsetEditSource(add,!deleting,true);
            return *p;
        }
        qsizetype position(AccessFormPreview& preview,const Value& bookmark) const {
            const auto at=linaccess::daoBookmarkPosition(snapshot,bookmark);
            if(at<0||at>=preview.recordRows_.size()||at>=preview.rowIds_.size())throw Error(3420,"Form clone row observation unavailable");
            return at;
        }
        void begin() {
            if(editor)throw Error(3219,"Form clone already has a pending edit");
            auto& p=checkedForm();const auto bookmark=cursor->member("Bookmark",{});const auto at=position(p,bookmark);
            bool valid=false;const auto id=p.rowIds_[at].toLongLong(&valid);if(!valid)throw Error(3251,"Form clone physical row identity unavailable");
            const auto row=p.recordRows_[at];auto writer=p.makeRecordsetRowEditorAt(int(at)+1);
            // Do not publish a buffer until the physical observation and
            // complete source proof have succeeded.
            target=bookmark;identity=id;observed=row;editor=std::move(writer);adding=false;
        }
        void beginAdd(){
            if(editor)throw Error(3219,"Form clone already has a pending edit");
            auto& p=checkedForm(true);std::optional<Value> origin;
            if(!p.recordRows_.isEmpty()){
                origin=cursor->member("Bookmark",{});(void)position(p,*origin);
            } else if(!cursor->member("BOF",{}).truthy()||!cursor->member("EOF",{}).truthy())
                throw Error(3420,"Form clone empty cursor observation changed");
            auto writer=p.makeRecordsetRowAdder();
            target=origin;observed.clear();editor=std::move(writer);adding=true;
        }
        AccessFormPreview& checkedAddition() const{
            if(!editor||!adding)throw Error(3219,"No pending clone addition");
            auto& p=checkedForm(true);
            if(target){
                (void)position(p,*target);
                if(cursor->member("Bookmark",{}).bytes!=target->bytes)throw Error(3420,"Form clone addition cursor changed");
            } else if(!p.recordRows_.isEmpty()||!cursor->member("BOF",{}).truthy()||!cursor->member("EOF",{}).truthy())
                throw Error(3420,"Form clone empty source changed; CancelUpdate required");
            return p;
        }
        qsizetype checkedPosition() const {
            if(!editor||adding||!target)throw Error(3219,"No pending form clone edit");
            auto& p=checkedForm();const auto at=position(p,*target);
            if(cursor->member("Bookmark",{}).bytes!=target->bytes)throw Error(3420,"Form clone edit cursor changed");
            if(p.rowIds_[at].toLongLong()!=identity||!equalRow(p.recordRows_[at],observed))
                throw Error(3197,"Form clone's observed row changed; CancelUpdate required");
            return at;
        }
        std::shared_ptr<Object> checkedEditor() const {
            if(adding)(void)checkedAddition();else (void)checkedPosition();return editor;
        }
        std::string physicalField(std::string_view visible) const {
            auto& p=checkedForm(adding);return p.physicalFormField(text(visible)).toStdString();
        }
        void discard(){editor.reset();target.reset();observed.clear();adding=false;}
        void update(){
            if(adding) {
                auto& p=checkedAddition();const auto inserted=linaccess::updateDaoFormRowAdder(editor,p.recordsetPreviousIds(),p.layout_.dataEntry&&p.filterOn_?std::function<void(bool)>([&p](bool){p.verifyEntryFilterMembership();}):std::function<void(bool)>{});
                discard();lastModified.reset();
                if(p.layout_.dataEntry)p.dataEntryRows_.insert(inserted.rowid);
                p.rowIds_.append(QVariant::fromValue(inserted.rowid));p.recordRows_.append(inserted.values);
                {
                    const QSignalBlocker blocked(p.recordSelector_);
                    p.recordSelector_->addItem("Datensatz "+QString::number(p.recordRows_.size()));
                }
                linaccess::refreshDaoSnapshot(snapshot,p.dataColumns_,p.dataTypes_,p.recordRows_,p.rowIds_,{});
                lastModified=linaccess::daoBookmarkAt(snapshot,p.recordRows_.size()-1);
                // Even on an empty form, insertion through this independent
                // clone does not implicitly navigate the live form.
                return;
            }
            const auto at=checkedPosition();auto& p=*form;const auto bookmark=*target;
            const auto order=p.liveRecordsetPhysicalOrder();auto row=p.recordRows_[at];
            std::function<void(bool)> verify;
            if(p.layout_.dataEntry&&p.filterOn_)verify=[&p](bool){p.verifyEntryFilterMembership();};
            else if(p.directRecordsetScopeEligible()){const auto id=identity;verify=[&p,id,before=QMap<qlonglong,QVariantList>{}](bool after) mutable {p.verifyDirectRecordsetScope(after?std::optional<qlonglong>(id):std::nullopt,{},&before);};}
            const auto physical=linaccess::updateDaoFormRowEditor(editor,verify);
            for(int i=0;i<order.size();++i)if(order[i]>=0)row[order[i]]=physical[i];
            // The physical write completed: never retry because of a
            // subsequent view refresh. All cursors retain their positions.
            discard();lastModified=bookmark;
            p.recordRows_[at]=row;
            linaccess::refreshDaoSnapshot(snapshot,p.dataColumns_,p.dataTypes_,p.recordRows_,p.rowIds_,{});
            if(p.currentRecordIndex_==at+1){p.loadRecord();if(p.status_)p.status_->setText("Datensatz über DAO-Klon gespeichert.");}
        }
        void erase(){
            if(editor)throw Error(2501,"Complete or cancel the clone draft before deleting");
            auto& p=checkedForm(false,true);const auto bookmark=cursor->member("Bookmark",{});const auto at=position(p,bookmark);
            bool valid=false;const auto id=p.rowIds_[at].toLongLong(&valid);if(!valid)throw Error(3251,"Form clone physical row identity unavailable");
            const int ordinal=int(at)+1,old=p.currentRecordIndex_;
            const auto master=p.linkedRecordsetMasterPredicate();
            const auto membership=master.isEmpty()?p.entryFilterMembershipPredicate():p.queryWritePredicate_.isEmpty()?master:"("+p.queryWritePredicate_+") AND "+master;
            std::function<void(bool)> verify;
            if(p.layout_.dataEntry&&p.filterOn_)verify=[&p,id](bool after){p.verifyEntryFilterMembership(after?std::optional<qlonglong>(id):std::nullopt);};
            else if(p.directRecordsetScopeEligible())verify=[&p,id,before=QMap<qlonglong,QVariantList>{}](bool after) mutable {p.verifyDirectRecordsetScope({},after?std::optional<qlonglong>(id):std::nullopt,&before);};
            linaccess::deleteDaoFormRow(p.db_,p.physicalFormTable_,id,p.dataColumns_,p.recordRows_[at],p.rowIds_,p.recordRows_,membership,master,verify);
            if(p.layout_.dataEntry)p.dataEntryRows_.remove(id);
            p.recordRows_.removeAt(at);p.rowIds_.removeAt(at);
            p.formRecordsetNoMatch_.reset();
            if(old==ordinal){p.formRecordsetDeletedOrdinal_=ordinal;p.currentRecordIndex_=-1;}
            else if(old>ordinal)p.currentRecordIndex_=old-1;
            {
                const QSignalBlocker blocked(p.recordSelector_);
                p.recordSelector_->removeItem(ordinal);
                for(int i=ordinal;i<p.recordSelector_->count();++i)p.recordSelector_->setItemText(i,"Datensatz "+QString::number(i));
                p.recordSelector_->setCurrentIndex(p.currentRecordIndex_);
            }
            linaccess::refreshDaoSnapshot(snapshot,p.dataColumns_,p.dataTypes_,p.recordRows_,p.rowIds_,{});
            if(old==ordinal){p.loadRecord();if(p.status_)p.status_->setText("Datensatz gelöscht. Wählen Sie einen anderen Datensatz.");}
        }
        bool updatable() const {
            auto* p=form.data();return p&&!p->closed_&&!p->closing_&&!p->openCancelled_&&p->recordsetSnapshot()==snapshot&&eligible(*p);
        }
    };
    class Field final : public Object {
        std::shared_ptr<State> state_;
        std::shared_ptr<Object> field_;
        std::string name() const { return field_->member("Name",{}).asText(); }
    public:
        Field(std::shared_ptr<State> state,std::shared_ptr<Object> field):state_(std::move(state)),field_(std::move(field)){}
        std::string_view className() const override{return "Field";}
        bool isNativeType(std::string_view type) const override{return field_->isNativeType(type);}
        bool hasScalarDefault() const override{return true;}
        Value scalarValue() override{return member("Value",{});}
        std::optional<linaccess::VbaArgumentSignature> argumentSignature(std::string_view method) const override{return field_->argumentSignature(method);}
        Value member(std::string_view key,const std::vector<Value>& args) override {
            const auto k=text(key).toCaseFolded();
            if(state_->editor&&(k=="value"||k=="fieldsize"||k=="getchunk"||k=="appendchunk"||k=="dataupdatable")){
                auto writer=state_->checkedEditor();const auto field=state_->physicalField(name());
                if(k=="dataupdatable"){if(!args.empty())throw Error(450,"DataUpdatable takes no arguments");return Value::logical(linaccess::daoFormRowEditorFieldWritable(writer,text(field)));}
                auto scalars=args;
                if(k=="getchunk"||k=="appendchunk")for(auto& scalar:scalars)scalar=linaccess::scalarVbaValue(scalar);
                if(state_->checkedEditor()!=writer||state_->physicalField(name())!=field)throw Error(3420,"Form clone edit changed during field operation");
                return writer->member("Fields",{Value::string(field)}).object->member(key,scalars);
            }
            if(k=="dataupdatable") {
                if(!args.empty())throw Error(450,"DataUpdatable takes no arguments");
                if(state_->updatable()&&!state_->form->linkedSubform_&&!state_->form->layout_.dataEntry&&
                   !state_->cursor->member("BOF",{}).truthy()&&!state_->cursor->member("EOF",{}).truthy()) {
                    auto& p=*state_->form;const auto bookmark=state_->cursor->member("Bookmark",{});
                    return Value::logical(provenFieldWritableAt(p,state_->position(p,bookmark)+1,text(name())));
                }
            }
            return field_->member(key,args);
        }
        void assign(std::string_view key,const Value& value) override{
            if(text(key).compare("Value",Qt::CaseInsensitive)!=0||!state_->editor){field_->assign(key,value);return;}
            auto writer=state_->checkedEditor();const auto field=state_->physicalField(name());
            if(!linaccess::daoFormRowEditorFieldWritable(writer,text(field)))throw Error(3164,"Form clone field is not editable");
            const auto scalar=linaccess::scalarVbaValue(value);
            if(state_->checkedEditor()!=writer)throw Error(3420,"Form clone edit changed during assignment");
            writer->member("Fields",{Value::string(field)}).object->assign("Value",scalar);
        }
        void assignDefaultMember(const std::vector<Value>& args,const Value& value) override{
            if(!args.empty())throw Error(450,"DAO Field assignment takes no indices");assign("Value",value);
        }
    };
    class Fields final : public Object {
        std::shared_ptr<State> state_;
        std::shared_ptr<Object> fields_;
    public:
        Fields(std::shared_ptr<State> state,std::shared_ptr<Object> fields):state_(std::move(state)),fields_(std::move(fields)){}
        std::string_view className() const override{return "Fields";}
        bool isNativeType(std::string_view type) const override{return fields_->isNativeType(type);}
        std::optional<linaccess::VbaArgumentSignature> argumentSignature(std::string_view method) const override{return fields_->argumentSignature(method);}
        Value member(std::string_view key,const std::vector<Value>& args) override{
            auto result=fields_->member(key,args);
            if(text(key).compare("Item",Qt::CaseInsensitive)==0&&result.object)return Value::reference(std::make_shared<Field>(state_,result.object));
            return result;
        }
        Value item(std::string_view name) override{return member("Item",{Value::string(std::string(name))});}
        std::shared_ptr<void> enumerationGuard() override{return fields_->enumerationGuard();}
        std::vector<Value> enumerate() override{
            auto result=fields_->enumerate();for(auto& field:result)if(field.object)field=Value::reference(std::make_shared<Field>(state_,field.object));return result;
        }
    };
    std::shared_ptr<State> state_;
public:
    static bool eligible(const AccessFormPreview& p){
        return p.layout_.kind==linaccess::AccessDocumentKind::Form&&p.layout_.allowEdits&&p.directTable_&&p.dataSourceAvailable_&&
            (!p.layout_.dataEntry||p.dataEntryRecordsetSourceEligible())&&(!p.linkedSubform_||(p.linkedSubform_->editExisting&&p.linkedValue_))&&p.subforms_.isEmpty()&&p.subformErrors_.isEmpty()&&
            (p.layout_.nativeQueryUpdateOnly||p.layout_.dataEntry||(!p.filterOn_&&!p.orderByOn_)||p.directRecordsetScopeEligible())&&!p.dataTruncated_&&!p.physicalFormTable_.isEmpty()&&!p.db_.primaryIndex(p.physicalFormTable_).isEmpty();
    }
    static bool provenFieldWritableAt(AccessFormPreview& p,int position,const QString& visible) {
        // Use the ordinary independently verified row writer only as a
        // capability witness. No Update, AddNew or cursor movement occurs.
        if(!eligible(p)||p.linkedSubform_||p.layout_.dataEntry||position<1||position>p.recordRows_.size())return false;
        p.checkPhysicalRecordSource();
        const auto proof=p.makeRecordsetRowEditorAt(position);
        return linaccess::daoFormRowEditorFieldWritable(proof,p.physicalFormField(visible));
    }
    PreviewWritableCloneObject(QPointer<AccessFormPreview> form,std::shared_ptr<Object> snapshot,std::shared_ptr<Object> cursor)
        :state_(std::make_shared<State>()){state_->form=form;state_->snapshot=std::move(snapshot);state_->cursor=std::move(cursor);}
    std::string_view className() const override{return "Recordset";}
    bool isNativeType(std::string_view type) const override{return state_->cursor->isNativeType(type);}
    std::optional<linaccess::VbaArgumentSignature> argumentSignature(std::string_view method) const override{return state_->cursor->argumentSignature(method);}
    std::optional<linaccess::VbaArgumentSignature> defaultArgumentSignature() const override{return state_->cursor->defaultArgumentSignature();}
    Value member(std::string_view key,const std::vector<Value>& args) override {
        const auto k=text(key).toCaseFolded();
        if(k=="fields") {
            if(args.empty()||(args.size()==1&&args[0].kind==Value::Kind::Missing))
                return Value::reference(std::make_shared<Fields>(state_,state_->cursor->member("Fields",{}).object));
            auto field=state_->cursor->member("Fields",args);
            return Value::reference(std::make_shared<Field>(state_,field.object));
        }
        if(k=="edit"||k=="addnew"||k=="delete"||k=="update"||k=="cancelupdate"||k=="editmode"||k=="lastmodified"||k=="updatable"||k=="close"||k=="clone") {
            if(!args.empty())throw Error(450,"Form clone operation takes no arguments");
            if(k=="edit"){state_->begin();return {};}
            if(k=="addnew"){state_->beginAdd();return {};}
            if(k=="delete"){state_->erase();return {};}
            if(k=="update"){state_->update();return {};}
            if(k=="cancelupdate"&&state_->editor){state_->discard();return {};}
            if(k=="editmode"&&state_->editor)return Value::integer(state_->adding?2:1);
            if(k=="lastmodified"&&state_->lastModified){(void)state_->cursor->member("EditMode",{});(void)linaccess::daoBookmarkPosition(state_->cursor,*state_->lastModified);return *state_->lastModified;}
            if(k=="updatable"){const auto native=state_->cursor->member(key,args);return state_->updatable()?Value::logical(true):native;}
            if(k=="close"){state_->discard();return state_->cursor->member(key,args);}
            if(k=="clone"){
                if(state_->editor)throw Error(2501,"Complete or cancel the clone draft before cloning");
                return Value::reference(std::make_shared<PreviewWritableCloneObject>(state_->form,state_->snapshot,state_->cursor->member(key,args).object));
            }
        }
        if(state_->editor&&(k.startsWith("move")||k.startsWith("find")||k=="seek"||k=="requery"||k=="getrows"||k=="delete"||k=="addnew"))
            throw Error(2501,"Complete or cancel the clone draft before changing its cursor");
        return state_->cursor->member(key,args);
    }
    Value defaultMember(const std::vector<Value>& args,bool reference) override{
        if(args.size()!=1)throw Error(450,"Recordset requires one field index");
        auto field=member("Fields",args);return reference?field:field.object->scalarValue();
    }
    Value item(std::string_view name) override{return defaultMember({Value::string(std::string(name))},false);}
    Value objectItem(std::string_view name) override{return defaultMember({Value::string(std::string(name))},true);}
    void assignDefaultMember(const std::vector<Value>& args,const Value& value) override{
        if(args.size()!=1)throw Error(450,"Recordset field assignment requires one index");
        member("Fields",args).object->assign("Value",value);
    }
    void assignItem(std::string_view name,const Value& value) override{assignDefaultMember({Value::string(std::string(name))},value);}
    void assignIndexedMember(std::string_view key,const std::vector<Value>& args,const Value& value) override{
        if(text(key).compare("Fields",Qt::CaseInsensitive)!=0)throw Error(438,"Unsupported indexed clone assignment");
        assignDefaultMember(args,value);
    }
    void assign(std::string_view key,const Value& value) override{
        if(state_->editor)throw Error(2501,"Complete or cancel the clone draft before changing its cursor");
        state_->cursor->assign(key,value);
    }
};

class PreviewRecordsetObject final : public linaccess::VbaObject, private PreviewObjectBase {
    static void requireSnapshot(AccessFormPreview& preview,const std::shared_ptr<linaccess::VbaObject>& snapshot) {
        if(preview.recordsetSnapshot()!=snapshot) throw linaccess::VbaRuntimeError(3420,"Form recordset field source was replaced");
    }
    static void positionSnapshot(AccessFormPreview& preview,const std::shared_ptr<linaccess::VbaObject>& snapshot) {
        requireSnapshot(preview,snapshot);
        if(preview.formRecordsetDeletedOrdinal_)throw linaccess::VbaRuntimeError(3167,"Current form Recordset row was deleted");
        if(preview.currentRecordIndex_<1) throw linaccess::VbaRuntimeError(3021,"Form recordset has no current stored record");
        snapshot->assign("Bookmark",linaccess::daoBookmarkAt(snapshot,preview.currentRecordIndex_-1));
    }
    class LiveMetadata final : public linaccess::VbaObject,private PreviewObjectBase {
        std::shared_ptr<linaccess::VbaObject> snapshot_,metadata_;
    public:
        LiveMetadata(AccessFormPreview& preview,std::shared_ptr<linaccess::VbaObject> snapshot,std::shared_ptr<linaccess::VbaObject> metadata)
            :PreviewObjectBase(preview),snapshot_(std::move(snapshot)),metadata_(std::move(metadata)) {}
        std::string_view className() const override{return metadata_->className();}
        bool isNativeType(std::string_view type) const override{return metadata_->isNativeType(type);}
        bool hasScalarDefault() const override{return metadata_->hasScalarDefault();}
        std::optional<linaccess::VbaArgumentSignature> argumentSignature(std::string_view name) const override{return metadata_->argumentSignature(name);}
        linaccess::VbaValue scalarValue() override {requireSnapshot(checked(),snapshot_);auto value=metadata_->scalarValue();requireSnapshot(checked(),snapshot_);return value;}
        linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
            requireSnapshot(checked(),snapshot_);const auto key=text(name).toCaseFolded();
            if(key=="append"||key=="delete")throw linaccess::VbaRuntimeError(383,"Form field properties are read-only");
            auto value=metadata_->member(name,args);requireSnapshot(checked(),snapshot_);
            if(value.kind==linaccess::VbaValue::Kind::Object&&value.object)return linaccess::VbaValue::reference(std::make_shared<LiveMetadata>(checked(),snapshot_,value.object));
            return value;
        }
        linaccess::VbaValue item(std::string_view name) override{return member("Item",{linaccess::VbaValue::string(std::string(name))});}
        void assign(std::string_view,const linaccess::VbaValue&) override{requireSnapshot(checked(),snapshot_);throw linaccess::VbaRuntimeError(383,"Form field properties are read-only");}
        void assignDefaultMember(const std::vector<linaccess::VbaValue>&,const linaccess::VbaValue& value) override{assign("Value",value);}
        void assignIndexedMember(std::string_view,const std::vector<linaccess::VbaValue>&,const linaccess::VbaValue& value) override{assign("Value",value);}
        std::vector<linaccess::VbaValue> enumerate() override{requireSnapshot(checked(),snapshot_);throw linaccess::VbaRuntimeError(3251,"Complete Field.Properties enumeration is not implemented");}
    };
    class LiveField final : public linaccess::VbaObject,private PreviewObjectBase {
        std::shared_ptr<linaccess::VbaObject> snapshot_,field_;
    public:
        LiveField(AccessFormPreview& preview,std::shared_ptr<linaccess::VbaObject> snapshot,std::shared_ptr<linaccess::VbaObject> field)
            :PreviewObjectBase(preview),snapshot_(std::move(snapshot)),field_(std::move(field)) {}
        std::string_view className() const override {return "Field";}
        bool isNativeType(std::string_view name) const override {return name=="dao.field";}
        bool hasScalarDefault() const override {return true;}
        linaccess::VbaValue scalarValue() override {return member("Value",{});}
        std::optional<linaccess::VbaArgumentSignature> argumentSignature(std::string_view name) const override {
            return field_->argumentSignature(name);
        }
        linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& arguments) override {
            auto& preview=checked();requireSnapshot(preview,snapshot_);
            const auto key=text(name).toCaseFolded();
            auto scalars=arguments;
            if(key=="properties") {
                const auto properties=field_->member(name,arguments);
                requireSnapshot(checked(),snapshot_);
                if(properties.kind!=linaccess::VbaValue::Kind::Object||!properties.object)throw linaccess::VbaRuntimeError(3251,"Field properties unavailable");
                return linaccess::VbaValue::reference(std::make_shared<LiveMetadata>(checked(),snapshot_,properties.object));
            }
            if(key=="appendchunk") {
                if(scalars.size()!=1)throw linaccess::VbaRuntimeError(450,"AppendChunk requires Val");
                if(!preview.formRecordsetEditor_)throw linaccess::VbaRuntimeError(3251,"Form Recordset.Edit or AddNew required before AppendChunk");
                auto editor=preview.checkedLiveRecordsetEditor();const auto field=preview.physicalFormField(text(field_->member("Name",{}).asText())).toStdString();
                if(!linaccess::daoFormRowEditorFieldWritable(editor,text(field)))throw linaccess::VbaRuntimeError(3164,"Form Recordset field is not editable");
                const auto scalar=linaccess::scalarVbaValue(scalars[0]);auto& current=checked();requireSnapshot(current,snapshot_);
                if(current.checkedLiveRecordsetEditor()!=editor)throw linaccess::VbaRuntimeError(3420,"Form Recordset edit changed during AppendChunk");
                return editor->member("Fields",{linaccess::VbaValue::string(field)}).object->member("AppendChunk",{scalar});
            }
            if(key=="getchunk") {
                if(scalars.size()!=2) throw linaccess::VbaRuntimeError(450,"GetChunk requires Offset and Bytes");
                for(auto& argument:scalars) argument=linaccess::scalarVbaValue(argument);
            } else if(!arguments.empty()) throw linaccess::VbaRuntimeError(450,"Field property takes no arguments");
            requireSnapshot(checked(),snapshot_);
            if(preview.formRecordsetEditor_ && (key=="value" || key=="fieldsize" || key=="getchunk" || key=="dataupdatable")) {
                auto editor=preview.checkedLiveRecordsetEditor();const auto name=preview.physicalFormField(text(field_->member("Name",{}).asText())).toStdString();
                if(key=="dataupdatable")return linaccess::VbaValue::logical(linaccess::daoFormRowEditorFieldWritable(editor,text(name)));
                return editor->member("Fields",{linaccess::VbaValue::string(name)}).object->member(key.toStdString(),scalars);
            }
            if(key=="dataupdatable") {
                if(preview.formRecordsetDeletedOrdinal_)return linaccess::VbaValue::logical(false);
                return linaccess::VbaValue::logical(PreviewWritableCloneObject::provenFieldWritableAt(
                    preview,preview.currentRecordIndex_,text(field_->member("Name",{}).asText())));
            }
            if(key=="value" || key=="fieldsize" || key=="getchunk") positionSnapshot(checked(),snapshot_);
            else if(key!="name" && key!="type" && key!="size" && key!="ordinalposition" && key!="attributes" && key!="dataupdatable" &&
                    key!="sourcefield" && key!="sourcetable" && key!="defaultvalue" && key!="required" && key!="allowzerolength" &&
                    key!="validationrule" && key!="validationtext")
                throw linaccess::VbaRuntimeError(3251,"Direct form recordset field operation unsupported");
            return field_->member(name,scalars);
        }
        void assign(std::string_view name,const linaccess::VbaValue& value) override {
            auto& preview=checked();requireSnapshot(preview,snapshot_);
            if(text(name).compare("Value",Qt::CaseInsensitive)!=0)throw linaccess::VbaRuntimeError(383,"Direct form recordset field metadata is read-only");
            if(!preview.formRecordsetEditor_)throw linaccess::VbaRuntimeError(3251,"Form Recordset.Edit required before field assignment");
            auto editor=preview.checkedLiveRecordsetEditor();const auto field=preview.physicalFormField(text(field_->member("Name",{}).asText())).toStdString();
            if(!linaccess::daoFormRowEditorFieldWritable(editor,text(field)))throw linaccess::VbaRuntimeError(3164,"Form Recordset field is not editable");
            const auto scalar=linaccess::scalarVbaValue(value);auto& current=checked();requireSnapshot(current,snapshot_);
            if(current.checkedLiveRecordsetEditor()!=editor)throw linaccess::VbaRuntimeError(3420,"Form Recordset edit changed during assignment");
            editor->member("Fields",{linaccess::VbaValue::string(field)}).object->assign("Value",scalar);
        }
        void assignDefaultMember(const std::vector<linaccess::VbaValue>& args,const linaccess::VbaValue& value) override {
            if(!args.empty()) throw linaccess::VbaRuntimeError(450,"Field default assignment takes no indices");assign("Value",value);
        }
    };
    class LiveFields final : public linaccess::VbaObject,private PreviewObjectBase {
        std::shared_ptr<linaccess::VbaObject> snapshot_;
    public:
        LiveFields(AccessFormPreview& preview,std::shared_ptr<linaccess::VbaObject> snapshot):PreviewObjectBase(preview),snapshot_(std::move(snapshot)) {}
        std::string_view className() const override {return "Fields";}
        bool isNativeType(std::string_view name) const override {return name=="dao.fields";}
        std::optional<linaccess::VbaArgumentSignature> argumentSignature(std::string_view name) const override {
            if(text(name).compare("Item",Qt::CaseInsensitive)==0) return linaccess::VbaArgumentSignature{{"Index"},1};return {};
        }
        linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
            auto& preview=checked();requireSnapshot(preview,snapshot_);const auto key=text(name).toCaseFolded();
            if(key=="count") return snapshot_->member("Fields",{}).object->member(name,args);
            if(key!="item") throw linaccess::VbaRuntimeError(3251,"Direct form recordset Fields operation unsupported");
            if(args.size()!=1) throw linaccess::VbaRuntimeError(450,"Fields.Item requires one index");
            auto field=snapshot_->member("Fields",args).object;
            requireSnapshot(checked(),snapshot_);
            return linaccess::VbaValue::reference(std::make_shared<LiveField>(checked(),snapshot_,std::move(field)));
        }
        linaccess::VbaValue item(std::string_view name) override {return member("Item",{linaccess::VbaValue::string(std::string(name))});}
        std::vector<linaccess::VbaValue> enumerate() override {
            auto& preview=checked();requireSnapshot(preview,snapshot_);std::vector<linaccess::VbaValue> fields;
            for(auto& field:snapshot_->member("Fields",{}).object->enumerate())
                fields.push_back(linaccess::VbaValue::reference(std::make_shared<LiveField>(preview,snapshot_,field.object)));
            return fields;
        }
    };
public:
    std::string_view className() const override { return "Recordset"; }
    explicit PreviewRecordsetObject(AccessFormPreview& preview) : PreviewObjectBase(preview) {}
    bool isNativeType(std::string_view type) const override { return type=="dao.recordset"; }
    std::optional<linaccess::VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        const auto key=text(name).toCaseFolded();
        if(key=="fields") return linaccess::VbaArgumentSignature{{"Index"},0};
        if(key=="findfirst"||key=="findlast"||key=="findnext"||key=="findprevious")return linaccess::VbaArgumentSignature{{"Criteria"},1};
        if(key=="move")return linaccess::VbaArgumentSignature{{"Rows","StartBookmark"},1};
        return {};
    }
    linaccess::VbaValue defaultMember(const std::vector<linaccess::VbaValue>& args,bool reference) override {
        if(args.size()!=1) throw linaccess::VbaRuntimeError(450,"Recordset default field requires one index");
        auto field=member("Fields",args);return reference ? field : field.object->scalarValue();
    }
    void assignDefaultMember(const std::vector<linaccess::VbaValue>& args,const linaccess::VbaValue& value) override {
        if(args.size()!=1)throw linaccess::VbaRuntimeError(450,"Recordset requires one field index");
        member("Fields",args).object->assign("Value",value);
    }
    void assignItem(std::string_view name,const linaccess::VbaValue& value) override {assignDefaultMember({linaccess::VbaValue::string(std::string(name))},value);}
    void assignIndexedMember(std::string_view name,const std::vector<linaccess::VbaValue>& args,const linaccess::VbaValue& value) override {
        if(text(name).compare("Fields",Qt::CaseInsensitive)!=0)throw linaccess::VbaRuntimeError(438,"Unsupported indexed Form Recordset assignment");
        assignDefaultMember(args,value);
    }
    linaccess::VbaValue item(std::string_view name) override {return member("Fields",{linaccess::VbaValue::string(std::string(name))}).object->scalarValue();}
    linaccess::VbaValue objectItem(std::string_view name) override {return member("Fields",{linaccess::VbaValue::string(std::string(name))});}
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& arguments) override {
        auto& preview=checked(); const auto key=text(name).toCaseFolded();
        auto snapshot=preview.recordsetSnapshot();
        if(key=="fields") {
            auto collection=std::make_shared<LiveFields>(preview,snapshot);
            return arguments.empty() || (arguments.size()==1 && arguments[0].kind==linaccess::VbaValue::Kind::Missing) ? linaccess::VbaValue::reference(collection) : collection->member("Item",arguments);
        }
        if(key=="edit" || key=="addnew" || key=="delete" || key=="update" || key=="cancelupdate" || key=="editmode" || key=="lastmodified") {
            if(!arguments.empty())throw linaccess::VbaRuntimeError(450,"Live Recordset edit operation takes no arguments");
            if(key=="editmode")return linaccess::VbaValue::integer(preview.formRecordsetEditor_?(preview.formRecordsetAdding_?2:1):0);
            if(key=="lastmodified") {
                if(!preview.formRecordsetLastModified_||preview.formRecordsetLastModifiedSnapshot_.lock()!=snapshot)
                    throw linaccess::VbaRuntimeError(3021,"No current live Recordset modification bookmark");
                (void)linaccess::daoBookmarkPosition(snapshot,*preview.formRecordsetLastModified_);
                return *preview.formRecordsetLastModified_;
            }
            if(key=="edit")preview.beginLiveRecordsetEdit();
            else if(key=="addnew")preview.beginLiveRecordsetAdd();
            else if(key=="delete")preview.deleteLiveRecordsetCurrent();
            else if(key=="update")preview.updateLiveRecordsetEdit();
            else preview.cancelLiveRecordsetEdit();
            return {};
        }
        if(key=="clone") {
            // DAO Clone is another cursor over the same proven source, not
            // an extra read-only result. Reuse precisely the existing form
            // RecordsetClone write eligibility and independent edit buffer.
            auto clone=snapshot->member(name,arguments);
            if(PreviewWritableCloneObject::eligible(preview))
                return linaccess::VbaValue::reference(std::make_shared<PreviewWritableCloneObject>(&preview,snapshot,clone.object));
            return clone;
        }
        if(key=="updatable") {
            if(!arguments.empty())throw linaccess::VbaRuntimeError(450,"Recordset.Updatable takes no arguments");
            if(preview.layout_.recordsetType==2)return linaccess::VbaValue::logical(false);
            // Do not infer the original DAO permission from a UI AllowEdits
            // flag alone. In this bounded lane, prove an actual existing-row
            // writer and at least one writable physical field. The temporary
            // independent buffer is never updated and does not change the
            // live edit mode, record position or draft.
            if(!PreviewWritableCloneObject::eligible(preview)||preview.linkedSubform_||preview.layout_.dataEntry||
               preview.currentRecordIndex_<1||preview.formRecordsetDeletedOrdinal_)
                throw linaccess::VbaRuntimeError(3251,"Form Recordset.Updatable is not proven in this context");
            preview.checkPhysicalRecordSource();
            const auto proof=preview.makeRecordsetRowEditorAt(preview.currentRecordIndex_);
            for(const auto& visible:preview.dataColumns_)
                if(linaccess::daoFormRowEditorFieldWritable(proof,preview.physicalFormField(visible)))
                    return linaccess::VbaValue::logical(true);
            // A native protected key is not enough to establish that every
            // original Access field is read-only.
            throw linaccess::VbaRuntimeError(3251,"No writable form Recordset field was proven");
        }
        if (key=="recordcount" || key=="bookmarkable" || key=="type") return snapshot->member(name,arguments);
        if (key=="bookmark") {
            if (!arguments.empty()) throw linaccess::VbaRuntimeError(450,"Unexpected bookmark arguments");
            if(preview.formRecordsetDeletedOrdinal_)throw linaccess::VbaRuntimeError(3167,"Current form Recordset row was deleted");
            return linaccess::daoBookmarkAt(snapshot,preview.currentRecordIndex_-1);
        }
        if(key=="nomatch" || key=="bof" || key=="eof" || key=="absoluteposition") {
            if(!arguments.empty())throw linaccess::VbaRuntimeError(450,"Recordset property takes no arguments");
            if(key=="nomatch")return linaccess::VbaValue::logical(preview.formRecordsetNoMatch_.lock()==snapshot);
            if(preview.formRecordsetDeletedOrdinal_) {
                if(key=="absoluteposition")throw linaccess::VbaRuntimeError(3167,"Current form Recordset row was deleted");
                return linaccess::VbaValue::logical(false); // DAO Delete itself does not move BOF/EOF.
            }
            if(preview.currentRecordIndex_<1) {
                if(key!="absoluteposition" && preview.recordRows_.isEmpty())return linaccess::VbaValue::logical(true);
                throw linaccess::VbaRuntimeError(3021,"Form recordset has no current stored record");
            }
            return key=="absoluteposition" ? linaccess::VbaValue::longInteger(preview.currentRecordIndex_-1) : linaccess::VbaValue::logical(false);
        }
        const bool find=key=="findfirst"||key=="findlast"||key=="findnext"||key=="findprevious";
        const bool move=key=="movefirst"||key=="movelast"||key=="movenext"||key=="moveprevious"||key=="move";
        if(find||move) {
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form)throw linaccess::VbaRuntimeError(438,"Form recordset navigation requires a form");
            if(preview.formRecordsetEditor_)throw linaccess::VbaRuntimeError(2501,"Complete or cancel the live DAO buffer before moving");
            const auto origin=preview.currentRecordIndex_;
            const auto deleted=preview.formRecordsetDeletedOrdinal_;
            auto args=arguments;
            const auto moveFromDeleted=[&](qlonglong distance) {
                auto& current=checked();requireSnapshot(current,snapshot);
                if(current.formRecordsetDeletedOrdinal_!=deleted||current.currentRecordIndex_!=origin)
                    throw linaccess::VbaRuntimeError(2501,"Form position changed while evaluating deleted-row movement");
                if(distance==0)throw linaccess::VbaRuntimeError(3167,"Current form Recordset row was deleted");
                const qlonglong target=static_cast<qlonglong>(*deleted)+distance-(distance>0?1:0);
                if(target<1||target>current.recordRows_.size())throw linaccess::VbaRuntimeError(2105,"Cannot navigate form beyond its stored records");
                current.selectStoredBookmark(linaccess::daoBookmarkAt(snapshot,target-1));
            };
            if(find) {
                if(args.size()!=1)throw linaccess::VbaRuntimeError(450,"Find requires one criterion");
                if(origin<1 && (key=="findnext"||key=="findprevious"))throw linaccess::VbaRuntimeError(deleted?3167:3021,"Form recordset has no current stored record");
            } else if(key=="move") {
                if(args.empty()||args.size()>2||args[0].kind==linaccess::VbaValue::Kind::Missing)throw linaccess::VbaRuntimeError(450,"Move requires Rows and optional StartBookmark");
                const auto scalar=linaccess::scalarVbaValue(args[0]);if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null movement");
                const auto distance=linaccess::sqlFieldValue(scalar,"INTEGER4").toLongLong();
                const bool start=args.size()==2&&args[1].kind!=linaccess::VbaValue::Kind::Missing;
                if(!start&&deleted){moveFromDeleted(distance);return {};}
                if(!start && distance==0) {
                    auto& current=checked();requireSnapshot(current,snapshot);
                    if(current.currentRecordIndex_!=origin)throw linaccess::VbaRuntimeError(2501,"Form position changed while evaluating recordset refresh");
                    if(origin<1)throw linaccess::VbaRuntimeError(3021,"Form recordset has no current stored record");
                    current.refreshExistingRecords(true);current.formRecordsetNoMatch_.reset();return {};
                }
                if(!start && origin<1)throw linaccess::VbaRuntimeError(3021,"Form recordset has no current stored record");
                args[0]=linaccess::VbaValue::longInteger(static_cast<std::int32_t>(distance));
            } else {
                if(!args.empty())throw linaccess::VbaRuntimeError(450,"Move method takes no arguments");
                if(deleted&&(key=="movenext"||key=="moveprevious")){moveFromDeleted(key=="movenext"?1:-1);return {};}
                if(origin<1 && (key=="movenext"||key=="moveprevious"))throw linaccess::VbaRuntimeError(3021,"Form recordset has no current stored record");
            }
            // Do not move the shared live snapshot while searching. A clone's
            // bookmark is the proof of the selected existing record.
            auto clone=snapshot->member("Clone",{}).object;
            if(origin>0)clone->assign("Bookmark",linaccess::daoBookmarkAt(snapshot,origin-1));
            clone->member(name,args);
            auto& current=checked();requireSnapshot(current,snapshot);
            if(current.currentRecordIndex_!=origin)throw linaccess::VbaRuntimeError(2501,"Form position changed while evaluating recordset navigation");
            if(find && clone->member("NoMatch",{}).truthy()) {
                current.formRecordsetNoMatch_=snapshot;return {};
            }
            if(clone->member("BOF",{}).truthy()||clone->member("EOF",{}).truthy())
                throw linaccess::VbaRuntimeError(2105,"Cannot navigate form beyond its stored records");
            const auto bookmark=clone->member("Bookmark",{});
            if(origin>0&&linaccess::daoBookmarkAt(snapshot,origin-1).bytes==bookmark.bytes)current.formRecordsetNoMatch_.reset();
            current.selectStoredBookmark(bookmark);
            return {};
        }
        throw linaccess::VbaRuntimeError(3251,"Direct form recordset member unsupported");
    }
    void assign(std::string_view name,const linaccess::VbaValue& value) override {
        auto& preview=checked();const auto key=text(name).toCaseFolded();
        if(key=="lastmodified" || key=="editmode" || key=="type" || key=="updatable")throw linaccess::VbaRuntimeError(383,"Form Recordset property is read-only");
        if(key=="bookmark" || key=="absoluteposition") {
            if(preview.formRecordsetEditor_)throw linaccess::VbaRuntimeError(2501,"Complete or cancel the live DAO buffer before moving");
            auto snapshot=preview.recordsetSnapshot();const auto origin=preview.currentRecordIndex_;
            auto bookmark=linaccess::scalarVbaValue(value);
            auto& current=checked();requireSnapshot(current,snapshot);
            if(current.currentRecordIndex_!=origin)throw linaccess::VbaRuntimeError(2501,"Form position changed while evaluating recordset navigation");
            if(key=="absoluteposition") {
                if(bookmark.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null position");
                const auto position=linaccess::sqlFieldValue(bookmark,"INTEGER4").toLongLong();
                bookmark=linaccess::daoBookmarkAt(snapshot,position);
            }
            const auto target=linaccess::daoBookmarkPosition(snapshot,bookmark)+1;
            if(target==origin)current.formRecordsetNoMatch_.reset();
            current.selectStoredBookmark(bookmark);return;
        }
        throw linaccess::VbaRuntimeError(3251,"Direct form recordset mutation unsupported");
    }
};
class PreviewSectionObject final : public linaccess::VbaObject, private PreviewObjectBase {
public:
    PreviewSectionObject(AccessFormPreview& preview,QString section)
        : PreviewObjectBase(preview),section_(std::move(section)) {}
    std::string_view className() const override { return "Section"; }
    bool isNativeType(std::string_view type) const override { return type=="access.section"; }
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        auto& preview=checked(); const auto key=text(name).toCaseFolded();
        if(!args.empty()) throw linaccess::VbaRuntimeError(450,"Section property takes no arguments");
        if(key=="parent") return linaccess::VbaValue::reference(makePreviewFormObject(preview));
        if(key=="name") {
            if(!preview.layout_.sectionNames.contains(section_)) throw linaccess::VbaRuntimeError(3251,"Section name metadata unavailable");
            return linaccess::VbaValue::string(bytes(preview.layout_.sectionNames.value(section_)));
        }
        if(key=="backcolor") {
            if(preview.layout_.sectionBackColors.contains(section_))
                return linaccess::VbaValue::longInteger(preview.layout_.sectionBackColors.value(section_));
            const auto* canvas=preview.findChild<QWidget*>("access-form-canvas");
            if(!canvas) throw linaccess::VbaRuntimeError(91,"Section canvas unavailable");
            const auto color=canvas->palette().color(QPalette::Window);
            return linaccess::VbaValue::longInteger(color.red() | (color.green()<<8) | (color.blue()<<16));
        }
        if(key=="height") {
            const int height=preview.layout_.sectionHeights.value(section_);
            if(height>32767) throw linaccess::VbaRuntimeError(6,"Section Height Integer overflow");
            return linaccess::VbaValue::integer(height);
        }
        if(key=="visible"||key=="displaywhen") {
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Report&&!preview.canRenderContinuousForm())
                throw linaccess::VbaRuntimeError(3251,"Section visibility requires a report or supported continuous form");
            return key=="visible"?linaccess::VbaValue::logical(preview.layout_.sectionVisible.value(section_,true)):linaccess::VbaValue::byte(preview.layout_.sectionDisplayWhen.value(section_));
        }
        if(key=="canshrink")return linaccess::VbaValue::logical(preview.layout_.sectionCanShrink.value(section_));
        if(key=="keeptogether")return linaccess::VbaValue::logical(preview.layout_.sectionKeepTogether.value(section_));
        if(key=="cangrow") {
            bool enabled=preview.layout_.sectionCanGrow.value(section_);
            if(!preview.layout_.sectionCanGrow.contains(section_))
                for(const auto& control:preview.layout_.controls) if(control.section==section_ && control.canGrow) enabled=true;
            return linaccess::VbaValue::logical(enabled);
        }
        if(key=="repeatsection") return linaccess::VbaValue::logical(groupHeader(preview).repeatHeader);
        if(key=="forcenewpage") {
            return linaccess::VbaValue::byte(forceNewPage(preview));
        }
        throw linaccess::VbaRuntimeError(438,"Section property unsupported");
    }
    void assign(std::string_view name,const linaccess::VbaValue& value) override {
        auto& preview=checked();
        const auto key=text(name).toCaseFolded();
        if(key=="height") {
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null Section Height");
            checked().setSingleFormExtent(section_,static_cast<int>(linaccess::coerceVbaModuleValue(scalar,"integer").number));return;
        }
        if(key!="forcenewpage" && key!="backcolor" && key!="repeatsection" && key!="visible" && key!="displaywhen") throw linaccess::VbaRuntimeError(3251,"Section mutation unsupported");
        if(preview.reportAggregateCaching_) throw linaccess::VbaRuntimeError(3251,"Section mutation during rendering unsupported");
        const auto scalar=linaccess::scalarVbaValue(value);
        if(key=="visible"||key=="displaywhen") {
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Report&&
               (!(section_=="FormHeader"||section_=="FormFooter")||!preview.canRenderContinuousForm()))
                throw linaccess::VbaRuntimeError(3251,"Section visibility mutation requires a report or a static continuous-form band");
            if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null section visibility");
            const auto visible=key=="visible"?linaccess::coerceVbaModuleValue(scalar,"boolean").boolean:preview.layout_.sectionVisible.value(section_,true);
            const int display=key=="displaywhen"?linaccess::sqlFieldValue(scalar,"INTEGER1").toInt():preview.layout_.sectionDisplayWhen.value(section_);
            if(display>2)throw linaccess::VbaRuntimeError(5,"DisplayWhen setting out of range");
            if(preview.layout_.kind==linaccess::AccessDocumentKind::Form) {
                if(key=="visible")preview.layout_.sectionVisible.insert(section_,visible);
                else preview.layout_.sectionDisplayWhen.insert(section_,display);
                preview.refreshContinuousForm();return;
            }
            if(!visible||display==2) {
                int force=0;if(section_=="Section")force=preview.layout_.detailForceNewPage;
                else if(section_=="FormHeader")force=preview.layout_.reportHeaderForceNewPage;
                else if(section_=="FormFooter")force=preview.layout_.reportFooterForceNewPage;
                for(const auto& band:preview.layout_.reportGroupSections)if(band.section==section_)force=band.forceNewPage;
                if(force)throw linaccess::VbaRuntimeError(3251,"Hidden sections with explicit page breaks require reference verification");
            }
            if(key=="visible"){if(visible==preview.layout_.sectionVisible.value(section_,true))return;preview.layout_.sectionVisible.insert(section_,visible);}
            else {if(display==preview.layout_.sectionDisplayWhen.value(section_))return;preview.layout_.sectionDisplayWhen.insert(section_,display);}
            refresh(preview);return;
        }
        if(key=="repeatsection") {
            auto& section=groupHeader(preview);
            const bool enabled=linaccess::coerceVbaModuleValue(scalar,"boolean").boolean;
            if(enabled==section.repeatHeader) return;
            if(enabled) {
                auto candidate=preview.layout_;
                for(auto& band:candidate.reportGroupSections) if(band.section==section_) band.repeatHeader=true;
                if(!linaccess::nativeReportGrouping(candidate,preview.dataColumns_,preview.dataTypes_,{},preview.dataColumnTypes_))
                    throw linaccess::VbaRuntimeError(3251,"Repeating header context is unsupported");
            }
            section.repeatHeader=enabled;refresh(preview);return;
        }
        if(key=="backcolor") {
            if(scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null BackColor");
            const auto encoded=static_cast<qint32>(linaccess::sqlFieldValue(scalar,"INTEGER4").toLongLong());
            const auto color=AccessFormPreview::resolveOleColor(encoded); // Validate before mutation.
            auto* canvas=preview.findChild<QWidget*>("access-form-canvas");
            if(!canvas) throw linaccess::VbaRuntimeError(91,"Section canvas unavailable");
            const int top=qRound(preview.layout_.sectionOffsets.value(section_)/15.0);
            const int bottom=qRound((preview.layout_.sectionOffsets.value(section_)+preview.layout_.sectionHeights.value(section_))/15.0);
            auto overrides=canvas->property("la_section_runtime_backgrounds").toMap();
            overrides.insert(section_,QVariantMap{{"rect",QRect(0,top,qRound(preview.layout_.width/15.0),bottom-top)},{"color",color}});
            preview.layout_.sectionBackColors.insert(section_,encoded);
            canvas->setProperty("la_section_runtime_backgrounds",overrides); canvas->update();
            refresh(preview); return;
        }
        auto& flags=forceNewPage(preview);
        if(scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null ForceNewPage");
        const int setting=linaccess::sqlFieldValue(scalar,"INTEGER1").toInt();
        if(setting>3) throw linaccess::VbaRuntimeError(5,"ForceNewPage setting out of range");
        if(flags==setting) return;
        if(setting&&(!preview.layout_.sectionVisible.value(section_,true)||preview.layout_.sectionDisplayWhen.value(section_)==2))
            throw linaccess::VbaRuntimeError(3251,"Hidden sections with explicit page breaks require reference verification");
        if(setting) {
            auto candidate=preview.layout_;
            if(section_=="Section")candidate.detailForceNewPage=setting;
            for(auto& band:candidate.reportGroupSections)if(band.section==section_)band.forceNewPage=setting;
            const bool groupedBreak=std::any_of(candidate.reportGroupSections.cbegin(),candidate.reportGroupSections.cend(),[](const auto& band){return band.forceNewPage!=0;});
            if(groupedBreak) {
                bool incompatible=candidate.detailForceNewPage!=0;
                for(const auto& band:candidate.reportGroupSections)incompatible=incompatible||band.repeatHeader||
                    (band.forceNewPage&&(!band.levelProven||candidate.sectionHeights.value(band.section)<=0));
                for(const auto& group:candidate.reportGroups)incompatible=incompatible||group.keepTogether.value_or(0)!=0;
                // The Open event runs before source columns are loaded.
                // Structural checks apply immediately; the renderer will
                // prove the complete typed group plan once records load.
                if(incompatible||(preview.opened_&&!linaccess::nativeReportGrouping(candidate,preview.dataColumns_,preview.dataTypes_,{},preview.dataColumnTypes_)))
                    throw linaccess::VbaRuntimeError(3251,"Group page break context unsupported");
            }
        }
        flags=setting;
        refresh(preview);
    }
private:
    linaccess::AccessReportGroupSection& groupHeader(AccessFormPreview& preview) const {
        if(preview.layout_.kind==linaccess::AccessDocumentKind::Report)
            for(auto& band:preview.layout_.reportGroupSections) if(band.section==section_ && band.header && band.levelProven) return band;
        throw linaccess::VbaRuntimeError(3251,"RepeatSection requires a proven report group header");
    }
    void refresh(AccessFormPreview& preview) {
        if(preview.layout_.kind==linaccess::AccessDocumentKind::Form) {preview.refreshContinuousForm();return;}
        if(preview.reportPageView_) preview.reportPageView_->setProperty("la_report_pages_valid",false);
        preview.refreshReportPageView();
    }
    int& forceNewPage(AccessFormPreview& preview) const {
        if(preview.layout_.kind==linaccess::AccessDocumentKind::Report) {
            if(section_=="Section") return preview.layout_.detailForceNewPage;
            if(section_=="FormHeader") return preview.layout_.reportHeaderForceNewPage;
            if(section_=="FormFooter") return preview.layout_.reportFooterForceNewPage;
            for(auto& band:preview.layout_.reportGroupSections)if(band.section==section_&&band.levelProven)return band.forceNewPage;
        }
        throw linaccess::VbaRuntimeError(3251,"ForceNewPage requires a supported report body section");
    }
    QString section_;
};
class PreviewRecordFieldObject final : public linaccess::VbaObject, private PreviewObjectBase {
public:
    PreviewRecordFieldObject(AccessFormPreview& preview,QString name):PreviewObjectBase(preview),name_(std::move(name)) {}
    std::string_view className() const override {return "FormField";}
    bool isNativeType(std::string_view type) const override {return type=="access.formfield";}
    linaccess::VbaValue scalarValue() override {return checked().getFieldValue(bytes(name_));}
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        auto& preview=checked();if(!args.empty()) throw linaccess::VbaRuntimeError(450,"Form field property takes no arguments");const auto key=text(name).toCaseFolded();
        if(key=="name") return linaccess::VbaValue::string(bytes(name_));if(key=="value") return scalarValue();if(key=="parent") return linaccess::VbaValue::reference(makePreviewFormObject(preview));throw linaccess::VbaRuntimeError(438,"Form field property unsupported");
    }
    void assign(std::string_view name,const linaccess::VbaValue& value) override {auto& preview=checked();if(text(name).compare("Value",Qt::CaseInsensitive)!=0) throw linaccess::VbaRuntimeError(438,"Form field property is read-only or unsupported");preview.setRecordFieldValue(name_,value);}
private:
    QString name_;
};

class PreviewReportGroupObject final : public linaccess::VbaObject,private PreviewObjectBase {
public:
    PreviewReportGroupObject(AccessFormPreview& preview,int index):PreviewObjectBase(preview),index_(index) {}
    std::string_view className() const override {return "GroupLevel";}
    bool isNativeType(std::string_view type) const override {return type=="access.grouplevel";}
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        const auto group=level(checked());if(!args.empty()) throw linaccess::VbaRuntimeError(450,"GroupLevel properties take no arguments");
        const auto key=text(name).toCaseFolded();
        if(key=="controlsource") {if(group.controlSource) return linaccess::VbaValue::string(bytes(*group.controlSource));}
        else if(key=="sortorder" || key=="groupheader" || key=="groupfooter") {const auto flag=key=="sortorder" ? group.sortOrder : key=="groupheader" ? group.groupHeader : group.groupFooter;if(flag) return linaccess::VbaValue::logical(*flag);}
        else if(key=="groupon") {if(group.groupOn) return linaccess::VbaValue::integer(static_cast<std::int16_t>(*group.groupOn));}
        else if(key=="groupinterval") {if(group.groupInterval) return linaccess::VbaValue::longInteger(*group.groupInterval);}
        else if(key=="keeptogether") {if(group.keepTogether) return linaccess::VbaValue::byte(static_cast<unsigned char>(*group.keepTogether));}
        else throw linaccess::VbaRuntimeError(438,"Unknown GroupLevel property");
        throw linaccess::VbaRuntimeError(3251,"GroupLevel property is absent from the source; no default is inferred");
    }
    void assign(std::string_view name,const linaccess::VbaValue& value) override {
        auto& preview=checked();const auto key=text(name).toCaseFolded();
        if(!duringOpen(preview) || key=="groupheader" || key=="groupfooter") {
            (void)member(name,{});throw linaccess::VbaRuntimeError(383,"GroupLevel property is read-only outside Report_Open or requires Design view");
        }
        if(key!="controlsource" && key!="sortorder" && key!="groupon" && key!="groupinterval" && key!="keeptogether")
            throw linaccess::VbaRuntimeError(438,"Unknown GroupLevel property");
        const auto scalar=linaccess::scalarVbaValue(value);
        if(scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null GroupLevel property");
        // A scalar default-property evaluation can reenter another event.
        // Reacquire the live report and verify its own actual Open boundary.
        auto& current=checked();if(!duringOpen(current)) throw linaccess::VbaRuntimeError(383,"Report_Open has ended");
        auto candidate=level(current);
        if(!candidate.controlSource || candidate.controlSource->trimmed().isEmpty())
            throw linaccess::VbaRuntimeError(3251,"GroupLevel creation is not supported");
        const bool hasBand=candidate.groupHeader.value_or(false) || candidate.groupFooter.value_or(false);
        if(key=="controlsource") {
            const auto source=text(linaccess::coerceVbaModuleValue(scalar,"string").asText());
            if(source.trimmed().isEmpty() || source.size()>32768 || source.contains(QChar(0)) || source.contains('\n') || source.contains('\r'))
                throw linaccess::VbaRuntimeError(5,"Invalid GroupLevel ControlSource");
            candidate.controlSource=source;
        } else if(key=="sortorder") candidate.sortOrder=linaccess::coerceVbaModuleValue(scalar,"boolean").boolean;
        else if(key=="groupon") {
            const int mode=static_cast<int>(linaccess::coerceVbaModuleValue(scalar,"integer").number);
            if(mode<0 || mode>9) throw linaccess::VbaRuntimeError(5,"GroupOn is out of range");
            if(mode && !hasBand) throw linaccess::VbaRuntimeError(3251,"GroupOn requires a proven group header or footer");
            candidate.groupOn=mode;
        } else if(key=="groupinterval") {
            const int interval=static_cast<int>(linaccess::coerceVbaModuleValue(scalar,"long").number);
            if(interval<1) throw linaccess::VbaRuntimeError(5,"GroupInterval must be positive");
            if(interval!=1 && !hasBand) throw linaccess::VbaRuntimeError(3251,"GroupInterval requires a proven group header or footer");
            candidate.groupInterval=interval;
        } else {
            const int mode=static_cast<int>(linaccess::coerceVbaModuleValue(scalar,"byte").asNumber());
            if(mode>2) throw linaccess::VbaRuntimeError(5,"KeepTogether is out of range");
            if(mode && !hasBand) throw linaccess::VbaRuntimeError(3251,"KeepTogether requires a proven group header or footer");
            candidate.keepTogether=mode;
        }
        // Source columns are not loaded until after Report_Open. The renderer
        // verifies the complete final grouping against actual typed rows (not
        // transient intermediate settings while the handler is still running).
        level(current)=std::move(candidate);
    }
private:
    static bool duringOpen(const AccessFormPreview& preview) {
        return preview.layout_.kind==linaccess::AccessDocumentKind::Report && !preview.opened_ &&
            preview.property("la_bound_event_active").toBool() && preview.property("la_bound_event_name").toString().compare("report_open",Qt::CaseInsensitive)==0;
    }
    linaccess::AccessReportGroup& level(AccessFormPreview& preview) const {
        if(index_<0 || index_>=preview.layout_.reportGroups.size()) throw linaccess::VbaRuntimeError(2450,"GroupLevel source is unavailable");
        return preview.layout_.reportGroups[index_];
    }
    int index_{};
};
class PreviewFormObject final : public linaccess::VbaObject, private PreviewObjectBase {
public:
    explicit PreviewFormObject(AccessFormPreview& preview) : PreviewObjectBase(preview),report_(preview.layout_.kind==linaccess::AccessDocumentKind::Report) {}
    std::optional<linaccess::VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        if(!report_ && text(name).compare("Move",Qt::CaseInsensitive)==0) return linaccess::VbaArgumentSignature{{"Left","Top","Width","Height"},1};
        if(report_ && text(name).compare("GroupLevel",Qt::CaseInsensitive)==0) return linaccess::VbaArgumentSignature{{"Index"},1};
        auto& preview=checked();const auto aliases=linaccess::projectVbaEnumAliases(preview.db_);return linaccess::nativeVbaPropertySignature(preview.vba_.toUtf8().toStdString(),name,linaccess::VbaPropertyAccess::Get,true,&aliases);
    }
    std::optional<linaccess::VbaArgumentSignature> assignmentSignature(std::string_view name,bool reference) const override {
        auto& preview=checked();const auto aliases=linaccess::projectVbaEnumAliases(preview.db_);return linaccess::nativeVbaPropertySignature(preview.vba_.toUtf8().toStdString(),name,reference ? linaccess::VbaPropertyAccess::Set : linaccess::VbaPropertyAccess::Let,true,&aliases);
    }
    bool isNativeType(std::string_view type) const override { return type==(report_ ? "access.report" : "access.form"); }
    void applyNativeFilter(const QString& criteria,bool clear,const QString& named={}) {
        auto& preview=checked();if(report_ && (clear || preview.property("la_bound_event_name").toString().compare("report_open",Qt::CaseInsensitive)!=0)) throw linaccess::VbaRuntimeError(2046,"Report filters require the actual Open event");
        if(named.trimmed().isEmpty()){
            // A proven physical form knows its exact field domains before
            // the normal save/validation boundary. Avoid an untyped SELECT *
            // preflight that would reject an otherwise valid Decimal test.
            if(!report_&&preview.directTable_&&!preview.layout_.nativeQueryUpdateOnly&&!preview.linkedSubform_&&preview.dataSourceAvailable_)
                (void)linaccess::accessPhysicalTableWhereClause(preview.db_,preview.physicalFormTable_,preview.dataColumns_,preview.dataTypes_,criteria);
            else (void)linaccess::accessWhereClause(criteria);
            preview.setFilterState(clear ? preview.filter_ : criteria,!clear);(void)checked();return;
        }
        (void)linaccess::accessWhereClause(criteria);
        if(clear||preview.linkedSubform_||(!report_&&!preview.dataSourceAvailable_))
            throw linaccess::VbaRuntimeError(3251,"Named filters require a complete physical document source");
        if(report_ && (preview.opened_ || !preview.property("la_bound_event_active").toBool()))
            throw linaccess::VbaRuntimeError(2046,"Named report filters require the actual Open event");
        if(preview.pendingNamedFilter_ && preview.pendingNamedFilter_->fromCaller)
            throw linaccess::VbaRuntimeError(3251,"Conflicting opening named filter with caller selection");
        if(report_) {
            auto proof=preview.prepareDocumentNamedFilter(named,criteria,false);
            preview.setFilterState(proof.filter,true);
            checked().pendingNamedFilter_=std::move(proof);
            return;
        }
        const auto recordSource=preview.layout_.recordSource.trimmed();
        const bool query=preview.layout_.nativeQueryUpdateOnly;
        QString recordSql;
        const auto target=query?preview.checkedDocumentNamedFilterTarget(&recordSql):recordSource;
        if(query) {
            preview.checkPhysicalRecordSource();
            if(recordSql!=preview.queryWriteSql_||target!=preview.physicalFormTable_)
                throw linaccess::VbaRuntimeError(3420,"Loaded named-filter form query changed");
        }
        const auto original=linaccess::accessQuerySource(preview.db_,named);
        const auto namedCriteria=linaccess::checkedAccessNamedFilter(preview.db_,original,target);
        const auto combined=criteria.isEmpty()?namedCriteria:"("+namedCriteria+") AND ("+criteria+")";
        (void)linaccess::accessWhereClause(combined);
        if(query && preview.layout_.dataEntry) {
            const linaccess::NativeFormOptions options{preview.layout_.allowEdits,preview.layout_.allowAdditions,preview.layout_.allowDeletions,true};
            const linaccess::NativeSourceView view{combined,preview.orderBy_,true,preview.orderByOn_};
            if(!linaccess::nativeEntryStartViewProof(preview.db_,recordSource,options,view,false,preview.layout_.nativeQueryFullWrites))
                throw linaccess::VbaRuntimeError(3251,"Named query DataEntry filter cannot be verified");
        }
        preview.setFilterState(combined,true,[this,recordSource,query,recordSql,target,named,original,namedCriteria]{
            auto& current=checked();
            if(current.layout_.recordSource.trimmed()!=recordSource||current.layout_.nativeQueryUpdateOnly!=query||
               linaccess::accessQuerySource(current.db_,named)!=original||
               linaccess::checkedAccessNamedFilter(current.db_,original,target)!=namedCriteria)
                throw linaccess::VbaRuntimeError(3420,"Named filter or form source changed during validation");
            if(query) {
                QString currentSql;
                if(current.checkedDocumentNamedFilterTarget(&currentSql)!=target||currentSql!=recordSql)
                    throw linaccess::VbaRuntimeError(3420,"Named filter original form query changed during validation");
                current.checkPhysicalRecordSource();
                if(current.queryWriteSql_!=recordSql||current.physicalFormTable_!=target)
                    throw linaccess::VbaRuntimeError(3420,"Loaded form query changed during validation");
            }
        });
        (void)checked();
    }
    linaccess::VbaValue defaultMember(const std::vector<linaccess::VbaValue>& args,bool reference) override {
        if (args.size()!=1) throw linaccess::VbaRuntimeError(450,"Form default member requires one control");
        const auto control=makePreviewControlsObject(checked())->member("Item",args);
        return reference ? control : control.object->member("Value",{});
    }
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        auto& preview = checked(); const auto key = text(name).toCaseFolded();
        if(key=="move") {
            // Access 2003 Form.Move is object-specific; only trailing
            // optional arguments can be omitted. Never move an active peer.
            const auto twips=linaccess::nativeMacroMoveSizeArguments(args);
            bool omitted=false;
            for(const auto& value:twips) {
                if(!value) omitted=true;
                else if(omitted) throw linaccess::VbaRuntimeError(450,"Move requires preceding arguments");
            }
            auto* project=normalWindowProject(preview);
            if(preview.property("la_form_datasheet_active").toBool()||QApplication::activeModalWidget())
                throw linaccess::VbaRuntimeError(3251,"Move requires an ordinary form view without a modal window");
            const auto before=preview.frameGeometry();
            const auto margins=preview.windowHandle()->frameMargins();
            if(margins.left()<0||margins.top()<0||margins.right()<0||margins.bottom()<0
                ||preview.geometry().marginsAdded(margins)!=before)
                throw linaccess::VbaRuntimeError(3251,"Move requires verified frame dimensions");
            const auto origin=project->frameGeometry().topLeft();
            const auto pixels=[](int value){return qRound(value/15.0);};
            const QRect requested(origin.x()+pixels(*twips[0]),twips[1]?origin.y()+pixels(*twips[1]):before.y(),
                twips[2]?pixels(*twips[2]):before.width(),twips[3]?pixels(*twips[3]):before.height());
            const auto target=requested.marginsRemoved(margins);
            if(target.width()<qMax(1,preview.minimumWidth())||target.height()<qMax(1,preview.minimumHeight())
                ||target.width()>preview.maximumWidth()||target.height()>preview.maximumHeight())
                throw linaccess::VbaRuntimeError(5,"Move dimensions are outside the window constraints");
            static thread_local bool moving=false;
            if(moving) throw linaccess::VbaRuntimeError(2046,"Move is unavailable during a window geometry change");
            const QScopedValueRollback<bool> movingGuard(moving,true);
            enterNativeUiExecution();const auto leave=qScopeGuard([]{leaveNativeUiExecution();});
            preview.setGeometry(target);
            auto& current=checked();
            if(!current.isVisible()||current.frameGeometry()!=requested)
                throw linaccess::VbaRuntimeError(2046,"The form did not accept the requested window geometry");
            return {};
        }
        if(!report_&&key=="activecontrol") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"ActiveControl takes no arguments");
            auto* focus=QApplication::focusWidget();
            auto control=preview.recordSelected_?QString{}:focusedNativeFormDatasheetControl(preview,focus);
            if(control.isEmpty())control=preview.controlFocusOwner(focus);
            if(control.isEmpty())throw linaccess::VbaRuntimeError(2474,"Active control unavailable");
            return linaccess::VbaValue::reference(makePreviewControlObject(preview,control));
        }
        if(report_ && key=="dategrouping") {
            if(!args.empty()) throw linaccess::VbaRuntimeError(450,"DateGrouping takes no arguments");
            if(!preview.layout_.reportDateGrouping) throw linaccess::VbaRuntimeError(3251,"DateGrouping absent from source; no locale inferred");
            return linaccess::VbaValue::byte(static_cast<unsigned char>(*preview.layout_.reportDateGrouping));
        }
        if(key=="grouplevel") {
            if(!report_) throw linaccess::VbaRuntimeError(438,"GroupLevel requires a report");
            if(args.size()!=1 || args[0].kind==linaccess::VbaValue::Kind::Missing) throw linaccess::VbaRuntimeError(450,"GroupLevel requires Index");
            const auto scalar=linaccess::scalarVbaValue(args[0]);if(scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Null GroupLevel index");
            const auto index=static_cast<int>(linaccess::coerceVbaModuleValue(scalar,"long").number);auto& current=checked();
            if(index<0 || index>=current.layout_.reportGroups.size()) throw linaccess::VbaRuntimeError(5,"GroupLevel index is outside the actual source");
            auto& weak=current.reportGroupObjects_[index];auto object=weak.lock();
            if(!object) {object=std::make_shared<PreviewReportGroupObject>(current,index);weak=object;}
            return linaccess::VbaValue::reference(object);
        }
        if(key=="section") {
            if(args.size()!=1) throw linaccess::VbaRuntimeError(450,"Section requires one index or imported name");
            const auto scalar=linaccess::scalarVbaValue(args[0]); QString section;
            if(scalar.kind==linaccess::VbaValue::Kind::Text) {
                for(auto it=preview.layout_.sectionNames.cbegin();it!=preview.layout_.sectionNames.cend();++it)
                    if(it.value().compare(text(scalar.asText()),Qt::CaseInsensitive)==0) {
                        if(!section.isEmpty()) throw linaccess::VbaRuntimeError(5,"Section name ambiguous");
                        section=it.key();
                    }
            } else {
                if(scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null section index");
                const auto index=linaccess::sqlFieldValue(scalar,"INTEGER4").toLongLong();
                static const QStringList sections{"Section","FormHeader","FormFooter","PageHeader","PageFooter"};
                if(index<0 || index>=25) throw linaccess::VbaRuntimeError(3251,"Section index unavailable");
                if(index<sections.size()) section=sections[index];
                else {
                    if(preview.layout_.kind!=linaccess::AccessDocumentKind::Report) throw linaccess::VbaRuntimeError(3251,"Group sections require a report");
                    const int level=(index-5)/2;const bool header=(index-5)%2==0;
                    for(const auto& band:preview.layout_.reportGroupSections) if(band.level==level && band.header==header) {
                        if(!band.levelProven) throw linaccess::VbaRuntimeError(3251,"Group section index is unproven");
                        if(!section.isEmpty()) throw linaccess::VbaRuntimeError(5,"Group section index ambiguous");section=band.section;
                    }
                }
            }
            if(section.isEmpty() || !preview.layout_.sectionHeights.contains(section))
                throw linaccess::VbaRuntimeError(5,"Section unavailable");
            auto& weak=preview.sectionObjects_[section]; auto object=weak.lock();
            if(!object) { object=std::make_shared<PreviewSectionObject>(preview,section); weak=object; }
            return linaccess::VbaValue::reference(object);
        }
        if (key == "controls") {
            auto controls = makePreviewControlsObject(preview);
            if (args.empty()) return linaccess::VbaValue::reference(controls);
            return controls->member("Item",args);
        }
        const auto aliases=linaccess::projectVbaEnumAliases(preview.db_);
        if(!args.empty() && linaccess::nativeVbaPropertySignature(preview.vba_.toUtf8().toStdString(),name,linaccess::VbaPropertyAccess::Get,true,&aliases)) {
            const auto value=preview.getModuleMember(name,true,args);(void)checked();return *value;
        }
        if (!args.empty()) throw linaccess::VbaRuntimeError(450,"Unexpected form arguments");
        if (key=="page" || key=="pages") {
            if (!report_) throw linaccess::VbaRuntimeError(438,"Page properties require a report");
            int page=preview.reportPrintPage_,pages=preview.reportPrintPages_;
            if (pages<=0 && preview.reportPageView_ && preview.reportPageView_->property("la_report_pages_valid").toBool())
                if (const auto* view=preview.findChild<QPrintPreviewWidget*>("access-report-pages")) {
                    page=view->currentPage(); pages=view->pageCount();
                }
            if (pages<=0) throw linaccess::VbaRuntimeError(3251,"Page properties require paginated output");
            return key=="page" ? linaccess::VbaValue::longInteger(page) : linaccess::VbaValue::integer(pages);
        }
        if(key=="width") {
            if(report_)throw linaccess::VbaRuntimeError(3251,"Report Width is not supported in this view");
            if(preview.layout_.width<0||preview.layout_.width>32767)throw linaccess::VbaRuntimeError(6,"Form Width Integer overflow");
            return linaccess::VbaValue::integer(static_cast<std::int16_t>(preview.layout_.width));
        }
        if(key=="currentsectionleft"||key=="currentsectiontop") {
            auto* area=detailScrollArea(preview);
            const qint64 twips=-qint64((key=="currentsectionleft"?area->horizontalScrollBar():area->verticalScrollBar())->value())*15;
            if(twips<std::numeric_limits<std::int16_t>::min()||twips>std::numeric_limits<std::int16_t>::max())
                throw linaccess::VbaRuntimeError(6,"Current section position Integer overflow");
            return linaccess::VbaValue::integer(static_cast<std::int16_t>(twips));
        }
        if(key=="insidewidth"||key=="insideheight") {
            auto* area=insideFormArea(preview);
            const qint64 twips=qint64(key=="insidewidth"?area->viewport()->width():area->viewport()->height())*15;
            if(twips>std::numeric_limits<std::int32_t>::max())throw linaccess::VbaRuntimeError(6,"Form inside extent Long overflow");
            return linaccess::VbaValue::longInteger(static_cast<std::int32_t>(twips));
        }
        if(key=="windowleft"||key=="windowtop"||key=="windowwidth"||key=="windowheight") {
            // Access 2003 Window* describes the live window, not the saved
            // form layout. Limit this to mapped normal top-level project forms.
            const auto* project=normalWindowProject(preview);
            const auto frame=preview.frameGeometry();
            const auto projectFrame=project->frameGeometry();
            const qint64 pixels=key=="windowleft" ? qint64(frame.x())-projectFrame.x() :
                key=="windowtop" ? qint64(frame.y())-projectFrame.y() :
                key=="windowwidth" ? frame.width() : frame.height();
            const auto twips=pixels*15;
            if(twips<std::numeric_limits<std::int16_t>::min()||twips>std::numeric_limits<std::int16_t>::max())
                throw linaccess::VbaRuntimeError(6,"Window geometry Integer overflow");
            return linaccess::VbaValue::integer(static_cast<std::int16_t>(twips));
        }
        if (key == "name") return linaccess::VbaValue::string(bytes(preview.formName_));
        if (key == "tag") return linaccess::VbaValue::string(bytes(preview.property("la_access_tag").toString()));
        if(key=="ondblclick"){
            if(report_)throw linaccess::VbaRuntimeError(438,"OnDblClick requires a form");
            return linaccess::VbaValue::string(bytes(preview.layout_.events.value("ondblclick")));
        }
        if(key=="onundo"||key=="onerror") {
            if(report_)throw linaccess::VbaRuntimeError(438,"This event binding requires a form");
            return linaccess::VbaValue::string(bytes(preview.layout_.events.value(key)));
        }
        if (key == "caption") return linaccess::VbaValue::string(bytes(preview.layout_.caption));
        if(key=="visible") {
            return linaccess::VbaValue::logical(!preview.isHidden());
        }
        if(!report_&&nativeRectanglePropertyName(key)&&preview.property("la_form_datasheet_active").toBool()) {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"Selection property takes no arguments");
            auto* grid=preview.findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
            if(!grid||!preview.dataSourceAvailable_)throw linaccess::VbaRuntimeError(3251,"Form datasheet unavailable");
            return nativeRectangleProperty(nativeSheetRectangle(*grid,preview.recordSelected_),key);
        }
        if(nativeRectanglePropertyName(key)&&key!="selheight")throw linaccess::VbaRuntimeError(3251,"Selection property requires supported native datasheet context");
        if (key=="allowdeletions" || key=="allowadditions" || key=="allowedits" || key=="dataentry" || key=="allowfilters" || key=="selheight") {
            if (preview.layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(438,"Record selection/deletion properties require a form");
            if (key=="dataentry") return linaccess::VbaValue::logical(preview.layout_.dataEntry);
            if (key=="allowedits") return linaccess::VbaValue::logical(preview.layout_.allowEdits);
            if (key=="allowfilters") return linaccess::VbaValue::logical(preview.layout_.allowFilters);
            if (key=="allowadditions") return linaccess::VbaValue::logical(preview.layout_.allowAdditions);
            return key=="allowdeletions" ? linaccess::VbaValue::logical(preview.layout_.allowDeletions) : linaccess::VbaValue::numeric(preview.recordSelected_ ? 1 : 0);
        }
        if(key=="modal") return linaccess::VbaValue::logical(preview.layout_.modal);
        if(key=="popup") return linaccess::VbaValue::logical(preview.layout_.popup);
        if(key=="openargs") return preview.openArgs_ ? linaccess::VbaValue::string(bytes(*preview.openArgs_)) : linaccess::VbaValue{};
        if(key=="currentrecord") {
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(438,"CurrentRecord requires a form");
            if(!preview.dataSourceAvailable_ || preview.layout_.recordSource.trimmed().isEmpty()) throw linaccess::VbaRuntimeError(3251,"CurrentRecord requires an available bound source");
            if(preview.formRecordsetDeletedOrdinal_)throw linaccess::VbaRuntimeError(3167,"Current form Recordset row was deleted");
            if(preview.currentRecordIndex_>0) return linaccess::VbaValue::longInteger(preview.currentRecordIndex_);
            if(!preview.directTable_ || !preview.layout_.allowAdditions || preview.dataTruncated_) throw linaccess::VbaRuntimeError(3251,"CurrentRecord has no supported current row");
            return linaccess::VbaValue::longInteger(static_cast<std::int32_t>(preview.recordRows_.size()+1));
        }
        if (key=="recordsettype") {
            if(report_) throw linaccess::VbaRuntimeError(438,"RecordsetType requires a form");
            return linaccess::coerceVbaModuleValue(linaccess::VbaValue::numeric(preview.layout_.recordsetType),"byte");
        }
        if (key == "recordsource") return linaccess::VbaValue::string(bytes(preview.layout_.recordSource));
        if (key=="recordsetclone") {
            auto snapshot=preview.recordsetSnapshot();auto clone=snapshot->member("Clone",{});
            if(PreviewWritableCloneObject::eligible(preview))
                return linaccess::VbaValue::reference(std::make_shared<PreviewWritableCloneObject>(&preview,snapshot,clone.object));
            return clone;
        }
        if (key=="recordset") {
            (void)preview.recordsetSnapshot();
            return linaccess::VbaValue::reference(std::make_shared<PreviewRecordsetObject>(preview));
        }
        if (key=="bookmark") {
            if(preview.formRecordsetDeletedOrdinal_)throw linaccess::VbaRuntimeError(3167,"Current form Recordset row was deleted");
            return linaccess::daoBookmarkAt(preview.recordsetSnapshot(),preview.currentRecordIndex_-1);
        }
        if(key=="orderby" || key=="orderbyon") {
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(438,"OrderBy requires a form");
            return key=="orderby" ? linaccess::VbaValue::string(bytes(preview.orderBy_)) : linaccess::VbaValue::logical(preview.orderByOn_);
        }
        if (key=="filter") {const auto pending=preview.property("la_user_filter_proposal");return linaccess::VbaValue::string(bytes(pending.isValid()?pending.toString():preview.filter_));}
        if (key=="filteron") return linaccess::VbaValue::logical(preview.filterOn_);
        if (key=="timerinterval") {
            if (preview.layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(438,"Timer requires a form");
            return linaccess::VbaValue::numeric(preview.layout_.timerInterval);
        }
        if (key=="cycle") {
            if (preview.layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(438,"Cycle requires a form");
            return linaccess::VbaValue::numeric(preview.layout_.cycle);
        }
        if(key=="rowheight") {
            if(report_)throw linaccess::VbaRuntimeError(438,"Form RowHeight requires a form");
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"RowHeight takes no arguments");
            return preview.formDatasheetRowHeight();
        }
        if(key=="currentview") {
            if(report_)throw linaccess::VbaRuntimeError(438,"Form CurrentView requires a form");
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"CurrentView takes no arguments");
            return linaccess::VbaValue::integer(preview.property("la_form_datasheet_active").toBool()?2:1);
        }
        if(key=="defaultview"||key=="viewsallowed") {
            if(report_)throw linaccess::VbaRuntimeError(438,"Form view settings require a form");
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"Form view settings take no arguments");
            return linaccess::coerceVbaModuleValue(linaccess::VbaValue::numeric(key=="defaultview"?preview.layout_.defaultView:preview.layout_.viewsAllowed),"byte");
        }
        if(key=="autocenter") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"AutoCenter takes no arguments");
            return linaccess::VbaValue::logical(preview.layout_.autoCenter);
        }
        if(key=="autoresize") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"AutoResize takes no arguments");
            return linaccess::VbaValue::logical(preview.layout_.autoResize);
        }
        if(key=="controlbox"||key=="closebutton"||key=="minmaxbuttons"||key=="borderstyle") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"Window appearance takes no arguments");
            if(key=="controlbox")return linaccess::VbaValue::logical(preview.layout_.controlBox);
            if(key=="closebutton")return linaccess::VbaValue::logical(preview.layout_.closeButton);
            return linaccess::coerceVbaModuleValue(linaccess::VbaValue::numeric(key=="minmaxbuttons"?preview.layout_.minMaxButtons:preview.layout_.windowBorderStyle),"byte");
        }
        if(key=="navigationbuttons"||key=="recordselectors"||key=="scrollbars") {
            if(report_)throw linaccess::VbaRuntimeError(438,"Form navigation appearance requires a form");
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"Form navigation appearance takes no arguments");
            if(key=="navigationbuttons")return linaccess::VbaValue::logical(preview.layout_.navigationButtons);
            if(key=="recordselectors")return linaccess::VbaValue::logical(preview.layout_.recordSelectors);
            return linaccess::coerceVbaModuleValue(linaccess::VbaValue::numeric(preview.layout_.scrollBars),"byte");
        }
        if (key=="keypreview") return linaccess::VbaValue::logical(preview.layout_.keyPreview);
        if (preview.layout_.kind==linaccess::AccessDocumentKind::Report && (key=="dirty" || key=="newrecord"))
            throw linaccess::VbaRuntimeError(438,"Report member unsupported");
        if (key == "dirty") return linaccess::VbaValue::logical(preview.dirty_);
        if (key == "newrecord") return linaccess::VbaValue::integer(preview.currentRecordIndex_==0 && preview.directTable_ && preview.dataSourceAvailable_ && preview.layout_.allowAdditions ? -1 : 0);
        if(key=="refresh") {
            if(!args.empty())throw linaccess::VbaRuntimeError(450,"Refresh requires no arguments");
            enterNativeUiExecution();const auto execution=qScopeGuard([] {leaveNativeUiExecution();});
            preview.refreshExistingRecords();return {};
        }
        if (key == "requery") {
            enterNativeUiExecution();const auto execution=qScopeGuard([] {leaveNativeUiExecution();});
            if (!preview.saveRecord()) throw linaccess::VbaRuntimeError(2501,"Requery cancelled");
            const int previousIndex=preview.currentRecordIndex_;
            const auto previousColumns=preview.dataColumns_;const auto previousTypes=preview.dataTypes_;
            const auto previousId=previousIndex>0 && previousIndex<=preview.rowIds_.size() ? preview.rowIds_[previousIndex-1] : QVariant{};
            const auto previousRow=previousIndex>0 && previousIndex<=preview.recordRows_.size() ? preview.recordRows_[previousIndex-1] : QVariantList{};
            preview.loadRecords();
            if (!preview.layout_.recordSource.trimmed().isEmpty() && !preview.dataSourceAvailable_)
                throw linaccess::VbaRuntimeError(preview.dataSourceErrorNumber_ ? preview.dataSourceErrorNumber_ : 3146,"Form record source unavailable after Requery");
            if (preview.opened_ && preview.initialCurrentDispatched_ && !preview.layout_.recordSource.trimmed().isEmpty()) (void)preview.formEvent("OnCurrent","Form_Current");
            if(!preview.closed_ && !preview.openCancelled_) {
                const int current=preview.currentRecordIndex_;
                const auto id=current>0 && current<=preview.rowIds_.size() ? preview.rowIds_[current-1] : QVariant{};
                const auto row=current>0 && current<=preview.recordRows_.size() ? preview.recordRows_[current-1] : QVariantList{};
                if(previousIndex!=current || previousId!=id || previousRow!=row || previousColumns!=preview.dataColumns_ || previousTypes!=preview.dataTypes_)
                    for(auto* ancestor=preview.parentWidget();ancestor;ancestor=ancestor->parentWidget())
                        if(auto* parent=dynamic_cast<AccessFormPreview*>(ancestor);parent && parent->initialized_ && !parent->loading_ && !parent->closed_ && !parent->openCancelled_) parent->refreshCalculatedControls();
            }
            return {};
        }
        if(key=="repaint") {
            if(!args.empty()) throw linaccess::VbaRuntimeError(450,"Repaint requires no arguments");enterNativeUiExecution();const auto leave=qScopeGuard([] {leaveNativeUiExecution();});
            if(preview.closing_ || preview.reportAggregateCaching_) throw linaccess::VbaRuntimeError(3251,"Repainting during document close/report rendering is unsupported");
            if(report_) {if(!preview.reportPageView_) throw linaccess::VbaRuntimeError(3251,"Report preview is unavailable");preview.refreshReportPageView();(void)checked();if(!preview.reportPageView_->property("la_report_pages_valid").toBool()) {for(const auto& result:preview.eventResults_) if(result.status==linaccess::VbaExecutionStatus::Error || result.status==linaccess::VbaExecutionStatus::Unsupported) throw linaccess::VbaRuntimeError(result.errorNumber ? result.errorNumber : 3251,result.explanation,result.errorSource,result.errorHelpFile,result.errorHelpContext);throw linaccess::VbaRuntimeError(3251,"Report preview could not be repainted");}}
            else preview.refreshCalculatedControls();(void)checked();preview.repaint();QVector<QPointer<QAbstractScrollArea>> areas;for(auto* area:preview.findChildren<QAbstractScrollArea*>()) areas.push_back(area);for(const auto& area:areas) if(area && area->viewport()) area->viewport()->repaint();(void)checked();return {};
        }
        if (key=="recalc") {
            if (preview.layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(438,"Recalc requires a form");
            preview.refreshCalculatedControls(); return {};
        }
        if (key=="undo") {
            if (preview.layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(438,"Undo requires a form");
            enterNativeUiExecution();const auto execution=qScopeGuard([] {leaveNativeUiExecution();});
            (void)preview.undoFormEdit(); return {};
        }
        if (key == "setfocus") { preview.activateWindow(); preview.setFocus(); return {}; }
        if (auto value=preview.getModuleMember(name,true,args)) return *value;
        return preview.getFieldValue(bytes(preview.controlMemberName(text(name))));
    }
    linaccess::VbaValue item(std::string_view name) override {
        return checked().getFieldValue(name);
    }
    linaccess::VbaValue objectItem(std::string_view name) override {
        auto& preview=checked();const auto requested=text(name);if(preview.controls_.value(requested.toCaseFolded())) return makePreviewControlsObject(preview)->item(name);
        for(const auto& column:preview.dataColumns_) if(column.compare(requested,Qt::CaseInsensitive)==0) {
            for(const auto& control:preview.layout_.controls) {auto source=control.controlSource.trimmed();if(source.startsWith('[') && source.endsWith(']')) source=source.mid(1,source.size()-2).replace("]]","]");if(source.compare(column,Qt::CaseInsensitive)==0 && preview.controls_.value(control.name.toCaseFolded()) && !(control.type=="ListBox" && control.multiSelect)) return linaccess::VbaValue::reference(makePreviewControlObject(preview,control.name));}
            if(!report_) return linaccess::VbaValue::reference(std::make_shared<PreviewRecordFieldObject>(preview,column));
        }
        return makePreviewControlsObject(preview)->item(name);
    }
    linaccess::VbaValue objectMember(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        const auto key=text(name).toCaseFolded();
        if (!args.empty() || key=="grouplevel" || (report_ && key=="dategrouping") || key=="page" || key=="pages" || key=="name" || key=="caption" || key=="visible" || key=="tag" || key=="dataentry" || key=="allowadditions" || key=="allowdeletions" || key=="allowedits" || key=="allowfilters" || nativeRectanglePropertyName(key) || key=="recordsource" || key=="recordsettype" || key=="recordset" || key=="recordsetclone" || key=="bookmark" || key=="currentrecord" || key=="openargs" || key=="modal" || key=="popup" || key=="dirty" || key=="newrecord" || key=="controls" || key=="requery" || key=="refresh" || key=="recalc" || key=="repaint" || key=="undo" || key=="onundo" || key=="onerror" || key=="ondblclick" || key=="keypreview" || key=="timerinterval" || key=="cycle" || key=="rowheight" || key=="currentview" || key=="defaultview" || key=="viewsallowed" || key=="width" || key=="currentsectionleft" || key=="currentsectiontop" || key=="insidewidth" || key=="insideheight" || key=="windowleft" || key=="windowtop" || key=="windowwidth" || key=="windowheight" || key=="autocenter" || key=="autoresize" || key=="controlbox" || key=="closebutton" || key=="minmaxbuttons" || key=="borderstyle" || key=="navigationbuttons" || key=="recordselectors" || key=="scrollbars" || key=="move" || key=="setfocus" || (!report_&&key=="activecontrol") || key=="filter" || key=="filteron" || key=="orderby" || key=="orderbyon")
            return member(name,args);
        if (auto value=checked().getModuleMember(name,true)) return *value;
        return objectItem(bytes(checked().controlMemberName(text(name))));
    }
    void assignIndexedMember(std::string_view name,const std::vector<linaccess::VbaValue>& indices,const linaccess::VbaValue& value) override {
        auto arguments=indices;arguments.push_back(linaccess::scalarVbaValue(value));
        if(!checked().invokeModuleProperty(name,linaccess::VbaPropertyAccess::Let,std::move(arguments),true))
            throw linaccess::VbaRuntimeError(438,"Indexed Property Let is unavailable");
        (void)checked();
    }
    void assignObject(std::string_view name,const linaccess::VbaValue& value) override {
        if(checked().setModuleMember(name,value,true,true)) {(void)checked();return;}
        throw linaccess::VbaRuntimeError(438,"Property Set is unavailable");
    }
    void assignIndexedObject(std::string_view name,const std::vector<linaccess::VbaValue>& indices,const linaccess::VbaValue& value) override {
        auto arguments=indices;arguments.push_back(value);
        if(!checked().invokeModuleProperty(name,linaccess::VbaPropertyAccess::Set,std::move(arguments),true))
            throw linaccess::VbaRuntimeError(438,"Indexed Property Set is unavailable");
        (void)checked();
    }
    void assignItem(std::string_view name,const linaccess::VbaValue& value) override {
        objectItem(name).object->assign("Value",value);
    }
    void assign(std::string_view name,const linaccess::VbaValue& value) override {
        auto& preview = checked(); const auto key = text(name).toCaseFolded();
        if(key=="width") {
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null Form Width");
            checked().setSingleFormExtent({},static_cast<int>(linaccess::coerceVbaModuleValue(scalar,"integer").number));return;
        }
        if(key=="currentsectionleft"||key=="currentsectiontop") {
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null current section position");
            const auto twips=linaccess::coerceVbaModuleValue(scalar,"integer").number;
            auto& current=checked();auto* area=detailScrollArea(current);
            auto* bar=key=="currentsectionleft"?area->horizontalScrollBar():area->verticalScrollBar();
            const int desired=qRound(-twips/15.0);
            if(twips>0||desired<bar->minimum()||desired>bar->maximum())
                throw linaccess::VbaRuntimeError(3251,"Requested current section position is outside the visible scroll range");
            bar->setValue(desired);if(bar->value()!=desired)throw linaccess::VbaRuntimeError(3251,"Current section scroll position was not accepted");
            (void)detailScrollArea(checked());return;
        }
        if(key=="insidewidth"||key=="insideheight") {
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null form inside extent");
            const auto twips=linaccess::coerceVbaModuleValue(scalar,"long").number;
            const int desired=qRound(twips/15.0);
            if(desired<=0)throw linaccess::VbaRuntimeError(5,"Invalid form inside extent");
            auto& current=checked();QPointer<QAbstractScrollArea> area=insideFormArea(current);
            if(QApplication::activeModalWidget())throw linaccess::VbaRuntimeError(3251,"Form interior resize is unavailable in a modal context");
            const auto before=current.size(),inside=area->viewport()->size();
            const bool horizontal=area->horizontalScrollBar()->isVisible(),vertical=area->verticalScrollBar()->isVisible();
            const int horizontalValue=area->horizontalScrollBar()->value(),verticalValue=area->verticalScrollBar()->value();
            const bool width=key=="insidewidth";
            QSize expected=inside; if(width)expected.setWidth(desired);else expected.setHeight(desired);
            const auto* canvas=area->viewport()->findChild<QWidget*>("access-form-canvas",Qt::FindDirectChildrenOnly);
            const auto shown=[](Qt::ScrollBarPolicy policy,int content,int viewport) {
                return policy==Qt::ScrollBarAlwaysOn||(policy==Qt::ScrollBarAsNeeded&&content>viewport);
            };
            // Qt may defer hiding a scrollbar until after setGeometry has
            // returned. Prove the existing and requested scrollbar regime
            // from the real content size before touching the window.
            if(!canvas||shown(area->horizontalScrollBarPolicy(),canvas->width(),inside.width())!=horizontal||
                shown(area->verticalScrollBarPolicy(),canvas->height(),inside.height())!=vertical||
                shown(area->horizontalScrollBarPolicy(),canvas->width(),expected.width())!=horizontal||
                shown(area->verticalScrollBarPolicy(),canvas->height(),expected.height())!=vertical)
                throw linaccess::VbaRuntimeError(3251,"Exact form interior resize would change the scrollbar layout");
            const auto target=before+expected-inside;
            if(target.width()<qMax(1,current.minimumWidth())||target.height()<qMax(1,current.minimumHeight())||
                target.width()>current.maximumWidth()||target.height()>current.maximumHeight())
                throw linaccess::VbaRuntimeError(5,"Form inside extent is outside window constraints");
            // Preserve the other interior dimension. A scrollbar transition
            // is not a proven equivalent resize, so restore the original size.
            enterNativeUiExecution();const auto leave=qScopeGuard([]{leaveNativeUiExecution();});
            current.resize(target);if(current.layout())current.layout()->activate();
            (void)checked();if(!area)throw linaccess::VbaRuntimeError(3420,"Form interior changed during resize");
            if(area->viewport()->size()!=expected||area->horizontalScrollBar()->isVisible()!=horizontal||area->verticalScrollBar()->isVisible()!=vertical) {
                current.resize(before);if(current.layout())current.layout()->activate();
                area->horizontalScrollBar()->setValue(horizontalValue);area->verticalScrollBar()->setValue(verticalValue);
                if(current.size()!=before||area->viewport()->size()!=inside||area->horizontalScrollBar()->isVisible()!=horizontal||
                    area->verticalScrollBar()->isVisible()!=vertical||area->horizontalScrollBar()->value()!=horizontalValue||
                    area->verticalScrollBar()->value()!=verticalValue)
                    throw linaccess::VbaRuntimeError(2046,"Original form interior could not be restored");
                throw linaccess::VbaRuntimeError(3251,"Exact form interior resize cannot be represented");
            }
            (void)checked();return;
        }
        if(key=="windowleft"||key=="windowtop"||key=="windowwidth"||key=="windowheight")
            throw linaccess::VbaRuntimeError(383,"Window geometry properties are read-only");
        if(key=="rowheight") {
            if(report_)throw linaccess::VbaRuntimeError(438,"Form RowHeight requires a form");
            const auto scalar=linaccess::scalarVbaValue(value);checked().setFormDatasheetRowHeight(scalar);return;
        }
        if(key=="currentview") {
            if(report_)throw linaccess::VbaRuntimeError(438,"Form CurrentView requires a form");
            throw linaccess::VbaRuntimeError(383,"CurrentView is read-only");
        }
        if(key=="defaultview"||key=="viewsallowed") {
            if(report_)throw linaccess::VbaRuntimeError(438,"Form view settings require a form");
            throw linaccess::VbaRuntimeError(3251,"Form view design settings cannot be changed in the open native preview");
        }
        if(key=="autocenter")throw linaccess::VbaRuntimeError(3251,"AutoCenter can only be changed in design view");
        if(key=="autoresize")throw linaccess::VbaRuntimeError(3251,"AutoResize can only be changed in design view");
        if(key=="controlbox"||key=="closebutton"||key=="minmaxbuttons"||key=="borderstyle")throw linaccess::VbaRuntimeError(3251,"Window appearance can only be changed in design view");
        if(key=="ondblclick"){
            if(report_)throw linaccess::VbaRuntimeError(438,"OnDblClick requires a form");
            const auto binding=eventBindingValue("OnDblClick",value);auto& current=checked();
            if(current.recordCommandRunning_||current.linkedSubform_||current.closing_)throw linaccess::VbaRuntimeError(3251,"OnDblClick cannot change in the current record context");
            if(binding.isEmpty())current.layout_.events.remove("ondblclick");else current.layout_.events.insert("ondblclick",binding);return;
        }
        if(key=="onundo"||key=="onerror"){
            if(report_)throw linaccess::VbaRuntimeError(438,"This event binding requires a form");
            const auto binding=eventBindingValue(key=="onundo"?"OnUndo":"OnError",value);auto& current=checked();
            if(current.recordCommandRunning_||current.linkedSubform_||current.closing_)throw linaccess::VbaRuntimeError(3251,"Event binding cannot change in the current record context");
            if(binding.isEmpty())current.layout_.events.remove(key);
            else current.layout_.events.insert(key,binding);
            return;
        }
        if(report_ && key=="dategrouping") {
            if(preview.opened_ || !preview.property("la_bound_event_active").toBool() || preview.property("la_bound_event_name").toString().compare("report_open",Qt::CaseInsensitive)!=0) throw linaccess::VbaRuntimeError(383,"DateGrouping is read-only outside Report_Open");
            const auto scalar=linaccess::scalarVbaValue(value);if(scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Null DateGrouping");
            const int mode=static_cast<int>(linaccess::coerceVbaModuleValue(scalar,"byte").asNumber());if(mode>1) throw linaccess::VbaRuntimeError(5,"DateGrouping is out of range");
            checked().layout_.reportDateGrouping=mode;return;
        }
        if(report_ && key=="recordsource") {
            const auto duringOpen=[](const AccessFormPreview& doc) {
                return !doc.opened_ && doc.property("la_bound_event_active").toBool()
                    && doc.property("la_bound_event_name").toString().compare("report_open",Qt::CaseInsensitive)==0;
            };
            if(!duringOpen(preview)) throw linaccess::VbaRuntimeError(383,"Native report RecordSource changes require actual Report_Open");
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null RecordSource");
            const auto candidate=text(linaccess::coerceVbaModuleValue(scalar,"string").asText());
            auto& current=checked();if(!duringOpen(current)) throw linaccess::VbaRuntimeError(383,"Report_Open has ended");
            if(candidate.trimmed().isEmpty() || candidate.size()>32768 || !candidate.isValidUtf16() || candidate.contains(QChar::Null))
                throw linaccess::VbaRuntimeError(3251,"Native report RecordSource requires a bounded bound selection source");
            if(current.recordParameters_) {
                if(candidate==current.layout_.recordSource) return;
                throw linaccess::VbaRuntimeError(3251,"Cannot change a report source with active document parameter bindings");
            }
            const auto plan=linaccess::nativeSourceViewPlan(current.db_,candidate.trimmed());
            if(!plan.makeTable.isEmpty() || !plan.sql.trimmed().startsWith("SELECT",Qt::CaseInsensitive)) throw linaccess::VbaRuntimeError(3251,"Report RecordSource requires a read-only selection");
            if(!plan.parameters.isEmpty() && !current.reportManualParameters_) throw linaccess::VbaRuntimeError(3061,"New report source requires unsupplied parameters");
            const auto columns=linaccess::accessQueryColumns(current.db_,plan);
            if(columns.isEmpty() || columns.size()>2000) throw linaccess::VbaRuntimeError(3251,"Report source columns unavailable");
            QSet<QString> keys;for(const auto& column:columns) {if(column.isEmpty() || keys.contains(column.toCaseFolded())) throw linaccess::VbaRuntimeError(3251,"Ambiguous report source columns");keys.insert(column.toCaseFolded());}
            // Bound direct controls must still identify actual, unique fields.
            // Calculations and group layouts are checked after Open when loaded.
            for(const auto& control:current.layout_.controls) {
                auto source=control.controlSource.trimmed();
                if(source.isEmpty() || source.startsWith('=')) continue;
                if(source.startsWith('[') && source.endsWith(']')) source=source.mid(1,source.size()-2).replace("]]","]");
                if(!keys.contains(source.toCaseFolded())) throw linaccess::VbaRuntimeError(3265,"Direct report ControlSource field is missing from candidate");
            }
            auto& finalDocument=checked();if(!duringOpen(finalDocument) || finalDocument.recordParameters_) throw linaccess::VbaRuntimeError(3420,"Report source context changed");
            finalDocument.layout_.recordSource=candidate;return;
        }
        if(!report_ && key=="recordsource") {
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null RecordSource");
            const auto candidate=text(linaccess::coerceVbaModuleValue(scalar,"string").asText());
            checked().setRecordSourceState(candidate);return;
        }
        if(key=="modal" || key=="popup") throw linaccess::VbaRuntimeError(3251,"Runtime Modal/PopUp mutation is not implemented");
        if(key=="visible") {
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null Visible");
            const auto visible=linaccess::coerceVbaModuleValue(scalar,"boolean").boolean;
            checked().setDocumentVisible(visible); return;
        }
        if(!report_&&nativeRectanglePropertyName(key)&&preview.property("la_form_datasheet_active").toBool()) {
            const auto scalar=linaccess::scalarVbaValue(value);if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null selection property");
            const auto number=linaccess::coerceVbaModuleValue(scalar,"long").asNumber();
            if((key=="selheight"||key=="selwidth")&&number==0){preview.clearRecordSelection();return;}
            auto* grid=preview.findChild<QTableView*>("access-form-datasheet",Qt::FindDirectChildrenOnly);
            auto extend=grid?grid->property("la_form_extend_selection").toMap():QVariantMap{};
            const auto* focus=QApplication::focusWidget();
            if(!grid||!grid->isVisible()||!grid->model()||!grid->selectionModel()||
                (focus!=grid&&focus!=grid->viewport())||preview.recordSelected_||grid->property("la_form_column_anchor").isValid()||
                (preview.property("la_form_datasheet_editable").toBool()&&
                 (!preview.property("la_form_column_range_capable").toBool()||!linaccess::nativeFormColumnRangeEventFree(preview.layout_)))||
                preview.dataTruncated_||preview.dirty_||
                !extend.value("selected").toBool()||preview.currentRecordIndex_!=extend.value("row").toInt()+1)
                throw linaccess::VbaRuntimeError(3251,"Changing arbitrary datasheet selection rectangles is unsupported");
            if(number<1)throw linaccess::VbaRuntimeError(5,"Invalid datasheet selection position or dimension");
            const auto visible=nativeVisibleSheetColumns(*grid);
            auto rectangle=nativeSheetRectangle(*grid,false);
            if(rectangle.height<1||rectangle.width<1)throw linaccess::VbaRuntimeError(3251,"No current cell-selection rectangle");
            if(key=="seltop")rectangle.top=static_cast<int>(number);
            else if(key=="selleft")rectangle.left=static_cast<int>(number);
            else if(key=="selheight")rectangle.height=static_cast<int>(number);
            else rectangle.width=static_cast<int>(number);
            if(qint64(rectangle.top)+rectangle.height-1>preview.recordRows_.size()||
                qint64(rectangle.left)+rectangle.width-1>visible.size()||
                qint64(rectangle.height)*rectangle.width>1000000)
                throw linaccess::VbaRuntimeError(5,"Datasheet selection exceeds its visible stored range");
            // A VBA rectangle is independent of the previous keyboard
            // Extend endpoint. Leave that mode while retaining exactly
            // the new actual selection and the original active record.
            if(preview.status_&&preview.status_->text()=="EXT")preview.status_->setText(extend.value("status").toString());
            extend.insert("programmatic",true);extend.insert("history",QVariantList{});
            extend.insert("rectTop",rectangle.top-1);extend.insert("rectLeft",rectangle.left-1);
            extend.insert("rectHeight",rectangle.height);extend.insert("rectWidth",rectangle.width);
            grid->setProperty("la_form_extend_selection",extend);
            preview.syncFormDatasheetSelection();return;
        }
        if (key=="selheight") throw linaccess::VbaRuntimeError(438,"Changing record selection height unsupported");
        if (key=="recordsetclone") throw linaccess::VbaRuntimeError(383,"RecordsetClone is read-only");
        if (key=="recordset") throw linaccess::VbaRuntimeError(3251,"Replacing the form recordset is unsupported");
        if (key=="bookmark") {
            preview.selectStoredBookmark(value);return;
        }
        if(key=="recordsettype") {
            if(report_) throw linaccess::VbaRuntimeError(438,"RecordsetType requires a form");
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null RecordsetType");
            const auto mode=linaccess::sqlFieldValue(scalar,"INTEGER").toLongLong();
            if(mode<0 || mode>2) throw linaccess::VbaRuntimeError(5,"Invalid RecordsetType");
            preview.setRecordsetTypeState(static_cast<int>(mode));return;
        }
        if(key=="allowfilters") {
            if(preview.layout_.kind!=linaccess::AccessDocumentKind::Form)throw linaccess::VbaRuntimeError(438,"AllowFilters requires a form");
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null AllowFilters");
            preview.layout_.allowFilters=linaccess::coerceVbaModuleValue(scalar,"boolean").boolean;
            preview.applyUserFilterPolicy();return;
        }
        if (key=="allowedits") {
            if (preview.layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(438,"AllowEdits requires a form");
            if (preview.recordCommandRunning_) throw linaccess::VbaRuntimeError(3251,"Changing edit policy during record command unsupported");
            const auto scalar=linaccess::scalarVbaValue(value);
            if (scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null AllowEdits");
            const auto enabled=linaccess::coerceVbaModuleValue(scalar,"boolean").boolean;
            if(preview.linkedSubform_ && !preview.linkedSubform_->editExisting && enabled)throw linaccess::VbaRuntimeError(3251,"Linked browsing subform is read-only");
            preview.layout_.allowEdits=enabled; preview.applyControlStates(); return;
        }
        if(key=="dataentry" || key=="allowadditions") {
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null form entry policy");
            const auto enabled=linaccess::coerceVbaModuleValue(scalar,"boolean").boolean;
            if(key=="dataentry") preview.setDataEntryState(enabled); else preview.setAdditionPolicy(enabled);
            preview.refreshFormDatasheet();preview.refreshContinuousForm();return;
        }
        if (key=="allowdeletions") {
            if (preview.layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(438,"AllowDeletions requires a form");
            if (value.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null AllowDeletions");
            if (preview.recordCommandRunning_) throw linaccess::VbaRuntimeError(3251,"Changing deletion policy during record command unsupported");
            if(preview.linkedSubform_) {if(value.truthy()!=preview.layout_.allowDeletions)throw linaccess::VbaRuntimeError(3251,"Linked deletion policy is set in the design");return;}
            if(preview.layout_.nativeQueryUpdateOnly && !preview.layout_.nativeQueryFullWrites && !preview.partialDatasheetQuery_ && value.truthy()) throw linaccess::VbaRuntimeError(3251,"Query update form does not support deletion");
            preview.layout_.allowDeletions=value.truthy();preview.refreshFormDatasheet();preview.refreshContinuousForm();return;
        }
        if(key=="navigationbuttons"||key=="recordselectors"||key=="scrollbars") {
            if(report_)throw linaccess::VbaRuntimeError(438,"Form navigation appearance requires a form");
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null)throw linaccess::VbaRuntimeError(94,"Invalid Null form navigation appearance");
            if(key=="navigationbuttons")preview.layout_.navigationButtons=linaccess::coerceVbaModuleValue(scalar,"boolean").boolean;
            else if(key=="recordselectors")preview.layout_.recordSelectors=linaccess::coerceVbaModuleValue(scalar,"boolean").boolean;
            else {
                const auto mode=linaccess::sqlFieldValue(scalar,"INTEGER").toLongLong();
                if(mode<0||mode>3)throw linaccess::VbaRuntimeError(5,"Invalid form ScrollBars setting");
                preview.layout_.scrollBars=static_cast<int>(mode);
            }
            preview.applyFormNavigationChrome();return;
        }
        if (key=="cycle") {
            if (preview.layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(438,"Cycle requires a form");
            const auto scalar=linaccess::scalarVbaValue(value);
            if (scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null Cycle");
            const auto mode=linaccess::sqlFieldValue(scalar,"INTEGER").toLongLong();
            if (mode<0 || mode>2) throw linaccess::VbaRuntimeError(5,"Invalid Cycle setting");
            if (mode==2 || !preview.flatTabScope()) throw linaccess::VbaRuntimeError(3251,"Cycle adapter requires a flat form and record mode");
            preview.layout_.cycle=static_cast<int>(mode); return;
        }
        if (key=="timerinterval") {
            if (preview.layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(438,"Timer requires a form");
            if (value.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null TimerInterval");
            const auto interval=linaccess::sqlFieldValue(value,"INTEGER").toLongLong();
            if (interval>std::numeric_limits<int>::max()) throw linaccess::VbaRuntimeError(6,"TimerInterval overflow");
            if (interval<0) throw linaccess::VbaRuntimeError(5,"Invalid TimerInterval");
            preview.setTimerInterval(static_cast<int>(interval)); return;
        }
        if (key=="keypreview") {
            if (preview.layout_.kind!=linaccess::AccessDocumentKind::Form) throw linaccess::VbaRuntimeError(438,"KeyPreview requires a form");
            if (value.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null KeyPreview");
            preview.layout_.keyPreview=value.truthy(); return;
        }
        if(key=="orderby" || key=="orderbyon") {
            const auto scalar=linaccess::scalarVbaValue(value);
            if(scalar.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null sort property");
            const auto order=key=="orderby" ? text(scalar.asText()) : preview.orderBy_;
            const auto enabled=key=="orderbyon" ? linaccess::coerceVbaModuleValue(scalar,"boolean").boolean : preview.orderByOn_;
            preview.setOrderState(order,enabled); return;
        }
        if (key=="filter" || key=="filteron") {
            if (value.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null filter property");
            if(key=="filter"&&preview.property("la_user_filter_proposal").isValid()) {preview.setProperty("la_user_filter_proposal",text(value.asText()));return;}
            preview.setFilterState(key=="filter" ? text(value.asText()) : preview.filter_,key=="filteron" ? value.truthy() : preview.filterOn_); return;
        }
        if (key=="tag") {
            if (value.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null Tag");
            preview.setProperty("la_access_tag",text(value.asText())); return;
        }
        if (key == "caption") {
            if (value.kind == linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null caption");
            preview.layout_.caption = text(value.asText());
            preview.setWindowTitle((preview.layout_.caption.isEmpty() ? preview.formName_ : preview.layout_.caption) + " — LinAccess");
            return;
        }
        if (preview.layout_.kind==linaccess::AccessDocumentKind::Report && key=="dirty")
            throw linaccess::VbaRuntimeError(438,"Report member unsupported");
        if (key == "dirty") {
            if (!value.truthy()) {
                if (!preview.saveRecord()) throw linaccess::VbaRuntimeError(2501,"Record save cancelled");
            } else {
                if (!preview.directTable_) throw linaccess::VbaRuntimeError(2448,"Record source is read-only");
                preview.markDirty({});
            }
            return;
        }
        if (key == "name" || key == "recordsource" || key == "newrecord" || key == "currentrecord" || key=="openargs")
            throw linaccess::VbaRuntimeError(438,"Form property is read-only");
        if (preview.setModuleMember(name,value,true)) return;
        objectItem(bytes(preview.controlMemberName(text(name)))).object->assign("Value",value);
    }
private:
    QAbstractScrollArea* detailScrollArea(AccessFormPreview& preview) const {
        auto* area=insideFormArea(preview);
        if(preview.layout_.defaultView!=0||preview.layout_.sectionOffsets.value("Section",-1)!=0||
            preview.layout_.sectionHeights.value("FormHeader")!=0||preview.layout_.sectionHeights.value("FormFooter")!=0||
            preview.layout_.sectionHeights.value("Section")<=0)
            throw linaccess::VbaRuntimeError(3251,"Current section scroll position requires a detail-only single form");
        const auto* canvas=area->viewport()->findChild<QWidget*>("access-form-canvas",Qt::FindDirectChildrenOnly);
        if(!canvas||area->horizontalScrollBar()->minimum()!=0||area->verticalScrollBar()->minimum()!=0||
            canvas->mapTo(area->viewport(),QPoint{})!=QPoint(-area->horizontalScrollBar()->value(),-area->verticalScrollBar()->value()))
            throw linaccess::VbaRuntimeError(3251,"Current section scroll position is not represented by the native canvas");
        return area;
    }
    QAbstractScrollArea* insideFormArea(AccessFormPreview& preview) const {
        (void)normalWindowProject(preview);
        const auto areas=preview.findChildren<QAbstractScrollArea*>("access-form-scroll-area");
        auto* area=areas.size()==1?areas.front():nullptr;
        if(preview.property("la_form_datasheet_active").toBool()||preview.property("la_form_continuous_active").toBool()||
            !area||!area->isVisible()||!area->viewport()||!area->viewport()->isVisible()||area->viewport()->size().isEmpty())
            throw linaccess::VbaRuntimeError(3251,"Form interior requires a visible ordinary form viewport");
        return area;
    }
    QMainWindow* normalWindowProject(AccessFormPreview& preview) const {
        auto* project=qobject_cast<QMainWindow*>(preview.parentWidget());
        if(report_||!project||!project->isVisible()||!preview.isWindow()||!preview.isVisible()
            ||preview.isPopupDocument()||preview.isModal()||preview.isMinimized()||preview.isMaximized()
            ||preview.isFullScreen()||preview.windowType()==Qt::Tool||preview.windowType()==Qt::Popup
            ||!preview.windowHandle()||!preview.windowHandle()->isExposed()
            ||QGuiApplication::platformName().startsWith("wayland"))
            throw linaccess::VbaRuntimeError(3251,"Window geometry requires a mapped normal project form");
        return project;
    }
    bool report_{};
};
class PreviewFormsObject final : public linaccess::VbaObject, private PreviewObjectBase {
public:
    explicit PreviewFormsObject(AccessFormPreview& preview,bool reports=false) : PreviewObjectBase(preview),reports_(reports) {}
    PreviewFormsObject(QSqlDatabase database,std::function<void()> guard,bool reports):reports_(reports),database_(std::move(database)),projectGuard_(std::move(guard)) {}
    static QVector<QPointer<AccessFormPreview>> loadedDocuments(const QSqlDatabase& database) {
        QVector<QPointer<AccessFormPreview>> documents;
        for(auto* widget:QApplication::topLevelWidgets()) if(auto* form=dynamic_cast<AccessFormPreview*>(widget);form && form->opened_ && !form->closed_ && !form->closing_ && !form->openCancelled_ && form->db_.connectionName()==database.connectionName() && form->db_.databaseName()==database.databaseName()) documents.push_back(form);
        std::sort(documents.begin(),documents.end(),[](const auto& left,const auto& right) {return left->property("la_form_open_order").toLongLong()<right->property("la_form_open_order").toLongLong();});return documents;
    }
    bool isNativeType(std::string_view type) const override { return type==(reports_ ? "access.reports" : "access.forms"); }
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        const auto forms = openForms(); const auto key = text(name).toCaseFolded();
        if (key == "count" && args.empty()) return linaccess::VbaValue::numeric(forms.size());
        QString target;
        if (key == "item" && args.size()==1) {
            if (args[0].kind == linaccess::VbaValue::Kind::Number)
                return linaccess::VbaValue::reference(makePreviewFormObject(*forms[ordinal(args[0],forms.size())]));
            target = text(args[0].asText());
        } else if (args.empty()) target = text(name);
        else throw linaccess::VbaRuntimeError(450,"Unexpected Forms arguments");
        for (auto* form : forms) if (form->formName_.compare(target,Qt::CaseInsensitive)==0)
            return linaccess::VbaValue::reference(makePreviewFormObject(*form));
        throw linaccess::VbaRuntimeError(reports_ ? 2451 : 2450,"Requested document is not open");
    }
    linaccess::VbaValue item(std::string_view name) override { return member("Item",{linaccess::VbaValue::string(std::string(name))}); }
    std::vector<linaccess::VbaValue> enumerate() override {
        std::vector<linaccess::VbaValue> values;
        for (auto* form : openForms()) values.push_back(linaccess::VbaValue::reference(makePreviewFormObject(*form)));
        return values;
    }
private:
    bool reports_{};
    QSqlDatabase database_;std::function<void()> projectGuard_;
    QVector<AccessFormPreview*> openForms() const {
        if(projectGuard_) projectGuard_();
        if(projectGuard_) {QVector<AccessFormPreview*> forms;for(const auto& form:loadedDocuments(database_)) if(form && (form->layout_.kind==linaccess::AccessDocumentKind::Report)==reports_) forms.push_back(form);return forms;}
        const auto database=projectGuard_ ? database_ : checked().db_;QVector<AccessFormPreview*> forms;
        for (auto* widget : QApplication::topLevelWidgets())
            if (auto* form = dynamic_cast<AccessFormPreview*>(widget); form && !form->closed_ && !form->openCancelled_
                && form->db_.connectionName()==database.connectionName() && form->db_.databaseName()==database.databaseName()
                && (form->layout_.kind==linaccess::AccessDocumentKind::Report)==reports_) forms.append(form);
        std::sort(forms.begin(),forms.end(),[](auto* left,auto* right) {
            return left->property("la_form_open_order").toLongLong() < right->property("la_form_open_order").toLongLong();
        });
        return forms;
    }
};


class PreviewCommandControlObject final : public linaccess::VbaObject, private PreviewObjectBase {
public:
    PreviewCommandControlObject(AccessFormPreview& preview,QAction* action) : PreviewObjectBase(preview),action_(action) {}
    bool alive() const { return !action_.isNull(); }
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        auto* action = checkedAction();
        const auto key = text(name).toCaseFolded();
        if (key=="controls") {
            if (!action->menu()) throw linaccess::VbaRuntimeError(438,"Command button has no Controls collection");
            auto controls=makePreviewCommandControlsObject(checked(),action->menu());
            return args.empty() ? linaccess::VbaValue::reference(controls) : controls->member("Item",args);
        }
        if (!args.empty()) throw linaccess::VbaRuntimeError(450,"Unexpected command control arguments");
        if (key=="caption") return linaccess::VbaValue::string(bytes(action->text()));
        if (key=="visible") return linaccess::VbaValue::logical(action->isVisible());
        if (key=="enabled") return linaccess::VbaValue::logical(action->isEnabled());
        if (key=="type") return linaccess::VbaValue::numeric(action->menu() ? 10 : 1); // msoControlPopup / msoControlButton
        throw linaccess::VbaRuntimeError(438,"Command control member unsupported");
    }
    void assign(std::string_view name,const linaccess::VbaValue& value) override {
        auto* action = checkedAction(); const auto key = text(name).toCaseFolded();
        if (value.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null command control property");
        if (key=="caption") { action->setText(text(value.asText())); return; }
        if (key=="visible") { action->setVisible(value.truthy()); return; }
        if (key=="enabled") { action->setEnabled(value.truthy()); return; }
        throw linaccess::VbaRuntimeError(438,"Command control property unsupported");
    }
private:
    QAction* checkedAction() const {
        (void)checked();
        if (!action_) throw linaccess::VbaRuntimeError(91,"Command control unavailable");
        return action_;
    }
    QPointer<QAction> action_;
};
class PreviewCommandControlsObject final : public linaccess::VbaObject, private PreviewObjectBase {
public:
    PreviewCommandControlsObject(AccessFormPreview& preview,QWidget* bar) : PreviewObjectBase(preview),bar_(bar) {}
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        auto& preview = checked();
        if (!bar_) throw linaccess::VbaRuntimeError(91,"Command bar unavailable");
        const auto actions = commandActions(bar_);
        const auto key = text(name).toCaseFolded();
        if (key=="count" && args.empty()) return linaccess::VbaValue::numeric(actions.size());
        if (key=="item" && args.size()==1) {
            if (args[0].kind==linaccess::VbaValue::Kind::Number) {
                const auto index = linaccess::sqlFieldValue(args[0],"INTEGER").toLongLong();
                if (index<1 || index>actions.size()) throw linaccess::VbaRuntimeError(5,"Command control index out of range");
                return linaccess::VbaValue::reference(makePreviewCommandControlObject(preview,actions[index-1]));
            }
            const auto caption = text(args[0].asText());
            for (auto* action : actions) if (action->text().compare(caption,Qt::CaseInsensitive)==0)
                return linaccess::VbaValue::reference(makePreviewCommandControlObject(preview,action));
            throw linaccess::VbaRuntimeError(5,"Command control unavailable");
        }
        throw linaccess::VbaRuntimeError(438,"Command controls member unsupported");
    }
    linaccess::VbaValue item(std::string_view name) override { return member("Item",{linaccess::VbaValue::string(std::string(name))}); }
    std::vector<linaccess::VbaValue> enumerate() override {
        auto& preview = checked(); std::vector<linaccess::VbaValue> values;
        if (!bar_) throw linaccess::VbaRuntimeError(91,"Command bar unavailable");
        for (auto* action : commandActions(bar_))
            values.push_back(linaccess::VbaValue::reference(makePreviewCommandControlObject(preview,action)));
        return values;
    }
private:
    QPointer<QWidget> bar_;
};
std::shared_ptr<linaccess::VbaObject> makePreviewCommandControlsObject(AccessFormPreview& preview,QWidget* container) {
    return std::make_shared<PreviewCommandControlsObject>(preview,container);
}
std::shared_ptr<linaccess::VbaObject> makePreviewCommandControlObject(AccessFormPreview& preview,QAction* action) {
    auto& cached = preview.commandControlObjects_[action];
    if (auto object = cached.lock(); object && std::static_pointer_cast<PreviewCommandControlObject>(object)->alive()) return object;
    auto object = std::make_shared<PreviewCommandControlObject>(preview,action);
    cached = object; return object;
}
class PreviewCommandBarObject final : public linaccess::VbaObject, private PreviewObjectBase {
public:
    PreviewCommandBarObject(AccessFormPreview& preview,QWidget* bar,QString name) : PreviewObjectBase(preview),bar_(bar),name_(std::move(name)) {}
    bool alive() const { return !bar_.isNull(); }
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        auto* bar = toolbar();
        if (text(name).compare("Controls",Qt::CaseInsensitive)==0) {
            auto controls = std::make_shared<PreviewCommandControlsObject>(checked(),bar);
            return args.empty() ? linaccess::VbaValue::reference(controls) : controls->member("Item",args);
        }
        if (!args.empty()) throw linaccess::VbaRuntimeError(450,"Unexpected command bar arguments");
        const auto key = text(name).toCaseFolded();
        if (key=="name") return linaccess::VbaValue::string(bytes(name_));
        if (key=="enabled") return linaccess::VbaValue::logical(bar->isEnabled());
        if (key=="visible") return linaccess::VbaValue::logical(!bar->isHidden());
        throw linaccess::VbaRuntimeError(438,"Command bar member unsupported");
    }
    void assign(std::string_view name,const linaccess::VbaValue& value) override {
        auto* bar = toolbar(); const auto key = text(name).toCaseFolded();
        if (key!="enabled" && key!="visible") throw linaccess::VbaRuntimeError(438,"Command bar property unsupported");
        if (value.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null command bar property");
        if (key=="enabled") bar->setEnabled(value.truthy());
        else bar->setVisible(value.truthy());
    }
private:
    QWidget* toolbar() const {
        (void)checked();
        if (!bar_) throw linaccess::VbaRuntimeError(91,"Command bar unavailable");
        return bar_;
    }
    QPointer<QWidget> bar_;
    QString name_;
};
class PreviewCommandBarsObject final : public linaccess::VbaObject, private PreviewObjectBase {
public:
    explicit PreviewCommandBarsObject(AccessFormPreview& preview) : PreviewObjectBase(preview) {}
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        auto& preview=checked(); const auto bars=toolbars(); const auto key=text(name).toCaseFolded();
        if (key=="activemenubar" && args.empty()) {
            for (auto* bar : bars) if (qobject_cast<QMenuBar*>(bar))
                return linaccess::VbaValue::reference(makePreviewCommandBarObject(preview,bar));
            throw linaccess::VbaRuntimeError(5,"Active menu bar unavailable");
        }
        if (key=="count" && args.empty()) return linaccess::VbaValue::numeric(bars.size());
        QString target;
        if (key=="item" && args.size()==1) {
            if (args[0].kind==linaccess::VbaValue::Kind::Number) {
                const auto index=linaccess::sqlFieldValue(args[0],"INTEGER").toLongLong();
                if (index<1 || index>bars.size()) throw linaccess::VbaRuntimeError(5,"Command bar index out of range");
                return linaccess::VbaValue::reference(makePreviewCommandBarObject(preview,bars[index-1]));
            }
            target=text(args[0].asText());
        } else if (args.empty()) target=text(name);
        else throw linaccess::VbaRuntimeError(450,"Unexpected command bars arguments");
        for (auto* bar : bars) {
            const auto barName=bar==preview.printToolbar_ ? QString("Print Preview") : qobject_cast<QMenuBar*>(bar) ? QString("Menu Bar") : bar->windowTitle();
            if (barName.compare(target,Qt::CaseInsensitive)==0)
                return linaccess::VbaValue::reference(makePreviewCommandBarObject(preview,bar));
        }
        throw linaccess::VbaRuntimeError(5,"Command bar unavailable");
    }
    linaccess::VbaValue item(std::string_view name) override { return member("Item",{linaccess::VbaValue::string(std::string(name))}); }
    std::vector<linaccess::VbaValue> enumerate() override {
        auto& preview=checked(); std::vector<linaccess::VbaValue> values;
        for (auto* bar : toolbars()) values.push_back(linaccess::VbaValue::reference(makePreviewCommandBarObject(preview,bar)));
        return values;
    }
private:
    QList<QWidget*> toolbars() const {
        const auto& preview=checked(); QList<QWidget*> bars;
        if (preview.printToolbar_) bars.append(preview.printToolbar_);
        for (auto* parent=preview.parentWidget();parent;parent=parent->parentWidget()) {
            if (auto* window=qobject_cast<QMainWindow*>(parent)) {
                for (auto* bar : window->findChildren<QToolBar*>(QString(),Qt::FindDirectChildrenOnly))
                    if (!bars.contains(bar)) bars.append(bar);
                if (auto* menu=qobject_cast<QMenuBar*>(window->menuWidget());menu && !bars.contains(menu)) bars.append(menu);
                break;
            }
        }
        return bars;
    }
};
// An actual native table/query page, with its own lifetime and selection.
// A saved reference never retargets to a different active tab or project.
class NativeDataSheetObject final : public linaccess::VbaObject {
public:
    NativeDataSheetObject(QSqlDatabase db,QWidget* page,QTabWidget* tabs,QMainWindow* owner)
        :db_(std::move(db)),page_(page),tabs_(tabs),owner_(owner),generation_(owner->property("la_project_generation")),name_(page->property("la_project_object_name").toString()),kind_(page->property("la_project_object_kind").toString()){}
    bool matches(QWidget* page) const {return page_&&page_==page;}
    bool isNativeType(std::string_view type) const override {return type=="access.form";}
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        using linaccess::VbaRuntimeError;using linaccess::VbaValue;
        if(!args.empty())throw VbaRuntimeError(450,"Unexpected datasheet property arguments");
        auto* grid=checkedGrid();const auto key=text(name).toCaseFolded();
        if(key=="name")return VbaValue::string(bytes(name_));
        if(key=="currentview")return VbaValue::longInteger(2);
        if(key=="currentrecord") {if(!grid->currentIndex().isValid())throw VbaRuntimeError(2105,"Datasheet has no current record");return VbaValue::longInteger(grid->currentIndex().row()+1);}
        if(nativeRectanglePropertyName(key))return nativeRectangleProperty(nativeSheetRectangle(*grid),key);
        throw VbaRuntimeError(438,"Native table/query datasheet property unsupported");
    }
    void assign(std::string_view name,const linaccess::VbaValue& value) override {
        using linaccess::VbaRuntimeError;auto* grid=checkedGrid();const auto key=text(name).toCaseFolded();
        if(!nativeRectanglePropertyName(key))throw VbaRuntimeError(3251,"Native datasheet property changes unsupported");
        const auto scalar=linaccess::scalarVbaValue(value);if(scalar.kind==linaccess::VbaValue::Kind::Null)throw VbaRuntimeError(94,"Invalid Null selection property");
        const auto number=linaccess::coerceVbaModuleValue(scalar,"long").asNumber();
        const bool dimension=key=="selheight"||key=="selwidth";
        if(dimension&&number==0&&grid->selectionModel()){grid->selectionModel()->clearSelection();return;}
        if(number<1)throw VbaRuntimeError(5,"Invalid datasheet selection position or dimension");
        // Positive writes use only a proven partial rectangle on the focused
        // actual sheet. They must not move the active record/cell or commit
        // a native editor. Header-origin whole-row/column ranges and
        // initialization from a current cell alone have distinct Access rules.
        auto* focus=QApplication::focusWidget();
        if(tabs_->currentWidget()!=page_||!page_->isVisible()||!AccessFormPreview::databaseWindowActive(owner_)||
           (focus!=grid&&focus!=grid->viewport())||QApplication::activeModalWidget())
            throw VbaRuntimeError(3251,"Selection change requires the focused native datasheet");
        for(auto* candidate:grid->viewport()->findChildren<QWidget*>(QString{},Qt::FindDirectChildrenOnly))
            if(!candidate->isHidden()&&candidate->property("la_cell_index").value<QPersistentModelIndex>().isValid())
                throw VbaRuntimeError(2501,"Finish the current cell editor before changing the selection");
        const auto visible=nativeVisibleSheetColumns(*grid);
        auto rectangle=nativeSheetRectangle(*grid);
        const int rows=grid->model()->rowCount(),columns=visible.size();
        if(rectangle.height<1||rectangle.width<1||rectangle.height==rows||rectangle.width==columns)
            throw VbaRuntimeError(3251,"Only an existing partial rectangular selection can be changed");
        if(key=="seltop")rectangle.top=number;
        else if(key=="selleft")rectangle.left=number;
        else if(key=="selheight")rectangle.height=number;
        else rectangle.width=number;
        if(qint64(rectangle.top)+rectangle.height-1>rows||qint64(rectangle.left)+rectangle.width-1>columns)
            throw VbaRuntimeError(5,"Datasheet selection exceeds current visible bounds");
        if(rectangle.height==rows||rectangle.width==columns||qint64(rectangle.height)*rectangle.width<2||qint64(rectangle.height)*rectangle.width>1000000)
            throw VbaRuntimeError(3251,"Resulting selection rectangle unsupported");
        const QPersistentModelIndex current(grid->currentIndex());const int visual=visible.indexOf(current.column())+1,row=current.row()+1;
        if(!current.isValid()||row<rectangle.top||row>=qint64(rectangle.top)+rectangle.height||
           visual<rectangle.left||visual>=qint64(rectangle.left)+rectangle.width)
            throw VbaRuntimeError(3251,"Selection change would exclude the current cell");
        QItemSelection selection;
        for(int col=rectangle.left-1;col<rectangle.left-1+rectangle.width;++col) {
            const auto first=grid->model()->index(rectangle.top-1,visible[col]),last=grid->model()->index(rectangle.top-2+rectangle.height,visible[col]);
            if(!first.isValid()||!last.isValid())throw VbaRuntimeError(3251,"Selection has no actual model range");
            selection.select(first,last);
        }
        // Real Qt selection only: no synthetic properties, no record writer,
        // and no new active cell (which could invoke form/record validation).
        QPointer<QTableView> alive(grid);grid->selectionModel()->select(selection,QItemSelectionModel::ClearAndSelect);
        if(!alive||checkedGrid()!=alive||!current.isValid()||alive->currentIndex()!=current)
            throw VbaRuntimeError(2501,"Datasheet changed during selection");
    }
private:
    QSqlDatabase db_;QPointer<QWidget> page_;QPointer<QTabWidget> tabs_;QPointer<QMainWindow> owner_;QVariant generation_;QString name_,kind_;
    QTableView* checkedGrid() const {
        using linaccess::VbaRuntimeError;
        if(!page_||!tabs_||!owner_||!db_.isOpen()||tabs_->indexOf(page_)<0||owner_->property("la_project_generation")!=generation_||
            page_->property("la_project_object_generation")!=generation_||page_->property("la_project_object_connection").toString()!=db_.connectionName()||
            page_->property("la_project_object_database").toString()!=db_.databaseName()||page_->property("la_project_object_name").toString()!=name_||page_->property("la_project_object_kind").toString()!=kind_)
            throw VbaRuntimeError(3420,"Native datasheet reference is closed or changed");
        QTableView* found=nullptr;
        for(auto* grid:page_->findChildren<QTableView*>())if(qobject_cast<linaccess::AccessTableModel*>(grid->model())||dynamic_cast<linaccess::AccessQueryModel*>(grid->model())) {
            if(found)throw VbaRuntimeError(5,"Native datasheet grid ambiguous");found=grid;
        }
        if(!found)throw VbaRuntimeError(2474,"Native datasheet grid unavailable");return found;
    }
};
class PreviewScreenObject final : public linaccess::VbaObject, private PreviewObjectBase {
public:
    explicit PreviewScreenObject(AccessFormPreview& preview):PreviewObjectBase(preview) {}
    PreviewScreenObject(QSqlDatabase database,std::function<void()> guard):database_(std::move(database)),projectGuard_(std::move(guard)) {}
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        const auto database=contextDatabase(); const auto key=text(name).toCaseFolded();
        if (!args.empty()) throw linaccess::VbaRuntimeError(450,"Unexpected Screen arguments");
        if(key=="mousepointer") return linaccess::nativeMousePointer();
        if (key=="activeform") {
            if(AccessFormPreview::databaseWindowActive()) throw linaccess::VbaRuntimeError(2450,"Active form unavailable in database window");
            auto* form=activePreviewDocument();
            if (!form) for (auto* widget=QApplication::activeWindow();widget;widget=widget->parentWidget())
                if (auto* candidate=dynamic_cast<AccessFormPreview*>(widget)) { form=candidate; break; }
            if (form && !form->closed_ && !form->openCancelled_ && form->db_.connectionName()==database.connectionName()
                && form->db_.databaseName()==database.databaseName() && form->layout_.kind==linaccess::AccessDocumentKind::Form)
                return linaccess::VbaValue::reference(makePreviewFormObject(*form));
            throw linaccess::VbaRuntimeError(2450,"Active form unavailable");
        }
        if (key=="activereport") {
            auto* report=activePreviewDocument();
            if (!AccessFormPreview::databaseWindowActive() && database.isOpen()
                && report && report->opened_ && !report->closed_ && !report->closing_ && !report->openCancelled_
                && report->isWindow() && report->isVisible() && report->layout_.kind==linaccess::AccessDocumentKind::Report
                && report->db_.connectionName()==database.connectionName() && report->db_.databaseName()==database.databaseName())
                return linaccess::VbaValue::reference(makePreviewFormObject(*report));
            throw linaccess::VbaRuntimeError(2450,"Active report unavailable");
        }
        if(key=="activedatasheet") {
            if(!AccessFormPreview::databaseWindowActive()) {
                auto* form=activePreviewDocument();auto* focus=QApplication::focusWidget();
                if(form&&!form->closed_&&!form->closing_&&!form->openCancelled_&&form->db_.connectionName()==database.connectionName()&&form->db_.databaseName()==database.databaseName()&&
                   form->layout_.kind==linaccess::AccessDocumentKind::Form) {
                    if(auto* child=form->focusedReadOnlyDatasheetChild(focus))
                        return linaccess::VbaValue::reference(makePreviewFormObject(*child));
                    if(focusedNativeFormDatasheet(*form,focus))
                        return linaccess::VbaValue::reference(makePreviewFormObject(*form));
                }
            }
            if(!activePreviewDocument()&&AccessFormPreview::databaseWindowActive()) {
                auto* focus=QApplication::focusWidget();QWidget* page=nullptr;QTabWidget* tabs=nullptr;QMainWindow* owner=nullptr;QTableView* grid=nullptr;
                for(auto* ancestor=focus;ancestor;ancestor=ancestor->parentWidget()) {
                    if(!grid)grid=qobject_cast<QTableView*>(ancestor);
                    const auto kind=ancestor->property("la_project_object_kind").toString();
                    if(!page&&ancestor->property("la_project_object_scope").toString()=="tab"&&(kind=="table"||kind=="query"))page=ancestor;
                    if(page&&!tabs)tabs=qobject_cast<QTabWidget*>(ancestor);
                    if(tabs&&!owner)owner=qobject_cast<QMainWindow*>(ancestor);
                }
                if(grid&&page&&tabs&&owner&&tabs->currentWidget()==page&&page->isVisible()&&AccessFormPreview::databaseWindowActive(owner)&&
                   (qobject_cast<linaccess::AccessTableModel*>(grid->model())||dynamic_cast<linaccess::AccessQueryModel*>(grid->model()))&&
                   page->property("la_project_object_connection").toString()==database.connectionName()&&page->property("la_project_object_database").toString()==database.databaseName()&&
                   page->property("la_project_object_generation")==owner->property("la_project_generation")) {
                    if(auto existing=dataSheets_.value(page).lock();existing&&existing->matches(page))return linaccess::VbaValue::reference(existing);
                    auto actual=std::make_shared<NativeDataSheetObject>(database,page,tabs,owner);dataSheets_.insert(page,actual);return linaccess::VbaValue::reference(actual);
                }
            }
            throw linaccess::VbaRuntimeError(2474,"Active datasheet unavailable");
        }
        if (key=="activecontrol") {
            if(AccessFormPreview::databaseWindowActive()) throw linaccess::VbaRuntimeError(2474,"Active control unavailable in database window");
            QWidget* focus=QApplication::focusWidget();
            if (auto* document=activePreviewDocument();document && !document->closed_ && !document->openCancelled_
                && document->db_.connectionName()==database.connectionName() && document->db_.databaseName()==database.databaseName())
                focus=document->focusWidget();
            if(auto* form=activePreviewDocument();form&&!form->recordSelected_&&!form->closed_&&!form->openCancelled_&&
                form->db_.connectionName()==database.connectionName()&&form->db_.databaseName()==database.databaseName()) {
                const auto name=focusedNativeFormDatasheetControl(*form,focus);
                if(!name.isEmpty())return linaccess::VbaValue::reference(makePreviewControlObject(*form,name));
            }
            for (auto* focused=focus;focused;focused=focused->parentWidget())
                for (auto* widget:QApplication::allWidgets()) {
                    auto* form=dynamic_cast<AccessFormPreview*>(widget);
                    if (!form || form->closed_ || form->openCancelled_ || form->db_.connectionName()!=database.connectionName() || form->db_.databaseName()!=database.databaseName()) continue;
                    for (auto it=form->controls_.cbegin();it!=form->controls_.cend();++it)
                        if (it.value()==focused) return linaccess::VbaValue::reference(makePreviewControlObject(*form,it.key()));
                }
            throw linaccess::VbaRuntimeError(2474,"Active control unavailable");
        }
        throw linaccess::VbaRuntimeError(438,"Screen member unsupported");
    }
    void assign(std::string_view name,const linaccess::VbaValue& value) override {
        (void)contextDatabase();
        if(text(name).compare("MousePointer",Qt::CaseInsensitive)!=0) throw linaccess::VbaRuntimeError(383,"Screen property is read-only");
        const auto pointer=linaccess::coerceVbaModuleValue(linaccess::scalarVbaValue(value),"long").number;
        if(pointer!=0 && pointer!=11) throw linaccess::VbaRuntimeError(3251,"Screen mouse pointer shape is unsupported");
        (void)contextDatabase();linaccess::nativeHourglass(pointer==11);
    }
private:
    QSqlDatabase database_;std::function<void()> projectGuard_;QMap<QWidget*,std::weak_ptr<NativeDataSheetObject>> dataSheets_;
    QSqlDatabase contextDatabase() const {if(projectGuard_) {projectGuard_();return database_;}return checked().db_;}
};
class PreviewDoCmdObject final : public linaccess::VbaObject, private PreviewObjectBase {
public:
    explicit PreviewDoCmdObject(AccessFormPreview& preview) : PreviewObjectBase(preview) {}
    std::optional<linaccess::VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        const auto key=text(name).toCaseFolded();
        using Signature=linaccess::VbaArgumentSignature;
        if(key=="echo") return Signature{{"EchoOn","StatusBarText"},1};
        if(key=="hourglass") return Signature{{"HourglassOn"},1};
        if(key=="setwarnings") return Signature{{"WarningsOn"},1};
        if(key=="opentable") return Signature{{"TableName","View","DataMode"},1};
        if(key=="openmodule") return Signature{{"ModuleName","ProcedureName"},0};
        if(key=="openquery") return Signature{{"QueryName","View","DataMode"},1};
        if(key=="rename") return Signature{{"NewName","ObjectType","OldName"},1};
        if(key=="copyobject") return Signature{{"DestinationDatabase","NewName","SourceObjectType","SourceObjectName"},0};
        if(key=="deleteobject") return Signature{{"ObjectType","ObjectName"},0};
        if(key=="openform") return Signature{{"FormName","View","FilterName","WhereCondition","DataMode","WindowMode","OpenArgs"},1};
        if(key=="openreport") return Signature{{"ReportName","View","FilterName","WhereCondition","WindowMode","OpenArgs"},1};
        if(key=="close") return Signature{{"ObjectType","ObjectName","Save"},0};
        if(key=="save") return Signature{{"ObjectType","ObjectName"},0};
        if(key=="repaintobject") return Signature{{"ObjectType","ObjectName"},0};
        if(key=="movesize") return Signature{{"Right","Down","Width","Height"},0};
        if(key=="applyfilter") return Signature{{"FilterName","WhereCondition"},0};
        if(key=="showallrecords") return Signature{{},0};
        if(key=="gotorecord") return Signature{{"ObjectType","ObjectName","Record","Offset"},0};
        if(key=="quit") return Signature{{"Options"},0};
        if(key=="transfertext") return Signature{{"TransferType","SpecificationName","TableName","FileName","HasFieldNames","HTMLTableName","CodePage"},0};
        if(key=="outputto") return Signature{{"ObjectType","ObjectName","OutputFormat","OutputFile","AutoStart","TemplateFile","Encoding"},4};
        if(key=="transferdatabase") return Signature{{"TransferType","DatabaseType","DatabaseName","ObjectType","Source","Destination","StructureOnly","StoreLogin"},0};
        if(key=="runsql") return Signature{{"SQLStatement","UseTransaction"},1};
        if(key=="runcommand") return Signature{{"Command"},1};
        if(key=="printout") return Signature{{"PrintRange","PageFrom","PageTo","PrintQuality","Copies","CollateCopies"},0};
        if(key=="runmacro") return Signature{{"MacroName","RepeatCount","RepeatExpression"},1};
        if(key=="cancelevent") return Signature{{},0};
        if(key=="sendkeys") return Signature{{"Keys","Wait"},1};
        if(key=="findnext") return Signature{{},0};
        if(key=="findrecord") return Signature{{"FindWhat","Match","MatchCase","Search","SearchAsFormatted","OnlyCurrentField","FindFirst"},1};
        if(key=="gotocontrol") return Signature{{"ControlName"},1};
        if(key=="requery") return Signature{{"ControlName"},0};
        if(key=="selectobject") return Signature{{"ObjectType","ObjectName","InDatabaseWindow"},1};
        if(key=="domenuitem") return Signature{{"MenuBar","MenuName","Command","Subcommand","Version"},3};
        return {};
    }
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        auto& preview=checked(); const auto key=text(name).toCaseFolded();
        if(key=="findnext"){if(!args.empty())throw linaccess::VbaRuntimeError(450,"FindNext takes no arguments");return dispatchPreviewDocumentCommand(preview,"findnext",{});}
        if (key=="save" || key=="domenuitem" || key=="runcommand" || key=="sendkeys" || key=="findrecord" || key=="gotorecord" || key=="requery" || key=="maximize" || key=="minimize" || key=="restore" || key=="runsql" || key=="selectobject")
            return dispatchPreviewDocumentCommand(preview,key.toStdString(),args);
        if(key=="cancelevent") {
            if(!args.empty()) throw linaccess::VbaRuntimeError(450,"CancelEvent requires no arguments");
            if(!preview.property("la_bound_event_can_cancel").toBool()) throw linaccess::VbaRuntimeError(3251,"CancelEvent requires a supported cancellable event");
            preview.setProperty("la_bound_event_cancelled",true);return {};
        }
        if(key=="printout") {
            std::vector<linaccess::VbaValue> values;
            for(const auto& argument:args){values.push_back(linaccess::scalarVbaValue(argument));(void)checked();}
            const auto options=linaccess::nativePrintOutArguments(values);
            auto* active=activePreviewDocument();
            if(!active || active->documentKind()!=linaccess::AccessDocumentKind::Report ||
                !AccessFormPreview::projectDocuments(preview.db_).contains(active) || active->printingDocument_ ||
                QApplication::activeModalWidget())throw linaccess::VbaRuntimeError(2046,"PrintOut requires an active report in this project");
            enterNativeUiExecution();const auto leave=qScopeGuard([]{leaveNativeUiExecution();});
            QScopedValueRollback<bool> printing(active->printingDocument_,true);
            active->printReportDirect(&options);
            (void)checked();return {};
        }
        if(key=="transferdatabase"){std::vector<linaccess::VbaValue> values;for(const auto& argument:args){values.push_back(linaccess::scalarVbaValue(argument));(void)checked();}(void)linaccess::nativeTransferDatabase(preview.db_,values);(void)checked();return {};}
        if(key=="transfertext"){std::vector<linaccess::VbaValue> values;for(const auto& argument:args){values.push_back(linaccess::scalarVbaValue(argument));(void)checked();}(void)linaccess::nativeTransferText(preview.db_,values);(void)checked();return {};}
        if(key=="outputto"){std::vector<linaccess::VbaValue> values;for(const auto& argument:args){values.push_back(linaccess::scalarVbaValue(argument));(void)checked();}(void)linaccess::nativeOutputTo(preview.db_,values);(void)checked();return {};}
        if(key=="applyfilter" || key=="showallrecords") {std::vector<linaccess::VbaValue> values;for(const auto& argument:args) {values.push_back(linaccess::scalarVbaValue(argument));(void)checked();}return nativeProjectApplyFilter(preview.db_,&preview,values,key=="showallrecords",&preview);}
        if(key=="repaintobject") {std::vector<linaccess::VbaValue> values;for(const auto& argument:args) {values.push_back(linaccess::scalarVbaValue(argument));(void)checked();}return nativeProjectRepaintObject(preview.db_,&preview,values,&preview);}
        if(key=="movesize") {
            std::vector<linaccess::VbaValue> values;for(const auto& argument:args){values.push_back(linaccess::scalarVbaValue(argument));(void)checked();}
            nativeProjectMoveSize(preview.db_,&preview,values);(void)checked();return {};
        }
        if(key=="runmacro") {
            enterNativeUiExecution();const auto leave=qScopeGuard([] {leaveNativeUiExecution();});
            linaccess::runNativeMacro(preview.db_,args,[&] {(void)checked();},
                [&](const QString& expression) {return checked().evalExpression(expression.toUtf8().toStdString());},
                [&](const linaccess::NativeMacroAction& action) {
                    if(action.name=="MessageBox") linaccess::nativeMacroMessageBox(&checked(),action.arguments,[&](const QString& expression) {return checked().evalExpression(expression.toUtf8().toStdString());},[&] {(void)checked();});
                    else if(action.name=="MoveSize") {
                        auto& form=checked();
                        nativeProjectMoveSize(form.db_,&form,action.arguments);
                    } else if(action.name=="SetValue") runNativeMacroSetValue(checked(),action.arguments);
                    else if(action.name=="SendKeys") runNativeMacroKeys(checked(),action.arguments);
                    else if(action.name=="RunCode") runNativeMacroFunction(checked(),action.arguments.front().asText());
                    else {
                        auto forwarded=action.arguments;
                        if(QStringList{"Close","OpenTable","OpenQuery","Requery","RunSQL","SelectObject"}.contains(action.name))
                            for(auto& value:forwarded) if(value.kind==linaccess::VbaValue::Kind::Missing) value=linaccess::VbaValue::empty();
                        (void)member(action.name.toStdString(),forwarded);
                    }
                },[] {linaccess::restoreNativeEcho();});
            return {};
        }

        if(key=="setwarnings") return linaccess::nativeSetWarnings(args,[&] {(void)checked();});
        if(key=="echo") return linaccess::nativeEcho(preview,args);
        if(key=="hourglass") {
            if(args.size()!=1 || args[0].kind==linaccess::VbaValue::Kind::Missing) throw linaccess::VbaRuntimeError(450,"Hourglass requires one Boolean argument");
            linaccess::nativeHourglass(linaccess::coerceVbaModuleValue(linaccess::scalarVbaValue(args[0]),"boolean").boolean);
            return {};
        }
        if(key=="deleteobject") {
            if(args.size()>2) throw linaccess::VbaRuntimeError(450,"DeleteObject accepts at most two arguments");const QPointer<AccessFormPreview> guard=&preview;std::vector<linaccess::VbaValue> values;
            for(const auto& argument:args) {const auto value=linaccess::scalarVbaValue(argument);if(!guard) throw linaccess::VbaRuntimeError(3420,"DeleteObject caller is no longer available");if(value.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null DeleteObject argument");values.push_back(value);}
            if(values.size()!=2 || values[0].kind==linaccess::VbaValue::Kind::Missing || values[1].kind==linaccess::VbaValue::Kind::Missing) throw linaccess::VbaRuntimeError(3251,"DeleteObject currently requires explicit ObjectType and ObjectName");
            const auto name=text(values[1].asText());const int type=static_cast<int>(linaccess::coerceVbaModuleValue(values[0],"long").number);QWidget* owner=nullptr;for(auto* ancestor=guard->parentWidget();ancestor;ancestor=ancestor->parentWidget()) if(qobject_cast<QMainWindow*>(ancestor)) {owner=ancestor;break;}
            QVariantMap result;if(!owner || owner->metaObject()->indexOfMethod("deleteDatabaseObject(int,QString)")<0 || !QMetaObject::invokeMethod(owner,"deleteDatabaseObject",Qt::DirectConnection,Q_RETURN_ARG(QVariantMap,result),Q_ARG(int,type),Q_ARG(QString,name))) throw linaccess::VbaRuntimeError(3251,"Native object deletion is unavailable");
            if(linaccess::vbaExecutionStopRequested()) throw linaccess::VbaExecutionStopped{};if(const int error=result.value("error").toInt()) throw linaccess::VbaRuntimeError(error,result.value("description").toString().toStdString());return {};
        }
        if(key=="copyobject") {
            if(args.size()>4) throw linaccess::VbaRuntimeError(450,"CopyObject accepts at most four arguments");
            const QPointer<AccessFormPreview> guard=&preview;std::vector<linaccess::VbaValue> values;
            for(const auto& argument:args) {const auto value=linaccess::scalarVbaValue(argument);if(!guard) throw linaccess::VbaRuntimeError(3420,"CopyObject caller is no longer available");if(value.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null CopyObject argument");values.push_back(value);}
            if(values.size()!=4 || values[1].kind==linaccess::VbaValue::Kind::Missing || values[2].kind==linaccess::VbaValue::Kind::Missing || values[3].kind==linaccess::VbaValue::Kind::Missing)
                throw linaccess::VbaRuntimeError(3251,"CopyObject requires an explicit new name, source type and source name");
            if(values[0].kind!=linaccess::VbaValue::Kind::Missing && !linaccess::coerceVbaModuleValue(values[0],"string").asText().empty()) throw linaccess::VbaRuntimeError(3251,"CopyObject into another database is not implemented");
            const auto newName=text(linaccess::coerceVbaModuleValue(values[1],"string").asText()),oldName=text(linaccess::coerceVbaModuleValue(values[3],"string").asText());const int type=static_cast<int>(linaccess::coerceVbaModuleValue(values[2],"long").number);QWidget* owner=nullptr;
            for(auto* ancestor=guard->parentWidget();ancestor;ancestor=ancestor->parentWidget()) if(qobject_cast<QMainWindow*>(ancestor)) {owner=ancestor;break;}
            QVariantMap result;if(!owner || !QMetaObject::invokeMethod(owner,"copyDatabaseObject",Qt::DirectConnection,Q_RETURN_ARG(QVariantMap,result),Q_ARG(QString,newName),Q_ARG(int,type),Q_ARG(QString,oldName))) throw linaccess::VbaRuntimeError(3251,"Native object copy is unavailable");
            if(linaccess::vbaExecutionStopRequested()) throw linaccess::VbaExecutionStopped{};
            if(const int error=result.value("error").toInt()) throw linaccess::VbaRuntimeError(error,result.value("description").toString().toStdString());return {};
        }
        if(key=="rename") {
            if(args.empty() || args.size()>3 || args[0].kind==linaccess::VbaValue::Kind::Missing) throw linaccess::VbaRuntimeError(450,"Rename requires a new name and at most three arguments");
            const QPointer<AccessFormPreview> guard=&preview;std::vector<linaccess::VbaValue> values;
            for(const auto& argument:args) {const auto value=linaccess::scalarVbaValue(argument);if(!guard) throw linaccess::VbaRuntimeError(3420,"Rename caller is no longer available");if(value.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null Rename argument");values.push_back(value);}
            if(values.size()!=3 || values[1].kind==linaccess::VbaValue::Kind::Missing || values[2].kind==linaccess::VbaValue::Kind::Missing) throw linaccess::VbaRuntimeError(3251,"Rename currently requires explicit ObjectType and OldName");
            const auto newName=text(values[0].asText()),oldName=text(values[2].asText());const int type=static_cast<int>(linaccess::coerceVbaModuleValue(values[1],"long").number);QWidget* owner=nullptr;
            for(auto* ancestor=guard->parentWidget();ancestor;ancestor=ancestor->parentWidget()) if(qobject_cast<QMainWindow*>(ancestor)) {owner=ancestor;break;}
            QVariantMap result;if(!owner || owner->metaObject()->indexOfMethod("renameDatabaseObject(QString,int,QString)")<0 || !QMetaObject::invokeMethod(owner,"renameDatabaseObject",Qt::DirectConnection,Q_RETURN_ARG(QVariantMap,result),Q_ARG(QString,newName),Q_ARG(int,type),Q_ARG(QString,oldName))) throw linaccess::VbaRuntimeError(3251,"Native object rename is unavailable");
            if(linaccess::vbaExecutionStopRequested()) throw linaccess::VbaExecutionStopped{};
            if(const int error=result.value("error").toInt()) throw linaccess::VbaRuntimeError(error,result.value("description").toString().toStdString());return {};
        }
        if(key=="openquery") {
            if(args.empty() || args.size()>3 || args[0].kind==linaccess::VbaValue::Kind::Missing) throw linaccess::VbaRuntimeError(450,"OpenQuery requires a query name and at most three arguments");
            std::vector<linaccess::VbaValue> values;
            for(const auto& argument:args) {
                auto value=linaccess::scalarVbaValue(argument);
                if(value.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null OpenQuery argument");
                values.push_back(std::move(value));
            }
            const auto optionalNumber=[&](std::size_t index,int fallback) {
                return index>=values.size() || values[index].kind==linaccess::VbaValue::Kind::Missing ? fallback
                    : static_cast<int>(linaccess::coerceVbaModuleValue(values[index],"long").number);
            };
            const auto queryName=text(values[0].asText()); const int view=optionalNumber(1,0),mode=optionalNumber(2,1);
            QWidget* owner=nullptr;
            for(auto* ancestor=preview.parentWidget();ancestor;ancestor=ancestor->parentWidget())
                if(qobject_cast<QMainWindow*>(ancestor)) { owner=ancestor; break; }
            QVariantMap result;
            if(!owner || owner->metaObject()->indexOfMethod("openQueryDocument(QString,int,int)")<0
                || !QMetaObject::invokeMethod(owner,"openQueryDocument",Qt::DirectConnection,Q_RETURN_ARG(QVariantMap,result),Q_ARG(QString,queryName),Q_ARG(int,view),Q_ARG(int,mode)))
                throw linaccess::VbaRuntimeError(3251,"Native query opening is unavailable");
            if(linaccess::vbaExecutionStopRequested()) throw linaccess::VbaExecutionStopped{};
            if(const int error=result.value("error").toInt()) throw linaccess::VbaRuntimeError(error,result.value("description").toString().toStdString());
            preview.setProperty("la_explicit_table_context",true); return {};
        }
        if(key=="openmodule") {
            std::vector<linaccess::VbaValue> values;for(const auto& argument:args) {values.push_back(linaccess::scalarVbaValue(argument));(void)checked();}
            const auto request=linaccess::nativeModuleOpenArguments(values);QWidget* owner=nullptr;
            for(auto* ancestor=preview.parentWidget();ancestor;ancestor=ancestor->parentWidget()) if(qobject_cast<QMainWindow*>(ancestor)) {owner=ancestor;break;}
            QVariantMap result;if(!owner || !QMetaObject::invokeMethod(owner,"openModuleDocument",Qt::DirectConnection,Q_RETURN_ARG(QVariantMap,result),Q_ARG(QString,request.name),Q_ARG(QString,request.procedure))) throw linaccess::VbaRuntimeError(3251,"Native module opening unavailable");
            (void)checked();if(const int error=result.value("error").toInt()) throw linaccess::VbaRuntimeError(error,result.value("description").toString().toStdString());return {};
        }
        if(key=="opentable") {
            if(args.empty() || args.size()>3 || args[0].kind==linaccess::VbaValue::Kind::Missing) throw linaccess::VbaRuntimeError(450,"OpenTable requires a table name and at most three arguments");
            std::vector<linaccess::VbaValue> values;
            for(const auto& argument:args) {
                auto value=linaccess::scalarVbaValue(argument);
                if(value.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null OpenTable argument");
                values.push_back(std::move(value));
            }
            const auto optionalNumber=[&](std::size_t index,int fallback) {
                if(index>=values.size() || values[index].kind==linaccess::VbaValue::Kind::Missing) return fallback;
                return static_cast<int>(linaccess::coerceVbaModuleValue(values[index],"long").number);
            };
            const auto tableName=text(values[0].asText()); const int view=optionalNumber(1,0),mode=optionalNumber(2,1);
            QWidget* owner=nullptr;
            for(auto* ancestor=preview.parentWidget();ancestor;ancestor=ancestor->parentWidget())
                if(qobject_cast<QMainWindow*>(ancestor)) { owner=ancestor; break; }
            int error=0;
            if(!owner || owner->metaObject()->indexOfMethod("openTableDocument(QString,int,int)")<0
                || !QMetaObject::invokeMethod(owner,"openTableDocument",Qt::DirectConnection,Q_RETURN_ARG(int,error),Q_ARG(QString,tableName),Q_ARG(int,view),Q_ARG(int,mode)))
                throw linaccess::VbaRuntimeError(3251,"Native table opening is unavailable");
            if(error) throw linaccess::VbaRuntimeError(error,"Native table opening failed");
            preview.setProperty("la_explicit_table_context",true);
            return {};
        }
        if (key=="gotocontrol") {
            if (args.size()!=1 || args[0].kind==linaccess::VbaValue::Kind::Missing) throw linaccess::VbaRuntimeError(450,"GoToControl requires a control name");
            if (args[0].kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null control name");
            auto requested=text(args[0].asText());
            if (requested.startsWith('[') && requested.endsWith(']')) { requested=requested.mid(1,requested.size()-2); requested.replace("]]","]"); }
            auto* active=activePreviewDocument();
            if((preview.hasActivated_||preview.property("la_explicit_table_context").toBool())&&AccessFormPreview::databaseWindowActive()) {
                for(auto* owner=preview.parentWidget();owner;owner=owner->parentWidget())if(owner->metaObject()->indexOfMethod("focusDataDocumentField(QString,QString)")>=0) {
                    QVariantMap result;const auto connection=preview.db_.connectionName();
                    const bool invoked=QMetaObject::invokeMethod(owner,"focusDataDocumentField",Qt::DirectConnection,Q_RETURN_ARG(QVariantMap,result),Q_ARG(QString,requested),Q_ARG(QString,connection));(void)checked();
                    if(const int error=result.value("error").toInt())throw linaccess::VbaRuntimeError(error,result.value("description").toString().toStdString());
                    if(invoked&&result.value("handled").toBool()){preview.setProperty("la_explicit_table_context",true);return {};}
                    break;
                }
                throw linaccess::VbaRuntimeError(2046,"GoToControl requires an active native document");
            }
            auto& activeTarget=preview.opened_ && active && !active->closed_ && !active->openCancelled_
                && active->db_.connectionName()==preview.db_.connectionName() && active->db_.databaseName()==preview.db_.databaseName() ? *active : preview;
            auto* child=activeTarget.focusedReadOnlyDatasheetChild(QApplication::focusWidget());
            auto& target=child?*child:activeTarget;
            makePreviewFormObject(target)->member("Controls",{linaccess::VbaValue::string(bytes(requested))}).object->member("SetFocus",{});
            auto* widget=target.controls_.value(requested.toCaseFolded()).data();
            if (auto* editor=qobject_cast<QLineEdit*>(widget)) editor->selectAll();
            else if (auto* combo=qobject_cast<QComboBox*>(widget);combo && combo->isEditable()) combo->lineEdit()->selectAll();
            return {};
        }
        if (key=="quit") {
            if (args.size()>1) throw linaccess::VbaRuntimeError(450,"Quit accepts one option");
            if (!args.empty() && args[0].kind!=linaccess::VbaValue::Kind::Empty) {
                if (args[0].kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null Quit option");
                if (linaccess::sqlFieldValue(args[0],"INTEGER4").toLongLong()!=1)
                    throw linaccess::VbaRuntimeError(3251,"Quit prompt/save-none design options unsupported");
            }
            AccessFormPreview::quitApplication(); return {};
        }
        if (key=="openreport") {
            std::vector<linaccess::VbaValue> values;for(const auto& argument:args) {values.push_back(linaccess::scalarVbaValue(argument));(void)checked();}
            const auto request=linaccess::nativeReportOpenArguments(values);preview.openOtherDocument(linaccess::AccessDocumentKind::Report,request.name,request.where,request.openArgs,request.windowMode,-1,request.print,request.namedFilter);return {};
        }
        if (key=="openform") {
            std::vector<linaccess::VbaValue> values;for(const auto& argument:args) {values.push_back(linaccess::scalarVbaValue(argument));(void)checked();}
            const auto request=linaccess::nativeFormOpenArguments(values);
            preview.openOtherForm(text(request.name),text(request.where),request.openArgs ? std::optional<QString>(text(*request.openArgs)) : std::nullopt,request.windowMode,request.dataMode,request.namedFilter,request.view); return {};
        }
        if (key!="close") throw linaccess::VbaRuntimeError(438,"DoCmd member unsupported");
        if (args.size()>3) throw linaccess::VbaRuntimeError(450,"Unexpected Close arguments");
        for (const auto& arg:args) if (arg.kind==linaccess::VbaValue::Kind::Null)
            throw linaccess::VbaRuntimeError(94,"Invalid Null Close argument");
        const auto number=[](const linaccess::VbaValue& value) {
            const auto integer=linaccess::sqlFieldValue(value,"INTEGER").toLongLong();
            if (integer<std::numeric_limits<std::int32_t>::min() || integer>std::numeric_limits<std::int32_t>::max())
                throw linaccess::VbaRuntimeError(6,"Close argument overflow");
            return static_cast<int>(integer);
        };
        const int type=args.empty() || args[0].kind==linaccess::VbaValue::Kind::Empty ? -1 : number(args[0]);
        const auto objectName=args.size()>1 && args[1].kind!=linaccess::VbaValue::Kind::Empty ? std::optional<QString>(text(args[1].asText())) : std::nullopt;
        const int save=args.size()>2 ? number(args[2]) : 0;
        if(type==5 || type==-1) {
            QWidget* owner=nullptr;for(auto* ancestor=preview.parentWidget();ancestor;ancestor=ancestor->parentWidget()) if(qobject_cast<QMainWindow*>(ancestor)) {owner=ancestor;break;}
            QVariantMap result;const auto target=objectName.value_or(QString{});
            if(owner && owner->metaObject()->indexOfMethod("closeModuleDocument(int,QString,int)")>=0 && QMetaObject::invokeMethod(owner,"closeModuleDocument",Qt::DirectConnection,Q_RETURN_ARG(QVariantMap,result),Q_ARG(int,type),Q_ARG(QString,target),Q_ARG(int,save)) && result.value("handled").toBool()) {
                if(const int error=result.value("error").toInt()) throw linaccess::VbaRuntimeError(error,result.value("description").toString().toStdString());return {};
            }
        }
        if(type==0 || type==1 || (type==-1 && (preview.hasActivated_ || preview.property("la_explicit_table_context").toBool()))) {
            QWidget* owner=nullptr;
            for(auto* ancestor=preview.parentWidget();ancestor;ancestor=ancestor->parentWidget())
                if(qobject_cast<QMainWindow*>(ancestor)) { owner=ancestor; break; }
            for(const auto* method:{"closeQueryDocument","closeTableDocument"}) if(owner && owner->metaObject()->indexOfMethod((QByteArray(method)+"(int,QString,int)").constData())>=0) {
                QVariantMap result; const auto target=objectName.value_or(QString{});
                if(!QMetaObject::invokeMethod(owner,method,Qt::DirectConnection,Q_RETURN_ARG(QVariantMap,result),Q_ARG(int,type),Q_ARG(QString,target),Q_ARG(int,save)))
                    throw linaccess::VbaRuntimeError(3251,"Native data-document close dispatch is unavailable");
                if(result.value("handled").toBool()) {
                    const int error=result.value("error").toInt();
                    if(error) throw linaccess::VbaRuntimeError(error,result.value("description").toString().toStdString());
                    return {};
                }
            }
        }
        preview.closeOtherDocument(type,objectName,save); return {};
    }
};
class NativeCurrentProjectObject;
std::shared_ptr<linaccess::VbaObject> makeNativeProjectCatalog(std::shared_ptr<NativeCurrentProjectObject> project,const QString& kind,std::shared_ptr<linaccess::VbaObject> owner={});
std::shared_ptr<linaccess::VbaObject> makeNativeCurrentData(std::shared_ptr<NativeCurrentProjectObject> project);
class NativeCurrentProjectObject final : public linaccess::VbaObject,public std::enable_shared_from_this<NativeCurrentProjectObject> {
public:
    NativeCurrentProjectObject(QSqlDatabase database,QObject* owner)
        : database_(std::move(database)),identity_(database_.databaseName()),owner_(owner),hasOwner_(owner!=nullptr),
          generation_(owner ? owner->property("la_project_generation").toULongLong() : 0) {}
    std::string_view className() const override { return "CurrentProject"; }
    std::optional<linaccess::VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        const auto key=text(name).toCaseFolded();
        if(key=="allforms" || key=="allreports" || key=="allmacros" || key=="allmodules") return linaccess::VbaArgumentSignature{{"Index"},0};
        return {};
    }
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        check();
        const auto key=text(name).toCaseFolded();
        if(key=="allforms" || key=="allreports" || key=="allmacros" || key=="allmodules") {
            auto& cache=key=="allforms" ? forms_ : key=="allreports" ? reports_ : key=="allmacros" ? macros_ : modules_;
            auto catalog=cache.lock();
            if(!catalog) { catalog=makeNativeProjectCatalog(shared_from_this(),key=="allforms" ? "form" : key=="allreports" ? "report" : key=="allmacros" ? "macro" : "module"); cache=catalog; }
            return args.empty() ? linaccess::VbaValue::reference(catalog) : catalog->member("Item",args);
        }
        if(!args.empty()) throw linaccess::VbaRuntimeError(450,"CurrentProject property requires no arguments");
        if(key!="name" && key!="path" && key!="fullname") throw linaccess::VbaRuntimeError(438,"CurrentProject member unsupported");
        if(database_.driverName()!="QSQLITE" || identity_.isEmpty() || identity_==":memory:" || identity_.startsWith("file:",Qt::CaseInsensitive) || !QFileInfo(identity_).isAbsolute())
            throw linaccess::VbaRuntimeError(3251,"CurrentProject file metadata requires a native file-backed project");
        const QFileInfo file(identity_);
        const auto result=key=="name" ? file.fileName() : key=="path" ? file.absolutePath() : file.absoluteFilePath();
        return linaccess::VbaValue::string(result.toUtf8().toStdString());
    }
    void assign(std::string_view,const linaccess::VbaValue&) override {
        check(); throw linaccess::VbaRuntimeError(438,"CurrentProject metadata is read-only");
    }
    std::shared_ptr<linaccess::VbaObject> currentData() {
        check(); auto data=data_.lock();
        if(!data) { data=makeNativeCurrentData(shared_from_this()); data_=data; }
        return data;
    }
    QStringList catalogNames(const QString& kind) const {
        check();
        if(kind=="module") {QMap<QString,QString> names;QSet<QString> classes;const auto sources=linaccess::standardVbaModuleSources(database_,&names,&classes);QStringList result;for(auto it=sources.begin();it!=sources.end();++it) if(classes.contains(it.key()) || !linaccess::isVbaClassModule(linaccess::decodeVbaSource(it.value()).toUtf8().toStdString())) result.append(names.value(it.key()));return result;}
        QMap<QString,QString> names,imported;
        if(database_.driverName()!="QSQLITE") throw linaccess::VbaRuntimeError(3251,"Native project catalogs require SQLite storage");
        if(kind=="table") {
            QSqlQuery query(database_);
            if(!query.exec("SELECT name FROM main.sqlite_schema WHERE type='table'")) throw linaccess::VbaRuntimeError(3146,"Table catalog query failed");
            qsizetype rows=0;
            while(query.next()) {
                if(++rows>1000000) throw linaccess::VbaRuntimeError(3251,"Native table catalog limit exceeded");
                const auto name=query.value(0).toString();
                if(name.startsWith("_la_",Qt::CaseInsensitive) || name.startsWith("sqlite_",Qt::CaseInsensitive)) continue;
                const auto key=name.toCaseFolded();
                if(names.contains(key)) throw linaccess::VbaRuntimeError(5,"Ambiguous native table catalog name");
                names.insert(key,name);
            }
            if(query.lastError().isValid()) throw linaccess::VbaRuntimeError(3146,"Table catalog fetch failed");
            return names.values();
        }
        QSqlQuery schema(database_);
        if(!schema.exec("SELECT name FROM main.sqlite_schema WHERE type='table' AND (name='_la_objects' COLLATE NOCASE OR name='_la_access_artifacts' COLLATE NOCASE)"))
            throw linaccess::VbaRuntimeError(3146,"Project catalog schema query failed");
        QStringList tables;
        while(schema.next()) tables.push_back(schema.value(0).toString());
        if(schema.lastError().isValid()) throw linaccess::VbaRuntimeError(3146,"Project catalog schema fetch failed");
        if(tables.isEmpty()) throw linaccess::VbaRuntimeError(3251,"Database has no native project catalog");
        qsizetype rows=0;
        for(const auto& table:{QStringLiteral("_la_objects"),QStringLiteral("_la_access_artifacts")}) {
            if(!tables.contains(table,Qt::CaseInsensitive)) continue;
            const bool artifact=table=="_la_access_artifacts";
            QSqlQuery query(database_);
            if(!query.prepare("SELECT name FROM main."+table+" WHERE kind=?"+(artifact ? " ORDER BY id DESC" : "")))
                throw linaccess::VbaRuntimeError(3146,"Project catalog prepare failed");
            query.addBindValue(kind);
            if(!query.exec()) throw linaccess::VbaRuntimeError(3146,"Project catalog query failed");
            while(query.next()) {
                if(++rows>1000000) throw linaccess::VbaRuntimeError(3251,"Native project catalog limit exceeded");
                const auto name=query.value(0).toString(),key=name.toCaseFolded();
                auto& target=artifact ? imported : names;
                if(target.contains(key)) {
                    if(artifact) continue; // Same imported logical name: latest stored version.
                    throw linaccess::VbaRuntimeError(5,"Ambiguous project catalog name");
                }
                target.insert(key,name);
            }
            if(query.lastError().isValid()) throw linaccess::VbaRuntimeError(3146,"Project catalog fetch failed");
        }
        for(auto entry=imported.cbegin();entry!=imported.cend();++entry) {
            if(names.contains(entry.key())) {
                if(kind=="query") {
                    QSqlQuery checkOverlay(database_);checkOverlay.prepare("SELECT definition FROM main._la_objects WHERE kind='query' AND name=?");
                    checkOverlay.addBindValue(names.value(entry.key()));
                    if(checkOverlay.exec()&&checkOverlay.next()) {
                        const auto definition=QJsonDocument::fromJson(checkOverlay.value(0).toByteArray()).object();checkOverlay.finish();
                        if(linaccess::matchesImportedQueryOverlay(database_,names.value(entry.key()),definition))continue;
                    }
                }
                throw linaccess::VbaRuntimeError(5,"Ambiguous native/imported project catalog name");
            }
            names.insert(entry.key(),entry.value());
        }
        return names.values();
    }
    int objectState(const QString& kind,const QString& name) const {
        check(); int state=0;
        if((kind=="form" || kind=="report") && AccessFormPreview::projectObjectLoaded(database_,kind=="form" ? linaccess::AccessDocumentKind::Form : linaccess::AccessDocumentKind::Report,name)) state=1;
        for(auto* widget:QApplication::allWidgets()) {
            if((widget->property("la_project_object_kind").toString()==kind || (kind=="module" && widget->property("la_project_object_kind").toString()=="class"))
                && widget->property("la_project_object_name").toString().compare(name,Qt::CaseInsensitive)==0
                && widget->property("la_project_object_connection").toString()==database_.connectionName()
                && widget->property("la_project_object_database").toString()==identity_
                && widget->property("la_project_object_generation").toULongLong()==generation_) {
                bool open=widget->isVisible();
                if(widget->property("la_project_object_scope").toString()=="tab") {
                    open=false;
                    if(owner_) for(auto* tabs:owner_->findChildren<QTabWidget*>()) if(tabs->indexOf(widget)>=0) { open=true; break; }
                }
                if(open) {
                    state|=1;
                    if(widget->property("la_designer_state_available").toBool()) {
                        if(widget->isWindowModified()) state|=2;
                        if(widget->property("la_designer_new").toBool()) state|=4;
                    }
                }
            }
        }
        return state;
    }
    bool objectLoaded(const QString& kind,const QString& name) const { return objectState(kind,name)!=0; }
    void check() const {
        if(!database_.isOpen() || database_.databaseName()!=identity_ || (hasOwner_ && (!owner_
            || owner_->property("la_project_generation").toULongLong()!=generation_)))
            throw linaccess::VbaRuntimeError(3420,"CurrentProject is closed or belongs to an earlier project generation");
    }
private:
    QSqlDatabase database_;
    QString identity_;
    QPointer<QObject> owner_;
    bool hasOwner_{};
    qulonglong generation_{};
    std::weak_ptr<linaccess::VbaObject> forms_,reports_,macros_,modules_,data_;
};

class NativeProjectCatalogObject;
class NativeProjectAccessObject final : public linaccess::VbaObject {
public:
    NativeProjectAccessObject(std::shared_ptr<NativeProjectCatalogObject> catalog,QString name):catalog_(std::move(catalog)),name_(std::move(name)) {}
    std::string_view className() const override { return "AccessObject"; }
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override;
    void assign(std::string_view,const linaccess::VbaValue&) override;
private:
    std::shared_ptr<NativeProjectCatalogObject> catalog_;
    QString name_;
};
class NativeProjectCatalogObject final : public linaccess::VbaObject,public std::enable_shared_from_this<NativeProjectCatalogObject> {
public:
    NativeProjectCatalogObject(std::shared_ptr<NativeCurrentProjectObject> project,QString kind,std::shared_ptr<linaccess::VbaObject> owner)
        :project_(std::move(project)),kind_(std::move(kind)),owner_(std::move(owner)) {}
    std::string_view className() const override {
        if(kind_=="table") return "AllTables";
        if(kind_=="query") return "AllQueries";
        if(kind_=="macro") return "AllMacros";
        if(kind_=="module") return "AllModules";
        return kind_=="form" ? "AllForms" : "AllReports";
    }
    std::optional<linaccess::VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        if(text(name).compare("Item",Qt::CaseInsensitive)==0) return linaccess::VbaArgumentSignature{{"Index"},1};
        return {};
    }
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        check(); const auto key=text(name).toCaseFolded();
        if(key!="count" && key!="item") throw linaccess::VbaRuntimeError(438,"Project catalog member unsupported");
        if(key=="count" && !args.empty()) throw linaccess::VbaRuntimeError(450,"Count requires no arguments");
        if(key=="item" && (args.size()!=1 || args[0].kind==linaccess::VbaValue::Kind::Missing)) throw linaccess::VbaRuntimeError(450,"Item requires one index");
        const auto names=project_->catalogNames(kind_);
        if(key=="count") return linaccess::VbaValue::longInteger(static_cast<std::int32_t>(names.size()));
        const auto index=linaccess::scalarVbaValue(args[0]);
        if(index.kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null catalog index");
        if(index.kind==linaccess::VbaValue::Kind::Text) {
            for(const auto& candidate:names) if(candidate.compare(text(index.asText()),Qt::CaseInsensitive)==0) return entry(candidate);
        } else {
            const auto row=linaccess::coerceVbaModuleValue(index,"long").asNumber();
            if(row>=0 && row<names.size()) return entry(names[static_cast<qsizetype>(row)]);
        }
        throw linaccess::VbaRuntimeError(3265,"Project catalog item not found");
    }
    std::vector<linaccess::VbaValue> enumerate() override {
        const auto names=project_->catalogNames(kind_); std::vector<linaccess::VbaValue> result; result.reserve(names.size());
        for(const auto& name:names) result.push_back(entry(name));
        return result;
    }
    void assign(std::string_view,const linaccess::VbaValue&) override { check(); throw linaccess::VbaRuntimeError(438,"Project catalog is read-only"); }
    void check() const { project_->check(); }
    bool loaded(const QString& name) const { return project_->objectLoaded(kind_,name); }
private:
    linaccess::VbaValue entry(const QString& name) {
        auto& cached=entries_[name.toCaseFolded()]; auto object=cached.lock();
        if(!object) { object=std::make_shared<NativeProjectAccessObject>(shared_from_this(),name); cached=object; }
        return linaccess::VbaValue::reference(object);
    }
    std::shared_ptr<NativeCurrentProjectObject> project_;
    QString kind_;
    std::shared_ptr<linaccess::VbaObject> owner_;
    QMap<QString,std::weak_ptr<linaccess::VbaObject>> entries_;
};
linaccess::VbaValue NativeProjectAccessObject::member(std::string_view name,const std::vector<linaccess::VbaValue>& args) {
    catalog_->check();
    if(!args.empty()) throw linaccess::VbaRuntimeError(450,"AccessObject property requires no arguments");
    const auto key=text(name).toCaseFolded();
    if(key=="name") return linaccess::VbaValue::string(name_.toUtf8().toStdString());
    if(key=="isloaded") return linaccess::VbaValue::logical(catalog_->loaded(name_));
    throw linaccess::VbaRuntimeError(438,"AccessObject member unsupported");
}
void NativeProjectAccessObject::assign(std::string_view,const linaccess::VbaValue&) { catalog_->check(); throw linaccess::VbaRuntimeError(438,"AccessObject metadata is read-only"); }
std::shared_ptr<linaccess::VbaObject> makeNativeProjectCatalog(std::shared_ptr<NativeCurrentProjectObject> project,const QString& kind,std::shared_ptr<linaccess::VbaObject> owner) {
    return std::make_shared<NativeProjectCatalogObject>(std::move(project),kind,std::move(owner));
}
class NativeCurrentDataObject final : public linaccess::VbaObject,public std::enable_shared_from_this<NativeCurrentDataObject> {
public:
    explicit NativeCurrentDataObject(std::shared_ptr<NativeCurrentProjectObject> project):project_(std::move(project)) {}
    std::string_view className() const override { return "CurrentData"; }
    std::optional<linaccess::VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        const auto key=text(name).toCaseFolded();
        if(key=="alltables" || key=="allqueries") return linaccess::VbaArgumentSignature{{"Index"},0};
        return {};
    }
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        project_->check(); const auto key=text(name).toCaseFolded();
        if(key!="alltables" && key!="allqueries") throw linaccess::VbaRuntimeError(438,"CurrentData member unsupported");
        auto& cache=key=="alltables" ? tables_ : queries_; auto catalog=cache.lock();
        if(!catalog) { catalog=makeNativeProjectCatalog(project_,key=="alltables" ? "table" : "query",shared_from_this()); cache=catalog; }
        return args.empty() ? linaccess::VbaValue::reference(catalog) : catalog->member("Item",args);
    }
    void assign(std::string_view,const linaccess::VbaValue&) override { project_->check(); throw linaccess::VbaRuntimeError(438,"CurrentData metadata is read-only"); }
private:
    std::shared_ptr<NativeCurrentProjectObject> project_;
    std::weak_ptr<linaccess::VbaObject> tables_,queries_;
};
std::shared_ptr<linaccess::VbaObject> makeNativeCurrentData(std::shared_ptr<NativeCurrentProjectObject> project) { return std::make_shared<NativeCurrentDataObject>(std::move(project)); }

class PreviewApplicationObject final : public linaccess::VbaObject, private PreviewObjectBase {
public:
    explicit PreviewApplicationObject(AccessFormPreview& preview) : PreviewObjectBase(preview) {}
    bool isNativeType(std::string_view type) const override { return type=="access.application"; }
    std::optional<linaccess::VbaArgumentSignature> argumentSignature(std::string_view name) const override {
        if (text(name).compare("Run",Qt::CaseInsensitive)==0) return linaccess::nativeApplicationRunSignature();
        if (text(name).compare("ImportXML",Qt::CaseInsensitive)==0) return linaccess::VbaArgumentSignature{{"DataSource","ImportOptions"},1};
        if (text(name).compare("ExportXML",Qt::CaseInsensitive)==0) return linaccess::VbaArgumentSignature{{"ObjectType","DataSource","DataTarget","SchemaTarget","PresentationTarget","ImageTarget","Encoding","OtherFlags","WhereCondition","AdditionalData"},2};
        if (text(name).compare("Echo",Qt::CaseInsensitive)==0) return linaccess::VbaArgumentSignature{{"EchoOn","bstrStatusBarText"},1};
        if (text(name).compare("SysCmd",Qt::CaseInsensitive)==0) return linaccess::VbaArgumentSignature{{"Action","Argument2","Argument3"},1};
        if (text(name).compare("BuildCriteria",Qt::CaseInsensitive)==0) return linaccess::VbaArgumentSignature{{"Field","FieldType","Expression"},3};
        if (text(name).compare("FileDialog",Qt::CaseInsensitive)==0) return linaccess::VbaArgumentSignature{{"DialogType"},1};
        if (text(name).compare("Quit",Qt::CaseInsensitive)==0) return linaccess::VbaArgumentSignature{{"Option"},0};
        if (text(name).compare("RunCommand",Qt::CaseInsensitive)==0) return linaccess::VbaArgumentSignature{{"Command"},1};
        if (QStringList{"dlookup","dmin","dmax","davg","dsum","dcount","dfirst","dlast","dvar","dstdev","dvarp","dstdevp"}.contains(text(name).toCaseFolded())) return linaccess::VbaArgumentSignature{{"Expr","Domain","Criteria"},2};
        return {};
    }
    linaccess::VbaValue member(std::string_view name,const std::vector<linaccess::VbaValue>& args) override {
        auto& preview = checked(); const auto key = text(name).toCaseFolded();
        if(key=="run") return runNativeApplicationProcedure(preview,args);
        if(key=="importxml"){std::vector<linaccess::VbaValue> values;for(const auto& arg:args){values.push_back(linaccess::scalarVbaValue(arg));(void)checked();}(void)linaccess::nativeImportXml(preview.db_,values);(void)checked();return {};}
        if(key=="exportxml"){std::vector<linaccess::VbaValue> values;for(size_t i=0;i<args.size();++i){values.push_back(i==9?args[i]:linaccess::scalarVbaValue(args[i]));(void)checked();}(void)linaccess::nativeExportXml(preview.db_,values);(void)checked();return {};}
        if(key=="echo") return linaccess::nativeEcho(preview,args);
        if(key=="syscmd") return nativeProjectSysCmd(&preview,preview.db_,args,[&] {(void)checked();});
        if(key=="buildcriteria"){std::vector<linaccess::VbaValue> values;for(const auto& arg:args){values.push_back(linaccess::scalarVbaValue(arg));(void)checked();}return linaccess::nativeBuildCriteria(values);}
        if(key=="filedialog") {
            if(args.size()!=1) throw linaccess::VbaRuntimeError(450,"FileDialog requires one type");
            const QPointer<AccessFormPreview> owner=&preview;
            auto guard=[owner] {
                if(!owner) throw linaccess::VbaRuntimeError(2450,"File dialog context is closed");
                (void)makePreviewFormObject(*owner)->member("Name",{});
            };
            return linaccess::VbaValue::reference(linaccess::native_picker::create(&preview,linaccess::native_picker::integer(args[0]),guard));
        }
        if (key=="quit") return PreviewDoCmdObject(preview).member("Quit",args);
        if (key=="runcommand") return dispatchPreviewDocumentCommand(preview,"runcommand",args);
        if (key=="dlookup" || key=="dmin" || key=="dmax" || key=="davg" || key=="dsum" || key=="dcount" || key=="dfirst" || key=="dlast" || key=="dvar" || key=="dstdev" || key=="dvarp" || key=="dstdevp") return linaccess::nativeDomainValue(preview.db_,args,key.toStdString());
        if(key=="currentproject" || key=="currentdata") {
            if(!args.empty()) throw linaccess::VbaRuntimeError(450,"Project/data context requires no arguments");
            return linaccess::VbaValue::reference(nativeProjectContext(preview.db_,&preview,key=="currentdata"));
        }
        if (key=="eval") {
            if (args.size()!=1) throw linaccess::VbaRuntimeError(450,"Eval requires one argument");
            if (args[0].kind==linaccess::VbaValue::Kind::Null) throw linaccess::VbaRuntimeError(94,"Invalid Null Eval argument");
            return preview.evalExpression(args[0].asText());
        }
        if (key=="dbengine" && args.empty()) return linaccess::VbaValue::reference(linaccess::makeDaoEngine(preview.db_));
        if (key=="screen" && args.empty()) {
            if (auto object=preview.screenObject_.lock()) return linaccess::VbaValue::reference(object);
            auto object=std::make_shared<PreviewScreenObject>(preview); preview.screenObject_=object; return linaccess::VbaValue::reference(object);
        }
        if (key=="docmd" && args.empty()) {
            if (auto object=preview.doCmdObject_.lock()) return linaccess::VbaValue::reference(object);
            auto object=std::make_shared<PreviewDoCmdObject>(preview); preview.doCmdObject_=object;
            return linaccess::VbaValue::reference(object);
        }
        if (key=="commandbars") {
            auto bars = std::make_shared<PreviewCommandBarsObject>(preview);
            return args.empty() ? linaccess::VbaValue::reference(bars) : bars->member("Item",args);
        }
        if (key=="forms" && args.empty()) return linaccess::VbaValue::reference(makePreviewFormsObject(preview));
        if (key=="reports" && args.empty()) return linaccess::VbaValue::reference(makePreviewReportsObject(preview));
        throw linaccess::VbaRuntimeError(438,"Application member unsupported");
    }
};
std::shared_ptr<linaccess::VbaObject> makePreviewApplicationObject(AccessFormPreview& preview) {
    if (auto object = preview.applicationObject_.lock()) return object;
    auto object = std::make_shared<PreviewApplicationObject>(preview);
    preview.applicationObject_ = object; return object;
}
std::shared_ptr<linaccess::VbaObject> makePreviewCommandBarObject(AccessFormPreview& preview,QWidget* bar) {
    auto& cached=preview.commandBarObjects_[bar];
    if (auto object=cached.lock();object && std::static_pointer_cast<PreviewCommandBarObject>(object)->alive()) return object;
    auto object=std::make_shared<PreviewCommandBarObject>(preview,bar,bar==preview.printToolbar_ ? QString("Print Preview") : qobject_cast<QMenuBar*>(bar) ? QString("Menu Bar") : bar->windowTitle());
    cached=object; return object;
}

std::shared_ptr<linaccess::VbaObject> makePreviewFormObject(AccessFormPreview& preview) {
    if (auto object = preview.formObject_.lock()) return object;
    auto object = std::make_shared<PreviewFormObject>(preview);
    preview.formObject_ = object; return object;
}
std::shared_ptr<linaccess::VbaObject> makePreviewReportsObject(AccessFormPreview& preview) {
    if (auto object = preview.reportsObject_.lock()) return object;
    auto object = std::make_shared<PreviewFormsObject>(preview,true);
    preview.reportsObject_ = object; return object;
}
std::shared_ptr<linaccess::VbaObject> makePreviewFormsObject(AccessFormPreview& preview) {
    if (auto object = preview.formsObject_.lock()) return object;
    auto object = std::make_shared<PreviewFormsObject>(preview);
    preview.formsObject_ = object; return object;
}
std::shared_ptr<linaccess::VbaObject> makePreviewScopedControlsObject(AccessFormPreview& preview,const QString& owner,bool pages) {return std::make_shared<PreviewControlsObject>(preview,owner,pages);}
std::shared_ptr<linaccess::VbaObject> makePreviewControlsObject(AccessFormPreview& preview) {
    if (auto object = preview.controlsObject_.lock()) return object;
    auto object = std::make_shared<PreviewControlsObject>(preview);
    preview.controlsObject_ = object; return object;
}
std::shared_ptr<linaccess::VbaObject> makePreviewControlObject(AccessFormPreview& preview,const QString& name) {
    auto& cached = preview.controlObjects_[name.toCaseFolded()];
    if (auto object = cached.lock()) return object;
    auto canonical=name;
    for (const auto& control:preview.layout_.controls) if (control.name.compare(name,Qt::CaseInsensitive)==0) { canonical=control.name; break; }
    auto object = std::make_shared<PreviewControlObject>(preview,canonical);
    cached = object; return object;
}

void connectPreviewSqlObjects(QSqlDatabase db) {
    const auto connection=db.connectionName(),database=db.databaseName();
    const auto lookup=[connection,database](std::string_view collection,std::string_view object) {
        if(!QApplication::instance() || QThread::currentThread()!=QApplication::instance()->thread()) throw linaccess::VbaRuntimeError(3251,"SQL GUI object lookup requires its GUI thread");
        if(collection!="forms" && collection!="reports") throw linaccess::VbaRuntimeError(5,"Unknown SQL object collection");const bool report=collection=="reports";const auto name=text(object);QPointer<AccessFormPreview> found;
        for(auto* widget:QApplication::topLevelWidgets()) {auto* preview=dynamic_cast<AccessFormPreview*>(widget);if(!preview || preview->closed_ || preview->openCancelled_ || preview->db_.connectionName()!=connection || preview->db_.databaseName()!=database || (preview->layout_.kind==linaccess::AccessDocumentKind::Report)!=report || preview->formName_.compare(name,Qt::CaseInsensitive)!=0) continue;if(found) throw linaccess::VbaRuntimeError(5,"Referenced SQL document is ambiguous");found=preview;}
        if(!found) throw linaccess::VbaRuntimeError(report ? 2451 : 2450,"Referenced SQL document is not open");return found;
    };
    linaccess::setJetSqlObjectResolver(db,[lookup](std::string_view collection,std::string_view object,std::string_view field) {auto document=lookup(collection,object);auto root=makePreviewFormObject(*document);const auto result=document->getFieldValue(field);(void)root->member("Name",{});return result;});
    linaccess::setJetSqlObjectPropertyResolver(db,[lookup](std::string_view collection,std::string_view object,std::optional<std::string_view> field,std::string_view property) {
        static const QSet<QString> documentProperties{"name","caption","visible","tag","dirty","newrecord","currentrecord","openargs","dataentry","allowedits","allowadditions","allowdeletions","allowfilters","filter","filteron","orderby","orderbyon","recordsource","keypreview","timerinterval","cycle","rowheight","currentview","defaultview","viewsallowed","autocenter","autoresize","controlbox","closebutton","minmaxbuttons","borderstyle","navigationbuttons","recordselectors","scrollbars","modal","popup","page","pages","selheight"};
        static const QSet<QString> controlProperties{"name","caption","tag","visible","enabled","locked","value","oldvalue","listcount","listindex","controltype"};
        const auto key=text(property).toCaseFolded();if(!(field ? controlProperties : documentProperties).contains(key)) throw linaccess::VbaRuntimeError(438,"SQL object property is unsupported or not a scalar getter");
        auto document=lookup(collection,object);auto root=makePreviewFormObject(*document);const auto target=field ? root->objectItem(*field).object : root;if(!target) throw linaccess::VbaRuntimeError(2465,"SQL property target is unavailable");const auto result=target->member(property,{});(void)root->member("Name",{});return result;
    });
}

std::shared_ptr<linaccess::VbaObject> nativeProjectContext(QSqlDatabase database,QObject* context,bool data) {
    if(!database.isOpen()) throw linaccess::VbaRuntimeError(3420,"Native project is closed");
    if(!QApplication::instance() || QThread::currentThread()!=QApplication::instance()->thread()) throw linaccess::VbaRuntimeError(3251,"Project context requires its GUI thread");
    QObject* owner=nullptr;for(auto* ancestor=context;ancestor;ancestor=ancestor->parent()) if(qobject_cast<QMainWindow*>(ancestor)) {owner=ancestor;break;}
    const auto connection=database.connectionName();const auto generation=owner ? owner->property("la_project_generation").toULongLong() : 0;
    const auto identity=QString::number(static_cast<qlonglong>(connection.size()))+":"+connection+database.databaseName()+QChar(0)+QString::number(generation);
    auto projects=owner ? owner->property("la_native_current_projects").toMap() : QVariantMap{};
    auto project=projects.value(identity).value<std::weak_ptr<linaccess::VbaObject>>().lock();
    if(!project) {project=std::make_shared<NativeCurrentProjectObject>(database,owner);if(owner) {projects.insert(identity,QVariant::fromValue(std::weak_ptr<linaccess::VbaObject>(project)));owner->setProperty("la_native_current_projects",projects);}}
    auto native=std::dynamic_pointer_cast<NativeCurrentProjectObject>(project);if(!native) throw linaccess::VbaRuntimeError(3420,"Native project context unavailable");native->check();
    return data ? native->currentData() : project;
}

namespace {
std::function<void()> nativeDocumentProjectGuard(QSqlDatabase database,QObject* context) {
    auto project=std::dynamic_pointer_cast<NativeCurrentProjectObject>(nativeProjectContext(database,context,false));
    if(!project) throw linaccess::VbaRuntimeError(3420,"Native document project context unavailable");
    return [project] {if(!QApplication::instance() || QThread::currentThread()!=QApplication::instance()->thread()) throw linaccess::VbaRuntimeError(3251,"Project documents require their GUI thread");project->check();};
}
}
namespace {
std::shared_ptr<linaccess::VbaObject> cachedProjectDocumentContext(QSqlDatabase database,QObject* context,const QString& kind,const std::function<std::shared_ptr<linaccess::VbaObject>()>& create) {
    QObject* owner=nullptr;for(auto* ancestor=context;ancestor;ancestor=ancestor->parent()) if(qobject_cast<QMainWindow*>(ancestor)) {owner=ancestor;break;}
    if(!owner) return create();
    const auto connection=database.connectionName();const auto key=QString::number(connection.size())+":"+connection+database.databaseName()+QChar(0)+owner->property("la_project_generation").toString()+":"+kind;
    auto objects=owner->property("la_native_document_contexts").toMap();auto object=objects.value(key).value<std::weak_ptr<linaccess::VbaObject>>().lock();if(object) return object;
    for(auto entry=objects.begin();entry!=objects.end();) if(entry->value<std::weak_ptr<linaccess::VbaObject>>().expired()) entry=objects.erase(entry);else ++entry;
    object=create();objects.insert(key,QVariant::fromValue(std::weak_ptr<linaccess::VbaObject>(object)));owner->setProperty("la_native_document_contexts",objects);return object;
}
}
std::shared_ptr<linaccess::VbaObject> nativeProjectDocuments(QSqlDatabase database,QObject* context,bool reports) {
    auto guard=nativeDocumentProjectGuard(database,context);return cachedProjectDocumentContext(database,context,reports ? "reports" : "forms",[&] {return std::make_shared<PreviewFormsObject>(database,guard,reports);});
}
std::shared_ptr<linaccess::VbaObject> nativeProjectScreen(QSqlDatabase database,QObject* context) {
    auto guard=nativeDocumentProjectGuard(database,context);return cachedProjectDocumentContext(database,context,"screen",[&] {return std::make_shared<PreviewScreenObject>(database,guard);});
}
QVector<QPointer<AccessFormPreview>> nativeLoadedProjectDocuments(QSqlDatabase database,QObject* context) {
    auto guard=nativeDocumentProjectGuard(database,context);guard();return PreviewFormsObject::loadedDocuments(database);
}

linaccess::VbaValue nativeProjectSysCmd(QWidget* owner,QSqlDatabase database,const std::vector<linaccess::VbaValue>& arguments,const std::function<void()>& check) {
    using linaccess::VbaValue;using linaccess::VbaRuntimeError;check();
    if(arguments.empty() || arguments.size()>3 || arguments[0].kind==VbaValue::Kind::Missing) throw VbaRuntimeError(450,"SysCmd requires one to three arguments");
    std::vector<VbaValue> values;for(const auto& argument:arguments) {values.push_back(linaccess::scalarVbaValue(argument));check();}
    const auto action=linaccess::coerceVbaModuleValue(values[0],"long").number;
    if(action!=10) return linaccess::nativeAccessStatus(*owner,values);
    if(values.size()!=3 || values[1].kind==VbaValue::Kind::Missing || values[2].kind==VbaValue::Kind::Missing) throw VbaRuntimeError(450,"GetObjectState requires object type and name");
    const auto type=linaccess::coerceVbaModuleValue(values[1],"long").number;const auto name=linaccess::coerceVbaModuleValue(values[2],"string").asText();
    if(name.find('\0')!=std::string::npos) throw VbaRuntimeError(5,"Invalid object name");const QStringList kinds{"table","query","form","report","macro","module"};if(type<0 || type>=kinds.size()) throw VbaRuntimeError(3251,"GetObjectState object type is not implemented");
    auto project=std::dynamic_pointer_cast<NativeCurrentProjectObject>(nativeProjectContext(database,owner,false));if(!project) throw VbaRuntimeError(3420,"Native project context unavailable");return VbaValue::longInteger(project->objectState(kinds[static_cast<int>(type)],text(name)));
}

linaccess::VbaValue nativeProjectRepaintObject(QSqlDatabase database,QWidget* owner,const std::vector<linaccess::VbaValue>& args,AccessFormPreview* caller) {
    using linaccess::VbaValue;using linaccess::VbaRuntimeError;auto guard=nativeDocumentProjectGuard(database,owner);guard();if(args.size()>2) throw VbaRuntimeError(450,"RepaintObject accepts at most two arguments");
    for(const auto& value:args) if(value.kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"Invalid Null RepaintObject argument");const auto omitted=[&](std::size_t index) {return index>=args.size() || args[index].kind==VbaValue::Kind::Missing || args[index].kind==VbaValue::Kind::Empty;};
    const int type=omitted(0) ? -1 : static_cast<int>(linaccess::coerceVbaModuleValue(args[0],"long").number);const auto name=omitted(1) ? QString{} : QString::fromStdString(linaccess::coerceVbaModuleValue(args[1],"string").asText());if(name.contains(QChar(0)) || !name.isValidUtf16() || name.size()>255) throw VbaRuntimeError(5,"Invalid repaint object name");if(type< -1 || type>5 || (type==-1 && !name.isEmpty())) throw VbaRuntimeError(3251,"RepaintObject type/name context unsupported");
    QWidget* project=nullptr;for(auto* widget=owner;widget;widget=widget->parentWidget()) if(qobject_cast<QMainWindow*>(widget)) {project=widget;break;}
    const auto dispatch=[&](int objectType) {QVariantMap result;if(!project || project->metaObject()->indexOfMethod("repaintDatabaseObject(int,QString)")<0 || !QMetaObject::invokeMethod(project,"repaintDatabaseObject",Qt::DirectConnection,Q_RETURN_ARG(QVariantMap,result),Q_ARG(int,objectType),Q_ARG(QString,name))) throw VbaRuntimeError(3251,"Native database repaint dispatch unavailable");if(const int error=result.value("error").toInt()) throw VbaRuntimeError(error,result.value("description").toString().toStdString());return result.value("handled").toBool();};
    if(type==0 || type==1 || type==4 || type==5 || (type==-1 && ((QApplication::activeModalWidget() && QApplication::activeModalWidget()->property("la_project_object_kind").isValid()) || (QApplication::activeWindow() && QApplication::activeWindow()->property("la_project_object_kind").toString()=="module")))) {if(!dispatch(type)) throw VbaRuntimeError(2046,"No active native object to repaint");guard();return VbaValue::empty();}
    QPointer<AccessFormPreview> selected;for(const auto& document:nativeLoadedProjectDocuments(database,owner)) if(document && (type==-1 || type==(document->documentKind()==linaccess::AccessDocumentKind::Report ? 3 : 2)) && (name.isEmpty() ? document==activePreviewDocument() : document->documentName().compare(name,Qt::CaseInsensitive)==0)) {if(selected) throw VbaRuntimeError(5,"RepaintObject document is ambiguous");selected=document;}
    if(!selected && type==-1 && !AccessFormPreview::databaseWindowActive() && caller) selected=caller;
    if(selected) {(void)makePreviewFormObject(*selected)->member("Repaint",{});guard();return VbaValue::empty();}
    if(type!=-1) throw VbaRuntimeError(type==3 ? 2451 : 2450,"Requested repaint document is not open");if(!dispatch(-1)) throw VbaRuntimeError(2046,"No active native object to repaint");guard();return VbaValue::empty();
}

linaccess::VbaValue nativeProjectApplyFilter(QSqlDatabase database,QWidget* owner,const std::vector<linaccess::VbaValue>& args,bool clear,AccessFormPreview* caller) {
    using linaccess::VbaValue;using linaccess::VbaRuntimeError;auto guard=nativeDocumentProjectGuard(database,owner);guard();if(args.size()>(clear ? 0 : 2)) throw VbaRuntimeError(450,"Invalid filter command argument count");
    const auto argument=[&](std::size_t index) {if(index>=args.size() || args[index].kind==VbaValue::Kind::Missing || args[index].kind==VbaValue::Kind::Empty) return QString{};if(args[index].kind==VbaValue::Kind::Null) throw VbaRuntimeError(94,"Invalid Null filter argument");return QString::fromStdString(linaccess::coerceVbaModuleValue(args[index],"string").asText());};
    const auto named=argument(0);const auto criteria=argument(1).trimmed();if(!clear && criteria.isEmpty()&&named.trimmed().isEmpty()) throw VbaRuntimeError(5,"ApplyFilter requires a filter name or condition");linaccess::validateAccessFilterText(criteria);
    enterNativeUiExecution();const auto leave=qScopeGuard([] {leaveNativeUiExecution();});QPointer<AccessFormPreview> selected;
    if(caller && caller->property("la_bound_event_name").toString().endsWith("_Open",Qt::CaseInsensitive)) selected=caller;
    if(!selected) for(const auto& document:nativeLoadedProjectDocuments(database,owner)) if(document && document==activePreviewDocument()) selected=document;
    if(!selected && caller && !AccessFormPreview::databaseWindowActive()) selected=caller;
    if(selected) {auto form=std::dynamic_pointer_cast<PreviewFormObject>(makePreviewFormObject(*selected));if(!form) throw VbaRuntimeError(2450,"Native filter document is unavailable");form->applyNativeFilter(criteria,clear,named);guard();return VbaValue::empty();}
    QWidget* project=nullptr;for(auto* widget=owner;widget;widget=widget->parentWidget()) if(qobject_cast<QMainWindow*>(widget)) {project=widget;break;}
    QVariantMap result;
    const bool invoked=project && (named.trimmed().isEmpty()
        ? QMetaObject::invokeMethod(project,"filterDatasheet",Qt::DirectConnection,Q_RETURN_ARG(QVariantMap,result),Q_ARG(QString,criteria),Q_ARG(bool,clear))
        : QMetaObject::invokeMethod(project,"filterDatasheetNamed",Qt::DirectConnection,Q_RETURN_ARG(QVariantMap,result),Q_ARG(QString,named),Q_ARG(QString,criteria)));
    if(!invoked) throw VbaRuntimeError(2046,"No actual native filter context");if(const int error=result.value("error").toInt()) throw VbaRuntimeError(error,result.value("description").toString().toStdString());guard();return VbaValue::empty();
}

linaccess::VbaValue nativeProjectWindowState(QSqlDatabase database,QWidget* owner,const QString& command) {
    using linaccess::VbaValue;using linaccess::VbaRuntimeError;auto guard=nativeDocumentProjectGuard(database,owner);guard();if(command!="maximize" && command!="minimize" && command!="restore") throw VbaRuntimeError(5,"Invalid window command");
    enterNativeUiExecution();const auto leave=qScopeGuard([] {leaveNativeUiExecution();});QPointer<AccessFormPreview> selected;for(const auto& document:nativeLoadedProjectDocuments(database,owner)) if(document && document==activePreviewDocument()) selected=document;
    if(auto* modal=QApplication::activeModalWidget();modal && modal!=selected) throw VbaRuntimeError(modal->objectName()=="native-module-editor" ? 3251 : 2046,"Window command is unavailable in this modal context");
    if(selected) {const auto result=dispatchPreviewDocumentCommand(*selected,command.toStdString(),{});guard();return result;}
    QWidget* project=nullptr;for(auto* widget=owner;widget;widget=widget->parentWidget()) if(qobject_cast<QMainWindow*>(widget)) {project=widget;break;}
    QVariantMap result;if(!project || project->metaObject()->indexOfMethod("setDatabaseWindowState(QString)")<0 || !QMetaObject::invokeMethod(project,"setDatabaseWindowState",Qt::DirectConnection,Q_RETURN_ARG(QVariantMap,result),Q_ARG(QString,command))) throw VbaRuntimeError(2046,"Native window context is unavailable");if(const int error=result.value("error").toInt()) throw VbaRuntimeError(error,result.value("description").toString().toStdString());guard();return VbaValue::empty();
}

void nativeProjectMoveSize(QSqlDatabase database,QWidget* owner,const std::vector<linaccess::VbaValue>& arguments) {
    using linaccess::VbaRuntimeError;
    auto guard=nativeDocumentProjectGuard(database,owner);
    guard();
    const auto twips=linaccess::nativeMacroMoveSizeArguments(arguments);
    auto* caller=dynamic_cast<AccessFormPreview*>(owner);
    auto* project=qobject_cast<QMainWindow*>(caller ? caller->parentWidget() : owner);
    const QPointer<AccessFormPreview> active=activePreviewDocument();
    const auto documents=nativeLoadedProjectDocuments(database,owner);
    // Qt's native focus and expose notifications may arrive after the
    // synchronous OnCurrent triggered by DoCmd.OpenForm. Only this opening
    // document itself can move before the window manager catches up.
    const bool opening=caller && caller==active && caller->property("la_initial_current").toBool();
    if(!project || !active || !documents.contains(active) || (caller && caller!=active)
        || active->parentWidget()!=project || (!opening && QApplication::activeWindow()!=active)
        || active->documentKind()!=linaccess::AccessDocumentKind::Form
        || !active->isVisible() || !active->isWindow() || active->isModal()
        || active->isMaximized() || active->isMinimized() || active->isFullScreen()
        || active->windowType()==Qt::Popup || active->windowType()==Qt::Tool
        || QApplication::activeModalWidget())
        throw VbaRuntimeError(2046,"MoveSize requires an active normal project form window");
    const bool positioning=twips[0] || twips[1];
    if(positioning && QGuiApplication::platformName().startsWith("wayland"))
        throw VbaRuntimeError(2046,"MoveSize window positioning is unavailable on this platform");

    const bool popup=active->isPopupDocument();
    const auto before=active->geometry();
    QMargins decorations;
    if(popup) {
        auto* window=active->windowHandle();
        if(!window || (!opening && !window->isExposed()) || (positioning && QGuiApplication::screens().size()!=1))
            throw VbaRuntimeError(2046,"MoveSize popup placement requires a visible window with an unambiguous desktop");
        decorations=window->frameMargins();
        if(decorations.left()<0 || decorations.top()<0 || decorations.right()<0 || decorations.bottom()<0
            || before.marginsAdded(decorations)!=active->frameGeometry())
            throw VbaRuntimeError(2046,"MoveSize popup frame dimensions are unavailable");
    }
    // Normal forms use the project client origin. Popup coordinates and dimensions describe the desktop frame.
    const auto pixels=[](int value) {return qRound(value/15.0);};
    const auto bounds=before.marginsAdded(decorations);
    const auto origin=popup ? QPoint{} : project->mapToGlobal(QPoint{});
    const QRect requested(twips[0] ? origin.x()+pixels(*twips[0]) : bounds.x(),
        twips[1] ? origin.y()+pixels(*twips[1]) : bounds.y(),
        twips[2] ? pixels(*twips[2]) : bounds.width(),
        twips[3] ? pixels(*twips[3]) : bounds.height());
    const auto target=requested.marginsRemoved(decorations);
    if(target.width()<qMax(1,active->minimumWidth()) || target.height()<qMax(1,active->minimumHeight())
        || target.width()>active->maximumWidth() || target.height()>active->maximumHeight())
        throw VbaRuntimeError(5,"MoveSize dimensions are outside the window constraints");

    static thread_local bool moving=false;
    if(moving) throw VbaRuntimeError(2046,"MoveSize is unavailable during a window geometry change");
    moving=true;
    const auto finished=qScopeGuard([&] {moving=false;});
    active->setGeometry(target);
    guard();
    if(!active || !active->isVisible()) throw VbaRuntimeError(2501,"Form closed during MoveSize");
    if((popup ? active->frameGeometry() : active->geometry())!=requested)
        throw VbaRuntimeError(2046,"The window did not accept the requested geometry");
}
