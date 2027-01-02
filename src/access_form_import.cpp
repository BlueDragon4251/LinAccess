#include "access_form_import.hpp"
#include "native_report_printer.hpp"
#include "native_control_lock.hpp"
#include <stdexcept>
#include <limits>

#include <QRegularExpression>
#include <QSet>
#include <QHash>

namespace linaccess {
bool nativeFormControlTipSupported(const QString& type) {
    static const QSet<QString> supported{"TextBox","CommandButton","Label","ComboBox","ListBox","CheckBox","OptionButton","ToggleButton","OptionGroup"};
    return supported.contains(type);
}
namespace {
QString propertyValue(const QString& raw);
QStringList saveAsTextLines(const QString& source);
}
AccessFormDraft parseAccessFormText(const QString& source) {
    AccessFormDraft draft;
    const auto logicalSource=saveAsTextLines(source).join('\n');
    // The export consists of many nested Begin/End blocks. For the simple
    // bound-form import we need only top-level RecordSource and field bindings.
    // SaveAsText splits long strings into adjacent quoted fragments.
    const QRegularExpression record(R"re(^\s*RecordSource\s*=\s*(.+)$)re",
        QRegularExpression::MultilineOption | QRegularExpression::CaseInsensitiveOption);
    const QRegularExpression control(R"re(^\s*ControlSource\s*=\s*(.+)$)re",
        QRegularExpression::MultilineOption | QRegularExpression::CaseInsensitiveOption);
    const QRegularExpression event(R"re(^\s*(OnOpen|OnLoad|AfterUpdate|OnClick|OnCurrent)\s*=\s*"\[Event Procedure\]")re",
        QRegularExpression::MultilineOption | QRegularExpression::CaseInsensitiveOption);
    const auto table = record.match(logicalSource);
    if (table.hasMatch()) draft.recordSource = propertyValue(table.captured(1)).trimmed();

    QSet<QString> seen;
    auto fields = control.globalMatch(logicalSource);
    while (fields.hasNext()) {
        const auto name = propertyValue(fields.next().captured(1)).trimmed();
        if (!name.isEmpty() && !seen.contains(name.toCaseFolded())) {
            seen.insert(name.toCaseFolded());
            draft.controlSources << name;
        }
    }
    auto events = event.globalMatch(logicalSource);
    while (events.hasNext()) {
        const auto name = events.next().captured(1);
        if (!draft.eventNames.contains(name, Qt::CaseInsensitive)) draft.eventNames << name;
    }
    return draft;
}

namespace {
QString propertyValue(const QString& raw) {
    const auto value = raw.trimmed();
    if (!value.startsWith('"')) return value;
    QString result;
    for (qsizetype index = 1; index < value.size(); ++index) {
        if (value[index] == '\\' && index+1<value.size() && value[index+1]=='"') {
            result += '"';
            ++index;
        } else if (value[index] == '"') {
            if (index + 1 < value.size() && value[index + 1] == '"') {
                result += '"';
                ++index;
            } else break;
        } else result += value[index];
    }
    return result;
}

QStringList saveAsTextLines(const QString& source) {
    const auto physical=source.split('\n');
    QStringList logical;
    static const QRegularExpression property(R"(^\s*[A-Za-z][A-Za-z0-9_]*\s*=\s*(".*)$)");
    for (qsizetype i=0;i<physical.size();++i) {
        auto line=physical[i];
        const auto match=property.match(line);
        if (match.hasMatch() && i+1<physical.size() && physical[i+1].trimmed().startsWith('"')) {
            auto value=propertyValue(match.captured(1));
            while (i+1<physical.size() && physical[i+1].trimmed().startsWith('"')) value+=propertyValue(physical[++i]);
            value.replace('"',"\"\"");
            line=line.left(match.capturedStart(1))+'"'+value+'"';
        }
        logical.append(line);
    }
    return logical;
}
bool accessBoolean(const QString& value,bool defaultValue) {
    if (value.compare("NotDefault",Qt::CaseInsensitive)==0) return !defaultValue;
    if (value.compare("True",Qt::CaseInsensitive)==0 || value.compare("Yes",Qt::CaseInsensitive)==0) return true;
    if (value.compare("False",Qt::CaseInsensitive)==0 || value.compare("No",Qt::CaseInsensitive)==0) return false;
    bool valid=false; const auto number=value.toLongLong(&valid);
    if (!valid) throw std::runtime_error("Invalid imported Boolean property");
    return number!=0;
}
bool fontProperty(AccessControlFont& font,const QString& key,const QString& value) {
    if (key=="FontName") {
        if (value.isEmpty()) throw std::runtime_error("Invalid imported font name");
        font.name=value;
    } else if (key=="FontSize" || key=="FontWeight") {
        bool valid=false; const auto number=value.toInt(&valid);
        const bool size=key=="FontSize";
        if (!valid || (size ? number<1 || number>127 : number<0 || number>1000))
            throw std::runtime_error("Invalid imported font size/weight");
        if (size) font.size=number; else font.weight=number;
    } else if (key=="FontItalic") font.italic=accessBoolean(value,false);
    else if (key=="FontUnderline") font.underline=accessBoolean(value,false);
    else return false;
    return true;
}
bool isControl(const QString& type) {
    static const QSet<QString> types = {
        "TextBox", "Label", "CommandButton", "ComboBox", "ListBox",
        "CheckBox", "OptionButton", "ToggleButton", "Subform",
        "Rectangle", "Line", "Image", "Tab", "Page", "OptionGroup",
        "BoundObjectFrame", "UnboundObjectFrame", "CustomControl"
    };
    return types.contains(type);
}
}

AccessFormLayout parseAccessFormLayout(const QString& source) {
    AccessFormLayout form;
    struct Block { QString type; int control{-1}; QString section; bool controlTemplate{}; int group{-1}; int breakSection{-1};int pictureControl{-1};int pageBreak{-1};int conditionalControl{-1}; };
    QVector<Block> stack;
    bool pageBindingSeen=false,templateBreakVisible=true,templateBreakSupported=true;
    QHash<QString, int> sections;
    QHash<QString,AccessControlFont> templateFonts;
    QHash<QString,QString> templateDefaults;
    QHash<QString,QString> templateValidationRules;
    QHash<QString,QString> templateValidationTexts;
    QHash<QString,int> templateAlignments,templateDecimalPlaces;
    QHash<QString,qint32> templateForeColors;
    qint32 templateLineBorderColor{};int templateLineBorderWidth{},templateLineBorderStyle=1,templateLineHeight=0;
    QHash<QString,qint32> templateBackColors;
    QHash<QString,int> templateBackStyles;
    QHash<QString,bool> templateCanGrow,templateCanShrink,templateHideDuplicates;
    QHash<QString,int> templateRunningSum;
    QHash<QString,int> templateDisplayWhen;
    QHash<QString,int> templateMultiSelect;
    QHash<QString,bool> templateColumnHeads,templateLimitToList,templateAutoExpand,templateLocked,templateTripleState,templateEnterKeyBehavior;
    QHash<QString,int> templateListRows,templateListWidths;
    QHash<QString,bool> templateDefaultButtons;
    QHash<QString,bool> templateCancelButtons;
    static const QRegularExpression begin(R"(^\s*Begin(?:\s+(\w+))?\s*$)",
        QRegularExpression::CaseInsensitiveOption);
    static const QRegularExpression property(R"(^\s*([A-Za-z][A-Za-z0-9_]*)\s*=\s*(.*?)\s*$)");
    const auto lines = saveAsTextLines(source);
    qsizetype pictureTotal=0,conditionalTotal=0;
    for (const auto& rawLine : lines) {
        const auto line = rawLine.trimmed();
        if(!stack.isEmpty()&&stack.back().pictureControl>=0&&line.compare("End",Qt::CaseInsensitive)!=0){
            auto& picture=form.controls[stack.back().pictureControl];
            if(!picture.pictureDataInvalid) {
                static const QRegularExpression hex(R"(^0x([0-9a-fA-F]+)\s*,?$)");
                const auto match=hex.match(line);const auto digits=match.captured(1);
                if(!match.hasMatch()||digits.size()%2||digits.size()>8192||pictureTotal+digits.size()/2>8*1024*1024){picture.pictureDataInvalid=true;picture.embeddedPicture.clear();}
                else {picture.embeddedPicture.append(QByteArray::fromHex(digits.toLatin1()));pictureTotal+=digits.size()/2;}
            }
            continue;
        }
        if(!stack.isEmpty()&&stack.back().conditionalControl>=0&&line.compare("End",Qt::CaseInsensitive)!=0){
            auto& control=form.controls[stack.back().conditionalControl];
            if(!control.conditionalFormatInvalid) {
                static const QRegularExpression hex(R"(^0x([0-9a-fA-F]+)\s*,?$)");
                const auto match=hex.match(line);const auto digits=match.captured(1);
                if(!match.hasMatch()||digits.size()%2||digits.size()>8192||conditionalTotal+digits.size()/2>1024*1024){
                    control.conditionalFormatInvalid=true;control.conditionalFormatData.clear();
                } else {control.conditionalFormatData.append(QByteArray::fromHex(digits.toLatin1()));conditionalTotal+=digits.size()/2;}
            }
            continue;
        }
        const auto start = begin.match(line);
        if (start.hasMatch()) {
            const auto type = start.captured(1);
            if (stack.isEmpty() && type.compare("Report",Qt::CaseInsensitive)==0) form.kind = AccessDocumentKind::Report;
            if (form.kind==AccessDocumentKind::Report && type.compare("GroupLevel",Qt::CaseInsensitive)==0)
                form.reportPrintLimitations.append("GroupLevel");
            if(form.kind==AccessDocumentKind::Report && (type.compare("BreakHeader",Qt::CaseInsensitive)==0 || type.compare("BreakFooter",Qt::CaseInsensitive)==0))
                form.reportPrintLimitations.append("BreakSection");
            QString section;
            for (auto it = stack.crbegin(); it != stack.crend(); ++it)
                if (!it->section.isEmpty()) { section = it->section; break; }
            if (type == "Section" || type == "FormHeader" || type == "FormFooter"
                || type == "PageHeader" || type == "PageFooter") section = type;
            int breakSection=-1;
            if(form.kind==AccessDocumentKind::Report && (type=="BreakHeader" || type=="BreakFooter")) {
                if(form.reportGroupSections.size()>=20) throw std::runtime_error("Report group sections exceed ten levels");
                breakSection=form.reportGroupSections.size();section=type+"#"+QString::number(breakSection);
                form.reportGroupSections.append({section,0,type=="BreakHeader"});
            }
            int pageBreak=-1;
            if(form.kind==AccessDocumentKind::Report && type=="PageBreak" && !section.isEmpty()){
                form.reportPrintLimitations.append("PageBreak");if(form.reportPageBreaks.size()>=64)throw std::runtime_error("Report PageBreak bound exceeded");
                pageBreak=form.reportPageBreaks.size();form.reportPageBreaks.append({section,{},0,0,false,templateBreakVisible,templateBreakSupported});
            }
            int control = -1;
            // The first unnamed Begin inside Form defines the Access defaults
            // for control types; these are not actual instantiated controls.
            if (isControl(type) && !section.isEmpty()) {
                control = static_cast<int>(form.controls.size());
                AccessVisualControl item;
                item.type = type;
                if(type=="Line" && form.kind==AccessDocumentKind::Report){item.height=templateLineHeight;item.lineBorderColor=templateLineBorderColor;item.lineBorderWidth=templateLineBorderWidth;item.lineBorderStyle=templateLineBorderStyle;}
                if(type=="Page") {
                    if(form.kind!=AccessDocumentKind::Form)throw std::runtime_error("Tab pages are supported only in forms");
                    for(auto it=stack.crbegin();it!=stack.crend();++it)if(it->type=="Tab" && it->control>=0){item.tabOwnerIndex=it->control;break;}
                    if(item.tabOwnerIndex<0)throw std::runtime_error("Page has no tab control");
                } else for(auto it=stack.crbegin();it!=stack.crend();++it)if(it->type=="Page" && it->control>=0){item.tabPageIndex=it->control;break;}
                if(type=="Tab" && item.tabPageIndex>=0)throw std::runtime_error("Nested tab controls are unsupported");
                item.defaultButton=templateDefaultButtons.value(type,false);
                item.cancelButton=templateCancelButtons.value(type,false);
                item.font = templateFonts.value(type);
                item.defaultValue = templateDefaults.value(type);
                item.validationRule = templateValidationRules.value(type);
                item.validationText = templateValidationTexts.value(type);
                item.textAlign = templateAlignments.value(type);
                item.decimalPlaces = templateDecimalPlaces.value(type,255);
                item.multiSelect = templateMultiSelect.value(type);
                item.columnHeads = templateColumnHeads.value(type);
                item.limitToList = templateLimitToList.value(type);
                item.autoExpand = templateAutoExpand.value(type,true);
                item.tripleState = templateTripleState.value(type,false);
                item.enterKeyBehavior = templateEnterKeyBehavior.value(type,false);
                item.listRows = templateListRows.value(type,16);
                item.listWidthTwips = templateListWidths.value(type);
                if (templateForeColors.contains(type)) item.foreColor=templateForeColors.value(type);
                if (templateBackColors.contains(type)) item.backColor=templateBackColors.value(type);
                item.backStyle=templateBackStyles.value(type,type=="OptionGroup" ? 0 : 1);
                item.canGrow=templateCanGrow.value(type,false);
                item.canShrink=templateCanShrink.value(type,false);
                item.displayWhen=templateDisplayWhen.value(type,0);
                item.hideDuplicates=templateHideDuplicates.value(type,false);
                item.runningSum=templateRunningSum.value(type,0);
                for (auto it=stack.crbegin();it!=stack.crend();++it)
                    if (it->type=="OptionGroup" && it->control>=0) { item.optionGroupIndex=it->control; break; }
                if(form.kind==AccessDocumentKind::Form && (nativeFormLockableControl(type,item.optionGroupIndex) || type=="Subform"))
                    item.locked=templateLocked.value(type,false);
                if (type=="Label")
                    for (auto it=stack.crbegin();it!=stack.crend();++it)
                        if (it->control>=0) { item.attachedControlIndex=it->control; break; }
                item.section = section;
                form.controls.push_back(item);
            }
            int group=-1;
            if(form.kind==AccessDocumentKind::Report && (type.compare("BreakLevel",Qt::CaseInsensitive)==0 || type.compare("GroupLevel",Qt::CaseInsensitive)==0)) {
                if(form.reportGroups.size()>=10) throw std::runtime_error("Report grouping exceeds ten levels");
                group=form.reportGroups.size();form.reportGroups.append(AccessReportGroup{});
            }
            stack.push_back({type, control, section, isControl(type) && section.isEmpty(),group,breakSection,-1,pageBreak});
            continue;
        }
        if (line.compare("End", Qt::CaseInsensitive) == 0) {
            if (!stack.empty()) stack.pop_back();
            continue;
        }
        const auto assignment = property.match(line);
        if (!assignment.hasMatch() || stack.empty()) continue;
        const auto key = assignment.captured(1);
        const auto value = propertyValue(assignment.captured(2));
        const auto current = stack.back();
        if(form.kind==AccessDocumentKind::Report&&current.type=="PageBreak") {
            static const QRegularExpression guidBegin(R"(^(?:\{[0-9, \t-]+\}\s*)?Begin$)",QRegularExpression::CaseInsensitiveOption);
            if(key=="GUID"&&guidBegin.match(assignment.captured(2).trimmed()).hasMatch()){stack.push_back({"BinaryProperty",-1,current.section});continue;}
            if(current.pageBreak<0){if(key=="Visible")templateBreakVisible=accessBoolean(value,true);else if(key!="Width")templateBreakSupported=false;continue;}
            auto& marker=form.reportPageBreaks[current.pageBreak];
            if(key=="Name")marker.name=value;
            else if(key=="Top"||key=="Left"){bool valid=false;const auto coordinate=value.toInt(&valid);if(!valid)marker.supported=false;else if(key=="Top"){marker.top=coordinate;marker.topKnown=true;}else marker.left=coordinate;}
            else if(key=="Visible")marker.visible=accessBoolean(value,templateBreakVisible);
            else if(key!="Width"&&key!="Tag")marker.supported=false;
            continue;
        }
        if (form.kind==AccessDocumentKind::Report) {
            const bool detailPrint=key=="OnPrint"&&!value.isEmpty()&&current.type=="Section"&&current.section=="Section"&&current.control<0&&current.breakSection<0&&form.reportDetailPrintBinding.isEmpty();
            const bool detailFormat=key=="OnFormat"&&!value.isEmpty()&&current.type=="Section"&&current.section=="Section"&&current.control<0&&current.breakSection<0&&form.reportDetailFormatBinding.isEmpty();
            const bool groupPrint=key=="OnPrint"&&!value.isEmpty()&&current.breakSection>=0&&current.control<0&&
                (current.type=="BreakHeader"||current.type=="BreakFooter")&&!form.reportGroupPrintBindings.contains(current.section);
            const bool groupFormat=key=="OnFormat"&&!value.isEmpty()&&current.breakSection>=0&&current.control<0&&
                (current.type=="BreakHeader"||current.type=="BreakFooter")&&!form.reportGroupFormatBindings.contains(current.section);
            const bool pageProperty=key.compare("OnPage",Qt::CaseInsensitive)==0;
            const bool rootReport=stack.size()==1&&current.type.compare("Report",Qt::CaseInsensitive)==0;
            const bool pageBinding=pageProperty&&rootReport&&!pageBindingSeen;
            if(pageProperty&&rootReport){
                if(pageBindingSeen)form.reportPrintLimitations.append("OnPage");
                else form.reportPageBinding=value;
                pageBindingSeen=true;
            }
            if(rootReport){
                const auto graphicsKey=key.toCaseFolded();
                static const QSet<QString> drawingProperties{"scalemode","scaleleft","scaletop","scalewidth","scaleheight","currentx","currenty","drawwidth","drawstyle","drawmode","forecolor","backstyle","fillstyle","fillcolor"};
                // Only the documented default twip coordinate system and
                // default origin are initially proven. Do not ignore other
                // explicit drawing state when dispatching report Page.
                const bool defaultCoordinate=(graphicsKey=="scalemode"&&value=="1")||
                    (graphicsKey=="drawstyle"&&value=="0")||(graphicsKey=="drawwidth"&&value=="1")||
                    (graphicsKey=="fillstyle"&&value=="1")||(graphicsKey=="forecolor"&&value=="0")||
                    ((graphicsKey=="scaleleft"||graphicsKey=="scaletop"||graphicsKey=="currentx"||graphicsKey=="currenty")&&value=="0");
                if(drawingProperties.contains(graphicsKey)&&!defaultCoordinate)form.reportPageGraphicsCustomized=true;
            }
            if(groupFormat)form.reportGroupFormatBindings.insert(current.section,value);
            if(groupPrint)form.reportGroupPrintBindings.insert(current.section,value);
            if(detailPrint)form.reportDetailPrintBinding=value;
            if(detailFormat)form.reportDetailFormatBinding=value;
            if(current.type.compare("BreakLevel",Qt::CaseInsensitive)==0 && key=="ControlSource" && !value.trimmed().isEmpty())
                form.reportPrintLimitations.append("BreakLevel");
            if ((((key=="CanShrink" && current.type!="Section" && !(current.type=="TextBox" && (current.controlTemplate || current.control>=0))) || (key=="RepeatSection" && !(current.breakSection>=0 && current.type=="BreakHeader"))
                  || (key=="HideDuplicates" && !(current.type=="TextBox" && (current.controlTemplate || current.control>=0))) || key=="Vertical") && accessBoolean(value,false))
                || (key=="CanGrow" && accessBoolean(value,false) && current.type!="Section"
                    && !(current.type=="TextBox" && (current.controlTemplate || current.control>=0)))
                || ((key=="RunningSum" && !(current.type=="TextBox" && (current.controlTemplate || current.control>=0))) && value!="0")
                || ((key=="ForceNewPage" && current.type!="Section" && current.type!="FormHeader" && current.type!="FormFooter" && current.breakSection<0) && value!="0")
                || ((key=="OnFormat" || key=="OnPrint" || pageProperty || key=="OnRetreat") && !value.isEmpty() && !detailPrint && !detailFormat && !groupPrint && !groupFormat && !pageBinding)
                || (key=="Columns" && value!="1"))
                form.reportPrintLimitations.append(key);
        }

        // GUID/NameMap/embedded-image values use `Property = Begin` followed
        // by hex bytes and `End`. That End is *not* the enclosing control End.
        static const QRegularExpression binaryBegin(R"(^(?:\{[0-9, \t-]+\}\s*)?Begin$)",
            QRegularExpression::CaseInsensitiveOption);
        const bool conditional=key.compare("ConditionalFormat",Qt::CaseInsensitive)==0&&current.control>=0;
        if(conditional) {
            auto& control=form.controls[current.control];
            if(control.conditionalFormatSeen||!binaryBegin.match(assignment.captured(2).trimmed()).hasMatch()){
                control.conditionalFormatInvalid=true;control.conditionalFormatData.clear();
            }
            control.conditionalFormatSeen=true;
        }
        if (binaryBegin.match(assignment.captured(2).trimmed()).hasMatch()) {
            int pictureControl=-1;
            if(form.kind==AccessDocumentKind::Report&&key=="PictureData"&&current.type=="Image"&&current.control>=0) {
                pictureControl=current.control;auto& picture=form.controls[pictureControl];
                if(picture.pictureDataSeen){picture.pictureDataInvalid=true;picture.embeddedPicture.clear();}
                picture.pictureDataSeen=true;
            }
            stack.push_back({"BinaryProperty", -1, current.section,false,-1,-1,pictureControl,-1,conditional?current.control:-1});
            continue;
        }
        const auto integer = [&] { bool ok = false; const int result = value.toInt(&ok); return ok ? result : 0; };
        if(current.group>=0) {
            auto& group=form.reportGroups[current.group];const auto name=key.toCaseFolded();
            if(name=="controlsource") group.controlSource=value;
            else if(name=="sortorder" || name=="groupheader" || name=="groupfooter") {
                const auto flag=accessBoolean(value,false);if(name=="sortorder") group.sortOrder=flag;else if(name=="groupheader") group.groupHeader=flag;else group.groupFooter=flag;
            } else if(name=="groupon" || name=="groupinterval" || name=="keeptogether") {
                bool valid=false;const auto number=value.toLongLong(&valid);
                if(!valid || number<std::numeric_limits<int>::min() || number>std::numeric_limits<int>::max() || (name=="groupon" && (number<-32768 || number>32767)) || (name=="keeptogether" && (number<0 || number>255))) throw std::runtime_error("Invalid report group property type");
                if(name=="groupon") group.groupOn=number;else if(name=="groupinterval") group.groupInterval=number;else group.keepTogether=number;
            }
            continue;
        }
        if(form.kind==AccessDocumentKind::Report && current.type.compare("Report",Qt::CaseInsensitive)==0 && key.compare("DateGrouping",Qt::CaseInsensitive)==0) {
            bool valid=false;const int setting=value.toInt(&valid);if(!valid || setting<0 || setting>1) throw std::runtime_error("Invalid report DateGrouping setting");
            form.reportDateGrouping=setting;continue;
        }
        if(form.kind==AccessDocumentKind::Report && current.type.compare("Report",Qt::CaseInsensitive)==0
            && (key.compare("PageHeader",Qt::CaseInsensitive)==0 || key.compare("PageFooter",Qt::CaseInsensitive)==0)) {
            bool valid=false;const int setting=value.toInt(&valid);
            if(!valid || setting<0 || setting>3) throw std::runtime_error("Invalid report page header/footer setting");
            if(key.compare("PageHeader",Qt::CaseInsensitive)==0) form.reportPageHeader=setting;else form.reportPageFooter=setting;
            continue;
        }
        if(current.breakSection>=0 && key=="ForceNewPage") {
            bool valid=false;const int setting=value.toInt(&valid);if(!valid||setting<0||setting>3)throw std::runtime_error("Invalid report group ForceNewPage");
            form.reportGroupSections[current.breakSection].forceNewPage=setting;continue;
        }
        if(current.breakSection>=0 && current.type=="BreakHeader" && key=="RepeatSection") {
            form.reportGroupSections[current.breakSection].repeatHeader=accessBoolean(value,false);continue;
        }
        if(current.breakSection>=0 && key=="BreakLevel") {
            bool valid=false;const int level=value.toInt(&valid);if(!valid || level<0 || level>=10) throw std::runtime_error("Invalid group section level");
            form.reportGroupSections[current.breakSection].level=level;form.reportGroupSections[current.breakSection].levelProven=true;continue;
        }
        if(key=="DisplayWhen" && (current.controlTemplate||current.control>=0)) {
            bool valid=false;const int setting=value.toInt(&valid);if(!valid||setting<0||setting>2)throw std::runtime_error("Invalid control DisplayWhen");
            if(current.controlTemplate)templateDisplayWhen[current.type]=setting;else form.controls[current.control].displayWhen=setting;
            continue;
        }
        if(key=="RunningSum" && current.type=="TextBox" && (current.controlTemplate || current.control>=0)) {
            bool valid=false;const auto setting=value.toInt(&valid);
            if(!valid || setting<0 || setting>2) throw std::runtime_error("Invalid imported RunningSum");
            if(current.controlTemplate) templateRunningSum[current.type]=setting;
            else form.controls[current.control].runningSum=setting;
            continue;
        }
        if(key=="CanGrow" && (current.controlTemplate || current.control>=0)) {
            const bool enabled=accessBoolean(value,false);
            if(current.controlTemplate) templateCanGrow[current.type]=enabled;
            else form.controls[current.control].canGrow=enabled;
            continue;
        }
        if(key=="CanShrink" && (current.controlTemplate || current.control>=0)) {
            const bool enabled=accessBoolean(value,false);
            if(current.controlTemplate) templateCanShrink[current.type]=enabled;
            else form.controls[current.control].canShrink=enabled;
            continue;
        }
        if(key=="HideDuplicates" && (current.controlTemplate || current.control>=0)) {
            const bool enabled=accessBoolean(value,false);
            if(current.controlTemplate) templateHideDuplicates[current.type]=enabled;
            else form.controls[current.control].hideDuplicates=enabled;
            continue;
        }
        if(key=="Cancel" && (current.controlTemplate || current.control>=0)) {
            const auto setting=accessBoolean(value,false);
            if(current.controlTemplate) templateCancelButtons[current.type]=setting;
            else form.controls[current.control].cancelButton=setting;
            continue;
        }
        if(key=="Default" && (current.controlTemplate || current.control>=0)) {
            const auto setting=accessBoolean(value,false);
            if(current.controlTemplate) templateDefaultButtons[current.type]=setting;
            else form.controls[current.control].defaultButton=setting;
            continue;
        }
        if(key=="AutoExpand" && (current.controlTemplate || current.control>=0)) {
            const auto setting=accessBoolean(value,true);
            if(current.controlTemplate)templateAutoExpand[current.type]=setting;
            else form.controls[current.control].autoExpand=setting;
            continue;
        }
        if(key=="EnterKeyBehavior" && current.type=="TextBox" && (current.controlTemplate || current.control>=0)) {
            const auto setting=accessBoolean(value,false);
            if(current.controlTemplate)templateEnterKeyBehavior[current.type]=setting;
            else form.controls[current.control].enterKeyBehavior=setting;
            continue;
        }
        if(key=="TripleState" && current.type=="CheckBox" && (current.controlTemplate || current.control>=0)) {
            const auto setting=accessBoolean(value,false);
            if(current.controlTemplate)templateTripleState[current.type]=setting;
            else form.controls[current.control].tripleState=setting;
            continue;
        }
        if(key=="Locked" && current.controlTemplate && form.kind==AccessDocumentKind::Form && (nativeFormLockableType(current.type) || current.type=="Subform")) {
            templateLocked[current.type]=accessBoolean(value,false);
            continue;
        }
        if(key=="LimitToList" && (current.controlTemplate || current.control>=0)) {
            const auto setting=accessBoolean(value,false);
            if(current.controlTemplate)templateLimitToList[current.type]=setting;
            else form.controls[current.control].limitToList=setting;
            continue;
        }
        if(key=="ListWidth" && (current.controlTemplate || current.control>=0)) {
            bool valid=false;const auto width=value.compare("Auto",Qt::CaseInsensitive)==0 ? 0 : value.toInt(&valid);
            if(value.compare("Auto",Qt::CaseInsensitive)==0)valid=true;
            if(!valid||width<0||width>32767)throw std::runtime_error("Invalid imported ListWidth");
            if(current.controlTemplate)templateListWidths[current.type]=width;
            else form.controls[current.control].listWidthTwips=width;
            continue;
        }
        if(key=="ListRows" && (current.controlTemplate || current.control>=0)) {
            bool valid=false; const auto rows=value.toInt(&valid);
            if(!valid || rows<1 || rows>255) throw std::runtime_error("Invalid imported ListRows");
            if(current.controlTemplate) templateListRows[current.type]=rows;
            else form.controls[current.control].listRows=rows;
            continue;
        }
        if(key=="ColumnHeads" && (current.controlTemplate || current.control>=0)) {
            const auto setting=accessBoolean(value,false);
            if(current.controlTemplate) templateColumnHeads[current.type]=setting;
            else form.controls[current.control].columnHeads=setting;
            continue;
        }
        if(key=="MultiSelect" && (current.controlTemplate || current.control>=0)) {
            bool valid=false; const auto setting=value.toInt(&valid);
            if(!valid || setting<0 || setting>2) throw std::runtime_error("Invalid imported MultiSelect");
            if(current.controlTemplate) templateMultiSelect[current.type]=setting;
            else form.controls[current.control].multiSelect=setting;
            continue;
        }
        if (key=="BackStyle" && (current.controlTemplate || current.control>=0)) {
            bool valid=false; const auto style=value.toInt(&valid);
            if (!valid || style<0 || style>1) throw std::runtime_error("Invalid imported BackStyle");
            if (current.controlTemplate) templateBackStyles[current.type]=style;
            else form.controls[current.control].backStyle=style;
            continue;
        }
        if(form.kind==AccessDocumentKind::Report && current.type=="Line" && (current.controlTemplate || current.control>=0)) {
            if(key=="BorderColor"||key=="BorderWidth"||key=="BorderStyle"||(key=="Height"&&current.controlTemplate)) {
                bool valid=false;const auto valueLong=value.toLongLong(&valid);
                if(!valid||valueLong<std::numeric_limits<qint32>::min()||valueLong>std::numeric_limits<qint32>::max())throw std::runtime_error("Invalid report line property");
                const auto n=static_cast<int>(valueLong);
                if(key=="Height")templateLineHeight=n;
                else if(key=="BorderColor") {if(current.controlTemplate)templateLineBorderColor=n;else form.controls[current.control].lineBorderColor=n;}
                else if(key=="BorderWidth") {if(current.controlTemplate)templateLineBorderWidth=n;else form.controls[current.control].lineBorderWidth=n;}
                else {if(current.controlTemplate)templateLineBorderStyle=n;else form.controls[current.control].lineBorderStyle=n;}
                continue;
            }
        }
        if ((key=="ForeColor" || key=="BackColor") && (current.controlTemplate || current.control>=0)) {
            bool valid=false; const auto color=value.toLongLong(&valid);
            if (!valid || color<std::numeric_limits<qint32>::min() || color>std::numeric_limits<qint32>::max())
                throw std::runtime_error("Invalid imported color Long");
            if (current.controlTemplate) (key=="ForeColor" ? templateForeColors : templateBackColors)[current.type]=static_cast<qint32>(color);
            else (key=="ForeColor" ? form.controls[current.control].foreColor : form.controls[current.control].backColor)=static_cast<qint32>(color);
            continue;
        }
        if (key=="DecimalPlaces" && (current.type=="TextBox" || current.type=="ComboBox") && (current.controlTemplate || current.control>=0)) {
            bool valid=false;const auto places=value.toInt(&valid);
            if(!valid || places<0 || (places>15 && places!=255))throw std::runtime_error("Invalid imported DecimalPlaces");
            if(current.controlTemplate)templateDecimalPlaces[current.type]=places;
            else form.controls[current.control].decimalPlaces=places;
            continue;
        }
        if (key=="TextAlign" && (current.controlTemplate || current.control>=0)) {
            bool valid=false; const auto alignment=value.toInt(&valid);
            if (!valid || alignment<0 || alignment>4) throw std::runtime_error("Invalid imported TextAlign");
            if (current.controlTemplate) templateAlignments[current.type]=alignment;
            else form.controls[current.control].textAlign=alignment;
            continue;
        }
        if (key=="DefaultValue" && value.size()>255) throw std::runtime_error("Imported default expression exceeds 255 code units");
        if (current.controlTemplate && key=="DefaultValue") { templateDefaults[current.type]=value; continue; }
        if (current.controlTemplate && key=="ValidationRule") { templateValidationRules[current.type]=value; continue; }
        if (current.controlTemplate && key=="ValidationText") { templateValidationTexts[current.type]=value; continue; }
        if (current.controlTemplate && fontProperty(templateFonts[current.type],key,value)) continue;
        if (current.control >= 0) {
            auto& control = form.controls[current.control];
            if (fontProperty(control.font,key,value)) continue;
            if (key == "Name") control.name = value;
            else if (key == "EventProcPrefix") control.eventProcPrefix = value;
            else if (key == "Caption") control.caption = value;
            else if (key == "Tag") control.tag = value;
            else if (key == "ControlSource") control.controlSource = value;
            else if (key == "DefaultValue") control.defaultValue = value;
            else if (key == "ValidationRule") control.validationRule = value;
            else if (key == "ValidationText") control.validationText = value;
            else if (key == "InputMask") control.inputMask = value;
            else if (key == "AutoTab") control.autoTab = accessBoolean(value,false);
            else if (key == "Format") control.format = value;
            else if (key == "OptionValue") control.optionValue = integer();
            else if (key == "RowSource") control.rowSource = value;
            else if (key == "RowSourceType") control.rowSourceType = value;
            else if (key == "BoundColumn") control.boundColumn = integer();
            else if (key == "ColumnCount") control.columnCount = integer();
            else if (key == "ColumnWidths") control.columnWidths = value;
            else if(form.kind==AccessDocumentKind::Form&&key=="LinAccessDatasheetLabel")control.nativeDatasheetLabel=value;
            else if (form.kind==AccessDocumentKind::Form && (key=="ColumnOrder" || key=="ColumnWidth")) {
                bool valid=false;const auto number=value.toInt(&valid);
                if(!valid || number<(key=="ColumnWidth"?-2:0) || number>32767)
                    throw std::runtime_error("Invalid imported datasheet column setting");
                if(key=="ColumnOrder")control.datasheetColumnOrder=number;else control.datasheetColumnWidth=number;
            }
            else if (form.kind==AccessDocumentKind::Form && key=="ColumnHidden")
                control.datasheetColumnHidden=accessBoolean(value,false);
            else if (key == "SourceObject") control.sourceObject = value;
            else if (key == "LinkMasterFields") control.linkMasterFields = value;
            else if (key == "LinkChildFields") control.linkChildFields = value;
            else if (key == "LinAccessLinkEditExisting" && control.type=="Subform") control.nativeLinkedEditExisting=integer()!=0;
            else if (key == "LinAccessLinkAddNew" && control.type=="Subform") control.nativeLinkedAddNew=integer()!=0;
            else if (key == "LinAccessLinkDeleteExisting" && control.type=="Subform") control.nativeLinkedDeleteExisting=integer()!=0;
            else if (key == "OnClick") control.onClick = value;
            else if (key == "OnDblClick") control.onDblClick = value;
            else if (key == "OnKeyDown") control.onKeyDown = value;
            else if (key == "OnKeyPress") control.onKeyPress = value;
            else if (key == "OnChange") control.onChange = value;
            else if (key == "OnUndo") control.onUndo = value;
            else if (key == "OnDirty") control.onDirty = value;
            else if (key == "OnGotFocus") control.onGotFocus = value;
            else if (key == "OnLostFocus") control.onLostFocus = value;
            else if (key == "OnExit") control.onExit = value;
            else if (key == "OnEnter") control.onEnter = value;
            else if (key == "OnNotInList") control.onNotInList = value;
            else if (key == "OnKeyUp") control.onKeyUp = value;
            else if (key == "OnMouseDown") control.onMouseDown = value;
            else if (key == "OnMouseUp") control.onMouseUp = value;
            else if (key == "OnMouseMove") control.onMouseMove = value;
            else if (key == "Class") control.className = value;
            else if (key == "OLEClass") control.oleClass = value;
            else if (key == "AfterUpdate") control.afterUpdate = value;
            else if (key == "BeforeUpdate") control.beforeUpdate = value;
            else if (key == "Left") {control.left=integer();if(control.type=="Page")control.pageLeftKnown=true;}
            else if (key == "Top") {control.top=integer();if(control.type=="Page")control.pageTopKnown=true;}
            else if(key=="Style" && control.type=="Tab") {bool valid=false;const auto style=value.toInt(&valid);if(!valid || style<0 || style>2)throw std::runtime_error("Invalid Access tab Style");control.tabStyle=style;}
            else if(key=="PageIndex" && control.type=="Page") {bool valid=false;const auto order=value.toInt(&valid);if(!valid || order<0 || order>63)throw std::runtime_error("Invalid tab page index");control.pageOrder=order;}
            else if(control.type=="Image"&&(key=="SizeMode"||key=="PictureType")) {
                bool valid=false;const auto setting=value.toInt(&valid);if(!valid)control.pictureDataInvalid=true;
                else if(key=="SizeMode")control.pictureSizeMode=setting;else control.pictureType=setting;
            }
            else if (key == "Width") control.width = integer();
            else if (key == "Height") control.height = integer();
            else if (key == "Visible") control.visible = accessBoolean(value,true);
            else if (key == "Enabled") control.enabled = accessBoolean(value,true);
            else if (key == "Locked") control.locked = accessBoolean(value,false);
            else if (key == "ControlTipText") {
                if(value.size()>255||!value.isValidUtf16()||value.contains(QChar(0)))throw std::runtime_error("Invalid imported ControlTipText");
                control.controlTipText=value;
            }
            else if (key == "TabStop") control.tabStop = accessBoolean(value,true);
            else if (key == "TabIndex") {
                bool valid=false; const auto index=value.toInt(&valid);
                if (!valid || index<0 || index>32767) throw std::runtime_error("Invalid imported TabIndex");
                control.tabIndex=index;
            }
        } else if (current.type == "Form" || current.type == "Report") {
            static const QSet<QString> events{"beforeinsert","afterinsert","ondelete","beforedelconfirm","afterdelconfirm","onopen","onload","oncurrent","ondirty","onundo","beforeupdate","afterupdate","onunload","onclose","onactivate","ondeactivate","onnodata","onerror","onpage","onkeydown","onkeypress","onkeyup","ontimer"};
            const auto event=key.toCaseFolded();
            if (events.contains(event) || (current.type=="Form" && (event=="onresize"||event=="ondblclick"||event=="onfilter"||event=="onapplyfilter"))) form.events.insert(event,value);
            if (key == "DataEntry") form.dataEntry=accessBoolean(value,false);
            if (key == "AllowAdditions") form.allowAdditions = accessBoolean(value,true);
            if (key == "AllowEdits") form.allowEdits = accessBoolean(value,true);
            if (key == "AllowFilters" && current.type=="Form") form.allowFilters = accessBoolean(value,true);
            if (key == "AllowDeletions") form.allowDeletions = accessBoolean(value,true);
            if (key == "Caption") form.caption = value;
            else if (key == "Tag") form.tag = value;
            else if (key == "RecordSource") form.recordSource = value;
            else if (key == "Filter") form.filter = value;
            else if (key == "OrderBy") form.orderBy = value;
            else if (key == "OrderByOn" || key == "OrderByOnLoad") form.orderByOnLoad = accessBoolean(value,false);
            else if (key == "LinAccessQueryUpdateOnly" && current.type=="Form") {
                if(value!="1") throw std::runtime_error("Invalid native query update option");
                form.nativeQueryUpdateOnly=true;
            }
            else if (key == "LinAccessQueryFullWrites" && current.type=="Form") {
                if(value!="1") throw std::runtime_error("Invalid native unfiltered query option");
                form.nativeQueryFullWrites=true;
            }
            else if(key=="LinAccessAuthoredDatasheet" && current.type=="Form") {
                if(value!="1")throw std::runtime_error("Invalid native datasheet marker");
                form.nativeAuthoredDatasheet=true;
            }
            else if(current.type=="Form" && key=="DividingLines")form.dividingLines=accessBoolean(value,true);
            else if(current.type=="Form" && (key=="DefaultView"||key=="ViewsAllowed")) {
                bool valid=false;const auto number=value.toInt(&valid);
                if(!valid || number<0 || number>(key=="DefaultView"?4:2))
                    throw std::runtime_error("Invalid imported form view setting");
                if(key=="DefaultView")form.defaultView=number;else form.viewsAllowed=number;
            }
            else if(current.type=="Form" && key=="RowHeight") {
                bool valid=false;const auto number=value.toInt(&valid);
                if(!valid||number<-1||number>32767)throw std::runtime_error("Invalid datasheet row height");
                form.datasheetRowHeight=number;
            }
            else if(current.type=="Form" && key=="DatasheetFontName")form.datasheetFont.name=value;
            else if(current.type=="Form" && key.startsWith("DatasheetFont") &&
                    fontProperty(form.datasheetFont,key=="DatasheetFontHeight"?QString("FontSize"):key.mid(9),value)) continue;
            else if(current.type=="Form" && key=="DatasheetGridlinesBehavior") {
                bool valid=false;const auto number=value.toInt(&valid);
                if(!valid||number<0||number>3)throw std::runtime_error("Invalid datasheet gridline setting");
                form.datasheetGridlinesBehavior=number;
            }
            else if(current.type=="Form" && key=="DatasheetGridlinesColor") {
                bool valid=false;const auto number=value.toLongLong(&valid);
                if(!valid||number<std::numeric_limits<qint32>::min()||number>std::numeric_limits<qint32>::max())
                    throw std::runtime_error("Invalid datasheet gridline color");
                form.datasheetGridlinesColor=static_cast<qint32>(number);
            }
            else if (key == "RecordsetType" && current.type=="Form") {
                bool valid=false;const auto mode=value.toInt(&valid);
                if(!valid || mode<0 || mode>2) throw std::runtime_error("Invalid imported RecordsetType");
                form.recordsetType=mode;
            }
            else if (key == "Cycle") {
                bool valid=false; const auto mode=value.toInt(&valid);
                if (!valid || mode<0 || mode>2) throw std::runtime_error("Invalid imported Cycle");
                form.cycle=mode;
            }
            else if (key == "TimerInterval") {
                bool valid=false; const auto interval=value.toLongLong(&valid);
                if (!valid || interval<0 || interval>std::numeric_limits<int>::max()) throw std::runtime_error("Invalid imported TimerInterval");
                form.timerInterval=static_cast<int>(interval);
            }
            else if (key == "NavigationButtons" && current.type=="Form") form.navigationButtons=accessBoolean(value,true);
            else if (key == "RecordSelectors" && current.type=="Form") form.recordSelectors=accessBoolean(value,true);
            else if (key == "ScrollBars" && current.type=="Form") {
                bool valid=false;const auto mode=value.toInt(&valid);
                if(!valid || mode<0 || mode>3)throw std::runtime_error("Invalid imported form ScrollBars");
                form.scrollBars=mode;
            }
            else if (key == "KeyPreview") form.keyPreview = accessBoolean(value,false);
            else if (key == "Modal") form.modal = accessBoolean(value,false);
            else if (key == "PopUp") form.popup = accessBoolean(value,false);
            else if (key == "AutoCenter") form.autoCenter = accessBoolean(value,false);
            else if (key == "AutoResize") form.autoResize=accessBoolean(value,true);
            else if (key=="Left"||key=="Top"||key=="Right"||key=="Bottom") {
                bool valid=false;const auto coordinate=value.toLongLong(&valid);
                // Preserve explicit signed window bounds; an absent or
                // invalid coordinate cannot prove a saved rectangle.
                auto& target=key=="Left"?form.windowLeft:key=="Top"?form.windowTop:key=="Right"?form.windowRight:form.windowBottom;
                if(valid&&coordinate>=std::numeric_limits<int>::min()&&coordinate<=std::numeric_limits<int>::max())target=static_cast<int>(coordinate);
                else target.reset();
            }
            else if (key == "ControlBox") form.controlBox=accessBoolean(value,true);
            else if (key == "CloseButton") form.closeButton=accessBoolean(value,true);
            else if (key == "MinButton" || key == "MaxButton") {
                const int bit=key=="MinButton"?1:2;
                if(accessBoolean(value,true))form.minMaxButtons|=bit;else form.minMaxButtons&=~bit;
            }
            else if (key=="MinMaxButtons" || key=="BorderStyle") {
                bool valid=false;const auto mode=value.toInt(&valid);
                if(!valid || mode<0 || mode>3)throw std::runtime_error("Invalid imported window appearance property");
                if(key=="MinMaxButtons")form.minMaxButtons=mode;else form.windowBorderStyle=mode;
            }
            else if (key == "FilterOnLoad") form.filterOnLoad = accessBoolean(value,false);
            else if (key == "Width") form.width = integer();
        } else if (current.type == "Section" || current.type == "FormHeader"
                   || current.type == "FormFooter" || current.type == "PageHeader"
                   || current.type == "PageFooter" || current.breakSection>=0) {
            if (key == "Height") {
                bool valid=false;
                const auto height=value.toLongLong(&valid);
                if (!valid || height<0 || height>std::numeric_limits<int>::max())
                    throw std::runtime_error("Invalid imported section height");
                sections[current.section]=static_cast<int>(height);
            } else if(key=="Name") {
                form.sectionNames.insert(current.section,value);
            } else if(key=="ForceNewPage" && (current.type=="Section" || current.type=="FormHeader" || current.type=="FormFooter")) {
                bool valid=false; const int setting=value.toInt(&valid);
                if(!valid || setting<0 || setting>3) throw std::runtime_error("Invalid report section ForceNewPage");
                if(current.type=="Section") form.detailForceNewPage=setting;
                else if(current.type=="FormHeader") form.reportHeaderForceNewPage=setting;
                else form.reportFooterForceNewPage=setting;
            } else if(key=="Visible") {
                form.sectionVisible.insert(current.section,accessBoolean(value,true));
            } else if(key=="DisplayWhen") {
                bool valid=false;const int setting=value.toInt(&valid);if(!valid||setting<0||setting>2)throw std::runtime_error("Invalid section DisplayWhen");
                form.sectionDisplayWhen.insert(current.section,setting);
            } else if (key=="CanGrow") {
                form.sectionCanGrow.insert(current.section,accessBoolean(value,false));
            } else if (key=="CanShrink") {
                form.sectionCanShrink.insert(current.section,accessBoolean(value,false));
            } else if (key=="KeepTogether") {
                form.sectionKeepTogether.insert(current.section,accessBoolean(value,false));
            } else if (key=="BackColor") {
                bool valid=false; const auto color=value.toLongLong(&valid);
                if (!valid || color<std::numeric_limits<qint32>::min() || color>std::numeric_limits<qint32>::max())
                    throw std::runtime_error("Invalid imported section color Long");
                form.sectionBackColors.insert(current.section,static_cast<qint32>(color));
            }
        }
    }
    for(const auto& block:stack)if(block.pictureControl>=0){form.controls[block.pictureControl].pictureDataInvalid=true;form.controls[block.pictureControl].embeddedPicture.clear();}
    for(const auto& block:stack)if(block.conditionalControl>=0){auto& control=form.controls[block.conditionalControl];control.conditionalFormatInvalid=true;control.conditionalFormatData.clear();}
    for(auto& control:form.controls)if(control.conditionalFormatSeen&&control.conditionalFormatData.isEmpty())control.conditionalFormatInvalid=true;
    for (auto it=sections.cbegin();it!=sections.cend();++it)
        form.sectionHeights.insert(it.key(),it.value());
    // Reports place the report footer before the final page footer in preview.
    QStringList order;
    if(form.kind==AccessDocumentKind::Report) {
        order={"FormHeader","PageHeader"};
        for(int level=0;level<10;++level) for(const auto& group:form.reportGroupSections) if(group.header && group.level==level) order.append(group.section);
        order.append("Section");
        for(int level=9;level>=0;--level) for(const auto& group:form.reportGroupSections) if(!group.header && group.level==level) order.append(group.section);
        order<<"FormFooter"<<"PageFooter";
    } else order={"FormHeader","Section","FormFooter"};
    qint64 total=0;
    for (const auto& section:order) {
        form.sectionOffsets.insert(section,static_cast<int>(total));
        total+=sections.value(section);
        if (total>std::numeric_limits<int>::max())
            throw std::runtime_error("Imported section layout exceeds coordinate range");
    }
    for (auto& control:form.controls) {
        const qint64 top=static_cast<qint64>(control.top)+form.sectionOffsets.value(control.section);
        if (top<std::numeric_limits<int>::min() || top>std::numeric_limits<int>::max())
            throw std::runtime_error("Imported control exceeds coordinate range");
        control.top=static_cast<int>(top);
    }
    QHash<int,int> tabPages;QSet<QString> tabNames;
    for(int i=0;i<form.controls.size();++i) {
        const auto& control=form.controls[i];if(control.type!="Tab" && control.type!="Page")continue;
        if(control.name.isEmpty() || tabNames.contains(control.name.toCaseFolded()))throw std::runtime_error("Invalid tab/page control name");tabNames.insert(control.name.toCaseFolded());
        if(!control.controlSource.isEmpty() || control.locked || !control.onClick.isEmpty() || (control.type!="Tab" && !control.onChange.isEmpty()) || !control.onGotFocus.isEmpty() || !control.onLostFocus.isEmpty() || !control.onExit.isEmpty() || !control.onEnter.isEmpty() || !control.onDirty.isEmpty() || !control.onUndo.isEmpty() || !control.onDblClick.isEmpty() || !control.beforeUpdate.isEmpty() || !control.afterUpdate.isEmpty() || !control.onKeyDown.isEmpty() || !control.onKeyPress.isEmpty() || !control.onKeyUp.isEmpty() || !control.onMouseDown.isEmpty() || !control.onMouseUp.isEmpty() || !control.onMouseMove.isEmpty())throw std::runtime_error("Active tab/page events or binding are unsupported");
        if(control.type=="Page") {
            const int ordinal=tabPages.value(control.tabOwnerIndex);if(control.tabOwnerIndex<0 || control.tabOwnerIndex>=i || ordinal>=64 || (control.pageOrder && *control.pageOrder!=ordinal) || !control.pageLeftKnown || !control.pageTopKnown)throw std::runtime_error("Tab page order or geometry is not available");
            tabPages[control.tabOwnerIndex]=ordinal+1;
        }
    }
    for(int i=0;i<form.controls.size();++i)if(form.controls[i].type=="Tab" && !tabPages.contains(i))throw std::runtime_error("Tab control has no supported pages");
    for(const auto& name:tabNames) {int count=0;for(const auto& control:form.controls)if(control.name.toCaseFolded()==name)++count;if(count!=1)throw std::runtime_error("Tab/page control name is ambiguous");}
    form.height=qMax(2000,static_cast<int>(total));
    return form;
}

AccessReportPrinterSelection parseAccessReportPrinterSelection(const QString& source) {
    using Kind=AccessReportPrinterKind;
    enum class Capture { Ignore, Device, Driver, Page };
    static const QRegularExpression begin(R"(^Begin(?:\s+(\w+))?$)",QRegularExpression::CaseInsensitiveOption);
    static const QRegularExpression property(R"(^([A-Za-z][A-Za-z0-9_]*)\s*=\s*(.*?)\s*$)");
    static const QRegularExpression binaryBegin(R"(^(?:\{[0-9, \t-]+\}\s*)?Begin$)",QRegularExpression::CaseInsensitiveOption);
    static const QRegularExpression hex(R"(^0x([0-9a-fA-F]+)\s*,?$)");
    QStringList stack;bool found=false,complete=false,binary=false,seenDevice=false,seenDefault=false,explicitDefault=false;
    QByteArray bytes,driverBytes,pageBytes;bool legacyDriver=false,legacyPage=false,invalidDriver=false,invalidPage=false;
    Capture capture=Capture::Ignore;
    for(const auto& raw:saveAsTextLines(source)) {
        const auto line=raw.trimmed();
        if(binary) {
            if(line.compare("End",Qt::CaseInsensitive)==0){binary=false;capture=Capture::Ignore;continue;}
            if(capture!=Capture::Ignore) {
                auto* target=capture==Capture::Device?&bytes:capture==Capture::Driver?&driverBytes:&pageBytes;
                const int bound=capture==Capture::Device?4096:capture==Capture::Driver?156+65535:56;
                const auto match=hex.match(line);const auto digits=match.captured(1);
                if(!match.hasMatch()||digits.size()%2||digits.size()>8192||target->size()+digits.size()/2>bound) {
                    if(capture==Capture::Device)return {};
                    if(capture==Capture::Driver)invalidDriver=true;else invalidPage=true;
                    capture=Capture::Ignore;continue;
                }
                target->append(QByteArray::fromHex(digits.toLatin1()));
            }
            continue;
        }
        const auto start=begin.match(line);
        if(start.hasMatch()) {
            const auto type=start.captured(1);
            if(stack.isEmpty()) {
                if(found||type.compare("Report",Qt::CaseInsensitive)!=0)return {};
                found=true;
            }
            stack.append(type);continue;
        }
        if(line.compare("End",Qt::CaseInsensitive)==0) {
            if(stack.isEmpty())return {};
            stack.removeLast();
            if(stack.isEmpty()){complete=true;break;}
            continue;
        }
        if(stack.isEmpty())continue;
        const auto assignment=property.match(line);if(!assignment.hasMatch())continue;
        const auto key=assignment.captured(1).toCaseFolded(),value=assignment.captured(2).trimmed();
        const bool atRoot=stack.size()==1;
        if(atRoot&&(key=="prtdevmode"||key=="prtmip")) {
            bool& seen=key=="prtdevmode"?legacyDriver:legacyPage;
            bool& invalid=key=="prtdevmode"?invalidDriver:invalidPage;
            if(seen)invalid=true;
            seen=true;
            if(binaryBegin.match(value).hasMatch()) {
                binary=true;capture=invalid?Capture::Ignore:key=="prtdevmode"?Capture::Driver:Capture::Page;
            }else invalid=true;
            continue;
        }
        if(atRoot&&key=="prtdevnames") {
            if(seenDevice||!binaryBegin.match(value).hasMatch())return {};
            seenDevice=true;binary=true;capture=Capture::Device;continue;
        }
        if(atRoot&&key=="usedefaultprinter") {
            if(seenDefault)return {};
            seenDefault=true;
            if(value.compare("True",Qt::CaseInsensitive)==0||value.compare("Yes",Qt::CaseInsensitive)==0||value=="-1")explicitDefault=true;
            else if(value.compare("False",Qt::CaseInsensitive)==0||value.compare("No",Qt::CaseInsensitive)==0||value=="0")explicitDefault=false;
            else return {};
            continue;
        }
        if(binaryBegin.match(value).hasMatch()){binary=true;capture=Capture::Ignore;}
    }
    if(!found||!complete||binary)return {};
    auto selection=seenDevice?decodeAccessReportDevNames(bytes):AccessReportPrinterSelection{Kind::Default,{}};
    if(selection.kind==Kind::Unsupported||(seenDefault&&(explicitDefault!=(selection.kind==Kind::Default))))return {};
    selection.legacyDriverSettings=legacyDriver;selection.legacyPageSettings=legacyPage;
    if(legacyDriver&&!invalidDriver)selection.publicDevMode=decodeAccessReportPublicDevMode(driverBytes);
    if(legacyPage&&!invalidPage)selection.prtMip=decodeAccessReportPrtMip(pageBytes);
    return selection;
}

}
