#include "native_form_controls.hpp"
#include "native_form_events.hpp"
#include "native_column_widths.hpp"
#include "native_row_source_callback.hpp"
#include "native_control_default.hpp"
#include <QDialog>
#include <QDialogButtonBox>
#include <QComboBox>
#include <QCheckBox>
#include <QFontDialog>
#include <QColorDialog>
#include <QApplication>
#include <QPersistentModelIndex>
#include <QSpinBox>
#include <QLineEdit>
#include <QRect>
#include <QStyledItemDelegate>
#include <QGroupBox>
#include <QSignalBlocker>
#include <functional>
#include <memory>
#include <QTableWidget>
#include <QHeaderView>
#include <QPushButton>
#include <QLabel>
#include <QVBoxLayout>
#include <QHBoxLayout>
#include <QRegularExpression>
#include <cmath>
#include <limits>
namespace linaccess {
namespace {
const QStringList types{"TextBox","Label","CommandButton","CheckBox","ComboBox","ListBox","OptionGroup","Subform","Tab","Page"};
const QStringList keys{"type","name","caption","control_source","left","top","width","height","row_source_type","row_source","onclick","column_count","bound_column","column_widths","default_value","format","input_mask","source_object","link_master_field","link_child_field","link_edit_existing","link_add_new","link_delete_existing","container","tab_style"};
const QStringList stateKeys{"visible","enabled","locked","tab_stop","tab_index","tag"};
const QStringList listPolicyKeys{"list_rows","list_width_twips","column_heads","limit_to_list","multi_select"};
const QStringList styleKeys{"font","fore_color","back_color","back_style","text_align"};
class ControlPropertyDelegate final:public QStyledItemDelegate {
public:
    using QStyledItemDelegate::QStyledItemDelegate;
    QWidget* createEditor(QWidget* parent,const QStyleOptionViewItem& options,const QModelIndex& index) const override {
        auto* editor=QStyledItemDelegate::createEditor(parent,options,index);
        if(auto* text=qobject_cast<QLineEdit*>(editor)) text->setMaxLength(65536);
        return editor;
    }
};
QString quoted(const QString& value) {
    if(value.size()>65536 || !value.isValidUtf16() || value.contains(QChar(0)) || value.contains('\r') || value.contains('\n')) throw VbaRuntimeError(5,"Invalid native control property text");
    auto text=value;text.replace('"',"\"\"");return '"'+text+'"';
}
}
QString nativeFormEventPrefix(QString name) {
    for(auto& character:name) if(!character.isLetterOrNumber() && character!='_') character='_';
    if(name.isEmpty() || name.front().isDigit()) name.prepend('_');
    return name;
}
QStringList nativeLinkedSubformFields(const QString& fields) {
    static const QRegularExpression identifier("^[A-Za-z_][A-Za-z0-9_]{0,63}$");
    const auto parts=fields.split(';');if(parts.size()>8)return {};
    QStringList result;QSet<QString> seen;
    for(auto part:parts) {part=part.trimmed();const auto folded=part.toCaseFolded();if(!identifier.match(part).hasMatch() || seen.contains(folded))return {};seen.insert(folded);result.append(part);}
    return result;
}
QString nativeSubformName(QString source) {
    source=source.trimmed();if(source.startsWith("Form.",Qt::CaseInsensitive))source=source.mid(5).trimmed();
    if(source.isEmpty() || source.size()>255 || !source.isValidUtf16() || source.contains(QChar::Null) || source.contains('\n') || source.contains('\r'))throw VbaRuntimeError(5,"Invalid native subform source");
    return source;
}
NativeFormControls nativeFormControls(const QJsonValue& definition,const QStringList& fields,const QStringList& schema,const QSet<QString>& procedures) {
    NativeFormControls result;
    if(fields.size()>255) throw VbaRuntimeError(5,"Native form accepts at most 255 bound fields");
    QSet<QString> used,prefixes;
    for(const auto* name:{"btnNeu","btnSpeichern","btnAktion"}) {used.insert(QString::fromLatin1(name).toCaseFolded());prefixes.insert(QString::fromLatin1(name).toCaseFolded());}
    for(const auto& name:fields) {
        const auto prefix=nativeFormEventPrefix(name).toCaseFolded();
        if(prefixes.contains(prefix)) throw VbaRuntimeError(5,"Duplicate or reserved native bound field event prefix");
        used.insert(name.toCaseFolded());
        prefixes.insert(prefix);
    }
    if(definition.isUndefined()) return result;
    if(!definition.isArray() || definition.toArray().size()>128) throw VbaRuntimeError(5,"Native form accepts at most 128 additional controls");
    struct Node {QString type,name,container;QRect rect;QStringList lines;};QList<Node> nodes;
    int ordinal=fields.size();
    for(const auto& value:definition.toArray()) {
        if(!value.isObject()) throw VbaRuntimeError(5,"Native control requires an object");const auto object=value.toObject();
        for(auto entry=object.begin();entry!=object.end();++entry) if(!keys.contains(entry.key()) && !stateKeys.contains(entry.key()) && !styleKeys.contains(entry.key()) && !listPolicyKeys.contains(entry.key()) && entry.key()!="options") throw VbaRuntimeError(3251,"Unsupported native control property");
        const auto string=[&](const QString& key,const QString& fallback=QString{}) {
            const auto value=object.value(key);if(!value.isUndefined() && !value.isString()) throw VbaRuntimeError(13,"Native control property requires text");
            const auto text=value.isUndefined() ? fallback : value.toString();(void)quoted(text);return text;
        };
        const auto type=string("type"),name=string("name");
        static const QRegularExpression identifier("^[\\p{L}_][\\p{L}\\p{N}_]*$");
        if(!types.contains(type) || name.size()>64 || !identifier.match(name).hasMatch()) throw VbaRuntimeError(5,"Native control requires a supported type and identifier name");
        const auto prefix=nativeFormEventPrefix(name).toCaseFolded();
        if(used.contains(name.toCaseFolded()) || prefixes.contains(prefix)) throw VbaRuntimeError(5,"Duplicate native control name or event prefix");
        used.insert(name.toCaseFolded());prefixes.insert(prefix);result.names.append(name);
        const auto source=string("control_source"),caption=string("caption"),rows=string("row_source"),rowType=string("row_source_type","Table/Query");
        const bool list=type=="ComboBox" || type=="ListBox",optionGroup=type=="OptionGroup",tab=type=="Tab",page=type=="Page";
        const auto container=string("container").trimmed();
        if(tab && (!container.isEmpty() || !source.isEmpty() || !caption.isEmpty()))throw VbaRuntimeError(5,"Tab is an unbound top-level container");
        if(page && (container.isEmpty() || !source.isEmpty()))throw VbaRuntimeError(5,"Page requires its tab name as container and no source");
        if(page)for(const auto& key:styleKeys)if(object.contains(key))throw VbaRuntimeError(3251,"Native page styles are not supported");
        const auto sourceObject=string("source_object");const bool subform=type=="Subform";
        if(subform) {if(!source.isEmpty() || !caption.isEmpty())throw VbaRuntimeError(5,"Subform requires SourceObject, not ControlSource or Caption");(void)nativeSubformName(sourceObject);}
        else if(!sourceObject.isEmpty())throw VbaRuntimeError(5,"Only subforms have SourceObject");
        const auto linkMaster=string("link_master_field"),linkChild=string("link_child_field");
        if(!linkMaster.isEmpty() || !linkChild.isEmpty()) {
            const auto masters=nativeLinkedSubformFields(linkMaster),children=nativeLinkedSubformFields(linkChild);
            if(!subform || masters.isEmpty() || masters.size()!=children.size())throw VbaRuntimeError(3251,"Native subform link requires matching semicolon-separated field names");
        }
        const auto editLink=object.value("link_edit_existing");if(!editLink.isUndefined() && !editLink.isBool())throw VbaRuntimeError(5,"Invalid linked subform edit setting");
        if(editLink.toBool() && (!subform || linkMaster.isEmpty() || linkChild.isEmpty()))throw VbaRuntimeError(3251,"Linked edits require a native linked subform");
        const auto addLink=object.value("link_add_new");if(!addLink.isUndefined() && !addLink.isBool())throw VbaRuntimeError(5,"Invalid linked insertion setting");
        if(addLink.toBool() && !editLink.toBool())throw VbaRuntimeError(3251,"Linked insertion requires existing row editing");
        const auto deleteLink=object.value("link_delete_existing");if(!deleteLink.isUndefined() && !deleteLink.isBool())throw VbaRuntimeError(5,"Invalid linked deletion setting");
        if(deleteLink.toBool() && !editLink.toBool())throw VbaRuntimeError(3251,"Linked deletion requires existing row editing");
        const auto optionValue=object.value("options");QJsonArray options;
        if(optionGroup) {
            if(!optionValue.isArray() || optionValue.toArray().size()<2 || optionValue.toArray().size()>16)throw VbaRuntimeError(5,"OptionGroup requires two to sixteen options");
            options=optionValue.toArray();if(source.startsWith('='))throw VbaRuntimeError(3251,"Calculated option-group source unsupported");
        } else if(!optionValue.isUndefined())throw VbaRuntimeError(5,"Only option groups have options");
        if((type=="Label" || type=="CommandButton") && !source.isEmpty()) throw VbaRuntimeError(5,"This control has no ControlSource");
        if((type=="TextBox" || list || optionGroup) && !caption.isEmpty()) throw VbaRuntimeError(5,"Use a separate Label for this control caption");
        if(!list && !rows.isEmpty()) throw VbaRuntimeError(5,"Only list controls have a RowSource");
        if(list && rowType!="Table/Query" && rowType!="Value List" && !(nativeRowSourceCallbackType(rowType)&&rows.trimmed().isEmpty())) throw VbaRuntimeError(3251,"Unsupported native row source type; callback requires a public function name and empty RowSource");
        if(!source.isEmpty() && !source.startsWith('=')) {
            auto field=source;if(field.startsWith('[') && field.endsWith(']')) field=field.mid(1,field.size()-2).replace("]]","]");
            int matches=0;for(const auto& column:schema) matches+=column.compare(field,Qt::CaseInsensitive)==0;
            if(matches!=1) throw VbaRuntimeError(matches ? 3251 : 3265,"ControlSource field unavailable or ambiguous");
        }
        const auto defaultValue=string("default_value"),format=string("format"),inputMask=string("input_mask");
        const auto tag=string("tag");if(tag.size()>2048) throw VbaRuntimeError(5,"Native Tag exceeds 2048 characters");
        if(defaultValue.size()>255 || format.size()>1024) throw VbaRuntimeError(5,"Native default/format property exceeds its limit");
        if(!defaultValue.isEmpty()) {
            if(type=="Label" || type=="CommandButton" || tab || page || subform || source.startsWith('=')) throw VbaRuntimeError(5,"This control has no editable default value");
            (void)nativeControlDefaultLiteral(defaultValue);
        }
        if((!format.isEmpty() || !inputMask.isEmpty()) && type!="TextBox") throw VbaRuntimeError(5,"Format and InputMask require a TextBox");
        if(!inputMask.isEmpty() && inputMask.compare("Password",Qt::CaseInsensitive)!=0) throw VbaRuntimeError(3251,"Only native Password input masks are implemented");
        const auto integer=[&](const QString& key,int fallback,int minimum) {
            const auto value=object.value(key);if(value.isUndefined()) return fallback;const auto number=value.toDouble(-1);
            if(!value.isDouble() || !std::isfinite(number) || number!=std::floor(number) || number<minimum || number>((key=="tab_index"||key=="list_width_twips") ? 32767 : 30000)) throw VbaRuntimeError(5,"Invalid native control integer property");return static_cast<int>(number);
        };
        const auto flag=[&](const QString& key,bool fallback) {const auto value=object.value(key);if(value.isUndefined()) return fallback;if(!value.isBool()) throw VbaRuntimeError(13,"Native control state requires a Boolean");return value.toBool();};
        const bool visible=flag("visible",true),enabled=flag("enabled",true),locked=flag("locked",false),tabStop=flag("tab_stop",type!="Label" && !page);
        const int tabIndex=integer("tab_index",type=="Label" || page ? 0 : ordinal,0);
        if(tabIndex>32767 || ((type=="Label" || page) && (tabStop || tabIndex!=0))) throw VbaRuntimeError(5,"Invalid native tab configuration");
        if(locked && type!="TextBox" && type!="ListBox" && type!="ComboBox") throw VbaRuntimeError(3251,"Locked authoring requires a text or list control");
        const int tabStyle=integer("tab_style",0,0);if(tabStyle>2 || (!tab && object.contains("tab_style")))throw VbaRuntimeError(5,"Tab Style requires a Tab and value 0, 1 or 2");
        const int columns=integer("column_count",1,1),bound=integer("bound_column",1,0);const auto columnWidths=string("column_widths");
        if(columns>255 || bound>columns) throw VbaRuntimeError(5,"Invalid native list column configuration");
        if(!list && (columns!=1 || bound!=1 || !columnWidths.isEmpty())) throw VbaRuntimeError(5,"Only list controls have column properties");
        const int listRows=integer("list_rows",16,1),listWidth=integer("list_width_twips",0,0),multiSelect=integer("multi_select",0,0);
        const bool columnHeads=flag("column_heads",false),limitToList=flag("limit_to_list",false);
        if(listRows>255||multiSelect>2)throw VbaRuntimeError(5,"Invalid list settings");
        if(type!="ComboBox"&&(object.contains("list_rows")||object.contains("list_width_twips")||object.contains("limit_to_list")))throw VbaRuntimeError(5,"Popup settings require a ComboBox");
        if(type!="ListBox"&&object.contains("multi_select"))throw VbaRuntimeError(5,"Multiple selection requires a ListBox");
        if(!list&&object.contains("column_heads"))throw VbaRuntimeError(5,"Column headings require a list control");
        const auto widths=nativeColumnWidths(columnWidths);
        if(widths.size()>columns) throw VbaRuntimeError(5,"Column widths exceed the configured column count");
        const int left=integer("left",240,0),top=integer("top",240+ordinal*420,0),width=integer("width",2200,1),height=integer("height",300,1);
        if(left+width>30000 || top+height>30000) throw VbaRuntimeError(5,"Native control extends beyond supported geometry");
        if(subform && (width<900 || height<900))throw VbaRuntimeError(5,"Subform geometry is too small");
        if(optionGroup && (width<600 || height<240+360*options.size()))throw VbaRuntimeError(5,"OptionGroup is too small for its options");
        result.width=qMax(result.width,left+width+240);result.bottom=qMax(result.bottom,top+height+240);
        QStringList lines;lines<<"        Begin "+type<<"            Name = "+quoted(name)<<"            EventProcPrefix = "+quoted(name)
            <<"            Left = "+QString::number(left)<<"            Top = "+QString::number(top)<<"            Width = "+QString::number(width)<<"            Height = "+QString::number(height)<<"            Visible = "+QString::number(visible ? -1 : 0)<<"            Enabled = "+QString::number(enabled ? -1 : 0);
        if(type!="Label" && !page) lines<<"            TabIndex = "+QString::number(tabIndex)<<"            TabStop = "+QString::number(tabStop ? -1 : 0);
        if(type=="TextBox" || type=="ListBox" || type=="ComboBox") lines<<"            Locked = "+QString::number(locked ? -1 : 0);
        if(tab)lines<<"            Style = "+QString::number(tabStyle);
        ++ordinal;
        if(!caption.isEmpty()) lines<<"            Caption = "+quoted(caption);
        if(!tag.isEmpty()) lines<<"            Tag = "+quoted(tag);
        if(!source.isEmpty()) lines<<"            ControlSource = "+quoted(source);
        if(subform)lines<<"            SourceObject = "+quoted("Form."+nativeSubformName(sourceObject));
        if(!linkMaster.isEmpty())lines<<"            LinkMasterFields = "+quoted(linkMaster)<<"            LinkChildFields = "+quoted(linkChild);
        if(editLink.toBool())lines<<"            LinAccessLinkEditExisting = -1";
        if(addLink.toBool())lines<<"            LinAccessLinkAddNew = -1";
        if(deleteLink.toBool())lines<<"            LinAccessLinkDeleteExisting = -1";
        if(!defaultValue.isEmpty()) lines<<"            DefaultValue = "+quoted(defaultValue);
        if(!format.isEmpty()) lines<<"            Format = "+quoted(format);
        if(!inputMask.isEmpty()) lines<<"            InputMask = "+quoted(inputMask);
        if(list) lines<<"            RowSourceType = "+quoted(rowType)<<"            RowSource = "+quoted(rows)
            <<"            ColumnCount = "+QString::number(columns)<<"            BoundColumn = "+QString::number(bound)<<"            ColumnWidths = "+quoted(columnWidths);
        if(list&&object.contains("column_heads"))lines<<"            ColumnHeads = "+QString::number(columnHeads?-1:0);
        if(type=="ComboBox") {
            if(object.contains("list_rows"))lines<<"            ListRows = "+QString::number(listRows);
            if(object.contains("list_width_twips"))lines<<"            ListWidth = "+QString::number(listWidth);
            if(object.contains("limit_to_list"))lines<<"            LimitToList = "+QString::number(limitToList?-1:0);
        }
        if(type=="ListBox"&&object.contains("multi_select"))lines<<"            MultiSelect = "+QString::number(multiSelect);
        const auto font=object.value("font");
        if(!font.isUndefined()) {
            if(!font.isObject()) throw VbaRuntimeError(13,"Native font requires an object");const auto properties=font.toObject();
            const QStringList allowed{"name","size","weight","italic","underline"};
            for(auto it=properties.begin();it!=properties.end();++it) {
                if(!allowed.contains(it.key())) throw VbaRuntimeError(3251,"Unsupported native font property");
                if(it.key()=="name") {if(!it.value().isString() || it.value().toString().isEmpty() || it.value().toString().size()>255) throw VbaRuntimeError(5,"Invalid native font name");lines<<"            FontName = "+quoted(it.value().toString());}
                else if(it.key()=="italic" || it.key()=="underline") {if(!it.value().isBool()) throw VbaRuntimeError(13,"Native font flag requires a Boolean");lines<<QString("            ")+(it.key()=="italic" ? "FontItalic" : "FontUnderline")+" = "+QString::number(it.value().toBool() ? -1 : 0);}
                else {const auto number=it.value().toDouble(-1);if(!it.value().isDouble() || !std::isfinite(number) || number!=std::floor(number) || number<(it.key()=="size" ? 1 : 0) || number>(it.key()=="size" ? 127 : 1000)) throw VbaRuntimeError(5,"Native font size/weight exceeds supported range");lines<<QString("            ")+(it.key()=="size" ? "FontSize" : "FontWeight")+" = "+QString::number(static_cast<int>(number));}
            }
        }
        for(const auto& key:QStringList{"fore_color","back_color"}) if(object.contains(key)) {
            if(key=="back_color" && type!="TextBox" && type!="Label") throw VbaRuntimeError(3251,"Background authoring requires a TextBox or Label");
            const auto value=object.value(key);const auto number=value.toDouble(-1);
            if(!value.isDouble() || !std::isfinite(number) || number!=std::floor(number) || number<0 || number>16777215) throw VbaRuntimeError(5,"Native authored color requires RGB");
            lines<<QString("            ")+(key=="fore_color" ? "ForeColor" : "BackColor")+" = "+QString::number(static_cast<int>(number));
        }
        if(object.contains("back_style")) {const int style=integer("back_style",1,0);if(style>1 || (type!="TextBox" && type!="Label")) throw VbaRuntimeError(3251,"Background style authoring requires a TextBox or Label");lines<<"            BackStyle = "+QString::number(style);}
        if(object.contains("text_align")) {const int alignment=integer("text_align",0,0);if(type!="TextBox" && type!="Label") throw VbaRuntimeError(3251,"Text alignment requires a TextBox or Label");if(alignment>3) throw VbaRuntimeError(3251,"Only general/left/center/right text alignment is implemented");lines<<"            TextAlign = "+QString::number(alignment);}
        const auto click=string("onclick");QMap<QString,QString> overrides;
        if((tab || page) && !click.isEmpty())throw VbaRuntimeError(3251,"Native tab/page events are not supported");
        if(!click.isEmpty()) overrides=nativeEventOverrides(QJsonObject{{"OnClick",click}},nativeFieldMacroEvents());
        for(const auto* event:{"OnClick","OnChange","OnUndo","OnNotInList","BeforeUpdate","AfterUpdate","OnDblClick","OnKeyDown","OnKeyPress","OnKeyUp","OnMouseDown","OnMouseUp","OnMouseMove"}) {
            const QString property=QString::fromLatin1(event);const auto suffix=property.startsWith("On") ? property.mid(2) : property;
            if((page || (tab && suffix!="Change")) && procedures.contains((name+"_"+suffix).toCaseFolded()))throw VbaRuntimeError(3251,"Native tab/page events are not supported");
            if(property=="OnMouseMove" && type!="TextBox") continue;
            if(property=="OnNotInList" && type!="ComboBox")continue;
            if(property=="OnUndo" && type!="TextBox" && type!="ComboBox")continue;
            if(overrides.contains(property)) lines<<"            "+property+" = "+quoted(overrides.value(property));
            else if(procedures.contains((name+"_"+suffix).toCaseFolded())) lines<<"            "+property+" = \"[Event Procedure]\"";
        }
        if(optionGroup) {
            QSet<qint32> optionValues;
            for(int index=0;index<options.size();++index) {
                if(!options[index].isObject())throw VbaRuntimeError(5,"Invalid option group member");const auto item=options[index].toObject();
                if(item.size()!=3 || !item.value("name").isString() || !item.value("caption").isString() || !item.value("value").isDouble())throw VbaRuntimeError(5,"Option requires name, caption and integer value");
                const auto child=item.value("name").toString(),caption=item.value("caption").toString(),childPrefix=nativeFormEventPrefix(child).toCaseFolded();
                if(child.size()>64 || !identifier.match(child).hasMatch() || used.contains(child.toCaseFolded()) || prefixes.contains(childPrefix) || caption.trimmed().isEmpty())throw VbaRuntimeError(5,"Invalid or duplicate option name/caption");
                const double number=item.value("value").toDouble();if(!std::isfinite(number) || std::floor(number)!=number || number<std::numeric_limits<qint32>::min() || number>std::numeric_limits<qint32>::max() || optionValues.contains(static_cast<qint32>(number)))throw VbaRuntimeError(5,"Option values must be unique signed Long integers");
                const auto value=static_cast<qint32>(number);optionValues.insert(value);used.insert(child.toCaseFolded());prefixes.insert(childPrefix);result.names.append(child);
                lines<<"            Begin OptionButton"<<"                Name = "+quoted(child)<<"                EventProcPrefix = "+quoted(child)<<"                Caption = "+quoted(caption)
                    <<"                OptionValue = "+QString::number(value)<<"                Left = "+QString::number(left+120)<<"                Top = "+QString::number(top+120+360*index)
                    <<"                Width = "+QString::number(width-240)<<"                Height = 330"<<"                TabStop = "+QString::number(tabStop?-1:0)<<"                TabIndex = "+QString::number(tabIndex)<<"            End";
            }
            if(!defaultValue.isEmpty()) {
                const auto value=nativeControlDefaultLiteral(defaultValue);
                if(value.kind!=VbaValue::Kind::Null && (value.kind!=VbaValue::Kind::Number || std::floor(value.number)!=value.number || value.number<std::numeric_limits<qint32>::min() || value.number>std::numeric_limits<qint32>::max() || !optionValues.contains(static_cast<qint32>(value.number))))throw VbaRuntimeError(5,"OptionGroup default must be an option value or Null");
            }
        }
        lines<<"        End";nodes.append({type,name,container,QRect(left,top,width,height),lines});
    }
    QMap<QString,int> lookup;QMap<int,QList<int>> children;QList<int> roots;
    for(int i=0;i<nodes.size();++i)lookup.insert(nodes[i].name.toCaseFolded(),i);
    for(int i=0;i<nodes.size();++i) {
        const auto& node=nodes[i];if(node.container.isEmpty()){roots.append(i);continue;}
        const int parent=lookup.value(node.container.toCaseFolded(),-1);
        if(parent<0 || parent==i || (node.type=="Page"?nodes[parent].type!="Tab":nodes[parent].type!="Page") || !nodes[parent].rect.contains(node.rect))throw VbaRuntimeError(3251,"Tab/container name or contained geometry is invalid");
        if(node.type=="Page" && node.rect.top()<nodes[parent].rect.top()+240)throw VbaRuntimeError(5,"Page must leave room for the tab strip");
        children[parent].append(i);
    }
    for(int i=0;i<nodes.size();++i)if(nodes[i].type=="Tab" && (children.value(i).isEmpty() || children.value(i).size()>64))throw VbaRuntimeError(3251,"Tab requires one to sixty-four pages");
    const std::function<void(int,int)> emitNode=[&](int i,int ordinal){auto lines=nodes[i].lines;const auto members=children.value(i);if(nodes[i].type=="Page" || !members.isEmpty()){
        lines.removeLast();if(nodes[i].type=="Page")lines<<"            PageIndex = "+QString::number(ordinal);result.lines.append(lines);
        if(!members.isEmpty()){result.lines<<"            Begin";for(int j=0;j<members.size();++j)emitNode(members[j],j);result.lines<<"            End";}result.lines<<"        End";
        }else result.lines.append(lines);};
    for(int i:roots)emitNode(i,0);
    return result;
}
bool editNativeFormControls(QWidget* parent,QJsonArray& controls,const QStringList& fields,const QStringList& schema) {
    (void)nativeFormControls(controls,fields,schema,{});
    QDialog dialog(parent);dialog.setObjectName("native-form-controls-editor");dialog.setWindowTitle("Steuerelemente");dialog.resize(1080,620);
    auto* layout=new QVBoxLayout(&dialog);auto* help=new QLabel("Eigene Steuerelemente anlegen. Position und Größe in Twips. Beschriftungen für Label, Schaltfläche und Checkbox; andere Eingabefelder erhalten bei Bedarf ein separates Label. Spaltenbreiten: Twips oder cm/mm/in/pt, mit Semikolon getrennt; 0 blendet eine Spalte aus. Gebundene Spalte: 1-basiert, 0 für Zeilennummer. Standardwerte: Zahlen, Wahrheitswerte, Null, Text in doppelten Anführungszeichen, Date(), Now(), Time() sowie DateSerial/TimeSerial mit drei ganzen Zahlen und reine Ausdrücke wie =1+1. Eingabemaske: leer oder Password. Registerkarten: Tab anlegen, Page mit Tab-Namen im Container, weitere Felder mit Page-Namen. Seiten und Felder müssen geometrisch im Container liegen. Tab-Stil: 0 Registerkarten, 1 Schaltflächen, 2 ohne Registerleiste. Leeres Klickereignis verwendet eine vorhandene VBA-Prozedur automatisch.",&dialog);help->setWordWrap(true);layout->addWidget(help);
    QObject stateConnections; // Disconnect before stack callbacks and child widgets are destroyed.
    auto refreshStates=std::make_shared<std::function<void()>>();
    auto refreshStyle=std::make_shared<std::function<void()>>();
    auto* grid=new QTableWidget(0,keys.size(),&dialog);grid->setObjectName("native-form-controls-grid");grid->setItemDelegate(new ControlPropertyDelegate(grid));grid->setHorizontalHeaderLabels({"Typ","Name","Beschriftung","Steuerelementinhalt","Links","Oben","Breite","Höhe","Herkunftsart","Datensatzherkunft","Beim Klicken","Spaltenanzahl","Gebundene Spalte","Spaltenbreiten","Standardwert","Format","Eingabemaske","Unterformular (Formularname)","Hauptfelder (; getrennt)","Kindfelder (; getrennt)","Verknüpfte Zeilen ändern","Verknüpfte Zeilen hinzufügen","Verknüpfte Zeilen löschen","Container (Tab/Seite)","Tab-Stil (0/1/2)"});grid->horizontalHeader()->setSectionResizeMode(QHeaderView::ResizeToContents);layout->addWidget(grid);
    const auto append=[&](const QJsonObject& object) {
        const int row=grid->rowCount();grid->insertRow(row);
        for(int column=0;column<keys.size();++column) {
            if(column==0 || column==8) {auto* combo=new QComboBox(grid);combo->addItems(column==0 ? types : QStringList{"Table/Query","Value List"});if(column==8)combo->setEditable(true);combo->setCurrentText(object.value(keys[column]).toString(column==0 ? "TextBox" : "Table/Query"));grid->setCellWidget(row,column,combo);
                if(column==0) QObject::connect(combo,&QComboBox::currentTextChanged,&stateConnections,[grid,combo,refreshStates,refreshStyle] {for(int index=0;index<grid->rowCount();++index) if(grid->cellWidget(index,0)==combo) {grid->setCurrentCell(index,0);break;}if(*refreshStates) (*refreshStates)();if(*refreshStyle) (*refreshStyle)();});
            }
            else if(column==20 || column==21 || column==22) {auto* edit=new QCheckBox(grid);edit->setChecked(object.value(keys[column]).toBool());edit->setToolTip(column==20?"Bestehende verknüpfte Kinddatensätze bearbeiten.":column==21?"Neue Kinddatensätze mit dem Hauptschlüssel hinzufügen. Erfordert Bearbeiten.":"Bestehende verknüpfte Kinddatensätze nach Bestätigung löschen. Erfordert Bearbeiten.");grid->setCellWidget(row,column,edit);}
            else {const int defaults[]{240,240+(static_cast<int>(fields.size())+row)*420,2200,300};const auto value=object.contains(keys[column]) ? object.value(keys[column]) : column>=4 && column<=7 ? QJsonValue(defaults[column-4]) : column==11 || column==12 ? QJsonValue(1) : QJsonValue(QString{});auto* item=new QTableWidgetItem(value.isDouble() ? QString::number(value.toInt()) : value.toString());grid->setItem(row,column,item);}
        }
        QJsonObject state;for(const auto& key:stateKeys) if(object.contains(key)) state.insert(key,object.value(key));grid->item(row,1)->setData(Qt::UserRole,state);
        QJsonObject style;for(const auto& key:styleKeys) if(object.contains(key)) style.insert(key,object.value(key));grid->item(row,1)->setData(Qt::UserRole+1,style);
        grid->item(row,1)->setData(Qt::UserRole+2,object.value("options").toArray());
        QJsonObject policy;for(const auto& key:listPolicyKeys)if(object.contains(key))policy.insert(key,object.value(key));grid->item(row,1)->setData(Qt::UserRole+3,policy);
    };
    for(const auto& value:controls) append(value.toObject());
    auto* states=new QGroupBox("Ausgewähltes Steuerelement",&dialog);auto* stateLayout=new QHBoxLayout(states);layout->addWidget(states);
    auto* visible=new QCheckBox("Sichtbar",states);visible->setObjectName("native-form-control-visible");stateLayout->addWidget(visible);
    auto* enabled=new QCheckBox("Aktiviert",states);enabled->setObjectName("native-form-control-enabled");stateLayout->addWidget(enabled);
    auto* locked=new QCheckBox("Gesperrt",states);locked->setObjectName("native-form-control-locked");stateLayout->addWidget(locked);
    auto* tabStop=new QCheckBox("Tabstopp",states);tabStop->setObjectName("native-form-control-tab-stop");stateLayout->addWidget(tabStop);
    stateLayout->addWidget(new QLabel("Tabreihenfolge",states));auto* tabIndex=new QSpinBox(states);tabIndex->setObjectName("native-form-control-tab-index");tabIndex->setRange(0,32767);stateLayout->addWidget(tabIndex);
    stateLayout->addWidget(new QLabel("Tag",states));auto* tag=new QLineEdit(states);tag->setObjectName("native-form-control-tag");tag->setMaxLength(2048);stateLayout->addWidget(tag);
    const int fieldCount=fields.size();
    *refreshStates=[grid,states,visible,enabled,locked,tabStop,tabIndex,tag,fieldCount] {
        auto* item=grid->item(grid->currentRow(),1);auto* typeEditor=qobject_cast<QComboBox*>(grid->cellWidget(grid->currentRow(),0));states->setEnabled(item && typeEditor);if(!item || !typeEditor) return;
        const auto type=typeEditor->currentText();const auto data=item->data(Qt::UserRole).toJsonObject();
        const QSignalBlocker a(visible),b(enabled),c(locked),d(tabStop),e(tabIndex),f(tag);tag->setText(data.value("tag").toString());
        visible->setChecked(data.value("visible").toBool(true));enabled->setChecked(data.value("enabled").toBool(true));
        const bool canLock=type=="TextBox" || type=="ListBox" || type=="ComboBox";locked->setEnabled(canLock);locked->setChecked(canLock && data.value("locked").toBool());
        tabStop->setEnabled(type!="Label" && type!="Page");tabStop->setChecked(type!="Label" && type!="Page" && data.value("tab_stop").toBool(true));
        tabIndex->setEnabled(type!="Label" && type!="Page");tabIndex->setValue(type=="Label" || type=="Page" ? 0 : data.value("tab_index").toInt(fieldCount+grid->currentRow()));
    };
    const auto storeStates=[grid,visible,enabled,locked,tabStop,tabIndex,tag] {
        if(auto* item=grid->item(grid->currentRow(),1)) item->setData(Qt::UserRole,QJsonObject{{"visible",visible->isChecked()},{"enabled",enabled->isChecked()},{"locked",locked->isChecked()},{"tab_stop",tabStop->isChecked()},{"tab_index",tabIndex->value()},{"tag",tag->text()}});
    };
    QObject::connect(grid,&QTableWidget::currentCellChanged,&stateConnections,[refreshStates,refreshStyle] {if(*refreshStates) (*refreshStates)();if(*refreshStyle) (*refreshStyle)();});
    for(auto* box:{visible,enabled,locked,tabStop}) QObject::connect(box,&QCheckBox::toggled,&stateConnections,storeStates);
    QObject::connect(tabIndex,&QSpinBox::valueChanged,&stateConnections,storeStates);
    QObject::connect(tag,&QLineEdit::textChanged,&stateConnections,storeStates);
    if(grid->rowCount()) grid->setCurrentCell(0,1);(*refreshStates)();
    auto* buttons=new QHBoxLayout;auto* add=new QPushButton("Steuerelement hinzufügen",&dialog);add->setObjectName("native-form-controls-add");buttons->addWidget(add);auto* remove=new QPushButton("Ausgewähltes entfernen",&dialog);remove->setObjectName("native-form-controls-remove");buttons->addWidget(remove);auto* listOptions=new QPushButton("Listeneigenschaften…",&dialog);listOptions->setObjectName("native-form-list-options");buttons->addWidget(listOptions);layout->addLayout(buttons);
    QObject::connect(add,&QPushButton::clicked,&dialog,[&] {if(grid->rowCount()>=128) return;int ordinal=1;QString name;bool used;do {name="Control"+QString::number(ordinal++);used=fields.contains(name,Qt::CaseInsensitive);for(int row=0;row<grid->rowCount();++row) used|=grid->item(row,1)->text().compare(name,Qt::CaseInsensitive)==0;}while(used);append(QJsonObject{{"type","TextBox"},{"name",name},{"left",240},{"top",240+(fields.size()+grid->rowCount())*420},{"width",2200},{"height",300}});grid->setCurrentCell(grid->rowCount()-1,1);});
    QObject::connect(remove,&QPushButton::clicked,&dialog,[&] {if(grid->currentRow()>=0) grid->removeRow(grid->currentRow());});
    auto* status=new QLabel(&dialog);status->setObjectName("native-form-controls-status");status->setWordWrap(true);layout->addWidget(status);
    QObject::connect(listOptions,&QPushButton::clicked,&dialog,[&]{
        const int row=grid->currentRow();auto* type=qobject_cast<QComboBox*>(grid->cellWidget(row,0));auto* item=grid->item(row,1);
        if(!item||!type||(type->currentText()!="ComboBox"&&type->currentText()!="ListBox")){status->setText("Wähle zuerst ein Kombinations- oder Listenfeld aus.");return;}
        const bool combo=type->currentText()=="ComboBox";const auto initial=item->data(Qt::UserRole+3).toJsonObject();
        QDialog options(&dialog);options.setObjectName("native-form-list-options-dialog");options.setWindowTitle("Listeneigenschaften");auto* body=new QVBoxLayout(&options);
        auto* heads=new QCheckBox("Spaltenüberschriften", &options);heads->setObjectName("native-form-list-headings");heads->setChecked(initial.value("column_heads").toBool());body->addWidget(heads);
        auto* limit=new QCheckBox("Nur Werte aus der Liste zulassen",&options);limit->setObjectName("native-form-list-limit");limit->setChecked(initial.value("limit_to_list").toBool());limit->setEnabled(combo);limit->setVisible(combo);body->addWidget(limit);
        auto* rowLabel=new QLabel("Sichtbare Listeneinträge (Kombinationsfeld)",&options);auto* rows=new QSpinBox(&options);rows->setObjectName("native-form-list-rows");rows->setRange(1,255);rows->setValue(initial.value("list_rows").toInt(16));rowLabel->setVisible(combo);rows->setVisible(combo);body->addWidget(rowLabel);body->addWidget(rows);
        auto* widthLabel=new QLabel("Popup-Breite in Twips (0 = Auto)",&options);auto* width=new QSpinBox(&options);width->setObjectName("native-form-list-width");width->setRange(0,32767);width->setSpecialValueText("Auto");width->setValue(initial.value("list_width_twips").toInt());widthLabel->setVisible(combo);width->setVisible(combo);body->addWidget(widthLabel);body->addWidget(width);
        auto* multiLabel=new QLabel("Mehrfachauswahl (Listenfeld)",&options);auto* multi=new QComboBox(&options);multi->setObjectName("native-form-list-multi");multi->addItems({"Keine","Einfach","Erweitert"});multi->setCurrentIndex(initial.value("multi_select").toInt());multiLabel->setVisible(!combo);multi->setVisible(!combo);body->addWidget(multiLabel);body->addWidget(multi);
        auto* hint=new QLabel(combo?"Bei abweichender gebundener/angezeigter Spalte ist die Beschränkung automatisch aktiv.":"Mehrfachauswahl speichert keine einzelne Auswahl im gebundenen Feld.",&options);hint->setWordWrap(true);body->addWidget(hint);
        auto* done=new QDialogButtonBox(QDialogButtonBox::Ok|QDialogButtonBox::Cancel,&options);done->setObjectName("native-form-list-options-buttons");body->addWidget(done);
        QObject::connect(done,&QDialogButtonBox::rejected,&options,&QDialog::reject);QObject::connect(done,&QDialogButtonBox::accepted,&options,&QDialog::accept);
        if(options.exec()!=QDialog::Accepted)return;
        QJsonObject changed{{"column_heads",heads->isChecked()}};
        if(combo){changed.insert("limit_to_list",limit->isChecked());changed.insert("list_rows",rows->value());changed.insert("list_width_twips",width->value());}
        else changed.insert("multi_select",multi->currentIndex());
        item->setData(Qt::UserRole+3,changed);
    });
    auto* optionButton=new QPushButton("Auswahloptionen…",&dialog);optionButton->setObjectName("native-form-control-options");layout->addWidget(optionButton);
    QObject::connect(optionButton,&QPushButton::clicked,&dialog,[&] {
        const int row=grid->currentRow();auto* type=qobject_cast<QComboBox*>(grid->cellWidget(row,0));auto* name=grid->item(row,1);
        if(!type || type->currentText()!="OptionGroup" || !name){status->setText("Wähle zuerst eine Optionsgruppe aus.");return;}
        QDialog options(&dialog);options.setObjectName("native-form-option-members-dialog");options.setWindowTitle("Auswahloptionen");options.resize(600,380);auto* body=new QVBoxLayout(&options);
        auto* members=new QTableWidget(0,3,&options);members->setObjectName("native-form-option-members");members->setHorizontalHeaderLabels({"Name","Beschriftung","Wert"});members->horizontalHeader()->setSectionResizeMode(1,QHeaderView::Stretch);body->addWidget(members);
        auto appendMember=[&](const QJsonObject& value){const int index=members->rowCount();members->insertRow(index);members->setItem(index,0,new QTableWidgetItem(value.value("name").toString(name->text()+"_"+QString::number(index+1))));members->setItem(index,1,new QTableWidgetItem(value.value("caption").toString("Option "+QString::number(index+1))));members->setItem(index,2,new QTableWidgetItem(QString::number(value.value("value").toInt(index+1))));};
        const auto initial=name->data(Qt::UserRole+2).toJsonArray();for(const auto& value:initial)appendMember(value.toObject());if(initial.isEmpty()){appendMember({});appendMember({});}
        auto* actions=new QHBoxLayout;auto* add=new QPushButton("Hinzufügen",&options);add->setObjectName("native-form-option-member-add");auto* remove=new QPushButton("Entfernen",&options);actions->addWidget(add);actions->addWidget(remove);body->addLayout(actions);
        QObject::connect(add,&QPushButton::clicked,&options,[&]{if(members->rowCount()<16)appendMember({});});QObject::connect(remove,&QPushButton::clicked,&options,[&]{if(members->currentRow()>=0)members->removeRow(members->currentRow());});
        auto* message=new QLabel(&options);message->setWordWrap(true);body->addWidget(message);auto* done=new QDialogButtonBox(QDialogButtonBox::Ok|QDialogButtonBox::Cancel,&options);done->setObjectName("native-form-option-members-buttons");body->addWidget(done);
        QObject::connect(done,&QDialogButtonBox::rejected,&options,&QDialog::reject);QObject::connect(done,&QDialogButtonBox::accepted,&options,[&]{QJsonArray candidate;QSet<qint32> values;QSet<QString> names;
            if(members->rowCount()<2){message->setText("Mindestens zwei Optionen erforderlich.");return;}
            static const QRegularExpression identifier("^[\\p{L}_][\\p{L}\\p{N}_]*$");
            for(int index=0;index<members->rowCount();++index){bool ok=false;const auto value=members->item(index,2)->text().toInt(&ok);const auto child=members->item(index,0)->text(),caption=members->item(index,1)->text();if(!ok || values.contains(value) || child.size()>64 || !identifier.match(child).hasMatch() || names.contains(child.toCaseFolded()) || caption.trimmed().isEmpty()){message->setText("Eindeutige Namen, Beschriftungen und ganzzahlige Werte erforderlich.");return;}values.insert(value);names.insert(child.toCaseFolded());candidate.append(QJsonObject{{"name",child},{"caption",caption},{"value",value}});}
            name->setData(Qt::UserRole+2,candidate);grid->item(row,7)->setText(QString::number(qMax(grid->item(row,7)->text().toInt(),240+360*static_cast<int>(candidate.size()))));options.accept();});options.exec();
    });
    auto* styles=new QHBoxLayout;auto* fontButton=new QPushButton("Schrift...",&dialog);fontButton->setObjectName("native-form-control-font");styles->addWidget(fontButton);
    auto* foreButton=new QPushButton("Textfarbe...",&dialog);foreButton->setObjectName("native-form-control-fore-color");styles->addWidget(foreButton);
    auto* backButton=new QPushButton("Hintergrund...",&dialog);backButton->setObjectName("native-form-control-back-color");styles->addWidget(backButton);
    auto* transparent=new QCheckBox("Transparent",&dialog);transparent->setObjectName("native-form-control-transparent");styles->addWidget(transparent);
    styles->addWidget(new QLabel("Ausrichtung",&dialog));auto* alignment=new QComboBox(&dialog);alignment->setObjectName("native-form-control-alignment");alignment->addItems({"Allgemein","Links","Zentriert","Rechts"});styles->addWidget(alignment);
    auto* clearStyle=new QPushButton("Standarddarstellung",&dialog);clearStyle->setObjectName("native-form-control-style-clear");styles->addWidget(clearStyle);layout->addLayout(styles);
    *refreshStyle=[grid,fontButton,foreButton,backButton,transparent,alignment,clearStyle] {
        auto* item=grid->item(grid->currentRow(),1);auto* typeEditor=qobject_cast<QComboBox*>(grid->cellWidget(grid->currentRow(),0));const bool available=item && typeEditor;fontButton->setEnabled(available);foreButton->setEnabled(available);clearStyle->setEnabled(available);
        const auto type=available ? typeEditor->currentText() : QString{};
        const bool background=type=="TextBox" || type=="Label";backButton->setEnabled(background);transparent->setEnabled(background);
        const QSignalBlocker blocked(transparent),blockAlignment(alignment);transparent->setChecked(background && item->data(Qt::UserRole+1).toJsonObject().value("back_style").toInt(1)==0);
        alignment->setEnabled(background);alignment->setCurrentIndex(background ? item->data(Qt::UserRole+1).toJsonObject().value("text_align").toInt(0) : 0);
    };
    const auto target=[grid] {return QPersistentModelIndex(grid->model()->index(grid->currentRow(),1));};
    const auto restoreSelection=[grid](const QPersistentModelIndex& selected) {if(selected.isValid() && selected.model()==grid->model()) {grid->setCurrentCell(selected.row(),1);grid->setFocus(Qt::OtherFocusReason);}};
    const auto storeStyle=[grid,refreshStyle](const QPersistentModelIndex& target,const QJsonObject& style) {if(target.isValid() && target.model()==grid->model()) {if(auto* item=grid->item(target.row(),1)) item->setData(Qt::UserRole+1,style);if(*refreshStyle) (*refreshStyle)();}};
    QObject::connect(fontButton,&QPushButton::clicked,&stateConnections,[&,target,storeStyle,restoreSelection] {
        const auto selected=target();if(!selected.isValid()) return;auto style=selected.data(Qt::UserRole+1).toJsonObject();const auto settings=style.value("font").toObject();
        auto initial=dialog.font();initial.setStyleName(QString{});initial.setPointSize(settings.value("size").toInt(qobject_cast<QComboBox*>(grid->cellWidget(selected.row(),0))->currentText()=="CommandButton" ? 10 : 8));
        if(settings.contains("name")) initial.setFamily(settings.value("name").toString());if(settings.contains("weight")) initial.setWeight(static_cast<QFont::Weight>(settings.value("weight").toInt()));initial.setItalic(settings.value("italic").toBool());initial.setUnderline(settings.value("underline").toBool());
        bool accepted=false;const auto chosen=QFontDialog::getFont(&accepted,initial,&dialog,"Schrift wählen",QFontDialog::DontUseNativeDialog);restoreSelection(selected);if(!accepted || !selected.isValid()) return;
        if(chosen.pointSizeF()<1 || chosen.pointSizeF()>127 || std::floor(chosen.pointSizeF())!=chosen.pointSizeF()) {status->setText("Schriftgröße muss zwischen 1 und 127 ganzen Punkten liegen.");return;}
        style=selected.data(Qt::UserRole+1).toJsonObject();style.insert("font",QJsonObject{{"name",chosen.family()},{"size",chosen.pointSize()},{"weight",static_cast<int>(chosen.weight())},{"italic",chosen.italic()},{"underline",chosen.underline()}});storeStyle(selected,style);
    });
    const auto color=[&,target,storeStyle,restoreSelection](bool background) {
        const auto selected=target();if(!selected.isValid()) return;auto style=selected.data(Qt::UserRole+1).toJsonObject();const QString key=background ? "back_color" : "fore_color";
        const auto encoded=style.value(key).toInt(-1);const auto initial=encoded<0 ? dialog.palette().color(background ? QPalette::Base : QPalette::Text) : QColor(encoded&255,(encoded>>8)&255,(encoded>>16)&255);
        const auto chosen=QColorDialog::getColor(initial,&dialog,background ? "Hintergrundfarbe wählen" : "Textfarbe wählen",QColorDialog::DontUseNativeDialog);restoreSelection(selected);if(!chosen.isValid() || !selected.isValid()) return;
        style=selected.data(Qt::UserRole+1).toJsonObject();style.insert(key,chosen.red() | (chosen.green()<<8) | (chosen.blue()<<16));storeStyle(selected,style);
    };
    QObject::connect(foreButton,&QPushButton::clicked,&stateConnections,[color] {color(false);});QObject::connect(backButton,&QPushButton::clicked,&stateConnections,[color] {color(true);});
    QObject::connect(transparent,&QCheckBox::toggled,&stateConnections,[target,storeStyle](bool enabled) {const auto selected=target();if(!selected.isValid()) return;auto style=selected.data(Qt::UserRole+1).toJsonObject();style.insert("back_style",enabled ? 0 : 1);storeStyle(selected,style);});
    QObject::connect(alignment,&QComboBox::currentIndexChanged,&stateConnections,[target,storeStyle](int index) {const auto selected=target();if(!selected.isValid()) return;auto style=selected.data(Qt::UserRole+1).toJsonObject();style.insert("text_align",index);storeStyle(selected,style);});
    QObject::connect(clearStyle,&QPushButton::clicked,&stateConnections,[target,storeStyle] {storeStyle(target(),{});});(*refreshStyle)();
    auto* done=new QDialogButtonBox(QDialogButtonBox::Ok|QDialogButtonBox::Cancel,&dialog);layout->addWidget(done);QObject::connect(done,&QDialogButtonBox::rejected,&dialog,&QDialog::reject);
    QObject::connect(done,&QDialogButtonBox::accepted,&dialog,[&] {
        try {QJsonArray next;
            for(int row=0;row<grid->rowCount();++row) {QJsonObject object;
                for(int column=0;column<keys.size();++column) {
                    if(column==0 || column==8) object.insert(keys[column],qobject_cast<QComboBox*>(grid->cellWidget(row,column))->currentText());
                    else if((column>=4 && column<=7) || column==11 || column==12) {bool valid=false;const auto number=grid->item(row,column)->text().toInt(&valid);if(!valid) throw VbaRuntimeError(5,"Position, Größe und Spaltenangaben müssen ganze Werte sein.");object.insert(keys[column],number);}
                    else if(column==20 || column==21 || column==22) {if(qobject_cast<QCheckBox*>(grid->cellWidget(row,column))->isChecked())object.insert(keys[column],true);}
                    else if(column==24 && !grid->item(row,column)->text().trimmed().isEmpty()) {bool valid=false;const int style=grid->item(row,column)->text().toInt(&valid);if(!valid)throw VbaRuntimeError(5,"Tab-Stil muss ganzzahlig sein");object.insert(keys[column],style);}
                    else if(column<17 || !grid->item(row,column)->text().isEmpty())object.insert(keys[column],grid->item(row,column)->text());
                }
                const auto state=grid->item(row,1)->data(Qt::UserRole).toJsonObject();const auto type=object.value("type").toString();
                object.insert("visible",state.value("visible").toBool(true));object.insert("enabled",state.value("enabled").toBool(true));
                object.insert("locked",(type=="TextBox" || type=="ListBox" || type=="ComboBox") && state.value("locked").toBool());
                object.insert("tab_stop",type!="Label" && type!="Page" && state.value("tab_stop").toBool(true));
                object.insert("tab_index",type=="Label" || type=="Page" ? 0 : state.value("tab_index").toInt(fieldCount+row));
                object.insert("tag",state.value("tag").toString());
                if(type=="OptionGroup")object.insert("options",grid->item(row,1)->data(Qt::UserRole+2).toJsonArray());
                if(type=="ComboBox"||type=="ListBox"){
                    const auto policy=grid->item(row,1)->data(Qt::UserRole+3).toJsonObject();
                    for(auto it=policy.begin();it!=policy.end();++it)if(it.key()=="column_heads"||
                        (type=="ComboBox"&&it.key()!="multi_select")||(type=="ListBox"&&it.key()=="multi_select"))object.insert(it.key(),it.value());
                }
                const auto style=grid->item(row,1)->data(Qt::UserRole+1).toJsonObject();
                for(auto it=style.begin();it!=style.end();++it) if(type=="TextBox" || type=="Label" || (it.key()!="back_color" && it.key()!="back_style" && it.key()!="text_align")) object.insert(it.key(),it.value());
                next.append(object);
            }
            (void)nativeFormControls(next,fields,schema,{});controls=next;dialog.accept();
        } catch(const VbaRuntimeError& error) {status->setText("Nicht übernommen ("+QString::number(error.number)+"): "+QString::fromUtf8(error.what()));}
    });
    return dialog.exec()==QDialog::Accepted;
}
}
