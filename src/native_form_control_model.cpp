#include "native_control_lock.hpp"
#include "native_form_controls.hpp"
#include "native_form_control_metadata.hpp"
#include "native_form_events.hpp"
#include "native_column_widths.hpp"
#include "native_row_source_callback.hpp"
#include "native_control_default.hpp"
#include "native_required_digit_mask.hpp"
#include "access_form_import.hpp"
#include "vba_source_codec.hpp"
#include <QSqlQuery>
#include <QJsonDocument>
#include <QJsonObject>
#include <QRect>
#include <QRegularExpression>
#include <cmath>
#include <limits>
namespace linaccess {
using namespace native_form_control_metadata;
namespace {
QString quoted(const QString& value) {
    if(value.size()>65536 || !value.isValidUtf16() || value.contains(QChar(0)) || value.contains('\r') || value.contains('\n')) throw VbaRuntimeError(5,"Invalid native control property text");
    auto text=value;text.replace('"',"\"\"");return '"'+text+'"';
}
}
namespace {
// Authoring checks only saved control identity and shape. Never instantiate
// another form, recursively resolve its defaults or evaluate its VBA.
bool savedExternalDefaultControl(QSqlDatabase db,const QString& form,const QString& control) {
    if(!db.isOpen()||form.isEmpty()||control.isEmpty())return false;
    const auto exists=[&](const QString& table){
        QSqlQuery q(db);q.prepare("SELECT 1 FROM main.sqlite_schema WHERE type='table' AND name=? COLLATE NOCASE");
        q.addBindValue(table);return q.exec()&&q.next();
    };
    QByteArray native,imported;bool hasNative=false,hasImported=false;
    if(exists("_la_objects")) {
        QSqlQuery q(db);q.prepare("SELECT name,definition FROM main._la_objects WHERE kind='form' AND name=? COLLATE NOCASE LIMIT 2");q.addBindValue(form);
        if(!q.exec())return false;
        if(q.next()){hasNative=true;native=q.value(1).toByteArray();if(q.value(0).toString().compare(form,Qt::CaseInsensitive)!=0||q.next())return false;}
    }
    if(exists("_la_access_artifacts")) {
        QSqlQuery q(db);q.prepare("SELECT name,source_bytes FROM main._la_access_artifacts WHERE kind='form' AND name=? COLLATE NOCASE LIMIT 2");q.addBindValue(form);
        if(!q.exec())return false;
        if(q.next()){hasImported=true;imported=q.value(1).toByteArray();if(q.value(0).toString().compare(form,Qt::CaseInsensitive)!=0||q.next())return false;}
    }
    if(hasNative==hasImported)return false; // absent or ambiguous
    int matches=0;bool valid=false;
    if(hasNative) {
        if(native.isEmpty()||native.size()>4*1024*1024)return false;
        QJsonParseError error;const auto json=QJsonDocument::fromJson(native,&error);
        if(error.error!=QJsonParseError::NoError||!json.isObject())return false;
        const auto definition=json.object();
        for(const auto& field:definition.value("fields").toArray())if(field.isString()&&field.toString().compare(control,Qt::CaseInsensitive)==0){++matches;valid=true;}
        for(const auto& entry:definition.value("controls").toArray()) {
            const auto candidate=entry.toObject();
            if(candidate.value("name").toString().compare(control,Qt::CaseInsensitive)!=0)continue;
            ++matches;valid=nativeScalarDefaultReferenceControl(candidate.value("type").toString())&&
                candidate.value("container").toString().trimmed().isEmpty()&&
                !candidate.value("control_source").toString().startsWith('=');
        }
    } else {
        if(imported.isEmpty()||imported.size()>4*1024*1024)return false;
        const auto layout=parseAccessFormLayout(decodeVbaSource(imported));
        if(layout.kind!=AccessDocumentKind::Form)return false;
        for(const auto& candidate:layout.controls)if(candidate.name.compare(control,Qt::CaseInsensitive)==0){
            ++matches;valid=nativeScalarDefaultReferenceControl(candidate.type)&&candidate.tabPageIndex<0&&
                candidate.optionGroupIndex<0&&!candidate.controlSource.startsWith('=');
        }
    }
    return matches==1&&valid;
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
NativeFormControls nativeFormControls(const QJsonValue& definition,const QStringList& fields,const QStringList& schema,const QSet<QString>& procedures,const QString& formName,QSqlDatabase database,const QMap<QString,QString>& schemaTypes) {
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
        const auto controlTip=string("control_tip_text");
        if(controlTip.size()>255||(!controlTip.isEmpty()&&!nativeFormControlTipSupported(type)))
            throw VbaRuntimeError(5,"Native ControlTipText requires a supported control and at most 255 characters");
        if(defaultValue.size()>255 || format.size()>1024) throw VbaRuntimeError(5,"Native default/format property exceeds its limit");
        if(!defaultValue.isEmpty()) {
            if(type=="Label" || type=="CommandButton" || tab || page || subform || source.startsWith('=')) throw VbaRuntimeError(5,"This control has no editable default value");
        }
        if((!format.isEmpty() || !inputMask.isEmpty()) && type!="TextBox") throw VbaRuntimeError(5,"Format and InputMask require a TextBox");
        if(inputMask=="99/99/00;0") {
            auto field=source;
            if(field.startsWith('[')&&field.endsWith(']'))field=field.mid(1,field.size()-2).replace("]]","]");
            const auto sqlType=schemaTypes.value(field.toCaseFolded()).toUpper();
            if(source.isEmpty()||source.startsWith('=')||(sqlType!="DATE"&&sqlType!="DATETIME"))
                throw VbaRuntimeError(3251,"The regional numeric date mask requires a proven bound DateTime TextBox");
        }else if(!inputMask.isEmpty()&&inputMask.compare("Password",Qt::CaseInsensitive)!=0&&!nativeRequiredDigitMask(inputMask))
            throw VbaRuntimeError(3251,"Unsupported native input mask");
        if(nativeRequiredDigitMask(inputMask)&&(!format.isEmpty()||source.startsWith('=')))
            throw VbaRuntimeError(3251,"Required-digit input validation needs an unformatted editable TextBox");
        const auto integer=[&](const QString& key,int fallback,int minimum) {
            const auto value=object.value(key);if(value.isUndefined()) return fallback;const auto number=value.toDouble(-1);
            if(!value.isDouble() || !std::isfinite(number) || number!=std::floor(number) || number<minimum || number>((key=="tab_index"||key=="list_width_twips") ? 32767 : 30000)) throw VbaRuntimeError(5,"Invalid native control integer property");return static_cast<int>(number);
        };
        const auto flag=[&](const QString& key,bool fallback) {const auto value=object.value(key);if(value.isUndefined()) return fallback;if(!value.isBool()) throw VbaRuntimeError(13,"Native control state requires a Boolean");return value.toBool();};
        const bool visible=flag("visible",true),enabled=flag("enabled",true),locked=flag("locked",false),tabStop=flag("tab_stop",type!="Label" && !page);
        const bool autoTab=flag("auto_tab",false);
        const bool tripleState=flag("triple_state",false);
        const bool enterKeyBehavior=flag("enter_key_behavior",false);
        if(object.contains("enter_key_behavior")&&type!="TextBox")throw VbaRuntimeError(3251,"EnterKeyBehavior authoring requires a TextBox");
        if(enterKeyBehavior) {
            auto field=source;if(field.startsWith('[')&&field.endsWith(']'))field=field.mid(1,field.size()-2).replace("]]","]");
            const auto storage=schemaTypes.value(field.toCaseFolded()).toUpper();
            if(source.isEmpty()||source.startsWith('=')||!inputMask.isEmpty()||!format.isEmpty()||
               (storage!="TEXT"&&!storage.startsWith("VARCHAR")&&!storage.startsWith("CHAR")&&storage!="CLOB"))
                throw VbaRuntimeError(3251,"EnterKeyBehavior requires a proven bound unformatted plain-text field");
        }
        if(object.contains("triple_state")&&type!="CheckBox")throw VbaRuntimeError(3251,"TripleState authoring requires a standalone CheckBox");
        if(autoTab&&(type!="TextBox"||source.startsWith('=')||
                     (inputMask!="99/99/00;0"&&(!nativeRequiredDigitMask(inputMask)||!format.isEmpty()))))
            throw VbaRuntimeError(3251,"AutoTab authoring requires a supported input mask on an editable TextBox");
        const int tabIndex=integer("tab_index",type=="Label" || page ? 0 : ordinal,0);
        bool hasDefaultReference=false;std::optional<VbaValue> validatedDefault;
        if(!defaultValue.isEmpty()) {
            const auto resolve=[&](const QString& reference)->std::optional<VbaValue>{
                if(!nativeScalarDefaultReferenceControl(type)||!container.isEmpty()||reference.compare(name,Qt::CaseInsensitive)==0)return {};
                int matches=0;bool valid=false;
                for(int i=0;i<fields.size();++i)if(fields[i].compare(reference,Qt::CaseInsensitive)==0){
                    ++matches;valid=!source.isEmpty()&&source.compare(fields[i],Qt::CaseInsensitive)!=0&&i<tabIndex;
                }
                const auto all=definition.toArray();
                for(int i=0;i<all.size();++i){
                    const auto candidate=all[i].toObject();
                    if(candidate.value("name").toString().compare(reference,Qt::CaseInsensitive)!=0)continue;
                    ++matches;
                    const auto candidateSource=candidate.value("control_source").toString();
                    const auto index=candidate.value("tab_index");
                    const double candidateIndex=index.isUndefined()?double(fields.size()+i):index.toDouble(-1);
                    valid=nativeScalarDefaultReferenceControl(candidate.value("type").toString())&&candidate.value("container").toString().trimmed().isEmpty()&&
                        candidateSource.isEmpty()==source.isEmpty()&&!candidateSource.startsWith('=')&&
                        (source.isEmpty()||candidateSource.compare(source,Qt::CaseInsensitive)!=0)&&
                        std::isfinite(candidateIndex)&&std::floor(candidateIndex)==candidateIndex&&candidateIndex>=0&&candidateIndex<tabIndex;
                }
                // Validate the closed expression shape with a typed Null
                // placeholder. A real value is evaluated only on form load.
                if(matches!=1||!valid)return {};
                hasDefaultReference=true;
                return VbaValue{};
            };
            const auto external=[&](const QString& form,const QString& reference)->std::optional<VbaValue>{
                if(!nativeScalarDefaultReferenceControl(type)||!container.isEmpty()||!savedExternalDefaultControl(database,form,reference))return {};
                hasDefaultReference=true;return VbaValue{};
            };
            validatedDefault=nativeControlDefaultLiteral(defaultValue,resolve,formName,external);
        }
        if(tabIndex>32767 || ((type=="Label" || page) && (tabStop || tabIndex!=0))) throw VbaRuntimeError(5,"Invalid native tab configuration");
        if(locked && !nativeFormLockableType(type) && !(subform && !linkMaster.isEmpty() && !linkChild.isEmpty()))
            throw VbaRuntimeError(3251,"Locked authoring requires a supported input control or a linked subform");
        const int tabStyle=integer("tab_style",0,0);if(tabStyle>2 || (!tab && object.contains("tab_style")))throw VbaRuntimeError(5,"Tab Style requires a Tab and value 0, 1 or 2");
        const int columns=integer("column_count",1,1),bound=integer("bound_column",1,0);const auto columnWidths=string("column_widths");
        if(columns>255 || bound>columns) throw VbaRuntimeError(5,"Invalid native list column configuration");
        if(!list && (columns!=1 || bound!=1 || !columnWidths.isEmpty())) throw VbaRuntimeError(5,"Only list controls have column properties");
        const int listRows=integer("list_rows",16,1),listWidth=integer("list_width_twips",0,0),multiSelect=integer("multi_select",0,0);
        const bool columnHeads=flag("column_heads",false),limitToList=flag("limit_to_list",false),autoExpand=flag("auto_expand",true);
        if(listRows>255||multiSelect>2)throw VbaRuntimeError(5,"Invalid list settings");
        if(type!="ComboBox"&&(object.contains("list_rows")||object.contains("list_width_twips")||object.contains("limit_to_list")||object.contains("auto_expand")))throw VbaRuntimeError(5,"Popup settings require a ComboBox");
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
        if(nativeFormLockableType(type) || subform) lines<<"            Locked = "+QString::number(locked ? -1 : 0);
        if(tab)lines<<"            Style = "+QString::number(tabStyle);
        ++ordinal;
        if(!caption.isEmpty()) lines<<"            Caption = "+quoted(caption);
        if(!tag.isEmpty()) lines<<"            Tag = "+quoted(tag);
        if(!controlTip.isEmpty())lines<<"            ControlTipText = "+quoted(controlTip);
        if(!source.isEmpty()) lines<<"            ControlSource = "+quoted(source);
        if(subform)lines<<"            SourceObject = "+quoted("Form."+nativeSubformName(sourceObject));
        if(!linkMaster.isEmpty())lines<<"            LinkMasterFields = "+quoted(linkMaster)<<"            LinkChildFields = "+quoted(linkChild);
        if(editLink.toBool())lines<<"            LinAccessLinkEditExisting = -1";
        if(addLink.toBool())lines<<"            LinAccessLinkAddNew = -1";
        if(deleteLink.toBool())lines<<"            LinAccessLinkDeleteExisting = -1";
        if(!defaultValue.isEmpty()) lines<<"            DefaultValue = "+quoted(defaultValue);
        if(!format.isEmpty()) lines<<"            Format = "+quoted(format);
        if(!inputMask.isEmpty()) lines<<"            InputMask = "+quoted(inputMask);
        if(autoTab)lines<<"            AutoTab = -1";
        if(type=="TextBox"&&object.contains("enter_key_behavior"))lines<<"            EnterKeyBehavior = "+QString::number(enterKeyBehavior?-1:0);
        if(type=="CheckBox"&&object.contains("triple_state"))lines<<"            TripleState = "+QString::number(tripleState?-1:0);
        if(list) lines<<"            RowSourceType = "+quoted(rowType)<<"            RowSource = "+quoted(rows)
            <<"            ColumnCount = "+QString::number(columns)<<"            BoundColumn = "+QString::number(bound)<<"            ColumnWidths = "+quoted(columnWidths);
        if(list&&object.contains("column_heads"))lines<<"            ColumnHeads = "+QString::number(columnHeads?-1:0);
        if(type=="ComboBox") {
            if(object.contains("list_rows"))lines<<"            ListRows = "+QString::number(listRows);
            if(object.contains("list_width_twips"))lines<<"            ListWidth = "+QString::number(listWidth);
            if(object.contains("limit_to_list"))lines<<"            LimitToList = "+QString::number(limitToList?-1:0);
            if(object.contains("auto_expand"))lines<<"            AutoExpand = "+QString::number(autoExpand?-1:0);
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
        for(const auto* event:{"OnClick","OnChange","OnGotFocus","OnLostFocus","OnExit","OnEnter","OnDirty","OnUndo","OnNotInList","BeforeUpdate","AfterUpdate","OnDblClick","OnKeyDown","OnKeyPress","OnKeyUp","OnMouseDown","OnMouseUp","OnMouseMove"}) {
            const QString property=QString::fromLatin1(event);const auto suffix=property.startsWith("On") ? property.mid(2) : property;
            if((page || (tab && suffix!="Change")) && procedures.contains((name+"_"+suffix).toCaseFolded()))throw VbaRuntimeError(3251,"Native tab/page events are not supported");
            if(property=="OnMouseMove" && !QStringList{"TextBox","CommandButton","ToggleButton","CheckBox","OptionButton"}.contains(type)) continue;
            if(property=="OnNotInList" && type!="ComboBox")continue;
            if(property=="OnUndo" && type!="TextBox" && type!="ComboBox")continue;
            if(property=="OnDirty" && type!="TextBox" && type!="ComboBox")continue;
            if((property=="OnGotFocus"||property=="OnLostFocus"||property=="OnExit"||property=="OnEnter") && !QStringList{"TextBox","ComboBox","ListBox","CommandButton","CheckBox","ToggleButton","OptionButton"}.contains(type))continue;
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
                    <<"                Width = "+QString::number(width-240)<<"                Height = 330"<<"                TabStop = "+QString::number(tabStop?-1:0)<<"                TabIndex = "+QString::number(tabIndex);
                for(const auto* event:{"MouseDown","MouseUp","MouseMove"}) {
                    const auto suffix=QString::fromLatin1(event);
                    if(procedures.contains((childPrefix+"_"+suffix).toCaseFolded()))lines<<"                On"+suffix+" = \"[Event Procedure]\"";
                }
                lines<<"            End";
            }
            if(validatedDefault&&!hasDefaultReference) {
                const auto& value=*validatedDefault;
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
}
